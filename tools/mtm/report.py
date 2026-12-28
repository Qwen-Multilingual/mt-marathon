"""Run reports. write_report scores and reports a Harbor run made by `python -m tools.mtm run`: it classifies every
trial (scored, unscored, infrastructure_error, verification_error), re-judges on request the trials whose verifier left
no evaluation, and writes RUN_DIR/report.{json,md} and RUN_DIR/evaluations/<task>/<trial>.json. The pass-rate helpers
here are shared by every report.
"""
import hashlib
import os
import shutil
from pathlib import Path

from . import ROOT, spec, verify_run
from .common import read_json, write_json
from .evaluate import evaluator_digest
from .harbor import check, eval_root, package
from .judge import credentials_from_env

EVIDENCE_CHARS = 400
# Agent-error policy, by Harbor 0.24.0 exception type; every type not listed is infrastructure.
AGENT_FINISHED = {None, "AgentTimeoutError"}
AGENT_CRASH = {"NonZeroAgentExitCodeError"}
MODEL_LIMITS = {"ContextWindowExceededError", "OutputTokenExceededError", "AgentSafetyRefusalError"}
# Rate/usage limits, overload, 5xx, dropped or stalled connections, authentication, unknown models and the generic
# ApiError/UnknownApiError (the other NonZeroAgentExitCodeError subclasses) are infrastructure: rerun, not counted.
AGENT_ENDINGS = AGENT_FINISHED | AGENT_CRASH | MODEL_LIMITS
VERIFIER_ENDINGS = {"RewardFileNotFoundError", "RewardFileEmptyError", "VerifierOutputParseError", "VerifierTimeoutError"}
OUTPUT = "/workspace/output/"


def deliverable_verdicts(contract, verdicts):
    """Per-deliverable result: a deliverable passes when every rubric covering it passes, so a rubric covering
    several deliverables fails each of them. None when the verdicts do not match the contract's rubrics or a deliverable
    is covered by no rubric."""
    rubrics = contract["rubrics"]
    if sorted(verdicts) != sorted(rubric["id"] for rubric in rubrics):
        return None
    failed, passed = [], 0
    for name in contract["deliverables"]:
        covering = [rubric["id"] for rubric in rubrics if name in rubric["deliverables"]]
        if not covering:
            return None
        failing = [rid for rid in covering if verdicts[rid].get("pass") is not True]
        if failing:
            failed.append({"name": name, "rubrics": failing})
        else:
            passed += 1
    return {"total": len(contract["deliverables"]), "passed": passed, "failed": failed}


def _mean(values):
    return sum(values) / len(values) if values else None


def by_method(verdicts):
    """Passed and total rubric counts per rubric method."""
    counts = {}
    for item in verdicts.values():
        entry = counts.setdefault(item["method"], {"passed": 0, "total": 0})
        entry["passed"] += item.get("pass") is True
        entry["total"] += 1
    return dict(sorted(counts.items()))


def rubric_counts(rubrics):
    """Passed, total, failed (with truncated evidence), unscored and per-method counts of a rubric verdict map."""
    failed = [{"id": rid, "method": item["method"], "evidence": (item.get("evidence") or "")[:EVIDENCE_CHARS]}
              for rid, item in rubrics.items() if item.get("pass") is False]
    return {"total": len(rubrics), "passed": sum(item.get("pass") is True for item in rubrics.values()), "failed": failed,
            "unscored": sorted(rid for rid, item in rubrics.items() if item.get("pass") is None),
            "by_method": by_method(rubrics)}


def _method_rates(valid):
    """Rubric-pass-rate per method, averaged over the scored trials that have rubrics of that method."""
    result = {}
    for method in sorted({method for row in valid for method in row["rubrics"]["by_method"]}):
        counts = [row["rubrics"]["by_method"][method] for row in valid if method in row["rubrics"]["by_method"]]
        result[method] = {"tasks": len(counts), "rubric_pass_rate": _mean([item["passed"] / item["total"] for item in counts]),
                          "rubrics": {"passed": sum(item["passed"] for item in counts), "total": sum(item["total"] for item in counts)}}
    return result


def rates(rows):
    """Task, deliverable and rubric pass rates over scored trials, each trial weighted equally, with pooled counts.
    The deliverable rate is unavailable when any scored trial's deliverable verdicts are."""
    valid = [row for row in rows if row["valid"]]
    known = all(row["deliverables"] is not None for row in valid)
    pooled = lambda key: {"passed": sum(row[key]["passed"] for row in valid), "total": sum(row[key]["total"] for row in valid)}
    return {"valid": len(valid), "task_pass_rate": _mean([float(row["task_pass"] is True) for row in valid]),
            "deliverable_pass_rate": _mean([row["deliverables"]["passed"] / row["deliverables"]["total"] for row in valid])
                                     if known else None,
            "rubric_pass_rate": _mean([row["rubrics"]["passed"] / row["rubrics"]["total"] for row in valid]),
            "deliverables": pooled("deliverables") if known else None, "rubrics": pooled("rubrics"),
            "by_method": _method_rates(valid)}


def _cell(value):
    return "—" if value is None else str(value).replace("|", "\\|").replace("\n", " ")


def _percent(rate):
    return "n/a" if rate is None else f"{rate:.0%}"


def _judge_line(models):
    if not models:
        return "- No judge rubric was scored in this run."
    if len(models) == 1:
        return f"- Judge rubrics use one `{models[0]}` sample per rubric."
    return ("- Judge models differ across trials (" + ", ".join(f"`{model}`" for model in models)
            + "); results from different judges are not comparable and must not be pooled.")


def _passed(counts):
    return None if counts is None else f"{counts['passed']}/{counts['total']}"


def verifier_failure(trial):
    """Why the verifier left no reward, from the evidence verify_run wrote before exiting nonzero."""
    for name in ("evaluation-error.json", "evaluation.json"):
        path = trial / "verifier" / name
        if path.is_file():
            try:
                data = read_json(path)
            except (OSError, ValueError):
                return f"unreadable {name}"
            if not isinstance(data, dict):
                return f"unreadable {name}"
            if name == "evaluation-error.json":
                return str(data.get("error"))[:300]
            return f"evaluation {data.get('status')}: " + "; ".join(map(str, data.get("errors") or []))[:300]
    return "no evaluation evidence"


def trials(job_dir):
    """(trials, unreadable): (trial directory, result.json) for every trial of a Harbor job, by trial name, and the
    names of trials whose result.json is unreadable (Harbor skips those too). The job's own result.json, which names no
    task, is skipped."""
    found, unreadable = [], []
    for path in sorted(Path(job_dir).glob("*/result.json")):
        try:
            data = read_json(path)
        except (OSError, ValueError):
            unreadable.append(path.parent.name)
            continue
        if isinstance(data, dict) and isinstance(data.get("task_name"), str):
            found.append((path.parent, data))
    return found, unreadable


def exported(trial, deliverables):
    """{name: path} of the deliverables Harbor exported, from <trial>/artifacts/manifest.json. Each deliverable needs
    exactly one entry with source /workspace/output/<name>: status ok, type file and its copy at
    artifacts/workspace/output/<name> is delivered; status failed with no copy (the agent never wrote it) is not;
    anything else raises ValueError."""
    manifest = trial / "artifacts" / "manifest.json"
    if not manifest.is_file():
        raise ValueError("trial has no artifact manifest")
    entries = read_json(manifest)
    if not isinstance(entries, list):
        raise ValueError("artifact manifest is not a list")
    found = {}
    for name in deliverables:
        matches = [entry for entry in entries if isinstance(entry, dict) and entry.get("source") == OUTPUT + name]
        if len(matches) != 1:
            raise ValueError(f"artifact manifest has {len(matches)} entries for {name}")
        entry, destination = matches[0], "artifacts/workspace/output/" + name
        path = trial / destination
        if entry.get("status") == "failed" and entry.get("type") == "file" and not path.exists():
            continue
        if entry.get("status") != "ok" or entry.get("type") != "file":
            raise ValueError(f"Harbor exported {name} with status {entry.get('status')!r} and type {entry.get('type')!r}")
        if (entry.get("destination") != destination or trial.resolve() not in path.resolve().parents
                or not path.is_file()):
            raise ValueError(f"Harbor's copy of {name} is not at its manifest destination inside the trial")
        found[name] = path
    return found


def _rejudge(run_dir, root, environ, judge):
    def rejudge(task, trial_name, delivered):
        base = Path(run_dir) / "rejudged" / trial_name
        if base.exists():
            shutil.rmtree(base)
        (base / "output").mkdir(parents=True)
        for name, path in delivered.items():
            shutil.copyfile(path, base / "output" / name)
        code = verify_run.run(eval_root(task, root), base / "output", base / "verifier", environ=environ, judge=judge)
        if code != 0:
            return None, verifier_failure(base)
        return read_json(base / "verifier" / "evaluation.json"), None
    return rejudge


def _trial_field(record, key, expected):
    value = record.get(key)
    if value is not None and not isinstance(value, expected):
        raise ValueError(f"invalid {key} in trial result")
    return value


def _check_evaluation(data, task, contract, digest, *, allow_unscored=False, rewards=None):
    if not isinstance(data, dict) or data.get("task_id") != task or data.get("version") != contract["version"]:
        raise ValueError("evaluation does not match the task and version")
    if data.get("evaluator_sha256") != digest:
        raise ValueError("trial used another evaluator")
    errors = data.get("errors")
    if not isinstance(errors, list) or not all(isinstance(error, str) for error in errors):
        raise ValueError("invalid evaluation errors")
    if allow_unscored and data.get("status") in ("partial", "evaluator_error") and data.get("task_pass") is None:
        return
    if data.get("status") != "scored" or errors:
        raise ValueError("expected a scored evaluation without errors")
    log = data.get("judge_log")
    if (type(data.get("judge_requests")) is not int or data["judge_requests"] < 0 or not isinstance(log, list)
            or any(not isinstance(entry, dict) or not isinstance(entry.get("judge_model", entry.get("model")), str)
                   for entry in log)):
        raise ValueError("invalid judge metadata")
    verdicts = data.get("rubrics")
    if not isinstance(verdicts, dict) or not verdicts or set(verdicts) != {item["id"] for item in contract["rubrics"]}:
        raise ValueError("evaluation rubric IDs do not match the contract")
    for rubric in contract["rubrics"]:
        item = verdicts[rubric["id"]]
        if (not isinstance(item, dict) or item.get("method") != rubric["method"] or item.get("basis") != rubric["basis"]
                or type(item.get("pass")) is not bool or not isinstance(item.get("evidence"), str)
                or rubric["method"] == "judge" and not item["evidence"].strip()):
            raise ValueError(f"invalid verdict for {rubric['id']}")
    if data.get("task_pass") is not all(item["pass"] for item in verdicts.values()):
        raise ValueError("task verdict disagrees with the rubrics")
    if rewards:
        rate = round(sum(item["pass"] for item in verdicts.values()) / len(verdicts), 4)
        expected = {"reward": int(data["task_pass"]), "rubric_pass_rate": rate}
        for key in expected.keys() & rewards.keys():
            if type(rewards[key]) not in (int, float) or rewards[key] != expected[key]:
                raise ValueError("verifier reward and evaluation disagree")


def score_trial(trial, result, root, contracts, changed, rejudge=None):
    """Classify one trial; a scored trial carries its evaluation."""
    task = result["task_name"].removeprefix("mt-marathon/")
    base = {"task": task, "trial": trial.name, "agent_timeout": False, "agent_version": None,
            "started_at": result.get("started_at"), "finished_at": result.get("finished_at")}
    try:
        info = _trial_field(result, "agent_info", dict) or {}
        model = _trial_field(info, "model_info", dict) or {}
        usage = _trial_field(result, "agent_result", dict) or {}
        exception = _trial_field(result, "exception_info", dict)
        kind = (_trial_field(exception, "exception_type", str) or "unknown") if exception is not None else None
        base.update(exception_type=kind, agent_timeout=kind == "AgentTimeoutError",
                    agent_version=_trial_field(info, "version", str), model=_trial_field(model, "name", str),
                    usage={key: usage.get(key) for key in ("n_input_tokens", "n_output_tokens", "cost_usd")})
        if task not in contracts:
            raise ValueError("trial belongs to a task outside this run")
        if task in changed:
            raise ValueError("the task or verifier changed since the run")
        if kind not in AGENT_ENDINGS | VERIFIER_ENDINGS:
            return base | {"status": "infrastructure_error", "reason": f"trial raised {kind}"}
        evaluation = trial / "verifier" / "evaluation.json"
        verifier = _trial_field(result, "verifier_result", dict) or {}
        rewards = _trial_field(verifier, "rewards", dict) or {}
        rewarded = "reward" in rewards
        digest = evaluator_digest(task, eval_root(task, root))
        if evaluation.exists():
            data = read_json(evaluation)
            _check_evaluation(data, task, contracts[task], digest, allow_unscored=not rewarded, rewards=rewards)
            if rewarded and kind not in VERIFIER_ENDINGS:
                return base | {"status": "scored", "evaluation": data, "rejudged": False}
        if rejudge is None:
            gap = "no reward" if not rewarded else "a reward but raised" if evaluation.is_file() else "no evaluation"
            reason = f"verifier left {gap} ({kind or 'no exception'}): {verifier_failure(trial)}"
            return base | {"status": "unscored", "reason": reason}
        delivered = exported(trial, contracts[task]["deliverables"])
        data, error = rejudge(task, trial.name, delivered)
        if data is None:
            return base | {"status": "unscored", "reason": f"re-judging failed: {error}"}
        _check_evaluation(data, task, contracts[task], digest)
    except (OSError, ValueError) as exc:
        return base | {"status": "verification_error", "reason": str(exc)}
    return base | {"status": "scored", "evaluation": data, "rejudged": True}


def trial_row(scored, contract):
    row = {key: value for key, value in scored.items() if key != "evaluation"}
    if scored["status"] != "scored":
        return row | {"valid": False, "task_pass": None, "rubrics": rubric_counts({}), "deliverables": None,
                      "judge_model": None}
    evaluation = scored["evaluation"]
    rubrics = evaluation.get("rubrics") or {}
    models = sorted({str(entry.get("judge_model") or entry.get("model")) for entry in evaluation.get("judge_log") or []
                     if isinstance(entry, dict)})
    return row | {"valid": True, "task_pass": evaluation["task_pass"], "rubrics": rubric_counts(rubrics),
                  "deliverables": deliverable_verdicts(contract, rubrics), "judge_model": ", ".join(models) or None}


def _trial_rates_line(result, passed):
    pooled = lambda counts: "" if counts is None else f" ({counts['passed']}/{counts['total']} pooled)"
    return (f"**Pass rates** over {result['valid']} scored trials, each trial weighted equally: task "
            f"{_percent(result['task_pass_rate'])} ({passed}/{result['valid']}), deliverable "
            f"{_percent(result['deliverable_pass_rate'])}{pooled(result['deliverables'])}, rubric "
            f"{_percent(result['rubric_pass_rate'])}{pooled(result['rubrics'])}"
            + "".join(f"; {method} rubrics {_percent(item['rubric_pass_rate'])}{pooled(item['rubrics'])}"
                      for method, item in result["by_method"].items())
            + ". Only the task pass rate decides acceptance; trials that were not scored are outside the denominator.")


def run_markdown(report):
    passed = sum(row["task_pass"] is True for row in report["trials"] if row["valid"])
    unreadable = report["unreadable_trials"]
    found = (f"{len(report['trials'])} trials found" + (f", {report['missing_trials']} missing" if report["missing_trials"] else "")
             + (f", {len(unreadable)} unreadable ({', '.join(unreadable)})" if unreadable else ""))
    lines = [f"# MT-Marathon run {report['run']}", "",
             f"Agent `{report['agent']}` ({', '.join(report['agent_versions']) or 'version unknown'}) with model "
             f"`{report['model']}`, Harbor {report['harbor_version'] or 'unknown'}: {len(report['tasks'])} tasks × "
             f"{report['n_attempts']} attempt(s), {found}.", "",
             _trial_rates_line(report["rates"], passed), "",
             "| Task | Trial | Status | Task pass | Rubrics passed | Deliverables passed | Agent timeout | Note |",
             "|---|---|---|---|---|---|---|---|"]
    for row in report["trials"]:
        note = row.get("reason") or ("re-judged on the host" if row.get("rejudged") else "")
        cells = (row["task"], row["trial"], row["status"], row["task_pass"],
                 f"{row['rubrics']['passed']}/{row['rubrics']['total']}", _passed(row["deliverables"]),
                 row["agent_timeout"], note)
        lines.append("| " + " | ".join(_cell(value) for value in cells) + " |")
    lines += ["", "## Failed rubrics", ""]
    for row in report["trials"]:
        if not row["valid"] or not (row["rubrics"]["failed"] or row["rubrics"]["unscored"]):
            continue
        lines += [f"### {row['task']} ({row['trial']})", ""]
        lines += [f"- **{item['id']}** ({item['method']}): {_cell(item['evidence'])}" for item in row["rubrics"]["failed"]]
        if row["rubrics"]["unscored"]:
            lines.append("- Unscored: " + ", ".join(row["rubrics"]["unscored"]))
        lines.append("")
    lines += ["## Notes", "", _judge_line(report["judge_models"]),
              "- Scores from different judges are not directly comparable.", ""]
    return "\n".join(lines)


def write_report(run_dir, root=ROOT, *, rejudge=False, environ=None, judge=None):
    """Score and report the Harbor run in RUN_DIR (see the module docstring). `judge` replaces the JUDGE_* judge when
    re-judging (tests)."""
    run_dir = Path(run_dir).resolve()
    record = read_json(run_dir / "run.json")
    job_dir = run_dir / "jobs" / run_dir.name
    if not job_dir.is_dir():
        raise ValueError(f"no Harbor job at {job_dir}")
    archives = record["tasks"]
    changed, contracts = set(), {}
    for task, digest in archives.items():
        contracts[task] = None
        try:
            if hashlib.sha256(package(task, root)).hexdigest() != digest:
                changed.add(task)
            else:
                if rejudge:
                    check(task, root)
                contracts[task] = spec.load(task, eval_root(task, root))["evaluation"]
        except (OSError, ValueError):
            changed.add(task)
    environ = dict(os.environ if environ is None else environ)
    if rejudge and judge is None:
        credentials_from_env(environ)
    rejudger = _rejudge(run_dir, root, environ, judge) if rejudge else None
    found, unreadable = trials(job_dir)
    scored = [score_trial(trial, result, root, contracts, changed, rejudger) for trial, result in found]
    for item in scored:
        if item["status"] == "scored":
            write_json(run_dir / "evaluations" / item["task"] / f"{item['trial']}.json",
                       item["evaluation"] | {"trial": item["trial"], "rejudged": item["rejudged"]})
    rows = [trial_row(item, contracts.get(item["task"])) for item in scored]
    config = record["config"]
    result = {"run": run_dir.name, "harbor_version": record.get("harbor_version"), "agent": config["agent"],
              "agent_versions": sorted({row["agent_version"] for row in rows if row["agent_version"]}),
              "model": config["model"], "tasks": sorted(archives), "n_attempts": config["n_attempts"],
              "missing_trials": max(0, len(archives) * config["n_attempts"] - len(rows) - len(unreadable)),
              "unreadable_trials": unreadable, "rates": rates(rows),
              "judge_models": sorted({row["judge_model"] for row in rows if row["judge_model"]}), "trials": rows}
    write_json(run_dir / "report.json", result)
    (run_dir / "report.md").write_text(run_markdown(result), encoding="utf-8")
    return result
