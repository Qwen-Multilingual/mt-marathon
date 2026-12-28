"""Score one delivery directory against a task's rubrics: deterministic checks, batched judge rubrics and MQM."""
import hashlib
import json
from pathlib import Path

from . import ROOT, formats, spec
from .common import load_module
from .mqm import build_job
from .spec import load

MISSING = "[deliverable missing or not a regular file]"
BATCH = 6
RUBRIC_FIELDS = ("id", "title", "requirement", "pass", "fail", "tolerance")


class Context:
    """What checks.py sees: read-only inputs and the delivered files (never symlinks or directories)."""

    def __init__(self, input_dir, output_dir):
        self.input_dir = Path(input_dir)
        self.output_dir = Path(output_dir)

    def input(self, name):
        return self.input_dir / name

    def output(self, name):
        path = self.output_dir / name
        if path.is_symlink() or not path.is_file():
            return None
        return path


def _failure(exc):
    return f"{type(exc).__name__}: {exc}"


def _deterministic(checks, ctx, rubrics):
    expected = {rubric["id"] for rubric in rubrics}
    results = checks.run(ctx)
    if not isinstance(results, dict) or set(results) != expected:
        raise ValueError(f"checks.run returned {sorted(results) if isinstance(results, dict) else type(results).__name__}, expected {sorted(expected)}")
    verdicts = {}
    for rid, value in results.items():
        if not isinstance(value, tuple) or len(value) != 2 or type(value[0]) is not bool or not isinstance(value[1], str):
            raise ValueError(f"checks.run returned a malformed verdict for {rid}")
        verdicts[rid] = value
    return verdicts


def _batches(rubrics):
    groups = {}
    for rubric in rubrics:
        groups.setdefault(tuple(rubric["context"]), []).append(rubric)
    for context, members in groups.items():
        for start in range(0, len(members), BATCH):
            yield list(context), members[start:start + BATCH]


def _render(label, ctx, cache):
    if label not in cache:
        kind, name = label.split("/", 1)
        if kind == "input":
            cache[label] = formats.render(ctx.input(name))
        else:
            path = ctx.output(name)
            try:
                cache[label] = MISSING if path is None else formats.render(path)
            except Exception as exc:  # a delivered file that does not parse is evidence, not an evaluator error
                cache[label] = f"[deliverable could not be read: {type(exc).__name__}]"
    return cache[label]


def _packet(brief, files, batch):
    return {"task_brief": brief, "files": files,
            "rubrics": [{field: rubric[field] for field in RUBRIC_FIELDS} for rubric in batch]}


def _within(brief, files, batch, budget):
    """Split one shared-context batch so each packet stays within `budget` bytes, one rubric at least."""
    if budget is None:
        yield batch
        return
    size = lambda chunk: len(json.dumps(_packet(brief, files, chunk), ensure_ascii=False).encode("utf-8"))
    chunk = []
    for rubric in batch:
        if chunk and size(chunk + [rubric]) > budget:
            yield chunk
            chunk = []
        chunk.append(rubric)
    if chunk:
        yield chunk


def _judge(judge, brief, ctx, rubrics, budget=None):
    """budget: the task's optional judge_request_bytes; without it, rubrics sharing a context go BATCH at a time."""
    verdicts, requests, cache = {}, 0, {}
    for context, shared in _batches(rubrics):
        files = {label: _render(label, ctx, cache) for label in context}
        for batch in _within(brief, files, shared, budget):
            requests += 1
            answer = judge(_packet(brief, files, batch))
            ids = [rubric["id"] for rubric in batch]
            if not isinstance(answer, list) or sorted(item.get("id") if isinstance(item, dict) else None for item in answer) != sorted(ids):
                raise ValueError(f"judge verdicts do not match the requested rubrics {ids}")
            for item in answer:
                if type(item.get("pass")) is not bool or not isinstance(item.get("evidence"), str) or not item["evidence"].strip():
                    raise ValueError(f"judge returned a malformed verdict for {item.get('id')}")
                verdicts[item["id"]] = (item["pass"], item["evidence"])
    return verdicts, requests


def mqm_job(task_id, delivery_dir, *, root=ROOT, input_dir=None):
    contract = load(task_id, root)
    evaluation, where = contract["evaluation"], contract["paths"]
    ctx = Context(input_dir or where["assets"], delivery_dir)
    checks = load_module(where["checks"])
    references = {name: formats.render(ctx.input(name)) for name, item in evaluation["inputs"].items()
                  if item["role"] in ("reference", "instruction")}
    return build_job(checks.mqm_units(ctx), source_language=evaluation["source_language"],
                     target_language=evaluation["target_language"], tokenizer=evaluation["mqm"]["source_tokenizer"],
                     brief=where["instruction"].read_text(encoding="utf-8"), references=references)


def evaluator_digest(task_id, root=ROOT):
    """SHA-256 over the task's rubrics, checks, brief and declared EVALUATOR_FILES: what a stored evaluation is bound to."""
    where = spec.paths(task_id, root)
    digest = hashlib.sha256()
    for key in ("evaluation", "checks", "instruction"):
        digest.update(key.encode() + b"\0" + where[key].read_bytes() + b"\0")
    for name in spec.evaluator_files(where["checks"]):
        digest.update(name.encode() + b"\0" + (where["authoring"] / name).read_bytes() + b"\0")
    return digest.hexdigest()


def evaluate(task_id, delivery_dir, *, root=ROOT, input_dir=None, judge=None, mqm=None):
    """Return the verdict record. Evaluator errors leave the run unscored (task_pass None), never failed."""
    contract = load(task_id, root)
    evaluation, where = contract["evaluation"], contract["paths"]
    ctx = Context(input_dir or where["assets"], delivery_dir)
    rubrics = evaluation["rubrics"]
    verdicts, errors, requests = {}, [], 0
    try:
        checks = load_module(where["checks"])
        verdicts.update(_deterministic(checks, ctx, [r for r in rubrics if r["method"] == "deterministic"]))
    except Exception as exc:
        errors.append("deterministic checks: " + _failure(exc))
    judged = [r for r in rubrics if r["method"] == "judge"]
    if judge is not None and judged:
        try:
            found, requests = _judge(judge, where["instruction"].read_text(encoding="utf-8"), ctx, judged,
                                     evaluation.get("judge_request_bytes"))
            verdicts.update(found)
        except Exception as exc:
            errors.append("judge: " + _failure(exc))
    record = {rubric["id"]: {"method": rubric["method"], "basis": rubric["basis"],
                             "pass": verdicts.get(rubric["id"], (None, ""))[0],
                             "evidence": verdicts.get(rubric["id"], (None, ""))[1]} for rubric in rubrics}
    if errors:
        status = "evaluator_error"
    elif any(item["pass"] is None for item in record.values()):
        status = "partial"
    else:
        status = "scored"
    result = {"task_id": task_id, "version": evaluation["version"], "status": status,
              "task_pass": all(item["pass"] for item in record.values()) if status == "scored" else None,
              "rubrics": record, "errors": errors, "judge_requests": requests, "mqm_status": "not_run", "mqm": None}
    if mqm is not None:
        add_mqm(result, task_id, delivery_dir, mqm, root=root, input_dir=input_dir)
    return result


def add_mqm(result, task_id, delivery_dir, mqm, *, root=ROOT, input_dir=None):
    """Score MQM into a verdict record in place; rubric verdicts and task_pass are never touched."""
    try:
        result["mqm"] = mqm(mqm_job(task_id, delivery_dir, root=root, input_dir=input_dir))
        result["mqm_status"] = "scored"
        result.pop("mqm_error", None)
    except Exception as exc:
        result["mqm_status"] = "error"
        result["mqm_error"] = _failure(exc)
    return result
