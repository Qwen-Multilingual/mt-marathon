"""In-container evaluation for Harbor's verifier stage; tests/test.sh runs it from /tests/eval.

Usage: python3 -m tools.mtm.verify_run EVAL_ROOT OUTPUT_DIR LOG_DIR

EVAL_ROOT contains tools/mtm, authoring/<id> and tasks/<id> for exactly one packaged task. The deliverables
in OUTPUT_DIR are snapshotted into LOG_DIR/snapshot by verifier.py and scored there with the deterministic checks and the
rubric judge (model and credentials from JUDGE_*). A scored evaluation writes LOG_DIR/evaluation.json, then
LOG_DIR/reward.json, and exits 0 whether the task passed or failed. Anything else exits 1 without reward.json, so Harbor
fails the trial and its retry policy reruns it. The whole evaluation stops at DEADLINE seconds, well inside the 3600 s
verifier timeout, because Harbor never retries a VerifierTimeoutError and a killed process leaves no evidence.
"""
import os
import signal
import sys
import time
from pathlib import Path

from . import judge as judges, verifier
from .common import read_json, write_json
from .evaluate import evaluate, evaluator_digest
from .spec import paths

ATTEMPTS = 3
DELAY = 30
DEADLINE = 3300


class EvaluationDeadline(BaseException):
    """The evaluation ran past its deadline (raised by SIGALRM, or before another judge attempt). A BaseException, so
    no broad `except Exception` in evaluate() or a checks.py can turn it into a verdict."""


def _expired(signum, frame):
    raise EvaluationDeadline(f"evaluation deadline of {DEADLINE} s passed")


def retrying(judge, attempts=ATTEMPTS, delay=DELAY, sleep=time.sleep, deadline=None):
    """Retry one judge packet that raises or returns verdicts that do not match its rubrics. request_json already
    retries transport errors, 429/5xx and cut streams, so a JudgeUnavailable is not retried again; no attempt starts
    after the monotonic deadline."""
    def call(packet):
        ids = sorted(rubric["id"] for rubric in packet["rubrics"])
        for attempt in range(attempts):
            if deadline is not None and time.monotonic() >= deadline:
                raise EvaluationDeadline("evaluation deadline passed before the next judge attempt")
            try:
                answer = judge(packet)
                if (not isinstance(answer, list) or not all(isinstance(item, dict) for item in answer)
                        or sorted(str(item.get("id")) for item in answer) != ids
                        or any(type(item.get("pass")) is not bool or not str(item.get("evidence") or "").strip()
                               for item in answer)):
                    raise ValueError("judge verdicts do not match the requested rubrics")
                return answer
            except judges.JudgeUnavailable:
                raise
            except ValueError:
                if attempt == attempts - 1:
                    raise
                sleep(delay)

    call.log = getattr(judge, "log", [])
    return call


def _task(root):
    tasks = sorted(path.name for path in (root / "tasks").iterdir() if path.is_dir())
    if len(tasks) != 1:
        raise ValueError(f"expected exactly one task under {root / 'tasks'}, found {len(tasks)}")
    return tasks[0]


def run(root, output, logs, *, environ, judge=None, deadline=None):
    root, output, logs = Path(root), Path(output), Path(logs)
    logs.mkdir(parents=True, exist_ok=True)
    end = None
    if deadline:
        end = time.monotonic() + deadline
        previous = signal.signal(signal.SIGALRM, _expired)
        signal.alarm(deadline)
    try:
        return _run(root, output, logs, environ, judge, end)
    finally:
        if deadline:
            signal.alarm(0)
            signal.signal(signal.SIGALRM, previous)


def _run(root, output, logs, environ, judge, end):
    try:
        task = _task(root)
        deliverables = read_json(paths(task, root)["evaluation"])["deliverables"]
        verifier.main([str(output), str(logs), *deliverables])
        structural = read_json(logs / "structural.json")
        if not isinstance(structural.get("checks"), dict):  # verifier.main records a crash and still returns 0
            raise ValueError(f"structural check failed: {structural.get('error')}")
        if judge is None:
            judge = retrying(judges.rubric_judge(*judges.credentials_from_env(environ)), deadline=end)
        result = evaluate(task, logs / "snapshot", root=root, judge=judge)
        if end is not None:
            signal.alarm(0)
        result["evaluator_sha256"] = evaluator_digest(task, root)
        result["judge_log"] = getattr(judge, "log", [])
        write_json(logs / "evaluation.json", result)
    except (Exception, EvaluationDeadline) as exc:  # recorded as evidence; messages never carry credentials (judge.py guards)
        write_json(logs / "evaluation-error.json", {"error": f"{type(exc).__name__}: {exc}"[:500]})
        return 1
    if result["status"] != "scored":
        return 1
    passed = sum(1 for item in result["rubrics"].values() if item["pass"])
    write_json(logs / "reward.json", {"reward": int(result["task_pass"]),
                                      "rubric_pass_rate": round(passed / len(result["rubrics"]), 4)}, mode=0o644)
    return 0


def main(argv=None, environ=None):
    argv = sys.argv[1:] if argv is None else argv
    if len(argv) != 3:
        print("usage: python3 -m tools.mtm.verify_run EVAL_ROOT OUTPUT_DIR LOG_DIR", file=sys.stderr)
        return 2
    return run(*argv, environ=os.environ if environ is None else environ, deadline=DEADLINE)


if __name__ == "__main__":
    sys.exit(main())
