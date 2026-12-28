"""Load and validate a packaged task's evaluation contract."""
import ast
import re

from . import ROOT
from .common import read_json
from .mqm import LANGUAGE_TOKENIZERS, TOKENIZERS

RUBRIC_ID = re.compile(r"R\d\d-[a-z0-9]+(?:-[a-z0-9]+)*")
METHODS = ("deterministic", "judge")
BASES = ("delivery", "instruction", "derived")
ROLES = ("source", "reference", "instruction")
TEXT_FIELDS = ("title", "requirement", "pass", "fail", "tolerance")
RUBRIC_KEYS = {"id", "method", "basis", "deliverables", "context", *TEXT_FIELDS}


def task_name(value):
    if not isinstance(value, str) or not re.fullmatch(r"[a-z0-9][a-z0-9-]*", value):
        raise ValueError(f"invalid task ID: {value!r}")
    return value


def relative_name(value):
    if not isinstance(value, str) or not value or "\\" in value or "\x00" in value:
        return False
    return all(part not in ("", ".", "..") for part in value.split("/"))


def evaluator_files(checks):
    """Read literal EVALUATOR_FILES paths relative to checks.py without importing it."""
    for node in ast.parse(checks.read_text(encoding="utf-8")).body:
        targets = node.targets if isinstance(node, ast.Assign) else [node.target] if isinstance(node, ast.AnnAssign) else []
        if any(isinstance(target, ast.Name) and target.id == "EVALUATOR_FILES" for target in targets) and node.value:
            try:
                names = ast.literal_eval(node.value)
            except ValueError:
                raise ValueError("EVALUATOR_FILES must be a literal tuple of relative paths") from None
            if not isinstance(names, (tuple, list)):
                raise ValueError("EVALUATOR_FILES must be a literal tuple of relative paths")
            for name in names:
                if not relative_name(name):
                    raise ValueError(f"unsafe EVALUATOR_FILES entry {name!r}")
            return list(names)
    return []


def paths(task_id, root=ROOT):
    task = root / "tasks" / task_name(task_id)
    grader = root / "authoring" / task_id
    return {"task": task, "authoring": grader, "assets": task / "environment" / "assets",
            "instruction": task / "instruction.md", "checks": grader / "checks.py",
            "evaluation": grader / "evaluation.json"}


def load(task_id, root=ROOT):
    where = paths(task_id, root)
    return {"evaluation": read_json(where["evaluation"]), "paths": where}


def _nonempty(value):
    return isinstance(value, str) and bool(value.strip())


def _string_list(value):
    return isinstance(value, list) and all(isinstance(item, str) for item in value)


def _rubric_errors(evaluation):
    errors, seen, covered = [], set(), set()
    deliverables = set(evaluation.get("deliverables", []))
    inputs = evaluation.get("inputs", {})
    labels = {"input/" + name for name in (inputs if isinstance(inputs, dict) else {})} | {"output/" + name for name in deliverables}
    for rubric in evaluation.get("rubrics", []):
        rid = rubric.get("id")
        if not isinstance(rid, str) or not RUBRIC_ID.fullmatch(rid):
            errors.append(f"invalid rubric ID {rid!r}")
        elif rid in seen:
            errors.append(f"duplicate rubric ID {rid}")
        else:
            seen.add(rid)
        unknown = sorted(set(rubric) - RUBRIC_KEYS)
        if unknown:
            errors.append(f"{rid}: unknown fields {unknown}")
        if rubric.get("method") not in METHODS:
            errors.append(f"{rid}: unknown method {rubric.get('method')!r}")
        if rubric.get("basis") not in BASES:
            errors.append(f"{rid}: unknown basis {rubric.get('basis')!r}")
        for field in TEXT_FIELDS:
            if not _nonempty(rubric.get(field)):
                errors.append(f"{rid}: missing {field}")
        targets = rubric.get("deliverables")
        if not _string_list(targets):
            errors.append(f"{rid}: deliverables must be a list of strings")
        else:
            covered.update(targets)
            if not targets or not set(targets) <= deliverables:
                errors.append(f"{rid}: deliverables must be a nonempty subset of the task deliverables")
        context = rubric.get("context")
        if not _string_list(context):
            errors.append(f"{rid}: context must be a list of strings")
        elif rubric.get("method") == "judge" and not context:
            errors.append(f"{rid}: judge rubric without context")
        elif any(label not in labels for label in context) or len(set(context)) != len(context):
            errors.append(f"{rid}: unknown context {[label for label in context if label not in labels]}")
    errors += [f"deliverable {name} is covered by no rubric" for name in sorted(deliverables - covered)]
    return errors


def validate(task_id, root=ROOT):
    """Return contract errors without executing the task's checks."""
    contract = load(task_id, root)
    evaluation, where = contract["evaluation"], contract["paths"]
    if not isinstance(evaluation, dict):
        return ["evaluation.json must be an object"]
    inputs, outputs = evaluation.get("inputs"), evaluation.get("deliverables")
    if not isinstance(inputs, dict) or not all(map(relative_name, inputs)):
        return ["invalid input path"]
    if not isinstance(outputs, list) or not all(relative_name(name) and "/" not in name for name in outputs):
        return ["invalid deliverable name"]
    rubrics = evaluation.get("rubrics")
    if not isinstance(rubrics, list) or not rubrics or not all(isinstance(item, dict) for item in rubrics):
        return ["invalid rubric list"]
    tree = ast.parse(where["checks"].read_text(encoding="utf-8"))
    if not any(isinstance(node, ast.FunctionDef) and node.name == "run" for node in tree.body):
        return ["checks.py has no run function"]
    for field in ("source_language", "target_language"):
        if not isinstance(evaluation.get(field), str):
            return [f"{field} must be a string"]
    mqm = evaluation.get("mqm")
    if not isinstance(mqm, dict):
        return ["mqm must be an object"]
    tokenizer = mqm.get("source_tokenizer")
    if not isinstance(tokenizer, str):
        return ["mqm.source_tokenizer must be a string"]

    errors = []
    if evaluation.get("task_id") != task_id:
        errors.append("task_id does not match the directory")
    budget = evaluation.get("judge_request_bytes")  # optional: split judge requests to stay under this size
    if budget is not None and (type(budget) is not int or budget <= 0):
        errors.append("judge_request_bytes must be a positive integer")
    if not re.fullmatch(r"\d+\.\d+\.\d+", str(evaluation.get("version"))):
        errors.append("version must be MAJOR.MINOR.PATCH")
    languages = (evaluation.get("source_language"), evaluation.get("target_language"))
    if set(languages) != {"en", "zh-CN"}:
        errors.append("languages must be en and zh-CN in some direction")
    if not outputs or len(set(outputs)) != len(outputs):
        errors.append("deliverables must be a nonempty unique list")
    roles_ok = all(isinstance(item, dict) and item.get("role") in ROLES for item in inputs.values())
    if not roles_ok or not any(item.get("role") == "source" for item in inputs.values() if isinstance(item, dict)):
        errors.append(f"inputs need roles from {ROLES} and at least one source")
    assets = (sorted(path.relative_to(where["assets"]).as_posix() for path in where["assets"].rglob("*") if path.is_file())
              if where["assets"].is_dir() else [])  # inputs are keyed by their path relative to the assets folder
    if assets != sorted(inputs):
        errors.append(f"assets {assets} do not match the declared inputs {sorted(inputs)}")
    if tokenizer not in TOKENIZERS or LANGUAGE_TOKENIZERS.get(languages[0]) != tokenizer:
        errors.append(f"source tokenizer {tokenizer!r} does not match the source language")
    errors.extend(_rubric_errors(evaluation))
    return errors
