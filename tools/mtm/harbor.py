"""Discover, validate and archive self-contained Harbor task packages."""
import gzip
import io
import os
import re
import tarfile
from pathlib import Path

try:
    import tomllib
except ModuleNotFoundError:
    import tomli as tomllib

from . import ROOT, spec
from .common import read_json, sha256

BATCH_TAG = re.compile(r"batch-\d{3}")
BYTECODE = re.compile(r"(.+)/__pycache__/(\w+)\.cpython-\d+t?(?:\.opt-[12])?\.pyc")
DOCKERFILE = """FROM python:3.12-slim-trixie
ARG APT_MIRROR=deb.debian.org
ARG PIP_INDEX_URL=https://pypi.org/simple
HEALTHCHECK CMD true
RUN sed -i "s|deb.debian.org|${APT_MIRROR}|g" /etc/apt/sources.list.d/debian.sources \\
    && apt-get update && apt-get install -y --no-install-recommends ca-certificates curl git poppler-utils \\
    && rm -rf /var/lib/apt/lists/*
RUN python3 -m pip install --no-cache-dir --index-url "${PIP_INDEX_URL}" markdown-it-py==4.2.0 numpy==2.5.0 \\
    openpyxl==3.1.5 pandas==3.0.3 pymupdf==1.28.0 python-docx==1.2.0 python-pptx==1.0.2 pyyaml==6.0.3 \\
    requests==2.34.2
WORKDIR /workspace
COPY assets/ /workspace/input/
RUN chmod -R a-w /workspace/input && mkdir -p /workspace/output
"""
TEST_SCRIPT = """#!/bin/bash
set -euo pipefail
cd /tests/eval
python3 -B -c 'from tools.mtm.verifier import clear_logs; clear_logs("/logs/verifier")'
python3 -m pip install --quiet --no-index --find-links /tests/wheels -r /tests/wheels/requirements.txt
exec python3 -B -m tools.mtm.verify_run /tests/eval /workspace/output /logs/verifier
"""
CODE = Path(__file__).resolve().parent
EVALUATOR = ("__init__.py", "common.py", "evaluate.py", "formats.py", "judge.py", "mqm.py", "spec.py", "verifier.py",
             "verify_run.py")
VERIFIER = {"timeout_sec": 3600.0, "env": {**{name: "${%s:-}" % name for name in ("JUDGE_MODEL", "JUDGE_BASE_URL", "JUDGE_API_KEY")},
                                           "JUDGE_API_PROTOCOL": "${JUDGE_API_PROTOCOL:-openai-responses}"}}
AGENT = {"timeout_sec": 3600.0}
ENVIRONMENT = {"build_timeout_sec": 1200.0, "cpus": 2, "memory_mb": 4096, "storage_mb": 10240}


def task_path(task_id, root=ROOT):
    task = Path(root) / "tasks" / spec.task_name(task_id)
    try:
        if task.parent.is_symlink() or task.is_symlink() or not task.is_dir():
            raise ValueError(f"{task_id}: missing or unsafe task directory")
    except OSError as exc:
        raise ValueError(f"{task_id}: cannot inspect task directory: {exc.strerror or exc}") from None
    return task


def eval_root(task_id, root=ROOT):
    return task_path(task_id, root) / "tests/eval"


def metadata(task):
    path = task / "task.toml"
    try:
        if path.is_symlink() or not path.is_file():
            raise ValueError(f"{task.name}: missing or unsafe task.toml")
    except OSError as exc:
        raise ValueError(f"{task.name}: cannot inspect task.toml: {exc.strerror or exc}") from None
    try:
        config = tomllib.loads(path.read_text(encoding="utf-8"))
        tags = config["metadata"]["tags"]
        if not isinstance(tags, list) or not all(isinstance(tag, str) for tag in tags):
            raise ValueError("invalid tags")
        batches = [tag for tag in tags if BATCH_TAG.fullmatch(tag)]
        if len(batches) != 1:
            raise ValueError("expected one batch tag")
        return config, batches[0]
    except (OSError, KeyError, TypeError, ValueError) as exc:
        raise ValueError(f"{task.name}: invalid task.toml: {exc}") from None


def batch(root=ROOT, name=None):
    directory = Path(root) / "tasks"
    if directory.is_symlink() or not directory.is_dir():
        raise ValueError("missing or unsafe tasks directory")
    tasks = []
    for entry in sorted(directory.iterdir()):
        if entry.is_symlink() or entry.is_dir():
            _config, tag = metadata(task_path(entry.name, root))
            if name is None or name == tag:
                tasks.append(entry.name)
    if not tasks and name is None:
        raise ValueError("no task packages found")
    return tasks


def members(task):
    """Inventory the whole tree before reading files, including links inside caches."""
    modules = {"tests/eval/tools/__init__.py", f"tests/eval/authoring/{task.name}/checks.py",
               *(f"tests/eval/tools/mtm/{name}" for name in EVALUATOR)}
    files = []
    pending = [task]
    while pending:
        directory = pending.pop()
        try:
            with os.scandir(directory) as entries:
                for entry in entries:
                    path = directory / entry.name
                    relative = path.relative_to(task)
                    if entry.is_symlink() or entry.name.startswith(".env"):
                        raise ValueError(f"{task.name}: unsafe package member: {relative}")
                    if entry.is_dir(follow_symlinks=False):
                        pending.append(path)
                    elif not entry.is_file(follow_symlinks=False):
                        raise ValueError(f"{task.name}: not a regular file: {relative}")
                    else:
                        name = relative.as_posix()
                        cache = BYTECODE.fullmatch(name)
                        if not cache or f"{cache[1]}/{cache[2]}.py" not in modules:
                            files.append((name, path))
        except OSError as exc:
            location = directory.relative_to(task).as_posix()
            raise ValueError(f"{task.name}: cannot scan package directory {location}: {exc.strerror or exc}") from None
    return sorted(files)


def _valid_block(block, story):
    if not isinstance(block, dict):
        return False

    def text(key):
        return isinstance(block.get(key), str) and bool(block[key].strip())

    state = block.get("s")
    if not story:
        return state in ("n", "u") or state in ("c", "r") and text("en0")
    if not text("id") or not text("style"):
        return False
    if block["style"] == "table":
        rows = block.get("rows")
        return isinstance(rows, list) and bool(rows) and all(isinstance(row, list) and row for row in rows)
    return "s" not in block or state in ("c", "u") and text("zh")


def _check_units(path):
    try:
        data = read_json(path)
    except (OSError, ValueError) as exc:
        raise ValueError(f"invalid {path.name}: {exc}") from None
    blocks = data.get("blocks") if isinstance(data, dict) else None
    if not isinstance(blocks, list) or not blocks:
        raise ValueError(f"{path.name}: expected a nonempty blocks list")
    for index, block in enumerate(blocks):
        if not _valid_block(block, path.name == "main-story.json"):
            raise ValueError(f"{path.name}: malformed unit at blocks[{index}]")


def check(task_id, root=ROOT):
    """Check the packaged contract and trusted copies without importing the grader."""
    task = task_path(task_id, root)
    actual = dict(members(task))
    config, _tag = metadata(task)
    evaluator = eval_root(task_id, root)
    try:
        errors = spec.validate(task_id, evaluator)
        if errors:
            raise ValueError(errors[0])
        contract = spec.load(task_id, evaluator)
        data, where = contract["evaluation"], contract["paths"]
        if config["task"]["name"] != f"mt-marathon/{task_id}" or config["verifier"] != VERIFIER:
            raise ValueError("task name or verifier differs in task.toml")
        for section, settings in (("agent", AGENT), ("environment", ENVIRONMENT)):
            if config.get(section) != settings:
                raise ValueError(f"task.toml [{section}] must match {settings}")
        if config["artifacts"] != ["/workspace/output/" + name for name in data["deliverables"]]:
            raise ValueError("task.toml artifacts do not match deliverables")
        if not os.access(task / "tests/test.sh", os.X_OK):
            raise ValueError("tests/test.sh must be executable")

        expected = {"task.toml": None, "environment/Dockerfile": DOCKERFILE.encode(),
                    "tests/test.sh": TEST_SCRIPT.encode(), "tests/eval/tools/__init__.py": b""}
        for name in EVALUATOR:
            expected[f"tests/eval/tools/mtm/{name}"] = (CODE / name).read_bytes()
        resources = spec.evaluator_files(where["checks"])
        for filename in resources:
            _check_units(where["authoring"] / filename)
        for filename in ("evaluation.json", "checks.py", *resources):
            expected[f"tests/eval/authoring/{task_id}/{filename}"] = None
        for filename in ("instruction.md", *(f"environment/assets/{name}" for name in data["inputs"])):
            expected[filename] = None
            expected[f"tests/eval/tasks/{task_id}/{filename}"] = (task / filename).read_bytes()
        wheels = read_json(CODE / "wheel-digests.json")
        expected.update({f"tests/wheels/{name}": None for name in wheels})
        drift = sorted(set(actual) ^ set(expected))
        if drift:
            raise ValueError(f"missing or unexpected file: {drift[0]}")
        for name, content in expected.items():
            if content is not None and actual[name].read_bytes() != content:
                raise ValueError(f"inconsistent {name}")
        for name, digest in wheels.items():
            if sha256(actual[f"tests/wheels/{name}"]) != digest:
                raise ValueError(f"unexpected dependency bytes: {name}")
    except (OSError, ValueError, SyntaxError, KeyError, TypeError, AttributeError) as exc:
        raise ValueError(f"{task_id}: {exc}") from None


def package(task_id, root=ROOT):
    """Return reproducible content.tgz bytes for the package digest."""
    task = task_path(task_id, root)
    output = io.BytesIO()
    with gzip.GzipFile(fileobj=output, filename="", mode="wb", mtime=0) as compressed:
        with tarfile.open(fileobj=compressed, mode="w", format=tarfile.USTAR_FORMAT) as archive:
            for name, path in members(task):
                data = path.read_bytes()
                member = tarfile.TarInfo("content/" + name)
                member.size = len(data)
                member.mode = 0o755 if name == "tests/test.sh" else 0o644
                archive.addfile(member, io.BytesIO(data))
    return output.getvalue()
