"""Structural check of deliverables (standard library only).

Usage: verifier.py OUTPUT_DIR LOG_DIR NAME...

verify_run runs it in a task's verifier on /workspace/output, and host-side collection can run it on exported
deliverables. It snapshots each requested deliverable into LOG_DIR/snapshot/ and records whether it is present, a regular
file and openable in its declared format, in manifest.json and structural.json. Translation quality is never judged here.
"""
import hashlib
import json
import os
import re
import shutil
import stat
import sys
import zipfile
from io import BytesIO
from pathlib import Path

LIMIT = 32 * 1024 * 1024
HARBOR_LOGS = {"test-stdout.txt", "test-stderr.txt"}  # Harbor writes these around tests/test.sh
SAFE_NAME = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]*")
OFFICE = (".docx", ".xlsx", ".pptx")
TEXT = (".md", ".srt", ".csv", ".txt")


def _no_duplicates(pairs):
    keys = [key for key, _ in pairs]
    if len(keys) != len(set(keys)):
        raise ValueError("duplicate JSON key")
    return dict(pairs)


def _openable(name, data):
    suffix = Path(name).suffix.lower()
    if suffix in OFFICE:
        with zipfile.ZipFile(BytesIO(data)) as archive:
            if "[Content_Types].xml" not in archive.namelist():
                return "Office package lacks [Content_Types].xml"
            if archive.testzip() is not None:
                return "corrupt Office package member"
    elif suffix == ".json":
        json.loads(data.decode("utf-8"), object_pairs_hook=_no_duplicates)
    elif suffix in TEXT:
        data.decode("utf-8")
    elif suffix == ".pdf" and not data.startswith(b"%PDF-"):
        return "not a PDF"
    return None


def _read(path):
    descriptor = os.open(path, os.O_RDONLY | os.O_NOFOLLOW | getattr(os, "O_NONBLOCK", 0))
    try:
        info = os.fstat(descriptor)
        if not stat.S_ISREG(info.st_mode):
            raise ValueError("not a regular file")
        if info.st_size > LIMIT:
            raise ValueError("larger than 32 MiB")
        with os.fdopen(descriptor, "rb", closefd=False) as handle:
            data = handle.read(LIMIT + 1)
        if len(data) > LIMIT:
            raise ValueError("larger than 32 MiB")
        return data
    finally:
        os.close(descriptor)


def inspect(output_dir, snapshot, name):
    check = {"present": False, "regular": False, "openable": False, "sha256": None, "reason": None}
    if not SAFE_NAME.fullmatch(name) or ".." in name:
        check["reason"] = "unsafe deliverable name"
        return check
    path = output_dir / name
    if not os.path.lexists(path):
        check["reason"] = "missing"
        return check
    check["present"] = True
    try:
        data = _read(path)
    except OSError as exc:
        check["reason"] = "symlink or unreadable: " + type(exc).__name__
        return check
    except ValueError as exc:
        check["reason"] = str(exc)
        return check
    check["regular"] = True
    check["sha256"] = hashlib.sha256(data).hexdigest()
    (snapshot / name).write_bytes(data)
    try:
        problem = _openable(name, data)
    except Exception as exc:  # parsing in-memory bytes: any failure means the file does not open
        problem = f"{type(exc).__name__}: {exc}"[:200]
    check["openable"] = problem is None
    check["reason"] = problem
    return check


def clear_logs(log_dir):
    """Empty LOG_DIR before scoring, except Harbor's own logs, so nothing left there earlier is scored or exported as
    evidence; return the removed names and list them in preexisting.txt."""
    log_dir = Path(log_dir)
    log_dir.mkdir(parents=True, exist_ok=True)
    found = sorted(name for name in os.listdir(log_dir) if name not in HARBOR_LOGS)
    for name in found:
        path = log_dir / name
        if path.is_dir() and not path.is_symlink():
            shutil.rmtree(path)
        else:
            path.unlink()
    if found:
        (log_dir / "preexisting.txt").write_text("\n".join(found) + "\n", encoding="utf-8", errors="replace")
    return found


def _write(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2, sort_keys=True) + "\n", encoding="utf-8")


def main(argv):
    if len(argv) < 3:
        print("usage: verifier.py OUTPUT_DIR LOG_DIR NAME...", file=sys.stderr)
        return 0
    output_dir, log_dir, names = Path(argv[0]), Path(argv[1]), argv[2:]
    log_dir.mkdir(parents=True, exist_ok=True)
    try:
        snapshot = log_dir / "snapshot"
        snapshot.mkdir(exist_ok=True)
        checks = {name: inspect(output_dir, snapshot, name) for name in names}
        manifest = {"files": {name: check["sha256"] for name, check in checks.items() if check["sha256"]},
                    "missing_files": [name for name, check in checks.items() if not check["present"] and check["reason"] == "missing"],
                    "invalid_files": [name for name, check in checks.items() if check["reason"] not in (None, "missing")]}
        _write(log_dir / "manifest.json", manifest)
        _write(log_dir / "structural.json", {"checks": checks, "structural_pass": all(check["openable"] for check in checks.values())})
    except Exception as exc:  # record the crash; callers treat a structural.json without checks as bad evidence
        _write(log_dir / "structural.json", {"error": type(exc).__name__, "structural_pass": False})
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
