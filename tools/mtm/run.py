"""Run MT-Marathon tasks with Harbor.

`python -m tools.mtm run --config FILE --run-dir runs/NAME [--env-file FILE] [--dry-run | --resume]` validates a run
config (see examples/<agent>/smoke.json), writes RUN_DIR/job.json (a Harbor job config) and RUN_DIR/run.json (the config,
Harbor version, git state and each task's archive digest), then starts `harbor run -c RUN_DIR/job.json`. Secrets never
enter these files or the command line: job.json names the variables an agent needs as ${VAR} templates, which Harbor
resolves from its own environment (loaded from --env-file). Once Harbor has started the job (RUN_DIR/jobs/NAME/config.json
exists) the run directory is bound to its config and task archives; until then a changed config simply rewrites both files.
run.json keeps the git state and Harbor version of the first real (not --dry-run) invocation and lists every real
invocation under `invocations`.
"""
import hashlib
import os
import re
import shlex
import subprocess
from pathlib import Path
from urllib.parse import parse_qsl, urlsplit

from . import ROOT
from .common import read_json, write_json
from .harbor import BATCH_TAG, batch, check, package

HARBOR_VERSION = "0.24.0"
JOB, BUILD_ARGS, RECORD = "job.json", "build-args.compose.yaml", "run.json"
REQUIRED = {"agent", "model"}
DEFAULTS = {"agent_version": None, "agent_import_path": None, "agent_kwargs": {}, "agent_env": [], "tasks": "all",
            "n_attempts": 1, "n_concurrent": 1, "timeout_multipliers": {}, "setup_timeout_sec": None, "build_args": {}}
MULTIPLIERS = ("agent", "verifier", "agent_setup", "environment_build")
ENV_NAME = re.compile(r"[A-Za-z_][A-Za-z0-9_]*")
IMPORT_PATH = re.compile(r"[A-Za-z_][\w.]*:[A-Za-z_]\w*")
RUN_NAME = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.-]{0,63}")
CREDENTIAL = re.compile(r"(?:(?:api|access|private)[_-]?key|secret(?:[_-]?key)?|password|authorization|token)$", re.I)


def _text(value):
    return isinstance(value, str) and bool(value.strip())


def _positive(value, integer=False):
    return (type(value) is int if integer else type(value) in (int, float)) and value > 0


def _inline_credentials(value):
    if isinstance(value, dict):
        return any(CREDENTIAL.search(key) or _inline_credentials(item) for key, item in value.items())
    return isinstance(value, list) and any(_inline_credentials(item) for item in value)


def _mirror_credentials(value):
    try:
        url = urlsplit(value if "://" in value or value.startswith("//") else "//" + value)
    except ValueError:
        raise ValueError("invalid mirror URL in build_args") from None
    return url.username is not None or any(CREDENTIAL.search(key) for key, _value in parse_qsl(url.query))


def load_config(path):
    """Validate a run config and fill in the defaults; unknown keys are refused (Harbor would ignore them silently)."""
    try:
        data = read_json(path)
    except (OSError, ValueError) as exc:
        raise ValueError(f"run config {path}: {exc}") from None
    if not isinstance(data, dict):
        raise ValueError(f"run config {path}: not a JSON object")
    missing, unknown = sorted(REQUIRED - set(data)), sorted(set(data) - REQUIRED - set(DEFAULTS))
    if missing or unknown:
        allowed = ", ".join(sorted(REQUIRED | set(DEFAULTS)))
        raise ValueError(f"run config {path}: " + "; ".join(([f"missing keys: {', '.join(missing)}"] if missing else [])
                                                            + ([f"unknown keys: {', '.join(unknown)} (allowed: {allowed})"]
                                                               if unknown else [])))
    config = DEFAULTS | data
    if not (_text(config["agent"]) and _text(config["model"])):
        raise ValueError("agent and model must be non-empty strings")
    if config["agent_version"] is not None and not _text(config["agent_version"]):
        raise ValueError("agent_version must be a non-empty string")
    if config["agent_import_path"] is not None and not (isinstance(config["agent_import_path"], str)
                                                        and IMPORT_PATH.fullmatch(config["agent_import_path"])):
        raise ValueError("agent_import_path must look like package.module:Class")
    if not isinstance(config["agent_kwargs"], dict) or "version" in config["agent_kwargs"]:
        raise ValueError("agent_kwargs must be an object without version (set agent_version)")
    if _inline_credentials(config["agent_kwargs"]):
        raise ValueError("do not put credentials in agent_kwargs; use environment variables")
    if not isinstance(config["agent_env"], list) or not all(isinstance(name, str) and ENV_NAME.fullmatch(name)
                                                            for name in config["agent_env"]):
        raise ValueError("agent_env must list environment variable names")
    if any(name.startswith("JUDGE_") for name in config["agent_env"]):
        raise ValueError("agent_env may not forward verifier settings")
    tasks = config["tasks"]
    if not (tasks == "all" or isinstance(tasks, str) and BATCH_TAG.fullmatch(tasks)
            or isinstance(tasks, list) and tasks and all(isinstance(task, str) for task in tasks)):
        raise ValueError('tasks must be "all", a batch tag or a non-empty list of task ids')
    if not (_positive(config["n_attempts"], integer=True) and _positive(config["n_concurrent"], integer=True)):
        raise ValueError("n_attempts and n_concurrent must be positive integers")
    multipliers = config["timeout_multipliers"]
    if (not isinstance(multipliers, dict) or set(multipliers) - set(MULTIPLIERS)
            or not all(_positive(value) for value in multipliers.values())):
        raise ValueError("timeout_multipliers may set " + ", ".join(MULTIPLIERS) + " to positive numbers")
    if config["setup_timeout_sec"] is not None and not _positive(config["setup_timeout_sec"]):
        raise ValueError("setup_timeout_sec must be a positive number")
    if not isinstance(config["build_args"], dict) or not all(ENV_NAME.fullmatch(key) and isinstance(value, str)
                                                             for key, value in config["build_args"].items()):
        raise ValueError("build_args must map Dockerfile ARG names to strings")
    if any(_mirror_credentials(value) for value in config["build_args"].values()):
        raise ValueError("do not put credentials in build_args mirror URLs")
    return config


def select_tasks(tasks, root=ROOT):
    available = batch(root)
    if tasks == "all":
        return available
    if isinstance(tasks, str):
        chosen = batch(root, tasks)
        if not chosen:
            raise ValueError(f"no task package is tagged {tasks}")
        return chosen
    unknown = sorted(set(tasks) - set(available))
    if unknown:
        raise ValueError("unknown task packages: " + ", ".join(unknown))
    if len(set(tasks)) != len(tasks):
        raise ValueError("tasks lists a task twice")
    return list(tasks)


def job_config(config, name, run_dir, tasks, root=ROOT):
    """The Harbor job config: one agent, the tasks by path, images kept between trials and no Harbor retries (the
    report shows every failure; rerun with --resume)."""
    run_dir = Path(run_dir).resolve()
    agent = {"model_name": config["model"],
             "kwargs": config["agent_kwargs"] | ({"version": config["agent_version"]} if config["agent_version"] else {}),
             "env": {variable: "${%s}" % variable for variable in config["agent_env"]}}
    if config["agent_import_path"]:
        agent["import_path"] = config["agent_import_path"]
    else:
        agent["name"] = config["agent"]
    if config["setup_timeout_sec"]:
        agent["override_setup_timeout_sec"] = config["setup_timeout_sec"]
    environment = {"type": "docker", "delete": False}
    if config["build_args"]:
        environment["extra_docker_compose"] = [str(run_dir / BUILD_ARGS)]
    job = {"job_name": name, "jobs_dir": str(run_dir / "jobs"), "n_attempts": config["n_attempts"],
           "n_concurrent_trials": config["n_concurrent"], "retry": {"max_retries": 0}, "environment": environment,
           "agents": [agent], "tasks": [{"path": str((Path(root) / "tasks" / task).resolve())} for task in tasks]}
    job.update({f"{key}_timeout_multiplier": value for key, value in config["timeout_multipliers"].items()})
    return job


def _same_config(saved, expected):
    """Compare JSON settings without equating a boolean to a numeric timeout or count."""
    if isinstance(saved, dict) and isinstance(expected, dict):
        return saved.keys() == expected.keys() and all(_same_config(saved[key], expected[key]) for key in expected)
    if isinstance(saved, list) and isinstance(expected, list):
        return len(saved) == len(expected) and all(_same_config(left, right) for left, right in zip(saved, expected))
    return saved == expected and isinstance(saved, bool) == isinstance(expected, bool)


def _saved_job(path):
    """Restore just the defaults Harbor 0.24.0 omits from the job fields we generate."""
    try:
        saved = read_json(path)
        saved.setdefault("n_attempts", 1)
        saved.setdefault("n_concurrent_trials", 4)
        saved.setdefault("retry", {}).setdefault("max_retries", 0)
        for agent in saved["agents"]:
            agent.setdefault("kwargs", {})
            agent.setdefault("env", {})
        return saved
    except (OSError, ValueError, AttributeError, TypeError, KeyError):
        raise ValueError(f"invalid Harbor job config at {path}") from None


def harbor_version(executable="harbor"):
    try:
        completed = subprocess.run([executable, "--version"], capture_output=True, text=True, check=False, timeout=120)
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise ValueError(f"cannot run {executable} --version ({type(exc).__name__}); install Harbor {HARBOR_VERSION}") from None
    match = re.search(r"\d+\.\d+\.\d+\S*", completed.stdout + completed.stderr)
    if completed.returncode != 0 or not match:
        raise ValueError(f"{executable} --version printed no version")
    return match.group(0)


def git_state(root):
    def git(*args):
        completed = subprocess.run(["git", "-C", str(root), *args], capture_output=True, text=True, check=False)
        return completed.stdout.strip() if completed.returncode == 0 else None

    status = git("status", "--porcelain")
    return {"commit": git("rev-parse", "HEAD"), "dirty": None if status is None else bool(status)}


def main(config_path, run_dir, *, root=ROOT, env_file=None, dry_run=False, resume=False, harbor="harbor",
         runner=subprocess.run, out=print, version=harbor_version):
    run_dir = Path(run_dir)
    name = run_dir.name
    if not RUN_NAME.fullmatch(name):
        raise ValueError("the run directory name must be 1-64 letters, digits, '.', '_' or '-', starting with a letter "
                         "or digit")
    if env_file is not None and not Path(env_file).is_file():
        raise ValueError(f"no env file at {env_file}")
    config = load_config(config_path)
    tasks = select_tasks(config["tasks"], root)
    for task in tasks:
        check(task, root=root)
    record = {"config": config, "tasks": {task: hashlib.sha256(package(task, root)).hexdigest() for task in tasks}}
    harbor_job = run_dir / "jobs" / name / "config.json"
    started = harbor_job.is_file()
    if resume and not started:
        raise ValueError(f"nothing to resume: no Harbor job at {harbor_job}")
    previous = read_json(run_dir / RECORD) if started and (run_dir / RECORD).is_file() else None
    if started and (not isinstance(previous, dict) or not _same_config({key: previous.get(key) for key in record}, record)):
        raise ValueError(f"the Harbor job in {run_dir} was started with another config or other task archives "
                         f"(see {RECORD}); use a new --run-dir")
    job = job_config(config, name, run_dir, tasks, root)
    if started and not _same_config(_saved_job(harbor_job), job):
        raise ValueError(f"the saved Harbor job at {harbor_job} differs from the run config; use a new --run-dir")
    installed = None if dry_run else version(harbor)
    if installed is not None and installed != HARBOR_VERSION:
        raise ValueError(f"Harbor {installed} is installed; this checkout pins {HARBOR_VERSION}")
    run_dir.mkdir(parents=True, exist_ok=True)
    write_json(run_dir / JOB, job)
    if config["build_args"]:
        write_json(run_dir / BUILD_ARGS, {"services": {"main": {"build": {"args": config["build_args"]}}}})
    current = {"git": git_state(root), "harbor_version": installed}
    invocations = (previous or {}).get("invocations", [])
    if not dry_run:
        invocations = invocations + [current | {"mode": "resume" if resume else "run"}]
    first = invocations[0] if invocations else current
    write_json(run_dir / RECORD, record | {"git": first["git"], "harbor_version": first["harbor_version"],
                                          "invocations": invocations})
    if resume:
        command = [harbor, "job", "resume", "-p", str((run_dir / "jobs" / name).resolve())]
    else:
        command = [harbor, "run", "-c", str((run_dir / JOB).resolve()), "-y"]
        if env_file:
            command += ["--env-file", str(Path(env_file).resolve())]
    out(" ".join(shlex.quote(part) for part in command))
    if dry_run:
        return 0
    environ = dict(os.environ)
    if resume and env_file:
        from dotenv import dotenv_values

        environ.update({key: value for key, value in dotenv_values(env_file).items() if value is not None})
    paths = [str(Path(root).resolve()), str(ROOT), environ.get("PYTHONPATH")]
    environ["PYTHONPATH"] = os.pathsep.join(dict.fromkeys(filter(None, paths)))
    return runner(command, env=environ, check=False).returncode
