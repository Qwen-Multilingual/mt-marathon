"""Prepare, run and score MT-Marathon tasks."""
import argparse
import json
import sys
from pathlib import Path

from . import ROOT


def cmd_prepare(args):
    from . import prepare

    try:
        return prepare.main(args.root, args.task, wayback=not args.no_wayback, wayback_dir=args.wayback_dir,
                            skip_original_hosts=args.no_original_hosts)
    except (OSError, ValueError) as exc:
        raise SystemExit(f"prepare stopped: {exc}") from None


def cmd_run(args):
    from . import run

    try:
        return run.main(args.config, args.run_dir, root=args.root, env_file=args.env_file, dry_run=args.dry_run,
                        resume=args.resume)
    except ValueError as exc:
        raise SystemExit(f"run stopped: {exc}") from None


def cmd_report(args):
    from .judge import settings
    from .report import write_report

    if args.env_file is not None and not args.rejudge:
        args.usage_error("--env-file is only used with --rejudge")
    try:
        result = write_report(args.run_dir, root=args.root, rejudge=args.rejudge,
                              environ=settings(args.env_file) if args.rejudge else None)
    except (ValueError, FileNotFoundError) as exc:
        raise SystemExit(f"report stopped: {exc}") from None
    print(json.dumps({"valid": result["rates"]["valid"], "task_pass_rate": result["rates"]["task_pass_rate"],
                      "trials": len(result["trials"])}))
    return 0


def parser():
    top = argparse.ArgumentParser(prog="python -m tools.mtm", description=__doc__)
    top.add_argument("--root", type=Path, default=ROOT, help="repository root (default: this checkout)")
    sub = top.add_subparsers(dest="command", required=True)

    item = sub.add_parser("prepare", help="verify and restore a masked release")
    item.add_argument("--task", help="prepare one task ID (default: all tasks in the masked release)")
    item.add_argument("--no-wayback", action="store_true", help="skip online replays, not ordinary URLs or local files")
    item.add_argument("--no-original-hosts", action="store_true", help="skip every registered original host")
    item.add_argument("--wayback-dir", type=Path, metavar="DIR", help="last resort: read local files from DIR")
    item.set_defaults(func=cmd_prepare)

    item = sub.add_parser("run", help="run tasks with Harbor (writes RUN_DIR/job.json and run.json)")
    item.add_argument("--config", type=Path, required=True,
                      help="JSON run config (see examples/claude-code/ or examples/openclaw/)")
    item.add_argument("--run-dir", type=Path, required=True, help="runs/<name>; the name is Harbor's job name")
    item.add_argument("--env-file", type=Path, help="env file Harbor loads: model, agent and JUDGE_* settings")
    mode = item.add_mutually_exclusive_group()
    mode.add_argument("--dry-run", action="store_true", help="write the files and print the command without running it")
    mode.add_argument("--resume", action="store_true", help="resume this run's Harbor job")
    item.set_defaults(func=cmd_run)

    item = sub.add_parser("report", help="score and report a run made by `run`")
    item.add_argument("--run-dir", type=Path, required=True)
    item.add_argument("--rejudge", action="store_true",
                      help="score trials whose verifier left no evaluation, on this machine, with the JUDGE_* settings")
    item.add_argument("--env-file", type=Path, help="env file with the JUDGE_* settings for --rejudge")
    item.set_defaults(func=cmd_report, usage_error=item.error)

    return top


def main(argv=None):
    args = parser().parse_args(argv)
    args.root = args.root.resolve()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
