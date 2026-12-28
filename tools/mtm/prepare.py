"""Prepare verified task packages without modifying the masked release."""
import csv
import gzip
import io
import json
import re
import shlex
import shutil
import ssl
import sys
import tempfile
import time
from functools import partial
from pathlib import Path
from urllib.parse import urlsplit

import httpx

from . import ROOT, harbor
from .common import loads
from .prepare_extract import BINARY_SHA256, PDF_RANGES, assemble, digest, html_sections, reconstruct
from .prepare_release import extend, is_full
from .prepare_template import edition_body, passage, read_template, rebuild, verified_source
from .prepare_wayback import (CAPTURES, MAX_HTML, REPLAY_BACKUPS, read_saved, replay_timestamp, replay_url,
                              snapshot_text, verify_edition)
from .wayback_proxy import proxy_client, proxy_stream


DATA = Path(__file__).resolve().with_name("prepare_data")
MAX_BINARY = 32 * 1024 * 1024


def pinned_text(name, expected):
    text = (DATA / name).read_text(encoding="utf-8-sig")
    if digest(text.encode()) != expected:
        raise ValueError(f"{name} SHA-256 mismatch; use the matching pilot release")
    return text


def registry(*, wayback=True, wayback_dir=None, skip_original_hosts=False, full=False):
    sources = pinned_text("sources.csv", "1f3de1168aac4e259b4456259fd6a480e783b513a82bf5628ff733c941ab8774")
    manifest = loads(pinned_text("manifest.json", "07f6b3abd09ebb10bebdbf8a3ac80aa88aa5fd95c4002b864c53fe40c84f2628"))
    rows = list(csv.DictReader(io.StringIO(sources)))
    if full:
        rows.extend(extend(manifest))
    groups = {task: [] for task in manifest["tasks"]}
    for item in manifest["materials"]:
        if "row" in item and rows[item["row"] - 1]["名称"] not in item["sources"]:
            raise ValueError(f"source does not match {item['id']}")
        groups[item["task"]].append(item)
    blocked_hosts = {urlsplit(row["URL"]).hostname for row in rows} if skip_original_hosts else set()
    return manifest, groups, Sources(rows, manifest, wayback=wayback, wayback_dir=wayback_dir, blocked_hosts=blocked_hosts)


class ResponseError(ValueError):
    def __init__(self, status):
        super().__init__(f"HTTP {status}")
        self.status = status


class TransportError(ValueError):
    pass


def download(address, limit):
    headers = {"User-Agent": "MT-Marathon-prepare/0.1", "Accept-Encoding": "identity"}
    archive = urlsplit(address).hostname == "web.archive.org"
    timeout = httpx.Timeout(32, connect=8) if archive else 32
    time.sleep(1 if archive else 0.55)
    deadline = time.monotonic() + (600 if archive and limit == MAX_BINARY else 120)
    try:
        client = proxy_client() if archive else None
        if client:
            stream = partial(proxy_stream, client)
        else:
            stream = partial(httpx.stream, verify=ssl.create_default_context(), trust_env=False)
        with stream("GET", address, follow_redirects=False, timeout=timeout, headers=headers) as response:
            if response.status_code != 200:
                raise ResponseError(response.status_code)
            raw = bytearray()
            for chunk in response.iter_bytes():
                if time.monotonic() >= deadline:
                    raise TransportError("download exceeds time limit")
                if len(raw) + len(chunk) > limit:
                    raise ValueError("download exceeds size limit")
                raw.extend(chunk)
            return bytes(raw)
    except (httpx.NetworkError, httpx.TimeoutException, httpx.ProxyError, httpx.RemoteProtocolError) as exc:
        raise TransportError(f"download failed: {type(exc).__name__}") from None
    except httpx.HTTPError as exc:
        raise ValueError(f"download failed: {type(exc).__name__}") from None


def chinaport_body(raw):
    try:
        body = loads(raw.decode("utf-8-sig"))["data"]["articleContent"]
        if not isinstance(body, str):
            raise ValueError
        return body.encode()
    except (KeyError, TypeError, ValueError, RecursionError):
        raise ValueError("unexpected China E-Port article response") from None


def original_layout(text, adapter, title):
    if adapter == "publication-label":
        publisher = title.partition("《")[0]
        stamp = re.search(r"([0-9]{4}-[0-9]{2}-[0-9]{2})来源：" + re.escape(publisher), text)
        if not stamp:
            raise ValueError("missing publication date or attribution")
        return f"{publisher}发布时间：{stamp[1]}\n{text}"
    if adapter == "wide-question":
        return text.replace("?", "？")
    if adapter == "narrow-parentheses":
        return text.translate(str.maketrans("（）；", "();"))
    if adapter == "abbreviation-parenthesis":
        return text.replace("（以下简称", "(以下简称")
    if adapter == "wide-numbering":
        return text.translate(str.maketrans(".,", "．，"))
    if adapter == "answer-label":
        return text.replace("A:", "答：")
    if adapter:
        raise ValueError("unrecognized source layout")
    return text


def source_items(items):
    by_row = {}
    for item in items:
        if "row" in item:
            by_row[item["row"]] = item
        for row in sorted({slot[0] for slot in item.get("slices", [])}):
            by_row.setdefault(row, item)
    return by_row


class Sources:
    def __init__(self, rows, manifest, *, wayback=True, wayback_dir=None, blocked_hosts=()):
        self.rows = rows
        self.wayback = wayback
        self.wayback_dir = wayback_dir
        self.blocked_hosts = blocked_hosts
        self.pdf = manifest["pdf"]
        self.editions = manifest["editions"]
        self.backups = manifest["backups"]
        self.adapters = manifest.get("adapters", {})
        self.replays = {row: replay_url(row, rows[row - 1]['URL']) for row in CAPTURES}
        for key, address in manifest.get('replays', {}).items():
            row = int(key)
            replay_timestamp(address, rows[row - 1]['URL'], row=row)
            self.replays[row] = address
        self.by_row = source_items(manifest["materials"])
        self.required = {}
        for item in manifest["materials"]:
            for slot in item.get("slices", []):
                self.required.setdefault(slot[0], set()).add(tuple(slot))
        self.fetched = {}
        self.failed_rows = {}
        self.texts = {}
        self.files = {}

    def validate(self, item, row, raw, adapter=None, *, backup=False):
        if item.get('verbatim') == 'pdf':
            if digest(raw) != item['sha256']:
                raise ValueError('original PDF SHA-256 mismatch')
            return raw
        if "row" in item:
            if adapter == "chinaport":
                raw = chinaport_body(raw)
            elif adapter not in (None, "utf8-html"):
                raise ValueError("unexpected reference format")
            return reconstruct(item, raw, alternate_html=adapter == "utf8-html")
        number = str(row)
        text = verified_source(raw, self.editions.get(number, {}), self.pdf.get(number))
        text = original_layout(text, adapter, self.rows[row - 1]["名称"])
        return self.validate_text(row, text, backup=backup)

    def validate_text(self, row, text, *, backup=False, replay=False):
        verify_edition(row, text, backup=backup, replay=replay)
        for slot in sorted(self.required[row]):
            passage(text, slot)
        return text

    def addresses(self, row):
        return [self.rows[row - 1]["URL"], *self.backups.get(str(row), [])]

    def replay_options(self, row):
        if row not in self.replays:
            return []
        original = self.rows[row - 1]['URL']
        return [self.replays[row], *(replay_url(row, original, stamp) for stamp in REPLAY_BACKUPS.get(row, ()))]

    def file_kind(self, row):
        key = self.by_row[row]["id"]
        if str(row) in self.pdf or key in PDF_RANGES or self.by_row[row].get('verbatim') == 'pdf':
            return "pdf"
        if key in BINARY_SHA256 or "docx" in self.editions.get(str(row), {}):
            return "docx"
        return "html"

    def fetch(self, row, rank):
        item = self.by_row[row]
        address = self.addresses(row)[rank - 1]
        adapter = self.adapters.get(address) if rank > 1 else None
        limit = MAX_HTML if self.file_kind(row) == "html" or adapter == "utf8-html" else MAX_BINARY
        raw = download(address, limit)
        result = self.validate(item, row, raw, adapter, backup=rank > 1)
        return result, {"bytes": len(raw), "sha256": digest(raw), "url_number": rank}

    def capture(self, row, address, *, directory=None):
        item = self.by_row[row]
        original = self.rows[row - 1]["URL"]
        stamp = replay_timestamp(address, original, row=row) if address is not None else None
        kind = self.file_kind(row)
        limit = MAX_HTML if kind == "html" else MAX_BINARY
        if directory is not None:
            raw = read_saved(directory, row, kind, limit)
        else:
            if not self.wayback or stamp is None:
                raise ValueError("no eligible online replay")
            try:
                raw = download(address, limit)
            except (ResponseError, TransportError) as exc:
                if isinstance(exc, TransportError) or exc.status in (403, 429, 451):
                    self.wayback = False
                    print(f"Wayback disabled for this run: {exc}", file=sys.stderr)
                raise
        hint = None
        saved_from = None
        if kind == "html":
            local_pin = directory is not None and address is not None and address == self.replays.get(row)
            text, saved_from = snapshot_text(raw, None if local_pin else address)
            local_original = directory is not None and saved_from == original
            if saved_from and not local_original:
                if local_pin and saved_from not in self.replay_options(row):
                    raise ValueError('saved URL must match the original URL or a registered Wayback snapshot exactly')
                hint = replay_timestamp(saved_from, original)
            if local_original:
                result = self.validate(item, row, raw)
            elif "row" in item:
                result = assemble(item, html_sections(item, text))
            else:
                result = self.validate_text(row, edition_body(text, self.editions.get(str(row), {})), replay=True)
        else:
            result = self.validate(item, row, raw)
        if directory is not None:
            receipt = {"source": f"local_{kind}", "capture_hint": hint}
            if address is None and saved_from and row in self.replays:
                receipt["usable_for_prepare"] = saved_from == original or saved_from in self.replay_options(row)
            return result, receipt
        return result, {"source": "wayback", "timestamp": stamp, "bytes": len(raw), "sha256": digest(raw)}

    def attempts(self, row):
        replay = self.replays.get(row)
        for index, address in enumerate(self.replay_options(row)):
            if not self.wayback:
                break
            yield 'Wayback backup' if index else 'Wayback', partial(self.capture, row, address)
        addresses = self.addresses(row)
        for rank, address in enumerate(addresses, 1):
            if urlsplit(address).hostname not in self.blocked_hosts:
                yield f"URL {rank}/{len(addresses)}", partial(self.fetch, row, rank)
        if self.wayback_dir is not None:
            yield f"local {self.file_kind(row).upper()}", partial(self.capture, row, replay, directory=self.wayback_dir)

    def extract(self, item, row):
        key = item["id"]
        errors = []
        for label, load in self.attempts(row):
            print(f"{item['task']}: {key} source {row}, {label}", file=sys.stderr, flush=True)
            try:
                result, receipt = load()
            except (ValueError, OSError) as exc:
                errors.append(f"{label}: {exc}")
                continue
            self.fetched[str(row)] = receipt
            return result
        if not errors:
            errors.append("all registered network sources are disabled for this run")
        if self.wayback_dir is None:
            errors.append(f"for a saved {row}.{self.file_kind(row)}, retry with --wayback-dir DIR")
        raise ValueError("; ".join(errors))

    def load_sources(self, items):
        needed = source_items(items)
        for row, item in needed.items():
            if row in self.texts or row in self.files or row in self.failed_rows:
                continue
            source = self.by_row[row]
            try:
                if "row" in source:
                    data = self.extract(source, row)
                    if source.get("verbatim") == "pdf" and row in self.required:
                        self.texts[row] = verified_source(data, {}, source)
                    self.files[row] = data
                else:
                    self.texts[row] = self.extract(item, row)
            except (ValueError, OSError) as exc:
                self.failed_rows[row] = str(exc)

        errors = [f"{item['id']} (source {row}): {self.failed_rows[row]}" for row, item in needed.items()
                  if row in self.failed_rows]
        if errors:
            raise ValueError("; ".join(errors))

    def material(self, item, root):
        if "row" in item:
            return self.files[item["row"]]
        try:
            return rebuild(item, self.texts, root)
        except ValueError as exc:
            raise ValueError(f"{item['id']}: {exc}") from None


def verify(task, root, expected):
    harbor.check(task, root)
    if digest(gzip.decompress(harbor.package(task, root))) != expected:
        raise ValueError("package SHA-256 mismatch; check the masked release version")


def prepare_task(root, task, items, expected, sources):
    output = root / "prepared"
    ready = output / "tasks" / task
    if any(path.is_symlink() for path in (output, ready.parent, ready, output / ".gitignore")):
        raise ValueError("unsafe prepared output path")
    if ready.exists():
        verify(task, output, expected)
        return False

    source = harbor.members(harbor.task_path(task, root))
    missing = {item["id"]: [prefix + "environment/assets/" + item["path"]
                            for prefix in ("", f"tests/eval/tasks/{task}/")] for item in items}
    destinations = {name for pair in missing.values() for name in pair}
    if any(name in destinations for name, path in source):
        raise ValueError("expected a masked task; refusing to use existing reference files")
    for item in items:
        if "slices" in item:
            try:
                read_template(item, root)
            except ValueError as exc:
                raise ValueError(f"{item['id']}: {exc}") from None

    sources.load_sources(items)
    output.mkdir(mode=0o700, exist_ok=True)
    ignore = output / ".gitignore"
    if not ignore.exists():
        with ignore.open("x", encoding="utf-8") as stream:
            stream.write("*\n")
    ready.parent.mkdir(mode=0o700, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".mtm-", dir=output) as temporary:
        stage = Path(temporary)
        target = stage / "tasks" / task
        for name, path in source:
            destination = target / name
            destination.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(path, destination)
        for item in items:
            key = item["id"]
            data = sources.material(item, root)
            for name in missing[key]:
                destination = target / name
                destination.parent.mkdir(parents=True, exist_ok=True)
                with destination.open("xb") as stream:
                    stream.write(data)
        verify(task, stage, expected)
        if ready.exists() or ready.is_symlink():
            raise ValueError("output appeared during preparation; refusing to overwrite it")
        target.rename(ready)
    return True


def print_manual_downloads(sources, root, selected, *, wayback, skip_original_hosts):
    directory = str(sources.wayback_dir or "runs/manual-downloads")
    print("\nManual downloads needed:", file=sys.stderr)
    print(f"Save one file per source in {directory} (create the directory if needed).", file=sys.stderr)
    if any(sources.file_kind(row) == "html" for row in sources.failed_rows):
        print("For HTML, save the exact original URL or a listed Wayback snapshot (including its timestamp) as HTML only.",
              file=sys.stderr)
    for row in sorted(sources.failed_rows):
        original, *alternates = sources.addresses(row)
        print(f"\n  Source {row}", file=sys.stderr)
        print(f"    Save as: {row}.{sources.file_kind(row)}", file=sys.stderr)
        print(f"    Original URL: {original}", file=sys.stderr)
        for address in sources.replay_options(row):
            print(f"    Wayback Machine snapshot URL: {address}", file=sys.stderr)
        for address in alternates:
            print(f"    Alternate URL: {address}", file=sys.stderr)

    command = ["python", "-m", "tools.mtm"]
    if root != ROOT:
        command.extend(["--root", str(root)])
    command.extend(["prepare", "--wayback-dir", directory])
    if selected is not None:
        command.extend(["--task", selected])
    if not wayback:
        command.append("--no-wayback")
    if skip_original_hosts:
        command.append("--no-original-hosts")
    print(f"\nRetry with:\n  {shlex.join(command)}", file=sys.stderr)


def main(root, selected=None, *, wayback=True, wayback_dir=None, skip_original_hosts=False):
    full = is_full(root)
    manifest, groups, sources = registry(wayback=wayback, wayback_dir=wayback_dir,
                                         skip_original_hosts=skip_original_hosts, full=full)
    if not full and (root / 'prepare_templates').is_dir() and (root / 'tasks').is_dir():
        if any(path.name not in groups for path in (root / 'tasks').iterdir() if path.is_dir()):
            raise ValueError('unexpected tasks in pilot; check full release marker')
    if selected is not None and selected not in groups:
        raise ValueError(f"unknown release task: {selected}")
    tasks = [selected] if selected is not None else list(groups)
    result = {"output": "prepared", "requested": len(tasks), "ready": [], "reused": [], "failed": {},
              "materials": [], "fetched": sources.fetched, "retained": []}
    for task in tasks:
        try:
            if task in manifest["blocked"]:
                raise ValueError(manifest["blocked"][task]["reason"])
            created = prepare_task(root, task, groups[task], manifest["tasks"][task], sources)
        except (ValueError, OSError) as exc:
            result["failed"][task] = str(exc)
            print(f"{task}: failed: {exc}", file=sys.stderr)
            continue
        if not created:
            result["reused"].append(task)
        result["ready"].append(task)
        if not groups[task]:
            result['retained'].append(task)
        result["materials"].extend(item["id"] for item in groups[task])
        print(f"{task}: verified" if created else f"{task}: already verified", file=sys.stderr)
    print(f"{len(result['ready'])}/{len(tasks)} ready in prepared/tasks", file=sys.stderr)
    if full:
        print(f"{len(result['retained'])} retained packages (no withheld assets)", file=sys.stderr)
    print(json.dumps(result, ensure_ascii=False), flush=True)
    if sources.failed_rows:
        print_manual_downloads(sources, root, selected, wayback=wayback, skip_original_hosts=skip_original_hosts)
    return int(bool(result["failed"]))
