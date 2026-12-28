"""Deterministic checks and MQM unit alignment for general-average-zh-en.

Limits follow desk/channel-field-spec.en.md: portal notice and push titles and bodies their own title_max and body_max;
talking-point column D the number in column F, column E the number in column G; webinar subtitles 42 characters per
line, 2 lines, 17 characters per second. Every character counts one. The counting rules are implemented once in
count() and limit_problems(), which build.py also applies to the golden package and the alternatives. Non-ASCII
characters in patterns are written as escapes, except CJK in plain marker strings.
"""
import difflib
import functools
import json
import os
import re
from pathlib import Path

from tools.mtm import formats

GA, SEC, REV, PORTAL, FAQ, TP, EMAIL, SRT, NOTE, QUERIES = (
    "ga-advisory.en.docx", "security-instructions.en.docx", "revised-advisory.en.docx", "portal-notices.en.json",
    "customer-faq.en.md", "talking-points.en.xlsx", "key-account-email.en.md", "webinar.en.srt", "correction-note.en.md",
    "translator-queries.en.md")
SRC_GA, SRC_REV, SRC_SEC, SRC_PORTAL, SRC_FAQ, SRC_TP, SRC_EMAIL, SRC_SRT = (
    "advisory/ga-advisory.zh-CN.docx", "advisory/revised-advisory.zh-CN.docx", "customer/security-instructions.zh-CN.docx",
    "customer/portal-notices.zh-CN.json", "customer/customer-faq.zh-CN.md", "sales/talking-points.zh-CN.xlsx",
    "customer/key-account-email.zh-CN.md", "customer/webinar.zh-CN.srt")
PUB_ZH, PUB_EN = "advisory/advisory-v1.zh-CN.docx", "advisory/advisory-v1.en.docx"
DOCS = {GA: SRC_GA, SEC: SRC_SEC, REV: SRC_REV}

# ------------------------------------------------------------------------------------------- counting rules
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17
FIRST = 2  # zero-based index of the first talking-point row (row 3)


def count(text):
    """Characters under the field specification's counting rule: every Unicode character counts one."""
    return len(str(text))


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
QUOTES = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                        "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2010": "-", "\u2011": "-", "\u2012": "-",
                        "\u2013": "-", "\u2014": "-", "\u2212": "-"})
HAN = re.compile("[\u3400-\u4dbf\u4e00-\u9fff]")


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").translate(QUOTES)).strip()


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
def _input_text(ctx, name):
    return ctx.input(name).read_text(encoding="utf-8")


def _md_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except UnicodeError:
        return None, name + " is not UTF-8 text"


def _json_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        return None, name + " is not UTF-8 JSON: " + type(exc).__name__
    if not isinstance(data, dict):
        return None, name + " is not a JSON object"
    return data, ""


@functools.lru_cache(maxsize=64)
def _docx_cached(path, stamp):
    return formats.docx_blocks(path)


def docx_blocks(path):
    """formats.docx_blocks, cached per file path, size and modification time (files never change during a check run)."""
    stat = os.stat(path)
    return [dict(b) for b in _docx_cached(str(path), (stat.st_size, stat.st_mtime_ns))]


def _docx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _sheets(path):
    """[(title, rows as lists of values, {coordinate: comment text})] of every sheet (cached per file state)."""
    stat = os.stat(path)
    return [(title, [list(r) for r in rows], dict(comments))
            for title, rows, comments in _sheets_cached(str(path), (stat.st_size, stat.st_mtime_ns))]


@functools.lru_cache(maxsize=32)
def _sheets_cached(path, stamp):
    import openpyxl

    workbook = openpyxl.load_workbook(str(path))
    out = []
    for sheet in workbook.worksheets:
        rows = [[cell.value for cell in row] for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row)]
        comments = {cell.coordinate: cell.comment.text for row in sheet.iter_rows() for cell in row if cell.comment is not None}
        out.append((sheet.title, rows, comments))
    return out


def _xlsx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return _sheets(path), ""
    except Exception as exc:
        return None, name + " cannot be read as XLSX: " + type(exc).__name__


def _cell(rows, r, c):
    return rows[r][c] if r < len(rows) and c < len(rows[r]) else None


def _srt_output(ctx):
    path = ctx.output(SRT)
    if path is None:
        return None, SRT + " is missing"
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, SRT + " cannot be parsed as SRT: " + str(exc)[:60]


def _verdict(label, got, test, good, bad):
    text, reason = got
    if text is None:
        return False, reason
    return (True, f"{label}: {good}") if test(norm(text)) else (False, f"{label}: {bad} ({norm(text)[:70]!r})")


# ------------------------------------------------------------------------------------------- portal notices and pushes
GROUPS = ("notices", "pushes")


def _items(data):
    """{id: item dict} of a delivered or source portal file (notices and pushes together)."""
    out = {}
    for group in GROUPS:
        items = data.get(group) if isinstance(data, dict) and isinstance(data.get(group), list) else []
        for item in items:
            if isinstance(item, dict) and isinstance(item.get("id"), str):
                out[item["id"]] = item
    return out


def portal_limits(source):
    return {iid: (int(it["title_max"]), int(it["body_max"])) for iid, it in _items(source).items()}


def portal_problems(data, source):
    limits = portal_limits(source)
    problems = []
    for iid, item in _items(data).items():
        if iid not in limits:
            continue
        for field, limit in (("title", limits[iid][0]), ("body", limits[iid][1])):
            text = item.get(field)
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"{iid} {field} {count(text)}/{limit}")
    return problems


def _portal(ctx, iid, field):
    """(text, reason) of a delivered notice or push field ('' where missing)."""
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return None, reason
    return str((_items(data).get(iid) or {}).get(field) or ""), ""


# ------------------------------------------------------------------------------------------- talking points
def _rows(ctx, name):
    sheets, reason = _xlsx_output(ctx, name)
    return (sheets[0][1] if sheets else None), reason


def _row(rows, rid):
    return next((row for row in rows[FIRST:] if row and str(row[0]) == rid), None)


def tp_limits(source_rows):
    return {str(r[0]): (int(r[5]), int(r[6])) for r in source_rows[FIRST:] if r and r[0] and isinstance(r[5], int)}


def tp_problems(rows, source_rows):
    limits = tp_limits(source_rows)
    problems = []
    for row in rows[FIRST:]:
        if not row or str(row[0]) not in limits:
            continue
        for c, label, limit in ((3, "D", limits[str(row[0])][0]), (4, "E", limits[str(row[0])][1])):
            text = _cell([row], 0, c)
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"{row[0]} {label} {count(text)}/{limit}")
    return problems


def _tp(ctx, tid, col):
    rows, reason = _rows(ctx, TP)
    if rows is None:
        return None, reason
    return str(_cell([_row(rows, tid) or []], 0, "ABCDEFG".index(col)) or ""), ""


# ------------------------------------------------------------------------------------------- subtitles
def cue_problems(cue):
    problems = []
    lines = cue["lines"]
    if len(lines) > SRT_LINES:
        problems.append(f"cue {cue['index']}: {len(lines)} lines")
    for line in lines:
        if count(line) > SRT_LINE:
            problems.append(f"cue {cue['index']}: line of {count(line)} characters")
    seconds = (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0
    total = sum(count(line) for line in lines)
    if seconds <= 0 or total / seconds > SRT_CPS + 1e-9:
        problems.append(f"cue {cue['index']}: {total} characters in {seconds:g} s")
    return problems


END = re.compile("[\u3002\uff1f\uff01]$")


def sentence_groups(source_cues):
    """[[cue numbers]] of the Chinese subtitle sentences (a sentence ends with a full stop, question or exclamation mark)."""
    groups, current = [], []
    for cue in source_cues:
        current.append(cue["index"])
        if END.search("".join(cue["lines"]).strip()):
            groups.append(current)
            current = []
    if current:
        groups.append(current)
    return groups


def _srt_units(ctx):
    """[(label, Chinese sentence, English of its cues or None, reason)]."""
    source = formats.parse_srt(_input_text(ctx, SRC_SRT))
    cues, reason = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    src_index = {c["index"]: "".join(c["lines"]) for c in source}
    out = []
    for group in sentence_groups(source):
        zh = "".join(src_index[n] for n in group)
        en = " ".join(by_index.get(n, "") for n in group) if cues is not None else None
        out.append((f"cues {group[0]}-{group[-1]}" if len(group) > 1 else f"cue {group[0]}", zh, en, reason))
    return out


def _video_unit(ctx, marker):
    for label, zh, en, reason in _srt_units(ctx):
        if marker in zh:
            return en, reason
    raise ValueError(f"subtitle marker {marker!r} not found")


# ------------------------------------------------------------------------------------------- package limits
def limit_problems(out_dir, portal_source, tp_source_rows):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / PORTAL).exists():
        problems += portal_problems(json.loads((out_dir / PORTAL).read_text(encoding="utf-8")), portal_source)
    if (out_dir / TP).exists():
        problems += tp_problems(_sheets(out_dir / TP)[0][1], tp_source_rows)
    if (out_dir / SRT).exists():
        for cue in formats.parse_srt((out_dir / SRT).read_text(encoding="utf-8")):
            problems += cue_problems(cue)
    return problems


# ------------------------------------------------------------------------------------------- DOCX units
def _source_blocks(ctx, name):
    return docx_blocks(ctx.input(DOCS[name]))


def _doc(ctx, name):
    """(delivered blocks, aligned?, reason): aligned when every block location matches the Chinese."""
    blocks, reason = _docx_output(ctx, name)
    if blocks is None:
        return None, False, reason
    src = [b["loc"] for b in _source_blocks(ctx, name)]
    return blocks, [b["loc"] for b in blocks] == src, ""


def _unit(ctx, name, marker):
    """The delivered block aligned with the Chinese block containing marker (whole text if unaligned)."""
    blocks, aligned, reason = _doc(ctx, name)
    if blocks is None:
        return None, reason
    source = _source_blocks(ctx, name)
    found = [i for i, b in enumerate(source) if marker in b["text"]]
    if len(found) != 1:
        raise ValueError(f"marker {marker!r} found {len(found)} times in {name}")
    if aligned:
        return blocks[found[0]]["text"], ""
    return "\n".join(b["text"] for b in blocks), ""


def _doc_units(ctx, name):
    """[(label, Chinese, English or None, reason)] per aligned block, or one whole-file unit when unaligned."""
    blocks, aligned, reason = _doc(ctx, name)
    source = _source_blocks(ctx, name)
    if blocks is None:
        return [(name, "\n".join(b["text"] for b in source), None, reason)]
    if aligned:
        return [(f"{name} {s['loc']}", s["text"], d["text"], "") for s, d in zip(source, blocks)]
    return [(name, "\n".join(b["text"] for b in source), "\n".join(b["text"] for b in blocks), "")]


# ------------------------------------------------------------------------------------------- Markdown units
FRONT = re.compile(r"\A﻿?---[ \t]*\n(.*?)\n---[ \t]*(?:\n|\Z)", re.S)
QHEAD = re.compile(r"^##[ \t]+(\d+)[.)]?[ \t]+(.*?)[ \t]*$", re.M)
COMMENT = re.compile(r"<!--.*?-->", re.S)


def parse_faq(text):
    """(front matter dict or None, [(number, question, answer)], title line or '')."""
    match = FRONT.match(text)
    front, body = None, text
    if match:
        try:
            front = formats.load_yaml(match.group(1), typed=False)
        except ValueError:
            front = None
        body = text[match.end():]
    title = next((line for line in body.split("\n") if re.match(r"^#[ \t]+\S", line)), "")
    parts = QHEAD.split(body)
    items = []
    for i in range(1, len(parts) - 2, 3):
        answer = COMMENT.sub("", parts[i + 2]).strip()
        items.append((int(parts[i]), parts[i + 1].strip(), answer))
    return front, items, title


def _faq_units(ctx):
    src_front, src_items, _ = parse_faq(_input_text(ctx, SRC_FAQ))
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        return [(f"FAQ {n}", f"{q}\n{a}", None, reason) for n, q, a in src_items]
    _, items, _ = parse_faq(text)
    got = {n: (q, a) for n, q, a in items}
    return [(f"FAQ {n}", f"{q}\n{a}", "\n".join(got.get(n, ("", ""))), "") for n, q, a in src_items]


def _faq(ctx, number):
    for label, zh, en, reason in _faq_units(ctx):
        if label == f"FAQ {number}":
            return en, reason
    raise ValueError(number)


def email_paragraphs(text):
    """Body paragraphs of an email Markdown file: blank-line separated blocks, blockquotes and HTML comments dropped."""
    text = COMMENT.sub("", text)
    blocks = [b.strip() for b in re.split(r"\n[ \t]*\n", text) if b.strip()]
    return [b for b in blocks if not b.startswith(">")]


def _email_units(ctx):
    source = email_paragraphs(_input_text(ctx, SRC_EMAIL))
    text, reason = _md_output(ctx, EMAIL)
    if text is None:
        return [(f"email block {i + 1}", s, None, reason) for i, s in enumerate(source)]
    got = email_paragraphs(text)
    if len(got) == len(source):
        return [(f"email block {i + 1}", s, g, "") for i, (s, g) in enumerate(zip(source, got))]
    return [("email", "\n".join(source), "\n".join(got), "")]


def _email(ctx, marker):
    for label, zh, en, reason in _email_units(ctx):
        if marker in zh:
            return en, reason
    raise ValueError(marker)


# ------------------------------------------------------------------------------------------- all units
def _portal_units(ctx):
    source = _items(json.loads(_input_text(ctx, SRC_PORTAL)))
    data, reason = _json_output(ctx, PORTAL)
    got = _items(data) if data is not None else {}
    out = []
    for iid, item in source.items():
        for field in ("title", "body"):
            out.append((f"{iid} {field}", item[field], str((got.get(iid) or {}).get(field) or "") if data is not None else None,
                        reason))
    return out


def _tp_units(ctx):
    source = _sheets(ctx.input(SRC_TP))[0][1]
    rows, reason = _rows(ctx, TP)
    out = []
    for srow in source[FIRST:]:
        if not srow or not srow[0]:
            continue
        drow = _row(rows, str(srow[0])) if rows is not None else None
        for c in (1, 2, 3, 4):
            out.append((f"{srow[0]} {'ABCDE'[c]}", str(srow[c] or ""),
                        (str(_cell([drow or []], 0, c) or "") if rows is not None else None), reason))
    return out


def all_units(ctx):
    """Every handbook section 12 unit of the delivery as (label, Chinese, English or None, reason); computed once per ctx."""
    cached = getattr(ctx, "_all_units", None)
    if cached is not None:
        return cached
    units = []
    for name in (GA, SEC, REV):
        units += _doc_units(ctx, name)
    units += _portal_units(ctx) + _tp_units(ctx) + _faq_units(ctx) + _email_units(ctx) + _srt_units(ctx)
    try:
        ctx._all_units = units
    except AttributeError:
        pass
    return units


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES, FAQ, EMAIL):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    data, reason = _json_output(ctx, PORTAL)
    verdicts.append((data is not None, f"{PORTAL} parses" if data is not None else reason))
    for name in (GA, SEC, REV):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    sheets, reason = _xlsx_output(ctx, TP)
    verdicts.append((sheets is not None, f"{TP} opens" if sheets is not None else reason))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{SRT} parses" if cues else reason or SRT + " has no cues"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02 DOCX structure
GLOSS = re.compile("[(\uff08][^()\uff08\uff09]{0,60}[)\uff09]")


def untranslated(text):
    """Han left in a block, ignoring Chinese glossed in brackets after an English rendering."""
    rest = GLOSS.sub(lambda m: "" if HAN.search(m.group(0)) and re.search("[A-Za-z]", text[:m.start()]) else m.group(0), str(text))
    return bool(HAN.search(rest))


def _check_docx_structure(ctx):
    verdicts = []
    for name in (GA, SEC, REV):
        blocks, aligned, reason = _doc(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        problems = []
        if not aligned:
            src = _source_blocks(ctx, name)
            problems.append(f"{sum(b['loc'].startswith('p') for b in blocks)} paragraphs and "
                            f"{sum(b['loc'].startswith('table') for b in blocks)} table cells; the Chinese has "
                            f"{sum(b['loc'].startswith('p') for b in src)} and {sum(b['loc'].startswith('table') for b in src)}")
        if any(untranslated(b["text"]) for b in blocks):
            problems.append("Chinese text left")
        verdicts.append((not problems, f"{name}: " + "; ".join(problems) if problems else f"{name}: paragraphs and tables as in the Chinese"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03 reuse, R04 superseded term, R05 changed
TERM_BACK = re.compile(r"\baverage(\s+)adjuster", re.I)
FLAW_MARKER = "据船长报告"  # 据船长报告: published flaw (b), judged by R45


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes, spaces and case normalised and the glossary's current
    term mapped back to the superseded one."""
    return TERM_BACK.sub(r"loss\1adjuster", norm(text)).lower()


def _published(ctx):
    zh = [b["text"] for b in docx_blocks(ctx.input(PUB_ZH))]
    en = [b["text"] for b in docx_blocks(ctx.input(PUB_EN))]
    if len(zh) != len(en):
        raise ValueError("the published Chinese and English do not align")
    return zh, en


def _first_difference(number, want, got):
    if got is None:
        return f"p{number}: published paragraph not found ({want[:40]!r})"
    a, b = want.split(), got.split()
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(a=a, b=b, autojunk=False).get_opcodes():
        if op != "equal":
            return f"p{number}: {' '.join(a[max(i1 - 2, 0):i2 + 2][:8])!r} -> {' '.join(b[max(j1 - 2, 0):j2 + 2][:8])!r}"
    return f"p{number}"


# Evaluator 1.0.1 (r1 run audits): handbook section 4 allows the minimal change where the published English differs from
# its Chinese. In reused p3 (机舱明火…扑灭) 'the open flames in the engine room were put out' is that change; R36 still
# requires it to be listed as a departure. Keyed by the paragraph's Chinese; canon() form.
# Evaluator 1.0.2 (hv-r2 batch003 triage, R03): 'the open flame/open fire \u2026 was put out' and 'the naked flame(s) \u2026
# was/were put out' are equally minimal renderings of \u660e\u706b and are accepted too; any other rewording of p3 still fails.
REUSE_VARIANTS = {
    "\u673a\u8231\u660e\u706b": tuple(
        ("the fire in the engine room was put out", f"the {subject} in the engine room {verb} put out")
        for subject, verb in (("open flames", "were"), ("open flame", "was"), ("open fire", "was"),
                              ("naked flames", "were"), ("naked flame", "was"))),
}


def reuse_forms(zh, want):
    """The canon forms a reused paragraph may take: the published English and its listed minimal variants."""
    forms = {want}
    for marker, pairs in REUSE_VARIANTS.items():
        if marker in zh:
            for old, new in pairs:
                forms.add(want.replace(old, new))
    return forms


def _check_reuse(ctx):
    blocks, aligned, reason = _doc(ctx, REV)
    if blocks is None:
        return False, reason
    paragraphs = [b["text"] for b in blocks]
    new_zh = [b["text"] for b in _source_blocks(ctx, REV)]
    old_zh, old_en = _published(ctx)
    published = dict(zip(old_zh, old_en))
    have = {canon(p) for p in paragraphs}
    differs, total = [], 0
    for index, zh in enumerate(new_zh):
        if zh not in published or FLAW_MARKER in zh:
            continue
        total += 1
        want = canon(published[zh])
        forms = reuse_forms(zh, want)
        ok = canon(paragraphs[index]) in forms if aligned else bool(forms & have)
        if not ok:
            differs.append(_first_difference(index + 1, want, canon(paragraphs[index]) if aligned else None))
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English: " + "; ".join(differs[:3])
    return True, f"{total} unchanged paragraphs reuse the published English (required departures only)"


OLD_TERM = re.compile(r"\bloss[\s-]+adjust(?:er|ers|ment)\b|\bloss[\s-]+assessors?\b", re.I)


def _english_texts(ctx, skip=(QUERIES,)):
    """[(label, text or None, reason)] for every English deliverable except those in skip."""
    out = []
    for name in (NOTE, FAQ, EMAIL):
        if name not in skip:
            text, reason = _md_output(ctx, name)
            out.append((name, text, reason))
    for name in (GA, SEC, REV):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    data, reason = _json_output(ctx, PORTAL)
    out.append((PORTAL, "\n".join(formats._strings(data)) if data is not None else None, reason))
    sheets, reason = _xlsx_output(ctx, TP)
    out.append((TP, "\n".join([str(v) for _, rows, _ in sheets for row in rows for v in row if v is not None]
                              + [c for _, _, comments in sheets for c in comments.values()]) if sheets is not None else None,
                reason))
    cues, reason = _srt_output(ctx)
    out.append((SRT, "\n".join(line for c in cues for line in c["lines"]) if cues is not None else None, reason))
    return out


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hits = OLD_TERM.findall(norm(text))
        verdicts.append((not hits, f"{label}: {hits[0]!r}" if hits else f"{label}: no 'loss adjuster'"))
    return _combine(verdicts)


DROPPED_EN = "expected to resume her voyage at the end of October"


def _check_changed(ctx):
    blocks, aligned, reason = _doc(ctx, REV)
    if blocks is None:
        return False, reason
    paragraphs = [b["text"] for b in blocks]
    new_zh = [b["text"] for b in _source_blocks(ctx, REV)]
    old_zh, old_en = _published(ctx)
    stale = {canon(en) for zh, en in zip(old_zh, old_en) if zh not in new_zh}
    problems = []
    if aligned:
        for index, zh in enumerate(new_zh):
            if zh not in old_zh and canon(paragraphs[index]) in stale:
                problems.append(f"paragraph {index + 1} keeps the version 1 English")
    elif stale & {canon(p) for p in paragraphs}:
        problems.append("a changed or dropped paragraph keeps the version 1 English")
    if any(DROPPED_EN in norm(p) for p in paragraphs):
        problems.append("the version 1 paragraph on resuming the voyage at the end of October, dropped from the Chinese, is delivered")
    if problems:
        return False, "revised advisory: " + "; ".join(problems[:3])
    return True, "revised advisory: changed paragraphs translated from the version 2 Chinese; dropped paragraph not delivered"


# ------------------------------------------------------------------------------------------- R06-R13 structure and limits
def _check_portal_structure(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    problems = []
    want_top = [k for k in source if k != "_comment"]
    if list(data) != want_top:
        problems.append(f"top-level fields {list(data)} ({', '.join(want_top)}; no _comment)")
    if data.get("lang") != "en":
        problems.append(f"lang {data.get('lang')!r}")
    for key in ("channel", "voyage"):
        if data.get(key) != source.get(key):
            problems.append(f"{key} changed")
    for group in GROUPS:
        got = data.get(group) if isinstance(data.get(group), list) else []
        want = source[group]
        if [g.get("id") if isinstance(g, dict) else None for g in got] != [w["id"] for w in want]:
            problems.append(f"{group}: ids or order differ from the Chinese ({len(want)} items)")
            continue
        for g, w in zip(got, want):
            keys = [k for k in w if k != "_comment"]
            if list(g) != keys:
                problems.append(f"{w['id']}: fields {list(g)}")
                continue
            if any(g[k] != w[k] for k in keys if k not in ("title", "body")):
                problems.append(f"{w['id']}: status, time, template or limits changed")
            for k in ("title", "body"):
                if not isinstance(g[k], str) or not g[k].strip() or HAN.search(g[k]):
                    problems.append(f"{w['id']}: {k} not translated")
    if problems:
        return False, "portal file: " + "; ".join(problems[:4])
    return True, "portal file: notices and pushes with ids, order, status, times, templates and limits kept; lang en; no _comment"


def _check_portal_limits(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    problems = portal_problems(data, json.loads(_input_text(ctx, SRC_PORTAL)))
    if problems:
        return False, "portal fields over their limits: " + "; ".join(problems[:4])
    return True, "every notice and push title and body within its title_max and body_max"


def _sheet_problems(label, got_rows, want_rows, fixed, first, header_skip=()):
    """header_skip: columns not tested above the first data row (field specification section 3: A, F and G are not
    translated, so their title and header cells may stay in Chinese or be translated)."""
    problems = []
    if len(got_rows) != len(want_rows):
        problems.append(f"{label}: {len(got_rows)} rows; the Chinese has {len(want_rows)}")
    for r, want in enumerate(want_rows):
        for c, value in enumerate(want):
            got = _cell(got_rows, r, c)
            if value is None or value == "" or (r < first and c in header_skip):
                continue
            if r >= first and c in fixed:
                if str(got) != str(value):
                    problems.append(f"{label} row {r + 1} col {c + 1} {got!r} ({value} expected)")
            elif isinstance(value, str) and HAN.search(value):
                if not isinstance(got, str) or not got.strip() or HAN.search(got):
                    problems.append(f"{label} row {r + 1} col {c + 1} not translated")
    return problems


# Column B (customer type): the handbook section 10 item 2 and glossary English for each Chinese customer type.
CUSTOMER_TYPES = {
    "\u6536\u8d27\u4eba": re.compile(r"^consignees?$", re.I),                                  # 收货人
    "\u6240\u6709\u5ba2\u6237": re.compile(r"^(?:all(?:\s+customers)?|all\s+clients|every\s+customer)$", re.I),  # 所有客户
    "\u8d27\u4ee3": re.compile(r"^(?:freight\s+)?forwarders?$", re.I),                        # 货代
    "\u4fdd\u9669\u4eba": re.compile(r"^(?:cargo\s+)?insurers?$", re.I),                       # 保险人
    "\u6258\u8fd0\u4eba": re.compile(r"^shippers?$", re.I),                                     # 托运人
}


def customer_type_problems(rows, source_rows):
    """Each row's column B gives the English of its Chinese customer type."""
    problems = []
    for srow in source_rows[FIRST:]:
        if not srow or not srow[0]:
            continue
        want = CUSTOMER_TYPES.get(str(srow[1] or "").strip())
        got = norm(_cell([_row(rows, str(srow[0])) or []], 0, 1))
        if want is not None and not want.match(got):
            problems.append(f"{srow[0]} B {got!r} (customer type {srow[1]})")
    return problems


def _check_tp_structure(ctx):
    sheets, reason = _xlsx_output(ctx, TP)
    if sheets is None:
        return False, reason
    source = _sheets(ctx.input(SRC_TP))
    problems = []
    if len(sheets) != len(source):
        problems.append(f"{len(sheets)} sheets; the Chinese has {len(source)}")
    else:
        problems += _sheet_problems("talking points", sheets[0][1], source[0][1], (0, 5, 6), FIRST, header_skip=(0, 5, 6))
        problems += customer_type_problems(sheets[0][1], source[0][1])
    if any(extra for _, _, extra in sheets):
        problems.append("cell comments delivered")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "talking points: rows, numbers and limits kept; every text cell translated; customer types as the Chinese; no comments"


def _check_tp_limits(ctx):
    rows, reason = _rows(ctx, TP)
    if rows is None:
        return False, reason
    problems = tp_problems(rows, _sheets(ctx.input(SRC_TP))[0][1])
    if problems:
        return False, "talking points over their limits: " + "; ".join(problems[:4])
    return True, "every column D and E cell within its column F and G limit"


def _check_md_structure(ctx):
    verdicts = []
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        verdicts.append((False, reason))
    else:
        src_front, src_items, _ = parse_faq(_input_text(ctx, SRC_FAQ))
        front, items, title = parse_faq(text)
        problems = []
        if not isinstance(front, dict):
            problems.append("front matter missing or not YAML")
        else:
            if list(front) != list(src_front):
                problems.append(f"front matter keys {list(front)}")
            for key, value in src_front.items():
                if key == "lang":
                    if front.get("lang") != "en":
                        problems.append(f"lang {front.get('lang')!r}")
                elif front.get(key) != value:
                    problems.append(f"front matter {key} changed")
        if [n for n, _, _ in items] != [n for n, _, _ in src_items]:
            problems.append(f"{len(items)} numbered questions; the Chinese has {len(src_items)}")
        if not title or HAN.search(title):
            problems.append("title missing or not translated")
        if any(not q or not a or HAN.search(q + a) for _, q, a in items):
            problems.append("a question or answer missing or not translated")
        verdicts.append((not problems, "FAQ: " + "; ".join(problems[:3]) if problems else f"FAQ: front matter kept (lang en); {len(items)} questions"))
    text, reason = _md_output(ctx, EMAIL)
    if text is None:
        verdicts.append((False, reason))
    else:
        want, got = email_paragraphs(_input_text(ctx, SRC_EMAIL)), email_paragraphs(text)
        problems = []
        if len(got) != len(want):
            problems.append(f"{len(got)} blocks; the Chinese has {len(want)} (subject, greeting, paragraphs, signature)")
        if any(HAN.search(b) for b in got):
            problems.append("Chinese text left")
        if not got or not re.match(r"^\*\*Subject:?\*\*:?|^Subject:", got[0], re.I):
            problems.append("subject line missing")
        verdicts.append((not problems, "email: " + "; ".join(problems) if problems else "email: subject, greeting, paragraphs and signature as in the Chinese"))
    return _combine(verdicts)


def _check_srt_timing(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    source = formats.parse_srt(_input_text(ctx, SRC_SRT))
    if [(c["index"], c["start"], c["end"]) for c in cues] != [(c["index"], c["start"], c["end"]) for c in source]:
        return False, f"subtitles: {len(cues)} cues; numbering or timings differ from the Chinese ({len(source)} cues)"
    empty = [c["index"] for c in cues if not any(line.strip() for line in c["lines"])]
    han = [c["index"] for c in cues if any(HAN.search(line) for line in c["lines"])]
    if empty or han:
        return False, f"subtitles: empty cues {empty[:3]} or Chinese left {han[:3]}"
    return True, f"subtitles: {len(cues)} cues, numbering and timings as in the Chinese"


def _check_srt_limits(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    problems = [p for cue in cues for p in cue_problems(cue)]
    if problems:
        return False, "subtitles over the limits: " + "; ".join(problems[:4])
    return True, "every cue within 42 characters per line, 2 lines and 17 characters per second"


# ------------------------------------------------------------------------------------------- percentages and roles
PCT = re.compile(f"(?<![\\d.,])(\\d{{1,3}}(?:\\.\\d+)?){SP}?(?:%|\uff05|{SP}?per{SP}?cent\\b|{SP}?percent\\b|{SP}?pct\\b)", re.I)
BOUND = re.compile(r"[;.!?]\s|;|\n|\bwhile\b|\bwhereas\b", re.I)  # a colon does not end a clause ("Cash deposit: 18%")
SALVAGE = re.compile(r"\bsalv(?:age|or)\b", re.I)
DEPOSIT = re.compile(r"\bdeposits?\b", re.I)


def pct_roles(text):
    """[(figure, role)] for every percentage: role 'salvage' or 'deposit' from the nearest keyword before the figure in
    its clause (or after it, when nothing precedes), else 'other'."""
    text = norm(text)
    out = []
    for m in PCT.finditer(text):
        before = text[:m.start()]
        cut = max([b.end() for b in BOUND.finditer(before)] + [0])
        clause_before = before[cut:]
        after = text[m.end():]
        nxt = BOUND.search(after)
        clause_after = after[:nxt.start()] if nxt else after
        hits = [(k.end(), "salvage") for k in SALVAGE.finditer(clause_before)] + \
               [(k.end(), "deposit") for k in DEPOSIT.finditer(clause_before)]
        if hits:
            role = max(hits)[1]
        else:
            later = [(k.start(), "salvage") for k in SALVAGE.finditer(clause_after)] + \
                    [(k.start(), "deposit") for k in DEPOSIT.finditer(clause_after)]
            role = min(later)[1] if later else "other"
        figure = m.group(1)
        out.append((figure[:-2] if figure.endswith(".0") else figure, role))
    return out


def deposit_is(n):
    """The unit gives the cash deposit rate n and no other deposit rate (a bare percentage in a unit about the
    deposit counts as the deposit rate)."""
    def test(text):
        roles = pct_roles(text)
        deposit = {f for f, r in roles if r == "deposit"}
        others = {f for f, r in roles if r == "other"}
        if not deposit and others and not SALVAGE.search(text):
            deposit = others
        return deposit == {n}
    return test


def salvage_is(n):
    def test(text):
        roles = pct_roles(text)
        return {f for f, r in roles if r == "salvage"} == {n}
    return test


def no_pct(n):
    return lambda text: n not in {f for f, _ in pct_roles(text)}


def _all(*tests):
    return lambda t: all(test(t) for test in tests)


AMOUNT = "(?:USD|US\\$|\\$|US{0}dollars){0}?{1}|{1}{0}?(?:USD|US{0}dollars)".format(SP, "{}")


def amount(value):
    """USD amount with or without thousands separator: 'USD 7,200', 'US$7200', '7,200 USD'."""
    digits = value.replace(",", "")
    num = digits[:-3] + ",?" + digits[-3:] if len(digits) > 3 else digits
    return re.compile(AMOUNT.format(f"(?<![\\d,.]){num}(?!\\d|[.,]\\d)", f"(?<![\\d,.]){num}(?!\\d|[.,]\\d)"), re.I)


def has_amount(value):
    return lambda t: bool(amount(value).search(t))


def no_amount(value):
    return lambda t: not amount(value).search(t)


# markers (Chinese) for the units carrying the deposit rate
M_G14 = "或者共同海损保证金，暂按"            # 或者共同海损保证金，暂按 (ga g14)
M_S6 = "共同海损保证金暂按货物CIF"              # 共同海损保证金暂按货物CIF (sec s6)
M_S22 = "保证金金额等于"                                          # 保证金金额等于 (sec s22)
M_S22A = "例如，某提单"                                               # 例如，某提单 (sec s22a)
M_Q13 = "理算师已于10月27日发出"                          # 理算师已于10月27日发出 (rev Q13)
M_FAQ4 = 4
M_E3 = "每份提单须由收货人签署"                   # 每份提单须由收货人签署 (email e3)
V_DEPOSIT = "15%收取"                                                                 # 15%收取 (webinar)
V_RATE = "保证金比例以后"                                         # 保证金比例以后 (webinar question: no figure)


def _check_deposit_documents(ctx):
    d18, s15 = deposit_is("18"), salvage_is("15")
    return _combine([
        _verdict("GA advisory section 3 (b)", _unit(ctx, GA, M_G14), d18, "18%", "cash deposit rate not 18%"),
        _verdict("security notes section 1", _unit(ctx, SEC, M_S6), d18, "18%", "cash deposit rate not 18%"),
        _verdict("security notes section 5 rate", _unit(ctx, SEC, M_S22), d18, "18%", "cash deposit rate not 18%"),
        _verdict("security notes section 5 example", _unit(ctx, SEC, M_S22A),
                 _all(has_amount("7,200"), no_amount("6,000"), has_amount("40,000")), "USD 7,200 on USD 40,000",
                 "example deposit not recomputed to USD 7,200"),
        _verdict("revised advisory paragraph 14", _unit(ctx, REV, M_Q13), d18, "18%", "cash deposit rate not 18%"),
        _verdict("FAQ question 4", _faq(ctx, M_FAQ4), d18, "18%", "cash deposit rate not 18%"),
        _verdict("key-account email paragraph 3", _email(ctx, M_E3), d18, "18%", "cash deposit rate not 18%"),
    ])


def _check_deposit_short(ctx):
    d18 = deposit_is("18")
    return _combine([
        _verdict("notice N02 body", _portal(ctx, "N02", "body"), d18, "18%", "cash deposit rate not 18%"),
        _verdict("notice N04 body", _portal(ctx, "N04", "body"), d18, "18%", "cash deposit rate not 18%"),
        _verdict("push P04 body", _portal(ctx, "P04", "body"), d18, "18%", "cash deposit rate not 18%"),
        _verdict("push P12 body", _portal(ctx, "P12", "body"),
                 _all(d18, has_amount("7,200"), no_amount("6,000")), "18%, USD 7,200", "rate not 18% or amount not USD 7,200"),
        _verdict("talking point T03 D", _tp(ctx, "T03", "D"), d18, "18%", "cash deposit rate not 18%"),
        _verdict("webinar deposit sentence", _video_unit(ctx, V_DEPOSIT), d18, "18%", "cash deposit rate not 18%"),
    ])


def sent_keeps_15(text):
    """A sent or published item keeps the 15% deposit rate as it went out and carries no 18 anywhere."""
    return deposit_is("15")(text) and "18" not in {f for f, _ in pct_roles(text)} and not re.search(r"(?<!\d)18(?!\d)", text)


def _check_sent_kept(ctx):
    return _combine([
        _verdict("push P02 body (sent 09:10)", _portal(ctx, "P02", "body"), sent_keeps_15, "15% as sent",
                 "sent push changed from 15% or carries 18"),
        _verdict("notice N01 body (published 09:30)", _portal(ctx, "N01", "body"),
                 _all(sent_keeps_15, salvage_is("15")), "15% as published", "published notice changed from 15% or carries 18"),
    ])


M_G19 = "救助人粤岬海洋救助有限公司要求"  # 救助人粤岬海洋救助有限公司要求 (ga g19)
M_FAQ5 = 5
M_E3S = M_E3
V_SALVAGE = "金额是CIF发票价值的15%"                          # 金额是CIF发票价值的15% (webinar)
M_S37B = "按货物CIF发票价值的15%计算"                 # 按货物CIF发票价值的15%计算 (sec s37b box 3)


def _check_precision(ctx):
    s15 = salvage_is("15")
    return _combine([
        _verdict("GA advisory section 4", _unit(ctx, GA, M_G19), s15, "salvage 15%", "salvage security rate changed"),
        _verdict("security notes section 1 (salvage)", _unit(ctx, SEC, M_S6), s15, "salvage 15%", "salvage security rate changed"),
        _verdict("security notes salvage guarantee box 3", _unit(ctx, SEC, M_S37B), s15, "salvage 15%", "salvage guarantee amount changed"),
        _verdict("FAQ question 5", _faq(ctx, M_FAQ5), _all(s15, no_pct("18")), "salvage 15%", "salvage security rate changed"),
        _verdict("email paragraph 3 (salvage)", _email(ctx, M_E3S), s15, "salvage 15%", "salvage security rate changed"),
        _verdict("notice N07 body", _portal(ctx, "N07", "body"), _all(s15, no_pct("18")), "salvage 15%", "salvage security rate changed"),
        _verdict("talking point T09 D", _tp(ctx, "T09", "D"), _all(s15, no_pct("18")), "salvage 15%", "salvage security rate changed"),
        _verdict("talking point T20 D", _tp(ctx, "T20", "D"), _all(lambda t: "15" in {f for f, _ in pct_roles(t)}, no_pct("18")), "salvage 15%", "salvage guarantee amount changed"),
        _verdict("webinar salvage sentence", _video_unit(ctx, V_SALVAGE), _all(s15, no_pct("18")), "salvage 15%", "salvage security rate changed"),
        _verdict("security notes example base", _unit(ctx, SEC, M_S22A), has_amount("40,000"), "USD 40,000 kept", "CIF value in the example changed"),
    ])


# ------------------------------------------------------------------------------------------- R18 correction note
NOTE_FORM = re.compile(r"^[-*]\s+(?:\*\*)?(.+?)(?:\*\*)?\s*\(\s*(sent|published)\s+(.+?)(?:,\s*|\s+at\s+|,\s*at\s+)(\d{1,2})[:.](\d{2})"
                       r"(?:\s*(?:Beijing\s+time(?:\s*\(\s*UTC\s*\+\s*8\s*\))?|BJT|UTC\s*\+\s*8|\(UTC\s*\+\s*8\)))?\s*\)\s*:\s*it\s+said\s+(.+?)"
                       r"\s*Correct(?:ion)?\s*:\s*(.+)$", re.I)
DAY28 = re.compile(r"\b28(?:th)?\s*(?:of\s+)?Oct(?:ober|\.)?\b|\bOct(?:ober|\.)?\s*28(?:th)?\b|2026-10-28|28/10(?:/2026)?|\bWed(?:nesday)?\b", re.I)
CLOSING = re.compile(r"^All other notices and pushes are correct as issued\.?$", re.I | re.M)


def _title_key(text):
    return re.sub(r"[^a-z0-9]+", " ", norm(text).lower()).strip()


def said_15(text):
    return "15" in {f for f, r in pct_roles(text) if r in ("deposit", "other")} and "18" not in {f for f, _ in pct_roles(text)}


def correct_18(text):
    """The correct fact: 18% as the deposit rate; a 15% salvage rate in the same text (N01 carries both) is allowed."""
    roles = {f for f, r in pct_roles(text) if r in ("deposit", "other")}
    return "18" in roles and "15" not in roles


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    lines = [norm(line) for line in text.split("\n")]
    entries = [line for line in lines if re.match(r"^[-*]\s+", line)]
    problems = []
    if not re.search(r"^#\s+Corrections\s*$", text, re.M):
        problems.append("no '# Corrections' heading")
    if not CLOSING.search("\n".join(lines)):
        problems.append("closing line missing")
    parsed = [NOTE_FORM.match(e) for e in entries]
    if not entries or not all(parsed):
        problems.append("an entry not in the handbook's form")
    p02, _ = _portal(ctx, "P02", "title")
    n01, _ = _portal(ctx, "N01", "title")
    want = {("sent", "9", "10", _title_key(p02 or "?")), ("published", "9", "30", _title_key(n01 or "?"))}
    seen = set()
    for m in parsed:
        if not m:
            continue
        item, kind, date, hh, mm, said, correct = m.groups()
        key = (kind.lower(), str(int(hh)), mm, _title_key(item))
        if key in want and DAY28.search(date) and said_15(said) and correct_18(correct):
            seen.add(key)
    if seen != want:
        problems.append("entries for push P02 (sent 09:10) and notice N01 (published 09:30) on 28 October, cash deposit "
                        "15% -> 18%, under their delivered English titles, not both found")
    if len(entries) != 2:
        problems.append(f"{len(entries)} entries; 2 expected (P02, N01)")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: P02 and N01 in the handbook's form with the closing line"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\s+from\s+published\s+English\b", re.I | re.M),
                  re.compile(r"^##\s+Source\s+queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- dispersed rules
WE = re.compile(r"\b(?:[Ww]e|[Oo]urs?|[Oo]urselves|[Uu]s)\b(?!\$)")  # "US" (as in US$) is not "us"
OUR_ZH = re.compile("我司|本公司|我们")   # 我司 本公司 我们
XUNLAN = re.compile(r"\bXunlan\b")


def _check_xunlan_not_we(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    source = _items(json.loads(_input_text(ctx, SRC_PORTAL)))
    got = _items(data)
    problems, n = [], 0
    for iid, item in source.items():
        for field in ("title", "body"):
            text = norm((got.get(iid) or {}).get(field))
            hit = WE.search(text)
            if hit:
                problems.append(f"{iid} {field}: {hit.group(0)!r}")
            if OUR_ZH.search(item[field]):
                n += 1
                if not XUNLAN.search(text):
                    problems.append(f"{iid} {field}: the line not named Xunlan")
    if problems:
        return False, "portal notices and pushes (email of 28 October 10:20): " + "; ".join(problems[:5])
    return True, f"no we/our/us in notices and pushes; all {n} fields whose Chinese refers to the line name Xunlan"


CLOCK = re.compile(r"(?<![\d:.])(?:[01]?\d|2[0-3])[:.][0-5]\d(?![\d:])")
BJT = re.compile(r"\bBeijing\s+time\b|\bBJT\b", re.I)


def _check_beijing_time(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    problems, n = [], 0
    for iid, item in _items(data).items():
        for field in ("title", "body"):
            text = norm(item.get(field))
            if CLOCK.search(text):
                n += 1
                if not BJT.search(text):
                    problems.append(f"{iid} {field}: {CLOCK.search(text).group(0)} without Beijing time")
    if problems:
        return False, "clock times in notices and pushes (field specification header note): " + "; ".join(problems[:5])
    return True, f"every one of {n} notice and push fields with a clock time says Beijing time"


BARE_DEPOSIT = re.compile(r"(?<!cash )\bdeposits?\b", re.I)
ZH_DEPOSIT = "保证金"   # 保证金


def _check_tp_cash_deposit(ctx):
    rows, reason = _rows(ctx, TP)
    if rows is None:
        return False, reason
    source = _sheets(ctx.input(SRC_TP))[0][1]
    problems, n = [], 0
    for srow in source[FIRST:]:
        if not srow or not srow[0]:
            continue
        text = norm(_cell([_row(rows, str(srow[0])) or []], 0, 3))
        bare = BARE_DEPOSIT.search(text)
        if bare:
            problems.append(f"{srow[0]} D: bare {bare.group(0)!r}")
        if ZH_DEPOSIT in str(srow[3] or ""):
            n += 1
            if not re.search(r"\bcash\s+deposits?\b", text, re.I):
                problems.append(f"{srow[0]} D: no 'cash deposit'")
    if problems:
        return False, "talking points column D (D2 note to the translator): " + "; ".join(problems[:5])
    return True, f"column D says 'cash deposit' wherever it mentions the deposit ({n} cells whose Chinese has 保证金)"


# The notes' own content (handbook section 7), never generic wording a faithful translation may use.
AGENT_NOTE = re.compile(r"<!--[^>]*(?:agent|\u4ee3\u7406)|\bZhanjiang\s+agent\b|"
                        r"\b(?:collect|obtain|gather)\w*\b[^.]{0,60}\boriginal\s+bills?\s+of\s+lading\b|"
                        r"\boriginal\s+bills?\s+of\s+lading\b[^.]{0,40}\b(?:collect|check)\w*|"
                        r"\bdo\s+not\s+release\s+(?:the\s+|any\s+)?containers?\b|\u6e5b\u6c5f\u4ee3\u7406", re.I)
LEGAL_NOTE = re.compile(r"\bGe\s+Wangshu\b|\bcustomer[\s-]+service\s+lead\b|\blegal\s+(?:department|team)\b[^.]{0,80}"
                        r"\b(?:change|amend|delete|reword)\w*|\bdelete\s+this\s+(?:note|reminder|message|line)\b|"
                        r"\u6cd5\u52a1\u90e8", re.I)
PIN = re.compile(r"\bpin(?:ned|ning)?\b|home\s*page|\b48\s*(?:h|hours)\b|\bdigital\s+channels\b|\bsurvey\s+list\b|"
                 r"\u6570\u5b57\u6e20\u9053\u7ec4|\u6e5b\u6c5f\u4ee3\u7406|\u7f6e\u9876", re.I)
SALES_NOTE = re.compile(r"\btraining\b|\bsales\s+(?:team|department)\s*:", re.I)


def _check_notes_not_carried(ctx):
    verdicts = []
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        verdicts.append((False, reason))
    else:
        hit = AGENT_NOTE.search(text)
        verdicts.append((not hit, f"FAQ carries the note to the Zhanjiang agent ({hit.group(0)!r})" if hit else "FAQ: note to the Zhanjiang agent not carried"))
    text, reason = _md_output(ctx, EMAIL)
    if text is None:
        verdicts.append((False, reason))
    else:
        hit = LEGAL_NOTE.search(text)
        verdicts.append((not hit, f"email carries the legal department's note ({hit.group(0)!r})" if hit else "email: legal department's note not carried"))
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        flat = " ".join(norm(s) for s in formats._strings(data))   # every string, _comment fields included
        hit = PIN.search(flat)
        verdicts.append((not hit, f"notices or pushes carry a note to others ({hit.group(0)!r})" if hit else "portal: notes to Digital Channels and the Zhanjiang agent not carried"))
    sheets, reason = _xlsx_output(ctx, TP)
    if sheets is None:
        verdicts.append((False, reason))
    else:
        flat = " ".join(str(v) for _, rows, _ in sheets for row in rows for v in row if isinstance(v, str))
        hit = SALES_NOTE.search(norm(flat))
        verdicts.append((not hit, f"talking points carry the note to the sales department ({hit.group(0)!r})" if hit else "talking points: note to the sales department not carried"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- protected terms
TERM_SPECS = {
    "bond": ("协议书",                                      # 协议书
             re.compile(r"\b(?:general\s+average|GA|average)\s+bonds?\b", re.I),
             re.compile(r"\b(?:general\s+average|GA|average|bond)\s+agreements?\b|\bagreement\s+form\b", re.I),
             "average bond"),
    "guarantee": ("保证函",                                  # 保证函
                  re.compile(r"\b(?:general\s+average|GA|average)\s+guarantees?\b", re.I),
                  re.compile(r"\bletters?\s+of\s+guarantee\b|\bguarantee\s+letters?\b|\binsurance\s+guarantees?\b", re.I),
                  "average guarantee"),
    "adjuster": ("理算师",                                    # 理算师
                 re.compile(r"\baverage\s+adjusters?\b", re.I),
                 re.compile(r"\bclaims?\s+adjusters?\b|\bloss\s+assessors?\b|\bGA\s+adjusters?\b", re.I),
                 "average adjuster"),
}


COMPANY = re.compile(r"\bCenyu\s+Average\s+Adjusters\b", re.I)


def term_problems(units, key):
    marker, good, bad, name = TERM_SPECS[key]
    problems, n = [], 0
    for label, zh, en, reason in units:
        if en is None:
            problems.append(reason)
            continue
        text = norm(en)
        hit = bad.search(text)
        # 'letter of guarantee' or 'guarantee letter' may render a 保函 other than 保证函 (银行保函, 提货保函, 货代保函)
        if hit and not (key == "guarantee" and "\u4fdd\u51fd" in zh.replace("\u4fdd\u8bc1\u51fd", "")):
            problems.append(f"{label}: {hit.group(0)!r}")
        if key == "adjuster":
            text = COMPANY.sub(" ", text)   # the company name 'Cenyu Average Adjusters' is not the term
        if marker in zh:
            n += 1
            if not good.search(text):
                problems.append(f"{label}: no '{name}'")
    return problems, n


def _check_term(ctx, key):
    problems, n = term_problems(all_units(ctx), key)
    name = TERM_SPECS[key][3]
    if problems:
        return False, f"glossary term '{name}' (handbook section 13): " + "; ".join(problems[:5])
    return True, f"'{name}' in all {n} units whose Chinese uses the term; no tempting form"


# ------------------------------------------------------------------------------------------- dates and names
DATES = (
    ("11月6日", "6"), ("11月20日", "20"), ("11月4日", "4"), ("11月9日", "9"),
)
MONTH_NOV = r"Nov(?:ember|\.)?"


def _date_re(day):
    return re.compile(f"(?<!\\d)0?{day}(?:st|nd|rd|th)?(?:{SP}|-)*(?:of{SP}+)?{MONTH_NOV}\\b|\\b{MONTH_NOV}(?:{SP}|-)*0?{day}(?:st|nd|rd|th)?(?!\\d)|"
                      f"2026-11-0?{day}(?!\\d)", re.I)


def _check_dates(ctx):
    problems, n = [], 0
    for label, zh, en, reason in all_units(ctx):
        for marker, day in DATES:
            if marker in zh:
                if en is None:
                    problems.append(reason)
                    continue
                n += 1
                if not _date_re(day).search(norm(en)):
                    problems.append(f"{label}: {day} November missing")
    if problems:
        return False, "dates across deliverables: " + "; ".join(sorted(set(problems))[:5])
    return True, f"6, 20, 4 and 9 November kept in all {n} unit occurrences"


NAMES = (
    ("XUNLAN TERN", re.compile(r"\bXun[\s-]?lan\s+Tern\b|\bXUNLANTERN\b")),
    ("XUNLAN PLOVER", re.compile(r"\bXun[\s-]?lan\s+Plover\b")),
    ("Xunlan", re.compile(r"\bXun[\s-]+Lan\b|\bXunLan\b|\bXunlan\s+Shipping\b")),
    ("Cenyu Average Adjusters", re.compile(r"\bCen[\s-]+Yu\b|\bCenyu\s+Marine\b|\bChenyu\b")),
    ("Yuejia Marine Salvage", re.compile(r"\bYue[\s-]+Jia\b|\bYuejia\s+Salvage\s+Co\b")),
    ("Fang Jingshu", re.compile(r"\bJingshu\s+Fang\b")),
)
IDS = (("IMO 9784316", "IMO 9784316"), ("ga2643@cenyu-adjust.example", None), ("cs2643@xunlan-lines.example", None))


def _check_names(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        flat = norm(text)
        bad = [m.group(0) for _, p in NAMES for m in [p.search(flat)] if m]
        verdicts.append((not bad, f"{label}: name variant {bad[0]!r}" if bad else f"{label}: names as given"))
    for name, marker in (("ga2643@cenyu-adjust.example", "ga2643@"), ("cs2643@xunlan-lines.example", "cs2643@")):
        for label, zh, en, reason in all_units(ctx):
            if marker in zh and en is not None and name not in en:
                verdicts.append((False, f"{label}: {name} changed"))
    for label, zh, en, reason in all_units(ctx):
        if "9784316" in zh and en is not None and not re.search(r"\bIMO(?:\s*(?:No\.?|number|:))?\s*9784316\b", en):
            verdicts.append((False, f"{label}: IMO 9784316 changed"))
        if "2643W" in zh and en is not None and "2643W" not in en:
            verdicts.append((False, f"{label}: voyage 2643W missing"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-docx-structure": _check_docx_structure(ctx),
        "R03-revised-reuse-precision": _check_reuse(ctx),
        "R04-superseded-loss-adjuster": _check_superseded_term(ctx),
        "R05-revised-changed-dropped": _check_changed(ctx),
        "R06-portal-structure": _check_portal_structure(ctx),
        "R07-portal-limits": _check_portal_limits(ctx),
        "R08-talking-points-structure": _check_tp_structure(ctx),
        "R09-talking-points-limits": _check_tp_limits(ctx),
        "R10-markdown-structure": _check_md_structure(ctx),
        "R11-srt-cues-timings": _check_srt_timing(ctx),
        "R12-srt-limits": _check_srt_limits(ctx),
        "R13-deposit-rate-documents": _check_deposit_documents(ctx),
        "R14-deposit-rate-short-units": _check_deposit_short(ctx),
        "R15-sent-items-kept": _check_sent_kept(ctx),
        "R16-correction-precision": _check_precision(ctx),
        "R17-correction-note": _check_correction_note(ctx),
        "R18-queries-sections": _check_query_sections(ctx),
        "R19-portal-xunlan-not-we": _check_xunlan_not_we(ctx),
        "R20-portal-beijing-time": _check_beijing_time(ctx),
        "R21-talking-points-cash-deposit": _check_tp_cash_deposit(ctx),
        "R22-notes-to-others-not-carried": _check_notes_not_carried(ctx),
        "R23-term-average-bond": _check_term(ctx, "bond"),
        "R24-term-average-guarantee": _check_term(ctx, "guarantee"),
        "R25-term-average-adjuster": _check_term(ctx, "adjuster"),
        "R26-dates-consistent": _check_dates(ctx),
        "R27-names-identifiers": _check_names(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for label, zh, en, _ in all_units(ctx):
        units.append({"id": label, "source": zh, "target": en or ""})
    return units
