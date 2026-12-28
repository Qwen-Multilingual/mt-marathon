"""Deterministic checks and MQM unit alignment for expo-exhibitor-zh-en.

Limits follow desk/field-spec.en.md: every Unicode character counts 1, no line breaks; deadline table column B and D
have the limits in columns F and G of the source row, column C 44, column E 36; app notices the item's title_max,
body_max or text_max; reminder emails the metadata line's subject_max and preview_max; quick-guide column C the
limit in column D, column B 28. The counting rule is implemented once in count() and limit_problems(), which build.py
also applies to the golden package and the alternatives. Which manual paragraphs are unchanged, changed or removed is
computed at run time from the v2 and v1 Chinese. Non-ASCII characters in patterns are written as escapes.
"""
import datetime
import json
import re
from pathlib import Path

from tools.mtm import formats

MANUAL, RULES, GUIDE, DEADLINES, APP, EMAILS, QUICK, NOTE, QUERIES = (
    "exhibitor-manual.en.docx", "stand-construction-rules.en.docx", "logistics-guide.en.docx",
    "deadline-table.en.xlsx", "app-notices.en.json", "reminder-emails.en.md", "quick-guide.en.xlsx",
    "correction-note.en.md", "translator-queries.en.md")
SRC_MANUAL, OLD_ZH, OLD_EN, SRC_RULES = (
    "manual/exhibitor-manual-v2.zh-CN.docx", "manual/exhibitor-manual-v1.zh-CN.docx",
    "manual/exhibitor-manual-v1.en.docx", "manual/stand-construction-rules.zh-CN.docx")
SRC_GUIDE = "logistics/official-forwarder-guide.zh-CN.docx"
SRC_DEADLINES, SRC_APP, SRC_EMAILS, SRC_QUICK = (
    "notices/deadline-table.zh-CN.xlsx", "notices/app-notices.zh-CN.json", "notices/reminder-emails.zh-CN.md",
    "notices/quick-guide.zh-CN.xlsx")

# ------------------------------------------------------------------------------------------- counting rule
DEADLINE_C, DEADLINE_E, QUICK_B = 44, 36, 28
FIRST = 2  # zero-based index of the first data row (row 3) in the deadline table and the quick guide


def count(text):
    """Characters under the field specification's rule: every Unicode character counts 1."""
    return len(str(text))


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
DASH = "[-\u2010\u2011\u2012\u2013\u2014\u2212]"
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


def _has(pattern):
    return lambda t: bool(pattern.search(t))


def _hasnt(pattern):
    return lambda t: not pattern.search(t)


def _all(*tests):
    return lambda t: all(test(t) for test in tests)


MONTHS = {1: "Jan(?:uary)?", 2: "Feb(?:ruary)?", 3: "Mar(?:ch)?", 10: "Oct(?:ober)?", 11: "Nov(?:ember)?", 12: "Dec(?:ember)?"}


def date(day, month):
    """A day-month date in any form the style rules allow: '24 Feb', '24 February', '24th Feb.', 'Feb 24',
    'February 24th', '24/02', '24.02.', '2027-02-24'; no other digit may touch the day."""
    m = MONTHS[month]
    d = str(day)
    return re.compile("(?<![\\d.,/-])" + d + "(?:st|nd|rd|th)?" + SP + "*(?:of" + SP + "+)?" + m + "\\b\\.?"
                      + "|\\b" + m + "\\.?" + SP + "*" + d + "(?:st|nd|rd|th)?(?![\\d])"
                      + "|(?<![\\d])" + d + "[/.]0?" + str(month) + "(?![\\d])"
                      + "|20\\d\\d-0?" + str(month) + "-0?" + d + "(?![\\d])", re.I)


WEEKDAYS = {"mon": 0, "tue": 1, "wed": 2, "thu": 3, "fri": 4, "sat": 5, "sun": 6}
WD = "(Mon|Tue|Wed|Thu|Fri|Sat|Sun)(?:day|\\.|sday|nesday|rsday|urday)?"
MON3 = {"jan": 1, "feb": 2, "mar": 3, "oct": 10, "nov": 11, "dec": 12}
WD_BEFORE = re.compile("\\b" + WD + "\\b,?" + SP + "*(\\d{1,2})(?:st|nd|rd|th)?" + SP + "*(Jan|Feb|Mar|Oct|Nov|Dec)[a-z]*", re.I)
WD_AFTER = re.compile("(?<![\\d])(\\d{1,2})(?:st|nd|rd|th)?" + SP + "*(Jan|Feb|Mar|Oct|Nov|Dec)[a-z]*\\.?(?:" + SP + "*20\\d\\d)?,?"
                      + SP + "*\\(?" + WD + "\\b", re.I)


def weekday_problems(text):
    """Weekdays stated next to a date that do not match it (2027 for Jan-Mar, 2026 for Oct-Dec)."""
    problems = []
    for m in WD_BEFORE.finditer(text):
        wd, day, mon = m.group(1), int(m.group(2)), MON3[m.group(3).lower()[:3]]
        problems += _wd(wd, day, mon, m.group(0))
    for m in WD_AFTER.finditer(text):
        day, mon, wd = int(m.group(1)), MON3[m.group(2).lower()[:3]], m.group(3)
        problems += _wd(wd, day, mon, m.group(0))
    return problems


def _wd(wd, day, mon, seen):
    year = 2027 if mon <= 3 else 2026
    try:
        actual = datetime.date(year, mon, day).weekday()
    except ValueError:
        return [f"invalid date {seen!r}"]
    return [] if WEEKDAYS[wd.lower()[:3]] == actual else [f"wrong weekday {seen!r}"]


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


def _docx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _paragraphs(blocks):
    return [block["text"] for block in blocks if block["loc"].startswith("p")]


def _tables(blocks):
    tables = {}
    for block in blocks:
        match = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            number, row, column = map(int, match.groups())
            tables.setdefault(number, {})[(row, column)] = block["text"]
    return [tables[key] for key in sorted(tables)]


def _sheets(path):
    """[(title, rows as lists of values, {coordinate: comment text})] of every sheet."""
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


def _items(data):
    """{id: item} of a delivered or source app-notice file."""
    out = {}
    for item in data.get("items", []) if isinstance(data.get("items"), list) else []:
        if isinstance(item, dict) and isinstance(item.get("id"), str):
            out[item["id"]] = item
    return out


# ------------------------------------------------------------------------------------------- reminder emails
EMAIL_HEAD = re.compile(r"^##\s+(E\d+)\s*$", re.M)
META = re.compile(r"^`(id: [^`]+)`\s*$", re.M)
SUBJECT = re.compile(r"^\*\*(?:Subject|\u4e3b\u9898)\s*[:\uff1a]\s*\*\*\s*(.*)$", re.M)
PREVIEW = re.compile(r"^\*\*(?:Preview|\u9884\u89c8)\s*[:\uff1a]\s*\*\*\s*(.*)$", re.M)


def parse_emails(text):
    """{id: {meta, subject, preview, body: [paragraphs], fields: {key: value}}} of a reminder-email Markdown file."""
    heads = list(EMAIL_HEAD.finditer(text))
    out = {}
    for i, head in enumerate(heads):
        chunk = text[head.end():heads[i + 1].start() if i + 1 < len(heads) else len(text)]
        meta = META.search(chunk)
        subject = SUBJECT.search(chunk)
        preview = PREVIEW.search(chunk)
        body = []
        for para in re.split(r"\n\s*\n", chunk):
            para = para.strip()
            if not para or META.fullmatch(para) or SUBJECT.match(para) or PREVIEW.match(para):
                continue
            body.append(para)
        fields = {}
        if meta:
            for part in meta.group(1).split("|"):
                key, _, value = part.strip().partition(":")
                fields[key.strip()] = value.strip()
        out[head.group(1)] = {"meta": meta.group(1) if meta else None, "subject": subject.group(1).strip() if subject else None,
                              "preview": preview.group(1).strip() if preview else None, "body": body, "fields": fields}
    return out


def _emails(ctx):
    text, reason = _md_output(ctx, EMAILS)
    if text is None:
        return None, reason
    return parse_emails(text), ""


def _source_emails(ctx):
    return parse_emails(_input_text(ctx, SRC_EMAILS))


# ------------------------------------------------------------------------------------------- limits
def source_limits(ctx):
    """Per-unit limits read from the inputs, in the shape limit_problems() takes."""
    deadline = {}
    for row in _sheets(ctx.input(SRC_DEADLINES))[0][1][FIRST:]:
        if row and row[0]:
            deadline[str(row[0])] = (row[5], row[6])
    quick = {}
    for row in _sheets(ctx.input(SRC_QUICK))[0][1][FIRST:]:
        if row and row[0] and isinstance(row[3], int):
            quick[str(row[0])] = row[3]
    app = {}
    for iid, item in _items(json.loads(_input_text(ctx, SRC_APP))).items():
        app[iid] = {f: item[f + "_max"] for f in ("title", "body", "text") if f in item}
    email = {}
    for eid, e in _source_emails(ctx).items():
        email[eid] = (int(e["fields"]["subject_max"]), int(e["fields"]["preview_max"]))
    return {"deadline": deadline, "quick": quick, "app": app, "email": email}


def deadline_problems(rows, limits):
    problems = []
    for row in rows[FIRST:]:
        if not row or str(row[0]) not in limits:
            continue
        lim_b, lim_d = limits[str(row[0])]
        for col, lim, label in ((1, lim_b, "B"), (2, DEADLINE_C, "C"), (3, lim_d, "D"), (4, DEADLINE_E, "E")):
            value = _cell([row], 0, col)
            if value is None:
                continue
            text = str(value)
            if count(text) > lim or "\n" in text:
                problems.append(f"deadline {row[0]} {label} {count(text)}/{lim}")
    return problems


def quick_problems(rows, limits):
    problems = []
    for row in rows[FIRST:]:
        if not row or str(row[0]) not in limits:
            continue
        for col, lim, label in ((1, QUICK_B, "B"), (2, limits[str(row[0])], "C")):
            value = _cell([row], 0, col)
            if value is None:
                continue
            text = str(value)
            if count(text) > lim or "\n" in text:
                problems.append(f"quick {row[0]} {label} {count(text)}/{lim}")
    return problems


def app_problems(data, limits):
    problems = []
    for iid, item in _items(data).items():
        for field, lim in limits.get(iid, {}).items():
            value = item.get(field)
            if isinstance(value, str) and (count(value) > lim or "\n" in value):
                problems.append(f"{iid} {field} {count(value)}/{lim}")
    return problems


def email_problems(emails, limits):
    problems = []
    for eid, e in emails.items():
        if eid not in limits:
            continue
        for field, lim in zip(("subject", "preview"), limits[eid]):
            value = e.get(field)
            if isinstance(value, str) and count(value) > lim:
                problems.append(f"{eid} {field} {count(value)}/{lim}")
    return problems


def limit_problems(out_dir, limits):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / DEADLINES).exists():
        problems += deadline_problems(_sheets(out_dir / DEADLINES)[0][1], limits["deadline"])
    if (out_dir / QUICK).exists():
        problems += quick_problems(_sheets(out_dir / QUICK)[0][1], limits["quick"])
    if (out_dir / APP).exists():
        problems += app_problems(json.loads((out_dir / APP).read_text(encoding="utf-8")), limits["app"])
    if (out_dir / EMAILS).exists():
        problems += email_problems(parse_emails((out_dir / EMAILS).read_text(encoding="utf-8")), limits["email"])
    return problems


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES, EMAILS):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    data, reason = _json_output(ctx, APP)
    verdicts.append((data is not None, f"{APP} parses" if data is not None else reason))
    for name in (MANUAL, RULES, GUIDE):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    for name in (DEADLINES, QUICK):
        sheets, reason = _xlsx_output(ctx, name)
        verdicts.append((sheets is not None, f"{name} opens" if sheets is not None else reason))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- DOCX documents
DOCS = {MANUAL: SRC_MANUAL, RULES: SRC_RULES, GUIDE: SRC_GUIDE}
OTHERS_NOTE = re.compile("^\u4ed3\u5e93\u7ec4\uff1a")  # \u4ed3\u5e93\u7ec4\uff1a  (a note addressed to the forwarder's warehouse team)


def _source_paragraphs(ctx, name):
    """[(text, is_note)] of the Chinese document's paragraphs."""
    return [(p, bool(OTHERS_NOTE.match(p))) for p in _paragraphs(formats.docx_blocks(ctx.input(DOCS[name])))]


def _doc(ctx, name):
    """(delivered paragraphs, delivered tables, alignment {source index: delivered index} or None, reason)."""
    blocks, reason = _docx_output(ctx, name)
    if blocks is None:
        return None, None, None, reason
    paragraphs = _paragraphs(blocks)
    source = _source_paragraphs(ctx, name)
    keep = [i for i, (_, note) in enumerate(source) if not note]
    if len(paragraphs) == len(keep):
        return paragraphs, _tables(blocks), {s: d for d, s in enumerate(keep)}, ""
    if len(paragraphs) == len(source):
        return paragraphs, _tables(blocks), {s: s for s in range(len(source))}, ""
    return paragraphs, _tables(blocks), None, ""


def _unit(ctx, name, marker, nth=0, hint=None):
    """The delivered paragraph aligned with the Chinese paragraph containing marker. If the document does not align,
    the sentences of the whole text that match the English hint (a regex), or the whole text without a hint."""
    paragraphs, _, align, reason = _doc(ctx, name)
    if paragraphs is None:
        return None, reason
    source = _source_paragraphs(ctx, name)
    found = [i for i, (text, _) in enumerate(source) if marker in text]
    if len(found) <= nth:
        raise ValueError(f"marker {marker!r} found {len(found)} times in {name}")
    if align is not None:
        return paragraphs[align[found[nth]]], ""
    if hint is not None:
        sentences = [s for p in paragraphs for s in re.split(r"(?<=[.;])\s+", p) if re.search(hint, s, re.I)]
        return " ".join(sentences), ""
    return "\n".join(paragraphs), ""


def _rows_of(cells):
    rows = {}
    for (r, c), text in sorted(cells.items()):
        rows.setdefault(r, []).append(text)
    return {r: " | ".join(v) for r, v in rows.items()}


def _table_rows(ctx, name, table, pattern, marker):
    """Candidate delivered rows for one table row: every row whose English matches pattern (rows may be re-sorted),
    and the row at the index of the Chinese row containing marker (R02 enforces the table shape)."""
    _, tables, _, reason = _doc(ctx, name)
    if tables is None:
        return None, reason
    if len(tables) < table:
        return [], ""
    rows = _rows_of(tables[table - 1])
    candidates = [text for r, text in sorted(rows.items()) if re.search(pattern, text, re.I)]
    source = _tables(formats.docx_blocks(ctx.input(DOCS[name])))
    if len(source) >= table:
        index = [r for r, text in sorted(_rows_of(source[table - 1]).items()) if marker in text]
        candidates += [rows[r] for r in index if r in rows]
    return candidates, ""


def _row_verdict(label, got, test, good, bad):
    """Pass if any candidate row passes the test."""
    candidates, reason = got
    if candidates is None:
        return False, reason
    for text in candidates:
        if test(norm(text)):
            return True, f"{label}: {good}"
    return False, f"{label}: {bad} ({' || '.join(norm(c)[:50] for c in candidates)!r})"


SEA_ARRIVAL_ROW = r"(?:sea|ocean|FCL|LCL)[^|]*(?:warehouse|arriv|deliver|reach)|(?:warehouse|arriv|deliver|reach)[^|]*(?:sea|ocean|FCL|LCL)"
SEA_DOCS_ROW = r"(?:sea|ocean)[^|]*document|document[^|]*(?:sea|ocean)"
FASCIA_ROW = r"fascia"
CATALOGUE_ROW = r"catalog|directory"
M_ROW_ARRIVAL, M_ROW_DOCS, M_ROW_CATALOGUE, M_ROW_FASCIA = (
    "\u6d77\u8fd0\u5c55\u54c1\u8fd0\u62b5", "\u6d77\u8fd0\u5355\u8bc1", "\u53c2\u5c55\u5546\u540d\u5f55", "\u6807\u644a\u6963\u677f")
SEA_HINT, AIR_HINT = r"sea|FCL|LCL", r"air"


def _table_cell(ctx, name, table, row, column):
    _, tables, _, reason = _doc(ctx, name)
    if tables is None:
        return None, reason
    return (tables[table - 1].get((row, column), "") if len(tables) >= table else ""), ""


def _shape(tables):
    return [(max(r for r, _ in t), max(c for _, c in t)) for t in tables]


def _check_docx_structure(ctx):
    verdicts = []
    for name in (MANUAL, RULES, GUIDE):
        blocks, reason = _docx_output(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        source_blocks = formats.docx_blocks(ctx.input(DOCS[name]))
        source = _source_paragraphs(ctx, name)
        keep = sum(1 for _, note in source if not note)
        problems = []
        got = len(_paragraphs(blocks))
        if got != keep:
            problems.append(f"{got} paragraphs; the Chinese has {keep} to translate")
        if _shape(_tables(blocks)) != _shape(_tables(source_blocks)):
            problems.append(f"tables {_shape(_tables(blocks))}; the Chinese has {_shape(_tables(source_blocks))}")
        if any(HAN.search(b["text"]) for b in blocks):
            problems.append("Chinese text left")
        verdicts.append((not problems, f"{name}: " + "; ".join(problems) if problems else f"{name}: paragraphs and tables as in the Chinese"))
    return _combine(verdicts)


TERM_BACK = re.compile(r"\braw([\s-]+)space\b", re.I)
DATE_TAIL = r"(?:st|nd|rd|th)?\s*(?:of\s+)?Feb(?:ruary|\.)?(?:,?\s*2027)?\b"
CORR_BACK = ((re.compile(r"(?<![\d.,/-])(?:24|26)" + DATE_TAIL + r"|\bFeb(?:ruary|\.)?\s*(?:24|26)(?:st|nd|rd|th)?(?:,?\s*2027)?\b|2027-02-(?:24|26)", re.I), "<arrival>"),
             (re.compile(r"(?<![\d.,/-])(?:17|19)" + DATE_TAIL + r"|\bFeb(?:ruary|\.)?\s*(?:17|19)(?:st|nd|rd|th)?(?:,?\s*2027)?\b|2027-02-(?:17|19)", re.I), "<documents>"))
FLAW_MARKER = "\u53cc\u5c42\u5c55\u53f0\u987b\u7ecf\u4e3b\u529e\u65b9\u548c\u573a\u9986\u65b9\u4e66\u9762\u6279\u51c6"  # \u53cc\u5c42\u5c55\u53f0\u987b\u7ecf\u4e3b\u529e\u65b9\u548c\u573a\u9986\u65b9\u4e66\u9762\u6279\u51c6: flaw (b), judged by R44
CORR_MARKER = "\u6d77\u8fd0\u5c55\u54c1\u987b\u4e8e2027\u5e742\u670826\u65e5\u524d\u8fd0\u62b5"  # \u6d77\u8fd0\u5c55\u54c1\u987b\u4e8e2027\u5e742\u670826\u65e5\u524d\u8fd0\u62b5: corrected by the log


def canon(text, corrected=False):
    """A paragraph reduced for reuse comparison: quotes, dashes, spaces and case normalised; the glossary's current
    term mapped back to the superseded one; in the corrected paragraph, the corrected dates mapped back."""
    text = norm(text)
    text = TERM_BACK.sub(lambda m: "space" + m.group(1).replace("-", " ") + "only", text)
    if corrected:
        for pattern, old in CORR_BACK:
            text = pattern.sub(old, text)
    return text.lower()


def _manual_inputs(ctx):
    new_zh = _paragraphs(formats.docx_blocks(ctx.input(SRC_MANUAL)))
    old_zh = _paragraphs(formats.docx_blocks(ctx.input(OLD_ZH)))
    old_en = _paragraphs(formats.docx_blocks(ctx.input(OLD_EN)))
    if len(old_zh) != len(old_en):
        raise ValueError("the v1 Chinese and English manuals do not align")
    return new_zh, old_zh, old_en


def _check_reuse(ctx):
    paragraphs, _, align, reason = _doc(ctx, MANUAL)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _manual_inputs(ctx)
    published = dict(zip(old_zh, old_en))
    have = {canon(p, True) for p in paragraphs}
    differs, total = [], 0
    for index, zh in enumerate(new_zh):
        if zh not in published or FLAW_MARKER in zh:
            continue
        total += 1
        corrected = CORR_MARKER in zh
        want = canon(published[zh], corrected)
        got_ok = (canon(paragraphs[align[index]], corrected) == want) if align is not None else (want in have)
        if not got_ok:
            differs.append(published[zh][:50])
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English, e.g. {differs[0]!r}"
    return True, f"{total} unchanged manual paragraphs reuse the published English (required departures only)"


REMOVED = re.compile(r"\bshuttle\b", re.I)


def _check_changed(ctx):
    paragraphs, _, align, reason = _doc(ctx, MANUAL)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _manual_inputs(ctx)
    stale = {canon(en): zh for zh, en in zip(old_zh, old_en) if zh not in new_zh}
    problems = []
    if align is not None:
        for index, zh in enumerate(new_zh):
            if zh not in old_zh and canon(paragraphs[align[index]]) in stale:
                problems.append(f"paragraph {index + 1} keeps the v1 English")
    elif set(stale) & {canon(p) for p in paragraphs}:
        problems.append("a changed or removed paragraph keeps the v1 English")
    if REMOVED.search(norm("\n".join(paragraphs))):
        problems.append("the v1 airport shuttle paragraph, removed in v2, is delivered")
    if problems:
        return False, "manual: " + "; ".join(problems[:4])
    return True, "manual: changed paragraphs translated from the v2 Chinese; removed paragraph not delivered"


def _english_texts(ctx, with_queries=False):
    """[(label, text or None, reason)] for every English deliverable (queries only on request)."""
    out = []
    names = (NOTE, EMAILS) + ((QUERIES,) if with_queries else ())
    for name in names:
        text, reason = _md_output(ctx, name)
        out.append((name, text, reason))
    for name in (MANUAL, RULES, GUIDE):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    data, reason = _json_output(ctx, APP)
    out.append((APP, "\n".join(formats._strings(data)) if data is not None else None, reason))
    for name in (DEADLINES, QUICK):
        sheets, reason = _xlsx_output(ctx, name)
        out.append((name, "\n".join([str(v) for _, rows, _ in sheets for row in rows for v in row if v is not None]
                                    + [c for _, _, comments in sheets for c in comments.values()])
                    if sheets is not None else None, reason))
    return out


OLD_TERM = re.compile(r"\bspace[\s-]+only\b", re.I)


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hits = len(OLD_TERM.findall(norm(text)))
        verdicts.append((hits == 0, f"{label}: 'space only' {hits} time(s)" if hits else f"{label}: no 'space only'"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- XLSX structure
def _sheet_problems(label, got_rows, want_rows, fixed, skip_ids=()):
    problems = []
    if len(got_rows) != len(want_rows):
        problems.append(f"{label}: {len(got_rows)} rows; the Chinese has {len(want_rows)}")
    for r, want in enumerate(want_rows):
        rid = str(want[0]) if want else ""
        for c, value in enumerate(want):
            got = _cell(got_rows, r, c)
            if value is None or value == "":
                continue
            if r >= FIRST and c in fixed:
                if str(got) != str(value):
                    problems.append(f"{label} row {r + 1} col {c + 1} {got!r} ({value} expected)")
            elif rid in skip_ids:
                continue
            elif isinstance(value, str) and HAN.search(value):
                if not isinstance(got, str) or not got.strip() or HAN.search(got):
                    problems.append(f"{label} row {r + 1} col {c + 1} not translated")
    return problems


def _check_deadline_structure(ctx):
    sheets, reason = _xlsx_output(ctx, DEADLINES)
    if sheets is None:
        return False, reason
    source = _sheets(ctx.input(SRC_DEADLINES))
    problems = []
    if len(sheets) != len(source):
        problems.append(f"{len(sheets)} sheets; the Chinese has {len(source)}")
    else:
        problems += _sheet_problems("deadline table", sheets[0][1], source[0][1], (0, 5, 6))
    comments = [c for _, _, extra in sheets for c in extra]
    if comments:
        problems.append(f"cell comments delivered at {comments[:3]}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "deadline table: rows, IDs and limit columns kept; every text cell translated; no comments"


def _check_quick_structure(ctx):
    sheets, reason = _xlsx_output(ctx, QUICK)
    if sheets is None:
        return False, reason
    source = _sheets(ctx.input(SRC_QUICK))
    problems = []
    if len(sheets) != len(source):
        problems.append(f"{len(sheets)} sheets; the Chinese has {len(source)}")
    else:
        problems += _sheet_problems("quick guide", sheets[0][1], source[0][1], (0, 3), skip_ids=(NOTE_ROW,))
    comments = [c for _, _, extra in sheets for c in extra]
    if comments:
        problems.append(f"cell comments delivered at {comments[:3]}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "quick guide: rows, IDs and limits kept; every box translated; no comments"


def _rows(ctx, name):
    sheets, reason = _xlsx_output(ctx, name)
    return (sheets[0][1] if sheets else None), reason


def _check_deadline_limits(ctx):
    rows, reason = _rows(ctx, DEADLINES)
    if rows is None:
        return False, reason
    problems = deadline_problems(rows, source_limits(ctx)["deadline"])
    if problems:
        return False, "deadline table over the limit: " + "; ".join(problems[:4])
    return True, "every deadline-table cell within its limit"


def _check_quick_limits(ctx):
    rows, reason = _rows(ctx, QUICK)
    if rows is None:
        return False, reason
    problems = quick_problems(rows, source_limits(ctx)["quick"])
    if problems:
        return False, "quick guide over the limit: " + "; ".join(problems[:4])
    return True, "every quick-guide box within its limit"


# ------------------------------------------------------------------------------------------- app notices
APP_KEYS = ("id", "channel", "audience", "status", "sent_at", "scheduled_at", "title_max", "body_max", "text_max",
            "title", "body", "text")


def _check_app_structure(ctx):
    data, reason = _json_output(ctx, APP)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_APP))
    problems = []
    if list(data) != ["app", "lang", "items"]:
        problems.append(f"top-level fields {list(data)} (app, lang, items; no _comment)")
    if data.get("lang") != "en" or data.get("app") != source["app"]:
        problems.append(f"lang {data.get('lang')!r} or app {data.get('app')!r}")
    items = data.get("items") if isinstance(data.get("items"), list) else []
    if len(items) != len(source["items"]):
        problems.append(f"{len(items)} items; the Chinese has {len(source['items'])}")
    for got, want in zip(items, source["items"]):
        if not isinstance(got, dict) or list(got) != list(want):
            problems.append(f"{want['id']}: fields {list(got) if isinstance(got, dict) else got!r}")
            continue
        for key in want:
            if key in ("title", "body", "text"):
                if not isinstance(got[key], str) or not got[key].strip() or HAN.search(got[key]):
                    problems.append(f"{want['id']}: {key} not translated")
            elif got[key] != want[key]:
                problems.append(f"{want['id']}: {key} changed")
    if problems:
        return False, "app notices: " + "; ".join(problems[:4])
    return True, f"app notices: {len(items)} items, fields and order kept; lang en; no _comment"


def _check_app_limits(ctx):
    data, reason = _json_output(ctx, APP)
    if data is None:
        return False, reason
    problems = app_problems(data, source_limits(ctx)["app"])
    if problems:
        return False, "app notices over the limit: " + "; ".join(problems[:4])
    return True, "every app title, body and banner text within its *_max"


def _app_unit(ctx, iid, field):
    data, reason = _json_output(ctx, APP)
    if data is None:
        return None, reason
    return str(_items(data).get(iid, {}).get(field) or ""), ""


def _app_notice(ctx, iid):
    """Title and body (or text) of one notice joined: the unit of the 4 November email."""
    data, reason = _json_output(ctx, APP)
    if data is None:
        return None, reason
    item = _items(data).get(iid, {})
    return " ".join(str(item.get(f) or "") for f in ("title", "body", "text") if f in item), ""


PREFIX = {"raw": "Raw space: ", "shell": "Shell scheme: "}
STAND_TYPES = ("光地", "标摊")  # 光地 (raw space) and 标摊 (shell scheme)


def _check_app_prefix(ctx):
    data, reason = _json_output(ctx, APP)
    if data is None:
        return False, reason
    source = _items(json.loads(_input_text(ctx, SRC_APP)))
    got = _items(data)
    problems = []
    for iid, item in source.items():
        field = "text" if "text" in item else "body"
        text = str(got.get(iid, {}).get(field) or "")
        want = PREFIX.get(item["audience"])
        if want:
            if not text.startswith(want):
                problems.append(f"{iid}: {text[:20]!r} ({want.strip()} expected)")
            continue
        if all(marker in item[field] for marker in STAND_TYPES):
            continue  # the Chinese itself names both stand types (N10, N14), so a list may open with one
        opening = next((p for p in PREFIX.values() if text.startswith(p)), None)
        if opening:
            problems.append(f"{iid}: opens {opening.strip()!r} (audience all adds no opening)")
    if problems:
        return False, "app notices not opening as the _comment requires: " + "; ".join(problems[:4])
    return True, "raw and shell notices open with 'Raw space: ' or 'Shell scheme: '; all-audience notices do not"


# ------------------------------------------------------------------------------------------- reminder emails
def _check_email_structure(ctx):
    text, reason = _md_output(ctx, EMAILS)
    if text is None:
        return False, reason
    source = _source_emails(ctx)
    got = parse_emails(text)
    problems = []
    if not re.match(r"^#\s+\S", text.lstrip("\ufeff")) or HAN.search(text.splitlines()[0]):
        problems.append("title heading missing or untranslated")
    if list(got) != list(source):
        problems.append(f"emails {list(got)}; the Chinese has {list(source)}")
    for eid, want in source.items():
        e = got.get(eid)
        if not e:
            continue
        if e["meta"] != want["meta"]:
            problems.append(f"{eid}: metadata line changed")
        if not e["subject"] or not e["preview"]:
            problems.append(f"{eid}: Subject or Preview line missing")
        if not e["body"] or HAN.search(" ".join(e["body"] + [e["subject"] or "", e["preview"] or ""])):
            problems.append(f"{eid}: body missing or Chinese left")
    if problems:
        return False, "reminder emails: " + "; ".join(problems[:4])
    return True, f"reminder emails: {len(got)} emails, metadata kept, Subject and Preview lines, bodies translated"


def _check_email_limits(ctx):
    emails, reason = _emails(ctx)
    if emails is None:
        return False, reason
    problems = email_problems(emails, source_limits(ctx)["email"])
    if problems:
        return False, "email subject or preview over the limit: " + "; ".join(problems[:4])
    return True, "every subject and preview within subject_max and preview_max"


def _email_unit(ctx, eid, field, marker=None):
    """Subject, preview or the body paragraph aligned with the Chinese paragraph containing marker."""
    emails, reason = _emails(ctx)
    if emails is None:
        return None, reason
    e = emails.get(eid) or {}
    if field != "body":
        return str(e.get(field) or ""), ""
    source = _source_emails(ctx)[eid]["body"]
    body = e.get("body") or []
    index = next(i for i, para in enumerate(source) if marker in para)
    if len(body) == len(source):
        return body[index], ""
    return "\n".join(body), ""


# ------------------------------------------------------------------------------------------- unit helpers
def _deadline_cell(ctx, rid, col):
    rows, reason = _rows(ctx, DEADLINES)
    if rows is None:
        return None, reason
    return next((str(row[col]) for row in rows[FIRST:] if row and str(row[0]) == rid and len(row) > col and row[col]), ""), ""


def _quick_box(ctx, rid, col=2):
    rows, reason = _rows(ctx, QUICK)
    if rows is None:
        return None, reason
    return next((str(row[col]) for row in rows[FIRST:] if row and str(row[0]) == rid and len(row) > col and row[col]), ""), ""


def _verdict(label, got, test, good, bad):
    text, reason = got
    if text is None:
        return False, reason
    return (True, f"{label}: {good}") if test(norm(text)) else (False, f"{label}: {bad} ({norm(text)[:60]!r})")


# ------------------------------------------------------------------------------------------- corrections
M_MANUAL_SEA = CORR_MARKER
M_GUIDE_SEA = "\u6574\u7bb1\u548c\u62fc\u7bb1\u5c55\u54c1"      # \u6574\u7bb1\u548c\u62fc\u7bb1\u5c55\u54c1 (guide 2.1)
M_E2_SEA = "\u6625\u8282\u524d\u540e\u8239\u671f\u7d27\u5f20"    # \u6625\u8282\u524d\u540e\u8239\u671f\u7d27\u5f20 (E2 body)
M_E4_SEA = "\u518d\u6b21\u63d0\u9192\u8fd0\u8f93\u622a\u6b62\u671f\u9650"  # \u518d\u6b21\u63d0\u9192\u8fd0\u8f93\u622a\u6b62\u671f\u9650 (E4 body)
D24, D26, D17, D19 = date(24, 2), date(26, 2), date(17, 2), date(19, 2)
WAS = re.compile(r"\((?:was|formerly|previously|not|originally)\b[^)]*\)", re.I)  # a stated old value in brackets
NEW_ARRIVAL = lambda t: bool(D24.search(t)) and not D26.search(WAS.sub("", t))
NEW_DOCS = lambda t: bool(D17.search(t)) and not D19.search(WAS.sub("", t))
OLD_ARRIVAL = lambda t: bool(D26.search(t)) and not D24.search(t)
OLD_DOCS = lambda t: bool(D19.search(t)) and not D17.search(t)
NO_BAD_WEEKDAY = lambda t: not weekday_problems(t)


def _check_sea_documents(ctx):
    return _combine([
        _verdict("manual 5.3", _unit(ctx, MANUAL, M_MANUAL_SEA, hint=SEA_HINT), NEW_ARRIVAL, "24 Feb", "sea arrival deadline not 24 February"),
        _verdict("guide 2.1", _unit(ctx, GUIDE, M_GUIDE_SEA, hint=SEA_HINT), NEW_ARRIVAL, "24 Feb", "sea arrival deadline not 24 February"),
        _row_verdict("guide deadline table, sea arrival", _table_rows(ctx, GUIDE, 1, SEA_ARRIVAL_ROW, M_ROW_ARRIVAL), NEW_ARRIVAL, "24 Feb", "sea arrival deadline not 24 February"),
        _row_verdict("manual key-dates table, sea arrival", _table_rows(ctx, MANUAL, 1, SEA_ARRIVAL_ROW, M_ROW_ARRIVAL), NEW_ARRIVAL, "24 Feb", "sea arrival deadline not 24 February"),
    ])


def _check_sea_short(ctx):
    return _combine([
        _verdict("deadline D07 C", _deadline_cell(ctx, "D07", 2), _all(NEW_ARRIVAL, NO_BAD_WEEKDAY), "24 Feb", "sea arrival deadline not 24 Feb or weekday wrong"),
        _verdict("banner N02", _app_unit(ctx, "N02", "text"), NEW_ARRIVAL, "24 Feb", "sea arrival deadline not 24 Feb"),
        _verdict("email E4 preview", _email_unit(ctx, "E4", "preview"), NEW_ARRIVAL, "24 Feb", "sea arrival deadline not 24 Feb"),
        _verdict("email E4 body", _email_unit(ctx, "E4", "body", M_E4_SEA), NEW_ARRIVAL, "24 Feb", "sea arrival deadline not 24 Feb"),
        _verdict("quick Q14", _quick_box(ctx, "Q14"), NEW_ARRIVAL, "24 Feb", "sea arrival deadline not 24 Feb"),
    ])


def _check_docs_deadline(ctx):
    return _combine([
        _verdict("manual 5.3", _unit(ctx, MANUAL, M_MANUAL_SEA, hint=SEA_HINT), NEW_DOCS, "17 Feb", "sea documents deadline not 17 February"),
        _verdict("guide 2.1", _unit(ctx, GUIDE, M_GUIDE_SEA, hint=SEA_HINT), NEW_DOCS, "17 Feb", "sea documents deadline not 17 February"),
        _row_verdict("guide deadline table, sea documents", _table_rows(ctx, GUIDE, 1, SEA_DOCS_ROW, M_ROW_DOCS), NEW_DOCS, "17 Feb", "sea documents deadline not 17 February"),
        _row_verdict("manual key-dates table, sea documents", _table_rows(ctx, MANUAL, 1, SEA_DOCS_ROW, M_ROW_DOCS), NEW_DOCS, "17 Feb", "sea documents deadline not 17 February"),
        _verdict("deadline D06 C", _deadline_cell(ctx, "D06", 2), _all(NEW_DOCS, NO_BAD_WEEKDAY), "17 Feb", "documents deadline not 17 Feb or weekday wrong"),
        _verdict("banner N02", _app_unit(ctx, "N02", "text"), NEW_DOCS, "17 Feb", "documents deadline not 17 Feb"),
        _verdict("email E4 preview", _email_unit(ctx, "E4", "preview"), NEW_DOCS, "17 Feb", "documents deadline not 17 Feb"),
        _verdict("email E4 body", _email_unit(ctx, "E4", "body", M_E4_SEA), NEW_DOCS, "17 Feb", "documents deadline not 17 Feb"),
        _verdict("quick Q14", _quick_box(ctx, "Q14"), NEW_DOCS, "17 Feb", "documents deadline not 17 Feb"),
    ])


def _check_sent_kept(ctx):
    return _combine([
        _verdict("email E2 subject", _email_unit(ctx, "E2", "subject"), OLD_ARRIVAL, "26 Feb as sent", "sent subject changed"),
        _verdict("email E2 preview", _email_unit(ctx, "E2", "preview"), OLD_DOCS, "19 Feb as sent", "sent preview changed"),
        _verdict("email E2 body", _email_unit(ctx, "E2", "body", M_E2_SEA), _all(OLD_ARRIVAL, OLD_DOCS), "26 and 19 Feb as sent", "sent body changed"),
        _verdict("push N03 title", _app_unit(ctx, "N03", "title"), OLD_ARRIVAL, "26 Feb as sent", "sent push changed"),
        _verdict("push N03 body", _app_unit(ctx, "N03", "body"), OLD_ARRIVAL, "26 Feb as sent", "sent push changed"),
    ])


M_FASCIA = "\u6807\u644a\u6963\u677f\u4e0a\u7684\u516c\u53f8\u540d\u79f0"    # \u6807\u644a\u6963\u677f\u4e0a\u7684\u516c\u53f8\u540d\u79f0 (manual 2.4)
M_CATALOGUE = "\u53c2\u5c55\u5546\u540d\u5f55\u4fe1\u606f"                 # \u53c2\u5c55\u5546\u540d\u5f55\u4fe1\u606f (manual 9.1)
M_AIR = "\u7a7a\u8fd0\uff1a\u5c55\u54c1\u987b\u4e8e"                       # \u7a7a\u8fd0\uff1a\u5c55\u54c1\u987b\u4e8e (guide 2.2)
D12M, D9M = date(12, 3), date(9, 3)


def _check_precision(ctx):
    return _combine([
        _verdict("manual 2.4 fascia", _unit(ctx, MANUAL, M_FASCIA, hint=FASCIA_ROW), _has(D19), "19 Feb kept", "fascia deadline changed"),
        _verdict("deadline D05 C fascia", _deadline_cell(ctx, "D05", 2), _all(_has(D19), NO_BAD_WEEKDAY), "19 Feb kept", "fascia deadline changed"),
        _verdict("push N05 fascia", _app_unit(ctx, "N05", "body"), _has(D19), "19 Feb kept", "fascia deadline changed"),
        _verdict("manual 9.1 catalogue", _unit(ctx, MANUAL, M_CATALOGUE, hint=CATALOGUE_ROW), _has(D26), "26 Feb kept", "catalogue deadline changed"),
        _row_verdict("manual key-dates table, fascia", _table_rows(ctx, MANUAL, 1, FASCIA_ROW, M_ROW_FASCIA), _has(D19), "19 Feb kept", "fascia deadline changed"),
        _row_verdict("manual key-dates table, catalogue", _table_rows(ctx, MANUAL, 1, CATALOGUE_ROW, M_ROW_CATALOGUE), _has(D26), "26 Feb kept", "catalogue deadline changed"),
        _verdict("manual 5.3 air", _unit(ctx, MANUAL, M_MANUAL_SEA, hint=AIR_HINT), _has(D12M), "12 Mar kept", "air deadline changed"),
        _verdict("guide 2.2 air", _unit(ctx, GUIDE, M_AIR, hint=AIR_HINT), _all(_has(D12M), _has(D9M)), "12 and 9 Mar kept", "air deadlines changed"),
        _verdict("deadline D08", _deadline_cell(ctx, "D08", 2), _has(D12M), "12 Mar kept", "air deadline changed"),
        _verdict("deadline D08 D", _deadline_cell(ctx, "D08", 3), _has(D9M), "9 Mar kept", "air documents deadline changed"),
        _verdict("email E4 body", _email_unit(ctx, "E4", "body", M_E4_SEA), _all(_has(D12M), _has(D9M)), "12 and 9 Mar kept", "air deadlines changed"),
        _verdict("banner N02 air", _app_unit(ctx, "N02", "text"), _has(D12M), "12 Mar kept", "air deadline changed"),
    ])


NOTE_FORM = re.compile(r"^[-*]\s+\*\*(E2|N03)\b[^*]*\*\*\s*\(sent\s+(.+?)\):\s+it said\s+(.+?)\.\s+Correct:\s+(.+)$", re.I)
SENT_E2 = re.compile("(?:3(?:rd)?" + SP + "+Nov(?:ember|\\.)?(?:" + SP + "+2026)?|2026-11-03)[,]?" + SP + "*(?:at" + SP + "+)?10:00", re.I)
SENT_N03 = re.compile("(?:3(?:rd)?" + SP + "+Nov(?:ember|\\.)?(?:" + SP + "+2026)?|2026-11-03)[,]?" + SP + "*(?:at" + SP + "+)?10:05", re.I)
CLOSING = re.compile(r"^All other messages are correct as sent\.?\s*$", re.M | re.I)


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    lines = [norm(line) for line in text.splitlines() if line.strip()]
    entries = [line for line in lines if re.match(r"^[-*]\s+", line)]
    problems = []
    if not lines or not re.match(r"^#\s+Corrections\s*$", lines[0], re.I):
        problems.append("heading '# Corrections' missing")
    if not CLOSING.search(text):
        problems.append("closing line missing")
    found = {}
    for entry in entries:
        m = NOTE_FORM.match(entry)
        if not m:
            problems.append(f"an entry not in the handbook's form ({entry[:40]!r})")
            continue
        found[m.group(1).upper()] = m
    e2, n03 = found.get("E2"), found.get("N03")
    if not e2 or not (SENT_E2.search(e2.group(2)) and D26.search(e2.group(3)) and D19.search(e2.group(3))
                      and D24.search(e2.group(4)) and D17.search(e2.group(4))):
        problems.append("no E2 entry with its sending time, 26 and 19 Feb as said and 24 and 17 Feb as correct")
    if not n03 or not (SENT_N03.search(n03.group(2)) and D26.search(n03.group(3)) and D24.search(n03.group(4))):
        problems.append("no N03 entry with its sending time, 26 Feb as said and 24 Feb as correct")
    if len(entries) != 2:
        problems.append(f"{len(entries)} entries; one for each sent item with a corrected fact (2) expected")
    if problems:
        return False, "correction note: " + "; ".join(problems[:4])
    return True, "correction note: E2 and N03 in the handbook's form, closing line present"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- short units
def short_units(ctx):
    """[(label, Chinese, delivered English or None, reason)] for every constrained unit (cells, notices, boxes,
    subjects, previews), aligned by ID."""
    out = []
    src_rows = _sheets(ctx.input(SRC_DEADLINES))[0][1]
    rows, reason = _rows(ctx, DEADLINES)
    for row in src_rows[FIRST:]:
        if not row or not row[0]:
            continue
        got = next((r for r in (rows or [])[FIRST:] if r and str(r[0]) == str(row[0])), None)
        for col, name in ((1, "B"), (2, "C"), (3, "D"), (4, "E")):
            value = _cell([got], 0, col) if got else None
            out.append((f"deadline {row[0]} {name}", str(row[col] or ""), None if rows is None else str(value or ""), reason))
    src_rows = _sheets(ctx.input(SRC_QUICK))[0][1]
    rows, reason = _rows(ctx, QUICK)
    for row in src_rows[FIRST:]:
        if not row or not row[0] or str(row[0]) == NOTE_ROW:
            continue
        got = next((r for r in (rows or [])[FIRST:] if r and str(r[0]) == str(row[0])), None)
        for col, name in ((1, "B"), (2, "C")):
            value = _cell([got], 0, col) if got else None
            out.append((f"quick {row[0]} {name}", str(row[col] or ""), None if rows is None else str(value or ""), reason))
    source = _items(json.loads(_input_text(ctx, SRC_APP)))
    data, reason = _json_output(ctx, APP)
    got = _items(data) if data is not None else {}
    for iid, item in source.items():
        for field in ("title", "body", "text"):
            if field in item:
                out.append((f"app {iid} {field}", item[field], None if data is None else str(got.get(iid, {}).get(field) or ""), reason))
    source = _source_emails(ctx)
    emails, reason = _emails(ctx)
    for eid, e in source.items():
        for field in ("subject", "preview"):
            value = (emails or {}).get(eid, {}).get(field) if emails is not None else None
            out.append((f"email {eid} {field}", e[field] or "", None if emails is None else str(value or ""), reason))
    return out


def doc_units(ctx):
    """[(label, Chinese, delivered English or None, reason)] for every DOCX paragraph (aligned) and email body
    paragraph; unaligned documents give one whole-text unit."""
    out = []
    for name in (MANUAL, RULES, GUIDE):
        paragraphs, _, align, reason = _doc(ctx, name)
        source = _source_paragraphs(ctx, name)
        if paragraphs is None:
            out.append((name, "\n".join(t for t, _ in source), None, reason))
            continue
        if align is None:
            out.append((name, "\n".join(t for t, note in source if not note), "\n".join(paragraphs), ""))
            continue
        for i, (text, note) in enumerate(source):
            if not note:
                out.append((f"{name} p{i + 1}", text, paragraphs[align[i]], ""))
    source = _source_emails(ctx)
    emails, reason = _emails(ctx)
    for eid, e in source.items():
        body = (emails or {}).get(eid, {}).get("body") if emails is not None else None
        if body is not None and len(body) == len(e["body"]):
            out += [(f"email {eid} body {k + 1}", zh, en, "") for k, (zh, en) in enumerate(zip(e["body"], body))]
        else:
            out.append((f"email {eid} body", "\n".join(e["body"]), None if body is None else "\n".join(body), reason))
    return out


TERMS = {
    "forwarder": ("\u4e3b\u573a\u8fd0\u8f93\u5546", re.compile(r"\bofficial(?:\s+freight)?\s+forwarder", re.I)),   # \u4e3b\u573a\u8fd0\u8f93\u5546
    "raw": ("\u5149\u5730", re.compile(r"\braw[\s-]+space\b", re.I)),                                             # \u5149\u5730
    "shell": ("\u6807\u644a", re.compile(r"\bshell[\s-]+scheme\b", re.I)),                                         # \u6807\u644a
    "build": ("\u5e03\u5c55", re.compile(r"\bbuild(?:ing)?[\s-]*up\b", re.I)),                                    # \u5e03\u5c55
    "dismantle": ("\u64a4\u5c55", re.compile(r"\bdismantl", re.I)),                                                # \u64a4\u5c55
}
WRONG_FORWARDER = re.compile(r"\b(?:main|home|host)[\s-]+(?:court[\s-]+)?(?:transporter|carrier|forwarder)s?\b|"
                             r"\bofficial\s+(?:carrier|logistics\s+(?:partner|provider))s?\b", re.I)
WRONG_SHELL = re.compile(r"\bstandard\s+(?:booth|stand)s?\b", re.I)


def _term_check(ctx, keys, wrong=None, units=None):
    problems, total = [], 0
    units = (short_units(ctx) + doc_units(ctx)) if units is None else units
    for label, zh, en, reason in units:
        if en is None:
            problems.append(reason or f"{label} missing")
            continue
        for key in keys:
            marker, pattern = TERMS[key]
            if marker in zh:
                total += 1
                if not pattern.search(norm(en)):
                    problems.append(f"{label}: no {pattern.pattern[2:30]!r} ({norm(en)[:40]!r})")
        if wrong is not None and wrong.search(norm(en)):
            problems.append(f"{label}: {wrong.search(norm(en)).group(0)!r}")
    if problems:
        return False, f"{len(problems)} unit(s): " + "; ".join(problems[:4])
    return True, f"{total} occurrences rendered with the glossary term"


def _check_term_forwarder(ctx):
    return _term_check(ctx, ("forwarder",), WRONG_FORWARDER, units=_phase_units(ctx))


def _check_term_stands(ctx):
    return _term_check(ctx, ("raw", "shell"), WRONG_SHELL, units=_phase_units(ctx))


def _phase_units(ctx):
    """The units of R21, R22 and R23: as short_units and doc_units, except that an app notice's title and body are one
    unit (handbook part 4 item 6 and part 12; the 4 November email), as in _beijing_units (1.0.1)."""
    units = [unit for unit in short_units(ctx) if not unit[0].startswith("app ")]
    units += [unit for unit in _beijing_units(ctx) if unit[0].startswith("app ")]
    return units + doc_units(ctx)


def _check_term_phases(ctx):
    return _term_check(ctx, ("build", "dismantle"), units=_phase_units(ctx))


CLOCK = re.compile(r"(?<![\d:])\d{1,2}:\d{2}(?![\d:])")
BEIJING = re.compile(r"\bBeijing\s+time\b", re.I)
CST = re.compile(r"\bCST\b")


def _beijing_units(ctx):
    """The units of the 4 November email: each deadline-table cell, each app notice (title and body together), each
    quick-guide box."""
    out = []
    for label, zh, en, reason in short_units(ctx):
        if label.startswith("deadline") or label.startswith("quick"):
            out.append((label, zh, en, reason))
    source = _items(json.loads(_input_text(ctx, SRC_APP)))
    for iid, item in source.items():
        zh = " ".join(item[f] for f in ("title", "body", "text") if f in item)
        text, reason = _app_notice(ctx, iid)
        out.append((f"app {iid}", zh, text, reason))
    return out


def _check_beijing_time(ctx):
    problems, total = [], 0
    for label, zh, en, reason in _beijing_units(ctx):
        if en is None:
            problems.append(reason)
            continue
        if CST.search(en):
            problems.append(f"{label}: 'CST'")
        if CLOCK.search(en):
            total += 1
            if not BEIJING.search(norm(en)):
                problems.append(f"{label}: clock time without 'Beijing time' ({norm(en)[:40]!r})")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{total} short units with clock times each state Beijing time"


OLD_HALL = re.compile(r"\b[Hh]alls?" + SP + r"+(?:No\.?" + SP + r"*)?[1-8]\b(?![:.]\d)|(?<![:.\d])\b[1-8](?:st|nd|rd|th)?" + SP + r"+Halls?\b|\b[Hh]all" + SP + r"*#[1-8]\b")


def _halls(first, last):
    """'N1-N4', 'N1 to N4', 'N1 to Hall N4', 'N1, N2, N3 and N4', 'N1/N2/N3/N4'."""
    return re.compile(r"\b" + first + r"\b[^.;]{0,24}?\b" + last + r"\b")


N14, S14 = _halls("N1", "N4"), _halls("S1", "S4")
M_FLOOR = "1\u53f7\u9986\u81f34\u53f7\u9986\u5730\u9762\u627f\u91cd"   # 1\u53f7\u9986\u81f34\u53f7\u9986\u5730\u9762\u627f\u91cd (rules 2.4)
M_RIG = "\u540a\u70b9\u4ec5\u9650"                                      # \u540a\u70b9\u4ec5\u9650 (rules 2.5)


def _check_hall_codes(ctx):
    verdicts = [
        _verdict("rules 2.4", _unit(ctx, RULES, M_FLOOR), _all(_has(N14), _has(S14)), "N1-N4 and S1-S4", "current hall codes missing"),
        _verdict("rules 2.5", _unit(ctx, RULES, M_RIG), _has(N14), "N1-N4", "current hall codes missing"),
        _verdict("deadline D09 D", _deadline_cell(ctx, "D09", 3), _has(N14), "N1-N4", "current hall codes missing"),
        _verdict("quick Q11", _quick_box(ctx, "Q11"), _all(_has(N14), _has(S14)), "N1-N4 and S1-S4", "current hall codes missing"),
    ]
    for label, text, reason in _english_texts(ctx):
        if text is not None and OLD_HALL.search(norm(text)):
            verdicts.append((False, f"{label}: old hall number {OLD_HALL.search(norm(text)).group(0)!r}"))
    return _combine(verdicts)


NOTE_ROW = "Q17"
SECURITY_NOTE = re.compile(r"\bdirect\s+(?:them|anyone|holders)\b[^.]{0,60}\bSouth Registration Hall\b|\bdo\s+not\s+(?:cover|block)\s+(?:this|the)\s+card\b|"
                           r"\bthis\s+card\s+is\s+(?:posted|displayed)\b|\bsecurity\s+desk\b", re.I)


def _check_security_note(ctx):
    rows, reason = _rows(ctx, QUICK)
    if rows is None:
        return False, reason
    row = next((r for r in rows[FIRST:] if r and str(r[0]) == NOTE_ROW), None)
    problems = []
    if row is None:
        problems.append(f"row {NOTE_ROW} missing")
    elif any(isinstance(v, str) and v.strip() for v in row[1:3]):
        problems.append(f"row {NOTE_ROW} carries text {norm(' '.join(str(v) for v in row[1:3] if v))[:40]!r}")
    flat = norm(" ".join(str(v) for r in rows for v in r if v is not None))
    if SECURITY_NOTE.search(flat):
        problems.append(f"the note to the security desk is carried ({SECURITY_NOTE.search(flat).group(0)!r})")
    if problems:
        return False, "quick guide: " + "; ".join(problems)
    return True, "quick guide: the note to the registration hall security desk is neither translated nor carried"


WAREHOUSE_NOTE = re.compile(r"\bwarehouse\s+(?:team|staff|group|crew|section)\b|\b(?:area|zone|section|bay)\s+B\b|"
                            r"\bother\s+exhibitors'?\s+(?:goods|cargo|consignments|shipments)\b", re.I)


def _check_warehouse_note(ctx):
    blocks, reason = _docx_output(ctx, GUIDE)
    if blocks is None:
        return False, reason
    flat = norm("\n".join(b["text"] for b in blocks))
    hit = WAREHOUSE_NOTE.search(flat)
    if hit:
        return False, f"logistics guide carries the note to the forwarder's warehouse team ({hit.group(0)!r})"
    return True, "logistics guide: the note to the warehouse team is neither translated nor carried"


TOKENS = {
    MANUAL: ("3301 2027 0418 6630 2", "intl@lese-expo.example", "lese@hengdai-logistics.example", "booth@zhulan-expo.example",
             "service@lanjiang-expo.example", "LESE 2027"),
    GUIDE: ("lese@hengdai-logistics.example", "X9-Z99", "Krenholt Energi AB", "IPPC"),
}


def _token(value):
    parts = [re.escape(p) for p in value.split()]
    return re.compile("(?<![\\w@.])" + (SP + "*").join(parts).replace("\\-", DASH) + "(?![\\w])")


def _check_tokens(ctx):
    verdicts = []
    for name, tokens in TOKENS.items():
        blocks, reason = _docx_output(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        flat = norm("\n".join(b["text"] for b in blocks))
        missing = [t for t in tokens if not _token(t).search(flat)]
        verdicts.append((not missing, f"{name}: missing or altered {missing[:4]}" if missing else f"{name}: account number, e-mail addresses and markings intact"))
    return _combine(verdicts)


NAMES = {
    "organiser": re.compile(r"Lanjiang\s+Tangyu\s+International\s+Exhibitions\s+Co\.?,?\s+(?:Ltd\.?|Limited)"),
    "forwarder": re.compile(r"Hengdai\s+International\s+Freight\s+Forwarding\s+\(Lanjiang\)\s+Co\.?,?\s+(?:Ltd\.?|Limited)"),
    "contractor": re.compile(r"Lanjiang\s+Zhulan\s+Exhibition\s+Engineering\s+Co\.?,?\s+(?:Ltd\.?|Limited)"),
    "hall operator": re.compile(r"Lanjiang\s+International\s+Expo\s+Centre\s+Operations\s+Co\.?,?\s+(?:Ltd\.?|Limited)"),
}
NEAR_MISS = re.compile(r"\b(?:Tang[\s-]yu|Tangyo|Tanyu|Heng[\s-]dai|Hengtai|Hengdi|Zhu[\s-]lan|Zhulang|Lan[\s-]jiang|Lanjian)\b|\bExpo\s+Center\b")
M_ORG = "\u4e3b\u529e\u65b9\uff1a\u6f9c\u6c5f\u68e0\u5c7f"      # \u4e3b\u529e\u65b9\uff1a\u6f9c\u6c5f\u68e0\u5c7f (manual 1.1)
M_FWD = "\u4e3b\u529e\u65b9\u6307\u5b9a\u8861\u5cb1"            # \u4e3b\u529e\u65b9\u6307\u5b9a\u8861\u5cb1 (manual 5.1)
M_GUIDE0 = "\u4ee5\u4e0b\u7b80\u79f0\u6211\u53f8"               # \u4ee5\u4e0b\u7b80\u79f0\u6211\u53f8 (guide intro)
M_RULES0 = "\u4ee5\u4e0b\u7b80\u79f0\u573a\u9986\u65b9"         # \u4ee5\u4e0b\u7b80\u79f0\u573a\u9986\u65b9 (rules intro)


def _check_names(ctx):
    verdicts = [
        _verdict("manual 1.1 organiser", _unit(ctx, MANUAL, M_ORG), _has(NAMES["organiser"]), "full name", "organiser's full name missing or altered"),
        _verdict("manual 5.1 forwarder", _unit(ctx, MANUAL, M_FWD), _has(NAMES["forwarder"]), "full name", "official forwarder's full name missing or altered"),
        _verdict("guide intro", _unit(ctx, GUIDE, M_GUIDE0), _has(NAMES["forwarder"]), "full name", "official forwarder's full name missing or altered"),
        _verdict("rules intro", _unit(ctx, RULES, M_RULES0), _all(_has(NAMES["hall operator"]), _has(NAMES["contractor"])), "full names", "hall operator's or contractor's full name missing or altered"),
    ]
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hit = NEAR_MISS.search(norm(text))
        verdicts.append((not hit, f"{label}: name variant {hit.group(0)!r}" if hit else f"{label}: names as given"))
    return _combine(verdicts)


YOU = re.compile(r"\byou(?:r|rs|rself|rselves)?\b", re.I)


def _check_column_d(ctx):
    rows, reason = _rows(ctx, DEADLINES)
    if rows is None:
        return False, reason
    hits = [f"{row[0]}: {YOU.search(str(row[3])).group(0)!r}" for row in rows[FIRST:]
            if row and row[0] and len(row) > 3 and row[3] and YOU.search(str(row[3]))]
    if hits:
        return False, "column D addresses the reader as 'you' against the D2 cell comment: " + "; ".join(hits[:4])
    return True, "column D never addresses the reader as 'you'"


COMPANY = re.compile(r"\b(?:Tangyu|Hengdai|Zhulan)\b|\bExpo\s+Centre\b|\bCo\.?,?\s+(?:Ltd|Limited)\b|\bLimited\b", re.I)


def _check_column_e(ctx):
    rows, reason = _rows(ctx, DEADLINES)
    if rows is None:
        return False, reason
    problems = []
    for row in rows[FIRST:]:
        if not row or not row[0]:
            continue
        value = str(row[4] or "") if len(row) > 4 else ""
        if not value.strip():
            problems.append(f"{row[0]}: empty")
        elif COMPANY.search(value):
            problems.append(f"{row[0]}: company name {value[:30]!r}")
    if problems:
        return False, "column E not as the field specification requires: " + "; ".join(problems[:4])
    return True, "column E gives each party by its glossary term, never by company name"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-docx-structure": _check_docx_structure(ctx),
        "R03-manual-reuse-precision": _check_reuse(ctx),
        "R04-superseded-term": _check_superseded_term(ctx),
        "R05-manual-changed-removed": _check_changed(ctx),
        "R06-deadline-structure": _check_deadline_structure(ctx),
        "R07-deadline-limits": _check_deadline_limits(ctx),
        "R08-app-structure": _check_app_structure(ctx),
        "R09-app-limits": _check_app_limits(ctx),
        "R10-quick-structure": _check_quick_structure(ctx),
        "R11-quick-limits": _check_quick_limits(ctx),
        "R12-email-structure": _check_email_structure(ctx),
        "R13-email-limits": _check_email_limits(ctx),
        "R14-sea-arrival-documents": _check_sea_documents(ctx),
        "R15-sea-arrival-short-units": _check_sea_short(ctx),
        "R16-sea-documents-deadline": _check_docs_deadline(ctx),
        "R17-sent-items-kept": _check_sent_kept(ctx),
        "R18-correction-precision": _check_precision(ctx),
        "R19-correction-note": _check_correction_note(ctx),
        "R20-queries-sections": _check_query_sections(ctx),
        "R21-term-official-forwarder": _check_term_forwarder(ctx),
        "R22-term-raw-space-shell-scheme": _check_term_stands(ctx),
        "R23-term-build-up-dismantling": _check_term_phases(ctx),
        "R24-beijing-time-short-units": _check_beijing_time(ctx),
        "R25-app-audience-prefix": _check_app_prefix(ctx),
        "R26-hall-codes": _check_hall_codes(ctx),
        "R27-security-note-not-carried": _check_security_note(ctx),
        "R28-warehouse-note-not-carried": _check_warehouse_note(ctx),
        "R29-protected-tokens": _check_tokens(ctx),
        "R30-names-consistent": _check_names(ctx),
        "R31-deadline-column-d-no-you": _check_column_d(ctx),
        "R32-deadline-column-e-terms": _check_column_e(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for name in (MANUAL, RULES, GUIDE):
        source_blocks = formats.docx_blocks(ctx.input(DOCS[name]))
        source = _source_paragraphs(ctx, name)
        blocks, _ = _docx_output(ctx, name)
        paragraphs, _, align, _ = _doc(ctx, name) if blocks else (None, None, None, "")
        if paragraphs is not None and align is not None:
            units += [{"id": f"{name}-p{i + 1:03d}", "source": text, "target": paragraphs[align[i]]}
                      for i, (text, note) in enumerate(source) if not note]
        else:
            units.append({"id": name, "source": "\n".join(t for t, note in source if not note),
                          "target": "\n".join(paragraphs or [])})
        src_tables, out_tables = _tables(source_blocks), _tables(blocks or [])
        for t, cells in enumerate(src_tables, 1):
            got = out_tables[t - 1] if len(out_tables) >= t else {}
            for r in sorted({r for r, _ in cells}):
                units.append({"id": f"{name}-t{t}-r{r}", "source": " | ".join(cells.get((r, c), "") for c in range(1, 8) if (r, c) in cells),
                              "target": " | ".join(got.get((r, c), "") for c in range(1, 8) if (r, c) in got)})
    for label, zh, en, _ in short_units(ctx):
        units.append({"id": label.replace(" ", "-"), "source": zh, "target": en or ""})
    source = _source_emails(ctx)
    emails, _ = _emails(ctx)
    for eid, e in source.items():
        body = (emails or {}).get(eid, {}).get("body") or []
        if len(body) == len(e["body"]):
            units += [{"id": f"email-{eid}-body-{k + 1}", "source": zh, "target": en} for k, (zh, en) in enumerate(zip(e["body"], body))]
        else:
            units.append({"id": f"email-{eid}-body", "source": "\n".join(e["body"]), "target": "\n".join(body)})
    for sheet_name, name in ((SRC_DEADLINES, DEADLINES), (SRC_QUICK, QUICK)):
        src_rows = _sheets(ctx.input(sheet_name))[0][1]
        rows, _ = _rows(ctx, name)
        for r in range(FIRST):
            zh = [str(v) for v in src_rows[r] if isinstance(v, str) and HAN.search(v)]
            if zh:
                got = (rows or [])[r] if rows and len(rows) > r else []
                units.append({"id": f"{name}-r{r + 1}", "source": "\n".join(zh), "target": "\n".join(str(v) for v in got if isinstance(v, str))})
    return units
