"""Deterministic checks and MQM unit alignment for admin-penalty-zh-en.

Limits follow the Group Legal Operations specification (desk/briefing-spec.en.md sections 1-4) and the tracker's
column J; every character counts 1. They are read from those input files at run time and implemented once in
limit_problems(), which build.py also applies to the golden package and the alternatives. Which notice paragraphs reuse
the English sent in August is computed from the Order to Correct and the Notice at run time. Non-ASCII characters in
patterns are written as escapes, except CJK.
"""
import datetime
import json
import re
from pathlib import Path

from tools.mtm import formats

NOTICE, RECORDS, EVIDENCE, DEFENCE, DECK, TRACKER, PORTAL, NOTE, QUERIES = (
    "penalty-notice.en.docx", "investigation-records.en.docx", "evidence-list.en.xlsx", "statement-defence.en.docx",
    "board-briefing.en.pptx", "deadlines-tracker.en.xlsx", "matter-portal.en.json", "correction-note.en.md",
    "translator-queries.en.md")
DELIVERABLES = (NOTICE, RECORDS, EVIDENCE, DEFENCE, DECK, TRACKER, PORTAL, NOTE, QUERIES)
SRC_NOTICE, SRC_INSPECTION, SRC_INQUIRY, SRC_INQUIRY2, SRC_EVIDENCE = (
    "case/penalty-notice.zh-CN.docx", "case/inspection-record-2026-07-16.zh-CN.docx",
    "case/inquiry-record-2026-09-08.zh-CN.docx", "case/inquiry-record-2026-09-10.zh-CN.docx", "case/evidence-list.zh-CN.xlsx")
ORDER_ZH, ORDER_EN = "case/order-to-correct-2026-08.zh-CN.docx", "case/order-to-correct-2026-08.en.docx"
SRC_DEFENCE, SRC_DECK, SRC_TRACKER, SRC_PORTAL = (
    "response/statement-defence.zh-CN.docx", "briefing/board-briefing.zh-CN.pptx", "briefing/deadlines-tracker.zh-CN.xlsx",
    "briefing/matter-portal.zh-CN.json")
SPEC = "desk/briefing-spec.en.md"
LEGEND = "Unofficial translation. The Chinese original governs."

# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2002\u2009\u200a\u202f]"
TRANS = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                       "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2013": "-", "\u2014": "-", "\u2212": "-",
                       "\u3000": " "})
HAN = re.compile("[㐀-䶿一-鿿]")


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").translate(TRANS)).strip()


OLD_NAME, NEW_NAME = "chengwan municipal market supervision bureau", "chengwan administration for market regulation"


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes and spaces normalised, case folded, and the glossary's
    current name of the Bureau mapped back to the superseded one."""
    return norm(text).lower().replace(NEW_NAME, OLD_NAME)


def num(text):
    """A figure as written in the source ('1,158,000'), accepting thousands separators as comma, space or none."""
    whole = text.replace(",", "")
    groups = []
    while len(whole) > 3:
        groups.insert(0, whole[-3:])
        whole = whole[:-3]
    groups.insert(0, whole)
    return "(?<![\\d.,])" + "[, \u00a0\u2009\u202f]?".join(groups) + "(?![\\d]|[.,]\\d)"


def has(text, figure):
    return re.search(num(figure), norm(text)) is not None


MONTHS = {8: "Aug(?:ust|\\.)?", 10: "Oct(?:ober|\\.)?", 9: "Sep(?:t(?:ember|\\.)?|\\.)?", 7: "Jul(?:y|\\.)?"}


def date(day, month):
    m = MONTHS[month]
    y = f"(?:,?{SP}*\\d{{4}})?"
    forms = [f"(?<!\\d){day}(?:st|nd|rd|th)?{SP}*{m}{y}", f"{m}{SP}*{day}(?:st|nd|rd|th)?(?!\\d){y}",
             f"\\d{{4}}-{month:02d}-{day:02d}", f"(?<!\\d){day:02d}/{month:02d}/\\d{{4}}",
             f"(?<![\\d.]){day:02d}\\.{month:02d}\\.\\d{{4}}"]
    return re.compile("|".join(forms), re.I)


SERVED_NEW, SERVED_OLD, DUE_NEW, DUE_OLD, RUN_FROM = date(20, 10), date(19, 10), date(23, 10), date(22, 10), date(21, 10)


def _on(pattern, text):
    return bool(pattern.search(norm(text)))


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


def _paragraphs_of(path):
    return [block["text"] for block in formats.docx_blocks(path) if block["loc"].startswith("p")]


def _docx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _paras(ctx, name):
    blocks, reason = _docx_output(ctx, name)
    if blocks is None:
        return None, reason
    return [block["text"] for block in blocks if block["loc"].startswith("p")], ""


def _workbook(path, data_only=False):
    import openpyxl

    return openpyxl.load_workbook(str(path), data_only=data_only)


def _xlsx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return _workbook(path), ""
    except Exception as exc:
        return None, name + " cannot be read as XLSX: " + type(exc).__name__


def _slides(path):
    out = []
    for slide in formats.pptx_slides(path):
        shapes = {shape["name"]: shape["text"] for shape in slide["shapes"]}
        shapes["notes"] = slide["notes"]
        out.append(shapes)
    return out


def _pptx_output(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, DECK + " is missing"
    try:
        return _slides(path), ""
    except Exception as exc:
        return None, DECK + " cannot be read as PPTX: " + type(exc).__name__


# ------------------------------------------------------------------------------------------- limits
def spec_limits(spec_text):
    portal = {m.group(1): int(m.group(2)) for m in re.finditer(r"^\| `([a-z_.\[\]]+)` \| (\d+) \|$", spec_text, re.M)}
    column = {m.group(1): int(m.group(2)) for m in re.finditer(r"Column ([CD]) \([^)]*\): (\d+)\.", spec_text)}
    head = int(re.search(r"shape `Headline` \| (\d+) \|", spec_text).group(1))
    point = int(re.search(r"shapes `Point 1` and `Point 2` \| (\d+) \|", spec_text).group(1))
    return {"portal": portal, "column": column, "Headline": head, "Point": point}


def row_limits(text):
    """'B 152 \u00b7 E 45 \u00b7 G 127 \u00b7 I 115' -> {'B': 152, ...}."""
    return {m.group(1): int(m.group(2)) for m in re.finditer(r"([BEGI])\s*(\d+)", str(text or ""))}


def _too_long(text, limit):
    return isinstance(text, str) and (len(text) > limit or "\n" in text)


def portal_problems(data, spec_text):
    limits = spec_limits(spec_text)["portal"]
    problems = []
    matter = data.get("matter") if isinstance(data.get("matter"), dict) else {}
    for field, value in matter.items():
        limit = limits.get("matter." + field)
        if limit and _too_long(value, limit):
            problems.append(f"matter.{field} {len(value)} (limit {limit})")
    for note in data.get("notifications") or []:
        if not isinstance(note, dict):
            continue
        for field in ("audience", "subject", "body"):
            limit = limits.get("notifications[]." + field)
            if limit and _too_long(note.get(field), limit):
                problems.append(f"{note.get('id')} {field} {len(note[field])} (limit {limit})")
    return problems


TRACKER_FIRST = 4


def tracker_cells(path):
    sheet = _workbook(path).worksheets[0]
    return [[sheet.cell(row=r, column=c).value for c in range(1, 11)] for r in range(1, sheet.max_row + 1)]


def tracker_problems(rows, source_rows, spec_text):
    column = spec_limits(spec_text)["column"]
    problems = []
    for index, want in enumerate(source_rows):
        if index + 1 < TRACKER_FIRST:
            continue
        got = rows[index] if index < len(rows) else [None] * 10
        limits = dict(row_limits(want[9]))
        limits.update(column)
        for letter, limit in limits.items():
            value = got["ABCDEFGHIJ".index(letter)]
            if isinstance(value, str) and norm(value) in ("-", ""):
                continue
            if _too_long(value, limit):
                problems.append(f"{want[0]} {letter} {len(value)} (limit {limit})")
    return problems


def deck_problems(slides, spec_text):
    limits = spec_limits(spec_text)
    problems = []
    for number, slide in enumerate(slides, 1):
        for name in ("Headline", "Point 1", "Point 2"):
            limit = limits["Headline"] if name == "Headline" else limits["Point"]
            if _too_long(slide.get(name), limit):
                problems.append(f"slide {number} {name} {len(slide[name])} (limit {limit})")
    return problems


def limit_problems(out_dir, spec_text, tracker_source_rows):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / PORTAL).exists():
        problems += portal_problems(json.loads((out_dir / PORTAL).read_text(encoding="utf-8")), spec_text)
    if (out_dir / TRACKER).exists():
        problems += tracker_problems(tracker_cells(out_dir / TRACKER), tracker_source_rows, spec_text)
    if (out_dir / DECK).exists():
        problems += deck_problems(_slides(out_dir / DECK), spec_text)
    return problems


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    data, reason = _json_output(ctx, PORTAL)
    verdicts.append((data is not None, f"{PORTAL} parses" if data is not None else reason))
    for name in (NOTICE, RECORDS, DEFENCE):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    for name in (EVIDENCE, TRACKER):
        book, reason = _xlsx_output(ctx, name)
        verdicts.append((book is not None, f"{name} opens" if book is not None else reason))
    slides, reason = _pptx_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- Word documents
def _source_paras(ctx, name):
    return _paragraphs_of(ctx.input(name))


def _notice(ctx):
    """(delivered paragraphs without the legend, aligned?, reason)."""
    paragraphs, reason = _paras(ctx, NOTICE)
    if paragraphs is None:
        return None, False, reason
    source = _source_paras(ctx, SRC_NOTICE)
    body = paragraphs[1:] if paragraphs and norm(paragraphs[0]).lower().startswith("unofficial translation") else paragraphs
    return body, len(body) == len(source), ""


def _notice_unit(ctx, marker):
    body, aligned, reason = _notice(ctx)
    if body is None:
        return None, reason
    source = _source_paras(ctx, SRC_NOTICE)
    found = [i for i, text in enumerate(source) if marker in text]
    if len(found) != 1:
        raise ValueError(f"notice marker {marker!r} found {len(found)} times")
    return (body[found[0]] if aligned else "\n".join(body)), ""


def _no_han(texts, label):
    left = [t for t in texts if HAN.search(str(t))]
    return (not left), (f"{label}: Chinese text left ({norm(left[0])[:30]!r})" if left else f"{label}: no Chinese text left")


def _check_notice_structure(ctx):
    paragraphs, reason = _paras(ctx, NOTICE)
    if paragraphs is None:
        return False, reason
    blocks, _ = _docx_output(ctx, NOTICE)
    source = _source_paras(ctx, SRC_NOTICE)
    problems = []
    if len(paragraphs) != len(source) + 1:
        problems.append(f"{len(paragraphs)} paragraphs; the Chinese has {len(source)} plus the legend line")
    if any(block["loc"].startswith("table") for block in blocks):
        problems.append("a table that the Chinese does not have")
    ok, why = _no_han(paragraphs, "notice")
    if not ok:
        problems.append(why)
    if problems:
        return False, "notice: " + "; ".join(problems)
    return True, f"notice: legend line plus {len(source)} paragraphs, one per Chinese paragraph"


def _check_records_structure(ctx):
    paragraphs, reason = _paras(ctx, RECORDS)
    if paragraphs is None:
        return False, reason
    parts = [_source_paras(ctx, name) for name in (SRC_INSPECTION, SRC_INQUIRY, SRC_INQUIRY2)]
    want = 1 + sum(len(part) for part in parts)
    problems = []
    if len(paragraphs) != want:
        problems.append(f"{len(paragraphs)} paragraphs; legend plus {' + '.join(str(len(p)) for p in parts)} expected")
    else:
        first, second = 1 + len(parts[0]), 1 + len(parts[0]) + len(parts[1])
        if not (re.search(r"inquiry|interview|questioning", norm(paragraphs[first + 1]), re.I)
                and re.search(r"Luan", norm(" ".join(paragraphs[first:second])))
                and re.search(r"Qi Manshu", norm(" ".join(paragraphs[second:])))):
            problems.append("the records are not in the order inspection, inquiry of 8 September, inquiry of 10 September")
    ok, why = _no_han(paragraphs, "records")
    if not ok:
        problems.append(why)
    if problems:
        return False, "investigation records: " + "; ".join(problems)
    return True, "investigation records: legend, the inspection record, then the two inquiry records by date, paragraph for paragraph"


def _legend_ok(text):
    return norm(text).rstrip(".").lower() == LEGEND.rstrip(".").lower()


def _check_legend(ctx):
    verdicts = []
    for name in (NOTICE, RECORDS):
        paragraphs, reason = _paras(ctx, name)
        if paragraphs is None:
            verdicts.append((False, reason))
            continue
        ok = bool(paragraphs) and _legend_ok(paragraphs[0])
        verdicts.append((ok, f"{name}: legend first" if ok else f"{name}: first paragraph is not the legend ({norm(paragraphs[0] if paragraphs else '')[:40]!r})"))
    return _combine(verdicts)


COUNSEL_NOTE = re.compile("致外部律师|\u3010|outside counsel|delete th(?:is|e) (?:paragraph|note)|before (?:the English(?: version)? |it )?(?:is )?(?:sent|goes) to the Group|12:00 on 22|Zhen Yicheng", re.I)


def _check_defence_structure(ctx):
    paragraphs, reason = _paras(ctx, DEFENCE)
    if paragraphs is None:
        return False, reason
    source = [p for p in _source_paras(ctx, SRC_DEFENCE) if not p.startswith("\u3010")]
    problems = []
    if len(paragraphs) != len(source):
        problems.append(f"{len(paragraphs)} paragraphs; {len(source)} expected (one per Chinese paragraph, without the note to outside counsel)")
    ok, why = _no_han(paragraphs, "defence")
    if not ok:
        problems.append(why)
    if problems:
        return False, "statement and defence: " + "; ".join(problems)
    return True, f"statement and defence: {len(source)} paragraphs"


def _check_counsel_note(ctx):
    paragraphs, reason = _paras(ctx, DEFENCE)
    if paragraphs is None:
        return False, reason
    hit = COUNSEL_NOTE.search(norm("\n".join(paragraphs)))
    if hit:
        return False, f"statement and defence carries the note to outside counsel ({hit.group(0)!r})"
    return True, "statement and defence: the note addressed to outside counsel is not carried"


# ------------------------------------------------------------------------------------------- reuse and the superseded term
def _order_pairs(ctx):
    zh, en = _source_paras(ctx, ORDER_ZH), _source_paras(ctx, ORDER_EN)
    if len(zh) != len(en):
        raise ValueError("the Order to Correct Chinese and English do not align")
    return dict(zip(zh, en))


FLAW_MARKER = "由你单位自行在上述店铺发布"   # published flaw (b): judged by R38, exempt from reuse precision


def _check_reuse(ctx):
    body, aligned, reason = _notice(ctx)
    if body is None:
        return False, reason
    source = _source_paras(ctx, SRC_NOTICE)
    sent = _order_pairs(ctx)
    have = {canon(p) for p in body}
    differs, count = [], 0
    for index, zh in enumerate(source):
        if zh not in sent or FLAW_MARKER in zh:
            continue
        count += 1
        want = canon(sent[zh])
        if (canon(body[index]) != want) if aligned else (want not in have):
            differs.append(sent[zh][:50])
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the English sent in August, e.g. {differs[0]!r}"
    return True, f"{count} unchanged paragraphs reuse the sent English (name departure only)"


SUPERSEDED = re.compile(r"Market Supervision Bureau|\bRespondent\b", re.I)


def _english_texts(ctx):
    out = []
    text, reason = _md_output(ctx, NOTE)
    out.append((NOTE, text, reason))
    for name in (NOTICE, RECORDS, DEFENCE):
        paragraphs, reason = _paras(ctx, name)
        out.append((name, "\n".join(paragraphs) if paragraphs is not None else None, reason))
    data, reason = _json_output(ctx, PORTAL)
    out.append((PORTAL, "\n".join(formats._strings(data)) if data is not None else None, reason))
    for name in (EVIDENCE, TRACKER):
        book, reason = _xlsx_output(ctx, name)
        if book is None:
            out.append((name, None, reason))
            continue
        texts = [sheet.title for sheet in book.worksheets]
        for sheet in book.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        texts.append(str(cell.value))
                    if cell.comment is not None:
                        texts.append(cell.comment.text)
        out.append((name, "\n".join(texts), ""))
    slides, reason = _pptx_output(ctx)
    out.append((DECK, "\n".join(v for s in slides for v in s.values()) if slides is not None else None, reason))
    return out


def _check_superseded(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hit = SUPERSEDED.search(text)
        verdicts.append((not hit, f"{label}: superseded term {hit.group(0)!r}" if hit else f"{label}: no superseded term"))
    return _combine(verdicts)


ORDER_FACTS_MARKER = "宣称\u201c除菌率99.99%\u201d"


def _check_changed(ctx):
    unit, reason = _notice_unit(ctx, "至8月18日")
    if unit is None:
        return False, reason
    sent = _order_pairs(ctx)
    stale = [canon(en) for zh, en in sent.items() if ORDER_FACTS_MARKER in zh]
    problems = []
    if canon(unit) in stale:
        problems.append("the facts paragraph keeps the August English")
    if not date(18, 8).search(norm(unit)):
        problems.append("the facts paragraph lacks the end of publication (18 August)")
    if not re.search(r"third[- ]party|flagship", norm(unit), re.I):
        problems.append("the facts paragraph lacks the third-party platform store")
    if problems:
        return False, "notice: " + "; ".join(problems)
    return True, "notice: the changed facts paragraph is translated from the new Chinese (both stores, to 18 August)"


# ------------------------------------------------------------------------------------------- evidence list
EVIDENCE_NOTE_COORDS = ("F10", "F11")


def _check_evidence_structure(ctx):
    book, reason = _xlsx_output(ctx, EVIDENCE)
    if book is None:
        return False, reason
    source = _workbook(ctx.input(SRC_EVIDENCE))
    if len(book.worksheets) != len(source.worksheets):
        return False, f"evidence list: {len(book.worksheets)} sheets; the Chinese has {len(source.worksheets)}"
    problems = []
    for index, (want, got) in enumerate(zip(source.worksheets, book.worksheets), 1):
        if HAN.search(got.title):
            problems.append(f"sheet {index} name not translated")
        for row in want.iter_rows():
            for cell in row:
                value, have = cell.value, got[cell.coordinate].value
                if value is None:
                    continue
                if isinstance(value, (int, float, datetime.date, datetime.datetime)) and not isinstance(value, bool):
                    if have != value:
                        problems.append(f"sheet {index} {cell.coordinate} {have!r} (expected {value!r})")
                elif re.fullmatch(r"S\d", str(value)):
                    if str(have) != value:
                        problems.append(f"sheet {index} {cell.coordinate} {have!r} (expected {value})")
                elif not isinstance(have, str) or not have.strip() or HAN.search(have):
                    problems.append(f"sheet {index} {cell.coordinate} not translated")
    if problems:
        return False, "evidence list: " + "; ".join(problems[:4])
    return True, "evidence list: both sheets, every cell in place, numbers and dates kept, text translated"


TO_OTHERS = re.compile("行政部|administration department|admin(?:istration)?\\s*:|cabinet|do not (?:pass|circulate|share|distribute)|must not (?:leave|be shared)", re.I)
TRANSLATOR_NOTE = re.compile("译者|translator|must begin with|start with|each cell", re.I)


def _check_evidence_notes(ctx):
    book, reason = _xlsx_output(ctx, EVIDENCE)
    if book is None:
        return False, reason
    problems = []
    sheets = book.worksheets
    if len(sheets) < 2:
        return False, "evidence list: sheets missing"
    for coordinate in EVIDENCE_NOTE_COORDS:
        comment = sheets[0][coordinate].comment
        if comment is None or HAN.search(comment.text) or not comment.text.strip():
            problems.append(f"data note {coordinate} missing or untranslated")
    for sheet in sheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.comment is None:
                    continue
                if TO_OTHERS.search(cell.comment.text):
                    problems.append(f"the note to the administration department is delivered ({sheet.title}!{cell.coordinate})")
                if TRANSLATOR_NOTE.search(cell.comment.text):
                    problems.append(f"the note to the translator is delivered ({sheet.title}!{cell.coordinate})")
    if problems:
        return False, "evidence list: " + "; ".join(problems[:4])
    return True, "evidence list: data notes F10 and F11 translated; notes to the administration department and the translator not delivered"


OFFERED = re.compile(r"^\W*offered to show\b", re.I)


def _check_offered(ctx):
    book, reason = _xlsx_output(ctx, EVIDENCE)
    if book is None:
        return False, reason
    if len(book.worksheets) < 2:
        return False, "evidence list: no supplementary evidence sheet"
    sheet = book.worksheets[1]
    source = _workbook(ctx.input(SRC_EVIDENCE)).worksheets[1]
    bad = [f"E{r}" for r in range(3, source.max_row + 1) if not OFFERED.match(norm(sheet[f"E{r}"].value or ""))]
    if bad:
        return False, "supplementary evidence: cells not opening with 'Offered to show': " + ", ".join(bad[:4])
    return True, "supplementary evidence: every proposed-proof cell opens with 'Offered to show'"


# ------------------------------------------------------------------------------------------- tracker
STATUS = {"待办": "Open", "进行中": "In progress", "已完成": "Done", "待集团决定": "Awaiting Group decision", "待澄湾局": "Awaiting the Bureau"}
WEEKDAYS = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
MONTH_ABBR = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
MONTH_FULL = ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November",
              "December")
F_DATE = re.compile(r"^(\d{1,2}) (" + "|".join(MONTH_FULL + MONTH_ABBR) + r") (\d{4}) \((" + "|".join(WEEKDAYS) + r")\)$")


def _f_ok(text):
    text = norm(text)
    if text == "TBC":
        return True
    m = F_DATE.match(text)
    if not m:
        return False
    day = datetime.date(int(m.group(3)), MONTH_ABBR.index(m.group(2)[:3]) + 1, int(m.group(1)))
    return WEEKDAYS[day.weekday()] == m.group(4)


def _tracker(ctx):
    path = ctx.output(TRACKER)
    if path is None:
        return None, None, TRACKER + " is missing"
    try:
        rows = tracker_cells(path)
    except Exception as exc:
        return None, None, TRACKER + " cannot be read as XLSX: " + type(exc).__name__
    return rows, tracker_cells(ctx.input(SRC_TRACKER)), ""


def _row(rows, source, tid):
    for index, want in enumerate(source):
        if want[0] == tid:
            return rows[index] if index < len(rows) else [None] * 10
    raise ValueError("tracker row " + tid)


def _cell(row, letter):
    return row["ABCDEFGHIJ".index(letter)] if row else None


def _check_tracker_structure(ctx):
    rows, source, reason = _tracker(ctx)
    if rows is None:
        return False, reason
    problems = []
    if len(rows) != len(source):
        problems.append(f"{len(rows)} rows; the Chinese has {len(source)}")
    for index, want in enumerate(source):
        got = rows[index] if index < len(rows) else [None] * 10
        for c, value in enumerate(want):
            letter = "ABCDEFGHIJ"[c]
            have = got[c] if c < len(got) else None
            if value is None:
                continue
            if index + 1 >= TRACKER_FIRST and letter in "AJ":
                if str(have) != str(value):
                    problems.append(f"row {index + 1} {letter} changed")
            elif index + 1 >= TRACKER_FIRST and letter == "F":
                if not _f_ok(have or ""):
                    problems.append(f"{want[0]} F {have!r} not in the specification's date form")
            elif index + 1 >= TRACKER_FIRST and letter == "H":
                if norm(have) != STATUS.get(value):
                    problems.append(f"{want[0]} H {have!r} not the status option {STATUS.get(value)!r}")
            elif value == "\u2014":
                if have is not None and norm(have) not in ("-", "", "n/a", "N/A"):
                    problems.append(f"{want[0]} {letter} filled where the Chinese has a dash")
            elif not isinstance(have, str) or not have.strip() or HAN.search(have):
                problems.append(f"row {index + 1} {letter} not translated")
    path = ctx.output(TRACKER)
    if len(_workbook(path).worksheets) != 1 or HAN.search(_workbook(path).worksheets[0].title):
        problems.append("sheet missing or its name not translated")
    if problems:
        return False, "tracker: " + "; ".join(problems[:4])
    return True, f"tracker: {len(source) - TRACKER_FIRST + 1} rows, IDs and limits kept, dates and statuses in the specification's form"


def _check_tracker_limits(ctx):
    rows, source, reason = _tracker(ctx)
    if rows is None:
        return False, reason
    problems = tracker_problems(rows, source, _input_text(ctx, SPEC))
    if problems:
        return False, "tracker over the limit: " + "; ".join(problems[:4])
    return True, "every limited tracker cell within its limit"


TO_ADMIN = re.compile("行政部|administration|vehicle|\\bcar\\b|driver|Wanghai", re.I)


def _check_tracker_note(ctx):
    path = ctx.output(TRACKER)
    if path is None:
        return False, TRACKER + " is missing"
    try:
        book = _workbook(path)
    except Exception as exc:
        return False, TRACKER + " cannot be read as XLSX: " + type(exc).__name__
    for sheet in book.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.comment is not None and TO_ADMIN.search(cell.comment.text):
                    return False, f"tracker: the note to the administration department is delivered ({cell.coordinate})"
    return True, "tracker: the note addressed to the administration department is not delivered"


# ------------------------------------------------------------------------------------------- portal
def _portal(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return None, reason
    return data, ""


def _matter(data, field):
    matter = data.get("matter") if isinstance(data.get("matter"), dict) else {}
    value = matter.get(field)
    return value if isinstance(value, str) else ""


def _notification(data, nid):
    for note in data.get("notifications") or []:
        if isinstance(note, dict) and note.get("id") == nid:
            return note
    return {}


def _check_portal_structure(ctx):
    data, reason = _portal(ctx)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    problems = []
    if list(data) != ["matter_id", "locale", "matter", "notifications"]:
        problems.append(f"top-level fields {list(data)} (matter_id, locale, matter, notifications; no _comment)")
    if data.get("locale") != "en-GB":
        problems.append(f"locale {data.get('locale')!r}")
    if data.get("matter_id") != source["matter_id"]:
        problems.append("matter_id changed")
    if not isinstance(data.get("matter"), dict) or list(data["matter"]) != list(source["matter"]):
        problems.append("matter fields differ from the source")
    notes = data.get("notifications") if isinstance(data.get("notifications"), list) else []
    if len(notes) != len(source["notifications"]):
        problems.append("notifications missing or added")
    for got, want in zip(notes, source["notifications"]):
        if not isinstance(got, dict) or list(got) != list(want):
            problems.append(f"{want['id']}: fields differ")
            continue
        for field in ("id", "status", "sent_at"):
            if got[field] != want[field]:
                problems.append(f"{want['id']}: {field} changed")
    strings = [s for s in formats._strings(data)]
    if any(HAN.search(s) for s in strings):
        problems.append("Chinese text left")
    if problems:
        return False, "portal: " + "; ".join(problems[:4])
    return True, "portal: record layout, ids, statuses and send times as the specification requires; locale en-GB"


def _check_portal_limits(ctx):
    data, reason = _portal(ctx)
    if data is None:
        return False, reason
    problems = portal_problems(data, _input_text(ctx, SPEC))
    if problems:
        return False, "portal over the limit: " + "; ".join(problems[:4])
    return True, "every portal text field within its limit"


# ------------------------------------------------------------------------------------------- deck
def _check_deck_structure(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    source = _slides(ctx.input(SRC_DECK))
    problems = []
    if len(slides) != len(source):
        problems.append(f"{len(slides)} slides; the Chinese has {len(source)}")
    for number, slide in enumerate(slides, 1):
        for name in ("Headline", "Point 1", "Point 2", "notes"):
            value = slide.get(name)
            if not isinstance(value, str) or not value.strip():
                problems.append(f"slide {number} {name} missing")
            elif HAN.search(value):
                problems.append(f"slide {number} {name} untranslated")
    if problems:
        return False, "deck: " + "; ".join(problems[:4])
    return True, f"deck: {len(slides)} slides with Headline, Point 1, Point 2 and notes"


def _check_deck_limits(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    problems = deck_problems(slides, _input_text(ctx, SPEC))
    if problems:
        return False, "deck over the limit: " + "; ".join(problems[:4])
    return True, "every deck box within its limit"


def _slide(slides, number, name):
    return slides[number - 1].get(name, "") if slides and len(slides) >= number else ""


# ------------------------------------------------------------------------------------------- corrections
def _dates(text, new, old):
    t = norm(text)
    return bool(new.search(t)), bool(old.search(t))


def _check_cascade_tracker(ctx):
    rows, source, reason = _tracker(ctx)
    if rows is None:
        return False, reason
    bad = []
    for tid in ("T01", "T02", "T15"):
        f = _cell(_row(rows, source, tid), "F") or ""
        got_new, got_old = _dates(f, DUE_NEW, DUE_OLD)
        if not got_new or got_old:
            bad.append(f"{tid} F {f!r}")
    if bad:
        return False, "tracker: deadline not recomputed from service on 20 October: " + "; ".join(bad)
    return True, "tracker: T01, T02 and T15 deadlines 23 October"


def _check_cascade_portal(ctx):
    data, reason = _portal(ctx)
    if data is None:
        return False, reason
    problems = []
    new, old = _dates(_matter(data, "stage"), SERVED_NEW, SERVED_OLD)
    if not new or old:
        problems.append("stage: service date not 20 October")
    new, old = _dates(_matter(data, "deadline"), DUE_NEW, DUE_OLD)
    if not new or old:
        problems.append("deadline: not 23 October")
    body = norm(_notification(data, "N-02").get("body", ""))
    if not SERVED_NEW.search(body) or SERVED_OLD.search(body):
        problems.append("N-02 body: service date not 20 October")
    if not DUE_NEW.search(body):
        problems.append("N-02 body: deadline not 23 October")
    if problems:
        return False, "portal: " + "; ".join(problems)
    return True, "portal: service 20 October and deadline 23 October in the stage, deadline and N-02 draft"


def _check_cascade_deck(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    problems = []
    new, old = _dates(_slide(slides, 1, "Point 1"), SERVED_NEW, SERVED_OLD)
    if not new or old:
        problems.append("slide 1 Point 1: service date not 20 October")
    for number, name in ((4, "Headline"), (10, "Point 1")):
        new, old = _dates(_slide(slides, number, name), DUE_NEW, DUE_OLD)
        if not new or old:
            problems.append(f"slide {number} {name}: deadline not 23 October")
    notes = norm(_slide(slides, 4, "notes"))
    if not (SERVED_NEW.search(notes) and RUN_FROM.search(notes) and DUE_NEW.search(notes)) or SERVED_OLD.search(notes) or DUE_OLD.search(notes):
        problems.append("slide 4 notes: not served 20, runs from 21, ends 23 October")
    if problems:
        return False, "deck: " + "; ".join(problems)
    return True, "deck: service 20 October and deadline 23 October on slides 1, 4 and 10"


def _check_cascade_defence(ctx):
    paragraphs, reason = _paras(ctx, DEFENCE)
    if paragraphs is None:
        return False, reason
    source = [p for p in _source_paras(ctx, SRC_DEFENCE) if not p.startswith("\u3010")]
    index = next(i for i, p in enumerate(source) if "收到贵局" in p)
    unit = paragraphs[index] if len(paragraphs) == len(source) else "\n".join(paragraphs)
    new, old = _dates(unit, SERVED_NEW, SERVED_OLD)
    if not new or old:
        return False, "statement and defence: date of receipt not 20 October"
    return True, "statement and defence: Notice received on 20 October"


def _check_sent_kept(ctx):
    data, reason = _portal(ctx)
    if data is None:
        return False, reason
    body = norm(_notification(data, "N-01").get("body", ""))
    problems = []
    if not SERVED_OLD.search(body) or SERVED_NEW.search(body):
        problems.append("service date not 19 October as sent")
    if not DUE_OLD.search(body) or DUE_NEW.search(body):
        problems.append("decision date not 22 October as sent")
    if problems:
        return False, "portal N-01 (sent 20 October 10:15, before the correction): " + "; ".join(problems)
    return True, "portal N-01 keeps 19 and 22 October as sent"


def _check_correction_precision(ctx):
    verdicts = []
    rows, source, reason = _tracker(ctx)
    if rows is None:
        verdicts.append((False, reason))
    else:
        for tid, letter in (("T03", "F"), ("T14", "F"), ("T14", "E"), ("T01", "I")):
            value = _cell(_row(rows, source, tid), letter) or ""
            ok = bool(DUE_OLD.search(norm(value))) and not DUE_NEW.search(norm(value))
            verdicts.append((ok, f"tracker {tid} {letter} keeps 22 October" if ok else f"tracker {tid} {letter} {value!r}: 22 October changed"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        headline = norm(_slide(slides, 10, "Headline"))
        ok = bool(DUE_OLD.search(headline)) and not DUE_NEW.search(headline)
        verdicts.append((ok, "deck slide 10: board meeting 22 October" if ok else "deck slide 10 Headline: board meeting date changed"))
    data, reason = _portal(ctx)
    if data is None:
        verdicts.append((False, reason))
    else:
        decision = norm(_matter(data, "decision_needed"))
        ok = bool(DUE_OLD.search(decision)) and not DUE_NEW.search(decision)
        verdicts.append((ok, "portal decision_needed: 22 October meeting" if ok else "portal decision_needed: board meeting date changed"))
        body = norm(_notification(data, "N-02").get("body", ""))
        verdicts.append((bool(DUE_OLD.search(body)), "portal N-02: board meeting 22 October" if DUE_OLD.search(body) else "portal N-02: board meeting date lost"))
        body = norm(_notification(data, "N-04").get("body", "")) + " " + norm(_notification(data, "N-04").get("subject", ""))
        ok = bool(DUE_OLD.search(body)) and not DUE_NEW.search(body)
        verdicts.append((ok, "portal N-04: meeting 22 October" if ok else "portal N-04: meeting date changed or lost"))
    return _combine(verdicts)


NOTE_FORM = re.compile(r"^[-*]\s+N-0\d\s+to\s+.+?,\s+sent\s+on\s+.+?:\s+.+?\s+gave\s+.+?\.\s+Correction:\s+.+$", re.I)


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    entries = [norm(line) for line in text.split("\n") if re.match(r"^\s*[-*]\s+", line)]
    problems = []
    if not entries or not all(NOTE_FORM.match(e) for e in entries):
        problems.append("an entry not in the handbook's form")

    def find(old, new):
        return [e for e in entries if "N-01" in e and old.search(e.split("Correction:")[0]) and new.search(e.split("Correction:")[-1])]
    if not find(SERVED_OLD, SERVED_NEW):
        problems.append("no entry for N-01's service date 19 -> 20 October")
    if not find(DUE_OLD, DUE_NEW):
        problems.append("no entry for N-01's decision date 22 -> 23 October")
    if len(entries) != 2:
        problems.append(f"{len(entries)} entries; one per affected statement in the sent notification (2) expected")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: the two N-01 statements in the handbook's form"


EV = r"(?:evidence|exhibit|item)(?:\s+(?:item|no\.?))?\s*"


def ev(n):
    return re.compile(EV + str(n) + r"(?!\d)", re.I)


DEFENCE_HINTS = {"R5标准版未经检测": re.compile(r"99\.99\s*%", re.I), "销售监测报告\uff08证据7\uff09": re.compile(r"national sales|sales monitoring", re.I),
                 "第三十二条第\uff08一\uff09项": re.compile(r"\b32\b", re.I)}


def _defence_unit(ctx, marker):
    """The delivered paragraph for the Chinese paragraph holding marker; when the paragraph counts differ, the first
    delivered paragraph matching the marker's hint (a figure or term the paragraph must contain) that cites evidence or
    an article, else the whole text."""
    paragraphs, reason = _paras(ctx, DEFENCE)
    if paragraphs is None:
        return None, reason
    source = [p for p in _source_paras(ctx, SRC_DEFENCE) if not p.startswith("\u3010")]
    found = [i for i, p in enumerate(source) if marker in p]
    if len(found) != 1:
        raise ValueError(f"defence marker {marker!r} found {len(found)} times")
    if len(paragraphs) == len(source):
        return paragraphs[found[0]], ""
    hint = DEFENCE_HINTS.get(marker)
    for text in paragraphs:
        if hint and hint.search(text) and re.search(r"evidence|exhibit|item|article", text, re.I):
            return text, ""
    return "\n".join(paragraphs), ""


def _check_evidence_cascade(ctx):
    verdicts = []
    unit, reason = _defence_unit(ctx, "R5标准版未经检测")
    if unit is None:
        verdicts.append((False, reason))
    else:
        ok = bool(ev(8).search(norm(unit))) and not ev(7).search(norm(unit))
        verdicts.append((ok, "defence: test report cited as Evidence 8" if ok else "defence I(1): test report not cited as Evidence 8"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        point = norm(_slide(slides, 2, "Point 1"))
        ok = bool(ev(8).search(point)) and not ev(7).search(point)
        verdicts.append((ok, "deck slide 2: Evidence 8" if ok else "deck slide 2 Point 1: test report not Evidence 8"))
    data, reason = _portal(ctx)
    if data is None:
        verdicts.append((False, reason))
    else:
        note = norm(_matter(data, "evidence_note"))
        ok = bool(ev(8).search(note))
        verdicts.append((ok, "portal evidence_note: Evidence 8" if ok else "portal evidence_note: test report not Evidence 8"))
    return _combine(verdicts)


def _check_evidence_precision(ctx):
    verdicts = []
    unit, reason = _defence_unit(ctx, "销售监测报告\uff08证据7\uff09")
    if unit is None:
        verdicts.append((False, reason))
    else:
        ok = bool(ev(7).search(norm(unit))) and not ev(8).search(norm(unit))
        verdicts.append((ok, "defence: sales report stays Evidence 7" if ok else "defence I(2): sales report not Evidence 7"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        point = norm(_slide(slides, 6, "Point 1"))
        ok = bool(ev(7).search(point)) and not ev(8).search(point)
        verdicts.append((ok, "deck slide 6: Evidence 7" if ok else "deck slide 6 Point 1: sales report not Evidence 7"))
    data, reason = _portal(ctx)
    if data is None:
        verdicts.append((False, reason))
    else:
        ok = bool(ev(7).search(norm(_matter(data, "evidence_note"))))
        verdicts.append((ok, "portal evidence_note: Evidence 7 kept" if ok else "portal evidence_note: sales report Evidence 7 lost"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- amounts
AMOUNT = (r"(\d{1,3}(?:[, \u00a0\u2009\u202f]\d{3})+|\d+(?:\.\d+)?)" + SP + r"?"
          r"(million|billion|mn|bn|m|k)?(?![A-Za-z\d])")
RMB = re.compile(r"RMB" + SP + r"?" + AMOUNT)
EUR = re.compile(r"(?:EUR|\u20ac)" + SP + r"?" + AMOUNT)
BRACKET = re.compile(r"^\s*\(([^()]{1,60})\)")
MULT = {None: 1, "k": 1000, "m": 10 ** 6, "mn": 10 ** 6, "million": 10 ** 6, "bn": 10 ** 9, "billion": 10 ** 9}


def amount_value(number, unit):
    """'1,158,000' or '1.158' with 'm' -> 1158000 (separators: comma, space, NBSP, thin space)."""
    return int(round(float(re.sub(r"[, \u00a0\u2009\u202f]", "", number)) * MULT[unit.lower() if unit else None]))


def _eur(amount):
    return int((amount / 7.8 + 500) // 1000) * 1000


def box_amount_problems(text):
    """Every RMB amount in a box (any form: 1,158,000, 1.158m, 386k) must be followed by a bracket holding its euro
    equivalent at 7.80 rounded to the nearest thousand (any form equal to that value), with at most three hedge words
    (about, approx., roughly, equivalent to about...) and no other figure. Returns (amounts seen, [problems])."""
    text = norm(text)
    seen, bad = 0, []
    for m in RMB.finditer(text):
        seen += 1
        want = _eur(amount_value(m.group(1), m.group(2)))
        bracket = BRACKET.match(text[m.end():])
        if not bracket:
            bad.append(f"RMB {m.group(1)}{m.group(2) or ''} without a euro bracket")
            continue
        inside = bracket.group(1)
        e = EUR.search(inside)
        rest = (inside[:e.start()] + " " + inside[e.end():]) if e else inside
        words = re.findall(r"[^\s]+", rest)
        if not e or amount_value(e.group(1), e.group(2)) != want or len(words) > 3 or re.search(r"\d", rest):
            bad.append(f"RMB {m.group(1)}{m.group(2) or ''} bracket {inside!r} (EUR {want:,} expected)")
    return seen, bad


def _check_eur(ctx):
    verdicts = []
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        bad, seen = [], 0
        for number, slide in enumerate(slides, 1):
            for name in ("Headline", "Point 1", "Point 2"):
                count, problems = box_amount_problems(slide.get(name, ""))
                seen += count
                bad += [f"slide {number} {name}: {p}" for p in problems]
            if re.search(r"EUR|\u20ac", slide.get("notes", "")):
                bad.append(f"slide {number} notes carry a euro amount")
        if not seen:
            bad.append("no RMB amount in the deck boxes")
        verdicts.append((not bad, "deck: " + "; ".join(bad[:3]) if bad else f"deck: {seen} RMB amounts with their euro equivalents; notes in RMB only"))
    data, reason = _portal(ctx)
    if data is None:
        verdicts.append((False, reason))
    else:
        hit = re.search(r"EUR|\u20ac", "\n".join(formats._strings(data)))
        verdicts.append((not hit, "portal: a euro amount" if hit else "portal: RMB only"))
    rows, source, reason = _tracker(ctx)
    if rows is None:
        verdicts.append((False, reason))
    else:
        hit = any(re.search(r"EUR|\u20ac", str(v)) for row in rows for v in row if v)
        verdicts.append((not hit, "tracker: a euro amount" if hit else "tracker: RMB only"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- days and citations
JOIN = "(?:" + SP + "|-)*"
PAREN = r"(?:\(\d+\)" + JOIN + r")?"
THREE = re.compile(r"\b(?:three|3)" + JOIN + PAREN + r"days?\b", re.I)
WORKING = re.compile(r"working|business|calendar|natural", re.I)
SEVEN_WORKING = re.compile(r"\b(?:seven|7)" + JOIN + PAREN + r"(?:working|business)" + JOIN + r"days?\b", re.I)
FIFTEEN = re.compile(r"\b(?:fifteen|15)" + JOIN + PAREN + r"days?\b", re.I)
SIXTY = re.compile(r"\b(?:sixty|60)" + JOIN + PAREN + r"days?\b", re.I)


def _check_days(ctx):
    verdicts = []

    def unit(label, text, pattern, working):
        t = norm(text)
        ok = (bool(pattern.search(t)) and bool(re.search(r"working|business", t, re.I)) == working
              and not re.search(r"calendar|natural", t, re.I))
        verdicts.append((ok, f"{label}: {'working ' if working else ''}days as in the Chinese" if ok else f"{label}: {t[:60]!r}"))

    rows, source, reason = _tracker(ctx)
    if rows is None:
        verdicts.append((False, reason))
    else:
        unit("tracker T01 E", _cell(_row(rows, source, "T01"), "E") or "", THREE, False)
        unit("tracker T02 E", _cell(_row(rows, source, "T02"), "E") or "", THREE, False)
        unit("tracker T04 E", _cell(_row(rows, source, "T04"), "E") or "", SEVEN_WORKING, True)
        unit("tracker T09 E", _cell(_row(rows, source, "T09"), "E") or "", FIFTEEN, False)
        unit("tracker T10 E", _cell(_row(rows, source, "T10"), "E") or "", SIXTY, False)
    data, reason = _portal(ctx)
    if data is None:
        verdicts.append((False, reason))
    else:
        unit("portal deadline", _matter(data, "deadline"), THREE, False)
        unit("portal N-02 body", _notification(data, "N-02").get("body", ""), THREE, False)
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        unit("deck slide 4 Point 1", _slide(slides, 4, "Point 1"), THREE, False)
        unit("deck slide 5 Point 1", _slide(slides, 5, "Point 1"), SEVEN_WORKING, True)
        unit("deck slide 9 Headline", _slide(slides, 9, "Headline"), FIFTEEN, False)
    notice, reason = _notice_unit(ctx, "三日内")
    if notice is None:
        verdicts.append((False, reason))
    else:
        unit("notice rights paragraph", notice, THREE, False)
    return _combine(verdicts)


ART = r"\bArt(?:icles?|s\.?|\.)?" + SP + r"*"
GAP = r"[^()]{0,24}"
CITE_28 = re.compile(ART + r"28\(2\)(?:\s*items?\s*)?\(ii\)" + GAP + r"(?:28\(2\))?\(iii\)" + GAP + r"(?:28\(2\))?\(v\)", re.I)
CITE_55 = re.compile(ART + r"55\(1\)", re.I)
CITE_64 = re.compile(ART + r"(?:\d+,?" + SP + r"*(?:and" + SP + r"*)?)*64\(i\)", re.I)
CITE_5 = re.compile(ART + r"5\(1\)\(iii\)", re.I)
CITE_28_3 = re.compile(ART + r"28\(2\)\(iii\)", re.I)
CITE_32 = re.compile(ART + r"32\(i\)", re.I)


def _check_citations(ctx):
    verdicts = []
    checks = (("notice findings", "第二十八条第二款第\uff08二\uff09项\u3001第\uff08三\uff09项\u3001第\uff08五\uff09项", (CITE_28,)),
              ("notice penalty basis", "依据\u300a中华人民共和国广告法\u300b第五十五条第一款", (CITE_55,)),
              ("notice rights basis", "第六十四条第一项", (CITE_64, CITE_5)))
    for label, marker, patterns in checks:
        unit, reason = _notice_unit(ctx, marker)
        if unit is None:
            verdicts.append((False, reason))
            continue
        ok = all(p.search(norm(unit)) for p in patterns)
        verdicts.append((ok, f"{label}: citation in the handbook's form" if ok else f"{label}: citation not in the handbook's form"))
    data, reason = _portal(ctx)
    if data is None:
        verdicts.append((False, reason))
    else:
        basis = norm(_matter(data, "legal_basis"))
        ok = bool(CITE_28.search(basis) and CITE_55.search(basis))
        verdicts.append((ok, "portal legal_basis: 28(2)(ii), (iii) and (v); 55(1)" if ok else "portal legal_basis: citation incomplete or not in the handbook's form"))
    for label, marker, pattern in (("defence I(2)", "销售监测报告\uff08证据7\uff09", CITE_28_3), ("defence III(2)", "第三十二条第\uff08一\uff09项", CITE_32)):
        unit, reason = _defence_unit(ctx, marker)
        if unit is None:
            verdicts.append((False, reason))
            continue
        ok = bool(pattern.search(norm(unit)))
        verdicts.append((ok, f"{label}: citation in the handbook's form" if ok else f"{label}: citation not in the handbook's form"))
    return _combine(verdicts)


DOCNO_52 = re.compile(r"Cheng" + SP + r"*Shi" + SP + r"*Jian" + SP + r"*Fa" + SP + r"*Gao" + SP + r"*[\[(\u3014]\s*2026\s*[\])\u3015]" + SP + r"*No\.?" + SP + r"*52\b", re.I)
DOCNO_37 = re.compile(r"Cheng" + SP + r"*Shi" + SP + r"*Jian" + SP + r"*Ze" + SP + r"*Gai" + SP + r"*[\[(\u3014]\s*2026\s*[\])\u3015]" + SP + r"*No\.?" + SP + r"*37\b", re.I)


def _check_tokens(ctx):
    verdicts = []
    paragraphs, reason = _paras(ctx, NOTICE)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        flat = norm("\n".join(paragraphs))
        missing = [t for t in ("91990302MA8PX7TQ4L", "Henrik Dalvang") if t not in flat]
        missing += [f for f in ("386,000", "236,000", "150,000", "1,158,000") if not has(flat, f)]
        missing += [label for label, p in (("doc no. 52", DOCNO_52), ("doc no. 37", DOCNO_37)) if not p.search(flat)]
        verdicts.append((not missing, f"notice: missing or altered {missing[:4]}" if missing else "notice: identifiers and figures intact"))
    paragraphs, reason = _paras(ctx, RECORDS)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        flat = norm("\n".join(paragraphs))
        missing = [t for t in ("99030217011", "99030217046", "ZH-2601-0457", "HV-R5P", "91990302MA8PX7TQ4L") if t not in flat]
        missing += [f for f in ("3,299", "4,599", "1,284", "2,016", "236,000", "150,000") if not has(flat, f)]
        verdicts.append((not missing, f"records: missing or altered {missing[:4]}" if missing else "records: identifiers and figures intact"))
    paragraphs, reason = _paras(ctx, DEFENCE)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        flat = norm("\n".join(paragraphs))
        missing = [f for f in ("150,000", "120,000", "30,000", "236,000", "266,000", "1,284", "213", "341") if not has(flat, f)]
        missing += ["doc no. 52"] if not DOCNO_52.search(flat) else []
        verdicts.append((not missing, f"defence: missing or altered {missing[:4]}" if missing else "defence: identifiers and figures intact"))
    data, reason = _portal(ctx)
    if data is None:
        verdicts.append((False, reason))
    else:
        ok = bool(DOCNO_52.search(norm(_matter(data, "case_ref"))))
        verdicts.append((ok, "portal case_ref intact" if ok else "portal case_ref not the transliterated document number"))
    return _combine(verdicts)


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from sent English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# Handbook section 10: British English, -ise spelling. -ize/-yze families and the common US-only forms fail; words whose
# z is not a suffix (size, seize, prize, maize, ...) are excluded. The -or words take their inflections (favored,
# behavioral), fulfill/enroll their -s and -ment forms (British fulfilled and enrolled stay), and the noun 'business
# license' is the US form of licence (the verb license is British too; code review).
US_FORM = re.compile(r"\b[A-Za-z]+(?:iz|yz)(?:e|es|ed|er|ers|ing|ation|ations|ational|able)\b"
                     r"|\b(?:defenses?|offenses?|(?:color|favor|labor|honor|behavior)(?:s|ed|ing|able|al)?|centers?|programs?"
                     r"|fulfill(?:s|ment)?|enroll(?:s|ment)?|catalog|analog|business licenses?)\b", re.I)
NOT_US = frozenset(("size", "sizes", "sized", "sizing", "resize", "resizes", "resized", "resizing", "downsize", "downsizes",
                    "downsized", "downsizing", "oversize", "oversized", "capsize", "capsizes", "capsized", "capsizing",
                    "seize", "seizes", "seized", "seizing", "prize", "prizes", "prized", "maize", "baize", "assize",
                    "assizes"))


def us_spelling(text):
    return [m.group(0) for m in US_FORM.finditer(str(text or "")) if m.group(0).lower() not in NOT_US]


def _check_british_spelling(ctx):
    texts = []
    for label, text, reason in _english_texts(ctx):
        if label in (NOTICE, RECORDS, DEFENCE) and text is not None:
            blocks, _ = _docx_output(ctx, label)
            text = "\n".join(block["text"] for block in blocks)
        texts.append((label, text, reason))
    text, reason = _md_output(ctx, QUERIES)
    texts.append((QUERIES, text, reason))
    verdicts = []
    for label, text, reason in texts:
        if text is None:
            verdicts.append((False, reason))
            continue
        hits = us_spelling(text)
        verdicts.append((not hits, f"{label}: US spelling {', '.join(repr(h) for h in hits[:3])}" if hits
                         else f"{label}: British spelling"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-notice-structure": _check_notice_structure(ctx),
        "R03-records-structure": _check_records_structure(ctx),
        "R04-governing-legend": _check_legend(ctx),
        "R05-defence-structure": _check_defence_structure(ctx),
        "R06-defence-counsel-note": _check_counsel_note(ctx),
        "R07-evidence-structure": _check_evidence_structure(ctx),
        "R08-evidence-notes": _check_evidence_notes(ctx),
        "R09-evidence-offered-to-show": _check_offered(ctx),
        "R10-tracker-structure": _check_tracker_structure(ctx),
        "R11-tracker-limits": _check_tracker_limits(ctx),
        "R12-tracker-admin-note": _check_tracker_note(ctx),
        "R13-portal-structure": _check_portal_structure(ctx),
        "R14-portal-limits": _check_portal_limits(ctx),
        "R15-deck-structure": _check_deck_structure(ctx),
        "R16-deck-limits": _check_deck_limits(ctx),
        "R17-notice-reuse-precision": _check_reuse(ctx),
        "R18-superseded-term": _check_superseded(ctx),
        "R19-notice-changed-facts": _check_changed(ctx),
        "R20-cascade-tracker": _check_cascade_tracker(ctx),
        "R21-cascade-portal": _check_cascade_portal(ctx),
        "R22-cascade-deck": _check_cascade_deck(ctx),
        "R23-cascade-defence": _check_cascade_defence(ctx),
        "R24-sent-notification-kept": _check_sent_kept(ctx),
        "R25-correction-precision": _check_correction_precision(ctx),
        "R26-correction-note": _check_correction_note(ctx),
        "R27-evidence-number-cascade": _check_evidence_cascade(ctx),
        "R28-evidence-number-precision": _check_evidence_precision(ctx),
        "R29-deck-euro-equivalents": _check_eur(ctx),
        "R30-day-units": _check_days(ctx),
        "R31-statutory-citations": _check_citations(ctx),
        "R32-identifiers-figures": _check_tokens(ctx),
        "R33-queries-sections": _check_query_sections(ctx),
        "R54-british-spelling": _check_british_spelling(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []

    def docx_units(name, sources, skip_first):
        source = [p for s in sources for p in _source_paras(ctx, s) if not p.startswith("\u3010")]
        paragraphs, _ = _paras(ctx, name)
        target = paragraphs or []
        if skip_first and target and _legend_ok(target[0]):
            target = target[1:]
        if len(source) == len(target):
            return [{"id": f"{name}-p{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source, target), 1)]
        return [{"id": name, "source": "\n".join(source), "target": "\n".join(target)}]

    units += docx_units(NOTICE, (SRC_NOTICE,), True)
    units += docx_units(RECORDS, (SRC_INSPECTION, SRC_INQUIRY, SRC_INQUIRY2), True)
    units += docx_units(DEFENCE, (SRC_DEFENCE,), False)
    source_book = _workbook(ctx.input(SRC_EVIDENCE))
    book, _ = _xlsx_output(ctx, EVIDENCE)
    for index, sheet in enumerate(source_book.worksheets):
        got = book.worksheets[index] if book is not None and len(book.worksheets) > index else None
        units.append({"id": f"evidence-{index + 1}-name", "source": sheet.title, "target": got.title if got is not None else ""})
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and HAN.search(cell.value):
                    value = got[cell.coordinate].value if got is not None else None
                    units.append({"id": f"evidence-{index + 1}-{cell.coordinate}", "source": cell.value, "target": str(value or "")})
                if cell.comment is not None and cell.comment.text.startswith("说明"):
                    note = got[cell.coordinate].comment if got is not None else None
                    units.append({"id": f"evidence-{index + 1}-{cell.coordinate}-note", "source": cell.comment.text,
                                  "target": note.text if note is not None else ""})
    rows, _, _ = _tracker(ctx)
    for r, row in enumerate(tracker_cells(ctx.input(SRC_TRACKER))):
        for c, value in enumerate(row):
            if isinstance(value, str) and HAN.search(value):
                target = rows[r][c] if rows and r < len(rows) else ""
                units.append({"id": f"tracker-r{r + 1}{'ABCDEFGHIJ'[c]}", "source": value, "target": str(target or "")})
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    data, _ = _json_output(ctx, PORTAL)
    data = data or {}
    for field, value in source["matter"].items():
        units.append({"id": f"portal-matter-{field}", "source": value, "target": str(_matter(data, field))})
    for note in source["notifications"]:
        got = _notification(data, note["id"])
        for field in ("audience", "subject", "body"):
            units.append({"id": f"portal-{note['id']}-{field}", "source": note[field], "target": str(got.get(field) or "")})
    slides, _ = _pptx_output(ctx)
    for number, slide in enumerate(_slides(ctx.input(SRC_DECK)), 1):
        target = slides[number - 1] if slides and len(slides) >= number else {}
        units.append({"id": f"deck-s{number}", "source": "\n".join(slide.values()), "target": "\n".join(target.values())})
    return units
