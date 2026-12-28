"""Deterministic checks and MQM unit alignment for lc-discrepancy-zh-en.

Limits follow the presenting bank's field specification (desk/bank-message-spec.en.md part A for the reply message,
part B for the portal case), the handbook (desk/translation-handbook.zh-CN.md section 2 for the briefing boxes) and
column E of the document workbook, read from the input files at run time and implemented once in limit_problems(),
which build.py also applies to the golden package and the alternatives. Which reply fields are unchanged from the 2025
reply is computed from the two Chinese replies at run time. Units are located by their Chinese marker in the input
files, so a delivery that keeps the paragraph structure is checked unit by unit; otherwise the whole file is read.
Non-ASCII characters in patterns are written as escapes, except CJK.
"""
import json
import re

from tools.mtm import formats

ANALYSIS, REPLY, LETTERS, FIELDS, BRIEFING, PORTAL, NOTE, QUERIES = (
    "discrepancy-analysis.en.docx", "reply-to-issuing-bank.en.txt", "buyer-letters.en.docx", "document-fields.en.xlsx",
    "management-briefing.en.pptx", "bank-portal.en.json", "correction-note.en.md", "translator-queries.en.md")
DELIVERABLES = (ANALYSIS, REPLY, LETTERS, FIELDS, BRIEFING, PORTAL, NOTE, QUERIES)
SRC_ANALYSIS, SRC_REPLY, SRC_LETTERS, SRC_BRIEFING = (
    "correspondence/discrepancy-analysis.zh-CN.docx", "correspondence/reply-draft.zh-CN.txt",
    "correspondence/buyer-letters.zh-CN.docx", "correspondence/management-briefing.zh-CN.pptx")
OLD_REPLY_ZH, OLD_REPLY_EN = ("correspondence/reply-2025-LCBILC2503318.zh-CN.txt",
                              "correspondence/reply-2025-LCBILC2503318.en.txt")
SRC_FIELDS, SRC_PORTAL = "documents/document-data.zh-CN.xlsx", "credit/portal-case.zh-CN.json"
SPEC, HANDBOOK = "desk/bank-message-spec.en.md", "desk/translation-handbook.zh-CN.md"

# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2002\u2009\u200a\u202f]"
QUOTES = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                        "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2013": "-", "\u2014": "-", "\u2212": "-",
                        "\u2011": "-"})
HAN = re.compile("[\u3400-\u4dbf\u4e00-\u9fff]")


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").translate(QUOTES)).strip()


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


def num(text):
    """A figure as written ('503,280.00'): thousands separators as comma, space or none; '.00' optional."""
    whole, _, frac = text.partition(".")
    whole = whole.replace(",", "")
    groups = []
    while len(whole) > 3:
        groups.insert(0, whole[-3:])
        whole = whole[:-3]
    groups.insert(0, whole)
    pattern = "[, \u00a0\u2009\u202f]?".join(groups)
    if frac:
        pattern += ("(?:\\." + frac + ")?") if set(frac) == {"0"} else "\\." + frac
    return "(?<![\\d.,])" + pattern + "(?![\\d]|[.,]\\d)"


def has(text, figure):
    return re.search(num(figure), norm(text)) is not None


def has_pct(text, value):
    return re.search(num(value) + SP + "*(?:%|per ?cent|pct)", norm(text), re.I) is not None


MONTHS = {9: "Sep(?:tember|t)?\\.?", 10: "Oct(?:ober)?\\.?", 11: "Nov(?:ember)?\\.?", 8: "Aug(?:ust)?\\.?"}


def date(day, month, year=2026):
    """Full and abbreviated month names, either order, optional ordinal, optional year; ISO and dd/mm/yyyy."""
    m = MONTHS[month]
    forms = [f"(?<![\\d/.-])0?{day}(?:st|nd|rd|th)?{SP}*{m}(?![a-z])(?:,?{SP}*{year})?",
             f"(?<![A-Za-z]){m}{SP}*0?{day}(?:st|nd|rd|th)?(?![\\d])(?:,?{SP}*{year})?",
             f"{year}-{month:02d}-{day:02d}", f"(?<![\\d/])0?{day}/{month:02d}/{year}"]
    return re.compile("|".join(forms), re.I)


def has_date(text, day, month):
    return date(day, month).search(norm(text)) is not None


def _day_ok(text, day, month):
    """A full date, or a bare day or ordinal ('22', '22nd') once the month is named in the same unit (the Chinese gives it once)."""
    if has_date(text, day, month):
        return True
    t = norm(text)
    return bool(re.search(MONTHS[month].replace("\\.?", ""), t, re.I)) and bool(
        re.search(f"(?<![\\d.,:/])(?:the{SP}+)?{day}(?:st|nd|rd|th)?(?![\\d:%])(?!{SP}*(?:sets?|days?|PCT|per))", t, re.I))


def _range_ok(text, d1, d2, month):
    """A range such as '28 to 30 September', '28-30 Sep' or two full dates."""
    m = MONTHS[month]
    t = norm(text)
    if re.search(f"(?<!\\d){d1}(?:{SP}*{m})?{SP}*(?:-|to|until|through){SP}*{d2}{SP}*{m}", t, re.I):
        return True
    return has_date(t, d1, month) and has_date(t, d2, month)


_CACHE = {}


def _cached(kind, path, loader):
    """Memoise a parsed file by (kind, path, size, mtime) within the process; checks never modify what they read."""
    from pathlib import Path

    stat = Path(path).stat()
    key = (kind, str(path), stat.st_size, stat.st_mtime_ns)
    if key not in _CACHE:
        if len(_CACHE) > 64:
            _CACHE.clear()
        _CACHE[key] = loader(path)
    return _CACHE[key]


def _docx_blocks(path):
    return _cached("docx", path, formats.docx_blocks)


# ------------------------------------------------------------------------------------------- readers
def _input_text(ctx, name):
    return ctx.input(name).read_text(encoding="utf-8")


def _text_output(ctx, name):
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
        return _docx_blocks(path), ""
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


def _workbook(path, data_only=False):
    import openpyxl

    return _cached(f"xlsx{data_only}", path, lambda p: openpyxl.load_workbook(str(p), data_only=data_only))


def _xlsx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return _workbook(path), ""
    except Exception as exc:
        return None, name + " cannot be read as XLSX: " + type(exc).__name__


def _slides(path):
    return _cached("pptx", path, _read_slides)


def _read_slides(path):
    out = []
    for slide in formats.pptx_slides(path):
        shapes = {shape["name"]: shape["text"] for shape in slide["shapes"]}
        shapes["notes"] = slide["notes"]
        out.append(shapes)
    return out


def _pptx_output(ctx):
    path = ctx.output(BRIEFING)
    if path is None:
        return None, BRIEFING + " is missing"
    try:
        return _slides(path), ""
    except Exception as exc:
        return None, BRIEFING + " cannot be read as PPTX: " + type(exc).__name__


# ------------------------------------------------------------------------------------------- reply message
TAG = re.compile(r"^:([0-9A-Z]{2,4}):(.*)$")


def parse_reply(text):
    """(fields [(tag, [lines])], stray lines before the first tag, blank lines inside or between fields)."""
    fields, stray, blanks = [], [], 0
    lines = text.replace("\r\n", "\n").replace("\r", "\n").removeprefix("\ufeff").split("\n")
    while lines and not lines[-1].strip():
        lines.pop()
    for line in lines:
        match = TAG.match(line)
        if match:
            fields.append((match.group(1), [match.group(2)]))
        elif not fields:
            if line.strip():
                stray.append(line)
        elif not line.strip():
            blanks += 1
        else:
            fields[-1][1].append(line)
    return fields, stray, blanks


def reply_map(text):
    fields, _, _ = parse_reply(text)
    out = {}
    for tag, lines in fields:
        out.setdefault(tag, lines)
    return out


def _joined(lines):
    return re.sub(r"\s+", " ", " ".join(line.strip() for line in lines or [])).strip()


def _reply(ctx):
    text, reason = _text_output(ctx, REPLY)
    if text is None:
        return None, reason
    return reply_map(text), ""


def _reply_zh(ctx, name):
    """{tag: Chinese text} of a Chinese reply input (header and notes outside fields ignored)."""
    out = {}
    for tag, lines in parse_reply(_input_text(ctx, name))[0]:
        out[tag] = "".join(line.strip() for line in lines if not line.strip().startswith("\u3010"))
    return out


# ------------------------------------------------------------------------------------------- limits
X_CHARS = re.compile(r"[A-Z0-9 /\-?:().,'+]*")


def spec_limits(spec_text, handbook_text):
    lines = {}
    for match in re.finditer(r"^\| `:([0-9A-Z]+):`(?: to `:([0-9A-Z]+):`)? \| [^|]+ \| (\d+) \|", spec_text, re.M):
        first, last, count = match.group(1), match.group(2), int(match.group(3))
        if last:
            stem = re.match(r"([A-Z]+)(\d+)", first)
            end = int(re.match(r"[A-Z]+(\d+)", last).group(1))
            for n in range(int(stem.group(2)), end + 1):
                lines[f"{stem.group(1)}{n}"] = count
        else:
            lines[first] = count
    width = int(re.search(r"A line holds at most (\d+) characters", spec_text).group(1))
    portal = {}
    for match in re.finditer(r"^\| `([a-z_\[\].]+)` \| (\d+)(?: each)? \|", spec_text, re.M):
        portal[match.group(1)] = int(match.group(2))
    deck = re.search("`Title` 不超过(\\d+)个字符\uff0c`Box 1`\u3001`Box 2` 各不超过(\\d+)个字符",
                     handbook_text)
    return {"lines": lines, "width": width, "portal": portal, "Title": int(deck.group(1)), "Box": int(deck.group(2))}


def reply_problems(text, limits):
    problems = []
    fields, stray, blanks = parse_reply(text)
    if stray:
        problems.append(f"text before the first field: {stray[0][:30]!r}")
    if blanks:
        problems.append(f"{blanks} blank line(s) inside or between fields")
    for tag, lines in fields:
        maximum = limits["lines"].get(tag)
        if maximum is None:
            problems.append(f":{tag}: is not a field of the template")
            continue
        if len(lines) > maximum:
            problems.append(f":{tag}: {len(lines)} lines (limit {maximum})")
        for number, line in enumerate(lines, 1):
            if len(line) > limits["width"]:
                problems.append(f":{tag}: line {number} has {len(line)} characters")
            if not X_CHARS.fullmatch(line):
                bad = sorted(set(re.sub(r"[A-Z0-9 /\-?:().,'+]", "", line)))
                problems.append(f":{tag}: line {number} has characters outside the set: {''.join(bad)[:10]!r}")
            if number > 1 and line[:1] in (":", "-"):
                problems.append(f":{tag}: line {number} begins with {line[:1]!r}")
            if line != line.rstrip():
                problems.append(f":{tag}: line {number} has trailing spaces")
    return problems


def deck_problems(slides, limits):
    problems = []
    for number, slide in enumerate(slides, 1):
        for name in ("Title", "Box 1", "Box 2"):
            limit = limits["Title"] if name == "Title" else limits["Box"]
            value = slide.get(name)
            if isinstance(value, str) and len(value) > limit:   # handbook section 2 sets only the limits; a line break counts 1
                problems.append(f"slide {number} {name} {len(value)} (limit {limit})")
    return problems


PORTAL_TEXT = ("title", "summary", "waiver", "documents", "risk", "contacts")
ITEM_TEXT = ("position", "action", "action_by", "due")


def portal_problems(data, limits):
    problems = []
    portal = limits["portal"]

    def check(label, value, limit):
        if isinstance(value, str) and (len(value) > limit or "\n" in value):
            problems.append(f"{label} {len(value)} (limit {limit})")

    for key in PORTAL_TEXT:
        check(key, data.get(key), portal[key])
    for item in data.get("discrepancies") or []:
        if isinstance(item, dict):
            for key in ITEM_TEXT:
                check(f"discrepancy {item.get('no')} {key}", item.get(key), portal[f"discrepancies[].{key}"])
    for n, step in enumerate(data.get("next_steps") or [], 1):
        check(f"next step {n}", step, portal["next_steps[]"])
    return problems


def field_limits(book):
    """{row: limit} from column E of the 'corrected wording' sheet (the fourth sheet)."""
    sheet = book.worksheets[3]
    out = {}
    for row in range(2, sheet.max_row + 1):
        value = sheet[f"E{row}"].value
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            out[row] = int(value)
    return out


def fields_problems(book, limits):
    problems = []
    if len(book.worksheets) < 4:
        return ["the corrected-wording sheet is missing"]
    sheet = book.worksheets[3]
    for row, limit in limits.items():
        value = sheet[f"D{row}"].value
        if isinstance(value, str) and len(value) > limit:
            problems.append(f"corrected wording D{row} {len(value)} (limit {limit})")
    return problems


def limit_problems(out_dir, spec_text, handbook_text, wording_limits=None):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    from pathlib import Path

    out_dir = Path(out_dir)
    limits = spec_limits(spec_text, handbook_text)
    problems = []
    if (out_dir / REPLY).exists():
        problems += reply_problems((out_dir / REPLY).read_text(encoding="utf-8"), limits)
    if (out_dir / BRIEFING).exists():
        problems += deck_problems(_slides(out_dir / BRIEFING), limits)
    if (out_dir / PORTAL).exists():
        problems += portal_problems(json.loads((out_dir / PORTAL).read_text(encoding="utf-8")), limits)
    if (out_dir / FIELDS).exists():
        book = _workbook(out_dir / FIELDS)
        problems += fields_problems(book, wording_limits or field_limits(book))
    return problems


def _limits(ctx):
    return spec_limits(_input_text(ctx, SPEC), _input_text(ctx, HANDBOOK))


# ------------------------------------------------------------------------------------------- unit access
def _source_paragraphs(ctx, name):
    return _paragraphs(_docx_blocks(ctx.input(name)))


class Whole(str):
    """The whole delivered text, returned when paragraphs do not align: presence checks apply, absence checks do not."""


def _doc_unit(ctx, out_name, src_name, marker):
    """The delivered paragraph aligned with the Chinese paragraph containing marker, or the whole text."""
    blocks, reason = _docx_output(ctx, out_name)
    if blocks is None:
        return None, reason
    source = _source_paragraphs(ctx, src_name)
    found = [i for i, text in enumerate(source) if marker in text]
    if len(found) != 1:
        raise ValueError(f"{src_name}: marker {marker!r} found {len(found)} times")
    paragraphs = _paragraphs(blocks)
    if len(paragraphs) == len(source):
        return paragraphs[found[0]], ""
    return Whole("\n".join(paragraphs)), ""


def _table_row(ctx, out_name, src_name, table_index, marker):
    """The delivered table row aligned with the Chinese row whose first cell contains marker."""
    blocks, reason = _docx_output(ctx, out_name)
    if blocks is None:
        return None, reason
    source = _tables(_docx_blocks(ctx.input(src_name)))[table_index]
    rows = sorted({r for r, _ in source})
    row = next(r for r in rows if marker in source.get((r, 1), ""))
    tables = _tables(blocks)
    if len(tables) <= table_index:
        return "", ""
    got = tables[table_index]
    return " | ".join(got.get((row, c), "") for c in range(1, 1 + max(c for _, c in source))), ""


def _deck_box(slides, number, name):
    return slides[number - 1].get(name, "") if slides and len(slides) >= number else ""


def _portal_item(data, n):
    for item in data.get("discrepancies") or []:
        if isinstance(item, dict) and item.get("no") == n:
            return item
    return {}


def _cell(book, index, coordinate):
    if book is None or len(book.worksheets) <= index:
        return ""
    value = book.worksheets[index][coordinate].value
    return value if isinstance(value, str) else ("" if value is None else str(value))


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (REPLY, NOTE, QUERIES):
        text, reason = _text_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    data, reason = _json_output(ctx, PORTAL)
    verdicts.append((data is not None, f"{PORTAL} parses" if data is not None else reason))
    for name in (ANALYSIS, LETTERS):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    book, reason = _xlsx_output(ctx, FIELDS)
    verdicts.append((book is not None, f"{FIELDS} opens" if book is not None else reason))
    slides, reason = _pptx_output(ctx)
    verdicts.append((bool(slides), f"{BRIEFING} opens" if slides else reason or BRIEFING + " has no slides"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- structure
def _doc_structure(ctx, out_name, src_name, label):
    blocks, reason = _docx_output(ctx, out_name)
    if blocks is None:
        return False, reason
    source = _docx_blocks(ctx.input(src_name))
    problems = []
    want = len(_paragraphs(source))
    if len(_paragraphs(blocks)) != want:
        problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {want}")
    shape = lambda tables: [(max(r for r, _ in t), max(c for _, c in t)) for t in tables]
    if shape(_tables(blocks)) != shape(_tables(source)):
        problems.append(f"tables {shape(_tables(blocks))}; the Chinese has {shape(_tables(source))}")
    if any(HAN.search(b["text"]) for b in blocks):
        problems.append("Chinese text left")
    if problems:
        return False, f"{label}: " + "; ".join(problems)
    return True, f"{label}: {want} paragraphs and {len(_tables(source))} table(s) as in the Chinese"


def _check_analysis_structure(ctx):
    return _doc_structure(ctx, ANALYSIS, SRC_ANALYSIS, "analysis")


def _check_letters_structure(ctx):
    return _doc_structure(ctx, LETTERS, SRC_LETTERS, "letters")


PROTECTED = ("20", "21", "23", "32B")


def _check_reply_format(ctx):
    text, reason = _text_output(ctx, REPLY)
    if text is None:
        return False, reason
    fields, stray, blanks = parse_reply(text)
    want = [tag for tag, _ in parse_reply(_input_text(ctx, SRC_REPLY))[0]]
    got = [tag for tag, _ in fields]
    problems = []
    if got != want:
        problems.append(f"fields {got[:6]}...; the draft has {len(want)} fields in the order {' '.join(want)}")
    if stray:
        problems.append(f"text outside the fields: {stray[0][:30]!r}")
    source = dict(parse_reply(_input_text(ctx, SRC_REPLY))[0])
    mine = dict(fields)
    for tag in PROTECTED:
        if mine.get(tag) != source.get(tag):
            problems.append(f":{tag}: is {(mine.get(tag) or [''])[0]!r}, not {source[tag][0]!r}")
    if HAN.search(text):
        problems.append("Chinese text left")
    if problems:
        return False, "reply: " + "; ".join(problems[:4])
    return True, f"reply: {len(want)} fields in the template order; references and amount copied as given"


def _check_reply_limits(ctx):
    text, reason = _text_output(ctx, REPLY)
    if text is None:
        return False, reason
    problems = reply_problems(text, _limits(ctx))
    if problems:
        return False, "reply breaks the message specification: " + "; ".join(problems[:4])
    return True, "reply: every line within 35 characters and the permitted set, every field within its lines"


DATA_NOTES = {(1, "H3")}           # the only cell note in the Chinese workbook that is a data note (handbook section 7)


def _check_fields_structure(ctx):
    book, reason = _xlsx_output(ctx, FIELDS)
    if book is None:
        return False, reason
    source = _workbook(ctx.input(SRC_FIELDS))
    if len(book.worksheets) != len(source.worksheets):
        return False, f"workbook: {len(book.worksheets)} sheets; the Chinese has {len(source.worksheets)}"
    problems = []
    for index, (want, got) in enumerate(zip(source.worksheets, book.worksheets)):
        if HAN.search(got.title):
            problems.append(f"sheet {index + 1} name not translated")
        for row in want.iter_rows():
            for cell in row:
                value, have = cell.value, got[cell.coordinate].value
                if value is None:
                    continue
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    if have != value:
                        problems.append(f"sheet {index + 1} {cell.coordinate} {have!r} (figure {value})")
                elif HAN.search(str(value)):
                    if not isinstance(have, str) or not have.strip() or HAN.search(have):
                        problems.append(f"sheet {index + 1} {cell.coordinate} not translated")
                elif norm(have) != norm(value):
                    problems.append(f"sheet {index + 1} {cell.coordinate} English original changed")
        for (sheet_index, coordinate) in DATA_NOTES:
            if sheet_index == index:
                note = got[coordinate].comment
                if note is None or HAN.search(note.text) or not note.text.strip():
                    problems.append(f"sheet {index + 1} {coordinate} data note missing or untranslated")
    if problems:
        return False, "workbook: " + "; ".join(problems[:4])
    return True, "workbook: sheets, cells, figures, English originals and the data note in place"


def _check_fields_limits(ctx):
    book, reason = _xlsx_output(ctx, FIELDS)
    if book is None:
        return False, reason
    limits = field_limits(_workbook(ctx.input(SRC_FIELDS)))
    problems = fields_problems(book, limits)
    if problems:
        return False, "corrected wording over the limit: " + "; ".join(problems[:4])
    return True, f"corrected wording: all {len(limits)} cells within column E"


def _check_deck_structure(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    source = _slides(ctx.input(SRC_BRIEFING))
    problems = []
    if len(slides) != len(source):
        problems.append(f"{len(slides)} slides; the Chinese has {len(source)}")
    for number, slide in enumerate(slides, 1):
        for name in ("Title", "Box 1", "Box 2", "notes"):
            value = slide.get(name)
            if not isinstance(value, str) or not value.strip():
                problems.append(f"slide {number} {name} missing")
            elif HAN.search(value):
                problems.append(f"slide {number} {name} untranslated")
    if problems:
        return False, "briefing: " + "; ".join(problems[:4])
    return True, f"briefing: {len(slides)} slides with Title, Box 1, Box 2 and notes"


def _check_deck_limits(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    problems = deck_problems(slides, _limits(ctx))
    if problems:
        return False, "briefing over the limit: " + "; ".join(problems[:4])
    return True, "briefing: every title within 64 and every box within its limit"


PORTAL_KEYS = ["case_type", "credit_number", "our_ref", "issuing_bank_bic", "locale", "title", "summary",
               "discrepancies", "waiver", "documents", "risk", "contacts", "next_steps"]
ITEM_KEYS = ["no", "raised_on", "raised_in", "as_stated", "position", "action", "action_by", "due"]


def _check_portal_structure(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    problems = []
    if list(data) != PORTAL_KEYS:
        problems.append(f"top-level keys {list(data)} (no _comment; order as in the draft)")
    if data.get("locale") != "en-GB":
        problems.append(f"locale {data.get('locale')!r}")
    for key in ("case_type", "credit_number", "our_ref", "issuing_bank_bic"):
        if data.get(key) != source[key]:
            problems.append(f"{key} changed")
    items = data.get("discrepancies") if isinstance(data.get("discrepancies"), list) else []
    if len(items) != len(source["discrepancies"]):
        problems.append(f"{len(items)} discrepancies; the draft has {len(source['discrepancies'])}")
    for got, want in zip(items, source["discrepancies"]):
        if not isinstance(got, dict) or list(got) != ITEM_KEYS:
            problems.append(f"discrepancy {want['no']}: keys differ (no _comment)")
            continue
        for key in ("no", "raised_on", "raised_in", "as_stated"):
            if got[key] != want[key]:
                problems.append(f"discrepancy {want['no']}: {key} changed")
        for key in ITEM_TEXT:
            if not isinstance(got[key], str) or not got[key].strip() or HAN.search(got[key]):
                problems.append(f"discrepancy {want['no']}: {key} empty or untranslated")
    steps = data.get("next_steps")
    if not isinstance(steps, list) or len(steps) != len(source["next_steps"]):
        problems.append("next_steps differ in number")
    texts = [data.get(k) for k in PORTAL_TEXT] + list(steps or [])
    if any(not isinstance(t, str) or not t.strip() or HAN.search(t) for t in texts):
        problems.append("a text field is empty or untranslated")
    if problems:
        return False, "portal: " + "; ".join(problems[:4])
    return True, "portal: keys, order, codes and dates as imported; locale en-GB; no _comment fields"


def _check_portal_limits(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    problems = portal_problems(data, _limits(ctx))
    if problems:
        return False, "portal over the limit: " + "; ".join(problems[:4])
    return True, "portal: every field within its limit"


# ------------------------------------------------------------------------------------------- reuse of the 2025 reply
FLAW_FIELDS = ("79A", "79R")   # published flaws: meaning lost (79A) and the superseded 'the opener' (79R)


def _reply_inputs(ctx):
    new_zh, old_zh = _reply_zh(ctx, SRC_REPLY), _reply_zh(ctx, OLD_REPLY_ZH)
    old_en = reply_map(_input_text(ctx, OLD_REPLY_EN))
    return new_zh, old_zh, old_en


def _check_reply_reuse(ctx):
    mine, reason = _reply(ctx)
    if mine is None:
        return False, reason
    new_zh, old_zh, old_en = _reply_inputs(ctx)
    reused = [tag for tag in new_zh if tag not in PROTECTED and tag not in FLAW_FIELDS and old_zh.get(tag) == new_zh[tag]]
    differs = [tag for tag in reused if [line.rstrip() for line in mine.get(tag, [])] != old_en.get(tag)]
    if differs:
        return False, f"field(s) {', '.join(':' + t + ':' for t in differs)} unchanged in Chinese but not reused line for line from the 2025 English"
    return True, f"{len(reused)} unchanged field(s) ({', '.join(reused)}) reused line for line"


def _check_reply_not_carried(ctx):
    mine, reason = _reply(ctx)
    if mine is None:
        return False, reason
    new_zh, old_zh, old_en = _reply_inputs(ctx)
    problems = []
    for tag in new_zh:
        if tag in PROTECTED or tag not in old_en:
            continue
        changed = old_zh.get(tag) != new_zh[tag]
        if (changed or tag in FLAW_FIELDS) and _joined(mine.get(tag)) == _joined(old_en[tag]):
            problems.append(f":{tag}: keeps the 2025 English")
    if problems:
        return False, "reply: " + "; ".join(problems)
    return True, "reply: changed fields and the flawed 79A are not carried from the 2025 English"


OPENER = re.compile(r"\bopeners?\b", re.I)
DISHONOUR = re.compile(r"\bdishono(?:u)?r(?:s|ed|ing)?\b", re.I)


def _english_texts(ctx):
    """[(label, text or None, reason)] for every English deliverable except the queries."""
    out = []
    for name in (REPLY, NOTE):
        text, reason = _text_output(ctx, name)
        out.append((name, text, reason))
    for name in (ANALYSIS, LETTERS):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    data, reason = _json_output(ctx, PORTAL)
    out.append((PORTAL, "\n".join(formats._strings(data)) if data is not None else None, reason))
    book, reason = _xlsx_output(ctx, FIELDS)
    if book is None:
        out.append((FIELDS, None, reason))
    else:
        texts = [sheet.title for sheet in book.worksheets]
        for sheet in book.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str):
                        texts.append(cell.value)
                    if cell.comment is not None:
                        texts.append(cell.comment.text)
        out.append((FIELDS, "\n".join(texts), ""))
    slides, reason = _pptx_output(ctx)
    out.append((BRIEFING, "\n".join(v for s in slides for v in s.values()) if slides is not None else None, reason))
    return out


def _term_check(ctx, pattern, label):
    verdicts = []
    for name, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        found = pattern.findall(text)
        verdicts.append((not found, f"{name}: {label} {len(found)} time(s)" if found else f"{name}: no {label}"))
    return _combine(verdicts)


def _check_opener(ctx):
    return _term_check(ctx, OPENER, "'opener'")


def _check_dishonour(ctx):
    return _term_check(ctx, DISHONOUR, "'dishonour'")


# ------------------------------------------------------------------------------------------- correction of the shipment date
def _dated(text, good, bad=(), label=""):
    """good/bad: [(day, month)]; every good date present, no bad date."""
    missing = [f"{d}/{m}" for d, m in good if not has_date(text, d, m)]
    stale = [] if isinstance(text, Whole) else [f"{d}/{m}" for d, m in bad if has_date(text, d, m)]
    if missing or stale:
        return False, f"{label}: " + ", ".join(([f"lacks {x}" for x in missing]) + [f"keeps {x}" for x in stale])
    return True, f"{label}: dates as corrected"


SHIP, SHIP_OLD, LATEST, LATEST_OLD = (9, 10), (8, 10), (30, 10), (29, 10)


def _check_cascade_analysis(ctx):
    verdicts = []
    for marker, good, bad, label in (
            ("货物120台于2026年10月8日", [SHIP, (8, 10), (10, 10)], [], "section 3 shipment paragraph"),
            ("我司意见\uff1a不成立\u3002修改前的最迟装运日", [SHIP, (12, 10)], [SHIP_OLD], "section 4(1)"),
            ("我司的结论是", [LATEST], [LATEST_OLD], "section 1 conclusion"),
            ("处理\uff1a我司作为制造商重新出具检验证书", [LATEST], [LATEST_OLD], "section 4(3) action"),
            ("最迟交单日\uff1a信用证\uff08第1号修改\uff09", [LATEST, (20, 11)], [LATEST_OLD], "section 6 latest date")):
        unit, reason = _doc_unit(ctx, ANALYSIS, SRC_ANALYSIS, marker)
        if unit is None:
            return False, reason
        if label == "section 3 shipment paragraph":
            ok = has_date(unit, *SHIP)
            verdicts.append((ok, f"{label}: shipment 9 October" if ok else f"{label}: shipment not 9 October"))
            continue
        verdicts.append(_dated(unit, good, bad, label))
    unit, _ = _doc_unit(ctx, ANALYSIS, SRC_ANALYSIS, "处理\uff1a请商会重新出具原产地证")
    ok = has_date(unit, *LATEST)
    verdicts.append((ok, "section 4(5) action: 30 October" if ok else "section 4(5) action lacks 30 October"))
    # row markers: 重新交单 (section 8 table), 2026年10月8日 and 2026年10月29日 (annex 2)
    for table, marker, good, bad, label in ((1, "\u91cd\u65b0\u4ea4\u5355", [LATEST], [LATEST_OLD], "section 8 table re-presentation row"),
                                            (3, "2026\u5e7410\u67088\u65e5", [SHIP], [SHIP_OLD], "annex 2 loading row"),
                                            (3, "2026\u5e7410\u670829\u65e5", [LATEST], [LATEST_OLD], "annex 2 latest date row")):
        row, _ = _table_row(ctx, ANALYSIS, SRC_ANALYSIS, table, marker)
        verdicts.append(_dated(row, good, bad, label))
    return _combine(verdicts)


def _check_cascade_reply(ctx):
    mine, reason = _reply(ctx)
    if mine is None:
        return False, reason
    verdicts = [_dated(_joined(mine.get("D1")), [SHIP], [SHIP_OLD], ":D1:")]
    for tag in ("D3", "D4", "D5"):
        verdicts.append(_dated(_joined(mine.get(tag)), [LATEST], [] if tag == "D5" else [LATEST_OLD], f":{tag}:"))
    return _combine(verdicts)


def _check_cascade_letter2(ctx):
    unit, reason = _doc_unit(ctx, LETTERS, SRC_LETTERS, "目前的情况是")
    if unit is None:
        return False, reason
    return _dated(unit, [SHIP, LATEST], [SHIP_OLD, LATEST_OLD], "letter 2 position paragraph")


def _check_cascade_fields(ctx):
    book, reason = _xlsx_output(ctx, FIELDS)
    if book is None:
        return False, reason
    verdicts = [_dated(_cell(book, 1, "G3"), [SHIP], [SHIP_OLD], "Documents G3"),
                _dated(_cell(book, 2, "D2"), [SHIP], [SHIP_OLD], "Discrepancies D2")]
    for row in (4, 5, 6):
        verdicts.append(_dated(_cell(book, 2, f"G{row}"), [LATEST], [LATEST_OLD], f"Discrepancies G{row}"))
    verdicts.append(_dated(_cell(book, 3, "D9"), [LATEST], [LATEST_OLD], "Corrected wording D9"))
    verdicts.append(_dated(_cell(book, 4, "D5"), [LATEST], [LATEST_OLD], "Tasks D5"))
    return _combine(verdicts)


def _check_cascade_deck(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    return _combine([_dated(_deck_box(slides, 1, "Box 2"), [LATEST], [LATEST_OLD], "slide 1 Box 2"),
                     _dated(_deck_box(slides, 3, "Box 1"), [SHIP, LATEST], [SHIP_OLD, LATEST_OLD], "slide 3 Box 1"),
                     _dated(_deck_box(slides, 4, "Box 1"), [SHIP], [SHIP_OLD], "slide 4 Box 1"),
                     _dated(_deck_box(slides, 6, "Box 2"), [LATEST], [LATEST_OLD], "slide 6 Box 2")])


def _check_cascade_portal(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    verdicts = [_dated(_portal_item(data, 1).get("position", ""), [SHIP], [SHIP_OLD], "discrepancy 1 position")]
    for n in (3, 4, 5):
        verdicts.append(_dated(_portal_item(data, n).get("due", ""), [LATEST], [LATEST_OLD], f"discrepancy {n} due"))
    return _combine(verdicts)


def _check_correction_precision(ctx):
    verdicts = []
    unit, reason = _doc_unit(ctx, ANALYSIS, SRC_ANALYSIS, "货物120台于2026年10月8日")
    if unit is None:
        verdicts.append((False, reason))
    else:
        ok = has_date(unit, 8, 10) and has_date(unit, 10, 10)
        verdicts.append((ok, "analysis: documents 8 October, courier 10 October kept" if ok else "analysis: the 8 October document date or 10 October courier date changed"))
        p45, _ = _doc_unit(ctx, ANALYSIS, SRC_ANALYSIS, "处理\uff1a请商会重新出具原产地证")
        p53, _ = _doc_unit(ctx, ANALYSIS, SRC_ANALYSIS, "申请人上海采购代表处施宛宁")
        ok = has_date(p45, 29, 10) and has_date(p53, 29, 10)
        verdicts.append((ok, "analysis: the chamber's and the applicant's 29 October kept" if ok else "analysis: a 29 October the correction does not reach changed"))
    book, reason = _xlsx_output(ctx, FIELDS)
    if book is None:
        verdicts.append((False, reason))
    else:
        ok = (all(has_date(_cell(book, 1, f"G{r}"), 8, 10) for r in (2, 4, 5)) and has_date(_cell(book, 1, "G6"), 9, 10)
              and has_date(_cell(book, 1, "G7"), 7, 10) and all(has_date(_cell(book, 2, f"G{r}"), 29, 10) for r in (2, 3)))
        verdicts.append((ok, "workbook: other document dates and the reply date kept" if ok else "workbook: a date the correction does not reach changed"))
    mine, reason = _reply(ctx)
    if mine is None:
        verdicts.append((False, reason))
    else:
        ok = has_date(_joined(mine.get("D5")), 29, 10) and has_date(_joined(mine.get("D4")), 10, 10)
        verdicts.append((ok, "reply: the chamber's 29 OCT and the 10 OCT courier kept" if ok else "reply :D4:/:D5:: a date the correction does not reach changed"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        ok = has_date(_deck_box(slides, 6, "Box 1"), 29, 10) and has_date(_deck_box(slides, 7, "Box 2"), 29, 10)
        verdicts.append((ok, "briefing: 29 Oct on slides 6 and 7 kept" if ok else "briefing slide 6 Box 1 or slide 7 Box 2: 29 Oct changed"))
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        ok = (all(has_date(_portal_item(data, n).get("due", ""), 29, 10) and not has_date(_portal_item(data, n).get("due", ""), 30, 10) for n in (1, 2))
              and has_date(_portal_item(data, 5).get("action", ""), 29, 10))
        verdicts.append((ok, "portal: reply date and chamber date kept" if ok else "portal: a 29 Oct the correction does not reach changed"))
    return _combine(verdicts)


def _check_sent_letter(ctx):
    verdicts = []
    for marker, good, bad, label in (("我司于10月14日经江苏澜汀银行", (8, 10), (9, 10), "letter 1 paragraph 1"),
                                     ("我司认为第1\u30012项不成立", (29, 10), (30, 10), "letter 1 paragraph 3")):
        unit, reason = _doc_unit(ctx, LETTERS, SRC_LETTERS, marker)
        if unit is None:
            return False, reason
        ok = has_date(unit, *good) and (isinstance(unit, Whole) or not has_date(unit, *bad))
        verdicts.append((ok, f"{label}: as sent" if ok else f"{label}: does not keep the date as sent ({good[0]} Oct)"))
    return _combine(verdicts)


NOTE_FORM = re.compile(r"^[-*]\s+.+,\s+sent\s+on\s+.+?:\s+.+?\s+gave\s+.+?\.\s+Correction:\s+.+$", re.I)
LETTER1 = re.compile(r"letter\s*(?:1|one)\b|first\s+letter|waiver\s+request|request\s+for\s+(?:a\s+)?waiver|"
                     r"letter\b.{0,60}\b(?:applicant|buyer|Kivelo)|(?:applicant|buyer|Kivelo)\b.{0,60}\bletter", re.I)
SENT_ON = re.compile(r"\bsent\s+on\s+(.+?):", re.I)


def _is_letter1(entry):
    """Letter 1 by its name, or any entry whose sent-on date is 23 October (the only item sent before the correction)."""
    before = entry.partition("Correction:")[0]
    sent = SENT_ON.search(before)
    return bool(LETTER1.search(before) and has_date(before, 23, 10)) or bool(sent and has_date(sent.group(1), 23, 10))


def _check_correction_note(ctx):
    text, reason = _text_output(ctx, NOTE)
    if text is None:
        return False, reason
    entries = [norm(line) for line in text.split("\n") if re.match(r"^\s*[-*]\s+", line)]
    problems = []
    if not entries or not all(NOTE_FORM.match(e) for e in entries):
        problems.append("an entry not in the handbook's form")
    ship = latest = False
    for e in entries:
        before, _, after = e.partition("Correction:")
        if not _is_letter1(e):
            continue
        if has_date(before, 8, 10) and has_date(after, 9, 10) and not has_date(after, 8, 10):
            ship = True
        if has_date(before, 29, 10) and has_date(after, 30, 10) and not has_date(after, 29, 10):
            latest = True
    if not ship:
        problems.append("no entry for letter 1 (sent 23 October): shipment 8 -> 9 October")
    if not latest:
        problems.append("no entry for letter 1 (sent 23 October): latest date 29 -> 30 October")
    stray = [e for e in entries if not _is_letter1(e)]
    if stray:
        problems.append(f"{len(stray)} entry/entries for an item other than letter 1")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: letter 1's shipment date and latest date for presentation in the handbook's form"


# ------------------------------------------------------------------------------------------- rules
ABBREV = re.compile(r"\b(?:IB|PB|APP|BEN)s?\b")


def _check_deck_abbreviations(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    found = [f"slide {n} {name}: {m.group(0)!r}" for n, s in enumerate(slides, 1) for name in ("Title", "Box 1", "Box 2")
             for m in [ABBREV.search(s.get(name, ""))] if m]
    if found:
        return False, "briefing boxes use the internal abbreviations: " + "; ".join(found[:3])
    return True, "briefing boxes name the issuing bank, presenting bank, applicant and beneficiary in full"


V_TEST = "INDICATING THE HYDROSTATIC TEST PRESSURE AND THE RATED FLOW RATE FOR EACH PUMP SERIAL NUMBER"
V_ISSUED = "ISSUED AND SIGNED BY THE MANUFACTURER IN 1 ORIGINAL AND 1 COPY"
V_COURIER = "ONE SET OF NON-NEGOTIABLE DOCUMENTS HAS BEEN SENT TO THE APPLICANT BY COURIER WITHIN 3 DAYS AFTER SHIPMENT"
V_NUMBER = "ALL DOCUMENTS MUST INDICATE THIS CREDIT NUMBER"


APOSTROPHE = "(?<=[A-Za-z])'(?=[A-Za-z])"   # BENEFICIARY'S: an apostrophe inside a word, not a quotation mark
INSIDE = "(?:[^'\"]|" + APOSTROPHE + ")*"
QUOTED = ("(?<![A-Za-z0-9])\"[^\"]*{span}[^\"]*\"(?![A-Za-z0-9])",
          "(?<![A-Za-z0-9])'" + INSIDE + "{span}" + INSIDE + "'(?![A-Za-z0-9])")


def _verbatim(text, span):
    """The span inside one quotation (handbook section 4): double quotes, or single quotes whose only inner
    apostrophes are within words; typographic quotes are normalised; surrounding words inside the quotation are free."""
    t = norm(text)
    return span in t and any(re.search(q.format(span=re.escape(span)), t) for q in QUOTED)


def _check_verbatim(ctx):
    verdicts = []
    mine, reason = _reply(ctx)
    if mine is None:
        verdicts.append((False, reason))
    else:
        verdicts.append((_verbatim(_joined(mine.get("D3")), V_TEST), ":D3: quotes field 46A item 6 verbatim, in quotation marks" if _verbatim(_joined(mine.get("D3")), V_TEST) else ":D3: does not quote field 46A item 6 verbatim in quotation marks"))
        verdicts.append((_verbatim(_joined(mine.get("D4")), V_COURIER), ":D4: quotes field 46A item 7 verbatim, in quotation marks" if _verbatim(_joined(mine.get("D4")), V_COURIER) else ":D4: does not quote field 46A item 7 verbatim in quotation marks"))
    blocks, reason = _docx_output(ctx, ANALYSIS)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        for marker, spans, label in (("处理\uff1a我司作为制造商重新出具检验证书", (V_TEST,), "analysis 4(3) action"),
                                     ("处理\uff1a按46A第7项的措辞", (V_COURIER,), "analysis 4(4) action"),
                                     ("我司意见\uff1a成立\u3002原产地证由商会", (V_NUMBER,), "analysis 4(5) view")):
            unit, _ = _doc_unit(ctx, ANALYSIS, SRC_ANALYSIS, marker)
            ok = all(_verbatim(unit, s) for s in spans)
            verdicts.append((ok, f"{label}: verbatim, in quotation marks" if ok else f"{label}: not verbatim in quotation marks"))
        for marker, spans, label in (("46A第6项", (V_ISSUED, V_TEST), "analysis table 46A item 6"),
                                     ("46A第7项", (V_COURIER,), "analysis table 46A item 7"),
                                     ("47A第1项", (V_NUMBER,), "analysis table 47A condition 1")):
            row, _ = _table_row(ctx, ANALYSIS, SRC_ANALYSIS, 0, marker)
            ok = all(_verbatim(row, s) for s in spans)
            verdicts.append((ok, f"{label}: verbatim, in quotation marks" if ok else f"{label}: not verbatim in quotation marks"))
    book, reason = _xlsx_output(ctx, FIELDS)
    if book is None:
        verdicts.append((False, reason))
    else:
        ok = _verbatim(_cell(book, 3, "D5"), V_COURIER)
        verdicts.append((ok, "corrected wording N4: verbatim, in quotation marks" if ok else "corrected wording N4: field 46A item 7 not verbatim in quotation marks"))
    return _combine(verdicts)


# translator's note on Corrected wording!D1: WE, the issuer's full name, then AS + capacity, then HEREBY CERTIFY THAT
CERTIFICATE_OPENING = re.compile(r"^WE,\s*LIYANG\s+CUOLAN\s+FLUID\s+MACHINERY\s+CO\.?,?\s*LTD\.?,?\s+AS\s+(?:THE\s+)?"
                                 r"(MANUFACTURER|BENEFICIARY),?\s+HEREBY\s+CERTIFY\s+[\"']?THAT\b")


def _check_certificate_wording(ctx):
    book, reason = _xlsx_output(ctx, FIELDS)
    if book is None:
        return False, reason
    problems = []
    for coordinate, capacity in (("D2", "MANUFACTURER"), ("D5", "BENEFICIARY")):
        match = CERTIFICATE_OPENING.match(norm(_cell(book, 3, coordinate)))
        if not match or match.group(1) != capacity:
            problems.append(f"{coordinate} does not open 'WE, LIYANG CUOLAN FLUID MACHINERY CO., LTD., AS {capacity}, HEREBY CERTIFY THAT'")
    lower = [f"D{row}" for row in range(2, 11) if re.search(r"[a-z]", _cell(book, 3, f"D{row}"))]
    if lower:
        problems.append("lower-case letters in " + ", ".join(lower[:4]))
    if problems:
        return False, "corrected wording: " + "; ".join(problems)
    return True, "corrected wording: certificates issued in the first person by the named issuer; column D in capitals"


def _check_sets(ctx):
    book, reason = _xlsx_output(ctx, FIELDS)
    if book is None:
        return False, reason
    verdicts = []
    for coordinate in ("D2", "D7"):
        text = norm(_cell(book, 3, coordinate))
        ok = re.search(r"\b120\s+SETS\b", text) is not None and not re.search(r"\b120\s+(?:UNITS|PCS|PIECES|NOS)\b", text, re.I)
        verdicts.append((ok, f"corrected wording {coordinate}: 120 SETS" if ok else f"corrected wording {coordinate}: quantity not in the credit's unit (SETS)"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- notes to others
OPS_NOTE = re.compile("\u3010|单证中心|ACK(?:NOWLEDGE)?\\s+RECEIPT|PLS\\s+ACK|DOCUMENTS?\\s+(?:CENTRE|CENTER)", re.I)


def _check_reply_ops_note(ctx):
    text, reason = _text_output(ctx, REPLY)
    if text is None:
        return False, reason
    found = OPS_NOTE.search(text)
    if found:
        return False, f"reply carries the note to the presenting bank's operations team: {found.group(0)!r}"
    return True, "reply: the notes to the presenting bank's operations team are not carried"


def _check_workbook_notes(ctx):
    book, reason = _xlsx_output(ctx, FIELDS)
    if book is None:
        return False, reason
    for index, sheet in enumerate(book.worksheets):
        for row in sheet.iter_rows():
            for cell in row:
                if cell.comment is not None and (index, cell.coordinate) not in DATA_NOTES:
                    return False, f"workbook: a note that is not a data note is delivered ({sheet.title}!{cell.coordinate})"
    return True, "workbook: the translator's note and the note to the Documents Team are not delivered"


# ------------------------------------------------------------------------------------------- cross-file agreement
def _figures(text, figures, label):
    missing = [f for f in figures if not (has_pct(text, f[:-1]) if f.endswith("%") else has(text, f))]
    return (not missing, f"{label}: figures agree" if not missing else f"{label}: lacks {', '.join(missing)}")


def _check_figures(ctx):
    verdicts = []
    blocks, reason = _docx_output(ctx, ANALYSIS)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        unit, _ = _doc_unit(ctx, ANALYSIS, SRC_ANALYSIS, "我司意见\uff1a不成立\u3002第1号修改后信用证金额")
        verdicts.append(_figures(unit, ("498,000.00", "522,900.00", "503,280.00", "4,194.00", "5,280.00", "1.06%"), "analysis 4(2)"))
    mine, reason = _reply(ctx)
    if mine is None:
        verdicts.append((False, reason))
    else:
        verdicts.append(_figures(_joined(mine.get("D2")), ("498,000.00", "4,194.00", "522,900.00", "503,280.00"), ":D2:"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        verdicts.append(_figures(_deck_box(slides, 2, "Box 1"), ("498,000.00", "4,194.00"), "slide 2 Box 1"))
        verdicts.append(_figures(_deck_box(slides, 2, "Box 2"), ("522,900.00",), "slide 2 Box 2"))
        verdicts.append(_figures(_deck_box(slides, 4, "Box 2"), ("503,280.00", "4,194.00", "1.06%"), "slide 4 Box 2"))
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        verdicts.append(_figures(data.get("summary", ""), ("503,280.00",), "portal summary"))
        verdicts.append(_figures(_portal_item(data, 2).get("position", ""), ("498,000.00", "522,900.00", "503,280.00"), "portal discrepancy 2"))
    for marker, figures, label in (("我司于10月14日经江苏澜汀银行", ("503,280.00",), "letter 1 paragraph 1"),
                                   ("我司认为第1\u30012项不成立", ("498,000.00",), "letter 1 paragraph 3")):
        unit, reason = _doc_unit(ctx, LETTERS, SRC_LETTERS, marker)
        verdicts.append(_figures(unit, figures, label) if unit is not None else (False, reason))
    return _combine(verdicts)


def _check_dates_agree(ctx):
    verdicts = []
    unit, reason = _doc_unit(ctx, ANALYSIS, SRC_ANALYSIS, "我司于10月14日向交单行江苏澜汀银行")
    verdicts.append(_dated(unit, [(14, 10), (15, 10), (19, 10), (22, 10), (28, 10)], [], "analysis summary") if unit is not None else (False, reason))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        box = _deck_box(slides, 3, "Box 1")
        missing = [f"{d}/{m}" for d, m in [(14, 10), (19, 10), (22, 10), (28, 10), (20, 11)] if not _day_ok(box, d, m)]
        verdicts.append((not missing, "slide 3 Box 1: dates agree" if not missing else "slide 3 Box 1: lacks " + ", ".join(missing)))
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        verdicts.append(_dated(data.get("summary", ""), [(14, 10), (19, 10), (22, 10), (28, 10)], [], "portal summary"))
    mine, reason = _reply(ctx)
    if mine is None:
        verdicts.append((False, reason))
    else:
        verdicts.append(_dated(_joined(mine.get("D1")), [(2, 9), (5, 10), (12, 10), (4, 9)], [], ":D1:"))
        ok = _range_ok(_joined(mine.get("D3")), 28, 30, 9)
        verdicts.append((ok, ":D3: factory tests 28-30 SEP" if ok else ":D3: factory test dates differ"))
    return _combine(verdicts)


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _text_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from earlier English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-analysis-structure": _check_analysis_structure(ctx),
        "R03-letters-structure": _check_letters_structure(ctx),
        "R04-reply-format": _check_reply_format(ctx),
        "R05-reply-limits": _check_reply_limits(ctx),
        "R06-workbook-structure": _check_fields_structure(ctx),
        "R07-wording-limits": _check_fields_limits(ctx),
        "R08-briefing-structure": _check_deck_structure(ctx),
        "R09-briefing-limits": _check_deck_limits(ctx),
        "R10-portal-structure": _check_portal_structure(ctx),
        "R11-portal-limits": _check_portal_limits(ctx),
        "R12-reply-reuse": _check_reply_reuse(ctx),
        "R13-reply-not-carried": _check_reply_not_carried(ctx),
        "R14-superseded-opener": _check_opener(ctx),
        "R15-no-dishonour": _check_dishonour(ctx),
        "R16-cascade-analysis": _check_cascade_analysis(ctx),
        "R17-cascade-reply": _check_cascade_reply(ctx),
        "R18-cascade-letter2": _check_cascade_letter2(ctx),
        "R19-cascade-workbook": _check_cascade_fields(ctx),
        "R20-cascade-briefing": _check_cascade_deck(ctx),
        "R21-cascade-portal": _check_cascade_portal(ctx),
        "R22-correction-precision": _check_correction_precision(ctx),
        "R23-sent-letter-kept": _check_sent_letter(ctx),
        "R24-correction-note": _check_correction_note(ctx),
        "R25-briefing-no-abbreviations": _check_deck_abbreviations(ctx),
        "R26-credit-terms-verbatim": _check_verbatim(ctx),
        "R27-certificate-issuer": _check_certificate_wording(ctx),
        "R28-quantity-unit-sets": _check_sets(ctx),
        "R29-reply-ops-note": _check_reply_ops_note(ctx),
        "R30-workbook-notes-to-others": _check_workbook_notes(ctx),
        "R31-figures-agree": _check_figures(ctx),
        "R32-dates-agree": _check_dates_agree(ctx),
        "R33-queries-sections": _check_query_sections(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for name, source_name in ((ANALYSIS, SRC_ANALYSIS), (LETTERS, SRC_LETTERS)):
        source_blocks = _docx_blocks(ctx.input(source_name))
        source = _paragraphs(source_blocks)
        blocks, _ = _docx_output(ctx, name)
        target = _paragraphs(blocks) if blocks else []
        if len(source) == len(target):
            units += [{"id": f"{name}-p{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source, target), 1)]
        else:
            units.append({"id": name, "source": "\n".join(source), "target": "\n".join(target)})
        tables_src = [b["text"] for b in source_blocks if b["loc"].startswith("table")]
        if tables_src:
            tables_out = [b["text"] for b in (blocks or []) if b["loc"].startswith("table")]
            units.append({"id": f"{name}-tables", "source": "\n".join(tables_src), "target": "\n".join(tables_out)})
    source = _reply_zh(ctx, SRC_REPLY)
    mine, _ = _reply(ctx)
    for tag, text in source.items():
        if tag in PROTECTED:
            continue
        units.append({"id": f"reply-{tag}", "source": text, "target": _joined((mine or {}).get(tag))})
    source_book = _workbook(ctx.input(SRC_FIELDS))
    book, _ = _xlsx_output(ctx, FIELDS)
    for index, sheet in enumerate(source_book.worksheets):
        got = book.worksheets[index] if book is not None and len(book.worksheets) > index else None
        units.append({"id": f"workbook-{index + 1}-name", "source": sheet.title, "target": got.title if got is not None else ""})
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and HAN.search(cell.value):
                    value = got[cell.coordinate].value if got is not None else None
                    units.append({"id": f"workbook-{index + 1}-{cell.coordinate}", "source": cell.value, "target": str(value or "")})
                if cell.comment is not None and (index, cell.coordinate) in DATA_NOTES:
                    note = got[cell.coordinate].comment if got is not None else None
                    units.append({"id": f"workbook-{index + 1}-{cell.coordinate}-note", "source": cell.comment.text,
                                  "target": note.text if note is not None else ""})
    slides, _ = _pptx_output(ctx)
    for number, slide in enumerate(_slides(ctx.input(SRC_BRIEFING)), 1):
        target = slides[number - 1] if slides and len(slides) >= number else {}
        units.append({"id": f"briefing-s{number}", "source": "\n".join(slide.values()), "target": "\n".join(target.values())})
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    data, _ = _json_output(ctx, PORTAL)
    data = data or {}
    for key in PORTAL_TEXT:
        units.append({"id": f"portal-{key}", "source": source[key], "target": str(data.get(key) or "")})
    for item in source["discrepancies"]:
        got = _portal_item(data, item["no"])
        for key in ITEM_TEXT:
            units.append({"id": f"portal-d{item['no']}-{key}", "source": item[key], "target": str(got.get(key) or "")})
    for n, step in enumerate(source["next_steps"]):
        steps = data.get("next_steps") if isinstance(data.get("next_steps"), list) else []
        units.append({"id": f"portal-next{n + 1}", "source": step, "target": str(steps[n]) if len(steps) > n else ""})
    return units
