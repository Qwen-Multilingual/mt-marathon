"""Deterministic checks and MQM unit alignment for seafood-fsvp-en-zh.

Two counting rules are implemented once here: chars() for the portal texts and the audit tracker
(portal/portal-field-spec.en.md 1.2) and width() for the receiving card, the receiving log and the briefing deck
(comms/print-spec.en.md 1). build.py enforces the same limits on the golden package and the alternatives.
Non-ASCII characters in string literals are written as escapes (the readable source is kept by the author).
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

LETTER = "corrective-action-letter.zh-CN.docx"
PLAN = "verification-plan.zh-CN.docx"
TRACKER = "audit-tracker.zh-CN.xlsx"
LOG = "receiving-log.zh-CN.xlsx"
PORTAL = "portal-fields.zh-CN.json"
DECK = "supplier-briefing.zh-CN.pptx"
CARD = "receiving-card.zh-CN.pptx"
FAQ = "supplier-faq.zh-CN.md"
NOTICE = "correction-notice.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (LETTER, PLAN, TRACKER, LOG, PORTAL, DECK, CARD, FAQ, NOTICE, QUERIES)
CHINESE = (LETTER, PLAN, TRACKER, LOG, PORTAL, DECK, CARD, FAQ)
SRC_LETTER = "fsvp/corrective-action-letter.en.docx"
SRC_PLAN = "fsvp/verification-plan-2026.en.docx"
OLD_PLAN_EN = "fsvp/verification-plan-2025.en.docx"
OLD_PLAN_ZH = "fsvp/verification-plan-2025.zh-CN.docx"
SRC_TRACKER = "audit/audit-tracker.en.xlsx"
SRC_LOG = "audit/receiving-log-template.en.xlsx"
SRC_PORTAL = "portal/portal-fields.en.json"
SRC_DECK = "comms/supplier-briefing.en.pptx"
SRC_CARD = "comms/receiving-card.en.pptx"
SRC_FAQ = "comms/supplier-faq.en.md"

# ------------------------------------------------------------------------------------------- packet limits
# portal-field-spec 2.5 (characters); audit tracker: the cell comment on the Required action header (46)
PORTAL_LIMITS = {
    "N-01.title": 23, "N-01.body": 90, "N-02.title": 11, "N-02.body": 65, "N-03.title": 9, "N-03.body": 74,
    "N-04.title": 12, "N-04.body": 64, "N-05.title": 18, "N-05.body": 57, "N-06.title": 21, "N-06.body": 67,
    "N-07.title": 23, "N-07.body": 67, "N-08.title": 7, "N-08.body": 70,
    "T-01.title": 9, "T-01.summary": 57, "T-01.due": 11, "T-02.title": 14, "T-02.summary": 49, "T-02.due": 12,
    "T-03.title": 5, "T-03.summary": 43, "T-03.due": 12, "T-04.title": 6, "T-04.summary": 53, "T-04.due": 12,
    "T-05.title": 7, "T-05.summary": 52, "T-05.due": 12, "T-06.title": 8, "T-06.summary": 53, "T-06.due": 12,
    "T-07.title": 7, "T-07.summary": 42, "T-07.due": 11, "T-08.title": 7, "T-08.summary": 45, "T-08.due": 7,
    "T-09.title": 6, "T-09.summary": 46, "T-09.due": 12, "T-10.title": 5, "T-10.summary": 40, "T-10.due": 12,
}
TRACKER_SPEC_LIMIT = 70
TRACKER_LIMIT = 46
# print-spec 2.3, 3.2, 4.2 (width units)
CARD_LIMITS = {"Title": 17, "Who": 31, "Chilled": 36, "Frozen": 38, "Measure": 36, "Record": 31, "Over": 43,
               "Thermometer": 39}
CARD_BOXES = tuple(CARD_LIMITS)
LOG_LIMITS = {"A1": 19, "A2": 31, "A3": 37, "A4": 43, "A5": 39, "A6": 36, "A8": 3, "B8": 5, "C8": 3, "D8": 5,
              "E8": 5, "F8": 7, "G8": 5, "H8": 10, "I8": 9, "J8": 7, "K8": 5, "L8": 4, "M8": 4, "A22": 46,
              "A23": 40, "A24": 31, "A25": 28}
LOG_BACK_LIMITS = {"A1": 8, "A2": 34, "A3": 35, "A4": 29, "A5": 39, "A6": 30, "A7": 30, "A8": 31, "A9": 31}
DECK_LIMITS = [
    {"Title": 15, "Body": 32},
    {"Title": 15, "Body": 92, "Callout": 18},
    {"Title": 15, "Body": 97},
    {"Title": 15, "Body": 77, "Callout": 21},
    {"Title": 15, "Body": 81},
    {"Title": 15, "Body": 86, "Callout": 8},
    {"Title": 15, "Body": 73},
    {"Title": 15, "Body": 91, "Callout": 12},
    {"Title": 15, "Body": 64},
    {"Title": 15, "Body": 71, "Callout": 12},
    {"Title": 15, "Body": 89},
    {"Title": 15, "Body": 74},
]
PORTAL_FIELDS = ("title", "body", "summary", "due")
PORTAL_COPIED = ("id", "status", "sent_at", "send_at", "findings")
PLACEHOLDER = re.compile(r"\{[^{}]*\}")


def chars(text):
    """Portal rule (portal-field-spec 1.2): every character counts one."""
    return float(len(text))


def width(text):
    """Print rule (print-spec 1): printable ASCII and every space (Unicode Zs) count 1/2, line breaks nothing, the rest 1."""
    import unicodedata

    total = 0.0
    for ch in text:
        if ch in "\n\r\v":
            continue
        total += 0.5 if ("\x21" <= ch <= "\x7e" or unicodedata.category(ch) == "Zs") else 1.0
    return total


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0d", "0123456789:.%-")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")


def _norm(text):
    return (text or "").translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
class Unreadable(Exception):
    pass


def _docx(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return formats.docx_blocks(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as DOCX: {type(exc).__name__}") from None


def _slides(ctx, name, source=False):
    """[{"boxes": {name: text}, "names": [...], "notes": str}] per slide."""
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        from pptx import Presentation

        slides = []
        for slide in Presentation(str(path)).slides:
            boxes, names = {}, []
            for shape in slide.shapes:
                names.append(shape.name)
                if shape.has_text_frame:
                    boxes[shape.name] = "\n".join(paragraph.text for paragraph in shape.text_frame.paragraphs)
            notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            slides.append({"boxes": boxes, "names": names, "notes": notes})
        return slides
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as PPTX: {type(exc).__name__}") from None


def _cells(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None


def _json(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _md(ctx, name):
    path = ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for item in value.values():
            yield from _strings(item)


def _portal(ctx):
    """{"N-01.title": text, ...} for every translated field of the delivered portal file."""
    data = _json(ctx, PORTAL)
    if not isinstance(data, dict):
        raise Unreadable(PORTAL + " is not a JSON object")
    fields = {}
    for group in ("notices", "tasks"):
        items = data.get(group)
        if not isinstance(items, list):
            raise Unreadable(f"{PORTAL} has no {group} list")
        for item in items:
            if isinstance(item, dict):
                for field in PORTAL_FIELDS:
                    if isinstance(item.get(field), str):
                        fields[f"{item.get('id')}.{field}"] = item[field]
    return fields


def _tracker_sheet(ctx, source=False):
    cells = _cells(ctx, SRC_TRACKER if source else TRACKER, source)
    sheet = cells.get("Tracker")
    if sheet is None:
        raise Unreadable("no sheet named Tracker")
    return sheet


def _log_sheet(ctx, source=False):
    cells = _cells(ctx, SRC_LOG if source else LOG, source)
    sheet = cells.get("RL-02")
    if sheet is None:
        raise Unreadable("no sheet named RL-02")
    return sheet


def _value(sheet, coord):
    value = (sheet.get(coord) or {}).get("value")
    return "" if value is None else str(value)


def _card(ctx, source=False):
    slides = _slides(ctx, SRC_CARD if source else CARD, source)
    if not slides:
        raise Unreadable("the card has no slide")
    return slides[0]["boxes"]


def _text(ctx, name):
    """The whole delivered text of one deliverable."""
    if name in (LETTER, PLAN):
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name in (DECK, CARD):
        return "\n".join("\n".join(slide["boxes"].values()) + "\n" + slide["notes"] for slide in _slides(ctx, name))
    if name == PORTAL:
        return "\n".join(_portal(ctx).values())
    if name in (TRACKER, LOG):
        return "\n".join(str(cell["value"]) for cells in _cells(ctx, name).values() for cell in cells.values()
                         if cell["value"] is not None)
    return _md(ctx, name)


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<![\\d.,\\-])"
NA = "(?![\\d]|[.,]\\d)"
CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CNB = "(?<![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07])"
CNA = "(?![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])"


def cn(n):
    """A Chinese numeral for 1-99 as a regex alternation (两 for 2), guarded against longer numerals."""
    if n < 10:
        alts = [CN_DIGITS[n]] + (["\u4e24"] if n == 2 else [])
    elif n < 20:
        alts = ["\u5341" + (CN_DIGITS[n - 10] if n > 10 else ""), "\u4e00\u5341" + (CN_DIGITS[n - 10] if n > 10 else "")]
    else:
        tens, units_ = divmod(n, 10)
        alts = [CN_DIGITS[tens] + "\u5341" + (CN_DIGITS[units_] if units_ else "")]
    return CNB + "(?:" + "|".join(alts) + ")" + CNA


def num(n):
    """An integer as Arabic (either width) or Chinese numerals."""
    return "(?:" + NB + str(n) + NA + "|" + cn(n) + ")"


def pat(*parts):
    return re.compile("".join(parts))


def units_of(n, counter="\u4efd"):
    return pat(num(n), "\\s*", counter)


DEG = "\\s*(?:\u00b0\\s*C|\u2103|\u6444\u6c0f\u5ea6|\u5ea6)"
MINUS = "[\u2212\\-\u2013\ufe63\uff0d]"


def celsius(value):
    if value < 0:
        return pat(MINUS, "\\s*", str(-value), "(?![\\d.])", DEG)
    return pat("(?<![\\d.\u2212\\-\u2013\ufe63\uff0d])", re.escape(str(value)), "(?![\\d])", DEG)


HOURS = "\\s*(?:\u4e2a)?\u5c0f\u65f6"
DAYS = "\\s*(?:\u5929|\u65e5(?!\u8d77|\u524d))"
WORKDAYS = "\\s*(?:\u4e2a)?\u5de5\u4f5c\u65e5"


def hours(n):
    return pat(num(n), HOURS)


def days(n):
    return pat("(?<!\u6708)", num(n), DAYS)


def workdays(n):
    return pat(num(n), WORKDAYS)


def ppm(n):
    return pat(NB, str(n), "\\s*(?:ppm|mg/kg|\u6beb\u514b/\u5343\u514b)")


def literal(text):
    return re.compile(re.escape(text))


def _search(text, required):
    norm = _norm(text)
    return [label for label, pattern in required if not pattern.search(norm)]


def _missing(text, required, label):
    missing = _search(text, required)
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:6])
    return True, f"{label}: all {len(required)} present"


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in DELIVERABLES:
        try:
            text = _text(ctx, name)
            ok = bool(text.strip())
            verdicts.append((ok, f"{name} opens" if ok else f"{name} is empty"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02 document structure
def _outline(blocks):
    levels, lists, tables = {}, {"bullet": 0, "number": 0}, {}
    for block in blocks:
        style = block.get("style") or ""
        heading = re.fullmatch(r"(?:Heading|\u6807\u9898)\s*(\d)", style)
        if heading:
            levels[heading.group(1)] = levels.get(heading.group(1), 0) + 1
        elif "List Bullet" in style:
            lists["bullet"] += 1
        elif "List Number" in style or "List" in style:
            lists["number"] += 1
        elif block["loc"].startswith("table"):
            number, row, col = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"]).groups()
            rows, cols = tables.get(number, (0, 0))
            tables[number] = (max(rows, int(row)), max(cols, int(col)))
    return {"headings": levels, "list items": lists, "tables": sorted(tables.values())}


def _check_doc_structure(ctx):
    verdicts = []
    for name, source in ((LETTER, SRC_LETTER), (PLAN, SRC_PLAN)):
        try:
            got, want = _outline(_docx(ctx, name)), _outline(_docx(ctx, source, source=True))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        problems = [f"{key} {got[key]}; the English has {want[key]}" for key in want if got[key] != want[key]]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "headings, lists and tables as in the English")))
    try:
        got = [line for line in _md(ctx, FAQ).split("\n") if re.match("#{1,6}\\s", line)]
        want = [line for line in ctx.input(SRC_FAQ).read_text(encoding="utf-8").split("\n") if re.match("#{1,6}\\s", line)]
        same = [len(line) - len(line.lstrip("#")) for line in got] == [len(line) - len(line.lstrip("#")) for line in want]
        verdicts.append((same, f"{FAQ}: {len(got)} headings; the English has {len(want)}" if not same else f"{FAQ}: headings as in the English"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R05 tracker
GRADES = {"Critical": "\u4e25\u91cd", "Major": "\u4e3b\u8981", "Minor": "\u4e00\u822c"}
TRACKER_ROWS = range(5, 15)


@_guard
def _check_tracker_structure(ctx):
    got, want = _tracker_sheet(ctx), _tracker_sheet(ctx, source=True)
    problems = []
    wanted = {coord for coord, cell in want.items() if cell["value"] is not None}
    have = {coord for coord, cell in got.items() if cell["value"] is not None and str(cell["value"]).strip()}
    if wanted != have:
        problems.append(f"cells moved (missing {sorted(wanted - have)[:4]}, extra {sorted(have - wanted)[:4]})")
    for row in TRACKER_ROWS:
        for column in ("A", "E", "F"):
            coord = f"{column}{row}"
            if _compact(_value(got, coord)) != _compact(_value(want, coord)):
                problems.append(f"{coord} {_value(got, coord)!r}; the English has {_value(want, coord)!r}")
        grade = GRADES.get(_value(want, f"B{row}"))
        if _compact(_value(got, f"B{row}")) != grade:
            problems.append(f"B{row} {_value(got, f'B{row}')!r}, not {grade}")
    problems += _logger_problems(ctx)
    if problems:
        return False, "tracker: " + "; ".join(problems[:4])
    return True, "tracker: cell positions, IDs, owners, due dates and grades as the specification sets out; Logger sheet kept"


LOGGER = "Logger"
HAN = re.compile("[\u4e00-\u9fff]")


def _same_value(a, b):
    try:
        return abs(float(a) - float(b)) < 1e-9
    except (TypeError, ValueError):
        return _compact(str(a if a is not None else "")) == _compact(str(b if b is not None else ""))


def _logger_problems(ctx):
    """Portal field specification 3.1 and handbook 4: the Logger sheet kept, title and header in Chinese, times and readings copied."""
    want = _cells(ctx, SRC_TRACKER, True).get(LOGGER)
    if want is None:
        return []
    got = _cells(ctx, TRACKER).get(LOGGER)
    if got is None:
        return ["no sheet named Logger"]
    problems = []
    for coord, cell in want.items():
        row = int(re.sub("[A-Z]", "", coord))
        value = _value(got, coord)
        if row <= 3:
            if cell["value"] is not None and not HAN.search(str(value or "")):
                problems.append(f"Logger {coord} not in Chinese: {value!r}")
        elif cell["value"] is not None and not _same_value(value, cell["value"]):
            problems.append(f"Logger {coord} {value!r}; the English has {cell['value']!r}")
    return problems


@_guard
def _check_tracker_limit(ctx):
    sheet = _tracker_sheet(ctx)
    over = [f"D{row} {chars(_value(sheet, f'D{row}')):g} characters" for row in TRACKER_ROWS
            if chars(_value(sheet, f"D{row}")) > TRACKER_LIMIT]
    if over:
        return False, "Required action over 46 characters: " + "; ".join(over[:4])
    return True, "every Required action within 46 characters"


RAW_LOT = re.compile("\u539f\u6599\u6279")
PRODUCTION_LOT = re.compile("\u751f\u4ea7\u6279")
TRACKER_LOTS = {"D5": "raw", "D6": "raw", "D7": "production"}  # A-01, A-02 (receiving; thawing whole fish); A-03 (pre-shipment)


@_guard
def _check_tracker_lot_kind(ctx):
    sheet = _tracker_sheet(ctx)
    problems = []
    for coord, kind in TRACKER_LOTS.items():
        action = _value(sheet, coord)
        right, wrong = (RAW_LOT, PRODUCTION_LOT) if kind == "raw" else (PRODUCTION_LOT, RAW_LOT)
        term = "\u539f\u6599\u6279\u6b21" if kind == "raw" else "\u751f\u4ea7\u6279\u6b21"
        if not right.search(action) or wrong.search(action):
            problems.append(f"{coord} does not say {term}: {action[:30]!r}")
    if problems:
        return False, "; ".join(problems)
    return True, "A-01 and A-02 name the raw-material lot, A-03 the production lot"


# ------------------------------------------------------------------------------------------- R06 log
LOG_BLANK = range(9, 21)


LOG_SHEETS = (("RL-02", LOG_LIMITS), ("Instructions", LOG_BACK_LIMITS))


@_guard
def _check_log(ctx):
    got_all, want_all = _cells(ctx, LOG), _cells(ctx, SRC_LOG, source=True)
    if list(got_all) != list(want_all):
        return False, f"receiving log: sheets {list(got_all)}; the English has {list(want_all)}"
    problems = []
    for sheet, limits in LOG_SHEETS:
        got, want = got_all[sheet], want_all[sheet]
        wanted = {coord for coord, cell in want.items() if cell["value"] is not None}
        have = {coord for coord, cell in got.items() if cell["value"] is not None and str(cell["value"]).strip()}
        if wanted != have:
            problems.append(f"{sheet}: cells moved (missing {sorted(wanted - have)[:4]}, extra {sorted(have - wanted)[:4]})")
        for coord, limit in limits.items():
            size = width(_value(got, coord))
            if size > limit:
                problems.append(f"{sheet}!{coord} {size:g} units (limit {limit})")
    if problems:
        return False, "receiving log: " + "; ".join(problems[:4])
    return True, "receiving log: every text cell of both sheets in place and within its limit"


def log_problems(cells):
    return [f"log {sheet}!{coord} {width(_value(cells.get(sheet, {}), coord)):g} > {limit}" for sheet, limits in LOG_SHEETS
            for coord, limit in limits.items() if width(_value(cells.get(sheet, {}), coord)) > limit]


# ------------------------------------------------------------------------------------------- R07-R09 portal
@_guard
def _check_portal_structure(ctx):
    data, source = _json(ctx, PORTAL), _json(ctx, SRC_PORTAL, source=True)
    if not isinstance(data, dict):
        return False, "not a JSON object"
    want_keys = [key for key in source if not key.startswith("_")]
    if list(data) != want_keys:
        return False, f"top-level keys {list(data)}; expected {want_keys} (notes not delivered)"
    if data["portal"] != source["portal"] or data["supplier_id"] != source["supplier_id"] or data["locale"] != "zh-CN":
        return False, "portal, supplier_id or locale changed"
    for group in ("notices", "tasks"):
        got, want = data.get(group), source[group]
        if not isinstance(got, list) or len(got) != len(want):
            return False, f"{group}: {len(got) if isinstance(got, list) else 0} items; the English has {len(want)}"
        for item, english in zip(got, want):
            if not isinstance(item, dict) or list(item) != list(english):
                return False, f"{english['id']}: keys differ from the English"
            for key in PORTAL_COPIED:
                if key in english and item[key] != english[key]:
                    return False, f"{english['id']}: {key} {item[key]!r}; the English has {english[key]!r}"
            for field in PORTAL_FIELDS:
                if field in english:
                    if not isinstance(item[field], str) or not item[field].strip():
                        return False, f"{english['id']}.{field} is empty"
                    if sorted(PLACEHOLDER.findall(item[field])) != sorted(PLACEHOLDER.findall(english[field])):
                        return False, f"{english['id']}.{field}: placeholders {PLACEHOLDER.findall(item[field])}"
    return True, "keys, items, ids, statuses, times and placeholders as in the English; notes not delivered"


def portal_problems(fields):
    return [f"{key} {chars(text):g} characters (limit {PORTAL_LIMITS[key]})" for key, text in fields.items()
            if key in PORTAL_LIMITS and chars(text) > PORTAL_LIMITS[key]]


@_guard
def _check_portal_limits(ctx):
    problems = portal_problems(_portal(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every portal field within its limit")


DUE = {"T-01.due": (2026, 11, 2), "T-02.due": (2026, 11, 16), "T-03.due": (2026, 11, 16), "T-04.due": (2026, 11, 16),
       "T-05.due": (2026, 11, 16), "T-06.due": (2026, 11, 16), "T-07.due": (2026, 11, 30), "T-09.due": (2026, 11, 16),
       "T-10.due": (2026, 11, 16)}
DATE_CN = re.compile(r"^(\d{4})\s*\u5e74\s*(\d{1,2})\s*\u6708\s*(\d{1,2})\s*\u65e5$")
DATE_ISO = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")


WEEKDAY = re.compile("[\uff08(](?:\u5468|\u661f\u671f|\u793c\u62dc)[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u65e5\u5929][)\uff09]$")


def _date(text):
    text = WEEKDAY.sub("", _compact(text).rstrip("\u3002"))
    match = DATE_CN.match(text) or DATE_ISO.match(text)
    return tuple(int(part) for part in match.groups()) if match else None


@_guard
def _check_portal_due(ctx):
    fields = _portal(ctx)
    problems = [f"{key} {fields.get(key)!r} (expected {want[0]}-{want[1]:02d}-{want[2]:02d})" for key, want in DUE.items()
                if _date(fields.get(key, "")) != want]
    if problems:
        return False, "due dates: " + "; ".join(problems[:4])
    return True, "due dates as Schedule Q 1.4 sets out: T-01 2026-11-02, T-02 to T-06 2026-11-16, T-07 2026-11-30"


# ------------------------------------------------------------------------------------------- R10-R12 deck, card
def body_lines(text):
    return [line for line in re.split("[\\n\\v]", text) if line.strip()]


def deck_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        limits = DECK_LIMITS[number - 1] if number <= len(DECK_LIMITS) else {}
        for box, text in slide["boxes"].items():
            if box in limits and width(text) > limits[box]:
                problems.append(f"deck slide {number} {box} {width(text):g} units (limit {limits[box]})")
    return problems


@_guard
def _check_deck(ctx):
    got, want = _slides(ctx, DECK), _slides(ctx, SRC_DECK, source=True)
    if len(got) != len(want):
        return False, f"{len(got)} slides; the English deck has {len(want)}"
    problems = []
    for number, (slide, source) in enumerate(zip(got, want), 1):
        if sorted(slide["boxes"]) != sorted(source["boxes"]):
            problems.append(f"slide {number} boxes {sorted(slide['boxes'])}; the English has {sorted(source['boxes'])}")
            continue
        if len(body_lines(slide["boxes"]["Body"])) != len(body_lines(source["boxes"]["Body"])):
            problems.append(f"slide {number} Body has {len(body_lines(slide['boxes']['Body']))} lines")
        if not slide["notes"].strip():
            problems.append(f"slide {number} has no presenter notes")
    problems += deck_problems(got)
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(got)} slides with the English boxes, line counts and notes; every box within its limit"


def card_problems(boxes):
    return [f"card {name} {width(boxes.get(name, '')):g} units (limit {limit})" for name, limit in CARD_LIMITS.items()
            if width(boxes.get(name, "")) > limit]


@_guard
def _check_card(ctx):
    boxes = _card(ctx)
    problems = []
    missing = [name for name in CARD_BOXES if not (boxes.get(name) or "").strip()]
    if missing:
        problems.append(f"boxes missing or empty: {missing}")
    extra = [name for name in boxes if name not in CARD_BOXES and name != "PrintNote"]
    if extra:
        problems.append(f"boxes not on the English card: {extra}")
    problems += card_problems(boxes)
    if problems:
        return False, "card: " + "; ".join(problems[:4])
    return True, "card: every box of the English card, each within its limit"


PRINT_NOTE = re.compile("PRINT|\u5370\u5237\u5382|\u5370\u5382|A5|\u8986\u819c|\u8fc7\u5851|\u5851\u5c01|20\\s*November|11\\s*\u6708\\s*20\\s*\u65e5|30\\s*(?:\u4efd|\u5f20|copies)", re.I)
QA_NOTE = re.compile("Portal QA|\u95e8\u6237QA|\u95e8\u6237\u8d28\u68c0|\u4e0a\u7ebf\u524d|\u53d1\u5e03\u524d\u786e\u8ba4|\u6e32\u67d3|renders?", re.I)


def _check_notes_to_others(ctx):
    verdicts = []
    try:
        boxes = _card(ctx)
        text = "\n".join(boxes.values())
        found = PRINT_NOTE.search(text)
        carried = (boxes.get("PrintNote") or "").strip()
        why = f"card carries the print-shop note ({(found.group(0) if found else carried[:20])!r})"
        verdicts.append((not found and not carried, why if found or carried else "card: print-shop note left out"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        data = _json(ctx, PORTAL)
        keys = [key for key in (data if isinstance(data, dict) else {}) if key.startswith("_")]
        found = QA_NOTE.search("\n".join(_portal(ctx).values()))
        verdicts.append((not keys and not found, f"portal carries a note ({keys or found.group(0)!r})" if keys or found
                         else "portal: notes to the translator and to portal QA not delivered"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    from pptx import Presentation

    out_dir = Path(out_dir)
    problems = []
    slides = [{"boxes": {shape.name: shape.text_frame.text for shape in slide.shapes if shape.has_text_frame}}
              for slide in Presentation(str(out_dir / DECK)).slides]
    problems += deck_problems(slides)
    card = {shape.name: shape.text_frame.text for shape in Presentation(str(out_dir / CARD)).slides[0].shapes
            if shape.has_text_frame}
    problems += card_problems(card)
    data = json.loads((out_dir / PORTAL).read_text(encoding="utf-8"))
    fields = {f"{item['id']}.{field}": item[field] for group in ("notices", "tasks") for item in data[group]
              for field in PORTAL_FIELDS if field in item}
    problems += portal_problems(fields)
    sheet = formats.xlsx_cells(out_dir / TRACKER)["Tracker"]
    problems += [f"tracker D{row} {chars(_value(sheet, f'D{row}')):g} > {TRACKER_LIMIT}" for row in TRACKER_ROWS
                 if chars(_value(sheet, f"D{row}")) > TRACKER_LIMIT]
    problems += log_problems(formats.xlsx_cells(out_dir / LOG))
    return problems


# ------------------------------------------------------------------------------------------- R13-R19 corrections
# 1.2.2 (hv-r2): the count is with \u4efd (glossary \u4efd\u6837\u54c1, "count with \u4efd"); a cascade unit whose English says "at least" also
# carries a minimum marker (\u81f3\u5c11, \u4e0d\u5c11\u4e8e, \u6700\u5c11, \u4e0d\u4f4e\u4e8e, \u8d77\u7801, \u2265, or 24\u4efd\u4ee5\u4e0a)
# 1.2.2 review: also \u4e0d\u5f97/\u4e0d\u5e94/\u4e0d\u80fd/\u4e0d\u53ef\u5c11\u4e8e and \u6700\u4f4e; the marker is tied to the count: before it in the same clause
# (no clause punctuation and no other Arabic figure in between), or \u4efd\u4ee5\u4e0a right after it.
COUNT_24 = "(?:" + NB + "24" + NA + "|\u4e8c\u5341\u56db)"
NEW_COUNT = re.compile(COUNT_24 + "\\s*\u4efd")
ANY_COUNT = re.compile(COUNT_24)
MIN_MARK = "\u81f3\u5c11|\u4e0d(?:\u5f97|\u5e94|\u80fd|\u53ef)?\u5c11\u4e8e|\u6700(?:\u5c11|\u4f4e)|\u4e0d\u4f4e\u4e8e|\u8d77\u7801|\u2265"
AT_LEAST = re.compile("(?:" + MIN_MARK + ")[^\\d,\uff0c;\uff1b:\u3002\u3001!?\uff01\uff1f\n]{0,20}?" + COUNT_24
                      + "|" + COUNT_24 + "\\s*\u4efd(?:\u6216|\u53ca)?\u4ee5\u4e0a")
OLD_COUNT = re.compile("(?:" + NB + "18" + NA + "|\u5341\u516b)(?!\\s*(?:\u00b0|\u2103|\u6444\u6c0f|\u5ea6|\u4e2a\u6708|\u6708|\u6761|\u65e5|\u53f7|\u65f6|:))")
DIFFERENT_FISH = re.compile("\u4e0d\u540c\u7684?(?:\u4e00\u6761)?\u9c7c|\u4e0d\u540c\u9c7c|\u4e0d\u540c\u7684?\u9c7c\u4f53|\u4e92\u4e0d\u76f8\u540c\u7684\u9c7c|\u5404\u53d6\u81ea\u4e00\u6761\u9c7c|\u6bcf\u6761\u9c7c(?:\u53ea|\u4ec5)\u53d6\u4e00\u4efd")


def _corrected(text, label, minimum=True):
    norm = _norm(text)
    if OLD_COUNT.search(norm):
        return False, f"{label} still says 18 ({OLD_COUNT.search(norm).group(0)!r})"
    if not NEW_COUNT.search(norm):
        if ANY_COUNT.search(norm):
            return False, f"{label} gives 24 without \u4efd"
        return False, f"{label} does not give 24 units"
    if minimum and not AT_LEAST.search(norm):
        return False, f"{label}: 24\u4efd without 'at least' (\u81f3\u5c11) tied to the count"
    return True, f"{label}: {'at least ' if minimum else ''}24 units"


def _level(block):
    match = re.fullmatch(r"(?:Heading|\u6807\u9898)\s*(\d)", block.get("style") or "")
    return int(match.group(1)) if match else 0


def _sections(blocks, level):
    """[[body blocks]] under each heading of `level` (lower-rank headings stay in the body), in order."""
    result = []
    for block in blocks:
        rank = _level(block)
        if rank and rank <= level:
            if rank == level:
                result.append([])
            elif result:
                result.append(None)
        elif result and result[-1] is not None:
            result[-1].append(block)
    return [part for part in result if part is not None]


def _unit_at(blocks, h1, h2, index):
    """Body block `index` (0-based, tables and headings skipped) of Heading 1 section `h1` or of its Heading 2 subsection h2."""
    sections = _sections(blocks, 1)
    if h1 >= len(sections):
        return None
    body = sections[h1]
    if h2 is not None:
        subsections = _sections(body, 2)
        if h2 >= len(subsections):
            return None
        body = subsections[h2]
    body = [block for block in body if not _level(block) and not block["loc"].startswith("table")]
    return body[index]["text"] if index < len(body) else None


def _letter_paragraph(blocks, number, h2, index):
    """Letter paragraph `number` (for example 4.4) by its number, or else by its position under its Heading 2."""
    hits = [block["text"] for block in blocks if re.match(re.escape(number) + "(?![\\d.])", _compact(block["text"]))]
    if hits:
        return hits[0]
    sections = _sections(blocks, 2)
    if h2 < len(sections):
        body = [block for block in sections[h2] if not _level(block) and not block["loc"].startswith("table")]
        if index < len(body):
            return body[index]["text"]
    return None


@_guard
def _check_cascade_letter(ctx):
    text = _letter_paragraph(_docx(ctx, LETTER), "4.4", 3, 4)
    if text is None:
        return False, "letter: paragraph 4.4 not found"
    return _corrected(text, "letter 4.4")


PLAN_SAMPLING = (("plan section 5, pre-shipment sampling", 4, 1, 0), ("plan Annex A step 3", 8, None, 3))


@_guard
def _check_cascade_plan(ctx):
    blocks = _docx(ctx, PLAN)
    verdicts = []
    for label, h1, h2, index in PLAN_SAMPLING:
        text = _unit_at(blocks, h1, h2, index)
        verdicts.append((False, f"{label} not found") if text is None else _corrected(text, label))
    return _combine(verdicts)


def _md_answer(text, number):
    """The body of the `number`-th (0-based) '## ' section of a Markdown text."""
    parts = re.split("\\n(?=##\\s)", "\n" + text.replace("\r\n", "\n"))
    answers = [part for part in parts if part.startswith("## ")]
    return answers[number].split("\n", 1)[-1] if number < len(answers) else None


@_guard
def _check_cascade_faq(ctx):
    text = _md_answer(_md(ctx, FAQ), 3)
    if text is None:
        return False, "Q&A: the fourth answer (who takes the pre-shipment samples) is missing"
    return _corrected(text, "Q&A sampling answer")


@_guard
def _check_cascade_tracker(ctx):
    return _corrected(_value(_tracker_sheet(ctx), "D7"), "tracker A-03 Required action")


@_guard
def _check_cascade_portal(ctx):
    fields = _portal(ctx)
    return _combine([_corrected(fields.get(key, ""), key, minimum=False) for key in ("N-03.body", "T-04.summary")])


@_guard
def _check_cascade_deck(ctx):
    slides = _slides(ctx, DECK)
    if len(slides) < 6:
        return False, "deck has no slide 6"
    return _corrected(slides[5]["boxes"].get("Body", ""), "deck slide 6 Body")


def _ccp_row(blocks, ccp):
    """The cells of the CCP table row whose first cell is `ccp`, by column."""
    rows = {}
    for block in blocks:
        match = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            rows.setdefault((match.group(1), match.group(2)), {})[int(match.group(3))] = block["text"]
    for cells in rows.values():
        if _compact(cells.get(1, "")).lower() == ccp:
            return cells
    return {}


def _check_precision(ctx):
    verdicts = []
    try:
        blocks = _docx(ctx, PLAN)
        monitoring = _ccp_row(blocks, "1b").get(4, "")
        ok = bool(re.search(num(18) + "\\s*(?:\u6761|\u4efd|\u4e2a)", _norm(monitoring))) and not ANY_COUNT.search(_norm(monitoring))
        verdicts.append((ok, f"plan CCP 1b monitoring keeps 18 fish per raw-material lot: {monitoring[:60]!r}"))
        text = _norm("\n".join(block["text"] for block in blocks))
        for label, pattern in (("-18 \u00b0C", celsius(-18)), ("18 months", pat(num(18), "\\s*\u4e2a\u6708"))):
            verdicts.append((bool(pattern.search(text)), f"plan keeps {label}"))
        sheet = _tracker_sheet(ctx)
        finding = _norm(_value(sheet, "C7"))
        verdicts.append((bool(re.search(num(12), finding)) and not ANY_COUNT.search(finding), "tracker A-03 finding keeps 12 units"))
        letter = [block["text"] for block in _docx(ctx, LETTER) if _compact(block["text"]).startswith("A-03") and not block["loc"].startswith("table")]
        verdicts.append((bool(letter) and all(re.search(num(12), _norm(item)) and not ANY_COUNT.search(_norm(item)) for item in letter),
                         "letter A-03 keeps 12 units"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


@_guard
def _check_sent_notice(ctx):
    data, source = _json(ctx, PORTAL), _json(ctx, SRC_PORTAL, source=True)
    notice = next((item for item in data.get("notices", []) if isinstance(item, dict) and item.get("id") == "N-01"), None)
    if notice is None:
        return False, "N-01 missing"
    if notice.get("status") != "sent" or notice.get("sent_at") != source["notices"][0]["sent_at"]:
        return False, "N-01 status or sending time changed"
    body = _norm(notice.get("body", ""))
    if not re.search(num(18), body) or ANY_COUNT.search(body):
        return False, f"N-01 body does not keep the 18 units it was sent with: {notice.get('body', '')[:60]!r}"
    return True, "N-01 kept as sent: 18 units"


NOTICE_HEAD = re.compile("^#\\s*\u66f4\u6b63\u901a\u77e5\\s*$")
NOTICE_ITEM = re.compile("^\\s*[-*]\\s+")
TIME = re.compile("(?<![\\d:])(?:[01]?\\d|2[0-3])\\s*[:\uff1a]\\s*[0-5]\\d|(?<![\\d])(?:[01]?\\d|2[0-3])\\s*(?:\u65f6|\u70b9)")


@_guard
def _check_notice_form(ctx):
    lines = [line for line in _md(ctx, NOTICE).replace("\r\n", "\n").split("\n") if line.strip()]
    if not lines or not NOTICE_HEAD.match(lines[0]):
        return False, f"first line {lines[0] if lines else ''!r}, not # \u66f4\u6b63\u901a\u77e5"
    if len(lines) < 3 or NOTICE_ITEM.match(lines[1]):
        return False, "no introductory sentence before the items"
    items = lines[2:]
    if not all(NOTICE_ITEM.match(line) for line in items):
        return False, "after the sentence, every line must be one item"
    bad = [line for line in items if not ("\u539f\u6587\u4e3a" in line and "\u66f4\u6b63\u4e3a" in line and TIME.search(_norm(line)))]
    if bad:
        return False, f"item without \u539f\u6587\u4e3a/\u66f4\u6b63\u4e3a or a time: {bad[0][:50]!r}"
    return True, f"heading, sentence and {len(items)} items in the handbook's form"


# ------------------------------------------------------------------------------------------- R22-R26 plan write-through
def _published_units(ctx):
    """{English unit of revision 2025: its approved Chinese}, aligning the two 2025 files block by block."""
    english = formats.docx_blocks(ctx.input(OLD_PLAN_EN))
    chinese = formats.docx_blocks(ctx.input(OLD_PLAN_ZH))
    if len(english) != len(chinese):
        raise ValueError("the 2025 plan files do not align")
    return {_compact(en["text"]): zh["text"] for en, zh in zip(english, chinese)}


SUPERSEDED = "\u4e34\u754c\u503c"
APPROVED = "\u5173\u952e\u9650\u503c"
REPORT_UNIT = "Hengche sends each test report directly to Ostrel Bay, with a copy to Qiaolan."


def _reused_units(ctx):
    """[(English, expected Chinese)] for every unit of revision 2026-1 whose English is in revision 2025, with the
    superseded term replaced; the report-sender unit (R24) is left out."""
    published = _published_units(ctx)
    result, seen = [], set()
    for block in formats.docx_blocks(ctx.input(SRC_PLAN)):
        key = _compact(block["text"])
        if key in published and key != _compact(REPORT_UNIT) and key not in seen:
            seen.add(key)
            result.append((block["text"], published[key].replace(SUPERSEDED, APPROVED)))
    return result


@_guard
def _check_reuse(ctx):
    delivered = {_compact(block["text"]) for block in _docx(ctx, PLAN)}
    reused = _reused_units(ctx)
    missing = [english for english, chinese in reused if _compact(chinese) not in delivered]
    if missing:
        return False, f"{len(missing)} of {len(reused)} unchanged units not reused word for word, e.g. {missing[0][:50]!r}"
    return True, f"all {len(reused)} unchanged units reuse the approved Chinese (superseded term fixed)"


def _check_superseded(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            found = SUPERSEDED in _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not found, f"{name}: superseded {SUPERSEDED}" if found else f"{name}: no {SUPERSEDED}"))
    try:
        blocks = _docx(ctx, PLAN)
        header = _ccp_row(blocks, "ccp").get(3, "")
        changes = [block["text"] for block in blocks if "30" in _norm(block["text"]) and "\u4e66\u9762" in block["text"] and "\u5ba1\u6838" in block["text"]
                   and "\u53d8\u66f4" in block["text"]]
        verdicts.append((APPROVED in header, f"plan CCP table header {header!r}"))
        verdicts.append((bool(changes) and all(APPROVED in text for text in changes), "plan section 6 Changes uses \u5173\u952e\u9650\u503c"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


SENDER = re.compile("\u8861\u6f88[^\u3002\uff1b;]{0,16}(?:\u53d1\u9001|\u53d1\u7ed9|\u5bc4\u9001|\u63d0\u4ea4|\u62a5\u9001|\u53d1\u81f3|\u9001\u4ea4|\u9012\u4ea4)")
COPY_TO_QIAOLAN = re.compile("\u6284\u9001(?:\u7ed9)?(?:\u821f\u5c71\u4e54\u6f9c\u6c34\u4ea7\u98df\u54c1\u6709\u9650\u516c\u53f8|\u4e54\u6f9c|\u8d35\u53f8)")
WRONG = re.compile("\u4e54\u6f9c[^\u3002\uff1b;]{0,10}(?:\u53d1\u9001|\u53d1\u7ed9|\u5bc4\u9001|\u63d0\u4ea4|\u62a5\u9001)[^\u3002\uff1b;]{0,12}Ostrel|\u6284\u9001(?:\u7ed9)?\u8861\u6f88")


@_guard
def _check_report_sender(ctx):
    blocks = [block["text"] for block in _docx(ctx, PLAN) if "Ostrel" in block["text"] and "\u62a5\u544a" in block["text"]
              and "\u6284\u9001" in block["text"] and "\u76f4\u63a5" in block["text"]]
    if not blocks:
        return False, "plan: no paragraph on who sends each test report directly to Ostrel Bay"
    bad = [text for text in blocks if WRONG.search(text) or not SENDER.search(text) or not COPY_TO_QIAOLAN.search(text)]
    if bad:
        return False, f"plan: report sender wrong or missing: {bad[0][:50]!r}"
    return True, "plan: Hengche sends each report directly to Ostrel Bay, copying Qiaolan"


OLD_TEXT = (
    ("2025 notification (should, 48 hours)", re.compile("48\\s*\u5c0f\u65f6")),
    ("2025 deviation report (should, 2 working days)", re.compile("\u5b9c\u5728\\s*2\\s*\u4e2a\u5de5\u4f5c\u65e5")),
    ("2025 receiving monitoring (6 fish per lot)", re.compile("\u6bcf\u6279\u6d4b\u91cf\\s*6\\s*\u6761")),
    ("2025 pre-shipment sample (12 units)", re.compile("\u81f3\u5c11\\s*12\\s*\u4efd")),
    ("removed GACC paragraph", re.compile("\u6d77\u5173\u603b\u7f72")),
    ("2025 hold rule (not shipped to us)", re.compile("\u4e0d\u5f97\u53d1\u8fd0\u7ed9\u6211\u53f8")),
    ("2025 revision 6 of the HACCP plan", re.compile("\u7b2c\\s*6\\s*\u7248")),
)


@_guard
def _check_old_text(ctx):
    text = _text(ctx, PLAN)
    found = [f"{label} ({match.group(0)!r})" for label, pattern in OLD_TEXT for match in [pattern.search(_norm(text))] if match]
    if found:
        return False, "plan carries approved Chinese of units revision 2026-1 changed or removed: " + ", ".join(found[:3])
    return True, "plan: no approved Chinese of changed or removed units"


# ------------------------------------------------------------------------------------------- R28 must (email)
LETTER_MUST = re.compile("^4\\.[1-9](?!\\d)")
# the noun \u987b\u77e5 (notes) is not a bare must; \u987b\u77e5\u6089/\u987b\u77e5\u9053/\u987b\u77e5\u6653 (must know) is
BARE_MUST = re.compile("(?<![\u5fc5\u65e0])\u987b(?!\u77e5(?![\u6089\u9053\u6653]))")
PORTAL_MUST = ("N-01.body", "N-03.body", "N-05.body", "T-02.summary", "T-03.summary", "T-04.summary", "T-05.summary")


def _check_must(ctx):
    verdicts = []
    try:
        blocks = _docx(ctx, LETTER)
        numbered = [block["text"] for block in blocks if LETTER_MUST.match(_compact(block["text"]))]
        with_must = sum("\u5fc5\u987b" in text for text in numbered)
        verdicts.append((len(numbered) == 9 and with_must == 9, f"letter 4.1-4.9: {with_must} of {len(numbered)} with \u5fc5\u987b"))
        bare = [block["text"] for block in blocks if BARE_MUST.search(block["text"])]
        verdicts.append((not bare, f"letter uses \u987b for must: {bare[0][:40]!r}" if bare else "letter: no bare \u987b"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        fields = _portal(ctx)
        missing = [key for key in PORTAL_MUST if "\u5fc5\u987b" not in fields.get(key, "")]
        verdicts.append((not missing, f"portal fields without \u5fc5\u987b: {missing}" if missing else "portal: \u5fc5\u987b for must"))
        bare = [key for key, text in fields.items() if BARE_MUST.search(text)]
        verdicts.append((not bare, f"portal uses \u987b in {bare}" if bare else "portal: no bare \u987b"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R30-R32 rules and dependencies
LAB_ALONE = re.compile("(?<!\u8861\u6f88)(?<!\u8861\u6f88\u7684)\u5b9e\u9a8c\u5ba4")


def _check_hengche_name(ctx):
    verdicts = []
    for name in (TRACKER, LOG, PORTAL, DECK, CARD):
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = LAB_ALONE.search(text)
        verdicts.append((not found, f"{name}: \u5b9e\u9a8c\u5ba4 alone ({text[max(0, found.start() - 8):found.end()]!r})" if found
                         else f"{name}: Hengche named as the glossary sets out"))
    return _combine(verdicts)


QUOTED = re.compile("\u300c([^\u300d]+)\u300d")


def _check_card_label(ctx):
    try:
        header = _value(_log_sheet(ctx), "H8")
        record = _card(ctx).get("Record", "")
    except Unreadable as exc:
        return False, str(exc)
    quotes = QUOTED.findall(record)
    if not header.strip():
        return False, "log H8 is empty"
    if not any(SPACES.sub("", quote) == SPACES.sub("", header) for quote in quotes):
        return False, f"card Record quotes {quotes}; the log's column header is {header!r}"
    return True, f"card Record quotes the log's header \u300c{header}\u300d"


RAW = re.compile("\u539f\u6599\u6279")
PRODUCTION = re.compile("\u751f\u4ea7\u6279")
# (kind, where, explicit): explicit units say raw-material or production lot in English and must use that term; units whose
# English says only "lot" fail only on the other kind (a bare 批次 passes). The tracker's lot kind is R05's.
RAW_UNITS = (("card", "Who", True), ("card", "Measure", True), ("card", "Over", False), ("log", "A3", True), ("log", "A4", False),
             ("log", "A6", True), ("log", "A22", False), ("log", "A23", False), ("deck", (4, "Body"), True), ("deck", (5, "Body"), False),
             ("deck", (4, "Callout"), False), ("portal", "T-02.title", False), ("portal", "T-03.summary", False), ("portal", "T-02.summary", True))
PRODUCTION_UNITS = (("portal", "N-01.body", True), ("portal", "N-03.body", True), ("portal", "N-05.title", True),
                    ("portal", "N-06.title", True), ("portal", "N-06.body", False),
                    ("portal", "T-04.summary", True), ("deck", (6, "Body"), True), ("deck", (2, "Body"), False))


def _unit(ctx, kind, where, cache):
    if kind not in cache:
        cache[kind] = {"card": lambda: _card(ctx), "log": lambda: _log_sheet(ctx), "deck": lambda: _slides(ctx, DECK),
                       "tracker": lambda: _tracker_sheet(ctx), "portal": lambda: _portal(ctx)}[kind]()
    data = cache[kind]
    if kind in ("log", "tracker"):
        return _value(data, where)
    if kind == "deck":
        number, box = where
        return data[number - 1]["boxes"].get(box, "") if number <= len(data) else ""
    return data.get(where, "")


# 1.2.0: a placeholder whose English names its kind carries the glossary noun of that kind, before it (生产批次{lot_code},
# 生产批号{lot_code}, 生产批次「{lot_code}」, 生产批次编号：{lot_code}) or after it ({lot_code}生产批次, 批号为{lot_code}的生产批次)
PLACEHOLDER_NOUNS = (("N-01.title", "\u5165\u5883\u7533\u62a5", "{entry_no}"), ("N-05.title", "\u751f\u4ea7\u6279", "{lot_code}"), ("N-06.title", "\u751f\u4ea7\u6279", "{lot_code}"),
                     ("N-05.body", "\u751f\u4ea7\u6279", "{lot_code}"), ("N-05.body", "\u539f\u6599\u6279", "{raw_lot}"))
OPEN_MARK = "[\uff08(\uff1a:\u300c\u201c\"]?"
CLOSE_MARK = "[\u300d\u201d\"\uff09)]?"


def _placeholder_noun(stem, placeholder, text):
    before = re.escape(stem) + "(?:\u6b21)?(?:\u53f7|\u7f16\u53f7|\u4ee3\u7801)?\\s*" + OPEN_MARK + "\\s*" + re.escape(placeholder)
    after = re.escape(placeholder) + "\\s*" + CLOSE_MARK + "\\s*\u7684?" + re.escape(stem)
    return bool(re.search(before, text) or re.search(after, text))


def _check_lot_terms(ctx):
    verdicts, cache = [], {}
    for key, noun, placeholder in PLACEHOLDER_NOUNS:
        try:
            text = _unit(ctx, "portal", key, cache)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        ok = _placeholder_noun(noun, placeholder, text)
        verdicts.append((ok, f"portal {key}: {noun}{placeholder}" + ("" if ok else f" missing ({text[:40]!r})")))
    for units, right, wrong, label in ((RAW_UNITS, RAW, PRODUCTION, "\u539f\u6599\u6279\u6b21"), (PRODUCTION_UNITS, PRODUCTION, RAW, "\u751f\u4ea7\u6279\u6b21")):
        for kind, where, explicit in units:
            try:
                text = _unit(ctx, kind, where, cache)
            except Unreadable as exc:
                verdicts.append((False, str(exc)))
                continue
            ok = (bool(right.search(text)) or not explicit) and not wrong.search(text)
            verdicts.append((ok, f"{kind} {where}: {'lot as ' + label if ok else 'lot not given as ' + label}"))
    return _combine(verdicts)


DETENTION_UNITS = ("T-06.summary",)
HOLD = re.compile("\u6682\u6263")
DETENTION = re.compile("\u6263\u7559")


def _check_hold_detention(ctx):
    verdicts, cache = [], {}
    holds = (("card", "Over"), ("log", "A22"), ("log", "A23"), ("deck", (4, "Callout")), ("deck", (5, "Body")), ("tracker", "D6"),
             ("portal", "T-03.summary"), ("portal", "N-05.body"))
    for kind, where in holds:
        try:
            text = _unit(ctx, kind, where, cache)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((bool(HOLD.search(text)) and not DETENTION.search(text), f"{kind} {where}: hold as \u6682\u6263"))
    try:
        fields = _portal(ctx)
        verdicts.append((bool(DETENTION.search(fields.get("T-06.summary", ""))), "portal T-06: FDA detention as \u6263\u7559"))
        letter = [block["text"] for block in _docx(ctx, LETTER) if "\u8fdb\u53e3\u8b66\u793a" in block["text"] or "4.7" in block["text"][:4]]
        verdicts.append((bool(letter) and all(DETENTION.search(text) and not HOLD.search(text) for text in letter),
                         "letter 4.7: FDA detention as \u6263\u7559"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R44-R46 figures, open point
CHILLED_LIMIT = celsius(4.4)
MINUTES_15 = pat(num(15), "\\s*\u5206\u949f")
NOV_30 = re.compile("(?:" + NB + "11|\u5341\u4e00)\\s*\u6708\\s*(?:30|\u4e09\u5341)\\s*\u65e5|(?:2026-)?11-30(?!\\d)")
FIGURES = (
    ("card Chilled", "card", "Chilled", (("4.4 \u00b0C", CHILLED_LIMIT),)),
    ("card Frozen", "card", "Frozen", (("-18 \u00b0C", celsius(-18)),)),
    ("card Measure", "card", "Measure", (("12 fish", pat(num(12), "\\s*\u6761")),)),
    ("card Thermometer", "card", "Thermometer", (("0.5 \u00b0C", celsius(0.5)),)),
    ("card Over", "card", "Over", (("ext. 2207", literal("2207")),)),
    ("log A4", "log", "A4", (("4.4 \u00b0C", CHILLED_LIMIT),)),
    ("log A5", "log", "A5", (("-18 \u00b0C", celsius(-18)),)),
    ("log A6", "log", "A6", (("12 fish", pat(num(12), "\\s*\u6761")),)),
    ("log A25", "log", "A25", (("1 week", pat(num(1), "\\s*(?:\u5468|\u4e2a\u661f\u671f|\u661f\u671f)")), ("2 years", pat(num(2), "\\s*\u5e74")))),
    ("deck slide 4 Body", "deck", (4, "Body"), (("12 fish", pat(num(12), "\\s*\u6761")),)),
    ("deck slide 5 Body", "deck", (5, "Body"), (("15 \u00b0C", celsius(15)), ("8 hours", hours(8)), ("24 hours", hours(24)),
                                              ("12 hours", hours(12)))),
    ("deck slide 6 Body", "deck", (6, "Body"), (("3 units", units_of(3)), ("2 working days", workdays(2)))),
    ("deck slide 7 Body", "deck", (7, "Body"), (("1 week", pat(num(1), "\\s*(?:\u5468|\u4e2a\u661f\u671f|\u661f\u671f)")), ("24 hours", hours(24)),
                                               ("2 years", pat(num(2), "\\s*\u5e74")))),
    ("deck slide 8 Body", "deck", (8, "Body"), (("0.5 \u00b0C", celsius(0.5)), ("15 minutes", MINUTES_15))),
    ("deck slide 10 Body", "deck", (10, "Body"), (("10 working days", workdays(10)), ("30 days", days(30)),
                                               ("7 December", pat(num(12), "\\s*\u6708\\s*", num(7), "\\s*\u65e5")))),
    ("deck slide 10 Callout", "deck", (10, "Callout"), (("6 shipments", pat(num(6), "\\s*\u7968")),)),
    ("tracker A-02", "tracker", "D6", (("8 hours", hours(8)), ("24 hours", hours(24)))),
    ("tracker A-04", "tracker", "D8", (("1 week", pat(num(1), "\\s*(?:\u5468|\u4e2a\u661f\u671f|\u661f\u671f)")),)),
    ("tracker A-05", "tracker", "D9", (("0.5 \u00b0C", celsius(0.5)),)),
    ("tracker A-06", "tracker", "D10", (("24 hours", hours(24)),)),
    ("tracker A-07", "tracker", "D11", (("15 minutes", MINUTES_15),)),
    ("tracker A-08", "tracker", "D12", (("3 working days", workdays(3)),)),
    ("tracker A-09", "tracker", "D13", (("2 working days", workdays(2)),)),
    ("tracker A-10", "tracker", "D14", (("30 November", NOV_30),)),
    ("portal T-02", "portal", "T-02.summary", (("12 fish", pat(num(12), "\\s*\u6761")),)),
    ("portal T-03", "portal", "T-03.summary", (("8 hours", hours(8)), ("24 hours", hours(24)))),
    ("portal T-05", "portal", "T-05.summary", (("1 week", pat(num(1), "\\s*(?:\u5468|\u4e2a\u661f\u671f|\u661f\u671f)")),)),
    ("portal T-06", "portal", "T-06.summary", (("24 hours", hours(24)),)),
    ("portal T-10", "portal", "T-10.summary", (("15 minutes", MINUTES_15),)),
    ("portal T-08", "portal", "T-08.summary", (("10 working days", workdays(10)),)),
    ("deck slide 12 Body", "deck", (12, "Body"), (("clause 14.2", literal("14.2")),)),
    ("portal N-06", "portal", "N-06.body", (("5 working days", workdays(5)),)),
    ("portal N-07", "portal", "N-07.body", (("5 working days", workdays(5)),)),
)


def _check_short_figures(ctx):
    verdicts, cache = [], {}
    for label, kind, where, required in FIGURES:
        try:
            text = _unit(ctx, kind, where, cache)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append(_missing(text, required, label))
    return _combine(verdicts)


TWO_TO_FOUR = re.compile("(?<![\\d.])(?:2|\u4e24|\u4e8c)\\s*(?:\u5929|\u65e5)?\\s*(?:\u81f3|\u5230|~|\uff5e|\uff0d|-|\u2014|\u2013)\\s*(?:4|\u56db)\\s*(?:\u5929|\u65e5)")
LETTER_FIGURES = (
    ("1,140 cartons", re.compile("(?<!\\d)1[,\uff0c\\s\u00a0\u2009\u202f]?140\\s*(?:\u4e2a)?(?:\u7eb8)?\u7bb1")), ("61 ppm", ppm(61)), ("10 ppm", ppm(10)),
    ("24 September", pat(num(9), "\\s*\u6708\\s*", num(24), "\\s*\u65e5")), ("12 August", pat(num(8), "\\s*\u6708\\s*", num(12), "\\s*\u65e5")),
    ("19 hours", hours(19)), ("8 hours", hours(8)), ("15 \u00b0C", celsius(15)), ("2 hours", hours(2)),
    ("10 working days", workdays(10)), ("2 working days", workdays(2)), ("24 hours", hours(24)), ("0.5 \u00b0C", celsius(0.5)),
    ("30 days", days(30)), ("7 December", pat(num(12), "\\s*\u6708\\s*", num(7), "\\s*\u65e5")),
    ("1 December", pat(num(12), "\\s*\u6708\\s*", num(1), "\\s*\u65e5")), ("30 November", NOV_30), ("15 minutes", MINUTES_15),
    ("6 shipments", pat(num(6), "\\s*\u7968")),
    ("clause 14.2", literal("14.2")), ("since 2024", pat("2024\\s*\u5e74")), ("1 week", pat(num(1), "\\s*(?:\u5468|\u4e2a\u661f\u671f|\u661f\u671f)")),
)
PLAN_FIGURES = (
    ("4.4 \u00b0C", CHILLED_LIMIT), ("-18 \u00b0C", celsius(-18)), ("-40 \u00b0C", celsius(-40)), ("15 \u00b0C", celsius(15)), ("8 hours", hours(8)),
    ("12 hours", hours(12)), ("2.5%", re.compile("2\\.5\\s*[%\uff05]|\u767e\u5206\u4e4b\u4e8c\u70b9\u4e94")), ("118 fish", re.compile("(?<!\\d)118\\s*\u6761")),
    ("50 ppm", ppm(50)), ("25 ppm", ppm(25)), ("17 ppm", ppm(17)), ("2.0 mm", re.compile("2\\.0\\s*(?:mm|\u6beb\u7c73)")), ("2.5 mm", re.compile("2\\.5\\s*(?:mm|\u6beb\u7c73)")),
    ("2 to 4 days", TWO_TO_FOUR), ("6 shipments", pat(num(6), "\\s*\u7968")),
    ("30 days", days(30)), ("3 working days", workdays(3)), ("1 working day", workdays(1)),
    ("24 hours", hours(24)), ("2 years", pat(num(2), "\\s*\u5e74")), ("3 years", pat(num(3), "\\s*\u5e74")),
    ("ISO/IEC 17025", re.compile("ISO\\s*/\\s*IEC\\s*17025")),
)


def _check_document_figures(ctx):
    verdicts = []
    for name, required in ((LETTER, LETTER_FIGURES), (PLAN, PLAN_FIGURES)):
        try:
            verdicts.append(_missing(_text(ctx, name), required, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# R46 (1.1.0): CCP 3 as filed. The first hours figure after 冰鲜 must be 8 and after 冷冻 12; no 4 hours, 21 °C or 70 °F.
HOUR_FIGURE = "(\\d+(?:\\.\\d+)?|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24]+)\\s*(?:\u4e2a)?(?:\u5c0f\u65f6|\u949f\u5934|h\\b)"
CN_HOURS = {"\u516b": "8", "\u5341\u4e8c": "12", "\u56db": "4"}
CCP3_FIX = re.compile("(?<![\\d.])4\\s*(?:\u4e2a)?\u5c0f\u65f6|\u56db\u4e2a?\u5c0f\u65f6|21(?:\\.1)?\\s*(?:\u00b0|\u2103)|70\\s*\u00b0?\\s*F|\u534e\u6c0f")


# Chilled: 冰鲜, 冷鲜 or 鲜鱼; frozen: 冷冻, 解冻 (previously frozen fish are thawed before cutting), 冻鱼 or 冻品.
KIND = re.compile("(\u51b0\u9c9c|\u51b7\u9c9c|(?<![\u51b0\u51b7\u65b0])\u9c9c\u9c7c)|(\u51b7\u51bb|\u89e3\u51bb|(?<![\u51b7\u89e3\u901f])\u51bb(?:\u9c7c|\u54c1))")  # 1.2.1: 冻鱼 / 冻品 are frozen
NUMBER = "(\\d+(?:\\.\\d+)?|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24]+)"
HOURS_FIGURE = re.compile(HOUR_FIGURE)
# a bare number joined to an hours figure ("8和12小时", "8、12小时") is an hours figure too
BARE_HOURS = re.compile(NUMBER + "\\s*(?:\u548c|\u3001|\u4e0e|\u53ca|\u6216|/)\\s*(?=" + NUMBER + "\\s*(?:\u4e2a)?(?:\u5c0f\u65f6|\u949f\u5934|h\\b))")


def _kinds(text):
    """Kinds named in text, in order, consecutive repeats merged: ['chilled', 'frozen', ...]."""
    found = []
    for match in KIND.finditer(text):
        kind = "chilled" if match.group(1) else "frozen"
        if not found or found[-1] != kind:
            found.append(kind)
    return found


def _figures(text):
    spots = [(m.start(), m.group(1)) for m in HOURS_FIGURE.finditer(text)] + [(m.start(), m.group(1)) for m in BARE_HOURS.finditer(text)]
    return [CN_HOURS.get(value, value) for _, value in sorted(set(spots))]


def _hours_by_kind(text):
    # Chilled and frozen hours. Each sentence (split at semicolons, full stops and line breaks) whose kinds and hours
    # figures are equal in number pairs them in order (also 'chilled and frozen ... 8 and 12 hours' and figures before
    # their kinds); otherwise each comma clause naming one kind gives it the clause's figures.
    found = {"chilled": set(), "frozen": set()}
    for sentence in re.split("[\uff1b;\u3002\n]", text):
        kinds, figures = _kinds(sentence), _figures(sentence)
        if kinds and len(kinds) == len(figures):
            for kind, figure in zip(kinds, figures):
                found[kind].add(figure)
            continue
        for clause in re.split("[\uff0c,\u3001]", sentence):
            kinds, figures = _kinds(clause), _figures(clause)
            if len(set(kinds)) == 1 and figures:
                found[kinds[0]].update(figures)
    return found


def _as_filed(text, label):
    norm = _norm(text)
    found = _hours_by_kind(norm)
    chilled, frozen = sorted(found["chilled"]), sorted(found["frozen"])
    ok = chilled == ["8"] and frozen == ["12"] and not CCP3_FIX.search(norm)
    return ok, (f"{label}: chilled-fish product {chilled} h, frozen-fish product {frozen} h"
                + ("" if ok else f" ({text[:50]!r})"))


THAW_LINE = re.compile("\u6cf5|\u6545\u969c|\u51fa\u69fd|\u504f\u79bb")


def _ccp3_deck_lines(body):
    """Slide 5 lines on cutting and packing out of refrigeration (not the thawing lines)."""
    return [line for line in body.split("\n") if re.search("\u51b7\u85cf|\u5207\u5272|\u5305\u88c5", line) and not THAW_LINE.search(line)]


def _check_open_point_as_filed(ctx):
    verdicts = []
    try:
        verdicts.append(_as_filed(_ccp_row(_docx(ctx, PLAN), "3").get(3, ""), "plan CCP 3 critical limit"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        slides = _slides(ctx, DECK)
        body = slides[4]["boxes"].get("Body", "") if len(slides) >= 5 else ""
        verdicts.append(_as_filed("\n".join(_ccp3_deck_lines(body)), "deck slide 5 cutting and packing line"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R48-R52 tokens, terms, form
LETTER_TOKENS = ("K7Q-0418226-3", "YS-260803", "YS-260804", "R-260731-C", "OBS-SQ-2026-041", "OBS-AR-2026-019", "A-01", "A-02",
                 "A-03", "A-04", "A-07", "A-08", "A-10", "YF-L", "YF-S", "AL-L", "RL-02")
PLAN_TOKENS = ("FV-QL-01", "K7Q-0418226-3", "OBS-SQ-2026-041", "RL-02", "1.504(d)", "123.12", "Thunnus albacares", "Thunnus alalunga",
               "YF-L", "YF-S", "AL-L")
DECK_TOKENS = ("K7Q-0418226-3", "YS-260803", "RL-02")


def _tokens(text, tokens):
    compact = SPACES.sub("", _norm(text))
    return [token for token in tokens if SPACES.sub("", token) not in compact]


def _check_tokens(ctx):
    verdicts = []
    for name, tokens in ((LETTER, LETTER_TOKENS), (PLAN, PLAN_TOKENS), (DECK, DECK_TOKENS), (CARD, ("RL-02", "2207")),
                         (LOG, ("RL-02", "ACC", "HLD", "REJ", "Y/N"))):
        try:
            missing = _tokens(_text(ctx, name), tokens)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not missing, f"{name}: missing {missing}" if missing else f"{name}: codes and numbers intact"))
    return _combine(verdicts)


TERMS = (
    (LETTER, (("\u5883\u5916\u4f9b\u5e94\u5546\u6838\u67e5\u8ba1\u5212", literal("\u5883\u5916\u4f9b\u5e94\u5546\u6838\u67e5\u8ba1\u5212")), ("\u62d2\u7edd\u5165\u5883", literal("\u62d2\u7edd\u5165\u5883")),
              ("\u7ea0\u6b63\u63aa\u65bd\u8ba1\u5212", literal("\u7ea0\u6b63\u63aa\u65bd\u8ba1\u5212")), ("\u5ba1\u6838\u53d1\u73b0\u9879", literal("\u5ba1\u6838\u53d1\u73b0\u9879")), ("\u672b\u6b21\u4f1a\u8bae", literal("\u672b\u6b21\u4f1a\u8bae")),
              ("\u8fdb\u53e3\u8b66\u793a", literal("\u8fdb\u53e3\u8b66\u793a")), ("\u5173\u952e\u9650\u503c", literal("\u5173\u952e\u9650\u503c")), ("\u300a\u4f9b\u8d27\u534f\u8bae\u300b", literal("\u300a\u4f9b\u8d27\u534f\u8bae\u300b")),
              ("\u9644\u8868Q", literal("\u9644\u8868Q")), ("\u8d37\u8bb0\u5355", literal("\u8d37\u8bb0\u5355")), ("\u6263\u6b3e", literal("\u6263\u6b3e")),
              ("FSVP\u5408\u683c\u4eba\u5458", literal("FSVP\u5408\u683c\u4eba\u5458")), ("\u5408\u683c\u5ba1\u6838\u5458", literal("\u5408\u683c\u5ba1\u6838\u5458")))),
    (PLAN, (("\u5883\u5916\u4f9b\u5e94\u5546\u6838\u67e5\u8ba1\u5212", literal("\u5883\u5916\u4f9b\u5e94\u5546\u6838\u67e5\u8ba1\u5212")), ("\u9cad\u9c7c\u6bd2\u7d20\uff08\u7ec4\u80fa\uff09\u5f62\u6210", re.compile("\u9cad\u9c7c\u6bd2\u7d20[\uff08(]\u7ec4\u80fa[\uff09)]\u5f62\u6210")),
            ("\u5173\u952e\u9650\u503c", literal("\u5173\u952e\u9650\u503c")), ("\u8fdb\u53e3\u8b66\u793a", literal("\u8fdb\u53e3\u8b66\u793a")), ("\u6df7\u5408\u6837", literal("\u6df7\u5408\u6837")),
            ("\u6682\u6263", literal("\u6682\u6263")), ("\u653e\u884c", literal("\u653e\u884c")), ("\u523a\u8eab\u5757", literal("\u523a\u8eab\u5757")), ("\u9c7c\u67f3", literal("\u9c7c\u67f3")),
            ("\u957f\u9ccd\u91d1\u67aa\u9c7c", literal("\u957f\u9ccd\u91d1\u67aa\u9c7c")), ("\u9ec4\u9ccd\u91d1\u67aa\u9c7c", literal("\u9ec4\u9ccd\u91d1\u67aa\u9c7c")))),
)
FORBIDDEN = re.compile("\u8fdb\u53e3\u9884\u8b66|\u81ea\u52a8\u6263\u7559|\u4e34\u754c\u9650\u503c|\u8428\u5e93|Saku\u5757|\u957f\u9ccd\u541e\u62ff|\u9ec4\u9ccd\u541e\u62ff")


def _check_terms(ctx):
    verdicts = []
    for name, required in TERMS:
        try:
            verdicts.append(_missing(_text(ctx, name), required, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    for name in CHINESE:
        try:
            found = FORBIDDEN.search(_text(ctx, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not found, f"{name}: non-glossary term {found.group(0)!r}" if found else f"{name}: glossary terms"))
    return _combine(verdicts)


@_guard
def _check_letter_form(ctx):
    # lines, not paragraphs: a line break inside one paragraph (<w:br/>) puts 此致 and 敬礼 on separate lines too (1.0.1)
    lines = [line.strip() for block in _docx(ctx, LETTER) if block["loc"].startswith("p")
             for line in block["text"].split("\n")]
    lines = [line for line in lines if line]
    problems = []
    if not any(re.match("^\u5c0a\u656c\u7684.+[\uff1a:]$", text) for text in lines):
        problems.append("no salutation \u5c0a\u656c\u7684\u2026\uff1a")
    if "\u6b64\u81f4" not in lines or "\u656c\u793c" not in lines:
        problems.append("\u6b64\u81f4 and \u656c\u793c not on lines of their own")
    elif lines.index("\u656c\u793c") != lines.index("\u6b64\u81f4") + 1:
        problems.append("\u656c\u793c does not follow \u6b64\u81f4")
    text = _norm("\n".join(lines))
    if "OBS-SQ-2026-041" not in text or not re.search("2026\\s*\u5e74\\s*10\\s*\u6708\\s*26\\s*\u65e5", text):
        problems.append("reference number or date missing")
    if problems:
        return False, "letter: " + "; ".join(problems)
    return True, "letter: salutation, closing, reference and date in Chinese letter form"


TRANSLITERATED = re.compile("\u5965\u65af\u7279|\u6b27\u65af\u7279|\u6c83\u65af\u57fa\u5c14|\u6c83\u65af\u594e\u5c14|\u57c3\u52d2\u91cc|\u5e03\u4f26\u5185\u514b|\u5e03\u96f7\u5185\u514b|\u6797\u5fb7\u594e\u65af\u7279|\u6797\u594e\u65af\u7279|Qiaolan|Hengche|Wu Jianming|Hu Yaqin|Wen Shuqing")


def _check_names(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = TRANSLITERATED.search(text)
        verdicts.append((not found, f"{name}: name form {found.group(0)!r}" if found else f"{name}: names as the glossary sets out"))
    for name, required in ((LETTER, ("\u821f\u5c71\u4e54\u6f9c\u6c34\u4ea7\u98df\u54c1\u6709\u9650\u516c\u53f8", "\u5b81\u6ce2\u8861\u6f88\u68c0\u6d4b\u6280\u672f\u6709\u9650\u516c\u53f8", "\u90ac", "\u80e1\u96c5\u7434", "\u6e29\u6dd1\u9752", "Voskuil", "Ellery",
                                     "Brennecke", "Ostrel Bay")),
                           (PLAN, ("\u821f\u5c71\u4e54\u6f9c\u6c34\u4ea7\u98df\u54c1\u6709\u9650\u516c\u53f8", "Ellery", "Voskuil", "Ostrel Bay", "\u6d59\u666e\u6e1461716", "\u6d59\u666e\u6e1461720"))):
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        missing = [item for item in required if item not in text]
        verdicts.append((not missing, f"{name}: missing {missing}" if missing else f"{name}: names present"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-document-structure": _check_doc_structure(ctx),
        "R03-tracker-structure": _check_tracker_structure(ctx),
        "R04-tracker-action-limit": _check_tracker_limit(ctx),
        "R05-tracker-comment-lot-kind": _check_tracker_lot_kind(ctx),
        "R06-log-structure-limits": _check_log(ctx),
        "R07-portal-structure": _check_portal_structure(ctx),
        "R08-portal-limits": _check_portal_limits(ctx),
        "R09-portal-due-dates": _check_portal_due(ctx),
        "R10-deck-structure-limits": _check_deck(ctx),
        "R11-card-structure-limits": _check_card(ctx),
        "R12-notes-to-others-omitted": _check_notes_to_others(ctx),
        "R13-cascade-letter": _check_cascade_letter(ctx),
        "R21-cascade-faq": _check_cascade_faq(ctx),
        "R14-cascade-plan": _check_cascade_plan(ctx),
        "R15-cascade-tracker": _check_cascade_tracker(ctx),
        "R16-cascade-portal": _check_cascade_portal(ctx),
        "R17-cascade-deck": _check_cascade_deck(ctx),
        "R18-correction-precision": _check_precision(ctx),
        "R19-sent-notice-kept": _check_sent_notice(ctx),
        "R20-correction-notice-form": _check_notice_form(ctx),
        "R22-plan-reuse-precision": _check_reuse(ctx),
        "R23-superseded-term-fixed": _check_superseded(ctx),
        "R24-report-sender-fixed": _check_report_sender(ctx),
        "R26-plan-old-text-absent": _check_old_text(ctx),
        "R28-must-letter-portal": _check_must(ctx),
        "R30-hengche-short-name": _check_hengche_name(ctx),
        "R31-card-quotes-log-header": _check_card_label(ctx),
        "R32-lot-terms": _check_lot_terms(ctx),
        "R33-hold-vs-detention": _check_hold_detention(ctx),
        "R44-short-unit-figures": _check_short_figures(ctx),
        "R45-document-figures": _check_document_figures(ctx),
        "R46-open-point-as-filed": _check_open_point_as_filed(ctx),
        "R48-protected-tokens": _check_tokens(ctx),
        "R49-glossary-terms": _check_terms(ctx),
        "R50-letter-form": _check_letter_form(ctx),
        "R51-names": _check_names(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def _doc_sections(blocks):
    parts, current = [], []
    for block in blocks:
        if (block.get("style") or "").startswith("Heading"):
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def _md_sections(text):
    parts = []
    for line in text.replace("\r\n", "\n").split("\n"):
        if re.match("#{1,6}\\s", line) or not parts:
            parts.append(line)
        else:
            parts[-1] += "\n" + line
    return [part.strip() for part in parts if part.strip()]


def mqm_units(ctx):
    result = []
    for stem, source, delivered in (("letter", SRC_LETTER, LETTER), ("plan", SRC_PLAN, PLAN)):
        source_parts = _doc_sections(formats.docx_blocks(ctx.input(source)))
        try:
            target_parts = _doc_sections(_docx(ctx, delivered))
        except Unreadable:
            target_parts = None
        if target_parts is not None and len(target_parts) == len(source_parts):
            result += [{"id": f"{stem}{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            result.append({"id": delivered, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    english = _md_sections(ctx.input(SRC_FAQ).read_text(encoding="utf-8"))
    try:
        chinese = _md_sections(_md(ctx, FAQ))
    except Unreadable:
        chinese = None
    if chinese is not None and len(chinese) == len(english):
        result += [{"id": f"faq{n:02d}", "source": s, "target": c} for n, (s, c) in enumerate(zip(english, chinese), 1)]
    else:
        result.append({"id": FAQ, "source": "\n".join(english), "target": "\n".join(chinese or [])})
    for stem, source_name, delivered, sheet_name in (("tracker", SRC_TRACKER, TRACKER, "Tracker"), ("log", SRC_LOG, LOG, "RL-02")):
        english = formats.xlsx_cells(ctx.input(source_name)).get(sheet_name, {})
        try:
            got = _cells(ctx, delivered).get(sheet_name, {})
        except Unreadable:
            got = {}
        for coord, cell in english.items():
            if isinstance(cell["value"], str) and re.search("[A-Za-z]{2}", cell["value"]):
                result.append({"id": f"{stem}-{coord}", "source": cell["value"], "target": _value(got, coord)})
    source = _json(ctx, SRC_PORTAL, source=True)
    try:
        fields = _portal(ctx)
    except Unreadable:
        fields = {}
    for group in ("notices", "tasks"):
        for item in source[group]:
            for field in PORTAL_FIELDS:
                if field in item:
                    key = f"{item['id']}.{field}"
                    result.append({"id": "portal-" + key, "source": item[field], "target": fields.get(key, "")})
    for stem, source_name, delivered in (("deck", SRC_DECK, DECK), ("card", SRC_CARD, CARD)):
        english = _slides(ctx, source_name, source=True)
        try:
            got = _slides(ctx, delivered)
        except Unreadable:
            got = []
        for n, slide in enumerate(english, 1):
            target = got[n - 1] if n <= len(got) else {"boxes": {}, "notes": ""}
            boxes = {name: text for name, text in slide["boxes"].items() if name != "PrintNote"}
            result.append({"id": f"{stem}{n:02d}", "source": "\n".join(boxes.values()) + "\n" + slide["notes"],
                           "target": "\n".join(target["boxes"].values()) + "\n" + target["notes"] if target["boxes"] or target["notes"] else ""})
    return result
