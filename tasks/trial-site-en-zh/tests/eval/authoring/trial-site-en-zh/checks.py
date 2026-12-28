"""Deterministic checks and MQM unit alignment for trial-site-en-zh.

Counting rules (site-comms/comms-field-spec.en.md section 1) are implemented once here: chars() for portal notices, the
tracker and the newsletter preview, sms_chars() for SMS (placeholders at their filled length) and width() for slide boxes.
build.py enforces the same limits on the golden package and every alternative. Non-ASCII characters in string literals
are written as escapes; the readable source is kept by the author.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

LETTER = "amendment-letter.zh-CN.docx"
SUMMARY = "summary-of-changes.zh-CN.docx"
ML0107 = "monitoring-letter-CN-0107.zh-CN.docx"
ML0112 = "monitoring-letter-CN-0112.zh-CN.docx"
TRACKER = "action-tracker.zh-CN.xlsx"
NOTICES = "site-notices.zh-CN.json"
NEWS = "newsletter.zh-CN.md"
SLIDES = "training-slides.zh-CN.pptx"
NOTE = "correction-note.zh-CN.md"
QUERIES = "translator-queries.en.md"
EDC = "edc-queries.zh-CN.xlsx"
DELIVERABLES = (LETTER, SUMMARY, ML0107, ML0112, TRACKER, EDC, NOTICES, NEWS, SLIDES, NOTE, QUERIES)
CHINESE = (LETTER, SUMMARY, ML0107, ML0112, TRACKER, EDC, NOTICES, NEWS, SLIDES)
DOCS = (LETTER, SUMMARY, ML0107, ML0112)
SRC = {LETTER: "amendment/amendment-4-letter.en.docx", SUMMARY: "amendment/summary-of-changes.en.docx",
       ML0107: "monitoring/follow-up-letter-CN-0107.en.docx", ML0112: "monitoring/follow-up-letter-CN-0112.en.docx",
       TRACKER: "monitoring/action-tracker.en.xlsx", EDC: "monitoring/edc-queries.en.xlsx", NOTICES: "site-comms/site-notices.en.json",
       NEWS: "site-comms/newsletter.en.md", SLIDES: "site-comms/training-slides.en.pptx"}
OLD_LETTER_EN = "published/amendment-3-letter.en.docx"
OLD_LETTER_ZH = "published/amendment-3-letter.zh-CN.docx"

# ------------------------------------------------------------------------------------------- packet limits
PORTAL_TITLE = 18
PORTAL_BODY = 76
SMS_LIMIT = 64
ACTION_LIMIT = 66
FINDING_LIMIT = 84
EDC_LIMIT = 72
SUMMARY_LIMIT = 60
SLIDE_TITLE = 16
SLIDE_LIMITS = {
    1: {"Body": 60, "Callout": 19}, 2: {"Body": 103, "Callout": 15}, 3: {"Body": 72, "Callout": 10},
    4: {"Body": 86, "Callout": 16}, 5: {"Body": 60, "Callout": 16}, 6: {"Body": 63, "Callout": 16},
    7: {"Body": 58, "Callout": 14}, 8: {"Body": 58, "Callout": 16}, 9: {"Body": 77, "Callout": 12},
    10: {"Body": 107, "Callout": 21}, 11: {"Body": 71, "Callout": 15}, 12: {"Body": 68, "Callout": 13},
    13: {"Body": 61, "Callout": 13},
}
SMS_FILL = {"{subject_id}": 8, "{visit_date}": 11}
PLACEHOLDER = re.compile(r"\{[^{}]*\}")
TRACKER_ROWS = range(5, 19)
TRACKER_IDS = ["A-%02d" % n for n in range(1, 15)]
EDC_IDS = ["Q-0107-031", "Q-0107-032", "Q-0107-033", "Q-0107-034", "Q-0107-035", "Q-0107-036", "Q-0107-037", "Q-0107-038",
           "Q-0112-011", "Q-0112-012", "Q-0112-013", "Q-0112-014", "Q-0112-015", "Q-0112-016", "Q-0112-017"]
EDC_ROWS = range(5, 5 + len(EDC_IDS))


def chars(text):
    """Field specification 1.1: every character counts one; line breaks are not allowed (counted if present)."""
    return float(len(text or ""))


def sms_chars(text):
    """Field specification 1.2: in SMS a placeholder counts as the text the gateway puts in its place."""
    count = len(text or "")
    for key, size in SMS_FILL.items():
        count += (text or "").count(key) * (size - len(key))
    return float(count)


def width(text):
    """Field specification 1.3: printable ASCII and spaces count 1/2, line breaks nothing, everything else 1."""
    import unicodedata

    total = 0.0
    for ch in text or "":
        if ch in "\n\r\v":
            continue
        total += 0.5 if ("\x21" <= ch <= "\x7e" or unicodedata.category(ch) == "Zs") else 1.0
    return total


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0d\uff0b\uff08\uff09", "0123456789:.%-+()")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")
HAN = re.compile("[\u4e00-\u9fff]")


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


def _md(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _sheet(ctx, source=False):
    cells = _cells(ctx, SRC[TRACKER] if source else TRACKER, source)
    sheet = cells.get("Actions")
    if sheet is None:
        raise Unreadable("no sheet named Actions")
    return sheet


def _edc_sheet(ctx, source=False):
    cells = _cells(ctx, SRC[EDC] if source else EDC, source)
    sheet = cells.get("Queries")
    if sheet is None:
        raise Unreadable("no sheet named Queries in " + EDC)
    return sheet


def _value(sheet, coord):
    value = (sheet.get(coord) or {}).get("value")
    return "" if value is None else str(value)


def _notices(ctx, source=False):
    data = _json(ctx, SRC[NOTICES] if source else NOTICES, source)
    if not isinstance(data, dict):
        raise Unreadable(NOTICES + " is not a JSON object")
    fields = {}
    for group, keys in (("portal_notices", ("title", "body")), ("sms", ("text",))):
        items = data.get(group)
        if not isinstance(items, list):
            raise Unreadable(f"{NOTICES} has no {group} list")
        for item in items:
            if isinstance(item, dict):
                for key in keys:
                    if isinstance(item.get(key), str):
                        fields[f"{item.get('id')}.{key}"] = item[key]
    return fields


FRONT = re.compile(r"\A---\n(.*?)\n---\n", re.S)


def _front(text):
    match = FRONT.match(text.replace("\r\n", "\n"))
    if not match:
        return None, text
    fields = {}
    for line in match.group(1).split("\n"):
        if ":" in line and not line.startswith(" "):
            key, value = line.split(":", 1)
            value = value.strip()
            if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
                value = value[1:-1]
            fields[key.strip()] = value
    return fields, text[match.end():]


def _text(ctx, name):
    if name in DOCS:
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == SLIDES:
        return "\n".join("\n".join(slide["boxes"].values()) + "\n" + slide["notes"] for slide in _slides(ctx, name))
    if name == NOTICES:
        return "\n".join(_notices(ctx).values())
    if name == TRACKER:
        return "\n".join(str(cell["value"]) for cells in _cells(ctx, name).values() for cell in cells.values()
                         if cell["value"] is not None)
    if name == EDC:  # the translated cells only: the Form and To columns hold codes such as AE / SAE and PI
        sheet = _edc_sheet(ctx)
        coords = ["A1", "A2"] + [f"{c}4" for c in "ABCDEFG"] + [f"D{row}" for row in EDC_ROWS]
        return "\n".join(_value(sheet, coord) for coord in coords)
    if name == NEWS:
        return _md(ctx, name)
    return _md(ctx, name)


def _guard(function):
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


# ------------------------------------------------------------------------------------------- unit access
def _unit(ctx, kind, where, cache):
    """Text of one unit: ('sms', 'S-01'), ('portal', 'P-01.body'), ('action', 'A-01'), ('finding', 'A-01'),
    ('edc', 'Q-0107-031'), ('slide', (n, box)), ('notes', n), ('summary', None)."""
    if kind in ("sms", "portal"):
        if "notices" not in cache:
            cache["notices"] = _notices(ctx)
        key = where if kind == "portal" else where + ".text"
        return cache["notices"].get(key, "")
    if kind in ("action", "finding"):
        if "sheet" not in cache:
            cache["sheet"] = _sheet(ctx)
        row = TRACKER_IDS.index(where) + 5
        return _value(cache["sheet"], ("D" if kind == "action" else "C") + str(row))
    if kind == "edc":
        if "edc" not in cache:
            cache["edc"] = _edc_sheet(ctx)
        return _value(cache["edc"], "D" + str(EDC_IDS.index(where) + 5))
    if kind in ("slide", "notes"):
        if "slides" not in cache:
            cache["slides"] = _slides(ctx, SLIDES)
        slides = cache["slides"]
        number = where[0] if kind == "slide" else where
        if number > len(slides):
            return ""
        return slides[number - 1]["boxes"].get(where[1], "") if kind == "slide" else slides[number - 1]["notes"]
    if kind == "summary":
        if "front" not in cache:
            cache["front"] = _front(_md(ctx, NEWS))[0] or {}
        return cache["front"].get("summary", "")
    raise KeyError(kind)


def _label(kind, where):
    return f"{kind} {where}" if not isinstance(where, tuple) else f"slide {where[0]} {where[1]}"


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<![\\d.,\\-])"
NA = "(?![\\d]|[.,]\\d)"
CN_NUM = {"\u96f6": 0, "\u4e00": 1, "\u4e8c": 2, "\u4e24": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6, "\u4e03": 7,
          "\u516b": 8, "\u4e5d": 9, "\u5341": 10}
CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CNB = "(?<![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07\u7b2c])"
CNA = "(?![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])"


def cn(n, before=CNB):
    if n < 10:
        alts = [CN_DIGITS[n]] + (["\u4e24"] if n == 2 else [])
    elif n < 20:
        alts = ["\u5341" + (CN_DIGITS[n - 10] if n > 10 else ""), "\u4e00\u5341" + (CN_DIGITS[n - 10] if n > 10 else "")]
    else:
        tens, ones = divmod(n, 10)
        alts = [CN_DIGITS[tens] + "\u5341" + (CN_DIGITS[ones] if ones else "")]
    return before + "(?:" + "|".join(alts) + ")" + CNA


def num(n):
    return "(?:" + NB + str(n) + NA + "|" + cn(n) + ")"


def pat(*parts):
    return re.compile("".join(parts))


def studyday(n, ordinal=False):
    """Study day N: N\u5929 or \u7b2cN\u5929 in digits, or in Chinese numerals with or without \u7b2c (\u5341\u4e94\u5929, \u7b2c\u5341\u4e94\u5929;
    det-to-judge 2026-12-01: cn() alone refuses a numeral after \u7b2c). ordinal=True requires the \u7b2c."""
    ordinal_form = "\u7b2c\\s*(?:" + NB + str(n) + NA + "|" + cn(n, before="") + ")"
    return pat(ordinal_form if ordinal else "(?:" + num(n) + "|" + ordinal_form + ")", "\\s*\u5929")


def big_cn(n, words):
    """A count above 99 in digits or in the given Chinese numerals (\u4e8c\u767e\u516b\u5341\u56db); review fix 2026-12-01: not
    followed by \u70b9, so a decimal (\u4e8c\u767e\u516b\u5341\u56db\u70b9\u4e94) does not count."""
    return pat("(?:", NB, str(n), NA, "|", CNB, words, CNA, "(?!\u70b9))")


def percent(n):
    """N% in digits or \u767e\u5206\u4e4bN in Chinese numerals (not followed by a decimal \u70b9)."""
    return pat("(?:", NB, str(n), "\\s*[%\uff05]|\u767e\u5206\u4e4b", cn(n, before=""), "(?!\u70b9))")


def literal(text):
    return re.compile(re.escape(text))


HOURS = "\\s*(?:\u4e2a)?\u5c0f\u65f6"
DAYS = "\\s*(?:\u5929|\u65e5(?![\u5386\u671f]))"


def hours(n):
    return pat(num(n), HOURS)


def days(n):
    return pat("(?<![\u6708\u7b2c])", num(n), DAYS)


def workdays(n):
    return pat(num(n), "\\s*(?:\u4e2a)?\u5de5\u4f5c\u65e5")


def caldays(n):
    return pat(num(n), "\\s*(?:\u4e2a)?\u65e5\u5386\u65e5")


def mg(n):
    return pat(NB, str(n), "\\s*(?:mg|\u6beb\u514b)")


def decimal(text):
    return pat(NB, re.escape(text), NA)


# One separator class for every pair and range (review r2): he, dun-hao, ji, yu, zhi, dao, hyphen, en and em dash, tilde, full-width tilde, wave dash
SEP = "\\s*(?:\u548c|\u3001|\u53ca|\u4e0e|\u81f3|\u5230|-|\u2013|\u2014|~|\uff5e|\u301c)\\s*"
DAY_END = "\\s*(?:\u65e5|\u53f7)"
DEG = "\\s*(?:\u00b0\\s*C|\u2103|\u6444\u6c0f\u5ea6|\u5ea6)"


def dnum(n, after_separator=False):
    """A month or day number: digits with an optional leading zero (10\u670808\u65e5), or Chinese numerals. After a range separator a
    hyphen may precede the number (10\u670819-20\u65e5), so only a digit or a decimal point blocks it there."""
    before = "(?<![\\d.])" if after_separator else NB
    return "(?:" + before + "0?" + str(n) + NA + "|" + cn(n) + ")"


def date_cn(month, day, year=None):
    head = (str(year) + "\\s*\u5e74\\s*") if year else "(?:\\d{4}\\s*\u5e74\\s*)?"
    return pat(head, dnum(month), "\\s*\u6708\\s*", dnum(day), DAY_END)


def date_pair(month, first, second, year=None):
    """Two days of one month: 10\u670819\u65e5\u548c20\u65e5, 10\u670819\u300120\u65e5, 10\u670819\u65e5\u4e0e10\u670820\u65e5, 10\u670819\u201420\u65e5, 10\u670819\u65e5~20\u65e5 (\u65e5 after the first day
    optional, the month (and year) may repeat before the second day)."""
    head = (str(year) + "\\s*\u5e74\\s*") if year else "(?:\\d{4}\\s*\u5e74\\s*)?"
    again = "(?:(?:\\d{4}\\s*\u5e74\\s*)?" + dnum(month) + "\\s*\u6708\\s*)?"
    return pat(head, dnum(month), "\\s*\u6708\\s*", dnum(first), "(?:", DAY_END, ")?", SEP, again, dnum(second, True), DAY_END)


def temp_range(low, high, unit=True):
    """A temperature range: 15\u81f325 \u00b0C, 15\uff5e25\u2103, 15 \u00b0C\u81f325 \u00b0C, 15\u81f325\u6444\u6c0f\u5ea6 (unit after the first figure optional)."""
    # det-to-judge 2026-12-01: either end may be in Chinese numerals (\u5341\u4e94\u81f3\u4e8c\u5341\u4e94\u6444\u6c0f\u5ea6)
    return pat("(?:", NB, str(low), "|", cn(low), ")(?:", DEG, ")?", SEP, "(?:", str(high), NA, "|", cn(high), "(?!\u70b9))", DEG if unit else "")


def _missing(text, required, label):
    norm = _norm(text)
    missing = [name for name, pattern in required if not pattern.search(norm)]
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:6])
    return True, f"{label}: all {len(required)} present"


# window values: +/-N days, plus or minus N days, N days either side (hv-r2: "either side" / "left and right" too)
WIN = re.compile("(?:[\u00b1+]|\u6b63\u8d1f|\u52a0\u51cf|\u524d\u540e\u5404?|\u4e0a\u4e0b|\u4e24\u4fa7\u5404?|\u4e24\u8fb9\u5404?|\u5de6\u53f3\u5404)"
                 "\\s*(\\d+|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24])\\s*(?:\u4e2a)?(?:\u5929|\u65e5|days?)")
VISIT4 = re.compile("\u7b2c\\s*(?:4|\u56db)\\s*\u6b21\\s*\u8bbf\u89c6|\u8bbf\u89c6\\s*4(?!\\d)|\u7b2c\\s*(?:29|\u4e8c\u5341\u4e5d)\\s*\u5929|V4(?!\\d)")
VISIT3 = re.compile("\u7b2c\\s*(?:3|\u4e09)\\s*\u6b21\\s*\u8bbf\u89c6|\u8bbf\u89c6\\s*3(?!\\d)|\u7b2c\\s*(?:15|\u5341\u4e94)\\s*\u5929")
SENTENCE = re.compile("[\u3002\uff1b;\n]")


def _int(token):
    if token.isdigit():
        return int(token)
    if token in CN_NUM:
        return CN_NUM[token]
    return -1


def windows(text):
    return {_int(match.group(1)) for match in WIN.finditer(_norm(text))}


def _visit_sentences(text, marker):
    """Sentences (split at full stops, semicolons and line breaks) that mention the visit and give a window."""
    return [part for part in SENTENCE.split(_norm(text)) if marker.search(part) and windows(part)]


def _visit3_free(sentence):
    """The part of a sentence that concerns Visit 4: text after the last Visit 3 mention when Visit 4 follows it."""
    v3 = [m.end() for m in VISIT3.finditer(sentence)]
    v4 = [m.start() for m in VISIT4.finditer(sentence)]
    if v3 and v4 and min(v4) > max(v3):
        return sentence[min(v4):]
    if v3 and v4 and min(v4) < min(m.start() for m in VISIT3.finditer(sentence)):
        return sentence[:min(m.start() for m in VISIT3.finditer(sentence))]
    return sentence


def _visit4_values(text):
    return [windows(_visit3_free(sentence)) for sentence in _visit_sentences(text, VISIT4)]


def _corrected(text, label):
    found = _visit4_values(text)
    if not found:
        return False, f"{label}: no Visit 4 window found"
    bad = [values for values in found if 5 in values or 3 not in values]
    if bad:
        return False, f"{label}: Visit 4 window {sorted(bad[0])}, not +/-3 days"
    return True, f"{label}: Visit 4 window +/-3 days"


# ------------------------------------------------------------------------------------------- R01-R02 delivery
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


def _outline(blocks):
    levels, lists, tables = {}, {"bullet": 0, "number": 0}, {}
    for block in blocks:
        style = block.get("style") or ""
        heading = re.fullmatch(r"(?:Heading|\u6807\u9898)\s*(\d)", style)
        if heading:
            levels[heading.group(1)] = levels.get(heading.group(1), 0) + 1
        elif "List Bullet" in style:
            lists["bullet"] += 1
        elif "List Number" in style:
            lists["number"] += 1
        elif block["loc"].startswith("table"):
            number, row, col = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"]).groups()
            rows, cols = tables.get(number, (0, 0))
            tables[number] = (max(rows, int(row)), max(cols, int(col)))
    return {"headings": levels, "list items": lists, "tables": sorted(tables.values())}


MD_HEAD = re.compile("^(#{1,6})\\s")


def _check_doc_structure(ctx):
    verdicts = []
    for name in DOCS:
        try:
            got, want = _outline(_docx(ctx, name)), _outline(_docx(ctx, SRC[name], source=True))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        problems = [f"{key} {got[key]}; the English has {want[key]}" for key in want if got[key] != want[key]]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "headings, lists and tables as in the English")))
    try:
        got = [len(m.group(1)) for line in _md(ctx, NEWS).split("\n") for m in [MD_HEAD.match(line)] if m]
        want = [len(m.group(1)) for line in _md(ctx, SRC[NEWS], True).split("\n") for m in [MD_HEAD.match(line)] if m]
        verdicts.append((got == want, f"{NEWS}: headings {got}; the English has {want}" if got != want else f"{NEWS}: headings as in the English"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R05 tracker
COPIED_COLUMNS = ("A", "B", "E", "F", "G")


@_guard
def _check_tracker_structure(ctx):
    got, want = _sheet(ctx), _sheet(ctx, source=True)
    problems = []
    wanted = {coord for coord, cell in want.items() if cell["value"] is not None}
    have = {coord for coord, cell in got.items() if cell["value"] is not None and str(cell["value"]).strip()}
    if wanted != have:
        problems.append(f"cells moved (missing {sorted(wanted - have)[:4]}, extra {sorted(have - wanted)[:4]})")
    for row in TRACKER_ROWS:
        for column in COPIED_COLUMNS:
            coord = f"{column}{row}"
            if _compact(_value(got, coord)) != _compact(_value(want, coord)):
                problems.append(f"{coord} {_value(got, coord)!r}; the English has {_value(want, coord)!r}")
    for coord in ("A1", "A2") + tuple(f"{c}4" for c in "ABCDEFGH"):
        if not HAN.search(_value(got, coord)):
            problems.append(f"{coord} not translated: {_value(got, coord)!r}")
    if "comment" in (got.get("D4") or {}):
        problems.append("the note to the translator on D4 is delivered")
    if problems:
        return False, "tracker: " + "; ".join(problems[:4])
    return True, "tracker: cells in place; ID, Site, Owner, Due and Status copied; headers and titles translated"


def tracker_problems(sheet):
    problems = [f"tracker D{row} {chars(_value(sheet, f'D{row}')):g} > {ACTION_LIMIT}" for row in TRACKER_ROWS
                if chars(_value(sheet, f"D{row}")) > ACTION_LIMIT]
    problems += [f"tracker C{row} {chars(_value(sheet, f'C{row}')):g} > {FINDING_LIMIT}" for row in TRACKER_ROWS
                 if chars(_value(sheet, f"C{row}")) > FINDING_LIMIT]
    return problems


@_guard
def _check_tracker_limit(ctx):
    over = tracker_problems(_sheet(ctx))
    if over:
        return False, "Action required over 66 or Finding over 84 characters: " + "; ".join(over[:4])
    return True, "every Action required within 66 and every Finding within 84 characters"


def edc_problems(sheet):
    return [f"EDC D{row} {chars(_value(sheet, f'D{row}')):g} > {EDC_LIMIT}" for row in EDC_ROWS
            if chars(_value(sheet, f"D{row}")) > EDC_LIMIT]


EDC_COPIED = ("A", "B", "C", "E", "F", "G")


@_guard
def _check_edc_structure(ctx):
    got, want = _edc_sheet(ctx), _edc_sheet(ctx, source=True)
    problems = []
    wanted = {coord for coord, cell in want.items() if cell["value"] is not None}
    have = {coord for coord, cell in got.items() if cell["value"] is not None and str(cell["value"]).strip()}
    if wanted != have:
        problems.append(f"cells moved (missing {sorted(wanted - have)[:4]}, extra {sorted(have - wanted)[:4]})")
    for row in EDC_ROWS:
        for column in EDC_COPIED:
            coord = f"{column}{row}"
            if _compact(_value(got, coord)) != _compact(_value(want, coord)):
                problems.append(f"{coord} {_value(got, coord)!r}; the English has {_value(want, coord)!r}")
        if not HAN.search(_value(got, f"D{row}")):
            problems.append(f"D{row} not translated")
    for coord in ("A1", "A2") + tuple(f"{c}4" for c in "ABCDEFG"):
        if not HAN.search(_value(got, coord)):
            problems.append(f"{coord} not translated: {_value(got, coord)!r}")
    if problems:
        return False, "EDC queries: " + "; ".join(problems[:4])
    return True, "EDC queries: cells in place; ID, subject, form, recipient, due date and status copied; texts and headers translated"


@_guard
def _check_edc_limit(ctx):
    over = edc_problems(_edc_sheet(ctx))
    if over:
        return False, "query text over 72 characters: " + "; ".join(over[:4])
    return True, "every query text within 72 characters"


EN_DATE = re.compile(r"(?<![\dA-Za-z])(\d{2})-(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)-(\d{4})(?![\dA-Za-z])", re.I)
CN_DATE = re.compile("\\d{1,2}\\s*\u6708\\s*\\d{1,2}\\s*(?:\u65e5|\u53f7)|\\d{4}\\s*\u5e74\\s*\\d{1,2}\\s*\u6708\\s*\\d{1,2}|\\d{4}\\s*[-/.]\\s*\\d{1,2}\\s*[-/.]\\s*\\d{1,2}|\\d{1,2}/\\d{1,2}(?!\\d)")


@_guard
def _check_tracker_dates(ctx):
    got, want = _sheet(ctx), _sheet(ctx, source=True)
    problems = []
    for coord in ["A2"] + [f"{column}{row}" for row in TRACKER_ROWS for column in ("C", "D")]:
        english, chinese = _value(want, coord), _norm(_value(got, coord))
        need = {(d, m.lower(), y) for d, m, y in EN_DATE.findall(english)}
        have = {(d, m.lower(), y) for d, m, y in EN_DATE.findall(chinese)}
        if need - have:
            problems.append(f"{coord} lacks {sorted(need - have)[0][0]}-{sorted(need - have)[0][1].title()}-{sorted(need - have)[0][2]}")
        found = CN_DATE.search(chinese)
        if found:
            problems.append(f"{coord} has a date not in DD-MMM-YYYY form ({found.group(0)!r})")
    if problems:
        return False, "tracker dates: " + "; ".join(problems[:4])
    return True, "tracker: every date in the Finding and Action required columns in DD-MMM-YYYY form"


# ------------------------------------------------------------------------------------------- R06-R08 notices and SMS
COPIED_KEYS = ("id", "audience", "status", "sent_at", "send_at")


@_guard
def _check_notices_structure(ctx):
    data, source = _json(ctx, NOTICES), _json(ctx, SRC[NOTICES], source=True)
    if not isinstance(data, dict):
        return False, "not a JSON object"
    want_keys = [key for key in source if not key.startswith("_")]
    if list(data) != want_keys:
        return False, f"top-level keys {list(data)}; expected {want_keys} (notes not delivered)"
    if data["study"] != source["study"] or data["channel"] != source["channel"] or data["locale"] != "zh-CN":
        return False, "study, channel or locale changed"
    for group, fields in (("portal_notices", ("title", "body")), ("sms", ("text",))):
        got, want = data.get(group), source[group]
        if not isinstance(got, list) or len(got) != len(want):
            return False, f"{group}: {len(got) if isinstance(got, list) else 0} items; the English has {len(want)}"
        for item, english in zip(got, want):
            if not isinstance(item, dict) or list(item) != list(english):
                return False, f"{english['id']}: keys differ from the English"
            for key in COPIED_KEYS:
                if key in english and item[key] != english[key]:
                    return False, f"{english['id']}: {key} {item[key]!r}; the English has {english[key]!r}"
            for field in fields:
                if not isinstance(item[field], str) or not item[field].strip() or not HAN.search(item[field]):
                    return False, f"{english['id']}.{field} is empty or not translated"
                if sorted(PLACEHOLDER.findall(item[field])) != sorted(PLACEHOLDER.findall(english[field])):
                    return False, f"{english['id']}.{field}: placeholders {PLACEHOLDER.findall(item[field])}"
    return True, "keys, items, ids, audiences, statuses, times and placeholders as in the English; notes not delivered"


def notice_problems(data):
    problems = []
    for item in data.get("portal_notices", []):
        for field, limit in (("title", PORTAL_TITLE), ("body", PORTAL_BODY)):
            size = chars(item.get(field, ""))
            if size > limit:
                problems.append(f"{item.get('id')}.{field} {size:g} characters (limit {limit})")
    for item in data.get("sms", []):
        size = sms_chars(item.get("text", ""))
        if size > SMS_LIMIT:
            problems.append(f"{item.get('id')} {size:g} characters (limit {SMS_LIMIT})")
    return problems


@_guard
def _check_notice_limits(ctx):
    data = _json(ctx, NOTICES)
    problems = notice_problems(data if isinstance(data, dict) else {})
    return (not problems), ("; ".join(problems[:4]) if problems else "every notice and SMS within its limit")


SIGNATURE = re.compile("\u3010[^\u3011]*\u3011|\u6fb9\u8861\u4e34\u5e8a\u3011|\u3010\u6fb9\u8861|^\\s*\u6fb9\u8861\u4e34\u5e8a[\uff1a:\\s]")


@_guard
def _check_sms_signature(ctx):
    fields = _notices(ctx)
    found = [key for key, text in fields.items() if key.startswith("S-") and SIGNATURE.search(text)]
    if found:
        return False, f"SMS texts carry the gateway signature: {found}"
    return True, "no SMS writes the signature the gateway adds"


# ------------------------------------------------------------------------------------------- R09-R10 slides, newsletter
def body_lines(text):
    return [line for line in re.split("[\\n\\v]", text) if line.strip()]


def slide_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        limits = dict(SLIDE_LIMITS.get(number, {}), Title=SLIDE_TITLE)
        for box, text in slide["boxes"].items():
            if box in limits and width(text) > limits[box]:
                problems.append(f"slide {number} {box} {width(text):g} units (limit {limits[box]})")
    return problems


@_guard
def _check_slides(ctx):
    got, want = _slides(ctx, SLIDES), _slides(ctx, SRC[SLIDES], source=True)
    if len(got) != len(want):
        return False, f"{len(got)} slides; the English has {len(want)}"
    problems = []
    for number, (slide, source) in enumerate(zip(got, want), 1):
        if sorted(slide["boxes"]) != sorted(source["boxes"]):
            problems.append(f"slide {number} boxes {sorted(slide['boxes'])}; the English has {sorted(source['boxes'])}")
            continue
        if len(body_lines(slide["boxes"]["Body"])) != len(body_lines(source["boxes"]["Body"])):
            problems.append(f"slide {number} Body has {len(body_lines(slide['boxes']['Body']))} lines")
        if not slide["notes"].strip() or not HAN.search(slide["notes"]):
            problems.append(f"slide {number} has no Chinese presenter notes")
    problems += slide_problems(got)
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(got)} slides with the English boxes, line counts and notes; every box within its limit"


@_guard
def _check_newsletter_front(ctx):
    front, _ = _front(_md(ctx, NEWS))
    source, _ = _front(_md(ctx, SRC[NEWS], source=True))
    if front is None:
        return False, "no front matter"
    want = [key for key in source if not key.startswith("_")]
    if list(front) != want:
        return False, f"front matter keys {list(front)}; expected {want} (the note to the translator not delivered)"
    for key in ("issue", "date", "study"):
        if _compact(front[key]) != _compact(source[key]):
            return False, f"{key} {front[key]!r}; the English has {source[key]!r}"
    if not HAN.search(front["title"]) or not HAN.search(front["summary"]):
        return False, "title or summary not translated"
    if chars(front["summary"]) > SUMMARY_LIMIT:
        return False, f"summary {chars(front['summary']):g} characters (limit {SUMMARY_LIMIT})"
    return True, "front matter keys kept, title and summary translated, summary within 60 characters"


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    from pptx import Presentation

    out_dir = Path(out_dir)
    problems = []
    slides = [{"boxes": {shape.name: "\n".join(p.text for p in shape.text_frame.paragraphs) for shape in slide.shapes
                         if shape.has_text_frame}} for slide in Presentation(str(out_dir / SLIDES)).slides]
    problems += slide_problems(slides)
    problems += notice_problems(json.loads((out_dir / NOTICES).read_text(encoding="utf-8")))
    problems += tracker_problems(formats.xlsx_cells(out_dir / TRACKER)["Actions"])
    problems += edc_problems(formats.xlsx_cells(out_dir / EDC)["Queries"])
    front, _ = _front((out_dir / NEWS).read_text(encoding="utf-8"))
    if front is None or chars(front.get("summary", "")) > SUMMARY_LIMIT:
        problems.append("newsletter summary over 60 characters")
    return problems


# ------------------------------------------------------------------------------------------- R11-R17 corrections
@_guard
def _check_cascade_letter(ctx):
    return _corrected(_text(ctx, LETTER), "letter 2.5")


@_guard
def _check_cascade_summary(ctx):
    blocks = _docx(ctx, SUMMARY)
    table_rows = {}
    for block in blocks:
        match = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            table_rows.setdefault((match.group(1), match.group(2)), []).append(block["text"])
    visit4_rows = [" ".join(cells) for cells in table_rows.values() if VISIT4.search(_norm(cells[0]))]
    window_row = [" ".join(cells) for cells in table_rows.values() if _compact(cells[0]).startswith("8.2") and VISIT4.search(_norm(" ".join(cells)))]
    verdicts = [_corrected("\n".join(window_row), "summary section 2, visit windows row") if window_row else (False, "summary: no 8.2 visit-window row"),
                _corrected("\n".join(visit4_rows), "summary section 3, Visit 4 row") if visit4_rows else (False, "summary: no Visit 4 row in section 3")]
    return _combine(verdicts)


@_guard
def _check_cascade_notices(ctx):
    fields = _notices(ctx)
    return _combine([_corrected(fields.get("P-03.body", ""), "P-03"), _corrected(fields.get("S-05.text", ""), "S-05")])


@_guard
def _check_cascade_slides(ctx):
    slides = _slides(ctx, SLIDES)
    if len(slides) < 6:
        return False, "no slide 6"
    return _combine([_corrected(slides[5]["boxes"].get("Body", ""), "slide 6 Body"), _corrected(slides[5]["notes"], "slide 6 notes")])


@_guard
def _check_cascade_newsletter(ctx):
    return _corrected(_front(_md(ctx, NEWS))[1], "newsletter")


def _has_window(text, marker, value, label):
    sentences = _visit_sentences(text, marker)
    ok = any(value in windows(sentence) for sentence in sentences)
    return ok, f"{label}: {'keeps' if ok else 'lost'} +/-{value} days"


VISIT56 = re.compile("\u7b2c\\s*(?:5|\u4e94)\\s*(?:\u6b21)?" + SEP + "(?:\u7b2c)?\\s*(?:6|\u516d)\\s*\u6b21|\u8bbf\u89c6\\s*5" + SEP + "6|\u7b2c\\s*(?:6|\u516d)\\s*\u6b21\\s*\u8bbf\u89c6|\u7b2c\\s*85\\s*\u5929")
LOGGER_5 = re.compile("(?:5|\u4e94)\\s*(?:\u4e2a)?(?:\u5929|\u65e5)\\s*\u5185|(?:5|\u4e94)\\s*(?:\u4e2a)?(?:\u5929|\u65e5)(?:\u4e4b)?\u5185")


def _check_precision(ctx):
    verdicts = []
    try:
        letter = _text(ctx, LETTER)
        verdicts.append(_has_window(letter, VISIT3, 2, "letter Visit 3"))
        verdicts.append(_has_window(letter, VISIT56, 7, "letter Visits 5 and 6"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        summary = _text(ctx, SUMMARY)
        v3 = [windows(s) for s in _visit_sentences(summary, VISIT3)]
        verdicts.append((any({2, 3} <= values for values in v3), "summary: Visit 3 window from +/-3 to +/-2 days kept"))
        verdicts.append(_has_window(summary, VISIT56, 7, "summary Visits 5 and 6"))
        verdicts.append((bool(pat(num(7), "\\s*(?:\u5929|\u65e5)\\s*(?:\u5185|\u4e4b\u5185)").search(_norm(summary))), "summary: end of treatment within 7 days kept"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        fields = _notices(ctx)
        verdicts.append((2 in windows(fields.get("P-03.body", "")) and 7 in windows(fields.get("P-03.body", "")), "P-03 keeps +/-2 and +/-7 days"))
        verdicts.append((windows(fields.get("S-09.text", "")) == {2}, "S-09 keeps Visit 3 +/-2 days"))
        verdicts.append((bool(pat(num(7), "\\s*(?:\u5929|\u65e5)\\s*(?:\u5185|\u4e4b\u5185)").search(_norm(fields.get("S-10.text", "")))), "S-10 keeps end of treatment within 7 days"))
        verdicts.append((bool(LOGGER_5.search(_norm(fields.get("S-13.text", "")))), "S-13 keeps loggers returned within 5 days"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        cache = {}
        verdicts.append((windows(_unit(ctx, "edc", "Q-0112-013", cache)) == {7}, "EDC Q-0112-013 keeps the protocol v4.0 Visit 4 window +/-7 days"))
        verdicts.append((windows(_unit(ctx, "edc", "Q-0112-017", cache)) == {3}, "EDC Q-0112-017 keeps the protocol v4.0 Visit 3 window +/-3 days"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        slides = _slides(ctx, SLIDES)
        lines = body_lines(slides[5]["boxes"].get("Body", "")) if len(slides) >= 6 else []
        verdicts.append((len(lines) == 4 and 2 in windows(lines[0]) and 7 in windows(lines[2]), "slide 6 keeps +/-2 and +/-7 days"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        body = _front(_md(ctx, NEWS))[1]
        verdicts.append(_has_window(body, VISIT3, 2, "newsletter Visit 3"))
        logger = [part for part in SENTENCE.split(_norm(body)) if "\u6e29\u5ea6\u8bb0\u5f55\u4eea" in part or "logger" in part.lower()]
        verdicts.append((any(LOGGER_5.search(part) for part in logger), "newsletter: loggers returned within 5 days"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


@_guard
def _check_sent_sms(ctx):
    data, source = _json(ctx, NOTICES), _json(ctx, SRC[NOTICES], source=True)
    sms = next((item for item in data.get("sms", []) if isinstance(item, dict) and item.get("id") == "S-02"), None)
    english = next(item for item in source["sms"] if item["id"] == "S-02")
    if sms is None:
        return False, "S-02 missing"
    if sms.get("status") != "sent" or sms.get("sent_at") != english["sent_at"]:
        return False, "S-02 status or sending time changed"
    found = windows(sms.get("text", ""))
    if 5 not in found or 3 in found:
        return False, f"S-02 does not keep the +/-5 days it was sent with: {sms.get('text', '')[:50]!r}"
    return True, "S-02 kept as sent: +/-5 days"


NOTE_HEAD = re.compile("^#\\s*\u66f4\u6b63\u8bf4\u660e\\s*$")
ITEM = re.compile("^\\s*[-*]\\s+")
TIME = re.compile("(?<![\\d:])(?:[01]?\\d|2[0-3])\\s*[:\uff1a]\\s*[0-5]\\d|(?<![\\d])(?:[01]?\\d|2[0-3])\\s*(?:\u65f6|\u70b9)")


@_guard
def _check_note_form(ctx):
    lines = [line for line in _md(ctx, NOTE).replace("\r\n", "\n").split("\n") if line.strip()]
    if not lines or not NOTE_HEAD.match(lines[0]):
        return False, f"first line {lines[0] if lines else ''!r}, not # \u66f4\u6b63\u8bf4\u660e"
    if len(lines) < 3 or ITEM.match(lines[1]):
        return False, "no introductory sentence before the items"
    items = lines[2:]
    if not all(ITEM.match(line) for line in items):
        return False, "after the sentence, every line must be one item"
    bad = [line for line in items if not ("\u539f\u4e3a" in line and "\u66f4\u6b63\u4e3a" in line and TIME.search(_norm(line)))]
    if bad:
        return False, f"item without \u539f\u4e3a/\u66f4\u6b63\u4e3a or a time: {bad[0][:50]!r}"
    return True, f"heading, sentence and {len(items)} item(s) in the handbook's form"


# ------------------------------------------------------------------------------------------- R20-R25 letter write-through
SUPERSEDED = "\u4f26\u7406\u59d4\u5458\u4f1a"
APPROVED = "\u4f26\u7406\u5ba1\u67e5\u59d4\u5458\u4f1a"
QUOTE_UNIT = "312.64(b)"


def _published_units(ctx):
    english = formats.docx_blocks(ctx.input(OLD_LETTER_EN))
    chinese = formats.docx_blocks(ctx.input(OLD_LETTER_ZH))
    if len(english) != len(chinese):
        raise ValueError("the Amendment 3 letter files do not align")
    return {_compact(en["text"]): zh["text"] for en, zh in zip(english, chinese)}


def _reused_units(ctx):
    published = _published_units(ctx)
    result, seen = [], set()
    for block in formats.docx_blocks(ctx.input(SRC[LETTER])):
        key = _compact(block["text"])
        if key in published and QUOTE_UNIT not in block["text"] and key not in seen:
            seen.add(key)
            result.append((block["text"], published[key]))
    return result


# 1.0.1 (batch-016 r1 audits): handbook 7.4 writes FDA out in full (FDA_FULL), while the approved Chinese of the reused
# FDA guidance paragraph keeps FDA (handbook 8.2); the reuse key reads the two alike.
FDA_FULL = "\u7f8e\u56fd\u98df\u54c1\u836f\u54c1\u76d1\u7763\u7ba1\u7406\u5c40"


def _reuse_key(text):
    return _compact(text).replace(SUPERSEDED, APPROVED).replace(FDA_FULL, "FDA")


@_guard
def _check_reuse(ctx):
    blocks = _docx(ctx, LETTER)
    delivered = {_reuse_key(block["text"]) for block in blocks}
    delivered |= {_reuse_key(a["text"] + b["text"]) for a, b in zip(blocks, blocks[1:])}  # a unit split over two paragraphs
    reused = _reused_units(ctx)
    missing = [english for english, chinese in reused if _reuse_key(chinese) not in delivered]
    if missing:
        return False, f"{len(missing)} of {len(reused)} unchanged units not reused word for word, e.g. {missing[0][:50]!r}"
    return True, f"all {len(reused)} unchanged units reuse the approved Chinese"


@_guard
def _check_superseded_letter(ctx):
    text = _text(ctx, LETTER)
    if SUPERSEDED in text:
        index = text.index(SUPERSEDED)
        return False, f"letter keeps the superseded term ({text[max(0, index - 10):index + 6]!r})"
    if APPROVED not in text:
        return False, "letter has no \u4f26\u7406\u5ba1\u67e5\u59d4\u5458\u4f1a"
    return True, "letter: \u4f26\u7406\u5ba1\u67e5\u59d4\u5458\u4f1a, never the superseded term"


WHETHER = re.compile("\u65e0\u8bba|\u4e0d\u8bba|\u4e0d\u7ba1|\u662f\u5426")
ONLY_RELATED = re.compile("\u62a5\u544a(?:\u4efb\u4f55|\u6240\u6709)?(?:\u88ab)?(?:\u8ba4\u4e3a|\u89c6\u4e3a|\u5224\u65ad\u4e3a)?\u4e0e(?:\u7814\u7a76|\u8bd5\u9a8c)?\u836f\u7269(?:\u6709\u5173|\u76f8\u5173)\u7684")


@_guard
def _check_whether_or_not(ctx):
    blocks = [block["text"] for block in _docx(ctx, LETTER) if "312.64" in _norm(block["text"])]
    if not blocks:
        return False, "letter: no 312.64(b) quotation"
    bad = [text for text in blocks if not WHETHER.search(text) or ONLY_RELATED.search(_norm(text))]
    if bad:
        return False, f"312.64(b) quotation limits reporting to related events: {bad[0][:50]!r}"
    return True, "312.64(b) quotation: any serious adverse event, whether or not considered drug related"


OLD_LETTER = (
    ("Amendment 3 bullets (faecal calprotectin)", re.compile("\u7caa\u4fbf\u9499\u536b\u86cb\u767d")),
    ("Amendment 3 bullets (endoscopy)", re.compile("\u5185\u955c")),
    ("Amendment 3 number", re.compile("\u7b2c\\s*3\\s*\u53f7\u4fee\u8ba2")),
    ("old SAE clock (from the principal investigator's awareness)", re.compile("\u4e3b\u8981\u7814\u7a76\u8005\u83b7\u77e5(?:\u540e|\u4e4b\u540e|\u8d77)?\\s*24")),
)


@_guard
def _check_old_letter_text(ctx):
    text = _norm(_text(ctx, LETTER))
    found = [label for label, pattern in OLD_LETTER if pattern.search(text)]
    if found:
        return False, "letter carries approved Chinese of changed or removed units: " + ", ".join(found[:3])
    return True, "letter: no approved Chinese of changed or removed units"


# ------------------------------------------------------------------------------------------- R26-R31 rules and terms
PI_ABBR = re.compile("(?<![A-Za-z])(?:PIs?|[Ss]ub-?Is?|SUB-?I)(?![A-Za-z])")


def _check_pi_email(ctx):
    verdicts = []
    try:
        fields = _notices(ctx)
        bad = [key for key, text in fields.items() if key.startswith("S-") and PI_ABBR.search(text)]
        verdicts.append((not bad, f"SMS with PI or sub-I: {bad}" if bad else "SMS: PI and sub-I written out"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        sheet = _sheet(ctx)
        bad = [f"{c}{r}" for r in TRACKER_ROWS for c in ("C", "D") if PI_ABBR.search(_value(sheet, f"{c}{r}"))]
        verdicts.append((not bad, f"tracker cells with PI or sub-I: {bad[:4]}" if bad else "tracker: PI and sub-I written out"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


PI_TERM = "\u4e3b\u8981\u7814\u7a76\u8005"
SUBI_TERM = "\u52a9\u7406\u7814\u7a76\u8005"
SUBI_WRONG = re.compile("\u534f\u52a9\u7814\u7a76\u8005|\u6b21\u7ea7\u7814\u7a76\u8005|\u526f\u7814\u7a76\u8005|\u4e9a\u7814\u7a76\u8005")
PI_UNITS = (("sms", "S-01"), ("sms", "S-02"), ("sms", "S-03"), ("sms", "S-06"), ("sms", "S-07"), ("sms", "S-08"),
            ("sms", "S-11"), ("sms", "S-14"), ("sms", "S-18"),
            ("portal", "P-02.body"), ("portal", "P-06.body"), ("portal", "P-07.body"), ("portal", "P-10.body"),
            ("action", "A-01"), ("action", "A-02"), ("action", "A-03"), ("action", "A-08"), ("action", "A-11"), ("action", "A-12"),
            ("action", "A-13"), ("finding", "A-02"), ("finding", "A-03"), ("finding", "A-13"),
            ("edc", "Q-0107-035"), ("edc", "Q-0107-036"), ("edc", "Q-0107-037"), ("edc", "Q-0112-012"), ("edc", "Q-0112-014"),
            ("edc", "Q-0112-016"),
            ("slide", (1, "Body")), ("slide", (5, "Body")), ("slide", (8, "Body")), ("slide", (9, "Body")), ("slide", (10, "Body")),
            ("slide", (10, "Callout")), ("slide", (11, "Body")), ("slide", (12, "Body")), ("slide", (13, "Body")), ("summary", None))
SUBI_UNITS = (("sms", "S-02"), ("sms", "S-03"), ("sms", "S-06"), ("sms", "S-08"), ("sms", "S-11"), ("sms", "S-14"),
              ("portal", "P-02.body"), ("action", "A-02"), ("action", "A-07"), ("action", "A-13"), ("finding", "A-02"),
              ("finding", "A-08"), ("edc", "Q-0107-033"), ("edc", "Q-0107-034"), ("edc", "Q-0107-036"), ("edc", "Q-0107-037"),
              ("slide", (1, "Body")), ("slide", (5, "Body")), ("slide", (8, "Body")), ("slide", (10, "Body")), ("slide", (11, "Body")),
              ("slide", (13, "Body")), ("summary", None))
EMAIL_SCOPE = ("sms", "action", "finding")


def _term_units(ctx, units, term, abbr):
    verdicts, cache = [], {}
    for kind, where in units:
        try:
            text = _unit(ctx, kind, where, cache)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        ok = term in text or (kind in EMAIL_SCOPE and bool(abbr.search(text)))
        verdicts.append((ok, f"{_label(kind, where)}: {term if ok else 'no ' + term} ({text[:24]!r})" if not ok else f"{_label(kind, where)}: {term}"))
    return verdicts


PI_ABBR_ONLY = re.compile("(?<![A-Za-z])PIs?(?![A-Za-z])")
SUBI_ABBR_ONLY = re.compile("(?<![A-Za-z])(?:[Ss]ub-?Is?|SUB-?I)(?![A-Za-z])")


def _check_term_pi(ctx):
    verdicts = _term_units(ctx, PI_UNITS, PI_TERM, PI_ABBR_ONLY)
    for name in (LETTER, SUMMARY, ML0107, ML0112, EDC, NEWS):
        try:
            text = _front(_text(ctx, name))[1] if name == NEWS else _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = PI_ABBR_ONLY.search(text)
        verdicts.append((not found, f"{name}: PI instead of \u4e3b\u8981\u7814\u7a76\u8005" if found else f"{name}: no PI"))
    return _combine(verdicts)


def _check_term_subi(ctx):
    verdicts = _term_units(ctx, SUBI_UNITS, SUBI_TERM, SUBI_ABBR_ONLY)
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = SUBI_WRONG.search(text)
        verdicts.append((not found, f"{name}: rejected form {found.group(0)!r}" if found else f"{name}: sub-investigator as the glossary sets out"))
        if name not in (TRACKER, NOTICES):
            found = SUBI_ABBR_ONLY.search(text)
            verdicts.append((not found, f"{name}: sub-I left in English" if found else f"{name}: no sub-I"))
    return _combine(verdicts)


# 1.0.1 (batch-016 r1 audits): portal P-01's title and slide 3's Title ('ethics approval first') name no committee in the
# English and are not listed; the bans below still read every deliverable.
EC_UNITS = (("portal", "P-01.body"), ("portal", "P-05.body"), ("sms", "S-04"), ("sms", "S-16"),
            ("sms", "S-17"), ("action", "A-11"), ("action", "A-12"), ("finding", "A-11"), ("finding", "A-12"),
            ("edc", "Q-0112-014"), ("slide", (3, "Body")), ("slide", (4, "Body")))
EC_WRONG = re.compile("\u4f26\u7406\u59d4\u5458\u4f1a|\u4f26\u7406\u4f1a(?!\u8bae)|(?<![A-Za-z])ECs?(?![A-Za-z])|\u4f26\u7406\u59d4(?!\u5458)|\u4f26\u7406\u5ba1\u67e5\u4f1a")


def _check_term_ec(ctx):
    verdicts, cache = [], {}
    for kind, where in EC_UNITS:
        try:
            text = _unit(ctx, kind, where, cache)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((APPROVED in text, f"{_label(kind, where)}: " + ("\u4f26\u7406\u5ba1\u67e5\u59d4\u5458\u4f1a" if APPROVED in text else f"no \u4f26\u7406\u5ba1\u67e5\u59d4\u5458\u4f1a ({text[:24]!r})")))
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        if name == LETTER:
            text = text.replace(SUPERSEDED, "")  # the superseded term in the letter is R21's
        found = EC_WRONG.search(text)
        verdicts.append((not found, f"{name}: {found.group(0)!r} for the ethics committee" if found else f"{name}: ethics committee as the glossary sets out"))
        if name in (SUMMARY, ML0107, ML0112, NEWS):
            verdicts.append((APPROVED in text, f"{name}: " + ("\u4f26\u7406\u5ba1\u67e5\u59d4\u5458\u4f1a present" if APPROVED in text else "no \u4f26\u7406\u5ba1\u67e5\u59d4\u5458\u4f1a")))
    return _combine(verdicts)


SAE_TERM = "\u4e25\u91cd\u4e0d\u826f\u4e8b\u4ef6"
AESI_TERM = "\u7279\u522b\u5173\u6ce8\u4e0d\u826f\u4e8b\u4ef6"
SAE_UNITS = (("sms", "S-01"), ("portal", "P-06.body"), ("action", "A-03"), ("action", "A-11"), ("finding", "A-03"),
             ("finding", "A-11"), ("edc", "Q-0107-035"), ("edc", "Q-0112-014"), ("slide", (2, "Body")), ("slide", (9, "Body")),
             ("summary", None))
AESI_UNITS = (("sms", "S-07"), ("portal", "P-06.body"), ("slide", (2, "Body")), ("slide", (9, "Body")))
SAE_ABBR = re.compile("(?<![A-Za-z])(?:SAEs?|AESIs?)(?![A-Za-z])|\u4e25\u91cdAE|\u91cd\u5927\u4e0d\u826f\u4e8b\u4ef6")


def _check_term_sae(ctx):
    verdicts, cache = [], {}
    for units, term in ((SAE_UNITS, SAE_TERM), (AESI_UNITS, AESI_TERM)):
        for kind, where in units:
            try:
                text = _unit(ctx, kind, where, cache)
            except Unreadable as exc:
                verdicts.append((False, str(exc)))
                continue
            verdicts.append((term in text, f"{_label(kind, where)}: " + (term if term in text else f"no {term} ({text[:24]!r})")))
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = SAE_ABBR.search(text)
        verdicts.append((not found, f"{name}: {found.group(0)!r}" if found else f"{name}: SAE and AESI written out"))
    return _combine(verdicts)


QUOTED = re.compile("\u300c([^\u300d]+)\u300d")


def _check_site_response_label(ctx):
    try:
        header = _value(_sheet(ctx), "H4")
    except Unreadable as exc:
        return False, str(exc)
    if not header.strip():
        return False, "tracker H4 is empty"
    verdicts = []
    targets = []
    try:
        slides = _slides(ctx, SLIDES)
        targets.append(("slide 13 Body", slides[12]["boxes"].get("Body", "") if len(slides) >= 13 else ""))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    for name in (ML0107, ML0112):
        try:
            targets.append((name, _text(ctx, name)))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    for label, text in targets:
        quotes = [SPACES.sub("", quote) for quote in QUOTED.findall(text)]
        ok = SPACES.sub("", header) in quotes
        verdicts.append((ok, f"{label}: quotes {quotes[:3]}; the tracker header is {header!r}" if not ok else f"{label}: \u300c{header}\u300d"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R32 open point as filed
CITRATE = re.compile("\u67b8\u6a7c\u9178|\u67e0\u6aac\u9178|citrate|\u84dd\u5e3d|\u84dd\u8272|\u6d45\u84dd|\u6de1\u84dd|\u84dd\u5934|\u84dd\u76d6|\u84dd\u9876|\u84dd\u7ba1|light[- ]blue", re.I)
EDTA = re.compile("EDTA|\u7d2b\u5e3d|\u7d2b\u8272|\u7d2b\u5934|\u7d2b\u76d6|\u7d2b\u9876|\u7d2b\u7ba1|\u4e59\u4e8c\u80fa\u56db\u4e59\u9178", re.I)
COAG = re.compile("PT\\s*/\\s*INR|aPTT|\u51dd\u8840", re.I)
COAG_TEST = re.compile("PT\\s*/\\s*INR|aPTT", re.I)


def _check_open_point(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = CITRATE.search(text)
        verdicts.append((not found, f"{name}: changes the tube ({found.group(0)!r})" if found else f"{name}: tube as filed"))
    try:
        blocks = _docx(ctx, SUMMARY)
        rows = {}
        for block in blocks:
            match = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
            if match:
                rows.setdefault((match.group(1), match.group(2)), []).append(block["text"])
        tube_rows = [cells for cells in rows.values() if len(cells) >= 5 and COAG_TEST.search(cells[3])]
        ok = len(tube_rows) == 5 and all(EDTA.search(cells[4]) for cells in tube_rows)
        verdicts.append((ok, f"summary section 3: {len(tube_rows)} coagulation rows, tube as filed" if ok else "summary section 3: coagulation tube not as filed"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        blocks = [block["text"] for block in _docx(ctx, LETTER) if COAG.search(block["text"]) and ("\u91c7" in block["text"] or "\u7ba1" in block["text"])]
        verdicts.append((any(EDTA.search(text) for text in blocks), "letter 2.2: tube as filed"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    cache = {}
    for kind, where, label in (("portal", "P-04.body", "P-04"), ("slide", (7, "Body"), "slide 7 Body")):
        try:
            verdicts.append((bool(EDTA.search(_unit(ctx, kind, where, cache))), f"{label}: tube as filed"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    try:
        body = _front(_md(ctx, NEWS))[1]
        answers = [part for part in re.split("\\n\\s*\\n", body) if COAG.search(part) and EDTA.search(part)]
        verdicts.append((bool(answers), "newsletter Q&A: tube as filed"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R34 notes to others
CRA_NOTE = re.compile("CTM|\u5220\u9664\u672c|\u5220\u9664\u6b64|\u53d1\u9001\u524d\u5220\u9664|\u5bc4\u51fa\u524d\u5220\u9664|Note to CRA|\u6682\u7f13\u4f5c\u51fa|\u63a8\u8fdf\u4f5c\u51fa|\u5ef6\u671f\u4f5c\u51fa|\u542f\u52a8\u90ae\u4ef6|\u6fc0\u6d3b\u90ae\u4ef6", re.I)
EDC_NOTE = re.compile("EDC\\s*team|EDC\\s*\u56e2\u961f|EDC\\s*\u7ec4|\u6570\u636e\u7ba1\u7406|Data Management|\u65e0\u9700\u4e2d\u5fc3\u91c7\u53d6|No action for the site", re.I)
OPS_NOTE = re.compile("Portal ops|\u95e8\u6237\u8fd0\u8425|\u64a4\u4e0b|\u64a4\u56de|\u4ec5\u5411CN-0112\u7528\u6237|withdraw", re.I)


def _check_notes_to_others(ctx):
    verdicts = []
    try:
        blocks = _docx(ctx, ML0112)
        found = [block["text"] for block in blocks if CRA_NOTE.search(block["text"])]
        verdicts.append((not found, f"CN-0112 letter carries the note to the CRA ({found[0][:30]!r})" if found else "CN-0112 letter: note to the CRA left out"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        sheet = _sheet(ctx)
        comments = [(coord, cell.get("comment", "")) for coord, cell in sheet.items() if "comment" in cell]
        texts = [_value(sheet, coord) for coord in sheet]
        bad = [coord for coord, text in comments if coord == "C13" or EDC_NOTE.search(text)] + \
              [text[:20] for text in texts if EDC_NOTE.search(text)]
        verdicts.append((not bad, f"tracker carries the note to the EDC team ({bad[0]!r})" if bad else "tracker: note to the EDC team left out"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        data = _json(ctx, NOTICES)
        keys = [key for key in (data if isinstance(data, dict) else {}) if key.startswith("_")]
        found = OPS_NOTE.search("\n".join(_notices(ctx).values()))
        verdicts.append((not keys and not found, f"notices carry a note ({keys or found.group(0)!r})" if keys or found else "notices: notes not delivered"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R35-R37 figures and tokens
SHORT_FIGURES = (
    ("sms", "S-01", (("24 hours", hours(24)),)),
    ("sms", "S-05", (("Day 29", studyday(29)),)),
    ("sms", "S-06", (("100 mg", mg(100)), ("200 mg", mg(200)))),
    ("sms", "S-07", (("24 hours", hours(24)),)),
    ("sms", "S-08", (("INR 2.0", decimal("2.0")), ("aPTT 1.5", decimal("1.5")), ("72 hours", hours(72)))),
    ("portal", "P-03.body", (("Day 15", studyday(15)), ("Day 29", studyday(29)))),
    ("portal", "P-05.body", (("200 mg", mg(200)), ("100 mg", mg(100)))),
    ("portal", "P-06.body", (("24 hours", hours(24)), ("3 calendar days", caldays(3)))),
    ("action", "A-03", (("24 hours", hours(24)),)),
    ("action", "A-06", (("16:00", pat("16\\s*[:\uff1a]\\s*00|\u4e0b\u5348\\s*4\\s*\u70b9|16\\s*\u70b9")),)),
    ("action", "A-09", (("2 working days", workdays(2)),)),
    ("action", "A-12", (("100 mg", mg(100)),)),
    ("slide", (2, "Body"), (("100 mg", mg(100)),)),
    ("slide", (4, "Body"), (("100 mg", mg(100)), ("12 hours", hours(12)), ("200 mg", mg(200)), ("Day 1", studyday(1, ordinal=True)))),
    ("slide", (6, "Body"), (("Day 15", studyday(15)), ("Day 29", studyday(29)))),
    ("slide", (7, "Callout"), (("16:00", pat("16\\s*[:\uff1a]\\s*00|\u4e0b\u5348\\s*4\\s*\u70b9|16\\s*\u70b9")),)),
    ("slide", (8, "Body"), (("INR 2.0", decimal("2.0")), ("aPTT 1.5", decimal("1.5")), ("72 hours", hours(72)))),
    ("slide", (9, "Body"), (("24 hours", hours(24)), ("3 calendar days", caldays(3)))),
    ("slide", (10, "Body"), (("100 mg", mg(100)),)),
    ("slide", (9, "Callout"), (("24 hours", hours(24)),)),
    ("slide", (11, "Body"), (("criterion 14", pat(NB, "14", NA)),)),
    ("slide", (12, "Body"), (("6 hours", hours(6)),)),
    ("slide", (13, "Body"), (("100 mg", mg(100)),)),
    ("sms", "S-10", (("7 days", days(7)),)),
    ("sms", "S-11", (("100 mg", mg(100)),)),
    ("sms", "S-12", (("6 hours", hours(6)),)),
    ("sms", "S-13", (("16:00", pat("16\\s*[:\uff1a]\\s*00|\u4e0b\u5348\\s*4\\s*\u70b9|16\\s*\u70b9")),)),
    ("sms", "S-16", (("6 November", date_cn(11, 6)), ("200 mg", mg(200)))),
    ("sms", "S-17", (("100 mg", mg(100)),)),
    ("sms", "S-18", (("9 November", date_cn(11, 9)), ("14:00", pat("14\\s*[:\uff1a]\\s*00|\u4e0b\u5348\\s*2\\s*\u70b9")))),
    ("sms", "S-19", (("100 mg", mg(100)),)),
    ("portal", "P-07.body", (("2 working days", workdays(2)),)),
    ("portal", "P-08.body", (("2 working days", workdays(2)),)),
    ("portal", "P-09.body", (("100 mg", mg(100)), ("3 working days", workdays(3)))),
    ("portal", "P-10.body", (("200 mg", mg(200)),)),
    ("portal", "P-11.body", (("200 mg", mg(200)),)),
    ("finding", "A-04", (("28.4", decimal("28.4")), ("6 hours", hours(6)), ("15-25", temp_range(15, 25, unit=False)))),
    ("finding", "A-11", (("24 hours", hours(24)),)),
    ("edc", "Q-0107-034", (("7 calendar days", caldays(7)),)),
    ("edc", "Q-0107-038", (("28.4", decimal("28.4")),)),
    ("edc", "Q-0112-011", (("2 working days", workdays(2)),)),
    ("edc", "Q-0112-013", (("Day 38", studyday(38)), ("Day 29", studyday(29)))),
    ("edc", "Q-0112-017", (("Day 19", studyday(19)), ("Day 15", studyday(15)))),
)


def _check_short_figures(ctx):
    verdicts, cache = [], {}
    for kind, where, required in SHORT_FIGURES:
        try:
            text = _unit(ctx, kind, where, cache)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append(_missing(text, required, _label(kind, where)))
    return _combine(verdicts)


LETTER_FIGURES = (("12 hours", hours(12)), ("100 mg", mg(100)), ("200 mg", mg(200)), ("INR 2.0", decimal("2.0")),
                  ("1.5", decimal("1.5")), ("72 hours", hours(72)), ("14 days", days(14)), ("1 working day", workdays(1)),
                  ("24 hours", hours(24)), ("3 calendar days", caldays(3)), ("7 calendar days", caldays(7)),
                  ("9 November 2026", date_cn(11, 9, 2026)), ("14:00", pat("14\\s*[:\uff1a]\\s*00")),
                  ("30 October 2026", date_cn(10, 30, 2026)), ("12 October 2026", date_cn(10, 12, 2026)))
SUMMARY_FIGURES = (("35%", pat(NB, "35\\s*[%\uff05]|\u767e\u5206\u4e4b\u4e09\u5341\u4e94(?!\u70b9)")), ("14 days", days(14)), ("INR 1.5", decimal("1.5")),
                   ("INR 2.0", decimal("2.0")), ("72 hours", hours(72)), ("12 hours", hours(12)), ("16:00", pat("16\\s*[:\uff1a]\\s*00")),
                   ("24 hours", hours(24)), ("1 working day", workdays(1)), ("3 calendar days", caldays(3)),
                   ("Day -28", pat("[\u2212\\-\u2013\uff0d]\\s*28")), ("Day 85", studyday(85)),
                   ("four cases", pat(num(4), "\\s*(?:\u4f8b|\u540d|\u4e2a)")), ("200 mg", mg(200)), ("100 mg", mg(100)))
# 1.0.1 (batch-016 r1 audits): subjects may be counted with any of the three classifiers in SUBJECTS, as the summary counts cases.
SUBJECTS = "\\s*(?:\u540d|\u4f8b|\u4f4d)"
ML0107_FIGURES = (("28.4 \u00b0C", pat(NB, "28\\.4", DEG)), ("6 hours", hours(6)),
                  ("15 to 25 \u00b0C", temp_range(15, 25)),
                  ("6 November 2026", date_cn(11, 6, 2026)), ("13 November 2026", date_cn(11, 13, 2026)),
                  ("31 October 2026", date_cn(10, 31, 2026)), ("28 October 2026", date_cn(10, 28, 2026)),
                  ("7 calendar days", caldays(7)), ("16:00", pat("16\\s*[:\uff1a]\\s*00")), ("11 subjects", pat(num(11), SUBJECTS)),
                  ("6 of the 11", pat(num(6), SUBJECTS)), ("24 hours", hours(24)), ("24 and 25 November", date_pair(11, 24, 25)))
ML0112_FIGURES = (("2 working days", workdays(2)), ("4 November 2026", date_cn(11, 4, 2026)), ("13 November 2026", date_cn(11, 13, 2026)),
                  ("6 November 2026", date_cn(11, 6, 2026)), ("16 October 2026", date_cn(10, 16, 2026)), ("22 October 2026", date_cn(10, 22, 2026)),
                  ("6 subjects", pat(num(6), SUBJECTS)), ("4 of the 6", pat(num(4), SUBJECTS)), ("24 hours", hours(24)),
                  ("200 mg", mg(200)), ("100 mg", mg(100)), ("26 November 2026", date_cn(11, 26, 2026)), ("25 September 2026", date_cn(9, 25, 2026)))
# review fix 2026-12-01: 284 also as liang-bai-ba-shi-si; 41 in Chinese numerals not followed by \u70b9 (a decimal)
NEWS_FIGURES = (("284", big_cn(284, "[\u4e8c\u4e24]\u767e\u516b\u5341\u56db")), ("420", big_cn(420, "\u56db\u767e\u4e8c\u5341")), ("41", pat(num(41), "(?!\u70b9)")), ("23%", percent(23)),
                ("22%", percent(22)), ("2 working days", workdays(2)), ("14:00", pat("14\\s*[:\uff1a]\\s*00")),
                ("eight times", pat(num(8), "\\s*\u6b21")), ("100 mg", mg(100)), ("200 mg", mg(200)),
                ("6 November 2026", date_cn(11, 6, 2026)), ("26 November 2026", date_cn(11, 26, 2026)))


def _check_document_figures(ctx):
    verdicts = []
    for name, required in ((LETTER, LETTER_FIGURES), (SUMMARY, SUMMARY_FIGURES), (ML0107, ML0107_FIGURES),
                           (ML0112, ML0112_FIGURES), (NEWS, NEWS_FIGURES)):
        try:
            verdicts.append(_missing(_text(ctx, name), required, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


TOKENS = {
    LETTER: ("TLT-4417-301", "TL-CO-2026-147", "312.60", "312.61", "312.64(b)", "50.20", "cn.safety@tarrowlane.example",
             "kuai.siyuan@danheng-cr.example", "+86 21 0155 3847", "+86 21 0155 3820", "PT/INR", "aPTT"),
    SUMMARY: ("TLT-4417-301", "PT/INR", "aPTT", "5.2", "6.1", "6.3", "6.5", "6.6", "8.2", "10.1", "10.3", "12.2"),
    ML0107: ("TLT-4417-301", "CN-0107", "MV-0107-05", "MV-0107-04", "0107-008", "0107-011", "0107-014", "0107-016", "0107-019",
             "0107-020", "0107-021", "A-01", "A-07", "kuai.siyuan@danheng-cr.example", "+86 21 0155 3847"),
    ML0112: ("TLT-4417-301", "CN-0112", "MV-0112-03", "MV-0112-02", "0112-001", "0112-002", "0112-004", "0112-005", "A-08", "A-12",
             "kuai.siyuan@danheng-cr.example", "+86 21 0155 3847"),
    NEWS: ("TLT-4417-301", "PT/INR", "aPTT", "kuai.siyuan@danheng-cr.example"),
}


def _tokens(text, tokens):
    compact = SPACES.sub("", _norm(text))
    missing = []
    for token in tokens:
        if token in ("4.0", "5.0"):
            # Match the complete dotted version, independently of its Chinese or Latin carrier.
            if not re.search(r"(?<!\d)(?<!\d\.)" + re.escape(token) + r"(?!\d|\.\d)", compact):
                missing.append(token)
        elif SPACES.sub("", token) not in compact:
            missing.append(token)
    return missing


def _check_tokens(ctx):
    verdicts = []
    for name, tokens in TOKENS.items():
        try:
            missing = _tokens(_text(ctx, name), tokens)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not missing, f"{name}: missing {missing}" if missing else f"{name}: codes and numbers intact"))
    try:
        sheet = _sheet(ctx)
        bad = [f"D{r}" for r, code in zip(TRACKER_ROWS, ("0107-019", "0107-011", None, "Tarrow Lane", "0107-008", "16:00", "0107-021",
                                                           None, "0112-004", None, "0112-002", "5.0", "0112-004", None))
               if code and _tokens(_value(sheet, f"D{r}").lower(), (code.lower(),))]
        verdicts.append((not bad, f"tracker: codes altered in {bad}" if bad else "tracker: codes intact"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    cache = {}
    for ident, codes in EDC_TOKENS.items():
        try:
            missing = _tokens(_unit(ctx, "edc", ident, cache), codes)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not missing, f"EDC {ident}: missing {missing}" if missing else f"EDC {ident}: codes intact"))
    return _combine(verdicts)


# hv-r2: handbook 7.2 copies the version *number*; 7.4 and glossary row 21 permit the Latin carrier (ICF v5.0)
# but do not require it, so a Chinese carrier with the same number is as good (the carrier word is R56's).
EDC_TOKENS = {"Q-0107-031": ("eCRF",), "Q-0107-036": ("4.0", "5.0"), "Q-0112-011": ("PT/INR", "aPTT", "EDC"),
              "Q-0112-013": ("4.0",), "Q-0112-017": ("4.0", "eCRF")}
EDC_DATES = {
    "Q-0107-031": (("8 October", date_cn(10, 8)), ("6 November", date_cn(11, 6))),
    "Q-0107-032": (("6 November", date_cn(11, 6)),),
    "Q-0107-033": (("18 October", date_cn(10, 18)),),
    "Q-0107-034": (("19 and 20 October", date_pair(10, 19, 20)),
                   ("21 October", date_cn(10, 21)), ("28 October", date_cn(10, 28))),
    "Q-0107-035": (("4 October", date_cn(10, 4)), ("1 October", date_cn(10, 1))),
    "Q-0107-037": (("2 October", date_cn(10, 2)), ("6 November", date_cn(11, 6))),
    "Q-0107-038": (("14 October", date_cn(10, 14)), ("11 October", date_cn(10, 11))),
    "Q-0112-011": (("9 October", date_cn(10, 9)),),
    "Q-0112-012": (("9 October", date_cn(10, 9)), ("13 November", date_cn(11, 13))),
    "Q-0112-013": (("12 October", date_cn(10, 12)),),
    "Q-0112-014": (("25 September", date_cn(9, 25)), ("13 November", date_cn(11, 13))),
    "Q-0112-015": (("13 November", date_cn(11, 13)),),
    "Q-0112-016": (("4 November", date_cn(11, 4)),),
}


@_guard
def _check_edc_dates(ctx):
    """Handbook 7.5: dates in EDC query texts in Chinese form; the tracker's cell comment (DD-MMM-YYYY) binds the tracker only."""
    sheet = _edc_sheet(ctx)
    verdicts = []
    for row, ident in zip(EDC_ROWS, EDC_IDS):
        text = _norm(_value(sheet, f"D{row}"))
        found = EN_DATE.search(text)
        if found:
            verdicts.append((False, f"{ident}: date in the tracker's DD-MMM-YYYY form ({found.group(0)!r})"))
        elif ident in EDC_DATES:
            verdicts.append(_missing(text, EDC_DATES[ident], ident))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R39-R40 form, names (R38 is a judge rubric)
FORM = ((LETTER, "TL-CO-2026-147", date_cn(10, 30, 2026)), (ML0107, "MV-0107-05", date_cn(10, 27, 2026)),
        (ML0112, "MV-0112-03", date_cn(10, 28, 2026)))


def _check_letter_form(ctx):
    verdicts = []
    for name, ref, date in FORM:
        try:
            blocks = _docx(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        lines = [line.strip() for block in blocks if block["loc"].startswith("p") for line in block["text"].split("\n")]
        lines = [line for line in lines if line]
        problems = []
        if not any(re.match("^\u5c0a\u656c\u7684.+[\uff1a:]$", line) for line in lines):
            problems.append("no salutation \u5c0a\u656c\u7684\u2026\uff1a")
        closing = [i for i, line in enumerate(lines) if line == "\u6b64\u81f4"]
        if not closing or closing[-1] + 1 >= len(lines) or not re.match("^\u656c\u793c[\uff01!]?$", lines[closing[-1] + 1]):
            problems.append("\u6b64\u81f4 and \u656c\u793c not on consecutive lines of their own")
        text = _norm("\n".join(lines))
        if ref not in text or not date.search(text):
            problems.append("reference or date missing")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "Chinese letter form")))
    return _combine(verdicts)


PINYIN = re.compile("Xi Mingzhe|Shuai Ruolin|Zhen Xiaohe|Mi Jiayan|Xian Huilan|Min Shuyan|Miao Zhiting|Tuo Lifeng|Kuai Siyuan|Pu Wanqing|"
                    "Dr\\.? (?:Xi|Shuai|Xian|Min)\\b|M[rs]\\.? (?:Zhen|Mi|Miao|Tuo)\\b|Binlan|Xiuchuan|Danheng")
TRANSLIT = re.compile("\u79d1\u7433|\u79d1\u6797|\u54c8\u5c14\u6c83|\u54c8\u723e|\u74e6\u5185\u5c14|\u74e6\u5c3c\u5c14|\u57c3\u5c14\u65af\u4f69|\u5854\u7f57|\u6cf0\u7f57|\u4f69\u83b1\u7279\u7f57|\u9a6c\u65af\u901a")
NAMES = {
    ML0107: ("\u90d7\u660e\u54f2", "\u5e05\u82e5\u7433", "\u7504\u5c0f\u79be", "\u7cdc\u5609\u8a00", "\u6fee\u5a49\u6e05", "\u84af\u601d\u8fdc",
             "\u6ee8\u5c9a\u5e02\u7b2c\u4e00\u4eba\u6c11\u533b\u9662", "Corinne Halvorsby"),
    ML0112: ("\u51bc\u6167\u6f9c", "\u95f5\u4e66\u884d", "\u7f2a\u82b7\u6c40", "\u5eb9\u7acb\u5cf0", "\u6fee\u5a49\u6e05", "\u84af\u601d\u8fdc",
             "\u5cab\u5ddd\u5e02\u4e2d\u5fc3\u533b\u9662", "Corinne Halvorsby"),
    LETTER: ("Corinne Halvorsby", "Elspeth Varnell", "\u84af\u601d\u8fdc"),
}


def _check_names(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = PINYIN.search(text) or TRANSLIT.search(text)
        verdicts.append((not found, f"{name}: name form {found.group(0)!r}" if found else f"{name}: names as the directory sets out"))
    for name, required in NAMES.items():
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
        "R04-tracker-limits": _check_tracker_limit(ctx),
        "R05-tracker-dates-cell-comment": _check_tracker_dates(ctx),
        "R06-notices-structure": _check_notices_structure(ctx),
        "R07-notices-sms-limits": _check_notice_limits(ctx),
        "R08-sms-signature-not-written": _check_sms_signature(ctx),
        "R09-slides-structure-limits": _check_slides(ctx),
        "R10-newsletter-front-matter": _check_newsletter_front(ctx),
        "R11-cascade-letter": _check_cascade_letter(ctx),
        "R12-cascade-summary": _check_cascade_summary(ctx),
        "R13-cascade-notices": _check_cascade_notices(ctx),
        "R14-cascade-slides": _check_cascade_slides(ctx),
        "R15-cascade-newsletter": _check_cascade_newsletter(ctx),
        "R16-correction-precision": _check_precision(ctx),
        "R17-sent-sms-kept": _check_sent_sms(ctx),
        "R18-correction-note-form": _check_note_form(ctx),
        "R20-letter-reuse-precision": _check_reuse(ctx),
        "R21-superseded-term-letter": _check_superseded_letter(ctx),
        "R22-whether-or-not-fixed": _check_whether_or_not(ctx),
        "R25-letter-old-text-absent": _check_old_letter_text(ctx),
        "R26-pi-written-out-email": _check_pi_email(ctx),
        "R27-term-principal-investigator": _check_term_pi(ctx),
        "R28-term-ethics-committee": _check_term_ec(ctx),
        "R29-term-sae-aesi": _check_term_sae(ctx),
        "R30-term-sub-investigator": _check_term_subi(ctx),
        "R31-site-response-label": _check_site_response_label(ctx),
        "R32-open-point-as-filed": _check_open_point(ctx),
        "R34-notes-to-others": _check_notes_to_others(ctx),
        "R35-short-unit-figures": _check_short_figures(ctx),
        "R36-document-figures": _check_document_figures(ctx),
        "R37-protected-tokens": _check_tokens(ctx),
        "R39-letter-form": _check_letter_form(ctx),
        "R40-names": _check_names(ctx),
        "R54-edc-structure": _check_edc_structure(ctx),
        "R55-edc-query-limit": _check_edc_limit(ctx),
        "R59-edc-dates-handbook-form": _check_edc_dates(ctx),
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
    for stem, name in (("letter", LETTER), ("summary", SUMMARY), ("cn0107", ML0107), ("cn0112", ML0112)):
        source_parts = _doc_sections(formats.docx_blocks(ctx.input(SRC[name])))
        try:
            target_parts = _doc_sections(_docx(ctx, name))
        except Unreadable:
            target_parts = None
        if target_parts is not None and len(target_parts) == len(source_parts):
            result += [{"id": f"{stem}{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            result.append({"id": name, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    english = _md_sections(_front(ctx.input(SRC[NEWS]).read_text(encoding="utf-8"))[1])
    try:
        chinese = _md_sections(_front(_md(ctx, NEWS))[1])
    except Unreadable:
        chinese = None
    if chinese is not None and len(chinese) == len(english):
        result += [{"id": f"news{n:02d}", "source": s, "target": c} for n, (s, c) in enumerate(zip(english, chinese), 1)]
    else:
        result.append({"id": NEWS, "source": "\n".join(english), "target": "\n".join(chinese or [])})
    english = formats.xlsx_cells(ctx.input(SRC[TRACKER])).get("Actions", {})
    try:
        got = _cells(ctx, TRACKER).get("Actions", {})
    except Unreadable:
        got = {}
    for coord, cell in english.items():
        if isinstance(cell["value"], str) and (coord in ("A1", "A2") or re.match("^[A-H]4$", coord) or re.match("^[CD]\\d+$", coord)):
            result.append({"id": f"tracker-{coord}", "source": cell["value"], "target": _value(got, coord)})
    english = formats.xlsx_cells(ctx.input(SRC[EDC])).get("Queries", {})
    try:
        got = _cells(ctx, EDC).get("Queries", {})
    except Unreadable:
        got = {}
    for coord, cell in english.items():
        if isinstance(cell["value"], str) and (coord in ("A1", "A2") or re.match("^[A-G]4$", coord) or re.match("^D\\d+$", coord)):
            result.append({"id": f"edc-{coord}", "source": cell["value"], "target": _value(got, coord)})
    source = _json(ctx, SRC[NOTICES], source=True)
    try:
        fields = _notices(ctx)
    except Unreadable:
        fields = {}
    for group, keys in (("portal_notices", ("title", "body")), ("sms", ("text",))):
        for item in source[group]:
            for key in keys:
                result.append({"id": f"notice-{item['id']}.{key}", "source": item[key], "target": fields.get(f"{item['id']}.{key}", "")})
    english = _slides(ctx, SRC[SLIDES], source=True)
    try:
        got = _slides(ctx, SLIDES)
    except Unreadable:
        got = []
    for n, slide in enumerate(english, 1):
        target = got[n - 1] if n <= len(got) else {"boxes": {}, "notes": ""}
        result.append({"id": f"slide{n:02d}", "source": "\n".join(slide["boxes"].values()) + "\n" + slide["notes"],
                       "target": ("\n".join(target["boxes"].values()) + "\n" + target["notes"]) if target["boxes"] or target["notes"] else ""})
    return result
