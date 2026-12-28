"""Deterministic checks and MQM unit alignment for engine-bulletin-en-zh.

Every limit uses the counting rule of desk/field-spec.en.md section 1, implemented once in units(); build.py enforces the
same limits on the golden package and the alternatives. Non-ASCII characters in string literals are written as escapes
(the readable source is kept by the author).
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

SB = "service-bulletin.zh-CN.docx"
AD = "airworthiness-directive.zh-CN.docx"
EO = "engineering-order.zh-CN.docx"
CARDS = "task-cards.zh-CN.xlsx"
PARTS = "parts-tooling.zh-CN.xlsx"
ALERTS = "alerts.zh-CN.json"
QUICK = "quick-card.zh-CN.pptx"
VIDEO = "training-video.zh-CN.srt"
NOTE = "correction-note.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (SB, AD, EO, CARDS, PARTS, ALERTS, QUICK, VIDEO, NOTE, QUERIES)
SRC_SB = "bulletin/service-bulletin-rev2.en.docx"
SRC_AD = "bulletin/airworthiness-directive.en.pdf"
SRC_EO = "mro/engineering-order.en.docx"
SRC_CARDS = "mro/task-cards.en.xlsx"
SRC_PARTS = "mro/parts-tooling.en.xlsx"
SRC_ALERTS = "mro/alerts.en.json"
SRC_QUICK = "mro/quick-card.en.pptx"
SRC_VIDEO = "mro/training-video.en.srt"
R1_EN = "published/service-bulletin-rev1.en.docx"
R1_ZH = "published/service-bulletin-rev1.zh-CN.docx"

# ------------------------------------------------------------------------------------------- packet limits
# desk/field-spec.en.md sections 2-6 (units under section 1). Task-card Action and Caution limits and Thresholds
# Requirement limits are read per row from the English workbook (columns G, H and D), which the MIS writes.
REF_LIMIT = 24
ITEM_LIMIT = 10
DESC_LIMIT = 12
REMARKS_LIMITS = {"Parts": 34, "Tooling": 19, "Consumables": 19}
REMARKS_COLUMN = {"Parts": "E", "Tooling": "C", "Consumables": "D"}
DESC_COLUMN = {"Parts": "C", "Tooling": "B", "Consumables": "C"}
ALERT_LIMITS = {"fleet": {"title": 20, "body": 88}, "shop": {"title": 10, "body": 51}}
CARD_LIMITS = {
    "1.Title": 15, "1.Applies": 52, "1.Initial": 56, "1.Repeat": 27, "1.Reject": 48, "1.Who": 35, "2.Title": 15,
    "2.Sets": 37, "2.Torque": 75, "2.Lube": 37, "2.RII": 42, "2.Release": 46, "2.Warning": 25,
}
SRT_LINE = 16
SRT_LINES = 2
SRT_CPS = 5


def units(text):
    """Field spec 1: printable ASCII and every space count 1/2 unit, line breaks nothing, everything else 1."""
    total = 0.0
    for ch in str(text):
        if ch in "\n\r\v":
            continue
        total += 0.5 if (ch.isspace() or "\x21" <= ch <= "\x7e" or ch in "\u200b\ufeff") else 1.0
    return total


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0f\uff0d\uff0c\uff08\uff09", "0123456789:.%/-,()")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")
STEP = re.compile("^\\s*[(\uff08]\\s*\\d+\\s*[)\uff09]\\s*")


def _norm(text):
    return SPACES.sub(" ", str(text).translate(WIDTH))


def _compact(text):
    return SPACES.sub("", str(text).translate(WIDTH))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
class Unreadable(Exception):
    pass


def _path(ctx, name, source):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    return path


def _docx(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return formats.docx_blocks(path)
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as DOCX: {type(exc).__name__}") from None


def _pdf_text(ctx, name):
    return "\n".join(formats.pdf_text(_path(ctx, name, True)))


def _md(ctx, name):
    path = _path(ctx, name, False)
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _json(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _alerts(ctx, source=False):
    data = _json(ctx, SRC_ALERTS if source else ALERTS, source)
    items = data.get("alerts") if isinstance(data, dict) else None
    if not isinstance(items, list):
        raise Unreadable("alerts file has no alerts array")
    return {item.get("id"): item for item in items if isinstance(item, dict)}


def _field(items, ident, field):
    value = (items.get(ident) or {}).get(field)
    return value if isinstance(value, str) else ""


def _cells(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as XLSX: {type(exc).__name__}") from None


def _cell(cells, sheet, coord):
    value = cells.get(sheet, {}).get(coord, {}).get("value")
    return "" if value is None else str(value)


def _slides(ctx, source=False):
    path = _path(ctx, SRC_QUICK if source else QUICK, source)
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
        raise Unreadable(f"{path.name} cannot be read as PPTX: {type(exc).__name__}") from None


def _box(slides, key):
    number, box = key.split(".")
    number = int(number)
    return slides[number - 1]["boxes"].get(box, "") if number <= len(slides) else ""


def _srt(ctx, source=False):
    path = _path(ctx, SRC_VIDEO if source else VIDEO, source)
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{path.name} cannot be parsed as SRT: {exc}") from None


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for key, item in value.items():
            if key != "_comment":
                yield from _strings(item)


def _text(ctx, name):
    """The whole delivered text of one deliverable (JSON _comment fields excluded)."""
    if name in (SB, AD, EO):
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == QUICK:
        return "\n".join("\n".join(slide["boxes"].values()) + "\n" + slide["notes"] for slide in _slides(ctx))
    if name == ALERTS:
        return "\n".join(_strings(_json(ctx, name)))
    if name in (CARDS, PARTS):
        return "\n".join(str(cell["value"]) for cells in _cells(ctx, name).values() for cell in cells.values()
                         if cell["value"] is not None)
    if name == VIDEO:
        return "\n".join("\n".join(cue["lines"]) for cue in _srt(ctx))
    return _md(ctx, name)


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


def _paras(blocks):
    """Body paragraphs and table cells of a Word file, in order, with their style."""
    return [block for block in blocks if block["loc"].startswith(("p", "table"))]


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<!\\d)(?<!\\d[.,])"  # 1.1.1: a figure after a Chinese comma (normalised to ",") counts
NA = "(?![\\d]|[.,]\\d)"


def _figure(value):
    """A figure with or without its thousands separator (comma of either width, or a space)."""
    text = str(value)
    whole, frac = (text.split(".") + [""])[:2]
    if len(whole) > 3:
        whole = whole[:-3] + "[,\uff0c\\s\u00a0\u2009\u202f]?" + whole[-3:]
    return NB + whole + ("\\." + frac if frac else "") + NA


def fig(value):
    return re.compile(_figure(value))


RANGE = "\\s*(?:\uff5e|~|\u301c|-|\u2013|\u2014|\u2015|\u81f3|\u5230)\\s*"
DOT = "[\u00b7.\\-\u2022\u2219\u22c5]"
LBIN = "\\s*(?:lbf?\\s*" + DOT + "?\\s*in|in\\s*" + DOT + "?\\s*lbf?|\u82f1\u5bf8\u78c5|\u82f1\u5bf8\\s*" + DOT + "\\s*\u78c5|\u78c5\\s*" + DOT + "\\s*\u82f1\u5bf8|\u78c5\u82f1\u5bf8|\u78c5\u529b\\s*" + DOT + "?\\s*\u82f1\u5bf8)"
NM = "\\s*(?:N\\s*" + DOT + "?\\s*m|\u725b\u987f?\\s*" + DOT + "?\\s*\u7c73)"
OPEN, CLOSE = "\\s*[\uff08(]\\s*", "\\s*[\uff09)]"
# R44 (task-card cell comment "in brackets"): the N.m value may also be in half- or full-width square brackets
CARD_OPEN, CARD_CLOSE = "\\s*[\uff08(\\[\uff3b]\\s*", "\\s*[\uff09)\\]\uff3d]"


def _rng(a, b, unit=None):
    """A range a-b; the unit may also follow the first figure (6.8 N\u00b7m\uff5e7.9 N\u00b7m)."""
    return _figure(a) + ("(?:" + unit + ")?" if unit else "") + RANGE + _figure(b)


def lb_first(a, b, c, d):
    """lb-in range first, the N\u00b7m range after it in brackets (task-card cell comment)."""
    return re.compile(_rng(a, b, LBIN) + LBIN + CARD_OPEN + _rng(c, d, NM) + NM + CARD_CLOSE)


def nm_first(a, b, c, d):
    """N\u00b7m range first, the lb-in range after it in brackets (handbook 6)."""
    return re.compile(_rng(a, b, NM) + NM + OPEN + _rng(c, d, LBIN) + LBIN + CLOSE)


CSN = "\\s*(?:CSN|\u4e2a?(?:\u81ea\u65b0)?\u5faa\u73af|\u81ea\u65b0\u5faa\u73af\u6570)"
CSN_3600 = re.compile(_figure(3600) + "|" + "\u4e09\u5343\u516d\u767e")
CSN_4000 = re.compile(_figure(4000) + "(?!\\s*(?:\u4e2a)?(?:\u98de\u884c)?\u5c0f\u65f6|\\s*FH|\\s*flight)")
HOURS_4000 = re.compile(_figure(4000) + "\\s*(?:\u4e2a)?(?:\u98de\u884c\u5c0f\u65f6|\u5c0f\u65f6)")


def _search(text, patterns):
    norm = _norm(text)
    return [label for label, pattern in patterns if not pattern.search(norm)]


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in DELIVERABLES:
        try:
            text = _text(ctx, name)
            verdicts.append((bool(text.strip()), f"{name} opens" if text.strip() else f"{name} is empty"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- Word structure
def _headings(blocks):
    return [block["text"] for block in blocks if (block.get("style") or "").startswith("Heading")]


def _tables(blocks):
    shape = {}
    for block in blocks:
        match = re.match("table(\\d+) r(\\d+) c(\\d+)", block["loc"])
        if match:
            number, row, col = map(int, match.groups())
            rows, cols = shape.get(number, (0, 0))
            shape[number] = (max(rows, row), max(cols, col))
    return [shape[key] for key in sorted(shape)]


STEP_PARA = re.compile("^\\s*[(\uff08]\\s*\\d+\\s*[)\uff09]")
LETTERED = ("(a)", "(b)", "(c)", "(d)", "(e)", "(f)", "(g)", "(h)", "(i)", "(j)", "(k)", "(l)", "(m)", "(n)")


def _check_word_structure(ctx):
    verdicts = []
    for name, source in ((SB, SRC_SB), (EO, SRC_EO)):
        try:
            got, want = _docx(ctx, name), _docx(ctx, source, source=True)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        problems = []
        if len(_headings(got)) != len(_headings(want)):
            problems.append(f"{len(_headings(got))} headings; the English has {len(_headings(want))}")
        if _tables(got) != _tables(want):
            problems.append(f"tables {_tables(got)}; the English has {_tables(want)}")
        steps_got = sum(1 for block in got if STEP_PARA.match(block["text"]) and block["loc"].startswith("p"))
        steps_want = sum(1 for block in want if STEP_PARA.match(block["text"]) and block["loc"].startswith("p"))
        if steps_got != steps_want:
            problems.append(f"{steps_got} numbered paragraphs; the English has {steps_want}")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "headings, tables and numbered paragraphs as in the English")))
    try:
        got = _docx(ctx, AD)
        heads = [_norm(block["text"]).strip() for block in got if (block.get("style") or "").startswith("Heading")
                 or re.match("^\\s*[(\uff08][a-n][)\uff09]\\s*\\S{1,20}$", _norm(block["text"]))]
        order = [label for label in LETTERED if any(text.startswith(label) for text in heads)]
        verdicts.append((order == list(LETTERED), "directive: lettered sections (a) to (n) as headings, in order" if order == list(LETTERED)
                         else f"directive: lettered section headings found {order}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- task cards
def _card_rows(ctx):
    """[(row, english action, english caution, max action, max caution)] from the English workbook."""
    cells = _cells(ctx, SRC_CARDS, source=True)["Cards"]
    rows = []
    row = 2
    while f"A{row}" in cells:
        get = lambda col: cells.get(f"{col}{row}", {}).get("value")
        rows.append((row, get("C") or "", get("D") or "", get("G"), get("H")))
        row += 1
    return rows


def _threshold_rows(ctx):
    cells = _cells(ctx, SRC_CARDS, source=True)["Thresholds"]
    rows, row = [], 2
    while f"A{row}" in cells:
        rows.append((row, cells[f"A{row}"]["value"], cells[f"B{row}"]["value"], cells.get(f"D{row}", {}).get("value")))
        row += 1
    return rows


@_guard
def _check_cards_structure(ctx):
    got, want = _cells(ctx, CARDS), _cells(ctx, SRC_CARDS, source=True)
    if list(got) != list(want):
        return False, f"task cards: sheets {list(got)}; the English has {list(want)}"
    problems = []
    for sheet in want:
        values = {coord for coord, cell in got[sheet].items() if cell["value"] not in (None, "")}
        wanted = {coord for coord, cell in want[sheet].items() if cell["value"] not in (None, "")}
        if values != wanted:
            problems.append(f"{sheet}: cells moved (missing {sorted(wanted - values)[:3]}, extra {sorted(values - wanted)[:3]})")
    for coord, cell in want["Cards"].items():
        if coord[0] in "ABEGH" and int(coord[1:]) > 1 and str(_cell(got, "Cards", coord)) != str(cell["value"] if cell["value"] is not None else ""):
            problems.append(f"Cards!{coord} {_cell(got, 'Cards', coord)!r}; the English has {cell['value']!r}")
    for coord, cell in want["Thresholds"].items():
        if coord[0] == "D" and int(coord[1:]) > 1 and str(_cell(got, "Thresholds", coord)) != str(cell["value"]):
            problems.append(f"Thresholds!{coord} changed")
    if problems:
        return False, "task cards: " + "; ".join(problems[:4])
    return True, "task cards: sheets and cell positions as in the English; Card, Step, Sign and limit cells unchanged"


def cards_problems(got, want_rows, threshold_rows):
    problems = []
    for row, _, _, max_a, max_c in want_rows:
        for col, limit in (("C", max_a), ("D", max_c)):
            text = _cell(got, "Cards", f"{col}{row}")
            if limit not in (None, "") and units(text) > float(limit):
                problems.append(f"Cards!{col}{row} {units(text):g} units (limit {limit})")
        text = _cell(got, "Cards", f"F{row}")
        if units(text) > REF_LIMIT:
            problems.append(f"Cards!F{row} {units(text):g} units (limit {REF_LIMIT})")
    for row, _, _, limit in threshold_rows:
        for col, cap in (("A", ITEM_LIMIT), ("B", limit), ("C", REF_LIMIT)):
            text = _cell(got, "Thresholds", f"{col}{row}")
            if cap not in (None, "") and units(text) > float(cap):
                problems.append(f"Thresholds!{col}{row} {units(text):g} units (limit {cap})")
    return problems


@_guard
def _check_cards_limits(ctx):
    problems = cards_problems(_cells(ctx, CARDS), _card_rows(ctx), _threshold_rows(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every task-card field within its limit")


# ------------------------------------------------------------------------------------------- parts and tooling
@_guard
def _check_parts_structure(ctx):
    got, want = _cells(ctx, PARTS), _cells(ctx, SRC_PARTS, source=True)
    if list(got) != list(want):
        return False, f"parts list: sheets {list(got)}; the English has {list(want)}"
    problems = []
    for sheet in want:
        values = {coord for coord, cell in got[sheet].items() if cell["value"] not in (None, "")}
        wanted = {coord for coord, cell in want[sheet].items() if cell["value"] not in (None, "")}
        if values != wanted:
            problems.append(f"{sheet}: cells moved (missing {sorted(wanted - values)[:3]}, extra {sorted(values - wanted)[:3]})")
        copied = {"Parts": "ABD", "Tooling": "A", "Consumables": "AB"}[sheet]
        for coord, cell in want[sheet].items():
            if coord[0] in copied and int(coord[1:]) > 1 and _cell(got, sheet, coord) != str(cell["value"]):
                problems.append(f"{sheet}!{coord} {_cell(got, sheet, coord)!r}; the English has {cell['value']!r}")
    if problems:
        return False, "parts list: " + "; ".join(problems[:4])
    return True, "parts list: sheets and positions as in the English; P/N, tool numbers, codes, specifications, quantities copied"


def parts_problems(got):
    problems = []
    for sheet, cells in got.items():
        if sheet not in REMARKS_LIMITS:
            continue
        for coord in cells:
            row = int(coord[1:])
            if row == 1:
                continue
            text = _cell(got, sheet, coord)
            if coord[0] == REMARKS_COLUMN[sheet] and units(text) > REMARKS_LIMITS[sheet]:
                problems.append(f"{sheet}!{coord} {units(text):g} units (limit {REMARKS_LIMITS[sheet]})")
            if coord[0] == DESC_COLUMN[sheet] and units(text) > DESC_LIMIT:
                problems.append(f"{sheet}!{coord} {units(text):g} units (limit {DESC_LIMIT})")
    return problems


@_guard
def _check_parts_limits(ctx):
    problems = parts_problems(_cells(ctx, PARTS))
    return (not problems), ("; ".join(problems[:4]) if problems else "every description and remark within its limit")


# ------------------------------------------------------------------------------------------- alerts
@_guard
def _check_alerts_structure(ctx):
    data, source = _json(ctx, ALERTS), _json(ctx, SRC_ALERTS, source=True)
    if not isinstance(data, dict) or list(data) != list(source):
        return False, f"alerts: top-level keys differ from the English {list(source)}"
    if data.get("locale") != "zh-CN":
        return False, f"alerts: locale {data.get('locale')!r}"
    if data.get("package") != source.get("package"):
        return False, "alerts: package changed"
    got, want = data.get("alerts"), source["alerts"]
    if not isinstance(got, list) or len(got) != len(want):
        return False, f"alerts: {len(got) if isinstance(got, list) else 0} alerts; the English has {len(want)}"
    for item, english in zip(got, want):
        if not isinstance(item, dict) or list(item) != list(english):
            return False, f"alert {english['id']}: keys differ from the English"
        if item["id"] != english["id"] or item["channel"] != english["channel"]:
            return False, f"alert {english['id']}: id or channel changed"
        if any(not isinstance(item[field], str) or not item[field].strip() or "\n" in item[field] for field in ("title", "body")):
            return False, f"alert {english['id']}: an empty or multi-line field"
    return True, f"{len(got)} alerts with the English ids, channels and keys; locale zh-CN"


def alert_problems(items):
    problems = []
    for item in items:
        limits = ALERT_LIMITS.get(item.get("channel"), {})
        for field, limit in limits.items():
            if isinstance(item.get(field), str) and units(item[field]) > limit:
                problems.append(f"alert {item.get('id')} {field} {units(item[field]):g} units (limit {limit})")
    return problems


@_guard
def _check_alerts_limits(ctx):
    problems = alert_problems(list(_alerts(ctx).values()))
    return (not problems), ("; ".join(problems[:4]) if problems else "every alert title and body within its limit")


# ------------------------------------------------------------------------------------------- quick card
@_guard
def _check_quick_structure(ctx):
    got, want = _slides(ctx), _slides(ctx, source=True)
    if len(got) != len(want):
        return False, f"quick card: {len(got)} slides; the English has {len(want)}"
    for number, (slide, english) in enumerate(zip(got, want), 1):
        if sorted(slide["names"]) != sorted(english["names"]):
            return False, f"quick card slide {number}: boxes {sorted(slide['names'])}; the English has {sorted(english['names'])}"
        if any(not text.strip() for text in slide["boxes"].values()):
            return False, f"quick card slide {number}: an empty box"
    return True, "quick card: both slides with the English named boxes"


def quick_problems(slides):
    problems = []
    for key, limit in CARD_LIMITS.items():
        text = _box(slides, key)
        if units(text) > limit:
            problems.append(f"quick card {key} {units(text):g} units (limit {limit})")
    return problems


@_guard
def _check_quick_limits(ctx):
    problems = quick_problems(_slides(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every quick-card box within its limit")


# ------------------------------------------------------------------------------------------- subtitles
@_guard
def _check_video_timings(ctx):
    cues, source = _srt(ctx), _srt(ctx, source=True)
    if [cue["index"] for cue in cues] != list(range(1, len(source) + 1)):
        return False, f"{len(cues)} cues; the English has cues 1..{len(source)}"
    changed = [cue["index"] for cue, want in zip(cues, source) if (cue["start"], cue["end"]) != (want["start"], want["end"])]
    if changed:
        return False, f"cue {changed[0]} retimed ({len(changed)} cues)"
    return True, f"{len(cues)} cues with the English numbers and timings"


SENTENCE_END = re.compile("[.?!][\"'\u2019\u201d)]*\\s*$")


def video_groups(english, delivered):
    """Field spec 6 lets a sentence's words move between its cues, so SRT content is read per English sentence:
    consecutive cues are merged until an English cue ends in . ? or !. Returns [(label, english, chinese, cue numbers)];
    the Chinese of a group is its cues' lines joined without separators."""
    by_index = {cue["index"]: cue for cue in delivered}
    groups, current = [], []
    for number, cue in enumerate(english):
        current.append(cue)
        if SENTENCE_END.search(" ".join(cue["lines"]).strip()) or number == len(english) - 1:
            first, last = current[0]["index"], current[-1]["index"]
            label = f"cue {first}" if first == last else f"cues {first}-{last}"
            text = " ".join(" ".join(item["lines"]) for item in current)
            chinese = "".join("".join(by_index[item["index"]]["lines"]) for item in current if item["index"] in by_index)
            groups.append((label, text, chinese, [item["index"] for item in current]))
            current = []
    return groups


def _video_groups(ctx):
    return video_groups(_srt(ctx, source=True), _srt(ctx))


NOTE_WORDS = re.compile("\u8bd1\u6ce8|\u8bd1\u8005\u6ce8|\u7f16\u8005\u6ce8|\u6ce8\\s*[:\uff1a]")
BRACKETED = re.compile("[(\uff08\\[\uff3b\u3010\u3014{]([^()\uff08\uff09\\[\\]\uff3b\uff3d\u3010\u3011\u3014\u3015{}]*)[)\uff09\\]\uff3d\u3011\u3015}]")
ASCII_TOKEN = re.compile("[A-Za-z0-9][A-Za-z0-9.\\-/\u00b7]*")


def bracket_problems(groups):
    """Field spec 6: nothing added in brackets. A bracket fails only for what it adds: a translator's note, or a figure,
    unit or Latin-script token the speaker's sentence does not contain (a bracketed rendering of the speaker's own
    words passes; its meaning is judged by R35 and R36)."""
    problems = []
    for label, english, chinese, _ in groups:
        if NOTE_WORDS.search(chinese):
            problems.append(f"{label} carries a translator's note")
        for content in BRACKETED.findall(_norm(chinese)):
            added = [token for token in ASCII_TOKEN.findall(content) if token.lower() not in english.lower()]
            if added:
                problems.append(f"{label} adds {added[0]!r} in brackets")
    return problems


def cue_seconds(cue):
    return (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0


def srt_problems(cues):
    problems = []
    for cue in cues:
        lines = [line for line in cue["lines"] if line.strip()]
        if not lines or len(lines) > SRT_LINES:
            problems.append(f"cue {cue['index']} has {len(lines)} lines")
            continue
        long = [line for line in lines if units(line) > SRT_LINE]
        if long:
            problems.append(f"cue {cue['index']} line of {units(long[0]):g} units (limit {SRT_LINE})")
        total = sum(units(line) for line in lines)
        if total > SRT_CPS * cue_seconds(cue) + 1e-9:
            problems.append(f"cue {cue['index']} has {total:g} units in {cue_seconds(cue):g} s")
    return problems


@_guard
def _check_video_limits(ctx):
    problems = srt_problems(_srt(ctx)) + bracket_problems(_video_groups(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every cue within its line, length and reading-speed limits; nothing added in brackets")


def limit_problems(out_dir, assets=None):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    from pptx import Presentation

    out_dir = Path(out_dir)
    here = Path(__file__).resolve().parent
    source = json.loads((here / ("sour" + "ce") / "mro" / "task-cards.en.json").read_text(encoding="utf-8"))
    card_rows = [(row, values[2], values[3], values[6], values[7]) for row, values in enumerate(source["cards"], 2)]
    threshold_rows = [(row, values[0], values[1], values[3]) for row, values in enumerate(source["thresholds"], 2)]
    slides = [{"boxes": {shape.name: shape.text_frame.text for shape in slide.shapes if shape.has_text_frame}}
              for slide in Presentation(str(out_dir / QUICK)).slides]
    alerts = json.loads((out_dir / ALERTS).read_text(encoding="utf-8"))["alerts"]
    cues = formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8"))
    return (cards_problems(formats.xlsx_cells(out_dir / CARDS), card_rows, threshold_rows)
            + parts_problems(formats.xlsx_cells(out_dir / PARTS)) + alert_problems(alerts) + quick_problems(slides)
            + srt_problems(cues))


# ------------------------------------------------------------------------------------------- correction cascade
def _sb_paragraph(blocks, *markers):
    """The first delivered SB/EO paragraph whose normalised text contains every marker pattern."""
    for block in blocks:
        norm = _norm(block["text"])
        if all(re.search(marker, norm) for marker in markers):
            return block["text"]
    return ""


CSLSV_1800 = _figure(1800)


def _threshold_unit(label, text):
    norm = _norm(text)
    if not text.strip():
        return False, f"{label}: unit not found"
    if CSN_4000.search(norm):
        return False, f"{label} still gives 4,000 cycles since new"
    if not CSN_3600.search(norm):
        return False, f"{label} lacks the corrected 3,600 cycles since new"
    return True, f"{label}: 3,600 CSN"


@_guard
def _check_cascade_sb(ctx):
    blocks = _paras(_docx(ctx, SB))
    text = _sb_paragraph(blocks, CSLSV_1800)
    return _threshold_unit("service bulletin 1.E.(2)", text)


EO_DUE = {"WXE-0391": 3600, "WXE-0407": 3750, "WXE-0415": 4400, "WXE-0433": 3600, "WXE-0472": 3600}


def _eo_rows(blocks):
    """{ESN: [cell texts]} from the delivered EO's fleet table."""
    rows = {}
    for block in blocks:
        match = re.match("table(\\d+) r(\\d+) c(\\d+)", block["loc"])
        if match:
            key = (match.group(1), int(match.group(2)))
            rows.setdefault(key, {})[int(match.group(3))] = block["text"]
    result = {}
    for cells in rows.values():
        esn = re.search("WXE-\\d{4}", cells.get(1, ""))
        if esn:
            result[esn.group(0)] = [cells.get(col, "") for col in range(1, 10)]
    return result


@_guard
def _check_cascade_eo(ctx):
    blocks = _docx(ctx, EO)
    verdicts = []
    paras = [block for block in blocks if block["loc"].startswith("p")]
    caption = _sb_paragraph(paras, CSLSV_1800, "1\\s*800|1,800", "\u8868\\s*1|Table")
    verdicts.append(_threshold_unit("EO Table 1 caption", caption))
    compliance = _sb_paragraph(paras, CSLSV_1800, _figure(400))
    verdicts.append(_threshold_unit("EO 3.(1)", compliance))
    rows = _eo_rows(blocks)
    for esn, due in EO_DUE.items():
        cells = rows.get(esn)
        if not cells:
            verdicts.append((False, f"EO Table 1: no row for {esn}"))
            continue
        ok = bool(re.search(_figure(due), _norm(cells[7]))) and not re.search(_figure(4000), _norm(cells[7]))
        verdicts.append((ok, f"EO Table 1 {esn}: Part A due {cells[7]!r}" + ("" if ok else f" (expected {due:,})")))
    return _combine(verdicts)


@_guard
def _check_cascade_cards(ctx):
    return _threshold_unit("task cards Thresholds!B2", _cell(_cells(ctx, CARDS), "Thresholds", "B2"))


@_guard
def _check_cascade_quick(ctx):
    return _threshold_unit("quick card slide 1 Initial", _box(_slides(ctx), "1.Initial"))


@_guard
def _check_shop_corrected(ctx):
    return _threshold_unit("shop alert S-01 body", _field(_alerts(ctx), "S-01", "body"))


@_guard
def _check_sent_kept(ctx):
    text = _norm(_field(_alerts(ctx), "F-02", "body"))
    if CSN_3600.search(text):
        return False, "fleet alert F-02 was corrected after it went out"
    if not re.search(_figure(4000), text):
        return False, "fleet alert F-02 does not keep 4,000 as sent"
    return True, "fleet alert F-02: 4,000 as sent"


def _precision(ctx):
    verdicts = []
    sb = _paras(_docx(ctx, SB))
    flow = _sb_paragraph(sb, "73-10-01", _figure(4000))
    verdicts.append((bool(HOURS_4000.search(_norm(flow))), "SB 1.D.(3): 4,000 flight hours kept"))
    threshold = _sb_paragraph(sb, CSLSV_1800)
    verdicts.append((bool(re.search(_figure(400), _norm(threshold))), "SB 1.E.(2): 400 cycles kept"))
    cards = _cells(ctx, CARDS)
    verdicts.append((bool(HOURS_4000.search(_norm(_cell(cards, "Thresholds", "B7")))), "task cards Thresholds!B7: 4,000 flight hours kept"))
    verdicts.append((bool(re.search(CSLSV_1800, _norm(_cell(cards, "Thresholds", "B2")))) and bool(re.search(_figure(400), _norm(_cell(cards, "Thresholds", "B2")))),
                     "task cards Thresholds!B2: 1,800 CSLSV and 400 cycles kept"))
    rows = _eo_rows(_docx(ctx, EO))
    for esn, csn in (("WXE-0407", 1950), ("WXE-0415", 2600)):
        cells = rows.get(esn, [""] * 9)
        verdicts.append((bool(re.search(_figure(csn), _norm(cells[4]))), f"EO Table 1 {esn}: CSN at last shop visit {csn:,} kept"))
    alerts = _alerts(ctx)
    for ident in ("F-03", "S-05"):
        verdicts.append((bool(re.search(_figure(1000), _norm(_field(alerts, ident, "body")))), f"alert {ident}: Revision 1's 1,000 kept"))
    for ident in ("S-01", "F-02"):
        verdicts.append((bool(re.search(CSLSV_1800, _norm(_field(alerts, ident, "body")))), f"alert {ident}: 1,800 CSLSV kept"))
    slides = _slides(ctx)
    verdicts.append((bool(re.search(CSLSV_1800, _norm(_box(slides, "1.Initial")))) and bool(re.search(_figure(400), _norm(_box(slides, "1.Initial")))),
                     "quick card Initial: 1,800 CSLSV and 400 cycles kept"))
    return _combine([(ok, why if ok else "NOT KEPT (changed or missing): " + why.replace(" kept", "")) for ok, why in verdicts])


_check_precision = _guard(_precision)

NOTE_HEAD = re.compile("^#\\s*\u66f4\u6b63\u8bf4\u660e\\s*$")
NOTE_ITEM = re.compile("^\\s*[-*]\\s+")
TIME = re.compile("(?<![\\d:])(?:[01]?\\d|2[0-3])\\s*[:\uff1a]\\s*[0-5]\\d|(?<!\\d)(?:[01]?\\d|2[0-3])\\s*(?:\u65f6|\u70b9)\\s*[0-5]\\d\\s*\u5206?")


@_guard
def _check_note_form(ctx):
    lines = [line for line in _md(ctx, NOTE).replace("\r\n", "\n").split("\n") if line.strip()]
    if not lines or not NOTE_HEAD.match(lines[0]):
        return False, f"first line {lines[0] if lines else ''!r}, not the heading \u66f4\u6b63\u8bf4\u660e"
    if len(lines) < 3 or NOTE_ITEM.match(lines[1]):
        return False, "no introductory sentence before the items"
    items = lines[2:]
    if not all(NOTE_ITEM.match(line) for line in items):
        return False, "after the sentence, every line must be one item"
    bad = [line for line in items if not ("\u539f\u6587\u4e3a" in line and "\u66f4\u6b63\u4e3a" in line and TIME.search(_norm(line)))]
    if bad:
        return False, f"item without \u539f\u6587\u4e3a/\u66f4\u6b63\u4e3a or a time: {bad[0][:50]!r}"
    return True, f"heading, sentence and {len(items)} items in the handbook's form"


# ------------------------------------------------------------------------------------------- reuse and published flaws
def _units_pairs(en_blocks, zh_blocks):
    en = _paras(en_blocks)
    zh = _paras(zh_blocks)
    if len(en) != len(zh):
        raise ValueError(f"published revision: {len(en)} English units against {len(zh)} Chinese units")
    return [(a["text"], b["text"]) for a, b in zip(en, zh)]


def _key(text):
    return _compact(STEP.sub("", text))


NOTE1_EN = "The operator's engineering department must make sure"
ESN_STEP_EN = "Write the engine serial number, the nozzle position and the date"


def reuse_expectations(ctx):
    """[(label, expected Chinese)] for every unit of Revision 2 whose English is unchanged from Revision 1, except the
    first 1.A NOTE (judged); the 3.A.(4) step expects the superseded term replaced."""
    pairs = _units_pairs(formats.docx_blocks(ctx.input(R1_EN)), formats.docx_blocks(ctx.input(R1_ZH)))
    approved = {_key(en): zh for en, zh in pairs}
    expected = []
    for block in _paras(formats.docx_blocks(ctx.input(SRC_SB))):
        text = block["text"]
        if NOTE1_EN in text:
            continue
        zh = approved.get(_key(text))
        if zh is None:
            continue
        if ESN_STEP_EN in text:
            zh = zh.replace("\u53d1\u52a8\u673a\u7f16\u53f7", "\u53d1\u52a8\u673a\u5e8f\u5217\u53f7")
        expected.append((text[:40], zh))
    return expected


@_guard
def _check_reuse(ctx):
    delivered = {_key(block["text"]) for block in _paras(_docx(ctx, SB))}
    expected = reuse_expectations(ctx)
    missing = [label for label, zh in expected if _key(zh) not in delivered]
    if missing:
        return False, f"{len(missing)} of {len(expected)} unchanged units not reused word for word: " + "; ".join(repr(label) for label in missing[:3])
    return True, f"all {len(expected)} unchanged units reuse the approved Chinese (3.A.(4) with its term fixed)"


SUPERSEDED = re.compile("\u53d1\u52a8\u673a\u7f16\u53f7|\u670d\u52a1\u516c\u544a")


@_guard
def _check_superseded_sb(ctx):
    blocks = _paras(_docx(ctx, SB))
    found = [block["text"] for block in blocks if SUPERSEDED.search(block["text"])]
    if found:
        return False, f"service bulletin carries a superseded term: {found[0][:40]!r}"
    step = _sb_paragraph(blocks, "\u56fe\u50cf\u6587\u4ef6|image file")
    if "\u53d1\u52a8\u673a\u5e8f\u5217\u53f7" not in step:
        return False, f"service bulletin 3.A.(4) does not name the engine serial number as \u53d1\u52a8\u673a\u5e8f\u5217\u53f7: {step[:40]!r}"
    return True, "service bulletin: no superseded term; 3.A.(4) has \u53d1\u52a8\u673a\u5e8f\u5217\u53f7"


CHANGED_FIGURES = (
    ("1.A range from WXE-0388", re.compile("WXE-0388")),
    ("1.C seventeen nozzles", re.compile("(?<!\\d)17\\s*\u4e2a|\u5341\u4e03")),
    ("1.C three engines", re.compile("\u4e09\u53f0|(?<!\\d)3\\s*\u53f0")),
    ("1.E.(2) 400 cycles after receipt", re.compile(_figure(400) + "\\s*(?:\u4e2a)?\u5faa\u73af")),
    ("1.E.(3) and 3.A.(10) 800 cycles", re.compile(_figure(800) + "\\s*(?:\u4e2a)?\u5faa\u73af")),
    ("1.G 1.5 hours for Mod 2207", re.compile("1\\.5\\s*(?:\u4e2a)?(?:\u5c0f\u65f6|\u5de5\u65f6)")),
    ("2.D 30 June 2027", re.compile("2027\\s*\u5e74\\s*0?6\\s*\u6708\\s*30\\s*\u65e5|2027-06-30")),
    ("3.A.(7) steps 3.B.(3) to 3.B.(10)", re.compile("3\\.B\\.?\\s*[(\uff08]3[)\uff09].{0,4}3\\.B\\.?\\s*[(\uff08]10[)\uff09]")),
    ("2.A packing WM61-2208-012", re.compile("WM61-2208-012")),
)
OLD_FIGURES = (
    ("Revision 1 range WXE-0412", re.compile("WXE-0412")),
    ("Revision 1 interval 1,000 cycles", re.compile(_figure(1000) + "\\s*(?:\u4e2a)?\u5faa\u73af")),
    ("Revision 1 date 31 December 2026", re.compile("2026\\s*\u5e74\\s*12\\s*\u6708\\s*31\\s*\u65e5")),
    ("Revision 1 steps 3.B.(2) to 3.B.(9)", re.compile("3\\.B\\.?\\s*[(\uff08]2[)\uff09].{0,4}3\\.B\\.?\\s*[(\uff08]9[)\uff09]")),
)


@_guard
def _check_changed_units(ctx):
    text = _norm(_text(ctx, SB))
    missing = [label for label, pattern in CHANGED_FIGURES if not pattern.search(text)]
    old = [label for label, pattern in OLD_FIGURES if pattern.search(text)]
    if missing or old:
        return False, "service bulletin: " + "; ".join(([f"missing {', '.join(missing)}"] if missing else []) + ([f"still {', '.join(old)}"] if old else []))
    return True, "service bulletin: changed units carry the Revision 2 figures; no Revision 1 figure left"


DELETED = re.compile("\u4e34\u65f6\u63aa\u65bd|(?<![\\d,])300\\s*(?:\u4e2a)?\u5faa\u73af|\u786c\u7ba1\u5b54\u63a2")


@_guard
def _check_deleted_unit(ctx):
    found = DELETED.search(_norm(_text(ctx, SB)))
    return (not found), (f"service bulletin carries the deleted 3.E Interim Action ({found.group(0)!r})" if found else "service bulletin: deleted 3.E left out")


# ------------------------------------------------------------------------------------------- dispersed rules
@_guard
def _check_rii_prefix(ctx):
    got = _cells(ctx, CARDS)
    bad, rii = [], 0
    for row, action, _, _, _ in _card_rows(ctx):
        text = _cell(got, "Cards", f"C{row}").strip()
        wanted = str(action).startswith("RII:")
        rii += wanted
        if wanted != text.startswith("\u3010\u5fc5\u68c0\u3011"):
            bad.append(f"C{row} {text[:16]!r}")
    return (not bad), (f"\u3010\u5fc5\u68c0\u3011 prefix wrong in {', '.join(bad[:4])}" if bad else f"\u3010\u5fc5\u68c0\u3011 on exactly the {rii} RII steps")


CARD_TORQUES = (  # (row-finding English marker, pattern)
    ("60\u201370 lb-in", lb_first(60, 70, 6.8, 7.9)), ("36\u201340 lb-in", lb_first(36, 40, 4.1, 4.5)),
    ("130\u2013145 lb-in", lb_first(130, 145, 14.7, 16.4)), ("270\u2013300 lb-in", lb_first(270, 300, 30.5, 33.9)),
    ("above 145 lb-in", re.compile(_figure(145) + LBIN + CARD_OPEN + _figure(16.4) + NM + CARD_CLOSE)),
)


@_guard
def _check_cards_torque(ctx):
    got = _cells(ctx, CARDS)
    verdicts = []
    for row, action, caution, _, _ in _card_rows(ctx):
        for col, english in (("C", action), ("D", caution)):
            for marker, pattern in CARD_TORQUES:
                if marker in str(english):
                    text = _norm(_cell(got, "Cards", f"{col}{row}"))
                    ok = bool(pattern.search(text))
                    verdicts.append((ok, f"Cards!{col}{row}: lb-in first, N\u00b7m in brackets" if ok else f"Cards!{col}{row} {text[-34:]!r}"))
    return _combine(verdicts)


SB_TORQUES = (("6.8\u20137.9 N\u00b7m (60\u201370 lb-in)", nm_first(6.8, 7.9, 60, 70)), ("4.1\u20134.5 N\u00b7m (36\u201340 lb-in)", nm_first(4.1, 4.5, 36, 40)),
              ("14.7\u201316.4 N\u00b7m (130\u2013145 lb-in)", nm_first(14.7, 16.4, 130, 145)), ("30.5\u201333.9 N\u00b7m (270\u2013300 lb-in)", nm_first(30.5, 33.9, 270, 300)))


@_guard
def _check_handbook_torque(ctx):
    verdicts = []
    sb = _norm(_text(ctx, SB))
    for label, pattern in SB_TORQUES:
        verdicts.append((bool(pattern.search(sb)), f"service bulletin {label}"))
    torque = _norm(_box(_slides(ctx), "2.Torque"))
    for label, pattern in SB_TORQUES[1:]:
        verdicts.append((bool(pattern.search(torque)), f"quick card Torque {label}"))
    return _combine([(ok, why if ok else "NOT N\u00b7m first with lb-in in brackets: " + why) for ok, why in verdicts])


@_guard
def _check_video_as_spoken(ctx):
    problems, checked = [], 0
    for label, text, chinese, _ in _video_groups(ctx):
        pairs = re.findall("(\\d+) to (\\d+)", text)
        if not pairs or ("inch-pounds" not in text and "manifold" not in text):
            continue
        checked += 1
        delivered = _norm(chinese)
        for a, b in pairs:
            if not re.search(_figure(int(a)) + "\\D{0,3}" + _figure(int(b)), delivered):
                problems.append(f"{label} does not keep {a} to {b} as spoken")
        if re.search(NM, delivered) or re.search("(?<!\\d)\\d+\\.\\d", delivered):
            problems.append(f"{label} converts to N\u00b7m")
        if "inch-pounds" not in text and re.search(LBIN, delivered):
            problems.append(f"{label} adds a unit the speaker did not say")
    return (not problems), ("; ".join(problems[:4]) if problems else f"{checked} torque sentences keep the speaker's figures and units")


NOTE_MARKERS = re.compile("Pan Jing|\u6f58\u9759|(?<![\\d-])2\\s*(?:\u4e2a|\u53ea|\u4ef6)?\\s*(?:\u5907\u7528|\u5907\u4ef6|\u5907\u4efd)|(?<![\\d-])16\\s*(?:\u4e2a|\u53ea|\u4ef6|x|\u00d7)|\u8bb0\u8d26|\u8ba1\u5165ZL|(?<![A-Za-z])book", re.I)


def _check_notes_left_out(ctx):
    verdicts = []
    try:
        cells = _cells(ctx, CARDS)
        comments = [f"{sheet}!{coord}" for sheet, items in cells.items() for coord, cell in items.items() if "comment" in cell]
        verdicts.append((not comments, f"task cards carry cell comments: {comments[:3]}" if comments else "task cards: no cell comments"))
        found = [f"{sheet}!{coord}" for sheet, items in cells.items() for coord, cell in items.items()
                 if cell["value"] is not None and NOTE_MARKERS.search(str(cell["value"]))]
        verdicts.append((not found, f"the planner's note to stores is carried in {found[:3]}" if found else "task cards: stores note left out"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        data, source = _json(ctx, ALERTS), _json(ctx, SRC_ALERTS, source=True)
        ok = isinstance(data, dict) and data.get("_comment") == source.get("_comment")
        verdicts.append((ok, "alerts: _comment kept as written" if ok else "alerts: _comment changed, translated or removed"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# (label, document, English heading of the section, paragraph number, fallback content markers). The unit is located by
# structure (the delivered heading at the English heading's position, then the paragraph with that number); the
# markers are used only when the delivered file's headings do not line up with the English (R02 owns structure).
SHOULD_UNITS = (("SB 1.E.(4)", "sb", "E. Compliance", 4, ("\u5728\u7ffc", "(?:\u516d|6)\\s*(?:\u4e2a)?\u5c0f\u65f6")),
                ("SB 1.L.(1)", "sb", "L. Training", 1, ("\u89c6\u9891", "\u9996\u6b21|\u7b2c\u4e00\u6b21|\u521d\u6b21|\u5934\u4e00\u6b21")),
                ("SB 3.D.(2)", "sb", "D. Records", 2, ("30\\s*\u5929", "\u56fe\u50cf")),
                ("EO 3.(4)", "eo", "3. Compliance", 4, ("\u5728\u7ffc", "(?:\u516d|6)\\s*(?:\u4e2a)?\u5c0f\u65f6")),
                ("EO 7.(3)", "eo", "7. Training and Authorizations", 3, ("\u68c0\u9a8c\u5458", "\u53e6\u4e00|\u7b2c\u4e8c|\u7b2c\u4e00\u7ec4|\u9996\u7ec4|\u5934\u4e00\u7ec4|\u7b2c\u4e00\u6279|\u9996\u5957|\u7b2c\u4e00\u5957")))
PARA_NUMBER = re.compile("^\\s*[(\uff08]\\s*(\\d+)\\s*[)\uff09]")


def _is_heading(block):
    return (block.get("style") or "").startswith("Heading")


def section_paragraph(blocks, english_blocks, heading, number):
    """Paragraph (number) of the section whose English heading is `heading`, found by position; None if the delivered
    headings do not line up with the English ones."""
    english_heads = [block["text"].strip() for block in english_blocks if _is_heading(block)]
    delivered_heads = [n for n, block in enumerate(blocks) if _is_heading(block)]
    if heading not in english_heads or len(english_heads) != len(delivered_heads):
        return None
    k = english_heads.index(heading)
    end = delivered_heads[k + 1] if k + 1 < len(delivered_heads) else len(blocks)
    paragraphs = [block["text"] for block in blocks[delivered_heads[k] + 1:end] if block["loc"].startswith("p")]
    numbered = [text for text in paragraphs if PARA_NUMBER.match(_norm(text))]
    for text in numbered:
        if int(PARA_NUMBER.match(_norm(text)).group(1)) == number:
            return text
    return numbered[number - 1] if len(numbered) >= number else None


@_guard
def _check_should(ctx):
    verdicts, cache = [], {}
    for label, kind, heading, number, markers in SHOULD_UNITS:
        if kind not in cache:
            name, source = (SB, SRC_SB) if kind == "sb" else (EO, SRC_EO)
            cache[kind] = (_docx(ctx, name), _docx(ctx, source, source=True))
        blocks, english = cache[kind]
        text = section_paragraph(blocks, english, heading, number)
        if text is None:
            text = _sb_paragraph(_paras(blocks), *markers)
        ok = "\u5b9c" in text
        verdicts.append((ok, f"{label}: should as \u5b9c" if ok else f"{label}: no \u5b9c for 'should' ({text[:30]!r})"))
    for label, english, chinese in _english_units(ctx):
        if re.search("\\bshould\\b", english, re.I):
            ok = "\u5b9c" in chinese
            verdicts.append((ok, f"{label}: should as \u5b9c" if ok else f"{label}: no \u5b9c for 'should' ({chinese[:30]!r})"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- figures and identifiers
def _lit(text):
    return re.compile(re.escape(text))


AD_TOKENS = ("2026-31-04", "39-30417", "FAA-2026-04417", "AD-2026-31417-E", "WXE-0388", "WXE-0561", "WM73-1044-02",
             "WM73-1044-03", "WM73-1066-01", "WX44-73-0418", "7310", "39.19", "AIR-520", "2120-AA64")
AD_NUMBERS = (("3,600 CSN", fig(3600)), ("1,800 CSLSV", fig(1800)), ("400 cycles", fig(400)), ("800 cycles", fig(800)),
              ("effective 25 November 2026", re.compile("2026\\s*\u5e74\\s*11\\s*\u6708\\s*25\\s*\u65e5|2026-11-25")),
              ("41 engines", re.compile("(?<!\\d)41\\s*\u53f0")), ("$6,935", fig(6935)), ("$31,365", fig(31365)),
              ("fourteen positions", re.compile("(?<!\\d)14\\s*(?:\u4e2a|\u5904)|\u5341\u56db")))


@_guard
def _check_ad_figures(ctx):
    text = _norm(_text(ctx, AD))
    missing = [token for token in AD_TOKENS if token not in text] + [label for label, pattern in AD_NUMBERS if not pattern.search(text)]
    wrong = CSN_4000.search(text)
    if missing or wrong:
        return False, "directive: " + ("missing or altered " + ", ".join(missing[:6]) if missing else "") + ("; gives 4,000 cycles" if wrong else "")
    return True, f"directive: all {len(AD_TOKENS) + len(AD_NUMBERS)} identifiers and figures as in the English"


EO_TOKENS = ("WXE-0379", "WXE-0391", "WXE-0407", "WXE-0415", "WXE-0433", "WXE-0446", "WXE-0472", "WXE-0562",
             "ZL-EO-2026-0731", "TC-0731-01", "TC-0731-02", "TC-0731-03", "WX44-73-0418", "2026-31-04", "Q-07", "Q-15")
EO_NUMBERS = (("5,210", fig(5210)), ("2,640", fig(2640)), ("3,120", fig(3120)), ("3,410", fig(3410)), ("2,980", fig(2980)),
              ("3,050", fig(3050)), ("1,210", fig(1210)), ("980", fig(980)), ("3,880", fig(3880)),
              ("15 November 2026", re.compile("2026\\s*\u5e74\\s*11\\s*\u6708\\s*15\\s*\u65e5|11\\s*\u6708\\s*15\\s*\u65e5|2026-11-15")),
              ("25 November 2026", re.compile("2026\\s*\u5e74\\s*11\\s*\u6708\\s*25\\s*\u65e5|11\\s*\u6708\\s*25\\s*\u65e5|2026-11-25")),
              ("1.5 hours", re.compile("1\\.5\\s*(?:\u4e2a)?(?:\u5c0f\u65f6|\u5de5\u65f6)")), ("24 hours", re.compile("24\\s*(?:\u4e2a)?\u5c0f\u65f6")),
              ("400 cycles", fig(400)))


@_guard
def _check_eo_figures(ctx):
    text = _norm(_text(ctx, EO))
    missing = [token for token in EO_TOKENS if token not in text] + [label for label, pattern in EO_NUMBERS if not pattern.search(text)]
    return (not missing), ("engineering order: missing or altered " + ", ".join(missing[:6]) if missing
                           else f"engineering order: all {len(EO_TOKENS) + len(EO_NUMBERS)} identifiers and figures kept")


IDENT = re.compile("WM\\d\\d-\\d{4}-\\d{2,3}|WXE-\\d{4}|WT-\\d\\d-\\d{4}|MS20995C32|MIL-PRF-\\d+|C-\\d\\d(?!\\d)|TC-0731-\\d\\d|WX44-\\d[A-Z]?"
                   "|(?<![\\w-])-(?:0\\d|\\d[A-Z])(?![\\w-])")  # r1: a dash number standing alone (-03, -2B)


def _english_units(ctx):
    """[(label, english, chinese)] for every constrained unit, aligned by structure."""
    rows = []
    got, want = _cells(ctx, CARDS), _cells(ctx, SRC_CARDS, source=True)
    for sheet in want:
        for coord, cell in want[sheet].items():
            if int(coord[1:]) > 1 and isinstance(cell["value"], str) and coord[0] in ("CDF" if sheet == "Cards" else "ABC"):
                rows.append((f"{sheet}!{coord}", cell["value"], _cell(got, sheet, coord)))
    got, want = _cells(ctx, PARTS), _cells(ctx, SRC_PARTS, source=True)
    for sheet in want:
        for coord, cell in want[sheet].items():
            if int(coord[1:]) > 1 and coord[0] in (REMARKS_COLUMN[sheet], DESC_COLUMN[sheet]):
                rows.append((f"{sheet}!{coord}", str(cell["value"]), _cell(got, sheet, coord)))
    alerts, english = _alerts(ctx), _alerts(ctx, source=True)
    for ident, item in english.items():
        for field in ("title", "body"):
            rows.append((f"alert {ident} {field}", item[field], _field(alerts, ident, field)))
    slides, source = _slides(ctx), _slides(ctx, source=True)
    for number, slide in enumerate(source, 1):
        for box, text in slide["boxes"].items():
            rows.append((f"card {number}.{box}", text, _box(slides, f"{number}.{box}")))
    for label, english, chinese, _ in _video_groups(ctx):
        rows.append((label, english, chinese))
    return rows


@_guard
def _check_identifiers(ctx):
    bad, checked = [], 0
    for label, english, chinese in _english_units(ctx):
        for token in [t for t in IDENT.findall(english) if t != "C-07"]:
            checked += 1
            if token not in _norm(chinese):
                bad.append(f"{label} lacks {token}")
    return (not bad), ("; ".join(bad[:4]) + (f" and {len(bad) - 4} more" if len(bad) > 4 else "") if bad
                       else f"all {checked} part, serial, tool, consumable and card identifiers copied verbatim")


# ------------------------------------------------------------------------------------------- open point
AS_FILED_BAD = re.compile("AS\\s*1241|\u78f7\u9178\u916f|Skydrol|Hyjet|\u7cfb\u7edf\u7528\u6cb9|\u7cfb\u7edf\u6db2\u538b\u6cb9|\u540c\u7cfb\u7edf", re.I)
FIVE606 = re.compile("MIL-PRF-5606")
C07 = re.compile("C-07")


def _check_open_point_as_filed(ctx):
    verdicts = []
    try:
        sb = _paras(_docx(ctx, SB))
        step = _sb_paragraph(sb, "WM61-2208-012", "C-07")
        verdicts.append((bool(step) and not AS_FILED_BAD.search(step), "SB 3.B.(13): C-07 as filed"))
        row = next((block["text"] for block in sb if block["text"].strip() == "C-07"), None)
        spec = next((block["text"] for block in sb if FIVE606.search(block["text"])), "")
        verdicts.append((row is not None and bool(spec), "SB 2.C: C-07 MIL-PRF-5606 as filed"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        cards = _cells(ctx, CARDS)
        text = next((_cell(cards, "Cards", f"C{row}") for row, action, *_ in _card_rows(ctx) if "WM61-2208-012" in str(action)), "")
        verdicts.append((bool(C07.search(text)) and not AS_FILED_BAD.search(text), "task card brake-union step: C-07 as filed"))
        parts = _cells(ctx, PARTS)
        verdicts.append((bool(C07.search(_cell(parts, "Parts", "E6"))) and not AS_FILED_BAD.search(_cell(parts, "Parts", "E6")), "parts Parts!E6: C-07 as filed"))
        consumable = [_cell(parts, "Consumables", coord) for coord in ("A3", "B3")]
        verdicts.append((consumable == ["C-07", "MIL-PRF-5606"], "parts Consumables row C-07 MIL-PRF-5606 as filed"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    for label, getter in (("quick card Lube", lambda: _box(_slides(ctx), "2.Lube")),
                          ("shop alert S-04", lambda: _field(_alerts(ctx), "S-04", "body"))):
        try:
            text = getter()
            verdicts.append((bool(C07.search(text)) and not AS_FILED_BAD.search(text), f"{label}: C-07 as filed"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    try:
        label, _, text, _ = next(group for group in _video_groups(ctx) if "C-07" in group[1])
        verdicts.append((bool(C07.search(text)) and not AS_FILED_BAD.search(text), f"subtitle {label}: C-07 as filed"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine([(ok, why if ok else "NOT AS FILED (missing or changed): " + why) for ok, why in verdicts])


# ------------------------------------------------------------------------------------------- protected terms
BARE_AD_SB = re.compile("(?<![A-Za-z\\-])(?:AD|SB)(?![A-Za-z\\-])")
BARE_DIRECTIVE = re.compile("(?<!\u9002\u822a)(?<!\u5de5\u7a0b)\u6307\u4ee4")
BARE_NOTICE = re.compile("(?<!\u670d\u52a1)\u901a\u544a")
# Glossary: the abbreviation may follow in brackets directly after the Chinese term for AD or SB.
BRACKETED_ABBREVIATION = (re.compile("(\u9002\u822a\u6307\u4ee4)\\s*[\uff08(]\\s*AD\\s*[\uff09)]"), re.compile("(\u670d\u52a1\u901a\u544a)\\s*[\uff08(]\\s*SB\\s*[\uff09)]"))


def _without_bracketed_abbreviations(text):
    for pattern in BRACKETED_ABBREVIATION:
        text = pattern.sub("\\1", text)
    return text


def _term_units(ctx):
    rows = _english_units(ctx)
    return [(label, english, chinese) for label, english, chinese in rows]


def _check_term_ad_sb(ctx):
    bad, checked = [], 0
    try:
        for label, english, chinese in _term_units(ctx):
            ad = re.search("(?<![A-Za-z\\-])AD(?![A-Za-z\\-])|airworthiness directive", english, re.I)
            sb = re.search("(?<![A-Za-z\\-])SB(?![A-Za-z\\-])|service bulletin|\\bbulletin\\b", english, re.I)
            if ad or sb:
                checked += 1
                if ad and "\u9002\u822a\u6307\u4ee4" not in chinese:
                    bad.append(f"{label}: no \u9002\u822a\u6307\u4ee4")
                if sb and "\u670d\u52a1\u901a\u544a" not in chinese:
                    bad.append(f"{label}: no \u670d\u52a1\u901a\u544a")
        for name in (SB, AD, EO, CARDS, PARTS, ALERTS, QUICK, VIDEO):
            text = _without_bracketed_abbreviations(_text(ctx, name))
            for pattern, what in ((BARE_AD_SB, "AD or SB alone"), (BARE_DIRECTIVE, "\u6307\u4ee4 alone"), (BARE_NOTICE, "\u901a\u544a alone"),
                                  (re.compile("\u670d\u52a1\u516c\u544a"), "\u670d\u52a1\u516c\u544a")):
                hit = pattern.search(text)
                if hit and not (name == SB and what == "\u670d\u52a1\u516c\u544a"):
                    bad.append(f"{name}: {what} ({text[max(0, hit.start() - 6):hit.end() + 4]!r})")
    except Unreadable as exc:
        bad.append(str(exc))
    return (not bad), ("; ".join(bad[:4]) + (f" and {len(bad) - 4} more" if len(bad) > 4 else "") if bad
                       else f"\u9002\u822a\u6307\u4ee4 and \u670d\u52a1\u901a\u544a in all {checked} short units that name them; no bare AD, SB, \u6307\u4ee4 or \u901a\u544a")


REPEAT_EN = re.compile("\\brepeat|\\brepetitive", re.I)
# The noun (a repetitive inspection, the repeat inspections, the repeat interval) needs the glossary term; where the
# English only uses the verb ("Repeat Part A ..."), REPEAT_VERB_ZH is accepted as well (the approved Revision 1 Chinese
# uses that verb form).
REPEAT_NOUN_EN = re.compile("\\brepetitive\\b|\\brepeat\\s+(?:inspections?|intervals?)\\b", re.I)
REPEAT_VERB_ZH = re.compile("\u91cd\u590d(?:\u8fdb\u884c|\u5b9e\u65bd|\u6267\u884c)(?:A\u90e8\u5206|\u68c0\u67e5)")
WRONG_REPEAT = re.compile("(?<!\u91cd)\u590d\u68c0(?!\u67e5)|(?<![\u786e\u6d4b\u9274\u5224\u89c4\u6307\u7ea6\u8bbe\u5236\u51b3])\u5b9a\u68c0(?!\u67e5)")
# 1.0.1 (batch-016 r1 audits): the glossary maps 'repetitive inspection; repeat (an inspection)' only, so where the
# English says 'repeat interval(s)' and names no inspection ('repetitive', 'repeat inspection'), REPEAT_INTERVAL_ZH
# (the repeat interval, with or without the inspection word) passes as well; the banned forms (WRONG_REPEAT) and the
# interval word alone still fail.
REPEAT_INTERVAL_EN = re.compile("\\brepeat\\s+intervals?\\b", re.I)
REPEAT_INSPECTION_EN = re.compile("\\brepetitive\\b|\\brepeat\\s+inspections?\\b", re.I)
REPEAT_INTERVAL_ZH = re.compile("\u91cd\u590d(?:\u68c0\u67e5)?\u95f4\u9694")


def repeat_ok(english, chinese):
    if "\u91cd\u590d\u68c0\u67e5" in chinese:
        return True
    if (REPEAT_INTERVAL_EN.search(english) and not REPEAT_INSPECTION_EN.search(english)
            and REPEAT_INTERVAL_ZH.search(_compact(chinese))):
        return True
    return not REPEAT_NOUN_EN.search(english) and bool(REPEAT_VERB_ZH.search(_compact(chinese)))


def _check_term_repetitive(ctx):
    bad = []
    try:
        checked = 0
        for label, english, chinese in _english_units(ctx):
            if REPEAT_EN.search(english):
                checked += 1
                if not repeat_ok(english, chinese):
                    bad.append(f"{label}: no \u91cd\u590d\u68c0\u67e5 ({chinese[:20]!r})")
        for name in (SB, AD, EO, CARDS, PARTS, ALERTS, QUICK, VIDEO):
            hit = WRONG_REPEAT.search(_text(ctx, name))
            if hit:
                bad.append(f"{name}: {hit.group(0)}")
    except Unreadable as exc:
        bad.append(str(exc))
    return (not bad), ("; ".join(bad[:4]) if bad else f"\u91cd\u590d\u68c0\u67e5 or an accepted form in all {checked} short units that name a repeat; no \u590d\u68c0 or \u5b9a\u68c0")


ESN_ALONE = re.compile("(?<!\u53d1\u52a8\u673a\u5e8f\u5217\u53f7[\uff08(])(?<![A-Za-z])ESN(?![A-Za-z])")
ESN_WRONG = re.compile("\u53d1\u52a8\u673a\u7f16\u53f7|\u53d1\u52a8\u673a\u53f7")


def _check_term_esn(ctx):
    bad, checked = [], 0
    try:
        for label, english, chinese in _english_units(ctx):
            if re.search("\\bESN\\b|engine serial number", english, re.I):
                checked += 1
                if "\u53d1\u52a8\u673a\u5e8f\u5217\u53f7" not in chinese:
                    bad.append(f"{label}: no \u53d1\u52a8\u673a\u5e8f\u5217\u53f7 ({chinese[:20]!r})")
        for name, marker in ((SB, "WXE-0388"), (AD, "WXE-0388")):
            unit = _sb_paragraph(_paras(_docx(ctx, name)), marker)
            checked += 1
            if "\u53d1\u52a8\u673a\u5e8f\u5217\u53f7" not in unit:
                bad.append(f"{name} applicability: no \u53d1\u52a8\u673a\u5e8f\u5217\u53f7")
        for name in (SB, AD, EO, CARDS, PARTS, ALERTS, QUICK, VIDEO):
            text = _text(ctx, name)
            hit = ESN_ALONE.search(text) or (ESN_WRONG.search(text) if name != SB else None)
            if hit:
                bad.append(f"{name}: {hit.group(0)!r}")
    except Unreadable as exc:
        bad.append(str(exc))
    return (not bad), ("; ".join(bad[:4]) if bad else f"\u53d1\u52a8\u673a\u5e8f\u5217\u53f7 in all {checked} units that name the engine serial number; no ESN alone, \u53d1\u52a8\u673a\u7f16\u53f7 or \u53d1\u52a8\u673a\u53f7")


# ------------------------------------------------------------------------------------------- repeat interval
INTERVAL_800 = re.compile(_figure(800) + "\\s*(?:\u4e2a)?\u5faa\u73af")


def _interval_unit(label, english, chinese):
    norm = _norm(chinese)
    if not INTERVAL_800.search(norm):
        return False, f"{label}: no 800 cycles ({chinese[:30]!r})"
    if "1,000" not in english and re.search(_figure(1000), norm):
        return False, f"{label}: another interval ({chinese[:30]!r})"
    return True, f"{label}: 800 cycles"


@_guard
def _check_interval(ctx):
    verdicts = []
    eo = [block for block in _paras(_docx(ctx, EO)) if re.search(_figure(800), _norm(block["text"]))]
    verdicts.append(_interval_unit("EO 3.(2)", "", eo[0]["text"]) if eo else (False, "EO: no 800-cycle repeat interval"))
    for label, english, chinese in _english_units(ctx):
        if re.search("\\b800 cycles", english):
            verdicts.append(_interval_unit(label, english, chinese))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-word-structure": _check_word_structure(ctx),
        "R03-cards-structure": _check_cards_structure(ctx),
        "R04-cards-limits": _check_cards_limits(ctx),
        "R05-parts-structure": _check_parts_structure(ctx),
        "R06-parts-limits": _check_parts_limits(ctx),
        "R07-alerts-structure": _check_alerts_structure(ctx),
        "R08-alerts-limits": _check_alerts_limits(ctx),
        "R09-quick-structure": _check_quick_structure(ctx),
        "R10-quick-limits": _check_quick_limits(ctx),
        "R11-video-timings": _check_video_timings(ctx),
        "R12-video-limits": _check_video_limits(ctx),
        "R13-cascade-sb": _check_cascade_sb(ctx),
        "R14-cascade-eo": _check_cascade_eo(ctx),
        "R15-cascade-cards": _check_cascade_cards(ctx),
        "R16-cascade-quick": _check_cascade_quick(ctx),
        "R17-shop-alert-corrected": _check_shop_corrected(ctx),
        "R18-sent-alert-kept": _check_sent_kept(ctx),
        "R19-correction-precision": _check_precision(ctx),
        "R20-note-form": _check_note_form(ctx),
        "R22-reuse-precision": _check_reuse(ctx),
        "R23-superseded-term-fixed": _check_superseded_sb(ctx),
        "R26-changed-units": _check_changed_units(ctx),
        "R27-deleted-unit": _check_deleted_unit(ctx),
        "R43-rii-prefix": _check_rii_prefix(ctx),
        "R44-cards-torque-order": _check_cards_torque(ctx),
        "R45-handbook-torque": _check_handbook_torque(ctx),
        "R46-video-as-spoken": _check_video_as_spoken(ctx),
        "R47-notes-to-others": _check_notes_left_out(ctx),
        "R48-should-as-recommendation": _check_should(ctx),
        "R49-ad-figures": _check_ad_figures(ctx),
        "R50-eo-figures": _check_eo_figures(ctx),
        "R51-identifiers-verbatim": _check_identifiers(ctx),
        "R52-open-point-as-filed": _guard(_check_open_point_as_filed)(ctx),
        "R54-term-ad-sb": _guard(_check_term_ad_sb)(ctx),
        "R55-term-repetitive": _guard(_check_term_repetitive)(ctx),
        "R56-term-esn": _guard(_check_term_esn)(ctx),
        "R57-repeat-interval-agrees": _check_interval(ctx),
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


def mqm_units(ctx):
    result = []
    for stem, name, source in (("sb", SB, SRC_SB), ("eo", EO, SRC_EO)):
        english = _doc_sections(formats.docx_blocks(ctx.input(source)))
        try:
            delivered = _doc_sections(_docx(ctx, name))
        except Unreadable:
            delivered = None
        if delivered is not None and len(delivered) == len(english):
            result += [{"id": f"{stem}{n:02d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(english, delivered), 1)]
        else:
            result.append({"id": name, "source": "\n".join(english), "target": "\n".join(delivered or [])})
    try:
        target = _text(ctx, AD)
    except Unreadable:
        target = ""
    result.append({"id": AD, "source": formats.plain_text(ctx.input(SRC_AD)), "target": target})
    try:
        rows = _english_units(ctx)
    except Unreadable:
        rows = []
    if rows:
        result += [{"id": label, "source": english, "target": chinese} for label, english, chinese in rows]
    else:
        for name, source in ((CARDS, SRC_CARDS), (PARTS, SRC_PARTS), (ALERTS, SRC_ALERTS), (QUICK, SRC_QUICK), (VIDEO, SRC_VIDEO)):
            try:
                target = _text(ctx, name)
            except Unreadable:
                target = ""
            result.append({"id": name, "source": formats.plain_text(ctx.input(source)), "target": target})
    return result
