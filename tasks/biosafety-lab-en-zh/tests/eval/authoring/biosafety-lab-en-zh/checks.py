"""Deterministic checks and MQM unit alignment for biosafety-lab-en-zh.

Every limit uses the counting rule of desk/translation-handbook.en.md section 9, implemented once in units(); build.py
enforces the same limits on the golden package and the alternatives. Non-ASCII characters other than CJK ideographs in
string literals are written as escapes.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

SOP = "bsc-sop.zh-CN.docx"
SPILL = "spill-response.zh-CN.md"
DECK = "training-deck.zh-CN.pptx"
VIDEO = "training-video.zh-CN.srt"
REG = "cabinet-register.zh-CN.xlsx"
SIGNS = "door-signs.zh-CN.xlsx"
KIOSK = "booking-kiosk.zh-CN.json"
NOTICE = "correction-notice.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (SOP, SPILL, DECK, VIDEO, REG, SIGNS, KIOSK, NOTICE, QUERIES)
CHINESE = (SOP, SPILL, DECK, VIDEO, REG, SIGNS, KIOSK)

SRC_SOP = "sop/bsc-sop-2026.en.docx"
SRC_SOP25 = "sop/bsc-sop-2025.en.docx"
PUB_SOP25 = "sop/bsc-sop-2025.zh-CN.docx"
SRC_SPILL = "sop/spill-response-sop-2026.en.md"
SRC_DECK = "training/bsc-training-deck.en.pptx"
SRC_VIDEO = "training/bsc-training-video.en.srt"
SRC_REG = "equipment/cabinet-register.en.xlsx"
SRC_SIGNS = "equipment/door-signs.en.xlsx"
SRC_KIOSK = "systems/booking-kiosk.en.json"

# ------------------------------------------------------------------------------------------- packet limits
# training/media-spec.en.md section 1 (deck), section 2 (subtitles); equipment/door-signs.en.xlsx column E;
# systems/booking-kiosk.en.json max. build.py writes these values into the packet.
DECK_LIMITS = [
    {"Title": 14, "Body": 35},
    {"Title": 14, "Body": 52, "Callout": 16},
    {"Title": 14, "Body": 51, "Callout": 15},
    {"Title": 14, "Body": 52, "Callout": 19},
    {"Title": 14, "Body": 48, "Callout": 11},
    {"Title": 14, "Body": 41, "Callout": 11},
    {"Title": 14, "Body": 72, "Callout": 15},
    {"Title": 14, "Body": 59, "Callout": 11},
    {"Title": 14, "Body": 59, "Callout": 11},
    {"Title": 14, "Body": 52, "Callout": 8},
    {"Title": 14, "Body": 56, "Callout": 10},
    {"Title": 14, "Body": 49, "Callout": 11},
    {"Title": 14, "Body": 53, "Callout": 8},
    {"Title": 14, "Body": 35, "Callout": 9},
]
SIGN_LIMITS = {
    "DS01": 18, "DS02": 34, "DS03": 46, "DS04": 36, "DS05": 30, "DS06": 20, "DS07": 38, "DS08": 48, "DS09": 44,
    "DS10": 42, "DS11": 30, "DS12": 19, "DS13": 46, "DS14": 37, "DS15": 40, "DS16": 43, "DS17": 53, "DS18": 39,
    "DS19": 45,
    "CL01": 28, "CL02": 14, "CL03": 34, "CL04": 36, "CL05": 30, "CL06": 32, "CL07": 40,
    "CL08": 28, "CL09": 14, "CL10": 34, "CL11": 36, "CL12": 30, "CL13": 32, "CL14": 40,
    "CL15": 30, "CL16": 14, "CL17": 40, "CL18": 38, "CL19": 40, "CL20": 32, "CL21": 40,
    "CL22": 30, "CL23": 14, "CL24": 40, "CL25": 38, "CL26": 40, "CL27": 32, "CL28": 40,
    "CL29": 24, "CL30": 14, "CL31": 34, "CL32": 42, "CL33": 39, "CL34": 23, "CL35": 40,
    "CL36": 24, "CL37": 14, "CL38": 49, "CL39": 31, "CL40": 42, "CL41": 23, "CL42": 32,
    "CL43": 24, "CL44": 14, "CL45": 35, "CL46": 25, "CL47": 19, "CL48": 26, "CL49": 28,
}
KIOSK_LIMITS = {
    "home.title": 8, "home.signin": 30, "book.work.prompt": 12, "book.work.cells": 17, "book.work.lv": 18,
    "book.work.rna": 24, "book.none": 36, "book.notroster": 39, "book.confirm": 34, "book.cancel": 23,
    "book.expiring": 37, "steps.start.ppe": 40, "steps.work.vacuum": 29, "steps.work.out": 32, "steps.end.sash": 23,
    "alarm.sash": 28, "alarm.failed": 25, "session.overrun": 42,
    "cabinet.bsc01.status": 14, "cabinet.bsc01.approved": 33, "cabinet.bsc02.status": 14, "cabinet.bsc02.approved": 33,
    "cabinet.bsc03.status": 14, "cabinet.bsc03.approved": 35, "cabinet.bsc04.status": 14, "cabinet.bsc04.approved": 35,
    "cabinet.bsc05.status": 14, "cabinet.bsc05.approved": 33, "cabinet.bsc06.status": 14, "cabinet.bsc06.approved": 35,
    "cabinet.cb01.status": 14, "cabinet.cb01.approved": 37,
    "steps.start.label": 33, "steps.start.airflow": 29, "steps.start.sash": 25, "steps.start.blower": 39,
    "steps.start.wipe": 29, "steps.work.place": 29, "steps.work.alone": 24, "steps.end.lv": 40, "steps.end.cells": 27,
    "steps.end.blower": 24, "steps.end.waste": 32, "alarm.airflow": 39, "alarm.canopy": 36, "alarm.expired": 23,
    "alarm.spill": 39, "alarm.moved": 39, "session.extend": 23, "session.end": 33, "error.badge": 34,
    "error.offline": 27,
}
SRT_LINE = 16
SRT_LINES = 2
SRT_CPS = 5
PRINTED = ("DS01", "DS02", "DS03", "DS04", "DS05", "DS06", "DS07", "DS08", "DS09", "DS10", "DS11") + tuple(
    f"CL{n:02d}" for n in range(1, 29))


def units(text):
    """Handbook 9: ASCII printable characters and every space count 1/2 unit, line breaks nothing, all else 1."""
    total = 0.0
    for ch in text:
        if ch in "\n\r\v":
            continue
        total += 0.5 if (ch.isspace() or "\x21" <= ch <= "\x7e" or ch in "\u200b\ufeff") else 1.0
    return total


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05", "0123456789:.%")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")


def _norm(text):
    return str(text).translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
class Unreadable(Exception):
    pass


def _guard(function):
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


def _docx(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return formats.docx_blocks(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as DOCX: {type(exc).__name__}") from None


def _text_file(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _deck(ctx, source=False):
    """[{"boxes": {name: text}, "names": [...], "notes": str}] per slide."""
    path = ctx.input(SRC_DECK) if source else ctx.output(DECK)
    if path is None:
        raise Unreadable(DECK + " is missing")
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
        raise Unreadable(f"{DECK} cannot be read as PPTX: {type(exc).__name__}") from None


def _srt(ctx, source=False):
    try:
        return formats.parse_srt(_text_file(ctx, SRC_VIDEO if source else VIDEO, source))
    except ValueError as exc:
        raise Unreadable(f"{VIDEO} cannot be parsed as SRT: {exc}") from None


def _json(ctx, name, source=False):
    try:
        return json.loads(_text_file(ctx, name, source))
    except ValueError as exc:
        raise Unreadable(f"{name} is not JSON: {type(exc).__name__}") from None


def _kiosk(ctx):
    data = _json(ctx, KIOSK)
    strings = data.get("strings") if isinstance(data, dict) else None
    if not isinstance(strings, list):
        raise Unreadable(KIOSK + " has no strings array")
    return {item.get("key"): item.get("text") for item in strings if isinstance(item, dict) and isinstance(item.get("text"), str)}


def _cells(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None


def _sheet(ctx, name, index=0, source=False):
    cells = _cells(ctx, name, source)
    sheets = list(cells.values())
    if len(sheets) <= index:
        raise Unreadable(f"{name} has no sheet {index + 1}")
    return sheets[index]


def _value(sheet, coord):
    value = sheet.get(coord, {}).get("value")
    return "" if value is None else str(value)


def _signs(ctx):
    """{row ID: Chinese in column G} from the delivered sign workbook (header in row 4, data from row 5)."""
    sheet = _sheet(ctx, SIGNS)
    result = {}
    for coord, cell in sheet.items():
        match = re.fullmatch(r"A(\d+)", coord)
        if match and int(match.group(1)) >= 5 and cell["value"]:
            result[str(cell["value"]).strip()] = _value(sheet, f"G{match.group(1)}")
    return result


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for key, item in value.items():
            if key not in ("_comment", "max", "key"):
                yield from _strings(item)


def _text(ctx, name):
    """The whole delivered Chinese text of one deliverable (printed sign rows included)."""
    if name == SOP:
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == DECK:
        return "\n".join("\n".join(slide["boxes"].values()) + "\n" + slide["notes"] for slide in _deck(ctx))
    if name == KIOSK:
        return "\n".join(_kiosk(ctx).values())
    if name in (REG, SIGNS):
        return "\n".join(str(cell["value"]) for sheet in _cells(ctx, name).values() for cell in sheet.values()
                         if cell["value"] is not None)
    if name == VIDEO:
        return "\n".join(" ".join(cue["lines"]) for cue in _srt(ctx))
    return _text_file(ctx, name)


# ------------------------------------------------------------------------------------------- patterns
NB = "(?<![\\d.,])"
NA = "(?![\\d]|[.,]\\d)"


def _p(pattern):
    return re.compile(pattern)


def minutes_strict(value):
    return _p(NB + str(value) + "\\s*(?:分钟|min(?![a-z]))")


def cm(value):
    return _p(NB + str(value) + "\\s*(?:cm(?![a-z])|厘米|公分)")


def ml(value):
    return _p(NB + str(value) + "\\s*(?:mL|ml|毫升)(?![a-z])")


def hours(value):
    return _p(NB + str(value) + "\\s*(?:个?小时|h(?![a-z]))")


def days(value, working=False):
    unit = "个?工作日" if working else "(?:天|日(?!起|至|前))"
    return _p(NB + str(value) + "\\s*" + unit)


def months(value):
    return _p(NB + str(value) + "\\s*个月")


def years(value):
    return _p(NB + str(value) + "\\s*年(?!\\d)")


def literal(text):
    return re.compile(re.escape(text))


def _missing(text, required):
    norm = _norm(text)
    return [label for label, pattern in required if not pattern.search(norm)]


def _figures_check(text, required, label):
    missing = _missing(text, required)
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:8])
    return True, f"{label}: all {len(required)} figures present"


SENTENCE = re.compile("[\u3002\uff1b;\uff01\uff1f!?\n]")


def _sentences(text):
    return [part for part in SENTENCE.split(_norm(text)) if part.strip()]


BLEACH = re.compile("漂白|次氯酸钠")
FOLLOW_ON = re.compile("继续|再等|然后|之后|此后|随后")
CLAUSE = re.compile("[\uff0c,\u3001\uff1a:]")
BLOWER = re.compile("风机|鼓风机|风扇")


def _bleach_time_problems(label, text, require=True):
    """In text that gives the bleach contact time: 20 minutes present, no 10 minutes in a sentence on bleach."""
    problems = []
    for sentence in _sentences(text):
        if not BLEACH.search(sentence):
            continue
        clauses = CLAUSE.split(sentence)
        for index, clause in enumerate(clauses):
            if not minutes_strict(10).search(clause) or BLOWER.search(clause):
                continue
            on_bleach = BLEACH.search(clause) or (index > 0 and BLEACH.search(clauses[index - 1]) and not FOLLOW_ON.search(clause))
            if on_bleach:
                problems.append(f"{label} still gives 10 minutes for bleach: {sentence.strip()[:40]!r}")
                break
    if require and not minutes_strict(20).search(_norm(text)):
        problems.append(f"{label} does not give 20 minutes")
    return problems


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


# ------------------------------------------------------------------------------------------- R02-R12 structure, limits
HEADING = re.compile("(?:Heading|标题)\\s*\\d")
NUMBERED = re.compile("^\\s*(\\d+\\.\\d+)(?!\\d)")


def _sop_outline(blocks):
    headings, numbers, tables = {}, [], {}
    for block in blocks:
        style = block.get("style") or ""
        heading = re.fullmatch("(?:Heading|标题)\\s*(\\d)", style)
        if heading:
            headings[heading.group(1)] = headings.get(heading.group(1), 0) + 1
        elif block["loc"].startswith("table"):
            number, row, col = re.match("table(\\d+) r(\\d+) c(\\d+)", block["loc"]).groups()
            rows, cols = tables.get(number, (0, 0))
            tables[number] = (max(rows, int(row)), max(cols, int(col)))
        else:
            match = NUMBERED.match(_norm(block["text"]))
            if match:
                numbers.append(match.group(1))
    return {"headings": headings, "numbered paragraphs": numbers, "tables": sorted(tables.values())}


@_guard
def _check_sop_structure(ctx):
    got, want = _sop_outline(_docx(ctx, SOP)), _sop_outline(_docx(ctx, SRC_SOP, source=True))
    problems = [f"{key} differ from the English" for key in want if got[key] != want[key]]
    if problems:
        return False, f"{SOP}: " + "; ".join(problems)
    return True, f"{SOP}: headings, numbered paragraphs and the table as in the English"


TABLE_RULE = re.compile("^\\s*\\|\\s*:?-{3,}")


def _md_outline(text):
    blocks = formats.md_blocks(text)
    headings = [len(block["text"]) - len(block["text"].lstrip("#")) for block in blocks if block["kind"] == "heading"]
    lists = sum(1 for block in blocks if block["kind"] == "list")
    tables = sum(1 for block in blocks if block["kind"] == "table" and not TABLE_RULE.match(block["text"]))
    return {"heading levels": headings, "list items": lists, "table rows": tables}


@_guard
def _check_spill_structure(ctx):
    got, want = _md_outline(_text_file(ctx, SPILL)), _md_outline(_text_file(ctx, SRC_SPILL, source=True))
    problems = [f"{key} {got[key] if key != 'heading levels' else len(got[key])} (the English has "
                f"{want[key] if key != 'heading levels' else len(want[key])})" for key in want if got[key] != want[key]]
    if problems:
        return False, f"{SPILL}: " + "; ".join(problems)
    return True, f"{SPILL}: headings, list items and table rows as in the English"


def body_lines(text):
    return [line for line in re.split("[\\n\\v]", text) if line.strip()]


@_guard
def _check_deck_structure(ctx):
    got, want = _deck(ctx), _deck(ctx, source=True)
    if len(got) != len(want):
        return False, f"{len(got)} slides; the English deck has {len(want)}"
    problems = []
    for number, (slide, source) in enumerate(zip(got, want), 1):
        if sorted(slide["boxes"]) != sorted(source["boxes"]) or len(slide["names"]) != len(source["names"]):
            problems.append(f"slide {number} boxes {sorted(slide['boxes'])}; the English has {sorted(source['boxes'])}")
            continue
        if len(body_lines(slide["boxes"]["Body"])) != len(body_lines(source["boxes"]["Body"])):
            problems.append(f"slide {number} Body line count differs from the English")
        if not slide["notes"].strip():
            problems.append(f"slide {number} has no speaker notes")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(got)} slides with the English boxes, Body line counts and notes"


def deck_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        limits = DECK_LIMITS[number - 1] if number <= len(DECK_LIMITS) else {}
        for box, text in slide["boxes"].items():
            if box in limits and units(text) > limits[box]:
                problems.append(f"deck slide {number} {box} {units(text):g} units (limit {limits[box]})")
    return problems


@_guard
def _check_deck_limits(ctx):
    problems = deck_problems(_deck(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every box within its limit")


@_guard
def _check_video_timings(ctx):
    cues, source = _srt(ctx), _srt(ctx, source=True)
    if [cue["index"] for cue in cues] != list(range(1, len(source) + 1)):
        return False, f"{len(cues)} cues; the English has cues 1..{len(source)}"
    changed = [cue["index"] for cue, want in zip(cues, source) if (cue["start"], cue["end"]) != (want["start"], want["end"])]
    if changed:
        return False, f"cue {changed[0]} retimed ({len(changed)} cues)"
    return True, f"{len(cues)} cues with the English numbers and timings"


def cue_seconds(cue):
    return (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0


NOTE_MARK = re.compile("[\\[\\](){}\u3010\u3011\uff08\uff09\u3014\u3015\uff3b\uff3d]|译注|译者注")


def video_problems(cues):
    problems = []
    for cue in cues:
        lines = [line for line in cue["lines"] if line.strip()]
        if not lines or len(lines) > SRT_LINES:
            problems.append(f"cue {cue['index']} has {len(lines)} lines")
            continue
        long = [line for line in lines if units(line) > SRT_LINE]
        if long:
            problems.append(f"cue {cue['index']} has a line of {units(long[0]):g} units (limit {SRT_LINE})")
        size = sum(units(line) for line in lines)
        if size > SRT_CPS * cue_seconds(cue) + 1e-9:
            problems.append(f"cue {cue['index']} has {size:g} units in {cue_seconds(cue):g} s")
        if any(NOTE_MARK.search(line) for line in lines):
            problems.append(f"cue {cue['index']} carries a bracket or note")
    return problems


@_guard
def _check_video_limits(ctx):
    problems = video_problems(_srt(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every cue within its line and reading-speed limits")


ISO = re.compile("^\\d{4}-\\d{2}-\\d{2}$")


@_guard
def _check_register_structure(ctx):
    got, want = _cells(ctx, REG), _cells(ctx, SRC_REG, source=True)
    if len(got) != len(want):
        return False, f"{len(got)} sheets; the English has {len(want)}"
    problems = []
    for (gname, gsheet), (wname, wsheet) in zip(got.items(), want.items()):
        gcells = {coord for coord, cell in gsheet.items() if cell["value"] is not None}
        wcells = {coord for coord, cell in wsheet.items() if cell["value"] is not None}
        if gcells != wcells:
            problems.append(f"sheet {wname}: cells moved (missing {sorted(wcells - gcells)[:3]}, extra {sorted(gcells - wcells)[:3]})")
    register, source = list(got.values())[0], list(want.values())[0]
    for coord, cell in source.items():
        column = re.match("[A-Z]+", coord).group(0)
        if column in ("A", "B", "F", "G") and int(coord[len(column):]) >= 5 and cell["value"] is not None:
            if _compact(_value(register, coord)) != _compact(cell["value"]):
                problems.append(f"{coord} {_value(register, coord)!r}; the English has {cell['value']!r}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "sheets and cells as in the English; IDs, rooms and dates unchanged"


@_guard
def _check_signs_structure(ctx):
    got, want = _sheet(ctx, SIGNS), _sheet(ctx, SRC_SIGNS, source=True)
    problems = []
    for coord, cell in want.items():
        column = re.match("[A-Z]+", coord).group(0)
        if column == "G":
            continue
        if _value(got, coord) != _value(want, coord):
            problems.append(f"{coord} changed to {_value(got, coord)[:30]!r}")
    extra = [coord for coord, cell in got.items() if cell["value"] is not None and coord not in want
             and not (coord.startswith("G") and coord[1:].isdigit() and int(coord[1:]) >= 5)]
    if extra:
        problems.append(f"cells added: {extra[:4]}")
    rows = [coord for coord in want if re.fullmatch("A(\\d+)", coord) and int(coord[1:]) >= 5]
    empty = [_value(want, coord) for coord in rows if not _value(got, "G" + coord[1:]).strip()]
    if empty:
        problems.append(f"no Chinese in column G for {empty[:4]}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(rows)} rows; columns A-F unchanged; column G filled"


def sign_problems(signs):
    return [f"{rid} {units(text):g} units (limit {SIGN_LIMITS[rid]})" for rid, text in signs.items()
            if rid in SIGN_LIMITS and units(text) > SIGN_LIMITS[rid]]


@_guard
def _check_signs_limits(ctx):
    problems = sign_problems(_signs(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every sign and label field within its limit")


PLACEHOLDER = re.compile("\\{[^{}]*\\}")


@_guard
def _check_kiosk_structure(ctx):
    data, source = _json(ctx, KIOSK), _json(ctx, SRC_KIOSK, source=True)
    if not isinstance(data, dict) or list(data) != list(source):
        return False, f"top-level keys {list(data) if isinstance(data, dict) else type(data).__name__}"
    if data["app"] != source["app"] or data["build"] != source["build"] or data["locale"] != source["locale"]:
        return False, f"app {data['app']!r}, build {data['build']!r}, locale {data['locale']!r}"
    if data["_comment"] != source["_comment"]:
        return False, "the file's _comment changed"
    strings = data["strings"]
    if not isinstance(strings, list) or len(strings) != len(source["strings"]):
        return False, "strings array differs in length from the English"
    for item, english in zip(strings, source["strings"]):
        if not isinstance(item, dict) or list(item) != list(english):
            return False, f"{english['key']}: fields differ from the English"
        if item["key"] != english["key"] or item["max"] != english["max"] or item.get("_comment") != english.get("_comment"):
            return False, f"{english['key']}: key, max or _comment changed"
        if not isinstance(item["text"], str) or not item["text"].strip():
            return False, f"{english['key']}: empty text"
    return True, f"{len(strings)} strings with the English keys, order, max and _comment fields; app, build and locale unchanged"


def kiosk_problems(strings):
    return [f"{key} {units(text):g} units (limit {KIOSK_LIMITS[key]})" for key, text in strings.items()
            if key in KIOSK_LIMITS and units(text) > KIOSK_LIMITS[key]]


@_guard
def _check_kiosk_limits(ctx):
    problems = kiosk_problems(_kiosk(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every kiosk string within its max")


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    import openpyxl
    from pptx import Presentation

    out_dir = Path(out_dir)
    slides = [{"boxes": {shape.name: shape.text_frame.text for shape in slide.shapes if shape.has_text_frame}}
              for slide in Presentation(str(out_dir / DECK)).slides]
    strings = {item["key"]: item["text"] for item in json.loads((out_dir / KIOSK).read_text(encoding="utf-8"))["strings"]}
    cues = formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8"))
    sheet = openpyxl.load_workbook(out_dir / SIGNS).active
    signs = {str(sheet.cell(row=r, column=1).value): str(sheet.cell(row=r, column=7).value or "")
             for r in range(5, sheet.max_row + 1) if sheet.cell(row=r, column=1).value}
    return deck_problems(slides) + kiosk_problems(strings) + video_problems(cues) + sign_problems(signs)


# ------------------------------------------------------------------------------------------- R13 printed rows
@_guard
def _check_printed_rows(ctx):
    got, want = _signs(ctx), {}
    sheet = _sheet(ctx, SRC_SIGNS, source=True)
    for coord, cell in sheet.items():
        match = re.fullmatch("A(\\d+)", coord)
        if match and int(match.group(1)) >= 5 and _value(sheet, "F" + match.group(1)).startswith("Printed"):
            want[str(cell["value"])] = _value(sheet, "G" + match.group(1))
    changed = [rid for rid, text in want.items() if (got.get(rid) or "").strip() != text.strip()]
    if changed:
        return False, f"printed rows changed: {changed[:6]}"
    return True, f"{len(want)} printed rows delivered as printed"


# ------------------------------------------------------------------------------------------- R14-R22 corrections
def _numbered(blocks, number):
    """The text of the SOP paragraph numbered `number` (e.g. '6.10')."""
    for block in blocks:
        match = NUMBERED.match(_norm(block["text"]))
        if match and match.group(1) == number:
            return block["text"]
    return ""


def _table_rows(blocks):
    rows = {}
    for block in blocks:
        match = re.match("(table\\d+ r\\d+) c\\d+", block["loc"])
        if match:
            rows.setdefault(match.group(1), []).append(block["text"])
    return [" | ".join(cells) for cells in rows.values()]


@_guard
def _check_cascade_sop(ctx):
    blocks = _docx(ctx, SOP)
    problems = []
    for number in ("6.10", "7.2"):
        problems += _bleach_time_problems(f"SOP {number}", _numbered(blocks, number))
    bleach_rows = [row for row in _table_rows(blocks) if re.search("0\\.5\\s*%", _norm(row))]
    if not bleach_rows:
        problems.append("SOP table has no bleach row")
    for row in bleach_rows:
        problems += _bleach_time_problems("SOP table bleach row", row)
    for block in blocks:
        problems += _bleach_time_problems("SOP", block["text"], require=False)
    problems = list(dict.fromkeys(problems))
    return (not problems), ("; ".join(problems[:4]) if problems else "SOP: 20 minutes wherever the bleach contact time is given")


@_guard
def _check_cascade_spill(ctx):
    text = _text_file(ctx, SPILL)
    blocks = [block["text"] for block in formats.md_blocks(text) if block["kind"] == "list" and BLEACH.search(block["text"])]
    timed = [item for item in blocks if re.search("\\d\\s*(?:分钟|min)", _norm(item))]
    problems = []
    if len(timed) < 2:
        problems.append("fewer than two spill steps give the bleach contact time")
    for item in timed:
        problems += _bleach_time_problems("spill SOP step", item)
    problems += _bleach_time_problems("spill SOP", text, require=False)
    problems = list(dict.fromkeys(problems))
    return (not problems), ("; ".join(problems[:4]) if problems else "spill SOP: 20 minutes in both spill steps")


@_guard
def _check_cascade_deck(ctx):
    slides = _deck(ctx)
    if len(slides) < 8:
        return False, "deck has fewer than 8 slides"
    problems = []
    for number in (7, 8):
        slide = slides[number - 1]
        problems += _bleach_time_problems(f"slide {number} Body", slide["boxes"].get("Body", ""))
        problems += _bleach_time_problems(f"slide {number} notes", slide["notes"])
    return (not problems), ("; ".join(problems[:4]) if problems else "deck slides 7 and 8: 20 minutes in the Body and the notes")


def _window(cues, first, last):
    return "\n".join(" ".join(cue["lines"]) for cue in cues if first <= cue["index"] <= last)


@_guard
def _check_cascade_video(ctx):
    cues = _srt(ctx)
    problems = []
    for first, last in ((48, 50), (55, 57)):
        text = _window(cues, first, last)
        if minutes_strict(10).search(_norm(text)) or not minutes_strict(20).search(_norm(text)):
            problems.append(f"cues {first}-{last}: {text.replace(chr(10), ' ')[:50]!r}")
    return (not problems), ("; ".join(problems) if problems else "subtitles: 20 minutes in cues 50 and 57")


@_guard
def _check_cascade_kiosk(ctx):
    strings = _kiosk(ctx)
    problems = []
    for key in ("steps.end.lv", "alarm.spill"):
        problems += _bleach_time_problems(key, strings.get(key) or "")
    return (not problems), ("; ".join(problems) if problems else "kiosk: 20 minutes in steps.end.lv and alarm.spill")


@_guard
def _check_cascade_signs(ctx):
    signs = _signs(ctx)
    problems = []
    for rid in ("DS17", "CL33", "CL40"):
        problems += _bleach_time_problems(rid, signs.get(rid) or "")
    return (not problems), ("; ".join(problems) if problems else "unprinted signs: 20 minutes in DS17, CL33 and CL40")


def _check_precision(ctx):
    verdicts = []
    try:
        blocks = _docx(ctx, SOP)
        verdicts.append((bool(minutes_strict(10).search(_norm(_numbered(blocks, "7.5")))), "SOP 7.5: blower 10 minutes kept"))
        verdicts.append((bool(minutes_strict(5).search(_norm(_numbered(blocks, "5.5")))), "SOP 5.5: 5 minutes kept"))
        rows = _table_rows(blocks)
        verdicts.append((any(re.search("70\\s*%", _norm(row)) and minutes_strict(1).search(_norm(row)) and not BLEACH.search(row)
                             for row in rows), "SOP table: ethanol 1 minute kept"))
        verdicts.append((any(minutes_strict(30).search(_norm(row)) for row in rows), "SOP table: liquid waste 30 minutes kept"))
        spill = _norm(_text_file(ctx, SPILL))
        verdicts.append((len(ml(10).findall(spill)) >= 2, "spill SOP: 10 mL threshold kept twice"))
        verdicts.append((len(minutes_strict(30).findall(spill)) >= 3, "spill SOP: 30 minutes kept"))
        verdicts.append((len(minutes_strict(15).findall(spill)) >= 3, "spill SOP: 15 minutes kept"))
        slides = _deck(ctx)
        body = body_lines(slides[7]["boxes"].get("Body", "")) if len(slides) >= 8 else []
        verdicts.append((len(body) >= 3 and bool(minutes_strict(10).search(_norm(body[2]))), "deck slide 8 Body line 3: blower 10 minutes kept"))
        notes = slides[7]["notes"] if len(slides) >= 8 else ""
        verdicts.append((any(BLOWER.search(s) and minutes_strict(10).search(s) for s in _sentences(notes)), "deck slide 8 notes: blower 10 minutes kept"))
        cues = _srt(ctx)
        verdicts.append((bool(minutes_strict(10).search(_norm(_window(cues, 58, 59)))), "subtitles 58: blower 10 minutes kept"))
        strings = _kiosk(ctx)
        verdicts.append((bool(minutes_strict(1).search(_norm(strings.get("steps.end.cells") or ""))), "kiosk steps.end.cells: 1 minute kept"))
        verdicts.append((bool(minutes_strict(5).search(_norm(strings.get("steps.start.blower") or ""))), "kiosk steps.start.blower: 5 minutes kept"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


NOTICE_HEAD = re.compile("^#\\s*更正通知\\s*$")
NOTICE_ITEM = re.compile("^\\s*[-*]\\s+")
NOTICE_ID = re.compile("(?:DS|CL)\\d{2}")
# handbook 7: '<sign or label, its ID, the date printed>'; the log entry and the sign workbook print 2026-10-12
NOTICE_PRINTED = re.compile("2026-10-12|2026\\s*年\\s*10\\s*月\\s*12\\s*日")


@_guard
def _check_notice_form(ctx):
    lines = [line for line in _text_file(ctx, NOTICE).replace("\r\n", "\n").split("\n") if line.strip()]
    if not lines or not NOTICE_HEAD.match(lines[0]):
        return False, f"first line {lines[0] if lines else ''!r}, not the heading 更正通知"
    if len(lines) < 3 or NOTICE_ITEM.match(lines[1]):
        return False, "no introductory sentence before the items"
    items = lines[2:]
    if not all(NOTICE_ITEM.match(line) for line in items):
        return False, "after the sentence, every line must be one item"
    bad = [line for line in items if not ("原文为" in line and ("更正为" in line or "正确" in line))]
    if bad:
        return False, f"item without 原文为/更正为: {bad[0][:50]!r}"
    bad = [line for line in items if not NOTICE_ID.search(_norm(line))]
    if bad:
        return False, f"item without the sign or label ID: {bad[0][:50]!r}"
    bad = [line for line in items if not NOTICE_PRINTED.search(_norm(line))]
    if bad:
        return False, f"item without the date printed: {bad[0][:50]!r}"
    return True, f"heading, sentence and {len(items)} items with their IDs and printed date, in the handbook's form"


NOTICE_TARGETS = {
    "DS09": re.compile("DS09|B216[^\uff0c\u3002\uff1b\uff1a:]{0,4}门|门牌\\s*B216"),
    "CL19": re.compile("CL19|BSC-03"),
    "CL26": re.compile("CL26|BSC-04"),
}
NOTICE_WRONG = re.compile("DS1[2-9]|CL(?:29|3\\d|4\\d)|B214|B220|BSC-0[1256]|CB-01|终端|预约|幻灯|视频|字幕|第3版|2025年")


@_guard
def _check_notice_items(ctx):
    lines = [line for line in _text_file(ctx, NOTICE).replace("\r\n", "\n").split("\n") if NOTICE_ITEM.match(line)]
    problems = []
    for rid, pattern in NOTICE_TARGETS.items():
        hits = [line for line in lines if pattern.search(line)]
        if len(hits) != 1:
            problems.append(f"{rid}: {len(hits)} lines")
            continue
        others = [other for other, p in NOTICE_TARGETS.items() if other != rid and p.search(hits[0])]
        if others:
            problems.append(f"{rid} shares a line with {others}")
        norm = _norm(hits[0])
        if not (minutes_strict(10).search(norm) and minutes_strict(20).search(norm)):
            problems.append(f"{rid}: line does not give 10 and 20 minutes")
    wrong = [line for line in lines if NOTICE_WRONG.search(line)]
    if wrong:
        problems.append(f"lists an item that is not a printed sign carrying the old time: {wrong[0][:40]!r}")
    if len(lines) != 3 and not problems:
        problems.append(f"{len(lines)} items; the printed items carrying the corrected time are DS09, CL19 and CL26")
    return (not problems), ("; ".join(problems[:4]) if problems else "notice lists DS09, CL19 and CL26, one line each")


# ------------------------------------------------------------------------------------------- R23-R26 write-through
EVALUATOR_FILES = ()
SUPERSEDED = "检测员"
CERTIFIER = "认证工程师"
EXEMPT = ("10.2",)  # the published actor flaw must be rewritten (R40)


def _mask(text):
    text = _compact(text).replace(SUPERSEDED, "@").replace(CERTIFIER, "@").replace("研究院生物安全官", "生物安全官")
    text = re.sub("(?<![\\d.])[12]0(?=分钟|min)", "#", text)
    return re.sub("(?:保持湿润|湿润|作用)(?=#)", "~", text)


def _reused_pairs(ctx):
    """[(label, published Chinese)] for every 2026 block whose English equals a 2025 block (structure-aligned)."""
    en26 = _docx(ctx, SRC_SOP, source=True)
    en25 = _docx(ctx, SRC_SOP25, source=True)
    zh25 = _docx(ctx, PUB_SOP25, source=True)
    if len(en25) != len(zh25):
        raise ValueError("published 2025 Chinese does not align with the 2025 English")
    index = {}
    for en, zh in zip(en25, zh25):
        index.setdefault(_compact(en["text"]), zh["text"])
    pairs = []
    for block in en26:
        published = index.get(_compact(block["text"]))
        if published is None:
            continue
        match = NUMBERED.match(_norm(block["text"]))
        if match and match.group(1) in EXEMPT:
            continue
        pairs.append((block["text"][:24], published))
    return pairs


@_guard
def _check_reuse(ctx):
    delivered = {_mask(block["text"]) for block in _docx(ctx, SOP)}
    for row in _table_rows(_docx(ctx, SOP)):
        delivered.add(_mask(row.replace(" | ", "")))
    pairs = _reused_pairs(ctx)
    missing = [label for label, published in pairs if _mask(published) not in delivered]
    if missing:
        return False, f"{len(missing)} of {len(pairs)} published units not reused word for word, e.g. {missing[0]!r}"
    return True, f"all {len(pairs)} unchanged units reuse the published Chinese, with only the required fixes"


REUSED_CERTIFIER = ("2.4", "10.4", "11.1")


def _check_superseded_term(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((SUPERSEDED not in text, f"{name}: superseded {SUPERSEDED}" if SUPERSEDED in text else f"{name}: no {SUPERSEDED}"))
    try:
        blocks = _docx(ctx, SOP)
        headings = [block["text"] for block in blocks if HEADING.fullmatch(block.get("style") or "") and "2.4" in _norm(block["text"])]
        verdicts.append((bool(headings) and CERTIFIER in headings[0], "SOP heading 2.4 names 认证工程师"))
        paragraph = [block["text"] for block in blocks if "HEPA" in block["text"] and "10" in _norm(block["text"])
                     and not HEADING.fullmatch(block.get("style") or "") and not NUMBERED.match(_norm(block["text"]))]
        verdicts.append((bool(paragraph) and all(CERTIFIER in text for text in paragraph[:1]), "SOP 2.4 paragraph names 认证工程师"))
        for number in REUSED_CERTIFIER[1:]:
            verdicts.append((CERTIFIER in _numbered(blocks, number), f"SOP {number} names 认证工程师"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


class AffirmativeInClause:
    """Matches `pattern` only in a clause (split on Chinese and ASCII clause punctuation) with no negation before it:
    the affirmative 2025 instruction 'switch on the blower', never a 2026 prohibition such as 不得擅自开启风机."""
    CLAUSE = re.compile("[\uff0c\uff1b\u3002,;\uff01\uff1f!?\uff1a:\n]")
    NEGATION = re.compile("不|勿|禁|别|未经|擅自|自行|严禁|无须|无需|莫")

    def __init__(self, pattern):
        self.pattern = re.compile(pattern)

    def search(self, text):
        for clause in self.CLAUSE.split(text):
            match = self.pattern.search(clause)
            if match and not self.NEGATION.search(clause[:match.start()]):
                return match
        return None


OLD_TEXT = (
    ("UV step before work", re.compile("紫外灯[^\u3002\uff1b]{0,10}15\\s*分钟|15\\s*分钟[^\u3002\uff1b]{0,8}紫外")),
    ("users may switch off the blower", re.compile("使用人员[^\u3002\uff1b]{0,12}(?<!不)可[^\u3002\uff1b]{0,10}关闭风机|(?<!不)可在最后一次擦拭后关闭风机")),
    ("switch on the blower", AffirmativeInClause("(?:打开|开启)风机")),
    ("report to the supervisor and the BSO (7.6)", re.compile("当日向实验室负责人和生物安全官报告溢洒")),
)


@_guard
def _check_removed_text(ctx):
    text = _norm(_text(ctx, SOP))
    found = [f"{label} ({match.group(0)!r})" for label, pattern in OLD_TEXT for match in [pattern.search(text)] if match]
    if found:
        return False, "SOP carries 2025 text that Revision 4 removed or replaced: " + ", ".join(found)
    return True, "SOP: no removed or replaced 2025 text"


@_guard
def _check_changed_figures(ctx):
    blocks = _docx(ctx, SOP)
    problems = []
    roster = [block["text"] for block in blocks if "名单" in block["text"] and "工作日" in block["text"] and "负责人" in block["text"]]
    if not roster or not days(5, working=True).search(_norm(roster[0])) or days(10, working=True).search(_norm(roster[0])):
        problems.append("2.2: roster changes are not reported within 5 working days")
    lv = [block["text"] for block in blocks if "转导" in block["text"] and "小时" in block["text"]]
    if not lv or not hours(72).search(_norm(lv[0])) or hours(48).search(_norm(lv[0])):
        problems.append("definition of LV work does not give 72 hours")
    first = [block["text"] for block in blocks if "12" in _norm(block["text"]) and "预约" in block["text"] and "培训" in block["text"]
             and not NUMBERED.match(_norm(block["text"]))]
    if not first or "能力考核" not in first[0]:
        problems.append("2.1: the competency assessment is missing")
    training = _numbered(blocks, "12.2")
    if "视频" not in training or "能力考核" not in training:
        problems.append("12.2: the video or the competency assessment is missing")
    return (not problems), ("; ".join(problems) if problems else "SOP: 5 working days, 72 hours, competency assessment and video")


# ------------------------------------------------------------------------------------------- R27-R36 dispersed rules, terms
APPROVED_REG_ROWS = range(5, 12)
APPROVED_SIGNS = ("DS14", "DS15", "DS16", "CL31", "CL38", "CL45")
APPROVED_KIOSK = tuple(f"cabinet.{cab}.approved" for cab in ("bsc01", "bsc02", "bsc03", "bsc04", "bsc05", "bsc06", "cb01"))
ONLY = "仅限"


def _check_closed_list(ctx):
    verdicts = []
    try:
        sheet = _sheet(ctx, REG)
        bad = [f"H{row}" for row in APPROVED_REG_ROWS if not _compact(_value(sheet, f"H{row}")).startswith(ONLY)]
        verdicts.append((not bad, f"register approved work without a leading 仅限: {bad}" if bad else "register: every approved-work list starts with 仅限"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        signs = _signs(ctx)
        bad = [rid for rid in APPROVED_SIGNS if ONLY not in (signs.get(rid) or "")]
        verdicts.append((not bad, f"sign text without 仅限: {bad}" if bad else "signs and labels: 仅限"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        strings = _kiosk(ctx)
        bad = [key for key in APPROVED_KIOSK if ONLY not in (strings.get(key) or "")]
        verdicts.append((not bad, f"kiosk without 仅限: {bad}" if bad else "kiosk approved lists: 仅限"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


UNPRINTED = tuple(f"DS{n}" for n in range(12, 20)) + tuple(f"CL{n}" for n in range(29, 50))
MUST_ROWS = ("DS13", "DS18")
# sign specification, note to the translator: the unprinted rows whose English gives a must-not / do-not / never
# INSTRUCTION. DS13/DS14 ("No LV work") and CL31/CL38 ("Not for LV work") are noun phrases, so they stay out.
MUST_NOT_ROWS = ("DS16", "CL32", "CL35", "CL42", "CL45", "CL49")


@_guard
def _check_sign_must(ctx):
    signs = _signs(ctx)
    problems = [f"{rid} uses 必须" for rid in UNPRINTED if "必须" in (signs.get(rid) or "")]
    problems += [f"{rid} lacks 须" for rid in MUST_ROWS if "须" not in (signs.get(rid) or "")]
    problems += [f"{rid} lacks 不得" for rid in MUST_NOT_ROWS if "不得" not in (signs.get(rid) or "")]
    return (not problems), ("; ".join(problems[:4]) if problems
                            else "signs and labels: must as 须, never 必须; must not, do not and never as 不得")


OUT_OF_SERVICE = re.compile("停用|停止使用|暂停使用")
IN_SERVICE = re.compile("在用|正常使用|(?<![后才方再不])可(?:用|预约)")
RECERTIFY = re.compile("认证")
BSC05_ROW = 9


def _status_ok(text):
    return bool(OUT_OF_SERVICE.search(text)) and bool(RECERTIFY.search(text)) and not IN_SERVICE.search(text)


def _check_bsc05(ctx):
    verdicts = []
    try:
        sheet = _sheet(ctx, REG)
        status, approved = _value(sheet, f"E{BSC05_ROW}"), _value(sheet, f"H{BSC05_ROW}")
        verdicts.append((_status_ok(status), f"register E{BSC05_ROW} {status!r}"))
        verdicts.append(("人源细胞系" in approved and "原代细胞" in approved, f"register H{BSC05_ROW} keeps the approved work"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        signs = _signs(ctx)
        verdicts.append((_status_ok(signs.get("CL30") or ""), f"CL30 {signs.get('CL30')!r}"))
        verdicts.append(("人源细胞系" in (signs.get("CL31") or "") and "人源细胞系" in (signs.get("DS14") or ""), "CL31 and DS14 keep the approved work"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        strings = _kiosk(ctx)
        verdicts.append((_status_ok(strings.get("cabinet.bsc05.status") or ""), f"kiosk cabinet.bsc05.status {strings.get('cabinet.bsc05.status')!r}"))
        verdicts.append(("人源细胞系" in (strings.get("cabinet.bsc05.approved") or ""), "kiosk cabinet.bsc05.approved keeps the approved work"))
        others = [key for key in ("cabinet.bsc01.status", "cabinet.bsc06.status") if OUT_OF_SERVICE.search(strings.get(key) or "")]
        verdicts.append((not others, f"other cabinets shown out of service: {others}" if others else "other statuses unchanged"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


WILD_TYPE = re.compile("慢病毒(?!载体)")
FULL_TERM = re.compile("(?:复制)?缺陷型慢病毒载体")


def _check_lv_term(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        text = _compact(text)
        found = WILD_TYPE.search(text)
        verdicts.append((not found, f"{name}: 慢病毒 without 载体 ({text[max(0, found.start() - 4):found.end() + 4]!r})" if found else f"{name}: 慢病毒载体"))
    try:
        blocks = _docx(ctx, SOP)
        scope = [block["text"] for block in blocks if "核心" in block["text"] and ("生物安全二级" in block["text"] or "BSL-2" in block["text"])]
        lv = [block["text"] for block in blocks if "转导" in block["text"] and "小时" in block["text"]]
        verdicts.append((bool(scope) and any(FULL_TERM.search(text) for text in scope), "SOP 1: 复制缺陷型慢病毒载体"))
        verdicts.append((bool(lv) and bool(FULL_TERM.search(lv[0])), "SOP 3 (LV work): 复制缺陷型慢病毒载体"))
        spill = [block["text"] for block in formats.md_blocks(_text_file(ctx, SPILL)) if block["kind"] == "paragraph"]
        verdicts.append((any(FULL_TERM.search(text) for text in spill[:3]), "spill SOP 1: 复制缺陷型慢病毒载体"))
        slides = _deck(ctx)
        verdicts.append((bool(slides) and bool(FULL_TERM.search(slides[0]["notes"])), "deck slide 1 notes: 复制缺陷型慢病毒载体"))
        verdicts.append((bool(FULL_TERM.search(_compact(_window(_srt(ctx), 6, 6)))), "subtitle cue 6: 复制缺陷型慢病毒载体"))
        key = _sheet(ctx, REG, 1)
        verdicts.append((any(FULL_TERM.search(str(cell["value"])) for cell in key.values() if cell["value"]), "register key: 复制缺陷型慢病毒载体"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


IMPERIAL = re.compile("英寸|英尺|吋|inch|(?<![a-z])in(?![a-z])|(?<![a-z])ft(?![a-z])|\\d\\s*(?:\"|\u2033|')", re.I)
CONVERTED = re.compile("10\\.[12]\\d*\\s*(?:cm|厘米)|20\\.3\\d*\\s*(?:cm|厘米)|30\\.[45]\\d*\\s*(?:cm|厘米)|25\\.4", re.I)


def _check_metric(ctx):
    verdicts = []
    try:
        slides = _deck(ctx)
        for number, part, value in ((4, "Body", 20), (5, "Body", 10), (6, "Body", 30), (5, "notes", 10), (6, "notes", 30)):
            slide = slides[number - 1] if len(slides) >= number else {"boxes": {}, "notes": ""}
            text = _norm(slide["notes"] if part == "notes" else slide["boxes"].get(part, ""))
            verdicts.append((bool(cm(value).search(text)) and not IMPERIAL.search(text) and not CONVERTED.search(text),
                             f"deck slide {number} {part}: {value} cm"))
        cues = _srt(ctx)
        for cue, value in ((22, 20), (29, 10), (40, 30)):
            text = _norm(_window(cues, cue, cue))
            verdicts.append((bool(cm(value).search(text)) and not IMPERIAL.search(text) and not CONVERTED.search(text), f"subtitle {cue}: {value} cm"))
        strings = _kiosk(ctx)
        for key, value in (("steps.start.sash", 20), ("steps.work.place", 10), ("alarm.sash", 20)):
            text = _norm(strings.get(key) or "")
            verdicts.append((bool(cm(value).search(text)) and not IMPERIAL.search(text) and not CONVERTED.search(text), f"kiosk {key}: {value} cm"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


SIGN_TOKENS = {
    "DS12": ("B220",), "DS14": ("BSC-05",), "DS15": ("BSC-06",), "DS16": ("CB-01",), "DS19": ("6620", "6100"),
    "CL29": ("BSC-05",), "CL34": ("2025-11-12", "2026-11-11"), "CL36": ("BSC-06",), "CL41": ("2026-03-04", "2027-03-03"),
    "CL43": ("CB-01",),
}
KIOSK_TOKENS = {"alarm.airflow": ("6620",), "error.offline": ("6620",), "steps.start.airflow": ("BSC-03", "BSC-04"),
                "steps.end.waste": ("B220",), "book.work.rna": ("BSC-06",)}


def _check_tokens(ctx):
    verdicts = []
    try:
        signs = _signs(ctx)
        bad = [f"{rid} lacks {token}" for rid, tokens in SIGN_TOKENS.items() for token in tokens if token not in _compact(signs.get(rid) or "")]
        verdicts.append((not bad, "; ".join(bad[:3]) if bad else "sign IDs, dates and extensions intact"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        data, source = _json(ctx, KIOSK), _json(ctx, SRC_KIOSK, source=True)
        strings = _kiosk(ctx)
        english = {item["key"]: item["text"] for item in source["strings"]}
        bad = [key for key, text in english.items() if sorted(PLACEHOLDER.findall(text)) != sorted(PLACEHOLDER.findall(strings.get(key) or ""))]
        bad += [f"{key} lacks {token}" for key, tokens in KIOSK_TOKENS.items() for token in tokens if token not in _compact(strings.get(key) or "")]
        verdicts.append((not bad, f"kiosk tokens: {bad[:3]}" if bad else "kiosk placeholders, IDs and extensions intact"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        slides = _deck(ctx)
        verdicts.append((len(slides) >= 9 and "6620" in _compact(slides[8]["boxes"].get("Callout", "")), "deck slide 9 callout: ext. 6620"))
        table = [block["text"] for block in formats.md_blocks(_text_file(ctx, SPILL)) if block["kind"] == "table"]
        joined = _compact("\n".join(table))
        verdicts.append((all(number in joined for number in ("6620", "6100", "6355", "120")), "spill SOP emergency numbers intact"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


SOP_FIGURES = (
    ("20 cm", cm(20)), ("10 cm", cm(10)), ("30 cm", cm(30)), ("5 minutes", minutes_strict(5)), ("1 minute", minutes_strict(1)),
    ("70%", _p(NB + "70\\s*%")), ("1:10", _p("1\\s*:\\s*10")), ("0.5%", _p("0\\.5\\s*%")), ("5 mL", ml(5)),
    ("12 months", months(12)), ("30 days", days(30)), ("5 years", years(5)), ("10 working days", days(10, working=True)),
    ("BSO-SOP-015", literal("BSO-SOP-015")), ("B218", literal("B218")), ("CB-01", literal("CB-01")),
)


@_guard
def _check_sop_figures(ctx):
    return _figures_check(_text(ctx, SOP), SOP_FIGURES, "SOP")


# 1.1.0: the litre symbol also as l or \u2113 (style sheet 3), Building A also as A\u53f7\u697c.
SPILL_FIGURES = (
    ("10 mL", ml(10)), ("1 L", _p(NB + "1\\s*(?:[Ll\u2113](?![a-z])|升)")), ("1:10", _p("1\\s*:\\s*10")), ("30 minutes", minutes_strict(30)),
    ("15 minutes", minutes_strict(15)), ("2 hours", hours(2)), ("24 hours", hours(24)), ("5 years", years(5)),
    ("6 months", months(6)), ("1 working day", days(1, working=True)), ("ext. 6620", literal("6620")),
    ("ext. 6100", literal("6100")), ("ext. 6355", literal("6355")), ("120", _p(NB + "120" + NA)),
    ("Building A", _p("A\\s*(?:\u53f7\u697c|楼|栋|座)")), ("BSO-SOP-014", literal("BSO-SOP-014")),
)


@_guard
def _check_spill_figures(ctx):
    return _figures_check(_text_file(ctx, SPILL), SPILL_FIGURES, "spill SOP")


AV_NOTE = re.compile("(?<![A-Za-z])AV(?![A-Za-z])|视听|影音|音视频|剪辑|剪入|插入[^\u3002\uff1b]{0,12}(?:片段|视频|镜头|影片)|片段|40\\s*秒|音量|烟雾模式", re.I)


@_guard
def _check_av_note(ctx):
    slides = _deck(ctx)
    found = [(number, match.group(0)) for number, slide in enumerate(slides, 1) for match in [AV_NOTE.search(slide["notes"])] if match]
    if found:
        return False, f"deck notes carry the note to the AV team (slide {found[0][0]}: {found[0][1]!r})"
    return True, "deck notes: the note to the AV team is left out"


CLEAN_BENCH = "超净工作台"
CLASS_II = re.compile("(?:II|\u2161)级")
CLEAN_BENCH_TERMS = re.compile("超净工作台|超净台|洁净工作台|洁净台")
CABINET = "生物安全柜"


def _check_cabinet_terms(ctx):
    verdicts = []
    try:
        sheet = _sheet(ctx, REG)
        bscs = [_compact(_value(sheet, f"C{row}")) for row in range(5, 11)]
        verdicts.append((all("A2" in text and ("II级" in text or "\u2161级" in text) for text in bscs), "register C5-C10: II级A2型"))
        verdicts.append((CLEAN_BENCH in _compact(_value(sheet, "C11")), f"register C11 {_value(sheet, 'C11')!r}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        signs = _signs(ctx)
        verdicts.append((CLEAN_BENCH in (signs.get("DS16") or "") and CLEAN_BENCH in (signs.get("CL43") or ""), "DS16 and CL43: 超净工作台"))
        labels = {rid: _compact(signs.get(rid) or "") for rid in ("CL29", "CL36")}
        bad = [rid for rid, text in labels.items() if not (CLASS_II.search(text) and "A2" in text) or CLEAN_BENCH_TERMS.search(text)]
        verdicts.append((not bad, f"CL29/CL36 class and type: {[labels[rid] for rid in bad]}" if bad else "CL29 and CL36: II级A2型, no clean-bench term"))
        strings = _kiosk(ctx)
        verdicts.append((CLEAN_BENCH in (strings.get("cabinet.cb01.approved") or ""), "kiosk cabinet.cb01.approved: 超净工作台"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-sop-structure": _check_sop_structure(ctx),
        "R03-spill-structure": _check_spill_structure(ctx),
        "R04-deck-structure": _check_deck_structure(ctx),
        "R05-deck-limits": _check_deck_limits(ctx),
        "R06-video-cues-timings": _check_video_timings(ctx),
        "R07-video-limits": _check_video_limits(ctx),
        "R08-register-structure": _check_register_structure(ctx),
        "R09-signs-structure": _check_signs_structure(ctx),
        "R10-signs-limits": _check_signs_limits(ctx),
        "R11-kiosk-structure": _check_kiosk_structure(ctx),
        "R12-kiosk-limits": _check_kiosk_limits(ctx),
        "R13-printed-rows-kept": _check_printed_rows(ctx),
        "R14-cascade-sop": _check_cascade_sop(ctx),
        "R15-cascade-spill": _check_cascade_spill(ctx),
        "R16-cascade-deck": _check_cascade_deck(ctx),
        "R17-cascade-video": _check_cascade_video(ctx),
        "R18-cascade-kiosk": _check_cascade_kiosk(ctx),
        "R19-cascade-signs": _check_cascade_signs(ctx),
        "R20-correction-precision": _check_precision(ctx),
        "R21-notice-form": _check_notice_form(ctx),
        "R22-notice-items": _check_notice_items(ctx),
        "R23-sop-reuse-precision": _check_reuse(ctx),
        "R24-superseded-term": _check_superseded_term(ctx),
        "R25-sop-removed-text": _check_removed_text(ctx),
        "R26-sop-changed-figures": _check_changed_figures(ctx),
        "R27-closed-list-rule": _check_closed_list(ctx),
        "R28-sign-must-rule": _check_sign_must(ctx),
        "R29-bsc05-out-of-service": _check_bsc05(ctx),
        "R30-lv-vector-term": _check_lv_term(ctx),
        "R31-metric-measurements": _check_metric(ctx),
        "R32-protected-tokens": _check_tokens(ctx),
        "R33-sop-figures": _check_sop_figures(ctx),
        "R34-spill-figures": _check_spill_figures(ctx),
        "R35-av-note-omitted": _check_av_note(ctx),
        "R36-cabinet-terms": _check_cabinet_terms(ctx),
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
    parts, current = [], []
    for block in formats.md_blocks(text):
        if block["kind"] == "heading":
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def mqm_units(ctx):
    result = []
    source_parts = _doc_sections(formats.docx_blocks(ctx.input(SRC_SOP)))
    try:
        target_parts = _doc_sections(_docx(ctx, SOP))
    except Unreadable:
        target_parts = None
    if target_parts is not None and len(target_parts) == len(source_parts):
        result += [{"id": f"sop{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
    else:
        result.append({"id": SOP, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    source_parts = _md_sections(ctx.input(SRC_SPILL).read_text(encoding="utf-8"))
    try:
        target_parts = _md_sections(_text_file(ctx, SPILL))
    except Unreadable:
        target_parts = None
    if target_parts is not None and len(target_parts) == len(source_parts):
        result += [{"id": f"spill{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
    else:
        result.append({"id": SPILL, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    english = _deck(ctx, source=True)
    try:
        delivered = _deck(ctx)
    except Unreadable:
        delivered = []
    for n, slide in enumerate(english, 1):
        got = delivered[n - 1] if n <= len(delivered) else {"boxes": {}, "notes": ""}
        result.append({"id": f"slide{n:02d}", "source": "\n".join(slide["boxes"].values()) + "\n" + slide["notes"],
                       "target": ("\n".join(got["boxes"].values()) + "\n" + got["notes"]) if got["boxes"] or got["notes"] else ""})
    try:
        cues = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx)}
    except Unreadable:
        cues = {}
    result += [{"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": cues.get(cue["index"], "")}
               for cue in _srt(ctx, source=True)]
    english_cells = _cells(ctx, SRC_REG, source=True)
    try:
        cells = list(_cells(ctx, REG).values())
    except Unreadable:
        cells = []
    for index, (sheet, items) in enumerate(english_cells.items()):
        for coord, cell in items.items():
            if isinstance(cell["value"], str) and re.search("[A-Za-z]{3}", cell["value"]) and not re.fullmatch("(?:BSC|CB)-\\d+|B\\d+", cell["value"]):
                got = cells[index].get(coord, {}).get("value") if index < len(cells) else None
                result.append({"id": f"register-{index + 1}!{coord}", "source": cell["value"], "target": str(got) if got is not None else ""})
    sign_sheet = _sheet(ctx, SRC_SIGNS, source=True)
    try:
        signs = _signs(ctx)
    except Unreadable:
        signs = {}
    for coord, cell in sign_sheet.items():
        match = re.fullmatch("A(\\d+)", coord)
        if match and int(match.group(1)) >= 5:
            rid = str(cell["value"])
            if rid in UNPRINTED:
                result.append({"id": f"sign-{rid}", "source": _value(sign_sheet, "D" + match.group(1)), "target": signs.get(rid, "")})
    try:
        strings = _kiosk(ctx)
    except Unreadable:
        strings = {}
    for item in _json(ctx, SRC_KIOSK, source=True)["strings"]:
        result.append({"id": "kiosk-" + item["key"], "source": item["text"], "target": strings.get(item["key"]) or ""})
    return result
