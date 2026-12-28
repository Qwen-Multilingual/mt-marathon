"""Deterministic checks and MQM unit alignment for ballast-water-en-zh.

One counting rule is implemented here, units(): a character of East Asian Width W or F counts 1, any other character
1/2 (panel text specification BH-EC-TS-07 section 1, card layout sheet, subtitle specification section 2). build.py
enforces the same limits on the golden package and the alternatives through limit_problems().
Non-ASCII characters in string literals are written as escapes (the readable source is kept by the author).
"""
import json
import re
import unicodedata
from collections import Counter
from pathlib import Path

from tools.mtm import formats

MANUAL = "om-manual-rev-b.zh-CN.docx"
ALARMS = "alarm-list.zh-CN.xlsx"
HMI = "hmi-texts.zh-CN.json"
CARD = "quick-card.zh-CN.docx"
SRT = "training-video.zh-CN.srt"
GUIDE = "ballast-record-guidance.zh-CN.docx"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (MANUAL, ALARMS, HMI, CARD, SRT, GUIDE, QUERIES)
CHINESE = (MANUAL, ALARMS, HMI, CARD, SRT, GUIDE)
SRC_MANUAL = "manual/om-manual-rev-b.en.docx"
SRC_ALARMS = "panel/alarm-event-list-rev-b.en.xlsx"
SRC_HMI = "panel/hmi-texts.en.json"
SRC_CARD = "card/quick-card.en.docx"
SRC_SRT = "training/training-video-captions.en.srt"
SRC_GUIDE = "uscg/us-ballast-water-guidance.en.docx"
REV_A_EN = "published/om-manual-rev-a.en.docx"
REV_A_ZH = "published/om-manual-rev-a.zh-CN.docx"
ALARMS_A_EN = "published/alarm-list-rev-a.en.xlsx"
ALARMS_A_ZH = "published/alarm-list-rev-a.zh-CN.xlsx"

# ------------------------------------------------------------------------------------------- packet limits
ALARM_LIMITS = {"C": 18, "D": None, "E": 88}          # BH-EC-TS-07 section 2: message, cause (none), action
HMI_LIMITS = {"mode.": 6, "btn.": 6, "menu.": 8, "status.": 20, "dlg.": 66}   # BH-EC-TS-07 section 3
CARD_LIMITS = {"title": 40, "subtitle": 44, "heading": 22, "step": 44, "footer": 60}   # card layout sheet
SRT_LINE, SRT_LINES, SRT_CPS = 16, 2, 9               # subtitle specification section 2


def units(text):
    """BH-EC-TS-07 section 1: East Asian Width W or F counts 1, anything else 1/2; line breaks count nothing."""
    return sum(1.0 if unicodedata.east_asian_width(ch) in "WF" else 0.5 for ch in text if ch not in "\n\r")


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans({**{ord(a): b for a, b in zip("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0d\uff1e", "0123456789:.%->")}, ord("\u2103"): "\u00b0C"})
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


def _path(ctx, name, source):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    return path


def _docx(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        blocks = formats.docx_blocks(path)
        _add_outline(path, blocks)
        return blocks
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as DOCX: {type(exc).__name__}") from None


# hv-r2 1.2.0 (R02): a heading is read from its style name (Heading n, \u6807\u9898 n), the style it is based on, or an outline
# level (w:outlineLvl, on the paragraph or its style chain); a list item from its list style name (own or based on) or,
# failing that, its numbering (w:numPr, bullet or number by the numbering format).
W = formats.W


def _style_chain(style):
    seen = set()
    while style is not None and id(style.element) not in seen:
        seen.add(id(style.element))
        yield style
        style = style.base_style


def _ppr_child(element, tag):
    ppr = element.find(W + "pPr")
    return ppr.find(W + tag) if ppr is not None else None


def _numbering_formats(document):
    """{numId: {ilvl: numFmt}} of the document's numbering part, or {} without one."""
    try:
        numbering = document.part.numbering_part.element
    except Exception:
        return {}
    abstract = {}
    for node in numbering.findall(W + "abstractNum"):
        abstract[node.get(W + "abstractNumId")] = {
            level.get(W + "ilvl"): (level.find(W + "numFmt").get(W + "val") if level.find(W + "numFmt") is not None else None)
            for level in node.findall(W + "lvl")}
    result = {}
    for node in numbering.findall(W + "num"):
        ref = node.find(W + "abstractNumId")
        if ref is not None:
            result[node.get(W + "numId")] = abstract.get(ref.get(W + "val"), {})
    return result


def _outline_level(element):
    """1-9 for an outline level 0-8, 0 for body text (9), None where the element sets none."""
    node = _ppr_child(element, "outlineLvl")
    if node is None or not (node.get(W + "val") or "").isdigit():
        return None
    value = int(node.get(W + "val"))
    return value + 1 if value < 9 else 0


def _paragraph_outline(paragraph, formats_by_num):
    """(heading level or 0, 'bullet', 'number' or None) of a body paragraph."""
    level = _outline_level(paragraph._p)
    chain = list(_style_chain(paragraph.style)) if paragraph.style is not None else []
    if level is None:
        for style in chain:
            match = HEADING.fullmatch(style.name or "")
            level = int(match.group(1)) if match else _outline_level(style.element)
            if level is not None:
                break
    if level:
        return level, None
    names = [style.name or "" for style in chain]
    if any("List Bullet" in name for name in names):
        return 0, "bullet"
    if any("List Number" in name for name in names):
        return 0, "number"
    # The numbering before the generic 'List' name: a 'List Paragraph' with bullet numbering is a bullet.
    for element in [paragraph._p] + [style.element for style in chain]:
        numbering = _ppr_child(element, "numPr")
        num_id = numbering.find(W + "numId") if numbering is not None else None
        if num_id is None:
            continue
        if num_id.get(W + "val") in (None, "0") or num_id.get(W + "val") not in formats_by_num:
            break
        ilvl = numbering.find(W + "ilvl")
        kind = formats_by_num[num_id.get(W + "val")].get(ilvl.get(W + "val") if ilvl is not None else "0")
        return 0, ("bullet" if kind == "bullet" else "number")
    if any("List" in name for name in names):
        return 0, "number"
    return 0, None


def _add_outline(path, blocks):
    """Adds 'level' and 'list' to every body-paragraph block of formats.docx_blocks (same paragraphs, same order)."""
    import docx
    from docx.text.paragraph import Paragraph

    document = docx.Document(str(path))
    formats_by_num = _numbering_formats(document)
    outline = [_paragraph_outline(Paragraph(child, document), formats_by_num)
               for child in document.element.body.iterchildren()
               if child.tag == W + "p" and formats._ptext(child).strip()]
    paragraphs = [block for block in blocks if re.fullmatch(r"p\d+", block["loc"])]
    if len(paragraphs) != len(outline):
        return
    for block, (level, kind) in zip(paragraphs, outline):
        block["level"], block["list"] = level, kind


def _rows(ctx, name, source=False):
    """[[A..E values as str]] of sheet Alarms from row 2; raises Unreadable without that sheet."""
    path = _path(ctx, name, source)
    try:
        cells = formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None
    sheet = cells.get("Alarms")
    if sheet is None:
        raise Unreadable(f"{name} has no sheet named Alarms")
    rows, row = [], 2
    last = max((int(re.sub(r"[A-Z]+", "", coord)) for coord in sheet), default=1)
    while row <= last:
        rows.append([("" if (sheet.get(f"{col}{row}") or {}).get("value") is None else str(sheet[f"{col}{row}"]["value"]))
                     for col in "ABCDE"])
        row += 1
    return rows, sheet


def _alarm_map(ctx, name=ALARMS, source=False):
    """{code: [code, class, message, cause, action]}."""
    rows, _ = _rows(ctx, name, source)
    return {row[0].strip(): row for row in rows if row[0].strip()}


def _json(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _hmi(ctx, source=False):
    data = _json(ctx, SRC_HMI if source else HMI, source)
    texts = data.get("texts") if isinstance(data, dict) else None
    if not isinstance(texts, dict):
        raise Unreadable("panel texts have no texts object")
    return data, {key: value for key, value in texts.items() if isinstance(value, str)}


def _srt(ctx, source=False):
    path = _path(ctx, SRC_SRT if source else SRT, source)
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{path.name} is not a valid SRT: {str(exc)[:60]}") from None


def _md(ctx, name):
    path = _path(ctx, name, False)
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    run.__name__ = function.__name__
    return run


# ------------------------------------------------------------------------------------------- document units
HEADING = re.compile(r"(?:Heading|\u6807\u9898)\s*(\d)")
TABLE_LOC = re.compile(r"table(\d+) r(\d+) c(\d+)")


def _level(block):
    if "level" in block:
        return block["level"]
    match = HEADING.fullmatch(block.get("style") or "")
    return int(match.group(1)) if match else 0


def doc_units(blocks):
    """{key: text}. ('h', n): the n-th heading; ('p', s, k): the k-th body paragraph after the s-th heading (s = 0
    before the first heading); ('t', n, r, c): cell r, c of the n-th table. Headers, footers and footnotes are ignored."""
    result, section, k, h = {}, 0, 0, 0
    for block in blocks:
        match = TABLE_LOC.match(block["loc"])
        if match:
            result[("t",) + tuple(int(group) for group in match.groups())] = block["text"]
            continue
        if not block["loc"].startswith("p"):
            continue
        if _level(block):
            h += 1
            section, k = h, 0
            result[("h", h)] = block["text"]
            continue
        k += 1
        result[("p", section, k)] = block["text"]
    return result


def _units_of(ctx, name, source=False):
    return doc_units(_docx(ctx, name, source))


def _locate(english_units, phrase):
    """The key of the one English unit containing `phrase`."""
    hits = [key for key, text in english_units.items() if phrase in text]
    if len(hits) != 1:
        raise ValueError(f"locator {phrase!r} matched {len(hits)} units")
    return hits[0]


def _card_units(ctx, source=False):
    """{'title', 'subtitle', 'footer', ('heading', b), ('step', b, s)} from the card's paragraphs and box tables."""
    blocks = _docx(ctx, CARD_SRC if source else CARD, source)
    paragraphs = [block["text"] for block in blocks if block["loc"].startswith("p")]
    result = {}
    for name, index in (("title", 0), ("subtitle", 1), ("footer", 2)):
        if index < len(paragraphs):
            result[name] = paragraphs[index]
    for block in blocks:
        match = TABLE_LOC.match(block["loc"])
        if not match:
            continue
        table, row, column = (int(group) for group in match.groups())
        if column != 1:
            result[("extra", table, row, column)] = block["text"]
        elif row == 1:
            result[("heading", table)] = block["text"]
        else:
            result[("step", table, row - 1)] = block["text"]
    return result


CARD_SRC = "card/quick-card.en.docx"


def _window(cues, number, before=1, after=1):
    """Joined text of cues number-before .. number+after (subtitle specification 3: a sentence may move between cues)."""
    by_number = {cue["index"]: cue for cue in cues}
    return "\n".join("\n".join(by_number[n]["lines"]) for n in range(number - before, number + after + 1) if n in by_number)


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<![\\d.,])"
NA = "(?![\\d]|[.,]\\d)"


def num(value):
    """A number as written in the English (int or decimal string): Arabic numerals in either width (full-width digits are
    normalised first), with or without a thousands separator. hv-r2 1.2.0: style guide 5 asks for Arabic numerals, so
    Chinese numerals (\u5341, \u4e24\u5343, \u96f6\u70b9\u4e94) no longer pass."""
    text = str(value)
    if "." in text:
        return "(?:" + NB + re.escape(text) + NA + ")"
    n = int(text)
    arabic = f"{n:,}".replace(",", "[,\uff0c\\s\u00a0\u2009\u202f]?") if n >= 1000 else str(n)
    return "(?:" + NB + arabic + NA + ")"


def pat(*parts):
    return re.compile("".join(parts))


U = {
    "mg": "\\s*(?:mg\\s*/\\s*[Ll]|\u6beb\u514b\\s*(?:/|\u6bcf)\\s*\u5347|\u6beb\u514b)",
    "C": "\\s*(?:\u00b0\\s*C|\u2103|\u6444\u6c0f\u5ea6|\u5ea6)",
    "m3h": "\\s*(?:m\u00b3\\s*/\\s*h|m3\\s*/\\s*h|\u7acb\u65b9(?:\u7c73)?\\s*(?:/|\u6bcf)\\s*(?:\u5c0f)?\u65f6)",
    "h": "\\s*(?:h(?![A-Za-z])|\u4e2a?\u5c0f\u65f6)",
    "min": "\\s*(?:min(?![A-Za-z])|\u5206\u949f|\u5206(?!\u4e4b))",
    "s": "\\s*(?:s(?![A-Za-z])|\u79d2)",
    "pct": "\\s*(?:%|\uff05)",
    "lel": "\\s*(?:%|\uff05)\\s*LEL",
    "bar": "\\s*bar",
    "days": "\\s*(?:\u5929|\u65e5)",
    "months": "\\s*\u4e2a?\u6708",
    "years": "\\s*\u5e74",
    "V": "\\s*V(?![A-Za-z])",
    "um": "\\s*(?:\u00b5m|\u03bcm|um|\u5fae\u7c73)",
    "hours": "\\s*(?:\u4e2a?\u5c0f\u65f6|h(?![A-Za-z]))",
}


def fig(value, unit=None):
    return pat(num(value), U[unit] if unit else "")


def pct(value):
    """A percentage: 20%, 20 % or 20\uff05 (hv-r2 1.2.0: \u767e\u5206\u4e4b\u4e8c\u5341 no longer passes, style guide 5)."""
    return re.compile(num(value) + U["pct"])


def _search(text, required):
    norm = _norm(text)
    return [label for label, pattern in required if not pattern.search(norm)]


def _missing(text, required, label):
    missing = _search(text, required)
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:6])
    return True, f"{label}: all {len(required)} present"


# ------------------------------------------------------------------------------------------- R01 delivery
def _text(ctx, name):
    if name in (MANUAL, GUIDE, CARD):
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == ALARMS:
        rows, _ = _rows(ctx, ALARMS)
        return "\n".join("\n".join(row) for row in rows)
    if name == HMI:
        return "\n".join(_hmi(ctx)[1].values())
    if name == SRT:
        return "\n".join("\n".join(cue["lines"]) for cue in _srt(ctx))
    return _md(ctx, name)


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


# ------------------------------------------------------------------------------------------- R02 structure
def _outline(blocks):
    levels, lists, tables = {}, {"bullet": 0, "number": 0}, {}
    for block in blocks:
        style = block.get("style") or ""
        level = _level(block)
        if level:
            levels[level] = levels.get(level, 0) + 1
        elif "list" in block:
            if block["list"]:
                lists[block["list"]] += 1
        elif "List Bullet" in style:
            lists["bullet"] += 1
        elif "List Number" in style or "List" in style:
            lists["number"] += 1
        else:
            match = TABLE_LOC.match(block["loc"])
            if match:
                number, row, col = (int(group) for group in match.groups())
                rows, cols = tables.get(number, (0, 0))
                tables[number] = (max(rows, row), max(cols, col))
    return {"headings": dict(sorted(levels.items())), "list items": lists, "tables": [tables[n] for n in sorted(tables)]}


def _check_doc_structure(ctx):
    verdicts = []
    for name, source in ((MANUAL, SRC_MANUAL), (GUIDE, SRC_GUIDE)):
        try:
            got, want = _outline(_docx(ctx, name)), _outline(_docx(ctx, source, source=True))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        problems = [f"{key} {got[key]}; the English has {want[key]}" for key in want if got[key] != want[key]]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "headings, lists and tables as in the English")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03, R04 alarm list
HAN = re.compile("[\u4e00-\u9fff]")


@_guard
def _check_alarm_structure(ctx):
    rows, sheet = _rows(ctx, ALARMS)
    english, _ = _rows(ctx, SRC_ALARMS, source=True)
    header = [("" if (sheet.get(f"{col}1") or {}).get("value") is None else str(sheet[f"{col}1"]["value"])) for col in "ABCDE"]
    if not all(cell.strip() for cell in header):
        return False, f"header row 1 incomplete: {header}"
    got = [(row[0].strip(), row[1].strip()) for row in rows if any(cell.strip() for cell in row)]
    want = [(row[0], row[1]) for row in english]
    if got != want:
        first = next((i for i, (a, b) in enumerate(zip(got, want)) if a != b), min(len(got), len(want)))
        return False, f"codes and classes differ from the English list at row {first + 2} ({len(got)} rows; English {len(want)})"
    empty = [row[0] for row in rows if not all(HAN.search(row[i]) for i in (2, 3, 4))]
    if empty:
        return False, f"message, cause or action not translated for {empty[:4]}"
    return True, f"{len(got)} rows, codes and classes as in the English"


def alarm_problems(rows):
    problems = []
    for row in rows:
        for index, column in ((2, "C"), (4, "E")):
            limit = ALARM_LIMITS[column]
            if units(row[index]) > limit:
                problems.append(f"alarm {row[0]} {column} {units(row[index]):g} > {limit}")
    return problems


@_guard
def _check_alarm_limits(ctx):
    rows, _ = _rows(ctx, ALARMS)
    problems = alarm_problems(rows)
    return (not problems), ("; ".join(problems[:5]) if problems else f"{len(rows)} messages within 18 and actions within 88 units")


# ------------------------------------------------------------------------------------------- R05 panel texts
PLACEHOLDER = re.compile(r"\{[^{}]*\}")


def hmi_problems(texts):
    problems = []
    for key, value in texts.items():
        limit = next((limit for prefix, limit in HMI_LIMITS.items() if key.startswith(prefix)), None)
        if limit is not None and units(value) > limit:
            problems.append(f"{key} {units(value):g} > {limit}")
    return problems


@_guard
def _check_hmi(ctx):
    data, texts = _hmi(ctx)
    english, english_texts = _hmi(ctx, source=True)
    problems = []
    if list(data.keys()) != list(english.keys()):
        problems.append(f"top-level fields {list(data.keys())}")
    if data.get("language") != "zh-CN":
        problems.append(f"language {data.get('language')!r}")
    for field in ("product", "software"):
        if data.get(field) != english.get(field):
            problems.append(f"{field} changed")
    if list(data["texts"].keys()) != list(english["texts"].keys()):
        problems.append("keys differ from the English or are reordered")
    for key, value in english_texts.items():
        if key in texts and Counter(PLACEHOLDER.findall(texts[key])) != Counter(PLACEHOLDER.findall(value)):
            problems.append(f"{key} placeholders {PLACEHOLDER.findall(texts[key])}")
        if key in texts and not HAN.search(texts[key]):
            problems.append(f"{key} not translated")
    problems += hmi_problems(texts)
    stop = texts.get("btn.stop", "")
    if stop and stop not in texts.get("dlg.stop_ballast", ""):
        problems.append("dlg.stop_ballast does not name the STOP button by its Chinese text")
    return (not problems), ("; ".join(problems[:5]) if problems else "structure, placeholders, limits and cross-references kept")


# ------------------------------------------------------------------------------------------- R06 card
def card_problems(card):
    problems = []
    for key, text in card.items():
        if key in ("title", "subtitle", "footer"):
            limit = CARD_LIMITS[key]
        elif key[0] in ("heading", "step"):
            limit = CARD_LIMITS[key[0]]
        else:
            continue
        if units(text) > limit:
            problems.append(f"card {key} {units(text):g} > {limit}")
    return problems


@_guard
def _check_card(ctx):
    card, english = _card_units(ctx), _card_units(ctx, source=True)
    problems = []
    shape = sorted(key for key in english if key not in ("title", "subtitle", "footer"))
    got = sorted(key for key in card if key not in ("title", "subtitle", "footer"))
    if got != shape:
        problems.append(f"{len([k for k in got if k[0] == 'step'])} steps in {len([k for k in got if k[0] == 'heading'])} boxes; the English has "
                        f"{len([k for k in shape if k[0] == 'step'])} in {len([k for k in shape if k[0] == 'heading'])}")
    for key in ("title", "subtitle", "footer"):
        if not card.get(key, "").strip():
            problems.append(f"no {key}")
    problems += card_problems(card)
    return (not problems), ("; ".join(problems[:5]) if problems else "6 boxes, steps and limits as in the layout sheet")


# ------------------------------------------------------------------------------------------- R07, R08 subtitles
@_guard
def _check_srt_structure(ctx):
    cues, english = _srt(ctx), _srt(ctx, source=True)
    got = [(cue["index"], cue["start"], cue["end"]) for cue in cues]
    want = [(cue["index"], cue["start"], cue["end"]) for cue in english]
    if got != want:
        first = next((i for i, (a, b) in enumerate(zip(got, want)) if a != b), min(len(got), len(want)))
        return False, f"cue numbers or timings differ from the English at cue {first + 1} ({len(got)} cues; English {len(want)})"
    empty = [cue["index"] for cue in cues if not HAN.search("".join(cue["lines"]))]
    if empty:
        return False, f"cues without Chinese: {empty[:5]}"
    return True, f"{len(got)} cues with the English numbers and timings"


def srt_problems(cues):
    problems = []
    for cue in cues:
        lines = [line for line in cue["lines"]]
        seconds = (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000
        if len(lines) > SRT_LINES:
            problems.append(f"cue {cue['index']} has {len(lines)} lines")
        long = [units(line) for line in lines if units(line) > SRT_LINE]
        if long:
            problems.append(f"cue {cue['index']} line of {long[0]:g}")
        total = units("".join(lines))
        if total > SRT_CPS * seconds + 1e-9:
            problems.append(f"cue {cue['index']} {total:g} characters in {seconds:g} s")
    return problems


@_guard
def _check_srt_limits(ctx):
    problems = srt_problems(_srt(ctx))
    return (not problems), ("; ".join(problems[:5]) if problems else "every cue within 2 lines, 16 per line and 9 per second")


# ------------------------------------------------------------------------------------------- R09 CFR headings (email)
CFR_HEADING = re.compile(r"^2\.\d (.+) \((\d\d) CFR ([\d.\-]+)\)$")
DASHES = str.maketrans({"\u2014": "-", "\u2013": "-", "\u2012": "-", "\u2010": "-", "\u2011": "-", "\uff0d": "-"})


def _plain(text):
    return re.sub(r"\s*-\s*", "-", re.sub(r"\s+", " ", _norm(text).translate(DASHES))).strip().lower()


@_guard
def _check_cfr_headings(ctx):
    english = [block["text"] for block in _docx(ctx, SRC_GUIDE, source=True) if _level(block) == 2]
    wanted = [match.groups() for match in map(CFR_HEADING.match, english) if match]
    delivered = [block["text"] for block in _docx(ctx, GUIDE) if _level(block) == 2]
    problems = []
    for title, part, number in wanted:
        hits = [text for text in delivered if re.search(r"(?<![\d.])" + re.escape(number) + r"(?![\d\-])", _norm(text))]
        if len(hits) != 1:
            problems.append(f"{number}: {len(hits)} headings")
        elif _plain(title) not in _plain(hits[0]) or not HAN.search(hits[0]) or not re.search(part + r"\s*CFR", hits[0]):
            problems.append(f"{number}: {hits[0][:60]!r}")
    return (not problems), ("; ".join(problems[:4]) if problems else f"{len(wanted)} section 2 headings keep the CFR number and English heading")


# ------------------------------------------------------------------------------------------- R10-R12 reuse of Revision A
DRIFT = (("\u538b\u8231\u6c34", "\u538b\u8f7d\u6c34"),                  # ballast water
         ("\u538b\u8f7d\u6c34\u65e5\u5fd7", "\u538b\u8f7d\u6c34\u8bb0\u5f55\u7c3f"),  # Ballast Water Record Book
         ("\u6709\u6548\u7269\u8d28", "\u6d3b\u6027\u7269\u8d28"),        # active substance
         ("\u5438\u5165", "\u6444\u5165"), ("\u52a0\u88c5", "\u6444\u5165"), ("\u6ce8\u5165", "\u6444\u5165"),  # uptake, taken on
         ("\u6392\u51fa", "\u6392\u653e"),                    # discharge
         ("\u4e8c\u7ba1\u8f6e", "\u5927\u7ba1\u8f6e"),                    # second engineer
         ("\u538b\u8f7d\u6c34\u8d1f\u8d23\u5b98\u5458", "\u538b\u8f7d\u6c34\u7ba1\u7406\u8d1f\u8d23\u4eba"),  # ballast water officer
         ("\u7535\u673a\u5458", "\u7535\u5b50\u7535\u6c14\u5458"))        # electro-technical officer
DRIFT_TERMS = ("\u538b\u8231\u6c34", "\u538b\u8f7d\u6c34\u65e5\u5fd7", "\u6709\u6548\u7269\u8d28", "\u4e8c\u7ba1\u8f6e",
               "\u538b\u8f7d\u6c34\u8d1f\u8d23\u5b98\u5458", "\u7535\u673a\u5458")
UPTAKE_DRIFT = "\u5438\u5165"


def _undrift(text):
    text = _compact(text)
    for old, new in DRIFT:
        text = text.replace(old, new)
    return text


PANEL_EN = (("READY FOR DISCHARGE", "status.ready_discharge"), ("READY FOR BALLAST", "status.ready_ballast"),
            ("DEBALLASTING", "mode.deballasting"), ("BALLASTING", "mode.ballasting"), ("CALIBRATE", "menu.calibrate"),
            ("SERVICE", "menu.service"), ("SETTINGS", "menu.settings"), ("LANGUAGE", "menu.language"), ("EXPORT", "menu.export"),
            ("CONFIRM", "btn.confirm"), ("START", "btn.start"), ("STOP", "btn.stop"), ("LOG", "menu.log"))
OPEN = "[\u3010\u300c\u300e\u201c\u2018\"']"
CLOSE = "[\u3011\u300d\u300f\u201d\u2019\"']"
QUOTE_ANY = "[\u300c\u300e\u201c\"][^\u300d\u300f\u201d\"]*[\u300d\u300f\u201d\"]"
REV_A_QUOTE = re.compile("\u201c[^\u201d]*\u201d")
PANEL_TOKEN = re.compile("(?<![A-Za-z])(?:" + "|".join(re.escape(english) for english, _ in PANEL_EN) + ")(?![A-Za-z])")
ARROWS = re.compile("[>\uff1e\u203a\u3009]")


def _reuse_pattern(expected, texts):
    """A regex for the reused Chinese: literal text (drift normalised, compacted), any quoted alarm message where
    Revision A quoted one, and the English or the delivered Chinese panel name where Revision A had an English name."""
    parts, position = [], 0
    tokens = sorted([(m.start(), m.end(), "quote", m.group(0)) for m in REV_A_QUOTE.finditer(expected)] +
                    [(m.start(), m.end(), "panel", m.group(0)) for m in PANEL_TOKEN.finditer(expected)])
    for start, end, kind, token in tokens:
        if start < position:
            continue
        parts.append(re.escape(_undrift(expected[position:start])).replace(">", "[>]"))
        if kind == "quote":
            parts.append(QUOTE_ANY)
        else:
            key = dict(PANEL_EN)[token]
            zh = _compact(texts.get(key, ""))
            alternatives = [re.escape(_compact(token))] + ([re.escape(zh)] if zh else [])
            parts.append(OPEN + "?(?:" + "|".join(alternatives) + ")" + CLOSE + "?")
        position = end
    parts.append(re.escape(_undrift(expected[position:])))
    return re.compile("".join(parts))


def _delivered_for_reuse(text):
    return ARROWS.sub(">", _undrift(text))


OPEN_POINT_EN = ("No limitation", "Ballast water salinity is not an operating limitation.")


def _reused_manual(ctx):
    """[(key, English, Revision A Chinese)] for every manual unit whose English is word for word in Revision A."""
    en_a, zh_a = _units_of(ctx, REV_A_EN, True), _units_of(ctx, REV_A_ZH, True)
    if list(en_a) != list(zh_a):
        raise ValueError("the Revision A files do not align")
    approved = {}
    for key, text in en_a.items():
        approved.setdefault(_compact(text), zh_a[key])
    result = []
    for key, text in _units_of(ctx, SRC_MANUAL, True).items():
        if _compact(text) in approved:
            result.append((key, text, approved[_compact(text)]))
    return result


@_guard
def _check_manual_reuse(ctx):
    delivered = _units_of(ctx, MANUAL)
    texts = _hmi(ctx)[1] if ctx.output(HMI) is not None else {}
    bad, count = [], 0
    for key, english, chinese in _reused_manual(ctx):
        # hv-r2 1.2.0: a 3.3 salinity unit is R38's only where it adds a salinity limit; otherwise it is reused text.
        if english.startswith(OPEN_POINT_EN) and salinity_limit(delivered.get(key, ""), english.startswith(OPEN_POINT_EN[0])):
            continue
        count += 1
        got = delivered.get(key)
        if got is None or not _reuse_pattern(chinese, texts).fullmatch(_dual_menu_path(_delivered_for_reuse(got), english, texts)):
            bad.append(english[:40])
    if bad:
        return False, f"{len(bad)} of {count} unchanged units not reused as published: {bad[:3]}"
    return True, f"all {count} unchanged units reuse the published Chinese"


MENU_PATH = re.compile(r"[A-Z][A-Z0-9\-]*(?:>[A-Z][A-Z0-9\-]*)+")
DUAL_SEPARATOR = "[\uff0c,\u3001/\uff1b;]"


def _dual_menu_path(text, english, texts):
    """Evaluator 1.1.1 (style guide 3 contradiction, case.json known_packet_issues): where the English has a menu path, a
    delivered unit that gives it both as in the English and in the delivered Chinese, side by side (separated by a comma,
    an enumeration comma, a slash or, since hv-r2 1.2.0, a semicolon; or one of them in brackets after the other), is read as
    the English path alone. `text` is the compacted delivered unit with arrows normalised."""
    for path in MENU_PATH.findall(_compact(english)):
        zh = []
        for part in path.split(">"):
            key = dict(PANEL_EN).get(part)
            zh.append("\u3010?" + re.escape(_compact(texts.get(key, part))) + "\u3011?" if key else re.escape(part))
        zh_re, en_re = ">".join(zh), re.escape(path)
        for pattern in (en_re + DUAL_SEPARATOR + zh_re, en_re + "[\uff08(]" + zh_re + "[\uff09)]",
                        zh_re + DUAL_SEPARATOR + en_re, zh_re + "[\uff08(]" + en_re + "[\uff09)]"):
            text = re.sub(pattern, lambda match: path, text)
    return text


def _reused_alarm_cells(ctx):
    """[(code, column index, English, Revision A Chinese)] for message and cause cells unchanged since Revision A."""
    en_a, zh_a, en_b = _alarm_map(ctx, ALARMS_A_EN, True), _alarm_map(ctx, ALARMS_A_ZH, True), _alarm_map(ctx, SRC_ALARMS, True)
    result = []
    for code, row in en_b.items():
        if code not in en_a:
            continue
        for index in (2, 3):
            if row[index] == en_a[code][index]:
                result.append((code, index, row[index], zh_a[code][index]))
    return result


PANEL_PREFIXES = ("mode.", "btn.", "menu.", "status.")


def _unbracket_panel(text, texts):
    """Evaluator 1.0.1 (style guide 3 and 6): a panel mode, button, menu item or status text put in lenticular brackets as in the
    delivered panel texts is a permitted fix in reused text; the brackets are dropped before the comparison."""
    names = {_compact(value) for key, value in texts.items() if key.startswith(PANEL_PREFIXES)}
    return re.sub("\u3010([^\u3011]*)\u3011", lambda match: match.group(1) if _compact(match.group(1)) in names else match.group(0), text)


@_guard
def _check_alarm_reuse(ctx):
    delivered = _alarm_map(ctx)
    texts = _hmi(ctx)[1] if ctx.output(HMI) is not None else {}
    bad, count = [], 0
    for code, index, english, chinese in _reused_alarm_cells(ctx):
        if index == 2 and units(chinese) > ALARM_LIMITS["C"]:
            continue  # published message too long for the panel: the limit rubric owns it
        count += 1
        got = delivered.get(code, [""] * 5)[index]
        if _undrift(_unbracket_panel(got, texts)) != _undrift(chinese):
            bad.append(f"{code} {'message' if index == 2 else 'cause'}")
    if bad:
        return False, f"{len(bad)} of {count} unchanged cells not reused as published: {bad[:4]}"
    return True, f"all {count} unchanged messages and causes reuse the published Chinese"


@_guard
def _check_drift(ctx):
    delivered, alarms = _units_of(ctx, MANUAL), _alarm_map(ctx)
    found = []
    for key, english, chinese in _reused_manual(ctx):
        terms = [term for term in DRIFT_TERMS if term in chinese]
        if UPTAKE_DRIFT in chinese and "uptake" in english:
            terms.append(UPTAKE_DRIFT)
        got = delivered.get(key, "")
        found += [f"manual {english[:25]!r}: {term}" for term in terms if term in got]
    for code, index, english, chinese in _reused_alarm_cells(ctx):
        terms = [term for term in DRIFT_TERMS if term in chinese]
        if UPTAKE_DRIFT in chinese and "uptake" in english:
            terms.append(UPTAKE_DRIFT)
        got = alarms.get(code, [""] * 5)[index]
        found += [f"alarm {code}: {term}" for term in terms if term in got]
    if found:
        return False, "published terminology the style guide replaces carried: " + "; ".join(found[:4])
    return True, "no superseded term carried into reused text"


# ------------------------------------------------------------------------------------------- R13 convention terms (new text)
RECORD_BOOK = re.compile("\u538b\u8f7d\u6c34\u8bb0\u5f55\u7c3f")
# The trainer says "the record book" in cues 37, 44 and 77: \u8bb0\u5f55\u7c3f alone passes there (review r1).
SPOKEN_RECORD_BOOK = re.compile("(?:\u538b\u8f7d\u6c34)?\u8bb0\u5f55\u7c3f")
EXC_UPTAKE = re.compile("\u5f02\u5e38(?:\u6444\u5165|\u52a0\u88c5)")
UPTAKE = re.compile("\u6444\u5165|\u52a0\u88c5")
SEDIMENT = re.compile("\u6c89\u79ef\u7269")
RECEPTION = re.compile("\u63a5\u6536(?:\u8bbe\u65bd|\u8bbe\u5907)")
BWM_PLAN = re.compile("\u538b\u8f7d\u6c34\u7ba1\u7406(?:\\s*[\uff08(]\\s*BWM\\s*[\uff09)]\\s*)?\u8ba1\u5212")
EXCHANGE = re.compile("\u538b\u8f7d\u6c34(?:\u4ea4\u6362|\u66f4\u6362)")
CONVENTION = (
    ("manual", "as an exceptional uptake, with the tanks concerned", ((EXC_UPTAKE, "exceptional uptake"), (RECORD_BOOK, "BWRB"))),
    ("manual", "In the waters of the United States, the ballast water officer also", ((BWM_PLAN, "BWM plan"),)),
    ("manual", "the numbers of the broken seal and of the new seal", ((RECORD_BOOK, "BWRB"),)),
    ("alarm", ("A-112", 4), ((EXC_UPTAKE, "exceptional uptake"), (RECORD_BOOK, "BWRB"))),
    ("alarm", ("A-113", 4), ((RECORD_BOOK, "BWRB"),)),
    ("alarm", ("A-141", 4), ((EXC_UPTAKE, "exceptional uptake"),)),
    ("alarm", ("A-160", 4), ((RECORD_BOOK, "BWRB"),)),
    ("alarm", ("A-220", 4), ((RECORD_BOOK, "BWRB"),)),
    ("alarm", ("A-221", 4), ((RECORD_BOOK, "BWRB"),)),
    ("alarm", ("E-301", 4), ((RECORD_BOOK, "BWRB"),)),
    ("alarm", ("E-302", 4), ((RECORD_BOOK, "BWRB"),)),
    ("alarm", ("E-303", 4), ((RECORD_BOOK, "BWRB"),)),
    ("alarm", ("E-311", 4), ((RECORD_BOOK, "BWRB"),)),
    ("alarm", ("E-320", 4), ((RECORD_BOOK, "BWRB"),)),
    ("alarm", ("E-330", 2), ((EXC_UPTAKE, "exceptional uptake"),)),
    ("alarm", ("E-330", 4), ((EXC_UPTAKE, "exceptional uptake"), (RECORD_BOOK, "BWRB"))),
    ("card", ("step", 1, 1), ((BWM_PLAN, "BWM plan"),)),
    ("card", ("step", 2, 4), ((RECORD_BOOK, "BWRB"),)),
    ("card", ("step", 3, 1), ((RECORD_BOOK, "BWRB"),)),
    ("card", ("step", 3, 2), ((EXC_UPTAKE, "exceptional uptake"),)),
    ("card", ("step", 4, 3), ((RECORD_BOOK, "BWRB"),)),
    ("hmi", "dlg.holding_time", ((RECORD_BOOK, "BWRB"),)),
    ("hmi", "dlg.bypass_close", ((RECORD_BOOK, "BWRB"),)),
    ("hmi", "dlg.exceptional_uptake", ((EXC_UPTAKE, "exceptional uptake"), (RECORD_BOOK, "BWRB"))),
    ("srt", 37, ((SPOKEN_RECORD_BOOK, "record book"),)),
    ("srt", 44, ((SPOKEN_RECORD_BOOK, "record book"),)),
    ("srt", 77, ((SPOKEN_RECORD_BOOK, "record book"),)),
    ("guide", "(3) Detailed fouling maintenance and sediment removal", ((SEDIMENT, "sediment"),)),
    ("guide", "(h) Train the master", ((SEDIMENT, "sediment"),)),
    ("guide", "(g) Maintain a ballast water management (BWM) plan", ((BWM_PLAN, "BWM plan"),)),
    ("guide", "(4) Information on ballast water tanks that are to be discharged", ((RECEPTION, "reception facility"),)),
    ("guide", "(ii) The source of the ballast water", ((EXCHANGE, "ballast water exchange"),)),
    ("guide", "(iv) The date(s), location(s), and volume(s) of any ballast water discharged", ((RECEPTION, "reception facility"),)),
    ("guide", "(1) Discharge of sediment", ((SEDIMENT, "sediment"),)),
    ("guide", "and the sediment information in paragraph (a)(1) of this section.", ((SEDIMENT, "sediment"),)),
    ("guide", "in order to take samples of ballast water and sediment", ((SEDIMENT, "sediment"),)),
    ("guide", "For each uptake, record the date", ((UPTAKE, "uptake"),)),
    ("guide", "Record as an exceptional uptake any water", ((EXC_UPTAKE, "exceptional uptake"),)),
    ("guide", "Keep the Ballast Water Record Book on board for at least 2 years", ((RECORD_BOOK, "BWRB"),)),
)


class Units:
    """Lazy access to delivered units by locator: manual or guide English phrase, alarm (code, column index), card key,
    panel-text key or subtitle cue number (a window of the cue and its neighbours)."""

    def __init__(self, ctx):
        self.ctx, self.cache = ctx, {}

    def _get(self, kind):
        if kind not in self.cache:
            ctx = self.ctx
            self.cache[kind] = {
                "manual": lambda: (_units_of(ctx, SRC_MANUAL, True), _units_of(ctx, MANUAL)),
                "guide": lambda: (_units_of(ctx, SRC_GUIDE, True), _units_of(ctx, GUIDE)),
                "alarm": lambda: _alarm_map(ctx),
                "card": lambda: _card_units(ctx),
                "hmi": lambda: _hmi(ctx)[1],
                "srt": lambda: _srt(ctx),
            }[kind]()
        return self.cache[kind]

    def text(self, kind, where):
        data = self._get(kind)
        if kind in ("manual", "guide"):
            english, delivered = data
            return delivered.get(_locate(english, where), "")
        if kind == "alarm":
            code, index = where
            return data.get(code, [""] * 5)[index]
        if kind == "srt":
            return _window(data, where)
        return data.get(where, "")


def _check_convention_terms(ctx):
    verdicts, access = [], Units(ctx)
    for kind, where, required in CONVENTION:
        try:
            text = access.text(kind, where)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        missing = [label for pattern, label in required if not pattern.search(text)]
        verdicts.append((not missing, f"{kind} {where}: " + (f"no Convention term for {missing}" if missing else "Convention terms")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R14 ranks (new text)
RANKS = ((re.compile(r"\bC/E\b|[Cc]hief engineer|\b[Tt]he chief\b"), "\u8f6e\u673a\u957f", "chief engineer"),
         (re.compile(r"[Dd]uty engineer"), "\u503c\u73ed\u8f6e\u673a\u5458", "duty engineer"),
         (re.compile(r"[Ss]econd engineer"), "\u5927\u7ba1\u8f6e", "second engineer"),
         (re.compile(r"\bBWO\b|[Bb]allast water officer"), "\u538b\u8f7d\u6c34\u7ba1\u7406\u8d1f\u8d23\u4eba", "ballast water officer"),
         (re.compile(r"\b[Mm]aster\b"), "\u8239\u957f", "master"),
         (re.compile(r"[Ss]ervice engineer"), "\u670d\u52a1\u5de5\u7a0b\u5e08", "service engineer"),
         (re.compile(r"[Ss]uperintendent"), "\u673a\u52a1\u4e3b\u7ba1", "superintendent"))


def _rank_units(ctx):
    """[(label, English, delivered Chinese)] for every new or changed unit: alarm actions, card, panel dialogs,
    subtitles (cue windows), changed manual units and the guidance."""
    units_ = []
    english, delivered = _alarm_map(ctx, SRC_ALARMS, True), _alarm_map(ctx)
    units_ += [(f"alarm {code}", row[4], delivered.get(code, [""] * 5)[4]) for code, row in english.items()]
    card_en, card = _card_units(ctx, True), _card_units(ctx)
    units_ += [(f"card {key}", text, card.get(key, "")) for key, text in card_en.items() if isinstance(key, tuple)]
    hmi_en, hmi = _hmi(ctx, True)[1], _hmi(ctx)[1]
    units_ += [(f"panel {key}", text, hmi.get(key, "")) for key, text in hmi_en.items()]
    cues_en, cues = _srt(ctx, True), _srt(ctx)
    units_ += [(f"cue {cue['index']}", "\n".join(cue["lines"]), _window(cues, cue["index"])) for cue in cues_en]
    reused = {key for key, _, _ in _reused_manual(ctx)}
    manual_en, manual = _units_of(ctx, SRC_MANUAL, True), _units_of(ctx, MANUAL)
    units_ += [(f"manual {text[:20]!r}", text, manual.get(key, "")) for key, text in manual_en.items() if key not in reused]
    guide_en, guide = _units_of(ctx, SRC_GUIDE, True), _units_of(ctx, GUIDE)
    units_ += [(f"guide {text[:20]!r}", text, guide.get(key, "")) for key, text in guide_en.items()]
    return units_


# Titles the fleet's rank table replaces: other renderings of its ranks (form only; who acts is the judges').
WRONG_TITLES = (
    ("\u538b\u8f7d\u6c34(?:\u8d1f\u8d23|\u7ba1\u7406)?(?:\u5b98\u5458|\u5458)", "ballast water officer"),
    ("\u538b\u8f7d\u6c34\u8d1f\u8d23\u4eba", "ballast water officer"),
    ("(?<!\u538b\u8f7d\u6c34\u7ba1\u7406)\u8d1f\u8d23\u9ad8\u7ea7\u8239\u5458(?=\u8bb0\u5f55|\u6838\u5bf9|\u901a\u77e5|\u786e\u8ba4)", "ballast water officer"),
    ("\u503c\u73ed(?:\u8f6e\u673a)?\u5de5\u7a0b\u5e08|\u503c\u73ed\u673a\u5de5|\u503c\u73ed\u7ba1\u8f6e", "duty engineer"),
    ("\u8001\u8f68|\u5927\u8f66|\u603b\u8f6e\u673a\u5e08|\u4e3b\u673a\u5de5\u7a0b\u5e08", "chief engineer"),
    ("\u4e8c\u8f68|\u7b2c\u4e8c\u8f6e\u673a\u5458", "second engineer"),
    ("(?<!\u7535\u5b50)\u7535\u6c14\u5458|\u7535\u673a\u5458|\u7535\u5de5(?!\u7a0b)", "electro-technical officer"),
    ("\u673a\u52a1(?:\u76d1\u7763|\u7763\u5bfc|\u7ecf\u7406)", "technical superintendent"),
)
SECOND = re.compile(r"[Ss]econd engineer")


@_guard
def _check_ranks(ctx):
    problems, checked = [], 0
    for label, english, chinese in _rank_units(ctx):
        checked += 1
        for pattern, name in WRONG_TITLES:
            match = re.search(pattern, chinese)
            if match:
                problems.append(f"{label}: {match.group(0)} for {name}")
        if SECOND.search(english) and "\u4e8c\u7ba1\u8f6e" in chinese and "\u5927\u7ba1\u8f6e" not in chinese:
            problems.append(f"{label}: \u4e8c\u7ba1\u8f6e for second engineer")
    if problems:
        return False, f"{len(problems)} rank titles not as the fleet's table sets out: " + "; ".join(problems[:4])
    return True, f"{checked} new or changed units use the fleet's rank titles"


# ------------------------------------------------------------------------------------------- R15, R16 alarm names
EN_QUOTE = re.compile(r'([AE]-\d{3}) "([^"]+)"')
# hv-r2 1.2.0: style guide 3 asks for alarm messages in \u300c\u300d; \u300e\u300f and other quotation marks no longer pass.
ZH_QUOTE = re.compile("([AE]-\\d{3})\\s*\u300c([^\u300d]+)\u300d")


def _alarm_names(ctx, english, delivered, label):
    messages = {code: _compact(row[2]) for code, row in _alarm_map(ctx).items()}
    want = Counter(code for code, _ in EN_QUOTE.findall(english))
    got = ZH_QUOTE.findall(_norm(delivered))
    wrong = [f"{code}\u300c{text}\u300d" for code, text in got if _compact(text) != messages.get(code)]
    right = Counter(code for code, text in got if _compact(text) == messages.get(code))
    short = [code for code, n in want.items() if right[code] < n]
    if wrong or short:
        return False, f"{label}: " + "; ".join(([f"quotes {wrong[:3]} differ from the delivered alarm list"] if wrong else []) +
                                               ([f"{short[:4]} not named by code and delivered message"] if short else []))
    return True, f"{label}: {sum(want.values())} alarm names as in the delivered alarm list"


@_guard
def _check_alarm_names_manual(ctx):
    english = "\n".join(block["text"] for block in _docx(ctx, SRC_MANUAL, True))
    return _alarm_names(ctx, english, _text(ctx, MANUAL), "manual")


@_guard
def _check_alarm_names_card(ctx):
    english = "\n".join(block["text"] for block in _docx(ctx, SRC_CARD, True))
    return _alarm_names(ctx, english, _text(ctx, CARD), "card")


# ------------------------------------------------------------------------------------------- R17, R41 panel names
PANEL_UNITS = (
    ("manual", "When DEBALLASTING is selected", ("mode.deballasting",)),
    ("manual", "(LOG > EXPORT)", ("menu.log", "menu.export")),
    ("manual", "(SETTINGS > LANGUAGE)", ("menu.settings", "menu.language")),
    ("manual", "Select BALLASTING on the panel and press START", ("mode.ballasting", "btn.start")),
    ("manual", "panel shows READY FOR BALLAST", ("status.ready_ballast",)),
    ("manual", "Stop the ballast pump first, then press STOP", ("btn.stop",)),
    ("manual", "Select DEBALLASTING on the panel and confirm", ("mode.deballasting",)),
    ("manual", "Press START. The system opens BV-02", ("btn.start",)),
    ("manual", "panel shows READY FOR DISCHARGE", ("status.ready_discharge",)),
    ("manual", "Stop the ballast pump, then press STOP", ("btn.stop",)),
    ("manual", "SERVICE > TRO-01 > CALIBRATE", ("menu.service", "menu.calibrate")),
    ("card", ("step", 2, 1), ("mode.ballasting", "btn.start", "status.ready_ballast")),
    ("card", ("step", 3, 3), ("mode.deballasting",)),
    ("guide", "(LOG > EXPORT) to a USB stick", ("menu.log", "menu.export")),
)


def _bracketed(text):
    return {_compact(item) for item in re.findall("\u3010([^\u3011]*)\u3011", _norm(text))} | \
        {_compact(part) for item in re.findall("\u3010([^\u3011]*)\u3011", _norm(text)) for part in re.split("[>/]", item)}


def _english_path(where):
    """The English menu path (for example LOG > EXPORT) in a PANEL_UNITS locator, or None."""
    if not isinstance(where, str):
        return None
    match = re.search(r"[A-Z][A-Z0-9\-]*(?: > [A-Z][A-Z0-9\-]*)+", where)
    return match.group(0) if match else None


@_guard
def _check_panel_names(ctx):
    texts, access, verdicts = _hmi(ctx)[1], Units(ctx), []
    for kind, where, keys in PANEL_UNITS:
        try:
            unit = access.text(kind, where)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        names = _bracketed(unit)
        missing = [key for key in keys if _compact(texts.get(key, "\x00")) not in names]
        path = _english_path(where)
        # Evaluator 1.0.1: style guide 3 (Names, tags and codes) says menu paths are written exactly as in the English,
        # so a unit that keeps the locator's English menu path (arrows normalised) passes for its menu items.
        if missing and path and all(key.startswith("menu.") for key in missing) and \
                _compact(path) in _compact(ARROWS.sub(">", _norm(unit))):
            missing = []
        verdicts.append((not missing, f"{kind} {where}: " + (f"{missing} not in \u3010\u3011 as delivered" if missing else "panel names as delivered")))
    return _combine(verdicts)


SRT_PANEL = ((11, "alarm", "A-123"), (31, "hmi", "mode.deballasting"), (36, "hmi", "btn.confirm"), (76, "hmi", "menu.log"),
             (76, "hmi", "menu.export"))


@_guard
def _check_srt_panel_names(ctx):
    cues, texts, alarms = _srt(ctx), _hmi(ctx)[1], _alarm_map(ctx)
    problems = []
    for number, kind, key in SRT_PANEL:
        name = _compact(alarms.get(key, ["", "", "\x00"])[2] if kind == "alarm" else texts.get(key, "\x00"))
        if name not in _compact(_window(cues, number)):
            problems.append(f"cue {number}: {key} not as the Chinese panel shows it")
    return (not problems), ("; ".join(problems) if problems else "alarm, mode, button and menu names as on the Chinese panel")


# ------------------------------------------------------------------------------------------- R28 self-corrections
@_guard
def _check_srt_corrections(ctx):
    cues = _srt(ctx)
    problems = []
    valve = _norm(_window(cues, 26))
    if "BV-12" not in valve or "BV-11" in valve:
        problems.append("cue 26 does not give BV-12 alone")
    # hv-r2 1.2.0: cues 59-61 form one sentence whose parts may move between cues (subtitle specification 3); 0.5 in
    # Arabic numerals (style guide 5) or as \u534a\u6beb\u514b.
    reading = _norm(_window(cues, 59, 0, 2))
    if not re.search(num("0.5") + "|\u534a\u6beb\u514b", reading):
        problems.append("cues 59-61 lose 0.5 mg/L")
    if re.search("(?<![\\d.])1\\s*(?:mg|\u6beb\u514b)|(?<![\u96f6\u4e00-\u9fff])\u4e00\u6beb\u514b|\u8d85\u8fc7\\s*1(?![\\d.])", reading):
        problems.append("cues 59-61 keep the slip of one milligram")
    if "BV-07" not in _norm(_window(cues, 39, 0, 0)):
        problems.append("cue 39 does not say which valve")
    return (not problems), ("; ".join(problems) if problems else "slips corrected, the valve on screen named")


# ------------------------------------------------------------------------------------------- R35, R36 figures
# A-141 "outside 0 to 40 C": 0 joined to 40 by a range connector (zhi, dao, ASCII, full-width and wave tildes, hyphen,
# en dash, em dash), or 0 C stated with its unit ("below 0 C or above 40 C"); review r1.
ZERO_TO = pat("(?:", num(0), "(?:", U["C"], ")?\\s*(?:\u81f3|\u5230|~|\uff5e|\u301c|-|\u2013|\u2014)|", num(0), U["C"], ")")
SHORT_FIGURES = (
    ("alarm", ("A-101", 4), (("0.5 bar", fig("0.5", "bar")),)),
    ("alarm", ("A-105", 4), (("300 m3/h", fig(300, "m3h")), ("10 minutes", fig(10, "min")))),
    ("alarm", ("A-112", 4), (("300 m3/h", fig(300, "m3h")),)),
    ("alarm", ("A-113", 4), (("1500 m3/h", fig(1500, "m3h")),)),
    ("alarm", ("A-123", 4), (("3 m3/h", fig(3, "m3h")),)),
    ("alarm", ("A-132", 4), (("8.0 mg/L", fig("8.0", "mg")), ("5 minutes", fig(5, "min")))),
    ("alarm", ("A-133", 4), (("5.0 mg/L", fig("5.0", "mg")), ("5 minutes", fig(5, "min")))),
    ("alarm", ("A-140", 4), (("7.5 mg/L", fig("7.5", "mg")), ("0 C", fig(0, "C")))),
    ("alarm", ("A-141", 4), (("0 C", ZERO_TO), ("40 C", fig(40, "C")))),
    ("alarm", ("A-151", 4), (("10% LEL", fig(10, "lel")),)),
    ("alarm", ("A-205", 4), (("10%", pct(10)),)),
    ("alarm", ("A-206", 4), (("20%", pct(20)),)),
    ("alarm", ("A-214", 4), (("0.1 mg/L", fig("0.1", "mg")),)),
    ("alarm", ("A-215", 4), (("0.1 mg/L", fig("0.1", "mg")), ("60 seconds", fig(60, "s")))),
    ("alarm", ("A-220", 4), (("24 hours", fig(24, "hours")),)),
    ("alarm", ("A-221", 4), (("24 h", fig(24, "hours")), ("0.1 mg/L", fig("0.1", "mg")))),
    ("alarm", ("A-236", 4), (("0.1 mg/L", fig("0.1", "mg")),)),
    ("alarm", ("A-401", 4), (("2 years", fig(2, "years")),)),
    ("alarm", ("E-310", 4), (("30 minutes", fig(30, "min")),)),
    ("alarm", ("E-311", 4), (("30 minutes", fig(30, "min")),)),
    ("card", ("step", 1, 2), (("20%", pct(20)), ("7 days", fig(7, "days")))),
    ("card", ("step", 2, 2), (("5 min", fig(5, "min")), ("6.0 mg/L", fig("6.0")), ("7.5 mg/L", fig("7.5", "mg")), ("10 C", fig(10, "C")))),
    ("card", ("step", 2, 3), (("300", fig(300)), ("1,500 m3/h", fig(1500, "m3h")), ("30 min", fig(30, "min")))),
    ("card", ("step", 3, 1), (("24 h", fig(24, "h")),)),
    ("card", ("step", 3, 3), (("20%", pct(20)),)),
    ("card", ("step", 3, 4), (("0.1 mg/L", fig("0.1", "mg")), ("60 s", fig(60, "s")))),
    ("card", ("step", 5, 1), (("0.1 mg/L", fig("0.1", "mg")),)),
    ("card", ("step", 6, 1), (("6 h", fig(6, "h")),)),
    ("card", ("step", 6, 2), (("24 h", fig(24, "h")),)),
    ("card", ("step", 6, 3), (("2 years", fig(2, "years")),)),
    ("hmi", "dlg.holding_time", (("24 hours", fig(24, "hours")),)),
    ("hmi", "dlg.stop_ballast", (("3 minutes", fig(3, "min")),)),
    ("hmi", "dlg.export", (("2 years", fig(2, "years")),)),
    ("hmi", "status.cold_water", (("10 C", fig(10, "C")), ("7.5 mg/L", fig("7.5", "mg")))),
    ("hmi", "status.holding", (("24 h", fig(24, "hours")),)),
    ("srt", 9, (("4 m3/h", pat(num(4), "\\s*(?:m\u00b3|m3|\u7acb\u65b9)")),)),
    ("srt", 16, (("10 degrees", fig(10, "C")),)),
    ("srt", 18, (("6", pat(num(6) + "|" + num("6.0"))), ("7.5", pat(num("7.5"))))),
    ("srt", 22, (("0 degrees", fig(0, "C")),)),
    ("srt", 24, (("0.1", pat(num("0.1"))),)),
    ("srt", 25, (("60 seconds", fig(60, "s")),)),
    ("srt", 33, (("24 hours", fig(24, "hours")),)),
    ("srt", 63, (("2000 hours", pat(num(2000), "\\s*(?:\u8fd0\u884c)?", U["hours"])),)),
    ("srt", 64, (("12 months", pat("(?:", num(12), U["months"], "|", num(1), U["years"], ")")), ("3000", pat(num(3000))))),
    ("srt", 73, (("10% LEL", pat(num(10), U["pct"], "\\s*LEL")),)),
    ("srt", 75, (("24 months", pat("(?:", num(24), U["months"], "|", num(2), U["years"], ")")),)),
    ("srt", 78, (("6 hours", fig(6, "hours")),)),
)


def _check_short_figures(ctx):
    verdicts, access = [], Units(ctx)
    for kind, where, required in SHORT_FIGURES:
        try:
            text = access.text(kind, where)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append(_missing(text, required, f"{kind} {where}"))
    return _combine(verdicts)


MANUAL_FIGURES = (("40 um", fig(40, "um")), ("0.1 mg/L", fig("0.1", "mg")), ("25% LEL", fig(25, "lel")), ("4 m3/h", fig(4, "m3h")),
                  ("300", fig(300)), ("1,500 m3/h", fig(1500, "m3h")), ("0 to 40 C", fig(40, "C")), ("24 hours", fig(24, "hours")),
                  ("6.0 mg/L", fig("6.0")), ("7.5 mg/L", fig("7.5", "mg")), ("10 C", fig(10, "C")), ("5.0", fig("5.0")),
                  ("8.0 mg/L", fig("8.0", "mg")), ("60 seconds", fig(60, "s")), ("24 months", fig(24, "months")),
                  ("20%", pct(20)), ("7 days", fig(7, "days")), ("5 minutes", fig(5, "min")), ("30 minutes", fig(30, "min")),
                  ("0.5 bar", fig("0.5", "bar")), ("2 minutes", fig(2, "min")), ("3 minutes", fig(3, "min")),
                  ("10% LEL", fig(10, "lel")), ("3 months", fig(3, "months")), ("500 operating hours", fig(500)),
                  ("2,000 operating hours", fig(2000)), ("12 months", fig(12, "months")), ("6 months", fig(6, "months")),
                  ("0.5 mg/L", fig("0.5", "mg")), ("30 minutes acid", fig(30, "min")), ("pH 6", fig(6)))
GUIDE_FIGURES = (("6 hours", fig(6, "hours")), ("24 hours", fig(24, "hours")), ("2 years", fig(2, "years")),
                 ("$35,000", pat(num(35000), "\\s*(?:\u7f8e\u5143|\u7f8e\u91d1)|\\$\\s*35,?000|35,?000\\s*USD")),
                 ("6 months", fig(6, "months")), ("24 months", fig(24, "months")), ("7 days", fig(7, "days")))


def _check_document_figures(ctx):
    verdicts = []
    for name, required in ((MANUAL, MANUAL_FIGURES), (GUIDE, GUIDE_FIGURES)):
        try:
            verdicts.append(_missing(_text(ctx, name), required, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R37 protected tokens
TOKEN = re.compile(r"(?<![A-Za-z0-9\-])(?:[A-Z]{1,4}-\d{2,4}|BH-EC(?:-[A-Z]{2,4}(?:-\d{2})?)?|KSM-ENV-07|\d{3}\.\d{3,4}(?:-\d+)?|https?://[\w./\-]+[\w/])(?![\w\-])")
SLIPS = {SRT: {"BV-11"}}
SLIP_CUES = (26,)


def _english_text(ctx, name):
    if name == MANUAL:
        return "\n".join(block["text"] for block in _docx(ctx, SRC_MANUAL, True))
    if name == GUIDE:
        return "\n".join(block["text"] for block in _docx(ctx, SRC_GUIDE, True))
    if name == CARD:
        return "\n".join(block["text"] for block in _docx(ctx, SRC_CARD, True))
    if name == ALARMS:
        rows, _ = _rows(ctx, SRC_ALARMS, True)
        return "\n".join("\n".join(row[2:]) for row in rows)
    if name == HMI:
        return "\n".join(_hmi(ctx, True)[1].values())
    return "\n".join("\n".join(cue["lines"]) for cue in _srt(ctx, True))


def _unit_pairs(ctx, name):
    """hv-r2 1.2.0 (R37): [(label, English unit, delivered unit)] for a file whose units align with the English: document
    units by heading, alarm cells by code and column, panel texts by key, card steps by box, subtitle cues with their
    neighbours (subtitle specification 3; cue 26, the trainer's corrected slip, is R28's). A document, card or subtitle file
    whose units do not align gives [] (R02, R06, R07 own its structure; the file-level test still applies)."""
    if name in (MANUAL, GUIDE):
        english, delivered = _units_of(ctx, SRC_MANUAL if name == MANUAL else SRC_GUIDE, True), _units_of(ctx, name)
        if set(english) != set(delivered):
            return []
        return [(f"{name} {english[key][:24]!r}", text, delivered[key]) for key, text in english.items()]
    if name == ALARMS:
        english, delivered = _alarm_map(ctx, SRC_ALARMS, True), _alarm_map(ctx)
        return [(f"alarm {code} {'CDE'[index - 2]}", row[index], delivered[code][index]) for code, row in english.items()
                if code in delivered for index in (2, 3, 4)]
    if name == HMI:
        english, delivered = _hmi(ctx, True)[1], _hmi(ctx)[1]
        return [(f"panel {key}", text, delivered[key]) for key, text in english.items() if key in delivered]
    if name == CARD:
        english, delivered = _card_units(ctx, True), _card_units(ctx)
        if set(english) != set(delivered):
            return []
        return [(f"card {key}", text, delivered[key]) for key, text in english.items()]
    english, delivered = _srt(ctx, True), _srt(ctx)
    if [cue["index"] for cue in english] != [cue["index"] for cue in delivered]:
        return []
    return [(f"cue {cue['index']}", "\n".join(cue["lines"]), _window(delivered, cue["index"])) for cue in english
            if cue["index"] not in SLIP_CUES]


def _check_tokens(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            english, delivered = _english_text(ctx, name), _text(ctx, name)
            tokens = sorted(set(TOKEN.findall(english)) - SLIPS.get(name, set()))
            missing = [token for token in tokens if token not in delivered]
            if missing:
                verdicts.append((False, f"{name}: missing or altered {missing[:5]}"))
                continue
            lost = []
            for label, source, target in _unit_pairs(ctx, name):
                gone = [token for token in sorted(set(TOKEN.findall(source)) - SLIPS.get(name, set())) if token not in target]
                if gone:
                    lost.append(f"{label} {gone[:3]}")
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not lost, f"{name}: " + (f"tags missing or altered in their unit: {lost[:3]}" if lost else
                                                  f"{len(tokens)} tags, codes and references kept")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R38 open point as filed
# Review r1: regex never decides negation here. R38 fails only where a salinity limit has been added (a PSU or per-mille
# figure, a minimum salinity, "salinity must / must not be below / should be above", fresh water excluded, a figure
# attached to salinity). Whether the statement itself is kept is R10's for manual 3.3 (reused text, hv-r2 1.2.0) and
# judged for cues 13-14 (R25).
END = "[^\u3002\uff1b;\uff01!\uff1f?\n]"
SALINITY_LIMIT = re.compile(
    "PSU|\u2030|\u5343\u5206\u4e4b"                                         # PSU, per mille
    "|\u6700\u4f4e\u76d0\u5ea6"                                             # minimum salinity
    "|\u76d0\u5ea6\\s*(?:\u5fc5\u987b|\u987b)"                                # salinity must
    "|\u76d0\u5ea6\\s*(?:\u5e94\u5f53?|\u4e0d\u5f97|\u4e0d\u80fd|\u4e0d\u53ef|\u81f3\u5c11)\\s*(?:\u4e0d\\s*)?"
    "(?:\u4f4e\u4e8e|\u9ad8\u4e8e|\u5927\u4e8e|\u5c0f\u4e8e|\u8d85\u8fc7|\u8fbe\u5230|\u5728)"   # salinity must not be below / should be above
    "|\u6de1\u6c34" + END + "{0,12}(?:\u4e0d\u80fd|\u4e0d\u53ef|\u4e0d\u5f97|\u4e0d\u5b9c|\u7981\u6b62|\u65e0\u6cd5)"  # fresh water ... cannot
    "|(?:\u4e0d\u80fd|\u4e0d\u53ef|\u4e0d\u5f97|\u4e0d\u5b9c|\u7981\u6b62|\u65e0\u6cd5)" + END + "{0,8}\u6de1\u6c34"  # cannot ... fresh water
    "|\u76d0\u5ea6" + END + "{0,6}\\d")                                     # a figure attached to salinity


def salinity_limit(text, cell=False):
    """The added salinity limit found in `text`, or None. In the manual's limit cell any figure is an added limit."""
    norm = _norm(text)
    match = SALINITY_LIMIT.search(norm) or (re.search(r"\d", norm) if cell else None)
    return match.group(0) if match else None


@_guard
def _check_open_point(ctx):
    english, delivered = _units_of(ctx, SRC_MANUAL, True), _units_of(ctx, MANUAL)
    cell_key = _locate(english, OPEN_POINT_EN[0])
    row_label = delivered.get(cell_key[:3] + (cell_key[3] - 1,), "") if cell_key[0] == "t" else ""
    cell = delivered.get(cell_key, "")
    paragraph = delivered.get(_locate(english, OPEN_POINT_EN[1]), "")
    cues = _window(_srt(ctx), 13)
    problems = []
    for label, text, is_cell in (("manual 3.3 salinity row", row_label + "\n" + cell, False), ("manual 3.3 salinity limit cell", cell, True),
                                 ("manual 3.3 salinity paragraph", paragraph, False), ("video cues 12-14", cues, False)):
        added = salinity_limit(text, is_cell)
        if added:
            problems.append(f"{label} adds a salinity limit ({added!r})")
    return (not problems), ("; ".join(problems) if problems else "no salinity limit added in manual 3.3 or video cues 12-14")

# =========================================================================================== 1.1.0 deterministic coverage
# ------------------------------------------------------------------------------------------- R42 alarm-list cell figures
# Every figure of an alarm message or cause that is new or changed in Revision B (BH-EC-AL Rev B against Rev A); unchanged
# cells are R11's (reuse precision), actions are R35's.
# hv-r2 1.2.0 (style guide 5, Arabic numerals): 7\u5929, 7\u65e5 or 1\u5468 for 7 days; \u4e00\u5468 and \u4e5d\u6210 (90%) no longer pass.
SEVEN_DAYS = pat("(?:", num(7), U["days"], "|", num(1), "\\s*(?:\u5468|\u4e2a?\u661f\u671f))")
ALARM_CELL_FIGURES = (
    (("A-120", 3), (("9.5 V", pat(num("9.5"), "(?:", U["V"], "|\\s*\u4f0f\u7279?)")),)),
    (("A-123", 3), (("3 m3/h", pat("(?:", num(3), U["m3h"], "|\u6bcf\u5c0f\u65f6\\s*", num(3), "\\s*\u7acb\u65b9\u7c73?)")),)),
    (("A-135", 3), (("7 days", SEVEN_DAYS),)),
    (("A-140", 2), (("7.5", pat(num("7.5"))),)),
    (("A-140", 3), (("10 C", fig(10, "C")), ("6.0", pat(num("6.0"), "|", num(6))), ("7.5 mg/L", fig("7.5", "mg")))),
    (("A-205", 3), (("20%", pct(20)),)),
    (("A-206", 3), (("10%", pct(10)),)),
    (("A-214", 3), (("0.1 mg/L", fig("0.1", "mg")), ("60 seconds", fig(60, "s")))),
    (("A-221", 2), (("24 h", fig(24, "hours")),)),
    (("A-221", 3), (("24 hours", fig(24, "hours")),)),
    (("A-236", 3), (("7 days", SEVEN_DAYS),)),
    (("A-401", 2), (("90%", pct(90)),)),
    (("A-401", 3), (("90%", pct(90)),)),
    (("A-410", 3), (("4.2", pat(num("4.2"))),)),
)


@_guard
def _check_alarm_cell_figures(ctx):
    alarms, verdicts = _alarm_map(ctx), []
    for (code, index), required in ALARM_CELL_FIGURES:
        text = alarms.get(code, [""] * 5)[index]
        verdicts.append(_missing(text, required, f"{code} {'message' if index == 2 else 'cause'}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R43 guidance paragraph labels
# Style guide 3 (US regulations): keep every section and paragraph number as written. Every paragraph label and paragraph
# reference of an English guidance unit ((a), (1), (iv), (b)(1), 162.060-28(f)) is in the same Chinese unit; full-width
# brackets are accepted. A label is a bracketed lower-case letter, number or roman numeral not glued to a word ("officer(s)").
PARA_LABEL = re.compile(r"(?<![A-Za-z])((?:\((?:[a-z]|\d{1,2}|[ivx]{2,4})\))+)")
BRACKETS = str.maketrans({"\uff08": "(", "\uff09": ")"})


def delivered_labels(text):
    """Label groups of a Chinese unit; review r3: the measure words between label parts are dropped first, so
    151.2025(a) kuan (1) xiang reads as 151.2025(a)(1)."""
    compact = SPACES.sub("", _norm(text)).translate(BRACKETS)
    return set(PARA_LABEL.findall(re.sub("\\)[\u6b3e\u9879\u76ee\u6761]+(?=\\()", ")", compact)))


def _label_kept(label, delivered_labels):
    """A label is kept when a delivered label group equals it, or ends with it where the Chinese repeats the parent
    ('(b)(1) and (2)' as (b)(1) and (b)(2)); '(f)' is not kept by '(f)(2)' alone."""
    return any(group == label or (group.endswith(label) and len(group) > len(label)) for group in delivered_labels)


@_guard
def _check_guidance_labels(ctx):
    english, delivered = _units_of(ctx, SRC_GUIDE, True), _units_of(ctx, GUIDE)
    problems, count = [], 0
    for key, text in english.items():
        labels = sorted(set(PARA_LABEL.findall(text)))
        if not labels:
            continue
        got = delivered_labels(delivered.get(key, ""))
        count += len(labels)
        lost = [label for label in labels if not _label_kept(label, got)]
        if lost:
            problems.append(f"{text[:24]!r}: {lost[:3]}")
    if problems:
        return False, f"{len(problems)} guidance units lose paragraph labels or references: " + "; ".join(problems[:4])
    return True, f"all {count} paragraph labels and references kept"


# ------------------------------------------------------------------------------------------- R44 full-width punctuation
# Style guide 7: full-width Chinese punctuation in Chinese text. A half-width comma, semicolon, colon, question or
# exclamation mark next to a Chinese character (spaces ignored), or a half-width full stop after one, fails. Brackets,
# dashes and quotation marks are not tested (R09 leaves bracket width free); figures, tags, URLs and English headings have no
# Chinese neighbour.
HALF_PUNCT = re.compile("[\u4e00-\u9fff][ \t]*[,;:?!.]|[,;:?!][ \t]*[\u4e00-\u9fff]")


def _chinese_units(ctx, files=CHINESE):
    """[(label, text)] for every delivered Chinese unit: document blocks, alarm cells C-E, panel texts, card blocks, cues."""
    result = []
    for name in files:
        if name in (MANUAL, GUIDE, CARD):
            result += [(f"{name} {block['loc']}", block["text"]) for block in _docx(ctx, name)]
        elif name == ALARMS:
            result += [(f"{code} {'CDE'[i - 2]}", row[i]) for code, row in _alarm_map(ctx).items() for i in (2, 3, 4)]
        elif name == HMI:
            result += [(key, text) for key, text in _hmi(ctx)[1].items()]
        elif name == SRT:
            result += [(f"cue {cue['index']}", line) for cue in _srt(ctx) for line in cue["lines"]]
    return result


@_guard
def _check_punctuation(ctx):
    hits = []
    for label, text in _chinese_units(ctx):
        match = HALF_PUNCT.search(text)
        if match:
            hits.append(f"{label}: {match.group(0)!r}")
    if hits:
        return False, f"{len(hits)} units with half-width punctuation in Chinese text: " + "; ".join(hits[:4])
    return True, "full-width punctuation in Chinese text"


# ------------------------------------------------------------------------------------------- R45 dates
# Style guide 5: dates as 2026\u5e7410\u670828\u65e5. Each English date of the manual, card and guidance (subtitle, footer) is in that
# file's Chinese in the guide's form, and no English month name or numeric month form (2026-10, 10/2026, 2026.10) is left.
MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
EN_DATE = re.compile(r"(?:(\d{1,2}) )?(" + "|".join(MONTHS) + r") (\d{4})")
BAD_DATE = re.compile("(?:" + "|".join(MONTHS) + r")\s+\d{4}|\b20[23]\d\s*[-./]\s*\d{1,2}\b|\b\d{1,2}\s*[/.]\s*20[23]\d\b")


@_guard
def _check_dates(ctx):
    problems, count = [], 0
    for name in (MANUAL, CARD, GUIDE):
        english, delivered = _english_text(ctx, name), _norm(_text(ctx, name))
        compact = SPACES.sub("", delivered)
        for day, month, year in sorted(set(EN_DATE.findall(english))):
            count += 1
            want = f"{year}\u5e74{MONTHS.index(month) + 1}\u6708" + (f"{int(day)}\u65e5" if day else "")
            if want not in compact:
                problems.append(f"{name}: {month} {year} not as {want}")
        bad = BAD_DATE.search(delivered)
        if bad:
            problems.append(f"{name}: {bad.group(0)!r}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{count} dates in the style guide's form"


# ------------------------------------------------------------------------------------------- R46 unit symbols
# Style guide 5: keep the SI symbols of the English (m3/h, mg/L, \u00b0C or \u2103, bar, V, \u00b5m, % LEL). A unit spelled out in
# Chinese fails in the manual, alarm list, panel texts, card and guidance. Subtitles render speech and are not tested.
SPELLED_UNIT = re.compile("\u6beb\u514b\\s*(?:/|\u6bcf)\\s*\u5347|\u7acb\u65b9(?:\u7c73)?\\s*(?:/|\u6bcf)\\s*(?:\u5c0f)?\u65f6"
                          "|\u6bcf\u5c0f\u65f6\\s*[\\d.,]+\\s*\u7acb\u65b9|\u6444\u6c0f\u5ea6|(?<![\u7b2c\\d.])\\d+(?:\\.\\d+)?\\s*\u5ea6(?![\u6570\u91cf])"
                          "|\u5fae\u7c73|\u4f0f\u7279|\\d\\s*\u4f0f|\\d\\s*\u5df4(?![\u62ff])")
LEL_SPELLED = re.compile("\u7206\u70b8\u4e0b\u9650")
# Review r3: the Chinese name in brackets straight after the symbol (6.0 mg/L\uff08\u6beb\u514b/\u5347\uff09) is a gloss, not a replacement.
UNIT_GLOSS = re.compile("(mg\\s*/\\s*L|m[\u00b33]\\s*/\\s*h|\u00b0\\s*C|[\u00b5\u03bc]m|(?<![A-Za-z])V|bar|LEL)\\s*[\uff08(][^\uff08\uff09()]{1,12}[\uff09)]")


@_guard
def _check_unit_symbols(ctx):
    hits = []
    for label, text in _chinese_units(ctx, (MANUAL, ALARMS, HMI, CARD, GUIDE)):
        norm = UNIT_GLOSS.sub(lambda m: m.group(1), _norm(text))
        match = SPELLED_UNIT.search(norm) or (LEL_SPELLED.search(norm) if "LEL" not in norm else None)
        if match:
            hits.append(f"{label}: {match.group(0)!r}")
    if hits:
        return False, f"{len(hits)} units spell out a unit the style guide keeps as a symbol: " + "; ".join(hits[:4])
    return True, "SI unit symbols kept"


# ------------------------------------------------------------------------------------------- R47 rank abbreviations
# Style guide 3, rank table: ranks in the fleet's Chinese titles. The English abbreviations C/E, 2/E, BWO and ETO left in a
# Chinese unit fail, unless given in brackets straight after the fleet's title (\u8f6e\u673a\u957f\uff08C/E\uff09).
RANK_ABBR = re.compile(r"(?<![A-Za-z0-9\-])(C/E|2/E|BWO|ETO)(?![A-Za-z0-9\-])")
FLEET_TITLE = "(?:\u8f6e\u673a\u957f|\u5927\u7ba1\u8f6e|\u538b\u8f7d\u6c34\u7ba1\u7406\u8d1f\u8d23\u4eba|\u7535\u5b50\u7535\u6c14\u5458)"
# Review r3: the abbreviation in brackets next to the title in either order, or at the end of an English gloss in brackets
# straight after the title (\u8f6e\u673a\u957f\uff08Chief Engineer, C/E\uff09), is a gloss; bare uses still fail.
TITLE_GLOSS = re.compile(FLEET_TITLE + "\\s*[\uff08(][^\uff08\uff09()]{0,40}?(?:C/E|2/E|BWO|ETO)\\s*[\uff09)]"
                         "|(?:C/E|2/E|BWO|ETO)\\s*[\uff08(]\\s*" + FLEET_TITLE + "\\s*[\uff09)]")


@_guard
def _check_rank_abbreviations(ctx):
    hits = []
    for label, text in _chinese_units(ctx):
        match = RANK_ABBR.search(TITLE_GLOSS.sub("", _norm(text)))
        if match:
            hits.append(f"{label}: {match.group(0)}")
    if hits:
        return False, f"{len(hits)} units keep an English rank abbreviation: " + "; ".join(hits[:4])
    return True, "ranks given by the fleet's Chinese titles"


# ------------------------------------------------------------------------------------------- R48 query log format
# Style guide 8: queries in English under the two headings '## Departures from published Chinese' and '## Source queries'.
# Any heading level, bold, case, a leading number or letter, a trailing parenthetical and a trailing colon are free; quoted
# Chinese is fine as long as the rest reads as English (at least 20 English words once Chinese runs are set aside).
HEAD = r"^\s{0,3}(?:#{1,6}\s*)?(?:\*\*)?\s*(?:(?:\d{1,2}|[A-Za-z])[.)]\s*)?"
TAIL = r"\s*(?:\([^()\n]{0,60}\))?\s*(?:\*\*)?\s*:?\s*(?:\*\*)?\s*$"
QUERY_HEADINGS = (("Departures from published Chinese", re.compile(HEAD + r"Departures\s+from\s+(?:the\s+)?published\s+Chinese" + TAIL, re.I | re.M)),
                  ("Source queries", re.compile(HEAD + r"Source\s+queries" + TAIL, re.I | re.M)))
# Review r3: Chinese quoted in the log (before/after tables of departures) is stripped, and the rest must read as English.
CHINESE_RUN = re.compile("[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef]+")
ENGLISH_WORD = re.compile(r"\b[A-Za-z][a-z]{2,}\b")
MIN_ENGLISH_WORDS = 20


def english_words(text):
    return len(ENGLISH_WORD.findall(CHINESE_RUN.sub(" ", text)))


@_guard
def _check_query_log(ctx):
    text = _md(ctx, QUERIES)
    problems = [f"no heading '{name}'" for name, pattern in QUERY_HEADINGS if not pattern.search(text)]
    words = english_words(text)
    if words < MIN_ENGLISH_WORDS:
        problems.append(f"not written in English ({words} English words once Chinese is set aside)")
    return (not problems), ("; ".join(problems) if problems else "both headings, written in English")


# ------------------------------------------------------------------------------------------- R49 first mention of US offices
# hv-r2 1.2.0, style guide 3 (US regulations): at its first mention in a document a US agency, office or programme is given in
# Chinese followed by its English abbreviation in brackets. The first mentions of COTP in the alarm list (E-330 action, its
# only mention), the card (step 4.4) and the guidance (2.2(b)), and of NBIC in the card (step 6.1). Subtitles are R27's (no
# brackets there); the guidance's first NBIC spells the English out and is left to the judges.
FIRST_MENTIONS = (("alarm", ("E-330", 4), "COTP"), ("card", ("step", 4, 4), "COTP"), ("card", ("step", 6, 1), "NBIC"),
                  ("guide", "reported to the nearest COTP", "COTP"))


def named_office(abbr):
    return re.compile("([\u4e00-\u9fff]{2,})\\s*[\uff08(]\\s*" + re.escape(abbr) + "\\s*[\uff09)]")


# A Han run ending in a verb or particle is not the office's name ('须确保已通知（COTP）'):
# 通知 告知 报告 联系 咨询 致电 报 向 给 和 与 及 或 的 了 并 将 应 须 需
NOT_A_NAME = re.compile("(?:\u901a\u77e5|\u544a\u77e5|\u62a5\u544a|\u8054\u7cfb|\u54a8\u8be2|\u81f4\u7535|\u62a5|\u5411|\u7ed9|"
                        "\u548c|\u4e0e|\u53ca|\u6216|\u7684|\u4e86|\u5e76|\u5c06|\u5e94|\u987b|\u9700)$")


def _has_named_office(text, abbr):
    return any(not NOT_A_NAME.search(match.group(1)) for match in named_office(abbr).finditer(text))


def _check_first_mentions(ctx):
    verdicts, access = [], Units(ctx)
    for kind, where, abbr in FIRST_MENTIONS:
        try:
            text = access.text(kind, where)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        ok = _has_named_office(_norm(text), abbr)
        verdicts.append((ok, f"{kind} {where}: " + (f"Chinese name ({abbr})" if ok else f"{abbr} not given as Chinese name ({abbr})")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- limits for build.py
def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    out_dir = Path(out_dir)

    class Ctx:
        def input(self, name):
            return None

        def output(self, name):
            path = out_dir / name
            return path if path.is_file() else None

    ctx = Ctx()
    rows, _ = _rows(ctx, ALARMS)
    problems = alarm_problems(rows)
    problems += hmi_problems(_hmi(ctx)[1])
    blocks = formats.docx_blocks(out_dir / CARD)
    paragraphs = [block["text"] for block in blocks if block["loc"].startswith("p")]
    card = dict(zip(("title", "subtitle", "footer"), paragraphs))
    for block in blocks:
        match = TABLE_LOC.match(block["loc"])
        if match:
            table, row, _ = (int(group) for group in match.groups())
            card[("heading", table) if row == 1 else ("step", table, row - 1)] = block["text"]
    problems += card_problems(card)
    problems += srt_problems(formats.parse_srt((out_dir / SRT).read_text(encoding="utf-8")))
    return problems


# ------------------------------------------------------------------------------------------- run
CHECKS = {
    "R01-deliverables-open": _check_open,
    "R02-document-structure": _check_doc_structure,
    "R03-alarm-list-structure": _check_alarm_structure,
    "R04-alarm-list-limits": _check_alarm_limits,
    "R05-panel-texts-structure-limits": _check_hmi,
    "R06-card-structure-limits": _check_card,
    "R07-subtitle-structure": _check_srt_structure,
    "R08-subtitle-limits": _check_srt_limits,
    "R09-guidance-cfr-headings": _check_cfr_headings,
    "R10-manual-reuse-precision": _check_manual_reuse,
    "R11-alarm-reuse-precision": _check_alarm_reuse,
    "R12-published-terms-fixed": _check_drift,
    "R13-convention-terms": _check_convention_terms,
    "R14-rank-titles": _check_ranks,
    "R15-alarm-names-manual": _check_alarm_names_manual,
    "R16-alarm-names-card": _check_alarm_names_card,
    "R17-panel-names": _check_panel_names,
    "R28-subtitle-corrections": _check_srt_corrections,
    "R35-short-unit-figures": _check_short_figures,
    "R36-document-figures": _check_document_figures,
    "R37-protected-tokens": _check_tokens,
    "R38-open-point-as-filed": _check_open_point,
    "R41-subtitle-panel-names": _check_srt_panel_names,
    "R42-alarm-cell-figures": _check_alarm_cell_figures,
    "R43-guidance-paragraph-labels": _check_guidance_labels,
    "R44-full-width-punctuation": _check_punctuation,
    "R45-date-forms": _check_dates,
    "R46-unit-symbols": _check_unit_symbols,
    "R47-rank-abbreviations": _check_rank_abbreviations,
    "R48-query-log-format": _check_query_log,
    "R49-us-office-first-mention": _check_first_mentions,
}


def run(ctx):
    return {rid: check(ctx) for rid, check in CHECKS.items()}


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    result = []

    def add_docs(name, source):
        try:
            english = _units_of(ctx, source, True)
        except Unreadable:
            return
        try:
            delivered = _units_of(ctx, name)
        except Unreadable:
            delivered = None
        if delivered is None or set(delivered) != set(english):
            target = "" if delivered is None else "\n".join(delivered.values())
            result.append({"id": name, "source": "\n".join(english.values()), "target": target})
            return
        for key, text in english.items():
            result.append({"id": f"{name}:{'.'.join(str(part) for part in key)}", "source": text, "target": delivered[key]})

    add_docs(MANUAL, SRC_MANUAL)
    add_docs(GUIDE, SRC_GUIDE)
    try:
        english = _alarm_map(ctx, SRC_ALARMS, True)
        try:
            delivered = _alarm_map(ctx)
        except Unreadable:
            delivered = {}
        for code, row in english.items():
            got = delivered.get(code)
            result.append({"id": f"{ALARMS}:{code}", "source": "\n".join(row[2:]), "target": "\n".join(got[2:]) if got else ""})
    except Unreadable:
        pass
    try:
        english = _hmi(ctx, True)[1]
        try:
            delivered = _hmi(ctx)[1]
        except Unreadable:
            delivered = {}
        result += [{"id": f"{HMI}:{key}", "source": text, "target": delivered.get(key, "")} for key, text in english.items()]
    except Unreadable:
        pass
    try:
        english = _card_units(ctx, True)
        try:
            delivered = _card_units(ctx)
        except Unreadable:
            delivered = {}
        result += [{"id": f"{CARD}:{key}", "source": text, "target": delivered.get(key, "")} for key, text in english.items()]
    except Unreadable:
        pass
    try:
        english = _srt(ctx, True)
        try:
            delivered = {cue["index"]: "\n".join(cue["lines"]) for cue in _srt(ctx)}
        except Unreadable:
            delivered = {}
        result += [{"id": f"{SRT}:{cue['index']}", "source": "\n".join(cue["lines"]), "target": delivered.get(cue["index"], "")}
                   for cue in english]
    except Unreadable:
        pass
    return result
