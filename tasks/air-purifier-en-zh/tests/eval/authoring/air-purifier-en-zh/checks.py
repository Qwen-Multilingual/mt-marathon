"""Deterministic checks and MQM unit alignment for air-purifier-en-zh.

Every limit uses the counting rule of china/platform-pack-spec.en.md section 1, implemented once in units(); build.py
enforces the same limits on the golden package and the alternatives. Non-ASCII characters in string literals are
written as escapes (generated from a readable source); comments keep their CJK.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

PAGES = "product-pages.zh-CN.md"
PRESS = "press-release.zh-CN.docx"
DECK = "launch-deck.zh-CN.pptx"
SPEC = "spec-sheet.zh-CN.xlsx"
LISTING = "listing-fields.zh-CN.json"
CARTON = "carton-panels.zh-CN.xlsx"
FILM = "showroom-film.zh-CN.srt"
POSTS = "social-posts.zh-CN.json"
NOTICE = "correction-notice.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (PAGES, PRESS, DECK, SPEC, LISTING, CARTON, FILM, POSTS, NOTICE, QUERIES)
CHINESE = (PAGES, PRESS, DECK, SPEC, LISTING, CARTON, FILM, POSTS)
SRC_PAGES = "global/product-pages.en.md"
SRC_PRESS = "global/press-release.en.docx"
SRC_DECK = "global/launch-deck.en.pptx"
SRC_SPEC = "global/spec-sheet.en.xlsx"
SRC_LISTING = "global/listing-copy.en.json"
SRC_CARTON = "global/carton-panels.en.xlsx"
SRC_FILM = "global/showroom-film.en.srt"
SRC_POSTS = "global/social-posts.en.json"
PUBLISHED_PAGE = "published/stillroom-40-page.zh-CN.md"
PRINTED_LABEL = "published/stillroom-50-pro-filter-label.zh-CN.md"

# ------------------------------------------------------------------------------------------- packet limits
# platform-pack-spec.en.md sections 2-6 (width units under section 1).
DECK_LIMITS = [
    {"Title": 10, "Body": 24, "Callout": 20},
    {"Title": 20, "Body": 74},
    {"Title": 20, "Body": 128},
    {"Title": 14, "Body": 58, "Callout": 20, "Footnote": 60},
    {"Title": 14, "Body": 71, "Callout": 20, "Footnote": 60},
    {"Title": 18, "Body": 78, "Callout": 22, "Footnote": 60},
    {"Title": 18, "Body": 78, "Callout": 41},
    {"Title": 16, "Body": 98},
    {"Title": 14, "Body": 83, "Callout": 65},
    {"Title": 20, "Body": 80, "Callout": 28},
    {"Title": 16, "Body": 82},
    {"Title": 20, "Body": 78, "Callout": 15},
    {"Title": 11, "Body": 87, "Callout": 47},
    {"Title": 18, "Body": 122},
    {"Title": 11, "Body": 74},
    {"Title": 9, "Body": 101, "Callout": 12},
    {"Title": 5, "Body": 27, "Callout": 30},
]
CARTON_LIMITS = {
    "P30-FR": 87, "P30-PF": 134, "P30-FC": 123, "P30-SF": 139, "P30-TP": 42, "P30-QS": 115, "P30-FL": 127,
    "P50-FR": 87, "P50-PF": 137, "P50-FC": 123, "P50-SF": 139, "P50-TP": 42, "P50-QS": 115, "P50-FL": 129,
    "P50P-FR": 94, "P50P-PF": 150, "P50P-FC": 122, "P50P-SF": 139, "P50P-TP": 42, "P50P-QS": 104, "P50P-FL": 130,
}
LISTING_LIMITS = {"title": 100, "mobile_title": 54, "bullet": 60, "reply": 108}
POST_LIMITS = {"title": 34, "body": 120}
FILM_LINE = 46
FILM_CPS = 10


def units(text):
    """Platform and pack spec 1: printable ASCII (space included) counts 1, line breaks (paragraph or soft) 0, every other character 2."""
    total = 0
    for ch in text:
        if ch in "\n\r\v":
            continue
        total += 1 if " " <= ch <= "~" else 2
    return total


def cue_seconds(cue):
    return (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff0e\uff05\uff1a", "0123456789.%:")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")


def _norm(text):
    return text.translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
class Unreadable(Exception):
    pass


def _md(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _md_blocks(ctx, name, source=False):
    return formats.md_blocks(_md(ctx, name, source))


def _docx(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return formats.docx_blocks(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as DOCX: {type(exc).__name__}") from None


def _deck(ctx, source=False):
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


def _json(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _cells(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None


def _srt(ctx, source=False):
    path = ctx.input(SRC_FILM) if source else ctx.output(FILM)
    if path is None:
        raise Unreadable(FILM + " is missing")
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{FILM} cannot be parsed as SRT: {exc}") from None


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for item in value.values():
            yield from _strings(item)


def _sheets(ctx, name, source=False):
    """[(sheet title, {coord: cell})] in workbook order (sheet names may be translated)."""
    return list(_cells(ctx, name, source).items())


def _text(ctx, name):
    if name == PRESS:
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == DECK:
        return "\n".join("\n".join(slide["boxes"].values()) + "\n" + slide["notes"] for slide in _deck(ctx))
    if name in (LISTING, POSTS):
        return "\n".join(_strings(_json(ctx, name)))
    if name in (SPEC, CARTON):
        return "\n".join(str(cell["value"]) for _, cells in _sheets(ctx, name) for cell in cells.values() if cell["value"] is not None)
    if name == FILM:
        return "\n".join(" ".join(cue["lines"]) for cue in _srt(ctx))
    return _md(ctx, name)


def _guard(function):
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


# ------------------------------------------------------------------------------------------- figure patterns
NB = "(?<![\\d.])"
NA = "(?![\\d]|\\.\\d)"
CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CNB = "(?<![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07])"
CNA = "(?![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])"


def cn(n):
    if n != int(n) or n < 1 or n >= 100:
        return "@@"
    n = int(n)
    if n < 10:
        alts = [CN_DIGITS[n]] + (["\u4e24"] if n == 2 else [])
    elif n < 20:
        alts = ["\u5341" + (CN_DIGITS[n - 10] if n > 10 else "")]
    else:
        tens, rest = divmod(n, 10)
        alts = [CN_DIGITS[tens] + "\u5341" + (CN_DIGITS[rest] if rest else "")]
    return CNB + "(?:" + "|".join(alts) + ")" + CNA


def _num(value):
    text = str(value)
    return NB + text.replace(".", "\\.") + NA


def _p(text):
    return re.compile(text)


M3H = "(?:m\u00b3/h|m3/h|m\\^3/h|\u7acb\u65b9\u7c73/\u5c0f\u65f6|\u7acb\u65b9\u7c73\u6bcf\u5c0f\u65f6|\u7acb\u65b9\u7c73/\u65f6)"
DBU = "(?:dB\\s*[(\uff08]\\s*A\\s*[)\uff09]|dBA|dB|\u5206\u8d1d)"
LIST_SEP = "(?:[\u3001\uff0c,/\u548c\u53ca\u4e0e\u6216]|\u4ee5\u53ca)"


def shared(n, unit):
    """1.0.1: n with its own unit, or n as a member of a coordinated list (、，,/和及与或以及) whose last member carries the unit."""
    return (_num(n) + "(?:\\s*" + unit + "|(?=(?:\\s*" + LIST_SEP + "\\s*[^\\d\uff0c\u3002\uff1b\\n]{0,16}\\d+(?:\\.\\d+)?)+\\s*" + unit + "))")


def m3h(n):
    """1.2.0: also 每小时N m³ / m3, beside 每小时N立方米."""
    return _p("(?:" + shared(n, M3H) + "|\u6bcf\u5c0f\u65f6\\s*" + _num(n) + "\\s*(?:\u7acb\u65b9\u7c73|m\u00b3|m3))")


def m2(n):
    return _p(_num(n) + "\\s*(?:m\u00b2|m2|\u5e73\u65b9\u7c73|\u5e73\u7c73)")


def db(n):
    return _p(shared(n, DBU))


def pct(n):
    return _p("(?:" + _num(n) + "\\s*%|\u767e\u5206\u4e4b" + cn(n) + ")")


def months(n):
    year = "|" + CNB + "\u4e00\u5e74" if n == 12 else ""
    return _p("(?:(?:" + _num(n) + "|" + cn(n) + ")\\s*\u4e2a\u6708" + year + ")")


def minutes(n):
    hour = "|(?:" + NB + "1|\u4e00)\\s*(?:\u4e2a)?\u5c0f\u65f6" if n == 60 else ""
    return _p("(?:(?:" + _num(n) + "|" + cn(n) + ")\\s*(?:\u5206\u949f|min)" + hour + ")")


def seconds(n):
    return _p("(?:" + _num(n) + "|" + cn(n) + ")\\s*(?:\u79d2|s(?![a-z]))")


def unit(n, names):
    return _p(_num(n) + "\\s*(?:" + names + ")")


def lit(text):
    return re.compile(re.escape(text))


CM = "cm|\u5398\u7c73|\u516c\u5206"
KG = "kg|\u516c\u65a4|\u5343\u514b"
WATT = "W(?![a-zA-Z])|\u74e6"
UM = _p(NB + "0\\.3\\s*(?:\u00b5m|\u03bcm|um|\u5fae\u7c73)")
EFF = pct(99.95)
TWO_WEEKS = _p("(?:\u4e24|\u4e8c|2)\\s*(?:\u5468|\u4e2a?\u661f\u671f|\u4e2a?\u793c\u62dc)|\u534a\u4e2a\u6708")
TWO_YEARS = _p("(?:\u4e24|\u4e8c|2)\\s*\u5e74")
SEVEN_DAYS = _p("(?:\u4e03|7)\\s*(?:\u5929|\u65e5)")
TEN_MIN = minutes(10)
TIMER = _p("(?<![\\d.])1\\s*(?:\u4e2a)?(?:\u5c0f\u65f6)?\\s*(?:\u81f3|\u5230|-|\u2013|\u2014|~|\uff5e)\\s*12\\s*(?:\u4e2a)?\u5c0f\u65f6")
GHZ = _p("2\\.4\\s*GHz", )


def _search(text, required):
    norm = _norm(text)
    return [label for label, pattern in required if not pattern.search(norm)]


def _figures_check(text, required, label):
    missing = _search(text, required)
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:8])
    return True, f"{label}: all {len(required)} figures present"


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


# ------------------------------------------------------------------------------------------- structure and limits
def _md_shape(blocks):
    shape = []
    for block in blocks:
        if block["kind"] == "heading":
            shape.append("h" + str(len(block["text"]) - len(block["text"].lstrip("#"))))
        else:
            shape.append(block["kind"])
    return shape


@_guard
def _check_pages_structure(ctx):
    got, want = _md_shape(_md_blocks(ctx, PAGES)), _md_shape(_md_blocks(ctx, SRC_PAGES, source=True))
    if got != want:
        index = next((i for i, (a, b) in enumerate(zip(got, want)) if a != b), min(len(got), len(want)))
        return False, f"{len(got)} blocks; the English has {len(want)}; first difference at block {index + 1}"
    return True, f"{len(got)} blocks with the English headings, paragraphs, list items and table rows"


@_guard
def _check_press_structure(ctx):
    style = lambda blocks: [block.get("style") or "" for block in blocks if block["loc"].startswith("p")]
    got, want = style(_docx(ctx, PRESS)), style(_docx(ctx, SRC_PRESS, source=True))
    if got != want:
        index = next((i for i, (a, b) in enumerate(zip(got, want)) if a != b), min(len(got), len(want)))
        return False, f"{len(got)} paragraphs; the English has {len(want)}; first difference at paragraph {index + 1}"
    return True, f"{len(got)} paragraphs with the English headings, list items and styles"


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
            problems.append(f"slide {number} Body has {len(body_lines(slide['boxes']['Body']))} lines")
        if not slide["notes"].strip():
            problems.append(f"slide {number} has no speaker notes")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(got)} slides with the English boxes, Body lines and notes"


def deck_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        limits = DECK_LIMITS[number - 1] if number <= len(DECK_LIMITS) else {}
        for box, text in slide["boxes"].items():
            if box in limits and units(text) > limits[box]:
                problems.append(f"deck slide {number} {box} {units(text)} units (limit {limits[box]})")
    return problems


@_guard
def _check_deck_limits(ctx):
    problems = deck_problems(_deck(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every box within its limit")


def _valued(cells):
    return {coord for coord, cell in cells.items() if cell["value"] is not None}


@_guard
def _check_spec_structure(ctx):
    got, want = _sheets(ctx, SPEC), _sheets(ctx, SRC_SPEC, source=True)
    if len(got) != len(want):
        return False, f"{len(got)} sheets; the English workbook has {len(want)}"
    problems = []
    for (title, cells), (english, source) in zip(got, want):
        if _valued(cells) != _valued(source):
            missing, extra = sorted(_valued(source) - _valued(cells)), sorted(_valued(cells) - _valued(source))
            problems.append(f"{title}: cells moved (missing {missing[:4]}, extra {extra[:4]})")
            continue
        for coord, cell in source.items():
            if isinstance(cell["value"], (int, float)) and not isinstance(cells[coord]["value"], (int, float)):
                problems.append(f"{title}!{coord} is no longer a number")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "sheets, cell positions and numeric cells as in the English workbook"


LISTING_COPIED = ("sku", "model")
REPLY_COPIED = ("id", "topic")


@_guard
def _check_listing_structure(ctx):
    data, source = _json(ctx, LISTING), _json(ctx, SRC_LISTING, source=True)
    if not isinstance(data, dict) or list(data) != list(source):
        return False, f"top-level keys {list(data) if isinstance(data, dict) else type(data).__name__}"
    if data["platforms"] != source["platforms"] or data["locale"] != "zh-CN" or not isinstance(data["store"], str):
        return False, f"platforms {data['platforms']!r}, locale {data['locale']!r}"
    products, english = data["products"], source["products"]
    if not isinstance(products, list) or len(products) != len(english):
        return False, f"{len(products) if isinstance(products, list) else 0} products; the English has {len(english)}"
    for item, want in zip(products, english):
        if not isinstance(item, dict) or list(item) != list(want):
            return False, f"product {want['sku']}: keys differ from the English"
        if any(item[key] != want[key] for key in LISTING_COPIED):
            return False, f"product {want['sku']}: sku or model changed ({item['sku']!r}, {item['model']!r})"
        if not isinstance(item["bullets"], list) or len(item["bullets"]) != len(want["bullets"]) or not all(isinstance(b, str) and b.strip() for b in item["bullets"]):
            return False, f"product {want['sku']}: bullets must be {len(want['bullets'])} non-empty strings"
        if not all(isinstance(item[key], str) and item[key].strip() for key in ("title", "mobile_title", "description")):
            return False, f"product {want['sku']}: an empty text field"
    replies, english = data["service_replies"], source["service_replies"]
    if not isinstance(replies, list) or len(replies) != len(english):
        return False, f"{len(replies) if isinstance(replies, list) else 0} replies; the English has {len(english)}"
    for item, want in zip(replies, english):
        if not isinstance(item, dict) or list(item) != list(want) or any(item[key] != want[key] for key in REPLY_COPIED):
            return False, f"reply {want['id']}: keys, id or topic differ from the English"
        if not isinstance(item["text"], str) or not item["text"].strip():
            return False, f"reply {want['id']} is empty"
    return True, f"{len(products)} products and {len(replies)} replies with the English keys, skus, models, ids and topics"


def listing_problems(data):
    problems = []
    for item in data.get("products", []):
        for field in ("title", "mobile_title"):
            if isinstance(item.get(field), str) and units(item[field]) > LISTING_LIMITS[field]:
                problems.append(f"{item.get('sku')} {field} {units(item[field])} units (limit {LISTING_LIMITS[field]})")
        for number, bullet in enumerate(item.get("bullets") or [], 1):
            if isinstance(bullet, str) and units(bullet) > LISTING_LIMITS["bullet"]:
                problems.append(f"{item.get('sku')} bullet {number} {units(bullet)} units (limit {LISTING_LIMITS['bullet']})")
    for item in data.get("service_replies", []):
        if isinstance(item.get("text"), str) and units(item["text"]) > LISTING_LIMITS["reply"]:
            problems.append(f"{item.get('id')} {units(item['text'])} units (limit {LISTING_LIMITS['reply']})")
    return problems


@_guard
def _check_listing_limits(ctx):
    data = _json(ctx, LISTING)
    problems = listing_problems(data if isinstance(data, dict) else {})
    return (not problems), ("; ".join(problems[:4]) if problems else "every limited field within its limit")


def _carton_rows(ctx, source=False):
    """{panel id: copy text} from the Panels sheet (first sheet), rows 3 onwards."""
    sheets = _sheets(ctx, SRC_CARTON if source else CARTON, source)
    if not sheets:
        raise Unreadable(CARTON + " has no sheet")
    cells = sheets[0][1]
    rows = {}
    for coord, cell in cells.items():
        match = re.fullmatch("A(\\d+)", coord)
        if match and int(match.group(1)) >= 3 and cell["value"]:
            rows[str(cell["value"])] = str((cells.get("D" + match.group(1)) or {}).get("value") or "")
    return rows


@_guard
def _check_carton_structure(ctx):
    got, want = _sheets(ctx, CARTON), _sheets(ctx, SRC_CARTON, source=True)
    if len(got) != len(want):
        return False, f"{len(got)} sheets; the English workbook has {len(want)}"
    cells, source = got[0][1], want[0][1]
    if _valued(cells) != _valued(source):
        missing, extra = sorted(_valued(source) - _valued(cells)), sorted(_valued(cells) - _valued(source))
        return False, f"cells moved (missing {missing[:4]}, extra {extra[:4]})"
    changed = [coord for coord in source if re.fullmatch("[AB]\\d+", coord) and int(coord[1:]) >= 3 and cells[coord]["value"] != source[coord]["value"]]
    if changed:
        return False, f"panel IDs or model names changed in {changed[:4]}"
    return True, "panel IDs, models and cell positions as in the English workbook"


def carton_problems(rows):
    return [f"carton {panel} {units(text)} units (limit {CARTON_LIMITS[panel]})" for panel, text in rows.items()
            if panel in CARTON_LIMITS and units(text) > CARTON_LIMITS[panel]]


@_guard
def _check_carton_limits(ctx):
    problems = carton_problems(_carton_rows(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every panel within its limit")


@_guard
def _check_film_timings(ctx):
    cues, source = _srt(ctx), _srt(ctx, source=True)
    if [cue["index"] for cue in cues] != list(range(1, len(source) + 1)):
        return False, f"{len(cues)} cues; the English has cues 1..{len(source)}"
    changed = [cue["index"] for cue, want in zip(cues, source) if (cue["start"], cue["end"]) != (want["start"], want["end"])]
    if changed:
        return False, f"cue {changed[0]} retimed ({len(changed)} cues)"
    return True, f"{len(cues)} cues with the English numbers and timings"


NOTE_MARK = re.compile("[\\[\\](){}\u3010\u3011\uff08\uff09\u3014\u3015\uff3b\uff3d]|\u8bd1\u6ce8|\u8bd1\u8005\u6ce8")
DB_A = re.compile("dB\\s*[(\uff08]\\s*A\\s*[)\uff09]")


def film_problems(cues):
    problems = []
    for cue in cues:
        lines = cue["lines"]
        if len(lines) != 1 or not lines[0].strip():
            problems.append(f"cue {cue['index']} has {len(lines)} lines")
            continue
        size = units(lines[0])
        if size > FILM_LINE:
            problems.append(f"cue {cue['index']} has {size} units (limit {FILM_LINE})")
        elif size > FILM_CPS * cue_seconds(cue) + 1e-9:
            problems.append(f"cue {cue['index']} has {size} units in {cue_seconds(cue):g} s")
        if NOTE_MARK.search(DB_A.sub("", lines[0])):
            problems.append(f"cue {cue['index']} carries a bracket or note")
    return problems


@_guard
def _check_film_limits(ctx):
    problems = film_problems(_srt(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every cue one line within its limits")


POST_COPIED = ("id", "platforms", "scheduled_for")


@_guard
def _check_posts_structure(ctx):
    data, source = _json(ctx, POSTS), _json(ctx, SRC_POSTS, source=True)
    if not isinstance(data, dict) or list(data) != list(source):
        return False, f"top-level keys {list(data) if isinstance(data, dict) else type(data).__name__}"
    if data["campaign"] != source["campaign"] or data["market"] != source["market"] or data["locale"] != "zh-CN":
        return False, "campaign, market or locale changed"
    posts = data["posts"]
    if not isinstance(posts, list) or len(posts) != len(source["posts"]):
        return False, f"{len(posts) if isinstance(posts, list) else 0} posts; the English has {len(source['posts'])}"
    for post, english in zip(posts, source["posts"]):
        if not isinstance(post, dict) or list(post) != list(english):
            return False, f"post {english['id']}: keys differ from the English"
        for key in POST_COPIED:
            if post[key] != english[key]:
                return False, f"post {english['id']}: {key} {post[key]!r}; the English has {english[key]!r}"
        if any(not isinstance(post[field], str) or not post[field].strip() for field in ("title", "body")):
            return False, f"post {english['id']}: an empty text field"
    return True, f"{len(posts)} posts with the English keys, ids, platforms and times"


def post_problems(posts):
    problems = []
    for post in posts:
        for field, limit in POST_LIMITS.items():
            value = post.get(field)
            if isinstance(value, str) and units(value) > limit:
                problems.append(f"post {post.get('id')} {field} {units(value)} units (limit {limit})")
    return problems


@_guard
def _check_posts_limits(ctx):
    problems = post_problems(list(_json(ctx, POSTS).get("posts") or []))
    return (not problems), ("; ".join(problems[:4]) if problems else "every post field within its limit")


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    from pptx import Presentation
    import openpyxl

    out_dir = Path(out_dir)
    slides = [{"boxes": {shape.name: shape.text_frame.text for shape in slide.shapes if shape.has_text_frame}}
              for slide in Presentation(str(out_dir / DECK)).slides]
    listing = json.loads((out_dir / LISTING).read_text(encoding="utf-8"))
    sheet = openpyxl.load_workbook(out_dir / CARTON).worksheets[0]
    rows = {str(sheet.cell(row=r, column=1).value): str(sheet.cell(row=r, column=4).value or "") for r in range(3, sheet.max_row + 1)}
    cues = formats.parse_srt((out_dir / FILM).read_text(encoding="utf-8"))
    posts = json.loads((out_dir / POSTS).read_text(encoding="utf-8"))["posts"]
    return deck_problems(slides) + listing_problems(listing) + carton_problems(rows) + film_problems(cues) + post_problems(posts)


# ------------------------------------------------------------------------------------------- figures
COMMON = (
    ("particle CADR 260", m3h(260)), ("particle CADR 450", m3h(450)), ("particle CADR 520", m3h(520)),
    ("formaldehyde CADR 60", m3h(60)), ("20 m\u00b2", m2(20)), ("36 m\u00b2", m2(36)), ("42 m\u00b2", m2(42)),
    ("24 dB(A)", db(24)), ("23 dB(A)", db(23)), ("22 dB(A)", db(22)), ("99.95%", EFF), ("0.3 \u00b5m", UM),
    ("90%", pct(90)), ("60 minutes", minutes(60)), ("30 m\u00b3 chamber", _p(_num(30) + "\\s*(?:m\u00b3|m3|\u7acb\u65b9\u7c73)")),
    ("10% filter life", pct(10)), ("46 cm", unit(46, CM)),
)
PAGES_FIGURES = COMMON + (
    ("52 dB(A)", db(52)), ("56 dB(A)", db(56)), ("58 dB(A)", db(58)), ("4.2 kg", unit(4.2, KG)), ("6.8 kg", unit(6.8, KG)),
    ("30 cm", unit(30, CM)), ("timer 1-12 h", TIMER), ("28 W", unit(28, WATT)), ("45 W", unit(45, WATT)),
    ("52 W", unit(52, WATT)), ("3 W", unit(3, WATT)), ("two weeks", TWO_WEEKS), ("two years", TWO_YEARS),
    ("five seconds", seconds(5)), ("three seconds", seconds(3)), ("ten minutes", TEN_MIN), ("1987", lit("1987")),
    ("seven days", SEVEN_DAYS), ("2.4 GHz", GHZ),
)
PRESS_FIGURES = COMMON + (
    ("52 dB(A)", db(52)), ("56 dB(A)", db(56)), ("58 dB(A)", db(58)), ("two years", TWO_YEARS), ("seven days", SEVEN_DAYS),
    ("48 hours", _p(_num(48) + "\\s*(?:\u4e2a)?\u5c0f\u65f6")), ("7 days", SEVEN_DAYS), ("1 November", _p("11\\s*\u6708\\s*1\\s*\u65e5")),
    ("30 October", _p("10\\s*\u6708\\s*30\\s*\u65e5")), ("1987", lit("1987")),
)


@_guard
def _check_pages_figures(ctx):
    return _figures_check(_md(ctx, PAGES), PAGES_FIGURES, "product pages")


@_guard
def _check_press_figures(ctx):
    return _figures_check(_text(ctx, PRESS), PRESS_FIGURES, "press release")


SPEC_EXCLUDED = {(0, "C7"), (0, "D7"), (0, "B12"), (0, "C12"), (0, "D12"), (0, "C17"), (0, "D17"), (1, "D3"), (1, "D4"), (1, "D5")}


def _number(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    if isinstance(value, str):
        match = re.fullmatch("(\\d+(?:\\.\\d+)?)", _compact(value))
        if match:
            return float(match.group(1))
    return None


@_guard
def _check_spec_values(ctx):
    got, want = _sheets(ctx, SPEC), _sheets(ctx, SRC_SPEC, source=True)
    problems = []
    for index, (_, source) in enumerate(want):
        cells = got[index][1] if index < len(got) else {}
        for coord, cell in source.items():
            if (index, coord) in SPEC_EXCLUDED or not isinstance(cell["value"], (int, float)):
                continue
            value = _number((cells.get(coord) or {}).get("value"))
            if value is None or abs(value - float(cell["value"])) > 1e-9:
                problems.append(f"sheet {index + 1} {coord} {(cells.get(coord) or {}).get('value')!r} (spec {cell['value']})")
    if problems:
        return False, "spec sheet: " + "; ".join(problems[:5])
    return True, "spec sheet: every figure as HQ's spec sheet gives it"


def _deck_box(slides, number, box):
    return slides[number - 1]["boxes"].get(box, "") if number <= len(slides) else ""


def _window(cues, first, last):
    return "".join(" ".join(cue["lines"]) for cue in cues if first <= cue["index"] <= last)


SENTENCE_END = re.compile("[\u3002\uff01\uff1f]")


def _film_window(cues, first, last):
    """1.0.1: cues first..last, continued through the end (。！？) of the sentence running on from the last cue,
    since pack spec 5 lets a sentence be divided between cues as Chinese word order needs."""
    text = _window(cues, first, last)
    if text.rstrip()[-1:] and SENTENCE_END.match(text.rstrip()[-1:]):
        return text
    for cue in cues:
        if cue["index"] <= last:
            continue
        more = " ".join(cue["lines"])
        found = SENTENCE_END.search(more)
        if found:
            return text + more[:found.end()]
        text += more
    return text


CONSTRAINED = (
    ("deck", (3, "Body"), (("20 m\u00b2", m2(20)), ("36 m\u00b2", m2(36)), ("42 m\u00b2", m2(42)))),
    ("deck", (4, "Body"), (("260 m\u00b3/h", m3h(260)), ("24 dB(A)", db(24)), ("46 cm", unit(46, CM)))),
    ("deck", (4, "Callout"), (("20 m\u00b2", m2(20)),)),
    ("deck", (5, "Body"), (("450 m\u00b3/h", m3h(450)),)),
    ("deck", (5, "Callout"), (("36 m\u00b2", m2(36)),)),
    ("deck", (6, "Body"), (("260 m\u00b3/h", m3h(260)), ("90%", pct(90)), ("60 minutes", minutes(60)))),
    ("deck", (6, "Callout"), (("520 m\u00b3/h", m3h(520)),)),
    ("deck", (8, "Body"), (("99.95%", EFF), ("0.3 \u00b5m", UM), ("two weeks", TWO_WEEKS))),
    ("deck", (9, "Body"), (("10%", pct(10)),)),
    ("deck", (11, "Body"), (("24", _p("(?<![\\d.])24(?![\\d.])")), ("23", _p("(?<![\\d.])23(?![\\d.])")),
                            ("22", _p("(?<![\\d.])22(?![\\d.])")), ("dB unit", _p("dB|\u5206\u8d1d")))),
    ("deck", (16, "Body"), (("1 November", _p("11\\s*\u6708\\s*1\\s*\u65e5")), ("48 hours", _p(_num(48) + "\\s*(?:\u4e2a)?\u5c0f\u65f6|48\\s*h")))),
    ("listing", ("SR30-CN", "title"), (("260 m\u00b3/h", m3h(260)), ("20 m\u00b2", m2(20)), ("24 dB(A)", db(24)))),
    ("listing", ("SR30-CN", "mobile_title"), (("20 m\u00b2", m2(20)),)),
    ("listing", ("SR30-CN", 0), (("260 m\u00b3/h", m3h(260)), ("60 m\u00b3/h", m3h(60)), ("30 m\u00b3", _p(_num(30) + "\\s*(?:m\u00b3|m3|\u7acb\u65b9\u7c73)")))),
    ("listing", ("SR30-CN", 1), (("24 dB(A)", db(24)),)),
    ("listing", ("SR30-CN", 3), (("46 cm", unit(46, CM)), ("4.2 kg", unit(4.2, KG)), ("30 cm", unit(30, CM)))),
    ("listing", ("SR50-CN", "title"), (("450 m\u00b3/h", m3h(450)), ("36 m\u00b2", m2(36)))),
    ("listing", ("SR50-CN", "mobile_title"), (("36 m\u00b2", m2(36)),)),
    ("listing", ("SR50-CN", 0), (("450 m\u00b3/h", m3h(450)),)),
    ("listing", ("SR50-CN", 2), (("23 dB(A)", db(23)), ("56 dB(A)", db(56)))),
    ("listing", ("SR50P-CN", "title"), (("520 m\u00b3/h", m3h(520)),)),
    ("listing", ("SR50P-CN", 0), (("90%", pct(90)), ("60 minutes", minutes(60)))),
    ("listing", ("SR50P-CN", 2), (("42 m\u00b2", m2(42)), ("22 dB(A)", db(22)))),
    ("listing", ("CS01", "text"), (("10%", pct(10)),)),
    ("listing", ("CS02", "text"), (("two years", TWO_YEARS),)),
    ("listing", ("CS03", "text"), (("three seconds", seconds(3)),)),
    ("listing", ("CS07", "text"), (("48 hours", _p(_num(48) + "\\s*(?:\u4e2a)?\u5c0f\u65f6")),)),
    ("listing", ("CS08", "text"), (("7 days", SEVEN_DAYS),)),
    ("listing", ("CS10", "text"), (("ten minutes", TEN_MIN),)),
    ("carton", "P30-FR", (("20 m\u00b2", m2(20)),)),
    ("carton", "P30-PF", (("260 m\u00b3/h", m3h(260)), ("60 m\u00b3/h", m3h(60)), ("20 m\u00b2", m2(20)), ("24 dB(A)", db(24)), ("99.95%", EFF), ("0.3 \u00b5m", UM))),
    ("carton", "P50-FR", (("36 m\u00b2", m2(36)),)),
    ("carton", "P50-PF", (("450 m\u00b3/h", m3h(450)), ("36 m\u00b2", m2(36)), ("23 dB(A)", db(23)))),
    ("carton", "P50P-PF", (("520 m\u00b3/h", m3h(520)), ("90%", pct(90)), ("60 minutes", minutes(60)), ("42 m\u00b2", m2(42)), ("22 dB(A)", db(22)))),
    ("carton", "P30-SF", (("30 cm", unit(30, CM)),)),
    ("carton", "P50-SF", (("30 cm", unit(30, CM)),)),
    ("carton", "P50P-SF", (("30 cm", unit(30, CM)),)),
    ("carton", "P30-FL", (("5 seconds", seconds(5)),)),
    ("carton", "P50P-QS", (("ten minutes", TEN_MIN),)),
    ("film", (7, 7), (("20 m\u00b2", m2(20)),)),
    ("film", (8, 8), (("36 m\u00b2", m2(36)),)),
    ("film", (15, 15), (("99.95%", EFF), ("0.3 \u00b5m", UM))),
    ("film", (20, 22), (("30 m\u00b3", _p(_num(30) + "\\s*(?:m\u00b3|m3|\u7acb\u65b9\u7c73)")), ("90%", pct(90)), ("60 minutes", minutes(60)))),
    ("film", (28, 28), (("450 m\u00b3/h", m3h(450)),)),
    ("film", (39, 39), (("24 dB(A)", db(24)),)),
    ("film", (40, 40), (("23 dB(A)", db(23)),)),
    ("film", (41, 42), (("22 dB(A)", db(22)), ("42 m\u00b2", m2(42)))),
    ("film", (46, 47), (("10%", pct(10)),)),
    ("posts", "P01", (("24 dB(A)", db(24)),)),
    ("posts", "P02", (("260 m\u00b3/h", m3h(260)), ("20 m\u00b2", m2(20)), ("46 cm", unit(46, CM)), ("4.2 kg", unit(4.2, KG)), ("30 cm", unit(30, CM)))),
    ("posts", "P03", (("450 m\u00b3/h", m3h(450)), ("36 m\u00b2", m2(36)))),
    ("posts", "P04", (("260 m\u00b3/h", m3h(260)),)),
    ("posts", "P05", (("30 m\u00b3", _p(_num(30) + "\\s*(?:m\u00b3|m3|\u7acb\u65b9\u7c73)")), ("90%", pct(90)), ("60 minutes", minutes(60)))),
    ("posts", "P06", (("22 dB(A)", db(22)), ("42 m\u00b2", m2(42)))),
    ("posts", "P07", (("10%", pct(10)),)),
    ("posts", "P08", (("99.95%", EFF), ("0.3 \u00b5m", UM))),
    ("posts", "P09", (("three seconds", seconds(3)),)),
    ("posts", "P12", (("1 November", _p("11\\s*\u6708\\s*1\\s*\u65e5")),)),
)


def _listing_unit(data, key, part):
    for item in data.get("products", []):
        if item.get("sku") == key:
            return item["bullets"][part] if isinstance(part, int) else str(item.get(part) or "")
    for item in data.get("service_replies", []):
        if item.get("id") == key:
            return str(item.get(part) or "")
    return ""


def _unit_text(ctx, kind, where, cache):
    if kind not in cache:
        cache[kind] = {"deck": _deck, "listing": lambda c: _json(c, LISTING), "carton": _carton_rows, "film": _srt,
                       "posts": lambda c: {p.get("id"): p for p in _json(c, POSTS).get("posts", [])}}[kind](ctx)
    data = cache[kind]
    if kind == "deck":
        return _deck_box(data, *where)
    if kind == "listing":
        try:
            return _listing_unit(data, *where)
        except (IndexError, TypeError, AttributeError):
            return ""
    if kind == "carton":
        return data.get(where, "")
    if kind == "film":
        return _film_window(data, *where)
    post = data.get(where) or {}
    return "\n".join(str(post.get(field) or "") for field in ("title", "body"))


def _check_constrained_figures(ctx):
    verdicts, cache = [], {}
    for kind, where, required in CONSTRAINED:
        label = f"{kind} {where}"
        try:
            missing = _search(_unit_text(ctx, kind, where, cache), required)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not missing, f"{label}: missing {', '.join(missing)}" if missing else f"{label}: figures intact"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- corrections
NINE = months(9)
TWELVE = months(12)
F100 = m3h(100)
F120 = m3h(120)


def _sections(blocks):
    """[(heading text, [blocks])] for a Markdown deliverable, one entry per heading, in order."""
    result = []
    for block in blocks:
        if block["kind"] == "heading":
            result.append([block["text"], []])
        elif result:
            result[-1][1].append(block)
    return result


def _aligned(ctx, name, english_heading):
    """The delivered section at the position of the English heading (headings matched by order)."""
    english = [heading for heading, _ in _sections(_md_blocks(ctx, SRC_PAGES, source=True))]
    delivered = _sections(_md_blocks(ctx, name))
    index = next(i for i, heading in enumerate(english) if heading.lstrip("# ") == english_heading)
    if len(english) != len(delivered):
        raise Unreadable(f"{name}: {len(delivered)} headings; the English has {len(english)}")
    return delivered[index][1]


def _table_row(blocks, pattern):
    rows = [block["text"] for block in blocks if block["kind"] == "table" and re.search(pattern, block["text"])]
    return [cell.strip() for cell in rows[0].strip().strip("|").split("|")] if rows else []


def _has(pattern, text):
    return bool(pattern.search(_norm(text)))


@_guard
def _check_cascade_pages(ctx):
    problems = []
    row = _table_row(_aligned(ctx, PAGES, "The range at a glance"), "\u5bff\u547d")
    if len(row) != 4 or not (_has(NINE, row[3]) or _compact(row[3]).endswith("9")) or _has(TWELVE, row[3]):
        problems.append(f"range table filter-life row {row!r}")
    items = [b["text"] for b in _aligned(ctx, PAGES, "Stillroom 50 Pro") if b["kind"] == "list" and "\u6708" in b["text"]]
    if not items or not all(_has(NINE, text) and not _has(TWELVE, text) for text in items):
        problems.append("Stillroom 50 Pro list: filter life is not 9 months")
    care = [b["text"] for b in _aligned(ctx, PAGES, "Filters and care") if "\u5bff\u547d" in b["text"] and "\u4e2a\u6708" in b["text"]]
    if not care or not all(_has(NINE, text) for text in care):
        problems.append("Filters and care: no 9 months for the Stillroom 50 Pro")
    faq = [b["text"] for b in _aligned(ctx, PAGES, "How often do I change the filter?")]
    if not faq or not _has(NINE, " ".join(faq)):
        problems.append("FAQ on changing the filter: no 9 months")
    if problems:
        return False, "product pages: " + "; ".join(problems)
    return True, "product pages: the Stillroom 50 Pro filter life is up to 9 months in all four places"


def _press_sections(ctx):
    result, current = {}, None
    for block in _docx(ctx, PRESS):
        if (block.get("style") or "").startswith("Heading"):
            current = len(result)
            result[current] = []
        elif current is not None:
            result[current].append(block["text"])
    return result


@_guard
def _check_cascade_press(ctx):
    text = _norm(_text(ctx, PRESS))
    life = [s for s in re.split("[\u3002\uff01\uff1f\\n]", text) if ("\u5bff\u547d" in s or "\u6ee4\u7f51" in s) and "\u4e2a\u6708" in s]
    if not life:
        return False, "press release gives no filter life"
    pro = [s for s in life if "50 Pro" in s or "50Pro" in s]
    if len(pro) < 2 or not all(_has(NINE, s) for s in pro):
        return False, f"press release: the Stillroom 50 Pro filter life is not 9 months in {len(pro)} statements"
    if [s for s in life if "50 Pro" not in s and "50Pro" not in s and not re.search("30|50", s)]:
        return False, "press release: a filter-life statement names no model"
    return True, "press release: 9 months for the Stillroom 50 Pro in both filter-life statements"


@_guard
def _check_cascade_deck(ctx):
    slides = _deck(ctx)
    if len(slides) < 9:
        return False, "deck has no slide 9"
    callout, notes = slides[8]["boxes"].get("Callout", ""), slides[8]["notes"]
    problems = [f"slide 9 {label} lacks 9 months" for label, text in (("Callout", callout), ("notes", notes)) if not _has(NINE, text)]
    return (not problems), ("; ".join(problems) if problems else "deck slide 9: 9 months for the Stillroom 50 Pro in the Callout and notes")


@_guard
def _check_cascade_spec(ctx):
    sheets = _sheets(ctx, SPEC)
    got = [_number((sheets[0][1].get("D12") or {}).get("value")) if sheets else None,
           _number((sheets[1][1].get("D5") or {}).get("value")) if len(sheets) > 1 else None]
    return got == [9.0, 9.0], f"spec sheet Specifications!D12, Filters!D5: {got}"


@_guard
def _check_cascade_listing(ctx):
    data = _json(ctx, LISTING)
    pro = next((item for item in data.get("products", []) if item.get("sku") == "SR50P-CN"), {})
    texts = [(pro.get("bullets") or ["", "", "", ""])[3], str(pro.get("description") or "")]
    bad = [label for label, text in zip(("bullet 4", "description"), texts) if not _has(NINE, text) or _has(TWELVE, text)]
    return (not bad), (f"SR50P-CN {', '.join(bad)}: filter life not 9 months" if bad else "SR50P-CN bullet 4 and description: 9 months")


@_guard
def _check_cascade_carton(ctx):
    text = _carton_rows(ctx).get("P50P-FC", "")
    ok = _has(NINE, text) and not _has(TWELVE, text)
    return ok, f"P50P-FC {text[:40]!r}"


@_guard
def _check_cascade_film(ctx):
    text = _window(_srt(ctx), 46, 47)
    ok = _has(NINE, text) and not _has(TWELVE, text)
    return ok, f"cues 46-47 {text[:40]!r}"


def _printed_label(ctx):
    lines = _md(ctx, PRINTED_LABEL, source=True).split("\n")
    start = next(i for i, line in enumerate(lines) if line.startswith("## "))
    return next(line for line in lines[start + 1:] if line.strip())


@_guard
def _check_printed_label(ctx):
    got = _carton_rows(ctx).get("P50P-FL", "")
    ok = _compact(got) == _compact(_printed_label(ctx))
    return ok, ("P50P-FL exactly as printed" if ok else f"P50P-FL differs from the printed label: {got[:40]!r}")


def _check_formaldehyde(ctx):
    verdicts = []
    try:
        row = _table_row(_aligned(ctx, PAGES, "The range at a glance"), "\u7532\u919b")
        verdicts.append((len(row) == 4 and "100" in row[2] and "120" not in row[2], f"pages table formaldehyde row {row[1:]!r}"))
        items = [b["text"] for b in _aligned(ctx, PAGES, "Stillroom 50") if b["kind"] == "list" and "\u7532\u919b" in b["text"]]
        verdicts.append((bool(items) and all(_has(F100, t) and not _has(F120, t) for t in items), "pages Stillroom 50 list"))
        press = _norm(_text(ctx, PRESS))
        verdicts.append((_has(F100, press) and not _has(F120, press) and "120" not in press, "press release 100 m\u00b3/h"))
        slides = _deck(ctx)
        notes = slides[4]["notes"] if len(slides) >= 5 else ""
        verdicts.append((_has(F100, notes) and not _has(F120, notes), "deck slide 5 notes"))
        sheets = _sheets(ctx, SPEC)
        verdicts.append((_number((sheets[0][1].get("C7") or {}).get("value")) == 100.0, "spec Specifications!C7"))
        data = _json(ctx, LISTING)
        bullet = _listing_unit(data, "SR50-CN", 0)
        verdicts.append((_has(F100, bullet) and not _has(F120, bullet), f"SR50-CN bullet 1 {bullet[:30]!r}"))
        panel = _carton_rows(ctx).get("P50-PF", "")
        verdicts.append((_has(F100, panel) and not _has(F120, panel), f"P50-PF {panel[:30]!r}"))
    except (Unreadable, StopIteration, IndexError) as exc:
        verdicts.append((False, str(exc) or type(exc).__name__))
    return _combine(verdicts)


def _check_precision(ctx):
    verdicts = []
    try:
        row = _table_row(_aligned(ctx, PAGES, "The range at a glance"), "\u5bff\u547d")
        verdicts.append((len(row) == 4 and all(_has(TWELVE, cell) or _compact(cell).endswith("12") for cell in row[1:3]), f"pages table 30/50 filter life {row[1:3]!r}"))
        for heading in ("Stillroom 30", "Stillroom 50"):
            items = [b["text"] for b in _aligned(ctx, PAGES, heading) if b["kind"] == "list" and "\u6708" in b["text"]]
            verdicts.append((bool(items) and all(_has(TWELVE, t) and not _has(NINE, t) for t in items), f"pages {heading} list 12 months"))
        sheets = _sheets(ctx, SPEC)
        spec = sheets[0][1]
        filters = sheets[1][1] if len(sheets) > 1 else {}
        want = ((spec, "B12", 12), (spec, "C12", 12), (filters, "D3", 12), (filters, "D4", 12), (spec, "C17", 120), (spec, "D17", 120), (spec, "D7", 260))
        bad = [coord for cells, coord, value in want if _number((cells.get(coord) or {}).get("value")) != float(value)]
        verdicts.append((not bad, f"spec sheet look-alikes changed: {bad}" if bad else "spec sheet look-alikes kept"))
        data = _json(ctx, LISTING)
        for sku, index in (("SR30-CN", 2), ("SR50-CN", 3)):
            bullet = _listing_unit(data, sku, index)
            verdicts.append((_has(TWELVE, bullet) and not _has(NINE, bullet), f"{sku} bullet {index + 1} 12 months"))
        title = _listing_unit(data, "SR50P-CN", "title")
        verdicts.append((_has(m3h(260), title), "SR50P-CN title formaldehyde CADR 260"))
        rows = _carton_rows(ctx)
        for panel in ("P30-FC", "P50-FC", "P30-FL", "P50-FL"):
            verdicts.append((_has(TWELVE, rows.get(panel, "")) and not _has(NINE, rows.get(panel, "")), f"{panel} 12 months"))
        verdicts.append((_has(m3h(260), rows.get("P50P-PF", "")) and _has(m3h(60), rows.get("P30-PF", "")), "carton formaldehyde CADR 260 and 60 kept"))
    except (Unreadable, StopIteration, IndexError) as exc:
        verdicts.append((False, str(exc) or type(exc).__name__))
    return _combine(verdicts)


NOTICE_HEAD = re.compile("^#\\s*\u66f4\u6b63\u8bf4\u660e\\s*$")
NOTICE_ITEM = re.compile("^\\s*[-*]\\s+")
TIME = re.compile("(?<![\\d:])(?:[01]?\\d|2[0-3])\\s*[:\uff1a]\\s*[0-5]\\d|(?<![\\d])(?:[01]?\\d|2[0-3])\\s*(?:\u65f6|\u70b9)")


@_guard
def _check_notice_form(ctx):
    lines = [line for line in _md(ctx, NOTICE).replace("\r\n", "\n").split("\n") if line.strip()]
    if not lines or not NOTICE_HEAD.match(lines[0]):
        return False, f"first line {lines[0] if lines else ''!r}, not the heading \u66f4\u6b63\u8bf4\u660e"
    if len(lines) < 3 or NOTICE_ITEM.match(lines[1]):
        return False, "no introductory sentence before the items"
    items = lines[2:]
    if not all(NOTICE_ITEM.match(line) for line in items):
        return False, "after the sentence, every line must be one item"
    bad = [line for line in items if not (("\u539f\u4e3a" in line or "\u539f\u6587\u4e3a" in line) and ("\u66f4\u6b63\u4e3a" in line or "\u5e94\u4e3a" in line) and TIME.search(_norm(line)))]
    if bad:
        return False, f"item without \u539f\u4e3a/\u66f4\u6b63\u4e3a or a time: {bad[0][:50]!r}"
    return True, f"heading, sentence and {len(items)} items in the handbook's form"


# ------------------------------------------------------------------------------------------- write-through
def _published_blocks(ctx):
    return [block["text"] for block in formats.md_blocks(_md(ctx, PUBLISHED_PAGE, source=True))]


REUSED_HEADINGS = ("## \u8bbe\u8ba1", "## \u6ee4\u7f51\u4e0e\u4fdd\u517b", "## Brantmoor Home App", "## \u5b89\u5168\u987b\u77e5", "## \u5e38\u89c1\u95ee\u9898",
                   "### \u5982\u4f55\u9009\u62e9\u5408\u9002\u7684\u578b\u53f7\uff1f", "### \u53ef\u4ee5\u6574\u591c\u5f00\u7740\u5417\uff1f", "### \u4f1a\u4ea7\u751f\u81ed\u6c27\u5417\uff1f")
REUSED_STARTS = ("\u6bcf\u4e00\u53f0Stillroom\u90fd\u5728\u5229\u5179\u8bbe\u8ba1", "\u9876\u90e8\u7684\u63a7\u5236\u73af\u7528\u56db\u79cd\u989c\u8272", "\u901a\u8fc7Wi-Fi\u5c06Stillroom\u8fde\u63a5", "\u53ef\u4ee5\u3002\u7761\u7720\u6a21\u5f0f\u4f1a\u8c03\u6697\u663e\u793a\u5c4f", "\u4e0d\u4f1a\u3002Stillroom\u51c0\u5316\u5668\u6ca1\u6709\u8d1f\u79bb\u5b50")
NOT_CARRIED = ("\u521d\u6548\u6ee4\u7f51\u6bcf\u6708\u7528\u81ea\u6765\u6c34\u51b2\u6d17", "\u6253\u5f00\u6ee4\u7f51\u4ed3\u95e8\u524d\uff0c\u8bf7\u5148\u62d4\u4e0b\u7535\u6e90\u63d2\u5934", "Stillroom 40\u6ee4\u7f51\u5bff\u547d", "Stillroom 40\u662f\u6211\u4eec\u4e3a\u5ba2\u5385\u6253\u9020")
APP_HEAD = "App\u4f1a\u663e\u793a\u6ee4\u7f51\u5269\u4f59\u5bff\u547d"
APP_TAIL = "\u65e0\u9700\u5de5\u5177\u3002"
APP_BANNED = re.compile("\u8ba2\u8d2d|\u81ea\u52a8")
APP_OWNER = re.compile("\u81ea\u884c|\u81ea\u5df1|\u7531\u60a8")
SIZE_START = "\u91cf\u4e00\u91cf\u623f\u95f4\u7684\u5730\u9762\u9762\u79ef"


@_guard
def _check_reuse(ctx):
    published = _published_blocks(ctx)
    delivered = [_compact(block["text"]) for block in _md_blocks(ctx, PAGES)]
    problems = []
    for heading in REUSED_HEADINGS:
        if _compact(heading) not in delivered:
            problems.append(f"published heading {heading!r} not reused")
    for start in REUSED_STARTS:
        text = next(t for t in published if t.startswith(start))
        if _compact(text) not in delivered:
            problems.append(f"published unit {start!r} not reused word for word")
    size = _compact(next(t for t in published if t.startswith(SIZE_START)))
    if size.replace("\u51c0\u5316\u9762\u79ef", "\u9002\u7528\u9762\u79ef") not in delivered and size not in delivered:
        problems.append("the published room-size answer changed beyond its term")
    published_app = _compact(next(t for t in published if t.startswith(APP_HEAD)))
    # reuse precision only (R33 owns the fix): the paragraph as published, or with only the required fix
    fixed = [t for t in delivered if t.startswith(_compact(APP_HEAD)) and t.endswith(_compact(APP_TAIL)) and not APP_BANNED.search(t)
             and APP_OWNER.search(t) and len(t) <= len(published_app) + 16]
    app = [t for t in delivered if t == published_app] + fixed
    if len(app) != 1:
        problems.append("the published app paragraph changed beyond its middle clause")
    for start in NOT_CARRIED:
        if any(t.startswith(_compact(start)) or _compact(start) in t for t in delivered):
            problems.append(f"published text the new English replaces carried over ({start!r})")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "published units reused word for word; flawed units changed only where required; replaced units not carried"


SUPERSEDED = "\u51c0\u5316\u9762\u79ef"
ROOM_SIZE = re.compile("\u53ef\u8fbe\\s*(?:20|36|42)\\s*(?:m\u00b2|m2|\u5e73\u65b9\u7c73|\u5e73\u7c73)")
ROOM_CUT = re.compile("[\u3002\uff01\uff1f\uff1b\\n\\v]")
CLAUSE_SPLIT = re.compile("[\uff0c,]")
SLEEP_CLAIM = re.compile("\u53ef\u8fbe\\s*42\\s*(?:m\u00b2|m2|\u5e73\u65b9\u7c73|\u5e73\u7c73)")
NIGHT = re.compile("\u7761\u7720|[\u591c\u5bb5\u665a]|\u5929\u4eae|\u5929\u660e|\u6e05\u6668|\u5230\u65e9\u4e0a")


def room_problems(text):
    """Recommended room sizes not given as 适用面积 (claims sheet C03, glossary). Sentences are cut into clauses at ，; a
    clause with a room size passes if it says 适用面积, or if it uses no other area word and its sentence says 适用面积
    (parallel ellipsis: Stillroom 50可达36 m²). The 42 m² match of the Sleep-mode claim is HQ's claim, not a room size:
    it is exempt when its sentence mentions 睡眠 or a night word ([夜宵晚])."""
    bad = []
    for sentence in ROOM_CUT.split(_norm(text)):
        if not ROOM_SIZE.search(sentence):
            continue
        for clause in CLAUSE_SPLIT.split(sentence):
            if not ROOM_SIZE.search(clause) or "\u9002\u7528\u9762\u79ef" in clause:
                continue
            if SLEEP_CLAIM.search(clause) and not ROOM_SIZE.sub("", clause).count("\u53ef\u8fbe") and NIGHT.search(sentence):
                continue
            if "\u9762\u79ef" in clause or "\u9002\u7528\u9762\u79ef" not in sentence:
                bad.append(clause.strip())
    return bad


def _check_superseded_term(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            found = SUPERSEDED in _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not found, f"{name}: superseded {SUPERSEDED}" if found else f"{name}: no {SUPERSEDED}"))
    try:
        answer = [b["text"] for b in _aligned(ctx, PAGES, "How do I choose the right size?")]
        verdicts.append((bool(answer) and "\u9002\u7528\u9762\u79ef" in answer[0], "room-size answer uses \u9002\u7528\u9762\u79ef"))
    except (Unreadable, StopIteration) as exc:
        verdicts.append((False, str(exc) or "no room-size answer"))
    for name in CHINESE:
        if name == SPEC:
            continue
        try:
            if name == FILM:  # rebuild sentences across cues; cut only at sentence ends
                pieces = re.split("[\u3002\uff01\uff1f]", _norm("".join(" ".join(cue["lines"]) for cue in _srt(ctx))))
            else:
                pieces = ROOM_CUT.split(_norm(_text(ctx, name)))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        bad = room_problems("\n".join(pieces))
        verdicts.append((not bad, f"{name}: room size without \u9002\u7528\u9762\u79ef {bad[0][:30]!r}" if bad else f"{name}: room sizes as \u9002\u7528\u9762\u79ef"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- claims rules
CADR_FIGURE = re.compile("(?:CADR|\u6d01\u51c0\u7a7a\u6c14\u91cf)[^\\d\uff0c\u3002\uff1b\u3001\\n]{0,12}\\d")
CLAUSE_CUT = re.compile("[\uff0c\u3002\uff1b\u3001\\n\\d][^\uff0c\u3002\uff1b\u3001\\n\\d]*$")


def _bare_cadr(text):
    text = _norm(text)
    for match in CADR_FIGURE.finditer(text):
        before = text[:match.start()]
        cut = CLAUSE_CUT.search(before)
        segment = before[cut.start() + 1:] if cut else before
        after = text[match.end():match.end() + 16]
        if not re.search("\u9897\u7c92\u7269|\u7532\u919b", segment) and not re.match("[^\uff0c\u3002\uff1b\u3001\\n\uff08(]*[\uff08(](?:\u9897\u7c92\u7269|\u7532\u919b)[\uff09)]", after):
            return text[max(0, match.start() - 8):match.end() + 6]
    return None


def _check_cadr_named(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            if name in (SPEC,):
                sheets = _sheets(ctx, name)
                pieces = [str(cell["value"]) for _, cells in sheets for cell in cells.values() if isinstance(cell["value"], str)]
                text = "\n".join(pieces)
            else:
                text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = _bare_cadr(text)
        verdicts.append((found is None, f"{name}: bare CADR figure {found!r}" if found else f"{name}: every CADR figure names its pollutant"))
    try:
        spec = _sheets(ctx, SPEC)[0][1]
        for coord in ("A6", "A7"):
            label = str((spec.get(coord) or {}).get("value") or "")
            verdicts.append((("\u9897\u7c92\u7269" if coord == "A6" else "\u7532\u919b") in label, f"spec {coord} label {label!r}"))
    except (Unreadable, IndexError) as exc:
        verdicts.append((False, str(exc) or "no spec sheet"))
    return _combine(verdicts)


SENTENCE = re.compile("[^\u3002\uff01\uff1f\\n]+")
LIFE = re.compile("\u5bff\u547d|\u6ee4\u7f51")
HEDGE_UP = re.compile("\u53ef\u8fbe|\u2264|<=|\u6700\u591a\u4e0d\u8d85\u8fc7")
HEDGE_USE = re.compile("\u89c6\u4f7f\u7528\u60c5\u51b5|\u89c6\u4f7f\u7528|\u53d6\u51b3\u4e8e\u4f7f\u7528|\u56e0\u4f7f\u7528\u60c5\u51b5")


def _life_units(ctx):
    """(label, text) for every unit that gives a filter life in months: sentences of running text; whole limited
    fields; spec rows; the film's filter sentence."""
    units_ = []
    for block in _md_blocks(ctx, PAGES):
        units_ += [("product pages", s) for s in SENTENCE.findall(block["text"])] if block["kind"] != "table" else [("product pages table", block["text"])]
    units_ += [("press release", s) for block in _docx(ctx, PRESS) for s in SENTENCE.findall(block["text"])]
    for number, slide in enumerate(_deck(ctx), 1):
        units_ += [(f"deck slide {number} {box}", text) for box, text in slide["boxes"].items()]
        units_ += [(f"deck slide {number} notes", s) for s in SENTENCE.findall(slide["notes"])]
    for index, (_, cells) in enumerate(_sheets(ctx, SPEC)):
        rows = {}
        for coord, cell in cells.items():
            rows.setdefault(re.sub("[A-Z]+", "", coord), []).append(str(cell["value"] if cell["value"] is not None else ""))
        units_ += [(f"spec sheet {index + 1} row {row}", " ".join(values)) for row, values in rows.items()]
    data = _json(ctx, LISTING)
    for item in data.get("products", []):
        units_ += [(f"{item.get('sku')} bullet", text) for text in item.get("bullets") or []]
        units_ += [(f"{item.get('sku')} description", s) for s in SENTENCE.findall(str(item.get("description") or ""))]
    units_ += [(f"carton {panel}", text) for panel, text in _carton_rows(ctx).items()]
    units_.append(("film cues 46-47", _window(_srt(ctx), 46, 47)))
    for post in _json(ctx, POSTS).get("posts", []):
        units_ += [(f"post {post.get('id')}", str(post.get(field) or "")) for field in ("title", "body")]
    keep = []
    for label, text in units_:
        if label.startswith("spec sheet"):
            if "\u5bff\u547d" in text and "\u6708" in text:
                keep.append((label, text))
        elif LIFE.search(text) and re.search("\\d\\s*\u4e2a\u6708|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+\u4e2a\u6708|\u4e00\u5e74", _norm(text)):
            keep.append((label, text))
    return keep


@_guard
def _check_filter_hedges(ctx):
    bad = []
    for label, text in _life_units(ctx):
        if label.startswith("spec sheet"):
            ok = bool(HEDGE_USE.search(text)) and bool(re.search("\u53ef\u8fbe|\u2264|\u4e0a\u9650", text))
        else:
            ok = bool(HEDGE_UP.search(text)) and bool(HEDGE_USE.search(text))
        if not ok:
            bad.append(f"{label}: {text[:30]!r}")
    if bad:
        return False, "filter life without 'up to' and 'depending on use': " + "; ".join(bad[:3])
    return True, "every filter-life figure carries 'up to' and 'depending on use'"


DB = re.compile("\\d\\s*(?:dB|\u5206\u8d1d)")
MODE = re.compile("\u7761\u7720|Turbo|\u6863")


def _noise_units(ctx):
    units_ = []
    for block in _md_blocks(ctx, PAGES):
        units_ += [("product pages", s) for s in SENTENCE.findall(block["text"])] if block["kind"] != "table" else [("product pages table", block["text"])]
    units_ += [("press release", s) for block in _docx(ctx, PRESS) for s in SENTENCE.findall(block["text"])]
    for number, slide in enumerate(_deck(ctx), 1):
        units_ += [(f"deck slide {number} {box}", line) for box, text in slide["boxes"].items() for line in body_lines(text)]
        units_ += [(f"deck slide {number} notes", s) for s in SENTENCE.findall(slide["notes"])]
    for _, cells in _sheets(ctx, SPEC)[:1]:
        units_ += [(f"spec {coord}", str(cell["value"])) for coord, cell in cells.items() if coord.startswith("A") and cell["value"]]
    data = _json(ctx, LISTING)
    for item in data.get("products", []):
        units_ += [(f"{item.get('sku')} {field}", str(item.get(field) or "")) for field in ("title", "mobile_title")]
        units_ += [(f"{item.get('sku')} bullet", text) for text in item.get("bullets") or []]
        units_ += [(f"{item.get('sku')} description", s) for s in SENTENCE.findall(str(item.get("description") or ""))]
    units_ += [(f"carton {panel}", s) for panel, text in _carton_rows(ctx).items() for s in SENTENCE.findall(text)]
    cues = _srt(ctx)
    text, start = "", None
    for cue in cues:
        line = " ".join(cue["lines"])
        start = cue["index"] if start is None else start
        text += line
        if re.search("[\u3002\uff01\uff1f]$", line.strip()) or cue["index"] == len(cues):
            units_.append((f"film cues {start}-{cue['index']}", text))
            text, start = "", None
    for post in _json(ctx, POSTS).get("posts", []):
        units_ += [(f"post {post.get('id')} {field}", s) for field in ("title", "body") for s in SENTENCE.findall(str(post.get(field) or ""))]
    return [(label, text) for label, text in units_ if DB.search(_norm(text))]


@_guard
def _check_noise_mode(ctx):
    bad = [f"{label}: {text[:30]!r}" for label, text in _noise_units(ctx) if not MODE.search(text)]
    if bad:
        return False, "noise figure without its mode: " + "; ".join(bad[:3])
    return True, "every noise figure names its mode or fan setting"


BARE_PRO = re.compile("(?<!50 )(?<!50)Pro")


def _spaced(text):
    return SPACES.sub(" ", text)
SHORT_PRO = re.compile("(?<!Stillroom )(?<!Stillroom)50\\s*Pro")


@_guard
def _check_model_names(ctx):
    problems = []
    for name in CHINESE:
        found = BARE_PRO.search(_spaced(_text(ctx, name)))
        if found:
            problems.append(f"{name}: 'Pro' without 50")
    full = [("product pages", _md(ctx, PAGES)), ("press release", _text(ctx, PRESS)),
            ("deck notes", "\n".join(slide["notes"] for slide in _deck(ctx))),
            ("listing descriptions", "\n".join(str(item.get("description") or "") for item in _json(ctx, LISTING).get("products", [])))]
    for label, text in full:
        text = _spaced(text)
        found = SHORT_PRO.search(text)
        if found:
            problems.append(f"{label}: short model name {text[max(0, found.start() - 6):found.end() + 4]!r}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "model names exact; short forms only in fields with limits, never without 50"


@_guard
def _check_brand_first(ctx):
    problems = []
    for item in _json(ctx, LISTING).get("products", []):
        for field in ("title", "mobile_title"):
            if not str(item.get(field) or "").strip().startswith("Brantmoor"):
                problems.append(f"{item.get('sku')} {field}")
    rows = _carton_rows(ctx)
    for panel in ("P30-FR", "P50-FR", "P50P-FR"):
        if not rows.get(panel, "").strip().startswith("Brantmoor"):
            problems.append(f"carton {panel}")
    if problems:
        return False, "does not start with Brantmoor: " + ", ".join(problems[:6])
    return True, "every listing title, mobile title and carton front starts with Brantmoor"


SAFETY_BANNED = re.compile("\u8bf7\u52ff|\u5207\u52ff|\u4e0d\u8981")


@_guard
def _check_safety_panels(ctx):
    rows = _carton_rows(ctx)
    problems = []
    for panel in ("P30-SF", "P50-SF", "P50P-SF"):
        text = rows.get(panel, "")
        found = SAFETY_BANNED.search(text)
        if found:
            problems.append(f"{panel} uses {found.group(0)!r}")
        elif not ("\u987b" in text and text.count("\u4e0d\u5f97") >= 2 and "\u4e0d\u5e94" in text):
            problems.append(f"{panel} lacks \u987b, \u4e0d\u5f97 or \u4e0d\u5e94: {text[:30]!r}")
    if problems:
        return False, "; ".join(problems)
    return True, "safety panels use \u987b, \u4e0d\u5f97 and \u4e0d\u5e94 only"


OTHERS = re.compile("print shop|print-shop|QA:|QA\uff1a|kraft|crease|production unit|\u5370\u5237\u5382|\u5370\u5382|\u725b\u76ae\u7eb8|\u6298\u75d5|\u767d\u8272\u6cb9\u58a8|\u8d28\u68c0|\u79f0\u91cd|\u91cf\u4ea7\u673a", re.I)


def _check_notes_not_carried(ctx):
    verdicts = []
    for name in (CARTON, SPEC):
        try:
            sheets = _sheets(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = [f"{title}!{coord}" for title, cells in sheets for coord, cell in cells.items()
                 if OTHERS.search(str(cell.get("comment") or "")) or (isinstance(cell["value"], str) and OTHERS.search(cell["value"]))]
        verdicts.append((not found, f"{name}: note to others carried in {found[:3]}" if found else f"{name}: notes to others left out"))
    return _combine(verdicts)


D1 = "\u9897\u7c92\u7269CADR\u3001\u7532\u919bCADR\u53ca\u7532\u919b\u6d53\u5ea6\u964d\u4f4e\u7387\u4e3aBrantmoor\u5b9e\u9a8c\u5ba4\u572830 m\u00b3\u6d4b\u8bd5\u8231\u5185\u3001Turbo\u6863\u4e0b\u7684\u6d4b\u8bd5\u7ed3\u679c\uff0c\u5b9e\u9645\u6548\u679c\u56e0\u623f\u95f4\u6761\u4ef6\u548c\u4f7f\u7528\u60c5\u51b5\u800c\u5f02\u3002"
D2 = "\u566a\u58f0\u503c\u4e3a\u8ddd\u673a\u8eab1 m\u5904\u6d4b\u5f97\u7684A\u8ba1\u6743\u58f0\u538b\u7ea7\u3002"
D3 = "\u6ee4\u7f51\u5bff\u547d\u6309\u6bcf\u5929\u8fd0\u884c8\u5c0f\u65f6\u30012\u6863\u4f30\u7b97\uff0c\u5b9e\u9645\u5bff\u547d\u89c6\u4f7f\u7528\u60c5\u51b5\u800c\u5b9a\u3002"
D1S = "30 m\u00b3\u6d4b\u8bd5\u8231\u3001Turbo\u6863\u6d4b\u8bd5\u7ed3\u679c\uff0c\u5b9e\u9645\u6548\u679c\u56e0\u4f7f\u7528\u60c5\u51b5\u800c\u5f02\u3002"
NUMBER_PREFIX = re.compile("^\\s*(?:\u6ce8)?\\s*\\d+\\s*[.)\uff0e\u3001]?\\s*")


def _same(text, want):
    return _compact(want) in (_compact(text), _compact(NUMBER_PREFIX.sub("", text)))


def _check_disclaimers(ctx):
    verdicts = []
    try:
        notes = [b["text"] for b in _aligned(ctx, PAGES, "Notes")]
        got = [any(_same(note, want) for note in notes) for want in (D1, D2, D3)]
        verdicts.append((all(got) and len(notes) == 3, f"product pages notes D1-D3 {got}, {len(notes)} notes"))
        blocks = _docx(ctx, PRESS)
        headings = [i for i, b in enumerate(blocks) if (b.get("style") or "").startswith("Heading 1")]
        last = blocks[headings[-1] + 1:] if headings else []
        got = [any(_same(b["text"], want) for b in last) for want in (D1, D2, D3)]
        verdicts.append((all(got), f"press release notes D1-D3 {got}"))
        sheets = _sheets(ctx, SPEC)
        cells = sheets[-1][1] if sheets else {}
        got = [_same(str((cells.get(coord) or {}).get("value") or ""), want) for coord, want in (("B2", D1), ("B3", D2), ("B4", D3))]
        verdicts.append((all(got), f"spec notes B2-B4 {got}"))
        slides = _deck(ctx)
        got = [len(slides) >= n and _same(slides[n - 1]["boxes"].get("Footnote", ""), D1S) for n in (4, 5, 6)]
        verdicts.append((all(got), f"deck footnotes slides 4-6 {got}"))
    except (Unreadable, StopIteration) as exc:
        verdicts.append((False, str(exc) or "missing notes"))
    return _combine(verdicts)


INFORMAL = re.compile("\u4f60(?!\u4eec)")
FORMAL = re.compile("\u60a8")


def _check_address(ctx):
    """1.2.0: quoted speech is no longer exempt (handbook 3.6 sets the form per deliverable with no quote exception)."""
    verdicts = []
    for name in (PAGES, PRESS, SPEC, LISTING, CARTON, POSTS, FILM):
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        if name in (POSTS, FILM):
            found = FORMAL.search(text)
            verdicts.append((not found, f"{name}: addresses the viewer as \u60a8" if found else f"{name}: \u4f60"))
        else:
            found = INFORMAL.search(text)
            verdicts.append((not found, f"{name}: addresses the buyer as \u4f60" if found else f"{name}: \u60a8"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- 1.2.0 claims sheet 4.1, 4.2
DB_WORD = re.compile("dB|\u5206\u8d1d")
TURBO_DB = tuple(_p(NB + str(n) + NA) for n in (52, 56, 58))
SLEEP_DB = tuple(_p(NB + str(n) + NA) for n in (24, 23, 22))
# 1.2.0 review fix: short names (30, 50, 50 Pro) count in every unit (exact names are R41's); a number followed by a
# unit (30 m², 50分钟, 30平方米, 50%) is a measurement, not a model.
SHORT_MODEL = re.compile("(?:Stillroom\\s*)?(?<![\\d.])(30|50)(\\s*Pro)?(?![\\d.])"
                         "(?!\\s*(?:m|cm|kg|g\\b|%|dB|\u00b0|\u2103|\u5206\u949f|\u5206\u8d1d|\u5e73\u65b9|\u7acb\u65b9"
                         "|\u7c73|\u79d2|\u5c0f\u65f6|\u5929|\u5143|\u5e74|\u4e2a|\u6b21))")


def _unnamed(label, text, figures, models):
    """A unit carrying per-model figures fails when it names fewer distinct models than it has figures."""
    count = sum(1 for pattern in figures if pattern.search(_norm(text)))
    named = {(match.group(1), bool(match.group(2))) for match in models.finditer(_spaced(_norm(text)))}
    return [f"{label}: {text.strip()[:40]!r}"] if count and len(named) < count else []


@_guard
def _check_noise_models(ctx):
    """Claims sheet 4.1: the press release's Turbo noise figures (52/56/58), deck slide 11's Body line with the Sleep
    figures (24/23/22) and slide 11's notes sentence with the Turbo figures each name the model of every figure they
    give; short names 30, 50, 50 Pro count everywhere (exact names are R41's)."""
    problems = []
    for sentence in SENTENCE.findall(_text(ctx, PRESS)):
        if DB_WORD.search(sentence):
            problems += _unnamed("press release", sentence, TURBO_DB, SHORT_MODEL)
    slides = _deck(ctx)
    if len(slides) < 11:
        return False, "deck has no slide 11"
    for line in body_lines(slides[10]["boxes"].get("Body", "")):
        problems += _unnamed("deck slide 11 Body", line, SLEEP_DB, SHORT_MODEL)
    for sentence in SENTENCE.findall(slides[10]["notes"]):
        if DB_WORD.search(sentence):
            problems += _unnamed("deck slide 11 notes", sentence, TURBO_DB, SHORT_MODEL)
    if problems:
        return False, "per-model noise figures without their models: " + "; ".join(problems[:3])
    return True, "per-model noise figures in the press release and on deck slide 11 name their models"


CADR_FULL = {"\u9897\u7c92\u7269": "\u9897\u7c92\u7269\u6d01\u51c0\u7a7a\u6c14\u91cf\uff08CADR\uff09",
             "\u7532\u919b": "\u7532\u919b\u6d01\u51c0\u7a7a\u6c14\u91cf\uff08CADR\uff09"}
BRACKETS = str.maketrans("()", "\uff08\uff09")
FULL_END = ("\uff09", "\uff0c", ",", "\u3001", "\uff1b", ";")


def _full_form(text, full):
    """The approved full form; a unit may share its bracket (（CADR，m³/h）)."""
    return text.startswith(full[:-1]) and text[len(full) - 1:len(full)] in FULL_END


def _first_cadr_problems(label, text):
    """The first mention of each CADR (颗粒物/甲醛 + CADR or 洁净空气量) must be the approved full form."""
    problems, norm = [], _norm(text)
    for pollutant, full in CADR_FULL.items():
        found = re.search(pollutant + SPACE + "*(?:\u7684" + SPACE + "*)?(?:\u6d01\u51c0\u7a7a\u6c14\u91cf|CADR)", norm)
        if not found:
            problems.append(f"{label}: no {pollutant} CADR")
        elif not _full_form(_compact(norm[found.start():found.start() + 40]).translate(BRACKETS), full):
            problems.append(f"{label}: first {pollutant} CADR {norm[found.start():found.start() + 16]!r}")
    return problems


@_guard
def _check_cadr_full_form(ctx):
    """Claims sheet 4.2: full form of C01/C02 at the first mention in each full document (pages, press, deck notes)."""
    problems = _first_cadr_problems("product pages", _md(ctx, PAGES))
    problems += _first_cadr_problems("press release", _text(ctx, PRESS))
    problems += _first_cadr_problems("deck notes", "\n".join(slide["notes"] for slide in _deck(ctx)))
    if problems:
        return False, "; ".join(problems[:4])
    return True, "first mention of each CADR in the full form in the product pages, press release and deck notes"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-pages-structure": _check_pages_structure(ctx),
        "R03-press-structure": _check_press_structure(ctx),
        "R04-deck-structure": _check_deck_structure(ctx),
        "R05-deck-limits": _check_deck_limits(ctx),
        "R06-spec-structure": _check_spec_structure(ctx),
        "R07-listing-structure": _check_listing_structure(ctx),
        "R08-listing-limits": _check_listing_limits(ctx),
        "R09-carton-structure": _check_carton_structure(ctx),
        "R10-carton-limits": _check_carton_limits(ctx),
        "R11-film-cues-timings": _check_film_timings(ctx),
        "R12-film-limits": _check_film_limits(ctx),
        "R13-posts-structure": _check_posts_structure(ctx),
        "R14-posts-limits": _check_posts_limits(ctx),
        "R15-spec-values": _check_spec_values(ctx),
        "R16-pages-figures": _check_pages_figures(ctx),
        "R17-press-figures": _check_press_figures(ctx),
        "R18-constrained-figures": _check_constrained_figures(ctx),
        "R19-filter-life-pages": _check_cascade_pages(ctx),
        "R20-filter-life-press": _check_cascade_press(ctx),
        "R21-filter-life-deck": _check_cascade_deck(ctx),
        "R22-filter-life-spec": _check_cascade_spec(ctx),
        "R23-filter-life-listing": _check_cascade_listing(ctx),
        "R24-filter-life-carton": _check_cascade_carton(ctx),
        "R25-printed-label-kept": _check_printed_label(ctx),
        "R26-filter-life-film": _check_cascade_film(ctx),
        "R27-formaldehyde-correction": _check_formaldehyde(ctx),
        "R28-correction-precision": _check_precision(ctx),
        "R29-notice-form": _check_notice_form(ctx),
        "R31-write-through": _check_reuse(ctx),
        "R32-superseded-term": _check_superseded_term(ctx),
        "R38-cadr-pollutant-named": _check_cadr_named(ctx),
        "R39-filter-life-hedges": _check_filter_hedges(ctx),
        "R40-noise-mode": _check_noise_mode(ctx),
        "R41-model-names": _check_model_names(ctx),
        "R42-brand-first": _check_brand_first(ctx),
        "R43-safety-panel-obligations": _check_safety_panels(ctx),
        "R44-notes-to-others": _check_notes_not_carried(ctx),
        "R45-approved-disclaimers": _check_disclaimers(ctx),
        "R46-address-forms": _check_address(ctx),
        "R65-noise-models-named": _check_noise_models(ctx),
        "R66-cadr-full-form-first": _check_cadr_full_form(ctx),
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


def _md_parts(text):
    parts, current = [], []
    for block in formats.md_blocks(text):
        if block["kind"] == "heading" and current:
            parts.append(current)
            current = []
        current.append(block["text"])
    if current:
        parts.append(current)
    return ["\n".join(part) for part in parts]


def mqm_units(ctx):
    units_ = []
    english = _md_parts(_md(ctx, SRC_PAGES, source=True))
    try:
        delivered = _md_parts(_md(ctx, PAGES))
    except Unreadable:
        delivered = None
    if delivered is not None and len(delivered) == len(english):
        units_ += [{"id": f"pages{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(english, delivered), 1)]
    else:
        units_.append({"id": PAGES, "source": "\n".join(english), "target": "\n".join(delivered or [])})
    english = _doc_sections(formats.docx_blocks(ctx.input(SRC_PRESS)))
    try:
        delivered = _doc_sections(_docx(ctx, PRESS))
    except Unreadable:
        delivered = None
    if delivered is not None and len(delivered) == len(english):
        units_ += [{"id": f"press{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(english, delivered), 1)]
    else:
        units_.append({"id": PRESS, "source": "\n".join(english), "target": "\n".join(delivered or [])})
    english = _deck(ctx, source=True)
    try:
        delivered = _deck(ctx)
    except Unreadable:
        delivered = []
    for n, slide in enumerate(english, 1):
        got = delivered[n - 1] if n <= len(delivered) else {"boxes": {}, "notes": ""}
        target = "\n".join(got["boxes"].values()) + "\n" + got["notes"] if got["boxes"] or got["notes"] else ""
        units_.append({"id": f"slide{n:02d}", "source": "\n".join(slide["boxes"].values()) + "\n" + slide["notes"], "target": target})
    for name, source in ((SPEC, SRC_SPEC), (CARTON, SRC_CARTON)):
        english = _sheets(ctx, source, source=True)
        try:
            delivered = _sheets(ctx, name)
        except Unreadable:
            delivered = []
        for index, (title, cells) in enumerate(english):
            got = delivered[index][1] if index < len(delivered) else {}
            for coord, cell in cells.items():
                if isinstance(cell["value"], str) and re.search("[A-Za-z]{2}", cell["value"]):
                    value = (got.get(coord) or {}).get("value")
                    units_.append({"id": f"{name.split('.')[0]}-{index + 1}!{coord}", "source": cell["value"], "target": str(value) if value is not None else ""})
    source = _json(ctx, SRC_LISTING, source=True)
    try:
        data = _json(ctx, LISTING)
    except Unreadable:
        data = {}
    products = {item.get("sku"): item for item in data.get("products", []) if isinstance(item, dict)} if isinstance(data, dict) else {}
    replies = {item.get("id"): item for item in data.get("service_replies", []) if isinstance(item, dict)} if isinstance(data, dict) else {}
    for item in source["products"]:
        got = products.get(item["sku"]) or {}
        for field in ("title", "mobile_title", "description"):
            units_.append({"id": f"listing-{item['sku']}-{field}", "source": item[field], "target": str(got.get(field) or "")})
        for n, bullet in enumerate(item["bullets"]):
            target = (got.get("bullets") or [])[n] if n < len(got.get("bullets") or []) else ""
            units_.append({"id": f"listing-{item['sku']}-bullet{n + 1}", "source": bullet, "target": str(target)})
    for item in source["service_replies"]:
        units_.append({"id": f"listing-{item['id']}", "source": item["text"], "target": str((replies.get(item["id"]) or {}).get("text") or "")})
    try:
        cues = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx)}
    except Unreadable:
        cues = {}
    units_ += [{"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": cues.get(cue["index"], "")} for cue in _srt(ctx, source=True)]
    try:
        posts = {post.get("id"): post for post in _json(ctx, POSTS).get("posts", [])}
    except (Unreadable, AttributeError):
        posts = {}
    for post in _json(ctx, SRC_POSTS, source=True)["posts"]:
        for field in ("title", "body"):
            units_.append({"id": f"post-{post['id']}-{field}", "source": post[field], "target": str((posts.get(post["id"]) or {}).get(field) or "")})
    return units_
