"""Deterministic checks and MQM unit alignment for wine-relaunch-en-zh.

One counting rule (desk/platform-label-spec.en.md section 1) is implemented once here, in units(); build.py uses it
for the golden, the alternatives and the compact-floor guard. Non-ASCII characters in string literals are written as
escapes (the readable source is kept by the author).
"""
import json
import math
import re
import unicodedata
from pathlib import Path

from tools.mtm import formats

BROCHURE = "brochure.zh-CN.docx"
TECH = "tech-sheets.zh-CN.xlsx"
LABELS = "back-labels.zh-CN.xlsx"
LISTINGS = "listings.zh-CN.json"
DECK = "distributor-deck.zh-CN.pptx"
WECHAT = "wechat-posts.zh-CN.md"
CARDS = "tasting-cards.zh-CN.pptx"
VIDEO = "winemaker-video.zh-CN.srt"
NOTE = "correction-note.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (BROCHURE, TECH, LABELS, LISTINGS, DECK, WECHAT, CARDS, VIDEO, NOTE, QUERIES)
CHINESE = (BROCHURE, TECH, LABELS, LISTINGS, DECK, WECHAT, CARDS, VIDEO)
SRC_BROCHURE = "brand/brochure-2026.en.docx"
SRC_TECH = "range/tech-sheets-2026.en.xlsx"
SRC_LABELS = "range/back-labels.en.xlsx"
SRC_LISTINGS = "channels/listings.en.json"
SRC_DECK = "channels/distributor-deck.en.pptx"
SRC_WECHAT = "channels/wechat-posts.en.md"
SRC_CARDS = "channels/tasting-cards.en.pptx"
SRC_VIDEO = "channels/winemaker-video.en.srt"
PUB_EN = "published/brochure-2024.en.docx"
PUB_ZH = "published/brochure-2024.zh-CN.docx"

# ------------------------------------------------------------------------------------------- packet limits
TITLE_LIMIT = 30          # specification 2.2
TASTING_LIMIT = 30        # tech sheets: the translator's comment on N4
SRT_LINE, SRT_LINES, SRT_CPS = 16, 2, 5   # specification 7.2-7.3
DECK_LIMITS = {1: {"Title": 10, "Body": 30}, 2: {"Title": 12, "Body": 54, "Callout": 14}, 3: {"Title": 5, "Body": 52},
               4: {"Title": 6, "Body": 44, "Callout": 31}, 5: {"Title": 8, "Body": 47, "Callout": 18},
               6: {"Title": 5, "Body": 41, "Callout": 22}, 7: {"Title": 6, "Body": 61, "Callout": 12},
               8: {"Title": 14, "Body": 57, "Callout": 22}, 9: {"Title": 3, "Body": 56, "Callout": 12},
               10: {"Title": 7, "Body": 60, "Callout": 15}, 11: {"Title": 5, "Body": 64, "Callout": 12},
               12: {"Title": 5, "Body": 62, "Callout": 12}}
CARD_LIMITS = {1: {"Title": 11, "Line": 18, "Notes": 25, "Serve": 43, "Talk": 30},
               2: {"Title": 15, "Line": 19, "Notes": 20, "Serve": 31, "Talk": 38},
               3: {"Title": 11, "Line": 18, "Notes": 24, "Serve": 43, "Talk": 30},
               4: {"Title": 11, "Line": 18, "Notes": 17, "Serve": 43, "Talk": 39},
               5: {"Title": 15, "Line": 27, "Notes": 21, "Serve": 43, "Talk": 35},
               6: {"Title": 18, "Line": 29, "Notes": 32, "Serve": 43, "Talk": 37}}
CARD_BOXES = ("Title", "Line", "Notes", "Serve", "Talk")
CARD_SKUS = ("QH-RIE25", "QH-KOD25", "QH-PG25", "QH-CH24", "QH-SC23", "QH-FB22")
# subtitle sentences (cue spans) that the specification (7.4) treats as one unit for moving words
SENTENCES = {"s01": (1, 3), "s02": (4, 5), "s03": (6, 8), "s04": (9, 11), "s05": (12, 13), "s06": (14, 16), "s07": (17, 19),
             "s08": (20, 21), "s09": (22, 23), "s10": (24, 25), "s11": (26, 28), "s12": (29, 31), "s13": (32, 34),
             "s14": (35, 37), "s15": (38, 39), "s16": (40, 42), "s17": (43, 45), "s18": (46, 48), "s19": (49, 50),
             "s20": (51, 53), "s21": (54, 55), "s23": (56, 57), "s24": (58, 59), "s25": (60, 61), "s26": (62, 64),
             "s27": (65, 66), "s28": (67, 69), "s29": (70, 71), "s22": (72, 73)}


def units(text):
    """Specification 1: printable ASCII and every space (Unicode Zs) count 1/2, line breaks nothing, the rest 1."""
    total = 0.0
    for ch in text or "":
        if ch in "\n\r\v":
            continue
        total += 0.5 if ("\x21" <= ch <= "\x7e" or unicodedata.category(ch) == "Zs") else 1.0
    return total


def cue_limit(start, end):
    """A cue's limit under specification 7.2-7.3: the reading speed times the duration, at most two full lines."""
    seconds = (formats.srt_ms(end) - formats.srt_ms(start)) / 1000.0
    return min(SRT_LINE * SRT_LINES, math.floor(SRT_CPS * seconds + 1e-9))


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0d\uff0c", "0123456789:.%-,")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")


def _norm(text):
    return (text or "").translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:2]))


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
        raise Unreadable(f"{name} cannot be read as DOCX: {type(exc).__name__}") from None


def _cells(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None


def _json(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _text_file(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return path.read_text(encoding="utf-8-sig").replace("\r\n", "\n")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _slides(ctx, name, source=False):
    """[{"boxes": {name: text}, "notes": str}] per slide."""
    path = _path(ctx, name, source)
    try:
        from pptx import Presentation

        slides = []
        for slide in Presentation(str(path)).slides:
            boxes = {}
            for shape in slide.shapes:
                if shape.has_text_frame:
                    boxes[shape.name] = "\n".join(paragraph.text for paragraph in shape.text_frame.paragraphs)
            notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            slides.append({"boxes": boxes, "notes": notes})
        return slides
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as PPTX: {type(exc).__name__}") from None


def _srt(ctx, source=False):
    text = _text_file(ctx, SRC_VIDEO if source else VIDEO, source)
    try:
        return formats.parse_srt(text)
    except ValueError as exc:
        raise Unreadable(f"{VIDEO} cannot be parsed as SRT: {str(exc)[:60]}") from None


def _value(sheet, coord):
    value = (sheet.get(coord) or {}).get("value")
    return "" if value is None else str(value)


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


# WeChat posts: '## Wn' sections with front matter between '---' lines, a Title and a Digest line, then the body.
LABEL_LINE = re.compile("^\\s*\\*{0,2}\\s*(Title|Digest|\u6807\u9898|\u6458\u8981)\\s*[:\uff1a]\\s*\\*{0,2}\\s*(.*?)\\s*$")


def wechat_posts(text):
    """{id: {"front": {key: value}, "title": str, "digest": str, "body": [paragraphs]}} in order."""
    posts = {}
    for part in re.split("\\n(?=##\\s)", "\n" + text):
        part = part.strip("\n")
        if not part.startswith("## "):
            continue
        lines = part.split("\n")
        ident = lines[0][3:].strip()
        front, body, title, digest, state = {}, [], None, None, "head"
        paragraph = []
        for line in lines[1:]:
            if state == "head" and line.strip() == "---":
                state = "front"
                continue
            if state == "front":
                if line.strip() == "---":
                    state = "after"
                    continue
                key, _, value = line.partition(":")
                front[key.strip()] = value.strip()
                continue
            match = LABEL_LINE.match(line)
            if match and match.group(1) in ("Title", "\u6807\u9898") and title is None:
                title = match.group(2)
                continue
            if match and match.group(1) in ("Digest", "\u6458\u8981") and digest is None:
                digest = match.group(2)
                continue
            if not line.strip():
                if paragraph:
                    body.append("\n".join(paragraph))
                    paragraph = []
                continue
            paragraph.append(line)
        if paragraph:
            body.append("\n".join(paragraph))
        posts[ident] = {"front": front, "title": title, "digest": digest, "body": body}
    return posts


class Units:
    """Lazy access to the delivered units by key (see each check for the keys it reads)."""

    def __init__(self, ctx):
        self.ctx = ctx
        self.cache = {}

    def _get(self, kind):
        if kind not in self.cache:
            ctx = self.ctx
            if kind == "listing":
                self.cache[kind] = _json(ctx, LISTINGS)
            elif kind == "label":
                self.cache[kind] = _label_map(ctx)
            elif kind == "tech":
                sheet = _cells(ctx, TECH).get("Tech sheets")
                if sheet is None:
                    raise Unreadable("no sheet named Tech sheets")
                self.cache[kind] = sheet
            elif kind == "deck":
                self.cache[kind] = _slides(ctx, DECK)
            elif kind == "card":
                self.cache[kind] = _slides(ctx, CARDS)
            elif kind == "wechat":
                self.cache[kind] = wechat_posts(_text_file(ctx, WECHAT))
            elif kind == "video":
                self.cache[kind] = _srt(ctx)
            elif kind == "brochure":
                self.cache[kind] = _docx(ctx, BROCHURE)
        return self.cache[kind]

    def get(self, key):
        kind, _, rest = key.partition(":")
        data = self._get(kind)
        if kind == "listing":
            if not isinstance(data, dict):
                raise Unreadable(LISTINGS + " is not a JSON object")
            if ":" not in rest:
                reply = next((r for r in data.get("service_replies", []) if isinstance(r, dict) and r.get("id") == rest), {})
                return str(reply.get("text") or "")
            sku, field = rest.split(":")
            item = next((i for i in data.get("items", []) if isinstance(i, dict) and i.get("sku") == sku), {})
            if field == "title":
                return str(item.get("title") or "")
            if field == "desc":
                return str(item.get("description") or "")
            bullets = item.get("bullets") if isinstance(item.get("bullets"), list) else []
            index = int(field[1:]) - 1
            return str(bullets[index]) if index < len(bullets) else ""
        if kind == "label":
            return data.get(rest, "")
        if kind == "tech":
            return _value(data, rest)
        if kind in ("deck", "card"):
            number, box = rest.split(":")
            number = int(number)
            if number > len(data):
                return ""
            slide = data[number - 1]
            return slide["notes"] if box == "notes" else slide["boxes"].get(box, "")
        if kind == "wechat":
            ident, field = rest.split(":")
            post = data.get(ident) or {}
            if field == "body":
                return "\n".join(post.get("body") or [])
            if field.startswith("p"):
                body = post.get("body") or []
                index = int(field[1:]) - 1
                return body[index] if index < len(body) else ""
            return post.get(field) or ""
        if kind == "brochure":
            # rest is 'secN': the Nth heading-led section (as mqm_units splits it); the whole brochure if the delivered
            # brochure does not have the English sections
            english = _doc_sections(formats.docx_blocks(self.ctx.input(SRC_BROCHURE)))
            chinese = _doc_sections(data)
            index = int(rest[3:])
            return chinese[index] if len(chinese) == len(english) else "\n".join(chinese)
        if kind == "video":
            if rest.startswith("s"):
                first, last = SENTENCES[rest]
                return "\n".join("\n".join(cue["lines"]) for cue in data if first <= cue["index"] <= last)
            cue = next((cue for cue in data if cue["index"] == int(rest)), None)
            return "\n".join(cue["lines"]) if cue else ""
        raise KeyError(key)


def _label_map(ctx):
    """{row id: Chinese text in column F} of the delivered back-label kit, rows found by their ID in column A."""
    sheet = _cells(ctx, LABELS).get("Kit")
    if sheet is None:
        raise Unreadable("no sheet named Kit")
    result = {}
    for coord, cell in sheet.items():
        match = re.fullmatch("A(\\d+)", coord)
        if match and int(match.group(1)) >= 5 and cell["value"]:
            result[str(cell["value"]).strip()] = _value(sheet, "F" + match.group(1))
    return result


def _brochure_text(blocks):
    return "\n".join(block["text"] for block in blocks)


def _paragraph_with(blocks, *needles):
    """The first body paragraph (not a table cell) containing every needle (compared without spaces)."""
    for block in blocks:
        if block["loc"].startswith("table"):
            continue
        text = _compact(block["text"])
        if all(_compact(needle) in text for needle in needles):
            return block["text"]
    return None


def _table_rows(blocks):
    rows = {}
    for block in blocks:
        match = re.match("table(\\d+) r(\\d+) c(\\d+)", block["loc"])
        if match:
            rows.setdefault((int(match.group(1)), int(match.group(2))), {})[int(match.group(3))] = block["text"]
    return [rows[key] for key in sorted(rows)]


def _text(ctx, name):
    """The whole delivered text of one deliverable."""
    if name == BROCHURE:
        return _brochure_text(_docx(ctx, name))
    if name in (DECK, CARDS):
        return "\n".join("\n".join(slide["boxes"].values()) + "\n" + slide["notes"] for slide in _slides(ctx, name))
    if name == LISTINGS:
        return "\n".join(_strings(_json(ctx, name)))
    if name in (TECH, LABELS):
        return "\n".join(str(cell["value"]) for cells in _cells(ctx, name).values() for cell in cells.values()
                         if cell["value"] is not None)
    if name == VIDEO:
        return "\n".join("\n".join(cue["lines"]) for cue in _srt(ctx))
    return _text_file(ctx, name)


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for item in value.values():
            yield from _strings(item)


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<![\\d.])(?<!\\d,)"
NA = "(?![\\d]|[.,]\\d)"
DASH = "\\s*(?:\u81f3|\u5230|~|\uff5e|-|\u2013|\u2014|\uff0d|\u2011)\\s*"
DEG = "\\s*(?:\u00b0\\s*C|\u2103|\u6444\u6c0f\u5ea6|\u5ea6)"


def num(n):
    return NB + re.escape(str(n)) + NA


def temp_range(a, b):
    """8\u201310 \u00b0C in any dash or \u81f3 form, with the unit once or after each figure."""
    return re.compile(num(a) + "(?:" + DEG + ")?" + DASH + num(b) + DEG)


def pct(value):
    """14.5% (half- or full-width %, optional spaces, optional vol)."""
    return re.compile(NB + re.escape(value) + "\\s*%")


def yuan(n):
    return re.compile("(?:[\u00a5\uffe5]\\s*" + num(n) + "|" + num(n) + "\\s*\u5143)")


def bottles(n):
    text = str(n)
    grouped = re.escape(text[:-3]) + "[,\uff0c\\s\u00a0\u2009\u202f]?" + re.escape(text[-3:]) if len(text) > 3 else re.escape(text)
    return re.compile("(?<![\\d.,])" + grouped + "(?![\\d])\\s*\u74f6")


def literal(text):
    return re.compile(re.escape(text))


def _missing(text, required, label):
    norm = _norm(text)
    missing = [name for name, pattern in required if not pattern.search(norm)]
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:5])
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


# ------------------------------------------------------------------------------------------- R02 brochure structure
def _outline(blocks):
    levels, bullets, tables = {}, 0, {}
    for block in blocks:
        style = block.get("style") or ""
        heading = re.fullmatch("(?:Heading|\u6807\u9898)\\s*(\\d)", style)
        if heading:
            levels[heading.group(1)] = levels.get(heading.group(1), 0) + 1
        elif "List" in style:
            bullets += 1
        elif block["loc"].startswith("table"):
            number, row, col = re.match("table(\\d+) r(\\d+) c(\\d+)", block["loc"]).groups()
            rows, cols = tables.get(number, (0, 0))
            tables[number] = (max(rows, int(row)), max(cols, int(col)))
    return {"headings": levels, "list items": bullets, "tables": sorted(tables.values())}


@_guard
def _check_brochure_structure(ctx):
    got, want = _outline(_docx(ctx, BROCHURE)), _outline(_docx(ctx, SRC_BROCHURE, source=True))
    problems = [f"{key} {got[key]}; the English has {want[key]}" for key in want if got[key] != want[key]]
    if problems:
        return False, "brochure: " + "; ".join(problems)
    return True, "brochure: headings, list items and table as in the English"


# ------------------------------------------------------------------------------------------- R03-R04 tech sheets
TECH_COPIED = ("A", "C", "G", "H", "I", "K", "Q", "P")
TECH_ROWS = range(5, 11)


def _same(a, b):
    try:
        return abs(float(a) - float(b)) < 1e-9
    except (TypeError, ValueError):
        return _compact(str(a if a is not None else "")) == _compact(str(b if b is not None else ""))


@_guard
def _check_tech_structure(ctx):
    got_all, want_all = _cells(ctx, TECH), _cells(ctx, SRC_TECH, source=True)
    got, want = got_all.get("Tech sheets"), want_all["Tech sheets"]
    if got is None:
        return False, "no sheet named Tech sheets"
    problems = []
    wanted = {coord for coord, cell in want.items() if cell["value"] is not None}
    have = {coord for coord, cell in got.items() if cell["value"] is not None and str(cell["value"]).strip()}
    if wanted != have:
        problems.append(f"cells moved (missing {sorted(wanted - have)[:4]}, extra {sorted(have - wanted)[:4]})")
    for row in TECH_ROWS:
        for column in TECH_COPIED + ("F",):
            coord = f"{column}{row}"
            if coord == "F10":
                continue  # the corrected alcohol figure is R19's
            if not _same((got.get(coord) or {}).get("value"), want[coord]["value"]):
                problems.append(f"{coord} {_value(got, coord)!r}; the English has {_value(want, coord)!r}")
    if problems:
        return False, "tech sheets: " + "; ".join(problems[:4])
    return True, "tech sheets: cells in place, copied columns unchanged"


@_guard
def _check_tech_tasting(ctx):
    sheet = _cells(ctx, TECH).get("Tech sheets") or {}
    over = [f"N{row} {units(_value(sheet, f'N{row}')):g} units" for row in TECH_ROWS if units(_value(sheet, f"N{row}")) > TASTING_LIMIT]
    if over:
        return False, "tasting notes over 30 units: " + "; ".join(over)
    return True, "every tasting note within 30 units"


# ------------------------------------------------------------------------------------------- R05 back labels
@_guard
def _check_labels(ctx):
    got_all, want_all = _cells(ctx, LABELS), _cells(ctx, SRC_LABELS, source=True)
    got, want = got_all.get("Kit"), want_all["Kit"]
    if got is None:
        return False, "no sheet named Kit"
    problems = []
    for coord, cell in want.items():
        if not _same((got.get(coord) or {}).get("value"), cell["value"]):
            problems.append(f"{coord} changed")
    for coord, cell in want.items():
        match = re.fullmatch("A(\\d+)", coord)
        if not match or int(match.group(1)) < 5:
            continue
        row = match.group(1)
        text, limit = _value(got, "F" + row), want.get("E" + row, {}).get("value")
        if not text.strip():
            problems.append(f"F{row} empty")
        elif limit is not None and units(text) > float(limit):
            problems.append(f"F{row} {units(text):g} units (limit {limit})")
    extra = sorted(coord for coord, cell in got.items() if cell["value"] is not None and coord not in want and not coord.startswith("F"))
    if extra:
        problems.append(f"extra cells {extra[:3]}")
    if problems:
        return False, "back labels: " + "; ".join(problems[:4])
    return True, "back labels: columns A-E unchanged, every Chinese cell filled and within its limit"


def label_problems(cells, source_cells):
    got, want = cells.get("Kit", {}), source_cells.get("Kit", {})
    problems = []
    for coord, cell in want.items():
        match = re.fullmatch("E(\\d+)", coord)
        if match and int(match.group(1)) >= 5:
            text = _value(got, "F" + match.group(1))
            if units(text) > float(cell["value"]):
                problems.append(f"label F{match.group(1)} {units(text):g} > {cell['value']}")
    return problems


# ------------------------------------------------------------------------------------------- R06-R07 listings
@_guard
def _check_listing_structure(ctx):
    data, source = _json(ctx, LISTINGS), _json(ctx, SRC_LISTINGS, source=True)
    if not isinstance(data, dict):
        return False, "not a JSON object"
    want_keys = [key for key in source if not key.startswith("_")]
    if list(data) != want_keys:
        return False, f"top-level keys {list(data)}; expected {want_keys} (notes not delivered)"
    if data.get("locale") != "zh-CN":
        return False, f"locale {data.get('locale')!r}"
    for group, copied in (("items", ("sku", "platforms", "bullet_limits")), ("service_replies", ("id", "topic", "max_units"))):
        got, want = data.get(group), source[group]
        if not isinstance(got, list) or len(got) != len(want):
            return False, f"{group}: not the English items"
        for item, english in zip(got, want):
            if not isinstance(item, dict) or list(item) != list(english):
                return False, f"{english.get('sku') or english.get('id')}: keys differ from the English"
            for key in copied:
                if item[key] != english[key]:
                    return False, f"{english.get('sku') or english.get('id')}: {key} changed"
            if group == "items" and (not isinstance(item["bullets"], list) or len(item["bullets"]) != len(english["bullets"])):
                return False, f"{english['sku']}: bullets {len(item['bullets']) if isinstance(item['bullets'], list) else '?'}"
    return True, "keys, items, SKUs, platforms, limits and replies as in the English; notes not delivered"


def listing_problems(data, source):
    problems = []
    limits = {item["sku"]: item["bullet_limits"] for item in source["items"]}
    replies = {reply["id"]: reply["max_units"] for reply in source["service_replies"]}
    for item in data.get("items", []):
        if not isinstance(item, dict):
            continue
        if units(str(item.get("title") or "")) > TITLE_LIMIT:
            problems.append(f"{item.get('sku')} title {units(str(item.get('title'))):g} units")
        for n, (bullet, limit) in enumerate(zip(item.get("bullets") or [], limits.get(item.get("sku"), [])), 1):
            if units(str(bullet)) > limit:
                problems.append(f"{item.get('sku')} bullet {n} {units(str(bullet)):g} units (limit {limit})")
    for reply in data.get("service_replies", []):
        if isinstance(reply, dict) and reply.get("id") in replies and units(str(reply.get("text") or "")) > replies[reply["id"]]:
            problems.append(f"reply {reply['id']} {units(str(reply['text'])):g} units (limit {replies[reply['id']]})")
    return problems


@_guard
def _check_listing_limits(ctx):
    problems = listing_problems(_json(ctx, LISTINGS), _json(ctx, SRC_LISTINGS, source=True))
    return (not problems), ("; ".join(problems[:4]) if problems else "every title, bullet and reply within its limit")


# ------------------------------------------------------------------------------------------- R08-R09 deck and cards
def deck_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        for box, text in slide["boxes"].items():
            limit = DECK_LIMITS.get(number, {}).get(box)
            if limit is not None and units(text) > limit:
                problems.append(f"deck slide {number} {box} {units(text):g} units (limit {limit})")
    return problems


def _lines(text):
    return [line for line in re.split("[\\n\\v]", text) if line.strip()]


@_guard
def _check_deck(ctx):
    got, want = _slides(ctx, DECK), _slides(ctx, SRC_DECK, source=True)
    if len(got) != len(want):
        return False, f"{len(got)} slides; the English deck has {len(want)}"
    problems = []
    for number, (slide, source) in enumerate(zip(got, want), 1):
        if sorted(slide["boxes"]) != sorted(source["boxes"]):
            problems.append(f"slide {number} boxes {sorted(slide['boxes'])}")
            continue
        if len(_lines(slide["boxes"]["Body"])) != len(_lines(source["boxes"]["Body"])):
            problems.append(f"slide {number} Body has {len(_lines(slide['boxes']['Body']))} lines")
        if not slide["notes"].strip():
            problems.append(f"slide {number} has no presenter notes")
    problems += deck_problems(got)
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(got)} slides with the English boxes, Body lines and notes; every box within its limit"


def card_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        for box, limit in CARD_LIMITS.get(number, {}).items():
            if units(slide["boxes"].get(box, "")) > limit:
                problems.append(f"card {number} {box} {units(slide['boxes'].get(box, '')):g} units (limit {limit})")
    return problems


@_guard
def _check_cards(ctx):
    got = _slides(ctx, CARDS)
    if len(got) != len(CARD_LIMITS):
        return False, f"{len(got)} cards; the English has {len(CARD_LIMITS)}"
    problems = []
    for number, slide in enumerate(got, 1):
        missing = [box for box in CARD_BOXES if not (slide["boxes"].get(box) or "").strip()]
        extra = [box for box in slide["boxes"] if box not in CARD_BOXES]
        if missing or extra:
            problems.append(f"card {number} boxes missing {missing} extra {extra}")
    problems += card_problems(got)
    if problems:
        return False, "; ".join(problems[:4])
    return True, "six cards with the English boxes, each within its limit"


# ------------------------------------------------------------------------------------------- R10 WeChat
def wechat_problems(posts, source):
    problems = []
    for ident, english in source.items():
        post = posts.get(ident)
        if post is None:
            problems.append(f"{ident} missing")
            continue
        for key, value in english["front"].items():
            if key == "lang":
                if post["front"].get("lang") != "zh-CN":
                    problems.append(f"{ident} lang {post['front'].get('lang')!r}")
            elif post["front"].get(key) != value:
                problems.append(f"{ident} front matter {key} changed")
        for field, key in (("title", "title_max"), ("digest", "digest_max")):
            text = post[field]
            if not text:
                problems.append(f"{ident} has no {field} line")
            elif units(text) > float(english["front"][key]):
                problems.append(f"{ident} {field} {units(text):g} units (limit {english['front'][key]})")
        if not post["body"]:
            problems.append(f"{ident} has no body")
    if list(posts) != list(source):
        problems.append(f"posts {list(posts)}; the English has {list(source)}")
    return problems


@_guard
def _check_wechat(ctx):
    posts = wechat_posts(_text_file(ctx, WECHAT))
    problems = wechat_problems(posts, wechat_posts(_text_file(ctx, SRC_WECHAT, True)))
    if problems:
        return False, "WeChat: " + "; ".join(problems[:4])
    return True, f"{len(posts)} posts with their front matter, title and digest within their limits, and bodies"


# ------------------------------------------------------------------------------------------- R11 subtitles
def cue_problems(cues):
    problems = []
    for cue in cues:
        lines = cue["lines"]
        if len(lines) > SRT_LINES:
            problems.append(f"cue {cue['index']} has {len(lines)} lines")
        for line in lines:
            if units(line) > SRT_LINE:
                problems.append(f"cue {cue['index']} line of {units(line):g} units")
        if units("".join(lines)) > cue_limit(cue["start"], cue["end"]):
            problems.append(f"cue {cue['index']} {units(''.join(lines)):g} units over {SRT_CPS} per second")
    return problems


@_guard
def _check_srt(ctx):
    got, want = _srt(ctx), _srt(ctx, source=True)
    if [(c["index"], c["start"], c["end"]) for c in got] != [(c["index"], c["start"], c["end"]) for c in want]:
        return False, f"cue numbers or timings differ from the English ({len(got)} cues; the English has {len(want)})"
    problems = [f"cue {c['index']} is empty" for c in got if not "".join(c["lines"]).strip()] + cue_problems(got)
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(got)} cues with the English numbers and timings, within 2 lines, 16 units a line and 5 units a second"


def limit_problems(out_dir, input_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives).
    Source limits are read from the built English files when input_dir has them, else from the delivery itself."""
    from pptx import Presentation

    out_dir = Path(out_dir)
    problems = []

    def slides(path):
        return [{"boxes": {shape.name: "\n".join(p.text for p in shape.text_frame.paragraphs) for shape in slide.shapes
                           if shape.has_text_frame}} for slide in Presentation(str(path)).slides]

    problems += deck_problems(slides(out_dir / DECK))
    problems += card_problems(slides(out_dir / CARDS))
    data = json.loads((out_dir / LISTINGS).read_text(encoding="utf-8"))
    source = {"items": [{"sku": item["sku"], "bullet_limits": item["bullet_limits"]} for item in data["items"]],
              "service_replies": [{"id": reply["id"], "max_units": reply["max_units"]} for reply in data["service_replies"]]}
    problems += listing_problems(data, source)
    labels = formats.xlsx_cells(out_dir / LABELS)
    problems += label_problems(labels, labels)
    tech = formats.xlsx_cells(out_dir / TECH)["Tech sheets"]
    problems += [f"tech N{row} {units(_value(tech, f'N{row}')):g} > {TASTING_LIMIT}" for row in TECH_ROWS
                 if units(_value(tech, f"N{row}")) > TASTING_LIMIT]
    posts = wechat_posts((out_dir / WECHAT).read_text(encoding="utf-8"))
    for ident, post in posts.items():
        for field, key in (("title", "title_max"), ("digest", "digest_max")):
            if units(post[field] or "") > float(post["front"].get(key, 0)):
                problems.append(f"wechat {ident} {field} over {post['front'].get(key)}")
    problems += cue_problems(formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8")))
    return problems


# ------------------------------------------------------------------------------------------- R12 listing titles (_comment)
TITLE_TYPES = {"QH-RIE25": ("\u5e72\u767d", 2025), "QH-KOD25": ("\u534a\u5e72(?:\u578b)?\u767d", 2025), "QH-PG25": ("(?:\u534a)?\u5e72\u767d", 2025),
               "QH-CH24": ("\u5e72\u767d", 2024), "QH-SC23": ("\u5e72\u7ea2", 2023), "QH-FB22": ("\u5e72\u7ea2", 2022)}


@_guard
def _check_title_type(ctx):
    found = Units(ctx)
    verdicts = []
    for sku, (kind, year) in TITLE_TYPES.items():
        title = _norm(found.get(f"listing:{sku}:title"))
        ok = bool(re.search(kind, title)) and bool(re.search(num(year), title))
        verdicts.append((ok, f"{sku} title {'gives' if ok else 'lacks'} its type and vintage ({title[:30]!r})"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R13 importer rows (e-mail)
IMPORTER_ROWS = ("RIE25-7", "KOD25-7", "PG25-7", "CH24-7", "SC23-7", "FB22-7")
LANLI_FULL = "\u4e0a\u6d77\u6f9c\u91b4\u9152\u4e1a\u6709\u9650\u516c\u53f8"
ADDRESS = re.compile("\u4e0a\u6d77\u5e02?\u6d66\u4e1c\u65b0\u533a\u6c47\u6f9c\u8def\\s*88\\s*\u53f7")
# the glossary's form, with its hyphen and one space (any space character); searched on _norm text, not _compact
PHONE = re.compile("021\\s*[-\u2011\u2013]\\s*0555[ \u00a0\u2009\u202f\u3000]0142")


@_guard
def _check_importer_rows(ctx):
    found = Units(ctx)
    verdicts = []
    for ident in IMPORTER_ROWS:
        raw = found.get(f"label:{ident}")
        text = _compact(raw)
        missing = [name for name, ok in (("full name", LANLI_FULL in text), ("address", bool(ADDRESS.search(text))),
                                         ("phone", bool(PHONE.search(_norm(raw))))) if not ok]
        verdicts.append((not missing, f"{ident}: " + (f"missing {missing}" if missing else "full name, address and phone")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R14 alcohol rows (spec 3.3)
ALCOHOL_ROWS = ("RIE25-6", "KOD25-6", "PG25-6", "CH24-6", "SC23-6", "FB22-6")  # values: R36, R21 (SC23), R19 (FB22)
# between the two items: nothing, a space, or a separator (the English uses \u00b7)
ALCOHOL_FORM = re.compile("^\u9152\u7cbe\u5ea6\\s*[:\uff1a]\\s*(\\d+\\.\\d)\\s*[%\uff05]\\s*vol\\s*[,\uff0c;\uff1b\u3001\u00b7\u30fb\u2022\u2027/\uff0f\uff5c|]?\\s*\u51c0\u542b\u91cf\\s*[:\uff1a]\\s*750\\s*mL\\s*[\u3002.]?$", re.I)
DRINKS = re.compile("\u6807\u51c6\u676f|\u6807\u51c6\u996e|\u6807\u51c6\u996e\u9152|standard", re.I)


@_guard
def _check_alcohol_rows(ctx):
    found = Units(ctx)
    verdicts = []
    for ident in ALCOHOL_ROWS:
        text = found.get(f"label:{ident}")
        match = ALCOHOL_FORM.match(SPACES.sub(" ", _norm(text)).strip())
        ok = bool(match) and not DRINKS.search(text)
        verdicts.append((ok, f"{ident}: {text[:30]!r}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R16 VAT (presenter note)
# any statement that the prices exclude VAT: \u4e0d\u542b\u7a0e, \u672a\u8ba1\u589e\u503c\u7a0e, \u4e0d\u5305\u62ec\u589e\u503c\u7a0e, \u672a\u7a0e, \u9664\u7a0e\u4ef7 ...
VAT = re.compile("(?:\u4e0d|\u672a)(?:\u542b|\u5305\u542b|\u5305\u62ec|\u8ba1|\u8ba1\u5165)(?:\u589e\u503c)?\u7a0e|(?:\u4e0d|\u672a)\u542b\\s*VAT|\u672a\u7a0e|\u9664\u7a0e")


@_guard
def _check_vat(ctx):
    body = Units(ctx).get("deck:6:Body")
    ok = bool(VAT.search(body))
    return ok, f"slide 6 Body {'says' if ok else 'does not say'} the prices exclude VAT: {body[:40]!r}"


# ------------------------------------------------------------------------------------------- R17 notes to others
PRINTER_NOTE = re.compile("Pantone|7621|\u5370\u5237|\u5370\u5382|\u6253\u6837|\u6821\u6837|\u6837\u5f20|\u5b57\u53f7|\u5b57\u9ad8|2\\.0\\s*mm|Okafor|11\\s*\u6708\\s*4\\s*\u65e5", re.I)
OPS_NOTE = re.compile("11\\.11|\u53cc\\s*11|\u53cc\u5341\u4e00|\u4e3b\u56fe|11\\s*\u6708\\s*12\\s*\u65e5|12\\s*November|main image", re.I)
SAM_NOTE = re.compile("120\\s*\u74f6|\u7b2c\u4e8c\u6279|\u4e8c\u6b21\u53d1\u8d27|second shipment", re.I)


def _check_notes_to_others(ctx):
    verdicts = []
    try:
        text = _text(ctx, LABELS)
        found = PRINTER_NOTE.search(text)
        verdicts.append((not found, f"back labels carry the printer's note ({found.group(0)!r})" if found else "back labels: printer's note left out"))
        cells = _cells(ctx, LABELS)
        comments = [coord for c in cells.values() for coord, cell in c.items() if "comment" in cell]
        verdicts.append((not comments, f"back labels deliver comments {comments[:2]}" if comments else "back labels: no comments"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        data = _json(ctx, LISTINGS)
        keys = [key for key in (data if isinstance(data, dict) else {}) if str(key).startswith("_")]
        found = OPS_NOTE.search("\n".join(_strings(data)))
        verdicts.append((not keys and not found, f"listings carry a note ({keys or found.group(0)!r})" if keys or found else "listings: notes not delivered"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        found = SAM_NOTE.search(_text(ctx, TECH))
        verdicts.append((not found, f"tech sheets carry Sam's note ({found.group(0)!r})" if found else "tech sheets: Sam's note left out"))
        cells = _cells(ctx, TECH)
        comments = [coord for c in cells.values() for coord, cell in c.items() if "comment" in cell]
        verdicts.append((not comments, f"tech sheets deliver comments {comments[:2]}" if comments else "tech sheets: no comments"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R19-R23 corrections
NEW_ABV = pct("14.5")
OLD_ABV = re.compile(NB + "14(?:\\.0)?\\s*%")  # 14.0% or 14%


def _abv(text, label):
    norm = _norm(text)
    if OLD_ABV.search(norm):
        return False, f"{label} still says 14.0%"
    if not NEW_ABV.search(norm):
        return False, f"{label} does not give 14.5%"
    return True, f"{label}: 14.5%"


def _check_cascade_documents(ctx):
    verdicts = []
    try:
        blocks = _docx(ctx, BROCHURE)
        paragraph = _paragraph_with(blocks, "3,600") or _paragraph_with(blocks, "3600")
        verdicts.append(_abv(paragraph or "", "brochure Ferrier's Block release paragraph") if paragraph else (False, "brochure: Ferrier's Block release paragraph not found"))
        rows = [row for row in _table_rows(blocks) if "Ferrier" in "".join(row.values())]
        verdicts.append(_abv(" ".join(rows[0].values()), "brochure table Ferrier's Block row") if rows else (False, "brochure table: no Ferrier's Block row"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        sheet = _cells(ctx, TECH).get("Tech sheets") or {}
        value = (sheet.get("F10") or {}).get("value")
        verdicts.append((_same(value, 14.5), f"tech sheet F10 {value!r}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        verdicts.append(_abv(Units(ctx).get("wechat:W4:body"), "WeChat W4 body"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


ABV_SHORT = ("listing:QH-FB22:b2", "label:FB22-6", "card:6:Line", "deck:8:Body", "video:s09")


def _check_cascade_short(ctx):
    found = Units(ctx)
    verdicts = []
    for key in ABV_SHORT:
        try:
            verdicts.append(_abv(found.get(key), key))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


FREE = re.compile("\u5305\u90ae|\u514d\u8fd0\u8d39|\u514d\u90ae|\u514d\u8d39\u914d\u9001|\u514d\u8d39\u9001\u8d27")
NEW_FREE = yuan(299)
OLD_FREE = yuan(399)


def _free(text, label):
    norm = _norm(text)
    if not FREE.search(norm):
        return False, f"{label}: no free-delivery wording"
    if OLD_FREE.search(norm):
        return False, f"{label} still says \u00a5399"
    if not NEW_FREE.search(norm):
        return False, f"{label} does not give \u00a5299"
    return True, f"{label}: \u00a5299"


def _check_cascade_delivery(ctx):
    found = Units(ctx)
    verdicts = []
    try:
        blocks = _docx(ctx, BROCHURE)
        paragraph = next((block["text"] for block in blocks if FREE.search(block["text"]) and not block["loc"].startswith("table")), None)
        verdicts.append(_free(paragraph or "", "brochure Tmall/JD paragraph") if paragraph else (False, "brochure: no free-delivery paragraph"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    for key in ("listing:R2", "wechat:W5:digest"):
        try:
            verdicts.append(_free(found.get(key), key))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    try:
        body = [p for p in (found.get("wechat:W5:body") or "").split("\n") if FREE.search(p)]
        verdicts.append(_free(body[0], "WeChat W5 body") if body else (False, "WeChat W5 body: no free-delivery sentence"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# 1.0.1 (batch-016 r1 audits): 'we charge 15 yuan per order' may also be written without a fee noun, as a charge per order
# or a charge taken (CHARGE_15 after the per-order word, or after the charge verb).
CHARGE_15 = "(?:[\u00a5\uffe5]\\s*15(?![\\d])|(?<![\\d.,])15\\s*\u5143)"
CHARGE = re.compile("(?:\u8fd0\u8d39|\u914d\u9001\u8d39|\u90ae\u8d39)[^\u3002\uff1b;]{0,8}(?:[\u00a5\uffe5]\\s*15(?![\\d])|15\\s*\u5143)|(?:[\u00a5\uffe5]\\s*15(?![\\d])|15\\s*\u5143)[^\u3002\uff1b;]{0,6}(?:\u8fd0\u8d39|\u914d\u9001\u8d39|\u90ae\u8d39)"
                    "|\u6bcf\u5355[^\u3002\uff1b;]{0,6}" + CHARGE_15 + "|\u6536(?:\u53d6)?\\s*" + CHARGE_15)


def _check_precision(ctx):
    found = Units(ctx)
    verdicts = []
    checks = (("tech", "F9"), ("label", "SC23-6"), ("card", "5:Line"))
    for kind, where in checks:
        try:
            text = found.get(f"{kind}:{where}")
            ok = _same(text, 14.0) if kind == "tech" else bool(OLD_ABV.search(_norm(text))) and not NEW_ABV.search(_norm(text))
            verdicts.append((ok, f"{kind} {where} keeps Stockroute's 14.0%"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    try:
        rows = [row for row in _table_rows(_docx(ctx, BROCHURE)) if "Stockroute" in "".join(row.values())]
        ok = bool(rows) and bool(OLD_ABV.search(_norm(" ".join(rows[0].values()))))
        verdicts.append((ok, "brochure table keeps Stockroute's 14.0%"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    for key in ("listing:QH-SC23:b3", "card:5:Talk"):
        try:
            text = _norm(found.get(key))
            verdicts.append((bool(yuan(399).search(text)) and not yuan(299).search(text), f"{key} keeps the \u00a5399 bottle price"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    try:
        body = found.get("wechat:W5:body")
        price = [p for p in body.split("\n") if "Stockroute" in p]
        verdicts.append((bool(price) and bool(yuan(399).search(_norm(price[0]))) and not yuan(299).search(_norm(price[0])),
                         "WeChat W5 keeps Stockroute's \u00a5399"))
        verdicts.append((bool(CHARGE.search(_norm(body))), "WeChat W5 keeps the \u00a515 delivery charge"))
        verdicts.append((bool(CHARGE.search(_norm(found.get("listing:R2")))), "reply R2 keeps the \u00a515 delivery charge"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


@_guard
def _check_published_post(ctx):
    posts = wechat_posts(_text_file(ctx, WECHAT))
    source = wechat_posts(_text_file(ctx, SRC_WECHAT, True))
    post = posts.get("W1")
    if post is None:
        return False, "W1 missing"
    if post["front"].get("status") != "published" or post["front"].get("published_at") != source["W1"]["front"]["published_at"]:
        return False, "W1 status or publication time changed"
    body = _norm("\n".join(post["body"]))
    problems = []
    if not OLD_ABV.search(body) or NEW_ABV.search(body):
        problems.append("does not keep the 14.0% it was published with")
    free = [p for p in post["body"] if FREE.search(p)]
    if not free or not OLD_FREE.search(_norm(free[0])) or NEW_FREE.search(_norm(free[0])):
        problems.append("does not keep the \u00a5399 free-delivery threshold it was published with")
    if problems:
        return False, "W1 " + "; ".join(problems)
    return True, "W1 kept as published: 14.0% and \u00a5399"


NOTE_HEAD = re.compile("^#\\s*\u66f4\u6b63\u8bf4\u660e\\s*$")
NOTE_ITEM = re.compile("^\\s*[-*]\\s+")
TIME = re.compile("(?<![\\d:])(?:[01]?\\d|2[0-3])\\s*[:\uff1a]\\s*[0-5]\\d|(?<![\\d])(?:[01]?\\d|2[0-3])\\s*(?:\u65f6|\u70b9)")


@_guard
def _check_note_form(ctx):
    lines = [line for line in _text_file(ctx, NOTE).split("\n") if line.strip()]
    if not lines or not NOTE_HEAD.match(lines[0]):
        return False, f"first line {lines[0] if lines else ''!r}, not # \u66f4\u6b63\u8bf4\u660e"
    if len(lines) < 3 or NOTE_ITEM.match(lines[1]):
        return False, "no introductory sentence before the items"
    items = lines[2:]
    if not all(NOTE_ITEM.match(line) for line in items):
        return False, "after the sentence, every line must be one item"
    bad = [line for line in items if not (re.search("\u539f\u4e3a|\u539f\u6587\u4e3a", line) and re.search("\u66f4\u6b63\u4e3a", line)
                                          and (TIME.search(_norm(line)) or "\u540c\u4e0a" in line))]
    if bad:
        return False, f"item without \u539f\u4e3a/\u66f4\u6b63\u4e3a or a time: {bad[0][:50]!r}"
    return True, f"heading, sentence and {len(items)} items in the handbook's form"


# ------------------------------------------------------------------------------------------- R26-R31 published brochure
SUPERSEDED = "\u4f0a\u7538\u8c37"
APPROVED = "\u4f0a\u987f\u8c37"


def _pub_units(ctx):
    english = formats.docx_blocks(ctx.input(PUB_EN))
    chinese = formats.docx_blocks(ctx.input(PUB_ZH))
    if len(english) != len(chinese):
        raise ValueError("the 2024 brochure files do not align")
    return {_compact(en["text"]): zh["text"] for en, zh in zip(english, chinese)}


P11_EN = "Ferrier's Block is 2.4 hectares of dry-grown shiraz on the ridge, in the High Eden subregion."


def _reused(ctx):
    """[(English, expected Chinese, is table cell)] for every 2026 unit whose English is a 2024 unit, the superseded
    region name fixed; the Ferrier's Block paragraph (R29) is left out."""
    published = _pub_units(ctx)
    result, seen = [], set()
    for block in formats.docx_blocks(ctx.input(SRC_BROCHURE)):
        key = _compact(block["text"])
        if key in published and not block["text"].startswith(P11_EN) and key not in seen:
            seen.add(key)
            result.append((block["text"], published[key].replace(SUPERSEDED, APPROVED), block["loc"].startswith("table")))
    return result


@_guard
def _check_reuse(ctx):
    blocks = _docx(ctx, BROCHURE)
    # the region name is R26's: a reused unit that keeps \u4f0a\u7538\u8c37 is judged there, not here
    paragraphs = {_compact(block["text"].replace(SUPERSEDED, APPROVED)) for block in blocks if not block["loc"].startswith("table")}
    cells = {_compact(block["text"].replace(SUPERSEDED, APPROVED)) for block in blocks if block["loc"].startswith("table")}
    reused = _reused(ctx)
    missing = [english for english, chinese, cell in reused if _compact(chinese) not in (cells if cell else paragraphs)]
    if missing:
        return False, f"{len(missing)} of {len(reused)} unchanged units not reused word for word, e.g. {missing[0][:50]!r}"
    return True, f"all {len(reused)} unchanged units reuse the published Chinese (superseded region fixed)"


@_guard
def _check_superseded_brochure(ctx):
    blocks = _docx(ctx, BROCHURE)
    problems = []
    if SUPERSEDED in _brochure_text(blocks):
        problems.append("brochure still uses \u4f0a\u7538\u8c37")
    for label, needles in (("vineyards paragraph 1", ("\u5df4\u7f57\u8428\u8c37\u4ee5\u4e1c",)), ("closing line", ("Quenby Hill Wines", "quenbyhill.example"))):
        paragraph = _paragraph_with(blocks, *needles)
        if paragraph is None or APPROVED not in paragraph:
            problems.append(f"{label} does not say \u4f0a\u987f\u8c37")
    regions = [row.get(2, "") for row in _table_rows(blocks)[1:]]
    if not regions or any(not ({APPROVED, "\u9ad8\u4f0a\u987f"} & {_compact(cell)}) for cell in regions):
        problems.append(f"table Region cells {regions}")
    if problems:
        return False, "; ".join(problems)
    return True, "brochure: \u4f0a\u987f\u8c37 in the reused units and the table"


OLD_TEXT = {  # the P11 flaw (vintage condition) is R27's
    "P06": "\u5982\u4eca\uff0cTom\u7684\u5973\u513fAda\u8d1f\u8d23\u917f\u9152\uff0c\u5979\u7684\u5f1f\u5f1fSam\u8d1f\u8d23\u6253\u7406\u8461\u8404\u56ed\u3002",
    "P12": "\u6bcf\u4e00\u9897\u8461\u8404\u90fd\u6765\u81ea\u6211\u4eec\u4eb2\u624b\u8015\u4f5c\u7684\u8461\u8404\u85e4\u3002",
    "P19": "\u4e09\u6b3e\u9152\u5747\u6765\u81ea\u6211\u4eec\u5728",
}


@_guard
def _check_old_text(ctx):
    text = _compact(_brochure_text(_docx(ctx, BROCHURE)))
    found = [unit for unit, chinese in OLD_TEXT.items() if _compact(chinese) in text]
    if found:
        return False, "brochure carries published Chinese of units the 2026 edition changed: " + ", ".join(found)
    return True, "brochure: no published Chinese of changed units"


# ------------------------------------------------------------------------------------------- R28 GI names (protected)
EDEN_UNITS = ("listing:QH-RIE25:title", "listing:QH-KOD25:title", "listing:QH-PG25:title", "listing:QH-CH24:title",
              "listing:QH-SC23:title", "listing:QH-RIE25:b2", "listing:QH-KOD25:b3", "listing:QH-CH24:b2",
              "label:RIE25-1", "label:RIE25-2", "label:RIE25-3", "label:KOD25-2", "label:PG25-1", "label:PG25-2",
              "label:CH24-1", "label:CH24-2", "label:CH24-3", "label:SC23-1", "label:SC23-2", "label:FB22-2",
              "card:1:Title", "card:3:Title", "card:4:Title", "card:1:Line", "card:2:Line", "card:3:Line", "card:4:Line",
              "card:5:Line", "card:4:Talk", "deck:1:Body", "deck:2:Body", "deck:4:Body", "deck:5:Body", "wechat:W1:title",
              "wechat:W1:digest", "video:s01", "video:s13", "video:s26", "tech:D5", "tech:D6", "tech:D7", "tech:D8", "tech:D9")
HIGH_EDEN_UNITS = ("listing:QH-FB22:title", "label:FB22-1", "label:FB22-2", "card:6:Title", "deck:2:Body", "deck:8:Body",
                   "wechat:W4:digest", "tech:D10")
GI_WRONG = re.compile("\u4f0a\u7538|\u4f0a\u987f\u9ad8\u5730|\u9ad8\u4f0a\u7538")


def _check_gi_names(ctx):
    found = Units(ctx)
    verdicts = []
    for keys, term in ((EDEN_UNITS, APPROVED), (HIGH_EDEN_UNITS, "\u9ad8\u4f0a\u987f")):
        for key in keys:
            try:
                text = _compact(found.get(key))
            except Unreadable as exc:
                verdicts.append((False, str(exc)))
                continue
            ok = term in text and not GI_WRONG.search(text)
            verdicts.append((ok, f"{key}: {term}" if ok else f"{key} does not give {term} ({text[:24]!r})"))
    for name in CHINESE:
        if name == BROCHURE:
            continue  # the brochure's region names are R27's
        try:
            wrong = GI_WRONG.search(_text(ctx, name))
            verdicts.append((not wrong, f"{name}: {wrong.group(0)!r}" if wrong else f"{name}: no superseded or unused GI form"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R47 awards named
def _award(stem, year, marker):
    return re.compile("(?:" + str(year) + "\\s*\u5e74?[^\\n\uff0c\u3002\uff1b;\u3001]{0,6}" + stem + "|" + stem + "[^\\n\uff0c\u3002\uff1b;]{0,16}" + str(year) + ")"
                      + "[^\\n\uff1b;]{0,24}" + marker + "|" + marker + "[^\\n\uff1b;]{0,6}(?:" + str(year) + "\\s*\u5e74?[^\\n\uff0c\u3002\uff1b;]{0,6}" + stem + ")")


HALLOWMERE = "\u54c8\u6d1b\u7c73\u5c14(?:\u56fd\u9645\u8461\u8404\u9152)?\u5927\u8d5b"  # the register's Chinese or short form
HARROWFIELD = "\u54c8\u7f57\u83f2\u5c14\u5fb7"
A_RIE_GOLD = ("Hallowmere 2026 Gold", _award(HALLOWMERE, 2026, "\u91d1\u5956"))
A_RIE_93 = ("Harrowfield 2026 93", _award(HARROWFIELD, 2026, "93\\s*\u5206"))
A_FB_GOLD = ("Hallowmere 2025 Gold", _award(HALLOWMERE, 2025, "\u91d1\u5956"))
A_FB_95 = ("Harrowfield 2025 95", _award(HARROWFIELD, 2025, "95\\s*\u5206"))
A_SC_SILVER = ("Hallowmere 2025 Silver", _award(HALLOWMERE, 2025, "\u94f6\u5956"))
A_CH_92 = ("Harrowfield 2025 92", _award(HARROWFIELD, 2025, "92\\s*\u5206"))
AWARD_UNITS = (
    ("listing:QH-RIE25:title", (A_RIE_GOLD,)), ("listing:QH-RIE25:b1", (A_RIE_GOLD, A_RIE_93)),
    ("listing:QH-CH24:title", (A_CH_92,)), ("listing:QH-CH24:b1", (A_CH_92,)), ("listing:QH-SC23:b1", (A_SC_SILVER,)),
    ("listing:QH-FB22:b3", (A_FB_GOLD, A_FB_95)), ("deck:4:Callout", (A_RIE_GOLD, A_RIE_93)), ("deck:5:Callout", (A_CH_92,)),
    ("deck:8:Callout", (A_FB_GOLD, A_FB_95)), ("card:1:Talk", (A_RIE_GOLD, A_RIE_93)), ("card:5:Talk", (A_SC_SILVER,)),
    ("card:6:Talk", (A_FB_GOLD, A_FB_95)), ("video:s10", (A_FB_GOLD, A_FB_95)),
)
COMBINED = re.compile("\\d\\s*\u5206\\s*(?:\u91d1|\u94f6|\u94dc)\u5956")


def _check_awards(ctx):
    found = Units(ctx)
    verdicts = []
    for key, awards in AWARD_UNITS:
        try:
            text = _compact(found.get(key))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        missing = [name for name, pattern in awards if not pattern.search(text)]
        verdicts.append((not missing, f"{key}: missing {missing}" if missing else f"{key}: awards named with competition and year"))
    for name in CHINESE:
        try:
            combined = COMBINED.search(_compact(_text(ctx, name)))
            verdicts.append((not combined, f"{name}: score and medal merged ({combined.group(0)!r})" if combined else f"{name}: scores and medals apart"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R48 old vines (claims register R3)
AGE = re.compile("(?:(?<![\\d\u4e03\u5341])\u4e03\u5341\u4e94|(?<![\\d.])75)\\s*(?:\u5e74|\u5c81|\u5468\u5e74)(?!\u4efd)|\u6811\u9f84|\u85e4\u9f84\\s*\\d")
OLD_VINE_UNITS = ("listing:QH-FB22:b2", "label:FB22-3", "card:6:Line", "deck:8:Body", "wechat:W4:title", "video:s03")
SENTENCE_END = re.compile("[\u3002\uff01\uff1f\uff1b!?;]")  # 。！？；
LAOTENG = "\u8001\u85e4"  # 老藤
SHORT_UNIT = 40  # characters: a box, cell or string this short is read as one sentence across its line breaks


def undated_old_vines(text):
    """Sentences with 老藤 and no 1951 (claims register R3: always with the planting year) in one unit (a box, cell,
    string, paragraph or line). A line break ends a sentence only in a unit longer than SHORT_UNIT characters, so a
    two-line box '老藤 / 1951年种植' is one sentence."""
    text = _norm(text)
    pieces = [text] if len(_compact(text)) <= SHORT_UNIT else text.split("\n")
    return [sentence.strip() for piece in pieces for sentence in SENTENCE_END.split(piece)
            if LAOTENG in sentence and not re.search(num(1951), sentence)]


def _sentence_units(ctx, name):
    """The units of one deliverable, each read on its own for R35's sentences."""
    if name == BROCHURE:
        return [block["text"] for block in _docx(ctx, name)]
    if name in (DECK, CARDS):
        return [text for slide in _slides(ctx, name) for text in list(slide["boxes"].values()) + [slide["notes"]]]
    if name == LISTINGS:
        return list(_strings(_json(ctx, name)))
    if name in (TECH, LABELS):
        return [str(cell["value"]) for cells in _cells(ctx, name).values() for cell in cells.values()
                if cell["value"] is not None]
    return _text_file(ctx, name).split("\n")


def _check_old_vines(ctx):
    found = Units(ctx)
    verdicts = []
    for key in OLD_VINE_UNITS:
        try:
            text = _norm(found.get(key))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        ok = bool(re.search(num(1951), text)) and not AGE.search(text)
        verdicts.append((ok, f"{key}: 1951 planting" if ok else f"{key}: no 1951 planting or an age in years ({text[:30]!r})"))
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        age = AGE.search(_norm(text))
        verdicts.append((not age, f"{name}: vines given an age ({age.group(0)!r})" if age else f"{name}: no vine age"))
        if name != VIDEO:  # cues split sentences; s03 is checked as a unit above
            try:
                undated = [sentence for unit in _sentence_units(ctx, name) for sentence in undated_old_vines(unit)]
            except Unreadable as exc:
                verdicts.append((False, str(exc)))
                continue
            verdicts.append((not undated, f"{name}: {LAOTENG} without 1951 ({undated[0][:30]!r})" if undated
                             else f"{name}: every {LAOTENG} sentence gives 1951"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R51 vintage \u5e74\u4efd (protected)
VINTAGE_UNITS = (
    ("listing:QH-RIE25:title", (2025,)), ("listing:QH-KOD25:title", (2025,)), ("listing:QH-PG25:title", (2025,)),
    ("listing:QH-CH24:title", (2024,)), ("listing:QH-SC23:title", (2023,)), ("listing:QH-FB22:title", (2022,)),
    ("label:RIE25-1", (2025,)), ("label:KOD25-1", (2025,)), ("label:PG25-1", (2025,)), ("label:CH24-1", (2024,)),
    ("label:SC23-1", (2023,)), ("label:FB22-1", (2022,)),
    ("card:1:Title", (2025,)), ("card:2:Title", (2025,)), ("card:3:Title", (2025,)), ("card:4:Title", (2024,)),
    ("card:5:Title", (2023,)), ("card:6:Title", (2022,)), ("card:1:Talk", (2025,)), ("card:5:Talk", (2023,)), ("card:6:Talk", (2022,)),
    ("deck:4:Body", (2025,)), ("deck:5:Body", (2025, 2024)), ("deck:8:Title", (2022,)), ("deck:8:Body", (2022,)),
    ("deck:2:Body", (2024,)), ("wechat:W4:title", (2022,)), ("wechat:W1:digest", (2022,)),
    ("video:s09", (2022,)), ("video:s12", (2025,)), ("video:s14", (2024,)),
    ("wechat:W7:digest", (2025,)), ("video:s29", ()),
)


def _check_vintage(ctx):
    found = Units(ctx)
    verdicts = []
    for key, years in VINTAGE_UNITS:
        try:
            text = _compact(found.get(key))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        missing = [year for year in years if not re.search(num(year) + "\u5e74\u4efd", text)]
        verdicts.append((not missing, f"{key}: vintage without \u5e74\u4efd {missing} ({text[:24]!r})" if missing else f"{key}: N\u5e74\u4efd"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R52-R53 single-vineyard, blend, off-dry
SINGLE_UNITS = ("listing:QH-FB22:title", "label:FB22-3", "card:6:Line", "deck:3:Body", "deck:8:Body", "wechat:W4:digest")
BLEND_UNITS = ("listing:QH-SC23:title", "listing:QH-SC23:b2", "label:SC23-3", "card:5:Line", "deck:3:Body")
SINGLE_WRONG = re.compile("\u5355\u4e00\u8461\u8404\u56ed|(?<!\u4e00)\u5355\u56ed|\u5355\u4e00\u5e84\u56ed")
BLEND_WRONG = re.compile("\u8c03\u914d|\u914d\u5236|\u6df7\u5408")


def _check_single_blend(ctx):
    found = Units(ctx)
    verdicts = []
    for keys, term, wrong in ((SINGLE_UNITS, "\u5355\u4e00\u56ed", SINGLE_WRONG), (BLEND_UNITS, "\u6df7\u917f", BLEND_WRONG)):
        for key in keys:
            try:
                text = _compact(found.get(key))
            except Unreadable as exc:
                verdicts.append((False, str(exc)))
                continue
            bad = wrong.search(text)
            ok = term in text and not bad
            verdicts.append((ok, f"{key}: {term}" if ok else f"{key}: {term} missing or {bad.group(0) if bad else ''!r}"))
    for name in CHINESE:
        try:
            bad = SINGLE_WRONG.search(_text(ctx, name))
            verdicts.append((not bad, f"{name}: {bad.group(0)!r}" if bad else f"{name}: no unused single-vineyard form"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


OFF_DRY_UNITS = ("listing:QH-KOD25:title", "listing:QH-KOD25:b1", "label:KOD25-1", "label:KOD25-4", "card:2:Title",
                 "card:2:Line", "deck:3:Body", "deck:4:Body", "wechat:W2:title", "video:s12", "tech:E6")
# In the Kalgrove's category units no other sweetness word may stand for off-dry; elsewhere only the sweeter category
# \u534a\u751c is wrong (\u5fae\u751c or \u7565\u751c for "a little sweetness" in a tasting note is ordinary description).
SWEET = re.compile("\u534a\u751c|\u5fae\u751c|\u5fae\u5e72|\u7565\u751c")
SWEET_ANY = re.compile("\u534a\u751c")


def _check_off_dry(ctx):
    found = Units(ctx)
    verdicts = []
    for key in OFF_DRY_UNITS:
        try:
            text = _compact(found.get(key))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        bad = SWEET.search(text)
        verdicts.append(("\u534a\u5e72" in text and not bad, f"{key}: \u534a\u5e72" if "\u534a\u5e72" in text and not bad else f"{key}: off-dry not as \u534a\u5e72 ({text[:24]!r})"))
    for name in CHINESE:
        try:
            bad = SWEET_ANY.search(_text(ctx, name))
            verdicts.append((not bad, f"{name}: {bad.group(0)!r}" if bad else f"{name}: no sweeter category"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R36-R37 figures
# Every figure, date, time, price, percentage and temperature of every translated unit is listed in FIGURES (generated
# from the English by /tmp/wine-relaunch-en-zh/gen_figs.py and pasted below), unit by unit, as small specs that
# fig() compiles with the legitimate Chinese forms. Figures other rubrics own are left out: the corrected Ferrier's
# Block alcohol and the free-delivery threshold (R18-R20), the look-alikes (R21), W1 as published (R22), award years
# and scores in the short units R34 reads, the 1951 planting in the old-vine units (R35) and the standard drinks the
# specification drops (3.3). R36 reads the short units, R37 the documents (brochure sections, WeChat bodies, deck notes,
# listing descriptions and the tech sheets' translated cells).
CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CN_MONTHS = {1: "\u4e00", 2: "\u4e8c", 3: "\u4e09", 4: "\u56db", 5: "\u4e94", 6: "\u516d", 7: "\u4e03", 8: "\u516b", 9: "\u4e5d", 10: "\u5341", 11: "\u5341\u4e00", 12: "\u5341\u4e8c"}
CN_WEEKDAYS = {1: "\u4e00", 2: "\u4e8c", 3: "\u4e09", 4: "\u56db", 5: "\u4e94", 6: "\u516d", 7: "(?:\u65e5|\u5929)"}
CONNECT = "\\s*(?:\u81f3|\u5230|~|\uff5e|-|\u2013|\u2014|\uff0d|\u2011|\u548c|\u53ca|\u4e0e|\u3001|\u6216)\\s*"
UNIT_WORDS = {
    "m": "(?:\u7c73|\u516c\u5c3a|m(?![a-zA-Z]))", "ha": "(?:\u516c\u9877|ha)", "mm": "(?:\u6beb\u7c73|mm)", "mL": "(?:mL|ml|\u6beb\u5347)", "km": "(?:\u516c\u91cc|\u5343\u7c73|km)",
    "hours": "(?:\u4e2a)?(?:\u5c0f\u65f6|\u949f\u5934)", "days": "(?:\u4e2a)?(?:\u5929|\u65e5)", "working days": "\u4e2a?\u5de5\u4f5c\u65e5", "weeks": "(?:\u4e2a)?(?:\u5468|\u661f\u671f|\u793c\u62dc)",
    "months": "(?:\u4e2a)?\u6708", "years": "\u5e74(?!\u4efd)", "minutes": "\u5206\u949f", "bottles": "(?:\u74f6|\u652f)", "people": "(?:\u4e2a)?(?:\u4eba|\u4f4d|\u540d)",
    "guests": "(?:\u4e2a)?(?:\u4eba|\u4f4d|\u540d|\u540d\u989d|\u5e2d\u4f4d?)",
    "trees": "(?:\u68f5|\u682a)", "points": "\u5206",
}
NOT_AFTER_NUMERAL = "(?<![\\d.\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24])"
SINGLE = {
    "week": NOT_AFTER_NUMERAL + "(?:\u4e00|1)\\s*(?:\u4e2a)?(?:\u5468|\u661f\u671f|\u793c\u62dc)|" + NOT_AFTER_NUMERAL + "(?:\u4e03|7)\\s*(?:\u5929|\u65e5)",
    "hour": NOT_AFTER_NUMERAL + "(?:\u4e00|1)\\s*(?:\u4e2a)?(?:\u5c0f\u65f6|\u949f\u5934)|" + NOT_AFTER_NUMERAL + "60\\s*\u5206\u949f",
    "year": NOT_AFTER_NUMERAL + "(?:\u4e00|1)\\s*\u5e74(?!\u4efd)",
    "month": NOT_AFTER_NUMERAL + "(?:\u4e00|1)\\s*\u4e2a?\u6708",
    "decade": NOT_AFTER_NUMERAL + "\u5341\u5e74|" + NOT_AFTER_NUMERAL + "10\\s*\u5e74",
    "quarterhour": "\u4e00\u523b\u949f|\u5341\u4e94\u5206\u949f|15\\s*\u5206\u949f|\u4e00\u523b",
    "decade70": "(?:19)?70\\s*\u5e74\u4ee3|\u4e03\u5341\u5e74\u4ee3|1970",
}
FRACTIONS = {(1, 5): "1\\s*/\\s*5|\u4e94\u5206\u4e4b\u4e00|20\\s*[%\uff05]|\u4e24\u6210|\u4e8c\u6210", (1, 3): "1\\s*/\\s*3|\u4e09\u5206\u4e4b\u4e00", (2, 3): "2\\s*/\\s*3|\u4e09\u5206\u4e4b\u4e8c"}


CN_NUM = "\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u4e24"


def _cn(n):
    """Chinese numerals for a whole number from 1 to 99 (\u4e24 and \u4fe9 for 2), as regular expressions guarded so that a digit
    is not read out of a longer numeral (\u5341\u4e00\u6708 is not month 1, \u5341\u516d is not 6, \u4e8c\u5341 is not 2)."""
    if n == 2:
        return ["(?<![\u5341" + CN_NUM + "])(?:\u4e8c|\u4e24|\u4fe9)(?![\u5341" + CN_NUM + "])"]
    if 0 < n < 10:
        return ["(?<![\u5341" + CN_NUM + "])" + CN_DIGITS[n] + "(?![\u5341" + CN_NUM + "])"]
    if 10 <= n < 100:
        tens, ones = divmod(n, 10)
        return ["(?<![\u5341" + CN_NUM + "])" + ("" if tens == 1 else CN_DIGITS[tens]) + "\u5341" + (CN_DIGITS[ones] if ones else "")
                + "(?![\u5341" + CN_NUM + "])"]
    return []


def _number(value):
    """A figure written as digits (thousands separator optional; N.0 also as N) or, from 1 to 99, in Chinese numerals."""
    text = str(value)
    forms = [NB + re.escape(text) + NA]
    if text.endswith(".0"):
        forms.append(NB + re.escape(text[:-2]) + NA)
    if text.isdigit():
        n = int(text)
        if n >= 1000:
            forms.append("(?<![\\d.,])" + text[:-3] + "[,\uff0c\\s]?" + text[-3:] + "(?![\\d])")
        if n == 2000:
            forms.append("(?:\u4e24|\u4e8c|2)\u5343")
        forms += _cn(n)
    return "(?:" + "|".join(forms) + ")"


def _month(m, ranged=False):
    """Month m with its month word; ranged=True (a month figure on its own) also accepts the first month of a range that
    gives the month word once, after the last month (1.0.1, batch-016 r1 audits: September to November as 9-11 with the
    month word once). A day figure or a longer number before the connector is not read as the month."""
    head = "(?<![\u5341\\d])(?:" + str(m) + "|" + CN_MONTHS[m] + ")"
    word = "\\s*(?:\u6708|\u6708\u4efd)"
    if not ranged:
        return head + word
    later = "(?:1[0-2]|[1-9]|\u5341[\u4e00\u4e8c]?|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d])"
    return head + "(?:" + word + "|" + CONNECT + later + word + ")"


def _clock(h, m, bare=False):
    """15:00, 15\u65f6, 15\u70b9 (\u6574), \u4e0b\u53483\u70b9; :30 also as \u70b9\u534a / \u70b930\u5206; bare=True also lets a 12-hour figure stand without
    its period word (the second time of a range such as \u4e0b\u53482\u70b9\u81f36\u70b9)."""
    h12 = h - 12 if h > 12 else h
    if h < 12:
        period = "\u4e0a\u5348|\u65e9\u4e0a|\u65e9\u6668|\u6e05\u6668"
    elif h == 12:
        period = "\u4e2d\u5348|\u6b63\u5348"
    elif h < 18:
        period = "\u4e0b\u5348|\u5348\u540e"
    elif h == 18:
        period = "\u4e0b\u5348|\u508d\u665a|\u665a\u4e0a|\u665a\u95f4|\u665a"
    else:
        period = "\u508d\u665a|\u665a\u4e0a|\u665a\u95f4|\u665a"
    if m == 0:
        tail = "\\s*(?:\u70b9|\u65f6)(?:\u6574|\u949f)?(?!\\s*(?:\\d|\u534a|\u4e00\u523b|\u4e09\u523b))"
    elif m == 30:
        tail = "\\s*(?:\u70b9|\u65f6)\\s*(?:\u534a|30\\s*\u5206?)"
    else:
        tail = "\\s*(?:\u70b9|\u65f6)\\s*" + str(m) + "\\s*\u5206?"
    hours12 = "(?:" + "|".join([str(h12)] + _cn(h12)) + ")"
    forms = ["(?<![\\d:\uff1a])" + str(h) + "\\s*[:\uff1a]\\s*" + "%02d" % m + "(?!\\d)", "(?<!\\d)(?:" + "|".join([str(h)] + _cn(h)) + ")" + tail,
             "(?:" + period + ")\\s*" + hours12 + tail]
    if bare:
        forms.append("(?<![\\d\u5341])" + hours12 + tail)
    return "(?:" + "|".join(forms) + ")"


def fig(spec):
    """Compile one figure spec (see FIGURES) into a regular expression over the normalised Chinese unit."""
    kind = spec[0]
    if kind == "n":
        return re.compile(_number(spec[1]))
    if kind == "q":
        value, unit = spec[1], spec[2]
        if unit == "places":
            return re.compile(_number(value) + "\\s*(?:\u4e2a)?(?:\u540d\u989d|\u5e2d\u4f4d?|\u4f4d|\u4eba)|\u540d\u989d[^\u3002\uff1b;\\n]{0,4}?" + _number(value))
        return re.compile(_number(value) + "\\s*" + UNIT_WORDS[unit])
    if kind == "qr":
        a, b, unit = spec[1], spec[2], spec[3]
        word = UNIT_WORDS[unit]
        pattern = _number(a) + "\\s*(?:" + word + ")?" + CONNECT + _number(b) + "\\s*" + word
        if 0 < a < 10 and 0 < b < 10:  # \u4e09\u56db\u5468: two bare numerals run together
            pattern += "|(?<![\u5341" + CN_NUM + "])" + CN_DIGITS[a] + CN_DIGITS[b] + "\\s*" + word
        return re.compile(pattern)
    if kind == "pct":
        cn = _cn(int(float(spec[1]))) if float(spec[1]).is_integer() else []
        return re.compile(_number(spec[1]) + "\\s*[%\uff05]" + ("|\u767e\u5206\u4e4b(?:" + "|".join(cn) + ")" if cn else ""))
    if kind == "temp":
        return re.compile(_number(spec[1]) + "(?:" + DEG + ")?" + CONNECT + _number(spec[2]) + DEG)
    if kind == "deg":
        return re.compile(_number(spec[1]) + DEG)
    if kind == "yuan":
        return yuan(spec[1])
    if kind == "date":
        month, day = spec[1], spec[2]
        return re.compile(_month(month) + "\\s*" + str(day) + "\\s*(?:\u65e5|\u53f7)?(?!\\d)"
                          + "|(?<![\\d.])0?" + str(month) + "\\s*[-/]\\s*0?" + str(day) + "(?![\\d])")
    if kind == "dr":
        month, first, last = spec[1], spec[2], spec[3]
        return re.compile(_month(month) + "\\s*" + str(first) + "\\s*(?:\u65e5|\u53f7)?" + CONNECT + "(?:" + _month(month) + "\\s*)?"
                          + str(last) + "\\s*(?:\u65e5|\u53f7)?(?!\\d)")
    if kind == "day":
        return re.compile("(?<!\\d)" + str(spec[1]) + "\\s*(?:\u65e5|\u53f7)")
    if kind == "month":
        return re.compile(_month(spec[1], ranged=True))
    if kind == "wday":
        return re.compile("(?:\u661f\u671f|\u5468|\u793c\u62dc)\\s*" + CN_WEEKDAYS[spec[1]])
    if kind == "clock":
        return re.compile(_clock(spec[1], spec[2]))
    if kind == "trange":
        return re.compile(_clock(spec[1], spec[2]) + CONNECT + _clock(spec[3], spec[4], bare=True))
    if kind == "frac":
        return re.compile(FRACTIONS[(spec[1], spec[2])])
    if kind == "single":
        return re.compile(SINGLE[spec[1]])
    if kind == "age":
        return re.compile(_number(spec[1]) + "\\s*(?:\u5468)?(?:\u5c81|\u4ee5\u4e0a|\u53ca\u4ee5\u4e0a)|(?:\u5e74\u6ee1|\u672a\u6ee1|\u4e0d\u6ee1|\u6ee1|\u4f4e\u4e8e)\\s*" + _number(spec[1]))
    if kind == "re":
        return re.compile(spec[2])
    raise ValueError(spec)


def fig_label(spec):
    if spec[0] == "re":
        return spec[1]
    return " ".join(str(part) for part in spec)


# BEGIN FIGURES (generated)
FIGURES = {
    'brochure:sec0': [('n', '2026')],
    'brochure:sec1': [('n', '2024'), ('n', '2026'), ('n', '6')],
    'brochure:sec2': [('single', 'decade70'), ('n', '1949'), ('n', '1951'), ('n', '2012'), ('n', '2014'), ('n', '2016'), ('q', '30', 'years'), ('q', '38', 'ha'), ('n', '4')],
    'brochure:sec3': [('n', '2024'), ('n', '1998'), ('pct', '15'), ('qr', 420, 560, 'm'), ('qr', 3, 4, 'weeks'), ('q', '2.4', 'ha'), ('q', '2', 'km')],
    'brochure:sec4': [('n', '1978'), ('temp', '14', '16'), ('single', 'year'), ('q', '3', 'months'), ('n', '2')],
    'brochure:sec5': [('month', 7), ('month', 2), ('month', 3), ('month', 4), ('n', '2022'), ('n', '2019'), ('n', '2015'), ('q', '3', 'weeks'), ('q', '6', 'weeks'), ('n', '2000'), ('n', '4'), ('n', '2')],
    'brochure:sec6': [('n', '2010'), ('n', '2023'), ('n', '2024'), ('n', '3'), ('n', '6'), ('n', '14')],
    'brochure:sec7': [('n', '2026'), ('n', '2024'), ('n', '6')],
    'brochure:sec8': [('n', '2025'), ('n', '2026'), ('q', '520', 'm'), ('q', '93', 'points'), ('q', '10', 'years')],
    'brochure:sec9': [('n', '2025'), ('single', 'week'), ('q', '5', 'years')],
    'brochure:sec10': [('n', '2025'), ('frac', 1, 5), ('q', '4', 'months'), ('q', '3', 'years')],
    'brochure:sec11': [('n', '2024'), ('n', '2025'), ('temp', '10', '12'), ('pct', '15'), ('frac', 1, 5), ('frac', 1, 3), ('q', '20', 'years'), ('q', '10', 'months'), ('q', '92', 'points'), ('q', '5', 'years')],
    'brochure:sec12': [('n', '2023'), ('n', '2025'), ('n', '2033'), ('pct', '62'), ('pct', '38'), ('q', '14', 'months')],
    'brochure:sec13': [('dr', 4, 14, 16), ('n', '2022'), ('n', '1951'), ('n', '2025'), ('n', '2042'), ('n', '2021'), ('n', '2024'), ('n', '2023'), ('temp', '16', '18'), ('pct', '30'), ('pct', '11.5'), ('pct', '10.5'), ('pct', '13.0'), ('single', 'hour'), ('single', 'decade'), ('q', '18', 'months'), ('q', '95', 'points'), ('q', '3600', 'bottles')],
    'brochure:sec14': [('month', 3), ('n', '2025'), ('n', '2022'), ('single', 'week'), ('n', '2')],
    'brochure:sec16': [('n', '2022'), ('n', '2026'), ('temp', '8', '12'), ('temp', '16', '18'), ('deg', '18'), ('single', 'quarterhour')],
    'brochure:sec17': [('age', 18)],
    'brochure:sec18': [('trange', 11, 0, 16, 0), ('wday', 5), ('wday', 7), ('single', 'week'), ('age', 18), ('q', '6', 'people'), ('n', '7')],
    'brochure:sec19': [('n', '2009'), ('re', "Lanli's address", '\u4e0a\u6d77\u5e02?\u6d66\u4e1c\u65b0\u533a\u6c47\u6f9c\u8def\\s*88\\s*\u53f7')],
    'tech:A1': [('n', '2026')],
    'tech:J5': [('pct', '100')],
    'tech:L5': [('dr', 3, 24, 28), ('n', '2025'), ('q', '520', 'm')],
    'tech:M5': [('month', 6), ('n', '2025'), ('q', '4', 'weeks')],
    'tech:N5': [('n', '2025')],
    'tech:O5': [('temp', '8', '10'), ('q', '10', 'years')],
    'tech:J6': [('pct', '100')],
    'tech:L6': [('dr', 4, 2, 4), ('n', '1998'), ('n', '2025'), ('q', '480', 'm')],
    'tech:M6': [('month', 7), ('n', '2025')],
    'tech:O6': [('temp', '7', '9'), ('q', '5', 'years')],
    'tech:J7': [('pct', '100')],
    'tech:L7': [('dr', 3, 12, 13), ('n', '2025'), ('q', '460', 'm')],
    'tech:M7': [('month', 8), ('n', '2025'), ('pct', '20'), ('pct', '80'), ('q', '4', 'months')],
    'tech:N7': [('q', '4', 'months')],
    'tech:O7': [('temp', '10', '12'), ('q', '3', 'years')],
    'tech:J8': [('pct', '100')],
    'tech:L8': [('dr', 3, 18, 21), ('n', '2024'), ('pct', '85'), ('pct', '15')],
    'tech:M8': [('month', 2), ('n', '2025'), ('frac', 1, 5), ('frac', 2, 3), ('frac', 1, 3), ('q', '10', 'months')],
    'tech:N8': [('n', '2024')],
    'tech:O8': [('temp', '10', '12'), ('q', '5', 'years')],
    'tech:J9': [('pct', '62'), ('pct', '38')],
    'tech:L9': [('dr', 4, 10, 26), ('n', '2023'), ('qr', 430, 500, 'm'), ('n', '3')],
    'tech:M9': [('month', 6), ('n', '2024'), ('q', '14', 'months')],
    'tech:O9': [('n', '2033'), ('temp', '16', '18')],
    'tech:J10': [('pct', '100')],
    'tech:L10': [('dr', 4, 14, 16), ('n', '1951'), ('n', '2022'), ('qr', 540, 560, 'm'), ('q', '2.4', 'ha')],
    'tech:M10': [('month', 11), ('n', '2023'), ('pct', '15'), ('pct', '30'), ('q', '18', 'months')],
    'tech:O10': [('n', '2042'), ('temp', '16', '18'), ('q', '1', 'hours')],
    'label:RIE25-3': [('q', '520', 'm')],
    'label:RIE25-5': [('temp', '8', '10'), ('q', '10', 'years')],
    'label:RIE25-6': [('pct', '11.5')],
    'label:RIE25-8': [('age', 18)],
    'label:KOD25-5': [('temp', '7', '9'), ('q', '5', 'years')],
    'label:KOD25-6': [('pct', '10.5')],
    'label:KOD25-8': [('age', 18)],
    'label:PG25-3': [('frac', 1, 5)],
    'label:PG25-5': [('temp', '10', '12'), ('q', '3', 'years')],
    'label:PG25-6': [('pct', '13.0')],
    'label:PG25-8': [('age', 18)],
    'label:CH24-3': [('pct', '15')],
    'label:CH24-5': [('temp', '10', '12'), ('q', '5', 'years')],
    'label:CH24-6': [('pct', '13.0')],
    'label:CH24-8': [('age', 18)],
    'label:SC23-3': [('pct', '62'), ('pct', '38')],
    'label:SC23-5': [('n', '2033'), ('temp', '16', '18')],
    'label:SC23-8': [('age', 18)],
    'label:FB22-5': [('n', '2042'), ('temp', '16', '18'), ('q', '1', 'hours')],
    'label:FB22-8': [('age', 18)],
    'listing:QH-RIE25:title': [('q', '750', 'mL')],
    'listing:QH-RIE25:b2': [('q', '520', 'm')],
    'listing:QH-RIE25:b3': [('q', '10', 'years')],
    'listing:QH-RIE25:desc': [('n', '2025'), ('n', '2026'), ('temp', '8', '10'), ('q', '93', 'points'), ('q', '10', 'years')],
    'listing:QH-KOD25:title': [('q', '750', 'mL')],
    'listing:QH-KOD25:b2': [('temp', '7', '9')],
    'listing:QH-KOD25:b3': [('q', '5', 'years')],
    'listing:QH-KOD25:desc': [('temp', '7', '9'), ('single', 'week'), ('q', '5', 'years')],
    'listing:QH-PG25:title': [('q', '750', 'mL')],
    'listing:QH-PG25:b2': [('frac', 1, 5), ('q', '4', 'months')],
    'listing:QH-PG25:b3': [('q', '3', 'years')],
    'listing:QH-PG25:desc': [('temp', '10', '12'), ('frac', 1, 5), ('q', '4', 'months'), ('q', '3', 'years')],
    'listing:QH-CH24:title': [('q', '750', 'mL')],
    'listing:QH-CH24:b2': [('pct', '15')],
    'listing:QH-CH24:b3': [('temp', '10', '12'), ('q', '5', 'years')],
    'listing:QH-CH24:desc': [('n', '2024'), ('n', '2025'), ('temp', '10', '12'), ('pct', '15'), ('frac', 1, 5), ('frac', 1, 3), ('q', '92', 'points'), ('q', '5', 'years')],
    'listing:QH-SC23:title': [('q', '750', 'mL')],
    'listing:QH-SC23:b2': [('pct', '62'), ('pct', '38')],
    'listing:QH-SC23:b3': [('n', '2033')],
    'listing:QH-SC23:desc': [('n', '2023'), ('n', '2025'), ('n', '2033'), ('temp', '16', '18'), ('pct', '62'), ('pct', '38'), ('q', '14', 'months')],
    'listing:QH-FB22:b1': [('q', '3600', 'bottles')],
    'listing:QH-FB22:b4': [('q', '2', 'bottles')],
    'listing:QH-FB22:desc': [('n', '1951'), ('n', '2022'), ('n', '2025'), ('temp', '16', '18'), ('single', 'hour'), ('q', '18', 'months'), ('q', '2', 'bottles'), ('q', '95', 'points'), ('q', '3600', 'bottles')],
    'listing:R1': [('q', '48', 'hours')],
    'listing:R3': [('q', '48', 'hours')],
    'listing:R4': [('age', 18)],
    'listing:R6': [('n', '2022'), ('q', '2', 'bottles')],
    'listing:R7': [('q', '30', 'days')],
    'listing:R8': [('q', '7', 'days')],
    'listing:R10': [('q', '2', 'bottles')],
    'deck:1:Body': [('n', '1949')],
    'deck:1:notes': [('q', '20', 'minutes'), ('n', '6')],
    'deck:2:Body': [('qr', 420, 560, 'm'), ('q', '38', 'ha')],
    'deck:2:Callout': [('n', '2026')],
    'deck:2:notes': [('n', '2024'), ('pct', '15'), ('n', '3')],
    'deck:3:Body': [('n', '2')],
    'deck:3:notes': [('n', '1951'), ('n', '6'), ('n', '2')],
    'deck:4:Title': [('n', '2')],
    'deck:4:Callout': [('n', '2025')],
    'deck:5:Body': [('pct', '15')],
    'deck:5:Callout': [('n', '2024')],
    'deck:5:notes': [('n', '2024'), ('pct', '15'), ('q', '92', 'points')],
    'deck:6:Body': [('yuan', '136'), ('yuan', '680'), ('q', '6', 'bottles')],
    'deck:6:notes': [('date', 3, 31), ('n', '2027'), ('yuan', '136'), ('yuan', '680'), ('q', '6', 'bottles'), ('q', '60', 'days')],
    'deck:7:Body': [('q', '2', 'working days'), ('n', '5')],
    'deck:7:Callout': [('q', '1', 'bottles')],
    'deck:7:notes': [('q', '2', 'working days'), ('q', '5', 'working days'), ('q', '24', 'hours')],
    'deck:8:Body': [('q', '18', 'months'), ('q', '3600', 'bottles')],
    'deck:8:notes': [('n', '1951'), ('n', '2022'), ('n', '2025'), ('q', '2.4', 'ha'), ('q', '95', 'points'), ('q', '3600', 'bottles')],
    'deck:9:Body': [('date', 11, 20), ('n', '2022'), ('q', '24', 'bottles'), ('n', '12')],
    'deck:9:Callout': [('date', 11, 15)],
    'deck:9:notes': [('date', 11, 15), ('date', 11, 20), ('n', '2022'), ('q', '24', 'bottles')],
    'deck:10:Body': [('trange', 14, 0, 18, 0), ('date', 11, 18), ('date', 11, 21), ('date', 11, 22)],
    'deck:10:notes': [('date', 11, 18), ('date', 11, 22), ('date', 11, 21), ('age', 18), ('q', '2', 'people')],
    'deck:11:Body': [('q', '60', 'bottles')],
    'deck:11:Callout': [('date', 11, 30)],
    'deck:11:notes': [('n', '2024'), ('q', '60', 'bottles')],
    'deck:12:Callout': [('re', "Lanli's phone", '021\\s*[-\u2011\u2013]?\\s*0555\\s*0142')],
    'card:1:Line': [('pct', '11.5')],
    'card:1:Serve': [('temp', '8', '10'), ('q', '30', 'mL')],
    'card:2:Line': [('pct', '10.5')],
    'card:2:Serve': [('temp', '7', '9'), ('q', '30', 'mL')],
    'card:3:Line': [('pct', '13.0')],
    'card:3:Serve': [('temp', '10', '12'), ('q', '30', 'mL')],
    'card:3:Talk': [('frac', 1, 5), ('q', '4', 'months')],
    'card:4:Line': [('pct', '13.0')],
    'card:4:Serve': [('temp', '10', '12'), ('q', '30', 'mL')],
    'card:4:Talk': [('pct', '15')],
    'card:5:Line': [('pct', '62'), ('pct', '38')],
    'card:5:Serve': [('temp', '16', '18'), ('q', '30', 'mL')],
    'card:6:Serve': [('temp', '16', '18'), ('q', '1', 'hours'), ('q', '30', 'mL')],
    'card:6:Talk': [('q', '3600', 'bottles')],
    'wechat:W1:title': [('n', '6')],
    'wechat:W1:digest': [('q', '3600', 'bottles')],
    'wechat:W1:body': [('n', '1949'), ('n', '2026'), ('n', '2025'), ('n', '2022'), ('n', '1951'), ('age', 18), ('q', '4', 'years'), ('q', '95', 'points'), ('q', '3600', 'bottles'), ('n', '6'), ('n', '2')],
    'wechat:W2:title': [('n', '2')],
    'wechat:W2:digest': [('n', '2')],
    'wechat:W2:body': [('n', '2025'), ('temp', '8', '10'), ('temp', '7', '9'), ('q', '10', 'years'), ('q', '5', 'years')],
    'wechat:W3:title': [('date', 11, 22)],
    'wechat:W3:digest': [('age', 18), ('q', '30', 'places')],
    'wechat:W3:body': [('clock', 19, 0), ('date', 11, 22), ('wday', 7), ('n', '2026'), ('yuan', '198'), ('age', 18), ('q', '2', 'hours'), ('q', '30', 'places'), ('q', '24', 'hours'), ('q', '48', 'hours'), ('n', '6'), ('re', '88 Huilan Road, 2nd floor', '\u6c47\u6f9c\u8def\\s*88\\s*\u53f7[^\u3002\uff1b;\\n]{0,20}?(?:2|\u4e8c)\\s*(?:\u697c|\u5c42|F)|(?:2|\u4e8c)\\s*(?:\u697c|\u5c42|F)[^\u3002\uff1b;\\n]{0,20}?\u6c47\u6f9c\u8def\\s*88\\s*\u53f7')],
    'wechat:W4:digest': [('q', '3600', 'bottles')],
    'wechat:W4:body': [('dr', 4, 14, 16), ('n', '1951'), ('n', '2022'), ('n', '2010'), ('n', '2023'), ('n', '2024'), ('n', '2025'), ('pct', '30'), ('q', '2.4', 'ha'), ('q', '18', 'months'), ('q', '95', 'points'), ('q', '3600', 'bottles'), ('q', '2', 'bottles'), ('n', '6')],
    'wechat:W5:body': [('n', '2023'), ('age', 18), ('q', '48', 'hours'), ('q', '30', 'days')],
    'wechat:W6:title': [('date', 11, 21)],
    'wechat:W6:digest': [('date', 11, 14), ('date', 11, 17)],
    'wechat:W6:body': [('clock', 18, 30), ('date', 11, 21), ('date', 11, 14), ('date', 11, 17), ('wday', 6), ('n', '2022'), ('age', 18), ('q', '2', 'guests'), ('q', '2', 'days')],
    'wechat:W7:title': [('n', '2025')],
    'wechat:W7:body': [('dr', 3, 24, 28), ('dr', 4, 2, 4), ('dr', 3, 12, 13), ('month', 9), ('month', 11), ('n', '2025'), ('n', '2024'), ('deg', '35'), ('pct', '40'), ('pct', '11.5'), ('pct', '10.5'), ('q', '380', 'mm'), ('q', '3', 'days')],
    'wechat:W8:title': [('n', '6')],
    'wechat:W8:body': [('n', '2025'), ('n', '2024'), ('n', '2023'), ('n', '2022'), ('temp', '8', '10'), ('temp', '7', '9'), ('temp', '10', '12'), ('temp', '16', '18'), ('single', 'hour'), ('single', 'month'), ('n', '6')],
    'video:s02': [('n', '1949'), ('q', '2', 'years')],
    'video:s04': [('month', 1), ('q', '520', 'm')],
    'video:s08': [('n', '2022')],
    'video:s09': [('q', '18', 'months')],
    'video:s11': [('q', '3600', 'bottles')],
    'video:s14': [('pct', '15')],
    'video:s15': [('q', '4', 'months')],
    'video:s18': [('month', 11), ('day', 18), ('day', 22)],
    'video:s19': [('day', 21)],
    'video:s20': [('age', 18)],
    'video:s21': [('single', 'hour')],
    'video:s23': [('n', '2012')],
    'video:s26': [('wday', 5), ('wday', 7)],
    'video:s28': [('n', '2025'), ('n', '3')],
    'video:s29': [('pct', '11.5'), ('n', '10.5')],
}
# END FIGURES
FIGURE_RE = {key: [(fig_label(spec), fig(spec)) for spec in specs] for key, specs in FIGURES.items()}
SHORT_KINDS = ("listing", "label", "card", "deck", "wechat", "video", "tech")


def _is_document(key):
    """Brochure sections, WeChat bodies, deck notes, listing descriptions and tech cells other than column N."""
    kind, _, rest = key.partition(":")
    return (kind == "brochure" or key.endswith((":body", ":notes", ":desc"))
            or (kind == "tech" and not rest.startswith("N")))


def _figure_verdicts(ctx, documents):
    found = Units(ctx)
    verdicts = []
    for key, required in FIGURE_RE.items():
        if _is_document(key) != documents:
            continue
        try:
            verdicts.append(_missing(found.get(key), required, key))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return verdicts


def _check_short_figures(ctx):
    return _combine(_figure_verdicts(ctx, False))


def _check_document_figures(ctx):
    return _combine(_figure_verdicts(ctx, True))


# ------------------------------------------------------------------------------------------- R56 open point as filed
DRY_UNITS = ("listing:QH-PG25:title", "listing:QH-PG25:b1", "label:PG25-1", "label:PG25-4", "card:3:Line", "tech:E7")
NOT_DRY = re.compile("\u534a\u5e72|\u534a\u751c|\u5fae\u751c|\u751c\u578b")


def _dry(text):
    """The dry test used for every Pinot Gris unit: a \u5e72 form (\u5e72\u578b, \u5e72\u767d, \u5e72\u723d \u2026) and no off-dry or sweeter category."""
    text = _compact(text or "")
    return "\u5e72" in text and not NOT_DRY.search(text)


@_guard
def _check_open_point(ctx):
    found = Units(ctx)
    verdicts = []
    for key in DRY_UNITS:
        text = found.get(key)
        ok = _dry(text)
        verdicts.append((ok, f"{key}: dry as filed" if ok else f"{key}: not dry as filed ({_compact(text)[:24]!r})"))
    lines = [line for line in found.get("deck:5:Body").split("\n") if "\u7070\u76ae\u8bfa" in line]
    verdicts.append((bool(lines) and _dry(lines[0]), "deck slide 5 Pinot Gris line dry as filed"))
    blocks = _docx(ctx, BROCHURE)
    rows = [row for row in _table_rows(blocks) if "\u7070\u76ae\u8bfa" in "".join(row.values())]
    verdicts.append((bool(rows) and _dry(rows[0].get(3, "")), "brochure table: Pinot Gris dry as filed"))
    paragraph = _paragraph_with(blocks, "\u674f\u4ec1")
    verdicts.append((paragraph is not None and _dry(paragraph), "brochure Pinot Gris paragraph: dry as filed"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R58 tokens, R59 names
TOKENS = ((BROCHURE, ("quenbyhill.example", "021-0555 0142", "Ferrier's Block", "Stockroute", "Kalgrove", "Quenby Hill")),
          (LISTINGS, ("QH-RIE25", "QH-KOD25", "QH-PG25", "QH-CH24", "QH-SC23", "QH-FB22", "Ferrier's Block", "Stockroute", "Kalgrove")),
          (CARDS, ("Ferrier's Block", "Stockroute", "Kalgrove")),
          (TECH, ("QH-RIE25", "QH-FB22", "Ridgetop Oenology Laboratory")),
          (WECHAT, ("Ada Ferrier", "Walter Ferrier", "Ferrier's Block")))


def _check_tokens(ctx):
    verdicts = []
    for name, tokens in TOKENS:
        try:
            norm = _norm(_text(ctx, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        text = SPACES.sub("", norm)
        # spaces are ignored except in Lanli's phone, which keeps its hyphen and space (glossary)
        missing = [token for token in tokens if not (PHONE.search(norm) if token == "021-0555 0142" else SPACES.sub("", token) in text)]
        verdicts.append((not missing, f"{name}: missing {missing}" if missing else f"{name}: names and codes intact"))
    return _combine(verdicts)


TRANSLITERATED = re.compile("\u6606\u6bd4|\u594e\u6069\u6bd4|\u6606\u6069\u6bd4|\u8d39\u91cc\u5c14|\u5f17\u91cc\u5c14|\u8d39\u96f7\u5c14|\u5361\u5c14\u683c\u7f57\u592b|\u5361\u5c14\u683c\u9c81\u592b|\u65af\u6258\u514b\u9c81\u7279|\u65af\u6258\u514b\u8def|\u5170\u5229|\u6f9c\u5229|\u5c9a\u4e3d|\u5170\u9ece")
FULL_DOCUMENTS = (("brochure", None), ("WeChat W1 body", "W1"), ("WeChat W2 body", "W2"), ("WeChat W3 body", "W3"),
                  ("WeChat W5 body", "W5"), ("WeChat W6 body", "W6"), ("WeChat W8 body", "W8"), ("deck notes", "deck"))


def _first_mention(text):
    index = text.find("\u6f9c\u91b4")
    if index < 0:
        return None
    return text[max(0, index - 2):index + len("\u6f9c\u91b4\u9152\u4e1a\u6709\u9650\u516c\u53f8")] == LANLI_FULL


def _check_names(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            found = TRANSLITERATED.search(_text(ctx, name))
            verdicts.append((not found, f"{name}: name form {found.group(0)!r}" if found else f"{name}: names as the handbook sets out"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    for label, which in FULL_DOCUMENTS:
        try:
            if which is None:
                text = _compact(_brochure_text(_docx(ctx, BROCHURE)))
            elif which == "deck":
                text = _compact("\n".join(slide["notes"] for slide in _slides(ctx, DECK)))
            else:
                text = _compact("\n".join((wechat_posts(_text_file(ctx, WECHAT)).get(which) or {}).get("body") or []))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        first = _first_mention(text)
        verdicts.append((first is not False and "\u6f9c\u91b4" in text, f"{label}: first mention of Lanli " + ("in full" if first else "not the full registered name")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-brochure-structure": _check_brochure_structure(ctx),
        "R03-tech-structure": _check_tech_structure(ctx),
        "R04-tech-tasting-limit": _check_tech_tasting(ctx),
        "R05-labels-structure-limits": _check_labels(ctx),
        "R06-listings-structure": _check_listing_structure(ctx),
        "R07-listings-limits": _check_listing_limits(ctx),
        "R08-deck-structure-limits": _check_deck(ctx),
        "R09-cards-structure-limits": _check_cards(ctx),
        "R10-wechat-structure-limits": _check_wechat(ctx),
        "R11-srt-cues-limits": _check_srt(ctx),
        "R12-listing-titles-type": _check_title_type(ctx),
        "R13-importer-rows-full": _check_importer_rows(ctx),
        "R14-label-alcohol-form": _check_alcohol_rows(ctx),
        "R15-deck-prices-vat": _check_vat(ctx),
        "R16-notes-to-others-omitted": _check_notes_to_others(ctx),
        "R18-cascade-alcohol-documents": _check_cascade_documents(ctx),
        "R19-cascade-alcohol-short-units": _check_cascade_short(ctx),
        "R20-cascade-free-delivery": _check_cascade_delivery(ctx),
        "R21-correction-precision": _check_precision(ctx),
        "R22-published-post-kept": _check_published_post(ctx),
        "R23-correction-note-form": _check_note_form(ctx),
        "R25-brochure-reuse-precision": _check_reuse(ctx),
        "R26-brochure-superseded-region": _check_superseded_brochure(ctx),
        "R28-brochure-old-text-absent": _check_old_text(ctx),
        "R30-gi-names": _check_gi_names(ctx),
        "R31-vintage-nianfen": _check_vintage(ctx),
        "R32-single-vineyard-blend": _check_single_blend(ctx),
        "R33-off-dry-term": _check_off_dry(ctx),
        "R34-awards-named": _check_awards(ctx),
        "R35-old-vines-planting-year": _check_old_vines(ctx),
        "R36-short-unit-figures": _check_short_figures(ctx),
        "R37-document-figures": _check_document_figures(ctx),
        "R38-open-point-as-filed": _check_open_point(ctx),
        "R39-tokens": _check_tokens(ctx),
        "R40-names-lanli": _check_names(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def _doc_sections(blocks):
    parts, current = [], []
    for block in blocks:
        if (block.get("style") or "").startswith(("Heading", "\u6807\u9898")):
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def mqm_units(ctx):
    result = []
    source_parts = _doc_sections(formats.docx_blocks(ctx.input(SRC_BROCHURE)))
    try:
        target_parts = _doc_sections(_docx(ctx, BROCHURE))
    except Unreadable:
        target_parts = None
    if target_parts is not None and len(target_parts) == len(source_parts):
        result += [{"id": f"brochure{n:02d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
    else:
        result.append({"id": BROCHURE, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    for stem, source_name, delivered, sheet_name in (("tech", SRC_TECH, TECH, "Tech sheets"), ("label", SRC_LABELS, LABELS, "Kit")):
        english = formats.xlsx_cells(ctx.input(source_name)).get(sheet_name, {})
        try:
            got = _cells(ctx, delivered).get(sheet_name, {})
        except Unreadable:
            got = {}
        for coord, cell in english.items():
            if not isinstance(cell["value"], str) or not re.search("[A-Za-z]{2}", cell["value"]):
                continue
            if stem == "label":
                match = re.fullmatch("D(\\d+)", coord)
                if not match or int(match.group(1)) < 5:
                    continue
                result.append({"id": f"label-{coord}", "source": cell["value"], "target": _value(got, "F" + match.group(1))})
            elif not coord.startswith(("A", "P")):
                result.append({"id": f"tech-{coord}", "source": cell["value"], "target": _value(got, coord)})
    source = _json(ctx, SRC_LISTINGS, source=True)
    try:
        delivered = _json(ctx, LISTINGS)
        delivered = delivered if isinstance(delivered, dict) else {}
    except Unreadable:
        delivered = {}
    items = {item.get("sku"): item for item in delivered.get("items", []) if isinstance(item, dict)}
    for item in source["items"]:
        got = items.get(item["sku"], {})
        bullets = got.get("bullets") if isinstance(got.get("bullets"), list) else []
        result.append({"id": f"listing-{item['sku']}-title", "source": item["title"], "target": str(got.get("title") or "")})
        for n, bullet in enumerate(item["bullets"]):
            result.append({"id": f"listing-{item['sku']}-b{n + 1}", "source": bullet, "target": str(bullets[n]) if n < len(bullets) else ""})
        result.append({"id": f"listing-{item['sku']}-desc", "source": item["description"], "target": str(got.get("description") or "")})
    replies = {reply.get("id"): reply for reply in delivered.get("service_replies", []) if isinstance(reply, dict)}
    for reply in source["service_replies"]:
        result.append({"id": f"listing-{reply['id']}", "source": reply["text"], "target": str(replies.get(reply["id"], {}).get("text") or "")})
    for stem, source_name, delivered_name in (("deck", SRC_DECK, DECK), ("card", SRC_CARDS, CARDS)):
        english = _slides(ctx, source_name, source=True)
        try:
            got = _slides(ctx, delivered_name)
        except Unreadable:
            got = []
        for n, slide in enumerate(english, 1):
            target = got[n - 1] if n <= len(got) else {"boxes": {}, "notes": ""}
            result.append({"id": f"{stem}{n:02d}", "source": "\n".join(slide["boxes"].values()) + "\n" + slide["notes"],
                           "target": ("\n".join(target["boxes"].values()) + "\n" + target["notes"]) if target["boxes"] or target["notes"] else ""})
    english = wechat_posts(_text_file(ctx, SRC_WECHAT, True))
    try:
        posts = wechat_posts(_text_file(ctx, WECHAT))
    except Unreadable:
        posts = {}
    for ident, post in english.items():
        got = posts.get(ident) or {"title": "", "digest": "", "body": []}
        result.append({"id": f"wechat-{ident}", "source": "\n".join([post["title"] or "", post["digest"] or ""] + post["body"]),
                       "target": "\n".join([got["title"] or "", got["digest"] or ""] + got["body"])})
    cues = _srt(ctx, source=True)
    try:
        got = {cue["index"]: cue for cue in _srt(ctx)}
    except Unreadable:
        got = {}
    for cue in cues:
        result.append({"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]),
                       "target": "\n".join(got[cue["index"]]["lines"]) if cue["index"] in got else ""})
    return result
