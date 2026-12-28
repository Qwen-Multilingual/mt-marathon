"""Deterministic checks and MQM unit alignment for pet-food-zh-en.

Limits follow desk/platform-and-pack-spec.en.md (every character 1, zero-width 0), implemented once in count(); shelf-label windows
(section 7) are counted line by line by shelf_lines(); build.py enforces the same limits on the golden package and the alternatives. Which product-page blocks are unchanged, changed or removed comes from
the 2026 and 2027 Chinese inputs; the 2026 English of changed and removed blocks is read from the authoring unit data
(EVALUATOR_FILES). Non-ASCII characters in regex literals and Chinese markers are written as escapes. Regex here only tests the
presence of required wording, figures and forms; meaning, negation and actors are judged.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

EVALUATOR_FILES = ("source/units/product-pages.json",)
HERE = Path(__file__).resolve().parent

PAGES, FEED, PACK, TABLES, POSTS, DECK, LEAFLET, NOTE, QUERIES = (
    "product-pages.en.md", "listing-feed.en.json", "pack-copy.en.xlsx", "feeding-tables.en.xlsx", "social-posts.en.json",
    "retailer-deck.en.pptx", "vet-leaflet.en.docx", "correction-note.en.md", "translator-queries.en.md")
SHELF = "shelf-labels.en.xlsx"
SRC_PAGES, SRC_FEED, SRC_PACK, SRC_TABLES, SRC_POSTS, SRC_DECK, SRC_LEAFLET = (
    "products/product-pages.zh-CN.md", "products/listing-feed.zh-CN.json", "products/pack-copy.zh-CN.xlsx",
    "products/feeding-tables.zh-CN.xlsx", "products/social-posts.zh-CN.json", "products/retailer-deck.zh-CN.pptx",
    "products/vet-leaflet.zh-CN.docx")
SRC_SHELF = "products/shelf-labels.zh-CN.xlsx"
OLD_ZH, OLD_EN = "previous/product-pages.zh-CN.md", "previous/product-pages.en.md"
COPY = (PAGES, FEED, PACK, SHELF, TABLES, POSTS, DECK, LEAFLET)

# ------------------------------------------------------------------------------------------- counting rule
ZERO_WIDTH = "\u200b\ufeff"
FEED_LIMITS = {"title": 200, "bullet": 180, "suitability": 290, "feeding_note": 260, "analytical": 175}
DECK_LIMITS = {"Title": 76, "Callout": 220}
SHELF_LINE, SHELF_LINES = 40, 2  # specification section 7: two lines of at most 40 characters per window
FEED_TEXT = ("title", "suitability", "feeding_note", "analytical")


def count(text):
    """Characters under the specification's counting rule."""
    return sum(0 if ch in ZERO_WIDTH else 1 for ch in text)


def _over(text, limit):
    return isinstance(text, str) and (count(text) > limit or "\n" in text)


def feed_problems(data):
    problems = []
    for item in data.get("items", []) if isinstance(data, dict) else []:
        if not isinstance(item, dict):
            continue
        pid = item.get("product_id")
        for n, text in enumerate(item.get("bullets") or [], 1):
            if _over(text, FEED_LIMITS["bullet"]):
                problems.append(f"{pid} bullet {n} {count(text)}/{FEED_LIMITS['bullet']}")
        for field in FEED_TEXT:
            if _over(item.get(field), FEED_LIMITS[field]):
                problems.append(f"{pid} {field} {count(item[field])}/{FEED_LIMITS[field]}")
    return problems


def posts_problems(posts, limits):
    return [f"{pid} {count(text)}/{limits[pid]}" for pid, text in posts.items()
            if pid in limits and isinstance(text, str) and (count(text) > limits[pid] or "\n" in text)]


def deck_problems(slides):
    problems = []
    for slide in slides:
        for shape in slide["shapes"]:
            limit = DECK_LIMITS.get(shape["name"])
            if limit is not None and _over(shape["text"], limit):
                problems.append(f"slide {slide['slide']} {shape['name']} {count(shape['text'])}/{limit}")
    return problems


def pack_problems(rows, caps):
    return [f"{rid} {count(cells.get('E', ''))}/{caps[rid]}" for rid, cells in rows.items()
            if rid in caps and _over(cells.get("E", ""), caps[rid])]


def _cell_text(cell):
    if not cell or cell.get("value") is None:
        return ""
    return cell["value"] if isinstance(cell["value"], str) else str(cell["value"])


def _pack_rows_from(cells):
    """{row ID: {column letter: text}} from the first sheet (rows below the header)."""
    sheet = next(iter(cells.values())) if cells else {}
    rows = {}
    for coord, cell in sheet.items():
        match = re.fullmatch(r"A(\d+)", coord)
        if match and match.group(1) != "1" and isinstance(cell["value"], str):
            number = match.group(1)
            rows[cell["value"].strip()] = {col: _cell_text(sheet.get(col + number)) for col in "BCDEF"}
    return rows


def shelf_lines(text):
    """The printed lines of a shelf-label window: split at any line break; spaces at a line's ends are not printed."""
    return [line.strip() for line in (text or "").splitlines()]


def shelf_problems(rows):
    """Windows over two lines or with a line over SHELF_LINE characters (specification section 7)."""
    problems = []
    for rid, cells in rows.items():
        got = shelf_lines(cells.get("F", ""))
        if len(got) > SHELF_LINES or any(count(line) > SHELF_LINE for line in got):
            problems.append(f"{rid} lines {[count(line) for line in got]}")
    return problems


def _shelf_rows_from(cells):
    """{window ID: {column letter: text}} from the first sheet (rows below the header)."""
    sheet = next(iter(cells.values())) if cells else {}
    rows = {}
    for coord, cell in sheet.items():
        match = re.fullmatch(r"A(\d+)", coord)
        if match and match.group(1) != "1" and isinstance(cell["value"], str):
            number = match.group(1)
            rows[cell["value"].strip()] = {col: _cell_text(sheet.get(col + number)) for col in "BCDEF"}
    return rows


def limit_problems(out_dir, zh_posts, pack_units):
    """Build-time limit check of a delivered package (golden or alternative)."""
    out_dir = Path(out_dir)
    problems = shelf_problems(_shelf_rows_from(formats.xlsx_cells(out_dir / SHELF)))
    problems += feed_problems(json.loads((out_dir / FEED).read_text(encoding="utf-8")))
    limits = {p["id"]: p["maxLen"] for p in zh_posts["posts"]}
    delivered = {p["id"]: p["text"] for p in json.loads((out_dir / POSTS).read_text(encoding="utf-8"))["posts"]}
    problems += posts_problems(delivered, limits)
    problems += deck_problems(formats.pptx_slides(out_dir / DECK))
    caps = {row["id"]: row["cap"] for row in pack_units["rows"]}
    problems += pack_problems(_pack_rows_from(formats.xlsx_cells(out_dir / PACK)), caps)
    return problems


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
DASH = "[-\u2010\u2011\u2012\u2013\u2014]"
QUOTES = str.maketrans({"\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"', "\u2013": "-", "\u2014": "-",
                        "\u2212": "-", "\u00a0": " ", "\u2009": " ", "\u202f": " ", "\u2011": "-", "\u2010": "-"})
LIST_MARKER = re.compile(r"^\s*(?:[-*+]|\d+[.)])\s+")
SEPARATOR_CELL = re.compile(r":?-{3,}:?")


def norm(text):
    return re.sub(r"\s+", " ", (text or "").translate(QUOTES)).strip()


def _table_row(text):
    cells = [cell.strip() for cell in text.strip().strip("|").split("|")]
    if all(SEPARATOR_CELL.fullmatch(cell) for cell in cells):
        return "|" + "---|" * len(cells)
    return "| " + " | ".join(cells) + " |"


def canon(text):
    text = LIST_MARKER.sub("", (text or "").translate(QUOTES), count=1)
    text = re.sub(r"\s+", " ", text).strip()
    return _table_row(text) if text.startswith("|") else text


def _has(pattern, text):
    return bool(pattern.search(norm(text)))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


def grams(value):
    """A gram figure: '245 g', '245g', '245 grams' (no-break or thin space allowed)."""
    return re.compile(r"(?<![\d.,])" + str(value) + SP + r"?(?:g\b|grams?\b)", re.I)


def number(value):
    """A bare figure, not part of a longer number."""
    return re.compile(r"(?<![\d.,])" + re.escape(str(value)) + r"(?![\d]|[.,]\d)")


def percent(value):
    """'38%', '38.0%', '38 %' (value given as text without a trailing .0)."""
    return re.compile(r"(?<![\d.,])" + re.escape(str(value)) + r"(?:\.0)?" + SP + r"?%")


def only(text, good, bad):
    return _has(good, text) and not _has(bad, text)


# ------------------------------------------------------------------------------------------- readers
def _input_text(ctx, name):
    return ctx.input(name).read_text(encoding="utf-8")


def _input_json(ctx, name):
    return json.loads(_input_text(ctx, name))


def _text_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except UnicodeError:
        return None, name + " is not UTF-8 text"


def _json_output(ctx, name):
    text, reason = _text_output(ctx, name)
    if text is None:
        return None, reason
    try:
        data = json.loads(text)
    except ValueError as exc:
        return None, name + " is not valid JSON: " + type(exc).__name__
    if not isinstance(data, dict):
        return None, name + " is not a JSON object"
    return data, ""


def _feed_items(ctx):
    data, reason = _json_output(ctx, FEED)
    if data is None:
        return None, reason
    items = data.get("items")
    if not isinstance(items, list):
        return None, FEED + " has no items list"
    return {i.get("product_id"): i for i in items if isinstance(i, dict)}, ""


def _feed_field(items, pid, field):
    item = (items or {}).get(pid)
    value = item.get(field) if isinstance(item, dict) else None
    return value if isinstance(value, str) else ""


def _feed_bullet(items, pid, n):
    item = (items or {}).get(pid)
    values = item.get("bullets") if isinstance(item, dict) else None
    return values[n] if isinstance(values, list) and len(values) > n and isinstance(values[n], str) else ""


def _posts_output(ctx):
    data, reason = _json_output(ctx, POSTS)
    if data is None:
        return None, reason
    posts = data.get("posts")
    if not isinstance(posts, list):
        return None, POSTS + " has no posts list"
    return {p.get("id"): (p.get("text") if isinstance(p.get("text"), str) else "") for p in posts if isinstance(p, dict)}, ""


def _deck_output(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, DECK + " is missing"
    try:
        return formats.pptx_slides(path), ""
    except Exception as exc:
        return None, DECK + " cannot be read as PPTX: " + type(exc).__name__


def _shape(slide, name):
    for shape in slide["shapes"]:
        if shape["name"] == name:
            return shape["text"]
    return None


def _slide_text(slides, number, name):
    if not slides or number > len(slides):
        return ""
    if name == "notes":
        return slides[number - 1]["notes"]
    return _shape(slides[number - 1], name) or ""


def _xlsx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.xlsx_cells(path), ""
    except Exception as exc:
        return None, name + " cannot be read as XLSX: " + type(exc).__name__


def _pack_output(ctx):
    cells, reason = _xlsx_output(ctx, PACK)
    if cells is None:
        return None, None, reason
    return cells, _pack_rows_from(cells), ""


def _pack_source(ctx):
    return _pack_rows_from(formats.xlsx_cells(ctx.input(SRC_PACK)))


def _pack_cell(rows, rid):
    return (rows or {}).get(rid, {}).get("E", "")


def _leaflet_output(ctx):
    path = ctx.output(LEAFLET)
    if path is None:
        return None, LEAFLET + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, LEAFLET + " cannot be read as DOCX: " + type(exc).__name__


def _leaflet_pairs(ctx):
    """[(loc, zh, en)] aligned by block location (paragraph number or table cell); en '' when missing."""
    src = formats.docx_blocks(ctx.input(SRC_LEAFLET))
    got, _ = _leaflet_output(ctx)
    by_loc = {b["loc"]: b["text"] for b in got or []}
    return [(b["loc"], b["text"], by_loc.get(b["loc"], "")) for b in src]


def blocks(text):
    return formats.md_blocks(text)


def _md_pairs(ctx, source, output):
    """([(zh block, delivered block)] or None when the block counts differ, delivered text, reason)."""
    text, reason = _text_output(ctx, output)
    if text is None:
        return None, None, reason
    src, got = blocks(_input_text(ctx, source)), blocks(text)
    if len(src) != len(got):
        return None, text, ""
    return list(zip([b["text"] for b in src], [b["text"] for b in got])), text, ""


def _units_data():
    return json.loads((HERE / EVALUATOR_FILES[0]).read_text(encoding="utf-8"))


def _page_unit(pairs, marker):
    """The delivered block aligned with the Chinese block that starts with marker ('' when not found)."""
    for zh, en in pairs or []:
        if zh.startswith(marker):
            return en
    return ""


# Chinese markers (escaped)
ZH_C1_FEED = "\u6bcf\u65e5\u5582\u98df\u91cf\u6309\u732b\u7684\u7406\u60f3\u4f53\u91cd"     # C1 feeding paragraph
ZH_D1_20 = "| 20 kg | \u7ea6265 g |"                                                         # D1 adult 20 kg row
ZH_D1_P20 = "| 20 kg | \u7ea6300 g |"                                                        # D1 puppy 20 kg row
ZH_SENIOR = "\u8001\u5e74\u72ac\uff087\u5c81\u53ca\u4ee5\u4e0a\uff09\u6d3b\u52a8\u91cf\u51cf\u5c11"  # senior paragraph
ZH_C1_PROT_LI = "- \u7c97\u86cb\u767d\u8d28\u4e0d\u4f4e\u4e8e36%"                             # C1 key feature
ZH_C1_PROT_ROW = "| \u7c97\u86cb\u767d\u8d28 | \u226536.0% |"                                 # C1 analytical row
ZH_D1_PROT_ROW = "| \u7c97\u86cb\u767d\u8d28 | \u226528.0% |"                                 # D1 analytical row
ZH_LBP = "\u5927\u578b\u72ac\u5e7c\u72ac"                                                     # large-breed puppies
ZH_PROTEIN, ZH_FAT, ZH_ASH = "\u7c97\u86cb\u767d\u8d28", "\u7c97\u8102\u80aa", "\u7c97\u7070\u5206"
ZH_COMPLETE, ZH_COMPLEMENTARY = "\u5168\u4ef7", "\u8865\u5145\u6027"
ZH_COMPLETE_DRY = "\u5168\u4ef7\u5e72\u7cae"  # "complete dry food" as the food a topper or treat is cut from, not a type-of-feed statement


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (PAGES, NOTE, QUERIES):
        text, reason = _text_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (FEED, POSTS):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    for name in (PACK, SHELF, TABLES):
        cells, reason = _xlsx_output(ctx, name)
        verdicts.append((bool(cells), f"{name} opens" if cells else reason or name + " is empty"))
    slides, reason = _deck_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    leaflet, reason = _leaflet_output(ctx)
    verdicts.append((bool(leaflet), f"{LEAFLET} opens" if leaflet else reason or LEAFLET + " is empty"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- structure and limits
HEADING = re.compile(r"(#{1,6})\s")


def _outline(text):
    shape = []
    for block in blocks(text):
        if block["kind"] == "heading":
            shape.append("h" + str(len(HEADING.match(block["text"]).group(1))))
        elif block["kind"] == "table":
            shape.append("t" + str(block["text"].strip().strip("|").count("|") + 1))
        elif block["kind"] == "list":
            shape.append("l")
        else:
            shape.append("p")
    return shape


def _check_pages_structure(ctx):
    text, reason = _text_output(ctx, PAGES)
    if text is None:
        return False, reason
    want, got = _outline(_input_text(ctx, SRC_PAGES)), _outline(text)
    if got != want:
        return False, f"{PAGES}: {len(got)} blocks; the Chinese has {len(want)} (or their kinds differ)"
    return True, f"{PAGES}: headings, paragraphs, lists and tables block for block as in the Chinese"


PROTECTED_FEED = ("product_id", "feed_type", "species", "sizes")


def _check_feed_structure(ctx):
    data, reason = _json_output(ctx, FEED)
    if data is None:
        return False, reason
    src = _input_json(ctx, SRC_FEED)
    problems = []
    meta = data.get("_meta")
    if not isinstance(meta, dict) or meta.get("locale") != "en-GB":
        problems.append("_meta.locale not en-GB")
    elif {k: v for k, v in meta.items() if k != "locale"} != {k: v for k, v in src["_meta"].items() if k != "locale"}:
        problems.append("_meta fields changed")
    items = data.get("items")
    if not isinstance(items, list) or [i.get("product_id") for i in items if isinstance(i, dict)] != [i["product_id"] for i in src["items"]]:
        return False, "listing feed: items missing, added or out of order"
    for got, want in zip(items, src["items"]):
        pid = want["product_id"]
        if set(got) != set(want):
            problems.append(f"{pid}: fields {sorted(set(got) ^ set(want))}")
            continue
        if any(got[k] != want[k] for k in PROTECTED_FEED):
            problems.append(f"{pid}: a protected field changed")
        bullets = got["bullets"]
        if not isinstance(bullets, list) or len(bullets) != 4 or not all(isinstance(b, str) and b.strip() for b in bullets):
            problems.append(f"{pid}: not four bullets")
        for field in FEED_TEXT:
            if not isinstance(got[field], str) or not got[field].strip():
                problems.append(f"{pid}: empty {field}")
    if problems:
        return False, "listing feed: " + "; ".join(problems[:4])
    return True, "listing feed: items, fields and protected values as in the Chinese; four bullets each; locale en-GB"


def _check_feed_limits(ctx):
    data, reason = _json_output(ctx, FEED)
    if data is None:
        return False, reason
    problems = feed_problems(data)
    if problems:
        return False, "over the limit: " + "; ".join(problems[:4])
    return True, "every feed field within its limit"


def _check_pack_structure(ctx):
    cells, rows, reason = _pack_output(ctx)
    if cells is None:
        return False, reason
    source = formats.xlsx_cells(ctx.input(SRC_PACK))
    if list(cells) != list(source):
        return False, f"sheets {list(cells)}; the Chinese has {list(source)}"
    problems = []
    for sheet, want in source.items():
        got = cells[sheet]
        filled = {k for k, v in got.items() if v["value"] not in (None, "")}
        need = {k for k, v in want.items() if v["value"] not in (None, "")}
        if filled != need:
            problems.append(f"filled cells differ ({sorted(filled ^ need)[:3]})")
        for coord, cell in want.items():
            if re.fullmatch(r"[AF]\d+", coord) and coord not in ("A1", "F1") and got.get(coord, {}).get("value") != cell["value"]:
                problems.append(f"{coord} changed")
    if problems:
        return False, "pack copy: " + "; ".join(problems[:4])
    return True, "pack copy: sheet, cell positions, panel IDs and capacities as in the Chinese"


def _check_pack_limits(ctx):
    cells, rows, reason = _pack_output(ctx)
    if cells is None:
        return False, reason
    caps = {}
    for rid, src in _pack_source(ctx).items():
        try:
            caps[rid] = int(float(src["F"]))
        except ValueError:
            continue
    missing = [rid for rid in caps if rid not in rows]
    problems = pack_problems(rows, caps) + [f"{rid} missing" for rid in missing]
    if problems:
        return False, "over the capacity: " + "; ".join(problems[:4])
    return True, "every pack copy cell within its designer's capacity"


def _c1_table_coord(source):
    """(sheet, coordinate) of the D1 adult 20 kg figure the corrections log changes."""
    sheet = source.get("D1", {})
    for coord, cell in sheet.items():
        match = re.fullmatch(r"A(\d+)", coord)
        if match and cell["value"] == 20 and sheet.get("B" + match.group(1), {}).get("value") == 265:
            return "D1", "B" + match.group(1)
    raise ValueError("D1 adult 20 kg row not found")


def _check_tables_structure(ctx):
    cells, reason = _xlsx_output(ctx, TABLES)
    if cells is None:
        return False, reason
    source = formats.xlsx_cells(ctx.input(SRC_TABLES))
    if list(cells) != list(source):
        return False, f"sheets {list(cells)}; the Chinese has {list(source)}"
    skip = _c1_table_coord(source)
    problems = []
    for sheet, want in source.items():
        got = cells[sheet]
        filled = {k for k, v in got.items() if v["value"] not in (None, "")}
        need = {k for k, v in want.items() if v["value"] not in (None, "")}
        if filled != need:
            problems.append(f"{sheet}: filled cells differ ({sorted(filled ^ need)[:3]})")
        for coord, cell in want.items():
            if (sheet, coord) == skip or isinstance(cell["value"], str) or cell["value"] is None:
                continue
            value = got.get(coord, {}).get("value")
            if not isinstance(value, (int, float)) or float(value) != float(cell["value"]):
                problems.append(f"{sheet}!{coord} {value!r} (the Chinese has {cell['value']!r})")
    if problems:
        return False, "feeding tables: " + "; ".join(problems[:4])
    return True, "feeding tables: sheets, cell positions and every figure as in the Chinese (apart from the corrected D1 adult 20 kg cell)"


POST_FIELDS = ("id", "channel", "status", "published_at", "maxLen")


def _check_posts_structure(ctx):
    data, reason = _json_output(ctx, POSTS)
    if data is None:
        return False, reason
    src = _input_json(ctx, SRC_POSTS)
    problems = []
    if not isinstance(data.get("meta"), dict) or data["meta"].get("locale") != "en-GB":
        problems.append("meta.locale not en-GB")
    elif {k: v for k, v in data["meta"].items() if k != "locale"} != {k: v for k, v in src["meta"].items() if k != "locale"}:
        problems.append("meta fields changed")
    posts = data.get("posts")
    if not isinstance(posts, list) or [p.get("id") for p in posts if isinstance(p, dict)] != [p["id"] for p in src["posts"]]:
        return False, "social posts: posts missing, added or out of order"
    for got, want in zip(posts, src["posts"]):
        if set(got) != set(want):
            problems.append(f"{want['id']}: fields {sorted(set(got) ^ set(want))}")
        elif any(got[k] != want[k] for k in POST_FIELDS):
            problems.append(f"{want['id']}: a non-text field changed")
        elif not isinstance(got["text"], str) or not got["text"].strip():
            problems.append(f"{want['id']}: empty text")
    if problems:
        return False, "social posts: " + "; ".join(problems[:4])
    return True, f"social posts: {len(posts)} posts, ids and non-text fields as in the Chinese, locale en-GB"


def _check_posts_limits(ctx):
    got, reason = _posts_output(ctx)
    if got is None:
        return False, reason
    limits = {p["id"]: p["maxLen"] for p in _input_json(ctx, SRC_POSTS)["posts"]}
    problems = posts_problems(got, limits)
    if problems:
        return False, "over maxLen: " + "; ".join(problems[:4])
    return True, "every post within its maxLen"


def _check_deck_structure(ctx):
    slides, reason = _deck_output(ctx)
    if slides is None:
        return False, reason
    source = formats.pptx_slides(ctx.input(SRC_DECK))
    if len(slides) != len(source):
        return False, f"{len(slides)} slides; the Chinese has {len(source)}"
    problems = []
    for got, want in zip(slides, source):
        for name in ("Title", "Body", "Callout"):
            text = _shape(got, name)
            if not text or not text.strip():
                problems.append(f"slide {want['slide']}: no {name}")
            elif name == "Body" and len(text.split("\n")) != len(_shape(want, "Body").split("\n")):
                problems.append(f"slide {want['slide']}: body lines differ")
        if not got["notes"].strip():
            problems.append(f"slide {want['slide']}: notes missing")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(slides)} slides with Title, Body, Callout and notes"


def _check_deck_limits(ctx):
    slides, reason = _deck_output(ctx)
    if slides is None:
        return False, reason
    problems = deck_problems(slides)
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every title and callout within its limit"


def _check_leaflet_structure(ctx):
    got, reason = _leaflet_output(ctx)
    if got is None:
        return False, reason
    src = formats.docx_blocks(ctx.input(SRC_LEAFLET))

    def kind(block):
        style = block["style"]
        return "h" if style.startswith("Heading") or style == "Title" else ("t" if style == "table" else "p")

    want = [(b["loc"], kind(b)) for b in src]
    have = [(b["loc"], kind(b)) for b in got]
    if want != have:
        return False, f"{LEAFLET}: {len(have)} blocks; the Chinese has {len(want)} (or their kinds or table cells differ)"
    return True, f"{LEAFLET}: headings, paragraphs and table cells block for block as in the Chinese"


# ------------------------------------------------------------------------------------------- shelf labels
def _shelf_output(ctx):
    cells, reason = _xlsx_output(ctx, SHELF)
    if cells is None:
        return None, None, reason
    return cells, _shelf_rows_from(cells), ""


def _shelf_source(ctx):
    return _shelf_rows_from(formats.xlsx_cells(ctx.input(SRC_SHELF)))


def _check_shelf_structure(ctx):
    cells, rows, reason = _shelf_output(ctx)
    if cells is None:
        return False, reason
    source = formats.xlsx_cells(ctx.input(SRC_SHELF))
    if list(cells) != list(source):
        return False, f"sheets {list(cells)}; the Chinese has {list(source)}"
    problems = []
    for sheet, want in source.items():
        got = cells[sheet]
        filled = {k for k, v in got.items() if v["value"] not in (None, "")}
        need = {k for k, v in want.items() if v["value"] not in (None, "")}
        if filled != need:
            problems.append(f"filled cells differ ({sorted(filled ^ need)[:3]})")
        for coord, cell in want.items():
            match = re.fullmatch(r"([ABD])(\d+)", coord)
            if match and match.group(2) != "1" and got.get(coord, {}).get("value") != cell["value"]:
                problems.append(f"{coord} changed")
    if problems:
        return False, "shelf labels: " + "; ".join(problems[:4])
    return True, f"shelf labels: sheet, cell positions, IDs, SKUs and pack sizes as in the Chinese ({len(rows)} windows)"


def _check_shelf_lines(ctx):
    cells, rows, reason = _shelf_output(ctx)
    if cells is None:
        return False, reason
    missing = [rid for rid in _shelf_source(ctx) if not any(shelf_lines(rows.get(rid, {}).get("F", "")))]
    problems = shelf_problems(rows) + [f"{rid} empty or missing" for rid in missing]
    if problems:
        return False, f"windows over {SHELF_LINES} lines of {SHELF_LINE} characters: " + "; ".join(problems[:4])
    return True, f"every window within {SHELF_LINES} lines of {SHELF_LINE} characters"


ZH_AMOUNT = re.compile(r"(?<![\d.])(\d+(?:\.\d+)?)" + SP + r"?(kg|g|%)")
EN_AMOUNT = re.compile(r"(?<![\d.,])(\d+(?:\.\d+)?)(?:" + SP + "|" + DASH + r")?(kg\b|kilograms?\b|g\b|grams?\b|%)", re.I)


def _amounts(text, pattern):
    out = []
    for value, unit in pattern.findall(norm(text)):
        unit = unit.lower()
        unit = "kg" if unit.startswith("k") else ("g" if unit.startswith("g") else "%")
        out.append((float(value), unit))
    return sorted(out)


def _check_shelf_figures(ctx):
    """Each window's weights (kg, g) and percentages agree with its Chinese window and so with the pages and tables."""
    cells, rows, reason = _shelf_output(ctx)
    if cells is None:
        return False, reason
    problems, checked = [], 0
    for rid, src in _shelf_source(ctx).items():
        want = _amounts(src["F"], ZH_AMOUNT)
        if not want:
            continue
        checked += 1
        got = _amounts(rows.get(rid, {}).get("F", ""), EN_AMOUNT)
        pack = _amounts(src["D"], ZH_AMOUNT)  # the row's own pack size (column D) may be named without being a change
        for amount in pack:
            while got.count(amount) > want.count(amount):
                got.remove(amount)
        if got != want:
            problems.append(f"{rid}: {got} vs {want}")
    if problems:
        return False, "shelf-label figures disagree with the Chinese: " + "; ".join(problems[:3])
    return True, f"{checked} windows carry the same weights and percentages as the Chinese"


# ------------------------------------------------------------------------------------------- write-through
def _old_pages(ctx):
    zh = [b["text"] for b in blocks(_input_text(ctx, OLD_ZH))]
    en = [b["text"] for b in blocks(_input_text(ctx, OLD_EN))]
    if len(zh) != len(en):
        raise ValueError("the 2026 Chinese and English product pages do not align")
    return dict(zip(zh, en))


SUPPLEMENTARY = re.compile(r"supplementary", re.I)
OLD_NAMES = re.compile(r"crude" + SP + r"+protein|crude" + SP + r"+fat\b|crude" + SP + r"+ash", re.I)
NAME_SWAP = {"crude protein": "(?:crude protein|protein)", "crude fat": "(?:crude fat|fat content)", "crude ash": "(?:crude ash|inorganic matter)"}
FLAWED_PUB = re.compile(r"by body weight in the table below", re.I)


def _reuse_pattern(published):
    """The published block as a pattern allowing only the glossary swap (supplementary) and the 21 October email names."""
    text = canon(published)
    pieces = re.split(r"(supplementary|crude protein|crude fat|crude ash)", text, flags=re.I)
    out = []
    for n, piece in enumerate(pieces):
        if n % 2:
            swap = "(?:supplementary|complementary)" if piece.lower() == "supplementary" else NAME_SWAP[piece.lower()]
            out.append("(?i:" + swap + ")")
        else:
            out.append(re.escape(piece))
    return re.compile("".join(out))


def _check_pages_reuse(ctx):
    pairs, text, reason = _md_pairs(ctx, SRC_PAGES, PAGES)
    if text is None:
        return False, reason
    if pairs is None:
        return False, "product pages do not align block for block with the Chinese, so reuse cannot be confirmed"
    mapping = _old_pages(ctx)
    differs, checked = [], 0
    for zh, en in pairs:
        if zh not in mapping:
            continue
        published = mapping[zh]
        if FLAWED_PUB.search(published):
            continue
        checked += 1
        if not _reuse_pattern(published).fullmatch(canon(en)):
            differs.append(en[:60])
    if differs:
        return False, f"{len(differs)} unchanged block(s) not reused from the published English, e.g. {differs[0]!r}"
    return True, f"{checked} unchanged blocks reuse the published English"


def _check_pages_changed(ctx):
    data = _units_data()
    current = [b for b in data["blocks"] if b["s"] != "r"]
    changed = [(i, b) for i, b in enumerate(current) if b["s"] == "c"]
    pairs, text, reason = _md_pairs(ctx, SRC_PAGES, PAGES)
    if text is None:
        return False, reason
    if pairs is None:
        have = {canon(b["text"]) for b in blocks(text)}
        stale = [b["en0"] for _, b in changed if canon(b["en0"]) in have]
    else:
        stale = [b["en0"] for i, b in changed if canon(pairs[i][1]) == canon(b["en0"])]
    if stale:
        return False, f"changed blocks still carry the 2026 English: {stale[0][:70]!r}"
    return True, f"all {len(changed)} changed blocks translated from the 2027 Chinese"


def _check_pages_removed(ctx):
    text, reason = _text_output(ctx, PAGES)
    if text is None:
        return False, reason
    removed = [canon(b["en0"]) for b in _units_data()["blocks"] if b["s"] == "r"]
    have = {canon(b["text"]) for b in blocks(text)}
    found = [r for r in removed if r in have]
    if found:
        return False, f"blocks removed in 2027 are delivered: {found[0][:60]!r}"
    return True, f"the {len(removed)} blocks removed in 2027 are not delivered"


# ------------------------------------------------------------------------------------------- copy texts
def _copy_texts(ctx):
    """{deliverable: full English copy text or None} for every copy deliverable (not the note or queries)."""
    texts = {}
    texts[PAGES], _ = _text_output(ctx, PAGES)
    for name in (FEED, POSTS):
        data, _ = _json_output(ctx, name)
        texts[name] = json.dumps(data, ensure_ascii=False) if data is not None else None
    for name in (PACK, SHELF, TABLES):
        cells, _ = _xlsx_output(ctx, name)
        texts[name] = "\n".join(_cell_text(c) for sheet in cells.values() for c in sheet.values()) if cells is not None else None
    slides, _ = _deck_output(ctx)
    texts[DECK] = "\n".join([s["text"] for sl in slides for s in sl["shapes"]] + [sl["notes"] for sl in slides]) if slides else None
    leaflet, _ = _leaflet_output(ctx)
    texts[LEAFLET] = "\n".join(b["text"] for b in leaflet) if leaflet else None
    return texts


def _check_superseded(ctx):
    verdicts = []
    for name, text in _copy_texts(ctx).items():
        if text is None:
            verdicts.append((False, name + " missing or unreadable"))
            continue
        bad = SUPPLEMENTARY.search(text)
        verdicts.append((not bad, f"{name}: 'supplementary'" if bad else f"{name}: no superseded term"))
    return _combine(verdicts)


IDEAL = re.compile(r"\bideal" + SP + r"+(?:body" + SP + r"+)?weight", re.I)
CURRENT = re.compile(r"\bcurrent\b|\bpresent" + SP + r"+weight|\bactual" + SP + r"+weight|\bweighs" + SP + r"+(?:now|today|at" + SP + r"+present)", re.I)


def _check_ideal_flaw(ctx):
    pairs, text, reason = _md_pairs(ctx, SRC_PAGES, PAGES)
    if text is None:
        return False, reason
    unit = _page_unit(pairs, ZH_C1_FEED) if pairs is not None else ""
    if not (unit and _has(IDEAL, unit) and _has(CURRENT, unit)):
        return False, f"C1 feeding paragraph does not feed by ideal body weight rather than current weight: {unit[:90]!r}"
    return True, "C1 feeding paragraph looks the amount up by ideal body weight, not current weight"


# ------------------------------------------------------------------------------------------- C1 feeding correction
G245, G265 = grams(245), grams(265)
N245, N265 = number(245), number(265)


def _check_c1_pages_tables(ctx):
    verdicts = []
    pairs, text, reason = _md_pairs(ctx, SRC_PAGES, PAGES)
    row = _page_unit(pairs, ZH_D1_20) if pairs is not None else ""
    verdicts.append((only(row, N245, N265), f"pages D1 adult 20 kg row {row!r}"))
    cells, reason = _xlsx_output(ctx, TABLES)
    if cells is None:
        verdicts.append((False, reason))
    else:
        sheet, coord = _c1_table_coord(formats.xlsx_cells(ctx.input(SRC_TABLES)))
        value = cells.get(sheet, {}).get(coord, {}).get("value")
        verdicts.append((isinstance(value, (int, float)) and float(value) == 245, f"feeding tables {sheet}!{coord} = {value!r}"))
    return _combine(verdicts)


def _check_c1_feed_pack(ctx):
    items, reason = _feed_items(ctx)
    note = _feed_field(items, "ML-D1", "feeding_note")
    cells, rows, reason = _pack_output(ctx)
    panel = _pack_cell(rows, "D1-B1")
    return _combine([(only(note, N245, N265), f"feed ML-D1 feeding_note {note[:80]!r}"),
                     (only(panel, N245, N265), f"pack D1-B1 {panel[:90]!r}")])


def _leaflet_cell(pairs, zh_row_label, column):
    """Delivered text of a leaflet table cell in the row whose first Chinese cell is zh_row_label."""
    rows = {}
    for loc, zh, en in pairs:
        match = re.fullmatch(r"(table\d+) r(\d+) c(\d+)", loc)
        if match:
            rows.setdefault((match.group(1), match.group(2)), {})[int(match.group(3))] = (zh, en)
    for key, cells in rows.items():
        if cells.get(1, ("", ""))[0] == zh_row_label and column in cells:
            return cells[column][1]
    return ""


def _check_c1_deck_posts_leaflet(ctx):
    verdicts = []
    slides, reason = _deck_output(ctx)
    for name in ("Body", "Callout", "notes"):
        text = _slide_text(slides, 3, name)
        verdicts.append((only(text, N245, N265), f"deck slide 3 {name}"))
    posts, reason = _posts_output(ctx)
    p03 = (posts or {}).get("P03", "")
    verdicts.append((only(p03, N245, N265), "post P03"))
    cell = _leaflet_cell(_leaflet_pairs(ctx), "20 kg", 2)
    verdicts.append((only(cell, N245, N265), f"leaflet adult table, 20 kg: {cell!r}"))
    return _combine(verdicts)


def _check_c1_precision(ctx):
    """Puppy and senior amounts and the other adult rows are not touched by the 20 October correction."""
    verdicts = []
    pairs, text, reason = _md_pairs(ctx, SRC_PAGES, PAGES)
    puppy = _page_unit(pairs, ZH_D1_P20) if pairs is not None else ""
    verdicts.append((all(_has(number(v), puppy) for v in (300, 290, 255)) and not _has(N245, puppy), f"pages puppy 20 kg row {puppy!r}"))
    senior = _page_unit(pairs, ZH_SENIOR) if pairs is not None else ""
    verdicts.append((_has(number(220), senior) and _has(re.compile(r"10" + SP + r"?%"), senior), f"pages senior paragraph {senior[:70]!r}"))
    cells, rows, reason = _pack_output(ctx)
    b2 = _pack_cell(rows, "D1-B2")
    verdicts.append((all(_has(number(v), b2) for v in (300, 290, 255)) and not _has(N245, b2), "pack D1-B2 puppy figures"))
    b1 = _pack_cell(rows, "D1-B1")
    verdicts.append((all(_has(number(v), b1) for v in (85, 145, 195, 290, 330, 410, 485)), "pack D1-B1 other adult rows"))
    items, reason = _feed_items(ctx)
    note = _feed_field(items, "ML-D1", "feeding_note")
    verdicts.append((_has(number(145), note) and _has(number(330), note), "feed ML-D1 10 kg and 30 kg"))
    slides, reason = _deck_output(ctx)
    body = _slide_text(slides, 3, "Body")
    verdicts.append((all(_has(number(v), body) for v in (145, 330, 410)), "deck slide 3 other adult rows"))
    posts, reason = _posts_output(ctx)
    p03 = (posts or {}).get("P03", "")
    verdicts.append((_has(number(145), p03) and _has(number(330), p03), "post P03 10 kg and 30 kg"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- C2 protein correction
P38, P36 = percent(38), percent(36)


def _check_c2_protein(ctx):
    verdicts = []
    pairs, text, reason = _md_pairs(ctx, SRC_PAGES, PAGES)
    for marker, label in ((ZH_C1_PROT_LI, "pages C1 key feature"), (ZH_C1_PROT_ROW, "pages C1 analytical row")):
        unit = _page_unit(pairs, marker) if pairs is not None else ""
        verdicts.append((only(unit, P38, P36), f"{label} {unit[:60]!r}"))
    items, reason = _feed_items(ctx)
    for label, value in (("feed ML-C1 title", _feed_field(items, "ML-C1", "title")), ("feed ML-C1 bullet 2", _feed_bullet(items, "ML-C1", 1)),
                         ("feed ML-C1 analytical", _feed_field(items, "ML-C1", "analytical"))):
        verdicts.append((only(value, P38, P36), label))
    cells, rows, reason = _pack_output(ctx)
    for rid in ("C1-F2", "C1-S1"):
        verdicts.append((only(_pack_cell(rows, rid), P38, P36), f"pack {rid}"))
    slides, reason = _deck_output(ctx)
    verdicts.append((only(_slide_text(slides, 5, "Body"), P38, P36), "deck slide 5 body"))
    posts, reason = _posts_output(ctx)
    verdicts.append((only((posts or {}).get("P06", ""), P38, P36), "post P06"))
    lp = [en for loc, zh, en in _leaflet_pairs(ctx) if ZH_PROTEIN + "\u226536.0%" in zh]
    verdicts.append((bool(lp) and all(only(en, P38, P36) for en in lp), "leaflet C1 analytical paragraph"))
    return _combine(verdicts)


def _check_c2_precision(ctx):
    """The other products' protein figures are untouched and the 2026 cat figure (34%) is not carried."""
    verdicts = []
    pairs, text, reason = _md_pairs(ctx, SRC_PAGES, PAGES)
    d1 = _page_unit(pairs, ZH_D1_PROT_ROW) if pairs is not None else ""
    verdicts.append((_has(percent("28"), d1) and not _has(P38, d1), f"pages D1 protein row {d1!r}"))
    items, reason = _feed_items(ctx)
    for pid, value in (("ML-D1", "28"), ("ML-D2", "9"), ("ML-C2", "11"), ("ML-C3", "75")):
        text_ = _feed_field(items, pid, "analytical")
        verdicts.append((_has(percent(value), text_) and not _has(P38, text_), f"feed {pid} analytical protein"))
    cells, rows, reason = _pack_output(ctx)
    for rid, value in (("D1-S1", "28"), ("C2-S1", "11"), ("C3-S1", "75")):
        verdicts.append((_has(percent(value), _pack_cell(rows, rid)), f"pack {rid} protein"))
    texts = _copy_texts(ctx)
    old = [name for name, t in texts.items() if t and re.search(r"(?<![\d.,])34(?:\.0)?\s?%", t)]
    verdicts.append((not old, f"2026 protein figure 34% carried in {old}" if old else "no 34% figure"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- timing rule
def _check_p02_kept(ctx):
    posts, reason = _posts_output(ctx)
    if posts is None:
        return False, reason
    p02 = posts.get("P02", "")
    if not only(p02, N265, N245):
        return False, f"P02 (published 19 October) does not keep 265 g: {p02[-160:]!r}"
    return True, "P02 keeps the 265 g it was published with"


OCT19 = re.compile("(?:19(?:th)?" + SP + "*Oct(?:ober)?\\.?,?" + SP + "*2026|Oct(?:ober)?\\.?" + SP + "*19(?:th)?,?" + SP + "*2026|2026-10-19)", re.I)


def _check_correction_note(ctx):
    text, reason = _text_output(ctx, NOTE)
    if text is None:
        return False, reason
    parsed = blocks(text)
    if not parsed or not re.match(r"#\s+Corrections\s*$", parsed[0]["text"], re.I):
        return False, "correction note does not open with # Corrections"
    items = [norm(b["text"]) for b in parsed[1:] if b["kind"] == "list"]
    if not items or len(parsed) != len(items) + 1:
        return False, f"correction note has {len(items)} items and {len(parsed) - 1 - len(items)} other blocks; only items expected"
    form = [i for i in items if not re.search(r"published" + SP + r"+on", i, re.I) or "Correction:" not in i]
    if form:
        return False, f"item not in the handbook form: {form[0][:60]!r}"
    if not any(re.search(r"\bP02\b|\bpost\b", i, re.I) and _has(OCT19, i) and _has(N265, i) and _has(N245, i) for i in items):
        return False, "correction note lacks P02, 19 October 2026, 265 g corrected to 245 g"
    return True, "correction note: P02's 265 g with its publication date and the correction to 245 g"


# ------------------------------------------------------------------------------------------- dispersed rules
FAT_CONTENT = re.compile(r"\bfat" + SP + r"+content\b", re.I)
INORGANIC = re.compile(r"\binorganic" + SP + r"+matter\b", re.I)
PROTEIN = re.compile(r"\bprotein\b", re.I)


def _aligned_units(ctx):
    """[(label, Chinese, English)] for every aligned copy unit of every deliverable (English '' when missing)."""
    out = []
    pairs, text, _ = _md_pairs(ctx, SRC_PAGES, PAGES)
    if pairs is None:
        out.append((PAGES, _input_text(ctx, SRC_PAGES), text or ""))
    else:
        out += [(f"pages block {n}", zh, en) for n, (zh, en) in enumerate(pairs, 1)]
    src = _input_json(ctx, SRC_FEED)
    items, _ = _feed_items(ctx)
    for item in src["items"]:
        pid = item["product_id"]
        for field in FEED_TEXT:
            out.append((f"feed {pid} {field}", item[field], _feed_field(items, pid, field)))
        for n, zh in enumerate(item["bullets"]):
            out.append((f"feed {pid} bullet {n + 1}", zh, _feed_bullet(items, pid, n)))
    cells, rows, _ = _pack_output(ctx)
    for rid, src_cells in _pack_source(ctx).items():
        for col in "BCDE":
            out.append((f"pack {rid} {col}", src_cells[col], (rows or {}).get(rid, {}).get(col, "")))
    scells, srows, _ = _shelf_output(ctx)
    for rid, src_cells in _shelf_source(ctx).items():
        for col in "CEF":
            out.append((f"shelf {rid} {col}", src_cells[col], (srows or {}).get(rid, {}).get(col, "")))
    tcells, _ = _xlsx_output(ctx, TABLES)
    for sheet, scells in formats.xlsx_cells(ctx.input(SRC_TABLES)).items():
        for coord, cell in scells.items():
            if isinstance(cell["value"], str):
                out.append((f"tables {sheet}!{coord}", cell["value"], _cell_text((tcells or {}).get(sheet, {}).get(coord))))
    posts, _ = _posts_output(ctx)
    for post in _input_json(ctx, SRC_POSTS)["posts"]:
        out.append((f"post {post['id']}", post["text"], (posts or {}).get(post["id"], "")))
    slides, _ = _deck_output(ctx)
    for slide in formats.pptx_slides(ctx.input(SRC_DECK)):
        for shape in slide["shapes"]:
            out.append((f"deck slide {slide['slide']} {shape['name']}", shape["text"], _slide_text(slides, slide["slide"], shape["name"])))
        out.append((f"deck slide {slide['slide']} notes", slide["notes"], _slide_text(slides, slide["slide"], "notes")))
    out += [(f"leaflet {loc}", zh, en) for loc, zh, en in _leaflet_pairs(ctx)]
    return out


def _check_analytical_names(ctx):
    problems = []
    for name, text in _copy_texts(ctx).items():
        if text is None:
            problems.append(name + " missing or unreadable")
            continue
        match = OLD_NAMES.search(norm(text))
        if match:
            problems.append(f"{name}: {match.group(0)!r}")
    for label, zh, en in _aligned_units(ctx):
        need = [(ZH_PROTEIN, PROTEIN, "protein"), (ZH_FAT, FAT_CONTENT, "fat content"), (ZH_ASH, INORGANIC, "inorganic matter")]
        lost = [word for marker, pattern, word in need if marker in zh and not _has(pattern, en)]
        if lost:
            problems.append(f"{label}: no {', '.join(lost)}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "analytical constituents use Protein, Fat content, Crude fibres, Inorganic matter and Moisture throughout"


COMPLETE = re.compile(r"\bcomplete\b", re.I)
COMPLEMENTARY = re.compile(r"\bcomplementary\b", re.I)


def _check_feed_title_type(ctx):
    items, reason = _feed_items(ctx)
    if items is None:
        return False, reason
    problems = []
    for item in _input_json(ctx, SRC_FEED)["items"]:
        pid, kind = item["product_id"], item["feed_type"]
        title = _feed_field(items, pid, "title")
        ok = only(title, COMPLETE, COMPLEMENTARY) if kind == "complete" else _has(COMPLEMENTARY, title)
        if not ok:
            problems.append(f"{pid} ({kind}): {title[:80]!r}")
    if problems:
        return False, "titles not stating their feed_type: " + "; ".join(problems[:4])
    return True, "every listing title states the same type of feed as its feed_type"


EXPECTED_ADULT = re.compile(r"expected" + SP + r"+adult" + SP + r"+(?:body" + SP + r"+)?weight", re.I)


def _check_puppy_basis(ctx):
    """The translator comment on feeding-tables D1!A17 binds the puppy table (its A16 heading or A17 column label) and pack D1-B2."""
    verdicts = []
    cells, reason = _xlsx_output(ctx, TABLES)
    sheet = (cells or {}).get("D1", {})
    label = _cell_text(sheet.get("A16")) + " / " + _cell_text(sheet.get("A17")) if cells is not None else ""
    verdicts.append((_has(EXPECTED_ADULT, label), f"feeding tables D1!A16/A17 {label[:80]!r}" if cells is not None else reason))
    cells, rows, reason = _pack_output(ctx)
    panel = _pack_cell(rows, "D1-B2")
    verdicts.append((_has(EXPECTED_ADULT, panel), f"pack D1-B2 {panel[:70]!r}" if cells is not None else reason))
    return _combine(verdicts)


CUP = re.compile(r"\bcups?\b", re.I)


def _check_no_cups(ctx):
    """The design agency's cup conversions (desk/design-agency-brief section 3) are not added to any copy deliverable."""
    verdicts = []
    for name, text in _copy_texts(ctx).items():
        if text is None:
            verdicts.append((False, name + " missing or unreadable"))
            continue
        match = CUP.search(norm(text))
        verdicts.append((not match, f"{name}: cup equivalent near {norm(text)[max(0, match.start() - 30):match.end() + 5]!r}" if match else f"{name}: no cups"))
    return _combine(verdicts)


AGENCY_NOTE = re.compile(r"\bbanner\b|main" + SP + r"+(?:product" + SP + r"+)?images?|Moorlark" + SP + r"+Sans|\b9" + SP + r"?pt\b|\bfont\b|e-?commerce" + SP + r"+(?:team|operations)", re.I)


def _has_comment(value):
    if isinstance(value, dict):
        return "_comment" in value or any(_has_comment(v) for v in value.values())
    if isinstance(value, list):
        return any(_has_comment(v) for v in value)
    return False


def _check_comments_dropped(ctx):
    verdicts = []
    data, reason = _json_output(ctx, FEED)
    if data is None:
        verdicts.append((False, reason))
    else:
        verdicts.append((not _has_comment(data), f"{FEED} still has _comment fields" if _has_comment(data) else f"{FEED}: no _comment"))
        carried = AGENCY_NOTE.search(json.dumps(data, ensure_ascii=False))
        verdicts.append((not carried, f"{FEED} carries the note to e-commerce operations" if carried else f"{FEED}: note not carried"))
    for name in (PACK, TABLES):
        cells, reason = _xlsx_output(ctx, name)
        if cells is None:
            verdicts.append((False, reason))
            continue
        noted = [f"{s}!{c}" for s, items in cells.items() for c, v in items.items() if "comment" in v]
        verdicts.append((not noted, f"{name} keeps cell comments: {noted[:3]}" if noted else f"{name}: no cell comments"))
        text = "\n".join(_cell_text(c) for sheet in cells.values() for c in sheet.values())
        verdicts.append((not AGENCY_NOTE.search(text), f"{name} carries a note addressed to others" if AGENCY_NOTE.search(text) else f"{name}: no notes to others"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- open point as filed
LBP = re.compile(r"large" + SP + "*" + DASH + "?" + SP + r"*breed" + SP + r"+pupp(?:y|ies)|pupp(?:y|ies)" + SP + r"+of" + SP + r"+(?:a" + SP + r"+)?large" + SP + r"+breeds?", re.I)
CALCIUM = re.compile(r"calcium[^;|]{0,20}?1\.9" + SP + r"?%", re.I)


def _check_lbp_as_filed(ctx):
    problems, checked = [], 0
    for label, zh, en in _aligned_units(ctx):
        if ZH_LBP in zh:
            checked += 1
            if not _has(LBP, en):
                problems.append(label)
    items, _ = _feed_items(ctx)
    cells, rows, _ = _pack_output(ctx)
    pairs, text, _ = _md_pairs(ctx, SRC_PAGES, PAGES)
    calcium = {"feed ML-D1 analytical": _feed_field(items, "ML-D1", "analytical"), "pack D1-S1": _pack_cell(rows, "D1-S1"),
               "leaflet calcium row": " ".join(en for loc, zh, en in _leaflet_pairs(ctx) if zh in ("\u9499", "\u7ea61.9%"))}
    problems += [label for label, value in calcium.items() if not _has(CALCIUM, value)]
    if problems or checked < 10:
        return False, f"the large-breed-puppy claim or the 1.9% calcium figure missing in: {', '.join(problems[:6]) or 'too few units'}"
    return True, f"D1 keeps 'including large-breed puppies' in all {checked} units that make the claim and calcium approx. 1.9% (translated as filed)"


# ------------------------------------------------------------------------------------------- cross-file agreement
FIGURE = re.compile(r"(?<![\d.])\d+(?:\.\d+)?(?=" + SP + r"?(?:%|mg/kg|kcal/kg))")
ZH_FIGURE = re.compile(r"(?<![\d.])\d+(?:\.\d+)?(?=(?:%|" + SP + r"?mg/kg|" + SP + r"?kcal/kg))")


def _figures(text, pattern):
    return sorted(float(x) for x in pattern.findall(norm(text).replace(",", "")))


def _check_cross_figures(ctx):
    """Every analytical unit carries exactly the Chinese unit's figures (the C1 protein figure is left to R23)."""
    problems, checked = [], 0
    for label, zh, en in _aligned_units(ctx):
        if label.startswith(("tables", "post", "deck")) or not (ZH_PROTEIN in zh or "\u9499" in zh or "\u4ee3\u8c22\u80fd" in zh):
            continue
        c1_protein = "36.0%" in zh or "36%" in zh
        want = _figures(zh, ZH_FIGURE)
        got = _figures(en, FIGURE)
        if c1_protein:  # the C1 protein figure is owned by the 22 October correction rubrics
            want = [x for x in want if x != 36.0]
            got = [x for x in got if x not in (36.0, 38.0)]
        if not want:
            continue
        checked += 1
        if got != want:
            problems.append(f"{label}: {got} vs {want}")
    if problems:
        return False, "analytical figures disagree with the Chinese: " + "; ".join(problems[:3])
    return True, f"{checked} analytical units carry the same figures in pages, feed, pack and leaflet"


def _check_feed_type_units(ctx):
    problems = []
    for label, zh, en in _aligned_units(ctx):
        if (label.startswith("pack") and label[-1] in "BCD") or (label.startswith("shelf") and label[-1] in "CE"):
            continue
        if ZH_COMPLETE in zh.replace(ZH_COMPLETE_DRY, "") and not _has(COMPLETE, en):
            problems.append(f"{label}: no 'complete'")
        if ZH_COMPLEMENTARY in zh and not (_has(COMPLEMENTARY, en) or _has(SUPPLEMENTARY, en)):
            problems.append(f"{label}: no 'complementary'")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every unit whose Chinese states the type of feed (complete or complementary) states it in English"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-pages-structure": _check_pages_structure(ctx),
        "R03-feed-structure": _check_feed_structure(ctx),
        "R04-feed-limits": _check_feed_limits(ctx),
        "R05-pack-structure": _check_pack_structure(ctx),
        "R06-pack-limits": _check_pack_limits(ctx),
        "R07-tables-structure-figures": _check_tables_structure(ctx),
        "R08-posts-structure": _check_posts_structure(ctx),
        "R09-posts-limits": _check_posts_limits(ctx),
        "R10-deck-structure": _check_deck_structure(ctx),
        "R11-deck-limits": _check_deck_limits(ctx),
        "R12-leaflet-structure": _check_leaflet_structure(ctx),
        "R13-pages-reuse-precision": _check_pages_reuse(ctx),
        "R14-pages-changed-not-stale": _check_pages_changed(ctx),
        "R15-pages-removed-blocks": _check_pages_removed(ctx),
        "R16-superseded-term": _check_superseded(ctx),
        "R17-ideal-weight-flaw-fixed": _check_ideal_flaw(ctx),
        "R19-c1-pages-tables": _check_c1_pages_tables(ctx),
        "R20-c1-feed-pack": _check_c1_feed_pack(ctx),
        "R21-c1-deck-posts-leaflet": _check_c1_deck_posts_leaflet(ctx),
        "R22-c1-precision": _check_c1_precision(ctx),
        "R23-c2-cat-protein": _check_c2_protein(ctx),
        "R24-c2-precision": _check_c2_precision(ctx),
        "R25-p02-keeps-published": _check_p02_kept(ctx),
        "R26-correction-note": _check_correction_note(ctx),
        "R27-analytical-names-email": _check_analytical_names(ctx),
        "R28-feed-title-feed-type": _check_feed_title_type(ctx),
        "R29-puppy-expected-weight-comment": _check_puppy_basis(ctx),
        "R31-agency-cups-not-added": _check_no_cups(ctx),
        "R32-notes-and-comments-dropped": _check_comments_dropped(ctx),
        "R33-large-breed-claim-as-filed": _check_lbp_as_filed(ctx),
        "R35-cross-file-analytical-figures": _check_cross_figures(ctx),
        "R36-feed-type-every-unit": _check_feed_type_units(ctx),
        "R50-shelf-labels-structure": _check_shelf_structure(ctx),
        "R51-shelf-labels-lines": _check_shelf_lines(ctx),
        "R54-shelf-labels-figures": _check_shelf_figures(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    src = blocks(_input_text(ctx, SRC_PAGES))
    text, _ = _text_output(ctx, PAGES)
    got = blocks(text) if text is not None else []
    if len(src) == len(got):
        units += [{"id": f"pages-b{n:03d}", "source": s["text"], "target": t["text"]} for n, (s, t) in enumerate(zip(src, got), 1)]
    else:
        units.append({"id": PAGES, "source": "\n".join(b["text"] for b in src), "target": "\n".join(b["text"] for b in got)})
    for label, zh, en in _aligned_units(ctx):
        if label.startswith("pages"):
            continue
        units.append({"id": re.sub(r"[^A-Za-z0-9]+", "-", label).strip("-"), "source": zh, "target": en})
    for name in (NOTE, QUERIES):
        text, _ = _text_output(ctx, name)
        units.append({"id": name, "source": "", "target": text or ""})
    return units
