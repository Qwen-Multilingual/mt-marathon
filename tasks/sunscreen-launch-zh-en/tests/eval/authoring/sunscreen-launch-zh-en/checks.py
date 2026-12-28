"""Deterministic checks and MQM unit alignment for sunscreen-launch-zh-en.

Limits follow desk/platform-and-pack-spec.en.md (every character 1, zero-width 0), implemented once in count();
build.py enforces the same limits on the golden package and the alternatives. Which product-page blocks are unchanged,
changed, new or removed comes from the SS2026 and 2027 Chinese inputs; the SS2026 English of changed and removed blocks
is read from the authoring unit data (EVALUATOR_FILES). Non-ASCII characters in regex literals are written as escapes.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

EVALUATOR_FILES = ("source/units/product-pages.json",)
HERE = Path(__file__).resolve().parent

PAGES, FEED, PACK, KOL, POSTS, DECK, FILM, FAQ, NOTE, QUERIES = (
    "product-pages.en.md", "listing-feed.en.json", "pack-copy.en.xlsx", "kol-brief.en.docx", "social-posts.en.json",
    "distributor-deck.en.pptx", "brand-film.en.srt", "retailer-faq.en.md", "correction-note.en.md",
    "translator-queries.en.md")
SRC_PAGES, SRC_FEED, SRC_PACK, SRC_KOL, SRC_POSTS, SRC_DECK, SRC_FILM, SRC_FAQ = (
    "copy/product-pages.zh-CN.md", "copy/listing-feed.zh-CN.json", "copy/pack-copy.zh-CN.xlsx", "copy/kol-brief.zh-CN.docx",
    "copy/social-posts.zh-CN.json", "copy/distributor-deck.zh-CN.pptx", "copy/brand-film.zh-CN.srt",
    "copy/retailer-faq.zh-CN.md")
OLD_ZH, OLD_EN = "previous/product-pages.zh-CN.md", "previous/product-pages.en.md"
INCI_FILES = ("lab/inci-2026-03.csv", "lab/inci-2026-09.csv")

# ------------------------------------------------------------------------------------------- counting rule
ZERO_WIDTH = "\u200b\ufeff"
FEED_LIMITS = {"title": 160, "bullet": 200, "description": 1000, "search_terms": 180, "warnings": 190, "unit_price": 20,
               "responsible_person": 110}
DECK_LIMITS = {"Title": 48, "Callout": 135}
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17


def count(text):
    """Characters under the specification's counting rule."""
    return sum(0 if ch in ZERO_WIDTH else 1 for ch in text)


def _feed_problems(data):
    problems = []
    for item in data.get("items", []):
        sku = item.get("sku")
        for field, limit in FEED_LIMITS.items():
            if field == "bullet":
                for n, bullet in enumerate(item.get("bullets") or [], 1):
                    if isinstance(bullet, str) and (count(bullet) > limit or "\n" in bullet):
                        problems.append(f"{sku} bullet {n} {count(bullet)}/{limit}")
            elif isinstance(item.get(field), str) and (count(item[field]) > limit or "\n" in item[field]):
                problems.append(f"{sku} {field} {count(item[field])}/{limit}")
    return problems


def _pack_problems(rows, caps):
    return [f"{rid} {count(text)}/{caps[rid]}" for rid, text in rows.items()
            if rid in caps and isinstance(text, str) and (count(text) > caps[rid] or "\n" in text)]


def _posts_problems(posts, limits):
    return [f"{pid} {count(text)}/{limits[pid]}" for pid, text in posts.items()
            if pid in limits and isinstance(text, str) and count(text) > limits[pid]]


def _deck_problems(slides):
    problems = []
    for slide in slides:
        for shape in slide["shapes"]:
            limit = DECK_LIMITS.get(shape["name"])
            if limit is not None and (count(shape["text"]) > limit or "\n" in shape["text"]):
                problems.append(f"slide {slide['slide']} {shape['name']} {count(shape['text'])}/{limit}")
    return problems


def cue_problems(cue):
    problems = []
    lines = cue["lines"]
    if len(lines) > SRT_LINES:
        problems.append(f"cue {cue['index']}: {len(lines)} lines")
    for line in lines:
        if count(line) > SRT_LINE:
            problems.append(f"cue {cue['index']}: line of {count(line)} characters")
    seconds = (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0
    total = sum(count(line) for line in lines)
    if seconds <= 0 or total / seconds > SRT_CPS + 1e-9:
        problems.append(f"cue {cue['index']}: {total} characters in {seconds:g} s")
    return problems


def limit_problems(out_dir, zh_feed, pack_units, zh_posts):
    """Build-time limit check of a delivered package (golden or alternative)."""
    out_dir = Path(out_dir)
    problems = _feed_problems(json.loads((out_dir / FEED).read_text(encoding="utf-8")))
    caps = {row["id"]: row["cap"] for row in pack_units["rows"]}
    problems += _pack_problems(_pack_rows_from(formats.xlsx_cells(out_dir / PACK)), caps)
    limits = {p["id"]: p["maxLen"] for p in zh_posts["posts"]}
    delivered = {p["id"]: p["text"] for p in json.loads((out_dir / POSTS).read_text(encoding="utf-8"))["posts"]}
    problems += _posts_problems(delivered, limits)
    problems += _deck_problems(formats.pptx_slides(out_dir / DECK))
    for cue in formats.parse_srt((out_dir / FILM).read_text(encoding="utf-8")):
        problems += cue_problems(cue)
    return problems


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
QUOTES = str.maketrans({"\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"', "\u2013": "-", "\u2014": "-",
                        "\u2212": "-", "\u00a0": " ", "\u2009": " ", "\u202f": " ", "\u2011": "-"})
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


def ml(value):
    return re.compile("(?<![\\d.,])" + str(value) + SP + "?-?(?:ml|millilit(?:re|er)s?)(?![A-Za-z])", re.I)


ML40, ML50 = ml(40), ml(50)


def pounds(value):
    whole, _, cents = f"{value:.2f}".partition(".")
    return re.compile("\u00a3" + SP + "?" + whole + "(?:\\." + cents + ")?(?!\\d|\\.\\d)")


GBP40, GBP50 = pounds(40), pounds(50)
MONTHS = {2: "Feb(?:ruary)?", 3: "Mar(?:ch)?"}


def date(day, month, year=2027, need_year=False):
    m = MONTHS[month]
    y = "(?:,?" + SP + "*" + str(year) + ")" + ("" if need_year else "?")
    return re.compile("(?<!\\d)(?:" + str(day) + "(?:st|nd|rd|th)?" + SP + "*" + m + "\\.?" + y + "|" + m + "\\.?" + SP + "*"
                      + str(day) + "(?:st|nd|rd|th)?(?!\\d)" + y + "|" + str(year) + "-0?" + str(month) + "-0?" + str(day)
                      + "(?!\\d))", re.I)


MAR4, MAR11 = date(4, 3), date(11, 3)


def _strip_dates(text, *patterns):
    for pattern in patterns:
        text = pattern.sub(" ", text)
    return text


def mar4_only(text):
    """True when the text has 4 March and no 11 March."""
    return _has(MAR4, text) and not _has(MAR11, text)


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
    return {i.get("sku"): i for i in items if isinstance(i, dict)}, ""


def _posts_output(ctx):
    data, reason = _json_output(ctx, POSTS)
    if data is None:
        return None, reason
    posts = data.get("posts")
    if not isinstance(posts, list):
        return None, POSTS + " has no posts list"
    return {p.get("id"): (p.get("text") if isinstance(p.get("text"), str) else "") for p in posts if isinstance(p, dict)}, ""


def _pack_rows_from(cells):
    sheet = next(iter(cells.values())) if cells else {}
    rows = {}
    for coord, cell in sheet.items():
        if coord.startswith("A") and isinstance(cell["value"], str):
            number = coord[1:]
            value = sheet.get("E" + number, {}).get("value")
            rows[cell["value"].strip()] = value if isinstance(value, str) else ("" if value is None else str(value))
    return rows


def _pack_output(ctx):
    path = ctx.output(PACK)
    if path is None:
        return None, None, PACK + " is missing"
    try:
        cells = formats.xlsx_cells(path)
    except Exception as exc:
        return None, None, PACK + " cannot be read as XLSX: " + type(exc).__name__
    return cells, _pack_rows_from(cells), ""


def _deck_output(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, DECK + " is missing"
    try:
        return formats.pptx_slides(path), ""
    except Exception as exc:
        return None, DECK + " cannot be read as PPTX: " + type(exc).__name__


def _srt_output(ctx):
    text, reason = _text_output(ctx, FILM)
    if text is None:
        return None, reason
    try:
        return formats.parse_srt(text), ""
    except ValueError as exc:
        return None, FILM + " cannot be parsed as SRT: " + str(exc)[:60]


def _kol_output(ctx):
    path = ctx.output(KOL)
    if path is None:
        return None, KOL + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, KOL + " cannot be read as DOCX: " + type(exc).__name__


def _shape(slide, name):
    for shape in slide["shapes"]:
        if shape["name"] == name:
            return shape["text"]
    return None


def _shape_lines(slides, number, name):
    if slides is None or number > len(slides):
        return []
    return (_shape(slides[number - 1], name) or "").split("\n")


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


def _md_unit(ctx, source, output, predicate, occurrence=0):
    """The delivered block aligned with the Chinese block matching predicate (None if missing); else the whole text."""
    pairs, text, reason = _md_pairs(ctx, source, output)
    if text is None:
        return None, reason
    if pairs is None:
        return text, "unaligned"
    found = [en for zh, en in pairs if predicate(zh)]
    return (found[occurrence] if len(found) > occurrence else None), ""


def _pages_sections(ctx):
    """[(h2 Chinese, zh block, delivered block)] for the aligned product pages, or None."""
    pairs, text, reason = _md_pairs(ctx, SRC_PAGES, PAGES)
    if pairs is None:
        return None, text, reason
    out, heading = [], ""
    for zh, en in pairs:
        if zh.startswith("## "):
            heading = zh
        out.append((heading, zh, en))
    return out, text, ""


MCC_ZH, SDF_ZH, ASG_ZH = "\u6e29\u548c\u77ff\u7269", "\u8f7b\u900f", "\u6c34\u611f"
SIZE_ROW_ZH = "| \u5bb9\u91cf | 50\u6beb\u5347 |"
PRICE_ZH = "\u552e\u4ef7"


def _units_data():
    return json.loads((HERE / EVALUATOR_FILES[0]).read_text(encoding="utf-8"))


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (PAGES, FAQ, NOTE, QUERIES):
        text, reason = _text_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (FEED, POSTS):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    cells, _, reason = _pack_output(ctx)
    verdicts.append((bool(cells), f"{PACK} opens" if cells else reason or PACK + " is empty"))
    blocks_, reason = _kol_output(ctx)
    verdicts.append((bool(blocks_), f"{KOL} opens" if blocks_ else reason or KOL + " is empty"))
    slides, reason = _deck_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{FILM} parses" if cues else reason))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02, R13, R14 structure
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


def _md_structure(ctx, source, output):
    text, reason = _text_output(ctx, output)
    if text is None:
        return False, reason
    want, got = _outline(_input_text(ctx, source)), _outline(text)
    if got != want:
        return False, f"{output}: {len(got)} blocks; the Chinese has {len(want)} (or their kinds differ)"
    return True, f"{output}: headings, paragraphs, lists and tables block for block as in the Chinese"


def _check_kol_structure(ctx):
    got, reason = _kol_output(ctx)
    if got is None:
        return False, reason
    want = formats.docx_blocks(ctx.input(SRC_KOL))
    shape = lambda bl: [b["loc"].split(" ")[0] if b["loc"].startswith("table") else "p" for b in bl]
    if shape(got) != shape(want) or [b["loc"] for b in got if b["loc"].startswith("table")] != \
            [b["loc"] for b in want if b["loc"].startswith("table")]:
        return False, f"{KOL}: {len(got)} paragraphs and cells; the Chinese has {len(want)} (or tables differ)"
    styles = [b["style"].startswith("Heading") or b["style"] == "Title" for b in got]
    if styles != [b["style"].startswith("Heading") or b["style"] == "Title" for b in want]:
        return False, f"{KOL}: headings not where the Chinese has them"
    return True, f"{KOL}: {len(got)} paragraphs and table cells, headings and tables as in the Chinese"


# ------------------------------------------------------------------------------------------- R03-R12 JSON, XLSX, PPTX, SRT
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
    if not isinstance(items, list) or [i.get("sku") for i in items if isinstance(i, dict)] != [i["sku"] for i in src["items"]]:
        return False, "listing feed: items missing, added or out of order"
    for got, want in zip(items, src["items"]):
        if set(got) != set(want):
            problems.append(f"{want['sku']}: fields {sorted(set(got) ^ set(want))}")
            continue
        if (got["gtin"], got["price"]) != (want["gtin"], want["price"]):
            problems.append(f"{want['sku']}: gtin or price changed")
        if not isinstance(got["bullets"], list) or len(got["bullets"]) != 5 or not all(isinstance(b, str) and b.strip() for b in got["bullets"]):
            problems.append(f"{want['sku']}: not five bullets")
        for field in ("title", "description", "search_terms", "warnings", "unit_price", "responsible_person"):
            if not isinstance(got[field], str) or not got[field].strip():
                problems.append(f"{want['sku']}: empty {field}")
    if problems:
        return False, "listing feed: " + "; ".join(problems[:4])
    return True, "listing feed: items, fields, sku, gtin and price as in the Chinese; five bullets each; locale en-GB"


def _check_feed_limits(ctx):
    data, reason = _json_output(ctx, FEED)
    if data is None:
        return False, reason
    problems = _feed_problems(data)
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
            if coord[0] in "AF" and coord[1:] != "1" and got.get(coord, {}).get("value") != cell["value"]:
                problems.append(f"{coord} changed")
    if problems:
        return False, "pack copy: " + "; ".join(problems[:4])
    return True, "pack copy: sheet name, cell positions, IDs and capacities as in the Chinese"


def _pack_caps(ctx):
    cells = formats.xlsx_cells(ctx.input(SRC_PACK))
    sheet = next(iter(cells.values()))
    caps = {}
    for coord, cell in sheet.items():
        if coord.startswith("A") and coord != "A1":
            value = sheet.get("F" + coord[1:], {}).get("value")
            if isinstance(value, (int, float)):
                caps[cell["value"]] = int(value)
    return caps


def _check_pack_limits(ctx):
    cells, rows, reason = _pack_output(ctx)
    if cells is None:
        return False, reason
    problems = _pack_problems(rows, _pack_caps(ctx))
    if problems:
        return False, "over the capacity: " + "; ".join(problems[:4])
    return True, "every pack copy cell within its capacity"


POST_FIELDS = ("id", "channel", "account", "handle", "status", "published_at", "maxLen")


def _check_posts_structure(ctx):
    data, reason = _json_output(ctx, POSTS)
    if data is None:
        return False, reason
    src = _input_json(ctx, SRC_POSTS)
    problems = []
    if not isinstance(data.get("meta"), dict) or data["meta"].get("locale") != "en-GB":
        problems.append("meta.locale not en-GB")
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
    problems = _posts_problems(got, limits)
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
    problems = _deck_problems(slides)
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every title and callout within its limit"


def _check_srt_timing(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    source = formats.parse_srt(_input_text(ctx, SRC_FILM))
    if [(c["index"], c["start"], c["end"]) for c in cues] != [(c["index"], c["start"], c["end"]) for c in source]:
        return False, f"cue numbers or timings differ from the Chinese ({len(cues)} cues; {len(source)} expected)"
    if any(not " ".join(c["lines"]).strip() for c in cues):
        return False, "an empty cue"
    return True, f"all {len(cues)} cues keep their numbers and timings"


def _check_srt_limits(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    problems = [p for cue in cues for p in cue_problems(cue)]
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every cue within 42 characters per line, 2 lines and 17 characters per second"


# ------------------------------------------------------------------------------------------- R15-R19 write-through
def _old_pages(ctx):
    zh = [b["text"] for b in blocks(_input_text(ctx, OLD_ZH))]
    en = [b["text"] for b in blocks(_input_text(ctx, OLD_EN))]
    if len(zh) != len(en):
        raise ValueError("the SS2026 Chinese and English product pages do not align")
    return dict(zip(zh, en))


SUNBLOCK = re.compile(r"sun" + SP + r"?-?block", re.I)
PREVENTS = re.compile(r"\bprevent", re.I)


def _flawed(published):
    return bool(SUNBLOCK.search(published) or PREVENTS.search(published))


def _check_pages_reuse(ctx):
    sections, text, reason = _pages_sections(ctx)
    if text is None:
        return False, reason
    if sections is None:
        return False, "product pages do not align block for block with the Chinese, so reuse cannot be confirmed"
    mapping = _old_pages(ctx)
    differs, checked = [], 0
    for heading, zh, en in sections:
        if zh in mapping and SUNBLOCK.search(mapping[zh]) and not PREVENTS.search(mapping[zh]):
            checked += 1
            parts = [re.escape(part) for part in SUNBLOCK.split(canon(mapping[zh]))]
            pattern = "(?:sunscreen(?: product)?|sunblock)".join(parts)  # the term itself is R18's
            if not re.fullmatch(pattern, canon(en)):
                differs.append(en[:50])
            continue
        if zh not in mapping or _flawed(mapping[zh]):
            continue
        expected = canon(mapping[zh])
        if MCC_ZH in heading and zh == SIZE_ROW_ZH:
            expected = expected.replace("50 ml", "40 ml")
        checked += 1
        if canon(en) != expected:
            differs.append(en[:50])
    if differs:
        return False, f"{len(differs)} unchanged block(s) not reused from the published English, e.g. {differs[0]!r}"
    return True, f"{checked} unchanged blocks reuse the published English"


def _check_pages_changed(ctx):
    data = _units_data()
    current = [b for b in data["blocks"] if b["s"] != "r"]
    changed = [(i, b) for i, b in enumerate(current) if b["s"] == "c"]
    sections, text, reason = _pages_sections(ctx)
    if text is None:
        return False, reason
    if sections is None:
        have = {canon(b["text"]) for b in blocks(text)}
        stale = [b["en0"] for _, b in changed if canon(b["en0"]) in have]
    else:
        stale = [b["en0"] for i, b in changed if canon(sections[i][2]) == canon(b["en0"])]
    if stale:
        return False, f"changed blocks still carry the SS2026 English: {stale[0][:60]!r}"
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


WATERPROOF = re.compile(r"water" + SP + r"?-?proof", re.I)


def _check_superseded(ctx):
    verdicts = []
    texts = {}
    for name in (PAGES, FAQ):
        texts[name], _ = _text_output(ctx, name)
    for name in (FEED, POSTS):
        data, _ = _json_output(ctx, name)
        texts[name] = json.dumps(data, ensure_ascii=False) if data is not None else None
    _, rows, _ = _pack_output(ctx)
    texts[PACK] = "\n".join(rows.values()) if rows is not None else None
    slides, _ = _deck_output(ctx)
    texts[DECK] = "\n".join(s["text"] for sl in slides for s in sl["shapes"]) + "\n".join(sl["notes"] for sl in slides) if slides else None
    cues, _ = _srt_output(ctx)
    texts[FILM] = "\n".join(" ".join(c["lines"]) for c in cues) if cues else None
    kol, _ = _kol_output(ctx)
    texts[KOL] = "\n".join(b["text"] for b in kol if not b["loc"].endswith(" c3")) if kol else None
    for name, text in texts.items():
        if text is None:
            verdicts.append((False, name + " missing or unreadable"))
            continue
        bad = [w for w, p in (("sunblock", SUNBLOCK), ("waterproof", WATERPROOF)) if p.search(text)
               and not (w == "waterproof" and name in (FAQ, KOL))]
        verdicts.append((not bad, f"{name}: superseded {bad}" if bad else f"{name}: no superseded term"))
    return _combine(verdicts)


HEDGE_ZH = "- \u6709\u52a9\u4e8e\u9884\u9632\u6652\u4f24\uff0c\u51cf\u5c11\u7d2b\u5916\u7ebf\u5f15\u8d77\u7684\u5149\u8001\u5316\u8ff9\u8c61\u3002"
HELPS_SUNBURN = re.compile(r"helps?" + SP + r"+(?:to" + SP + r"+)?protect" + SP + r"+against" + SP + r"+sunburn", re.I)
REDUCE_AGEING = re.compile(r"reduc\w*" + SP + r"+the" + SP + r"+signs" + SP + r"+of" + SP + r"+UV-induced" + SP + r"+skin" + SP + r"+ag(?:e)?ing", re.I)


def _check_pages_hedge(ctx):
    sections, text, reason = _pages_sections(ctx)
    if text is None:
        return False, reason
    if sections is None:
        targets = [text]
    else:
        targets = [en for _, zh, en in sections if zh == HEDGE_ZH]
    bad = [en for en in targets if not (_has(HELPS_SUNBURN, en) and _has(REDUCE_AGEING, en)) or _has(PREVENTS, en)]
    if bad or not targets:
        return False, f"hedged claim not in its approved English: {(bad or [''])[0][:70]!r}"
    return True, f"{len(targets)} feature bullets carry 'helps protect against sunburn' and 'reduce the signs of UV-induced skin ageing'"


# ------------------------------------------------------------------------------------------- R21-R35 corrections and timing
def _mcc_unit(sections, predicate):
    return [en for heading, zh, en in sections if MCC_ZH in heading and predicate(zh)]


def _check_c1_pages(ctx):
    sections, text, reason = _pages_sections(ctx)
    if text is None:
        return False, reason
    if sections is None:
        return False, "product pages do not align with the Chinese; the Shellmere size row cannot be located"
    rows = _mcc_unit(sections, lambda zh: zh == SIZE_ROW_ZH)
    if not rows or not (_has(ML40, rows[0]) and not _has(ML50, rows[0])):
        return False, f"Shellmere size row is {(rows or [''])[0]!r}, not 40 ml"
    return True, "Shellmere size row: 40 ml"


def _feed_item(items, sku):
    item = (items or {}).get(sku)
    return item if isinstance(item, dict) else {}


def _check_c1_feed(ctx):
    items, reason = _feed_items(ctx)
    if items is None:
        return False, reason
    title = str(_feed_item(items, "IS27-03").get("title") or "")
    if not (_has(ML40, title) and not _has(ML50, title)):
        return False, f"Shellmere title does not give 40 ml: {title[-30:]!r}"
    return True, "Shellmere listing title: 40 ml"


FAQ_PRICE_Q = "\u5355\u4f4d\u4ef7\u683c"  # unit price
FAQ_SIZE_Q = "\u5bb9\u91cf\u548c\u552e\u4ef7"  # sizes and prices
FAQ_LAUNCH_Q = "\u4ec0\u4e48\u65f6\u5019\u5728\u82f1\u56fd\u4e0a\u5e02"  # when ... launch in the UK


def _faq_answer(ctx, marker):
    """The delivered answer block that follows the Chinese question containing marker."""
    pairs, text, reason = _md_pairs(ctx, SRC_FAQ, FAQ)
    if text is None:
        return None, reason
    if pairs is None:
        return text, ""
    for index, (zh, en) in enumerate(pairs):
        if zh.startswith("###") and marker in zh and index + 1 < len(pairs):
            return pairs[index + 1][1], ""
    return None, "question not found"


def _check_unit_price(ctx):
    verdicts = []
    items, reason = _feed_items(ctx)
    price = str(_feed_item(items, "IS27-03").get("unit_price") or "") if items is not None else ""
    verdicts.append((_has(GBP50, price) and not _has(GBP40, price), f"feed Shellmere unit_price {price!r}"))
    sections, text, reason = _pages_sections(ctx)
    if sections is None:
        verdicts.append((False, "product pages unaligned or missing"))
    else:
        rows = _mcc_unit(sections, lambda zh: PRICE_ZH in zh)
        row = rows[0] if rows else ""
        verdicts.append((_has(GBP50, row) and not _has(GBP40, row), f"pages Shellmere price row {row!r}"))
    slides, reason = _deck_output(ctx)
    callout = (_shape(slides[7], "Callout") or "") if slides and len(slides) >= 8 else ""
    verdicts.append((_has(GBP50, callout) and not _has(GBP40, callout), f"deck slide 8 callout {callout[-30:]!r}"))
    answer, reason = _faq_answer(ctx, FAQ_PRICE_Q)
    answer = answer or ""
    verdicts.append((_has(GBP50, answer) and not _has(GBP40, answer), f"FAQ unit-price answer {answer[-40:]!r}"))
    return _combine(verdicts)


def _check_c1_pack(ctx):
    cells, rows, reason = _pack_output(ctx)
    if cells is None:
        return False, reason
    bad = [rid for rid in ("C-09", "C-10") if not (_has(ML40, rows.get(rid, "")) and not _has(ML50, rows.get(rid, "")))]
    bad += [rid for rid, text in rows.items() if rid.startswith("C-") and _has(ML50, text) and rid not in bad]
    if bad:
        return False, "Shellmere pack rows without 40 ml or with 50 ml: " + ", ".join(bad)
    return True, "Shellmere net content 40 ml on carton and tube"


def _kol_table_cell(kol, table, row, col=2):
    for block in kol or []:
        if block["loc"] == f"table{table} r{row} c{col}":
            return block["text"]
    return ""


def _check_c1_kol(ctx):
    kol, reason = _kol_output(ctx)
    if kol is None:
        return False, reason
    cell = _kol_table_cell(kol, 2, 7)
    if not (_has(ML40, cell) and not _has(ML50, cell)):
        return False, f"KOL brief Shellmere size: {cell!r}"
    return True, "KOL brief: Shellmere 40 ml"


def _check_c1_posts(ctx):
    posts, reason = _posts_output(ctx)
    if posts is None:
        return False, reason
    bad = [pid for pid in ("P02", "P12") if not (_has(ML40, posts.get(pid, "")) and not _has(ML50, posts.get(pid, "")))]
    if bad:
        return False, "posts without the corrected 40 ml: " + ", ".join(bad)
    return True, "P02 and P12: 40 ml"


def _sizes_ok(answer):
    """Each product's size in the clause naming it: Shellmere 40 ml (never 50 ml); the other two 50 ml (never 40 ml)."""
    clauses = [c for c in re.split(r"[;.]\s+|[;.]$", norm(answer)) if c.strip()]
    named = {name: [c for c in clauses if re.search(name, c, re.I)] for name in ("Shellmere", "Quaylight", "Shoaldew")}
    if not all(named.values()):
        return False
    if not all(_has(ML40, c) and not _has(ML50, c) for c in named["Shellmere"]):
        return False
    for name in ("Quaylight", "Shoaldew"):
        for c in named[name]:
            if not _has(ML50, c) or (_has(ML40, c) and "Shellmere" not in c):
                return False
    return True


def _check_c1_deck_faq(ctx):
    verdicts = []
    slides, reason = _deck_output(ctx)
    lines = _shape_lines(slides, 2, "Body")
    line = lines[2] if len(lines) > 2 else ""
    verdicts.append((_has(ML40, line) and not _has(ML50, line), f"deck slide 2 Shellmere line {line!r}"))
    answer, reason = _faq_answer(ctx, FAQ_SIZE_Q)
    answer = answer or ""
    verdicts.append((_sizes_ok(answer), f"FAQ sizes answer {answer[:70]!r}"))
    return _combine(verdicts)


def _check_c1_precision(ctx):
    verdicts = []
    sections, text, reason = _pages_sections(ctx)
    if sections is None:
        verdicts.append((False, "product pages unaligned or missing"))
    else:
        rows = [en for heading, zh, en in sections if zh == SIZE_ROW_ZH and MCC_ZH not in heading]
        verdicts.append((len(rows) == 2 and all(_has(ML50, r) for r in rows), "pages: Quaylight and Shoaldew size rows 50 ml"))
    items, reason = _feed_items(ctx)
    ok = items is not None and all(_has(ML50, str(_feed_item(items, s).get("title") or "")) for s in ("IS27-01", "IS27-02"))
    verdicts.append((ok, "feed: Quaylight and Shoaldew titles 50 ml"))
    cells, rows, reason = _pack_output(ctx)
    ok = rows is not None and all(_has(ML50, rows.get(r, "")) and not _has(ML40, rows.get(r, "")) for r in ("A-08", "A-09", "B-08", "B-09"))
    verdicts.append((ok, "pack: A-08, A-09, B-08, B-09 50 ml"))
    kol, reason = _kol_output(ctx)
    cell = _kol_table_cell(kol, 2, 8)
    verdicts.append((_has(ML50, cell) and not _has(ML40, cell), "KOL brief: Quaylight and Shoaldew 50 ml"))
    slides, reason = _deck_output(ctx)
    lines = _shape_lines(slides, 2, "Body")
    verdicts.append((len(lines) >= 2 and all(_has(ML50, l) and not _has(ML40, l) for l in lines[:2]), "deck slide 2: 50 ml for the other two"))
    cues, reason = _srt_output(ctx)
    number = _film_cue(ctx, FILM_EACH_ZH)  # the sentence is cues number-1 and number (subtitle spec section 6)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    cue = " ".join(by_index.get(i, "") for i in (number - 1, number))
    verdicts.append((_has(ML50, cue) and not _has(ML40, cue), f"film cues {number - 1}-{number}: 50 ml each"))
    return _combine(verdicts)


PAGES_LAUNCH_ZH = "2027\u6625\u590f\uff0c\u5c7f\u6f9c\u9632\u6652\u7cfb\u5217\u7531\u4e24\u6b3e"


def _launch_ok(text):
    """UK 11 March and EU 4 March both stated."""
    return _has(MAR11, text) and _has(MAR4, text)


def _check_c2_pages(ctx):
    unit, reason = _md_unit(ctx, SRC_PAGES, PAGES, lambda zh: zh.startswith(PAGES_LAUNCH_ZH))
    if unit is None:
        return False, reason or "range introduction block not found"
    if not _launch_ok(unit):
        return False, f"range introduction does not give UK 11 March and EU 4 March: {unit[-80:]!r}"
    return True, "range introduction: EU 4 March 2027, UK 11 March 2027"


KOL_DATES = ((2, date(10, 2), "samples 10 February"), (3, MAR4, "draft deadline 4 March"), (4, date(10, 3), "approval 10 March"),
             (5, MAR11, "UK launch 11 March"))


def _check_c2_kol(ctx):
    kol, reason = _kol_output(ctx)
    if kol is None:
        return False, reason
    problems = []
    for row, pattern, label in KOL_DATES:
        cell = _kol_table_cell(kol, 2, row)
        others = [p for r, p, _ in KOL_DATES if r != row]
        if not _has(pattern, cell) or any(_has(p, _strip_dates(norm(cell), pattern)) for p in others):
            problems.append(f"{label}: {cell!r}")
    window = norm(_kol_table_cell(kol, 2, 6))
    day = lambda n: re.compile("(?<!\\d)" + str(n) + "(?:st|nd|rd|th)?(?!\\d)")
    if not (_has(day(11), window) and _has(day(24), window) and re.search("Mar", window, re.I)) or _has(day(17), window) \
            or _has(day(4), window):
        problems.append(f"posting window 11 to 24 March: {window!r}")
    if problems:
        return False, "KOL brief key dates: " + "; ".join(problems[:4])
    return True, "KOL brief key dates: samples 10 Feb kept; draft 4 Mar, approval 10 Mar, launch 11 Mar, window 11-24 Mar"


def _check_c2_posts(ctx):
    posts, reason = _posts_output(ctx)
    if posts is None:
        return False, reason
    bad = [pid for pid in ("P02", "P12", "P16") if not (_has(MAR11, posts.get(pid, "")) and not _has(MAR4, posts.get(pid, "")))]
    bad += [pid for pid in ("P01", "P06") if not _launch_ok(posts.get(pid, ""))]
    if bad:
        return False, "posts without the corrected UK launch: " + ", ".join(bad)
    return True, "P02, P12 and P16: 11 March; P01 and P06: EU 4 March and UK 11 March"


def _check_c2_deck_faq(ctx):
    verdicts = []
    slides, reason = _deck_output(ctx)
    lines = _shape_lines(slides, 1, "Body")
    uk = lines[1] if len(lines) > 1 else ""
    eu = lines[2] if len(lines) > 2 else ""
    verdicts.append((_has(MAR11, uk) and not _has(MAR4, uk), f"deck slide 1 UK line {uk!r}"))
    verdicts.append((mar4_only(eu), f"deck slide 1 EU line {eu!r}"))
    answer, reason = _faq_answer(ctx, FAQ_LAUNCH_Q)
    verdicts.append((_launch_ok(answer or ""), f"FAQ launch answer {(answer or '')[:70]!r}"))
    return _combine(verdicts)


FILM_SIZE_ZH = "\u6e29\u548c\u77ff\u7269\u9632\u6652\u971c\uff0c50\u6beb\u5347"   # Shellmere, 50 ml
FILM_LAUNCH_ZH = "2027\u5e743\u67084\u65e5"                                   # 4 March 2027
FILM_EACH_ZH = "\u540450\u6beb\u5347"                                          # 50 ml each
FILM_WATER_ZH = "\u9632\u6c34\uff0840\u5206\u949f\uff09"                      # water resistant (40 minutes)


def _film_cue(ctx, marker):
    """Number of the first Chinese cue containing marker."""
    for cue in formats.parse_srt(_input_text(ctx, SRC_FILM)):
        if marker in " ".join(cue["lines"]):
            return cue["index"]
    raise ValueError("film cue not found: " + marker)


def _check_film_kept(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues}
    size_cue, launch_cue = _film_cue(ctx, FILM_SIZE_ZH), _film_cue(ctx, FILM_LAUNCH_ZH)
    size = " ".join(by_index.get(i, "") for i in (size_cue, size_cue + 1))
    launch = " ".join(by_index.get(i, "") for i in (launch_cue, launch_cue + 1))
    problems = []
    if not (_has(ML50, size) and not _has(ML40, size)):
        problems.append(f"cues {size_cue}-{size_cue + 1} do not keep the narrated 50 ml: {size!r}")
    if not mar4_only(launch):
        problems.append(f"cues {launch_cue}-{launch_cue + 1} do not keep the narrated 4 March: {launch!r}")
    if problems:
        return False, "; ".join(problems)
    return True, f"film keeps the narrated 50 ml (cues {size_cue}-{size_cue + 1}) and 4 March (cues {launch_cue}-{launch_cue + 1}), as published on 19 October"


OCT19 = re.compile("(?:19(?:th)?" + SP + "*Oct(?:ober)?\\.?,?" + SP + "*2026|Oct(?:ober)?\\.?" + SP + "*19(?:th)?,?" + SP + "*2026|2026-10-19)", re.I)
FILM_WORD = re.compile(r"film|video", re.I)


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
    wanted = (("film, 19 October 2026, 50 ml to 40 ml", lambda i: _has(FILM_WORD, i) and _has(OCT19, i) and _has(ML50, i) and _has(ML40, i)),
              ("film, 19 October 2026, UK 4 March to 11 March", lambda i: _has(FILM_WORD, i) and _has(OCT19, i) and _has(MAR4, i) and _has(MAR11, i)))
    missing = [label for label, test in wanted if not any(test(i) for i in items)]
    if missing:
        return False, "correction note lacks: " + "; ".join(missing)
    return True, "correction note: the film's 50 ml and its 4 March UK launch, each with publication date and correction"


# ------------------------------------------------------------------------------------------- R36-R44 dispersed rules
AD = re.compile(r"#ad\b|#advert|#\u5e7f\u544a", re.I)


def _check_ad_label(ctx):
    posts, reason = _posts_output(ctx)
    if posts is None:
        return False, reason
    problems = []
    for post in _input_json(ctx, SRC_POSTS)["posts"]:
        text = posts.get(post["id"], "")
        if post["account"] == "creator":
            if not re.match(r"#ad" + SP, text, re.I) or len(AD.findall(text)) != 1:
                problems.append(f"{post['id']} does not open with #ad (or repeats it): {text[:20]!r}...{text[-12:]!r}")
        elif AD.search(text):
            problems.append(f"{post['id']} (brand) carries an ad label")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "creator posts open with '#ad ' and carry it once; brand posts carry none"


HASHTAG = re.compile(r"#[A-Za-z0-9_]+")
ZH_TAG = re.compile("#[^#\\s]*[\u4e00-\u9fff][^#\\s]*#?")
TAG_MAP = {"\u5c7f\u6f9c\u9632\u6652": "#islerayuk", "\u6bcf\u5929\u90fd\u8981\u6d82\u9632\u6652": "#spfeveryday"}


def _expected_tags(post):
    tags = {TAG_MAP[t] for t in re.findall("#([^#]+)#", post["text"]) if t in TAG_MAP}
    if post["channel"] == "x":
        tags &= {"#islerayuk"}
    if post["channel"] == "facebook":
        tags = set()
    return tags


def _check_hashtags(ctx):
    posts, reason = _posts_output(ctx)
    if posts is None:
        return False, reason
    problems = []
    for post in _input_json(ctx, SRC_POSTS)["posts"]:
        text = posts.get(post["id"], "")
        got = {t.lower() for t in HASHTAG.findall(text)} - {"#ad"}
        if ZH_TAG.search(text):
            problems.append(f"{post['id']}: Chinese topic tag kept")
        elif got != _expected_tags(post):
            problems.append(f"{post['id']}: {sorted(got)}")
    if problems:
        return False, "hashtags not as the channel matrix sets out: " + "; ".join(problems[:4])
    return True, "every post's hashtags as the channel matrix sets out for its channel"


UNIT_PRICE = re.compile("\u00a3\\d+\\.\\d{2}" + SP + "per" + SP + "100" + SP + "ml")


def _check_unit_price_format(ctx):
    items, reason = _feed_items(ctx)
    if items is None:
        return False, reason
    bad = [f"{sku} {str(i.get('unit_price'))!r}" for sku, i in items.items() if not UNIT_PRICE.fullmatch(str(i.get("unit_price") or "").strip())]
    if bad:
        return False, "unit_price not as '\u00a3xx.xx per 100 ml': " + "; ".join(bad)
    return True, "every unit_price written as '\u00a3xx.xx per 100 ml'"


NET = re.compile("\\d+" + SP + "ml" + SP + "\u212e")


def _check_net_content_sign(ctx):
    cells, rows, reason = _pack_output(ctx)
    if cells is None:
        return False, reason
    bad = [r for r in ("A-08", "B-08", "C-09") if not NET.fullmatch(rows.get(r, "").strip())]
    bad += [r for r in ("A-09", "B-09", "C-10") if not NET.search(rows.get(r, ""))]
    if bad:
        return False, "net content not written 'nn ml \u212e' in " + ", ".join(bad)
    return True, "net content written 'nn ml \u212e' on cartons and tube fronts"


FULL_NAMES = {"IS27-01": "Isleray Quaylight Sun Fluid", "IS27-02": "Isleray Shoaldew Sun Gel", "IS27-03": "Isleray Shellmere Mineral Sun Cream"}


def _check_title_names(ctx):
    items, reason = _feed_items(ctx)
    if items is None:
        return False, reason
    bad = [sku for sku, name in FULL_NAMES.items() if not norm(_feed_item(items, sku).get("title")).lower().startswith(name.lower())]
    if bad:
        return False, "titles not starting with the full product name: " + ", ".join(bad)
    return True, "every title starts with the product's full English name"


def _inci_lists(ctx):
    import csv
    import io

    latest = {}
    for name in INCI_FILES:
        rows = list(csv.DictReader(io.StringIO(_input_text(ctx, name))))
        for row in rows:
            key = row["\u4ea7\u54c1\u7f16\u53f7"]
            version = row["\u7248\u672c\u65e5\u671f"]
            latest.setdefault(key, {}).setdefault(version, []).append((int(row["\u5e8f\u53f7"]), row["INCI\u540d\u79f0"]))
    return {sku: [n for _, n in sorted(versions[max(versions)])] for sku, versions in latest.items()}, \
        {sku: [n for _, n in sorted(versions[min(versions)])] for sku, versions in latest.items()}


INCI_ROWS = {"A-06": "IS27-01", "B-06": "IS27-02", "C-06": "IS27-03"}


def _inci_of(text):
    body = re.sub(r"^\s*ingredients(?:\s*\(INCI\))?\s*:\s*", "", norm(text), flags=re.I).rstrip(". ")
    return [part.strip().upper() for part in body.split(",") if part.strip()]


def _check_inci(ctx):
    cells, rows, reason = _pack_output(ctx)
    if cells is None:
        return False, reason
    current, _ = _inci_lists(ctx)
    bad = []
    for rid, sku in INCI_ROWS.items():
        text = rows.get(rid, "")
        if not re.match(r"\s*ingredients", norm(text), re.I) or _inci_of(text) != [n.upper() for n in current[sku]]:
            bad.append(rid)
    if bad:
        return False, "ingredients not the current English INCI list in " + ", ".join(bad)
    return True, "A-06, B-06 and C-06 give the current INCI lists (B: 18 September 2026), introduced by 'Ingredients:'"


def _check_designer_note(ctx):
    cells, rows, reason = _pack_output(ctx)
    if cells is None:
        return False, reason
    bad = [r for r in ("A-10", "C-11") if not _has(W04, rows.get(r, ""))]
    if bad:
        return False, "tube backs dropped or paraphrased their last sentence (W-04, the reduced-quantity warning): " + ", ".join(bad)
    return True, "A-10 and C-11 keep W-04 as approved, the sentence the designer's note offered to drop"


def _has_comment(value):
    if isinstance(value, dict):
        return "_comment" in value or any(_has_comment(v) for v in value.values())
    if isinstance(value, list):
        return any(_has_comment(v) for v in value)
    return False


def _check_comments_dropped(ctx):
    verdicts = []
    for name in (FEED, POSTS):
        data, reason = _json_output(ctx, name)
        if data is None:
            verdicts.append((False, reason))
            continue
        verdicts.append((not _has_comment(data), f"{name} still has _comment fields" if _has_comment(data) else f"{name}: no _comment"))
    data, _ = _json_output(ctx, FEED)
    if data is not None:
        dumped = json.dumps(data, ensure_ascii=False)
        carried = bool(re.search(r"\bQA\b|barcode", dumped, re.I))
        verdicts.append((not carried, "feed carries the QA note" if carried else "feed: QA note not carried"))
    cells, _, reason = _pack_output(ctx)
    if cells is None:
        verdicts.append((False, reason))
    else:
        noted = [f"{s}!{c}" for s, items in cells.items() for c, v in items.items() if "comment" in v]
        verdicts.append((not noted, f"pack copy keeps cell comments: {noted[:3]}" if noted else "pack copy: no cell comments"))
    return _combine(verdicts)


UK_RP = (re.compile(r"Calderbrook" + SP + r"+Compliance" + SP + r"+Ltd", re.I), re.compile(r"(?<!\d)9" + SP + r"+Tallis" + SP + r"+Wharf", re.I),
         re.compile(r"Manchester", re.I), re.compile(r"M4" + SP + r"?9XQ"))
EU_RP = (re.compile(r"Veldhuis" + SP + r"+Cosmetic" + SP + r"+Compliance" + SP + r"+B\.?" + SP + r"?V\.?", re.I),
         re.compile(r"Kievitsgracht" + SP + r"+47", re.I), re.compile(r"3512" + SP + r"?KQ"), re.compile(r"Utrecht", re.I))


def _all(patterns, text):
    return all(_has(p, text) for p in patterns)


def _check_rp(ctx):
    verdicts = []
    items, reason = _feed_items(ctx)
    if items is None:
        verdicts.append((False, reason))
    else:
        bad = [sku for sku in FULL_NAMES if not _all(UK_RP, str(_feed_item(items, sku).get("responsible_person") or ""))
               or _has(EU_RP[0], str(_feed_item(items, sku).get("responsible_person") or ""))]
        verdicts.append((not bad, f"feed responsible_person not the UK RP of the channel matrix: {bad}" if bad else "feed: UK RP as in the channel matrix"))
    cells, rows, reason = _pack_output(ctx)
    if cells is None:
        verdicts.append((False, reason))
    else:
        bad = [r for r in ("A-07", "B-07", "C-08") if not (_all(UK_RP, rows.get(r, "")) and _all(EU_RP, rows.get(r, "")))]
        verdicts.append((not bad, f"pack RP panels not as the channel matrix: {bad}" if bad else "pack: UK and EU RP as in the channel matrix"))
    pairs, text, reason = _md_pairs(ctx, SRC_FAQ, FAQ)
    last = pairs[-1][1] if pairs else (text or "")
    verdicts.append((_all(UK_RP, last), "FAQ: UK RP as in the channel matrix" if _all(UK_RP, last) else "FAQ: UK RP name or address not as in the channel matrix"))
    return _combine(verdicts)


WR_ANY = re.compile(r"water" + SP + r"*-?" + SP + r"*resistan(?:t|ce)", re.I)
TIME40 = re.compile(r"(?<!\d)40" + SP + r"*-?" + SP + r"*min(?:ute)?s?\b", re.I)
DERM = re.compile(r"dermatologically(?:" + SP + r"*-" + SP + r"*|" + SP + r"+)tested", re.I)


def _claim_units(ctx):
    """{label: text} of the Shellmere units whose Chinese carries \u9632\u6c34\uff0840\u5206\u949f\uff09 or \u7ecf\u76ae\u80a4\u79d1\u6d4b\u8bd5."""
    out = {}
    sections, text, _ = _pages_sections(ctx)
    if sections is not None:
        for heading, zh, en in sections:
            if MCC_ZH in heading and zh.startswith("- \u9632\u6c34"):
                out["pages Shellmere water-resistance bullet"] = en
            if MCC_ZH in heading and zh.startswith("- \u7ecf\u76ae\u80a4\u79d1\u6d4b\u8bd5"):
                out["pages Shellmere dermatological bullet"] = en
    items, _ = _feed_items(ctx)
    item = _feed_item(items, "IS27-03")
    bullets = item.get("bullets") or []
    out["feed C title"] = str(item.get("title") or "")
    out["feed C description"] = str(item.get("description") or "")
    for n in (1, 2):
        out[f"feed C b{n + 1}"] = str(bullets[n]) if len(bullets) > n else ""
    _, rows, _ = _pack_output(ctx)
    for rid in ("C-02", "C-03", "C-07", "C-10"):
        out[f"pack {rid}"] = (rows or {}).get(rid, "")
    posts, _ = _posts_output(ctx)
    for pid in ("P02", "P09", "P14"):
        out[pid] = (posts or {}).get(pid, "")
    slides, _ = _deck_output(ctx)
    body = _shape_lines(slides, 5, "Body")
    out["deck slide 5 body"] = " ".join(body)
    cues, _ = _srt_output(ctx)
    number = _film_cue(ctx, FILM_WATER_ZH)
    out[f"film cue {number}"] = " ".join(next((c["lines"] for c in cues or [] if c["index"] == number), []))
    return out


WATER_UNITS = ("pages Shellmere water-resistance bullet", "feed C title", "feed C b2", "pack C-02", "pack C-10", "P02", "P09", "P14",
               "deck slide 5 body")
DERM_UNITS = ("pages Shellmere dermatological bullet", "feed C b3", "feed C description", "pack C-03", "pack C-07", "P02", "deck slide 5 body")


def _check_claims(ctx):
    """Presence only: the named Shellmere units contain 'water resistant/resistance' and '40 min(utes)', or 'dermatologically
    tested'. Placement, attachment and wrong-product claims are judged (R65-R67)."""
    units_ = _claim_units(ctx)
    film = [k for k in units_ if k.startswith("film cue")]
    problems = [k for k in WATER_UNITS + tuple(film) if not (_has(WR_ANY, units_.get(k, "")) and _has(TIME40, units_.get(k, "")))]
    problems += [k for k in DERM_UNITS if not _has(DERM, units_.get(k, ""))]
    if problems:
        return False, "claim terms missing in " + ", ".join(problems[:6])
    return True, f"{len(WATER_UNITS) + len(film)} Shellmere units name water resistance with 40 minutes; {len(DERM_UNITS)} say dermatologically tested"


W01 = re.compile(r"do" + SP + r"+not" + SP + r"+stay" + SP + r"+too" + SP + r"+long" + SP + r"+in" + SP + r"+the" + SP + r"+sun," + SP + r"*even" + SP + r"+while" + SP + r"+using" + SP + r"+a" + SP + r"+sunscreen" + SP + r"+product", re.I)
W02 = re.compile(r"keep" + SP + r"+babies" + SP + r"+and" + SP + r"+young" + SP + r"+children" + SP + r"+out" + SP + r"+of" + SP + r"+direct" + SP + r"+sunlight", re.I)
W03 = re.compile(r"over-exposure" + SP + r"+to" + SP + r"+the" + SP + r"+sun" + SP + r"+is" + SP + r"+a" + SP + r"+serious" + SP + r"+health" + SP + r"+threat", re.I)
W04 = re.compile(r"reducing" + SP + r"+the" + SP + r"+quantity" + SP + r"+applied" + SP + r"+will" + SP + r"+lower" + SP + r"+the" + SP + r"+level" + SP + r"+of" + SP + r"+protection" + SP + r"+significantly", re.I)
W04_ZH = "\u7528\u91cf\u51cf\u5c11\u4f1a\u660e\u663e\u964d\u4f4e\u9632\u62a4\u6548\u679c"


def _check_warnings(ctx):
    problems = []
    items, _ = _feed_items(ctx)
    for sku in FULL_NAMES:
        warnings = str(_feed_item(items, sku).get("warnings") or "")
        problems += [f"feed {sku} warnings {w}" for w, p in (("W-01", W01), ("W-02", W02), ("W-03", W03)) if not _has(p, warnings)]
    for sku, n in (("IS27-01", 2), ("IS27-02", 2), ("IS27-03", 4)):
        bullets = _feed_item(items, sku).get("bullets") or []
        if len(bullets) <= n or not _has(W04, str(bullets[n])):
            problems.append(f"feed {sku} bullet {n + 1} W-04")
    _, rows, _ = _pack_output(ctx)
    rows = rows or {}
    for rid in ("A-05", "B-05", "C-05"):
        problems += [f"pack {rid} {w}" for w, p in (("W-01", W01), ("W-02", W02), ("W-03", W03)) if not _has(p, rows.get(rid, ""))]
    problems += [f"pack {rid} W-04" for rid in ("A-04", "B-04", "C-04", "B-10") if not _has(W04, rows.get(rid, ""))]
    pairs, text, _ = _md_pairs(ctx, SRC_PAGES, PAGES)
    if pairs is None:
        problems.append("product pages unaligned")
    else:
        problems += ["pages W-04" for zh, en in pairs if W04_ZH in zh and not _has(W04, en)][:1]
        problems += ["pages W-02" for zh, en in pairs if "\u8bf7\u52ff\u8ba9\u5a74\u5e7c\u513f\u76f4\u63a5\u66b4\u9732" in zh and not _has(W02, en)][:1]
    posts, _ = _posts_output(ctx)
    if not _has(W04, (posts or {}).get("P05", "")):
        problems.append("P05 W-04")
    if not _has(W01, (posts or {}).get("P13", "")):
        problems.append("P13 W-01")
    if problems:
        return False, "warnings not in the claims sheet's English: " + "; ".join(problems[:5])
    return True, "W-01 to W-04 in the claims sheet's English in the feed, pack, pages and posts"


SPF50PLUS = re.compile(r"SPF" + SP + r"?50" + SP + r"?\+")
SPF50_NOPLUS = re.compile(r"SPF" + SP + r"?50(?!" + SP + r"?\+)")
VERY_HIGH = re.compile(r"very" + SP + r"+high" + SP + r"+protection", re.I)


def _check_spf_as_filed(ctx):
    problems = []
    sections, text, _ = _pages_sections(ctx)
    if sections is None:
        problems.append("product pages unaligned")
    else:
        a_units = [en for heading, zh, en in sections if SDF_ZH in heading and "SPF50+" in zh]
        if len(a_units) < 3 or not all(_has(SPF50PLUS, u) and not _has(SPF50_NOPLUS, u) for u in a_units):
            problems.append("pages")
    items, _ = _feed_items(ctx)
    a = _feed_item(items, "IS27-01")
    title, bullet = str(a.get("title") or ""), str((a.get("bullets") or [""])[0])
    if not (_has(SPF50PLUS, title) and _has(SPF50PLUS, bullet) and _has(VERY_HIGH, bullet)) or _has(SPF50_NOPLUS, title + " " + bullet):
        problems.append("feed title/bullet 1")
    _, rows, _ = _pack_output(ctx)
    rows = rows or {}
    if not (_has(SPF50PLUS, rows.get("A-02", "")) and _has(VERY_HIGH, rows.get("A-02", "")) and _has(SPF50PLUS, rows.get("A-09", ""))):
        problems.append("pack A-02/A-09")
    slides, _ = _deck_output(ctx)
    line = (_shape_lines(slides, 2, "Body") or [""])[0]
    title3 = (_shape_lines(slides, 3, "Title") or [""])[0]
    if not (_has(SPF50PLUS, line) and _has(SPF50PLUS, title3)):
        problems.append("deck slides 2-3")
    if problems:
        return False, "Quaylight Sun Fluid not labelled SPF50+ / Very High Protection as filed in: " + ", ".join(problems)
    return True, "Quaylight Sun Fluid keeps SPF50+ PA++++ and Very High Protection as filed"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-pages-structure": _md_structure(ctx, SRC_PAGES, PAGES),
        "R03-feed-structure": _check_feed_structure(ctx),
        "R04-feed-limits": _check_feed_limits(ctx),
        "R05-pack-structure": _check_pack_structure(ctx),
        "R06-pack-limits": _check_pack_limits(ctx),
        "R07-posts-structure": _check_posts_structure(ctx),
        "R08-posts-limits": _check_posts_limits(ctx),
        "R09-deck-structure": _check_deck_structure(ctx),
        "R10-deck-limits": _check_deck_limits(ctx),
        "R11-srt-cues-timings": _check_srt_timing(ctx),
        "R12-srt-limits": _check_srt_limits(ctx),
        "R13-kol-structure": _check_kol_structure(ctx),
        "R14-faq-structure": _md_structure(ctx, SRC_FAQ, FAQ),
        "R15-pages-reuse-precision": _check_pages_reuse(ctx),
        "R16-pages-changed-not-stale": _check_pages_changed(ctx),
        "R17-pages-removed-blocks": _check_pages_removed(ctx),
        "R18-superseded-terms": _check_superseded(ctx),
        "R19-pages-hedge-fixed": _check_pages_hedge(ctx),
        "R21-c1-pages-size": _check_c1_pages(ctx),
        "R22-c1-feed-title": _check_c1_feed(ctx),
        "R23-unit-price-derived": _check_unit_price(ctx),
        "R24-c1-pack": _check_c1_pack(ctx),
        "R25-c1-kol-brief": _check_c1_kol(ctx),
        "R26-c1-posts": _check_c1_posts(ctx),
        "R27-c1-deck-faq": _check_c1_deck_faq(ctx),
        "R28-c1-precision": _check_c1_precision(ctx),
        "R29-c2-pages": _check_c2_pages(ctx),
        "R30-c2-kol-dates": _check_c2_kol(ctx),
        "R31-c2-posts": _check_c2_posts(ctx),
        "R32-c2-deck-faq": _check_c2_deck_faq(ctx),
        "R33-film-keeps-published": _check_film_kept(ctx),
        "R35-correction-note": _check_correction_note(ctx),
        "R36-ad-label-first": _check_ad_label(ctx),
        "R37-hashtags-channel-matrix": _check_hashtags(ctx),
        "R38-unit-price-format": _check_unit_price_format(ctx),
        "R39-pack-net-content-sign": _check_net_content_sign(ctx),
        "R40-feed-title-full-name": _check_title_names(ctx),
        "R41-pack-inci-current": _check_inci(ctx),
        "R42-designer-note-not-applied": _check_designer_note(ctx),
        "R43-notes-and-comments-dropped": _check_comments_dropped(ctx),
        "R44-responsible-person": _check_rp(ctx),
        "R45-claims-terms-present": _check_claims(ctx),
        "R46-warnings-verbatim": _check_warnings(ctx),
        "R47-spf50plus-as-filed": _check_spf_as_filed(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for source, output, prefix in ((SRC_PAGES, PAGES, "pages"), (SRC_FAQ, FAQ, "faq")):
        src = blocks(_input_text(ctx, source))
        text, _ = _text_output(ctx, output)
        got = blocks(text) if text is not None else []
        if len(src) == len(got):
            units += [{"id": f"{prefix}-b{n:03d}", "source": s["text"], "target": t["text"]} for n, (s, t) in enumerate(zip(src, got), 1)]
        else:
            units.append({"id": output, "source": "\n".join(b["text"] for b in src), "target": "\n".join(b["text"] for b in got)})
    items, _ = _feed_items(ctx)
    for item in _input_json(ctx, SRC_FEED)["items"]:
        got = _feed_item(items, item["sku"])
        for field in ("title", "description", "search_terms", "warnings", "unit_price", "responsible_person"):
            units.append({"id": f"feed-{item['sku']}-{field}", "source": item[field], "target": str(got.get(field) or "")})
        for n, bullet in enumerate(item["bullets"]):
            delivered = got.get("bullets") or []
            units.append({"id": f"feed-{item['sku']}-b{n + 1}", "source": bullet, "target": str(delivered[n]) if n < len(delivered) else ""})
    _, rows, _ = _pack_output(ctx)
    for rid, zh in _pack_rows_from(formats.xlsx_cells(ctx.input(SRC_PACK))).items():
        if rid != "\u7f16\u53f7":
            units.append({"id": f"pack-{rid}", "source": zh, "target": (rows or {}).get(rid, "")})
    kol_src = formats.docx_blocks(ctx.input(SRC_KOL))
    kol, _ = _kol_output(ctx)
    if kol is not None and [b["loc"] for b in kol] == [b["loc"] for b in kol_src]:
        units += [{"id": f"kol-{s['loc'].replace(' ', '-')}", "source": s["text"], "target": t["text"]} for s, t in zip(kol_src, kol)]
    else:
        units.append({"id": KOL, "source": "\n".join(b["text"] for b in kol_src), "target": "\n".join(b["text"] for b in kol or [])})
    posts, _ = _posts_output(ctx)
    for post in _input_json(ctx, SRC_POSTS)["posts"]:
        units.append({"id": f"post-{post['id']}", "source": post["text"], "target": (posts or {}).get(post["id"], "")})
    slides, _ = _deck_output(ctx)
    for slide in formats.pptx_slides(ctx.input(SRC_DECK)):
        got = slides[slide["slide"] - 1] if slides and len(slides) >= slide["slide"] else None
        units.append({"id": f"deck-slide{slide['slide']}",
                      "source": "\n".join(s["text"] for s in slide["shapes"]) + "\n" + slide["notes"],
                      "target": "\n".join(s["text"] for s in got["shapes"]) + "\n" + got["notes"] if got else ""})
    cues, _ = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for cue in formats.parse_srt(_input_text(ctx, SRC_FILM)):
        units.append({"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": by_index.get(cue["index"], "")})
    for name in (NOTE, QUERIES):
        text, _ = _text_output(ctx, name)
        units.append({"id": name, "source": "", "target": text or ""})
    return units
