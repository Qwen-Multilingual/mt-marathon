"""Deterministic checks and MQM unit alignment for transit-tour-zh-en.

Limits follow desk/platform-spec.en.md (every character 1, zero-width 0), implemented once in count(); build.py
enforces the same limits on the golden package and the alternatives. Which itinerary-page blocks are unchanged, changed,
new or removed comes from the 2026 and 2027 Chinese inputs; the 2026 English of changed and removed blocks is read from
the authoring unit data (EVALUATOR_FILES). Non-ASCII characters in regex literals are written as escapes. Regex here
only tests presence of required wording and forms; meaning, negation and actors are judged.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

EVALUATOR_FILES = ("source/units/itinerary-pages.json",)
HERE = Path(__file__).resolve().parent

PAGES, FEED, DECK, FILM, POSTS, FAQ, MATRIX, NOTE, QUERIES = (
    "itinerary-pages.en.md", "listing-feed.en.json", "trade-deck.en.pptx", "campaign-film.en.srt", "social-posts.en.json",
    "traveller-faq.en.md", "port-matrix.en.xlsx", "correction-note.en.md", "translator-queries.en.md")
SRC_PAGES, SRC_FEED, SRC_DECK, SRC_FILM, SRC_POSTS, SRC_FAQ, SRC_MATRIX = (
    "products/itinerary-pages.zh-CN.md", "products/listing-feed.zh-CN.json", "products/trade-deck.zh-CN.pptx",
    "products/campaign-film.zh-CN.srt", "products/social-posts.zh-CN.json", "products/traveller-faq.zh-CN.md",
    "ops/port-matrix.zh-CN.xlsx")
OLD_ZH, OLD_EN = "previous/itinerary-pages.zh-CN.md", "previous/itinerary-pages.en.md"

# ------------------------------------------------------------------------------------------- counting rule
ZERO_WIDTH = "\u200b\ufeff"
FEED_LIMITS = {"title": 225, "highlight": 180, "inclusions": 250, "exclusions": 170, "eligibility": 295, "ports": 95,
               "price_line": 125, "booking_note": 265}
DECK_LIMITS = {"Title": 52, "Callout": 170}
MATRIX_CAPS = {"B": 42, "C": 40, "D": 40, "E": 40, "F": 110, "G": 168, "H": 125, "I": 112}
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17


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
        for field, limit in FEED_LIMITS.items():
            if field == "highlight":
                for n, text in enumerate(item.get("highlights") or [], 1):
                    if _over(text, limit):
                        problems.append(f"{pid} highlight {n} {count(text)}/{limit}")
            elif _over(item.get(field), limit):
                problems.append(f"{pid} {field} {count(item[field])}/{limit}")
    return problems


def posts_problems(posts, limits):
    return [f"{pid} {count(text)}/{limits[pid]}" for pid, text in posts.items()
            if pid in limits and isinstance(text, str) and count(text) > limits[pid]]


def deck_problems(slides):
    problems = []
    for slide in slides:
        for shape in slide["shapes"]:
            limit = DECK_LIMITS.get(shape["name"])
            if limit is not None and _over(shape["text"], limit):
                problems.append(f"slide {slide['slide']} {shape['name']} {count(shape['text'])}/{limit}")
    return problems


def matrix_problems(rows):
    return [f"{code} {col} {count(text)}/{cap}" for code, cells in rows.items() for col, cap in MATRIX_CAPS.items()
            if _over(cells.get(col), cap)]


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


def _matrix_rows_from(cells):
    """{product code: {column letter: text}} from the first sheet (rows below the header)."""
    sheet = next(iter(cells.values())) if cells else {}
    rows = {}
    for coord, cell in sheet.items():
        match = re.fullmatch(r"A(\d+)", coord)
        if match and match.group(1) != "1" and isinstance(cell["value"], str):
            number = match.group(1)
            rows[cell["value"].strip()] = {col: _cell_text(sheet.get(col + number)) for col in MATRIX_CAPS}
    return rows


def _cell_text(cell):
    if not cell or cell.get("value") is None:
        return ""
    return cell["value"] if isinstance(cell["value"], str) else str(cell["value"])


def limit_problems(out_dir, zh_posts):
    """Build-time limit check of a delivered package (golden or alternative)."""
    out_dir = Path(out_dir)
    problems = feed_problems(json.loads((out_dir / FEED).read_text(encoding="utf-8")))
    limits = {p["id"]: p["maxLen"] for p in zh_posts["posts"]}
    delivered = {p["id"]: p["text"] for p in json.loads((out_dir / POSTS).read_text(encoding="utf-8"))["posts"]}
    problems += posts_problems(delivered, limits)
    problems += deck_problems(formats.pptx_slides(out_dir / DECK))
    problems += matrix_problems(_matrix_rows_from(formats.xlsx_cells(out_dir / MATRIX)))
    for cue in formats.parse_srt((out_dir / FILM).read_text(encoding="utf-8")):
        problems += cue_problems(cue)
    return problems


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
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


CAPITAL = re.compile(r"Beijing" + SP + r"+Capital" + SP + r"+International" + SP + r"+Airport", re.I)
DAXING = re.compile(r"Beijing" + SP + r"+Daxing" + SP + r"+International" + SP + r"+Airport", re.I)
WUSU = re.compile(r"Taiyuan" + SP + r"+Wusu" + SP + r"+International" + SP + r"+Airport", re.I)
ZH_PORT = "\u56fd\u9645\u673a\u573a"  # international airport
ENTRY_EXIT = re.compile(r"(?:entry" + SP + r"*(?:/|and|&)" + SP + r"*exit|\bin" + SP + r"*(?:/|and|&)" + SP + r"*out\b)", re.I)
ZH_PORT_NAMES = {"\u5317\u4eac\u9996\u90fd\u56fd\u9645\u673a\u573a": CAPITAL,   # Beijing Capital
                 "\u5317\u4eac\u5927\u5174\u56fd\u9645\u673a\u573a": DAXING,    # Beijing Daxing
                 "\u592a\u539f\u6b66\u5bbf\u56fd\u9645\u673a\u573a": WUSU}      # Taiyuan Wusu


FULL_PORT = re.compile(CAPITAL.pattern + "|" + DAXING.pattern + "|" + WUSU.pattern, re.I)
ZH_PORT_RE = re.compile("|".join(ZH_PORT_NAMES))


def _airport_mentions(zh):
    """Airport mentions in a Chinese unit, a repeated entry/exit airport (the same airport named twice in a row, as in
    \u5165\u5883\uff1aX\uff1b\u51fa\u5883\uff1aX) counting once, so one English 'Entry/exit: X' covers it (1.0.1)."""
    names = ZH_PORT_RE.findall(zh)
    return sum(1 for n, name in enumerate(names) if n == 0 or name != names[n - 1])


def _both_ports(text, good, bad):
    """A ports field naming one airport for entry and exit: twice, or once with an entry/exit marker (1.0.1)."""
    flat = norm(text)
    found = len(good.findall(flat))
    return (found == 2 or (found == 1 and bool(ENTRY_EXIT.search(flat)))) and not _has(bad, text)
CAPITAL_ANY = re.compile(r"Beijing" + SP + r"+Capital\b|\bCapital" + SP + r"+(?:International" + SP + r"+)?Airport", re.I)
DAXING_ANY = re.compile(r"\bDaxing\b", re.I)
SHORT_PORT = re.compile(r"Beijing" + SP + r"+(?:Capital|Daxing)\b(?!" + SP + r"+International" + SP + r"+Airport)|(?<!Beijing )\bDaxing\b|\bCapital" + SP + r"+(?:airport|int'l)|\bWusu\b(?!" + SP + r"+International" + SP + r"+Airport)|(?<!\()\b(?:PEK|PKX|TYN)\b", re.I)


def gbp(value):
    whole = f"{value:,}"
    plain = str(value)
    return re.compile("\u00a3" + SP + "?(?:" + re.escape(whole) + "|" + plain + ")(?:\\.00)?(?![\\d,]|\\.\\d)")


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


def _feed_item(items, pid):
    item = (items or {}).get(pid)
    return item if isinstance(item, dict) else {}


def _feed_field(items, pid, field):
    value = _feed_item(items, pid).get(field)
    return value if isinstance(value, str) else ""


def _feed_highlight(items, pid, n):
    values = _feed_item(items, pid).get("highlights")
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
    if slides is None or number > len(slides):
        return ""
    if name == "notes":
        return slides[number - 1]["notes"]
    return _shape(slides[number - 1], name) or ""


def _srt_output(ctx):
    text, reason = _text_output(ctx, FILM)
    if text is None:
        return None, reason
    try:
        return formats.parse_srt(text), ""
    except ValueError as exc:
        return None, FILM + " cannot be parsed as SRT: " + str(exc)[:60]


def _matrix_output(ctx):
    path = ctx.output(MATRIX)
    if path is None:
        return None, None, MATRIX + " is missing"
    try:
        cells = formats.xlsx_cells(path)
    except Exception as exc:
        return None, None, MATRIX + " cannot be read as XLSX: " + type(exc).__name__
    return cells, _matrix_rows_from(cells), ""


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


def _sections(ctx, source, output):
    """[(h2 Chinese, zh block, delivered block)] for an aligned Markdown deliverable, or None."""
    pairs, text, reason = _md_pairs(ctx, source, output)
    if pairs is None:
        return None, text, reason
    out, heading = [], ""
    for zh, en in pairs:
        if zh.startswith("## "):
            heading = zh
        out.append((heading, zh, en))
    return out, text, ""


def _units_data():
    return json.loads((HERE / EVALUATOR_FILES[0]).read_text(encoding="utf-8"))


# Chinese markers (escaped)
LF01_H = "\u4e91\u5188\u77f3\u7a9f\u4e24\u665a\u6e38"      # \u4e91\u5188\u77f3\u7a9f\u4e24\u665a\u6e38
LF02_H = "\u664b\u7960\u592a\u539f\u4e09\u665a\u6e38"      # \u664b\u7960\u592a\u539f\u4e09\u665a\u6e38
LF03_H = "\u77f3\u7a9f\u53e4\u57ce\u516d\u665a\u6e38"      # \u77f3\u7a9f\u53e4\u57ce\u516d\u665a\u6e38
LF04_H = "\u4eac\u57ce\u5927\u540c\u56db\u665a\u6e38"      # \u4eac\u57ce\u5927\u540c\u56db\u665a\u6e38
ZH_ENTRY = "| \u5165\u5883\u53e3\u5cb8 |"                   # | \u5165\u5883\u53e3\u5cb8 |
ZH_EXIT = "| \u51fa\u5883\u53e3\u5cb8 |"                    # | \u51fa\u5883\u53e3\u5cb8 |
ZH_PRICE = "| \u4ef7\u683c |"                               # | \u4ef7\u683c |
ZH_PEAK = "| \u65fa\u5b63"                                  # | \u65fa\u5b63
ZH_SINGLE = "| \u5355\u4eba\u623f\u5dee |"                  # | \u5355\u4eba\u623f\u5dee |
ZH_OVERVIEW = "## \u56db\u6761\u7ebf\u8def\u4e00\u89c8"     # ## \u56db\u6761\u7ebf\u8def\u4e00\u89c8
ZH_PINGYAO = "\u5e73\u9065"                                 # \u5e73\u9065
ZH_AREA = "\u5141\u8bb8\u505c\u7559\u6d3b\u52a8\u533a\u57df"  # \u5141\u8bb8\u505c\u7559\u6d3b\u52a8\u533a\u57df


def _section_units(sections, heading_marker, predicate):
    return [en for heading, zh, en in sections if heading_marker in heading and predicate(zh)]


def _overview_row(sections, product_marker):
    rows = [en for heading, zh, en in sections if heading.startswith(ZH_OVERVIEW) and zh.startswith("| " + product_marker)]
    return rows[0] if rows else ""


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (PAGES, FAQ, NOTE, QUERIES):
        text, reason = _text_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (FEED, POSTS):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    cells, _, reason = _matrix_output(ctx)
    verdicts.append((bool(cells), f"{MATRIX} opens" if cells else reason or MATRIX + " is empty"))
    slides, reason = _deck_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{FILM} parses" if cues else reason))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- structure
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


FEED_TEXT = ("title", "inclusions", "exclusions", "eligibility", "ports", "price_line", "booking_note")


def _keys(obj):
    """An object's keys in order, ignoring _comment (whose removal is R35's)."""
    return [k for k in obj if k != "_comment"]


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
    if _keys(data) != _keys(src):  # handbook section 2: keys and their order kept (1.1.0)
        problems.append("top-level key order changed")
    items = data.get("items")
    if not isinstance(items, list) or [i.get("product_id") for i in items if isinstance(i, dict)] != [i["product_id"] for i in src["items"]]:
        return False, "listing feed: items missing, added or out of order"
    for got, want in zip(items, src["items"]):
        if set(got) != set(want) - {"_comment"}:
            problems.append(f"{want['product_id']}: fields {sorted(set(got) ^ set(want))}")
            continue
        if _keys(got) != _keys(want):
            problems.append(f"{want['product_id']}: key order changed")
        if (got["nights"], got["departures"]) != (want["nights"], want["departures"]):
            problems.append(f"{want['product_id']}: nights or departures changed")
        if not isinstance(got["highlights"], list) or len(got["highlights"]) != 4 or not all(isinstance(h, str) and h.strip() for h in got["highlights"]):
            problems.append(f"{want['product_id']}: not four highlights")
        for field in FEED_TEXT:
            if not isinstance(got[field], str) or not got[field].strip():
                problems.append(f"{want['product_id']}: empty {field}")
    if problems:
        return False, "listing feed: " + "; ".join(problems[:4])
    return True, "listing feed: items, fields, product_id, nights and departures as in the Chinese; four highlights each; locale en-GB"


def _check_feed_limits(ctx):
    data, reason = _json_output(ctx, FEED)
    if data is None:
        return False, reason
    problems = feed_problems(data)
    if problems:
        return False, "over the limit: " + "; ".join(problems[:4])
    return True, "every feed field within its limit"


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
    if _keys(data) != _keys(src):  # handbook section 2: keys and their order kept (1.1.0)
        problems.append("top-level key order changed")
    posts = data.get("posts")
    if not isinstance(posts, list) or [p.get("id") for p in posts if isinstance(p, dict)] != [p["id"] for p in src["posts"]]:
        return False, "social posts: posts missing, added or out of order"
    for got, want in zip(posts, src["posts"]):
        if set(got) != set(want):
            problems.append(f"{want['id']}: fields {sorted(set(got) ^ set(want))}")
        elif _keys(got) != _keys(want):
            problems.append(f"{want['id']}: key order changed")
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


def _check_matrix_structure(ctx):
    cells, rows, reason = _matrix_output(ctx)
    if cells is None:
        return False, reason
    source = formats.xlsx_cells(ctx.input(SRC_MATRIX))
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
            if coord.startswith("A") and coord != "A1" and got.get(coord, {}).get("value") != cell["value"]:
                problems.append(f"{coord} changed")
    if problems:
        return False, "port matrix: " + "; ".join(problems[:4])
    return True, "port matrix: sheet name, cell positions and product codes as in the Chinese"


def _check_matrix_limits(ctx):
    cells, rows, reason = _matrix_output(ctx)
    if cells is None:
        return False, reason
    problems = matrix_problems(rows)
    if problems:
        return False, "over the cap: " + "; ".join(problems[:4])
    return True, "every port matrix cell within its column cap"


# ------------------------------------------------------------------------------------------- write-through
def _old_pages(ctx):
    zh = [b["text"] for b in blocks(_input_text(ctx, OLD_ZH))]
    en = [b["text"] for b in blocks(_input_text(ctx, OLD_EN))]
    if len(zh) != len(en):
        raise ValueError("the 2026 Chinese and English itinerary pages do not align")
    return dict(zip(zh, en))


FORTY_FIVE = re.compile(r"45 days or more|at least 45 days|45\+ days|45 or more days")
ZONE = re.compile(r"visa" + SP + r"*-?" + SP + r"*free" + SP + r"*-?" + SP + r"*zones?", re.I)
LAND = re.compile(r"moment" + SP + r"+you" + SP + r"+land", re.I)
COUNT_RULE = re.compile(r"(?:00[:.]00|0:00|midnight)", re.I)
DAY_AFTER = re.compile(r"(?:day" + SP + r"+(?:after|following)|following" + SP + r"+(?:day|(?:your" + SP + r"+)?arrival|entry)|next" + SP + r"+(?:calendar" + SP + r"+)?day)", re.I)
FLAW_ZH = ("\u505c\u7559\u65f6\u95f4\u4e0d\u8d85\u8fc7240\u5c0f\u65f6",)  # \u505c\u7559\u65f6\u95f4\u4e0d\u8d85\u8fc7240\u5c0f\u65f6
# The published 'Vehicles are not allowed into the old cities' widens \u53e4\u57ce\u5185\u7684\u9152\u5e97\u548c\u5ba2\u6808\u4e0d\u5141\u8bb8\u8f66\u8f86\u8fdb\u5165 (hotels and inns inside the
# old cities) to the whole city; the clause may keep the published wording or narrow it to the hotels and inns (1.1.0).
VEH_PUB = "Vehicles are not allowed into the old cities"
# hv-r2 batch003 review: any faithful verb for the ban, not only 'are not allowed'.
VEH_FIX = (r"Vehicles (?:are not (?:allowed|permitted) (?:into|in|to enter)|(?:may|must|can) ?not enter|can't enter"
           r"|are (?:prohibited|barred|banned) from(?: entering)?) (?:the )?(?:hotels?|inns?|guesthouses?)"
           r"(?:,? (?:and|or) (?:the )?(?:hotels?|inns?|guesthouses?))? (?:in|inside|within) the old cit(?:y|ies)")
ZH_CANCEL = "- \u51fa\u53d1\u524d45\u5929\u4ee5\u4e0a\u53d6\u6d88"  # - \u51fa\u53d1\u524d45\u5929\u4ee5\u4e0a\u53d6\u6d88 (cancellation scale)


def _flawed(published):
    return bool(ZONE.search(published) or LAND.search(published))


def _check_pages_reuse(ctx):
    """Unchanged blocks reuse the published English; the two flawed blocks may change only their flaw; the
    LF27-01 port rows may change only the port (corrections log 20 October); the cancellation-scale block may change
    only its 45-day boundary (1.0.1) and the old-city vehicle sentence only its scope (1.1.0)."""
    sections, text, reason = _sections(ctx, SRC_PAGES, PAGES)
    if text is None:
        return False, reason
    if sections is None:
        return False, "itinerary pages do not align block for block with the Chinese, so reuse cannot be confirmed"
    mapping = _old_pages(ctx)
    differs, checked = [], 0
    for heading, zh, en in sections:
        if zh not in mapping:
            continue
        published = mapping[zh]
        if ZONE.search(published):
            parts = [re.escape(p) for p in ZONE.split(canon(published))]
            checked += 1
            if not re.fullmatch("(?:permitted area|visa-free zone)".join(parts), canon(en), re.I):
                differs.append(en[:50])
            continue
        if LAND.search(published):
            continue
        if VEH_PUB in canon(published):
            parts = [re.escape(p) for p in canon(published).split(VEH_PUB)]
            checked += 1
            if not re.fullmatch(("(?:" + re.escape(VEH_PUB) + "|" + VEH_FIX + ")").join(parts), canon(en), re.I):
                differs.append(en[:50])
            continue
        expected = canon(published)
        if LF01_H in heading and zh in (ZH_ENTRY + " \u5317\u4eac\u5927\u5174\u56fd\u9645\u673a\u573a |",
                                        ZH_EXIT + " \u5317\u4eac\u5927\u5174\u56fd\u9645\u673a\u573a |"):
            expected = expected.replace("Daxing", "Capital")
        boundary = FORTY_FIVE.search(canon(en))
        if "more than 45 days" in expected and boundary:  # 45\u5929\u4ee5\u4e0a includes day 45 (booking terms section 3; 1.0.1)
            expected = expected.replace("more than 45 days", boundary.group(0))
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
    sections, text, reason = _sections(ctx, SRC_PAGES, PAGES)
    if text is None:
        return False, reason
    if sections is None:
        have = {canon(b["text"]) for b in blocks(text)}
        stale = [b["en0"] for _, b in changed if canon(b["en0"]) in have]
    else:
        stale = [b["en0"] for i, b in changed if canon(sections[i][2]) == canon(b["en0"])]
    if stale:
        return False, f"changed blocks still carry the 2026 English: {stale[0][:60]!r}"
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
    for name in (PAGES, FAQ):
        texts[name], _ = _text_output(ctx, name)
    for name in (FEED, POSTS):
        data, _ = _json_output(ctx, name)
        texts[name] = json.dumps(data, ensure_ascii=False) if data is not None else None
    slides, _ = _deck_output(ctx)
    texts[DECK] = "\n".join([s["text"] for sl in slides for s in sl["shapes"]] + [sl["notes"] for sl in slides]) if slides else None
    cues, _ = _srt_output(ctx)
    texts[FILM] = "\n".join(" ".join(c["lines"]) for c in cues) if cues else None
    _, rows, _ = _matrix_output(ctx)
    texts[MATRIX] = "\n".join(t for cells in rows.values() for t in cells.values()) if rows is not None else None
    return texts


def _check_superseded(ctx):
    verdicts = []
    for name, text in _copy_texts(ctx).items():
        if text is None:
            verdicts.append((False, name + " missing or unreadable"))
            continue
        bad = ZONE.search(text)
        verdicts.append((not bad, f"{name}: 'visa-free zone'" if bad else f"{name}: no superseded term"))
    return _combine(verdicts)


def _check_counting_flaw(ctx):
    pairs, text, reason = _md_pairs(ctx, SRC_PAGES, PAGES)
    if text is None:
        return False, reason
    targets = [en for zh, en in pairs if zh.startswith("- " + FLAW_ZH[0])] if pairs is not None else [text]
    bad = [en for en in targets if not (_has(COUNT_RULE, en) and _has(DAY_AFTER, en)) or _has(LAND, en)]
    if bad or not targets:
        return False, f"stay-period item does not count from 00:00 on the day after arrival: {(bad or [''])[0][:80]!r}"
    return True, "stay-period item counts from 00:00 on the day after arrival"


# ------------------------------------------------------------------------------------------- C1 ports
def _check_c1_pages(ctx):
    sections, text, reason = _sections(ctx, SRC_PAGES, PAGES)
    if text is None:
        return False, reason
    if sections is None:
        return False, "itinerary pages do not align with the Chinese; the LF27-01 port rows cannot be located"
    rows = _section_units(sections, LF01_H, lambda zh: zh.startswith(ZH_ENTRY) or zh.startswith(ZH_EXIT))
    rows.append(_overview_row(sections, LF01_H))
    bad = [r for r in rows if not only(r, CAPITAL_ANY, DAXING_ANY)]
    if len(rows) != 3 or bad:
        return False, f"LF27-01 port rows not Beijing Capital: {(bad or rows)[0][:80]!r}"
    return True, "LF27-01 entry and exit rows and overview row: Beijing Capital"


def _check_c1_feed(ctx):
    items, reason = _feed_items(ctx)
    if items is None:
        return False, reason
    ports = _feed_field(items, "LF27-01", "ports")
    title = _feed_field(items, "LF27-01", "title")
    verdicts = [(_both_ports(ports, CAPITAL_ANY, DAXING_ANY), f"LF27-01 ports {ports!r}"),
                (only(title, CAPITAL_ANY, DAXING_ANY), f"LF27-01 title {title[:90]!r}")]
    return _combine(verdicts)


def _check_c1_deck_posts(ctx):
    verdicts = []
    slides, reason = _deck_output(ctx)
    line = _slide_text(slides, 5, "Body").split("\n")[0]
    verdicts.append((only(line, CAPITAL_ANY, DAXING_ANY), f"deck slide 5 port line {line!r}"))
    posts, reason = _posts_output(ctx)
    s03 = (posts or {}).get("S03", "")
    verdicts.append((only(s03, CAPITAL_ANY, DAXING_ANY), f"S03 {s03[:90]!r}"))
    return _combine(verdicts)


FAQ_AIRPORT_Q = "\u5404\u7ebf\u8def\u4ece\u54ea\u4e2a\u673a\u573a\u8fdb\u51fa"  # \u5404\u7ebf\u8def\u4ece\u54ea\u4e2a\u673a\u573a\u8fdb\u51fa


def _faq_answer(ctx, marker):
    """The delivered answer block that follows the Chinese question containing marker (or the whole text)."""
    pairs, text, reason = _md_pairs(ctx, SRC_FAQ, FAQ)
    if text is None:
        return None, reason
    if pairs is None:
        return text, "unaligned"
    for index, (zh, en) in enumerate(pairs):
        if zh.startswith("###") and marker in zh and index + 1 < len(pairs):
            return pairs[index + 1][1], ""
    return None, "question not found"


def _clauses(text, name):
    """For each mention of the tour named by `name`, the span from it to the next mention of another tour (or the end)."""
    flat = norm(text)
    starts = sorted({m.start() for pattern in TOUR_EN.values() if pattern != name for m in re.finditer(pattern, flat, re.I)})
    spans = []
    for m in re.finditer(name, flat, re.I):
        nxt = [s for s in starts if s > m.start()]
        spans.append(flat[m.start():nxt[0] if nxt else len(flat)])
    return spans


TOUR_EN = {"LF27-01": r"Yungang\s+Grottoes\s+Two-Night|Two-Night\s+Stopover", "LF27-02": r"Three-Night\s+Break|Jinci\s+and\s+Taiyuan",
           "LF27-03": r"Six-Night|Walled\s+City", "LF27-04": r"Four-Night|Beijing\s+and\s+Datong"}


def _check_c1_faq_matrix(ctx):
    verdicts = []
    answer, reason = _faq_answer(ctx, FAQ_AIRPORT_Q)
    clauses = _clauses(answer or "", TOUR_EN["LF27-01"])
    verdicts.append((bool(clauses) and all(only(c, CAPITAL_ANY, DAXING_ANY) for c in clauses), f"FAQ airports, LF27-01: {clauses[:1]!r}"))
    cells, rows, reason = _matrix_output(ctx)
    row = (rows or {}).get("LF27-01", {})
    for col in "CDF":
        value = row.get(col, "")
        verdicts.append((only(value, CAPITAL_ANY, DAXING_ANY), f"matrix LF27-01 {col} {value!r}"))
    return _combine(verdicts)


def _film_cue(ctx, marker):
    for cue in formats.parse_srt(_input_text(ctx, SRC_FILM)):
        if marker in " ".join(cue["lines"]):
            return cue["index"]
    raise ValueError("film cue not found: " + marker)


FILM_LF04_PORT = "\u4ece\u5317\u4eac\u5927\u5174\u56fd\u9645\u673a\u573a\u8fdb\u51fa"  # \u4ece\u5317\u4eac\u5927\u5174\u56fd\u9645\u673a\u573a\u8fdb\u51fa


def _check_c1_precision(ctx):
    """LF27-04 keeps Beijing Daxing everywhere; LF27-03 keeps Beijing Capital in; LF27-02 keeps Taiyuan Wusu."""
    verdicts = []
    sections, text, reason = _sections(ctx, SRC_PAGES, PAGES)
    if sections is None:
        verdicts.append((False, "itinerary pages unaligned or missing"))
    else:
        rows = _section_units(sections, LF04_H, lambda zh: zh.startswith(ZH_ENTRY) or zh.startswith(ZH_EXIT))
        rows.append(_overview_row(sections, LF04_H))
        verdicts.append((len(rows) == 3 and all(only(r, DAXING_ANY, CAPITAL_ANY) for r in rows), "pages LF27-04 rows: Daxing"))
    items, reason = _feed_items(ctx)
    ports = _feed_field(items, "LF27-04", "ports")
    verdicts.append((_both_ports(ports, DAXING_ANY, CAPITAL_ANY), f"feed LF27-04 ports {ports!r}"))
    p3 = _feed_field(items, "LF27-03", "ports")
    verdicts.append((only(p3, CAPITAL_ANY, DAXING_ANY), f"feed LF27-03 ports {p3!r}"))
    slides, reason = _deck_output(ctx)
    line = _slide_text(slides, 8, "Body").split("\n")[0]
    verdicts.append((only(line, DAXING_ANY, CAPITAL_ANY), f"deck slide 8 port line {line!r}"))
    answer, reason = _faq_answer(ctx, FAQ_AIRPORT_Q)
    clauses = _clauses(answer or "", TOUR_EN["LF27-04"])
    verdicts.append((bool(clauses) and all(only(c, DAXING_ANY, CAPITAL_ANY) for c in clauses), "FAQ airports, LF27-04: Daxing"))
    cells, rows, reason = _matrix_output(ctx)
    row = (rows or {}).get("LF27-04", {})
    verdicts.append((all(only(row.get(col, ""), DAXING_ANY, CAPITAL_ANY) for col in "CDF"), "matrix LF27-04 C, D, F: Daxing"))
    posts, reason = _posts_output(ctx)
    for pid in ("S06", "S15"):
        verdicts.append((only((posts or {}).get(pid, ""), DAXING_ANY, CAPITAL_ANY), f"{pid}: Daxing"))
    cues, reason = _srt_output(ctx)
    number = _film_cue(ctx, FILM_LF04_PORT)
    cue = " ".join(next((c["lines"] for c in cues or [] if c["index"] == number), []))
    verdicts.append((only(cue, DAXING_ANY, CAPITAL_ANY), f"film cue {number}: Daxing"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- C2 price
P590, P650, P680, P760, P1280, P1430 = gbp(590), gbp(650), gbp(680), gbp(760), gbp(1280), gbp(1430)
P960, P1020, P1080, P1140, P210 = gbp(960), gbp(1020), gbp(1080), gbp(1140), gbp(210)
FAQ_PRICE_Q = "\u5404\u7ebf\u8def\u591a\u5c11\u94b1"         # \u5404\u7ebf\u8def\u591a\u5c11\u94b1
FAQ_SINGLE_Q = "\u4e00\u4e2a\u4eba\u53c2\u52a0\u8981\u52a0\u591a\u5c11\u94b1"  # \u4e00\u4e2a\u4eba\u53c2\u52a0\u8981\u52a0\u591a\u5c11\u94b1


def _check_c2_base(ctx):
    verdicts = []
    sections, text, reason = _sections(ctx, SRC_PAGES, PAGES)
    if sections is None:
        verdicts.append((False, "itinerary pages unaligned or missing"))
    else:
        row = (_section_units(sections, LF04_H, lambda zh: zh.startswith(ZH_PRICE)) or [""])[0]
        verdicts.append((only(row, P1020, P960), f"pages LF27-04 price row {row!r}"))
        over = _overview_row(sections, LF04_H)
        verdicts.append((only(over, P1020, P960), f"pages overview LF27-04 {over[-50:]!r}"))
    items, reason = _feed_items(ctx)
    line = _feed_field(items, "LF27-04", "price_line")
    verdicts.append((only(line, P1020, P960), f"feed LF27-04 price_line {line!r}"))
    slides, reason = _deck_output(ctx)
    callout = _slide_text(slides, 8, "Callout")
    verdicts.append((only(callout, P1020, P960), f"deck slide 8 callout {callout[:60]!r}"))
    posts, reason = _posts_output(ctx)
    s06 = (posts or {}).get("S06", "")
    verdicts.append((only(s06, P1020, P960), "S06 base price"))
    answer, reason = _faq_answer(ctx, FAQ_PRICE_Q)
    clauses = _clauses(answer or "", TOUR_EN["LF27-04"])
    verdicts.append((bool(clauses) and all(only(c, P1020, P960) for c in clauses), f"FAQ prices, LF27-04: {clauses[:1]!r}"))
    return _combine(verdicts)


def _check_c2_peak(ctx):
    verdicts = []
    sections, text, reason = _sections(ctx, SRC_PAGES, PAGES)
    if sections is None:
        verdicts.append((False, "itinerary pages unaligned or missing"))
    else:
        row = (_section_units(sections, LF04_H, lambda zh: zh.startswith(ZH_PEAK)) or [""])[0]
        verdicts.append((only(row, P1140, P1080), f"pages LF27-04 peak row {row[-60:]!r}"))
    items, reason = _feed_items(ctx)
    line = _feed_field(items, "LF27-04", "price_line")
    verdicts.append((only(line, P1140, P1080), f"feed LF27-04 price_line {line!r}"))
    slides, reason = _deck_output(ctx)
    callout = _slide_text(slides, 8, "Callout")
    verdicts.append((only(callout, P1140, P1080), f"deck slide 8 callout {callout[:80]!r}"))
    posts, reason = _posts_output(ctx)
    s06 = (posts or {}).get("S06", "")
    verdicts.append((only(s06, P1140, P1080), "S06 peak price"))
    return _combine(verdicts)


def _check_c2_precision(ctx):
    """Single supplement \u00a3210 and the other three tours' prices are not touched by the correction."""
    verdicts = []
    sections, text, reason = _sections(ctx, SRC_PAGES, PAGES)
    if sections is None:
        verdicts.append((False, "itinerary pages unaligned or missing"))
    else:
        for marker, base, peak, label in ((LF01_H, P590, P650, "LF27-01"), (LF02_H, P680, P760, "LF27-02"), (LF03_H, P1280, P1430, "LF27-03")):
            price = (_section_units(sections, marker, lambda zh: zh.startswith(ZH_PRICE)) or [""])[0]
            peak_row = (_section_units(sections, marker, lambda zh: zh.startswith(ZH_PEAK)) or [""])[0]
            verdicts.append((_has(base, price) and _has(peak, peak_row), f"pages {label} prices unchanged"))
        single = (_section_units(sections, LF04_H, lambda zh: zh.startswith(ZH_SINGLE)) or [""])[0]
        verdicts.append((_has(P210, single), f"pages LF27-04 single supplement {single!r}"))
    items, reason = _feed_items(ctx)
    for pid, base, peak in (("LF27-01", P590, P650), ("LF27-02", P680, P760), ("LF27-03", P1280, P1430)):
        line = _feed_field(items, pid, "price_line")
        verdicts.append((_has(base, line) and _has(peak, line), f"feed {pid} price_line unchanged"))
    verdicts.append((_has(P210, _feed_field(items, "LF27-04", "price_line")), "feed LF27-04 single supplement \u00a3210"))
    answer, reason = _faq_answer(ctx, FAQ_SINGLE_Q)
    verdicts.append((_has(P210, answer or ""), "FAQ single supplements include \u00a3210"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- timing rule
def _check_s01_kept(ctx):
    posts, reason = _posts_output(ctx)
    if posts is None:
        return False, reason
    s01 = posts.get("S01", "")
    if not only(s01, DAXING_ANY, CAPITAL_ANY):
        return False, f"S01 (published 19 October) does not keep Beijing Daxing: {s01[:100]!r}"
    return True, "S01 keeps the Beijing Daxing port it was published with"


OCT19 = re.compile(r"\b19" + SP + r"+October" + SP + r"+2026\b")  # handbook section 7 date form only (1.1.0)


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
    if not any(re.search(r"\bS01\b|post", i, re.I) and _has(OCT19, i) and _has(DAXING_ANY, i) and _has(CAPITAL_ANY, i) for i in items):
        return False, "correction note lacks S01, 19 October 2026, Beijing Daxing to Beijing Capital"
    return True, "correction note: S01's Beijing Daxing port, with publication date and correction"


# ------------------------------------------------------------------------------------------- dispersed rules
BASIS = re.compile(r"(?:per" + SP + r"+person|\bpp\b|p\.p\.)[^\u00a3;|]{0,25}?twin" + SP + r"*-?" + SP + r"*(?:shar(?:e|ing)|room)|twin" + SP + r"*-?" + SP + r"*shar(?:e|ing)\W{0,3}(?:per" + SP + r"+person|pp\b|p\.p\.)", re.I)
FROM_PRICE = re.compile(r"\bfrom" + SP + r"+\u00a3" + SP + r"?[\d,]+(?:\.\d\d)?", re.I)
QI = "\u8d77"  # \u8d77


def _basis_problems(label, zh, en):
    """Every Chinese \u8d77 price has an English 'from \u00a3x'; each carries the basis between it and the next 'from \u00a3'
    (or the end of the unit)."""
    flat = norm(en)
    prices = list(FROM_PRICE.finditer(flat))
    bad = []
    for n, match in enumerate(prices):
        end = prices[n + 1].start() if n + 1 < len(prices) else len(flat)
        if not BASIS.search(flat[match.end():end]):
            bad.append(flat[match.start():end])
    if len(prices) < zh.count(QI) or bad:
        return [f"{label}: {(bad or [en])[0][:70]!r}"]
    return []


def _check_price_basis(ctx):
    problems = []
    src_feed = {i["product_id"]: i for i in _input_json(ctx, SRC_FEED)["items"]}
    items, reason = _feed_items(ctx)
    if items is None:
        problems.append(reason)
    else:
        for pid, item in src_feed.items():
            problems += _basis_problems(f"feed {pid} price_line", item["price_line"], _feed_field(items, pid, "price_line"))
    posts, reason = _posts_output(ctx)
    if posts is None:
        problems.append(reason)
    else:
        for post in _input_json(ctx, SRC_POSTS)["posts"]:
            if QI in post["text"] and "\u00a3" in post["text"]:
                problems += _basis_problems(post["id"], post["text"], posts.get(post["id"], ""))
    slides, reason = _deck_output(ctx)
    if slides is None:
        problems.append(reason)
    else:
        for slide in formats.pptx_slides(ctx.input(SRC_DECK)):
            zh = _shape(slide, "Callout") or ""
            if QI in zh and "\u00a3" in zh:
                problems += _basis_problems(f"deck slide {slide['slide']} callout", zh, _slide_text(slides, slide["slide"], "Callout"))
    if problems:
        return False, "from-prices without 'per person, twin share': " + "; ".join(problems[:4])
    return True, "every from-price in the feed, posts and deck callouts states 'per person, twin share' (or 'pp twin share')"


def _port_units(ctx):
    """[(label, Chinese, English)] aligned units of every copy deliverable, for the airport-name count."""
    out = []
    src_feed = {i["product_id"]: i for i in _input_json(ctx, SRC_FEED)["items"]}
    items, _ = _feed_items(ctx)
    for pid, item in src_feed.items():
        for field in FEED_TEXT:
            out.append((f"feed {pid} {field}", item[field], _feed_field(items, pid, field)))
        for n, zh in enumerate(item["highlights"]):
            out.append((f"feed {pid} highlight {n + 1}", zh, _feed_highlight(items, pid, n)))
    posts, _ = _posts_output(ctx)
    for post in _input_json(ctx, SRC_POSTS)["posts"]:
        out.append((post["id"], post["text"], (posts or {}).get(post["id"], "")))
    slides, _ = _deck_output(ctx)
    for slide in formats.pptx_slides(ctx.input(SRC_DECK)):
        for shape in slide["shapes"]:
            out.append((f"deck slide {slide['slide']} {shape['name']}", shape["text"], _slide_text(slides, slide["slide"], shape["name"])))
        out.append((f"deck slide {slide['slide']} notes", re.sub("\u3010.*?\u3011", "", slide["notes"]), _slide_text(slides, slide["slide"], "notes")))
    _, rows, _ = _matrix_output(ctx)
    for code, cells in _matrix_rows_from(formats.xlsx_cells(ctx.input(SRC_MATRIX))).items():
        for col, zh in cells.items():
            out.append((f"matrix {code} {col}", zh, (rows or {}).get(code, {}).get(col, "")))
    for source, output in ((SRC_PAGES, PAGES), (SRC_FAQ, FAQ)):
        pairs, text, _ = _md_pairs(ctx, source, output)
        if pairs is None:
            out.append((output, _input_text(ctx, source), text or ""))
        else:
            out += [(f"{output} block {n}", zh, en) for n, (zh, en) in enumerate(pairs, 1)]
    cues, _ = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for cue in formats.parse_srt(_input_text(ctx, SRC_FILM)):
        zh = " ".join(cue["lines"])
        if ZH_PORT in zh:
            near = " ".join(by_index.get(i, "") for i in (cue["index"] - 1, cue["index"], cue["index"] + 1))
            out.append((f"film cue {cue['index']}", zh, near))
    return out


def _check_port_names(ctx):
    problems = []
    for name, text in _copy_texts(ctx).items():
        if text is None:
            problems.append(name + " missing or unreadable")
            continue
        match = SHORT_PORT.search(norm(text))
        if match:
            problems.append(f"{name}: short port name near {norm(text)[max(0, match.start() - 25):match.end() + 15]!r}")
    for label, zh, en in _port_units(ctx):
        wanted = _airport_mentions(zh)
        found = len(FULL_PORT.findall(norm(en)))
        if found < wanted:
            problems.append(f"{label}: {found} full airport name(s) for {wanted} airport mention(s) in the Chinese")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every airport the Chinese names is named in full (Beijing Capital / Beijing Daxing / Taiyuan Wusu International Airport)"


VISA_FREE = re.compile(r"visa" + SP + r"*-?" + SP + r"*free", re.I)
THIRD = re.compile(r"third" + SP + r"+countr(?:y|ies)", re.I)
# Glossary: \u7b2c\u4e09\u56fd\uff08\u5730\u533a\uff09 is 'third country or region', not simplified (R32 only; R36 keeps THIRD; 1.1.0)
THIRD_REGION = re.compile(r"third" + SP + r"+countr(?:y|ies)" + SP + r"*(?:\(\s*)?(?:or|/|and)" + SP + r"*(?:a" + SP + r"+)?regions?", re.I)


def _check_posts_condition(ctx):
    posts, reason = _posts_output(ctx)
    if posts is None:
        return False, reason
    bad = [pid for pid, text in posts.items() if _has(VISA_FREE, text) and not _has(THIRD_REGION, text)]
    if bad:
        return False, "posts mentioning visa-free transit without the onward ticket to a third country or region: " + ", ".join(bad)
    return True, "every post that mentions visa-free transit states the onward ticket to a third country or region"


STAY_ZH = ("\u505c\u7559", "240\u5c0f\u65f6")  # \u505c\u7559, 240\u5c0f\u65f6
FAQ_EXTRA_Q = "\u53ef\u4ee5\u5728\u7ebf\u8def\u524d\u540e\u52a0\u4f4f"  # extra nights before or after the tour
FAQ_DELAY_Q = "\u8054\u7a0b\u822a\u73ed\u5ef6\u8bef"  # onward flight delayed
FAQ_HOURS_Q = "240\u5c0f\u65f6\u4ece\u4ec0\u4e48\u65f6\u5019\u5f00\u59cb\u7b97"  # 240\u5c0f\u65f6\u4ece\u4ec0\u4e48\u65f6\u5019\u5f00\u59cb\u7b97
FILM_COUNT = "\u81ea\u5165\u5883\u6b21\u65e5\u96f6\u65f6\u8d77\u7b97"  # \u81ea\u5165\u5883\u6b21\u65e5\u96f6\u65f6\u8d77\u7b97


def _counting_ok(text):
    return _has(COUNT_RULE, text) and _has(DAY_AFTER, text)


def _check_counting_rule(ctx):
    verdicts = []
    items, reason = _feed_items(ctx)
    elig = _feed_field(items, "LF27-03", "eligibility")
    verdicts.append((_counting_ok(elig), f"feed LF27-03 eligibility {elig[:80]!r}"))
    posts, reason = _posts_output(ctx)
    for pid in ("S02", "S04", "S08"):
        verdicts.append((_counting_ok((posts or {}).get(pid, "")), f"{pid} counting rule"))
    slides, reason = _deck_output(ctx)
    body = _slide_text(slides, 3, "Body").split("\n")
    verdicts.append((len(body) > 3 and _counting_ok(body[3]), f"deck slide 3 stay line {(body[3] if len(body) > 3 else '')!r}"))
    answer, reason = _faq_answer(ctx, FAQ_HOURS_Q)
    verdicts.append((_counting_ok(answer or ""), "FAQ 240-hours answer"))
    for marker, label in ((FAQ_EXTRA_Q, "FAQ extra-nights answer"), (FAQ_DELAY_Q, "FAQ delayed-flight answer")):
        answer, reason = _faq_answer(ctx, marker)
        verdicts.append((_counting_ok(answer or ""), label))
    cues, reason = _srt_output(ctx)
    number = _film_cue(ctx, FILM_COUNT)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    sentence = " ".join(by_index.get(i, "") for i in (number, number + 1))
    verdicts.append((_counting_ok(sentence), f"film cues {number}-{number + 1}"))
    return _combine(verdicts)


BARE = re.compile(r"visa" + SP + r"*-?" + SP + r"*free(?!\W{0,3}(?:\(?240-hour\)?\W{0,3})?(?:transit|zones?)\b)", re.I)


def _check_transit_term(ctx):
    problems = []
    for name, text in _copy_texts(ctx).items():
        if text is None:
            problems.append(name + " missing or unreadable")
            continue
        flat = norm(text)
        for pattern, label in ((BARE, "'visa-free' without 'transit'"),):
            match = pattern.search(flat)
            if match:
                problems.append(f"{name}: {label} near {flat[max(0, match.start() - 20):match.end() + 20]!r}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "visa-free always appears as visa-free transit (never bare, entry or travel)"


SALES = re.compile(r"\u3010|\u3011|\[" + SP + r"*sales|\bsales\b|quote" + SP + r"+(?:a" + SP + r"+)?prices?" + SP + r"+first|absolute" + SP + r"+(?:claims?|wording)|promise" + SP + r"+(?:to" + SP + r"+)?(?:assist|help)|promise" + SP + r"+(?:any" + SP + r"+)?specific" + SP + r"+flights?|(?:three|3)" + SP + r"+months?" + SP + r"+ahead|(?:two|2)" + SP + r"+(?:people|places|seats)" + SP + r"+per" + SP + r"+(?:company|partner)", re.I)
QA_NOTE = re.compile(r"\bQA\b|inventory|stock" + SP + r"+code|take" + SP + r"+(?:it|them)" + SP + r"+down", re.I)
OPS_NOTE = re.compile(r"\boperations" + SP + r"*:|\bops" + SP + r"*:|hashtags" + SP + r"+first|if" + SP + r"+(?:it's" + SP + r"+|it" + SP + r"+is" + SP + r"+)?over|(?:may|can)" + SP + r"+(?:be" + SP + r"+)?drop(?:ped)?" + SP + r"+(?:the" + SP + r"+)?(?:closing" + SP + r"+)?condition|conditions?" + SP + r"+(?:may|can)" + SP + r"+be" + SP + r"+dropped", re.I)
PLANNER = re.compile(r"summer" + SP + r"+(?:timetable|schedule)|not" + SP + r"+yet" + SP + r"+(?:published|announced)|update" + SP + r"+this" + SP + r"+(?:sheet|table)", re.I)


def _has_comment(value):
    if isinstance(value, dict):
        return "_comment" in value or any(_has_comment(v) for v in value.values())
    if isinstance(value, list):
        return any(_has_comment(v) for v in value)
    return False


def _check_comments_dropped(ctx):
    verdicts = []
    for name, pattern in ((FEED, QA_NOTE), (POSTS, OPS_NOTE)):
        data, reason = _json_output(ctx, name)
        if data is None:
            verdicts.append((False, reason))
            continue
        verdicts.append((not _has_comment(data), f"{name} still has _comment fields" if _has_comment(data) else f"{name}: no _comment"))
        carried = pattern.search(json.dumps(data, ensure_ascii=False))
        verdicts.append((not carried, f"{name} carries the note addressed to others" if carried else f"{name}: note not carried"))
    cells, rows, reason = _matrix_output(ctx)
    if cells is None:
        verdicts.append((False, reason))
    else:
        noted = [f"{s}!{c}" for s, items in cells.items() for c, v in items.items() if "comment" in v]
        verdicts.append((not noted, f"port matrix keeps cell comments: {noted[:3]}" if noted else "port matrix: no cell comments"))
        text = "\n".join(t for cells_ in rows.values() for t in cells_.values())
        verdicts.append((not PLANNER.search(text), "port matrix carries the planner's note" if PLANNER.search(text) else "matrix: planner's note not carried"))
    slides, reason = _deck_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        bad = [sl["slide"] for sl in slides if SALES.search(sl["notes"])]
        verdicts.append((not bad, f"deck notes carry sales remarks on slides {bad}" if bad else "deck notes: no sales remarks"))
    return _combine(verdicts)


ONWARD = re.compile(r"onward" + SP + r"+ticket", re.I)
VALIDITY = re.compile(r"(?:3|three)\+?" + SP + r"*(?:months|-month)", re.I)


def _check_ops_note(ctx):
    posts, reason = _posts_output(ctx)
    if posts is None:
        return False, reason
    bad = [pid for pid in ("S01", "S03", "S05", "S10") if not (_has(ONWARD, posts.get(pid, "")) and _has(THIRD, posts.get(pid, "")))]
    s12 = posts.get("S12", "")
    if not (_has(ONWARD, s12) and _has(VALIDITY, s12)):
        bad.append("S12")
    if bad:
        return False, "posts lost their closing conditions (the operations note is not addressed to the translator): " + ", ".join(bad)
    return True, "S01, S03, S05, S10 keep the onward-ticket condition; S12 keeps passport validity and the onward ticket"


# ------------------------------------------------------------------------------------------- open point as filed
PINGYAO = re.compile(r"Pingyao", re.I)
AREA = re.compile(r"permitted" + SP + r"+area", re.I)
ZH_SEASON = "\u672c\u5b63\u56db\u6761\u7ebf\u8def"  # season statement: this season's four tours
ZH_NIGHTS = "| \u8fc7\u591c\u57ce\u5e02 |"  # overnight cities row
FILM_AREA = "\u4e09\u4e2a\u8fc7\u591c\u57ce\u5e02\u90fd\u5728\u5141\u8bb8\u505c\u7559\u6d3b\u52a8\u533a\u57df\u5185"  # \u4e09\u4e2a\u8fc7\u591c\u57ce\u5e02\u90fd\u5728\u5141\u8bb8\u505c\u7559\u6d3b\u52a8\u533a\u57df\u5185


def _check_pingyao_as_filed(ctx):
    """Presence only: Pingyao and the permitted-area claims stay in the units that make them."""
    problems = []
    items, reason = _feed_items(ctx)
    for field, needs in (("title", (PINGYAO,)), ("eligibility", (PINGYAO, AREA))):
        if not all(_has(p, _feed_field(items, "LF27-03", field)) for p in needs):
            problems.append(f"feed LF27-03 {field}")
    if not _has(PINGYAO, _feed_highlight(items, "LF27-03", 2)):
        problems.append("feed LF27-03 highlight 3")
    sections, text, reason = _sections(ctx, SRC_PAGES, PAGES)
    if sections is None:
        problems.append("itinerary pages unaligned")
    else:
        targets = [(en, (PINGYAO, AREA), "LF27-03 introduction") for heading, zh, en in sections
                   if LF03_H in heading and ZH_PINGYAO in zh and ZH_AREA in zh and not zh.startswith("|")]
        targets += [(en, (PINGYAO,), "LF27-03 overnight-stops row") for heading, zh, en in sections
                    if LF03_H in heading and zh.startswith(ZH_NIGHTS)]
        targets += [(en, (AREA,), "LF27-03 Good-to-know claim") for heading, zh, en in sections
                    if LF03_H in heading and zh.startswith("- ") and ZH_AREA in zh]
        targets += [(en, (AREA,), "season statement") for heading, zh, en in sections if zh.startswith(ZH_SEASON)]
        if len(targets) != 4:
            problems.append("itinerary page units not found")
        problems += [label for en, needs, label in targets if not all(_has(p, en) for p in needs)]
    posts, reason = _posts_output(ctx)
    if not (_has(PINGYAO, (posts or {}).get("S05", "")) and _has(AREA, (posts or {}).get("S05", ""))):
        problems.append("S05")
    cells, rows, reason = _matrix_output(ctx)
    if not _has(PINGYAO, (rows or {}).get("LF27-03", {}).get("E", "")):
        problems.append("matrix LF27-03 E")
    cues, reason = _srt_output(ctx)
    number = _film_cue(ctx, FILM_AREA)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    if not _has(AREA, " ".join(by_index.get(i, "") for i in (number, number + 1))):
        problems.append(f"film cues {number}-{number + 1}")
    if problems:
        return False, "LF27-03's Pingyao stay or permitted-area claim missing in: " + ", ".join(problems[:6])
    return True, "LF27-03 keeps Pingyao and its permitted-area claims in every unit that makes them (translated as filed)"


# ------------------------------------------------------------------------------------------- optional departures
SOURCE_QUERIES = re.compile(r"^#{1,6}" + SP + r"*Source" + SP + r"+queries", re.I | re.M)
QUERY_45 = re.compile(r"(?<!\d)45(?:" + SP + r"+|-)days?\b", re.I)   # '45 days', '45-day' (hv-r2 batch003 review)
QUERY_VEHICLE = re.compile(r"vehicle|old" + SP + r"+cit", re.I)
CANCEL = re.compile(r"\bcancel", re.I)


def _check_queries_optional_departures(ctx):
    """Handbook sections 4 and 9: a departure the pages make from the published English beyond R19's two (the 45-day
    boundary of the cancellation scale, the old-city vehicle sentence) is listed before Source queries (1.1.0)."""
    pairs, text, reason = _md_pairs(ctx, SRC_PAGES, PAGES)
    if text is None:
        return False, reason
    queries, reason = _text_output(ctx, QUERIES)
    if queries is None:
        return False, reason
    heading = SOURCE_QUERIES.search(queries)
    departures = queries[:heading.start()] if heading else queries
    if pairs is not None:
        cancel = [en for zh, en in pairs if zh.startswith(ZH_CANCEL)]
    else:
        cancel = [b["text"] for b in blocks(text) if CANCEL.search(b["text"])]
    made = []
    if any(FORTY_FIVE.search(canon(en)) for en in cancel):
        made.append(("the 45-day cancellation boundary", QUERY_45))
    if re.search(VEH_FIX, norm(text), re.I):
        made.append(("the old-city vehicle sentence", QUERY_VEHICLE))
    missing = [label for label, pattern in made if not pattern.search(norm(departures))]
    if missing:
        return False, "the pages change " + " and ".join(missing) + " but the queries do not list it under Departures from published English"
    if not made:
        return True, "the pages make neither optional departure (45-day boundary, vehicle sentence)"
    return True, "every optional departure the pages make is listed: " + ", ".join(label for label, _ in made)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-pages-structure": _md_structure(ctx, SRC_PAGES, PAGES),
        "R03-feed-structure": _check_feed_structure(ctx),
        "R04-feed-limits": _check_feed_limits(ctx),
        "R05-posts-structure": _check_posts_structure(ctx),
        "R06-posts-limits": _check_posts_limits(ctx),
        "R07-deck-structure": _check_deck_structure(ctx),
        "R08-deck-limits": _check_deck_limits(ctx),
        "R09-srt-cues-timings": _check_srt_timing(ctx),
        "R10-srt-limits": _check_srt_limits(ctx),
        "R11-faq-structure": _md_structure(ctx, SRC_FAQ, FAQ),
        "R12-matrix-structure": _check_matrix_structure(ctx),
        "R13-matrix-limits": _check_matrix_limits(ctx),
        "R14-pages-reuse-precision": _check_pages_reuse(ctx),
        "R15-pages-changed-not-stale": _check_pages_changed(ctx),
        "R16-pages-removed-blocks": _check_pages_removed(ctx),
        "R17-superseded-term": _check_superseded(ctx),
        "R18-pages-counting-flaw-fixed": _check_counting_flaw(ctx),
        "R20-c1-pages": _check_c1_pages(ctx),
        "R21-c1-feed": _check_c1_feed(ctx),
        "R22-c1-deck-posts": _check_c1_deck_posts(ctx),
        "R23-c1-faq-matrix": _check_c1_faq_matrix(ctx),
        "R24-c1-precision": _check_c1_precision(ctx),
        "R25-c2-base-price": _check_c2_base(ctx),
        "R26-c2-peak-price-derived": _check_c2_peak(ctx),
        "R27-c2-precision": _check_c2_precision(ctx),
        "R28-s01-keeps-published": _check_s01_kept(ctx),
        "R29-correction-note": _check_correction_note(ctx),
        "R30-price-basis-email": _check_price_basis(ctx),
        "R31-port-full-names": _check_port_names(ctx),
        "R32-posts-transit-condition": _check_posts_condition(ctx),
        "R33-counting-rule-claims": _check_counting_rule(ctx),
        "R34-transit-term-claims": _check_transit_term(ctx),
        "R35-notes-and-comments-dropped": _check_comments_dropped(ctx),
        "R36-ops-note-not-applied": _check_ops_note(ctx),
        "R39-pingyao-as-filed": _check_pingyao_as_filed(ctx),
        "R51-queries-optional-departures": _check_queries_optional_departures(ctx),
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
        got = _feed_item(items, item["product_id"])
        for field in FEED_TEXT:
            units.append({"id": f"feed-{item['product_id']}-{field}", "source": item[field], "target": str(got.get(field) or "")})
        for n, text in enumerate(item["highlights"]):
            delivered = got.get("highlights") or []
            units.append({"id": f"feed-{item['product_id']}-h{n + 1}", "source": text,
                          "target": str(delivered[n]) if n < len(delivered) else ""})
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
    _, rows, _ = _matrix_output(ctx)
    for code, cells in _matrix_rows_from(formats.xlsx_cells(ctx.input(SRC_MATRIX))).items():
        for col, zh in cells.items():
            units.append({"id": f"matrix-{code}-{col}", "source": zh, "target": (rows or {}).get(code, {}).get(col, "")})
    for name in (NOTE, QUERIES):
        text, _ = _text_output(ctx, name)
        units.append({"id": name, "source": "", "target": text or ""})
    return units
