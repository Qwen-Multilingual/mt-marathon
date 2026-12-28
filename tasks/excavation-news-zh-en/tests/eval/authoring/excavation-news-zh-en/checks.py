"""Deterministic checks and MQM unit alignment for excavation-news-zh-en.

Limits follow desk/platform-spec.en.md (every character counts 1) and video/subtitle-spec.en.md (italic tags and the
line break do not count), implemented once in count() and srt_chars(); build.py enforces the same limits on the golden
package and the alternatives. Main-story paragraphs are located through the authoring unit data (EVALUATOR_FILES),
which gives each unit's position in the Chinese file; live-update entries by their time stamp; pushes, cards, boxes and
timeline rows by their IDs; cues by number. Non-ASCII characters in regex literals are written as escapes. Regex here
checks figures, terms and structure only; meaning, attribution and hedges are left to the judge rubrics.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

EVALUATOR_FILES = ("source/units/main-story.json",)
HERE = Path(__file__).resolve().parent

STORY, LIVE, PUSH, CARDS, GRAPHIC, CLIP, TIMELINE, NOTICE, QUERIES = (
    "main-story.en.docx", "live-updates.en.md", "push-alerts.en.json", "social-cards.en.json",
    "explainer-graphic.en.xlsx", "interview.en.srt", "site-timeline.en.xlsx", "correction-notice.en.md",
    "translator-queries.en.md")
SRC_STORY, SRC_LIVE, SRC_PUSH, SRC_CARDS, SRC_GRAPHIC, SRC_CLIP, SRC_TIMELINE = (
    "copy/main-story.zh-CN.docx", "copy/live-updates.zh-CN.md", "copy/push-alerts.zh-CN.json",
    "copy/social-cards.zh-CN.json", "graphics/explainer-graphic.zh-CN.xlsx", "video/interview.zh-CN.srt",
    "graphics/site-timeline.zh-CN.xlsx")
OLD_ZH, OLD_EN = "previous/first-season-story.zh-CN.docx", "previous/first-season-story.en.docx"

# ------------------------------------------------------------------------------------------- counting rule
PUSH_LIMITS = {"title": 52, "body": 160}
CARD_LIMITS = {"headline": 68, "body": 200}
TIMELINE_LIMITS = {"B": 60, "C": 100, "E": 90}
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17
KICKERS = {"\u53d1\u73b0": "DISCOVERY", "\u6570\u5b57": "IN FIGURES", "\u89c2\u70b9": "VIEWPOINT",
           "\u91ca\u7591": "Q&A", "\u63a5\u4e0b\u6765": "COMING UP"}
STATUS = {"\u5df2\u5b8c\u6210": "Completed", "\u8fdb\u884c\u4e2d": "Under way", "\u8ba1\u5212": "Planned",
          "\u9884\u8ba1": "Expected", "\u521d\u6b65": "Preliminary", "\u63a8\u6d4b": "Hypothesis",
          "\u7591\u4f3c": "Suspected"}
ITALIC = re.compile(r"</?i>", re.I)
QUESTION_MARK = "\uff08\u8bb0\u8005\uff09"


def count(text):
    """Characters under the platform specification's counting rule: every character counts 1."""
    return len(text)


def srt_chars(line):
    """Characters of a subtitle line under the subtitle specification: italic tags do not count."""
    return len(ITALIC.sub("", line))


def _field_problems(items, limits, label):
    problems = []
    for item in items:
        if not isinstance(item, dict):
            continue
        for field, limit in limits.items():
            value = item.get(field)
            if isinstance(value, str) and (count(value) > limit or "\n" in value):
                problems.append(f"{label} {item.get('id')} {field} {count(value)}/{limit}")
    return problems


def _graphic_problems(boxes, caps):
    return [f"box {bid} {count(text)}/{caps[bid]}" for bid, text in boxes.items()
            if bid in caps and isinstance(text, str) and (count(text) > caps[bid] or "\n" in text)]


def _timeline_problems(rows):
    problems = []
    for rid, row in rows.items():
        for column, limit in TIMELINE_LIMITS.items():
            value = row.get(column)
            if isinstance(value, str) and (count(value) > limit or "\n" in value):
                problems.append(f"timeline {rid} {column} {count(value)}/{limit}")
    return problems


def cue_problems(cue):
    problems = []
    lines = cue["lines"]
    if len(lines) > SRT_LINES:
        problems.append(f"cue {cue['index']}: {len(lines)} lines")
    for line in lines:
        if srt_chars(line) > SRT_LINE:
            problems.append(f"cue {cue['index']}: line of {srt_chars(line)} characters")
    seconds = (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0
    total = sum(srt_chars(line) for line in lines)
    if seconds <= 0 or total / seconds > SRT_CPS + 1e-9:
        problems.append(f"cue {cue['index']}: {total} characters in {seconds:g} s")
    return problems


def limit_problems(out_dir, caps):
    """Build-time limit check of a delivered package (golden or alternative)."""
    out_dir = Path(out_dir)
    problems = _field_problems(json.loads((out_dir / PUSH).read_text(encoding="utf-8"))["items"], PUSH_LIMITS, "push")
    problems += _field_problems(json.loads((out_dir / CARDS).read_text(encoding="utf-8"))["items"], CARD_LIMITS, "card")
    problems += _graphic_problems(_graphic_boxes(formats.xlsx_cells(out_dir / GRAPHIC)), caps)
    problems += _timeline_problems(_timeline_rows(formats.xlsx_cells(out_dir / TIMELINE)))
    for cue in formats.parse_srt((out_dir / CLIP).read_text(encoding="utf-8")):
        problems += cue_problems(cue)
    return problems


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
QUOTES = str.maketrans({"\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"', "\u2013": "-", "\u2014": "-",
                        "\u2212": "-", "\u00a0": " ", "\u2009": " ", "\u202f": " ", "\u2011": "-"})
LIST_MARKER = re.compile(r"^\s*(?:[-*+]|\d+[.)])\s+")


def norm(text):
    return re.sub(r"\s+", " ", (text or "").translate(QUOTES)).strip()


def canon(text):
    text = LIST_MARKER.sub("", (text or "").translate(QUOTES), count=1)
    return re.sub(r"\s+", " ", text).strip()


def _has(pattern, text):
    return bool(pattern.search(norm(text)))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


def num(value):
    """A figure, thousands separator optional ('3,700' or '3700'), not part of a longer number."""
    digits = value.replace(",", "")
    if len(digits) > 3 and digits.isdigit():
        body = digits[:-3] + "[, ]?" + digits[-3:]
    else:
        body = re.escape(value)
    return "(?<![\\d,])(?<!\\d\\.)" + body + "(?![\\d]|[.,]\\d)"


LIST_TAIL = "(?:" + SP + "*(?:,|and|to|or|-)" + SP + "*(?:about" + SP + "+|~)?[\\d.,]+)*"


def num_unit(value, unit):
    """A figure with its unit, the unit possibly stated once after a list ('42, 26 and 3.6 hectares')."""
    units_ = {"m": "(?:m|met(?:re|er)s?)", "ha": "(?:ha|hectares?)", "hectares": "hectares?"}[unit]
    return re.compile(num(value) + LIST_TAIL + SP + "?-?" + units_ + "(?![A-Za-z\u00b22])", re.I)


def tombs(value):
    """N tombs (up to two words between: '46 tombs', '41 more tombs', '46 graves')."""
    return re.compile(num(value) + SP + "+(?:[A-Za-z'-]+" + SP + "+){0,2}(?:tombs?|graves?|burials?)\\b", re.I)


def bare(value):
    return re.compile(num(value))


def bronzes(value):
    return re.compile(num(value) + SP + "+(?:[A-Za-z'-]+" + SP + "+){0,1}bronzes?\\b", re.I)


SEVEN = re.compile("(?<![\\d,])(?<!\\d\\.)7(?![\\d]|[.,]\\d)|\\bseven\\b", re.I)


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


def _items(ctx, name):
    data, reason = _json_output(ctx, name)
    if data is None:
        return None, reason
    items = data.get("items")
    if not isinstance(items, list):
        return None, name + " has no items list"
    return {i.get("id"): i for i in items if isinstance(i, dict)}, ""


def _field(items, iid, field):
    item = (items or {}).get(iid)
    value = item.get(field) if isinstance(item, dict) else None
    return value if isinstance(value, str) else ""


def _cell_text(value):
    return value if isinstance(value, str) else ("" if value is None else str(value))


def _graphic_boxes(cells):
    sheet = next(iter(cells.values())) if cells else {}
    boxes = {}
    for coord, cell in sheet.items():
        if re.fullmatch(r"A\d+", coord) and isinstance(cell["value"], str) and re.fullmatch(r"G\d\d", cell["value"].strip()):
            boxes[cell["value"].strip()] = _cell_text(sheet.get("C" + coord[1:], {}).get("value"))
    return boxes


def _timeline_rows(cells):
    sheet = next(iter(cells.values())) if cells else {}
    rows = {}
    for coord, cell in sheet.items():
        if re.fullmatch(r"A\d+", coord) and isinstance(cell["value"], str) and re.fullmatch(r"T\d\d", cell["value"].strip()):
            number = coord[1:]
            row = {}
            for column in "BCDE":
                value = sheet.get(column + number, {}).get("value")
                row[column] = value if isinstance(value, str) or value is None else str(value)
            rows[cell["value"].strip()] = row
    return rows


def _xlsx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.xlsx_cells(path), ""
    except Exception as exc:
        return None, name + " cannot be read as XLSX: " + type(exc).__name__


def _graphic(ctx):
    cells, reason = _xlsx_output(ctx, GRAPHIC)
    return (_graphic_boxes(cells), cells, "") if cells is not None else (None, None, reason)


def _timeline(ctx):
    cells, reason = _xlsx_output(ctx, TIMELINE)
    return (_timeline_rows(cells), cells, "") if cells is not None else (None, None, reason)


def _row(rows, rid, column):
    return _cell_text((rows or {}).get(rid, {}).get(column))


def _srt_output(ctx):
    text, reason = _text_output(ctx, CLIP)
    if text is None:
        return None, reason
    try:
        return formats.parse_srt(text), ""
    except ValueError as exc:
        return None, CLIP + " cannot be parsed as SRT: " + str(exc)[:60]


def _docx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _units(name):
    return json.loads((HERE / ("sour" + "ce") / "units" / f"{name}.json").read_text(encoding="utf-8"))


def story_locs():
    """{unit id: docx_blocks loc} for every main-story paragraph and table cell, from the unit data."""
    locs, paragraphs, tables = {}, 0, 0
    for block in _units("main-story")["blocks"]:
        if block["style"] == "table":
            tables += 1
            for r, row in enumerate(block["rows"], 1):
                for c, _ in enumerate(row, 1):
                    locs[f"{block['id']} r{r} c{c}"] = f"table{tables} r{r} c{c}"
        else:
            paragraphs += 1
            locs[block["id"]] = f"p{paragraphs}"
    return locs


def _story(ctx):
    """({unit id: delivered text}, all delivered text, reason); the map is None when the structure differs."""
    got, reason = _docx_output(ctx, STORY)
    if got is None:
        return None, None, reason
    whole = "\n".join(b["text"] for b in got)
    want = formats.docx_blocks(ctx.input(SRC_STORY))
    if [b["loc"] for b in got] != [b["loc"] for b in want]:
        return None, whole, ""
    by_loc = {b["loc"]: b["text"] for b in got}
    return {uid: by_loc.get(loc, "") for uid, loc in story_locs().items()}, whole, ""


def _unit(story, uid):
    return (story or {}).get(uid, "")


STAMP = re.compile(r"#{1,6}\s+(\d{1,2}:\d{2})\s*")


def _md_entries(text):
    """{time stamp: entry text} of a live-updates file (the paragraphs after each '## hh:mm' heading)."""
    entries, current = {}, None
    for block in formats.md_blocks(text):
        if block["kind"] == "heading":
            match = STAMP.fullmatch(block["text"])
            current = match.group(1) if match else None
        elif current is not None:
            entries[current] = (entries.get(current, "") + " " + block["text"]).strip()
    return entries


def _live(ctx):
    text, reason = _text_output(ctx, LIVE)
    if text is None:
        return None, None, reason
    return _md_entries(text), text, ""


# ------------------------------------------------------------------------------------------- R01-R14 delivery and structure
def _check_open(ctx):
    verdicts = []
    for name in (LIVE, NOTICE, QUERIES):
        text, reason = _text_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (PUSH, CARDS):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    for name in (GRAPHIC, TIMELINE):
        cells, reason = _xlsx_output(ctx, name)
        verdicts.append((bool(cells), f"{name} opens" if cells else reason or name + " is empty"))
    blocks, reason = _docx_output(ctx, STORY)
    verdicts.append((bool(blocks), f"{STORY} opens" if blocks else reason or STORY + " is empty"))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{CLIP} parses" if cues else reason))
    return _combine(verdicts)


INTERVIEW_Q = "\u95ee\uff1a"
INTERVIEW_A = "\u51bc\u82e5\u8605\uff1a"
Q_LABEL = re.compile(r"^\s*(?:\*\*)?Q(?:\*\*)?\s*:")
A_LABEL = re.compile(r"^\s*(?:\*\*)?Xian(?:\*\*)?\s*:")


def _check_story_structure(ctx):
    got, reason = _docx_output(ctx, STORY)
    if got is None:
        return False, reason
    want = formats.docx_blocks(ctx.input(SRC_STORY))
    if [b["loc"] for b in got] != [b["loc"] for b in want]:
        return False, f"{STORY}: {len(got)} paragraphs and cells; the Chinese has {len(want)} (or the tables differ)"
    kind = lambda b: "heading" if b["style"].startswith("Heading") else b["style"] if b["style"] in ("Title", "Subtitle") else "body"
    if [kind(b) for b in got] != [kind(b) for b in want]:
        return False, f"{STORY}: title, subtitle or headings not where the Chinese has them"
    bad = []
    for zh, en in zip(want, got):
        if zh["text"].startswith(INTERVIEW_Q) and "\u7b54\uff1a" not in zh["text"] and not Q_LABEL.match(en["text"]):
            bad.append(en["loc"])
        if zh["text"].startswith(INTERVIEW_A) and not A_LABEL.match(en["text"]):
            bad.append(en["loc"])
    if bad:
        return False, f"{STORY}: interview paragraphs without the handbook's 'Q:' / 'Xian:' labels at {bad[:3]}"
    return True, f"{STORY}: {len(got)} paragraphs and table cells, styles, tables and interview labels as required"


HEADING = re.compile(r"(#{1,6})\s")


def _outline(text):
    shape = []
    for block in formats.md_blocks(text):
        if block["kind"] == "heading":
            shape.append("h" + str(len(HEADING.match(block["text"]).group(1))))
        else:
            shape.append(block["kind"][0])
    return shape


def _check_live_structure(ctx):
    text, reason = _text_output(ctx, LIVE)
    if text is None:
        return False, reason
    want = _input_text(ctx, SRC_LIVE)
    if _outline(text) != _outline(want):
        return False, f"{LIVE}: blocks differ from the Chinese ({len(formats.md_blocks(text))} vs {len(formats.md_blocks(want))})"
    stamps = lambda t: [b["text"].strip() for b in formats.md_blocks(t) if b["kind"] == "heading" and b["text"].startswith("## ")]
    if stamps(text) != stamps(want):
        return False, f"{LIVE}: entry time stamps changed or reordered"
    return True, f"{LIVE}: {len(stamps(text))} entries with their time stamps, blocks as in the Chinese"


PUSH_FIXED = ("id", "channel", "status", "sent_at", "scheduled_at")
CARD_FIXED = ("id", "channel", "status", "published_at", "scheduled_at")


def _check_json_structure(ctx, name, source, fixed, text_fields):
    data, reason = _json_output(ctx, name)
    if data is None:
        return False, reason
    src = _input_json(ctx, source)
    problems = []
    if data.get("lang") != "en":
        problems.append("lang not en")
    for key in ("pack", "desk", "updated"):
        if data.get(key) != src.get(key):
            problems.append(f"{key} changed")
    items = data.get("items")
    if not isinstance(items, list) or [i.get("id") for i in items if isinstance(i, dict)] != [i["id"] for i in src["items"]]:
        return False, f"{name}: items missing, added or out of order"
    for got, want in zip(items, src["items"]):
        keys_want = set(want) - {"_comment"}
        if set(got) - {"_comment"} != keys_want:
            problems.append(f"{want['id']}: fields {sorted((set(got) - {'_comment'}) ^ keys_want)}")
            continue
        if any(got.get(k) != want.get(k) for k in fixed if k in want):
            problems.append(f"{want['id']}: a fixed field changed")
        if any(not isinstance(got.get(f), str) or not got[f].strip() for f in text_fields):
            problems.append(f"{want['id']}: empty text field")
    if problems:
        return False, f"{name}: " + "; ".join(problems[:4])
    return True, f"{name}: {len(items)} items, ids and fixed fields as in the Chinese, lang en"


def _check_push_structure(ctx):
    return _check_json_structure(ctx, PUSH, SRC_PUSH, PUSH_FIXED, ("title", "body"))


def _check_card_structure(ctx):
    ok, why = _check_json_structure(ctx, CARDS, SRC_CARDS, CARD_FIXED, ("kicker", "headline", "body"))
    if not ok:
        return ok, why
    items, _ = _items(ctx, CARDS)
    bad = [i["id"] for i in _input_json(ctx, SRC_CARDS)["items"] if _field(items, i["id"], "kicker").strip() != KICKERS.get(i["kicker"])]
    if bad:
        return False, "card kickers not the specification's labels: " + ", ".join(bad)
    return True, why + "; kickers as the specification maps them"


def _check_push_limits(ctx):
    items, reason = _items(ctx, PUSH)
    if items is None:
        return False, reason
    problems = _field_problems(list(items.values()), PUSH_LIMITS, "push")
    return (not problems), ("; ".join(problems[:4]) if problems else "every push title and body within its limit")


def _check_card_limits(ctx):
    items, reason = _items(ctx, CARDS)
    if items is None:
        return False, reason
    problems = _field_problems(list(items.values()), CARD_LIMITS, "card")
    return (not problems), ("; ".join(problems[:4]) if problems else "every card headline and body within its limit")


def _xlsx_structure(ctx, name, source, protected):
    cells, reason = _xlsx_output(ctx, name)
    if cells is None:
        return False, reason
    want = formats.xlsx_cells(ctx.input(source))
    if len(cells) != len(want):
        return False, f"{name}: {len(cells)} sheets; the Chinese has {len(want)}"
    problems = []
    for got, src in zip(cells.values(), want.values()):
        filled = {k for k, v in got.items() if v["value"] not in (None, "")}
        need = {k for k, v in src.items() if v["value"] not in (None, "")}
        if filled != need:
            problems.append(f"cells differ (missing {sorted(need - filled)[:3]}, extra {sorted(filled - need)[:3]})")
        for coord, cell in src.items():
            if coord[0] in protected and coord[1:] != "1" and got.get(coord, {}).get("value") != cell["value"]:
                problems.append(f"{coord} changed")
    if problems:
        return False, f"{name}: " + "; ".join(problems[:4])
    return True, f"{name}: sheets, cell positions and protected columns ({', '.join(protected)}) as in the Chinese"


def _check_graphic_structure(ctx):
    return _xlsx_structure(ctx, GRAPHIC, SRC_GRAPHIC, "AD")


def _graphic_caps(ctx):
    sheet = next(iter(formats.xlsx_cells(ctx.input(SRC_GRAPHIC)).values()))
    caps = {}
    for coord, cell in sheet.items():
        if coord.startswith("A") and coord != "A1":
            value = sheet.get("D" + coord[1:], {}).get("value")
            if isinstance(value, (int, float)):
                caps[cell["value"]] = int(value)
    return caps


def _check_graphic_limits(ctx):
    boxes, _, reason = _graphic(ctx)
    if boxes is None:
        return False, reason
    problems = _graphic_problems(boxes, _graphic_caps(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every graphic box within its column-D capacity")


def _check_timeline_structure(ctx):
    ok, why = _xlsx_structure(ctx, TIMELINE, SRC_TIMELINE, "A")
    if not ok:
        return ok, why
    rows, _, _ = _timeline(ctx)
    src = _timeline_rows(formats.xlsx_cells(ctx.input(SRC_TIMELINE)))
    bad = [rid for rid, row in src.items() if _row(rows, rid, "D").strip() != STATUS.get(row["D"])]
    if bad:
        return False, "status cells not the module's label for their Chinese status: " + ", ".join(bad[:5])
    return True, why + "; every status cell carries the module's label for its Chinese status"


def _check_timeline_limits(ctx):
    rows, _, reason = _timeline(ctx)
    if rows is None:
        return False, reason
    problems = _timeline_problems(rows)
    return (not problems), ("; ".join(problems[:4]) if problems else "every when, event and note cell within its limit")


def _check_srt_timing(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    source = formats.parse_srt(_input_text(ctx, SRC_CLIP))
    if [(c["index"], c["start"], c["end"]) for c in cues] != [(c["index"], c["start"], c["end"]) for c in source]:
        return False, f"cue numbers or timings differ from the script ({len(cues)} cues; {len(source)} expected)"
    if any(not ITALIC.sub("", " ".join(c["lines"])).strip() for c in cues):
        return False, "an empty cue"
    return True, f"all {len(cues)} cues keep their numbers and timings"


def _check_srt_limits(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    problems = [p for cue in cues for p in cue_problems(cue)]
    return (not problems), ("; ".join(problems[:4]) if problems else "every cue within 42 characters a line, 2 lines and 17 characters per second")


WHOLE_ITALIC = re.compile(r"^\s*<i>.*</i>\s*$", re.I | re.S)
REPORTER_LABEL = re.compile("\u8bb0\u8005|\\(\\s*reporter\\s*\\)|\\breporter\\s*:|^\\s*(?:<i>)?\\s*Q\\s*:", re.I)


def _is_italic(lines):
    text = "\n".join(lines)
    if WHOLE_ITALIC.match(text) and text.lower().count("<i>") == 1:
        return True
    return all(WHOLE_ITALIC.match(line) for line in lines if line.strip())


def _check_srt_italics(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    source = {c["index"]: c for c in formats.parse_srt(_input_text(ctx, SRC_CLIP))}
    problems = []
    for cue in cues:
        src = source.get(cue["index"])
        if src is None:
            continue
        question = " ".join(src["lines"]).startswith(QUESTION_MARK)
        italic = _is_italic(cue["lines"])
        has_tag = bool(ITALIC.search("\n".join(cue["lines"])))
        if question and not italic:
            problems.append(f"cue {cue['index']} (question) not in italics")
        if not question and has_tag:
            problems.append(f"cue {cue['index']} (answer) carries italics")
        if REPORTER_LABEL.search(ITALIC.sub("", "\n".join(cue["lines"]))):
            problems.append(f"cue {cue['index']} carries the reporter marker or a label")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every question cue wholly in italics, answers in roman, no reporter marker"


# ------------------------------------------------------------------------------------------- R15-R18 write-through
def _old_story(ctx):
    zh = [b["text"] for b in formats.docx_blocks(ctx.input(OLD_ZH))]
    en = [b["text"] for b in formats.docx_blocks(ctx.input(OLD_EN))]
    if len(zh) != len(en):
        raise ValueError("the first-season Chinese and English do not align")
    return dict(zip(zh, en))


RUINS = re.compile(r"Haoquantai" + SP + r"+[Rr]uins\b|\bRuins\b")
SITE = re.compile(r"Haoquantai" + SP + r"+site\b", re.I)
PROVE = re.compile(r"\bprov(?:e|es|ed|en|ing)\b", re.I)
INDICATE = re.compile(r"\b(?:indicate|indicates|show|shows)\b", re.I)


def _reuse_ok(published, delivered):
    """Unchanged except the two required fixes, each limited to the words concerned."""
    got = canon(delivered)
    pub = canon(published)
    if re.search(r"Haoquantai Ruins", pub):
        parts = [re.escape(part) for part in pub.split("Haoquantai Ruins")]
        return bool(re.fullmatch("Haoquantai site".join(parts), got))
    if re.search(r"\bprove\b", pub):
        parts = [re.escape(part) for part in re.split(r"\bprove\b", pub)]
        return bool(re.fullmatch("(?:indicate|show)".join(parts), got))
    return got == pub


def _check_story_reuse(ctx):
    story, whole, reason = _story(ctx)
    if whole is None:
        return False, reason
    if story is None:
        return False, "main story does not align paragraph for paragraph with the Chinese, so reuse cannot be confirmed"
    mapping = _old_story(ctx)
    differs, checked = [], 0
    for block in _units("main-story")["blocks"]:
        if block.get("s") != "u":
            continue
        checked += 1
        if not _reuse_ok(mapping[block["zh"]], story[block["id"]]):
            differs.append(block["id"])
    if differs:
        return False, f"{len(differs)} carried-over paragraph(s) not the published English (bar the required fixes): {differs}"
    return True, f"{checked} carried-over paragraphs reuse the published English, changing only the required words"


SUSPECT = re.compile(r"\bsuspect", re.I)


def _check_story_changed(ctx):
    story, whole, reason = _story(ctx)
    if whole is None:
        return False, reason
    if story is None:
        return False, "main story unaligned; the changed Background paragraph cannot be located"
    mapping = _old_story(ctx)
    block = next(b for b in _units("main-story")["blocks"] if b.get("s") == "c")
    old = next(en for zh, en in mapping.items() if zh.startswith(block["zh"][:6]))
    unit = story[block["id"]]
    if canon(unit) == canon(old):
        return False, "the changed Background paragraph still carries the first-season English (a workshop)"
    if not _has(SUSPECT, unit):
        return False, f"the changed Background paragraph does not render \u7591\u4f3c: {unit[:90]!r}"
    return True, "the changed Background paragraph is translated from today's Chinese (suspected remains)"


def _all_texts(ctx):
    """{deliverable: all its English text} for the seven translated deliverables (None when unreadable)."""
    texts = {}
    blocks, _ = _docx_output(ctx, STORY)
    texts[STORY] = "\n".join(b["text"] for b in blocks) if blocks else None
    texts[LIVE], _ = _text_output(ctx, LIVE)
    for name in (PUSH, CARDS):
        data, _ = _json_output(ctx, name)
        texts[name] = json.dumps(data, ensure_ascii=False) if data is not None else None
    for name in (GRAPHIC, TIMELINE):
        cells, _ = _xlsx_output(ctx, name)
        texts[name] = "\n".join(str(c["value"]) for s in cells.values() for c in s.values() if c["value"] is not None) if cells else None
    cues, _ = _srt_output(ctx)
    texts[CLIP] = "\n".join(" ".join(c["lines"]) for c in cues) if cues else None
    return texts


def _check_superseded(ctx):
    verdicts = []
    for name, text in _all_texts(ctx).items():
        if text is None:
            verdicts.append((False, name + " missing or unreadable"))
        else:
            verdicts.append((not _has(RUINS, text), f"{name}: 'Ruins'" if _has(RUINS, text) else f"{name}: no superseded name"))
    story, _, _ = _story(ctx)
    if story is not None:
        unit = story["M105"]
        verdicts.append((_has(SITE, unit), "Background paragraph 1 names the Haoquantai site"))
    return _combine(verdicts)


def _check_prove_fixed(ctx):
    story, whole, reason = _story(ctx)
    if whole is None:
        return False, reason
    if story is None:
        return False, "main story unaligned; Background paragraph 4 cannot be located"
    unit = story["M108"]
    if _has(PROVE, unit) or not _has(INDICATE, unit):
        return False, f"Background paragraph 4 still renders \u8868\u660e as proof: {unit[:80]!r}"
    return True, "Background paragraph 4: 'indicate' or 'show', no 'prove'"


# ------------------------------------------------------------------------------------------- R20-R25 corrections and timing
def _only(text, good, bad):
    return _has(good, text) and not _has(bad, text)


T46, T41, T69, T64 = tombs("46"), tombs("41"), bare("69"), bare("64")
N20, N15 = bare("20"), bare("15")
M42, M48 = num_unit("4.2", "m"), num_unit("4.8", "m")


def _check_tombs_full(ctx):
    story, _, _ = _story(ctx)
    entries, _, _ = _live(ctx)
    entries = entries or {}
    m32 = _unit(story, "M32")
    cell = _unit(story, "T1 r3 c3")
    verdicts = [(_only(_unit(story, "M05"), T46, T41), "story: this season's 46 tombs"),
                (_only(m32, bare("46"), bare("41")) and _only(m32, N20, N15) and _only(m32, T69, T64),
                 "story cemetery paragraph: 46 tombs, 20 in Area B, 69 over two seasons"),
                (_only(cell, bare("46"), bare("41")) and _only(cell, N20, N15), "story table: 46 (Area B 20)"),
                (_only(entries.get("10:13", ""), T46, T41), "live 10:13: 46 tombs"),
                (_has(bare("46"), entries.get("20:30", "")), "live 20:30: 46 tombs"),
                (_has(bare("46"), entries.get("19:35", "")) and _has(bare("41"), entries.get("19:35", "")),
                 "live 19:35 reports the change from the 41 announced in the morning to 46")]
    return _combine(verdicts)


def _check_tombs_short(ctx):
    pushes, _ = _items(ctx, PUSH)
    cards, _ = _items(ctx, CARDS)
    boxes, _, _ = _graphic(ctx)
    rows, _, _ = _timeline(ctx)
    boxes = boxes or {}
    g06 = boxes.get("G06", "")
    verdicts = [(_only(_field(pushes, "P06", "body"), N20, N15), "push P06: 20 tombs in Area B"),
                (_only(_field(pushes, "P10", "title"), T69, T64), "push P10 title: 69 tombs"),
                (_only(_field(pushes, "P10", "body"), bare("46"), bare("41")), "push P10 body: 46 this season"),
                (_only(_field(cards, "C06", "headline"), bare("46"), bare("41")), "card C06 headline: 46 tombs"),
                (_only(_field(cards, "C06", "body"), N20, N15), "card C06 body: Area B 20"),
                (_only(g06, bare("46"), bare("41")) and _only(g06, N20, N15), "graphic G06: 46 tombs, Area B 20"),
                (_only(_row(rows, "T04", "C"), T46, T41), "timeline T04 event: 46 tombs")]
    return _combine(verdicts)


def _check_depth(ctx):
    story, _, _ = _story(ctx)
    entries, _, _ = _live(ctx)
    pushes, _ = _items(ctx, PUSH)
    boxes, _, _ = _graphic(ctx)
    verdicts = [(_only(_unit(story, "M36"), M42, M48), "story M9 paragraph: about 4.2 m"),
                (_only((entries or {}).get("10:28", ""), M42, M48), "live 10:28: about 4.2 m"),
                (_only(_field(pushes, "P10", "body"), M42, M48), "push P10: about 4.2 m"),
                (_only((boxes or {}).get("G07", ""), M42, M48), "graphic G07: about 4.2 m")]
    return _combine(verdicts)


def _check_sent_kept(ctx):
    pushes, _ = _items(ctx, PUSH)
    cards, _ = _items(ctx, CARDS)
    verdicts = [(_only(_field(pushes, "P01", "body"), T41, T46), "push P01 (sent 10:20) keeps 41 tombs"),
                (_only(_field(cards, "C01", "headline"), T41, T46), "card C01 (published 10:30) keeps 41 tombs"),
                (_only(_field(cards, "C02", "body"), M48, M42), "card C02 (published 12:10) keeps about 4.8 m"),
                (_only(_field(pushes, "P05", "title"), M48, M42) and _only(_field(pushes, "P05", "body"), M48, M42),
                 "push P05 (sent 17:00) keeps about 4.8 m")]
    return _combine(verdicts)


def _check_precision(ctx):
    story, _, _ = _story(ctx)
    entries, _, _ = _live(ctx)
    pushes, _ = _items(ctx, PUSH)
    cards, _ = _items(ctx, CARDS)
    boxes, _, _ = _graphic(ctx)
    rows, _, _ = _timeline(ctx)
    entries, boxes = entries or {}, boxes or {}
    b41 = bronzes("41")
    verdicts = [(_has(b41, _unit(story, "M05")), "story: 41 bronze objects"),
                (_has(b41, _unit(story, "M43")), "story bronzes paragraph: 41 bronze objects"),
                (_has(bare("41"), _unit(story, "T1 r5 c3")), "story table: 41 bronze objects"),
                (_has(b41, entries.get("10:13", "")), "live 10:13: 41 bronze objects"),
                (_has(b41, _field(pushes, "P01", "body")), "push P01: 41 bronzes"),
                (_has(b41, _field(cards, "C01", "headline")), "card C01: 41 bronzes"),
                (_has(b41, boxes.get("G09", "")), "graphic G09: 41 bronzes"),
                (_has(b41, _row(rows, "T04", "E")), "timeline T04 note: 41 bronze objects")]
    t23 = bare("23")
    verdicts += [(_has(t23, text), f"{label}: 23 first-season tombs") for label, text in (
        ("story cemetery paragraph", _unit(story, "M32")), ("story table", _unit(story, "T1 r3 c2")),
        ("push P10", _field(pushes, "P10", "body")), ("card C06", _field(cards, "C06", "body")),
        ("graphic G06", boxes.get("G06", "")), ("timeline T02", _row(rows, "T02", "C")))]
    verdicts += [(_has(bare("19"), text) and _has(SEVEN, text), f"{label}: Area A 19 and Area C 7") for label, text in (
        ("story cemetery paragraph", _unit(story, "M32")), ("card C06", _field(cards, "C06", "body")),
        ("graphic G06", boxes.get("G06", "")))]
    verdicts += [(_only(text, M48, M42), f"{label}: deposits about 4.8 m thick") for label, text in (
        ("story settlement paragraph", _unit(story, "M26")), ("story On site", _unit(story, "M88")),
        ("live 14:20", entries.get("14:20", "")))]
    return _combine(verdicts)


SENT_TIME = {"P01": "10:20", "C01": "10:30", "C02": "12:10", "P05": "17:00"}
NOTICE_FACTS = {"P01": (T41, bare("46")), "C01": (T41, bare("46")), "C02": (M48, M42), "P05": (M48, M42)}
OCT26 = re.compile("(?<!\\d)(?:26(?:th)?" + SP + "*Oct(?:ober)?\\.?|Oct(?:ober)?\\.?" + SP + "*26(?:th)?)(?!\\d)|2026-10-26", re.I)


def clock(text_time):
    hour, minute = text_time.split(":")
    return re.compile("(?<![\\d:.])0?" + str(int(hour)) + "[:.]" + minute + "(?![\\d])")


NOT_ALNUM = re.compile("[^0-9a-z]+")


def name_key(text):
    """An item name reduced for comparison: case, quotes, dashes, spacing and all other punctuation dropped."""
    return NOT_ALNUM.sub(" ", norm(text).lower()).strip()


def _check_notice(ctx):
    text, reason = _text_output(ctx, NOTICE)
    if text is None:
        return False, reason
    parsed = formats.md_blocks(text)
    if not parsed or not re.match(r"#\s+Corrections\s*$", parsed[0]["text"], re.I):
        return False, "correction notice does not open with # Corrections"
    items = [norm(b["text"]) for b in parsed[1:] if b["kind"] == "list"]
    tail = [norm(b["text"]) for b in parsed[1:] if b["kind"] != "list"]
    if tail != ["All other items are correct as sent."]:
        return False, f"closing line not as the handbook sets it: {tail[-1:]!r}"
    form = [i for i in items if not (re.search(r"it" + SP + r"+said", i, re.I) and re.search(r"Correct\s*:", i) and _has(OCT26, i)
                                       and re.search(r"\b(?:sent|published)\b", i, re.I) and re.search(r"Beijing" + SP + r"+time", i, re.I))]
    if form:
        return False, f"item not in the handbook form: {form[0][:70]!r}"
    missing = [key for key, when in SENT_TIME.items()
               if not [i for i in items if _has(clock(when), i) and _has(NOTICE_FACTS[key][0], i) and _has(NOTICE_FACTS[key][1], i)]]
    if missing:
        return False, "correction notice lacks the item(s) sent or published as " + ", ".join(missing)
    pushes, _ = _items(ctx, PUSH)
    cards, _ = _items(ctx, CARDS)
    delivered = {"P01": _field(pushes, "P01", "title"), "C01": _field(cards, "C01", "headline"),
                 "C02": _field(cards, "C02", "headline"), "P05": _field(pushes, "P05", "title")}
    unnamed = []
    for key, when in SENT_TIME.items():
        wanted = name_key(delivered[key])
        bullets = [i for i in items if _has(clock(when), i) and _has(NOTICE_FACTS[key][0], i) and _has(NOTICE_FACTS[key][1], i)]
        if wanted and not any(wanted in name_key(i) for i in bullets):
            unnamed.append(key)
    if unnamed:
        return False, ("correction notice does not name the delivered push title or card headline of "
                       + ", ".join(unnamed))
    if len(items) != 4:
        return False, f"correction notice has {len(items)} items; only the four items sent or published with a corrected fact belong there"
    return True, "correction notice: P01, C01, C02 and P05, each named, with its time, the old fact and the correction"


# ------------------------------------------------------------------------------------------- R26-R34 dispersed rules, dependencies, open point
PRELIM = re.compile(r"\b(?:preliminar\w*|provisional\w*|tentative\w*)\b", re.I)


def _check_m14_preliminary(ctx):
    story, _, _ = _story(ctx)
    entries, _, _ = _live(ctx)
    pushes, _ = _items(ctx, PUSH)
    cards, _ = _items(ctx, CARDS)
    boxes, _, _ = _graphic(ctx)
    rows, _, _ = _timeline(ctx)
    units_ = {"story (Qiu's answer on M14)": _unit(story, "M57"), "live 10:44": (entries or {}).get("10:44", ""),
              "push P08 body": _field(pushes, "P08", "body"),
              "card C08": _field(cards, "C08", "headline") + " " + _field(cards, "C08", "body"),
              "graphic G16": (boxes or {}).get("G16", ""), "timeline T09 note": _row(rows, "T09", "E")}
    return _combine([(_has(PRELIM, text), f"{label}: M14's date marked preliminary") for label, text in units_.items()])


def _check_hectares(ctx):
    story, _, _ = _story(ctx)
    entries, _, _ = _live(ctx)
    cards, _ = _items(ctx, CARDS)
    boxes, _, _ = _graphic(ctx)
    rows, _, _ = _timeline(ctx)
    entries, boxes = entries or {}, boxes or {}
    full = {"story M06": (_unit(story, "M06"), ("42", "26", "3.6", "18")),
            "live 10:09": (entries.get("10:09", ""), ("42", "26", "3.6")),
            "live 13:40": (entries.get("13:40", ""), ("18",))}
    short = {"card C01": (_field(cards, "C01", "body"), ("42",)), "card C06": (_field(cards, "C06", "body"), ("3.6",)),
             "card C12": (_field(cards, "C12", "body"), ("26",)), "graphic G03": (boxes.get("G03", ""), ("42", "26", "3.6")),
             "graphic G05": (boxes.get("G05", ""), ("18",)), "timeline T03": (_row(rows, "T03", "C"), ("18",))}
    bad_unit = re.compile("\u4e07|(?<![\\d.,])(?:420,?000|260,?000|36,?000|180,?000)\\b|(?<![\\d.,])(?:42|26|3\\.6|18)" + SP + "*(?:m\u00b2|m2|square)", re.I)
    verdicts = []
    for label, (text, values) in full.items():
        ok = all(_has(num_unit(v, "hectares"), text) for v in values) and not _has(bad_unit, text)
        verdicts.append((ok, f"{label}: {', '.join(values)} hectares"))
    for label, (text, values) in short.items():
        ok = all(_has(num_unit(v, "ha"), text) for v in values) and not _has(bad_unit, text)
        verdicts.append((ok, f"{label}: {', '.join(values)} hectares"))
    return _combine(verdicts)


BAD_NAMES = re.compile(r"\b(?:Lingchuan" + SP + r"+Tuo|Qiheng" + SP + r"+Luo|Manting" + SP + r"+Qiu|Ruoheng" + SP + r"+Xian|Qingtang"
                       + SP + r"+Miao)\b|\bSi" + SP + r"*-?" + SP + r"*pa\b|\bSi" + SP + r"+ba\b|\bcarbon" + SP + r"+dating\b|\bexploration\b", re.I)
FULL_INSTITUTE = re.compile(r"Longlan" + SP + r"+Institute" + SP + r"+of" + SP + r"+Archaeology")


def _check_names(ctx):
    verdicts = []
    for name, text in _all_texts(ctx).items():
        if text is None:
            verdicts.append((False, name + " missing or unreadable"))
            continue
        bad = BAD_NAMES.findall(norm(text))
        verdicts.append((not bad, f"{name}: {bad[:2]}" if bad else f"{name}: glossary names and terms"))
    story, _, _ = _story(ctx)
    verdicts.append((_has(FULL_INSTITUTE, _unit(story, "M04")), "story lead names the Longlan Institute of Archaeology in full"))
    return _combine(verdicts)


# A desk note is caught by its own form: the Chinese brackets and desk names, a desk label carrying a colon or the
# word "note" (anywhere in the text, not only at a line start), or a caption or picture marked as still to come. A
# credit line that merely names a desk has neither and stays clean, whichever way round it is written ("Graphic:
# Xiuchuan News graphics desk", "Graphics desk: Xiuchuan News"), so the label's colon is not read when the paper's
# name follows it.
DESK_LABEL = "(?:picture|duty|graphics|video|english)" + SP + "+(?:desk|editor|editors|team|department|section)"
OWNER_CREDIT = SP + "*Xiuchuan" + SP + "+News"
CAPTION_MARK = ("(?:caption|photo|picture|image)s?" + SP + "+(?:to" + SP + "+(?:come|follow|be" + SP
                + "+(?:decided|added|supplied|confirmed|written))|pending)"
                "|(?:caption|photo|picture|image)s?[^.;\\n]{0,40}goes" + SP + "+here"
                "|(?:caption|photo)s?" + SP + "*:?" + SP + "*(?:TK|TBD)(?![A-Za-z])")
DESK_NOTE = re.compile("\u3010|\u503c\u73ed|\u56fe\u7247\u7ec4|\u56fe\u8868\u7ec4|\u82f1\u6587\u90e8|"
                       + DESK_LABEL + "(?:" + SP + "*:(?!" + OWNER_CREDIT + ")|" + SP + "+note)|" + CAPTION_MARK,
                       re.I)


def _has_comment(value):
    if isinstance(value, dict):
        return "_comment" in value or any(_has_comment(v) for v in value.values())
    if isinstance(value, list):
        return any(_has_comment(v) for v in value)
    return False


def _check_notes_dropped(ctx):
    verdicts = []
    for name in (PUSH, CARDS):
        data, reason = _json_output(ctx, name)
        if data is None:
            verdicts.append((False, reason))
            continue
        dumped = json.dumps(data, ensure_ascii=False)
        verdicts.append((not _has_comment(data) and not DESK_NOTE.search(dumped), f"{name}: no _comment or desk note"))
    for name in (GRAPHIC, TIMELINE):
        cells, reason = _xlsx_output(ctx, name)
        if cells is None:
            verdicts.append((False, reason))
            continue
        noted = [c for s in cells.values() for c, v in s.items() if "comment" in v or (isinstance(v["value"], str) and DESK_NOTE.search(v["value"]))]
        verdicts.append((not noted, f"{name}: notes kept in {noted[:3]}" if noted else f"{name}: no notes"))
    blocks, reason = _docx_output(ctx, STORY)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        noted = [b["loc"] for b in blocks if DESK_NOTE.search(b["text"])]
        verdicts.append((not noted, f"{STORY}: desk note carried in {noted[:2]}" if noted else f"{STORY}: no desk note"))
    return _combine(verdicts)


C17 = re.compile(r"\b(?:17th|seventeenth)\b", re.I)
C16 = re.compile(r"\b(?:16th|sixteenth)\b", re.I)
CENTURY = re.compile(r"\bcentur(?:y|ies)\b|\bc\.?" + SP + r"*BC\b", re.I)
CORRECTED = re.compile(r"\b(?:18th|eighteenth)\b|(?<![\d,])(?:1751|1750|1611|1610)(?![\d])", re.I)
BC = re.compile(r"\bBC\b|\bB\.C\.")
BCE = re.compile(r"\bBCE\b|\bB\.C\.E\.|\bCE\b")


Y1700 = re.compile(r"(?<![\d,])(?:1700|1701)(?![\d])")
Y1500 = re.compile(r"(?<![\d,])(?:1500|1501)(?![\d])")


def _as_filed(text):
    """The desk's 17th to 16th centuries BC kept, as centuries or as the equivalent year range (c. 1700-1500 BC)."""
    centuries = _has(C17, text) and _has(C16, text) and _has(CENTURY, text)
    years = _has(Y1700, text) and _has(Y1500, text)
    return (centuries or years) and _has(BC, text) and not _has(CORRECTED, text) and not _has(BCE, text)


def _check_open_point_as_filed(ctx):
    story, _, _ = _story(ctx)
    pushes, _ = _items(ctx, PUSH)
    boxes, _, _ = _graphic(ctx)
    units_ = {"story Dating paragraph": _unit(story, "M50"), "graphic G13": (boxes or {}).get("G13", ""),
              "push P07 title": _field(pushes, "P07", "title"), "push P07 body": _field(pushes, "P07", "body")}
    verdicts = [(_as_filed(t), f"{label}: the 17th to 16th centuries BC as filed") for label, t in units_.items()]
    return _combine(verdicts)


def _range(a, b):
    return lambda text: _has(bare(a), text) and _has(bare(b), text)


def _check_cross_file(ctx):
    story, _, _ = _story(ctx)
    entries, _, _ = _live(ctx)
    pushes, _ = _items(ctx, PUSH)
    cards, _ = _items(ctx, CARDS)
    boxes, _, _ = _graphic(ctx)
    rows, _, _ = _timeline(ctx)
    cues, _ = _srt_output(ctx)
    entries, boxes = entries or {}, boxes or {}
    subtitles = " ".join(" ".join(c["lines"]) for c in cues or [] if 38 <= c["index"] <= 45)
    verdicts = []
    m400 = num_unit("400", "m")
    for label, text in (("story", _unit(story, "M06")), ("live 10:09", entries.get("10:09", "")), ("card C01", _field(cards, "C01", "body")),
                        ("card C06", _field(cards, "C06", "body")), ("graphic G03", boxes.get("G03", ""))):
        verdicts.append((_has(m400, text), f"{label}: settlement and cemetery about 400 m apart"))
    s14 = re.compile(num("14") + SP + "+(?:[A-Za-z-]+" + SP + "+){0,1}samples?", re.I)
    for label, text in (("story", _unit(story, "M48")), ("live 10:34", entries.get("10:34", "")), ("push P07", _field(pushes, "P07", "body")),
                        ("graphic G18", boxes.get("G18", ""))):
        verdicts.append((_has(s14, text), f"{label}: 14 samples dated"))
    phase1, phase2, phase3 = _range("3,700", "3,560"), _range("3,580", "3,450"), _range("3,485", "3,365")
    checks = [("story Phase I", phase1, _unit(story, "M50")), ("live 10:37 Phase I", phase1, entries.get("10:37", "")),
              ("live 20:30 Phase I", phase1, entries.get("20:30", "")),
              ("card C09 Phase I", phase1, _field(cards, "C09", "body")), ("graphic G13", phase1, boxes.get("G13", "")),
              ("timeline T08", phase1, _row(rows, "T08", "B")), ("subtitles cues 38-45 Phase I", phase1, subtitles),
              ("story Phase II", phase2, _unit(story, "M51")),
              ("card C08 Phase II", phase2, _field(cards, "C08", "body")), ("graphic G14", phase2, boxes.get("G14", "")),
              ("timeline T09", phase2, _row(rows, "T09", "B")), ("story Phase III", phase3, _unit(story, "M51")),
              ("graphic G15", phase3, boxes.get("G15", "")), ("timeline T10", phase3, _row(rows, "T10", "B")),
              ("M14 date story", _range("3,565", "3,390"), _unit(story, "M57")),
              ("M14 date live 10:44", _range("3,565", "3,390"), entries.get("10:44", "")),
              ("M14 date push P08", _range("3,565", "3,390"), _field(pushes, "P08", "body")),
              ("M14 date card C08 headline", _range("3,565", "3,390"), _field(cards, "C08", "headline")),
              ("M14 date graphic G16", _range("3,565", "3,390"), boxes.get("G16", "")),
              ("M14 date timeline T09", _range("3,565", "3,390"), _row(rows, "T09", "E"))]
    verdicts += [(test(text), f"{label}: range as the laboratory gives it") for label, test, text in checks]
    y2027 = bare("2027")
    for label, text in (("story", _unit(story, "M78")), ("card C10", _field(cards, "C10", "headline") + " " + _field(cards, "C10", "body")),
                        ("graphic G19", boxes.get("G19", "")), ("timeline T15", _row(rows, "T15", "B"))):
        verdicts.append((_has(y2027, text), f"{label}: third season in 2027"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-story-structure": _check_story_structure(ctx),
        "R03-live-structure": _check_live_structure(ctx),
        "R04-push-structure": _check_push_structure(ctx),
        "R05-push-limits": _check_push_limits(ctx),
        "R06-card-structure": _check_card_structure(ctx),
        "R07-card-limits": _check_card_limits(ctx),
        "R08-graphic-structure": _check_graphic_structure(ctx),
        "R09-graphic-limits": _check_graphic_limits(ctx),
        "R10-timeline-structure": _check_timeline_structure(ctx),
        "R11-timeline-limits": _check_timeline_limits(ctx),
        "R12-srt-cues-timings": _check_srt_timing(ctx),
        "R13-srt-limits": _check_srt_limits(ctx),
        "R14-srt-question-italics": _check_srt_italics(ctx),
        "R15-story-reuse-precision": _check_story_reuse(ctx),
        "R16-story-changed-paragraph": _check_story_changed(ctx),
        "R17-superseded-site-name": _check_superseded(ctx),
        "R18-published-proof-fixed": _check_prove_fixed(ctx),
        "R20-tomb-count-full-documents": _check_tombs_full(ctx),
        "R21-tomb-count-short-units": _check_tombs_short(ctx),
        "R22-m9-depth": _check_depth(ctx),
        "R23-sent-items-kept": _check_sent_kept(ctx),
        "R24-correction-precision": _check_precision(ctx),
        "R25-correction-notice": _check_notice(ctx),
        "R27-m14-date-preliminary": _check_m14_preliminary(ctx),
        "R28-areas-in-hectares": _check_hectares(ctx),
        "R29-glossary-names": _check_names(ctx),
        "R30-notes-not-carried": _check_notes_dropped(ctx),
        "R32-open-point-as-filed": _check_open_point_as_filed(ctx),
        "R34-cross-file-figures": _check_cross_file(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    src = formats.docx_blocks(ctx.input(SRC_STORY))
    got, _ = _docx_output(ctx, STORY)
    if got is not None and [b["loc"] for b in got] == [b["loc"] for b in src]:
        units += [{"id": f"story-{s['loc'].replace(' ', '-')}", "source": s["text"], "target": t["text"]} for s, t in zip(src, got)]
    else:
        units.append({"id": STORY, "source": "\n".join(b["text"] for b in src), "target": "\n".join(b["text"] for b in got or [])})
    want = formats.md_blocks(_input_text(ctx, SRC_LIVE))
    text, _ = _text_output(ctx, LIVE)
    have = formats.md_blocks(text) if text is not None else []
    if len(want) == len(have):
        units += [{"id": f"live-b{n:03d}", "source": s["text"], "target": t["text"]} for n, (s, t) in enumerate(zip(want, have), 1)]
    else:
        units.append({"id": LIVE, "source": "\n".join(b["text"] for b in want), "target": "\n".join(b["text"] for b in have)})
    for name, source, fields in ((PUSH, SRC_PUSH, ("title", "body")), (CARDS, SRC_CARDS, ("kicker", "headline", "body"))):
        items, _ = _items(ctx, name)
        for item in _input_json(ctx, source)["items"]:
            for field in fields:
                units.append({"id": f"{name.split('.')[0]}-{item['id']}-{field}", "source": item[field], "target": _field(items, item["id"], field)})
    boxes, _, _ = _graphic(ctx)
    for bid, zh in _graphic_boxes(formats.xlsx_cells(ctx.input(SRC_GRAPHIC))).items():
        units.append({"id": f"graphic-{bid}", "source": zh, "target": (boxes or {}).get(bid, "")})
    rows, _, _ = _timeline(ctx)
    for rid, row in _timeline_rows(formats.xlsx_cells(ctx.input(SRC_TIMELINE))).items():
        for column in "BCE":
            if row.get(column):
                units.append({"id": f"timeline-{rid}-{column}", "source": row[column], "target": _row(rows, rid, column)})
    cues, _ = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for cue in formats.parse_srt(_input_text(ctx, SRC_CLIP)):
        units.append({"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": by_index.get(cue["index"], "")})
    for name in (NOTICE, QUERIES):
        text, _ = _text_output(ctx, name)
        units.append({"id": name, "source": "", "target": text or ""})
    return units
