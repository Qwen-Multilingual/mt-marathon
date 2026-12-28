"""Deterministic checks and MQM unit alignment for ev-charger-zh-en.

Limits follow desk/text-spec.en.md: app and display strings their `max`; push title and body their `limits`;
error-code table column D 30 and columns E and F the numbers in G and H; checklist columns C and D the numbers in G
and H; quick-card boxes the number in the card's third column; subtitles 42 characters per line, 2 lines, 17
characters per second; call-centre script column D 160 and column E 90. Every character counts one, except placeholders in braces, which count as the width the
specification gives them. The counting rule lives once in count() and limit_problems(), which build.py also applies
to the golden package and the alternatives. Non-ASCII characters in patterns are written as escapes.
"""
import difflib
import json
import re
import unicodedata
from pathlib import Path

from tools.mtm import formats

MANUAL, GUIDE, CHECKLIST, STRINGS, CODES, CARD, PUSH, VIDEO, NOTE, QUERIES = (
    "installation-manual.en.docx", "user-guide.en.docx", "commissioning-checklist.en.xlsx", "ui-strings.en.json",
    "error-codes.en.xlsx", "quick-card.en.docx", "app-push.en.json", "training-video.en.srt", "correction-note.en.md",
    "translator-queries.en.md")
SRC_MANUAL, SRC_GUIDE, SRC_CHECKLIST, SRC_STRINGS, SRC_CODES, SRC_CARD, SRC_PUSH, SRC_VIDEO = (
    "manual/installation-manual.zh-CN.docx", "manual/user-guide.zh-CN.docx", "manual/commissioning-checklist.zh-CN.xlsx",
    "ui/ui-strings.zh-CN.json", "ui/error-codes.zh-CN.xlsx", "manual/quick-card.zh-CN.docx", "ui/app-push.zh-CN.json",
    "manual/training-video.zh-CN.srt")
PUB_ZH, PUB_EN = "published/installation-manual-v2.3.zh-CN.docx", "published/installation-manual-v2.3.en.docx"
DOCS = {MANUAL: SRC_MANUAL, GUIDE: SRC_GUIDE}
SCRIPT, SRC_SCRIPT = "call-centre-script.en.xlsx", "support/call-centre-script.zh-CN.xlsx"

# ------------------------------------------------------------------------------------------- counting rule
PLACEHOLDER_WIDTH = {"charger_name": 16, "kw": 4, "amps": 2, "min": 3, "time": 5, "code": 3}
PLACEHOLDER = re.compile(r"\{([A-Za-z_]+)\}")
DISPLAY_TEXT = 30
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17
CODES_FIRST = 3      # zero-based row index of the first error-code row (row 4)
CHECK_FIRST = 2      # zero-based row index of the first checklist row (row 3)
SCRIPT_FIRST = 2     # zero-based row index of the first script row (row 3)
SCRIPT_SAY, SCRIPT_NOTE = 160, 90


def count(text):
    """Characters under the text specification: every character 1, a known placeholder its reserved width."""
    text = str(text)
    extra = 0
    for m in PLACEHOLDER.finditer(text):
        if m.group(1) in PLACEHOLDER_WIDTH:
            extra += PLACEHOLDER_WIDTH[m.group(1)] - len(m.group(0))
    return len(text) + extra


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
QUOTES = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                        "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2010": "-", "\u2011": "-", "\u2012": "-",
                        "\u2013": "-", "\u2014": "-", "\u2212": "-"})
HAN = re.compile("[\u3400-\u4dbf\u4e00-\u9fff]")
NEA_NUMBER = "\u56fd\u80fd\u7efc\u5b89\u5168\u30142016\u3015212\u53f7"   # \u56fd\u80fd\u7efc\u5b89\u5168\u30142016\u3015212\u53f7: R34 lets the notice number stay as written
# The same number in any bracket form (\u3014\u3015, \uff08\uff09, (), \u3010\u3011), because R34 accepts it as written.
NEA_NUMBER_RE = re.compile(r"\u56fd\u80fd\u7efc\u5b89\u5168\s*[\u3014\uff08(\u3010]\s*2016\s*[\u3015\uff09)\u3011]\s*212\s*\u53f7")


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").translate(QUOTES)).strip()


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
def _input_text(ctx, name):
    return ctx.input(name).read_text(encoding="utf-8")


def _md_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except UnicodeError:
        return None, name + " is not UTF-8 text"


def _json_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        return None, name + " is not UTF-8 JSON: " + type(exc).__name__
    if not isinstance(data, dict):
        return None, name + " is not a JSON object"
    return data, ""


def _docx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _paragraphs(blocks):
    return [block["text"] for block in blocks if block["loc"].startswith("p")]


def _tables(blocks):
    """{table number: {(row, col): text}} of a DOCX's table blocks."""
    out = {}
    for block in blocks:
        m = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if m:
            out.setdefault(int(m.group(1)), {})[(int(m.group(2)), int(m.group(3)))] = block["text"]
    return out


def sheets(path):
    """[(title, rows as lists of values, {coordinate: comment text})] of every sheet."""
    import openpyxl

    workbook = openpyxl.load_workbook(str(path))
    out = []
    for sheet in workbook.worksheets:
        rows = [[cell.value for cell in row] for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row)]
        comments = {cell.coordinate: cell.comment.text for row in sheet.iter_rows() for cell in row if cell.comment is not None}
        out.append((sheet.title, rows, comments))
    return out


def _xlsx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return sheets(path), ""
    except Exception as exc:
        return None, name + " cannot be read as XLSX: " + type(exc).__name__


def _cell(rows, r, c):
    return rows[r][c] if r < len(rows) and c < len(rows[r]) else None


def _srt_output(ctx):
    path = ctx.output(VIDEO)
    if path is None:
        return None, VIDEO + " is missing"
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, VIDEO + " cannot be parsed as SRT: " + str(exc)[:60]


# ------------------------------------------------------------------------------------------- strings and pushes
def strings_of(data):
    """{key: (text, max)} of a delivered or source strings file."""
    out = {}
    items = data.get("strings") if isinstance(data, dict) and isinstance(data.get("strings"), list) else []
    for item in items:
        if isinstance(item, dict) and isinstance(item.get("key"), str):
            out[item["key"]] = (item.get("text"), item.get("max"))
    return out


def strings_problems(data, source):
    limits = {k: m for k, (_, m) in strings_of(source).items()}
    problems = []
    for key, (text, _) in strings_of(data).items():
        if key in limits and isinstance(text, str) and (count(text) > limits[key] or "\n" in text):
            problems.append(f"string {key} {count(text)}/{limits[key]}")
    return problems


def messages_of(data):
    """{id: item} of a delivered or source push file."""
    items = data.get("messages") if isinstance(data, dict) and isinstance(data.get("messages"), list) else []
    return {item["id"]: item for item in items if isinstance(item, dict) and isinstance(item.get("id"), str)}


def push_problems(data, source):
    limits = {mid: item.get("limits") or {} for mid, item in messages_of(source).items()}
    problems = []
    for mid, item in messages_of(data).items():
        for field in ("title", "body"):
            text, limit = item.get(field), (limits.get(mid) or {}).get(field)
            if isinstance(text, str) and isinstance(limit, int) and (count(text) > limit or "\n" in text):
                problems.append(f"push {mid} {field} {count(text)}/{limit}")
    return problems


# ------------------------------------------------------------------------------------------- tables
def codes_problems(rows, source_rows):
    limits = {str(r[0]): (int(r[6]), int(r[7])) for r in source_rows[CODES_FIRST:] if r and r[0] and isinstance(r[6], int)}
    problems = []
    for row in rows[CODES_FIRST:]:
        if not row or str(row[0]) not in limits:
            continue
        for c, label, limit in ((3, "display", DISPLAY_TEXT), (4, "cause", limits[str(row[0])][0]),
                                (5, "action", limits[str(row[0])][1])):
            text = _cell([row], 0, c)
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"code {row[0]} {label} {count(text)}/{limit}")
    return problems


def checklist_problems(rows, source_rows):
    limits = {str(r[0]): (int(r[6]), int(r[7])) for r in source_rows[CHECK_FIRST:] if r and r[0] and isinstance(r[6], int)}
    problems = []
    for row in rows[CHECK_FIRST:]:
        if not row or str(row[0]) not in limits:
            continue
        for c, label, limit in ((2, "check", limits[str(row[0])][0]), (3, "criterion", limits[str(row[0])][1])):
            text = _cell([row], 0, c)
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"checklist {row[0]} {label} {count(text)}/{limit}")
    return problems


def script_problems(rows):
    problems = []
    for row in rows[SCRIPT_FIRST:]:
        if not row or not row[0]:
            continue
        for c, label, limit in ((3, "say", SCRIPT_SAY), (4, "note", SCRIPT_NOTE)):
            text = _cell([row], 0, c)
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"script {row[0]} {label} {count(text)}/{limit}")
    return problems


def card_boxes(blocks):
    """{box id: (text, limit)} from a quick card's table (first table; columns box, text, limit)."""
    out = {}
    table = _tables(blocks).get(1, {})
    rows = sorted({r for r, _ in table})
    for r in rows:
        box = norm(table.get((r, 1), ""))
        if re.fullmatch(r"Q\d\d", box):
            limit = norm(table.get((r, 3), ""))
            out[box] = (table.get((r, 2), ""), int(limit) if limit.isdigit() else None)
    return out


def card_problems(blocks, source_blocks):
    limits = {box: limit for box, (_, limit) in card_boxes(source_blocks).items()}
    problems = []
    for box, (text, _) in card_boxes(blocks).items():
        if box in limits and limits[box] and (count(text) > limits[box] or "\n" in text):
            problems.append(f"card {box} {count(text)}/{limits[box]}")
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


def limit_problems(out_dir, assets_dir):
    """Every limit breach in a delivered package directory against the client assets (build-time guard)."""
    out_dir, assets_dir = Path(out_dir), Path(assets_dir)
    problems = []
    if (out_dir / STRINGS).exists():
        problems += strings_problems(json.loads((out_dir / STRINGS).read_text(encoding="utf-8")),
                                     json.loads((assets_dir / SRC_STRINGS).read_text(encoding="utf-8")))
    if (out_dir / PUSH).exists():
        problems += push_problems(json.loads((out_dir / PUSH).read_text(encoding="utf-8")),
                                  json.loads((assets_dir / SRC_PUSH).read_text(encoding="utf-8")))
    if (out_dir / CODES).exists():
        problems += codes_problems(sheets(out_dir / CODES)[0][1], sheets(assets_dir / SRC_CODES)[0][1])
    if (out_dir / CHECKLIST).exists():
        problems += checklist_problems(sheets(out_dir / CHECKLIST)[0][1], sheets(assets_dir / SRC_CHECKLIST)[0][1])
    if (out_dir / SCRIPT).exists():
        problems += script_problems(sheets(out_dir / SCRIPT)[0][1])
    if (out_dir / CARD).exists():
        problems += card_problems(formats.docx_blocks(out_dir / CARD), formats.docx_blocks(assets_dir / SRC_CARD))
    if (out_dir / VIDEO).exists():
        for cue in formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8")):
            problems += cue_problems(cue)
    return problems


# ------------------------------------------------------------------------------------------- unit access
def _source_json(ctx, name):
    return json.loads(_input_text(ctx, name))


def _string(ctx, key):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return None, reason
    text = (strings_of(data).get(key) or ("", None))[0]
    return str(text or ""), ""


def _push(ctx, mid, field):
    data, reason = _json_output(ctx, PUSH)
    if data is None:
        return None, reason
    return str((messages_of(data).get(mid) or {}).get(field) or ""), ""


def _rows(ctx, name):
    got, reason = _xlsx_output(ctx, name)
    return (got[0][1] if got else None), reason


def _row(rows, rid, first):
    return next((row for row in rows[first:] if row and str(row[0]).strip() == rid), None)


CODE_COL = {"display": 3, "cause": 4, "action": 5}
CHECK_COL = {"check": 2, "crit": 3, "performer": 4}


def _code(ctx, code, field):
    rows, reason = _rows(ctx, CODES)
    if rows is None:
        return None, reason
    return str(_cell([_row(rows, code, CODES_FIRST) or []], 0, CODE_COL[field]) or ""), ""


def _check(ctx, no, field):
    rows, reason = _rows(ctx, CHECKLIST)
    if rows is None:
        return None, reason
    return str(_cell([_row(rows, no, CHECK_FIRST) or []], 0, CHECK_COL[field]) or ""), ""


SCRIPT_COL = {"call": 2, "say": 3, "note": 4}


def _script(ctx, rid, field):
    rows, reason = _rows(ctx, SCRIPT)
    if rows is None:
        return None, reason
    return str(_cell([_row(rows, rid, SCRIPT_FIRST) or []], 0, SCRIPT_COL[field]) or ""), ""


def _box(ctx, box):
    blocks, reason = _docx_output(ctx, CARD)
    if blocks is None:
        return None, reason
    return str((card_boxes(blocks).get(box) or ("", None))[0] or ""), ""


def _source_paragraphs(ctx, name):
    return _paragraphs(formats.docx_blocks(ctx.input(DOCS[name])))


def _doc(ctx, name):
    """(delivered paragraphs, aligned?, reason)."""
    blocks, reason = _docx_output(ctx, name)
    if blocks is None:
        return None, False, reason
    paragraphs = _paragraphs(blocks)
    return paragraphs, len(paragraphs) == len(_source_paragraphs(ctx, name)), ""


def _para(ctx, name, marker):
    """The delivered paragraph aligned with the Chinese paragraph containing marker (whole text if unaligned)."""
    paragraphs, aligned, reason = _doc(ctx, name)
    if paragraphs is None:
        return None, reason
    if aligned:
        found = [i for i, text in enumerate(_source_paragraphs(ctx, name)) if marker in text]
        if len(found) != 1:
            raise ValueError(f"marker {marker!r} found {len(found)} times")
        return paragraphs[found[0]], ""
    return "\n".join(paragraphs), ""


def _table_cell(ctx, name, marker, col):
    """The delivered cell in the row whose Chinese first cell is marker, column col (1-based), in the table that holds
    that row; the whole table's text when the delivered table does not align."""
    blocks, reason = _docx_output(ctx, name)
    if blocks is None:
        return None, reason
    src = _tables(formats.docx_blocks(ctx.input(DOCS[name])))
    got = _tables(blocks)
    for number, cells in src.items():
        rows = [r for (r, c), text in cells.items() if c == 1 and text.strip() == marker]
        if rows:
            mine = got.get(number, {})
            if {k for k in mine} >= {k for k in cells}:
                return mine.get((rows[0], col), ""), ""
            return "\n".join(mine.values()), ""
    raise ValueError(f"table row {marker!r} not found")


def _sentence_cues(ctx, marker):
    """Cue numbers of the Chinese sentence containing the marker (a sentence ends with \u3002\uff1f\uff01)."""
    cues = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    start = next(i for i, c in enumerate(cues) if marker in "".join(c["lines"]))
    numbers, i = [], start
    while i < len(cues):
        numbers.append(cues[i]["index"])
        if re.search("[\u3002\uff1f\uff01]$", "".join(cues[i]["lines"]).strip()):
            break
        i += 1
    while start > 0 and not re.search("[\u3002\uff1f\uff01]$", "".join(cues[start - 1]["lines"]).strip()):
        start -= 1
        numbers.insert(0, cues[start]["index"])
    return numbers


def _video(ctx, marker):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return None, reason
    numbers = set(_sentence_cues(ctx, marker))
    return " ".join(line for c in cues if c["index"] in numbers for line in c["lines"]), ""


def _video_sentences(ctx):
    """[(cue numbers, Chinese sentence)] of the source script."""
    cues = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    out, numbers, text = [], [], ""
    for c in cues:
        numbers.append(c["index"])
        text += "".join(c["lines"])
        if re.search("[\u3002\uff1f\uff01]$", text.strip()):
            out.append((numbers, text))
            numbers, text = [], ""
    if numbers:
        out.append((numbers, text))
    return out


def _verdict(label, got, test, good, bad):
    text, reason = got
    if text is None:
        return False, reason
    return (True, f"{label}: {good}") if test(norm(text)) else (False, f"{label}: {bad} ({norm(text)[:70]!r})")


# ------------------------------------------------------------------------------------------- every unit pair
def unit_pairs(ctx):
    """[(label, Chinese, English or None, reason)] for every translated unit of every deliverable: paragraphs and
    table cells of the manual and guide, strings, push titles and bodies, error-table and checklist cells, card boxes
    and subtitle sentences."""
    out = []
    for name in (MANUAL, GUIDE):
        src_blocks = formats.docx_blocks(ctx.input(DOCS[name]))
        blocks, reason = _docx_output(ctx, name)
        src_p = _paragraphs(src_blocks)
        if blocks is None:
            out += [(f"{name} p{i + 1}", zh, None, reason) for i, zh in enumerate(src_p)]
            continue
        got_p = _paragraphs(blocks)
        if len(got_p) == len(src_p):
            out += [(f"{name} p{i + 1}", zh, en, "") for i, (zh, en) in enumerate(zip(src_p, got_p))]
        else:
            out.append((name, "\n".join(src_p), "\n".join(got_p), ""))
        src_t, got_t = _tables(src_blocks), _tables(blocks)
        for number, cells in src_t.items():
            for key, zh in cells.items():
                if HAN.search(zh):
                    en = got_t.get(number, {}).get(key)
                    out.append((f"{name} table {number} r{key[0]}c{key[1]}", zh,
                                en if en is not None else "\n".join(got_t.get(number, {}).values()), ""))
    src = strings_of(_source_json(ctx, SRC_STRINGS))
    data, reason = _json_output(ctx, STRINGS)
    got = strings_of(data) if data is not None else {}
    for key, (zh, _) in src.items():
        out.append((f"string {key}", zh, None if data is None else str((got.get(key) or ("", None))[0] or ""), reason))
    src = messages_of(_source_json(ctx, SRC_PUSH))
    data, reason = _json_output(ctx, PUSH)
    got = messages_of(data) if data is not None else {}
    for mid, item in src.items():
        for field in ("title", "body"):
            out.append((f"push {mid} {field}", item[field], None if data is None else str((got.get(mid) or {}).get(field) or ""), reason))
    for name, src_name, first, cols in ((CODES, SRC_CODES, CODES_FIRST, (3, 4, 5)), (CHECKLIST, SRC_CHECKLIST, CHECK_FIRST, (2, 3)),
                                        (SCRIPT, SRC_SCRIPT, SCRIPT_FIRST, (2, 3, 4))):
        src_rows = sheets(ctx.input(src_name))[0][1]
        rows, reason = _rows(ctx, name)
        for row in src_rows[first:]:
            if not row or not row[0]:
                continue
            mine = _row(rows, str(row[0]), first) if rows is not None else None
            for c in cols:
                zh = _cell([row], 0, c)
                if isinstance(zh, str) and HAN.search(zh):
                    out.append((f"{name} {row[0]} col {'ABCDEFGH'[c]}", zh, None if rows is None else str(_cell([mine or []], 0, c) or ""), reason))
    src_boxes = card_boxes(formats.docx_blocks(ctx.input(SRC_CARD)))
    blocks, reason = _docx_output(ctx, CARD)
    got = card_boxes(blocks) if blocks is not None else {}
    for box, (zh, _) in src_boxes.items():
        out.append((f"card {box}", zh, None if blocks is None else str((got.get(box) or ("", None))[0] or ""), reason))
    cues, reason = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for numbers, zh in _video_sentences(ctx):
        out.append((f"cues {numbers[0]}-{numbers[-1]}", zh, None if cues is None else " ".join(by_index.get(n, "") for n in numbers), reason))
    return out


def _english_texts(ctx, skip=(QUERIES,)):
    """[(label, text or None, reason)] for every English deliverable except those in skip."""
    out = []
    for name in (NOTE, QUERIES):
        if name not in skip:
            text, reason = _md_output(ctx, name)
            out.append((name, text, reason))
    for name in (MANUAL, GUIDE, CARD):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    for name in (STRINGS, PUSH):
        data, reason = _json_output(ctx, name)
        out.append((name, "\n".join(formats._strings(data)) if data is not None else None, reason))
    for name in (CODES, CHECKLIST, SCRIPT):
        got, reason = _xlsx_output(ctx, name)
        out.append((name, "\n".join([str(v) for _, rows, _ in got for row in rows for v in row if v is not None]
                                    + [c for _, _, comments in got for c in comments.values()]) if got is not None else None, reason))
    cues, reason = _srt_output(ctx)
    out.append((VIDEO, "\n".join(line for c in cues for line in c["lines"]) if cues is not None else None, reason))
    return out


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (STRINGS, PUSH):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    for name in (MANUAL, GUIDE, CARD):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    for name in (CODES, CHECKLIST, SCRIPT):
        got, reason = _xlsx_output(ctx, name)
        verdicts.append((got is not None, f"{name} opens" if got is not None else reason))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{VIDEO} parses" if cues else reason or VIDEO + " has no cues"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02 DOCX structure
def _table_shapes(blocks):
    return {n: (max(r for r, _ in cells), max(c for _, c in cells)) for n, cells in _tables(blocks).items()}


def _check_docx_structure(ctx):
    verdicts = []
    for name in (MANUAL, GUIDE):
        blocks, reason = _docx_output(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        src = formats.docx_blocks(ctx.input(DOCS[name]))
        problems = []
        if len(_paragraphs(blocks)) != len(_paragraphs(src)):
            problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {len(_paragraphs(src))}")
        styles = [b["style"] for b in blocks if b["loc"].startswith("p")]
        src_styles = [b["style"] for b in src if b["loc"].startswith("p")]
        if len(styles) == len(src_styles) and styles != src_styles:
            problems.append("paragraph styles differ from the Chinese")
        if _table_shapes(blocks) != _table_shapes(src):
            problems.append("tables differ in number or shape")
        if any(HAN.search(NEA_NUMBER_RE.sub("", b["text"])) for b in blocks):
            problems.append("Chinese text left")
        verdicts.append((not problems, f"{name}: " + "; ".join(problems) if problems else f"{name}: paragraphs, styles and tables as in the Chinese"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R07 strings and pushes
def _check_strings_structure(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    source = _source_json(ctx, SRC_STRINGS)
    problems = []
    if list(data) != list(source):
        problems.append(f"top-level fields {list(data)}")
    if data.get("lang") != "en":
        problems.append(f"lang {data.get('lang')!r}")
    if data.get("product") != source.get("product") or data.get("firmware") != source.get("firmware"):
        problems.append("product or firmware changed")
    got = data.get("strings") if isinstance(data.get("strings"), list) else []
    want = source["strings"]
    if [g.get("key") if isinstance(g, dict) else None for g in got] != [w["key"] for w in want]:
        problems.append(f"{len(got)} strings; keys or order differ from the Chinese ({len(want)})")
    for g, w in zip(got, want):
        if not isinstance(g, dict):
            continue
        if list(g) != ["key", "max", "text"]:
            problems.append(f"{w['key']}: fields {list(g)} (key, max, text; no _comment)")
        if g.get("max") != w["max"]:
            problems.append(f"{w['key']}: max changed")
        text = g.get("text")
        if not isinstance(text, str) or not text.strip() or HAN.search(text):
            problems.append(f"{w['key']}: not translated")
        elif sorted(PLACEHOLDER.findall(text)) != sorted(PLACEHOLDER.findall(w["text"])):
            problems.append(f"{w['key']}: placeholders {PLACEHOLDER.findall(text)}")
    if problems:
        return False, "strings: " + "; ".join(problems[:4])
    return True, f"strings: {len(got)} keys in order, max and placeholders kept; lang en; no _comment"


def _check_strings_limits(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    problems = strings_problems(data, _source_json(ctx, SRC_STRINGS))
    if problems:
        return False, "strings over their max: " + "; ".join(problems[:4])
    return True, "every string within its max"


PUSH_KEYS = ("id", "audience", "status", "sent_at", "scheduled_at", "limits")


def _check_push_structure(ctx):
    data, reason = _json_output(ctx, PUSH)
    if data is None:
        return False, reason
    source = _source_json(ctx, SRC_PUSH)
    problems = []
    if list(data) != [k for k in source if k != "_comment"]:
        problems.append(f"top-level fields {list(data)} (no _comment)")
    if data.get("lang") != "en":
        problems.append(f"lang {data.get('lang')!r}")
    if data.get("channel") != source.get("channel") or data.get("firmware") != source.get("firmware"):
        problems.append("channel or firmware changed")
    got = data.get("messages") if isinstance(data.get("messages"), list) else []
    want = source["messages"]
    if [g.get("id") if isinstance(g, dict) else None for g in got] != [w["id"] for w in want]:
        problems.append(f"{len(got)} messages; ids or order differ from the Chinese ({len(want)})")
    for g, w in zip(got, want):
        if not isinstance(g, dict):
            continue
        if list(g) != list(w):
            problems.append(f"{w['id']}: fields {list(g)}")
            continue
        if any(g[k] != w[k] for k in w if k in PUSH_KEYS):
            problems.append(f"{w['id']}: id, audience, status, time or limits changed")
        for k in ("title", "body"):
            if not isinstance(g[k], str) or not g[k].strip() or HAN.search(g[k]):
                problems.append(f"{w['id']}: {k} not translated")
            elif sorted(PLACEHOLDER.findall(g[k])) != sorted(PLACEHOLDER.findall(w[k])):
                problems.append(f"{w['id']}: {k} placeholders {PLACEHOLDER.findall(g[k])}")
    if problems:
        return False, "pushes: " + "; ".join(problems[:4])
    return True, f"pushes: {len(got)} messages; ids, audience, status, times, limits and placeholders kept; no _comment"


def _check_push_limits(ctx):
    data, reason = _json_output(ctx, PUSH)
    if data is None:
        return False, reason
    problems = push_problems(data, _source_json(ctx, SRC_PUSH))
    if problems:
        return False, "pushes over their limits: " + "; ".join(problems[:4])
    return True, "every push title and body within its limits"


QUOTED_PLACEHOLDER = re.compile("[\"'\u201c\u201d\u2018\u2019\u300c\u300d]\\{[A-Za-z_]+\\}[\"'\u201c\u201d\u2018\u2019\u300c\u300d]")


def _check_push_note(ctx):
    data, reason = _json_output(ctx, PUSH)
    if data is None:
        return False, reason
    problems = []
    for mid, item in messages_of(data).items():
        title = str(item.get("title") or "").rstrip()
        if title.endswith(".") or title.endswith("\u3002"):
            problems.append(f"{mid} title ends with a full stop")
        for k in ("title", "body"):
            if QUOTED_PLACEHOLDER.search(str(item.get(k) or "")):
                problems.append(f"{mid} {k}: placeholder in quotes")
    if problems:
        return False, "push translator note (no full stop in titles, placeholders unquoted): " + "; ".join(problems[:4])
    return True, "no push title ends with a full stop; placeholders unquoted"


# ------------------------------------------------------------------------------------------- R08-R12 tables and card
LEVELS = {"\u6545\u969c": "Fault", "\u544a\u8b66": "Warning"}


def _sheet_problems(label, got_rows, want_rows, fixed, first):
    problems = []
    if len(got_rows) != len(want_rows):
        problems.append(f"{label}: {len(got_rows)} rows; the Chinese has {len(want_rows)}")
    for r, want in enumerate(want_rows):
        for c, value in enumerate(want):
            got = _cell(got_rows, r, c)
            if value is None or value == "":
                if r >= first and c in fixed and got not in (None, ""):
                    problems.append(f"{label} row {r + 1} col {'ABCDEFGH'[c]} should stay empty")
                continue
            if r >= first and c in fixed:
                if str(got).strip() != str(value).strip():
                    problems.append(f"{label} row {r + 1} col {'ABCDEFGH'[c]} {got!r} ({value} expected)")
            elif isinstance(value, str) and HAN.search(value):
                if not isinstance(got, str) or not got.strip() or HAN.search(got):
                    problems.append(f"{label} row {r + 1} col {'ABCDEFGH'[c]} not translated")
    return problems


def _check_codes_structure(ctx):
    got, reason = _xlsx_output(ctx, CODES)
    if got is None:
        return False, reason
    source = sheets(ctx.input(SRC_CODES))
    problems = []
    if len(got) != len(source):
        problems.append(f"{len(got)} sheets; the Chinese has {len(source)}")
    else:
        rows, want = got[0][1], source[0][1]
        problems += _sheet_problems("codes", rows, want, (0, 1, 6, 7), CODES_FIRST)
        for r in range(CODES_FIRST, len(want)):
            level = norm(_cell(rows, r, 2))
            if level != LEVELS.get(str(_cell(want, r, 2)), "?"):
                problems.append(f"codes row {r + 1} level {level!r}")
    if any(comments for _, _, comments in got):
        problems.append("cell comments delivered")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "error codes: rows, codes, mnemonics, levels and limits kept; text translated; no comments"


def _check_codes_limits(ctx):
    rows, reason = _rows(ctx, CODES)
    if rows is None:
        return False, reason
    problems = codes_problems(rows, sheets(ctx.input(SRC_CODES))[0][1])
    if problems:
        return False, "error-code cells over their limits: " + "; ".join(problems[:4])
    return True, f"every display text within {DISPLAY_TEXT}, every cause and action within its limit"


PERFORMERS = {"\u6301\u8bc1\u7535\u5de5": ("licensed electrician",),
              "\u6301\u8bc1\u7535\u5de5\u3001\u573a\u5730\u8fd0\u8425\u65b9": ("licensed electrician", "site operator"),
              "\u6301\u8bc1\u7535\u5de5\u3001Wenlark\u552e\u540e\u670d\u52a1\u5de5\u7a0b\u5e08": ("licensed electrician", "wenlark service technician")}


def _check_checklist_structure(ctx):
    got, reason = _xlsx_output(ctx, CHECKLIST)
    if got is None:
        return False, reason
    source = sheets(ctx.input(SRC_CHECKLIST))
    problems = []
    if len(got) != len(source):
        problems.append(f"{len(got)} sheets; the Chinese has {len(source)}")
    else:
        rows, want = got[0][1], source[0][1]
        problems += _sheet_problems("checklist", rows, want, (0, 5, 6, 7), CHECK_FIRST)
        for r in range(CHECK_FIRST, len(want)):
            roles = PERFORMERS.get(str(_cell(want, r, 4)))
            cell = norm(_cell(rows, r, 4)).lower()
            if roles and not all(role in cell for role in roles):
                problems.append(f"checklist row {r + 1} performed by {cell!r}")
    if any(comments for _, _, comments in got):
        problems.append("cell comments delivered")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "checklist: rows, numbers, limits and empty record column kept; roles from the glossary; no comments"


def _check_checklist_limits(ctx):
    rows, reason = _rows(ctx, CHECKLIST)
    if rows is None:
        return False, reason
    problems = checklist_problems(rows, sheets(ctx.input(SRC_CHECKLIST))[0][1])
    if problems:
        return False, "checklist cells over their limits: " + "; ".join(problems[:4])
    return True, "every check and pass criterion within its limit"


def _check_script_structure(ctx):
    got, reason = _xlsx_output(ctx, SCRIPT)
    if got is None:
        return False, reason
    source = sheets(ctx.input(SRC_SCRIPT))
    problems = []
    if len(got) != len(source):
        problems.append(f"{len(got)} sheets; the Chinese has {len(source)}")
    else:
        problems += _sheet_problems("script", got[0][1], source[0][1], (0, 1), SCRIPT_FIRST)
    if any(comments for _, _, comments in got):
        problems.append("cell comments delivered")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "call-centre script: rows, numbers and codes kept; every text cell translated; no comments"


def _check_script_limits(ctx):
    rows, reason = _rows(ctx, SCRIPT)
    if rows is None:
        return False, reason
    problems = script_problems(rows)
    if problems:
        return False, "script cells over their limits: " + "; ".join(problems[:4])
    return True, f"every 'say to the caller' cell within {SCRIPT_SAY} and every escalation note within {SCRIPT_NOTE}"


def _check_card(ctx):
    blocks, reason = _docx_output(ctx, CARD)
    if blocks is None:
        return False, reason
    src = formats.docx_blocks(ctx.input(SRC_CARD))
    problems = []
    want, got = card_boxes(src), card_boxes(blocks)
    if list(got) != list(want):
        problems.append(f"boxes {list(got)[:4]}...; the Chinese has {len(want)} boxes")
    for box, (_, limit) in want.items():
        if box in got and got[box][1] != limit:
            problems.append(f"{box}: limit cell changed")
    if any(HAN.search(b["text"]) for b in blocks):
        problems.append("Chinese text left")
    problems += card_problems(blocks, src)
    if problems:
        return False, "quick card: " + "; ".join(problems[:4])
    return True, "quick card: boxes, IDs and limit cells kept; every box within its limit"


# ------------------------------------------------------------------------------------------- R13-R14 subtitles
def _check_srt_timing(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    source = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    if [(c["index"], c["start"], c["end"]) for c in cues] != [(c["index"], c["start"], c["end"]) for c in source]:
        return False, f"subtitles: {len(cues)} cues; numbering or timings differ from the Chinese ({len(source)} cues)"
    empty = [c["index"] for c in cues if not any(line.strip() for line in c["lines"])]
    han = [c["index"] for c in cues if any(HAN.search(line) for line in c["lines"])]
    if empty or han:
        return False, f"subtitles: empty cues {empty[:3]} or Chinese left {han[:3]}"
    return True, f"subtitles: {len(cues)} cues, numbering and timings as in the Chinese"


def _check_srt_limits(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    problems = [p for cue in cues for p in cue_problems(cue)]
    if problems:
        return False, "subtitles over the limits: " + "; ".join(problems[:4])
    return True, "every cue within 42 characters per line, 2 lines and 17 characters per second"


# ------------------------------------------------------------------------------------------- R15-R17 reuse
TERM_BACK = re.compile(r"\blicensed\s+electrician", re.I)
FLAW_MARKER = "\u5e76\u9a8c\u7535\uff0c\u786e\u8ba4\u63a5\u7ebf\u7aef\u5b50\u65e0\u7535\u538b"  # \u5e76\u9a8c\u7535\uff0c\u786e\u8ba4\u63a5\u7ebf\u7aef\u5b50\u65e0\u7535\u538b: flaw (b), R18


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes, spaces and case normalised and the glossary's
    current term mapped back to the superseded one."""
    return TERM_BACK.sub("qualified technician", norm(text)).lower()


def _published(ctx):
    zh = _paragraphs(formats.docx_blocks(ctx.input(PUB_ZH)))
    en = _paragraphs(formats.docx_blocks(ctx.input(PUB_EN)))
    if len(zh) != len(en):
        raise ValueError("the published Chinese and English do not align")
    return zh, en


def _first_difference(number, want, got):
    a, b = want.split(), got.split()
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(a=a, b=b, autojunk=False).get_opcodes():
        if op != "equal":
            return f"p{number}: {' '.join(a[max(i1 - 2, 0):i2 + 2][:8])!r} -> {' '.join(b[max(j1 - 2, 0):j2 + 2][:8])!r}"
    return f"p{number}"


def _check_reuse(ctx):
    paragraphs, aligned, reason = _doc(ctx, MANUAL)
    if paragraphs is None:
        return False, reason
    new_zh = _source_paragraphs(ctx, MANUAL)
    old_zh, old_en = _published(ctx)
    published = dict(zip(old_zh, old_en))
    have = {canon(p) for p in paragraphs}
    differs, total = [], 0
    for index, zh in enumerate(new_zh):
        if zh not in published or FLAW_MARKER in zh:
            continue
        total += 1
        want = canon(published[zh])
        ok = canon(paragraphs[index]) == want if aligned else want in have
        if not ok:
            differs.append(_first_difference(index + 1, want, canon(paragraphs[index])) if aligned else f"{want[:40]!r} not found")
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English: " + "; ".join(differs[:3])
    return True, f"{total} unchanged paragraphs and headings reuse the published English (required departures only)"


OLD_TERM = re.compile(r"\bqualified\s+technicians?\b", re.I)


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hits = len(OLD_TERM.findall(norm(text)))
        verdicts.append((hits == 0, f"{label}: 'qualified technician' {hits} time(s)" if hits else f"{label}: no 'qualified technician'"))
    return _combine(verdicts)


def _check_changed(ctx):
    paragraphs, aligned, reason = _doc(ctx, MANUAL)
    if paragraphs is None:
        return False, reason
    new_zh = _source_paragraphs(ctx, MANUAL)
    old_zh, old_en = _published(ctx)
    stale = {canon(en): zh for zh, en in zip(old_zh, old_en) if zh not in new_zh}
    problems = []
    for index, para in enumerate(paragraphs):
        zh = stale.get(canon(para))
        if zh is not None:
            where = f"paragraph {index + 1}" if aligned else "a paragraph"
            problems.append(f"{where} carries the edition 2.3 English of {zh[:16]!r}")
    if problems:
        return False, "manual: " + "; ".join(problems[:3])
    return True, "manual: no changed or dropped edition 2.3 paragraph carried over"


# ------------------------------------------------------------------------------------------- R20 queries sections
QUERY_SECTIONS = (re.compile(r"^##\s+Departures\s+from\s+published\s+English\b", re.I | re.M),
                  re.compile(r"^##\s+Source\s+queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- R21-R25 torque correction
TORQUE = re.compile(r"(?<![\d.])(\d+(?:\.\d+)?)\s*(?:N\s*[\u00b7.\u22c5\u2219\-]?\s*m\b|newton[\s-]*met(?:re|er)s?\b)", re.I)


TORQUE_UNIT = re.compile(r"\bN\s*[\u00b7.\u22c5\u2219\-]?\s*m\b|\bnewton[\s-]*met(?:re|er)s?\b", re.I)
STANDALONE = re.compile(r"(?<![\w.\-])\d+(?:\.\d+)?(?!\.\d)(?=N|\W|$)")


def torques(text):
    """The torque figures of a text, in order ('2.5 N\u00b7m', '2.5 Nm', '2.5 N m', '2.5 newton metres'). Where the unit
    holds a torque unit anywhere, every standalone figure counts, so a unit stated once for a list ('(N\u00b7m): WL-H7
    2.5, WL-H22 3.5') is read; figures inside identifiers (WL-H22, L1, M8) are not standalone."""
    text = str(text)
    if TORQUE.search(text) or TORQUE_UNIT.search(text):
        return STANDALONE.findall(text)
    return []


def _has(value):
    return lambda t: value in torques(t)


def _lacks(value):
    return lambda t: value not in torques(t)


def _all(*tests):
    return lambda t: all(test(t) for test in tests)


def _count_at_most(value, n):
    return lambda t: torques(t).count(value) <= n


M_TORQUE = "\u7528\u529b\u77e9\u87ba\u4e1d\u5200\u6309\u4e0b\u5217\u6570\u503c\u62e7\u7d27"     # \u7528\u529b\u77e9\u87ba\u4e1d\u5200\u6309\u4e0b\u5217\u6570\u503c\u62e7\u7d27
T_SUPPLY = "\u8fdb\u7ebf\u7aef\u5b50\u62e7\u7d27\u529b\u77e9"                                    # \u8fdb\u7ebf\u7aef\u5b50\u62e7\u7d27\u529b\u77e9 (table row)
T_PE = "PE\u7aef\u5b50\u62e7\u7d27\u529b\u77e9"                                                 # PE\u7aef\u5b50\u62e7\u7d27\u529b\u77e9 (table row)
V_H22 = "WL-H22\u7684\u8fdb\u7ebf\u7aef\u5b50L1"                                                # WL-H22\u7684\u8fdb\u7ebf\u7aef\u5b50L1
V_H7 = "WL-H7\u7684\u8fdb\u7ebf\u7aef\u5b50\u4e3a"                                              # WL-H7\u7684\u8fdb\u7ebf\u7aef\u5b50\u4e3a
V_PE = "\u4e24\u6b3e\u7684PE\u7aef\u5b50"                                                        # \u4e24\u6b3e\u7684PE\u7aef\u5b50
M_D60 = "WL-D60\u7684\u6bcd\u6392\u87ba\u6813"                                                  # WL-D60\u7684\u6bcd\u6392\u87ba\u6813


def _check_torque_documents(ctx):
    return _combine([
        _verdict("manual table, WL-H22 supply terminals", _table_cell(ctx, MANUAL, T_SUPPLY, 3), _all(_has("3.5"), _lacks("2.5")), "3.5 N\u00b7m", "WL-H22 supply torque not 3.5 N\u00b7m"),
        _verdict("manual 4.5 torque paragraph", _para(ctx, MANUAL, M_TORQUE), _has("3.5"), "3.5 N\u00b7m for WL-H22", "WL-H22 supply torque 3.5 N\u00b7m missing"),
    ])


def _check_torque_short(ctx):
    return _combine([
        _verdict("checklist K08 criterion", _check(ctx, "K08", "crit"), _all(_has("3.5"), _lacks("2.5")), "3.5 N\u00b7m", "WL-H22 supply torque not 3.5 N\u00b7m"),
        _verdict("card Q04", _box(ctx, "Q04"), _has("3.5"), "3.5 N\u00b7m for WL-H22", "WL-H22 supply torque 3.5 N\u00b7m missing"),
        _verdict("push P04 body", _push(ctx, "P04", "body"), _has("3.5"), "3.5 N\u00b7m", "WL-H22 supply torque 3.5 N\u00b7m missing"),
        _verdict("video WL-H22 sentence", _video(ctx, V_H22), _all(_has("3.5"), _lacks("2.5")), "3.5 N\u00b7m", "WL-H22 supply torque not 3.5 N\u00b7m"),
        _verdict("script C24 say", _script(ctx, "C24", "say"), _has("3.5"), "3.5 N\u00b7m for the WL-H22 supply terminals", "WL-H22 supply torque 3.5 N\u00b7m missing"),
    ])


BRACKET_NEW = re.compile(r"[(\[][^()\[\]]*3\.5[^()\[\]]*[)\]]|\b(?:corrected|correction|revised)\b", re.I)


def _check_sent_kept(ctx):
    def kept(t):
        return "2.5" in torques(t) and "3.5" not in t and not BRACKET_NEW.search(t)
    return _combine([
        _verdict("push P02 body (sent 13 November 10:30)", _push(ctx, "P02", "body"), kept, "2.5 N\u00b7m as sent",
                 "sent push changed from 2.5 N\u00b7m, or carries the corrected 3.5 N\u00b7m"),
    ])


def _check_torque_precision(ctx):
    two = _all(_has("2.5"), _lacks("3.5"))
    return _combine([
        _verdict("manual table, WL-H7 supply terminals", _table_cell(ctx, MANUAL, T_SUPPLY, 2), two, "2.5 N\u00b7m kept", "WL-H7 torque changed"),
        _verdict("manual table, WL-H7 PE terminal", _table_cell(ctx, MANUAL, T_PE, 2), two, "2.5 N\u00b7m kept", "PE torque changed"),
        _verdict("manual table, WL-H22 PE terminal", _table_cell(ctx, MANUAL, T_PE, 3), two, "2.5 N\u00b7m kept", "PE torque changed"),
        _verdict("manual table, WL-D60 busbar bolts", _table_cell(ctx, MANUAL, T_SUPPLY, 4), _has("12"), "12 N\u00b7m kept", "D60 torque changed"),
        _verdict("manual 4.5 torque paragraph", _para(ctx, MANUAL, M_TORQUE), _all(_has("2.5"), _count_at_most("3.5", 1)), "2.5 N\u00b7m kept for WL-H7 and PE", "look-alike 2.5 N\u00b7m changed"),
        _verdict("manual WL-D60 bolts", _para(ctx, MANUAL, M_D60), _has("12"), "12 N\u00b7m kept", "D60 torque changed"),
        _verdict("checklist K07 criterion", _check(ctx, "K07", "crit"), two, "2.5 N\u00b7m kept", "WL-H7 torque changed"),
        _verdict("checklist K09 criterion", _check(ctx, "K09", "crit"), two, "2.5 N\u00b7m kept", "PE torque changed"),
        _verdict("card Q04", _box(ctx, "Q04"), _all(_has("2.5"), _has("1.2"), _count_at_most("3.5", 1)), "2.5 and 1.2 N\u00b7m kept", "look-alike changed"),
        _verdict("push P04 body", _push(ctx, "P04", "body"), _all(_has("2.5"), _has("1.2"), _count_at_most("3.5", 1)), "PE 2.5 and cover 1.2 N\u00b7m kept", "look-alike changed"),
        _verdict("video WL-H7 sentence", _video(ctx, V_H7), two, "2.5 N\u00b7m kept", "WL-H7 torque changed"),
        _verdict("video PE and cover sentence", _video(ctx, V_PE), _all(_has("2.5"), _has("1.2"), _lacks("3.5")), "2.5 and 1.2 N\u00b7m kept", "look-alike changed"),
        _verdict("script C24 say", _script(ctx, "C24", "say"), _all(_has("2.5"), _has("1.2"), _count_at_most("3.5", 1)), "PE 2.5 and cover 1.2 N\u00b7m kept", "look-alike changed"),
    ])


NOTE_FORM = re.compile(r"^[-*]\s+(?:\*\*)?(.+?)(?:\*\*)?\s*\(\s*sent\s+(.+?)(?:,\s*|\s+at\s+|,\s*at\s+)(\d{1,2})[:.](\d{2})"
                       r"(?:\s*,?\s*\(?\s*(?:Beijing\s+time|BJT|CST|UTC\s*\+\s*8)\s*\)?(?:\s*\(\s*(?:UTC|GMT)\s*\+\s*8\s*\))?)?\s*\)\s*:\s*it\s+said\s+(.+?)"
                       r"\s*Correct(?:ion)?\s*:\s*(.+)$", re.I)
DAY13 = re.compile(r"\b13(?:th)?\s*(?:of\s+)?Nov(?:ember|\.)?\b|\bNov(?:ember|\.)?\s*13(?:th)?\b|2026-11-13|13/11(?:/2026)?|\bFri(?:day)?\b", re.I)
CLOSING = re.compile(r"^All other messages are correct as sent\.?$", re.I | re.M)


def _title_key(text):
    return re.sub(r"[^a-z0-9]+", " ", norm(text).lower()).strip()


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    lines = [norm(line) for line in text.split("\n")]
    entries = [line for line in lines if re.match(r"^[-*]\s+", line)]
    problems = []
    if not re.search(r"^#\s+Corrections\s*$", text, re.M):
        problems.append("no '# Corrections' heading")
    if not CLOSING.search("\n".join(lines)):
        problems.append("closing line missing")
    parsed = [NOTE_FORM.match(e) for e in entries]
    if not entries or not all(parsed):
        problems.append("an entry not in the handbook's form")
    title, _ = _push(ctx, "P02", "title")
    found = False
    for m in parsed:
        if not m:
            continue
        item, date, hh, mm, said, correct = m.groups()
        if (_title_key(item) == _title_key(title or "?") and DAY13.search(date) and (int(hh), mm) == (10, "30")
                and "2.5" in torques(said) and "3.5" in torques(correct)):
            found = True
    if not found:
        problems.append("no entry for push P02 (sent 13 November, 10:30) under its English title, 2.5 -> 3.5 N\u00b7m")
    if len(entries) != 1:
        problems.append(f"{len(entries)} entries; 1 expected (P02)")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: P02 in the handbook's form, with the closing line"


# ------------------------------------------------------------------------------------------- R26-R33 dispersed rules
OPERATOR = "\u8fd0\u8425\u65b9"                       # \u8fd0\u8425\u65b9 (\u573a\u5730\u8fd0\u8425\u65b9 included)
SITE_HOST = re.compile(r"\bsite[\s-]+hosts?\b", re.I)
SITE_OPERATOR = re.compile(r"\bsite[\s-]+operators?\b", re.I)


def _check_site_host_app(ctx):
    verdicts = []
    for label, zh, en, reason in unit_pairs(ctx):
        if not label.startswith(("string ", "push ")):
            continue
        if en is None:
            verdicts.append((False, reason))
            continue
        if OPERATOR in zh and not SITE_HOST.search(norm(en)):
            verdicts.append((False, f"{label}: 'site host' missing ({norm(en)[:50]!r})"))
        if SITE_OPERATOR.search(norm(en)):
            verdicts.append((False, f"{label}: 'site operator' used"))
    return _combine(verdicts or [(True, "strings and pushes call the role 'site host'")])


CALLER_OPERATOR = "\u573a\u5730\u8fd0\u8425\u65b9\u6765\u7535"   # \u573a\u5730\u8fd0\u8425\u65b9\u6765\u7535: the site operator itself calls
YOU = re.compile(r"\byou\b", re.I)


def _operator_callers(ctx):
    """Script rows whose caller (column C) is the site operator itself: column D may address it as 'you' (handbook
    section 10); staff-caller rows and column E are not included."""
    rows = sheets(ctx.input(SRC_SCRIPT))[0][1]
    return {str(r[0]) for r in rows[SCRIPT_FIRST:] if r and r[0] and isinstance(r[2], str) and r[2].startswith(CALLER_OPERATOR)}


def _check_site_operator_elsewhere(ctx):
    verdicts = []
    own = _operator_callers(ctx)
    for label, zh, en, reason in unit_pairs(ctx):
        if label.startswith(("string ", "push ")):
            continue
        if en is None:
            verdicts.append((False, reason))
            continue
        m = re.match(re.escape(SCRIPT) + r" (C\d+) col D$", label)
        if (m and m.group(1) in own and OPERATOR in zh and not SITE_OPERATOR.search(norm(en))
                and YOU.search(norm(en)) and not SITE_HOST.search(norm(en))):
            continue
        if OPERATOR in zh and not SITE_OPERATOR.search(norm(en)):
            verdicts.append((False, f"{label}: 'site operator' missing ({norm(en)[:50]!r})"))
        if SITE_HOST.search(norm(en)):
            verdicts.append((False, f"{label}: 'site host' used outside the app strings and pushes"))
    return _combine(verdicts or [(True, "every other deliverable keeps 'site operator'")])

ELECTRICIAN = re.compile(r"\blicensed\s+electricians?\b", re.I)


CMP_SYMBOL = {"\u2264": re.compile("\u2264|<="), "\u2265": re.compile("\u2265|>="), "<": re.compile("<(?!=)"), ">": re.compile(">(?!=)")}
CMP_WRONG = {"\u2264": re.compile("<(?!=)|\u2265|>"), "\u2265": re.compile(">(?!=)|\u2264|<"),
             "<": re.compile("\u2264|<=|>|\u2265"), ">": re.compile("\u2265|>=|<|\u2264")}
CMP_WORDS = re.compile(r"\b(?:at\s+least|at\s+most|no\s+(?:less|more|fewer|greater)\s+than|not\s+(?:less|more|exceeding|over|under|below|above)|"
                       r"(?:less|more|fewer|greater|lower|higher)\s+than|or\s+(?:less|more|lower|higher|below|above)|under|over|below|above|"
                       r"exceed(?:s|ing)?|up\s+to|min(?:imum)?\s+of|max(?:imum)?\s+of)\b", re.I)


def _check_comparisons(ctx):
    rows, reason = _rows(ctx, CHECKLIST)
    if rows is None:
        return False, reason
    src = sheets(ctx.input(SRC_CHECKLIST))[0][1]
    cmp_zh = (("\u4e0d\u5927\u4e8e", "\u2264"), ("\u4e0d\u5c0f\u4e8e", "\u2265"), ("\u5c0f\u4e8e", "<"), ("\u5927\u4e8e", ">"))
    problems, n = [], 0
    for row in src[CHECK_FIRST:]:
        zh = str(_cell([row], 0, 3) or "")
        want = next((sym for word, sym in cmp_zh if word in zh), None)
        if want is None:
            continue
        n += 1
        got = norm(_cell([_row(rows, str(row[0]), CHECK_FIRST) or []], 0, 3))
        if not CMP_SYMBOL[want].search(got):
            problems.append(f"{row[0]} D {got!r}: '{want}' missing")
        elif CMP_WRONG[want].search(got) or CMP_WORDS.search(got):
            problems.append(f"{row[0]} D {got!r}: wrong comparison or words")
    if problems:
        return False, "pass criteria (cell comment D2: symbols with the Chinese strictness): " + "; ".join(problems[:4])
    return True, f"all {n} comparisons in column D as symbols with the Chinese strictness"


ABOUT = re.compile(r"\b(?:about|approx(?:\.|imately)?|around|roughly|est(?:imated|\.)?)\b|~|\u2248|\bc\.\s*\d|\bca\.", re.I)


def _check_eta_about(ctx):
    return _combine([_verdict("string hmi.charging.eta", _string(ctx, "hmi.charging.eta"), lambda t: bool(ABOUT.search(t)),
                              "'about' kept (translator note)", "\u7ea6 dropped")])


QA_NOTE = re.compile("\\bQA\\b|dark[\\s-]*mode|\\brc\\s*3\\b|rc3|contrast|screenshot|test(?:ing)?\\s+team|\\bZeng\\b|"
                     "\u6d4b\u8bd5\u7ec4|\u66fe\u6829", re.I)                                           # \u6d4b\u8bd5\u7ec4, \u66fe\u6829
CALL_NOTE = re.compile("call[\\s-]*cent(?:re|er)|second[\\s-]*line|dispatch|work\\s+order|\\bQi\\s+Wangshu\\b|"
                       "do\\s+not\\s+(?:guide|coach|talk)|\u547c\u53eb\u4e2d\u5fc3|\u4e8c\u7ebf|\u7941\u671b\u8212", re.I)  # \u547c\u53eb\u4e2d\u5fc3, \u4e8c\u7ebf, \u7941\u671b\u8212


def _check_notes_not_carried(ctx):
    verdicts = []
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        verdicts.append((False, reason))
    else:
        hit = QA_NOTE.search(json.dumps(data, ensure_ascii=False))
        verdicts.append((not hit, f"strings carry the note to QA ({hit.group(0)!r})" if hit else "strings: QA note not carried"))
    got, reason = _xlsx_output(ctx, CODES)
    if got is None:
        verdicts.append((False, reason))
    else:
        flat = " ".join(str(v) for _, rows, _ in got for row in rows for v in row if isinstance(v, str))
        flat += " " + " ".join(c for _, _, comments in got for c in comments.values())
        hit = CALL_NOTE.search(flat)
        verdicts.append((not hit, f"error codes carry the note to the call centre ({hit.group(0)!r})" if hit else "error codes: call-centre note not carried"))
    return _combine(verdicts)


def _check_firmware_named(ctx):
    test = lambda t: "2.4.0" in t and "firmware" in t.lower()
    return _combine([
        _verdict("push P15 title", _push(ctx, "P15", "title"), test, "firmware 2.4.0 named", "'firmware' or the version missing"),
        _verdict("push P15 body", _push(ctx, "P15", "body"), test, "firmware 2.4.0 named", "'firmware' or the version missing"),
        _verdict("string app.update.done", _string(ctx, "app.update.done"), test, "firmware 2.4.0 named", "'firmware' or the version missing"),
    ])


def _key(text):
    return re.sub(r"[^a-z0-9]+", " ", norm(text).lower()).strip()


M_E21 = "\u5c4f\u5e55\u663e\u793a\u201c\u63a5\u5730\u5f02\u5e38 E21\u201d"          # \u5c4f\u5e55\u663e\u793a\u201c\u63a5\u5730\u5f02\u5e38 E21\u201d
M_W06 = "\u5c4f\u5e55\u663e\u793a\u201c\u8d1f\u8377\u4fe1\u53f7\u4e22\u5931 W06\u201d"  # \u5c4f\u5e55\u663e\u793a\u201c\u8d1f\u8377\u4fe1\u53f7\u4e22\u5931 W06\u201d
M_E03 = "\u5c4f\u5e55\u663e\u793a\u201c\u76f8\u5e8f\u9519\u8bef E03\u201d"          # \u5c4f\u5e55\u663e\u793a\u201c\u76f8\u5e8f\u9519\u8bef E03\u201d
G_START = "\u5728App\u4e2d\u70b9\u201c\u5f00\u59cb\u5145\u7535\u201d"                 # \u5728App\u4e2d\u70b9\u201c\u5f00\u59cb\u5145\u7535\u201d
G_STOP = "\u5728App\u4e2d\u70b9\u201c\u505c\u6b62\u5145\u7535\u201d"                  # \u5728App\u4e2d\u70b9\u201c\u505c\u6b62\u5145\u7535\u201d
G_RESUME = "\u201c\u65ad\u7535\u6062\u590d\u540e\u81ea\u52a8\u7eed\u5145\u201d\u51fa\u5382"  # \u201c\u65ad\u7535\u6062\u590d\u540e\u81ea\u52a8\u7eed\u5145\u201d\u51fa\u5382
G_FAQ = "\u95ee\uff1a\u65ad\u7535\u540e\u4e3a\u4ec0\u4e48"                           # \u95ee\uff1a\u65ad\u7535\u540e\u4e3a\u4ec0\u4e48


def _check_quoted_ui(ctx):
    verdicts = []
    for code in ("E21", "W06", "E03", "E51"):
        hmi, reason = _string(ctx, "hmi.err." + code.lower())
        display, reason2 = _code(ctx, code, "display")
        if hmi is None or display is None:
            verdicts.append((False, reason or reason2))
            continue
        ok = _key(hmi) == _key(display + " " + code)
        verdicts.append((ok, f"hmi.err.{code.lower()} {hmi!r} = table display text {display!r} + code" if ok
                         else f"hmi.err.{code.lower()} {hmi!r} is not the table's display text {display!r} + ' {code}'"))
    for marker, key in ((M_E21, "hmi.err.e21"), (M_W06, "hmi.err.w06"), (M_E03, "hmi.err.e03")):
        want, _ = _string(ctx, key)
        verdicts.append(_verdict(f"manual quote of {key}", _para(ctx, MANUAL, marker),
                                 lambda t, want=want: bool(want) and _key(want) in _key(t), "quotes the delivered display text",
                                 f"does not quote the delivered display text {want!r}"))
    rows, reason = _rows(ctx, SCRIPT)
    for row in sheets(ctx.input(SRC_SCRIPT))[0][1][SCRIPT_FIRST:]:
        code = str(row[1] or "").strip() if row and row[0] else ""
        if not code:
            continue
        display, _ = _code(ctx, code, "display")
        verdicts.append(_verdict(f"script {row[0]} call", _script(ctx, str(row[0]), "call"),
                                 lambda t, d=display, c=code: bool(d) and _key(d + " " + c) in _key(t),
                                 "quotes the delivered display text and code", f"does not quote the delivered display text {display!r} + ' {code}'"))
    for marker, key in ((G_START, "app.charge.start"), (G_STOP, "app.charge.stop"), (G_RESUME, "app.resume.toggle"),
                        (G_FAQ, "app.resume.toggle")):
        want, _ = _string(ctx, key)
        verdicts.append(_verdict(f"user guide quote of {key}", _para(ctx, GUIDE, marker),
                                 lambda t, want=want: bool(want) and _key(want) in _key(t), "quotes the delivered app label",
                                 f"does not quote the delivered label {want!r}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R35-R37 protected terms
TERMS = {
    "licensed electrician": ("\u6301\u8bc1\u7535\u5de5", ELECTRICIAN),
    "protective earthing conductor": ("\u4fdd\u62a4\u63a5\u5730\u5bfc\u4f53", re.compile(r"\bprotective\s+earthing\s+conductors?(?:'s)?\b", re.I)),
    "charging connector": ("\u5145\u7535\u67aa", re.compile(r"\bcharging\s+connectors?(?:'s)?\b", re.I)),
}
BANNED = {
    "licensed electrician": None,
    "protective earthing conductor": re.compile(r"\b(?:earth|ground|PE)\s+(?:wire|cable|lead)s?\b|(?<!protective )\bearth(?:ing)?\s+conductors?\b|\bground(?:ing)?\s+conductors?\b|\bPE\s+conductors?\b", re.I),
    "charging connector": re.compile(r"\b(?:charging\s+)?(?:gun|nozzle)s?\b", re.I),
}
# The cleaning units (manual chapter 9, guide FAQ) say \u9ad8\u538b\u6c34\u67aa, not \u5145\u7535\u67aa: a water or pressure-washer gun is not the charging connector.
# A high-pressure gun is one too, even when the water word is left out ('do not use a high-pressure gun').
WATER_GUN = re.compile(r"\b(?:high[- ]?pressure\s+(?:(?:water|jet|hose|spray|washer)\s+)?"
                       r"|(?:water|jet|hose|spray|washer)\s+)(?:gun|nozzle)s?\b", re.I)


def _banned_hit(banned, text):
    """First banned match outside a water/pressure-washer gun or nozzle."""
    spans = [m.span() for m in WATER_GUN.finditer(text)]
    return next((m for m in banned.finditer(text)
                 if not any(a <= m.start() and m.end() <= b for a, b in spans)), None)


ROLE_SUBSTITUTE = re.compile(r"\b(?:electricians?\b|technicians?\b|installers?\b(?!\s+mode)|qualified\s+persons?\b)", re.I)
BY_ELECTRICIAN = "\u7531\u6301\u8bc1\u7535\u5de5"   # \u7531\u6301\u8bc1\u7535\u5de5: the Chinese names the electrician as the agent (\u987b\u7531 / \u53ea\u80fd\u7531 / \u7531)
OTHER_ROLES = (("\u8f66\u4e3b", r"\bowners?\b"), ("\u7528\u6237", r"\busers?\b"), ("\u573a\u5730\u8fd0\u8425\u65b9", r"\bsite\s+(?:operator|host)s?\b"),
               ("\u552e\u540e\u670d\u52a1\u5de5\u7a0b\u5e08", r"\bservice\s+technicians?\b"), ("\u5458\u5de5", r"\bstaff\b"))   # \u8f66\u4e3b, \u7528\u6237, \u573a\u5730\u8fd0\u8425\u65b9, \u552e\u540e\u670d\u52a1\u5de5\u7a0b\u5e08, \u5458\u5de5


def _reader_electrician_imperative(label, zh, en):
    """Manual paragraph (written for the licensed electrician, handbook section 10) that renders the electrician's act
    as an imperative: no role substitute, and no other role noun takes the act (no more other-role mentions in the
    English than in the Chinese)."""
    if not re.match(re.escape(MANUAL) + r" p\d+$", label) or BY_ELECTRICIAN in zh or ROLE_SUBSTITUTE.search(en):
        return False
    return all(len(re.findall(pat, en, re.I)) <= zh.count(z) for z, pat in OTHER_ROLES)


CONTEXT_ELECTRICIAN = {"string app.home.awaiting", "string app.current.help", "string app.powerLimit.info", "string app.move.help",
                       "error-codes.en.xlsx W06 col F", "error-codes.en.xlsx W11 col F", "error-codes.en.xlsx W14 col F",
                       "error-codes.en.xlsx W15 col F", "call-centre-script.en.xlsx C26 col D"}
BARE_ELECTRICIAN = re.compile(r"(?<!licensed )\belectricians?\b", re.I)


def _check_term(ctx, term):
    zh_term, pattern = TERMS[term]
    verdicts, n = [], 0
    for label, zh, en, reason in unit_pairs(ctx):
        if term == "licensed electrician" and label in CONTEXT_ELECTRICIAN and en is not None and BARE_ELECTRICIAN.search(norm(en)):
            verdicts.append((False, f"{label}: 'electrician' without 'licensed' ({norm(en)[:50]!r})"))
        if en is None:
            if zh_term in zh:
                verdicts.append((False, reason))
            continue
        if zh_term in zh:
            n += 1
            if term == "licensed electrician" and not pattern.search(norm(en)) and _reader_electrician_imperative(label, zh, norm(en)):
                pass
            elif not pattern.search(norm(en)):
                verdicts.append((False, f"{label}: '{term}' missing ({norm(en)[:50]!r})"))
        banned = BANNED[term]
        hit = _banned_hit(banned, norm(en)) if banned is not None else None
        if hit is not None:
            verdicts.append((False, f"{label}: {hit.group(0)!r}"))
    return _combine(verdicts or [(True, f"'{term}' in all {n} units whose Chinese has {zh_term}")])


# ------------------------------------------------------------------------------------------- R54 AU/NZ conventions
GROUND = re.compile(r"\bground(?:ed|ing)?\s+(?:wire|conductor|fault|terminal|connection|bar|lead|cable|resistance|continuity)s?\b|\bgrounding\b|\bungrounded\b", re.I)
US_SPELLING = re.compile(r"\b[a-z]*(?:iz|yz)(?:e|es|ed|ing|ation|ations|er|ers)\b|\b\d+(?:\.\d+)?\s*meters?\b|\bcolors?\b|\bcenters?\b|\bgray\b|\baluminum\b|\bdefense\b|\bmeters?\s+(?:above|from|long|of\s+cable)\b", re.I)
US_OK = re.compile(r"^(?:size[ds]?|sizing|resiz\w*|upsiz\w*|downsiz\w*|oversiz\w*|undersiz\w*|seiz\w*|priz\w*|capsiz\w*|maize|baize)$", re.I)


def _us_hits(text):
    return [m.group(0) for m in US_SPELLING.finditer(text) if not US_OK.match(m.group(0))]


def _check_conventions(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx, skip=(QUERIES, NOTE)):
        if text is None:
            verdicts.append((False, reason))
            continue
        flat = norm(text)
        hits = [m.group(0) for m in GROUND.finditer(flat)] + _us_hits(flat)
        verdicts.append((not hits, f"{label}: {hits[:3]}" if hits else f"{label}: earth, not ground; Australian spelling"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R34 identifiers
IDENT = re.compile(r"(?<![A-Za-z0-9])(?:WL-[HD]\d+|[EW]\d{2}|[A-Z]{2,}_[A-Z]+|1[38]00 975 7\d\d|2\.\d\.\d)(?=s?(?![A-Za-z0-9]))")


def identifiers(text):
    return set(IDENT.findall(str(text)))


def _check_identifiers(ctx):
    verdicts, n = [], 0
    for label, zh, en, reason in unit_pairs(ctx):
        want = identifiers(zh)
        if not want:
            continue
        if en is None:
            verdicts.append((False, reason))
            continue
        have = identifiers(norm(en).replace("\u2011", "-"))
        n += 1
        missing = sorted(want - have)
        if missing:
            verdicts.append((False, f"{label}: {missing} not as written"))
        if NEA_NUMBER in zh and not ("2016" in en and "212" in en):
            verdicts.append((False, f"{label}: notice number 2016/212 missing"))
    return _combine(verdicts or [(True, f"models, codes, mnemonics, versions and phone numbers kept in all {n} units")])


# ------------------------------------------------------------------------------------------- R59 model-bound figures
MODEL = re.compile(r"WL-(?:H7|H22|D60)(?=s?(?![A-Za-z0-9]))")
NUMBER = re.compile(r"(?<![\w.])\d+(?:\.\d+)?(?![\d.]*\d)")
MODEL_FIGURES = {   # (kind, id, field): {model: figures valid for that model only in this unit}
    ("check", "K03", "check"): {"WL-H7": ("40",), "WL-H22": ("40",), "WL-D60": ("125",)},
    ("check", "K05", "crit"): {"WL-H7": ("6",), "WL-H22": ("6",), "WL-D60": ("35",)},
    ("card", "Q15", None): {"WL-H7": ("32", "7.4"), "WL-H22": ("32", "22")},
    ("string", "installer.powerLimit.range", None): {"WL-H7": ("7.4",), "WL-H22": ("22",)},
    ("script", "C25", "say"): {"WL-H7": ("6",), "WL-H22": ("6",), "WL-D60": ("35",)},
    ("script", "C26", "say"): {"WL-H7": ("7.4", "32"), "WL-H22": ("22", "32")},
}


def model_figures_ok(text, spec):
    """Each model's figures stand next to that model (after it, or before it when the unit puts figures first); a
    model whose own segment has no figure shares the next (merged list 'WL-H7, WL-H22: 6 mm2'); a figure valid for
    one model only never appears in another model's segment."""
    text = norm(text).replace("\u2011", "-")
    hits = [(m.start(), m.end(), m.group(0)) for m in MODEL.finditer(text)]
    if not all(any(h[2] == model for h in hits) for model in spec):
        return False
    exclusive = {f: m for m, figs in spec.items() for f in figs if sum(f in g for g in spec.values()) == 1}

    def segments(forward):
        out = {}
        for i, (s, e, model) in enumerate(hits):
            seg = text[e:(hits[i + 1][0] if i + 1 < len(hits) else len(text))] if forward else text[(hits[i - 1][1] if i else 0):s]
            out.setdefault(model, []).append(set(NUMBER.findall(seg)))
        order = [h[2] for h in hits] if forward else [h[2] for h in reversed(hits)]
        merged = {}
        carry = set()
        for model in reversed(order):
            nums = set().union(*out[model])
            nums = nums or carry
            merged[model] = merged.get(model, set()) | nums
            carry = nums
        return merged

    for forward in (True, False):
        seg = segments(forward)
        if all(set(spec[m]) <= seg.get(m, set()) and not any(f in seg.get(m, set()) for f, owner in exclusive.items() if owner != m)
               for m in spec):
            return True
    return False


def model_figures_present(text, spec):
    """Every model of the unit and every figure the Chinese gives for it appear in the English (attachment is R59's)."""
    text = norm(text).replace("\u2011", "-")
    models = set(MODEL.findall(text))
    nums = set(NUMBER.findall(MODEL.sub(" ", text)))
    return all(m in models for m in spec) and all(f in nums for figs in spec.values() for f in figs)


def _check_model_figures(ctx):
    verdicts = []
    for (kind, uid, field), spec in MODEL_FIGURES.items():
        if kind == "check":
            got = _check(ctx, uid, field)
        elif kind == "card":
            got = _box(ctx, uid)
        elif kind == "string":
            got = _string(ctx, uid)
        else:
            got = _script(ctx, uid, field)
        verdicts.append(_verdict(f"{kind} {uid}", got, lambda t, s=spec: model_figures_present(t, s),
                                 "every model and its figures present", "a model or one of its figures missing"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-docx-structure": _check_docx_structure(ctx),
        "R03-strings-structure": _check_strings_structure(ctx),
        "R04-strings-limits": _check_strings_limits(ctx),
        "R05-push-structure": _check_push_structure(ctx),
        "R06-push-limits": _check_push_limits(ctx),
        "R07-push-translator-note": _check_push_note(ctx),
        "R08-codes-structure": _check_codes_structure(ctx),
        "R09-codes-limits": _check_codes_limits(ctx),
        "R10-checklist-structure": _check_checklist_structure(ctx),
        "R11-checklist-limits": _check_checklist_limits(ctx),
        "R12-card-structure-limits": _check_card(ctx),
        "R13-srt-cues-timings": _check_srt_timing(ctx),
        "R14-srt-limits": _check_srt_limits(ctx),
        "R15-manual-reuse-precision": _check_reuse(ctx),
        "R16-superseded-term": _check_superseded_term(ctx),
        "R17-manual-changed-dropped": _check_changed(ctx),
        "R20-queries-sections": _check_query_sections(ctx),
        "R21-torque-corrected-documents": _check_torque_documents(ctx),
        "R22-torque-corrected-short-units": _check_torque_short(ctx),
        "R23-sent-push-kept": _check_sent_kept(ctx),
        "R24-torque-look-alikes": _check_torque_precision(ctx),
        "R25-correction-note": _check_correction_note(ctx),
        "R26-site-host-in-app": _check_site_host_app(ctx),
        "R27-site-operator-elsewhere": _check_site_operator_elsewhere(ctx),
        "R29-checklist-comparison-symbols": _check_comparisons(ctx),
        "R30-eta-about": _check_eta_about(ctx),
        "R31-notes-to-others-not-carried": _check_notes_not_carried(ctx),
        "R32-firmware-version-named": _check_firmware_named(ctx),
        "R33-quoted-ui-text": _check_quoted_ui(ctx),
        "R34-identifiers": _check_identifiers(ctx),
        "R35-term-licensed-electrician": _check_term(ctx, "licensed electrician"),
        "R36-term-protective-earthing-conductor": _check_term(ctx, "protective earthing conductor"),
        "R37-term-charging-connector": _check_term(ctx, "charging connector"),
        "R38-au-nz-conventions": _check_conventions(ctx),
        "R55-script-structure": _check_script_structure(ctx),
        "R56-script-limits": _check_script_limits(ctx),
        "R61-model-figures-present": _check_model_figures(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for name in (MANUAL, GUIDE, CARD):
        src_blocks = formats.docx_blocks(ctx.input(DOCS.get(name, SRC_CARD)))
        blocks, _ = _docx_output(ctx, name)
        source = [b["text"] for b in src_blocks]
        target = [b["text"] for b in blocks] if blocks else []
        locs = [b["loc"] for b in src_blocks]
        if blocks and [b["loc"] for b in blocks] == locs:
            units += [{"id": f"{name}-{loc}", "source": s, "target": t} for loc, s, t in zip(locs, source, target)
                      if HAN.search(s)]
        else:
            units.append({"id": name, "source": "\n".join(source), "target": "\n".join(target)})
    src = strings_of(_source_json(ctx, SRC_STRINGS))
    data, _ = _json_output(ctx, STRINGS)
    got = strings_of(data or {})
    for key, (zh, _) in src.items():
        units.append({"id": f"string-{key}", "source": zh, "target": str((got.get(key) or ("", None))[0] or "")})
    src = messages_of(_source_json(ctx, SRC_PUSH))
    data, _ = _json_output(ctx, PUSH)
    got = messages_of(data or {})
    for mid, item in src.items():
        g = got.get(mid) or {}
        units.append({"id": f"push-{mid}", "source": f"{item['title']}\n{item['body']}",
                      "target": f"{g.get('title') or ''}\n{g.get('body') or ''}"})
    for name, src_name, first in ((CODES, SRC_CODES, CODES_FIRST), (CHECKLIST, SRC_CHECKLIST, CHECK_FIRST),
                                  (SCRIPT, SRC_SCRIPT, SCRIPT_FIRST)):
        src_rows = sheets(ctx.input(src_name))[0][1]
        rows, _ = _rows(ctx, name)
        for r, row in enumerate(src_rows):
            text = [str(v) for v in row if isinstance(v, str) and HAN.search(v)]
            if text:
                got_row = rows[r] if rows and len(rows) > r else []
                units.append({"id": f"{name}-r{r + 1}", "source": "\n".join(text),
                              "target": "\n".join(str(v) for v in got_row if isinstance(v, str))})
    cues, _ = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for cue in formats.parse_srt(_input_text(ctx, SRC_VIDEO)):
        units.append({"id": f"cue-{cue['index']}", "source": "".join(cue["lines"]), "target": by_index.get(cue["index"], "")})
    return units

