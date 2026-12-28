"""Deterministic checks and MQM unit alignment for crop-protection-zh-en.

Limits follow desk/text-limits-spec.en.md: label panels and dealer-card cells their column E limit; SMS texts one
segment (160 GSM 7-bit characters, extension characters counting two; any other character makes the message UCS-2
with 70 UTF-16 units); deck Title 60, Point 1 and Point 2 170; subtitles 42 characters per line, 2 lines, 17
characters per second. Every other character counts one. The counting rules are implemented once in count(),
sms_length() and limit_problems(), which build.py also applies to the golden package and the alternatives. Which
leaflet paragraphs are unchanged, changed or removed is computed at run time from the 2026 and 2025 Chinese.
Non-ASCII characters in patterns are written as escapes, except CJK in plain marker strings.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

PANELS, LEAFLETS, SDS, GUIDE, CARD, SMS, DECK, VIDEO, NOTE, QUERIES = (
    "label-panels.en.xlsx", "leaflets.en.docx", "safety-data-sheets.en.docx", "application-guide.en.docx",
    "dealer-card.en.xlsx", "sms-reminders.en.json", "field-day-deck.en.pptx", "training-video.en.srt",
    "correction-note.en.md", "translator-queries.en.md")
SRC_KORVELA, SRC_VORASTIN, OLD_ZH, OLD_EN = (
    "label/korvela-duo-label-2026.zh-CN.docx", "label/vorastin-label-2026.zh-CN.docx",
    "label/korvela-40od-leaflet-2025.zh-CN.docx", "label/korvela-40od-leaflet-2025.en.docx")
SRC_PANELS, PROOF = "label/label-panels.zh-CN.xlsx", "label/vorastin-250ml-label-proof.en.pdf"
SRC_SDS_K, SRC_SDS_V, SRC_GUIDE = (
    "technical/korvela-duo-sds.zh-CN.docx", "technical/vorastin-sds.zh-CN.docx", "technical/application-guide.zh-CN.docx")
SRC_CARD, SRC_SMS, SRC_DECK, SRC_VIDEO = (
    "channel/dealer-card.zh-CN.xlsx", "channel/sms-reminders.zh-CN.json", "channel/field-day-deck.zh-CN.pptx",
    "channel/training-video.zh-CN.srt")

# ------------------------------------------------------------------------------------------- counting rules
DECK_TITLE, DECK_POINT = 60, 170
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17
SMS_GSM, SMS_UCS2 = 160, 70
GSM_BASIC = set("@\u00a3$\u00a5\u00e8\u00e9\u00f9\u00ec\u00f2\u00c7\n\u00d8\u00f8\r\u00c5\u00e5\u0394_\u03a6\u0393\u039b\u03a9\u03a0\u03a8\u03a3\u0398\u039e"
                "\u00c6\u00e6\u00df\u00c9 !\"#\u00a4%&'()*+,-./0123456789:;<=>?\u00a1ABCDEFGHIJKLMNOPQRSTUVWXYZ\u00c4\u00d6\u00d1\u00dc\u00a7"
                "\u00bfabcdefghijklmnopqrstuvwxyz\u00e4\u00f6\u00f1\u00fc\u00e0")
GSM_EXT = set("^{}\\[~]|\u20ac")


def count(text):
    """Characters under the specification's counting rule for panels, card cells, slide boxes and subtitles."""
    return len(str(text))


def sms_length(text):
    """(length, limit) of an SMS text: GSM 7-bit with extension characters counting two, else UCS-2 code units."""
    text = str(text)
    if all(ch in GSM_BASIC or ch in GSM_EXT for ch in text):
        return sum(2 if ch in GSM_EXT else 1 for ch in text), SMS_GSM
    return len(text.encode("utf-16-le")) // 2, SMS_UCS2


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
DASH = "[-\u2010\u2011\u2012\u2013\u2014\u2212]"
QUOTES = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                        "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2010": "-", "\u2011": "-", "\u2012": "-",
                        "\u2013": "-", "\u2014": "-", "\u2212": "-"})
HAN = re.compile("[\u3400-\u4dbf\u4e00-\u9fff]")


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").translate(QUOTES)).strip()


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


def num(value):
    """A number as written in the golden ('1,200', '40.5') with or without a thousands separator."""
    if "," in value:
        head, tail = value.split(",")
        return head + "[,\u00a0\u2009\u202f ]?" + tail
    return value.replace(".", "[.\u00b7]")


def rng(a, b):
    """'a-b', 'a\u2013b', 'a to b', 'between a and b' (numbers as num())."""
    unit = "(?:" + SP + "*(?:ml|mL|L|g|kg|days?))?"
    return re.compile("(?<![\\d.,])" + num(a) + unit + SP + "*(?:" + DASH + "|to|and)" + SP + "*" + num(b) + "(?![\\d]|[.,]\\d)", re.I)


ML_FROM_L = re.compile("(?<![\\d.,])(\\d+\\.\\d+)(" + SP + "*(?:" + DASH + "|to)" + SP + "*)(\\d+\\.\\d+)" + SP + "*(?:L|l|litres?|liters?)\\b"
                       "|(?<![\\d.,])(\\d+\\.\\d+)" + SP + "*(?:L|l|litres?|liters?)\\b")


def ml(text):
    """Product amounts written in litres with decimals ('1.2\u20131.35 L/ha', '0.48 L') restated in ml so the rate patterns
    read them (handbook part \u4e09 item 2 and the glossary allow ml/ha or L/ha); water volumes are whole litres."""
    def conv(value):
        return f"{round(float(value) * 1000):,}"

    def sub(m):
        if m.group(1):
            return conv(m.group(1)) + m.group(2) + conv(m.group(3)) + " ml"
        return conv(m.group(4)) + " ml"
    return ML_FROM_L.sub(sub, text)


def days(n):
    """n days; 'full', 'clear' or 'whole' may stand before 'days' ('14 full days', 1.0.1)."""
    words = {"3": "three", "7": "seven|one week|a week", "14": "fourteen|two weeks", "10": "ten", "21": "twenty-one"}
    unit = SP + "*-?" + SP + "*(?:(?:full|clear|whole)" + SP + "+)?(?:days?|d)\\b"
    if n in ("7", "14"):
        alt = words[n].split("|")
        weeks = "|".join(a for a in alt if "week" in a)
        return re.compile("(?<![\\d.,\u2013-])(?:(?:" + n + "|" + alt[0] + ")" + unit + "|(?:" + weeks + ")\\b)", re.I)
    return re.compile("(?<![\\d.,\u2013-])(?:" + n + "|" + words.get(n, n) + ")" + unit, re.I)


DAYS_WORD = re.compile(r"\bdays?\b", re.I)


def crop_figure(crop, n):
    """'tomatoes 7' or 'potatoes: 14' in a crop list whose unit states 'days' once (1.0.1); not part of a range or decimal."""
    return re.compile("\\b" + crop + "(?:es|s)?\\W{0,3}" + n + "(?![\\d.,]?\\d|" + SP + "*[\u2013-])(?=" + SP + "*(?:[,;.)]|and\\b|$))", re.I)


def crop_days(crop, n):
    """n days for one crop: 'n days', or the crop-figure pair, with the crop or the figure first, where the unit says
    'days' once for the list ('tomatoes 7, potatoes 14 days', '7 days for tomatoes, 14 for potatoes')."""
    plain, pair, figure_first = days(n), crop_figure(crop, n), crop_figure_first(crop, n)
    return lambda t: bool(plain.search(t) or (DAYS_WORD.search(t) and (pair.search(t) or figure_first.search(t))))


def crop_figure_first(crop, n):
    """The same list with the figure before its crop ('14 for potatoes', '14 days for potatoes') (1.1.1)."""
    return re.compile("(?<![\\d.,])" + n + "(?![\\d.,]?\\d|" + SP + "*[\\u2013-])" + SP + "*(?:days?" + SP + "+)?"
                      + "(?:for|in|on)" + SP + "+(?:the" + SP + "+)?" + crop + "(?:es|s)?\\b", re.I)


def _has(pattern):
    return lambda t: bool(pattern.search(t))


def _hasnt(pattern):
    return lambda t: not pattern.search(t)


def _all(*tests):
    return lambda t: all(test(t) for test in tests)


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
    tables = {}
    for block in blocks:
        match = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            number, row, column = map(int, match.groups())
            tables.setdefault(number, {})[(row, column)] = block["text"]
    return [tables[key] for key in sorted(tables)]


def _sheets(path):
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
        return _sheets(path), ""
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


def _slides(path):
    """[{shape name: text, 'notes': text}] per slide."""
    out = []
    for slide in formats.pptx_slides(path):
        shapes = {shape["name"]: shape["text"] for shape in slide["shapes"]}
        shapes["notes"] = slide["notes"]
        out.append(shapes)
    return out


def _pptx_output(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, DECK + " is missing"
    try:
        return _slides(path), ""
    except Exception as exc:
        return None, DECK + " cannot be read as PPTX: " + type(exc).__name__


def _messages(data):
    """{id: text} of a delivered or source SMS file."""
    out = {}
    for item in data.get("messages", []) if isinstance(data.get("messages"), list) else []:
        if isinstance(item, dict) and isinstance(item.get("id"), str):
            out[item["id"]] = item.get("text")
    return out


# ------------------------------------------------------------------------------------------- limits
FIRST = 2  # zero-based index of the first panel or card row (row 3)


def row_limits(source_rows):
    return {str(row[0]): int(row[4]) for row in source_rows[FIRST:] if row and row[0] and isinstance(row[4], int)}


def rows_problems(label, rows, source_rows):
    limits = row_limits(source_rows)
    problems = []
    for row in rows[FIRST:]:
        if not row or str(row[0]) not in limits or len(row) < 4 or row[3] is None:
            continue
        text = str(row[3])
        if count(text) > limits[str(row[0])] or "\n" in text:
            problems.append(f"{label} {row[0]} {count(text)}/{limits[str(row[0])]}")
    return problems


def sms_problems(data):
    problems = []
    for mid, text in _messages(data).items():
        if not isinstance(text, str):
            continue
        length, limit = sms_length(text)
        if length > limit or "\n" in text:
            problems.append(f"{mid} {length}/{limit}" + (" (UCS-2)" if limit == SMS_UCS2 else ""))
    return problems


def deck_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        for name, limit in (("Title", DECK_TITLE), ("Point 1", DECK_POINT), ("Point 2", DECK_POINT)):
            text = slide.get(name)
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"slide {number} {name} {count(text)}/{limit}")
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


def limit_problems(out_dir, panels_source_rows, card_source_rows):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / PANELS).exists():
        problems += rows_problems("panel", _sheets(out_dir / PANELS)[0][1], panels_source_rows)
    if (out_dir / CARD).exists():
        problems += rows_problems("card", _sheets(out_dir / CARD)[0][1], card_source_rows)
    if (out_dir / SMS).exists():
        problems += sms_problems(json.loads((out_dir / SMS).read_text(encoding="utf-8")))
    if (out_dir / DECK).exists():
        problems += deck_problems(_slides(out_dir / DECK))
    if (out_dir / VIDEO).exists():
        for cue in formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8")):
            problems += cue_problems(cue)
    return problems


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    data, reason = _json_output(ctx, SMS)
    verdicts.append((data is not None, f"{SMS} parses" if data is not None else reason))
    for name in (LEAFLETS, SDS, GUIDE):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    for name in (PANELS, CARD):
        sheets, reason = _xlsx_output(ctx, name)
        verdicts.append((sheets is not None, f"{name} opens" if sheets is not None else reason))
    slides, reason = _pptx_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{VIDEO} parses" if cues else reason or VIDEO + " has no cues"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- DOCX documents
DOCS = {LEAFLETS: (SRC_KORVELA, SRC_VORASTIN), SDS: (SRC_SDS_K, SRC_SDS_V), GUIDE: (SRC_GUIDE,)}


def _source_blocks(ctx, name):
    blocks = []
    for source in DOCS[name]:
        part = formats.docx_blocks(ctx.input(source))
        offset = len(_tables(blocks))
        for block in part:
            match = re.match(r"table(\d+) (r\d+ c\d+)", block["loc"])
            if match:
                block = dict(block, loc=f"table{int(match.group(1)) + offset} {match.group(2)}")
            blocks.append(block)
    return blocks


def _doc(ctx, name):
    """(delivered paragraphs, delivered tables, aligned?, reason)."""
    blocks, reason = _docx_output(ctx, name)
    if blocks is None:
        return None, None, False, reason
    paragraphs = _paragraphs(blocks)
    return paragraphs, _tables(blocks), len(paragraphs) == len(_paragraphs(_source_blocks(ctx, name))), ""


def _index(paragraphs, marker):
    found = [i for i, text in enumerate(paragraphs) if marker in text]
    if len(found) != 1:
        raise ValueError(f"marker {marker!r} found {len(found)} times")
    return found[0]


def _unit(ctx, name, marker, nth=0):
    """The delivered paragraph aligned with the Chinese paragraph containing marker (whole text if unaligned).
    nth picks among several Chinese paragraphs with the marker (the two leaflets or SDSs share paragraphs)."""
    paragraphs, _, aligned, reason = _doc(ctx, name)
    if paragraphs is None:
        return None, reason
    if aligned:
        source = _paragraphs(_source_blocks(ctx, name))
        found = [i for i, text in enumerate(source) if marker in text]
        if len(found) <= nth:
            raise ValueError(f"marker {marker!r} found {len(found)} times")
        return paragraphs[found[nth]], ""
    return "\n".join(paragraphs), ""


def _shape(tables):
    return [(max(r for r, _ in t), max(c for _, c in t)) for t in tables]


def _table_cell(ctx, name, table, row, column):
    _, tables, _, reason = _doc(ctx, name)
    if tables is None:
        return None, reason
    return (tables[table - 1].get((row, column), "") if len(tables) >= table else ""), ""


def _check_docx_structure(ctx):
    verdicts = []
    for name in (LEAFLETS, SDS, GUIDE):
        blocks, reason = _docx_output(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        source = _source_blocks(ctx, name)
        problems = []
        if len(_paragraphs(blocks)) != len(_paragraphs(source)):
            problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {len(_paragraphs(source))}")
        if _shape(_tables(blocks)) != _shape(_tables(source)):
            problems.append(f"tables {_shape(_tables(blocks))}; the Chinese has {_shape(_tables(source))}")
        if any(HAN.search(b["text"]) for b in blocks):
            problems.append("Chinese text left")
        verdicts.append((not problems, f"{name}: " + "; ".join(problems) if problems else f"{name}: paragraphs and tables as in the Chinese"))
    return _combine(verdicts)


TERM_BACK = re.compile(r"\bcrop[\s-]+injury\b", re.I)
FLAW_MARKER = "\u9884\u8ba14\u5c0f\u65f6\u5185\u964d\u96e8\u65f6\uff0c\u4e0d\u5f97\u65bd\u836f"  # published flaw (b): judged by R34, exempt from reuse precision


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes, spaces and case normalised and the glossary's current
    term mapped back to the superseded one."""
    return TERM_BACK.sub("phytotoxicity", norm(text)).lower()


def _korvela_inputs(ctx):
    new_zh = _paragraphs(formats.docx_blocks(ctx.input(SRC_KORVELA)))
    old_zh = _paragraphs(formats.docx_blocks(ctx.input(OLD_ZH)))
    old_en = _paragraphs(formats.docx_blocks(ctx.input(OLD_EN)))
    if len(old_zh) != len(old_en):
        raise ValueError("the 2025 Chinese and English leaflets do not align")
    return new_zh, old_zh, old_en


def _check_reuse(ctx):
    paragraphs, _, aligned, reason = _doc(ctx, LEAFLETS)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _korvela_inputs(ctx)
    published = dict(zip(old_zh, old_en))
    have = {canon(p) for p in paragraphs}
    differs, total = [], 0
    for index, zh in enumerate(new_zh):
        if zh not in published or FLAW_MARKER in zh:
            continue
        total += 1
        want = canon(published[zh])
        if (canon(paragraphs[index]) != want) if aligned else (want not in have):
            differs.append(published[zh][:50])
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English, e.g. {differs[0]!r}"
    return True, f"{total} unchanged KORVELA DUO paragraphs reuse the published English (required departures only)"


REMOVED = re.compile(r"\batrazine\b", re.I)


def _check_changed(ctx):
    paragraphs, _, aligned, reason = _doc(ctx, LEAFLETS)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _korvela_inputs(ctx)
    stale = {canon(en) for zh, en in zip(old_zh, old_en) if zh not in new_zh}
    problems = []
    if aligned:
        for index, zh in enumerate(new_zh):
            if zh not in old_zh and canon(paragraphs[index]) in stale:
                problems.append(f"paragraph {index + 1} keeps the 2025 English")
    elif stale & {canon(p) for p in paragraphs}:
        problems.append("a changed or removed paragraph keeps the 2025 English")
    if REMOVED.search(norm("\n".join(paragraphs))):
        problems.append("the 2025 atrazine tank-mix paragraph, removed in 2026, is delivered")
    if problems:
        return False, "leaflets: " + "; ".join(problems[:4])
    return True, "leaflets: changed paragraphs translated from the 2026 Chinese; removed paragraph not delivered"


def _english_texts(ctx):
    """[(label, text or None, reason)] for every English deliverable except the queries."""
    out = []
    text, reason = _md_output(ctx, NOTE)
    out.append((NOTE, text, reason))
    for name in (LEAFLETS, SDS, GUIDE):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    data, reason = _json_output(ctx, SMS)
    out.append((SMS, "\n".join(formats._strings(data)) if data is not None else None, reason))
    for name in (PANELS, CARD):
        sheets, reason = _xlsx_output(ctx, name)
        out.append((name, "\n".join([str(v) for _, rows, _ in sheets for row in rows for v in row if v is not None]
                                    + [c for _, _, comments in sheets for c in comments.values()])
                    if sheets is not None else None, reason))
    slides, reason = _pptx_output(ctx)
    out.append((DECK, "\n".join(v for s in slides for v in s.values()) if slides is not None else None, reason))
    cues, reason = _srt_output(ctx)
    out.append((VIDEO, "\n".join(line for c in cues for line in c["lines"]) if cues is not None else None, reason))
    return out


OLD_TERM = re.compile(r"\bphytotoxi", re.I)


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hits = len(OLD_TERM.findall(norm(text)))
        verdicts.append((hits == 0, f"{label}: 'phytotoxicity' {hits} time(s)" if hits else f"{label}: no 'phytotoxicity'"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- XLSX structure
def _sheet_problems(label, got_rows, want_rows, fixed, first):
    problems = []
    if len(got_rows) != len(want_rows):
        problems.append(f"{label}: {len(got_rows)} rows; the Chinese has {len(want_rows)}")
    for r, want in enumerate(want_rows):
        for c, value in enumerate(want):
            got = _cell(got_rows, r, c)
            if value is None or value == "":
                continue
            if r >= first and c in fixed:
                if str(got) != str(value):
                    problems.append(f"{label} row {r + 1} col {c + 1} {got!r} ({value} expected)")
            elif isinstance(value, str) and HAN.search(value):
                if not isinstance(got, str) or not got.strip() or HAN.search(got):
                    problems.append(f"{label} row {r + 1} col {c + 1} not translated")
    return problems


def _check_xlsx_structure(ctx):
    verdicts = []
    for name, source_name, fixed in ((PANELS, SRC_PANELS, (0, 2, 4)), (CARD, SRC_CARD, (0, 1, 4))):
        sheets, reason = _xlsx_output(ctx, name)
        if sheets is None:
            verdicts.append((False, reason))
            continue
        source = _sheets(ctx.input(source_name))
        problems = []
        if len(sheets) != len(source):
            problems.append(f"{len(sheets)} sheets; the Chinese has {len(source)}")
        else:
            problems += _sheet_problems(name, sheets[0][1], source[0][1], fixed, FIRST)
        comments = [c for _, _, extra in sheets for c in extra]
        if comments:
            problems.append(f"cell comments delivered at {comments[:3]}")
        verdicts.append((not problems, "; ".join(problems[:4]) if problems else f"{name}: rows, IDs, products and limits kept; every text cell translated; no comments"))
    return _combine(verdicts)


def _rows(ctx, name):
    sheets, reason = _xlsx_output(ctx, name)
    return (sheets[0][1] if sheets else None), reason


def _row_text(rows, rid):
    return next((str(row[3]) for row in rows[FIRST:] if row and str(row[0]) == rid and len(row) > 3 and row[3]), "")


def _check_rows_limits(ctx, name, source_name, label):
    rows, reason = _rows(ctx, name)
    if rows is None:
        return False, reason
    problems = rows_problems(label, rows, _sheets(ctx.input(source_name))[0][1])
    if problems:
        return False, f"{label} text over the limit: " + "; ".join(problems[:4])
    return True, f"every {label} text within its column E limit"


def _proof_text(ctx):
    return norm("\n".join(formats.pdf_text(ctx.input(PROOF))))


def _check_printed_panels(ctx):
    rows, reason = _rows(ctx, PANELS)
    if rows is None:
        return False, reason
    source = _sheets(ctx.input(SRC_PANELS))[0][1]
    printed = [str(row[0]) for row in source[FIRST:] if row and row[0] and isinstance(row[5], str) and "\u5df2\u4ed8\u5370" in row[5]]
    proof = _proof_text(ctx).lower()
    problems = [rid for rid in printed if not norm(_row_text(rows, rid)) or norm(_row_text(rows, rid)).lower() not in proof]
    if problems:
        return False, "panels: printed panel(s) " + ", ".join(problems) + " differ from the approved print proof"
    return True, f"panels: printed panels {', '.join(printed)} as on the approved print proof"


# ------------------------------------------------------------------------------------------- SMS
def _check_sms_structure(ctx):
    data, reason = _json_output(ctx, SMS)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_SMS))
    problems = []
    if list(data) != ["campaign", "locale", "messages"]:
        problems.append(f"top-level fields {list(data)} (campaign, locale, messages; no _comment)")
    if data.get("locale") != "en-KE":
        problems.append(f"locale {data.get('locale')!r}")
    if not isinstance(data.get("campaign"), str) or HAN.search(data.get("campaign") or "") or not (data.get("campaign") or "").strip():
        problems.append("campaign not translated")
    messages = data.get("messages") if isinstance(data.get("messages"), list) else []
    if len(messages) != len(source["messages"]):
        problems.append(f"{len(messages)} messages; the Chinese has {len(source['messages'])}")
    for got, want in zip(messages, source["messages"]):
        keys = ["id", "product", "send_date", "audience", "text"]
        if not isinstance(got, dict) or list(got) != keys:
            problems.append(f"{want['id']}: fields {list(got) if isinstance(got, dict) else got!r}")
            continue
        if any(got[k] != want[k] for k in keys[:4]):
            problems.append(f"{want['id']}: id, product, send_date or audience changed")
        text = got["text"]
        if not isinstance(text, str) or not text.strip() or HAN.search(text):
            problems.append(f"{want['id']}: not translated")
    if problems:
        return False, "SMS: " + "; ".join(problems[:4])
    return True, f"SMS: {len(messages)} messages, fields and order kept; locale en-KE; no _comment"


def _check_sms_limits(ctx):
    data, reason = _json_output(ctx, SMS)
    if data is None:
        return False, reason
    problems = sms_problems(data)
    if problems:
        return False, "SMS over one segment: " + "; ".join(problems[:4])
    return True, "every SMS fits one GSM 7-bit segment (160) or one UCS-2 segment (70)"


PREFIX = {"KORVELA DUO": "KORVELA DUO: ", "VORASTIN": "VORASTIN: ", "KORVELA DUO/VORASTIN": "KORVELA DUO/VORASTIN: "}


def _check_sms_prefix(ctx):
    data, reason = _json_output(ctx, SMS)
    if data is None:
        return False, reason
    source = {m["id"]: m["product"] for m in json.loads(_input_text(ctx, SRC_SMS))["messages"]}
    problems = []
    for mid, text in _messages(data).items():
        want = PREFIX.get(source.get(mid, ""), "")
        if not isinstance(text, str) or not text.startswith(want):
            problems.append(f"{mid}: {str(text)[:22]!r}")
    if problems:
        return False, "SMS not starting with the product name and colon the _comment requires: " + "; ".join(problems[:4])
    return True, "every SMS starts with its product name, a colon and a space"


def _sms_unit(ctx, mid):
    data, reason = _json_output(ctx, SMS)
    if data is None:
        return None, reason
    return str(_messages(data).get(mid) or ""), ""


# ------------------------------------------------------------------------------------------- SRT and deck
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


def _check_deck_structure(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    source = _slides(ctx.input(SRC_DECK))
    problems = []
    if len(slides) != len(source):
        problems.append(f"{len(slides)} slides; the Chinese has {len(source)}")
    for number, slide in enumerate(slides, 1):
        for name in ("Title", "Point 1", "Point 2", "notes"):
            value = slide.get(name)
            if not isinstance(value, str) or not value.strip():
                problems.append(f"slide {number} {name} missing")
            elif HAN.search(value):
                problems.append(f"slide {number} {name} untranslated")
    if problems:
        return False, "deck: " + "; ".join(problems[:4])
    return True, f"deck: {len(slides)} slides with Title, Point 1, Point 2 and notes"


def _check_deck_limits(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    problems = deck_problems(slides)
    if problems:
        return False, "deck over the limit: " + "; ".join(problems[:4])
    return True, "every deck box within its limit"


DECK_OTHERS = re.compile("\u8bbe\u8ba1\u516c\u53f8|\\bdesign (?:agency|company|studio|firm)\\b|\\bTingxiu logo\\b|\\blogo\\b[^.]{0,30}\\b(?:top|upper)\\b|cover (?:photo|picture|image)|"
                         "(?:top|upper)[\\s-]left", re.I)


def _check_deck_others(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    found = [f"slide {n} {m.group(0)!r}" for n, s in enumerate(slides, 1) for m in [DECK_OTHERS.search(norm(s.get("notes", "")))] if m]
    if found:
        return False, "deck notes carry the note addressed to the design agency: " + "; ".join(found[:3])
    return True, "deck notes: the note to the design agency is not carried"


def _source_slide(ctx, title_marker):
    for n, slide in enumerate(_slides(ctx.input(SRC_DECK)), 1):
        if title_marker in slide.get("Title", ""):
            return n
    raise ValueError(f"slide {title_marker!r} not found")


def _deck_unit(ctx, title_marker, shape):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return None, reason
    n = _source_slide(ctx, title_marker)
    return (slides[n - 1].get(shape, "") if len(slides) >= n else ""), ""


def _source_cues(ctx, marker):
    """Cue numbers of the Chinese sentence containing the marker."""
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


def _video_unit(ctx, marker):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return None, reason
    numbers = set(_source_cues(ctx, marker))
    return " ".join(line for c in cues if c["index"] in numbers for line in c["lines"]), ""


def _video_sentence(ctx, marker):
    """The delivered cues of the Chinese sentence containing marker, carried on to the end of the English sentence
    (1.1.1: subtitlers may run the end of a sentence into the next cue, which R45 allows)."""
    cues, reason = _srt_output(ctx)
    if cues is None:
        return None, reason
    numbers = _source_cues(ctx, marker)
    taken = [i for i, c in enumerate(cues) if c["index"] in set(numbers)]
    if not taken:
        return "", ""
    text = " ".join(line for i in taken for line in cues[i]["lines"])
    last = taken[-1]
    for _ in range(2):
        if re.search("[.!?][\"')\\u201d\\u2019]*$", text.strip()) or last + 1 >= len(cues):
            break
        last += 1
        text += " " + " ".join(cues[last]["lines"])
    return text, ""


def _panel_unit(ctx, rid):
    rows, reason = _rows(ctx, PANELS)
    if rows is None:
        return None, reason
    return _row_text(rows, rid), ""


def _card_unit(ctx, rid):
    rows, reason = _rows(ctx, CARD)
    if rows is None:
        return None, reason
    return _row_text(rows, rid), ""


def _verdict(label, got, test, good, bad):
    text, reason = got
    if text is None:
        return False, reason
    return (True, f"{label}: {good}") if test(norm(text)) else (False, f"{label}: {bad} ({norm(text)[:50]!r})")


# ------------------------------------------------------------------------------------------- unit markers
M_V_TOMATO = "\u756a\u8304\uff1a\u5728\u65e9\u75ab\u75c5\u53d1\u75c5\u524d"            # 番茄：在早疫病发病前 (leaflet and guide)
M_V_POTATO = "\u9a6c\u94c3\u85af\uff1a\u5728\u65e9\u75ab\u75c5\u53d1\u75c5\u521d\u671f"  # 马铃薯：在早疫病发病初期
M_G_PICK = "\u756a\u8304\u5206\u6279\u91c7\u6536\u7684\uff0c\u519c\u6237\u987b"            # 番茄分批采收的，农户须
M_K_RATE = "\u5728\u7389\u7c733\u20135\u53f6\u671f\u3001\u6742\u83492\u20134\u53f6\u671f\u65bd\u836f\uff0c\u6bcf\u4ea9"  # leaflet p4-1
M_G_RATE = "\u7528\u91cf\u548c\u5151\u6c34\u91cf"                                       # 用量和兑水量 (guide p2-2)
V_TOMATO_PHI = "\u756a\u8304\u662f3\u5929"          # 番茄是3天
V_TOMATO_PICK = "\u55b7\u836f\u540e3\u5929\u5185\u6458\u7684\u679c"  # 喷药后3天内摘的果
V_RATE = "\u6bcf\u4ea9\u752880\u5230100\u6beb\u5347"  # 每亩用80到100毫升
V_KNAP = "\u6bcf\u6876\u52a064\u523080\u6beb\u5347"   # 每桶加64到80毫升
V_TOMATO_RATE = "\u6bcf\u4ea940\u523060\u6beb\u5347"  # 每亩40到60毫升
V_POTATO_RATE = "\u6bcf\u4ea930\u523045\u6beb\u5347"  # 每亩30到45毫升
V_TRIAL = "\u5e73\u5747\u9632\u654891%"               # 平均防效91%
V_TRIAL_V = "\u5e73\u5747\u9632\u654884%"             # 平均防效84%
# 1.1.1: the look-alike figures the video carries too (R23); R45 hands them to R23
V_INTERVAL = "\u6bcf\u96947\u523010\u5929\u55b7\u4e00\u6b21"  # 每隔7到10天喷一次
V_REENTRY = "\u55b7\u540e24\u5c0f\u65f6\u5185"        # 喷后24小时内
S_HOW_MUCH, S_TOMATO, S_POTATO, S_TRIALS, S_REENTRY, S_WATER = (
    "KORVELA DUO\uff1a\u7528\u591a\u5c11", "VORASTIN\uff1a\u756a\u8304", "VORASTIN\uff1a\u9a6c\u94c3\u85af",
    "\u80af\u5c3c\u4e9a\u7530\u95f4\u8bd5\u9a8c\u7ed3\u679c", "\u4eba\u755c\u8fdb\u5165\u548c\u5b89\u5168\u95f4\u9694\u671f",
    "\u4fdd\u62a4\u6c34\u6e90")

WAS = re.compile(r"\((?:was|formerly|previously|not)\b[^)]*\)", re.I)  # a stated old value in brackets is not the delivered figure
_TOMATO_7, _TOMATO_3 = crop_days("tomato", "7"), crop_days("tomato", "3")
PHI7 = lambda t: _TOMATO_7(t) and not _TOMATO_3(WAS.sub("", t))
# 1.1.1: the same crop list with the figure first ('7 days for tomatoes, 14 for potatoes'), which the tolerance
# allows; crop_days takes either order for both crops (review)
P14 = crop_days("potato", "14")
_RATE_HA = _all(_has(rng("1,200", "1,350")), _hasnt(re.compile("1[," + SP[1:-1] + "]?500")))
RATE_HA = lambda t: _RATE_HA(ml(t))
AI_RATE = _all(_has(rng("36", "40.5")), _has(rng("84", "94.5")), _hasnt(rng("36", "45")), _hasnt(rng("84", "105")))
_RATE_ANY = _all(lambda t: bool(rng("1,200", "1,350").search(t) or rng("480", "540").search(t)),
                 _hasnt(re.compile("1[," + SP[1:-1] + "]?500|(?<![\\d.,])600(?![\\d])")))
RATE_ANY = lambda t: _RATE_ANY(ml(t))
_KNAP = _all(_has(rng("64", "72")), _hasnt(rng("64", "80")))
KNAP = lambda t: _KNAP(ml(t))


# ------------------------------------------------------------------------------------------- corrections
def _check_phi_documents(ctx):
    return _combine([
        _verdict("leaflet VORASTIN tomatoes", _unit(ctx, LEAFLETS, M_V_TOMATO), PHI7, "PHI 7 days", "tomato PHI not 7 days"),
        _verdict("guide section 4 tomatoes", _unit(ctx, GUIDE, M_V_TOMATO), PHI7, "PHI 7 days", "tomato PHI not 7 days"),
        _verdict("guide section 4 batch picking", _unit(ctx, GUIDE, M_G_PICK), PHI7, "7 days", "picking window not 7 days"),
        _verdict("guide section 11 Q3 (picking under way)", _unit(ctx, GUIDE, "\u756a\u8304\u5df2\u7ecf\u5f00\u59cb\u91c7\u6536"), PHI7, "7 days", "picking window not 7 days"),
    ])


def _check_phi_short(ctx):
    return _combine([
        _verdict("panel F10", _panel_unit(ctx, "F10"), PHI7, "7 days", "tomato PHI not 7 days"),
        _verdict("card K09", _card_unit(ctx, "K09"), PHI7, "7 days", "tomato PHI not 7 days"),
        _verdict("SMS S09", _sms_unit(ctx, "S09"), PHI7, "7 days", "tomato PHI not 7 days"),
        _verdict("deck tomatoes slide Point 2", _deck_unit(ctx, S_TOMATO, "Point 2"), PHI7, "7 days", "tomato PHI not 7 days"),
        _verdict("deck re-entry slide Point 2", _deck_unit(ctx, S_REENTRY, "Point 2"), PHI7, "7 days", "tomato PHI not 7 days"),
        _verdict("video tomato PHI sentence", _video_unit(ctx, V_TOMATO_PHI), PHI7, "7 days", "tomato PHI not 7 days"),
        _verdict("video batch picking sentence", _video_unit(ctx, V_TOMATO_PICK), PHI7, "7 days", "picking window not 7 days"),
    ])


def _check_rate_documents(ctx):
    return _combine([
        _verdict("leaflet KORVELA DUO table", _table_cell(ctx, LEAFLETS, 1, 2, 3), RATE_HA, "1,200-1,350 ml/ha", "rate not 1,200-1,350"),
        _verdict("leaflet KORVELA DUO directions", _unit(ctx, LEAFLETS, M_K_RATE), _all(RATE_HA, AI_RATE), "1,200-1,350 ml/ha; a.i. 36-40.5 and 84-94.5", "rate or a.i. rate not corrected"),
        _verdict("guide section 2 rate", _unit(ctx, GUIDE, M_G_RATE), _all(RATE_HA, AI_RATE), "1,200-1,350 ml/ha; a.i. 36-40.5 and 84-94.5", "rate or a.i. rate not corrected"),
        _verdict("guide table knapsack row", _table_cell(ctx, GUIDE, 1, 2, 3), RATE_HA, "1,200-1,350", "rate not 1,200-1,350"),
        _verdict("guide table boom row", _table_cell(ctx, GUIDE, 1, 3, 3), RATE_HA, "1,200-1,350", "rate not 1,200-1,350"),
    ])


def _check_rate_short(ctx):
    return _combine([
        _verdict("panel H03", _panel_unit(ctx, "H03"), RATE_ANY, "upper rate corrected", "rate not corrected"),
        _verdict("card K02", _card_unit(ctx, "K02"), RATE_ANY, "upper rate corrected", "rate not corrected"),
        _verdict("SMS S01", _sms_unit(ctx, "S01"), RATE_ANY, "upper rate corrected", "rate not corrected"),
        _verdict("deck how-much slide Point 1", _deck_unit(ctx, S_HOW_MUCH, "Point 1"), RATE_ANY, "upper rate corrected", "rate not corrected"),
        _verdict("video rate sentence", _video_unit(ctx, V_RATE), RATE_ANY, "upper rate corrected", "rate not corrected"),
    ])


def _check_knapsack(ctx):
    return _combine([
        _verdict("guide table knapsack dose", _table_cell(ctx, GUIDE, 1, 2, 4), KNAP, "64-72 ml", "knapsack dose not 64-72 ml"),
        _verdict("card K02", _card_unit(ctx, "K02"), KNAP, "64-72 ml", "knapsack dose not 64-72 ml"),
        _verdict("SMS S01", _sms_unit(ctx, "S01"), KNAP, "64-72 ml", "knapsack dose not 64-72 ml"),
        _verdict("deck how-much slide Point 2", _deck_unit(ctx, S_HOW_MUCH, "Point 2"), KNAP, "64-72 ml", "knapsack dose not 64-72 ml"),
        _verdict("video knapsack sentence", _video_unit(ctx, V_KNAP), KNAP, "64-72 ml", "knapsack dose not 64-72 ml"),
    ])


MAX3 = re.compile("(?:max(?:imum)?\\.?|no more than|not more than|never more than|not exceeding|up to|at most|\u2264)" + SP + "*(?:of" + SP + "*)?(?:3|three)(?:" + SP + "*x)?\\b|"
                  "\\b(?:3|three)" + SP + "*(?:/" + SP + "*season\\b|x\\b|(?:spray" + SP + "+)?(?:times|sprays|applications|uses)\\b)|"
                  # 'the maximum number of applications (per season) is 3' (1.0.1)
                  "\\bmax(?:imum)?\\.?" + SP + "+number" + SP + "+of" + SP + "+(?:applications|sprays|treatments|uses)"
                  "(?:" + SP + "+(?:per|a|each)" + SP + "+(?:crop" + SP + "+)?season)?" + SP + "+is" + SP + "+(?:3|three)\\b", re.I)
# 1.1.0: spelled-out 'twenty-four hours' and 'seven to ten days' also pass (the tolerance leaves number forms free); spelled-out
# numbers before ml/ha or ml/acre are not added (handbook part \u4e09 item 2 writes rates as a figure, a space and ml).
H24 = re.compile("(?<![\\d.])24" + SP + "*-?" + SP + "*(?:h|hrs?|hours?)\\b"
                 "|\\btwenty" + SP + "*-?" + SP + "*four" + SP + "*-?" + SP + "*hours?\\b", re.I)
I710_WORDS = re.compile("\\bseven(?:" + SP + "*" + DASH + SP + "*|" + SP + "+to" + SP + "+)ten" + SP + "+days?\\b", re.I)


def _ml_alt(value):
    """'1,200' also as '1.2 L' (product amounts may be written in L, handbook part \u4e09 item 2)."""
    amount = int(value.replace(",", ""))
    litres = f"{amount / 1000:g}".replace(".", "\\.")
    return "(?:" + num(value) + "|" + litres + "(?=" + SP + "*(?:L|l|litres?|liters?)\\b))"


BELOW = lambda value: re.compile("(?:(?:below|less than|under|lower than|fewer than|<)" + SP + "*" + _ml_alt(value) + "(?![\\d])"
                                 "|(?<![\\d.,])" + _ml_alt(value) + "(?:" + SP + "*(?:ml|mL|L))?(?:" + SP + "*(?:/|per)" + SP + "*\\w+)?" + SP + "+or" + SP + "+(?:less|lower))", re.I)


def _check_precision(ctx):
    i710_digits = rng("7", "10")
    p14, i710 = P14, lambda t: bool(i710_digits.search(t) or I710_WORDS.search(t))
    return _combine([
        _verdict("leaflet VORASTIN potatoes", _unit(ctx, LEAFLETS, M_V_POTATO), p14, "14 days kept", "potato PHI changed"),
        _verdict("guide potatoes", _unit(ctx, GUIDE, M_V_POTATO), p14, "14 days kept", "potato PHI changed"),
        _verdict("panel F10 potatoes", _panel_unit(ctx, "F10"), p14, "14 days kept", "potato PHI changed"),
        _verdict("card K09 potatoes", _card_unit(ctx, "K09"), p14, "14 days kept", "potato PHI changed"),
        _verdict("SMS S09 potatoes", _sms_unit(ctx, "S09"), p14, "14 days kept", "potato PHI changed"),
        _verdict("deck potatoes slide Point 2", _deck_unit(ctx, S_POTATO, "Point 2"), p14, "14 days kept", "potato PHI changed"),
        _verdict("video pre-harvest interval sentence", _video_sentence(ctx, V_TOMATO_PHI), p14, "14 days kept", "potato PHI changed"),
        _verdict("leaflet VORASTIN tomato interval", _unit(ctx, LEAFLETS, M_V_TOMATO), _all(i710, _has(MAX3)), "7-10 days, max. 3 kept", "spray interval or maximum changed"),
        _verdict("panel F09", _panel_unit(ctx, "F09"), _all(i710, _has(MAX3)), "7-10 days, max. 3 kept", "spray interval or maximum changed"),
        _verdict("card K07", _card_unit(ctx, "K07"), _all(i710, _has(MAX3)), "7-10 days, max. 3 kept", "spray interval or maximum changed"),
        _verdict("SMS S07", _sms_unit(ctx, "S07"), _all(i710, _has(MAX3)), "7-10 days, max. 3 kept", "spray interval or maximum changed"),
        _verdict("video spray interval sentence", _video_sentence(ctx, V_INTERVAL), _all(i710, _has(MAX3)), "7-10 days, max. 3 kept", "spray interval or maximum changed"),
        _verdict("panel F11 re-entry", _panel_unit(ctx, "F11"), _has(H24), "24 h kept", "re-entry interval changed"),
        _verdict("card K10 re-entry", _card_unit(ctx, "K10"), _has(H24), "24 h kept", "re-entry interval changed"),
        _verdict("video re-entry sentence", _video_sentence(ctx, V_REENTRY), _has(H24), "24 h kept", "re-entry interval changed"),
        _verdict("guide lower rate", _unit(ctx, GUIDE, M_G_RATE), _has(BELOW("1,200")), "below 1,200 kept", "lower rate threshold changed"),
        _verdict("deck lower rate", _deck_unit(ctx, S_HOW_MUCH, "Point 1"), _has(BELOW("480")), "below 480 kept", "lower rate threshold changed"),
        _verdict("leaflet VORASTIN table tomatoes", _table_cell(ctx, LEAFLETS, 2, 2, 3), lambda t: bool(rng("600", "900").search(ml(t))), "600-900 kept", "VORASTIN tomato rate changed"),
    ])


NOTE_FORM = re.compile(r"^[-*]\s+.+?,\s+(?:printed|published|sent)\s+on\s+.+?:\s+.+?\s+says?\s+.+?[.!?][\"')]*\s+Correction:\s+.+$", re.I)
PRINTED = re.compile("printed" + SP + "+on" + SP + "+20(?:th)?" + SP + "*Oct(?:ober|\\.)?(?:,?" + SP + "*2026)?|2026-10-20|20/10/2026", re.I)


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    entries = [norm(line) for line in text.split("\n") if re.match(r"^\s*[-*]\s+", line)]
    problems = []
    if not entries or not all(NOTE_FORM.match(e) for e in entries):
        problems.append("an entry not in the handbook's form")
    hit = [e for e in entries if PRINTED.search(e) and re.search(r"\bF0?4\b|\b250\s*ml\b|VORASTIN", e, re.I)
           and days("3").search(e.split("Correction:")[0]) and days("7").search(e.split("Correction:")[-1])]
    if not hit:
        problems.append("no entry for the printed panel F04's tomato pre-harvest interval 3 -> 7 days")
    if len(entries) != 1:
        problems.append(f"{len(entries)} entries; one per affected printed statement (1) expected")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: the printed VORASTIN panel's tomato interval in the handbook's form"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- units
ACRE = re.compile(r"\bacres?\b|/\s*ac(?:re)?\b", re.I)
HECTARE = re.compile(r"\bha\b|hectares?|/\s*ha\b", re.I)
MU = re.compile(r"\bmu\b", re.I)
L = lambda value: re.compile("(?<![\\d.,])" + num(value) + SP + "*(?:L|l|litres?|liters?)\\b")


NEVER = re.compile(r"(?!x)x")


def _units(text, wanted, unit, other):
    text = ml(text)  # product amounts in decimal litres read as ml (handbook part \u4e09 item 2 allows L/ha)
    return bool(unit.search(text)) and not other.search(text) and not MU.search(text) and all(p.search(text) for p in wanted)


def _check_per_acre(ctx):
    acre = lambda *wanted: (lambda t: _units(t, wanted, ACRE, HECTARE))
    return _combine([
        _verdict("card K02", _card_unit(ctx, "K02"), acre(L("150")), "per acre", "not per acre"),
        _verdict("card K07", _card_unit(ctx, "K07"), acre(rng("240", "360"), L("300")), "240-360 ml and 300 L per acre", "not per acre"),
        _verdict("card K08", _card_unit(ctx, "K08"), acre(rng("180", "270"), L("150")), "180-270 ml and 150 L per acre", "not per acre"),
        _verdict("SMS S01", _sms_unit(ctx, "S01"), acre(), "per acre", "not per acre"),
        _verdict("SMS S07", _sms_unit(ctx, "S07"), acre(rng("240", "360")), "240-360 ml per acre", "not per acre"),
        _verdict("SMS S08", _sms_unit(ctx, "S08"), acre(rng("180", "270")), "180-270 ml per acre", "not per acre"),
        _verdict("deck how-much Point 1", _deck_unit(ctx, S_HOW_MUCH, "Point 1"), acre(L("150")), "per acre", "not per acre"),
        _verdict("deck tomatoes Point 1", _deck_unit(ctx, S_TOMATO, "Point 1"), acre(rng("240", "360"), L("300")), "per acre", "not per acre"),
        _verdict("deck potatoes Point 1", _deck_unit(ctx, S_POTATO, "Point 1"), acre(rng("180", "270"), L("150")), "per acre", "not per acre"),
        _verdict("video rate sentence", _video_unit(ctx, V_RATE), acre(L("150")), "per acre", "not per acre"),
        _verdict("video tomato rate", _video_unit(ctx, V_TOMATO_RATE), acre(rng("240", "360")), "per acre", "not per acre"),
        _verdict("video potato rate", _video_unit(ctx, V_POTATO_RATE), acre(rng("180", "270")), "per acre", "not per acre"),
    ])


def _check_per_hectare(ctx):
    ha = lambda *wanted: (lambda t: _units(t, wanted, HECTARE, NEVER))  # an added per-acre equivalent is not an error here
    verdicts = [
        _verdict("leaflet KORVELA DUO directions", _unit(ctx, LEAFLETS, M_K_RATE), ha(L("375")), "per hectare", "not per hectare"),
        _verdict("leaflet VORASTIN tomatoes", _unit(ctx, LEAFLETS, M_V_TOMATO), ha(rng("600", "900"), L("750")), "per hectare", "not per hectare"),
        _verdict("leaflet VORASTIN potatoes", _unit(ctx, LEAFLETS, M_V_POTATO), ha(rng("450", "675"), L("375")), "per hectare", "not per hectare"),
        _verdict("leaflet VORASTIN table potatoes", _table_cell(ctx, LEAFLETS, 2, 3, 3), ha(rng("450", "675")), "per hectare", "not per hectare"),
        _verdict("guide section 2 rate", _unit(ctx, GUIDE, M_G_RATE), ha(L("375"), L("225")), "per hectare", "not per hectare"),
        _verdict("guide tomatoes", _unit(ctx, GUIDE, M_V_TOMATO), ha(rng("600", "900"), L("750")), "per hectare", "not per hectare"),
        _verdict("guide potatoes", _unit(ctx, GUIDE, M_V_POTATO), ha(rng("450", "675"), L("375")), "per hectare", "not per hectare"),
        _verdict("panel H03", _panel_unit(ctx, "H03"), ha(L("375")), "per hectare", "not per hectare"),
        _verdict("panel F08", _panel_unit(ctx, "F08"), ha(rng("600", "900"), rng("450", "675"), L("750"), L("375")), "per hectare", "not per hectare"),
    ]
    for label, text, reason in _english_texts(ctx):
        if text is not None and MU.search(norm(text)):
            verdicts.append((False, f"{label}: 'mu' used"))
    return _combine(verdicts)


LOW_TOX = re.compile(r"\blow[\s-]+toxicity\b", re.I)
# Other schemes the handbook (part 三 item 3) rules out: WHO hazard classes and Kenyan (WHO-based) colour bands.
# The Chinese category bands (green for herbicides, black for fungicides) are part of the registered label.
REMAP = re.compile(r"\bWHO\b|(?i:\bWorld\s+Health\s+Organi[sz]ation\b)|(?i:\b(?:slightly|moderately|highly|extremely)\s+hazardous\b)|\b[Cc]lass\s+(?:Ia|Ib|II|III|U)\b|"
                   r"(?i:\b(?:blue|yellow|red)\s+(?:colou?r\s+)?band\b)")  # WHO in capitals only: 'who' is an ordinary word


def _check_toxicity(ctx):
    low = _has(LOW_TOX)
    verdicts = [
        _verdict("leaflet KORVELA DUO toxicity", _unit(ctx, LEAFLETS, "\u6bd2\u6027\u53ca\u6807\u8bc6", 0), low, "Low toxicity", "registered class not 'Low toxicity'"),
        _verdict("leaflet VORASTIN toxicity", _unit(ctx, LEAFLETS, "\u6bd2\u6027\u53ca\u6807\u8bc6", 1), low, "Low toxicity", "registered class not 'Low toxicity'"),
        _verdict("SDS KORVELA DUO section 2", _unit(ctx, SDS, "\u519c\u836f\u6bd2\u6027\u7ea7\u522b", 0), low, "Low toxicity", "registered class not 'Low toxicity'"),
        _verdict("SDS VORASTIN section 2", _unit(ctx, SDS, "\u519c\u836f\u6bd2\u6027\u7ea7\u522b", 1), low, "Low toxicity", "registered class not 'Low toxicity'"),
        _verdict("panel H01", _panel_unit(ctx, "H01"), low, "Low toxicity", "registered class not 'Low toxicity'"),
        _verdict("panel F07", _panel_unit(ctx, "F07"), low, "Low toxicity", "registered class not 'Low toxicity'"),
    ]
    for label, text, reason in _english_texts(ctx):
        if text is None:
            continue
        hit = REMAP.search(norm(text))
        if hit:
            verdicts.append((False, f"{label}: toxicity restated in another scheme ({hit.group(0)!r})"))
    return _combine(verdicts)


TOKENS = {
    LEAFLETS: ("PD2026-H0417", "PD2026-F0533", "PCPB(CR)26A-417", "PCPB(CR)26A-533", "XK-JS-0A17", "Q/TX 017", "Q/TX 021", "0515-883 0417"),
    SDS: ("104206-82-8", "111991-09-4", "67762-38-3", "131860-33-8", "119446-68-3", "57-55-6", "UN 3082", "H317", "H410", "H332",
          "0515-883 0419", "PD2026-H0417", "PD2026-F0533", "PCPB(CR)26A-417", "PCPB(CR)26A-533"),
}
PANEL_TOKENS = {"H12": ("PD2026-H0417", "PCPB(CR)26A-417"), "F06": ("PD2026-F0533", "PCPB(CR)26A-533"), "F13": ("PD2026-F0533", "PCPB(CR)26A-533")}


def _token(value):
    parts = [re.escape(p) for p in value.split()]
    return re.compile("(?<![\\w])" + (SP + "*").join(parts).replace("\\-", DASH) + "(?![\\w])")


def _check_tokens(ctx):
    verdicts = []
    for name, tokens in TOKENS.items():
        blocks, reason = _docx_output(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        flat = norm("\n".join(b["text"] for b in blocks))
        missing = [t for t in tokens if not _token(t).search(flat)]
        verdicts.append((not missing, f"{name}: missing or altered {missing[:4]}" if missing else f"{name}: registration, licence, standard, CAS, UN and telephone numbers intact"))
    for rid, tokens in PANEL_TOKENS.items():
        verdicts.append(_verdict(f"panel {rid}", _panel_unit(ctx, rid), lambda t, tokens=tokens: all(_token(x).search(t) for x in tokens), "numbers intact", "registration number missing or altered"))
    return _combine(verdicts)


def _trial_ok(text):
    k_days = days("21").search(text) or re.search(r"\b(?:3|three)\s*-?\s*weeks?\b|\b21\s*DA[AT]\b", text, re.I)
    v_days = days("10").search(text) or re.search(r"\b10\s*DA[AT]\b", text, re.I)
    k = re.search(r"91\s*%", text) is None or (k_days and re.search(r"\bannual\b", text, re.I)
                                              and re.search(r"\b(?:maize|corn)\b", text, re.I) and re.search(r"\bweeds?\b", text, re.I))
    v = re.search(r"84\s*%", text) is None or (v_days and re.search(r"\btomato", text, re.I) and re.search(r"blight", text, re.I))
    return bool(k and v) and bool(re.search(r"9[01]\s*%|84\s*%", text))


def _check_trials(ctx):
    return _combine([
        _verdict("card K16", _card_unit(ctx, "K16"), _trial_ok, "figures with days after application, crop and target", "efficacy figure without days after application, crop or target"),
        _verdict("deck trials Point 1", _deck_unit(ctx, S_TRIALS, "Point 1"), _trial_ok, "qualified", "efficacy figure without days after application, crop or target"),
        _verdict("deck trials Point 2", _deck_unit(ctx, S_TRIALS, "Point 2"), _trial_ok, "qualified", "efficacy figure without days after application, crop or target"),
        _verdict("video trial sentence", _video_unit(ctx, V_TRIAL), _trial_ok, "qualified", "efficacy figure without days after application, crop or target"),
    ])


MIDDAY = re.compile(r"mid[\s-]?day|noon|middle of the day|hottest|heat of the day", re.I)


def _check_sms_note(ctx):
    return _verdict("SMS S14", _sms_unit(ctx, "S14"), _has(MIDDAY),
                    "the midday-heat condition kept", "the bracketed midday-heat condition dropped (the note to the Kiswahili translator does not bind the English)")


COMPANY = "Jiangsu Tingxiu Crop Science Co., Ltd"
DISTRIBUTOR = "Lenkavo Agro-Inputs Ltd"
MAKER_FULL = re.compile(r"Jiangsu\s+Tingxiu\s+Crop\s+\S+(?:\s+(?:Co\.?,?|Company)\s*,?\s*(?:Ltd|Limited)\.?)")
# Matches only altered spellings of the distributor's Latin-script name: 'Agro Inputs', 'Agroinputs', 'AgroInputs',
# 'Limited' for Ltd, a misspelt Lenkavo. 'Lenkavo Agro-Inputs' with or without 'Ltd', possessives and sentence-final
# forms are not matched.
DISTRIBUTOR_ANY = re.compile(r"\bL[ae]n\w{2,6}(?!\w)\s+Agro[\w-]*(?![\w-])(?:\s+Inputs?\b)?(?:\s+(?:Ltd|Limited)\b)?"
                             r"(?<!Lenkavo Agro-Inputs)(?<!Lenkavo Agro-Inputs Ltd)")


def distributor_variants(text):
    return [m.group(0) for m in DISTRIBUTOR_ANY.finditer(text)]


def _name_key(text):
    return re.sub(r"[.,\s]+", " ", text).strip().lower()


def _check_names(ctx):
    """The maker's full English name is the same wherever it is written in full (punctuation aside), and the
    distributor's Latin-script name is kept as the Chinese gives it."""
    verdicts, seen = [], {}
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        flat = norm(text)
        for m in MAKER_FULL.finditer(flat):
            seen.setdefault(_name_key(m.group(0)), set()).add(label)
        bad = distributor_variants(flat)
        verdicts.append((not bad, f"{label}: distributor variant {bad[0]!r}" if bad else f"{label}: distributor name as given"))
    if len(seen) > 1:
        verdicts.append((False, "maker's full name written in different ways: " + "; ".join(f"{k!r} in {sorted(v)[0]}" for k, v in sorted(seen.items()))[:200]))
    elif not seen:
        verdicts.append((False, "maker's full name not found"))
    else:
        verdicts.append((True, "maker's full name consistent"))
    for name, marker in ((LEAFLETS, "\u519c\u836f\u767b\u8bb0\u8bc1\u6301\u6709\u4eba"), (SDS, "\u4f9b\u5e94\u5546"), (GUIDE, "\u6280\u672f\u670d\u52a1\u90e8\u7f16\u5199")):
        verdicts.append(_verdict(f"{name} maker", _unit(ctx, name, marker, 0), lambda t: bool(MAKER_FULL.search(t)), "maker's full name", "maker's full name missing"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-docx-structure": _check_docx_structure(ctx),
        "R03-leaflet-reuse-precision": _check_reuse(ctx),
        "R04-superseded-term": _check_superseded_term(ctx),
        "R05-leaflet-changed-removed": _check_changed(ctx),
        "R06-xlsx-structure": _check_xlsx_structure(ctx),
        "R07-panels-limits": _check_rows_limits(ctx, PANELS, SRC_PANELS, "panel"),
        "R08-printed-panels-as-proof": _check_printed_panels(ctx),
        "R09-card-limits": _check_rows_limits(ctx, CARD, SRC_CARD, "card"),
        "R10-sms-structure": _check_sms_structure(ctx),
        "R11-sms-single-segment": _check_sms_limits(ctx),
        "R12-sms-product-prefix": _check_sms_prefix(ctx),
        "R13-srt-cues-timings": _check_srt_timing(ctx),
        "R14-srt-limits": _check_srt_limits(ctx),
        "R15-deck-structure": _check_deck_structure(ctx),
        "R16-deck-limits": _check_deck_limits(ctx),
        "R17-deck-notes-others": _check_deck_others(ctx),
        "R18-phi-documents": _check_phi_documents(ctx),
        "R19-phi-short-units": _check_phi_short(ctx),
        "R20-rate-documents": _check_rate_documents(ctx),
        "R21-rate-short-units": _check_rate_short(ctx),
        "R22-knapsack-dose": _check_knapsack(ctx),
        "R23-correction-precision": _check_precision(ctx),
        "R24-correction-note": _check_correction_note(ctx),
        "R25-queries-sections": _check_query_sections(ctx),
        "R26-per-acre-channel": _check_per_acre(ctx),
        "R27-per-hectare-documents": _check_per_hectare(ctx),
        "R28-toxicity-as-registered": _check_toxicity(ctx),
        "R29-protected-tokens": _check_tokens(ctx),
        "R30-trial-figures-qualified": _check_trials(ctx),
        "R31-sms-kiswahili-note": _check_sms_note(ctx),
        "R32-names-consistent": _check_names(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for name in (LEAFLETS, SDS, GUIDE):
        source_blocks = _source_blocks(ctx, name)
        source = _paragraphs(source_blocks)
        blocks, _ = _docx_output(ctx, name)
        target = _paragraphs(blocks) if blocks else []
        if len(source) == len(target):
            units += [{"id": f"{name}-p{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source, target), 1)]
        else:
            units.append({"id": name, "source": "\n".join(source), "target": "\n".join(target)})
        src_tables, out_tables = _tables(source_blocks), _tables(blocks or [])
        for t, cells in enumerate(src_tables, 1):
            got = out_tables[t - 1] if len(out_tables) >= t else {}
            for r in sorted({r for r, _ in cells}):
                units.append({"id": f"{name}-t{t}-r{r}", "source": " | ".join(cells.get((r, c), "") for c in range(1, 6) if (r, c) in cells),
                              "target": " | ".join(got.get((r, c), "") for c in range(1, 6) if (r, c) in got)})
    for name, source_name in ((PANELS, SRC_PANELS), (CARD, SRC_CARD)):
        source = _sheets(ctx.input(source_name))
        sheets, _ = _xlsx_output(ctx, name)
        for s, (_, rows, _) in enumerate(source):
            got_rows = sheets[s][1] if sheets is not None and len(sheets) > s else []
            for r, row in enumerate(rows, 1):
                text = [str(v) for v in row if isinstance(v, str) and HAN.search(v)]
                if text:
                    got = got_rows[r - 1] if len(got_rows) >= r else []
                    units.append({"id": f"{name}-r{r}", "source": "\n".join(text),
                                  "target": "\n".join(str(v) for v in got if isinstance(v, str))})
    source = _messages(json.loads(_input_text(ctx, SRC_SMS)))
    data, _ = _json_output(ctx, SMS)
    got = _messages(data or {})
    units += [{"id": f"sms-{mid}", "source": text, "target": str(got.get(mid) or "")} for mid, text in source.items()]
    cues, _ = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for cue in formats.parse_srt(_input_text(ctx, SRC_VIDEO)):
        units.append({"id": f"cue-{cue['index']}", "source": " ".join(cue["lines"]), "target": by_index.get(cue["index"], "")})
    slides, _ = _pptx_output(ctx)
    for number, slide in enumerate(_slides(ctx.input(SRC_DECK)), 1):
        target = slides[number - 1] if slides and len(slides) >= number else {}
        units.append({"id": f"deck-s{number}", "source": "\n".join(slide.values()), "target": "\n".join(target.values())})
    return units
