"""Deterministic checks and MQM unit alignment for car-seat-zh-en.

Limits follow desk/label-and-app-spec.en.md (card heading 100, step name 18, step text 195; deck Title 60, Points 195;
fit-list notes 100; subtitles 42 per line and 2 lines), each label panel's limit in column E of the labels workbook and
each app string's maxLen; subtitles at most 17 characters per second. Specification section A.3 allows no line break
inside a limited unit, which BREAK applies once for every one of them (python-pptx renders a PowerPoint soft break,
Shift+Enter, as a vertical tab rather than a newline). The email of 20 October 2026 (08:50) adds the
part name (button or lever) after every moulded marking. Every character counts 1 and a placeholder in braces counts 3. The counting rule is implemented
once in count() and limit_problems(), which build.py also applies to the golden package and the alternatives. Which
instructions paragraphs are unchanged, changed or removed is computed at run time from the 2026 and 2025 Chinese.
Non-ASCII characters in patterns are written as escapes, except CJK in plain marker strings.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

MANUAL, CARD, LABELS, APP, FITLIST, VIDEO, DECK, NOTE, QUERIES = (
    "instructions.en.docx", "quick-fit-card.en.docx", "seat-labels.en.xlsx", "app-strings.en.json",
    "vehicle-fit-list.en.xlsx", "fitting-video.en.srt", "retailer-deck.en.pptx", "correction-note.en.md",
    "translator-queries.en.md")
SRC_MANUAL, OLD_ZH, OLD_EN, SRC_CARD = ("manual/instructions-2026.zh-CN.docx", "manual/instructions-2025.zh-CN.docx",
                                        "manual/instructions-2025.en-GB.docx", "manual/quick-fit-card.zh-CN.docx")
SRC_LABELS, PROOF, SRC_APP, SRC_FIT = ("product/seat-labels.zh-CN.xlsx", "product/HB-26-base-label-proof.en.pdf",
                                       "product/app-strings.zh-CN.json", "product/vehicle-fit-list.zh-CN.xlsx")
SRC_VIDEO, SRC_DECK = "training/fitting-video.zh-CN.srt", "training/retailer-deck.zh-CN.pptx"

# ------------------------------------------------------------------------------------------- counting rule
PLACEHOLDER = re.compile(r"\{[^{}\s]*\}")
# Specification A.3: no line break inside a limited unit. A paragraph break reaches python-docx, python-pptx and
# openpyxl as "\n", but a PowerPoint soft break (Shift+Enter, the usual way to break a line in a box) as "\v".
BREAK = re.compile("[\\n\\r\\v\\u2028\\u2029]")
CARD_HEAD, CARD_NAME, CARD_TEXT, DECK_TITLE, DECK_POINT, FIT_NOTE = 100, 18, 195, 60, 195, 100
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17


def count(text):
    """Characters under the specification's counting rule: every character 1, a placeholder in braces 3."""
    return len(PLACEHOLDER.sub("PPP", str(text)))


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


def _range(a, b):
    """'a to b', 'a-b', 'a\u2013b', 'a and b' (two values only) for small integers."""
    return re.compile("(?<![\\d.])" + a + SP + "*(?:" + DASH + "|to|until|through)" + SP + "*" + b + "(?!\\d|[.,]\\d)", re.I)


def _either(*patterns):
    return re.compile("|".join(p.pattern for p in patterns), re.I)


def _seq(*numbers):
    """'1, 2 and 3' / '1, 2 or 3' / '1, 2, 3' for a full list of small integers."""
    sep = "(?:" + SP + "*," + SP + "*|" + SP + "+)"
    last = "(?:" + SP + "*,?" + SP + "*(?:and|or|&)" + SP + "+|" + SP + "*," + SP + "*)"
    body = sep.join(numbers[:-1]) + last + numbers[-1]
    return re.compile("(?<![\\d.])" + body + "(?!\\d|[.,]\\d)", re.I)


RF13 = _either(_range("1", "3"), _seq("1", "2", "3"))
RF14 = _either(_range("1", "4"), _seq("1", "2", "3", "4"))
FF46 = _either(_range("4", "6"), _seq("4", "5", "6"))
HANDLE14 = RF14
KG = "(?:kg|kgs|kilo(?:gram)?s?)\\b"
KG12 = re.compile("(?<![\\d.,])(?:12|twelve)" + SP + "*-?" + SP + "*" + KG, re.I)
KG13 = re.compile("(?<![\\d.,])(?:13|thirteen)" + SP + "*-?" + SP + "*" + KG, re.I)
KG18 = re.compile("(?<![\\d.,])(?:18|eighteen)" + SP + "*-?" + SP + "*" + KG, re.I)
KG39 = re.compile("(?<![\\d.,])3[.,]9" + SP + "*" + KG, re.I)
OLD_TERM = re.compile(r"\bload[\s-]+legs?\b", re.I)
PHONE = re.compile("01632" + SP + "?960" + SP + "?418")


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


def _app_strings(data):
    """{key: text} of a delivered or source app file."""
    out = {}
    for item in data.get("strings", []) if isinstance(data.get("strings"), list) else []:
        if isinstance(item, dict) and isinstance(item.get("key"), str):
            out[item["key"]] = item.get("text")
    return out


# ------------------------------------------------------------------------------------------- limits
def card_problems(blocks):
    problems = []
    for t, table in enumerate(_tables(blocks), 1):
        for (r, c), text in table.items():
            limit = CARD_HEAD if r == 1 else (CARD_NAME if c == 1 else CARD_TEXT)
            where = f"card table {t} row {r} col {c}"
            if BREAK.search(str(text)):
                problems.append(f"{where} contains a line break")
            elif count(text) > limit:
                problems.append(f"{where} {count(text)}/{limit}")
    return problems


def deck_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        for name, limit in (("Title", DECK_TITLE), ("Point 1", DECK_POINT), ("Point 2", DECK_POINT)):
            text = slide.get(name)
            if not isinstance(text, str):
                continue
            if BREAK.search(text):
                problems.append(f"slide {number} {name} contains a line break")
            elif count(text) > limit:
                problems.append(f"slide {number} {name} {count(text)}/{limit}")
    return problems


def app_problems(data, source):
    limits = {item["key"]: item["maxLen"] for item in source["strings"]}
    problems = []
    for key, text in _app_strings(data).items():
        if key not in limits or not isinstance(text, str):
            continue
        if BREAK.search(text):
            problems.append(f"{key} contains a line break")
        elif count(text) > limits[key]:
            problems.append(f"{key} {count(text)}/{limits[key]}")
    return problems


LABEL_FIRST = 2  # zero-based index of the first panel row (row 3)
FIT_FIRST = 4    # zero-based index of the first vehicle row (row 5)


def label_limits(source_rows):
    return {str(row[0]): int(row[4]) for row in source_rows[LABEL_FIRST:] if row and row[0] and isinstance(row[4], int)}


def labels_problems(rows, source_rows):
    limits = label_limits(source_rows)
    problems = []
    for row in rows[LABEL_FIRST:]:
        if not row or str(row[0]) not in limits or len(row) < 4 or row[3] is None:
            continue
        text = str(row[3])
        if BREAK.search(text):
            problems.append(f"{row[0]} contains a line break")
        elif count(text) > limits[str(row[0])]:
            problems.append(f"{row[0]} {count(text)}/{limits[str(row[0])]}")
    return problems


def fit_problems(rows):
    problems = []
    for r, row in enumerate(rows[FIT_FIRST:], FIT_FIRST + 1):
        value = _cell(rows, r - 1, 6)
        if not isinstance(value, str):
            continue
        if BREAK.search(value):
            problems.append(f"fit list row {r} note contains a line break")
        elif count(value) > FIT_NOTE:
            problems.append(f"fit list row {r} note {count(value)}/{FIT_NOTE}")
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


def limit_problems(out_dir, app_source, labels_source_rows):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / CARD).exists():
        problems += card_problems(formats.docx_blocks(out_dir / CARD))
    if (out_dir / DECK).exists():
        problems += deck_problems(_slides(out_dir / DECK))
    if (out_dir / APP).exists():
        problems += app_problems(json.loads((out_dir / APP).read_text(encoding="utf-8")), app_source)
    if (out_dir / LABELS).exists():
        problems += labels_problems(_sheets(out_dir / LABELS)[0][1], labels_source_rows)
    if (out_dir / FITLIST).exists():
        problems += fit_problems(_sheets(out_dir / FITLIST)[0][1])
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
    data, reason = _json_output(ctx, APP)
    verdicts.append((data is not None, f"{APP} parses" if data is not None else reason))
    for name in (MANUAL, CARD):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    for name in (LABELS, FITLIST):
        sheets, reason = _xlsx_output(ctx, name)
        verdicts.append((sheets is not None, f"{name} opens" if sheets is not None else reason))
    slides, reason = _pptx_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{VIDEO} parses" if cues else reason or VIDEO + " has no cues"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- instructions (manual)
def _manual_inputs(ctx):
    new_zh = formats.docx_blocks(ctx.input(SRC_MANUAL))
    old_zh = _paragraphs(formats.docx_blocks(ctx.input(OLD_ZH)))
    old_en = _paragraphs(formats.docx_blocks(ctx.input(OLD_EN)))
    if len(old_zh) != len(old_en):
        raise ValueError("the 2025 Chinese and English instructions do not align")
    return new_zh, old_zh, old_en


def _manual(ctx):
    """(delivered paragraphs, delivered tables, aligned?, reason)."""
    blocks, reason = _docx_output(ctx, MANUAL)
    if blocks is None:
        return None, None, False, reason
    paragraphs = _paragraphs(blocks)
    return paragraphs, _tables(blocks), len(paragraphs) == len(_paragraphs(formats.docx_blocks(ctx.input(SRC_MANUAL)))), ""


def _index(paragraphs, marker):
    found = [i for i, text in enumerate(paragraphs) if marker in text]
    if len(found) != 1:
        raise ValueError(f"marker {marker!r} found {len(found)} times")
    return found[0]


def _unit(ctx, marker):
    """The delivered paragraph aligned with the Chinese paragraph containing marker (whole text if unaligned)."""
    paragraphs, _, aligned, reason = _manual(ctx)
    if paragraphs is None:
        return None, reason
    if aligned:
        return paragraphs[_index(_paragraphs(formats.docx_blocks(ctx.input(SRC_MANUAL))), marker)], ""
    return "\n".join(paragraphs), ""


def _shape(tables):
    return [(max(r for r, _ in t), max(c for _, c in t)) for t in tables]


def _check_docx_structure(ctx):
    verdicts = []
    blocks, reason = _docx_output(ctx, MANUAL)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        source = formats.docx_blocks(ctx.input(SRC_MANUAL))
        problems = []
        if len(_paragraphs(blocks)) != len(_paragraphs(source)):
            problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {len(_paragraphs(source))}")
        if _shape(_tables(blocks)) != _shape(_tables(source)):
            problems.append(f"tables {_shape(_tables(blocks))}; the Chinese has {_shape(_tables(source))}")
        if any(HAN.search(b["text"]) for b in blocks):
            problems.append("Chinese text left")
        verdicts.append((not problems, "instructions: " + "; ".join(problems) if problems else "instructions: paragraphs and tables as in the Chinese"))
    blocks, reason = _docx_output(ctx, CARD)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        source = formats.docx_blocks(ctx.input(SRC_CARD))
        problems = []
        if _shape(_tables(blocks)) != _shape(_tables(source)):
            problems.append(f"tables {_shape(_tables(blocks))}; the Chinese has {_shape(_tables(source))}")
        for t, (got, want) in enumerate(zip(_tables(blocks), _tables(source)), 1):
            missing = [k for k in want if not (got.get(k) or "").strip()]
            if missing:
                problems.append(f"table {t} cells {missing[:2]} empty")
        if any(HAN.search(b["text"]) for b in blocks):
            problems.append("Chinese text left")
        verdicts.append((not problems, "card: " + "; ".join(problems) if problems else "card: both tables and every cell in place"))
    return _combine(verdicts)


TERM_BACK = re.compile(r"\bsupport[\s-]+leg(s?)\b", re.I)
FLAW_MARKER = "\u5373\u4f7f\u8f66\u5185\u6ca1\u6709\u5b69\u5b50\uff0c\u5ea7\u6905\u4e5f\u987b\u5728\u8f66\u5185\u56fa\u5b9a\u597d"   # published flaw (b): assessed by a judge, exempt from reuse precision


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes, spaces and case normalised, the glossary's current
    term mapped back to the superseded one and the corrected carrier weight (12 kg) mapped back to the published 13 kg."""
    text = norm(text)
    text = TERM_BACK.sub(lambda m: "load leg" + m.group(1), text)
    text = KG12.sub("13 kg", text)
    return text.lower()


def _check_manual_reuse(ctx):
    paragraphs, _, aligned, reason = _manual(ctx)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _manual_inputs(ctx)
    new_p = _paragraphs(new_zh)
    published = dict(zip(old_zh, old_en))
    have = {canon(p) for p in paragraphs}
    differs, total = [], 0
    for index, zh in enumerate(new_p):
        if zh not in published or FLAW_MARKER in zh:
            continue
        total += 1
        want = canon(published[zh])
        if (canon(paragraphs[index]) != want) if aligned else (want not in have):
            differs.append(published[zh][:50])
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English, e.g. {differs[0]!r}"
    return True, f"{total} unchanged paragraphs reuse the published English (required departures only)"


REMOVED = re.compile(r"anti[\s-]*rebound|red belt guides?", re.I)


def _check_manual_changed(ctx):
    paragraphs, _, aligned, reason = _manual(ctx)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _manual_inputs(ctx)
    new_p = _paragraphs(new_zh)
    stale = {canon(en) for zh, en in zip(old_zh, old_en) if zh not in new_p}
    problems = []
    if aligned:
        for index, zh in enumerate(new_p):
            if zh not in old_zh and canon(paragraphs[index]) in stale:
                problems.append(f"paragraph {index + 1} keeps the 2025 English")
    elif stale & {canon(p) for p in paragraphs}:
        problems.append("a changed or removed paragraph keeps the 2025 English")
    if REMOVED.search(norm("\n".join(paragraphs))):
        problems.append("a paragraph removed in 2026 (HR-35 anti-rebound bar or belt-fitted forward-facing use) is delivered")
    if problems:
        return False, "instructions: " + "; ".join(problems[:4])
    return True, "instructions: changed paragraphs translated from the 2026 Chinese; removed paragraphs not delivered"


def _english_texts(ctx):
    """[(label, text or None, reason)] for every English deliverable except the queries."""
    out = []
    text, reason = _md_output(ctx, NOTE)
    out.append((NOTE, text, reason))
    for name in (MANUAL, CARD):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    data, reason = _json_output(ctx, APP)
    out.append((APP, "\n".join(formats._strings(data)) if data is not None else None, reason))
    for name in (LABELS, FITLIST):
        sheets, reason = _xlsx_output(ctx, name)
        out.append((name, "\n".join([str(v) for _, rows, comments in sheets for row in rows for v in row if v is not None]
                                    + [c for _, _, comments in sheets for c in comments.values()])
                    if sheets is not None else None, reason))
    slides, reason = _pptx_output(ctx)
    out.append((DECK, "\n".join(v for s in slides for v in s.values()) if slides is not None else None, reason))
    cues, reason = _srt_output(ctx)
    out.append((VIDEO, "\n".join(line for c in cues for line in c["lines"]) if cues is not None else None, reason))
    return out


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hits = len(OLD_TERM.findall(norm(text)))
        verdicts.append((hits == 0, f"{label}: 'load leg' {hits} time(s)" if hits else f"{label}: no 'load leg'"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- XLSX structure and notes
def _models(value):
    """A product list ('HC-26, HR-36', 'HC-26 and HR-36', 'HC-26/HR-36') as a sorted tuple of codes."""
    return tuple(sorted(re.findall(r"H[BCR]-\d+", str(value or ""))))


def _sheet_problems(label, got_rows, want_rows, fixed, models, first, kept=()):
    """kept: columns whose cells (rows from first) may stay as in the Chinese or be translated."""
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
            elif r >= first and c in models:
                if _models(got) != _models(value):
                    problems.append(f"{label} row {r + 1} product {got!r}")
            elif isinstance(value, str) and HAN.search(value):
                if r >= first and c in kept and str(got) == str(value):
                    continue
                if not isinstance(got, str) or not got.strip() or HAN.search(got):
                    problems.append(f"{label} row {r + 1} col {c + 1} not translated")
    return problems


def _check_xlsx_structure(ctx):
    verdicts = []
    sheets, reason = _xlsx_output(ctx, LABELS)
    if sheets is None:
        verdicts.append((False, reason))
    else:
        source = _sheets(ctx.input(SRC_LABELS))
        problems = []
        if len(sheets) != len(source):
            problems.append(f"labels: {len(sheets)} sheets; the Chinese has {len(source)}")
        else:
            problems += _sheet_problems("labels", sheets[0][1], source[0][1], (0, 4), (2,), LABEL_FIRST)
            problems += _sheet_problems("markings", sheets[1][1], source[1][1], (0, 3), (2,), 2)
            # sheet names may stay as in the Chinese or be translated (handbook part 2 keeps the sheets; 1.0.1)
        verdicts.append((not problems, "; ".join(problems[:4]) if problems else "labels: sheets, rows, IDs, products, limits, moulded markings and every text cell in place"))
    sheets, reason = _xlsx_output(ctx, FITLIST)
    if sheets is None:
        verdicts.append((False, reason))
    else:
        source = _sheets(ctx.input(SRC_FIT))
        # seating positions (column D) kept as in the Chinese or translated: specification section B keeps columns A to F (1.0.1)
        problems = _sheet_problems("fit list", sheets[0][1], source[0][1], (0, 1, 2, 4, 5), (), FIT_FIRST, kept=(3,))
        verdicts.append((not problems, "; ".join(problems[:4]) if problems else "fit list: rows, makes, models, years and codes in place; seating positions kept or translated; other text translated"))
    return _combine(verdicts)


OTHERS_NOTES = re.compile("\u5370\u5237\u5382|\u8d28\u68c0|\u8bd1\u8005|\\bprint(?:er|ing house|shop)\\b|white (?:text|letters)|red background|"
                          "\\b5 ?mm\\b|\\bquality (?:control|inspection)\\b|\\bQC\\b|\\bmould\\b.*\\bguide|\\btranslator\\b|frontal airbag", re.I)


def _check_labels_notes(ctx):
    sheets, reason = _xlsx_output(ctx, LABELS)
    if sheets is None:
        return False, reason
    comments = sheets[0][2]
    problems = []
    for coordinate in ("E2", "F2"):
        if coordinate not in comments or HAN.search(comments[coordinate]) or not comments[coordinate].strip():
            problems.append(f"data note {coordinate} missing or untranslated")
    stray = [c for c in comments if c not in ("E2", "F2")]
    stray += [c for _, _, extra in sheets[1:] for c in extra]
    if stray:
        problems.append(f"note addressed to the translator, the print shop or quality control delivered at {stray[:3]}")
    if problems:
        return False, "labels notes: " + "; ".join(problems)
    return True, "labels: data notes E2 and F2 translated; translator, print-shop and quality-control notes not delivered"


def _labels_rows(ctx):
    sheets, reason = _xlsx_output(ctx, LABELS)
    return (sheets[0][1] if sheets else None), reason


def _label_text(rows, lid):
    return next((str(row[3]) for row in rows[LABEL_FIRST:] if row and str(row[0]) == lid and len(row) > 3 and row[3]), "")


def _check_labels_limits(ctx):
    rows, reason = _labels_rows(ctx)
    if rows is None:
        return False, reason
    problems = labels_problems(rows, _sheets(ctx.input(SRC_LABELS))[0][1])
    if problems:
        return False, "labels over the limit or with a line break: " + "; ".join(problems[:4])
    return True, "every label panel within its column E limit"


AIRBAG = re.compile(r"\bair[\s-]?bags?\b", re.I)
FRONTAL_AIRBAG = re.compile(r"\bfrontal\s+air[\s-]?bags?\b", re.I)


def _check_frontal_airbag(ctx):
    rows, reason = _labels_rows(ctx)
    if rows is None:
        return False, reason
    source = _sheets(ctx.input(SRC_LABELS))[0][1]
    zh = {str(row[0]): str(row[3]) for row in source[LABEL_FIRST:] if row and row[0]}
    problems = []
    for lid, text in zh.items():
        if "\u6c14\u56ca" not in text:
            continue
        en = norm(_label_text(rows, lid))
        if not FRONTAL_AIRBAG.search(en) or len(AIRBAG.findall(en)) != len(FRONTAL_AIRBAG.findall(en)):
            problems.append(lid)
    if problems:
        return False, "labels: an airbag mention not written 'frontal airbag' as the D2 translator note requires: " + ", ".join(problems[:5])
    return True, "labels: every airbag mention written 'frontal airbag'"


def _proof_text(ctx):
    pages = formats.pdf_text(ctx.input(PROOF))
    return norm("\n".join(pages) if isinstance(pages, list) else pages)


def _check_printed_panels(ctx):
    rows, reason = _labels_rows(ctx)
    if rows is None:
        return False, reason
    source = _sheets(ctx.input(SRC_LABELS))[0][1]
    printed = [str(row[0]) for row in source[LABEL_FIRST:] if row and row[0] and isinstance(row[5], str) and "\u5df2\u4ed8\u5370" in row[5]]
    proof = _proof_text(ctx).lower()
    problems = [lid for lid in printed if not norm(_label_text(rows, lid)) or norm(_label_text(rows, lid)).lower() not in proof]
    if problems:
        return False, "labels: printed panel(s) " + ", ".join(problems) + " differ from the approved print proof"
    return True, f"labels: printed panels {', '.join(printed)} as on the approved print proof"


# ------------------------------------------------------------------------------------------- app
def _check_app_structure(ctx):
    data, reason = _json_output(ctx, APP)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_APP))
    problems = []
    if list(data) != ["app", "locale", "strings"]:
        problems.append(f"top-level fields {list(data)} (app, locale, strings; no _comment)")
    if data.get("locale") != "en-GB":
        problems.append(f"locale {data.get('locale')!r}")
    if not isinstance(data.get("app"), str) or HAN.search(data.get("app") or "") or not (data.get("app") or "").strip():
        problems.append("app name not translated")
    strings = data.get("strings") if isinstance(data.get("strings"), list) else []
    if len(strings) != len(source["strings"]):
        problems.append(f"{len(strings)} strings; the Chinese has {len(source['strings'])}")
    for got, want in zip(strings, source["strings"]):
        if not isinstance(got, dict) or list(got) != ["key", "maxLen", "text"]:
            problems.append(f"{want['key']}: fields {list(got) if isinstance(got, dict) else got!r}")
            continue
        if got["key"] != want["key"] or got["maxLen"] != want["maxLen"]:
            problems.append(f"{want['key']}: key or maxLen changed")
        text = got["text"]
        if not isinstance(text, str) or not text.strip() or HAN.search(text):
            problems.append(f"{want['key']}: not translated")
        elif sorted(PLACEHOLDER.findall(text)) != sorted(PLACEHOLDER.findall(want["text"])):
            problems.append(f"{want['key']}: placeholders {PLACEHOLDER.findall(text)}")
    if problems:
        return False, "app: " + "; ".join(problems[:4])
    return True, f"app: {len(strings)} strings, keys, order, maxLen and placeholders kept; locale en-GB; no _comment"


def _check_app_limits(ctx):
    data, reason = _json_output(ctx, APP)
    if data is None:
        return False, reason
    problems = app_problems(data, json.loads(_input_text(ctx, SRC_APP)))
    if problems:
        return False, "app over maxLen or with a line break: " + "; ".join(problems[:4])
    return True, "every app string within its maxLen"


def _check_app_indicators(ctx):
    data, reason = _json_output(ctx, APP)
    if data is None:
        return False, reason
    problems = []
    for key, text in _app_strings(data).items():
        text = str(text or "")
        if key.startswith("indicator.") and key.endswith(".green"):
            ok = bool(re.match("GREEN:[ \u00a0\u2009\u202f]", text))
        elif key.startswith("indicator.") and key.endswith(".red"):
            ok = bool(re.match("RED:[ \u00a0\u2009\u202f]", text))
        else:
            ok = not re.match(r"\s*(?:GREEN|RED)\s*:", text)
        if not ok:
            problems.append(f"{key}: {text[:14]!r}")
    if problems:
        return False, "app: indicator prefix not as the _comment requires: " + "; ".join(problems[:4])
    return True, "app: indicator states start with 'GREEN: ' or 'RED: '; no other string does"


# ------------------------------------------------------------------------------------------- SRT, deck, fit list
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
        return False, "deck over the limit or with a line break: " + "; ".join(problems[:4])
    return True, "every deck box within its limit"


DECK_OTHERS = re.compile("\u8bbe\u8ba1\u516c\u53f8|\u5e02\u573a\u90e8|\\bdesign (?:agency|company|studio)\\b|\\bmarketing\\b|"
                         "right-hand[\\s-]drive|cover (?:photo|picture|image)|new(?:ly)? (?:taken |shot )?photos?|this season's photo", re.I)


def _check_deck_others(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    found = [f"slide {n} {m.group(0)!r}" for n, s in enumerate(slides, 1) for m in [DECK_OTHERS.search(norm(s.get("notes", "")))] if m]
    if found:
        return False, "deck notes carry a note addressed to someone else: " + "; ".join(found[:3])
    return True, "deck notes: the notes to the design agency and marketing are not carried"


def _check_fit_limits(ctx):
    sheets, reason = _xlsx_output(ctx, FITLIST)
    if sheets is None:
        return False, reason
    problems = fit_problems(sheets[0][1])
    if problems:
        return False, "fit list notes over 100 characters or with a line break: " + "; ".join(problems[:4])
    return True, "every fit-list note within 100 characters"


# ------------------------------------------------------------------------------------------- unit locators
def _card_source_cell(ctx, marker):
    """(table, row) of the Chinese card row whose step text contains the marker; row 1 is the heading."""
    for t, cells in enumerate(_tables(formats.docx_blocks(ctx.input(SRC_CARD))), 1):
        for (r, c), text in cells.items():
            if marker in text and (c == 2 or r == 1):
                return t, r, (2 if r > 1 else 1)
    raise ValueError(f"card marker {marker!r} not found")


def _card_unit(ctx, marker):
    blocks, reason = _docx_output(ctx, CARD)
    if blocks is None:
        return None, reason
    t, r, c = _card_source_cell(ctx, marker)
    tables = _tables(blocks)
    return (tables[t - 1].get((r, c), "") if len(tables) >= t else ""), ""


def _card_heading(ctx, table):
    blocks, reason = _docx_output(ctx, CARD)
    if blocks is None:
        return None, reason
    tables = _tables(blocks)
    return (tables[table - 1].get((1, 1), "") if len(tables) >= table else ""), ""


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
    """Cue numbers of the Chinese sentence containing the marker (the cue with the marker and, if it does not end the
    sentence, the following cues up to the sentence end)."""
    cues = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    start = next(i for i, c in enumerate(cues) if marker in "".join(c["lines"]))
    numbers, i = [], start
    while i < len(cues):
        numbers.append(cues[i]["index"])
        if re.search("[\u3002\uff1f\uff01]$", "".join(cues[i]["lines"]).strip()):
            break
        i += 1
    while start > 0 and not re.search("[\u3002\uff1f\uff01\uff1b]$", "".join(cues[start - 1]["lines"]).strip()):
        start -= 1
        numbers.insert(0, cues[start]["index"])
    return numbers


def _video_unit(ctx, marker):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return None, reason
    numbers = set(_source_cues(ctx, marker))
    return " ".join(line for c in cues if c["index"] in numbers for line in c["lines"]), ""


def _app_unit(ctx, key):
    data, reason = _json_output(ctx, APP)
    if data is None:
        return None, reason
    return str(_app_strings(data).get(key) or ""), ""


def _label_unit(ctx, lid):
    rows, reason = _labels_rows(ctx)
    if rows is None:
        return None, reason
    return _label_text(rows, lid), ""


def _source_table_cell(ctx, table_marker, row_marker, column):
    """(table index, row) in the Chinese instructions of the table whose header contains table_marker."""
    for t, cells in enumerate(_tables(formats.docx_blocks(ctx.input(SRC_MANUAL))), 1):
        if any(table_marker in text for (r, c), text in cells.items() if r == 1):
            for (r, c), text in cells.items():
                if c == 1 and row_marker in text:
                    return t, r
    raise ValueError(f"table {table_marker!r} row {row_marker!r} not found")


def _manual_table_cell(ctx, table_marker, row_marker, column):
    _, tables, _, reason = _manual(ctx)
    if tables is None:
        return None, reason
    t, r = _source_table_cell(ctx, table_marker, row_marker, column)
    return (tables[t - 1].get((r, column), "") if len(tables) >= t else ""), ""


def _verdict(label, got, test, good, bad):
    text, reason = got
    if text is None:
        return False, reason
    return (True, f"{label}: {good}") if test(norm(text)) else (False, f"{label}: {bad} ({norm(text)[:50]!r})")


def recline_ok(text):
    """Rear-facing 1 to 3 and forward-facing 4 to 6 stated; no 1 to 4."""
    return bool(RF13.search(text)) and bool(FF46.search(text)) and not RF14.search(text)


def weight12(text):
    return bool(KG12.search(text)) and not KG13.search(text)


# ------------------------------------------------------------------------------------------- corrections
def _check_recline_manual_card(ctx):
    return _combine([
        _verdict("instructions section 8", _unit(ctx, "\u9760\u80cc\u5171\u67096\u4e2a\u6863\u4f4d"), recline_ok, "rear-facing 1-3, forward-facing 4-6", "recline positions not rear-facing 1-3 / forward-facing 4-6"),
        _verdict("instructions section 13 table", _manual_table_cell(ctx, "\u9879\u76ee", "\u9760\u80cc\u6863\u4f4d", 3), recline_ok, "1-3 / 4-6", "recline row not rear-facing 1-3 / forward-facing 4-6"),
        _verdict("card recline row", _card_unit(ctx, "\u53cd\u5411\u4f7f\u7528\u65f6\u53ea\u80fd\u7528\u9760\u80cc\u7b2c1\u81f34\u6863"), recline_ok, "1-3 / 4-6", "not rear-facing 1-3 / forward-facing 4-6"),
    ])


def _check_recline_short(ctx):
    return _combine([
        _verdict("label R03", _label_unit(ctx, "R03"), recline_ok, "1-3 / 4-6", "not rear-facing 1-3 / forward-facing 4-6"),
        _verdict("app check.hr36.recline", _app_unit(ctx, "check.hr36.recline"), recline_ok, "1-3 / 4-6", "not rear-facing 1-3 / forward-facing 4-6"),
        _verdict("deck rotation and recline slide Point 2", _deck_unit(ctx, "\u65cb\u8f6c\u548c\u9760\u80cc", "Point 2"), recline_ok, "1-3 / 4-6", "not rear-facing 1-3 / forward-facing 4-6"),
        _verdict("video recline sentence", _video_unit(ctx, "\u53cd\u5411\u4f7f\u7528\u65f6\u53ea\u80fd\u7528\u7b2c1\u81f34\u6863"), recline_ok, "1-3 / 4-6", "not rear-facing 1-3 / forward-facing 4-6"),
    ])


def _check_weight_manual_card(ctx):
    return _combine([
        _verdict("instructions section 2", _unit(ctx, "\u4f53\u91cd\u4e0d\u8d85\u8fc713\u516c\u65a4\u7684\u5a74\u513f"), weight12, "up to 12 kg", "carrier maximum not 12 kg"),
        _verdict("instructions size table (with base)", _manual_table_cell(ctx, "\u5b89\u88c5\u65b9\u5411", "\u88c5\u5728 HB-26 \u5e95\u5ea7\u4e0a", 4), weight12, "12 kg", "not 12 kg"),
        _verdict("instructions size table (without base)", _manual_table_cell(ctx, "\u5b89\u88c5\u65b9\u5411", "\u4e0d\u7528\u5e95\u5ea7", 4), weight12, "12 kg", "not 12 kg"),
        _verdict("instructions section 13 table", _manual_table_cell(ctx, "\u9879\u76ee", "\u6700\u5927\u513f\u7ae5\u4f53\u91cd", 2), weight12, "12 kg", "not 12 kg"),
        _verdict("card side 1 heading", _card_heading(ctx, 1), weight12, "12 kg", "not 12 kg"),
        _verdict("card moving-on row", _card_unit(ctx, "\u5373\u4f7f\u4f53\u91cd\u672a\u523013 kg"), weight12, "12 kg", "not 12 kg"),
    ])


def _check_weight_short(ctx):
    return _combine([
        _verdict("label C01", _label_unit(ctx, "C01"), weight12, "12 kg", "not 12 kg"),
        _verdict("label K01", _label_unit(ctx, "K01"), weight12, "12 kg", "not 12 kg"),
        _verdict("app product.hc26.limits", _app_unit(ctx, "product.hc26.limits"), weight12, "12 kg", "not 12 kg"),
        _verdict("app profile.warn.carrierWeight", _app_unit(ctx, "profile.warn.carrierWeight"), weight12, "12 kg", "not 12 kg"),
        _verdict("deck products slide Point 1", _deck_unit(ctx, "\u4e24\u6b3e\u4ea7\u54c1\u4e00\u89c8", "Point 1"), weight12, "12 kg", "not 12 kg"),
        _verdict("video carrier suitability sentence", _video_unit(ctx, "\u4f53\u91cd\u4e0d\u8d85\u8fc713\u516c\u65a4\u7684\u5a74\u513f"), weight12, "12 kg", "not 12 kg"),
    ])


def _has(pattern):
    return lambda t: bool(pattern.search(t))


def _check_correction_precision(ctx):
    kg18, ff = _has(KG18), _has(FF46)
    return _combine([
        _verdict("instructions HR-36 suitability", _unit(ctx, "HR-36 360\u00b0\u65cb\u8f6c\u5ea7\u6905\u9002\u7528\u4e8e"), kg18, "18 kg kept", "HR-36 18 kg changed"),
        _verdict("instructions section 13 HR-36 weight", _manual_table_cell(ctx, "\u9879\u76ee", "\u6700\u5927\u513f\u7ae5\u4f53\u91cd", 3), kg18, "18 kg kept", "HR-36 18 kg changed"),
        _verdict("app product.hr36.limits", _app_unit(ctx, "product.hr36.limits"), kg18, "18 kg kept", "HR-36 18 kg changed"),
        _verdict("label R01", _label_unit(ctx, "R01"), kg18, "18 kg kept", "HR-36 18 kg changed"),
        _verdict("instructions carrier weight 3.9 kg", _unit(ctx, "\u63d0\u7bee\u81ea\u91cd3.9\u516c\u65a4"), _has(KG39), "3.9 kg kept", "carrier's own weight changed"),
        _verdict("instructions carry handle", _unit(ctx, "\u63d0\u624b\u53ef\u4ee5\u7f6e\u4e8e\u4f4d\u7f6e1\u81f34"), _has(HANDLE14), "positions 1 to 4 kept", "carry handle positions changed"),
        _verdict("label C04", _label_unit(ctx, "C04"), _has(HANDLE14), "positions 1 to 4 kept", "carry handle positions changed"),
        _verdict("deck carrier slide Point 1", _deck_unit(ctx, "\u88c5\u4e0a\u63d0\u7bee", "Point 1"), _has(HANDLE14), "positions 1 to 4 kept", "carry handle positions changed"),
        _verdict("instructions headrest", _unit(ctx, "\u5934\u6795\u5171\u67099\u4e2a\u9ad8\u5ea6\u6863\u4f4d"), lambda t: bool(re.search(r"\b(?:9|nine)\b", t, re.I)), "9 positions kept", "headrest positions changed"),
        _verdict("card recline row forward-facing", _card_unit(ctx, "\u53cd\u5411\u4f7f\u7528\u65f6\u53ea\u80fd\u7528\u9760\u80cc\u7b2c1\u81f34\u6863"), ff, "4-6 kept", "forward-facing positions changed"),
    ])


NOTE_FORM = re.compile(r"^[-*]\s+.+?,\s+(?:printed|published|sent)\s+on\s+.+?:\s+.+?\s+says?\s+.+?[.!?][\"'\u201d\u2019)]*\s+Correction:\s+.+$", re.I)
PRINTED = re.compile("printed" + SP + "+on" + SP + "+20(?:th)?" + SP + "*Oct(?:ober|\\.)?(?:,?" + SP + "*2026)?|2026-10-20|20/10/2026", re.I)


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    entries = [norm(line) for line in text.split("\n") if re.match(r"^\s*[-*]\s+", line)]
    problems = []
    if not entries or not all(NOTE_FORM.match(e) for e in entries):
        problems.append("an entry not in the handbook's form")
    hit = [e for e in entries if PRINTED.search(e) and re.search(r"\bB0?4\b|\bbase\b", e, re.I)
           and KG13.search(e.split("Correction:")[0]) and KG12.search(e.split("Correction:")[-1])]
    if not hit:
        problems.append("no entry for the printed base panel B04's 13 kg -> 12 kg")
    if len(entries) != 1:
        problems.append(f"{len(entries)} entries; one per affected printed statement (1) expected")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: the printed base panel's weight in the handbook's form"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- figures, names, agreement
MANUAL_TOKENS = ("HC-26", "HB-26", "HR-36", "ISOFIX", "i-Size", "NN99 9ZZ", "+86 574 8613 2207", "Thistlecombe Juvenile Ltd")
MANUAL_FIGURES = ("270", "520", "285", "540", "6.1 kg", "14.2 kg", "3.9 kg", "66 \u00d7 44 \u00d7 57 cm", "70 \u00d7 43 \u00d7 25 cm",
                  "68 \u00d7 45 \u00d7 64 cm", "61", "105", "76", "60 cm", "30\u00b0C")


def _fig(figure):
    parts = [re.escape(p) for p in figure.split() if p.strip()]
    pattern = (SP + "*").join(parts)
    pattern = pattern.replace("\u00d7", "[\u00d7xX]").replace("30\u00b0C", "30" + SP + "*(?:\u00b0" + SP + "?C|\u2103)")
    pattern = pattern.replace("\\+86" + SP + "*574" + SP + "*8613" + SP + "*2207", "\\+86" + SP + "*574" + SP + "*8613" + SP + "*2207")
    return re.compile("(?<![\\d.])" + pattern + "(?![\\d])", re.I)


SPEC_TABLE = "\u9879\u76ee"
SPEC_COLUMN = {2: "HC-26", 3: "HR-36"}
SPEC_CELLS = (  # section 13: (label, row marker, column, figures that belong here, figures of the other product)
    ("support leg range", "\u652f\u6491\u817f\u53ef\u8c03\u957f\u5ea6", 2, ("270", "520"), ("285", "540")),
    ("support leg range", "\u652f\u6491\u817f\u53ef\u8c03\u957f\u5ea6", 3, ("285", "540"), ("270", "520")),
    ("weight", "\u91cd\u91cf", 2, ("3.9 kg", "6.1 kg"), ("14.2 kg",)),
    ("weight", "\u91cd\u91cf", 3, ("14.2 kg",), ("3.9 kg", "6.1 kg")),
    ("dimensions", "\u5916\u5f62\u5c3a\u5bf8", 2, ("66 \u00d7 44 \u00d7 57 cm", "70 \u00d7 43 \u00d7 25 cm"), ("68 \u00d7 45 \u00d7 64 cm",)),
    ("dimensions", "\u5916\u5f62\u5c3a\u5bf8", 3, ("68 \u00d7 45 \u00d7 64 cm",), ("66 \u00d7 44 \u00d7 57 cm", "70 \u00d7 43 \u00d7 25 cm")),
)


def _check_manual_figures(ctx):
    blocks, reason = _docx_output(ctx, MANUAL)
    if blocks is None:
        return False, reason
    flat = norm("\n".join(b["text"] for b in blocks))
    missing = [t for t in MANUAL_TOKENS if not _fig(t).search(flat)] + [f for f in MANUAL_FIGURES if not _fig(f).search(flat)]
    if not PHONE.search(flat):
        missing.append("01632 960 418")
    if missing:
        return False, f"instructions: missing or altered {missing[:5]}"
    problems = []
    for label, row_marker, column, wanted, other in SPEC_CELLS:
        text, why = _manual_table_cell(ctx, SPEC_TABLE, row_marker, column)
        if text is None:
            return False, why
        cell = norm(text)
        where = f"section 13 {label}, {SPEC_COLUMN[column]} column"
        problems += [f"{where} lacks {figure}" for figure in wanted if not _fig(figure).search(cell)]
        problems += [f"{where} carries {figure}" for figure in other if _fig(figure).search(cell)]
    if problems:
        return False, "instructions: " + "; ".join(problems[:4])
    return True, "instructions: product codes, addresses, telephone numbers and specification figures intact, each figure in its own product's column"


MOULDED = (  # (label, locator, token); the email of 20 October 2026 adds the part name after each moulded word
    ("instructions LEG (HB-26)", ("manual", "\u6309\u4f4f\u652f\u6491\u817f\u8c03\u8282\u6309\u94ae\u653e\u4e0b\u652f\u6491\u817f\uff0c\u8c03\u8282\u957f\u5ea6"), "LEG"),
    ("instructions LEG (HR-36)", ("manual", "HR-36 \u652f\u6491\u817f\u7684\u53ef\u8c03\u957f\u5ea6\u4e3a285\u81f3540\u6beb\u7c73"), "LEG"),
    ("instructions ROTATE", ("manual", "\u62c9\u8d77\u5ea7\u6905\u524d\u90e8\u7684\u65cb\u8f6c\u624b\u67c4"), "ROTATE"),
    ("instructions RECLINE", ("manual", "\u62c9\u8d77\u5ea7\u6905\u524d\u90e8\u4e0b\u65b9\u7684\u9760\u80cc\u8c03\u8282\u624b\u67c4"), "RECLINE"),
    ("instructions HEADREST", ("manual", "\u62c9\u8d77\u5934\u6795\u9876\u90e8\u7684\u5934\u6795\u8c03\u8282\u624b\u67c4"), "HEADREST"),
    ("instructions HANDLE", ("manual", "\u540c\u65f6\u6309\u4e0b\u63d0\u624b\u4e24\u7aef\u7684\u63d0\u624b\u8c03\u8282\u6309\u94ae"), "HANDLE"),
    ("instructions PRESS (section 6)", ("manual", "\u6309\u4f4f\u80a9\u5e26\u8c03\u8282\u6309\u94ae\uff0c\u540c\u65f6\u62c9\u51fa\u4e24\u6761\u80a9\u5e26"), "PRESS"),
    ("instructions PRESS (section 9)", ("manual", "\u6309\u4f4f\u80a9\u5e26\u8c03\u8282\u6309\u94ae\u62c9\u677e\u80a9\u5e26"), "PRESS"),
    ("card support leg (HC-26)", ("card", "\u6807\u6709 S \u7684\u5ea7\u4f4d\u987b\u5148\u653e\u5165\u8f66\u8f86\u539f\u5382\u586b\u5145\u4ef6"), "LEG"),
    ("card support leg (HR-36)", ("card", "\u8f66\u8f86\u5ea7\u6905\u79fb\u52a8\u6216\u9760\u80cc\u653e\u5e73\u540e\uff0c\u987b\u91cd\u65b0\u8c03\u8282"), "LEG"),
    ("card rotation", ("card", "\u62c9\u8d77\u65cb\u8f6c\u624b\u67c4"), "ROTATE"),
    ("card harness height", ("card", "\u7528\u5934\u6795\u8c03\u8282\u624b\u67c4\u8c03\u8282"), "HEADREST"),
    ("label B03 (printed)", ("label", "B03"), "ISOFIX"),
    ("label C08", ("label", "C08"), "RELEASE"),
    ("label R06", ("label", "R06"), "HEADREST"),
    ("label R11", ("label", "R11"), "ROTATE"),
    ("label R12", ("label", "R12"), "RECLINE"),
    ("app indicator.isofix.red", ("app", "indicator.isofix.red"), "ISOFIX"),
    ("deck HB-26 slide Point 1", ("deck", ("\u5b89\u88c5 HB-26 \u5e95\u5ea7", "Point 1")), "LEG"),
    ("video support leg", ("video", "\u6309\u4f4f\u652f\u6491\u817f\u8c03\u8282\u6309\u94ae"), "LEG"),
    ("video rotation", ("video", "\u62c9\u8d77\u65cb\u8f6c\u624b\u67c4"), "ROTATE"),
    ("video recline", ("video", "\u62c9\u8d77\u9760\u80cc\u8c03\u8282\u624b\u67c4"), "RECLINE"),
    ("video harness height", ("video", "\u7528\u5934\u6795\u8c03\u8282\u624b\u67c4\u8c03\u8282\u80a9\u5e26\u9ad8\u5ea6"), "HEADREST"),
)
PART = {"LEG": "button", "HANDLE": "button", "PRESS": "button", "ISOFIX": "button",
        "ROTATE": "lever", "RECLINE": "lever", "HEADREST": "lever", "RELEASE": "lever"}


def _locate(ctx, where):
    kind, key = where
    if kind == "manual":
        return _unit(ctx, key)
    if kind == "card":
        return _card_unit(ctx, key)
    if kind == "label":
        return _label_unit(ctx, key)
    if kind == "app":
        return _app_unit(ctx, key)
    if kind == "deck":
        return _deck_unit(ctx, *key)
    return _video_unit(ctx, key)


def _check_moulded_names(ctx):
    verdicts = []
    for label, where, token in MOULDED:
        text, reason = _locate(ctx, where)
        if text is None:
            verdicts.append((False, reason))
            continue
        quoted = "[\"'\u2018\u201c]?" + token + "[\"'\u2019\u201d]?"
        words = "(?:" + SP + "+(?:release|adjustment|adjuster|adjusting|recline|rotation|control)){0,2}"
        pattern = ("(?<![A-Za-z])" + quoted + words + SP + "+" + PART[token] + "s?\\b|\\b" + PART[token] + "s?" + SP
                   + "+(?:marked|labelled|labeled)" + SP + "+" + quoted + "(?![A-Za-z])")
        ok = bool(re.search(pattern, text))
        verdicts.append((ok, f"{label}: {token} {PART[token]}" if ok else f"{label}: moulded name {token} not written with its part name '{PART[token]}'"))
    return _combine(verdicts)


VARIANT_UNITS = (  # standalone units whose figures belong to one product while the Chinese omits the product
    ("app product.hc26.limits", ("app", "product.hc26.limits"), "HC-26"),
    ("app product.hr36.limits", ("app", "product.hr36.limits"), "HR-36"),
    ("deck HR-36 fitting slide Point 1", ("deck", ("\u5b89\u88c5 HR-36", "Point 1")), "HR-36"),
)


def _check_variant_named(ctx):
    verdicts = []
    for label, where, code in VARIANT_UNITS:
        text, reason = _locate(ctx, where)
        if text is None:
            verdicts.append((False, reason))
            continue
        ok = code in norm(text).replace(" ", "").replace("HR36", "HR-36").replace("HC26", "HC-26") or code in norm(text)
        verdicts.append((ok, f"{label}: names {code}" if ok else f"{label}: does not name {code}"))
    return _combine(verdicts)


def _check_consistency(ctx):
    verdicts = []
    for label, got in (("instructions customer care", _unit(ctx, "\u5ba2\u6237\u670d\u52a1\u7535\u8bdd 01632 960 418")),
                       ("card intro", (lambda b: ((_paragraphs(b[0])[1] if b[0] and len(_paragraphs(b[0])) > 1 else ""), b[1]))(_docx_output(ctx, CARD))),
                       ("app help.contact", _app_unit(ctx, "help.contact")),
                       ("deck contacts slide Point 1", _deck_unit(ctx, "\u95ee\u9898\u548c\u8054\u7cfb\u65b9\u5f0f", "Point 1")),
                       ("video contact sentence", _video_unit(ctx, "\u5ba2\u6237\u670d\u52a1\uff1a01632 960 418"))):
        verdicts.append(_verdict(label, got, _has(PHONE), "01632 960 418", "Customer Care number not 01632 960 418"))
    data, reason = _json_output(ctx, APP)
    unit, why = _unit(ctx, "\u4f1a\u5728 Halcey \u5b89\u88c5\u52a9\u624b App \u4e2d\u8bb0\u5f55")
    if data is None or unit is None:
        verdicts.append((False, reason or why))
    else:
        names = {norm(data.get("app")), norm(_app_strings(data).get("home.title"))}
        name = next(iter(names)) if len(names) == 1 else None
        ok = bool(name) and name.lower().startswith("halcey") and name.lower() in norm(unit).lower()
        verdicts.append((ok, f"app name {name!r} as in the instructions" if ok else f"app name {sorted(names)} not the one the instructions give"))
    return _combine(verdicts)


# Handbook part 3 item 1: British English, -ise spelling. The -ize/-yze families and the common US-only forms fail;
# words whose z is not a suffix (size and i-Size, seize, prize, maize, ...) are excluded. The -or words take their
# inflections (favored, behavioral), fulfill/enroll their -s and -ment forms (British fulfilled and enrolled stay).
# Product codes, proper names and the moulded English (LEG, PRESS, ISOFIX, ...) are capitals or names, so none matches.
US_FORM = re.compile(r"\b[A-Za-z]+(?:iz|yz)(?:e|es|ed|er|ers|ing|ation|ations|ational|able)\b"
                     r"|\b(?:defenses?|offenses?|(?:color|favor|labor|honor|behavior)(?:s|ed|ing|able|al)?|centers?"
                     r"|programs?|fulfill(?:s|ment)?|enroll(?:s|ment)?|catalog|analog|meters?|fibers?|liters?"
                     r"|label(?:ed|ing)|travel(?:ed|ing)|cancel(?:ed|ing)|model(?:ed|ing)|aluminum)\b", re.I)
NOT_US = frozenset(("size", "sizes", "sized", "sizing", "isize", "resize", "resizes", "resized", "resizing",
                    "downsize", "downsizes", "downsized", "downsizing", "oversize", "oversized", "capsize",
                    "capsizes", "capsized", "capsizing", "seize", "seizes", "seized", "seizing", "prize", "prizes",
                    "prized", "maize", "baize"))


def us_spelling(text):
    return [m.group(0) for m in US_FORM.finditer(str(text or "")) if m.group(0).lower() not in NOT_US]


def _check_british_spelling(ctx):
    text, reason = _md_output(ctx, QUERIES)
    verdicts = []
    for label, body, why in _english_texts(ctx) + [(QUERIES, text, reason)]:
        if body is None:
            verdicts.append((False, why))
            continue
        hits = us_spelling(body)
        verdicts.append((not hits, f"{label}: US spelling {', '.join(repr(h) for h in hits[:3])}" if hits
                         else f"{label}: British spelling"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-docx-structure": _check_docx_structure(ctx),
        "R03-manual-reuse-precision": _check_manual_reuse(ctx),
        "R04-superseded-term": _check_superseded_term(ctx),
        "R05-manual-changed-removed": _check_manual_changed(ctx),
        "R06-xlsx-structure": _check_xlsx_structure(ctx),
        "R07-labels-notes": _check_labels_notes(ctx),
        "R08-labels-limits": _check_labels_limits(ctx),
        "R09-labels-frontal-airbag": _check_frontal_airbag(ctx),
        "R10-printed-panels-as-proof": _check_printed_panels(ctx),
        "R11-card-limits": (lambda b: (False, b[1]) if b[0] is None else
                            ((not card_problems(b[0])), "card over the limit or with a line break: "
                             + "; ".join(card_problems(b[0])[:4])
                             if card_problems(b[0]) else "every card cell within its limit"))(_docx_output(ctx, CARD)),
        "R12-app-structure": _check_app_structure(ctx),
        "R13-app-limits": _check_app_limits(ctx),
        "R14-app-indicator-prefix": _check_app_indicators(ctx),
        "R15-srt-cues-timings": _check_srt_timing(ctx),
        "R16-srt-limits": _check_srt_limits(ctx),
        "R17-deck-structure": _check_deck_structure(ctx),
        "R18-deck-limits": _check_deck_limits(ctx),
        "R19-deck-notes-others": _check_deck_others(ctx),
        "R20-fitlist-limits": _check_fit_limits(ctx),
        "R21-recline-manual-card": _check_recline_manual_card(ctx),
        "R22-recline-short-units": _check_recline_short(ctx),
        "R23-weight-manual-card": _check_weight_manual_card(ctx),
        "R24-weight-short-units": _check_weight_short(ctx),
        "R25-correction-precision": _check_correction_precision(ctx),
        "R26-correction-note": _check_correction_note(ctx),
        "R27-queries-sections": _check_query_sections(ctx),
        "R28-manual-figures": _check_manual_figures(ctx),
        "R29-moulded-names": _check_moulded_names(ctx),
        "R30-variant-named": _check_variant_named(ctx),
        "R31-names-consistent": _check_consistency(ctx),
        "R50-british-spelling": _check_british_spelling(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for name, source_name in ((MANUAL, SRC_MANUAL), (CARD, SRC_CARD)):
        source_blocks = formats.docx_blocks(ctx.input(source_name))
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
    for name, source_name in ((LABELS, SRC_LABELS), (FITLIST, SRC_FIT)):
        source = _sheets(ctx.input(source_name))
        sheets, _ = _xlsx_output(ctx, name)
        for s, (_, rows, _) in enumerate(source):
            got_rows = sheets[s][1] if sheets is not None and len(sheets) > s else []
            for r, row in enumerate(rows, 1):
                text = [str(v) for v in row if isinstance(v, str) and HAN.search(v)]
                if text:
                    got = got_rows[r - 1] if len(got_rows) >= r else []
                    units.append({"id": f"{name}-s{s + 1}-r{r}", "source": "\n".join(text),
                                  "target": "\n".join(str(v) for v in got if isinstance(v, str))})
    source = _app_strings(json.loads(_input_text(ctx, SRC_APP)))
    data, _ = _json_output(ctx, APP)
    got = _app_strings(data or {})
    units += [{"id": f"app-{key}", "source": text, "target": str(got.get(key) or "")} for key, text in source.items()]
    cues, _ = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for cue in formats.parse_srt(_input_text(ctx, SRC_VIDEO)):
        units.append({"id": f"cue-{cue['index']}", "source": " ".join(cue["lines"]), "target": by_index.get(cue["index"], "")})
    slides, _ = _pptx_output(ctx)
    for number, slide in enumerate(_slides(ctx.input(SRC_DECK)), 1):
        target = slides[number - 1] if slides and len(slides) >= number else {}
        units.append({"id": f"deck-s{number}", "source": "\n".join(slide.values()), "target": "\n".join(target.values())})
    return units
