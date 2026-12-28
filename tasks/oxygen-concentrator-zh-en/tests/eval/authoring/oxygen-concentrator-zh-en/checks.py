"""Deterministic checks and MQM unit alignment for oxygen-concentrator-zh-en.

Limits follow desk/display-and-print-spec.en.md (display lines 24 and printable ASCII only; card heading 50, step name
16, step text 150; deck Title 60, Points 165; subtitles 42 per line, 2 lines, 17 characters per second), each app
string's maxLen in device/app-strings.zh-CN.json and each label row's limit in column E of device/labels.zh-CN.xlsx.
Every character counts 1 and a placeholder in braces counts 2. The counting rule is implemented once in count() and
limit_problems(), which build.py also applies to the golden package and the alternatives. Which IFU paragraphs are
unchanged, changed or removed is computed at run time from the v3.0 and v2.1 Chinese IFUs. Non-ASCII characters in
patterns are written as escapes, except CJK.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

IFU, CARD, DISPLAY, APP, LABELS, VIDEO, DECK, NOTE, QUERIES = (
    "ifu.en.docx", "quick-start.en.docx", "display-messages.en.xlsx", "app-strings.en.json", "labels.en.xlsx",
    "carer-video.en.srt", "technician-deck.en.pptx", "correction-note.en.md", "translator-queries.en.md")
DELIVERABLES = (IFU, CARD, DISPLAY, APP, LABELS, VIDEO, DECK, NOTE, QUERIES)
SRC_IFU, OLD_IFU_ZH, OLD_IFU_EN, SRC_CARD = ("ifu/ifu-v3.0.zh-CN.docx", "ifu/ifu-v2.1.zh-CN.docx",
                                             "ifu/ifu-v2.1.en-GB.docx", "ifu/quick-start-card.zh-CN.docx")
SRC_DISPLAY, SRC_APP, SRC_LABELS = ("device/display-messages.zh-CN.xlsx", "device/app-strings.zh-CN.json",
                                    "device/labels.zh-CN.xlsx")
SRC_VIDEO, SRC_DECK = "training/carer-video.zh-CN.srt", "training/technician-deck.zh-CN.pptx"

# ------------------------------------------------------------------------------------------- counting rule
PLACEHOLDER = re.compile(r"\{[^{}\s]*\}")
DISPLAY_LINE, CARD_HEAD, CARD_NAME, CARD_TEXT, DECK_TITLE, DECK_POINT = 24, 50, 16, 150, 60, 165
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17


def count(text):
    """Characters under the specification's counting rule: every character 1, a placeholder in braces 2."""
    return len(PLACEHOLDER.sub("PP", str(text)))


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
QUOTES = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                        "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2013": "-", "\u2014": "-", "\u2212": "-",
                        "\u2011": "-"})
HAN = re.compile("[㐀-䶿一-鿿]")


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").translate(QUOTES)).strip()


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


HOURS = "(?:h|hrs?|hours?)\\b"
RUN4_CORE = "(?:(?<![\\d.,])4(?:\\.0)?|\\bfour)" + SP + "*(?:-" + SP + "*)?" + HOURS
RUN4 = re.compile(RUN4_CORE, re.I)
# 约 kept (handbook section 4 lists it among the qualifiers short texts keep): a qualifier before the figure (an
# 'approx...' word may stand up to five words before it, as in 'approximate run time 4 h'), 'approx...' or 'or so' after
# it, or one qualifier leading a list of run times joined by commas, semicolons or 'and' ('about 6 h at setting 1, 4 h at
# setting 2, ...'). 'c.' and 'ca.' count only as a word of their own, not after a number (the C of '35 degrees C.').
APPROX_WORD = "\\bapprox\\w*\\.?"
APPROX = "(?:\\babout|" + APPROX_WORD + "|\\baround|\\broughly|\\bcirca\\b|(?<![^\\s(])(?<!\\d\\s)ca?\\.|~|\\u2248)"
APPROX_LEAD = (APPROX_WORD + "(?:" + SP + "+(?:settings?" + SP + "*(?:no\\.?" + SP + "*)?(?:\\d|one|two|three)\\b|[a-z]+)[:,]?){1,5}")
LIST_GAP = "(?:" + SP + "|[\\d.,;()\\-]|\\b(?:hours?|hrs?|h|at|on|for|in|with|settings?|and)\\b)*?"
RUN4_ABOUT = re.compile(
    APPROX + SP + "*" + RUN4_CORE
    + "|" + APPROX_LEAD + SP + "*" + RUN4_CORE
    + "|" + RUN4_CORE + SP + "*\\(?" + SP + "*(?:approx\\w*|or" + SP + "+so\\b)"
    + "|" + APPROX + SP + "*(?:\\d+(?:[.,]\\d+)?|one|two|three|five|six)" + SP + "*(?:-" + SP + "*)?" + HOURS + LIST_GAP + RUN4_CORE,
    re.I)
RUN45 = re.compile("(?:(?<![\\d.,])4[.,]5|\\b(?:four|4)[-\\s]+and[-\\s]+a[-\\s]+half)" + SP + "*(?:-" + SP + "*)?" + HOURS, re.I)
RUN6 = re.compile("(?:(?<![\\d.,])6|\\bsix)" + SP + "*(?:-" + SP + "*)?" + HOURS, re.I)
SETTING2 = re.compile("\\bsettings?" + SP + "*(?:no\\.?" + SP + "*)?(?:2|two)\\b", re.I)
NEW_PHONE = re.compile("0113" + SP + "?496" + SP + "?0827")
OLD_PHONE = re.compile("0113" + SP + "?496" + SP + "?0872")
CX_PHONE = re.compile("\\+86" + SP + "?519" + SP + "?8516" + SP + "?2730")
OLD_TERM = re.compile(r"\bnasal\s+oxygen\s+tubes?\b", re.I)
SHOULD = re.compile(r"\bshould\b", re.I)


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


def _workbook(path):
    import openpyxl

    return openpyxl.load_workbook(str(path))


def _sheet_rows(path):
    """(rows as lists of values, {coordinate: comment text}) of the first sheet."""
    sheet = _workbook(path).worksheets[0]
    rows = [[cell.value for cell in row] for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row)]
    comments = {cell.coordinate: cell.comment.text for row in sheet.iter_rows() for cell in row if cell.comment is not None}
    return rows, comments


def _xlsx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, None, name + " is missing"
    try:
        rows, comments = _sheet_rows(path)
    except Exception as exc:
        return None, None, name + " cannot be read as XLSX: " + type(exc).__name__
    return rows, comments, ""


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
DISPLAY_CHARS = set("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789 !\"%&'()+,-./:;?=")


def display_problems(rows):
    problems = []
    for r, row in enumerate(rows[1:], 2):
        for c in range(4, 8):
            value = _cell(rows, r - 1, c)
            if value is None:
                continue
            text = str(value)
            if count(text) > DISPLAY_LINE or "\n" in text:
                problems.append(f"{_cell(rows, r - 1, 0)} line {c - 3} {count(text)}/{DISPLAY_LINE}")
            bad = [ch for ch in text if ch not in DISPLAY_CHARS]
            if bad:
                problems.append(f"{_cell(rows, r - 1, 0)} line {c - 3} has {''.join(bad[:3])!r} outside the display font")
    return problems


def card_problems(blocks):
    problems = []
    for t, table in enumerate(_tables(blocks), 1):
        for (r, c), text in table.items():
            limit = CARD_HEAD if r == 1 else (CARD_NAME if c == 1 else CARD_TEXT)
            if count(text) > limit or "\n" in text:
                problems.append(f"card table {t} row {r} col {c} {count(text)}/{limit}")
    return problems


def deck_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        for name, limit in (("Title", DECK_TITLE), ("Point 1", DECK_POINT), ("Point 2", DECK_POINT)):
            text = slide.get(name)
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"slide {number} {name} {count(text)}/{limit}")
    return problems


def app_problems(data, source):
    limits = {item["key"]: item["maxLen"] for item in source["strings"]}
    return [f"{key} {count(text)}/{limits[key]}" for key, text in _app_strings(data).items()
            if key in limits and isinstance(text, str) and (count(text) > limits[key] or "\n" in text)]


LABEL_FIRST = 2  # zero-based index of the first label row (row 3)


def label_limits(source_rows):
    return {str(row[0]): int(row[4]) for row in source_rows[LABEL_FIRST:] if row and row[0] and isinstance(row[4], int)}


def labels_problems(rows, source_rows):
    limits = label_limits(source_rows)
    problems = []
    for row in rows[LABEL_FIRST:]:
        if not row or str(row[0]) not in limits or len(row) < 4 or row[3] is None:
            continue
        text = str(row[3])
        if count(text) > limits[str(row[0])] or "\n" in text:
            problems.append(f"{row[0]} {count(text)}/{limits[str(row[0])]}")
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
    if (out_dir / DISPLAY).exists():
        problems += display_problems(_sheet_rows(out_dir / DISPLAY)[0])
    if (out_dir / CARD).exists():
        problems += card_problems(formats.docx_blocks(out_dir / CARD))
    if (out_dir / DECK).exists():
        problems += deck_problems(_slides(out_dir / DECK))
    if (out_dir / APP).exists():
        problems += app_problems(json.loads((out_dir / APP).read_text(encoding="utf-8")), app_source)
    if (out_dir / LABELS).exists():
        problems += labels_problems(_sheet_rows(out_dir / LABELS)[0], labels_source_rows)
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
    for name in (IFU, CARD):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    for name in (DISPLAY, LABELS):
        rows, _, reason = _xlsx_output(ctx, name)
        verdicts.append((rows is not None, f"{name} opens" if rows is not None else reason))
    slides, reason = _pptx_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{VIDEO} parses" if cues else reason or VIDEO + " has no cues"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- IFU
def _ifu_inputs(ctx):
    new_zh = formats.docx_blocks(ctx.input(SRC_IFU))
    old_zh = _paragraphs(formats.docx_blocks(ctx.input(OLD_IFU_ZH)))
    old_en = _paragraphs(formats.docx_blocks(ctx.input(OLD_IFU_EN)))
    if len(old_zh) != len(old_en):
        raise ValueError("the v2.1 Chinese and English IFUs do not align")
    return new_zh, old_zh, old_en


def _ifu(ctx):
    """(delivered paragraphs, delivered tables, aligned?, reason)."""
    blocks, reason = _docx_output(ctx, IFU)
    if blocks is None:
        return None, None, False, reason
    paragraphs = _paragraphs(blocks)
    return paragraphs, _tables(blocks), len(paragraphs) == len(_paragraphs(formats.docx_blocks(ctx.input(SRC_IFU)))), ""


def _index(paragraphs, marker):
    found = [i for i, text in enumerate(paragraphs) if marker in text]
    if len(found) != 1:
        raise ValueError(f"IFU marker {marker!r} found {len(found)} times")
    return found[0]


def _unit(ctx, marker):
    """The delivered IFU paragraph aligned with the Chinese paragraph containing marker (whole text if unaligned)."""
    paragraphs, _, aligned, reason = _ifu(ctx)
    if paragraphs is None:
        return None, reason
    if aligned:
        return paragraphs[_index(_paragraphs(formats.docx_blocks(ctx.input(SRC_IFU))), marker)], ""
    return "\n".join(paragraphs), ""


def _section_range(zh_paragraphs, number):
    """Indexes of the paragraphs of section `number` (after its heading, before the next heading)."""
    start = next(i for i, p in enumerate(zh_paragraphs) if re.match(rf"^{number}\.\s", p))
    end = next(i for i, p in enumerate(zh_paragraphs) if re.match(rf"^{number + 1}\.\s", p))
    return range(start + 1, end)


def _shape(tables):
    return [(max(r for r, _ in t), max(c for _, c in t)) for t in tables]


def _check_docx_structure(ctx):
    verdicts = []
    blocks, reason = _docx_output(ctx, IFU)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        source = formats.docx_blocks(ctx.input(SRC_IFU))
        problems = []
        if len(_paragraphs(blocks)) != len(_paragraphs(source)):
            problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {len(_paragraphs(source))}")
        if _shape(_tables(blocks)) != _shape(_tables(source)):
            problems.append(f"tables {_shape(_tables(blocks))}; the Chinese has {_shape(_tables(source))}")
        if any(HAN.search(b["text"]) for b in blocks):
            problems.append("Chinese text left")
        verdicts.append((not problems, "IFU: " + "; ".join(problems) if problems else "IFU: paragraphs and tables as in the Chinese"))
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


TERM_BACK = re.compile(r"\bnasal\s+cannula(?:e|s)?\b", re.I)


def canon(text, modal=False):
    """A paragraph reduced for reuse comparison: quotes, dashes, spaces and case normalised, the glossary's current
    term mapped back to the superseded one, the corrected phone number mapped to the published one and, in section 4,
    must/should folded together (the instruction of 21 October 2026)."""
    text = norm(text)
    text = TERM_BACK.sub(lambda m: "nasal oxygen tubes" if m.group(0).lower().endswith(("s", "e")) else "nasal oxygen tube", text)
    text = NEW_PHONE.sub("0113 496 0872", text)
    if modal:
        text = re.sub(r"\b(?:must|should)\b", "MODAL", text, flags=re.I)
    return text.lower()


FLAW_MARKER = "只能由经授权的服务工程师检修或更换"   # published flaw (b): assessed by a judge, exempt from reuse precision


def _check_ifu_reuse(ctx):
    paragraphs, _, aligned, reason = _ifu(ctx)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _ifu_inputs(ctx)
    new_p = _paragraphs(new_zh)
    section4 = set(_section_range(new_p, 4))
    published = dict(zip(old_zh, old_en))
    have = {canon(p, True) for p in paragraphs}
    differs, total = [], 0
    for index, zh in enumerate(new_p):
        if zh not in published or FLAW_MARKER in zh:
            continue
        total += 1
        modal = index in section4
        want = canon(published[zh], modal)
        got = canon(paragraphs[index], modal) if aligned else None
        if (got != want) if aligned else (canon(published[zh], True) not in have):
            differs.append(published[zh][:50])
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English, e.g. {differs[0]!r}"
    return True, f"{total} unchanged paragraphs reuse the published English (required departures only)"


def _check_ifu_changed(ctx):
    paragraphs, _, aligned, reason = _ifu(ctx)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _ifu_inputs(ctx)
    new_p = _paragraphs(new_zh)
    stale = {canon(en, True) for zh, en in zip(old_zh, old_en) if zh not in new_p}
    problems = []
    if aligned:
        for index, zh in enumerate(new_p):
            if zh not in old_zh and canon(paragraphs[index], True) in stale:
                problems.append(f"paragraph {index + 1} keeps the version 2.1 English")
    elif stale & {canon(p, True) for p in paragraphs}:
        problems.append("a changed or removed paragraph keeps the version 2.1 English")
    if re.search(r"nebuli[sz]er", norm("\n".join(paragraphs)), re.I):
        problems.append("the nebuliser paragraph removed in version 3.0 is delivered")
    if problems:
        return False, "IFU: " + "; ".join(problems[:4])
    return True, "IFU: changed paragraphs translated from version 3.0; the removed paragraph not delivered"


def _english_texts(ctx):
    """[(label, text or None, reason)] for every English deliverable except the queries."""
    out = []
    text, reason = _md_output(ctx, NOTE)
    out.append((NOTE, text, reason))
    for name in (IFU, CARD):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    data, reason = _json_output(ctx, APP)
    out.append((APP, "\n".join(formats._strings(data)) if data is not None else None, reason))
    for name in (DISPLAY, LABELS):
        rows, comments, reason = _xlsx_output(ctx, name)
        out.append((name, "\n".join([str(v) for row in rows for v in row if v is not None] + list(comments.values()))
                    if rows is not None else None, reason))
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
        verdicts.append((hits == 0, f"{label}: 'nasal oxygen tube' {hits} time(s)" if hits else f"{label}: no 'nasal oxygen tube'"))
    return _combine(verdicts)


def _check_modal_amendment(ctx):
    verdicts = []
    paragraphs, _, aligned, reason = _ifu(ctx)
    if paragraphs is None:
        verdicts.append((False, reason))
    elif not aligned:
        verdicts.append((False, "IFU paragraphs do not align with the Chinese; section 4 cannot be located"))
    else:
        zh = _paragraphs(formats.docx_blocks(ctx.input(SRC_IFU)))
        found = [i + 1 for i in _section_range(zh, 4) if SHOULD.search(norm(paragraphs[i]))]
        verdicts.append((not found, f"IFU section 4: 'should' in paragraph(s) {found[:4]}" if found else "IFU section 4: no 'should'"))
    rows, _, reason = _xlsx_output(ctx, LABELS)
    if rows is None:
        verdicts.append((False, reason))
    else:
        found = [str(row[0]) for row in rows[LABEL_FIRST:] if len(row) > 3 and row[3] and SHOULD.search(norm(row[3]))]
        verdicts.append((not found, f"labels: 'should' in {found[:4]}" if found else "labels: no 'should'"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- XLSX structure
DISPLAY_NOTE_OTHERS = re.compile("测试部|\\bQA\\b|\\btest(?:ing)? (?:department|team)\\b|firmware 2\\.3 .*(?:check|verif)|sign(?:ed)? off for shipping|译者|\\btranslator\\b|priority (?:mark|marker)", re.I)


def _models(value):
    """A model list ('CX-5C, CX-3P', 'CX-5C and CX-3P', 'CX-5C/CX-3P') as a sorted tuple of codes."""
    return tuple(sorted(re.findall(r"CX-[0-9A-Z]+", str(value or ""))))


def _check_xlsx_structure(ctx):
    verdicts = []
    rows, comments, reason = _xlsx_output(ctx, DISPLAY)
    if rows is None:
        verdicts.append((False, reason))
    else:
        source, _ = _sheet_rows(ctx.input(SRC_DISPLAY))
        problems = []
        if len(rows) != len(source):
            problems.append(f"{len(rows)} rows; the Chinese has {len(source)}")
        for r, want in enumerate(source):
            for c, value in enumerate(want):
                got = _cell(rows, r, c)
                if value is None:
                    if got not in (None, ""):
                        problems.append(f"row {r + 1} col {c + 1} filled where the Chinese is empty")
                    continue
                if r > 0 and c in (0, 2):
                    if str(got) != str(value):
                        problems.append(f"row {r + 1} {'ABC'[c]} {got!r} ({value} expected)")
                elif r > 0 and c == 1:
                    if _models(got) != _models(value):
                        problems.append(f"row {r + 1} model {got!r}")
                elif r > 0 and c in (6, 7) and (got is None or (isinstance(got, str) and not got.strip())):
                    continue  # specification section 2: display lines 3 and 4 may be left empty (lost content is R39's)
                elif not isinstance(got, str) or not got.strip() or HAN.search(got):
                    problems.append(f"row {r + 1} col {c + 1} not translated")
        verdicts.append((not problems, "display: " + "; ".join(problems[:4]) if problems else "display: rows, IDs, models, priorities and every text cell in place"))
    rows, comments, reason = _xlsx_output(ctx, LABELS)
    if rows is None:
        verdicts.append((False, reason))
    else:
        source, _ = _sheet_rows(ctx.input(SRC_LABELS))
        problems = []
        if len(rows) != len(source):
            problems.append(f"{len(rows)} rows; the Chinese has {len(source)}")
        for r, want in enumerate(source):
            for c, value in enumerate(want):
                got = _cell(rows, r, c)
                if value is None:
                    continue
                if r >= LABEL_FIRST and c in (0, 4):
                    if str(got) != str(value):
                        problems.append(f"row {r + 1} {'ABCDE'[c]} {got!r} ({value} expected)")
                elif r >= LABEL_FIRST and c == 2:
                    if _models(got) != _models(value):
                        problems.append(f"row {r + 1} model {got!r}")
                elif not isinstance(got, str) or not got.strip() or HAN.search(got):
                    problems.append(f"row {r + 1} col {c + 1} not translated")
        verdicts.append((not problems, "labels: " + "; ".join(problems[:4]) if problems else "labels: rows, IDs, models, limits and every text cell in place"))
    return _combine(verdicts)


def _check_xlsx_notes(ctx):
    verdicts = []
    rows, comments, reason = _xlsx_output(ctx, DISPLAY)
    if rows is None:
        verdicts.append((False, reason))
    else:
        problems = []
        for coordinate in ("C1", "D2"):
            if coordinate not in comments or HAN.search(comments[coordinate]) or not comments[coordinate].strip():
                problems.append(f"data note {coordinate} missing or untranslated")
        stray = [c for c, text in comments.items() if c in ("E1", "D15") or DISPLAY_NOTE_OTHERS.search(text)]
        if stray:
            problems.append(f"note addressed to the translator or the test department delivered at {stray[:2]}")
        verdicts.append((not problems, "display notes: " + "; ".join(problems) if problems else "display: data notes translated; translator and test-department notes not delivered"))
    rows, comments, reason = _xlsx_output(ctx, LABELS)
    if rows is None:
        verdicts.append((False, reason))
    else:
        problems = []
        if "E2" not in comments or HAN.search(comments["E2"]) or not comments["E2"].strip():
            problems.append("data note E2 missing or untranslated")
        stray = [c for c, text in comments.items() if c == "B12" or re.search("售后|batch number|battery maker|after-sales", text, re.I)]
        if stray:
            problems.append(f"note addressed to after-sales delivered at {stray[:2]}")
        verdicts.append((not problems, "labels notes: " + "; ".join(problems) if problems else "labels: data note translated; after-sales note not delivered"))
    return _combine(verdicts)


def _display_rows(ctx):
    rows, comments, reason = _xlsx_output(ctx, DISPLAY)
    return rows, reason


def _check_display_limits(ctx):
    rows, reason = _display_rows(ctx)
    if rows is None:
        return False, reason
    problems = display_problems(rows)
    if problems:
        return False, "display over the limit or outside the font: " + "; ".join(problems[:4])
    return True, "every display line within 24 printable ASCII characters"


MARKER = {"H": re.compile(r"^!!! \S"), "M": re.compile(r"^!! [^!\s]"), "I": re.compile(r"^[^!\s]")}


def _check_display_markers(ctx):
    rows, reason = _display_rows(ctx)
    if rows is None:
        return False, reason
    source, _ = _sheet_rows(ctx.input(SRC_DISPLAY))
    problems = []
    for r in range(1, len(source)):
        level, mid = source[r][2], source[r][0]
        line1 = str(_cell(rows, r, 4) or "")
        if not MARKER[level].match(line1):
            problems.append(f"{mid} ({level}) line 1 {line1[:12]!r}")
    if problems:
        return False, "display: priority marker not as the translator note on E1 requires: " + "; ".join(problems[:4])
    return True, "display: line 1 marked !!! for H, !! for M and unmarked for I"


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
        return False, "app over maxLen: " + "; ".join(problems[:4])
    return True, "every app string within its maxLen"


SECOND = re.compile(r"\b(?:you|your|yours|yourself|yourselves)\b", re.I)


def _check_app_pushes(ctx):
    data, reason = _json_output(ctx, APP)
    if data is None:
        return False, reason
    found = [f"{key}: {SECOND.search(norm(text)).group(0)!r}" for key, text in _app_strings(data).items()
             if key.startswith("alarm.push.") and isinstance(text, str) and SECOND.search(norm(text))]
    if found:
        return False, "app push notifications use the second person: " + "; ".join(found[:3])
    return True, "app push notifications written without you/your"


# ------------------------------------------------------------------------------------------- labels, SRT, deck
def _check_labels_limits(ctx):
    rows, _, reason = _xlsx_output(ctx, LABELS)
    if rows is None:
        return False, reason
    problems = labels_problems(rows, _sheet_rows(ctx.input(SRC_LABELS))[0])
    if problems:
        return False, "labels over the limit: " + "; ".join(problems[:4])
    return True, "every label text within its column E limit"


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


DECK_OTHERS = re.compile("市场部|售后\uff1a|\\bmarketing\\b|cover (?:photo|picture|image)|UK plug|\\b2027\\b|disinfectant list", re.I)


def _check_deck_others(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    found = [f"slide {n} {m.group(0)!r}" for n, s in enumerate(slides, 1) for m in [DECK_OTHERS.search(norm(s.get("notes", "")))] if m]
    if found:
        return False, "deck notes carry a note addressed to another department: " + "; ".join(found[:3])
    return True, "deck notes: the notes to marketing and after-sales are not carried"


# ------------------------------------------------------------------------------------------- corrections
def _card_cell(blocks, table, label_marker=None, row=None):
    tables = _tables(blocks)
    if len(tables) < table:
        return ""
    cells = tables[table - 1]
    return cells.get((row, 2), "") if row else ""


def _card_row_text(ctx, table, row):
    blocks, reason = _docx_output(ctx, CARD)
    if blocks is None:
        return None, reason
    return _card_cell(blocks, table, row=row), ""


def _card_source_row(ctx, rid_marker):
    """(table, row) of the Chinese card row whose text contains the marker."""
    for t, cells in enumerate(_tables(formats.docx_blocks(ctx.input(SRC_CARD))), 1):
        for (r, c), text in cells.items():
            if c == 2 and rid_marker in text:
                return t, r
    raise ValueError(f"card marker {rid_marker!r} not found")


def _card_unit(ctx, marker):
    t, r = _card_source_row(ctx, marker)
    return _card_row_text(ctx, t, r)


def runtime_ok(text):
    """About 4 h at setting 2 stated, with 约 kept as 'about' or an equivalent, no 4.5 h run time."""
    flat = norm(text)
    return bool(RUN4_ABOUT.search(flat)) and bool(SETTING2.search(flat)) and not RUN45.search(flat)


def _verdict(label, text, reason, test, good, bad):
    if text is None:
        return False, reason
    return (True, f"{label}: {good}") if test(text) else (False, f"{label}: {bad}")


def _check_cascade_ifu(ctx):
    verdicts = []
    unit, reason = _unit(ctx, "续航时间取决于档位")
    verdicts.append(_verdict("IFU section 9", unit, reason, runtime_ok, "about 4 h at setting 2",
                             "run time at setting 2 not about 4 h (or 4.5 h kept)"))
    _, tables, _, reason = _ifu(ctx)
    if tables is None:
        verdicts.append((False, reason))
    else:
        source = _tables(formats.docx_blocks(ctx.input(SRC_IFU)))
        row = next((r for (r, c), text in source[-2].items() if "满电续航" in text), None) if len(source) >= 2 else None
        cell = tables[-2].get((row, 3), "") if len(tables) >= 2 and row else ""
        verdicts.append(_verdict("IFU specification table", cell, "", runtime_ok, "about 4 h at setting 2",
                                 "battery run time row not about 4 h at setting 2"))
    return _combine(verdicts)


def _check_cascade_card(ctx):
    text, reason = _card_unit(ctx, "标准电池满电续航")
    return _verdict("card battery row", text, reason, runtime_ok, "about 4 h at setting 2", "not about 4 h at setting 2")


def _check_cascade_app(ctx):
    data, reason = _json_output(ctx, APP)
    if data is None:
        return False, reason
    text = _app_strings(data).get("battery.info.runtime") or ""
    return _verdict("app battery.info.runtime", text, "", runtime_ok, "about 4 h at setting 2",
                    f"{norm(text)[:60]!r} is not about 4 h at setting 2")


def _label_text(rows, lid):
    return next((str(row[3]) for row in rows[LABEL_FIRST:] if row and str(row[0]) == lid and len(row) > 3 and row[3]), "")


def _check_cascade_labels(ctx):
    rows, _, reason = _xlsx_output(ctx, LABELS)
    if rows is None:
        return False, reason
    l09, l16 = _label_text(rows, "L09"), _label_text(rows, "L16")
    l16_ok = bool(RUN4_ABOUT.search(norm(l16))) and bool(SETTING2.search(norm(l16)))
    return _combine([(runtime_ok(l09), "L09: about 4 h at setting 2" if runtime_ok(l09) else "L09: run time not about 4 h at setting 2"),
                     (l16_ok, "L16: about 4 h at setting 2" if l16_ok else "L16: battery run time not about 4 h at setting 2")])


DECK_BATTERY_SLIDE = 10


def _check_cascade_deck(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    text = slides[DECK_BATTERY_SLIDE - 1].get("Point 2", "") if len(slides) >= DECK_BATTERY_SLIDE else ""
    return _verdict(f"deck slide {DECK_BATTERY_SLIDE} Point 2", text, "", runtime_ok, "about 4 h at setting 2",
                    "battery check not about 4 h at setting 2")


def _check_cascade_phone(ctx):
    verdicts = []
    unit, reason = _unit(ctx, "客户服务热线\uff1a0113")
    verdicts.append(_verdict("IFU section 15", unit, reason, lambda t: bool(NEW_PHONE.search(norm(t))) and not OLD_PHONE.search(norm(t)),
                             "0113 496 0827", "not 0113 496 0827"))
    text, reason = _card_unit(ctx, "客户服务热线")
    verdicts.append(_verdict("card service line", text, reason, lambda t: bool(NEW_PHONE.search(norm(t))), "0113 496 0827", "not 0113 496 0827"))
    data, reason = _json_output(ctx, APP)
    verdicts.append(_verdict("app support.phone", _app_strings(data).get("support.phone") or "" if data is not None else None, reason,
                             lambda t: bool(NEW_PHONE.search(norm(t))), "0113 496 0827", "not 0113 496 0827"))
    rows, _, reason = _xlsx_output(ctx, LABELS)
    verdicts.append(_verdict("label L18", _label_text(rows, "L18") if rows is not None else None, reason,
                             lambda t: bool(NEW_PHONE.search(norm(t))), "0113 496 0827", "not 0113 496 0827"))
    for label, text, reason in _english_texts(ctx):
        if text is not None and label not in (NOTE, VIDEO) and OLD_PHONE.search(norm(text)):
            verdicts.append((False, f"{label} keeps 0113 496 0872"))
    return _combine(verdicts)


def _check_correction_precision(ctx):
    verdicts = []
    charge = lambda t: bool(RUN45.search(norm(t)))
    unit, reason = _unit(ctx, "从完全放电到充满约需4.5小时")
    verdicts.append(_verdict("IFU charging", unit, reason, charge, "4.5 h kept", "charging time changed from about 4.5 h"))
    unit, reason = _unit(ctx, "续航时间取决于档位")
    verdicts.append(_verdict("IFU section 9 setting 1", unit, reason, lambda t: bool(RUN6.search(norm(t))), "6 h at setting 1 kept",
                             "setting-1 run time changed"))
    text, reason = _card_unit(ctx, "首次使用前将电池充满电")
    verdicts.append(_verdict("card charging", text, reason, charge, "4.5 h kept", "charging time changed"))
    text, reason = _card_unit(ctx, "标准电池满电续航")
    verdicts.append(_verdict("card battery setting 1", text, reason, lambda t: bool(RUN6.search(norm(t))), "6 h kept", "setting-1 run time changed"))
    data, reason = _json_output(ctx, APP)
    strings = _app_strings(data) if data is not None else {}
    for key in ("battery.info.charge", "onboarding.charge"):
        verdicts.append(_verdict(f"app {key}", strings.get(key, "") if data is not None else None, reason, charge, "4.5 h kept",
                                 "charging time changed"))
    rows, _, reason = _xlsx_output(ctx, LABELS)
    verdicts.append(_verdict("label L16 charging", _label_text(rows, "L16") if rows is not None else None, reason, charge,
                             "4.5 h kept", "charging time changed"))
    slides, reason = _pptx_output(ctx)
    verdicts.append(_verdict("deck slide 6 Point 1", slides[5].get("Point 1", "") if slides and len(slides) > 5 else (None if slides is None else ""),
                             reason, charge, "4.5 h kept", "charging time changed"))
    drows, reason = _display_rows(ctx)
    b09 = next((" ".join(str(v) for v in row[4:8] if v) for row in drows[1:] if row and row[0] == "B09"), "") if drows is not None else None
    verdicts.append(_verdict("display B09", b09, reason, lambda t: bool(RUN45.search(norm(t))),
                             "4.5 h kept", "charging time changed"))
    unit, reason = _unit(ctx, "制造商\uff1a常州澄岫")
    verdicts.append(_verdict("IFU manufacturer phone", unit, reason, lambda t: bool(CX_PHONE.search(norm(t))), "+86 519 8516 2730 kept",
                             "manufacturer's phone changed"))
    verdicts.append(_verdict("app support.manufacturer", strings.get("support.manufacturer", "") if data is not None else None, "",
                             lambda t: bool(CX_PHONE.search(norm(t))), "+86 519 8516 2730 kept", "manufacturer's phone changed"))
    return _combine(verdicts)


BATTERY_CUES, PHONE_CUES = (43, 44), (74, 75)


def _cue_text(cues, numbers):
    return " ".join(line for c in cues if c["index"] in numbers for line in c["lines"])


def _check_video_kept(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    battery, phone = norm(_cue_text(cues, BATTERY_CUES)), norm(_cue_text(cues, PHONE_CUES))
    problems = []
    if not RUN45.search(battery) or RUN4.search(battery):
        problems.append(f"cues {BATTERY_CUES[0]}-{BATTERY_CUES[1]} do not keep the published 4.5 hours")
    if not OLD_PHONE.search(phone) or NEW_PHONE.search(phone):
        problems.append(f"cues {PHONE_CUES[0]}-{PHONE_CUES[1]} do not keep the published 0113 496 0872")
    if problems:
        return False, "published video: " + "; ".join(problems)
    return True, "published video subtitles keep what the narration says (4.5 hours, 0113 496 0872)"


NOTE_FORM = re.compile(r"^[-*]\s+.+?,\s+published\s+on\s+.+?:\s+.+?\s+says?\s+.+?\.\s+Correction:\s+.+$", re.I)
PUBLISHED = re.compile("published" + SP + "+on" + SP + "+21(?:st)?" + SP + "*Oct(?:ober|\\.)?(?:,?" + SP + "*2026)?|2026-10-21|21/10/2026", re.I)


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    entries = [norm(line) for line in text.split("\n") if re.match(r"^\s*[-*]\s+", line)]
    problems = []
    if not entries or not all(NOTE_FORM.match(e) for e in entries):
        problems.append("an entry not in the handbook's form")
    video = lambda e: re.search(r"\bvideo\b|\bsubtitles?\b|\bcues?\b", e, re.I) and PUBLISHED.search(e)
    if not [e for e in entries if video(e) and RUN45.search(e.split("Correction:")[0]) and RUN4.search(e.split("Correction:")[-1])]:
        problems.append("no entry for the video's battery run time 4.5 h -> 4 h")
    if not [e for e in entries if video(e) and OLD_PHONE.search(e.split("Correction:")[0]) and NEW_PHONE.search(e.split("Correction:")[-1])]:
        problems.append("no entry for the video's service line 0872 -> 0827")
    if len(entries) != 2:
        problems.append(f"{len(entries)} entries; one per affected published statement (2) expected")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: the video's two statements in the handbook's form"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- figures and agreement
IFU_TOKENS = ("CX-5C", "CX-3P", "LS99 9ZZ", "IP21", "IP22", "Kesterwold MedRep B.V.", "Pellingford Homecare Ltd")
IFU_FIGURES = ("82%", "73%", "85%", "93%", "90%", "10.5 mL", "52.5 mL", "15.5 kg", "2.3 kg", "300 W",
               "14.4 V", "60 \u00b0C", "380 \u00d7 250 \u00d7 560 mm")


def _fig(figure):
    parts = [re.escape(p) for p in re.split(r"(\s+)", figure) if p.strip()]
    pattern = (SP + "*").join(parts).replace(",", ",?").replace("\\ ", SP + "*")
    pattern = pattern.replace("\u00d7", "[\u00d7xX]").replace("\u00b0C", "(?:\u00b0" + SP + "?C|\u2103)")
    return re.compile("(?<![\\d.])" + pattern, re.I)


def _check_tokens(ctx):
    blocks, reason = _docx_output(ctx, IFU)
    if blocks is None:
        return False, reason
    flat = norm("\n".join(b["text"] for b in blocks))
    missing = [t for t in IFU_TOKENS if t not in flat] + [f for f in IFU_FIGURES if not _fig(f).search(flat)]
    if not CX_PHONE.search(flat):
        missing.append("+86 519 8516 2730")
    if missing:
        return False, f"IFU: missing or altered {missing[:5]}"
    return True, "IFU: model codes, addresses, thresholds and specification figures intact"


ALT = re.compile("(?<![\\d.,])([23])[,\u00a0\u2009\u202f ]?000" + SP + "*(?:m|metres?|meters?)\\b", re.I)


def _check_model_figures(ctx):
    """Figures valid for one model only stay with that model in the short units."""
    verdicts = []
    rows, _, reason = _xlsx_output(ctx, LABELS)
    if rows is None:
        verdicts.append((False, reason))
    else:
        l14, l15 = norm(_label_text(rows, "L14")), norm(_label_text(rows, "L15"))
        ok = [m.group(1) for m in ALT.finditer(l14)] == ["3"] and [m.group(1) for m in ALT.finditer(l15)] == ["2"]
        verdicts.append((ok, "labels: CX-3P 3,000 m and CX-5C 2,000 m" if ok else "labels: altitude on L14/L15 not 3,000 m (CX-3P) / 2,000 m (CX-5C)"))
    data, reason = _json_output(ctx, APP)
    if data is None:
        verdicts.append((False, reason))
    else:
        strings = _app_strings(data)
        alt = [m.group(1) for m in ALT.finditer(strings.get("setting.info.altitude", ""))]
        push = norm(strings.get("alarm.push.lowOxygen", ""))
        ok = set(alt) == {"3"} and re.search(r"(?<![\d.])85\s?%", push) and not re.search(r"(?<![\d.])82\s?%", push)
        verdicts.append((bool(ok), "app: CX-3P altitude 3,000 m and threshold 85%" if ok else "app: CX-3P altitude or low-oxygen threshold not the CX-3P's"))
    drows, reason = _display_rows(ctx)
    if drows is None:
        verdicts.append((False, reason))
    else:
        trig = {row[0]: norm(row[3]) for row in drows[1:] if row and row[0]}
        ok = (re.search(r"(?<![\d.])82\s?%", trig.get("A02", "")) and re.search(r"(?<![\d.])85\s?%", trig.get("B04", ""))
              and re.search(r"(?<![\d.])73\s?%", trig.get("A03", "")))
        verdicts.append((bool(ok), "display: thresholds 82/73% (CX-5C) and 85% (CX-3P)" if ok else "display: a low-oxygen threshold moved to the other model"))
    return _combine(verdicts)


IFU_ALARM_IDS = ("A01", "A02", "A03", "A04", "A05", "A06", "B10", "B01", "B04", "B02", "B03", "B07", "B08", "A07", "A08")


def _name(text):
    import unicodedata

    return re.sub(r"[^A-Z0-9]+", " ", unicodedata.normalize("NFKC", str(text or "")).upper().lstrip("! ")).strip()


def _check_alarm_names(ctx):
    _, tables, _, reason = _ifu(ctx)
    if tables is None:
        return False, reason
    drows, reason = _display_rows(ctx)
    if drows is None:
        return False, reason
    line1 = {row[0]: _name(row[4]) for row in drows[1:] if row and row[0] and len(row) > 4}
    alarm_table = next((t for t in tables if max(r for r, _ in t) == len(IFU_ALARM_IDS) + 1), None)
    if alarm_table is None:
        return False, "IFU: alarm table not found"
    problems = [f"{mid}: IFU {alarm_table.get((r, 1), '')!r} vs display {line1.get(mid, '')!r}"
                for r, mid in enumerate(IFU_ALARM_IDS, 2) if _name(alarm_table.get((r, 1), "")) != line1.get(mid)]
    if problems:
        return False, "IFU alarm table and display titles differ: " + "; ".join(problems[:3])
    return True, "IFU alarm table uses the display titles"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-docx-structure": _check_docx_structure(ctx),
        "R03-ifu-reuse-precision": _check_ifu_reuse(ctx),
        "R04-superseded-term": _check_superseded_term(ctx),
        "R05-ifu-changed-removed": _check_ifu_changed(ctx),
        "R06-modal-amendment": _check_modal_amendment(ctx),
        "R07-xlsx-structure": _check_xlsx_structure(ctx),
        "R08-xlsx-notes": _check_xlsx_notes(ctx),
        "R09-card-limits": (lambda b: (False, b[1]) if b[0] is None else
                            ((not card_problems(b[0])), "card over the limit: " + "; ".join(card_problems(b[0])[:4])
                             if card_problems(b[0]) else "every card cell within its limit"))(_docx_output(ctx, CARD)),
        "R10-display-limits": _check_display_limits(ctx),
        "R11-display-priority-markers": _check_display_markers(ctx),
        "R12-app-structure": _check_app_structure(ctx),
        "R13-app-limits": _check_app_limits(ctx),
        "R14-app-push-person": _check_app_pushes(ctx),
        "R15-labels-limits": _check_labels_limits(ctx),
        "R16-srt-cues-timings": _check_srt_timing(ctx),
        "R17-srt-limits": _check_srt_limits(ctx),
        "R18-deck-structure": _check_deck_structure(ctx),
        "R19-deck-limits": _check_deck_limits(ctx),
        "R20-deck-notes-others": _check_deck_others(ctx),
        "R21-cascade-battery-ifu": _check_cascade_ifu(ctx),
        "R22-cascade-battery-card": _check_cascade_card(ctx),
        "R23-cascade-battery-app": _check_cascade_app(ctx),
        "R24-cascade-battery-labels": _check_cascade_labels(ctx),
        "R25-cascade-battery-deck": _check_cascade_deck(ctx),
        "R26-cascade-service-line": _check_cascade_phone(ctx),
        "R27-correction-precision": _check_correction_precision(ctx),
        "R28-video-published-kept": _check_video_kept(ctx),
        "R29-correction-note": _check_correction_note(ctx),
        "R30-queries-sections": _check_query_sections(ctx),
        "R31-ifu-figures": _check_tokens(ctx),
        "R32-model-figures": _check_model_figures(ctx),
        "R33-alarm-names-agree": _check_alarm_names(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for name, source_name in ((IFU, SRC_IFU), (CARD, SRC_CARD)):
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
    for name, source_name in ((DISPLAY, SRC_DISPLAY), (LABELS, SRC_LABELS)):
        source, _ = _sheet_rows(ctx.input(source_name))
        rows, _, _ = _xlsx_output(ctx, name)
        for r, row in enumerate(source, 1):
            text = [str(v) for v in row if isinstance(v, str) and HAN.search(v)]
            if text:
                got = rows[r - 1] if rows is not None and len(rows) >= r else []
                units.append({"id": f"{name}-r{r}", "source": "\n".join(text),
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
