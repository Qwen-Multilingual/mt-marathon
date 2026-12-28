"""Deterministic checks and MQM unit alignment for drone-manual-zh-en.

Limits follow docs/ui-width-spec.en.md section 1 (every character 1, a placeholder in braces 5, zero-width 0) and
docs/subtitle-spec.en.md, implemented once in count(); build.py enforces the same limits on the golden package and
the alternatives. Which units are unchanged, changed, new or removed is computed at run time from the 1.3 and 1.4
Chinese inputs. Non-ASCII characters in regex literals are written as escapes.
"""
import json
import re
import zipfile

from tools.mtm import formats

CHAPTERS = ("safety-and-regulations", "preflight", "flight-modes", "return-to-home", "maintenance",
            "warnings-and-troubleshooting")
STRINGS, PROMPTS, CARD, NOTES, SHEET, VIDEO, QUERIES = (
    "app-strings.en.json", "warning-prompts.en.json", "quick-start.en.pptx", "release-notes.en.md",
    "spec-sheet.en.xlsx", "tutorial.en.srt", "translator-queries.en.md")
SRC = "release/1.4/"
SRC_STRINGS, SRC_PROMPTS, SRC_CARD, SRC_NOTES, SRC_SHEET, SRC_VIDEO = (
    SRC + "app-strings.zh-CN.json", SRC + "warning-prompts.zh-CN.json", SRC + "quick-start.zh-CN.pptx",
    SRC + "release-notes.zh-CN.md", SRC + "spec-sheet.zh-CN.xlsx", SRC + "tutorial.zh-CN.srt")
OLD_MANUAL_ZH, OLD_MANUAL_EN = "release/1.3/manual.zh-CN.md", "release/1.3/manual.en.md"
OLD_STRINGS_ZH, OLD_STRINGS_EN = "release/1.3/app-strings.zh-CN.json", "release/1.3/app-strings.en.json"


def chapter_src(chapter):
    return f"{SRC}manual/{chapter}.zh-CN.md"


def chapter_out(chapter):
    return chapter + ".en.md"


# ------------------------------------------------------------------------------------------- counting rule
PLACEHOLDER = re.compile(r"\{[A-Za-z_][A-Za-z0-9_]*\}")
ZERO_WIDTH = "\u200b\ufeff"
COMPONENT_LIMITS = {"button": 16, "tab": 14, "badge": 10, "status": 24, "label": 28, "option": 24, "toggle": 28,
                    "menu": 28, "title": 30, "empty": 24, "hint": 48, "toast": 72, "error": 80, "banner": 90,
                    "dialog": 160, "body": None, "help": None}
CARD_LIMITS = {"Title": 32, "Callout": 64}
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17


def count(text):
    """Characters under the UI text limits counting rule."""
    return sum(0 if ch in ZERO_WIDTH else 1 for ch in PLACEHOLDER.sub("\x00" * 5, text))


def string_limit(key, entry):
    if isinstance(entry, dict) and isinstance(entry.get("maxChars"), int):
        return entry["maxChars"]
    parts = key.split(".")
    return COMPONENT_LIMITS.get(parts[1]) if len(parts) > 2 else None


def srt_ms(value):
    return formats.srt_ms(value)


def cue_problems(cue, one_line=False):
    problems = []
    lines = cue["lines"]
    if len(lines) > SRT_LINES:
        problems.append(f"cue {cue['index']}: {len(lines)} lines")
    for line in lines:
        if count(line) > SRT_LINE:
            problems.append(f"cue {cue['index']}: line of {count(line)} characters")
    seconds = (srt_ms(cue["end"]) - srt_ms(cue["start"])) / 1000.0
    total = sum(count(line) for line in lines)
    if seconds <= 0 or total / seconds > SRT_CPS + 1e-9:
        problems.append(f"cue {cue['index']}: {total} characters in {seconds:g} s")
    return problems


def limit_problems(out_dir, zh_strings, zh_prompts, cues):
    """Build-time limit check of a delivered package (golden or alternative) against the source limits."""
    problems = []
    data = json.loads((out_dir / STRINGS).read_text(encoding="utf-8"))
    for key, entry in zh_strings["strings"].items():
        limit = string_limit(key, entry)
        text = data["strings"][key]["text"]
        if limit is not None and count(text) > limit:
            problems.append(f"{key} {count(text)}/{limit}")
    prompts = json.loads((out_dir / PROMPTS).read_text(encoding="utf-8"))["prompts"]
    for got, want in zip(prompts, zh_prompts["prompts"]):
        for field, limit in want["limits"].items():
            if count(got[field]) > limit:
                problems.append(f"{want['id']} {field} {count(got[field])}/{limit}")
    for slide in formats.pptx_slides(out_dir / CARD):
        for shape in slide["shapes"]:
            limit = CARD_LIMITS.get(shape["name"])
            if limit is not None and count(shape["text"]) > limit:
                problems.append(f"slide {slide['slide']} {shape['name']} {count(shape['text'])}/{limit}")
    for cue in formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8")):
        problems += cue_problems(cue, True)
        if len(cue["lines"]) != 1:
            problems.append(f"cue {cue['index']} not one line")
    return problems


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
QUOTES = str.maketrans({"\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"', "\u2013": "-", "\u2014": "-",
                        "\u00a0": " ", "\u2009": " ", "\u202f": " "})
LIST_MARKER = re.compile(r"^\s*(?:[-*+]|\d+[.)])\s+")


SEPARATOR_CELL = re.compile(r":?-{3,}:?")


def _table_row(text):
    """A Markdown table row in one canonical form: separator rows as |---|...|, cells trimmed and joined by ' | '."""
    cells = [cell.strip() for cell in text.strip().strip("|").split("|")]
    if all(SEPARATOR_CELL.fullmatch(cell) for cell in cells):
        return "|" + "---|" * len(cells)
    return "| " + " | ".join(cells) + " |"


def canon(text):
    """A unit reduced for reuse comparison: quotes, dashes and spaces normalised, list marker dropped, table rows and
    separator rows in one canonical form."""
    text = LIST_MARKER.sub("", text.translate(QUOTES), count=1)
    text = re.sub(r"\s+", " ", text).strip()
    return _table_row(text) if text.startswith("|") else text


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


def strip_front_matter(text):
    text = text.removeprefix("\ufeff")
    if text.startswith("---\n"):
        end = text.find("\n---\n", 4)
        if end >= 0:
            return text[end + 5:]
    return text


def blocks(text):
    return formats.md_blocks(text)


# ------------------------------------------------------------------------------------------- readers
def _input_text(ctx, name):
    return ctx.input(name).read_text(encoding="utf-8")


def _input_json(ctx, name):
    return json.loads(_input_text(ctx, name))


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


def _strings_output(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return None, reason
    strings = data.get("strings")
    if not isinstance(strings, dict):
        return None, STRINGS + " has no strings object"
    return {k: v.get("text") if isinstance(v, dict) and isinstance(v.get("text"), str) else None
            for k, v in strings.items()}, ""


def _prompts_output(ctx):
    data, reason = _json_output(ctx, PROMPTS)
    if data is None:
        return None, reason
    prompts = data.get("prompts")
    if not isinstance(prompts, list):
        return None, PROMPTS + " has no prompts list"
    return {p.get("id"): p for p in prompts if isinstance(p, dict)}, ""


def _card_output(ctx):
    path = ctx.output(CARD)
    if path is None:
        return None, CARD + " is missing"
    try:
        return formats.pptx_slides(path), ""
    except Exception as exc:
        return None, CARD + " cannot be read as PPTX: " + type(exc).__name__


def _sheet_output(ctx):
    path = ctx.output(SHEET)
    if path is None:
        return None, SHEET + " is missing"
    try:
        return formats.xlsx_cells(path), ""
    except Exception as exc:
        return None, SHEET + " cannot be read as XLSX: " + type(exc).__name__


def _srt_output(ctx):
    path = ctx.output(VIDEO)
    if path is None:
        return None, VIDEO + " is missing"
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, VIDEO + " cannot be parsed as SRT: " + str(exc)[:60]


def _shape(slide, name):
    for shape in slide["shapes"]:
        if shape["name"] == name:
            return shape["text"]
    return None


def _src_strings(ctx):
    return _input_json(ctx, SRC_STRINGS)["strings"]


def _src_chapter_blocks(ctx, chapter):
    return blocks(strip_front_matter(_input_text(ctx, chapter_src(chapter))))


# ------------------------------------------------------------------------------------------- figure patterns
WORDS = {1: "one", 2: "two", 3: "three", 4: "four", 5: "five", 6: "six", 7: "seven", 8: "eight", 9: "nine", 10: "ten",
         11: "eleven", 12: "twelve", 13: "thirteen", 14: "fourteen", 15: "fifteen", 16: "sixteen", 17: "seventeen",
         18: "eighteen", 19: "nineteen", 20: "twenty", 28: "twenty-eight", 30: "thirty", 60: "sixty", 80: "eighty",
         100: "one hundred"}


def _num(value, words=False):
    text = str(value)
    if "." not in text and len(text) > 3:
        text = text[:-3] + "[,\u202f\u00a0 ]?" + text[-3:]
    pattern = "(?<![\\d.,])" + text.replace(".", "\\.") + "(?![\\d]|[.,]\\d)"
    if words and value in WORDS:
        pattern = "(?:" + pattern + "|(?<![A-Za-z-])" + WORDS[value] + "(?![A-Za-z]))"
    return pattern


UNITS = {
    "m": "(?:m(?![/A-Za-z\u00b2])|meters?|metres?)",
    "m/s": "(?:m/s|meters? per second|metres? per second|m\u00b7s-1)",
    "min": "(?:min(?:ute)?s?\\.?)",
    "s": "(?:s(?![A-Za-z])|sec(?:ond)?s?\\.?)",
    "%": "(?:%|\uff05| percent)",
    "kg": "(?:kg|kilograms?)",
    "C": "(?:\u00b0\\s?C|\u2103)",
    "months": "(?:months?)",
}
SEP = SP + "?-?"


def fig(value, unit, words=False):
    return re.compile(_num(value, words) + SEP + UNITS[unit], re.I)


def word_fig(value, unit):
    """A figure in running text (manual), where small whole numbers may be spelled out."""
    return fig(value, unit, True)


def rng(low, high, unit):
    joiner = "(?:" + SP + "*(?:[-\u2013\u2014~]|to|and|through)" + SP + "*)"
    return re.compile(_num(low) + "(?:" + SEP + UNITS[unit] + ")?" + joiner + _num(high) + SEP + UNITS[unit], re.I)


DATE_OCT15 = re.compile("(?:Oct(?:ober)?\\.?" + SP + "*15,?" + SP + "*2026|15" + SP + "*Oct(?:ober)?\\.?,?" + SP
                        + "*2026|2026-10-15)", re.I)
DATE_OCT28 = re.compile("(?:Oct(?:ober)?\\.?" + SP + "*28,?" + SP + "*2026|28" + SP + "*Oct(?:ober)?\\.?,?" + SP
                        + "*2026|2026-10-28)", re.I)


def _has(pattern, text):
    return bool(pattern.search((text or "").translate(QUOTES)))


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in [chapter_out(c) for c in CHAPTERS] + [NOTES, QUERIES]:
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (STRINGS, PROMPTS):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    slides, reason = _card_output(ctx)
    verdicts.append((bool(slides), f"{CARD} opens" if slides else reason or CARD + " has no slides"))
    cells, reason = _sheet_output(ctx)
    verdicts.append((bool(cells), f"{SHEET} opens" if cells else reason))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{VIDEO} parses" if cues else reason))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02 manual structure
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
        elif block["kind"] == "code":
            shape.append("c")
    return shape


def _check_manual_structure(ctx):
    verdicts = []
    for chapter in CHAPTERS:
        text, reason = _md_output(ctx, chapter_out(chapter))
        if text is None:
            verdicts.append((False, reason))
            continue
        if text.lstrip("\ufeff").startswith("---"):
            verdicts.append((False, f"{chapter}: carries a front matter"))
            continue
        want = _outline(strip_front_matter(_input_text(ctx, chapter_src(chapter))))
        got = _outline(text)
        verdicts.append((got == want, f"{chapter}: headings, lists and tables as in the Chinese" if got == want
                         else f"{chapter}: {len(got)} structural blocks; the Chinese has {len(want)}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R05 strings
def _check_strings_structure(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    src = _input_json(ctx, SRC_STRINGS)
    problems = []
    meta = data.get("_meta")
    if not isinstance(meta, dict) or meta.get("locale") != "en-US":
        problems.append("_meta.locale not en-US")
    elif {k: v for k, v in meta.items() if k != "locale"} != {k: v for k, v in src["_meta"].items() if k != "locale"}:
        problems.append("_meta fields changed")
    strings = data.get("strings")
    if not isinstance(strings, dict) or list(strings) != list(src["strings"]):
        problems.append("keys missing, added or out of order")
    else:
        for key, want in src["strings"].items():
            got = strings[key]
            if not isinstance(got, dict) or not isinstance(got.get("text"), str) or not got["text"].strip():
                problems.append(f"{key}: no text")
            elif got.get("maxChars") != want.get("maxChars"):
                problems.append(f"{key}: maxChars changed")
            elif set(got) - {"text", "maxChars", "_comment"}:
                problems.append(f"{key}: extra fields")
    if problems:
        return False, "app-strings: " + "; ".join(problems[:4])
    return True, f"app-strings: all {len(src['strings'])} keys in order, maxChars and _meta copied, locale en-US"


def _check_strings_placeholders(ctx):
    got, reason = _strings_output(ctx)
    if got is None:
        return False, reason
    problems = []
    for key, entry in _src_strings(ctx).items():
        text = got.get(key)
        if text is None:
            continue
        if sorted(PLACEHOLDER.findall(text)) != sorted(PLACEHOLDER.findall(entry["text"])):
            problems.append(f"{key}: {PLACEHOLDER.findall(text)}")
        elif re.sub(PLACEHOLDER, "", text).count("{") or re.sub(PLACEHOLDER, "", text).count("}"):
            problems.append(f"{key}: stray brace")
    if problems:
        return False, "placeholders changed: " + "; ".join(problems[:4])
    return True, "every placeholder kept exactly"


def _check_strings_limits(ctx):
    got, reason = _strings_output(ctx)
    if got is None:
        return False, reason
    problems = []
    for key, entry in _src_strings(ctx).items():
        limit = string_limit(key, entry)
        text = got.get(key)
        if limit is not None and text is not None and count(text) > limit:
            problems.append(f"{key} {count(text)}/{limit}")
    if problems:
        return False, "over the limit: " + "; ".join(problems[:4])
    return True, "every limited string within its limit"


# ------------------------------------------------------------------------------------------- R06-R07 prompts
PROMPT_TEXT = ("title", "message", "action")


def _check_prompts_structure(ctx):
    data, reason = _json_output(ctx, PROMPTS)
    if data is None:
        return False, reason
    src = _input_json(ctx, SRC_PROMPTS)
    problems = []
    meta = data.get("_meta")
    if not isinstance(meta, dict) or meta.get("locale") != "en-US":
        problems.append("_meta.locale not en-US")
    prompts = data.get("prompts")
    if not isinstance(prompts, list) or [p.get("id") for p in prompts if isinstance(p, dict)] != [p["id"] for p in src["prompts"]]:
        return False, "warning-prompts: prompts missing, added or out of order"
    for got, want in zip(prompts, src["prompts"]):
        if set(got) != set(want):
            problems.append(f"{want['id']}: fields {sorted(got)}")
            continue
        for field in ("severity", "trigger", "limits"):
            if got[field] != want[field]:
                problems.append(f"{want['id']}: {field} changed")
        for field in PROMPT_TEXT:
            if not isinstance(got[field], str) or not got[field].strip():
                problems.append(f"{want['id']}: empty {field}")
            elif sorted(PLACEHOLDER.findall(got[field])) != sorted(PLACEHOLDER.findall(want[field])):
                problems.append(f"{want['id']}: {field} placeholders changed")
    if problems:
        return False, "warning-prompts: " + "; ".join(problems[:4])
    return True, f"warning-prompts: {len(prompts)} prompts, ids, severity, triggers and limits copied"


def _check_prompts_limits(ctx):
    got, reason = _prompts_output(ctx)
    if got is None:
        return False, reason
    problems = []
    for want in _input_json(ctx, SRC_PROMPTS)["prompts"]:
        prompt = got.get(want["id"])
        if prompt is None:
            continue
        for field, limit in want["limits"].items():
            if isinstance(prompt.get(field), str) and count(prompt[field]) > limit:
                problems.append(f"{want['id']} {field} {count(prompt[field])}/{limit}")
    if problems:
        return False, "over the limit: " + "; ".join(problems[:4])
    return True, "every prompt title, message and action within its limits"


# ------------------------------------------------------------------------------------------- R08-R09 card
def _check_card_structure(ctx):
    slides, reason = _card_output(ctx)
    if slides is None:
        return False, reason
    source = formats.pptx_slides(ctx.input(SRC_CARD))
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


def _check_card_limits(ctx):
    slides, reason = _card_output(ctx)
    if slides is None:
        return False, reason
    problems = []
    for slide in slides:
        for name, limit in CARD_LIMITS.items():
            text = _shape(slide, name)
            if text and count(text) > limit:
                problems.append(f"slide {slide['slide']} {name} {count(text)}/{limit}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every title and callout within its limit"


# ------------------------------------------------------------------------------------------- R10-R11 subtitles
def _check_srt_timing(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    source = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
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


# ------------------------------------------------------------------------------------------- R12 sheet structure
def _check_sheet_structure(ctx):
    cells, reason = _sheet_output(ctx)
    if cells is None:
        return False, reason
    source = formats.xlsx_cells(ctx.input(SRC_SHEET))
    if list(cells) != list(source):
        return False, f"sheets {list(cells)}; the Chinese has {list(source)}"
    problems = []
    for sheet, want in source.items():
        got = {k for k, v in cells[sheet].items() if v["value"] not in (None, "")}
        need = {k for k, v in want.items() if v["value"] not in (None, "")}
        if got != need:
            problems.append(f"{sheet}: filled cells differ ({sorted(got ^ need)[:3]})")
    if problems:
        return False, "; ".join(problems)
    return True, "sheet names and cell positions as in the Chinese"


# ------------------------------------------------------------------------------------------- R13 release notes
CORRECTIONS_HEADING = re.compile(r"^##\s+Corrections\s*$", re.I)


def _note_sections(text):
    sections, current = [], ("", [])
    for block in blocks(text):
        if block["kind"] == "heading":
            sections.append(current)
            current = (block["text"].strip(), [])
        else:
            current[1].append(block)
    sections.append(current)
    return sections


def _notes_body(text):
    sections = _note_sections(text)
    corrections = sections[-1] if sections and CORRECTIONS_HEADING.match(sections[-1][0]) else None
    body = sections[:-1] if corrections else sections
    return [b for heading, items in body for b in ([{"kind": "heading", "text": heading}] if heading else []) + items], corrections


def _check_notes_structure(ctx):
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        return False, reason
    body, _ = _notes_body(text)
    want = _outline(_input_text(ctx, SRC_NOTES))
    got = _outline("\n\n".join(b["text"] for b in body))
    if got != want:
        return False, f"release notes: {len(got)} structural blocks before any Corrections section; {len(want)} expected"
    return True, "release notes: headings and lists as in the Chinese"


# ------------------------------------------------------------------------------------------- R14-R18 write-through
ALTITUDE = re.compile(r"altitude", re.I)
ALLOWED_ALTITUDE = re.compile(r"RTH" + SP + r"+altitude|altitude" + SP + r"+above" + SP + r"+(?:mean" + SP
                              + r"+)?sea" + SP + r"+level|sea[- ]level" + SP + r"+altitude", re.I)
FLAW_KEYS = ("geo.toast.restrictedLand",)                # meaning departure: judged by R50
CORRECTED_STRINGS = {"battery.help.hover": ("30", "28")}  # corrections log 2026-10-19: not a departure
HOVER_ZH = "\u60ac\u505c\u65f6\u95f4"                      # hover time


def _superseded(text):
    return bool(ALTITUDE.search(ALLOWED_ALTITUDE.sub("", text or "")))


def _string_status(ctx):
    new = {k: v["text"] for k, v in _src_strings(ctx).items()}
    old_zh = {k: v["text"] for k, v in _input_json(ctx, OLD_STRINGS_ZH)["strings"].items()}
    old_en = {k: v["text"] for k, v in _input_json(ctx, OLD_STRINGS_EN)["strings"].items()}
    status = {k: "new" if k not in old_zh else ("unchanged" if old_zh[k] == v else "changed") for k, v in new.items()}
    removed = [k for k in old_zh if k not in new]
    return status, removed, old_en


def _check_strings_reuse(ctx):
    got, reason = _strings_output(ctx)
    if got is None:
        return False, reason
    status, _, old_en = _string_status(ctx)
    differs, checked = [], 0
    for key, state in status.items():
        if state != "unchanged" or key in FLAW_KEYS or _superseded(old_en[key]) or got.get(key) is None:
            continue
        expected, delivered = canon(old_en[key]), canon(got[key])
        if key in CORRECTED_STRINGS:
            old, new = CORRECTED_STRINGS[key]
            delivered = re.sub("(?<!\\d)" + new + "(?!\\d)", old, delivered)
        checked += 1
        if delivered != expected:
            differs.append(key)
    if differs:
        return False, f"{len(differs)} unchanged string(s) not reused from the published English: " + ", ".join(differs[:5])
    return True, f"{checked} unchanged strings reuse the published English"


def _check_strings_changed(ctx):
    got, reason = _strings_output(ctx)
    if got is None:
        return False, reason
    status, _, old_en = _string_status(ctx)
    stale = [k for k, s in status.items() if s == "changed" and got.get(k) is not None and canon(got[k]) == canon(old_en[k])]
    if stale:
        return False, "changed strings still carry the 1.3 English: " + ", ".join(stale[:5])
    return True, f"{sum(1 for s in status.values() if s == 'changed')} changed strings translated afresh"


def _check_strings_removed(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    _, removed, _ = _string_status(ctx)
    present = [k for k in removed if isinstance(data.get("strings"), dict) and k in data["strings"]]
    if present:
        return False, "strings that 1.4 removed are delivered: " + ", ".join(present)
    return True, f"the {len(removed)} strings removed in 1.4 are not delivered"


def _old_manual(ctx):
    zh = [b["text"] for b in blocks(_input_text(ctx, OLD_MANUAL_ZH))]
    en = [b["text"] for b in blocks(_input_text(ctx, OLD_MANUAL_EN))]
    if len(zh) != len(en):
        raise ValueError("the 1.3 Chinese and English manuals do not align")
    return dict(zip(zh, en)), list(zip(zh, en))


def _manual_units(ctx, chapter):
    """(unchanged: [(zh, published en)], stale: [published en of 1.3 blocks absent from all 1.4 chapters])."""
    mapping, _ = _old_manual(ctx)
    unchanged = [(b["text"], mapping[b["text"]]) for b in _src_chapter_blocks(ctx, chapter) if b["text"] in mapping]
    return unchanged


def _check_manual_reuse(ctx):
    verdicts = []
    for chapter in CHAPTERS:
        text, reason = _md_output(ctx, chapter_out(chapter))
        if text is None:
            verdicts.append((False, reason))
            continue
        have = {canon(b["text"]) for b in blocks(text)}
        missing, checked = [], 0
        for zh, en in _manual_units(ctx, chapter):
            if _superseded(en):
                continue
            checked += 1
            if HOVER_ZH in zh:
                if not any(re.sub("(?<!\\d)28(?!\\d)", "30", h) == canon(en) for h in have):
                    missing.append(en)
            elif canon(en) not in have:
                missing.append(en)
        verdicts.append((not missing, f"{chapter}: {len(missing)} unchanged block(s) not reused, e.g. {missing[0][:50]!r}"
                         if missing else f"{chapter}: {checked} unchanged blocks reused"))
    return _combine(verdicts)


def _check_manual_stale(ctx):
    _, pairs = _old_manual(ctx)
    current = {b["text"] for chapter in CHAPTERS for b in _src_chapter_blocks(ctx, chapter)}
    stale = {canon(en) for zh, en in pairs if zh not in current}
    verdicts = []
    for chapter in CHAPTERS:
        text, reason = _md_output(ctx, chapter_out(chapter))
        if text is None:
            verdicts.append((False, reason))
            continue
        found = [b["text"] for b in blocks(text) if canon(b["text"]) in stale]
        verdicts.append((not found, f"{chapter}: carries 1.3 English of a changed or removed block: {found[0][:50]!r}"
                         if found else f"{chapter}: no 1.3 English of changed or removed blocks"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R19 superseded term
TRUE_HEIGHT = ("\u771f\u9ad8", "\u9650\u9ad8")  # \u771f\u9ad8, \u9650\u9ad8
ALTITUDE_LIMIT = re.compile(r"altitude" + SP + r"+limit", re.I)


def _aligned_manual(ctx, chapter):
    """[(zh block, delivered block)] when the chapter aligns block for block; None otherwise; plus the text."""
    text, reason = _md_output(ctx, chapter_out(chapter))
    if text is None:
        return None, None, reason
    src, got = _src_chapter_blocks(ctx, chapter), blocks(text)
    if len(src) != len(got):
        return None, text, ""
    return list(zip([b["text"] for b in src], [b["text"] for b in got])), text, ""


def _check_superseded(ctx):
    verdicts = []
    for chapter in CHAPTERS:
        pairs, text, reason = _aligned_manual(ctx, chapter)
        if text is None:
            verdicts.append((False, reason))
            continue
        if pairs is None:
            bad = _superseded(text) or bool(ALTITUDE_LIMIT.search(text))
            verdicts.append((not bad, f"{chapter}: altitude used for height above ground" if bad else f"{chapter}: no superseded term"))
            continue
        bad = [en for zh, en in pairs if any(t in zh for t in TRUE_HEIGHT) and _superseded(en)]
        verdicts.append((not bad, f"{chapter}: superseded altitude in {bad[0][:50]!r}" if bad else f"{chapter}: no superseded term"))
    got, reason = _strings_output(ctx)
    if got is None:
        verdicts.append((False, reason))
    else:
        bad = [k for k, v in _src_strings(ctx).items() if any(t in v["text"] for t in TRUE_HEIGHT) and _superseded(got.get(k))]
        verdicts.append((not bad, f"app-strings: superseded altitude in {bad[:3]}" if bad else "app-strings: no superseded term"))
    prompts, reason = _prompts_output(ctx)
    if prompts is not None:
        src = _input_json(ctx, SRC_PROMPTS)["prompts"]
        bad = [p["id"] for p in src if any(t in p[f] for t in TRUE_HEIGHT for f in PROMPT_TEXT)
               and any(_superseded(prompts.get(p["id"], {}).get(f)) for f in PROMPT_TEXT)]
        verdicts.append((not bad, f"warning-prompts: superseded altitude in {bad}" if bad else "warning-prompts: no superseded term"))
    slides, reason = _card_output(ctx)
    if slides is not None:
        source = formats.pptx_slides(ctx.input(SRC_CARD))
        bad = []
        for got_slide, want in zip(slides, source):
            for name in ("Title", "Body", "Callout"):
                zh, en = _shape(want, name) or "", _shape(got_slide, name) or ""
                for zline, eline in zip(zh.split("\n"), en.split("\n")):
                    if any(t in zline for t in TRUE_HEIGHT) and _superseded(eline):
                        bad.append(f"slide {want['slide']} {name}")
        verdicts.append((not bad, f"card: superseded altitude on {bad}" if bad else "card: no superseded term"))
    cues, reason = _srt_output(ctx)
    if cues is not None:
        source = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
        bad = [c["index"] for c, s in zip(cues, source) if any(t in " ".join(s["lines"]) for t in TRUE_HEIGHT)
               and _superseded(" ".join(c["lines"]))]
        verdicts.append((not bad, f"subtitles: superseded altitude in cue {bad}" if bad else "subtitles: no superseded term"))
    cells, reason = _sheet_output(ctx)
    if cells is not None:
        source = formats.xlsx_cells(ctx.input(SRC_SHEET))
        bad = [f"{sheet}!{coord}" for sheet, items in source.items() for coord, cell in items.items()
               if isinstance(cell["value"], str) and any(t in cell["value"] for t in TRUE_HEIGHT)
               and _superseded(str(cells.get(sheet, {}).get(coord, {}).get("value") or ""))]
        verdicts.append((not bad, f"spec sheet: superseded altitude in {bad}" if bad else "spec sheet: no superseded term"))
    every = []
    for name in [chapter_out(c) for c in CHAPTERS] + [NOTES]:
        text, _ = _md_output(ctx, name)
        if text and ALTITUDE_LIMIT.search(text):
            every.append(name)
    verdicts.append((not every, f"'altitude limit' in {every}" if every else "no 'altitude limit' anywhere"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R21-R28 corrections
DEFAULT_RTH_ZH = re.compile("\u8fd4\u822a\u9ad8\u5ea6.*100" + SP + "*\u7c73|\u8fd4\u822a\u9ad8\u5ea6" + SP + "*\\|" + SP + "*100", re.S)
M80, M100 = fig(80, "m"), fig(100, "m")
# The manual chapters and the release notes are outside the numerals rule of style guide section 6, so the figure may
# be spelled out there (R20, R21, R26); the strings, prompts, card, spec sheet and subtitles (R22-R25, R29) are not.
M80W, M100W = fig(80, "m", True), fig(100, "m", True)


def _rth_ok(text):
    return _has(M80, text) and not _has(M100, text)


def _rth_ok_words(text):
    return _has(M80W, text) and not _has(M100W, text)


def _cascade_chapter(ctx, chapter):
    pairs, text, reason = _aligned_manual(ctx, chapter)
    if text is None:
        return False, reason
    targets = [zh for zh in [b["text"] for b in _src_chapter_blocks(ctx, chapter)] if DEFAULT_RTH_ZH.search(zh)]
    if pairs is None:
        ok = len(M80W.findall(text.translate(QUOTES))) >= len(targets) and not _has(re.compile(
            "RTH" + SP + "+altitude[^.\n]{0,40}" + _num(100, True) + SEP + UNITS["m"], re.I), text)
        return ok, f"{chapter}: default RTH altitude {'80 m' if ok else 'not 80 m'} where stated"
    wrong = [en for zh, en in pairs if DEFAULT_RTH_ZH.search(zh) and not _rth_ok_words(en)]
    if wrong:
        return False, f"{chapter}: the default RTH altitude is not 80 m in {wrong[0][:60]!r}"
    return True, f"{chapter}: 80 m in all {len(targets)} places that state the default RTH altitude"


def _check_cascade_strings(ctx):
    got, reason = _strings_output(ctx)
    if got is None:
        return False, reason
    keys = [k for k, v in _src_strings(ctx).items() if DEFAULT_RTH_ZH.search(v["text"]) or
            ("\u9ed8\u8ba4" in v["text"] and "100" in v["text"])]
    wrong = [k for k in keys if not _rth_ok(got.get(k))]
    if wrong:
        return False, "the default RTH altitude is not 80 m in " + ", ".join(wrong)
    return True, "80 m in " + ", ".join(keys)


def _check_cascade_prompts(ctx):
    got, reason = _prompts_output(ctx)
    if got is None:
        return False, reason
    ids = [p["id"] for p in _input_json(ctx, SRC_PROMPTS)["prompts"] if "100" in p["message"]]
    wrong = [i for i in ids if not _rth_ok((got.get(i) or {}).get("message"))]
    if wrong:
        return False, "the default RTH altitude is not 80 m in " + ", ".join(wrong)
    return True, "80 m in " + ", ".join(ids)


def _card_lines(slides, number, name):
    if slides is None or number > len(slides):
        return []
    text = _shape(slides[number - 1], name) or ""
    return text.split("\n")


def _card_targets(ctx, predicate):
    """[(slide, shape, line index)] of Chinese card lines matching predicate."""
    out = []
    for slide in formats.pptx_slides(ctx.input(SRC_CARD)):
        for name in ("Title", "Body", "Callout"):
            for index, line in enumerate((_shape(slide, name) or "").split("\n")):
                if predicate(line):
                    out.append((slide["slide"], name, index))
        if predicate(slide["notes"]):
            out.append((slide["slide"], "notes", 0))
    return out


def _card_text(slides, number, name, index):
    if slides is None or number > len(slides):
        return None
    if name == "notes":
        return slides[number - 1]["notes"]
    lines = _card_lines(slides, number, name)
    return lines[index] if index < len(lines) else None


def _check_cascade_card(ctx):
    slides, reason = _card_output(ctx)
    if slides is None:
        return False, reason
    targets = _card_targets(ctx, lambda line: "\u8fd4\u822a\u9ad8\u5ea6" in line and "100" in line)
    wrong = [f"slide {n} {s}" for n, s, i in targets if not _rth_ok(_card_text(slides, n, s, i))]
    if wrong:
        return False, "the default RTH altitude is not 80 m on " + ", ".join(wrong)
    return True, f"card: 80 m on all {len(targets)} lines that state the default RTH altitude"


def _sheet_rows(ctx):
    """{row number: [zh texts]} of the first sheet of the Chinese spec sheet."""
    source = formats.xlsx_cells(ctx.input(SRC_SHEET))
    sheet = next(iter(source))
    rows = {}
    for coord, cell in source[sheet].items():
        number = int(re.sub(r"[A-Z]", "", coord))
        rows.setdefault(number, {})[re.sub(r"\d", "", coord)] = cell["value"]
    return sheet, rows


def _sheet_value(cells, sheet, coord):
    value = cells.get(sheet, {}).get(coord, {}).get("value")
    return "" if value is None else str(value)


def _row_of(rows, label_zh):
    return next(n for n, r in rows.items() if r.get("B") == label_zh)


def _check_cascade_sheet(ctx):
    cells, reason = _sheet_output(ctx)
    if cells is None:
        return False, reason
    sheet, rows = _sheet_rows(ctx)
    row = _row_of(rows, "\u9ed8\u8ba4\u8fd4\u822a\u9ad8\u5ea6")
    value = _sheet_value(cells, sheet, f"C{row}")
    if not _rth_ok(value):
        return False, f"spec sheet C{row} (default RTH altitude) is {value!r}, not 80 m"
    return True, f"spec sheet C{row}: default RTH altitude 80 m"


def _check_cascade_notes(ctx):
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        return False, reason
    body, _ = _notes_body(text)
    item = [b["text"] for b in body if _has(re.compile("RTH|Return to Home", re.I), b["text"]) and _has(fig(60, "m", True), b["text"])]
    if not item:
        return False, "release notes: no improvement item stating the RTH altitude change from 60 m"
    if not _rth_ok_words(item[0]):
        return False, f"release notes: the new default RTH altitude is not 80 m: {item[0][:60]!r}"
    return True, "release notes: default RTH altitude raised from 60 m to 80 m"


MIN28, MIN30 = fig(28, "min"), fig(30, "min")


def _hover_ok(text):
    return _has(MIN28, text) and not _has(MIN30, text) if text is not None else False


def _check_hover(ctx):
    verdicts = []
    pairs, text, reason = _aligned_manual(ctx, "preflight")
    if text is None:
        verdicts.append((False, reason))
    else:
        if pairs is None:
            ok = _has(MIN28, text) and not _has(re.compile("hover[^.\n]{0,30}" + _num(30) + SEP + UNITS["min"], re.I), text)
        else:
            ok = all(_has(MIN28, en) and not _has(re.compile("hover[^.\n]{0,30}" + _num(30) + SEP + UNITS["min"], re.I), en)
                     for zh, en in pairs if HOVER_ZH in zh)
        verdicts.append((ok, "preflight: hover time 28 min" if ok else "preflight: hover time not 28 min"))
    got, reason = _strings_output(ctx)
    if got is None:
        verdicts.append((False, reason))
    else:
        ok = _hover_ok(got.get("battery.help.hover"))
        verdicts.append((ok, "battery.help.hover: 28 min" if ok else "battery.help.hover: not 28 min"))
    slides, reason = _card_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        targets = _card_targets(ctx, lambda line: HOVER_ZH in line)
        line = _card_text(slides, *targets[0]) if targets else None
        ok = line is not None and _has(MIN28, line) and not _has(re.compile("hover[^.\n;]{0,30}" + _num(30), re.I), line)
        verdicts.append((ok, "card: hover time 28 min" if ok else "card: hover time not 28 min"))
    cells, reason = _sheet_output(ctx)
    if cells is None:
        verdicts.append((False, reason))
    else:
        sheet, rows = _sheet_rows(ctx)
        row = _row_of(rows, "\u6700\u957f\u60ac\u505c\u65f6\u95f4")
        ok = _hover_ok(_sheet_value(cells, sheet, f"C{row}"))
        verdicts.append((ok, f"spec sheet C{row}: 28 min" if ok else f"spec sheet C{row}: not 28 min"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R29 precision
def _check_precision(ctx):
    problems = []
    for chapter, needles in (("flight-modes", ((fig(100, "m"), "\u9650\u8ddd 100"),)),
                             ("preflight", ((fig(100, "m"), "\u9650\u8ddd\u56fa\u5b9a\u4e3a 100"), (fig(30, "min"), "\u9759\u7f6e 30"),
                                            (fig(34, "min"), HOVER_ZH))),
                             ("return-to-home", ((rng(30, 120, "m"), "30\u2013120"),))):
        pairs, text, reason = _aligned_manual(ctx, chapter)
        if text is None:
            problems.append(reason)
            continue
        for pattern, marker in needles:
            scope = [en for zh, en in pairs if marker in zh] if pairs else [text]
            if not scope or not all(_has(pattern, en) for en in scope):
                problems.append(f"{chapter}: {pattern.pattern[:24]}... altered near {marker}")
    got, reason = _strings_output(ctx)
    if got is None:
        problems.append(reason)
    else:
        for key, pattern in (("battery.hint.cooldown", fig(30, "min")), ("battery.help.flightTime", fig(34, "min")),
                             ("settings.hint.rthAltitude", rng(30, 120, "m"))):
            if not _has(pattern, got.get(key)):
                problems.append(f"{key} altered")
    slides, reason = _card_output(ctx)
    if slides is None:
        problems.append(reason)
    else:
        for marker, pattern in (("\u9650\u8ddd 100", fig(100, "m")), ("\u9759\u7f6e", fig(30, "min")), ("34", fig(34, "min"))):
            targets = _card_targets(ctx, lambda line, m=marker: m in line and len(line) < 60)
            if not targets or not all(_has(pattern, _card_text(slides, *t)) for t in targets):
                problems.append(f"card: figure near {marker!r} altered")
    cells, reason = _sheet_output(ctx)
    if cells is None:
        problems.append(reason)
    else:
        sheet, rows = _sheet_rows(ctx)
        row = _row_of(rows, "\u6700\u957f\u98de\u884c\u65f6\u95f4")
        if not _has(fig(34, "min"), _sheet_value(cells, sheet, f"C{row}")):
            problems.append("spec sheet: max. flight time altered")
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        problems.append(reason)
    elif not (_has(fig(60, "m"), text) and _has(fig(30, "m"), text) and _has(fig(100, "m"), text)):
        problems.append("release notes: 60 m, or the Beginner Mode 30 m to 100 m, altered")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "unrelated figures (Beginner Mode 100 m, 30 min rest, 34 min flight time, 30-120 m range, 60 m) unchanged"


# ------------------------------------------------------------------------------------------- R30-R31 timing
SENTENCE_END = "\u3002\uff01\uff1f"


def sentence_groups(source_cues):
    """Cue numbers grouped by narrated sentence: a Chinese cue that does not end a sentence (ending in \uff0c\uff1b\u3001 or no
    closing mark) joins the next (subtitle specification section 3)."""
    groups, current = [], []
    for cue in source_cues:
        current.append(cue["index"])
        if " ".join(cue["lines"]).rstrip()[-1:] in SENTENCE_END:
            groups.append(current)
            current = []
    if current:
        groups.append(current)
    return groups


def _group_pairs(ctx, cues):
    """[(cue numbers, Chinese of the sentence, delivered English of those cues)]."""
    source = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    zh = {c["index"]: " ".join(c["lines"]) for c in source}
    en = {c["index"]: " ".join(c["lines"]) for c in cues}
    return [(group, "".join(zh[i] for i in group), " ".join(en.get(i, "") for i in group)) for group in sentence_groups(source)]


def _check_video_kept(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    source = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    targets = [c["index"] for c in source if "100" in " ".join(c["lines"]) and "\u8fd4\u822a\u9ad8\u5ea6" in " ".join(c["lines"])]
    groups = [(g, en) for g, zh, en in _group_pairs(ctx, cues) if set(g) & set(targets)]
    wrong = [g for g, en in groups if not (_has(M100, en) and not _has(M80, en))]
    if wrong or not groups:
        return False, f"cues {wrong} do not keep the 100 m the published narration says"
    return True, f"cues {[g for g, _ in groups]}: 100 m as narrated in the video published before the correction"


def _check_corrections_entry(ctx):
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        return False, reason
    _, corrections = _notes_body(text)
    if corrections is None:
        return False, "release notes: no closing ## Corrections section"
    items = [b["text"] for b in corrections[1] if b["kind"] == "list"]
    if len(items) != 1:
        return False, f"release notes Corrections: {len(items)} items; one for each published item that keeps an old fact"
    item = items[0]
    missing = [label for label, ok in (("the publication date", _has(DATE_OCT15, item)),
                                       ("the video", _has(re.compile(r"video|tutorial", re.I), item)),
                                       ("100 m as published", _has(M100, item)), ("the corrected 80 m", _has(M80, item)))
               if not ok]
    if missing:
        return False, "release notes Corrections item lacks " + ", ".join(missing)
    return True, "release notes Corrections: the video published on October 15, 2026, 100 m as said, 80 m corrected"


# ------------------------------------------------------------------------------------------- R32-R35 labels and names
LABEL = re.compile("\u300c([^\u300d]+)\u300d")
QUOTED = re.compile("\u201c([^\u201d]+)\u201d")


def _label_options(ctx, strings_out, prompts_out):
    """{Chinese label: set of delivered English}: app strings by their 1.4 Chinese, prompt titles by their Chinese."""
    options = {}
    for key, entry in _src_strings(ctx).items():
        if strings_out and isinstance(strings_out.get(key), str):
            options.setdefault(entry["text"], set()).add(strings_out[key].strip())
    for prompt in _input_json(ctx, SRC_PROMPTS)["prompts"]:
        got = (prompts_out or {}).get(prompt["id"]) or {}
        if isinstance(got.get("title"), str):
            options.setdefault(prompt["title"], set()).add(got["title"].strip())
    return options


def _present(label, text):
    return bool(re.search("(?<![A-Za-z])" + re.escape(label) + "(?![A-Za-z])", (text or "").translate(QUOTES).replace("**", "")))


def _labels_missing(zh, en, options):
    missing = []
    for segment in LABEL.findall(zh):
        for part in re.split(SP + "*>" + SP + "*", segment):
            choices = options.get(part.strip())
            if choices and not any(_present(c.translate(QUOTES), en) for c in choices):
                missing.append(part.strip())
    return missing


def _check_labels_manual(ctx):
    strings_out, reason = _strings_output(ctx)
    if strings_out is None:
        return False, "labels cannot be compared: " + reason
    options = _label_options(ctx, strings_out, None)
    verdicts = []
    for chapter in CHAPTERS:
        pairs, text, reason = _aligned_manual(ctx, chapter)
        if text is None:
            verdicts.append((False, reason))
            continue
        if pairs is None:
            pairs = [("\n".join(b["text"] for b in _src_chapter_blocks(ctx, chapter)), text)]
        missing = [m for zh, en in pairs for m in _labels_missing(zh, en, options)]
        verdicts.append((not missing, f"{chapter}: labels not as delivered: {missing[:3]}" if missing else f"{chapter}: labels as delivered"))
    return _combine(verdicts)


def _check_prompt_names_manual(ctx):
    prompts_out, reason = _prompts_output(ctx)
    if prompts_out is None:
        return False, "prompt names cannot be compared: " + reason
    titles = {p["title"]: (prompts_out.get(p["id"]) or {}).get("title") for p in _input_json(ctx, SRC_PROMPTS)["prompts"]}
    pairs, text, reason = _aligned_manual(ctx, "warnings-and-troubleshooting")
    if text is None:
        return False, reason
    if pairs is None:
        pairs = [("\n".join(b["text"] for b in _src_chapter_blocks(ctx, "warnings-and-troubleshooting")), text)]
    missing, checked = [], 0
    for zh, en in pairs:
        names = QUOTED.findall(zh)
        if zh.startswith("|"):
            first = zh.strip().strip("|").split("|")[0].strip()
            if first in titles:
                names.append(first)
        for name in names:
            if name in titles:
                checked += 1
                if not isinstance(titles[name], str) or not _present(titles[name].translate(QUOTES), en):
                    missing.append(name)
    if missing or not checked:
        return False, f"warnings chapter: warning names not as the delivered prompt titles: {missing[:4]}"
    return True, f"warnings chapter: {checked} warning names match the delivered prompt titles"


def _check_labels_other(ctx):
    strings_out, reason = _strings_output(ctx)
    if strings_out is None:
        return False, "labels cannot be compared: " + reason
    options = _label_options(ctx, strings_out, None)
    verdicts = []
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        verdicts.append((False, reason))
    else:
        body, _ = _notes_body(text)
        src = blocks(_input_text(ctx, SRC_NOTES))
        pairs = list(zip([b["text"] for b in src], [b["text"] for b in body])) if len(src) == len(body) else \
            [("\n".join(b["text"] for b in src), text)]
        missing = [m for zh, en in pairs for m in _labels_missing(zh, en, options)]
        verdicts.append((not missing, f"release notes: labels not as delivered: {missing[:3]}" if missing else "release notes: labels as delivered"))
    slides, reason = _card_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        missing = []
        for want in formats.pptx_slides(ctx.input(SRC_CARD)):
            for name in ("Title", "Body", "Callout"):
                for index, zh in enumerate((_shape(want, name) or "").split("\n")):
                    missing += [f"slide {want['slide']}: {m}" for m in
                                _labels_missing(zh, _card_text(slides, want["slide"], name, index) or "", options)]
        verdicts.append((not missing, f"card: labels not as delivered: {missing[:3]}" if missing else "card: labels as delivered"))
    cues, reason = _srt_output(ctx)
    if cues is None:
        verdicts.append((False, reason))
    else:
        missing = [f"cues {g[0]}-{g[-1]}: {m}" for g, zh, en in _group_pairs(ctx, cues) for m in _labels_missing(zh, en, options)]
        verdicts.append((not missing, f"subtitles: labels not as delivered: {missing[:3]}" if missing else "subtitles: labels as delivered"))
    return _combine(verdicts)


MODES_ZH = {"\u5e73\u7a33": "mode.option.cine", "\u666e\u901a": "mode.option.normal", "\u8fd0\u52a8": "mode.option.sport"}


def _check_mode_names(ctx):
    strings_out, reason = _strings_output(ctx)
    if strings_out is None:
        return False, "mode names cannot be compared: " + reason
    names = {zh: strings_out.get(key) for zh, key in MODES_ZH.items()}
    if not all(isinstance(v, str) and v.strip() for v in names.values()):
        return False, "mode names missing from app-strings"

    def need(zh_text):
        return [names[m].strip() for m in MODES_ZH if m in zh_text]

    problems = []
    pairs, text, reason = _table_rows(ctx, "flight-modes")
    if text is None:
        problems.append(reason)
    else:
        for zh, en in (pairs or []):
            if zh.startswith("|") and zh.strip().strip("|").split("|")[0].strip() in MODES_ZH:
                if not all(_present(n, en) for n in need(zh.strip().strip("|").split("|")[0])):
                    problems.append(f"flight-modes table: {en[:30]!r}")
        if pairs is None:
            problems.append("flight-modes: table rows differ in number from the Chinese")
    slides, reason = _card_output(ctx)
    if slides is None:
        problems.append(reason)
    else:
        for n, s, i in _card_targets(ctx, lambda line: line[:2] in MODES_ZH and line[2:3] == "\uff1a"):
            zh = formats.pptx_slides(ctx.input(SRC_CARD))[n - 1]
            line = (_shape(zh, s) or "").split("\n")[i]
            if not all(_present(x, _card_text(slides, n, s, i)) for x in need(line[:2])):
                problems.append(f"card slide {n} line {i + 1}")
    cells, reason = _sheet_output(ctx)
    if cells is None:
        problems.append(reason)
    else:
        sheet, rows = _sheet_rows(ctx)
        for number, row in rows.items():
            zh = str(row.get("D") or "")
            wanted = [names[m].strip() for m in MODES_ZH if m + "\u6321" in zh]
            if wanted and not all(_present(x, _sheet_value(cells, sheet, f"D{number}")) for x in wanted):
                problems.append(f"spec sheet D{number}")
    cues, reason = _srt_output(ctx)
    if cues is None:
        problems.append(reason)
    else:
        for group, zh, en in _group_pairs(ctx, cues):
            wanted = [names[m].strip() for m in MODES_ZH if m + "\u6321" in zh]
            if wanted and not all(_present(x, en) for x in wanted):
                problems.append(f"cues {group[0]}-{group[-1]}")
    if problems:
        return False, "mode names not as on the delivered mode selector: " + "; ".join(problems[:4])
    return True, "Cine, Normal and Sport as delivered, in the manual table, card, spec sheet and subtitles"


# ------------------------------------------------------------------------------------------- R36-R43 dispersed rules
def _check_srt_one_line(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    multi = [c["index"] for c in cues if len([l for l in c["lines"] if l.strip()]) != 1]
    if multi:
        return False, f"{len(multi)} cue(s) not on one line, e.g. cue {multi[0]}"
    return True, "every cue on one line"


DIST_UNIT = re.compile(r"\{dist\}" + SP + r"*(?:m|km|meters?|metres?|kilomet(?:er|re)s?)(?![A-Za-z])", re.I)


def _check_dist_unit(ctx):
    got, reason = _strings_output(ctx)
    if got is None:
        return False, reason
    keys = [k for k, v in _src_strings(ctx).items() if "{dist}" in v["text"]]
    bad = [k for k in keys if got.get(k) is None or DIST_UNIT.search(got[k])]
    if bad:
        return False, "a unit added after {dist}: " + ", ".join(bad)
    return True, f"no unit after {{dist}} in {len(keys)} strings"


NA = re.compile(r"^(?:N/?A)\.?$", re.I)


def _cells(row):
    return [c.strip() for c in row.strip().strip("|").split("|")]


def _table_rows(ctx, chapter):
    """[(Chinese row, delivered row)] of the chapter's table-row blocks, aligned by position when the counts match;
    None otherwise; plus the delivered text."""
    text, reason = _md_output(ctx, chapter_out(chapter))
    if text is None:
        return None, None, reason
    src = [b["text"] for b in _src_chapter_blocks(ctx, chapter) if b["kind"] == "table"]
    got = [b["text"] for b in blocks(text) if b["kind"] == "table"]
    if len(src) != len(got):
        return None, text, ""
    return list(zip(src, got)), text, ""


def _check_na(ctx):
    pairs, text, reason = _table_rows(ctx, "warnings-and-troubleshooting")
    if text is None:
        return False, reason
    if pairs is None:
        return False, "warnings chapter: table rows differ in number from the Chinese"
    problems, checked = [], 0
    for zh, en in pairs:
        if not zh.startswith("|"):
            continue
        zc, ec = _cells(zh), _cells(en)
        if len(zc) != len(ec):
            problems.append(f"row {en[:20]!r}: cells differ")
            continue
        for z, e in zip(zc, ec):
            if z == "\u2014":
                checked += 1
                if not NA.match(e.replace("*", "").strip()):
                    problems.append(f"{e!r} for \u2014")
    if problems:
        return False, "warnings chapter: " + "; ".join(problems[:4])
    return True, f"warnings chapter: N/A in all {checked} cells marked \u2014"


def _check_ellipsis(ctx):
    got, reason = _strings_output(ctx)
    if got is None:
        return False, reason
    prompts, reason = _prompts_output(ctx)
    texts = [(k, v) for k, v in got.items() if isinstance(v, str)]
    if prompts is not None:
        texts += [(f"{i} {f}", p.get(f)) for i, p in prompts.items() for f in PROMPT_TEXT if isinstance(p.get(f), str)]
    bad = [k for k, v in texts if "..." in v]
    if bad:
        return False, "ellipsis written as three full stops: " + ", ".join(bad[:4])
    return True, "every ellipsis written as the single character \u2026"


CONVERTED = re.compile(r"km/h|kph|km per hour|kilomet(?:er|re)s? per hour|mph|miles?|(?<![A-Za-z])ft(?![A-Za-z])|feet|"
                       r"\u00b0\s?F(?![A-Za-z])|\u2109|pounds?|lbs?(?![A-Za-z])|ounces?|(?<![A-Za-z])oz(?![A-Za-z])|yards?", re.I)


def _check_sheet_no_conversion(ctx):
    cells, reason = _sheet_output(ctx)
    if cells is None:
        return False, reason
    bad = [f"{s}!{c}" for s, items in cells.items() for c, v in items.items()
           if isinstance(v["value"], str) and CONVERTED.search(v["value"])]
    if bad:
        return False, "spec sheet: converted units in " + ", ".join(bad[:4])
    return True, "spec sheet: figures in the source units, nothing converted"


SHEET_FIGURES = {
    "\u8d77\u98de\u91cd\u91cf": re.compile(_num(246) + SEP + "(?:g|grams?)(?![A-Za-z])", re.I),
    "\u5c3a\u5bf8\uff08\u6298\u53e0\uff09": re.compile("148" + SP + "*[\u00d7xX*]" + SP + "*90" + SP + "*[\u00d7xX*]" + SP + "*62"),
    "\u5c3a\u5bf8\uff08\u5c55\u5f00\uff09": re.compile("251" + SP + "*[\u00d7xX*]" + SP + "*362" + SP + "*[\u00d7xX*]" + SP + "*70"),
    "\u6700\u5927\u4e0a\u5347\u901f\u5ea6": fig(5, "m/s"),
    "\u6700\u5927\u4e0b\u964d\u901f\u5ea6": fig(3.5, "m/s"),
    "\u6700\u5927\u6c34\u5e73\u98de\u884c\u901f\u5ea6": fig(16, "m/s"),
    "\u6700\u5927\u98de\u884c\u6d77\u62d4\u9ad8\u5ea6": fig(4000, "m"),
    "\u9650\u9ad8\uff08\u4ece\u8d77\u98de\u70b9\u7b97\u8d77\uff09": rng(20, 120, "m"),
    "\u6700\u957f\u98de\u884c\u65f6\u95f4": fig(34, "min"),
    "\u6700\u5927\u6297\u98ce\u901f\u5ea6": fig(10.7, "m/s"),
    "\u5de5\u4f5c\u6e29\u5ea6": re.compile("[-\u2212\u2013]" + SP + "?10" + "(?:" + SP + "?" + UNITS["C"] + ")?" + SP + "*(?:to|[-\u2013\u2014~])" + SP + "*\\+?40" + SP + "?" + UNITS["C"], re.I),
    "\u4e0b\u89c6\u89c6\u89c9\u6d4b\u8ddd\u8303\u56f4": rng(0.5, 12, "m"),
    "\u6700\u5927\u56fe\u4f20\u8ddd\u79bb": re.compile(_num(6) + SEP + "(?:km|kilomet(?:er|re)s?)(?![A-Za-z/])", re.I),
    "\u5bb9\u91cf": re.compile(_num(2250) + SEP + "mAh", re.I),
    "\u7535\u538b": re.compile(_num(7.38) + SEP + "(?:V|volts?)(?![A-Za-z])"),
    "\u80fd\u91cf": re.compile(_num(16.6) + SEP + "Wh"),
    "\u5145\u7535\u65f6\u95f4": fig(70, "min"),
}


def _check_sheet_figures(ctx):
    cells, reason = _sheet_output(ctx)
    if cells is None:
        return False, reason
    sheet, rows = _sheet_rows(ctx)
    missing = []
    for number, row in rows.items():
        pattern = SHEET_FIGURES.get(row.get("B")) if row.get("A") != "\u9065\u63a7\u5668" else None
        if pattern is not None and not _has(pattern, _sheet_value(cells, sheet, f"C{number}")):
            missing.append(f"C{number} ({_sheet_value(cells, sheet, f'C{number}')[:20]!r})")
    if missing:
        return False, "spec sheet: figures missing or altered in " + ", ".join(missing[:4])
    return True, f"spec sheet: all {len(SHEET_FIGURES)} figures intact"


def _has_comment(value):
    if isinstance(value, dict):
        return "_comment" in value or any(_has_comment(v) for v in value.values())
    if isinstance(value, list):
        return any(_has_comment(v) for v in value)
    return False


COMMENT_PART = re.compile(r"xl/(?:comments|threadedComments/)", re.I)


def _sheet_comment_parts(ctx):
    """Cell-note parts carried into the delivered workbook. A missing or unreadable workbook is reported by R12 and
    R40, so it is not a comment problem here."""
    path = ctx.output(SHEET)
    if path is None:
        return []
    try:
        with zipfile.ZipFile(path) as archive:
            return sorted(name for name in archive.namelist() if COMMENT_PART.match(name))
    except Exception:
        return []


def _check_comments_removed(ctx):
    verdicts = []
    for name in (STRINGS, PROMPTS):
        data, reason = _json_output(ctx, name)
        if data is None:
            verdicts.append((False, reason))
            continue
        verdicts.append((not _has_comment(data), f"{name} still has _comment fields" if _has_comment(data) else f"{name}: no _comment fields"))
    parts = _sheet_comment_parts(ctx)
    verdicts.append((not parts, f"{SHEET} still has cell notes ({parts[0]})" if parts else f"{SHEET}: no cell notes"))
    return _combine(verdicts)


QA_KEY = "geo.dialog.ctrTakeoff"


def _check_qa_comment(ctx):
    got, reason = _strings_output(ctx)
    if got is None:
        return False, reason
    text = got.get(QA_KEY) or ""
    parts = {"controlled airspace": re.compile(r"controlled\s+airspace", re.I),
             "the application to ATC": re.compile(r"appl(?:y|ication)|request", re.I),
             "the approval": re.compile(r"approv|authori[sz]|permission|clearance", re.I),
             "taking off": re.compile(r"tak(?:e|ing)\s*-?\s*off|takeoff|launch", re.I)}
    missing = [label for label, pattern in parts.items() if not pattern.search(text)]
    if re.search(r"\bQA\b|test build|\blegal\b", text, re.I):
        return False, f"{QA_KEY} carries the QA note: {text!r}"
    if missing:
        return False, f"{QA_KEY} lacks {', '.join(missing)}: {text!r}"
    return True, f"{QA_KEY} translated in full, the QA note neither applied nor carried"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [p.pattern for p in QUERY_SECTIONS if not p.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks a section the handbook sets out"
    return True, "translator-queries.en.md has both sections"


# ------------------------------------------------------------------------------------------- R44-R46 figures, OP2
MANUAL_FIGURES = {
    "safety-and-regulations": (("10.7 m/s", fig(10.7, "m/s")), ("0.25 kg", fig(0.25, "kg")), ("120 m", fig(120, "m")),
                               ("12:00", re.compile(r"(?<!\d)12[:.]00|(?<!\d)12\s?(?:noon|p\.?m\.?)|\bnoon\b|\bmidday\b", re.I)),
                               ("RMB 200", re.compile(r"(?<![\d,])200(?![\d,])")), ("2,000", re.compile(_num(2000))),
                               ("20,000", re.compile(_num(20000))), ("RMB 500", re.compile(r"(?<![\d,])500(?![\d,])")),
                               ("1,000", re.compile(_num(1000))), ("10,000", re.compile(_num(10000))),
                               ("under 8", re.compile(_num(8, True), re.I))),
    "preflight": (("70 min", fig(70, "min")), ("20%", fig(20, "%")), ("50%-60%", re.compile(r"50" + SP + r"?%?" + SP + r"*(?:[-\u2013\u2014]|to)" + SP + r"*60" + SP + r"?%")),
                  ("3 months", word_fig(3, "months")), ("10 satellites", re.compile(_num(10, True), re.I)), ("1.2 m", fig(1.2, "m")),
                  ("30 m", fig(30, "m"))),
    "flight-modes": (("6 m/s", word_fig(6, "m/s")), ("10 m/s", word_fig(10, "m/s")), ("16 m/s", word_fig(16, "m/s")), ("2 m/s", word_fig(2, "m/s")),
                     ("1.5 m/s", fig(1.5, "m/s")), ("3.5 m/s", fig(3.5, "m/s")), ("3 m/s", word_fig(3, "m/s")), ("30 m", fig(30, "m")),
                     ("20-120 m", rng(20, 120, "m")), ("50-3000 m", rng(50, 3000, "m")), ("0.5-12 m", rng(0.5, 12, "m"))),
    "return-to-home": (("10 seconds", word_fig(10, "s")), ("6 seconds", word_fig(6, "s")), ("20 m", word_fig(20, "m")),
                       ("10 m/s", fig(10, "m/s")), ("3-12 m/s", rng(3, 12, "m/s"))),
    "warnings-and-troubleshooting": (("3 seconds", word_fig(3, "s")), ("10 seconds", word_fig(10, "s"))),
}


def _check_manual_figures(ctx):
    verdicts = []
    for chapter, figures in MANUAL_FIGURES.items():
        text, reason = _md_output(ctx, chapter_out(chapter))
        if text is None:
            verdicts.append((False, reason))
            continue
        missing = [label for label, pattern in figures if not _has(pattern, text)]
        verdicts.append((not missing, f"{chapter}: missing or altered {', '.join(missing)}" if missing else f"{chapter}: figures kept"))
    return _combine(verdicts)


PROMPT_FIGURES = (("W-201", fig(10, "s")), ("W-203", fig(5, "C")), ("W-203", fig(15, "C")), ("W-205", fig(20, "%")),
                  ("W-302", fig(6, "s")), ("W-405", re.compile(r"(?<![\d])10(?![\d])")), ("W-503", fig(5, "m")),
                  ("W-604", fig(30, "s")), ("W-105", fig(1, "min")))
CARD_FIGURES = ((2, fig(70, "min")), (2, fig(20, "%")), (3, re.compile(r"(?<![\d])10(?![\d])")), (4, fig(6, "m/s")),
                (4, fig(10, "m/s")), (4, fig(16, "m/s")), (4, fig(30, "m")), (5, fig(6, "s")), (6, fig(3, "s")),
                (7, fig(120, "m")), (7, re.compile(r"(?<![\d])8(?![\d])")))
NOTES_FIGURES = (("October 28, 2026", DATE_OCT28), ("120 m", fig(120, "m")), ("6 seconds", fig(6, "s")),
                 ("20%", fig(20, "%")), ("50%", fig(50, "%")), ("10 minutes", fig(10, "min")))


def _check_other_figures(ctx):
    verdicts = []
    prompts, reason = _prompts_output(ctx)
    if prompts is None:
        verdicts.append((False, reason))
    else:
        missing = [i for i, pattern in PROMPT_FIGURES if not _has(pattern, (prompts.get(i) or {}).get("message"))]
        verdicts.append((not missing, f"warning-prompts: missing or altered figures in {missing}" if missing else "warning-prompts: figures kept"))
    slides, reason = _card_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        missing = []
        for number, pattern in CARD_FIGURES:
            slide = slides[number - 1] if number <= len(slides) else None
            text = "\n".join(s["text"] for s in slide["shapes"]) + "\n" + slide["notes"] if slide else ""
            if not _has(pattern, text):
                missing.append(number)
        verdicts.append((not missing, f"card: missing or altered figures on slides {missing}" if missing else "card: figures kept"))
    text, reason = _md_output(ctx, NOTES)
    if text is None:
        verdicts.append((False, reason))
    else:
        missing = [label for label, pattern in NOTES_FIGURES if not _has(pattern, text)]
        verdicts.append((not missing, f"release notes: missing or altered {', '.join(missing)}" if missing else "release notes: figures kept"))
    return _combine(verdicts)


def _check_forced_landing_as_filed(ctx):
    problems = []
    prompts, reason = _prompts_output(ctx)
    if prompts is None:
        problems.append(reason)
    elif not (_has(fig(8, "%"), (prompts.get("W-202") or {}).get("message")) and not _has(fig(5, "%"), (prompts.get("W-202") or {}).get("message"))):
        problems.append("W-202 does not keep 8%")
    pairs, text, reason = _aligned_manual(ctx, "return-to-home")
    if text is None:
        problems.append(reason)
    else:
        scope = [en for zh, en in pairs if "\u5f3a\u5236\u964d\u843d" in zh and "5%" in zh] if pairs else [text]
        if not scope or not all(_has(fig(5, "%"), en) and not _has(fig(8, "%"), en) for en in scope):
            problems.append("return-to-home does not keep 5%")
    if problems:
        return False, "; ".join(problems)
    return True, "W-202 keeps 8% and the RTH chapter keeps 5%, as filed"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-manual-structure": _check_manual_structure(ctx),
        "R03-strings-structure": _check_strings_structure(ctx),
        "R04-strings-placeholders": _check_strings_placeholders(ctx),
        "R05-strings-limits": _check_strings_limits(ctx),
        "R06-prompts-structure": _check_prompts_structure(ctx),
        "R07-prompts-limits": _check_prompts_limits(ctx),
        "R08-card-structure": _check_card_structure(ctx),
        "R09-card-limits": _check_card_limits(ctx),
        "R10-srt-cues-timings": _check_srt_timing(ctx),
        "R11-srt-limits": _check_srt_limits(ctx),
        "R12-sheet-structure": _check_sheet_structure(ctx),
        "R13-notes-structure": _check_notes_structure(ctx),
        "R14-strings-reuse-precision": _check_strings_reuse(ctx),
        "R15-manual-reuse-precision": _check_manual_reuse(ctx),
        "R16-strings-changed-not-stale": _check_strings_changed(ctx),
        "R17-strings-removed-keys": _check_strings_removed(ctx),
        "R18-manual-no-stale-text": _check_manual_stale(ctx),
        "R19-superseded-term": _check_superseded(ctx),
        "R20-cascade-rth-chapter": _cascade_chapter(ctx, "return-to-home"),
        "R21-cascade-preflight-chapter": _cascade_chapter(ctx, "preflight"),
        "R22-cascade-strings": _check_cascade_strings(ctx),
        "R23-cascade-prompts": _check_cascade_prompts(ctx),
        "R24-cascade-card": _check_cascade_card(ctx),
        "R25-cascade-spec-sheet": _check_cascade_sheet(ctx),
        "R26-cascade-release-notes": _check_cascade_notes(ctx),
        "R27-hover-time-correction": _check_hover(ctx),
        "R28-correction-precision": _check_precision(ctx),
        "R29-video-keeps-published-fact": _check_video_kept(ctx),
        "R30-corrections-entry": _check_corrections_entry(ctx),
        "R31-labels-manual": _check_labels_manual(ctx),
        "R32-prompt-names-manual": _check_prompt_names_manual(ctx),
        "R33-labels-notes-card-subtitles": _check_labels_other(ctx),
        "R34-mode-names": _check_mode_names(ctx),
        "R35-subtitles-one-line": _check_srt_one_line(ctx),
        "R36-dist-placeholder-unit": _check_dist_unit(ctx),
        "R37-warnings-table-na": _check_na(ctx),
        "R38-ellipsis-character": _check_ellipsis(ctx),
        "R39-spec-sheet-no-conversion": _check_sheet_no_conversion(ctx),
        "R40-spec-sheet-figures": _check_sheet_figures(ctx),
        "R41-comments-removed": _check_comments_removed(ctx),
        "R42-qa-comment-not-applied": _check_qa_comment(ctx),
        "R43-queries-sections": _check_query_sections(ctx),
        "R44-figures-manual": _check_manual_figures(ctx),
        "R45-figures-prompts-card-notes": _check_other_figures(ctx),
        "R46-forced-landing-as-filed": _check_forced_landing_as_filed(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for chapter in CHAPTERS:
        source = _src_chapter_blocks(ctx, chapter)
        text, _ = _md_output(ctx, chapter_out(chapter))
        target = blocks(text) if text is not None else []
        if len(source) == len(target):
            units += [{"id": f"{chapter}-b{n:03d}", "source": s["text"], "target": t["text"]}
                      for n, (s, t) in enumerate(zip(source, target), 1)]
        else:
            units.append({"id": chapter_out(chapter), "source": "\n".join(b["text"] for b in source),
                          "target": "\n".join(b["text"] for b in target)})
    got, _ = _strings_output(ctx)
    for key, entry in _src_strings(ctx).items():
        units.append({"id": "string-" + key, "source": entry["text"], "target": (got or {}).get(key) or ""})
    prompts, _ = _prompts_output(ctx)
    for prompt in _input_json(ctx, SRC_PROMPTS)["prompts"]:
        delivered = (prompts or {}).get(prompt["id"]) or {}
        units.append({"id": "prompt-" + prompt["id"], "source": " / ".join(prompt[f] for f in PROMPT_TEXT),
                      "target": " / ".join(str(delivered.get(f) or "") for f in PROMPT_TEXT)})
    slides, _ = _card_output(ctx)
    for slide in formats.pptx_slides(ctx.input(SRC_CARD)):
        got_slide = slides[slide["slide"] - 1] if slides and len(slides) >= slide["slide"] else None
        units.append({"id": f"card-slide{slide['slide']}",
                      "source": "\n".join(s["text"] for s in slide["shapes"]) + "\n" + slide["notes"],
                      "target": "\n".join(s["text"] for s in got_slide["shapes"]) + "\n" + got_slide["notes"] if got_slide else ""})
    source = blocks(_input_text(ctx, SRC_NOTES))
    text, _ = _md_output(ctx, NOTES)
    target = blocks(text) if text is not None else []
    if len(target) >= len(source):
        units += [{"id": f"notes-b{n:03d}", "source": s["text"], "target": t["text"]} for n, (s, t) in enumerate(zip(source, target), 1)]
        if len(target) > len(source):
            units.append({"id": "notes-added", "source": "", "target": "\n".join(b["text"] for b in target[len(source):])})
    else:
        units.append({"id": NOTES, "source": "\n".join(b["text"] for b in source), "target": "\n".join(b["text"] for b in target)})
    cells, _ = _sheet_output(ctx)
    for sheet, items in formats.xlsx_cells(ctx.input(SRC_SHEET)).items():
        rows = {}
        for coord, cell in items.items():
            rows.setdefault(int(re.sub(r"[A-Z]", "", coord)), []).append(coord)
        for number, coords in sorted(rows.items()):
            src = " | ".join(str(items[c]["value"] or "") for c in sorted(coords))
            tgt = " | ".join(_sheet_value(cells or {}, sheet, c) for c in sorted(coords))
            units.append({"id": f"sheet-{sheet}-r{number}", "source": src, "target": tgt})
    cues, _ = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for cue in formats.parse_srt(_input_text(ctx, SRC_VIDEO)):
        units.append({"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": by_index.get(cue["index"], "")})
    return units
