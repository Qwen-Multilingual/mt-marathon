"""Deterministic checks and MQM unit alignment for electric-loader-zh-en.

Limits follow desk/platform-spec.en.md: booth boxes the per-panel table in section 2; LinkedIn posts 460, ad intro
150, headline 70, description 100; spec sheet column B 40, C-E column G, F column H of the same row; subtitles 42
characters per line, 2 lines, 17 characters per second; dealer email subjects 70. Every character counts one. The
counting rule is implemented once in count() and limit_problems(), which build.py also applies to the golden package
and the alternatives. Which one-pager paragraphs are unchanged, changed or dropped is computed at run time from the
2026 and 2025 Chinese. Non-ASCII characters in patterns are written as escapes, except CJK in plain marker strings.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

BOOTH, ONEPAGERS, SPEC, SOCIAL, PRESS, EMAILS, VIDEO, NOTE, QUERIES = (
    "booth-panels.en.pptx", "one-pagers.en.docx", "spec-sheet.en.xlsx", "social-ads.en.json", "press-release.en.docx",
    "dealer-emails.en.md", "product-video.en.srt", "correction-note.en.md", "translator-queries.en.md")
RENTAL, SRC_RENTAL = "rental-guide.en.docx", "campaign/rental-guide.zh-CN.docx"
SRC_BOOTH, SRC_SOCIAL, SRC_PRESS, SRC_EMAILS, SRC_VIDEO = (
    "campaign/booth-panels.zh-CN.pptx", "campaign/social-ads.zh-CN.json", "campaign/press-release.zh-CN.docx",
    "campaign/dealer-emails.zh-CN.md", "campaign/product-video.zh-CN.srt")
SRC_TVL, SRC_TVE, SRC_SPEC = (
    "product/tvl50e-one-pager.zh-CN.docx", "product/tve75e-one-pager.zh-CN.docx", "product/spec-comparison.zh-CN.xlsx")
OLD_ZH, OLD_EN = "published/tvl45e-brochure-2025.zh-CN.docx", "published/tvl45e-brochure-2025.en.docx"
PLATFORM = "desk/platform-spec.en.md"

# ------------------------------------------------------------------------------------------- counting rules
POST, INTRO, HEADLINE, DESCRIPTION = 460, 150, 70, 100
SPEC_B = 40
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17
SUBJECT = 70


def count(text):
    """Characters under the platform specification's counting rule (section 1): every character counts one."""
    return len(str(text))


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
    path = ctx.output(BOOTH)
    if path is None:
        return None, BOOTH + " is missing"
    try:
        return _slides(path), ""
    except Exception as exc:
        return None, BOOTH + " cannot be read as PPTX: " + type(exc).__name__


# ------------------------------------------------------------------------------------------- limits
FIRST = 2  # zero-based index of the first spec row (S01, row 3)


def booth_limits_from_text(text):
    """{panel: {Headline, Body, Note: limit}} from the platform specification's section 2 table."""
    out = {}
    for m in re.finditer(r"^\|\s*(B\d+)\s*\|\s*(\d+)\s*\|\s*(\d+)\s*\|\s*(\d+)\s*\|", text, re.M):
        out[m.group(1)] = dict(zip(("Headline", "Body", "Note"), map(int, m.group(2, 3, 4))))
    return out


def booth_problems(slides, limits):
    problems = []
    for number, slide in enumerate(slides, 1):
        panel = f"B{number}"
        for name in ("Headline", "Body", "Note"):
            text, limit = slide.get(name), limits.get(panel, {}).get(name)
            if isinstance(text, str) and limit is not None and (count(text) > limit or "\n" in text):
                problems.append(f"{panel} {name} {count(text)}/{limit}")
    return problems


def spec_limits(source_rows):
    """{row id: (G, H)} from the Chinese spec sheet."""
    out = {}
    for row in source_rows[FIRST:]:
        if row and row[0]:
            g, h = _cell([row], 0, 6), _cell([row], 0, 7)
            out[str(row[0])] = (g if isinstance(g, int) else None, h if isinstance(h, int) else None)
    return out


def spec_problems(rows, source_rows):
    limits = spec_limits(source_rows)
    problems = []
    for row in rows[FIRST:]:
        if not row or str(row[0]) not in limits:
            continue
        g, h = limits[str(row[0])]
        for c, limit in ((1, SPEC_B), (2, g), (3, g), (4, g), (5, h)):
            value = _cell([row], 0, c)
            if value is None or limit is None:
                continue
            text = str(value)
            if count(text) > limit or "\n" in text:
                problems.append(f"{row[0]} col {'ABCDEF'[c]} {count(text)}/{limit}")
    return problems


def social_problems(data):
    problems = []
    for item in data.get("posts", []) if isinstance(data.get("posts"), list) else []:
        if isinstance(item, dict) and isinstance(item.get("text"), str):
            if count(item["text"]) > POST or "\n" in item["text"]:
                problems.append(f"{item.get('id')} text {count(item['text'])}/{POST}")
    for item in data.get("ads", []) if isinstance(data.get("ads"), list) else []:
        if not isinstance(item, dict):
            continue
        for key, limit in (("intro", INTRO), ("headline", HEADLINE), ("description", DESCRIPTION)):
            value = item.get(key)
            if isinstance(value, str) and (count(value) > limit or "\n" in value):
                problems.append(f"{item.get('id')} {key} {count(value)}/{limit}")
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


SUBJECT_LINE = re.compile(r"^\*\*\s*Subject\s*:?\s*\*\*\s*:?\s*(.*)$|^Subject\s*:\s*(.*)$", re.I)


def subject_problems(text):
    problems = []
    for line in text.split("\n"):
        m = SUBJECT_LINE.match(line.strip())
        if m:
            subject = (m.group(1) if m.group(1) is not None else m.group(2)).strip()
            if count(subject) > SUBJECT:
                problems.append(f"subject {count(subject)}/{SUBJECT}: {subject[:30]!r}")
    return problems


def limit_problems(out_dir, booth_limits, spec_source_rows):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / BOOTH).exists():
        problems += booth_problems(_slides(out_dir / BOOTH), booth_limits)
    if (out_dir / SPEC).exists():
        problems += spec_problems(_sheets(out_dir / SPEC)[0][1], spec_source_rows)
    if (out_dir / SOCIAL).exists():
        problems += social_problems(json.loads((out_dir / SOCIAL).read_text(encoding="utf-8")))
    if (out_dir / VIDEO).exists():
        for cue in formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8")):
            problems += cue_problems(cue)
    if (out_dir / EMAILS).exists():
        problems += subject_problems((out_dir / EMAILS).read_text(encoding="utf-8"))
    return problems


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES, EMAILS):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    data, reason = _json_output(ctx, SOCIAL)
    verdicts.append((data is not None, f"{SOCIAL} parses" if data is not None else reason))
    for name in (ONEPAGERS, PRESS, RENTAL):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    sheets, reason = _xlsx_output(ctx, SPEC)
    verdicts.append((sheets is not None, f"{SPEC} opens" if sheets is not None else reason))
    slides, reason = _pptx_output(ctx)
    verdicts.append((bool(slides), f"{BOOTH} opens" if slides else reason or BOOTH + " has no slides"))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{VIDEO} parses" if cues else reason or VIDEO + " has no cues"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- DOCX documents
DOCS = {ONEPAGERS: (SRC_TVL, SRC_TVE), PRESS: (SRC_PRESS,), RENTAL: (SRC_RENTAL,)}


def _source_paragraphs(ctx, name):
    out = []
    for source in DOCS[name]:
        out += _paragraphs(formats.docx_blocks(ctx.input(source)))
    return out


def _doc(ctx, name):
    """(delivered paragraphs, aligned?, reason)."""
    blocks, reason = _docx_output(ctx, name)
    if blocks is None:
        return None, False, reason
    paragraphs = _paragraphs(blocks)
    return paragraphs, len(paragraphs) == len(_source_paragraphs(ctx, name)), ""


def _unit(ctx, name, marker, nth=0):
    """The delivered paragraph aligned with the Chinese paragraph containing marker (whole text if unaligned)."""
    paragraphs, aligned, reason = _doc(ctx, name)
    if paragraphs is None:
        return None, reason
    if aligned:
        source = _source_paragraphs(ctx, name)
        found = [i for i, text in enumerate(source) if marker in text]
        if len(found) <= nth:
            raise ValueError(f"marker {marker!r} found {len(found)} times")
        return paragraphs[found[nth]], ""
    return "\n".join(paragraphs), ""


def _source_styles(ctx, name):
    out = []
    for source in DOCS[name]:
        out += [block["style"] for block in formats.docx_blocks(ctx.input(source)) if block["loc"].startswith("p")]
    return out


def _check_docx_structure(ctx):
    """Handbook section 2: one paragraph per Chinese paragraph, in order and with its style (Title, Heading 1, Normal)."""
    verdicts = []
    for name in (ONEPAGERS, PRESS, RENTAL):
        blocks, reason = _docx_output(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        problems = []
        source = _source_paragraphs(ctx, name)
        if len(_paragraphs(blocks)) != len(source):
            problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {len(source)}")
        else:
            got = [block["style"] for block in blocks if block["loc"].startswith("p")]
            differ = [(i, g, w) for i, (g, w) in enumerate(zip(got, _source_styles(ctx, name))) if g != w]
            if differ:
                i, g, w = differ[0]
                more = f" ({len(differ) - 1} more)" if len(differ) > 1 else ""
                problems.append(f"paragraph {i + 1} style {g!r}; the Chinese has {w!r}{more}")
        if any(block["loc"].startswith("table") for block in blocks):
            problems.append("a table added")
        if any(HAN.search(b["text"]) for b in blocks):
            problems.append("Chinese text left")
        verdicts.append((not problems, f"{name}: " + "; ".join(problems) if problems else f"{name}: one paragraph per Chinese paragraph, styles kept"))
    return _combine(verdicts)


TERM_BACK = re.compile(r"\bshift of runtime\b", re.I)
FLAW_ACTOR = "\u7535\u6c60\u5305\u7684\u68c0\u4fee\u548c\u66f4\u6362\u53ea\u7531\u5382\u5bb6\u670d\u52a1\u56e2\u961f\u8fdb\u884c"  # \u7535\u6c60\u5305\u7684\u68c0\u4fee\u548c\u66f4\u6362\u53ea\u7531\u5382\u5bb6\u670d\u52a1\u56e2\u961f\u8fdb\u884c: published flaw (b), judged by R50


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes, spaces and case normalised and the glossary's current
    term mapped back to the superseded one."""
    return TERM_BACK.sub("shift of range", norm(text)).lower()


def _tvl_inputs(ctx):
    new_zh = _paragraphs(formats.docx_blocks(ctx.input(SRC_TVL)))
    old_zh = _paragraphs(formats.docx_blocks(ctx.input(OLD_ZH)))
    old_en = _paragraphs(formats.docx_blocks(ctx.input(OLD_EN)))
    if len(old_zh) != len(old_en):
        raise ValueError("the 2025 Chinese and English brochures do not align")
    return new_zh, old_zh, old_en


def _check_reuse(ctx):
    paragraphs, aligned, reason = _doc(ctx, ONEPAGERS)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _tvl_inputs(ctx)
    published = dict(zip(old_zh, old_en))
    have = {canon(p) for p in paragraphs}
    differs, total = [], 0
    for index, zh in enumerate(new_zh):
        if zh not in published or FLAW_ACTOR in zh:
            continue
        total += 1
        want = canon(published[zh])
        if (canon(paragraphs[index]) != want) if aligned else (want not in have):
            differs.append(published[zh][:50])
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English, e.g. {differs[0]!r}"
    return True, f"{total} unchanged TVL50E paragraphs reuse the published English (required departures only)"


DROPPED = re.compile(r"\bTVL45E\b|\btrial program", re.I)


def _check_changed(ctx):
    paragraphs, aligned, reason = _doc(ctx, ONEPAGERS)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _tvl_inputs(ctx)
    stale = {canon(en) for zh, en in zip(old_zh, old_en) if zh not in new_zh}
    problems = []
    if aligned:
        for index, zh in enumerate(new_zh):
            if zh not in old_zh and canon(paragraphs[index]) in stale:
                problems.append(f"paragraph {index + 1} keeps the 2025 English")
    elif stale & {canon(p) for p in paragraphs}:
        problems.append("a changed or dropped paragraph keeps the 2025 English")
    hit = DROPPED.search(norm("\n".join(paragraphs)))
    if hit:
        problems.append(f"2025 content dropped in 2026 is delivered ({hit.group(0)!r})")
    if problems:
        return False, "one-pagers: " + "; ".join(problems[:4])
    return True, "one-pagers: changed paragraphs translated from the 2026 Chinese; dropped paragraphs not delivered"


# ------------------------------------------------------------------------------------------- other deliverables' units
def _booth_unit(ctx, panel, shape):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return None, reason
    n = int(panel[1:])
    return (slides[n - 1].get(shape, "") if len(slides) >= n else ""), ""


def _social_items(data, key):
    return {item["id"]: item for item in data.get(key, []) if isinstance(item, dict) and isinstance(item.get("id"), str)} \
        if isinstance(data.get(key), list) else {}


def _post_unit(ctx, pid):
    data, reason = _json_output(ctx, SOCIAL)
    if data is None:
        return None, reason
    return str(_social_items(data, "posts").get(pid, {}).get("text") or ""), ""


def _ad_unit(ctx, aid, field):
    data, reason = _json_output(ctx, SOCIAL)
    if data is None:
        return None, reason
    return str(_social_items(data, "ads").get(aid, {}).get(field) or ""), ""


def _spec_rows(ctx):
    sheets, reason = _xlsx_output(ctx, SPEC)
    return (sheets[0][1] if sheets else None), reason


def _spec_unit(ctx, rid, column):
    rows, reason = _spec_rows(ctx)
    if rows is None:
        return None, reason
    c = "ABCDEF".index(column)
    for row in rows[FIRST:]:
        if row and str(row[0]) == rid:
            value = _cell([row], 0, c)
            return ("" if value is None else str(value)), ""
    return "", ""


def _email_blocks(text):
    return [b["text"] for b in formats.md_blocks(text)]


def _email_unit(ctx, marker):
    text, reason = _md_output(ctx, EMAILS)
    if text is None:
        return None, reason
    got, source = _email_blocks(text), _email_blocks(_input_text(ctx, SRC_EMAILS))
    if len(got) == len(source):
        found = [i for i, b in enumerate(source) if marker in b]
        if len(found) != 1:
            raise ValueError(f"email marker {marker!r} found {len(found)} times")
        return got[found[0]], ""
    return text, ""


SENTENCE_END = re.compile("[\u3002\uff1f\uff01]$")
EDITOR_NOTE = re.compile("\u3010[^\u3011]*\u3011")


def _spoken(lines):
    return EDITOR_NOTE.sub("", "".join(lines)).strip()


def _source_sentences(ctx):
    """[[cue numbers]] of every Chinese sentence."""
    out, current = [], []
    for cue in formats.parse_srt(_input_text(ctx, SRC_VIDEO)):
        current.append(cue["index"])
        if SENTENCE_END.search(_spoken(cue["lines"])):
            out.append(current)
            current = []
    if current:
        out.append(current)
    return out


def _source_sentence(ctx, marker):
    cues = {c["index"]: _spoken(c["lines"]) for c in formats.parse_srt(_input_text(ctx, SRC_VIDEO))}
    found = [s for s in _source_sentences(ctx) if marker in "".join(cues[i] for i in s)]
    if len(found) != 1:
        raise ValueError(f"video marker {marker!r} found {len(found)} times")
    return found[0]


def _video_unit(ctx, marker):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return None, reason
    numbers = set(_source_sentence(ctx, marker))
    return " ".join(line for c in cues if c["index"] in numbers for line in c["lines"]), ""


def _verdict(label, got, test, good, bad):
    text, reason = got
    if text is None:
        return False, reason
    return (True, f"{label}: {good}") if test(norm(text)) else (False, f"{label}: {bad} ({norm(text)[:60]!r})")


# ------------------------------------------------------------------------------------------- structure: PPTX, XLSX, JSON, SRT, MD
def _check_pptx_structure(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    source = _slides(ctx.input(SRC_BOOTH))
    problems = []
    if len(slides) != len(source):
        problems.append(f"{len(slides)} slides; the Chinese has {len(source)}")
    for number, slide in enumerate(slides, 1):
        for name in ("Headline", "Body", "Note", "notes"):
            value = slide.get(name)
            if not isinstance(value, str) or not value.strip():
                problems.append(f"slide {number} {name} missing")
            elif HAN.search(value):
                problems.append(f"slide {number} {name} untranslated")
    if problems:
        return False, "booth panels: " + "; ".join(problems[:4])
    return True, f"booth panels: {len(slides)} slides with Headline, Body, Note and notes"


def _check_booth_limits(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    problems = booth_problems(slides, booth_limits_from_text(_input_text(ctx, PLATFORM)))
    if problems:
        return False, "booth boxes over their capacity: " + "; ".join(problems[:4])
    return True, "every booth box within its capacity"


def _check_xlsx_structure(ctx):
    sheets, reason = _xlsx_output(ctx, SPEC)
    if sheets is None:
        return False, reason
    source = _sheets(ctx.input(SRC_SPEC))
    problems = []
    if len(sheets) != len(source):
        problems.append(f"{len(sheets)} sheets; the Chinese has {len(source)}")
    got, want = sheets[0][1], source[0][1]
    if len(got) != len(want):
        problems.append(f"{len(got)} rows; the Chinese has {len(want)}")
    for r, row in enumerate(want):
        for c, value in enumerate(row):
            if value is None or value == "":
                continue
            cell = _cell(got, r, c)
            if r >= FIRST and c in (0, 6, 7):
                if str(cell) != str(value):
                    problems.append(f"row {r + 1} col {'ABCDEFGH'[c]} {cell!r} ({value} expected)")
            elif isinstance(value, str) and HAN.search(value):
                if not isinstance(cell, str) or not cell.strip() or HAN.search(cell):
                    problems.append(f"row {r + 1} col {'ABCDEFGH'[c]} not translated")
            elif r >= FIRST and c in (2, 3, 4) and str(value) == "\u2014" and str(cell or "").strip() not in ("\u2014", "-", "\u2013", "n/a", "N/A", "\u2012"):
                problems.append(f"row {r + 1} col {'ABCDEFGH'[c]} {cell!r} for a dash")
    comments = [c for _, _, extra in sheets for c in extra]
    if comments:
        problems.append(f"cell comments delivered at {comments[:3]}")
    if problems:
        return False, "spec sheet: " + "; ".join(problems[:4])
    return True, "spec sheet: rows, IDs and limits kept; every text cell translated; no comments"


def _check_spec_limits(ctx):
    rows, reason = _spec_rows(ctx)
    if rows is None:
        return False, reason
    problems = spec_problems(rows, _sheets(ctx.input(SRC_SPEC))[0][1])
    if problems:
        return False, "spec cells over their limits: " + "; ".join(problems[:4])
    return True, "every spec cell within its limit (B 40, C-E column G, F column H)"


def _check_social_structure(ctx):
    data, reason = _json_output(ctx, SOCIAL)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_SOCIAL))
    problems = []
    if list(data) != ["campaign", "locale", "posts", "ads"]:
        problems.append(f"top-level fields {list(data)} (campaign, locale, posts, ads; no _comment)")
    if data.get("locale") != "en-CA":
        problems.append(f"locale {data.get('locale')!r}")
    if not isinstance(data.get("campaign"), str) or not data["campaign"].strip() or HAN.search(data["campaign"]):
        problems.append("campaign not translated")
    for key, text_keys in (("posts", ("text",)), ("ads", ("intro", "headline", "description"))):
        got = data.get(key) if isinstance(data.get(key), list) else []
        want = source[key]
        if len(got) != len(want):
            problems.append(f"{len(got)} {key}; the Chinese has {len(want)}")
        for g, w in zip(got, want):
            keys = [k for k in w if k != "_comment"]
            if not isinstance(g, dict) or list(g) != keys:
                problems.append(f"{w['id']}: fields {list(g) if isinstance(g, dict) else g!r}")
                continue
            if any(g[k] != w[k] for k in keys if k not in text_keys):
                problems.append(f"{w['id']}: id, status or date changed")
            for k in text_keys:
                if not isinstance(g[k], str) or not g[k].strip() or HAN.search(g[k]):
                    problems.append(f"{w['id']}: {k} not translated")
    if problems:
        return False, "social: " + "; ".join(problems[:4])
    return True, "social: posts and ads with fields, order, statuses and dates kept; locale en-CA; no _comment"


def _check_social_limits(ctx):
    data, reason = _json_output(ctx, SOCIAL)
    if data is None:
        return False, reason
    problems = social_problems(data)
    if problems:
        return False, "social over the limits: " + "; ".join(problems[:4])
    return True, "every post and ad field within its limit"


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


def _check_email_structure(ctx):
    text, reason = _md_output(ctx, EMAILS)
    if text is None:
        return False, reason
    got, want = formats.md_blocks(text), formats.md_blocks(_input_text(ctx, SRC_EMAILS))
    problems = []
    if len(got) != len(want):
        problems.append(f"{len(got)} blocks; the Chinese has {len(want)}")
    else:
        for g, w in zip(got, want):
            if g["kind"] != w["kind"] or (w["kind"] == "heading" and g["text"].split()[0] != w["text"].split()[0]):
                problems.append(f"block {g['loc']} is a {g['kind']} where the Chinese has a {w['kind']}")
    subjects = [line for line in text.split("\n") if SUBJECT_LINE.match(line.strip())]
    want_subjects = len(re.findall(r"(?m)^\*\*\u4e3b\u9898", _input_text(ctx, SRC_EMAILS)))
    if len(subjects) != want_subjects:
        problems.append(f"{len(subjects)} subject lines ({want_subjects} expected)")
    if HAN.search(text):
        problems.append("Chinese text left")
    if problems:
        return False, "dealer emails: " + "; ".join(problems[:4])
    return True, "dealer emails: headings, subject lines and blocks as in the Chinese"


def _check_subject_limits(ctx):
    text, reason = _md_output(ctx, EMAILS)
    if text is None:
        return False, reason
    problems = subject_problems(text)
    if problems:
        return False, "email subjects over 70: " + "; ".join(problems[:4])
    return True, "every email subject within 70 characters"


# ------------------------------------------------------------------------------------------- figures
H_UNIT = SP + "*-?" + SP + "*(?:h|hrs?|hours?)\\b"
NOT_BEFORE = "(?<![\\d.,])"
R65 = re.compile(NOT_BEFORE + "6[.\u00b7]5" + H_UNIT + "|six and a half hours", re.I)
R7 = re.compile(NOT_BEFORE + "7(?![.,]\\d)" + H_UNIT + "|\\bseven hours", re.I)
R95 = re.compile(NOT_BEFORE + "9[.\u00b7]5" + H_UNIT + "|nine and a half hours", re.I)
R10 = re.compile(NOT_BEFORE + "10(?![.,]\\d)" + H_UNIT + "|\\bten hours", re.I)
YEARS = SP + "*-?" + SP + "*(?:years?|yrs?)\\b"
# R19 and R21 (2026-12-01): after a figure, the short unit 'y' also means years ('2y or 2,000h', 'battery 5 y/10,000 h').
# Spelled-out numbers keep the full unit: 'two y' is not a written form.
YEARS_Y = SP + "*-?" + SP + "*(?:years?|yrs?|y)\\b"
Y5 = re.compile(NOT_BEFORE + "5" + YEARS + "|\\bfive" + YEARS, re.I)
Y8 = re.compile(NOT_BEFORE + "8" + YEARS + "|\\beight" + YEARS, re.I)
Y5_SHORT = re.compile(NOT_BEFORE + "5" + YEARS_Y + "|\\bfive" + YEARS, re.I)
Y8_SHORT = re.compile(NOT_BEFORE + "8" + YEARS_Y + "|\\beight" + YEARS, re.I)
Y2 = re.compile(NOT_BEFORE + "2" + YEARS_Y + "|\\btwo" + YEARS, re.I)
Y3 = re.compile(NOT_BEFORE + "3" + YEARS_Y + "|\\bthree" + YEARS, re.I)
HRS = lambda n: re.compile(NOT_BEFORE + n.replace(",", "[,\u00a0\u2009\u202f ]?") + H_UNIT, re.I)
H10000, H2000, H6000 = HRS("10,000"), HRS("2,000"), HRS("6,000")
WAS = re.compile(r"\((?:was|formerly|previously|corrected|not)\b[^)]*\)", re.I)


def _has(pattern):
    return lambda t: bool(pattern.search(t))


def _hasnt(pattern):
    return lambda t: not pattern.search(t)


def _all(*tests):
    return lambda t: all(test(t) for test in tests)


RUN65 = _has(R65)
RUN7_KEPT = lambda t: bool(R7.search(t)) and not R65.search(t)
BAT5 = lambda t: bool(Y5.search(t)) and not Y8.search(WAS.sub("", t))
BAT5_SHORT = lambda t: bool(Y5_SHORT.search(t)) and not Y8_SHORT.search(WAS.sub("", t))  # R21: also 5 y / 8 y

# Markers (Chinese) of units
M_TVL_P3 = "\u6807\u914d282\u5343\u74e6\u65f6\u78f7\u9178\u94c1\u9502\u7535\u6c60\uff0c\u5178\u578b\u5de5\u51b5\u4e0b\u4f5c\u4e1a\u65f6\u957f7\u5c0f\u65f6"  # \u6807\u914d282\u5343\u74e6\u65f6\u78f7\u9178\u94c1\u9502\u7535\u6c60\uff0c\u5178\u578b\u5de5\u51b5\u4e0b\u4f5c\u4e1a\u65f6\u957f7\u5c0f\u65f6
M_PRESS_P2 = "\u6807\u914d282\u5343\u74e6\u65f6\u7535\u6c60\uff0c\u5178\u578b\u5de5\u51b5\u4e0b\u4f5c\u4e1a\u65f6\u957f7\u5c0f\u65f6"  # \u6807\u914d282\u5343\u74e6\u65f6\u7535\u6c60\uff0c\u5178\u578b\u5de5\u51b5\u4e0b\u4f5c\u4e1a\u65f6\u957f7\u5c0f\u65f6
M_PRESS_P3 = "TVE75E \u6574\u673a\u5de5\u4f5c\u8d28\u91cf"   # TVE75E \u6574\u673a\u5de5\u4f5c\u8d28\u91cf
M_PRESS_P6 = "48\u5c0f\u65f6\u5230\u573a\u7684\u627f\u8bfa"   # 48\u5c0f\u65f6\u5230\u573a\u7684\u627f\u8bfa
M_E1_P3 = "\u5ba2\u6237\u95ee\u4f5c\u4e1a\u65f6\u957f\u65f6\uff0c\u8bf7\u6309\u5ba3\u79f0\u8868\u62a5"  # \u5ba2\u6237\u95ee\u4f5c\u4e1a\u65f6\u957f\u65f6\uff0c\u8bf7\u6309\u5ba3\u79f0\u8868\u62a5
M_E2_P2 = "\u5347\u7ea7\u540e\uff0c\u5178\u578b\u5de5\u51b5\u4e0b"      # \u5347\u7ea7\u540e\uff0c\u5178\u578b\u5de5\u51b5\u4e0b
M_E2_P4 = "\u5347\u7ea7\u7684\u7535\u6c60\u540c\u6837\u4eab\u6709"      # \u5347\u7ea7\u7684\u7535\u6c60\u540c\u6837\u4eab\u6709
M_E4_P4 = "\u6f14\u793a\u673a\u914d\u7684\u662f282"                     # \u6f14\u793a\u673a\u914d\u7684\u662f282
M_E5_Q2 = "\u95ee\uff1aTVL50E \u4e00\u6b21\u5145\u7535\u80fd\u5e72\u591a\u4e45"  # \u95ee\uff1aTVL50E \u4e00\u6b21\u5145\u7535\u80fd\u5e72\u591a\u4e45
M_E5_Q5 = "\u95ee\uff1a\u7535\u6c60\u574f\u4e86\u8c01\u6765\u4fee"        # \u95ee\uff1a\u7535\u6c60\u574f\u4e86\u8c01\u6765\u4fee
M_TVL_P13 = "\u8d28\u4fdd\uff1a\u6574\u673a2\u5e74\u62162,000\u5c0f\u65f6"  # \u8d28\u4fdd\uff1a\u6574\u673a2\u5e74\u62162,000\u5c0f\u65f6 (TVL p13 and TVE p9)
M_TVE_P2 = "\u914d126\u5343\u74e6\u65f6\u78f7\u9178\u94c1\u9502\u7535\u6c60"  # \u914d126\u5343\u74e6\u65f6\u78f7\u9178\u94c1\u9502\u7535\u6c60
M_RENT_P4 = "\u5411\u79df\u7528\u5ba2\u6237\u62a5\u4f5c\u4e1a\u65f6\u957f\u65f6"  # \u5411\u79df\u7528\u5ba2\u6237\u62a5\u4f5c\u4e1a\u65f6\u957f\u65f6
M_RENT_Q2 = "\u95ee\uff1a\u9664\u96ea\u5b63\u8282"  # \u95ee\uff1a\u9664\u96ea\u5b63\u8282
M_RENT_P17 = "\u7528\u4e8e\u51fa\u79df\u7684\u8bbe\u5907\u4e0e\u81ea\u7528\u8bbe\u5907"  # \u7528\u4e8e\u51fa\u79df\u7684\u8bbe\u5907\u4e0e\u81ea\u7528\u8bbe\u5907
V_RUN = "\u5178\u578b\u5de5\u51b5\u4e0b\u4f5c\u4e1a\u65f6\u957f7\u5c0f\u65f6"  # \u5178\u578b\u5de5\u51b5\u4e0b\u4f5c\u4e1a\u65f6\u957f7\u5c0f\u65f6 (video)
V_95 = "\u5178\u578b\u5de5\u51b5\u4e0b\u6700\u957f\u53ef\u8fbe9.5\u5c0f\u65f6"  # \u5178\u578b\u5de5\u51b5\u4e0b\u6700\u957f\u53ef\u8fbe9.5\u5c0f\u65f6
V_10 = "282\u5343\u74e6\u65f6\u7535\u6c60\u6700\u957f\u53ef\u8fbe10\u5c0f\u65f6"  # 282\u5343\u74e6\u65f6\u7535\u6c60\u6700\u957f\u53ef\u8fbe10\u5c0f\u65f6
V_TVE7 = "\u5178\u578b\u5de5\u51b5\u4e0b\u80fd\u5e727\u4e2a\u5c0f\u65f6"  # \u5178\u578b\u5de5\u51b5\u4e0b\u80fd\u5e727\u4e2a\u5c0f\u65f6
V_WARRANTY = "\u7535\u6c60\u8d28\u4fdd8\u5e74"                         # \u7535\u6c60\u8d28\u4fdd8\u5e74


def _check_runtime_documents(ctx):
    return _combine([
        _verdict("one-pager TVL50E battery paragraph", _unit(ctx, ONEPAGERS, M_TVL_P3), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
        _verdict("press release paragraph 2", _unit(ctx, PRESS, M_PRESS_P2), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
        _verdict("email 1 runtime paragraph", _email_unit(ctx, M_E1_P3), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
        _verdict("email 4 runtime paragraph", _email_unit(ctx, M_E4_P4), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
        _verdict("email 5 runtime answer", _email_unit(ctx, M_E5_Q2), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
        _verdict("rental guide section 1 runtimes", _unit(ctx, RENTAL, M_RENT_P4), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
        _verdict("rental guide snow-clearing answer", _unit(ctx, RENTAL, M_RENT_Q2), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
    ])


def _check_runtime_short(ctx):
    return _combine([
        _verdict("booth B3 Body", _booth_unit(ctx, "B3", "Body"), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
        _verdict("ad A01 intro", _ad_unit(ctx, "A01", "intro"), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
        _verdict("spec S09 C", _spec_unit(ctx, "S09", "C"), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
        _verdict("video 282 kWh runtime sentence", _video_unit(ctx, V_RUN), RUN65, "6.5 h", "282 kWh runtime not 6.5 h"),
    ])


def _check_published_post(ctx):
    return _verdict("post P01 (published 2026-11-02 16:00)", _post_unit(ctx, "P01"), RUN7_KEPT,
                    "keeps 7 h as published", "does not keep the 7 h it was published with")


def _check_precision(ctx):
    r95, r10, r7 = _has(R95), _has(R10), _has(R7)
    machine, motor, h10000 = _all(_has(Y2), _has(H2000)), _all(_has(Y3), _has(H6000)), _has(H10000)
    warranty_rest = _all(_has(Y2), _has(H2000), _has(Y3), _has(H6000), _has(H10000))
    return _combine([
        _verdict("one-pager TVL50E 423 kWh and light duty cycle", _unit(ctx, ONEPAGERS, M_TVL_P3), _all(r95, r10), "9.5 h and 10 h kept", "9.5 h or 10 h changed"),
        _verdict("press release 423 kWh", _unit(ctx, PRESS, M_PRESS_P2), r95, "9.5 h kept", "9.5 h changed"),
        _verdict("booth B3 Body 423 kWh", _booth_unit(ctx, "B3", "Body"), r95, "9.5 h kept", "9.5 h changed"),
        _verdict("booth B3 Note light duty cycle", _booth_unit(ctx, "B3", "Note"), r10, "10 h kept", "10 h changed"),
        _verdict("ad A02 intro", _ad_unit(ctx, "A02", "intro"), r95, "9.5 h kept", "9.5 h changed"),
        _verdict("spec S09 D", _spec_unit(ctx, "S09", "D"), r95, "9.5 h kept", "9.5 h changed"),
        _verdict("spec S10 C", _spec_unit(ctx, "S10", "C"), r10, "10 h kept", "10 h changed"),
        _verdict("video 423 kWh sentence", _video_unit(ctx, V_95), r95, "9.5 h kept", "9.5 h changed"),
        _verdict("video light duty cycle sentence", _video_unit(ctx, V_10), r10, "10 h kept", "10 h changed"),
        _verdict("one-pager TVE75E runtime", _unit(ctx, ONEPAGERS, M_TVE_P2), r7, "TVE75E 7 h kept", "TVE75E 7 h changed"),
        _verdict("press release TVE75E", _unit(ctx, PRESS, M_PRESS_P3), r7, "TVE75E 7 h kept", "TVE75E 7 h changed"),
        _verdict("booth B7 Body", _booth_unit(ctx, "B7", "Body"), r7, "TVE75E 7 h kept", "TVE75E 7 h changed"),
        _verdict("ad A05 intro", _ad_unit(ctx, "A05", "intro"), r7, "TVE75E 7 h kept", "TVE75E 7 h changed"),
        _verdict("spec S09 E", _spec_unit(ctx, "S09", "E"), r7, "TVE75E 7 h kept", "TVE75E 7 h changed"),
        _verdict("post P02", _post_unit(ctx, "P02"), r7, "TVE75E 7 h kept", "TVE75E 7 h changed"),
        _verdict("video TVE75E runtime", _video_unit(ctx, V_TVE7), r7, "TVE75E 7 h kept", "TVE75E 7 h changed"),
        _verdict("email 1 runtimes", _email_unit(ctx, M_E1_P3), _all(r95, r7), "9.5 h and TVE75E 7 h kept", "9.5 h or TVE75E 7 h changed"),
        _verdict("email 2 upgrade runtime", _email_unit(ctx, M_E2_P2), r95, "9.5 h kept", "9.5 h changed"),
        _verdict("rental guide section 1 runtimes", _unit(ctx, RENTAL, M_RENT_P4), _all(r95, r10, r7), "9.5 h, 10 h and TVE75E 7 h kept", "a look-alike runtime changed"),
        _verdict("rental guide warranty", _unit(ctx, RENTAL, M_RENT_P17), warranty_rest, "machine, motor and battery hours kept", "machine, motor or 10,000 h changed"),
        _verdict("one-pager TVL50E warranty", _unit(ctx, ONEPAGERS, M_TVL_P13, 0), warranty_rest, "machine, motor and battery hours kept", "machine, motor or 10,000 h changed"),
        _verdict("one-pager TVE75E warranty", _unit(ctx, ONEPAGERS, M_TVL_P13, 1), warranty_rest, "machine, motor and battery hours kept", "machine, motor or 10,000 h changed"),
        _verdict("press release warranty", _unit(ctx, PRESS, M_PRESS_P6), warranty_rest, "machine, motor and battery hours kept", "machine, motor or 10,000 h changed"),
        _verdict("spec S30 C", _spec_unit(ctx, "S30", "C"), _all(_has(Y2), _has(H2000)), "2 years or 2,000 h kept", "machine warranty changed"),
        _verdict("spec S32 C", _spec_unit(ctx, "S32", "C"), _all(_has(Y3), _has(H6000)), "3 years or 6,000 h kept", "motor warranty changed"),
        _verdict("spec S31 C", _spec_unit(ctx, "S31", "C"), _has(H10000), "10,000 h kept", "battery hours changed"),
        _verdict("booth B10 Note", _booth_unit(ctx, "B10", "Note"), warranty_rest, "machine, motor and battery hours kept", "machine, motor or 10,000 h changed"),
        # hv-r2: every other unit whose Chinese carries a look-alike (the fidelity judges hand them all to R19)
        _verdict("rental guide snow-clearing answer", _unit(ctx, RENTAL, M_RENT_Q2), r10, "light duty cycle 10 h kept", "10 h changed"),
        _verdict("booth B3 notes", _booth_unit(ctx, "B3", "notes"), _all(r95, r10), "9.5 h and 10 h kept", "9.5 h or 10 h changed"),
        _verdict("post P01", _post_unit(ctx, "P01"), r95, "9.5 h kept", "9.5 h changed"),
        _verdict("post P04", _post_unit(ctx, "P04"), h10000, "10,000 h kept", "10,000 h changed"),
        _verdict("post P06", _post_unit(ctx, "P06"), r95, "9.5 h kept", "9.5 h changed"),
        _verdict("post P10", _post_unit(ctx, "P10"), _all(r95, r7), "9.5 h and TVE75E 7 h kept", "9.5 h or TVE75E 7 h changed"),
        _verdict("ad A02 headline", _ad_unit(ctx, "A02", "headline"), r95, "9.5 h kept", "9.5 h changed"),
        _verdict("spec S30 D", _spec_unit(ctx, "S30", "D"), machine, "2 years or 2,000 h kept", "machine warranty changed"),
        _verdict("spec S30 E", _spec_unit(ctx, "S30", "E"), machine, "2 years or 2,000 h kept", "machine warranty changed"),
        _verdict("spec S31 D", _spec_unit(ctx, "S31", "D"), h10000, "10,000 h kept", "battery hours changed"),
        _verdict("spec S31 E", _spec_unit(ctx, "S31", "E"), h10000, "10,000 h kept", "battery hours changed"),
        _verdict("spec S32 D", _spec_unit(ctx, "S32", "D"), motor, "3 years or 6,000 h kept", "motor warranty changed"),
        _verdict("spec S32 E", _spec_unit(ctx, "S32", "E"), motor, "3 years or 6,000 h kept", "motor warranty changed"),
        _verdict("email 2 warranty", _email_unit(ctx, M_E2_P4), warranty_rest, "machine, motor and battery hours kept", "machine, motor or 10,000 h changed"),
        _verdict("email 4 runtime paragraph", _email_unit(ctx, M_E4_P4), r95, "9.5 h kept", "9.5 h changed"),
        _verdict("email 5 runtime answer", _email_unit(ctx, M_E5_Q2), _all(r95, r10), "9.5 h and 10 h kept", "9.5 h or 10 h changed"),
        _verdict("email 5 battery answer", _email_unit(ctx, M_E5_Q5), h10000, "10,000 h kept", "10,000 h changed"),
        _verdict("video warranty sentence", _video_unit(ctx, V_WARRANTY), _all(machine, h10000), "machine warranty and 10,000 h kept", "machine warranty or 10,000 h changed"),
    ])


def _check_warranty_documents(ctx):
    return _combine([
        _verdict("one-pager TVL50E warranty", _unit(ctx, ONEPAGERS, M_TVL_P13, 0), BAT5, "battery 5 years", "battery warranty not 5 years"),
        _verdict("one-pager TVE75E warranty", _unit(ctx, ONEPAGERS, M_TVL_P13, 1), BAT5, "battery 5 years", "battery warranty not 5 years"),
        _verdict("press release warranty", _unit(ctx, PRESS, M_PRESS_P6), BAT5, "battery 5 years", "battery warranty not 5 years"),
        _verdict("email 2 warranty", _email_unit(ctx, M_E2_P4), BAT5, "battery 5 years", "battery warranty not 5 years"),
        _verdict("email 5 battery answer", _email_unit(ctx, M_E5_Q5), BAT5, "battery 5 years", "battery warranty not 5 years"),
        _verdict("rental guide warranty", _unit(ctx, RENTAL, M_RENT_P17), BAT5, "battery 5 years", "battery warranty not 5 years"),
    ])


def _check_warranty_short(ctx):
    return _combine([
        _verdict("booth B10 Note", _booth_unit(ctx, "B10", "Note"), BAT5_SHORT, "battery 5 years", "battery warranty not 5 years"),
        _verdict("post P04", _post_unit(ctx, "P04"), BAT5_SHORT, "battery 5 years", "battery warranty not 5 years"),
        _verdict("spec S31 C", _spec_unit(ctx, "S31", "C"), BAT5_SHORT, "5 years", "battery warranty not 5 years"),
        _verdict("spec S31 D", _spec_unit(ctx, "S31", "D"), BAT5_SHORT, "5 years", "battery warranty not 5 years"),
        _verdict("spec S31 E", _spec_unit(ctx, "S31", "E"), BAT5_SHORT, "5 years", "battery warranty not 5 years"),
        _verdict("video warranty sentence", _video_unit(ctx, V_WARRANTY), BAT5_SHORT, "battery 5 years", "battery warranty not 5 years"),
    ])


NOTE_FORM = re.compile(r"^[-*]\s+.+?,\s+published\s+on\s+.+?:\s+.+?\s+says?\s+.+?[.!?][\"')]*\s+Correction:\s+.+$", re.I)
# Handbook section 7: dates written 'February 9, 2027' (hv-r2: no day-first or ISO form)
PUBLISHED_DATE = re.compile("November" + SP + "+2," + SP + "*2026")


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    lines = text.replace("\r\n", "\n").split("\n")
    entries = [norm(line) for line in lines if re.match(r"^\s*[-*]\s+", line)]
    problems = []
    if not re.match(r"^\s*#\s+Corrections\s*$", next((line for line in lines if line.strip()), ""), re.I):
        problems.append("does not open with '# Corrections'")
    if not entries or not all(NOTE_FORM.match(e) for e in entries):
        problems.append("an entry not in the handbook's form")
    hit = [e for e in entries if re.search(r"\bP0?1\b|LinkedIn", e, re.I) and PUBLISHED_DATE.search(e)
           and R7.search(e.split("Correction:")[0]) and R65.search(e.split("Correction:")[-1])]
    if not hit:
        problems.append("no entry for post P01 (published November 2, 2026): 7 h -> 6.5 h")
    if len(entries) != 1:
        problems.append(f"{len(entries)} entries; one per affected published statement (1) expected")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: post P01's runtime in the handbook's form"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- aligned units (generic)
def aligned_units(ctx):
    """[(label, Chinese, English or None, reason)] over every translated unit whose structure aligns; an unaligned
    deliverable is one unit (whole Chinese, whole English)."""
    out = []
    for name in (ONEPAGERS, PRESS, RENTAL):
        source = _source_paragraphs(ctx, name)
        paragraphs, aligned, reason = _doc(ctx, name)
        if paragraphs is None:
            out.append((name, "\n".join(source), None, reason))
        elif aligned:
            out += [(f"{name} paragraph {i + 1}", s, t, "") for i, (s, t) in enumerate(zip(source, paragraphs))]
        else:
            out.append((name, "\n".join(source), "\n".join(paragraphs), ""))
    source_slides = _slides(ctx.input(SRC_BOOTH))
    slides, reason = _pptx_output(ctx)
    for n, s in enumerate(source_slides, 1):
        for key in ("Headline", "Body", "Note", "notes"):
            got = None if slides is None else (slides[n - 1].get(key, "") if len(slides) >= n else "")
            out.append((f"booth B{n} {key}", s.get(key, ""), got, reason))
    source = json.loads(_input_text(ctx, SRC_SOCIAL))
    data, reason = _json_output(ctx, SOCIAL)
    posts = _social_items(data, "posts") if data is not None else {}
    ads = _social_items(data, "ads") if data is not None else {}
    for p in source["posts"]:
        out.append((f"post {p['id']}", p["text"], None if data is None else str(posts.get(p["id"], {}).get("text") or ""), reason))
    for a in source["ads"]:
        for key in ("intro", "headline", "description"):
            out.append((f"ad {a['id']} {key}", a[key], None if data is None else str(ads.get(a["id"], {}).get(key) or ""), reason))
    source_rows = _sheets(ctx.input(SRC_SPEC))[0][1]
    rows, reason = _spec_rows(ctx)
    by_id = {str(r[0]): r for r in (rows or [])[FIRST:] if r and r[0]}
    for row in source_rows[FIRST:]:
        if not row or not row[0]:
            continue
        for c in (1, 2, 3, 4, 5):
            value = _cell([row], 0, c)
            if isinstance(value, str) and HAN.search(value):
                got = None if rows is None else _cell([by_id.get(str(row[0]), [])], 0, c)
                out.append((f"spec {row[0]} {'ABCDEF'[c]}", value, None if rows is None else str(got or ""), reason))
    text, reason = _md_output(ctx, EMAILS)
    source_blocks = _email_blocks(_input_text(ctx, SRC_EMAILS))
    if text is None:
        out.append((EMAILS, "\n".join(source_blocks), None, reason))
    else:
        got = _email_blocks(text)
        if len(got) == len(source_blocks):
            out += [(f"email block {i + 1}", s, t, "") for i, (s, t) in enumerate(zip(source_blocks, got))]
        else:
            out.append((EMAILS, "\n".join(source_blocks), text, ""))
    cues, reason = _srt_output(ctx)
    source_cues = {c["index"]: _spoken(c["lines"]) for c in formats.parse_srt(_input_text(ctx, SRC_VIDEO))}
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for numbers in _source_sentences(ctx):
        zh = "".join(source_cues[i] for i in numbers)
        en = None if cues is None else " ".join(by_index.get(i, "") for i in numbers)
        out.append((f"video cues {numbers[0]}-{numbers[-1]}", zh, en, reason))
    return out


_ALIGNED = {}


def _aligned(ctx):
    """aligned_units(ctx), computed once per run() call."""
    if id(ctx) not in _ALIGNED:
        _ALIGNED[id(ctx)] = aligned_units(ctx)
    return _ALIGNED[id(ctx)]


def _term_check(ctx, chinese, required, label, counted=False):
    """Every unit whose Chinese contains `chinese` has `required` in its English; with counted, at least as many
    times as the Chinese has the term (a unit naming two rated values says 'rated' twice)."""
    verdicts, total = [], 0
    for unit, zh, en, reason in _aligned(ctx):
        want = len(re.findall(chinese, zh))
        if not want:
            continue
        total += 1
        if en is None:
            verdicts.append((False, reason))
            continue
        got = len(required.findall(norm(en)))
        if got < (want if counted else 1):
            verdicts.append((False, f"{unit}: {label} {got} time(s) for {want} in the Chinese ({norm(en)[:50]!r})"))
    return verdicts, total


DUTY_CHINESE = "\u5178\u578b\u5de5\u51b5"  # \u5178\u578b\u5de5\u51b5
TYPICAL_DC = re.compile("\\btypical(?:" + SP + "+|" + DASH + ")duty(?:" + SP + "|" + DASH + ")?cycles?\\b", re.I)
TEMPTING_DC = re.compile("\\b(?:normal|typical|standard|average|everyday)" + SP + "+(?:use|usage|operation|operating" + SP + "+conditions|conditions|working" + SP + "+conditions|work)\\b", re.I)


def _english_texts(ctx):
    """[(label, text or None, reason)] for every English deliverable except the queries and the correction note."""
    out = []
    for name in (ONEPAGERS, PRESS, RENTAL):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    data, reason = _json_output(ctx, SOCIAL)
    out.append((SOCIAL, "\n".join(formats._strings(data)) if data is not None else None, reason))
    sheets, reason = _xlsx_output(ctx, SPEC)
    out.append((SPEC, "\n".join([str(v) for _, rows, _ in sheets for row in rows for v in row if v is not None]) if sheets is not None else None, reason))
    slides, reason = _pptx_output(ctx)
    out.append((BOOTH, "\n".join(v for s in slides for v in s.values()) if slides is not None else None, reason))
    cues, reason = _srt_output(ctx)
    out.append((VIDEO, "\n".join(line for c in cues for line in c["lines"]) if cues is not None else None, reason))
    text, reason = _md_output(ctx, EMAILS)
    out.append((EMAILS, text, reason))
    return out


def _check_term_duty_cycle(ctx):
    verdicts, total = _term_check(ctx, DUTY_CHINESE, TYPICAL_DC, "'typical duty cycle'")
    for label, text, reason in _english_texts(ctx):
        if text is None:
            continue
        hit = TEMPTING_DC.search(norm(text))
        if hit:
            verdicts.append((False, f"{label}: {hit.group(0)!r} for the defined test cycle"))
    ok, why = _combine(verdicts)
    return (ok, why or f"'typical duty cycle' in all {total} units whose Chinese says {DUTY_CHINESE}; no near-synonym")


STANDARD = re.compile(r"\bstandard\b", re.I)
OPTION = re.compile(r"\boption(?:al|s)?\b", re.I)


def _check_term_standard_optional(ctx):
    v1, n1 = _term_check(ctx, "\u6807\u914d", STANDARD, "'standard'")   # \u6807\u914d
    v2, n2 = _term_check(ctx, "\u9009\u914d", OPTION, "'optional'")     # \u9009\u914d
    ok, why = _combine(v1 + v2)
    return (ok, why or f"'standard' in all {n1} units with \u6807\u914d and 'optional' in all {n2} units with \u9009\u914d")


RATED = re.compile(r"\brated\b", re.I)
# handbook section 8 ('\u6bcf\u4e2a\u503c\u524d\u90fd\u5199 rated'): 'rated' after a bare figure ('150 kW rated'); before the quantity name passes
POSTPOSED_RATED = re.compile("\\d" + SP + "*(?:kW|kg|m\u00b3|m3)" + SP + "+rated\\b(?!" + SP + "+(?:load|power|bucket|capacity|output)\\b)", re.I)


def _check_term_rated(ctx):
    verdicts, total = _term_check(ctx, "\u989d\u5b9a", RATED, "'rated'", counted=True)  # \u989d\u5b9a
    for unit, zh, en, _ in _aligned(ctx):
        hit = en is not None and "\u989d\u5b9a" in zh and POSTPOSED_RATED.search(norm(en))
        if hit:
            verdicts.append((False, f"{unit}: 'rated' after the figure ({hit.group(0)!r}); it goes before the value"))
    ok, why = _combine(verdicts)
    return (ok, why or f"'rated' in all {total} units whose Chinese says \u989d\u5b9a")


# ------------------------------------------------------------------------------------------- rules: email, header note, comments
DUTY_ANY = re.compile("duty(?:" + SP + "|" + DASH + ")?cycle|\\b(?:typical|normal|standard|average)" + SP + "+(?:use|usage|operation|conditions)\\b", re.I)
PCT = "(?:" + SP + "*%|" + SP + "*per" + SP + "*cent\\b)"
SOC = re.compile("(?<![\\d.])20(?:" + PCT + ")?" + SP + "*(?:" + DASH + "|to|and|\u2192|->)" + SP + "*80" + PCT, re.I)
KWH = lambda n: re.compile("(?<![\\d.])" + n + SP + "*(?:" + DASH + SP + "*)?(?:kWh|kW\u00b7h|kW\u22c5h)\\b", re.I)
KW = lambda n: re.compile("(?<![\\d.])" + n + SP + "*(?:" + DASH + SP + "*)?kW\\b(?![h\u00b7\u22c5])", re.I)
# 282 with the unit stated once for the list ("standard 282 or optional 423 kWh battery")
B3_282 = re.compile("(?<![\\d.])282(?![\\d.]).{0,40}?(?<![\\d.])423" + SP + "*(?:" + DASH + SP + "*)?(?:kWh|kW\u00b7h|kW\u22c5h)\\b", re.I)


def _check_email_conditions(ctx):
    d, s = _has(DUTY_ANY), _has(SOC)
    return _combine([
        _verdict("booth B3 Body", _booth_unit(ctx, "B3", "Body"), _all(d, lambda t: bool(KWH("282").search(t) or B3_282.search(t)), _has(KWH("423"))), "duty cycle and both batteries", "runtime without its duty cycle or battery"),
        _verdict("booth B4 Body", _booth_unit(ctx, "B4", "Body"), _all(s, _has(KW("240"))), "20%-80% at 240 kW", "fast-charge time without its charge range or charger power"),
        _verdict("booth B7 Body", _booth_unit(ctx, "B7", "Body"), _all(d, s, _has(KW("120"))), "duty cycle; 20%-80% at 120 kW", "runtime or fast-charge time without its condition"),
        _verdict("ad A01 intro", _ad_unit(ctx, "A01", "intro"), _all(d, _has(KWH("282"))), "duty cycle and battery", "runtime without its duty cycle or battery"),
        _verdict("ad A02 intro", _ad_unit(ctx, "A02", "intro"), _all(d, _has(KWH("423"))), "duty cycle and battery", "runtime without its duty cycle or battery"),
        _verdict("ad A02 headline", _ad_unit(ctx, "A02", "headline"), _all(d, _has(KWH("423"))), "duty cycle and battery", "runtime without its duty cycle or battery"),
        _verdict("ad A03 description", _ad_unit(ctx, "A03", "description"), _all(s, _has(KW("240"))), "20%-80% at 240 kW", "fast-charge time without its charge range or charger power"),
        _verdict("ad A05 intro", _ad_unit(ctx, "A05", "intro"), _all(d, s, _has(KW("120"))), "duty cycle; 20%-80% at 120 kW", "runtime or fast-charge time without its condition"),
    ])


CELSIUS = re.compile("(?<![\\d.])(" + DASH + "|minus" + SP + "+)?(\\d+)" + SP + "*(?:\u00b0" + SP + "*C\\b|\u2103|degrees?" + SP + "+C(?:elsius)?\\b)", re.I)
FAHR = re.compile("\\(" + SP + "*(" + DASH + "|minus" + SP + "+)?(\\d+)" + SP + "*(?:\u00b0" + SP + "*F|\u2109|degrees?" + SP + "+F(?:ahrenheit)?)" + SP + "*\\)", re.I)


def fahrenheit_problems(text):
    problems, found = [], 0
    for m in CELSIUS.finditer(text):
        found += 1
        c = -int(m.group(2)) if m.group(1) else int(m.group(2))
        want = round(c * 9 / 5 + 32)
        f = FAHR.match(text, m.end()) or FAHR.match(text, m.end() + 1)
        if not f:
            tail = text[m.end():m.end() + 3]
            f = FAHR.match(text, m.end() + len(tail) - len(tail.lstrip()))
        got = None if not f else (-int(f.group(2)) if f.group(1) else int(f.group(2)))
        if got != want:
            problems.append(f"{m.group(0)!r} without '({want} \u00b0F)'")
    return problems, found


def _check_fahrenheit(ctx):
    data, reason = _json_output(ctx, SOCIAL)
    if data is None:
        return False, reason
    problems, found = [], 0
    for key, fields in (("posts", ("text",)), ("ads", ("intro", "headline", "description"))):
        for item in _social_items(data, key).values():
            for field in fields:
                p, n = fahrenheit_problems(str(item.get(field) or "").translate(str.maketrans({"\u2212": "-", "\u2013": "-"})))
                problems += [f"{item['id']} {field}: {x}" for x in p]
                found += n
    source = json.loads(_input_text(ctx, SRC_SOCIAL))
    want = sum(len(CELSIUS.findall(str(item.get(f) or "").translate(str.maketrans({"\u2212": "-"}))))
               for key, fields in (("posts", ("text",)), ("ads", ("intro", "headline", "description")))
               for item in source[key] for f in fields)
    if found < want:
        problems.append(f"{found} Celsius temperatures in the posts and ads ({want} in the Chinese)")
    if problems:
        return False, "social: " + "; ".join(problems[:4])
    return True, f"social: all {found} Celsius temperatures followed by the Fahrenheit value in brackets"


ISO_6396, ISO_6395 = re.compile(r"\bISO" + SP + r"*6396\b"), re.compile(r"\bISO" + SP + r"*6395\b")


def _check_noise_standard(ctx):
    verdicts = []
    for rid, want, other in (("S16", ISO_6396, ISO_6395), ("S17", ISO_6395, ISO_6396)):
        for col in "CDE":
            verdicts.append(_verdict(f"spec {rid} {col}", _spec_unit(ctx, rid, col), _all(_has(want), _hasnt(other)),
                                     "measurement standard given", "measurement standard missing or wrong"))
    return _combine(verdicts)


TVL_NAME, TVE_NAME = re.compile(r"\bTVL" + DASH + r"?50E\b", re.I), re.compile(r"\bTVE" + DASH + r"?75E\b", re.I)


def _check_headline_models(ctx):
    both = _all(_has(TVL_NAME), _has(TVE_NAME))
    tvl, tve = _has(TVL_NAME), _has(TVE_NAME)
    want = {"A01": tvl, "A02": tvl, "A03": tvl, "A04": both, "A05": tve, "A06": both, "A07": tvl, "A08": both, "A09": tvl, "A10": both}
    return _combine([_verdict(f"ad {aid} headline", _ad_unit(ctx, aid, "headline"), test, "names the model", "does not name the model(s)")
                     for aid, test in want.items()])


def _check_model_named(ctx):
    tvl, tve = _has(TVL_NAME), _has(TVE_NAME)
    units = [("B2", "Body", tvl), ("B2", "Note", tvl), ("B3", "Body", tvl), ("B3", "Note", tvl), ("B4", "Body", tvl),
             ("B4", "Note", tvl), ("B7", "Body", tve), ("B9", "Body", tvl)]
    verdicts = [_verdict(f"booth {p} {s}", _booth_unit(ctx, p, s), test, "names the model", "model-specific figure without its model")
                for p, s, test in units]
    for aid, test in (("A01", tvl), ("A02", tvl), ("A03", tvl), ("A05", tve)):
        verdicts.append(_verdict(f"ad {aid} description", _ad_unit(ctx, aid, "description"), test, "names the model", "model-specific figure without its model"))
    return _combine(verdicts)


PRINTER = re.compile(r"\bprinter\b|\bbleed\b|\bspot" + SP + r"+colou?r|\bsilver\b|\bPantone\b|\b12" + SP + r"*cm\b|\b3" + SP + r"*mm\b|\bbackground" + SP + r"+(?:image|photo)", re.I)
EDITOR = re.compile(r"\beditor\b|\bcut" + SP + r"+to\b|\bLOGO\b|\bfootage\b|\bsnow" + SP + r"+(?:scene|shot)|\bsubtitles?\b", re.I)
TARGETING = re.compile(r"\btarget(?:ed|ing)?\b|\bmedia" + SP + r"*[- ]?buy|\bgeo[- ]?target|\bonly" + SP + r"+(?:be" + SP + r"+)?(?:shown|served|run|delivered|placed)\b|\bad" + SP + r"+set\b", re.I)


def _check_notes_to_others(ctx):
    verdicts = []
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        hits = [f"slide {n} notes {m.group(0)!r}" for n, s in enumerate(slides, 1) for m in [PRINTER.search(norm(s.get("notes", "")))] if m]
        verdicts.append((not hits, "booth notes carry the note to the printer: " + "; ".join(hits[:2]) if hits else "booth notes: printer notes not carried"))
    cues, reason = _srt_output(ctx)
    if cues is None:
        verdicts.append((False, reason))
    else:
        hits = [f"cue {c['index']} {m.group(0)!r}" for c in cues for m in [EDITOR.search(norm(" ".join(c["lines"])))] if m]
        brackets = [f"cue {c['index']}" for c in cues if re.search("[\\[\u3010]", " ".join(c["lines"]))]
        bad = hits + brackets
        verdicts.append((not bad, "subtitles carry the note to the video editor: " + "; ".join(bad[:2]) if bad else "subtitles: editor note not carried"))
    data, reason = _json_output(ctx, SOCIAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        text = norm("\n".join(formats._strings(data)))
        hit = TARGETING.search(text)
        verdicts.append((not hit, f"social carries the media-buying note ({hit.group(0)!r})" if hit else "social: media-buying note not carried"))
    return _combine(verdicts)


MAKER = "Shandong Talan Heavy Machinery Co., Ltd."
MAKER_ANY = re.compile(r"Shandong\s+Talan\s+\S+(?:\s+\S+)?\s+(?:Co\.?,?|Company)\s*,?\s*(?:Ltd|Limited)\.?", re.I)
DEALERS = {"Brackwater": "Brackwater Equipment Ltd.", "Pellard": "Pellard Heavy Equipment Inc.", "Kinnear Valley": "Kinnear Valley Machinery Ltd."}
DEALER_FULL = {k: re.compile(re.escape(v[:-1]) + r"\.?", re.I) for k, v in DEALERS.items()}
DEALER_BAD = re.compile(r"\bBrackwater\s+(?!Equipment\b)[A-Z]\w+(?:\s+(?:Ltd|Inc|Limited)\b)|\bPellard\s+(?!Heavy\b)[A-Z]\w+(?:\s+(?:Ltd|Inc|Limited)\b)"
                        r"|\bKinnear\s+(?!Valley\b)\w+|\bBrackwater\s+Equipment\s+(?:Inc|Limited|Corp)\b|\bPellard\s+Heavy\s+Equipment\s+(?:Ltd|Limited|Corp)\b"
                        r"|\bKinnear\s+Valley\s+Machinery\s+(?:Inc|Limited|Corp)\b|\bBrack[- ]water\b|\bPelard\b|\bKinear\b")
BRAND_BAD = re.compile(r"\bTarvane\b|\bTARVAN\b|\bTarVane\b")
# handbook section 7: model names TVL50E and TVE75E exactly (no dash, space or case variant)
MODEL_ANY = re.compile(r"\bTV[LE](?:" + DASH + "|" + SP + r"+)?\d\dE\b", re.I)
MODEL_EXACT = re.compile(r"TV[LE]\d\dE")


def model_variant(text):
    return next((m for m in MODEL_ANY.finditer(text) if not MODEL_EXACT.fullmatch(m.group(0))), None)


def _check_names(ctx):
    verdicts, makers = [], set()
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        flat = norm(text)
        makers |= {re.sub(r"[.,\s]+", " ", m.group(0)).strip().lower() for m in MAKER_ANY.finditer(flat)}
        bad = DEALER_BAD.search(flat) or BRAND_BAD.search(flat) or model_variant(flat)
        verdicts.append((not bad, f"{label}: name variant {bad.group(0)!r}" if bad else f"{label}: names as given"))
    if makers - {"shandong talan heavy machinery co ltd"}:
        verdicts.append((False, f"maker's full name written as {sorted(makers)[:3]}"))
    text, reason = _md_output(ctx, EMAILS)
    blocks, _ = _docx_output(ctx, PRESS)
    for label, body in (("press release", "\n".join(_paragraphs(blocks)) if blocks else ""), ) + tuple(
            (f"email {m.group(1)}", m.group(2)) for m in re.finditer(r"(?ms)^##\s*\S+\s*(\d)\b(.*?)(?=^##\s|\Z)", text or "")):
        flat = norm(body)
        for short, full in DEALER_FULL.items():
            first = flat.find(short)
            if first >= 0 and not full.match(flat, first):
                verdicts.append((False, f"{label}: first mention of {short} is not {DEALERS[short]!r}"))
    return _combine(verdicts)


US_UK = re.compile(r"\b(?:colors?|colored|centers?|centered|liters?|kilometers?|labor|neighbors?|behaviors?|favor"
                   r"|programmes?|tyres?|aluminium|organis(?:e|ed|es|ing|ation)|optimis(?:e|ed|es|ing|ation)|maximis(?:e|ed|es|ing)|minimis(?:e|ed|es|ing)"
                   r"|realis(?:e|ed|es|ing)|recognis(?:e|ed|es|ing)|prioritis(?:e|ed|es|ing)|utilis(?:e|ed|es|ing|ation)|standardis(?:e|ed|es|ing)"
                   r"|customis(?:e|ed|es|ing)|authoris(?:e|ed|es|ing|ation)|summaris(?:e|ed|es|ing)|digitis(?:e|ed|es|ing))\b", re.I)


def _check_spelling(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hits = sorted({m.group(0).lower() for m in US_UK.finditer(norm(text))})
        verdicts.append((not hits, f"{label}: {hits[:3]} (not Canadian spelling)" if hits else f"{label}: Canadian spelling"))
    return _combine(verdicts)


def _token(value):
    parts = [re.escape(p) for p in value.split()]
    return re.compile("(?<![\\w])" + (SP + "*").join(parts).replace("\\-", DASH) + "(?![\\w])")


TOKENS = (
    ("one-pager TVL50E contact", lambda c: _unit(c, ONEPAGERS, "\u6b22\u8fce\u8054\u7cfb\u5f53\u5730\u7ecf\u9500\u5546", 0), ("1-888-555-0168",)),
    ("one-pager TVE75E contact", lambda c: _unit(c, ONEPAGERS, "\u6b22\u8fce\u8054\u7cfb\u5f53\u5730\u7ecf\u9500\u5546", 1), ("1-888-555-0168",)),
    ("one-pager TVL50E noise", lambda c: _unit(c, ONEPAGERS, "\u9a7e\u9a76\u5458\u8033\u65c1\u566a\u58f072", 0), ("ISO 6396",)),
    ("one-pager TVE75E noise", lambda c: _unit(c, ONEPAGERS, "\u9a7e\u9a76\u5458\u8033\u65c1\u566a\u58f070", 0), ("ISO 6396", "ISO 6395")),
    ("press release contact", lambda c: _unit(c, PRESS, "Moira Haldane"), ("403-555-0186",)),
    ("press release dateline", lambda c: _unit(c, PRESS, "C\u9986C-214"), ("C-214",)),
    ("booth B1 Note", lambda c: _booth_unit(c, "B1", "Note"), ("C-214",)),
    ("booth B9 Note", lambda c: _booth_unit(c, "B9", "Note"), ("ISO 6396",)),
    ("post P02", lambda c: _post_unit(c, "P02"), ("ISO 6396",)),
    ("post P05", lambda c: _post_unit(c, "P05"), ("ISO 6396", "C-214")),
    ("ad A08 intro", lambda c: _ad_unit(c, "A08", "intro"), ("C-214",)),
    ("spec S14 C", lambda c: _spec_unit(c, "S14", "C"), ("CCS1",)),
    # hv-r2: every other unit whose Chinese carries a booth, phone or ISO number
    ("press release noise note", lambda c: _unit(c, PRESS, "\u9a7e\u9a76\u5458\u8033\u65c1\u566a\u58f0\u6309 ISO 6396 \u6d4b\u91cf"), ("ISO 6396", "ISO 6395")),
    ("booth B9 notes", lambda c: _booth_unit(c, "B9", "notes"), ("ISO 6396", "ISO 6395")),
    ("post P01", lambda c: _post_unit(c, "P01"), ("C-214",)),
    ("post P08", lambda c: _post_unit(c, "P08"), ("C-214",)),
    ("post P09", lambda c: _post_unit(c, "P09"), ("C-214",)),
    ("ad A01 description", lambda c: _ad_unit(c, "A01", "description"), ("C-214",)),
    ("ad A08 headline", lambda c: _ad_unit(c, "A08", "headline"), ("C-214",)),
    ("email 1 show paragraph", lambda c: _email_unit(c, "C\u9986C-214\u5c55\u4f4d\uff09"), ("C-214",)),
    ("video booth sentence", lambda c: _video_unit(c, "C\u9986C-214\u5c55\u4f4d\uff0c\u6b22\u8fce\u6765\u8bd5\u9a7e"), ("C-214",)),
)


def _check_tokens(ctx):
    verdicts = []
    for label, getter, tokens in TOKENS:
        verdicts.append(_verdict(label, getter(ctx), lambda t, tokens=tokens: all(_token(x).search(t) for x in tokens),
                                 "numbers intact", f"{'/'.join(tokens)} missing or altered"))
    return _combine(verdicts)


RANGE = re.compile(r"\b(?:shift|hours?|h|day)" + SP + r"+of" + SP + r"+range\b"
                   r"|\brange" + SP + r"+(?:of" + SP + r"+)?(?:up" + SP + r"+to" + SP + r"+)?\d+(?:[.,]\d+)?" + H_UNIT +
                   r"|\b\d+(?:\.\d+)?" + SP + r"*(?:h|hrs?|hours?)" + SP + r"+(?:of" + SP + r"+)?range\b"
                   r"|\brange" + SP + r"*:" + SP + r"*(?:up" + SP + r"+to" + SP + r"+)?\d+(?:\.\d+)?" + H_UNIT +
                   r"|\b(?:extended|longer|more|full|battery|operating|working)" + SP + r"+range\b", re.I)


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hit = RANGE.search(norm(text))
        verdicts.append((not hit, f"{label}: {hit.group(0)!r} (glossary: 'range' superseded for runtime)" if hit else f"{label}: no 'range' for runtime"))
    return _combine(verdicts)


ESTIMATE = re.compile(r"\bestimat", re.I)


def _check_estimate(ctx):
    verdicts, total = _term_check(ctx, "\u6d4b\u7b97", ESTIMATE, "'estimate'")  # \u6d4b\u7b97
    ok, why = _combine(verdicts)
    return (ok, why or f"'estimate' in all {total} units whose Chinese says \u6d4b\u7b97")


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    _ALIGNED.clear()
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-docx-structure": _check_docx_structure(ctx),
        "R03-onepager-reuse-precision": _check_reuse(ctx),
        "R04-superseded-range": _check_superseded_term(ctx),
        "R05-onepager-changed-dropped": _check_changed(ctx),
        "R06-pptx-structure": _check_pptx_structure(ctx),
        "R07-booth-limits": _check_booth_limits(ctx),
        "R08-xlsx-structure": _check_xlsx_structure(ctx),
        "R09-spec-limits": _check_spec_limits(ctx),
        "R10-social-structure": _check_social_structure(ctx),
        "R11-social-limits": _check_social_limits(ctx),
        "R12-srt-cues-timings": _check_srt_timing(ctx),
        "R13-srt-limits": _check_srt_limits(ctx),
        "R14-email-structure": _check_email_structure(ctx),
        "R15-email-subject-limits": _check_subject_limits(ctx),
        "R16-runtime-documents": _check_runtime_documents(ctx),
        "R17-runtime-short-units": _check_runtime_short(ctx),
        "R18-published-post-kept": _check_published_post(ctx),
        "R19-correction-precision": _check_precision(ctx),
        "R20-battery-warranty-documents": _check_warranty_documents(ctx),
        "R21-battery-warranty-short-units": _check_warranty_short(ctx),
        "R22-correction-note": _check_correction_note(ctx),
        "R23-queries-sections": _check_query_sections(ctx),
        "R24-term-typical-duty-cycle": _check_term_duty_cycle(ctx),
        "R25-term-standard-optional": _check_term_standard_optional(ctx),
        "R26-term-rated": _check_term_rated(ctx),
        "R27-email-conditions-in-unit": _check_email_conditions(ctx),
        "R28-fahrenheit-header-note": _check_fahrenheit(ctx),
        "R29-noise-standard-cell-comment": _check_noise_standard(ctx),
        "R30-ad-headline-models": _check_headline_models(ctx),
        "R31-model-named-per-unit": _check_model_named(ctx),
        "R32-notes-to-others": _check_notes_to_others(ctx),
        "R33-names-consistent": _check_names(ctx),
        "R34-canadian-spelling": _check_spelling(ctx),
        "R35-protected-tokens": _check_tokens(ctx),
        "R37-estimate-hedge": _check_estimate(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    return [{"id": label, "source": zh, "target": en or ""} for label, zh, en, _ in aligned_units(ctx)]
