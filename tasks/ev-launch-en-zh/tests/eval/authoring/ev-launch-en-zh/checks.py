"""Deterministic checks and MQM unit alignment for ev-launch-en-zh.

Every limit uses the counting rule of china/platform-spec.en.md section 1, implemented once in units(); build.py
enforces the same limits on the golden package and the alternatives. Non-ASCII characters in string literals are
written as escapes (the readable source is kept by the author); CJK ideographs in comments are left as they are.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

PRESS = "press-kit.zh-CN.docx"
GUIDE = "charging-guide.zh-CN.docx"
DECK = "launch-deck.zh-CN.pptx"
CONFIG = "configurator.zh-CN.json"
SPEC = "spec-sheet.zh-CN.xlsx"
FILM = "showroom-film.zh-CN.srt"
POSTS = "social-posts.zh-CN.json"
NOTICE = "correction-notice.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (PRESS, GUIDE, DECK, CONFIG, SPEC, FILM, POSTS, NOTICE, QUERIES)
SRC_PRESS = "global/press-kit.en.docx"
SRC_GUIDE = "global/charging-guide.en.docx"
SRC_DECK = "global/launch-deck.en.pptx"
SRC_CONFIG = "global/configurator.en.json"
SRC_SPEC = "global/spec-sheet.en.xlsx"
SRC_FILM = "global/showroom-film.en.srt"
SRC_POSTS = "global/social-posts.en.json"
PUBLISHED_ZH = "published/reveal-release.zh-CN.docx"
PUBLISHED_POSTS = "published/teaser-posts.zh-CN.json"

# ------------------------------------------------------------------------------------------- packet limits
# platform-spec.en.md sections 2-5 (units under section 1).
DECK_LIMITS = [
    {"Title": 14, "Body": 10, "Callout": 10},
    {"Title": 14, "Body": 37},
    {"Title": 14, "Body": 37, "Callout": 11},
    {"Title": 14, "Body": 46, "Callout": 10},
    {"Title": 14, "Body": 74, "Footnote": 30},
    {"Title": 14, "Body": 49, "Callout": 13},
    {"Title": 14, "Body": 67, "Footnote": 30},
    {"Title": 14, "Body": 49, "Callout": 10},
    {"Title": 14, "Body": 38, "Callout": 11},
    {"Title": 14, "Body": 48, "Callout": 10},
    {"Title": 14, "Body": 48},
    {"Title": 14, "Body": 44, "Callout": 10},
    {"Title": 14, "Body": 49, "Callout": 10},
    {"Title": 14, "Body": 44},
    {"Title": 14, "Body": 36, "Callout": 14},
    {"Title": 14, "Body": 50, "Callout": 10},
    {"Title": 14, "Body": 60},
    {"Title": 14, "Body": 39},
    {"Title": 14, "Body": 46, "Callout": 14},
]
CONFIG_LIMITS = {
    "brand.tagline": 12, "nav.versions": 8, "nav.charging": 8, "nav.order": 8, "version.core.name": 14,
    "version.core.summary": 21, "version.reach.name": 14, "version.reach.summary": 21, "version.awd.name": 14,
    "version.awd.summary": 31, "version.price": 12, "version.compare.label": 8, "feature.heatpump.name": 14,
    "feature.heatpump.tooltip": 30, "feature.vaka.name": 14, "feature.vaka.tooltip": 49, "feature.vaka.toast": 20,
    "feature.onepedal.name": 14, "feature.onepedal.tooltip": 27, "feature.precondition.name": 14,
    "feature.precondition.tooltip": 26, "feature.dc.name": 14, "feature.dc.tooltip": 59, "feature.ac.tooltip": 38,
    "feature.roof.tooltip": 23, "feature.ota.tooltip": 34, "feature.wheels20.tooltip": 20,
    "feature.awd.tooltip": 28, "feature.frunk.tooltip": 18, "offer.banner": 21, "offer.tooltip": 48,
    "offer.credit": 27, "order.reserve.label": 8, "order.reserve.tooltip": 27, "order.confirm.label": 8,
    "order.confirm.tooltip": 31, "order.confirm.dialog": 20, "order.delivery.tooltip": 24, "order.cancel.toast": 19,
    "order.summary.title": 14, "order.summary.total": 12, "testdrive.label": 8, "testdrive.toast": 27,
    "testdrive.tooltip": 32, "tradein.tooltip": 31, "feature.battery.tooltip": 44, "feature.v2l.tooltip": 30,
    "app.key.name": 14, "app.key.tooltip": 26, "app.key.toast": 20, "app.health.tooltip": 29,
    "service.book.label": 8, "service.tooltip": 34, "winter.departure.tooltip": 36, "trip.planner.tooltip": 38,
    "charger.busy.toast": 22, "app.precondition.label": 8, "feature.chargelimit.tooltip": 28,
    "feature.passport.tooltip": 24, "warranty.tooltip": 34,
}
POST_LIMITS = {"headline": 14, "short": 36, "long": 90}
POST_TEXT = ("headline", "short", "long")
POST_COPIED = ("id", "phase", "platforms", "published_at", "scheduled_for")
SRT_LINE = 16
SRT_CPS = 5


def units(text):
    """Platform spec 1: printable ASCII and every space count 1/2 unit, line breaks nothing, everything else 1."""
    total = 0.0
    for ch in text:
        if ch in "\n\r\v":
            continue
        total += 0.5 if (ch.isspace() or "\x21" <= ch <= "\x7e" or ch in "\u200b\ufeff") else 1.0
    return total


def cue_seconds(cue):
    return (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0


def cue_budget(cue):
    return min(float(SRT_LINE), SRT_CPS * cue_seconds(cue))


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05", "0123456789:.%")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")


def _norm(text):
    return text.translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
class Unreadable(Exception):
    pass


def _docx(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return formats.docx_blocks(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as DOCX: {type(exc).__name__}") from None


def _deck(ctx, source=False):
    """[{"boxes": {name: text}, "names": [...], "notes": str}] per slide."""
    path = ctx.input(SRC_DECK) if source else ctx.output(DECK)
    if path is None:
        raise Unreadable(DECK + " is missing")
    try:
        from pptx import Presentation

        slides = []
        for slide in Presentation(str(path)).slides:
            boxes, names = {}, []
            for shape in slide.shapes:
                names.append(shape.name)
                if shape.has_text_frame:
                    boxes[shape.name] = "\n".join(paragraph.text for paragraph in shape.text_frame.paragraphs)
            notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            slides.append({"boxes": boxes, "names": names, "notes": notes})
        return slides
    except Exception as exc:
        raise Unreadable(f"{DECK} cannot be read as PPTX: {type(exc).__name__}") from None


def _json(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _config(ctx):
    data = _json(ctx, CONFIG)
    strings = data.get("strings") if isinstance(data, dict) else None
    if not isinstance(strings, list):
        raise Unreadable(CONFIG + " has no strings array")
    return {item.get("key"): item.get("text") for item in strings if isinstance(item, dict) and isinstance(item.get("text"), str)}


def _posts(ctx):
    data = _json(ctx, POSTS)
    posts = data.get("posts") if isinstance(data, dict) else None
    if not isinstance(posts, list):
        raise Unreadable(POSTS + " has no posts array")
    return {item.get("id"): item for item in posts if isinstance(item, dict)}


def _cells(ctx, source=False):
    path = ctx.input(SRC_SPEC) if source else ctx.output(SPEC)
    if path is None:
        raise Unreadable(SPEC + " is missing")
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{SPEC} cannot be read as XLSX: {type(exc).__name__}") from None


def _srt(ctx, source=False):
    path = ctx.input(SRC_FILM) if source else ctx.output(FILM)
    if path is None:
        raise Unreadable(FILM + " is missing")
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{FILM} cannot be parsed as SRT: {exc}") from None


def _md(ctx, name):
    path = ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for item in value.values():
            yield from _strings(item)


def _text(ctx, name):
    """The whole delivered text of one deliverable."""
    if name in (PRESS, GUIDE):
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == DECK:
        return "\n".join("\n".join(slide["boxes"].values()) + "\n" + slide["notes"] for slide in _deck(ctx))
    if name in (CONFIG, POSTS):
        return "\n".join(_strings(_json(ctx, name)))
    if name == SPEC:
        return "\n".join(str(cell["value"]) for cells in _cells(ctx).values() for cell in cells.values()
                         if cell["value"] is not None)
    if name == FILM:
        return "\n".join(" ".join(cue["lines"]) for cue in _srt(ctx))
    return _md(ctx, name)


CHINESE = (PRESS, GUIDE, DECK, CONFIG, SPEC, FILM, POSTS)


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


def _sections(blocks):
    """{heading text: [blocks]} for a delivered document, by its Heading 1 and 2 paragraphs; '' before the first."""
    result, current = {"": []}, ""
    for block in blocks:
        if (block.get("style") or "").startswith("Heading"):
            current = block["text"]
            result.setdefault(current, [])
        else:
            result[current].append(block)
    return result


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<![\\d.,])"
NA = "(?![\\d]|[.,]\\d)"


CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CNB = "(?<![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07])"
CNA = "(?![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])"


def cn(n):
    """A Chinese numeral for 1-99 as a regex alternation (\u4e24 for 2), guarded against longer numerals."""
    if n != int(n) or n < 1:
        return "@@"
    n = int(n)
    if n < 10:
        alts = [CN_DIGITS[n]] + (["\u4e24"] if n == 2 else [])
    elif n < 20:
        alts = ["\u5341" + (CN_DIGITS[n - 10] if n > 10 else "")]
    elif n < 100:
        tens, units_ = divmod(n, 10)
        alts = [CN_DIGITS[tens] + "\u5341" + (CN_DIGITS[units_] if units_ else "")]
    else:
        return "@@"
    return CNB + "(?:" + "|".join(alts) + ")" + CNA


def _figure(value):
    """A figure with or without its thousands separator (comma of either width, or a space), a trailing .0 on a whole
    number, and N\u4e07 for values of 10,000 or more (12\u4e07, 18.98\u4e07)."""
    text = str(value)
    if "." in text:
        whole, frac = text.split(".")
    else:
        whole, frac = text, ""
    if len(whole) > 3:
        whole = whole[:-3] + "[,\uff0c\\s\u00a0\u2009\u202f]?" + whole[-3:]
    arabic = NB + whole + ("\\." + frac if frac else "(?:\\.0+)?") + NA
    if isinstance(value, (int, float)) and value >= 10000:
        wan = f"{value / 10000:.4f}".rstrip("0").rstrip(".")
        return "(?:" + arabic + "|" + NB + wan.replace(".", "\\.") + "\\s*\u4e07)"
    return "(?:" + arabic + ")"


KM = "(?:(?i:km)|\u516c\u91cc|\u5343\u7c73)"
KWH = "(?:(?i:kwh)|(?i:kw)[\u00b7\u00b7]h|\u5343\u74e6\u65f6|\u5ea6(?!\u7535))"
KW = "(?:(?i:kw)(?![hH\u00b7\u00b7])|\u5343\u74e6(?!\u65f6))"
MIN = "(?:\u5206\u949f|min|\u5206(?!\u4e4b))"
HOURS = "(?:\u4e2a?(?:\u5c0f\u65f6|\u949f\u5934)|h(?![a-z]))"
SECONDS = "(?:\u79d2|s(?![a-z]))"


def _p(*parts):
    return re.compile("".join(parts))


def km(value):
    return _p(_figure(value), "\\s*", KM)


def kwh(value):
    return _p(_figure(value), "\\s*", KWH)


def kw(value):
    return _p(_figure(value), "\\s*", KW)


def minutes(value):
    half = "|\u534a(?:\u4e2a)?\u5c0f\u65f6" if value == 30 else ""
    return re.compile("(?:" + _figure(value) + "\\s*" + MIN + "|" + cn(value) + "\u5206\u949f" + half + ")")


def hours(value):
    return re.compile("(?:" + _figure(value) + "|" + cn(value) + ")\\s*" + HOURS)


def seconds(value):
    return _p(_figure(value), "\\s*", SECONDS)


def price(value):
    """A renminbi price: \u00a5189,800, \uffe5189800, 189,800\u5143, \u4eba\u6c11\u5e01189,800\u5143 or 18.98\u4e07\u5143 (brand voice 4.3)."""
    wan = f"{value / 10000:.4f}".rstrip("0").rstrip(".")
    return re.compile("(?:[\u00a5\uffe5]|RMB|CNY|\u4eba\u6c11\u5e01)\\s*" + _figure(value) + "|" + _figure(value) + "\\s*\u5143"
                      + "|" + NB + wan.replace(".", "\\.") + "\\s*\u4e07")


CN_THOUSANDS = {2000: "(?:\u4e24|\u4e8c)\u5343", 3000: "\u4e09\u5343"}


def yuan(value):
    wan = f"{value / 10000:.4f}".rstrip("0").rstrip(".").replace(".", "\\.")
    return re.compile("(?:[\u00a5\uffe5]\\s*" + _figure(value) + "|" + _figure(value) + "\\s*\u5143|" + NB + wan + "\\s*\u4e07\u5143"
                      + ("|" + CNB + CN_THOUSANDS[value] + "\u5143" if value in CN_THOUSANDS else "") + ")")


def percent(value):
    return re.compile("(?:" + NB + str(value) + "\\s*[%\uff05]|\u767e\u5206\u4e4b" + cn(value) + ")")


def days(value, working=False):
    unit = "\u4e2a?\u5de5\u4f5c\u65e5" if working else "(?:\u5929|\u4e2a?\u81ea\u7136\u65e5|\u65e5(?!\u8d77|\u81f3|\u524d))"
    week = "|\u4e00\u5468|\u4e00\u4e2a?\u661f\u671f|\u4e00\u4e2a?\u793c\u62dc" if value == 7 and not working else ""
    return re.compile("(?:(?:" + NB + str(value) + "|" + cn(value) + ")\\s*" + unit + week + ")")


def months(value):
    year = "|" + NB + "1\\s*\u5e74(?!\\d)|\u4e00\u5e74" if value == 12 else ""  # 1.1.1: also '1 year' (hv-r2)
    return re.compile("(?:(?:" + NB + str(value) + "|" + cn(value) + ")\\s*\u4e2a\u6708" + year + ")")


def years(value):
    return re.compile("(?:" + NB + str(value) + "|" + cn(value) + ")\\s*\u5e74(?!\\d)")


def date(month, day):
    return re.compile("(?:" + NB + str(month) + "|" + cn(month) + ")\\s*\u6708\\s*(?:" + NB + str(day) + "|" + cn(day) + ")\\s*[\u65e5\u53f7]")


def metres(value):
    return re.compile("(?:" + NB + str(value) + "|" + cn(value) + ")\\s*(?:m(?![a-z])|\u7c73|metres?)")


def literal(text):
    return re.compile(re.escape(text))


def _search(text, required):
    norm = _norm(text)
    return [label for label, pattern in required if not pattern.search(norm)]


def _figures_check(text, required, label):
    missing = _search(text, required)
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:8])
    return True, f"{label}: all {len(required)} China figures present"


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in DELIVERABLES:
        try:
            text = _text(ctx, name)
            ok = bool(text.strip())
            verdicts.append((ok, f"{name} opens" if ok else f"{name} is empty"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02-R12 structure, limits
def _outline(blocks):
    levels, lists, tables = {}, 0, {}
    for block in blocks:
        style = block.get("style") or ""
        heading = re.fullmatch(r"(?:Heading|\u6807\u9898)\s*(\d)", style)
        if heading:
            levels[heading.group(1)] = levels.get(heading.group(1), 0) + 1
        elif "List" in style or "\u5217\u8868" in style:
            lists += 1
        elif block["loc"].startswith("table"):
            number, row, col = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"]).groups()
            rows, cols = tables.get(number, (0, 0))
            tables[number] = (max(rows, int(row)), max(cols, int(col)))
    return {"headings": levels, "list items": lists, "tables": sorted(tables.values())}


@_guard
def _check_doc_structure(ctx, name, source):
    got, want = _outline(_docx(ctx, name)), _outline(_docx(ctx, source, source=True))
    problems = [f"{key} {got[key]}; the source has {want[key]}" for key in want if got[key] != want[key]]
    if problems:
        return False, f"{name}: " + "; ".join(problems)
    return True, f"{name}: headings, list items and tables as in the source"


def body_lines(text):
    """Lines of a Body box: paragraphs and soft line breaks (python-pptx returns those as \\v)."""
    return [line for line in re.split("[\\n\\v]", text) if line.strip()]


@_guard
def _check_deck_structure(ctx):
    got, want = _deck(ctx), _deck(ctx, source=True)
    if len(got) != len(want):
        return False, f"{len(got)} slides; the English deck has {len(want)}"
    problems = []
    for number, (slide, source) in enumerate(zip(got, want), 1):
        if sorted(slide["boxes"]) != sorted(source["boxes"]) or len(slide["names"]) != len(source["names"]):
            problems.append(f"slide {number} boxes {sorted(slide['boxes'])}; the English has {sorted(source['boxes'])}")
            continue
        if "Body" in source["boxes"]:
            lines, want = body_lines(slide["boxes"]["Body"]), body_lines(source["boxes"]["Body"])
            if len(lines) != len(want):
                problems.append(f"slide {number} Body has {len(lines)} lines; the English has {len(want)}")
        if not slide["notes"].strip():
            problems.append(f"slide {number} has no speaker notes")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(got)} slides with the English boxes, line counts and notes"


def deck_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        limits = DECK_LIMITS[number - 1] if number <= len(DECK_LIMITS) else {}
        for box, text in slide["boxes"].items():
            if box in limits and units(text) > limits[box]:
                problems.append(f"deck slide {number} {box} {units(text):g} units (limit {limits[box]})")
    return problems


@_guard
def _check_deck_limits(ctx):
    problems = deck_problems(_deck(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every box within its limit")


PLACEHOLDER = re.compile(r"\{[^{}]*\}")


@_guard
def _check_config_structure(ctx):
    data, source = _json(ctx, CONFIG), _json(ctx, SRC_CONFIG, source=True)
    if not isinstance(data, dict) or list(data) != list(source):
        return False, f"top-level keys {list(data) if isinstance(data, dict) else type(data).__name__}"
    if data["app"] != source["app"] or data["model"] != source["model"] or data["locale"] != "zh-CN":
        return False, f"app {data['app']!r}, model {data['model']!r}, locale {data['locale']!r}"
    strings = data["strings"]
    if not isinstance(strings, list) or any(not isinstance(item, dict) or list(item) != ["key", "text"] or not isinstance(item["text"], str)
                                            for item in strings):
        return False, "strings must be objects with exactly key and text"
    keys, want = [item["key"] for item in strings], [item["key"] for item in source["strings"]]
    if keys != want:
        return False, "keys differ from the English or are out of order"
    for item, english in zip(strings, source["strings"]):
        if sorted(PLACEHOLDER.findall(item["text"])) != sorted(PLACEHOLDER.findall(english["text"])):
            return False, f"{item['key']}: placeholders {PLACEHOLDER.findall(item['text'])}; the English has {PLACEHOLDER.findall(english['text'])}"
        if not item["text"].strip():
            return False, f"{item['key']} is empty"
    return True, f"{len(keys)} keys in order, placeholders intact, locale zh-CN"


def config_problems(strings):
    return [f"{key} {units(text):g} units (limit {CONFIG_LIMITS[key]})" for key, text in strings.items()
            if key in CONFIG_LIMITS and units(text) > CONFIG_LIMITS[key]]


@_guard
def _check_config_limits(ctx):
    problems = config_problems(_config(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every string within its limit")


@_guard
def _check_spec_structure(ctx):
    got, want = _cells(ctx), _cells(ctx, source=True)
    if list(got) != list(want):
        return False, f"sheets {list(got)}; the English has {list(want)}"
    problems = []
    for sheet in want:
        if set(got[sheet]) != set(want[sheet]):
            extra, missing = sorted(set(got[sheet]) - set(want[sheet])), sorted(set(want[sheet]) - set(got[sheet]))
            problems.append(f"{sheet}: cells moved (missing {missing[:4]}, extra {extra[:4]})")
            continue
        for coord, cell in want[sheet].items():
            if cell["formula"] != got[sheet][coord]["formula"]:
                problems.append(f"{sheet}!{coord} formula {got[sheet][coord]['formula']!r}; the English has {cell['formula']!r}")
            elif cell["formula"] is None and isinstance(cell["value"], (int, float)) and not isinstance(got[sheet][coord]["value"], (int, float)):
                problems.append(f"{sheet}!{coord} is no longer a number")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "sheets, cell positions, numeric cells and formulas as in the English workbook"


@_guard
def _check_srt_timings(ctx):
    cues, source = _srt(ctx), _srt(ctx, source=True)
    if [cue["index"] for cue in cues] != list(range(1, len(source) + 1)):
        return False, f"{len(cues)} cues; the English has cues 1..{len(source)}"
    changed = [cue["index"] for cue, want in zip(cues, source) if (cue["start"], cue["end"]) != (want["start"], want["end"])]
    if changed:
        return False, f"cue {changed[0]} retimed ({len(changed)} cues)"
    return True, f"{len(cues)} cues with the English numbers and timings"


NOTE_MARK = re.compile("[\\[\\](){}\u3010\u3011\uff08\uff09\u3014\u3015\uff3b\uff3d]|\u8bd1\u6ce8|\u8bd1\u8005\u6ce8")


def film_problems(cues):
    problems = []
    for cue in cues:
        lines = cue["lines"]
        if len(lines) != 1 or not lines[0].strip():
            problems.append(f"cue {cue['index']} has {len(lines)} lines")
            continue
        size = units(lines[0])
        if size > SRT_LINE:
            problems.append(f"cue {cue['index']} has {size:g} units (limit {SRT_LINE})")
        elif size > SRT_CPS * cue_seconds(cue) + 1e-9:
            problems.append(f"cue {cue['index']} has {size:g} units in {cue_seconds(cue):g} s")
        if NOTE_MARK.search(lines[0]):
            problems.append(f"cue {cue['index']} carries a bracket or note")
    return problems


@_guard
def _check_srt_limits(ctx):
    problems = film_problems(_srt(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every cue one line within its limits")


@_guard
def _check_posts_structure(ctx):
    data, source = _json(ctx, POSTS), _json(ctx, SRC_POSTS, source=True)
    if not isinstance(data, dict) or list(data) != list(source):
        return False, f"top-level keys {list(data) if isinstance(data, dict) else type(data).__name__}"
    if data["campaign"] != source["campaign"] or data["market"] != source["market"] or data["locale"] != "zh-CN":
        return False, "campaign, market or locale changed"
    posts = data["posts"]
    if not isinstance(posts, list) or len(posts) != len(source["posts"]):
        return False, f"{len(posts) if isinstance(posts, list) else 0} posts; the English has {len(source['posts'])}"
    for post, english in zip(posts, source["posts"]):
        if not isinstance(post, dict) or list(post) != list(english):
            return False, f"post {english['id']}: keys differ from the English"
        for key in POST_COPIED:
            if key in english and post[key] != english[key]:
                return False, f"post {english['id']}: {key} {post[key]!r}; the English has {english[key]!r}"
        if any(not isinstance(post[field], str) or not post[field].strip() for field in POST_TEXT):
            return False, f"post {english['id']}: an empty text field"
    return True, f"{len(posts)} posts with the English keys, ids, platforms and times"


def post_problems(posts):
    problems = []
    for post in posts:
        for field, limit in POST_LIMITS.items():
            value = post.get(field)
            if isinstance(value, str) and units(value) > limit:
                problems.append(f"post {post.get('id')} {field} {units(value):g} units (limit {limit})")
    return problems


@_guard
def _check_posts_limits(ctx):
    problems = post_problems(list(_posts(ctx).values()))
    return (not problems), ("; ".join(problems[:4]) if problems else "every post field within its limit")


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    from pptx import Presentation

    out_dir = Path(out_dir)
    slides = []
    for slide in Presentation(str(out_dir / DECK)).slides:
        slides.append({"boxes": {shape.name: shape.text_frame.text for shape in slide.shapes if shape.has_text_frame}})
    strings = {item["key"]: item["text"] for item in json.loads((out_dir / CONFIG).read_text(encoding="utf-8"))["strings"]}
    cues = formats.parse_srt((out_dir / FILM).read_text(encoding="utf-8"))
    posts = json.loads((out_dir / POSTS).read_text(encoding="utf-8"))["posts"]
    return deck_problems(slides) + config_problems(strings) + film_problems(cues) + post_problems(posts)


# ------------------------------------------------------------------------------------------- R13-R18 China figures
VERSION_STD = re.compile("\u6807\u51c6\u7eed\u822a\u7248")
PRESS_FIGURES = (
    ("650 km", km(650)), ("600 km", km(600)), ("360 km", km(360)), ("13.7 kWh", kwh(13.7)), ("4.8 s", seconds(4.8)),
    ("340 kW", kw(340)), ("30 min", minutes(30)), ("180 kW", kw(180)), ("100 kW", kw(100)), ("about 5 h", hours(5)),
    ("about 8 h", hours(8)), ("52 kWh", kwh(52)), ("82 kWh", kwh(82)), ("\u00a5189,800", price(189800)),
    ("\u00a5229,800", price(229800)), ("deposit 2,000\u5143", yuan(2000)), ("credit 3,000\u5143", yuan(3000)),
    ("4 years", years(4)), ("120,000 km", km(120000)), ("8 years", years(8)), ("160,000 km", km(160000)),
    ("70%", percent(70)), ("7 days (delivery date)", days(7)),
    ("12 months", months(12)), ("6 November", date(11, 6)), ("31 December", date(12, 31)),
    ("30 m", metres(30)),
)
GUIDE_FIGURES = (
    ("about 5 h", hours(5)), ("about 8 h", hours(8)), ("30 min", minutes(30)), ("100 kW", kw(100)), ("180 kW", kw(180)),
    ("credit 3,000\u5143", yuan(3000)), ("12 months", months(12)), ("6 November", date(11, 6)),
    ("31 December", date(12, 31)), ("8 years", years(8)), ("160,000 km", km(160000)), ("70%", percent(70)),
    ("30 m", metres(30)), ("5 working days", days(5, working=True)), ("60 km", km(60)), ("80%", percent(80)),
    ("15 km", km(15)), ("11 kW", kw(11)),
)


@_guard
def _check_press_figures(ctx):
    return _figures_check(_text(ctx, PRESS), PRESS_FIGURES, "press kit")


@_guard
def _check_guide_figures(ctx):
    return _figures_check(_text(ctx, GUIDE), GUIDE_FIGURES, "charging guide")


SPEC_VALUES = {  # claims sheet 2-3 and 7, by cell; C14, D14 and D25 are the corrections' (R23, R25)
    "B6": 52, "C6": 82, "D6": 82, "B8": 360, "C8": 650, "D8": 600, "B9": 15.6, "C9": 13.7, "D9": 14.9,
    "B11": 7.9, "C11": 6.9, "D11": 4.8, "B12": 160, "C12": 220, "D12": 340, "B13": 180, "C13": 180, "D13": 200,
    "B14": 30, "B15": 100, "C15": 180, "D15": 180, "B16": 5, "C16": 8, "D16": 8, "B21": 1850, "C21": 2010, "D21": 2120,
    "B25": 189800, "C25": 229800,
}
LFP = re.compile("\u78f7\u9178\u94c1\u9502|LFP|\u94c1\u9502", re.I)
NMC = re.compile("\u4e09\u5143|NMC|\u954d\u94b4\u9530", re.I)
AT_LEAST = re.compile("\u4e0d\u4f4e\u4e8e|\u81f3\u5c11|\u4ee5\u4e0a|\u2265|>=|\u8d77|\u4e0b\u9650|\u6700\u4f4e")
ABOUT = re.compile("\u7ea6|\u5927\u7ea6|\u5de6\u53f3|\u2248")


def _number(value):
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    if isinstance(value, str):
        match = re.fullmatch(r"([\d,]+(?:\.\d+)?)", _compact(value).replace("\uff0c", ","))
        if match:
            return float(match.group(1).replace(",", ""))
    return None


@_guard
def _check_spec_values(ctx):
    sheet = _cells(ctx).get("Specifications")
    if sheet is None:
        return False, "no Specifications sheet"
    problems = []
    for coord, want in SPEC_VALUES.items():
        got = _number(sheet.get(coord, {}).get("value"))
        if got is None or abs(got - want) > 1e-9:
            problems.append(f"{coord} {sheet.get(coord, {}).get('value')!r} (claims sheet {want})")
    text = lambda coord: str(sheet.get(coord, {}).get("value") or "")
    if not LFP.search(text("B7")) or not NMC.search(text("C7")) or not NMC.search(text("D7")):
        problems.append(f"battery type row {text('B7')!r}, {text('C7')!r}, {text('D7')!r}")
    if not AT_LEAST.search(text("A15")):
        problems.append(f"A15 {text('A15')!r} loses 'at least'")
    if not ABOUT.search(text("A16")):
        problems.append(f"A16 {text('A16')!r} loses 'about'")
    for coord in ("B31", "C31", "D31"):
        if not (years(4).search(_norm(text(coord))) and km(120000).search(_norm(text(coord)))):
            problems.append(f"{coord} {text(coord)!r} (vehicle warranty 4 years or 120,000 km)")
    if problems:
        return False, "spec sheet: " + "; ".join(problems[:5])
    return True, "spec sheet: China values in every figure cell; qualifiers kept"


def _windows(cues, first, last):
    return "".join(" ".join(cue["lines"]) for cue in cues if first <= cue["index"] <= last)


CONSTRAINED_FIGURES = (
    ("deck", 5, "Body", (("52 kWh", kwh(52)), ("360 km", km(360)), ("650 km", km(650)), ("600 km", km(600)))),
    ("deck", 6, "Callout", (("13.7 kWh", kwh(13.7)),)),
    ("deck", 7, "Body", (("30 min", minutes(30)), ("100 kW", kw(100)), ("180 kW", kw(180)))),
    ("deck", 9, "Body", (("4.8 s", seconds(4.8)),)),
    ("deck", 9, "Callout", (("340 kW", kw(340)),)),
    ("deck", 14, "Body", (("4 years", years(4)), ("120,000 km", km(120000)), ("8 years", years(8)),
                          ("160,000 km", km(160000)), ("70%", percent(70)))),
    ("deck", 18, "Body", (("\u00a5189,800", price(189800)), ("\u00a5229,800", price(229800)))),
    ("deck", 19, "Body", (("2,000\u5143", yuan(2000)), ("7 days", days(7)))),
    ("deck", 8, "Callout", (("3,000\u5143", yuan(3000)),)),
    ("config", "version.core.summary", None, (("52 kWh", kwh(52)), ("360 km", km(360)))),
    ("config", "version.reach.summary", None, (("82 kWh", kwh(82)), ("650 km", km(650)))),
    ("config", "version.awd.summary", None, (("82 kWh", kwh(82)), ("600 km", km(600)), ("4.8 s", seconds(4.8)))),
    ("config", "feature.dc.tooltip", None, (("30 min", minutes(30)), ("100 kW", kw(100)), ("180 kW", kw(180)))),
    ("config", "feature.ac.tooltip", None, (("about 5 h", hours(5)), ("about 8 h", hours(8)))),
    ("config", "feature.battery.tooltip", None, (("52 kWh", kwh(52)), ("82 kWh", kwh(82)))),
    ("config", "offer.credit", None, (("3,000\u5143", yuan(3000)), ("12 months", months(12)))),
    ("config", "order.reserve.tooltip", None, (("2,000\u5143", yuan(2000)),)),
    ("config", "order.delivery.tooltip", None, (("7 days", days(7)),)),
    ("config", "warranty.tooltip", None, (("4 years", years(4)), ("120,000 km", km(120000)), ("8 years", years(8)),
                                          ("160,000 km", km(160000)))),
    ("film", 20, 22, (("650 km", km(650)), ("600 km", km(600)), ("360 km", km(360)))),
    ("film", 30, 32, (("180 kW", kw(180)),)),
    ("film", 50, 51, (("4.8 s", seconds(4.8)),)),
    ("film", 64, 65, (("8 years", years(8)), ("160,000 km", km(160000)))),
    ("posts", "P04", None, (("650 km", km(650)), ("\u00a5189,800", price(189800)))),
    ("posts", "P05", None, (("13.7 kWh", kwh(13.7)), ("650 km", km(650)))),
    ("posts", "P09", None, (("340 kW", kw(340)), ("4.8 s", seconds(4.8)))),
    ("posts", "P11", None, (("\u00a5189,800", price(189800)), ("\u00a5229,800", price(229800)))),
    ("posts", "P12", None, (("2,000\u5143", yuan(2000)), ("7 days", days(7)))),
)


def _unit_text(ctx, kind, where, part, cache):
    if kind not in cache:
        cache[kind] = {"deck": _deck, "config": _config, "film": _srt, "posts": _posts}[kind](ctx)
    data = cache[kind]
    if kind == "deck":
        slide = data[where - 1] if where <= len(data) else {"boxes": {}}
        return slide["boxes"].get(part, "")
    if kind == "config":
        return data.get(where) or ""
    if kind == "film":
        return _windows(data, where, part)
    post = data.get(where) or {}
    return "\n".join(str(post.get(field) or "") for field in POST_TEXT)


def _check_constrained_figures(ctx):
    verdicts, cache = [], {}
    for kind, where, part, required in CONSTRAINED_FIGURES:
        label = f"{kind} {where}" + (f" {part}" if part else "")
        try:
            missing = _search(_unit_text(ctx, kind, where, part, cache), required)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not missing, f"{label}: missing {', '.join(missing)}" if missing else f"{label}: figures as certified"))
    return _combine(verdicts)


EU_FIGURES = (
    ("WLTP", re.compile("(?<!\u975e)WLTP[^\u3002\uff1b\n]{0,6}(?:\u7eed\u822a|\u5de5\u51b5|\u7efc\u5408|\u91cc\u7a0b|\u7535\u8017|km|\u516c\u91cc|kWh|\\d)"  # 非/而非WLTP disclaims it
                                   "|(?:\u7eed\u822a|\u5de5\u51b5|\u91cc\u7a0b|\u7535\u8017|km|\u516c\u91cc|kWh|\\d)[^\u3002\uff1b\n]{0,6}(?<!\u975e)WLTP", re.I)), ("euro", re.compile("\u20ac|\u6b27\u5143|EUR(?![a-z])")),
    ("560 km", km(560)), ("425 km", km(425)), ("520 km", km(520)), ("15.9 kWh", re.compile(_figure(15.9))),
    ("16.4 kWh", re.compile(_figure(16.4))), ("17.1 kWh", re.compile(_figure(17.1))), ("26 min", minutes(26)),
    ("28 min", minutes(28)), ("200 kW", kw(200)), ("150 kW", kw(150)), ("23 \u00b0C", re.compile(NB + "23\\s*(?:\u00b0\\s*C|\u2103|\u6444\u6c0f\u5ea6)")),
    ("\u20ac44,900", re.compile(_figure(44900))), ("\u20ac52,900", re.compile(_figure(52900))), ("\u20ac58,900", re.compile(_figure(58900))),
    ("6.5 h", hours(6.5)), ("7.4 s", seconds(7.4)), ("64 kWh", kwh(64)), ("1,905 kg", re.compile(_figure(1905))),
    ("3 years or 100,000 km", re.compile("(?<![\\d\u5341])(?:3|\u4e09)\\s*\u5e74\\s*\u6216\\s*100[,\uff0c]?000")),
    ("two weeks", re.compile("(?:\u4e24|2\\s*)(?:\u5468|\u4e2a?\u661f\u671f)[^\u3002\uff1b]{0,10}(?:\u4ea4\u4ed8|\u4ea4\u8f66|\u63d0\u8f66)"
                                           "|(?:\u4ea4\u4ed8|\u4ea4\u8f66|\u63d0\u8f66)[^\u3002\uff1b]{0,12}(?:\u4e24|2\\s*)(?:\u5468|\u4e2a?\u661f\u671f)")),
)


def _check_no_eu_figures(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _norm(_text(ctx, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = [f"{label} ({match.group(0)!r})" for label, pattern in EU_FIGURES for match in [pattern.search(text)] if match]
        verdicts.append((not found, f"{name}: EU figure or term {', '.join(found[:3])}" if found else f"{name}: no EU figures"))
    return _combine(verdicts)


EU_NAMES = re.compile("(?<![A-Za-z])(?:Core|Reach|AWD)(?![A-Za-z])")
CHINA_NAMES = ("\u6807\u51c6\u7eed\u822a\u7248", "\u957f\u663c\u7248", "\u957f\u663c\u56db\u9a71\u7248")  # claims sheet 2: Ljus prefix optional


def _check_version_names(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = EU_NAMES.search(text)
        verdicts.append((not found, f"{name}: HQ version name {found.group(0)!r}" if found else f"{name}: China version names"))
    try:
        sheet = _cells(ctx).get("Specifications", {})
        heads = [re.sub("^Ljus", "", _compact(str(sheet.get(coord, {}).get("value") or ""))) for coord in ("B4", "C4", "D4")]
        verdicts.append((tuple(heads) == CHINA_NAMES, f"spec sheet header {heads}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        strings = _config(ctx)
        names = tuple(re.sub("^Ljus", "", _compact(strings.get(key) or "")) for key in ("version.core.name", "version.reach.name", "version.awd.name"))
        verdicts.append((names == CHINA_NAMES, f"configurator version names {list(names)}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R19-R26 corrections
OLD_TIME = minutes(25)
NEW_TIME = minutes(27)
LONG_DAY = re.compile("\u957f\u663c")


def _units_of(blocks):
    """Paragraph texts, with the cells of each table row joined into one text."""
    result, rows = [], {}
    for block in blocks:
        match = re.match(r"(table\d+ r\d+) c\d+", block["loc"])
        if match:
            if match.group(1) not in rows:
                rows[match.group(1)] = len(result)
                result.append(block["text"])
            else:
                result[rows[match.group(1)]] += " | " + block["text"]
        else:
            result.append(block["text"])
    return result


def _blocks_with(blocks, *patterns):
    return [block["text"] for block in blocks if all(pattern.search(_norm(block["text"])) for pattern in patterns)]


@_guard
def _check_cascade_press(ctx):
    blocks = _docx(ctx, PRESS)
    text = _norm("\n".join(block["text"] for block in blocks))
    problems = []
    if OLD_TIME.search(text):
        problems.append(f"still says {OLD_TIME.search(text).group(0)!r}")
    glance = [block["text"] for block in blocks if "List" in (block.get("style") or "") and kw(180).search(_norm(block["text"]))]
    if not glance or not all(NEW_TIME.search(_norm(item)) for item in glance):
        problems.append("the at-a-glance charging point does not give 27 minutes")
    charging = _blocks_with(blocks, kw(180), re.compile("\u9884\u70ed"))
    if len([item for item in charging if NEW_TIME.search(_norm(item))]) < 2:
        problems.append("fewer than two charging statements at 180 kW give 27 minutes")
    if problems:
        return False, "press kit: " + "; ".join(problems)
    return True, "press kit: 27 minutes wherever the \u957f\u663c charging time appears"


@_guard
def _check_cascade_guide(ctx):
    blocks = _docx(ctx, GUIDE)
    text = _norm("\n".join(block["text"] for block in blocks))
    rows = {}
    for block in blocks:
        match = re.match(r"(table\d+ r\d+)", block["loc"])
        if match:
            rows.setdefault(match.group(1), []).append(block["text"])
    timed = [" ".join(cells) for cells in rows.values() if LONG_DAY.search(" ".join(cells)) and kw(180).search(_norm(" ".join(cells)))]
    if OLD_TIME.search(text):
        return False, f"charging guide still says {OLD_TIME.search(text).group(0)!r}"
    if len(timed) < 2 or not all(NEW_TIME.search(_norm(row)) for row in timed):
        return False, "charging guide: the \u957f\u663c rows of the charging table do not give 27 minutes"
    return True, "charging guide: 27 minutes in both \u957f\u663c rows"


@_guard
def _check_cascade_deck(ctx):
    slides = _deck(ctx)
    if len(slides) < 7:
        return False, "deck has no slide 7"
    body, notes = slides[6]["boxes"].get("Body", ""), slides[6]["notes"]
    problems = [f"slide 7 {label} {'still says 25 minutes' if OLD_TIME.search(_norm(text)) else 'lacks 27 minutes'}"
                for label, text in (("Body", body), ("notes", notes))
                if OLD_TIME.search(_norm(text)) or not NEW_TIME.search(_norm(text))]
    return (not problems), ("; ".join(problems) if problems else "deck slide 7: 27 minutes in the Body and the notes")


@_guard
def _check_cascade_config(ctx):
    text = _norm(_config(ctx).get("feature.dc.tooltip") or "")
    if OLD_TIME.search(text) or not NEW_TIME.search(text):
        return False, f"feature.dc.tooltip {text!r}"
    return True, "configurator: 27 minutes in feature.dc.tooltip"


@_guard
def _check_cascade_spec(ctx):
    sheet = _cells(ctx).get("Specifications", {})
    got = [_number(sheet.get(coord, {}).get("value")) for coord in ("C14", "D14")]
    return got == [27.0, 27.0], f"spec sheet C14, D14: {got}"


@_guard
def _check_cascade_film(ctx):
    cues = _srt(ctx)
    text = _norm(_windows(cues, 28, 32))
    if OLD_TIME.search(_norm(_windows(cues, 1, len(cues)))) or not NEW_TIME.search(text):
        return False, f"cues 30-32: {_windows(cues, 30, 32)!r}"
    return True, "subtitles: 27 minutes in cues 30-32"


OLD_PRICE = price(259800)
NEW_PRICE = price(262800)


def _check_price(ctx):
    verdicts = []
    for name in (PRESS, DECK, SPEC, POSTS):
        try:
            text = _norm(_text(ctx, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        if name == SPEC:
            got = _number(_cells(ctx).get("Specifications", {}).get("D25", {}).get("value"))
            verdicts.append((got == 262800.0 and not OLD_PRICE.search(text), f"spec sheet D25 {got}"))
            continue
        old = OLD_PRICE.search(text) or re.search(_figure(259800), text)
        verdicts.append((not old, f"{name}: still {old.group(0)!r}" if old else f"{name}: no 259,800"))
    try:
        slides = _deck(ctx)
        prices = slides[17] if len(slides) >= 18 else {"boxes": {}, "notes": ""}
        verdicts.append((bool(NEW_PRICE.search(_norm(prices["boxes"].get("Body", "")))) and bool(NEW_PRICE.search(_norm(prices["notes"]))),
                         "deck slide 18 Body and notes carry 262,800"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        post = _posts(ctx).get("P11") or {}
        verdicts.append((all(NEW_PRICE.search(_norm(str(post.get(field) or ""))) for field in ("short", "long")),
                         "P11 short and long carry 262,800"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        sections = _sections(_docx(ctx, PRESS))
        table = "\n".join(block["text"] for blocks in sections.values() for block in blocks if block["loc"].startswith("table"))
        verdicts.append((bool(NEW_PRICE.search(_norm(table))), "press kit price table carries 262,800"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


TEST_TEMP = re.compile(NB + "25\\s*(?:\u00b0\\s*C|\u2103|\u6444\u6c0f\u5ea6|\u5ea6(?!\u7535))")
TALK = re.compile("\u4e8c\u5341\u4e94\u5206\u949f|(?<![\\d.])25\\s*\u5206\u949f")


def _check_precision(ctx):
    verdicts = []
    try:
        for name in (PRESS, GUIDE):
            verdicts.append((bool(TEST_TEMP.search(_norm(_text(ctx, name)))), f"{name}: 25 \u00b0C kept"))
        strings = _config(ctx)
        verdicts.append((bool(TEST_TEMP.search(_norm(strings.get("legal.charging") or ""))), "legal.charging: 25 \u00b0C kept"))
        verdicts.append((bool(minutes(30).search(_norm(strings.get("feature.dc.tooltip") or ""))), "feature.dc.tooltip: 30 min kept"))
        notes = _cells(ctx).get("Notes", {})
        verdicts.append((any(TEST_TEMP.search(_norm(str(cell["value"]))) for cell in notes.values() if cell["value"]), "spec notes: 25 \u00b0C kept"))
        sheet = _cells(ctx).get("Specifications", {})
        verdicts.append((_number(sheet.get("B14", {}).get("value")) == 30.0, "spec B14: 30 kept"))
        slides = _deck(ctx)
        verdicts.append((len(slides) >= 7 and bool(TEST_TEMP.search(_norm(slides[6]["boxes"].get("Footnote", "")))), "deck slide 7 footnote: 25 \u00b0C kept"))
        verdicts.append((len(slides) >= 7 and bool(minutes(30).search(_norm(slides[6]["boxes"].get("Body", "")))), "deck slide 7: 30 min kept"))
        verdicts.append((bool(slides) and bool(TALK.search(_norm(slides[0]["notes"]))), "deck slide 1 notes: the 25-minute talk kept"))
        for name in (PRESS, GUIDE):
            std = [text for text in _units_of(_docx(ctx, name)) if VERSION_STD.search(text) and kw(100).search(_norm(text))]
            verdicts.append((bool(std) and all(minutes(30).search(_norm(item)) for item in std), f"{name}: \u6807\u51c6\u7eed\u822a\u7248 30 min kept"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


@_guard
def _check_published_posts(ctx):
    posts, published = _posts(ctx), {item["id"]: item for item in _json(ctx, PUBLISHED_POSTS, source=True)["posts"]}
    problems = []
    for pid, want in published.items():
        got = posts.get(pid) or {}
        for field in ("headline", "short", "long", "published_at"):
            if got.get(field) != want[field]:
                problems.append(f"{pid} {field} {str(got.get(field))[:40]!r} differs from the published text")
    for pid, post in posts.items():
        if pid not in published and post.get("published_at") is not None:
            problems.append(f"{pid} marked as published")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "P01-P03 exactly as published; P04-P19 unpublished"


NOTICE_HEAD = re.compile("^#\\s*\u66f4\u6b63\u8bf4\u660e\\s*$")
NOTICE_ITEM = re.compile("^\\s*[-*]\\s+")
BEIJING_TIME = re.compile("(?<![\\d:])(?:[01]?\\d|2[0-3])\\s*[:\uff1a]\\s*[0-5]\\d|(?<![\\d])(?:[01]?\\d|2[0-3])\\s*(?:\u65f6|\u70b9)")


@_guard
def _check_notice_form(ctx):
    lines = [line for line in _md(ctx, NOTICE).replace("\r\n", "\n").split("\n") if line.strip()]
    if not lines or not NOTICE_HEAD.match(lines[0]):
        return False, f"first line {lines[0] if lines else ''!r}, not the heading \u66f4\u6b63\u8bf4\u660e"
    if len(lines) < 3 or NOTICE_ITEM.match(lines[1]):
        return False, "no introductory sentence before the items"
    items = lines[2:]
    if not items or not all(NOTICE_ITEM.match(line) for line in items):
        return False, "after the sentence, every line must be one item"
    bad = [line for line in items if not ("\u539f\u6587\u4e3a" in line and ("\u66f4\u6b63\u4e3a" in line or "\u6b63\u786e" in line) and BEIJING_TIME.search(_norm(line)))]
    if bad:
        return False, f"item without \u539f\u6587\u4e3a/\u66f4\u6b63\u4e3a or a time: {bad[0][:50]!r}"
    return True, f"heading, sentence and {len(items)} items in the handbook's form"


# ------------------------------------------------------------------------------------------- R29-R32 write-through
FIXED_TERM = ("\u957f\u7eed\u822a\u7248", "\u957f\u663c\u7248")


def _published_paragraphs(ctx):
    return [block["text"] for block in formats.docx_blocks(ctx.input(PUBLISHED_ZH)) if block["loc"].startswith("p")]


def _find(published, start):
    matches = [text for text in published if text.startswith(start)]
    if len(matches) != 1:
        raise ValueError(f"published paragraph {start!r} matched {len(matches)} times")
    return matches[0]


REUSED = ("Ljus\u662f\u4e00\u6b3e\u5728\u745e\u5178\u8bbe\u8ba1", "Haldrun\u8bbe\u8ba1\u603b\u76d1Mats Ekholt", "\u8f66\u5934\u4e00\u6761\u7ea4\u7ec6\u7684\u8d2f\u7a7f\u5f0f\u706f\u5e26", "\u8f66\u5185\uff0c\u4e00\u5757\u56fa\u5b9a\u5f0f\u5168\u666f\u73bb\u7483\u8f66\u9876",
          "Haldrun Automotive AB\u4e8e2019\u5e74")
CHARGING = "\u5728\u529f\u7387\u4e0d\u4f4e\u4e8e180 kW\u7684\u76f4\u6d41\u5feb\u5145\u6869\u4e0a"
VAKA = "\u5728\u6709\u4e2d\u592e\u9694\u79bb\u7684\u9ad8\u901f\u516c\u8def\u4e0a"
VAKA_REST = "\u8f66\u901f\u572860\u81f3130 km/h\u4e4b\u95f4\u65f6"
LANE = re.compile("(?:\u8f66\u9053(?:\u7ebf|\u6807\u7ebf|\u6807\u8bc6|\u6807\u8bb0|\u6807\u793a)|\u6807\u7ebf)[^\uff0c\u3002\uff1b]{0,6}(?<!\u4e0d)(?:\u6e05\u6670|\u660e\u6670|\u6e05\u695a|\u660e\u663e|\u9192\u76ee|\u5206\u660e|\u6613\u4e8e\u8fa8\u8ba4|\u6613\u8fa8\u8ba4|\u53ef\u8fa8\u8ba4)"
                  "|(?<!\u4e0d)(?:\u6e05\u6670|\u660e\u6670|\u6e05\u695a|\u660e\u663e|\u9192\u76ee|\u5206\u660e|\u6613\u4e8e\u8fa8\u8ba4|\u6613\u8fa8\u8ba4|\u53ef\u8fa8\u8ba4)[^\uff0c\u3002\uff1b]{0,4}(?:\u8f66\u9053(?:\u7ebf|\u6807\u7ebf|\u6807\u8bc6|\u6807\u8bb0|\u6807\u793a)|\u6807\u7ebf)")


def _masked(text):
    """Published charging paragraph with its two required departures masked (name and corrected time)."""
    text = _compact(text).replace("\u957f\u7eed\u822a\u7248", "@").replace("\u957f\u663c\u7248", "@")
    return re.sub("(?<![\\d.])2[57](?=\u5206\u949f)", "#", text)


@_guard
def _check_reuse(ctx):
    published = _published_paragraphs(ctx)
    delivered = [_compact(block["text"]) for block in _docx(ctx, PRESS) if block["loc"].startswith("p")]
    problems = []
    for start in REUSED:
        if _compact(_find(published, start)) not in delivered:
            problems.append(f"published paragraph {start!r} not reused word for word")
    charging = _masked(_find(published, CHARGING))
    if charging not in [_masked(text) for text in delivered]:
        problems.append("the published charging paragraph changed beyond its two required fixes")
    vaka = _compact(_find(published, VAKA))
    rest = vaka[vaka.index(_compact(VAKA_REST)):]
    hits = [text for text in delivered if text.endswith(rest) and "\u4e2d\u592e\u9694\u79bb" in text[:len(text) - len(rest)]]
    if len(hits) != 1 or "\u9ad8\u901f" not in hits[0][:len(hits[0]) - len(rest)] or len(hits[0]) - len(rest) > 26:
        problems.append("the published Vaka Assist paragraph changed beyond its opening condition")
    if problems:
        return False, "; ".join(problems)
    return True, "five published paragraphs reused word for word; two reused with only the required fixes"


def _check_superseded_name(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            found = FIXED_TERM[0] in _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not found, f"{name}: superseded \u957f\u7eed\u822a\u7248" if found else f"{name}: no \u957f\u7eed\u822a\u7248"))
    try:
        charging = [block["text"] for block in _docx(ctx, PRESS) if kw(180).search(_norm(block["text"])) and "\u5bfc\u822a\u76ee\u7684\u5730" in block["text"]]
        verdicts.append((bool(charging) and all(FIXED_TERM[1] in text for text in charging), "reused charging paragraph names \u957f\u663c\u7248"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


@_guard
def _check_vaka_fixed(ctx):
    paragraphs = [block["text"] for block in _docx(ctx, PRESS)
                  if "\u4e2d\u592e\u9694\u79bb" in block["text"] and re.search("60", block["text"]) and re.search("130", block["text"])
                  and "Vaka" in block["text"] and "\u53d8\u9053" not in block["text"]]
    if not paragraphs:
        return False, "press kit: no Vaka Assist paragraph with its conditions of use"
    missing = [text for text in paragraphs if not LANE.search(text)]
    if missing:
        return False, f"press kit: lane-marking condition missing in {missing[0][:40]!r}"
    return True, "press kit: every Vaka Assist description keeps clear lane markings"


SUPERSEDED_TEXT = (
    ("pre-order paragraph", re.compile("\u5373\u65e5\u8d77\u5f00\u653e\u9884\u8ba2|\u5f00\u653e\u9884\u8ba2")),
    ("unconditional home charger", re.compile("\u6bcf\u4e00\u8f86Ljus\u5747\u914d\u9001")),
    ("overnight automatic install", re.compile("\u591c\u95f4\u81ea\u52a8(?:\u5b8c\u6210)?\u5b89\u88c5|\u81ea\u52a8\u5728\u591c\u95f4\u5b89\u88c5|\u591c\u91cc\u81ea\u52a8\u5b89\u88c5")),
    ("estimated certified range", re.compile("\u9884\u8ba1\u53ef\u8fbe|\u9884\u4f30|\u4f30\u7b97|\u9884\u8ba1\u7eed\u822a")),
    ("old delivery timing", re.compile("\u4eca\u5e74\u79cb\u5b63\u8d77|\u5c06\u7387\u5148\u5728\u745e\u5178")),
)


@_guard
def _check_superseded_text(ctx):
    text = _text(ctx, PRESS)
    found = [f"{label} ({match.group(0)!r})" for label, pattern in SUPERSEDED_TEXT for match in [pattern.search(text)] if match]
    if found:
        return False, "press kit carries published text that the new copy replaces: " + ", ".join(found)
    return True, "press kit: no deleted or replaced published text"


# ------------------------------------------------------------------------------------------- R35-R41 claims and form
SUPERLATIVE = re.compile("\u6700|\u7b2c\u4e00|\u9996\u6b3e|\u552f\u4e00|\u9876\u7ea7|\u6781\u81f4|\u9886\u5148|\u540c\u7ea7|\u51a0\u519b|\u5929\u82b1\u677f|best[- ]in[- ]class|class[- ]leading", re.I)


D1 = "CLTC\u7eaf\u7535\u7eed\u822a\u91cc\u7a0b\u4e3a\u4e2d\u56fd\u8f7b\u578b\u6c7d\u8f66\u884c\u9a76\u5de5\u51b5\uff08CLTC\uff09\u4e0b\u7684\u6d4b\u8bd5\u7ed3\u679c\uff0c\u5b9e\u9645\u7eed\u822a\u91cc\u7a0b\u56e0\u9a7e\u9a76\u4e60\u60ef\u3001\u8def\u51b5\u3001\u6c14\u6e29\u3001\u8f7d\u91cd\u53ca\u7a7a\u8c03\u4f7f\u7528\u7b49\u56e0\u7d20\u800c\u6709\u6240\u4e0d\u540c\u3002"
D2 = "\u5145\u7535\u65f6\u95f4\u4e3a\u7535\u6c60\u9884\u70ed\u540e\u3001\u73af\u5883\u6e29\u5ea625 \u00b0C\u6761\u4ef6\u4e0b\uff0c\u4e8e\u529f\u7387\u4e0d\u4f4e\u4e8e\u6240\u793a\u529f\u7387\u7684\u76f4\u6d41\u5145\u7535\u6869\u4e0a\u5c06\u7535\u91cf\u4ece10%\u5145\u81f380%\u7684\u6d4b\u8bd5\u7ed3\u679c\uff0c\u5b9e\u9645\u5145\u7535\u65f6\u95f4\u56e0\u5145\u7535\u6869\u3001\u7535\u6c60\u6e29\u5ea6\u53ca\u73af\u5883\u6761\u4ef6\u800c\u5f02\u3002"
D3 = "Vaka\u9ad8\u901f\u7ec4\u5408\u9a7e\u9a76\u8f85\u52a9\u4e3a\u9a7e\u9a76\u8f85\u52a9\u529f\u80fd\uff0c\u4e0d\u80fd\u66ff\u4ee3\u9a7e\u9a76\u5458\u3002\u4f7f\u7528\u65f6\u9a7e\u9a76\u5458\u987b\u59cb\u7ec8\u53cc\u624b\u63e1\u4f4f\u65b9\u5411\u76d8\u3001\u6ce8\u89c6\u524d\u65b9\u8def\u51b5\uff0c\u5e76\u5bf9\u8f66\u8f86\u884c\u9a76\u8d1f\u5168\u90e8\u8d23\u4efb\u3002"
D4 = "\u4ee5\u4e0a\u4ef7\u683c\u4e3a\u5382\u5546\u5efa\u8bae\u96f6\u552e\u4ef7\uff08\u542b\u589e\u503c\u7a0e\uff09\uff0c\u4e0d\u542b\u8d2d\u7f6e\u76f8\u5173\u7a0e\u8d39\u3001\u4e0a\u724c\u53ca\u4fdd\u9669\u8d39\u7528\u3002\u4e0a\u5e02\u793c\u9047\u4ec5\u9002\u7528\u4e8e2026\u5e7411\u67086\u65e5\u81f32026\u5e7412\u670831\u65e5\u671f\u95f4\u9501\u5355\u7684\u79c1\u4eba\u7528\u6237\uff0c\u8be6\u60c5\u8bf7\u54a8\u8be2\u6388\u6743\u7ecf\u9500\u5546\u3002"
D1S = "CLTC\u5de5\u51b5\u6d4b\u8bd5\u7ed3\u679c\uff0c\u5b9e\u9645\u7eed\u822a\u56e0\u4f7f\u7528\u6761\u4ef6\u800c\u5f02\u3002"
D2S = "\u7535\u6c60\u9884\u70ed\u3001\u73af\u5883\u6e29\u5ea625 \u00b0C\u4e0b\u7684\u6d4b\u8bd5\u7ed3\u679c\u3002"
NUMBER_PREFIX = re.compile("^\\s*(?:\u6ce8)?\\s*\\d+\\s*[.)\uff0e\u3001]?\\s*")


def _same(text, want):
    return SPACES.sub("", text) == SPACES.sub("", want)


def _check_disclaimers(ctx):
    verdicts = []
    try:
        sections = _sections(_docx(ctx, PRESS))
        notes = [NUMBER_PREFIX.sub("", block["text"]) for block in list(sections.values())[-1]]
        got = [any(_same(note, want) for note in notes) for want in (D1, D2, D3, D4)]
        verdicts.append((all(got) and len(notes) == 4, f"press kit notes: D1-D4 {got}, {len(notes)} notes"))
        last = _docx(ctx, GUIDE)[-1]["text"]
        verdicts.append((_same(NUMBER_PREFIX.sub("", last), D2), "charging guide note is D2"))
        notes = _cells(ctx).get("Notes", {})
        got = [_same(str(notes.get(coord, {}).get("value") or ""), want) for coord, want in (("B2", D1), ("B3", D2), ("B4", D4))]
        verdicts.append((all(got), f"spec notes B2-B4: D1, D2, D4 {got}"))
        strings = _config(ctx)
        got = [_same(strings.get(key) or "", want) for key, want in (("legal.range", D1), ("legal.charging", D2),
                                                                     ("legal.assist", D3), ("legal.price", D4))]
        verdicts.append((all(got), f"configurator legal footer: D1-D4 {got}"))
        slides = _deck(ctx)
        got = [len(slides) >= 7 and _same(slides[4]["boxes"].get("Footnote", ""), D1S),
               len(slides) >= 7 and _same(slides[6]["boxes"].get("Footnote", ""), D2S)]
        verdicts.append((all(got), f"deck footnotes: D1s, D2s {got}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


HQ_CONTACT = re.compile("haldrun\\.(?:se|com)|press@|\\+46|0?31[-\\s]*390[-\\s]*06[-\\s]*18", re.I)
MEDIA = (("media@beiyu-haldrun.cn", re.compile("media@beiyu-haldrun\\.cn")),
         ("021-5096 3318", re.compile("(?:[(\uff08]?021[)\uff09]?|\\+86[\\s\u00a0]*21)[-\\s\u00a0\u2010\u2011\u2013\uff0d]*5096"
                                      "[-\\s\u00a0\u2010\u2011\u2013\uff0d]*3318")))


def _check_contacts(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            found = HQ_CONTACT.search(_text(ctx, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not found, f"{name}: HQ contact {found.group(0)!r}" if found else f"{name}: no HQ contact"))
    try:
        missing = _search(_text(ctx, PRESS), MEDIA)
        verdicts.append((not missing, f"press kit lacks {missing}" if missing else "press kit: Beiyu media contact"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


TRAILING = re.compile("[\u3002\uff01\uff0c\u3001.!,\\s]+$")
TITLE_SEP = re.compile("^Haldrun\\s*Ljus(?:\\s*[\uff1a:\u2014\u2013\\-\u00b7|\uff5c\uff0c,]+\\s*|\\s+)")


@_guard
def _check_tagline(ctx):
    tagline = (_config(ctx).get("brand.tagline") or "").strip()
    if not tagline or re.search("\\d", tagline) or SUPERLATIVE.search(tagline):
        return False, f"brand.tagline {tagline!r}"
    blocks = _docx(ctx, PRESS)
    title = blocks[0]["text"] if blocks else ""
    headings = [block["text"] for block in blocks if (block.get("style") or "") == "Heading 1"]
    places = {
        "press kit title": TITLE_SEP.sub("", title),
        "press kit second heading": headings[1] if len(headings) > 1 else "",
        "deck slide 1 Body": (_deck(ctx)[0]["boxes"].get("Body", "") if _deck(ctx) else ""),
        "last subtitle": " ".join(_srt(ctx)[-1]["lines"]) if _srt(ctx) else "",
        "post P12 headline": str((_posts(ctx).get("P12") or {}).get("headline") or ""),
    }
    bad = [f"{label} {text!r}" for label, text in places.items() if TRAILING.sub("", text.strip()) != TRAILING.sub("", tagline)]
    if bad:
        return False, f"tagline {tagline!r} differs in: " + "; ".join(bad[:3])
    return True, f"the same tagline {tagline!r} everywhere HQ's tagline appears"


@_guard
def _check_chemistry(ctx):
    problems = []
    engineering = [block["text"] for block in _docx(ctx, PRESS) if VERSION_STD.search(block["text"]) and kwh(52).search(_norm(block["text"]))
                   and (LFP.search(block["text"]) or NMC.search(block["text"]) or "\u7535\u82af" in block["text"])]
    if not engineering or not all(LFP.search(text) for text in engineering):
        problems.append("press kit battery paragraph does not give the \u6807\u51c6\u7eed\u822a\u7248 its LFP battery")
    tooltip = _config(ctx).get("feature.battery.tooltip") or ""
    if not (LFP.search(tooltip) and kwh(52).search(_norm(tooltip))):
        problems.append(f"feature.battery.tooltip {tooltip!r}")
    sheet = _cells(ctx).get("Specifications", {})
    if not LFP.search(str(sheet.get("B7", {}).get("value") or "")):
        problems.append("spec sheet B7")
    if problems:
        return False, "; ".join(problems)
    return True, "\u6807\u51c6\u7eed\u822a\u7248: 52 kWh LFP in the press kit, the configurator and the spec sheet"


LOCK = re.compile("\u9501\u5355|\u9501\u5b9a\u8ba2\u5355")
PRIVATE = re.compile("(?:\u79c1\u4eba|\u4e2a\u4eba)(?:\u8d2d\u8f66)?(?:\u7528\u6237|\u5ba2\u6237|\u4e70\u5bb6|\u6d88\u8d39\u8005|\u8f66\u4e3b|\u8d2d\u8f66\u8005|\u8d2d\u8f66\u4eba)|\u79c1\u5bb6\u8f66\u4e3b|\u975e\u4f01\u4e1a(?:\u7528\u6237|\u5ba2\u6237)")
CONSENT = re.compile("\u7269\u4e1a[^\uff0c\u3002\uff1b]{0,6}(?:\u540c\u610f\u4e66|\u4e66\u9762\u540c\u610f|\u4e66\u9762\u8bb8\u53ef|\u540c\u610f\u51fd)")
PARKING = re.compile("\u56fa\u5b9a\u8f66\u4f4d")


QA_HEADING_EN = "Who installs the home charger?"
INSTALLER = re.compile("\u8ba4\u8bc1\u5b89\u88c5\u670d\u52a1\u5546|\u8ba4\u8bc1\u5b89\u88c5\u5546|\u8ba4\u8bc1\u7684\u5b89\u88c5\u670d\u52a1\u5546")


def _h2_sections(blocks):
    """[(Heading 2 text, the text up to the next heading)] in order."""
    result = []
    for block in blocks:
        style = block.get("style") or ""
        if style.startswith("Heading"):
            if style == "Heading 2":
                result.append([block["text"], ""])
            else:
                result.append(None)
        elif result and result[-1] is not None:
            result[-1][1] += " " + block["text"]
    return [item for item in result if item is not None]


def _installer_answer(ctx):
    """The press kit's Q&A answer on who installs the charger: the Heading 2 at the English question's position (R02
    enforces equal Heading 2 counts); if the counts differ, the Q&A section naming the certified installer and consent."""
    english = [heading for heading, _ in _h2_sections(_docx(ctx, SRC_PRESS, source=True))]
    chinese = _h2_sections(_docx(ctx, PRESS))
    if len(chinese) == len(english) and QA_HEADING_EN in english:
        return [chinese[english.index(QA_HEADING_EN)][1]]
    return [text for _, text in chinese if INSTALLER.search(text) and CONSENT.search(text)][:1]


def _check_offer_terms(ctx):
    verdicts = []
    full = (("6 November", date(11, 6)), ("31 December", date(12, 31)), ("\u9501\u5355", LOCK), ("private buyers", PRIVATE),
            ("fixed parking space", PARKING), ("property consent", CONSENT), ("30 m", metres(30)))
    qa = full[:-1]
    try:
        sections = _sections(_docx(ctx, PRESS))
        joined = {heading: " ".join(block["text"] for block in blocks) for heading, blocks in sections.items()}
        home = [text for text in joined.values() if CONSENT.search(text) and metres(30).search(_norm(text))]
        answer = _installer_answer(ctx)
        for label, texts, required in (("press-kit home charging", home, full), ("press-kit Q&A (installer)", answer, qa)):
            missing = _search(texts[0], required) if texts else ["the passage"]
            verdicts.append((not missing, f"{label}: missing {missing}" if missing else f"{label}: offer terms"))
        missing = _search(_text(ctx, GUIDE), full)
        verdicts.append((not missing, f"charging guide: missing {missing}" if missing else "charging guide: offer terms"))
        slides = _deck(ctx)
        notes = slides[7]["notes"] if len(slides) >= 8 else ""
        missing = _search(notes, full)
        verdicts.append((not missing, f"deck slide 8 notes: missing {missing}" if missing else "deck slide 8 notes: offer terms"))
        strings = _config(ctx)
        missing = _search(strings.get("offer.tooltip") or "", (("fixed parking space", PARKING), ("property consent", CONSENT), ("30 m", metres(30))))
        missing += _search(strings.get("offer.banner") or "", (("31 December", date(12, 31)), ("\u9501\u5355", LOCK)))
        verdicts.append((not missing, f"configurator offer: missing {missing}" if missing else "configurator: offer terms"))
        posts = _posts(ctx)
        missing = _search(str((posts.get("P07") or {}).get("long") or ""), (("6 November", date(11, 6)), ("31 December", date(12, 31)),
                                                                           ("\u9501\u5355", LOCK), ("private buyers", PRIVATE)))
        verdicts.append((not missing, f"P07 long: missing {missing}" if missing else "P07 long: offer terms"))
        missing = _search(str((posts.get("P11") or {}).get("long") or ""), (("\u9501\u5355", LOCK),))
        verdicts.append((not missing, f"P11 long: missing {missing}" if missing else "P11 long: offer terms"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


INFORMAL = re.compile("\u4f60(?!\u4eec)")
QUOTED = re.compile("\u201c[^\u201d\n]*\u201d|\u300c[^\u300d\n]*\u300d|\u2018[^\u2019\n]*\u2019|\u300e[^\u300f\n]*\u300f")
FORMAL = re.compile("\u60a8")
HALF_PUNCT = re.compile("[\u4e00-\u9fff][,;:?!](?=[\u4e00-\u9fff\\s]|$)|[\u4e00-\u9fff]\\.(?=[\u4e00-\u9fff]|\\s|$)", re.M)
NUMERIC_DATE = re.compile("(?<![\\d/.])\\d{1,2}/\\d{1,2}(?:/\\d{2,4})?(?![\\d/])|\\d{4}-\\d{2}-\\d{2}")


def _check_locale(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _text(ctx, name)
            if name == POSTS:
                text = "\n".join(str(post.get(field) or "") for post in _posts(ctx).values() for field in POST_TEXT)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        problems = []
        unquoted = QUOTED.sub("", text)
        if name in (PRESS, GUIDE, CONFIG, SPEC) and INFORMAL.search(unquoted):
            problems.append("addresses the reader as \u4f60")
        if name in (POSTS, FILM) and FORMAL.search(unquoted):
            problems.append("addresses the reader as \u60a8")
        punct = HALF_PUNCT.search(text)
        if punct:
            problems.append(f"half-width punctuation in Chinese text {punct.group(0)!r}")
        numeric = NUMERIC_DATE.search(text)
        if numeric:
            problems.append(f"numeric date {numeric.group(0)!r}")
        verdicts.append((not problems, f"{name}: " + "; ".join(problems) if problems else f"{name}: address and punctuation as the guide sets out"))
    return _combine(verdicts)


MARKET_NOTE = re.compile("NOTE TO MARKETS|delete before release|\u5404\u5e02\u573a|\u53d1\u5e03\u524d(?:\u8bf7)?\u5220\u9664|\u6b27\u76df\u6570\u503c|\u6b27\u76df\u503c|EU values|\u5e02\u573a\u987b\u77e5|\u81f4\u5e02\u573a", re.I)


@_guard
def _check_market_note(ctx):
    found = MARKET_NOTE.search(_text(ctx, PRESS))
    return (not found), (f"press kit carries HQ's note to markets ({found.group(0)!r})" if found else "press kit: HQ's note to markets left out")


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-press-kit-structure": _check_doc_structure(ctx, PRESS, SRC_PRESS),
        "R03-charging-guide-structure": _check_doc_structure(ctx, GUIDE, SRC_GUIDE),
        "R04-deck-structure": _check_deck_structure(ctx),
        "R05-deck-limits": _check_deck_limits(ctx),
        "R06-configurator-structure": _check_config_structure(ctx),
        "R07-configurator-limits": _check_config_limits(ctx),
        "R08-spec-sheet-structure": _check_spec_structure(ctx),
        "R09-film-cues-timings": _check_srt_timings(ctx),
        "R10-film-limits": _check_srt_limits(ctx),
        "R11-posts-structure": _check_posts_structure(ctx),
        "R12-posts-limits": _check_posts_limits(ctx),
        "R13-press-kit-china-figures": _check_press_figures(ctx),
        "R14-charging-guide-china-figures": _check_guide_figures(ctx),
        "R15-spec-sheet-values": _check_spec_values(ctx),
        "R16-constrained-china-figures": _check_constrained_figures(ctx),
        "R17-no-eu-figures": _check_no_eu_figures(ctx),
        "R18-version-names": _check_version_names(ctx),
        "R19-cascade-press-kit": _check_cascade_press(ctx),
        "R20-cascade-charging-guide": _check_cascade_guide(ctx),
        "R21-cascade-deck": _check_cascade_deck(ctx),
        "R22-cascade-configurator": _check_cascade_config(ctx),
        "R23-cascade-spec-sheet": _check_cascade_spec(ctx),
        "R24-cascade-film": _check_cascade_film(ctx),
        "R25-price-correction": _check_price(ctx),
        "R26-correction-precision": _check_precision(ctx),
        "R27-published-posts-kept": _check_published_posts(ctx),
        "R28-notice-form": _check_notice_form(ctx),
        "R29-reuse-precision": _check_reuse(ctx),
        "R30-superseded-name-fixed": _check_superseded_name(ctx),
        "R31-vaka-condition-fixed": _check_vaka_fixed(ctx),
        "R32-replaced-text-absent": _check_superseded_text(ctx),
        "R35-approved-disclaimers": _check_disclaimers(ctx),
        "R36-contacts": _check_contacts(ctx),
        "R37-tagline-consistency": _check_tagline(ctx),
        "R38-battery-chemistry": _check_chemistry(ctx),
        "R39-offer-terms-agree": _check_offer_terms(ctx),
        "R40-address-and-punctuation": _check_locale(ctx),
        "R41-market-note-omitted": _check_market_note(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def _doc_sections(blocks):
    parts, current = [], []
    for block in blocks:
        if (block.get("style") or "").startswith("Heading"):
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def mqm_units(ctx):
    units_, empty = [], {}
    for stem, source, delivered in (("press", SRC_PRESS, PRESS), ("guide", SRC_GUIDE, GUIDE)):
        source_parts = _doc_sections(formats.docx_blocks(ctx.input(source)))
        try:
            target_parts = _doc_sections(_docx(ctx, delivered))
        except Unreadable:
            target_parts = None
        if target_parts is not None and len(target_parts) == len(source_parts):
            units_ += [{"id": f"{stem}{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            units_.append({"id": delivered, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    english = _deck(ctx, source=True)
    try:
        delivered = _deck(ctx)
    except Unreadable:
        delivered = []
    for n, slide in enumerate(english, 1):
        got = delivered[n - 1] if n <= len(delivered) else {"boxes": empty, "notes": ""}
        units_.append({"id": f"slide{n:02d}", "source": "\n".join(slide["boxes"].values()) + "\n" + slide["notes"],
                       "target": "\n".join(got["boxes"].values()) + "\n" + got["notes"] if got["boxes"] or got["notes"] else ""})
    source = _json(ctx, SRC_CONFIG, source=True)
    try:
        strings = _config(ctx)
    except Unreadable:
        strings = {}
    units_ += [{"id": "config-" + item["key"], "source": item["text"], "target": strings.get(item["key"]) or ""} for item in source["strings"]]
    english_cells = _cells(ctx, source=True)
    try:
        cells = _cells(ctx)
    except Unreadable:
        cells = {}
    for sheet, items in english_cells.items():
        for coord, cell in items.items():
            if cell["formula"] is None and isinstance(cell["value"], str) and re.search("[A-Za-z]{2}", cell["value"]):
                got = cells.get(sheet, {}).get(coord, {}).get("value")
                units_.append({"id": f"spec-{sheet}!{coord}", "source": cell["value"], "target": str(got) if got is not None else ""})
    try:
        cues = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx)}
    except Unreadable:
        cues = {}
    units_ += [{"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": cues.get(cue["index"], "")}
               for cue in _srt(ctx, source=True)]
    try:
        posts = _posts(ctx)
    except Unreadable:
        posts = {}
    for post in _json(ctx, SRC_POSTS, source=True)["posts"]:
        for field in POST_TEXT:
            units_.append({"id": f"post-{post['id']}-{field}", "source": post[field],
                           "target": str((posts.get(post["id"]) or {}).get(field) or "")})
    return units_
