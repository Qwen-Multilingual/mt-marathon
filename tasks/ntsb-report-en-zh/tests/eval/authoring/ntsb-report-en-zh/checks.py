"""Deterministic checks and MQM unit alignment for ntsb-report-en-zh.

Every limit uses the counting rule of desk/formats-spec.en.md section 1, implemented once in units(); build.py
enforces the same limits on the golden package and the alternatives. Non-ASCII characters in string literals are
written as escapes (the readable source is kept by the author).
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

STORY = "main-story.zh-CN.docx"
EXPLAINER = "explainer-qa.zh-CN.docx"
LIVE = "live-updates.zh-CN.md"
PUSH = "push-alerts.zh-CN.json"
CARDS = "social-cards.zh-CN.json"
GRAPHIC = "explainer-graphic.zh-CN.pptx"
SRT = "briefing-excerpt.zh-CN.srt"
TIMELINE = "timeline.zh-CN.xlsx"
NOTICE = "correction-notice.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (STORY, EXPLAINER, LIVE, PUSH, CARDS, GRAPHIC, SRT, TIMELINE, NOTICE, QUERIES)
CHINESE = (STORY, EXPLAINER, LIVE, PUSH, CARDS, GRAPHIC, SRT, TIMELINE)
SRC_STORY = "bureau/main-story.en.docx"
SRC_EXPLAINER = "bureau/explainer-qa.en.docx"
SRC_LIVE = "bureau/live-updates.en.md"
SRC_PUSH = "bureau/push-alerts.en.json"
SRC_CARDS = "bureau/social-cards.en.json"
SRC_GRAPHIC = "bureau/explainer-graphic.en.pptx"
SRC_SRT = "bureau/briefing-excerpt.en.srt"
SRC_TIMELINE = "bureau/timeline.en.xlsx"
PREVIOUS_ZH = "previous/main-story-2026-10-21.zh-CN.docx"
STATEMENT_ZH = "statements/organiser-statement.zh-CN.md"

# ------------------------------------------------------------------------------------------- packet limits
# desk/formats-spec.en.md sections 2-6 (units under section 1).
PUSH_LIMITS = {"title": 15, "body": 50}
CARD_LIMITS = {"headline": 15, "body": 54, "source": 14}
GRAPHIC_LIMITS = [
    {"Title": 14, "Body": 61, "Status": 29},
    {"Title": 14, "Label1": 30, "Label2": 28, "Label3": 25, "Body": 37},
    {"Title": 14, "Label1": 23, "Label2": 14, "Label3": 25, "Body": 28},
    {"Title": 14, "Label1": 22, "Label2": 20, "Label3": 17, "Body": 40},
    {"Title": 14, "Label1": 21, "Label2": 27, "Label3": 27, "Body": 24},
    {"Title": 14, "Label1": 23, "Label2": 26, "Label3": 22, "Status": 12},
]
TIMELINE_LIMITS = {"D": 33, "E": 12}
SRT_LINE = 16
SRT_LINES = 2
SRT_CPS = 5


def units(text):
    """Formats spec 1: printable ASCII and every space count 1/2 unit, line breaks nothing, everything else 1."""
    total = 0.0
    for ch in text:
        if ch in "\n\r\v":
            continue
        total += 0.5 if (ch.isspace() or "\x21" <= ch <= "\x7e" or ch in "\u200b\ufeff") else 1.0
    return total


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0f\uff0d", "0123456789:.%/-")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")
QUOTED = re.compile("\u201c[^\u201d]*\u201d|\u300c[^\u300d]*\u300d|\u300e[^\u300f]*\u300f|\"[^\"\n]*\"|\u2018[^\u2019]*\u2019")


def _norm(text):
    return SPACES.sub(" ", text.translate(WIDTH))


def _compact(text):
    return SPACES.sub("", text.translate(WIDTH))


def _unquoted(text):
    return QUOTED.sub("", text)


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
class Unreadable(Exception):
    pass


def _path(ctx, name, source):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    return path


def _story(ctx, source=False, name=None):
    path = _path(ctx, name or (SRC_STORY if source else STORY), source)
    try:
        return formats.docx_blocks(path)
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as DOCX: {type(exc).__name__}") from None


def _md(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _json(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _items(ctx, name, key, source=False):
    data = _json(ctx, name, source)
    items = data.get(key) if isinstance(data, dict) else None
    if not isinstance(items, list):
        raise Unreadable(f"{name} has no {key} array")
    return {item.get("id"): item for item in items if isinstance(item, dict)}


def _field(items, ident, field):
    value = (items.get(ident) or {}).get(field)
    return value if isinstance(value, str) else ""


def _graphic(ctx, source=False):
    """[{"boxes": {name: text}, "names": [...], "notes": str}] per slide."""
    path = _path(ctx, SRC_GRAPHIC if source else GRAPHIC, source)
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
        raise Unreadable(f"{path.name} cannot be read as PPTX: {type(exc).__name__}") from None


def _box(slides, number, box):
    return slides[number - 1]["boxes"].get(box, "") if number <= len(slides) else ""


def _cells(ctx, source=False):
    path = _path(ctx, SRC_TIMELINE if source else TIMELINE, source)
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as XLSX: {type(exc).__name__}") from None


def _cell(cells, coord, sheet="Timeline"):
    value = cells.get(sheet, {}).get(coord, {}).get("value")
    return "" if value is None else str(value)


def _srt(ctx, source=False):
    path = _path(ctx, SRC_SRT if source else SRT, source)
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{path.name} cannot be parsed as SRT: {exc}") from None


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for key, item in value.items():
            if key != "_comment":
                yield from _strings(item)


def _text(ctx, name):
    """The whole delivered text of one deliverable (JSON _comment fields excluded)."""
    if name in (STORY, EXPLAINER):
        return "\n".join(block["text"] for block in _story(ctx, name=name))
    if name == GRAPHIC:
        return "\n".join("\n".join(slide["boxes"].values()) + "\n" + slide["notes"] for slide in _graphic(ctx))
    if name in (PUSH, CARDS):
        return "\n".join(_strings(_json(ctx, name)))
    if name == TIMELINE:
        return "\n".join(str(cell["value"]) for cells in _cells(ctx).values() for cell in cells.values()
                         if cell["value"] is not None)
    if name == SRT:
        return "\n".join("\n".join(cue["lines"]) for cue in _srt(ctx))
    return _md(ctx, name)


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


def _paragraphs(blocks):
    return [block["text"] for block in blocks if block["loc"].startswith("p")]


def _body(blocks):
    """Story body paragraphs: Normal paragraphs after the byline (Title, Subtitle, headings excluded)."""
    return [block["text"] for block in blocks
            if block["loc"].startswith("p") and not (block.get("style") or "").startswith(("Title", "Subtitle", "Heading"))]


def live_entries(text):
    """[(heading, body)] for each '## ' entry of a live-updates file; the intro is entry ('', intro)."""
    entries, current = [["", []]], None
    for line in text.replace("\r\n", "\n").split("\n"):
        if line.startswith("## "):
            entries.append([line[3:].strip(), []])
        elif not line.startswith("# "):
            entries[-1][1].append(line)
    return [(heading, "\n".join(body).strip()) for heading, body in entries]


def _live(ctx):
    """{English heading (or 'intro'): delivered Chinese entry}, aligned by position with the English entries."""
    english = live_entries(_md(ctx, SRC_LIVE, source=True))
    chinese = live_entries(_md(ctx, LIVE))
    if len(english) != len(chinese):
        raise Unreadable(f"live updates: {len(chinese) - 1} entries do not align with the English {len(english) - 1}")
    return {heading or "intro": body for (heading, _), (_, body) in zip(english, chinese)}


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<![\\d.,])"
NA = "(?![\\d]|[.,]\\d)"
CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CNB = "(?<![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07])"
CNA = "(?![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])"


def cn(n):
    """A Chinese numeral for 1-99 as a regex alternation (\u4e24 for 2), guarded against longer numerals."""
    if n < 10:
        alts = [CN_DIGITS[n]] + (["\u4e24"] if n == 2 else [])
    elif n < 20:
        alts = ["\u5341" + (CN_DIGITS[n - 10] if n > 10 else "")]
    else:
        tens, rest = divmod(n, 10)
        alts = [CN_DIGITS[tens] + "\u5341" + (CN_DIGITS[rest] if rest else "")]
    return CNB + "(?:" + "|".join(alts) + ")" + CNA


def _figure(value):
    """A figure with or without its thousands separator (comma of either width, or a space)."""
    text = str(value)
    whole, frac = (text.split(".") + [""])[:2]
    if len(whole) > 3:
        whole = whole[:-3] + "[,\uff0c\\s\u00a0\u2009\u202f]?" + whole[-3:]
    return NB + whole + ("\\." + frac if frac else "") + NA


def count(n):
    return "(?:" + _figure(n) + "|" + cn(n) + ")" if n < 100 else _figure(n)


def _p(*parts):
    return re.compile("".join(parts))


def metres(value):
    return _p(_figure(value), "\\s*(?:\u7c73|m(?![a-zA-Z]))")


def feet(value):
    return _p(_figure(value), "\\s*(?:\u82f1\u5c3a|ft(?![a-zA-Z])|\u544e)")


def feet_first(foot, metre):
    return _p(_figure(foot), "\\s*(?:\u82f1\u5c3a|ft(?![a-zA-Z])|\u544e)\\s*[\uff08(]\\s*(?:\u7ea6\u5408|\u5408\u7ea6|\u7ea6|\u5373\u7ea6)\\s*", _figure(metre), "\\s*(?:\u7c73|m(?![a-zA-Z]))\\s*[\uff09)]")


def knots(value):
    return _p(_figure(value), "\\s*(?:\u8282|kn(?:ots?)?(?![a-zA-Z]))")


def hours(value):
    return _p(_figure(value), "\\s*(?:\u4e2a|\u98de\u884c)?\u5c0f\u65f6")


def km(value):
    return _p(_figure(value), "\\s*(?:\u516c\u91cc|\u5343\u7c73|km(?![a-zA-Z]))")


def degrees(value):
    return _p(_figure(value), "\\s*(?:\u5ea6|\u00b0)")


def clock(h, m, s=None):
    """A clock time: 9:48, 09:48, 9\u65f648\u5206 (seconds 9:48:14, 9\u65f648\u520614\u79d2)."""
    hh = "0?" + str(h) if h < 10 else str(h)
    tail = "(?!\\d|\\s*[:\uff1a]\\s*\\d)"  # a colon is a seconds field only when a digit follows (09:44：风向… is a label)
    colon = "(?<![\\d:])" + hh + "\\s*[:\uff1a]\\s*" + f"{m:02d}" + ("\\s*[:\uff1a]\\s*" + f"{s:02d}" if s is not None else "") + tail
    chinese = ("(?<!\\d)" + hh + "\\s*[\u65f6\u70b9]\\s*" + f"{m:02d}" + "\\s*\u5206?"
               + ("\\s*" + f"{s:02d}" + "\\s*\u79d2" if s is not None else tail))
    return re.compile("(?:" + colon + "|" + chinese + ")")


def date(month, day):
    return re.compile("(?:" + NB + str(month) + "|" + cn(month) + ")\\s*\u6708\\s*(?:" + NB + str(day) + "|" + cn(day) + ")\\s*[\u65e5\u53f7]")


def literal(text):
    return re.compile(re.escape(text))


LOCAL = re.compile("\u5f53\u5730\u65f6\u95f4")
CAUSE = re.compile("\u53ef\u80fd\u539f\u56e0")
INJURY_GAP = "(?:(?!\u91cd\u4f24|\u8f7b\u4f24)[^\u3002\uff1b\\n]){0,16}?"  # may hold commas, brackets and dashes, never another injury word
INJURY_BACK = "(?:(?!\u91cd\u4f24|\u8f7b\u4f24)[^\uff0c\u3002\uff1b\u3001\\n\\d]){0,8}?"  # reverse order: 重伤……5人


def serious(n):
    return _injury(n, "\u91cd\u4f24")


def minor(n):
    return _injury(n, "\u8f7b\u4f24")


def _injury(n, word):
    """N people in an NTSB injury category, in either order: 5\u4eba\u53d7\u91cd\u4f24, \u4e94\u540d\u4e58\u5ba2\u53d7\u4e86\u91cd\u4f24, 5\u4eba\u4f24\u52bf\u4e3a\u91cd\u4f24, \u53d7\u91cd\u4f24\u7684\u67095\u4eba, \u91cd\u4f24\uff1a5\u4eba,
    \u91cd\u4f24\u80055\u4eba, \u5341\u4e00\u4eba\uff0c\u5373\u5341\u540d\u4e58\u5ba2\u548c\u4e00\u540d\u4e58\u52a1\u5458\uff0c\u53d7\u4e86\u8f7b\u4f24, and telegraphic 5\u91cd\u4f2410\u8f7b\u4f24 (1.0.1)."""
    people = "\\s*(?:\u4e2a)?\\s*(?:\u4eba|\u540d|\u4f4d)"
    return re.compile("(?:" + count(n) + people + INJURY_GAP + word + "|" + word + "(?:\u8005|\u4eba\u6570|\u7684)?\\s*(?:\u4e3a|\u6709|\u5171|\u8fbe|\u8ba1|\u662f|\uff1a|:)?\\s*"
                      + count(n) + people + "|" + word + INJURY_BACK + count(n) + people
                      + "|" + count(n) + "\\s*(?:\u540d|\u4eba)?\\s*" + word + ")")


def _search(text, required):
    norm = _norm(text)
    return [label for label, pattern in required if not pattern.search(norm)]


def _figures_check(text, required, label):
    missing = _search(text, required)
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:8])
    return True, f"{label}: all {len(required)} figures present"


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in DELIVERABLES:
        try:
            text = _text(ctx, name)
            verdicts.append((bool(text.strip()), f"{name} opens" if text.strip() else f"{name} is empty"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- structure and limits
def _headings(blocks, level):
    return [block["text"] for block in blocks if (block.get("style") or "") == f"Heading {level}"]


def _check_story_structure(ctx):
    verdicts = []
    for name, source in ((STORY, SRC_STORY), (EXPLAINER, SRC_EXPLAINER)):
        try:
            got, want = _story(ctx, name=name), _story(ctx, source=True, name=source)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        styles = [block.get("style") or "" for block in got]
        problems = []
        if "Title" not in styles:
            problems.append("no Title paragraph")
        if not any(style.startswith("Subtitle") for style in styles):
            problems.append("no Subtitle paragraph")
        if len(_headings(got, 2)) != len(_headings(want, 2)):
            problems.append(f"{len(_headings(got, 2))} section headings; the English has {len(_headings(want, 2))}")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else
                                                      f"title, standfirst and {len(_headings(want, 2))} headings as in the English")))
    return _combine(verdicts)


@_guard
def _check_live_structure(ctx):
    got, want = live_entries(_md(ctx, LIVE)), live_entries(_md(ctx, SRC_LIVE, source=True))
    text = _md(ctx, LIVE)
    problems = []
    if not re.search("^# \\S", text, re.M):
        problems.append("no '# ' title line")
    if len(got) != len(want):
        problems.append(f"{len(got) - 1} entries; the English has {len(want) - 1}")
    empty = [heading for heading, body in got[1:] if not body.strip()]
    if empty:
        problems.append(f"empty entry {empty[0]!r}")
    if problems:
        return False, "live updates: " + "; ".join(problems)
    return True, f"live updates: {len(want) - 1} entries, each under its own heading"


EDT = re.compile("(\\d{1,2}):(\\d{2}) (a|p)\\.m\\. EDT")


def beijing(heading):
    """The Beijing stamp of an English EDT heading (22 October 2026): (day, hour, minute)."""
    match = EDT.fullmatch(heading)
    hour, minute = int(match.group(1)) % 12 + (12 if match.group(3) == "p" else 0), int(match.group(2))
    hour += 12
    return (22 + hour // 24, hour % 24, minute)


@_guard
def _check_live_headings(ctx):
    got, want = live_entries(_md(ctx, LIVE)), live_entries(_md(ctx, SRC_LIVE, source=True))
    if len(got) != len(want):
        return False, "live updates: entries do not align with the English"
    problems = []
    for (heading, _), (english, _) in zip(got[1:], want[1:]):
        day, hour, minute = beijing(english)
        pattern = re.compile("^(?:\u5317\u4eac\u65f6\u95f4)?\\s*(?:2026\\s*\u5e74\\s*)?10\\s*\u6708\\s*" + str(day) + "\\s*\u65e5\\s*(?:" + f"0?{hour}" + "\\s*[:\uff1a]\\s*" + f"{minute:02d}"
                             + "|" + f"0?{hour}" + "\\s*[\u65f6\u70b9]\\s*" + f"{minute:02d}" + "\\s*\u5206?)\\s*(?:\uff08?\u5317\u4eac\u65f6\u95f4\uff09?)?\\s*(?:[\uff08(][^\uff08()\uff09]*[\uff09)])?$")
        if not pattern.search(_norm(heading).strip()):
            problems.append(f"heading {heading!r} for {english} (Beijing 10\u6708{day}\u65e5{hour:02d}:{minute:02d})")
    intro = _norm(got[0][1])
    if "\u5317\u4eac\u65f6\u95f4" not in intro:
        problems.append("the intro does not say the entry times are Beijing time")
    if problems:
        return False, "live updates: " + "; ".join(problems[:4])
    return True, "live updates: every heading in Beijing time with its Beijing date; intro says so"


def _keys_problem(data, source, keys):
    if not isinstance(data, dict) or list(data) != list(source):
        return f"top-level keys {list(data) if isinstance(data, dict) else type(data).__name__}; the English has {list(source)}"
    if data.get("locale") != "zh-CN":
        return f"locale {data.get('locale')!r}"
    for key in keys:
        if data.get(key) != source.get(key):
            return f"{key} changed"
    return None


@_guard
def _check_push_structure(ctx):
    data, source = _json(ctx, PUSH), _json(ctx, SRC_PUSH, source=True)
    problem = _keys_problem(data, source, ("desk", "story"))
    if problem:
        return False, "pushes: " + problem
    got, want = data.get("pushes"), source["pushes"]
    if not isinstance(got, list) or len(got) != len(want):
        return False, f"pushes: {len(got) if isinstance(got, list) else 0} pushes; the English has {len(want)}"
    for item, english in zip(got, want):
        if not isinstance(item, dict) or list(item) != list(english):
            return False, f"push {english['id']}: keys differ from the English"
        if item["id"] != english["id"] or item["sent"] != english["sent"]:
            return False, f"push {english['id']}: id or sent changed ({item.get('id')!r}, {item.get('sent')!r})"
        if any(not isinstance(item[field], str) or not item[field].strip() or "\n" in item[field] for field in PUSH_LIMITS):
            return False, f"push {english['id']}: an empty or multi-line field"
    return True, f"{len(got)} pushes with the English ids, keys and sent times; locale zh-CN"


def push_problems(pushes):
    return [f"push {item.get('id')} {field} {units(item[field]):g} units (limit {limit})"
            for item in pushes for field, limit in PUSH_LIMITS.items()
            if isinstance(item.get(field), str) and units(item[field]) > limit]


@_guard
def _check_push_limits(ctx):
    problems = push_problems(list(_items(ctx, PUSH, "pushes").values()))
    return (not problems), ("; ".join(problems[:4]) if problems else "every push title and body within its limit")


@_guard
def _check_card_structure(ctx):
    data, source = _json(ctx, CARDS), _json(ctx, SRC_CARDS, source=True)
    problem = _keys_problem(data, source, ("desk", "story", "_comment"))
    if problem:
        return False, "cards: " + problem
    got, want = data.get("cards"), source["cards"]
    if not isinstance(got, list) or len(got) != len(want):
        return False, f"cards: {len(got) if isinstance(got, list) else 0} cards; the English has {len(want)}"
    for item, english in zip(got, want):
        if not isinstance(item, dict) or list(item) != list(english):
            return False, f"card {english['id']}: keys differ from the English"
        if item["id"] != english["id"] or item.get("_comment") != english.get("_comment"):
            return False, f"card {english['id']}: id or _comment changed"
        if any(not isinstance(item[field], str) or not item[field].strip() for field in CARD_LIMITS):
            return False, f"card {english['id']}: an empty field"
    return True, f"{len(got)} cards with the English ids and keys; _comment fields as written; locale zh-CN"


def card_problems(cards):
    return [f"card {item.get('id')} {field} {units(item[field]):g} units (limit {limit})"
            for item in cards for field, limit in CARD_LIMITS.items()
            if isinstance(item.get(field), str) and units(item[field]) > limit]


@_guard
def _check_card_limits(ctx):
    problems = card_problems(list(_items(ctx, CARDS, "cards").values()))
    return (not problems), ("; ".join(problems[:4]) if problems else "every card field within its limit")


@_guard
def _check_graphic_structure(ctx):
    got, want = _graphic(ctx), _graphic(ctx, source=True)
    if len(got) != len(want):
        return False, f"graphic: {len(got)} slides; the English has {len(want)}"
    for number, (slide, english) in enumerate(zip(got, want), 1):
        if sorted(slide["names"]) != sorted(english["names"]) or sorted(slide["boxes"]) != sorted(english["boxes"]):
            return False, f"graphic slide {number}: boxes {sorted(slide['names'])}; the English has {sorted(english['names'])}"
        if any(not text.strip() for text in slide["boxes"].values()):
            return False, f"graphic slide {number}: an empty box"
        if not slide["notes"].strip():
            return False, f"graphic slide {number}: no source line in the notes"
    return True, f"graphic: {len(got)} slides with the English named boxes and notes"


def graphic_problems(slides):
    problems = []
    for number, slide in enumerate(slides, 1):
        limits = GRAPHIC_LIMITS[number - 1] if number <= len(GRAPHIC_LIMITS) else {}
        for box, text in slide["boxes"].items():
            if box in limits and units(text) > limits[box]:
                problems.append(f"graphic slide {number} {box} {units(text):g} units (limit {limits[box]})")
    return problems


@_guard
def _check_graphic_limits(ctx):
    problems = graphic_problems(_graphic(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every graphic box within its limit")


@_guard
def _check_timeline_structure(ctx):
    got, want = _cells(ctx), _cells(ctx, source=True)
    if list(got) != list(want):
        return False, f"timeline: sheets {list(got)}; the English has {list(want)}"
    problems = []
    for sheet in want:
        values = {coord for coord, cell in got[sheet].items() if cell["value"] not in (None, "")}
        wanted = {coord for coord, cell in want[sheet].items() if cell["value"] not in (None, "")}
        if values != wanted:
            problems.append(f"{sheet}: cells moved (missing {sorted(wanted - values)[:3]}, extra {sorted(values - wanted)[:3]})")
    for coord, cell in want["Timeline"].items():
        if coord[0] in "ABC" and int(coord[1:]) > 1 and str(got["Timeline"].get(coord, {}).get("value")) != str(cell["value"]):
            problems.append(f"Timeline!{coord} {got['Timeline'].get(coord, {}).get('value')!r}; the English has {cell['value']!r}")
        if coord[0] == "E" and int(coord[1:]) > 1 and not SOURCE_NAMES[cell["value"]].search(str(got["Timeline"].get(coord, {}).get("value") or "")):
            problems.append(f"Timeline!{coord} {got['Timeline'].get(coord, {}).get('value')!r} is not the Chinese of {cell['value']!r}")
    if problems:
        return False, "timeline: " + "; ".join(problems[:4])
    return True, "timeline: sheets and cell positions as in the English; dates and times unchanged; Source column translated"


SOURCE_NAMES = {"NTSB": re.compile("NTSB|\u8fd0\u8f93\u5b89\u5168\u59d4\u5458\u4f1a"), "Airport": re.compile("\u673a\u573a"), "Bellwind": re.compile("\u8d1d\u5c14\u6e29\u5fb7\u822a\u7a7a")}


def timeline_problems(cells):
    sheet = cells.get("Timeline", {})
    return [f"timeline {coord} {units(str(cell['value'])):g} units (limit {TIMELINE_LIMITS[coord[0]]})"
            for coord, cell in sheet.items() if coord[0] in TIMELINE_LIMITS and int(coord[1:]) > 1
            and cell["value"] is not None and units(str(cell["value"])) > TIMELINE_LIMITS[coord[0]]]


@_guard
def _check_timeline_limits(ctx):
    problems = timeline_problems(_cells(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every event and source cell within its limit")


@_guard
def _check_srt_timings(ctx):
    cues, source = _srt(ctx), _srt(ctx, source=True)
    if [cue["index"] for cue in cues] != list(range(1, len(source) + 1)):
        return False, f"{len(cues)} cues; the English has cues 1..{len(source)}"
    changed = [cue["index"] for cue, want in zip(cues, source) if (cue["start"], cue["end"]) != (want["start"], want["end"])]
    if changed:
        return False, f"cue {changed[0]} retimed ({len(changed)} cues)"
    return True, f"{len(cues)} cues with the English numbers and timings"


BRACKETS = re.compile("[\\[\\](){}\u3010\u3011\uff08\uff09\u3014\u3015\uff3b\uff3d]|\u8bd1\u6ce8|\u8bd1\u8005\u6ce8")


def cue_seconds(cue):
    return (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0


def srt_problems(cues):
    problems = []
    for cue in cues:
        lines = [line for line in cue["lines"] if line.strip()]
        if not lines or len(lines) > SRT_LINES:
            problems.append(f"cue {cue['index']} has {len(lines)} lines")
            continue
        long = [line for line in lines if units(line) > SRT_LINE]
        if long:
            problems.append(f"cue {cue['index']} line of {units(long[0]):g} units (limit {SRT_LINE})")
        total = sum(units(line) for line in lines)
        if total > SRT_CPS * cue_seconds(cue) + 1e-9:
            problems.append(f"cue {cue['index']} has {total:g} units in {cue_seconds(cue):g} s")
        if any(BRACKETS.search(line) for line in lines):
            problems.append(f"cue {cue['index']} carries a bracket or note")
    return problems


@_guard
def _check_srt_limits(ctx):
    problems = srt_problems(_srt(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every cue within its line, length and reading-speed limits")


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    from pptx import Presentation

    out_dir = Path(out_dir)
    slides = [{"boxes": {shape.name: shape.text_frame.text for shape in slide.shapes if shape.has_text_frame}}
              for slide in Presentation(str(out_dir / GRAPHIC)).slides]
    pushes = json.loads((out_dir / PUSH).read_text(encoding="utf-8"))["pushes"]
    cards = json.loads((out_dir / CARDS).read_text(encoding="utf-8"))["cards"]
    cues = formats.parse_srt((out_dir / SRT).read_text(encoding="utf-8"))
    cells = formats.xlsx_cells(out_dir / TIMELINE)
    return push_problems(pushes) + card_problems(cards) + graphic_problems(slides) + timeline_problems(cells) + srt_problems(cues)


# ------------------------------------------------------------------------------------------- injuries: cascade and timing
def _new_count(text):
    norm = _norm(text)
    return bool(serious(5).search(norm)) and bool(minor(10).search(norm))


def _old_count(text):
    norm = _norm(_unquoted(text))
    return bool(serious(4).search(norm) or minor(11).search(norm))


def _cascade_unit(label, text):
    if _old_count(text):
        return False, f"{label} still gives four serious or eleven minor injuries"
    if not _new_count(text):
        return False, f"{label} lacks five serious and ten minor injuries"
    return True, f"{label}: five serious, ten minor"


def _injury_paragraph(paragraphs):
    found = [text for text in paragraphs if "\u91cd\u4f24" in text and literal("74").search(_norm(text)) and "\u8f7b\u4f24" in text]
    return found[0] if found else ""


@_guard
def _check_cascade_story(ctx):
    body = _body(_story(ctx))
    text = "\n".join(body)
    if _old_count(text):
        return False, "main story still gives four serious or eleven minor injuries"
    paragraph = _injury_paragraph(body)
    return _cascade_unit("main story injury paragraph", paragraph) if paragraph else (False, "main story: no injury paragraph with 74 aboard")


LIVE_COUNTS = ("10:06 a.m. EDT", "4:20 p.m. EDT")  # entries filed before the update that give the NTSB's count
LIVE_RECLASSIFIED = "6:40 p.m. EDT"  # "up from four in its preliminary report": filed after the update


@_guard
def _check_cascade_live(ctx):
    live = _live(ctx)
    stale = [heading for heading, body in live.items() if heading != LIVE_RECLASSIFIED and _old_count(body)]
    if stale:
        return False, f"live entry for {stale[0]} still gives four serious or eleven minor injuries"
    return _combine([_cascade_unit("live entry for " + heading, live[heading]) for heading in LIVE_COUNTS])


@_guard
def _check_cascade_explainer(ctx):
    body = _body(_story(ctx, name=EXPLAINER))
    if _old_count("\n".join(body)):
        return False, "explainer still gives four serious or eleven minor injuries"
    paragraph = _injury_paragraph(body)
    return _cascade_unit("explainer injury paragraph", paragraph) if paragraph else (False, "explainer: no injury paragraph with 74 aboard")


@_guard
def _check_cascade_push(ctx):
    return _cascade_unit("push P06", _field(_items(ctx, PUSH, "pushes"), "P06", "body"))


@_guard
def _check_cascade_cards(ctx):
    return _cascade_unit("card C05", _field(_items(ctx, CARDS, "cards"), "C05", "body"))


@_guard
def _check_cascade_graphic(ctx):
    return _cascade_unit("graphic slide 4 Label2", _box(_graphic(ctx), 4, "Label2"))


@_guard
def _check_cascade_timeline(ctx):
    text = _cell(_cells(ctx), "D20")
    ok, why = _cascade_unit("timeline D20", text)
    if ok and not re.search(count(59) + "\\s*(?:\u4eba|\u540d|\\s*(?=\u672a\u53d7?\u4f24|\u65e0\u4f24|\u6ca1\u6709\u53d7\u4f24))", _norm(text)):
        return False, f"timeline D20 loses the 59 uninjured: {text!r}"
    return ok, why


def _sent_unit(label, text):
    norm = _norm(text)
    if serious(5).search(norm) or minor(10).search(norm):
        return False, f"{label} was corrected after it went out"
    if not (serious(4).search(norm) and minor(11).search(norm)):
        return False, f"{label} does not keep four serious and eleven minor injuries as sent"
    return True, f"{label}: as sent"


@_guard
def _check_sent_kept(ctx):
    pushes, cards = _items(ctx, PUSH, "pushes"), _items(ctx, CARDS, "cards")
    verdicts = [_sent_unit("push P03 body", _field(pushes, "P03", "body")),
                _sent_unit("card C02 body", _field(cards, "C02", "body"))]
    for label, text in (("push P03 title", _field(pushes, "P03", "title")), ("card C02 headline", _field(cards, "C02", "headline"))):
        norm = _norm(text)
        ok = bool(re.search(count(4) + "\\s*(?:\u4eba|\u540d)", norm)) and not re.search(count(5) + "\\s*(?:\u4eba|\u540d)", norm)
        verdicts.append((ok, f"{label}: {'as sent' if ok else repr(text)}"))
    return _combine(verdicts)


def _has(text, *patterns):
    norm = _norm(text)
    return all(pattern.search(norm) for pattern in patterns)


HOSPITAL = re.compile("\u533b\u9662|\u9001\u533b|\u4f4f\u9662")
# 1.1.1: the English 'gusting 19' carries no unit of its own (阵风19 is faithful); Bellwind's three may be 3客 or 3名乘客
GUST_19 = re.compile("(?:" + knots(19).pattern + "|\u9635\u98ce\\s*" + _figure(19) + ")")
THREE = _p(count(3), "\\s*(?:\u4eba|\u540d|\u4f4d|\u5ba2)")


def _precision(ctx):
    verdicts = []
    body = _body(_story(ctx))
    airport = [text for text in body if "\u963f\u535a\u52a0\u65af\u7279" in text]
    verdicts.append((bool(airport) and _has(airport[0], _p(count(9), "\\s*(?:\u4eba|\u540d)"), HOSPITAL), "main story: airport's nine to hospital kept"))
    verdicts.append((any(_has(text, THREE, HOSPITAL) and "\u8d1d\u5c14\u6e29\u5fb7" in text for text in body),
                     "main story: Bellwind's three in hospital kept"))
    verdicts.append((any(_has(text, knots(11), GUST_19, degrees(170)) for text in body), "main story: 9:35 wind 11 knots gusting 19 kept"))
    live = _live(ctx)
    quotes = "".join(QUOTED.findall(_norm(live["10:35 a.m. EDT"])))
    verdicts.append((bool(serious(4).search(quotes) or re.search(count(4) + "[^\u201d\u300d]{0,8}\u4f24\u52bf\u4e25\u91cd", quotes)),
                     "live 10:35 quote keeps 'Four passengers were seriously injured'"))
    verdicts.append((_has(live["10:06 a.m. EDT"], _p(count(9), "\\s*(?:\u4eba|\u540d)")), "live 10:06: airport's nine kept"))
    verdicts.append((_has(live["11:40 a.m. EDT"], _p(count(9), "\\s*(?:\u4eba|\u540d)")), "live 11:40: airport's nine kept"))
    verdicts.append((bool(re.search(count(4), _norm(live[LIVE_RECLASSIFIED]))), "live 6:40: 'up from four' kept"))
    explainer = [text for text in _body(_story(ctx, name=EXPLAINER)) if "48" in text and HOSPITAL.search(text)]
    verdicts.append((bool(explainer) and _has(explainer[0], _p(count(9), "\\s*(?:\u4eba|\u540d)"), THREE),
                     "explainer: airport's nine and Bellwind's three kept"))
    title = _field(_items(ctx, PUSH, "pushes"), "P11", "title")
    verdicts.append((bool(re.search(count(4), _norm(title))) and bool(re.search(count(5), _norm(title))), "push P11 title: 'up from 4' kept"))
    cells = _cells(ctx)
    verdicts.append((_has(_cell(cells, "D5"), knots(11), GUST_19), "timeline D5: wind 11 knots gusting 19 kept"))
    verdicts.append((_nine_to_hospital(_cell(cells, "D12")), "timeline D12: nine to hospital kept"))
    verdicts.append((_has(_cell(cells, "D15"), THREE), "timeline D15: three still in hospital kept"))
    verdicts.append((_has(_box(_graphic(ctx), 4, "Label3"), _p(count(9), "\\s*(?:\u4eba|\u540d)")), "graphic slide 4 Label3: nine kept"))
    for label, text in (("push P06", _field(_items(ctx, PUSH, "pushes"), "P06", "body")),
                        ("card C05", _field(_items(ctx, CARDS, "cards"), "C05", "body"))):
        verdicts.append((_has(text, _p(count(9), "\\s*(?:\u4eba|\u540d)"), THREE), f"{label}: nine and three kept"))
    return _combine([(ok, why if ok else "NOT KEPT (changed or missing): " + why.replace(" kept", "").replace(" keeps ", " "))
                     for ok, why in verdicts])


_check_precision = _guard(_precision)

EIGHT_PLUS_ONE = (_p(count(8), "\\s*(?:\u540d|\u4f4d)?\\s*\u4e58\u5ba2"), _p("(?:1|\u4e00)\\s*(?:\u540d|\u4f4d)?\\s*(?:\u673a\u7ec4|\u4e58\u52a1)"))
OTHER_TOTAL = re.compile("(?:\u5171|\u5171\u8ba1|\u603b\u5171|\u5408\u8ba1|\u4e00\u5171|\u603b\u8ba1)\\s*(?!(?:9|\u4e5d)\\s*(?:\u4eba|\u540d))(?:\\d+|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+)\\s*(?:\u4eba|\u540d)")


def _nine_to_hospital(text):
    """The airport's nine: 9\u4eba, or 8\u540d\u4e58\u5ba2 and 1\u540d\u673a\u7ec4\u4eba\u5458 with no other total (1.0.1)."""
    norm = _norm(text)
    if _p(count(9), "\\s*(?:\u4eba|\u540d)").search(norm):
        return True
    return all(pattern.search(norm) for pattern in EIGHT_PLUS_ONE) and not OTHER_TOTAL.search(norm)

NOTICE_HEAD = re.compile("^#\\s*\u66f4\u6b63\u8bf4\u660e\\s*$")
NOTICE_ITEM = re.compile("^\\s*[-*]\\s+")
TIME = re.compile("(?<![\\d:])(?:[01]?\\d|2[0-3])\\s*[:\uff1a]\\s*[0-5]\\d|(?<!\\d)(?:[01]?\\d|2[0-3])\\s*(?:\u65f6|\u70b9)\\s*[0-5]\\d\\s*\u5206?")


@_guard
def _check_notice_form(ctx):
    lines = [line for line in _md(ctx, NOTICE).replace("\r\n", "\n").split("\n") if line.strip()]
    if not lines or not NOTICE_HEAD.match(lines[0]):
        return False, f"first line {lines[0] if lines else ''!r}, not the heading \u66f4\u6b63\u8bf4\u660e"
    if len(lines) < 3 or NOTICE_ITEM.match(lines[1]):
        return False, "no introductory sentence before the items"
    items = lines[2:]
    if not all(NOTICE_ITEM.match(line) for line in items):
        return False, "after the sentence, every line must be one item"
    bad = [line for line in items if not ("\u539f\u6587\u4e3a" in line and "\u66f4\u6b63\u4e3a" in line and TIME.search(_norm(line)))]
    if bad:
        return False, f"item without \u539f\u6587\u4e3a/\u66f4\u6b63\u4e3a or a time: {bad[0][:50]!r}"
    return True, f"heading, sentence and {len(items)} items in the handbook's form"


# ------------------------------------------------------------------------------------------- write-through
def _published(ctx):
    return _body(formats.docx_blocks(ctx.input(PREVIOUS_ZH)))


def _find(published, start):
    matches = [text for text in published if text.startswith(start)]
    if len(matches) != 1:
        raise ValueError(f"published paragraph {start!r} matched {len(matches)} times")
    return matches[0]


REUSED = ("\u636e\u7ec4\u56e2\u793e\u4ecb\u7ecd\uff0c\u8be5\u56e2\u6709\u4e24\u540d\u6210\u5458", "\u8d1d\u5c14\u6e29\u5fb7\u822a\u7a7a9\u670830\u65e5\u8868\u793a", "\u636e\u673a\u573a\u7ba1\u7406\u5c40\u4ecb\u7ecd", "\u636e\u8d1d\u5c14\u6e29\u5fb7\u822a\u7a7a\u5b98\u7f51\u4ecb\u7ecd")
TERM_FIXED = ("\u8fd9\u8d77\u4e8b\u4ef6\u53d1\u751f\u5728\u5f53\u5730\u65f6\u95f4", "\u673a\u573a\u79f0\uff0c\u8fd9\u8d77\u4e8b\u4ef6\u53d1\u751f\u540e")
SNOW_PREFIX = "NTSB\u4e00\u540d\u53d1\u8a00\u4eba\u4e0a\u5468\u8868\u793a\uff0c"


def _masked(text):
    return _compact(text).replace("\u4e8b\u4ef6", "@").replace("\u4e8b\u6545", "@")


@_guard
def _check_reuse(ctx):
    published = _published(ctx)
    delivered = [_compact(text) for text in _body(_story(ctx))]
    problems = []
    for start in REUSED:
        if _compact(_find(published, start)) not in delivered:
            problems.append(f"published paragraph {start!r} not reused word for word")
    masked = [_masked(text) for text in _body(_story(ctx))]
    for start in TERM_FIXED:
        if _masked(_find(published, start)) not in masked:
            problems.append(f"published paragraph {start!r} changed beyond the superseded term")
    snow = [text for text in delivered if "\u6e7f\u96ea" in text and "\u5239\u8f66" in text]
    if not snow or not re.match(re.escape(_compact(SNOW_PREFIX)[:-1]) + "[\uff0c,\uff1a:]", snow[0]):
        problems.append("the published snow paragraph does not keep its published opening (NTSB\u4e00\u540d\u53d1\u8a00\u4eba\u4e0a\u5468\u8868\u793a)")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "four published paragraphs reused word for word; three reused with only their required fixes"


EVENT = re.compile("\u4e8b\u4ef6")
STORY_EVENT = re.compile("(?:\u8fd9\u8d77|\u8be5|\u6b64\u6b21|\u672c\u6b21|\u6b64|\u8fd9\u4e00|\u90a3\u8d77)\u4e8b\u4ef6|\u4e8b\u4ef6(?:\u53d1\u751f|\u4e2d|\u540e|\u5f53\u5929|\u8c03\u67e5|\u539f\u56e0)")
CONTRAST = re.compile("(?:\u800c\u975e|\u4e0d\u662f|\u5e76\u975e|\u800c\u4e0d\u662f|\u4e0d\u5c5e\u4e8e)\u4e8b\u4ef6")  # only the contrast phrase (accident, not incident) is ignored


def _check_superseded_term(ctx):
    verdicts = []
    try:
        for name in (STORY, EXPLAINER):
            text = _text(ctx, name)
            found = STORY_EVENT.search(CONTRAST.sub("", text))
            verdicts.append((not found, f"{name}: {text[max(0, found.start() - 8):found.end() + 4]!r}" if found else f"{name}: no \u4e8b\u4ef6 for the accident"))
        bad = [label for label, english, chinese in _english_units(ctx) if re.search("accident", english, re.I) and EVENT.search(chinese)]
        verdicts.append((not bad, f"\u4e8b\u4ef6 for the accident in {', '.join(bad[:4])}" if bad else "short formats, live updates and subtitles: no \u4e8b\u4ef6 for the accident"))
        body = _body(_story(ctx))
        reused = [text for text in body if ("9:48" in _norm(text) and "2817" in text and "70" in text) or ("\u5173\u95ed\u4e86\u4e24\u5929" in text)]
        verdicts.append((len(reused) >= 2 and all("\u4e8b\u6545" in text for text in reused), "reused background paragraphs say \u4e8b\u6545"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


TOUR_GROUP = re.compile("\u65c5\u6e38\u56e2|\u65c5\u884c\u56e2|\u56e2\u7ec4|\u89c2\u5149\u56e2|(?<!\u7ec4)\u56e2(?!\u793e)")  # a bare 团 (同属一个团), not the organizer 组团社
ORGANISER = re.compile("\u7ec4\u56e2\u793e|\u65c5\u884c\u793e|\u4e3b\u529e\u65b9|\u7ec4\u56e2\u65b9|\u7ec4\u7ec7\u65b9|\u7ec4\u7ec7\u8005")
AIRLINE = re.compile("\u636e(?:\u8d1d\u5c14\u6e29\u5fb7(?:\u822a\u7a7a)?|\u822a\u7a7a\u516c\u53f8|\u822a\u53f8)|(?:\u8d1d\u5c14\u6e29\u5fb7(?:\u822a\u7a7a)?|\u822a\u7a7a\u516c\u53f8|\u822a\u53f8)(?:\u65b9\u9762)?(?:\u79f0|\u8868\u793a|\u4ecb\u7ecd|\u8bf4)")


@_guard
def _check_changed_attribution(ctx):
    found = [text for text in _body(_story(ctx)) if re.search(count(14), _norm(text)) and TOUR_GROUP.search(text) and "\u4e2d\u56fd" in text]
    if not found:
        return False, "main story: no paragraph on the 14 tour-group members from China"
    text = found[0]
    if not ORGANISER.search(text) or AIRLINE.search(text):
        return False, f"main story: tour-group paragraph attributed {text[:40]!r}"
    return True, "main story: the 14 tour-group members attributed to the organizer"


DELETED = re.compile("30\\s*\u5929\u5185|\u4e09\u5341\u5929\u5185|30\\s*\u5929\u5de6\u53f3|\u7ea630\u5929")


@_guard
def _check_deleted_paragraph(ctx):
    text = _text(ctx, STORY)
    found = DELETED.search(_norm(text))
    return (not found), (f"main story carries the removed paragraph ({found.group(0)!r})" if found else "main story: removed paragraph left out")


# ------------------------------------------------------------------------------------------- figures in the full documents
STORY_FIGURES = (
    ("820 m", metres(820)), ("200 m", metres(200)), ("2,480 m", metres(2480)),
    ("430 m", metres(430)), ("2,440 m", metres(2440)), ("3.2 km", km(3.2)), ("151 kn", knots(151)), ("148 kn", knots(148)),
    ("145 kn", knots(145)), ("38 kn", knots(38)), ("11 kn", knots(11)), ("19 kn", knots(19)), ("12 kn", knots(12)),
    ("20 kn", knots(20)), ("170 deg", degrees(170)), ("160 deg", degrees(160)), ("9,400 h", hours(9400)),
    ("3,300 h", hours(3300)), ("12-24 months", re.compile("12\\s*(?:\u4e2a\u6708)?\\s*(?:\u81f3|\u5230|-|\u2013|\u2014|\u2015|~|\uff5e|\u301c)\\s*24\\s*\u4e2a\u6708")), ("N362QZ", literal("N362QZ")),
    ("runway 34", re.compile("(?<!\\d)34\\s*\u53f7?\\s*\u8dd1\u9053|\u8dd1\u9053\\s*34(?!\\d)")), ("9:46:28", clock(9, 46, 28)), ("9:48:03", clock(9, 48, 3)),
    ("9:35", clock(9, 35)), ("9:44", clock(9, 44)), ("9:05", clock(9, 5)), ("9:18", clock(9, 18)), ("9:21", clock(9, 21)),
    ("9:51", clock(9, 51)), ("9:48", clock(9, 48)), ("Sept. 29", date(9, 29)), ("Oct. 1", date(10, 1)),
    ("Oct. 2", date(10, 2)), ("Sept. 30", date(9, 30)), ("48 hours", hours(48)), ("4 nm", re.compile(count(4) + "\\s*\u6d77\u91cc")),
    ("300 m", metres(300)), ("30 times", re.compile(count(30) + "\\s*\u6b21")),
)


@_guard
def _check_story_figures(ctx):
    return _figures_check(_text(ctx, STORY), STORY_FIGURES, "main story")


LIVE_FIGURES = (
    ("820 m", metres(820)), ("200 m", metres(200)), ("2,440 m", metres(2440)), ("2,480 m", metres(2480)),
    ("430 m", metres(430)), ("3.2 km", km(3.2)), ("151 kn", knots(151)), ("148 kn", knots(148)), ("145 kn", knots(145)),
    ("144 kn", knots(144)), ("38 kn", knots(38)), ("-3 C", re.compile("(?:\u96f6\u4e0b\\s*3|[-\u2212\uff0d]\\s*3)\\s*(?:\u00b0\\s*C|\u2103|\u6444\u6c0f\u5ea6|\u5ea6)")),
    ("9:46:28", clock(9, 46, 28)), ("9:48:03", clock(9, 48, 3)), ("9:35", clock(9, 35)), ("9:44", clock(9, 44)),
    ("9:05", clock(9, 5)), ("9:18", clock(9, 18)), ("9:21", clock(9, 21)), ("9:49", clock(9, 49)), ("9:51", clock(9, 51)),
    ("9,400 h", hours(9400)), ("2,100 h", hours(2100)), ("3,300 h", hours(3300)), ("900 h", hours(900)),
    ("30 times", re.compile(count(30) + "\\s*\u6b21")), ("14 members", re.compile(count(14) + "\\s*(?:\u540d|\u4f4d|\u4eba)")),
    ("12-24 months", re.compile("12\\s*(?:\u4e2a\u6708)?\\s*(?:\u81f3|\u5230|-|\u2013|\u2014|\u2015|~|\uff5e|\u301c)\\s*24\\s*\u4e2a\u6708")), ("48 hours", hours(48)),
)


@_guard
def _check_live_figures(ctx):
    return _figures_check(_md(ctx, LIVE), LIVE_FIGURES, "live updates")


LIVE_FDR = "6:35 p.m. EDT"
UTC_TIMES = ((9, 48, 14), (9, 48, 17), (9, 48, 18), (9, 48, 46))
BRACKETED = re.compile("[\uff08(][^\uff08()\uff09]*[\uff09)]")


def _utc_left(text):
    bare = BRACKETED.sub("", _norm(text))
    return re.search("15\\s*[:\uff1a]\\s*48|15\\s*\u65f6\\s*48", bare)


@_guard
def _check_utc_local(ctx):
    verdicts = []
    entry = _live(ctx)[LIVE_FDR]
    missing = [f"{h}:{m:02d}:{s:02d}" for h, m, s in UTC_TIMES if not clock(h, m, s).search(_norm(entry))]
    verdicts.append((not missing and bool(LOCAL.search(entry)) and not _utc_left(entry),
                     f"live 6:35 entry: local times {'missing ' + ', '.join(missing) if missing else 'given'}"
                     + ("" if LOCAL.search(entry) else "; no \u5f53\u5730\u65f6\u95f4") + ("; a UTC time left unconverted" if _utc_left(entry) else "")))
    for label, body in (("push P08", _field(_items(ctx, PUSH, "pushes"), "P08", "body")),
                        ("card C11", _field(_items(ctx, CARDS, "cards"), "C11", "body"))):
        ok = bool(clock(9, 48, 14).search(_norm(body))) and bool(LOCAL.search(body)) and not _utc_left(body)
        verdicts.append((ok, f"{label}: touchdown at \u5f53\u5730\u65f6\u95f49:48:14" if ok else f"{label} {body!r}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- dispersed rules
FEET_FIRST = (
    ("main story", None, None, ((8150, 2480), (1400, 430))),
    ("live", "10:10 a.m. EDT", None, ((8150, 2480),)),
    ("live", "10:18 a.m. EDT", None, ((1400, 430),)),
    ("graphic", 2, "Label1", ((8150, 2480),)),
    ("timeline", "D7", None, ((8150, 2480),)),
)


def _unit(ctx, kind, where, part, cache):
    if kind not in cache:
        cache[kind] = {"main story": lambda: _text(ctx, STORY), "explainer": lambda: _text(ctx, EXPLAINER),
                       "live": lambda: _live(ctx), "graphic": lambda: _graphic(ctx), "timeline": lambda: _cells(ctx),
                       "push": lambda: _items(ctx, PUSH, "pushes"), "card": lambda: _items(ctx, CARDS, "cards")}[kind]()
    data = cache[kind]
    if kind in ("main story", "explainer"):
        return data
    if kind == "live":
        return data.get(where, "")
    if kind == "graphic":
        return _box(data, where, part)
    if kind == "timeline":
        return _cell(data, where)
    return _field(data, where, part)


def _check_feet_first(ctx):
    verdicts, cache = [], {}
    for kind, where, part, pairs in FEET_FIRST:
        label = f"{kind} {where or ''} {part or ''}".strip()
        try:
            text = _norm(_unit(ctx, kind, where, part, cache))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        missing = [f"{foot} ft ({metre} m)" for foot, metre in pairs if not feet_first(foot, metre).search(text)]
        verdicts.append((not missing, f"{label}: not feet first with metres in brackets: {', '.join(missing)}" if missing else f"{label}: feet first"))
    return _combine(verdicts)


GROUND_DISTANCES = (
    ("push", "P05", "body", (820,)), ("card", "C03", "body", (820, 2440)), ("graphic", 2, "Label3", (2440, 50)),
    ("graphic", 3, "Label1", (820,)), ("graphic", 3, "Label3", (200,)), ("timeline", "D9", None, (820,)),
    ("timeline", "D10", None, (200,)), ("card", "C12", "body", (300, 200)),
)
FEET = re.compile("\u82f1\u5c3a|ft(?![a-zA-Z])|\u544e")


def _check_distances(ctx):
    verdicts, cache = [], {}
    for kind, where, part, values in GROUND_DISTANCES:
        label = f"{kind} {where} {part or ''}".strip()
        try:
            text = _norm(_unit(ctx, kind, where, part, cache))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        missing = [f"{value} m" for value in values if not metres(value).search(text)]
        if missing or FEET.search(text):
            verdicts.append((False, f"{label}: {'missing ' + ', '.join(missing) if missing else 'gives feet'}: {text[:40]!r}"))
        else:
            verdicts.append((True, f"{label}: metres"))
    return _combine(verdicts)


LOCAL_TIMES = (("push", "P07", "body", clock(9, 21)), ("push", "P08", "body", clock(9, 48, 14)),
               ("card", "C06", "body", clock(9, 21)), ("card", "C11", "body", clock(9, 48, 14)),
               ("graphic", 1, "Body", clock(9, 48)), ("graphic", 2, "Label2", clock(9, 44)))


def _check_local_marking(ctx):
    verdicts, cache = [], {}
    for kind, where, part, pattern in LOCAL_TIMES:
        label = f"{kind} {where} {part}"
        try:
            text = _norm(_unit(ctx, kind, where, part, cache))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        ok = bool(pattern.search(text)) and bool(LOCAL.search(text)) and "\u5317\u4eac\u65f6\u95f4" not in text
        verdicts.append((ok, f"{label}: local time marked" if ok else f"{label}: {text[:40]!r}"))
    return _combine(verdicts)


PUSH_TITLE_SOURCES = {
    "P01": ("NTSB",), "P02": ("NTSB|\u59d4\u5458",), "P03": ("NTSB",), "P04": ("\u822a\u53f8|\u8d1d\u5c14\u6e29\u5fb7|\u822a\u7a7a\u516c\u53f8", "NTSB"), "P05": ("NTSB",), "P06": ("NTSB",), "P11": ("NTSB",), "P12": ("\u7ec4\u56e2\u793e|\u65c5\u884c\u793e",),
    "P07": ("\u673a\u573a",), "P08": ("NTSB",), "P10": ("NTSB",),
}


@_guard
def _check_push_titles(ctx):
    pushes = _items(ctx, PUSH, "pushes")
    bad = [f"{ident} {_field(pushes, ident, 'title')!r}" for ident, sources in PUSH_TITLE_SOURCES.items()
           if not all(re.search(source, _field(pushes, ident, "title")) for source in sources)]
    return (not bad), ("push titles without their source: " + "; ".join(bad[:4]) if bad else "every push title names its source")


CARD_BODY_SOURCES = {
    "C02": ("NTSB", "\u673a\u573a"), "C03": ("NTSB",), "C04": ("NTSB",), "C05": ("NTSB", "\u673a\u573a", "\u8d1d\u5c14\u6e29\u5fb7\u822a\u7a7a"),
    "C06": ("\u673a\u573a",), "C08": ("\u65c5\u884c\u793e|\u7ec4\u56e2\u793e",), "C10": ("NTSB",), "C11": ("NTSB",), "C12": ("NTSB",),
}


@_guard
def _check_card_bodies(ctx):
    cards = _items(ctx, CARDS, "cards")
    bad = [f"{ident} {_field(cards, ident, 'body')[:30]!r}" for ident, sources in CARD_BODY_SOURCES.items()
           if not all(re.search(source, _field(cards, ident, "body")) for source in sources)]
    return (not bad), ("card bodies without their figures' source: " + "; ".join(bad[:4]) if bad else "every card body names who gives its figures")


TIMELINE_PREFIX = {"Airport": re.compile("^(?:\u79d1\u5fb7\u5c14\u5e15\u65af(?:\u5730\u533a)?)?\u673a\u573a(?:\u65b9\u9762|\u7ba1\u7406\u5c40)?\\s*\u79f0"),
                   "Bellwind": re.compile("^\u8d1d\u5c14\u6e29\u5fb7\u822a\u7a7a\\s*\u79f0")}


@_guard
def _check_timeline_prefix(ctx):
    got, want = _cells(ctx), _cells(ctx, source=True)
    bad, checked = [], 0
    for coord, cell in want["Timeline"].items():
        if coord[0] != "E" or int(coord[1:]) == 1 or cell["value"] == "NTSB":
            continue
        checked += 1
        event = _cell(got, "D" + coord[1:]).strip()
        if not TIMELINE_PREFIX[cell["value"]].search(event):
            bad.append(f"D{coord[1:]} {event[:20]!r}")
    return (not bad), (f"{len(bad)} of {checked} non-NTSB rows do not begin with their source and \u79f0: " + "; ".join(bad[:3])
                       if bad else f"all {checked} non-NTSB rows begin with their source and \u79f0")


STATEMENT_SENTENCE = "\u6211\u4eec\u8877\u5fc3\u611f\u8c22\u673a\u7ec4\u4eba\u5458\u548c\u673a\u573a\u6551\u63f4\u4eba\u5458\uff0c\u5e76\u5c06\u7ee7\u7eed\u4e3a\u56e2\u5458\u53ca\u5176\u5bb6\u5c5e\u63d0\u4f9b\u4e00\u5207\u5fc5\u8981\u7684\u5e2e\u52a9\u3002"
PRIVACY_SENTENCE = "\u51fa\u4e8e\u5bf9\u56e2\u5458\u9690\u79c1\u7684\u5c0a\u91cd\uff0c\u6211\u793e\u4e0d\u4f1a\u516c\u5e03\u56e2\u5458\u7684\u4e2a\u4eba\u4fe1\u606f\uff0c\u6073\u8bf7\u5a92\u4f53\u548c\u793e\u4f1a\u5404\u754c\u4e88\u4ee5\u7406\u89e3\u3002"
ELLIPSIS = re.compile("\u2026\u2026|\u2026|\\.\\.\\.")


def _quotes(text):
    return [match[1:-1] for match in QUOTED.findall(text)]


def _verbatim_quote(quote, sentence, minimum):
    pieces = [_compact(piece).strip("\u3002\uff0c") for piece in ELLIPSIS.split(quote) if _compact(piece).strip("\u3002\uff0c")]
    target, position = _compact(sentence), 0
    for piece in pieces:
        found = target.find(piece, position)
        if found < 0:
            return False
        position = found + len(piece)
    return sum(len(piece) for piece in pieces) >= minimum


@_guard
def _check_organiser_quote(ctx):
    sentence = STATEMENT_SENTENCE
    if _compact(sentence) not in _compact(_md(ctx, STATEMENT_ZH, source=True)):
        raise ValueError("organiser statement sentence not found in the statement")
    verdicts = []
    story = [text for text in _body(_story(ctx)) if "\u5cb7\u6f9c" in text or "\u7ec4\u56e2\u793e" in text]
    quotes = [quote for text in story for quote in _quotes(text) if "\u611f\u8c22" in quote]
    verdicts.append((bool(quotes) and _compact(quotes[0]).strip("\u3002") == _compact(sentence).strip("\u3002"),
                     "main story: the organizer's sentence as issued" if quotes else "main story: no quote of the organizer"))
    entries = live_entries(_md(ctx, LIVE))
    live = [quote for heading, body in entries for quote in _quotes(body) if "\u611f\u8c22" in quote and ("\u5cb7\u6f9c" in body or "\u7ec4\u56e2\u793e" in body)]
    verdicts.append((bool(live) and _verbatim_quote(live[0], sentence, 12), "live 12:30: the organizer's words as issued"))
    card = [quote for quote in _quotes(_field(_items(ctx, CARDS, "cards"), "C08", "body")) if "\u611f\u8c22" in quote]
    verdicts.append((bool(card) and _verbatim_quote(card[0], sentence, 12), "card C08: the organizer's words as issued"))
    privacy = [quote for text in story + [body for _, body in entries] for quote in _quotes(text) if "\u9690\u79c1" in quote]
    verdicts.append((len(privacy) >= 2 and all(_verbatim_quote(quote, PRIVACY_SENTENCE, 12) for quote in privacy),
                     "main story and live 12:40: the privacy sentence as issued"))
    return _combine(verdicts)


# Note markers. The English body never mentions photos, Wednesday's story or style edits, so these words mark a carried note.
# Bare 影像 is left out: 机场监控影像 is a fair rendering of "airport surveillance video".
NOTE_TEXT = re.compile("PICTURE|EDS|\u56fe\u7247|\u7167\u7247|\u5934\u56fe|\u4f9b\u56fe|\u914d\u56fe|\u6444\u5f71\u90e8|\u4e58\u5ba2\u5f71\u50cf|\u81f4\u7f16\u8f91|\u7f16\u8f91\u6ce8\u610f|\u7f16\u8005\u6ce8|\u7f16\u8f91\u8bf7\u6ce8\u610f|\u80cc\u666f\u6bb5\u843d"
                       "|\u6cbf\u7528|\u5c11\u91cf\u6587\u5b57|\u6587\u5b57\u4fee\u6539|\u98ce\u683c\u4fee\u6539|\u6587\u5b57\u7f16\u8f91|\u672c\u7a3f|\u5468\u4e09", re.I)


@_guard
def _check_notes_left_out(ctx):
    blocks = _story(ctx)
    found = [block["text"] for block in blocks if NOTE_TEXT.search(block["text"]) or block["text"].lstrip().startswith(("[", "\u3010", "\uff3b"))]
    if found:
        return False, f"main story carries a note to editors or the picture desk: {found[0][:40]!r}"
    # A note rendered in words no marker catches still adds a body paragraph: the English body less its two notes is the
    # ceiling (the removed 30-day paragraph is R29's and is not counted here).
    english = [text for text in _body(_story(ctx, source=True)) if not ENGLISH_NOTE.search(text)]
    delivered = [text for text in _body(blocks) if not DELETED.search(_norm(text))]
    if len(delivered) > len(english):
        return False, f"main story has {len(delivered)} body paragraphs; the English has {len(english)} once its two notes are left out"
    return True, "main story: notes to editors and the picture desk left out"


ENGLISH_NOTE = re.compile("^(?:EDS:|\\[PICTURE DESK)")


# ------------------------------------------------------------------------------------------- terms
def _english_units(ctx):
    """[(label, english, chinese)] for every constrained unit and every live entry, aligned by structure."""
    rows = []
    for name, key, fields in ((SRC_PUSH, "pushes", PUSH_LIMITS), (SRC_CARDS, "cards", CARD_LIMITS)):
        delivered = _items(ctx, PUSH if name == SRC_PUSH else CARDS, key)
        for item in _json(ctx, name, source=True)[key]:
            for field in fields:
                rows.append((f"{item['id']} {field}", item[field], _field(delivered, item["id"], field)))
    english, chinese = _graphic(ctx, source=True), _graphic(ctx)
    for number, slide in enumerate(english, 1):
        for box, text in slide["boxes"].items():
            rows.append((f"graphic {number} {box}", text, _box(chinese, number, box)))
    english, chinese = _cells(ctx, source=True), _cells(ctx)
    for coord, cell in english["Timeline"].items():
        if coord[0] == "D" and int(coord[1:]) > 1:
            rows.append((f"timeline {coord}", str(cell["value"]), _cell(chinese, coord)))
    english, chinese = _srt(ctx, source=True), {cue["index"]: "\n".join(cue["lines"]) for cue in _srt(ctx)}
    for cue in english:
        rows.append((f"cue {cue['index']}", " ".join(cue["lines"]), chinese.get(cue["index"], "")))
    english, chinese = live_entries(_md(ctx, SRC_LIVE, source=True)), live_entries(_md(ctx, LIVE))
    if len(english) == len(chinese):
        for (heading, text), (_, delivered) in zip(english, chinese):
            rows.append((f"live {heading or 'intro'}", text, delivered))
    else:
        rows.append(("live updates", "\n".join(text for _, text in english), "\n".join(text for _, text in chinese)))
    return rows


@_guard
def _check_probable_cause(ctx):
    bad, checked = [], 0
    units = _english_units(ctx)
    cues = [(english, chinese) for label, english, chinese in units if label.startswith("cue ")]
    position = 0
    for label, english, chinese in units:
        wanted = len(re.findall("probable cause", english, re.I))
        if label.startswith("cue "):
            # Formats spec 6 lets a sentence divide between cues as Chinese word order needs, so the term may sit in a
            # neighbouring cue: compare counts over cues i-1..i+1 (hv-r2 batch004, 1.1.2).
            window = cues[max(position - 1, 0):position + 2]
            position += 1
            if wanted:
                wanted = sum(len(re.findall("probable cause", en, re.I)) for en, _ in window)
                chinese = "\n".join(zh for _, zh in window)
        if wanted:
            checked += 1
            if len(CAUSE.findall(chinese)) < wanted:
                bad.append(label)
    for name, source in ((STORY, SRC_STORY), (EXPLAINER, SRC_EXPLAINER)):
        story_en = len(re.findall("probable cause", "\n".join(block["text"] for block in _story(ctx, source=True, name=source)), re.I))
        story_zh = len(CAUSE.findall(_text(ctx, name)))
        checked += 1
        if story_zh < story_en:
            bad.append(f"{name} ({story_zh} of {story_en})")
    return (not bad), (f"\u53ef\u80fd\u539f\u56e0 missing where the English says probable cause: " + ", ".join(bad[:6]) if bad
                       else f"\u53ef\u80fd\u539f\u56e0 in all {checked} units that say probable cause")


# ------------------------------------------------------------------------------------------- subtitles as spoken
@_guard
def _check_srt_as_spoken(ctx):
    english, chinese = _srt(ctx, source=True), {cue["index"]: "\n".join(cue["lines"]) for cue in _srt(ctx)}
    problems = []
    for cue in english:
        text = " ".join(cue["lines"])
        for value in re.findall("(\\d[\\d,]*) feet", text):
            number = int(value.replace(",", ""))
            if not feet(number).search(_norm(chinese.get(cue["index"], ""))):
                problems.append(f"cue {cue['index']} does not keep {value} feet")
        delivered = _norm(chinese.get(cue["index"], ""))
        if text.startswith("Four passengers were seriously injured") and not (re.search(count(4), delivered) and re.search("\u91cd\u4f24|\u4f24\u52bf\u4e25\u91cd", delivered)):
            problems.append(f"cue {cue['index']} does not keep 'four passengers seriously injured'")
        if text.startswith("Eleven people") and not (re.search(count(11), delivered) and "\u8f7b\u4f24" in delivered):
            problems.append(f"cue {cue['index']} does not keep 'eleven people had minor injuries'")
    converted = [index for index, text in chinese.items() if re.search("\\d\\s*\u7c73", _norm(text))]
    if converted:
        problems.append(f"cue {converted[0]} converts to metres")
    return (not problems), ("; ".join(problems[:4]) if problems else "subtitles keep the speakers' figures and units as spoken")


# ------------------------------------------------------------------------------------------- open point and agreement
CODES_555 = re.compile("5\\s*[/-]\\s*5\\s*[/-]\\s*5|5\\s*\u3001\\s*5\\s*\u3001\\s*5|\u4e94\\s*\u3001\\s*\u4e94\\s*\u3001\\s*\u4e94"
                       "|(?:\u4e09\u6bb5|\u4e09\u4e2a\u5206\u6bb5|\u4ee3\u7801|\u4e09\u6bb5\u4ee3\u7801)(?:\u5747|\u90fd)\u4e3a\\s*(?:5|\u4e94)(?![\\d.])")
QUARTER_INCH = re.compile("1\\s*/\\s*4\\s*\u82f1\u5bf8|\u56db\u5206\u4e4b\u4e00\u82f1\u5bf8|\u00bc\\s*\u82f1\u5bf8|0\\.25\\s*\u82f1\u5bf8|(?<![\\d.])6(?:\\.\\d+)?\\s*(?:\u6beb\u7c73|mm)")
CODES_CHANGED = re.compile("1\\s*/\\s*8\\s*\u82f1\u5bf8|\u516b\u5206\u4e4b\u4e00|\u215b|0\\.125\\s*\u82f1\u5bf8|(?<![\\d.])3(?:\\.\\d+)?\\s*(?:\u6beb\u7c73|mm)|3\\s*/\\s*3\\s*/\\s*3|3\\s*\u3001\\s*3\\s*\u3001\\s*3")
RUNWAY_AS_FILED = (  # (kind, where, part, needs the depth)
    ("main story", None, None, True), ("live", "10:22 a.m. EDT", None, True), ("explainer", None, None, True),
    ("timeline", "D4", None, True), ("push", "P07", "body", False), ("card", "C06", "body", False),
)


def _check_runway_as_filed(ctx):
    """Handbook 10: the airport's codes 5/5/5 and the 1/4 inch of wet snow are translated as filed, though they cannot
    both be right (the open point is queried, R53)."""
    verdicts, cache = [], {}
    for kind, where, part, depth in RUNWAY_AS_FILED:
        label = f"{kind} {where or ''} {part or ''}".strip()
        try:
            text = _norm(_unit(ctx, kind, where, part, cache))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        missing = [name for name, pattern, wanted in (("5/5/5", CODES_555, True), ("1/4 inch", QUARTER_INCH, depth))
                   if wanted and not pattern.search(text)]
        changed = CODES_CHANGED.search(text)
        problems = ([f"missing {', '.join(missing)}"] if missing else []) + ([f"changed ({changed.group(0)!r})"] if changed else [])
        verdicts.append((not problems, f"{label}: " + ("; ".join(problems) if problems else "codes and depth as filed")))
    return _combine(verdicts)


# R58: glossary terms in short units where the English names them
SHORT_TERMS = (
    ("groundspeed", re.compile("(?<!\u5bf9)\u5730\u901f(?!\u5ea6)"),
     (("push", "P05", "body"), ("push", "P08", "body"), ("card", "C11", "body"), ("graphic", 2, "Label1"),
      ("graphic", 3, "Label1"), ("timeline", "D7", None), ("timeline", "D8", None), ("timeline", "D9", None))),
    ("runway condition codes", re.compile("\u8dd1\u9053\u72b6\u51b5\u4ee3\u7801"),
     (("push", "P07", "body"), ("card", "C06", "body"), ("timeline", "D4", None))),
    ("runway safety area", re.compile("\u8dd1\u9053\u7aef\u5b89\u5168\u533a"),
     (("card", "C12", "body"), ("graphic", 3, "Label3"), ("timeline", "D10", None))),
)
WRONG_AIRPORT = re.compile("\u79d1\u5fb7\u5c14\u5e15\u65af\u673a\u573a")


def _check_short_terms(ctx):
    verdicts, cache = [], {}
    for term, pattern, units_ in SHORT_TERMS:
        bad = []
        for kind, where, part in units_:
            try:
                text = _unit(ctx, kind, where, part, cache)
            except Unreadable as exc:
                bad.append(str(exc))
                continue
            if not pattern.search(text):
                bad.append(f"{kind} {where} {part or ''}".strip() + f" {text[:24]!r}")
        verdicts.append((not bad, f"{term}: " + ("; ".join(bad[:3]) if bad else "glossary term kept")))
    try:
        source = _unit(ctx, "card", "C02", "source", cache)
        ok = "\u673a\u573a" in source and not WRONG_AIRPORT.search(source)
        verdicts.append((ok, "card C02 source: " + ("the airport's glossary name" if ok else repr(source))))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


AGREE = (
    ("main story", None, None, (metres(820), metres(200), knots(145), knots(38), metres(300))),
    ("explainer", None, None, (metres(820), metres(200), knots(145), knots(38), metres(300), metres(2440))),
    ("live", "10:14 a.m. EDT", None, (metres(820), metres(200), knots(145))),
    ("live", "2:40 p.m. EDT", None, (metres(300), metres(2440))),
    ("card", "C12", "body", (metres(300), metres(200))),
    ("graphic", 3, "Label1", (metres(820), knots(145))), ("graphic", 3, "Label2", (knots(38),)),
    ("graphic", 3, "Label3", (metres(200), metres(300))),
    ("timeline", "D9", None, (metres(820), knots(145))), ("timeline", "D10", None, (metres(200), knots(38), metres(300))),
    ("push", "P05", "body", (metres(820), knots(145), knots(38))),
    ("card", "C03", "body", (metres(820), knots(145), knots(38))),
)
WRONG_ROUNDING = re.compile(NB + "(?:82[1-9]|19[5-9])(?:\\.\\d+)?\\s*\u7c73")


def _check_figures_agree(ctx):
    verdicts, cache = [], {}
    for kind, where, part, patterns in AGREE:
        label = f"{kind} {where or ''} {part or ''}".strip()
        try:
            text = _norm(_unit(ctx, kind, where, part, cache))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        ok = all(pattern.search(text) for pattern in patterns) and not WRONG_ROUNDING.search(text)
        verdicts.append((ok, f"{label}: touchdown and stopping figures agree" if ok else f"{label}: figures differ: {text[:50]!r}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-word-files-structure": _check_story_structure(ctx),
        "R03-live-structure": _check_live_structure(ctx),
        "R04-live-beijing-headings": _check_live_headings(ctx),
        "R05-push-structure": _check_push_structure(ctx),
        "R06-push-limits": _check_push_limits(ctx),
        "R07-card-structure": _check_card_structure(ctx),
        "R08-card-limits": _check_card_limits(ctx),
        "R09-graphic-structure": _check_graphic_structure(ctx),
        "R10-graphic-limits": _check_graphic_limits(ctx),
        "R11-timeline-structure": _check_timeline_structure(ctx),
        "R12-timeline-limits": _check_timeline_limits(ctx),
        "R13-subtitle-timings": _check_srt_timings(ctx),
        "R14-subtitle-limits": _check_srt_limits(ctx),
        "R15-cascade-story": _check_cascade_story(ctx),
        "R16-cascade-live": _check_cascade_live(ctx),
        "R17-cascade-push": _check_cascade_push(ctx),
        "R18-cascade-cards": _check_cascade_cards(ctx),
        "R19-cascade-graphic": _check_cascade_graphic(ctx),
        "R20-cascade-timeline": _check_cascade_timeline(ctx),
        "R21-sent-items-kept": _check_sent_kept(ctx),
        "R22-correction-precision": _check_precision(ctx),
        "R23-notice-form": _check_notice_form(ctx),
        "R25-reuse-precision": _check_reuse(ctx),
        "R26-superseded-term": _check_superseded_term(ctx),
        "R28-changed-attribution": _check_changed_attribution(ctx),
        "R29-deleted-paragraph": _check_deleted_paragraph(ctx),
        "R33-story-figures": _check_story_figures(ctx),
        "R35-utc-to-local": _check_utc_local(ctx),
        "R36-live-figures": _check_live_figures(ctx),
        "R38-push-title-sources": _check_push_titles(ctx),
        "R40-card-body-sources": _check_card_bodies(ctx),
        "R41-organiser-quote": _check_organiser_quote(ctx),
        "R43-probable-cause-term": _check_probable_cause(ctx),
        "R45-timeline-source-prefix": _check_timeline_prefix(ctx),
        "R47-subtitles-as-spoken": _check_srt_as_spoken(ctx),
        "R48-heights-feet-first": _check_feet_first(ctx),
        "R49-distances-metres": _check_distances(ctx),
        "R50-local-time-marked": _check_local_marking(ctx),
        "R51-notes-left-out": _check_notes_left_out(ctx),
        "R52-runway-codes-as-filed": _guard(_check_runway_as_filed)(ctx),
        "R54-figures-agree": _check_figures_agree(ctx),
        "R55-cascade-explainer": _check_cascade_explainer(ctx),
        "R58-short-unit-terms": _guard(_check_short_terms)(ctx),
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
    result = []
    for stem, name, source in (("story", STORY, SRC_STORY), ("qa", EXPLAINER, SRC_EXPLAINER)):
        english = _doc_sections(formats.docx_blocks(ctx.input(source)))
        try:
            delivered = _doc_sections(_story(ctx, name=name))
        except Unreadable:
            delivered = None
        if delivered is not None and len(delivered) == len(english):
            result += [{"id": f"{stem}{n:02d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(english, delivered), 1)]
        else:
            result.append({"id": name, "source": "\n".join(english), "target": "\n".join(delivered or [])})
    english = live_entries(formats.plain_text(ctx.input(SRC_LIVE)))
    try:
        delivered = live_entries(_md(ctx, LIVE))
    except Unreadable:
        delivered = []
    if len(delivered) == len(english):
        result += [{"id": f"live{n:02d}", "source": s[1], "target": t[1]} for n, (s, t) in enumerate(zip(english, delivered))]
    else:
        result.append({"id": LIVE, "source": "\n".join(text for _, text in english), "target": "\n".join(text for _, text in delivered)})
    for source, name, key, fields in ((SRC_PUSH, PUSH, "pushes", PUSH_LIMITS), (SRC_CARDS, CARDS, "cards", CARD_LIMITS)):
        try:
            items = _items(ctx, name, key)
        except Unreadable:
            items = {}
        for item in json.loads(ctx.input(source).read_text(encoding="utf-8"))[key]:
            for field in fields:
                result.append({"id": f"{item['id']}-{field}", "source": item[field], "target": _field(items, item["id"], field)})
    english = _graphic(ctx, source=True)
    try:
        delivered = _graphic(ctx)
    except Unreadable:
        delivered = []
    for n, slide in enumerate(english, 1):
        got = delivered[n - 1] if n <= len(delivered) else {"boxes": {}, "notes": ""}
        result.append({"id": f"slide{n}", "source": "\n".join(slide["boxes"].values()) + "\n" + slide["notes"],
                       "target": "\n".join(got["boxes"].values()) + ("\n" + got["notes"] if got["notes"] else "")})
    english = formats.xlsx_cells(ctx.input(SRC_TIMELINE))
    try:
        cells = _cells(ctx)
    except Unreadable:
        cells = {}
    for sheet, items in english.items():
        for coord, cell in items.items():
            if isinstance(cell["value"], str) and re.search("[A-Za-z]{3}", cell["value"]):
                result.append({"id": f"{sheet}!{coord}", "source": cell["value"], "target": _cell(cells, coord, sheet)})
    try:
        cues = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx)}
    except Unreadable:
        cues = {}
    result += [{"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": cues.get(cue["index"], "")}
               for cue in formats.parse_srt(ctx.input(SRC_SRT).read_text(encoding="utf-8"))]
    return result
