"""Deterministic checks and MQM unit alignment for equity-plan-en-zh.

Counting rules (one implementation each, used by the checks and by build.py through limit_problems()):
- portal strings: Pellbrook string specification section 3, columns (basic ASCII 1, anything else 2, a placeholder 12);
- WeCom cards: channel specification 2.3, every character 1;
- email subject and preheader: channel specification 3.3, columns (basic ASCII 1, anything else 2);
- slides: town-hall template, columns (basic ASCII 1, anything else 2).
Non-ASCII characters in string literals are written as escapes (the readable source is kept by the author).
"""
import json
import re
from collections import OrderedDict
from pathlib import Path

from tools.mtm import formats

GRANT = "grant-notice.zh-CN.docx"
ESPP = "espp-enrolment-guide.zh-CN.docx"
FAQ = "plan-faq.zh-CN.md"
BROKER = "broker-transition.zh-CN.docx"
PORTAL = "portal-strings.zh-CN.json"
REMINDERS = "reminders.zh-CN.json"
ILLUSTRATION = "vesting-illustration.zh-CN.xlsx"
SLIDES = "townhall-slides.zh-CN.pptx"
QA = "townhall-qa-summary.zh-CN.md"
SUPPLEMENT = "china-supplement.zh-CN.docx"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (GRANT, ESPP, FAQ, BROKER, PORTAL, REMINDERS, ILLUSTRATION, SLIDES, QA, SUPPLEMENT, QUERIES)
CHINESE = DELIVERABLES[:-1]
DOCS = {GRANT: "grant/grant-notice-2026.en.docx", ESPP: "espp/espp-enrolment-guide.en.docx",
        BROKER: "broker/broker-transition-guide.en.docx", SUPPLEMENT: "china/china-supplement.en.docx"}
SRC_FAQ = "faq/plan-faq.en.md"
SRC_PORTAL = "broker/portal-strings.en.json"
SRC_REMINDERS = "reminders/reminders.en.json"
SRC_ILLUSTRATION = "illustration/vesting-illustration.en.xlsx"
SRC_SLIDES = "townhall/townhall-slides.en.pptx"
SRC_TRANSCRIPT = "townhall/townhall-transcript.en.txt"
TM_EN = "tm/plan-faq-2025-12.en.md"
TM_ZH = "tm/plan-faq-2025-12.zh-CN.md"

# ------------------------------------------------------------------------------------------- packet limits
PORTAL_LIMITS = {"nav": 16, "button": 16, "label": 24, "heading": 40, "step": 28, "error": 96, "tooltip": 112,
                 "banner": 150, "confirm": 180}                                   # string specification 2
WECOM_LIMITS = {"main_title.title": 36, "main_title.desc": 44, "emphasis_content.title": 14,
                "emphasis_content.desc": 22, "sub_title_text": 160, "keyname": 5, "value": 30, "jump": 18}   # channel spec 2.2
EMAIL_LIMITS = {"subject": 40, "preheader": 80}                                  # channel spec 3.2
SLIDE_LIMITS = {"Title": 36, "Body": 56, "Footer": 80}                           # slide template
SLIDE_BODY_MAX = 5
PLACEHOLDER = re.compile(r"\{[^{}]*\}")


def columns(text):
    """Columns: basic ASCII 1, any other character 2 (string specification 3.1, channel spec 3.3, slide template)."""
    return sum(1 if ord(ch) < 128 else 2 for ch in text if ch not in "\r\n")


def portal_width(text):
    """String specification 3.1-3.2: a placeholder counts 12 columns."""
    return 12 * len(PLACEHOLDER.findall(text)) + columns(PLACEHOLDER.sub("", text))


def wecom_length(text):
    """Channel specification 2.3: every character counts 1."""
    return len(text)


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans({**{ord(a): b for a, b in zip("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0c\uff0d\uff0f\uff0b", "0123456789:.%,-/+")}})
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")
HAN = re.compile("[\u4e00-\u9fff]")


def _norm(text):
    return (text or "").translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _combine(problems, good):
    if problems:
        return False, "; ".join(problems[:4]) + (f"; and {len(problems) - 4} more" if len(problems) > 4 else "")
    return True, good


# ------------------------------------------------------------------------------------------- readers
class Unreadable(Exception):
    pass


def _path(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    return path


def _text_file(ctx, name, source=False):
    try:
        return _path(ctx, name, source).read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _docx(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return formats.docx_blocks(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as DOCX: {type(exc).__name__}") from None


def _json(ctx, name, source=False):
    try:
        return json.loads(_text_file(ctx, name, source))
    except ValueError as exc:
        raise Unreadable(f"{name} is not valid JSON: {type(exc).__name__}") from None


def _portal(ctx, source=False):
    data = _json(ctx, SRC_PORTAL if source else PORTAL, source)
    strings = data.get("strings") if isinstance(data, dict) else None
    if not isinstance(strings, list) or not all(isinstance(s, dict) for s in strings):
        raise Unreadable("portal strings have no strings list")
    return data, strings


def _portal_map(ctx, field="zh-CN", source=False):
    _, strings = _portal(ctx, source)
    return OrderedDict((str(s.get("key")), s.get(field) if isinstance(s.get(field), str) else "") for s in strings)


def _reminders(ctx, source=False):
    data = _json(ctx, SRC_REMINDERS if source else REMINDERS, source)
    items = data.get("items") if isinstance(data, dict) else None
    if not isinstance(items, list) or not all(isinstance(i, dict) for i in items):
        raise Unreadable("reminders have no items list")
    return data, items


def card_fields(block):
    """[(unit name, limit field, text)] of a reminder block, in channel-spec order."""
    result = []
    if not isinstance(block, dict):
        return result
    for key, value in block.items():
        if key == "horizontal_content_list" and isinstance(value, list):
            for i, pair in enumerate(value):
                if isinstance(pair, dict):
                    result.append((f"horizontal_content_list.{i}.keyname", "keyname", str(pair.get("keyname", ""))))
                    result.append((f"horizontal_content_list.{i}.value", "value", str(pair.get("value", ""))))
        elif key == "jump_list" and isinstance(value, list):
            for i, jump in enumerate(value):
                if isinstance(jump, dict):
                    result.append((f"jump_list.{i}.title", "jump", str(jump.get("title", ""))))
        elif isinstance(value, str):
            result.append((key, key, value))
    return result


def _reminder_units(ctx, source=False, skip_sent=True):
    """{(id, unit): text}; sent items skipped unless skip_sent is False."""
    _, items = _reminders(ctx, source)
    result = OrderedDict()
    for item in items:
        if skip_sent and item.get("status") == "sent":
            continue
        block = item.get("en" if source else "zh-CN")
        for unit, _, text in card_fields(block):
            result[(str(item.get("id")), unit)] = text
    return result


DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
SIZE_TAGS = (DRAWING + "rPr", DRAWING + "defRPr", DRAWING + "endParaRPr")


def _font_scale(value):
    """An autofit fontScale in thousandths of a percent ('85000' or '85%'); 100000 when it cannot be read."""
    try:
        return round(float(value[:-1]) * 1000) if value.endswith("%") else int(value)
    except ValueError:
        return 100000


def _shape_layout(shape):
    """The template-relevant formatting of a text shape: its box (position and size), its explicit font sizes in
    hundredths of a point (run, default and end-of-paragraph properties) and the smallest autofit font scale."""
    element = shape._element
    sizes = [int(e.get("sz")) for e in element.iter(*SIZE_TAGS) if (e.get("sz") or "").isdigit()]
    scales = [_font_scale(e.get("fontScale")) for e in element.iter(DRAWING + "normAutofit") if e.get("fontScale")]
    try:
        box = (shape.left, shape.top, shape.width, shape.height)
    except Exception:
        box = None
    return {"box": box, "sizes": sizes, "scale": min(scales, default=100000)}


def _slides(ctx, source=False):
    path = _path(ctx, SRC_SLIDES if source else SLIDES, source)
    try:
        import pptx

        presentation = pptx.Presentation(str(path))
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as PPTX: {type(exc).__name__}") from None
    slides = []
    for slide in presentation.slides:
        shapes, layout = OrderedDict(), OrderedDict()
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
                if shape.name not in shapes:
                    layout[shape.name] = _shape_layout(shape)
                shapes.setdefault(shape.name, [p_.text for p_ in shape.text_frame.paragraphs])
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        slides.append({"shapes": shapes, "notes": notes, "layout": layout})
    return slides


def _slide_units(ctx, source=False):
    """{(slide, unit): text}: unit Title, Footer, Body.<i> (when the paragraph exists) and notes."""
    result = OrderedDict()
    for n, slide in enumerate(_slides(ctx, source), 1):
        for name, paragraphs in slide["shapes"].items():
            if name == "Body":
                for i, text in enumerate([p_ for p_ in paragraphs if p_.strip()], 1):
                    result[(n, f"Body.{i}")] = text
            else:
                result[(n, name)] = "\n".join(paragraphs)
        result[(n, "notes")] = slide["notes"]
    return result


def _xlsx(ctx, source=False):
    path = _path(ctx, SRC_ILLUSTRATION if source else ILLUSTRATION, source)
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as XLSX: {type(exc).__name__}") from None


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    run.__name__ = function.__name__
    return run


# ------------------------------------------------------------------------------------------- document units
HEADING = re.compile(r"(?:Heading|\u6807\u9898)\s*(\d)")
TABLE_LOC = re.compile(r"table(\d+) r(\d+) c(\d+)")


def _level(block):
    match = HEADING.fullmatch(block.get("style") or "")
    return int(match.group(1)) if match else 0


def doc_units(blocks):
    """{key: text}. ('h', n): the n-th heading; ('p', s, k): the k-th body paragraph after the s-th heading (s = 0 before
    the first heading); ('t', n, r, c): cell r, c of the n-th table. Headers, footers and footnotes are ignored."""
    result, section, k, h = OrderedDict(), 0, 0, 0
    for block in blocks:
        match = TABLE_LOC.match(block["loc"])
        if match:
            result[("t",) + tuple(int(g) for g in match.groups())] = block["text"]
            continue
        if not block["loc"].startswith("p"):
            continue
        if _level(block):
            h += 1
            section, k = h, 0
            result[("h", h)] = block["text"]
            continue
        k += 1
        result[("p", section, k)] = block["text"]
    return result


def _section_keys(units, section):
    return [key for key in units if (key[0] == "h" and key[1] == section) or (key[0] == "p" and key[1] == section)]


def _doc_target(english, delivered, key):
    """The delivered text matching an English unit: the same paragraph when that section has the same units, otherwise
    the whole section; the same table row, otherwise the whole table; otherwise the whole document."""
    if key[0] in ("h", "p"):
        section = key[1]
        en_keys, zh_keys = _section_keys(english, section), _section_keys(delivered, section)
        if en_keys == zh_keys and key in delivered:
            return delivered[key]
        if zh_keys:
            return "\n".join(delivered[k] for k in zh_keys)
    else:
        row = [k for k in delivered if k[0] == "t" and k[1] == key[1] and k[2] == key[2]]
        if row:
            return "\n".join(delivered[k] for k in row)
        table = [k for k in delivered if k[0] == "t" and k[1] == key[1]]
        if table:
            return "\n".join(delivered[k] for k in table)
    return "\n".join(delivered.values())


def _locate(units, phrase):
    hits = [key for key, text in units.items() if phrase in text]
    if len(hits) != 1:
        raise ValueError(f"locator {phrase!r} matched {len(hits)} units")
    return hits[0]


# ------------------------------------------------------------------------------------------- FAQ units
Q_HEADING = re.compile(r"^\s{0,3}#{1,6}\s*(?:\*\*)?\s*Q\s*(\d+)\b")
ANY_HEADING = re.compile(r"^\s{0,3}#{1,6}\s")


def faq_blocks(text):
    """[(section, index, kind, text)]: section 'intro', 'S<n>' (a heading without a question number) or 'Q<n>'; index 0
    is the heading."""
    result, section, index, s = [], "intro", 0, 0
    for block in formats.md_blocks(text):
        if block["kind"] == "heading":
            match = Q_HEADING.match(block["text"])
            if match:
                section = "Q" + match.group(1)
            else:
                s += 1
                section = f"S{s}"
            index = 0
        else:
            index += 1
        result.append((section, index, block["kind"], block["text"]))
    return result


def faq_sections(text):
    sections = OrderedDict()
    for section, _, _, block in faq_blocks(text):
        sections.setdefault(section, []).append(block)
    return OrderedDict((key, "\n".join(value)) for key, value in sections.items())


def _faq_pairs(ctx):
    english = faq_sections(_text_file(ctx, SRC_FAQ, True))
    delivered = faq_sections(_text_file(ctx, FAQ))
    return english, delivered


# ------------------------------------------------------------------------------------------- aligned units
def _illustration_text_cells(cells):
    """{(sheet, coord): text} of text cells that are not formulas or dates."""
    result = OrderedDict()
    for sheet, sheet_cells in cells.items():
        for coord, cell in sheet_cells.items():
            value = cell.get("value")
            if cell.get("formula") is None and isinstance(value, str):
                result[(sheet, coord)] = value
    return result


def aligned_units(ctx, name):
    """[(label, english, delivered)] for one Chinese deliverable, aligned as the deliverable's structure allows."""
    if name in DOCS:
        english = doc_units(_docx(ctx, DOCS[name], True))
        delivered = doc_units(_docx(ctx, name))
        return [(f"{name} {key}", text, _doc_target(english, delivered, key)) for key, text in english.items()]
    if name == FAQ:
        english, delivered = _faq_pairs(ctx)
        whole = "\n".join(delivered.values())
        return [(f"{name} {key}", text, delivered.get(key, whole)) for key, text in english.items()]
    if name == PORTAL:
        english, delivered = _portal_map(ctx, "en", True), _portal_map(ctx)
        return [(f"{name} {key}", text, delivered.get(key, "")) for key, text in english.items()]
    if name == REMINDERS:
        english, delivered = _reminder_units(ctx, True), _reminder_units(ctx)
        return [(f"{name} {key[0]} {key[1]}", text, delivered.get(key, "")) for key, text in english.items()]
    if name == SLIDES:
        english, delivered = _slide_units(ctx, True), _slide_units(ctx)
        result = []
        for key, text in english.items():
            target = delivered.get(key)
            if target is None:
                target = "\n".join(v for k, v in delivered.items() if k[0] == key[0])
            result.append((f"{name} slide {key[0]} {key[1]}", text, target))
        return result
    if name == ILLUSTRATION:
        english = _illustration_text_cells(_xlsx(ctx, True))
        delivered = _illustration_text_cells(_xlsx(ctx))
        return [(f"{name} {key[0]}!{key[1]}", text, delivered.get(key, "")) for key, text in english.items()]
    if name == QA:
        transcript = _text_file(ctx, SRC_TRANSCRIPT, True)
        return [(name, transcript.split("[00:21:30]", 1)[-1], _text_file(ctx, QA))]
    raise ValueError(name)


def _delivered_text(ctx, name):
    """The whole Chinese text of a deliverable (for presence and form checks)."""
    if name in DOCS:
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name in (FAQ, QA, QUERIES):
        return _text_file(ctx, name)
    if name == PORTAL:
        return "\n".join(_portal_map(ctx).values())
    if name == REMINDERS:
        return "\n".join(_reminder_units(ctx).values())
    if name == SLIDES:
        return "\n".join(_slide_units(ctx).values())
    if name == ILLUSTRATION:
        return "\n".join(_illustration_text_cells(_xlsx(ctx)).values())
    raise ValueError(name)


# ------------------------------------------------------------------------------------------- figure patterns
NB = "(?<![\\d.,])"
NA = "(?![\\d]|[.,]\\d)"
CN = {1: "\u4e00", 2: "\u4e8c|\u4e24", 3: "\u4e09", 4: "\u56db", 5: "\u4e94", 6: "\u516d", 7: "\u4e03", 8: "\u516b", 9: "\u4e5d", 10: "\u5341", 12: "\u5341\u4e8c",
      15: "\u5341\u4e94", 20: "\u4e8c\u5341", 24: "\u4e8c\u5341\u56db", 25: "\u4e8c\u5341\u4e94", 30: "\u4e09\u5341", 90: "\u4e5d\u5341", 91: "\u4e5d\u5341\u4e00"}


def num(value):
    """A number as written in the English: Arabic, with or without a thousands separator, or Chinese numerals for the
    small values in CN."""
    text = str(value)
    if "." in text:
        return "(?:" + NB + re.escape(text) + NA + ")"
    n = int(text)
    arabic = f"{n:,}".replace(",", "[,\\s\u00a0\u2009\u202f]?") if n >= 1000 else str(n)
    alts = [NB + arabic + NA]
    if n in CN:
        alts.append("(?<![\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07])(?:" + CN[n] + ")(?![\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])")
    return "(?:" + "|".join(alts) + ")"


def pat(*parts):
    return re.compile("".join(parts))


def date(month, day, year=None):
    """2027\u5e741\u670815\u65e5 (the year required when given); \u65e5 or \u53f7; month and day with or without a leading zero."""
    md = f"(?<!\\d)0?{month}\\s*\u6708\\s*0?{day}\\s*[\u65e5\u53f7]"
    return pat(f"(?<!\\d){year}\\s*\u5e74\\s*" + md) if year else pat(md)


def month(month_number, year=None):
    return pat((f"(?<!\\d){year}\\s*\u5e74\\s*" if year else "(?<!\\d)") + f"0?{month_number}\\s*\u6708(?!\\s*\\d)")


def range_end(start, month_, day, year):
    """The end of a date range: the full date with its year, or the month and day right after the start date and a
    range mark (2027\u5e741\u67081\u65e5\u81f312\u670831\u65e5), where the year is stated once for the range."""
    return pat("(?:", date(month_, day, year).pattern, "|", start.pattern, "\\s*(?:\u81f3|\u5230|[-\u2013\u2014~\uff5e])\\s*",
               date(month_, day).pattern, ")")


def clock(hour, minute):
    """24-hour clock: 5:00 or 05:00; for whole hours also 5\u70b9 / 5\u65f6."""
    whole = f"|(?<!\\d)0?{hour}\\s*[\u70b9\u65f6](?!\\s*\\d)" if minute == 0 else ""
    return pat(f"(?:(?<!\\d)0?{hour}\\s*:\\s*{minute:02d}(?!\\d){whole})")


def pct(value):
    return pat(num(value), "\\s*%")


def usd(value):
    """25\u7f8e\u5143; 25,000\u7f8e\u5143 also as 2.5\u4e07\u7f8e\u5143. USD 25 and $25 count as present here (their form is R33's)."""
    alts = [num(value) + "\\s*\u7f8e\u5143", "(?:USD|US\\$|\\$)\\s*" + num(value)]
    if value == 25000:
        alts.append("2\\.5\\s*\u4e07\\s*\u7f8e\u5143")
    return pat("(?:" + "|".join(alts) + ")")


def figure(value, unit):
    return pat(num(value), unit)


DAYS = "\\s*(?:\u4e2a)?(?:\u65e5\u5386\u65e5|\u516c\u5386\u65e5|\u81ea\u7136\u65e5|\u5929|\u65e5)"
HOURS = "\\s*(?:\u4e2a)?\u5c0f\u65f6"
MONTHS = "\\s*\u4e2a\u6708"


def _search(text, required):
    norm = _compact(text)
    return [label for label, pattern in required if not pattern.search(norm)]


def _check_units(ctx, name, specs):
    """specs: [(locator, [(label, pattern)])]; a locator is an English phrase (documents), a key (portal), a
    question 'Q<n>' (FAQ), (id, unit) (reminders), (slide, unit) (slides) or None (whole QA summary)."""
    problems, count = [], 0
    if name in DOCS:
        english, delivered = doc_units(_docx(ctx, DOCS[name], True)), doc_units(_docx(ctx, name))
        lookup = lambda locator: _doc_target(english, delivered, _locate(english, locator))
    elif name == FAQ:
        english, delivered = _faq_pairs(ctx)
        lookup = lambda locator: delivered.get(locator, "")
    elif name == PORTAL:
        delivered = _portal_map(ctx)
        lookup = lambda locator: delivered.get(locator, "")
    elif name == REMINDERS:
        delivered = _reminder_units(ctx, skip_sent=False)
        lookup = lambda locator: delivered.get(locator, "")
    elif name == SLIDES:
        delivered = _slide_units(ctx)
        lookup = lambda locator: delivered.get(locator) or "\n".join(v for k, v in delivered.items() if k[0] == locator[0])
    elif name == QA:
        whole = _text_file(ctx, QA)
        lookup = lambda locator: whole
    else:
        raise ValueError(name)
    for locator, required in specs:
        count += len(required)
        missing = _search(lookup(locator), required)
        if missing:
            where = ("whole file" if locator is None else locator if isinstance(locator, str)
                     else " ".join(str(part) for part in locator))
            problems.append(f"{name} [{str(where)[:28]}]: " + ", ".join(missing[:4]))
    return problems, count


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    problems = []
    for name in DELIVERABLES:
        try:
            if name == QUERIES:
                text = _text_file(ctx, name)
            elif name == ILLUSTRATION:
                text = "x" if _xlsx(ctx) else ""
            else:
                text = _delivered_text(ctx, name)
            if not text.strip():
                problems.append(f"{name} is empty")
        except Unreadable as exc:
            problems.append(str(exc))
    return _combine(problems, f"all {len(DELIVERABLES)} deliverables open")


# ------------------------------------------------------------------------------------------- R02 document structure
def _outline(units):
    headings = sum(1 for key in units if key[0] == "h")
    paragraphs = sum(1 for key in units if key[0] == "p")
    tables = OrderedDict()
    for key in units:
        if key[0] == "t":
            n, r, c = key[1:]
            rows, cols = tables.get(n, (0, 0))
            tables[n] = (max(rows, r), max(cols, c))
    return headings, paragraphs, list(tables.values())


@_guard
def _check_doc_structure(ctx):
    problems = []
    for name, source in DOCS.items():
        english, delivered = _outline(doc_units(_docx(ctx, source, True))), _outline(doc_units(_docx(ctx, name)))
        for label, a, b in zip(("headings", "paragraphs", "tables"), english, delivered):
            if a != b:
                problems.append(f"{name}: {label} {b} for {a}")
    english, delivered = faq_blocks(_text_file(ctx, SRC_FAQ, True)), faq_blocks(_text_file(ctx, FAQ))
    en_sections = [s for s, i, _, _ in english if i == 0]
    zh_sections = [s for s, i, _, _ in delivered if i == 0]
    if en_sections != zh_sections:
        problems.append(f"{FAQ}: headings {zh_sections[:3]}... for {en_sections[:3]}...")
    quotes = lambda blocks: sum(1 for _, _, _, text in blocks if text.lstrip().startswith(">"))
    if quotes(english) != quotes(delivered):
        problems.append(f"{FAQ}: {quotes(delivered)} quotations for {quotes(english)}")
    return _combine(problems, "documents keep the English headings, paragraphs and tables")


# ------------------------------------------------------------------------------------------- R03 merge fields
MERGE = re.compile("\u00ab[A-Za-z_]+\u00bb")


@_guard
def _check_merge_fields(ctx):
    english = sorted(MERGE.findall("\n".join(b["text"] for b in _docx(ctx, DOCS[GRANT], True))))
    delivered = sorted(MERGE.findall("\n".join(b["text"] for b in _docx(ctx, GRANT))))
    if english != delivered:
        return False, f"merge fields {delivered} for {english}"
    return True, f"all {len(english)} merge fields kept"


# ------------------------------------------------------------------------------------------- R04-R05 portal strings
def portal_problems(strings):
    problems = []
    for item in strings:
        text, kind = item.get("zh-CN"), item.get("type")
        if isinstance(text, str) and kind in PORTAL_LIMITS and portal_width(text) > PORTAL_LIMITS[kind]:
            problems.append(f"{item.get('key')} {portal_width(text)}/{PORTAL_LIMITS[kind]}")
    return problems


STEP = re.compile(r"^(\d)\. ")


@_guard
def _check_portal_structure(ctx):
    source, english = _portal(ctx, True)
    data, delivered = _portal(ctx)
    problems = []
    for key in source:
        if key != "strings" and data.get(key) != source[key]:
            problems.append(f"top-level {key} changed")
    if [s.get("key") for s in delivered] != [s.get("key") for s in english]:
        problems.append("keys differ from the export or are reordered")
    for en, zh in zip(english, delivered):
        if set(zh) != set(en):
            problems.append(f"{en['key']}: fields {sorted(zh)}")
            continue
        if zh.get("type") != en["type"] or zh.get("en") != en["en"]:
            problems.append(f"{en['key']}: type or en changed")
        text = zh.get("zh-CN")
        if not isinstance(text, str) or not text.strip():
            problems.append(f"{en['key']}: zh-CN empty")
            continue
        if sorted(PLACEHOLDER.findall(text)) != sorted(PLACEHOLDER.findall(en["en"])):
            problems.append(f"{en['key']}: placeholders {PLACEHOLDER.findall(text)}")
        step = STEP.match(en["en"])
        if step and not text.startswith(step.group(1) + ". "):
            problems.append(f"{en['key']}: step number {text[:4]!r}")
    return _combine(problems, f"all {len(english)} strings filled, keys and placeholders kept")


@_guard
def _check_portal_widths(ctx):
    _, delivered = _portal(ctx)
    return _combine(portal_problems(delivered), "every string within its type width")


# ------------------------------------------------------------------------------------------- R06-R08 reminders
COPY_FIELDS = ("id", "channel", "status", "send_at", "sent_at", "corrects")


def reminder_problems(items):
    problems = []
    for item in items:
        if item.get("status") == "sent":
            continue
        block = item.get("zh-CN")
        if item.get("channel") == "wecom":
            for unit, field, text in card_fields(block):
                if wecom_length(text) > WECOM_LIMITS[field]:
                    problems.append(f"{item.get('id')} {unit} {wecom_length(text)}/{WECOM_LIMITS[field]}")
        elif isinstance(block, dict):
            for field, limit in EMAIL_LIMITS.items():
                text = block.get(field)
                if isinstance(text, str) and columns(text) > limit:
                    problems.append(f"{item.get('id')} {field} {columns(text)}/{limit}")
    return problems


def _shape(block):
    """The field structure of a reminder block: keys in order, list lengths and their item keys."""
    if not isinstance(block, dict):
        return None
    return [(key, [sorted(v) for v in value if isinstance(v, dict)] if isinstance(value, list) else "s")
            for key, value in block.items()]


@_guard
def _check_reminders_structure(ctx):
    _, english = _reminders(ctx, True)
    data, delivered = _reminders(ctx)
    problems = []
    if [i.get("id") for i in delivered] != [i.get("id") for i in english]:
        problems.append("items differ from the export or are reordered")
    for en, zh in zip(english, delivered):
        for field in COPY_FIELDS + ("en",):
            if en.get(field) != zh.get(field):
                problems.append(f"{en['id']}: {field} changed")
        if en["status"] == "sent":
            continue
        if _shape(zh.get("zh-CN")) != _shape(en["en"]):
            problems.append(f"{en['id']}: zh-CN fields differ from en")
            continue
        empty = [unit for unit, _, text in card_fields(zh["zh-CN"]) if not text.strip()]
        if empty:
            problems.append(f"{en['id']}: empty {empty[:2]}")
    return _combine(problems, f"all {len(english)} items kept, zh-CN blocks complete")


@_guard
def _check_reminder_limits(ctx):
    _, items = _reminders(ctx)
    return _combine(reminder_problems(items), "every card field, subject and preheader within its limit")


@_guard
def _check_sent_unchanged(ctx):
    _, english = _reminders(ctx, True)
    _, delivered = _reminders(ctx)
    by_id = {i.get("id"): i for i in delivered}
    problems = []
    for item in english:
        if item["status"] == "sent":
            got = by_id.get(item["id"])
            if got is None or got.get("zh-CN") != item["zh-CN"]:
                problems.append(f"{item['id']}: the Chinese as sent was changed")
    return _combine(problems, "sent items delivered exactly as sent")


# ------------------------------------------------------------------------------------------- R09-R10 slides
def slide_problems(slides):
    problems = []
    for n, slide in enumerate(slides, 1):
        for name, limit in SLIDE_LIMITS.items():
            for text in slide["shapes"].get(name, []):
                if columns(text) > limit:
                    problems.append(f"slide {n} {name} {columns(text)}/{limit}")
        body = [p_ for p_ in slide["shapes"].get("Body", []) if p_.strip()]
        if len(body) > SLIDE_BODY_MAX:
            problems.append(f"slide {n} Body {len(body)} paragraphs")
    return problems


@_guard
def _check_slide_structure(ctx):
    english, delivered = _slides(ctx, True), _slides(ctx)
    problems = []
    if len(delivered) != len(english):
        problems.append(f"{len(delivered)} slides for {len(english)}")
    for n, (en, zh) in enumerate(zip(english, delivered), 1):
        if list(zh["shapes"]) != list(en["shapes"]):
            problems.append(f"slide {n}: shapes {list(zh['shapes'])}")
            continue
        count = lambda s: len([p_ for p_ in s["shapes"]["Body"] if p_.strip()])
        if count(zh) != count(en):
            problems.append(f"slide {n}: {count(zh)} Body paragraphs for {count(en)}")
        if not zh["notes"].strip():
            problems.append(f"slide {n}: no notes")
        for shape, want in en["layout"].items():
            got = zh["layout"][shape]
            if got["box"] != want["box"]:
                problems.append(f"slide {n} {shape}: box moved or resized")
            if want["sizes"] and got["sizes"] and min(got["sizes"]) < min(want["sizes"]):
                problems.append(f"slide {n} {shape}: font size {min(got['sizes']) / 100:g} pt below {min(want['sizes']) / 100:g} pt")
            if got["scale"] < 100000:
                problems.append(f"slide {n} {shape}: autofit shrinks the text to {got['scale'] / 1000:g}%")
    return _combine(problems, "slides, shape names, Body paragraphs, notes, boxes and font sizes kept")


@_guard
def _check_slide_limits(ctx):
    return _combine(slide_problems(_slides(ctx)), "every Title, Body paragraph and Footer within its box")


# ------------------------------------------------------------------------------------------- R11 illustration
def _formula(text):
    return re.sub(r"\s+", "", text or "").upper()


@_guard
def _check_illustration(ctx):
    english, delivered = _xlsx(ctx, True), _xlsx(ctx)
    problems = []
    if list(delivered) != list(english):
        problems.append(f"sheets {list(delivered)} for {list(english)}")
    for sheet, cells in english.items():
        got = delivered.get(sheet, {})
        for coord, cell in cells.items():
            have = got.get(coord) or {}
            if cell["formula"] is not None:
                if _formula(have.get("formula")) != _formula(cell["formula"]):
                    problems.append(f"{sheet}!{coord} formula {str(have.get('formula') or have.get('value'))[:24]!r}")
            elif isinstance(cell["value"], str):
                value = have.get("value")
                if not isinstance(value, str) or not HAN.search(value):
                    problems.append(f"{sheet}!{coord} not translated: {str(value)[:20]!r}")
            elif have.get("value") != cell["value"]:
                problems.append(f"{sheet}!{coord} value {have.get('value')!r} for {cell['value']!r}")
    return _combine(problems, "sheets, formulas, numbers and positions kept; text cells translated")


# ------------------------------------------------------------------------------------------- R12-R13 Q&A summary
QA_QUESTIONS = 10


# A question line of the summary: a Markdown heading, a bold line or a plain line starting Q<n> with a delimiter
# (Q2. / Q2\uff1a/ Q2\u3001), or a Markdown heading Q<n> without one.
QA_HEADING = re.compile(r"^\s{0,3}(?:#{1,6}\s*)?(?:\*\*)?\s*Q\s*(\d+)\s*[.\uff0e\u3001:\uff1a]|^\s{0,3}#{1,6}\s*(?:\*\*)?\s*Q\s*(\d+)\b")


def _qa_number(line):
    match = QA_HEADING.match(line)
    return int(match.group(1) or match.group(2)) if match else None


@_guard
def _check_qa_structure(ctx):
    text = _text_file(ctx, QA)
    numbers = [n for line in text.split("\n") for n in [_qa_number(line)] if n is not None]
    if numbers != list(range(1, QA_QUESTIONS + 1)):
        return False, f"question headings {numbers} for Q1-Q{QA_QUESTIONS}"
    return True, f"Q1-Q{QA_QUESTIONS} in order"


UPDATE = re.compile("^\\s*(?:[-*>]\\s*)?(?:\\*\\*)?\\s*(?:\u3010\\s*)?\u66f4\u65b0\\s*(?:\u3011)?\\s*(?:\\*\\*)?\\s*[\uff1a:\u3011]?", re.M)


def _qa_sections(text):
    sections, current = [], []
    for line in text.split("\n"):
        if _qa_number(line) is not None and current:
            sections.append("\n".join(current))
            current = []
        current.append(line)
    sections.append("\n".join(current))
    return sections


@_guard
def _check_qa_update(ctx):
    sections = _qa_sections(_text_file(ctx, QA))
    as_given = [s for s in sections if date(12, 11).search(_compact(s)) and re.search("23\\s*:\\s*59|\u592a\u5e73\u6d0b", _norm(s))]
    if len(as_given) != 1:
        return False, "the enrolment-close answer as given (11 December, US Pacific Time) not found in one question"
    section = as_given[0]
    lines = [line for line in section.split("\n") if line.strip().lstrip("-*>#\u3010 ").startswith("\u66f4\u65b0")]
    if not lines:
        return False, "no \u66f4\u65b0 line under the enrolment-close answer"
    update = _compact(" ".join(lines))
    missing = [label for label, p_ in (("8 December", date(12, 8)), ("18:00", clock(18, 0)), ("Beijing time", pat("\u5317\u4eac\u65f6\u95f4")))
               if not p_.search(update)]
    if missing:
        return False, "the \u66f4\u65b0 line lacks " + ", ".join(missing)
    return True, "answer kept as given, update line with the China deadline"


# ------------------------------------------------------------------------------------------- R14 China enrolment deadline
DEADLINE = [("8 December", date(12, 8)), ("18:00", clock(18, 0)), ("Beijing time", pat("\u5317\u4eac\u65f6\u95f4"))]
OLD_DEADLINE = re.compile("(?<!\\d)12\\s*\u6708\\s*11\\s*[\u65e5\u53f7]|23\\s*:\\s*59|\u592a\u5e73\u6d0b")
DEADLINE_UNITS = (
    (ESPP, "Enrolment window closes", DEADLINE),
    (ESPP, "You must complete your enrolment by", DEADLINE),
    (BROKER, "ESPP enrolment window closes", DEADLINE),
    (FAQ, "Q11", DEADLINE),
    (SLIDES, (6, "Body.1"), DEADLINE),
    (PORTAL, "espp.banner.window", [("18:00", clock(18, 0)), ("Beijing time", pat("\u5317\u4eac\u65f6\u95f4"))]),
)


@_guard
def _check_china_deadline(ctx):
    problems, count = [], 0
    for name, locator, required in DEADLINE_UNITS:
        found, n = _check_units(ctx, name, [(locator, required)])
        problems += found
        count += n
        if name in DOCS:
            english, delivered = doc_units(_docx(ctx, DOCS[name], True)), doc_units(_docx(ctx, name))
            text = _doc_target(english, delivered, _locate(english, locator))
        elif name == FAQ:
            text = _faq_pairs(ctx)[1].get(locator, "")
        elif name == SLIDES:
            text = _slide_units(ctx).get(locator, "")
        else:
            text = _portal_map(ctx).get(locator, "")
        if OLD_DEADLINE.search(_compact(text)):
            problems.append(f"{name} [{locator}]: still gives the global deadline")
    units = _reminder_units(ctx)
    card = _compact(units.get(("REM-04", "emphasis_content.title"), "") + units.get(("REM-04", "emphasis_content.desc"), ""))
    missing = [label for label, p_ in DEADLINE if not p_.search(card)]
    if missing or OLD_DEADLINE.search(card):
        problems.append("REM-04 emphasis: " + (", ".join(missing) or "still gives 11 December"))
    return _combine(problems, "every unsent deadline gives 8 December, 18:00 Beijing time")


# ------------------------------------------------------------------------------------------- R15 reuse of the published FAQ
TERM_GROUPS = (("\u89e3\u9501", "\u5f52\u5c5e"), ("\u4ee3\u6263\u4ee3\u7f34\u4eba", "\u6263\u7f34\u4e49\u52a1\u4eba", "\u4ee3\u6263\u4ee3\u7f34\u4e49\u52a1\u4eba"), ("\u5206\u5f00\u8ba1\u7a0e", "\u5355\u72ec\u8ba1\u7a0e"),
               ("\u516c\u5e73\u5e02\u573a\u4ef7\u683c", "\u516c\u5e73\u5e02\u573a\u4ef7"), ("\u5185\u5e55\u77e5\u60c5\u4eba", "\u5185\u5e55\u4fe1\u606f\u77e5\u60c5\u4eba"))
MD_MARK = re.compile(r"^\s{0,3}(?:#{1,6}\s*|>\s*)|\*\*|__")
QNUM = re.compile(r"^Q\s*\d+\s*[.\uff0e\u3001:\uff1a]?\s*")
PUNCT_WIDTH = str.maketrans({",": "\uff0c", ";": "\uff1b", ":": "\uff1a", "?": "\uff1f", "!": "\uff01", "(": "\uff08", ")": "\uff09"})


# Q7: the separate-taxation clause may be brought into line with the MOF/STA wording (R20 checks its terms) if it still
# says the income is taxed separately: \u5206\u5f00, \u5355\u72ec, \u4e0d\u5e76\u5165 or \u53e6\u884c before \u8ba1\u7a0e or \u7eb3\u7a0e, and the clause, with its
# \u4e0d\u5e76\u5165 (\u65e0\u9700/\u65e0\u987b/\u4e0d\u5fc5\u5e76\u5165) set aside, has no negation (\u4e0d, \u65e0\u9700, \u65e0\u987b, \u672a, \u975e: \u4e0d\u4e0e\u2026\u5206\u5f00\u8ba1\u7a0e, \u4e0d\u80fd\u5355\u72ec\u8ba1\u7a0e). Any
# other clause (\u5e76\u5165\u2026\u8ba1\u7a0e, \u4e0d\u5355\u72ec\u8ba1\u7a0e) is compared literally.
TAX_CLAUSE = re.compile("\u8be5\u7b14\u6240\u5f97[^\u3002]{0,40}?(?:\u5206\u5f00|\u5355\u72ec|\u4e0d\u5e76\u5165|\u53e6\u884c)"
                        "[^\u3002]{0,20}?(?:\u8ba1\u7a0e|\u7eb3\u7a0e)")
TAX_NOT_COMBINED = re.compile("(?:\u4e0d|\u65e0\u9700|\u65e0\u987b|\u4e0d\u5fc5)\u5e76\u5165")
TAX_NEGATION = re.compile("\u4e0d|\u65e0\u9700|\u65e0\u987b|\u672a|\u975e")


def _tax_clause(match):
    clause = match.group(0)
    return clause if TAX_NEGATION.search(TAX_NOT_COMBINED.sub("", clause)) else "<tax-clause>"
TERM_PATTERNS = [re.compile("|".join(sorted(map(re.escape, group), key=len, reverse=True))) for group in TERM_GROUPS]


def canonical(text):
    """A reused unit for comparison: Markdown marks, the question number, spaces and punctuation width set aside, and
    each term of TERM_GROUPS (a published term and the forms that bring it into line with the authorities) as one token."""
    text = "\n".join(MD_MARK.sub("", line) for line in (text or "").split("\n"))
    text = QNUM.sub("", SPACES.sub("", text.translate(WIDTH))).translate(PUNCT_WIDTH)
    text = TAX_CLAUSE.sub(_tax_clause, text)
    for index, pattern in enumerate(TERM_PATTERNS):
        text = pattern.sub(f"<term{index}>", text)
    return text


def _english_key(text):
    return QNUM.sub("", SPACES.sub(" ", MD_MARK.sub("", text)).strip())


@_guard
def _check_reuse(ctx):
    tm_en, tm_zh = faq_blocks(_text_file(ctx, TM_EN, True)), faq_blocks(_text_file(ctx, TM_ZH, True))
    memory = {_english_key(en[3]): zh[3] for en, zh in zip(tm_en, tm_zh)}
    english = faq_blocks(_text_file(ctx, SRC_FAQ, True))
    delivered = {(s, i): text for s, i, _, text in faq_blocks(_text_file(ctx, FAQ))}
    problems, count = [], 0
    for section, index, _, text in english:
        approved = memory.get(_english_key(text))
        if approved is None:
            continue
        count += 1
        got = delivered.get((section, index))
        if got is None or canonical(got) != canonical(approved):
            problems.append(f"{section} block {index}: {str(got)[:24]!r}")
    return _combine(problems, f"all {count} unchanged headings and paragraphs reuse the published Chinese")


# ------------------------------------------------------------------------------------------- R16-R23 terminology
SLIDE_BODY_LABEL = re.compile(re.escape(SLIDES) + r" slide (\d+) Body\.\d+")


def _term_problems(ctx, rules, files, title_carries=None):
    """rules: [(label, english regex, required Chinese regex or None, forbidden Chinese regex or None)]. title_carries (a
    regex of wrong forms, or None): a slide Body paragraph without a required term passes when its slide's Title has the
    term and the paragraph uses none of the wrong forms (telegraphic slide boxes)."""
    problems, count = [], 0
    for name in files:
        titles = {}
        if title_carries is not None and name == SLIDES:
            titles = {key[0]: _norm(text) for key, text in _slide_units(ctx).items() if key[1] == "Title"}
        for label, english, delivered in aligned_units(ctx, name):
            target = _norm(delivered)
            body = SLIDE_BODY_LABEL.fullmatch(label) if titles else None
            title = titles.get(int(body.group(1)), "") if body and not title_carries.search(target) else ""
            for term, en_pattern, required, forbidden in rules:
                if not en_pattern.search(english):
                    continue
                count += 1
                if required is not None and not required.search(target) and not required.search(title):
                    problems.append(f"{label}: no {term}")
                if forbidden is not None and forbidden.search(target):
                    problems.append(f"{label}: {forbidden.search(target).group(0)} for {term}")
    return problems, count


ALL_ZH = (GRANT, ESPP, FAQ, BROKER, PORTAL, REMINDERS, ILLUSTRATION, SLIDES, QA, SUPPLEMENT)
VEST_EN = re.compile(r"(?<!in)vest", re.I)
VEST_ZH = re.compile("\u5f52\u5c5e")
VEST_WRONG = re.compile("\u89e3\u9501")


@_guard
def _check_vest(ctx):
    problems, count = _term_problems(ctx, [("\u5f52\u5c5e (vest)", VEST_EN, VEST_ZH, VEST_WRONG)], ALL_ZH)
    return _combine(problems, f"vesting rendered \u5f52\u5c5e in all {count} units")


SAFE_PARTY_RULES = [
    ("\u5883\u5185\u4ee3\u7406\u673a\u6784 (domestic agent)", re.compile(r"domestic agent", re.I), re.compile("\u5883\u5185\u4ee3\u7406\u673a\u6784"), None),
    ("\u5883\u5916\u53d7\u6258\u673a\u6784 (overseas trustee)", re.compile(r"overseas trustee", re.I), re.compile("\u5883\u5916\u53d7\u6258\u673a\u6784"), None),
]


@_guard
def _check_safe_parties(ctx):
    problems, count = _term_problems(ctx, SAFE_PARTY_RULES, (BROKER, SUPPLEMENT, SLIDES))
    return _combine(problems, f"SAFE parties in the notice's terms in all {count} units")


REGISTRATION_RULES = [
    ("\u767b\u8bb0 (registration)", re.compile(r"regist", re.I), re.compile("\u767b\u8bb0"), re.compile("\u5907\u6848")),
    ("\u53d8\u66f4\u767b\u8bb0 (change registration)", re.compile(r"\bchange registration", re.I), re.compile("\u53d8\u66f4\u767b\u8bb0"), None),
    ("\u56fd\u5bb6\u5916\u6c47\u7ba1\u7406\u5c40 (SAFE)", re.compile(r"State Administration of Foreign Exchange"), re.compile("\u56fd\u5bb6\u5916\u6c47\u7ba1\u7406\u5c40"), None),
]


@_guard
def _check_registration(ctx):
    problems, count = _term_problems(ctx, REGISTRATION_RULES, (FAQ, BROKER, SUPPLEMENT, SLIDES))
    return _combine(problems, f"registration in SAFE's terms in all {count} units")


WITHHOLDING_RULES = [("\u6263\u7f34\u4e49\u52a1\u4eba (withholding agent)", re.compile(r"withholding agent", re.I),
                      re.compile("\u6263\u7f34\u4e49\u52a1\u4eba|\u4ee3\u6263\u4ee3\u7f34\u4e49\u52a1\u4eba"), None)]


@_guard
def _check_withholding_agent(ctx):
    problems, count = _term_problems(ctx, WITHHOLDING_RULES, (GRANT, FAQ, SUPPLEMENT, ILLUSTRATION))
    return _combine(problems, f"withholding agent rendered \u6263\u7f34\u4e49\u52a1\u4eba in all {count} units")


IIT_RULES = [
    ("\u7efc\u5408\u6240\u5f97 (comprehensive income)", re.compile(r"comprehensive income", re.I), re.compile("\u7efc\u5408\u6240\u5f97"), None),
    ("\u7efc\u5408\u6240\u5f97\u7a0e\u7387\u8868 (comprehensive income tax rates)", re.compile(r"comprehensive income tax (?:rate|table)", re.I),
     re.compile("\u7efc\u5408\u6240\u5f97(?:\u5e74\u5ea6)?(?:\u9002\u7528\u7684?)?(?:\u5e74\u5ea6)?\u7a0e\u7387"), None),
    ("\u901f\u7b97\u6263\u9664\u6570 (quick deduction)", re.compile(r"quick deduction", re.I), re.compile("\u901f\u7b97\u6263\u9664\u6570"), None),
    ("\u8d22\u4ea7\u8f6c\u8ba9\u6240\u5f97 (income from the transfer of property)", re.compile(r"transfer of property", re.I), re.compile("\u8d22\u4ea7\u8f6c\u8ba9\u6240\u5f97"), None),
    ("\u5883\u5916\u6240\u5f97 (income from sources outside China)", re.compile(r"sources outside China|income from outside China", re.I),
     re.compile("\u5883\u5916(?:\u7684)?\u6240\u5f97|\u6765\u6e90\u4e8e(?:\u4e2d\u56fd)?\u5883\u5916"), None),
]


@_guard
def _check_iit_terms(ctx):
    problems, count = _term_problems(ctx, IIT_RULES, (FAQ, SUPPLEMENT, ILLUSTRATION, SLIDES))
    return _combine(problems, f"individual income tax terms as the law and notices give them in all {count} units")


ESPP_RULES = [
    ("\u8ba4\u8d2d\u671f (offering period)", re.compile(r"offering(?! price)(?![- ]date)", re.I), re.compile("\u8ba4\u8d2d\u671f"), None),
    ("\u8ba4\u8d2d\u671f\u9996\u65e5 (offering date)", re.compile(r"offering[- ]date", re.I),
     re.compile("\u8ba4\u8d2d(?:\u671f\u9996\u65e5|\u8d77\u59cb\u65e5|\u5f00\u59cb\u65e5|\u9996\u65e5|\u65e5)|\u8ba4\u8d2d\u671f(?:\u7684)?(?:\u7b2c\u4e00\u4e2a|\u9996\u4e2a)\u4ea4\u6613\u65e5"), None),
    ("\u8d2d\u4e70\u671f (purchase period)", re.compile(r"purchase period", re.I), re.compile("\u8d2d\u4e70\u671f"), None),
    ("\u8d2d\u4e70\u65e5 (purchase date)", re.compile(r"purchase date", re.I), re.compile("\u8d2d\u4e70\u65e5"), None),
    ("\u56de\u6eaf\u5b9a\u4ef7 (lookback)", re.compile(r"lookback", re.I), re.compile("\u56de\u6eaf\u5b9a\u4ef7"), None),
    ("\u7f34\u5b58 (contribution)", re.compile(r"contribut", re.I), re.compile("\u7f34\u5b58"), None),
]
ESPP_FILES = (ESPP, FAQ, PORTAL, REMINDERS, SLIDES, ILLUSTRATION)


ENROL_RULES = [("\u53c2\u52a0 (enrol, enrolment)", re.compile(r"\benrol", re.I), re.compile("\u53c2\u52a0"), re.compile("\u767b\u8bb0\u53c2\u52a0|\u6ce8\u518c|\u62a5\u540d|\u767b\u8bb0(?:\u7a97\u53e3|\u622a\u6b62|\u540d\u5355|\u671f)"))]
ENROL_FILES = (ESPP, FAQ, BROKER, PORTAL, REMINDERS, SLIDES)


@_guard
def _check_espp_terms(ctx):
    problems, count = _term_problems(ctx, ESPP_RULES, ESPP_FILES)
    more, n = _term_problems(ctx, ENROL_RULES, ENROL_FILES)
    problems, count = problems + more, count + n
    return _combine(problems, f"ESPP terms as in the published FAQ in all {count} units")


TRADING_RULES = [
    ("\u7981\u6b62\u4ea4\u6613\u671f (blackout period)", re.compile(r"blackout", re.I), re.compile("\u7981\u6b62\u4ea4\u6613\u671f"), None),
    ("\u4ea4\u6613\u7a97\u53e3 (trading window)", re.compile(r"trading window|open window", re.I), re.compile("\u4ea4\u6613\u7a97\u53e3"), None),
    ("\u6307\u5b9a\u5185\u5e55\u77e5\u60c5\u4eba (Designated Insider)", re.compile(r"Designated Insider"), re.compile("\u6307\u5b9a\u5185\u5e55(?:\u4fe1\u606f)?\u77e5\u60c5\u4eba"), None),
    ("\u4ea4\u6613\u9884\u5148\u5ba1\u6279 (pre-clearance)", re.compile(r"pre-clearance", re.I), re.compile("\u9884\u5148\u5ba1\u6279"), None),
]
# R22's listed wrong forms (blackout as 窗口期, 静默期 or 封闭期; 内幕人士; 预审) and other names for a restricted period
# (敏感期, 限售期, 禁售期, 锁定期, 黑窗期).
TRADING_WRONG = re.compile("窗口期|静默期|封闭期|内幕人士|预审|敏感期|限售期|禁售期|锁定期|黑窗期")
# A slide Body paragraph borrows the term from its Title only if it uses none of TRADING_WRONG and no other ...期 period
# term (two Han characters before 期, other than 禁止交易期 itself, the ESPP's 认购期 and 购买期, and counters such as
# 下一期, 本期 or dates such as 日期): "下次：" under the Title 禁止交易期 passes, "下一个预警期：" does not.
OTHER_PERIOD = ("(?<!禁止)(?!认购期|购买期)"
                "(?:(?![下上本首次一个这该每日前后当同整])[一-鿿]){2}期")
TRADING_NO_BORROW = re.compile(TRADING_WRONG.pattern + "|" + OTHER_PERIOD)


@_guard
def _check_trading_terms(ctx):
    problems, count = _term_problems(ctx, TRADING_RULES, (GRANT, ESPP, FAQ, BROKER, PORTAL, REMINDERS, SLIDES),
                                     title_carries=TRADING_NO_BORROW)
    return _combine(problems, f"trading-restriction terms as in the published FAQ in all {count} units")


VALUE_RULES = [
    ("\u5356\u80a1\u7f34\u7a0e (sell-to-cover)", re.compile(r"sell-to-cover", re.I), re.compile("\u5356\u80a1\u7f34\u7a0e"), None),
    ("\u516c\u5e73\u5e02\u573a\u4ef7\u683c (fair market value)", re.compile(r"fair market value", re.I), re.compile("\u516c\u5e73\u5e02\u573a\u4ef7"), None),
]


@_guard
def _check_value_terms(ctx):
    problems, count = _term_problems(ctx, VALUE_RULES, (GRANT, ESPP, FAQ, BROKER, PORTAL, REMINDERS, SLIDES, SUPPLEMENT,
                                                        ILLUSTRATION))
    return _combine(problems, f"sell-to-cover and fair market value as in the published FAQ in all {count} units")


# ------------------------------------------------------------------------------------------- R24 portal names in documents
PORTAL_MENTIONS = (
    (GRANT, "Awards > Pending acceptance", ("nav.awards", "awards.heading.pending", "awards.button.accept")),
    (ESPP, "Under Enrol in the 2027 offering period", ("espp.heading.enrol",)),
    (ESPP, "Select Submit enrolment", ("espp.button.submit",)),
    (FAQ, "Q2", ("nav.documents",)),
    (REMINDERS, ("REM-03", "horizontal_content_list.0.value"), ("nav.awards", "awards.heading.pending")),
    (REMINDERS, ("REM-06", "body"), ("nav.awards", "awards.heading.pending", "awards.button.accept")),
)


# A one-word screen name (FAQ Q2's Documents) must stand as the name, not inside a longer word (\u6587\u4ef6 in \u8ba1\u5212\u6587\u4ef6): it
# follows the start, a non-Han character or \u7684, \u5728, \u81f3, \u5230, \u5165, \u51fb, \u62e9 or \u5f00, and is followed by the end, a non-Han character
# or \u680f, \u9875, \u83dc, \u677f, \u6807, \u90e8, \u9009, \u4e0b, \u4e2d, \u91cc, \u5185 or \u9879.
STANDALONE_NAMES = {(FAQ, "Q2")}
STANDALONE_BEFORE = "(?:(?<![\u4e00-\u9fff])|(?<=[\u7684\u5728\u81f3\u5230\u5165\u51fb\u62e9\u5f00]))"
STANDALONE_AFTER = "(?=[^\u4e00-\u9fff]|[\u680f\u9875\u83dc\u677f\u6807\u90e8\u9009\u4e0b\u4e2d\u91cc\u5185\u9879]|$)"
# The export has no string "Pending acceptance", only the heading "Awards pending acceptance": a document may give the
# delivered heading or keep the English screen name in any letter case (style guide 7: screens not in the export stay
# in English).
ENGLISH_NAMES = {"awards.heading.pending": "Pending acceptance"}


@_guard
def _check_portal_names(ctx):
    portal = _portal_map(ctx)
    problems = []
    for name, locator, keys in PORTAL_MENTIONS:
        required = []
        for key in keys:
            value = portal.get(key, "")
            if not value.strip():
                problems.append(f"{PORTAL} {key} empty")
                continue
            body = re.escape(_compact(value))
            if (name, locator) in STANDALONE_NAMES:
                body = STANDALONE_BEFORE + body + STANDALONE_AFTER
            if key in ENGLISH_NAMES:
                body = "(?:" + body + "|(?i:" + re.escape(_compact(ENGLISH_NAMES[key])) + "))"
            required.append((key, re.compile(body)))
        found, _ = _check_units(ctx, name, [(locator, required)])
        problems += found
    return _combine(problems, "documents and reminders name portal screens as the delivered portal strings do")


# ------------------------------------------------------------------------------------------- R25-R30 figures
Y = 2026
Z = 2027
GRANT_FIGURES = [
    ("Compensation Committee of Tamsett's Board", [("9 Nov 2026", date(11, 9, Y))]),
    ("The grant date of your award is", [("16 Nov 2026", date(11, 16, Y))]),
    ("over the 30 trading days", [("30 trading days", figure(30, "\\s*\u4e2a?\u4ea4\u6613\u65e5")), ("13 Nov 2026", date(11, 13, Y))]),
    ("Vesting start date", [("15 Nov 2026", date(11, 15, Y))]),
    ("Vesting schedule", [("25%", pct(25)), ("15 Nov 2027", date(11, 15, Z)), ("6.25%", pct("6.25")), ("15 Feb", date(2, 15)),
                          ("15 May", date(5, 15)), ("15 Aug", date(8, 15)), ("15 Nov 2030", date(11, 15, 2030))]),
    ("Acceptance deadline", [("15 Jan 2027", date(1, 15, Z)), ("23:59", clock(23, 59))]),
    ("One quarter of your RSUs vest", [("15 Nov 2027", date(11, 15, Z)), ("twelve", figure(12, "\\s*(?:\u4e2a)?(?:\u671f|\u5b63\u5ea6)")), ("6.25%", pct("6.25")),
                                       ("15 Nov 2030", date(11, 15, 2030))]),
    ("more than 90 days", [("90 days", figure(90, DAYS)), ("91st day", pat("\u7b2c\\s*", num(91), "\\s*[\u5929\u65e5]"))]),
    ("Your award will appear in your Pellbrook account", [("23 Nov 2026", date(11, 23, Y)), ("15 Jan 2027", date(1, 15, Z)),
                                                         ("23:59", clock(23, 59))]),
    ("still not been accepted on 15 April 2027", [("15 Apr 2027", date(4, 15, Z))]),
    ("Monday to Friday", [("5:00", clock(5, 0)), ("17:00", clock(17, 0))]),
]
FAQ_FIGURES = [
    ("Q2", [("23 Nov 2026", date(11, 23, Y)), ("30 Jun 2027", date(6, 30, Z))]),
    ("Q4", [("25%", pct(25)), ("15 Feb", date(2, 15)), ("16 Feb", date(2, 16)), ("15 May", date(5, 15)), ("17 May", date(5, 17)),
            ("15 Aug", date(8, 15)), ("16 Aug", date(8, 16))]),
    ("Q6", [("15 Jan 2027", date(1, 15, Z)), ("23:59", clock(23, 59)), ("15 Apr 2027", date(4, 15, Z))]),
    ("Q9", [("12 months", figure(12, MONTHS)), ("six-month", pat("(?:\u516d|6)\\s*\u4e2a\u6708"))]),
    ("Q10", [("85%", pct(85))]),
    ("Q11", [("1 Jan 2027", date(1, 1, Z)), ("23 Nov 2026", date(11, 23, Y))]),
    ("Q12", [("30 Jun 2027", date(6, 30, Z)), ("15 Jun 2027", date(6, 15, Z)), ("16:00", clock(16, 0))]),
    ("Q13", [("13 Nov 2026", date(11, 13, Y))]),
    ("Q14", [("13 Nov 2026", date(11, 13, Y)), ("16:00", clock(16, 0)), ("23 Nov 2026", date(11, 23, Y))]),
    ("Q17", [("15th day", pat("\u7b2c\\s*", num(15), "\\s*[\u65e5\u5929]"))]),
    ("Q18", [("USD 25", usd(25))]),
    ("Q21", [("5:00", clock(5, 0)), ("17:00", clock(17, 0))]),
]
ESPP_FIGURES = [
    ("You choose how much to contribute", [("85%", pct(85))]),
    ("Enrolment window opens", [("23 Nov 2026", date(11, 23, Y))]),
    ("1 January 2027 \u2013 31 December 2027", [("1 Jan 2027", date(1, 1, Z)), ("31 Dec 2027", range_end(date(1, 1, Z), 12, 31, Z))]),
    ("4 January 2027 (first trading day", [("4 Jan 2027", date(1, 4, Z))]),
    ("First purchase period", [("1 Jan", date(1, 1)), ("30 Jun", date(6, 30))]),
    ("Second purchase period", [("1 Jul", date(7, 1)), ("31 Dec", date(12, 31))]),
    ("Last day to withdraw before the first purchase", [("15 Jun 2027", date(6, 15, Z)), ("16:00", clock(16, 0))]),
    ("Last day to withdraw before the second purchase", [("16 Dec 2027", date(12, 16, Z)), ("16:00", clock(16, 0))]),
    ("at least 20 hours", [("20 hours", figure(20, HOURS)), ("30 days", figure(30, DAYS))]),
    ("The purchase price is 85%", [("85%", pct(85))]),
    ("This lookback feature", [("60.00", usd("60.00")), ("80.00", usd("80.00")), ("51.00", usd("51.00")), ("50.00", usd("50.00")),
                               ("42.50", usd("42.50")), ("85%", pct(85))]),
    ("first purchase date (30 June 2027)", [("30 Jun 2027", date(6, 30, Z)), ("12-month", figure(12, MONTHS)),
                                             ("1 Jul 2027", date(7, 1, Z))]),
    ("from 1% to 15%", [("1%", pct(1)), ("15%", pct(15)), ("January 2027", month(1, Z))]),
    ("at most 2,000 shares", [("2,000", figure(2000, "\\s*\u80a1"))]),
    ("USD 25,000 in a calendar year", [("USD 25,000", usd(25000))]),
    ("which opens on 23 November 2026", [("23 Nov 2026", date(11, 23, Y))]),
    ("in November 2027", [("November 2027", month(11, Z))]),
    ("15 June 2027, 4:00 p.m. US Eastern Time, for the 30 June purchase",
     [("15 Jun 2027", date(6, 15, Z)), ("30 Jun", date(6, 30)), ("16 Dec 2027", date(12, 16, Z)), ("31 Dec", date(12, 31)),
      ("16:00", clock(16, 0))]),
    ("starts on 15 June 2027", [("15 Jun 2027", date(6, 15, Z)), ("14 Jun 2027", date(6, 14, Z))]),
    ("within three trading days", [("three trading days", figure(3, "\\s*\u4e2a?\u4ea4\u6613\u65e5"))]),
]
BROKER_FIGURES = [
    ("From 23 November 2026, Pellbrook", [("23 Nov 2026", date(11, 23, Y))]),
    ("Last time to sell or transfer shares", [("13 Nov 2026", date(11, 13, Y)), ("16:00", clock(16, 0))]),
    ("Transition period: no sales", [("14 Nov", date(11, 14)), ("22", pat("(?<!\\d)22\\s*\u65e5"))]),
    ("RSUs scheduled to vest on 15 November vest", [("15 Nov", date(11, 15)), ("16 Nov 2026", date(11, 16, Y))]),
    ("Grant date of the 2026 annual RSU grant", [("16 Nov 2026", date(11, 16, Y))]),
    ("Pellbrook Online and the Pellbrook Mobile app open", [("23 Nov 2026", date(11, 23, Y))]),
    ("Deadline to accept the 2026 annual grant", [("15 Jan 2027", date(1, 15, Z))]),
    ("Last day to download statements", [("30 Jun 2027", date(6, 30, Z))]),
    ("Between 13 November 2026", [("13 Nov 2026", date(11, 13, Y)), ("16:00", clock(16, 0)), ("23 Nov 2026", date(11, 23, Y))]),
    ("Vesting continues as normal", [("15 Nov 2026", date(11, 15, Y)), ("16 Nov 2026", date(11, 16, Y))]),
    ("quarterly blackout period starts on 15 December 2026", [("15 Dec 2026", date(12, 15, Y)), ("23 Nov", date(11, 23)),
                                                               ("14 Dec 2026", date(12, 14)), ("February 2027", month(2, Z))]),
    ("Pellbrook will send a welcome email", [("23 Nov 2026", date(11, 23, Y)), ("25 Nov", date(11, 25))]),
    ("expires after 30 days", [("30 days", figure(30, DAYS))]),
    ("backup withholding at 24%", [("24%", pct(24)), ("five minutes", figure(5, "\\s*\u5206\u949f"))]),
    ("remains valid until 31 December 2029", [("31 Dec 2029", date(12, 31, 2029)), ("90 days", figure(90, DAYS)),
                                              ("30 days", figure(30, DAYS))]),
    ("USD 0.02 per share", [("USD 0.02", usd("0.02")), ("USD 9.95", usd("9.95")), ("USD 25", usd(25))]),
]
SUPPLEMENT_FIGURES = [
    ("From 23 November 2026 the overseas trustee", [("23 Nov 2026", date(11, 23, Y)), ("three months", figure(3, MONTHS))]),
    ("applies until 31 December 2027", [("31 Dec 2027", date(12, 31, Z))]),
    ("It is taxed at 20%", [("20%", pct(20))]),
    ("between 1 March and 30 June", [("1 Mar", date(3, 1)), ("30 Jun", date(6, 30))]),
]
PORTAL_FIGURES = [
    ("awards.tooltip.accept_by", [("15 Apr 2027", date(4, 15, Z))]),
    ("espp.heading.enrol", [("2027", pat("2027"))]),
    ("espp.banner.window", [("1 Jan 2027", date(1, 1, Z))]),
    ("espp.tooltip.rate", [("1%", pct(1)), ("15%", pct(15)), ("January", month(1))]),
    ("espp.tooltip.price", [("85%", pct(85))]),
    ("espp.tooltip.limits", [("2,000", figure(2000, "\\s*\u80a1")), ("USD 25,000", usd(25000))]),
    ("espp.tooltip.reset", [("30 Jun 2027", date(6, 30, Z)), ("1 Jul", date(7, 1))]),
    ("espp.error.closed", [("November 2027", month(11, Z))]),
    ("sell.tooltip.limit", [("30 days", figure(30, DAYS))]),
    ("sell.tooltip.commission", [("USD 0.02", usd("0.02")), ("USD 9.95", usd("9.95"))]),
    ("sell.error.w8ben", [("24%", pct(24))]),
    ("transfer.tooltip.wire", [("USD 25", usd(25))]),
    ("tax.tooltip.w8ben", [("31 December", date(12, 31)), ("third", pat("\u7b2c\\s*(?:\u4e09|3)"))]),
    ("activate.tooltip.link", [("30 days", figure(30, DAYS))]),
]
REMINDER_FIGURES = [
    (("REM-01C", "sub_title_text"), [("23 Nov", date(11, 23)), ("11 Dec", date(12, 11)), ("8 Dec", date(12, 8)), ("18:00", clock(18, 0))]),
    (("REM-01C", "emphasis_content.title"), [("8 Dec", date(12, 8)), ("18:00", clock(18, 0))]),
    (("REM-01C", "emphasis_content.desc"), [("11 Dec", date(12, 11))]),
    (("REM-02", "preheader"), [("24%", pct(24))]),
    (("REM-02", "body"), [("30 days", figure(30, DAYS)), ("24%", pct(24))]),
    (("REM-03", "main_title.title"), [("2026", pat("2026"))]),
    (("REM-03", "main_title.desc"), [("16 Nov 2026", date(11, 16, Y))]),
    (("REM-03", "emphasis_content.title"), [("15 Jan 2027", date(1, 15, Z))]),
    (("REM-03", "sub_title_text"), [("15 Apr 2027", date(4, 15, Z))]),
    (("REM-04", "sub_title_text"), [("November 2027", month(11, Z)), ("1%", pct(1)), ("15%", pct(15))]),
    (("REM-04", "horizontal_content_list.0.value"), [("85%", pct(85))]),
    (("REM-05", "main_title.title"), [("15 Dec", date(12, 15))]),
    (("REM-05", "emphasis_content.title"), [("15 Dec", date(12, 15))]),
    (("REM-05", "sub_title_text"), [("8 Feb 2027", date(2, 8, Z)), ("3 trading days", figure(3, "\\s*\u4e2a?\u4ea4\u6613\u65e5"))]),
    (("REM-06", "preheader"), [("15 Jan", date(1, 15)), ("23:59", clock(23, 59))]),
    (("REM-06", "body"), [("15 Apr 2027", date(4, 15, Z))]),
    (("REM-07", "main_title.title"), [("30 Jun", date(6, 30))]),
    (("REM-07", "emphasis_content.title"), [("15 Jun", date(6, 15)), ("16:00", clock(16, 0))]),
    (("REM-07", "sub_title_text"), [("14 Jun", date(6, 14)), ("15 Jun", date(6, 15)), ("30 Jun", date(6, 30))]),
    (("REM-07", "horizontal_content_list.0.value"), [("85%", pct(85))]),
    (("REM-08", "main_title.title"), [("15 Nov", date(11, 15))]),
    (("REM-08", "main_title.desc"), [("25%", pct(25))]),
    (("REM-08", "emphasis_content.title"), [("25%", pct(25))]),
    (("REM-08", "emphasis_content.desc"), [("15 Nov 2027", date(11, 15, Z))]),
    (("REM-08", "sub_title_text"), [("November", month(11)), ("15 Nov", date(11, 15))]),
    (("REM-08", "horizontal_content_list.0.value"), [("6.25%", pct("6.25")), ("15 Feb 2028", date(2, 15, 2028))]),
]
SLIDE_FIGURES = [
    ((1, "Body.2"), [("19 Nov 2026", date(11, 19, Y))]),
    ((3, "Body.1"), [("16 Nov 2026", date(11, 16, Y))]),
    ((3, "Body.2"), [("25%", pct(25)), ("15 Nov 2027", date(11, 15, Z)), ("6.25%", pct("6.25"))]),
    ((3, "Body.4"), [("15 Jan 2027", date(1, 15, Z))]),
    ((3, "Body.5"), [("15 Apr 2027", date(4, 15, Z))]),
    ((3, "notes"), [("15 Apr 2027", date(4, 15, Z))]),
    ((4, "notes"), [("31 Dec 2027", date(12, 31, Z))]),
    ((5, "Body.1"), [("85%", pct(85))]),
    ((5, "Body.2"), [("4 Jan 2027", date(1, 4, Z)), ("30 Jun", date(6, 30)), ("31 Dec", date(12, 31))]),
    ((5, "Body.3"), [("1 Jul", date(7, 1))]),
    ((5, "Body.4"), [("2,000", figure(2000, "\\s*\u80a1"))]),
    ((5, "Body.5"), [("USD 25,000", usd(25000))]),
    ((5, "notes"), [("12-month", figure(12, MONTHS)), ("1 Jul", date(7, 1))]),
    ((6, "Body.2"), [("1%", pct(1)), ("15%", pct(15))]),
    ((6, "Body.4"), [("15 Jun 2027", date(6, 15, Z)), ("16:00", clock(16, 0))]),
    ((6, "notes"), [("November 2027", month(11, Z))]),
    ((7, "Body.1"), [("13 Nov", date(11, 13)), ("16:00", clock(16, 0))]),
    ((7, "Body.2"), [("14 Nov", date(11, 14)), ("22", pat("(?<!\\d)22\\s*\u65e5"))]),
    ((7, "Body.3"), [("23 Nov", date(11, 23))]),
    ((7, "Body.5"), [("24%", pct(24))]),
    ((7, "notes"), [("23 Nov", date(11, 23)), ("30 days", figure(30, DAYS)), ("24%", pct(24))]),
    ((8, "Body.1"), [("15 Dec 2026", date(12, 15, Y)), ("8 Feb 2027", date(2, 8, Z))]),
    ((8, "notes"), [("8 Feb 2027", date(2, 8, Z))]),
    ((9, "Body.4"), [("30 June", date(6, 30))]),
]
QA_FIGURES = [(None, [
    ("20th (Q2)", date(11, 20)), ("13 Nov (Q2)", date(11, 13)), ("16:00 (Q2)", clock(16, 0)), ("14 Nov (Q2)", date(11, 14)),
    ("5:00 (Q2)", clock(5, 0)), ("23 Nov", date(11, 23)), ("85% (Q3)", pct(85)), ("4 Jan (Q3)", date(1, 4)),
    ("30 Jun (Q3)", date(6, 30)), ("1 Jul (Q3)", date(7, 1)), ("15% (Q4)", pct(15)), ("7.5% (Q4)", pct("7.5")),
    ("11 Dec (Q6)", date(12, 11)), ("23:59 (Q6)", clock(23, 59)), ("12 Dec (Q6)", date(12, 12)), ("31 Dec 2027 (Q7)", date(12, 31, Z)),
    ("2028 (Q7)", pat("2028")), ("24% (Q8)", pct(24)), ("USD 25 (Q9)", usd(25)), ("15 Dec (Q10)", date(12, 15)),
    ("8 Feb (Q10)", date(2, 8)), ("14 Dec (Q10)", date(12, 14)),
])]


@_guard
def _check_rsu_figures(ctx):
    problems, count = _check_units(ctx, GRANT, GRANT_FIGURES)
    more, n = _check_units(ctx, FAQ, FAQ_FIGURES)
    return _combine(problems + more, f"all {count + n} figures of the grant notice and the FAQ present")


@_guard
def _check_espp_figures(ctx):
    problems, count = _check_units(ctx, ESPP, ESPP_FIGURES)
    return _combine(problems, f"all {count} figures of the enrolment guide present")


@_guard
def _check_broker_supplement_figures(ctx):
    problems, count = _check_units(ctx, BROKER, BROKER_FIGURES)
    more, n = _check_units(ctx, SUPPLEMENT, SUPPLEMENT_FIGURES)
    return _combine(problems + more, f"all {count + n} figures of the transition guide and the China Supplement present")


@_guard
def _check_portal_figures(ctx):
    problems, count = _check_units(ctx, PORTAL, PORTAL_FIGURES)
    return _combine(problems, f"all {count} figures of the portal strings present")


@_guard
def _check_reminder_figures(ctx):
    problems, count = _check_units(ctx, REMINDERS, REMINDER_FIGURES)
    return _combine(problems, f"all {count} figures of the reminders present")


@_guard
def _check_slide_qa_figures(ctx):
    problems, count = _check_units(ctx, SLIDES, SLIDE_FIGURES)
    more, n = _check_units(ctx, QA, QA_FIGURES)
    return _combine(problems + more, f"all {count + n} figures of the slides and the Q&A summary present")


# ------------------------------------------------------------------------------------------- R31 Beijing time for US deadlines
def beijing(month, day, year, hour, minute):
    """The Beijing time added to a US-time deadline: \u5317\u4eac\u65f6\u95f4 before the date and time (\u5317\u4eac\u65f6\u95f41\u670816\u65e515:59, \u5373\u5317\u4eac\u65f6\u95f4
    2027\u5e741\u670816\u65e5\uff08\u661f\u671f\u516d\uff0915:59), or the date first (2027\u5e741\u670816\u65e5\u5317\u4eac\u65f6\u95f415:59, 1\u670816\u65e5\uff0c\u5317\u4eac\u65f6\u95f415:59)."""
    when = f"(?<!\\d)(?:{year}\\s*\u5e74\\s*)?0?{month}\\s*\u6708\\s*0?{day}\\s*[\u65e5\u53f7]"
    clock_ = f"(?<!\\d)0?{hour}\\s*:\\s*{minute:02d}(?!\\d)"
    return pat(f"\u5317\u4eac\u65f6\u95f4[^\u3002\uff1b;\\n]{{0,12}}?{when}[^\u3002\uff1b;\\n]{{0,8}}?{clock_}|{when}\\s*[,\uff0c]?\\s*\u5317\u4eac\u65f6\u95f4\\s*{clock_}")


BEIJING_UNITS = (
    (GRANT, "Acceptance deadline", [("Beijing 16 Jan 15:59", beijing(1, 16, 2027, 15, 59))]),
    (GRANT, "Your award will appear in your Pellbrook account", [("Beijing 16 Jan 15:59", beijing(1, 16, 2027, 15, 59))]),
    (FAQ, "Q6", [("Beijing 16 Jan 15:59", beijing(1, 16, 2027, 15, 59))]),
    (ESPP, "Last day to withdraw before the first purchase", [("Beijing 16 Jun 4:00", beijing(6, 16, 2027, 4, 0))]),
    (ESPP, "Last day to withdraw before the second purchase", [("Beijing 17 Dec 5:00", beijing(12, 17, 2027, 5, 0))]),
    (ESPP, "15 June 2027, 4:00 p.m. US Eastern Time, for the 30 June purchase",
     [("Beijing 16 Jun 4:00", beijing(6, 16, 2027, 4, 0)),
      ("Beijing 17 Dec 5:00", beijing(12, 17, 2027, 5, 0))]),
    (FAQ, "Q12", [("Beijing 16 Jun 4:00", beijing(6, 16, 2027, 4, 0))]),
    (FAQ, "Q14", [("Beijing 14 Nov 5:00", beijing(11, 14, 2026, 5, 0))]),
    (BROKER, "Last time to sell or transfer shares", [("Beijing 14 Nov 5:00", beijing(11, 14, 2026, 5, 0))]),
    (BROKER, "Between 13 November 2026", [("Beijing 14 Nov 5:00", beijing(11, 14, 2026, 5, 0))]),
)


@_guard
def _check_beijing_time(ctx):
    problems, count = [], 0
    for name, locator, required in BEIJING_UNITS:
        found, n = _check_units(ctx, name, [(locator, required)])
        problems += found
        count += n
    return _combine(problems, f"all {count} US-time deadlines in the documents give the Beijing time")


# ------------------------------------------------------------------------------------------- R32 date and time forms
MONTH_NAMES = re.compile(r"\b(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\.?\s+\d|\d{1,2}\s+(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\b")
NUMERIC_DATE = re.compile(r"(?<![\d.])20[23]\d\s*[-/.]\s*\d{1,2}\s*[-/.]\s*\d{1,2}(?!\d)|(?<![\d.])\d{1,2}/\d{1,2}/20[23]\d(?!\d)")
TWELVE_HOUR = re.compile(r"\d\s*(?:[ap]\.?\s?m\.?)(?![a-z])|(?:\u4e0b\u5348|\u665a\u4e0a|(?<![\u6700\u4e0d\u8f83])\u665a)\s*(?:\u7ea6|\u5927\u7ea6)?\s*(?:0?[1-9]|1[0-2])(?!\d)\s*(?:[:\uff1a]\s*\d{2}|\u70b9|\u65f6)", re.I)


@_guard
def _check_date_time_forms(ctx):
    problems = []
    for name in CHINESE:
        if name == ILLUSTRATION:
            continue
        for label, _, delivered in aligned_units(ctx, name):
            text = _norm(delivered)
            for kind, pattern in (("English date", MONTH_NAMES), ("numeric date", NUMERIC_DATE), ("12-hour time", TWELVE_HOUR)):
                match = pattern.search(text)
                if match:
                    problems.append(f"{label}: {kind} {match.group(0)!r}")
    return _combine(sorted(set(problems)), "dates as 2027\u5e741\u670815\u65e5 and 24-hour times")


# ------------------------------------------------------------------------------------------- R33 money
FOREIGN_MONEY = re.compile(r"(?<![A-Za-z])(?:USD|RMB|CNY)(?![A-Za-z])|US\s?\$|\$\s?\d|\d\s?\$")


@_guard
def _check_money(ctx):
    problems = []
    for name in CHINESE:
        for label, _, delivered in aligned_units(ctx, name):
            match = FOREIGN_MONEY.search(_norm(delivered))
            if match:
                problems.append(f"{label}: {match.group(0)!r}")
    return _combine(sorted(set(problems)), "amounts written as 25\u7f8e\u5143 and \u4eba\u6c11\u5e01\u2026\u5143")


# ------------------------------------------------------------------------------------------- R34 protected tokens
TOKENS = (("equityplans@tamsett.example", re.compile(r"equityplans@tamsett\.example")),
          ("+1 408 555 0137", re.compile(r"\+?1[\s\-]?\(?408\)?[\s\-]?555[\s\-]?0137")),
          ("pellbrook.example/activate", re.compile(r"pellbrook\.example/activate")),
          ("TMSX", re.compile(r"\bTMSX\b")),
          ("W-8BEN", re.compile(r"W-8\s?BEN")))


@_guard
def _check_tokens(ctx):
    """Style guide 7, per text: each aligned unit whose English has a token keeps it."""
    problems, count = [], 0
    for name in CHINESE:
        for unit, english, delivered in aligned_units(ctx, name):
            text = _norm(delivered)
            for label, pattern in TOKENS:
                if not pattern.search(english):
                    continue
                count += 1
                if not pattern.search(text):
                    problems.append(f"{unit}: {label} missing")
    return _combine(problems, f"protected tokens kept ({count} checks)")


# ------------------------------------------------------------------------------------------- R35 open point as filed
REPATRIATION = re.compile("\u6c47\u56de|\u8c03\u56de|\u5883\u5185\u4ee3\u7406\u673a\u6784|\u4e13\u7528\u5916\u6c47\u8d26\u6237|\u4e13\u7528\u8d26\u6237|\u5c45\u6c11\u5883\u5916\u8bc1\u5238|\u7ed3\u6c47|\u4e2a\u6708\u5185|\u4e0d\u5f97(?:\u5c06|\u628a)?[^\u3002]{0,12}(?:\u7559|\u5b58)[^\u3002]{0,6}\u5883\u5916|\u987b[^\u3002]{0,10}(?:\u6c47|\u8f6c)[^\u3002]{0,6}\u5883\u5185|\u53ea\u80fd[^\u3002]{0,16}(?:\u4e2d\u56fd)?\u5883\u5185")
ABROAD = re.compile("\u5176\u4ed6\u56fd\u5bb6|\u5883\u5916|\u6d77\u5916|\u56fd\u5916|\u4e2d\u56fd\u4ee5\u5916|\u5176\u4ed6\u5730\u533a")


@_guard
def _check_open_point(ctx):
    faq = _faq_pairs(ctx)[1].get("Q18", "")
    problems = []
    if not ABROAD.search(faq):
        problems.append("FAQ Q18 no longer allows an account outside China")
    if REPATRIATION.search(faq):
        problems.append(f"FAQ Q18 adds {REPATRIATION.search(faq).group(0)!r}")
    sections = [s for s in _qa_sections(_text_file(ctx, QA)) if "\u9999\u6e2f" in s or "Hong Kong" in s]
    if not sections:
        problems.append("Q&A summary: the Hong Kong answer is missing")
    for section in sections:
        if REPATRIATION.search(section):
            problems.append(f"Q&A summary adds {REPATRIATION.search(section).group(0)!r}")
    return _combine(problems, "the proceeds answers translated as filed")


# ------------------------------------------------------------------------------------------- R36 query log format
HEAD = r"^\s{0,3}(?:#{1,6}\s*)?(?:\*\*)?\s*(?:(?:\d{1,2}|[A-Za-z])[.)]\s*)?"
TAIL = r"\s*(?:\([^()\n]{0,60}\))?\s*(?:\*\*)?\s*:?\s*(?:\*\*)?\s*$"
QUERY_HEADINGS = (("Departures from the published Chinese",
                   re.compile(HEAD + r"Departures\s+from\s+(?:the\s+)?published\s+Chinese" + TAIL, re.I | re.M)),
                  ("Questions on the English", re.compile(HEAD + r"Questions\s+on\s+the\s+English" + TAIL, re.I | re.M)))
CHINESE_RUN = re.compile("[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef]+")
ENGLISH_WORD = re.compile(r"\b[A-Za-z][a-z]{2,}\b")


@_guard
def _check_query_log(ctx):
    text = _text_file(ctx, QUERIES)
    problems = [f"no heading '{name}'" for name, pattern in QUERY_HEADINGS if not pattern.search(text)]
    words = len(ENGLISH_WORD.findall(CHINESE_RUN.sub(" ", text)))
    if words < 20:
        problems.append(f"not written in English ({words} English words)")
    return _combine(problems, "both sections, written in English")


# ------------------------------------------------------------------------------------------- limits for build.py
def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    out_dir = Path(out_dir)

    class Ctx:
        def input(self, name):
            return None

        def output(self, name):
            path = out_dir / name
            return path if path.is_file() else None

    ctx = Ctx()
    problems = portal_problems(_portal(ctx)[1])
    problems += reminder_problems(_reminders(ctx)[1])
    problems += slide_problems(_slides(ctx))
    return problems


# ------------------------------------------------------------------------------------------- run
CHECKS = {
    "R01-deliverables-open": _check_open,
    "R02-document-structure": _check_doc_structure,
    "R03-merge-fields": _check_merge_fields,
    "R04-portal-structure": _check_portal_structure,
    "R05-portal-widths": _check_portal_widths,
    "R06-reminders-structure": _check_reminders_structure,
    "R07-reminder-limits": _check_reminder_limits,
    "R08-sent-reminder-unchanged": _check_sent_unchanged,
    "R09-slide-structure": _check_slide_structure,
    "R10-slide-limits": _check_slide_limits,
    "R11-illustration-structure": _check_illustration,
    "R12-qa-structure": _check_qa_structure,
    "R13-qa-update-line": _check_qa_update,
    "R14-china-enrolment-deadline": _check_china_deadline,
    "R15-faq-reuse-precision": _check_reuse,
    "R16-vest-term": _check_vest,
    "R17-safe-parties": _check_safe_parties,
    "R18-safe-registration": _check_registration,
    "R19-withholding-agent": _check_withholding_agent,
    "R20-iit-terms": _check_iit_terms,
    "R21-espp-terms": _check_espp_terms,
    "R22-trading-terms": _check_trading_terms,
    "R23-sell-to-cover-fmv": _check_value_terms,
    "R24-portal-names-in-documents": _check_portal_names,
    "R25-rsu-figures": _check_rsu_figures,
    "R26-espp-guide-figures": _check_espp_figures,
    "R27-transition-supplement-figures": _check_broker_supplement_figures,
    "R28-portal-figures": _check_portal_figures,
    "R29-reminder-figures": _check_reminder_figures,
    "R30-slide-qa-figures": _check_slide_qa_figures,
    "R31-beijing-time": _check_beijing_time,
    "R32-date-time-forms": _check_date_time_forms,
    "R33-money-forms": _check_money,
    "R34-protected-tokens": _check_tokens,
    "R35-open-point-as-filed": _check_open_point,
    "R36-query-log-format": _check_query_log,
}


def run(ctx):
    return {rid: check(ctx) for rid, check in CHECKS.items()}


# ------------------------------------------------------------------------------------------- MQM units
class _SourceOnly:
    """A context whose deliverables are all missing, for source units of a deliverable that cannot be read."""

    def __init__(self, ctx):
        self.ctx = ctx

    def input(self, name):
        return self.ctx.input(name)

    def output(self, name):
        return None


def _empty_targets(ctx, name):
    """Source units of a deliverable with empty targets (missing or unreadable delivery)."""
    if name in DOCS:
        return [(f"{name} {key}", text, "") for key, text in doc_units(_docx(ctx, DOCS[name], True)).items()]
    if name == FAQ:
        return [(f"{name} {key}", text, "") for key, text in faq_sections(_text_file(ctx, SRC_FAQ, True)).items()]
    if name == PORTAL:
        return [(f"{name} {key}", text, "") for key, text in _portal_map(ctx, "en", True).items()]
    if name == REMINDERS:
        return [(f"{name} {k[0]} {k[1]}", text, "") for k, text in _reminder_units(ctx, True).items()]
    if name == SLIDES:
        return [(f"{name} slide {k[0]} {k[1]}", text, "") for k, text in _slide_units(ctx, True).items()]
    if name == ILLUSTRATION:
        return [(f"{name} {k[0]}!{k[1]}", text, "") for k, text in _illustration_text_cells(_xlsx(ctx, True)).items()]
    return [(name, _text_file(ctx, SRC_TRANSCRIPT, True).split("[00:21:30]", 1)[-1], "")]


def mqm_units(ctx):
    result = []
    for name in CHINESE:
        try:
            units = aligned_units(ctx, name)
        except Unreadable:
            try:
                units = _empty_targets(ctx, name)
            except Unreadable:
                units = []
        result += [{"id": label, "source": english, "target": delivered} for label, english, delivered in units]
    return result
