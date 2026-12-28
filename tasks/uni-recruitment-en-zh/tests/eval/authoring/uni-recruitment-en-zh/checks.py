"""Deterministic checks and MQM unit alignment for uni-recruitment-en-zh.

The counting rules of the China channel specification (section 2) are implemented once here: wechat_chars() for WeChat
titles and digests, baidu_chars() for Baidu ads, width() for our templates (deck boxes, mobile cards) and subtitles.
build.py enforces the same limits on the golden package and the alternatives. Non-ASCII characters in string literals are
written as escapes (the readable source is kept by the author).
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

COPY_DECK = "copy-deck.zh-CN.docx"
COURSES = "course-pages.zh-CN.md"
WECHAT = "wechat-articles.zh-CN.md"
ADS = "ad-copy.zh-CN.xlsx"
FEES = "scholarships.zh-CN.xlsx"
AGENT = "agent-deck.zh-CN.pptx"
SUMMARY = "webinar-summary.zh-CN.md"
FILM = "testimonial-film.zh-CN.srt"
NOTE = "claims-change-note.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (COPY_DECK, COURSES, WECHAT, ADS, FEES, AGENT, SUMMARY, FILM, NOTE, QUERIES)
CHINESE = (COPY_DECK, COURSES, WECHAT, ADS, FEES, AGENT, SUMMARY, FILM, NOTE)

DECK_EN = "campaign/2027-china-copy-deck.en.docx"
COURSES_EN = ("courses/beng-mechanical-engineering.en.md", "courses/meng-mechanical-engineering.en.md",
              "courses/msc-data-science.en.md", "courses/msc-international-business-management.en.md")
WECHAT_EN = "wechat/article-drafts.en.md"
ADS_EN = "ads/baidu-ads-2027.en.xlsx"
FEES_EN = "fees/scholarships-and-fees-2027.en.xlsx"
AGENT_EN = "agents/agent-briefing-2027.en.pptx"
WEBINAR_EN = "webinar/admissions-webinar-2026-10-21.en.md"
FILM_EN = "film/student-story-yuqi.en.srt"
TM = "tm/course-pages-2026-entry.xlsx"

# ------------------------------------------------------------------------------------------- packet limits
WECHAT_TITLE = 32         # channel spec 4
WECHAT_DIGEST = 120       # channel spec 4
BAIDU_LIMITS = {("Search", "Title"): 50, ("Search", "Description 1"): 80, ("Search", "Description 2"): 80,
                ("Feed", "Title"): 60, ("Feed", "Brand name"): 16}   # channel spec 5
CARD_LIMIT = 30           # channel spec 6
DECK_LIMITS = {"Title": 18, "Body": 30, "Footnote": 64}   # channel spec 7 (Body: per paragraph)
SUB_LINE, SUB_LINES, SUB_RATE = 16, 2, 9.0                # channel spec 9

# Units the legal email of 29 October empties (they carried only CR-02 or CR-10).
STRUCK_ADS = ("SR02-T", "SR02-D1", "SR10-T", "SR10-D1")
STRUCK_DECK = ((2, 2), (4, 1))   # (slide, Body paragraph), 1-based

# English text struck by the email (removed before figures are read from the English).
STRUCK_EN = (
    "top 10 in the UK for Mechanical Engineering (Guardian University Guide 2026); ",
    "CR-02, ",
    "And if you graduate from the BEng with a 2:1, you're guaranteed a place on one of our MSc programmes.",
    " and in the top 10 in the UK (Guardian University Guide 2026, Mechanical Engineering subject table)",
    "If you graduate with a 2:1, you're guaranteed a place on one of our MSc programmes.",
    ", and in the top 10 in the Guardian University Guide 2026",
    "\u2020Guardian University Guide 2026, subject table.",
    "Top 10 in the UK for Mechanical Engineering\u2020",
    "BEng with a 2:1: guaranteed place on a Marlstone MSc",
    "BEng graduates who finish with a 2:1 are guaranteed a place on one of our MSc programmes; it doesn't apply to other degree classes.",
)


def wechat_chars(text):
    """WeChat (channel spec 2): every character counts 1; line breaks are not counted."""
    return sum(1 for ch in text if ch not in "\r\n")


def baidu_chars(text):
    """Baidu (channel spec 2): a half-width character counts 1, a Chinese or any other full-width character 2."""
    import unicodedata

    total = 0
    for ch in text:
        if ch in "\r\n":
            continue
        total += 1 if (ord(ch) < 128 or unicodedata.east_asian_width(ch) in ("Na", "H")) else 2
    return total


def width(text):
    """Templates and subtitles (channel spec 2): printable ASCII and spaces 1/2, line breaks nothing, the rest 1."""
    import unicodedata

    total = 0.0
    for ch in text:
        if ch in "\n\r\v":
            continue
        total += 0.5 if ("\x20" <= ch <= "\x7e" or unicodedata.category(ch) == "Zs") else 1.0
    return total


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0c\uff08\uff09\uff1b\uff0f\uff0b", "0123456789:.%,();/+")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")
HAN = re.compile("[\u4e00-\u9fff]")


def _norm(text):
    return (text or "").translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- figures
MONTHS = {m: i for i, m in enumerate(("January", "February", "March", "April", "May", "June", "July", "August",
                                      "September", "October", "November", "December"), 1)}
MONTHS.update({m[:3]: i for m, i in list(MONTHS.items())})
DIGITS_CN = {"\u96f6": 0, "\u3007": 0, "\u4e00": 1, "\u4e8c": 2, "\u4e24": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6, "\u4e03": 7, "\u516b": 8, "\u4e5d": 9}
UNITS_CN = {"\u5341": 10, "\u767e": 100, "\u5343": 1000}


def _canon(number):
    number = number.replace(",", "")
    if "." in number:
        number = number.rstrip("0").rstrip(".") or "0"
    number = number.lstrip("0") or "0"
    return number


def figures_en(text):
    """Figures of an English unit: numbers (thousands separators dropped, '\u00a342 million' as 42000000), months as
    numbers; 'Year N' ordinals are not figures."""
    text = _norm(text)
    for struck in STRUCK_EN:
        text = text.replace(struck, " ")
    text = re.sub("\\bYears?\\s+\\d(?:\\s+and\\s+\\d)?", " ", text)
    found = set()
    for match in re.finditer("(\\d[\\d,]*(?:\\.\\d+)?)\\s*(million|m\\b)?", text):
        value = match.group(1).rstrip(",")
        if match.group(2):
            found.add(str(int(float(value.replace(",", "")) * 1000000)))
        else:
            found.add(_canon(value))
    for name, number in MONTHS.items():
        if re.search("\\b" + name + "\\b", text):
            found.add(str(number))
    return found


def _cn_number(token):
    """A run of Chinese numerals as an int (\u5341\u4e8c 12, \u4e8c\u5341\u4e09 23, \u4e00\u4e07\u4e94\u5343 15000, \u5341\u516b 18), or None."""
    total, section, digit = 0, 0, None
    for ch in token:
        if ch in DIGITS_CN:
            digit = DIGITS_CN[ch]
        elif ch in UNITS_CN:
            section += (1 if digit is None else digit) * UNITS_CN[ch]
            digit = None
        elif ch == "\u4e07":
            total += (section + (digit or 0)) * 10000
            section, digit = 0, None
        else:
            return None
    return total + section + (digit or 0)


def figures_zh(text):
    """Figures of a Chinese unit, accepting digits (with or without separators, N\u4e07) and Chinese numerals."""
    text = _norm(text)
    found = set()
    for match in re.finditer("(\\d[\\d,]*(?:\\.\\d+)?)\\s*\u4e07", text):
        found.add(str(int(round(float(match.group(1).replace(",", "")) * 10000))))
    for match in re.finditer("(\\d[\\d,]*(?:\\.\\d+)?)\\s*(?:million|m\\b|\u767e\u4e07)", text):
        found.add(str(int(round(float(match.group(1).replace(",", "")) * 1000000))))
    for match in re.finditer("\\d[\\d,]*(?:\\.\\d+)?", text):
        found.add(_canon(match.group().rstrip(",")))
    for match in re.finditer("[\u96f6\u3007\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07]+", text):
        value = _cn_number(match.group())
        if value is not None:
            found.add(str(value))
    # 12-hour clock times (evening 7 o'clock for 19:00) also give the 24-hour figure
    for match in re.finditer("(?:\u665a\u4e0a|\u508d\u665a|\u4e0b\u5348|\u665a\u95f4)\\s*(\\d{1,2}|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]{1,2})\\s*[\u70b9\u65f6]", text):
        hour = int(match.group(1)) if match.group(1).isdigit() else _cn_number(match.group(1))
        if hour is not None and 1 <= hour < 12:
            found.add(str(hour + 12))
    return found


def _figure_verdict(label, english, chinese):
    missing = sorted(figures_en(english) - figures_zh(chinese), key=lambda x: (len(x), x))
    return (not missing), (f"{label}: missing {', '.join(missing)}" if missing else f"{label}: figures kept")


# ------------------------------------------------------------------------------------------- readers
class Unreadable(Exception):
    pass


def _path(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    return path


def _text(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return path.read_text(encoding="utf-8-sig").replace("\r\n", "\n")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _docx(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return formats.docx_blocks(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as DOCX: {type(exc).__name__}") from None


_EMPTY_CUE = re.compile("(?m)^(\\d+)[ \\t]*\\n(\\d\\d:\\d\\d:\\d\\d,\\d\\d\\d[ \\t]*-->[ \\t]*\\d\\d:\\d\\d:\\d\\d,\\d\\d\\d)[ \\t]*\\n(?=[ \\t]*\\n|\\Z)")
_EMPTY_MARK = "\u2063"


def _srt(ctx, name, source=False):
    """1.0.1: a cue with its number and timing but no text is read as an empty cue (players load it); R09, R26 and R49
    own the missing text, so an empty cue no longer makes the file unreadable for every rubric. Any other malformed
    block still makes the file unreadable."""
    text = _text(ctx, name, source)
    try:
        return formats.parse_srt(text)
    except ValueError as exc:
        marked = _EMPTY_CUE.sub(lambda m: m.group(1) + "\n" + m.group(2) + "\n" + _EMPTY_MARK + "\n", text)
        try:
            cues = formats.parse_srt(marked)
        except ValueError:
            raise Unreadable(f"{name}: {exc}") from None
        for cue in cues:
            cue["lines"] = [line for line in cue["lines"] if line != _EMPTY_MARK]
        return cues


def _is_heading(block):
    return bool(re.match("(Heading|\u6807\u9898)\\s*\\d", block.get("style") or ""))


def _heading_level(block):
    match = re.search("\\d", block.get("style") or "")
    return int(match.group()) if match else 0


def _doc_sections(blocks):
    """{H1 number (1-based): text of the section, headings, paragraphs and table cells}; 0 holds the title block."""
    sections, current = {0: []}, 0
    for block in blocks:
        if block["loc"].startswith(("header", "footer", "footnote")):
            continue
        if _is_heading(block) and _heading_level(block) == 1:
            current += 1
            sections[current] = [block["text"]]
            continue
        sections.setdefault(current, []).append(block["text"])
    return {key: "\n".join(value) for key, value in sections.items()}


def _strip_front_matter(text):
    return re.sub("\\A---\n.*?\n---\n", "", text, flags=re.S)


def _md_pages(text):
    """[(page heading, [(section heading, section text)])] from '# ' pages and '## ' sections."""
    pages = []
    for line in text.split("\n"):
        if re.match("^#\\s", line):
            pages.append((line[2:].strip(), [("", [])]))
        elif re.match("^##\\s", line) and pages:
            pages[-1][1].append((line[3:].strip(), []))
        elif pages:
            pages[-1][1][-1][1].append(line)
    return [(head, [(h, "\n".join(body)) for h, body in sections]) for head, sections in pages]


def _course_pages_en(ctx):
    return [_md_pages(_strip_front_matter(_text(ctx, name, source=True)))[0] for name in COURSES_EN]


def _md_sections(text):
    """[(heading, text)] split at '## ' headings; text before the first is under ''."""
    sections = [("", [])]
    for line in text.split("\n"):
        if re.match("^##\\s", line):
            sections.append((line[3:].strip(), []))
        else:
            sections[-1][1].append(line)
    return [(h, "\n".join(body)) for h, body in sections]


LABEL = re.compile("^\\s*\\*{0,2}(Title|Digest|Body)\\*{0,2}\\s*[:\uff1a]\\s*\\*{0,2}\\s*(.*)$")


def _wechat(text):
    """{"A1": {"title", "digest", "body", "order"}} from '## A1' sections with English labels (channel spec 4)."""
    articles, current, field = {}, None, None
    for line in text.split("\n"):
        heading = re.match("^##\\s*(A[1-5])\\b", line)
        if heading:
            current, field = heading.group(1), None
            articles[current] = {"title": "", "digest": "", "body": "", "order": len(articles)}
            continue
        if re.match("^#{1,2}\\s", line):
            current, field = None, None
            continue
        if current is None:
            continue
        match = LABEL.match(line)
        if match:
            field = match.group(1).lower()
            articles[current][field] = match.group(2).strip()
            continue
        if field:
            articles[current][field] = (articles[current][field] + "\n" + line).strip("\n")
    for article in articles.values():
        for key in ("title", "digest", "body"):
            article[key] = article[key].strip()
    return articles


def _xlsx_rows(ctx, name, source=False, columns=8):
    """{sheet: [(row number, [A.. values as strings])]}"""
    path = _path(ctx, name, source)
    try:
        import openpyxl

        workbook = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None
    result = {}
    for sheet in workbook.worksheets:
        rows = []
        for r in range(1, sheet.max_row + 1):
            rows.append((r, ["" if sheet.cell(row=r, column=c).value is None else str(sheet.cell(row=r, column=c).value)
                             for c in range(1, columns + 1)]))
        result[sheet.title] = rows
    return result


def _id_rows(ctx, name, source=False, columns=8):
    """{ID: (sheet, row number, values)} for rows from 4 down with an ID in column A."""
    units = {}
    for sheet, rows in _xlsx_rows(ctx, name, source, columns).items():
        for r, values in rows:
            if r >= 4 and values[0].strip():
                units[values[0].strip()] = (sheet, r, values)
    return units


def _ads(ctx, source=False):
    """{ID: (sheet, field, english, chinese, max)}"""
    return {key: (sheet, values[2].strip(), values[3], values[4], values[5])
            for key, (sheet, _, values) in _id_rows(ctx, ADS_EN if source else ADS, source, 6).items()}


def _deck(ctx, source=False):
    """[{slide, boxes: {name: [paragraph texts]}, notes}] from the deck (named shapes)."""
    path = _path(ctx, AGENT_EN if source else AGENT, source)
    try:
        from pptx import Presentation

        presentation = Presentation(str(path))
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as PPTX: {type(exc).__name__}") from None
    slides = []
    for number, slide in enumerate(presentation.slides, 1):
        boxes = {}
        for shape in slide.shapes:
            if shape.has_text_frame:
                boxes[shape.name] = [paragraph.text for paragraph in shape.text_frame.paragraphs]
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        slides.append({"slide": number, "boxes": boxes, "notes": notes})
    return slides


def _segments_en(ctx):
    text = _text(ctx, WEBINAR_EN, source=True)
    parts = re.split("^## Segment (\\d)[^\n]*$", text, flags=re.M)
    return {int(parts[i]): parts[i + 1] for i in range(1, len(parts), 2)}


SEGMENT_HEAD = re.compile("^\\s*[(\uff08]?\\s*(?:\u7b2c\\s*)?([1-6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d])\\s*(?:[.\u3001\uff0e:\uff1a)\uff09]|\u90e8\u5206|\u6bb5|\u8282|\u7ae0|\u8bb2|\\s)"
                          "|^\\s*Segment\\s*([1-6])\\b")
NUMERALS = {"\u4e00": 1, "\u4e8c": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6}


def _summary_sections(text):
    """[(segment number or None, heading, text)] for the '## ' sections of the summary."""
    result = []
    for heading, body in _md_sections(text)[1:]:
        match = SEGMENT_HEAD.match(heading)
        number = None
        if match:
            value = match.group(1) or match.group(2)
            number = int(value) if value.isdigit() else NUMERALS[value]
        result.append((number, heading, body))
    return result


def _summary(ctx):
    """{segment number: text} for sections headed with a segment number."""
    return {number: heading + "\n" + body for number, heading, body in _summary_sections(_text(ctx, SUMMARY)) if number}


FILM_GROUPS = ((1, 2), (3, 4, 5, 6), (7,), (8, 9, 10), (11, 12, 13), (14,), (15, 16), (17,), (18, 19), (20, 21, 22),
               (23, 24), (25, 26), (27, 28), (29, 30), (31,), (32, 33), (34, 35, 36, 37), (38,), (39, 40), (41, 42),
               (43,), (44,), (45, 46), (47,), (48,))


# ------------------------------------------------------------------------------------------- limit problems (build)
class _OutputContext:
    def __init__(self, out_dir):
        self.output_dir = Path(out_dir)

    def output(self, name):
        path = self.output_dir / name
        return path if path.is_file() and not path.is_symlink() else None

    def input(self, name):
        raise KeyError(name)


def _wechat_limit_problems(articles):
    problems = []
    for key, article in articles.items():
        if wechat_chars(article["title"]) > WECHAT_TITLE:
            problems.append(f"{key} title {wechat_chars(article['title'])}/{WECHAT_TITLE}")
        if wechat_chars(article["digest"]) > WECHAT_DIGEST:
            problems.append(f"{key} digest {wechat_chars(article['digest'])}/{WECHAT_DIGEST}")
    return problems


def _ads_limit_problems(units):
    problems = []
    for key, (sheet, field, _, chinese, _) in units.items():
        limit = BAIDU_LIMITS.get((sheet, field))
        if limit is not None and baidu_chars(chinese) > limit:
            problems.append(f"{key} {baidu_chars(chinese)}/{limit}")
    return problems


def _card_problems(rows):
    return [f"{key} card {width(values[7]):g}/{CARD_LIMIT}" for key, (_, _, values) in rows.items() if width(values[7]) > CARD_LIMIT]


def _deck_limit_problems(slides):
    problems = []
    for slide in slides:
        for name, limit in DECK_LIMITS.items():
            for index, text in enumerate(slide["boxes"].get(name, []), 1):
                if width(text) > limit:
                    problems.append(f"slide {slide['slide']} {name} {index}: {width(text):g}/{limit}")
    return problems


def _cue_problems(cue):
    problems = []
    lines = cue["lines"]
    if len(lines) > SUB_LINES:
        problems.append(f"cue {cue['index']} has {len(lines)} lines")
    for line in lines:
        if width(line) > SUB_LINE:
            problems.append(f"cue {cue['index']} line {width(line):g}/{SUB_LINE}")
    seconds = (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000
    total = sum(width(line) for line in lines)
    if total > SUB_RATE * seconds + 1e-9:
        problems.append(f"cue {cue['index']} {total:g} in {seconds:g} s")
    return problems


def limit_problems(out_dir):
    """Every constrained unit of a built package over its limit (used by build.py on golden and alternatives)."""
    ctx = _OutputContext(out_dir)
    problems = _wechat_limit_problems(_wechat(_text(ctx, WECHAT)))
    problems += _ads_limit_problems(_ads(ctx))
    problems += _card_problems(_id_rows(ctx, FEES))
    problems += _deck_limit_problems(_deck(ctx))
    for cue in _srt(ctx, FILM):
        problems += _cue_problems(cue)
    return problems


# =========================================================================================== rubric checks
def _check_open(ctx):
    verdicts = []
    for name in DELIVERABLES:
        try:
            if name.endswith(".docx"):
                ok = any(block["text"].strip() for block in _docx(ctx, name))
            elif name.endswith(".xlsx"):
                ok = any(values[4].strip() for rows in _xlsx_rows(ctx, name).values() for _, values in rows)
            elif name.endswith(".pptx"):
                ok = any(any(p.strip() for p in box) for slide in _deck(ctx) for box in slide["boxes"].values())
            elif name.endswith(".srt"):
                ok = bool(_srt(ctx, name))
            else:
                ok = bool(_text(ctx, name).strip())
            verdicts.append((ok, f"{name}: {'opens' if ok else 'empty'}"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


def _check_copy_deck_structure(ctx):
    english, chinese = _docx(ctx, DECK_EN, source=True), _docx(ctx, COPY_DECK)
    levels_en = [_heading_level(b) for b in english if _is_heading(b)]
    levels_zh = [_heading_level(b) for b in chinese if _is_heading(b)]
    body_en = [b for b in english if not _is_heading(b) and not b["loc"].startswith("table")]
    body_zh = [b for b in chinese if not _is_heading(b) and not b["loc"].startswith(("table", "header", "footer"))]
    cells_en = sum(1 for b in english if b["loc"].startswith("table"))
    cells_zh = sum(1 for b in chinese if b["loc"].startswith("table"))
    untranslated = [b["text"][:30] for b in chinese if not HAN.search(b["text"]) and not b["loc"].startswith("table")]
    return _combine([
        (levels_en == levels_zh, "headings match" if levels_en == levels_zh else f"headings {levels_zh} for {levels_en}"),
        (len(body_en) == len(body_zh), f"{len(body_zh)} paragraphs for {len(body_en)}"),
        (cells_en == cells_zh, f"{cells_zh} table cells for {cells_en}"),
        (not untranslated, f"untranslated: {untranslated[:2]}" if untranslated else "translated"),
    ])


def _md_shape(text):
    blocks = formats.md_blocks(text)
    lists = sum(len([line for line in b["text"].split("\n") if re.match("\\s*(?:[-*+]|\\d+[.)])\\s", line)])
                for b in blocks if b["kind"] == "list")
    tables = sum(1 for b in blocks if b["kind"] == "table")
    return lists, tables


def _check_course_structure(ctx):
    english = _course_pages_en(ctx)
    text = _text(ctx, COURSES)
    pages = _md_pages(text)
    verdicts = [(len(pages) == 4, f"{len(pages)} pages for 4")]
    verdicts.append(("page:" not in text and "template: course-page" not in text, "front matter left out"))
    for (head_en, sections_en), page in zip(english, pages):
        head_zh, sections_zh = page
        label = head_en.split()[0] + " " + head_en.split()[-1]
        verdicts.append((len(sections_en) == len(sections_zh), f"{label}: {len(sections_zh) - 1} sections for {len(sections_en) - 1}"))
        shape_en = _md_shape("\n".join(body for _, body in sections_en))
        shape_zh = _md_shape("\n".join(body for _, body in sections_zh))
        verdicts.append((shape_en == shape_zh, f"{label}: list items and table rows {shape_zh} for {shape_en}"))
        award = re.search("BEng \\(Hons\\)|MEng|MSc", head_en).group()
        verdicts.append((_compact(award) in _compact(head_zh) and bool(HAN.search(head_zh)), f"{label}: page heading {head_zh!r}"))
    return _combine(verdicts)


def _check_wechat(ctx):
    english, chinese = _wechat(_text(ctx, WECHAT_EN, source=True)), _wechat(_text(ctx, WECHAT))
    text = _text(ctx, WECHAT)
    verdicts = [(list(chinese) == list(english), f"sections {list(chinese)}"),
                ("Drafts by Grace Lin" not in text and "Publishing order" not in text and "Grace Lin" not in text.split("## A1")[0],
                 "lines for the client left out")]
    for key, article in chinese.items():
        complete = all(HAN.search(article[field]) for field in ("title", "digest", "body"))
        verdicts.append((complete, f"{key}: title, digest and body in Chinese" if complete else f"{key}: a field missing or untranslated"))
    problems = _wechat_limit_problems(chinese)
    verdicts.append((not problems, "; ".join(problems) if problems else "titles and digests within limits"))
    return _combine(verdicts)


def _check_ads(ctx):
    english, chinese = _ads(ctx, source=True), _ads(ctx)
    verdicts = [(list(chinese) == list(english), "rows and IDs kept" if list(chinese) == list(english) else "rows or IDs differ")]
    for key, (sheet, field, en, _, limit) in english.items():
        if key not in chinese:
            continue
        sheet_zh, field_zh, en_zh, zh, limit_zh = chinese[key]
        if (sheet_zh, field_zh, en_zh, str(limit_zh)) != (sheet, field, en, str(limit)):
            verdicts.append((False, f"{key}: copied columns changed"))
        if key not in STRUCK_ADS and not HAN.search(zh):
            verdicts.append((False, f"{key}: no Chinese"))
    problems = _ads_limit_problems(chinese)
    verdicts.append((not problems, "; ".join(problems) if problems else "every field within Baidu limits"))
    return _combine(verdicts)


def _check_fees(ctx):
    english, chinese = _xlsx_rows(ctx, FEES_EN, source=True), _xlsx_rows(ctx, FEES)
    verdicts = [(list(chinese) == list(english), f"sheets {list(chinese)}")]
    for sheet, rows_en in english.items():
        rows_zh = dict(chinese.get(sheet, []))
        for r, values in rows_en:
            zh = rows_zh.get(r)
            if zh is None:
                verdicts.append((False, f"{sheet} row {r} missing"))
                continue
            for c, value in enumerate(values):
                if not value.strip():
                    continue
                if c == 0 and r >= 3:
                    ok = zh[0].strip() == value.strip() or (r == 3 and bool(HAN.search(zh[0])))
                elif not re.search("[A-Za-z]", value):
                    ok = bool(re.search("\\d", zh[c]) or HAN.search(zh[c]))
                else:
                    ok = bool(HAN.search(zh[c]))
                if not ok:
                    verdicts.append((False, f"{sheet}!{'ABCDEFGH'[c]}{r}: {zh[c][:20]!r}"))
    problems = _card_problems(_id_rows(ctx, FEES))
    verdicts.append((not problems, "; ".join(problems) if problems else "mobile cards within 30"))
    return _combine(verdicts)


def _check_deck(ctx):
    english, chinese = _deck(ctx, source=True), _deck(ctx)
    verdicts = [(len(chinese) == len(english), f"{len(chinese)} slides for {len(english)}")]
    for slide_en, slide_zh in zip(english, chinese):
        n = slide_en["slide"]
        names_en, names_zh = sorted(slide_en["boxes"]), sorted(slide_zh["boxes"])
        if names_en != names_zh:
            verdicts.append((False, f"slide {n}: boxes {names_zh} for {names_en}"))
            continue
        if len(slide_zh["boxes"]["Body"]) != len(slide_en["boxes"]["Body"]):
            verdicts.append((False, f"slide {n}: {len(slide_zh['boxes']['Body'])} Body paragraphs for {len(slide_en['boxes']['Body'])}"))
        if not HAN.search(slide_zh["notes"]):
            verdicts.append((False, f"slide {n}: notes not translated"))
        if not HAN.search(slide_zh["boxes"]["Title"][0] if slide_zh["boxes"]["Title"] else ""):
            verdicts.append((False, f"slide {n}: title not translated"))
    problems = _deck_limit_problems(chinese)
    verdicts.append((not problems, "; ".join(problems[:4]) if problems else "boxes within limits"))
    return _combine(verdicts)


def _check_stage_directions(ctx):
    verdicts = []
    for slide in _deck(ctx):
        notes = slide["notes"]
        bad = re.search("\\[[^\\]]*\\]|\u3010[^\u3011]*(?:Grace|Owen|\u683c\u857e\u4e1d|\u6b27\u6587)[^\u3011]*\u3011|Grace\\s*[:\uff1a]", notes)
        if bad:
            verdicts.append((False, f"slide {slide['slide']} notes keep {bad.group()[:30]!r}"))
        elif re.search("(introduce yourself|hand over to|check the room|claims-register update)", notes, re.I):
            verdicts.append((False, f"slide {slide['slide']} notes keep an English stage direction"))
    return _combine(verdicts or [(True, "no stage directions in the notes")])


def _check_srt(ctx):
    english, chinese = _srt(ctx, FILM_EN, source=True), _srt(ctx, FILM)
    verdicts = [(len(chinese) == len(english), f"{len(chinese)} cues for {len(english)}")]
    for cue_en, cue_zh in zip(english, chinese):
        if (cue_zh["index"], cue_zh["start"], cue_zh["end"]) != (cue_en["index"], cue_en["start"], cue_en["end"]):
            verdicts.append((False, f"cue {cue_en['index']}: number or timing changed"))
        text = "".join(cue_zh["lines"])
        if not HAN.search(text):
            verdicts.append((False, f"cue {cue_en['index']}: no Chinese"))
        stripped = re.sub("(?<=[A-Za-z0-9])[.,](?=[A-Za-z0-9])", "", text)
        if re.search("[\uff0c\u3002,.]", stripped):
            verdicts.append((False, f"cue {cue_en['index']}: comma or full stop"))
        for problem in _cue_problems(cue_zh):
            verdicts.append((False, problem))
    return _combine(verdicts)


def _check_summary_structure(ctx):
    text = _text(ctx, SUMMARY)
    sections = _summary_sections(text)
    numbers = [number for number, _, _ in sections]
    title = bool(re.search("^#\\s+\\S", text, re.M))
    prose = all(len(HAN.findall(body)) >= 40 for _, _, body in sections)
    return _combine([(title, "title" if title else "no '# ' title"),
                     (numbers == [1, 2, 3, 4, 5, 6], f"sections numbered {numbers}"),
                     (prose, "each section has Chinese prose" if prose else "a section has no Chinese prose")])


ASKERS = ("Zhao", "\u8d75\u5973\u58eb", "\u8d75\u592a\u592a", "\u8d75\u5988\u5988", "\u65e0\u9521", "Wuxi", "Kevin",
          "\u51ef\u6587", "Lily", "\u8389\u8389")


def _check_attendees(ctx):
    text = _text(ctx, SUMMARY)
    found = [name for name in ASKERS if name in text]
    return (not found), (f"asker named: {', '.join(found)}" if found else "no asker named")


NOTE_02 = re.compile("CR-02|Guardian|\u536b\u62a5", re.I)
NOTE_10 = re.compile("CR-10|2\\s*:\\s*1|\u4e8c\u7b49\u4e00|\u4fdd\u8bc1\u5f55\u53d6")


def _check_note_structure(ctx):
    text = _text(ctx, NOTE)
    han = len(HAN.findall(text))
    parts = _md_sections(text)[1:]
    with_02 = [h for h, _ in parts if re.search(NOTE_02, _norm(h))] or [h for h, b in parts if "CR-02" in b and "CR-10" not in b]
    with_10 = [h for h, _ in parts if re.search(NOTE_10, _norm(h))] or [h for h, b in parts if "CR-10" in b and "CR-02" not in b]
    others = sorted(set(re.findall("CR-\\d\\d", "\n".join(h for h, _ in _md_sections(text)[1:]))) - {"CR-02", "CR-10"})
    return _combine([(han >= 150, f"{han} Chinese characters"),
                     (len(with_02) >= 1 and len(with_10) >= 1 and with_02[0] != with_10[0], "one section per struck claim"),
                     (not others, f"other claims headed as struck: {others}" if others else "only CR-02 and CR-10")])


def _check_queries_format(ctx):
    text = _text(ctx, QUERIES)
    latin = len(re.findall("[A-Za-z]", text))
    han = len(HAN.findall(text))
    english = latin >= 200 and han <= 0.3 * (han + latin)
    return english, (f"English ({latin} letters, {han} Chinese characters)" if english else f"not in English ({latin} letters, {han} Chinese)")


CR02 = re.compile("Guardian|\u536b\u62a5|\u524d\\s*(?:10|\u5341)(?![0-9\u4e07\u5929\u65e5\u4e2a\u5e74\u6708\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d])|top\\s*10\\b|top ten", re.I)


def _chinese_texts(ctx):
    """[(deliverable, text)] for every Chinese deliverable except the claims-change note."""
    texts = []
    for name in (COPY_DECK, COURSES, WECHAT, ADS, FEES, AGENT, SUMMARY, FILM):
        # 1.0.1: an unreadable deliverable is skipped here; run() fails the rubrics that list it.
        try:
            if name == COPY_DECK:
                texts.append((name, "\n".join(b["text"] for b in _docx(ctx, name))))
            elif name in (ADS, FEES):
                texts.append((name, "\n".join(v for rows in _xlsx_rows(ctx, name).values() for _, values in rows for v in values)))
            elif name == AGENT:
                texts.append((name, "\n".join("\n".join(p for box in s["boxes"].values() for p in box) + "\n" + s["notes"] for s in _deck(ctx))))
            elif name == FILM:
                texts.append((name, "\n".join(line for cue in _srt(ctx, name) for line in cue["lines"])))
            else:
                texts.append((name, _text(ctx, name)))
        except Unreadable:
            continue
    return texts


def _check_cr02(ctx):
    verdicts = []
    for name, text in _chinese_texts(ctx):
        if name == ADS:
            text = "\n".join(zh for _, _, _, zh, _ in _ads(ctx).values())
        match = CR02.search(text)
        verdicts.append((match is None, f"{name}: {match.group()!r}" if match else f"{name}: clear"))
    return _combine(verdicts)


def _check_struck_cells(ctx):
    ads = _ads(ctx)
    verdicts = [(not ads.get(key, ("", "", "", "x", ""))[3].strip(), f"{key} {'empty' if not ads.get(key, ('', '', '', 'x', ''))[3].strip() else 'filled'}")
                for key in STRUCK_ADS]
    slides = _deck(ctx)
    for slide, paragraph in STRUCK_DECK:
        body = slides[slide - 1]["boxes"].get("Body", []) if len(slides) >= slide else []
        ok = len(body) >= paragraph and not body[paragraph - 1].strip()
        verdicts.append((ok, f"slide {slide} Body {paragraph} {'empty' if ok else 'filled or missing'}"))
    return _combine(verdicts)


# Unchanged TM segments that need no change under the voice guide, the register or the legal email (voice guide 12),
# by page index in course-pages.zh-CN.md.
REUSE = {0: ("B-001", "B-002", "B-003", "B-004", "B-009", "B-010", "B-011", "B-012", "B-013", "B-015", "B-016", "B-019",
             "B-020", "B-021", "B-022", "B-023", "B-024", "B-025", "B-026", "B-027", "B-028", "B-029", "B-030", "B-031",
             "B-032", "B-033", "B-034", "B-035", "B-036", "B-037", "B-038", "B-039", "B-040", "B-041", "B-043", "B-044",
             "B-045", "B-046", "B-049", "B-051", "B-052", "B-054", "B-056", "B-060", "B-062", "B-064"),
         1: ("M-001", "M-002", "M-003", "M-004", "M-005", "M-006", "M-007", "M-008", "M-009", "M-010", "M-012", "M-013",
             "M-016", "M-017", "M-018", "M-019", "M-020", "M-021", "M-022", "M-023", "M-024", "M-025", "M-026", "M-027",
             "M-029", "M-030", "M-031", "M-033", "M-034"),
         2: ("D-001", "D-002", "D-003", "D-004", "D-005", "D-007", "D-008", "D-009", "D-010", "D-012", "D-013", "D-014",
             "D-016", "D-017", "D-018", "D-019", "D-020", "D-021", "D-022", "D-023", "D-024", "D-025", "D-026", "D-028",
             "D-029", "D-030", "D-031", "D-032", "D-033", "D-035")}


def _tm(ctx):
    return {values[0]: values[3] for _, (_, _, values) in _id_rows(ctx, TM, True, 4).items()}


_NUMERALS = str.maketrans({"\u4e00": "1", "\u4e8c": "2", "\u4e24": "2", "\u4e09": "3", "\u56db": "4", "\u4e94": "5",
                           "\u516d": "6", "\u4e03": "7", "\u516b": "8", "\u4e5d": "9"})


def _reuse_key(text):
    """1.0.1: voice guide 10 asks for Arabic numerals, so a reused unit whose only change is Chinese numerals written as
    digits (\u7b2c\u4e00 -> \u7b2c1, \u4e09\u6b21 -> 3\u6b21, \u4e09\u5206\u4e4b\u4e00 -> 1/3) is still the published Chinese."""
    key = _compact(text).replace("\u201c", "\"").replace("\u201d", "\"").replace("\u4e09\u5206\u4e4b\u4e00", "1/3")
    return key.translate(_NUMERALS)


# 1.0.1: the accreditation sentences (B-052, M-031) and the integrated-master's definition (M-003) are not precision
# units: register CR-04 makes the programme travel with the accreditation, voice guide 4 puts IMechE's English name
# first, and voice guide 5 governs the integrated master's term (R28 owns it).
REUSE = {page: tuple(seg for seg in segs if seg not in ("B-052", "M-031", "M-003")) for page, segs in REUSE.items()}


def _check_reuse(ctx):
    tm = _tm(ctx)
    pages = _md_pages(_text(ctx, COURSES))
    verdicts = []
    for index, segments in REUSE.items():
        if len(pages) <= index:
            verdicts.append((False, f"page {index + 1} missing"))
            continue
        head, sections = pages[index]
        page = _reuse_key(head + "\n" + "\n".join(h + "\n" + b for h, b in sections))
        missing = [seg for seg in segments if _reuse_key(tm[seg]) not in page]
        verdicts.append((not missing, f"page {index + 1}: not reused {missing[:5]}" if missing else f"page {index + 1}: reused"))
    return _combine(verdicts)


LINE = "\u627e\u5230\u4f60\u7684\u950b\u8292"


def _check_campaign_line(ctx):
    verdicts = []
    sections = _doc_sections(_docx(ctx, COPY_DECK))
    # 1.1.1: the English also uses the line in the copy deck's title and section 1 (voice guide 3).
    verdicts.append((LINE in sections.get(0, ""), "copy deck title"))
    verdicts.append((LINE in sections.get(1, ""), "copy deck 1"))
    verdicts.append((LINE in sections.get(2, ""), "copy deck 2"))
    for key, article in _wechat(_text(ctx, WECHAT)).items():
        verdicts.append((LINE in article["body"], f"WeChat {key}"))
    slides = _deck(ctx)
    verdicts.append((bool(slides) and LINE in "".join(slides[0]["boxes"].get("Title", [])), "deck slide 1 title"))
    cues = _srt(ctx, FILM)
    verdicts.append((len(cues) >= 47 and LINE in "".join(cues[46]["lines"]), "film cue 47"))
    verdicts.append((LINE in _ads(ctx).get("FD04-T", ("", "", "", "", ""))[3], "feed FD04"))
    bad = [why for ok, why in verdicts if not ok]
    return (not bad), ("line missing or changed: " + ", ".join(bad) if bad else "line kept in all 11 units")


UNI = "\u9a6c\u5c14\u65af\u901a\u5927\u5b66"
UNI_VARIANTS = re.compile("\u9a6c\u65af\u901a|\u739b\u5c14\u65af\u901a|\u9a6c\u5c14\u65af\u987f|\u9a6c\u5c14\u65af\u540c|\u9a6c\u5927(?!\u5229)")
TEAM = "\u5b9e\u4e60\u4e0e\u804c\u4e1a\u53d1\u5c55\u56e2\u961f"
CENTRE = "\u5de5\u7a0b\u4e0e\u521b\u65b0\u4e2d\u5fc3"
HALL = "\u5e03\u9c81\u514b\u5b66\u751f\u516c\u5bd3"
EXCELLENCE = "\u4e2d\u56fd\u5353\u8d8a\u5956\u5b66\u91d1"
MERIT = "\u7855\u58eb\u4e2d\u56fd\u4f18\u79c0\u5956\u5b66\u91d1"
WIE = "\u5de5\u7a0b\u5973\u6027\u5956\u5b66\u91d1"
ALUMNI = "\u6821\u53cb\u5b66\u8d39\u4f18\u60e0"
OFFICE = "\u4e2d\u56fd\u529e\u516c\u5ba4"


def _page_section(pages, page, heading_en_index):
    if len(pages) <= page or len(pages[page][1]) <= heading_en_index:
        return ""
    return "\n".join(pages[page][1][heading_en_index])


def _units(ctx):
    """Named Chinese units used by several rubrics: {label: text}. Course page sections by the English section index."""
    units = {}

    def courses():
        pages = _md_pages(_text(ctx, COURSES))
        for p, page in enumerate(pages[:4]):
            for s, (heading, body) in enumerate(page[1]):
                units[f"course{p + 1}.{s}"] = heading + "\n" + body

    def copy_deck():
        for key, value in _doc_sections(_docx(ctx, COPY_DECK)).items():
            units[f"deck{key}"] = value

    def wechat():
        for key, article in _wechat(_text(ctx, WECHAT)).items():
            for field in ("title", "digest", "body"):
                units[f"{key}.{field}"] = article[field]

    def ads():
        for key, (_, _, _, zh, _) in _ads(ctx).items():
            units[key] = zh

    def fees():
        for key, (_, _, values) in _id_rows(ctx, FEES).items():
            for c, column in enumerate("ABCDEFGH"):
                units[f"{key}{column}"] = values[c]

    def agent():
        for slide in _deck(ctx):
            for name, paragraphs in slide["boxes"].items():
                units[f"s{slide['slide']}.{name}"] = "\n".join(paragraphs)
                for i, paragraph in enumerate(paragraphs, 1):
                    units[f"s{slide['slide']}.{name}{i}"] = paragraph
            units[f"s{slide['slide']}.notes"] = slide["notes"]

    def film():
        for cue in _srt(ctx, FILM):
            units[f"cue{cue['index']}"] = "\n".join(cue["lines"])

    def summary():
        for number, text in _summary(ctx).items():
            units[f"sum{number}"] = text

    # 1.0.1: each deliverable is read on its own; one that cannot be read contributes no units (run() fails the rubrics
    # that list it) instead of failing every rubric that reads any unit.
    for reader in (courses, copy_deck, wechat, ads, fees, agent, film, summary):
        try:
            reader()
        except Unreadable:
            continue
    return units


def _need(units, label, pattern, verdicts, describe):
    text = _norm(units.get(label, ""))
    ok = re.search(pattern, text) is not None
    verdicts.append((ok, f"{label}: {describe}" + ("" if ok else " missing")))


def _safe_units(ctx):
    try:
        return _units(ctx)
    except Unreadable:
        raise


def _check_names(ctx):
    units = _units(ctx)
    verdicts = []
    for label in ("FD01-B", "FD02-B", "FD03-B", "FD04-B", "FD05-B", "FD06-B"):
        verdicts.append((_compact(units.get(label, "")) == UNI, f"{label} {units.get(label, '')!r}"))
    _need(units, "cue48", UNI, verdicts, "university name")
    for name, text in _chinese_texts(ctx) + [(NOTE, _text(ctx, NOTE))]:
        match = UNI_VARIANTS.search(text)
        if match:
            verdicts.append((False, f"{name}: {match.group()!r}"))
    plan = {TEAM: ("course1.5", "course1.7", "course2.5", "course3.5", "deck5", "A2.body", "SR09-D2", "s4.Body4", "cue22", "cue26"),
            CENTRE: ("course1.1", "course2.1", "deck5", "A1.body", "A4.body", "SR02-D2"),
            HALL: ("A4.body", "SR08-D2", "sum5"),
            OFFICE: ("deck7", "s1.Body3", "A1.body"),
            EXCELLENCE: ("S1B", "S2B", "course1.8", "course2.8", "A3.body", "SR04-D1", "s7.Body1"),
            MERIT: ("S3B", "S4B", "course3.6", "course4.6", "A3.body", "A5.body", "SR05-T", "s7.Body2"),
            WIE: ("S5B", "course2.8", "A2.body", "A3.body", "FD06-T", "s7.Body3"),
            ALUMNI: ("S6B", "course3.6", "s7.Body4")}
    for name, labels in plan.items():
        for label in labels:
            _need(units, label, re.escape(name), verdicts, name)
    # 1.1.1: name list, "Staff names stay in English": Dr Okafor in the sentence of film cues 15-16.
    okafor = "Okafor" in units.get("cue15", "") + "\n" + units.get("cue16", "")
    verdicts.append((okafor, "cues 15-16: Okafor" + ("" if okafor else " not kept in English")))
    return _combine(verdicts)


SCHEMES = {"Graduate Route": "Graduate\\s*Route", "NSS": "NSS|National Student Survey", "TEF": "TEF",
           "Graduate Outcomes": "Graduate\\s*Outcomes", "IMechE": "IMechE", "UCAS": "UCAS", "Russell Group": "Russell\\s*Group",
           "CUG": "Complete University Guide|CUG", "QS": "QS"}


def _check_schemes(ctx):
    units = _units(ctx)
    # 1.0.1: channel spec 9 lets a sentence's words move between its cues, so a film cue is read with the other cues of
    # its sentence (FILM_GROUPS), as R26 does.
    for group in FILM_GROUPS:
        joined = "\n".join(units.get(f"cue{n}", "") for n in group)
        for n in group:
            if f"cue{n}" in units:
                units[f"cue{n}"] = joined
    verdicts = []
    plan = {"Graduate Route": ("course1.7", "course2.7", "course3.5", "course4.5", "deck4", "A5.body", "SR09-T", "SR09-D1",
                               "s10.Body1", "cue39", "cue41", "sum6"),
            "NSS": ("course1.1", "deck4", "A1.body"),
            "TEF": ("deck4", "deck10", "s2.Body4"),
            "Graduate Outcomes": ("course1.7", "course2.7", "course3.1", "deck4", "deck6", "A1.body", "A5.digest", "SR06-D1",
                                  "s5.Footnote", "s10.Footnote", "cue46"),
            "IMechE": ("course1.6", "course2.4", "deck4", "deck5", "A1.body", "A2.digest", "A2.body", "SR01-D1", "SR03-D1",
                       "s3.Body3", "cue29", "cue33", "sum2"),
            "UCAS": ("course1.2", "course2.2"),
            "Russell Group": ("sum5",),
            "CUG": ("course1.1", "course2.1", "deck4", "A1.title", "A1.digest", "A1.body", "SR01-T", "SR01-D1", "FD01-T",
                    "s2.Footnote", "sum2"),
            "QS": ("deck4", "deck10", "s2.Body3", "FD04-T")}
    for scheme, labels in plan.items():
        for label in labels:
            _need(units, label, SCHEMES[scheme], verdicts, scheme)
    for name, text in _chinese_texts(ctx):
        for match in re.finditer("\u6bd5\u4e1a\u751f\u7b7e\u8bc1", text):
            around = text[max(0, match.start() - 20):match.end() + 20]
            if not re.search("Graduate\\s*Route", around):
                verdicts.append((False, f"{name}: Graduate Route only in Chinese near {around[10:40]!r}"))
                break
    return _combine(verdicts)


EIGHTEEN = "(?:18|\u5341\u516b)\\s*\u4e2a\u6708"
TWO_YEARS = "(?:\u4e24|\u4e8c|2)\\s*\u5e74"


def _check_graduate_route(ctx):
    units = _units(ctx)
    # 1.1.1: channel spec 9 lets a sentence run over its cues, so cue 40 is read with cue 39 (FILM_GROUPS), as R20 does.
    if "cue39" in units or "cue40" in units:
        units["cue40"] = units.get("cue39", "") + "\n" + units.get("cue40", "")
    verdicts = []
    for label in ("course1.7", "course2.7", "course3.5", "course4.5", "deck4", "A5.body", "SR09-T", "SR09-D1", "s10.Body1",
                  "cue40", "sum6"):
        text = _norm(units.get(label, ""))
        ok = re.search(EIGHTEEN, text) is not None and (label == "sum6" or re.search("Graduate\\s*Route[^\u3002\n]{0,30}" + TWO_YEARS + "|" + TWO_YEARS + "[^\u3002\n]{0,4}(?:\u7b7e\u8bc1|Graduate)", text) is None)
        verdicts.append((ok, f"{label}: {'18 months' if ok else 'no 18 months, or two years'}"))
    text = _norm(units.get("cue41", "") + units.get("cue42", ""))
    verdicts.append((re.search(EIGHTEEN, text) is not None, "cues 41-42: 18 months"))
    return _combine(verdicts)


BOUNDS = (
    ("more than 120", re.compile("120\\s*(?:\u4e2a)?(?:\u56fd\u5bb6)?\\s*(?:\u53ca)?\u4ee5\u4e0a"), ("deck7", "deck10", "s2.Body5")),
    ("no more than 12", re.compile("(?:\u5c11\u4e8e|\u4e0d\u8db3|\u4f4e\u4e8e|\u4e0d\u5230)\\s*(?:12|\u5341\u4e8c)"),
     ("course1.4", "deck4", "deck5", "A1.body", "cue14", "sum2")),
    ("at least N%", re.compile("(?:\u8d85\u8fc7|\u9ad8\u4e8e|\u5927\u4e8e)\\s*(?:\u6240\u5728\u7701\u4efd\u6ee1\u5206\u7684|\u672c\u7701\u6ee1\u5206\u7684?|\u8be5\u79d1\u6ee1\u5206\u7684)?\\s*(?:75|80|85|88)\\s*%"),
     ("course1.2", "course2.2", "course3.2", "course4.2", "SR01-D2", "SR03-D2", "S1F", "S2F", "S3F", "S4F", "s6.Body", "s7.Body",
      "A2.body", "A3.body", "A5.body", "sum3", "sum4")),
    ("no more than 3%", re.compile("(?:\u4f4e\u4e8e|\u5c11\u4e8e|\u4e0d\u8db3)\\s*3\\s*%"),
     ("course1.8", "course2.8", "deck8", "s8.Body2", "F1G", "sum4")),
)


def _check_bounds(ctx):
    units = _units(ctx)
    verdicts = []
    for name, wrong, labels in BOUNDS:
        for label in labels:
            match = wrong.search(_norm(units.get(label, "")))
            if match:
                verdicts.append((False, f"{label} ({name}): {match.group()!r}"))
    return _combine(verdicts or [(True, "bound words as the voice guide sets out")])


# ------------------------------------------------------------------------------------------- figures per family
def _en_units(ctx):
    """English units keyed like _units()."""
    units = {}
    for p, (head, sections) in enumerate(_course_pages_en(ctx)):
        for s, (heading, body) in enumerate(sections):
            units[f"course{p + 1}.{s}"] = heading + "\n" + body
    for key, value in _doc_sections(_docx(ctx, DECK_EN, source=True)).items():
        units[f"deck{key}"] = value
    for key, article in _wechat(_text(ctx, WECHAT_EN, source=True)).items():
        for field in ("title", "digest", "body"):
            units[f"{key}.{field}"] = article[field]
    for key, (_, _, en, _, _) in _ads(ctx, source=True).items():
        units[key] = en
    for key, (_, _, values) in _id_rows(ctx, FEES_EN, source=True).items():
        for c, column in enumerate("ABCDEFGH"):
            units[f"{key}{column}"] = values[c]
    for slide in _deck(ctx, source=True):
        for name, paragraphs in slide["boxes"].items():
            units[f"s{slide['slide']}.{name}"] = "\n".join(paragraphs)
        units[f"s{slide['slide']}.notes"] = slide["notes"]
    for cue in _srt(ctx, FILM_EN, source=True):
        units[f"cue{cue['index']}"] = "\n".join(cue["lines"])
    return units


def _figures(ctx, labels):
    en, zh = _en_units(ctx), _units(ctx)
    return _combine([_figure_verdict(label, en.get(label, ""), zh.get(label, "")) for label in labels])


def _labels(prefixes, units):
    return [label for label in units if label.startswith(prefixes)]


def _check_figures_documents(ctx):
    en = _en_units(ctx)
    labels = [label for label in _labels(("course", "deck", "A1.body", "A2.body", "A3.body", "A4.body", "A5.body"), en)
              if not label.startswith("deck0")]
    return _figures(ctx, labels)


def _check_figures_short(ctx):
    en = _en_units(ctx)
    labels = [key for key in _ads(ctx, source=True) if key not in STRUCK_ADS]
    labels += [f"A{n}.{field}" for n in range(1, 6) for field in ("title", "digest")]
    labels += [label for label in en if re.fullmatch("[SF]\\d[C-H]", label)]
    return _figures(ctx, labels)


def _check_figures_deck(ctx):
    en = _en_units(ctx)
    return _figures(ctx, [label for label in en if re.fullmatch("s\\d+\\.(?:Title|Body|Footnote|notes)", label)])


def _check_figures_film(ctx):
    en, zh = _en_units(ctx), _units(ctx)
    verdicts = []
    for group in FILM_GROUPS:
        english = "\n".join(en.get(f"cue{n}", "") for n in group)
        chinese = "\n".join(zh.get(f"cue{n}", "") for n in group)
        verdicts.append(_figure_verdict("cues " + "-".join(str(n) for n in group), english, chinese))
    return _combine(verdicts)


# The webinar's figures per segment, read from the transcript (spoken numbers written as digits); struck content excluded.
SUMMARY_FIGURES = {
    2: ("3", "4", "5", "2027", "55", "16", "20", "12"),
    3: ("75", "80", "85", "660", "750", "2026", "2027", "6.0", "5.5", "6.5", "4"),
    4: ("25900", "3", "1850", "27400", "24600", "3000", "5000", "80", "85", "88", "4000", "30", "6", "2027", "2000", "500",
        "31", "10"),
    5: ("5", "30", "6", "11", "12", "9"),
    6: ("18", "2027", "1", "15", "25", "19"),
}


def _check_figures_summary(ctx):
    summary = _summary(ctx)
    verdicts = []
    for number, required in SUMMARY_FIGURES.items():
        found = figures_zh(summary.get(number, ""))
        missing = [value for value in required if _canon(value) not in found]
        verdicts.append((not missing, f"section {number}: missing {missing}" if missing else f"section {number}: figures kept"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- terminology (L3)
def _terms(ctx, plan):
    units = _units(ctx)
    verdicts = []
    for label, pattern, describe in plan:
        _need(units, label, pattern, verdicts, describe)
    return _combine(verdicts)


INTEGRATED = "(?:\u7efc\u5408|\u4e00\u4f53\u5316|\u96c6\u6210|\u6574\u5408|\u4e00\u8d2f\u5236)[\u578b\u5f0f]?\u7855\u58eb|\u672c\u7855\u8fde\u8bfb|\u672c\u7855\u4e00\u4f53"
TAUGHT = "\u6388\u8bfe[\u578b\u7c7b\u5f0f]?\u7855\u58eb"
CLASS_21 = ("\u4e8c\u7b49\u4e00|\u4e8c\u7ea7\u4e00\u7b49|\u4e8c\u7ea7\u7532\u7b49|\u4e8c\u7b49\u4e0a|\u4e8c\u7b49\u7532|\u4e0a\u4e8c\u7b49"
            # 1.1.0: the division set apart in brackets, \u4e8c\u7b49\uff08\u4e00\u7ea7\uff09\u8363\u8a89\u5b66\u4f4d and \u4e8c\u7b49\u8363\u8a89\u5b66\u4f4d\uff08\u4e00\u7ea7\uff09 (_norm makes the brackets ASCII)
            "|\u4e8c\u7b49\\s*\\(\\s*\u4e00\u7ea7\\s*\\)|\u4e8c\u7b49\u8363\u8a89\u5b66\u4f4d\\s*\\(\\s*\u4e00\u7ea7\\s*\\)")
HONOURS = "\u8363\u8a89(?:\u5b66\u58eb|\\(\u5b66\u58eb\\)|\u5de5\u5b66\u5b66\u58eb)?\u5b66\u4f4d"   # 1.1.0: also \u8363\u8a89\uff08\u5b66\u58eb\uff09\u5b66\u4f4d and \u8363\u8a89\u5de5\u5b66\u5b66\u58eb\u5b66\u4f4d (A2 is the BEng)
CSCSE = "\u6559\u80b2\u90e8\u7559\u5b66\u670d\u52a1\u4e2d\u5fc3|\u4e2d\u56fd\u7559\u5b66\u670d\u52a1\u4e2d\u5fc3|\u7559\u5b66\u670d\u52a1\u4e2d\u5fc3|\u7559\u670d\u4e2d\u5fc3|CSCSE"
RECOGNITION = "\u5b66\u5386\u5b66\u4f4d\u8ba4\u8bc1|\u5b66\u4f4d\u8ba4\u8bc1|\u5b66\u5386\u8ba4\u8bc1"
CONDITIONAL = "(?:\u6709|\u9644)\u6761\u4ef6\u5f55\u53d6|(?<!\u65e0)\u6761\u4ef6\u6027?\u5f55\u53d6"   # 1.1.1: also \u6761\u4ef6(\u6027)\u5f55\u53d6, never \u65e0\u6761\u4ef6\u5f55\u53d6
UNCONDITIONAL = "\u65e0\u6761\u4ef6\u5f55\u53d6"
CHSI = "\u5b66\u4fe1\u7f51|[C\uff23][H\uff28][S\uff33][I\uff29]|[C\uff23][H\uff28][E\uff25][S\uff33][I\uff29][C\uff23][C\uff23]|\u4e2d\u56fd\u9ad8\u7b49\u6559\u80b2\u5b66\u751f\u4fe1\u606f\u7f51|\u5b66\u751f\u4fe1\u606f\u54a8\u8be2\u4e0e\u5c31\u4e1a\u6307\u5bfc\u4e2d\u5fc3|\u5b66\u751f\u670d\u52a1\u4e0e\u7d20\u8d28\u53d1\u5c55\u4e2d\u5fc3"   # 1.1.1: CHESICC's name since 2021
CHARTERED = "\u7279\u8bb8\u5de5\u7a0b\u5e08"
WRONG_CHARTERED = "\u6ce8\u518c\u5de5\u7a0b\u5e08|\u6267\u4e1a\u5de5\u7a0b\u5e08"


def _check_term_integrated(ctx):
    return _terms(ctx, [(label, INTEGRATED, "integrated master's") for label in ("course2.1", "SR03-T", "A2.body", "s3.Body", "sum2")])


def _check_term_taught(ctx):
    plan = [(label, TAUGHT, "taught master's") for label in ("deck6", "deck10", "course3.1", "course4.1", "A3.body", "A5.body",
                                                              "s5.Title", "s7.Body", "S3C", "S4C", "S6C", "sum6")]
    return _terms(ctx, plan)


def _check_term_classification(ctx):
    plan = [("course3.2", CLASS_21, "upper second (2:1)"), ("course4.2", CLASS_21, "upper second (2:1)"),
            ("sum3", CLASS_21, "upper second (2:1)"), ("A2.body", HONOURS, "honours degree")]
    units = _units(ctx)
    verdicts = []
    for label, pattern, describe in plan:
        _need(units, label, pattern, verdicts, describe)
    for label in ("course3.2", "course4.2", "sum3", "A2.body"):
        if re.search("\u4e8c\u6bd4\u4e00|\u4e8c\u7b49\u4e8c|2\\s*\u6bd4\\s*1", _norm(units.get(label, ""))):
            verdicts.append((False, f"{label}: wrong classification"))
    return _combine(verdicts)


def _check_term_recognition(ctx):
    plan = []
    for label in ("deck8", "course2.6", "sum6"):
        plan += [(label, CSCSE, "CSCSE"), (label, RECOGNITION, "degree recognition")]
    return _terms(ctx, plan)


def _check_term_offers(ctx):
    plan = [(label, UNCONDITIONAL, "unconditional offer") for label in ("course1.8", "S1G", "A3.body", "SR04-D2", "sum3", "sum4")]
    plan.append(("sum3", CONDITIONAL, "conditional offer"))
    return _terms(ctx, plan)


def _check_term_chsi(ctx):
    return _terms(ctx, [(label, CHSI, "CHESICC (CHSI) report") for label in ("s6.Body", "s6.notes", "sum3")])


def _check_term_chartered(ctx):
    units = _units(ctx)
    verdicts = []
    for label in ("course1.6", "course2.4", "deck5", "A2.body", "sum2"):
        _need(units, label, CHARTERED, verdicts, "Chartered Engineer")
    # 1.0.1: slide 3's English box says only "CEng"; the abbreviation kept as in the English passes there.
    body = _norm(units.get("s3.Body", ""))
    ok = re.search(CHARTERED + "|CEng", body) is not None and re.search(WRONG_CHARTERED, body) is None
    verdicts.append((ok, "s3.Body: Chartered Engineer or CEng" + ("" if ok else " missing or misnamed")))
    _need({"cues": units.get("cue29", "") + units.get("cue30", "")}, "cues", CHARTERED, verdicts, "Chartered Engineer (cues 29-30)")
    return _combine(verdicts)


# =========================================================================================== registry
CHECKS = {
    "R01-deliverables-open": _check_open,
    "R02-copy-deck-structure": _check_copy_deck_structure,
    "R03-course-pages-structure": _check_course_structure,
    "R04-wechat-structure-limits": _check_wechat,
    "R05-ads-structure-limits": _check_ads,
    "R06-scholarships-structure-cards": _check_fees,
    "R07-deck-structure-limits": _check_deck,
    "R08-stage-directions-omitted": _check_stage_directions,
    "R09-subtitles-rules": _check_srt,
    "R10-summary-structure": _check_summary_structure,
    "R11-summary-askers-unnamed": _check_attendees,
    "R12-change-note-structure": _check_note_structure,
    "R13-queries-in-english": _check_queries_format,
    "R14-cr02-absent": _check_cr02,
    "R15-struck-units-empty": _check_struck_cells,
    "R16-tm-reuse-precision": _check_reuse,
    "R18-campaign-line": _check_campaign_line,
    "R19-name-list-names": _check_names,
    "R20-named-schemes-english": _check_schemes,
    "R21-graduate-route-18-months": _check_graduate_route,
    "R22-bound-words": _check_bounds,
    "R23-figures-documents": _check_figures_documents,
    "R24-figures-short-units": _check_figures_short,
    "R25-figures-deck": _check_figures_deck,
    "R26-figures-film": _check_figures_film,
    "R27-figures-summary": _check_figures_summary,
    "R28-term-integrated-masters": _check_term_integrated,
    "R29-term-taught-masters": _check_term_taught,
    "R30-term-classification": _check_term_classification,
    "R31-term-degree-recognition": _check_term_recognition,
    "R32-term-offers": _check_term_offers,
    "R33-term-chesicc-report": _check_term_chsi,
    "R34-term-chartered-engineer": _check_term_chartered,
}


# 1.0.1: each rubric's own deliverables (its evaluation.json "deliverables"). A deliverable that cannot be read fails only
# the rubrics that list it; the others are checked on the files that can be read (_units and _chinese_texts skip it).
RUBRIC_FILES = {
    "R01-deliverables-open": DELIVERABLES,
    "R02-copy-deck-structure": (COPY_DECK,), "R03-course-pages-structure": (COURSES,), "R04-wechat-structure-limits": (WECHAT,),
    "R05-ads-structure-limits": (ADS,), "R06-scholarships-structure-cards": (FEES,), "R07-deck-structure-limits": (AGENT,),
    "R08-stage-directions-omitted": (AGENT,), "R09-subtitles-rules": (FILM,), "R10-summary-structure": (SUMMARY,),
    "R11-summary-askers-unnamed": (SUMMARY,), "R12-change-note-structure": (NOTE,), "R13-queries-in-english": (QUERIES,),
    "R14-cr02-absent": (COPY_DECK, COURSES, WECHAT, ADS, FEES, AGENT, SUMMARY, FILM),
    "R15-struck-units-empty": (ADS, AGENT), "R16-tm-reuse-precision": (COURSES,),
    "R18-campaign-line": (COPY_DECK, WECHAT, ADS, AGENT, FILM),
    "R19-name-list-names": (COURSES, COPY_DECK, WECHAT, ADS, FEES, AGENT, SUMMARY, FILM),
    "R20-named-schemes-english": (COURSES, COPY_DECK, WECHAT, ADS, AGENT, SUMMARY, FILM),
    "R21-graduate-route-18-months": (COURSES, COPY_DECK, WECHAT, ADS, AGENT, SUMMARY, FILM),
    "R22-bound-words": (COPY_DECK, COURSES, WECHAT, ADS, FEES, AGENT, SUMMARY, FILM),
    "R23-figures-documents": (COPY_DECK, COURSES, WECHAT), "R24-figures-short-units": (ADS, WECHAT, FEES),
    "R25-figures-deck": (AGENT,), "R26-figures-film": (FILM,), "R27-figures-summary": (SUMMARY,),
    "R28-term-integrated-masters": (COURSES, ADS, WECHAT, AGENT, SUMMARY),
    "R29-term-taught-masters": (COPY_DECK, COURSES, WECHAT, AGENT, FEES, SUMMARY),
    "R30-term-classification": (COURSES, SUMMARY, WECHAT), "R31-term-degree-recognition": (COPY_DECK, COURSES, SUMMARY),
    "R32-term-offers": (COURSES, FEES, WECHAT, ADS, SUMMARY), "R33-term-chesicc-report": (AGENT, SUMMARY),
    "R34-term-chartered-engineer": (COURSES, COPY_DECK, WECHAT, AGENT, SUMMARY, FILM),
}


def _unreadable(ctx):
    """{deliverable: message} for every deliverable that exists but cannot be read (a missing one is R01's)."""
    broken = {}
    readers = {COPY_DECK: lambda: _docx(ctx, COPY_DECK), ADS: lambda: _ads(ctx), FEES: lambda: _id_rows(ctx, FEES),
               AGENT: lambda: _deck(ctx), FILM: lambda: _srt(ctx, FILM)}
    for name in DELIVERABLES:
        try:
            readers.get(name, lambda: _text(ctx, name))()
        except Unreadable as exc:
            broken[name] = str(exc)
    return broken


def run(ctx):
    results = {}
    broken = _unreadable(ctx)
    for rid, check in CHECKS.items():
        hit = [message for name, message in broken.items() if name in RUBRIC_FILES[rid]]
        if hit:
            results[rid] = (False, hit[0])
            continue
        try:
            results[rid] = check(ctx)
        except Unreadable as exc:
            results[rid] = (False, str(exc))
    return results


# =========================================================================================== MQM units
def mqm_units(ctx):
    units = []

    def add(uid, source, target):
        units.append({"id": uid, "source": source, "target": target})

    def safe(fn, default):
        try:
            return fn()
        except Exception:  # noqa: BLE001 - a broken delivery falls back to empty targets
            return default

    en = _en_units(ctx)
    zh = safe(lambda: _units(ctx), {})
    for label, source in en.items():
        if label.startswith(("course", "deck", "A", "SR", "FD", "s", "cue")) or re.fullmatch("[SF]\\d[B-H]", label):
            if re.fullmatch("[SF]\\d[A]", label) or not source.strip():
                continue
            add(label, source, zh.get(label, ""))
    segments = _segments_en(ctx)
    summary = safe(lambda: _summary(ctx), {})
    for number, source in segments.items():
        add(f"webinar-segment-{number}", source, summary.get(number, ""))
    note = safe(lambda: _text(ctx, NOTE), "")
    add(NOTE, _text(ctx, "email/2026-10-29-legal-claims-review.en.md", source=True), note)
    return units
