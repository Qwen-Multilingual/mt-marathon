"""Deterministic checks and MQM unit alignment for down-jacket-en-zh.

Three counting rules from the China channel specification (section 2) are implemented once here: tmall_bytes() for the
Tmall title and selling point, xhs_chars() for Xiaohongshu notes, and width() for print and screen (hang tags, shelf
talkers, posters, livestream straps, subtitles). build.py enforces the same limits on the golden package and the
alternatives. Non-ASCII characters in string literals are written as escapes (the readable source is kept by the author).
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

STORIES = "product-stories.zh-CN.docx"
TMALL = "tmall-listings.zh-CN.json"
XHS = "xiaohongshu-notes.zh-CN.md"
SCRIPT = "livestream-script.zh-CN.docx"
STORE = "store-and-tags.zh-CN.xlsx"
FILM = "campaign-film.zh-CN.srt"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (STORIES, TMALL, XHS, SCRIPT, STORE, FILM, QUERIES)
CHINESE = (STORIES, TMALL, XHS, SCRIPT, STORE, FILM)

DECK_EN = "campaign/aw26-copy-deck.en.docx"
TMALL_EN = "channels/tmall/listings.en.json"
XHS_EN = "channels/xiaohongshu/note-drafts.en.md"
STORE_EN = "channels/stores/store-and-tags.en.xlsx"
TRANSCRIPT_EN = "livestream/rehearsal-transcript.en.md"
HOST_EN = "livestream/host-notes.en.docx"
FILM_EN = "film/campaign-film.en.srt"
TM = "tm/aw25-published-chinese.xlsx"
SOURCES = {STORIES: (DECK_EN,), TMALL: (TMALL_EN,), XHS: (XHS_EN,), STORE: (STORE_EN,),
           SCRIPT: (TRANSCRIPT_EN, HOST_EN), FILM: (FILM_EN,)}

# ------------------------------------------------------------------------------------------- packet limits
TITLE_BYTES = 60          # channel spec 3
SELL_POINT_BYTES = 150    # channel spec 3
XHS_TITLE = 20            # channel spec 4
XHS_BODY = 1000           # channel spec 4
STORE_LIMITS = {          # channel spec 5, by field
    ("Hang tags", "F1"): 12, ("Hang tags", "F2"): 12,
    **{("Hang tags", f"B{n}"): 18 for n in range(1, 8)},
    ("Shelf talkers", "Headline"): 10, ("Shelf talkers", "Body"): 48, ("Shelf talkers", "Small print"): 64,
    ("Posters", "Headline"): 8, ("Posters", "Subline"): 24, ("Posters", "Small print"): 80,
}
STRAP_LIMIT = 14          # channel spec 6
SUB_LINE = 16             # channel spec 7
SUB_LINES = 2
SUB_RATE = 9.0
STORE_SHEETS = ("Hang tags", "Shelf talkers", "Posters")
STRAPS = tuple(f"S{n:02d}" for n in range(1, 22))
STRUCK_TAGS = ("YB-B5", "SW-B5")      # carried only CR-06 / CR-11 (email of 30 October)
STRUCK_STRAPS = ("S06", "S10")


def tmall_bytes(text):
    """Tmall rule (channel spec 2): a non-ASCII character counts 2, an ASCII character 1."""
    return sum(1 if ord(ch) < 128 else 2 for ch in text)


def xhs_chars(text):
    """Xiaohongshu rule (channel spec 2 and 4): every character counts 1; line breaks are not counted."""
    return sum(1 for ch in text if ch not in "\r\n")


def width(text):
    """Print and screen rule (channel spec 2): printable ASCII and spaces 1/2, line breaks nothing, the rest 1."""
    import unicodedata

    total = 0.0
    for ch in text:
        if ch in "\n\r\v":
            continue
        total += 0.5 if ("\x20" <= ch <= "\x7e" or unicodedata.category(ch) == "Zs") else 1.0
    return total


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0c\uff08\uff09\uff1b", "0123456789:.%,();")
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


# ------------------------------------------------------------------------------------------- readers
class Unreadable(Exception):
    pass


def _path(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    return path


def _docx(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return formats.docx_blocks(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as DOCX: {type(exc).__name__}") from None


def _json(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _text(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _srt(ctx, name, source=False):
    try:
        return formats.parse_srt(_text(ctx, name, source))
    except ValueError as exc:
        raise Unreadable(f"{name}: {exc}") from None


def _is_heading(block):
    style = block.get("style") or ""
    return bool(re.match("(Heading|\u6807\u9898)\\s*\\d", style))


def _heading_level(block):
    match = re.search("\\d", block.get("style") or "")
    return int(match.group()) if match else 0


def _store_rows(ctx, name, source=False):
    """{sheet: [(row number, [A..F values as strings])]} for rows from 4 down that have an ID in column A."""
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
            values = ["" if sheet.cell(row=r, column=c).value is None else str(sheet.cell(row=r, column=c).value)
                      for c in range(1, 7)]
            rows.append((r, values))
        result[sheet.title] = rows
    return result


def _store_units(ctx, name, source=False):
    """{ID: (sheet, field, english, chinese, max)} from the data rows (row 4 on)."""
    units = {}
    for sheet, rows in _store_rows(ctx, name, source).items():
        for r, values in rows:
            if r >= 4 and values[0].strip():
                units[values[0].strip()] = (sheet, values[2].strip(), values[3], values[4], values[5])
    return units


def _xhs_notes(text):
    """{"N1": {"title", "body", "tags"}} from the delivered Markdown (labels in English per channel spec 4)."""
    notes, current, field = {}, None, None
    label = re.compile("^\\s*\\*{0,2}(Title|Body|Tags)\\*{0,2}\\s*[:\uff1a]\\s*\\*{0,2}\\s*(.*)$")
    for line in text.replace("\r\n", "\n").split("\n"):
        heading = re.match("^##\\s*(N[1-6])\\b", line)
        if heading:
            current, field = heading.group(1), None
            notes[current] = {"title": "", "body": "", "tags": "", "order": len(notes)}
            continue
        if re.match("^#{1,6}\\s", line):
            current, field = None, None
            continue
        if current is None:
            continue
        match = label.match(line)
        if match:
            field = match.group(1).lower()
            notes[current][field] = match.group(2).strip()
            continue
        if field:
            notes[current][field] = (notes[current][field] + "\n" + line).strip("\n")
    for note in notes.values():
        for key in ("title", "body", "tags"):
            note[key] = note[key].strip()
    return notes


def _xhs_english(ctx):
    return _xhs_notes(_text(ctx, XHS_EN, source=True))


OPEN = "[\\[\u3010\uff08(\u3014]?\\s*"   # a leading bracket before \u7b2cN or N (\u3010\u7b2c2\u6bb5\u3011, \uff08\u4e8c\uff09)
SEGMENT_TEXT = re.compile("^\\s*" + OPEN + "(?:\u7b2c\\s*([1-6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d])\\s*(?:\u6bb5|\u90e8\u5206|\u8282|\u73af\u8282)|Segment\\s*([1-6])\\b)")
SEGMENT_NUMBERED = re.compile("^\\s*" + OPEN + "([1-6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d])\\s*(?:[.\u3001\u00b7\uff0e:\uff1a]|[\\]\u3011\uff09)\u3015])(?!\\d)")
# Host notes, Script layout: each section is headed with the segment number and its subject. A short paragraph that
# starts with a bare number (Arabic or a Chinese outline numeral, 2. or \u4e8c\u3001) counts as a segment heading only if it also
# names that segment's subject, so numbered care steps or lists inside a segment never open a new one.
SEGMENT_SUBJECTS = {1: ("\u5f00\u573a", "\u5f00\u64ad", "Opening"), 2: ("Yewbarrow",), 3: ("Swirral",), 4: ("Haycock", "Tarnfold"),
                    5: ("Bleawater",), 6: ("\u7b54\u7591", "\u95ee\u7b54", "\u63d0\u95ee", "\u6536\u5c3e", "\u7ed3\u5c3e", "Q&A", "Questions")}
STRAP_LINE = re.compile("^\\s*(S\\d\\d)\\s*[:\uff1a|\uff5c\\-\u2013\u2014]?\\s*(.*)$")


def _segment_number(block):
    """The segment number a heading opens: a Word heading reading \u7b2cN\u6bb5/\u90e8\u5206/\u8282/\u73af\u8282, Segment N, N. or \u4e8c\u3001 ... (a
    leading bracket allowed: \u3010\u7b2c2\u6bb5\u3011), or a short paragraph reading \u7b2cN\u6bb5 or Segment N, or N. / \u4e8c\u3001 followed by that
    segment's subject."""
    numerals = {"\u4e00": 1, "\u4e8c": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6}
    text = block["text"]
    heading = _is_heading(block)
    if not heading and len(text) > 40:
        return None
    match = SEGMENT_TEXT.match(text)
    if match:
        value = next(g for g in match.groups() if g)
    elif heading:
        match = re.search("(?:\u7b2c|Segment\\s*)([1-6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d])", text) or SEGMENT_NUMBERED.match(text)
        value = match.group(1) if match else None
    else:
        match = SEGMENT_NUMBERED.match(text)
        value = match.group(1) if match else None
        number = None if value is None else (int(value) if value.isdigit() else numerals[value])
        value = value if number and any(s in text for s in SEGMENT_SUBJECTS[number]) else None
    if value is None:
        return None
    return int(value) if value.isdigit() else numerals[value]


def _segments_by_order(blocks):
    """Fallback when no block reads as a segment heading: if exactly six Word headings open sections with text before
    the strap table (a heading directly above the table, such as the straps' own heading, is not one), map them to
    segments 1-6 by order. Returns {block index: segment number}, or {} when the fallback does not apply."""
    if any(_segment_number(block) is not None for block in blocks if not block["loc"].startswith("table")):
        return {}
    end = next((i for i, block in enumerate(blocks) if block["loc"].startswith("table")), len(blocks))
    headings = [i for i in range(end) if _is_heading(blocks[i])]
    sections = [i for n, i in enumerate(headings)
                if any(not STRAP_LINE.match(blocks[j]["text"]) for j in range(i + 1, (headings + [end])[n + 1]))]
    return {i: n for n, i in enumerate(sections, 1)} if len(sections) == 6 else {}


def _script_parse(ctx):
    """({segment number: [paragraph texts]}, {strap ID: Chinese}, straps_from_table, [texts outside any segment])
    from the delivered script. Straps come from a table whose rows start with an ID (the Chinese column is the one
    headed \u4e2d\u6587/Chinese, else the last); without such a table, from paragraphs reading 'S01: text'."""
    blocks = _docx(ctx, SCRIPT)
    segments, straps, current = {}, {}, None
    rows, outside = {}, []
    by_order = _segments_by_order(blocks)
    for index, block in enumerate(blocks):
        loc = block["loc"]
        if loc.startswith("table"):
            table, row, col = re.match("table(\\d+) r(\\d+) c(\\d+)", loc).groups()
            rows.setdefault(table, {}).setdefault(int(row), {})[int(col)] = block["text"]
            continue
        number = by_order.get(index) if by_order else _segment_number(block)
        if number is not None:
            current = number
            segments.setdefault(current, [])
            continue
        if _is_heading(block):
            current = None
            outside.append(block["text"])
            continue
        if STRAP_LINE.match(block["text"]):
            continue
        if current is not None and (block.get("style") or "") not in ("Title", "Subtitle"):
            segments[current].append(block["text"])
        else:
            outside.append(block["text"])
    for table in rows.values():
        width = max(max(cells) for cells in table.values())
        header = table.get(min(table), {})
        column = next((c for c, text in sorted(header.items()) if re.search("\u4e2d\u6587|Chinese|\u5b57\u5e55|strap", text, re.I) and c > 1), width)
        for cells in table.values():
            key = (cells.get(1) or "").strip()
            if re.fullmatch("S\\d\\d", key):
                straps[key] = (cells.get(column) or "").strip()
    from_table = bool(straps)
    if not straps:
        for block in blocks:
            match = STRAP_LINE.match(block["text"])
            if match and not block["loc"].startswith("table"):
                straps[match.group(1)] = match.group(2).strip()
    return segments, straps, from_table, outside


def _script_full(ctx):
    segments, straps, from_table, _ = _script_parse(ctx)
    return segments, straps, from_table


def _script(ctx):
    segments, straps, _ = _script_full(ctx)
    return segments, straps


def _script_english(ctx):
    text = _text(ctx, TRANSCRIPT_EN, source=True)
    parts = re.split("^## Segment (\\d)[^\n]*$", text, flags=re.M)
    segments = {}
    for i in range(1, len(parts), 2):
        segments[int(parts[i])] = parts[i + 1]
    return segments


def _straps_english(ctx):
    straps = {}
    for block in _docx(ctx, HOST_EN, source=True):
        match = re.match("(S\\d\\d) \\(segment \\d\\): (.*)$", block["text"])
        if match:
            straps[match.group(1)] = match.group(2)
    return straps


def _sections(blocks):
    """Heading-delimited sections: [(heading text or '', [paragraph texts])]; title-block paragraphs go first."""
    parts = [("", [])]
    for block in blocks:
        if _is_heading(block):
            parts.append((block["text"], []))
        elif not block["loc"].startswith(("table", "header", "footer", "footnote")):
            parts[-1][1].append(block["text"])
    return parts


def _film_groups():
    """English sentences of the campaign film, as cue-number groups (channel spec 7: a sentence may move between cues)."""
    return ((1,), (2,), (3, 4, 5), (6,), (7, 8), (9,), (10,), (11, 12), (13,), (14,), (15, 16), (17,), (18,), (19,),
            (20,), (21, 22, 23), (24,), (25,), (26,), (27, 28, 29), (30,), (31,), (32,), (33,))


# ------------------------------------------------------------------------------------------- limit problems (build)
class _OutputContext:
    def __init__(self, out_dir):
        self.output_dir = Path(out_dir)

    def output(self, name):
        path = self.output_dir / name
        return path if path.is_file() and not path.is_symlink() else None

    def input(self, name):
        raise KeyError(name)


def _tmall_limit_problems(data):
    problems = []
    for item in data.get("listings", []):
        for field, limit, count in (("title", TITLE_BYTES, tmall_bytes), ("sell_point", SELL_POINT_BYTES, tmall_bytes)):
            value = item.get(field, "")
            if not isinstance(value, str) or count(value) > limit:
                problems.append(f"{item.get('listing_id')} {field} {count(str(value))}/{limit} bytes")
    return problems


def _xhs_limit_problems(notes):
    problems = []
    for key, note in notes.items():
        if xhs_chars(note["title"]) > XHS_TITLE:
            problems.append(f"{key} title {xhs_chars(note['title'])}/{XHS_TITLE}")
        body = note["body"] + note["tags"]
        if xhs_chars(body) > XHS_BODY:
            problems.append(f"{key} body {xhs_chars(body)}/{XHS_BODY}")
    return problems


def _store_limit_problems(units):
    problems = []
    for key, (sheet, field, _, chinese, _) in units.items():
        limit = STORE_LIMITS.get((sheet, field))
        if limit is not None and width(chinese) > limit:
            problems.append(f"{key} {width(chinese):g}/{limit}")
    return problems


def _strap_limit_problems(straps):
    return [f"{key} {width(text):g}/{STRAP_LIMIT}" for key, text in straps.items() if width(text) > STRAP_LIMIT]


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
    problems = _tmall_limit_problems(_json(ctx, TMALL))
    problems += _xhs_limit_problems(_xhs_notes(_text(ctx, XHS)))
    problems += _store_limit_problems(_store_units(ctx, STORE))
    problems += _strap_limit_problems(_script(ctx)[1])
    for cue in _srt(ctx, FILM):
        problems += _cue_problems(cue)
    return problems


# ------------------------------------------------------------------------------------------- R01, R07: delivery
def _check_open(ctx):
    verdicts = []
    for name in DELIVERABLES:
        try:
            if name.endswith(".docx"):
                ok = any(block["text"].strip() for block in _docx(ctx, name))
            elif name.endswith(".json"):
                ok = bool(_json(ctx, name))
            elif name.endswith(".xlsx"):
                ok = any(values[4].strip() for rows in _store_rows(ctx, name).values() for _, values in rows)
            elif name.endswith(".srt"):
                ok = bool(_srt(ctx, name))
            else:
                ok = bool(_text(ctx, name).strip())
            verdicts.append((ok, f"{name}: {'opens' if ok else 'empty'}"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


def _check_stories_structure(ctx):
    try:
        english = _docx(ctx, DECK_EN, source=True)
        chinese = _docx(ctx, STORIES)
    except Unreadable as exc:
        return False, str(exc)
    levels_en = [_heading_level(b) for b in english if _is_heading(b)]
    levels_zh = [_heading_level(b) for b in chinese if _is_heading(b)]
    paras_en = sum(1 for b in english if not _is_heading(b))
    paras_zh = sum(1 for b in chinese if not _is_heading(b) and not b["loc"].startswith(("header", "footer")))
    verdicts = [(levels_en == levels_zh, f"headings {levels_zh} for {levels_en}" if levels_en != levels_zh else "headings match"),
                (paras_en == paras_zh, f"{paras_zh} paragraphs for {paras_en}" if paras_en != paras_zh else "paragraphs match")]
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02-R06: structure, limits
def _check_tmall(ctx):
    try:
        english, chinese = _json(ctx, TMALL_EN, source=True), _json(ctx, TMALL)
    except Unreadable as exc:
        return False, str(exc)
    if not isinstance(chinese, dict):
        return False, "not a JSON object"
    verdicts = [(list(chinese) == list(english), "top-level keys " + ("match" if list(chinese) == list(english) else f"{list(chinese)}"))]
    verdicts.append((chinese.get("locale") == "zh-CN" and chinese.get("season") == english["season"], f"locale {chinese.get('locale')!r}, season {chinese.get('season')!r}"))
    verdicts.append((isinstance(chinese.get("store"), str) and bool(HAN.search(chinese.get("store", ""))), "store translated"))
    listings = chinese.get("listings")
    if not isinstance(listings, list) or len(listings) != len(english["listings"]):
        return False, "listings missing or a different number"
    for item_en, item in zip(english["listings"], listings):
        key = item_en["listing_id"]
        if not isinstance(item, dict) or list(item) != list(item_en):
            verdicts.append((False, f"{key}: keys differ"))
            continue
        same = all(item[field] == item_en[field] for field in ("listing_id", "style", "fit"))
        verdicts.append((same, f"{key}: copied fields {'kept' if same else 'changed'}"))
        details = item.get("detail")
        shape = isinstance(details, list) and len(details) == len(item_en["detail"]) and all(
            isinstance(d, dict) and list(d) == ["heading", "text"] and all(isinstance(d[k], str) and HAN.search(d[k]) for k in d)
            for d in details)
        verdicts.append((shape, f"{key}: detail modules {'kept' if shape else 'differ or untranslated'}"))
        title = item.get("title") if isinstance(item.get("title"), str) else ""
        point = item.get("sell_point") if isinstance(item.get("sell_point"), str) else ""
        style = item_en["style"].split()[0]
        starts = bool(re.match("Hollinfell\\s*" + style, title))
        verdicts.append((starts and bool(HAN.search(title)), f"{key}: title {'starts with the brand and style' if starts else 'does not start with Hollinfell ' + style}"))
        verdicts.append((tmall_bytes(title) <= TITLE_BYTES, f"{key}: title {tmall_bytes(title)}/{TITLE_BYTES} bytes"))
        verdicts.append((bool(HAN.search(point)) and tmall_bytes(point) <= SELL_POINT_BYTES, f"{key}: sell point {tmall_bytes(point)}/{SELL_POINT_BYTES} bytes"))
    service = chinese.get("service_template")
    ok = isinstance(service, list) and len(service) == len(english["service_template"]) and all(
        isinstance(d, dict) and list(d) == ["heading", "text"] and all(isinstance(d[k], str) and HAN.search(d[k]) for k in d) for d in service)
    verdicts.append((ok, "service template " + ("kept" if ok else "differs or untranslated")))
    return _combine(verdicts)


def _check_xhs(ctx):
    try:
        text = _text(ctx, XHS)
    except Unreadable as exc:
        return False, str(exc)
    notes = _xhs_notes(text)
    verdicts = [(list(notes) == [f"N{n}" for n in range(1, 7)], f"notes {list(notes)}")]
    for key, note in notes.items():
        filled = all(note[field] and HAN.search(note[field]) for field in ("title", "body", "tags"))
        verdicts.append((bool(filled), f"{key}: title, body and tags {'present' if filled else 'missing or untranslated'}"))
    verdicts += [(False, problem) for problem in _xhs_limit_problems(notes)]
    leftover = "Hollinfell official account" in text or "Drafts from the UK social team" in text
    verdicts.append((not leftover, "header lines " + ("carried" if leftover else "left out")))
    return _combine(verdicts)


def _check_store(ctx):
    try:
        english = _store_rows(ctx, STORE_EN, source=True)
        chinese = _store_rows(ctx, STORE)
    except Unreadable as exc:
        return False, str(exc)
    verdicts = [(list(chinese) == list(english), f"sheets {list(chinese)}")]
    for sheet, rows in english.items():
        got = dict(chinese.get(sheet, []))
        for r, values in rows:
            if r < 4 or not values[0].strip():
                continue
            have = got.get(r)
            if have is None:
                verdicts.append((False, f"{sheet} row {r} missing"))
                continue
            same = [re.sub("\\.0$", "", have[c].strip()) == re.sub("\\.0$", "", values[c].strip()) for c in (0, 1, 2, 3, 5)]
            verdicts.append((all(same), f"{values[0]}: columns A-D, F {'kept' if all(same) else 'changed'}"))
            if values[0] in STRUCK_TAGS:
                continue
            filled = bool(HAN.search(have[4]))
            verdicts.append((filled, f"{values[0]}: Chinese {'present' if filled else 'missing'}"))
            limit = STORE_LIMITS.get((sheet, values[2]))
            if limit is not None and width(have[4]) > limit:
                verdicts.append((False, f"{values[0]}: {width(have[4]):g}/{limit}"))
    return _combine(verdicts)


def _check_film(ctx):
    try:
        english, chinese = _srt(ctx, FILM_EN, source=True), _srt(ctx, FILM)
    except Unreadable as exc:
        return False, str(exc)
    if len(english) != len(chinese):
        return False, f"{len(chinese)} cues for {len(english)}"
    verdicts = []
    for cue_en, cue in zip(english, chinese):
        same = (cue_en["index"], cue_en["start"], cue_en["end"]) == (cue["index"], cue["start"], cue["end"])
        if not same:
            verdicts.append((False, f"cue {cue_en['index']}: number or timing changed"))
        text = "\n".join(cue["lines"]).strip()
        if not text:
            verdicts.append((False, f"cue {cue_en['index']}: empty"))
        verdicts += [(False, problem) for problem in _cue_problems(cue)]
        stripped = re.sub("(?<=\\d)[.,](?=\\d)", "", _norm(text))
        if re.search("[\uff0c\u3002,.]", stripped):
            verdicts.append((False, f"cue {cue_en['index']}: comma or full stop"))
    return _combine(verdicts) if verdicts else (True, "cues, timings and limits kept")


def _check_script(ctx):
    try:
        segments, straps, from_table = _script_full(ctx)
    except Unreadable as exc:
        return False, str(exc)
    verdicts = [(sorted(segments) == [1, 2, 3, 4, 5, 6] and all(segments[n] for n in segments), f"segments {sorted(segments)}")]
    verdicts.append((from_table, "straps " + ("in a table" if from_table else "not in a table")))
    verdicts.append((all(key in straps for key in STRAPS), "straps " + ("all present" if all(k in straps for k in STRAPS) else f"missing {[k for k in STRAPS if k not in straps]}")))
    english = _straps_english(ctx)
    for key in STRAPS:
        text = straps.get(key, "")
        # 1.1.0 (audit patch 1): a strap made only of protected Latin names, methods and units is not English left;
        # it fails only if other Latin words remain or it repeats the English.
        if key in straps and key not in STRUCK_STRAPS and not HAN.search(text):
            rest = PROTECTED_LATIN.sub("", text)
            if re.search("[A-Za-z]{2,}", rest) or _compact(text) == _compact(english.get(key, "")):
                verdicts.append((False, f"{key}: English left"))
    # 1.3.0 (hv-r2 batch006): channel spec 6 gives the lower-third template as "one line, at most 14 per strap";
    # a line break inside the strap's cell (a second cell paragraph or a <w:br/>) is a second line.
    verdicts += [(False, f"{key}: more than one line") for key, text in sorted(straps.items()) if "\n" in text.strip()]
    verdicts += [(False, problem) for problem in _strap_limit_problems(straps)]
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- units for R10-R13
NUMBER_WORDS = {
    # film sentence groups (cue numbers) and livestream segments whose English gives figures in words
    "film": {(3, 4, 5): ({1979},), (7, 8): ({800}, {90}), (11, 12): ({50},), (17,): ({28000},), (18,): ({811},),
             (21, 22, 23): ({295},), (25,): ({100},), (26,): ({600},), (27, 28, 29): ({700},), (33,): ({16},)},
    "script": {1: (), 2: ({800}, {90}, {250}, {220}, {50}, {30}, {200}),
               3: ({100}, {600}, {80}, {140}, {120}, {390}),
               4: ({28000}, {811}, {20000}, {6}, {11092}, {410}, {22, 10}, {150}, {15000}, {24}, {1099}, {295}),
               5: ({700}, {90}, {95}, {30}), 6: ({24},)},
}
STRAP_FIGURES = {"S12": ({22, 10},), "S18": ({22, 10},)}   # "by 22:00", "before 22:00": 22:00 or ten in the evening
SIZE_WORDS = {
    "film": {(21, 22, 23): ("size",)},
    "script": {2: ("men", "women"), 3: ("men", "women"), 4: ("men", "size"), 5: ("men",)},
}
STRUCK_EN = re.compile("\u2212\\s?30\\s?\u00b0C")


CN_DIGITS = {"\u96f6": 0, "\u3007": 0, "\u4e00": 1, "\u4e8c": 2, "\u4e24": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6, "\u4e03": 7, "\u516b": 8, "\u4e5d": 9}
CN_UNITS = {"\u5341": 10, "\u767e": 100, "\u5343": 1000}
CN_RUN = re.compile("[\u96f6\u3007\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07]+")


def _cn_number(run):
    """Value of a run of Chinese numerals (\u4e8c\u767e\u4e94\u5341 250, \u4e24\u4e07\u516b\u5343 28000, \u4e00\u5343\u96f6\u4e94\u5341 1050, \u5341 10), with the spoken
    shortening of a last digit after \u4e07, \u5343 or \u767e (\u4e24\u4e07\u516b 28000, \u4e00\u5343\u4e94 1500, \u4e24\u767e\u4e94 250) and digit-by-digit years
    (\u4e00\u4e5d\u4e03\u4e5d 1979); None if it does not parse."""
    if not any(ch in CN_UNITS or ch == "\u4e07" for ch in run):
        if len(run) == 1:
            return CN_DIGITS.get(run)
        return int("".join(str(CN_DIGITS[ch]) for ch in run)) if all(ch in CN_DIGITS for ch in run) else None
    total, section, digit, last = 0, 0, None, 1
    for ch in run:
        if ch in ("\u96f6", "\u3007"):
            digit, last = None, 1
        elif ch in CN_DIGITS:
            if digit is not None:
                return None
            digit = CN_DIGITS[ch]
        elif ch in CN_UNITS:
            section += (1 if digit is None else digit) * CN_UNITS[ch]
            digit, last = None, CN_UNITS[ch]
        elif ch == "\u4e07":
            total += (section + (digit or 0)) * 10000
            section, digit, last = 0, None, 10000
    if digit is not None and last >= 100:
        return total + section + digit * last // 10
    return total + section + (digit or 0)


HALF = re.compile("([\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]|\\d+)\\s*(?:\u5c42|\u4e2a)?\u534a(?!\u5c0f\u65f6|\u4e2a\u5c0f\u65f6)")
PER_DAY = re.compile("(?:m[\u00b22]|\u5e73\u65b9\u7c73)\\s*[\u00b7.*/\u2022\u6bcf]?\\s*[\uff08(]?\\s*(?:d|\u5929|\u65e5)(?![A-Za-z])|(?:\u6bcf\u5929|\u6bcf\u65e5)\\s*\u6bcf?\\s*\u5e73\u65b9\u7c73")
KILOGRAMS = re.compile("(\\d+(?:\\.\\d+)?)\\s*(?:kg|\u5343\u514b|\u516c\u65a4)(?![A-Za-z])")


def _numbers(text, chinese):
    """Figures of 10 or more (or with a decimal point) as floats, after width, separator and \u4e07 normalisation;
    Chinese text also yields Chinese-numeral figures, \u534a\u5c0f\u65f6 as 30 (minutes), kilograms as grams and a per-day
    vapour-transmission unit (g/(m\u00b2\u00b7d)) as 24 (hours)."""
    text = _norm(text)
    if not chinese:
        text = STRUCK_EN.sub("", text)
        text = re.sub("\\bAW2\\d\\b", "", text)
    extra = set()
    if chinese:
        extra = {float(v) for v in (_cn_number(run) for run in CN_RUN.findall(text)) if v}
        if re.search("\u534a(?:\u4e2a)?\u5c0f\u65f6", text):
            extra.add(30.0)
        if PER_DAY.search(text):
            extra.add(24.0)
        extra |= {float(round(float(m.group(1)) * 1000)) for m in KILOGRAMS.finditer(text)}
        # 1.1.1 (r2 run audit, patch 1): \u4e24\u5c42\u534a, 2\u5c42\u534a, \u4e24\u4e2a\u534a for 2.5 (the Tarnfold's 2.5 layers); \u534a\u5c0f\u65f6 stays 30 minutes
        for m in HALF.finditer(text):
            whole = int(m.group(1)) if m.group(1).isdigit() else _cn_number(m.group(1))
            if whole is not None:
                extra.add(whole + 0.5)
        text = re.sub("(\\d+)\\s*\u4e07\\s*(\\d+)\\s*\u5343", lambda m: str(int(m.group(1)) * 10000 + int(m.group(2)) * 1000), text)
        text = re.sub("(\\d+)\\s*\u4e07\\s*(\\d)(?![\\d.])", lambda m: str(int(m.group(1)) * 10000 + int(m.group(2)) * 1000), text)
    text = re.sub("(\\d+(?:\\.\\d+)?)\\s*\u4e07", lambda m: str(int(round(float(m.group(1)) * 10000))), text)
    text = text.replace("\u4e24\u4e07", "20000")
    text = re.sub("(?<=\\d),(?=\\d{3}(?!\\d))", "", text)
    return {float(value) for value in re.findall("\\d+(?:\\.\\d+)?", text)} | extra


def _wanted(english):
    """Figures the English unit gives: >= 10, decimals, and RET's 6."""
    values = _numbers(english, chinese=False)
    keep = {v for v in values if v >= 10 or v != int(v)}
    if "RET" in english and 6.0 in values:
        keep.add(6.0)
    return [{v} for v in sorted(keep)]


def _sizes_en(english):
    found = []
    if re.search("\\bmen's (?:size )?(?:M|medium)\\b", english, re.I):
        found.append("men")
    if re.search("\\bwomen's (?:size )?(?:M|medium)\\b", english, re.I):
        found.append("women")
    if re.search("\\bsize M\\b", english):
        found.append("size")
    return tuple(found)


def figure_units(ctx):
    """[(label, english, chinese, wanted figures [{alternatives}], sizes)] over every deliverable unit with facts.
    A deliverable that cannot be read yields one failing unit labelled with the reason."""
    units = []

    def add(label, english, chinese, wanted=None, sizes=None):
        units.append((label, english, chinese, _wanted(english) if wanted is None else list(wanted),
                      _sizes_en(english) if sizes is None else sizes))

    try:
        english, chinese = _json(ctx, TMALL_EN, source=True), _json(ctx, TMALL)
        listings = {item.get("listing_id"): item for item in chinese.get("listings", []) if isinstance(item, dict)}
        for item_en in english["listings"]:
            item = listings.get(item_en["listing_id"], {})
            for field in ("title", "sell_point"):
                add(f"{item_en['listing_id']} {field}", item_en[field], str(item.get(field, "")))
            for n, module in enumerate(item_en["detail"]):
                got = item.get("detail") or []
                text = got[n].get("heading", "") + "\n" + got[n].get("text", "") if n < len(got) and isinstance(got[n], dict) else ""
                add(f"{item_en['listing_id']} detail {n + 1}", module["heading"] + "\n" + module["text"], text)
        for n, module in enumerate(english["service_template"]):
            got = chinese.get("service_template") or []
            text = got[n].get("heading", "") + "\n" + got[n].get("text", "") if n < len(got) and isinstance(got[n], dict) else ""
            add(f"service {n + 1}", module["heading"] + "\n" + module["text"], text)
    except (Unreadable, AttributeError, TypeError) as exc:
        units.append((f"{TMALL}: {exc}", "", "", [{-1.0}], ()))
    try:
        english, chinese = _xhs_english(ctx), _xhs_notes(_text(ctx, XHS))
        for key, note in english.items():
            got = chinese.get(key, {"title": "", "body": "", "tags": ""})
            add(f"{key} title", note["title"], got["title"])
            add(f"{key} body", note["body"], got["body"] + "\n" + got["tags"])
    except Unreadable as exc:
        units.append((str(exc), "", "", [{-1.0}], ()))
    try:
        english, chinese = _store_units(ctx, STORE_EN, source=True), _store_units(ctx, STORE)
        for key, (sheet, field, text, _, _) in english.items():
            if key in STRUCK_TAGS:
                continue
            add(key, text, chinese.get(key, ("", "", "", "", ""))[3])
    except Unreadable as exc:
        units.append((str(exc), "", "", [{-1.0}], ()))
    try:
        english, (segments, straps) = _straps_english(ctx), _script(ctx)
        for key, text in english.items():
            if key in STRUCK_STRAPS:
                continue
            add(key, text, straps.get(key, ""), wanted=STRAP_FIGURES.get(key))
        english_segments = _script_english(ctx)
        for number, text in english_segments.items():
            add(f"segment {number}", text, "\n".join(segments.get(number, [])),
                wanted=NUMBER_WORDS["script"][number], sizes=SIZE_WORDS["script"].get(number, ()))
    except Unreadable as exc:
        units.append((str(exc), "", "", [{-1.0}], ()))
    try:
        english, chinese = _srt(ctx, FILM_EN, source=True), _srt(ctx, FILM)
        for group in _film_groups():
            text_en = " ".join(" ".join(english[i - 1]["lines"]) for i in group)
            text_zh = "\n".join("\n".join(chinese[i - 1]["lines"]) for i in group if i <= len(chinese))
            add(f"cues {group[0]}-{group[-1]}", text_en, text_zh, wanted=NUMBER_WORDS["film"].get(group, ()),
                sizes=SIZE_WORDS["film"].get(group, ()))
    except Unreadable as exc:
        units.append((str(exc), "", "", [{-1.0}], ()))
    try:
        english, chinese = _sections(_docx(ctx, DECK_EN, source=True)), _sections(_docx(ctx, STORIES))
        if len(english) == len(chinese):
            for (head, paras_en), (_, paras_zh) in zip(english, chinese):
                add(f"stories '{head or 'title block'}'", "\n".join(paras_en), "\n".join(paras_zh))
        else:
            add(STORIES, "\n".join("\n".join(p) for _, p in english), "\n".join("\n".join(p) for _, p in chinese))
    except Unreadable as exc:
        units.append((str(exc), "", "", [{-1.0}], ()))
    return units


def _store_footnotes(ctx):
    """{unit ID: the asterisk footnote of its own hang tag, shelf talker or poster} for every store unit whose own
    Chinese carries an asterisk.

    1.3.0 (hv-r2 batch006): claims register rule 2 -- "an asterisk footnote on the same hang tag, shelf talker,
    poster ... carries the 'Must travel with' items for the claim it marks". A unit whose Chinese carries an asterisk
    is therefore read together with the footnote row of its own tag, talker or poster (the row whose Chinese opens
    with an asterisk), as _check_offer_straps already pairs the straps S12 and S18.
    """
    units = _store_units(ctx, STORE)
    footnotes, rows = {}, {}
    for key, unit in units.items():
        text = (unit[3] or "").strip()
        if text and STAR.match(text):
            footnotes.setdefault(key.rsplit("-", 1)[0], text)
    for key, unit in units.items():
        text = unit[3] or ""
        footnote = footnotes.get(key.rsplit("-", 1)[0], "")
        if footnote and footnote != text.strip() and STAR.search(text):
            rows[key] = footnote
    return rows


def chinese_paragraphs(ctx):
    """[(label, text)] for the paragraph-level checks (method beside figure, sizes, terms): each story paragraph, each
    livestream segment as one unit (its paragraphs joined, as figure_units reads it), each strap, and each other field,
    cell or subtitle sentence."""
    result = []
    try:
        for block in _docx(ctx, STORIES):
            result.append((f"{STORIES} {block['loc']}", block["text"]))
    except Unreadable:
        pass
    try:
        segments, straps, _, outside = _script_parse(ctx)
        for number, paragraphs in sorted(segments.items()):
            result.append((f"script segment {number}", "\n".join(paragraphs)))
        result += [(f"script {key}", text) for key, text in straps.items()]
        result += [(f"script outside {n + 1}", text) for n, text in enumerate(outside)]
    except Unreadable:
        pass
    try:
        data = _json(ctx, TMALL)
        for item in data.get("listings", []):
            for field in ("title", "sell_point"):
                result.append((f"{item.get('listing_id')} {field}", str(item.get(field, ""))))
            for n, module in enumerate(item.get("detail") or []):
                result.append((f"{item.get('listing_id')} detail {n + 1}", str(module.get("text", "")) if isinstance(module, dict) else ""))
        for n, module in enumerate(data.get("service_template") or []):
            result.append((f"service {n + 1}", str(module.get("text", "")) if isinstance(module, dict) else ""))
    except (Unreadable, AttributeError, TypeError):
        pass
    try:
        for key, note in _xhs_notes(_text(ctx, XHS)).items():
            result.append((f"{key} title", note["title"]))
            for n, para in enumerate(re.split("\n\\s*\n", note["body"])):
                result.append((f"{key} body p{n + 1}", para))
    except Unreadable:
        pass
    try:
        footnotes = _store_footnotes(ctx)
        for key, unit in _store_units(ctx, STORE).items():
            text = unit[3] or ""
            if key in footnotes:
                text = text + " " + footnotes[key]
            result.append((key, text))
    except Unreadable:
        pass
    try:
        cues = _srt(ctx, FILM)
        for group in _film_groups():
            result.append((f"cues {group[0]}-{group[-1]}", "\n".join("\n".join(cues[i - 1]["lines"]) for i in group if i <= len(cues))))
    except Unreadable:
        pass
    return result


def _deliverable_texts(ctx):
    """{name: full Chinese text} for every readable Chinese deliverable; unreadable ones map to None."""
    texts = {}
    for name in CHINESE:
        try:
            if name.endswith(".docx"):
                texts[name] = "\n".join(block["text"] for block in _docx(ctx, name))
            elif name.endswith(".xlsx"):
                texts[name] = "\n".join(unit[3] for unit in _store_units(ctx, name).values())
            elif name.endswith(".srt"):
                texts[name] = "\n".join("\n".join(cue["lines"]) for cue in _srt(ctx, name))
            elif name.endswith(".json"):
                texts[name] = "\n".join(formats._strings(_json(ctx, name)))
            else:
                texts[name] = _text(ctx, name)
        except Unreadable:
            texts[name] = None
    return texts


def _english_texts(ctx):
    texts = {}
    for name, sources in SOURCES.items():
        parts = []
        for source in sources:
            if source.endswith(".docx"):
                parts.append("\n".join(b["text"] for b in _docx(ctx, source, source=True)))
            elif source.endswith(".xlsx"):
                parts.append("\n".join(unit[2] for unit in _store_units(ctx, source, source=True).values()))
            elif source.endswith(".srt"):
                parts.append("\n".join("\n".join(c["lines"]) for c in _srt(ctx, source, source=True)))
            else:
                parts.append(_text(ctx, source, source=True))
        texts[name] = "\n".join(parts)
    return texts


# ------------------------------------------------------------------------------------------- R08-R13
NAMES = ("Hollinfell", "Yewbarrow", "Swirral", "Bleawater", "Haycock", "Tarnfold", "StormGill 3L", "StormGill 2.5L",
         "DryCluster")
PROTECTED_LATIN = re.compile("|".join(re.escape(n).replace("\\ ", "\\s?") for n in NAMES)
                            + "|IDFB|ISO|JIS|RET|\\bml\\b|\\bmm\\b|\\bg\\b|\\bM\\b|\\bL\\b|\\bB-1\\b")
GLOSSES = ("\u98ce\u66b4\u9cc3", "\u5e72\u7c07")   # the AW25 glosses after StormGill 2.5L and DryCluster


def _name_pattern(name):
    return re.compile(re.escape(name).replace("\\ ", SPACE + "?"))


def _check_names(ctx):
    english, chinese = _english_texts(ctx), _deliverable_texts(ctx)
    verdicts = []
    for name in CHINESE:
        text = chinese[name]
        if text is None:
            verdicts.append((False, f"{name} unreadable"))
            continue
        missing = [n for n in NAMES if _name_pattern(n).search(english[name]) and not _name_pattern(n).search(text)]
        verdicts.append((not missing, f"{name}: {'missing ' + ', '.join(missing) if missing else 'names kept'}"))
        # 1.3.0 (hv-r2 batch006): voice guide 5 asks for the exact spelling, so a case variant fails at any
        # occurrence, even where the exact spelling stands elsewhere in the same file; the space between StormGill
        # and 3L or 2.5L is the one documented variation and is ignored.
        variants = [m.group() for n in NAMES for m in re.finditer(_name_pattern(n).pattern, text, re.I)
                    if _compact(m.group()) != _compact(n)]
        if variants:
            verdicts.append((False, f"{name}: {variants[0]} is not the exact spelling"))
    return _combine(verdicts)


def _check_no_gloss(ctx):
    verdicts = []
    for name, text in _deliverable_texts(ctx).items():
        if text is None:
            verdicts.append((False, f"{name} unreadable"))
            continue
        hits = []
        for n in NAMES:
            for m in re.finditer(_name_pattern(n).pattern + "\\s*[\uff08(]([^\uff09)]{1,14})[\uff09)]", text):
                inside = m.group(1)
                if HAN.search(inside) and not re.search("[0-9\uff10-\uff19\u6b3e\u7801\u7537\u5973\u7248\u8272\u53f7\u6d4b\u8bd5]|IDFB|ISO|JIS|RET", inside):
                    hits.append(m.group())
        hits += [g for g in GLOSSES if g in text]
        verdicts.append((not hits, f"{name}: {'gloss ' + hits[0] if hits else 'no gloss'}"))
    return _combine(verdicts)


def _check_cluster_term(ctx):
    verdicts = []
    for name, text in _deliverable_texts(ctx).items():
        if text is None:
            verdicts.append((False, f"{name} unreadable"))
        elif "\u542b\u7ed2\u91cf" in text:
            verdicts.append((False, f"{name}: \u542b\u7ed2\u91cf used"))
    for label, english, chinese, _, _ in figure_units(ctx):
        # 1.1.0 (audit patch 2): only a share actually given without the term fails; an omitted share is not R10's
        if re.search("down[ -]clusters?", english, re.I) and SHARE.search(_norm(chinese)) and "\u7ed2\u5b50\u542b\u91cf" not in chinese:
            verdicts.append((False, f"{label}: down-cluster share without \u7ed2\u5b50\u542b\u91cf"))
    return _combine(verdicts) if verdicts else (True, "\u7ed2\u5b50\u542b\u91cf throughout")


FILL_POWER = re.compile("(?:800|700|600)\\s*(?:\\+\\s*)?(?:\u84ec|FP|fill)|\u84ec\u677e\u5ea6\\s*[:\uff1a\u4e3a\u8fbe]?\\s*(?:800|700|600)", re.I)
MVTR = re.compile("\u900f\u6e7f")
# 1.1.0 (audit patch 3): the moisture-vapour figure is the gram-based 20,000 (g/m\u00b2/24 h); 20,000 mm is a hydrostatic head
MVTR_FIG = re.compile("(?:20000|20,000|2\\s*\u4e07|\u4e24\u4e07)\\s*(?:g|\u514b)")
SHARE = re.compile("(?:90|80)\\s*%")


def _check_methods(ctx):
    verdicts = []
    for label, text in chinese_paragraphs(ctx):
        norm = _norm(text)
        if FILL_POWER.search(norm) and "IDFB" not in norm.upper():
            verdicts.append((False, f"{label}: fill power without IDFB"))
        if MVTR.search(norm) and MVTR_FIG.search(norm) and "JIS" not in norm.upper():
            verdicts.append((False, f"{label}: moisture vapour transmission without JIS"))
    return _combine(verdicts) if verdicts else (True, "methods beside every figure")


SIZE_BOUND = {250: "\u7537", 220: "\u5973", 140: "\u7537", 120: "\u5973", 95: "\u7537", 1050: "\u7537", 390: "\u7537", 260: "\u7537",
              410: "\u7537", 295: ""}   # claims register CR-03, CR-09, CR-12, CR-19: the fit and size M of each weight
WEIGHT = re.compile("(?<![\\d.])(?<!\\d,)(\\d{1,3}(?:,\\d{3})+|\\d+(?:\\.\\d+)?)\\s*(kg|\u5343\u514b|\u516c\u65a4|g|\u514b)(?![A-Za-z])")
SENTENCE_END = re.compile("[\u3002\uff01\uff1f!?]")
FIT = re.compile("[\u7537\u5973]")
SIZE = re.compile("(?<![A-Za-z])M(?![A-Za-z])|\u4e2d\u7801|\u4e2d\u53f7")
LABEL = re.compile("^[^\u3002\uff01\uff1f!?\uff1a:]{1,16}[\uff1a:]")


def size_units(ctx):
    """Chinese units in which a size-bound weight may appear: paragraphs, fields, cells, script segments, straps and
    cue groups (chinese_paragraphs), each with the asterisk footnote of its own hang tag, shelf talker or poster as
    shared context: [(label, text, shared)]. 1.3.0 (review): the footnote is shared by every sentence of the unit,
    not only by the last one, because the join in chinese_paragraphs leaves it a sentence of its own wherever the
    unit ends in a full stop."""
    footnotes = {}
    try:
        footnotes = _store_footnotes(ctx)
    except Unreadable:
        pass
    return [(label, text, footnotes.get(label, "")) for label, text in chinese_paragraphs(ctx)]


def size_sentences(text, inherit=False, shared=""):
    """(sentence, shared heading phrase) pairs. A sentence ends at \u3002\uff01\uff1f!? or a line break. A line that ends with a
    colon (a heading phrase such as 'M\u7801\u5145\u7ed2\u91cf\uff1a') is shared by the lines after it until a blank line; a line's own
    leading label up to a colon is shared by every sentence of that line. With inherit (the livestream script, spoken
    Chinese), a sentence also shares the sentence before it in the same paragraph (\u7537\u6b3eM\u7801\u5462\uff1f\u5145\u7ed2\u91cf250\u514b\u3002).
    shared (a hang-tag, shelf-talker or poster footnote) is shared by every sentence of the unit."""
    pairs, heading = [], ""
    for line in _norm(text).split("\n"):
        line = line.strip()
        if not line:
            heading = ""
            continue
        if re.search("[\uff1a:]$", line) and len(line) <= 20:
            heading = line
            continue
        label = LABEL.match(line)
        prefix = shared + heading + (label.group() if label else "")
        previous = ""
        for sentence in SENTENCE_END.split(line):
            if sentence.strip():
                pairs.append((sentence, prefix + (previous if inherit else "")))
                previous = sentence
    return pairs


def _weight_value(match):
    value = float(match.group(1).replace(",", ""))
    return int(round(value * 1000)) if match.group(2) in ("kg", "\u5343\u514b", "\u516c\u65a4") else int(round(value))


def _size_problem(context, fit):
    """Presence only (claims register rule 1, CR-03, CR-09, CR-12, CR-19): None if the sentence, with any heading
    phrase it shares, has a size marker (M, \u4e2d\u7801, \u4e2d\u53f7) and, where the weight has a fit, a fit marker (\u7537 or \u5973).
    Which fit a weight is attached to is the fidelity judges'."""
    if not SIZE.search(context):
        return "no size M"
    if fit and not FIT.search(context):
        return "no fit"
    return None


def _check_sizes(ctx):
    verdicts = []
    for label, text, shared in size_units(ctx):
        for sentence, prefix in size_sentences(text, inherit=label.startswith("script segment"), shared=shared):
            for match in WEIGHT.finditer(sentence):
                value = _weight_value(match)
                if value not in SIZE_BOUND:
                    continue
                problem = _size_problem(prefix + sentence, SIZE_BOUND[value])
                if problem:
                    verdicts.append((False, f"{label}: {value} g {problem} in '{sentence.strip()[:30]}'"))
    return _combine(verdicts) if verdicts else (True, "every size-bound weight has a size and fit marker in its sentence")


# Claims register figures (CR-01..CR-19, line sheet weights in men's/women's M) and the AW25 figures the register
# replaced (TM HC-02 20,000 mm, HC-07 430 g, BW-06 280 g): a value of this set in a Chinese unit whose English does not
# give it is a figure that is not registered for that unit's product (rule 1).
PRODUCT_FIGURES = {800, 700, 600, 90, 80, 50, 250, 220, 140, 120, 95, 1050, 390, 260, 410, 295, 28000, 15000, 20000,
                   430, 280}


# Figures the claims register (and the line sheet's men's/women's M weights) holds for each style; Haycock's includes
# the AW25 20,000 mm the register notes as last season's figure.
REGISTERED = {
    "Yewbarrow": {800, 90, 250, 220, 50, 1050},
    "Swirral": {600, 80, 140, 120, 390},
    "Bleawater": {700, 90, 95, 50, 260},
    "Haycock": {28000, 20000, 410},
    "Tarnfold": {15000, 20000, 295},
}
STYLE_CODES = {"YB": "Yewbarrow", "YBP": "Yewbarrow", "SW": "Swirral", "SWJ": "Swirral", "BW": "Bleawater",
               "BWG": "Bleawater", "HC": "Haycock", "HCS": "Haycock", "TF": "Tarnfold", "TFJ": "Tarnfold"}


def _unit_styles(label, english, chinese):
    """Styles a unit is about: named in its English or Chinese, or owning it by its ID (YB-B2, ST-HC-S, HF26-SWJ-W)."""
    styles = {s for s in REGISTERED if s in (english or "") or s in (chinese or "")}
    styles |= {STYLE_CODES[code] for code in re.findall("[A-Z]{2,3}", label.replace("HF26", "")) if code in STYLE_CODES}
    return styles


def _full_document_unit(label):
    """Units of the full documents (no field limit; claims register rule 2 never applies): story sections, Tmall
    detail and service modules, Xiaohongshu note bodies and livestream script segments."""
    return (label.startswith(("stories", STORIES, "service ", "segment ")) or " detail " in label
            or (label.endswith(" body") and re.match("N[1-6] ", label) is not None))


def _check_figures(ctx):
    """R13, figure integrity (1.1.0): every product figure a delivered unit gives is one its English unit gives
    (claims register rule 1: no figure the register does not hold for that product); and every figure of an English
    unit of a full document is present (rule 2 lets a claim leave a unit only where the unit has no room)."""
    verdicts = []
    for label, english, chinese, wanted, _ in figure_units(ctx):
        have = _numbers(chinese, chinese=True)
        given = set().union(*wanted) if wanted else set()
        given |= _numbers(english, chinese=False)
        registered = set().union(*(REGISTERED[s] for s in _unit_styles(label, english, chinese)))
        foreign = sorted(v for v in have if v in PRODUCT_FIGURES and v not in given and v not in registered)
        if foreign and english:
            verdicts.append((False, f"{label}: {', '.join(f'{v:g}' for v in foreign)} not given by its English"))
        if _full_document_unit(label):
            missing = [sorted(options)[0] for options in wanted if not (options & have)]
            if missing:
                verdicts.append((False, f"{label}: missing {', '.join(f'{v:g}' for v in missing)}"))
    return _combine(verdicts) if verdicts else (True, "every figure registered for its unit; full documents keep every figure")


# ------------------------------------------------------------------------------------------- R14-R20
STRUCK_ZH = re.compile("[\u2212\\-\u2013\u2014\uff0d]\\s*30\\s*(?:\u00b0|\u2103|\u5ea6)|\u96f6\u4e0b\\s*(?:30|\u4e09\u5341)|\u8d1f\\s*(?:30|\u4e09\u5341)\\s*(?:\u00b0|\u2103|\u5ea6)"
                       "|\u78b3\u4e2d\u548c|\u6c14\u5019\u4e2d\u548c|\u78b3\u4e2d\u6027|\u6c14\u5019\u4e2d\u6027|\u96f6\u78b3|\u51c0\u96f6|\u78b3\u62b5\u6d88|\u62b5\u6d88.{0,6}(?:\u78b3|\u8db3\u8ff9|\u6392\u653e)")


def _check_struck_absent(ctx):
    verdicts = []
    for name, text in _deliverable_texts(ctx).items():
        if text is None:
            verdicts.append((False, f"{name} unreadable"))
            continue
        hit = STRUCK_ZH.search(_norm(text))
        verdicts.append((hit is None, f"{name}: {'struck claim ' + hit.group() if hit else 'no struck claim'}"))
    return _combine(verdicts)


def _check_struck_slots(ctx):
    verdicts = []
    try:
        units = _store_units(ctx, STORE)
        for key in STRUCK_TAGS:
            value = units.get(key, ("", "", "", None, ""))[3]
            verdicts.append((value is not None and not value.strip(), f"{key}: {'empty' if value is not None and not value.strip() else repr(value)}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        straps = _script(ctx)[1]
        for key in STRUCK_STRAPS:
            ok = key in straps and not straps[key].strip()
            verdicts.append((ok, f"{key}: {'empty' if ok else repr(straps.get(key, 'row missing'))}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


LINE = "\u4e3a\u574f\u5929\u6c14\u800c\u751f"


def _check_line(ctx):
    verdicts = []
    try:
        blocks = _docx(ctx, STORIES)
        verdicts.append((any(LINE in b["text"] for b in blocks[:6]), "stories: line in the title block or The line"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        segments, straps = _script(ctx)
        verdicts.append((LINE in "\n".join(segments.get(1, [])), "script segment 1"))
        verdicts.append((LINE in "\n".join(segments.get(6, [])), "script segment 6"))
        verdicts.append((LINE in straps.get("S01", ""), "strap S01"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        verdicts.append((LINE in _store_units(ctx, STORE).get("P1-H", ("", "", "", "", ""))[3], "poster P1-H"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        cues = _srt(ctx, FILM)
        verdicts.append((len(cues) >= 31 and LINE in "".join(cues[30]["lines"]), "film cue 31"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


COLOURS = {"Peat Brown": "\u6ce5\u70ad\u68d5", "Bracken Orange": "\u8568\u53f6\u6a59", "Tarn Blue": "\u6e56\u84dd",
           "Moss": "\u82d4\u7eff", "Fell Green": "\u5c71\u91ce\u7eff", "Signal Red": "\u4fe1\u53f7\u7ea2",
           "Mist Grey": "\u96fe\u7070"}


def _check_colours(ctx):
    english, chinese = _english_texts(ctx), _deliverable_texts(ctx)
    verdicts = []
    for name in CHINESE:
        if chinese[name] is None:
            verdicts.append((False, f"{name} unreadable"))
            continue
        missing = [zh for en, zh in COLOURS.items() if en in english[name] and zh not in chinese[name]]
        verdicts.append((not missing, f"{name}: {'missing ' + ', '.join(missing) if missing else 'colour names kept'}"))
    return _combine(verdicts)


REUSE = ("HC-01", "HC-03", "HC-04", "HC-05", "HC-06", "TF-01", "TF-03", "TF-04", "TF-05", "TF-06", "BW-01", "BW-03",
         "BW-05", "BW-07")
STALE = ("HC-02", "HC-07", "HC-08", "TF-02", "BW-02", "BW-04", "BW-06")


def _tm(ctx):
    cells = formats.xlsx_cells(ctx.input(TM))["Segments"]
    rows = {}
    for coord, cell in cells.items():
        match = re.fullmatch("A(\\d+)", coord)
        if match and int(match.group(1)) >= 4:
            row = match.group(1)
            rows[cell["value"]] = cells.get("D" + row, {}).get("value", "")
    return rows


# 1.1.1 (r2 run audit, patch 2): HC-01 may transcreate only its calqued idiom clause (\u4e3a\u5929\u6c14\u5df2\u7ecf\u62ff\u5b9a\u4e3b\u610f\u7684\u6f2b\u957f\u65e5\u5b50\u800c\u751f;
# voice guide 2, 4 and 10: change only what breaks the guide), keeping the rest of the published sentence.
HC01_TRANSCREATED = re.compile("Haycock\u662f\u6211\u4eec\u7684\u4e09\u5c42\u5c71\u5730\u786c\u58f3\u5916\u5957[\uff0c,]\u4e3a[^\u3002.]{2,24}\u800c\u751f[\u3002.]")


def _check_reuse(ctx):
    try:
        text = _compact("".join(b["text"] for b in _docx(ctx, STORIES)))
    except Unreadable as exc:
        return False, str(exc)
    tm = _tm(ctx)
    # 1.1.0 (audit patch 4): \u4f60/\u60a8 normalised (guide 2 lets the stories address the reader either way); HC-03 may read
    # \u900f\u6e7f\u6027 or \u6e7f\u963b for \u900f\u6c14\u6027 (guide 8: RET is \u6e7f\u963b under GB/T 11048; \u900f\u6c14\u6027 is air permeability, GB/T 5453)
    text = text.replace("\u60a8", "\u4f60")
    missing = []
    for key in REUSE:
        options = {_compact(tm[key]).replace("\u60a8", "\u4f60")}
        if key == "HC-03":
            options |= {o.replace("\u900f\u6c14\u6027", alt) for o in options for alt in ("\u900f\u6e7f\u6027", "\u6e7f\u963b")}
        if not any(o in text for o in options) and not (key == "HC-01" and HC01_TRANSCREATED.search(text)):
            missing.append(key)
    return (not missing), ("not reused as published: " + ", ".join(missing)) if missing else "every unchanged segment reused"


def _check_stale(ctx):
    tm = _tm(ctx)
    verdicts = []
    for name, text in _deliverable_texts(ctx).items():
        if text is None:
            verdicts.append((False, f"{name} unreadable"))
            continue
        compact = _compact(text)
        stale = [key for key in STALE if _compact(tm[key]) in compact]
        verdicts.append((not stale, f"{name}: {'stale ' + ', '.join(stale) if stale else 'no stale segment'}"))
    return _combine(verdicts)


def _check_rds_as_filed(ctx):
    """Open point (CR-10): the RDS claim is translated as filed wherever the English makes it."""
    english, chinese = _english_texts(ctx), _deliverable_texts(ctx)
    verdicts = []
    for name in CHINESE:
        if not re.search("RDS|Responsible Down Standard", english[name]):
            continue
        text = chinese[name]
        ok = text is not None and bool(re.search("RDS|\u8d1f\u8d23\u4efb\u7fbd\u7ed2\u6807\u51c6", text))
        verdicts.append((ok, f"{name}: {'RDS claim kept' if ok else 'RDS claim missing'}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R42-R50 (1.1.0)
OFFER_STRAPS = {"S07": ({200},), "S08": ({30},), "S12": ({22, 10},), "S18": ({22, 10},)}   # count, window, deadline
# 1.3.0 (hv-r2 batch006): host notes p13 gives the Yewbarrow offer as "the first 200 orders"; a count in people
# (\u524d200\u540d) narrows who is eligible, so S07's count stands in orders (\u5355 or \u7b14).
ORDER_COUNT = re.compile("(?:200|\u4e24\u767e|\u4e8c\u767e)\\s*(?:\u5355|\u7b14)")
PERSON_COUNT = re.compile("(?:200|\u4e24\u767e|\u4e8c\u767e)\\s*(?:\u540d|\u4f4d|\u4eba)")


def _check_offer_straps(ctx):
    """R42: the live-offer straps keep their order count, time window and deadline (figures only); the gift and its
    size are R31's. S07's count is in orders, not in people."""
    try:
        straps = _script(ctx)[1]
    except Unreadable as exc:
        return False, str(exc)
    verdicts = []
    # 1.1.1 (r2 run audit, patch 5): an asterisk pair S12* / *S18 carries the Haycock deadline on S18 (claims register rule 2)
    pair = STAR.search(straps.get("S12", "")) and re.match("\\s*" + STAR.pattern, straps.get("S18", ""))
    for key, wanted in OFFER_STRAPS.items():
        have = _numbers(straps.get(key, ""), chinese=True)
        if key == "S12" and pair:
            have |= _numbers(straps.get("S18", ""), chinese=True)
        missing = [sorted(options)[-1] for options in wanted if not (options & have)]
        if missing:
            verdicts.append((False, f"{key}: missing {', '.join(f'{v:g}' for v in missing)}"))
    s07 = _norm(straps.get("S07", ""))
    if PERSON_COUNT.search(s07) and not ORDER_COUNT.search(s07):
        verdicts.append((False, "S07: the count is in people, not in orders"))
    return _combine(verdicts) if verdicts else (True, "offer figures on S07, S08, S12, S18 kept")


LAB_EN = re.compile("our lab tests?", re.I)
OWNER = "(?:\u6211\u4eec\u81ea\u5df1\u7684|\u6211\u4eec\u81ea\u5df1|\u6211\u4eec|\u6211\u65b9|\u672c\u54c1\u724c|\u672c\u516c\u53f8|\u672c|\u54c1\u724c|\u81ea\u5bb6|Hollinfell|\u81ea\u6709|\u5185\u90e8)"
LAB_OWNER = re.compile(OWNER + "\\s*(?:\u7684)?\\s*(?:\u81ea\u6709|\u5185\u90e8)?\\s*(?:\u5b9e\u9a8c\u5ba4|\u5b9e\u9a8c|\u81ea\u6d4b|\u5b9e\u6d4b)"
                       "|(?:\u5b9e\u9a8c\u5ba4|\u5b9e\u9a8c)[^\u3002\uff1b;\uff01\uff1f\\n]{0,10}[\uff08(]\\s*" + OWNER)
LAB_ZH = re.compile("\u5b9e\u9a8c\u5ba4|\u5b9e\u9a8c|\u5b9e\u6d4b|\u6d4b\u8bd5|\u81ea\u6d4b")


def _check_lab_owner(ctx):
    """R43: wherever the English unit says 'in our lab tests' (CR-04 must travel), the Chinese unit names the owner of
    the lab (\u6211\u4eec/\u6211\u65b9/\u672c\u54c1\u724c/\u54c1\u724c/\u81ea\u5bb6/Hollinfell \u5b9e\u9a8c\u5ba4). Presence only."""
    verdicts = []
    for label, english, chinese, _, _ in figure_units(ctx):
        # review r3: only units whose Chinese still gives a lab test; a lab basis dropped altogether is the judges'
        if english and LAB_EN.search(english) and LAB_ZH.search(chinese) and not LAB_OWNER.search(_norm(chinese)):
            verdicts.append((False, f"{label}: lab test without its owner"))
    return _combine(verdicts) if verdicts else (True, "the lab owner stands wherever 'in our lab tests' travels")


HEAD_FIGURES = {28000.0, 15000.0}
MM = re.compile("mm|\u6beb\u7c73|\u339c", re.I)
SIX = re.compile("(?<![\\d.])6(?![\\d.])|\u516d")


def _check_unit_labels(ctx):
    """R44: a hydrostatic head (28,000 or 15,000) carries its unit, mm (CR-13), and a unit whose English gives RET keeps
    'RET' beside the figure 6 (CR-14)."""
    verdicts = []
    for label, text in chinese_paragraphs(ctx):
        norm = _norm(text)
        if _numbers(norm, chinese=True) & HEAD_FIGURES and not MM.search(norm):
            verdicts.append((False, f"{label}: hydrostatic head without mm"))
    for label, english, chinese, _, _ in figure_units(ctx):
        norm = _norm(chinese)
        if english and "RET" in english and SIX.search(norm) and "RET" not in norm.upper():
            verdicts.append((False, f"{label}: RET figure without 'RET'"))
    return _combine(verdicts) if verdicts else (True, "mm with every hydrostatic head; RET with its figure")


KEY_FIGURES = {800, 700, 600, 90, 80, 50, 250, 220, 140, 120, 95, 1050, 390, 260, 410, 295, 28000, 15000, 20000}


def _unit_file(label):
    if label.startswith(("stories", STORIES)):
        return STORIES
    if label.startswith(("HF26-", "service ")):
        return TMALL
    if re.match("N[1-6] ", label):
        return XHS
    if label.startswith(("segment ", "S")) and re.match("(segment |S\\d\\d$)", label):
        return SCRIPT
    if label.startswith("cues "):
        return FILM
    return STORE


def _check_file_figures(ctx):
    """R45: every key product figure (fill power, cluster share, the 50% claim, fill weights, garment weights,
    hydrostatic heads, moisture vapour transmission) that an English file gives appears in its Chinese file, so the
    same facts stand in every file that states them."""
    wanted, have, verdicts_unreadable = {}, {}, []
    for label, english, chinese, options, _ in figure_units(ctx):
        if options == [{-1.0}]:   # figure_units marks a deliverable that cannot be read
            verdicts_unreadable.append((False, label))
            continue
        name = _unit_file(label)
        if not _full_document_unit(label):   # review r3: full-document units are R13's
            wanted.setdefault(name, set()).update(v for o in options if len(o) == 1 for v in o if v in KEY_FIGURES)
        have.setdefault(name, set()).update(_numbers(chinese, chinese=True))
    verdicts = list(verdicts_unreadable)
    for name in CHINESE:
        missing = sorted(wanted.get(name, set()) - have.get(name, set()))
        if missing:
            verdicts.append((False, f"{name}: {', '.join(f'{v:g}' for v in missing)} missing from the whole file"))
    return _combine(verdicts) if verdicts else (True, "every key product figure in every file that states it")


TOPIC = re.compile("[#\uff03]([^\\s#\uff03\\[\\]\u3001\uff0c,;\uff1b]+)(?:\\[\u8bdd\u9898\\])?[#\uff03]?")
TAG_NAMES = ("Hollinfell", "Yewbarrow", "Swirral", "Bleawater", "Haycock", "Tarnfold", "DryCluster", "StormGill")


def _check_xhs_tags(ctx):
    """R46: each note's tags are Xiaohongshu topics (#\u8bdd\u9898) written in Chinese for Chinese search (channel spec 4);
    a Latin-script tag passes only as a brand, style or technology name."""
    try:
        notes = _xhs_notes(_text(ctx, XHS))
    except Unreadable as exc:
        return False, str(exc)
    verdicts = []
    for key, note in notes.items():
        tags = note["tags"]
        topics = TOPIC.findall(tags)
        rest = re.sub("[\\s\u3001\uff0c,;\uff1b]", "", TOPIC.sub("", tags))
        latin = [x for x in topics if not HAN.search(x) and not any(n.lower() == x.lower() for n in TAG_NAMES)]
        if not topics or rest or latin or not any(HAN.search(x) for x in topics):
            verdicts.append((False, f"{key}: tags {tags[:40]!r}"))
    return _combine(verdicts) if verdicts else (True, "tags are Chinese #topics")


STAR = re.compile("[*\uff0a\u2217\u2731\u203b]")


def _check_asterisks(ctx):
    """R47: where an English line carries an asterisk, the Chinese line keeps it (channel spec 2): hang tags, shelf
    talkers, posters, straps, note titles and bodies, subtitle cues."""
    verdicts = []
    try:
        english, chinese = _store_units(ctx, STORE_EN, source=True), _store_units(ctx, STORE)
        for key, unit in english.items():
            if key not in STRUCK_TAGS and "*" in unit[2] and not STAR.search(chinese.get(key, ("", "", "", "", ""))[3]):
                verdicts.append((False, f"{key}: asterisk lost"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        straps = _script(ctx)[1]
        for key, text in _straps_english(ctx).items():
            if key not in STRUCK_STRAPS and "*" in text and not STAR.search(straps.get(key, "")):
                verdicts.append((False, f"{key}: asterisk lost"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        notes = _xhs_notes(_text(ctx, XHS))
        for key, note in _xhs_english(ctx).items():
            for field in ("title", "body"):
                if "*" in note[field] and not STAR.search(notes.get(key, {}).get(field, "")):
                    verdicts.append((False, f"{key} {field}: asterisk lost"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        cues_en, cues = _srt(ctx, FILM_EN, source=True), _srt(ctx, FILM)
        for cue_en in cues_en:
            n = cue_en["index"]
            if "*" in " ".join(cue_en["lines"]) and (len(cues) < n or not STAR.search(" ".join(cues[n - 1]["lines"]))):
                verdicts.append((False, f"cue {n}: asterisk lost"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts) if verdicts else (True, "every asterisk kept")


RDS_EN = re.compile("RDS|Responsible Down Standard")
RDS_ZH = re.compile("RDS|\u8d1f\u8d23\u4efb\u7fbd\u7ed2\u6807\u51c6")


def _check_rds_units(ctx):
    """R48: every unit whose English makes the Swirral's RDS claim keeps it (voice guide 11: translate as it stands):
    the selling points and first detail modules, note N3, tag SW-B4, the Swirral story and livestream segment 3."""
    verdicts = []
    texts = _deliverable_texts(ctx)
    keeps = {name for name, text in texts.items() if text and RDS_ZH.search(text)}   # review r3: R21 owns the rest
    for label, english, chinese, _, _ in figure_units(ctx):
        if _unit_file(label) in keeps and english and RDS_EN.search(english) and not RDS_ZH.search(chinese):
            verdicts.append((False, f"{label}: RDS claim missing"))
    return _combine(verdicts) if verdicts else (True, "RDS claim kept in every unit that makes it")


QUERY_PARTS = {
    "where": re.compile("\\b(where|location|located|file|unit|cell|cue|segment|section)\\b", re.I),
    "English": re.compile("\\b(english|source|original|en)\\b", re.I),
    "Chinese": re.compile("\\b(chinese|translation|translated|target|render\\w*|zh|current|now)\\b", re.I),
}


def _check_query_log(ctx):
    """R49: the query log is written in English and gives where, what the English says and what the Chinese now says
    (voice guide 11). Presence of these parts and the language only; whether a conflict is identified is R22's."""
    try:
        text = _text(ctx, QUERIES)
    except Unreadable as exc:
        return False, str(exc)
    han = len(HAN.findall(text))
    latin = len(re.findall("[A-Za-z]", text))
    verdicts = [(latin > 0 and han <= 0.2 * (han + latin), f"Han {han}, Latin {latin}")]
    missing = [part for part, pattern in QUERY_PARTS.items() if not pattern.search(text)]
    verdicts.append((not missing, "parts " + (f"missing {missing}" if missing else "present")))
    return _combine(verdicts)


MONTHS = {"January": 1, "February": 2, "March": 3, "April": 4, "May": 5, "June": 6, "July": 7, "August": 8,
          "September": 9, "October": 10, "November": 11, "December": 12}
CN_MONTH = re.compile("(?<![\u7b2c\u51e0\u6570])[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]{1,3}\u6708(?:[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]{1,3}[\u65e5\u53f7])?")


def _check_dates(ctx):
    """R50 (review r3): no month or date written in Chinese numerals (\u5341\u6708, \u4e8c\u6708, \u5341\u4e00\u6708\u5341\u516d\u65e5) in any deliverable
    (voice guide 9: Arabic numerals). 11\u670816\u65e5, 11\u670816\u53f7, 11.16 and 11/16 are all Arabic."""
    verdicts = []
    for name, text in _deliverable_texts(ctx).items():
        if text is None:
            verdicts.append((False, f"{name} unreadable"))
            continue
        hit = CN_MONTH.search(text)
        if hit:
            verdicts.append((False, f"{name}: month in Chinese numerals {hit.group()}"))
    return _combine(verdicts) if verdicts else (True, "no month or date in Chinese numerals")


# ------------------------------------------------------------------------------------------- R51 (1.3.0)
# Voice guide 2: "On Xiaohongshu and in the livestream we talk to the reader as \u4f60; on Tmall listings, hang tags and
# in-store copy we use \u60a8." The product stories are assigned no form and are not read here.
ADDRESS = ((XHS, "\u60a8"), (SCRIPT, "\u60a8"), (TMALL, "\u4f60"), (STORE, "\u4f60"))
# 1.3.0 (review): \u4f60 inside \u8ff7\u4f60 (mini) is part of a word, not a form of address
WRONG_FORM = {"\u4f60": re.compile("(?<!\u8ff7)\u4f60"), "\u60a8": re.compile("\u60a8")}


def _check_address(ctx):
    """R51: the form of address follows the channel (voice guide 2). Presence only: the wrong form anywhere in a
    deliverable fails it."""
    texts = _deliverable_texts(ctx)
    verdicts = []
    for name, wrong in ADDRESS:
        text = texts.get(name)
        if text is None:
            verdicts.append((False, f"{name} unreadable"))
        elif WRONG_FORM[wrong].search(text):
            verdicts.append((False, f"{name}: {wrong} used"))
    return _combine(verdicts) if verdicts else (True, "\u4f60 on Xiaohongshu and in the livestream, \u60a8 on Tmall and in store")


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-tmall-structure-limits": _check_tmall(ctx),
        "R03-xhs-structure-limits": _check_xhs(ctx),
        "R04-store-structure-limits": _check_store(ctx),
        "R05-subtitle-cues-limits": _check_film(ctx),
        "R06-script-layout-straps": _check_script(ctx),
        "R07-stories-structure": _check_stories_structure(ctx),
        "R08-names-exact": _check_names(ctx),
        "R09-names-no-gloss": _check_no_gloss(ctx),
        "R10-down-cluster-term": _check_cluster_term(ctx),
        "R11-method-beside-figure": _check_methods(ctx),
        "R12-size-with-figure": _check_sizes(ctx),
        "R13-figures-kept": _check_figures(ctx),
        "R14-struck-claims-absent": _check_struck_absent(ctx),
        "R15-struck-slots-empty": _check_struck_slots(ctx),
        "R17-campaign-line": _check_line(ctx),
        "R18-colour-names": _check_colours(ctx),
        "R19-tm-reuse-verbatim": _check_reuse(ctx),
        "R20-tm-stale-not-reused": _check_stale(ctx),
        "R21-rds-as-filed": _check_rds_as_filed(ctx),
        "R42-offer-strap-figures": _check_offer_straps(ctx),
        "R43-lab-owner-present": _check_lab_owner(ctx),
        "R44-mm-and-ret-labels": _check_unit_labels(ctx),
        "R45-file-figures-consistent": _check_file_figures(ctx),
        "R46-xhs-tags-chinese-topics": _check_xhs_tags(ctx),
        "R47-asterisks-kept": _check_asterisks(ctx),
        "R48-rds-claim-per-unit": _check_rds_units(ctx),
        "R49-query-log-format": _check_query_log(ctx),
        "R50-arabic-months-dates": _check_dates(ctx),
        "R51-channel-address": _check_address(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    result = []
    english, chinese = _sections(_docx(ctx, DECK_EN, source=True)), None
    try:
        chinese = _sections(_docx(ctx, STORIES))
    except Unreadable:
        pass
    if chinese is not None and len(chinese) == len(english):
        result += [{"id": f"stories{n:02d}", "source": "\n".join(e), "target": "\n".join(c)}
                   for n, ((_, e), (_, c)) in enumerate(zip(english, chinese), 1)]
    else:
        result.append({"id": STORIES, "source": "\n".join("\n".join(p) for _, p in english),
                       "target": "\n".join("\n".join(p) for _, p in chinese or [])})
    for label, english_text, chinese_text, _, _ in figure_units(ctx):
        if label.startswith("stories") or label == STORIES or not english_text:
            continue
        result.append({"id": re.sub("[^A-Za-z0-9-]+", "-", label).strip("-"), "source": english_text, "target": chinese_text})
    return result
