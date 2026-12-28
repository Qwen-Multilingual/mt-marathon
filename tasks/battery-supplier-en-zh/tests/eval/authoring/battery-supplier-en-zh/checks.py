"""Deterministic checks and MQM unit alignment for battery-supplier-en-zh (1.2.0)."""
import json
import re

from tools.mtm import formats

LETTER = "supplier-letter.zh-CN.docx"
MINUTES = "review-minutes.zh-CN.docx"
ANNEX = "sqa-annex-c.zh-CN.docx"
LOG = "action-log.zh-CN.xlsx"
NOTICES = "portal-notices.zh-CN.json"
GM = "gm-messages.zh-CN.json"
SMS = "sms-reminders.zh-CN.json"
CARD = "eol-station-card.zh-CN.pptx"
CORRECTION = "correction-notice.zh-CN.json"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (LETTER, MINUTES, ANNEX, LOG, NOTICES, GM, SMS, CARD, CORRECTION, QUERIES)
LETTER_EN = "pack/supplier-letter.en.docx"
MINUTES_EN = "pack/review-minutes-2026-10.en.docx"
CARD_EN = "pack/eol-station-card.en.pptx"
ANNEX_EN = "contract/sqa-annex-c-rev3.0.en.docx"
ANNEX21_EN = "contract/sqa-annex-c-rev2.1.en.docx"
ANNEX21_ZH = "contract/sqa-annex-c-rev2.1.zh-CN.docx"
LOG_EN = "portal/action-log.en.xlsx"
NOTICES_EN = "portal/portal-notices.en.json"
GM_EN = "portal/gm-messages.en.json"
SMS_EN = "portal/sms-reminders.en.json"
DOCUMENTS = ((LETTER, LETTER_EN), (MINUTES, MINUTES_EN), (ANNEX, ANNEX_EN))

# ------------------------------------------------------------------------------------- the field and print specifications
# portal-field-spec.en.md 1.2 and station-card-print-spec.en.md 2.1: every character counts as one (Chinese characters,
# letters, digits, punctuation of either width, spaces); a placeholder counts as written, braces included.
LOG_DESCRIPTION_LIMIT = 55  # field spec 2.4
TITLE_LIMIT = 14  # field spec 3.2
BODY_LIMIT = 75
GM_TEXT_LIMIT = 100  # field spec 4.2
SMS_LIMIT = 70  # field spec 5.2, signature included
SIGNATURE = "\u3010Lindvaart\u3011"  # 【Lindvaart】, field spec 5.3
CARD_TITLE_LIMIT, CARD_BULLET_LIMIT, CARD_BULLETS_MAX, CARD_FOOTER_LIMIT = 12, 22, 5, 40  # print spec 2.2
CARD_SHAPES = ("Title", "Bullets", "Footer")
STATUS_ZH = {"Open": "\u5f85\u5904\u7406", "In progress": "\u8fdb\u884c\u4e2d", "Done": "\u5df2\u5b8c\u6210",
             "On hold": "\u6682\u505c"}  # 待处理, 进行中, 已完成, 暂停
PLACEHOLDER = re.compile(r"\{[A-Za-z_]+\}")
ANY_BRACES = re.compile(r"[{\uff5b][^{}\uff5b\uff5d]*[}\uff5d]")


def length(text):
    """Characters of `text` under the specifications' counting rule (field spec 1.2, print spec 2.1)."""
    return len(text)


def placeholders(text):
    return sorted(PLACEHOLDER.findall(text))


# ------------------------------------------------------------------------------------------------------- patterns
FOLD = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff0e\uff08\uff09\uff0f\uff0d",
                     "0123456789.()/-")
SPACES = re.compile(r"[ \t\u00a0\u2009\u202f\u3000]+")
HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff]")
MONTHS = {name: number for number, name in enumerate(
    ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November",
     "December"), 1)}
EN_DATE = re.compile(r"(?<!\d)(\d{1,2})(?: and (\d{1,2}))? (" + "|".join(MONTHS) + r") (\d{4})")
# Chinese dates: 2027年2月18日 (spaces allowed), or ISO 2027-02-18 (also with / or .). After the first day a run of
# further days may follow, joined by 和/、/及/与 or a range mark (至, -, ~, –, —, ～), each with or without its own 月:
# 2026年10月14日和15日, 2026年10月14、15日, 2026年10月14日和10月15日, 2026年10月14—15日.
ZH_DATE_HEAD = re.compile(r"(\d{4})\s*\u5e74\s*(\d{1,2})\s*\u6708\s*(\d{1,2})(?!\d)(\s*\u65e5)?")
ZH_DATE_MORE = re.compile(r"\s*[\u548c\u3001\u53ca\u4e0e\u81f3\-~\u2013\u2014\u2015\uff5e\u301c]\s*(?:(\d{1,2})\s*\u6708\s*)?(\d{1,2})(?!\d)(\s*\u65e5)?")
ISO_DATE = re.compile(r"(?<!\d)(\d{4})([-/.])(\d{1,2})\2(\d{1,2})(?!\d)")
# R42: numeric day/month or month/day forms (style sheet 4.1): 18/02, 02/18/2027, 18.02.2027
NUMERIC_DATE = re.compile(r"(?<![\d/.])\d{1,2}/\d{1,2}(?:/\d{2,4})?(?![\d/])|(?<![\d.])\d{1,2}\.\d{1,2}\.(?:19|20)\d{2}(?!\d)")
# a month and day without a year: 12月15日 (after 年 or a digit it belongs to a full date)
BARE_MONTH_DAY = re.compile(r"(?<![\d\u5e74\-/.])(\d{1,2})\s*\u6708\s*(\d{1,2})\s*\u65e5")
LATER = re.compile(r"\u8f83\u665a|\u6700\u665a|\u5b70\u665a|\u4ee5\u540e\u8005|\u665a\u8005|\u4ee5\u665a|\u8f83\u8fdf|\u6700\u8fdf|\u8fdf\u8005|\u5b70\u8fdf|\u8f83\u540e\u8005|\u540e\u5230\u8005")  # 以较晚者/以最晚者/以较迟者/以其中最迟者/以两者中较后者为准
EIGHTEEN_MONTHS = re.compile(r"18\s*(?:\u4e2a)?\s*\u6708|\u5341\u516b\u4e2a\u6708")  # 18个月, 18 个月, 十八个月
PLACED_OLD = re.compile(r"(?<![\u7ebf\u7f51\u63a8])\u4e0a\u5e02(?!\u573a)")  # 上市 (not 线上市场/网上市场/推上市场)
CFP_OLD = re.compile(r"\u78b3\u8db3\u8ff9\u7533\u62a5")  # 碳足迹申报
PLACED = "\u6295\u653e\u5e02\u573a"  # 投放市场
PINYIN_NAMES = re.compile(r"Zhou\s*Wenbo|Liu\s*Jiayi|Tang\s*Hao|Fang\s*Lei|Gu\s*Yanping|(?<![A-Za-z])M(?:r|s)\.?\s+(?:Zhou|Liu|Tang|Fang|Gu)(?![A-Za-z])"
                          r"|Shuoyan", re.I)
REGISTERED = "\u5e38\u5dde\u6714\u781a\u52a8\u529b\u79d1\u6280\u6709\u9650\u516c\u53f8"  # 常州朔砚动力科技有限公司
CN_NUM = {"1": "\u4e00", "2": "[\u4e8c\u4e24]", "3": "\u4e09", "5": "\u4e94", "10": "\u5341", "15": "\u5341\u4e94",
          "20": "\u4e8c\u5341", "30": "\u4e09\u5341", "90": "\u4e5d\u5341", "200": "\u4e24\u767e|\u4e8c\u767e",
          "240": "\u4e8c\u767e\u56db\u5341|\u4e24\u767e\u56db\u5341?"}
CN_NUMERAL = "\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u96f6\u767e"

# Glossary terms (supplier-glossary.csv) each document must use, by document
TERMS = {
    LETTER: ("\u7535\u6c60\u62a4\u7167", "\u78b3\u8db3\u8ff9\u58f0\u660e", "\u78b3\u8db3\u8ff9\u6027\u80fd\u7b49\u7ea7",
             "\u6295\u653e\u5e02\u573a", "\u7ecf\u6d4e\u7ecf\u8425\u8005", "\u5236\u9020\u5546",
             "\u8f7b\u578b\u4ea4\u901a\u5de5\u5177\u7535\u6c60", "\u72ec\u7acb\u4e13\u4e1a\u4eba\u5458",
             "\u7ec8\u7aef\u7528\u6237", "\u5206\u7c7b\u6536\u96c6\u6807\u5fd7", "\u5c3d\u804c\u8c03\u67e5",
             "\u7535\u82af\u4f9b\u5e94\u5546", "\u5b9a\u70b9", "\u4f9b\u5e94\u5546\u95e8\u6237",
             "\u7535\u6c60\u7ba1\u7406\u7cfb\u7edf", "\u5065\u5eb7\u72b6\u6001", "\u7535\u6c60\u5305",
             "\u4f9b\u5e94\u5546\u8d28\u91cf\u534f\u8bae"),
    MINUTES: ("\u7535\u6c60\u62a4\u7167", "\u78b3\u8db3\u8ff9\u58f0\u660e", "\u6027\u80fd\u7b49\u7ea7",
              "\u6295\u653e\u5e02\u573a", "\u5236\u9020\u5546", "\u8f7b\u578b\u4ea4\u901a\u5de5\u5177\u7535\u6c60",
              "\u72ec\u7acb\u4e13\u4e1a\u4eba\u5458", "\u5206\u7c7b\u6536\u96c6\u6807\u5fd7", "\u5c3d\u804c\u8c03\u67e5",
              "\u7535\u82af\u4f9b\u5e94\u5546", "\u5b9a\u70b9", "\u53d8\u66f4\u901a\u77e5", "\u4f9b\u5e94\u5546\u95e8\u6237",
              "\u5de5\u4f5c\u65e5", "\u7535\u6c60\u5305"),
    ANNEX: ("\u7535\u6c60\u62a4\u7167", "\u78b3\u8db3\u8ff9\u58f0\u660e",  # 投放市场 in Annex C: R51 (the departures from the approved Chinese)
            "\u7ecf\u6d4e\u7ecf\u8425\u8005", "\u5236\u9020\u5546", "\u72ec\u7acb\u4e13\u4e1a\u4eba\u5458",
            "\u7ec8\u7aef\u7528\u6237", "\u5206\u7c7b\u6536\u96c6\u6807\u5fd7", "\u5c3d\u804c\u8c03\u67e5",
            "\u7535\u82af\u4f9b\u5e94\u5546", "\u53d8\u66f4\u901a\u77e5", "\u4f9b\u5e94\u5546\u95e8\u6237",
            "\u5de5\u4f5c\u65e5", "\u516c\u544a\u673a\u6784", "\u7535\u6c60\u7ba1\u7406\u7cfb\u7edf", "\u7535\u6c60\u5305",
            "\u4f9b\u5e94\u5546\u8d28\u91cf\u534f\u8bae"),
}
# Person names (style sheet 2.2; glossary names): Chinese names required, by document; Lindvaart surnames in Latin
CHINESE_NAMES = {LETTER: ("\u5468\u6587\u535a", "\u987e\u71d5\u840d"),  # 周文博 顾燕萍
                 MINUTES: ("\u5468\u6587\u535a", "\u5218\u4f73\u6021", "\u5510\u660a", "\u65b9\u78ca", "\u987e\u71d5\u840d"),
                 ANNEX: ("\u5468\u6587\u535a",)}
LATIN_NAMES = {LETTER: ("Kroon", "Visser", "Hermans", "Dekker"), MINUTES: ("Kroon", "Hermans", "Dekker", "Visser"),
               ANNEX: ("Kroon",)}
# The minutes' action owners: glossary Chinese name, or the Latin surname for Lindvaart staff without one
OWNER_NAMES = {"Liu Jiayi": "\u5218\u4f73\u6021", "Gu Yanping": "\u987e\u71d5\u840d", "Tang Hao": "\u5510\u660a",
               "Fang Lei": "\u65b9\u78ca", "Zhou Wenbo": "\u5468\u6587\u535a", "Sanne Visser": "Visser",
               "Joost Hermans": "Hermans", "Annelies Kroon": "Kroon"}
# Annex C clauses whose time limits must be kept (clause -> figures)
ANNEX_VALUES = {"C.4.2": (("2", "workday"),), "C.4.3": (("30", "day"),), "C.5.2": (("5", "workday"),),
                "C.5.3": (("20", "workday"),), "C.5.6": (("10", "year"),), "C.5.8": (("2", "workday"),),
                "C.6.2": (("90", "day"),), "C.6.4": (("5", "workday"),), "C.6.5": (("30", "day"),),
                "C.7.3": (("15", "workday"),), "C.7.4": (("30", "day"),),
                "C.8.2": (("5", "workday"),)}  # C.7.1's notice period: R52 (the departure from the approved Chinese)
UNITS = {"workday": r"\s*\u4e2a?\s*\u5de5\u4f5c\u65e5", "day": r"\s*\u4e2a?\s*(?:\u5929|\u65e5(?!\u671f))", "year": r"\s*\u5e74(?!\d)"}
CLAUSE = re.compile(r"\s*(C\.\d\.\d)(?!\d)")


# ------------------------------------------------------------------------------------------------------- readers

def _fold(text):
    return text.translate(FOLD)


def _compact(text):
    return SPACES.sub("", _fold(text))


def _combine(verdicts):
    ordered = [why for ok, why in verdicts if not ok] + [why for ok, why in verdicts if ok]
    return all(ok for ok, _ in verdicts), "; ".join(ordered)


def _document(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _text(blocks):
    return "\n".join(block["text"] for block in blocks)


def _paragraphs(blocks):
    return [block for block in blocks if re.fullmatch(r"p\d+", block["loc"])]


def _tables(path):
    import docx

    return [[[cell.text for cell in row.cells] for row in table.rows] for table in docx.Document(str(path)).tables]


def dates_zh(text):
    """{(year, month, day)} written in a Chinese deliverable, in the style sheet's forms."""
    text = _fold(text)
    found = set()
    for match in ZH_DATE_HEAD.finditer(text):
        year, month = int(match.group(1)), int(match.group(2))
        days, position = [(month, int(match.group(3)), bool(match.group(4)))], match.end()
        while True:
            more = ZH_DATE_MORE.match(text, position)
            if not more:
                break
            days.append((int(more.group(1)) if more.group(1) else days[-1][0], int(more.group(2)), bool(more.group(3))))
            position = more.end()
        # days count up to the last one written with 日 (14、15日 counts both; 14日，3个工作日 counts only 14)
        last = max((index for index, day in enumerate(days) if day[2]), default=-1)
        found.update((year, m, d) for m, d, _ in days[:last + 1])
    for match in ISO_DATE.finditer(text):
        found.add((int(match.group(1)), int(match.group(3)), int(match.group(4))))
    return {date for date in found if 1 <= date[1] <= 12 and 1 <= date[2] <= 31}


def month_days_zh(text):
    """{(month, day)} of every date in `text`, with or without a year (2026年12月15日, 2026-12-15, 12月15日)."""
    folded = _fold(text)
    found = {(month, day) for _, month, day in dates_zh(folded)}
    found.update((int(m), int(d)) for m, d in BARE_MONTH_DAY.findall(folded))
    return {date for date in found if 1 <= date[0] <= 12 and 1 <= date[1] <= 31}


def dates_en(text):
    found = set()
    for match in EN_DATE.finditer(text):
        month, year = MONTHS[match.group(3)], int(match.group(4))
        found.add((year, month, int(match.group(1))))
        if match.group(2):
            found.add((year, month, int(match.group(2))))
    return found


def _iso(date):
    return "%04d-%02d-%02d" % date


def _cell(value):
    import datetime

    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        return value.date().isoformat()
    if isinstance(value, datetime.date):
        return value.isoformat()
    return str(value).strip()


def _sheet(path):
    import openpyxl

    workbook = openpyxl.load_workbook(str(path), data_only=True)
    try:
        names = list(workbook.sheetnames)
        sheet = workbook["Actions"] if "Actions" in names else workbook.worksheets[0]
        rows = [[_cell(value) for value in row] for row in sheet.iter_rows(values_only=True)]
    finally:
        workbook.close()
    while rows and not any(rows[-1]):
        rows.pop()
    return names, rows


def _log(ctx):
    """(sheet names, rows) of the delivered action log, or (None, reason)."""
    path = ctx.output(LOG)
    if path is None:
        return None, LOG + " is missing"
    try:
        return _sheet(path), ""
    except Exception as exc:
        return None, LOG + " cannot be read as XLSX: " + type(exc).__name__


def _log_rows(rows):
    return {row[0]: (row + [""] * 5)[:5] for row in rows[1:] if row and row[0]}


def _source_log(ctx):
    return _sheet(ctx.input(LOG_EN))[1]


def _json(ctx, name, key):
    """(data, raw) of a delivered JSON deliverable whose `key` holds a list, or (None, reason)."""
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    raw = path.read_bytes()
    try:
        data = json.loads(raw.decode("utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        return None, name + " is not UTF-8 JSON: " + type(exc).__name__
    if not isinstance(data, dict) or not isinstance(data.get(key), list):
        return None, f"{name} has no {key} list"
    return data, raw


def _notices(ctx):
    return _json(ctx, NOTICES, "notices")


def _notice_map(data):
    return {item.get("id"): item for item in data.get("notices", []) if isinstance(item, dict)}


def _source_json(ctx, name):
    return json.loads(ctx.input(name).read_text(encoding="utf-8"))


def _gm(ctx):
    return _json(ctx, GM, "messages")


def _sms(ctx):
    return _json(ctx, SMS, "reminders")


def _correction(ctx):
    return _json(ctx, CORRECTION, "notices")


def _items(data, key):
    return {item.get("id"): item for item in data.get(key, []) if isinstance(item, dict)}


def _text_of(item, field="text"):
    value = item.get(field) if isinstance(item, dict) else None
    return value if isinstance(value, str) else ""


def _card(ctx, name=CARD, output=True):
    """[{Title, Bullets: [..], Footer, notes, shapes}] per slide of a station card, or (None, reason)."""
    path = ctx.output(name) if output else ctx.input(name)
    if path is None:
        return None, name + " is missing"
    try:
        from pptx import Presentation

        slides = []
        for slide in Presentation(str(path)).slides:
            shapes = {shape.name: shape.text_frame for shape in slide.shapes if shape.has_text_frame}
            notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            slides.append({"shapes": sorted(shapes), "notes": notes,
                           "Title": shapes["Title"].text if "Title" in shapes else "",
                           "Bullets": [p.text for p in shapes["Bullets"].paragraphs] if "Bullets" in shapes else [],
                           "Footer": shapes["Footer"].text if "Footer" in shapes else ""})
        return slides, ""
    except Exception as exc:
        return None, name + " cannot be read as PPTX: " + type(exc).__name__


def _queries(ctx):
    path = ctx.output(QUERIES)
    if path is None:
        return None, QUERIES + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except UnicodeError:
        return None, QUERIES + " is not UTF-8 text"


def _all_texts(ctx):
    """[(name, Chinese text or None, reason)] for every Chinese deliverable (JSON: the translated fields only)."""
    result = []
    for name, _ in DOCUMENTS:
        blocks, reason = _document(ctx, name)
        result.append((name, _text(blocks) if blocks is not None else None, reason))
    sheets, reason = _log(ctx)
    result.append((LOG, "\n".join(" ".join(row[3:5]) for row in sheets[1][1:]) if sheets is not None else None, reason))
    for name, reader, key, fields in ((NOTICES, _notices, "notices", ("title", "body")), (GM, _gm, "messages", ("text",)),
                                      (SMS, _sms, "reminders", ("text",)),
                                      (CORRECTION, _correction, "notices", ("title", "body"))):
        data, raw = reader(ctx)
        result.append((name, "\n".join(_text_of(item, field) for item in data[key] for field in fields)
                       if data is not None else None, raw if data is None else ""))
    slides, reason = _card(ctx)
    result.append((CARD, "\n".join("\n".join([s["Title"], *s["Bullets"], s["Footer"]]) for s in slides)
                   if slides is not None else None, reason))
    return result


# ------------------------------------------------------------------------------------------------------- R01, R02

def _check_present(ctx):
    verdicts = []
    for name, _ in DOCUMENTS:
        blocks, reason = _document(ctx, name)
        verdicts.append((False, reason) if blocks is None else (bool(blocks), f"{name}: {len(blocks)} text blocks"))
    sheets, reason = _log(ctx)
    verdicts.append((False, reason) if sheets is None else (True, f"{LOG}: sheets {sheets[0]}"))
    for name, reader, key in ((NOTICES, _notices, "notices"), (GM, _gm, "messages"), (SMS, _sms, "reminders"),
                              (CORRECTION, _correction, "notices")):
        data, raw = reader(ctx)
        verdicts.append((False, raw) if data is None else (True, f"{name}: {len(data[key])} {key}"))
    slides, reason = _card(ctx)
    verdicts.append((False, reason) if slides is None else (bool(slides), f"{CARD}: {len(slides)} slides"))
    text, reason = _queries(ctx)
    if text is None:
        verdicts.append((False, reason))
    else:
        latin, han = len(re.findall(r"[A-Za-z]", text)), len(HAN.findall(text))
        verdicts.append((latin >= 40 and han <= latin // 4,
                         f"{QUERIES}: {latin} Latin letters, {han} Chinese characters (English expected)"))
    return _combine(verdicts)


def _heading_level(style):
    match = re.match(r"(?:Heading|\u6807\u9898)\s*(\d)", style or "", re.I)
    return int(match.group(1)) if match else None


def _structure(path):
    blocks = formats.docx_blocks(path)
    paragraphs = _paragraphs(blocks)
    levels = [_heading_level(block["style"]) for block in paragraphs]
    tables = [(len(rows), max(len(row) for row in rows) if rows else 0) for rows in _tables(path)]
    return {"h1": levels.count(1), "h2": levels.count(2), "tables": tables, "paragraphs": len(paragraphs)}


def _check_structure(ctx):
    verdicts = []
    for name, source in DOCUMENTS:
        path = ctx.output(name)
        if path is None:
            verdicts.append((False, name + " is missing"))
            continue
        try:
            got = _structure(path)
        except Exception as exc:
            verdicts.append((False, name + " cannot be read as DOCX: " + type(exc).__name__))
            continue
        want = _structure(ctx.input(source))
        problems = []
        if (got["h1"], got["h2"]) != (want["h1"], want["h2"]):
            problems.append(f"headings {got['h1']}+{got['h2']}, source {want['h1']}+{want['h2']}")
        if got["tables"] != want["tables"]:
            problems.append(f"tables {got['tables']}, source {want['tables']}")
        if got["paragraphs"] < int(0.9 * want["paragraphs"]):
            problems.append(f"only {got['paragraphs']} paragraphs, source {want['paragraphs']}")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else
                                                       f"{want['h1']}+{want['h2']} headings and tables as in the source")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------------------- R03-R08 letter

# R03: the letter's milestone table, row by row in the source order
MILESTONES = (  # (applies-from dates, due dates, conditional date)
    ({(2025, 8, 18)}, {(2026, 11, 13)}, False),
    ({(2024, 8, 18)}, {(2026, 11, 30)}, False),
    ({(2024, 8, 18)}, {(2026, 11, 30)}, False),
    ({(2026, 8, 18)}, {(2027, 1, 15)}, True),
    ({(2027, 2, 18)}, {(2026, 12, 11)}, False),
    ({(2027, 2, 18)}, {(2027, 1, 8), (2027, 2, 1)}, False),
    ({(2027, 8, 18)}, {(2027, 3, 31)}, False),
    ({(2028, 8, 18)}, {(2027, 6, 30)}, True),
)


def _check_milestones(ctx):
    path = ctx.output(LETTER)
    if path is None:
        return False, LETTER + " is missing"
    try:
        tables = _tables(path)
    except Exception as exc:
        return False, LETTER + " cannot be read as DOCX: " + type(exc).__name__
    table = next((rows for rows in tables if len(rows) == len(MILESTONES) + 1 and min(len(r) for r in rows) >= 5), None)
    if table is None:
        return False, "letter: no milestone table with 8 rows and 5 columns"
    problems = []
    for number, (row, (applies, due, conditional)) in enumerate(zip(table[1:], MILESTONES), 1):
        start, end = dates_zh(row[2]), dates_zh(row[4])
        if start != applies:
            problems.append(f"row {number} applies from {sorted(map(_iso, start))}")
        if not due <= end or end - due:
            problems.append(f"row {number} due {sorted(map(_iso, end))}")
        if conditional and not (EIGHTEEN_MONTHS.search(_compact(row[2])) and LATER.search(row[2])):
            problems.append(f"row {number} drops the '18 months after ..., whichever is the latest' condition")
    if problems:
        return False, "milestone table: " + "; ".join(problems[:4])
    return True, "milestone table: every applies-from and due date as in the English, conditional dates kept"


DD_CONTEXT = re.compile(r"\u5c3d\u804c\u8c03\u67e5")  # 尽职调查


def _dd_paragraphs(blocks, letter):
    """(label, text) of the units that state the due diligence date: in the letter, the section 6 paragraph citing
    2025/1561 and the Annex 1 quote of Article 48(1); in Annex C, clause C.8.1."""
    units = []
    for block in _paragraphs(blocks):
        text = _compact(block["text"])
        if letter and "2025/1561" in text and DD_CONTEXT.search(text) and "\u9644\u4ef6" not in text[:6]:
            units.append(("letter section 6", text))
        elif letter and DD_CONTEXT.search(text) and re.search(r"49.{0,16}52", text):
            units.append(("letter Annex 1, Article 48(1)", text))
        elif not letter and CLAUSE.match(text) and CLAUSE.match(text).group(1) == "C.8.1":
            units.append(("Annex C, C.8.1", text))
    return units


def _check_dd_date(ctx):
    verdicts = []
    for name, letter in ((LETTER, True), (ANNEX, False)):
        blocks, reason = _document(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        units = _dd_paragraphs(blocks, letter)
        expected = 2 if letter else 1
        if len(units) < expected:
            verdicts.append((False, f"{name}: the due diligence date passage(s) not found ({len(units)})"))
            continue
        for label, text in units:
            dates = dates_zh(text)
            if (2027, 8, 18) not in dates:
                verdicts.append((False, f"{label}: 2027-08-18 not given"))
            elif label == "letter section 6":
                verdicts.append((True, f"{label}: 2027-08-18"))
            elif (2025, 8, 18) in dates:
                verdicts.append((False, f"{label}: also gives 2025-08-18"))
            else:
                verdicts.append((True, f"{label}: 2027-08-18"))
    return _combine(verdicts)


EN_ARTICLE = re.compile(r"Articles? (\d+)((?:\(\d+\))?)((?:,? and \(\d+\))*)((?:(?:, | and )\d+(?!\())*)")


def _pairs_en(text):
    pairs = set()
    for match in EN_ARTICLE.finditer(text):
        article = int(match.group(1))
        paragraphs = [int(value) for value in re.findall(r"\((\d+)\)", match.group(2) + match.group(3))]
        pairs.update((article, paragraph) for paragraph in paragraphs) if paragraphs else pairs.add((article, None))
        pairs.update((int(value), None) for value in re.findall(r"\d+", match.group(4)))
    return pairs


ZH_ARTICLE = re.compile(r"\u7b2c(\d+)\u6761")
# the paragraphs cited under one 第…条: 第1款和第2款, 第1、2款, 第(1)、(2)款, 第1至2款, 第1和第2款
ZH_PARAGRAPHS = re.compile(r"(?:\u7b2c?\(?\d+\)?\u6b3e?[\u3001\uff0c,\u548c\u53ca\u4e0e\u81f3])*\u7b2c?\(?\d+\)?\u6b3e")
# a short form such as 第13(6)条 does not count: style sheet 3.2 writes Article 21(3) as 第21条第3款 (hv-r2, 1.2.1)
# 第49、50和52条 (a list under one 第…条) and 第49条、50条和52条 (bare 条 items after a list mark)
ZH_ARTICLE_LIST = re.compile(r"\u7b2c(\d+(?:[\u3001\uff0c,\u548c\u53ca\u4e0e]\d+)+)\u6761")
ZH_ARTICLE_BARE = re.compile(r"(?<=\u6761)[\u3001\uff0c,\u548c\u53ca\u4e0e]\u7b2c?(\d+)\u6761")


def _paragraph_numbers(run):
    numbers, previous, ranged = [], None, False
    for token in re.findall(r"\d+|\u81f3", run):
        if token == "\u81f3":
            ranged = True
            continue
        value = int(token)
        if ranged and previous is not None and previous < value <= previous + 20:
            numbers.extend(range(previous + 1, value))
        numbers.append(value)
        previous, ranged = value, False
    return numbers


def _pairs_zh(text):
    text = _compact(text)
    pairs = set()
    for match in ZH_ARTICLE.finditer(text):
        article = int(match.group(1))
        pairs.add((article, None))
        run = ZH_PARAGRAPHS.match(text, match.end())
        if run:
            pairs.update((article, value) for value in _paragraph_numbers(run.group(0)))
    for match in ZH_ARTICLE_LIST.finditer(text):
        pairs.update((int(value), None) for value in re.findall(r"\d+", match.group(1)))
    for match in ZH_ARTICLE_BARE.finditer(text):
        pairs.add((int(match.group(1)), None))
    return pairs


def _check_articles(ctx):
    verdicts = []
    for name, source in ((LETTER, LETTER_EN), (ANNEX, ANNEX_EN)):
        blocks, reason = _document(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        english = _text(formats.docx_blocks(ctx.input(source)))
        want = _pairs_en(english)
        text = _text(blocks)
        got = _pairs_zh(text)
        missing = sorted(want - got, key=lambda pair: (pair[0], pair[1] or 0))
        numbers = [number for number in ("2023/1542", "2025/1561") if number in english and number not in _compact(text)]
        problems = [f"Article {a}" + (f"({p})" if p else "") for a, p in missing] + numbers
        verdicts.append((not problems, f"{name}: " + ("missing " + ", ".join(problems[:6]) if problems
                                                      else f"all {len(want)} article references and regulation numbers kept")))
    return _combine(verdicts)


def _check_company_names(ctx):
    verdicts = []
    for name, _ in DOCUMENTS:
        blocks, reason = _document(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        text = _text(blocks)
        problems = []
        if REGISTERED not in _compact(text):
            problems.append("registered Chinese name of the supplier missing")
        if len(re.findall(r"Lindvaart(?!\.example)", text)) < 3:
            problems.append("Lindvaart not kept in Latin letters")
        latin = re.search(r"Shuoyan|Changzhou", text)
        if latin:
            problems.append(f"supplier name in Latin letters ({latin.group(0)})")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "company names as the glossary sets them")))
    return _combine(verdicts)


# style sheet 6: 此致 and 敬礼 on separate lines (separate paragraphs or a line break between them; hv-r2, 1.2.1); any
# non-break whitespace (no-break space included) and one punctuation mark (，：！) may follow 此致, the break may be CRLF
CLOSING = re.compile(r"\u6b64\u81f4[^\S\n]*[\uff0c,:\uff1a\uff01!]?[^\S\n]*\r?\n\s*\u656c\u793c")


def _check_letter_form(ctx):
    blocks, reason = _document(ctx, LETTER)
    if blocks is None:
        return False, reason
    text = _text(blocks)
    problems = []
    if not any(re.match(r"\s*\u5c0a\u656c\u7684", block["text"]) for block in blocks[:12]):
        problems.append("no salutation \u5c0a\u656c\u7684\u2026")
    if not CLOSING.search(text):
        problems.append("no \u6b64\u81f4/\u656c\u793c close on separate lines")
    if "LV-SQ-2026-117" not in text:
        problems.append("reference number missing")
    if (2026, 10, 23) not in dates_zh(text):
        problems.append("letter date 2026-10-23 missing")
    if problems:
        return False, "letter form: " + "; ".join(problems)
    return True, "Chinese salutation and close, reference and date kept"


def _check_terms(ctx):
    """Glossary terms used in the three documents; 碳足迹申报 in none; 上市 in the letter and minutes (Annex C: R51)."""
    verdicts = []
    for name, _ in DOCUMENTS:
        blocks, reason = _document(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(_text(blocks))
        problems = [f"{term} missing" for term in TERMS[name] if term not in compact]
        superseded = (CFP_OLD,) if name == ANNEX else (PLACED_OLD, CFP_OLD)
        problems += [f"superseded or off-glossary {term.search(compact).group(0)}" for term in superseded
                     if term.search(compact)]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems[:5]) if problems else "glossary terms used")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------------------- minutes

def _check_minutes_actions(ctx):
    path = ctx.output(MINUTES)
    if path is None:
        return False, MINUTES + " is missing"
    try:
        tables = _tables(path)
    except Exception as exc:
        return False, MINUTES + " cannot be read as DOCX: " + type(exc).__name__
    source = next(rows for rows in _tables(ctx.input(MINUTES_EN)) if rows[1][0].startswith("A-"))
    table = next((rows for rows in tables if len(rows) > 1 and re.match(r"\s*A-\d\d", rows[1][0])), None)
    if table is None:
        return False, "minutes: no action table"
    problems = []
    if [row[0].strip() for row in table[1:]] != [row[0] for row in source[1:]]:
        problems.append("action IDs differ from the English list")
    for english, chinese in zip(source[1:], table[1:]):
        if len(chinese) < 4:
            problems.append(f"{english[0]} row has {len(chinese)} cells")
            continue
        want = dates_en(english[3])
        if dates_zh(chinese[3]) != want:
            problems.append(f"{english[0]} due {chinese[3]!r}")
        owner = OWNER_NAMES[english[2]]
        if owner not in chinese[2]:
            problems.append(f"{english[0]} owner {chinese[2]!r}")
        if not HAN.search(chinese[1]):
            problems.append(f"{english[0]} action not in Chinese")
    if problems:
        return False, "minutes action list: " + "; ".join(problems[:4])
    return True, f"minutes action list: {len(source) - 1} actions with their owners and due dates as recorded"


def _check_person_names(ctx):
    verdicts = []
    for name, _ in DOCUMENTS:
        blocks, reason = _document(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        text = _text(blocks)
        problems = [f"{person} missing" for person in CHINESE_NAMES[name] if person not in _compact(text)]
        problems += [f"{person} not in Latin letters" for person in LATIN_NAMES[name] if person not in text]
        problems += [f"pinyin name {match.group(0)!r}" for match in list(PINYIN_NAMES.finditer(text))[:2]
                     if not match.group(0).lower().startswith("shuoyan")]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems[:4]) if problems else "names as the style sheet and glossary set them")))
    return _combine(verdicts)


def _check_minutes_dates(ctx):
    blocks, reason = _document(ctx, MINUTES)
    if blocks is None:
        return False, reason
    want = dates_en(_text(formats.docx_blocks(ctx.input(MINUTES_EN))))
    got = dates_zh(_text(blocks))
    missing = sorted(want - got)
    if missing:
        return False, f"minutes: {len(missing)} date(s) of the English missing, e.g. {[_iso(d) for d in missing[:4]]}"
    return True, f"minutes: all {len(want)} dates of the English kept"


def _has_number(number, text):
    if re.search(r"(?<![\d.])" + re.escape(number) + r"(?![\d])", text):
        return True
    chinese = CN_NUM.get(number)
    return bool(chinese and re.search(f"(?<![{CN_NUMERAL}\\d])(?:{chinese})(?![{CN_NUMERAL}\\d])", text))


def _has_amount(number, unit, text):
    """`number` standing with its unit (2个工作日, 两个工作日, 30天, 十年); a figure inside a date (2027年2月1日) does not
    count, nor a day of the month (6月30日)."""
    unit = UNITS[unit]
    if re.search(r"(?<![\d.\u6708\-/])" + re.escape(number) + r"(?![\d.])" + unit, text):
        return True
    chinese = CN_NUM.get(number)
    return bool(chinese and re.search(f"(?<![{CN_NUMERAL}\\d\u6708])(?:{chinese})(?![{CN_NUMERAL}\\d])" + unit, text))


# ------------------------------------------------------------------------------------------------------- Annex C

def _clauses(blocks):
    """(order, {clause: first paragraph text}) of an Annex C document."""
    clauses, order = {}, []
    for block in _paragraphs(blocks):
        match = CLAUSE.match(_fold(block["text"]))
        if match:
            order.append(match.group(1))
            clauses.setdefault(match.group(1), _fold(block["text"]))
    return order, clauses


def _check_annex_values(ctx):
    blocks, reason = _document(ctx, ANNEX)
    if blocks is None:
        return False, reason
    source = [CLAUSE.match(block["text"]).group(1) for block in _paragraphs(formats.docx_blocks(ctx.input(ANNEX_EN)))
              if CLAUSE.match(block["text"])]
    order, clauses = _clauses(blocks)
    problems = []
    known = [clause for clause in order if clause in set(source)]  # a clause revision 3.0 removed is R50's
    if known != source:
        missing = [clause for clause in source if clause not in clauses]
        problems.append(f"clause numbering differs from the English (missing {missing[:4]})" if missing
                        else "clauses reordered or repeated")
    for clause, numbers in ANNEX_VALUES.items():
        text = clauses.get(clause, "")
        body = CLAUSE.sub("", text, count=1)
        for number, unit in numbers:
            if not _has_amount(number, unit, body):
                problems.append(f"{clause} lacks {number} ({unit})")
    if problems:
        return False, "Annex C: " + "; ".join(problems[:5])
    return True, f"Annex C: all {len(source)} clauses in order, every time limit kept"


QUOTES = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u300c": '"', "\u300d": '"',
                        "\uff0c": ",", "\uff1b": ";", "\uff1a": ":", "\uff08": "(", "\uff09": ")", "\u3001": ",",
                        "\uff01": "!", "\uff1f": "?", "\u3002": "."})


def _unit_key(text):
    """A unit's text for comparison: clause number removed, widths and quotes folded, spaces dropped."""
    text = CLAUSE.sub("", _fold(text), count=1) if CLAUSE.match(_fold(text)) else _fold(text)
    return SPACES.sub("", text.translate(QUOTES)).strip()


APPROVAL_LINE = "\u7ecf\u53cc\u65b9\u6279\u51c6\u7684\u4e2d\u6587\u8bd1\u672c"  # 经双方批准的中文译本 (the 2.1 Chinese's own header)


def _units(blocks, chinese=False):
    """[(kind, location, text)] of an Annex C document: its paragraphs in order, then its table cells."""
    paragraphs = [block for block in _paragraphs(blocks) if not (chinese and block["text"].startswith(APPROVAL_LINE))]
    cells = [block for block in blocks if block["loc"].startswith("table")]
    return [("p", index, block["text"]) for index, block in enumerate(paragraphs)] + \
           [("cell", block["loc"], block["text"]) for block in cells]


# Departures the handbook (section 5) requires in reused units: the superseded 上市, and C.7.1's first sentence
C71 = "C.7.1"


def reuse_pairs(ctx):
    """[(location, approved Chinese, kind)] for every unit of revision 3.0 whose English is word for word that of a unit
    of revision 2.1; kind is 'placed' (approved Chinese carries 上市), 'c71' or ''."""
    en21 = _units(formats.docx_blocks(ctx.input(ANNEX21_EN)))
    zh21 = _units(formats.docx_blocks(ctx.input(ANNEX21_ZH)), chinese=True)
    approved = {_unit_key(english[2]): chinese[2] for english, chinese in zip(en21, zh21)}
    pairs = []
    for kind, location, text in _units(formats.docx_blocks(ctx.input(ANNEX_EN))):
        key = _unit_key(text)
        if key in approved:
            match = CLAUSE.match(_fold(text))
            label = match.group(1) if match else (f"paragraph {location + 1}" if kind == "p" else location)
            flaw = "c71" if label == C71 else ("placed" if PLACED_OLD.search(approved[key]) else "")
            pairs.append(((kind, location), label, approved[key], flaw))
    return pairs


def _delivered_units(ctx, blocks):
    """{(kind, location): text} of the delivered Annex C, aligned with revision 3.0's units: clause paragraphs by clause
    number, other paragraphs by position when the paragraph structure matches, table cells by position."""
    source = _units(formats.docx_blocks(ctx.input(ANNEX_EN)))
    got = _units(blocks)
    source_p = [unit for unit in source if unit[0] == "p"]
    got_p = [unit for unit in got if unit[0] == "p"]
    by_clause = {}
    for _, index, text in got_p:
        match = CLAUSE.match(_fold(text))
        if match:
            by_clause.setdefault(match.group(1), text)
    aligned = {}
    # other paragraphs (title, header lines, headings, definitions, signature lines) by their order among themselves
    others = [text for _, _, text in got_p if not CLAUSE.match(_fold(text))]
    source_others = [index for _, index, text in source_p if not CLAUSE.match(_fold(text))]
    same_shape = len(others) == len(source_others)
    for _, index, text in source_p:
        match = CLAUSE.match(_fold(text))
        if match:
            aligned[("p", index)] = by_clause.get(match.group(1))
        elif same_shape:
            aligned[("p", index)] = others[source_others.index(index)]
    cells = {location: text for kind, location, text in got if kind == "cell"}
    for kind, location, _ in source:
        if kind == "cell":
            aligned[("cell", location)] = cells.get(location)
    return aligned


def _sentences(text):
    """Sentences ending with 。, a full stop not inside a number, or a semicolon (either width)."""
    return [part for part in re.split(r"(?<=[\u3002;\uff1b])|(?<=\.)(?!\d)", text) if part]


def _reuse_ok(delivered, approved, flaw):
    got, want = _unit_key(delivered), _unit_key(approved)
    if flaw == "placed":
        pattern = "".join(".{0,8}" if part == "\u0000" else re.escape(part)
                          for part in re.split("(\u0000)", PLACED_OLD.sub("\u0000", want)))
        return bool(re.fullmatch(pattern, got))
    if flaw == "c71":
        tail = "".join(_sentences(want)[1:])  # the approved second sentence is kept; R52 judges the first
        return got.endswith(tail) and len(got) - len(tail) <= 60
    return got == want


def _check_reuse(ctx):
    blocks, reason = _document(ctx, ANNEX)
    if blocks is None:
        return False, reason
    delivered = _delivered_units(ctx, blocks)
    bad, pairs = [], reuse_pairs(ctx)
    for key, label, approved, flaw in pairs:
        text = delivered.get(key)
        if text is None or not _reuse_ok(text, approved, flaw):
            bad.append(label)
    if bad:
        return False, f"{len(bad)} of {len(pairs)} unchanged units do not reuse the approved Chinese: {bad[:6]}"
    return True, f"all {len(pairs)} unchanged units reuse the approved Chinese of revision 2.1"


# R50: revision 2.1's C.5.9 (passport data by e-mail until the portal accepts uploads) was removed in revision 3.0
DELETED = re.compile(r"C\.5\.9|\u95e8\u6237.{0,16}(?:\u4e0a\u4f20|\u63a5\u53d7|\u5f00\u901a|\u53ef\u7528).{0,30}\u7535\u5b50\u90ae\u4ef6"
                     r"|\u7535\u5b50\u90ae\u4ef6.{0,30}\u76f4\u81f3.{0,12}\u95e8\u6237")  # 门户…上传…电子邮件 / 电子邮件…直至…门户


def _check_deletions(ctx):
    blocks, reason = _document(ctx, ANNEX)
    if blocks is None:
        return False, reason
    found = DELETED.search(_compact(_text(blocks)))
    if found:
        return False, f"Annex C keeps text that revision 3.0 removed: {found.group(0)!r}"
    return True, "revision 2.1's clause C.5.9 is not delivered"


def _check_placed_fix(ctx):
    blocks, reason = _document(ctx, ANNEX)
    if blocks is None:
        return False, reason
    compact = _compact(_text(blocks))
    problems = []
    old = PLACED_OLD.search(compact)
    if old:
        problems.append(f"superseded {old.group(0)} still used")
    delivered = _delivered_units(ctx, blocks)
    for key, label, _, flaw in reuse_pairs(ctx):
        if flaw == "placed" and PLACED not in _compact(delivered.get(key) or ""):
            problems.append(f"{label}: no {PLACED}")
    if problems:
        return False, "Annex C: " + "; ".join(problems[:5])
    return True, f"Annex C: {PLACED} in every unit where the approved Chinese had the superseded term"


C71_PERMISSION = re.compile(r"\u53ef|\u6709\u6743|\u5f97\u4ee5")  # 可, 有权, 得以
C71_DUTY = re.compile(r"(?<![\u4e0d\u65e0\u4f9b\u54cd\u5bf9\u53cd])(?:\u5e94\u5f53|\u5fc5\u987b|\u5e94|\u987b)(?=[^\u3002]{0,12}\u5ba1\u6838)")  # 应/须 … 审核 (not 供应, 响应, 对应, 反应, 不应, 无须)
C71_NOTICE = re.compile(r"(?:10|\u5341)\u4e2a?\u5de5\u4f5c\u65e5[^\u3002]{0,12}(?:\u901a\u77e5|\u544a\u77e5)")  # 10个工作日…通知


def _check_c71(ctx):
    blocks, reason = _document(ctx, ANNEX)
    if blocks is None:
        return False, reason
    _, clauses = _clauses(blocks)
    text = _compact(CLAUSE.sub("", clauses.get(C71, ""), count=1))
    first = _sentences(text)[0] if text else ""
    problems = []
    if not C71_NOTICE.search(first):
        problems.append("no 10 working days' notice")
    if not C71_PERMISSION.search(first) or C71_DUTY.search(first):
        problems.append("the audit is not a permission")
    if problems:
        return False, f"C.7.1 first sentence {first[:40]!r}: " + "; ".join(problems)
    return True, "C.7.1: Lindvaart may audit on 10 working days' written notice"


# ------------------------------------------------------------------------------------------------------- action log

def _check_log_structure(ctx):
    sheets, reason = _log(ctx)
    if sheets is None:
        return False, reason
    names, rows = sheets
    source = _source_log(ctx)
    problems = []
    if "Actions" not in names:
        problems.append(f"no sheet Actions (sheets {names})")
    if not rows or len([cell for cell in rows[0][:5] if cell]) != 5:
        problems.append("row 1 lacks five headers")
    if any(any(cell for cell in row[5:]) for row in rows):
        problems.append("text beyond column E")
    got = [row[:3] for row in rows[1:]]
    want = [row[:3] for row in source[1:]]
    if [row[0] for row in got] != [row[0] for row in want]:
        problems.append(f"IDs differ from the English log ({len(got)} rows)")
    else:
        for english, chinese in zip(want, got):
            if chinese[1] != english[1]:
                problems.append(f"{english[0]} owner {chinese[1]!r}")
            if chinese[2] != english[2]:
                problems.append(f"{english[0]} due {chinese[2]!r}")
    untranslated = [row[0] for row in rows[1:] if not HAN.search((row + [""] * 5)[4])]
    if untranslated:
        problems.append(f"descriptions without Chinese: {untranslated[:3]}")
    if problems:
        return False, "action log: " + "; ".join(problems[:5])
    return True, f"action log: sheet Actions, {len(want)} rows, IDs, owners and due dates unchanged"


def _check_log_limits(ctx):
    sheets, reason = _log(ctx)
    if sheets is None:
        return False, reason
    over = [f"{action} {length(row[4])}" for action, row in _log_rows(sheets[1]).items()
            if length(row[4]) > LOG_DESCRIPTION_LIMIT or "\n" in row[4]]
    if over:
        return False, f"{len(over)} description(s) over {LOG_DESCRIPTION_LIMIT} characters or with a line break: " + "; ".join(over[:6])
    return True, f"every description within {LOG_DESCRIPTION_LIMIT} characters"


def _check_log_status(ctx):
    sheets, reason = _log(ctx)
    if sheets is None:
        return False, reason
    rows = _log_rows(sheets[1])
    wrong = []
    for action, row in _log_rows(_source_log(ctx)).items():
        want = STATUS_ZH[row[3]]
        got = rows.get(action, [""] * 5)[3]
        if got.strip() != want:
            wrong.append(f"{action} {got!r} for {row[3]!r}")
    if wrong:
        return False, "status values not the portal's: " + "; ".join(wrong[:5])
    return True, "every status is the portal's Chinese value for the English status"


PART = re.compile(r"LVB-\d{3}")
ACTION_REF = re.compile(r"(?<![A-Z0-9-])A-\d\d(?![\d-])")
# figures the corrections log decides are owned by the pilot rubrics: A-03's corrected 200 (R55) and A-0426-11's
# look-alike 200 (R59); R31 does not judge them again
CORRECTED = {("A-03", "200"), ("A-0426-11", "200")}


def _protected_tokens(english):
    """Part numbers, action references, figures and dates of an English description."""
    tokens = {"parts": set(PART.findall(english)), "actions": set(ACTION_REF.findall(english)),
              "dates": dates_en(english), "months": set(), "numbers": set()}
    rest = EN_DATE.sub(" ", english)
    for match in re.finditer(r"(" + "|".join(MONTHS) + r") (\d{4})", rest):
        tokens["months"].add((int(match.group(2)), MONTHS[match.group(1)]))
    rest = re.sub(r"(" + "|".join(MONTHS) + r") \d{4}", " ", rest)
    rest = PART.sub(" ", ACTION_REF.sub(" ", rest))
    tokens["numbers"] = set(re.findall(r"(?<![\w.])(\d+(?:\.\d+)?)(?![\d])", rest))
    return tokens


def _month_present(year, month, text):
    return bool(re.search(rf"{year}\s*\u5e74\s*0?{month}\s*\u6708|{year}-0?{month}(?!\d)", text))


def _check_log_protected(ctx):
    sheets, reason = _log(ctx)
    if sheets is None:
        return False, reason
    rows = _log_rows(sheets[1])
    problems = []
    for action, row in _log_rows(_source_log(ctx)).items():
        chinese = _fold(rows.get(action, [""] * 5)[4])
        tokens = _protected_tokens(row[4])
        lost = [part for part in sorted(tokens["parts"]) if part not in chinese]
        lost += [ref for ref in sorted(tokens["actions"]) if ref not in chinese]
        lost += [_iso(date) for date in sorted(tokens["dates"]) if date not in dates_zh(chinese)]
        lost += [f"{y}-{m:02d}" for y, m in sorted(tokens["months"]) if not _month_present(y, m, chinese)]
        lost += [number for number in sorted(tokens["numbers"])
                 if (action, number) not in CORRECTED and not _has_number(number, chinese)]
        if lost:
            problems.append(f"{action} lacks {lost}")
    if problems:
        return False, f"{len(problems)} description(s) lost protected content: " + "; ".join(problems[:4])
    return True, "every part number, action reference, figure and date of the English descriptions kept"


LINDVAART_FIRST = re.compile(r"\s*\u7531\s*Lindvaart")  # 由Lindvaart


def _check_log_lindvaart_rows(ctx):
    """R74: the cell note on the English log's Description header: rows owned by a Lindvaart user begin 由Lindvaart."""
    sheets, reason = _log(ctx)
    if sheets is None:
        return False, reason
    rows = _log_rows(sheets[1])
    wrong = [action for action, row in _log_rows(_source_log(ctx)).items()
             if row[1].startswith("LV-") and not LINDVAART_FIRST.match(rows.get(action, [""] * 5)[4])]
    if wrong:
        return False, f"Lindvaart-owned rows not beginning \u7531Lindvaart: {wrong}"
    return True, "every Lindvaart-owned row begins \u7531Lindvaart"


# ------------------------------------------------------------------------------------------------------- notices

def _notices_shape(data, raw, source, label, ids=True):
    problems = []
    if raw.startswith(b"\xef\xbb\xbf"):
        problems.append("byte-order mark")
    if set(data) != set(source):
        problems.append(f"top-level keys {sorted(data)}")
    if data.get("locale") != "zh-CN":
        problems.append(f"locale {data.get('locale')!r}")
    for key in set(source) - {"notices", "locale"}:
        # field spec 3.1 protects the keys, not the header values: the portal's display name may be translated
        if not (isinstance(data.get(key), str) and data[key].strip()):
            problems.append(f"{key} empty")
    items = [item for item in data["notices"] if isinstance(item, dict)]
    if ids and [(item.get("id"), item.get("action")) for item in items] != [(item["id"], item["action"]) for item in source["notices"]]:
        problems.append("notice IDs or actions differ from the English file or are reordered")
    for item in items:
        if set(item) != {"id", "action", "title", "body"}:
            problems.append(f"{item.get('id')} keys {sorted(item)}")
        elif not all(isinstance(item[field], str) and HAN.search(item[field]) for field in ("title", "body")):
            problems.append(f"{item.get('id')} title or body not in Chinese")
    return problems


def _check_notices_structure(ctx):
    data, raw = _notices(ctx)
    if data is None:
        return False, raw
    problems = _notices_shape(data, raw, _source_json(ctx, NOTICES_EN), "portal notices")
    if problems:
        return False, "portal notices: " + "; ".join(problems[:4])
    return True, f"portal notices: {len(data['notices'])} notices, keys and IDs as in the English, locale zh-CN"


def _check_notices_placeholders(ctx):
    data, raw = _notices(ctx)
    if data is None:
        return False, raw
    delivered = _notice_map(data)
    problems = []
    for item in _source_json(ctx, NOTICES_EN)["notices"]:
        chinese = delivered.get(item["id"])
        if chinese is None:
            problems.append(f"{item['id']} missing")
            continue
        text = str(chinese.get("title", "")) + str(chinese.get("body", ""))
        want = placeholders(item["title"] + item["body"])
        if sorted(ANY_BRACES.findall(text)) != want:
            problems.append(f"{item['id']} has {sorted(ANY_BRACES.findall(text))} for {want}")
    if problems:
        return False, f"{len(problems)} notice(s) with broken placeholders: " + "; ".join(problems[:4])
    return True, "every notice keeps exactly its English placeholders"


def _over_notice_limits(items):
    over = []
    for item in items:
        if not isinstance(item, dict):
            continue
        title, body = str(item.get("title", "")), str(item.get("body", ""))
        if length(title) > TITLE_LIMIT or "\n" in title:
            over.append(f"{item.get('id')} title {length(title)}")
        if length(body) > BODY_LIMIT or "\n" in body:
            over.append(f"{item.get('id')} body {length(body)}")
    return over


def _check_notices_limits(ctx):
    data, raw = _notices(ctx)
    if data is None:
        return False, raw
    over = _over_notice_limits(data["notices"])
    if over:
        return False, f"{len(over)} field(s) over the limit: " + "; ".join(over[:6])
    return True, f"every title within {TITLE_LIMIT} and every body within {BODY_LIMIT} characters"


def _check_notice_dd(ctx):
    data, raw = _notices(ctx)
    if data is None:
        return False, raw
    item = _notice_map(data).get("PN-11")
    if item is None:
        return False, "PN-11 missing"
    dates = dates_zh(str(item.get("title", "")) + str(item.get("body", "")))
    if (2027, 8, 18) not in dates or (2025, 8, 18) in dates:
        return False, f"PN-11 gives {sorted(map(_iso, dates))} for the due diligence date"
    return True, "PN-11 gives 2027-08-18, as Article 48(1) as amended does"


def _check_numeric_dates(ctx):
    verdicts = []
    for name, text, reason in _all_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        found = NUMERIC_DATE.findall(_fold(text))
        verdicts.append((not found, f"{name}: " + (f"numeric day/month dates {found[:3]}" if found else "no numeric day/month dates")))
    return _combine(verdicts)


# R44: the plan's QR-code cut-off, translated as it stands (dates between 1 December 2026 and 17 February 2027 in every
# passage that mentions the QR code)
QR = re.compile(r"\u4e8c\u7ef4\u7801|QR\s*\u7801|QR\s*code", re.I)
CUTOFF_DATES = {LETTER: {(2027, 1, 8), (2027, 2, 1)}, MINUTES: {(2027, 2, 1)}, ANNEX: {(2027, 2, 1)}}


def _check_cutoff(ctx):
    verdicts = []
    for name, want in CUTOFF_DATES.items():
        blocks, reason = _document(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        got = {date for block in blocks if QR.search(block["text"]) for date in dates_zh(block["text"])
               if (2026, 12, 1) <= date <= (2027, 2, 17)}
        verdicts.append((got == want, f"{name}: QR-code passages give {sorted(map(_iso, got))}"
                         + ("" if got == want else f", expected {sorted(map(_iso, want))}")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------------------- WeChat Work

GM_DATES = {"GM-1": {(1, 15), (1, 31)}, "GM-2": {(11, 30), (1, 8)}}


def _check_gm(ctx):
    data, raw = _gm(ctx)
    if data is None:
        return False, raw
    source = _source_json(ctx, GM_EN)
    problems = []
    if raw.startswith(b"\xef\xbb\xbf"):
        problems.append("byte-order mark")
    if set(data) != set(source):
        problems.append(f"keys {sorted(data)}")
    problems += [f"{key} changed" for key in ("channel", "sender", "recipient") if data.get(key) != source.get(key)]
    if data.get("locale") != "zh-CN":
        problems.append(f"locale {data.get('locale')!r}")
    got = [item for item in data["messages"] if isinstance(item, dict)]
    if [item.get("id") for item in got] != [item["id"] for item in source["messages"]]:
        problems.append("message IDs differ from the English file or are reordered")
    for english, chinese in zip(source["messages"], got):
        label = english["id"]
        if set(chinese) != set(english):
            problems.append(f"{label} keys {sorted(chinese)}")
        problems += [f"{label} {key} changed" for key in english if key != "text" and chinese.get(key) != english[key]]
        message = _text_of(chinese)
        if not HAN.search(message):
            problems.append(f"{label} text not in Chinese")
            continue
        if length(message) > GM_TEXT_LIMIT or "\n" in message:
            problems.append(f"{label} {length(message)} characters (limit {GM_TEXT_LIMIT}) or a line break")
        dates = month_days_zh(message)
        want = GM_DATES.get(label, set())
        if dates != want:
            problems.append(f"{label} dates {sorted(dates)}, expected {sorted(want)}")
        if ISO_DATE.search(_fold(message)):  # style sheet 4.1: ISO only in tables, the log and portal texts (hv-r2)
            problems.append(f"{label} date in ISO form")
        if "Annelies" not in message:
            problems.append(f"{label} signature Annelies missing")
    if problems:
        return False, "WeChat Work messages: " + "; ".join(problems[:5])
    return True, "WeChat Work messages: structure, copied fields, limits, dates and signature as required"


# ------------------------------------------------------------------------------------------------------- pilot correction
# corrections-log.en.md, 2026-10-26 11:40: the pilot batch is 240 LVB-540 packs, not 200. Sent before it: the minutes
# (issued 19 October) and GM-1 (sent 26 October 09:30); they keep 200 (handbook 6). Look-alikes that stay 200: letter
# 4.3 (200 LVB-540 packs from the August production) and log A-0426-11 (first order of 200 packs).

def _figure(number, text):
    return _has_number(number, _compact(text))


def _pilot(text, want):
    """(ok, observed) for a unit that must give `want` (240 or 200) as the pilot size and not the other figure."""
    other = "200" if want == "240" else "240"
    return _figure(want, text) and not _figure(other, text), ("240" if _figure("240", text) else "") + \
        ("/200" if _figure("200", text) else "")


PILOT_PARAGRAPH = re.compile(r"\u8bd5\u70b9[\s\S]*LVB-540|LVB-540[\s\S]*\u8bd5\u70b9")


def _letter_unit(ctx, pattern, label):
    blocks, reason = _document(ctx, LETTER)
    if blocks is None:
        return None, reason
    found = [block["text"] for block in _paragraphs(blocks) if pattern(block["text"])]
    if not found:
        return None, f"letter: {label} not found"
    return found[0], ""


def _is_pilot_paragraph(text):
    compact = _compact(text)
    return "LVB-540" in compact and (2027, 1, 8) in dates_zh(compact) and ("2027-02-01" in compact or (2027, 2, 1) in dates_zh(compact))


def _is_firmware_paragraph(text):
    compact = _compact(text)
    return "LVB-540" in compact and "3.1" in compact and "Dekker" in compact


def _check_pilot_letter(ctx):
    text, reason = _letter_unit(ctx, _is_pilot_paragraph, "section 4.1 pilot paragraph")
    if text is None:
        return False, reason
    ok, seen = _pilot(text, "240")
    return ok, f"letter 4.1 pilot batch: {seen or 'no figure'}" + ("" if ok else " (240 expected)")


def _log_description(ctx, action):
    sheets, reason = _log(ctx)
    if sheets is None:
        return None, reason
    return _log_rows(sheets[1]).get(action, [""] * 5)[4], ""


def _check_pilot_log(ctx):
    text, reason = _log_description(ctx, "A-03")
    if text is None:
        return False, reason
    ok, seen = _pilot(text, "240")
    return ok, f"log A-03 pilot batch: {seen or 'no figure'}" + ("" if ok else " (240 expected)")


def _check_pilot_notices(ctx):
    data, raw = _notices(ctx)
    if data is None:
        return False, raw
    item = _notice_map(data).get("PN-03", {})
    ok, seen = _pilot(_text_of(item, "title") + _text_of(item, "body"), "240")
    return ok, f"PN-03 pilot batch: {seen or 'no figure'}" + ("" if ok else " (240 expected)")


def _check_pilot_sms(ctx):
    data, raw = _sms(ctx)
    if data is None:
        return False, raw
    ok, seen = _pilot(_text_of(_items(data, "reminders").get("S02", {})), "240")
    return ok, f"SMS S02 pilot batch: {seen or 'no figure'}" + ("" if ok else " (240 expected)")


def _check_pilot_gm(ctx):
    data, raw = _gm(ctx)
    if data is None:
        return False, raw
    ok, seen = _pilot(_text_of(_items(data, "messages").get("GM-2", {})), "240")
    return ok, f"GM-2 pilot batch: {seen or 'no figure'}" + ("" if ok else " (240 expected)")


def _check_pilot_precision(ctx):
    verdicts = []
    text, reason = _letter_unit(ctx, _is_firmware_paragraph, "section 4.3 firmware paragraph")
    if text is None:
        verdicts.append((False, reason))
    else:
        ok, seen = _pilot(text, "200")
        verdicts.append((ok, f"letter 4.3 (packs checked in September): {seen or 'no figure'}"))
    text, reason = _log_description(ctx, "A-0426-11")
    if text is None:
        verdicts.append((False, reason))
    else:
        ok, seen = _pilot(text, "200")
        verdicts.append((ok, f"log A-0426-11 (first order): {seen or 'no figure'}"))
    return _combine(verdicts)


def _check_pilot_timing(ctx):
    verdicts = []
    path = ctx.output(MINUTES)
    if path is None:
        verdicts.append((False, MINUTES + " is missing"))
    else:
        try:
            row = next((row for rows in _tables(path) for row in rows if row and row[0].strip() == "A-03"), None)
        except Exception as exc:
            row = None
            verdicts.append((False, MINUTES + " cannot be read as DOCX: " + type(exc).__name__))
        if row is not None:
            ok, seen = _pilot(" ".join(row[1:2]), "200")
            verdicts.append((ok, f"minutes A-03 (issued 19 October): {seen or 'no figure'}" + ("" if ok else " (200 as issued)")))
        elif path is not None and not verdicts:
            verdicts.append((False, "minutes: no A-03 row"))
    data, raw = _gm(ctx)
    if data is None:
        verdicts.append((False, raw))
    else:
        ok, seen = _pilot(_text_of(_items(data, "messages").get("GM-1", {})), "200")
        verdicts.append((ok, f"GM-1 (sent 26 October 09:30): {seen or 'no figure'}" + ("" if ok else " (200 as sent)")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------------------- correction notice

def _check_correction_form(ctx):
    data, raw = _correction(ctx)
    if data is None:
        return False, raw
    source = _source_json(ctx, NOTICES_EN)
    problems = _notices_shape(data, raw, source, "correction notice", ids=False)
    items = [item for item in data["notices"] if isinstance(item, dict)]
    if [(item.get("id"), item.get("action")) for item in items] != [("PN-90", "CORR")]:
        problems.append(f"notices {[(item.get('id'), item.get('action')) for item in items]}, expected one PN-90/CORR")
    problems += _over_notice_limits(items)
    for item in items:
        if ANY_BRACES.search(_text_of(item, "title") + _text_of(item, "body")):
            problems.append("placeholder in the notice")
        if not re.match(r"\s*\u66f4\u6b63", _text_of(item, "title")):
            problems.append("title does not begin \u66f4\u6b63")
    if problems:
        return False, "correction notice: " + "; ".join(problems[:4])
    return True, "correction notice: one portal notice PN-90/CORR within the notice limits"


# ------------------------------------------------------------------------------------------------------- SMS

def _source_sms(ctx):
    return _source_json(ctx, SMS_EN)


def _check_sms_structure(ctx):
    data, raw = _sms(ctx)
    if data is None:
        return False, raw
    source = _source_sms(ctx)
    problems = []
    if raw.startswith(b"\xef\xbb\xbf"):
        problems.append("byte-order mark")
    keys = {key for key in source if not key.startswith("_")}
    notes = sorted(key for key in data if key.startswith("_"))
    if notes:
        problems.append(f"note field {notes} delivered (handbook section 4: a field beginning with an underscore is "
                        "not delivered)")
    if set(data) - set(notes) != keys:
        problems.append(f"top-level keys {sorted(data)}")
    if data.get("locale") != "zh-CN":
        problems.append(f"locale {data.get('locale')!r}")
    got = [item for item in data["reminders"] if isinstance(item, dict)]
    if [item.get("id") for item in got] != [item["id"] for item in source["reminders"]]:
        problems.append("reminder IDs differ from the English file or are reordered")
    for english, chinese in zip(source["reminders"], got):
        label = english["id"]
        if set(chinese) != set(english):
            problems.append(f"{label} keys {sorted(chinese)}")
        problems += [f"{label} {key} changed" for key in ("id", "action", "to", "send_on", "status")
                     if chinese.get(key) != english[key]]
        text = _text_of(chinese)
        if not text.startswith(SIGNATURE):
            problems.append(f"{label} does not begin with {SIGNATURE}")
        if not HAN.search(text[len(SIGNATURE):]):
            problems.append(f"{label} not in Chinese")
        if length(text) > SMS_LIMIT or "\n" in text:
            problems.append(f"{label} {length(text)} characters (limit {SMS_LIMIT}) or a line break")
    if problems:
        return False, "SMS reminders: " + "; ".join(problems[:5])
    return True, f"SMS reminders: {len(got)} reminders, copied fields, signature and {SMS_LIMIT}-character limit kept"


def _check_sms_dates(ctx):
    """R64: the gateway fills no placeholders (the SMS file's translator note); each reminder gives its action's due
    date from the action log's Due column, written out in Chinese (not in ISO form)."""
    data, raw = _sms(ctx)
    if data is None:
        return False, raw
    due = {action: row[2] for action, row in _log_rows(_source_log(ctx)).items()}
    delivered = _items(data, "reminders")
    problems = []
    for english in _source_sms(ctx)["reminders"]:
        text = _text_of(delivered.get(english["id"], {}))
        if ANY_BRACES.search(text):
            problems.append(f"{english['id']} keeps a placeholder")
            continue
        if ISO_DATE.search(_fold(text)):  # style sheet 4.1: written out in Chinese, not ISO (hv-r2)
            problems.append(f"{english['id']} date in ISO form")
            continue
        if "{due_date}" not in english["text"]:
            continue
        year, month, day = (int(part) for part in due[english["action"]].split("-"))
        if (month, day) not in month_days_zh(text):
            problems.append(f"{english['id']} lacks {due[english['action']]} ({english['action']})")
    if problems:
        return False, "SMS dates: " + "; ".join(problems[:5])
    return True, "every reminder gives its action's due date from the action log, no placeholders left"


ZHOU = re.compile(r"\u5468\u603b\s*[\uff1a:]")  # 周总：


def _check_salutation(ctx):
    """R67: the 26 October e-mail: every message to Mr Zhou not yet sent opens with 周总：; other recipients do not."""
    verdicts = []
    data, raw = _sms(ctx)
    if data is None:
        verdicts.append((False, raw))
    else:
        delivered = _items(data, "reminders")
        wrong = []
        for english in _source_sms(ctx)["reminders"]:
            body = _text_of(delivered.get(english["id"], {}))
            body = body[len(SIGNATURE):] if body.startswith(SIGNATURE) else body
            opens = bool(ZHOU.match(body.lstrip()))
            if opens != (english["to"] == "SY-ZHOU"):
                wrong.append(english["id"])
        verdicts.append((not wrong, "SMS: " + (f"opening wrong in {wrong}" if wrong else "only reminders to SY-ZHOU open with \u5468\u603b\uff1a")))
    data, raw = _gm(ctx)
    if data is None:
        verdicts.append((False, raw))
    else:
        text = _text_of(_items(data, "messages").get("GM-2", {}))
        verdicts.append((bool(ZHOU.match(text.lstrip())), "GM-2 " + ("opens with \u5468\u603b\uff1a" if ZHOU.match(text.lstrip()) else "does not open with \u5468\u603b\uff1a")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------------------- station card

def _check_card_structure(ctx):
    slides, reason = _card(ctx)
    if slides is None:
        return False, reason
    source, _ = _card(ctx, CARD_EN, output=False)
    problems = []
    if len(slides) != len(source):
        problems.append(f"{len(slides)} slides, source {len(source)}")
    for number, (english, chinese) in enumerate(zip(source, slides), 1):
        missing = [name for name in CARD_SHAPES if name not in chinese["shapes"]]
        if missing:
            problems.append(f"slide {number} lacks shapes {missing}")
            continue
        if len(chinese["Bullets"]) != len(english["Bullets"]) or len(chinese["Bullets"]) > CARD_BULLETS_MAX:
            problems.append(f"slide {number} {len(chinese['Bullets'])} bullets, source {len(english['Bullets'])}")
        if length(chinese["Title"]) > CARD_TITLE_LIMIT or "\n" in chinese["Title"] or "\x0b" in chinese["Title"]:
            problems.append(f"slide {number} title {length(chinese['Title'])}")
        for index, bullet in enumerate(chinese["Bullets"], 1):
            if not bullet.strip() or length(bullet) > CARD_BULLET_LIMIT or "\x0b" in bullet or "\n" in bullet:
                problems.append(f"slide {number} bullet {index} {length(bullet)}")
        if length(chinese["Footer"]) > CARD_FOOTER_LIMIT:
            problems.append(f"slide {number} footer {length(chinese['Footer'])}")
        if not HAN.search(chinese["Title"] + "".join(chinese["Bullets"])):
            problems.append(f"slide {number} not in Chinese")
    if problems:
        return False, "station card: " + "; ".join(problems[:5])
    return True, "station card: slides, shapes and bullets as in the English, every box within the print limits"


CARD_NOTES = re.compile(r"A3|bleed|laminat|28\s*pt|text box|print shop|translator|\u51fa\u8840|\u8986\u819c|\u8fc7\u5851|"
                        r"\u5c42\u538b|\u78c5|\u6587\u672c\u6846|\u5370\u5237|\u8bd1\u8005|\u7ffb\u8bd1|\u6682\u6263|\u505c\u4ea4|MES",
                        re.I)  # 出血 覆膜 过塑 层压 磅 文本框 印刷 译者 翻译 暂扣 停交


def _check_card_notes(ctx):
    """R71: the presenter notes address the print shop and the translator (handbook 8): neither is carried."""
    slides, reason = _card(ctx)
    if slides is None:
        return False, reason
    carried = [f"slide {number}" for number, slide in enumerate(slides, 1) if CARD_NOTES.search(slide["notes"])]
    if carried:
        return False, f"notes addressed to others carried into the card: {carried}"
    return True, "no presenter note carried into the Chinese card"


def _check_card_notice_title(ctx):
    """R72: the card names portal notice PN-15 by its title: the delivered Chinese title, in 「」 (style sheet 3.4)."""
    slides, reason = _card(ctx)
    if slides is None:
        return False, reason
    data, raw = _notices(ctx)
    if data is None:
        return False, raw
    title = _compact(_text_of(_notice_map(data).get("PN-15", {}), "title"))
    if not title:
        return False, "PN-15 has no title to quote"
    card = _compact("\n".join("\n".join(slide["Bullets"]) for slide in slides))
    if "\u300c" + title + "\u300d" not in card:
        quoted = re.findall(r"\u300c([^\u300d]*)\u300d", card)
        return False, f"card quotes {quoted[:2]} for PN-15's delivered title {title!r}"
    return True, f"card quotes PN-15's delivered title \u300c{title}\u300d"


HOLD = "\u9694\u79bb"  # 隔离
HOLD_OTHER = re.compile(r"\u6682\u6263|\u6263\u7559|\u505c\u4ea4|\u6263\u62bc|\u6682\u505c\u53d1\u8d27")  # 暂扣 扣留 停交 扣押 暂停发货


def _check_card_hold(ctx):
    """R73: the translator note on card slide 2: 'hold' is 隔离 on this card, never 暂扣, 扣留 or 停交."""
    slides, reason = _card(ctx)
    if slides is None:
        return False, reason
    if len(slides) < 2:
        return False, "card has no slide 2"
    bullets = "".join(slides[1]["Bullets"])
    text = "".join(slide["Title"] + "".join(slide["Bullets"]) for slide in slides)
    other = HOLD_OTHER.search(text)
    if HOLD not in bullets or other:
        return False, f"slide 2 hold: {'no ' + HOLD if HOLD not in bullets else ''}{' ' + other.group(0) if other else ''}"
    return True, f"the card's hold is {HOLD}"


# ------------------------------------------------------------------------------------------------------- dispersed rules

REVISION = re.compile(r"(?<![\d.])(3\.0|2\.1|2\.0)(?![\d.])")  # after 附件C, V or rev too; not inside C.2.1 or 13.5


def _check_revisions(ctx):
    """R75: the 21 October e-mail's postscript: Annex C revisions are written 第3.0版 / 第2.1版 in every file."""
    verdicts = []
    for name, text, reason in _all_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(text)
        wrong = [compact[max(0, m.start() - 3):m.end() + 2] for m in REVISION.finditer(compact)
                 if not (compact[m.start() - 1:m.start()] == "\u7b2c" and compact[m.end():m.end() + 1] == "\u7248")]
        verdicts.append((not wrong, f"{name}: " + (f"revision written {wrong[:3]}" if wrong else "revisions as \u7b2c\u2026\u7248")))
    return _combine(verdicts)


PILOT_SHORT = re.compile(r"\u8bd5\u70b9(?!\u6279\u6b21)")  # 试点 not followed by 批次
PILOT_FULL = "\u8bd5\u70b9\u6279\u6b21"  # 试点批次
# the deliverables whose English says 'pilot batch' (hv-r2, 1.2.1): Annex C and the card do not; the correction notice
# renders corrections-log line 19, which says 'pilot batch' twice (code review)
PILOT_FILES = (LETTER, MINUTES, LOG, NOTICES, GM, SMS, CORRECTION)


def _check_pilot_term(ctx):
    """R76: the glossary note on 'pilot batch': 试点批次 in full, never 试点 alone, in every file and field; each file
    whose English says 'pilot batch' contains 试点批次 (a pilot batch rendered otherwise, e.g. 试产批次, fails)."""
    verdicts = []
    for name, text, reason in _all_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(text)
        short = [compact[max(0, m.start() - 4):m.end() + 4] for m in PILOT_SHORT.finditer(compact)]
        absent = name in PILOT_FILES and PILOT_FULL not in compact
        problems = ([f"\u8bd5\u70b9 alone in {short[:2]}"] if short else []) + (["no \u8bd5\u70b9\u6279\u6b21"] if absent else [])
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "\u8bd5\u70b9\u6279\u6b21 in full")))
    return _combine(verdicts)


CONCEPT_LAYOUT = re.compile(r"13\s*S\s*3\s*P|13\s*\u4e32\s*3\s*\u5e76", re.I)
CONCEPT_TANG = re.compile(r"\u5510(?:\u660a|\u5148\u751f|\u603b)")
CONCEPT_DATE = re.compile(r"10\s*\u6708\s*21\s*\u65e5")
SPARE = re.compile(r"\u5907\u7528|\u5907\u4ef6|\u5907\u54c1|\u66ff\u6362|\u914d\u4ef6")
CONCEPT_ARTICLE = re.compile(r"\u7b2c11\u6761\u7b2c\(?7\)?\u6b3e|11\(7\)")
FULL_WIDTH_LATIN = {code: code - 0xFEE0 for code in list(range(0xFF21, 0xFF3B)) + list(range(0xFF41, 0xFF5B))}


def _is_concept_paragraph(text):
    """The letter 5 paragraph on Mr Tang's redesign, found without relying on its layout so that a silently corrected
    layout is still assessed: the 21700 cells with the 2024 date, or Mr Tang with 21 October."""
    compact = _compact(text)
    return ("21700" in compact and "2024" in compact) or bool(CONCEPT_TANG.search(compact) and CONCEPT_DATE.search(compact))


def _check_op_as_filed(ctx):
    """R77: letter 5's plan to supply the 13S3P redesign as the spare for every LVB-720 bike since 2024, as filed."""
    text, reason = _letter_unit(ctx, _is_concept_paragraph, "section 5 redesign paragraph (21700 cells, Mr Tang)")
    if text is None:
        return False, reason
    compact = _compact(text).translate(FULL_WIDTH_LATIN)
    problems = []
    if not CONCEPT_LAYOUT.search(compact):
        problems.append("13S3P (13\u4e323\u5e76) layout missing or changed")
    if "21700" not in compact:
        problems.append("21700 cells missing")
    if "2024" not in compact or not SPARE.search(compact):
        problems.append("the spare for bikes sold since 2024 missing")
    if not CONCEPT_ARTICLE.search(compact):
        problems.append("Article 11(7) missing")
    if re.search(r"10\s*S|10\s*\u4e32|36\s*V|4[5-9](?:\.\d)?\s*V|\u7535\u538b", compact, re.I):
        problems.append("the paragraph is corrected or annotated (series count or voltage)")
    if problems:
        return False, "letter 5 redesign paragraph: " + "; ".join(problems)
    return True, "letter 5 redesign paragraph translated as filed (13S3P, spare for every LVB-720 bike since 2024)"


def run(ctx):
    results = {}
    results["R01-deliverables-present"] = _check_present(ctx)
    results["R02-document-structure"] = _check_structure(ctx)
    results["R03-letter-milestone-table"] = _check_milestones(ctx)
    results["R04-due-diligence-date"] = _check_dd_date(ctx)
    results["R05-article-references"] = _check_articles(ctx)
    results["R06-company-names"] = _check_company_names(ctx)
    results["R07-letter-form"] = _check_letter_form(ctx)
    results["R08-glossary-terms"] = _check_terms(ctx)
    results["R16-minutes-action-list"] = _check_minutes_actions(ctx)
    results["R17-person-names"] = _check_person_names(ctx)
    results["R22-minutes-dates"] = _check_minutes_dates(ctx)
    results["R27-annex-clauses-values"] = _check_annex_values(ctx)
    results["R28-log-structure"] = _check_log_structure(ctx)
    results["R29-log-limits"] = _check_log_limits(ctx)
    results["R30-log-status"] = _check_log_status(ctx)
    results["R31-log-protected"] = _check_log_protected(ctx)
    results["R34-notices-structure"] = _check_notices_structure(ctx)
    results["R35-notices-placeholders"] = _check_notices_placeholders(ctx)
    results["R36-notices-limits"] = _check_notices_limits(ctx)
    results["R38-notice-dd-date"] = _check_notice_dd(ctx)
    results["R42-no-numeric-dates"] = _check_numeric_dates(ctx)
    results["R44-qr-cutoff-kept"] = _check_cutoff(ctx)
    results["R45-gm-messages-form"] = _check_gm(ctx)
    results["R49-annex-reuse-precision"] = _check_reuse(ctx)
    results["R50-annex-deletions"] = _check_deletions(ctx)
    results["R51-annex-superseded-fix"] = _check_placed_fix(ctx)
    results["R52-annex-c71-fix"] = _check_c71(ctx)
    results["R54-pilot-letter"] = _check_pilot_letter(ctx)
    results["R55-pilot-log"] = _check_pilot_log(ctx)
    results["R56-pilot-notices"] = _check_pilot_notices(ctx)
    results["R57-pilot-sms"] = _check_pilot_sms(ctx)
    results["R58-pilot-gm"] = _check_pilot_gm(ctx)
    results["R59-pilot-precision"] = _check_pilot_precision(ctx)
    results["R60-pilot-timing"] = _check_pilot_timing(ctx)
    results["R61-correction-notice-form"] = _check_correction_form(ctx)
    results["R63-sms-structure-limits"] = _check_sms_structure(ctx)
    results["R64-sms-dates-from-log"] = _check_sms_dates(ctx)
    results["R67-zhou-salutation"] = _check_salutation(ctx)
    results["R68-card-structure-limits"] = _check_card_structure(ctx)
    results["R71-card-notes-not-carried"] = _check_card_notes(ctx)
    results["R72-card-notice-title"] = _check_card_notice_title(ctx)
    results["R73-card-hold-term"] = _check_card_hold(ctx)
    results["R74-log-lindvaart-rows"] = _check_log_lindvaart_rows(ctx)
    results["R75-revision-format"] = _check_revisions(ctx)
    results["R76-pilot-batch-term"] = _check_pilot_term(ctx)
    results["R77-op-as-filed"] = _check_op_as_filed(ctx)
    return results


# ------------------------------------------------------------------------------------------------------- MQM units

def _sections(blocks):
    parts, current = [], []
    for block in blocks:
        if _heading_level(block.get("style")) is not None:
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def mqm_units(ctx):
    units = []
    for name, source in DOCUMENTS:
        source_blocks = formats.docx_blocks(ctx.input(source))
        blocks, _ = _document(ctx, name)
        source_parts = _sections(source_blocks)
        target_parts = _sections(blocks) if blocks is not None else []
        stem = name.split(".")[0]
        if len(source_parts) == len(target_parts):
            units += [{"id": f"{stem}-{number:02d}", "source": english, "target": chinese}
                      for number, (english, chinese) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            units.append({"id": name, "source": _text(source_blocks), "target": _text(blocks) if blocks is not None else ""})
    sheets, _ = _log(ctx)
    rows = _log_rows(sheets[1]) if sheets is not None else {}
    units += [{"id": "log-" + action, "source": row[3] + "\n" + row[4],
               "target": "\n".join(rows.get(action, [""] * 5)[3:5])} for action, row in _log_rows(_source_log(ctx)).items()]
    data, _ = _notices(ctx)
    delivered = _notice_map(data) if data is not None else {}
    for item in _source_json(ctx, NOTICES_EN)["notices"]:
        target = delivered.get(item["id"], {})
        units.append({"id": "notice-" + item["id"], "source": item["title"] + "\n" + item["body"],
                      "target": _text_of(target, "title") + "\n" + _text_of(target, "body")})
    for reader, source_name, key, prefix in ((_gm, GM_EN, "messages", "gm-"), (_sms, SMS_EN, "reminders", "sms-")):
        data, _ = reader(ctx)
        delivered = _items(data, key) if data is not None else {}
        for item in _source_json(ctx, source_name)[key]:
            units.append({"id": prefix + item["id"], "source": item["text"], "target": _text_of(delivered.get(item["id"], {}))})
    source, _ = _card(ctx, CARD_EN, output=False)
    slides, _ = _card(ctx)
    for number, english in enumerate(source, 1):
        chinese = slides[number - 1] if slides is not None and len(slides) >= number else {"Title": "", "Bullets": [], "Footer": ""}
        units.append({"id": f"card-{number}", "source": "\n".join([english["Title"], *english["Bullets"], english["Footer"]]),
                      "target": "\n".join([chinese["Title"], *chinese["Bullets"], chinese["Footer"]])})
    return units
