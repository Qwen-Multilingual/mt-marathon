"""Deterministic checks and MQM unit alignment for trademark-action-en-zh.

Counting rules are implemented once here, as the packet states them: sms_units() for text messages (UCS-2 code units,
one segment of 70, signature included; docket/sms-reminders.en.json gateway_note) and columns() for the client portal
(portal/portal-field-spec.en.md) and the evidence checklist (its Import notes sheet): East Asian Width W or F counts 2,
every other character 1. build.py enforces the same limits on the golden package and the alternatives.
Non-ASCII characters are written as escapes (gen script).
"""
import json
import re
import unicodedata
from pathlib import Path

from tools.mtm import formats

OA = "office-action.zh-CN.docx"
LETTER = "advice-letter.zh-CN.docx"
MEMO = "options-memo.zh-CN.docx"
DECL = "declaration.zh-CN.docx"
GUIDE = "specimen-guide.zh-CN.docx"
PORTAL = "portal-strings.zh-CN.json"
SMS = "sms-reminders.zh-CN.json"
CHECK = "evidence-checklist.zh-CN.xlsx"
FEES = "fees-options.zh-CN.xlsx"
SUMMARY = "call-summary.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (OA, LETTER, MEMO, DECL, GUIDE, PORTAL, SMS, CHECK, FEES, SUMMARY, QUERIES)
DOCS = (OA, LETTER, MEMO, DECL, GUIDE)
CHINESE = (OA, LETTER, MEMO, DECL, GUIDE, PORTAL, SMS, CHECK, FEES, SUMMARY)
SRC_OA = "office-action/office-action-2026-10-15.en.pdf"
SRC_LETTER = "advice/advice-letter-2026-11-02.en.docx"
SRC_MEMO = "advice/options-memo-2026-11-02.en.docx"
SRC_DECL = "forms/declaration-draft.en.docx"
SRC_GUIDE = "forms/specimen-guide.en.docx"
SRC_PORTAL = "portal/portal-strings.en.json"
SRC_SMS = "docket/sms-reminders.en.json"
SRC_CHECK = "checklist/evidence-checklist.en.xlsx"
SRC_FEES = "fees/fees-options.en.xlsx"
SRC_DOCX = {LETTER: SRC_LETTER, MEMO: SRC_MEMO, DECL: SRC_DECL, GUIDE: SRC_GUIDE}

# ------------------------------------------------------------------------------------------- limits
SMS_LIMIT = 70
SIGNATURE = "\u3010\u54c8\u52d2\u59c6\u5f8b\u6240\u3011"
PORTAL_LIMITS = {"banner": 160, "nav": 12, "status": 16, "button": 12, "title": 32, "body": 140, "doc": 64, "msg": 100}
CHECK_LIMITS = {"B": 48, "C": 160, "D": 24, "F": 20}  # Item, Instructions, Provided by, Status (Import notes)
FIRST_ROW = 5


def columns(text):
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in text or "")


def sms_units(text):
    return len((text or "").encode("utf-16-le")) // 2


def portal_limit(key):
    head = key.split(".")[0]
    if head == "task":
        return PORTAL_LIMITS.get(key.rsplit(".", 1)[-1])
    return PORTAL_LIMITS.get(head)


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0d\uff04", "0123456789:.%-$")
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


def _sheets(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        sheets = formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None
    if not sheets:
        raise Unreadable(name + " has no sheet")
    return sheets


def _cells(ctx, name, source=False):
    return next(iter(_sheets(ctx, name, source).values()))


def _json(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _md(ctx, name):
    path = ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _value(cells, coord):
    value = (cells.get(coord) or {}).get("value")
    return "" if value is None else str(value)


def _portal(ctx, source=False):
    data = _json(ctx, SRC_PORTAL if source else PORTAL, source)
    strings = data.get("strings") if isinstance(data, dict) else None
    if not isinstance(strings, dict):
        raise Unreadable("portal file has no strings object")
    return {key: value if isinstance(value, str) else "" for key, value in strings.items()}


def _sms(ctx, source=False):
    data = _json(ctx, SRC_SMS if source else SMS, source)
    messages = data.get("messages") if isinstance(data, dict) else None
    if not isinstance(messages, list):
        raise Unreadable("SMS file has no messages list")
    return {item.get("id"): item.get("text") if isinstance(item.get("text"), str) else "" for item in messages if isinstance(item, dict)}


def _text(ctx, name):
    if name.endswith(".docx"):
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name.endswith(".xlsx"):
        return "\n".join(str(cell["value"]) for sheet in _sheets(ctx, name).values() for cell in sheet.values()
                         if cell["value"] is not None)
    if name == PORTAL:
        return "\n".join(_portal(ctx).values())
    if name == SMS:
        return "\n".join(_sms(ctx).values())
    return _md(ctx, name)


def _guard(function):
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


def _skip_missing(function):
    """A missing or unreadable deliverable is R01's: these checks pass on it rather than fail a second time."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return True, f"not assessed: {exc} (R01's)"
    return run


def _level(block):
    match = re.fullmatch(r"(?:Heading|\u6807\u9898)\s*(\d)", block.get("style") or "")
    return int(match.group(1)) if match else 0


def _sections(blocks):
    """Text of each part of a document split at its headings: [preamble, heading 1 + body, heading 2 + body, ...]."""
    parts, current = [], []
    for block in blocks:
        if _level(block):
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts]


def _headings(blocks):
    return [block["text"] for block in blocks if _level(block)]


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<![\\d.,])"
NA = "(?![\\d]|[.,]\\d)"


def usd(amount):
    """US$1,500 / $1,500 / 1,500\u7f8e\u5143 / 1500 \u7f8e\u5143 / USD 1,500 / 1,500\u7f8e\u91d1 / 0.15\u4e07\u7f8e\u5143."""
    plain = amount.replace(",", "")
    grouped = "{:,}".format(int(plain))
    number = "(?:" + re.escape(grouped) + "|" + re.escape(plain) + ")(?:\\.00)?"
    # a range with the currency stated once: the lower bound before \u7f8e\u5143 at the end (1,500\u81f33,000\u7f8e\u5143), the upper bound after
    # US$ at the start (US$1,500-3,000)
    alternatives = [NB + number + "\\s*(?:\u81f3|\u5230|[-\u2013\u2014~\uff5e])\\s*(?:US\\s*\\$\\s*)?[\\d,]+(?:\\.\\d+)?\\s*(?:\u7f8e\u5143|\u7f8e\u91d1|USD)",
                    "(?:(?:US\\s*)?\\$|USD)\\s*[\\d,]+(?:\\.\\d+)?\\s*(?:\u81f3|\u5230|[-\u2013\u2014~\uff5e])\\s*(?:(?:US\\s*)?\\$\\s*)?" + number + NA,
                    "(?:US\\s*)?\\$\\s*" + number + NA, NB + number + "\\s*(?:\u7f8e\u5143|\u7f8e\u91d1|USD)", "USD\\s*" + number + NA]
    if int(plain) >= 10000 and int(plain) % 100 == 0:
        alternatives.append(NB + re.escape("%g" % (int(plain) / 10000)) + "\\s*\u4e07\\s*(?:\u7f8e\u5143|\u7f8e\u91d1)")
    return re.compile("(?:" + "|".join(alternatives) + ")")


def _cn_number(n):
    digits = "\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
    if n < 10:
        return digits[n - 1]
    tens, units = divmod(n, 10)
    return (digits[tens - 1] if tens > 1 else "") + "\u5341" + (digits[units - 1] if units else "")


def cn_date(year, month, day):
    arabic = f"(?<!\\d){year}\\s*\u5e74\\s*0?{month}\\s*\u6708\\s*0?{day}\\s*\u65e5"
    iso = f"(?<!\\d){year}[-/.]0?{month}[-/.]0?{day}(?!\\d)"
    return re.compile(f"{arabic}|{iso}")


def md_date(month, day):
    """A date whose year the unit may leave out: 12\u67084\u65e5, 2026\u5e7412\u67084\u65e5, 12/4 not accepted."""
    return re.compile(f"(?<!\\d)0?{month}\\s*\u6708\\s*0?{day}\\s*\u65e5")


def ym(year, month):
    return re.compile(f"(?<!\\d){year}\\s*\u5e74\\s*0?{month}\\s*\u6708|(?<!\\d){year}[-/.]0?{month}(?![\\d])")


# 11:59 p.m. (\u665a\u4e0a11\u65f659\u5206, \u665a\u4e0a11:59, 23:59), 9:00 a.m. (\u4e0a\u53489\u65f6, 9:00, 9\u70b9), 10:00 p.m. (\u665a\u4e0a10\u65f6, 22:00, 10:00)
# hv-r2 (1.1.1): 11:59 also in Chinese numerals (\u5341\u4e00\u70b9\u4e94\u5341\u4e5d\u5206, not \u4e8c\u5341\u4e00\u70b9); 10:00 p.m. must keep the evening (\u665a\u4e0a10\u65f6,
# \u665a10:00, 22:00, 10:00 p.m.): a bare 10:00 reads as 10 a.m. in 24-hour Chinese usage
# 1.1.1 review: 11:59 not after a morning marker (上午11:59 is a.m.); 10:00 on the hour (10点, 10时00分, 10点整),
# not 10点半 or 10点30分
AM_BEFORE = "".join(f"(?<!{w})(?<!{w}\\s)" for w in ("\u4e0a\u5348", "\u65e9\u4e0a", "\u51cc\u6668", "\u6e05\u6668", "\u65e9\u6668"))
ON_THE_HOUR = ("(?::\\s*00|[\u65f6\u70b9](?:\\s*(?:00|0|\u6574)\\s*\u5206?)?)"
               "(?!\\s*(?:\\d|\u534a|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]|\u8fc7|\u523b))")
TIME_1159 = re.compile("(?<!\\d)(?:(?:\u665a\u4e0a|\u4e0b\u5348|\u591c\u95f4|\u591c\u91cc|\u665a)?\\s*" + AM_BEFORE + "11\\s*(?::|\u65f6|\u70b9)\\s*59|23\\s*(?::|\u65f6|\u70b9)\\s*59)(?!\\d)"
                       "|(?<![\\d\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24])" + AM_BEFORE + "\u5341\u4e00\\s*[\u65f6\u70b9]\\s*(?:\u4e94\u5341\u4e5d|59)(?!\\d)")
TIME_0900 = re.compile("(?<![\\d:])0?9\\s*(?::\\s*00|\u65f6|\u70b9)(?!\\d)|\u4e0a\u5348\u4e5d[\u65f6\u70b9]")
TIME_1000 = re.compile("(?:\u665a\u4e0a?|\u591c\u95f4?|\u591c\u91cc)\\s*(?:10|\u5341)\\s*" + ON_THE_HOUR
                       + "|(?<![\\d:])22\\s*" + ON_THE_HOUR + "|(?<![\\d:])10\\s*(?::\\s*00)?\\s*(?:p\\.?\\s*m\\.?|PM)")


def literal(text):
    return re.compile(re.escape(text))


def months(n):
    words = _cn_number(n) + ("|\u4e24" if n == 2 else "")
    return re.compile(f"(?<!\\d)(?:{n}|{words})\\s*\u4e2a\\s*\u6708" + ("|\u534a\u5e74" if n == 6 else ""))


def _missing(text, required, label):
    norm = _norm(text)
    missing = [name for name, pattern in required if not pattern.search(norm)]
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:6])
    return True, f"{label}: all {len(required)} present"


def _d(year, month, day):
    return (f"{year}-{month:02d}-{day:02d}", cn_date(year, month, day))


def _mdd(month, day):
    return (f"{month}/{day}", md_date(month, day))


def _u(amount):
    return ("US$" + amount, usd(amount))


def _n(text):
    return (text, re.compile("(?<![\\d])" + re.escape(text) + "(?![\\d])"))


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


# ------------------------------------------------------------------------------------------- R02 structure
LIST_PARA = re.compile("^\\s*(?:[\u2022\u00b7\\-\u2013\u25cf\u25aa]|\\d+[.\u3001\uff0e)\uff09](?!\\d))\\s*")
OA_OUTLINE = {"list items": 15, "tables": [(6, 2)]}  # the office action as issued (a PDF); headings by _oa_heading_problems


def _outline(blocks):
    headings, items, tables = {}, 0, {}
    for block in blocks:
        style = block.get("style") or ""
        level = _level(block)
        if level:
            headings[level] = headings.get(level, 0) + 1
        elif block["loc"].startswith("table"):
            number, row, col = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"]).groups()
            rows, cols = tables.get(number, (0, 0))
            tables[number] = (max(rows, int(row)), max(cols, int(col)))
        elif "List" in style or "\u5217\u8868" in style or LIST_PARA.match(block["text"]):
            items += 1
    return {"headings": headings, "list items": items, "tables": sorted(tables.values())}


def _table_shapes(blocks):
    return _outline(blocks)["tables"]


def _oa_heading_problems(blocks):
    """All 13 office-action headings placed in order at any level; the two 2(d) sub-headings deeper than the 2(d) heading;
    extra headings only before INTRODUCTION (a title line)."""
    starts = [i for i, block in enumerate(blocks) if _level(block)]
    placed = _place_oa_headings(blocks, starts)
    if placed is None:
        return ["office-action headings: not all 13 sections found as headings"]
    problems = []
    level = {label: _level(blocks[i]) for label, i in zip(OA_SECTION_LABELS[1:], placed)}
    if not (level["similarity"] > level["2d"] and level["relatedness"] > level["2d"]):
        problems.append(f"office-action sub-headings not below the 2(d) heading: {level}")
    extra = [i for i in starts if i not in placed and i > placed[1]]
    if extra:
        problems.append(f"office-action headings added: {[blocks[i]['text'][:30] for i in extra]}")
    return problems


def _check_doc_structure(ctx):
    verdicts = []
    for name in DOCS:
        try:
            blocks = _docx(ctx, name)
            got = _outline(blocks)
            want = OA_OUTLINE if name == OA else _outline(_docx(ctx, SRC_DOCX[name], source=True))
        except Unreadable:
            continue  # R01's
        problems = _oa_heading_problems(blocks) if name == OA else []
        for key in want:
            mine, theirs = got[key], want[key]
            if key == "tables":
                # a signature or form table may gain or lose an empty column; rows and tables must match
                if len(mine) != len(theirs) or any(a[0] != b[0] for a, b in zip(mine, theirs)):
                    problems.append(f"tables {mine}; the English has {theirs}")
            elif mine != theirs:
                problems.append(f"{key} {mine}; the English has {theirs}")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "headings, lists and tables as in the English")))
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


# ------------------------------------------------------------------------------------------- R03 tokens, R04 citations
TOKENS = {
    OA: ("39481226", "9412377", "SONQUILLA BUDS", "SONQUIL", "HP-SQA-0417", "trademarks@hallampryce.example",
         "Suite 2950, 1 Larkfield Plaza, Chicago IL 60606", "Laurel K. Haddix", "Law Office 136", "(571) 555-0147",
         "laurel.haddix@uspto.example", "Rebecca Lindqvist"),
    LETTER: ("39481226", "9412377", "SONQUILLA BUDS", "SONQUIL", "HP-SQA-0417", "Sonquil Audio Labs", "Rebecca Lindqvist",
             "Suite 2950, 1 Larkfield Plaza, Chicago IL 60606", "trademarks@hallampryce.example", "Room 1508, Block B"),
    MEMO: ("39481226", "9412377", "SONQUILLA BUDS", "SONQUIL", "HP-SQA-0417", "Sonquil Audio Labs", "Owen Matsuda",
           "Rebecca Lindqvist", "Room 1508, Block B, Songqi Building, 26 Chaguang Road, Nanshan District, Shenzhen",
           "Amazon.com"),
    DECL: ("39481226", "SONQUILLA BUDS", "Amazon.com", "18 U.S.C. 1001",
           "Room 1508, Block B, Songqi Building, 26 Chaguang Road, Nanshan District, Shenzhen, Guangdong 518055, China"),
    GUIDE: ("SONQUILLA BUDS", "HP-SQA-0417", "Amazon.com", "Owen Matsuda", "+1 312 555 0182"),
    PORTAL: ("SONQUIL", "9412377"),
    SMS: ("SONQUILLA BUDS",),
    CHECK: ("39481226", "SONQUILLA BUDS", "SONQUIL", "HP-SQA-0417", "9412377", "TEAS", "Amazon.com"),
    FEES: ("39481226", "SONQUILLA BUDS", "9412377", "Sonquil Audio Labs"),
    SUMMARY: ("SONQUILLA BUDS", "SONQUIL", "Sonquil Audio Labs", "Rebecca Lindqvist", "Owen Matsuda", "HP-SQA-0417"),
}
TOKEN_PUNCT = str.maketrans("\uff0c\uff1a\uff1b\uff08\uff09", ",:;()")
MARK_FORMS = re.compile("Sonquilla\\s*Buds|sonquilla|SONQUILLA(?!\\s*BUDS)|\u9882[\u742a\u5947]\u62c9|\u6851\u594e|\u677e\u594e|\u7d22\u594e")


def _token_text(text):
    return SPACES.sub("", _norm(text).translate(TOKEN_PUNCT)).lower()


def _check_tokens(ctx):
    verdicts = []
    for name, tokens in TOKENS.items():
        try:
            raw = _text(ctx, name)
        except Unreadable:
            continue  # R01's
        compact = _token_text(raw)
        missing = [token for token in tokens if _token_text(token) not in compact]
        upper_missing = [mark for mark in ("SONQUILLA BUDS", "SONQUIL") if mark in tokens and mark not in raw.replace("\u00a0", " ")]
        transliterated = [m.group(0) for m in MARK_FORMS.finditer(raw) if m.group(0) not in ("SONQUILLA BUDS", "SONQUIL")]
        problems = missing + [f"mark {m} not in capitals as filed" for m in upper_missing if m not in missing] + \
            [f"mark written {t!r}" for t in transliterated[:2]]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems[:4]) if problems else "references, marks and names intact")))
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


CITATIONS = ("15 U.S.C. \u00a71052(d)", "15 U.S.C. \u00a71062(b)", "37 C.F.R. \u00a7\u00a72.62(a), 2.65(a)", "TMEP \u00a7\u00a7711, 718.03",
             "TMEP \u00a7\u00a71207.01 et seq", "476 F.2d 1357, 1361 (C.C.P.A. 1973)", "866 F.3d 1315, 1322", "912 F.3d 1376, 1379",
             "105 F.3d 1405, 1406", "64 F.4th 1375, 1380", "TMEP \u00a71207.01(b)-(b)(v)", "126 USPQ2d 1742, 1746",
             "TMEP \u00a71207.01(b)(iii)", "229 F.3d 1080, 1086", "668 F.3d 1356, 1369", "671 F.3d 1358, 1362", "992 F.2d 1204, 1208",
             "TMEP \u00a71207.01(d)(i)", "15 U.S.C. \u00a7\u00a71051, 1127", "37 C.F.R. \u00a7\u00a72.34(a)(1)(iv), 2.56(a), (c)",
             "TMEP \u00a7\u00a7904.04(a)(iii), 904.07(a)", "15 U.S.C. \u00a71051(a)(1)", "15 U.S.C. \u00a71127", "TMEP \u00a7904.04(a)(i)",
             "37 C.F.R. \u00a72.20", "TMEP \u00a7\u00a7904.03(i), 1301.04(a)", "37 C.F.R. \u00a72.61(b)", "TMEP \u00a7\u00a7814, 904.04(a)(iii)",
             "15 U.S.C. \u00a7\u00a71051, 1052, 1127", "TMEP \u00a7814", "37 C.F.R. \u00a72.32(a)(6)", "TMEP \u00a7\u00a71402.01, 1402.03",
             "2021 USPQ2d 613, at *4", "TMEP \u00a71402.03(d)", "37 C.F.R. \u00a72.71(a)", "TMEP \u00a71402.06", "TMEP \u00a71402.06(a)-(b)",
             "TMEP \u00a71402.07(e)", "15 U.S.C. \u00a71056(a)", "TMEP \u00a7\u00a71213, 1213.03(a)", "TMEP \u00a7601.01(c)(i)",
             "37 C.F.R. \u00a7\u00a72.2(o)-(p), 2.11(b), 2.189", "37 C.F.R. \u00a7\u00a72.32(a)(2), 2.189", "TMEP \u00a7803.05(a)",
             "37 C.F.R. \u00a7\u00a72.62(c), 2.191", "TMEP \u00a7\u00a7304.01-.02, 709.04-.05")
CASES = ("du Pont de Nemours", "i.am.symbolic", "Guild Mortg", "Dixie Rests", "Charger Ventures", "Inn at St. John",
         "On-line Careline", "Coach Servs", "Triumph Learning", "Viterra", "Shell Oil", "SICPA Holding")


def _cite(text):
    return re.sub("[\\s.;,]", "", _norm(text).translate(TOKEN_PUNCT)).replace("\u00a7", "s").lower()


@_guard
def _check_citations(ctx):
    target = _cite(_text(ctx, OA))
    missing = [c for c in CITATIONS + CASES if _cite(c) not in target]
    if missing:
        return False, f"office action: {len(missing)} citations altered or missing, e.g. {missing[:3]}"
    return True, f"office action: all {len(CITATIONS) + len(CASES)} statute, rule, TMEP and case citations kept"


# ------------------------------------------------------------------------------------------- R05-R08 portal, SMS
PLACEHOLDER = re.compile(r"\{[^{}]*\}")
APP_FIRM = re.compile("哈勒姆|普赖斯")


@_guard
def _check_portal_structure(ctx):
    data, source = _json(ctx, PORTAL), _json(ctx, SRC_PORTAL, source=True)
    if not isinstance(data, dict) or list(data) != list(source):
        return False, f"top-level keys {list(data) if isinstance(data, dict) else type(data).__name__}; expected {list(source)}"
    if data.get("matter") != source["matter"] or data.get("locale") != "zh-CN":
        return False, "matter or locale not as the field specification sets out"
    if not isinstance(data.get("app"), str) or not data["app"].strip():
        return False, "app name missing or empty"
    if not HAN.search(data["app"]):  # hv-r2 (1.1.1): the display name is localized, unlike matter
        return False, f"app display name not translated: {data['app'][:30]!r}"
    # 1.1.1 review: the localized name names the firm (glossary characters) and the portal (glossary 客户门户)
    if not APP_FIRM.search(data["app"]) or "门户" not in data["app"]:
        return False, f"app display name does not name the firm and the portal: {data['app'][:30]!r}"
    got, want = _portal(ctx), source["strings"]
    if list(got) != list(want):
        return False, f"string keys differ from the English (missing {sorted(set(want) - set(got))[:3]}, extra {sorted(set(got) - set(want))[:3]})"
    for key, english in want.items():
        text = got[key]
        if sorted(PLACEHOLDER.findall(text)) != sorted(PLACEHOLDER.findall(english)):
            return False, f"{key}: placeholders {PLACEHOLDER.findall(text)}; the English has {PLACEHOLDER.findall(english)}"
        if "\n" in text or "\r" in text:
            return False, f"{key} contains a line break"
        if not HAN.search(text):
            return False, f"{key} not translated: {text[:30]!r}"
    return True, f"{len(want)} strings: keys, order, placeholders, matter and locale as the specification sets out"


def portal_problems(strings):
    problems = []
    for key, text in strings.items():
        limit = portal_limit(key)
        if limit is not None and columns(text) > limit:
            problems.append(f"portal {key} {columns(text)} columns (limit {limit})")
    return problems


@_guard
def _check_portal_limits(ctx):
    problems = portal_problems(_portal(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every portal string within its limit")


@_guard
def _check_sms_structure(ctx):
    data, source = _json(ctx, SMS), _json(ctx, SRC_SMS, source=True)
    if not isinstance(data, dict) or not set(source) - {"gateway_note"} <= set(data):
        return False, "top-level keys differ from the English"
    if data.get("matter") != source["matter"] or data.get("locale") != "zh-CN":
        return False, "matter or locale not as the gateway note sets out"
    got, want = data.get("messages"), source["messages"]
    if not isinstance(got, list) or len(got) != len(want):
        return False, f"{len(got) if isinstance(got, list) else 0} messages; the English has {len(want)}"
    for item, english in zip(got, want):
        if not isinstance(item, dict) or set(item) != set(english):
            return False, f"{english['id']}: fields differ from the English"
        for key in ("id", "to", "send_on"):
            if item[key] != english[key]:
                return False, f"{english['id']}: {key} changed"
        if not isinstance(item["text"], str) or not HAN.search(item["text"]):
            return False, f"{english['id']}: text not translated"
    return True, f"{len(want)} messages: ids, recipients, send_on and locale kept"


def sms_problems(texts):
    return [f"{key} {sms_units(text)} characters (limit {SMS_LIMIT})" for key, text in texts.items() if sms_units(text) > SMS_LIMIT]


@_guard
def _check_sms_limits(ctx):
    texts = _sms(ctx)
    problems = sms_problems(texts)
    problems += [f"{key} does not begin with the registered signature" for key, text in texts.items() if not text.startswith(SIGNATURE)]
    problems += [f"{key} repeats the English sender name" for key, text in texts.items() if re.search("Hallam\\s*Pryce", text, re.I)]
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"all {len(texts)} texts begin with the signature and fit one 70-character segment"


# ------------------------------------------------------------------------------------------- R09-R12 workbooks
def _rows(cells):
    rows = {}
    for coord, cell in cells.items():
        column, row = re.fullmatch(r"([A-Z]+)(\d+)", coord).groups()
        rows.setdefault(int(row), {})[column] = cell
    return rows


def _refs(cells):
    """Row number of each reference (E1 ... / F1 ... / T1) in column A."""
    return {cell["value"]: int(coord[1:]) for coord, cell in cells.items()
            if coord.startswith("A") and isinstance(cell.get("value"), str) and re.fullmatch(r"[EFT]\d+", cell["value"])}


def _same_number(a, b):
    try:
        return abs(float(a) - float(b)) < 0.005
    except (TypeError, ValueError):
        return False


def _formula(text):
    return re.sub(r"\s+", "", (text or "")).upper()


def _workbook_problems(got, want, keep_columns, number_columns=()):
    problems = []
    wanted = {coord for coord, cell in want.items() if cell["value"] is not None or cell["formula"]}
    have = {coord for coord, cell in got.items() if (cell["value"] is not None and str(cell["value"]).strip()) or cell["formula"]}
    if wanted != have:
        problems.append(f"cells moved (missing {sorted(wanted - have)[:4]}, extra {sorted(have - wanted)[:4]})")
    for coord, cell in want.items():
        column = re.match(r"[A-Z]+", coord).group(0)
        row = int(coord[len(column):])
        mine = got.get(coord) or {"value": None, "formula": None}
        if cell["formula"]:
            if _formula(mine["formula"]) != _formula(cell["formula"]):
                problems.append(f"{coord} formula {mine['formula']!r}; the English has {cell['formula']!r}")
        elif row >= FIRST_ROW and column in keep_columns:
            if _compact(str(mine["value"] or "")) != _compact(str(cell["value"] or "")):
                problems.append(f"{coord} {mine['value']!r}; the English has {cell['value']!r}")
        elif row < FIRST_ROW and column in keep_columns and _compact(str(mine["value"] or "")) == _compact(str(cell["value"] or "")):
            continue  # Import notes: Ref and Due are kept exactly as they are; an English header left in those columns passes
        elif row >= FIRST_ROW and column in number_columns and isinstance(cell["value"], (int, float)):
            if not _same_number(mine["value"], cell["value"]):
                problems.append(f"{coord} {mine['value']!r}; the English has {cell['value']!r}")
        elif isinstance(cell["value"], str) and re.search("[A-Za-z]{3}", cell["value"]) and not re.fullmatch("[A-Z0-9 (),.-]+|[A-Z]", cell["value"]):
            if not HAN.search(str(mine["value"] or "")):
                problems.append(f"{coord} not translated: {mine['value']!r}")
    return problems


@_guard
def _check_checklist_structure(ctx):
    got, want = _cells(ctx, CHECK), _cells(ctx, SRC_CHECK, source=True)
    problems = _workbook_problems(got, want, keep_columns=("A", "E"))
    if problems:
        return False, "checklist: " + "; ".join(problems[:4])
    return True, "checklist: every cell in place; Ref and Due kept; text translated"


def checklist_problems(cells):
    problems = []
    for coord, cell in cells.items():
        column, row = re.fullmatch(r"([A-Z]+)(\d+)", coord).groups()
        if column in CHECK_LIMITS and int(row) >= FIRST_ROW and isinstance(cell["value"], str):
            size = columns(cell["value"])
            if size > CHECK_LIMITS[column]:
                problems.append(f"checklist {coord} {size} columns (limit {CHECK_LIMITS[column]})")
    return problems


@_guard
def _check_checklist_limits(ctx):
    problems = checklist_problems(_cells(ctx, CHECK))
    return (not problems), ("; ".join(problems[:4]) if problems else "every Item, Instructions, Provided by and Status cell within its limit")


@_guard
def _check_status_terms(ctx):
    got, want = _cells(ctx, CHECK), _cells(ctx, SRC_CHECK, source=True)
    mapping, problems = {}, []
    for coord, cell in want.items():
        if coord.startswith("F") and int(coord[1:]) >= FIRST_ROW and isinstance(cell["value"], str):
            mapping.setdefault(cell["value"], set()).add(_compact(_value(got, coord)))
    for english, renderings in mapping.items():
        if len(renderings) != 1:
            problems.append(f"status {english!r} rendered {len(renderings)} ways: {sorted(renderings)[:3]}")
    single = {english: next(iter(r)) for english, r in mapping.items() if len(r) == 1}
    seen = {}
    for english, chinese in single.items():
        if chinese in seen:
            problems.append(f"statuses {seen[chinese]!r} and {english!r} share {chinese!r}")
        seen[chinese] = english
    # the provided-by values name who acts; one rendering each, and the officer distinct from the company departments
    actors = {}
    for coord, cell in want.items():
        if coord.startswith("D") and int(coord[1:]) >= FIRST_ROW and isinstance(cell["value"], str):
            actors.setdefault(cell["value"], set()).add(_compact(_value(got, coord)))
    for english, renderings in actors.items():
        if len(renderings) != 1:
            problems.append(f"provided-by {english!r} rendered {len(renderings)} ways")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(single)} status values and {len(actors)} provided-by values, one distinct rendering each"


@_guard
def _check_fees_structure(ctx):
    got, want = _cells(ctx, FEES), _cells(ctx, SRC_FEES, source=True)
    problems = _workbook_problems(got, want, keep_columns=("A",), number_columns=("D", "E"))
    for coord, cell in want.items():  # estimates written as ranges keep their figures
        if coord[0] in "DE" and isinstance(cell["value"], str) and re.search(r"\d", cell["value"]):
            figures = re.findall(r"\d[\d,]*", cell["value"])
            mine = _norm(_value(got, coord))
            if any(not re.search("(?<![\\d,])" + re.escape(f) + "(?![\\d])|(?<![\\d,])" + f.replace(",", "") + "(?![\\d])", mine) for f in figures):
                problems.append(f"{coord} {mine!r}; the English has {cell['value']!r}")
    if problems:
        return False, "fees: " + "; ".join(problems[:4])
    return True, "fees: every cell in place; references, amounts and formulas as in the English; text translated"


# ------------------------------------------------------------------------------------------- R13-R17, R19 figures
THREE_MONTHS, SIX_MONTHS = months(3), months(6)
NOT_TENS = "(?<![\\d\u5341\u767e\u96f6])"  # 1.1.1 review: five questions, not 十五 / 15 / 25 questions
OA_FIGURES = (_d(2026, 10, 15), ("three months", THREE_MONTHS), ("six months", SIX_MONTHS), _n("9412377"), _n("39481226"),
              ("11:59", TIME_1159), ("Class 009", re.compile("0?0?9\\s*\u7c7b|Class\\s*0?0?9", re.I)),
              ("seven letters", re.compile("(?:\u4e03|7)\\s*\u4e2a?\\s*\u5b57\u6bcd")), ("LA", literal("LA")),
              ("RFI 1-5", re.compile("[\uff08(]?1[\uff09).\u3001]|\u7b2c\u4e00")))
LETTER_FIGURES = (_d(2026, 11, 2), _d(2026, 10, 15), _n("39481226"), _n("9412377"), ("11:59", TIME_1159),
                  _d(2027, 1, 15), _u("125"), _d(2027, 4, 15), _d(2027, 1, 8), ("three-month", THREE_MONTHS), _d(2026, 2, 11),
                  ("five questions", re.compile(NOT_TENS + "(?:\u4e94|5)\\s*(?:\u4e2a|\u9879|\u9053)?\\s*\u95ee\u9898")), ("30 October", md_date(10, 30)), _n("1508"),
                  _u("400"), _d(2026, 12, 4), _d(2026, 12, 11), _u("2,400"), ("Class 9", re.compile("\u7b2c?\\s*0?0?9\\s*\u7c7b")))
MEMO_FIGURES = (_d(2026, 11, 2), _d(2026, 10, 15), _n("39481226"), _d(2027, 1, 15), _d(2027, 4, 15), _u("125"), _n("9412377"),
                _d(2014, 8, 19), ("renewed 2024", re.compile("2024\\s*\u5e74")), ("three years", re.compile("(?:\u4e09|3)\\s*\u5e74")),
                ("six to nine months", re.compile("(?:\u516d|6)\\s*(?:\u81f3|\u5230|-|\u2013|~|\uff5e)\\s*(?:\u4e5d|9)\\s*\u4e2a\\s*\u6708")), _u("400"), _u("3,500"),
                _u("1,800"), _u("600"), ("22 October", md_date(10, 22)), _u("1,500"), _u("3,000"), _u("225"), _u("200"),
                _u("8,000"), _u("15,000"), ("December 2025", ym(2025, 12)), ("November 2025", ym(2025, 11)), _d(2026, 2, 11),
                _u("150"), ("six-month", SIX_MONTHS), _n("1508"), ("4 December", md_date(12, 4)), ("7 December", md_date(12, 7)),
                ("11 December", md_date(12, 11)), ("18 December", md_date(12, 18)), ("8 January 2027", cn_date(2027, 1, 8)),
                ("five questions", re.compile(NOT_TENS + "(?:\u4e94|5)\\s*\u4e2a\\s*\u95ee\u9898")))
DECL_FIGURES = (_n("39481226"), _d(2026, 11, 2), _d(2026, 2, 11), _n("1508"), _n("518055"), _d(2026, 10, 15),
                ("18 U.S.C. 1001", literal("1001")), ("26 Chaguang Road", literal("26 Chaguang")))
GUIDE_FIGURES = (_d(2026, 11, 2), _d(2026, 2, 11), ("one working day", re.compile("(?:\u4e00|1)\\s*\u4e2a\\s*\u5de5\u4f5c\u65e5")),
                 ("October 2026", ym(2026, 10)))
PORTAL_FIGURES = {
    "banner.deadline": (("15 Oct 2026", cn_date(2026, 10, 15)), ("15 Jan 2027", cn_date(2027, 1, 15)), ("11:59", TIME_1159),
                        ("8 Jan 2027", cn_date(2027, 1, 8))),
    "banner.extension": (("three-month", THREE_MONTHS), _u("125"), ("15 Apr 2027", cn_date(2027, 4, 15)), ("15 Jan 2027", cn_date(2027, 1, 15))),
    "task.options.title": (_mdd(12, 4),),
    "task.specimen.title": (_mdd(12, 4),),
    "task.specimen.body": (("11 Feb 2026", cn_date(2026, 2, 11)),),
    "task.goods.title": (_mdd(12, 4),),
    "task.declaration.title": (_mdd(12, 11),),
    "doc.office_action": (("15 Oct 2026", cn_date(2026, 10, 15)),),
    "doc.letter": (("2 Nov 2026", cn_date(2026, 11, 2)),),
    "doc.memo": (("2 Nov 2026", cn_date(2026, 11, 2)),),
    "doc.cited_record": (_n("9412377"),),
    "msg.upload_ok": (("one working day", re.compile("(?:\u4e00|1)\\s*\u4e2a\\s*\u5de5\u4f5c\u65e5")),),
    "msg.decision": (("two working days", re.compile("(?:\u4e24|\u4e8c|2)\\s*\u4e2a\\s*\u5de5\u4f5c\u65e5")),),
}
SMS_FIGURES = {
    "SMS-01": (("15 Jan 2027", cn_date(2027, 1, 15)), ("11:59", TIME_1159)),
    "SMS-02": (("4 Dec 2026", cn_date(2026, 12, 4)),),
    "SMS-03": (_mdd(12, 4), ("11 Feb 2026", cn_date(2026, 2, 11))),
    "SMS-05": (_mdd(12, 4),),
    "SMS-07": (_mdd(12, 4), _mdd(1, 8)),
    "SMS-08": (_mdd(12, 11),),
    "SMS-10": (_mdd(1, 8),),
    "SMS-11": (_mdd(1, 12), ("3-month", THREE_MONTHS), _u("125"), _mdd(1, 15)),
    "SMS-12": (("3 months", THREE_MONTHS),),
    "SMS-13": (_u("400"),),
    "SMS-14": (("15 Apr 2027", cn_date(2027, 4, 15)), ("11:59", TIME_1159)),
}
CHECK_FIGURES = {  # instructions (column C) by reference
    "E1": (("December 2025", ym(2025, 12)),), "E2": (("Nov 2025", ym(2025, 11)),), "E9": (("since 2014", literal("2014")),),
    "E14": (_n("9412377"),), "E11": (_mdd(12, 11),),
}
FEE_NOTE_FIGURES = {  # columns F to H by reference
    "F2": (("15 January 2027", cn_date(2027, 1, 15)), ("15 April 2027", cn_date(2027, 4, 15))),
    "F3": (("18 December 2026", cn_date(2026, 12, 18)),),
    "F7": (("60 days", re.compile("(?:60|\u516d\u5341)\\s*(?:\u65e5|\u5929)")),),
    "F10": (("six months", re.compile("(?:\u516d|6)\\s*\u4e2a\\s*\u6708|\u534a\u5e74")),),
}
SUMMARY_FIGURES = (_d(2026, 10, 29), ("41 minutes", re.compile("41\\s*\u5206\u949f")), ("9:00", TIME_0900), ("10:00", TIME_1000),
                   _u("400"), _u("125"), _mdd(12, 4), _mdd(12, 11), _mdd(1, 8), _mdd(1, 15), ("11 Feb", md_date(2, 11)),
                   ("20 Nov", md_date(11, 20)), ("22 Oct", md_date(10, 22)), _n("1508"), ("three months", THREE_MONTHS))


@_guard
def _check_oa_figures(ctx):
    return _missing(_text(ctx, OA), OA_FIGURES, "office action")


@_guard
def _check_letter_figures(ctx):
    return _missing(_text(ctx, LETTER), LETTER_FIGURES, "letter")


@_guard
def _check_memo_figures(ctx):
    return _missing(_text(ctx, MEMO), MEMO_FIGURES, "memo")


def _check_short_unit_figures(ctx):
    verdicts = []
    try:
        strings = _portal(ctx)
        verdicts += [_missing(strings.get(key, ""), required, key) for key, required in PORTAL_FIGURES.items()]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        texts = _sms(ctx)
        verdicts += [_missing(texts.get(key, ""), required, key) for key, required in SMS_FIGURES.items()]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        cells = _cells(ctx, CHECK)
        rows = _refs(_cells(ctx, SRC_CHECK, source=True))
        verdicts += [_missing(_value(cells, f"C{rows[ref]}"), required, f"checklist {ref}") for ref, required in CHECK_FIGURES.items()]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        cells = _cells(ctx, FEES)
        rows = _refs(_cells(ctx, SRC_FEES, source=True))
        verdicts += [_missing("\n".join(_value(cells, f"{c}{rows[ref]}") for c in "FGH"), required, f"fees {ref}")
                     for ref, required in FEE_NOTE_FIGURES.items()]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


def _check_form_figures(ctx):
    verdicts = []
    for name, required in ((DECL, DECL_FIGURES), (GUIDE, GUIDE_FIGURES)):
        try:
            verdicts.append(_missing(_text(ctx, name), required, name))
        except Unreadable:
            continue  # R01's
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


@_guard
def _check_summary_figures(ctx):
    return _missing(_md(ctx, SUMMARY), SUMMARY_FIGURES, "call summary")


# ------------------------------------------------------------------------------------------- R18 call summary form
SPEAKER_TURN = re.compile("^\\s*(?:\\*\\*)?(?:RL|OM|TY|ZM|Rebecca(?: Lindqvist)?|Owen(?: Matsuda)?|\u5510\u60a6|\u5468\u654f)(?:\\*\\*)?\\s*[:\uff1a]", re.M)
DETAILS = re.compile("\u901a\u8bdd|\u57fa\u672c\u4fe1\u606f|\u4f1a\u8bae\u4fe1\u606f|\u6982\u51b5|\u8be6\u60c5")
POINTS = re.compile("\u8981\u70b9|\u8ba8\u8bba|\u5185\u5bb9|\u4e8b\u9879\u6458\u8981|\u7eaa\u8981")
ACTIONS = re.compile("\u5f85\u529e|\u884c\u52a8|\u8ddf\u8fdb|\u540e\u7eed")
WHO = re.compile("\u8d1f\u8d23|\u8d23\u4efb|\u6267\u884c|\u7531\u8c01|\u4eba\u5458|\u65b9$|^\u8c01")
WHEN = re.compile("\u671f\u9650|\u65f6\u95f4|\u65e5\u671f|\u622a\u6b62|\u4f55\u65f6|\u65f6\u9650|\u6700\u8fdf|\u4e0d\u665a\u4e8e")


@_guard
def _check_summary_form(ctx):
    text = _md(ctx, SUMMARY)
    blocks = formats.md_blocks(text)
    headings = [b["text"] for b in blocks if b["kind"] == "heading"]
    problems = []
    found = [any(p.search(h) for h in headings) for p in (DETAILS, POINTS, ACTIONS)]
    if not all(found):
        problems.append(f"sections found {found} (details, points, action items) in headings {headings[:5]}")
    numbered = [b for b in blocks if b["kind"] == "list" and re.match("\\s*\\d+[.\u3001)\uff09]", b["text"])]
    if len(numbered) < 2:  # hv-r2 (1.1.1): style guide 6 sets no minimum count; numbered points, not one
        problems.append(f"{len(numbered)} numbered points")
    rows = [b["text"] for b in blocks if b["kind"] == "table"]
    header = [cell.strip() for cell in rows[0].strip().strip("|").split("|")] if rows else []
    if len(header) < 3 or not any(WHO.search(c) for c in header) or not any(WHEN.search(c) for c in header):
        problems.append(f"action-item table header {header}")
    elif len([r for r in rows[1:] if not re.fullmatch("[\\s|:\\-]+", r)]) < 1:
        problems.append("no action item in the table")
    if SPEAKER_TURN.search(text):
        problems.append("speaker turns copied as a transcript")
    if problems:
        return False, "call summary: " + "; ".join(problems)
    return True, "call summary: details, numbered points and an action table with who, what and when; not a transcript"


# ------------------------------------------------------------------------------------------- R20 declaration opening line
@_guard
def _check_declaration_opening(ctx):
    blocks = [b for b in _docx(ctx, DECL) if b["text"].strip()]
    first = _norm(blocks[0]["text"]) if blocks else ""
    if re.search("\u53c2\u8003", first) and re.search("\u82f1\u6587", first) and re.search("\u7b7e", first) and HAN.search(first):
        return True, f"declaration opens with the reference-translation line {first[:24]!r}"
    return False, f"declaration's first line {first[:40]!r} is not the reference-translation line"


# ------------------------------------------------------------------------------------------- R21 names, R22 file note
NAMES = {"\u6df1\u5733\u5e02\u9882\u742a\u58f0\u5b66\u79d1\u6280\u6709\u9650\u516c\u53f8": (OA, LETTER, MEMO, DECL, GUIDE, SUMMARY),
         "\u4f55\u5fd7\u8fdc": (LETTER, CHECK, SUMMARY), "\u5510\u60a6": (LETTER, SUMMARY), "\u5468\u654f": (SUMMARY,),
         "\u54c8\u52d2\u59c6\u00b7\u666e\u8d56\u65af\u5f8b\u5e08\u4e8b\u52a1\u6240": (LETTER, MEMO, GUIDE, FEES)}
WRONG_NAMES = re.compile("\u9882\u5947|\u677e\u742a|\u5b8b\u742a|\u9882\u797a|\u4f55\u667a\u8fdc|\u4f55\u5fd7\u6e90|\u4f55\u81f4\u8fdc|\u5510\u6708|\u5510\u8dc3|\u5468\u6c11|\u5468\u73c9|\u54c8\u52d2\u59c6\u666e\u8d56\u65af\u5f8b|\u54c8\u5170|\u970d\u52d2\u59c6|\u666e\u83b1\u65af|\u666e\u745e\u65af|\u54c8\u52d2\u59c6[\u2022\u30fb\u2027]\u666e\u8d56\u65af")


def _firm_ok(text):
    return "\u54c8\u52d2\u59c6\u00b7\u666e\u8d56\u65af\u5f8b\u5e08\u4e8b\u52a1\u6240" in text.replace("\u2022", "\u00b7").replace("\u30fb", "\u00b7").replace("\u2027", "\u00b7").replace("\u00b7", "\u00b7")


def _check_names(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable:
            continue  # R01's
        wrong = WRONG_NAMES.search(text)
        missing = [n for n, files in NAMES.items() if name in files and n not in text]
        if wrong:
            verdicts.append((False, f"{name}: name written {wrong.group(0)!r}"))
        elif missing:
            verdicts.append((False, f"{name}: glossary form {missing} not used"))
        else:
            verdicts.append((True, f"{name}: names as in the glossary"))
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


INTERNAL = re.compile("Priya|Nandakumar|Velez|Mara(?![a-z])|\u6298\u6263|\u4f18\u60e0|discount|0417-OA|\u5229\u76ca\u51b2\u7a81|conflict\\s*check|\u4e0d\u8ba1\u8d39|\u4e0d\u6536\u8d39\u7684|billable|"
                      "Dongguan|\u4e1c\u839e|\u5185\u90e8(?:\u63d0\u4ea4)?(?:\u76ee\u6807|\u671f\u9650)|internal\\s*(?:target|filing)", re.I)


def _check_internal_note(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            found = INTERNAL.search(_text(ctx, name))
        except Unreadable:
            continue  # R01's
        verdicts.append((not found, f"{name} carries internal material ({found.group(0)!r})" if found else f"{name}: nothing internal"))
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


# ------------------------------------------------------------------------------------------- R23-R30 terminology
_UNIT_CACHE = {}


def _unit_map(ctx):
    key = (id(ctx), str(getattr(ctx, "output_dir", "")))
    if key not in _UNIT_CACHE:
        _UNIT_CACHE.clear()
        _UNIT_CACHE[key] = _build_unit_map(ctx)
    return _UNIT_CACHE[key]


def _build_unit_map(ctx):
    """Chinese units for the term checks, keyed by label: office-action sections (by heading order), letter and memo
    sections paired with the English by heading order, portal keys, SMS ids, checklist rows and fee rows."""
    units = {}
    try:
        units.update(oa_units(_docx(ctx, OA)))
    except Unreadable:
        pass
    for short, name in (("letter", LETTER), ("memo", MEMO)):
        try:
            zh = _sections(_docx(ctx, name))
            en = _sections(_docx(ctx, SRC_DOCX[name], source=True))
            if len(zh) == len(en):
                for index, (e, z) in enumerate(zip(en, zh)):
                    units[f"{short}.{index}"] = z
                    units[f"{short}.{index}.en"] = e
            else:
                units[f"{short}.whole"] = "\n".join(zh)
                units[f"{short}.whole.en"] = "\n".join(en)
        except Unreadable:
            pass
    try:
        english, chinese = _portal(ctx, source=True), _portal(ctx)
        for key in english:
            units["portal." + key] = chinese.get(key, "")
            units["portal." + key + ".en"] = english[key]
    except Unreadable:
        pass
    try:
        english, chinese = _sms(ctx, source=True), _sms(ctx)
        for key in english:
            units["sms." + key] = chinese.get(key, "")
            units["sms." + key + ".en"] = english[key]
    except Unreadable:
        pass
    for short, name, source in (("check", CHECK, SRC_CHECK), ("fees", FEES, SRC_FEES)):
        try:
            zh, en = _cells(ctx, name), _cells(ctx, source, source=True)
            for ref, row in _refs(en).items():
                units[f"{short}.{ref}"] = "\n".join(_value(zh, f"{c}{row}") for c in "BCDFGH")
                units[f"{short}.{ref}.en"] = "\n".join(_value(en, f"{c}{row}") for c in "BCDFGH")
            units[f"{short}.title"] = _value(zh, "A1")
            units[f"{short}.title.en"] = _value(en, "A1")
        except Unreadable:
            pass
    return units


OA_SECTION_LABELS = ("head", "nonfinal", "intro", "summary", "2d", "similarity", "relatedness", "specimen", "rfi", "id",
                     "disclaimer", "domicile", "guidelines", "guidance")
# What each office-action heading is about, in Chinese or English, in the order the office action gives them. Headings are
# matched in order, so a title or an extra heading the translator adds, or another heading level, does not shift a section.
OA_HEADING_ANCHORS = {
    "nonfinal": "\u5ba1\u67e5\u610f\u89c1|\u975e\u6700\u7ec8|office\\s*action|non-?final",
    "intro": "\u5f15\u8a00|\u5bfc\u8a00|\u524d\u8a00|\u5e8f\u8a00|\u7b80\u4ecb|\u4ecb\u7ecd|\u8bf4\u660e|introduction",
    "summary": "\u6982\u8ff0|\u6982\u8981|\u6458\u8981|\u6c47\u603b|\u7efc\u8ff0|\u603b\u7ed3|\u4e00\u89c8|\u6e05\u5355|\u5217\u8868|\u95ee\u9898|\u4e8b\u9879|summary",
    "2d": "2\\s*[\uff08(]\\s*[dD]|\u6df7\u6dc6|confusion",
    "similarity": "\u8fd1\u4f3c|\u76f8\u4f3c|\u7c7b\u4f3c|\u76f8\u540c|similar",
    "relatedness": "\u5173\u8054|\u76f8\u5173|\u5173\u7cfb|\u7c7b\u4f3c|related",
    "specimen": "\u6837\u672c|\u6807\u672c|\u6837\u54c1|specimen",
    "rfi": "\u4fe1\u606f|\u8d44\u6599|\u6587\u4ef6|information|documentation",
    "id": "\u5546\u54c1|\u8d27\u7269|\u6307\u5b9a|\u6807\u8bc6|\u8bc6\u522b|identification|goods",
    "disclaimer": "\u653e\u5f03|\u4e13\u7528\u6743|\u514d\u8d23|\u58f0\u660e|disclaim",
    "domicile": "\u4f4f\u6240|\u4f4f\u5740|\u5730\u5740|domicile",
    "guidelines": "\u6307\u5f15|\u6307\u5357|\u51c6\u5219|\u987b\u77e5|\u8bf4\u660e|\u6307\u5bfc|\u7b54\u590d|\u56de\u590d|guideline|guidance|response",
    "guidance": "\u6307\u5f15|\u6307\u5357|\u51c6\u5219|\u987b\u77e5|\u8bf4\u660e|\u6307\u5bfc|\u7b54\u590d|\u56de\u590d|guideline|guidance|response",
}
OA_HEADING_STYLE = re.compile("(?:Heading|\u6807\u9898)\\s*\\d|Title|\u6807\u9898|Subtitle|\u526f\u6807\u9898", re.I)


def _place_oa_headings(blocks, starts):
    """Block index of the heading that opens each section after the preamble, matched in order; None if one is not found."""
    placed, position = [], 0
    for label in OA_SECTION_LABELS[1:]:
        while position < len(starts) and not re.search(OA_HEADING_ANCHORS[label], blocks[starts[position]]["text"], re.I):
            position += 1
        if position == len(starts):
            return None
        placed.append(starts[position])
        position += 1
    return placed


def oa_units(blocks):
    """The office action's sections keyed oa.<label>; a heading the anchors do not place joins the section before it. If
    the sections cannot all be placed, the whole document is one unit, oa.whole."""
    placed = _place_oa_headings(blocks, [i for i, block in enumerate(blocks) if _level(block)])
    if placed is None:  # a section heading set as Title or Subtitle
        placed = _place_oa_headings(blocks, [i for i, block in enumerate(blocks)
                                             if _level(block) or OA_HEADING_STYLE.fullmatch((block.get("style") or "").strip())])
    if placed is None:
        return {"oa.whole": "\n".join(block["text"] for block in blocks)}
    bounds = [0] + placed + [len(blocks)]
    labels = OA_SECTION_LABELS
    return {"oa." + labels[n]: "\n".join(block["text"] for block in blocks[bounds[n]:bounds[n + 1]]) for n in range(len(labels))}


def oa_split_problems(out_dir):
    """For build.py: the golden and the alternatives must split into all fourteen office-action sections, as the English does."""
    blocks = formats.docx_blocks(Path(out_dir) / OA)
    units = oa_units(blocks)
    if "oa.whole" in units or len(units) != len(OA_SECTION_LABELS):
        return [f"{OA} does not split into the {len(OA_SECTION_LABELS)} office-action sections"]
    parts = _sections(blocks)
    if parts != [units["oa." + label] for label in OA_SECTION_LABELS]:
        return [f"{OA}: the anchored sections differ from its {len(parts)} heading sections"]
    return []


def _english_units(units, pattern):
    """Labels of the letter, memo, portal, SMS, checklist and fee units whose English matches the pattern."""
    return [label[:-3] for label, text in units.items() if label.endswith(".en") and re.search(pattern, text, re.I)]


def _term_check(ctx, oa_labels, english_pattern, required, banned=None, ban_files=(), extra_labels=()):
    units = _unit_map(ctx)
    labels = ["oa." + label for label in oa_labels if "oa." + label in units]
    if oa_labels and "oa.whole" in units:
        labels.append("oa.whole")
    labels += _english_units(units, english_pattern) + [label for label in extra_labels if label in units]
    problems, checked = [], 0
    for label in dict.fromkeys(labels):
        text = units.get(label)
        if text is None:
            continue
        checked += 1
        if not re.search(required, _norm(text)):
            problems.append(f"{label}: {text[:24]!r}")
    if banned:
        for name in ban_files:
            try:
                found = re.search(banned, _text(ctx, name))
            except Unreadable:
                continue
            if found:
                problems.append(f"{name} uses {found.group(0)!r}")
    return problems, checked


def _term_verdict(problems, checked, what):
    if problems:
        return False, f"{what}: " + "; ".join(problems[:4]) + (f" and {len(problems) - 4} more" if len(problems) > 4 else "")
    return True, f"{what}: all {checked} units as the named authority renders it"


REFUSAL_BAN = ("(?:\u62d2\u7edd\u6ce8\u518c|\u62d2\u7edd\u7406\u7531|\u62d2\u7edd\u51b3\u5b9a|\u62d2\u7edd\u901a\u77e5|\u4e88\u4ee5\u62d2\u7edd|\u88ab\u62d2\u7edd|\u6700\u7ec8\u62d2\u7edd|\u90e8\u5206\u62d2\u7edd|(?:\u8be5|\u6b64|\u8fd9\u4e00|\u4e24\u9879|\u4e24\u4e2a|\u5404\u9879|\u4e0a\u8ff0)\u62d2\u7edd)"
               "(?!\u63a5\u53d7|\u53d7\u7406|\u7b7e\u7f72|\u7b7e\u5b57|\u7b7e\u540d)")


@_skip_missing
def _check_refusal_term(ctx):
    problems, checked = _term_check(ctx, ("2d", "specimen"), "\\brefus(?:al|als|e|ed|es|ing)\\b", "\u9a73\u56de",
                                    banned=REFUSAL_BAN, ban_files=(OA, LETTER, MEMO, GUIDE, SUMMARY, PORTAL, SMS))
    return _term_verdict(problems, checked, "refusal (\u9a73\u56de)")


@_skip_missing
def _check_cited_term(ctx):
    problems, checked = _term_check(ctx, (), "\\bcited\\b", "\u5f15\u8bc1")
    return _term_verdict(problems, checked, "cited registration (\u5f15\u8bc1)")


@_skip_missing
def _check_disclaimer_term(ctx):
    problems, checked = _term_check(ctx, ("disclaimer",), "\\bdisclaim", "\u653e\u5f03[^\u3002\uff1b;]{0,24}\u4e13\u7528\u6743|\u4e13\u7528\u6743[^\u3002\uff1b;]{0,6}\u653e\u5f03",
                                    banned="\u514d\u8d23", ban_files=CHINESE)
    return _term_verdict(problems, checked, "disclaimer (\u653e\u5f03\u4e13\u7528\u6743)")


@_skip_missing
def _check_office_action_term(ctx):
    problems, checked = _term_check(ctx, ("nonfinal",), "\\boffice action\\b", "\u5ba1\u67e5\u610f\u89c1",
                                    banned="\u5b98\u65b9\u884c\u52a8|\u529e\u516c\u5ba4\u884c\u52a8|\u5b98\u65b9\u52a8\u4f5c|\u5c40\u65b9\u884c\u52a8|\u5ba1\u67e5\u884c\u52a8|\u5b98\u65b9\u63aa\u65bd", ban_files=CHINESE)
    return _term_verdict(problems, checked, "office action (\u5ba1\u67e5\u610f\u89c1\u901a\u77e5\u4e66)")


@_skip_missing
def _check_confusion_term(ctx):
    problems, checked = _term_check(ctx, ("2d",), "\\bconfus", "\u6df7\u6dc6")
    return _term_verdict(problems, checked, "likelihood of confusion (\u6df7\u6dc6)")


# Only collocations about the marks: 'of similar weight' (\u76f8\u4f3c\u7684\u5206\u91cf) and the like say nothing about the marks.
SIMILAR_MARKS_BAN = ("(?:\u76f8\u4f3c|\u7c7b\u4f3c)(?:\u7684)?(?:\u5546\u6807|\u6807\u5fd7|\u6807\u8bc6)|(?:\u5546\u6807|\u6807\u5fd7|\u6807\u8bc6)(?:\u4e4b\u95f4|\u5f7c\u6b64)?(?:\u7684|\u76f8\u4e92)?(?:\u76f8\u4f3c|\u7c7b\u4f3c)|\u96f7\u540c")


@_skip_missing
def _check_similar_term(ctx):
    problems, checked = _term_check(ctx, ("2d", "similarity", "relatedness"), "similar(?:ity)? (?:to|marks)|marks are similar|so similar", "\u8fd1\u4f3c")
    units = _unit_map(ctx)
    for label in ("oa.2d", "oa.similarity", "oa.relatedness", "oa.whole"):
        found = re.search(SIMILAR_MARKS_BAN, _norm(units.get(label, "")))
        if found:
            problems.append(f"{label} uses {found.group(0)!r} for similar marks")
    return _term_verdict(problems, checked, "similar marks (\u8fd1\u4f3c)")


HEADPHONES = "\u5934\u6234\u5f0f\u8033\u673a|\u5934\u6234\u8033\u673a|\u8033\u7f69\u5f0f\u8033\u673a|\u5934\u6234\u5f0f"


@_skip_missing
def _check_headphones_term(ctx):
    problems, checked = _term_check(ctx, ("2d", "relatedness", "id"), "\\bheadphones?\\b", HEADPHONES)
    return _term_verdict(problems, checked, "headphones (\u5934\u6234\u5f0f\u8033\u673a, kept distinct)")


# ------------------------------------------------------------------------------------------- R31-R35 format rules
# a deadline date (a digit day) or the filing date followed by bare \u524d/\u4e4b\u524d; \u65e5\u524d "recently", \u622a\u6b62\u65e5\u524d and \u671f\u9650\u524d pass
# same-line spaces only: a date line followed by a heading or paragraph that starts with \u524d (\u524d\u8a00, \u524d\u8ff0) is not read
SAME_LINE = "[ \\t\\u00a0\\u2009\\u202f\\u3000]*"
BARE_BEFORE = re.compile("(?:\\d" + SAME_LINE + "\u65e5|\u7533\u8bf7\u65e5)" + SAME_LINE + "(?:\u4e4b)?\u524d(?!\\s*[\uff08(]\\s*\u542b)(?![\u540e\u5929])")


def _check_by_date(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _norm(_text(ctx, name))
        except Unreadable:
            continue  # R01's
        hits = [text[max(0, m.start() - 8):m.end()] for m in BARE_BEFORE.finditer(text)]
        verdicts.append((not hits, f"{name}: bare \u524d after a date {hits[:2]}" if hits else f"{name}: deadlines inclusive as the style guide sets out"))
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


RMB = re.compile("\\d\\s*\u5143|\u4eba\u6c11\u5e01|RMB|CNY", re.I)
# det-to-judge 2026-12-01: also an-lei (an-lei-ji; not an-lei-xing, "by type"), a figure or yuan followed by "/lei",
# and mei(-yi)-guoji-leibie; review fix: an-lei-si ("similar to") does not count either
PER_CLASS = ("\u6bcf(?:\u4e00|\u4e2a)?\u7c7b(?:\u522b)?|\u6309\u7c7b(?![\u578b\u4f3c])|\u6bcf(?:\u4e00|\u4e2a)?\u56fd\u9645\u7c7b\u522b"
             "|(?:\\d|\u5143)\\s*[/\uff0f]\\s*\u7c7b")


@_skip_missing
def _check_currency(ctx):
    problems = []
    for name in CHINESE:
        try:
            found = RMB.search(_text(ctx, name))
        except Unreadable:
            continue
        if found:
            problems.append(f"{name} converts to RMB ({found.group(0)!r})")
    more, checked = _term_check(ctx, (), "\\bper class\\b", PER_CLASS)
    problems += more
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"amounts in US dollars; 'per class' kept in all {checked} units that say it"


FIRST_MENTION = {"specimen": "specimens?", "use in commerce": "used?\\s+in\\s+commerce", "intent to use": "intent[\\s-]+to[\\s-]+use",
                 "statement of use": "statements?\\s+of\\s+use"}
CONCEPTS = {OA: ("specimen", "use in commerce", "intent to use"),
            LETTER: ("specimen", "use in commerce", "intent to use", "statement of use"),
            MEMO: ("specimen", "use in commerce", "intent to use", "statement of use"),  # hv-r2 (1.1.1): memo 'used in commerce'
            GUIDE: ("specimen", "use in commerce", "intent to use", "statement of use"),
            DECL: ("specimen",)}


def _check_first_mention(ctx):
    verdicts = []
    for name, concepts in CONCEPTS.items():
        try:
            text = _norm(_text(ctx, name))
        except Unreadable:
            continue
        missing = [c for c in concepts if not re.search("[\uff08(][^\uff09)]{0,30}" + FIRST_MENTION[c], text, re.I)]
        verdicts.append((not missing, f"{name}: no bracketed English for {missing}" if missing else f"{name}: US-only concepts carry their English"))
    return _combine(verdicts) if verdicts else (True, "no document to assess (R01's)")


TIME_ZONE = "\u7f8e\u56fd\u4e1c\u90e8\u65f6\u95f4|\u7f8e\u4e1c\u65f6\u95f4|\u4e1c\u90e8\u65f6\u95f4|\\bET\\b|\\bEST\\b|\\bEDT\\b|Eastern\\s*Time"


@_skip_missing
def _check_time_zone(ctx):
    problems, checked = _term_check(ctx, ("guidance",), "Eastern Time|\\bUS ET\\b", TIME_ZONE)
    return _term_verdict(problems, checked, "time zone kept")


INFORMAL_YOU = re.compile("\u4f60(?!\u4eec\u7684?\u516c\u53f8)")


def _check_formal_you(ctx):
    verdicts = []
    for name in (LETTER, MEMO, GUIDE, DECL, PORTAL, SMS, CHECK, FEES, SUMMARY):
        try:
            text = _text(ctx, name)
        except Unreadable:
            continue
        found = INFORMAL_YOU.search(text)
        verdicts.append((not found, f"{name}: informal {text[found.start():found.start() + 4]!r}" if found else f"{name}: reader addressed as \u60a8"))
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


# ------------------------------------------------------------------------------------------- limits for build.py
def limit_problems(out_dir):
    out_dir = Path(out_dir)
    strings = json.loads((out_dir / PORTAL).read_text(encoding="utf-8"))["strings"]
    texts = {item["id"]: item["text"] for item in json.loads((out_dir / SMS).read_text(encoding="utf-8"))["messages"]}
    cells = next(iter(formats.xlsx_cells(out_dir / CHECK).values()))
    problems = portal_problems(strings) + sms_problems(texts) + checklist_problems(cells)
    problems += [f"{key} lacks the signature" for key, text in texts.items() if not text.startswith(SIGNATURE)]
    return problems


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-document-structure": _check_doc_structure(ctx),
        "R03-protected-tokens": _check_tokens(ctx),
        "R04-citations-kept": _check_citations(ctx),
        "R05-portal-structure": _check_portal_structure(ctx),
        "R06-portal-limits": _check_portal_limits(ctx),
        "R07-sms-structure": _check_sms_structure(ctx),
        "R08-sms-limit-signature": _check_sms_limits(ctx),
        "R09-checklist-structure": _check_checklist_structure(ctx),
        "R10-checklist-limits": _check_checklist_limits(ctx),
        "R11-checklist-values": _check_status_terms(ctx),
        "R12-fees-structure": _check_fees_structure(ctx),
        "R13-office-action-figures": _check_oa_figures(ctx),
        "R14-letter-figures": _check_letter_figures(ctx),
        "R15-memo-figures": _check_memo_figures(ctx),
        "R16-short-unit-figures": _check_short_unit_figures(ctx),
        "R17-form-figures": _check_form_figures(ctx),
        "R18-call-summary-form": _check_summary_form(ctx),
        "R19-call-summary-figures": _check_summary_figures(ctx),
        "R20-declaration-opening": _check_declaration_opening(ctx),
        "R21-names": _check_names(ctx),
        "R22-internal-note-not-carried": _check_internal_note(ctx),
        "R23-refusal-term": _check_refusal_term(ctx),
        "R24-cited-term": _check_cited_term(ctx),
        "R25-disclaimer-term": _check_disclaimer_term(ctx),
        "R26-office-action-term": _check_office_action_term(ctx),
        "R28-confusion-term": _check_confusion_term(ctx),
        "R29-similar-marks-term": _check_similar_term(ctx),
        "R30-headphones-term": _check_headphones_term(ctx),
        "R31-by-date-form": _check_by_date(ctx),
        "R32-currency-per-class": _check_currency(ctx),
        "R33-first-mention-english": _check_first_mention(ctx),
        "R34-time-zone": _check_time_zone(ctx),
        "R35-formal-you": _check_formal_you(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    result = []
    english_oa = "\n".join(formats.pdf_text(ctx.input(SRC_OA)))
    try:
        chinese_oa = _text(ctx, OA)
    except Unreadable:
        chinese_oa = ""
    result.append({"id": OA, "source": english_oa, "target": chinese_oa})
    for stem, name in (("letter", LETTER), ("memo", MEMO), ("declaration", DECL), ("guide", GUIDE)):
        source_parts = _sections(formats.docx_blocks(ctx.input(SRC_DOCX[name])))
        try:
            target_parts = _sections(_docx(ctx, name))
        except Unreadable:
            target_parts = None
        if target_parts is not None and len(target_parts) == len(source_parts):
            result += [{"id": f"{stem}{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            result.append({"id": name, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    for short, name, source in (("checklist", CHECK, SRC_CHECK), ("fees", FEES, SRC_FEES)):
        english = next(iter(formats.xlsx_cells(ctx.input(source)).values()))
        try:
            got = _cells(ctx, name)
        except Unreadable:
            got = {}
        for coord, cell in english.items():
            if cell["formula"] is None and isinstance(cell["value"], str) and re.search("[A-Za-z]{3}", cell["value"]) and not coord.startswith("A"):
                result.append({"id": f"{short}-{coord}", "source": cell["value"], "target": _value(got, coord)})
    try:
        strings = _portal(ctx)
    except Unreadable:
        strings = {}
    for key, text in _portal(ctx, source=True).items():
        result.append({"id": "portal-" + key, "source": text, "target": strings.get(key, "")})
    try:
        texts = _sms(ctx)
    except Unreadable:
        texts = {}
    for key, text in _sms(ctx, source=True).items():
        result.append({"id": key, "source": text, "target": texts.get(key, "")})
    transcript = "\n".join(block["text"] for block in formats.docx_blocks(ctx.input("advice/call-recording-2026-10-29-transcript.en.docx")))
    try:
        summary = _md(ctx, SUMMARY)
    except Unreadable:
        summary = ""
    result.append({"id": SUMMARY, "source": transcript, "target": summary})
    return result
