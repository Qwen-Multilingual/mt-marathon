"""Deterministic checks and MQM unit alignment for visa-sponsor-en-zh.

Every limit uses the counting rule of desk/channel-spec.en.md section 1, implemented once in units(); build.py enforces
the same limits on the golden package and the alternatives. Non-ASCII characters in string literals are written as
escapes (the readable source is kept by the author); CJK ideographs in comments are left as they are.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

CONTRACT = "employment-contract.zh-CN.docx"
RELOCATION = "relocation-agreement.zh-CN.docx"
OFFER = "offer-letter.zh-CN.docx"
GUIDE = "sponsored-worker-guide.zh-CN.md"
KEYTERMS = "key-terms.zh-CN.xlsx"
PORTAL = "portal-strings.zh-CN.json"
VIDEO = "onboarding-call.zh-CN.srt"
NOTICE = "correction-notice.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (CONTRACT, RELOCATION, OFFER, GUIDE, KEYTERMS, PORTAL, VIDEO, NOTICE, QUERIES)
CHINESE = (CONTRACT, RELOCATION, OFFER, GUIDE, KEYTERMS, PORTAL, VIDEO)
SRC_CONTRACT = "contract/employment-contract.en.docx"
SRC_RELOCATION = "contract/relocation-agreement.en.docx"
SRC_OFFER = "contract/offer-letter.en.docx"
SRC_TEMPLATE_EN = "contract/2025-template/employment-contract-2025.en.docx"
SRC_TEMPLATE_ZH = "contract/2025-template/employment-contract-2025.zh-CN.docx"
SRC_GUIDE = "sponsorship/sponsored-worker-guide.en.md"
SRC_KEYTERMS = "onboarding/key-terms.en.xlsx"
SRC_PORTAL = "onboarding/portal-strings.en.json"
SRC_VIDEO = "onboarding/onboarding-call.en.srt"

# ------------------------------------------------------------------------------------------- packet limits
# channel-spec.en.md sections 2-4 (units under section 1).
TOPIC_LIMIT = 8
PARTY_LIMIT = 6
KT_LIMITS = {"KT-01": 34, "KT-02": 53, "KT-03": 45, "KT-04": 42, "KT-05": 46, "KT-06": 34, "KT-07": 38, "KT-08": 42,
             "KT-09": 42, "KT-10": 36, "KT-11": 37, "KT-12": 39, "KT-13": 43, "KT-14": 41, "KT-15": 44, "KT-16": 33,
             "KT-17": 38, "KT-18": 40, "KT-19": 37, "KT-20": 40, "KT-21": 41, "KT-22": 44, "KT-23": 44, "KT-24": 39,
             "KT-25": 53, "KT-26": 49, "KT-27": 42, "KT-28": 31, "KT-29": 32, "KT-30": 25, "KT-31": 38, "KT-32": 40,
             "KT-33": 38}
PORTAL_LIMITS = {  # channel-spec 3.3: one limit per component size, grouped by screen
    "nav.home": 8, "nav.tasks": 8, "nav.documents": 8, "nav.report": 8, "nav.leave": 8, "nav.contact": 8, "notify.sign_reminder": 40,
    "notify.welcome": 57, "welcome.banner": 39, "profile.job": 39, "task.visa.title": 9, "task.bank.title": 11,
    "task.address.title": 12, "task.flight.title": 15, "task.probation.title": 15, "task.cos.title": 15, "task.gp.title": 16,
    "task.sign.title": 18, "task.rtw.title": 21, "task.ni.title": 21, "task.ni.due": 10, "task.rtw.due": 12,
    "task.bank.due": 12, "task.gp.due": 12, "task.sign.due": 14, "task.flight.due": 14, "task.address.due": 14,
    "task.cos.due": 16, "task.visa.due": 16, "task.probation.due": 19, "task.rtw.tooltip": 37, "task.visa.tooltip": 48,
    "documents.contract.label": 8, "documents.relocation.label": 8, "documents.cos.label": 8, "documents.bank.label": 8,
    "report.address.label": 8, "report.contact.label": 8, "report.status.label": 8, "report.status.tooltip": 38,
    "report.address.tooltip": 55, "leave.unpaid.label": 8, "leave.unpaid.counter": 19, "absence.warning": 45,
    "leave.unpaid.tooltip": 45, "abroad.work.tooltip": 40, "job.change.tooltip": 40, "work.location.tooltip": 54,
    "salary.tooltip": 54, "work.second.tooltip": 57, "relocation.claim.label": 8, "relocation.allowance.tooltip": 23,
    "relocation.shipping.tooltip": 37, "relocation.accommodation.tooltip": 37, "relocation.claim.tooltip": 41,
    "licence.tooltip": 44, "probation.repay.tooltip": 42, "repay.exception.tooltip": 53, "leaving.tooltip": 53,
    "repay.tooltip": 60, "envelope.button.sign": 8, "envelope.button.decline": 8, "envelope.subject": 25, "envelope.complete": 39,
    "envelope.message": 44, "contact.tooltip": 49,
    "notify.start_update": 49, "hours.tooltip": 30,
}
SRT_LINE = 21
SRT_CPS = 5


def units(text):
    """Channel spec 1: Latin-1 characters (ASCII, \u00a3) and every space count 1/2 unit, line breaks nothing, else 1."""
    total = 0.0
    for ch in text:
        if ch in "\n\r":
            continue
        total += 0.5 if (ch.isspace() or ord(ch) < 0x100) else 1.0
    return total


def cue_seconds(cue):
    return (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uffe1", "0123456789:.%\u00a3")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")
PUNCT = str.maketrans({",": "\uff0c", ";": "\uff1b", ":": "\uff1a", "(": "\uff08", ")": "\uff09", "!": "\uff01", "?": "\uff1f"})


def _norm(text):
    return text.translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _same_statement(text, want):
    """Equal up to spaces and the width of commas, semicolons, colons and brackets."""
    return _compact(text).translate(PUNCT) == _compact(want).translate(PUNCT)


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


def _json(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _portal(ctx):
    data = _json(ctx, PORTAL)
    strings = data.get("strings") if isinstance(data, dict) else None
    if not isinstance(strings, list):
        raise Unreadable(PORTAL + " has no strings array")
    return {item.get("key"): item for item in strings if isinstance(item, dict) and isinstance(item.get("text"), str)}


def _texts(ctx):
    return {key: item["text"] for key, item in _portal(ctx).items()}


def _cells(ctx, source=False):
    path = ctx.input(SRC_KEYTERMS) if source else ctx.output(KEYTERMS)
    if path is None:
        raise Unreadable(KEYTERMS + " is missing")
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{KEYTERMS} cannot be read as XLSX: {type(exc).__name__}") from None


def _rows(ctx):
    """{ID: {"topic", "party", "summary"}} from the first sheet of the delivered workbook."""
    sheets = _cells(ctx)
    if not sheets:
        raise Unreadable(KEYTERMS + " has no sheet")
    sheet = next(iter(sheets.values()))
    rows = {}
    for coord, cell in sheet.items():
        match = re.fullmatch(r"A(\d+)", coord)
        if match and isinstance(cell["value"], str) and re.fullmatch(r"KT-\d\d", cell["value"].strip()):
            n = match.group(1)
            value = lambda col: str((sheet.get(col + n) or {}).get("value") or "")
            rows[cell["value"].strip()] = {"topic": value("B"), "party": value("C"), "summary": value("D")}
    return rows


def _srt(ctx, source=False):
    path = ctx.input(SRC_VIDEO) if source else ctx.output(VIDEO)
    if path is None:
        raise Unreadable(VIDEO + " is missing")
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{VIDEO} cannot be parsed as SRT: {exc}") from None


def _md(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return path.read_text(encoding="utf-8-sig").replace("\r\n", "\n")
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
    """The whole delivered text of one deliverable (portal: the text values only)."""
    if name in (CONTRACT, RELOCATION, OFFER):
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == PORTAL:
        return "\n".join(_texts(ctx).values())
    if name == KEYTERMS:
        return "\n".join(str(cell["value"]) for cells in _cells(ctx).values() for cell in cells.values()
                         if cell["value"] is not None)
    if name == VIDEO:
        return "\n".join(" ".join(cue["lines"]) for cue in _srt(ctx))
    return _md(ctx, name)


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


def _each(ctx, names, test):
    """Run test(name, text) over several deliverables, failing a missing one."""
    verdicts = []
    for name in names:
        try:
            verdicts.append(test(name, _text(ctx, name)))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<![\\d.,])"
NA = "(?![\\d]|[.,]\\d)"
CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CNB = "(?<![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07\u7b2c])"
CNA = "(?![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])"


def cn(n):
    """A Chinese numeral for 1-99 as a regex alternation (\u4e24 for 2), guarded against longer numerals."""
    n = int(n)
    if n < 10:
        alts = [CN_DIGITS[n]] + (["\u4e24"] if n == 2 else [])
    elif n < 20:
        alts = ["\u5341" + (CN_DIGITS[n - 10] if n > 10 else ""), "\u4e00\u5341" + (CN_DIGITS[n - 10] if n > 10 else "")]
    elif n < 100:
        tens, ones = divmod(n, 10)
        alts = [CN_DIGITS[tens] + "\u5341" + (CN_DIGITS[ones] if ones else "")]
    elif n == 100:
        alts = ["\u4e00\u767e", "\u767e"]
    else:
        return "(?!)"
    return "(?:" + "|".join(alts) + ")" + CNA


def num(n):
    """An Arabic or Chinese numeral for a whole number below 100."""
    return "(?:" + NB + str(n) + NA + "|" + CNB + cn(n) + ")"


def _figure(value):
    """A figure with or without its thousands separator (comma of either width, or a space) and a trailing .0."""
    text = str(value)
    whole, _, frac = text.partition(".")
    if len(whole) > 3:
        whole = whole[:-3] + "[,\uff0c\\s\u00a0\u2009\u202f]?" + whole[-3:]
    return NB + whole + ("\\." + frac if frac else "(?:\\.0+)?") + NA


def money(value):
    """\u00a31,618, \uffe11618, 1,618\u82f1\u9551, 1618 \u82f1\u9551 or, for 10,000 and more, 0.66\u4e07\u82f1\u9551."""
    alts = ["\u00a3\\s*" + _figure(value), _figure(value) + "\\s*\u82f1\u9551"]
    if value >= 10000:
        wan = f"{value / 10000:.4f}".rstrip("0").rstrip(".").replace(".", "\\.")
        alts.append(NB + wan + "\\s*\u4e07\u82f1\u9551")
    return re.compile("(?:" + "|".join(alts) + ")")


def percent(value):
    return re.compile("(?:" + NB + str(value) + "\\s*[%\uff05]|\u767e\u5206\u4e4b" + cn(value) + ")")


def unit_count(n, unit):
    return re.compile(num(n) + "\\s*(?:\u4e2a)?\\s*" + unit)


def working_days(n):
    return re.compile(num(n) + "\\s*\u4e2a?\\s*\u5de5\u4f5c\u65e5")


def days(n):
    weeks_alt = "|(?:\u4e24|\u4e8c|2)\\s*\u4e2a?\\s*(?:\u5468|\u661f\u671f|\u793c\u62dc)" if n == 14 else ""
    return re.compile("(?:" + num(n) + "\\s*(?:\u5929|\u65e5|\u4e2a?\u81ea\u7136\u65e5|\u4e2a?\u65e5\u5386\u65e5)(?!\u5185?\u7684?\u5de5\u4f5c)" + weeks_alt + ")")


def weeks(n):
    return re.compile(num(n) + "\\s*\u4e2a?\\s*(?:\u5468|\u661f\u671f|\u793c\u62dc)")


def months(n):
    """N\u4e2a\u6708, also the glossary's defined term N\u4e2a\u670d\u52a1\u6708 (month of service). \u4e2a stays required so a date (3\u6708) is not a period."""
    return re.compile(num(n) + "\\s*\u4e2a\\s*(?:\u670d\u52a1\\s*)?\u6708")


MONTH = lambda n: re.compile(num(n) + "\\s*\u4e2a?\\s*(?:\u670d\u52a1\\s*)?\u6708")  # month N, with or without the measure word


def service_month(n):
    """A duration or ordinal in the repayment taper, including ranges written without the measure word."""
    number = "(?:" + num(n) + "|(?<=\u7b2c)" + cn(n) + ")"
    return re.compile(number + r"\s*(?:\u4e2a\s*(?:\u670d\u52a1\s*)?|\u670d\u52a1\s*)\u6708"
                      + r"|(?:\u7b2c|\u81f3|\u5230|[-\u2013\u2014~\uff5e])\s*" + number + r"\s*\u6708")


def date(month, day, year=None):
    """A date in \u5e74\u6708\u65e5 form (the year optional unless given) or in ISO form."""
    year_part = (str(year) + "\\s*\u5e74\\s*") if year else "(?:\\d{4}\\s*\u5e74\\s*)?"
    zh = year_part + "0?" + str(month) + "\\s*\u6708\\s*0?" + str(day) + "\\s*[\u65e5\u53f7]"
    iso = (str(year) if year else "\\d{4}") + "-0?" + str(month) + "-0?" + str(day) + "(?!\\d)"
    return re.compile("(?<![\\d])(?:" + zh + "|" + iso + ")")


def full_date(year, month, day):
    return date(month, day, year)


def literal(text):
    return re.compile(re.escape(text))


NEW_START = date(1, 18)
OLD_START = date(1, 4)
NEW_PROBATION = date(7, 17)
OLD_PROBATION = date(7, 3)
COS_END_NEW = full_date(2032, 1, 17)
PERMISSION_NEW = full_date(2032, 1, 31)
# 31 January 2032 with the year elided: KT-21 gives the CoS end date in full in the same cell, so the second date
# of the pair is unambiguous. A stated year other than 2032 is not this date, so the month must not sit after a year.
PERMISSION_ELIDED = re.compile("(?<![\\d])(?<!\u5e74)0?1\\s*\u6708\\s*0?31\\s*[\u65e5\u53f7]")
COS_END_OLD = full_date(2032, 1, 3)
def _weekday_count(text, pattern, weekday="\u4e00"):
    """Count dates accompanied by their own bracketed weekday (handbook 3)."""
    opening = r"[(\uff08]\s*"
    day = r"(?:\u661f\u671f|\u5468|\u793c\u62dc)" + weekday
    # A date can share parentheses with its weekday, and a definition can follow that weekday in the same pair.
    day_to_close = day + r"\s*(?:[,\uff0c][^()\uff08\uff09\r\n]*)?[)\uff09]"
    after_date = re.compile(r"\s*" + opening + day_to_close)
    before_date = re.compile(opening + day_to_close + r"\s*$")
    opening_before_date = re.compile(opening + "$")
    shared_ending = re.compile(r"\s*[,\uff0c]?\s*" + day_to_close)
    return sum(1 for match in pattern.finditer(text)
               if after_date.match(text, match.end()) or before_date.search(text, 0, match.start())
               or (opening_before_date.search(text, 0, match.start()) and shared_ending.match(text, match.end())))


EIGHT_WEEKS = weeks(8)
SIX_WEEKS = weeks(6)
ACCOMMODATION = re.compile("\u4e34\u65f6\u4f4f\u5bbf|\u4e34\u65f6\u4f4f\u6240|\u4e34\u65f6\u4f4f\u5904|\u4e34\u65f6\u5c45\u6240|\u4f4f\u5bbf|\u670d\u52a1\u5f0f\u516c\u5bd3|\u516c\u5bd3|\u9152\u5e97")
STORAGE = re.compile("\u4ed3\u50a8|\u5b58\u50a8|\u50a8\u5b58|\u5bc4\u5b58|\u5b58\u653e|\u4fdd\u7ba1|\u5806\u5b58")


WEEK_FIGURE = re.compile("(?:(\\d+)|([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24]+))\\s*\u4e2a?\\s*(?:\u5468|\u661f\u671f|\u793c\u62dc)")
CN_VALUE = {"\u4e00": 1, "\u4e8c": 2, "\u4e24": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6, "\u4e03": 7, "\u516b": 8, "\u4e5d": 9, "\u5341": 10}


def _segments(text):
    """Split at \u3001\uff0c\uff1b,; outside brackets, so a bracketed condition stays with the item it qualifies."""
    parts, depth, current = [], 0, ""
    for ch in text:
        depth += ch in "\uff08("
        depth -= ch in "\uff09)" and depth > 0
        if depth == 0 and ch in "\u3001\uff0c\uff1b,;":
            parts.append(current)
            current = ""
        else:
            current += ch
    return parts + [current]


def _weeks_by_distance(text, keyword):
    """The week figure nearest (in characters) to any match of keyword."""
    spots = [(m.start(), m.end()) for m in keyword.finditer(text)]
    best = None
    for match in WEEK_FIGURE.finditer(text):
        value = int(match.group(1)) if match.group(1) else CN_VALUE.get(match.group(2), 0)
        for start, end in spots:
            gap = start - match.end() if match.end() <= start else match.start() - end if match.start() >= end else 0
            if best is None or gap < best[0]:
                best = (gap, value)
    return best[1] if best else None


def _weeks_for(text, keyword):
    """Weeks given for the item keyword names: the list item (outside brackets) holding both the keyword and a week
    figure if there is one, otherwise the week figure nearest the keyword."""
    for part in _segments(text):
        if keyword.search(part) and WEEK_FIGURE.search(part):
            return _weeks_by_distance(part, keyword)
    return _weeks_by_distance(text, keyword)


def _nearest_weeks(text, keyword):
    """The number of weeks given for the item that keyword names: the week figure in the same list item (the nearest
    one if the item has several); None if either is absent."""
    segment = next((part for part in _segments(text) if keyword.search(part)), "")
    found = keyword.search(segment)
    figures = [(abs(match.start() - found.start()), int(match.group(1)) if match.group(1) else CN_VALUE.get(match.group(2), 0))
               for match in WEEK_FIGURE.finditer(segment)] if found else []
    return min(figures)[1] if figures else None


def _search(text, required):
    norm = _norm(text)
    return [label for label, pattern in required if not pattern.search(norm)]


def _figures_check(text, required, label):
    missing = _search(text, required)
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:8])
    return True, f"{label}: all {len(required)} figures present"


# ------------------------------------------------------------------------------------------- DOCX helpers
CLAUSE = re.compile("^\\s*\u7b2c?\\s*(\\d+\\.\\d+)(?!\\d)\\s*(?:\u6761)?")
HEAD_NUMBER = re.compile("^\\s*\u7b2c?\\s*(\\d+)\\s*(?:[.\uff0e\u3001]|\u6761)")


def _clauses(blocks):
    """{clause number: paragraph text} for the paragraphs that start with a clause number."""
    result = {}
    for block in blocks:
        if block["loc"].startswith("p"):
            match = CLAUSE.match(block["text"])
            if match and match.group(1) not in result:
                result[match.group(1)] = block["text"]
    return result


def _clause(ctx, name, number):
    return _clauses(_docx(ctx, name)).get(number, "")


def _heading_level(block):
    match = re.fullmatch(r"(?:Heading|\u6807\u9898)\s*(\d)", block.get("style") or "")
    return int(match.group(1)) if match else None


def _tables(blocks):
    """{table number: [[cell text]]} from docx_blocks."""
    tables = {}
    for block in blocks:
        match = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            t, r, c = map(int, match.groups())
            tables.setdefault(t, {}).setdefault(r, {})[c] = block["text"]
    return {t: [[row.get(c, "") for c in range(1, max(row) + 1)] for _, row in sorted(rows.items())]
            for t, rows in tables.items()}


def _table_rows(blocks):
    return [" | ".join(row) for table in _tables(blocks).values() for row in table]


def _outline(blocks):
    levels, lists, numbers = {}, 0, []
    for block in blocks:
        level = _heading_level(block)
        style = block.get("style") or ""
        if level:
            levels[level] = levels.get(level, 0) + 1
        elif "List" in style or "\u5217\u8868" in style:
            lists += 1
        if block["loc"].startswith("p") and not level:
            match = CLAUSE.match(block["text"])
            if match:
                numbers.append(match.group(1))
    tables = sorted((len(rows), max(len(row) for row in rows)) for rows in _tables(blocks).values())
    return {"headings": levels, "list items": lists, "clause numbers": numbers, "tables": tables}


@_guard
def _check_doc_structure(ctx, name, source):
    got, want = _outline(_docx(ctx, name)), _outline(_docx(ctx, source, source=True))
    problems = []
    for key in want:
        if got[key] != want[key]:
            shown = got[key] if key != "clause numbers" else f"{len(got[key])} numbered clauses"
            problems.append(f"{key} {shown}; the English has {want[key] if key != 'clause numbers' else len(want[key])}")
    if problems:
        return False, f"{name}: " + "; ".join(problems[:3])
    return True, f"{name}: headings, clause numbers, lists and tables as in the English"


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


# ------------------------------------------------------------------------------------------- R05-R11 structure, limits
def _guide_outline(text):
    lines = text.split("\n")
    headings = {}
    for line in lines:
        match = re.match(r"(#{1,6})\s", line)
        if match:
            headings[len(match.group(1))] = headings.get(len(match.group(1)), 0) + 1
    table_rows = sum(1 for line in lines if line.strip().startswith("|") and not re.fullmatch(r"[\s|:\-]+", line))
    quote_items = sum(1 for line in lines if re.match(r"\s*>\s*[-*+]\s+\S", line))
    items = sum(1 for line in lines if re.match(r"\s*(?:[-*+]|\d+[.)])\s+\S", line))
    return {"headings": headings, "table rows": table_rows, "quoted list items": quote_items, "list items": items}


@_guard
def _check_guide_structure(ctx):
    got, want = _guide_outline(_md(ctx, GUIDE)), _guide_outline(_md(ctx, SRC_GUIDE, source=True))
    problems = [f"{key} {got[key]}; the English has {want[key]}" for key in want if got[key] != want[key]]
    if problems:
        return False, "guide: " + "; ".join(problems)
    return True, "guide: headings, list items, table rows and the quoted lists as in the English"


CJK = re.compile("[\u4e00-\u9fff]")


@_guard
def _check_keyterms_structure(ctx):
    got, want = _cells(ctx), _cells(ctx, source=True)
    if len(got) != len(want):
        return False, f"{len(got)} sheets; the English has {len(want)}"
    sheet, source = next(iter(got.values())), next(iter(want.values()))
    coords = lambda cells: sorted(coord for coord, cell in cells.items() if cell["value"] not in (None, ""))
    if coords(sheet) != coords(source):
        missing, extra = sorted(set(coords(source)) - set(coords(sheet))), sorted(set(coords(sheet)) - set(coords(source)))
        return False, f"cells moved (missing {missing[:4]}, extra {extra[:4]})"
    problems = []
    for coord, cell in source.items():
        value = str(sheet[coord]["value"]) if coord in sheet else ""
        if coord == "A1":
            continue
        if coord.startswith("A"):
            if value.strip() != str(cell["value"]).strip():
                problems.append(f"{coord} {value!r}; the English has {cell['value']!r}")
        elif not CJK.search(value):
            problems.append(f"{coord} {value[:20]!r} is not in Chinese")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(sheet)} cells in the English positions; IDs copied; headers, topics, parties and summaries in Chinese"


def keyterms_problems(rows):
    problems = []
    for rid, row in rows.items():
        if units(row["topic"]) > TOPIC_LIMIT:
            problems.append(f"{rid} topic {units(row['topic']):g} units (limit {TOPIC_LIMIT})")
        if units(row["party"]) > PARTY_LIMIT:
            problems.append(f"{rid} party {units(row['party']):g} units (limit {PARTY_LIMIT})")
        if rid in KT_LIMITS and units(row["summary"]) > KT_LIMITS[rid]:
            problems.append(f"{rid} summary {units(row['summary']):g} units (limit {KT_LIMITS[rid]})")
    return problems


@_guard
def _check_keyterms_limits(ctx):
    problems = keyterms_problems(_rows(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every cell within its limit")


PLACEHOLDER = re.compile(r"\{[^{}]*\}")
COPIED_TOP = ("portal", "release", "_comment")


@_guard
def _check_portal_structure(ctx):
    data, source = _json(ctx, PORTAL), _json(ctx, SRC_PORTAL, source=True)
    if not isinstance(data, dict) or list(data) != list(source):
        return False, f"top-level keys {list(data) if isinstance(data, dict) else type(data).__name__}"
    changed = [key for key in COPIED_TOP if data.get(key) != source.get(key)]
    if changed or data.get("locale") != "zh-CN":
        return False, f"changed {changed} or locale {data.get('locale')!r}"
    strings = data["strings"]
    if not isinstance(strings, list) or any(not isinstance(item, dict) or list(item) != ["key", "text", "sent_at"]
                                            or not isinstance(item.get("text"), str) for item in strings):
        return False, "strings must be objects with exactly key, text and sent_at"
    if [item["key"] for item in strings] != [item["key"] for item in source["strings"]]:
        return False, "keys differ from the English or are out of order"
    for item, english in zip(strings, source["strings"]):
        if item["sent_at"] != english["sent_at"]:
            return False, f"{item['key']}: sent_at {item['sent_at']!r}; the English has {english['sent_at']!r}"
        if sorted(PLACEHOLDER.findall(item["text"])) != sorted(PLACEHOLDER.findall(english["text"])):
            return False, f"{item['key']}: placeholders {PLACEHOLDER.findall(item['text'])}"
        if not item["text"].strip():
            return False, f"{item['key']} is empty"
    return True, f"{len(strings)} strings in order; keys, sent_at, placeholders and the comment copied; locale zh-CN"


def portal_problems(texts):
    return [f"{key} {units(text):g} units (limit {PORTAL_LIMITS[key]})" for key, text in texts.items()
            if key in PORTAL_LIMITS and units(text) > PORTAL_LIMITS[key]]


@_guard
def _check_portal_limits(ctx):
    problems = portal_problems(_texts(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every string within its limit")


@_guard
def _check_srt_timings(ctx):
    cues, source = _srt(ctx), _srt(ctx, source=True)
    if [cue["index"] for cue in cues] != list(range(1, len(source) + 1)):
        return False, f"{len(cues)} cues; the English has cues 1..{len(source)}"
    changed = [cue["index"] for cue, want in zip(cues, source) if (cue["start"], cue["end"]) != (want["start"], want["end"])]
    if changed:
        return False, f"cue {changed[0]} retimed ({len(changed)} cues)"
    return True, f"{len(cues)} cues with the English numbers and timings"


BRACKETS = re.compile("[\\[\\](){}\uff08\uff09\u3010\u3011\u3014\u3015\uff3b\uff3d\uff5b\uff5d\u3008\u3009]")
FULL_STOP = re.compile("[\u3002.]\\s*$")


def video_problems(cues):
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
        if BRACKETS.search(lines[0]):
            problems.append(f"cue {cue['index']} carries a bracket")
        if FULL_STOP.search(lines[0]) and not lines[0].rstrip().endswith("..."):
            problems.append(f"cue {cue['index']} ends with a full stop")
    return problems


@_guard
def _check_video_limits(ctx):
    problems = video_problems(_srt(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every cue one line within its limits")


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    out_dir = Path(out_dir)
    sheet = next(iter(formats.xlsx_cells(out_dir / KEYTERMS).values()))
    rows = {}
    for coord, cell in sheet.items():
        match = re.fullmatch(r"A(\d+)", coord)
        if match and isinstance(cell["value"], str) and cell["value"].startswith("KT-"):
            n = match.group(1)
            rows[cell["value"]] = {key: str((sheet.get(col + n) or {}).get("value") or "")
                                   for key, col in (("topic", "B"), ("party", "C"), ("summary", "D"))}
    texts = {item["key"]: item["text"] for item in json.loads((out_dir / PORTAL).read_text(encoding="utf-8"))["strings"]}
    cues = formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8"))
    return keyterms_problems(rows) + portal_problems(texts) + video_problems(cues)


# ------------------------------------------------------------------------------------------- R12 governing language
S1 = "\u672c\u4e2d\u6587\u8bd1\u672c\u4ec5\u4f9b\u53c2\u8003\u3002\u5982\u4e2d\u82f1\u6587\u672c\u6709\u4efb\u4f55\u4e0d\u4e00\u81f4\uff0c\u4ee5\u82f1\u6587\u672c\u4e3a\u51c6\u3002"
S2 = "\u672c\u4e2d\u6587\u8bd1\u672c\u4ec5\u4e3a\u4fbf\u4e8e\u60a8\u7406\u89e3\u82f1\u6587\u672c\u800c\u63d0\u4f9b\uff0c\u4e0d\u6784\u6210\u5408\u540c\u6761\u6b3e\u3002\u60a8\u7b7e\u7f72\u7684\u662f\u82f1\u6587\u672c\uff1b\u5982\u4e2d\u82f1\u6587\u672c\u6709\u4efb\u4f55\u4e0d\u4e00\u81f4\uff0c\u4ee5\u82f1\u6587\u672c\u4e3a\u51c6\u3002"


def _first_body(blocks):
    """The first paragraph after the title and subtitle."""
    for block in blocks:
        if block["loc"].startswith("p") and (block.get("style") or "") not in ("Title", "Subtitle"):
            return block["text"]
    return ""


def _before_table(blocks, which):
    """The two paragraphs directly before the first cell of table `which` (1-based; -1 for the last table), nearest
    first: the statement may stand directly above the block or above the attestation sentence that precedes it."""
    numbers = sorted({int(re.match(r"table(\d+)", block["loc"]).group(1)) for block in blocks if block["loc"].startswith("table")})
    if not numbers:
        return []
    target = numbers[which] if which < 0 else (numbers[which - 1] if which <= len(numbers) else None)
    previous = []
    for block in blocks:
        if block["loc"].startswith(f"table{target} "):
            return previous[-1:-3:-1]
        if block["loc"].startswith("p"):
            previous.append(block["text"])
    return []


def _check_statements(ctx):
    verdicts = []
    for name, table in ((CONTRACT, -1), (RELOCATION, -1), (OFFER, 1)):
        try:
            blocks = _docx(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        top, above = _first_body(blocks), _before_table(blocks, table)
        verdicts.append((_same_statement(top, S2), f"{name}: below the title {top[:24]!r}"))
        verdicts.append((any(_same_statement(text, S2) for text in above),
                         f"{name}: above the signature block {(above[0] if above else '')[:24]!r}"))
    try:
        lines = [line.strip() for line in _md(ctx, GUIDE).split("\n") if line.strip()]
        after = next((line for line in lines[1:] if not line.startswith("#")), "") if lines and lines[0].startswith("# ") else ""
        after = re.sub("[*_]", "", re.sub("^>\\s*", "", after))
        verdicts.append((_same_statement(after, S1), f"guide: below the title {after[:24]!r}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R13-R19 corrections
@_guard
def _check_cascade_contract(ctx):
    blocks = _docx(ctx, CONTRACT)
    clauses = _clauses(blocks)
    text = _norm("\n".join(block["text"] for block in blocks))
    rows = _table_rows(blocks)
    start_row = next((row for row in rows if NEW_START.search(_norm(row)) or OLD_START.search(_norm(row))), "")
    problems = []
    if not NEW_START.search(_norm(clauses.get("2.1", ""))):
        problems.append("clause 2.1 lacks 18 January 2027")
    elif not _weekday_count(_norm(clauses.get("2.1", "")), NEW_START):
        problems.append("clause 2.1 lacks the weekday the English gives (\u661f\u671f\u4e00)")
    if not NEW_PROBATION.search(_norm(clauses.get("4.1", ""))):
        problems.append("clause 4.1 lacks 17 July 2027")
    if not NEW_START.search(_norm(start_row)):
        problems.append("schedule start date is not 18 January 2027")
    if not any(COS_END_NEW.search(_norm(row)) for row in rows):
        problems.append("schedule end date is not 17 January 2032")
    for label, pattern in (("4 January", OLD_START), ("3 July", OLD_PROBATION), ("3 January 2032", COS_END_OLD)):
        if pattern.search(text):
            problems.append(f"still gives {label}")
    if problems:
        return False, "contract: " + "; ".join(problems)
    return True, "contract: corrected start date and the dates counted from it"


def _weeks_ok(text, want, unwanted):
    return bool(want.search(_norm(text))) and not unwanted.search(_norm(text))


@_guard
def _check_cascade_relocation(ctx):
    blocks = _docx(ctx, RELOCATION)
    text = _norm("\n".join(block["text"] for block in blocks))
    background = next((block["text"] for block in blocks if re.match(r"\s*A\s*[.\uff0e\u3001]", block["text"])), "")
    rows = [row for row in _table_rows(blocks) if ACCOMMODATION.search(row) and not STORAGE.search(row)
            and WEEK_FIGURE.search(_norm(row))]
    problems = []
    if not NEW_START.search(_norm(background)):
        problems.append(f"background A {background[:30]!r}")
    if not rows or any(_weeks_for(_norm(row), ACCOMMODATION) != 8 for row in rows):
        problems.append(f"accommodation row {rows[:1]!r}")
    if OLD_START.search(text):
        problems.append("still gives 4 January")
    if problems:
        return False, "relocation agreement: " + "; ".join(problems)
    return True, "relocation agreement: 18 January 2027 and 8 weeks of temporary accommodation"


def _sections(text):
    """[(heading line, body)] of a Markdown text, split at headings of level 2."""
    parts, current = [], ["", []]
    for line in text.split("\n"):
        if line.startswith("## "):
            parts.append((current[0], "\n".join(current[1])))
            current = [line, []]
        else:
            current[1].append(line)
    parts.append((current[0], "\n".join(current[1])))
    return parts


def _guide_section(text, number):
    for heading, body in _sections(text):
        if re.match(r"##\s*" + str(number) + r"\s*[.\uff0e\u3001]", heading):
            return body
    return ""


def _blocks_md(text):
    """Paragraphs, list items and table rows of a Markdown text."""
    return [block["text"] for block in formats.md_blocks(text)]


OFFICE = re.compile("\u529e\u516c\u5ba4")
REOPEN = re.compile("\u5f00\u653e|\u5f00\u95e8|\u7167\u5e38\u529e\u516c|\u6062\u590d\u529e\u516c|\u91cd\u5f00|\u590d\u5de5|\u91cd\u65b0\u8425\u4e1a|\u8425\u4e1a|\u5f00\u5de5")


def _office_block(block):
    """The look-alike: the office's Christmas closure and reopening."""
    return bool(re.search("\u5723\u8bde", block)) or bool(OFFICE.search(block) and REOPEN.search(block))


@_guard
def _check_cascade_guide(ctx):
    text = _md(ctx, GUIDE)
    problems = []
    blocks = _blocks_md(_guide_section(text, 2) + "\n\n" + _guide_section(text, 3))
    starts = [block for block in blocks if NEW_START.search(_norm(block))]
    if len(starts) < 2:
        problems.append(f"18 January 2027 in {len(starts)} places of sections 2-3 (start date and first day)")
    elif sum(1 for block in starts if _weekday_count(_norm(block), NEW_START)) < 2:
        problems.append("the start date and the first day do not both carry the weekday the English gives (\u661f\u671f\u4e00)")
    stale = [block for block in _blocks_md(text) if OLD_START.search(_norm(block)) and not _office_block(block)]
    if stale:
        problems.append(f"still gives 4 January as the start: {stale[0][:30]!r}")
    stays = [block for block in _blocks_md(_guide_section(text, 3)) if ACCOMMODATION.search(block) and not STORAGE.search(block)
             and WEEK_FIGURE.search(_norm(block))]
    if not stays or any(_weeks_for(_norm(block), ACCOMMODATION) != 8 for block in stays):
        problems.append("temporary accommodation is not up to 8 weeks")
    permission = _norm(_guide_section(text, 8))
    if not (COS_END_NEW.search(permission) and PERMISSION_NEW.search(permission)) or COS_END_OLD.search(permission):
        problems.append("section 8 dates are not 17 January 2032 and 31 January 2032")
    if problems:
        return False, "guide: " + "; ".join(problems)
    return True, "guide: start date, first day, accommodation and permission dates corrected"


@_guard
def _check_cascade_keyterms(ctx):
    rows = _rows(ctx)
    cell = lambda rid: _norm((rows.get(rid) or {}).get("summary", ""))
    problems = []
    if not NEW_START.search(cell("KT-03")) or OLD_START.search(cell("KT-03")):
        problems.append(f"KT-03 {cell('KT-03')[:30]!r}")
    elif not _weekday_count(cell("KT-03"), NEW_START):
        problems.append(f"KT-03 lacks the weekday the English gives: {cell('KT-03')[:30]!r}")
    if not NEW_PROBATION.search(cell("KT-04")) or OLD_PROBATION.search(cell("KT-04")):
        problems.append(f"KT-04 {cell('KT-04')[:30]!r}")
    if not (COS_END_NEW.search(cell("KT-21")) and (PERMISSION_NEW.search(cell("KT-21")) or PERMISSION_ELIDED.search(cell("KT-21")))) \
            or COS_END_OLD.search(cell("KT-21")):
        problems.append(f"KT-21 {cell('KT-21')[:40]!r}")
    if _weeks_for(cell("KT-23"), ACCOMMODATION) != 8:
        problems.append(f"KT-23 accommodation {cell('KT-23')[:44]!r}")
    if problems:
        return False, "key terms: " + "; ".join(problems)
    return True, "key terms: KT-03, KT-04, KT-21 and KT-23 corrected"


@_guard
def _check_cascade_portal(ctx):
    texts = {key: _norm(value) for key, value in _texts(ctx).items()}
    problems = []
    if not NEW_START.search(texts.get("welcome.banner", "")) or OLD_START.search(texts.get("welcome.banner", "")):
        problems.append(f"welcome.banner {texts.get('welcome.banner', '')[:30]!r}")
    elif not _weekday_count(texts.get("welcome.banner", ""), NEW_START):
        problems.append(f"welcome.banner lacks the weekday the English gives: {texts.get('welcome.banner', '')[:30]!r}")
    if not NEW_PROBATION.search(texts.get("task.probation.due", "")) or OLD_PROBATION.search(texts.get("task.probation.due", "")):
        problems.append(f"task.probation.due {texts.get('task.probation.due', '')!r}")
    if _weeks_for(texts.get("relocation.accommodation.tooltip", ""), ACCOMMODATION) != 8:
        problems.append("relocation.accommodation.tooltip is not up to 8 weeks")
    if problems:
        return False, "portal: " + "; ".join(problems)
    return True, "portal: welcome banner, probation due date and accommodation corrected"


def _check_precision(ctx):
    verdicts = []
    try:
        text = _md(ctx, GUIDE)
        office = [block for block in _blocks_md(_guide_section(text, 3)) if re.search("\u5723\u8bde", block)]
        verdicts.append((bool(office) and all(_weekday_count(_norm(block), OLD_START)
                                              and _weekday_count(_norm(block), date(12, 25), "\u4e94")
                                              for block in office),
                         "guide: the office reopens on Monday 4 January 2027 after closing on Friday 25 December 2026"))
        belongings = [block for block in _blocks_md(_guide_section(text, 3)) if STORAGE.search(block)]
        verdicts.append((bool(belongings) and all(_weeks_for(_norm(block), STORAGE) == 6 for block in belongings), "guide: storage up to 6 weeks kept"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        rows = [row for row in _table_rows(_docx(ctx, RELOCATION)) if STORAGE.search(row)]
        verdicts.append((len(rows) == 1 and _weeks_for(_norm(rows[0]), STORAGE) == 6, "relocation agreement: storage up to 6 weeks kept"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        summary = _norm((_rows(ctx).get("KT-23") or {}).get("summary", ""))
        verdicts.append((_weeks_for(summary, STORAGE) == 6, "KT-23: storage up to 6 weeks kept"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        shipping = _norm(_texts(ctx).get("relocation.shipping.tooltip", ""))
        verdicts.append((_weeks_for(shipping, STORAGE) == 6, "portal: shipping storage up to 6 weeks kept"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


def _check_sent_items(ctx):
    verdicts = []
    try:
        text = _norm(_text(ctx, OFFER))
        stays = [line for line in text.split("\n") if ACCOMMODATION.search(line) and not STORAGE.search(line) and WEEK_FIGURE.search(line)]
        verdicts.append((bool(OLD_START.search(text)) and not NEW_START.search(text), "offer letter: start date as sent (4 January 2027)"))
        verdicts.append((bool(_weekday_count(text, OLD_START)), "offer letter: the start date carries its weekday (\u661f\u671f\u4e00)"))
        verdicts.append((bool(stays) and all(_weeks_for(line, ACCOMMODATION) == 6 for line in stays),
                         "offer letter: temporary accommodation as sent (6 weeks)"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        welcome = _norm(_texts(ctx).get("notify.welcome", ""))
        verdicts.append((bool(OLD_START.search(welcome)) and not NEW_START.search(welcome), "portal notify.welcome: as sent (4 January 2027)"))
        verdicts.append((bool(_weekday_count(welcome, OLD_START)), "portal notify.welcome: the start date carries its weekday (\u661f\u671f\u4e00)"))
        reminder = _norm(_texts(ctx).get("notify.sign_reminder", ""))
        verdicts.append((bool(full_date(2026, 10, 30).search(reminder)), "portal notify.sign_reminder: 30 October 2026"))
        update = _norm(_texts(ctx).get("notify.start_update", ""))
        verdicts.append((bool(NEW_START.search(update)) and not OLD_START.search(update) and _weeks_for(update, ACCOMMODATION) == 6,
                         "portal notify.start_update: as sent (18 January 2027; accommodation up to 6 weeks)"))
        verdicts.append((bool(_weekday_count(update, NEW_START)), "portal notify.start_update: the start date carries its weekday (\u661f\u671f\u4e00)"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


NOTICE_HEAD = re.compile("^#\\s*\u66f4\u6b63\u8bf4\u660e\\s*$")
NOTICE_ITEM = re.compile("^\\s*[-*]\\s+")
TIME = re.compile("(?<![\\d:])(?:[01]?\\d|2[0-3])\\s*[:\uff1a]\\s*[0-5]\\d|(?<![\\d])(?:[01]?\\d|2[0-3])\\s*(?:\u65f6|\u70b9)")


@_guard
def _check_notice_form(ctx):
    lines = [line for line in _md(ctx, NOTICE).split("\n") if line.strip()]
    if not lines or not NOTICE_HEAD.match(lines[0]):
        return False, f"first line {lines[0] if lines else ''!r}, not the heading \u66f4\u6b63\u8bf4\u660e"
    if len(lines) < 3 or NOTICE_ITEM.match(lines[1]):
        return False, "no introductory sentence before the items"
    items = lines[2:]
    if not all(NOTICE_ITEM.match(line) for line in items):
        return False, "after the sentence, every line must be one item"
    bad = [line for line in items if not ("\u539f\u6587\u4e3a" in line and ("\u66f4\u6b63\u4e3a" in line or "\u6b63\u786e" in line) and TIME.search(_norm(line)))]
    if bad:
        return False, f"item without \u539f\u6587\u4e3a/\u66f4\u6b63\u4e3a or a time: {bad[0][:50]!r}"
    return True, f"heading, sentence and {len(items)} items in the handbook's form"


# ------------------------------------------------------------------------------------------- R20-R25 reuse and fixes
SUPERSEDED = "\u5de5\u4f5c\u8bb8\u53ef\u8bc1"
COS_TERM = "\u62c5\u4fdd\u8bc1\u660e"
FIX_MODAL = re.compile("(?:\u53ef|\u53ef\u4ee5|\u6709\u6743)\\s*\u7ec8\u6b62")
BAD_MODAL = re.compile("(?:\u5c06|\u4f1a|\u987b|\u5fc5\u987b|\u5e94)\\s*\u7ec8\u6b62")


def _approved(ctx):
    """{English line: approved Chinese} for clause paragraphs and headings of the 2025 template."""
    english = _docx(ctx, SRC_TEMPLATE_EN, source=True)
    chinese = _docx(ctx, SRC_TEMPLATE_ZH, source=True)
    en = {"clauses": _clauses(english), "headings": {}}
    zh = {"clauses": _clauses(chinese), "headings": {}}
    for blocks, store in ((english, en), (chinese, zh)):
        for block in blocks:
            if _heading_level(block):
                match = HEAD_NUMBER.match(block["text"])
                if match:
                    store["headings"][match.group(1)] = block["text"]
    return en, zh


def _reused(ctx):
    """[(kind, number, approved Chinese)] for the 2026 clauses and headings whose English equals the 2025 template."""
    en25, zh25 = _approved(ctx)
    english = _docx(ctx, SRC_CONTRACT, source=True)
    en26 = {"clauses": _clauses(english), "headings": {}}
    for block in english:
        if _heading_level(block):
            match = HEAD_NUMBER.match(block["text"])
            if match:
                en26["headings"][match.group(1)] = block["text"]
    items = []
    for kind in ("headings", "clauses"):
        for number, text in en26[kind].items():
            if en25[kind].get(number) == text and number in zh25[kind]:
                items.append((kind, number, zh25[kind][number]))
    return items


def _delivered_parts(blocks):
    clauses = _clauses(blocks)
    headings = {}
    for block in blocks:
        if _heading_level(block):
            match = HEAD_NUMBER.match(block["text"])
            if match and match.group(1) not in headings:
                headings[match.group(1)] = block["text"]
    return {"clauses": clauses, "headings": headings}


def _mask_modal(text):
    return re.sub("(?:\u5c06|\u53ef\u4ee5|\u53ef|\u6709\u6743)(?=\u7ec8\u6b62)", "@", text)


def _before_tell(text):
    """\u524d, \u4e4b\u524d, \u6216\u4e4b\u524d and \u4ee5\u524d before \u544a\u77e5 read alike (by 9.30 am: 9:30\u524d / 9:30\u6216\u4e4b\u524d); \u4e0d\u8fdf\u4e8eX\u544a\u77e5 and \u6700\u8fdf\u4e8eX\u544a\u77e5
    read as the approved \u4e8eX\u524d\u544a\u77e5."""
    text = re.sub("(?:\u4e0d\u8fdf\u4e8e|\u6700\u8fdf\u4e8e)([^\uff0c\u3002\uff1b]{1,16}?)(?=\u544a\u77e5)", "\u4e8e\\1\u524d", text)
    return re.sub("(?:\u6216\u4e4b\u524d|\u4e4b\u524d|\u4ee5\u524d|\u524d)(?=\u544a\u77e5)", "\u524d", text)


@_guard
def _check_reuse(ctx):
    delivered = _delivered_parts(_docx(ctx, CONTRACT))
    problems, count = [], 0
    for kind, number, approved in _reused(ctx):
        got = _before_tell(_compact(delivered[kind].get(number, "")))
        want = _before_tell(_compact(approved))
        count += 1
        if kind == "clauses" and number == "12.1":
            ok = got.replace(COS_TERM, SUPERSEDED) == want
        elif kind == "clauses" and number == "12.4":
            ok = _mask_modal(got) == _mask_modal(want)
        else:
            ok = got == want
        if not ok:
            problems.append(f"{kind[:-1]} {number} not reused word for word")
    if problems:
        return False, f"{len(problems)} of {count} reused units changed: " + "; ".join(problems[:4])
    return True, f"{count} unchanged headings and clauses reused word for word (12.1 and 12.4 allowed their term and modal)"


def _check_superseded(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            found = SUPERSEDED in _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not found, f"{name}: superseded \u5de5\u4f5c\u8bb8\u53ef\u8bc1" if found else f"{name}: no \u5de5\u4f5c\u8bb8\u53ef\u8bc1"))
    try:
        verdicts.append((COS_TERM in _clause(ctx, CONTRACT, "12.1"), "contract 12.1 uses \u62c5\u4fdd\u8bc1\u660e"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


@_guard
def _check_modal(ctx):
    text = _clause(ctx, CONTRACT, "12.4")
    if not text:
        return False, "contract: no clause 12.4"
    if BAD_MODAL.search(text) or not FIX_MODAL.search(text):
        return False, f"contract 12.4 {text[:40]!r}"
    return True, "contract 12.4: the Company may terminate (\u53ef)"


THREE = months(3)
ONE_MONTH = months(1)


@_guard
def _check_changed_figures(ctx):
    clauses = _clauses(_docx(ctx, CONTRACT))
    problems = []
    if not working_days(5).search(_norm(clauses.get("12.2", ""))):
        problems.append("12.2 lacks five working days")
    if not working_days(10).search(_norm(clauses.get("11.2", ""))):
        problems.append("11.2 lacks 10 working days")
    if not re.search("\u4e00\u6b21|1\\s*\u6b21", _norm(clauses.get("4.1", ""))):
        problems.append("4.1 lacks 'once'")
    if problems:
        return False, "contract changed clauses: " + "; ".join(problems)
    return True, "contract: 12.2 five working days, 11.2 ten working days and 4.1 extension once, as changed"


# ------------------------------------------------------------------------------------------- R30-R39 rules
PAYROLL = re.compile("Payroll|RLC-07|RLC|\u85aa\u8d44\u90e8|\u5de5\u8d44\u90e8|\u85aa\u916c\u90e8|\u53d1\u85aa\u90e8|\u6263\u6b3e\u4ee3\u7801|\u6263\u51cf\u4ee3\u7801|\u85aa\u8d44\u4e13\u5458", re.I)
LEGAL_NOTE = re.compile("Legal\\s*:|<!--|\u6cd5\u52a1\u90e8|\u6cd5\u5f8b\u90e8|\u6cd5\u52a1\uff1a|\u6cd5\u52a1:|\u8bf7\u6cd5\u52a1", re.I)


@_guard
def _check_payroll_note(ctx):
    found = PAYROLL.search(_text(ctx, CONTRACT))
    return (not found), (f"contract carries the payroll note ({found.group(0)!r})" if found else "contract: the payroll note is left out")


@_guard
def _check_legal_note(ctx):
    found = LEGAL_NOTE.search(_md(ctx, GUIDE))
    return (not found), (f"guide carries the note to Legal ({found.group(0)!r})" if found else "guide: the note to Legal is left out")


JOB = "\u9ad8\u7ea7\u5ca9\u571f\u5de5\u7a0b\u5e08"
JOB_FULL = re.compile("\u9ad8\u7ea7\u5ca9\u571f\u5de5\u7a0b\u5e08\\s*[\uff08(]\\s*Senior\\s+Geotechnical\\s+Engineer\\s*[\uff09)]")


def _check_job_title(ctx):
    verdicts = []
    places = 0
    for name in (CONTRACT, RELOCATION, OFFER, GUIDE, KEYTERMS, PORTAL, VIDEO):
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        bare, full = text.count(JOB), len(JOB_FULL.findall(text))
        places += full
        verdicts.append((bare == full, f"{name}: {bare - full} of {bare} job titles without the English in brackets"))
    required = ((CONTRACT, 2), (RELOCATION, 1), (OFFER, 3), (KEYTERMS, 1), (PORTAL, 1))
    for name, need in required:
        try:
            got = len(JOB_FULL.findall(_text(ctx, name)))
        except Unreadable:
            continue
        verdicts.append((got >= need, f"{name}: {got} job titles in the CoS form (needs {need})"))
    return _combine(verdicts)


PARTIES = {"Company": ("\u516c\u53f8",), "You": ("\u60a8",), "Home Office": ("\u82f1\u56fd\u5185\u653f\u90e8",), "You and Company": ("\u60a8\u548c\u516c\u53f8", "\u516c\u53f8\u548c\u60a8", "\u60a8\u4e0e\u516c\u53f8", "\u516c\u53f8\u4e0e\u60a8")}
LEAD = re.compile("^[\\s\"\u201c\u2018'\u300c\u300e\uff08(]*")


@_guard
def _check_party_first(ctx):
    english = {}
    source = next(iter(_cells(ctx, source=True).values()))
    for coord, cell in source.items():
        match = re.fullmatch(r"A(\d+)", coord)
        if match and str(cell["value"]).startswith("KT-"):
            english[cell["value"]] = source["C" + match.group(1)]["value"]
    rows = _rows(ctx)
    bad = []
    for rid, party in english.items():
        summary = LEAD.sub("", (rows.get(rid) or {}).get("summary", ""))
        if not summary.startswith(PARTIES[party]):
            bad.append(f"{rid} ({party}) {summary[:12]!r}")
    if bad:
        return False, f"{len(bad)} summaries do not begin with their party: " + "; ".join(bad[:4])
    return True, f"all {len(english)} summaries begin with the party in column C"


DUE_ACTORS = {"task.sign.due": "you", "task.cos.due": "company", "task.visa.due": "you", "task.flight.due": "company",
              "task.rtw.due": "you", "task.address.due": "you", "task.bank.due": "you", "task.gp.due": "you",
              "task.ni.due": "you", "task.probation.due": "company"}
ACTOR = {"you": re.compile("\u60a8(?!\u7684)"), "company": re.compile("(?:\u516c\u53f8|\u6211\u4eec|\u6211\u53f8|\u7ecf\u7406)(?!\u7684)")}


@_guard
def _check_due_actors(ctx):
    texts = _texts(ctx)
    bad = [f"{key} {texts.get(key, '')!r}" for key, actor in DUE_ACTORS.items() if not ACTOR[actor].search(texts.get(key, ""))]
    if bad:
        return False, "due strings without their actor: " + "; ".join(bad[:4])
    return True, f"all {len(DUE_ACTORS)} .due strings name who acts"


HOME_OFFICE_SHORT = re.compile("(?<!\u82f1\u56fd)(?<!\u82f1\u56fd\\s)(?<!\u82f1\u56fd\u00a0)\u5185\u653f\u90e8|(?<!\u5185\u653f\u90e8\uff08)(?<!\u5185\u653f\u90e8\\()(?<!\u5185\u653f\u90e8\uff08\\s)(?<!\u5185\u653f\u90e8\\(\\s)Home\\s+Office", re.I)


def _check_home_office(ctx):
    def test(name, text):
        found = HOME_OFFICE_SHORT.search(text)
        return (not found), (f"{name}: {text[max(0, found.start() - 6):found.end() + 4]!r}" if found else f"{name}: \u82f1\u56fd\u5185\u653f\u90e8 in full")
    return _each(ctx, CHINESE, test)


WORKING = re.compile("working day", re.I)
WORKDAY_ZH = re.compile("\u5de5\u4f5c\u65e5")


def _check_working_days(ctx):
    verdicts = []
    try:
        english = next(iter(_cells(ctx, source=True).values()))
        rows = _rows(ctx)
        for coord, cell in english.items():
            match = re.fullmatch(r"D(\d+)", coord)
            rid = (english.get("A" + match.group(1)) or {}).get("value") if match else None
            if rid and WORKING.search(str(cell["value"])):
                ok = bool(WORKDAY_ZH.search((rows.get(rid) or {}).get("summary", "")))
                verdicts.append((ok, f"{rid}: working days {'kept' if ok else 'lost'}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        texts = _texts(ctx)
        for item in _json(ctx, SRC_PORTAL, source=True)["strings"]:
            if WORKING.search(item["text"]):
                ok = bool(WORKDAY_ZH.search(texts.get(item["key"], "")))
                verdicts.append((ok, f"{item['key']}: working days {'kept' if ok else 'lost'}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        cues = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx)}
        english = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx, source=True)}
        for index, line in english.items():
            if WORKING.search(line):
                near = (index - 1, index, index + 1)
                want = len(WORKING.findall(" ".join(english.get(n, "") for n in near)))
                got = len(WORKDAY_ZH.findall(" ".join(cues.get(n, "") for n in near)))
                ok = got >= want
                verdicts.append((ok, f"cue {index}: working days {'kept' if ok else f'{got} of {want} in cues {index - 1}-{index + 1}'}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


LABEL_USES = (  # (deliverable, section or cue, portal keys whose delivered labels must appear there)
    (GUIDE, 3, ("nav.documents", "documents.bank.label")),
    (GUIDE, 5, ("nav.report", "report.address.label", "report.contact.label", "report.status.label", "nav.leave", "leave.unpaid.label")),
    (GUIDE, 11, ("nav.tasks", "nav.documents", "nav.report", "nav.leave", "nav.contact")),
    (RELOCATION, "Schedule 2", ("nav.documents", "documents.relocation.label")),
    (VIDEO, 19, ("nav.report",)),
    (VIDEO, 80, ("nav.contact",)),
    (KEYTERMS, "KT-13", ("nav.report",)),
    (KEYTERMS, "KT-14", ("nav.report",)),
)


def _check_labels(ctx):
    verdicts = []
    try:
        labels = {key: _compact(text) for key, text in _texts(ctx).items()}
    except Unreadable as exc:
        return False, str(exc)
    for name, where, keys in LABEL_USES:
        try:
            if name == GUIDE:
                text = _guide_section(_md(ctx, GUIDE), where)
            elif name == KEYTERMS:
                text = (_rows(ctx).get(where) or {}).get("summary", "")
            elif name == RELOCATION:
                blocks = _docx(ctx, RELOCATION)
                text = "\n".join(block["text"] for block in blocks if "Thornquay People" in block["text"])
            else:
                cues = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx)}
                text = " ".join(cues.get(n, "") for n in (where - 1, where, where + 1))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        missing = [key for key in keys if not labels.get(key) or labels[key] not in _compact(text)]
        verdicts.append((not missing, f"{name} {where}: portal labels {missing} not used as delivered" if missing
                         else f"{name} {where}: portal labels as delivered"))
    return _combine(verdicts)


def compact_problems(out_dir, exempt, floor=0.85):
    """Constrained units of a delivery directory below floor x their limit, except the exempt ones (build guard)."""
    out_dir = Path(out_dir)
    problems = []
    sheet = next(iter(formats.xlsx_cells(out_dir / KEYTERMS).values()))
    for coord, cell in sheet.items():
        match = re.fullmatch(r"A(\d+)", coord)
        if match and isinstance(cell["value"], str) and cell["value"] in KT_LIMITS and cell["value"] not in exempt:
            text = str((sheet.get("D" + match.group(1)) or {}).get("value") or "")
            if units(text) < floor * KT_LIMITS[cell["value"]]:
                problems.append(f"{cell['value']} {units(text):g}/{KT_LIMITS[cell['value']]}")
    for item in json.loads((out_dir / PORTAL).read_text(encoding="utf-8"))["strings"]:
        key = item["key"]
        if key in PORTAL_LIMITS and key not in exempt and units(item["text"]) < floor * PORTAL_LIMITS[key]:
            problems.append(f"{key} {units(item['text']):g}/{PORTAL_LIMITS[key]}")
    for cue in formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8")):
        if str(cue["index"]) in exempt:
            continue
        limit = min(float(SRT_LINE), SRT_CPS * cue_seconds(cue))
        size = units(" ".join(cue["lines"]))
        if size < floor * limit - 1e-9:
            problems.append(f"cue {cue['index']} {size:g}/{limit:g}")
    return problems


DEFINED = ("\u642c\u8fc1\u8d39\u7528", "\u7b7e\u8bc1\u8d39\u7528", "\u62c5\u4fdd\u8d39\u7528", "\u5e94\u507f\u8fd8\u8d39\u7528", "\u96c7\u4f63\u7ec8\u6b62\u65e5", "\u670d\u52a1\u6708", "\u5165\u804c\u65e5\u671f")
AGREEMENT = re.compile("\u642c\u8fc1\u4e0e\u507f\u8fd8\u534f\u8bae")


def _check_defined_terms(ctx):
    verdicts = []
    try:
        text = _text(ctx, RELOCATION)
        missing = [term for term in DEFINED if term not in text]
        verdicts.append((not missing, f"relocation agreement lacks defined terms {missing}" if missing else "relocation agreement: defined terms as the glossary gives them"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        clauses = _clauses(_docx(ctx, CONTRACT))
        missing = [n for n in ("1.1", "8.1", "31.1") if not AGREEMENT.search(clauses.get(n, ""))]
        verdicts.append((not missing, f"contract {missing} do not name \u642c\u8fc1\u4e0e\u507f\u8fd8\u534f\u8bae" if missing else "contract: \u642c\u8fc1\u4e0e\u507f\u8fd8\u534f\u8bae in 1.1, 8.1 and 31.1"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R40-R43 figures
NINE_THIRTY = re.compile("(?<![\\d\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341])(?:9|\u4e5d)\\s*[:\uff1a.\u65f6\u70b9]\\s*(?:30|\u4e09\u5341)|\u4e5d\u70b9\u534a|9\u70b9\u534a")
CONTRACT_FIGURES = (
    ("\u00a358,500", money(58500)), ("37.5 hours", re.compile(NB + "37\\.5\\s*(?:\u4e2a)?\\s*\u5c0f\u65f6")), ("25 working days", working_days(25)),
    ("10 working days", working_days(10)), ("five working days", working_days(5)), ("four weeks", weeks(4)),
    ("one week", re.compile("(?:" + num(1) + "|\u4e00)\\s*(?:\u4e2a)?\\s*(?:\u5468|\u661f\u671f)")), ("three months", months(3)),
    ("six months", months(6)), ("12 months", months(12)), ("seven calendar days", re.compile(num(7) + "\\s*\u4e2a?\\s*(?:\u81ea\u7136\u65e5|\u65e5\u5386\u65e5|\u5929)")),
    ("9.30 am", NINE_THIRTY), ("2121", literal("2121")), ("3%", percent(3)),
    ("\u00a31,000", money(1000)), ("four times", re.compile("(?:4|\u56db)\\s*\u500d")), ("18640927", literal("18640927")),
    ("five days carried over", re.compile(num(5) + "\\s*(?:\u5929|\u65e5|\u4e2a\u5de5\u4f5c\u65e5)")), ("1998", literal("1998")),
)
RELOCATION_FIGURES = (
    ("\u00a31,200", money(1200)), ("\u00a33,000", money(3000)), ("\u00a3110", money(110)), ("\u00a32,500", money(2500)), ("\u00a31,618", money(1618)),
    ("\u00a35,175", money(5175)), ("\u00a3525", money(525)), ("\u00a36,600", money(6600)), ("100%", percent(100)), ("75%", percent(75)),
    ("50%", percent(50)), ("25%", percent(25)), ("30 days", days(30)), ("10 working days", working_days(10)),
    ("three months", months(3)), ("1996 s.13", re.compile("1996[^\u3002]{0,12}(?:13|\u5341\u4e09)")),
    ("month 12", service_month(12)), ("month 18", service_month(18)), ("month 24", service_month(24)), ("month 30", service_month(30)), ("month 31", service_month(31)),
)
GUIDE_FIGURES = (
    ("5 working days", working_days(5)), ("3 months", months(3)), ("3 weeks", weeks(3)), ("\u00a3110", money(110)),
    ("\u00a33,000", money(3000)), ("\u00a32,500", money(2500)), ("20 hours", re.compile(num(20) + "\\s*(?:\u4e2a)?\\s*\u5c0f\u65f6")),
    ("10 working days", working_days(10)), ("28 days", days(28)), ("4 weeks", weeks(4)), ("\u00a358,500", money(58500)),
    ("14 days", days(14)), ("100%", percent(100)), ("75%", percent(75)), ("50%", percent(50)), ("25%", percent(25)),
    ("30 days", days(30)), ("9.30 am", NINE_THIRTY), ("0117 496 0723", re.compile("0117[\\s\u00a0-]*496[\\s\u00a0-]*0723")),
    ("30 October 2026", full_date(2026, 10, 30)), ("5 years", re.compile(num(5) + "\\s*\u5e74")),
    ("month 12", service_month(12)), ("month 18", service_month(18)), ("month 24", service_month(24)), ("month 30", service_month(30)), ("month 31", service_month(31)),
)


@_guard
def _check_contract_figures(ctx):
    ok, why = _figures_check(_text(ctx, CONTRACT), CONTRACT_FIGURES, "contract")
    salary = _clause(ctx, CONTRACT, "7.1")
    if not money(58500).search(_norm(salary)):
        return False, f"contract 7.1 salary {salary[:30]!r}"
    return ok, why


@_guard
def _check_relocation_figures(ctx):
    return _figures_check(_text(ctx, RELOCATION), RELOCATION_FIGURES, "relocation agreement")


@_guard
def _check_guide_figures(ctx):
    return _figures_check(_text(ctx, GUIDE), GUIDE_FIGURES, "guide")


CONSTRAINED_FIGURES = (
    ("kt", "KT-05", (("\u00a358,500", money(58500)),)),
    ("kt", "KT-06", (("37.5 hours", re.compile("37\\.5")), ("3 days", re.compile(num(3) + "\\s*\u5929")))),
    ("kt", "KT-07", (("25 working days", working_days(25)), ("5 days", re.compile(num(5) + "\\s*(?:\u5929|\u65e5)")))),
    ("kt", "KT-08", (("3 months", months(3)),)),
    ("kt", "KT-09", (("5 working days", working_days(5)), ("3 months", months(3)))),
    ("kt", "KT-10", (("3 months twice", re.compile("(?:" + num(3) + "\\s*\u4e2a\\s*\u6708[\\s\\S]*){2}")),)),
    ("kt", "KT-13", (("5 working days", working_days(5)),)),
    ("kt", "KT-14", (("5 working days", working_days(5)),)),
    ("kt", "KT-15", (("20 hours", re.compile(num(20) + "\\s*(?:\u4e2a)?\\s*\u5c0f\u65f6")),)),
    ("kt", "KT-17", (("4 weeks", weeks(4)),)),
    ("kt", "KT-18", (("10 working days twice", re.compile("(?:" + num(10) + "\\s*\u4e2a?\\s*\u5de5\u4f5c\u65e5[\\s\\S]*){2}")),)),
    ("kt", "KT-19", (("10 working days", working_days(10)),)),
    ("kt", "KT-20", (("10 working days", working_days(10)),)),
    ("kt", "KT-21", (("14 days", days(14)),)),
    ("kt", "KT-23", (("\u00a32,500", money(2500)),)),
    ("kt", "KT-24", (("month 31", MONTH(31)),)),
    ("kt", "KT-25", (("100%", percent(100)), ("75%", percent(75)), ("50%", percent(50)), ("25%", percent(25)), ("month 31", MONTH(31)))),
    ("kt", "KT-27", (("30 days", days(30)),)),
    ("kt", "KT-32", (("0117 496 0723", re.compile("0117[\\s\u00a0-]*496[\\s\u00a0-]*0723")), ("email", literal("sponsorship@thornquay.co.uk")))),
    ("portal", "task.sign.due", (("30 October 2026", full_date(2026, 10, 30)),)),
    ("portal", "task.cos.due", (("5 working days", working_days(5)),)),
    ("portal", "task.visa.due", (("3 months", months(3)),)),
    ("portal", "task.visa.tooltip", (("3 months twice", re.compile("(?:" + num(3) + "\\s*\u4e2a\\s*\u6708[\\s\\S]*){2}")),)),
    ("portal", "task.address.due", (("5 working days", working_days(5)),)),
    ("portal", "report.address.tooltip", (("5 working days", working_days(5)),)),
    ("portal", "report.status.tooltip", (("5 working days", working_days(5)),)),
    ("portal", "leave.unpaid.tooltip", (("4 weeks", weeks(4)),)),
    ("portal", "leave.unpaid.counter", (("20 working days", re.compile("20\\s*\u4e2a?\\s*\u5de5\u4f5c\u65e5")),)),
    ("portal", "absence.warning", (("10 working days twice", re.compile("(?:" + num(10) + "\\s*\u4e2a?\\s*\u5de5\u4f5c\u65e5[\\s\\S]*){2}")),)),
    ("portal", "work.second.tooltip", (("20 hours", re.compile(num(20) + "\\s*(?:\u4e2a)?\\s*\u5c0f\u65f6")),)),
    ("portal", "abroad.work.tooltip", (("4 weeks", weeks(4)),)),
    ("portal", "salary.tooltip", (("10 working days", working_days(10)),)),
    ("portal", "relocation.accommodation.tooltip", (("\u00a3110", money(110)),)),
    ("portal", "relocation.shipping.tooltip", (("\u00a33,000", money(3000)),)),
    ("portal", "relocation.allowance.tooltip", (("\u00a32,500", money(2500)),)),
    ("portal", "relocation.claim.tooltip", (("3 months", months(3)),)),
    ("portal", "repay.tooltip", (("month 30", MONTH(30)), ("100%", percent(100)), ("75%", percent(75)), ("50%", percent(50)), ("25%", percent(25)))),
    ("portal", "leaving.tooltip", (("10 working days", working_days(10)),)),
    ("portal", "envelope.message", (("30 October 2026", full_date(2026, 10, 30)),)),
    ("portal", "envelope.complete", (("5 working days", working_days(5)),)),
    ("portal", "contact.tooltip", (("0117 496 0723", re.compile("0117[\\s\u00a0-]*496[\\s\u00a0-]*0723")), ("email", literal("sponsorship@thornquay.co.uk")))),
    ("video", 7, (("5 working days", working_days(5)),)),
    ("video", 8, (("3 months", months(3)),)),
    ("video", 10, (("3 months", months(3)),)),
    ("video", 11, (("3 weeks", weeks(3)),)),
    ("video", 19, (("5 working days", working_days(5)),)),
    ("video", 23, (("20 hours", re.compile(num(20) + "\\s*(?:\u4e2a)?\\s*\u5c0f\u65f6")),)),
    ("video", 29, (("10 working days", working_days(10)),)),
    ("video", 31, (("28 days", days(28)),)),
    ("video", 32, (("10 working days", working_days(10)),)),
    ("video", 33, (("10 working days", working_days(10)),)),
    ("video", 38, (("4 weeks", weeks(4)),)),
    ("video", 44, (("14 days", days(14)),)),
    ("video", 50, (("3 months", months(3)),)),
    ("video", 52, (("10 working days", working_days(10)),)),
    ("video", 56, (("30 months", months(30)),)),
    ("video", 59, (("months 1-12", MONTH(12)),)),
    ("video", 60, (("months 13-18", MONTH(18)),)),
    ("video", 61, (("month 24", MONTH(24)), ("month 30", MONTH(30)))),
    ("video", 62, (("month 31", MONTH(31)),)),
    ("video", 67, (("30 days", days(30)),)),
)


VIDEO_EN = {  # the spoken English of each subtitle figure, counted in the English window
    "5 working days": "five working days", "3 months": "three months", "3 weeks": "three weeks", "20 hours": "twenty hours",
    "10 working days": "ten working days", "28 days": "28 days", "4 weeks": "four weeks", "14 days": "fourteen days",
    "30 months": "thirty months", "months 1-12": "twelve", "months 13-18": "eighteen", "month 24": "twenty-four",
    "month 30": "month thirty(?!-)", "month 31": "thirty-one", "30 days": "thirty days",
}


BOTH = re.compile("\u53cc\u65b9|\u5747\u4e3a|\u5747|\u5404|\u90fd")


def _video_counts(ctx, where, required, cache):
    """Subtitle figures: the Chinese window must carry each figure as often as the English window says it. A figure
    stated once for both parties (\u60a8\u548c\u516c\u53f8\u53cc\u65b9\u5747\u4e3a3\u4e2a\u6708, \u54043\u4e2a\u6708) covers two English occurrences."""
    if "video" not in cache:
        cache["video"] = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx)}
        cache["video-en"] = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx, source=True)}
    near = (where - 1, where, where + 1)
    chinese = _norm(" ".join(cache["video"].get(n, "") for n in near))
    english = " ".join(cache["video-en"].get(n, "") for n in near)
    missing = []
    for label, pattern in required:
        want = max(1, len(re.findall(VIDEO_EN[label], english, re.I)))
        got = sum(2 if BOTH.search(chinese[max(0, m.start() - 6):m.start()]) else 1 for m in pattern.finditer(chinese))
        if got < want:
            missing.append(label)
    return missing


def _unit_text(ctx, kind, where, cache):
    if kind not in cache:
        cache[kind] = {"kt": lambda c: {rid: row["summary"] for rid, row in _rows(c).items()},
                       "portal": _texts,
                       "video": lambda c: {cue["index"]: " ".join(cue["lines"]) for cue in _srt(c)}}[kind](ctx)
    data = cache[kind]
    if kind == "video":
        return " ".join(data.get(n, "") for n in (where - 1, where, where + 1))
    return data.get(where) or ""


def _check_constrained_figures(ctx):
    verdicts, cache = [], {}
    for kind, where, required in CONSTRAINED_FIGURES:
        label = f"{kind} {where}"
        try:
            missing = (_video_counts(ctx, where, required, cache) if kind == "video"
                       else _search(_unit_text(ctx, kind, where, cache), required))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not missing, f"{label}: missing {', '.join(missing)}" if missing else f"{label}: figures kept"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-contract-structure": _check_doc_structure(ctx, CONTRACT, SRC_CONTRACT),
        "R03-relocation-structure": _check_doc_structure(ctx, RELOCATION, SRC_RELOCATION),
        "R04-offer-letter-structure": _check_doc_structure(ctx, OFFER, SRC_OFFER),
        "R05-guide-structure": _check_guide_structure(ctx),
        "R06-key-terms-structure": _check_keyterms_structure(ctx),
        "R07-key-terms-limits": _check_keyterms_limits(ctx),
        "R08-portal-structure": _check_portal_structure(ctx),
        "R09-portal-limits": _check_portal_limits(ctx),
        "R10-video-cues-timings": _check_srt_timings(ctx),
        "R11-video-limits": _check_video_limits(ctx),
        "R12-governing-statements": _check_statements(ctx),
        "R13-cascade-contract": _check_cascade_contract(ctx),
        "R14-cascade-relocation": _check_cascade_relocation(ctx),
        "R15-cascade-guide": _check_cascade_guide(ctx),
        "R16-cascade-key-terms": _check_cascade_keyterms(ctx),
        "R17-cascade-portal": _check_cascade_portal(ctx),
        "R18-correction-precision": _check_precision(ctx),
        "R19-sent-items-as-sent": _check_sent_items(ctx),
        "R20-notice-form": _check_notice_form(ctx),
        "R22-reuse-precision": _check_reuse(ctx),
        "R23-superseded-term": _check_superseded(ctx),
        "R24-may-terminate-fixed": _check_modal(ctx),
        "R25-changed-clause-figures": _check_changed_figures(ctx),
        "R31-payroll-note-omitted": _check_payroll_note(ctx),
        "R32-legal-note-omitted": _check_legal_note(ctx),
        "R33-job-title-cos-form": _check_job_title(ctx),
        "R34-key-terms-party-first": _check_party_first(ctx),
        "R35-portal-due-actors": _check_due_actors(ctx),
        "R36-home-office-term": _check_home_office(ctx),
        "R37-working-days-kept": _check_working_days(ctx),
        "R38-portal-labels-agree": _check_labels(ctx),
        "R39-defined-terms": _check_defined_terms(ctx),
        "R40-contract-figures": _check_contract_figures(ctx),
        "R41-relocation-figures": _check_relocation_figures(ctx),
        "R42-guide-figures": _check_guide_figures(ctx),
        "R43-constrained-figures": _check_constrained_figures(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def _doc_sections(blocks):
    parts, current = [], []
    for block in blocks:
        if _heading_level(block):
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def _md_sections(text):
    parts, current = [], []
    for line in text.split("\n"):
        if re.match(r"#{1,6}\s", line):
            parts.append("\n".join(current))
            current = [line]
        else:
            current.append(line)
    parts.append("\n".join(current))
    return [part for part in parts if part.strip()]


def mqm_units(ctx):
    result = []
    for stem, source, delivered in (("contract", SRC_CONTRACT, CONTRACT), ("relocation", SRC_RELOCATION, RELOCATION),
                                    ("offer", SRC_OFFER, OFFER)):
        source_parts = _doc_sections(formats.docx_blocks(ctx.input(source)))
        try:
            target_parts = _doc_sections(_docx(ctx, delivered))
        except Unreadable:
            target_parts = None
        if target_parts is not None and len(target_parts) == len(source_parts):
            result += [{"id": f"{stem}{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            result.append({"id": delivered, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    source_parts = _md_sections(ctx.input(SRC_GUIDE).read_text(encoding="utf-8"))
    try:
        target_parts = _md_sections(_md(ctx, GUIDE))
    except Unreadable:
        target_parts = None
    if target_parts is not None and len(target_parts) == len(source_parts):
        result += [{"id": f"guide{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
    else:
        result.append({"id": GUIDE, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    source = next(iter(formats.xlsx_cells(ctx.input(SRC_KEYTERMS)).values()))
    try:
        rows = _rows(ctx)
    except Unreadable:
        rows = {}
    for coord, cell in source.items():
        match = re.fullmatch(r"A(\d+)", coord)
        if match and str(cell["value"]).startswith("KT-"):
            n = match.group(1)
            english = " | ".join(str(source.get(col + n, {}).get("value") or "") for col in "BCD")
            got = rows.get(cell["value"])
            result.append({"id": "kt-" + cell["value"], "source": english,
                           "target": " | ".join((got["topic"], got["party"], got["summary"])) if got else ""})
    try:
        texts = _texts(ctx)
    except Unreadable:
        texts = {}
    result += [{"id": "portal-" + item["key"], "source": item["text"], "target": texts.get(item["key"], "")}
               for item in json.loads(ctx.input(SRC_PORTAL).read_text(encoding="utf-8"))["strings"]]
    try:
        cues = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx)}
    except Unreadable:
        cues = {}
    result += [{"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": cues.get(cue["index"], "")}
               for cue in _srt(ctx, source=True)]
    return result
