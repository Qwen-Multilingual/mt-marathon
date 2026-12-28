"""Deterministic checks and MQM unit alignment for estate-admin-en-zh.

Two counting rules are implemented once here, as the client's style guide (style/style-guide.en.docx section 6) states them:
sms_units() for text messages (UCS-2 code units, single segment of 70, signature included) and columns() for the client
portal and the estate accounts (display columns: East Asian wide and full-width characters 2, every other character 1).
build.py enforces the same limits on the golden package and the alternatives.
Non-ASCII characters in patterns are written as escapes.
"""
import json
import re
import unicodedata
from pathlib import Path

from tools.mtm import formats

LETTERS = "beneficiary-letters.zh-CN.docx"
WILL = "will-extract.zh-CN.docx"
ACCOUNTS = "estate-accounts.zh-CN.xlsx"
EXPLAINER = "variation-explainer.zh-CN.docx"
ENCLOSED = "enclosures.zh-CN.docx"
PORTAL = "portal-strings.zh-CN.json"
SMS = "sms-notices.zh-CN.json"
WECHAT = "wechat-notices.zh-CN.json"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (LETTERS, WILL, ACCOUNTS, EXPLAINER, ENCLOSED, PORTAL, SMS, WECHAT, QUERIES)
SRC_LETTERS = "letters/beneficiary-letters.en.docx"
SRC_WILL = "will/will-extract.en.docx"
SRC_ACCOUNTS = "accounts/interim-accounts-2026-10-29.en.xlsx"
SRC_EXPLAINER = "explainers/deed-of-variation.en.docx"
SRC_ENCLOSURES = ("enclosures/01-change-a-will-after-a-death.en.pdf", "enclosures/02-rules-on-giving-gifts.en.pdf",
                  "enclosures/03-dealing-with-the-estate.en.pdf", "enclosures/04-tax-on-what-you-inherit.en.pdf")
SRC_PORTAL = "portal/portal-strings.en.json"
SRC_SMS = "portal/sms-notices.en.json"
SRC_WECHAT = "portal/wechat-notices.en.json"

# ------------------------------------------------------------------------------------------- limits (style guide 6)
SMS_LIMIT = 70
SIGNATURE = "\u3010\u52a0\u7f57\u5f6d\u5c3c\u514b\u3011"  # 【加罗彭尼克】
PORTAL_LIMITS = {"banner": 200, "nav": 20, "status": 24, "button": 16, "title": 40, "body": 240, "checklist": 120,
                 "doc": 80, "msg": 120}
ACCOUNT_LIMITS = {"C": 60, "D": 20, "E": 120}  # Item, Status, Note
ACCOUNT_FIRST_ROW = 4


def columns(text):
    """Portal and accounts rule (style guide 6.2, 6.3): wide and full-width characters take 2 columns, others 1."""
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in text or "")


def sms_units(text):
    """SMS rule (style guide 6.1): UCS-2, every character one (UTF-16 code units)."""
    return len((text or "").encode("utf-16-le")) // 2


def portal_limit(key):
    head = key.split(".")[0]
    if head == "task":
        return PORTAL_LIMITS.get(key.rsplit(".", 1)[-1])
    return PORTAL_LIMITS.get(head)


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0d\uffe1",
                      "0123456789:.%-\u00a3")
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


def _docx(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        return formats.docx_blocks(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as DOCX: {type(exc).__name__}") from None


def _cells(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    try:
        sheets = formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None
    if not sheets:
        raise Unreadable(name + " has no sheet")
    return next(iter(sheets.values()))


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
    return {item.get("id"): item.get("text") if isinstance(item.get("text"), str) else ""
            for item in messages if isinstance(item, dict)}


def _wechat(ctx, source=False):
    data = _json(ctx, SRC_WECHAT if source else WECHAT, source)
    notices = data.get("notices") if isinstance(data, dict) else None
    if not isinstance(notices, list):
        raise Unreadable("WeChat file has no notices list")
    return data


def _wechat_values(data):
    """{'WX-01.thing1': value} for every field of every notice."""
    values = {}
    for item in data.get("notices") or []:
        if not isinstance(item, dict) or not isinstance(item.get("data"), dict):
            continue
        for key, field in item["data"].items():
            value = field.get("value") if isinstance(field, dict) else None
            values[f"{item.get('id')}.{key}"] = value if isinstance(value, str) else ""
    return values


def _text(ctx, name):
    if name.endswith(".docx"):
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == ACCOUNTS:
        return "\n".join(str(cell["value"]) for cell in _cells(ctx, name).values() if cell["value"] is not None)
    if name == PORTAL:
        return "\n".join(_portal(ctx).values())
    if name == SMS:
        return "\n".join(_sms(ctx).values())
    if name == WECHAT:
        return "\n".join(_wechat_values(_wechat(ctx)).values())
    return _md(ctx, name)


def _guard(function):
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


def _level(block):
    match = re.fullmatch(r"(?:Heading|\u6807\u9898)\s*(\d)", block.get("style") or "")
    return int(match.group(1)) if match else 0


SALUTATION = re.compile("^\\s*\u5c0a\u656c\u7684|^\\s*\u4eb2\u7231\u7684|^\\s*Dear\\b")


def _letters(blocks):
    """The three letters of the letters document: lists of blocks split at each Heading 1 (the subject line), or else at
    each salutation; the five letterhead and address blocks before a subject line or salutation belong to its letter."""
    starts = [index for index, block in enumerate(blocks) if _level(block) == 1]
    back = 6
    if len(starts) != 3:
        starts = [index for index, block in enumerate(blocks) if SALUTATION.match(block["text"])]
        back = 5
    if len(starts) != 3:
        return None
    bounds = [0] + [max(start - back, 0) for start in starts[1:]] + [len(blocks)]
    return [blocks[bounds[i]:bounds[i + 1]] for i in range(3)]


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<![\\d.,])"
NA = "(?![\\d]|[.,]\\d)"


def money(amount):
    """£12,345.67 / 12,345.67英镑 / 12345.67 英镑 / 1.2345万英镑 for a pound amount given as a string with commas (the currency
    form is R59's). 1.3.0 (hv-r2): the pence exactly as in the English (£1,846.2 no longer passes for £1,846.20)."""
    plain = amount.replace(",", "")
    whole, _, pence = plain.partition(".")
    grouped = "{:,}".format(int(whole))
    if pence:
        pence_part = re.escape("." + pence)
    else:
        pence_part = "(?:\\.00)?"
    number = "(?:" + re.escape(grouped) + "|" + re.escape(whole) + ")" + pence_part
    alternatives = ["\u00a3\\s*" + number + NA, NB + number + "\\s*(?:\u82f1\u9551|\u78c5|GBP)", "(?:GBP|\u82f1\u9551)\\s*" + number + NA]
    if not pence and int(whole) % 1000 == 0 and int(whole) >= 10000:
        wan = int(whole) / 10000
        wan_text = ("%g" % wan)
        alternatives.append(NB + re.escape(wan_text) + "\\s*\u4e07\\s*(?:\u82f1\u9551|\u78c5)")
    return re.compile("(?:" + "|".join(alternatives) + ")")


CN_DIGIT = "\u3007\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"  # \u3007\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d


def _cn_number(n):
    """Chinese numeral for 1-31 (\u5341, \u5341\u4e8c, \u4e8c\u5341, \u4e09\u5341\u4e00) as a regex fragment."""
    digits = "\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
    if n < 10:
        return digits[n - 1]
    tens, units = divmod(n, 10)
    return (digits[tens - 1] if tens > 1 else "") + "\u5341" + (digits[units - 1] if units else "")


def _cn_year(year):
    table = {str(d): ch for d, ch in zip(range(10), "\u3007\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d")}
    return "".join("[" + table[d] + ("\u96f6" if d == "0" else "") + "]" for d in str(year))


def cn_date(year, month, day):
    """A full date: 2026\u5e7411\u670830\u65e5 (spaces allowed), \u4e8c\u3007\u4e8c\u516d\u5e74\u5341\u4e00\u6708\u4e09\u5341\u65e5, or 2026-11-30 / 2026/11/30 / 2026.11.30."""
    arabic = f"(?<!\\d){year}\\s*\u5e74\\s*0?{month}\\s*\u6708\\s*0?{day}\\s*\u65e5"
    chinese = f"{_cn_year(year)}\\s*\u5e74\\s*{_cn_number(month)}\\s*\u6708\\s*{_cn_number(day)}\\s*\u65e5"
    iso = f"(?<!\\d){year}[-/.]0?{month}[-/.]0?{day}(?!\\d)"
    return re.compile(f"{arabic}|{chinese}|{iso}")


def md_date(month, day):
    """A date given without a year in a short unit (SMS): 12月10日 or 2026年12月10日."""
    return re.compile(f"(?<!\\d){month}\\s*\u6708\\s*{day}\\s*\u65e5")


def literal(text):
    return re.compile(re.escape(text))


def _missing(text, required, label):
    norm = _norm(text)
    missing = [name for name, pattern in required if not pattern.search(norm)]
    if missing:
        return False, f"{label}: missing or altered " + ", ".join(missing[:6])
    return True, f"{label}: all {len(required)} present"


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


# ------------------------------------------------------------------------------------------- R02, R03 structure
LIST_PARA = re.compile("^\\s*(?:[\u2022\u00b7\\-\u2013\u25cf\u25aa]|\\d+[.\u3001\uff0e)\uff09](?!\\d))\\s*")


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


def _check_doc_structure(ctx):
    verdicts = []
    for name, source in ((LETTERS, SRC_LETTERS), (WILL, SRC_WILL), (EXPLAINER, SRC_EXPLAINER)):
        try:
            got, want = _outline(_docx(ctx, name)), _outline(_docx(ctx, source, source=True))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        problems = [f"{key} {got[key]}; the English has {want[key]}" for key in want if got[key] != want[key]]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "headings, lists and tables as in the English")))
    return _combine(verdicts)


WILL_NUMBERS = ("2.1", "2.2", "2.3", "2.4", "4.1", "4.2", "4.3", "5.1", "5.2", "6.1", "6.2", "6.3", "6.4", "6.5")
CLAUSE_PREFIX = re.compile("^(?:\u7b2c\\s*)?(\\d\\.\\d)(?!\\d)")
HEADING_NUMBER = re.compile("^(?:\u7b2c\\s*)?([1-7\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03])(?:\\s*[.\u3001\uff0e\u6761]|\\s)")
HEADING_DIGIT = {ch: str(n) for n, ch in enumerate("\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03", 1)}


@_guard
def _check_will_numbering(ctx):
    blocks = _docx(ctx, WILL)
    clauses = [m.group(1) for block in blocks if not block["loc"].startswith("table")
               for m in [CLAUSE_PREFIX.match(_compact(block["text"]))] if m and not _level(block)]
    headings = [HEADING_DIGIT.get(m.group(1), m.group(1)) for block in blocks if _level(block)
                for m in [HEADING_NUMBER.match(_norm(block["text"]).strip())] if m]
    problems = []
    if tuple(clauses) != WILL_NUMBERS:
        problems.append(f"clause numbers {clauses}; the will has {list(WILL_NUMBERS)}")
    if headings != ["1", "2", "3", "4", "5", "6", "7"]:
        problems.append(f"numbered clause headings {headings}; the will has 1 to 7")
    if problems:
        return False, "will: " + "; ".join(problems)
    return True, "will: clause headings 1 to 7 and sub-clauses 2.1 to 6.5 numbered as in the original"


# ------------------------------------------------------------------------------------------- R04 enclosures
URLS = ("https://www.gov.uk/alter-a-will-after-a-death", "https://www.gov.uk/inheritance-tax/gifts",
        "https://www.gov.uk/probate-estate", "https://www.gov.uk/tax-property-money-shares-you-inherit")
FIRM_CN = "\u52a0\u7f57\u5f6d\u5c3c\u514b"
OPENING_FIRM = re.compile(FIRM_CN + "|Garrow\\s*Pennick", re.I)
OPENING_INFO = re.compile("\u53c2\u8003|\u53c2\u9605|\u53c2\u770b|\u4fe1\u606f|\u4e86\u89e3|\u77e5\u6089")  # 1.3.0 (hv-r2): \u53c2\u9605, \u53c2\u770b, \u77e5\u6089
OPENING_OFFICIAL = re.compile("\u6b63\u5f0f|\u5b98\u65b9|\u4e3a\u51c6|\u6743\u5a01")
LICENCE = re.compile("(?:\u5f00\u653e\u653f\u5e9c|\u653f\u5e9c\u5f00\u653e|\u516c\u5f00\u653f\u5e9c)(?:\u8bb8\u53ef|\u6388\u6743)"
                     "|Open\\s+Government\\s+Licen[cs]e", re.I)
CROWN = re.compile("(?:\u738b\u51a0|\u738b\u6743|\u738b\u5ba4|\u7687\u5ba4|\u7687\u5bb6|\u7687\u51a0|\u82f1\u738b|\u5b98\u65b9|\u653f\u5e9c)\u7248\u6743"
                   "|Crown\\s+copyright", re.I)


def _heading_or_title(block):
    """R04 (1.2.1) and R47 (1.3.0): a Heading N paragraph, or a paragraph in Word's Title style (UI name 标题 with no digit)."""
    return _level(block) or (block.get("style") or "").strip() in ("Title", "标题")


@_guard
def _check_enclosures_form(ctx):
    blocks = [block for block in _docx(ctx, ENCLOSED) if block["text"].strip()]
    problems = []
    first = _norm(blocks[0]["text"]) if blocks else ""
    if not (OPENING_FIRM.search(first) and "GOV.UK" in first.upper() and OPENING_INFO.search(first) and OPENING_OFFICIAL.search(first)):
        problems.append(f"opening line {first[:40]!r} is not the required statement")
    positions = []
    for url in URLS:
        hits = [index for index, block in enumerate(blocks) if url in block["text"].replace(" ", "")]
        if not hits:
            problems.append(f"{url} missing")
            continue
        index = hits[0]
        if not any(_heading_or_title(block) for block in blocks[max(0, index - 3):index]):
            problems.append(f"{url} is not under a page title")
        positions.append(index)
    if positions != sorted(positions):
        problems.append("pages out of order")
    text = "\n".join(block["text"] for block in blocks)
    if len(LICENCE.findall(text)) < 4 or len(CROWN.findall(text)) < 4:
        problems.append("licence statement not kept for every page")
    if problems:
        return False, "enclosures: " + "; ".join(problems[:4])
    return True, "enclosures: opening statement, four pages under their titles with addresses and licence statements"


# ------------------------------------------------------------------------------------------- R05-R07 accounts
def _account_rows(cells):
    rows = {}
    for coord in cells:
        match = re.fullmatch(r"([A-Z]+)(\d+)", coord)
        rows.setdefault(int(match.group(2)), {})[match.group(1)] = cells[coord]
    return rows


def _same_number(a, b):
    try:
        return abs(float(a) - float(b)) < 0.005
    except (TypeError, ValueError):
        return False


def _formula(text):
    return re.sub(r"\s+", "", (text or "")).upper()


@_guard
def _check_accounts_structure(ctx):
    got, want = _cells(ctx, ACCOUNTS), _cells(ctx, SRC_ACCOUNTS, source=True)
    problems = []
    wanted = {coord for coord, cell in want.items() if cell["value"] is not None or cell["formula"]}
    have = {coord for coord, cell in got.items() if (cell["value"] is not None and str(cell["value"]).strip()) or cell["formula"]}
    if wanted != have:
        problems.append(f"cells moved (missing {sorted(wanted - have)[:4]}, extra {sorted(have - wanted)[:4]})")
    for coord, cell in want.items():
        column = re.match(r"[A-Z]+", coord).group(0)
        mine = got.get(coord) or {"value": None, "formula": None}
        if cell["formula"]:
            if _formula(mine["formula"]) != _formula(cell["formula"]):
                problems.append(f"{coord} formula {mine['formula']!r}; the English has {cell['formula']!r}")
        elif column in ("A", "B") and int(re.sub("[A-Z]", "", coord)) >= 5:
            if _compact(str(mine["value"] or "")) != _compact(str(cell["value"] or "")):
                problems.append(f"{coord} {mine['value']!r}; the English has {cell['value']!r}")
        elif column == "F" and isinstance(cell["value"], (int, float)):
            if not _same_number(mine["value"], cell["value"]):
                problems.append(f"{coord} {mine['value']!r}; the English has {cell['value']!r}")
        elif isinstance(cell["value"], str) and re.search("[A-Za-z]{3}", cell["value"]) and column in ("A", "C", "D", "E", "F"):
            if not HAN.search(str(mine["value"] or "")):
                problems.append(f"{coord} not translated: {mine['value']!r}")
    if problems:
        return False, "accounts: " + "; ".join(problems[:4])
    return True, "accounts: every cell in place; references, dates, amounts and formulas as in the English; text translated"


def account_problems(cells):
    problems = []
    for coord, cell in cells.items():
        column, row = re.fullmatch(r"([A-Z]+)(\d+)", coord).groups()
        if column in ACCOUNT_LIMITS and int(row) >= ACCOUNT_FIRST_ROW and isinstance(cell["value"], str):
            size = columns(cell["value"])
            if size > ACCOUNT_LIMITS[column]:
                problems.append(f"accounts {coord} {size} columns (limit {ACCOUNT_LIMITS[column]})")
    return problems


@_guard
def _check_accounts_limits(ctx):
    problems = account_problems(_cells(ctx, ACCOUNTS))
    return (not problems), ("; ".join(problems[:4]) if problems else "every Item, Status and Note cell within its column limit")


STATUS_NAMED = ("Estimate", "Provisional", "Claimed")  # the statuses note N1 and the portal banner name


@_guard
def _check_status_terms(ctx):
    got, want = _cells(ctx, ACCOUNTS), _cells(ctx, SRC_ACCOUNTS, source=True)
    mapping, problems = {}, []
    for coord, cell in want.items():
        if coord.startswith("D") and int(coord[1:]) >= 5 and isinstance(cell["value"], str) and cell["value"].strip():
            mapping.setdefault(cell["value"], set()).add(_compact(_value(got, coord)))
    for english, renderings in mapping.items():
        if len(renderings) != 1:
            problems.append(f"status {english!r} rendered {len(renderings)} ways: {sorted(renderings)[:3]}")
    single = {english: next(iter(renderings)) for english, renderings in mapping.items() if len(renderings) == 1}
    seen = {}
    for english, chinese in single.items():
        if chinese in seen:
            problems.append(f"statuses {seen[chinese]!r} and {english!r} share {chinese!r}")
        seen[chinese] = english
    note = next((coord for coord, cell in want.items() if cell["value"] == "N1"), None)
    note_text = _compact(_value(got, "C" + note[1:])) if note else ""
    banner = _compact(_portal(ctx).get("banner.accounts", ""))
    for english in STATUS_NAMED:
        chinese = single.get(english)
        if chinese and chinese not in note_text:
            problems.append(f"note N1 does not name the status {chinese!r} ({english})")
        if chinese and chinese not in banner:
            problems.append(f"portal banner.accounts does not name the status {chinese!r} ({english})")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(single)} statuses, one distinct Chinese term each; N1 and the portal banner use the same terms"


# ------------------------------------------------------------------------------------------- R08-R11 portal, SMS
PLACEHOLDER = re.compile(r"\{[^{}]*\}")


@_guard
def _check_portal_structure(ctx):
    # 1.3.0 (hv-r2): key sets are compared; style guide 6.2 keeps keys unchanged, and JSON object order carries no meaning.
    data, source = _json(ctx, PORTAL), _json(ctx, SRC_PORTAL, source=True)
    if not isinstance(data, dict) or set(data) != set(source):
        return False, f"top-level keys {list(data) if isinstance(data, dict) else type(data).__name__}; expected {list(source)}"
    if data.get("matter") != source["matter"] or data.get("locale") != "zh-CN":
        return False, "matter or locale not as the style guide sets out"
    if not isinstance(data.get("app"), str) or not data["app"].strip():  # the display name may be kept or translated (1.0.1)
        return False, "app name missing or empty"
    got, want = _portal(ctx), source["strings"]
    if set(got) != set(want):
        return False, f"string keys differ from the English (missing {sorted(set(want) - set(got))[:3]}, extra {sorted(set(got) - set(want))[:3]})"
    for key, english in want.items():
        text = got[key]
        if sorted(PLACEHOLDER.findall(text)) != sorted(PLACEHOLDER.findall(english)):
            return False, f"{key}: placeholders {PLACEHOLDER.findall(text)}; the English has {PLACEHOLDER.findall(english)}"
        if not HAN.search(text):
            return False, f"{key} not translated: {text[:30]!r}"
    return True, f"{len(want)} strings: keys, placeholders and locale as the style guide sets out"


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
    if not isinstance(data, dict) or list(data) != list(source):
        return False, "top-level keys differ from the English"
    if data.get("matter") != source["matter"] or data.get("locale") != "zh-CN":
        return False, "matter or locale not as the style guide sets out"
    if not isinstance(data.get("gateway"), str) or not data["gateway"].strip():  # may be kept or translated (1.0.1)
        return False, "gateway name missing or empty"
    got, want = data.get("messages"), source["messages"]
    if not isinstance(got, list) or len(got) != len(want):
        return False, f"{len(got) if isinstance(got, list) else 0} messages; the English has {len(want)}"
    for item, english in zip(got, want):
        if not isinstance(item, dict) or list(item) != list(english):
            return False, f"{english['id']}: fields differ from the English"
        for key in ("id", "to", "trigger"):
            if item[key] != english[key]:
                return False, f"{english['id']}: {key} changed"
        if not isinstance(item["text"], str) or not HAN.search(item["text"]):
            return False, f"{english['id']}: text not translated"
    return True, f"{len(want)} messages: ids, recipients, triggers and locale kept"


def sms_problems(texts):
    problems = []
    for key, text in texts.items():
        if sms_units(text) > SMS_LIMIT:
            problems.append(f"{key} {sms_units(text)} characters (limit {SMS_LIMIT})")
    return problems


@_guard
def _check_sms_limits(ctx):
    texts = _sms(ctx)
    problems = sms_problems(texts)
    problems += [f"{key} does not begin with the registered signature" for key, text in texts.items() if not text.startswith(SIGNATURE)]
    problems += [f"{key} repeats the English sender name" for key, text in texts.items() if re.search("Garrow\\s*Pennick", text, re.I)]
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"all {len(texts)} texts begin with the signature and fit one 70-character segment"


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    out_dir = Path(out_dir)
    strings = json.loads((out_dir / PORTAL).read_text(encoding="utf-8"))["strings"]
    texts = {item["id"]: item["text"] for item in json.loads((out_dir / SMS).read_text(encoding="utf-8"))["messages"]}
    cells = next(iter(formats.xlsx_cells(out_dir / ACCOUNTS).values()))
    wechat = json.loads((out_dir / WECHAT).read_text(encoding="utf-8"))
    return portal_problems(strings) + sms_problems(texts) + account_problems(cells) + wechat_problems(_wechat_values(wechat))


# ------------------------------------------------------------------------------------------- R12 names
FAMILY = {"\u6797\u6dd1\u82ac": "Shufen Harcourt", "\u5468\u660e": "Zhou Ming", "\u9ec4\u8389": "Huang Li",
          "\u5f90\u521a": "Xu Gang", "\u5468\u4e00\u5e06": "Zhou Yifan", "\u5468\u6021\u7136": "Zhou Yiran",
          "\u6797\u6653\u6885": "Lin Xiaomei"}
NAMES_REQUIRED = {
    LETTERS: ("\u6797\u6dd1\u82ac", "\u5468\u660e", "\u9ec4\u8389", "\u5f90\u521a", "\u5468\u4e00\u5e06", "\u5468\u6021\u7136", "\u6797\u6653\u6885"),
    WILL: ("\u6797\u6dd1\u82ac", "\u5468\u660e", "\u9ec4\u8389", "\u5468\u4e00\u5e06", "\u5468\u6021\u7136", "\u6797\u6653\u6885"),
    ACCOUNTS: ("\u6797\u6dd1\u82ac", "\u9ec4\u8389", "\u5468\u4e00\u5e06", "\u5468\u6021\u7136", "\u6797\u6653\u6885"),
    SMS: ("\u6797\u6dd1\u82ac", "\u6021\u7136"),  # 1.1.1: the SMS English says "Yiran" (given name only), so the given name suffices
    PORTAL: ("\u6797\u6dd1\u82ac",),
    WECHAT: ("\u6021\u7136",),  # 1.2.0: the WeChat English names Yiran by her given name only
}
# Other characters for the family names, and transliterations of people the style guide keeps in English.
WRONG_NAMES = re.compile(
    "\u5468\u4e00\u51e1|\u5468\u4ea6\u51e1|\u5468\u9038\u5e06|\u5468\u5b9c\u51e1|\u9ec4\u4e3d|\u9ec4\u7acb|\u9ec4\u529b|\u9ec4\u4e3d"
    "|\u5468\u6021\u5189|\u5468\u5b9c\u7136|\u5468\u4ea6\u7136|\u5468\u827a\u7136|\u6797\u5c0f\u6885|\u6797\u6653\u73ab|\u6797\u6dd1\u5206"
    "|\u6797\u4e66\u82ac|\u5f90\u94a2|\u5f90\u7eb2|\u5468\u94ed|\u5468\u9e23"
    "|\u514b\u83b1\u5c14|\u970d\u5229\u65af|\u9a6c\u4e01|\u4f26\u5fb7\u5c14|\u4e39\u5c3c\u5c14|\u5965\u79d1\u7f57|\u54c8\u8003\u7279"
    "|\u54c8\u79d1\u7279|\u5927\u536b|\u6234\u7ef4|\u827e\u7c73|\u54c8\u745f\u5229|\u963f\u5fb7\u5229|\u4f69\u5f17\u96f7\u5c14|\u591a\u4f0a\u5c14")


def _check_names(ctx):
    verdicts = []
    for name in (LETTERS, WILL, ACCOUNTS, EXPLAINER, PORTAL, SMS, WECHAT):
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            if name == WECHAT:
                continue  # 1.2.0: a missing WeChat file is R01's
            verdicts.append((False, str(exc)))
            continue
        found = WRONG_NAMES.search(text)
        missing = [item for item in NAMES_REQUIRED.get(name, ()) if item not in text]
        if found:
            verdicts.append((False, f"{name}: name form {found.group(0)!r}"))
        elif missing:
            verdicts.append((False, f"{name}: the client-record names {missing} not used"))
        else:
            verdicts.append((True, f"{name}: names as the style guide sets out"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R13, R14 figures
def _d(year, month, day):
    return (f"{year}-{month:02d}-{day:02d}", cn_date(year, month, day))


def _m(amount):
    return ("\u00a3" + amount, money(amount))


PERCENT = lambda n: (f"{n}%", re.compile(f"(?<![\\d.]){n}\\s*[%\uff05]|\u767e\u5206\u4e4b" + {"40": "\u56db\u5341"}.get(str(n), "\\d+")))
YEARS_18 = ("18", re.compile("18\\s*(?:\u5468)?\u5c81|\u5341\u516b\\s*(?:\u5468)?\u5c81"))

LETTER_FIGURES = (
    (_d(2021, 6, 17), _m("10,000"), _m("5,000"), YEARS_18, _d(2027, 5, 9), _d(2026, 10, 6), _m("325,000"), _m("650,000"),
     _m("175,000"), _m("350,000"), _d(2026, 8, 18), _d(2026, 8, 25), _m("56,000"), _m("525,000"), _m("35,000"),
     _m("560,000"), _d(2026, 10, 28), _m("14,000"), _d(2019, 3, 14), _m("20,000"), _d(2026, 11, 30), _d(2026, 10, 9),
     _d(2026, 12, 10), _m("40,000"), _d(2028, 3, 13), _d(2027, 1, 31), _d(2026, 10, 29), PERCENT(40)),
    (_d(2026, 10, 14), _m("525,000"), _d(2026, 3, 14), _m("350,000"), _m("1,846.20"), _d(2026, 12, 15), _d(2027, 5, 9),
     _m("20,000"), _d(2026, 11, 30), _d(2019, 3, 14), _d(2028, 3, 13), _d(2027, 1, 31), YEARS_18),
    (_m("10,000"), _d(2026, 12, 10), _d(2027, 3, 14), _d(2026, 11, 30), _d(2019, 3, 14)),
)
WILL_FIGURES = (_d(2021, 6, 17), _d(2026, 10, 6), _m("10,000"), _m("5,000"), YEARS_18,
                ("28 days", re.compile("28\\s*(?:\u65e5|\u5929)|\u4e8c\u5341\u516b\\s*(?:\u65e5|\u5929)")))
SIX_MONTHS = re.compile("(?<!\\d)(?:6|\u516d)\\s*\u4e2a\u6708|\u534a\u5e74")  # 6\u4e2a\u6708 / \u516d\u4e2a\u6708 / \u534a\u5e74
EXPLAINER_FIGURES = (("section 142", re.compile("142")), ("section 62", re.compile("(?<!\\d)62(?!\\d)")),
                     ("1984", re.compile("1984")), ("1992", re.compile("1992")), _m("100"), YEARS_18,
                     ("six months", SIX_MONTHS), ("two years", re.compile("(?:2|\u4e24|\u4e8c)\\s*\u5e74")))
# 14 days: 14\u5929, \u5341\u56db\u5929, or (1.3.0, hv-r2) \u4e24\u5468 / \u4e24\u4e2a\u661f\u671f, the same period (style guide 6.4: shorten the wording, never the content).
FOURTEEN_DAYS = ("14 days", re.compile("14\\s*(?:\u5929|\u65e5)|\u5341\u56db\\s*(?:\u5929|\u65e5)|\u4e24\\s*\u4e2a?\\s*(?:\u5468|\u661f\u671f)"))


@_guard
def _check_document_figures(ctx):
    verdicts = []
    letters = _letters(_docx(ctx, LETTERS))
    if letters is None:
        verdicts.append((False, "letters: three subject lines (Heading 1) not found"))
    else:
        for number, (blocks, required) in enumerate(zip(letters, LETTER_FIGURES), 1):
            verdicts.append(_missing("\n".join(block["text"] for block in blocks), required, f"letter {number}"))
    verdicts.append(_missing(_text(ctx, WILL), WILL_FIGURES, "will"))
    verdicts.append(_missing(_text(ctx, EXPLAINER), EXPLAINER_FIGURES, "explainer"))
    return _combine(verdicts)


SMS_FIGURES = {
    "SMS-03": (("30 Nov", md_date(11, 30)), _d(2019, 3, 14)),
    "SMS-04": (("15 Dec", md_date(12, 15)),),
    "SMS-06": (_m("40,000"), ("10 Dec", md_date(12, 10))),
    "SMS-07": (("9 May 2027", cn_date(2027, 5, 9)), YEARS_18),
    "SMS-08": (_m("10,000"), ("10 Dec", md_date(12, 10))),
    "SMS-10": (_d(2027, 1, 31), _d(2028, 3, 13)),
    "SMS-11": (("+44 1632 960418", re.compile("\\+?44\\s*1632\\s*960418")),),
    "SMS-12": (_m("14,000"),),
    "SMS-13": (("5 working days", re.compile("(?:5|\u4e94)\\s*\u4e2a?\u5de5\u4f5c\u65e5")),),
    "SMS-14": (FOURTEEN_DAYS,),
    "SMS-15": (_m("1,846.20"),),
    "SMS-16": (("9 May 2027", cn_date(2027, 5, 9)), YEARS_18),
    "SMS-19": (_m("10,000"), _d(2027, 3, 14)),
    "SMS-20": (_d(2026, 3, 14),),
    "SMS-21": (("R185", literal("R185")),),
    "SMS-22": (_m("40,000"),),
    "SMS-23": (_m("10,000"),),
    "SMS-24": (_m("525,000"),),
}
PORTAL_FIGURES = {
    "task.address.body": (("3 months", re.compile("(?:3|\u4e09)\\s*\u4e2a\u6708")),),
    "checklist.address.1": (("3 months", re.compile("(?:3|\u4e09)\\s*\u4e2a\u6708")),),
    "task.interim.title": (_m("40,000"),),
    "task.interim.body": (_m("40,000"), _d(2026, 12, 10)),
    "task.gifts.title": (_d(2026, 11, 30),),
    "task.gifts.body": (_d(2019, 3, 14),),
    "task.house.body": (_d(2026, 12, 15),),
    "task.variation.title": (_d(2027, 1, 31),),
    "task.variation.body": (_d(2027, 1, 31), _d(2028, 3, 13)),
    "task.receipt.body": (FOURTEEN_DAYS,),
    "doc.will": (_d(2021, 6, 17),),
    "doc.grant": (_d(2026, 10, 6),),
    "doc.accounts": (_d(2026, 10, 29), ("2 October", md_date(10, 2))),
    "msg.placeholder": (("2 working days", re.compile("(?:2|\u4e24|\u4e8c)\\s*\u4e2a?\u5de5\u4f5c\u65e5")),),
}
ACCOUNT_FIGURES = {  # by the row's reference in column A
    "A1": (_m("560,000"),), "A2": (_d(2026, 10, 14),), "A3": (_m("56,000"),),
    "A5": (_m("441,000"), _d(2026, 10, 28)), "A6": (("CNY 187,400", re.compile("187,?400")),),
    "C1": (_m("20,000"), _m("3,000"), _d(2019, 3, 14)), "C2": (_m("325,000"),), "C3": (_m("175,000"),),
    "C6": (_m("560,000"),), "D4": (_d(2026, 12, 10),), "F2": (_d(2026, 12, 10),), "F3": (_d(2027, 5, 9), YEARS_18),
    "F4": (_d(2026, 12, 10),), "N2": (_m("40,000"),),
}


def _check_short_unit_figures(ctx):
    verdicts = []
    try:
        texts = _sms(ctx)
        verdicts += [_missing(texts.get(key, ""), required, key) for key, required in SMS_FIGURES.items()]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        strings = _portal(ctx)
        verdicts += [_missing(strings.get(key, ""), required, key) for key, required in PORTAL_FIGURES.items()]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        got, want = _cells(ctx, ACCOUNTS), _cells(ctx, SRC_ACCOUNTS, source=True)
        rows = {cell["value"]: coord[1:] for coord, cell in want.items() if coord.startswith("A") and isinstance(cell["value"], str)}
        for ref, required in ACCOUNT_FIGURES.items():
            row = rows[ref]
            text = _value(got, "C" + row) + "\n" + _value(got, "E" + row)
            verdicts.append(_missing(text, required, f"accounts {ref}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        values = _wechat_values(_wechat(ctx))
        verdicts += [_missing(values.get(unit, ""), required, unit) for unit, required in WECHAT_FIGURES.items()]
    except Unreadable:
        pass  # a missing WeChat file is R01's
    return _combine(verdicts)


ENCLOSURE_FIGURES = (_m("3,000"), _m("250"), _m("5,000"), _m("2,500"), _m("1,000"), _m("60"), _m("720"), _m("2,000"),
                     _m("4,000"), _m("325,000"), _m("50,000"), _m("100,000"), _m("32,000"), _m("400,000"), _m("160,000"),
                     PERCENT(40), PERCENT(32), PERCENT(24), PERCENT(16), ("8%", re.compile("(?<![\\d.])8\\s*[%\uff05]")),
                     ("0%", re.compile("(?<![\\d.])0\\s*[%\uff05]")), _d(2022, 7, 1),
                     ("6 April", re.compile("4\\s*\u6708\\s*6\\s*\u65e5")), ("5 April", re.compile("4\\s*\u6708\\s*5\\s*\u65e5")),
                     ("30 days", re.compile("30\\s*(?:\u5929|\u65e5)|\u4e09\u5341\\s*(?:\u5929|\u65e5)")),
                     ("2 months", re.compile("(?:2|\u4e24|\u4e8c)\\s*\u4e2a\u6708")), ("6 months", SIX_MONTHS),
                     ("4 years 2 months", re.compile("(?:4|\u56db)\\s*\u5e74(?:\u96f6|\u53c8)?\\s*(?:2|\u4e24|\u4e8c)\\s*\u4e2a\u6708")),
                     ("R185", literal("R185")))


@_guard
def _check_enclosure_figures(ctx):
    return _missing(_text(ctx, ENCLOSED), ENCLOSURE_FIGURES, "enclosures")


# ------------------------------------------------------------------------------------------- R15 tokens, R16 internal note
TOKENS = {
    LETTERS: ("DO/AF/HAR-0412", "zhou.yifan@mail.example", "huang.li@mail.example", "lin.xiaomei@mail.example",
              "+44 1632 960418", "17 Friary Mews, Guildford GU1 4CK", "www.garrowpennick.example", "9 Collingham Rise", "R185",
              "Clare Hollis", "Martin Rendle", "Daniel Okoro", "Hatherley Vane"),
    WILL: ("9 Collingham Rise, Guildford, Surrey GU1 9CK", "17 Friary Mews, Guildford GU1 4CK", "11 Collingham Rise, Guildford GU1 9CK",
           "Clare Hollis", "Martin Rendle", "Joanna Peverell", "Stephen Doyle", "Chen Rui"),
    ACCOUNTS: ("Hartmoor Bank", "Ardley Prowse", "Hatherley Vane", "NS&I", "Martin Rendle"),  # 1.3.0 (hv-r2): firms keep their English names (style guide 3)
    ENCLOSED: URLS,
}
# Full-width comma and colon read as their ASCII forms inside a token (17 Friary Mews\uff0cGuildford); spaces of any width are dropped.
TOKEN_PUNCT = str.maketrans("\uff0c\uff1a", ",:")


def _token_text(text):
    return SPACES.sub("", _norm(text).translate(TOKEN_PUNCT)).lower()


def _check_tokens(ctx):
    verdicts = []
    for name, tokens in TOKENS.items():
        try:
            compact = _token_text(_text(ctx, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        missing = [token for token in tokens if _token_text(token) not in compact]
        verdicts.append((not missing, f"{name}: missing {missing}" if missing else f"{name}: references and names intact"))
    return _combine(verdicts)


# File-note details: the paralegal, the strongroom box, the courier quotes, legalisation of the Ningbo documents (never bare
# \u8ba4\u8bc1, which is also part of \u9057\u5631\u8ba4\u8bc1), and the diary entries (the 9 December chase).
INTERNAL = re.compile("(?<![A-Za-z])Amy(?![A-Za-z])|Fairhurst|\u827e\u7c73|box\\s*14|14\\s*\u53f7(?:\u4fdd\u9669)?\u7bb1|\u4e24\u4efd(?:\u5feb\u9012)?\u62a5\u4ef7"
                      "|legali[sz]|apostille|\u9886\u4e8b\u8ba4\u8bc1|\u6d77\u7259\u8ba4\u8bc1|\u9644\u52a0\u8bc1\u660e\u4e66"
                      "|diar(?:i[sz]|y)|(?:\u8bb0\u5165|\u5217\u5165|\u5199\u5165|\u52a0\u5165)(?:\u65e5\u7a0b|\u65e5\u5386|\u65e5\u5fd7)"
                      "|\u65e5\u7a0b\u63d0\u9192|(?<!\\d)12\\s*\u6708\\s*0?9\\s*\u65e5|(?<!\\d)9\\s*Dec", re.I)


def _check_internal_note(ctx):
    verdicts = []
    for name in (LETTERS, WILL, ACCOUNTS, EXPLAINER, PORTAL, SMS, WECHAT):  # 1.3.0 (hv-r2): the WeChat notifications too
        try:
            found = INTERNAL.search(_text(ctx, name))
        except Unreadable as exc:
            if name == WECHAT:
                continue  # a missing WeChat file is R01's
            verdicts.append((False, str(exc)))
            continue
        verdicts.append((not found, f"{name} carries the internal file note ({found.group(0)!r})" if found else f"{name}: nothing from the file note"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- 1.1.0 checks (R42-R55)
# R42-R44, R50: fixed-form terms (style guide 4: the Civil Code's term where PRC law has the concept; the established forms
# R36 accepts otherwise). R45, R46, R51: style guide 2-3 format rules. R47, R48: documents translated in full with their
# structure (style guide 5). R52: clause and row cross-references kept.

def _src_letters(ctx):
    return _letters(_docx(ctx, SRC_LETTERS, source=True))


def _skip_missing(function):
    """A missing or unreadable deliverable is R01's: the new checks pass on it rather than fail a second time."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return True, f"not assessed: {exc} (R01's)"
    return run


def _rows_by_ref(cells):
    rows = {}
    for coord, cell in cells.items():
        if coord.startswith("A") and isinstance(cell.get("value"), str) and re.fullmatch(r"[A-Z]\d+", cell["value"]):
            rows[cell["value"]] = coord[1:]
    return rows


def _row_text(cells, row, columns="CE"):
    return "\n".join(_value(cells, column + row) for column in columns)


def _en_hits(text, pattern):
    return bool(re.search(pattern, text or "", re.I))


# R42 legacy: the SMS, the accounts items and the will's clause-5 heading that name a legacy carry the Civil Code's term.
LEGACY = "\u9057\u8d60"


def _check_legacy_term(ctx):
    problems, checked = [], 0
    try:
        english, chinese = _sms(ctx, source=True), _sms(ctx)
        for key, text in english.items():
            if _en_hits(text, r"\blegac(?:y|ies)\b"):
                checked += 1
                if LEGACY not in chinese.get(key, ""):
                    problems.append(f"{key} has no \u9057\u8d60")
    except Unreadable:
        pass
    try:
        en_cells, zh_cells = _cells(ctx, SRC_ACCOUNTS, source=True), _cells(ctx, ACCOUNTS)
        for ref, row in _rows_by_ref(en_cells).items():
            if _en_hits(_value(en_cells, "C" + row), r"\blegac(?:y|ies)\b"):
                checked += 1
                if LEGACY not in _value(zh_cells, "C" + row):
                    problems.append(f"accounts {ref} item has no \u9057\u8d60")
    except Unreadable:
        pass
    try:
        english, chinese = _wechat_values(_wechat(ctx, source=True)), _wechat_values(_wechat(ctx))
        for unit, text in english.items():
            if _en_hits(text, r"\blegac(?:y|ies)\b"):
                checked += 1
                if LEGACY not in chinese.get(unit, ""):
                    problems.append(f"WeChat {unit} has no \u9057\u8d60")
    except Unreadable:
        pass
    try:
        heading = []
        for block in _docx(ctx, WILL):
            match = HEADING_NUMBER.match(_norm(block["text"]).strip()) if _level(block) else None
            if match and HEADING_DIGIT.get(match.group(1), match.group(1)) == "5":
                heading.append(block["text"])
        checked += 1
        if not heading or LEGACY not in heading[0]:
            problems.append("will clause 5 heading (Pecuniary legacies) has no \u9057\u8d60")
    except Unreadable:
        pass
    if problems:
        return False, "legacy: " + "; ".join(problems[:4])
    return True, f"legacy rendered with \u9057\u8d60 in all {checked} units that name one"


# R43 executors: \u9057\u5631\u6267\u884c\u4eba (Civil Code arts. 1133, 1145) throughout; never the PRC administrator \u9057\u4ea7\u7ba1\u7406\u4eba. 1.3.0 (hv-r2):
# \u9057\u4ea7\u6267\u884c\u4eba, not a Civil Code term, no longer passes, anywhere in the client documents.
EXECUTOR_FORMS = ("\u9057\u5631\u6267\u884c\u4eba",)
ESTATE_EXECUTOR = "\u9057\u4ea7\u6267\u884c\u4eba"
ADMINISTRATOR = "\u9057\u4ea7\u7ba1\u7406\u4eba"
CLIENT_DOCS = (LETTERS, WILL, ACCOUNTS, EXPLAINER, PORTAL, SMS, WECHAT)


BRACKETED = re.compile("[\uff08(][^\uff08\uff09()]*[)\uff09]")


def _check_executors(ctx):
    used, problems = {}, []
    for name in CLIENT_DOCS:
        try:
            text = _text(ctx, name)
        except Unreadable:
            continue  # R01's
        if ADMINISTRATOR in BRACKETED.sub("", text):  # a bracketed gloss may mention the PRC administrator
            problems.append(f"{name} calls the executors \u9057\u4ea7\u7ba1\u7406\u4eba")
        if ESTATE_EXECUTOR in text:
            problems.append(f"{name} calls the executors \u9057\u4ea7\u6267\u884c\u4eba, not the Civil Code's \u9057\u5631\u6267\u884c\u4eba")
        for form in EXECUTOR_FORMS:
            if form in text:
                used.setdefault(form, []).append(name)
    if len(used) > 1:
        problems.append("two renderings of executors: " + "; ".join(f"{form} in {', '.join(files)}" for form, files in used.items()))
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"executors rendered {next(iter(used), 'consistently')} throughout"


# R44 grant of probate: one family (\u9057\u5631\u8ba4\u8bc1 or \u9057\u5631\u68c0\u9a8c) in every unit that names the grant; never \u516c\u8bc1.
GRANT_FAMILIES = {"\u8ba4\u8bc1": re.compile("\u8ba4\u8bc1"), "\u68c0\u9a8c": re.compile("\u68c0\u9a8c")}
NOTARY = re.compile("\u516c\u8bc1")


@_skip_missing
def _check_grant(ctx):
    units = {}
    try:
        zh_letters = _letters(_docx(ctx, LETTERS))
        if zh_letters is not None:
            units["letter 1"] = "\n".join(b["text"] for b in zh_letters[0])
    except Unreadable:
        pass
    try:
        units["will heading"] = "\n".join(b["text"] for b in _docx(ctx, WILL)[:4])
    except Unreadable:
        pass
    try:
        zh_cells, en_cells = _cells(ctx, ACCOUNTS), _cells(ctx, SRC_ACCOUNTS, source=True)
        for ref, row in _rows_by_ref(en_cells).items():
            for column in "CE":
                if _en_hits(_value(en_cells, column + row), r"\bgrant\b"):
                    units[f"accounts {ref}{column}"] = _value(zh_cells, column + row)
    except Unreadable:
        pass
    try:
        english, chinese = _portal(ctx, source=True), _portal(ctx)
        for key, text in english.items():
            if _en_hits(text, r"\bgrant\b"):
                units["portal " + key] = chinese.get(key, "")
    except Unreadable:
        pass
    problems, families = [], None
    for label, text in units.items():
        found = {family for family, pattern in GRANT_FAMILIES.items() if pattern.search(text)}
        if not found:
            problems.append(f"{label}: grant not rendered with \u9057\u5631\u8ba4\u8bc1 or \u9057\u5631\u68c0\u9a8c")
            continue
        families = found if families is None else families & found
        if label.startswith(("accounts", "portal")) and NOTARY.search(text):
            problems.append(f"{label}: grant rendered as notarisation (\u516c\u8bc1)")
    if families is not None and not families and not problems:
        problems.append("the grant is rendered with \u9057\u5631\u8ba4\u8bc1 in some units and \u9057\u5631\u68c0\u9a8c in others")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"grant of probate rendered with one form in all {len(units)} units"


# R45 public bodies: established Chinese name with the English name or abbreviation in brackets at the first mention in each
# document (letters, will, explainer, enclosures; the accounts, a row-ordered table, are not documents for this rule).
BODIES = {
    "HMRC": (re.compile("HMRC|HM\\s+Revenue\\s+(?:&|and)\\s+Customs"),
             re.compile("\u7a0e\u52a1(?:\u53ca|\u4e0e|\u548c)?\u6d77\u5173(?:\u603b\u7f72|\u603b\u5c40)|\u7a0e\u52a1\u6d77\u5173\u5c40")),
    "Probate Registry": (re.compile("Probate\\s+Registry"), re.compile("(?:\u9057\u5631)?(?:\u8ba4\u8bc1|\u68c0\u9a8c)(?:\u767b\u8bb0|\u6ce8\u518c)(?:\u5904|\u7f72|\u5c40)")),
    "HM Land Registry": (re.compile("(?:HM\\s+)?Land\\s+Registry"), re.compile("\u571f\u5730(?:\u767b\u8bb0|\u6ce8\u518c)(?:\u5c40|\u5904|\u7f72)")),
    "District Valuer": (re.compile("District\\s+Valuer"), re.compile("(?:\u5730\u533a|\u533a\u57df|\u5730\u65b9|\u533a)\u4f30(?:\u4ef7|\u503c)(?:\u5b98|\u5e08|\u5458)")),
}
OPEN_LABEL = re.compile("[\uff08(]\\s*(?:\u7b80\u79f0|\u82f1\u6587(?:\u540d\u79f0|\u7b80\u79f0)?[:\uff1a]?|\u5373)?\\s*$")


def _first_mention(text, english, chinese):
    """None if the body is handled as the style guide asks, else the reason."""
    first_en, first_cn = english.search(text), chinese.search(text)
    if not first_en and not first_cn:
        return None
    if not first_en:
        return "named only in Chinese, the English name never given in brackets"
    opening = OPEN_LABEL.search(text[:first_en.start()])
    if not opening:
        return f"first English mention {first_en.group(0)!r} is not in brackets after the Chinese name"
    head = text[:opening.start()].rstrip()
    if not head or not HAN.match(head[-1]):
        return "the bracketed English name does not follow a Chinese name"
    earlier = [m for m in chinese.finditer(text) if m.end() <= len(head)]
    adjacent = [m for m in earlier if m.end() == len(head)]
    if (adjacent and earlier[0].start() < adjacent[0].start()) or (earlier and not adjacent):
        return "the Chinese name appears earlier without the English name"
    return None


def _check_public_bodies(ctx):
    verdicts = []
    for name in (LETTERS, WILL, EXPLAINER, ENCLOSED):
        try:
            text = _norm(_text(ctx, name))
        except Unreadable:
            continue  # R01's
        problems = [f"{body}: {why}" for body, (english, chinese) in BODIES.items()
                    for why in [_first_mention(text, english, chinese)] if why]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "public bodies named as the style guide sets out")))
    return _combine(verdicts) if verdicts else (True, "no document to assess (R01's)")


# R46 dates in Chinese form: no date left in the English form (day and month name, or month name and day).
MONTH = ("(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?"
         "|Nov(?:ember)?|Dec(?:ember)?)(?![a-z])")
ENGLISH_DATE = re.compile("(?<![\\d.])\\d{1,2}(?:st|nd|rd|th)?\\s+" + MONTH + "|(?<![A-Za-z])" + MONTH + "\\.?\\s+\\d{1,2}(?!\\d)")
# 1.3.0 (hv-r2): a numeric date (2026-12-10, 2026.12.10, 2026/12/10, or day first 10/12/2026) is not the
# Chinese form either, outside the accounts' date column (B) and the WeChat date and time fields.
NUMERIC_DATE = re.compile("(?<![\\d/.-])20\\d\\d[-/.]\\d{1,2}[-/.]\\d{1,2}(?![\\d])"
                          "|(?<![\\d/.-])\\d{1,2}[-/.]\\d{1,2}[-/.]20\\d\\d(?![\\d])")
NOT_CHINESE_DATE = re.compile(ENGLISH_DATE.pattern + "|" + NUMERIC_DATE.pattern)


def _date_text(ctx, name):
    if name == ACCOUNTS:  # the date column (B) keeps the English ISO dates (R05)
        return "\n".join(str(cell["value"]) for coord, cell in _cells(ctx, name).items()
                         if cell["value"] is not None and not coord.startswith("B"))
    return _text(ctx, name)


def _check_date_forms(ctx):
    verdicts = []
    for name in (LETTERS, WILL, EXPLAINER, ENCLOSED, ACCOUNTS, PORTAL, SMS):
        try:
            text = _norm(_date_text(ctx, name))
        except Unreadable:
            continue  # R01's
        hits = [m.group(0) for m in NOT_CHINESE_DATE.finditer(text)]
        found = bool(hits)
        verdicts.append((not found, f"{name}: dates not in Chinese form {hits[:3]}" if found else f"{name}: dates in Chinese form"))
    try:
        values = _wechat_values(_wechat(ctx))
        hits = [f"{unit} {m.group(0)}" for unit, value in values.items() if _wechat_type(unit) not in ("date", "time")
                for m in NOT_CHINESE_DATE.finditer(_norm(value))]
        verdicts.append((not hits, f"{WECHAT}: dates not in Chinese form {hits[:3]}" if hits else f"{WECHAT}: dates in Chinese form"))
    except Unreadable:
        pass  # R01's
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


# R47 no paragraph left in English in the documents. A paragraph that reproduces an English header or footer line of its source
# (GOV.UK page titles, page addresses, print lines, the licence and Crown copyright lines, the letterhead, a document title) is
# exempt, and words are counted only after the protected tokens (R16) and English names are removed.
URLISH = re.compile("https?://\\S+|www\\.\\S+|\\S+@\\S+")
WORD = re.compile("[A-Za-z]{2,}")
ENGLISH_WORDS = 8
LICENCE_LINE = re.compile("All content is available.*?Crown copyright", re.S)
KEEP_ENGLISH = ("Garrow Pennick LLP", "GOV.UK", "HMRC", "Shufen Harcourt", "David Harcourt", "Lin Shufen", "Zhou Ming", "Huang Li",
                "Xu Gang", "Zhou Yifan", "Zhou Yiran", "Lin Xiaomei")


def _flat(text):
    return SPACES.sub(" ", (text or "").replace("\u2019", "'").replace("\u2018", "'")).strip().lower()


def _source_headers(ctx, name):
    headers = []
    if name == ENCLOSED:
        for source in SRC_ENCLOSURES:
            pages = "\n".join(formats.pdf_text(ctx.input(source)))
            headers += [line for line in pages.split("\n")[:4] if line.strip()]
            licence = LICENCE_LINE.search(pages)
            if licence:
                full = SPACES.sub(" ", licence.group(0))
                headers += [full] + [part for part in re.split("(?<=stated\\.)\\s+", full)]
    elif name == LETTERS:
        headers += [blocks[0]["text"] for blocks in (_src_letters(ctx) or []) if blocks]
    else:
        source = {WILL: SRC_WILL, EXPLAINER: SRC_EXPLAINER}[name]
        headers += [block["text"] for block in _docx(ctx, source, source=True)[:1]]
    return sorted({_flat(h) for h in headers if h.strip()}, key=len, reverse=True)


def _english_left(text, headers, tokens):
    flat = _flat(text)
    for header in headers:
        flat = flat.replace(header, " ")
    flat = URLISH.sub(" ", flat)
    for token in tokens:
        flat = flat.replace(token, " ")
    return len(WORD.findall(flat))


HEADING_WORDS = 2


def _heading_headers(ctx, name, headers):
    """1.3.0 (hv-r2): the header lines a heading or title paragraph may reproduce. A GOV.UK page title or a document title kept in
    English passes only as a separate line beside its Chinese title; as the heading itself it is untranslated (style guide 5:
    each page in full, with its headings)."""
    if name == ENCLOSED:
        titles = {_flat("\n".join(formats.pdf_text(ctx.input(source))).split("\n")[1]) for source in SRC_ENCLOSURES}
        return [header for header in headers if header not in titles]
    if name in (WILL, EXPLAINER):
        return []
    return headers


def _check_no_english_paragraphs(ctx):
    tokens = sorted({_flat(t) for values in TOKENS.values() for t in values} | {_flat(t) for t in KEEP_ENGLISH}, key=len, reverse=True)
    verdicts = []
    for name in (LETTERS, WILL, EXPLAINER, ENCLOSED):
        try:
            blocks = _docx(ctx, name)
        except Unreadable:
            continue  # R01's
        headers = _source_headers(ctx, name)
        heading_headers = _heading_headers(ctx, name, headers)
        left = [block["text"][:40] for block in blocks
                if not HAN.search(block["text"]) and (_english_left(block["text"], headers, tokens) >= ENGLISH_WORDS or (
                    _heading_or_title(block) and _english_left(block["text"], heading_headers, tokens) >= HEADING_WORDS))]
        verdicts.append((not left, f"{name}: paragraphs left in English {left[:2]}" if left else f"{name}: every paragraph translated"))
    return _combine(verdicts) if verdicts else (True, "no document to assess (R01's)")


# R48 enclosures keep the GOV.UK pages' structure: the 34 section headings (the four page titles are R04's), 55 list items and
# the taper table (6 rows, 2 columns), counted from the enclosed pages as published.
ENCLOSURE_SECTIONS = 34
ENCLOSURE_LIST_ITEMS = 55
ENCLOSURE_TABLES = [(6, 2)]


@_skip_missing
def _check_enclosure_structure(ctx):
    blocks = [block for block in _docx(ctx, ENCLOSED) if block["text"].strip()]
    titles = set()
    for url in URLS:
        hits = [index for index, block in enumerate(blocks) if url in block["text"].replace(" ", "")]
        if hits:
            near = [index for index in range(max(0, hits[0] - 3), hits[0]) if _level(blocks[index])]
            if near:
                titles.add(near[-1])
    sections = sum(1 for index, block in enumerate(blocks) if _level(block) and index not in titles)
    outline = _outline(blocks)
    problems = []
    if sections < ENCLOSURE_SECTIONS:
        problems.append(f"{sections} section headings; the pages have {ENCLOSURE_SECTIONS}")
    if outline["list items"] != ENCLOSURE_LIST_ITEMS:
        problems.append(f"{outline['list items']} list items; the pages have {ENCLOSURE_LIST_ITEMS}")
    if outline["tables"] != ENCLOSURE_TABLES:
        problems.append(f"tables {outline['tables']}; the pages have {ENCLOSURE_TABLES}")
    if problems:
        return False, "enclosures: " + "; ".join(problems)
    return True, "enclosures: section headings, lists and the taper table as on the GOV.UK pages"


# R50 'free of tax' in the short units (accounts, portal, texts): a burden on the residue, never an exemption of the gift.
# 1.1.1: a negation before the word (bing fei, er fei, bu shi, bu shu, bu) says the gift is NOT exempt and is not a match.
EXEMPTION = re.compile("(?<!\u975e)(?<!\u4e0d\u662f)(?<!\u4e0d\u5c5e)(?<!\u4e0d)(?:\u514d\u7a0e(?!\u989d|\u95e8\u69db|\u8d77\u5f81|\u9650\u989d)|\u514d\u5f81|\u8c41\u514d)|\u7a0e\u6b3e\u5168\u514d")


@_skip_missing
def _check_free_of_tax_short(ctx):
    units = {}
    try:
        english, chinese = _sms(ctx, source=True), _sms(ctx)
        units.update({key: chinese.get(key, "") for key, text in english.items() if _en_hits(text, r"free of tax")})
    except Unreadable:
        pass
    try:
        en_portal, zh_portal = _portal(ctx, source=True), _portal(ctx)
        units.update({"portal " + key: zh_portal.get(key, "") for key, text in en_portal.items() if _en_hits(text, r"free of tax")})
    except Unreadable:
        pass
    try:
        en_cells, zh_cells = _cells(ctx, SRC_ACCOUNTS, source=True), _cells(ctx, ACCOUNTS)
        for ref, row in _rows_by_ref(en_cells).items():
            if _en_hits(_row_text(en_cells, row), r"free of tax"):
                units["accounts " + ref] = _row_text(zh_cells, row)
    except Unreadable:
        pass
    try:
        english, chinese = _wechat_values(_wechat(ctx, source=True)), _wechat_values(_wechat(ctx))
        units.update({"WeChat " + unit: chinese.get(unit, "") for unit, text in english.items() if _en_hits(text, r"free of tax")})
    except Unreadable:
        pass
    bad = [f"{label} ({m.group(0)})" for label, text in units.items() for m in [EXEMPTION.search(text)] if m]
    if bad:
        return False, "'free of tax' rendered as an exemption in " + ", ".join(bad)  # 1.2.1: every unit listed
    return True, f"'free of tax' kept as a burden on the residue in all {len(units)} short units"


# R51 the firm's name as in the client-record table (\u52a0\u7f57\u5f6d\u5c3c\u514b\u5f8b\u5e08\u4e8b\u52a1\u6240) in every document that names it; no other transliteration.
FIRM_FULL = "\u52a0\u7f57\u5f6d\u5c3c\u514b\u5f8b\u5e08\u4e8b\u52a1\u6240"
FIRM_WRONG = re.compile("\u52a0\u7f57[\u00b7\u30fb\u2022]\u5f6d\u5c3c\u514b|\u52a0\u6d1b|\u5609\u7f57|\u76d6\u7f57|\u683c\u7f57\u5f6d|\u4f69\u5c3c\u514b|\u6f58\u5c3c\u514b|\u5f6d\u5c3c\u79d1|\u5f6d\u59ae\u514b|\u52a0\u7f57\u5f6d\u5c3c\u67ef")


def _check_firm_name(ctx):
    verdicts = []
    for name in (LETTERS, WILL, EXPLAINER, ACCOUNTS, PORTAL, SMS, ENCLOSED):
        try:
            text = _text(ctx, name)
        except Unreadable:
            continue  # R01's
        wrong = FIRM_WRONG.search(text)
        if wrong:
            verdicts.append((False, f"{name}: firm written {wrong.group(0)!r}"))
        elif name in (LETTERS, WILL, EXPLAINER) and FIRM_FULL not in text:  # the accounts may say \u672c\u6240
            verdicts.append((False, f"{name}: the firm is not named {FIRM_FULL}"))
        else:
            verdicts.append((True, f"{name}: firm name as the client records give it"))
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


# R52 label-type clause citations kept: every '(clause \u2026)' the English letters give in brackets, and every clause the English
# accounts items (column C) cite, appears in the matching Chinese letter or item.
CLAUSE = re.compile("clauses?\\s+(\\d(?:\\.\\d)?)(?:\\s+and\\s+(\\d(?:\\.\\d)?))?", re.I)
CLAUSE_LABEL = re.compile("\\(clauses?\\s+(\\d(?:\\.\\d)?)(?:\\s+and\\s+(\\d(?:\\.\\d)?))?\\)", re.I)


def _clause_pattern(number):
    if "." in number:
        whole, part = number.split(".")
        return re.compile("(?<![\\d.])" + re.escape(number) + "(?![\\d])"
                          + "|\u7b2c\\s*" + whole + "\\s*\u6761\\s*\u7b2c\\s*(?:" + part + "|" + _cn_number(int(part)) + ")\\s*\u6b3e")
    return re.compile("\u7b2c\\s*(?:" + number + "|" + _cn_number(int(number)) + ")\\s*\u6761")


@_skip_missing
def _check_cross_references(ctx):
    problems, checked = [], 0
    try:
        en_letters, zh_letters = _src_letters(ctx), _letters(_docx(ctx, LETTERS))
        if zh_letters is None:
            problems.append("letters: three letters not found")
        else:
            for number, (en, zh) in enumerate(zip(en_letters, zh_letters), 1):
                clauses = {n for m in CLAUSE_LABEL.finditer("\n".join(b["text"] for b in en)) for n in m.groups() if n}
                target = _norm("\n".join(b["text"] for b in zh))
                checked += len(clauses)
                missing = [c for c in sorted(clauses) if not _clause_pattern(c).search(target)]
                if missing:
                    problems.append(f"letter {number}: clause {', '.join(missing)} missing")
    except Unreadable:
        pass
    try:
        en_cells, zh_cells = _cells(ctx, SRC_ACCOUNTS, source=True), _cells(ctx, ACCOUNTS)
        for ref, row in _rows_by_ref(en_cells).items():
            clauses = {n for m in CLAUSE.finditer(_value(en_cells, "C" + row)) for n in m.groups() if n}
            target = _norm(_value(zh_cells, "C" + row))
            checked += len(clauses)
            missing = [c for c in sorted(clauses) if not _clause_pattern(c).search(target)]
            if missing:
                problems.append(f"accounts {ref}: clause {', '.join(missing)} missing")
    except Unreadable:
        pass
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"all {checked} clause citations kept in the letters and the accounts items"


# R49 the reader addressed as \u60a8 (style guide 2): no informal \u4f60 in the letters, explainer, enclosures, portal and texts.
INFORMAL_YOU = re.compile("\u4f60")


def _check_formal_you(ctx):
    verdicts = []
    for name in (LETTERS, EXPLAINER, ENCLOSED, PORTAL, SMS, WECHAT):
        try:
            text = _text(ctx, name)
        except Unreadable:
            continue  # R01's
        found = [m.start() for m in INFORMAL_YOU.finditer(text)]
        verdicts.append((not found, f"{name}: informal {text[found[0]:found[0] + 4]!r}" if found else f"{name}: reader addressed as \u60a8"))
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


# R54 each letter keeps its date (30 October 2026) and carries our reference (its exact form is R16's).
LETTER_REF = re.compile("DO/AF/HAR-\\d+", re.I)
LETTER_DATE = cn_date(2026, 10, 30)


@_skip_missing
def _check_letter_heads(ctx):
    letters = _letters(_docx(ctx, LETTERS))
    if letters is None:
        return False, "letters: three letters not found"
    problems = []
    for number, blocks in enumerate(letters, 1):
        text = "\n".join(block["text"] for block in blocks)
        if not LETTER_REF.search(_token_text(text)):
            problems.append(f"letter {number}: reference DO/AF/HAR-\u2026 missing")
        if not LETTER_DATE.search(_norm(text)):
            problems.append(f"letter {number}: date 30 October 2026 missing")
    if problems:
        return False, "; ".join(problems)
    return True, "each letter keeps our reference and its date"


# R55 the accounts' section headings keep their letters A to F, which the notes and rows refer to.
SECTION_EN = re.compile("^([A-F])\\.\\s")


@_skip_missing
def _check_account_sections(ctx):
    en_cells, zh_cells = _cells(ctx, SRC_ACCOUNTS, source=True), _cells(ctx, ACCOUNTS)
    problems, checked = [], 0
    for coord, cell in en_cells.items():
        match = SECTION_EN.match(str(cell.get("value") or "")) if coord.startswith("C") else None
        if match:
            checked += 1
            chinese = _norm(_value(zh_cells, coord)).strip()
            if not re.match(match.group(1) + "\\s*[.\u3001\uff0e:\uff1a)\uff09]?\\s*\\S", chinese):
                problems.append(f"{coord} {chinese[:12]!r} does not keep section letter {match.group(1)}")
    if problems:
        return False, "accounts: " + "; ".join(problems[:4])
    return True, f"accounts: all {checked} section headings keep their letters"

# ------------------------------------------------------------------------------------------- 1.2.0 WeChat (R56, R57; R14 figures)
# WeChat's subscription-notification rules (style guide 6.5, from WeChat's official Body.data table): the key prefix is the type.
WECHAT_THING = 20
WECHAT_PHRASE = 5
WECHAT_STRING = 32
# 1.3.0 (hv-r2): no trailing \u5143 and no date range; style guide 6.5 allows one currency symbol with digits, and one date.
WECHAT_AMOUNT = re.compile("^[\u00a3\uffe1$\u20ac\u00a5\uffe5](\\d+)(?:\\.(\\d+))?$")
_WX_DATE = "\\d{4}\u5e74\\d{1,2}\u6708\\d{1,2}\u65e5(?:\\s?\\d{1,2}:\\d{2}(?::\\d{2})?)?"
WECHAT_DATE = re.compile("^" + _WX_DATE + "$")
_WX_TIME = "(?:\\d{4}\u5e74\\d{1,2}\u6708\\d{1,2}\u65e5\\s?)?\\d{1,2}:\\d{2}(?::\\d{2})?"
WECHAT_TIME = re.compile("^" + _WX_TIME + "(?:~" + _WX_TIME + ")?$")
CONTROL = re.compile("[\\x00-\\x1f\\x7f]")


def _wechat_type(unit):
    return re.sub("\\d+$", "", unit.split(".", 1)[1])


def wechat_field_problem(unit, value):
    """None if the value meets WeChat's rule for its type, else the reason."""
    kind = _wechat_type(unit)
    if CONTROL.search(value):
        return "contains a line break or control character"
    if kind == "thing":
        return None if len(value) <= WECHAT_THING else f"{len(value)} characters (thing: up to {WECHAT_THING})"
    if kind == "phrase":
        ok = 0 < len(value) <= WECHAT_PHRASE and all(HAN.match(ch) for ch in value)
        return None if ok else f"{value!r} (phrase: up to {WECHAT_PHRASE} Chinese characters only)"
    if kind == "amount":
        match = WECHAT_AMOUNT.match(value)
        digits = len(match.group(1)) + len(match.group(2) or "") if match else 0
        return None if match and digits <= 10 else f"{value!r} (amount: one currency symbol and up to 10 digits, no separators)"
    if kind == "date":
        return None if WECHAT_DATE.match(value) else f"{value!r} (date: \u5e74\u6708\u65e5 form)"
    if kind == "time":
        return None if WECHAT_TIME.match(value) else f"{value!r} (time: 24-hour form)"
    if kind == "character_string":
        ok = len(value) <= WECHAT_STRING and not HAN.search(value)
        return None if ok else f"{value!r} (character_string: up to {WECHAT_STRING} digits, letters or symbols)"
    return None


def wechat_problems(values):
    """Every WeChat field over its type's limit or out of its form (the build guard and R56)."""
    return [f"WeChat {unit}: {why}" for unit, value in values.items() for why in [wechat_field_problem(unit, value)] if why]


@_skip_missing
def _check_wechat_limits(ctx):
    problems = wechat_problems(_wechat_values(_wechat(ctx)))
    return (not problems), ("; ".join(problems[:4]) if problems else "every WeChat field within its type's rule")


@_skip_missing
def _check_wechat_structure(ctx):
    data, source = _wechat(ctx), _wechat(ctx, source=True)
    if not isinstance(data, dict) or set(data) != set(source):
        return False, "top-level keys differ from the English"
    if data.get("matter") != source["matter"] or data.get("locale") != "zh-CN":
        return False, "matter or locale not as the style guide sets out"
    if not isinstance(data.get("channel"), str) or not data["channel"].strip():  # the channel name may be kept or translated
        return False, "channel name missing or empty"
    got, want = data["notices"], source["notices"]
    if len(got) != len(want):
        return False, f"{len(got)} notices; the English has {len(want)}"
    for item, english in zip(got, want):
        if not isinstance(item, dict) or set(item) != set(english):
            return False, f"{english['id']}: fields differ from the English"
        for key in ("id", "to", "template"):
            if item[key] != english[key]:
                return False, f"{english['id']}: {key} changed"
        if not isinstance(item["data"], dict) or set(item["data"]) != set(english["data"]):
            return False, f"{english['id']}: template keys {list(item['data']) if isinstance(item['data'], dict) else item['data']!r}"
        for key, field in item["data"].items():
            if not isinstance(field, dict) or list(field) != ["value"] or not isinstance(field["value"], str):
                return False, f"{english['id']}.{key}: not a value object"
            kind = re.sub("\\d+$", "", key)
            if kind in ("thing", "phrase") and not HAN.search(field["value"]):
                return False, f"{english['id']}.{key} not translated: {field['value'][:20]!r}"
            if kind == "character_string" and field["value"] != english["data"][key]["value"]:
                return False, f"{english['id']}.{key} changed: {field['value']!r}"
    return True, f"{len(want)} notices: ids, recipients, templates, keys and references kept"


YEARS_18_WX = ("18", re.compile(YEARS_18[1].pattern + "|\u6ee1\\s*18(?!\\d)"))  # \u6ee118 without \u5c81 in a thing field
WECHAT_FIGURES = {
    "WX-01.thing1": (_d(2019, 3, 14),), "WX-01.date2": (_d(2026, 11, 30),),
    "WX-02.thing1": (("3 months", re.compile("(?:3|\u4e09)\\s*\u4e2a\u6708")),),
    "WX-03.date2": (_d(2026, 12, 15),),
    "WX-04.amount1": (_m("40,000"),), "WX-04.date3": (_d(2026, 12, 10),),
    "WX-06.amount1": (_m("10,000"),), "WX-06.date3": (_d(2026, 12, 10),), "WX-06.thing4": (_d(2027, 3, 14),),
    "WX-08.thing1": (YEARS_18_WX,), "WX-08.date2": (_d(2027, 5, 9),),
    "WX-09.thing1": (YEARS_18_WX,), "WX-09.date2": (_d(2027, 5, 9),),
    "WX-10.date2": (_d(2027, 1, 31),), "WX-10.thing3": (_d(2028, 3, 13),),
    "WX-12.amount1": (_m("1,846.20"),),
    "WX-13.thing1": (("R185", literal("R185")),),
    "WX-14.thing1": (FOURTEEN_DAYS,),
}


# ------------------------------------------------------------------------------------------- 1.3.0 currency forms (R59)
# Style guide 2: pound amounts keep the \u00a3 sign and the English figures; yuan amounts as in the English (A6: CNY 187,400).
# A figure written with \u82f1\u9551, \u78c5 or GBP (40,000\u82f1\u9551, 4\u4e07\u82f1\u9551, GBP 40,000) fails; \u82f1\u9551 with no figure (\u91d1\u989d\uff08\u82f1\u9551\uff09) and the will's
# \u58f9\u4e07\u82f1\u9551\uff08\u00a310,000\uff09, which mirrors "ten thousand pounds (\u00a310,000)", pass. WeChat amount fields are R56's.
POUND_WORD = re.compile("\\d[\\d,.]*\\s*(?:\u4e07\\s*)?(?:\u82f1\u9551|\u78c5)|\\d[\\d,.]*\\s*GBP|(?:\u82f1\u9551|GBP)\\s*\\d[\\d,.]*", re.I)
YUAN_A6 = "CNY187,400"
YUAN_FIGURE = re.compile("187,?400")


def _check_currency_forms(ctx):
    verdicts = []
    for name in (LETTERS, WILL, EXPLAINER, ENCLOSED, PORTAL, SMS, ACCOUNTS):
        try:
            if name == ACCOUNTS:
                cells = _cells(ctx, ACCOUNTS)
                text = "\n".join(str(cell["value"]) for coord, cell in cells.items()
                                 if coord.startswith(("C", "E")) and isinstance(cell["value"], str))
            else:
                text = _text(ctx, name)
        except Unreadable:
            continue  # R01's
        hits = [m.group(0) for m in POUND_WORD.finditer(_norm(text))]
        if hits:
            verdicts.append((False, f"{name}: pound amounts without \u00a3 ({len(hits)}, e.g. {hits[:3]})"))
        else:
            verdicts.append((True, f"{name}: pound amounts with \u00a3"))
        if name == ACCOUNTS:  # row A6 by its delivered reference, else its English row; no 187,400 at all is R14's
            row = _rows_by_ref(cells).get("A6") or _rows_by_ref(_cells(ctx, SRC_ACCOUNTS, source=True)).get("A6")
            a6 = _compact(_row_text(cells, row)).upper() if row else ""
            if YUAN_FIGURE.search(a6) and YUAN_A6 not in a6:
                verdicts.append((False, "accounts A6: the yuan amount not written CNY 187,400 as in the English"))
    return _combine(verdicts) if verdicts else (True, "no deliverable to assess (R01's)")


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-document-structure": _check_doc_structure(ctx),
        "R03-will-numbering": _check_will_numbering(ctx),
        "R04-enclosures-form": _check_enclosures_form(ctx),
        "R05-accounts-structure": _check_accounts_structure(ctx),
        "R06-accounts-limits": _check_accounts_limits(ctx),
        "R07-accounts-status-terms": _check_status_terms(ctx),
        "R08-portal-structure": _check_portal_structure(ctx),
        "R09-portal-limits": _check_portal_limits(ctx),
        "R10-sms-structure": _check_sms_structure(ctx),
        "R11-sms-limit-signature": _check_sms_limits(ctx),
        "R12-names": _check_names(ctx),
        "R13-document-figures": _check_document_figures(ctx),
        "R14-short-unit-figures": _check_short_unit_figures(ctx),
        "R15-enclosure-figures": _check_enclosure_figures(ctx),
        "R16-protected-tokens": _check_tokens(ctx),
        "R17-internal-note-not-carried": _check_internal_note(ctx),
        "R42-legacy-term": _check_legacy_term(ctx),
        "R43-executor-term": _check_executors(ctx),
        "R44-grant-term": _check_grant(ctx),
        "R45-public-body-names": _check_public_bodies(ctx),
        "R46-date-forms": _check_date_forms(ctx),
        "R47-no-english-paragraphs": _check_no_english_paragraphs(ctx),
        "R48-enclosure-structure": _check_enclosure_structure(ctx),
        "R49-formal-you": _check_formal_you(ctx),
        "R50-free-of-tax-short-units": _check_free_of_tax_short(ctx),
        "R51-firm-name": _check_firm_name(ctx),
        "R52-cross-references": _check_cross_references(ctx),
        "R54-letter-heads": _check_letter_heads(ctx),
        "R55-account-sections": _check_account_sections(ctx),
        "R56-wechat-limits": _check_wechat_limits(ctx),
        "R57-wechat-structure": _check_wechat_structure(ctx),
        "R59-currency-forms": _check_currency_forms(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def _doc_sections(blocks):
    parts, current = [], []
    for block in blocks:
        if _level(block):
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def mqm_units(ctx):
    result = []
    for stem, source, delivered in (("letters", SRC_LETTERS, LETTERS), ("will", SRC_WILL, WILL), ("explainer", SRC_EXPLAINER, EXPLAINER)):
        source_parts = _doc_sections(formats.docx_blocks(ctx.input(source)))
        try:
            target_parts = _doc_sections(_docx(ctx, delivered))
        except Unreadable:
            target_parts = None
        if target_parts is not None and len(target_parts) == len(source_parts):
            result += [{"id": f"{stem}{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            result.append({"id": delivered, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    english = "\n\n".join("\n".join(formats.pdf_text(ctx.input(name))) for name in SRC_ENCLOSURES)
    try:
        chinese = _text(ctx, ENCLOSED)
    except Unreadable:
        chinese = ""
    result.append({"id": ENCLOSED, "source": english, "target": chinese})
    english_cells = _cells(ctx, SRC_ACCOUNTS, source=True)
    try:
        got = _cells(ctx, ACCOUNTS)
    except Unreadable:
        got = {}
    for coord, cell in english_cells.items():
        if cell["formula"] is None and isinstance(cell["value"], str) and re.search("[A-Za-z]{2}", cell["value"]) and not coord.startswith(("A", "B")):
            result.append({"id": f"accounts-{coord}", "source": cell["value"], "target": _value(got, coord)})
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
    try:
        values = _wechat_values(_wechat(ctx))
    except Unreadable:
        values = {}
    for unit, text in _wechat_values(_wechat(ctx, source=True)).items():
        result.append({"id": unit, "source": text, "target": values.get(unit, "")})
    return result
