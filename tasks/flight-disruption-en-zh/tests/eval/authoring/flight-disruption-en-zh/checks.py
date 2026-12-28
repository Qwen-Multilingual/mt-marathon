"""Deterministic checks and MQM unit alignment for flight-disruption-en-zh.

Four counting rules are implemented once here, as the packet states them: chars() for SMS and push
(messages/channel-spec.en.md 2.3, 3.3), width() for the claim form (web/claim-form-notes.en.md 2), utf8() for the WeChat
macros (contact-centre/cc-macros.en.xlsx, Read me 2-3) and ivr_seconds() for the IVR prompts
(contact-centre/ivr-voice-spec.en.md 2-3). build.py enforces the same limits on the golden package and the alternatives.
Non-ASCII characters in string literals are written as escapes (the readable source is kept by the author).
"""
import json
import re
import unicodedata
from pathlib import Path

from tools.mtm import formats

EMAILS = "disruption-emails.zh-CN.docx"
SMSPUSH = "sms-push.zh-CN.json"
CORR = "correction-messages.zh-CN.json"
CLAIM = "claim-form.zh-CN.json"
TABLE = "care-compensation.zh-CN.xlsx"
MACROS = "cc-macros.zh-CN.xlsx"
IVR = "ivr-prompts.zh-CN.xlsx"
FAQ = "disruption-faq.zh-CN.md"
NOTICE = "passenger-rights-notice.zh-CN.docx"
NOTES = "duty-briefing-notes.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (EMAILS, SMSPUSH, CORR, CLAIM, TABLE, MACROS, IVR, FAQ, NOTICE, NOTES, QUERIES)
SRC_EMAILS = "messages/email-templates.en.docx"
SRC_EXPORT = "messages/sms-push-export.en.json"
SRC_CLAIM = "web/claim-form-strings.en.json"
SRC_TABLE = "tables/care-and-compensation.en.xlsx"
SRC_MACROS = "contact-centre/cc-macros.en.xlsx"
SRC_IVR = "contact-centre/ivr-prompts.en.xlsx"
SRC_FAQ = "web/disruption-faq.en.md"
SRC_NOTICE = "notices/passenger-rights-notice.en.docx"
SRC_BRIEFING = "contact-centre/duty-briefing-2026-11-14.en.txt"
SRC_TM_EN = "tm/disruption-faq-2025-26.en.md"
SRC_TM_ZH = "tm/disruption-faq-2025-26.zh-CN.md"

# ------------------------------------------------------------------------------------------- packet limits
SMS_LIMIT = 134                                            # channel spec 2.2 (characters)
PUSH_LIMITS = {"title": 40, "body": 100}                   # channel spec 3.2 (characters)
CLAIM_LIMITS = {"heading": 40, "label": 40, "option": 40, "button": 20, "help": 92, "error": 92}   # claim notes 2
MACRO_LIMITS = {"C": 1024, "D": 128, "E": 128, "F": 128, "G": 1024}                              # macros Read me 2
IVR_LIMITS = {"announcement": 30.0, "menu": 20.0, "info": 40.0}                                  # voice spec 3
CHANNEL_FIELDS = {"sms": ("text",), "push": ("title", "body")}
SENT = ("SMS-06", "PUSH-02", "SMS-01", "SMS-02", "SMS-03", "SMS-04", "SMS-05", "PUSH-01")
CORRECTIONS = {"SMS-01-C": ("sms", "SMS-01"), "SMS-02-C": ("sms", "SMS-02"), "PUSH-01-C": ("push", "PUSH-01")}
CORRECTION_MARK = "\u66f4\u6b63"
TABLE_SHEETS = ("Care", "Compensation", "Station allowances")
TABLE_COLUMNS = "BCDE"
MACRO_COLUMNS = "CDEFG"


def chars(text):
    """SMS and push: every character counts one."""
    return len(text)


WIDE_EXTRA = set("\u201c\u201d\u2018\u2019\u2026\u2014\u00b7")


def width(text):
    """Claim form: Chinese characters and full-width punctuation count 2 (the notes name \u201c \u201d \u2018 \u2019 \u2026 \u2014 \u00b7 among them), every
    other character 1."""
    return sum(2 if unicodedata.east_asian_width(ch) in "WF" or ch in WIDE_EXTRA else 1 for ch in text)


def utf8(text):
    """WeChat macros: UTF-8 bytes."""
    return len(text.encode("utf-8"))


IVR_UNIT = re.compile("[\u4e00-\u9fff0-9A-Za-z\uff10-\uff19\uff21-\uff3a\uff41-\uff5a]")


def ivr_seconds(text):
    """IVR: (Chinese characters + digits + Latin letters, \u00a3 and % counting 2) / 4.5, plus 0.3 s per comma, enumeration
    comma, semicolon or colon and 0.6 s per full stop, question mark or exclamation mark, of either width."""
    units = len(IVR_UNIT.findall(text)) + 2 * sum(text.count(ch) for ch in "\u00a3%\uff05")
    short = sum(text.count(ch) for ch in "\uff0c,\u3001\uff1b;\uff1a:")
    long = sum(text.count(ch) for ch in "\u3002.\uff1f?\uff01!")
    return units / 4.5 + 0.3 * short + 0.6 * long


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff04\uff05\uff0e\uff0d\uff0f\uff1a\u00a3", "0123456789$%.-/:\u00a3")
SPACE = re.compile("[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]+")
HAN = re.compile("[\u4e00-\u9fff]")
PUNCT = str.maketrans({"\uff0c": ",", "\uff1b": ";", "\uff1a": ":", "\uff08": "(", "\uff09": ")", "\uff01": "!", "\uff1f": "?", "\u201c": '"', "\u201d": '"',
                       "\u2018": "'", "\u2019": "'", "\u3001": ","})


def _norm(text):
    return (text or "").translate(WIDTH)


def _compact(text):
    return SPACE.sub("", _norm(text))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:2]))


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


def _md(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _json(ctx, name, source=False):
    try:
        return json.loads(_md(ctx, name, source))
    except ValueError as exc:
        raise Unreadable(f"{name} is not valid JSON: {type(exc).__name__}") from None


def _cells(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    run.__name__ = function.__name__
    return run


def _value(cells, coord):
    value = (cells.get(coord) or {}).get("value")
    return "" if value is None else str(value)


def _rows(sheet):
    return sorted({int(re.sub("[A-Z]+", "", coord)) for coord in sheet})


# ------------------------------------------------------------------------------------------- unit extraction
ALL_LEVELS = tuple(range(1, 10))
HEADING_STYLE = re.compile("(?:Heading|\u6807\u9898)\\s*([1-9])")


def heading_level(style):
    """The outline level of a heading style (Heading 2, \u6807\u9898 2), or None for an ordinary paragraph."""
    match = HEADING_STYLE.match(style or "")
    return int(match.group(1)) if match else None


def _docx_sections(blocks, levels=ALL_LEVELS):
    """[(heading, text)] split at headings of the given outline levels; the part before the first heading is section 0."""
    sections, heading, lines = [], "", []
    for block in blocks:
        level = heading_level(block.get("style"))
        if level is not None and level in levels:
            sections.append((heading, "\n".join(lines)))
            heading, lines = block["text"], []
        else:
            lines.append(block["text"])
    sections.append((heading, "\n".join(lines)))
    return sections


def template_level(blocks):
    """The single heading level the email templates sit at (R02): the topmost level used, or the next one down when
    the topmost is used once by a leading title heading, as the notice is already read."""
    levels = [level for level in (heading_level(block.get("style")) for block in blocks) if level is not None]
    if not levels:
        return 1
    top = min(levels)
    below = [level for level in levels if level != top]
    if below and levels[0] == top and levels.count(top) == 1:
        return min(below)
    return top


EMAIL_ID = re.compile(r"(?<![A-Za-z0-9])E(\d)(?!\d)")


def email_sections(ctx, source=False):
    """{E1: text} of the template sections (heading included)."""
    blocks = _docx(ctx, SRC_EMAILS if source else EMAILS, source)
    result = {}
    for heading, text in _docx_sections(blocks, (template_level(blocks),)):
        match = EMAIL_ID.search(heading)
        if match and f"E{match.group(1)}" not in result:
            result[f"E{match.group(1)}"] = heading + "\n" + text
    return result


def email_units(ctx):
    english, chinese = email_sections(ctx, True), email_sections(ctx)
    return {key: (text, chinese.get(key, "")) for key, text in english.items()}


def export_items(ctx, source=False):
    data = _json(ctx, SRC_EXPORT if source else SMSPUSH, source)
    if not isinstance(data, dict) or not isinstance(data.get("items"), list):
        raise Unreadable("SMS and push export: no items list")
    return data


def export_units(ctx):
    """{(ID, field): (english, chinese)} for every unsent item."""
    english = {item["id"]: item for item in export_items(ctx, True)["items"]}
    delivered = {item.get("id"): item for item in export_items(ctx)["items"] if isinstance(item, dict)}
    units = {}
    for ident, item in english.items():
        if item["status"] == "sent":
            continue
        block = (delivered.get(ident) or {}).get("zh-CN")
        block = block if isinstance(block, dict) else {}
        for field, text in item["en"].items():
            value = block.get(field)
            units[(ident, field)] = (text, value if isinstance(value, str) else "")
    return units


def correction_items(ctx):
    data = _json(ctx, CORR)
    items = data.get("items") if isinstance(data, dict) else None
    if not isinstance(items, list):
        raise Unreadable("correction file: no items list")
    return {item.get("id"): item for item in items if isinstance(item, dict)}


def correction_text(ctx, ident, field):
    block = (correction_items(ctx).get(ident) or {}).get("zh-CN")
    value = block.get(field) if isinstance(block, dict) else None
    return value if isinstance(value, str) else ""


def claim_strings(ctx, source=False):
    data = _json(ctx, SRC_CLAIM if source else CLAIM, source)
    if not isinstance(data, dict) or not isinstance(data.get("strings"), list):
        raise Unreadable("claim form: no strings list")
    return data


def claim_units(ctx):
    """{key: (type, english, chinese)}."""
    english = claim_strings(ctx, True)["strings"]
    delivered = {item.get("key"): item for item in claim_strings(ctx)["strings"] if isinstance(item, dict)}
    units = {}
    for item in english:
        value = (delivered.get(item["key"]) or {}).get("zh-CN")
        units[item["key"]] = (item["type"], item["en"], value if isinstance(value, str) else "")
    return units


def _id_rows(sheet):
    return {_value(sheet, f"A{row}"): row for row in _rows(sheet) if row > 1}


def table_units(ctx):
    """{(sheet, ID or 'header', column): (english, chinese)} for columns B-E of the three table sheets."""
    english, chinese = _cells(ctx, SRC_TABLE, True), _cells(ctx, TABLE)
    units = {}
    for name in TABLE_SHEETS:
        if name not in chinese:
            raise Unreadable(f"care table: no sheet named {name}")
        en_sheet, zh_sheet = english[name], chinese[name]
        en_rows, zh_rows = _id_rows(en_sheet), _id_rows(zh_sheet)
        for column in TABLE_COLUMNS:
            units[(name, "header", column)] = (_value(en_sheet, f"{column}1"), _value(zh_sheet, f"{column}1"))
        for ident, row in en_rows.items():
            for column in TABLE_COLUMNS:
                zh = _value(zh_sheet, f"{column}{zh_rows[ident]}") if ident in zh_rows else ""
                units[(name, ident, column)] = (_value(en_sheet, f"{column}{row}"), zh)
    return units


def macro_units(ctx):
    """{(ID, column): (english, chinese)} for columns C-G of the Macros sheet."""
    english, chinese = _cells(ctx, SRC_MACROS, True), _cells(ctx, MACROS)
    if "Macros" not in chinese:
        raise Unreadable("macros: no sheet named Macros")
    en_sheet, zh_sheet = english["Macros"], chinese["Macros"]
    en_rows, zh_rows = _id_rows(en_sheet), _id_rows(zh_sheet)
    units = {}
    for ident, row in en_rows.items():
        for column in MACRO_COLUMNS:
            zh = _value(zh_sheet, f"{column}{zh_rows[ident]}") if ident in zh_rows else ""
            units[(ident, column)] = (_value(en_sheet, f"{column}{row}"), zh)
    return units


def macro_replies(ctx):
    """{ID: (english, chinese)}: the reply, buttons and closing of each macro, joined."""
    units = macro_units(ctx)
    result = {}
    for (ident, column), (english, chinese) in units.items():
        en, zh = result.get(ident, ("", ""))
        result[ident] = ((en + "\n" + english).strip(), (zh + "\n" + chinese).strip())
    return result


def ivr_units(ctx):
    """{ID: (type, english, chinese)}."""
    english, chinese = _cells(ctx, SRC_IVR, True), _cells(ctx, IVR)
    if "Prompts" not in chinese:
        raise Unreadable("IVR: no sheet named Prompts")
    en_sheet, zh_sheet = english["Prompts"], chinese["Prompts"]
    zh_rows = _id_rows(zh_sheet)
    units = {}
    for ident, row in _id_rows(en_sheet).items():
        zh = _value(zh_sheet, f"E{zh_rows[ident]}") if ident in zh_rows else ""
        units[ident] = (_value(en_sheet, f"C{row}"), _value(en_sheet, f"D{row}"), zh)
    return units


FAQ_Q = re.compile(r"^#{2,6}\s*(?:\*\*)?\s*(?:Q|\u95ee\u9898|\u95ee)?\s*(\d+)", re.M)   # Q1., 1., \u95ee\u98981\uff1a (any prefix is R02's)


def faq_sections(text):
    """{n: text} for each numbered question heading (Qn, n or \u95ee\u9898n; heading line included) up to the next heading; 0
    for the part before the first question."""
    sections, current, lines = {}, 0, []
    for line in text.split("\n"):
        match = FAQ_Q.match(line)
        if match:
            sections[current] = "\n".join(lines)
            current, lines = int(match.group(1)), [line]
        elif re.match(r"^#{1,2}\s", line):
            sections[current] = "\n".join(lines)
            current, lines = -1, [line]
        else:
            lines.append(line)
    sections[current] = "\n".join(lines)
    sections.pop(-1, None)
    return sections


def faq_units(ctx, intro=False):
    english, chinese = faq_sections(_md(ctx, SRC_FAQ, True)), faq_sections(_md(ctx, FAQ))
    return {n: (text, chinese.get(n, "")) for n, text in english.items() if n > 0 or intro}


NOTICE_LEVELS = ALL_LEVELS


def notice_sections(ctx, source=False):
    """Sections split at headings of any level (parts and sections need not be Heading 1 and 2)."""
    blocks = _docx(ctx, SRC_NOTICE if source else NOTICE, source)
    return [heading + "\n" + text for heading, text in _docx_sections(blocks, NOTICE_LEVELS)]


def notice_units(ctx):
    english, chinese = notice_sections(ctx, True), notice_sections(ctx)
    if len(chinese) == len(english) + 1:   # a leading title heading: fold it into the opening section
        chinese = [chinese[0] + "\n" + chinese[1]] + chinese[2:]
    if len(english) == len(chinese):
        return {f"notice{n}": (e, c) for n, (e, c) in enumerate(zip(english, chinese))}
    return {"notice": ("\n".join(english), "\n".join(chinese))}


def notice_headings(blocks):
    """[(level, text)] of the heading blocks (Heading n / \u6807\u9898 n), in order."""
    found = []
    for block in blocks:
        match = re.match(r"(?:Heading|\u6807\u9898)\s*(\d)", block.get("style") or "")
        if match:
            found.append((int(match.group(1)), block["text"]))
    return found


def all_units(ctx):
    """[(label, english, chinese)] for every aligned unit of every Chinese deliverable except the corrections."""
    units, problems = [], []
    sources = (
        ("emails", lambda: {k: v for k, v in email_units(ctx).items()}),
        ("export", lambda: {f"{i}.{f}": v for (i, f), v in export_units(ctx).items()}),
        ("claim form", lambda: {k: (e, z) for k, (t, e, z) in claim_units(ctx).items()}),
        ("table", lambda: {f"{s}:{i}:{c}": v for (s, i, c), v in table_units(ctx).items()}),
        ("macros", lambda: {f"{i}{c}": v for (i, c), v in macro_units(ctx).items()}),
        ("IVR", lambda: {k: (e, z) for k, (t, e, z) in ivr_units(ctx).items()}),
        ("FAQ", lambda: {f"Q{n}": v for n, v in faq_units(ctx, intro=True).items()}),
        ("notice", lambda: notice_units(ctx)),
        ("briefing notes", lambda: {"notes": (_md(ctx, SRC_BRIEFING, True), _md(ctx, NOTES))}),
    )
    for name, function in sources:
        try:
            units += [(f"{name} {key}", e, z) for key, (e, z) in function().items()]
        except Unreadable as exc:
            problems.append(str(exc))
    return units, problems


# ------------------------------------------------------------------------------------------- limits (shared with build)
class _Dir:
    def __init__(self, path):
        self.output_dir = Path(path)

    def output(self, name):
        path = self.output_dir / name
        return path if path.is_file() else None

    def input(self, name):
        raise Unreadable("no inputs")


def _export_limit_problems(items):
    problems = []
    for ident, channel, block in items:
        for field, text in (block or {}).items():
            if not isinstance(text, str):
                continue
            if channel == "sms" and field == "text" and chars(text) > SMS_LIMIT:
                problems.append(f"{ident}.text {chars(text)} > {SMS_LIMIT}")
            if channel == "push" and field in PUSH_LIMITS and chars(text) > PUSH_LIMITS[field]:
                problems.append(f"{ident}.{field} {chars(text)} > {PUSH_LIMITS[field]}")
    return problems


def _claim_limit_problems(strings):
    problems = []
    for item in strings:
        if not isinstance(item, dict):
            continue
        limit = CLAIM_LIMITS.get(item.get("type"))
        text = item.get("zh-CN") if isinstance(item.get("zh-CN"), str) else ""
        if limit and width(text) > limit:
            problems.append(f"{item.get('key')} {width(text)} > {limit}")
    return problems


def _macro_limit_problems(sheet):
    problems = []
    for row in _rows(sheet):
        if row == 1:
            continue
        for column, limit in MACRO_LIMITS.items():
            text = _value(sheet, f"{column}{row}")
            if utf8(text) > limit:
                problems.append(f"{_value(sheet, f'A{row}')} {column} {utf8(text)} bytes > {limit}")
    return problems


def _ivr_limit_problems(sheet):
    problems = []
    for row in _rows(sheet):
        if row == 1:
            continue
        kind, text = _value(sheet, f"C{row}"), _value(sheet, f"E{row}")
        limit = IVR_LIMITS.get(kind)
        if limit and ivr_seconds(text) > limit:
            problems.append(f"{_value(sheet, f'A{row}')} {ivr_seconds(text):.1f} s > {limit:.0f} s")
    return problems


def limit_problems(out_dir):
    """Every constrained unit of a delivered package over its packet limit (used by build.py)."""
    ctx = _Dir(out_dir)
    export = _json(ctx, SMSPUSH)
    items = [(i["id"], i["channel"], i.get("zh-CN")) for i in export["items"] if i["status"] != "sent"]
    items += [(i["id"], i["channel"], i.get("zh-CN")) for i in correction_items(ctx).values()]
    problems = _export_limit_problems(items)
    problems += _claim_limit_problems(_json(ctx, CLAIM)["strings"])
    problems += _macro_limit_problems(_cells(ctx, MACROS)["Macros"])
    problems += _ivr_limit_problems(_cells(ctx, IVR)["Prompts"])
    return problems


# ------------------------------------------------------------------------------------------- R01-R02 delivery
def _text(ctx, name):
    if name in (EMAILS, NOTICE):
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name in (TABLE, MACROS, IVR):
        return "\n".join(str(cell["value"]) for cells in _cells(ctx, name).values() for cell in cells.values()
                         if cell["value"] is not None)
    if name in (SMSPUSH, CORR, CLAIM):
        return json.dumps(_json(ctx, name), ensure_ascii=False)
    return _md(ctx, name)


def check_open(ctx):
    verdicts = []
    for name in DELIVERABLES:
        try:
            ok = bool(_text(ctx, name).strip())
            verdicts.append((ok, f"{name} opens" if ok else f"{name} is empty"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


CN_ORDINAL = "\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341"
POINT = r"(\d{1,2})\s*[.\u3001\uff0e)\uff09]|([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+)\s*\u3001"
POINT_HEADING = re.compile(r"^(#{1,6})\s*(?:\*\*)?\s*(?:" + POINT + ")", re.M)
POINT_LINE = re.compile(r"^(?:\*\*)?(?:" + POINT + ")", re.M)   # top-level list items (no indentation)
QUERY_ONE = re.compile(r"^\s*(?:#{1,6}\s*)?(?:\*\*)?\s*(?:(?:Query|Q)\s*1\b|1[.)])", re.M)


def _ordinal(digits, chinese):
    if digits:
        return int(digits)
    if chinese in CN_ORDINAL:
        return CN_ORDINAL.index(chinese) + 1
    if len(chinese) == 2 and chinese[0] == "\u5341":
        return 10 + CN_ORDINAL.index(chinese[1]) + 1
    if len(chinese) == 2 and chinese[1] == "\u5341":
        return 10 * (CN_ORDINAL.index(chinese[0]) + 1)
    if len(chinese) == 3 and chinese[1] == "\u5341":
        return 10 * (CN_ORDINAL.index(chinese[0]) + 1) + CN_ORDINAL.index(chinese[2]) + 1
    return -1


def briefing_points(text):
    """Point numbers of the briefing notes: the numbered headings of the top numbered heading level when headings are
    used (numbered sub-lists inside a point are then free), otherwise the top-level numbered list items."""
    headings = [(len(m.group(1)), _ordinal(m.group(2), m.group(3))) for m in POINT_HEADING.finditer(text)]
    if headings:
        top = min(level for level, n in headings)
        return [n for level, n in headings if level == top]
    return [_ordinal(m.group(1), m.group(2)) for m in POINT_LINE.finditer(text)]


def notice_structure_ok(blocks):
    """Two part headings, then nine section headings one level below, as in the English; a leading title heading
    is allowed."""
    levels = [level for level, text in notice_headings(blocks)]
    if len(levels) == 12:
        levels = levels[1:]
    return len(levels) == 11 and levels[0] == levels[1] and len(set(levels[2:])) == 1 and levels[2] > levels[0], levels


def check_structure(ctx):
    verdicts = []
    try:
        ids = list(email_sections(ctx))
        ok = ids == [f"E{n}" for n in range(1, 9)]
        verdicts.append((ok, "email templates E1-E8 in order" if ok else f"email template headings {ids}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        english, chinese = _md(ctx, SRC_FAQ, True), _md(ctx, FAQ)
        got = [int(m.group(1)) for m in FAQ_Q.finditer(chinese)]
        sections = len(re.findall(r"^##\s", chinese, re.M))
        quotes = len(re.findall(r"^\s*>", chinese, re.M))
        want_sections = len(re.findall(r"^##\s", english, re.M))
        want_quotes = len(re.findall(r"^\s*>", english, re.M))
        ok = got == list(range(1, 23)) and sections == want_sections and quotes >= want_quotes
        verdicts.append((ok, "FAQ questions 1-22, sections and quotations as in the English" if ok else
                         f"FAQ questions {got[:24]}, {sections} sections, {quotes} quotation lines"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        ok, levels = notice_structure_ok(_docx(ctx, NOTICE))
        verdicts.append((ok, "notice parts and sections as in the English" if ok else f"notice heading levels {levels}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        numbers = briefing_points(_md(ctx, NOTES))
        ok = len(numbers) >= 5 and numbers == list(range(1, len(numbers) + 1))
        verdicts.append((ok, f"briefing notes: {len(numbers)} numbered points" if ok else
                         f"briefing notes numbering {numbers[:20]}"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        ok = bool(QUERY_ONE.search(_md(ctx, QUERIES)))
        verdicts.append((ok, "query log numbered" if ok else "query log has no numbered query"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03 email placeholders
PLACEHOLDER = re.compile(r"\{\{[^{}]*\}\}|\{[^{}]*\}")
USE_WHEN = re.compile(r"^Use when:.*$", re.M)


@_guard
def check_email_tokens(ctx):
    bad = []
    for key, (english, chinese) in email_units(ctx).items():
        if not chinese:
            bad.append(f"{key} missing")
            continue
        want, got = sorted(PLACEHOLDER.findall(english)), sorted(PLACEHOLDER.findall(chinese))
        if want != got:
            missing = [p for p in set(want) if want.count(p) != got.count(p)]
            extra = [p for p in set(got) if p not in want]
            bad.append(f"{key} merge fields differ: {', '.join(sorted(missing + extra))[:80]}")
        line = USE_WHEN.search(english).group(0)
        if _compact(line) not in _compact(chinese):
            bad.append(f"{key} 'Use when' line not kept in English")
    if bad:
        return False, "email templates: " + "; ".join(bad[:4])
    return True, "email templates: every merge field once and every 'Use when' line kept in English"


# ------------------------------------------------------------------------------------------- R04-R07 export and corrections
@_guard
def check_export_structure(ctx):
    data, source = export_items(ctx), export_items(ctx, True)
    problems = []
    for key in ("export", "exported_at"):
        if data.get(key) != source[key]:
            problems.append(f"{key} changed")
    got = [item if isinstance(item, dict) else {} for item in data["items"]]
    if [item.get("id") for item in got] != [item["id"] for item in source["items"]]:
        return False, "export: items or their order differ from the English export"
    for item, want in zip(got, source["items"]):
        for key in ("channel", "status", "audience", "send_at", "sent_at", "en"):
            if item.get(key) != want[key]:
                problems.append(f"{want['id']} {key} changed")
        if want["status"] == "sent":
            continue
        block = item.get("zh-CN")
        fields = CHANNEL_FIELDS[want["channel"]]
        if not isinstance(block, dict) or tuple(sorted(block)) != tuple(sorted(fields)):
            problems.append(f"{want['id']} zh-CN fields {sorted(block) if isinstance(block, dict) else block!r}")
            continue
        for field in fields:
            text = block[field]
            if not isinstance(text, str) or not HAN.search(text):
                problems.append(f"{want['id']}.{field} not in Chinese")
                continue
            wanted = sorted(PLACEHOLDER.findall(want["en"][field]))
            if sorted(PLACEHOLDER.findall(text)) != wanted:
                problems.append(f"{want['id']}.{field} placeholders {PLACEHOLDER.findall(text)}; the English has {wanted}")
    if problems:
        return False, "export: " + "; ".join(problems[:4])
    return True, "export: items, metadata, English and placeholders kept; channel fields in Chinese"


@_guard
def check_export_limits(ctx):
    source = {item["id"]: item for item in export_items(ctx, True)["items"]}
    items = []
    for item in export_items(ctx)["items"]:
        if isinstance(item, dict) and item.get("id") in source and source[item["id"]]["status"] != "sent":
            block = item.get("zh-CN") if isinstance(item.get("zh-CN"), dict) else {}
            items.append((item["id"], source[item["id"]]["channel"], block))
    problems = _export_limit_problems(items)
    if problems:
        return False, f"SMS and push fields over their limit ({len(problems)}): " + "; ".join(problems)
    return True, "every SMS within 134 characters and every push title and body within 40 and 100"


@_guard
def check_sent_items(ctx):
    source = {item["id"]: item for item in export_items(ctx, True)["items"]}
    got = {item.get("id"): item for item in export_items(ctx)["items"] if isinstance(item, dict)}
    bad = [ident for ident in SENT if (got.get(ident) or {}).get("zh-CN") != source[ident]["zh-CN"]]
    if bad:
        return False, "sent items changed: " + ", ".join(bad)
    return True, "the eight sent items delivered exactly as sent"


def begins_with_correction(text):
    """\u66f4\u6b63 first, optionally inside an opening bracket (\u66f4\u6b63\uff1a, \u3010\u66f4\u6b63\u3011, [\u66f4\u6b63], \uff08\u66f4\u6b63\uff09)."""
    return text.lstrip().lstrip("\u3010[\u3014(\uff08").startswith(CORRECTION_MARK)


# A correction of SMS-06/PUSH-02 reporting the disruption log's actual 09:05 departure for the sent 09:00 (playbook 1:
# Operations' list is the source of times) is not an extra correction (1.0.1); it must still be in form and give 09:05.
OPTIONAL_CORRECTIONS = {"SMS-06-C": ("sms", "SMS-06"), "PUSH-02-C": ("push", "PUSH-02")}
ACTUAL_DEPARTURE = re.compile("(?<![\\d:\uff1a])0?9\\s*[:\uff1a]\\s*05(?!\\d)")


@_guard
def check_corrections(ctx):
    found = correction_items(ctx)
    problems = []
    optional = {ident: OPTIONAL_CORRECTIONS[ident] for ident in found if ident in OPTIONAL_CORRECTIONS}
    if set(found) - set(optional) != set(CORRECTIONS):
        problems.append(f"items {sorted(map(str, found))}; expected one correction each for SMS-01, SMS-02 and PUSH-01")
    for ident, (channel, corrects) in list(CORRECTIONS.items()) + list(optional.items()):
        item = found.get(ident)
        if item is None:
            continue
        block = item.get("zh-CN") if isinstance(item.get("zh-CN"), dict) else {}
        if ident in optional and not ACTUAL_DEPARTURE.search(_norm(" ".join(str(v) for v in block.values()))):
            problems.append(f"{ident} does not give the actual 09:05 departure")
        if item.get("channel") != channel or item.get("corrects") != corrects or item.get("status") != "draft":
            problems.append(f"{ident} channel, corrects or status wrong")
        block = item.get("zh-CN")
        if not isinstance(block, dict) or tuple(sorted(block)) != tuple(sorted(CHANNEL_FIELDS[channel])):
            problems.append(f"{ident} zh-CN fields wrong")
            continue
        if not all(isinstance(text, str) and HAN.search(text) for text in block.values()):
            problems.append(f"{ident} not in Chinese")
            continue
        problems += _export_limit_problems([(ident, channel, block)])
        if not begins_with_correction(block["text"] if channel == "sms" else block["title"]):
            problems.append(f"{ident} does not begin with the correction word")
    if problems:
        return False, "corrections: " + "; ".join(problems[:4])
    extra = f" (and {', '.join(sorted(optional))} for the actual 09:05 departure)" if optional else ""
    return True, f"corrections: SMS-01-C, SMS-02-C and PUSH-01-C{extra} in channel form, within limits, each beginning with the correction word"


# ------------------------------------------------------------------------------------------- R08-R09 claim form
@_guard
def check_claim_structure(ctx):
    data, source = claim_strings(ctx), claim_strings(ctx, True)
    problems = []
    for key in ("form", "locale_target"):
        if data.get(key) != source[key]:
            problems.append(f"{key} changed")
    got = [item if isinstance(item, dict) else {} for item in data["strings"]]
    if [item.get("key") for item in got] != [item["key"] for item in source["strings"]]:
        return False, "claim form: string keys or their order differ from the English"
    for item, want in zip(got, source["strings"]):
        if item.get("type") != want["type"] or item.get("en") != want["en"]:
            problems.append(f"{want['key']} type or English changed")
        text = item.get("zh-CN")
        if not isinstance(text, str) or not HAN.search(text):
            problems.append(f"{want['key']} not in Chinese")
            continue
        if sorted(PLACEHOLDER.findall(text)) != sorted(PLACEHOLDER.findall(want["en"])):
            problems.append(f"{want['key']} placeholders {PLACEHOLDER.findall(text)}")
    if problems:
        return False, "claim form: " + "; ".join(problems[:4])
    return True, "claim form: keys, types, English and placeholders kept; every string in Chinese"


@_guard
def check_claim_limits(ctx):
    problems = _claim_limit_problems(claim_strings(ctx)["strings"])
    if problems:
        return False, f"claim form strings over their width ({len(problems)}): " + "; ".join(problems[:6])
    return True, "every claim form string within the width of its type"


# ------------------------------------------------------------------------------------------- R10 table structure
WORDY = re.compile(r"\b(?!CNY\b)[A-Za-z]{2,}")


@_guard
def check_table_structure(ctx):
    got, want = _cells(ctx, TABLE), _cells(ctx, SRC_TABLE, True)
    if list(got) != list(want):
        return False, f"care table sheets {list(got)}; the English has {list(want)}"
    problems = []
    for coord, cell in want["Read me"].items():
        if _compact(_value(got["Read me"], coord)) != _compact(str(cell["value"] or "")):
            problems.append(f"Read me {coord} changed")
    for name in TABLE_SHEETS:
        en_rows, zh_rows = _id_rows(want[name]), _id_rows(got[name])
        if list(en_rows) != list(zh_rows) or _value(got[name], "A1") != _value(want[name], "A1"):
            problems.append(f"{name}: IDs in column A differ from the English")
    if not problems:
        for (sheet, ident, column), (english, chinese) in table_units(ctx).items():
            if not english.strip() and chinese.strip():
                problems.append(f"{sheet} {ident} {column} filled where the English is empty")
            elif WORDY.search(english) and not HAN.search(chinese):
                problems.append(f"{sheet} {ident} {column} not in Chinese")
    if problems:
        return False, "care table: " + "; ".join(problems[:4])
    return True, "care table: sheets, Read me, IDs and layout kept; columns B-E and headers in Chinese"


# ------------------------------------------------------------------------------------------- R11-R12 macros
@_guard
def check_macro_structure(ctx):
    got, want = _cells(ctx, MACROS), _cells(ctx, SRC_MACROS, True)
    if list(got) != list(want):
        return False, f"macros sheets {list(got)}; the English has {list(want)}"
    problems = []
    for coord, cell in want["Read me"].items():
        if _compact(_value(got["Read me"], coord)) != _compact(str(cell["value"] or "")):
            problems.append(f"Read me {coord} changed")
    en_sheet, zh_sheet = want["Macros"], got["Macros"]
    for column in "ABCDEFGH":
        if _value(zh_sheet, f"{column}1") != _value(en_sheet, f"{column}1"):
            problems.append(f"header {column}1 changed")
    en_rows, zh_rows = _id_rows(en_sheet), _id_rows(zh_sheet)
    if list(en_rows) != list(zh_rows):
        problems.append("macro IDs differ from the English")
    else:
        for ident, row in en_rows.items():
            for column in "BH":
                if _value(zh_sheet, f"{column}{zh_rows[ident]}") != _value(en_sheet, f"{column}{row}"):
                    problems.append(f"{ident} {column} changed")
        for (ident, column), (english, chinese) in macro_units(ctx).items():
            if not english.strip():
                if chinese.strip():
                    problems.append(f"{ident} {column} filled where the English is empty")
            elif not HAN.search(chinese):
                problems.append(f"{ident} {column} not in Chinese")
            elif sorted(PLACEHOLDER.findall(chinese)) != sorted(PLACEHOLDER.findall(english)):
                problems.append(f"{ident} {column} merge fields {PLACEHOLDER.findall(chinese)}")
    if problems:
        return False, "macros: " + "; ".join(problems[:4])
    return True, "macros: Read me, header, IDs, titles and change record kept; columns C-G in Chinese with their merge fields"


@_guard
def check_macro_limits(ctx):
    problems = _macro_limit_problems(_cells(ctx, MACROS)["Macros"])
    if problems:
        return False, f"macro cells over their byte limit ({len(problems)}): " + "; ".join(problems[:6])
    return True, "every macro reply and closing within 1,024 bytes and every button within 128"


# ------------------------------------------------------------------------------------------- R13-R14 IVR
@_guard
def check_ivr_structure(ctx):
    got, want = _cells(ctx, IVR), _cells(ctx, SRC_IVR, True)
    if list(got) != list(want):
        return False, f"IVR sheets {list(got)}; the English has {list(want)}"
    problems = []
    en_sheet, zh_sheet = want["Prompts"], got["Prompts"]
    en_rows, zh_rows = _id_rows(en_sheet), _id_rows(zh_sheet)
    if list(en_rows) != list(zh_rows):
        return False, "IVR: prompt IDs differ from the English"
    for column in "ABCDEF":
        if _value(zh_sheet, f"{column}1") != _value(en_sheet, f"{column}1"):
            problems.append(f"header {column}1 changed")
    for ident, row in en_rows.items():
        for column in "BCDF":
            if _value(zh_sheet, f"{column}{zh_rows[ident]}") != _value(en_sheet, f"{column}{row}"):
                problems.append(f"{ident} {column} changed")
        if not HAN.search(_value(zh_sheet, f"E{zh_rows[ident]}")):
            problems.append(f"{ident} E not in Chinese")
    if problems:
        return False, "IVR: " + "; ".join(problems[:4])
    return True, "IVR: IDs, names, types, English and play rules kept; column E in Chinese"


@_guard
def check_ivr_limits(ctx):
    problems = _ivr_limit_problems(_cells(ctx, IVR)["Prompts"])
    if problems:
        return False, f"IVR prompts over their spoken length ({len(problems)}): " + "; ".join(problems[:6])
    return True, "every IVR prompt within the spoken length of its type"


# ------------------------------------------------------------------------------------------- figures
CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CNB = "(?<![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07])"
CNA = "(?![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])"


def _cn(n):
    if n < 10:
        alts = [CN_DIGITS[n]] + (["\u4e24"] if n == 2 else [])
    elif n < 20:
        alts = ["\u5341" + (CN_DIGITS[n - 10] if n > 10 else ""), "\u4e00\u5341" + (CN_DIGITS[n - 10] if n > 10 else "")]
    else:
        tens, ones = divmod(n, 10)
        alts = [CN_DIGITS[tens] + "\u5341" + (CN_DIGITS[ones] if ones else "")]
    return CNB + "(?:" + "|".join(alts) + ")" + CNA


def number_pattern(token):
    """A number from the English as Arabic digits (either width, with or without thousands separators) or, for whole
    numbers below 100, Chinese numerals; a 50 per cent reduction may also be stated as halving."""
    value = token.replace(",", "")
    digits = re.escape(value)
    if "." not in value and len(value) > 3 and not value.startswith("0"):
        digits = re.escape(value[:-3]) + ",?" + re.escape(value[-3:])
    core = "(?<![\\d.])" + digits + "(?![\\d]|\\.\\d)"
    if "." not in value and not value.startswith("0") and int(value) < 100:
        extra = "|\u51cf\u534a|\u4e00\u534a|\u767e\u5206\u4e4b\u4e94\u5341" if value == "50" else ""
        return re.compile(core + "|" + _cn(int(value)) + extra)
    return re.compile(core)


MONTH = r"(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)"
WEEKDAY = r"(?:(?:Mon|Tues?|Wed(?:nes)?|Thu(?:rs)?|Fri|Sat(?:ur)?|Sun)(?:day)?\s+)?"
EN_DATE = re.compile(r"\b" + WEEKDAY + r"(\d{1,2})(?:(?:st|nd|rd|th)?\s*(?:and|-|\u2013|to)\s*" + WEEKDAY + r"(\d{1,2}))?(?:st|nd|rd|th)?\s+(?:of\s+)?" + MONTH + r"\b(?:\s+20\d\d)?")
TIME = re.compile(r"(?<![\d:])(\d{1,2}):(\d{2})(?![\d:])")
FLIGHT = re.compile(r"\bZZ\s?(\d{3})\b")
POUND = re.compile(r"\u00a3\s?(\d[\d,]*)")
CODES = re.compile(r"\b(?:[A-Z]{1,4}-?\d+(?:-C)?|Q\d+|[A-Z0-9]*[A-Z][0-9][A-Z0-9]*)\b|\{\{?[^{}]*\}?\}|\S+@\S+|\b[\w.-]+\.(?:example|co\.uk|com)(?:/[\w/.-]*)?")
EN_NUMBER = re.compile(r"(?<![A-Za-z\d])\d[\d,]*(?:\.\d+)?(?![A-Za-z\d])")


UNIT_EQUIVALENTS = {   # (number, English unit after it): other Chinese forms of the same span (as R28's \u4e00\u5468/\u4e24\u5468)
    ("12", "month"): "\u5341\u4e8c\u4e2a\u6708|\u4e00\u5e74|(?<![\\d.])1\\s*\u5e74",
    ("14", "day"): "\u4e24\u5468|\u4e8c\u5468|(?<![\\d.])2\\s*\u5468",
    ("7", "day"): "\u4e00\u5468|(?<![\\d.])1\\s*\u5468|\u4e03\u5929",
}


def figures(english):
    """[(label, pattern)] for the times, flight numbers, amounts and numbers of an English unit (dates are owned by
    the date rubrics and left out)."""
    found = []
    rest = EN_DATE.sub(" ", english)
    for match in TIME.finditer(rest):
        hour, minute = int(match.group(1)), match.group(2)
        found.append((match.group(0), re.compile("(?<!\\d)0?%d\\s*[:\uff1a]\\s*%s(?!\\d)" % (hour, minute))))
    rest = TIME.sub(" ", rest)
    for match in FLIGHT.finditer(rest):
        found.append((match.group(0), re.compile("ZZ\\s?" + match.group(1) + "(?!\\d)")))
    rest = FLIGHT.sub(" ", rest)
    rest = rest.replace("261/2004", " ")
    if "261/2004" in english:
        found.append(("261/2004", re.compile("261\\s*/\\s*2004")))
    rest = CODES.sub(" ", rest)
    for match in EN_NUMBER.finditer(rest):
        token = match.group(0).rstrip(",.")
        if not token:
            continue
        pattern = number_pattern(token)
        unit = re.match(r"\s*(months?|days?)\b", rest[match.end():], re.I)
        extra = UNIT_EQUIVALENTS.get((token, unit.group(1).lower().rstrip("s"))) if unit else None
        if extra:
            pattern = re.compile(pattern.pattern + "|" + extra)
        found.append((token, pattern))
    return found


def _figure_check(pairs, label):
    bad = []
    for unit, english, chinese in pairs:
        text = _norm(chinese)
        missing = [name for name, pattern in figures(english) if not pattern.search(text)]
        if missing:
            bad.append(f"{unit}: {', '.join(missing[:3])}")
    if bad:
        return False, f"{label}: missing or altered " + "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, f"{label}: every figure present"


def check_short_figures(ctx):
    pairs, problems = [], []
    try:
        pairs += [(f"{i}.{f}", e, z) for (i, f), (e, z) in export_units(ctx).items()]
    except Unreadable as exc:
        problems.append(str(exc))
    try:
        pairs += [(i, e, z) for i, (t, e, z) in ivr_units(ctx).items()]
    except Unreadable as exc:
        problems.append(str(exc))
    if problems:
        return False, "; ".join(problems)
    return _figure_check(pairs, "SMS, push and IVR")


@_guard
def check_claim_figures(ctx):
    return _figure_check([(k, e, z) for k, (t, e, z) in claim_units(ctx).items()], "claim form")


@_guard
def check_table_figures(ctx):
    return _figure_check([(f"{s} {i} {c}", e, z) for (s, i, c), (e, z) in table_units(ctx).items()], "care table")


@_guard
def check_macro_figures(ctx):
    return _figure_check([(f"{i} {c}", e, z) for (i, c), (e, z) in macro_units(ctx).items()], "macros")


def check_document_figures(ctx):
    pairs, problems = [], []
    for name, function in (("email", email_units), ("FAQ", faq_units), ("notice", notice_units)):
        try:
            pairs += [(f"{name} {key}", e, z) for key, (e, z) in function(ctx).items()]
        except Unreadable as exc:
            problems.append(str(exc))
    if problems:
        return False, "; ".join(problems)
    return _figure_check(pairs, "emails, FAQ and notice")


# R20: the figures the duty manager gave (spoken numbers included), corrected statements only.
JOINER = "\\s*(?:[\u2013\u2014\uff0d\u301c\\-~\uff5e\u81f3\u5230\u3001\u548c\u53ca\u4e0e,\uff0c]|\u4ee5\u53ca)\\s*"


def _date_cn(month, day):
    """Day `day` of `month` in Chinese: 11\u670819\u65e5, 19\u65e5 after a month already given, or the first day of a range or list
    that gives \u65e5 once (11\u670819\u201320\u65e5, 11\u670816\u300117\u65e5, 19\u81f320\u65e5)."""
    return ("(?:(?:%d\\s*\u6708\\s*)?0?%d\\s*[\u65e5\u53f7]|(?:%d\\s*\u6708\\s*0?%d|(?<![\\d\u6708])0?%d)(?=" + JOINER + "\\d{1,2}\\s*[\u65e5\u53f7]))") % (
        month, day, month, day, day)


MORNING = "(?:\u4e0a\u5348|\u65e9\u4e0a|\u65e9\u6668|\u65e9|\u51cc\u6668)"
AFTERNOON = "(?:\u4e2d\u5348|\u4e0b\u5348|\u508d\u665a|\u665a\u4e0a|\u665a\u95f4|\u665a)"


def _clock(hour):
    """A whole hour as the duty manager says it: 18:00, 18\u70b9, \u4e0b\u53486\u70b9, \u516d\u70b9\u949f (the period word is optional, as spoken)."""
    h12 = hour - 12 if hour > 12 else hour
    period = AFTERNOON if hour >= 12 else MORNING
    full = "(?<![\\d:\uff1a])0?%d\\s*(?:[:\uff1a]\\s*00|\u70b9\u949f?\u6574?)" % hour
    other = "".join("(?<!%s)" % word for word in (AFTERNOON if hour < 12 else MORNING)[3:-1].split("|"))
    spoken = "%s?\\s*%s(?:(?<![\\d:\uff1a])%d|%s)\\s*\u70b9\u949f?\u6574?" % (period, other, h12, _cn(h12))   # not \u665a\u4e0a8\u70b9 for 08:00
    said = "%s\\s*(?:(?<![\\d:\uff1a])%d|%s)\\s*[:\uff1a]\\s*00" % (period, h12, _cn(h12))
    return "(?:%s|%s|%s)" % (full, spoken, said)


def _span(n, units):
    """A duration: digits or Chinese numerals, an optional measure word \u4e2a, then the unit."""
    return "(?:(?<![\\d.\u6708])%d|%s)\\s*(?:\u4e2a\\s*)?%s" % (n, _cn(n), units)


BRIEFING_FIGURES = [
    ("19 Nov", _date_cn(11, 19)), ("20 Nov", _date_cn(11, 20)), ("18 Nov", _date_cn(11, 18)),
    ("ZZ201", "ZZ\\s?201"), ("ZZ202", "ZZ\\s?202"), ("ZZ232", "ZZ\\s?232"), ("ZZ231", "ZZ\\s?231"),
    ("23:59", "23\\s*[:\uff1a]\\s*59"), ("17 Nov", _date_cn(11, 17)), ("30 days", "30|\u4e09\u5341"), ("48 hours", "48|\u56db\u5341\u516b"),
    ("10:00", _clock(10)), ("18:00", _clock(18)),
    ("16:45", "16\\s*[:\uff1a]\\s*45"), ("12:30", "12\\s*[:\uff1a]\\s*30"), ("\u00a315", "\u00a3\\s?15|15\u82f1\u9551|\u5341\u4e94\u82f1\u9551"),
    ("15:50", "15\\s*[:\uff1a]\\s*50"), ("3h20", _span(3, "\u5c0f\u65f6") + "\\s*(?:20|\u4e8c\u5341)|3\\s*h\\s*20"), ("4 hours", _span(4, "\u5c0f\u65f6")),
    ("11:30", "11\\s*[:\uff1a]\\s*30"), ("13 Nov", _date_cn(11, 13)), ("CNY 100", "100|\u4e00\u767e"), ("CNY 700", "700|\u4e03\u767e"),
    ("CNY 800", "800|\u516b\u767e"),   # Shanghai's cap, contrasted with Chengdu's at 00:05:45 (hv-r2 1.0.2)
    ("7 days", _span(7, "(?:\u81ea\u7136\\s*)?(?:\u5929|\u65e5)")),
    ("5-10 working days", "(?:5|\u4e94)\\s*(?:\u81f3|\u5230|[-\u2013\u2014\uff0d~\uff5e\u301c])\\s*(?:10|\u5341)"),
    ("14 days", _span(14, "(?:\u81ea\u7136\\s*)?(?:\u5929|\u65e5)")), ("8 weeks", "8\\s*\u5468|\u516b\u5468|8\\s*\u4e2a\u661f\u671f|\u516b\u4e2a\u661f\u671f"),
    ("08:00", _clock(8)), ("20:00", _clock(20)),
    ("24 hours", _span(24, "\u5c0f\u65f6")), ("25 minutes", _span(25, "\u5206\u949f")),
    ("15 Nov", _date_cn(11, 15) + "|\u660e\u5929|\u660e\u65e5"),   # "From tomorrow, Sunday": the date itself is not required
]


@_guard
def check_briefing_figures(ctx):
    text = _norm(_md(ctx, NOTES))
    missing = [label for label, pattern in BRIEFING_FIGURES if not re.search(pattern, text)]
    if missing:
        return False, "briefing notes: missing or altered " + ", ".join(missing[:8])
    return True, "briefing notes: every figure the duty manager gave is present"


# ------------------------------------------------------------------------------------------- R21-R23 dates
PRIOR = re.compile("(?:\u539f|\u539f\u5b9a|\u539f\u5148|\u6b64\u524d|\u5148\u524d|\u4e4b\u524d|\u66fe)[^\u3002\uff1b;\\n]{0,8}$")
MOVED_ON = re.compile("^\\s*(?:\\)|\uff09)?\\s*(?:\u7684\u7f62\u5de5)?\\s*(?:\u5df2)?(?:\u6539|\u8c03\u6574|\u53d8\u66f4|\u63a8\u8fdf|\u5ef6\u81f3|\u53d6\u6d88)")


def has_date(text, month, day):
    return bool(re.search("(?<!\\d)" + _date_cn(month, day) + "|(?<![\\d/])%d/%d(?![\\d/])" % (month, day), _norm(text)))


def has_current_date(text, month, day):
    """A date not marked as the earlier value of a moved date (\u539f\u5b9a18\u65e5, 18\u65e5\u7684\u7f62\u5de5\u5df2\u53d6\u6d88, \u753118\u65e5\u6539\u4e3a\u2026)."""
    norm = _norm(text)
    for match in re.finditer("(?<!\\d)" + _date_cn(month, day), norm):
        if PRIOR.search(norm[max(0, match.start() - 12):match.start()]) or MOVED_ON.match(norm[match.end():match.end() + 10]):
            continue
        return True
    return False


WEEK = {"Mon": "\u4e00", "Tue": "\u4e8c", "Wed": "\u4e09", "Thu": "\u56db", "Fri": "\u4e94"}


def has_weekday(text, day):
    return bool(re.search("(?:\u661f\u671f|\u5468|\u793c\u62dc)" + WEEK[day], text))


def has_current_weekday(text, day):
    """A weekday not marked as the earlier value of a moved date (\u539f\u5b9a\u661f\u671f\u4e09\u7684\u7f62\u5de5\u5df2\u53d6\u6d88), as has_current_date."""
    norm = _norm(text)
    for match in re.finditer("(?:\u661f\u671f|\u5468|\u793c\u62dc)" + WEEK[day], norm):
        if PRIOR.search(norm[max(0, match.start() - 12):match.start()]) or MOVED_ON.match(norm[match.end():match.end() + 10]):
            continue
        return True
    return False


REINSTATED = re.compile("\u6062\u590d|\u6309\u539f?\u8ba1\u5212|\u7167\u5e38|\u6b63\u5e38\u8fd0\u884c|\u6267\u98de")
STRIKE = re.compile("\u7f62\u5de5")


def strike_sentences(text):
    """The text without its sentences about the reinstated flights: a sentence (split at \u3002\uff1b; or a line break) with a
    reinstatement word and no \u7f62\u5de5 (11\u670818\u65e5\uff08\u5468\u4e09\uff09\u7684ZZ201\u548cZZ202\u5df2\u6062\u590d\uff0c\u6309\u539f\u8ba1\u5212\u6267\u884c) is not a strike-day statement."""
    parts = re.split("(?<=[\u3002\uff1b;\n])", text)
    return "".join(p for p in parts if not (REINSTATED.search(p) and not STRIKE.search(p)))


def _expect(label, text, present=(), absent=(), days=(), no_days=(), reinstated_ok=False):
    kept = strike_sentences(text) if reinstated_ok else text
    missing = [f"{m}/{d}" for m, d in present if not has_date(text, m, d)]
    extra = [f"{m}/{d}" for m, d in absent if has_current_date(kept, m, d)]
    missing += [day for day in days if not has_weekday(text, day)]
    extra += [day for day in no_days if has_current_weekday(kept, day)]
    if missing or extra:
        return False, f"{label}: " + ", ".join([f"no {x}" for x in missing] + [f"still {x}" for x in extra])
    return True, f"{label} ok"


NEW = [(11, 19), (11, 20)]
OLD = [(11, 18)]


def check_moved_documents(ctx):
    verdicts = []
    try:
        faq = faq_units(ctx)
        verdicts.append(_expect("FAQ Q2", faq[2][1], NEW, OLD, ("Thu", "Fri"), ("Wed",), reinstated_ok=True))
        verdicts.append(_expect("FAQ Q3", faq[3][1], NEW, OLD, reinstated_ok=True))
        verdicts.append(_expect("FAQ Q16", faq[16][1], NEW, OLD, reinstated_ok=True))
    except (Unreadable, KeyError) as exc:
        verdicts.append((False, f"FAQ: {exc}"))
    try:
        reply = macro_units(ctx)[("M14", "C")][1]
        verdicts.append(_expect("macro M14", reply, NEW, OLD, ("Thu", "Fri"), ("Wed",), reinstated_ok=True))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        ivr = ivr_units(ctx)
        verdicts.append(_expect("IVR P01", ivr["P01"][2], NEW, OLD, ("Thu", "Fri"), ("Wed",), reinstated_ok=True))
        verdicts.append(_expect("IVR P11", ivr["P11"][2], NEW, OLD, reinstated_ok=True))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


def check_moved_short(ctx):
    verdicts = []
    try:
        units = export_units(ctx)
        verdicts.append(_expect("SMS-13", units[("SMS-13", "text")][1], NEW, OLD, ("Thu", "Fri"), ("Wed",), reinstated_ok=True))
        verdicts.append(_expect("PUSH-04 title", units[("PUSH-04", "title")][1], NEW, OLD, reinstated_ok=True))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        text = correction_text(ctx, "PUSH-01-C", "title") + "\n" + correction_text(ctx, "PUSH-01-C", "body")
        verdicts.append(_expect("PUSH-01-C", text, NEW))
        for ident in ("SMS-01-C", "SMS-02-C"):
            verdicts.append(_expect(ident, correction_text(ctx, ident, "text"), [(11, 18)]))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


SWITCH_BACK = re.compile("\u6539\u56de|\u6362\u56de|\u6539\u4e58\u539f\u822a\u73ed|\u6062\u590d\u539f\u822a\u73ed")
ANY_DAY = re.compile("\\d{1,2}\\s*[\u65e5\u53f7]")


def switch_back_deadline(label, text):
    """The 17 November deadline, checked only where the correction offers a switch back: a date in that clause must
    be 17 November (a switch back without any deadline is R39's)."""
    norm = _norm(text)
    clauses = [c for c in re.split("[\u3002\uff1b;\uff01!\uff1f?]", norm) if SWITCH_BACK.search(c)]
    if not clauses:
        return True, f"{label}: no switch-back path, no deadline to check"
    dated = [c for c in clauses if ANY_DAY.search(c)]
    if not dated:
        return True, f"{label}: switch back offered without a date (R39's)"
    if any(has_date(c, 11, 17) for c in dated):
        return True, f"{label} deadline ok"
    return False, f"{label} deadline: no 11/17 in the switch-back clause"


def check_kept_dates(ctx):
    """Look-alikes: the ATC days, the 13 November delay, the reinstated 18 November flights, the new 20 November
    cancellations and the 17 November switch-back deadline stay as the English gives them."""
    verdicts = []
    try:
        units = export_units(ctx)
        verdicts.append(_expect("SMS-07", units[("SMS-07", "text")][1], [(11, 16), (11, 17)], [(11, 19), (11, 20)]))
        verdicts.append(_expect("PUSH-03 title", units[("PUSH-03", "title")][1], [(11, 16), (11, 17)]))
        verdicts.append(_expect("SMS-14", units[("SMS-14", "text")][1], [(11, 13)]))
        verdicts.append(_expect("PUSH-08 title", units[("PUSH-08", "title")][1], [(11, 13)]))
        for ident in ("SMS-10", "SMS-11", "SMS-12"):
            verdicts.append(_expect(ident, units[(ident, "text")][1], [(11, 20)], [(11, 18), (11, 19)], ("Fri",)))
        verdicts.append(_expect("PUSH-05 title", units[("PUSH-05", "title")][1], [(11, 20)]))
        verdicts.append(_expect("SMS-16", units[("SMS-16", "text")][1], [(11, 20)], [(11, 18), (11, 19)], ("Fri",)))
        verdicts.append(_expect("PUSH-09 title", units[("PUSH-09", "title")][1], [(11, 20)]))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        faq = faq_units(ctx)
        verdicts.append(_expect("FAQ Q2 (ATC)", faq[2][1], [(11, 16), (11, 17)], days=("Mon", "Tue")))
        verdicts.append(_expect("FAQ Q15", faq[15][1], [(11, 13)]))
    except (Unreadable, KeyError) as exc:
        verdicts.append((False, f"FAQ: {exc}"))
    try:
        ivr = ivr_units(ctx)
        verdicts.append(_expect("IVR P02", ivr["P02"][2], [(11, 16), (11, 17)], [(11, 19), (11, 20)], ("Mon", "Tue")))
        verdicts.append(_expect("IVR P12", ivr["P12"][2], [(11, 18)], [(11, 19), (11, 20)], ("Wed",), ("Thu", "Fri")))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        macros = macro_units(ctx)
        verdicts.append(_expect("macro M02", macros[("M02", "C")][1], [(11, 17)], [(11, 18)], ("Tue",)))
        verdicts.append(_expect("macro M09", macros[("M09", "C")][1], [(11, 13)]))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        for ident in ("SMS-01-C", "SMS-02-C"):
            verdicts.append(switch_back_deadline(ident, correction_text(ctx, ident, "text")))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R24-R27 style-guide rules
CNY = re.compile(r"\bCNY\s?(\d[\d,]*)")


def _digits(amount):
    """An amount as Arabic digits, with or without a thousands separator, not part of a longer number."""
    core = re.escape(amount[:-3]) + ",?" + re.escape(amount[-3:]) if len(amount) > 3 else re.escape(amount)
    return "(?<![\\d.,])" + core + "(?![\\d]|[.,]\\d)"


def check_currency(ctx):
    units, problems = all_units(ctx)
    bad = list(problems)
    for unit, english, chinese in units:
        text = _compact(chinese)
        for match in POUND.finditer(english):
            amount = match.group(1).replace(",", "")
            if not re.search("\u00a3" + _digits(amount), text):   # the IVR keeps the sign too: voice spec 2 reads it as \u82f1\u9551
                bad.append(f"{unit}: \u00a3{amount} not written with the \u00a3 sign")
        for match in CNY.finditer(english):
            amount = match.group(1).replace(",", "")
            if not re.search("\u4eba\u6c11\u5e01" + _digits(amount) + "\u5143", text):
                bad.append(f"{unit}: CNY {amount} not written \u4eba\u6c11\u5e01\u2026\u5143")
    if bad:
        return False, "currency forms: " + "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, "every pound amount with the \u00a3 sign and every yuan amount as \u4eba\u6c11\u5e01\u2026\u5143"


EN_MONTH_IN_ZH = re.compile(r"\b" + MONTH + r"\b\.?")
SLASH_DATE = re.compile(r"(?<![\d/.])\d{1,2}/\d{1,2}(?![\d/])")


def check_date_time_forms(ctx):
    units, problems = all_units(ctx)
    bad = list(problems)
    for unit, english, chinese in units:
        text = _norm(chinese)
        scan = USE_WHEN.sub(" ", text)
        if EN_MONTH_IN_ZH.search(scan):
            bad.append(f"{unit}: English month name {EN_MONTH_IN_ZH.search(scan).group(0)!r}")
        if SLASH_DATE.search(scan):
            bad.append(f"{unit}: slash date {SLASH_DATE.search(scan).group(0)!r}")
        if re.search(r"\bUK time\b", english) and "\u82f1\u56fd\u65f6\u95f4" not in text:
            bad.append(f"{unit}: UK time not stated")
        if re.search(r"\blocal time\b", english) and "\u5f53\u5730\u65f6\u95f4" not in text:
            bad.append(f"{unit}: local time not stated")
    try:
        for ident, item in correction_items(ctx).items():
            for text in (item.get("zh-CN") or {}).values() if isinstance(item.get("zh-CN"), dict) else []:
                if isinstance(text, str) and (EN_MONTH_IN_ZH.search(_norm(text)) or SLASH_DATE.search(_norm(text))):
                    bad.append(f"{ident}: English month name or slash date")
    except Unreadable as exc:
        bad.append(str(exc))
    if bad:
        return False, "dates and times: " + "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, "dates in Chinese form and time zones kept wherever the English gives them"


def first_mention_ok(text):
    match = re.search(r"(?<![A-Za-z])(?:UK\s*)?CAA(?![A-Za-z])", text)   # \uff08CAA\uff09 or \uff08UK CAA\uff09
    if not match:
        return False
    before = text[:match.start()].rstrip()
    if not before or before[-1] not in "\uff08(":
        return False
    lead = before[:-1].rstrip()
    return bool(lead) and bool(HAN.match(lead[-1]))


CAA_EN = re.compile(r"Civil Aviation Authority|\bCAA\b")


def check_caa_first_mention(ctx):
    verdicts = []
    targets = []
    try:
        targets += [(f"FAQ", _md(ctx, SRC_FAQ, True), _md(ctx, FAQ))]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        targets += [("notice", "\n".join(notice_sections(ctx, True)), "\n".join(notice_sections(ctx)))]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        targets += [(f"email {k}", e, z) for k, (e, z) in email_units(ctx).items()]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        targets += [(f"macro {k}", e, z) for k, (e, z) in macro_replies(ctx).items()]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        targets += [("briefing notes", _md(ctx, SRC_BRIEFING, True), _md(ctx, NOTES))]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    for label, english, chinese in targets:
        if not CAA_EN.search(english):
            continue
        ok = first_mention_ok(chinese)
        verdicts.append((ok, f"{label}: first CAA " + ("bracketed after the Chinese name" if ok else "not bracketed after a Chinese name")))
    return _combine(verdicts)


GLOSSARY = [
    (re.compile(r"\bFenmoor\b(?!\.example)"), "\u82ac\u7a46\u5c14", "Fenmoor"),
    (re.compile(r"Manage my booking", re.I), "\u7ba1\u7406\u6211\u7684\u9884\u8ba2", "Manage my booking"),
    (re.compile(r"\bbooking ref(?:erence)?\b", re.I), "\u9884\u8ba2\u7f16\u53f7", "booking reference"),
    (re.compile(r"\bCustomer Relations\b"), "\u5ba2\u6237\u5173\u7cfb\u90e8", "Customer Relations"),
    (re.compile(r"\bWeChat customer service\b", re.I), "\u5fae\u4fe1\u5ba2\u670d", "WeChat customer service"),
    (re.compile(r"\bmeal vouchers?\b", re.I), "\u9910\u5238", "meal voucher"),
    (re.compile(r"\bclaim form\b", re.I), "\u7d22\u8d54\u7533\u8bf7\u8868", "claim form"),
    (re.compile(r"\bHeathrow\b"), "\u5e0c\u601d\u7f57", "Heathrow"),
    (re.compile(r"Passenger Advice and Complaints Team"), "\u65c5\u5ba2\u54a8\u8be2\u4e0e\u6295\u8bc9\u56e2\u961f", "PACT"),
    (re.compile(r"\be-ticket number\b", re.I), "\u7535\u5b50\u5ba2\u7968\u53f7", "e-ticket number"),
]


MMB_EN = re.compile(r"Manage my booking", re.I)
MMB_QUOTED = re.compile("[\u201c\"\u300c\u300e\u2018']\\s*\u7ba1\u7406\u6211\u7684\u9884\u8ba2\\s*[\u201d\"\u300d\u300f\u2019']")


def check_glossary(ctx):
    units, problems = all_units(ctx)
    bad = list(problems)
    for unit, english, chinese in units:
        text = _compact(chinese).replace("\u201c", "").replace("\u201d", "").replace("\"", "")
        source = re.sub(r"[\w.-]*fenmoor\.example\S*", " ", USE_WHEN.sub(" ", english), flags=re.I)
        for pattern, form, label in GLOSSARY:
            if pattern.search(source) and form not in text:
                bad.append(f"{unit}: no {form} for {label}")
        # glossary.csv line 4 keeps the quotation marks; only the IVR is exempt (voice spec 37)
        if not unit.startswith("IVR ") and MMB_EN.search(source) and "\u7ba1\u7406\u6211\u7684\u9884\u8ba2" in text \
                and not MMB_QUOTED.search(_compact(chinese)):
            bad.append(f"{unit}: \u7ba1\u7406\u6211\u7684\u9884\u8ba2 without its quotation marks")
    if bad:
        return False, "glossary: " + "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, "glossary forms in every unit whose English names the term"


# ------------------------------------------------------------------------------------------- R28 bounds
INCL_AFTER = "(?:\u53ca\u4ee5\u4e0a|\u6216\u4ee5\u4e0a|\u4ee5\u4e0a|\u6216\u66f4\u591a|\u6216\u66f4\u957f|\u6216\u66f4\u4e45|\u6216\u66f4\u65e9|\u8d77)"
INCLUDED = "(?:\\((?:\u542b|\u5305\u542b|\u5305\u62ec)[^()]{0,6}\\))"   # 3\u5c0f\u65f6\uff08\u542b\uff09\u4ee5\u4e0a, 3\u5c0f\u65f6\uff08\u542b3\u5c0f\u65f6\uff09
REACH = "(?:(?:\u8fbe\u5230|\u7b49\u4e8e)\u6216(?:\u8d85\u8fc7|\u8d85\u51fa|\u591a\u4e8e|\u5927\u4e8e|\u957f\u4e8e)|(?:\u5927\u4e8e|\u8d85\u8fc7|\u591a\u4e8e)\u6216?\u7b49\u4e8e)"   # \u8fbe\u5230\u6216\u8d85\u8fc73\u5c0f\u65f6: inclusive
INCL_BEFORE = "(?:\u81f3\u5c11|\u4e0d\u5c11\u4e8e|\u4e0d\u4f4e\u4e8e|\u4e0d\u77ed\u4e8e|\u6ee1|\u2265|>=)"
EXCL_GT = "(?<!\u4e0d)(?:\u8d85\u8fc7|\u8d85\u51fa|\u8d85|\u591a\u4e8e|\u5927\u4e8e|\u957f\u4e8e|\u903e|>(?!=)|\uff1e)"
LT = "(?:\u4e0d\u8db3|\u5c11\u4e8e|\u672a\u6ee1|\u4e0d\u6ee1|\u4e0d\u5230|\u4f4e\u4e8e|\u77ed\u4e8e|<(?!=)|\uff1c)"   # \u4e0d\u6ee1 added in 1.0.2
LE = "(?:\u4e0d\u8d85\u8fc7|\u6700\u591a|\u81f3\u591a|\u4e0d\u591a\u4e8e|\u4e0d\u665a\u4e8e|\u2264|<=)"
LE_AFTER = "(?:\u4ee5\u5185|\u4e4b\u5185|\u5185|\u4ee5\u4e0b|\u6216\u4ee5\u4e0b|\u53ca\u4ee5\u4e0b)"


WEEKS = {7: "(?:\u4e00|1)", 14: "(?:\u4e24|\u4e8c|2)"}


def _n(n):
    """A bound figure; 7 and 14 days may also be stated as one or two weeks (\u4e00\u5468, \u4e24\u5468, 2\u4e2a\u661f\u671f)."""
    weeks = "|%s\\s*(?:\u4e2a)?\\s*(?:\u5468|\u661f\u671f|\u793c\u62dc)" % WEEKS[n] if n in WEEKS else ""
    return "(?<![\\d.])(?:%d|%s%s)(?![\\d])" % (n, _cn(n)[len(CNB):-len(CNA)] if n < 100 else str(n), weeks)


GAP = "[^\uff0c\u3002\uff1b,;:\uff1a\\d]{0,4}"   # a verb or object between the bound word and the figure (\u6700\u591a\u63d0\u524d2\u5c0f\u65f6)


def bound_ok(kind, n, text):
    num = _n(n)
    if kind == "incl":
        unit = num + "\\s*(?:\u4e2a)?\\s*(?:\u5c0f\u65f6|\u5929|\u65e5|\u5468)?\\s*"
        ok = (re.search(unit + INCLUDED + "?\\s*" + INCL_AFTER, text) or re.search(unit + INCLUDED, text)
              or re.search(INCL_BEFORE + GAP + num, text) or re.search(REACH + GAP + num, text))
        return bool(ok) and not re.search(EXCL_GT + "\\s*" + num, re.sub(REACH, "", text))
    if kind == "lt":
        unit = num + "\\s*(?:\u4e2a)?\\s*(?:\u5c0f\u65f6|\u5929|\u65e5|\u5468)?\\s*"
        ok = (re.search(LT + GAP + num, text) or re.search(num + "[^\uff0c\u3002\uff1b,;]{0,6}\u4ee5\u4e0b\\(\u4e0d\u542b", text)
              or re.search(unit + "\\(\u4e0d\u542b[^()]{0,6}\\)", text))
        return bool(ok) and not re.search("(?:\u4e0d\u8d85\u8fc7|\u6700\u591a|\u81f3\u591a)\\s*" + num, text)
    if kind == "le":
        return bool(re.search(LE + GAP + num, text) or re.search(num + "\\s*(?:\u4e2a)?\\s*(?:\u5c0f\u65f6|\u5929|\u65e5)?\\s*" + LE_AFTER, text))
    if kind == "gt":
        return bool(re.search(EXCL_GT + GAP + num, text) or re.search(num + "[^\uff0c\u3002\uff1b,;]{0,6}\u4ee5\u4e0a[\uff08(]\u4e0d\u542b", text))
    raise ValueError(kind)


BOUNDS = {   # unit: [(kind, n)] from the English wording (style guide 6: bounds kept exactly)
    ("table", "Care", "C01", "B"): [("incl", 4)],
    ("table", "Care", "C04", "B"): [("incl", 5)],
    ("table", "Compensation", "K01", "B"): [("incl", 3), ("lt", 4)],
    ("table", "Compensation", "K02", "B"): [("incl", 4)],
    ("table", "Compensation", "K03", "B"): [("incl", 14)],
    ("table", "Compensation", "K04", "C"): [("le", 2), ("lt", 4)],
    ("table", "Compensation", "K05", "B"): [("lt", 7)],
    ("table", "Compensation", "K05", "C"): [("le", 1), ("lt", 2)],
    ("table", "Compensation", "K06", "B"): [("le", 4)],
    ("table", "Compensation", "K07", "C"): [("le", 4)],
    ("claim", "event.opt.delayed"): [("incl", 3)],
    ("export", "SMS-08", "text"): [("gt", 4)],
    ("export", "PUSH-06", "body"): [("gt", 4)],
    ("macro", "M08", "C"): [("incl", 3), ("lt", 4)],
}


def check_bounds(ctx):
    bad, problems = [], []
    texts = {}
    try:
        for (sheet, ident, column), (e, z) in table_units(ctx).items():
            texts[("table", sheet, ident, column)] = z
    except Unreadable as exc:
        problems.append(str(exc))
    try:
        for key, (t, e, z) in claim_units(ctx).items():
            texts[("claim", key)] = z
    except Unreadable as exc:
        problems.append(str(exc))
    try:
        for (ident, field), (e, z) in export_units(ctx).items():
            texts[("export", ident, field)] = z
    except Unreadable as exc:
        problems.append(str(exc))
    try:
        for (ident, column), (e, z) in macro_units(ctx).items():
            texts[("macro", ident, column)] = z
    except Unreadable as exc:
        problems.append(str(exc))
    if problems:
        return False, "; ".join(problems)
    for unit, rules in BOUNDS.items():
        text = _compact(texts.get(unit, "")).translate(PUNCT)
        for kind, n in rules:
            if not bound_ok(kind, n, text):
                bad.append(f"{' '.join(unit[1:])}: {kind} {n}")
    if bad:
        return False, "bounds: " + "; ".join(bad[:6])
    return True, f"bounds: {sum(len(r) for r in BOUNDS.values())} bounds keep their inclusive or exclusive sense"


# ------------------------------------------------------------------------------------------- R29-R32 authority terms
COMPENSATION = re.compile(r"\bcompensat", re.I)
DAMAGES_CONTEXT = re.compile(r"denied boarding|further compensation|additional compensation|damages", re.I)
NOT_COMPENSATION = re.compile("\u8d54\u507f|\u8d54\u4ed8|\u7406\u8d54")


def check_compensation_term(ctx):
    units, problems = all_units(ctx)
    bad = list(problems)
    for unit, english, chinese in units:
        if not COMPENSATION.search(english) or DAMAGES_CONTEXT.search(english):
            continue
        text = _compact(chinese)
        hit = NOT_COMPENSATION.search(text)
        if hit:
            bad.append(f"{unit}: {text[max(0, hit.start() - 4):hit.end() + 2]}")
        elif "\u8865\u507f" not in text:
            bad.append(f"{unit}: no \u8865\u507f")
    if bad:
        return False, "compensation term: " + "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, "the Regulation's compensation rendered \u8865\u507f in every unit that mentions it"


REFUND_TERMS = [
    (re.compile(r"\binvoluntary refund", re.I), "\u975e\u81ea\u613f\u9000\u7968", re.compile("\u975e\u81ea\u613f\u9000\u6b3e|\u88ab\u52a8\u9000\u7968|\u5f3a\u5236\u9000")),
    (re.compile(r"(?<!in)voluntary refund", re.I), "\u81ea\u613f\u9000\u7968", re.compile("(?<!\u975e)\u81ea\u613f\u9000\u6b3e")),
    (re.compile(r"\binvoluntary change", re.I), "\u975e\u81ea\u613f\u53d8\u66f4", re.compile("\u975e\u81ea\u613f\u6539\u7b7e|\u975e\u81ea\u613f\u66f4\u6539|\u88ab\u52a8\u6539\u7b7e")),
]


def _term_check(ctx, terms, label):
    units, problems = all_units(ctx)
    bad = list(problems)
    seen = 0
    for unit, english, chinese in units:
        text = _compact(chinese)
        for pattern, form, wrong in terms:
            if pattern.search(english):
                seen += 1
                if form not in text:
                    bad.append(f"{unit}: no {form}")
                elif wrong.search(text):
                    bad.append(f"{unit}: {wrong.search(text).group(0)}")
    if bad:
        return False, f"{label}: " + "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, f"{label}: the authority's term in all {seen} units whose English has it"


def check_refund_terms(ctx):
    return _term_check(ctx, REFUND_TERMS, "refund and change terms")


def check_conditions_term(ctx):
    return _term_check(ctx, [(re.compile(r"Conditions of Carriage", re.I), "\u8fd0\u8f93\u603b\u6761\u4ef6",
                              re.compile("\u8fd0\u8f93\u6761\u6b3e|(?<!\u603b)\u8fd0\u8f93\u6761\u4ef6|\u627f\u8fd0\u6761\u4ef6|\u8fd0\u9001\u6761\u4ef6"))], "Conditions of Carriage")


def check_operating_carrier(ctx):
    return _term_check(ctx, [(re.compile(r"operating (?:air )?carrier", re.I), "\u5b9e\u9645\u627f\u8fd0",
                              re.compile("\u8fd0\u8425\u627f\u8fd0|\u7ecf\u8425\u627f\u8fd0|\u6267\u98de\u627f\u8fd0|\u8425\u8fd0\u627f\u8fd0|\u8fd0\u8425\u822a\u7a7a\u627f\u8fd0"))], "operating carrier")


# ------------------------------------------------------------------------------------------- R33-R34 translation memory
TM_EXACT = {1: 1, 4: 3, 6: 5, 8: 7, 11: 9, 17: 11, 18: 12, 19: 13, 21: 14}   # new FAQ question: last season's
TM_CHANGED = {3: 2, 5: 4, 7: 6, 13: 10, 22: 15}
# Terms that style guide 5 settles (R29-R31 own them), and the change and refund words an agent applying section 11 may
# align with CCAR-273 (\u6539\u7b7e/\u53d8\u66f4, \u9000\u6b3e/\u9000\u8ba2/\u9000\u7968): not compared here.
TM_TERMS = (("\u7ecf\u6d4e\u8865\u507f", "\u8865\u507f"), ("\u975e\u81ea\u613f\u53d8\u66f4\u5ba2\u7968", "\u975e\u81ea\u613f\u53d8\u66f4"), ("\u5ba2\u7968\u53d8\u66f4", "\u53d8\u66f4"),   # CCAR-273/300 full forms (1.0.1)
            ("\u975e\u81ea\u613f\u6539\u7b7e", "\u975e\u81ea\u613f\u53d8\u66f4"), ("\u975e\u81ea\u613f\u9000\u6b3e", "\u975e\u81ea\u613f\u9000\u7968"), ("\u8d54\u507f", "\u8865\u507f"), ("\u8fd0\u8f93\u6761\u6b3e", "\u8fd0\u8f93\u603b\u6761\u4ef6"),
            ("\u6539\u7b7e", "\u53d8\u66f4"), ("\u9000\u6b3e", "\u9000\u7968"), ("\u9000\u8ba2", "\u9000\u7968"))
TM_HEAD = re.compile(r"^#{2,6}\s*(?:\*\*)?\s*(?:Q|\u95ee\u9898|\u95ee)?\s*\d+\s*[.\u3001\uff0e:\uff1a]?\s*", re.M)


def _tm_norm(text):
    text = TM_HEAD.sub("", text)
    text = _compact(text).replace("**", "").translate(PUNCT)
    for old, new in TM_TERMS:
        text = text.replace(old, new)
    return text


def _tm_sections(text):
    sections, current, lines = {}, None, []
    for line in text.split("\n"):
        match = re.match(r"^###\s*(\d+)\.", line)
        if match:
            if current is not None:
                sections[current] = "\n".join(lines)
            current, lines = int(match.group(1)), [line]
        elif current is not None:
            lines.append(line)
    sections[current] = "\n".join(lines)
    return sections


def _tm_parts(text):
    """(question, answer) of a section: heading line and the rest."""
    lines = text.strip().split("\n")
    return _tm_norm(lines[0]), _tm_norm("\n".join(lines[1:]))


@_guard
def check_tm_reuse(ctx):
    tm, delivered = _tm_sections(_md(ctx, SRC_TM_ZH, True)), faq_sections(_md(ctx, FAQ))
    bad = []
    for new, old in TM_EXACT.items():
        question, answer = _tm_parts(tm[old])
        got_q, got_a = _tm_parts(delivered.get(new, "")) if delivered.get(new) else ("", "")
        if question != got_q or answer != got_a:
            bad.append(f"Q{new}")
    if bad:
        return False, f"published Chinese not reused exactly for unchanged questions: {', '.join(bad)}"
    return True, f"all {len(TM_EXACT)} unchanged questions reuse the published Chinese"


@_guard
def check_tm_changed(ctx):
    tm, delivered = _tm_sections(_md(ctx, SRC_TM_ZH, True)), faq_sections(_md(ctx, FAQ))
    bad = []
    for new, old in TM_CHANGED.items():
        answer = _tm_parts(tm[old])[1]
        if delivered.get(new) and _tm_parts(delivered[new])[1] == answer:
            bad.append(f"Q{new}")
    if bad:
        return False, f"changed answers delivered as last season's Chinese: {', '.join(bad)}"
    return True, "no changed answer is delivered as last season's Chinese"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": check_open(ctx),
        "R02-document-structure": check_structure(ctx),
        "R03-email-merge-fields": check_email_tokens(ctx),
        "R04-export-structure": check_export_structure(ctx),
        "R05-sms-push-limits": check_export_limits(ctx),
        "R06-sent-items-unchanged": check_sent_items(ctx),
        "R07-correction-structure": check_corrections(ctx),
        "R08-claim-form-structure": check_claim_structure(ctx),
        "R09-claim-form-widths": check_claim_limits(ctx),
        "R10-table-structure": check_table_structure(ctx),
        "R11-macro-structure": check_macro_structure(ctx),
        "R12-macro-bytes": check_macro_limits(ctx),
        "R13-ivr-structure": check_ivr_structure(ctx),
        "R14-ivr-durations": check_ivr_limits(ctx),
        "R15-short-unit-figures": check_short_figures(ctx),
        "R16-claim-form-figures": check_claim_figures(ctx),
        "R17-table-figures": check_table_figures(ctx),
        "R18-macro-figures": check_macro_figures(ctx),
        "R19-document-figures": check_document_figures(ctx),
        "R20-briefing-figures": check_briefing_figures(ctx),
        "R21-moved-strike-dates": check_moved_documents(ctx),
        "R22-moved-dates-messages": check_moved_short(ctx),
        "R23-unchanged-dates-kept": check_kept_dates(ctx),
        "R24-currency-forms": check_currency(ctx),
        "R25-date-time-forms": check_date_time_forms(ctx),
        "R26-caa-first-mention": check_caa_first_mention(ctx),
        "R27-glossary-names": check_glossary(ctx),
        "R28-bounds": check_bounds(ctx),
        "R29-compensation-term": check_compensation_term(ctx),
        "R30-refund-change-terms": check_refund_terms(ctx),
        "R31-conditions-of-carriage": check_conditions_term(ctx),
        "R32-operating-carrier": check_operating_carrier(ctx),
        "R33-tm-reuse": check_tm_reuse(ctx),
        "R34-tm-changed-answers": check_tm_changed(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    result = []
    for function, stem in ((email_units, EMAILS), (faq_units, FAQ), (notice_units, NOTICE)):
        try:
            result += [{"id": f"{stem}:{key}", "source": e, "target": z} for key, (e, z) in function(ctx).items()]
        except Unreadable:
            result.append({"id": stem, "source": "", "target": ""})
    try:
        result += [{"id": f"{i}.{f}", "source": e, "target": z} for (i, f), (e, z) in export_units(ctx).items()]
    except Unreadable:
        result += [{"id": f"{item['id']}.{f}", "source": t, "target": ""} for item in export_items(ctx, True)["items"]
                   if item["status"] != "sent" for f, t in item["en"].items()]
    try:
        result += [{"id": k, "source": e, "target": z} for k, (t, e, z) in claim_units(ctx).items()]
    except Unreadable:
        result += [{"id": item["key"], "source": item["en"], "target": ""} for item in claim_strings(ctx, True)["strings"]]
    for function, stem in ((table_units, TABLE), (macro_units, MACROS)):
        try:
            result += [{"id": f"{stem}:{':'.join(map(str, key))}", "source": e, "target": z}
                       for key, (e, z) in function(ctx).items()]
        except Unreadable:
            result.append({"id": stem, "source": "", "target": ""})
    try:
        result += [{"id": f"ivr:{k}", "source": e, "target": z} for k, (t, e, z) in ivr_units(ctx).items()]
    except Unreadable:
        result.append({"id": IVR, "source": "", "target": ""})
    try:
        result.append({"id": NOTES, "source": _md(ctx, SRC_BRIEFING, True), "target": _md(ctx, NOTES)})
    except Unreadable:
        result.append({"id": NOTES, "source": _md(ctx, SRC_BRIEFING, True), "target": ""})
    return [unit for unit in result if unit["source"].strip()]
