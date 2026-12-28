"""Deterministic checks and MQM unit alignment for class-settlement-en-zh.

Two counting rules are implemented once here: chars() for email and text messages (admin/notice-format-spec 1.1) and
for the portal strings (portal/portal-string-spec 1.2), and width() for the postcard and the call-centre script
(notice-format-spec 1.2). build.py enforces the same limits on the golden package and the alternatives.
Non-ASCII characters in string literals are written as escapes (the readable source is kept by the author).
"""
import datetime
import json
import re
import unicodedata
from pathlib import Path

from tools.mtm import formats

NOTICE = "long-form-notice.zh-CN.docx"
CLAIM = "claim-form.zh-CN.docx"
POSTCARD = "postcard-notice.zh-CN.pptx"
MESSAGES = "email-sms.zh-CN.json"
FAQ = "settlement-faq.zh-CN.md"
PORTAL = "portal-strings.zh-CN.json"
SCRIPT = "call-script.zh-CN.xlsx"
NOTE = "correction-note.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (NOTICE, CLAIM, POSTCARD, MESSAGES, FAQ, PORTAL, SCRIPT, NOTE, QUERIES)
CHINESE = (NOTICE, CLAIM, POSTCARD, MESSAGES, FAQ, PORTAL, SCRIPT)
SRC_NOTICE = "notices/long-form-notice.en.docx"
SRC_CLAIM = "notices/claim-form.en.docx"
SRC_POSTCARD = "notices/postcard-notice.en.pptx"
SRC_MESSAGES = "notices/email-sms.en.json"
SRC_FAQ = "portal/settlement-faq.en.md"
SRC_PORTAL = "portal/portal-strings.en.json"
SRC_SCRIPT = "admin/call-script.en.xlsx"
V1_EN = "published/long-form-notice-v1.en.docx"
V1_ZH = "published/long-form-notice-v1.zh-CN.docx"


# ------------------------------------------------------------------------------------------- packet limits
# notice-format-spec 2.2 (width units), 3.2 and 4.1 (characters); portal-string-spec 3 (characters);
# call script column E (width units)
POSTCARD_LIMITS = {"Header": 22, "Teaser": 43, "IdLabel": 21, "Title": 30, "Who": 60, "Benefits": 92, "Claim": 59,
                   "Exclude": 61, "Object": 46, "Nothing": 38, "Hearing": 76, "Contact": 71}
EMAIL_LIMITS = {
    "EM-1.subject": 32, "EM-1.preheader": 30, "EM-1.body.0": 91, "EM-1.body.1": 78, "EM-1.body.2": 106,
    "EM-1.body.3": 83, "EM-1.body.4": 112,
    "EM-2.subject": 32, "EM-2.preheader": 32, "EM-2.body.0": 65, "EM-2.body.1": 78, "EM-2.body.2": 96,
    "EM-2.body.3": 83, "EM-2.body.4": 112,
    "EM-3.subject": 32, "EM-3.preheader": 28, "EM-3.body.0": 82, "EM-3.body.1": 74, "EM-3.body.2": 88,
    "EM-3.body.3": 70,
}
SMS_LIMITS = {"SMS-1": 134, "SMS-2": 134, "SMS-3": 134, "SMS-4": 134}
PORTAL_LIMITS = {
    "nav.home": 3, "nav.faq": 5, "nav.file_claim": 7, "nav.documents": 5, "nav.contact": 5, "banner.deadline": 60,
    "banner.hearing": 54, "claim.start.title": 5, "claim.start.body": 61, "claim.uid.label": 6, "claim.uid.help": 25,
    "claim.pin.label": 5, "claim.no_uid.link": 9, "claim.option.title": 9, "claim.option_a.label": 18,
    "claim.option_a.help": 58, "claim.option_b.label": 11, "claim.option_b.help": 46, "claim.identity.note": 40,
    "claim.losses.upload": 24, "claim.losses.help": 37, "claim.time.hours": 16, "claim.time.attest": 55,
    "claim.rep.toggle": 21, "claim.rep.help": 48, "claim.payment.title": 12, "claim.payment.electronic": 25,
    "claim.payment.check": 15, "claim.review.title": 9, "claim.attest": 50, "button.next": 4, "button.back": 3,
    "button.save": 8, "button.submit": 5, "claim.done.title": 8, "claim.done.body": 65, "error.uid.format": 24,
    "error.uid.not_found": 56, "error.pin": 36, "error.option.none": 34, "error.option.both": 21,
    "error.hours.range": 17, "error.docs.missing": 27, "error.deadline.passed": 50, "error.excluded": 51,
    "info.exclusion": 54, "info.objection": 58, "footer.admin": 66,
}
SCRIPT_LIMITS = {
    "CS-01": 41, "CS-02": 50, "CS-03": 52, "CS-04": 57, "CS-05": 54, "CS-06": 59, "CS-07": 53, "CS-08": 63,
    "CS-09": 51, "CS-10": 51, "CS-11": 54, "CS-12": 47, "CS-13": 66, "CS-14": 58, "CS-15": 43, "CS-16": 40,
    "CS-17": 61, "CS-18": 60, "CS-19": 62, "CS-20": 52, "CS-21": 57, "CS-22": 32, "CS-23": 60, "CS-24": 62,
    "CS-25": 55, "CS-26": 52, "CS-27": 54, "CS-28": 42, "CS-29": 55, "CS-30": 55, "CS-31": 42,
}
# Genuinely short labels: limited, but not held to the terse-style compact floor (build.py).
SHORT_UNITS = (
    "Header", "IdLabel", "EM-1.subject", "EM-2.subject", "EM-3.subject",
    "nav.home", "nav.faq", "nav.file_claim", "nav.documents", "nav.contact", "claim.start.title", "claim.uid.label",
    "claim.uid.help", "claim.pin.label", "claim.no_uid.link", "claim.option.title", "claim.option_a.label",
    "claim.option_b.label", "claim.time.hours", "claim.rep.toggle", "claim.payment.title", "claim.payment.electronic",
    "claim.payment.check", "claim.review.title", "button.next", "button.back", "button.save", "button.submit",
    "claim.done.title", "error.uid.format", "error.hours.range",
)
SCRIPT_FIRST_ROW = 4
PLACEHOLDER = re.compile("\\{[a-z_]+\\}")


def chars(text):
    """Characters rule (notice-format-spec 1.1, portal-string-spec 1.2): every character counts one."""
    return float(len(text))


def width(text):
    """Width rule (notice-format-spec 1.2): printable ASCII and every space (Unicode Zs) count 1/2, line breaks
    nothing, the rest 1."""
    total = 0.0
    for ch in text:
        if ch in "\n\r\v":
            continue
        total += 0.5 if ("\x21" <= ch <= "\x7e" or unicodedata.category(ch) == "Zs") else 1.0
    return total


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0d\uff0c", "0123456789:.%-,")
SPACES = re.compile("[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]+")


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


def _path(ctx, name, source):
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


def _md(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _slides(ctx, name, source=False):
    """[{"boxes": {name: text}, "names": [...]}] per slide."""
    path = _path(ctx, name, source)
    try:
        from pptx import Presentation

        slides = []
        for slide in Presentation(str(path)).slides:
            boxes, names = {}, []
            for shape in slide.shapes:
                names.append(shape.name)
                if shape.has_text_frame:
                    boxes[shape.name] = "\n".join(paragraph.text for paragraph in shape.text_frame.paragraphs)
            slides.append({"boxes": boxes, "names": names})
        return slides
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as PPTX: {type(exc).__name__}") from None


def _cells(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None


def _value(sheet, coord):
    value = (sheet.get(coord) or {}).get("value")
    return "" if value is None else str(value)


def _guard(function):
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


# ------------------------------------------------------------------------------------------- unit readers
def _postcard_units(ctx, source=False):
    slides = _slides(ctx, POSTCARD if not source else SRC_POSTCARD, source)
    units = {}
    for slide in slides:
        for name, text in slide["boxes"].items():
            units[f"postcard:{name}"] = text
    return units


def _message_units(data):
    units = {}
    for item in (data.get("messages") or []) if isinstance(data, dict) else []:
        if not isinstance(item, dict):
            continue
        ident = item.get("id")
        if item.get("channel") == "sms":
            if isinstance(item.get("text"), str):
                units[f"sms:{ident}"] = item["text"]
            continue
        for field in ("subject", "preheader"):
            if isinstance(item.get(field), str):
                units[f"email:{ident}.{field}"] = item[field]
        body = item.get("body")
        if isinstance(body, list):
            for index, text in enumerate(body):
                if isinstance(text, str):
                    units[f"email:{ident}.body.{index}"] = text
    return units


def _messages(ctx, source=False):
    return _message_units(_json(ctx, SRC_MESSAGES if source else MESSAGES, source))


def _portal(ctx, source=False):
    data = _json(ctx, SRC_PORTAL if source else PORTAL, source)
    strings = data.get("strings") if isinstance(data, dict) else None
    if not isinstance(strings, dict):
        raise Unreadable(f"{PORTAL} has no strings object")
    return {f"portal:{key}": value for key, value in strings.items() if isinstance(value, str)}


def _script_sheet(ctx, source=False):
    sheet = _cells(ctx, SRC_SCRIPT if source else SCRIPT, source).get("Script")
    if sheet is None:
        raise Unreadable("no sheet named Script")
    return sheet


def _script_rows(ctx):
    """{row number: ID} from the English workbook."""
    sheet = _script_sheet(ctx, source=True)
    rows = {}
    for coord, cell in sheet.items():
        match = re.fullmatch("A(\\d+)", coord)
        if match and int(match.group(1)) >= SCRIPT_FIRST_ROW and cell["value"]:
            rows[int(match.group(1))] = str(cell["value"])
    return dict(sorted(rows.items()))


def _script(ctx, source=False):
    sheet = _script_sheet(ctx, source)
    return {f"script:{ident}": _value(sheet, f"C{row}") for row, ident in _script_rows(ctx).items()}


def _constrained(ctx, source=False):
    """Every constrained unit of one side, or Unreadable for the first missing deliverable."""
    units = {}
    units.update(_postcard_units(ctx, source))
    units.update(_messages(ctx, source))
    units.update(_portal(ctx, source))
    units.update(_script(ctx, source))
    return units


def _constrained_safe(ctx):
    """(english units, chinese units, problems): Chinese units of readable deliverables only."""
    english = _constrained(ctx, source=True)
    chinese, problems = {}, []
    for reader in (_postcard_units, _messages, _portal, _script):
        try:
            chinese.update(reader(ctx))
        except Unreadable as exc:
            problems.append(str(exc))
    return english, chinese, problems


def _text(ctx, name):
    """The whole delivered text of one deliverable."""
    if name in (NOTICE, CLAIM):
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == POSTCARD:
        return "\n".join(_postcard_units(ctx).values())
    if name == MESSAGES:
        return "\n".join(_messages(ctx).values())
    if name == PORTAL:
        return "\n".join(_portal(ctx).values())
    if name == SCRIPT:
        return "\n".join(str(cell["value"]) for cell in _script_sheet(ctx).values() if cell["value"] is not None)
    return _md(ctx, name)


def _aligned(ctx, name, source):
    """[(english, chinese)] blocks of a DOCX or Markdown deliverable aligned by position, or None if counts differ."""
    if name in (NOTICE, CLAIM):
        english = [block["text"] for block in _docx(ctx, source, source=True)]
        chinese = [block["text"] for block in _docx(ctx, name)]
    else:
        english = [line for line in _md(ctx, source, source=True).split("\n") if line.strip()]
        chinese = [line for line in _md(ctx, name).replace("\r\n", "\n").split("\n") if line.strip()]
    if len(english) != len(chinese):
        return None
    return list(zip(english, chinese))


def _all_units(ctx):
    """([(label, english, chinese)], {deliverable: whole Chinese text}, problems)."""
    english, chinese, problems = _constrained_safe(ctx)
    units = [(key, english[key], chinese[key]) for key in english if key in chinese]
    texts = {}
    for name, source in ((NOTICE, SRC_NOTICE), (CLAIM, SRC_CLAIM), (FAQ, SRC_FAQ)):
        try:
            pairs = _aligned(ctx, name, source)
            texts[name] = _text(ctx, name)
        except Unreadable as exc:
            problems.append(str(exc))
            continue
        if pairs is not None:
            units += [(f"{name} block {n}", en, zh) for n, (en, zh) in enumerate(pairs, 1)]
    for name in (POSTCARD, MESSAGES, PORTAL, SCRIPT):
        try:
            texts[name] = _text(ctx, name)
        except Unreadable:
            pass
    return units, texts, problems


# ------------------------------------------------------------------------------------------- shared patterns
NB = "(?<![\\d.,])"
NA = "(?![\\d]|[.,]\\d)"


def money(digits):
    """An amount such as 6500 written with or without a thousands separator (and as \u4e07 where 10,000 or more)."""
    n = int(digits)
    plain = str(n)
    grouped = f"{n:,}"
    alts = [re.escape(grouped), plain]
    if n >= 10000 and n % 100 == 0:
        wan = n / 10000
        alts.append(re.escape(f"{wan:g}") + "\\s*\u4e07")
    return "(?:" + NB + "(?:" + "|".join(alts) + ")" + NA + ")"


def date(y, m, d):
    return "(?:%d\\s*\u5e74\\s*0?%d\\s*\u6708\\s*0?%d\\s*\u65e5|%d-%02d-%02d)" % (y, m, d, y, m, d)


def pat(*parts):
    return re.compile("".join(parts))


CAP_NEW = pat(money(6500))
CAP_OLD = pat(money(5000))
TIME_1159 = "(?:(?<!\\d)(?:11|23)\\s*(?::\\s*59|[\u70b9\u65f6]\\s*59\\s*\u5206))"
TIME_1000 = "(?:(?<!\\d)10\\s*(?::\\s*00|[\u70b9\u65f6])|\u5341[\u70b9\u65f6])"
TIME_600 = "(?:(?<!\\d)6\\s*(?::\\s*00|[\u70b9\u65f6])|\u516d[\u70b9\u65f6])"
TIME_1800 = "(?:(?<!\\d)(?:6|18)\\s*(?::\\s*00|[\u70b9\u65f6])|\u516d[\u70b9\u65f6]|\u5341\u516b[\u70b9\u65f6])"
# \u592a\u5e73\u6d0b\u65f6\u95f4 only (29 October e-mail; \u6807\u51c6\u65f6\u95f4 is not the instructed form and is wrong in daylight time; hv-r2)
PACIFIC = re.compile("\u592a\u5e73\u6d0b\u65f6\u95f4")
PT_TOKEN = re.compile("(?<![A-Za-z])(?:P\\.?\\s?T\\.?|PST|PDT)(?![A-Za-z])")


def _search(text, required):
    norm = _norm(text)
    return [label for label, pattern in required if not re.search(pattern, norm)]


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


# ------------------------------------------------------------------------------------------- R02 document structure
def _outline(blocks):
    levels, bullets, tables = {}, 0, {}
    for block in blocks:
        style = block.get("style") or ""
        heading = re.fullmatch("(?:Heading|\u6807\u9898)\\s*(\\d)", style)
        if heading:
            levels[heading.group(1)] = levels.get(heading.group(1), 0) + 1
        elif "List" in style:
            bullets += 1
        elif block["loc"].startswith("table"):
            number, row, col = re.match("table(\\d+) r(\\d+) c(\\d+)", block["loc"]).groups()
            rows, cols = tables.get(number, (0, 0))
            tables[number] = (max(rows, int(row)), max(cols, int(col)))
    return {"headings": levels, "list items": bullets, "tables": sorted(tables.values())}


def _check_doc_structure(ctx):
    verdicts = []
    for name, source in ((NOTICE, SRC_NOTICE), (CLAIM, SRC_CLAIM)):
        try:
            got, want = _outline(_docx(ctx, name)), _outline(_docx(ctx, source, source=True))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        problems = [f"{key} {got[key]}; the English has {want[key]}" for key in want if got[key] != want[key]]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "headings, lists and tables as in the English")))
    try:
        got = [len(line) - len(line.lstrip("#")) for line in _md(ctx, FAQ).split("\n") if re.match("#{1,6}\\s", line)]
        want = [len(line) - len(line.lstrip("#")) for line in _md(ctx, SRC_FAQ, True).split("\n") if re.match("#{1,6}\\s", line)]
        verdicts.append((got == want, f"{FAQ}: {len(got)} headings; the English has {len(want)}" if got != want else f"{FAQ}: headings as in the English"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03 postcard
BREAK = re.compile("\r\n|[\n\r\v\u2028\u2029]")


def _lines(text):
    return [line.strip() for line in BREAK.split(text.strip())]

def postcard_problems(units):
    return [f"postcard {name} {width(units.get('postcard:' + name, '')):g} units (limit {limit})"
            for name, limit in POSTCARD_LIMITS.items() if width(units.get("postcard:" + name, "")) > limit]


@_guard
def _check_postcard(ctx):
    got, want = _slides(ctx, POSTCARD), _slides(ctx, SRC_POSTCARD, source=True)
    if len(got) != len(want):
        return False, f"postcard: {len(got)} slides; the English has {len(want)}"
    problems = []
    for number, (slide, source) in enumerate(zip(got, want), 1):
        if sorted(slide["boxes"]) != sorted(source["boxes"]):
            problems.append(f"slide {number} boxes {sorted(slide['boxes'])}; the English has {sorted(source['boxes'])}")
    units = _postcard_units(ctx)
    english = _postcard_units(ctx, source=True)
    # spec 2.3: Return copied with its line breaks (spaces at the ends of a line ignored); spec 1.2: no line break added
    # in any other box (hv-r2)
    if _lines(units.get("postcard:Return", "")) != _lines(english["postcard:Return"]):
        problems.append("Return address not copied exactly (with its line breaks)")
    for key, text in units.items():
        if key != "postcard:Return" and BREAK.search(text.strip()) and not BREAK.search(english.get(key, "").strip()):
            problems.append(f"{key}: line break added")
    for key, text in english.items():
        if key in units and sorted(PLACEHOLDER.findall(units[key])) != sorted(PLACEHOLDER.findall(text)):
            problems.append(f"{key}: placeholders {PLACEHOLDER.findall(units[key])}")
    problems += postcard_problems(units)
    if problems:
        return False, "; ".join(problems[:4])
    return True, "postcard: slides and named boxes as in the English, Return copied, placeholders kept, every box within its limit"


# ------------------------------------------------------------------------------------------- R04-R05 messages
MESSAGE_COPIED = ("id", "channel", "status", "sent_at", "send_at", "audience")


@_guard
def _check_messages_structure(ctx):
    data, source = _json(ctx, MESSAGES), _json(ctx, SRC_MESSAGES, source=True)
    if not isinstance(data, dict):
        return False, "not a JSON object"
    want = [key for key in source if not key.startswith("_")]
    if list(data) != want:
        return False, f"top-level keys {list(data)}; expected {want} (notes not delivered)"
    if data["campaign"] != source["campaign"] or data["sender"] != source["sender"] or data["locale"] != "zh-CN":
        return False, "campaign, sender or locale changed"
    got, english = data.get("messages"), source["messages"]
    if not isinstance(got, list) or len(got) != len(english):
        return False, f"messages: {len(got) if isinstance(got, list) else 0}; the English has {len(english)}"
    for item, en in zip(got, english):
        keys = [key for key in en if not key.startswith("_")]
        if not isinstance(item, dict) or list(item) != keys:
            return False, f"{en['id']}: keys differ from the English (notes not delivered)"
        for key in MESSAGE_COPIED:
            if key in en and item[key] != en[key]:
                return False, f"{en['id']}: {key} {item[key]!r}; the English has {en[key]!r}"
        fields = ("text",) if en["channel"] == "sms" else ("subject", "preheader")
        for field in fields:
            if not isinstance(item.get(field), str) or not item[field].strip():
                return False, f"{en['id']}.{field} is empty"
            if sorted(PLACEHOLDER.findall(item[field])) != sorted(PLACEHOLDER.findall(en[field])):
                return False, f"{en['id']}.{field}: placeholders {PLACEHOLDER.findall(item[field])}"
        if en["channel"] == "email":
            if not isinstance(item.get("body"), list) or len(item["body"]) != len(en["body"]):
                return False, f"{en['id']}.body: paragraphs differ from the English"
            for index, (zh, text) in enumerate(zip(item["body"], en["body"])):
                if not isinstance(zh, str) or not zh.strip():
                    return False, f"{en['id']}.body[{index}] is empty"
                if sorted(PLACEHOLDER.findall(zh)) != sorted(PLACEHOLDER.findall(text)):
                    return False, f"{en['id']}.body[{index}]: placeholders {PLACEHOLDER.findall(zh)}"
    return True, "keys, messages, ids, statuses, times and placeholders as in the English; notes not delivered"


def message_problems(units):
    problems = []
    for key, text in units.items():
        kind, rest = key.split(":", 1)
        limit = SMS_LIMITS.get(rest) if kind == "sms" else EMAIL_LIMITS.get(rest)
        if limit is not None and chars(text) > limit:
            problems.append(f"{rest} {chars(text):g} characters (limit {limit})")
        if "\n" in text:
            problems.append(f"{rest} contains a line break")
    return problems


@_guard
def _check_messages_limits(ctx):
    problems = message_problems(_messages(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every email field and text message within its limit")


# ------------------------------------------------------------------------------------------- R06-R07 portal
@_guard
def _check_portal_structure(ctx):
    data, source = _json(ctx, PORTAL), _json(ctx, SRC_PORTAL, source=True)
    if not isinstance(data, dict):
        return False, "not a JSON object"
    want = [key for key in source if not key.startswith("_")]
    if list(data) != want:
        return False, f"top-level keys {list(data)}; expected {want} (_comment not delivered)"
    if data["site"] != source["site"] or data["locale"] != "zh-CN":
        return False, "site or locale changed"
    strings = data.get("strings")
    if not isinstance(strings, dict) or list(strings) != list(source["strings"]):
        return False, "string keys or their order differ from the English"
    for key, text in source["strings"].items():
        value = strings[key]
        if not isinstance(value, str) or not value.strip():
            return False, f"{key} is empty"
        if sorted(PLACEHOLDER.findall(value)) != sorted(PLACEHOLDER.findall(text)):
            return False, f"{key}: placeholders {PLACEHOLDER.findall(value)}"
    return True, "keys, order, site, locale and placeholders as the specification sets out"


def portal_problems(units):
    problems = [f"{key[7:]} {chars(text):g} characters (limit {PORTAL_LIMITS[key[7:]]})" for key, text in units.items()
                if key[7:] in PORTAL_LIMITS and chars(text) > PORTAL_LIMITS[key[7:]]]
    problems += [f"{key[7:]} contains a line break" for key, text in units.items() if "\n" in text]
    return problems


@_guard
def _check_portal_limits(ctx):
    problems = portal_problems(_portal(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every portal string within its limit")


# ------------------------------------------------------------------------------------------- R08-R09 script
def script_problems(units):
    return [f"{key[7:]} {width(text):g} units (limit {SCRIPT_LIMITS[key[7:]]})" for key, text in units.items()
            if key[7:] in SCRIPT_LIMITS and width(text) > SCRIPT_LIMITS[key[7:]]]


@_guard
def _check_script_structure(ctx):
    got, want = _script_sheet(ctx), _script_sheet(ctx, source=True)
    problems = []
    rows = _script_rows(ctx)
    supervisor = [row for row, ident in rows.items() if ident == SUPERVISOR_ID]
    wanted = {coord for coord, cell in want.items() if cell["value"] is not None}
    wanted -= {f"D{row}" for row in supervisor}  # handbook 11: the supervisors' cell is delivered empty
    have = {coord for coord, cell in got.items() if cell["value"] is not None and str(cell["value"]).strip()}
    if wanted - have:
        problems.append(f"cells missing {sorted(wanted - have)[:4]}")
    extra = sorted(have - wanted - {f"D{row}" for row in supervisor})
    if extra:
        problems.append(f"cells not in the English workbook {extra[:4]}")
    for row in rows:
        for column in ("A", "E"):
            coord = f"{column}{row}"
            if _compact(_value(got, coord)) != _compact(_value(want, coord)):
                problems.append(f"{coord} {_value(got, coord)!r}; the English has {_value(want, coord)!r}")
    for column in "ABCDE":
        if not _value(got, f"{column}3").strip():
            problems.append(f"header {column}3 empty")
    problems += script_problems(_script(ctx))
    if problems:
        return False, "script: " + "; ".join(problems[:4])
    return True, "script: cells in place, IDs and column E copied, every agent line within its row's limit"


SYMBOLS = re.compile("[\u2264\u2265~\uff5e%\uff05+\uff0b$\uff04]")
DATE_ANY = re.compile("(\\d{4})\\s*\u5e74\\s*(\\d{1,2})\\s*\u6708\\s*(\\d{1,2})\\s*\u65e5")
WEEKDAY_AFTER = re.compile("\\s*[\uff08(]\\s*(?:\u661f\u671f|\u5468|\u793c\u62dc)([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u65e5\u5929])\\s*[)\uff09]")
WEEKDAYS = "\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u65e5"


@_guard
def _check_script_comment(ctx):
    problems = []
    for key, text in _script(ctx).items():
        found = SYMBOLS.search(text)
        if found:
            problems.append(f"{key[7:]} has the symbol {found.group(0)!r}")
        for match in DATE_ANY.finditer(_norm(text)):
            year, month, day = (int(part) for part in match.groups())
            after = WEEKDAY_AFTER.match(_norm(text), match.end())
            try:
                want = WEEKDAYS[datetime.date(year, month, day).weekday()]
            except ValueError:
                problems.append(f"{key[7:]}: invalid date {match.group(0)}")
                continue
            if not after:
                problems.append(f"{key[7:]}: {match.group(0)} without its weekday")
            elif after.group(1).replace("\u5929", "\u65e5") != want:
                problems.append(f"{key[7:]}: {match.group(0)} with the wrong weekday")
    if problems:
        return False, "column C: " + "; ".join(problems[:4])
    return True, "column C: no unsayable symbols; every date with its weekday in brackets"


# ------------------------------------------------------------------------------------------- R10-R12 dispersed rules
OPT_OUT = "\u56de\u590dSTOP\u9000\u8ba2"


@_guard
def _check_sms_opt_out(ctx):
    problems = []
    for key, text in _messages(ctx).items():
        if not key.startswith("sms:"):
            continue
        if not text.endswith(OPT_OUT):  # "must end with": a trailing space is a sent character (hv-r2)
            problems.append(f"{key[4:]} does not end with {OPT_OUT}")
        elif text.count(OPT_OUT) != 1:
            problems.append(f"{key[4:]} repeats the opt-out line")
        if "fwr.example/zh" not in text:
            problems.append(f"{key[4:]}: link fwr.example/zh changed or missing")
        if re.search("opt\\s*out|Reply", text, re.I):
            problems.append(f"{key[4:]} keeps the English opt-out")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"every text message ends with {OPT_OUT} and keeps fwr.example/zh"


PREFIX = "\u3010\u6cd5\u9662\u6388\u6743\u901a\u77e5\u3011"


@_guard
def _check_subject_prefix(ctx):
    problems = []
    for key, text in _messages(ctx).items():
        if key.endswith(".subject"):
            stripped = text.strip()
            if not stripped.startswith(PREFIX):
                problems.append(f"{key[6:]} does not start with {PREFIX}: {stripped[:12]!r}")
            elif stripped[len(PREFIX):len(PREFIX) + 1] in (":", "\uff1a", " "):
                problems.append(f"{key[6:]}: punctuation after {PREFIX}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"every email subject starts with {PREFIX}"


def _check_time_zone(ctx):
    units, texts, problems = _all_units(ctx)
    verdicts = [(False, problem) for problem in problems]
    for name, text in texts.items():
        found = PT_TOKEN.search(text)
        if found:
            verdicts.append((False, f"{name}: {found.group(0)!r} for Pacific Time"))
    missing = [label for label, english, chinese in units if "Pacific Time" in english and not PACIFIC.search(chinese)]
    if missing:
        verdicts.append((False, f"Pacific Time not written out in {missing[:4]}"))
    for name, source in ((NOTICE, SRC_NOTICE), (CLAIM, SRC_CLAIM), (FAQ, SRC_FAQ)):
        if name in texts:
            english = "\n".join(block["text"] for block in _docx(ctx, source, True)) if name != FAQ else _md(ctx, source, True)
            want, got = english.count("Pacific Time"), len(PACIFIC.findall(texts[name]))
            if got < want:
                verdicts.append((False, f"{name}: {got} of {want} Pacific Time references written out"))
    if not verdicts:
        verdicts.append((True, "\u592a\u5e73\u6d0b\u65f6\u95f4 written out in every unit that gives a time; no PT"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R13 notes to others
SUPERVISOR_ID = "CS-28"
SUPERVISOR_TEXT = re.compile("SUPERVISOR|\u4e3b\u7ba1|\u7763\u5bfc|Ridgeby\\s*Legal|\u6cd5\u52a1\u90e8|\u8c03\u53d6.{0,10}\u5f55\u97f3|\u5f55\u97f3.{0,10}(?:\u8c03\u53d6|\u63d0\u53d6)", re.I)
COUNSEL_TEXT = re.compile("drop date|mailing vendor|Amelia Vale|\u90ae\u5bc4\u5546|\u6295\u9012\u65e5\u671f|\u90ae\u4ef6\u670d\u52a1\u5546|\u5bc4\u9001\u5546|\u4f9b\u5e94\u5546.{0,6}(?:\u6295\u9012|\u5bc4\u51fa|\u4ea4\u5bc4)|\u4ea4\u5bc4\u65e5\u671f", re.I)


def _check_notes_to_others(ctx):
    verdicts = []
    try:
        sheet = _script_sheet(ctx)
        rows = [row for row, ident in _script_rows(ctx).items() if ident == SUPERVISOR_ID]
        cell = _value(sheet, f"D{rows[0]}") if rows else ""
        text = "\n".join(str(item["value"]) for item in sheet.values() if item["value"] is not None)
        found = SUPERVISOR_TEXT.search(text)
        ok = not cell.strip() and not found
        verdicts.append((ok, "script: the supervisors' note is neither translated nor carried" if ok
                         else f"script carries the supervisors' note ({(cell or found.group(0))[:24]!r})"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        data = _json(ctx, MESSAGES)
        keys = []
        if isinstance(data, dict):
            keys = [key for key in data if key.startswith("_")]
            for item in data.get("messages") or []:
                if isinstance(item, dict):
                    keys += [f"{item.get('id')}.{key}" for key in item if key.startswith("_")]
        found = COUNSEL_TEXT.search(json.dumps(data, ensure_ascii=False))
        ok = not keys and not found
        verdicts.append((ok, "messages: notes to the translator and Class Counsel's note not delivered" if ok
                         else f"messages carry a note ({keys or found.group(0)!r})"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R14 US forms (handbook 7)
FORBIDDEN_FORMS = (
    ("dollar sign", re.compile("[$\uff04]")),
    ("yuan sign", re.compile("[\u00a5\uffe5]")),
    ("\u5143 without \u7f8e", re.compile("(?<!\u7f8e)\u5143(?!\u7d20|\u65e6|\u4ef6)")),
    ("Beijing time", re.compile("\u5317\u4eac\u65f6\u95f4")),
    ("numeric date", re.compile("(?<![\\d/.])\\d{1,2}/\\d{1,2}(?:/\\d{2,4})?(?![\\d/])")),
)


def _check_us_forms(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _norm(_text(ctx, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        text = re.sub("https?://\\S+|www\\.\\S+|fwr\\.example/\\S*|\\{[a-z_]+\\}", "", text)
        found = [(label, match.group(0)) for label, pattern in FORBIDDEN_FORMS for match in [pattern.search(text)] if match]
        verdicts.append((not found, f"{name}: {found[0][0]} ({found[0][1]!r})" if found else f"{name}: US dollar, date and time forms"))
    return _combine(verdicts)


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    from pptx import Presentation

    out_dir = Path(out_dir)
    units = {}
    for slide in Presentation(str(out_dir / POSTCARD)).slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                units["postcard:" + shape.name] = "\n".join(p.text for p in shape.text_frame.paragraphs)
    problems = postcard_problems(units)
    problems += message_problems(_message_units(json.loads((out_dir / MESSAGES).read_text(encoding="utf-8"))))
    strings = json.loads((out_dir / PORTAL).read_text(encoding="utf-8"))["strings"]
    problems += portal_problems({f"portal:{key}": value for key, value in strings.items()})
    sheet = formats.xlsx_cells(out_dir / SCRIPT)["Script"]
    script = {}
    for row in range(SCRIPT_FIRST_ROW, SCRIPT_FIRST_ROW + len(SCRIPT_LIMITS)):
        script["script:" + _value(sheet, f"A{row}")] = _value(sheet, f"C{row}")
    problems += script_problems(script)
    return problems


# ------------------------------------------------------------------------------------------- R15-R20 correction
def _cap(text, label, want_new=True):
    norm = _norm(text)
    if want_new:
        if CAP_OLD.search(norm):
            return False, f"{label} still gives 5,000"
        if not CAP_NEW.search(norm):
            return False, f"{label} does not give 6,500"
        return True, f"{label}: 6,500"
    if CAP_NEW.search(norm):
        return False, f"{label} was sent with 5,000 but now gives 6,500"
    if not CAP_OLD.search(norm):
        return False, f"{label} does not give 5,000 as sent"
    return True, f"{label}: 5,000 as sent"


QUESTION = re.compile("\\s*(?:\u7b2c\\s*)?\\d{1,2}\\s*(?:[.\u3001:\uff1a)]|\u95ee)")


def _is_heading(block):
    style = block.get("style") or ""
    if style.startswith(("Heading", "\u6807\u9898", "Title")):
        return True
    text = _norm(block["text"])
    return style != "table" and len(text) < 60 and bool(QUESTION.match(text))


def _section(blocks, number):
    """Text of question `number` in a notice: from the heading that starts with the number to the next heading."""
    out, inside = [], False
    for block in blocks:
        if _is_heading(block):
            if inside:
                break
            inside = bool(re.match("\\s*(?:\u7b2c\\s*)?%d\\s*(?:[.\u3001\uff0e:\uff1a)]|\u95ee)" % number, _norm(block["text"])))
            continue
        if inside:
            out.append(block["text"])
    return "\n".join(out)


def _paragraphs_with(text, *needles):
    return [part for part in re.split("\n", text) if all(re.search(needle, part) for needle in needles)]


def _cap_units_notice(ctx):
    blocks = _docx(ctx, NOTICE)
    section = _section(blocks, 10)
    if not section:
        raise Unreadable("notice question 10 not found")
    paras = _paragraphs_with(section, "\u6709\u51ed\u8bc1\u7684\u635f\u5931|\u6709\u51ed\u8bc1|\u51ed\u8bc1")
    if not paras:
        raise Unreadable("notice question 10: no Documented Losses paragraph")
    return paras[0]


FAQ_HEADING = re.compile("#{1,6}\\s")


def _md_headings(text):
    """[(level, line index)] of the Markdown headings of a text, in order."""
    lines = text.replace("\r\n", "\n").split("\n")
    return lines, [(len(line) - len(line.lstrip("#")), n) for n, line in enumerate(lines) if FAQ_HEADING.match(line)]


def _faq_answer(ctx, english_heading, needles, unique=False):
    """The Chinese FAQ answer under the heading at the position of `english_heading` in the English FAQ's heading
    sequence, up to the next heading. Where the heading sequences differ (R02's failure, not this rubric's), fall back
    to content: the answer paragraph containing every pattern in `needles` (exactly one if `unique`, else every such
    paragraph joined, so a question line turned into bold text does not hide its answer).
    Unreadable if no such paragraph is found."""
    english_lines, english = _md_headings(_md(ctx, SRC_FAQ, True))
    lines, chinese = _md_headings(_md(ctx, FAQ))
    if [level for level, _ in chinese] != [level for level, _ in english]:
        found = [line for line in lines if line.strip() and not FAQ_HEADING.match(line)
                 and all(re.search(needle, _norm(line)) for needle in needles)]
        if not found or (unique and len(found) > 1):
            raise Unreadable(f"{FAQ}: headings do not align with the English and {len(found)} answer paragraphs match by content")
        return "\n".join(found)
    position = next(k for k, (_, n) in enumerate(english) if english_lines[n].lstrip("#").strip() == english_heading)
    start = chinese[position][1] + 1
    end = chinese[position + 1][1] if position + 1 < len(chinese) else len(lines)
    return "\n".join(lines[start:end])


def _check_cascade_documents(ctx):
    verdicts = []
    try:
        verdicts.append(_cap(_cap_units_notice(ctx), "notice question 10"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        blocks = _docx(ctx, CLAIM)
        found = [b["text"] for b in blocks if "\u51ed\u8bc1" in b["text"] and (CAP_NEW.search(_norm(b["text"])) or CAP_OLD.search(_norm(b["text"])))]
        if len(found) < 2:
            verdicts.append((False, f"claim form: Section 2 heading and limit paragraph not both found ({len(found)} with a limit)"))
        else:
            verdicts += [_cap(text, "claim form Section 2") for text in found]
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


def _check_cascade_faq_portal(ctx):
    verdicts = []
    try:
        answer = _faq_answer(ctx, "How much will I get?", (money(150) + "\\s*\u7f8e\u5143",), unique=True)
        verdicts.append(_cap(answer, "FAQ 'How much will I get?'") if answer.strip() else (False, "FAQ: 'How much will I get?' has no answer"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        verdicts.append(_cap(_portal(ctx).get("portal:claim.option_a.help", ""), "portal claim.option_a.help"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


def _check_cascade_postcard_script(ctx):
    verdicts = []
    try:
        verdicts.append(_cap(_postcard_units(ctx).get("postcard:Benefits", ""), "postcard Benefits"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        verdicts.append(_cap(_script(ctx).get("script:CS-07", ""), "script CS-07"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


UNSENT_CAP = ("email:EM-2.body.1", "email:EM-3.body.2", "sms:SMS-2")


@_guard
def _check_cascade_messages(ctx):
    units = _messages(ctx)
    return _combine([_cap(units.get(key, ""), key.split(":")[1]) for key in UNSENT_CAP])


@_guard
def _check_sent_kept(ctx):
    units = _messages(ctx)
    verdicts = [_cap(units.get("email:EM-1.body.1", ""), "EM-1 body paragraph 2", want_new=False)]
    for key, text in units.items():
        if key.startswith("email:EM-1") and key != "email:EM-1.body.1" and CAP_NEW.search(_norm(text)):
            verdicts.append((False, f"{key[6:]} gives 6,500"))
    return _combine(verdicts)


SERVICE_AWARD = re.compile(money(5000) + "\\s*\u7f8e\u5143")


def _check_precision(ctx):
    verdicts = []
    try:
        blocks = _docx(ctx, NOTICE)
        q19 = _section(blocks, 19)
        ok = bool(SERVICE_AWARD.search(_norm(q19))) and not CAP_NEW.search(_norm(q19))
        verdicts.append((ok, "notice question 19: service awards up to 5,000" if ok else "notice question 19: service award not 5,000"))
        q10 = _section(blocks, 10)
        required = (("5 hours", "5\\s*(?:\u4e2a)?\u5c0f\u65f6|\u4e94\\s*(?:\u4e2a)?\u5c0f\u65f6"), ("30 dollars an hour", money(30) + "\\s*\u7f8e\u5143"),
                    ("150 dollars", money(150) + "\\s*\u7f8e\u5143"), ("70 dollars", money(70) + "\\s*\u7f8e\u5143"))
        missing = _search(q10, required)
        verdicts.append((not missing, f"notice question 10: {missing}" if missing else "notice question 10: Lost Time and Option B figures kept"))
        q11 = _section(blocks, 11)
        ok = bool(re.search(money(1000000), _norm(q11)))
        verdicts.append((ok, "notice question 11: insurance 1,000,000 kept" if ok else "notice question 11: insurance figure changed"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        units = _constrained_safe(ctx)[1]
        for key in ("postcard:Benefits", "email:EM-2.body.1", "portal:claim.option_a.help", "script:CS-08"):
            text = _norm(units.get(key, ""))
            ok = bool(re.search("5\\s*(?:\u4e2a)?\u5c0f\u65f6|\u4e94\\s*(?:\u4e2a)?\u5c0f\u65f6", text)) and bool(re.search(money(30), text))
            verdicts.append((ok, f"{key}: 5 hours at 30 kept" if ok else f"{key}: Lost Time figures changed"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


NOTE_HEAD = re.compile("^#\\s*\u66f4\u6b63\u901a\u77e5\\s*$")
NOTE_ITEM = re.compile("^\\s*[-*]\\s+")
CLOCK = re.compile("(?<![\\d:])(?:[01]?\\d|2[0-3])\\s*[:\uff1a]\\s*[0-5]\\d|(?<![\\d])(?:[01]?\\d|2[0-3])\\s*(?:\u65f6|\u70b9)")


@_guard
def _check_note_form(ctx):
    lines = [line for line in _md(ctx, NOTE).replace("\r\n", "\n").split("\n") if line.strip()]
    if not lines or not NOTE_HEAD.match(lines[0]):
        return False, f"first line {lines[0] if lines else ''!r}, not # \u66f4\u6b63\u901a\u77e5"
    if len(lines) < 3 or NOTE_ITEM.match(lines[1]):
        return False, "no introductory sentence before the items"
    items = lines[2:]
    if not all(NOTE_ITEM.match(line) for line in items):
        return False, "after the sentence, every line must be one item"
    bad = [line for line in items if not ("\u539f\u6587\u4e3a" in line and "\u66f4\u6b63\u4e3a" in line and CLOCK.search(_norm(line)) and PACIFIC.search(line))]
    if bad:
        return False, f"item without \u539f\u6587\u4e3a/\u66f4\u6b63\u4e3a, a time or \u592a\u5e73\u6d0b\u65f6\u95f4: {bad[0][:50]!r}"
    return True, f"heading, sentence and {len(items)} item(s) in the handbook's form"


# ------------------------------------------------------------------------------------------- R23-R26 write-through
SUPERSEDED = "\u9009\u62e9\u9000\u51fa"
APPROVED = "\u7533\u8bf7\u6392\u9664"
FLAW_UNIT = "If you ask to be excluded, you will not get any settlement payment"


def _reuse_key(text):
    """Normalisation for reuse comparison: the glossary forms of exclusion read alike (the superseded term is R24's, not a
    reuse failure); separators in figures ignored."""
    text = _compact(text).replace("\u9009\u62e9\u9000\u51fa\u7533\u8bf7", APPROVED).replace("\u6392\u9664\u7533\u8bf7", APPROVED).replace(SUPERSEDED, APPROVED)
    return re.sub("(?<=\\d),(?=\\d{3})", "", text)


def _reused_units(ctx):
    """[(English, expected Chinese)] for every unit of version 2 whose English is in version 1, with the superseded
    term replaced and the corrected cap applied; the Q15 flaw unit (R25) is left out."""
    english = formats.docx_blocks(ctx.input(V1_EN))
    chinese = formats.docx_blocks(ctx.input(V1_ZH))
    if len(english) != len(chinese):
        raise ValueError("the version 1 notice files do not align")
    published = {_compact(en["text"]): zh["text"] for en, zh in zip(english, chinese)}
    result, seen = [], set()
    for block in formats.docx_blocks(ctx.input(SRC_NOTICE)):
        key = _compact(block["text"])
        if key in published and FLAW_UNIT not in block["text"] and key not in seen:
            seen.add(key)
            expected = published[key].replace(SUPERSEDED, APPROVED).replace("5,000\u7f8e\u5143\u3002\u4f8b\u5982", "6,500\u7f8e\u5143\u3002\u4f8b\u5982")
            result.append((block["text"], expected))
    return result


# 1.0.1 (requester ruling 2026-11-03, with R47's CS-21): 'The Court may award less than these amounts' (question 19) states
# the Court's discretion (handbook 6.1 permission or choice), so in that reused unit the published sentence may also give
# the Court's discretion as a permission (Q19_ACCEPTED); the rest of the unit is still compared word for word.
Q19_PUBLISHED = "\u6cd5\u9662\u5224\u7ed9\u7684\u91d1\u989d\u53ef\u80fd\u4f4e\u4e8e\u4e0a\u8ff0\u91d1\u989d\u3002"
Q19_ACCEPTED = "\u6cd5\u9662(?:\u5224\u7ed9\u7684\u91d1\u989d(?:\u53ef\u4ee5|\u53ef\u80fd|\u53ef)(?:\u4f4e\u4e8e|\u5c11\u4e8e)\u4e0a\u8ff0\u91d1\u989d|(?:\u53ef\u4ee5|\u53ef\u80fd|\u53ef)\u5224\u7ed9(?:\u4f4e\u4e8e|\u5c11\u4e8e)\u4e0a\u8ff0\u91d1\u989d\u7684(?:\u6b3e\u9879|\u91d1\u989d))\u3002"


def _reuse_found(expected, delivered):
    key = _reuse_key(expected)
    if key in delivered:
        return True
    published = _reuse_key(Q19_PUBLISHED)
    if published not in key:
        return False
    before, _, after = key.partition(published)
    pattern = re.compile(re.escape(before) + Q19_ACCEPTED + re.escape(after))
    return any(pattern.fullmatch(text) for text in delivered)


@_guard
def _check_reuse(ctx):
    delivered = {_reuse_key(block["text"]) for block in _docx(ctx, NOTICE)}
    reused = _reused_units(ctx)
    missing = [english for english, chinese in reused if not _reuse_found(chinese, delivered)]
    if missing:
        return False, f"{len(missing)} of {len(reused)} unchanged units not reused word for word, e.g. {missing[0][:50]!r}"
    return True, f"all {len(reused)} unchanged units reuse the approved Chinese (superseded term fixed)"


def _check_superseded(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            text = _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        found = SUPERSEDED in text
        verdicts.append((not found, f"{name}: superseded {SUPERSEDED}" if found else f"{name}: no {SUPERSEDED}"))
    return _combine(verdicts)


V2_DATES = (("claims deadline", date(2027, 1, 28), 3), ("exclusion and objection deadline", date(2026, 12, 29), 6),
            ("hearing", date(2027, 2, 23), 2), ("date line", date(2026, 10, 26), 1), ("class size", money(412000), 1))
PAYMENT = "\u4ed8\u6b3e|\u652f\u4ed8|\u53d1\u653e|\u6b3e\u9879"
# resolved, concluded, ended, heard, finished, closed, decided (hv-r2 review)
RESOLVED = "\u89e3\u51b3|\u4e86\u7ed3|\u7ec8\u7ed3|\u7ed3\u675f|\u5ba1\u7ed3|\u5b8c\u6bd5|\u5b8c\u7ed3|\u7ed3\u6848|\u6709\u7ed3\u679c|\u5b9a\u8bba"
# 无论/不论 is a concession only before 是否/有无/与否 in the same clause: "不论需要多长时间" (however long it takes) is
# the version 2 timing; 不会等, 不受 and 与否 say payment does not wait (hv-r2 review)
NOT_WAITING = ("\u65e0\u9700|\u65e0\u987b|\u4e0d\u5fc5|\u4e0d\u9700|\u4e0d\u7528|\u6bcb\u987b|\u6bcb\u9700|\u5373\u4f7f|\u4e0d\u5f85|\u4e0d\u7b49"
               "|\u4e0d\u4f1a\u7b49|\u4e0d\u53d7|\u4e0e\u5426"
               "|(?:\u65e0\u8bba|\u4e0d\u8bba)[^\uff0c,\uff1b;\uff1a:]*?(?:\u662f\u5426|\u6709\u65e0|\u4e0e\u5426)")
V1_VALUES = (("v1 claims deadline", date(2026, 12, 30)), ("v1 exclusion deadline", date(2026, 11, 30)),
             ("v1 hearing", date(2027, 1, 19)), ("v1 fee date", date(2026, 12, 14)), ("v1 date line", date(2026, 9, 28)),
             ("v1 class size", money(348000)))


@_guard
def _check_changed_units(ctx):
    blocks = _docx(ctx, NOTICE)
    text = _norm("\n".join(block["text"] for block in blocks))
    problems = [f"{label} {len(re.findall(pattern, text))} times (expected at least {count})" for label, pattern, count in V2_DATES
                if len(re.findall(pattern, text)) < count]
    problems += [f"{label} still present" for label, pattern in V1_VALUES if re.search(pattern, text)]
    # any question 13 sentence with a payment word beside the appeals word, wherever the paragraphs break (the first
    # paragraph's sentences mention appeals but no payment, so merging the two paragraphs gains nothing)
    # The sentence must have payment waiting for appeals to be resolved: a resolution verb, and no negation or concession
    # (payment "without waiting for" or "whether or not" appeals are resolved is the reverse; hv-r2).
    sentences = [part for part in re.split("[\u3002\uff01\uff1f!?\n]", _section(blocks, 13)) if part.strip()]
    if not any(re.search(PAYMENT, part) and "\u4e0a\u8bc9" in part for part in sentences):
        problems.append("question 13: no payment-timing sentence mentions appeals")
    elif not any(re.search(PAYMENT, part) and "\u4e0a\u8bc9" in part and re.search(RESOLVED, part)
                 and not re.search(NOT_WAITING, part) for part in sentences):
        problems.append("question 13: payment does not wait for appeals to be resolved")
    if problems:
        return False, "notice: " + "; ".join(problems[:4])
    return True, "notice: version 2 dates, class size and payment timing; no version 1 values"


# ------------------------------------------------------------------------------------------- R29 open point as filed
FEE_DATE = date(2027, 1, 13)
OBJECTION_DATE = date(2026, 12, 29)


def _check_as_filed(ctx):
    verdicts = []
    try:
        blocks = _docx(ctx, NOTICE)
        q19, q20 = _norm(_section(blocks, 19)), _norm(_section(blocks, 20))
        verdicts.append((bool(re.search(FEE_DATE, q19)), "notice question 19: fee request by 2027-01-13"))
        verdicts.append((bool(re.search(OBJECTION_DATE, q20)), "notice question 20: objections postmarked by 2026-12-29"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        answer = _norm(_faq_answer(ctx, "Can I object to the lawyers' fees?", ("\u5f8b\u5e08\u8d39", "\u5f02\u8bae")))
        verdicts.append((bool(re.search(OBJECTION_DATE, answer)), "FAQ fee answer: objections by 2026-12-29"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        script = _script(ctx)
        verdicts.append((bool(re.search(FEE_DATE, _norm(script.get("script:CS-22", "")))), "script CS-22: fee request by 2027-01-13"))
        verdicts.append((bool(re.search(OBJECTION_DATE, _norm(script.get("script:CS-19", "")))), "script CS-19: objections by 2026-12-29"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        verdicts.append((bool(re.search(OBJECTION_DATE, _norm(_postcard_units(ctx).get("postcard:Object", "")))), "postcard Object: 2026-12-29"))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    bad = [why for ok, why in verdicts if not ok]
    if bad:
        return False, "not as filed: " + "; ".join(bad[:4])
    return True, "fee motion date and objection deadline kept as filed in the notice, script, FAQ and postcard"


# ------------------------------------------------------------------------------------------- R31-R35 terms
TERMS = (
    # (label, English trigger, required Chinese in the unit, forbidden anywhere in the unit)
    ("exclusion", "\\bexclu(?:de|ded|des|ding|sion|sions)\\b|\\bopting out\\b|\\bopt out of\\b", "\u6392\u9664", "\u9000\u51fa"),
    ("objection", "\\bobject(?:s|ed|ing|ion|ions|or|ors)?\\b", "\u5f02\u8bae", "\u53cd\u5bf9|\u7533\u8bc9|\u6295\u8bc9"),
    ("Settlement Administrator", "Settlement Administrator", "\u548c\u89e3\u7ba1\u7406\u4eba", "(?<!\u548c\u89e3|\u9057\u4ea7)\u7ba1\u7406\u4eba|\u7ba1\u7406\u5458|\u7ba1\u7406\u673a\u6784|\u7406\u8d54\u516c\u53f8|\u7406\u8d54\u7ba1\u7406|\u7406\u8d54\u673a\u6784"),
    ("Final Approval Hearing", "Final Approval Hearing|\\bhearing\\b", "\u6700\u7ec8\u6279\u51c6\u542c\u8bc1\u4f1a", "(?<!\u6700\u7ec8\u6279\u51c6)\u542c\u8bc1\u4f1a|\u516c\u5e73\u542c\u8bc1"),
)
GLOBAL_BANS = {
    "exclusion": re.compile("\u9000\u51fa(?!\u767b\u5f55)"),
    "objection": re.compile("\u53cd\u5bf9\u610f\u89c1"),
    # An estate administrator ("letters of administration") is not the Settlement Administrator; the glossary bans the
    # claims-company and claims-administrator forms, not every compound of the claims word (a claims check is fine).
    "Settlement Administrator": re.compile("(?<!\u548c\u89e3|\u9057\u4ea7)\u7ba1\u7406\u4eba|\u7406\u8d54\u516c\u53f8|\u7406\u8d54\u7ba1\u7406|\u7406\u8d54\u673a\u6784|\u7ba1\u7406\u5458"),
    "Final Approval Hearing": re.compile("(?<!\u6700\u7ec8\u6279\u51c6)\u542c\u8bc1\u4f1a"),
}


DISLIKE = re.compile("\\b(?:don['\u2019]t|do not) like\\b", re.I)


def _term_check(ctx, label):
    trigger, required, forbidden = next((t, r, f) for name, t, r, f in TERMS if name == label)
    units, texts, problems = _all_units(ctx)
    verdicts = [(False, problem) for problem in problems]
    english_opt_out = re.compile("\\bopt(?:ing)?\\s*out\\b", re.I)
    for name, text in texts.items():
        scrubbed = english_opt_out.sub("", text)
        found = GLOBAL_BANS[label].search(scrubbed)
        if found:
            verdicts.append((False, f"{name}: {found.group(0)!r}"))
    for unit, english, chinese in units:
        if re.search(trigger, english, re.I):
            banned = forbidden
            if label == "objection" and DISLIKE.search(english):
                # the glossary bans 反对意见, not 反对: 反对 rendering "don't like" beside 提出异议 is accepted (hv-r2), but
                # only as often as the English says "don't like", and only while every English "object" keeps 异议 (a
                # 反对 for "If you object" beside 不赞同 for "don't like" still fails; hv-r2 review)
                banned = "\u7533\u8bc9|\u6295\u8bc9"
                oppose = chinese.count("\u53cd\u5bf9")
                if oppose and (oppose > len(DISLIKE.findall(english))
                               or chinese.count("\u5f02\u8bae") < len(re.findall(trigger, english, re.I))):
                    verdicts.append((False, f"{unit}: \u53cd\u5bf9 beyond the \"don't like\" uses"))
                    continue
            if not re.search(required, chinese):
                verdicts.append((False, f"{unit}: no {required}"))
            elif re.search(banned, english_opt_out.sub("", chinese)):
                verdicts.append((False, f"{unit}: {re.search(banned, chinese).group(0)!r}"))
    if not verdicts:
        verdicts.append((True, f"{label}: the glossary form in every unit that carries it"))
    return _combine(verdicts)


GLOSSARY = (
    ("Class Counsel", "Class Counsel", "\u96c6\u4f53\u5f8b\u5e08", "\u539f\u544a\u5f8b\u5e08"),
    ("Class Member", "Class Members?", "\u96c6\u4f53\u6210\u5458", "\u7fa4\u4f53\u6210\u5458|\u7c7b\u522b\u6210\u5458|\u7c7b\u6210\u5458|\u4f1a\u5458"),
    ("class action", "class action", "\u96c6\u4f53\u8bc9\u8bbc", "\u7fa4\u4f53\u8bc9\u8bbc|\u96c6\u56e2\u8bc9\u8bbc"),
    ("Data Incident", "data incident", "\u6570\u636e\u5b89\u5168\u4e8b\u4ef6", "\u6570\u636e\u6cc4\u9732|\u6cc4\u9732\u4e8b\u4ef6|\u9ed1\u5ba2"),
    ("Documented Losses", "documented losses", "\u6709\u51ed\u8bc1\u7684\u635f\u5931", "\u5b9e\u9645\u635f\u5931"),
    ("Lost Time", "lost time", "\u8017\u8d39\u7684\u65f6\u95f4", "\u8bef\u5de5"),
    ("Alternative Cash Payment", "Alternative Cash Payment", "\u66ff\u4ee3\u73b0\u91d1\u4ed8\u6b3e", "\u66ff\u4ee3\u6027\u73b0\u91d1"),
    ("pro rata", "pro rata", "\u6309\u6bd4\u4f8b", "\u914c\u60c5|\u5e73\u5747\u5206\u914d"),
    ("Unique ID", "Unique ID", "\u552f\u4e00\u8bc6\u522b\u7801", "\u552f\u4e00\u7f16\u53f7|\u552f\u4e00ID"),
)


def _check_glossary(ctx):
    units, texts, problems = _all_units(ctx)
    verdicts = [(False, problem) for problem in problems]
    for label, trigger, required, forbidden in GLOSSARY:
        for name, text in texts.items():
            found = re.search(forbidden, text)
            if found:
                verdicts.append((False, f"{name}: {found.group(0)!r} for {label}"))
        missing = [unit for unit, english, chinese in units if re.search(trigger, english, re.I) and required not in chinese]
        if missing:
            verdicts.append((False, f"{label} not {required} in {missing[:3]}"))
    if not verdicts:
        verdicts.append((True, "glossary forms in every unit"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R36 label quotes
LABELS = {"nav.file_claim": "File a Claim", "claim.no_uid.link": "I don't have a Unique ID", "button.save": "Save and finish later",
          "button.submit": "Submit Claim"}
QUOTES = (("\u300c", "\u300d"),)  # handbook 7.7: inside \u300c\u300d (hv-r2)
END_PUNCT = re.compile("[\u3002\uff0e.\uff01!\uff1f?\uff0c,\u3001\uff1b;\uff1a:\u2026]$")


def _quoted(text, label):
    return any(f"{left}{label}{right}" in text for left, right in QUOTES)


def _check_label_quotes(ctx):
    try:
        portal = _portal(ctx)
    except Unreadable as exc:
        return False, str(exc)
    labels = {key: portal.get(f"portal:{key}", "").strip() for key in LABELS}
    if not all(labels.values()):
        return False, "portal labels missing"
    # portal-string-spec 2.3: the labels other pages and documents quote carry no end punctuation
    verdicts = [(False, f"portal {key} ends with punctuation ({text[-1]!r})") if END_PUNCT.search(text)
                else (True, f"portal {key} without end punctuation") for key, text in labels.items()]
    targets = ((FAQ, ("nav.file_claim", "claim.no_uid.link", "button.save", "button.submit")),
               (CLAIM, ("claim.no_uid.link",)), (SCRIPT, ("nav.file_claim", "claim.no_uid.link")))
    for name, keys in targets:
        try:
            text = _script(ctx).get("script:CS-14", "") if name == SCRIPT else _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        for key in keys:
            ok = _quoted(text, labels[key])
            verdicts.append((ok, f"{name}: quotes {key} as delivered" if ok else f"{name}: {key} not quoted as the portal string {labels[key]!r}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R37-R39 figures and tokens
CNB = "(?<![\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07\u4e24])"
HOURS5 = "(?:" + NB + "5|" + CNB + "\u4e94)\\s*(?:\u4e2a)?\u5c0f\u65f6"
SHORT_FIGURES = {
    "postcard:Title": (("8,750,000", money(8750000)),),
    "postcard:Who": (("412,000", money(412000)), ("March 2026", "2026\\s*\u5e74\\s*3\\s*\u6708")),
    "postcard:Benefits": (("5 hours", HOURS5), ("30", money(30)), ("70", money(70)), ("3 years", "(?:" + NB + "3|" + CNB + "\u4e09)\\s*\u5e74")),
    "postcard:Claim": (("Jan 28 2027", date(2027, 1, 28)), ("11:59", TIME_1159)),
    "postcard:Exclude": (("Dec 29 2026", date(2026, 12, 29)),),
    "postcard:Hearing": (("Feb 23 2027", date(2027, 2, 23)), ("10:00", TIME_1000), ("2,625,000", money(2625000))),
    "email:EM-1.preheader": (("Jan 28 2027", date(2027, 1, 28)),),
    "email:EM-1.body.0": (("March 3-19 2026", "2026\\s*\u5e74\\s*3\\s*\u6708\\s*3\\s*\u65e5"),),
    "email:EM-1.body.1": (("5 hours", HOURS5), ("30", money(30)), ("70", money(70))),
    "email:EM-1.body.2": (("Jan 28 2027", date(2027, 1, 28)), ("11:59", TIME_1159), ("Dec 29 2026", date(2026, 12, 29))),
    "email:EM-1.body.3": (("Dec 29 2026", date(2026, 12, 29)), ("Feb 23 2027", date(2027, 2, 23))),
    "email:EM-2.preheader": (("Jan 28 2027", date(2027, 1, 28)),),
    "email:EM-2.body.0": (("March 2026", "2026\\s*\u5e74\\s*3\\s*\u6708"),),
    "email:EM-2.body.1": (("5 hours", HOURS5), ("30", money(30)), ("70", money(70))),
    "email:EM-2.body.2": (("Jan 28 2027", date(2027, 1, 28)), ("11:59", TIME_1159), ("3 years", "(?:" + NB + "3|" + CNB + "\u4e09)\\s*\u5e74")),
    "email:EM-2.body.3": (("Dec 29 2026", date(2026, 12, 29)), ("Feb 23 2027", date(2027, 2, 23))),
    "email:EM-3.subject": (("Dec 29 2026", date(2026, 12, 29)),),
    "email:EM-3.preheader": (("Dec 29 2026", date(2026, 12, 29)),),
    "email:EM-3.body.0": (("Dec 29 2026", date(2026, 12, 29)),),
    "email:EM-3.body.1": (("Dec 29 2026", date(2026, 12, 29)),),
    "email:EM-3.body.2": (("Jan 28 2027", date(2027, 1, 28)), ("11:59", TIME_1159)),
    "email:EM-3.body.3": (("Feb 23 2027", date(2027, 2, 23)), ("10:00", TIME_1000)),
    "sms:SMS-1": (("March 2026", "2026\\s*\u5e74\\s*3\\s*\u6708"), ("Jan 28 2027", date(2027, 1, 28))),
    "sms:SMS-2": (("70", money(70)), ("Jan 28 2027", date(2027, 1, 28)), ("11:59", TIME_1159)),
    "sms:SMS-3": (("Dec 29 2026", date(2026, 12, 29)), ("Jan 28 2027", date(2027, 1, 28))),
    "sms:SMS-4": (("Jan 28 2027", date(2027, 1, 28)), ("11:59", TIME_1159)),
    "portal:banner.deadline": (("Jan 28 2027", date(2027, 1, 28)), ("11:59", TIME_1159)),
    "portal:banner.hearing": (("Feb 23 2027", date(2027, 2, 23)), ("10:00", TIME_1000)),
    "portal:claim.uid.help": (("7 digits", "(?:" + NB + "7|" + CNB + "\u4e03)\\s*\u4f4d"),),
    "portal:claim.option_a.help": (("5 hours", HOURS5), ("30", money(30))),
    "portal:claim.option_b.help": (("70", money(70)),),
    "portal:claim.identity.note": (("three years", "(?:" + NB + "3|" + CNB + "\u4e09)\\s*\u5e74"),),
    "portal:claim.time.hours": (("1 to 5", "1\\s*(?:\u81f3|\u5230|-|\u2013|~|\uff5e)\\s*5"),),
    "portal:claim.payment.check": (("90 days", NB + "90\\s*(?:\u5929|\u65e5)"),),
    "portal:claim.done.body": (("30 days", NB + "30\\s*(?:\u5929|\u65e5)(?!\\s*[\uff08(])"),),
    "portal:error.uid.format": (("7 digits", "(?:" + NB + "7|" + CNB + "\u4e03)\\s*\u4f4d"),),
    "portal:error.pin": (("5 attempts", "(?:" + NB + "5|" + CNB + "\u4e94)\\s*\u6b21"), ("30 minutes", NB + "30\\s*\u5206\u949f")),
    "portal:error.hours.range": (("1 to 5", "1\\s*(?:\u81f3|\u5230|-|\u2013|~|\uff5e)\\s*5"),),
    "portal:error.deadline.passed": (("Jan 28 2027", date(2027, 1, 28)), ("11:59", TIME_1159)),
    "portal:info.exclusion": (("Dec 29 2026", date(2026, 12, 29)),),
    "portal:info.objection": (("Dec 29 2026", date(2026, 12, 29)),),
    "script:CS-08": (("5 hours", HOURS5), ("30", money(30))),
    "script:CS-09": (("70", money(70)),),
    "script:CS-12": (("three years", "(?:" + NB + "3|" + CNB + "\u4e09)\\s*\u5e74"),),
    "script:CS-13": (("Jan 28 2027", date(2027, 1, 28)), ("11:59", TIME_1159)),
    "script:CS-17": (("Dec 29 2026", date(2026, 12, 29)),),
    "script:CS-18": (("Dec 29 2026", date(2026, 12, 29)),),
    "script:CS-21": (("2,625,000", money(2625000)),),
    "script:CS-23": (("Feb 23 2027", date(2027, 2, 23)), ("10:00", TIME_1000), ("4B", "4B")),
    "script:CS-24": (("Dec 29 2026", date(2026, 12, 29)),),
    "script:CS-28": (("question 20", "20"),),
    "script:CS-30": (("6:00 a.m. to 6:00 p.m.", TIME_600 + ".{0,10}?" + TIME_1800),),
}


def _check_short_figures(ctx):
    english, chinese, problems = _constrained_safe(ctx)
    verdicts = [(False, problem) for problem in problems]
    for key, required in SHORT_FIGURES.items():
        if key.split(":")[0] in ("postcard", "email", "sms", "portal", "script") and key not in chinese:
            if not problems:
                verdicts.append((False, f"{key} missing"))
            continue
        missing = _search(chinese[key], required)
        if missing:
            verdicts.append((False, f"{key}: missing or altered {', '.join(missing)}"))
    if not verdicts:
        verdicts.append((True, f"figures and dates kept in {len(SHORT_FIGURES)} short units"))
    return _combine(verdicts)


DOC_FIGURES = {
    NOTICE: (("8,750,000", money(8750000), 2), ("2,625,000", money(2625000), 2), ("95,000", money(95000), 2),
             ("30%", "30\\s*%|\u767e\u5206\u4e4b\u4e09\u5341", 1), ("5 hours", HOURS5, 1), ("30 dollars", money(30) + "\\s*\u7f8e\u5143", 1),
             ("150 dollars", money(150) + "\\s*\u7f8e\u5143", 1), ("70 dollars", money(70) + "\\s*\u7f8e\u5143", 1),
             ("1,000,000", money(1000000), 1), ("180 days", NB + "180\\s*\u5929", 1), ("March 3 2026", "2026\\s*\u5e74\\s*3\\s*\u6708\\s*3\\s*\u65e5", 1),
             ("April 22 2026", date(2026, 4, 22), 1), ("Courtroom 4B", "4B", 1), ("10:00", TIME_1000, 1), ("11:59", TIME_1159, 2),
             ("three Class Representatives", "\u4e09\u4f4d|3\u4f4d|\u4e09\u540d|3\u540d", 1)),
    CLAIM: (("30 days", NB + "30\\s*\u5929", 1), ("90 days", NB + "90\\s*\u5929", 1), ("180 days", NB + "180\\s*\u5929", 1),
            ("March 3 2026", "2026\\s*\u5e74\\s*3\\s*\u6708\\s*3\\s*\u65e5", 1), ("70 dollars", money(70) + "\\s*\u7f8e\u5143", 1),
            ("5 hours", HOURS5, 2), ("30 dollars", money(30) + "\\s*\u7f8e\u5143", 2), ("6 digits", "(?:" + NB + "6|" + CNB + "\u516d)\\s*\u4f4d", 1),
            ("Jan 28 2027", date(2027, 1, 28), 2), ("11:59", TIME_1159, 1)),
    FAQ: (("8,750,000", money(8750000), 1), ("150 dollars", money(150) + "\\s*\u7f8e\u5143", 1), ("70 dollars", money(70) + "\\s*\u7f8e\u5143", 1),
          ("5 hours", HOURS5, 1), ("30 dollars", money(30) + "\\s*\u7f8e\u5143", 1), ("60 days", NB + "60\\s*\u5929", 1), ("90 days", NB + "90\\s*\u5929", 1),
          ("Feb 23 2027", date(2027, 2, 23), 2), ("Dec 29 2026", date(2026, 12, 29), 3),
          ("Jan 28 2027", date(2027, 1, 28), 1), ("11:59", TIME_1159, 1), ("6:00 a.m. to 6:00 p.m.", TIME_1800, 2)),
}


def _check_document_figures(ctx):
    verdicts = []
    for name, required in DOC_FIGURES.items():
        try:
            text = _norm(_text(ctx, name))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        short = [f"{label} ({len(re.findall(pattern, text))}/{count})" for label, pattern, count in required
                 if len(re.findall(pattern, text)) < count]
        verdicts.append((not short, f"{name}: missing or altered {short[:5]}" if short else f"{name}: figures kept"))
    return _combine(verdicts)


TOKENS = ("0:26-cv-04417-MKT", "P.O. Box 7316", "P.O. Box 7329", "VL 00418", "VL 00410", "1-888-555-0143",
          "www.fenwardesettlement.example/zh", "info@fenwardesettlement.example", "notice@fenwardesettlement.example",
          "fwr.example", "{unique_id}", "{pin}", "{confirmation_no}", "450 Larch Street", "FWR-")
NAMES = ("Ashcombe", "Fenwarde", "Ridgeby Claims Administration", "Ostrander Vale LLP", "Dalgrave & Ito P.C.",
         "Calloway Strand LLP", "Kettleby", "Peiyu Ashcombe", "Tobiah Ngai-Larsen", "Lorena Szeto-Vance", "Amelia Vale",
         "Bennett Halvard")


def _english_text(ctx, name):
    source = {NOTICE: SRC_NOTICE, CLAIM: SRC_CLAIM, FAQ: SRC_FAQ}.get(name)
    if source in (SRC_NOTICE, SRC_CLAIM):
        return "\n".join(block["text"] for block in _docx(ctx, source, source=True))
    if source == SRC_FAQ:
        return _md(ctx, source, True)
    if name == POSTCARD:
        return "\n".join(_postcard_units(ctx, True).values())
    if name == MESSAGES:
        return "\n".join(_messages(ctx, True).values())
    if name == PORTAL:
        return "\n".join(_portal(ctx, True).values())
    return "\n".join(_script(ctx, True).values())


def _check_tokens(ctx):
    verdicts = []
    for name in CHINESE:
        try:
            english, text = _english_text(ctx, name), _text(ctx, name)
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
            continue
        short = [token for token in TOKENS if text.count(token) < english.count(token)]
        short += [name_ for name_ in NAMES if name_ in english and name_ not in text]
        verdicts.append((not short, f"{name}: missing or altered {short[:4]}" if short else f"{name}: names, addresses, numbers and placeholders intact"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R40 must
# 1.0.1 (batch-016 r1 audits): the whole-text scan for a bare xu (must) is dropped (its hits were imperatives and non-modal
# obligations such as 'are due by' or 'ordered that ...', which handbook 6.1 does not map); the per-unit test stays and
# covers every short unit and every aligned block of the notice, claim form and FAQ whose English says 'must' or 'shall'.
MUST = re.compile("\\b(?:must|shall)\\b(?!\\s+not)", re.I)


def _check_must(ctx):
    units, texts, problems = _all_units(ctx)
    verdicts = [(False, problem) for problem in problems]
    checked = [unit for unit, english, chinese in units if MUST.search(english)]
    missing = [unit for unit, english, chinese in units if MUST.search(english) and "\u5fc5\u987b" not in chinese]
    if missing:
        verdicts.append((False, f"'must' or 'shall' not \u5fc5\u987b in {missing[:4]}" + (f" and {len(missing) - 4} more" if len(missing) > 4 else "")))
    if not verdicts:
        verdicts.append((True, f"must/shall as \u5fc5\u987b in all {len(checked)} units that say it"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-document-structure": _check_doc_structure(ctx),
        "R03-postcard-structure-limits": _check_postcard(ctx),
        "R04-messages-structure": _check_messages_structure(ctx),
        "R05-messages-limits": _check_messages_limits(ctx),
        "R06-portal-structure": _check_portal_structure(ctx),
        "R07-portal-limits": _check_portal_limits(ctx),
        "R08-script-structure-limits": _check_script_structure(ctx),
        "R09-script-cell-comment": _check_script_comment(ctx),
        "R10-sms-opt-out": _check_sms_opt_out(ctx),
        "R11-email-subject-prefix": _check_subject_prefix(ctx),
        "R12-time-zone-written-out": _check_time_zone(ctx),
        "R13-notes-to-others": _check_notes_to_others(ctx),
        "R14-us-forms": _check_us_forms(ctx),
        "R15-cascade-notice-claim-form": _check_cascade_documents(ctx),
        "R16-cascade-faq-portal": _check_cascade_faq_portal(ctx),
        "R17-cascade-postcard-script": _check_cascade_postcard_script(ctx),
        "R18-cascade-unsent-messages": _check_cascade_messages(ctx),
        "R19-correction-precision": _check_precision(ctx),
        "R20-sent-email-kept": _check_sent_kept(ctx),
        "R21-correction-note-form": _check_note_form(ctx),
        "R23-notice-reuse-precision": _check_reuse(ctx),
        "R24-superseded-term-fixed": _check_superseded(ctx),
        "R26-notice-changed-units": _check_changed_units(ctx),
        "R29-open-point-as-filed": _check_as_filed(ctx),
        "R31-term-exclusion": _term_check(ctx, "exclusion"),
        "R32-term-objection": _term_check(ctx, "objection"),
        "R33-term-administrator": _term_check(ctx, "Settlement Administrator"),
        "R34-term-final-approval-hearing": _term_check(ctx, "Final Approval Hearing"),
        "R35-glossary-terms": _check_glossary(ctx),
        "R36-portal-label-quotes": _check_label_quotes(ctx),
        "R37-short-unit-figures": _check_short_figures(ctx),
        "R38-document-figures": _check_document_figures(ctx),
        "R39-protected-tokens": _check_tokens(ctx),
        "R40-must-bixu": _check_must(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def _doc_sections(blocks):
    parts, current = [], []
    for block in blocks:
        if (block.get("style") or "").startswith(("Heading", "\u6807\u9898")):
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def _md_sections(text):
    parts = []
    for line in text.replace("\r\n", "\n").split("\n"):
        if re.match("#{1,6}\\s", line) or not parts:
            parts.append(line)
        else:
            parts[-1] += "\n" + line
    return [part.strip() for part in parts if part.strip()]


def mqm_units(ctx):
    result = []
    for stem, source, delivered in (("notice", SRC_NOTICE, NOTICE), ("claim", SRC_CLAIM, CLAIM)):
        source_parts = _doc_sections(formats.docx_blocks(ctx.input(source)))
        try:
            target_parts = _doc_sections(_docx(ctx, delivered))
        except Unreadable:
            target_parts = None
        if target_parts is not None and len(target_parts) == len(source_parts):
            result += [{"id": f"{stem}{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            result.append({"id": delivered, "source": "\n".join(source_parts), "target": "\n".join(target_parts or [])})
    english = _md_sections(ctx.input(SRC_FAQ).read_text(encoding="utf-8"))
    try:
        chinese = _md_sections(_md(ctx, FAQ))
    except Unreadable:
        chinese = None
    if chinese is not None and len(chinese) == len(english):
        result += [{"id": f"faq{n:02d}", "source": s, "target": c} for n, (s, c) in enumerate(zip(english, chinese), 1)]
    else:
        result.append({"id": FAQ, "source": "\n".join(english), "target": "\n".join(chinese or [])})
    english_units = _constrained(ctx, source=True)
    _, chinese_units, _ = _constrained_safe(ctx)
    for key, text in english_units.items():
        if key == "postcard:Return":
            continue
        result.append({"id": key.replace(":", "-"), "source": text, "target": chinese_units.get(key, "")})
    try:
        sheet = _script_sheet(ctx)
        english_sheet = _script_sheet(ctx, source=True)
        for row, ident in _script_rows(ctx).items():
            for column in ("B", "D"):
                text = _value(english_sheet, f"{column}{row}")
                if text and not (column == "D" and ident == SUPERVISOR_ID):
                    result.append({"id": f"script-{ident}-{column}", "source": text, "target": _value(sheet, f"{column}{row}")})
    except Unreadable:
        pass
    return result
