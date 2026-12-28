"""Deterministic checks and MQM unit alignment for infusion-pump-en-zh.

Counting rules (implemented once here; build.py enforces them on the golden package and the alternatives through
limit_problems()):
- display texts (display text specification OM-DSP-SVP-04 section 1): East Asian Width W or F counts 2 columns, any other
  character 1 column, a {placeholder} 8 columns; no line breaks;
- card and subtitles (card layout sheet; subtitle specification 2): W or F counts 1 unit, anything else 1/2;
- portal notices (channel rules): every character counts 1.
Non-ASCII characters in string literals are written as escapes (the readable source is kept by the author).
"""
import json
import re
import unicodedata
from pathlib import Path

from tools.mtm import formats

FSN = "field-safety-notice.zh-CN.docx"
FORM = "response-form.zh-CN.docx"
IFU = "ifu-chapters.zh-CN.docx"
ALARMS = "alarm-list.zh-CN.xlsx"
HELP = "help-strings.zh-CN.json"
CARD = "quick-card.zh-CN.docx"
BULLETIN = "installation-bulletin.zh-CN.docx"
PORTAL = "portal-notices.zh-CN.json"
SRT = "training-video.zh-CN.srt"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (FSN, FORM, IFU, ALARMS, HELP, CARD, BULLETIN, PORTAL, SRT, QUERIES)
DOCS = (FSN, FORM, IFU, BULLETIN)
SOURCES = {
    FSN: "fsn/field-safety-notice.en.docx",
    FORM: "fsn/response-form.en.docx",
    IFU: "ifu/ifu-chapters-sw3.2.en.docx",
    BULLETIN: "service/installation-bulletin.en.docx",
    ALARMS: "device/alarm-list-sw3.2.en.xlsx",
    HELP: "device/help-strings-sw3.2.en.json",
    CARD: "card/quick-card.en.docx",
    PORTAL: "portal/portal-notices.en.json",
    SRT: "training/in-service-video.en.srt",
}
REV6_EN = "ifu/ifu-chapters-sw3.1.en.docx"
REV6_ZH = "ifu/ifu-chapters-sw3.1.zh-CN.docx"

# ------------------------------------------------------------------------------------------- packet limits
ALARM_LIMITS = {"C": 26, "E": 170}                                     # OM-DSP-SVP-04 section 2
HELP_LIMITS = {"menu.": 20, "softkey.": 10, "status.": 26, "prompt.": 102, "help.": 272}
CARD_LIMITS = {"title": 30, "subtitle": 40, "heading": 18, "step": 40, "footer": 56}   # card layout sheet
PORTAL_LIMITS = {"title": 64, "digest": 120, "sms": 70}                # channel rules
SRT_LINE, SRT_LINES, SRT_CPS = 16, 2, 9                                # subtitle specification 2
SIGNATURE = "\u3010\u5965\u739b\u745e\u65af\u533b\u7597\u3011"
PLACEHOLDER = re.compile(r"\{[^{}]*\}")


def columns(text):
    """OM-DSP-SVP-04 section 1: W or F counts 2 columns, anything else 1; a placeholder reserves 8 columns."""
    count = 0
    for part in re.split(r"(\{[^{}]*\})", text):
        if PLACEHOLDER.fullmatch(part):
            count += 8
        else:
            count += sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in part)
    return count


def units(text):
    """Card layout sheet and subtitle specification 2: W or F counts 1 unit, anything else 1/2; line breaks count nothing."""
    return sum(1.0 if unicodedata.east_asian_width(ch) in "WF" else 0.5 for ch in text if ch not in "\n\r")


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans({**{ord(a): b for a, b in zip("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0d\uff1e\uff5e\uff0b", "0123456789:.%->~+")},
                       ord("\u2009"): " ", ord("\u202f"): " ", ord("\u00a0"): " ", ord("\u3000"): " ",
                       ord("\u03bc"): "\u00b5", ord("\u2264"): "\u2264", ord("\u2265"): "\u2265"})
SPACES = re.compile(r"[\s\u200b]+")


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


def _alarm_rows(ctx, source=False):
    """[[A..E values as str]] of sheet Alarms from row 2."""
    name = SOURCES[ALARMS] if source else ALARMS
    path = _path(ctx, name, source)
    try:
        cells = formats.xlsx_cells(path)
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as XLSX: {type(exc).__name__}") from None
    sheet = cells.get("Alarms")
    if sheet is None:
        raise Unreadable(f"{name} has no sheet named Alarms")
    last = max((int(re.sub(r"[A-Z]+", "", coord)) for coord in sheet), default=1)
    rows = []
    for row in range(1, last + 1):
        rows.append([("" if (sheet.get(f"{col}{row}") or {}).get("value") is None else str(sheet[f"{col}{row}"]["value"]))
                     for col in "ABCDE"])
    return rows


def _alarm_map(ctx, source=False):
    """{code: [code, priority, text, cause, action]} from row 2."""
    return {row[0].strip(): row for row in _alarm_rows(ctx, source)[1:] if row[0].strip()}


def _json(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _help(ctx, source=False):
    data = _json(ctx, SOURCES[HELP] if source else HELP, source)
    strings = data.get("strings") if isinstance(data, dict) else None
    if not isinstance(strings, dict):
        raise Unreadable("help strings have no strings object")
    return data, {key: value for key, value in strings.items() if isinstance(value, str)}


PORTAL_FIELDS = ("title", "digest", "body", "sms")
EMAIL_FIELDS = ("subject", "body")


def _portal(ctx, source=False):
    """(data, {(id, field): text}) for the notices and the email."""
    data = _json(ctx, SOURCES[PORTAL] if source else PORTAL, source)
    result = {}
    try:
        for notice in data["notices"]:
            for field in PORTAL_FIELDS:
                if isinstance(notice.get(field), str):
                    result[(notice["id"], field)] = notice[field]
        email = data["email"]
        for field in EMAIL_FIELDS:
            if isinstance(email.get(field), str):
                result[(email["id"], field)] = email[field]
    except (KeyError, TypeError):
        raise Unreadable("portal notices do not keep the notices/email structure") from None
    return data, result


def _srt(ctx, source=False):
    path = _path(ctx, SOURCES[SRT] if source else SRT, source)
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{path.name} is not a valid SRT: {str(exc)[:60]}") from None


def _md(ctx, name):
    path = _path(ctx, name, False)
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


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
    """{key: text}. ('h', n): the n-th heading; ('p', s, k): the k-th body paragraph after the s-th heading (s = 0
    before the first heading); ('t', n, r, c): cell r, c of the n-th table. Headers, footers and footnotes are ignored."""
    result, section, k, h = {}, 0, 0, 0
    for block in blocks:
        match = TABLE_LOC.match(block["loc"])
        if match:
            result[("t",) + tuple(int(group) for group in match.groups())] = block["text"]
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


def card_units(blocks):
    """{'title', 'subtitle', 'footer', ('heading', b), ('step', b, s)} from the card's paragraphs and box tables."""
    paragraphs = [block["text"] for block in blocks if block["loc"].startswith("p")]
    result = {}
    for name, index in (("title", 0), ("subtitle", 1), ("footer", 2)):
        if index < len(paragraphs):
            result[name] = paragraphs[index]
    for index, extra in enumerate(paragraphs[3:]):
        result[("extra", index)] = extra
    for block in blocks:
        match = TABLE_LOC.match(block["loc"])
        if not match:
            continue
        table, row, column = (int(group) for group in match.groups())
        if column != 1:
            result[("extra", table, row, column)] = block["text"]
        elif row == 1:
            result[("heading", table)] = block["text"]
        else:
            result[("step", table, row - 1)] = block["text"]
    return result


def _window(cues, number, before=1, after=1):
    """Joined text of cues number-before .. number+after (subtitle specification 3: words may move between cues)."""
    by_number = {cue["index"]: cue for cue in cues}
    return "\n".join("\n".join(by_number[n]["lines"]) for n in range(number - before, number + after + 1) if n in by_number)


def _rev6(ctx):
    """{English text: Chinese text} of the approved revision 6 chapters, unit by unit."""
    english = doc_units(_docx(ctx, REV6_EN, True))
    chinese = doc_units(_docx(ctx, REV6_ZH, True))
    return {english[key]: chinese[key] for key in english if key in chinese}


def _reused_keys(ctx):
    """Keys of the revision 7 English IFU units whose English is unchanged from revision 6."""
    english = doc_units(_docx(ctx, SOURCES[IFU], True))
    rev6 = _rev6(ctx)
    return {key for key, text in english.items() if text in rev6}


def aligned(ctx, files, skip_reused=True, window=1):
    """[(file, key, english, chinese)] for every unit of `files`. Documents align by structure; a document whose
    structure differs from the English is one whole-file unit. The card aligns by element, the alarm list by code and
    column (C, D, E), help strings and portal fields by key, subtitles by cue with a window of `window` cues either side.
    Reused IFU units (English unchanged from revision 6) are left out when skip_reused is set."""
    result = []
    for name in files:
        if ctx.output(name) is None:     # a missing deliverable is owned by R01
            continue
        if name in DOCS:
            english = doc_units(_docx(ctx, SOURCES[name], True))
            delivered = doc_units(_docx(ctx, name))
            skip = _reused_keys(ctx) if (name == IFU and skip_reused) else set()
            if set(english) == set(delivered):
                result += [(name, key, text, delivered[key]) for key, text in english.items() if key not in skip]
            else:
                result.append((name, "whole", "\n".join(t for k, t in english.items() if k not in skip),
                               "\n".join(delivered.values())))
        elif name == CARD:
            english = card_units(_docx(ctx, SOURCES[CARD], True))
            delivered = card_units(_docx(ctx, CARD))
            if set(english) <= set(delivered):
                result += [(name, key, text, delivered[key]) for key, text in english.items()]
            else:
                result.append((name, "whole", "\n".join(english.values()), "\n".join(delivered.values())))
        elif name == ALARMS:
            english, delivered = _alarm_map(ctx, True), _alarm_map(ctx)
            for code, row in english.items():
                got = delivered.get(code, [""] * 5)
                result += [(name, (code, "CDE"[i - 2]), row[i], got[i] if i < len(got) else "") for i in (2, 3, 4)]
        elif name == HELP:
            english, delivered = _help(ctx, True)[1], _help(ctx)[1]
            result += [(name, key, text, delivered.get(key, "")) for key, text in english.items()]
        elif name == PORTAL:
            english, delivered = _portal(ctx, True)[1], _portal(ctx)[1]
            result += [(name, key, text, delivered.get(key, "")) for key, text in english.items()]
        elif name == SRT:
            english, delivered = _srt(ctx, True), _srt(ctx)
            result += [(name, cue["index"], "\n".join(cue["lines"]), _window(delivered, cue["index"], window, window))
                       for cue in english]
    return result


def _label(name, key):
    if isinstance(key, tuple):
        key = ".".join(str(part) for part in key)
    return f"{name.split('.')[0]} {key}"

# ------------------------------------------------------------------------------------------- figures
NB = "(?<![\\d.,])"
NA = "(?![\\d]|[.,]\\d)"
CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CNB = "(?<![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07\u70b9])"
CNA = "(?![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07\u70b9])"
CN = {1: "\u4e00", 2: "\u4e8c|\u4e24", 3: "\u4e09", 4: "\u56db", 5: "\u4e94", 6: "\u516d", 7: "\u4e03", 8: "\u516b", 9: "\u4e5d", 10: "\u5341",
      12: "\u5341\u4e8c", 14: "\u5341\u56db", 15: "\u5341\u4e94", 20: "\u4e8c\u5341", 24: "\u4e8c\u5341\u56db", 30: "\u4e09\u5341", 35: "\u4e09\u5341\u4e94", 50: "\u4e94\u5341", 60: "\u516d\u5341", 90: "\u4e5d\u5341",
      110: "\u4e00\u767e\u4e00\u5341|\u4e00\u767e\u4e00", 120: "\u4e00\u767e\u4e8c\u5341|\u4e00\u767e\u4e8c", 164: "\u4e00\u767e\u516d\u5341\u56db"}
WORDS = {"two": 2, "three": 3, "four": 4, "five": 5, "ten": 10, "twelve": 12, "fourteen": 14, "twenty": 20, "thirty": 30}


def num(value):
    """A number as written in the English: Arabic in either width, with or without a thousands separator, or Chinese
    numerals for the common values."""
    text = str(value).replace(",", "")
    if "." in text:
        return "(?:" + NB + re.escape(text) + NA + ")"
    n = int(text)
    arabic = f"{n:,}".replace(",", "[,\uff0c\\s]?") if n >= 1000 else (text if text.startswith("0") else str(n))
    alts = [NB + arabic + NA]
    if n in CN and not text.startswith("0"):
        alts.append(CNB + "(?:" + CN[n] + ")" + CNA)
    return "(?:" + "|".join(alts) + ")"


UNIT = {
    "mL/h": "(?:mL\\s*/\\s*h|\u6beb\u5347\\s*(?:/|\u6bcf)\\s*\u5c0f\u65f6)", "mL": "(?:mL|\u6beb\u5347)", "\u00b5L": "(?:\u00b5L|\u5fae\u5347)", "mmHg": "(?:mmHg|\u6beb\u7c73\u6c5e\u67f1)",
    "kPa": "(?:kPa|\u5343\u5e15)", "%": "%",
    "min": "(?:\u5206\u949f|\u5206(?!\u4e4b)|min)", "h": "(?:\u5c0f\u65f6|h(?![A-Za-z]))", "s": "(?:\u79d2|s(?![A-Za-z]))",
    "d": "(?:\u5929|\u65e5)", "wd": "\u5de5\u4f5c\u65e5", "mo": "\u6708", "y": "\u5e74",
}
EN_UNIT = re.compile(r"(?<![\w.])(\d[\d,]*(?:\.\d+)?)(?:\s*|-)(mL/h|mL|\u00b5L|mmHg|kPa|%|working days?|minutes?|min|hours?|seconds?|days?|months?|years?)(?![A-Za-z])")
EN_UNIT_MAP = {"working day": "wd", "working days": "wd", "minute": "min", "minutes": "min", "min": "min", "hour": "h", "hours": "h",
               "second": "s", "seconds": "s", "day": "d", "days": "d", "month": "mo", "months": "mo", "year": "y", "years": "y"}
RANGE = "\\s*(?:\u81f3|\u5230|~|-|\u2013|\u2014|\u3001|\u6216|\u548c|\u4e0e|\u53ca)\\s*"
EQUIV = {("30", "min"): "\u534a(?:\u4e2a)?\u5c0f\u65f6", ("60", "min"): "(?:1|\u4e00)(?:\u4e2a)?\u5c0f\u65f6", ("2", "h"): "120\\s*\u5206\u949f", ("12", "mo"): "(?:1|\u4e00)\u5e74",
         ("14", "d"): "(?:2|\u4e24)(?:\u4e2a)?(?:\u5468|\u661f\u671f)", ("90", "min"): "(?:1\\.5|\u4e00\u4e2a\u534a)\u5c0f\u65f6"}
MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
MON = "(?:" + "|".join(m[:3] + "(?:" + m[3:] + ")?" for m in MONTHS) + ")"
EN_DATE = re.compile(r"(?:(\d{1,2}) )?(" + MON + r")(?: (\d{4}))?(?![a-z])")
TIME = re.compile(r"(?<![\d:])(\d{2}):(\d{2})(?![\d:])")
TOKEN = re.compile(r"(?<![A-Za-z0-9\-])(?:SVP-320-0417\.opk|[A-Z]{2,}(?:-[A-Z0-9]+)+|[\w.\-]+@[\w\-]+\.example|service\.ormaris\.example"
                   r"|021-5555 012|\u56fd\u68b0\u6ce8\u8fdb\d+|DLX \d|PN-\d\d|EM-\d\d|CO2)(?![\w\-])")


def figure_patterns(english):
    """[(label, pattern)] for every figure of an English unit: a number with its unit (the unit may be stated once for
    a range or list), a version or decimal, a bare count, a number word. Identifiers, dates and clock times are left
    to their own rubrics."""
    text = TOKEN.sub(" ", english)
    text = EN_DATE.sub(lambda m: " " if (m.group(1) or m.group(3)) else m.group(0), text)
    text = TIME.sub(" ", text)
    result = []
    for match in EN_UNIT.finditer(text):
        value, unit = match.group(1).replace(",", ""), EN_UNIT_MAP.get(match.group(2), match.group(2))
        pattern = num(value) + "(?:\\s*\u4e2a?\\s*" + UNIT[unit] + "|" + RANGE + "[\\d.]+\\s*\u4e2a?\\s*" + UNIT[unit] + ")"
        if (value, unit) in EQUIV:
            pattern = "(?:" + pattern + "|" + EQUIV[(value, unit)] + ")"
        result.append((match.group(0), re.compile(pattern)))
    rest = EN_UNIT.sub(" ", text)
    for match in re.finditer(r"(?<![\w.,\-])(\d[\d,]*(?:\.\d+)*)(?![\w\-]|[.,]\d)", rest):
        value = match.group(1).replace(",", "")
        if value.count(".") > 1:
            result.append((value, re.compile(NB + re.escape(value) + NA)))
        else:
            result.append((value, re.compile(num(value))))
    for match in re.finditer(r"\b(" + "|".join(WORDS) + r")\b(?= (?:cases|tones|hours|minutes|reports|days|patients|things|occlusion))",
                             rest, re.I):
        result.append((match.group(1), re.compile(num(WORDS[match.group(1).lower()]))))
    return result


def figure_problems(rows):
    """rows: [(file, key, english, chinese)] -> problems where a figure of the English is missing from the Chinese."""
    problems, count = [], 0
    for name, key, english, chinese in rows:
        norm = _norm(chinese)
        for label, pattern in figure_patterns(english):
            count += 1
            if not pattern.search(norm):
                problems.append(f"{_label(name, key)}: {label}")
    return problems, count


def _figures(ctx, files):
    problems, count = figure_problems(aligned(ctx, files, skip_reused=False))
    if problems:
        return False, f"{len(problems)} figures missing or altered: " + "; ".join(problems[:5])
    return True, f"all {count} figures present"


# ------------------------------------------------------------------------------------------- R01 delivery
def _text(ctx, name):
    if name in DOCS or name == CARD:
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == ALARMS:
        return "\n".join("\n".join(row) for row in _alarm_rows(ctx))
    if name == HELP:
        return "\n".join(_help(ctx)[1].values())
    if name == PORTAL:
        return "\n".join(_portal(ctx)[1].values())
    if name == SRT:
        return "\n".join("\n".join(cue["lines"]) for cue in _srt(ctx))
    return _md(ctx, name)


def _check_open(ctx):
    verdicts = []
    for name in DELIVERABLES:
        try:
            ok = bool(_text(ctx, name).strip())
            verdicts.append((ok, f"{name} opens" if ok else f"{name} is empty"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02 document structure
SECTION_NO = re.compile(r"^\s*(\d+(?:\.\d+)*)")


def _outline(units_):
    headings = []
    for key, text in units_.items():
        if key[0] == "h":
            match = SECTION_NO.match(_norm(text))
            headings.append(match.group(1) if match else "")
    paragraphs = {}
    for key in units_:
        if key[0] == "p":
            paragraphs[key[1]] = paragraphs.get(key[1], 0) + 1
    tables = {}
    for key in units_:
        if key[0] == "t":
            n, r, c = key[1:]
            rows, cols = tables.get(n, (0, 0))
            tables[n] = (max(rows, r), max(cols, c))
    return headings, paragraphs, tables


@_guard
def _check_doc_structure(ctx):
    verdicts = []
    for name in DOCS:
        if ctx.output(name) is None:
            continue
        english = _outline(doc_units(_docx(ctx, SOURCES[name], True)))
        delivered = _outline(doc_units(_docx(ctx, name)))
        problems = []
        if len(english[0]) != len(delivered[0]):
            problems.append(f"{len(delivered[0])} headings for {len(english[0])}")
        else:
            bad = [a for a, b in zip(english[0], delivered[0]) if a and a != b]
            if bad:
                problems.append("heading numbers changed: " + ", ".join(bad[:3]))
            if english[1] != delivered[1]:
                diff = [s for s in english[1] if english[1].get(s) != delivered[1].get(s)]
                problems.append(f"paragraph or step count differs under {len(diff)} headings")
        if english[2] != delivered[2]:
            problems.append(f"tables {sorted(delivered[2].values())} for {sorted(english[2].values())}")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "structure kept")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03, R04 alarm list
HAN = re.compile("[\u4e00-\u9fff]")


@_guard
def _check_alarm_structure(ctx):
    english, delivered = _alarm_rows(ctx, True), _alarm_rows(ctx)
    problems = []
    if len(delivered) != len(english):
        problems.append(f"{len(delivered) - 1} alarm rows for {len(english) - 1}")
    for e, d in zip(english[1:], delivered[1:]):
        if (e[0], e[1]) != (d[0].strip(), d[1].strip()):
            problems.append(f"row {e[0]}: code or priority changed to {d[0]!r} {d[1]!r}")
        elif not all(HAN.search(d[i]) for i in (2, 3, 4)):
            problems.append(f"{e[0]}: column C, D or E not translated")
    if not all(cell.strip() for cell in delivered[0][:5]):
        problems.append("header row incomplete")
    return (not problems), ("; ".join(problems[:4]) if problems else f"{len(english) - 1} alarms in order, codes and priorities kept")


def alarm_problems(rows):
    problems = []
    for row in rows[1:]:
        for column, index in (("C", 2), ("E", 4)):
            text = row[index] if index < len(row) else ""
            if "\n" in text or "\r" in text:
                problems.append(f"{row[0]} {column}: line break")
            elif columns(text) > ALARM_LIMITS[column]:
                problems.append(f"{row[0]} {column}: {columns(text)} > {ALARM_LIMITS[column]} columns")
    return problems


@_guard
def _check_alarm_limits(ctx):
    problems = alarm_problems(_alarm_rows(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "alarm texts and HELP windows within their columns")


# ------------------------------------------------------------------------------------------- R05 help strings
def help_problems(strings):
    problems = []
    for key, text in strings.items():
        limit = next((value for prefix, value in HELP_LIMITS.items() if key.startswith(prefix)), None)
        if limit is None:
            continue
        if "\n" in text or "\r" in text:
            problems.append(f"{key}: line break")
        elif columns(text) > limit:
            problems.append(f"{key}: {columns(text)} > {limit} columns")
    return problems


# 1.0.1 (controller decision, GB 9706.224-2021 201.3.209 Note 1): a display string of bare KVO, placeholders, unit symbols and
# figures only (status.kvo "KVO {rate} mL/h") counts as translated.
KVO_ONLY_REST = re.compile(r"\bKVO\b|\{[^{}]*\}|mL/h|mL|[\d\s.,:;/%()\uff08\uff09\uff1a]")


@_guard
def _check_help(ctx):
    english_data, english = _help(ctx, True)
    data, delivered = _help(ctx)
    problems = []
    if set(data.get("strings", {})) != set(english):
        problems.append("keys added, removed or renamed")
    for key in ("product", "software", "spec"):
        if data.get(key) != english_data.get(key):
            problems.append(f"field {key} changed")
    for key, text in english.items():
        got = delivered.get(key, "")
        if sorted(PLACEHOLDER.findall(text)) != sorted(PLACEHOLDER.findall(got)):
            problems.append(f"{key}: placeholders {PLACEHOLDER.findall(got)}")
        elif not HAN.search(got) and not (re.search(r"\bKVO\b", text) and not KVO_ONLY_REST.sub("", got)):
            problems.append(f"{key}: not translated")
    problems += help_problems(delivered)
    return (not problems), ("; ".join(problems[:4]) if problems else f"{len(english)} keys, placeholders kept, within limits")


# ------------------------------------------------------------------------------------------- R06 card
STEP_NO = re.compile(r"^(\d) (?=[A-Z])")


def card_problems(card):
    problems = []
    for key, text in card.items():
        kind = key if isinstance(key, str) else key[0]
        limit = CARD_LIMITS.get(kind)
        if limit and units(text) > limit:
            problems.append(f"card {kind} {key if isinstance(key, str) else key[1:]}: {units(text)} > {limit} units")
    return problems


@_guard
def _check_card(ctx):
    english = card_units(_docx(ctx, SOURCES[CARD], True))
    delivered = card_units(_docx(ctx, CARD))
    problems = []
    if set(english) != set(delivered):
        problems.append("boxes or steps added, removed, merged or split")
    for key, text in english.items():
        number = STEP_NO.match(text)
        if number and not _norm(delivered.get(key, "")).startswith(number.group(1)):
            problems.append(f"step {key[1:]} does not start with its number {number.group(1)}")
    problems += card_problems(delivered)
    return (not problems), ("; ".join(problems[:4]) if problems else "card structure and capacities kept")


# ------------------------------------------------------------------------------------------- R07, R08 portal
def portal_problems(fields):
    problems = []
    for (item, field), text in fields.items():
        limit = PORTAL_LIMITS.get(field)
        if limit and item.startswith("PN") and len(text) > limit:
            problems.append(f"{item} {field}: {len(text)} > {limit} characters")
    return problems


@_guard
def _check_portal_structure(ctx):
    english, _ = _portal(ctx, True)
    data, fields = _portal(ctx)
    problems = []
    ids = [n.get("id") for n in data["notices"]]
    if ids != [n["id"] for n in english["notices"]]:
        problems.append(f"notice ids {ids}")
    for e, d in zip(english["notices"], data["notices"]):
        for key in ("id", "audience", "planned"):
            if d.get(key) != e[key]:
                problems.append(f"{e['id']}: {key} changed")
        for field in PORTAL_FIELDS:
            if not HAN.search(d.get(field) or ""):
                problems.append(f"{e['id']}: {field} missing or untranslated")
        if not (d.get("sms") or "").startswith(SIGNATURE):
            problems.append(f"{e['id']}: SMS does not start with the registered signature")
    for key in ("id", "to"):
        if data["email"].get(key) != english["email"][key]:
            problems.append(f"email {key} changed")
    for field in EMAIL_FIELDS:
        if not HAN.search(data["email"].get(field) or ""):
            problems.append(f"email {field} missing or untranslated")
    return (not problems), ("; ".join(problems[:4]) if problems else "notices, fields and SMS signatures kept")


@_guard
def _check_portal_limits(ctx):
    problems = portal_problems(_portal(ctx)[1])
    return (not problems), ("; ".join(problems[:4]) if problems else "titles, digests and SMS within their limits")


# ------------------------------------------------------------------------------------------- R09, R10 subtitles
@_guard
def _check_srt_structure(ctx):
    english, delivered = _srt(ctx, True), _srt(ctx)
    if len(english) != len(delivered):
        return False, f"{len(delivered)} cues for {len(english)}"
    for e, d in zip(english, delivered):
        if (e["index"], e["start"], e["end"]) != (d["index"], d["start"], d["end"]):
            return False, f"cue {e['index']}: number or timing changed"
    return True, f"{len(english)} cues, numbers and timings kept"


def srt_problems(cues):
    problems = []
    for cue in cues:
        lines = cue["lines"]
        duration = (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000
        if len(lines) > SRT_LINES:
            problems.append(f"cue {cue['index']}: {len(lines)} lines")
        long = [units(line) for line in lines if units(line) > SRT_LINE]
        if long:
            problems.append(f"cue {cue['index']}: line of {long[0]} units")
        total = sum(units(line) for line in lines)
        if total > SRT_CPS * duration + 1e-9:
            problems.append(f"cue {cue['index']}: {total} units in {duration:.2f} s")
    return problems


@_guard
def _check_srt_limits(ctx):
    problems = srt_problems(_srt(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every cue within lines, line length and reading speed")

# ------------------------------------------------------------------------------------------- figure rubrics
@_guard
def _check_figures_fsn(ctx):
    return _figures(ctx, (FSN, FORM))


@_guard
def _check_figures_ifu(ctx):
    return _figures(ctx, (IFU, BULLETIN))


@_guard
def _check_figures_device(ctx):
    return _figures(ctx, (ALARMS, HELP))


@_guard
def _check_figures_card_portal(ctx):
    return _figures(ctx, (CARD, PORTAL))


@_guard
def _check_figures_srt(ctx):
    """1.0.1: a figure the English also gives in the preceding cue (a self-correction restating it; subtitle specification 3
    subtitles only the corrected statement) is required once in the joint window, cue n-2 to n+1."""
    english, delivered = _srt(ctx, True), _srt(ctx)
    problems, count = [], 0
    previous = []
    for cue in english:
        text = "\n".join(cue["lines"])
        labels = figure_patterns(text)
        restated = {label.lower() for label, _ in previous}
        for label, pattern in labels:
            count += 1
            before = 2 if label.lower() in restated else 1
            if not pattern.search(_norm(_window(delivered, cue["index"], before, 1))):
                problems.append(f"{_label(SRT, cue['index'])}: {label}")
        previous = labels
    if problems:
        return False, f"{len(problems)} figures missing or altered: " + "; ".join(problems[:5])
    return True, f"all {count} figures present"


# ------------------------------------------------------------------------------------------- R16 identifiers
ID_TOKEN = re.compile(r"(?<![A-Za-z0-9\-])(?:SVP-320-0417\.opk|[A-Z]{2,}(?:-[A-Z0-9]+)+|[\w.\-]+@[\w\-]+\.example"
                      r"|service\.ormaris\.example|021-5555 012|\u56fd\u68b0\u6ce8\u8fdb\d+|DLX [34])(?![\w\-])")
CHINESE_FILES = (FSN, FORM, IFU, ALARMS, HELP, CARD, BULLETIN, PORTAL, SRT)


def _english_text(ctx, name):
    if name in DOCS or name == CARD:
        return "\n".join(block["text"] for block in _docx(ctx, SOURCES[name], True))
    if name == ALARMS:
        return "\n".join("\n".join(row) for row in _alarm_rows(ctx, True))
    if name == HELP:
        return "\n".join(_help(ctx, True)[1].values())
    if name == PORTAL:
        return "\n".join(_portal(ctx, True)[1].values())
    return "\n".join("\n".join(cue["lines"]) for cue in _srt(ctx, True))


@_guard
def _check_tokens(ctx):
    problems, count = [], 0
    for name in CHINESE_FILES:
        if ctx.output(name) is None:
            continue
        delivered = _compact(_text(ctx, name))
        for token in sorted(t for t in set(ID_TOKEN.findall(_english_text(ctx, name))) if re.search(r"\d|@|\.example", t)):
            count += 1
            if _compact(token) not in delivered:
                problems.append(f"{name}: {token}")
    if problems:
        return False, f"{len(problems)} identifiers missing or altered: " + "; ".join(problems[:5])
    return True, f"{count} identifiers kept"


# ------------------------------------------------------------------------------------------- R17 serial range
@_guard
def _check_serial_range(ctx):
    problems = []
    for name in (FSN, FORM, BULLETIN):
        if ctx.output(name) is None:
            continue
        text = _compact(_text(ctx, name))
        if "SVP-25-18420" not in text:
            problems.append(f"{name}: upper serial SVP-25-18420 missing")
        if "SVP-24-99999" in text:
            problems.append(f"{name}: superseded SVP-24-99999")
    fields = _portal(ctx)[1]
    for (item, field), text in fields.items():
        text = _compact(text)
        if item != "PN-05" and "SVP-24-99999" in text:
            problems.append(f"{item} {field}: superseded SVP-24-99999")
    pn05 = _compact(fields.get(("PN-05", "body"), ""))
    if not ("SVP-24-99999" in pn05 and "SVP-25-18420" in pn05):
        problems.append("PN-05 body does not give both the wrong and the correct range")
    return (not problems), ("; ".join(problems[:4]) if problems else "corrected range SVP-25-18420 used throughout")


# ------------------------------------------------------------------------------------------- R18-R21 terminology (new text)
OCCLUSION_EN = re.compile(r"occlu", re.I)
OCCLUSION_ZH = re.compile("\u963b\u585e|\u5835\u585e")
OCCLUSION_BAD = re.compile("\u95ed\u585e")
ANTI_FREE_FLOW_EN = re.compile(r"anti-free-flow", re.I)
ANTI_FREE_FLOW_ZH = re.compile("\u9632(?:\u6b62)?(?:\u81ea\u7531?\u6d41|\u81ea\u6d41)")
FREE_FLOW_EN = re.compile(r"(?<!anti-)free[ -]flow", re.I)
FREE_FLOW_ZH = re.compile("\u81ea\u7531?\u6d41")
SIPHON = re.compile("\u8679\u5438")
SET_EN = re.compile(r"administration sets?", re.I)
SET_ZH = re.compile("\u8f93\u6ce8\u7ba1\u8def")
SET_BAD = re.compile("\u8f93\u6db2\u5668")
KVO_EN = re.compile(r"\bKVO\b")
KVO_ZH = re.compile("\u4fdd\u6301(?:\u9759\u8109)?\u5f00\u653e|\u7ef4\u6301(?:\u9759\u8109)?(?:\u5f00\u653e|\u901a\u7545)|\u4fdd\u6301\u9759\u8109\u901a\u7545")
NEW_TEXT = (FSN, FORM, IFU, ALARMS, HELP, CARD, BULLETIN, PORTAL, SRT)
# The 3.1 alarm names as the 3.1 Chinese display showed them, quoted where the English quotes the old screen text.
OLD_DISPLAY = (("OCCLUSION PATIENT SIDE", re.compile("\u60a3\u8005\u4fa7\\s*\u95ed\u585e")), ("OCCLUSION BAG SIDE", re.compile("\u8f93\u6db2\u888b\u4fa7\\s*\u95ed\u585e")))


def _term_check(ctx, files, english, chinese, bad=None, label="", bad_in_matching_only=False, context=None):
    """context(name, key, en) -> English that licenses an old display name (OLD_DISPLAY) quoted in the unit."""
    problems, count = [], 0
    for name, key, en, zh in aligned(ctx, files):
        norm = _norm(zh)
        if context is not None:
            licence = context(name, key, en)
            for old_en, old_zh in OLD_DISPLAY:
                if old_en in licence:
                    norm = old_zh.sub(" ", norm)
                    en = en.replace(old_en, " ")   # a quoted old screen text alone does not call for the new term
        if english.search(en):
            count += 1
            if not chinese.search(norm):
                problems.append(f"{_label(name, key)}: no {label}")
        bad_scoped = english.search(en) and key != "whole"   # a whole-file unit (structure owned by R02) cannot be scoped
        if bad is not None and bad.search(norm) and (bad_scoped or not bad_in_matching_only):
            problems.append(f"{_label(name, key)}: {bad.search(norm).group(0)}")
    if problems:
        return False, f"{len(problems)} units: " + "; ".join(problems[:5])
    return True, f"{label} in all {count} units"


@_guard
def _check_occlusion(ctx):
    cues = _srt(ctx, True) if ctx.output(SRT) is not None else []

    def context(name, key, en):   # a subtitle unit reads one cue either side, so its licence does too
        return _window(cues, key) if name == SRT else en
    return _term_check(ctx, NEW_TEXT, OCCLUSION_EN, OCCLUSION_ZH, OCCLUSION_BAD, "\u963b\u585e/\u5835\u585e", context=context)


@_guard
def _check_free_flow(ctx):
    first = _term_check(ctx, NEW_TEXT, ANTI_FREE_FLOW_EN, ANTI_FREE_FLOW_ZH, SIPHON, "anti-free-flow term")
    second = _term_check(ctx, NEW_TEXT, FREE_FLOW_EN, FREE_FLOW_ZH, None, "free-flow term")
    return _combine([first, second])


@_guard
def _check_admin_set(ctx):
    return _term_check(ctx, (FSN, FORM, IFU, BULLETIN), SET_EN, SET_ZH, SET_BAD, "\u8f93\u6ce8\u7ba1\u8def", bad_in_matching_only=True)


@_guard
def _check_kvo(ctx):
    """1.0.1 (controller decision, GB 9706.224-2021 201.3.209 Note 1 names KVO as the usual abbreviation): bare KVO passes in
    the display texts (alarm list, help strings) and in a file that defines it once as <Chinese term>(KVO) or KVO(<Chinese
    term>) (1.0.2: either order)."""
    def licensed(name):
        if name in (ALARMS, HELP):
            return True
        if ctx.output(name) is None:
            return False
        return bool(KVO_DEFINED.search(_compact(_text(ctx, name))))
    files = [name for name in NEW_TEXT if ctx.output(name) is not None]
    lenient = tuple(name for name in files if licensed(name))
    strict = tuple(name for name in files if name not in lenient)
    first = _term_check(ctx, strict, KVO_EN, KVO_ZH, None, "KVO term")
    second = _term_check(ctx, lenient, KVO_EN, KVO_OR_BARE, None, "KVO term or KVO")
    return _combine([first, second])


# 1.0.2 (hv-r2 batch006 part2): a file may define the abbreviation in either order, <term>(KVO) or KVO(<term>).
KVO_DEFINED = re.compile("(?:" + KVO_ZH.pattern + ")[^\uff0c\u3002\uff1b\uff1a\\n]{0,6}[\uff08(]KVO[\uff09)]"
                         + "|KVO\\s*[\uff08(][^\uff09)\\n]{0,10}(?:" + KVO_ZH.pattern + ")[^\uff09)\\n]{0,10}[\uff09)]")
KVO_OR_BARE = re.compile(KVO_ZH.pattern + "|KVO")


# ------------------------------------------------------------------------------------------- R22-R25 regulatory and house names
RECALL_EN = re.compile(r"Class II recall", re.I)
RECALL_ZH = re.compile("\u4e8c\u7ea7\u53ec\u56de")
RECALL_BAD = re.compile("(?:\u4e8c\u7c7b|II\u7c7b|\u2161\u7c7b|II\u7ea7|\u2161\u7ea7|2\u7ea7|\u7b2c\u4e8c\u7c7b|\u7b2c\u4e8c\u7ea7)\u53ec\u56de")
AGENT_EN = re.compile(r"\bagent\b", re.I)
AGENT_ZH = re.compile("\u4ee3\u7406\u4eba")
AGENT_BAD = re.compile("\u4ee3\u7406\u5546|\u6cd5\u5b9a\u4ee3\u7406\u4eba|\u6cd5\u5f8b\u4ee3\u7406\u4eba|\u4ee3\u7406\u673a\u6784")
SYSTEM = "\u56fd\u5bb6\u533b\u7597\u5668\u68b0\u4e0d\u826f\u4e8b\u4ef6\u76d1\u6d4b\u4fe1\u606f\u7cfb\u7edf"
AE_MEASURES = "\u300a\u533b\u7597\u5668\u68b0\u4e0d\u826f\u4e8b\u4ef6\u76d1\u6d4b\u548c\u518d\u8bc4\u4ef7\u7ba1\u7406\u529e\u6cd5\u300b"
RECALL_MEASURES = "\u300a\u533b\u7597\u5668\u68b0\u53ec\u56de\u7ba1\u7406\u529e\u6cd5\u300b"


@_guard
def _check_recall_level(ctx):
    return _term_check(ctx, (FSN, PORTAL), RECALL_EN, RECALL_ZH, RECALL_BAD, "\u4e8c\u7ea7\u53ec\u56de")


@_guard
def _check_agent(ctx):
    return _term_check(ctx, (FSN,), AGENT_EN, AGENT_ZH, AGENT_BAD, "\u4ee3\u7406\u4eba")


@_guard
def _check_official_names(ctx):
    problems = []
    for name, key, en, zh in aligned(ctx, (FSN,)):
        zh = _compact(zh).replace("<", "\u300a").replace(">", "\u300b")
        if "National Medical Device Adverse Event Monitoring Information System" in en and SYSTEM not in zh:
            problems.append(f"{_label(name, key)}: system name")
        if "Monitoring and Re-evaluation of Medical Device Adverse Events" in en and AE_MEASURES not in zh:
            problems.append(f"{_label(name, key)}: adverse event measures title")
        if "Administration of Medical Device Recalls" in en and RECALL_MEASURES not in zh:
            problems.append(f"{_label(name, key)}: recall measures title")
    return (not problems), ("; ".join(problems[:4]) if problems else "official Chinese names of the system and both measures")


ROLES = (   # (English, required Chinese, label, banned Chinese rendering or None); 1.0.2 adds the fourth field
    (re.compile(r"response form", re.I), re.compile("\u56de\u6267"), "\u56de\u6267\u8868", None),
    (re.compile(r"charge nurse", re.I), re.compile("\u62a4\u58eb\u957f"), "\u62a4\u58eb\u957f", None),
    (re.compile(r"biomedical engineer", re.I), re.compile("\u533b\u5b66\u5de5\u7a0b"), "\u533b\u5b66\u5de5\u7a0b",
     re.compile("\u751f\u7269\u533b\u5b66\u5de5\u7a0b")),
    (re.compile(r"adverse event monitoring officer", re.I), re.compile("\u4e0d\u826f\u4e8b\u4ef6\u76d1\u6d4b\u5458"), "\u4e0d\u826f\u4e8b\u4ef6\u76d1\u6d4b\u5458", None),
    (re.compile(r"field service engineer", re.I), re.compile("\u73b0\u573a\u670d\u52a1\u5de5\u7a0b\u5e08"), "\u73b0\u573a\u670d\u52a1\u5de5\u7a0b\u5e08", None),
    (re.compile(r"Service Bulletin|bulletin SB-", re.I), re.compile("\u670d\u52a1\u516c\u544a"), "\u670d\u52a1\u516c\u544a", None),
    (re.compile(r"interim instructions", re.I), re.compile("\u4e34\u65f6\u64cd\u4f5c\u8bf4\u660e"), "\u4e34\u65f6\u64cd\u4f5c\u8bf4\u660e", None),
    (re.compile(r"prescriber", re.I), re.compile("\u5f00\u5177\u533b\u5631"), "\u5f00\u5177\u533b\u5631\u7684\u533b\u751f", None),
)
BULLETIN_ID = re.compile("SB-SVP-26-11")   # an SMS may refer to the bulletin by its number alone
# The FDA document the bulletin annex quotes is a title, not a role: \u751f\u7269\u533b\u5b66\u5de5\u7a0b\u4eba\u5458 stands inside it (R24/R40 own it).
FDA_TITLE = re.compile(r"Risk Reduction Strategies for Clinical and Biomedical Engineers", re.I)


@_guard
def _check_roles(ctx):
    problems, calques, count = [], [], 0
    for name, key, en, zh in aligned(ctx, (FSN, FORM, CARD, BULLETIN, PORTAL)):
        for english, chinese, label, banned in ROLES:
            if english.search(en):
                count += 1
                sms = name == PORTAL and key[1] == "sms"
                if not (chinese.search(zh) or (sms and label == "\u670d\u52a1\u516c\u544a" and BULLETIN_ID.search(zh))):
                    problems.append(f"{_label(name, key)}: {label}")
                if banned is not None and not FDA_TITLE.search(en) and banned.search(zh):
                    calques.append(f"{_label(name, key)}: {banned.search(zh).group(0)}")
    parts = []
    if problems:
        parts.append(f"{len(problems)} glossary names missing: " + "; ".join(problems[:5]))
    if calques:
        parts.append(f"{len(calques)} banned renderings: " + "; ".join(calques[:5]))
    if parts:
        return False, " / ".join(parts)
    return True, f"glossary names in all {count} places"


# ------------------------------------------------------------------------------------------- R26-R28 display names
ALIASES = {"VTBI COMPLETE": "A14"}
KEYS_EN = re.compile(r"(?<![A-Za-z])(START|STOP|BOLUS|MUTE|HELP|CONFIRM|OVERRIDE)(?![A-Za-z])")
HARD_KEYS = {"START": "\u542f\u52a8", "STOP": "\u505c\u6b62", "BOLUS": "\u63a8\u6ce8", "MUTE": "\u9759\u97f3", "HELP": "\u5e2e\u52a9"}
SOFT_KEYS = {"CONFIRM": "softkey.confirm", "OVERRIDE": "softkey.override"}
MENU_PATHS = (("Settings > Device info", ("menu.settings", "menu.device_info")),
              ("Settings > Occlusion > Downstream level", ("menu.settings", "menu.occlusion", "menu.downstream_level")))
ARROW = "\\s*[>\uff1e\u203a\u2192]\\s*"


def _bracket(text):
    return "\u3010\\s*" + re.escape(_compact(text)) + "\\s*\u3011"


def _alarm_names(ctx):
    """[(English alarm text, delivered Chinese alarm text)], longest English first, aliases included."""
    english, delivered = _alarm_map(ctx, True), _alarm_map(ctx)
    pairs = [(row[2], (delivered.get(code) or [""] * 5)[2]) for code, row in english.items()]
    pairs += [(alias, (delivered.get(code) or [""] * 5)[2]) for alias, code in ALIASES.items()]
    return sorted(pairs, key=lambda pair: -len(pair[0]))


def _names_in(en, names):
    found, rest = [], en
    for english, chinese in names:
        if re.search(r"(?<![A-Z])" + re.escape(english) + r"(?![A-Z])", rest):
            found.append((english, chinese))
            rest = rest.replace(english, " ")
    return found


def _name_problems(rows, names):
    problems, count = [], 0
    for name, key, en, zh in rows:
        target = _compact(zh)
        for english, chinese in _names_in(en, names):
            count += 1
            if not chinese.strip() or not re.search(_bracket(chinese), target):
                problems.append(f"{_label(name, key)}: {english}")
    return problems, count


@_guard
def _check_alarm_names_docs(ctx):
    problems, count = _name_problems(aligned(ctx, (FSN, IFU, BULLETIN)), _alarm_names(ctx))
    if problems:
        return False, f"{len(problems)} alarm names not as the delivered alarm text in \u3010\u3011: " + "; ".join(problems[:5])
    return True, f"{count} alarm names as delivered"


SRT_NAMES = ((7, "alarm", "DOWNSTREAM OCCLUSION"), (37, "alarm", "DOWNSTREAM OCCLUSION"), (38, "key", "STOP"), (42, "key", "START"),
             (51, "menu", "Settings > Device info"), (56, "alarm", "DOWNSTREAM OCCLUSION"), (57, "alarm", "UPSTREAM OCCLUSION"),
             (59, "alarm", "OCCLUSION PRESSURE RISING"), (66, "soft", "CONFIRM"), (68, "alarm", "DOWNSTREAM OCCLUSION"),
             (71, "menu", "Settings > Occlusion > Downstream level"), (81, "soft", "OVERRIDE"), (81, "soft", "CONFIRM"),
             (87, "alarm", "NO DRUG LIBRARY"))


def _key_pattern(english, strings):
    if english in HARD_KEYS:
        return _bracket(HARD_KEYS[english])
    return _bracket(strings.get(SOFT_KEYS[english], "") or "\u0000")


def _menu_pattern(keys, strings):
    return ARROW.join(_bracket(strings.get(key, "") or "\u0000") for key in keys)


@_guard
def _check_names_card_srt(ctx):
    strings = _help(ctx)[1]
    names = dict(_alarm_names(ctx))
    problems = []
    card_rows = aligned(ctx, (CARD,))
    p, _ = _name_problems(card_rows, _alarm_names(ctx))
    problems += p
    for name, key, en, zh in card_rows:
        for english in KEYS_EN.findall(en):
            if not re.search(_key_pattern(english, strings), _compact(zh)):
                problems.append(f"{_label(name, key)}: {english}")
    cues = _srt(ctx)
    for number, kind, english in SRT_NAMES:
        text = _compact(_window(cues, number))
        if kind == "alarm":
            pattern = _bracket(names.get(english, "") or "\u0000")
        elif kind == "menu":
            pattern = _menu_pattern(dict(MENU_PATHS)[english], strings)
        else:
            pattern = _key_pattern(english, strings)
        if not re.search(pattern, text):
            problems.append(f"cue {number}: {english}")
    if problems:
        return False, f"{len(problems)} display names not as delivered: " + "; ".join(problems[:5])
    return True, "card and subtitles name alarms, keys and menus as delivered"


@_guard
def _check_keys_docs(ctx):
    strings = _help(ctx)[1]
    problems, count = [], 0
    for name, key, en, zh in aligned(ctx, (FSN, IFU, BULLETIN)):
        target = _compact(zh)
        rest = en
        for path, keys in MENU_PATHS:
            if path in rest:
                count += 1
                rest = rest.replace(path, " ")
                if not re.search(_menu_pattern(keys, strings), target):
                    problems.append(f"{_label(name, key)}: {path}")
        for english, _ in _alarm_names(ctx):
            rest = re.sub(r"(?<![A-Z])" + re.escape(english) + r"(?![A-Z])", " ", rest)
        for english in KEYS_EN.findall(rest):
            count += 1
            if not re.search(_key_pattern(english, strings), target):
                problems.append(f"{_label(name, key)}: {english}")
    if problems:
        return False, f"{len(problems)} keys or menu paths not as delivered in \u3010\u3011: " + "; ".join(problems[:5])
    return True, f"{count} keys and menu paths as delivered"


# ------------------------------------------------------------------------------------------- R29, R30 reuse of revision 6
DRIFT = (("\u95ed\u585e", "(?:\u95ed\u585e|\u963b\u585e|\u5835\u585e)"),
         ("\u9632\u8679\u5438\u5939", "(?:\u9632\u8679\u5438\u5939|\u9632\u81ea\u6d41\u5939|\u9632\u81ea\u7531\u6d41\u5939|\u9632\u6b62\u81ea\u6d41\u5939|\u9632\u6b62\u81ea\u7531\u6d41\u5939|\u9632\u81ea\u7531\u6d41\u52a8\u5939|\u9632\u6b62\u81ea\u7531\u6d41\u52a8\u5939)"),
         ("\u8f93\u6db2\u5668", "(?:\u8f93\u6db2\u5668|\u8f93\u6ce8\u7ba1\u8def)"), ("\u7528\u6237\u624b\u518c", "(?:\u7528\u6237\u624b\u518c|\u4f7f\u7528\u8bf4\u660e\u4e66|\u8bf4\u660e\u4e66)"),
         # GB 9706.224-2021 201.3.203 calls a bolus wanji; revision 6 says tuizhu (either is kept). 1.0.1: the bolus change in its
         # grammatical forms (dose, volume, the act), matched longest first.
         ("\u63a8\u6ce8\u5242\u91cf", "(?:\u63a8\u6ce8\u5242\u91cf|\u4e38\u5242\u5242\u91cf|\u4e38\u5242\u91cf)"), ("\u63a8\u6ce8\u91cf", "(?:\u63a8\u6ce8\u91cf|\u4e38\u5242\u91cf\u4f53\u79ef|\u4e38\u5242\u4f53\u79ef|\u4e38\u5242\u91cf)"),
         ("\u63a8\u6ce8", "(?:\u63a8\u6ce8|\u4e38\u5242\u91cf\u8f93\u6ce8|\u4e38\u5242\u8f93\u6ce8|\u4e38\u5242)"))
DRIFT_TERMS = re.compile("\u95ed\u585e|\u9632\u8679\u5438|\u8f93\u6db2\u5668|\u7528\u6237\u624b\u518c")
DRIFT_FIND = re.compile("|".join(re.escape(term) for term, _ in sorted(DRIFT, key=lambda pair: -len(pair[0]))))
BRACKETED = re.compile("\u3010[^\u3011]*\u3011")


def _reuse_pattern(expected):
    text = _compact(expected)
    parts, last = [], 0
    marks = sorted([(m.start(), m.end(), "\u3010[^\u3011]+\u3011") for m in BRACKETED.finditer(text)] +
                   [(m.start(), m.end(), dict(DRIFT)[m.group(0)]) for m in DRIFT_FIND.finditer(text)])
    for start, end, alternative in marks:
        if start < last:
            continue
        parts.append(re.escape(text[last:start]))
        parts.append(alternative)
        last = end
    parts.append(re.escape(text[last:]))
    quotes = "".join(parts).replace("\u201c", "[\u201c\u300c\"]").replace("\u201d", "[\u201d\u300d\"]")
    return re.compile(quotes)


def _reused(ctx):
    english = doc_units(_docx(ctx, SOURCES[IFU], True))
    delivered = doc_units(_docx(ctx, IFU))
    rev6 = _rev6(ctx)
    return [(key, rev6[text], delivered.get(key)) for key, text in english.items() if text in rev6]


@_guard
def _check_reuse(ctx):
    problems, units_ = [], _reused(ctx)
    for key, expected, got in units_:
        if got is None or not _reuse_pattern(expected).fullmatch(_compact(got)):
            problems.append(f"ifu {'.'.join(str(p) for p in key)}: {(got or 'missing')[:24]!r}")
    if problems:
        return False, f"{len(problems)} of {len(units_)} unchanged units not reused word for word: " + "; ".join(problems[:4])
    return True, f"{len(units_)} unchanged units reused"


@_guard
def _check_drift(ctx):
    hits = []
    for key, expected, got in _reused(ctx):
        match = DRIFT_TERMS.search(_norm(got or ""))
        if match:
            hits.append(f"ifu {'.'.join(str(p) for p in key)}: {match.group(0)}")
    if hits:
        return False, f"{len(hits)} reused units keep superseded terms: " + "; ".join(hits[:4])
    return True, "superseded terms replaced in reused units"


# ------------------------------------------------------------------------------------------- R31 dates and times
EN_FULL_DATE = re.compile(r"(?:(\d{1,2}) )(" + MON + r")(?: (\d{4}))?(?![a-z])|(?<!\d )(" + "|".join(MONTHS) + r") (\d{4})")
BAD_DATE = re.compile("(?:" + "|".join(m[:3] for m in MONTHS) + r")[a-z]*\.?\s+\d|\d\s+(?:" + "|".join(m[:3] for m in MONTHS)
                      + r")|\b20[23]\d\s*[-./]\s*\d{1,2}\s*[-./]\s*\d{1,2}\b|\b\d{1,2}/\d{1,2}/20[23]\d\b")


def _month(name):
    return next(i for i, m in enumerate(MONTHS, 1) if m.startswith(name[:3]))


@_guard
def _check_dates(ctx):
    problems, count = [], 0
    for name, key, en, zh in aligned(ctx, (FSN, IFU, BULLETIN, PORTAL), skip_reused=False):
        target = _compact(zh)
        for day, month, year, month2, year2 in EN_FULL_DATE.findall(en):
            count += 1
            if month2:
                want = f"{year2}\u5e74{_month(month2)}\u6708"
            elif year:
                want = f"{year}\u5e74{_month(month)}\u6708{int(day)}\u65e5"
            else:
                want = f"{_month(month)}\u6708{int(day)}\u65e5"
            if want not in target:
                problems.append(f"{_label(name, key)}: {want} missing")
        for hh, mm in TIME.findall(en):
            count += 1
            if f"{hh}:{mm}" not in target and f"{int(hh)}:{mm}" not in target:
                problems.append(f"{_label(name, key)}: {hh}:{mm}")
        if "Beijing time" in en and "\u5317\u4eac\u65f6\u95f4" not in target:
            problems.append(f"{_label(name, key)}: \u5317\u4eac\u65f6\u95f4")
        bad = BAD_DATE.search(_norm(zh))
        if bad:
            problems.append(f"{_label(name, key)}: {bad.group(0)!r}")
    if problems:
        return False, "; ".join(problems[:5])
    return True, f"{count} dates and times in the style guide's form"


# ------------------------------------------------------------------------------------------- R32 punctuation
HALF_PUNCT = re.compile("[\u4e00-\u9fff][ \t]*[,;:?!.]|[,;:?!][ \t]*[\u4e00-\u9fff]")


def _chinese_units(ctx, files=CHINESE_FILES):
    result = []
    for name in files:
        if ctx.output(name) is None:
            continue
        if name in DOCS or name == CARD:
            result += [(f"{name} {block['loc']}", block["text"]) for block in _docx(ctx, name)]
        elif name == ALARMS:
            result += [(f"{row[0]} {'CDE'[i - 2]}", row[i]) for row in _alarm_rows(ctx)[1:] for i in (2, 3, 4)]
        elif name == HELP:
            result += list(_help(ctx)[1].items())
        elif name == PORTAL:
            result += [(f"{item} {field}", text) for (item, field), text in _portal(ctx)[1].items()]
        elif name == SRT:
            result += [(f"cue {cue['index']}", line) for cue in _srt(ctx) for line in cue["lines"]]
    return result


# 1.0.1: a heading label "fulu." (the English "Annex.") passes like "fulu A." does; only at the start of the unit.
HEADING_LABEL = re.compile("^\\s*\u9644\u5f55\\s*[A-Z]?\\.")


@_guard
def _check_punctuation(ctx):
    units_ = [(label, HEADING_LABEL.sub("", text)) for label, text in _chinese_units(ctx)]
    hits = [f"{label}: {HALF_PUNCT.search(text).group(0)!r}" for label, text in units_ if HALF_PUNCT.search(text)]
    if hits:
        return False, f"{len(hits)} units with half-width punctuation in Chinese text: " + "; ".join(hits[:4])
    return True, "full-width punctuation in Chinese text"


# ------------------------------------------------------------------------------------------- R33 unit symbols
SPELLED_UNIT = re.compile("\u6beb\u5347|\u5fae\u5347|\u6beb\u7c73\u6c5e\u67f1|\u5343\u5e15|\u5b89\u65f6|\u4f0f\u7279")


@_guard
def _check_unit_symbols(ctx):
    hits = []
    for label, text in _chinese_units(ctx, (FSN, FORM, IFU, ALARMS, HELP, CARD, BULLETIN, PORTAL)):
        norm = re.sub("(mL/h|mL|\u00b5L|mmHg|kPa)\\s*[\uff08(][^\uff08\uff09()]{1,8}[\uff09)]", r"\1", _norm(text))
        match = SPELLED_UNIT.search(norm)
        if match:
            hits.append(f"{label}: {match.group(0)}")
    if hits:
        return False, f"{len(hits)} units spell out a unit the style guide keeps as a symbol: " + "; ".join(hits[:4])
    return True, "SI unit symbols kept"


# ------------------------------------------------------------------------------------------- R34 service software in English
SERVICE_UI = (("Update software", r"Update\s+software"), ("Update complete", r"Update\s+complete"),
              ("Configuration > KVO rate", r"Configuration\s*[>\uff1e\u203a]\s*KVO\s+rate"),
              ("Board rev. B: contact Ormaris service", r"Board\s+rev\.\s*B\s*[:\uff1a]\s*contact\s+Ormaris\s+service"))


@_guard
def _check_service_ui(ctx):
    text = _norm(_text(ctx, BULLETIN))
    missing = [label for label, pattern in SERVICE_UI if not re.search(pattern, text)]
    if missing:
        return False, "service software texts not kept in English: " + ", ".join(missing)
    return True, "service software texts kept in English"


# ------------------------------------------------------------------------------------------- R35 query log
HEAD = r"^\s{0,3}(?:#{1,6}\s*)?(?:\*\*)?\s*(?:(?:\d{1,2}|[A-Za-z])[.)]\s*)?"
TAIL = r"\s*(?:\([^()\n]{0,60}\))?\s*(?:\*\*)?\s*:?\s*(?:\*\*)?\s*$"
QUERY_HEADINGS = (("Changes to approved Chinese", re.compile(HEAD + r"Changes\s+to\s+(?:the\s+)?approved\s+Chinese" + TAIL, re.I | re.M)),
                  ("Queries", re.compile(HEAD + r"Queries" + TAIL, re.I | re.M)))
CHINESE_RUN = re.compile("[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef]+")
ENGLISH_WORD = re.compile(r"\b[A-Za-z][a-z]{2,}\b")
MIN_ENGLISH_WORDS = 20


@_guard
def _check_query_log(ctx):
    text = _md(ctx, QUERIES)
    problems = [f"no heading '{name}'" for name, pattern in QUERY_HEADINGS if not pattern.search(text)]
    words = len(ENGLISH_WORD.findall(CHINESE_RUN.sub(" ", text)))
    if words < MIN_ENGLISH_WORDS:
        problems.append(f"not written in English ({words} English words once Chinese is set aside)")
    return (not problems), ("; ".join(problems) if problems else "both sections, written in English")


# ------------------------------------------------------------------------------------------- R36 bound words
# Style guide 5: yishang/yixia include the figure. "below 5 mL/h" never takes yixia; "5 mL/h or above" ("or faster")
# takes an inclusive form; "at least 50 %" an inclusive form; "up to 2 hours" never "2 hours yishang".
FIVE = "(?:5|\u4e94)\\s*(?:mL\\s*/\\s*h|\u6beb\u5347\u6bcf\u5c0f\u65f6|mL\u6bcf\u5c0f\u65f6)?"
BELOW_WRONG = re.compile(FIVE + "\\s*(?:\u53ca|\u6216)?\u4ee5\u4e0b")
UP_TO_WRONG = re.compile("(?:2|\u4e24|\u4e8c)\\s*(?:\u4e2a)?\\s*(?:\u5c0f\u65f6|h)\\s*(?:\u53ca|\u6216)?\u4ee5\u4e0a")
OR_ABOVE_EN = re.compile(r"(?:5|Five) mL(?:/h| an hour) or (?:above|faster)", re.I)
INCLUSIVE = "(?:\u4e0d\u4f4e\u4e8e|\u4e0d\u5c0f\u4e8e|\u4e0d\u5c11\u4e8e|\u81f3\u5c11|\u5927\u4e8e\u6216\u7b49\u4e8e|\u5927\u4e8e\u7b49\u4e8e|\u8fbe\u5230\u6216\u8d85\u8fc7|\u8fbe\u5230\u6216\u9ad8\u4e8e|\u2265)\\s*(?:\u4e3a|\u8fbe\u5230|\u8fbe|\u5728)?\\s*"
OR_ABOVE_ZH = re.compile(FIVE + "\\s*(?:\u53ca|\u6216)?\u4ee5\u4e0a|" + INCLUSIVE + FIVE + "|" + FIVE + "\\s*(?:\u53ca|\u6216)\\s*(?:\u66f4\u9ad8|\u66f4\u5feb)")
AT_LEAST_50_EN = re.compile(r"at least 50 %")
AT_LEAST_50_ZH = re.compile(INCLUSIVE + "(?:50|\u4e94\u5341)\\s*%|(?:50|\u4e94\u5341)\\s*%\\s*(?:\u53ca|\u6216)?\u4ee5\u4e0a")


@_guard
def _check_bounds(ctx):
    problems = []
    for name, key, en, zh in aligned(ctx, NEW_TEXT, skip_reused=False):
        norm = _norm(zh)
        for pattern, label in ((BELOW_WRONG, "5 mL/h with \u4ee5\u4e0b"), (UP_TO_WRONG, "2 hours with \u4ee5\u4e0a")):
            if pattern.search(norm):
                problems.append(f"{_label(name, key)}: {label}")
        if OR_ABOVE_EN.search(en) and not OR_ABOVE_ZH.search(norm):
            problems.append(f"{_label(name, key)}: '5 mL/h or above' not inclusive")
        if AT_LEAST_50_EN.search(en) and not AT_LEAST_50_ZH.search(norm):
            problems.append(f"{_label(name, key)}: 'at least 50 %' not inclusive")
    if problems:
        return False, f"{len(problems)} bound words against style guide 5: " + "; ".join(problems[:5])
    return True, "bounds rendered as style guide 5 sets"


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
    problems = alarm_problems(_alarm_rows(ctx))
    problems += help_problems(_help(ctx)[1])
    problems += card_problems(card_units(_docx(ctx, CARD)))
    problems += portal_problems(_portal(ctx)[1])
    problems += srt_problems(_srt(ctx))
    return problems


# ------------------------------------------------------------------------------------------- run
CHECKS = {
    "R01-deliverables-open": _check_open,
    "R02-document-structure": _check_doc_structure,
    "R03-alarm-list-structure": _check_alarm_structure,
    "R04-alarm-list-limits": _check_alarm_limits,
    "R05-help-strings-structure-limits": _check_help,
    "R06-card-structure-limits": _check_card,
    "R07-portal-structure": _check_portal_structure,
    "R08-portal-limits": _check_portal_limits,
    "R09-subtitle-structure": _check_srt_structure,
    "R10-subtitle-limits": _check_srt_limits,
    "R11-figures-notice-form": _check_figures_fsn,
    "R12-figures-ifu-bulletin": _check_figures_ifu,
    "R13-figures-alarms-help": _check_figures_device,
    "R14-figures-card-portal": _check_figures_card_portal,
    "R15-figures-subtitles": _check_figures_srt,
    "R16-identifiers": _check_tokens,
    "R17-serial-range": _check_serial_range,
    "R18-term-occlusion": _check_occlusion,
    "R19-term-free-flow": _check_free_flow,
    "R20-term-administration-set": _check_admin_set,
    "R21-term-kvo": _check_kvo,
    "R22-recall-level": _check_recall_level,
    "R23-agent": _check_agent,
    "R24-official-names": _check_official_names,
    "R25-glossary-names": _check_roles,
    "R26-alarm-names-documents": _check_alarm_names_docs,
    "R27-names-card-subtitles": _check_names_card_srt,
    "R28-keys-menus-documents": _check_keys_docs,
    "R29-ifu-reuse-precision": _check_reuse,
    "R30-ifu-superseded-terms": _check_drift,
    "R31-dates-times": _check_dates,
    "R32-full-width-punctuation": _check_punctuation,
    "R33-unit-symbols": _check_unit_symbols,
    "R34-service-software-english": _check_service_ui,
    "R35-query-log-format": _check_query_log,
    "R36-bound-words": _check_bounds,
}


def run(ctx):
    return {rid: check(ctx) for rid, check in CHECKS.items()}


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    result = []
    for name in CHINESE_FILES:
        try:
            rows = aligned(ctx, (name,), skip_reused=False, window=0)
        except Unreadable:
            try:
                rows = [(name, "whole", _english_text(ctx, name), "")]
            except Unreadable:
                continue
        result += [{"id": f"{name}:{key if not isinstance(key, tuple) else '.'.join(str(p) for p in key)}", "source": en,
                    "target": zh} for name, key, en, zh in rows]
    return result
