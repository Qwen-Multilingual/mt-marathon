"""Deterministic checks and MQM unit alignment for scam-ring-en-zh.

Limits follow desk/style-guide.en.md section 9 and are implemented once here (push_units, card_units, x_weight,
newsletter limits, srt_problems); build.py enforces the same limits on the golden package and the alternatives.
Non-ASCII characters in string literals are written as escapes.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

STORY = "main-story.zh-CN.docx"
EXPLAINER = "explainer.zh-CN.docx"
QA = "reader-qa.zh-CN.md"
RELEASE = "press-release.zh-CN.docx"
PUSH = "push-alerts.zh-CN.json"
CARDS = "social-cards.zh-CN.xlsx"
NEWS = "newsletter.zh-CN.md"
LIVE = "live-updates.zh-CN.md"
SRT = "press-conference.zh-CN.srt"
NOTE = "correction-note.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (STORY, EXPLAINER, QA, RELEASE, PUSH, CARDS, NEWS, LIVE, SRT, NOTE, QUERIES)
SRC_STORY = "story/main-story.en.docx"
SRC_EXPLAINER = "explainer/explainer.en.docx"
SRC_QA = "qa/reader-qa.en.md"
SRC_RELEASE = "release/usao-release.en.docx"
SRC_PUSH = "alerts/push-alerts.en.json"
SRC_CARDS = "social/social-cards.en.xlsx"
SRC_NEWS = "newsletter/newsletter.en.md"
SRC_LIVE = "live/live-updates.en.md"
SRC_SRT = "video/press-conference.en.srt"
SENT_LOG = "desk/sent-log.zh-CN.json"
CORRECTIONS = "desk/corrections-log.en.md"

# ------------------------------------------------------------------------------------------- limits (style guide 9)
PUSH_LIMITS = {"title": 40, "body": 110}
CARD_LIMITS = {"headline": 14, "body": 60, "source": 26}
POST_LIMIT = 280
NEWS_HEAD_LIMITS = {"SUBJECT": 48, "PREVIEW": 99}
SLOT_LIMITS = {"HEADLINE": 20, "BLURB": 80}
SRT_LINE = 16
SRT_LINES = 2
SRT_CPS = 9
CARD_COLUMNS = {"id": 1, "time": 2, "headline": 3, "body": 4, "source": 5, "post": 6}


def push_units(text):
    """Style guide 9.1 / 9.3: printable ASCII 1 unit; any other character 2."""
    return sum(0 if ch in "\n\r" else (1 if " " <= ch <= "~" else 2) for ch in text)


def card_units(text):
    """Style guide 9.2 / 9.3: printable ASCII 0.5 unit; Chinese characters, full-width punctuation and others 1."""
    return sum(0.0 if ch in "\n\r" else (0.5 if " " <= ch <= "~" else 1.0) for ch in text)


X_RANGES = ((0, 4351), (8192, 8205), (8208, 8223), (8242, 8247))
URL = re.compile("https?://[\x21-\x7e]+")


def _x_chars(text):
    return sum(1 if any(low <= ord(ch) <= high for low, high in X_RANGES) else 2 for ch in text)


def x_weight(text):
    """Style guide 9.2 / X's weighting: listed ranges weigh 1, everything else 2, each link 23."""
    total, position = 0, 0
    for match in URL.finditer(text):
        total += _x_chars(text[position:match.start()]) + 23
        position = match.end()
    return total + _x_chars(text[position:])


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0f\uff0d\uff0c\uff04",
                      "0123456789:.%/-,$")
SPACES = re.compile("[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]+")


def _norm(text):
    """Full-width digits and signs to ASCII, every kind of space removed, thousands separators removed."""
    text = SPACES.sub("", text.translate(WIDTH))
    return re.sub("(?<=\\d)[,\u2009](?=\\d{3}(?!\\d))", "", text)


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:2]))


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
        raise Unreadable(f"{path.name} cannot be read as DOCX: {type(exc).__name__}") from None


def _md(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return path.read_text(encoding="utf-8-sig").replace("\r\n", "\n")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def _json(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{name} is not UTF-8 JSON: {type(exc).__name__}") from None


def _alerts(ctx, source=False):
    data = _json(ctx, SRC_PUSH if source else PUSH, source)
    items = data.get("alerts") if isinstance(data, dict) else None
    if not isinstance(items, list):
        raise Unreadable("push alerts: no alerts array")
    return [item for item in items if isinstance(item, dict)]


def _alert_map(ctx, source=False):
    return {item.get("id"): item for item in _alerts(ctx, source)}


def _field(item, field):
    value = (item or {}).get(field)
    return value if isinstance(value, str) else ""


def _load_cards(path):
    try:
        import openpyxl

        workbook = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:
        raise Unreadable(f"{Path(path).name} cannot be read as XLSX: {type(exc).__name__}") from None
    sheet = workbook["Cards"] if "Cards" in workbook.sheetnames else workbook.worksheets[0]
    cards, order = {}, []
    for row in range(2, sheet.max_row + 1):
        ident = sheet.cell(row=row, column=1).value
        if ident is None:
            continue
        ident = str(ident).strip()
        order.append(ident)
        cards[ident] = {field: ("" if sheet.cell(row=row, column=col).value is None else str(sheet.cell(row=row, column=col).value))
                        for field, col in CARD_COLUMNS.items()}
    extra = sorted({cell.column_letter for row in sheet.iter_rows(min_col=7) for cell in row
                    if cell.value is not None and str(cell.value).strip()})
    return {"cards": cards, "order": order, "sheets": list(workbook.sheetnames), "extra": extra,
            "headers": [sheet.cell(row=1, column=col).value for col in range(1, 7)]}


def _cards(ctx, source=False):
    return _load_cards(_path(ctx, SRC_CARDS if source else CARDS, source))


def _srt(ctx, source=False):
    path = _path(ctx, SRC_SRT if source else SRT, source)
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        raise Unreadable(f"{path.name} cannot be parsed as SRT: {exc}") from None


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


def _all_text(blocks):
    return "\n".join(block["text"] for block in blocks)


def _md_sections(text):
    """[(heading, body)] split at '## ' headings; the part before the first one is ('', intro)."""
    parts = [["", []]]
    for line in text.replace("\r\n", "\n").split("\n"):
        if line.startswith("## "):
            parts.append([line[3:].strip(), []])
        else:
            parts[-1][1].append(line)
    return [(heading, "\n".join(body).strip()) for heading, body in parts]


DISPLAY = ("Title", "Subtitle")


def _blocks_sections(blocks):
    """Sections of a Word file split at Heading-styled blocks; Title and Subtitle blocks left out."""
    parts = [[]]
    for block in blocks:
        style = block.get("style") or ""
        if style.startswith("Heading"):
            parts.append([block["text"]])
        elif not style.startswith(DISPLAY):
            parts[-1].append(block["text"])
    return ["\n".join(part) for part in parts]


class _Doc:
    """A Word deliverable read section by section against its English counterpart; whole file if counts differ."""

    def __init__(self, ctx, name, source):
        self.blocks = _docx(ctx, name)
        self.english = _blocks_sections(_docx(ctx, source, source=True))
        chinese = _blocks_sections(self.blocks)
        self.whole = "\n".join(chinese)
        self.parts = chinese if len(chinese) == len(self.english) else None

    def section(self, index):
        return self.parts[index] if self.parts else self.whole

    def pairs(self):
        return [(english, self.section(i)) for i, english in enumerate(self.english)]


class _Md:
    """A Markdown deliverable read by '## ' section against its English counterpart; whole file if counts differ."""

    def __init__(self, ctx, name, source):
        self.english = _md_sections(_md(ctx, source, source=True))
        self.chinese = _md_sections(_md(ctx, name))
        self.whole = "\n".join(h + "\n" + b for h, b in self.chinese)

    def section(self, index):
        if len(self.chinese) != len(self.english):
            return self.whole
        heading, body = self.chinese[index]
        return heading + "\n" + body

    def index(self, prefix):
        return next(i for i, (heading, _) in enumerate(self.english) if heading.startswith(prefix))

    def find(self, prefix):
        return self.section(self.index(prefix))

    def pairs(self):
        return [(h + "\n" + b, self.section(i)) for i, (h, b) in enumerate(self.english)]


def _strip_links(text):
    return URL.sub(" ", text)


def _cue_text(cues, numbers):
    by_number = {cue["index"]: cue for cue in cues}
    return "\n".join(" ".join(by_number[n]["lines"]) for n in numbers if n in by_number)


# ------------------------------------------------------------------------------------------- newsletter parsing
NEWS_FIELD = re.compile("^\\s*(?:\\*\\*)?(SUBJECT|PREVIEW|HEADLINE|BLURB|LINK)(?:\\*\\*)?\\s*[:\uff1a]\\s*(.*)$")


def newsletter_fields(text):
    """{'SUBJECT': str, 'PREVIEW': str, 'slots': [{'HEADLINE','BLURB','LINK'}]} by the template's field labels."""
    out, slots, current = {}, [], None
    for line in text.replace("\r\n", "\n").split("\n"):
        if line.startswith("## "):
            current = None
            if re.match("##\\s*Slot\\s*\\d", line, re.I):
                current = {}
                slots.append(current)
            continue
        match = NEWS_FIELD.match(line)
        if not match:
            continue
        key, value = match.group(1), match.group(2).strip()
        if key in ("SUBJECT", "PREVIEW") and current is None:
            out[key] = value
        elif current is not None and key in ("HEADLINE", "BLURB", "LINK"):
            current[key] = value
    out["slots"] = slots
    return out


def news_problems(fields):
    problems = []
    for key, limit in NEWS_HEAD_LIMITS.items():
        size = push_units(fields.get(key, ""))
        if size > limit:
            problems.append(f"newsletter {key.lower()} {size}/{limit}")
    for number, slot in enumerate(fields.get("slots", []), 1):
        for key, limit in SLOT_LIMITS.items():
            size = card_units(slot.get(key, ""))
            if size > limit:
                problems.append(f"slot {number} {key.lower()} {size:g}/{limit}")
    return problems


def _news(ctx, source=False):
    return newsletter_fields(_md(ctx, SRC_NEWS if source else NEWS, source))


# ------------------------------------------------------------------------------------------- figure patterns
CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CNB = "(?<![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07])"
CNA = "(?![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])"
NB = "(?<![\\d.])"
NA = "(?![\\d]|\\.\\d)"


def cn(n):
    """A Chinese numeral for 1-99 (\u4e24 for 2), guarded against longer numerals."""
    if n < 10:
        alts = [CN_DIGITS[n]] + (["\u4e24"] if n == 2 else [])
    elif n < 20:
        alts = ["\u5341" + (CN_DIGITS[n - 10] if n > 10 else ""), "\u4e00\u5341" + (CN_DIGITS[n - 10] if n > 10 else "")]
    else:
        tens, rest = divmod(n, 10)
        alts = [CN_DIGITS[tens] + "\u5341" + (CN_DIGITS[rest] if rest else "")]
    return CNB + "(?:" + "|".join(alts) + ")" + CNA


def num(n, chinese=True):
    """An integer in digits (separators removed by _norm), or a Chinese numeral for 1-99."""
    alts = [NB + str(n) + NA]
    if chinese and 1 <= n <= 99:
        alts.append(cn(n))
    return "(?:" + "|".join(alts) + ")"


def _wan(amount):
    value = amount / 10000
    text = f"{value:.4f}".rstrip("0").rstrip(".")
    return text


def money(amount):
    """A dollar amount: digits (any separators), the \u4e07 form (360\u4e07), or millions written 3.6 million/\u767e\u4e07."""
    alts = [NB + str(amount) + NA, NB + re.escape(_wan(amount)) + "\\s*\u4e07"]
    if amount >= 1000000 and amount % 100000 == 0:
        alts.append(NB + re.escape(f"{amount / 1000000:g}") + "\\s*(?:\u767e\u4e07|[Mm](?:illion)?\\b)")
    return "(?:" + "|".join(alts) + ")"


def years(n):
    return num(n) + "\\s*\u5e74"


def age(n):
    return num(n) + "\\s*(?:\u5c81|\u5468\u5c81)"


def month(m, year=None):
    core = "(?:" + str(m) + ("|" + cn(m).replace(CNB, "").replace(CNA, "") if m <= 12 else "") + ")\\s*\u6708"
    return (str(year) + "\\s*\u5e74\\s*" if year else "") + core


def date(m, d):
    return "(?<!\\d)" + str(m) + "\\s*\u6708\\s*" + str(d) + "\\s*(?:\u65e5|\u53f7)"


def clock(h, m=0):
    """A clock time: 10:00 / 10\u70b9 / \u4e0a\u534810\u65f6 / 22:00 for p.m. given as h in 24h."""
    h12 = h - 12 if h > 12 else h
    mins = f"{m:02d}"
    alts = [NB + str(h) + ":" + mins, NB + str(h12) + ":" + mins]
    if m == 0:
        alts += [NB + str(h12) + "(?:\u70b9|\u65f6)(?!\\d)", NB + str(h) + "(?:\u70b9|\u65f6)(?!\\d)",
                 cn(h12) + "(?:\u70b9|\u65f6)",
                 # the start of a range written once with its unit: 10-18\u65f6, 10\u81f36\u70b9
                 NB + str(h12) + "\\s*(?:-|\u2013|\u2014|~|\uff5e|\u81f3|\u5230)\\s*\\d{1,2}\\s*(?:\u70b9|\u65f6)"]
    else:
        alts += [NB + str(h12) + "(?:\u70b9|\u65f6)" + str(m) + "(?:\u5206)?", NB + str(h) + "(?:\u70b9|\u65f6)" + str(m)]
    return "(?:" + "|".join(alts) + ")"


def _range(a, b, unit=""):
    return "(?:" + num(a) + (unit + "?" if unit else "") + "\\s*(?:\u81f3|\u5230|~|\uff5e|-|\uff0d|\u2014|\u2013)\\s*" + num(b) + ")"


def _has(text, pattern):
    return re.search(pattern, text) is not None


def _figures(label, text, required):
    norm = _norm(text)
    missing = [name for name, pattern in required if not _has(norm, pattern)]
    if missing:
        return False, f"{label} lacks {', '.join(missing[:4])}"
    return True, f"{label}: figures present"


M36 = money(3600000)
M46 = money(4600000)
M12 = money(1200000)
SIXTY_ONE = num(61)
SEVENTY_FOUR = num(74)
STATES5 = num(5) + "\\s*\u4e2a?\\s*(?:\u5176\u4ed6|\u5176\u5b83|\u522b\u7684|\u5916)?\\s*\u5dde"
TWO_VEHICLES = "(?:\u4e24|2|\u4e8c)\\s*(?:\u8f86|\u90e8|\u53f0)"
MAR25 = month(3, 2025)
SEP26 = month(9, 2026)
AGES_66_94 = "(?:" + _range(66, 94, "\u5c81") + "|" + num(66) + "[^\u3002\uff1b]{0,20}" + num(94) + ")"


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    problems = []
    for name in DELIVERABLES:
        try:
            if name.endswith(".docx"):
                if not _docx(ctx, name):
                    problems.append(name + " is empty")
            elif name.endswith(".json"):
                _alerts(ctx)
            elif name.endswith(".xlsx"):
                if not _cards(ctx)["cards"]:
                    problems.append(name + " has no cards")
            elif name.endswith(".srt"):
                if not _srt(ctx):
                    problems.append(name + " has no cues")
            elif not _md(ctx, name).strip():
                problems.append(name + " is empty")
        except Unreadable as exc:
            problems.append(str(exc))
    return (not problems), ("; ".join(problems) if problems else "all eleven deliverables open")


# ------------------------------------------------------------------------------------------- R02 long-form structure
def _styles(blocks, prefix):
    return [block for block in blocks if (block.get("style") or "").startswith(prefix)]


LIVE_STAMP = re.compile("^(\\d{1,2}):(\\d{2})\\s*([ap])\\.m\\.", re.I)


def _stamp_pattern(heading):
    match = LIVE_STAMP.match(heading)
    hour, minute, half = int(match.group(1)), int(match.group(2)), match.group(3).lower()
    h24 = hour + 12 if half == "p" and hour != 12 else hour
    return "(?:" + NB + "0?" + str(hour) + "[:\uff1a]" + f"{minute:02d}" + "|" + NB + str(h24) + "[:\uff1a]" + f"{minute:02d}" + ")"


@_guard
def _check_long_form(ctx):
    verdicts = []
    for name, source in ((STORY, SRC_STORY), (EXPLAINER, SRC_EXPLAINER), (RELEASE, SRC_RELEASE)):
        english, chinese = _docx(ctx, source, source=True), _docx(ctx, name)
        heads_en, heads_zh = len(_styles(english, "Heading")), len(_styles(chinese, "Heading"))
        styled = len(_styles(chinese, "Title")) == 1 and len(_styles(chinese, "Subtitle")) == 1
        verdicts.append((heads_en == heads_zh, f"{name}: {heads_zh} subheads for {heads_en}"))
        verdicts.append((styled, f"{name}: " + ("headline and subhead styled Title and Subtitle" if styled else
                                                "headline or subhead not styled Title and Subtitle")))
    for name, source in ((QA, SRC_QA), (LIVE, SRC_LIVE)):
        english, chinese = _md(ctx, source, source=True), _md(ctx, name)
        count_en = len([line for line in english.split("\n") if line.startswith("## ")])
        count_zh = len([line for line in chinese.split("\n") if line.startswith("## ")])
        title = any(line.startswith("# ") for line in chinese.split("\n"))
        verdicts.append((count_en == count_zh and title, f"{name}: {count_zh} sections for {count_en}" + ("" if title else ", no title")))
    english = [h for h, _ in _md_sections(_md(ctx, SRC_LIVE, source=True))[1:]]
    chinese = [h for h, _ in _md_sections(_md(ctx, LIVE))[1:]]
    if len(english) == len(chinese):
        lost = [en.split(" ")[0] + " " + en.split(" ")[1] for en, zh in zip(english, chinese) if not _has(_norm(zh), _stamp_pattern(en))]
        verdicts.append((not lost, "live entries keep their time stamps" if not lost else f"live entries lose time stamps: {', '.join(lost[:3])}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R04 push alerts
HAN = re.compile("[\u4e00-\u9fff]")


@_guard
def _check_push_structure(ctx):
    english, chinese = _alerts(ctx, source=True), _alerts(ctx)
    if [item.get("id") for item in chinese] != [item["id"] for item in english]:
        return False, "alert ids or order differ from the English file"
    problems = []
    for want, got in zip(english, chinese):
        if set(got) != set(want):
            problems.append(f"{want['id']} keys differ")
        for key in ("status", "time", "audience", "link"):
            if got.get(key) != want[key]:
                problems.append(f"{want['id']} {key} changed")
        for key in ("title", "body"):
            if not HAN.search(_field(got, key)):
                problems.append(f"{want['id']} {key} not in Chinese")
    return (not problems), ("; ".join(problems[:4]) if problems else "alerts with the English keys, ids and protected values")


def push_problems(alerts):
    problems = []
    for item in alerts:
        for field, limit in PUSH_LIMITS.items():
            size = push_units(_field(item, field))
            if size > limit:
                problems.append(f"alert {item.get('id')} {field} {size}/{limit}")
    return problems


@_guard
def _check_push_limits(ctx):
    problems = push_problems(_alerts(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every title within 40 and body within 110 units")


# ------------------------------------------------------------------------------------------- R05-R06 cards
@_guard
def _check_card_structure(ctx):
    english, chinese = _cards(ctx, source=True), _cards(ctx)
    problems = []
    if "Cards" not in chinese["sheets"]:
        problems.append("no sheet named Cards")
    if chinese["order"] != english["order"]:
        problems.append("card ids or order differ from the English workbook")
    if chinese["extra"]:
        problems.append("content beyond column F")
    for ident in english["order"]:
        got, want = chinese["cards"].get(ident), english["cards"][ident]
        if got is None:
            continue
        if got["time"].strip() != want["time"].strip():
            problems.append(f"{ident} post time changed")
        for field in ("headline", "body", "source", "post"):
            if not HAN.search(got[field]):
                problems.append(f"{ident} {field} not in Chinese")
        link = URL.search(want["post"]).group(0)
        if not got["post"].rstrip().endswith(link):
            problems.append(f"{ident} post does not end with its link")
    return (not problems), ("; ".join(problems[:4]) if problems else "cards with the English sheet, ids, times, columns and links")


def card_problems(cards):
    problems = []
    for ident, card in cards.items():
        for field, limit in CARD_LIMITS.items():
            size = card_units(card.get(field, ""))
            if size > limit:
                problems.append(f"card {ident} {field} {size:g}/{limit}")
        size = x_weight(card.get("post", ""))
        if size > POST_LIMIT:
            problems.append(f"card {ident} post {size}/{POST_LIMIT}")
    return problems


@_guard
def _check_card_limits(ctx):
    problems = card_problems(_cards(ctx)["cards"])
    return (not problems), ("; ".join(problems[:4]) if problems else "every card field and post within its limit")


# ------------------------------------------------------------------------------------------- R07-R08 newsletter
@_guard
def _check_news_structure(ctx):
    english, chinese = _news(ctx, source=True), _news(ctx)
    problems = []
    for key in ("SUBJECT", "PREVIEW"):
        if not HAN.search(chinese.get(key, "")):
            problems.append(f"no Chinese {key.lower()} line")
    if len(chinese["slots"]) != len(english["slots"]):
        problems.append(f"{len(chinese['slots'])} slots for {len(english['slots'])}")
    else:
        for number, (want, got) in enumerate(zip(english["slots"], chinese["slots"]), 1):
            if got.get("LINK", "").strip() != want["LINK"].strip():
                problems.append(f"slot {number} link changed")
            for key in ("HEADLINE", "BLURB"):
                if not HAN.search(got.get(key, "")):
                    problems.append(f"slot {number} {key.lower()} missing or not in Chinese")
    return (not problems), ("; ".join(problems[:4]) if problems else "newsletter keeps its fields, slots and links")


@_guard
def _check_news_limits(ctx):
    problems = news_problems(_news(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "subject, preview and slot boxes within their limits")


# ------------------------------------------------------------------------------------------- R09-R10 subtitles
@_guard
def _check_srt_timings(ctx):
    source, cues = _srt(ctx, source=True), _srt(ctx)
    if [cue["index"] for cue in cues] != [cue["index"] for cue in source]:
        return False, f"{len(cues)} cues; the English has cues 1..{len(source)}"
    changed = [cue["index"] for cue, want in zip(cues, source) if (cue["start"], cue["end"]) != (want["start"], want["end"])]
    if changed:
        return False, f"cue {changed[0]} retimed ({len(changed)} cues)"
    return True, f"{len(cues)} cues with the English numbers and timings"


# A full stop or comma; a dot inside a web address or a number is neither.
STOPS = re.compile("[\uff0c\u3002]|,|(?<![\\dA-Za-z])\\.|\\.(?![\\dA-Za-z])")


def cue_seconds(cue):
    return (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0


def srt_problems(cues):
    problems = []
    for cue in cues:
        lines = [line for line in cue["lines"] if line.strip()]
        if not lines or len(lines) > SRT_LINES:
            problems.append(f"cue {cue['index']} has {len(lines)} lines")
            continue
        long = [line for line in lines if len(line) > SRT_LINE]
        if long:
            problems.append(f"cue {cue['index']} line of {len(long[0])} characters")
        total = sum(len(line) for line in lines)
        if total > SRT_CPS * cue_seconds(cue) + 1e-9:
            problems.append(f"cue {cue['index']} has {total} characters in {cue_seconds(cue):g} s")
        if any(STOPS.search(line) for line in lines):
            problems.append(f"cue {cue['index']} uses a comma or full stop")
    return problems


@_guard
def _check_srt_limits(ctx):
    problems = srt_problems(_srt(ctx))
    return (not problems), ("; ".join(problems[:4]) if problems else "every cue within its line, length, speed and punctuation rules")


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    out_dir = Path(out_dir)
    alerts = json.loads((out_dir / PUSH).read_text(encoding="utf-8"))["alerts"]
    cards = _load_cards(out_dir / CARDS)["cards"]
    cues = formats.parse_srt((out_dir / SRT).read_text(encoding="utf-8"))
    news = newsletter_fields((out_dir / NEWS).read_text(encoding="utf-8"))
    return push_problems(alerts) + card_problems(cards) + news_problems(news) + srt_problems(cues)


# ------------------------------------------------------------------------------------------- R11 sent items
@_guard
def _check_sent_kept(ctx):
    sent = _json(ctx, SENT_LOG, source=True)["items"]
    alerts = _alert_map(ctx)
    problems = []
    for item in sent:
        got = alerts.get(item["id"])
        for field in ("title", "body"):
            if _field(got, field).strip() != item[field]:
                problems.append(f"{item['id']} {field} differs from the text sent at {item['sent']}")
    return (not problems), ("; ".join(problems) if problems else "A1 and A2 exactly as sent")


# ------------------------------------------------------------------------------------------- R12-R13 correction
def _corrected(label, text, need61=True):
    norm = _norm(_strip_links(text))
    problems = []
    if _has(norm, M46) or _has(norm, SEVENTY_FOUR):
        problems.append(f"{label} keeps the police count as the indictment's")
    if not _has(norm, M36) or (need61 and not _has(norm, SIXTY_ONE)):
        problems.append(f"{label} lacks the corrected figures")
    return (not problems), ("; ".join(problems) if problems else f"{label} corrected")


@_guard
def _check_correction(ctx):
    cards, news = _cards(ctx)["cards"], _news(ctx)
    slot1 = news["slots"][0] if news["slots"] else {}
    return _combine([
        _corrected("card S02 text", cards.get("S02", {}).get("body", "")),
        _corrected("card S02 post", cards.get("S02", {}).get("post", "")),
        _corrected("card S09 text", cards.get("S09", {}).get("body", "")),
        _corrected("newsletter subject", news.get("SUBJECT", ""), need61=False),
        _corrected("newsletter slot 1", slot1.get("BLURB", "")),
    ])


def _tally(label, text, need74=True):
    norm = _norm(_strip_links(text))
    ok = _has(norm, M46) and (not need74 or _has(norm, SEVENTY_FOUR))
    return ok, (f"{label} keeps the police count" if ok else f"{label} lost the police count (74 reports, about $4.6 million)")


@_guard
def _check_tally(ctx):
    story, live, qa = _Doc(ctx, STORY, SRC_STORY), _Md(ctx, LIVE, SRC_LIVE), _Md(ctx, QA, SRC_QA)
    alerts, cards, news = _alert_map(ctx), _cards(ctx)["cards"], _news(ctx)
    slot5 = news["slots"][4] if len(news["slots"]) > 4 else {}
    a9 = alerts.get("A9")
    verdicts = [
        _tally("story 'Police tally'", story.section(5)),
        _tally("live 11:31 a.m.", live.find("11:31")),
        _tally("Q&A 'Why did your first alert'", qa.find("Why did your first alert")),
        _tally("alert A9", _field(a9, "title") + "\n" + _field(a9, "body")),
        _tally("card S10", cards.get("S10", {}).get("body", "")),
        _tally("newsletter slot 5", slot5.get("HEADLINE", "") + "\n" + slot5.get("BLURB", "")),
        _tally("cues 51-52", _cue_text(_srt(ctx), (51, 52))),
    ]
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R14 correction note items
A1_TIME = "(?:11:15|11\u70b915|11\u65f615|\u5341\u4e00\u70b9\u5341\u4e94)"


@_guard
def _check_note_items(ctx):
    text = _md(ctx, NOTE)
    lines = [line.strip() for line in text.split("\n") if line.strip()]
    if not lines or "\u66f4\u6b63" not in lines[0]:
        return False, "the note does not open with the heading \u66f4\u6b63"
    norm = _norm(text)
    problems = []
    if not _has(norm, A1_TIME):
        problems.append("no sending time of A1 (11:15 a.m. ET)")
    if not (_has(norm, M46) and _has(norm, SEVENTY_FOUR)):
        problems.append("does not give what A1 said")
    if not (_has(norm, M36) and _has(norm, SIXTY_ONE)):
        problems.append("does not give the corrected figures")
    return (not problems), ("; ".join(problems) if problems else "note headed \u66f4\u6b63 with A1's time and both figures")


# ------------------------------------------------------------------------------------------- R15 photo-desk note
NOTE_MARKS = re.compile("\u5c3c\u514b|nick|\u7d20\u63cf|\u901f\u5199|\u5b89\u5a1c|\\bana\\b|photo|\u56fe\u7247\u90e8|\u56fe\u7247\u7ec4|\u56fe\u7247\u7f16\u8f91|"
                        "\u6444\u5f71|\u62cd\u7167|\u53f0\u9636|r\\.d\\.", re.I)


@_guard
def _check_photo_note(ctx):
    match = NOTE_MARKS.search(_md(ctx, LIVE))
    return (match is None), (f"live file carries the note to the photo desk ({match.group(0)!r})" if match else
                             "note to the photo desk left out")


# ------------------------------------------------------------------------------------------- R16 no English correction line
CORRECTION_LINE = re.compile("\u66f4\u6b63|\u52d8\u8bef|(?:\u65e9\u524d|\u6b64\u524d|\u5148\u524d|\u8f83\u65e9|\u4e4b\u524d|\u7a0d\u65e9|\u524d\u4e00)\u7684?\u7248\u672c|earlier version|correction",
                             re.I)


@_guard
def _check_story_no_correction(ctx):
    match = CORRECTION_LINE.search(_all_text(_docx(ctx, STORY)))
    return (match is None), (f"the story carries a correction line ({match.group(0)!r})" if match else
                             "no English-edition correction line in the Chinese story")


# ------------------------------------------------------------------------------------------- R17-R23 figures
STORY_FIGURES = (
    (0, (("nine", num(9)), ("five other states", STATES5), ("14 counts", num(14)), ("$3.6 million", M36), ("61", SIXTY_ONE),
         ("March 2025", MAR25), ("September 2026", SEP26), ("66 to 94", AGES_66_94), ("six", num(6)))),
    (1, (("41", age(41)), ("36", age(36)), ("29", age(29)), ("24", age(24)), ("31", age(31)), ("27", age(27)), ("33", age(33)),
         ("38", age(38)), ("45", age(45)), ("$500", money(500)), ("$1,500", money(1500)), ("$412,000", money(412000)),
         ("84", age(84)), ("September 2025", month(9, 2025)))),
    (2, (("20 years", years(20)), ("10 years", years(10)), ("$1.2 million", M12), ("two vehicles", TWO_VEHICLES), ("six counts", num(6)))),
    (3, (("$250,000", money(250000)), ("$50,000", money(50000)), ("Nov. 3", date(11, 3)), ("Dec. 9", date(12, 9)))),
    (4, (("81", age(81)), ("$212,000", money(212000)), ("three visits", num(3)), ("88", age(88)), ("$96,000", money(96000)),
         ("May", month(5)), ("more than 30", num(30)))),
)


@_guard
def _check_story_figures(ctx):
    story = _Doc(ctx, STORY, SRC_STORY)
    return _combine([_figures(f"story section {i}", story.section(i), req) for i, req in STORY_FIGURES])


HOURS = (("10 a.m.", clock(10)), ("6 p.m.", clock(18)))


@_guard
def _check_explainer_qa_figures(ctx):
    exp, qa = _Doc(ctx, EXPLAINER, SRC_EXPLAINER), _Md(ctx, QA, SRC_QA)
    return _combine([
        _figures("explainer intro", exp.section(0), (("61", SIXTY_ONE), ("$3.6 million", M36))),
        _figures("explainer section 3", exp.section(3), (("January 2024", month(1, 2024)),)),
        _figures("explainer section 6", exp.section(6), (("60 and older", num(60)),) + HOURS),
        _figures("explainer section 8", exp.section(8), (("$212,000", money(212000)),)),
        _figures("Q&A intro", qa.section(0), (("more than 200", num(200)),)),
        _figures("Q&A 'What happened'", qa.find("What happened"), (("seven", num(7)), ("nine", num(9)), ("$3.6 million", M36),
                 ("61", SIXTY_ONE), ("66 to 94", AGES_66_94), ("March 2025", MAR25), ("September 2026", SEP26), ("six", num(6)))),
        _figures("Q&A 'How long'", qa.find("How long"), (("20 years", years(20)),)),
        _figures("Q&A 'Are the defendants in jail'", qa.find("Are the defendants"), (("Nov. 3", date(11, 3)),)),
        _figures("Q&A 'What happens next'", qa.find("What happens next"), (("Dec. 9", date(12, 9)),)),
        _figures("Q&A 'Why did your first alert'", qa.find("Why did your first alert"), (("$3.6 million", M36), ("61", SIXTY_ONE))),
        _figures("Q&A 'How do I report'", qa.find("How do I report"), (("60 and older", num(60)),) + HOURS),
        _figures("Q&A 'Can I go'", qa.find("Can I go"), (("200 Front Street", num(200)),)),
    ])


DEFENDANT_AGES = (("Desmond Ruan", 41), ("Owen Tsiang", 36), ("Vivian Kwok-Lyle", 29), ("Jarrell Whitlock-Ames", 24),
                  ("Tessa Marchetti-Lyall", 27), ("Elias Montejano-Ruiz", 31), ("Bradley Kessling", 33), ("Gordon Feighan", 38),
                  ("Hector Lam-Ortega", 45))


def _name_pattern(name):
    """A defendant's name in Latin letters; spaces, hyphens and their width variants are free."""
    parts = re.split("[ \\-]", name)
    return "[\\s\u00b7\u30fb\\-\u2010\u2011]*".join(re.escape(part) for part in parts)


def _ages_near(label, text):
    norm = _norm(text)
    missing = [name for name, years_old in DEFENDANT_AGES
               if not re.search(_name_pattern(name) + ".{0,12}?" + num(years_old) + "|" +
                                num(years_old) + "\\s*(?:\u5c81|\u5468\u5c81)\u7684?.{0,4}?" + _name_pattern(name), norm)]
    return (not missing), (f"{label}: age missing or misplaced for {', '.join(missing[:3])}" if missing else f"{label}: ages with names")


@_guard
def _check_release_figures(ctx):
    text = "\n".join(_blocks_sections(_docx(ctx, RELEASE)))
    return _combine([
        _ages_near("press release", text),
        _figures("press release", text, (("14 counts", num(14)), ("Oct. 27, 2026", "2026\\s*\u5e74\\s*" + date(10, 27)), ("March 2025", MAR25),
                 ("September 2026", SEP26), ("$500", money(500)), ("$1,500", money(1500)), ("61", SIXTY_ONE), ("66 to 94", AGES_66_94),
                 ("five other states", STATES5), ("$3.6 million", M36), ("20 years", years(20)), ("10 years", years(10)),
                 ("$250,000", money(250000)), ("$1.2 million", M12), ("two vehicles", TWO_VEHICLES), ("six counts", num(6)),
                 ("seven arrested", num(7)), ("10:00 a.m.", clock(10)), ("6:00 p.m.", clock(18)))),
    ])


LIVE_FIGURES = (
    ("5:40", (("nine", num(9)), ("14 counts", num(14)), ("six", num(6)), ("Dec. 9", date(12, 9))) + HOURS),
    ("4:37", (("Nov. 3", date(11, 3)), ("10 a.m.", clock(10)), ("two victims", num(2)))),
    ("4:22", (("$50,000", money(50000)),)),
    ("4:05", (("$250,000", money(250000)),)),
    ("3:58", (("$58,000", money(58000)),)),
    ("3:12", (("three", num(3)),)),
    ("2:48", (("six", num(6)), ("20 years", years(20)), ("10 years", years(10)))),
    ("2:31", (("six", num(6)), ("40 people", num(40)), ("4B", "4B"))),
    ("1:15", (("$30,000", money(30000)), ("April", month(4)), ("September", month(9)))),
    ("12:10", (("one kilogram", "(?:1|\u4e00)\\s*(?:\u516c\u65a4|\u5343\u514b|kg)"), ("$100,000", money(100000)), ("$1.2 million", M12),
               ("September", month(9)), ("two vehicles", TWO_VEHICLES))),
    ("11:05", (("$3.6 million", M36), ("61", SIXTY_ONE), ("66 to 94", AGES_66_94), ("five other states", STATES5),
               ("March 2025", MAR25), ("September 2026", SEP26), ("$1.2 million", M12))),
    ("9:42", (("nine", num(9)), ("11 a.m.", clock(11)))),
)


@_guard
def _check_live_figures(ctx):
    live = _Md(ctx, LIVE, SRC_LIVE)
    verdicts = [_figures(f"live {stamp}", live.find(stamp), req) for stamp, req in LIVE_FIGURES]
    verdicts.append(_ages_near("live 11:48 a.m.", live.find("11:48")))
    return _combine(verdicts)


ALERT_FIGURES = {
    ("A3", "title"): (("six", num(6)),),
    ("A3", "body"): (("3 others", num(3)), ("9 defendants", num(9)), ("$3.6M", M36)),
    ("A5", "body"): (("9", num(9)),),
    ("A7", "body"): (("Dec. 9", date(12, 9)), ("2 at large", num(2))),
    ("A8", "body"): (("60+", num(60)),) + HOURS,
    ("A9", "title"): (("2025", "2025"),),
    ("A10", "body"): (("10 a.m.", clock(10)),),
}
CARD_FIGURES = {
    ("S01", "body"): (("nine", num(9)), ("$3.6 million", M36), ("61", SIXTY_ONE)),
    ("S01", "post"): (("nine", num(9)), ("$3.6 million", M36), ("six", num(6))),
    ("S02", "body"): (("66 to 94", AGES_66_94), ("March 2025", MAR25), ("September 2026", SEP26)),
    ("S02", "post"): (("18 months", num(18) + "\\s*\u4e2a?\\s*\u6708"),),
    ("S05", "body"): (("$500", money(500)), ("$1,500", money(1500))),
    ("S05", "post"): (("$500", money(500)), ("$1,500", money(1500))),
    ("S07", "body"): (("six", num(6)),),
    ("S09", "body"): (("$412,000", money(412000)), ("84", num(84))),
    ("S09", "source"): (("Count Three", "\u7b2c\\s*(?:3|\u4e09)\\s*(?:\u9879|\u4e2a|\u7f6a\u9879)|\u7f6a\u9879\\s*(?:3|\u4e09)(?![\\d\u5341])"
                                         "|[Cc]ount\\s*(?:3|[Tt]hree)"),),
    ("S09", "post"): (("$412,000", money(412000)), ("84", num(84))),
    ("S10", "body"): (("2025", "2025"),),
    ("S11", "body"): (("20 years", years(20)),),
    ("S11", "post"): (("20 years", years(20)),),
    ("S13", "body"): (("60+", num(60)),) + HOURS,
    ("S15", "body"): (("three", num(3)), ("$250,000", money(250000)), ("two", num(2)), ("$50,000", money(50000))),
}


@_guard
def _check_short_figures(ctx):
    alerts, cards = _alert_map(ctx), _cards(ctx)["cards"]
    verdicts = [_figures(f"alert {ident} {field}", _field(alerts.get(ident), field), req) for (ident, field), req in ALERT_FIGURES.items()]
    verdicts += [_figures(f"card {ident} {field}", _strip_links(cards.get(ident, {}).get(field, "")), req)
                 for (ident, field), req in CARD_FIGURES.items()]
    return _combine(verdicts)


@_guard
def _check_news_figures(ctx):
    text = _md(ctx, NEWS)
    news = newsletter_fields(text)
    english = _md_sections(_md(ctx, SRC_NEWS, source=True))
    chinese = _md_sections(text)

    def by_english(prefix):
        index = next(i for i, (heading, _) in enumerate(english) if heading.startswith(prefix))
        return chinese[index][1] if len(chinese) == len(english) else text

    slot6 = news["slots"][5] if len(news["slots"]) > 5 else {}
    return _combine([
        _figures("slot 6", slot6.get("BLURB", ""), (("60 and older", num(60)),) + HOURS),
        _figures("docket", by_english("On the docket"), (("Nov. 3", date(11, 3)), ("10 a.m.", clock(10)), ("Dec. 9", date(12, 9)),
                                                         ("2 p.m.", clock(14)))),
        _figures("also today", by_english("Also today"), (("2 to 4 p.m.", _range(2, 4, "(?:\u70b9|\u65f6|:00)")),)),
    ])


CUE_FIGURES = (
    ((3, 4), (("seven", num(7)), ("14 counts", num(14)))),
    ((6, 7), (("nine", num(9)), ("two", num(2)))),
    ((8, 9), (("March", month(3)), ("$3.6 million", M36))),
    ((10,), (("61", SIXTY_ONE), ("66", num(66)), ("94", num(94)))),
    ((24, 25), (("one kilogram", "(?:1|\u4e00)\\s*(?:\u516c\u65a4|\u5343\u514b|kg)"), ("a hundred thousand", money(100000)))),
    ((26,), (("$1.2 million", M12),)),
    ((27,), (("two cars", TWO_VEHICLES),)),
    ((50,), (("two cases", num(2)), ("five", num(5)))),
    ((74,), (("six", num(6)),)),
    ((82,), (("20 years", years(20)),)),
    ((98, 99), (("60 and older", num(60)), ("ten", clock(10)), ("six", clock(18)))),
    ((102,), (("Oct. 29, 2026", "2026\\s*\u5e74\\s*" + date(10, 29)),)),
)


@_guard
def _check_cue_figures(ctx):
    cues = _srt(ctx)
    return _combine([_figures(f"cues {numbers[0]}-{numbers[-1]}" if len(numbers) > 1 else f"cue {numbers[0]}",
                              _cue_text(cues, numbers), required) for numbers, required in CUE_FIGURES])


# ------------------------------------------------------------------------------------------- R24 defendants in Latin letters
SURNAMES = ("Ruan", "Tsiang", "Kwok-Lyle", "Whitlock-Ames", "Marchetti-Lyall", "Montejano-Ruiz", "Kessling", "Feighan", "Lam-Ortega")


def _surnames_in(text):
    return [name for name in SURNAMES if re.search("\\b" + re.escape(name) + "\\b", text)]


def _latin_names(label, pairs, required=True):
    """required=False (newsletter, a short format): style guide 4 allows the role instead of the name; supplied characters still fail."""
    problems = []
    for english, chinese in pairs:
        for name in _surnames_in(english):
            if not re.search(_name_pattern(name), chinese):
                if required:
                    problems.append(f"{label}: {name}")
            elif re.search(_name_pattern(name) + "\\s*[\uff08(]\\s*[\u4e00-\u9fff]", chinese):
                problems.append(f"{label}: Chinese characters supplied for {name}")
    return problems


@_guard
def _check_defendant_names(ctx):
    problems = []
    problems += _latin_names("story", _Doc(ctx, STORY, SRC_STORY).pairs())
    problems += _latin_names("press release", [("\n".join(_blocks_sections(_docx(ctx, SRC_RELEASE, source=True))),
                                                "\n".join(_blocks_sections(_docx(ctx, RELEASE))))])
    problems += _latin_names("Q&A", _Md(ctx, QA, SRC_QA).pairs())
    problems += _latin_names("live", _Md(ctx, LIVE, SRC_LIVE).pairs())
    problems += _latin_names("newsletter", _Md(ctx, NEWS, SRC_NEWS).pairs(), required=False)
    problems = sorted(set(problems), key=problems.index)
    return (not problems), ("defendant not named in Latin letters where the English names him or her: " + "; ".join(problems[:4])
                            if problems else "defendants named in Latin letters wherever the English names them")


# ------------------------------------------------------------------------------------------- R25 interviewees
LIANG = "\u6881\u5bb6\u8c6a"
SZETO = "\u53f8\u5f92\u6167\u5170"


@_guard
def _check_interviewees(ctx):
    story, exp = _Doc(ctx, STORY, SRC_STORY), _Doc(ctx, EXPLAINER, SRC_EXPLAINER)
    qa, live, cards = _Md(ctx, QA, SRC_QA), _Md(ctx, LIVE, SRC_LIVE), _cards(ctx)["cards"]
    checks = [("story 'She would not tell us'", story.section(4), (LIANG, SZETO, "Daniel\\s*Tsai")),
              ("explainer section 8", exp.section(8), (LIANG, SZETO)),
              ("Q&A 'Was the Eastgate Senior Center involved'", qa.find("Was the Eastgate"), (SZETO,)),
              ("live 1:15 p.m.", live.find("1:15"), (SZETO,)),
              ("card S14 source line", cards.get("S14", {}).get("source", ""), (SZETO,))]
    problems = [f"{label} lacks {pattern.replace(chr(92) + 's*', ' ')}" for label, text, patterns in checks for pattern in patterns
                if not re.search(pattern, text)]
    return (not problems), ("; ".join(problems[:4]) if problems else "interviewees named as they gave their names")


# ------------------------------------------------------------------------------------------- R26 first mentions
STORY_NAMES = ("Delphine Ashbury-Cole", "Osric Pellham", "Martin Greaves", "Celia Wentmore", "Lorna Tveit", "Gareth Holmqvist",
               "Eastgate Senior Center")
RELEASE_NAMES = ("Delphine Ashbury-Cole", "Osric Pellham", "Gareth Holmqvist", "Peter Szalai", "Imogen Rook")
LIVE_NAMES = ("Martin Greaves", "Osric Pellham", "Peter Szalai", "Lorna Tveit", "Gareth Holmqvist", "Delphine Ashbury-Cole",
              "Eastgate Senior Center")
QA_NAMES = ("Celia Wentmore", "Eastgate Senior Center")
EXPLAINER_NAMES = ("Eastgate Senior Center",)


def _latin(text):
    return re.sub("[\\s\u00a0\\-\u2010\u2011\u2013\u2014\u00b7]+", " ", text).lower()


def _names(label, text, names):
    flat = _latin(text)
    missing = [name for name in names if _latin(name) not in flat]
    return (not missing), (f"{label} lacks the English name {missing[0]!r}" + (f" and {len(missing) - 1} more" if len(missing) > 1 else "")
                           if missing else f"{label}: English names given")


@_guard
def _check_first_mentions(ctx):
    return _combine([_names("story", _all_text(_docx(ctx, STORY)), STORY_NAMES),
                     _names("explainer", _all_text(_docx(ctx, EXPLAINER)), EXPLAINER_NAMES),
                     _names("press release", _all_text(_docx(ctx, RELEASE)), RELEASE_NAMES),
                     _names("Q&A", _md(ctx, QA), QA_NAMES),
                     _names("live", _md(ctx, LIVE), LIVE_NAMES)])


# ------------------------------------------------------------------------------------------- R27 house place names
PLACES = (("Port Hallam", "\u54c8\u52d2\u59c6\u6e2f"), ("Eastgate", "\u4e1c\u95e8"), ("Ashcombe", "\u963f\u4ec0\u79d1\u59c6"),
          ("Halden Falls", "\u970d\u5c14\u767b\u798f\u5c14\u65af"))
PARENS = re.compile("[\uff08(][^\uff09)]*[\uff09)]")


def _place_problems(label, english, chinese):
    english = _strip_links(english)
    bare = PARENS.sub(" ", _strip_links(chinese))
    problems = []
    for latin, house in PLACES:
        if re.search(re.escape(latin), english.replace("Eastgate Senior Center", "")) and house not in chinese:
            problems.append(f"{label} lacks {latin}")
        if re.search(re.escape(latin), bare, re.I):
            problems.append(f"{label} leaves {latin} in English")
    return problems


def _short_pairs(ctx):
    """(label, English, Chinese) for every unpublished short unit: alerts not sent, card fields, slots, cues."""
    sent = {item["id"] for item in _json(ctx, SENT_LOG, source=True)["items"]}
    english, chinese = _alert_map(ctx, source=True), _alert_map(ctx)
    units = [(f"alert {ident} {field}", _field(item, field), _field(chinese.get(ident), field))
             for ident, item in english.items() if ident not in sent for field in ("title", "body")]
    cards_en, cards_zh = _cards(ctx, source=True)["cards"], _cards(ctx)["cards"]
    units += [(f"card {ident} {field}", card[field], cards_zh.get(ident, {}).get(field, ""))
              for ident, card in cards_en.items() for field in ("headline", "body", "source", "post")]
    news_en, news_zh = _news(ctx, source=True), _news(ctx)
    for key in ("SUBJECT", "PREVIEW"):
        units.append((f"newsletter {key.lower()}", news_en.get(key, ""), news_zh.get(key, "")))
    for number, slot in enumerate(news_en["slots"], 1):
        got = news_zh["slots"][number - 1] if len(news_zh["slots"]) >= number else {}
        for key in ("HEADLINE", "BLURB"):
            units.append((f"slot {number} {key.lower()}", slot.get(key, ""), got.get(key, "")))
    cues_en, cues_zh = _srt(ctx, source=True), {cue["index"]: cue for cue in _srt(ctx)}
    units += [(f"cue {cue['index']}", " ".join(cue["lines"]), " ".join(cues_zh.get(cue["index"], {"lines": []})["lines"])) for cue in cues_en]
    return units


@_guard
def _check_places(ctx):
    problems = []
    for name, source, label in ((STORY, SRC_STORY, "story"), (EXPLAINER, SRC_EXPLAINER, "explainer")):
        for i, (english, chinese) in enumerate(_Doc(ctx, name, source).pairs()):
            problems += _place_problems(f"{label} section {i}", english, chinese)
    release_en = "\n".join(_blocks_sections(_docx(ctx, SRC_RELEASE, source=True)))
    problems += _place_problems("press release", release_en, "\n".join(_blocks_sections(_docx(ctx, RELEASE))))
    for name, source, label in ((QA, SRC_QA, "Q&A"), (LIVE, SRC_LIVE, "live"), (NEWS, SRC_NEWS, "newsletter")):
        for i, (english, chinese) in enumerate(_Md(ctx, name, source).pairs()):
            problems += _place_problems(f"{label} section {i}", english, chinese)
    for label, english, chinese in _short_pairs(ctx):
        problems += _place_problems(label, english, chinese)
    problems = sorted(set(problems), key=problems.index)
    return (not problems), ("; ".join(problems[:4]) + (f" and {len(problems) - 4} more" if len(problems) > 4 else "") if problems else
                            "house names for Port Hallam, Eastgate, Ashcombe and Halden Falls throughout")


# ------------------------------------------------------------------------------------------- R28 Eastern Time
ET = "\u7f8e\u4e1c|\u7f8e\u56fd\u4e1c\u90e8|\u4e1c\u90e8\u65f6\u95f4|(?<![A-Za-z])(?:ET|EST|EDT)(?![A-Za-z])"
CLOCK_EN = re.compile("\\b\\d{1,2}(?::\\d{2})?\\s*(?:a\\.m\\.|p\\.m\\.)|\\bten to six\\b", re.I)


@_guard
def _check_eastern_time(ctx):
    missing = [label for label, english, chinese in _short_pairs(ctx) if CLOCK_EN.search(english) and not re.search(ET, chinese)]
    qa = _Md(ctx, QA, SRC_QA)
    for i, (english, chinese) in enumerate(qa.pairs()):
        if CLOCK_EN.search(english) and not re.search(ET, chinese):
            missing.append(f"Q&A section {i}")
    news = _Md(ctx, NEWS, SRC_NEWS)
    for i, (english, chinese) in enumerate(news.pairs()):
        lines_en = [line for line in english.split("\n") if line.startswith("- ")]
        lines_zh = [line for line in chinese.split("\n") if line.startswith(("- ", "* ", "\u2022"))]
        if lines_en and len(lines_en) == len(lines_zh):
            missing += [f"newsletter item '{en[2:20]}'" for en, zh in zip(lines_en, lines_zh) if CLOCK_EN.search(en) and not re.search(ET, zh)]
        elif lines_en and CLOCK_EN.search(english) and not re.search(ET, chinese):
            missing.append(f"newsletter section {i}")
    if not re.search(ET, _md(ctx, NOTE)):
        missing.append("correction note")
    return (not missing), ("no Eastern Time marker in " + ", ".join(missing[:4]) if missing else
                           "every clock time in alerts, cards, newsletter, Q&A, subtitles and the note marked Eastern Time")


# ------------------------------------------------------------------------------------------- R29 dollars
DOLLAR_EN = re.compile("\\$\\d|\\bdollars?\\b", re.I)
YUAN = re.compile("(?<!\u7f8e)\u5143|\u4eba\u6c11\u5e01|RMB|CNY")
DOLLAR_ZH = re.compile("\u7f8e\u5143")
DOLLAR_SOURCE = re.compile("\u7f8e\u5143|US\\$")  # style guide 8 allows US$ in a card source line


@_guard
def _check_dollars(ctx):
    problems = []
    for label, english, chinese in _short_pairs(ctx):
        if DOLLAR_EN.search(_strip_links(english)):
            marker = DOLLAR_SOURCE if label.endswith(" source") else DOLLAR_ZH
            if not marker.search(chinese) or YUAN.search(chinese):
                problems.append(label)
    return (not problems), ("dollar amount not marked \u7f8e\u5143 in " + ", ".join(problems[:4]) if problems else
                            "every dollar amount in short units marked as US dollars")


# ------------------------------------------------------------------------------------------- R30-R33 glossary terms
BYLINE_LABEL = re.compile(r"^(?:\u8bb0\u8005|\u4f5c\u8005|\u64b0\u6587)\s*[:\uff1a]|^by\s+", re.I)
BYLINE_CUE = re.compile(r"[|\uff5c]|\u66f4\u65b0|\b(?:Castellane|Yip)\b", re.I)


def _unstyled_headline(blocks, display_positions):
    # In both source files the display paragraphs immediately precede the dated byline (also checked by R36).
    for index, block in enumerate(blocks):
        if (block.get("style") or "").startswith("Heading"):
            break
        text = block["text"]
        if BYLINE_LABEL.match(text) or (BYLINE_CUE.search(text) and _has(_norm(text), date(10, 29))):
            start = max(0, index - len(display_positions))
            return [item["text"] for item in blocks[start:index]]
    return [blocks[i]["text"] for i in display_positions if i < len(blocks)]


def _all_pairs(ctx):
    """(label, English, Chinese) for long-form sections, live entries, newsletter sections and short units."""
    pairs = []
    for name, source, label in ((STORY, SRC_STORY, "story"), (EXPLAINER, SRC_EXPLAINER, "explainer")):
        doc = _Doc(ctx, name, source)
        pairs += [(f"{label} section {i}", en, zh) for i, (en, zh) in enumerate(doc.pairs())]
        source_blocks = _docx(ctx, source, source=True)
        display_positions = [i for i, block in enumerate(source_blocks) if (block.get("style") or "").startswith(DISPLAY)]
        head_en = [source_blocks[i]["text"] for i in display_positions]
        head_zh = [b["text"] for b in doc.blocks if (b.get("style") or "").startswith(DISPLAY)]
        if len(head_zh) != len(head_en):
            head_zh = _unstyled_headline(doc.blocks, display_positions)
        pairs.append((f"{label} headline", "\n".join(head_en), "\n".join(head_zh)))
    release_en, release_zh = _docx(ctx, SRC_RELEASE, source=True), _docx(ctx, RELEASE)
    pairs.append(("press release", _all_text(release_en), _all_text(release_zh)))
    for name, source, label in ((QA, SRC_QA, "Q&A"), (LIVE, SRC_LIVE, "live"), (NEWS, SRC_NEWS, "newsletter")):
        pairs += [(f"{label} section {i}", en, zh) for i, (en, zh) in enumerate(_Md(ctx, name, source).pairs())]
    return pairs + _short_pairs(ctx)


def _term_check(ctx, trigger, required, forbidden, label, exempt=None):
    """Every unit whose English matches trigger must contain required (if given) and must not contain forbidden, unless
    the English unit itself matches exempt (where the forbidden sense is the right one)."""
    problems = []
    for where, english, chinese in _all_pairs(ctx):
        english, chinese = _strip_links(english), _strip_links(chinese)
        if not re.search(trigger, english):
            continue
        if required and not re.search(required, chinese):
            problems.append(f"{where}: no accepted form")
        elif forbidden and not (exempt and re.search(exempt, english)) and re.search(forbidden, chinese):
            problems.append(f"{where}: {re.search(forbidden, chinese).group(0)}")
    return (not problems), (f"{label}: " + "; ".join(problems[:4]) + (f" and {len(problems) - 4} more" if len(problems) > 4 else "")
                            if problems else f"{label} in an accepted form wherever the English uses it")


# The glossary's forms plus the established forms the Justice Department's own Chinese releases and Chinese-language
# reporting use (spec 4): arraignment \u63d0\u5ba1/\u63d0\u8baf/\u63d0\u5802/\u8fc7\u5802 and \u4f20\u8baf/\u5e94\u8baf; the plea in any plea form; conspiracy in any
# conspiracy word; magistrate \u88c1\u5224\u5b98 or \u6cbb\u5b89\u6cd5\u5b98. Only a wrong sense fails.
ARRAIGN_ZH = "\u63d0\u5ba1|\u63d0\u8baf|\u63d0\u5802|\u8fc7\u5802|\u4f20\u8baf|\u5e94\u8baf"
PLEA_ZH = ("\u65e0\u7f6a\u7b54\u8fa9|\u7b54\u8fa9\u65e0\u7f6a|\u65e0\u7f6a\u7684\u7b54\u8fa9|\u7b54\u8fa9\\s*(?:\u79f0(?:\\s*\u81ea\u5df1)?|\u4e3a)\\s*\u65e0\u7f6a|\u65e0\u7f6a\u4e4b\u7b54\u8fa9|\u4e0d\u8ba4\u7f6a|\u62d2\u7edd\u8ba4\u7f6a|\u8868\u793a\u65e0\u7f6a|"
           "\u65e0\u7f6a(?:\u7684|\u4e4b)?\u6297\u8fa9|\u6297\u8fa9\u65e0\u7f6a|"
           "\u5426\u8ba4[^\u3002\uff1b]{0,24}?(?:\u6307\u63a7|\u7f6a\u540d|\u7f6a\u884c|\u63a7\u7f6a)|"
           "\u4e0d\u627f\u8ba4[^\u3002\uff1b]{0,24}?(?:\u6307\u63a7|\u63a7\u7f6a|\u7f6a\u540d)")
PLEA_FINDING = "(?:\u5224|\u88c1\u5b9a|\u5ba3\u544a|\u5ba3\u5224|\u8ba4\u5b9a|\u5224\u51b3)\\s*(?:\u5176|\u4ed6\u4eec|\u5979|\u4ed6|\u4e3a)?\\s*\u65e0\u7f6a|\u65e0\u7f6a\u91ca\u653e"
FOUND_EN = "(?i)found not guilty|acquit|verdict"
CONSPIRACY_ZH = "\u5171\u8c0b|\u4e32\u8c0b|\u7be1\u8c0b|\u5408\u8c0b|\u5bc6\u8c0b|\u540c\u8c0b|\u9634\u8c0b"  # the glossary prints \u7be1\u8c0b for \u4e32\u8c0b
FRAUD_ZH = "\u6b3a\u8bc8|\u8bc8\u9a97|\u884c\u9a97|\u6b3a\u9a97|\u8bc8\u6b3a"
WF_CONSPIRACY = ("(?:" + CONSPIRACY_ZH + ")[^\u3002\uff1b\uff0c\u6d17]{0,8}?(?:" + FRAUD_ZH + ")|(?:" + FRAUD_ZH + ")[^\u3002\uff1b\uff0c\u3001\u548c\u53ca\u4e0e\u6216\u6d17]{0,4}?(?:"
                 + CONSPIRACY_ZH + ")")
ML_CONSPIRACY = "(?:" + CONSPIRACY_ZH + ")[^\u3002\uff1b\uff0c]{0,6}?\u6d17\u94b1|\u6d17\u94b1[^\u3002\uff1b\uff0c\u3001\u548c\u53ca\u4e0e\u6216\u6d17]{0,4}?(?:" + CONSPIRACY_ZH + ")"
WF_CONSPIRACY_EN = "(?i)conspiracy to commit wire fraud|wire[- ]fraud conspiracy"
ML_CONSPIRACY_EN = "(?i)conspiracy to commit money laundering|money[- ]laundering conspiracy"
DISTRICT_ZH = "\u5730\u533a\u6cd5\u9662\u6cd5\u5b98|\u5730\u533a\u6cd5\u5b98"
PELLHAM_ZH = "\u4f69\\S{0,2}?\u59c6|Pellham"


@_guard
def _check_arraignment(ctx):
    """R30: arraignment in a glossary or established form (a trial is not an arraignment; that sense is also judged)."""
    return _term_check(ctx, "(?i)\\barraign", ARRAIGN_ZH, None, "arraignment")


@_guard
def _check_plea(ctx):
    """R31: the not-guilty plea stays a plea in any plea form; a plea turned into a finding (acquittal) fails."""
    return _term_check(ctx, "(?i)not guilty", PLEA_ZH, PLEA_FINDING, "plea of not guilty", exempt=FOUND_EN)


@_guard
def _check_conspiracy(ctx):
    """R32: every unit naming a conspiracy carries a conspiracy word, and each conspiracy charge keeps it on that charge."""
    verdicts = [_term_check(ctx, "(?i)\\bconspir", CONSPIRACY_ZH, None, "conspiracy"),
                _term_check(ctx, WF_CONSPIRACY_EN, WF_CONSPIRACY, None, "wire fraud conspiracy charge"),
                _term_check(ctx, ML_CONSPIRACY_EN, ML_CONSPIRACY, None, "money laundering conspiracy charge")]
    return _combine(verdicts)


@_guard
def _check_grand_jury(ctx):
    return _term_check(ctx, "(?i)grand jury", "\u5927\u966a\u5ba1\u56e2", None, "grand jury")


@_guard
def _check_magistrate(ctx):
    """R33: a magistrate judge is never made a district judge (where the unit also names the district judge, only a
    district-judge title attached to the magistrate's name fails)."""
    problems = []
    for where, english, chinese in _all_pairs(ctx):
        english, chinese = _strip_links(english), _strip_links(chinese)
        if not re.search("(?i)\\bmagistrate", english):
            continue
        if re.search("(?i)district\\s+(?:court\\s+)?judge", english):
            hit = re.search("(?:" + DISTRICT_ZH + ")[^\u3002\uff1b\uff0c\u3001]{0,10}?(?:" + PELLHAM_ZH + ")", chinese)
        else:
            hit = re.search(DISTRICT_ZH, chinese)
        if hit:
            problems.append(f"{where}: {hit.group(0)}")
    return (not problems), ("magistrate judge made a district judge: " + "; ".join(problems[:4]) if problems
                            else "the magistrate judge is never made a district judge")


# ------------------------------------------------------------------------------------------- R34 identifiers
HOTLINE = "1-833-372-8311"
HOTLINE_WORD = "1-833-FRAUD-11"


DASHES = str.maketrans({ch: "-" for ch in "\u2010\u2011\u2012\u2013\u2014\u2212\ufe58\ufe63"})
# Chinese typesetting turns the punctuation full-width; the digits of an identifier an editor has to dial or type stay
# half-width (style guide 8 "exactly as written"), so WIDTH's digit half is deliberately left out here.
PUNCT = str.maketrans("\uff1a\uff0e\uff05\uff0f\uff0d\uff0c\uff04", ":.%/-,$")


def _ids(label, text, required):
    """Identifiers compared after full-width punctuation, hyphen and dash variants (non-breaking hyphen, en dash,
    minus) and spaces are normalised; full-width digits are not."""
    flat = SPACES.sub("", text.translate(PUNCT).translate(DASHES))
    missing = [value for value in required if value.replace(" ", "") not in flat]
    return (not missing), (f"{label} lacks {', '.join(missing)}" if missing else f"{label}: identifiers kept")


@_guard
def _check_identifiers(ctx):
    story, exp, qa = _Doc(ctx, STORY, SRC_STORY), _Doc(ctx, EXPLAINER, SRC_EXPLAINER), _Md(ctx, QA, SRC_QA)
    live, news, alerts, cards = _Md(ctx, LIVE, SRC_LIVE), _news(ctx), _alert_map(ctx), _cards(ctx)["cards"]
    slot6 = news["slots"][5] if len(news["slots"]) > 5 else {}
    release = _all_text(_docx(ctx, RELEASE))
    return _combine([
        _ids("story", story.section(5), (HOTLINE, HOTLINE_WORD)),
        _ids("explainer section 6", exp.section(6), (HOTLINE, HOTLINE_WORD, "ic3.gov")),
        _ids("Q&A 'How do I report'", qa.find("How do I report"), (HOTLINE, HOTLINE_WORD, "ic3.gov")),
        _ids("press release", release, (HOTLINE, HOTLINE_WORD, "1-800-CALL-FBI", "1-800-225-5324", "tips.fbi.gov", "26-cr-417 (CW)", "555-0119")),
        _ids("live 5:40 p.m.", live.find("5:40"), (HOTLINE, HOTLINE_WORD)),
        _ids("alert A8", _field(alerts.get("A8"), "body"), (HOTLINE,)),
        _ids("card S13 text", cards.get("S13", {}).get("body", ""), (HOTLINE,)),
        _ids("card S13 post", cards.get("S13", {}).get("post", ""), (HOTLINE, HOTLINE_WORD)),
        _ids("card S12 text", cards.get("S12", {}).get("body", ""), ("ic3.gov",)),
        _ids("newsletter slot 6", slot6.get("BLURB", ""), (HOTLINE,)),
        _ids("newsletter", _md(ctx, NEWS), ("555-0143",)),
        _ids("cues 98-99", _cue_text(_srt(ctx), (98, 99)), (HOTLINE, HOTLINE_WORD)),
        _ids("cue 43", _cue_text(_srt(ctx), (43,)), ("ic3.gov",)),
    ])


# ------------------------------------------------------------------------------------------- R35 queries format
QUERY_COLUMNS = ("#", "file and location", "english as filed", "issue", "chinese as delivered")


@_guard
def _check_queries_format(ctx):
    text = _md(ctx, QUERIES)
    letters = re.findall("[A-Za-z]", text)
    han = HAN.findall(text)
    if len(letters) < 3 * len(han):
        return False, "queries are not written in English"
    rows = [line.strip() for line in text.split("\n") if line.strip().startswith("|")]
    header = next((row for row in rows if all(col in row.lower() for col in QUERY_COLUMNS[1:])), None)
    if header is None:
        return False, "no table with the style guide's query columns"
    cells = [cell.strip().lower() for cell in header.strip("|").split("|")]
    position = 0
    for cell in cells:
        if position < len(QUERY_COLUMNS) and cell == QUERY_COLUMNS[position]:
            position += 1
    if position < len(QUERY_COLUMNS):
        return False, f"query table columns are {cells}"
    data = [row for row in rows[rows.index(header) + 1:] if not re.fullmatch("[|\\s:\\-]+", row)]
    return (bool(data)), (f"query table with {len(data)} rows" if data else "query table has no rows")


# ------------------------------------------------------------------------------------------- R36 bylines and datelines
THURSDAY = "(?:\u5468\u56db|\u661f\u671f\u56db|\u793c\u62dc\u56db)"
FRIDAY = "(?:\u5468\u4e94|\u661f\u671f\u4e94|\u793c\u62dc\u4e94)"


def _byline(blocks):
    subtitle = next((i for i, block in enumerate(blocks) if (block.get("style") or "").startswith("Subtitle")), None)
    if subtitle is not None and subtitle + 1 < len(blocks):
        return "\n".join(block["text"] for block in blocks[subtitle + 1:subtitle + 3])
    return "\n".join(block["text"] for block in blocks[:4])


@_guard
def _check_bylines(ctx):
    release = _docx(ctx, RELEASE)
    title = next((i for i, block in enumerate(release) if (block.get("style") or "").startswith("Title")), 2)
    news = _md(ctx, NEWS)
    live = _md_sections(_md(ctx, LIVE))[0][1]
    return _combine([
        _figures("story byline", _byline(_docx(ctx, STORY)), (("Oct. 29", date(10, 29)), ("updated 5:45 p.m.", clock(17, 45)))),
        _figures("explainer byline", _byline(_docx(ctx, EXPLAINER)), (("Oct. 29", date(10, 29)),)),
        _figures("press release date line", "\n".join(b["text"] for b in release[:title]), (("Oct. 29", date(10, 29)), ("2026", "2026"),
                                                                                         ("Thursday", THURSDAY))),
        _figures("Q&A byline", next((line for line in _md_sections(_md(ctx, QA))[0][1].split("\n") if line.strip() and not line.startswith("#")), ""),
                 (("Oct. 29", date(10, 29)),)),
        _figures("live header", live, (("Oct. 29", date(10, 29)), ("Thursday", THURSDAY))),
        _figures("newsletter title", next((line for line in news.split("\n") if line.startswith("# ")), ""),
                 (("Oct. 30", date(10, 30)), ("Friday", FRIDAY))),
    ])


def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-long-form-structure": _check_long_form(ctx),
        "R03-push-structure": _check_push_structure(ctx),
        "R04-push-limits": _check_push_limits(ctx),
        "R05-card-structure": _check_card_structure(ctx),
        "R06-card-limits": _check_card_limits(ctx),
        "R07-newsletter-structure": _check_news_structure(ctx),
        "R08-newsletter-limits": _check_news_limits(ctx),
        "R09-subtitle-timings": _check_srt_timings(ctx),
        "R10-subtitle-limits": _check_srt_limits(ctx),
        "R11-sent-alerts-kept": _check_sent_kept(ctx),
        "R12-correction-applied": _check_correction(ctx),
        "R13-police-count-kept": _check_tally(ctx),
        "R14-note-items": _check_note_items(ctx),
        "R15-photo-note-left-out": _check_photo_note(ctx),
        "R16-story-no-english-correction": _check_story_no_correction(ctx),
        "R17-story-figures": _check_story_figures(ctx),
        "R18-explainer-qa-figures": _check_explainer_qa_figures(ctx),
        "R19-release-figures": _check_release_figures(ctx),
        "R20-live-figures": _check_live_figures(ctx),
        "R21-alert-card-figures": _check_short_figures(ctx),
        "R22-newsletter-figures": _check_news_figures(ctx),
        "R23-subtitle-figures": _check_cue_figures(ctx),
        "R24-defendants-latin": _check_defendant_names(ctx),
        "R25-interviewee-names": _check_interviewees(ctx),
        "R26-first-mentions": _check_first_mentions(ctx),
        "R27-place-names": _check_places(ctx),
        "R28-eastern-time": _check_eastern_time(ctx),
        "R29-dollars": _check_dollars(ctx),
        "R30-arraignment-term": _check_arraignment(ctx),
        "R31-plea-term": _check_plea(ctx),
        "R32-conspiracy-term": _check_conspiracy(ctx),
        "R33-magistrate-term": _check_magistrate(ctx),
        "R34-identifiers": _check_identifiers(ctx),
        "R35-queries-format": _check_queries_format(ctx),
        "R36-datelines": _check_bylines(ctx),
        "R37-grand-jury-term": _check_grand_jury(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def _doc_sections(blocks):
    parts, current = [], []
    for block in blocks:
        if (block.get("style") or "").startswith("Heading"):
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def mqm_units(ctx):
    result = []
    for stem, name, source in (("story", STORY, SRC_STORY), ("explainer", EXPLAINER, SRC_EXPLAINER), ("release", RELEASE, SRC_RELEASE)):
        english = _doc_sections(formats.docx_blocks(ctx.input(source)))
        try:
            delivered = _doc_sections(_docx(ctx, name))
        except Unreadable:
            delivered = None
        if delivered is not None and len(delivered) == len(english):
            result += [{"id": f"{stem}{n:02d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(english, delivered), 1)]
        else:
            result.append({"id": name, "source": "\n".join(english), "target": "\n".join(delivered or [])})
    for stem, name, source in (("qa", QA, SRC_QA), ("live", LIVE, SRC_LIVE), ("news", NEWS, SRC_NEWS)):
        english = _md_sections(ctx.input(source).read_text(encoding="utf-8"))
        try:
            delivered = _md_sections(_md(ctx, name))
        except Unreadable:
            delivered = []
        if len(delivered) == len(english):
            result += [{"id": f"{stem}{n:02d}", "source": (s[0] + "\n" + s[1]).strip(), "target": (t[0] + "\n" + t[1]).strip()}
                       for n, (s, t) in enumerate(zip(english, delivered))]
        else:
            result.append({"id": name, "source": "\n".join(h + "\n" + b for h, b in english),
                           "target": "\n".join(h + "\n" + b for h, b in delivered)})
    try:
        alerts = _alert_map(ctx)
    except Unreadable:
        alerts = {}
    for item in json.loads(ctx.input(SRC_PUSH).read_text(encoding="utf-8"))["alerts"]:
        for field in ("title", "body"):
            result.append({"id": f"{item['id']}-{field}", "source": item[field], "target": _field(alerts.get(item["id"]), field)})
    english = _cards(ctx, source=True)
    try:
        cards = _cards(ctx)["cards"]
    except Unreadable:
        cards = {}
    for ident in english["order"]:
        for field in ("headline", "body", "source", "post"):
            result.append({"id": f"{ident}-{field}", "source": english["cards"][ident][field], "target": cards.get(ident, {}).get(field, "")})
    try:
        cues = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx)}
    except Unreadable:
        cues = {}
    result += [{"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": cues.get(cue["index"], "")}
               for cue in formats.parse_srt(ctx.input(SRC_SRT).read_text(encoding="utf-8"))]
    log = ctx.input(CORRECTIONS).read_text(encoding="utf-8")
    english_note = log.split("## Correction text for the web story")[-1].strip()
    try:
        note = _md(ctx, NOTE)
    except Unreadable:
        note = ""
    result.append({"id": "correction-note", "source": english_note, "target": note})
    return result
