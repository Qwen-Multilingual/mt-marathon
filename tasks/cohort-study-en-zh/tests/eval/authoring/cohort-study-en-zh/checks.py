"""Deterministic checks and MQM unit alignment for cohort-study-en-zh.

Limits follow desk/style-guide.en.md section 8 and are implemented once here (push_units, card_units, x_weight,
srt_problems); build.py enforces the same limits on the golden package and the alternatives. Non-ASCII characters in
string literals are written as escapes (the readable source is kept by the author in the task's scratch folder).
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

STORY = "main-story.zh-CN.docx"
EXPLAINER = "explainer.zh-CN.docx"
QA = "reader-qa.zh-CN.md"
PUSH = "push-alerts.zh-CN.json"
CARDS = "social-cards.zh-CN.xlsx"
SRT = "interview-video.zh-CN.srt"
NOTE = "correction-note.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (STORY, EXPLAINER, QA, PUSH, CARDS, SRT, NOTE, QUERIES)
SRC_STORY = "story/main-story.en.docx"
SRC_EXPLAINER = "story/explainer.en.docx"
SRC_QA = "story/reader-qa.en.md"
SRC_PUSH = "alerts/push-alerts.en.json"
SRC_CARDS = "social/social-cards.en.xlsx"
SRC_SRT = "video/interview-video.en.srt"
SENT_LOG = "desk/sent-log.zh-CN.json"
CORRECTIONS = "desk/corrections-log.en.md"

# ------------------------------------------------------------------------------------------- limits (style guide 8)
PUSH_LIMITS = {"title": 40, "body": 110}
CARD_LIMITS = {"headline": 13, "body": 64, "source": 28}
POST_LIMIT = 280
SRT_LINE = 16
SRT_LINES = 2
SRT_CPS = 9
CARD_COLUMNS = {"id": 1, "time": 2, "headline": 3, "body": 4, "source": 5, "post": 6}


def push_units(text):
    """Style guide 8.1: printable ASCII (letters, digits, half-width punctuation, space) 1 unit; any other character 2."""
    return sum(0 if ch in "\n\r" else (1 if " " <= ch <= "~" else 2) for ch in text)


def card_units(text):
    """Style guide 8.2: printable ASCII 0.5 unit; Chinese characters, full-width punctuation and other characters 1."""
    return sum(0.0 if ch in "\n\r" else (0.5 if " " <= ch <= "~" else 1.0) for ch in text)


X_RANGES = ((0, 4351), (8192, 8205), (8208, 8223), (8242, 8247))
URL = re.compile("https?://[\x21-\x7e]+")


def _x_chars(text):
    return sum(1 if any(low <= ord(ch) <= high for low, high in X_RANGES) else 2 for ch in text)


def x_weight(text):
    """Style guide 8.2 / X's twitter-text v3 weighting: listed ranges weigh 1, everything else 2, each link 23."""
    total, position = 0, 0
    for match in URL.finditer(text):
        total += _x_chars(text[position:match.start()]) + 23
        position = match.end()
    return total + _x_chars(text[position:])


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0f\uff0d\uff0c", "0123456789:.%/-,")
SPACES = re.compile("[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]+")


def _norm(text):
    """Full-width digits and signs to ASCII, every kind of space removed, thousands separators removed."""
    text = SPACES.sub("", text.translate(WIDTH))
    return re.sub("(?<=\\d)[,\u2009](?=\\d{3}(?!\\d))", "", text)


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
        raise Unreadable(f"{path.name} cannot be read as DOCX: {type(exc).__name__}") from None


def _md(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return path.read_text(encoding="utf-8-sig")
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


def _alert_map(ctx):
    return {item.get("id"): item for item in _alerts(ctx)}


def _field(item, field):
    value = (item or {}).get(field)
    return value if isinstance(value, str) else ""


def _cards(ctx, source=False):
    """{card id: {field: text}} from the Cards sheet (first sheet if no sheet is called Cards), plus the header row."""
    path = _path(ctx, SRC_CARDS if source else CARDS, source)
    try:
        import openpyxl

        workbook = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as XLSX: {type(exc).__name__}") from None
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
    headers = [sheet.cell(row=1, column=col).value for col in range(1, 7)]
    return {"cards": cards, "order": order, "sheets": list(workbook.sheetnames), "headers": headers}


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


def _body(blocks):
    """Body paragraphs: Normal paragraphs after the byline (Title, Subtitle and headings excluded)."""
    return [block["text"] for block in blocks
            if block["loc"].startswith("p") and not (block.get("style") or "").startswith(("Title", "Subtitle", "Heading"))]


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


def _cue_text(cues, numbers):
    by_number = {cue["index"]: cue for cue in cues}
    return "\n".join(" ".join(by_number[n]["lines"]) for n in numbers if n in by_number)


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
    """An integer in digits (thousands separators already removed by _norm), or a Chinese numeral for 1-99."""
    alts = [NB + str(n) + NA]
    if chinese and 1 <= n <= 99:
        alts.append(cn(n))
    return "(?:" + "|".join(alts) + ")"


def pct(n):
    """n percent: n% / n\uff05 / \u767e\u5206\u4e4bn."""
    return "(?:" + NB + str(n) + "[%\uff05]|\u767e\u5206\u4e4b(?:" + str(n) + "|" + cn(n).replace(CNB, "").replace(CNA, "") + ")" + CNA + ")"


PCT40 = "(?:" + NB + "40[%\uff05]|\u767e\u5206\u4e4b(?:40|\u56db\u5341)|\u56db\u6210)"
PCT20 = "(?:" + NB + "20[%\uff05]|\u767e\u5206\u4e4b(?:20|\u4e8c\u5341)|[\u4e24\u4e8c]\u6210)"
NOON = "(?:" + num(12) + "(?:\u70b9|\u65f6)|12:00|\u4e2d\u5348|\u6b63\u5348)"
CORRECTED = "(?:" + PCT20 + "|" + pct(21) + ")"  # the corrected figure: about 20 percent (HR 1.21 also accepted)
SIXTEEN_17 = "(?:" + num(16) + ".{0,4}" + num(17) + "|\u5341\u516d\u4e03)"  # 16 to 17 percent, also \u767e\u5206\u4e4b\u5341\u516d\u4e03
THOUSAND = "(?:" + NB + "1000" + NA + "|\u5343)"


def _has(text, pattern):
    return re.search(pattern, text) is not None


def _figures(label, text, required):
    norm = _norm(text)
    missing = [name for name, pattern in required if not _has(norm, pattern)]
    if missing:
        return False, f"{label} lacks {', '.join(missing[:4])}"
    return True, f"{label}: figures present"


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
    return (not problems), ("; ".join(problems) if problems else "all eight deliverables open")


# ------------------------------------------------------------------------------------------- R02 long-form structure
def _styles(blocks, prefix):
    return [block for block in blocks if (block.get("style") or "").startswith(prefix)]


@_guard
def _check_long_form(ctx):
    verdicts = []
    for name, source in ((STORY, SRC_STORY), (EXPLAINER, SRC_EXPLAINER)):
        english, chinese = _docx(ctx, source, source=True), _docx(ctx, name)
        heads_en, heads_zh = len(_styles(english, "Heading")), len(_styles(chinese, "Heading"))
        ok = heads_en == heads_zh and len(_styles(chinese, "Title")) == 1 and len(_styles(chinese, "Subtitle")) == 1
        verdicts.append((ok, f"{name}: {heads_zh} subheads for {heads_en}, title and subtitle styled" if ok else
                         f"{name}: {heads_zh} subheads for {heads_en} or title/subtitle not styled"))
    english, chinese = _md(ctx, SRC_QA, source=True), _md(ctx, QA)
    count_en = len([line for line in english.split("\n") if line.startswith("## ")])
    count_zh = len([line for line in chinese.replace("\r\n", "\n").split("\n") if line.startswith("## ")])
    title = any(line.startswith("# ") for line in chinese.split("\n"))
    verdicts.append((count_en == count_zh and title, f"{QA}: {count_zh} questions for {count_en}" + ("" if title else ", no title")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R04 push alerts
HAN = re.compile("[\u4e00-\u9fff]")


@_guard
def _check_push_structure(ctx):
    english, chinese = _alerts(ctx, source=True), _alerts(ctx)
    if [item.get("id") for item in chinese] != [item["id"] for item in english]:
        return False, "alert ids or order differ from the English file"
    problems = []
    # 1.2.1 (hv-r2): style guide 8.1 translates only title and body, so a translated top-level _note fails; a dropped note
    # passes (style guide 10: notes are not carried).
    note = _json(ctx, PUSH).get("_note")
    if isinstance(note, str) and HAN.search(note):
        problems.append("the top-level _note is translated")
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
    return (not problems), ("; ".join(problems[:4]) if problems else "cards with the English ids, times and links")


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


# ------------------------------------------------------------------------------------------- R07-R08 subtitles
@_guard
def _check_srt_timings(ctx):
    source, cues = _srt(ctx, source=True), _srt(ctx)
    if [cue["index"] for cue in cues] != [cue["index"] for cue in source]:
        return False, f"{len(cues)} cues; the English has cues 1..{len(source)}"
    changed = [cue["index"] for cue, want in zip(cues, source) if (cue["start"], cue["end"]) != (want["start"], want["end"])]
    if changed:
        return False, f"cue {changed[0]} retimed ({len(changed)} cues)"
    return True, f"{len(cues)} cues with the English numbers and timings"


STOPS = re.compile("[\uff0c\u3002]|,|(?<!\\d)\\.|\\.(?!\\d)")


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
    import openpyxl

    out_dir = Path(out_dir)
    alerts = json.loads((out_dir / PUSH).read_text(encoding="utf-8"))["alerts"]
    sheet = openpyxl.load_workbook(out_dir / CARDS)["Cards"]
    cards = {str(sheet.cell(row=row, column=1).value): {field: str(sheet.cell(row=row, column=col).value or "")
                                                        for field, col in CARD_COLUMNS.items()}
             for row in range(2, sheet.max_row + 1)}
    cues = formats.parse_srt((out_dir / SRT).read_text(encoding="utf-8"))
    return push_problems(alerts) + card_problems(cards) + srt_problems(cues)


# ------------------------------------------------------------------------------------------- R09 sent items
@_guard
def _check_sent_kept(ctx):
    sent = _json(ctx, SENT_LOG, source=True)["items"]
    alerts = _alert_map(ctx)
    problems = []
    english = {item.get("id") for item in _alerts(ctx, source=True)}
    for item in [item for item in sent if item["id"] in english]:  # the web brief W1 is not an alert
        got = alerts.get(item["id"])
        for field in ("title", "body"):
            if _field(got, field).strip() != item[field]:
                problems.append(f"{item['id']} {field} differs from the text sent at {item['sent']}")
    return (not problems), ("; ".join(problems) if problems else "A1 and A2 exactly as sent")


# Closing on-screen cues (1.1.0: data cards 99-106 inserted before them).
CUE_PUBLISHED, CUE_CHAT = 107, 108


# ------------------------------------------------------------------------------------------- R10-R11 correction
ALERT_CONTEXT = "\u63a8\u9001|\u5feb\u8baf|\u63d0\u9192|\u63d0\u793a|\u901a\u77e5|\u8b66\u62a5|\u6d88\u606f|\u9996\u6761|\u7b2c\u4e00\u6761|[Aa]lert"


@_guard
def _check_correction(ctx):
    verdicts = []
    cards = _cards(ctx)["cards"]
    s07 = _norm(cards.get("S07", {}).get("body", ""))
    if _has(s07, PCT40) or not _has(s07, CORRECTED):
        verdicts.append((False, "card S07 does not give about 20 percent"))
    for ident, card in cards.items():
        if any(_has(_norm(card[field]), PCT40) for field in ("headline", "body", "source", "post")):
            verdicts.append((False, f"card {ident} gives 40 percent"))
    alerts = _alert_map(ctx)
    sent = {item["id"] for item in _json(ctx, SENT_LOG, source=True)["items"]}
    for ident in [ident for ident in alerts if ident not in sent]:
        if _has(_norm(_field(alerts.get(ident), "title") + _field(alerts.get(ident), "body")), PCT40):
            verdicts.append((False, f"alert {ident} gives 40 percent"))
    story = _norm(_all_text(_docx(ctx, STORY)))
    if _has(story, PCT40):
        verdicts.append((False, "the story gives 40 percent"))
    for paragraph in _body(_docx(ctx, EXPLAINER)):
        norm = _norm(paragraph)
        if _has(norm, PCT40) and not ("\u5e74\u9f84" in norm or "\u6027\u522b" in norm):
            verdicts.append((False, "the explainer gives 40 percent outside the age-and-sex model"))
    for heading, body in _md_sections(_md(ctx, QA)):
        norm = _norm(heading + "\n" + body)
        if _has(norm, PCT40) and not re.search(ALERT_CONTEXT, norm):
            verdicts.append((False, "the Q&A gives 40 percent outside the answer on the first alert"))
    return _combine(verdicts or [(True, "about 20 percent in S07; no 40 percent in unpublished units")])


@_guard
def _check_lookalikes(ctx):
    verdicts = []
    explainer = [_norm(p) for p in _body(_docx(ctx, EXPLAINER))]
    found = any(_has(p, PCT40) and ("\u5e74\u9f84" in p or "\u6027\u522b" in p) for p in explainer)
    verdicts.append((found, "explainer keeps close to 40 percent for the age-and-sex model" if found else
                     "explainer lost the close-to-40-percent figure of the age-and-sex model"))
    found = any(_has(_norm(heading + "\n" + body), PCT40) and re.search(ALERT_CONTEXT, heading + body)
                for heading, body in _md_sections(_md(ctx, QA)))
    verdicts.append((found, "Q&A answer on the first alert keeps nearly 40 percent" if found else
                     "Q&A answer on the first alert lost nearly 40 percent"))
    cues = _srt(ctx)
    forty = "(?:" + NB + "40" + NA + "|\u56db\u5341|\u56db\u6210)"
    for numbers in ((20, 21), (24, 25)):
        found = _has(_norm(_cue_text(cues, numbers)), forty)
        verdicts.append((found, f"cues {numbers[0]}-{numbers[1]} keep forty" if found else f"cues {numbers[0]}-{numbers[1]} lost forty"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R12 correction note items
A1_TIME = "(?:4:14|16:14|4\u70b914|16\u70b914|4\u65f614|16\u65f614)"


@_guard
def _check_note_items(ctx):
    text = _md(ctx, NOTE)
    lines = [line.strip() for line in text.replace("\r\n", "\n").split("\n") if line.strip()]
    if not lines or "\u66f4\u6b63" not in lines[0]:
        return False, "the note does not open with the heading \u66f4\u6b63"
    norm = _norm(text)
    problems = []
    if not _has(norm, A1_TIME):
        problems.append("no sending time of A1 (4:14 p.m. ET)")
    if not _has(norm, PCT40) or not _has(norm, CORRECTED):
        problems.append("does not give both the published and the corrected figure")
    return (not problems), ("; ".join(problems) if problems else "note headed \u66f4\u6b63, gives A1 at 4:14 p.m. with both figures")


# ------------------------------------------------------------------------------------------- R14 note to graphics
NOTE_MARKS = re.compile("benji|odile|graphics|icon chart|\u672c\u5409|\u5965\u8fea\u5c14|\u56fe\u8868|\u7f8e\u7f16|\u56fe\u6807|\u6210\u56fe|\u81f4\u56fe", re.I)


@_guard
def _check_graphics_note(ctx):
    text = _all_text(_docx(ctx, STORY))
    match = NOTE_MARKS.search(text)
    return (match is None), (f"story carries the note to graphics ({match.group(0)!r})" if match else "note to graphics left out")


# ------------------------------------------------------------------------------------------- R17, R40 long-form figures
def _range(a, b):
    return "(?:" + num(a) + "(?:\u5c81)?\\s*(?:\u81f3|\u5230|~|\uff5e|-|\uff0d|\u2014|\u2013)\\s*" + num(b) + ")"


# 1.2.1 (hv-r2): long-form items may also write 88,912 as 8\u4e078912 and about 89,000 as 8\u4e079\u5343 (style guide 7 allows \u4e07 there).
LONG_88912 = NB + "88912" + NA + "|8\\.8912\u4e07|" + NB + "8\u4e078912" + NA
STORY_FIGURES = (
    ("88,912", LONG_88912), ("3,975", NB + "3975" + NA), ("12.4 years", "12\\.4"),
    ("21 percent", pct(21)), ("9 percent", pct(9)), ("39 per 1,000", num(39)), ("47 per 1,000", num(47)),
    ("eight additional", num(8)), ("11 percent", pct(11)), ("6 percent", pct(6)), ("16 to 17 percent", SIXTEEN_17),
    ("2 percent", pct(2)), ("2010-2013", "2010.{0,3}2013"), ("50 to 79", _range(50, 79)), ("2023", "2023"),
)
EXPLAINER_FIGURES = (
    ("89,000", NB + "89000" + NA + "|8\\.9\u4e07|" + NB + "8\u4e07(?:9\u5343|9000" + NA + ")"), ("39 per 1,000", num(39)), ("47 per 1,000", num(47)),
    ("0.8 percentage points", "0\\.8"), ("1.21", "1\\.21"), ("21 percent", pct(21)), ("16 to 17 percent", SIXTEEN_17),
    ("2 percent", pct(2)), ("2010-2013", "2010.{0,3}2013"), ("50 to 79", _range(50, 79)), ("2015", "2015"),
    ("50% in the NIH example", pct(50)), ("1% in the NIH example", pct(1)),
)
QA_FIGURES = (
    ("88,912", LONG_88912), ("50 to 79", _range(50, 79)), ("39 per 1,000", num(39)),
    ("47 per 1,000", num(47)), ("2 percent", pct(2)), ("300 questions", NB + "300" + NA), ("911", NB + "911" + NA),
    ("Nov. 5", "11\u67085\u65e5"),
)


@_guard
def _check_story_figures(ctx):
    return _figures("story", "\n".join(_body(_docx(ctx, STORY))), STORY_FIGURES)


@_guard
def _check_explainer_qa_figures(ctx):
    return _combine([_figures("explainer", "\n".join(_body(_docx(ctx, EXPLAINER))), EXPLAINER_FIGURES),
                     _figures("Q&A", _md(ctx, QA), QA_FIGURES)])


# ------------------------------------------------------------------------------------------- R18 short-unit figures
TWO = num(2)
ALERT_FIGURES = {
    "A3": (("47", num(47)), ("39", num(39)), ("1,000", THOUSAND), ("12 years", num(12))),
    "A4": (("88,912", NB + "88912" + NA + "|8\\.8912\u4e07"), ("50 to 79", _range(50, 79)), ("20 percent", PCT20), ("2+", TWO)),
    "A6": (("2 percent", pct(2)),),
    "A7": (("12 p.m.", NOON),),
    "A8": (("6 percent", pct(6)), ("one daily", "(?:\u4e00|1)(?:\u4efd|\u676f|\u74f6|\u7f50|\u542c)")),
}
CARD_FIGURES = {
    ("S01", "body"): (("50", num(50)), ("2+", TWO), ("12 years", num(12)), ("20 percent", PCT20)),
    ("S02", "body"): (("39", num(39)), ("47", num(47)), ("1,000", THOUSAND), ("12 years", num(12))),
    ("S02", "post"): (("20 percent", PCT20), ("8 strokes", num(8)), ("1,000", THOUSAND), ("12 years", num(12))),
    ("S03", "body"): (("88,912", NB + "88912" + NA + "|8\\.8912\u4e07"), ("50 to 79", _range(50, 79)), ("9 states", num(9)), ("2 percent", pct(2))),
    ("S03", "post"): (("50 to 79", _range(50, 79)), ("2 percent", pct(2))),
    ("S09", "body"): (("6 percent", pct(6)),),
    ("S10", "body"): (("12 p.m.", NOON),),
    ("S12", "body"): (("2023", "2023"),),
    ("S13", "body"): (("3 years", num(3)), ("16 to 17 percent", SIXTEEN_17), ("2+", TWO)),
    ("S15", "body"): (("65", num(65)),),
}


@_guard
def _check_short_figures(ctx):
    verdicts = []
    alerts = _alert_map(ctx)
    for ident, required in ALERT_FIGURES.items():
        verdicts.append(_figures(f"alert {ident}", _field(alerts.get(ident), "body"), required))
    cards = _cards(ctx)["cards"]
    for (ident, field), required in CARD_FIGURES.items():
        verdicts.append(_figures(f"card {ident} {field}", cards.get(ident, {}).get(field, ""), required))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R19 subtitle figures
CUE_FIGURES = (
    ((3, 4, 5, 6), (("20 percent", PCT20), ("twelve years", num(12)))),
    ((7,), (("50 to 79", _range(50, 79)),)),
    ((8,), (("89,000", NB + "89000" + NA + "|8\\.9\u4e07|\u516b\u4e07\u4e5d"), ("nine states", num(9)))),
    ((15, 16), (("39", num(39)), ("thousand", THOUSAND), ("twelve years", num(12)))),
    ((17,), (("47", num(47)),)),
    ((18,), (("eight", num(8)),)),
    ((22, 23), (("about twenty", PCT20 + "|" + NB + "20" + NA + "|\u4e8c\u5341"),)),
    ((40, 41), (("two percent", pct(2)),)),
    ((43, 44), (("six percent", pct(6)),)),
    ((47,), (("three years", num(3)),)),
    ((50,), (("16 and 17 percent", SIXTEEN_17),)),
    ((56,), (("2010", "2010"),)),
    ((78,), (("two percent", pct(2)),)),
    ((81,), (("sixty-five", num(65)),)),
    ((107,), (("Nov. 3, 2026", "2026.{0,2}11.{0,2}3"),)),
    ((108,), (("Nov. 5", "11\u67085\u65e5"), ("12 p.m.", NOON))),
)


@_guard
def _check_cue_figures(ctx):
    cues = _srt(ctx)
    return _combine([_figures(f"cues {numbers[0]}-{numbers[-1]}" if len(numbers) > 1 else f"cue {numbers[0]}",
                              _cue_text(cues, numbers), required) for numbers, required in CUE_FIGURES])


# ------------------------------------------------------------------------------------------- R20 first mentions
STORY_NAMES = ("Teodora Brannigan", "Simon Okerlund", "Harriet Ndiaye-Collins", "Varden State University", "Tallgrass Study",
               "Journal of Vascular Population Health", "Morrow Valley Medical Center", "Halvard Nutrition")
# Vanderbilt University (\u8303\u5fb7\u5821\u5927\u5b66) and NCCIH have established Chinese names (style guide 4), so their English is optional.
EXPLAINER_NAMES = ("Josephine Briggs", "Russell Rothman", "Simon Okerlund", "NIH News in Health", "Tallgrass Study")
QA_NAMES = ("Teodora Brannigan", "Simon Okerlund", "Harriet Ndiaye-Collins", "Varden State University", "Tallgrass Study",
            "Journal of Vascular Population Health", "Morrow Valley Medical Center", "Halvard Nutrition")
METRIC = "355"


def _latin(text):
    return re.sub("[\\s\u00a0\\-\u2010\u2011\u2013\u2014]+", " ", text).lower()


def _names(label, text, names):
    flat = _latin(text)
    missing = [name for name in names if _latin(name) not in flat]
    return (not missing), (f"{label} lacks the English name {missing[0]!r}" + (f" and {len(missing) - 1} more" if len(missing) > 1 else "")
                           if missing else f"{label}: English names given")


# 1.2.1 (hv-r2): style guide 4 puts the English name at the first mention, so placement is checked too. The Chinese word
# right before the first '\uff08English name\uff09' (its last Han characters; middle dots and quotation marks ignored) must not
# occur earlier in the item's body text (Word files without Title, Subtitle and headings; the Q&A without '#' lines).
# Review fix: trailing title words (\u535a\u58eb, \u6559\u6388, \u533b\u751f, \u533b\u5e08) are dropped first and the last four Han characters are
# compared, so a shared title or a three-character tail of another name is not taken for an earlier mention.
PLACED_NAMES = ("Teodora Brannigan", "Simon Okerlund", "Harriet Ndiaye-Collins", "Tallgrass Study", "Varden State University",
                "Morrow Valley Medical Center", "Halvard Nutrition", "Josephine Briggs", "Russell Rothman")
NAME_MARKS = re.compile("[\u00b7\u30fb\u2027\u2022\u201c\u201d\u2018\u2019\"'\u300c\u300d\u300e\u300f]")
HAN_BEFORE = re.compile("([\u4e00-\u9fff]+)[^\u4e00-\u9fffA-Za-z0-9]{0,2}$")
TITLE_TAIL = re.compile("(?:\u535a\u58eb|\u6559\u6388|\u533b\u751f|\u533b\u5e08)+$")


def late_names(text, names=PLACED_NAMES):
    """English names whose parenthesis follows a later mention of the name, not its first one."""
    text = NAME_MARKS.sub("", text)
    late = []
    for name in names:
        words = "[\\s\\-\u2010\u2011\u2013]*".join(re.escape(word) for word in re.split("[\\s\\-]+", name))
        match = re.search("[\uff08(]\\s*" + words, text, re.I)
        if match is None:
            continue
        before = text[:match.start()]
        word = HAN_BEFORE.search(before)
        if not word:
            continue
        stem = TITLE_TAIL.sub("", word.group(1)) or word.group(1)
        if stem[-4:] in before[:word.start(1)]:
            late.append(name)
    return late


def _qa_body(text):
    return "\n".join(line for line in text.replace("\r\n", "\n").split("\n") if not line.startswith("#"))


@_guard
def _check_first_mentions(ctx):
    story_blocks, explainer_blocks = _docx(ctx, STORY), _docx(ctx, EXPLAINER)
    story = _all_text(story_blocks)
    explainer = _all_text(explainer_blocks)
    qa = _md(ctx, QA)
    verdicts = [_names("story", story, STORY_NAMES), _names("explainer", explainer, EXPLAINER_NAMES), _names("Q&A", qa, QA_NAMES)]
    for label, body in (("story", "\n".join(_body(story_blocks))), ("explainer", "\n".join(_body(explainer_blocks))),
                        ("Q&A", _qa_body(qa))):
        late = late_names(body)
        if late:
            verdicts.append((False, f"{label} gives the English name {late[0]!r} after its first mention"))
    for label, text in (("story", story), ("Q&A", qa)):
        ok = METRIC in _norm(text)
        verdicts.append((ok, f"{label} gives the metric serving" if ok else f"{label} lacks the metric equivalent of 12 fl oz"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R41 queries format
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


# =========================================================================================== round 2 (R43-R54)
# Section readers: a long-form section is read by heading index when the Chinese file has the English number of
# sections; otherwise the whole file is read, so a structural change stays R02's failure, not a figure failure.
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


def _subtitle(blocks):
    styled = [block["text"] for block in blocks if (block.get("style") or "").startswith("Subtitle")]
    return "\n".join(styled) if styled else "\n".join(block["text"] for block in blocks[:2])


class _Doc:
    """One long-form deliverable with its English counterpart, read section by section."""

    def __init__(self, ctx, name, source):
        self.blocks = _docx(ctx, name)
        english = _blocks_sections(_docx(ctx, source, source=True))
        chinese = _blocks_sections(self.blocks)
        self.whole = "\n".join(chinese)
        self.parts = chinese if len(chinese) == len(english) else None

    def section(self, index):
        return self.parts[index] if self.parts else self.whole


class _QA:
    def __init__(self, ctx):
        self.english = _md_sections(_md(ctx, SRC_QA, source=True))
        self.chinese = _md_sections(_md(ctx, QA))
        self.whole = "\n".join(h + "\n" + b for h, b in self.chinese)

    def section(self, english_heading):
        index = next(i for i, (heading, _) in enumerate(self.english) if heading.startswith(english_heading))
        if len(self.chinese) != len(self.english):
            return self.whole
        heading, body = self.chinese[index]
        return heading + "\n" + body


def _sent_ids(ctx):
    return {item["id"] for item in _json(ctx, SENT_LOG, source=True)["items"]}


def _strip_links(text):
    return URL.sub(" ", text)


# ------------------------------------------------------------------------------------------- R43 Eastern Time
# 1.2.0: \u4e1c\u90e8\u6807\u51c6\u65f6 without \u95f4 also passes (\u7f8e\u56fd\u4e1c\u90e8... was already covered). The times fall on 3-5 November 2026,
# after daylight time ended, so \u4e1c\u90e8\u590f\u4ee4\u65f6(\u95f4) is not added. 1.2.1 (hv-r2): EDT no longer passes, and a daylight-time label
# (\u590f\u4ee4, EDT) in a listed unit fails even beside an accepted marker (\u7f8e\u56fd\u4e1c\u90e8\u590f\u4ee4\u65f6\u95f4 misstates the time by an hour).
ET = "\u7f8e\u4e1c|\u7f8e\u56fd\u4e1c\u90e8|\u4e1c\u90e8\u65f6\u95f4|\u4e1c\u90e8\u6807\u51c6\u65f6|\u4e1c\u5cb8\u65f6\u95f4|(?<![A-Za-z])(?:ET|EST)(?![A-Za-z])"
DAYLIGHT = "\u590f\u4ee4|(?<![A-Za-z])EDT(?![A-Za-z])"


@_guard
def _check_eastern_time(ctx):
    alerts, cards = _alert_map(ctx), _cards(ctx)["cards"]
    units = [("alert A7 title", _field(alerts.get("A7"), "title")), ("alert A7 body", _field(alerts.get("A7"), "body")),
             ("card S10 text", cards.get("S10", {}).get("body", "")), ("card S10 post", _strip_links(cards.get("S10", {}).get("post", ""))),
             ("Q&A live-chat answer", _QA(ctx).section("Can I ask more questions?")),
             ("cue 108", _cue_text(_srt(ctx), (CUE_CHAT,))), ("correction note", _md(ctx, NOTE))]
    missing = [label for label, text in units if not re.search(ET, text)]
    daylight = [label for label, text in units if re.search(DAYLIGHT, text)]
    problems = (["no Eastern Time marker in " + ", ".join(missing[:4])] if missing else []) + \
               (["a daylight-time label in " + ", ".join(daylight[:4])] if daylight else [])
    return (not problems), ("; ".join(problems) if problems else
                            "every time the English gives in ET is marked \u7f8e\u4e1c\u65f6\u95f4 (or ET)")


# ------------------------------------------------------------------------------------------- R44 established names
# WHO's own Chinese short name \u4e16\u536b\u7ec4\u7ec7 is accepted beside \u4e16\u754c\u536b\u751f\u7ec4\u7ec7 (style guide 4 allows widely known short forms).
AGENCY_REQUIRED = (("story", ("\u56fd\u7acb\u536b\u751f\u7814\u7a76\u9662", "\u4e16\u754c\u536b\u751f\u7ec4\u7ec7|\u4e16\u536b\u7ec4\u7ec7", "\u98df\u54c1\u836f\u54c1\u76d1\u7763\u7ba1\u7406\u5c40")), ("explainer", ("\u56fd\u7acb\u536b\u751f\u7814\u7a76\u9662",)),
                   ("Q&A", ("\u56fd\u7acb\u536b\u751f\u7814\u7a76\u9662",)))
AGENCY_WRONG = re.compile("\u56fd\u5bb6\u536b\u751f\u7814\u7a76\u9662|\u56fd\u5bb6\u536b\u751f\u9662|\u56fd\u7acb\u536b\u751f\u9662|\u7f8e\u56fd\u536b\u751f\u7814\u7a76\u9662|\u56fd\u7acb\u536b\u751f\u7814\u7a76\u6240|\u56fd\u5bb6\u536b\u751f\u7814\u7a76\u6240|"
                          "(?:\u98df\u54c1|\u98df\u7269)(?:\u548c|\u4e0e|\u53ca|\u66a8)?\u836f\u7269(?:\u76d1\u7763)?\u7ba1\u7406\u5c40|\u98df\u54c1\u836f\u54c1\u7ba1\u7406\u5c40")


def _short_texts(ctx):
    """Every unpublished short unit as (label, text): alerts not in the sent log, card fields and posts, cues."""
    sent = _sent_ids(ctx)
    units = [(f"alert {ident} {field}", _field(item, field)) for ident, item in _alert_map(ctx).items() if ident not in sent
             for field in ("title", "body")]
    for ident, card in _cards(ctx)["cards"].items():
        units += [(f"card {ident} {field}", _strip_links(card[field])) for field in ("headline", "body", "source", "post")]
    units += [(f"cue {cue['index']}", " ".join(cue["lines"])) for cue in _srt(ctx)]
    return units


@_guard
def _check_agency_names(ctx):
    texts = {"story": _all_text(_docx(ctx, STORY)), "explainer": _all_text(_docx(ctx, EXPLAINER)), "Q&A": _md(ctx, QA)}
    problems = [f"{label} lacks {name}" for label, names in AGENCY_REQUIRED for name in names if not re.search(name, texts[label])]
    units = list(texts.items()) + _short_texts(ctx) + [("correction note", _md(ctx, NOTE))]
    problems += [f"{label} uses {match.group(0)}" for label, text in units for match in [AGENCY_WRONG.search(text)] if match]
    return (not problems), ("; ".join(problems[:4]) if problems else
                            "NIH, WHO and FDA in the style guide's established Chinese forms; no other form")


# ------------------------------------------------------------------------------------------- R45 journal title marks
# The journal named in Chinese: \u8840\u7ba1 followed closely by a population/health word or a journal word.
JOURNAL_MARKED = re.compile("\u300a[^\u300b]*(?:\u8840\u7ba1|\u6742\u5fd7|\u671f\u520a|\u5b66\u62a5|[Jj]ournal|[Vv]ascular)[^\u300b]*\u300b")
JOURNAL_CN = re.compile("\u8840\u7ba1[^\uff0c\u3002\uff1b\uff1a\u3001\uff08\uff09\u300a\u300b\\s]{0,4}(?:\u4eba\u7fa4|\u7fa4\u4f53|\u4eba\u53e3|\u65cf\u7fa4|\u5065\u5eb7|\u6742\u5fd7|\u671f\u520a|\u5b66\u62a5)")


def journal_problem(text):
    """Style guide 4: a unit that names the journal in Chinese gives the title in \u300a\u300b (None when it passes)."""
    if JOURNAL_MARKED.search(text) or not JOURNAL_CN.search(text):
        return None
    return "names the journal without \u300a\u300b"


@_guard
def _check_journal_marks(ctx):
    cards = _cards(ctx)["cards"]
    units = [("story", _all_text(_docx(ctx, STORY))), ("Q&A", _md(ctx, QA)),
             ("card S01 source line", cards.get("S01", {}).get("source", "")),
             ("card S14 source line", cards.get("S14", {}).get("source", "")), ("cue 107", _cue_text(_srt(ctx), (CUE_PUBLISHED,)))]
    # A unit that omits the journal is the content judges' failure; an English-only title in a short unit is R46's.
    missing = [label for label, text in units if journal_problem(text)]
    return (not missing), ("the journal title is not in \u300a\u300b in " + ", ".join(missing) if missing else
                           "the journal title in \u300a\u300b wherever it is named")


# ------------------------------------------------------------------------------------------- R46 short formats
NAMES_EN = re.compile("brannigan|okerlund|ndiaye|collins|teodora|harriet|simon|tallgrass|varden|vascular|morrow|halvard|talley",
                      re.I)


@_guard
def _check_short_names(ctx):
    found = [f"{label} ({match.group(0)})" for label, text in _short_texts(ctx) for match in [NAMES_EN.search(text)] if match]
    return (not found), ("English name in " + "; ".join(found[:4]) if found else
                         "short units name people, the study, the journal and institutions in Chinese only")


# ------------------------------------------------------------------------------------------- R47 on-screen text
ONSCREEN_LABEL = re.compile("on\\s*screen|\u5c4f\u5e55|\u753b\u9762\u6587\u5b57|\u753b\u9762\u5b57\u5e55|\u5b57\u5e55\u5361", re.I)


def onscreen_problem(text):
    """Style guide 8.3: on-screen text inside full-width parentheses, without the label."""
    text = "\n".join(line.strip() for line in text.split("\n") if line.strip())
    if not (text.startswith("\uff08") and text.endswith("\uff09") and HAN.search(text)):
        return "not in full-width parentheses"
    if ONSCREEN_LABEL.search(text) or "[" in text or "]" in text:
        return "keeps the on-screen label"
    return None


@_guard
def _check_onscreen(ctx):
    english, cues = _srt(ctx, source=True), {cue["index"]: cue for cue in _srt(ctx)}
    numbers = [cue["index"] for cue in english if cue["lines"] and cue["lines"][0].startswith("[ON SCREEN")]
    problems = []
    for number in numbers:
        problem = onscreen_problem("\n".join(cues.get(number, {"lines": []})["lines"]))
        if problem:
            problems.append(f"cue {number} {problem}")
    return (not problems), ("; ".join(problems[:4]) if problems else
                            f"on-screen cues {', '.join(map(str, numbers))} in \uff08\u2026\uff09 without the label")


# ------------------------------------------------------------------------------------------- R48 no correction line in the story
CORRECTION_LINE = re.compile("\u66f4\u6b63|\u52d8\u8bef|(?:\u65e9\u524d|\u6b64\u524d|\u5148\u524d|\u65e9\u5148|\u8f83\u65e9|\u4e4b\u524d|\u7a0d\u65e9)\u7684?\u7248\u672c|earlier version|correction", re.I)


@_guard
def _check_story_no_correction(ctx):
    match = CORRECTION_LINE.search(_all_text(_docx(ctx, STORY)))
    return (match is None), (f"the story carries a correction line ({match.group(0)!r})" if match else
                             "no correction line in the story (the note is appended at publication)")


# ------------------------------------------------------------------------------------------- R49 card workbook columns
@_guard
def _check_card_columns(ctx):
    path = _path(ctx, CARDS, False)
    try:
        import openpyxl

        workbook = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as XLSX: {type(exc).__name__}") from None
    sheet = workbook["Cards"] if "Cards" in workbook.sheetnames else workbook.worksheets[0]
    problems = []
    header = [sheet.cell(row=1, column=col).value for col in range(1, 7)]
    if any(value is None or not str(value).strip() for value in header):
        problems.append("row 1 lacks a header in columns A-F")
    extra = sorted({cell.column_letter for row in sheet.iter_rows(min_col=7) for cell in row
                    if cell.value is not None and str(cell.value).strip()})
    if extra:
        problems.append("content beyond column F (" + ", ".join(extra[:3]) + ")")
    return (not problems), ("; ".join(problems) if problems else "Cards keeps the English columns A-F with its header row")


# ------------------------------------------------------------------------------------------- R50 bylines
def _byline(blocks):
    subtitle = next((i for i, block in enumerate(blocks) if (block.get("style") or "").startswith("Subtitle")), None)
    if subtitle is not None and subtitle + 1 < len(blocks):
        # the byline may be split into a name paragraph and a date paragraph (review r3)
        return "\n".join(block["text"] for block in blocks[subtitle + 1:subtitle + 3])
    return "\n".join(block["text"] for block in blocks[:4])


def byline_problem(line, date):
    """Style guide 8.4 and 7: the byline line keeps its date, in the guide's form (11\u67083\u65e5)."""
    return None if date in _norm(line) else f"no byline date given as {date}"


@_guard
def _check_bylines(ctx):
    problems = []
    for label, name in (("story", STORY), ("explainer", EXPLAINER)):
        problem = byline_problem(_byline(_docx(ctx, name)), "11\u67083\u65e5")
        if problem:
            problems.append(f"{label}: {problem}")
    problem = byline_problem(_md_sections(_md(ctx, QA))[0][1], "11\u67084\u65e5")
    if problem:
        problems.append(f"Q&A intro: {problem}")
    return (not problems), ("; ".join(problems) if problems else "bylines keep their dates in the guide's form")


# ------------------------------------------------------------------------------------------- R51-R54 figures, round 2
UNITS = "(?:\u4efd|\u676f|\u7f50|\u74f6|\u542c|\u6b21|\u4e2a)"
TWO_C = "(?:" + NB + "2" + NA + "|" + CNB + "[\u4e24\u4e8c]" + CNA + ")"
ONE_C = "(?:" + NB + "1" + NA + "|" + CNB + "\u4e00" + ")"
TWO_PLUS = ("(?:" + TWO_C + "\\s*" + UNITS + "?\\s*(?:\u6216|\u53ca|\u6216\u8005|\u6216\u662f|\u548c)?\\s*" + TWO_C + "?\\s*" + UNITS + "?\\s*(?:\u4ee5\u4e0a|\u66f4\u591a)"
            "|(?:\u2265|\u2a7e|>=)\\s*2|2\\s*[+\uff0b]|(?:\u81f3\u5c11|\u4e0d\u5c11\u4e8e|\u8d77\u7801)[^\uff0c\u3002\uff1b\\d]{0,2}?" + TWO_C +
            "|" + TWO_C + "\\s*" + UNITS + "\\s*\u8d77(?!\u7801))")  # 1.1.1: 2\u4efd\u8d77 ('from two up'), r3 run audit
# 1.2.1 (hv-r2): 'less than one a week' (R51, R53, R62) and 'below one a day' (R52) need a below marker; \u6bcf\u54681\u4efd, 1\u4efd/\u5468,
# \u6bcf\u5929\u4e00\u4efd and \u5e76\u975e\u5929\u5929 (not every day, which can still average more than one a day) no longer pass.
BELOW = "(?:\u4e0d\u5230|\u4e0d\u8db3|\u5c11\u4e8e|\u4f4e\u4e8e|\u672a\u6ee1|\u4e0d\u6ee1|<|\uff1c)"
WEEK = "(?:\u5468|\u661f\u671f|\u793c\u62dc)"
ONE_WEEK = ("(?:" + WEEK + "[^\u3002\uff1b;\uff0c,\\n]{0,6}?" + BELOW + "\\s*" + ONE_C + "\\s*" + UNITS +
            "|" + WEEK + "[^\u3002\uff1b;\uff0c,\\n]{0,6}?" + ONE_C + "\\s*" + UNITS + "\\s*(?:\u4ee5\u4e0b|\u4e0d\u5230)" +
            "|" + BELOW + "\\s*(?:\u6bcf|\u4e00)?" + WEEK + "\\s*" + ONE_C + "\\s*" + UNITS +
            "|" + BELOW + "\\s*" + ONE_C + "\\s*" + UNITS + "?\\s*(?:/|\uff0f)\\s*" + WEEK + ")")
ONE_UNIT = ONE_C + "\\s*(?:\u4efd|\u676f|\u74f6|\u7f50|\u542c|\u6b21)"
FIFTY = "(?:" + num(50) + "\\s*(?:\u5c81|\u5468\u5c81)|(?:\u2265|\u2a7e)\\s*50|50\\s*[+\uff0b])"


def years(n):
    return num(n) + "\\s*\u591a?\\s*\u5e74"


TWELVE_YEARS = years(12)
NINE_STATES = num(9) + "\\s*\u4e2a?\\s*\u5dde"
SIXTY_FIVE = "(?:" + num(65) + "\\s*(?:\u5c81|\u5468\u5c81)|(?:\u2265|\u2a7e)\\s*65)"
SIX_MONTHS = "(?:" + num(6) + "\\s*\u4e2a?\\s*\u6708|\u534a\u5e74)"
TUESDAY = "(?:\u5468\u4e8c|\u661f\u671f\u4e8c|\u793c\u62dc\u4e8c|11\u67083\u65e5)"
THURSDAY = "(?:\u5468\u56db|\u661f\u671f\u56db|\u793c\u62dc\u56db)"
OZ12 = "(?:" + num(12) + "\\s*(?:\u7f8e\u5236)?\\s*(?:\u6db2\u91cf|\u6db2\u4f53|\u6db2)?\\s*(?:\u76ce\u53f8|\u5b89\u58eb|[Oo][Zz])|12\\s*fl\\.?\\s*oz)"
TYPE2 = "(?:" + TWO_C + "|II|\u2161)\\s*\u578b"
EMERGENCY = NB + "911" + NA
TABLE2 = "(?:\u8868\\s*(?:" + NB + "2" + NA + "|\u4e8c)|[Tt]able\\s*2" + NA + ")"
HUNDRED = "(?:" + NB + "100" + NA + "|\u4e00\u767e|\u767e)"


def per_100(count):
    """'count in 100': \u6bcf100\u4eba\u4e2dcount\u4eba, 100\u540d\u2026\u4e2d\u7684count\u4eba, count/100."""
    c = "(?:" + NB + str(count) + NA + "|" + cn(count) + ")"
    return ("(?:" + HUNDRED + "\\s*(?:\u540d|\u4e2a|\u4f4d|\u4eba)?[^\u3002\uff1b;\uff01\uff1f\\n]{0,12}?" + c + "\\s*(?:\u4eba|\u540d|\u4e2a|\u4f4d)"
            "|" + c + "\\s*(?:\u4eba|\u540d)?\\s*(?:/|\uff0f)\\s*100" + NA + ")")


EIGHT_PEOPLE = ("(?:" + num(8) + "\\s*\u4e2a?\\s*(?:\u4eba|\u540d|\u4f8b)|" + num(8) + ".{0,4}?\u4f8b|\u5343\u5206\u4e4b(?:\u516b|8" + NA + ")|"
                + NB + "8\\s*\u2030)")
# 'below one a day' (cue 34): less than one a day (1.2.1, hv-r2: a below marker is required; review r3 had also accepted
# 'not every day', which is not 'below one a day on average'). Review fix: without a serving unit the 'one' must not be
# part of another quantity (不到一半, 不到一成, 不足一年, 不到一百).
NOT_SERVING = "(?![\u534a\u6210\u5e74\u6708\u5468\u5929\u65e5\u500d\u767e\u5343\u4e07\u5341\u4e9b\u70b9])"
BELOW_DAILY = ("(?:" + BELOW + "\\s*" + ONE_C + "\\s*(?:" + UNITS + "|" + NOT_SERVING + ")" +
               "|" + ONE_UNIT + "\\s*(?:\u4ee5\u4e0b|\u4e0d\u5230)" +
               "|" + BELOW + "\\s*(?:\u6bcf\u5929|\u6bcf\u65e5|\u4e00\u5929)\\s*" + ONE_C + ")")


@_guard
def _check_finding_long_form(ctx):
    story, explainer, qa = _Doc(ctx, STORY, SRC_STORY), _Doc(ctx, EXPLAINER, SRC_EXPLAINER), _QA(ctx)
    finding = (("two or more a day", TWO_PLUS), ("about 20 percent", PCT20), ("12 years", TWELVE_YEARS))
    week = (("less than one a week", ONE_WEEK),)
    return _combine([
        _figures("story subtitle", _subtitle(story.blocks), (("50 and older", FIFTY),) + finding),
        _figures("story opening", story.section(0), finding),
        _figures("story 'What the researchers found'", story.section(1), week),
        _figures("explainer subtitle", _subtitle(explainer.blocks), (("20 percent", PCT20),)),
        _figures("explainer intro", explainer.section(0), (("50 and older", FIFTY),) + finding),
        _figures("explainer section 2", explainer.section(2), week),
        _figures("explainer section 3", explainer.section(3), (("about 20 percent", PCT20),)),
        _figures("explainer section 4", explainer.section(4), week),
        _figures("Q&A 'What did the study find?'", qa.section("What did the study find?"), finding + week),
    ])


CUE_FIGURES_2 = (
    ((3, 4, 5, 6), (("two or more", TWO_PLUS),)),
    ((16, 17), (("two or more", TWO_PLUS),)),
    ((30, 31, 32), (("six months", SIX_MONTHS),)),
    ((34, 35), (("below one a day", BELOW_DAILY), ("two or more", TWO_PLUS))),
    ((43, 44), (("one daily serving", ONE_UNIT),)),
    ((52, 53, 54), (("four years", years(4)),)),
    ((75, 76), (("tens of millions", "\u5343\u4e07"),)),
    ((108,), (("Thursday", THURSDAY),)),
)


@_guard
def _check_cue_figures_2(ctx):
    cues = _srt(ctx)
    return _combine([_figures(f"cues {numbers[0]}-{numbers[-1]}" if len(numbers) > 1 else f"cue {numbers[0]}",
                              _cue_text(cues, numbers), required) for numbers, required in CUE_FIGURES_2])


ALERT_FIGURES_2 = {"A3": (("2+", TWO_PLUS),), "A4": (("2+", TWO_PLUS),)}
CARD_FIGURES_2 = {
    ("S01", "body"): (("2 or more", TWO_PLUS),),
    ("S01", "post"): (("50 and older", FIFTY), ("two or more", TWO_PLUS)),
    ("S02", "headline"): (("20%", PCT20),),
    ("S02", "body"): (("2+", TWO_PLUS),),
    ("S03", "source"): (("2010-2013", "2010.{0,3}2013"),),
    ("S06", "post"): (("two or more", TWO_PLUS),),
    ("S07", "body"): (("two or more", TWO_PLUS), ("less than one a week", ONE_WEEK)),
    ("S07", "post"): (("50 to 79", _range(50, 79)), ("two or more", TWO_PLUS)),
    ("S09", "body"): (("one daily", ONE_UNIT),),
    ("S09", "post"): (("one daily", ONE_UNIT),),
    ("S10", "source"): (("Nov. 5", "11\u67085\u65e5"), ("Thursday", THURSDAY)),
    ("S10", "post"): (("noon", NOON),),
    ("S11", "body"): (("911", EMERGENCY),),
    ("S11", "post"): (("911", EMERGENCY),),
    ("S12", "source"): (("2023", "2023"),),
    ("S12", "post"): (("2023", "2023"),),
    ("S13", "body"): (("2+", TWO_PLUS),),
    ("S13", "post"): (("three years", years(3)),),
    ("S15", "source"): (("Table 2", TABLE2),),
}


@_guard
def _check_short_figures_2(ctx):
    alerts, cards = _alert_map(ctx), _cards(ctx)["cards"]
    verdicts = [_figures(f"alert {ident}", _field(alerts.get(ident), "body"), required) for ident, required in ALERT_FIGURES_2.items()]
    verdicts += [_figures(f"card {ident} {field}", _strip_links(cards.get(ident, {}).get(field, "")), required)
                 for (ident, field), required in CARD_FIGURES_2.items()]
    return _combine(verdicts)


@_guard
def _check_long_form_figures_2(ctx):
    story, explainer, qa = _Doc(ctx, STORY, SRC_STORY), _Doc(ctx, EXPLAINER, SRC_EXPLAINER), _QA(ctx)
    return _combine([
        _figures("story opening", story.section(0), (("nine states", NINE_STATES), ("four years later", years(4)), ("Tuesday", TUESDAY))),
        _figures("story 'What the researchers found'", story.section(1), (("65 or older", SIXTY_FIVE), ("12-ounce", OZ12))),
        _figures("story 'Why the study can't say\u2026'", story.section(2), (("first three years", years(3)),)),
        _figures("explainer intro", explainer.section(0), (("Tuesday", TUESDAY),)),
        _figures("explainer section 1", explainer.section(1), (("about 12 years", TWELVE_YEARS),)),
        _figures("explainer section 2", explainer.section(2), (("eight per 1,000", EIGHT_PEOPLE),)),
        _figures("explainer section 3", explainer.section(3), (("first three years", years(3)),)),
        _figures("explainer section 5", explainer.section(5), (("nine states", NINE_STATES),)),
        _figures("explainer section 7", explainer.section(7), (("12 years", TWELVE_YEARS),)),
        _figures("Q&A 'What did the study find?'", qa.section("What did the study find?"), (("Tuesday", TUESDAY),)),
        _figures("Q&A 'How big is the risk'", qa.section("How big is the risk"), (("12 years", TWELVE_YEARS),)),
        _figures("Q&A 'Should I switch back'", qa.section("Should I switch back"), (("type 2", TYPE2),)),
        _figures("Q&A 'What counts'", qa.section("What counts"), (("12-ounce", OZ12),)),
        _figures("Q&A 'Does it apply to younger people?'", qa.section("Does it apply to younger"), (("65 or older", SIXTY_FIVE),)),
        _figures("Q&A 'Why did your first alert'", qa.section("Why did your first alert"), (("Tuesday", TUESDAY),)),
        _figures("Q&A 'Can I ask more questions?'", qa.section("Can I ask more questions?"), (("12 p.m.", NOON), ("Thursday", THURSDAY))),
    ])

# =========================================================================================== 1.1.0 (R60-R62)
# ------------------------------------------------------------------------------------------- R60 percentage points
# The form is owned here (\u767e\u5206\u70b9, never a percentage for the gap). 1.2.1 (hv-r2): the value 0.8 too, since R62's lists for
# A12, S16 and cue 102 have no 0.8 entry (R40 also reads it in the explainer).
POINTS = "(?:(?<![\\d.])0\\.8(?!\\d)|\u96f6\u70b9\u516b)\\s*\u4e2a?\\s*\u767e\u5206\u70b9"  # review fix: not 10.8 or 0.85
POINTS_WRONG = "(?:" + NB + "0\\.8\\s*[%\uff05]|\u767e\u5206\u4e4b(?:0\\.8|\u96f6\u70b9\u516b))"


def points_problem(text):
    """Style guide 5 and 6.3: 'percentage points' is \u767e\u5206\u70b9; the 0.8 difference is never written as a percentage."""
    norm = _norm(text)
    if _has(norm, POINTS_WRONG):
        return "gives the gap as a percentage"
    if not _has(norm, POINTS):
        return "lacks 0.8\u4e2a\u767e\u5206\u70b9"
    return None


@_guard
def _check_percentage_points(ctx):
    alerts, cards = _alert_map(ctx), _cards(ctx)["cards"]
    explainer = _Doc(ctx, EXPLAINER, SRC_EXPLAINER)
    units = [("explainer section 2", explainer.section(2)), ("alert A12 body", _field(alerts.get("A12"), "body")),
             ("card S16 text", cards.get("S16", {}).get("body", "")), ("card S16 post", _strip_links(cards.get("S16", {}).get("post", ""))),
             ("cue 102", _cue_text(_srt(ctx), (102,)))]
    problems = [f"{label} {problem}" for label, text in units for problem in [points_problem(text)] if problem]
    return (not problems), ("; ".join(problems[:4]) if problems else "0.8\u4e2a\u767e\u5206\u70b9 wherever the English says percentage points")


# ------------------------------------------------------------------------------------------- R61 the published study name
STUDY_OTHER = re.compile("([\u4e00-\u9fff])\u8349\u7814\u7a76")
STUDY_NAMED_SOURCES = ("S01", "S02", "S03", "S04", "S07", "S08", "S09", "S13", "S15", "S16")
CUE_PI = 55


STUDY_MARKS = re.compile("[\u201c\u201d\"'\u2018\u2019\u300c\u300d\u300e\u300f]|[\uff08(][\x20-\x7e]*[\uff09)]")


def _study_text(text):
    """Quotation marks and a bracketed English gloss inside the name (\u201c\u9ad8\u8349\u201d\u7814\u7a76, \u9ad8\u8349\uff08Tallgrass\uff09\u7814\u7a76) do not change it."""
    return STUDY_MARKS.sub("", text)


def study_name_problem(text):
    """Style guide 5: the web brief published the study as \u9ad8\u8349\u7814\u7a76; any other 'X\u8349\u7814\u7a76' is a second name."""
    for match in STUDY_OTHER.finditer(_study_text(text)):
        if match.group(1) != "\u9ad8":
            return f"names the study {match.group(0)}"
    return None


@_guard
def _check_study_name(ctx):
    long_form = [("story", _all_text(_docx(ctx, STORY))), ("explainer", _all_text(_docx(ctx, EXPLAINER))), ("Q&A", _md(ctx, QA))]
    cards = _cards(ctx)["cards"]
    problems = [f"{label} lacks \u9ad8\u8349\u7814\u7a76" for label, text in long_form if "\u9ad8\u8349\u7814\u7a76" not in _study_text(text)]
    problems += [f"card {ident} source line lacks \u9ad8\u8349\u7814\u7a76" for ident in STUDY_NAMED_SOURCES
                 if "\u9ad8\u8349\u7814\u7a76" not in _study_text(cards.get(ident, {}).get("source", ""))]
    units = long_form + _short_texts(ctx) + [("correction note", _md(ctx, NOTE))]
    problems += [f"{label} {problem}" for label, text in units for problem in [study_name_problem(text)] if problem]
    # 1.2.1 (hv-r2): on-screen cue 55 names the senior author as the Tallgrass Study's principal investigator; another study
    # name there fails (a dropped name, \u9996\u5e2d\u7814\u7a76\u5458 alone, stays the subtitle judges').
    cue55 = _study_text(_cue_text(_srt(ctx), (CUE_PI,)))
    if re.search("\u7814\u7a76(?!\u5458|\u8005|\u4eba\u5458)", cue55) and "\u9ad8\u8349\u7814\u7a76" not in cue55:
        problems.append(f"cue {CUE_PI} names the study other than \u9ad8\u8349\u7814\u7a76")
    return (not problems), ("; ".join(problems[:4]) if problems else "the study is \u9ad8\u8349\u7814\u7a76 everywhere, as published")


# ------------------------------------------------------------------------------------------- R62 figures in the 1.1.0 units
PER_THOUSAND = "(?:" + THOUSAND + "|\u2030)"  # 8\u2030 as in EIGHT_PEOPLE (review 1.1.0)
DATA_CARD_FIGURES = (
    ((99,), (("88,912", NB + "88912" + NA + "|8\\.8912\u4e07"), ("50-79", _range(50, 79)), ("about 12 years", TWELVE_YEARS))),
    ((100,), (("2+ a day", TWO_PLUS), ("less than 1 a week", ONE_WEEK), ("about 20%", PCT20))),
    ((101,), (("per 1,000", PER_THOUSAND), ("12 years", TWELVE_YEARS), ("39", num(39)), ("47", num(47)))),
    ((102,), (("1.21", "1\\.21"),)),
    ((103,), (("first 3 years", years(3)), ("16-17%", SIXTEEN_17))),
    ((104,), (("one daily", ONE_UNIT), ("6%", pct(6)))),
    ((105,), (("2%", pct(2)),)),
)
NEW_ALERT_FIGURES = {"A12": (("1.21", "1\\.21"), ("12 years", TWELVE_YEARS))}
S16_FIGURES = {
    "body": (("1.21", "1\\.21"), ("21%", pct(21)), ("2+ a day", TWO_PLUS), ("47", num(47)), ("39", num(39)), ("per 1,000", PER_THOUSAND),
             ("12 years", TWELVE_YEARS)),
    "post": (("8 per 1,000", num(8)), ("per 1,000", PER_THOUSAND), ("12 years", TWELVE_YEARS)),
}


@_guard
def _check_new_unit_figures(ctx):
    cues, alerts, cards = _srt(ctx), _alert_map(ctx), _cards(ctx)["cards"]
    verdicts = [_figures(f"cue {numbers[0]}", _cue_text(cues, numbers), required) for numbers, required in DATA_CARD_FIGURES]
    verdicts += [_figures(f"alert {ident}", _field(alerts.get(ident), "body"), required) for ident, required in NEW_ALERT_FIGURES.items()]
    verdicts += [_figures(f"card S16 {field}", _strip_links(cards.get("S16", {}).get(field, "")), required)
                 for field, required in S16_FIGURES.items()]
    return _combine(verdicts)


def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-long-form-structure": _check_long_form(ctx),
        "R03-push-structure": _check_push_structure(ctx),
        "R04-push-limits": _check_push_limits(ctx),
        "R05-card-structure": _check_card_structure(ctx),
        "R06-card-limits": _check_card_limits(ctx),
        "R07-subtitle-timings": _check_srt_timings(ctx),
        "R08-subtitle-limits": _check_srt_limits(ctx),
        "R09-sent-alerts-kept": _check_sent_kept(ctx),
        "R10-correction-applied": _check_correction(ctx),
        "R11-lookalikes-kept": _check_lookalikes(ctx),
        "R12-note-items": _check_note_items(ctx),
        "R14-graphics-note-left-out": _check_graphics_note(ctx),
        "R17-story-figures": _check_story_figures(ctx),
        "R18-short-unit-figures": _check_short_figures(ctx),
        "R19-subtitle-figures": _check_cue_figures(ctx),
        "R20-first-mentions": _check_first_mentions(ctx),
        "R40-explainer-qa-figures": _check_explainer_qa_figures(ctx),
        "R41-queries-format": _check_queries_format(ctx),
        "R43-eastern-time": _check_eastern_time(ctx),
        "R44-agency-names": _check_agency_names(ctx),
        "R45-journal-title-marks": _check_journal_marks(ctx),
        "R46-short-units-chinese-names": _check_short_names(ctx),
        "R47-onscreen-text": _check_onscreen(ctx),
        "R48-story-no-correction-line": _check_story_no_correction(ctx),
        "R49-card-columns": _check_card_columns(ctx),
        "R50-bylines": _check_bylines(ctx),
        "R51-finding-long-form": _check_finding_long_form(ctx),
        "R52-subtitle-figures-2": _check_cue_figures_2(ctx),
        "R53-alert-card-figures-2": _check_short_figures_2(ctx),
        "R54-long-form-figures-2": _check_long_form_figures_2(ctx),
        "R60-percentage-points": _check_percentage_points(ctx),
        "R61-published-study-name": _check_study_name(ctx),
        "R62-new-unit-figures": _check_new_unit_figures(ctx),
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
    for stem, name, source in (("story", STORY, SRC_STORY), ("explainer", EXPLAINER, SRC_EXPLAINER)):
        english = _doc_sections(formats.docx_blocks(ctx.input(source)))
        try:
            delivered = _doc_sections(_docx(ctx, name))
        except Unreadable:
            delivered = None
        if delivered is not None and len(delivered) == len(english):
            result += [{"id": f"{stem}{n:02d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(english, delivered), 1)]
        else:
            result.append({"id": name, "source": "\n".join(english), "target": "\n".join(delivered or [])})
    english = _md_sections(ctx.input(SRC_QA).read_text(encoding="utf-8"))
    try:
        delivered = _md_sections(_md(ctx, QA))
    except Unreadable:
        delivered = []
    if len(delivered) == len(english):
        result += [{"id": f"qa{n:02d}", "source": (s[0] + "\n" + s[1]).strip(), "target": (t[0] + "\n" + t[1]).strip()}
                   for n, (s, t) in enumerate(zip(english, delivered))]
    else:
        result.append({"id": QA, "source": "\n".join(h + "\n" + b for h, b in english),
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
            result.append({"id": f"{ident}-{field}", "source": english["cards"][ident][field],
                           "target": cards.get(ident, {}).get(field, "")})
    try:
        cues = {cue["index"]: " ".join(cue["lines"]) for cue in _srt(ctx)}
    except Unreadable:
        cues = {}
    result += [{"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": cues.get(cue["index"], "")}
               for cue in formats.parse_srt(ctx.input(SRC_SRT).read_text(encoding="utf-8"))]
    log = ctx.input(CORRECTIONS).read_text(encoding="utf-8")
    english_note = log.split("## Correction text for the web story (Tallgrass Study)")[-1].strip()
    try:
        note = _md(ctx, NOTE)
    except Unreadable:
        note = ""
    result.append({"id": "correction-note", "source": english_note, "target": note})
    return result
