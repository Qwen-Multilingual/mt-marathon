"""Deterministic checks and MQM unit alignment for seller-fees-en-zh.

Three counting rules are implemented once here: chars() for the message center and SMS (notifications/channel-spec 2.3,
4.3), width() for app push (channel-spec 3.3), the fee table (fees/fee-table.en.xlsx, Read me 5) and the slides
(webinar/slide-template.en.md). build.py enforces the same limits on the golden package and the alternatives.
Non-ASCII characters in string literals are written as escapes (the readable source is kept by the author).
"""
import csv
import io
import json
import re
from pathlib import Path

from tools.mtm import formats

ANN = "seller-announcement.zh-CN.docx"
HELP = "help-pages.zh-CN.md"
FEES = "fee-table.zh-CN.xlsx"
NOTIF = "notifications.zh-CN.json"
CORR = "correction-notification.zh-CN.json"
SLIDES = "webinar-slides.zh-CN.pptx"
QA = "webinar-qa-summary.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (ANN, HELP, FEES, NOTIF, CORR, SLIDES, QA, QUERIES)
SRC_ANN = "announcement/seller-announcement.en.docx"
SRC_HELP = "help-centre/help-pages.en.md"
SRC_FEES = "fees/fee-table.en.xlsx"
SRC_NOTIF = "notifications/notifications.en.json"
SRC_TRANSCRIPT = "webinar/webinar-qa-transcript.en.txt"
SRC_SLIDES = "webinar/webinar-slides.en.pptx"
SRC_TM = "tm/help-centre-tm.csv"

# ------------------------------------------------------------------------------------------- packet limits
MSG_LIMITS = {"title": 26, "summary": 80}          # channel-spec 2.2 (characters)
PUSH_LIMITS = {"title": 40, "body": 100}           # channel-spec 3.3 (width)
SMS_LIMIT = 70                                     # channel-spec 4.2 (characters, signature included)
SIGNATURE = "\u3010Wrenfield\u3011"                          # channel-spec 4.4
FEE_LIMITS = {"B": 24, "C": 24, "D": 24, "E": 40, "F": 80}   # fee table Read me 4 (width)
SLIDE_LIMITS = {"Title": 36, "Body": 56, "Footer": 64}       # slide template (width)
SLIDE_BODY_MAX = 5
CHANNEL_FIELDS = {"message_center": ("title", "summary", "body"), "push": ("title", "body"), "sms": ("text",)}
SENT = ("PUSH-02", "SMS-01", "PUSH-01")
CORRECTIONS = {"SMS-01-C": ("sms", "SMS-01"), "PUSH-01-C": ("push", "PUSH-01")}


def chars(text):
    """Message center and SMS: every character counts one."""
    return len(text)


def width(text):
    """Push, fee table and slides: every character outside basic ASCII counts 2, every basic ASCII character 1."""
    return sum(1 if ord(ch) < 128 else 2 for ch in text)


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff04\uff05\uff0e\uff0d\uff0f\uff1a", "0123456789$%.-/:")
SPACE = re.compile("[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]+")
HAN = re.compile("[\u4e00-\u9fff]")
PUNCT = str.maketrans({"\uff0c": ",", "\uff1b": ";", "\uff1a": ":", "\uff08": "(", "\uff09": ")", "\uff01": "!", "\uff1f": "?", "\u201c": '"', "\u201d": '"'})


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


def _slides(ctx, name, source=False):
    """[{"boxes": {name: [paragraph texts]}, "names": [...], "notes": str}] per slide."""
    path = _path(ctx, name, source)
    try:
        from pptx import Presentation

        result = []
        for slide in Presentation(str(path)).slides:
            boxes, names = {}, []
            for shape in slide.shapes:
                names.append(shape.name)
                if shape.has_text_frame:
                    boxes[shape.name] = [paragraph.text for paragraph in shape.text_frame.paragraphs]
            notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            result.append({"boxes": boxes, "names": names, "notes": notes})
        return result
    except Exception as exc:
        raise Unreadable(f"{name} cannot be read as PPTX: {type(exc).__name__}") from None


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


# ------------------------------------------------------------------------------------------- unit extraction
FEE_COLUMNS = "BCDEF"


def fee_units(ctx, source=False):
    """{(fee ID or 'header', column): text} for columns B-F of the Fees sheet."""
    sheet = _cells(ctx, SRC_FEES if source else FEES, source).get("Fees")
    if sheet is None:
        raise Unreadable("no sheet named Fees")
    rows = sorted({int(re.sub("[A-Z]+", "", coord)) for coord in sheet})
    units = {}
    for row in rows:
        ident = "header" if row == 1 else _value(sheet, f"A{row}")
        for column in FEE_COLUMNS:
            units[(ident, column)] = _value(sheet, f"{column}{row}")
    return units


def notification_items(ctx, source=False):
    data = _json(ctx, SRC_NOTIF if source else NOTIF, source)
    if not isinstance(data, dict) or not isinstance(data.get("items"), list):
        raise Unreadable("notifications: no items list")
    return data


def notification_units(ctx):
    """{(ID, field): (english, chinese)} for every unsent item."""
    english = {item["id"]: item for item in notification_items(ctx, True)["items"]}
    delivered = {item.get("id"): item for item in notification_items(ctx)["items"] if isinstance(item, dict)}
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


def slide_units(ctx, notes=True):
    """{key: (english, chinese)}: 's<n>.Title', 's<n>.Body<k>', 's<n>.Footer', 's<n>.notes'."""
    english = _slides(ctx, SRC_SLIDES, True)
    delivered = _slides(ctx, SLIDES)
    units = {}
    for n, slide in enumerate(english, 1):
        got = delivered[n - 1] if n <= len(delivered) else {"boxes": {}, "notes": ""}
        for box in ("Title", "Footer"):
            units[f"s{n}.{box}"] = ("\n".join(slide["boxes"].get(box, [])), "\n".join(got["boxes"].get(box, [])))
        body = got["boxes"].get("Body", [])
        for k, text in enumerate(slide["boxes"].get("Body", []), 1):
            units[f"s{n}.Body{k}"] = (text, body[k - 1] if k <= len(body) else "")
        if notes:
            units[f"s{n}.notes"] = (slide["notes"], got["notes"])
    return units


def _docx_sections(blocks):
    """[(heading, text)] split at Heading 1 paragraphs; the part before the first heading is section 0."""
    sections, heading, lines = [], "", []
    for block in blocks:
        if (block.get("style") or "").startswith(("Heading 1", "\u6807\u9898 1")):
            sections.append((heading, "\n".join(lines)))
            heading, lines = block["text"], []
        else:
            lines.append(block["text"])
    sections.append((heading, "\n".join(lines)))
    return sections


def announcement_units(ctx):
    english = _docx_sections(_docx(ctx, SRC_ANN, True))
    chinese = _docx_sections(_docx(ctx, ANN))
    if len(english) == len(chinese):
        return {f"ann{n}": (e[0] + "\n" + e[1], c[0] + "\n" + c[1]) for n, (e, c) in enumerate(zip(english, chinese))}
    return {"ann": ("\n".join(h + "\n" + t for h, t in english), "\n".join(h + "\n" + t for h, t in chinese))}


def _md_sections(text, level=2):
    """[(heading line, body)] split at headings of `level` or higher; part before the first heading is section 0."""
    sections, heading, lines = [], "", []
    for line in text.split("\n"):
        match = re.match(r"(#{1,6})\s", line)
        if match and len(match.group(1)) <= level:
            sections.append((heading, "\n".join(lines)))
            heading, lines = line, []
        else:
            lines.append(line)
    sections.append((heading, "\n".join(lines)))
    return [section for section in sections if (section[0] + section[1]).strip()]


def help_pages(text):
    """{page ID: page text} split at level-1 headings, keyed by the HC- ID in the page."""
    pages = {}
    for heading, body in _md_sections(text, level=1):
        match = re.search(r"HC-\d{4}", heading + body)
        if match:
            pages[match.group(0)] = heading + "\n" + body
    return pages


def help_units(ctx):
    english = _md_sections(_md(ctx, SRC_HELP, True))
    chinese = _md_sections(_md(ctx, HELP))
    if len(english) == len(chinese):
        return {f"help{n}": (e[0] + "\n" + e[1], c[0] + "\n" + c[1]) for n, (e, c) in enumerate(zip(english, chinese))}
    return {"help": ("\n".join(h + "\n" + t for h, t in english), "\n".join(h + "\n" + t for h, t in chinese))}


TIMESTAMP = re.compile(r"^\[(\d\d:\d\d:\d\d)\]", re.M)


def transcript_questions(text):
    """The 18 question segments of the transcript, split at timestamps (the last one marks the end)."""
    marks = [match.start() for match in TIMESTAMP.finditer(text)]
    return [text[a:b] for a, b in zip(marks, marks[1:])]


def qa_sections(text):
    """{n: section text} for each question marker of the delivered summary: a 'Q<n>' heading of any level, an
    emphasised 'Q<n>' line or a plain one (1.1.2: no input asks for a Markdown heading)."""
    sections, current, lines = {}, None, []
    for line in text.split("\n"):
        match = re.match(r"^\s*(?:#{1,6}\s*|\*\s+)?\*{0,2}\s*[Qq]\s*(\d+)"
                         r"(?!\d|\s*(?:\u81f3|\u5230|[-\u2013\u2014~\uff5e])\s*[Qq]\s*\d)", line)
        if match:
            if current is not None:
                sections[current] = "\n".join(lines)
            current, lines = int(match.group(1)), [line]
        elif current is not None:
            lines.append(line)
    if current is not None:
        sections[current] = "\n".join(lines)
    return sections


def qa_units(ctx):
    english = transcript_questions(_md(ctx, SRC_TRANSCRIPT, True))
    chinese = qa_sections(_md(ctx, QA))
    return {f"q{n}": (text, chinese.get(n, "")) for n, text in enumerate(english, 1)}


# ------------------------------------------------------------------------------------------- limits (shared with build)
def _limit_problems_for(fees, notif, slides, corrections):
    problems = []
    for (ident, column), text in fees.items():
        if width(text) > FEE_LIMITS[column]:
            problems.append(f"fee {ident} {column} {width(text)} > {FEE_LIMITS[column]}")
    for ident, channel, block in notif:
        for field, text in block.items():
            if not isinstance(text, str):
                continue
            if channel == "message_center" and field in MSG_LIMITS and chars(text) > MSG_LIMITS[field]:
                problems.append(f"{ident}.{field} {chars(text)} > {MSG_LIMITS[field]}")
            if channel == "push" and field in PUSH_LIMITS and width(text) > PUSH_LIMITS[field]:
                problems.append(f"{ident}.{field} {width(text)} > {PUSH_LIMITS[field]}")
            if channel == "sms" and field == "text" and chars(text) > SMS_LIMIT:
                problems.append(f"{ident}.text {chars(text)} > {SMS_LIMIT}")
    for n, slide in enumerate(slides, 1):
        for box, limit in SLIDE_LIMITS.items():
            for text in slide["boxes"].get(box, []):
                if width(text) > limit:
                    problems.append(f"slide {n} {box} {width(text)} > {limit}")
    if corrections:
        problems += _limit_problems_for({}, corrections, [], [])
    return problems


class _Dir:
    def __init__(self, path):
        self.output_dir = Path(path)

    def output(self, name):
        path = self.output_dir / name
        return path if path.is_file() else None

    def input(self, name):
        raise Unreadable("no inputs")


def limit_problems(out_dir):
    """Every constrained unit of a delivered package over its packet limit (used by build.py)."""
    ctx = _Dir(out_dir)
    fees = fee_units(ctx)
    notif = [(item["id"], item["channel"], item["zh-CN"]) for item in notification_items(ctx)["items"]
             if item["status"] != "sent"]
    corrections = [(item["id"], item["channel"], item["zh-CN"]) for item in _json(ctx, CORR)["items"]]
    return _limit_problems_for(fees, notif, _slides(ctx, SLIDES), corrections)


# ------------------------------------------------------------------------------------------- R01 delivery
def _text(ctx, name):
    if name == ANN:
        return "\n".join(block["text"] for block in _docx(ctx, name))
    if name == SLIDES:
        return "\n".join("\n".join("\n".join(v) for v in slide["boxes"].values()) + "\n" + slide["notes"]
                         for slide in _slides(ctx, name))
    if name == FEES:
        return "\n".join(str(cell["value"]) for cells in _cells(ctx, name).values() for cell in cells.values()
                         if cell["value"] is not None)
    if name in (NOTIF, CORR):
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


# ------------------------------------------------------------------------------------------- R02 structure
def _docx_outline(blocks):
    headings = sum(1 for block in blocks if (block.get("style") or "").startswith(("Heading", "\u6807\u9898")))
    tables = {}
    for block in blocks:
        match = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            number, _, col = (int(x) for x in match.groups())
            tables[number] = max(tables.get(number, 0), col)
    return headings, [tables[k] for k in sorted(tables)]


def check_structure(ctx):
    verdicts = []
    try:
        got, want = _docx_outline(_docx(ctx, ANN)), _docx_outline(_docx(ctx, SRC_ANN, True))
        problems = []
        if got[0] != want[0]:
            problems.append(f"{got[0]} headings; the English has {want[0]}")
        if got[1] != want[1]:
            problems.append(f"tables with {got[1]} columns; the English has {want[1]}")
        verdicts.append((not problems, f"{ANN}: " + ("; ".join(problems) or "headings and tables as in the English")))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        english, chinese = _md(ctx, SRC_HELP, True), _md(ctx, HELP)
        want = [len(re.match(r"#+", line).group(0)) for line in english.split("\n") if re.match(r"#{1,6}\s", line)]
        got = [len(re.match(r"#+", line).group(0)) for line in chinese.split("\n") if re.match(r"#{1,6}\s", line)]
        order = re.findall(r"HC-\d{4}", chinese)
        ids = list(dict.fromkeys(order))
        ok = want == got and ids == ["HC-1204", "HC-1207", "HC-1310", "HC-1502"]
        verdicts.append((ok, f"{HELP}: " + ("headings and page order as in the English" if ok else
                                           f"heading levels {got[:6]}... or page IDs {ids} differ from the English")))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        sections = qa_sections(_md(ctx, QA))
        ok = list(sections) == list(range(1, 19))
        verdicts.append((ok, f"{QA}: " + ("Q1 to Q18 in order" if ok else f"questions found {list(sections)[:20]}")))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R04 fee table
@_guard
def check_fee_structure(ctx):
    got, want = _cells(ctx, FEES), _cells(ctx, SRC_FEES, True)
    problems = []
    if list(got) != list(want):
        return False, f"sheets {list(got)}; the English has {list(want)}"
    readme = want["Read me"]
    for coord, cell in readme.items():
        if _compact(_value(got["Read me"], coord)) != _compact(str(cell["value"] or "")):
            problems.append(f"Read me {coord} changed")
    fees_got, fees_want = got["Fees"], want["Fees"]
    rows_want = sorted({int(re.sub("[A-Z]+", "", c)) for c in fees_want})
    rows_got = sorted({int(re.sub("[A-Z]+", "", c)) for c, cell in fees_got.items() if cell["value"] not in (None, "")})
    if rows_got != rows_want:
        problems.append(f"rows {rows_got[-1] if rows_got else 0}; the English has {rows_want[-1]}")
    for row in rows_want:
        for column in "AG":
            if row == 1:
                continue
            got_value, want_value = fees_got.get(f"{column}{row}", {}).get("value"), fees_want[f"{column}{row}"]["value"]
            if hasattr(got_value, "isoformat"):
                got_value = got_value.isoformat()[:10]
            if _compact(str(got_value or "")) != _compact(str(want_value)):
                problems.append(f"{column}{row} {got_value!r}; the English has {want_value!r}")
        for column in FEE_COLUMNS:
            if not HAN.search(_value(fees_got, f"{column}{row}")):
                problems.append(f"{column}{row} not in Chinese")
    if problems:
        return False, "fee table: " + "; ".join(problems[:4])
    return True, "fee table: sheets, rows, fee IDs and dates as in the English; headings and columns B-F in Chinese"


@_guard
def check_fee_limits(ctx):
    units = fee_units(ctx)
    over = [f"{ident} {column} {width(text)} (limit {FEE_LIMITS[column]})" for (ident, column), text in units.items()
            if width(text) > FEE_LIMITS[column]]
    if over:
        return False, "fee table cells over their column limit: " + "; ".join(over[:4])
    return True, "every fee table heading and cell within its column limit"


# ------------------------------------------------------------------------------------------- R05-R08 notifications
PLACEHOLDER = re.compile(r"\{[^{}]*\}")


@_guard
def check_notification_structure(ctx):
    data, source = notification_items(ctx), notification_items(ctx, True)
    problems = []
    for key in ("export", "exported_at"):
        if data.get(key) != source[key]:
            problems.append(f"{key} changed")
    got = [item if isinstance(item, dict) else {} for item in data["items"]]
    if [item.get("id") for item in got] != [item["id"] for item in source["items"]]:
        return False, "notifications: items or their order differ from the export"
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
        return False, "notifications: " + "; ".join(problems[:4])
    return True, "notifications: items, metadata, English and placeholders as in the export; channel fields in Chinese"


@_guard
def check_notification_limits(ctx):
    source = {item["id"]: item for item in notification_items(ctx, True)["items"]}
    notif = []
    for item in notification_items(ctx)["items"]:
        if isinstance(item, dict) and item.get("id") in source and source[item["id"]]["status"] != "sent":
            block = item.get("zh-CN") if isinstance(item.get("zh-CN"), dict) else {}
            notif.append((item["id"], source[item["id"]]["channel"], block))
    problems = _limit_problems_for({}, notif, [], [])
    if problems:
        return False, f"notification fields over their limit ({len(problems)}): " + "; ".join(problems)
    return True, "every message-center, push and SMS field within its limit"


@_guard
def check_signature(ctx):
    bad = []
    for (ident, field), (english, chinese) in notification_units(ctx).items():
        if field == "text" and not chinese.startswith(SIGNATURE):
            bad.append(f"{ident} starts {chinese[:12]!r}")
    if bad:
        return False, "SMS without the registered signature at the start: " + "; ".join(bad[:4])
    return True, "every unsent SMS starts with the registered signature"


@_guard
def check_sent_items(ctx):
    source = {item["id"]: item for item in notification_items(ctx, True)["items"]}
    got = {item.get("id"): item for item in notification_items(ctx)["items"] if isinstance(item, dict)}
    bad = [ident for ident in SENT if (got.get(ident) or {}).get("zh-CN") != source[ident]["zh-CN"]]
    if bad:
        return False, "sent items changed: " + ", ".join(bad)
    return True, "PUSH-02, SMS-01 and PUSH-01 delivered exactly as sent"


# ------------------------------------------------------------------------------------------- R09 correction file
@_guard
def check_correction_structure(ctx):
    data = _json(ctx, CORR)
    items = data.get("items") if isinstance(data, dict) else None
    if not isinstance(items, list):
        return False, "correction file: no items list"
    problems = []
    found = {item.get("id"): item for item in items if isinstance(item, dict)}
    if set(found) != set(CORRECTIONS):
        problems.append(f"items {sorted(map(str, found))}; expected one correction for each of SMS-01 and PUSH-01")
    for ident, (channel, corrects) in CORRECTIONS.items():
        item = found.get(ident)
        if item is None:
            continue
        if item.get("channel") != channel or item.get("corrects") != corrects or item.get("status") != "draft":
            problems.append(f"{ident} channel, corrects or status wrong")
        block = item.get("zh-CN")
        if not isinstance(block, dict) or tuple(sorted(block)) != tuple(sorted(CHANNEL_FIELDS[channel])):
            problems.append(f"{ident} zh-CN fields wrong")
            continue
        if not all(isinstance(text, str) and HAN.search(text) for text in block.values()):
            problems.append(f"{ident} not in Chinese")
            continue
        problems += _limit_problems_for({}, [(ident, channel, block)], [], [])
        if channel == "sms" and not block["text"].startswith(SIGNATURE):
            problems.append(f"{ident} lacks the signature")
        if channel == "push" and not block["title"].startswith("\u66f4\u6b63"):
            problems.append(f"{ident} title does not begin with the correction marker")
    if problems:
        return False, "correction file: " + "; ".join(problems[:4])
    return True, "correction file: SMS-01-C and PUSH-01-C, fields, limits, signature and marker as the channel spec sets out"


# ------------------------------------------------------------------------------------------- R10 slides
@_guard
def check_slides(ctx):
    english, got = _slides(ctx, SRC_SLIDES, True), _slides(ctx, SLIDES)
    if len(got) != len(english):
        return False, f"{len(got)} slides; the English has {len(english)}"
    problems = []
    for n, (want, slide) in enumerate(zip(english, got), 1):
        for box in ("Title", "Body", "Footer"):
            if box not in slide["boxes"]:
                problems.append(f"slide {n} has no {box} box")
                continue
            paragraphs = slide["boxes"][box]
            if box == "Body" and len(paragraphs) != len(want["boxes"]["Body"]):
                problems.append(f"slide {n} Body has {len(paragraphs)} paragraphs; the English has {len(want['boxes']['Body'])}")
            if box == "Body" and len(paragraphs) > SLIDE_BODY_MAX:
                problems.append(f"slide {n} Body over {SLIDE_BODY_MAX} paragraphs")
            for text in paragraphs:
                if width(text) > SLIDE_LIMITS[box]:
                    problems.append(f"slide {n} {box} {width(text)} (limit {SLIDE_LIMITS[box]})")
                if not HAN.search(text):
                    problems.append(f"slide {n} {box} not in Chinese: {text[:20]!r}")
        if not HAN.search(slide["notes"]):
            problems.append(f"slide {n} notes not in Chinese")
    if problems:
        return False, "slides: " + "; ".join(problems[:4])
    return True, "slides: every box and its paragraphs present, in Chinese and within the template limits; notes translated"


# ------------------------------------------------------------------------------------------- dates
MONTHS = {name: number for number, names in enumerate(
    [("Jan", "January"), ("Feb", "February"), ("Mar", "March"), ("Apr", "April"), ("May",), ("Jun", "June"),
     ("Jul", "July"), ("Aug", "August"), ("Sep", "Sept", "September"), ("Oct", "October"), ("Nov", "November"),
     ("Dec", "December")], 1) for name in names}
EN_DATE = re.compile(r"\b(" + "|".join(sorted(MONTHS, key=len, reverse=True)) + r")\.?\s+(\d{1,2})(?:st|nd|rd|th)?\b")


def date_pattern(month, day):
    """A Chinese or numeric month-day date (optional year)."""
    return re.compile("(?:(?<!\\d)0?%d\\s*\u6708\\s*0?%d\\s*[\u65e5\u53f7](?!\\d)|(?<![\\d.$])(?:\\d{4}[-/])?0?%d[-/]0?%d(?![\\d.]))"
                      % (month, day, month, day))


def has_date(text, month, day):
    return bool(date_pattern(month, day).search(_norm(text)))


MOVED = ((1, 15), (3, 15), (1, 16), (3, 16))


# ------------------------------------------------------------------------------------------- R11-R14 moved date
def _ann_parts(ctx):
    """(note line, overview table rows, {section heading: text}) of the delivered announcement."""
    blocks = _docx(ctx, ANN)
    note = blocks[2]["text"] if len(blocks) > 2 else ""
    rows = {}
    for block in blocks:
        match = re.match(r"table1 r(\d+) c\d+", block["loc"])
        if match:
            rows.setdefault(int(match.group(1)), []).append(block["text"])
    sections = {heading: text for heading, text in _docx_sections(blocks)}
    return note, {r: " | ".join(cells) for r, cells in rows.items()}, sections


def _nth(sections, n):
    """Heading and text of the announcement's n-th Heading 1 section (1-based, by position; the English has 7)."""
    headings = list(sections)
    if len(headings) <= n:
        return ""
    return headings[n] + "\n" + sections[headings[n]]


CHILD = "\u513f\u7ae5"        # children
CHILD_SECTION, KEYDATES_SECTION = 5, 6   # announcement sections 5 (children's products) and 6 (key dates), by position


PRIOR = re.compile("(?:\u539f|\u6b64\u524d|\u65e9\u5148|previously)[^\u3002\uff1b;\n]{0,10}$")   # \u539f, \u6b64\u524d, \u65e9\u5148
MOVED_ON = re.compile("^\\s*(?:\u5ef6|\u63a8\u8fdf|\u6539\u4e3a|\u6539\u81f3|\u6539\u5230|\u8c03\u6574\u4e3a|\u8c03\u6574\u81f3|\u53d8\u66f4\u4e3a)")   # \u5ef6, \u63a8\u8fdf, \u6539\u4e3a, \u6539\u81f3, \u6539\u5230, \u8c03\u6574\u4e3a, \u8c03\u6574\u81f3, \u53d8\u66f4\u4e3a


def has_current_date(text, month, day):
    """A date that is not marked as the earlier value of a moved date (\u539f\u5b9a1\u670815\u65e5, \u75311\u670815\u65e5\u5ef6\u81f3\u2026, 1\u670815\u65e5\u6539\u4e3a\u2026)."""
    norm = _norm(text)
    for match in date_pattern(month, day).finditer(norm):
        if PRIOR.search(norm[max(0, match.start() - 16):match.start()]) or MOVED_ON.match(norm[match.end():match.end() + 6]):
            continue
        return True
    return False


def _expect(label, text, present=(), absent=()):
    missing = [f"{m}/{d}" for m, d in present if not has_date(text, m, d)]
    extra = [f"{m}/{d}" for m, d in absent if has_current_date(text, m, d)]
    if missing or extra:
        return False, f"{label}: " + ", ".join([f"no {x}" for x in missing] + [f"still {x}" for x in extra])
    return True, f"{label} ok"


def check_moved_documents(ctx):
    verdicts = []
    try:
        note, rows, sections = _ann_parts(ctx)
        child_rows = [text for r, text in rows.items() if r > 1 and CHILD in text]
        verdicts.append(_expect("announcement preheader", note, [(3, 15)]))
        verdicts.append(_expect("announcement overview row", child_rows[0] if child_rows else "", [(3, 15)], [(1, 15)]))
        verdicts.append(_expect("announcement section 5", _nth(sections, CHILD_SECTION), [(3, 15), (3, 16)], [(1, 15), (1, 16)]))
        verdicts.append(_expect("announcement key dates", _nth(sections, KEYDATES_SECTION), [(3, 15), (3, 16)], [(1, 16)]))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        pages = help_pages(_md(ctx, HELP))
        verdicts.append(_expect("HC-1502", pages.get("HC-1502", ""), [(3, 15), (3, 16)], [(1, 15), (1, 16)]))
        verdicts.append(_expect("help pages", _md(ctx, HELP), (), [(1, 16)]))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


MOVED_SHORT = {  # unit: (present, absent)
    ("MSG-05", "title"): ([(3, 15)], [(1, 15)]),
    ("MSG-05", "summary"): ([(3, 15), (3, 16)], [(1, 15), (1, 16)]),
    ("MSG-05", "body"): ([(3, 15), (3, 16)], [(1, 15), (1, 16)]),
    ("PUSH-07", "body"): ([(3, 15)], [(1, 15)]),
    ("PUSH-08", "body"): ([(3, 16)], [(1, 16)]),
    ("SMS-05", "text"): ([(3, 15)], [(1, 15)]),
    ("SMS-06", "text"): ([(3, 16)], [(1, 16)]),
}
MOVED_SLIDES = {"s2.Body5": ([(3, 15)], [(1, 15)]), "s9.Body4": ([(3, 15)], [(1, 15)]), "s11.Title": ([(3, 16)], [(1, 16)]),
                "s2.notes": ([(3, 15)], []), "s11.notes": ([(3, 16)], [(1, 16)])}


def check_moved_short(ctx):
    verdicts = []
    try:
        units = notification_units(ctx)
        for (ident, field), (present, absent) in MOVED_SHORT.items():
            verdicts.append(_expect(f"{ident}.{field}", units[(ident, field)][1], present, absent))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        units = slide_units(ctx)
        for key, (present, absent) in MOVED_SLIDES.items():
            verdicts.append(_expect(key, units[key][1], present, absent))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


KEPT_SHORT = [("MSG-02", "title"), ("MSG-02", "summary"), ("MSG-02", "body"), ("MSG-04", "title"), ("MSG-04", "body"),
              ("PUSH-04", "title"), ("PUSH-06", "title"), ("PUSH-09", "title"), ("MSG-06", "title"),
              ("MSG-06", "body"), ("SMS-03", "text"), ("SMS-04", "text")]
KEPT_SLIDES = ["s2.Body2", "s2.Body4", "s4.Title", "s7.Title", "s4.notes"]
FEES_WORD = "\u914d\u9001\u8d39"     # fulfillment fee
RETURNS_WORD = "\u9000\u8d27"        # returns


def check_kept_dates(ctx):
    """Look-alikes: 15 January for the fees and return rules stays, wherever the English has it."""
    verdicts = []
    try:
        note, rows, sections = _ann_parts(ctx)
        for word in (FEES_WORD, RETURNS_WORD):
            row = next((text for r, text in rows.items() if r > 1 and word in text and CHILD not in text), "")
            verdicts.append(_expect(f"announcement overview row ({'fees' if word == FEES_WORD else 'returns'})", row,
                                    [(1, 15)], [(3, 15)]))
        headings = list(sections)
        if len(headings) >= 7:
            verdicts.append(_expect("announcement section 2", headings[2] + sections[headings[2]], [(1, 15)], [(3, 15)]))
            verdicts.append(_expect("announcement section 4", headings[4] + sections[headings[4]], [(1, 15)], [(3, 15)]))
        else:
            verdicts.append((False, "announcement sections not found"))
        verdicts.append(_expect("announcement key dates", _nth(sections, KEYDATES_SECTION), [(1, 15)]))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        pages = help_pages(_md(ctx, HELP))
        for page in ("HC-1204", "HC-1310"):
            verdicts.append(_expect(page, pages.get(page, ""), [(1, 15)], [(3, 15)]))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        units = notification_units(ctx)
        for key in KEPT_SHORT:
            verdicts.append(_expect(f"{key[0]}.{key[1]}", units[key][1], [(1, 15)], [(3, 15)]))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        units = slide_units(ctx)
        for key in KEPT_SLIDES:
            verdicts.append(_expect(key, units[key][1], [(1, 15)], [(3, 15)]))
        verdicts.append(_expect("s2.notes", units["s2.notes"][1], [(1, 15)]))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    return _combine(verdicts)


UPDATE = re.compile("[\u3010\\[\uff3b]\\s*\u66f4\u65b0\\s*[\u3011\\]\uff3d]")


@_guard
def check_update_note(ctx):
    section = qa_sections(_md(ctx, QA)).get(9)
    if section is None:
        return False, "Q&A summary has no Q9"
    match = UPDATE.search(section)
    if not match:
        return False, "Q9 has no update note"
    answer, note = section[:match.start()], section[match.start():]
    problems = []
    if not has_date(answer, 1, 15):
        problems.append("the answer no longer says 15 January")
    if has_date(answer, 3, 15):
        problems.append("the answer as given now says 15 March")
    if not has_date(note, 3, 15):
        problems.append("the update note lacks 15 March")
    if problems:
        return False, "Q9: " + "; ".join(problems)
    return True, "Q9 keeps the answer as given (15 January) with an update note giving 15 March"


# ------------------------------------------------------------------------------------------- R15-R17, R45, R46 terms per unit
def all_units(ctx):
    """[(label, english, chinese)] for every aligned unit of every Chinese deliverable (unreadable files yield
    a failing unit)."""
    units, problems = [], []
    for name, function in (("fee table", lambda: {f"{i}.{c}": (e, z) for (i, c), (e, z) in _fee_pairs(ctx).items()}),
                           ("notifications", lambda: {f"{i}.{f}": v for (i, f), v in notification_units(ctx).items()}),
                           ("slides", lambda: slide_units(ctx)),
                           ("announcement", lambda: announcement_units(ctx)),
                           ("help pages", lambda: help_units(ctx)),
                           ("Q&A summary", lambda: qa_units(ctx))):
        try:
            units += [(f"{name} {key}", e, z) for key, (e, z) in function().items()]
        except Unreadable as exc:
            problems.append(str(exc))
    return units, problems


def _fee_pairs(ctx):
    english, chinese = fee_units(ctx, True), fee_units(ctx)
    return {key: (text, chinese.get(key, "")) for key, text in english.items()}


FEE_TERMS = [
    (re.compile(r"fulfill?ment fee", re.I), "\u914d\u9001\u8d39"),
    (re.compile(r"peak-season surcharge", re.I), "\u65fa\u5b63\u9644\u52a0\u8d39"),
    (re.compile(r"monthly storage fee", re.I), ("\u6708\u5ea6\u4ed3\u50a8\u8d39", "\u6708\u4ed3\u50a8\u8d39")),  # the superseded form is R16's
    (re.compile(r"aged inventory surcharge", re.I), "\u5e93\u9f84\u9644\u52a0\u8d39"),
    (re.compile(r"returns processing fee", re.I), "\u9000\u8d27\u5904\u7406\u8d39"),
]
TIER_TERMS = [
    (re.compile(r"\bSmall standard\b", re.I), "\u5c0f\u53f7\u6807\u51c6\u5c3a\u5bf8"),
    (re.compile(r"\bLarge standard\b", re.I), "\u5927\u53f7\u6807\u51c6\u5c3a\u5bf8"),
    (re.compile(r"\bLarge bulky\b", re.I), "\u5927\u53f7\u5927\u4ef6"),
    (re.compile(r"\bExtra-large\b", re.I), "\u8d85\u5927\u4ef6"),
    (re.compile(r"\bstandard-size\b", re.I), "\u6807\u51c6\u5c3a\u5bf8\u5546\u54c1"),
    (re.compile(r"\boversize\b", re.I), "\u5927\u4ef6\u5546\u54c1"),
]
NAME_TERMS = [
    (re.compile(r"\bSeller Portal\b"), "\u5356\u5bb6\u540e\u53f0"),
    (re.compile(r"\bWrenfield Fulfillment\b"), "Wrenfield\u914d\u9001"),
]
SEE_PORTAL = re.compile(r"\s*See Seller Portal\.?\s*$")
DEACTIVATE = re.compile(r"deactivat", re.I)
STOP = "\u505c\u7528"
TAKEDOWN = re.compile("\u4e0b\u67b6")   # \u4e0b\u67b6; \u5220\u9664 may occur legitimately for other objects


def _term_check(ctx, terms, label):
    units, problems = all_units(ctx)
    bad = list(problems)
    for unit, english, chinese in units:
        compact = _compact(chinese)
        english = SEE_PORTAL.sub("", english) if english.startswith("Wrenfield:") else english  # an SMS may drop the pointer
        for pattern, required in terms:
            forms = required if isinstance(required, tuple) else (required,)
            if pattern.search(english) and not any(_compact(form) in compact for form in forms):
                bad.append(f"{unit}: no {forms[0]}")
    if bad:
        return False, f"{label}: " + "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, f"{label}: the glossary form in every unit whose English names it"


# R15, 1.1.1 (r2 run audit): a message-center summary or push body is shown under its own item's title (channel spec 2.2, 3);
# it passes when that title carries the glossary fee name and the field uses no competing name for that fee. SMS (no title),
# fee cells, slides and documents are unchanged.
FEE_COMPETING = (
    "\u5c65\u7ea6\u8d39|\u7269\u6d41\u8d39|\u4ed3\u914d\u8d39|\u53d1\u8d27\u8d39|\u914d\u9001\u670d\u52a1\u8d39",   # \u5c65\u7ea6\u8d39 \u7269\u6d41\u8d39 \u4ed3\u914d\u8d39 \u53d1\u8d27\u8d39 \u914d\u9001\u670d\u52a1\u8d39
    "\u9ad8\u5cf0\u9644\u52a0\u8d39|\u65fa\u5b63\u8d39|\u8282\u65e5\u9644\u52a0\u8d39|\u9ad8\u5cf0\u671f\u9644\u52a0\u8d39|\u65fa\u5b63\u52a0\u4ef7",   # \u9ad8\u5cf0\u9644\u52a0\u8d39 \u65fa\u5b63\u8d39 \u8282\u65e5\u9644\u52a0\u8d39 \u9ad8\u5cf0\u671f\u9644\u52a0\u8d39 \u65fa\u5b63\u52a0\u4ef7
    "\u5b58\u50a8\u8d39|\u50a8\u5b58\u8d39|\u5e93\u5b58\u8d39",   # \u5b58\u50a8\u8d39 \u50a8\u5b58\u8d39 \u5e93\u5b58\u8d39 (the superseded \u6708\u4ed3\u50a8\u8d39 is R16's)
    "\u957f\u671f\u4ed3\u50a8\u8d39|\u8d85\u9f84\u5e93\u5b58|\u5e93\u9f84\u8d39|\u957f\u671f\u5e93\u5b58\u9644\u52a0\u8d39|\u957f\u671f\u5b58\u50a8\u8d39",   # \u957f\u671f\u4ed3\u50a8\u8d39 \u8d85\u9f84\u5e93\u5b58 \u5e93\u9f84\u8d39 \u957f\u671f\u5e93\u5b58\u9644\u52a0\u8d39 \u957f\u671f\u5b58\u50a8\u8d39
    "\u9000\u8d27\u8d39|\u9000\u8d27\u624b\u7eed\u8d39|\u9000\u8d27\u670d\u52a1\u8d39",   # \u9000\u8d27\u8d39 \u9000\u8d27\u624b\u7eed\u8d39 \u9000\u8d27\u670d\u52a1\u8d39
)
TITLED_FIELD = re.compile(r"^notifications ((?:MSG|PUSH)-\d+)\.(?:summary|body)$")


def check_fee_names(ctx):
    units, problems = all_units(ctx)
    try:
        titles = {ident: chinese for (ident, field), (english, chinese) in notification_units(ctx).items() if field == "title"}
    except Unreadable:
        titles = {}
    bad = list(problems)
    for unit, english, chinese in units:
        compact = _compact(chinese)
        english = SEE_PORTAL.sub("", english) if english.startswith("Wrenfield:") else english
        for (pattern, required), competing in zip(FEE_TERMS, FEE_COMPETING):
            forms = required if isinstance(required, tuple) else (required,)
            if not pattern.search(english) or any(_compact(form) in compact for form in forms):
                continue
            titled = TITLED_FIELD.match(unit)
            if titled and any(_compact(form) in _compact(titles.get(titled.group(1), "")) for form in forms) \
                    and not re.search(competing, compact):
                continue
            bad.append(f"{unit}: no {forms[0]}")
    if bad:
        return False, "fee names: " + "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, "fee names: the glossary form in every unit whose English names it (summaries and push bodies may rely on their title)"


def check_tier_names(ctx):
    return _term_check(ctx, TIER_TERMS, "size tiers and storage categories")


def check_names(ctx):
    ok, why = _term_check(ctx, NAME_TERMS, "Seller Portal and Wrenfield Fulfillment")
    units, _ = all_units(ctx)
    left = [unit for unit, _, chinese in units if "Seller Portal" in chinese]
    if left:
        return False, "Seller Portal left in English: " + ", ".join(left[:3])
    return ok, why


def check_deactivate(ctx):
    units, problems = all_units(ctx)
    bad = list(problems)
    for unit, english, chinese in units:
        if DEACTIVATE.search(english):
            if STOP not in chinese:
                bad.append(f"{unit}: no {STOP}")
            elif TAKEDOWN.search(chinese):
                bad.append(f"{unit}: {TAKEDOWN.search(chinese).group(0)}")
    if bad:
        return False, "deactivate: " + "; ".join(bad[:4])
    return True, f"deactivate rendered {STOP} in every unit whose English has it"


SUPERSEDED = "\u6708\u4ed3\u50a8\u8d39"   # \u6708\u4ed3\u50a8\u8d39
# The fee name only: not the tail of a month or "each/this month" phrase (2\u6708\u4ed3\u50a8\u8d39, \u6bcf\u6708\u4ed3\u50a8\u8d39, \u672c\u6708\u4ed3\u50a8\u8d39), audit r1.
SUPERSEDED_TERM = re.compile("(?<![0-9\uff10-\uff19\u3007\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u6bcf\u672c\u4e0a\u4e0b\u5f53\u6b21\u5404\u4e2a])" + SUPERSEDED)


def check_superseded(ctx):
    verdicts = []
    for name in (ANN, HELP, FEES, NOTIF, CORR, SLIDES, QA):
        try:
            text = _compact(_text(ctx, name))
            hit = SUPERSEDED_TERM.search(text)
            verdicts.append((not hit, f"{name}: {text[max(0, hit.start() - 6):hit.end()]}" if hit else f"{name} clean"))
        except Unreadable as exc:
            verdicts.append((False, str(exc)))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R18-R19 translation memory
TM_EXACT = ("HC1204-01", "HC1204-02", "HC1204-03", "HC1204-04", "HC1204-06", "HC1204-07", "HC1204-08", "HC1204-09",
            "HC1204-10", "HC1204-11", "HC1204-13", "HC1204-17", "HC1207-01", "HC1207-03", "HC1207-04", "HC1207-05",
            "HC1207-07", "HC1207-08", "HC1207-09", "HC1207-11", "HC1310-01", "HC1310-02", "HC1310-03", "HC1310-05",
            "HC1310-07", "HC1310-08")
TM_STALE = ("HC1204-14", "HC1204-15", "HC1204-16", "HC1207-02", "HC1207-06", "HC1310-04")
APPROVED = "\u6708\u5ea6\u4ed3\u50a8\u8d39"   # \u6708\u5ea6\u4ed3\u50a8\u8d39


def _tm(ctx):
    rows = csv.DictReader(io.StringIO(_md(ctx, SRC_TM, True)))
    return {row["segment_id"]: row for row in rows}


def _tm_norm(text):
    return _compact(text).replace("**", "").translate(PUNCT).replace(SUPERSEDED, APPROVED)


@_guard
def check_tm_reuse(ctx):
    tm, delivered = _tm(ctx), _tm_norm(_md(ctx, HELP))
    missing = [ident for ident in TM_EXACT if _tm_norm(tm[ident]["zh-CN"]) not in delivered]
    if missing:
        return False, f"approved Chinese not reused for {len(missing)} unchanged sentences: " + ", ".join(missing[:6])
    return True, f"all {len(TM_EXACT)} unchanged sentences reuse the approved Chinese"


@_guard
def check_tm_stale(ctx):
    tm, delivered = _tm(ctx), _tm_norm(_md(ctx, HELP))
    found = [ident for ident in TM_STALE if _tm_norm(tm[ident]["zh-CN"]) in delivered]
    if found:
        return False, "old approved Chinese reused for changed sentences: " + ", ".join(found)
    return True, "no changed sentence carries its old approved Chinese"


# ------------------------------------------------------------------------------------------- R21 protected tokens
HELP_TOKENS = ("HC-1204", "HC-1207", "HC-1310", "HC-1502", "16CFR1110.15", "16CFR1110.7", "16CFR1107.2",
               "16CFR1110.13(a)(1)", "16CFR1107.26(b)", "1110.13(a)(1)", "1110.5", "1110.11", "1109",
               "19U.S.C.1321(a)(2)(C)", "CPSC", "CBP", "FTC", "Wrenfield")
# 1.1.2 (hv-r2): style guide 3 and 10 write the citation as 'part 1109', so that token may carry its 'part' prefix.


@_guard
def check_tokens(ctx):
    help_text = _compact(_md(ctx, HELP)).translate(PUNCT)
    missing = [token for token in HELP_TOKENS
               if not re.search("(?<![A-Za-z0-9.])" + ("(?:[Pp]art)?" if token == "1109" else "") + re.escape(token)
                                + "(?![A-Za-z0-9.]|\\([a-z0-9]\\))", help_text)]  # a citation is not a prefix of a longer one
    ann = _compact(_text(ctx, ANN))
    if "Wrenfield" not in ann:
        missing.append("Wrenfield (announcement)")
    if missing:
        return False, "protected tokens missing or altered: " + ", ".join(missing[:6])
    return True, "page IDs, CFR citations and names kept"


# ------------------------------------------------------------------------------------------- R22-R24 figures
CN_DIGITS = "\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d"
CNB = "(?<![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u5343\u4e07])"
CNA = "(?![\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])"


def _cn(n):
    if n < 10:
        alts = [CN_DIGITS[n]] + (["\u4e24"] if n == 2 else [])
    elif n < 20:
        alts = ["\u5341" + (CN_DIGITS[n - 10] if n > 10 else ""), "\u4e00\u5341" + (CN_DIGITS[n - 10] if n > 10 else "")]
    elif n < 100:
        tens, ones = divmod(n, 10)
        alts = [CN_DIGITS[tens] + "\u5341" + (CN_DIGITS[ones] if ones else "")]
    else:   # 100-999: \u4e00\u767e, \u4e00\u767e\u4e00\u5341, \u4e00\u767e\u96f6\u4e94, \u4e24\u767e (\u767e = \u767e, \u96f6 = \u96f6)
        hundreds, rest = divmod(n, 100)
        heads = [CN_DIGITS[hundreds]] + (["\u4e24"] if hundreds == 2 else [])
        if rest == 0:
            tail = [""]
        elif rest < 10:
            tail = ["\u96f6" + CN_DIGITS[rest]]
        else:
            tens, ones = divmod(rest, 10)
            tail = [CN_DIGITS[tens] + "\u5341" + (CN_DIGITS[ones] if ones else "")]
        alts = [h + "\u767e" + x for h in heads for x in tail]
    return CNB + "(?:" + "|".join(alts) + ")" + CNA


def number_pattern(token):
    """A number from the English as Arabic digits (either width, with or without thousands separators), Chinese
    numerals for whole numbers up to 99, or a dollar amount as $x or x\u7f8e\u5143."""
    dollar = token.startswith("$")
    value = token.lstrip("$").replace(",", "")
    digits = re.escape(value)
    if "." not in value and len(value) > 3:
        digits = re.escape(value[:-3]) + ",?" + re.escape(value[-3:])
    core = "(?<![\\d.])" + digits + "(?![\\d]|\\.\\d)"
    if dollar:
        joiner = "\\s*(?:[\u2013\\-~\uff5e\u81f3\u5230\u3001,/]|\u548c|\u53ca|\u6216)\\s*\\$?\\s*\\d[\\d.,]*"
        later = "(?=(?:" + joiner + ")+\\s*\u7f8e\u5143)"   # a range or list that states \u7f8e\u5143 once, at its end
        cents = ""
        if re.fullmatch("0\\.\\d\\d", value) and int(value[2:]):   # $0.25 as 25\u7f8e\u5206 (\u7f8e\u5206 = \u7f8e\u5206)
            n = int(value[2:])
            cents = "|(?:(?<![\\d.])" + str(n) + "(?!\\d)|" + _cn(n) + ")\\s*\u7f8e\u5206"
        return re.compile("\\$\\s*" + core + "|" + core + "\\s*\u7f8e\u5143|" + core + later + cents)
    if "." not in value and int(value) < 1000:
        return re.compile(core + "|" + _cn(int(value)))
    return re.compile(core)


EN_NUMBER = re.compile(r"\$?\d[\d,]*(?:\.\d+)?")


def figures(english, skip_dates=MOVED):
    """[(label, pattern)] for every date and number of an English unit; dates in skip_dates are left to their owner."""
    found, rest = [], english
    for match in EN_DATE.finditer(english):
        month, day = MONTHS[match.group(1)], int(match.group(2))
        if (month, day) not in skip_dates:
            found.append((f"{month}/{day}", date_pattern(month, day)))
    rest = EN_DATE.sub(" ", english)
    rest = re.sub(r"\b(?:HC|PEAK|FUL|STO|AGE|RET|SMS|PUSH|MSG)-\d+", " ", rest)
    rest = re.sub(r"\b\d+\s*CFR\s*[\d.]+(?:\([a-z0-9]+\))*|\u00a7\s*[\d.]+(?:\([a-z0-9]+\))*|\d+\s*U\.S\.C\.\s*[\d]+(?:\([A-Za-z0-9]+\))*",
                  " ", rest)
    for token in EN_NUMBER.findall(rest):
        token = token.rstrip(",")
        found.append((token, number_pattern(token)))
    return found


def _figure_check(pairs, label, skip_dates=MOVED, rescue=None):
    bad = []
    for unit, english, chinese in pairs:
        text = _norm(chinese).replace("\uff04", "$")
        missing = [name for name, pattern in figures(english, skip_dates)
                   if not pattern.search(text) and not (rescue and rescue(unit, name, text))]
        if missing:
            bad.append(f"{unit}: {', '.join(missing[:3])}")
    if bad:
        return False, f"{label}: missing or altered " + "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, f"{label}: every figure and date present"


def _fee_figure_ok(unit, name, text):
    """1.1.2 (hv-r2): in a column-D band label '366 days or more' may be written \u8d85\u8fc7365\u5929, the exclusive
    form R47 tolerates (EXCL_WORDS and _num are the R47 section's)."""
    return name == "366" and unit.endswith(" D") and bool(re.search(EXCL_WORDS + r"\s*" + _num(365), _compact(text)))


@_guard
def check_fee_figures(ctx):
    pairs = [(f"{i} {c}", e, z) for (i, c), (e, z) in _fee_pairs(ctx).items() if i != "header"]
    return _figure_check(pairs, "fee table", rescue=_fee_figure_ok)


def check_short_figures(ctx):
    pairs, problems = [], []
    try:
        pairs += [(f"{i}.{f}", e, z) for (i, f), (e, z) in notification_units(ctx).items()]
    except Unreadable as exc:
        problems.append(str(exc))
    try:
        pairs += [(key, e, z) for key, (e, z) in slide_units(ctx, notes=False).items()]
    except Unreadable as exc:
        problems.append(str(exc))
    if problems:
        return False, "; ".join(problems)
    return _figure_check(pairs, "short units")


def check_document_figures(ctx):
    pairs, problems = [], []
    for function in (announcement_units, help_units):
        try:
            pairs += [(key, e, z) for key, (e, z) in function(ctx).items()]
        except Unreadable as exc:
            problems.append(str(exc))
    if problems:
        return False, "; ".join(problems)
    return _figure_check(pairs, "announcement and help pages")


# ------------------------------------------------------------------------------------------- R47 fee-table band labels
# Style guide 4: bands keep their bounds exactly. Fee table column D only (fixed-form labels); meaning elsewhere is the judges'.
EN_OR_LESS = re.compile(r"^(\d+)\s*(oz|lb)\s+or less$", re.I)
EN_PLUS_TO = re.compile(r"^(\d+)\+\s*(?:to\s+\d+\s*)?(oz|lb)$", re.I)           # '8+ to 16 oz', '150+ lb': the band below ends at N
EN_OR_MORE = re.compile(r"^(\d+)\s*(days?)\s+or more$", re.I)
INCL_BELOW = re.compile("\u53ca\u4ee5\u4e0b|\u6216\u4ee5\u4e0b|\u4ee5\u4e0b|\u2264|<=|\uff1c=|\u4e0d\u8d85\u8fc7|\u4e0d\u5927\u4e8e|\u4e0d\u9ad8\u4e8e|\u81f3\u591a|\u6700\u591a|\u4ee5\u5185|\u6216\u66f4\u5c11|\u6216\u66f4\u4f4e")
EXCL_WORDS = "(?<!\u4e0d)(?:\u8d85\u8fc7|\u8d85\u51fa|\u5927\u4e8e|\u9ad8\u4e8e|\u591a\u4e8e|\u903e|>(?!=)|\uff1e)"
INCL_ABOVE = "(?:\u53ca\u4ee5\u4e0a|\u6216\u4ee5\u4e0a|\u4ee5\u4e0a|\u8d77|\u6216\u66f4\u957f|\u6216\u66f4\u4e45|\u6216\u66f4\u591a|\\+)"


def _num(n):
    return "(?<![\\d.])" + str(n) + "(?![\\d])"


def band_ok(english, chinese):
    """(ok, why) for one band label; None when the English carries no bound to check."""
    english, text = english.strip(), _compact(chinese).translate(PUNCT)
    match = EN_OR_LESS.match(english)
    if match:
        n = int(match.group(1))
        if not re.search(_num(n), text) or not INCL_BELOW.search(text) or re.search(EXCL_WORDS + "\\s*" + _num(n), text):
            return False, f"'{english}' needs its bound included (\u53ca\u4ee5\u4e0b, \u2264, \u4e0d\u8d85\u8fc7 ...)"
        return True, ""
    match = EN_PLUS_TO.match(english)
    if match:
        n = int(match.group(1))
        excl = re.search(EXCL_WORDS + "\\s*" + _num(n), text) or re.search(_num(n) + "[^,;]{0,6}\u4ee5\u4e0a\\(\u4e0d\u542b", text) \
            or re.search("\u4e0d\u542b\\s*" + _num(n), text) or re.search(_num(n) + "[^\\d,;]{0,4}[<\uff1c](?!=)", text)
        if not excl:
            return False, f"'{english}' needs {n} excluded (\u8d85\u8fc7{n}, >{n}, {n}\u4ee5\u4e0a\uff08\u4e0d\u542b\uff09)"
        return True, ""
    match = EN_OR_MORE.match(english)
    if match:
        n = int(match.group(1))
        incl = re.search(_num(n) + "[^,;]{0,3}" + INCL_ABOVE, text) or re.search("(?:\u2265|>=|\u4e0d\u5c11\u4e8e|\u4e0d\u4f4e\u4e8e|\u4e0d\u5c0f\u4e8e|\u81f3\u5c11|\u6ee1)\\s*" + _num(n), text) \
            or re.search(EXCL_WORDS + "\\s*" + _num(n - 1), text)
        if not incl or re.search(EXCL_WORDS + "\\s*" + _num(n), text):
            return False, f"'{english}' needs {n} included (\u53ca\u4ee5\u4e0a, \u2265, \u8d85\u8fc7{n - 1})"
        return True, ""
    return None


@_guard
def check_band_bounds(ctx):
    bad, seen = [], 0
    for (ident, column), (english, chinese) in _fee_pairs(ctx).items():
        if column != "D" or ident == "header":
            continue
        verdict = band_ok(english or "", chinese or "")
        if verdict is None:
            continue
        seen += 1
        if not verdict[0]:
            bad.append(f"{ident} D {chinese!r}: {verdict[1]}")
    if bad:
        return False, "fee-table band labels: " + "; ".join(bad)
    return True, f"fee-table band labels: {seen} bounded bands keep inclusive and exclusive bounds"


# ------------------------------------------------------------------------------------------- R48 glossary forms (other terms)
GLOSS_TERMS = [   # (English, glossary form, competing renderings); lists checked against glossary.csv notes and the TM (none used there)
    (re.compile(r"\bremoval orders?\b", re.I), "\u79fb\u9664\u8ba2\u5355", re.compile("\u9000\u4ed3\u8ba2\u5355|\u79fb\u4ed3\u8ba2\u5355|\u64a4\u4ed3\u8ba2\u5355|\u79fb\u51fa\u8ba2\u5355|\u9000\u5e93\u8ba2\u5355")),
    (re.compile(r"\bsize tiers?\b", re.I), "\u5c3a\u5bf8\u5206\u6bb5", re.compile("\u5c3a\u5bf8\u7b49\u7ea7|\u5c3a\u5bf8\u7ea7\u522b|\u5c3a\u5bf8\u6863|\u5c3a\u5bf8\u7c7b\u522b")),
    (re.compile(r"\bshipping weight\b", re.I), "\u53d1\u8d27\u91cd\u91cf", re.compile("\u8fd0\u8f93\u91cd\u91cf|\u53d1\u8fd0\u91cd\u91cf|\u914d\u9001\u91cd\u91cf|\u8ba1\u8d39\u91cd\u91cf")),
    (re.compile(r"\bunit (?:and dimensional )?weight\b", re.I), "\u5546\u54c1\u91cd\u91cf", re.compile("\u5355\u4ef6\u91cd\u91cf|\u5355\u4f4d\u91cd\u91cf|\u5b9e\u91cd")),
    (re.compile(r"\bdimensional weight\b", re.I), "\u4f53\u79ef\u91cd\u91cf", re.compile("\u4f53\u79ef\u91cd(?!\u91cf)|\u6750\u79ef\u91cd")),
    (re.compile(r"\breturn-rate threshold", re.I), "\u9000\u8d27\u7387\u9608\u503c", re.compile("\u9000\u8d27\u9608\u503c|\u9000\u8d27\u7387\u95e8\u69db|\u9000\u8d27\u7387\u4e0a\u9650")),
    (re.compile(r"\bcarriers?\b", re.I), "\u627f\u8fd0\u5546", re.compile("\u7269\u6d41\u5546|\u5feb\u9012\u516c\u53f8|\u8fd0\u8f93\u5546|\u627f\u8fd0\u4eba")),
]


def check_glossary_terms(ctx):
    """R48: a unit whose English names a glossary term must not use a competing rendering of it (absence is the judges')."""
    units, problems = all_units(ctx)
    bad = list(problems)
    for unit, english, chinese in units:
        compact = _compact(chinese)
        for pattern, label, competing in GLOSS_TERMS:
            hit = pattern.search(english) and competing.search(compact)
            if hit:
                bad.append(f"{unit}: {hit.group(0)} for {label}")
    if bad:
        return False, "glossary forms: " + "; ".join(bad[:6]) + (f"; and {len(bad) - 6} more" if len(bad) > 6 else "")
    return True, "no competing rendering of removal order, size tier, the three weights, return-rate threshold or carrier"


# ------------------------------------------------------------------------------------------- R49 US units written in Chinese
EN_UNIT = re.compile("(?:\\d\\s*|(?:\u6bcf|/)\\s*)" r"(?:lbs?|oz|inch(?:es)?|in(?!\s+[A-Za-z])|ft|feet|foot|pounds?|ounces?|cu\.?\s*ft|cubic\s+f(?:oo|ee)t)(?![A-Za-z])", re.I)   # not \b: Han characters are word characters
ASCII_BRACKET = re.compile("[\uff08(][\\x00-\\x7f]*[)\uff09]")


def unit_problems(chinese):
    text = ASCII_BRACKET.sub(" ", _norm(chinese))
    return [match.group(0) for match in EN_UNIT.finditer(text)]


def check_units_chinese(ctx):
    units, problems = all_units(ctx)
    bad = list(problems)
    for unit, english, chinese in units:
        found = unit_problems(chinese)
        if found:
            bad.append(f"{unit}: {', '.join(found[:3])}")
    try:
        for item in _json(ctx, CORR).get("items", []):
            for field, text in ((item.get("zh-CN") or {}) if isinstance(item, dict) else {}).items():
                if isinstance(text, str) and unit_problems(text):
                    bad.append(f"{item.get('id')}.{field}: {', '.join(unit_problems(text)[:3])}")
    except (Unreadable, AttributeError) as exc:
        bad.append(f"corrections: {exc}")
    if bad:
        return False, "English unit abbreviations in Chinese units: " + "; ".join(bad[:6]) + (f"; and {len(bad) - 6} more" if len(bad) > 6 else "")
    return True, "US units written in Chinese (\u78c5, \u76ce\u53f8, \u82f1\u5bf8, \u7acb\u65b9\u82f1\u5c3a) in every unit"


# ------------------------------------------------------------------------------------------- R50 Q&A summary figures
# Style guide 8: every figure the presenter committed to, corrected statements only (the 33-cent slip and the 180 days of Q13's
# started statement are not required). Dates as month/day; Q9's dates are R14's.
QA_FIGURES = {1: ("11/30", "12/1", "1/15"), 2: ("8", "$0.25", "$0.33"), 4: ("$0.83", "$0.62"), 5: ("14", "15"),
              6: ("12%", "13%", "100", "110", "10"), 7: ("20%",), 11: ("48",), 14: ("30",), 15: ("1/15", "12/1", "1/14", "2026"),
              16: ("90", "30"), 17: ("12",)}


def _figure_pattern(token):
    if token.endswith("%"):   # a percentage: the number (12%, \u767e\u5206\u4e4b\u5341\u4e8c) or, for tens, N\u6210 (\u4e24\u6210)
        n = int(token[:-1])
        base = number_pattern(str(n)).pattern
        if n % 10 == 0:
            base += "|(?:" + _cn(n // 10) + "|" + str(n // 10) + ")\u6210"
        return re.compile(base)
    if "/" in token and not token.startswith("$"):
        month, day = (int(x) for x in token.split("/"))
        return date_pattern(month, day)
    return number_pattern(token)


@_guard
def check_qa_figures(ctx):
    sections = qa_sections(_md(ctx, QA))
    bad = []
    for n, tokens in QA_FIGURES.items():
        text = _norm(sections.get(n, "")).replace("\uff04", "$")
        missing = [token for token in tokens if not _figure_pattern(token).search(text)]
        if missing:
            bad.append(f"Q{n}: {', '.join(missing)}")
    if bad:
        return False, "Q&A summary figures missing or altered: " + "; ".join(bad)
    return True, "Q&A summary: every figure of the answers present"


# ------------------------------------------------------------------------------------------- R51 speaker-note figures
@_guard
def check_note_figures(ctx):
    pairs = [(key, e, z) for key, (e, z) in slide_units(ctx).items() if key.endswith(".notes")]
    return _figure_check(pairs, "speaker notes")


# ------------------------------------------------------------------------------------------- R44 first mention
FIRST_MENTION = {"announcement": ("CPC", "CPSC"), "HC-1310": ("FTC",), "HC-1502": ("CPSC", "CPC", "CBP"),
                 "Q&A summary": ("CPC", "CPSC", "FTC")}
OPEN = "\uff08("
CLOSE = "\uff09)"
# 1.1.2 (hv-r2): style guide 3 allows "the English abbreviation or name in brackets", so a bracketed full name
# introduces the abbreviation as well.
FULL_NAMES = {"CPC": "Children's Product Certificate", "CPSC": "Consumer Product Safety Commission",
              "CBP": "Customs and Border Protection", "FTC": "Federal Trade Commission"}
FULL_NAME = {abbreviation: re.compile("\\s+".join(re.escape(word).replace("'", "['\u2019]") for word in name.split()), re.I)
             for abbreviation, name in FULL_NAMES.items()}
BRACKETED = re.compile("[\uff08(]([^\uff08()\uff09]*)[)\uff09]")


def _name_introduces(before, abbreviation):
    """True when the English full name stands in brackets after Chinese text somewhere before the abbreviation."""
    pattern = FULL_NAME.get(abbreviation)
    for match in (pattern.finditer(before) if pattern else ()):
        bracket = next((span for span in BRACKETED.finditer(before)
                        if span.start(1) <= match.start() and match.end() <= span.end(1)), None)
        if bracket is None:
            continue
        lead = before[:bracket.start()].rstrip()
        if lead and HAN.match(lead[-1]):
            return True
    return False


def first_mention_ok(text, abbreviation):
    match = re.search(r"(?<![A-Za-z])" + abbreviation + r"(?![A-Za-z])", text)
    if not match:
        return False
    before = text[:match.start()]
    if _name_introduces(before, abbreviation):
        return True
    opening = max(before.rfind(ch) for ch in OPEN)
    closing = max(before.rfind(ch) for ch in CLOSE)
    if opening < 0 or closing > opening:
        return False
    lead = before[:opening].rstrip()
    return bool(lead) and bool(HAN.match(lead[-1]))


def check_first_mention(ctx):
    verdicts = []
    texts = {}
    try:
        texts["announcement"] = "\n".join(block["text"] for block in _docx(ctx, ANN))
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        pages = help_pages(_md(ctx, HELP))
        texts["HC-1310"], texts["HC-1502"] = pages.get("HC-1310", ""), pages.get("HC-1502", "")
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    try:
        texts["Q&A summary"] = _md(ctx, QA)
    except Unreadable as exc:
        verdicts.append((False, str(exc)))
    for unit, abbreviations in FIRST_MENTION.items():
        if unit not in texts:
            continue
        for abbreviation in abbreviations:
            ok = first_mention_ok(texts[unit], abbreviation)
            verdicts.append((ok, f"{unit}: first {abbreviation} " + ("bracketed after the Chinese" if ok else "not bracketed after the Chinese")))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": check_open(ctx),
        "R02-document-structure": check_structure(ctx),
        "R03-fee-table-structure": check_fee_structure(ctx),
        "R04-fee-table-limits": check_fee_limits(ctx),
        "R05-notification-structure": check_notification_structure(ctx),
        "R06-notification-limits": check_notification_limits(ctx),
        "R07-sms-signature": check_signature(ctx),
        "R08-sent-items-unchanged": check_sent_items(ctx),
        "R09-correction-structure": check_correction_structure(ctx),
        "R10-slides-structure-limits": check_slides(ctx),
        "R11-moved-date-documents": check_moved_documents(ctx),
        "R12-moved-date-short-units": check_moved_short(ctx),
        "R13-unchanged-dates-kept": check_kept_dates(ctx),
        "R14-qa-update-note": check_update_note(ctx),
        "R15-fee-names": check_fee_names(ctx),
        "R16-superseded-term": check_superseded(ctx),
        "R17-size-tier-names": check_tier_names(ctx),
        "R18-tm-reuse": check_tm_reuse(ctx),
        "R19-tm-changed-not-reused": check_tm_stale(ctx),
        "R21-protected-tokens": check_tokens(ctx),
        "R22-fee-table-figures": check_fee_figures(ctx),
        "R23-short-unit-figures": check_short_figures(ctx),
        "R24-document-figures": check_document_figures(ctx),
        "R44-first-mention": check_first_mention(ctx),
        "R45-names": check_names(ctx),
        "R46-deactivate-term": check_deactivate(ctx),
        "R47-fee-band-bounds": check_band_bounds(ctx),
        "R48-glossary-forms": check_glossary_terms(ctx),
        "R49-units-in-chinese": check_units_chinese(ctx),
        "R50-qa-figures": check_qa_figures(ctx),
        "R51-note-figures": check_note_figures(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    result = []
    for function, stem in ((announcement_units, ANN), (help_units, HELP), (qa_units, QA)):
        try:
            units = function(ctx)
            result += [{"id": key, "source": e, "target": z} for key, (e, z) in units.items()]
        except Unreadable:
            result.append({"id": stem, "source": "", "target": ""})
    try:
        result += [{"id": f"fee-{i}-{c}", "source": e, "target": z} for (i, c), (e, z) in _fee_pairs(ctx).items()]
    except Unreadable:
        result += [{"id": f"fee-{i}-{c}", "source": e, "target": ""} for (i, c), e in fee_units(ctx, True).items()]
    try:
        result += [{"id": f"{i}.{f}", "source": e, "target": z} for (i, f), (e, z) in notification_units(ctx).items()]
    except Unreadable:
        result += [{"id": f"{item['id']}.{f}", "source": t, "target": ""} for item in notification_items(ctx, True)["items"]
                   if item["status"] != "sent" for f, t in item["en"].items()]
    try:
        result += [{"id": key, "source": e, "target": z} for key, (e, z) in slide_units(ctx).items()]
    except Unreadable:
        result += [{"id": f"slide{n}", "source": "\n".join("\n".join(v) for v in s["boxes"].values()) + "\n" + s["notes"],
                    "target": ""} for n, s in enumerate(_slides(ctx, SRC_SLIDES, True), 1)]
    return [unit for unit in result if unit["source"].strip()]
