"""Deterministic checks and MQM unit alignment for park-tours-en-zh."""
import json
import re

from tools.mtm import formats

BROCHURE = "divide-desert-brochure.zh-CN.docx"
DECK = "agent-deck.zh-CN.pptx"
OTA = "ota-listing.zh-CN.json"
WECHAT = "wechat-article.zh-CN.md"
GUIDE = "pre-departure-guide.zh-CN.docx"
SMS = "sms-reminders.zh-CN.json"
TRAINING = "agent-training.zh-CN.srt"
QUERIES = "translator-queries.en.md"
# Inputs are keyed by their path under the client's folders (1.1.0).
SRC_BROCHURE = "copy/divide-desert-brochure.en.docx"
SRC_DECK = "copy/agent-deck.en.pptx"
SRC_LISTING = "copy/listing-source.en.xlsx"
SRC_WECHAT = "copy/wechat-article.en.md"
SRC_GUIDE = "copy/pre-departure-guide.en.docx"
SRC_SMS = "copy/sms-reminders.en.json"
SRC_TRAINING = "copy/agent-training.en.srt"
OLD_BROCHURE = "previous/brochure-2025.zh-CN.docx"

# ------------------------------------------------------------------------------------------- packet limits
# deck-box-spec.en.md section 3; every character counts one, line breaks inside a box are not counted.
DECK_LIMITS = {
    1: {"Title": 16, "Body": 50, "Callout": 12},
    2: {"Title": 16, "Body": 48, "Callout": 16},
    3: {"Title": 16, "Body": 70, "Callout": 16, "Footnote": 30},
    4: {"Title": 16, "Body": 66, "Callout": 16},
    5: {"Title": 16, "Body": 50, "Callout": 16},
    6: {"Title": 16, "Body": 86, "Callout": 10, "Footnote": 32},
    7: {"Title": 16, "Body": 56, "Callout": 10},
    8: {"Title": 16, "Body": 66, "Callout": 12},
    9: {"Title": 16, "Body": 66, "Callout": 14},
    10: {"Title": 16, "Body": 80, "Callout": 18},
    11: {"Title": 16, "Body": 112, "Footnote": 16},
    12: {"Title": 16, "Body": 76, "Callout": 22},
}
# ota-field-spec.en.md section 3; every character counts one.
OTA_LIMITS = {"title": 30, "selling_points": 20, "booking_notice": 180, "inclusions": 120, "exclusions": 100}
OTA_KEYS = ("code", "title", "selling_points", "booking_notice", "inclusions", "exclusions")
# china-market-style-sheet.en.md section 7.2.
WECHAT_TITLE = 64
WECHAT_SUMMARY = 120
# yuanling/sms-gateway-spec.en.md header notes: one segment of 70 characters, the 6-character signature 【远岭国旅】 that
# the gateway adds included, so the delivered text has at most 64; every character counts one.
SMS_SIGNATURE = "\u3010远岭国旅\u3011"
SMS_SEGMENT = 70
SMS_TEXT_LIMIT = SMS_SEGMENT - len(SMS_SIGNATURE)
SMS_KEYS = ("id", "journeys", "send", "text")
# yuanling/training-video-spec.en.md header notes: 2 lines a cue, 16 characters a line, 9 characters a second (len();
# the break between lines does not count).
SRT_LINES, SRT_LINE, SRT_CPS = 2, 16, 9


def sms_problems(data):
    """The gateway limit on a parsed SMS file (shared with build.py): text plus signature within one segment."""
    problems = []
    for message in data.get("messages", []) if isinstance(data, dict) else []:
        text = message.get("text") if isinstance(message, dict) else None
        if isinstance(text, str) and len(text) + len(SMS_SIGNATURE) > SMS_SEGMENT:
            problems.append(f"{message.get('id')}: {len(text)} + {len(SMS_SIGNATURE)} characters (limit {SMS_SEGMENT})")
    return problems


def srt_problems(cues):
    """The training-video limits on parsed cues (shared with build.py)."""
    from tools.mtm import formats as _formats

    problems = []
    for cue in cues:
        lines = cue["lines"]
        if len(lines) > SRT_LINES:
            problems.append(f"cue {cue['index']}: {len(lines)} lines")
        long = [len(line) for line in lines if len(line) > SRT_LINE]
        if long:
            problems.append(f"cue {cue['index']}: a line of {max(long)} characters")
        seconds = (_formats.srt_ms(cue["end"]) - _formats.srt_ms(cue["start"])) / 1000
        characters = sum(len(line) for line in lines)
        if seconds <= 0 or characters / seconds > SRT_CPS:
            problems.append(f"cue {cue['index']}: {characters / seconds if seconds > 0 else 0:.1f} characters a second")
    return problems


def box_length(text):
    return len(text.replace("\n", "").replace("\v", "").replace("\r", ""))


def wechat_card(lines):
    """(title, summary): the text after '# ' on the first non-empty line and after '>' on the next non-empty line."""
    content = [line for line in lines if line.strip()]
    title = re.match(r"#[ \t]+(.+?)\s*$", content[0]) if content else None
    summary = re.match(r">[ \t]*(.+?)\s*$", content[1]) if len(content) > 1 else None
    return (title.group(1) if title else None), (summary.group(1) if summary else None)


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05", "0123456789:.%")
SPACES = re.compile(r"[ \t\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]+")


def _norm(text):
    return text.translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _combine(verdicts):
    ordered = [why for ok, why in verdicts if not ok] + [why for ok, why in verdicts if ok]
    return all(ok for ok, _ in verdicts), "; ".join(ordered)


# ------------------------------------------------------------------------------------------- readers
def _docx_blocks(ctx, name=BROCHURE):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _deck(ctx, name=DECK, source=False):
    """[{'boxes': {name: text}, 'notes': str}] per slide, or (None, reason)."""
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        import pptx

        slides = []
        for slide in pptx.Presentation(str(path)).slides:
            boxes = {}
            for shape in slide.shapes:
                if getattr(shape, "has_text_frame", False) and shape.has_text_frame and shape.text_frame.text.strip():
                    boxes[shape.name] = boxes.get(shape.name, "") + shape.text_frame.text
                elif getattr(shape, "has_table", False) and shape.has_table:
                    boxes[shape.name] = "\n".join(cell.text for row in shape.table.rows for cell in row.cells)
            notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            slides.append({"boxes": boxes, "notes": notes})
        return slides, ""
    except Exception as exc:
        return None, name + " cannot be read as PPTX: " + type(exc).__name__


def _deck_text(slides):
    return "\n".join(text for slide in slides for text in [*slide["boxes"].values(), slide["notes"]])


def _ota(ctx):
    path = ctx.output(OTA)
    if path is None:
        return None, OTA + " is missing"
    try:
        return json.loads(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, OTA + " is not UTF-8 JSON: " + type(exc).__name__


def _ota_products(ctx):
    """{code: product dict} for the delivered products that are objects with a string code, or (None, reason)."""
    data, reason = _ota(ctx)
    if data is None:
        return None, reason
    products = data.get("products") if isinstance(data, dict) else None
    if not isinstance(products, list):
        return None, OTA + " has no products array"
    return {item["code"]: item for item in products if isinstance(item, dict) and isinstance(item.get("code"), str)}, ""


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for item in value.values():
            yield from _strings(item)


def _ota_text(ctx):
    data, reason = _ota(ctx)
    if data is None:
        return None, reason
    return "\n".join(_strings(data)), ""


def _field(products, code, field):
    product = products.get(code, {})
    value = product.get(field)
    return value if isinstance(value, str) else "\n".join(_strings(value)) if value is not None else ""


def _md(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig").replace("\r\n", "\n").replace("\r", "\n"), ""
    except UnicodeError:
        return None, name + " is not UTF-8 text"


def _sms(ctx):
    path = ctx.output(SMS)
    if path is None:
        return None, SMS + " is missing"
    try:
        return json.loads(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, SMS + " is not UTF-8 JSON: " + type(exc).__name__


def _sms_texts(ctx):
    """{message id: text} for the delivered messages ('' where a text is not a string), or (None, reason)."""
    data, reason = _sms(ctx)
    if data is None:
        return None, reason
    messages = data.get("messages") if isinstance(data, dict) else None
    if not isinstance(messages, list):
        return None, SMS + " has no messages array"
    return {item["id"]: item.get("text") if isinstance(item.get("text"), str) else "" for item in messages
            if isinstance(item, dict) and isinstance(item.get("id"), str)}, ""


def _training(ctx, source=False):
    """Parsed cues of the delivered (or the English) subtitles, or (None, reason)."""
    path = ctx.input(SRC_TRAINING) if source else ctx.output(TRAINING)
    if path is None:
        return None, TRAINING + " is missing"
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, TRAINING + " is not a valid SRT file: " + type(exc).__name__


def _texts(ctx, names):
    """[(label, text or None, reason)] for the named deliverables; 'ota-RMH5-notice' style labels address one field."""
    result = []
    for label in names:
        if label == "guide":
            blocks, reason = _docx_blocks(ctx, GUIDE)
            result.append((label, "\n".join(block["text"] for block in blocks) if blocks is not None else None, reason))
        elif label == "sms":
            texts, reason = _sms_texts(ctx)
            result.append((label, "\n".join(texts.values()) if texts is not None else None, reason))
        elif label == "training":
            cues, reason = _training(ctx)
            result.append((label, "\n".join(line for cue in cues for line in cue["lines"]) if cues is not None else None,
                           reason))
        elif label == "brochure":
            blocks, reason = _docx_blocks(ctx)
            result.append((label, "\n".join(block["text"] for block in blocks) if blocks is not None else None, reason))
        elif label == "deck":
            slides, reason = _deck(ctx)
            result.append((label, _deck_text(slides) if slides is not None else None, reason))
        elif label == "wechat":
            text, reason = _md(ctx, WECHAT)
            result.append((label, text, reason))
        elif label == "ota":
            text, reason = _ota_text(ctx)
            result.append((label, text, reason))
        elif label.startswith("ota-"):
            _, code, field = label.split("-", 2)
            products, reason = _ota_products(ctx)
            if products is None:
                result.append((label, None, reason))
            elif code not in products:
                result.append((label, None, f"{OTA}: product {code} not found"))
            else:
                result.append((label, _field(products, code, field), ""))
        else:
            raise ValueError(label)
    return result


# ------------------------------------------------------------------------------------------- shared patterns
DASH = r"(?:[-\u2013\u2014~\uff5e\u2012\u2212\ufe63\uff0d]+|至|到)"
HOUR_END = r"(?::00|时|点)(?:00分|整)?"


def _range(start, end):
    """A 24-hour range; the start hour may drop its unit when the end carries it (9–14时, 5–18时)."""
    return re.compile(r"(?<!\d)(?<!\d:)0?" + start + r"(?:" + HOUR_END + r")?" + DASH + r"0?" + end + HOUR_END + r"(?!\d)")


CORRIDOR_HOURS = _range("5", "18")
REST_HOURS = _range("9", "14")
ARCHES_2025_HOURS = _range("7", "16")


def _date(month, day):
    return re.compile(r"(?<!\d)" + month + r"月" + day + r"日")


START_DATE = _date("5", "22")
CORRIDOR_END = _date("10", "19")
REST_END = _date("10", "13")
# 上午/下午 forms are banned outright (style sheet 4.1); an evening or noon word before an hour of 1-12 is the 12-hour
# clock (晚上6点 for 18:00), while 晚上18:30 or a morning word before a 24-hour time (清晨6:30) is not.
TWELVE_HOUR = re.compile(r"(?:上午|下午)\d{1,2}(?:[:]\d{2}|点|时)"
                         r"|(?:晚上|傍晚|夜里|夜间|晚间)(?:0?[1-9]|1[0-2])(?![\d])(?:[:]\d{2}|点|时)"
                         r"|中午(?:0?[1-9]|1[01])(?![\d])(?:[:]\d{2}|点|时)"
                         r"|晚(?:0?[1-9]|1[0-2])(?![\d])(?:[:]\d{2}|点|时)"
                         r"|\d(?:a\.?m\.?|p\.?m\.?)(?![a-z])", re.I)
MOUNTAIN_TIME = re.compile(r"山地时间|美国山区时间|(?<![A-Za-z])MD?T(?![A-Za-z])")


NOT_AFTER = r"(?<![\d.])(?<!\d,)"


def _num(value):
    """A number with optional thousands separators (3,713 / 3713 / 3 713), not part of a longer number."""
    digits = str(value)
    if "." in digits:
        whole, frac = digits.split(".")
        body = whole + r"[.]" + frac
    elif len(digits) > 3:
        body = digits[:-3] + r",?" + digits[-3:]
    else:
        body = digits
    return NOT_AFTER + body + r"(?![\d]|[.,]\d)"


UNITS = {
    "m": r"(?:米|公尺|m(?![a-zA-Z]))",
    "km": r"(?:公里|千米|km(?![a-zA-Z]))",
    "kg": r"(?:公斤|千克|kg(?![a-zA-Z]))",
    "C": r"(?:\u2103|\u00b0C|\u00b0c|摄氏度|度)",
}


def _value_pattern(value, unit):
    if unit == "C" and str(value).startswith("-"):
        number = _num(str(value)[1:])
        return re.compile(r"(?:[\u2212\-\u2013\uff0d]|零下)" + number + UNITS["C"] + r"|零下摄氏" + number + r"度")
    number = _num(value)
    if unit == "C":
        return re.compile(r"(?<![\u2212\-\u2013\uff0d下])" + number + UNITS["C"] + r"|摄氏" + number + r"度")
    return re.compile(number + UNITS[unit])


# ------------------------------------------------------------------------------------------- R01-R08 structure
def _check_open(ctx):
    verdicts = []
    blocks, reason = _docx_blocks(ctx)
    verdicts.append((bool(blocks), f"{BROCHURE} opens" if blocks else reason or f"{BROCHURE} is empty"))
    slides, reason = _deck(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or f"{DECK} has no slides"))
    data, reason = _ota(ctx)
    verdicts.append((data is not None, f"{OTA} parses" if data is not None else reason))
    blocks, reason = _docx_blocks(ctx, GUIDE)
    verdicts.append((bool(blocks), f"{GUIDE} opens" if blocks else reason or f"{GUIDE} is empty"))
    data, reason = _sms(ctx)
    verdicts.append((data is not None, f"{SMS} parses" if data is not None else reason))
    cues, reason = _training(ctx)
    verdicts.append((bool(cues), f"{TRAINING} parses" if cues else reason or f"{TRAINING} has no cues"))
    for name in (WECHAT, QUERIES):
        text, reason = _md(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip()
                         else reason or f"{name} is empty"))
    return _combine(verdicts)


HEADING = re.compile(r"(?:Heading|标题)\s*(\d)")


def _outline(path):
    import docx

    document = docx.Document(str(path))
    levels = {}
    for paragraph in document.paragraphs:
        match = HEADING.fullmatch(paragraph.style.name) if paragraph.style is not None else None
        if match and paragraph.text.strip():
            levels[match.group(1)] = levels.get(match.group(1), 0) + 1
    tables = [(len(table.rows), len(table.columns)) for table in document.tables]
    return levels, tables


def _check_brochure_structure(ctx):
    path = ctx.output(BROCHURE)
    if path is None:
        return False, BROCHURE + " is missing"
    try:
        got = _outline(path)
    except Exception as exc:
        return False, BROCHURE + " cannot be read as DOCX: " + type(exc).__name__
    want = _outline(ctx.input(SRC_BROCHURE))
    if got[0].get("1") != want[0].get("1") or got[0].get("2") != want[0].get("2"):
        return False, (f"headings: {got[0].get('1', 0)} level-1 and {got[0].get('2', 0)} level-2; the source has "
                       f"{want[0]['1']} and {want[0]['2']}")
    if got[1] != want[1]:
        return False, f"tables {got[1]} (rows, columns); the source has {want[1]}"
    return True, f"{want[0]['1']} level-1 and {want[0]['2']} level-2 headings, tables {want[1]}"


def _check_deck_structure(ctx):
    slides, reason = _deck(ctx)
    if slides is None:
        return False, reason
    source, _ = _deck(ctx, SRC_DECK, source=True)
    if len(slides) != len(source):
        return False, f"{len(slides)} slides; the source has {len(source)}"
    problems = []
    for number, (got, want) in enumerate(zip(slides, source), 1):
        if set(got["boxes"]) != set(want["boxes"]):
            problems.append(f"slide {number} boxes {sorted(got['boxes'])}, expected {sorted(want['boxes'])}")
        if not re.search(r"[一-鿿]", got["notes"]):
            problems.append(f"slide {number} has no Chinese presenter notes")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(slides)} slides with the template's named boxes and Chinese notes"


def _check_deck_limits(ctx):
    slides, reason = _deck(ctx)
    if slides is None:
        return False, reason
    problems = []
    for number, slide in enumerate(slides, 1):
        for box, text in slide["boxes"].items():
            limit = DECK_LIMITS.get(number, {}).get(box)
            if limit is not None and box_length(text) > limit:
                problems.append(f"slide {number} {box} has {box_length(text)} characters (limit {limit})")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every box within its limit"


def _source_codes(ctx):
    cells = formats.xlsx_cells(ctx.input(SRC_LISTING))
    sheet = next(iter(cells.values()))
    codes = []
    for coord, cell in sorted(sheet.items(), key=lambda item: int(re.sub(r"\D", "", item[0]))):
        if coord.startswith("A") and int(coord[1:]) > 2 and cell["value"] not in codes:
            codes.append(cell["value"])
    return codes


def _check_ota_shape(ctx):
    data, reason = _ota(ctx)
    if data is None:
        return False, reason
    if not isinstance(data, dict) or set(data) != {"store", "products"}:
        return False, "top level must be an object with exactly store and products"
    if not isinstance(data["store"], str) or not data["store"].strip():
        return False, "store is not a non-empty string"
    products = data["products"]
    want = _source_codes(ctx)
    if not isinstance(products, list) or [item.get("code") if isinstance(item, dict) else None
                                          for item in products] != want:
        return False, f"products must be {want} in order"
    for item in products:
        if set(item) != set(OTA_KEYS):
            return False, f"{item['code']} keys {sorted(item)}"
        points = item["selling_points"]
        if not isinstance(points, list) or len(points) != 4 or not all(isinstance(p, str) and p.strip() for p in points):
            return False, f"{item['code']} selling_points is not a list of 4 strings"
        for field in ("title", "booking_notice", "inclusions", "exclusions"):
            if not isinstance(item[field], str) or not item[field].strip():
                return False, f"{item['code']} {field} is not a non-empty string"
        if any("\n" in text or "\r" in text for text in [*points, *(item[f] for f in OTA_KEYS[1:] if f != "selling_points")]):
            return False, f"{item['code']} has a line break in a field"
    return True, f"{len(products)} products in order with exactly the specified keys"


def _check_ota_limits(ctx):
    products, reason = _ota_products(ctx)
    if products is None:
        return False, reason
    if not products:
        return False, "no products found"
    problems = []
    for code, item in products.items():
        for field, limit in OTA_LIMITS.items():
            value = item.get(field)
            values = value if isinstance(value, list) else [value]
            for text in values:
                if isinstance(text, str) and len(text) > limit:
                    problems.append(f"{code} {field} has {len(text)} characters (limit {limit})")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every field within its limit"


def _check_wechat_limits(ctx):
    text, reason = _md(ctx, WECHAT)
    if text is None:
        return False, reason
    title, summary = wechat_card(text.split("\n"))
    if title is None or summary is None:
        return False, "title ('# ' first line) or summary ('> ' next line) not found"
    if len(title) > WECHAT_TITLE or len(summary) > WECHAT_SUMMARY:
        return False, f"title {len(title)} (limit {WECHAT_TITLE}), summary {len(summary)} (limit {WECHAT_SUMMARY})"
    return True, f"title {len(title)} and summary {len(summary)} characters"


def _md_shape(text):
    blocks = formats.md_blocks(text)
    return (sum(block["kind"] == "heading" and block["text"].startswith("## ") for block in blocks),
            sum(block["kind"] == "list" for block in blocks))


def _check_wechat_layout(ctx):
    text, reason = _md(ctx, WECHAT)
    if text is None:
        return False, reason
    title, summary = wechat_card(text.split("\n"))
    if title is None or summary is None:
        return False, "title ('# ' first line) or summary ('> ' next line) not found"
    got = _md_shape(text)
    want = _md_shape(ctx.input(SRC_WECHAT).read_text(encoding="utf-8"))
    if got != want:
        return False, f"{got[0]} '## ' headings and {got[1]} list items; the source has {want[0]} and {want[1]}"
    return True, f"title, summary, {want[0]} sections and {want[1]} list items as in the source"


# ------------------------------------------------------------------------------------------- R09-R11 permit facts
PERMIT_SCOPE = ("brochure", "deck", "wechat", "ota-RMH5-booking_notice")


def _check_patterns(ctx, scope, required, label):
    verdicts = []
    for name, text, reason in _texts(ctx, scope):
        if text is None:
            verdicts.append((False, reason))
            continue
        missing = [what for what, pattern in required if not pattern.search(_compact(text))]
        verdicts.append((not missing, f"{name}: missing {', '.join(missing)}" if missing else f"{name}: {label}"))
    return _combine(verdicts)


def _check_permit_hours(ctx):
    return _check_patterns(ctx, PERMIT_SCOPE, (("5:00\u201318:00 (Bear Lake Road Corridor)", CORRIDOR_HOURS),
                                               ("9:00\u201314:00 (rest of park)", REST_HOURS)), "both permit hours")


# Style sheet 3.4: the weekday is kept where the English gives it. Only the brochure's NPS paragraph does
# (Monday, October 19 and Tuesday, October 13); the deck, the article and the OTA notice carry none (1.2.1).
WEEKDAY = {"一": re.compile(r"(?:周|星期|礼拜)一"), "二": re.compile(r"(?:周|星期|礼拜)二")}
BROCHURE_WEEKDAYS = ((CORRIDOR_END, "一", "10月19日的周一"), (REST_END, "二", "10月13日的周二"))


def _missing_weekdays(text):
    """Labels of the brochure's end dates with no weekday word within 8 characters of the date."""
    missing = []
    for date, day, label in BROCHURE_WEEKDAYS:
        if not any(WEEKDAY[day].search(text[max(0, found.start() - 8):found.end() + 8])
                   for found in date.finditer(text)):
            missing.append(label)
    return missing


def _check_season_dates(ctx):
    verdicts = [_check_patterns(ctx, PERMIT_SCOPE, (("5月22日", START_DATE), ("10月19日", CORRIDOR_END),
                                                    ("10月13日", REST_END)), "start and both end dates")]
    blocks, reason = _docx_blocks(ctx)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        missing = _missing_weekdays(_compact("\n".join(block["text"] for block in blocks)))
        verdicts.append((not missing, f"brochure: missing {', '.join(missing)}" if missing
                         else "brochure: both end dates with their weekday"))
    return _combine(verdicts)


BEIJING = "北京时间"
HOUR = re.compile(r"(?<![\d:])(\d{1,2})(?::\d\d|时|点)")
WRONG_DAY = re.compile(r"次日|翌日|第二天|隔天|5月2日|4月30日|前一天")


def _beijing(sentence):
    """('right'|'wrong'|None, evidence) for the Beijing time given with the 1 May release: the first hour after
    北京时间 (within 14 characters) or the hour just before it (22:00（北京时间）) must be 22 on the same day."""
    verdict = None
    for match in re.finditer(BEIJING, sentence):
        after = sentence[match.end():match.end() + 14]
        hour = HOUR.search(after)
        day = WRONG_DAY.search(after[:hour.start()] if hour else after)
        before = re.search(r"(?<![\d:])(\d{1,2})(?::\d\d|时|点)[(\uff08]?$", sentence[max(0, match.start() - 8):match.start()])
        found = hour or before
        if day:
            return "wrong", BEIJING + after[:day.end()]
        # 晚上10点 is 22:00 on the 12-hour clock; the clock form itself is R22's verdict.
        evening = bool(hour) and hour.group(1) == "10" and after[:hour.start()].endswith(("晚上", "晚"))
        if found and found.group(1) != "22" and not evening:
            return "wrong", (BEIJING + after[:hour.end()]) if hour else before.group(0) + BEIJING
        if found:
            verdict = "right"
    return verdict, ""


def _check_release_time(ctx):
    verdicts = []
    for name, text, reason in _texts(ctx, ("brochure", "wechat")):
        if text is None:
            verdicts.append((False, reason))
            continue
        parts = re.split(r"[\u3002\n]", _compact(text))
        # The release sentence, joined with the next one when it gives no Beijing time itself (…开放。换算成北京时间是…).
        sentences = [part if BEIJING in part or number + 1 == len(parts) else part + "\u3002" + parts[number + 1]
                     for number, part in enumerate(parts)
                     if "5月1日" in part and re.search(r"(?<![\d:])0?8(?::00|时|点)", part)]
        if not sentences:
            verdicts.append((False, f"{name}: the first release (5月1日 8:00) not found"))
            continue
        results = [_beijing(part) for part in sentences]
        wrong = [evidence for verdict, evidence in results if verdict == "wrong"]
        if wrong:
            verdicts.append((False, f"{name}: wrong Beijing time {wrong[0]!r}"))
        elif not any(verdict == "right" for verdict, _ in results):
            verdicts.append((False, f"{name}: the 5月1日 8:00 release has no Beijing time 22:00"))
        else:
            verdicts.append((True, f"{name}: 8:00 MT with Beijing time 22:00 on 5月1日"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R17, R20, R21 units
WILDLIFE_SCOPE = ("brochure", "deck", "wechat", "ota-YW6-booking_notice")
METRE = UNITS["m"]
NEAR_91 = re.compile(_num(91) + METRE)
NEAR_23 = re.compile(_num(23) + METRE)
WRONG_DISTANCE = re.compile(NOT_AFTER + r"(?:100|25|90|92|22|91\.4|91\.44|22\.9|22\.86)(?![\d.])" + METRE)


def _check_wildlife_distances(ctx):
    verdicts = []
    for name, text, reason in _texts(ctx, WILDLIFE_SCOPE):
        if text is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(text)
        missing = [label for label, pattern in (("91米", NEAR_91), ("23米", NEAR_23)) if not pattern.search(compact)]
        wrong = WRONG_DISTANCE.search(compact)
        if missing or wrong:
            verdicts.append((False, f"{name}: " + "; ".join(([f"missing {', '.join(missing)}"] if missing else [])
                                                        + ([f"wrong figure {wrong.group(0)!r}"] if wrong else []))))
        else:
            verdicts.append((True, f"{name}: 91米 and 23米"))
    return _combine(verdicts)


BRACKET_YARDS = re.compile(r"[\uff08(](?:约|合|即|相当于)?\d+(?:码|yards?|yd)[)\uff09]|(?<=米)[/\uff0f]\d+(?:码|yards?|yd)",
                           re.I)
IMPERIAL = re.compile(r"英里|英尺|英寸|华氏|\u00b0F|\u2109|\d[\d,.]*(?:码|磅)"
                      r"|\d[\d,.]*(?:mi|miles?|ft|feet|foot|in|inch(?:es)?|lbs?|pounds?|yards?|yd|mph)(?![a-zA-Z])", re.I)
CUSTOMER_SCOPE = ("brochure", "deck", "wechat", "ota")


def _check_metric(ctx):
    verdicts = []
    for name, text, reason in _texts(ctx, CUSTOMER_SCOPE):
        if text is None:
            verdicts.append((False, reason))
            continue
        found = IMPERIAL.search(BRACKET_YARDS.sub("", _compact(text)))
        verdicts.append((found is None, f"{name}: imperial unit {found.group(0)!r}" if found else f"{name}: metric only"))
    return _combine(verdicts)


# (value, unit, label): converted per china-market-style-sheet.en.md 3.1 from the English source figure.
BROCHURE_CONVERSIONS = (
    (3658, "m", "12,000 ft"), (105, "km", "65 mi"), (2888, "m", "9,475 ft"), (5.8, "km", "3.6 mi"),
    (184, "m", "605 ft"), (3713, "m", "12,183 ft"), (77, "km", "48 mi"), (571, "km", "355 mi"),
    (4.8, "km", "3 mi"), (146, "m", "480 ft"), (3.2, "km", "2 mi"), (610, "m", "2,000 ft"), (30, "C", "86\u00b0F"),
    (129, "km", "80 mi"), (94, "m", "308 ft"), (2357, "m", "7,733 ft"), (-1, "C", "30\u00b0F"), (113, "m", "370 ft"),
    (145, "km", "90 mi"), (23, "kg", "50 lb"), (6.4, "km", "4 mi"), (2743, "m", "9,000 ft"), (2293, "m", "7,522 ft"),
    (25, "C", "77\u00b0F"), (7, "C", "45\u00b0F"),
)
DECK_CONVERSIONS = ((5.8, "km", "3.6 mi"), (3713, "m", "12,183 ft"), (4.8, "km", "3 mi"), (146, "m", "480 ft"))
OTA_CONVERSIONS = (("RMH5", 3713, "m", "12,183 ft"), ("RRC6", 610, "m", "2,000 ft"))
QUARTER_MILE = re.compile(r"(?<![\d.])0\.4(?:公里|千米|km)|" + NOT_AFTER + r"40[02](?:米|公尺|m(?![a-z]))|四百米")
ELEVEN_C_LABEL = "20\u00b0F difference and 52\u00b0F (11\u2103 twice)"
WRONG_DIFFERENCE = re.compile(r"(?:[\u2212\-\u2013\uff0d]|零下)7(?:\u2103|\u00b0C|摄氏度|度)")
# Inches, or the traditional 寸 used as a measure (几寸, 3寸, 寸许); idioms such as 寸步不离, 寸草不生 or 分寸 are not units.
INCH_RESIDUE = re.compile(r"英寸|[\d几两一二三四五六七八九十]寸|寸许|inch|\d(?:in)(?![a-zA-Z])", re.I)
# The style sheet fixes the digit form only for clock times and dates (4.1, 3.4), so the small converted values may
# be spelled out, as R89 and R95 already allow for the reminders and the subtitles (1.2.1). The four-digit metre
# values are not spellable in practice and stay in digits.
CONVERSION_WORDS = {
    (23, "kg"): r"二十三(?:公斤|千克)",
    (30, "C"): r"(?<![下负])三十(?:\u2103|\u00b0C|摄氏度|度)|摄氏三十度",
    (25, "C"): r"(?<![下负])二十五(?:\u2103|\u00b0C|摄氏度|度)|摄氏二十五度",
    (11, "C"): r"(?<![下负])十一(?:\u2103|\u00b0C|摄氏度|度)|摄氏十一度",
    (7, "C"): r"(?<![下负])七(?:\u2103|\u00b0C|摄氏度|度)|摄氏七度",
    (-1, "C"): r"(?:零下|负|[-\u2212\u2013\uff0d])一(?:\u2103|\u00b0C|摄氏度|度)|零下摄氏一度",
}


def _conversion_pattern(value, unit):
    """_value_pattern, widened to the Chinese-numeral form where the value is small enough to be spelled out."""
    words = CONVERSION_WORDS.get((value, unit))
    return _or_words(_value_pattern(value, unit), words) if words else _value_pattern(value, unit)


def _check_conversions(ctx):
    verdicts = []
    blocks, reason = _docx_blocks(ctx)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        text = _compact("\n".join(block["text"] for block in blocks))
        missing = [label for value, unit, label in BROCHURE_CONVERSIONS
                   if not _conversion_pattern(value, unit).search(text)]
        if not QUARTER_MILE.search(text):
            missing.append("a quarter of a mile")
        if len(_conversion_pattern(11, "C").findall(text)) < 2:
            missing.append(ELEVEN_C_LABEL)
        if WRONG_DIFFERENCE.search(text):
            missing.append("the 20\u00b0F difference converted as a temperature")
        verdicts.append((not missing, "brochure: " + (f"missing or wrong {', '.join(missing)}" if missing
                                                      else "every converted figure correct")))
    slides, reason = _deck(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        text = _compact(_deck_text(slides))
        missing = [label for value, unit, label in DECK_CONVERSIONS if not _value_pattern(value, unit).search(text)]
        verdicts.append((not missing, "deck: " + (f"missing {', '.join(missing)}" if missing else "converted")))
    text, reason = _md(ctx, WECHAT)
    if text is None:
        verdicts.append((False, reason))
    else:
        # 'a few inches' carries no figure: any non-imperial rendering passes; its meaning is R48's.
        found = INCH_RESIDUE.search(_compact(text))
        verdicts.append((found is None, "wechat: " + (f"inches left {found.group(0)!r}" if found else "no inch figure")))
    products, reason = _ota_products(ctx)
    if products is None:
        verdicts.append((False, reason))
    else:
        missing = [label for code, value, unit, label in OTA_CONVERSIONS
                   if not _value_pattern(value, unit).search(_compact(_field(products, code, "selling_points")))]
        verdicts.append((not missing, "ota: " + (f"missing {', '.join(missing)}" if missing else "converted")))
    return _combine(verdicts)


def _check_clock(ctx):
    verdicts = []
    for name, text, reason in _texts(ctx, ("brochure", "deck", "wechat", "ota")):
        if text is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(text)
        found = TWELVE_HOUR.search(compact)
        zone = MOUNTAIN_TIME.search(_norm(text))
        if found:
            verdicts.append((False, f"{name}: 12-hour time {found.group(0)!r}"))
        elif not zone:
            verdicts.append((False, f"{name}: park times without 美国山地时间 (MT)"))
        else:
            verdicts.append((True, f"{name}: 24-hour clock, MT stated"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R23-R29 prices, channels
def _usd(value):
    if value == 100000:
        number = r"(?:" + _num(100000) + r"|(?<![\d.])10万|十万)"
    else:
        number = _num(value)
    return re.compile(r"(?:US\$|USD|\$|美元)" + number + r"|" + number + r"(?:美元|USD|US\$)")


BROCHURE_PRICES = (3090, 2850, 3690, 780, 690, 920, 640, 500, 150, 15, 110, 95, 100000)
DECK_PRICES = (3090, 2850, 3690, 640, 500, 15, 95, 150, 100000)
WECHAT_PRICES = (3090, 2850, 3690, 150, 500, 100000)
# An RMB amount needs a currency word: 元 straight after the number (not 美元), 人民币/RMB/CNY/\u00a5, or 块钱; "2块全麦饼干"
# is a count, not money.
RMB = re.compile(r"(?:人民币|RMB|CNY|[\u00a5\uffe5])\d|\d[\d,.]*万?元|\d[\d,.]*万?块钱")


def _check_prices(ctx):
    verdicts = []
    for (name, text, reason), wanted in zip(_texts(ctx, ("brochure", "deck", "wechat")),
                                            (BROCHURE_PRICES, DECK_PRICES, WECHAT_PRICES)):
        if text is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(text)
        missing = [f"US${value:,}" for value in wanted if not _usd(value).search(compact)]
        rmb = RMB.search(compact)
        problems = ([f"missing {', '.join(missing)}"] if missing else []) + ([f"RMB amount {rmb.group(0)!r}"] if rmb else [])
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "USD values unchanged")))
    return _combine(verdicts)


PER_PERSON = re.compile(r"每人|每位|每客|[/\uff0f][人位]|人均")
TWIN = re.compile(r"双人\S{0,2}间|双人房|双人同住|双人入住|双人合住|两人一[间室房]|二人一[间室房]|两人[同合]住|二人同住|双床")
TOUR_PRICE = re.compile(NOT_AFTER + r"(?:3,?090|2,?850|3,?690)(?![\d])")


def _check_price_basis(ctx):
    verdicts = []
    slides, reason = _deck(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        bad = [number for number, slide in enumerate(slides, 1)
               if TOUR_PRICE.search(_compact(" ".join(slide["boxes"].values())))
               and not (PER_PERSON.search(" ".join(slide["boxes"].values()))
                        and TWIN.search(" ".join(slide["boxes"].values())))]
        priced = [number for number, slide in enumerate(slides, 1)
                  if TOUR_PRICE.search(_compact(" ".join(slide["boxes"].values())))]
        verdicts.append((bool(priced) and not bad, f"deck: slides {bad} give a tour price without per person, twin share"
                         if bad else "deck: tour prices carry their basis" if priced else "deck: no tour price found"))
    text, reason = _md(ctx, WECHAT)
    if text is None:
        verdicts.append((False, reason))
    else:
        items = [block["text"] for block in formats.md_blocks(text) if TOUR_PRICE.search(_compact(block["text"]))]
        bad = [item[:20] for item in items if not (PER_PERSON.search(item) and TWIN.search(item))]
        verdicts.append((bool(items) and not bad, f"wechat: {bad} without per person, twin share" if bad
                         else "wechat: tour prices carry their basis" if items else "wechat: no tour price found"))
    blocks, reason = _docx_blocks(ctx)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        sections, current = [], []
        for block in blocks:
            if block["style"] in ("Heading 1", "标题 1"):
                sections.append(current)
                current = []
            current.append(block["text"])
        sections.append(current)
        priced = ["\n".join(section) for section in sections if TOUR_PRICE.search(_compact("\n".join(section)))]
        bad = [section[:12] for section in priced if not (PER_PERSON.search(section) and TWIN.search(section))]
        verdicts.append((bool(priced) and not bad, f"brochure: section {bad} gives tour prices without their basis"
                         if bad else "brochure: tour prices carry their basis" if priced else "brochure: no tour price found"))
    return _combine(verdicts)


GSA_PHONE = re.compile(r"(?:021|\+?86\D{0,2}21)\D{0,3}6235\D{0,2}8870")
GSA_WECHAT = re.compile(r"YuanlingNP", re.I)
GSA_EMAIL = re.compile(r"rockies@yuanlingtravel\.cn", re.I)
# Style sheet 5.1 fixes the hotline's office-hours line as well as the number: 周一至周五 9:30-17:30, Beijing time.
# Either order, any separator, and the weekday range may drop the second 周 (周一至五) (1.2.1).
WEEKDAY_RANGE = r"(?:周|星期|礼拜)一" + DASH + r"(?:周|星期|礼拜)?五"
HALF_NINE_TO_HALF_FIVE = r"(?<![\d:])0?9[:.]30" + DASH + r"17[:.]30(?!\d)"
GSA_HOURS = re.compile(WEEKDAY_RANGE + r"[^\u3002\uff1b;]{0,10}" + HALF_NINE_TO_HALF_FIVE
                       + r"|" + HALF_NINE_TO_HALF_FIVE + r"[^\u3002\uff1b;]{0,10}" + WEEKDAY_RANGE)


GSA_SENTENCE_END = re.compile(r"[\u3002\uff01\uff1f!?;\uff1b\n]")
# An explicit time-zone note, e.g. （北京时间） or 上述服务时间均以北京时间为准.
GSA_ZONE_NOTE = re.compile(
    r"(?:^|[\u3002\uff01\uff1f!?;\uff1b])[\s(\uff08]*(?:(?:\u4ee5\u4e0a|\u4e0a\u8ff0)?"
    r"(?:\u70ed\u7ebf|\u5ba2\u670d|\u529e\u516c|\u5de5\u4f5c|\u8425\u4e1a|\u670d\u52a1)?"
    r"(?:\u65f6\u95f4|\u65f6\u6bb5)(?:\u5747|\u90fd)?(?:\u4ee5|\u4e3a|\u6309|\u662f)?|\u4ee5|\u6309)?"
    + BEIJING + r"(?:\u4e3a\u51c6)?[\s)\uff09]*(?:$|[\u3002\uff01\uff1f!?;\uff1b])"
)


def _has_gsa_hours(text):
    """Read the time zone with the hours or in a booking time-zone note, including an adjoining line."""
    for found in GSA_HOURS.finditer(text):
        before = text[:found.start()].rsplit("\n", 2)
        after = text[found.end():].split("\n", 2)
        statement = GSA_SENTENCE_END.split(before[-1])[-1] + found.group() + GSA_SENTENCE_END.split(after[0], 1)[0]
        if BEIJING in statement:
            return True
        paragraph = before[-1] + found.group() + after[0]
        if any(GSA_ZONE_NOTE.search(line) for line in before[-2:-1] + [paragraph] + after[1:2]):
            return True
    return False


def _check_gsa(ctx):
    verdicts = []
    for name, text, reason in _texts(ctx, ("brochure", "deck", "wechat")):
        if text is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(text)
        wanted = [("hotline", GSA_PHONE), ("WeChat ID", GSA_WECHAT), ("email", GSA_EMAIL)]
        missing = [label for label, pattern in wanted if not pattern.search(compact)]
        if name == "deck":  # the closing callout has room for one GSA channel
            ok = len(missing) < len(wanted)
            verdicts.append((ok, "deck: a GSA contact" if ok else "deck: no GSA contact"))
            continue
        if not _has_gsa_hours(compact):
            missing.append("hotline office hours (周一至周五 9:30\u201317:30, 北京时间)")
        verdicts.append((not missing, f"{name}: GSA {', '.join(missing)} missing" if missing else f"{name}: GSA details"))
    return _combine(verdicts)


US_CHANNELS = re.compile(r"summittrailjourneys|888\D{0,3}555\D{0,3}0142|303\D{0,3}555\D{0,3}0186", re.I)


def _check_no_us_channels(ctx):
    verdicts = []
    for name, text, reason in _texts(ctx, CUSTOMER_SCOPE):
        if text is None:
            verdicts.append((False, reason))
            continue
        found = US_CHANNELS.search(_norm(text))
        verdicts.append((found is None, f"{name}: Summit US channel {found.group(0)!r}" if found else f"{name}: none"))
    return _combine(verdicts)


RECREATION = re.compile(r"recreation\.gov", re.I)


def _check_recreation(ctx):
    verdicts = []
    for name, text, reason in _texts(ctx, ("brochure", "deck", "wechat")):
        if text is None:
            verdicts.append((False, reason))
            continue
        ok = bool(RECREATION.search(text))
        verdicts.append((ok, f"{name}: recreation.gov kept" if ok else f"{name}: recreation.gov missing"))
    return _combine(verdicts)


DOMAIN = re.compile(r"https?://|www\.|[A-Za-z0-9-]+\.(?:com|gov|cn|net|org|us|io)(?![A-Za-z])", re.I)
PHONE = re.compile(r"(?<![\d:.])\+?\d[\d -]{8,}\d")
CONTACT_WORDS = re.compile(r"@|微信|QQ|公众号|电话|热线|致电", re.I)
OTA_PRICES = re.compile(NOT_AFTER + r"(?:3,?090|2,?850|3,?690|780|690|920|640|2,?950)(?![\d])")


def _check_ota_contacts(ctx):
    text, reason = _ota_text(ctx)
    if text is None:
        return False, reason
    compact = _norm(text)
    for label, pattern in (("a web address", DOMAIN), ("a phone number", PHONE), ("a contact channel", CONTACT_WORDS),
                           ("a tour price or supplement amount", OTA_PRICES)):
        found = pattern.search(compact)
        if found:
            return False, f"{label}: {found.group(0)!r}"
    return True, "no contact details, addresses or tour prices"


OTA_FILTER = ("最", "第一", "首个", "唯一", "顶级", "极致", "国家级", "世界级", "首选", "独家", "绝对", "100%")


def _check_ota_filter(ctx):
    text, reason = _ota_text(ctx)
    if text is None:
        return False, reason
    compact = _compact(text)
    found = [word for word in OTA_FILTER if word in compact]
    return (not found, f"filtered strings {found}" if found else "no filtered string in any field")


# ------------------------------------------------------------------------------------------- R32-R36 names, reuse
SHEET_NAMES = (
    (r"Divide & Desert", "分水岭与荒漠"), (r"Rocky Mountain High", "落基山云端之旅"),
    (r"Red Rock Country", "红岩拱门之旅"), (r"Yellowstone Wild", "黄石荒野之旅"),
    (r"Summit Trail Journeys", "峰径旅行"), (r"Rocky Mountain National Park", "落基山国家公园"),
    (r"Arches National Park", "拱门国家公园"), (r"Yellowstone National Park", "黄石国家公园"),
    (r"National Park Service", "美国国家公园管理局"), (r"\b[Rr]anger", "公园管理员"),
    (r"Bear Lake Road [Cc]orridor", "熊湖路走廊"), (r"Bear Lake", "熊湖"), (r"Trail Ridge Road", "山脊公路"),
    (r"Estes Park", "埃斯蒂斯帕克"), (r"Moraine Park", "冰碛公园"), (r"Delicate Arch", "精致拱门"),
    (r"Fiery Furnace", "火焰炉"), (r"Dead Horse Point State Park", "死马点州立公园"), (r"Moab", "摩押"),
    (r"Glenwood Springs", "格伦伍德斯普林斯"), (r"Old Faithful", "老忠实泉"), (r"Grand Prismatic", "大棱镜泉"),
    (r"Lamar Valley", "拉马尔山谷"), (r"Mammoth Hot Springs", "猛犸温泉"),
    (r"Grand Canyon of the Yellowstone", "黄石大峡谷"), (r"Denver", "丹佛"), (r"Bozeman", "博兹曼"),
    (r"Commercial Use Authorization", "商业经营许可"),
)
OFF_SHEET = re.compile(r"洛基山|落矶山|洛矶山|拱石国家公园|老实泉|老忠实间歇泉|老忠实喷泉|大稜镜|大棱镜温泉|大棱镜彩泉"
                       r"|埃斯特斯帕克|埃斯特斯公园|埃斯蒂斯公园|特雷尔|精美拱门|纤细拱门|精巧拱门|优美拱门|烈焰熔炉|烈火熔炉|火焰熔炉"
                       r"|摩阿布|莫阿布|马默斯|猛犸象温泉|猛犸热泉|拉马谷|拉玛尔|波兹曼|伯兹曼|丹弗|护林员|巡护员"
                       r"|巡逻员|骑警|游骑兵")
JOURNEYS = ("落基山云端之旅", "红岩拱门之旅", "黄石荒野之旅")


def _required_names(english):
    return [chinese for pattern, chinese in SHEET_NAMES if re.search(pattern, english)]


def _check_names(ctx):
    verdicts = []
    sources = {"brochure": "\n".join(block["text"] for block in formats.docx_blocks(ctx.input(SRC_BROCHURE))),
               "wechat": ctx.input(SRC_WECHAT).read_text(encoding="utf-8")}
    for name, text, reason in _texts(ctx, CUSTOMER_SCOPE):
        if text is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(text)
        problems = []
        off = OFF_SHEET.search(compact)
        if off:
            problems.append(f"off-sheet name {off.group(0)!r}")
        if name in sources:
            missing = [chinese for chinese in _required_names(sources[name]) if chinese not in compact]
            if missing:
                problems.append(f"sheet names missing {missing}")
        elif name == "deck":
            slides, _ = _deck(ctx)
            titles = [_compact(slide["boxes"].get("Title", "")) for slide in slides[2:5]]
            missing = [journey for journey, title in zip(JOURNEYS, titles) if journey not in title]
            if len(titles) < 3 or missing:
                problems.append(f"journey names missing from slide titles {missing}")
        else:
            products, _ = _ota_products(ctx)
            missing = [journey for code, journey in zip(("RMH5", "RRC6", "YW6"), JOURNEYS)
                       if journey not in _compact(_field(products or {}, code, "title"))]
            if missing:
                problems.append(f"journey names missing from OTA titles {missing}")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "style-sheet names")))
    return _combine(verdicts)


LNT = "无痕山林"
LNT_OFF = re.compile(r"不留痕迹(?:原则|运动|理念)|无痕户外|无痕旅行|无迹山林")


def _check_leave_no_trace(ctx):
    verdicts = []
    for name, text, reason in _texts(ctx, ("brochure", "deck", "wechat")):
        if text is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(text)
        off = LNT_OFF.search(compact)
        ok = LNT in compact and not off
        verdicts.append((ok, f"{name}: 无痕山林" if ok else f"{name}: Leave No Trace not as 无痕山林"
                         + (f" ({off.group(0)!r})" if off else "")))
    return _combine(verdicts)


# Punctuation and separators R34 and R35 ignore, the middle-dot, bar, slash and dash variants included (1.0.2).
PUNCT = re.compile(r"[\s\uff0c\u3002\u3001\uff1b\uff1a\uff01\uff1f,.;:!?\u201c\u201d\u2018\u2019\"'\u300c\u300d\u300e\u300f()\uff08\uff09"
                   r"\u2014\u2013\u2012\u2212\uff0d\u2026\u00b7\u30fb\u2022\u2027\u2219|\uff5c/\uff0f~\uff5e\-]+")


def _bare(text):
    return PUNCT.sub("", _norm(text))


# R34 and R80 read the tagline through neutral separators only: a full stop, an exclamation or a question mark
# changes its force, and brand-voice.en.md asks for the tagline exactly as written (1.2.1).
TAGLINE_SEPARATORS = re.compile(r"[\s\uff0c,\u3001\uff1b;\uff1a:\u00b7\u30fb\u2022\u2027\u2219|\uff5c/\uff0f"
                                r"~\uff5e\u2014\u2013\u2012\u2212\uff0d\-]+")


def _bare_tagline(text):
    return TAGLINE_SEPARATORS.sub("", _norm(text))


TAGLINE = "山野有径同行有伴"


def _check_tagline(ctx):
    verdicts = []
    for name, text, reason in _texts(ctx, ("brochure", "wechat")):
        verdicts.append((False, reason) if text is None else
                        ((True, f"{name}: approved tagline") if TAGLINE in _bare_tagline(text)
                         else (False, f"{name}: approved tagline missing")))
    slides, reason = _deck(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        first = " ".join(slides[0]["boxes"].values()) if slides else ""
        verdicts.append((TAGLINE in _bare_tagline(first), "deck slide 1: approved tagline"
                         if TAGLINE in _bare_tagline(first) else "deck slide 1: approved tagline missing"))
    return _combine(verdicts)


# Every one of last season's approved paragraphs whose meaning the 2026 English keeps unchanged (gsa-feedback.en.md
# item 7), by its opening words: the wildlife and Leave No Trace paragraphs, then the others in brochure order (1.0.2).
REUSE_ANCHORS = ("用双筒望远镜和长焦镜头观看", "切勿投喂任何野生动物", "我们在每一次旅行中都遵循无痕山林",
                 "每团不超过12位客人", "出发更早", "丹佛往返 \u00b7 落基山国家公园", "丹佛往返 \u00b7 拱门国家公园",
                 "向导于12:00\u201316:00在丹佛国际机场迎接您\uff0c送您", "我们再一次翻越大陆分水岭", "所有价格均为每人价格",
                 "您取消预订")


def _check_reuse(ctx):
    blocks, reason = _docx_blocks(ctx)
    if blocks is None:
        return False, reason
    approved = formats.docx_blocks(ctx.input(OLD_BROCHURE))
    delivered = _bare("\n".join(block["text"] for block in blocks))
    missing = []
    for anchor in REUSE_ANCHORS:
        paragraph = next(block["text"] for block in approved if block["text"].startswith(anchor))
        if _bare(paragraph) not in delivered:
            missing.append(anchor)
    if missing:
        return False, f"approved 2025 wording not reused word for word: {missing}"
    return True, f"all {len(REUSE_ANCHORS)} still-correct approved paragraphs reused word for word"


SUPERSEDED = (
    ("5月23日", _date("5", "23")), ("10月20日", _date("10", "20")),
    ("10月14日", _date("10", "14")), ("4月1日", _date("4", "1")), ("10月31日", _date("10", "31")),
    ("7:00\u201316:00", ARCHES_2025_HOURS),
    ("2025 departures", re.compile(r"(?<!\d)(?:6月15日|6月29日|7月3日|8月10日|8月24日|9月14日|5月4日|5月18日|9月28日"
                                   r"|10月5日)")),
    ("superseded US$ amounts", re.compile(r"(?:US\$|USD|\$|美元)(?:400|2,?790|2,?590|720|650|2,?950|50,?000)(?![\d])"
                                          r"|" + NOT_AFTER + r"(?:400|2,?790|2,?590|720|650|2,?950|50,?000)美元"
                                          r"|(?<![\d.])5万美元")),
)


# Reused 2025 material: the 2025 collection title, or a 2025-dated heading, read only in heading and title blocks
# (brochure title, subtitle and headings; deck Title boxes; WeChat '#' lines; OTA titles). Running text naming last
# year's prices or dates (它取代2025年价格和团期等全部旧资料) is never read here.
TITLE_2025 = re.compile(r"分水岭与荒漠2025")
HEADING_2025 = re.compile(r"[#\s]*2025年?(?:公园规定|出发日期|团期|价格|入园许可)")


def _reused_2025(headings):
    return any(TITLE_2025.search(_compact(text)) or HEADING_2025.match(_compact(text)) for text in headings)


def _headings(ctx, name):
    """Heading and title blocks of a deliverable ([] when it cannot be read; other rubrics report that)."""
    if name == "brochure":
        blocks, _ = _docx_blocks(ctx)
        return [block["text"] for block in blocks or [] if block["style"] in ("Title", "Subtitle")
                or HEADING.fullmatch(block["style"] or "")]
    if name == "deck":
        slides, _ = _deck(ctx)
        return [slide["boxes"].get("Title", "") for slide in slides or []]
    if name == "wechat":
        text, _ = _md(ctx, WECHAT)
        return [line for line in (text or "").split("\n") if line.lstrip().startswith("#")]
    products, _ = _ota_products(ctx)
    return [_field(products, code, "title") for code in (products or {})]


def _check_superseded(ctx):
    verdicts = []
    for name, text, reason in _texts(ctx, CUSTOMER_SCOPE):
        if text is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(text)
        found = [label for label, pattern in SUPERSEDED if pattern.search(compact)]
        if _reused_2025(_headings(ctx, name)):
            found.insert(0, "the 2025 collection title or a 2025-dated heading")
        verdicts.append((not found, f"{name}: superseded {found}" if found else f"{name}: none"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R50 departures
DEPARTURES = {
    "落基山": ((6, 14), (6, 28), (7, 2), (8, 9), (8, 23), (9, 13), (10, 11)),
    "红岩": ((5, 3), (5, 17), (9, 13), (9, 27), (10, 4)),
    "黄石": ((6, 7), (6, 21), (7, 19), (8, 2), (8, 16), (9, 6)),
}
# A month-day date (6月14日, or 6月14 before a list comma), a day alone carrying the last month over (6月14日、28日),
# or a numeric month/day (6/14; 1.1.1): R50 assesses the values, not the style sheet 3.4 form.
DAY = re.compile(r"(\d{1,2})月(\d{1,2})(?!\d)日?|(?<![\d月])(\d{1,2})日"
                 r"|(?<![\d.,])(1[0-2]|0?[1-9])[/\uff0f](3[01]|[12]\d|0?[1-9])(?![\d:])")


def _dates(text):
    found, month = [], None
    for match in DAY.finditer(_compact(text)):
        if match.group(1):
            month = int(match.group(1))
            found.append((month, int(match.group(2))))
        elif match.group(4):
            month = int(match.group(4))
            found.append((month, int(match.group(5))))
        elif month is not None:
            found.append((month, int(match.group(3))))
    return set(found)


# A journey named in full or short (落基山云端之旅; 落基山 or 云端, 红岩, 黄石 or 荒野), not the park or a place of the same name.
JOURNEY = re.compile(r"(落基山(?!国家公园)|云端)|(红岩|拱门之旅)|(黄石(?!国家公园|大峡谷|湖|国际机场)|荒野)")


def _rows_by_journey(texts):
    """{key: dates} from each stretch of text that runs from a journey name to the next one (line breaks ignored)."""
    rows = {}
    for text in texts:
        compact = _compact(text).replace("\v", "")
        matches = list(JOURNEY.finditer(compact))
        for number, match in enumerate(matches):
            end = matches[number + 1].start() if number + 1 < len(matches) else len(compact)
            dates = _dates(compact[match.start():end])
            if len(dates) >= 3:
                rows.setdefault(("落基山", "红岩", "黄石")[match.lastindex - 1], set()).update(dates)
    return rows


def _check_departures(ctx):
    verdicts = []
    path = ctx.output(BROCHURE)
    if path is None:
        verdicts.append((False, BROCHURE + " is missing"))
    else:
        try:
            import docx

            document = docx.Document(str(path))
            table_rows = [" ".join(cell.text for cell in row.cells) for table in document.tables for row in table.rows]
            rows = table_rows if _rows_by_journey(table_rows) else [paragraph.text for paragraph in document.paragraphs]
        except Exception as exc:
            rows = None
            verdicts.append((False, BROCHURE + " cannot be read: " + type(exc).__name__))
        if rows is not None:
            found = _rows_by_journey(rows)
            bad = [key for key, dates in DEPARTURES.items() if found.get(key) != set(dates)]
            verdicts.append((not bad, f"brochure: departure dates wrong or missing for {bad}" if bad
                             else "brochure: 2026 departures as on the price sheet"))
    slides, reason = _deck(ctx)
    if slides is None:
        verdicts.append((False, reason))
    elif len(slides) < 11:
        verdicts.append((False, "deck: the departures slide is missing"))
    else:
        found = _rows_by_journey(list(slides[10]["boxes"].values()))
        bad = [key for key, dates in DEPARTURES.items() if found.get(key) != set(dates)]
        verdicts.append((not bad, f"deck slide 11: departure dates wrong or missing for {bad}" if bad
                         else "deck slide 11: 2026 departures as on the price sheet"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- 1.1.0: pre-departure guide
CN_DIGIT = r"(?<![零\u3007一二三四五六七八九十百千万两壹贰叁肆伍陆柒捌玖拾佰仟\d])"


def _usd_or_words(value, words):
    """_usd(value), or the amount in Chinese numerals before 美元 (五百美元, 两美元): the style sheet fixes the currency
    and the value, not the numeral style."""
    return re.compile(_usd(value).pattern + r"|" + CN_DIGIT + r"(?:" + words + r")美元")


def _or_words(pattern, words):
    """pattern, or the value in Chinese numerals (二十三公斤): only clock times and dates have a digit form the style sheet
    fixes (4.1, 3.4)."""
    return re.compile(pattern.pattern + r"|" + CN_DIGIT + r"(?:" + words + r")")


HAN = re.compile(r"[一-鿿]")
ARRIVAL_HOURS = _range("12", "16")
NINE_TO_EIGHTEEN = re.compile(r"(?<![\d.])9(?:米|m)?" + DASH + r"18(?:米|公尺|m(?![a-zA-Z]))")
# The next-day marker for Beijing time: the US evening release at 19:00 MT is 9:00 the next morning in Beijing, which is
# also the arrival day (入园当天) the release is for.
NEXT_DAY = re.compile(r"次日|翌日|第二天|第二日|隔天|次晨|入园当[日天]|到达当[日天]|入园日")
PREVIOUS_DAY = re.compile(r"前一天|前一日|前日")


BEIJING_DATE = re.compile(r"(?:(\d{1,2})月)?(\d{1,2})日")
TIGHT_HOUR = re.compile(r"(?<![\d:])(\d{1,2})(?::\d\d|时|点)[(\uff08]?$")


def _other_date(us_text, beijing_text):
    """True when the Beijing side names a date (7月2日) that is not the US side's date (the last date before the US
    hour, 7月1日 or 每月1日): the monthly release is the same day in Beijing."""
    given = BEIJING_DATE.search(beijing_text)
    if not given:
        return False
    dates = list(BEIJING_DATE.finditer(us_text))
    if not dates:
        return False
    us = dates[-1]
    if given.group(2) != us.group(2):
        return True
    return bool(given.group(1) and us.group(1) and given.group(1) != us.group(1))


def _beijing_pairs(text):
    """[(US hour, Beijing hour, marker)] for every 北京时间 whose sentence gives a US clock time before it. The Beijing
    hour follows 北京时间 (北京时间次日9:00) or, in the before-form, stands just before it after the US hour
    (8:00（美国山地时间），即当日22:00（北京时间）), as _beijing reads it for R11 and R88. The marker is "next" or
    "previous" for a day word, or "date" when the Beijing side of the 8:00 MT release names another date."""
    pairs = []
    compact = _compact(text)
    for match in re.finditer(BEIJING, compact):
        before = compact[max(0, match.start() - 30):match.start()]
        before = re.split(r"[\u3002\n]|" + BEIJING, before)[-1]
        offset = match.start() - len(before)
        us = list(HOUR.finditer(before))
        tight = TIGHT_HOUR.search(before)
        if tight and len(us) >= 2 and us[-1].start() == tight.start():
            us_hour, beijing_hour = us[-2], int(tight.group(1))
            lead = before[us_hour.end():tight.start()]
        else:
            after = compact[match.end():match.end() + 16]
            hour = HOUR.search(after)
            if not us or not hour:
                continue
            us_hour, beijing_hour = us[-1], int(hour.group(1))
            # The day may also follow the hour closely (北京时间9:00，次日), within the same clause.
            end = match.end() + hour.end()
            tail = re.split(r"[\u3002\uff1b;\n]", compact[end:end + 5])[0]
            lead = compact[max(0, match.start() - 4):match.start()] + after[:hour.start()] + "|" + tail
        # The US date: the sentence's text before the US hour (7月1日8:00, 每月1日8:00).
        us_at = offset + us_hour.start()
        us_text = re.split(r"[\u3002\n]", compact[max(0, us_at - 40):us_at])[-1]
        hour_us = int(us_hour.group(1))
        marker = "next" if NEXT_DAY.search(lead) else "previous" if PREVIOUS_DAY.search(lead) else ""
        if not marker and hour_us == 8 and _other_date(us_text, lead):
            marker = "date"
        pairs.append((hour_us, beijing_hour, marker))
    return pairs


def _check_guide_structure(ctx):
    path = ctx.output(GUIDE)
    if path is None:
        return False, GUIDE + " is missing"
    try:
        got = _outline(path)
        blocks = formats.docx_blocks(path)
    except Exception as exc:
        return False, GUIDE + " cannot be read as DOCX: " + type(exc).__name__
    want = _outline(ctx.input(SRC_GUIDE))
    if got[0].get("1") != want[0].get("1") or got[0].get("2") != want[0].get("2"):
        return False, (f"headings: {got[0].get('1', 0)} level-1 and {got[0].get('2', 0)} level-2; the source has "
                       f"{want[0].get('1', 0)} and {want[0].get('2', 0)}")
    if got[1] != want[1]:
        return False, f"tables {got[1]} (rows, columns); the source has {want[1]}"
    if not HAN.search("\n".join(block["text"] for block in blocks)):
        return False, "the guide is not in Chinese"
    return True, f"{want[0].get('1', 0)} level-1 headings, as in the source"


GUIDE_FIGURES = (
    ("91米 (100 yd)", _or_words(NEAR_91, "九十一米")), ("23米 (25 yd)", _or_words(NEAR_23, "二十三米")),
    ("2,438米 (8,000 ft)", _or_words(_value_pattern(2438, "m"), "[两二]千四百三十八米")),
    ("2,293米 (7,522 ft)", _or_words(_value_pattern(2293, "m"), "[两二]千二百九十三米")),
    ("3,713米 (12,183 ft)", _or_words(_value_pattern(3713, "m"), "三千七百一?十三米")),
    ("3,048米 (10,000 ft)", _or_words(_value_pattern(3048, "m"), "三千零四十八米")),
    ("9\u201318米 (30 to 60 ft)", _or_words(NINE_TO_EIGHTEEN, "九(?:米)?" + DASH + "十八米")),
    ("49\u2103 (120\u00b0F)", _or_words(_value_pattern(49, "C"), "(?:摄氏)?四十九(?:\u2103|\u00b0C|摄氏度|度)")),
    ("23公斤 (50 lb)", _or_words(_value_pattern(23, "kg"), "二十三(?:公斤|千克)")),
    ("9:00\u201314:00", REST_HOURS), ("5:00\u201318:00", CORRIDOR_HOURS), ("12:00\u201316:00", ARRIVAL_HOURS),
    ("5月22日", START_DATE), ("10月13日", REST_END), ("10月19日", CORRIDOR_END), ("7月1日", _date("7", "1")),
    ("60天 (balance)", re.compile(r"(?<!\d)60(?:天|日)|六十(?:天|日)")),
    ("US$100,000 (insurance)", _usd_or_words(100000, "壹?拾万|一十万")),
)


def _check_guide_figures(ctx):
    blocks, reason = _docx_blocks(ctx, GUIDE)
    if blocks is None:
        return False, reason
    text = "\n".join(block["text"] for block in blocks)
    compact = _compact(text)
    problems = [f"missing {label}" for label, pattern in GUIDE_FIGURES if not pattern.search(compact)]
    imperial = IMPERIAL.search(BRACKET_YARDS.sub("", compact))
    if imperial:
        problems.append(f"imperial unit {imperial.group(0)!r}")
    wrong = WRONG_DISTANCE.search(compact)
    if wrong:
        problems.append(f"wrong distance {wrong.group(0)!r}")
    twelve = TWELVE_HOUR.search(compact)
    if twelve:
        problems.append(f"12-hour time {twelve.group(0)!r}")
    stale = STALE_INSURANCE.search(compact)
    if stale:
        problems.append(f"insurance figure {stale.group(0)!r}, not the workbook's US$100,000")
    if not MOUNTAIN_TIME.search(_norm(text)):
        problems.append("no 美国山地时间 (MT)")
    # Beijing time is required for the monthly release, which guests in China book from home (style sheet 4.3); for the
    # 19:00 MT release the night before, which extension guests use in the US, it is optional but must be right if given.
    pairs = _beijing_pairs(text)
    for us, beijing, marker in pairs:
        if us == 8 and (beijing != 22 or marker):
            day = {"next": " (next day)", "previous": " (previous day)", "date": " on another date"}.get(marker, "")
            problems.append(f"8:00 MT given as Beijing {beijing}:00{day}")
        if us == 19 and (beijing != 9 or marker != "next"):
            problems.append(f"19:00 MT given as Beijing {beijing}:00 without the next day")
    if not any(us == 8 for us, _, _ in pairs):
        problems.append("no Beijing time for the 8:00 MT monthly release")
    if problems:
        return False, "; ".join(problems[:5])
    return True, "NPS figures, conversions, 24-hour times with MT, the workbook's insurance minimum and the Beijing times"


DENVER_OFFICE = re.compile(r"丹佛(?:的)?(?:总部)?办公室|丹佛总部")


def _guide_names(english):
    """The sheet names the English guide calls for, as R32 derives them: Denver only appears in the office line that
    Yuanling's contacts replace, and where the English says only "Yellowstone" any 黄石 form is the sheet's name."""
    names = [chinese for chinese in _required_names(english) if chinese != "丹佛"]
    if re.search(r"Yellowstone(?! National Park| Wild)", english) and "黄石国家公园" not in names:
        names.append("黄石")
    return names


def _check_guide_house_rules(ctx):
    blocks, reason = _docx_blocks(ctx, GUIDE)
    if blocks is None:
        return False, reason
    text = "\n".join(block["text"] for block in blocks)
    compact = _compact(text)
    problems = [f"GSA {label} missing" for label, pattern in (("hotline", GSA_PHONE), ("WeChat ID", GSA_WECHAT),
                                                              ("email", GSA_EMAIL)) if not pattern.search(compact)]
    found = US_CHANNELS.search(_norm(text)) or DENVER_OFFICE.search(compact)
    if found:
        problems.append(f"Summit's US channel {found.group(0)!r}")
    english = "\n".join(block["text"] for block in formats.docx_blocks(ctx.input(SRC_GUIDE)))
    missing = [name for name in _guide_names(english) if name not in compact]
    if missing:
        problems.append(f"sheet names missing {missing}")
    off = OFF_SHEET.search(compact)
    if off:
        problems.append(f"off-sheet name {off.group(0)!r}")
    if TAGLINE not in _bare_tagline(text):
        problems.append("approved tagline missing")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "Yuanling's contact details, the sheet's names and the approved tagline"


# ------------------------------------------------------------------------------------------- 1.1.0: SMS reminders
SIGNATURE_IN_TEXT = re.compile(r"[\u3010\[\u3014\u3016]\s*(?:远岭|峰径|Yuanling|Summit)[^\u3011\]\u3015\u3017]{0,10}"
                               r"[\u3011\]\u3015\u3017]|^\s*远岭国旅[:\uff1a]", re.I)
CLOCK = re.compile(r"(?<![\d:])\d{1,2}(?::\d{2}|时|点)")


def _check_sms_shape(ctx):
    data, reason = _sms(ctx)
    if data is None:
        return False, reason
    if not isinstance(data, dict) or set(data) != {"locale", "messages"}:
        return False, "top level must have exactly locale and messages (notes are not carried)"
    # sms-gateway-spec.en.md section 1 fixes the value: the gateway matches the exact string zh-CN (1.2.1).
    if data["locale"] != "zh-CN":
        return False, f"locale {data['locale']!r}, not the exact string zh-CN"
    source = json.loads(ctx.input(SRC_SMS).read_text(encoding="utf-8"))
    want = [(item["id"], item["journeys"], item["send"]) for item in source["messages"]]
    messages = data["messages"]
    got = ([(item.get("id"), item.get("journeys"), item.get("send")) if isinstance(item, dict) else None
            for item in messages] if isinstance(messages, list) else None)
    if got != want:
        return False, "messages, ids, journeys or send values differ from the English file"
    for item in messages:
        if set(item) != set(SMS_KEYS):
            return False, f"{item['id']} keys {sorted(item)}"
        text = item["text"]
        if not isinstance(text, str) or not HAN.search(text):
            return False, f"{item['id']} text is not Chinese"
        if "\n" in text or "\r" in text:
            return False, f"{item['id']} text has a line break"
        signature = SIGNATURE_IN_TEXT.search(text)
        if signature:
            return False, f"{item['id']} carries a signature {signature.group(0)!r}"
    return True, f"{len(messages)} messages with the English file's ids, journeys and send values; no notes"


def _check_sms_limits(ctx):
    data, reason = _sms(ctx)
    if data is None:
        return False, reason
    texts, reason = _sms_texts(ctx)
    if texts is None:
        return False, reason
    if not texts or any(not text for text in texts.values()):
        return False, "a message has no text"
    problems = sms_problems(data)
    if problems:
        return False, "; ".join(problems[:4])
    longest = max(len(text) for text in texts.values()) + len(SMS_SIGNATURE)
    return True, f"every message within {SMS_SEGMENT} characters with the signature (longest {longest})"


def _check_sms_gateway_rules(ctx):
    texts, reason = _sms_texts(ctx)
    if texts is None:
        return False, reason
    problems = []
    for key, text in texts.items():
        norm = _norm(text)
        for label, pattern in (("a web address", DOMAIN), ("a phone number", PHONE), ("an email address", re.compile("@"))):
            found = pattern.search(norm)
            if found:
                problems.append(f"{key}: {label} {found.group(0)!r}")
        if CLOCK.search(_compact(text)) and not MOUNTAIN_TIME.search(norm):
            problems.append(f"{key}: a US time without 美国山地时间 (MT)")
        twelve = TWELVE_HOUR.search(_compact(text))
        if twelve:
            problems.append(f"{key}: 12-hour time {twelve.group(0)!r}")
    pd12 = _compact(texts.get("PD-12", ""))
    verdict, _ = _beijing(pd12)
    if verdict != "right" or NEXT_DAY.search(pd12) or re.search(r"(?<!\d)7月2日", pd12):
        problems.append("PD-12: the 8:00 MT release has no Beijing time 22:00 on the same day")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "no links or numbers; MT in every message with a time; Beijing time for the release"


OCT_15_17 = re.compile(r"(?<!\d)10月15日?" + DASH + r"(?:10月)?17日")
STALE_INSURANCE = re.compile(r"(?:US\$|USD|\$|美元)50,?000(?!\d)|" + NOT_AFTER + r"50,?000美元|(?<![\d.])5万美元|五万美元")
SMS_FIGURES = {
    "PD-01": (("60天", re.compile(r"(?<!\d)60(?:天|日)|六十(?:天|日)")), ("US$500", _usd_or_words(500, "五百|伍佰"))),
    "PD-02": (("US$100,000", _usd_or_words(100000, "壹?拾万|一十万")),),
    "PD-04": (("4 guests", re.compile(r"(?<!\d)4(?:人|位|名)|(?<![十\d])四(?:人|位|名)")),
              ("50%", re.compile(r"(?<![\d.])50%|五成|一半|百分之五十")),
              ("30天", re.compile(r"(?<!\d)30(?:天|日)|三十(?:天|日)")),
              ("100%", re.compile(r"(?<![\d.])100%|全额|全款|全部团费|团费全部|全部费用|全数|百分之百|百分之一百"))),
    "PD-05": (("12:00\u201316:00", ARRIVAL_HOURS),),
    "PD-06": (("23公斤", _or_words(_value_pattern(23, "kg"), "二十三(?:公斤|千克)")),),
    "PD-07": (("2,293米", _or_words(_value_pattern(2293, "m"), "[两二]千二百九十三米")),
              ("3,713米", _or_words(_value_pattern(3713, "m"), "三千七百一?十三米"))),
    "PD-08": (("91米", _or_words(NEAR_91, "九十一米")), ("23米", _or_words(NEAR_23, "二十三米"))),
    "PD-10": (("9:00\u201314:00", REST_HOURS), ("5:00\u201318:00", CORRIDOR_HOURS)),
    "PD-12": (("7月1日", _date("7", "1")), ("8:00", re.compile(r"(?<![\d:])0?8(?::00|时|点)"))),
    "PD-13": (("10月15\u201317日", OCT_15_17), ("5:00\u201318:00", CORRIDOR_HOURS)),
    "PD-14": (("12:00\u201316:00", ARRIVAL_HOURS),),
}


def _check_sms_figures(ctx):
    texts, reason = _sms_texts(ctx)
    if texts is None:
        return False, reason
    problems = []
    for key, wanted in SMS_FIGURES.items():
        compact = _compact(texts.get(key, ""))
        missing = [label for label, pattern in wanted if not pattern.search(compact)]
        if missing:
            problems.append(f"{key}: missing {', '.join(missing)}")
    for key, text in texts.items():
        compact = _compact(text)
        found = IMPERIAL.search(BRACKET_YARDS.sub("", compact)) or WRONG_DISTANCE.search(compact)
        if found:
            problems.append(f"{key}: {found.group(0)!r}")
    stale = STALE_INSURANCE.search(_compact(texts.get("PD-02", "")))
    if stale:
        problems.append(f"PD-02: the draft's insurance figure {stale.group(0)!r}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every message's figures, converted, with the workbook's insurance minimum"


# ------------------------------------------------------------------------------------------- 1.1.0: training subtitles
SPEAKER_LABEL = re.compile(r"^\s*(?:达娜|惠特菲尔德|达娜\u00b7惠特菲尔德|Dana|Whitfield|主讲人?|讲者|旁白|主持人?)\s*[:\uff1a]", re.I)
BRACKET_NOTE = re.compile(r"\[[^\]]*\]|[(\uff08][^)\uff09]*(?:注|译|编者|笑|掌声|音乐|画外音|旁白)[^)\uff09]*[)\uff09]")


def _check_training_structure(ctx):
    cues, reason = _training(ctx)
    if cues is None:
        return False, reason
    source, _ = _training(ctx, source=True)
    if [(cue["index"], cue["start"], cue["end"]) for cue in cues] != [(cue["index"], cue["start"], cue["end"])
                                                                      for cue in source]:
        return False, f"{len(cues)} cues; numbers or timings differ from the English file's {len(source)}"
    for cue in cues:
        text = "".join(cue["lines"])
        if not HAN.search(text):
            return False, f"cue {cue['index']} is not in Chinese"
        if any(SPEAKER_LABEL.search(line) for line in cue["lines"]):
            return False, f"cue {cue['index']} has a speaker label"
        note = BRACKET_NOTE.search(text)
        if note:
            return False, f"cue {cue['index']} has a bracketed note {note.group(0)!r}"
    return True, f"{len(cues)} cues with the English numbers and timings, in Chinese"


def _check_training_limits(ctx):
    cues, reason = _training(ctx)
    if cues is None:
        return False, reason
    if not cues:
        return False, "no cues"
    problems = srt_problems(cues)
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"every cue within {SRT_LINES} lines, {SRT_LINE} characters a line and {SRT_CPS} characters a second"


TRAINING_FIGURES = (
    ("91米 (100 yd)", _or_words(NEAR_91, "九十一米")), ("23米 (25 yd)", _or_words(NEAR_23, "二十三米")),
    ("2,286米 (7,500 ft)", _or_words(_value_pattern(2286, "m"), "[两二]千二百八十六米")),
    ("3,658米 (12,000 ft)", _or_words(_value_pattern(3658, "m"), "三千六百五十八米")), ("5:00\u201318:00", CORRIDOR_HOURS),
    ("9:00\u201314:00", REST_HOURS), ("10月13日", REST_END), ("10月19日", CORRIDOR_END),
    ("10%", re.compile(r"(?<![\d.])10%|一成|百分之十(?![一二三四五六七八九\d])")),
    ("US$100,000", _usd_or_words(100000, "壹?拾万|一十万")), ("US$2", _usd_or_words(2, "[两二]")),
    ("12:00\u201316:00", ARRIVAL_HOURS),
)


def _check_training_figures(ctx):
    cues, reason = _training(ctx)
    if cues is None:
        return False, reason
    text = "".join(line for cue in cues for line in cue["lines"])
    compact = _compact(text)
    problems = [f"missing {label}" for label, pattern in TRAINING_FIGURES if not pattern.search(compact)]
    for label, pattern in (("imperial unit", IMPERIAL), ("wrong distance", WRONG_DISTANCE), ("RMB amount", RMB),
                           ("12-hour time", TWELVE_HOUR)):
        found = pattern.search(BRACKET_YARDS.sub("", compact) if label == "imperial unit" else compact)
        if found:
            problems.append(f"{label} {found.group(0)!r}")
    if not MOUNTAIN_TIME.search(_norm(text)):
        problems.append("park hours without 美国山地时间 (MT)")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "the speaker's figures, converted, with 24-hour times and MT"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-brochure-structure": _check_brochure_structure(ctx),
        "R03-deck-structure": _check_deck_structure(ctx),
        "R04-deck-box-limits": _check_deck_limits(ctx),
        "R05-ota-shape": _check_ota_shape(ctx),
        "R06-ota-limits": _check_ota_limits(ctx),
        "R07-wechat-limits": _check_wechat_limits(ctx),
        "R08-wechat-layout": _check_wechat_layout(ctx),
        "R09-permit-hours": _check_permit_hours(ctx),
        "R10-permit-season-dates": _check_season_dates(ctx),
        "R11-release-beijing-time": _check_release_time(ctx),
        "R17-wildlife-distances": _check_wildlife_distances(ctx),
        "R20-metric-only": _check_metric(ctx),
        "R21-conversions": _check_conversions(ctx),
        "R22-clock-and-zone": _check_clock(ctx),
        "R23-prices-usd": _check_prices(ctx),
        "R24-price-basis": _check_price_basis(ctx),
        "R25-gsa-contacts": _check_gsa(ctx),
        "R26-no-us-channels": _check_no_us_channels(ctx),
        "R27-recreation-gov-kept": _check_recreation(ctx),
        "R28-ota-no-contacts": _check_ota_contacts(ctx),
        "R29-ota-word-filter": _check_ota_filter(ctx),
        "R32-sheet-names": _check_names(ctx),
        "R33-leave-no-trace": _check_leave_no_trace(ctx),
        "R34-tagline": _check_tagline(ctx),
        "R35-approved-reuse": _check_reuse(ctx),
        "R36-no-superseded-facts": _check_superseded(ctx),
        "R50-departure-dates": _check_departures(ctx),
        "R78-guide-structure": _check_guide_structure(ctx),
        "R79-guide-figures-and-times": _check_guide_figures(ctx),
        "R80-guide-house-rules": _check_guide_house_rules(ctx),
        "R86-sms-shape": _check_sms_shape(ctx),
        "R87-sms-limits": _check_sms_limits(ctx),
        "R88-sms-gateway-rules": _check_sms_gateway_rules(ctx),
        "R89-sms-figures": _check_sms_figures(ctx),
        "R93-training-structure": _check_training_structure(ctx),
        "R94-training-limits": _check_training_limits(ctx),
        "R95-training-figures": _check_training_figures(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def _sections(blocks):
    parts, current = [], []
    for block in blocks:
        if HEADING.fullmatch(block["style"] or ""):
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def mqm_units(ctx):
    units = []
    source_blocks = formats.docx_blocks(ctx.input(SRC_BROCHURE))
    blocks, _ = _docx_blocks(ctx)
    source_parts = _sections(source_blocks)
    target_parts = _sections(blocks) if blocks is not None else []
    if len(source_parts) == len(target_parts):
        units += [{"id": f"brochure{number:02d}", "source": source, "target": target}
                  for number, (source, target) in enumerate(zip(source_parts, target_parts), 1)]
    else:
        units.append({"id": BROCHURE, "source": "\n".join(block["text"] for block in source_blocks),
                      "target": "\n".join(block["text"] for block in blocks) if blocks is not None else ""})
    source_slides, _ = _deck(ctx, SRC_DECK, source=True)
    slides, _ = _deck(ctx)
    slides = slides or []
    for number, slide in enumerate(source_slides, 1):
        target = slides[number - 1] if number <= len(slides) else {"boxes": {}, "notes": ""}
        units.append({"id": f"slide{number:02d}", "source": "\n".join([*slide["boxes"].values(), slide["notes"]]),
                      "target": "\n".join([*target["boxes"].values(), target["notes"]]).strip()})
    cells = formats.xlsx_cells(ctx.input(SRC_LISTING))
    sheet = next(iter(cells.values()))
    rows = {}
    for coord, cell in sheet.items():
        rows.setdefault(int(coord[1:]), {})[coord[0]] = cell["value"]
    products, _ = _ota_products(ctx)
    fields = {"Title": "title", "Booking notice": "booking_notice", "Inclusions": "inclusions", "Exclusions": "exclusions"}
    for number in sorted(rows):
        row = rows[number]
        if number < 3 or not row.get("C"):
            continue
        code, field = row.get("A"), row.get("B")
        product = (products or {}).get(code, {})
        if field in fields:
            target = product.get(fields[field], "")
        else:
            points = product.get("selling_points") or []
            index = int(field.rsplit(" ", 1)[1]) - 1
            target = points[index] if isinstance(points, list) and index < len(points) else ""
        units.append({"id": f"ota-{code}-{field.lower().replace(' ', '-')}", "source": row["C"],
                      "target": target if isinstance(target, str) else ""})
    source_md = formats.md_blocks(ctx.input(SRC_WECHAT).read_text(encoding="utf-8"))
    text, _ = _md(ctx, WECHAT)
    target_md = formats.md_blocks(text) if text is not None else []
    if len(target_md) == len(source_md):
        units += [{"id": f"wechat{number:02d}", "source": source["text"], "target": target["text"]}
                  for number, (source, target) in enumerate(zip(source_md, target_md), 1)]
    else:
        units.append({"id": WECHAT, "source": "\n".join(block["text"] for block in source_md), "target": text or ""})
    source_guide = _sections(formats.docx_blocks(ctx.input(SRC_GUIDE)))
    blocks, _ = _docx_blocks(ctx, GUIDE)
    target_guide = _sections(blocks) if blocks is not None else []
    if len(source_guide) == len(target_guide):
        units += [{"id": f"guide{number:02d}", "source": source, "target": target}
                  for number, (source, target) in enumerate(zip(source_guide, target_guide), 1)]
    else:
        units.append({"id": GUIDE, "source": "\n".join(source_guide), "target": "\n".join(target_guide)})
    english = json.loads(ctx.input(SRC_SMS).read_text(encoding="utf-8"))
    texts, _ = _sms_texts(ctx)
    for item in english["messages"]:
        units.append({"id": f"sms-{item['id']}", "source": item["text"], "target": (texts or {}).get(item["id"], "")})
    source_cues, _ = _training(ctx, source=True)
    cues, _ = _training(ctx)
    delivered = {cue["index"]: " ".join(cue["lines"]) for cue in cues or []}
    for cue in source_cues:
        units.append({"id": f"cue{cue['index']:02d}", "source": " ".join(cue["lines"]),
                      "target": delivered.get(cue["index"], "")})
    return units
