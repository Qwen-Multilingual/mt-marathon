"""Deterministic checks and MQM unit alignment for student-tenancy-en-zh (1.2.0).

Two counting rules from client/digital-channels-spec.en.md are implemented once each: width() (section 1, subtitles
and the card: half-width characters 0.5, spaces 0) and count_all() (sections 4-5, WeChat reminders and SMS: every
character 1). build.py enforces the same limits on the golden package and every alternative. Full-width punctuation,
symbols, spaces and CJK characters in regex literals are written as escapes.
"""
import json
import re

from tools.mtm import formats

AGREEMENT = "tenancy-agreement.zh-CN.docx"
GUIDE = "tenant-guide.zh-CN.docx"
FAQ = "faq.zh-CN.md"
SRT = "move-in-briefing.zh-CN.srt"
CARD = "key-facts-card.zh-CN.json"
REMINDERS = "wechat-reminders.zh-CN.json"
SMS = "correction-sms.zh-CN.txt"
QUERIES = "translator-queries.en.md"
SRC_AGREEMENT = "source/tenancy-agreement.en.docx"
SRC_GUIDE = "source/tenant-guide.en.docx"
SRC_FAQ = "source/faq-v2.en.md"
SRC_SRT = "source/move-in-briefing.en.srt"
SRC_CARD = "source/key-facts-card.en.json"
SRC_REMINDERS = "source/wechat-reminders.en.json"
OLD_FAQ_EN = "previous/faq-v1.en.md"
OLD_FAQ_ZH = "previous/faq-v1.zh-CN.md"
CORRECTIONS = "client/corrections-log.en.md"

# ------------------------------------------------------------------------------------------- packet limits
# digital-channels-spec.en.md 2.2, 2.3, 3.3, 4.3 and 5.
SRT_LINE = 15
SRT_CPS = 5
CARD_LIMITS = {"title": 16, "greeting": 40, "label": 4, "text": 42, "footer": 30}
CARD_TEXT_EXCEPTIONS = {"repairs": 56}
CARD_TOP_KEYS = ("card_id", "locale", "_comment", "title", "greeting", "fields", "footer")
CARD_FIELD_KEYS = ("key", "label", "text")
PLACEHOLDER = re.compile(r"\{[^{}]*\}")
THING_LIMIT = 20
PHRASE_LIMIT = 5
REMINDER_FIELDS = ("thing1", "time2", "thing3", "phrase4")
SMS_LIMIT = 70
SMS_SIGNATURE = "\u3010Kelderby\u3011"
HAN = re.compile("[\u4e00-\u9fff]")


def width(text):
    """Spec 1.1: spaces of any kind are not counted; printable ASCII (Latin letters, digits, keyboard punctuation and
    symbols) and the pound sign count 0.5; every other character counts 1."""
    total = 0.0
    for ch in text:
        if ch.isspace() or ch in "\u200b\ufeff":
            continue
        total += 0.5 if ("\x21" <= ch <= "\x7e" or ch == "\u00a3") else 1.0
    return total


def count_all(text):
    """Spec 4.2 and 5.1: every character counts one, spaces and punctuation of either width included."""
    return len(text)


def cue_seconds(cue):
    return (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0


def cue_budget(cue):
    return min(float(SRT_LINE), SRT_CPS * cue_seconds(cue))


def card_limit(part, key=None):
    if part == "text" and key in CARD_TEXT_EXCEPTIONS:
        return CARD_TEXT_EXCEPTIONS[key]
    return CARD_LIMITS[part]


def reminder_problems(data):
    """Spec 4.3 rules for one reminder's data object: the reasons it would be rejected (time2 is R60's)."""
    if not isinstance(data, dict) or set(data) != set(REMINDER_FIELDS):
        return ["data must have exactly thing1, time2, thing3 and phrase4"]
    problems = []
    for name in REMINDER_FIELDS:
        if not isinstance(data[name], str) or not data[name].strip():
            problems.append(f"{name} is not a non-empty string")
    if problems:
        return problems
    for name in ("thing1", "thing3"):
        if count_all(data[name]) > THING_LIMIT:
            problems.append(f"{name} has {count_all(data[name])} characters (limit {THING_LIMIT})")
    phrase = data["phrase4"]
    if count_all(phrase) > PHRASE_LIMIT or not all(HAN.fullmatch(ch) for ch in phrase):
        problems.append(f"phrase4 {phrase!r} is not 1-{PHRASE_LIMIT} Chinese characters only")
    return problems


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uffe1\uff0f",
                      "0123456789:.%\u00a3/")
SPACE = "[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]"
SPACES = re.compile(SPACE + "+")


def _norm(text):
    return text.translate(WIDTH)


def _compact(text):
    return SPACES.sub("", _norm(text))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
def _docx_blocks(ctx, name, source=False):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _text(blocks):
    return "\n".join(block["text"] for block in blocks)


def _srt(ctx):
    path = ctx.output(SRT)
    if path is None:
        return None, SRT + " is missing"
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8")), ""
    except (ValueError, UnicodeError) as exc:
        return None, SRT + " cannot be parsed as SRT: " + str(exc)


def _source_cues(ctx):
    return formats.parse_srt(ctx.input(SRC_SRT).read_text(encoding="utf-8"))


def _json_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return json.loads(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, name + " is not UTF-8 JSON: " + type(exc).__name__


def _card(ctx):
    return _json_output(ctx, CARD)


def _card_fields(card):
    """{key: field dict} for well-formed fields, or {} when the card has no fields array."""
    fields = card.get("fields") if isinstance(card, dict) else None
    if not isinstance(fields, list):
        return {}
    return {item["key"]: item for item in fields if isinstance(item, dict) and isinstance(item.get("key"), str)}


def _card_text(card, key):
    value = _card_fields(card).get(key, {}).get("text")
    return value if isinstance(value, str) else ""


def _reminders(ctx):
    return _json_output(ctx, REMINDERS)


def _reminder_data(data):
    """{id: data dict} for well-formed reminders, or {} when the file has no reminders array."""
    items = data.get("reminders") if isinstance(data, dict) else None
    if not isinstance(items, list):
        return {}
    return {item["id"]: item.get("data") if isinstance(item.get("data"), dict) else {}
            for item in items if isinstance(item, dict) and isinstance(item.get("id"), str)}


def _reminder_text(data, rid, fields=("thing1", "thing3")):
    item = _reminder_data(data).get(rid, {})
    return "\n".join(str(item.get(name, "")) for name in fields)


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for item in value.values():
            yield from _strings(item)


def _md(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except UnicodeError:
        return None, name + " is not UTF-8 text"


def _sms_lines(text):
    """Return physical message lines, including blank lines; the final line ending terminates its message."""
    lines = text.replace("\r\n", "\n").split("\n")
    if lines[-1] == "":
        lines.pop()
    return lines


def _card_tenant_strings(card):
    """The card's tenant-facing strings (the developers' _comment is not one)."""
    if not isinstance(card, dict):
        return []
    return [value for key, value in card.items() if key != "_comment" for value in _strings(value)]


def _deliverable_texts(ctx, names=("agreement", "guide", "faq", "srt", "card", "reminders", "sms")):
    """[(label, text or None, reason)] for the Chinese deliverables."""
    result = []
    for label in names:
        if label in ("agreement", "guide"):
            blocks, reason = _docx_blocks(ctx, AGREEMENT if label == "agreement" else GUIDE)
            result.append((label, _text(blocks) if blocks is not None else None, reason))
        elif label in ("faq", "sms"):
            text, reason = _md(ctx, FAQ if label == "faq" else SMS)
            result.append((label, text, reason))
        elif label == "srt":
            cues, reason = _srt(ctx)
            result.append((label, "\n".join(" ".join(cue["lines"]) for cue in cues) if cues is not None else None, reason))
        elif label == "card":
            card, reason = _card(ctx)
            result.append((label, "\n".join(_card_tenant_strings(card)) if card is not None else None, reason))
        elif label == "reminders":
            data, reason = _reminders(ctx)
            text = None
            if data is not None:
                text = "\n".join(value for item in _reminder_data(data).values() for value in _strings(item))
            result.append((label, text, reason))
    return result


# ------------------------------------------------------------------------------------------- FAQ structure
COMMENT = re.compile(r"<!--.*?-->", re.S)


def faq_units(text):
    """The FAQ as units: [("title", text), ("subtitle", text), ("intro", text), ("q", question, answer), ...]. HTML
    comments are dropped; an answer is every paragraph up to the next heading."""
    blocks = formats.md_blocks(COMMENT.sub("", text))
    head, units, current = [], [], None
    for block in blocks:
        if block["kind"] == "heading" and block["text"].startswith("## "):
            current = [block["text"][3:].strip(), []]
            units.append(current)
        elif block["kind"] == "heading" and block["text"].startswith("# ") and current is None and not head:
            head.append(("title", block["text"][2:].strip()))
        elif current is None:
            head.append(("subtitle" if len(head) == 1 else "intro", block["text"].strip()))
        else:
            current[1].append(block["text"].strip())
    return head, [(question, "\n".join(answer)) for question, answer in units]


def _faq_output(ctx):
    text, reason = _md(ctx, FAQ)
    if text is None:
        return None, None, reason
    return text, faq_units(text), ""


# ------------------------------------------------------------------------------------------- shared patterns
NOT_DIGIT_BEFORE = "(?<!\\d)(?<!\\d[.,])"
NOT_DIGIT_AFTER = "(?![\\d]|[.,]\\d)"


def _amount(value):
    """A pound amount: the pound sign before the figure or 英镑 after it; thousands separator optional."""
    digits = str(value)
    body = digits[:-3] + "[,\uff0c]?" + digits[-3:] if len(digits) > 3 else digits
    figure = NOT_DIGIT_BEFORE + body + NOT_DIGIT_AFTER
    return re.compile("\u00a3" + body + NOT_DIGIT_AFTER + "|" + figure + "(?:\u82f1\u9551|\u9551)")


CN_NUM = {1: "\u4e00", 2: "\u4e24|\u4e8c", 3: "\u4e09", 4: "\u56db", 5: "\u4e94", 6: "\u516d", 7: "\u4e03", 8: "\u516b", 9: "\u4e5d", 10: "\u5341", 12: "\u5341\u4e8c",
          14: "\u5341\u56db", 20: "\u4e8c\u5341", 21: "\u4e8c\u5341\u4e00", 24: "\u4e8c\u5341\u56db", 28: "\u4e8c\u5341\u516b", 30: "\u4e09\u5341"}


def _count(value, units, chinese=True):
    """A count of days, weeks, months, nights or hours: Arabic or (where natural) Chinese numerals, optional 个. A
    figure that ends a calendar date (9月30日) is not a count."""
    numbers = ["(?<!\u6708)" + NOT_DIGIT_BEFORE + str(value) + NOT_DIGIT_AFTER]
    if chinese and value in CN_NUM:
        numbers.append("(?<![\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341])(?:" + CN_NUM[value] + ")")
    return re.compile("(?:" + "|".join(numbers) + ")\u4e2a?(?:" + units + ")")


DAYS = "\u5929|\u65e5(?!\u8d77|\u81f3|\u524d|\u6216)"  # 天, or 日 when it is not a date followed by 起/至/前/或
NIGHTS = "\u665a|\u591c"
MONTHS = "\u6708(?!\\d|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]|\u5e95|\u672b)"  # 个月, not a calendar month (月1日, 月底)
WEEKS = "\u5468|\u661f\u671f|\u793c\u62dc"
HOURS = "\u5c0f\u65f6|\u949f\u5934"
YEARS = "\u5e74(?!\\d)"

# Five people: 五人, 五名住户, 五位, 5位, 五名租客, 五名居住者, 五个人, 你们五个; not 十五人 or 25人.
FIVE_PERSONS = re.compile("(?<![\u5341\\d])(?:\u4e94|5)(?:\u540d|\u4e2a|\u4f4d)?(?:\u4eba|\u4f4f\u6237|\u79df\u5ba2|\u5c45\u4f4f\u8005|\u4f4f\u5ba2)|(?<![\u5341\\d])(?:\u4e94|5)(?:\u4f4d|\u540d)(?![\\d])"
                          "|(?:\u4f60\u4eec|\u6211\u4eec)(?:\u4e94|5)(?:\u4e2a|\u4f4d)?")
# Five housemates or five payments (FAQ): the persons above, or 五笔, 五份, 分五次, 五次.
FIVE_SHARES = re.compile(FIVE_PERSONS.pattern + "|(?<![\u5341\\d])(?:\u4e94|5)(?:\u7b14|\u4efd|\u6b21)|\u5206(?:\u4e94|5)(?:\u7b14|\u4efd|\u6b21)?")


def _date(year, month, day):
    prefix = (str(year) + "\u5e74") if year else ""
    return re.compile(NOT_DIGIT_BEFORE + prefix + str(month) + "\u6708" + str(day) + "\u65e5")


def _sept30():
    """30 September: 9月30日, or 9月底/9月末 (the same day)."""
    return re.compile(_date(None, 9, 30).pattern + "|(?:9|\u4e5d)\u6708(?:\u5e95|\u672b)")


def _day_of_month(day):
    """A day of the month on its own (每月9日, 某月8日, 9日), not the day of a calendar date (1月9日)."""
    return re.compile("(?<!\\d)(?<!\\d\u6708)" + str(day) + "\u65e5")


def _search_all(text, required):
    compact = _compact(text)
    return [label for label, pattern in required if not pattern.search(compact)]


def _phone(number):
    groups = number.split(" ")
    return re.compile(NOT_DIGIT_BEFORE + (SPACE + "+").join(groups) + "(?!\\d)")


def _literal(text):
    """An exact literal, allowing any kind of space for its spaces and either comma width for its commas."""
    parts = []
    for ch in text:
        if ch == " ":
            parts.append(SPACE + "+")
        elif ch == ",":
            parts.append("[,\uff0c]")
        else:
            parts.append(re.escape(ch))
    return re.compile("".join(parts))


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (AGREEMENT, GUIDE):
        blocks, reason = _docx_blocks(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or f"{name} is empty"))
    cues, reason = _srt(ctx)
    verdicts.append((bool(cues), f"{SRT} parses" if cues else reason or f"{SRT} has no cues"))
    for name in (CARD, REMINDERS):
        data, reason = _json_output(ctx, name)
        verdicts.append((isinstance(data, dict), f"{name} parses" if isinstance(data, dict) else reason or f"{name} is not an object"))
    for name in (FAQ, SMS, QUERIES):
        text, reason = _md(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or f"{name} is empty"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02, R03 structure
HEADING = re.compile("(?:Heading|\u6807\u9898)\\s*(\\d)")
# A clause or paragraph number opening a paragraph: 9.4, 9.4\u3000, 第9.4条 (dotted numbers only; a plain list number
# such as the house rules' 1. may also be Word list numbering)
CLAUSE = re.compile("\\s*(?:\u7b2c\\s*)?(\\d{1,2}\\.\\d{1,2})(?![\\d.]\\d)")
BULLET_TEXT = re.compile("\\s*[\u2022\u00b7\u30fb\u25cf\u25aa\\-\u2013\u2014*]\\s*")


def _outline(path):
    import docx

    document = docx.Document(str(path))
    levels, clauses, bullets = {}, [], 0
    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue
        style = paragraph.style.name if paragraph.style is not None else ""
        match = HEADING.fullmatch(style)
        if match:
            levels[match.group(1)] = levels.get(match.group(1), 0) + 1
            continue
        if "List" in style or "\u5217\u8868" in style or BULLET_TEXT.match(text):
            bullets += 1
            continue
        found = CLAUSE.match(_norm(text))
        if found:
            clauses.append(found.group(1))
    tables = [(len(table.rows), len(table.columns)) for table in document.tables]
    return {"levels": levels, "clauses": clauses, "bullets": bullets, "tables": tables}


def _check_docx_structure(ctx, name, source, keys):
    path = ctx.output(name)
    if path is None:
        return False, name + " is missing"
    try:
        got = _outline(path)
    except Exception as exc:
        return False, name + " cannot be read as DOCX: " + type(exc).__name__
    want = _outline(ctx.input(source))
    problems = []
    if "levels" in keys and got["levels"] != want["levels"]:
        problems.append(f"headings by level {dict(sorted(got['levels'].items()))}; the source has "
                        f"{dict(sorted(want['levels'].items()))}")
    if "tables" in keys and got["tables"] != want["tables"]:
        problems.append(f"tables (rows, columns) {got['tables']}; the source has {want['tables']}")
    if "clauses" in keys and got["clauses"] != want["clauses"]:
        missing = [number for number in want["clauses"] if number not in got["clauses"]]
        problems.append("clause numbering differs from the source" + (f"; missing {missing[:5]}" if missing else ""))
    if "bullets" in keys and got["bullets"] != want["bullets"]:
        problems.append(f"{got['bullets']} list items; the source has {want['bullets']}")
    if problems:
        return False, f"{name}: " + "; ".join(problems)
    return True, f"{name}: headings, " + ", ".join(sorted(keys - {"levels"})) + " as in the source"


def _check_agreement_structure(ctx):
    return _check_docx_structure(ctx, AGREEMENT, SRC_AGREEMENT, {"levels", "tables", "clauses"})


def _check_guide_structure(ctx):
    return _check_docx_structure(ctx, GUIDE, SRC_GUIDE, {"levels", "bullets"})


# ------------------------------------------------------------------------------------------- R04, R05 subtitles
def _check_srt_timings(ctx):
    cues, reason = _srt(ctx)
    if cues is None:
        return False, reason
    source = _source_cues(ctx)
    indices = [cue["index"] for cue in cues]
    if indices != list(range(1, len(source) + 1)):
        return False, f"{len(cues)} cues numbered {indices[:3]}...; the source has cues 1..{len(source)}"
    changed = [cue["index"] for cue, want in zip(cues, source) if (cue["start"], cue["end"]) != (want["start"], want["end"])]
    if changed:
        cue = cues[changed[0] - 1]
        return False, f"cue {changed[0]} is timed {cue['start']} --> {cue['end']}; {len(changed)} cue(s) retimed"
    return True, f"{len(cues)} cues with the source numbers and timings"


NOTE = re.compile("[\\[\\](){}\u3010\u3011\uff08\uff09\u3014\u3015\uff3b\uff3d\uff5b\uff5d\u3016\u3017]|\u8bd1\u6ce8|\u8bd1\u8005\u6ce8")


def _check_srt_limits(ctx):
    cues, reason = _srt(ctx)
    if cues is None:
        return False, reason
    bad = []
    for cue in cues:
        lines = [line for line in cue["lines"]]
        if len(lines) != 1 or not lines[0].strip():
            bad.append(f"cue {cue['index']} has {len(lines)} lines")
            continue
        line = lines[0]
        size = width(line)
        if size > SRT_LINE:
            bad.append(f"cue {cue['index']} has {size:g} characters (limit {SRT_LINE})")
        elif size > SRT_CPS * cue_seconds(cue) + 1e-9:
            bad.append(f"cue {cue['index']} has {size:g} characters in {cue_seconds(cue):g} s (limit {SRT_CPS}/s)")
        if NOTE.search(line):
            bad.append(f"cue {cue['index']} carries a bracket or note: {line!r}")
    if bad:
        return False, "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, "every cue one line within the length and reading-speed limits"


# ------------------------------------------------------------------------------------------- R06, R07 card
def _source_card(ctx):
    return json.loads(ctx.input(SRC_CARD).read_text(encoding="utf-8"))


def _check_card_structure(ctx):
    card, reason = _card(ctx)
    if card is None:
        return False, reason
    source = _source_card(ctx)
    if not isinstance(card, dict) or set(card) != set(CARD_TOP_KEYS):
        return False, f"top-level keys {sorted(card) if isinstance(card, dict) else type(card).__name__}"
    if card["card_id"] != source["card_id"]:
        return False, f"card_id {card['card_id']!r}"
    if card["locale"] != "zh-CN":
        return False, f"locale {card['locale']!r}"
    fields = card["fields"]
    if not isinstance(fields, list) or any(not isinstance(item, dict) or set(item) != set(CARD_FIELD_KEYS) for item in fields):
        return False, "fields must be objects with exactly key, label and text"
    keys = [item["key"] for item in fields]
    want = [item["key"] for item in source["fields"]]
    if keys != want:
        return False, f"field keys {keys}; expected {want} in order"
    for name in ("title", "greeting", "footer"):
        if not isinstance(card[name], str) or not card[name].strip():
            return False, f"{name} is not a non-empty string"
    for item in fields:
        if not all(isinstance(item[part], str) and item[part].strip() for part in ("label", "text")):
            return False, f"{item['key']}: label or text is not a non-empty string"
    for name, english, chinese in [(name, source[name], card[name]) for name in ("title", "greeting", "footer")] +\
            [(item["key"] + " " + part, src[part], item[part]) for item, src in zip(fields, source["fields"])
             for part in ("label", "text")]:
        want_ph, got_ph = sorted(PLACEHOLDER.findall(english)), sorted(PLACEHOLDER.findall(chinese))
        if want_ph != got_ph:
            return False, f"{name}: placeholders {got_ph}; the English has {want_ph}"
    return True, "keys, order, card_id, locale and placeholders as specified"


def _check_card_limits(ctx):
    card, reason = _card(ctx)
    if card is None:
        return False, reason
    if not isinstance(card, dict):
        return False, CARD + " is not an object"
    problems = []
    for part in ("title", "greeting", "footer"):
        value = card.get(part)
        if isinstance(value, str) and width(value) > card_limit(part):
            problems.append(f"{part} {width(value):g} (limit {card_limit(part)})")
    for key, item in _card_fields(card).items():
        for part in ("label", "text"):
            value = item.get(part)
            if isinstance(value, str) and width(value) > card_limit(part, key):
                problems.append(f"{key} {part} {width(value):g} (limit {card_limit(part, key)})")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every card field within its limit"


# ------------------------------------------------------------------------------------------- R08 contacts (look-alikes)
PHONES = {"office": _phone("0114 496 0815"), "old_emergency": _phone("0114 496 0372"),
          "emergency": _phone("0114 496 0388"), "dps": _phone("0330 303 0030"), "gas": _phone("0800 111 999")}
EMAIL_LETTINGS = re.compile(r"(?<![A-Za-z0-9._-])lettings@kelderbylettings\.co\.uk(?![A-Za-z0-9_-])")
EMAIL_REPAIRS = re.compile(r"(?<![A-Za-z0-9._-])repairs@kelderbylettings\.co\.uk(?![A-Za-z0-9_-])")
PROPERTY = _literal("14 Haddow Rise, Sheffield S10 4CK")
OFFICE = _literal("Unit 6, Brindle Court, Sheffield S1 2KC")
TENANTS = ("CHEN Yutong", "LI Haoran", "WANG Siqi", "ZHAO Mingxuan", "LIU Jiaxin")


def _phone_loose(number):
    """The number with any spacing (or none) between its groups: which number appears is R54's and R55's; how it is
    written is R08's."""
    return re.compile(NOT_DIGIT_BEFORE + (SPACE + "*").join(number.split(" ")) + "(?!\\d)")


LOOSE = {"old_emergency": _phone_loose("0114 496 0372"), "emergency": _phone_loose("0114 496 0388")}
SEPARATORS = "(?:" + SPACE + "|[-.\u2010-\u2015])*"
OUT_OF_HOURS = re.compile(NOT_DIGIT_BEFORE + "0114" + SEPARATORS + "496" + SEPARATORS + "03(?:72|88)(?!\\d)")


def _require(text, items):
    return [label for label, pattern in items if not pattern.search(_norm(text))]


def _check_contacts(ctx):
    verdicts = []
    scopes = {
        "agreement": [("KL/HR14/APT/2611", _literal("KL/HR14/APT/2611")), ("HMO/2025/0417", _literal("HMO/2025/0417")),
                      ("property address", PROPERTY), ("office address", OFFICE),
                      ("Kelderby Lettings Ltd", _literal("Kelderby Lettings Ltd")), ("Gareth Oddington", _literal("Gareth Oddington")),
                      ("0114 496 0815", PHONES["office"]), ("0330 303 0030", PHONES["dps"]),
                      ("lettings@", EMAIL_LETTINGS), ("repairs@", EMAIL_REPAIRS)],
        "guide": [("property address", PROPERTY)],
        "faq": [("14 Haddow Rise", _literal("14 Haddow Rise")), ("Megan", _literal("Megan")), ("repairs@", EMAIL_REPAIRS),
                ("0114 496 0815", PHONES["office"]), ("0800 111 999", PHONES["gas"])],
        "srt": [("14 Haddow Rise", _literal("14 Haddow Rise")), ("Megan", _literal("Megan")), ("Gareth", _literal("Gareth")),
                ("0114 496 0815", PHONES["office"]), ("0800 111 999", PHONES["gas"])],
        "card": [("14 Haddow Rise", _literal("14 Haddow Rise")), ("Megan", _literal("Megan")), ("repairs@", EMAIL_REPAIRS),
                 ("0114 496 0815", PHONES["office"]), ("0800 111 999", PHONES["gas"])],
        "reminders": [("0800 111 999", PHONES["gas"]), ("Megan", _literal("Megan"))],
    }
    for label, text, reason in _deliverable_texts(ctx, tuple(scopes)):
        if text is None:
            verdicts.append((False, reason))
            continue
        missing = _require(text, scopes[label])
        if label == "agreement":
            missing += [name + " (twice)" for name in TENANTS if len(_literal(name).findall(_norm(text))) < 2]
            if len(PHONES["office"].findall(_norm(text))) < 3:
                missing.append("0114 496 0815 (Part 1, 5.3 and 13.3)")
        missing += [f"out-of-hours number written {found.group(0)!r}" for found in OUT_OF_HOURS.finditer(_norm(text))
                    if not (PHONES["old_emergency"].fullmatch(found.group(0)) or PHONES["emergency"].fullmatch(found.group(0)))]
        if label == "card":
            card, _ = _card(ctx)
            office = _card_text(card, "repairs") + "\n" + str(card.get("footer", ""))
            if len(PHONES["office"].findall(_norm(office))) < 2:
                missing.append("0114 496 0815 in repairs and footer")
        verdicts.append((not missing, f"{label}: missing or altered {', '.join(missing)}" if missing else f"{label}: contacts exact"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R09-R13 figures
AGREEMENT_FIGURES = (
    ("\u00a32,600", _amount(2600)), ("\u00a33,250", _amount(3250)), ("\u00a3650", _amount(650)),
    ("\u00a3130", _amount(130)), ("\u00a350", _amount(50)), ("one week's rent", _count(1, WEEKS)), ("five weeks' rent", _count(5, WEEKS)),
    ("2027\u5e749\u67089\u65e5", _date(2027, 9, 9)), ("10\u67088\u65e5", _date(None, 10, 8)), ("2026\u5e7411\u670816\u65e5", _date(2026, 11, 16)),
    ("2026\u5e7411\u670827\u65e5 (date of the agreement)", _date(2026, 11, 27)), ("2030\u5e743\u670831\u65e5 (licence)", _date(2030, 3, 31)),
    ("the 9th day", _day_of_month(9)), ("the 8th day", _day_of_month(8)), ("3%", re.compile(r"(?<![\d.])3%")),
    ("14 days", _count(14, DAYS)), ("14 nights", _count(14, NIGHTS)), ("28 days", _count(28, DAYS)),
    ("7 days", _count(7, DAYS)), ("30 days", _count(30, DAYS)), ("10 days", _count(10, DAYS)),
    ("24 hours", _count(24, HOURS)), ("two months", _count(2, MONTHS)), ("three months", _count(3, MONTHS)),
    ("four months", _count(4, MONTHS)), ("six months", _count(6, MONTHS)), ("five years", _count(5, YEARS)),
    ("five occupiers", FIVE_PERSONS),
    ("1 June", _date(None, 6, 1)), ("30 September", _sept30()),
    ("09:00", re.compile(r"(?<![\d:])0?9:00")), ("17:30", re.compile(r"(?<![\d:])17:30")),
    ("23:00", re.compile(r"(?<![\d:])23:00")), ("07:00", re.compile(r"(?<![\d:])0?7:00")),
    ("photo 3.4", re.compile(r"(?<![\d.])3\.4(?![\d])")), ("photo 7.2", re.compile(r"(?<![\d.])7\.2(?![\d])")),
)


def _check_agreement_figures(ctx):
    blocks, reason = _docx_blocks(ctx, AGREEMENT)
    if blocks is None:
        return False, reason
    missing = _search_all(_text(blocks), AGREEMENT_FIGURES)
    if missing:
        return False, "agreement: missing or altered " + ", ".join(missing)
    return True, f"agreement: all {len(AGREEMENT_FIGURES)} figures, dates and times present"


GOVUK_FIGURES = (
    ("\u00a3100,000", _amount(100000)), ("\u00a3250", _amount(250)), ("\u00a31,000", _amount(1000)),
    ("\u00a350,000", _amount(50000)), ("21 years", _count(21, YEARS)), ("one week's rent", _count(1, WEEKS)),
    ("5 weeks", _count(5, WEEKS)), ("6 weeks", _count(6, WEEKS)), ("one month's rent", _count(1, MONTHS)),
    ("28 days", _count(28, DAYS)), ("2 months", _count(2, MONTHS)), ("4 months", _count(4, MONTHS)),
    ("6 months", _count(6, MONTHS)), ("1 June", _date(None, 6, 1)), ("30 September", _sept30()),
    ("7 days", _count(7, DAYS)), ("30 days", _count(30, DAYS)), ("10 days", _count(10, DAYS)),
    ("14 days", _count(14, DAYS)), ("3 times", re.compile("(?:3|\u4e09)\u500d")), ("1 year", _count(1, YEARS)),
    ("21 hours", _count(21, HOURS)), ("3 months", _count(3, MONTHS)), ("12 hours", _count(12, HOURS)),
    ("under 20", re.compile("(?<![\\d])20\u5468?\u5c81|\u4e8c\u5341\u5468?\u5c81")), ("1 May 2026", _date(2026, 5, 1)),
)
FAQ_FIGURES = (
    ("1 May 2026", _date(2026, 5, 1)), ("9 September 2027", _date(2027, 9, 9)), ("11:00", re.compile(r"(?<![\d:])11:00")),
    ("\u00a32,600", _amount(2600)), ("\u00a3520", _amount(520)), ("the 9th", _day_of_month(9)), ("\u00a3650", _amount(650)),
    ("\u00a33,250", _amount(3250)), ("one week's rent", _count(1, WEEKS)), ("five weeks' rent", _count(5, WEEKS)),
    ("10 days", _count(10, DAYS)), ("four months (ground 4A)", _count(4, MONTHS)), ("1 June", _date(None, 6, 1)),
    ("30 September", _sept30()), ("9 September (bills)", _date(None, 9, 9)),
    ("two months", _count(2, MONTHS)), ("14 nights", _count(14, NIGHTS)), ("three months", _count(3, MONTHS)),
    ("24 hours", _count(24, HOURS)), ("28 days", _count(28, DAYS)), ("five years", _count(5, YEARS)),
    ("five (housemates or payments)", FIVE_SHARES),
)


def _check_guide_figures(ctx):
    blocks, reason = _docx_blocks(ctx, GUIDE)
    if blocks is None:
        return False, reason
    missing = _search_all(_text(blocks), GOVUK_FIGURES)
    if missing:
        return False, "guide (GOV.UK extracts): missing or altered " + ", ".join(missing)
    return True, f"guide (GOV.UK extracts): all {len(GOVUK_FIGURES)} figures present"


def _check_faq_figures(ctx):
    text, reason = _md(ctx, FAQ)
    if text is None:
        return False, reason
    missing = _search_all(text, FAQ_FIGURES)
    counts = {"24 hours (twice)": (_count(24, HOURS), 2), "28 days (twice)": (_count(28, DAYS), 2)}
    missing += [label for label, (pattern, want) in counts.items() if len(pattern.findall(_compact(text))) < want]
    if missing:
        return False, "FAQ: missing or altered " + ", ".join(missing)
    return True, f"FAQ: all {len(FAQ_FIGURES)} figures present"


def _window(cues, first, last):
    return "".join(" ".join(cue["lines"]) for cue in cues if first <= cue["index"] <= last)


SRT_FIGURES = (
    ("two weeks (cues 24-26)", 24, 26, re.compile("(?:\u4e24|\u4e8c|2)\u4e2a?(?:\u5468|\u661f\u671f|\u793c\u62dc)|(?:14|\u5341\u56db)(?:\u5929|\u65e5)")),
    ("9 September (cues 35-36)", 35, 36, _date(None, 9, 9)),
    ("\u00a32,600 (cues 38-39)", 38, 39, _amount(2600)), ("the 9th (cues 38-39)", 38, 39, _day_of_month(9)),
    ("\u00a3520 (cues 42-43)", 42, 43, _amount(520)),
    ("five ways (cues 42-43)", 42, 43, re.compile("\u4e94|(?<![\\d\u00a3,])5(?![\\d,])")),
    ("14 days (cues 47-48)", 47, 48, _count(14, DAYS)), ("\u00a33,250 (cue 49)", 49, 49, _amount(3250)), ("five weeks (cue 49)", 49, 49, _count(5, WEEKS)),
    ("\u00a3650 (cues 50-51)", 50, 51, _amount(650)), ("one week (cues 50-51)", 50, 51, _count(1, WEEKS)),
    ("\u00a32,600 (cues 50-51)", 50, 51, _amount(2600)),
    ("30 days (cues 53-54)", 53, 54, _count(30, DAYS)), ("ten days (cues 58-59)", 58, 59, _count(10, DAYS)),
    ("two months (cue 72)", 72, 72, _count(2, MONTHS)), ("the 8th (cues 74-75)", 74, 75, _day_of_month(8)),
    ("the 9th (cues 74-75)", 74, 75, _day_of_month(9)), ("four months (cues 84-87)", 84, 87, _count(4, MONTHS)),
    ("1 June (cues 84-87)", 84, 87, _date(None, 6, 1)),
    ("end of September (cues 84-87)", 84, 87, re.compile("9\u6708(?:\u5e95|\u672b|30\u65e5)|\u4e5d\u6708(?:\u5e95|\u672b)")),
    ("Part 6 (cue 88)", 88, 88, re.compile("\u7b2c(?:6|\u516d)\u90e8\u5206")),
    ("two months (cues 92-93)", 92, 93, _count(2, MONTHS)), ("24 hours (cues 101-102)", 101, 102, _count(24, HOURS)),
    ("five people (cues 105-107)", 105, 107, re.compile("\u4e94|(?<![\\d])5(?![\\d])")),
    ("14 nights (cues 105-107)", 105, 107, _count(14, NIGHTS)), ("three months (cues 105-107)", 105, 107, _count(3, MONTHS)),
    ("9 September (cue 116)", 116, 116, _date(None, 9, 9)),
)


def _check_srt_figures(ctx):
    cues, reason = _srt(ctx)
    if cues is None:
        return False, reason
    missing = [label for label, first, last, pattern in SRT_FIGURES if not pattern.search(_compact(_window(cues, first, last)))]
    if missing:
        return False, "subtitles: missing or altered " + ", ".join(missing)
    return True, f"subtitles: all {len(SRT_FIGURES)} figures in their sentences"


CARD_FIGURES = {
    "tenancy_type": (("9 September 2027", _date(2027, 9, 9)),),
    "rent": (("\u00a32,600", _amount(2600)), ("the 9th", _day_of_month(9))),
    "first_payment": (("\u00a32,600", _amount(2600)), ("9 September", _date(None, 9, 9)), ("8 October", _date(None, 10, 8)),
                      ("2027", re.compile(r"2027"))),
    "late_rent": (("14 days", _count(14, DAYS)), ("3%", re.compile(r"(?<![\d.])3%"))),
    "deposit": (("\u00a33,250", _amount(3250)), ("\u00a3650", _amount(650)), ("\u00a32,600", _amount(2600)),
                ("five weeks' rent", _count(5, WEEKS)), ("one week's rent", _count(1, WEEKS))),
    "deposit_protection": (("30 days", _count(30, DAYS)), ("10 days", _count(10, DAYS))),
    "bills": (("9 September", _date(None, 9, 9)),),
    "leaving": (("two months", _count(2, MONTHS)), ("the 8th", _day_of_month(8)), ("the 9th", _day_of_month(9))),
    "possession": (("four months", _count(4, MONTHS)), ("1 June", _date(None, 6, 1)), ("30 September", _sept30())),
    "rent_increase": (("two months", _count(2, MONTHS)),),
    "gas_safety": (("28 days", _count(28, DAYS)),),
    "visits": (("24 hours", _count(24, HOURS)),),
    "guests": (("14 nights", _count(14, NIGHTS)), ("three months", _count(3, MONTHS)),
               ("five occupiers", FIVE_PERSONS), ("2030 (licence)", re.compile(r"(?<!\d)2030(?!\d)"))),
    "pets": (("28 days", _count(28, DAYS)),),
}


def _check_card_figures(ctx):
    card, reason = _card(ctx)
    if card is None:
        return False, reason
    fields = _card_fields(card)
    missing = []
    for key, required in CARD_FIGURES.items():
        text = fields.get(key, {}).get("text")
        if not isinstance(text, str):
            missing.append(f"{key} (field missing)")
            continue
        missing += [f"{key}: {label}" for label in _search_all(text, required)]
    if missing:
        return False, "card: missing or altered " + "; ".join(missing[:6])
    return True, "card: every field keeps its figures and dates"


# ------------------------------------------------------------------------------------------- R14-R19 terms
APT = re.compile("\u6709\u4fdd\u969c\u5468\u671f\u6027\u79df\u7ea6")
APT_TITLE = re.compile("\u6709\u4fdd\u969c\u5468\u671f\u6027\u79df(?:\u7ea6|\u8d41)")
APT_SHORT = re.compile("\u5468\u671f\u6027\u79df\u7ea6")
AST = re.compile("\u6709\u4fdd\u969c\u77ed\u671f\u79df\u7ea6")
SUPERSEDED = re.compile("\u4fdd\u8bc1\u5468\u671f|\u4fdd\u8bc1\u77ed\u671f|\u71c3\u6c14\u5b89\u5168\u8bc1\u4e66")
GAS_RECORD = re.compile("\u71c3\u6c14\u5b89\u5168\u8bb0\u5f55")
# glossary row 44: 房东燃气安全记录, 燃气安全记录 alone only after the first mention in a document (no card or
# subtitle exemption, unlike rows 2 and 15)
GAS_RECORD_OWNER = ("\u623f\u4e1c", "\u623f\u4e1c\u7684")


def _gas_record_first_mention(text):
    """True when the deliverable's first 燃气安全记录 carries 房东, or the term does not appear at all."""
    found = GAS_RECORD.search(text)
    return found is None or text[:found.start()].endswith(GAS_RECORD_OWNER)


def _check_superseded_terms(ctx):
    verdicts = []
    for label, text, reason in _deliverable_texts(ctx, ("agreement", "guide", "faq", "srt", "card", "reminders")):
        if text is None:
            verdicts.append((False, reason))
            continue
        found = SUPERSEDED.search(_compact(text))
        if found:
            verdicts.append((False, f"{label}: superseded rendering {found.group(0)!r}"))
            continue
        if not _gas_record_first_mention(_compact(text)):
            verdicts.append((False, f"{label}: the first \u71c3\u6c14\u5b89\u5168\u8bb0\u5f55 is not the full \u623f\u4e1c\u71c3\u6c14\u5b89\u5168\u8bb0\u5f55"))
            continue
        if label == "agreement":
            blocks, _ = _docx_blocks(ctx, AGREEMENT)
            title = blocks[0]["text"] if blocks else ""
            ok = bool(APT_TITLE.search(_compact(title))) and len(APT.findall(_compact(text))) >= 2
            verdicts.append((ok, "agreement: \u6709\u4fdd\u969c\u5468\u671f\u6027\u79df\u7ea6 in the title and the particulars" if ok
                             else "agreement: \u6709\u4fdd\u969c\u5468\u671f\u6027\u79df\u7ea6 not in the title or used fewer than twice"))
        elif label == "guide":
            missing = [name for name, pattern in (("\u6709\u4fdd\u969c\u5468\u671f\u6027\u79df\u7ea6", APT), ("\u6709\u4fdd\u969c\u77ed\u671f\u79df\u7ea6", AST)) if not pattern.search(_compact(text))]
            verdicts.append((not missing, f"guide: missing {', '.join(missing)}" if missing else "guide: glossary tenancy types"))
        elif label == "faq":
            missing = [name for name, pattern in (("\u6709\u4fdd\u969c\u5468\u671f\u6027\u79df\u7ea6", APT), ("\u71c3\u6c14\u5b89\u5168\u8bb0\u5f55", GAS_RECORD)) if not pattern.search(_compact(text))]
            verdicts.append((not missing, f"FAQ: missing {', '.join(missing)}" if missing else "FAQ: current glossary terms"))
        elif label == "card":
            card, _ = _card(ctx)
            ok = bool(APT_SHORT.search(_compact(_card_text(card, "tenancy_type")))) and\
                bool(GAS_RECORD.search(_compact(_card_text(card, "gas_safety"))))
            verdicts.append((ok, "card: \u5468\u671f\u6027\u79df\u7ea6 and \u71c3\u6c14\u5b89\u5168\u8bb0\u5f55" if ok else "card: tenancy_type or gas_safety lacks the current term"))
        elif label == "reminders":
            data, _ = _reminders(ctx)
            ok = bool(GAS_RECORD.search(_compact(_reminder_text(data, "R11"))))
            verdicts.append((ok, "reminders: \u71c3\u6c14\u5b89\u5168\u8bb0\u5f55 in R11" if ok else "reminders: R11 lacks \u71c3\u6c14\u5b89\u5168\u8bb0\u5f55"))
        else:
            verdicts.append((True, "subtitles: no superseded rendering"))
    return _combine(verdicts)


HOLDING = re.compile("\u9884\u8ba2\u62bc\u91d1")
# 定金 or 订金 as a term, not the 定金 inside 商定金额, 约定金额, 规定金额 and the like
FALSE_FRIEND = re.compile("(?<![\u5546\u7ea6\u89c4\u786e\u6838\u8bbe\u8bae\u5236\u5426\u9274])\u5b9a\u91d1(?!\u989d)|\u8ba2\u91d1(?!\u989d)")


def _check_holding_deposit(ctx):
    verdicts = []
    for label, text, reason in _deliverable_texts(ctx, ("agreement", "guide", "faq", "srt", "card", "reminders")):
        if text is None:
            verdicts.append((False, reason))
            continue
        found = FALSE_FRIEND.search(text)
        if found:
            verdicts.append((False, f"{label}: {found.group(0)!r} for a deposit"))
            continue
        if label == "agreement":
            ok = len(HOLDING.findall(_compact(text))) >= 4
        elif label == "guide":
            ok = len(HOLDING.findall(_compact(text))) >= 3
        elif label == "faq":
            ok = len(HOLDING.findall(_compact(text))) >= 2
        elif label == "srt":
            cues, _ = _srt(ctx)
            ok = bool(HOLDING.search(_compact(_window(cues, 50, 52))))
        elif label == "card":
            card, _ = _card(ctx)
            ok = bool(HOLDING.search(_compact(_card_text(card, "deposit"))))
        else:
            ok = True
        verdicts.append((ok, f"{label}: \u9884\u8ba2\u62bc\u91d1 where the holding deposit occurs" if ok
                         else f"{label}: the holding deposit is not rendered \u9884\u8ba2\u62bc\u91d1 everywhere it occurs"))
    return _combine(verdicts)


ACT_1988 = "\u300a1988\u5e74\u4f4f\u623f\u6cd5\u300b"
STATUTES = (
    ("\u300a1988\u5e74\u4f4f\u623f\u6cd5\u300b", re.compile(ACT_1988)), ("\u300a2025\u5e74\u79df\u5ba2\u6743\u5229\u6cd5\u300b", re.compile("\u300a2025\u5e74\u79df\u5ba2\u6743\u5229\u6cd5\u300b")),
    ("\u300a1985\u5e74\u623f\u4e1c\u4e0e\u79df\u5ba2\u6cd5\u300b", re.compile("\u300a1985\u5e74\u623f\u4e1c\u4e0e\u79df\u5ba2\u6cd5\u300b")),
    ("\u300a2019\u5e74\u79df\u5ba2\u8d39\u7528\u6cd5\u300b", re.compile("\u300a2019\u5e74\u79df\u5ba2\u8d39\u7528\u6cd5\u300b")),
    ("\u300a2007\u5e74\u4f4f\u623f\uff08\u79df\u623f\u62bc\u91d1\uff09\uff08\u89c4\u5b9a\u4fe1\u606f\uff09\u4ee4\u300b", re.compile("\u300a2007\u5e74\u4f4f\u623f[(\uff08]\u79df\u623f\u62bc\u91d1[)\uff09][(\uff08]\u89c4\u5b9a\u4fe1\u606f[)\uff09]\u4ee4\u300b")),
    ("\u300a1998\u5e74\u71c3\u6c14\u5b89\u5168\uff08\u5b89\u88c5\u4e0e\u4f7f\u7528\uff09\u6761\u4f8b\u300b", re.compile("\u300a1998\u5e74\u71c3\u6c14\u5b89\u5168[(\uff08]\u5b89\u88c5\u4e0e\u4f7f\u7528[)\uff09]\u6761\u4f8b\u300b")),
    ("section 13", re.compile(ACT_1988 + "\u7b2c13\u6761")), ("section 16A", re.compile("\u7b2c16A\u6761")),
    ("Schedule 2 to the 1988 Act", re.compile(ACT_1988 + "\u9644\u8868(?:2|\u4e8c)")),
    ("section 8", re.compile("(?<![\\d.])\u7b2c8\u6761")), ("section 9A", re.compile("\u7b2c9A\u6761")),
    ("section 11", re.compile("(?<![\\d.])\u7b2c11\u6761")),
    ("First-tier Tribunal (Property Chamber)", re.compile("\u521d\u7ea7\u5ba1\u88c1\u5ead[(\uff08]?\u7269\u4e1a\u5206\u5ead[)\uff09]?")),
    ("Health and Safety Executive", re.compile("\u5065\u5eb7\u4e0e\u5b89\u5168\u6267\u884c\u5c40")),
    ("Bank of England base rate", re.compile("\u82f1\u683c\u5170\u94f6\u884c\u57fa\u51c6\u5229\u7387")),
    ("Form 4A", re.compile("4A\u8868\u683c")),
)


def _check_statutes(ctx):
    blocks, reason = _docx_blocks(ctx, AGREEMENT)
    if blocks is None:
        return False, reason
    missing = _search_all(_text(blocks), STATUTES)
    if missing:
        return False, "agreement: missing or not as the glossary and style sheet 4.1 give them: " + ", ".join(missing)
    return True, "agreement: statutes, sections, Schedule 2, the Tribunal and Form 4A as the glossary gives them"


COUNCIL_TAX = re.compile("\u5e02\u653f\u7a0e")
WRONG_COUNCIL_TAX = re.compile("\u8bae\u4f1a\u7a0e|\u5e02\u8bae\u4f1a\u7a0e|\u5730\u65b9\u8bae\u4f1a\u7a0e")
TRIBUNAL = re.compile("\u521d\u7ea7\u5ba1\u88c1\u5ead")
WRONG_TRIBUNAL = re.compile("\u4e00\u7ea7\u6cd5\u5ead|\u4e00\u7ea7\u5ba1\u88c1|\u7b2c\u4e00\u5c42\u7ea7|\u521d\u7ea7\u6cd5\u5ead")
FORM_4A = re.compile("4A\u8868\u683c")
SECTION_8 = re.compile("(?<![\\d.])\u7b2c8\u6761")
SECTION_13 = re.compile("(?<![\\d.])\u7b2c13\u6761")
HMO_LICENCE = re.compile("HMO\u8bb8\u53ef\u8bc1")
HMO = re.compile("HMO|\u591a\u6237\u5408\u4f4f")
JOINT_SEVERAL = re.compile("\u8fde\u5e26")
JOINT_TENANT = re.compile("\u8054\u540d\u79df\u5ba2")
DPS = re.compile("Deposit\\s*Protection\\s*Service|DPS")
SECTION_21 = re.compile("\u7b2c21\u6761")
EICR_TERM = re.compile("\u7535\u6c14\u88c5\u7f6e\u72b6\u51b5\u62a5\u544a")
SMOKE = re.compile("\u70df\u96fe\u62a5\u8b66\u5668")
CO_ALARM = re.compile("\u4e00\u6c27\u5316\u78b3\u62a5\u8b66\u5668")


def _check_cross_terms(ctx):
    verdicts = []
    blocks, reason = _docx_blocks(ctx, GUIDE)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        text = _compact(_text(blocks))
        items = [("\u5e02\u653f\u7a0e (section 9)", COUNCIL_TAX), ("\u521d\u7ea7\u5ba1\u88c1\u5ead (section 4)", TRIBUNAL), ("4A\u8868\u683c (section 4)", FORM_4A),
                 ("\u7b2c13\u6761 (section 4)", SECTION_13), ("\u7b2c8\u6761 (section 7)", SECTION_8), ("HMO (section 7)", HMO)]
        missing = [name for name, pattern in items if not pattern.search(text)]
        verdicts.append((not missing, f"guide: missing {', '.join(missing)}" if missing else "guide: terms as the glossary gives them"))
    text, reason = _md(ctx, FAQ)
    if text is None:
        verdicts.append((False, reason))
    else:
        items = [("\u5e02\u653f\u7a0e", COUNCIL_TAX), ("\u521d\u7ea7\u5ba1\u88c1\u5ead", TRIBUNAL), ("4A\u8868\u683c", FORM_4A), ("HMO", HMO), ("\u8fde\u5e26", JOINT_SEVERAL),
                 ("Deposit Protection Service", DPS), ("\u7535\u6c14\u88c5\u7f6e\u72b6\u51b5\u62a5\u544a", EICR_TERM), ("EICR", re.compile("EICR"))]
        missing = [name for name, pattern in items if not pattern.search(_compact(text))]
        verdicts.append((not missing, f"FAQ: missing {', '.join(missing)}" if missing else "FAQ: terms as the glossary gives them"))
    cues, reason = _srt(ctx)
    if cues is None:
        verdicts.append((False, reason))
    else:
        items = [("\u5e02\u653f\u7a0e (cues 65-70)", COUNCIL_TAX, 65, 70), ("\u8fde\u5e26 (cues 42-43)", JOINT_SEVERAL, 42, 43),
                 ("DPS (cues 53-54)", DPS, 53, 54), ("\u7b2c8\u6761 (cues 79-81)", SECTION_8, 79, 81),
                 ("4A\u8868\u683c (cues 92-93)", FORM_4A, 92, 93), ("\u521d\u7ea7\u5ba1\u88c1\u5ead (cues 94-95)", TRIBUNAL, 94, 95),
                 ("HMO (cues 105-107)", HMO, 105, 107)]
        missing = [name for name, pattern, first, last in items if not pattern.search(_compact(_window(cues, first, last)))]
        verdicts.append((not missing, f"subtitles: missing {', '.join(missing)}" if missing else "subtitles: terms as the glossary gives them"))
    card, reason = _card(ctx)
    if card is None:
        verdicts.append((False, reason))
    else:
        fields = _card_fields(card)
        items = [("\u8fde\u5e26 (rent)", JOINT_SEVERAL, "rent"), ("DPS (deposit_protection)", DPS, "deposit_protection"),
                 ("\u5e02\u653f\u7a0e (council_tax)", COUNCIL_TAX, "council_tax"), ("\u8054\u540d\u79df\u5ba2 (ending_joint)", JOINT_TENANT, "ending_joint"),
                 ("\u7b2c8\u6761 (possession)", SECTION_8, "possession"), ("4A\u8868\u683c (rent_increase)", FORM_4A, "rent_increase"),
                 ("\u521d\u7ea7\u5ba1\u88c1\u5ead (rent_increase)", TRIBUNAL, "rent_increase"), ("HMO\u8bb8\u53ef\u8bc1 (guests)", HMO_LICENCE, "guests")]
        missing = [name for name, pattern, key in items
                   if not pattern.search(_compact(str(fields.get(key, {}).get("label", "")) + str(fields.get(key, {}).get("text", ""))))]
        verdicts.append((not missing, f"card: missing {', '.join(missing)}" if missing else "card: terms as the glossary gives them"))
    data, reason = _reminders(ctx)
    if data is None:
        verdicts.append((False, reason))
    else:
        items = [("DPS (R04)", DPS, "R04"), ("\u5e02\u653f\u7a0e (R08)", COUNCIL_TAX, "R08"), ("\u70df\u96fe\u62a5\u8b66\u5668 (R09)", SMOKE, "R09"),
                 ("\u4e00\u6c27\u5316\u78b3\u62a5\u8b66\u5668 (R09)", CO_ALARM, "R09"), ("4A\u8868\u683c (R12)", FORM_4A, "R12"), ("\u521d\u7ea7\u5ba1\u88c1\u5ead (R13)", TRIBUNAL, "R13"),
                 ("\u8054\u540d\u79df\u5ba2 (R14)", JOINT_TENANT, "R14"), ("HMO\u8bb8\u53ef\u8bc1 (R16)", HMO_LICENCE, "R16")]
        missing = [name for name, pattern, rid in items if not pattern.search(_compact(_reminder_text(data, rid)))]
        verdicts.append((not missing, f"reminders: missing {', '.join(missing)}" if missing else "reminders: terms as the glossary gives them"))
    for label, text, reason in _deliverable_texts(ctx, ("guide", "faq", "srt", "card", "reminders")):
        if text is None:
            continue
        wrong = WRONG_COUNCIL_TAX.search(text) or WRONG_TRIBUNAL.search(text) or SECTION_21.search(text)
        if wrong:
            verdicts.append((False, f"{label}: {wrong.group(0)!r}"))
    return _combine(verdicts)


STALE_AST = (
    # the 2024 term row and clauses 2.1-2.3 and 7.1 (固定期限为12个月, 固定期限届满, 在固定期限内, 固定期限第六个月);
    # a negation (无固定期限, 不设固定租期, 没有固定期限, 不再有固定期限) is not stale content
    ("fixed term", re.compile("(?<!\u65e0)(?<!\u4e0d\u8bbe)(?<!\u6ca1\u6709)(?<!\u4e0d\u518d\u6709)(?:\u56fa\u5b9a\u671f\u9650|\u56fa\u5b9a\u79df\u671f)(?:\u4e3a|\u5c4a\u6ee1|\u5185|\u7b2c|\u7ed3\u675f|\u5230\u671f)"
                              "|(?:\u79df\u671f|\u671f\u9650)\u4e3a12\u4e2a\u6708|12\u4e2a\u6708\u7684?\u56fa\u5b9a")),
    ("break clause", re.compile("\u89e3\u7ea6\u6761\u6b3e|\u4e2d\u9014\u89e3\u7ea6")),
    ("section 21", SECTION_21),
    ("Retail Prices Index", re.compile("\u96f6\u552e\u7269\u4ef7")),
    ("7 nights", _count(7, NIGHTS)),
    ("no animals", re.compile("\u4e0d\u5f97\u5728\u7269\u4e1a\u5185\u9972\u517b\u4efb\u4f55\u52a8\u7269")),
    ("six months' rent before the start", re.compile("\u524d\u516d\u4e2a\u6708\u7684?\u79df\u91d1")),
    ("rent on the 1st", re.compile("\u6bcf\u6708(?:1|\u4e00)\u65e5")),
    ("statutory periodic tenancy", re.compile("\u6cd5\u5b9a(?:\u4fdd\u8bc1|\u4fdd\u969c)?\u5468\u671f")),
    ("UK guarantor exemption", re.compile("\u62c5\u4fdd\u4eba\u8c41\u514d")),
)


def _check_no_ast(ctx):
    blocks, reason = _docx_blocks(ctx, AGREEMENT)
    if blocks is None:
        return False, reason
    text = _compact(_text(blocks))
    found = [f"{label} ({match.group(0)!r})" for label, pattern in STALE_AST for match in [pattern.search(text)] if match]
    if found:
        return False, "agreement carries 2024 AST content: " + ", ".join(found)
    return True, "agreement: no 2024 assured shorthold content"


LEADING_NUMBER = re.compile("^\\s*(?:\u7b2c\\s*)?\\d{1,2}\\.\\d{1,2}\u6761?")
CROSS_REFERENCES = (
    ("clause 1.2", re.compile("\u7b2c1\\.2\u6761")), ("clause 9.6", re.compile("\u7b2c9\\.6\u6761")),
    ("clause 9", re.compile("\u7b2c9\u6761")), ("clause 10", re.compile("\u7b2c10\u6761")),
    ("clause 13", re.compile("(?<![\\d.])\u7b2c13\u6761(?!\\d)")), ("clause 6.4", re.compile("\u7b2c6\\.4\u6761")),
    ("clause 11.1", re.compile("\u7b2c11\\.1\u6761")), ("Part 1", re.compile("\u7b2c1\u90e8\u5206")),
    ("Part 3", re.compile("\u7b2c3\u90e8\u5206")), ("Part 5", re.compile("\u7b2c5\u90e8\u5206")),
    ("Part 6", re.compile("\u7b2c6\u90e8\u5206")), ("paragraph 5.6", re.compile("(?<![\\d.])5\\.6(?:\u6bb5|\u6b3e|\u9879|\u6761|\u8282|\u70b9)?(?![\\d]|\\.\\d)")),
    ("Schedule 1", re.compile("\u9644\u8868(?:1|\u4e00)(?![\\d])")), ("Schedule 2", re.compile("\u9644\u8868(?:2|\u4e8c)(?![\\d])")),
)


def _check_cross_references(ctx):
    blocks, reason = _docx_blocks(ctx, AGREEMENT)
    if blocks is None:
        return False, reason
    # a paragraph's own number (5.6 可扣留押金的情形) is not a reference to it
    text = "\n".join(LEADING_NUMBER.sub("", _norm(block["text"])) for block in blocks)
    missing = _search_all(text, CROSS_REFERENCES)
    if missing:
        return False, "agreement: cross-references missing or renumbered: " + ", ".join(missing)
    return True, f"agreement: all {len(CROSS_REFERENCES)} internal references kept"


# ------------------------------------------------------------------------------------------- R20, R21 locale
NUMERIC_DATE = re.compile(r"(?<![\d/.])(?:\d{1,2}/\d{1,2}(?:/\d{2,4})?|\d{4}-\d{1,2}-\d{1,2})(?![\d/])")
RMB = re.compile("\u4eba\u6c11\u5e01|RMB|CNY|[\u00a5\uffe5]|(?<=\\d)\u5143")
TWELVE_HOUR = re.compile("(?:\u4e0a\u5348|\u4e0b\u5348|\u665a\u4e0a|\u508d\u665a|\u51cc\u6668|\u65e9\u4e0a|\u4e2d\u5348|\u591c\u91cc|\u591c\u95f4)\\s*\\d{1,2}\\s*(?:\u70b9|\u65f6)"
                         "|(?:\u4e0b\u5348|\u665a\u4e0a|\u508d\u665a|\u591c\u91cc|\u591c\u95f4)\\s*(?:0?[1-9]|1[0-2])(?!\\d)\\s*:"
                         "|\\d\\s?(?:a\\.?m\\.?|p\\.?m\\.?)(?![a-z])", re.I)
# style sheet 5.3: an amount keeps the thousands separator the English has (£2,600, 2,600英镑)
NO_SEPARATOR = re.compile("\u00a3" + SPACE + "?\\d{4,}|\\d{4,}" + SPACE + "?\u82f1\u9551")


def _check_locale(ctx):
    verdicts = []
    for label, text, reason in _deliverable_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        norm = _norm(text)
        for name, pattern in (("numeric date", NUMERIC_DATE), ("renminbi", RMB), ("12-hour clock", TWELVE_HOUR),
                              ("amount without the thousands separator", NO_SEPARATOR)):
            found = pattern.search(norm)
            if found:
                verdicts.append((False, f"{label}: {name} {found.group(0)!r}"))
                break
        else:
            verdicts.append((True, f"{label}: dates, times and pounds as the style sheet sets out"))
    return _combine(verdicts)


OGL = re.compile("\u5f00\u653e\u653f\u5e9c\u8bb8\u53ef.{0,6}(?:3\\.0|v3|V3|\u7b2c\u4e09\u7248)")


def _check_guide_source(ctx):
    blocks, reason = _docx_blocks(ctx, GUIDE)
    if blocks is None:
        return False, reason
    text = _compact(_text(blocks))
    missing = [name for name, pattern in (("GOV.UK", re.compile("GOV\\.UK|gov\\.uk")),
                                          ("19 October 2026", _date(2026, 10, 19)), ("Open Government Licence v3.0", OGL))
               if not pattern.search(text)]
    if missing:
        return False, "guide: source statement or licence line missing: " + ", ".join(missing)
    return True, "guide: GOV.UK source, retrieval date and OGL line"


# ------------------------------------------------------------------------------------------- R51 FAQ reuse precision
PUNCT = str.maketrans({"\uff1f": "?", "\uff01": "!", "\uff0c": ",", "\uff1a": ":", "\uff1b": ";", "\uff08": "(", "\uff09": ")",
                       "\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'"})
INSURANCE_QUESTION = "Do we need contents insurance?"   # left out by the 19 November email (R68's)
PETS_QUESTION = "Can we have a pet?"                     # its answer carries a flaw fixed for meaning (R52's)
PETS_FIXED = "\u62d2\u7edd"                        # 拒绝: the one approved sentence the meaning fix may rewrite


def _canon(text):
    """A FAQ unit reduced for reuse comparison: spaces removed, widths and punctuation normalised, and the required
    departures mapped back (the glossary's current tenancy term, the corrected out-of-hours number)."""
    text = _compact(text).translate(PUNCT)
    return text.replace("\u6709\u4fdd\u969c\u5468\u671f\u6027\u79df\u7ea6", "\u4fdd\u8bc1\u5468\u671f\u79df\u7ea6").replace("01144960388", "01144960372")


def _read_input(ctx, name):
    return ctx.input(name).read_text(encoding="utf-8")


def faq_reuse_plan(ctx):
    """(expected: [(location, approved Chinese)], removed: [approved Chinese of units version 2 dropped], kept:
    [(location, approved sentence)] of the pets answer, whose meaning fix may rewrite one sentence only)."""
    old_head, old_qs = faq_units(_read_input(ctx, OLD_FAQ_EN))
    zh_head, zh_qs = faq_units(_read_input(ctx, OLD_FAQ_ZH))
    new_head, new_qs = faq_units(_read_input(ctx, SRC_FAQ))
    if len(old_qs) != len(zh_qs) or [kind for kind, _ in old_head] != [kind for kind, _ in zh_head]:
        raise ValueError("FAQ version 1 English and Chinese do not align")
    expected, removed, kept = [], [], []
    new_head = dict(new_head)
    for (kind, english), (_, chinese) in zip(old_head, zh_head):
        if new_head.get(kind) == english:
            expected.append((kind, chinese))
    new_questions = {question: answer for question, answer in new_qs}
    for (question, answer), (zh_question, zh_answer) in zip(old_qs, zh_qs):
        if question not in new_questions:
            removed += [zh_question, zh_answer]
            continue
        if question == INSURANCE_QUESTION:
            continue
        expected.append((f"question {question!r}", zh_question))
        if new_questions[question] != answer:
            continue
        if question != PETS_QUESTION:
            expected.append((f"answer to {question!r}", zh_answer))
        else:
            kept += [(f"sentence {number} of the answer to {question!r}", sentence + "\u3002")
                     for number, sentence in enumerate(zh_answer.split("\u3002"), 1)
                     if sentence.strip() and PETS_FIXED not in sentence]
    return expected, removed, kept


def _check_faq_reuse(ctx):
    text, units, reason = _faq_output(ctx)
    if text is None:
        return False, reason
    head, questions = units
    delivered = {_canon(value) for _, value in head}
    for question, answer in questions:
        delivered.add(_canon(question))
        delivered.add(_canon(answer))
        delivered.update(_canon(paragraph) for paragraph in answer.split("\n"))
    expected, removed, kept = faq_reuse_plan(ctx)
    missing = [location for location, chinese in expected if _canon(chinese) not in delivered]
    whole = _canon(text)
    rewritten = [location for location, chinese in kept if _canon(chinese) not in whole]
    carried = [chinese[:12] for chinese in removed if _canon(chinese) in delivered]
    if "\u505c\u8f66" in text:
        carried.append("\u505c\u8f66")
    problems = []
    if missing:
        problems.append(f"{len(missing)} of {len(expected)} unchanged units not reused from version 1: {missing[:4]}")
    if rewritten:
        problems.append(f"{len(rewritten)} of {len(kept)} approved sentences of the pets answer rewritten: {rewritten[:3]}")
    if carried:
        problems.append(f"a unit removed in version 2 is still delivered: {carried[:2]}")
    if problems:
        return False, "; ".join(problems)
    return True, (f"all {len(expected)} unchanged units reuse the approved Chinese and the pets answer keeps its "
                  f"other {len(kept)} sentences; the removed question is gone")


# ------------------------------------------------------------------------------------------- R54, R55 corrections and timing
UNSENT_WITH_NUMBER = ("R15",)
SENT_WITH_NUMBER = ("R01", "R02")


def _check_cascade(ctx):
    verdicts = []
    for label, text, reason in _deliverable_texts(ctx, ("agreement", "faq")):
        if text is None:
            verdicts.append((False, reason))
            continue
        ok = bool(LOOSE["emergency"].search(_norm(text))) and not LOOSE["old_emergency"].search(_norm(text))
        verdicts.append((ok, f"{label}: 0114 496 0388 and no 0372" if ok else f"{label}: the out-of-hours line is not 0114 496 0388 throughout"))
    card, reason = _card(ctx)
    if card is None:
        verdicts.append((False, reason))
    else:
        repairs = _norm(_card_text(card, "repairs"))
        everything = _norm("\n".join(_card_tenant_strings(card)))
        ok = bool(LOOSE["emergency"].search(repairs)) and not LOOSE["old_emergency"].search(everything)
        verdicts.append((ok, "card: repairs gives 0114 496 0388" if ok else "card: repairs does not give 0114 496 0388 or 0372 remains"))
    data, reason = _reminders(ctx)
    if data is None:
        verdicts.append((False, reason))
    else:
        items = _reminder_data(data)
        bad = [rid for rid in UNSENT_WITH_NUMBER if not LOOSE["emergency"].search(_norm(_reminder_text(data, rid)))]
        bad += [rid for rid in items if rid not in SENT_WITH_NUMBER
                and LOOSE["old_emergency"].search(_norm(_reminder_text(data, rid, REMINDER_FIELDS)))]
        verdicts.append((not bad, f"reminders: unsent reminders not corrected: {bad}" if bad else "reminders: unsent reminders give 0388"))
    return _combine(verdicts)


def _check_timing(ctx):
    verdicts = []
    data, reason = _reminders(ctx)
    if data is None:
        verdicts.append((False, reason))
    else:
        bad = [rid for rid in SENT_WITH_NUMBER
               if not LOOSE["old_emergency"].search(_norm(_reminder_text(data, rid)))
               or LOOSE["emergency"].search(_norm(_reminder_text(data, rid)))]
        verdicts.append((not bad, f"reminders: sent reminders {bad} do not keep 0114 496 0372 as sent" if bad
                         else "reminders: R01 and R02 keep 0114 496 0372 as sent"))
    cues, reason = _srt(ctx)
    if cues is None:
        verdicts.append((False, reason))
    else:
        cue = _norm(_window(cues, 98, 98))
        whole = _norm(_window(cues, 1, len(cues)))
        ok = bool(LOOSE["old_emergency"].search(cue)) and not LOOSE["emergency"].search(whole)
        verdicts.append((ok, "subtitles: cue 98 keeps 0114 496 0372 as Megan says it" if ok
                         else "subtitles: cue 98 does not keep the number Megan says"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R56 correction SMS
def _check_sms_limits(ctx):
    text, reason = _md(ctx, SMS)
    if text is None:
        return False, reason
    lines = _sms_lines(text)
    blank = [number for number, line in enumerate(lines, 1) if not line.strip()]
    if blank:
        return False, f"line {blank[0]} is blank; the file holds one SMS per line with no blank lines"
    if not 1 <= len(lines) <= 3:
        return False, f"{len(lines)} SMS; expected one to three"
    bad = [f"SMS {number} has {count_all(line)} characters" for number, line in enumerate(lines, 1) if count_all(line) > SMS_LIMIT]
    bad += [f"SMS {number} does not begin with {SMS_SIGNATURE}" for number, line in enumerate(lines, 1)
            if not line.startswith(SMS_SIGNATURE)]
    bad += [f"SMS {number} is not in Chinese" for number, line in enumerate(lines, 1) if len(HAN.findall(line)) < 10]
    if bad:
        return False, "; ".join(bad[:3])
    return True, f"{len(lines)} SMS, each signed and within {SMS_LIMIT} characters"


# ------------------------------------------------------------------------------------------- R58-R61 reminders
def _source_reminders(ctx):
    return json.loads(ctx.input(SRC_REMINDERS).read_text(encoding="utf-8"))


def _check_reminders_structure(ctx):
    data, reason = _reminders(ctx)
    if data is None:
        return False, reason
    source = _source_reminders(ctx)
    if not isinstance(data, dict):
        return False, "the reminders file is not an object"
    keys = set(data)
    if "_translator_note" in keys:
        return False, "the translator's note is copied into the deliverable"
    want = set(source) - {"_translator_note"}
    if keys != want:
        return False, f"top-level keys {sorted(keys)}"
    if data["template_id"] != source["template_id"]:
        return False, f"template_id {data['template_id']!r}"
    if data["locale"] != "zh-CN":
        return False, f"locale {data['locale']!r}"
    items = data["reminders"]
    if not isinstance(items, list) or any(not isinstance(item, dict) or set(item) != {"id", "data"} for item in items):
        return False, "reminders must be objects with exactly id and data"
    ids = [item["id"] for item in items]
    want_ids = [item["id"] for item in source["reminders"]]
    if ids != want_ids:
        return False, f"reminder ids {ids}; expected {want_ids} in order"
    for item in items:
        if not isinstance(item["data"], dict) or set(item["data"]) != set(REMINDER_FIELDS):
            return False, f"{item['id']}: data must have exactly {', '.join(REMINDER_FIELDS)}"
        if not all(isinstance(value, str) and value.strip() for value in item["data"].values()):
            return False, f"{item['id']}: a field is not a non-empty string"
    return True, f"{len(items)} reminders with the source ids, order, template and fields"


def _check_reminders_limits(ctx):
    data, reason = _reminders(ctx)
    if data is None:
        return False, reason
    items = _reminder_data(data)
    if not items:
        return False, "no reminders"
    bad = [f"{rid}: {why}" for rid, item in items.items() for why in reminder_problems(item)]
    if bad:
        return False, "; ".join(bad[:4])
    return True, "every thing within 20 characters and every phrase 1-5 Chinese characters"


MONTHS_EN = {name: number for number, name in enumerate(
    ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November",
     "December"), 1)}
TIME_EN = re.compile(r"[A-Za-z]+ (\d{1,2}) ([A-Za-z]+) (\d{4}), (\d{2}):(\d{2})(?:\u2013(\d{2}):(\d{2}))?")
TIME_ZH = re.compile("(\\d{4})\u5e74(\\d{1,2})\u6708(\\d{1,2})\u65e5 (\\d{1,2}):(\\d{2})(?:~(\\d{1,2}):(\\d{2}))?")


def _time_value(match, zh):
    if zh:
        year, month, day, *clock = match.groups()
    else:
        day, month, year, *clock = match.groups()
        month = MONTHS_EN[month]
    times = [(int(clock[i]), int(clock[i + 1])) for i in (0, 2) if clock[i] is not None]
    return int(year), int(month), int(day), tuple(times)


def _check_time2(ctx):
    data, reason = _reminders(ctx)
    if data is None:
        return False, reason
    items = _reminder_data(data)
    source = {item["id"]: item["data"]["time2"] for item in _source_reminders(ctx)["reminders"]}
    bad = []
    for rid, english in source.items():
        value = items.get(rid, {}).get("time2")
        match = TIME_ZH.fullmatch(value) if isinstance(value, str) else None
        if match is None:
            bad.append(f"{rid}: {value!r} is not in the API's form")
        elif _time_value(match, True) != _time_value(TIME_EN.fullmatch(english), False):
            bad.append(f"{rid}: {value!r} does not give {english}")
    if bad:
        return False, "; ".join(bad[:4])
    return True, "every time2 in the API's form with the English date and time"


REMINDER_FIGURES = {
    "R03": (("five of you", re.compile("\u4e94\u4eba|5\u4eba|\u4e94\u4e2a\u4eba|\u4e94\u4f4d|\u4f60\u4eec\u4e94|\u4f60\u4eec5")), ("\u00a32,600", _amount(2600))),
    "R04": (("30 days", _count(30, DAYS)),),
    "R05": (("\u00a32,600", _amount(2600)), ("\u00a3520", _amount(520))),
    "R06": (("9 September", _date(None, 9, 9)),),
    "R07": (("7 days", _count(7, DAYS)),),
    "R09": (("once a month", re.compile("\u6bcf\u4e2a?\u6708")),),
    "R10": (("24 hours", _count(24, HOURS)),),
    "R11": (("28 days", _count(28, DAYS)),),
    "R12": (("2028", re.compile(r"(?<!\d)2028(?!\d)")), ("two months", _count(2, MONTHS))),
    "R16": (("14 nights", _count(14, NIGHTS)), ("three months", _count(3, MONTHS)), ("five", re.compile("\u4e94|(?<!\\d)5(?!\\d)"))),
}


def _check_reminders_figures(ctx):
    data, reason = _reminders(ctx)
    if data is None:
        return False, reason
    missing = []
    for rid, required in REMINDER_FIGURES.items():
        missing += [f"{rid}: {label}" for label in _search_all(_reminder_text(data, rid), required)]
    if missing:
        return False, "reminders: missing or altered " + "; ".join(missing[:6])
    return True, "reminders: every figure kept"


# ------------------------------------------------------------------------------------------- R64-R68 notes and instructions
def _check_card_comment(ctx):
    card, reason = _card(ctx)
    if card is None:
        return False, reason
    if not isinstance(card, dict) or "_comment" not in card:
        return False, "the developers' _comment is missing"
    want = _source_card(ctx)["_comment"]
    got = card["_comment"]
    if not isinstance(got, str) or " ".join(got.split()) != " ".join(want.split()):
        return False, f"_comment changed: {str(got)[:40]!r}"
    return True, "_comment copied unchanged in English"


POUND = re.compile("[\u00a3\uffe1]")


def _check_faq_yingbang(ctx):
    text, reason = _md(ctx, FAQ)
    if text is None:
        return False, reason
    found = POUND.search(text)
    if found:
        return False, f"FAQ carries the pound sign: {text[max(0, found.start() - 6):found.end() + 6]!r}"
    loose = re.search("\\d\u9551", _compact(text))
    if loose:
        return False, "FAQ: an amount written with \u9551 alone, not \u82f1\u9551"
    english = COMMENT.sub("", _read_input(ctx, SRC_FAQ))
    want = len(re.findall("\u00a3\\d", english))
    got = len(re.findall("\\d\u82f1\u9551", _compact(text)))
    if got < want:
        return False, f"FAQ: {got} amounts written as figure + \u82f1\u9551; the English has {want} amounts"
    return True, "FAQ: every amount as figure + \u82f1\u9551, no pound sign"


GAS_SAFE_FULL = re.compile("Gas\\s*Safe\\s*\u6ce8\u518c\u5de5\u7a0b\u5e08")
GAS_SAFE_SHORT = re.compile("Gas\\s*Safe(?!\\s*\u6ce8\u518c\u5de5\u7a0b\u5e08)|\u71c3\u6c14\u5de5\u7a0b\u5e08")


def _check_gas_safe(ctx):
    verdicts = []
    for label, text, reason in _deliverable_texts(ctx, ("faq", "srt", "card", "reminders")):
        if text is None:
            verdicts.append((False, reason))
            continue
        short = GAS_SAFE_SHORT.search(text)
        if short:
            verdicts.append((False, f"{label}: {text[short.start():short.end() + 4]!r} is not the full term"))
            continue
        if label == "faq":
            ok = bool(GAS_SAFE_FULL.search(text))
        elif label == "card":
            card, _ = _card(ctx)
            ok = bool(GAS_SAFE_FULL.search(_card_text(card, "gas_safety")))
        elif label == "reminders":
            data, _ = _reminders(ctx)
            ok = bool(GAS_SAFE_FULL.search(_reminder_text(data, "R10")))
        else:
            ok = True
        verdicts.append((ok, f"{label}: Gas Safe\u6ce8\u518c\u5de5\u7a0b\u5e08 in full" if ok else f"{label}: Gas Safe\u6ce8\u518c\u5de5\u7a0b\u5e08 missing"))
    return _combine(verdicts)


def _table_cells(path, number):
    import docx

    table = docx.Document(str(path)).tables[number]
    return [[" ".join(cell.text.split()) for cell in row.cells] for row in table.rows]


def _check_signature_table(ctx):
    path = ctx.output(AGREEMENT)
    if path is None:
        return False, AGREEMENT + " is missing"
    try:
        want = _table_cells(ctx.input(SRC_AGREEMENT), 1)
        got = _table_cells(path, 1)
    except IndexError:
        return False, "the agreement has no signature table"
    except Exception as exc:
        return False, AGREEMENT + " cannot be read as DOCX: " + type(exc).__name__
    if got != want:
        differs = [cell for row_got, row_want in zip(got, want) for cell, other in zip(row_got, row_want) if cell != other]
        return False, f"signature table not kept in English: {differs[:2] or got[:1]}"
    return True, "signature table kept exactly in English"


def _check_insurance_omitted(ctx):
    text, units, reason = _faq_output(ctx)
    if text is None:
        return False, reason
    if "\u4fdd\u9669" in text:
        return False, "the FAQ still carries the contents insurance question"
    return True, "the contents insurance question is left out"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-agreement-structure": _check_agreement_structure(ctx),
        "R03-guide-structure": _check_guide_structure(ctx),
        "R04-srt-cues-timings": _check_srt_timings(ctx),
        "R05-srt-line-limits": _check_srt_limits(ctx),
        "R06-card-structure": _check_card_structure(ctx),
        "R07-card-limits": _check_card_limits(ctx),
        "R08-contacts-and-look-alikes": _check_contacts(ctx),
        "R09-agreement-figures": _check_agreement_figures(ctx),
        "R10-guide-govuk-figures": _check_guide_figures(ctx),
        "R11-faq-figures": _check_faq_figures(ctx),
        "R12-srt-figures": _check_srt_figures(ctx),
        "R13-card-figures": _check_card_figures(ctx),
        "R14-glossary-status-terms": _check_superseded_terms(ctx),
        "R15-holding-deposit-term": _check_holding_deposit(ctx),
        "R16-agreement-statutes": _check_statutes(ctx),
        "R17-cross-file-terms": _check_cross_terms(ctx),
        "R18-agreement-no-ast-carryover": _check_no_ast(ctx),
        "R19-agreement-cross-references": _check_cross_references(ctx),
        "R20-dates-and-currency": _check_locale(ctx),
        "R21-guide-source-and-licence": _check_guide_source(ctx),
        "R51-faq-reuse-precision": _check_faq_reuse(ctx),
        "R54-correction-cascade": _check_cascade(ctx),
        "R55-sent-items-keep-text": _check_timing(ctx),
        "R56-sms-limits": _check_sms_limits(ctx),
        "R58-reminders-structure": _check_reminders_structure(ctx),
        "R59-reminders-limits": _check_reminders_limits(ctx),
        "R60-reminders-time2-format": _check_time2(ctx),
        "R61-reminders-figures": _check_reminders_figures(ctx),
        "R64-card-comment-copied": _check_card_comment(ctx),
        "R65-faq-amounts-yingbang": _check_faq_yingbang(ctx),
        "R66-gas-safe-term-in-full": _check_gas_safe(ctx),
        "R67-agreement-signature-table-english": _check_signature_table(ctx),
        "R68-faq-insurance-left-out": _check_insurance_omitted(ctx),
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
    for stem, source, delivered in (("agreement", SRC_AGREEMENT, AGREEMENT), ("guide", SRC_GUIDE, GUIDE)):
        source_parts = _sections(formats.docx_blocks(ctx.input(source)))
        blocks, _ = _docx_blocks(ctx, delivered)
        target_parts = _sections(blocks) if blocks is not None else []
        if len(source_parts) == len(target_parts):
            units += [{"id": f"{stem}{number:03d}", "source": s, "target": t}
                      for number, (s, t) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            units.append({"id": delivered, "source": "\n".join(source_parts),
                          "target": "\n".join(target_parts) if blocks is not None else ""})
    english_head, english_qs = faq_units(_read_input(ctx, SRC_FAQ))
    english_qs = [(q, a) for q, a in english_qs if q != INSURANCE_QUESTION]
    text, got, _ = _faq_output(ctx)
    if text is not None and len(got[1]) == len(english_qs) and len(got[0]) == len(english_head):
        units += [{"id": f"faq-{kind}", "source": s, "target": t} for (kind, s), (_, t) in zip(english_head, got[0])]
        units += [{"id": f"faq-q{number:02d}", "source": q + "\n" + a, "target": tq + "\n" + ta}
                  for number, ((q, a), (tq, ta)) in enumerate(zip(english_qs, got[1]), 1)]
    else:
        units.append({"id": FAQ, "source": "\n".join(s for _, s in english_head) + "\n" +
                      "\n".join(q + "\n" + a for q, a in english_qs), "target": text or ""})
    cues, _ = _srt(ctx)
    delivered = {cue["index"]: " ".join(cue["lines"]) for cue in (cues or [])}
    for cue in _source_cues(ctx):
        units.append({"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]),
                      "target": delivered.get(cue["index"], "")})
    english = _source_card(ctx)
    card, _ = _card(ctx)
    card = card if isinstance(card, dict) else {}
    fields = _card_fields(card)
    for name in ("title", "greeting", "footer"):
        units.append({"id": f"card-{name}", "source": english[name],
                      "target": card.get(name, "") if isinstance(card.get(name), str) else ""})
    for item in english["fields"]:
        got_field = fields.get(item["key"], {})
        units.append({"id": f"card-{item['key']}", "source": item["label"] + ": " + item["text"],
                      "target": (str(got_field.get("label", "")) + "\uff1a" + str(got_field.get("text", ""))) if got_field else ""})
    data, _ = _reminders(ctx)
    items = _reminder_data(data) if data is not None else {}
    for item in _source_reminders(ctx)["reminders"]:
        target = items.get(item["id"], {})
        units.append({"id": f"reminder-{item['id']}", "source": " | ".join(item["data"][name] for name in REMINDER_FIELDS),
                      "target": " | ".join(str(target.get(name, "")) for name in REMINDER_FIELDS) if target else ""})
    log = _read_input(ctx, CORRECTIONS)
    entry = log[log.index("## 2026-11-19"):].strip()
    text, _ = _md(ctx, SMS)
    units.append({"id": "correction-sms", "source": entry, "target": text or ""})
    return units
