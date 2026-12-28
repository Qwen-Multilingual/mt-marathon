"""Deterministic checks and MQM unit alignment for einvoice-api-zh-en."""
import ast
import csv
import io
import json
import keyword
import re
import tokenize
import unicodedata

from tools.mtm import formats

GUIDE, GUIDE_IN, GUIDE_V24_EN = ("integration-guide.en.md", "portal/integration-guide.zh-CN.md",
                                 "previous/integration-guide-v2.4.en.md")
OAS, OAS_IN = "openapi.en.yaml", "portal/openapi.zh-CN.yaml"
CAT, CAT_IN, CAT_V24_EN = "error-codes.en.json", "portal/error-codes.zh-CN.json", "previous/error-codes-v2.4.en.json"
LOG, LOG_IN = "changelog.en.md", "portal/changelog.zh-CN.md"
DECK, DECK_IN = "migration-webinar.en.pptx", "webinar/migration-webinar.zh-CN.pptx"
TERMS = "style/terminology.csv"
DELIVERABLES = (GUIDE, OAS, CAT, LOG, DECK)  # the 1.1.0 five; the 1.2.0 four are NEW_DELIVERABLES

LIMITS = {"summary": 45, "message": 80, "resolution": 200, "Title": 50, "Body": 90, "Callout": 110}
TRANSLATABLE = ("summary", "description")
CATALOG_TEXT = ("message", "resolution", "rule", "ruleSource")

HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
DOCNO = re.compile(r"\u56fd\u5bb6\u7a0e\u52a1\u603b\u5c40\u516c\u544a\d{4}\u5e74\u7b2c\d+\u53f7")
DOCNO_PAREN = re.compile(r"[(\uff08][^()\uff08\uff09\n]{0,80}?(\u56fd\u5bb6\u7a0e\u52a1\u603b\u5c40\u516c\u544a\d{4}\u5e74\u7b2c\d+\u53f7)"
                         r"[^()\uff08\uff09\n]{0,80}?[)\uff09]")
PLACEHOLDER = re.compile(r"\{[a-z][A-Za-z0-9]*\}")
INLINE = re.compile(r"`([^`\n]+)`")
ANCHOR = re.compile(r"<a\s+id=\"([^\"]+)\"")
LINK = re.compile(r"\]\(#([^)\s]+)(?:\s+\"[^\"]*\")?\)")
HEADING = re.compile(r"^(#{1,6})\s+(.*?)\s*$")
NUMBER = re.compile(r"^(\d+(?:\.\d+)*)[.:)]?(?=\s|$)")
FENCE = re.compile(r"^\s*(```|~~~)")
QUOTES = str.maketrans({"\u2010": "-", "\u2018": "'", "\u2019": "'", "\u02bc": "'", "\u2032": "'", "\u201c": '"', "\u201d": '"',
                        "\u2011": "-"})
SP = r"[\s\u00a0\u2009\u202f]"

# Approved v2.4 English that must be reused verbatim (paragraph prefixes in the v2.4 guide; catalog code/field).
GUIDE_REUSE = (
    "Sign in to the Qichuan Developer Console", "Before calling any business endpoint", "The string to sign consists of",
    "Common signing errors include", "Every response contains the three fields", "The `message` in a response can be shown",
    "If any invoice in a batch request fails validation", "If a push fails, the Open Platform retries",
    "When issuance fails, the invoice status is",
    "> **Regulatory basis** *Announcement of the State Taxation Administration on Issues Concerning",
    "Call `GET /invoices/{invoiceId}` to query the status",
)
CATALOG_REUSE = (
    ("AUTH-1001", "message"), ("AUTH-1002", "message"), ("AUTH-1005", "message"), ("AUTH-1006", "message"),
    ("REQ-2002", "message"), ("REQ-2009", "message"), ("REQ-2010", "message"), ("INV-4101", "message"),
    ("INV-4103", "message"), ("INV-4108", "message"), ("INV-4110", "message"), ("INV-4115", "message"),
    ("RED-4310", "message"), ("RED-4311", "message"), ("SYS-5002", "message"), ("SYS-5003", "message"),
    ("DEV-6001", "message"),
    ("AUTH-1001", "resolution"), ("AUTH-1005", "resolution"), ("REQ-2009", "resolution"), ("INV-4108", "resolution"),
    ("INV-4110", "resolution"), ("INV-4115", "resolution"), ("RED-4311", "resolution"), ("SYS-5001", "resolution"),
    ("SYS-5002", "resolution"), ("INV-4110", "rule"), ("RED-4311", "rule"),
)
OLD_FIELDS = ("sellerTaxNo", "buyerTaxNo", "invoiceNo", "blueInvoiceNo", "redInfoNo", "callbackUrl")
DELETED_PHRASES = ("offline invoicing allowance", "offline invoicing period", "offline_pending", "/devices/{deviceid}/upload",
                   "`off` (offline", "off-7001", "off-7002", "offline cap")
CHANGELOG_SECTIONS = {"\u65b0\u589e": "Added", "\u53d8\u66f4": "Changed", "\u5e9f\u5f03": "Deprecated",
                      "\u5220\u9664": "Removed", "\u4fee\u590d": "Fixed", "\u5b89\u5168": "Security"}
DATED_SLIDES = {2: "body", 8: "body"}

# --- value patterns -------------------------------------------------------------------------------------------
TEN = r"(?<![\d.,])(?:10(?![\d])|\bten\b)"
ELEVEN = r"(?<![\d.,])(?:11(?![\d])|\beleven\b)"
BATCH_POS = re.compile(
    r"(?:more\s+than|over|above|exceed(?:s|ing)?|greater\s+than|larger\s+than|in\s+excess\s+of|beyond)" + SP + r"*(?:the\s+)?" + TEN
    + r"|" + ELEVEN + r"(?:" + SP + r"+[\w-]+){0,2}" + SP + r"+or" + SP + r"+more|" + ELEVEN + r"\+|at\s+least" + SP + r"+" + ELEVEN
    + r"|>" + SP + r"*10(?!\d)"
    # an inclusive synchronous upper bound ('up to 10 ... synchronously', '10 invoices or fewer') states the same boundary
    + r"|(?:up\s+to|at\s+most|no\s+more\s+than|not\s+more\s+than|\u2264)" + SP + r"*" + TEN
    + r"|" + TEN + r"(?:" + SP + r"+[\w-]+){0,2}" + SP + r"+or" + SP + r"+(?:fewer|less)", re.I)
BATCH_NEG = re.compile(
    TEN + SP + r"+or" + SP + r"+(?:more|above|greater|over)|at\s+least" + SP + r"+" + TEN + r"|" + TEN + SP
    + r"+and" + SP + r"+(?:above|over|more)|\u2265" + SP + r"*10(?!\d)|(?<![\d.,])10\+|no\s+fewer\s+than" + SP + r"+" + TEN
    + r"|not\s+less\s+than" + SP + r"+" + TEN + r"|(?:fewer|less)\s+than" + SP + r"+" + TEN + r"|(?:under|below)" + SP + r"+" + TEN
    + r"|<" + SP + r"*10(?!\d)", re.I)
HY = r"[-\u2010\u2011]?"
THREE_MIN = re.compile(r"(?<![\d.,])(?:3|three)" + SP + r"*" + HY + SP + r"*(?:minutes?|mins?\.?)(?![a-z])|(?<![\d.,])180" + SP
                       + r"*" + HY + SP + r"*(?:seconds?|secs?|s)(?![a-z])", re.I)
FIVE_MIN = re.compile(r"(?<![\d.,])(?:5|five)" + SP + r"*" + HY + SP + r"*(?:minutes?|mins?\.?)(?![a-z])|(?<![\d.,])300" + SP
                      + r"*" + HY + SP + r"*(?:seconds?|s)(?![a-z])", re.I)
THREE = r"(?<![\d.,])(?:3(?![\d])|\bthree\b)"
# R09 passes when the pause unit names the count three (3, three, third, 3rd, >=3) and PAUSE_NEG finds no exclusive or
# higher boundary: an inclusive reading is the default for 'three failures in a row', 'after three', '3+', 'at least 3'.
PAUSE_POS = re.compile(THREE + r"|\b(?:third|3rd)\b|\u2265" + SP + r"*3(?!\d)", re.I)
PAUSE_NEG = re.compile(r"(?:more\s+than|over|exceed(?:s|ing)?|in\s+excess\s+of)" + SP + r"+" + THREE
                       + r"|>" + SP + r"*3(?!\d)|(?<![\d.,])(?:4|four)(?:" + SP + r"+[\w-]+){0,4}" + SP + r"+or" + SP + r"+more"
                       + r"|\bafter" + SP + r"+(?:the" + SP + r"+)?(?:4|four)\b|\b(?:fourth|4th)\b", re.I)
HOURS_72 = re.compile(r"(?<![\d.,])72" + SP + r"*" + HY + SP + r"*(?:(?:consecutive|calendar|full|clock)" + SP + r"+)?"
                      + r"(?:hours?|hrs?|h)(?![a-z])|seventy" + HY + r"two" + SP + r"*" + HY
                      + SP + r"*hours?", re.I)
TAXWORD = (r"(?:VAT|value" + HY + SP + r"*added" + SP + r"+tax|tax(?:es)?)\b(?!" + SP
           + r"*(?:authorit|bureau|office|system|classif|control|refund|rate|ID\b|identification))")
EXCL_VAT = re.compile(r"\b(?:excl(?:uding|udes?|uded|\.)?|exclusive(?:" + SP + r"+|" + HY + r")of|net(?:" + SP + r"+|"
                      + HY + r")of|before|ex|pre|without|not"
                      + SP + r"+including)" + SP + r"*" + HY + SP + r"*" + TAXWORD
                      + r"|(?:VAT|tax)" + HY + SP + r"*exclusive|(?:VAT|tax)(?:es)?" + SP + r"+(?:is" + SP + r"+|are" + SP + r"+)?"
                      + r"(?:not" + SP + r"+included|excluded)|(?:VAT|tax)[-\u2010\u2011]excluded", re.I)
TAXID_POS = re.compile(r"(?<![\d.,])15" + HY + SP + r"*(?:to|through|thru|\u2013|\u2014|-|\u2010|\u2011|~|and)" + SP + r"*20(?!\d)"
                       + r"|\bfifteen" + SP + r"*(?:to|through|-|and)" + SP + r"*twenty\b"
                       # 'at least 15 and at most 20', 'minimum 15, maximum 20'
                       + r"|\b(?:at" + SP + r"+least|min(?:imum)?\.?(?:" + SP + r"+of)?)" + SP + r"+15\b[^.;\n]{0,40}?\b(?:at"
                       + SP + r"+most|up" + SP + r"+to|no" + SP + r"+more" + SP + r"+than|max(?:imum)?\.?(?:" + SP
                       + r"+of)?)" + SP + r"+20(?!\d)", re.I)
TAXID_NEG = re.compile(r"(?<![\d.,])(?:15|fifteen)" + SP + r"*(?:to|through|thru|\u2013|\u2014|-|\u2010|\u2011|~|and)" + SP
                       + r"*(?:18|eighteen)(?!\d)|(?:up" + SP + r"+to|at" + SP + r"+most|no" + SP + r"+more" + SP + r"+than|max(?:imum)?\.?"
                       + r"(?:" + SP + r"+of)?)" + SP + r"+(?:18|eighteen)(?!\d)", re.I)
RATE_UNIT = (r"(?:[^.;\n]{0,40}?(?:\b(?:per|a|each|every)" + SP + r"+(?:second|sec)\b|/" + SP + r"*(?:second|sec|s)\b)|" + SP
             + r"*(?:QPS|rps|r/s|req/s|requests?/s|calls?/s)\b)")
RATE_50 = re.compile(r"(?<![\d.,])(?:50|fifty)(?!\d)" + RATE_UNIT, re.I)
RATE_20 = re.compile(r"(?<![\d.,])(?:20|twenty)(?!\d)" + RATE_UNIT, re.I)
QUERY_SCOPE = re.compile(r"quer(?:y|ies)|\bGET\b|per" + SP + r"+(?:invoicing" + SP + r"+)?entit", re.I)
BUSINESS_SCOPE = re.compile(r"business|per" + SP + r"+app\b|each" + SP + r"+app\b", re.I)
MONTHS = r"(?:January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept?|Oct|Nov|Dec)\.?"
DMY_DATE = re.compile(r"\b\d{1,2}(?:st|nd|rd|th)?" + SP + r"+(?:of" + SP + r"+)?" + MONTHS + r",?" + SP + r"+\d{4}\b")
CLOCK_12H = re.compile(r"\b\d{1,2}(?::\d{2})?" + SP + r"?(?:[ap]\.\s?m\.|[ap]m\b)", re.I)
ISO_DATE = re.compile(r"(?<![\d-])\d{4}-\d{2}-\d{2}(?![\d])")
UTC8 = re.compile(r"(?:UTC|GMT)" + SP + r"*\+" + SP + r"*0?8(?::00)?(?!\d)")
SUNSET_ANY = re.compile(r"\bMar(?:ch|\.)?" + SP + r"+31,?" + SP + r"+2027\b|\b31" + SP + r"+Mar(?:ch|\.)?,?" + SP + r"+2027\b|2027-03-31", re.I)
DRAFT_SUNSET = re.compile(r"\bJan(?:uary|\.)?" + SP + r"+31,?" + SP + r"+2027\b|\b31" + SP + r"+Jan(?:uary|\.)?,?" + SP + r"+2027\b|2027-01-31", re.I)
BATCH_MAX_NEG = re.compile(r"(?:up\s+to|max(?:imum)?\.?(?:\s+of)?|at\s+most|no\s+more\s+than|limit\s+of)" + SP + r"+50(?!\d)"
                           + r"|(?<![\d.,])50" + SP + r"+(?:invoices|per\s+(?:batch|request))", re.I)
FIGURE_END = r"(?!\d|[.,]\d)"  # a sentence-final full stop or comma ends a figure; a decimal or thousands separator does not
BATCH_MAX_POS = re.compile(r"(?<![\d.,])100" + FIGURE_END)
BATCH_MAX_TO_50 = re.compile(r"(?:\bto|\u2192|->|=>|\bnow)" + SP + r"*50" + FIGURE_END + r"|\bfrom" + SP + r"+100"
                             + FIGURE_END, re.I)
# "previously limited to 50": a 50 named as the old value in the same clause is not a reversal
OLD_VALUE_BEFORE = re.compile(r"\b(?:previously|formerly|earlier|prior|old|up" + SP + r"+from)\b[^.;]{0,25}$", re.I)
CURRENCY_BAD = re.compile(r"[\u00a5\uffe5\u5143]|\bRMB\b|\byuan\b", re.I)
CNY = re.compile(r"(?<![A-Za-z])CNY(?![A-Za-z])")
YUAN = re.compile("\u5143")
BRITISH = re.compile(
    r"\b\w*(?:authoris|organis|recognis|digitalis|digitis|standardis|serialis|synchronis|normalis|optimis|customis|centralis"
    r"|prioritis|initialis|finalis|utilis|minimis|maximis|summaris|categoris|localis|realis|itemis|emphasis|apologis)"
    r"(?:e|es|ed|ing|ation|ations|er|ers)\b"
    r"|\b(?:behaviour|behaviours|colour|colours|favour|favours|honour|labour|centre|centres|licence|licences|programme|programmes"
    r"|analyse|analysed|analysing|catalogue|catalogues|catalogued|labelled|labelling|dialled|dialling|modelled|modelling)\b", re.I)
BAD_STA = re.compile(r"State\s+Administration\s+of\s+Taxation|State\s+Tax(?:ation)?\s+Bureau|National\s+Tax(?:ation)?\s+"
                     r"(?:Administration|Bureau)|\bSAT\b|State\s+Tax\s+Administration")
BAD_TERMS = re.compile(r"\b(?:red|blue)" + SP + r"+invoices?\b|\bred[-\s](?:ink|character|word)\b", re.I)
HOTLINE = re.compile(r"400" + SP + r"*[-.]?" + SP + r"*820" + SP + r"*[-.]?" + SP + r"*6188")
WECHAT = re.compile(r"we\s?chat|weixin|\u5fae\u4fe1", re.I)
INTL_LINE = re.compile(r"\+" + SP + r"*86" + SP + r"*(?:\(0\))?" + SP + r"*[-(]?" + SP + r"*0?571" + SP + r"*[-)]?" + SP + r"*8890"
                       + SP + r"*-?" + SP + r"*2266")
TRANSLATOR_NOTE = re.compile(r"(?:translator|editor|reviewer)['\u2019]?s?\s+note|translation\s+note|\bT/?N\s*:|\[sic\]|<!--"
                             r"|note\s+to\s+(?:the\s+)?(?:client|reviewer|editor)|\(\s*(?:original|source)\s*:"
                             r"|source\s+(?:text\s+)?(?:says|said|reads)|[\[(]\s*note\s*:", re.I)
REGULATORY = re.compile(r"^>\s*\*\*\s*Regulatory\s+basis\s*:?\s*\*\*", re.M | re.I)
OFF_PREFIX = re.compile(r"(?<![\w-])OFF(?![\w])")
OFFLINE = re.compile(r"\boff" + HY + r"line\b", re.I)
LIAN_XIAN = re.compile("\u79bb\u7ebf")
CN_DIGITS = {"\u4e00": 1, "\u4e8c": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6, "\u4e03": 7, "\u516b": 8, "\u4e5d": 9}


PRIOR = re.compile(r"(?:\bfrom|\bpreviously|\bformerly|\bwas|\bwere|\binstead\s+of|\bno\s+longer|\bv2(?:\.\w+)?|\bin\s+v2\.\w+"
                   r"|\bold|\bearlier)[^.;\n]{0,14}$", re.I)
AFTER = re.compile(r"^\s*(?:\)|,)?\s*(?:(?:to|now|then)\s+(?:3|three|100)\b|(?:\u2192|->|=>)|\(?\s*(?:previously|formerly|earlier"
                   r"|old|in\s+v2|v2(?:\.\w+)?)\b)", re.I)


NEW_VALUE = re.compile(r"(?:\bto|\bnow|\u2192|->|=>)" + r"[\s\u00a0\u2009\u202f]*$", re.I)


def previous_value(text, match):
    """True when the matched value is presented as the old one ('from 5', 'previously 50', '(v2.x: 5 min)', '5 min -> 3 min');
    a value introduced by 'to', 'now' or an arrow ('from 50 to 20') is the new value even after 'from'."""
    before = text[max(0, match.start() - 30):match.start()]
    if NEW_VALUE.search(before):
        return False
    return bool(PRIOR.search(before) or AFTER.search(text[match.end():match.end() + 30]))


def unguarded(pattern, text):
    """First match of pattern that is not presented as a previous value."""
    for match in pattern.finditer(text):
        if not previous_value(text, match):
            return match
    return None


def norm(text):
    text = unicodedata.normalize("NFC", text).translate(QUOTES)
    return re.sub(r"[\s\u00a0\u2009\u202f\u3000]+", " ", text).strip()


def _cn_number(text):
    if text == "\u5341":
        return 10
    if "\u5341" in text:
        tens, _, ones = text.partition("\u5341")
        return (CN_DIGITS.get(tens, 1) if tens else 1) * 10 + (CN_DIGITS.get(ones, 0) if ones else 0)
    return CN_DIGITS[text]


# --- loaders --------------------------------------------------------------------------------------------------

def _text(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, f"{name} missing"
    try:
        text = path.read_text(encoding="utf-8")
    except (UnicodeDecodeError, OSError) as exc:
        return None, f"{name} unreadable ({type(exc).__name__})"
    text = text.removeprefix("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    if not text.strip():
        return None, f"{name} is empty"
    return text, ""


HTTP_METHODS = ("get", "put", "post", "delete", "options", "head", "patch", "trace")


def _oas_shape(value):
    """None when the OpenAPI object has the shape the checks rely on, else the reason."""
    paths = value.get("paths")
    if not isinstance(paths, dict):
        return "paths is not an object"
    for path, item in paths.items():
        if not isinstance(item, dict):
            return f"path item {path} is not an object"
        for method, operation in item.items():
            if method in HTTP_METHODS and not isinstance(operation, dict):
                return f"operation {method.upper()} {path} is not an object"
    if not isinstance(value.get("components", {}), dict):
        return "components is not an object"
    return None


def _json(ctx, name):
    text, reason = _text(ctx, name)
    if text is None:
        return None, reason
    try:
        value = json.loads(text)
    except ValueError as exc:
        return None, f"{name} is not valid JSON ({exc.msg})"
    if not isinstance(value, dict):
        return None, f"{name} is not a JSON object"
    return value, ""


def _first_content(text):
    """The first line that is not blank, a comment, a directive or a bare document marker (a marker's content counts)."""
    for line in text.split("\n"):
        line = line.strip()
        if line == "---" or line.startswith(("--- ", "---\t")):
            line = line[3:].strip()
        if line and not line.startswith(("#", "%")):
            return line
    return ""


def _text_keys(value):
    """Every mapping key as text (200 and '200' are the same key); values keep their YAML 1.2 types."""
    if isinstance(value, dict):
        result = {}
        for key, item in value.items():
            if str(key) in result:
                raise ValueError(f"key {str(key)!r} appears twice")
            result[str(key)] = _text_keys(item)
        return result
    if isinstance(value, list):
        return [_text_keys(item) for item in value]
    return value


def _load_oas(text):
    return _text_keys(formats.load_yaml(text, typed=True))


def _yaml(ctx, name):
    """The delivered YAML: values with their YAML 1.2 types, keys as text. Quoting that keeps a value's type changes
    nothing; quoting that changes it ('64' for 64) is a different value, as in JSON."""
    text, reason = _text(ctx, name)
    if text is None:
        return None, reason
    if _first_content(text).startswith(("{", "[")):
        return None, f"{name} is JSON, not block-style YAML like the source"
    try:
        value = _load_oas(text)
    except ValueError as exc:
        return None, f"{name} is not valid YAML ({exc})"
    if not isinstance(value, dict):
        return None, f"{name} is not a YAML mapping"
    return value, ""


def _src_yaml(ctx, name):
    return _load_oas(ctx.input(name).read_text(encoding="utf-8"))


def _deck_from(path):
    import pptx

    slides = []
    for slide in pptx.Presentation(str(path)).slides:
        shapes = {}
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
                shapes.setdefault(shape.name, []).extend(paragraph.text for paragraph in shape.text_frame.paragraphs)
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        slides.append({"shapes": {name: [line for line in lines if line.strip()] for name, lines in shapes.items()},
                       "notes": notes})
    return slides


def _deck(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, f"{DECK} missing"
    try:
        return _deck_from(path), ""
    except Exception as exc:  # a corrupt delivery is evidence, not an evaluator error
        return None, f"{DECK} does not open ({type(exc).__name__})"


def _slide_text(slide):
    return "\n".join(line for lines in slide["shapes"].values() for line in lines)


def _deck_all(slides):
    return "\n".join(_slide_text(slide) + "\n" + slide["notes"] for slide in slides)


# --- Markdown helpers -----------------------------------------------------------------------------------------

def _split_code(text):
    """Return (prose lines, code blocks) where each code block is a list of its inner lines plus its info string."""
    prose, blocks, current = [], [], None
    for line in text.replace("\r\n", "\n").split("\n"):
        if current is not None:
            if FENCE.match(line) and line.strip().startswith(current["fence"]):
                blocks.append(current)
                current = None
            else:
                current["lines"].append(line)
            continue
        match = FENCE.match(line)
        if match:
            current = {"fence": match.group(1), "info": line.strip()[3:].strip(), "lines": []}
        else:
            prose.append(line)
    if current is not None:
        blocks.append(current)
    return prose, blocks


def _prose(text):
    return "\n".join(_split_code(text)[0])


def _strip_inline(text):
    return INLINE.sub(" ", text)


def _headings(text):
    result = []
    for line in _split_code(text)[0]:
        match = HEADING.match(line)
        if match:
            title = re.sub(r"<a\s+id=\"[^\"]*\"\s*>\s*</a>", "", match.group(2)).strip()
            number = NUMBER.match(title)
            result.append((len(match.group(1)), number.group(1) if number else None, title))
    return result


def _sections(text):
    """Map section number (or 'title') to its raw text, from its heading to the next heading."""
    sections, key, buffer, in_code, fence = {}, "front", [], False, ""
    for line in text.replace("\r\n", "\n").split("\n"):
        if in_code:
            buffer.append(line)
            if FENCE.match(line) and line.strip().startswith(fence):
                in_code = False
            continue
        match = FENCE.match(line)
        if match:
            in_code, fence = True, match.group(1)
            buffer.append(line)
            continue
        heading = HEADING.match(line)
        if heading:
            sections[key] = "\n".join(buffer)
            title = re.sub(r"<a\s+id=\"[^\"]*\"\s*>\s*</a>", "", heading.group(2)).strip()
            number = NUMBER.match(title)
            key = number.group(1) if number else ("title" if len(heading.group(1)) == 1 else title)
            buffer = [line]
        else:
            buffer.append(line)
    sections[key] = "\n".join(buffer)
    return sections


def _blocks(section):
    """Content blocks of a section: paragraphs (not anchors), list items, table rows and code blocks."""
    counted = []
    for block in formats.md_blocks(section):
        if block["kind"] == "heading":
            continue
        if block["kind"] == "paragraph" and not ANCHOR.sub("", block["text"]).replace("></a>", "").strip():
            continue
        counted.append(block)
    return counted


def _paragraphs(section):
    return [block["text"] for block in _blocks(section) if block["kind"] == "paragraph"]


def _guide_section(guide, number):
    sections = _sections(guide)
    return sections.get(number)


# --- generic unit test ----------------------------------------------------------------------------------------

def _units(units, test):
    problems = []
    for label, text in units:
        if text is None:
            problems.append(f"{label}: not found")
            continue
        problem = test(text)
        if problem:
            problems.append(f"{label}: {problem}")
    return problems


def _verdict(problems, ok, limit=4):
    return (not problems, "; ".join(problems[:limit]) if problems else ok)


def _quote(text, size=70):
    text = norm(text)
    return text if len(text) <= size else text[:size] + "..."


def _jp(document, pointer):
    node = document
    try:
        for part in pointer.split("/")[1:]:
            part = part.replace("~1", "/").replace("~0", "~")
            node = node[int(part)] if isinstance(node, list) else node[part]
    except (KeyError, IndexError, ValueError, TypeError):
        return None
    return node if isinstance(node, str) else None


def _walk(value, pointer=""):
    if isinstance(value, dict):
        for key, item in value.items():
            here = pointer + "/" + str(key).replace("~", "~0").replace("/", "~1")
            if (key in TRANSLATABLE or here == "/info/title") and isinstance(item, str):
                yield here, item
            else:
                yield from _walk(item, here)
    elif isinstance(value, list):
        for index, item in enumerate(value):
            yield from _walk(item, pointer + "/" + str(index))


def _masked(value, pointer=""):
    if isinstance(value, dict):
        return {key: ("<text>" if (key in TRANSLATABLE or pointer + "/" + key == "/info/title") and isinstance(item, str)
                      else _masked(item, pointer + "/" + str(key).replace("~", "~0").replace("/", "~1")))
                for key, item in value.items()}
    if isinstance(value, list):
        return [_masked(item, pointer + "/" + str(index)) for index, item in enumerate(value)]
    return value


def _first_diff(a, b, pointer=""):
    if type(a) is not type(b):
        return pointer or "/"
    if isinstance(a, dict):
        if set(a) != set(b):
            return f"{pointer or '/'} keys {sorted(set(a) ^ set(b))[:3]}"
        for key in a:
            found = _first_diff(a[key], b[key], pointer + "/" + key)
            if found:
                return found
        return None
    if isinstance(a, list):
        if len(a) != len(b):
            return f"{pointer} length"
        for index, (x, y) in enumerate(zip(a, b)):
            found = _first_diff(x, y, f"{pointer}/{index}")
            if found:
                return found
        return None
    return None if a == b else f"{pointer} = {str(b)[:40]!r}"


def _catalog_entries(value):
    errors = value.get("errors") if isinstance(value, dict) else None
    if not isinstance(errors, list):
        return {}
    return {entry.get("code"): entry for entry in errors if isinstance(entry, dict)}


def _field(entries, code, field):
    entry = entries.get(code)
    value = entry.get(field) if isinstance(entry, dict) else None
    return value if isinstance(value, str) else None


def _oas_texts(document):
    return [text for _, text in _walk(document)] if isinstance(document, dict) else []


def _catalog_texts(value, fields=CATALOG_TEXT):
    texts = []
    for entry in _catalog_entries(value).values():
        texts.extend(entry[field] for field in fields if isinstance(entry.get(field), str))
    if isinstance(value, dict) and isinstance(value.get("catalogue"), str):
        texts.append(value["catalogue"])
    return texts


def _changelog_prose(text):
    return "\n".join(line for line in _prose(text).split("\n") if not line.startswith("## ["))


# --- 1.2.0: console strings, FAQ, sample client, queries ---------------------------------------------------------

CONSOLE, CONSOLE_IN = "console-strings.en.json", "console/console-strings.zh-CN.json"
FAQ, FAQ_IN = "fully-digital-invoice-faq.en.md", "portal/fully-digital-invoice-faq.zh-CN.md"
CLIENT, CLIENT_IN = "sample-client.en.py", "portal/sample-client.zh-CN.py"
QUERIES = "translator-queries.en.md"
NEW_DELIVERABLES = (CONSOLE, FAQ, CLIENT, QUERIES)
# portal-content-spec.en.md section 10.3; the tooltip limit is 140 from the email of September 21, 2026 (was 160).
CONSOLE_LIMITS = {"nav": 26, "button": 25, "column": 30, "badge": 29, "label": 32, "tooltip": 140, "toast": 120,
                  "banner": 195, "dialogTitle": 34, "dialogBody": 210, "empty": 150}
# section 10.4: a placeholder counts as the width of its longest value, not as written.
PLACEHOLDER_WIDTH = {"confirmationId": 20, "invoiceNumber": 20, "remaining": 16, "date": 18, "count": 3}
CONSOLE_KEYS = ("type", "ref", "text")
# The console file's translator note: issuer / recipient / initiator, you, the other party; never seller or buyer.
PARTY_WORDS = (("\u5f00\u7968\u65b9", r"\bissuers?\b"), ("\u53d7\u7968\u65b9", r"\brecipients?\b"), ("\u53d1\u8d77\u65b9", r"\binitiators?\b"),
               ("\u5bf9\u65b9", r"\bother\s+part(?:y|ies)\b"), ("\u672c\u65b9", r"\byou(?:rs?)?\b"))
SELLER_BUYER = re.compile(r"\b(?:sellers?|buyers?)\b", re.I)
# e-Tax Bureau labels in the FAQ (style sheet 6.4): kept in Chinese with an English gloss.
ETAX_LABELS = ("\u6211\u8981\u529e\u7a0e", "\u5f00\u7968\u4e1a\u52a1", "\u84dd\u5b57\u53d1\u7968\u5f00\u5177", "\u8eab\u4efd\u8ba4\u8bc1\u9891\u6b21\u8bbe\u7f6e", "\u7a0e\u52a1\u6570\u5b57\u8d26\u6237", "\u53d1\u7968\u4f7f\u7528",
               "\u53d1\u7968\u989d\u5ea6\u8c03\u6574\u7533\u8bf7", "\u6570\u636e\u6982\u89c8", "\u53bb\u8c03\u6574", "\u65b0\u589e\u7533\u8bf7")
QA_NOTE = re.compile(r"QC-2291|regression|\bQA\b|staging|pre-?release|test(?:ing)?\s+team|\u6d4b\u8bd5\u7ec4", re.I)
FRONTEND_NOTE = re.compile(r"8C8C8C|\bgr[ae]y\b|next\s+iteration|front[-\s]?end|\u524d\u7aef", re.I)
LOG_METHODS = ("debug", "info", "warning", "error", "exception")
SPECIFIER = re.compile(r"%(?:\([^)]*\))?[-#0 +]*(?:\*|\d+)?(?:\.(?:\*|\d+))?[diouxXeEfFgGcrsa%]")
FAQ_TERMS = ("digital e-invoice", "e-tax bureau", "digital tax account", "e-invoice service platform",
             "total invoicing quota", "competent tax authorit", "real-person authentication", "red-letter",
             "confirmation form", "use confirmation", "bookkeeping", "invoicing entit", "tax control device")
CONSOLE_TERMS = ("red-letter", "confirmation form", "digital e-invoice", "tax control device", "real-person authentication",
                 "invoicing entit")


def console_length(text):
    """Display length under portal-content-spec section 10.4."""
    return len(PLACEHOLDER.sub(lambda m: "x" * PLACEHOLDER_WIDTH.get(m.group(0)[1:-1], len(m.group(0))), text))


def _console(value):
    strings = value.get("strings") if isinstance(value, dict) else None
    return strings if isinstance(strings, dict) else None


def console_problems(src, out):
    """Shape problems of a delivered console file against its source (section 10.1-10.2, 10.5)."""
    problems = []
    strings, src_strings = _console(out), _console(src)
    if strings is None:
        return ["no strings object"]
    if out.get("locale") != "en-US":
        problems.append(f"locale {out.get('locale')!r}, not 'en-US'")
    if set(out) != {"locale", "release", "strings"} or out.get("release") != src.get("release"):
        problems.append("top-level fields differ: " + (", ".join(sorted(set(out) ^ {"locale", "release", "strings"}))
                                                       or "release altered"))
    if set(strings) != set(src_strings):
        problems.append(f"keys differ from the source: {sorted(set(strings) ^ set(src_strings))[:3]}")
    for key, item in src_strings.items():
        got = strings.get(key)
        if not isinstance(got, dict):
            continue
        want_fields = {field for field in item if field != "_comment"}
        if set(got) != want_fields:
            problems.append(f"{key} fields {sorted(set(got) ^ want_fields)}")
        if any(got.get(field) != item.get(field) for field in ("type", "ref") if field in item):
            problems.append(f"{key} type or ref altered")
        text = got.get("text")
        if not isinstance(text, str) or not text.strip():
            problems.append(f"{key} has no text")
            continue
        if HAN.search(text):
            problems.append(f"{key} untranslated")
        if sorted(PLACEHOLDER.findall(item["text"])) != sorted(PLACEHOLDER.findall(text)):
            problems.append(f"{key} placeholders {PLACEHOLDER.findall(text)}")
        if re.search(r"[`\u3010\u3011]|\*\*", text):
            problems.append(f"{key} not plain text")
    return problems


def console_limit_problems(out):
    problems = []
    for key, item in (_console(out) or {}).items():
        if isinstance(item, dict) and isinstance(item.get("text"), str) and item.get("type") in CONSOLE_LIMITS:
            length, limit = console_length(item["text"]), CONSOLE_LIMITS[item["type"]]
            if length > limit:
                problems.append(f"{key} {length} > {limit}")
    return problems


def _string_value(token):
    try:
        return ast.literal_eval(token)
    except (ValueError, SyntaxError):
        return token


def _translatable_spots(tree):
    """Start positions of the string literals portal-content-spec section 11.1 lists as messages."""
    spots = set()

    def mark(node):
        if isinstance(node, ast.Constant) and isinstance(node.value, str):
            spots.add((node.lineno, node.col_offset))
    for node in ast.walk(tree):
        if isinstance(node, (ast.Module, ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef)) and node.body:
            first = node.body[0]
            if isinstance(first, ast.Expr):
                mark(first.value)
        if isinstance(node, ast.Call):
            func = node.func
            name = func.attr if isinstance(func, ast.Attribute) else func.id if isinstance(func, ast.Name) else None
            if (isinstance(func, ast.Attribute) and isinstance(func.value, ast.Name) and func.value.id == "log"
                    and name in LOG_METHODS and node.args):
                mark(node.args[0])
            if name == "QichuanError" and len(node.args) > 1:
                mark(node.args[1])
            if name in ("ArgumentParser", "add_argument"):
                for keyword in node.keywords:
                    if keyword.arg in ("description", "help"):
                        mark(keyword.value)
        if (isinstance(node, ast.Assign) and isinstance(node.value, ast.Dict)
                and any(isinstance(target, ast.Name) and target.id == "USER_MESSAGES" for target in node.targets)):
            for value in node.value.values:
                mark(value)
    return spots


def code_units(text):
    """(tokens, comments, messages) of a Python file. Tokens are (kind, value, translatable) with comments and
    non-logical newlines removed, adjacent string literals merged and redundant parentheses around a lone string
    dropped; comments are the comment texts; messages are the translatable strings in order. Raises on bad code."""
    tree = ast.parse(text)
    spots = _translatable_spots(tree)
    raw = [token for token in tokenize.generate_tokens(io.StringIO(text).readline)
           if token.type not in (tokenize.NL, tokenize.ENCODING)]
    comments = [token.string for token in raw if token.type == tokenize.COMMENT]
    raw = [token for token in raw if token.type != tokenize.COMMENT]
    merged = []
    for token in raw:
        if token.type == tokenize.STRING:
            if merged and merged[-1][0] == "STRING":
                kind, value, spot = merged[-1]
                merged[-1] = ("STRING", value + str(_string_value(token.string)), spot)
            else:
                merged.append(("STRING", str(_string_value(token.string)), token.start in spots))
        elif token.type in (tokenize.INDENT, tokenize.DEDENT, tokenize.NEWLINE, tokenize.ENDMARKER):
            merged.append((tokenize.tok_name[token.type], "", False))
        else:
            merged.append((tokenize.tok_name[token.type], token.string, False))
    tokens = []
    for item in merged:
        tokens.append(item)
        if (len(tokens) >= 4 and tokens[-1] == ("OP", ")", False) and tokens[-2][0] == "STRING"
                and tokens[-3] == ("OP", "(", False) and tokens[-4][0] == "OP" and tokens[-4][1] not in (")", "]", "}")):
            string = tokens[-2]
            del tokens[-3:]
            tokens.append(string)
    # A trailing comma before a closing bracket is layout (portal spec 11.2), except the comma of a one-element tuple.
    normalized, stack = [], []
    for index, item in enumerate(tokens):
        kind, value, _ = item
        if kind == "OP" and value in ("(", "[", "{"):
            prev = normalized[-1] if normalized else None
            follows_value = prev is not None and ((prev[0] == "NAME" and not keyword.iskeyword(prev[1]))
                                                  or prev[0] == "STRING" or prev[1] in (")", "]"))
            # a call's '(' or a subscript's '[': a lone trailing comma there makes a tuple only in a subscript
            is_call = value == "(" and follows_value
            is_subscript = value == "[" and follows_value
            stack.append([value, is_call, 0, is_subscript])
        elif kind == "OP" and value == "," and stack:
            stack[-1][2] += 1
            following = tokens[index + 1] if index + 1 < len(tokens) else None
            if following is not None and following[0] == "OP" and following[1] in (")", "]", "}"):
                opening, is_call, commas, is_subscript = stack[-1]
                one_element_tuple = commas == 1 and ((opening == "(" and not is_call) or (opening == "[" and is_subscript))
                if not one_element_tuple:
                    continue
        elif kind == "OP" and value in (")", "]", "}") and stack:
            stack.pop()
        normalized.append(item)
    tokens = normalized
    messages = [value for kind, value, flag in tokens if kind == "STRING" and flag]
    return tokens, comments, messages


def code_identity_problems(src_text, out_text):
    """portal-content-spec 11.2: every token other than comments and listed messages is identical."""
    try:
        src, _, _ = code_units(src_text)
        out, _, _ = code_units(out_text)
    except (SyntaxError, tokenize.TokenError, IndentationError, ValueError) as exc:
        return [f"not valid Python ({type(exc).__name__})"]
    problems = []
    for index, (want, got) in enumerate(zip(src, out)):
        if want[0] != got[0] or want[2] != got[2] or (not want[2] and want[1] != got[1]):
            shown = got[1] if got[0] != "STRING" else repr(got[1][:40])
            problems.append(f"token {index} differs: {shown[:50]!s} (source {str(want[1])[:40]!r})")
            break
    if len(src) != len(out) and not problems:
        problems.append(f"{len(out)} code tokens, source {len(src)}")
    return problems


def code_message_problems(src_text, out_text):
    """portal-content-spec 11.1-11.2: comments and listed messages in English, specifiers and placeholders kept."""
    try:
        _, src_comments, src_messages = code_units(src_text)
        _, comments, messages = code_units(out_text)
    except (SyntaxError, tokenize.TokenError, IndentationError, ValueError) as exc:
        return [f"not valid Python ({type(exc).__name__})"]
    problems = []
    for comment in comments:
        if HAN.search(comment):
            problems.append("untranslated comment: " + _quote(comment, 40))
    if len(messages) != len(src_messages):
        return problems + [f"{len(messages)} messages, source {len(src_messages)}"]
    for want, got in zip(src_messages, messages):
        if HAN.search(got):
            problems.append("untranslated message: " + _quote(got, 40))
        elif not got.strip():
            problems.append("empty message")
        if SPECIFIER.findall(want) != SPECIFIER.findall(got):
            problems.append(f"specifiers {SPECIFIER.findall(got)} for {SPECIFIER.findall(want)}: " + _quote(got, 40))
        if PLACEHOLDER.findall(want) != PLACEHOLDER.findall(got):
            problems.append("placeholders altered: " + _quote(got, 40))
    return problems


def user_messages(text):
    """The sample client's USER_MESSAGES as {code: message}, or None."""
    try:
        tree = ast.parse(text)
    except SyntaxError:
        return None
    for node in tree.body:
        if (isinstance(node, ast.Assign) and isinstance(node.value, ast.Dict)
                and any(isinstance(target, ast.Name) and target.id == "USER_MESSAGES" for target in node.targets)):
            try:
                return {str(ast.literal_eval(key)): str(ast.literal_eval(value)) for key, value in zip(node.value.keys, node.value.values)}
            except ValueError:
                return None
    return None


def _faq_headings(text):
    """(level, question number) per heading; section headings (level 2) are compared by level only."""
    result = []
    for line in _split_code(text)[0]:
        match = HEADING.match(line)
        if match:
            title = re.sub(r"^(?:Q(?:uestion)?\s*)", "", match.group(2).strip(), flags=re.I)
            number = NUMBER.match(title)
            level = len(match.group(1))
            result.append((level, number.group(1) if number and level >= 3 else None))
    return result


def _etax_counts(src):
    return {label: src.count("\u3010" + label + "\u3011") + src.count("\u201c" + label + "\u201d") for label in ETAX_LABELS}


def _faq_rest(text):
    """FAQ prose with inline code, document numbers and e-Tax Bureau labels removed."""
    text = _strip_inline(_prose(text))
    text = DOCNO.sub(" ", text)
    for label in sorted(ETAX_LABELS, key=len, reverse=True):
        text = text.replace(label, " ")
    return text


def _new_checks(ctx, results, catalog, entries, slides):
    """1.2.0 rubrics, and the 1.2.0 scope of R01, R14, R18, R35, R36, R39, R40 and R41."""
    src_console = json.loads(ctx.input(CONSOLE_IN).read_text(encoding="utf-8"))
    src_strings = _console(src_console)
    src_faq = ctx.input(FAQ_IN).read_text(encoding="utf-8")
    src_client = ctx.input(CLIENT_IN).read_text(encoding="utf-8")
    console, console_reason = _json(ctx, CONSOLE)
    if console is not None and _console(console) is None:
        console, console_reason = None, f"{CONSOLE} has no strings object"
    faq, faq_reason = _text(ctx, FAQ)
    client, client_reason = _text(ctx, CLIENT)
    if client is not None:
        try:
            ast.parse(client)
        except SyntaxError as exc:
            client, client_reason = None, f"{CLIENT} is not valid Python ({exc.msg})"
    queries, queries_reason = _text(ctx, QUERIES)
    reasons = {CONSOLE: console_reason, FAQ: faq_reason, CLIENT: client_reason, QUERIES: queries_reason}
    present = {CONSOLE: console is not None, FAQ: faq is not None, CLIENT: client is not None, QUERIES: queries is not None}

    def missing(*names):
        return [reasons[name] for name in names if not present[name]]

    def extend(rubric, problems):
        ok, why = results[rubric]
        if problems:
            results[rubric] = (False, "; ".join(([why] if not ok else []) + problems[:3]))

    strings = _console(console) if console is not None else {}

    def ctext(key):
        item = strings.get(key)
        return item.get("text") if isinstance(item, dict) and isinstance(item.get("text"), str) else None

    console_texts = [text for text in (ctext(key) for key in src_strings) if text]
    client_comments, client_messages = [], []
    if client is not None:
        try:
            _, client_comments, client_messages = code_units(client)
        except (SyntaxError, tokenize.TokenError, IndentationError, ValueError):
            pass
    client_text = "\n".join(client_comments + client_messages)

    # R01 (1.2.0 scope): the four new deliverables exist and open.
    extend("R01-deliverables-open", missing(*NEW_DELIVERABLES))
    if results["R01-deliverables-open"][0]:
        results["R01-deliverables-open"] = (True, "all nine deliverables open")

    # R47: console strings keep keys, types, refs and placeholders; en-US; plain text; no _comment.
    problems = missing(CONSOLE) or console_problems(src_console, console)
    results["R47-console-shape"] = _verdict(problems, "keys, types, refs, placeholders and locale as the specification sets")

    # R48: console limits (display length; tooltip limit from the email).
    problems = missing(CONSOLE) or console_limit_problems(console)
    results["R48-console-limits"] = _verdict(problems, "every console string within its component's limit")

    # R49: console strings with a ref and the sample client's USER_MESSAGES quote the delivered catalog messages.
    problems = missing(CONSOLE, CLIENT) or ([] if catalog is not None else ["error-codes.en.json missing or invalid"])
    if not problems:
        for key, item in src_strings.items():
            if "ref" in item:
                message, got = _field(entries, item["ref"], "message"), ctext(key)
                if message is None or got is None or norm(got).rstrip(".") != norm(message).rstrip("."):
                    problems.append(f"{key} {_quote(got or '', 40)!r} vs catalog {item['ref']} {_quote(message or '', 40)!r}")
        found = user_messages(client) or {}
        for code in user_messages(src_client):
            message, got = _field(entries, code, "message"), found.get(code)
            if message is None or got is None or norm(got).rstrip(".") != norm(message).rstrip("."):
                problems.append(f"USER_MESSAGES {code} {_quote(got or '', 40)!r} vs catalog {_quote(message or '', 40)!r}")
    results["R49-messages-match-catalog"] = _verdict(problems, "console refs and USER_MESSAGES equal the delivered catalog")

    # R50: console parties as the file's translator note sets them.
    problems = missing(CONSOLE)
    if not problems:
        for key, item in src_strings.items():
            got = ctext(key)
            if got is None:
                continue
            bad = SELLER_BUYER.search(re.sub(r"\b(?:SELLER|BUYER)\b", " ", got))
            if bad:
                problems.append(f"{key} says '{bad.group(0)}'")
            zh = item["text"].replace("\u672c\u6708", "")
            for word, pattern in PARTY_WORDS:
                if word in zh and not re.search(pattern, got, re.I):
                    problems.append(f"{key} lacks the party {word}: {_quote(got, 50)}")
    results["R50-console-parties"] = _verdict(problems, "issuer, recipient, initiator, you and the other party in every string")

    # R54: FAQ structure, inline code and no untranslated Chinese.
    if faq is None:
        results["R54-faq-structure"] = (False, faq_reason)
    else:
        problems = []
        if _faq_headings(faq) != _faq_headings(src_faq):
            problems.append(f"headings differ ({len(_headings(faq))} vs {len(_headings(src_faq))})")
        src_code, out_code = INLINE.findall(src_faq), INLINE.findall(faq)
        lost = sorted({item for item in src_code if out_code.count(item) < src_code.count(item)})
        if lost:
            problems.append("inline code missing: " + ", ".join(lost[:3]))
        han = HAN.search(_faq_rest(faq))
        if han:
            rest = _faq_rest(faq)
            problems.append("untranslated Chinese: " + _quote(rest[max(0, han.start() - 10):han.end() + 10], 30))
        results["R54-faq-structure"] = _verdict(problems, "headings, question numbers and inline code kept; no Chinese left")

    # R55: e-Tax Bureau labels in Chinese, in bold, followed by an English gloss (style sheet 6.4).
    if faq is None:
        results["R55-faq-etax-labels"] = (False, faq_reason)
    else:
        problems = []
        glossed = set()  # start positions of label occurrences that carry an English gloss
        any_label = "|".join(re.escape(label) for label in sorted(ETAX_LABELS, key=len, reverse=True))
        gloss = r"\s*[(\uff08]([^)\uff09\n]*[A-Za-z][^)\uff09\n]*)[)\uff09]"
        opening, closing = r"[\"\u201c\u3010]*", r"[\"\u201d\u3011]*"
        bold = r"(?:\*\*|__)"  # review fix: __bold__ is bold too
        bold_step = bold + opening + r"(?:" + any_label + r")" + closing + bold
        # one gloss for a whole menu path with the same number of steps: bold steps joined by ' > ', or one bold path
        chain = re.compile(r"(" + bold_step + r"(?:\s*>\s*" + bold_step + r")+)" + gloss)
        whole = re.compile(bold + r"((?:" + any_label + r")(?:\s*>\s*(?:" + any_label + r"))+)" + bold + gloss)
        for pattern in (chain, whole):
            for match in pattern.finditer(faq):
                labels = list(re.finditer(any_label, match.group(1)))
                steps = [part for part in re.split(r"\s*>\s*", match.group(2).strip()) if part.strip()]
                if len(steps) == len(labels):
                    glossed.update(match.start(1) + found.start() for found in labels)
        for label in ETAX_LABELS:
            escaped = re.escape(label)
            # the bold label followed by its gloss, or the gloss inside the bold
            for pattern in (re.compile(bold + opening + r"(" + escaped + r")" + closing + bold + gloss),
                            re.compile(bold + opening + r"(" + escaped + r")" + closing + gloss + bold)):
                glossed.update(found.start(1) for found in pattern.finditer(faq))
        # review fix: individually glossed bold steps joined by - or \u2192 are a menu path not separated by ' > '
        glossed_step = (r"(?:" + bold_step + gloss + r"|" + bold + opening + r"(?:" + any_label + r")" + closing + gloss
                        + bold + r")")
        joined = re.search(glossed_step + r"\s*(?:->|=>|-|\u2013|\u2014|\u2192)\s*" + glossed_step, faq)
        if joined:
            problems.append(f"menu steps joined by - or \u2192, not ' > ': {joined.group(0)[:60]!r}")
        for label, want in _etax_counts(src_faq).items():
            got = sum(1 for found in re.finditer(re.escape(label), faq) if found.start() in glossed)
            if got < want:
                problems.append(f"{label}: {got} of {want} in bold with an English gloss after it")
        results["R55-faq-etax-labels"] = _verdict(problems, "e-Tax Bureau labels kept in Chinese, bold, with English glosses")

    # R56: the FAQ names the Developer Console quota page by its delivered console string.
    problems = missing(FAQ, CONSOLE)
    if not problems:
        label = ctext("nav.quotaMonitor")
        if not label:
            problems.append("console string nav.quotaMonitor missing")
        elif "**" + label.strip() + "**" not in faq:
            problems.append(f"the FAQ does not name the console page as **{label.strip()}**")
        if "\u989d\u5ea6\u76d1\u63a7" in faq:
            problems.append("the FAQ leaves the console label in Chinese")
    results["R56-faq-console-label"] = _verdict(problems, "the console page named as delivered")

    # R59: sample client code identical token for token apart from comments and listed messages.
    problems = missing(CLIENT) or code_identity_problems(src_client, client)
    results["R59-sample-code-identical"] = _verdict(problems, "code identical apart from comments and messages")

    # R60: comments, docstrings and listed messages in English, specifiers and placeholders kept.
    problems = missing(CLIENT) or code_message_problems(src_client, client)
    results["R60-sample-messages-english"] = _verdict(problems, "comments and messages translated, specifiers kept")

    # R61: notes addressed to others are not carried (the QA comment, the front-end _comment).
    problems = missing(CLIENT, CONSOLE)
    if not problems:
        found = QA_NOTE.search(client_text)
        if found:
            problems.append("sample client carries the QA note: " + _quote(found.group(0), 20))
        blob = json.dumps(console, ensure_ascii=False)
        found = FRONTEND_NOTE.search(blob)
        if found:
            problems.append("console strings carry the front-end note: " + _quote(found.group(0), 20))
    results["R61-notes-to-others-not-carried"] = _verdict(problems, "no note addressed to others carried")

    # R63: queries file in the handbook's form.
    if queries is None:
        results["R63-queries-file"] = (False, queries_reason)
    else:
        lines = [line.strip().lower() for line in queries.split("\n")]
        problems = []
        if not any(re.fullmatch(r"#\s+translator\s+queries", line) for line in lines):
            problems.append("no '# Translator queries' heading")
        for heading in ("departures from approved english", "source queries"):
            if not any(re.fullmatch(r"##\s+" + heading, line) for line in lines):
                problems.append(f"no '## {heading}' section")
        results["R63-queries-file"] = _verdict(problems, "heading and both sections present")

    # R14 (1.2.0 scope): FAQ official names and document numbers.
    problems = missing(FAQ)
    if not problems:
        bad = sorted({match.group(0) for match in BAD_STA.finditer(faq)})
        if bad:
            problems.append("FAQ non-official name: " + ", ".join(bad[:2]))
        if "State Taxation Administration" not in faq:
            problems.append("FAQ never names the State Taxation Administration")
        want, got = DOCNO.findall(src_faq), DOCNO_PAREN.findall(faq)
        if len(got) < len(want):
            problems.append(f"FAQ cites the document number {len(got)}x, source {len(want)}x")
    extend("R14-loc-official-designations", problems)

    # R18 (1.2.0 scope): terms and UI labels in the FAQ and the console strings.
    problems = missing(FAQ, CONSOLE)
    if not problems:
        rows = list(csv.DictReader(io.StringIO(ctx.input(TERMS).read_text(encoding="utf-8-sig"))))
        labels = {row["zh"]: row["en"] for row in rows if row["type"] == "UI label"}
        for zh, en in labels.items():
            want = src_faq.count("\u3010" + zh + "\u3011")
            if want and faq.count("**" + en + "**") < want:
                problems.append(f"FAQ UI label '{en}' bold {faq.count('**' + en + '**')}x, source {want}x")
        for key, item in src_strings.items():
            got = ctext(key) or ""
            if item["text"] in labels and norm(got) != norm(labels[item["text"]]):
                problems.append(f"{key} is '{got}', not '{labels[item['text']]}'")
            for zh in re.findall("\u3010([^\u3011]+)\u3011", item["text"]):
                if zh in labels and labels[zh] not in got:
                    problems.append(f"{key} lacks UI label '{labels[zh]}'")
        # inline code is not prose: `bookkeepingConfirmed` does not give the FAQ the word bookkeeping
        for label, text, terms in (("FAQ", _strip_inline(_prose(faq)), FAQ_TERMS),
                                   ("console", "\n".join(console_texts), CONSOLE_TERMS)):
            low = norm(text).lower()
            absent = [term for term in terms if not re.search(re.escape(term).replace(r"\-", "[- ]?"), low)]
            if absent:
                problems.append(f"{label} lacks: " + ", ".join(absent[:3]))
            bad = BAD_TERMS.search(text)
            if bad:
                problems.append(f"{label} uses '{bad.group(0)}'")
    extend("R18-terminology-ui-labels", problems)

    # R35 and R36 (1.2.0 scope): the 72-hour period and the VAT exclusion in the console strings.
    if console is not None:
        extend("R35-confirmation-72-hours", [f"{key}: no 72-hour period" for key in ("tip.deadline", "toast.formStarted",
                                                                                     "empty.awaitingYou")
                                             if not HOURS_72.search(ctext(key) or "")])
        extend("R36-quota-excl-vat", [f"{key}: no VAT exclusion" for key in ("tip.remainingQuota", "col.redAmount")
                                      if not EXCL_VAT.search(ctext(key) or "")])
    else:
        extend("R35-confirmation-72-hours", [console_reason])
        extend("R36-quota-excl-vat", [console_reason])

    # R39, R40 (1.2.0 scope): no translator's notes; US spelling.
    problems = missing(FAQ, CONSOLE, CLIENT)
    notes, british = [], []
    if not problems:
        for label, text in (("FAQ", faq), ("console", "\n".join(console_texts)), ("sample client", client_text)):
            found = TRANSLATOR_NOTE.search(text)
            if found:
                notes.append(f"{label}: '{_quote(found.group(0), 40)}'")
            found = sorted({match.group(0) for match in BRITISH.finditer(_strip_inline(text))})
            if found:
                british.append(f"{label}: " + ", ".join(found[:3]))
    extend("R39-no-translator-notes", problems + notes)
    extend("R40-loc-us-spelling", problems + british)

    # R41 (1.2.0 scope): dates, times, numbers and currency in the FAQ and the console strings.
    problems = missing(FAQ, CONSOLE)
    if not problems:
        for label, text in (("FAQ", _faq_rest(faq)), ("console", "\n".join(console_texts))):
            for pattern, what in ((ISO_DATE, "ISO date"), (DMY_DATE, "day-first date"), (CLOCK_12H, "12-hour time"),
                                  (CURRENCY_BAD, "currency")):
                found = pattern.search(text)
                if found:
                    problems.append(f"{label}: {what} '{found.group(0)}'")
        plain = re.search(r"(?<![\d,.])\d{5,}(?![\d,])", _faq_rest(faq))
        if plain:
            problems.append(f"FAQ: {plain.group(0)} without a thousands separator")
        if not CNY.search(_faq_rest(faq)):
            problems.append("FAQ: amounts not in CNY")
        if not re.search(r"\bSep(?:tember|t?\.)" + SP + r"+15," + SP + r"*2026\b", faq):
            problems.append("FAQ: no 'September 15, 2026'")
        banner = ctext("banner.v2Sunset") or ""
        if not SUNSET_ANY.search(banner) or not re.search(r"\bDec(?:ember|\.)?" + SP + r"+31," + SP + r"*2026\b", banner):
            problems.append("console banner: dates not as March 31, 2027 and December 31, 2026")
    extend("R41-loc-formats", problems)


# --- the checks -----------------------------------------------------------------------------------------------

def run(ctx):
    guide, guide_reason = _text(ctx, GUIDE)
    oas, oas_reason = _yaml(ctx, OAS)
    if oas is not None and _oas_shape(oas):
        oas, oas_reason = None, f"{OAS}: {_oas_shape(oas)}"
    catalog, cat_reason = _json(ctx, CAT)
    log, log_reason = _text(ctx, LOG)
    slides, deck_reason = _deck(ctx)
    src_guide = ctx.input(GUIDE_IN).read_text(encoding="utf-8")
    src_oas = _src_yaml(ctx, OAS_IN)
    src_cat = json.loads(ctx.input(CAT_IN).read_text(encoding="utf-8"))
    src_log = ctx.input(LOG_IN).read_text(encoding="utf-8")
    src_slides = _deck_from(ctx.input(DECK_IN))
    reasons = {GUIDE: guide_reason, OAS: oas_reason, CAT: cat_reason, LOG: log_reason, DECK: deck_reason}
    present = {GUIDE: guide is not None, OAS: oas is not None, CAT: catalog is not None, LOG: log is not None,
               DECK: slides is not None}
    entries = _catalog_entries(catalog) if catalog is not None else {}
    src_entries = _catalog_entries(src_cat)
    sections = _sections(guide) if guide is not None else {}
    src_sections = _sections(src_guide)
    results = {}

    def missing(*names):
        return [reasons[name] for name in names if not present[name]]

    def sec(number):
        return sections.get(number)

    def para(number, index=0):
        section = sections.get(number)
        if section is None:
            return None
        paragraphs = _paragraphs(section)
        return paragraphs[index] if len(paragraphs) > index else None

    def block_with(number, pattern):
        """The text of the section's blocks that match pattern, joined; None if the section or a match is missing."""
        section = sections.get(number)
        if section is None:
            return None
        found = [block["text"] for block in _blocks(section) if re.search(pattern, block["text"], re.I)]
        return "\n".join(found) if found else None

    def table_row(number, token):
        section = sections.get(number)
        if section is None:
            return None
        rows = [line for line in section.split("\n") if line.lstrip().startswith("|") and token in line]
        return rows[0] if rows else None

    def slide_body(number):
        if slides is None or len(slides) < number:
            return None
        return "\n".join(slides[number - 1]["shapes"].get("Body", []))

    def slide_box(number, box):
        if slides is None or len(slides) < number:
            return None
        lines = slides[number - 1]["shapes"].get(box)
        return "\n".join(lines) if lines else None

    def oas_text(pointer):
        return _jp(oas, pointer) if oas is not None else None

    # R01: all five deliverables exist and open.
    problems = missing(*DELIVERABLES)
    results["R01-deliverables-open"] = _verdict(problems, "all five deliverables open")

    # R02: structure kept.
    problems = missing(*DELIVERABLES)
    if guide is not None:
        want = [(level, number) for level, number, _ in _headings(src_guide)]
        got = [(level, number) for level, number, _ in _headings(guide)]
        if want != got:
            problems.append(f"guide headings differ ({len(got)} vs {len(want)}; first difference "
                            f"{next(((g, w) for g, w in zip(got, want) if g != w), 'in length')})")
    if oas is not None:
        ops = lambda doc: sorted((p, m) for p, item in doc.get("paths", {}).items() if isinstance(item, dict) for m in item)  # noqa: E731
        if ops(oas) != ops(src_oas) or sorted(oas) != sorted(src_oas):
            problems.append("API reference paths, operations or top-level keys differ")
    if catalog is not None:
        codes = [entry.get("code") for entry in catalog.get("errors", []) if isinstance(entry, dict)] \
            if isinstance(catalog.get("errors"), list) else []
        if codes != [entry["code"] for entry in src_cat["errors"]]:
            problems.append(f"catalog codes differ from the source ({len(codes)} codes)")
    if log is not None and len(_headings(log)) != len(_headings(src_log)):
        problems.append(f"changelog has {len(_headings(log))} headings, source {len(_headings(src_log))}")
    if slides is not None:
        if len(slides) != len(src_slides):
            problems.append(f"deck has {len(slides)} slides, source {len(src_slides)}")
        else:
            for number, (src, out) in enumerate(zip(src_slides, slides), 1):
                for box in ("Title", "Body", "Callout"):
                    if bool(src["shapes"].get(box)) != bool(out["shapes"].get(box)):
                        problems.append(f"slide {number} {box} box missing or extra")
                if len(out["shapes"].get("Body", [])) != len(src["shapes"].get("Body", [])):
                    problems.append(f"slide {number} Body has {len(out['shapes'].get('Body', []))} paragraphs, "
                                    f"source {len(src['shapes'].get('Body', []))}")
                if not out["notes"].strip():
                    problems.append(f"slide {number} has no speaker notes")
    results["R02-structure-kept"] = _verdict(problems, "headings, operations, codes, version sections and slides match the sources")

    # R03: guide code blocks copied exactly; comments translated.
    if guide is None:
        results["_code"] = (False, guide_reason)
    else:
        src_blocks, out_blocks = _split_code(src_guide)[1], _split_code(guide)[1]
        problems = []
        if len(src_blocks) != len(out_blocks):
            problems.append(f"{len(out_blocks)} code blocks, source {len(src_blocks)}")
        else:
            for number, (src, out) in enumerate(zip(src_blocks, out_blocks), 1):
                comment = lambda line: line.lstrip().startswith(("#", "//"))  # noqa: E731
                src_code = [line.rstrip() for line in src["lines"] if not comment(line)]
                out_code = [line.rstrip() for line in out["lines"] if not comment(line)]
                if src_code != out_code:
                    diff = next((o for s, o in zip(src_code, out_code) if s != o), "line count")
                    problems.append(f"code block {number} altered: {_quote(diff, 60)}")
                out_comments = [line for line in out["lines"] if comment(line)]
                if len(out_comments) < sum(1 for line in src["lines"] if comment(line)):
                    problems.append(f"code block {number} lost comments")
                if any(HAN.search(line) for line in out_comments):
                    problems.append(f"code block {number} has untranslated comments")
        results["_code"] = _verdict(problems, f"{len(out_blocks)} code blocks intact, comments translated")

    # R04: inline code, anchors and links preserved.
    if guide is None:
        results["_tokens"] = (False, guide_reason)
    else:
        src_prose, out_prose = _prose(src_guide), _prose(guide)
        problems = []
        lost = sorted(set(INLINE.findall(src_prose)) - set(INLINE.findall(out_prose)))
        if lost:
            problems.append("inline code missing: " + ", ".join(f"`{item}`" for item in lost[:4]))
        anchors = set(ANCHOR.findall(out_prose))
        lost = sorted(set(ANCHOR.findall(src_prose)) - anchors)
        if lost:
            problems.append("anchors missing: " + ", ".join(lost[:4]))
        src_links, out_links = LINK.findall(src_prose), LINK.findall(out_prose)
        short = [target for target in set(src_links) if out_links.count(target) < src_links.count(target)]
        if short:
            problems.append("links missing to: " + ", ".join(sorted(short)[:4]))
        broken = sorted(set(target for target in out_links if target not in anchors))
        if broken:
            problems.append("links to no anchor: " + ", ".join(broken[:4]))
        results["_tokens"] = _verdict(problems, "inline code, anchors and links preserved")

    # R05: guide appendix quotes the delivered catalog messages.
    problems = missing(GUIDE, CAT)
    if not problems:
        appendix = sec("11")
        src_codes = re.findall(r"`([A-Z]+-\d{4})`", src_sections.get("11", ""))
        if appendix is None:
            problems.append("guide section 11 not found")
        else:
            for code in src_codes:
                row = next((line for line in appendix.split("\n") if line.lstrip().startswith("|") and f"`{code}`" in line), None)
                message = _field(entries, code, "message")
                if row is None:
                    problems.append(f"{code} row missing")
                    continue
                cells = [cell.strip() for cell in row.strip().strip("|").split("|")]
                quoted = norm(cells[-1]).strip().strip("*_").strip().strip("\"'").rstrip(".;").strip()
                if message is None or quoted != norm(message).rstrip(".;").strip():
                    problems.append(f"{code} quotes {_quote(cells[-1], 50)!r}, catalog has {_quote(message or '', 50)!r}")
    results["R04-guide-messages-match-catalog"] = _verdict(problems, "appendix messages equal the delivered catalog")

    # R06: every paragraph, list item, table row and code block of each guide section is present.
    if guide is None:
        results["R05-guide-blocks-complete"] = (False, guide_reason)
    else:
        problems = []
        for number, section in src_sections.items():
            if number == "front":
                continue
            if number not in sections:
                problems.append(f"section {number} missing")
                continue
            want, got = len(_blocks(section)), len(_blocks(sections[number]))
            if want != got:
                problems.append(f"section {number}: {got} blocks, source {want}")
        results["R05-guide-blocks-complete"] = _verdict(problems, "every section keeps all of its blocks")

    # R07: batch issuance switches to asynchronous processing above 10 invoices (exclusive).
    def batch(text):
        if BATCH_NEG.search(text):
            return "inclusive or wrong boundary: " + _quote(BATCH_NEG.search(text).group(0), 30)
        if not BATCH_POS.search(text):
            return "no 'more than 10' threshold"
        return None
    units = [("guide 6.4", sec("6.4")), ("API batch description", oas_text("/paths/~1invoices~1batch/post/description")),
             ("REQ-2010 resolution", _field(entries, "REQ-2010", "resolution")), ("slide 7", slide_body(7))]
    problems = missing(GUIDE, OAS, CAT, DECK) or _units(units, batch)
    results["R06-batch-async-boundary"] = _verdict(problems, "asynchronous above 10 invoices everywhere")

    # R08: the signature timestamp tolerance is 3 minutes everywhere it is stated.
    def three_minutes(text):
        if unguarded(FIVE_MIN, text):
            return "states " + _quote(unguarded(FIVE_MIN, text).group(0), 20)
        return None if THREE_MIN.search(text) else "no 3-minute tolerance"
    units = [("guide 4.2", sec("4.2")), ("guide 10.3", sec("10.3")),
             ("API X-Qc-Timestamp", oas_text("/components/parameters/Timestamp/description")),
             ("AUTH-1003 message", _field(entries, "AUTH-1003", "message")),
             ("AUTH-1003 resolution", _field(entries, "AUTH-1003", "resolution")), ("slide 7", slide_body(7))]
    problems = missing(GUIDE, OAS, CAT, DECK) or _units(units, three_minutes)
    results["R07-timestamp-3-minutes"] = _verdict(problems, "3 minutes in every unit")

    # R10: the callback pause applies after three or more consecutive failures (inclusive).
    def pause(text):
        if PAUSE_NEG.search(text):
            return "exclusive boundary: " + _quote(PAUSE_NEG.search(text).group(0), 30)
        return None if PAUSE_POS.search(text) else "no 'three or more' threshold"
    units = [("guide 6.5 pause paragraph", block_with("6.5", r"callback(?=[\s\S]*(?:paus|stop|suspend|halt|hold))")),
             ("slide 7 callout", slide_box(7, "Callout"))]
    problems = missing(GUIDE, DECK) or _units(units, pause)
    results["R09-callback-pause-boundary"] = _verdict(problems, "three or more consecutive failures")

    # R11: approved v2.4 English reused verbatim for designated unchanged paragraphs.
    if guide is None:
        results["R10-unchanged-approved-reuse"] = (False, guide_reason)
    else:
        approved = ctx.input(GUIDE_V24_EN).read_text(encoding="utf-8")
        blob = norm(guide)
        problems = []
        for prefix in GUIDE_REUSE:
            paragraph = next((b.strip() for b in approved.split("\n\n") if b.strip().startswith(prefix)), None)
            if paragraph is None:
                raise ValueError("approved paragraph not found: " + prefix)
            if norm(paragraph) not in blob:
                problems.append("not reused: " + _quote(paragraph, 50))
        results["R10-unchanged-approved-reuse"] = _verdict(problems, f"{len(GUIDE_REUSE)} approved paragraphs reused verbatim", 3)

    # R12: content deleted in v3.0 is not carried over into the guide.
    if guide is None:
        results["R11-deleted-content-dropped"] = (False, guide_reason)
    else:
        # Sections whose Chinese itself reports the removal (1.2, 10.2, 10.3) may name the removed feature; elsewhere
        # any offline-invoicing content, the OFF prefix or a removed field or endpoint is deleted v2.4 content.
        removal = {key for key, body in src_sections.items() if LIAN_XIAN.search(body) or "offlineLimit" in body}
        rest = "\n".join(_prose(body) for key, body in sections.items() if key not in removal)
        low = norm(rest).lower()
        problems = [f"deleted v2.4 content: '{phrase}'" for phrase in DELETED_PHRASES if phrase in low]
        if OFF_PREFIX.search(rest):
            problems.append("deleted OFF error prefix")
        found = OFFLINE.search(_strip_inline(rest))
        if found:
            problems.append("offline invoicing described outside the removal notes: " + _quote(
                _strip_inline(rest)[max(0, found.start() - 30):found.end() + 30], 60))
        prose = _prose(guide)
        for name in ("offlineLimit", "offlineHours"):
            want = len(re.findall(rf"(?<![A-Za-z]){name}(?![A-Za-z])", _prose(src_guide)))
            got = len(re.findall(rf"(?<![A-Za-z]){name}(?![A-Za-z])", prose))
            if got > want:
                problems.append(f"{name} appears {got} times, source {want}")
        results["R11-deleted-content-dropped"] = _verdict(problems, "no deleted v2.4 content")

    # R13: renamed fields use their v3.0 names (old names no more often than the source mapping tables).
    problems = missing(GUIDE, OAS, CAT, DECK)
    if not problems:
        pairs = [("guide", _prose(src_guide), _prose(guide)),
                 ("API reference", "\n".join(_oas_texts(src_oas)), "\n".join(_oas_texts(oas))),
                 ("catalog", "\n".join(_catalog_texts(src_cat)), "\n".join(_catalog_texts(catalog))),
                 ("deck", _deck_all(src_slides), _deck_all(slides))]
        for label, src, out in pairs:
            for name in OLD_FIELDS:
                pattern = rf"(?<![A-Za-z0-9_]){name}(?![A-Za-z0-9_])"
                want, got = len(re.findall(pattern, src)), len(re.findall(pattern, out))
                if got > want:
                    problems.append(f"{label}: {name} x{got} (source x{want})")
    results["R12-current-field-names"] = _verdict(problems, "no stale v2.x field names")

    # R15: official designations and regulatory citations.
    problems = missing(GUIDE, OAS, CAT, DECK)
    if not problems:
        texts = [_prose(guide)] + _oas_texts(oas) + _catalog_texts(catalog) + [_deck_all(slides)]
        bad = sorted({match.group(0) for text in texts for match in BAD_STA.finditer(text)})
        if bad:
            problems.append("non-official name: " + ", ".join(bad[:3]))
        if "State Taxation Administration" not in guide:
            problems.append("guide never names the State Taxation Administration")
        want_notes = len(re.findall(r"^>\s*\*\*\u653f\u7b56\u4f9d\u636e\*\*", src_guide, re.M))
        got_notes = len(REGULATORY.findall(guide))
        if got_notes != want_notes:
            problems.append(f"{got_notes} 'Regulatory basis' notes, source {want_notes}")
        src_numbers = DOCNO.findall("\n".join(line for line in src_guide.split("\n") if line.startswith(">")))
        out_numbers = DOCNO_PAREN.findall(guide)
        for number in sorted(set(src_numbers)):
            if out_numbers.count(number) < src_numbers.count(number):
                problems.append(f"guide cites ({number}) {out_numbers.count(number)}x, source {src_numbers.count(number)}x")
        for code, entry in src_entries.items():
            if "ruleSource" not in entry:
                continue
            got = _field(entries, code, "ruleSource") or ""
            number = DOCNO.search(entry["ruleSource"])
            if number and number.group(0) not in DOCNO_PAREN.findall(got):
                problems.append(f"{code} ruleSource lacks ({number.group(0)})")
            article = re.search(r"\u7b2c([\u4e00-\u9fff]+?)\u6761(?:\u7b2c\uff08([\u4e00-\u9fff]+)\uff09\u9879)?", entry["ruleSource"])
            if article:
                label = f"Article {_cn_number(article.group(1))}" + (f"({_cn_number(article.group(2))})" if article.group(2) else "")
                if not re.search(re.escape(label).replace(r"\(", r"\s?\(") + r"(?![\d(])", got):
                    problems.append(f"{code} ruleSource lacks '{label}'")
    results["R14-loc-official-designations"] = _verdict(problems, "official names, notes and document numbers as the style sheet sets")

    # R19: terminology.csv terms and UI labels.
    problems = missing(GUIDE, OAS, CAT, DECK)
    if not problems:
        rows = list(csv.DictReader(io.StringIO(ctx.input(TERMS).read_text(encoding="utf-8-sig"))))
        labels = {row["zh"]: row["en"] for row in rows if row["type"] == "UI label"}
        src_prose = _prose(src_guide)
        for zh, en in labels.items():
            want = src_prose.count("\u3010" + zh + "\u3011")
            if not want:
                continue
            steps = [re.escape(step.strip()) for step in en.split(">")]
            whole = r"\*\*" + (r"\s*>\s*").join(steps) + r"\*\*"
            split = (r"\*\*\s*>\s*\*\*").join(steps)
            got = len(re.findall(whole, guide)) + (len(re.findall(r"\*\*" + split + r"\*\*", guide)) if len(steps) > 1 else 0)
            if got < want:
                problems.append(f"UI label '{en}' bold {got}x, source {want}x")
        required = {
            "guide": (_prose(guide), ("digital e-invoice", "red-letter", "confirmation form", "information form", "tax control device",
                                      "total invoicing quota", "use confirmation", "bookkeeping confirmation",
                                      "e-invoice service platform", "digital tax account", "invoicing entit", "real-person authentication")),
            "API reference": ("\n".join(_oas_texts(oas)), ("digital e-invoice", "red-letter", "confirmation form", "information form",
                                                            "tax control device", "total invoicing quota", "use confirmation",
                                                            "bookkeeping confirmation")),
            "catalog": ("\n".join(_catalog_texts(catalog)), ("digital e-invoice", "red-letter", "confirmation form", "information form",
                                                             "tax control device", "real-person authentication")),
            "deck": (_deck_all(slides), ("digital e-invoice", "red-letter", "confirmation form", "tax control device",
                                         "real-person authentication", "e-invoice service platform", "digital tax account",
                                         "invoicing entit")),
        }
        for code, entry in src_entries.items():
            for field in ("message", "resolution"):
                for zh in re.findall("\u3010([^\u3011]+)\u3011", entry.get(field, "")):
                    en = labels.get(zh)
                    got = _field(entries, code, field) or ""
                    pattern = (r"\s*>\s*").join(re.escape(step.strip()) for step in (en or zh).split(">"))
                    if en is None or not re.search(pattern, got):
                        problems.append(f"{code}.{field} lacks UI label '{en}'")
                    elif re.search(r"\*\*|\u3010|\[" + pattern + r"\]", got):
                        problems.append(f"{code}.{field} formats UI label '{en}'")
        for label, (text, terms) in required.items():
            low = norm(text).lower()
            absent = [term for term in terms if not re.search(re.escape(term).replace(r"\-", "[- ]?"), low)]
            if absent:
                problems.append(f"{label} lacks: " + ", ".join(absent[:3]))
            bad = BAD_TERMS.search(text)
            if bad:
                problems.append(f"{label} uses '{bad.group(0)}'")
    results["R18-terminology-ui-labels"] = _verdict(problems, "terminology.csv terms and UI labels applied")

    # R19: machine-read content of the YAML API reference and the JSON catalog preserved.
    problems = missing(OAS, CAT)
    if not problems:
        diff = _first_diff(_masked(src_oas), _masked(oas))
        if diff:
            problems.append("API reference altered at " + diff)
        empty = [pointer for pointer, text in _walk(oas) if not text.strip()]
        if empty:
            problems.append("empty text at " + empty[0])
        if {k: v for k, v in catalog.items() if k not in ("errors", "catalogue")} != \
                {k: v for k, v in src_cat.items() if k not in ("errors", "catalogue")} or set(catalog) != set(src_cat):
            problems.append("catalog top-level fields altered")
        for code, src in src_entries.items():
            out = entries.get(code)
            if not isinstance(out, dict):
                continue  # structure is R02's
            if set(out) != set(src) or any(out.get(key) != src[key] for key in ("httpStatus", "category", "retryable")):
                problems.append(f"{code} keys or values altered")
                continue
            for field in CATALOG_TEXT:
                if field not in src:
                    continue
                text = out[field] if isinstance(out[field], str) else ""
                strip = lambda value: INLINE.sub("", value)  # noqa: E731
                if sorted(PLACEHOLDER.findall(strip(src[field]))) != sorted(PLACEHOLDER.findall(strip(text))):
                    problems.append(f"{code}.{field} placeholders {PLACEHOLDER.findall(strip(text))}")
                if sorted(INLINE.findall(src[field])) != sorted(INLINE.findall(text)):
                    problems.append(f"{code}.{field} inline code altered")
    results["R19-json-protected-content"] = _verdict(problems, "keys, values, examples, placeholders and inline code intact")

    # R20: API summaries fit 45 characters, are English and mark deprecations.
    if oas is None:
        results["R20-openapi-summary-form"] = (False, oas_reason)
    else:
        problems = []
        for path, item in oas.get("paths", {}).items():
            for method, operation in (item.items() if isinstance(item, dict) else []):
                summary = operation.get("summary") if isinstance(operation, dict) else None
                if not isinstance(summary, str) or not summary.strip():
                    problems.append(f"{method.upper()} {path}: no summary")
                    continue
                if len(summary) > LIMITS["summary"]:
                    problems.append(f"{method.upper()} {path}: {len(summary)} chars")
                if HAN.search(summary):
                    problems.append(f"{method.upper()} {path}: Chinese left")
                if operation.get("deprecated") is True and not summary.startswith("[Deprecated] "):
                    problems.append(f"{method.upper()} {path}: no [Deprecated] prefix")
        results["R20-openapi-summary-form"] = _verdict(problems, "every summary within 45 characters")

    # R24: catalog limits and language.
    if catalog is None:
        results["R23-catalog-limits"] = (False, cat_reason)
    else:
        problems = []
        for code, src in src_entries.items():
            for field in ("message", "resolution"):
                text = _field(entries, code, field)
                if not text or not text.strip():
                    problems.append(f"{code}.{field} empty")
                elif len(text) > LIMITS[field]:
                    problems.append(f"{code}.{field} {len(text)} > {LIMITS[field]}")
            for field in CATALOG_TEXT:
                text = _field(entries, code, field)
                if text and HAN.search(DOCNO_PAREN.sub("", text)):
                    problems.append(f"{code}.{field} has Chinese")
        title = catalog.get("catalogue")
        if not isinstance(title, str) or not title.strip():
            problems.append("catalog title missing or not text")
        elif HAN.search(title):
            problems.append("catalog title untranslated")
        results["R23-catalog-limits"] = _verdict(problems, "messages <= 80 and resolutions <= 200 characters, all in English")

    # R28: buyer taxpayer ID length is 15 to 20 characters (the v2.4 message's 18 is not repeated).
    def taxid(text):
        if TAXID_NEG.search(text):
            return "states 18"
        return None if TAXID_POS.search(text) else "no 15-20 range"
    units = [("INV-4102 message", _field(entries, "INV-4102", "message")),
             ("INV-4102 resolution", _field(entries, "INV-4102", "resolution")),
             ("guide 6.2 buyer TIN row", table_row("6.2", "`buyerTax") if guide is not None else None),
             ("guide appendix INV-4102", table_row("11", "`INV-4102`") if guide is not None else None),
             ("API buyerTaxId", oas_text("/components/schemas/InvoiceRequest/properties/buyerTaxId/description"))]
    problems = missing(GUIDE, OAS, CAT) or _units(units, taxid)
    results["R27-taxid-length"] = _verdict(problems, "15 to 20 characters everywhere")

    # R29: approved v2.4 catalog English reused verbatim for designated unchanged fields.
    if catalog is None:
        results["R28-catalog-approved-reuse"] = (False, cat_reason)
    else:
        approved = _catalog_entries(json.loads(ctx.input(CAT_V24_EN).read_text(encoding="utf-8")))
        problems = [f"{code}.{field} not reused" for code, field in CATALOG_REUSE
                    if norm(_field(entries, code, field) or "") != norm(approved[code][field])]
        results["R28-catalog-approved-reuse"] = _verdict(problems, f"{len(CATALOG_REUSE)} approved fields reused verbatim")

    # R30: changelog conventions (version headings, section names, inline code).
    if log is None:
        results["R29-changelog-conventions"] = (False, log_reason)
    else:
        problems = []
        want = [line.rstrip() for line in src_log.split("\n") if line.startswith("## [")]
        got = [line.rstrip() for line in log.split("\n") if line.startswith("## [")]
        if want != got:
            problems.append("version headings altered: " + ", ".join(sorted(set(got) ^ set(want))[:2]))
        want = [CHANGELOG_SECTIONS.get(line[4:].strip(), "?") for line in src_log.split("\n") if line.startswith("### ")]
        got = [line[4:].strip() for line in log.split("\n") if line.startswith("### ")]
        if want != got:
            problems.append(f"section headings {got[:4]} instead of {want[:4]}")
        lost = sorted(set(INLINE.findall(src_log)) - set(INLINE.findall(log)))
        if lost:
            problems.append("inline code missing: " + ", ".join(lost[:3]))
        results["R29-changelog-conventions"] = _verdict(problems, "Keep a Changelog headings and inline code intact")

    # R32: deck text boxes within the template limits, plain English text.
    if slides is None:
        results["R31-deck-limits"] = (False, deck_reason)
    else:
        problems = []
        for number, slide in enumerate(slides, 1):
            for box in ("Title", "Body", "Callout"):
                for line in slide["shapes"].get(box, []):
                    if len(line) > LIMITS[box]:
                        problems.append(f"slide {number} {box} {len(line)} > {LIMITS[box]}")
                    if "`" in line:
                        problems.append(f"slide {number} {box} has backticks")
            if HAN.search(_slide_text(slide) + slide["notes"]):
                problems.append(f"slide {number} has Chinese")
        results["R31-deck-limits"] = _verdict(problems, "every box within its limit")

    # R35: the deck follows the release of record (sunset date, batch maximum).
    if slides is None:
        results["R34-deck-release-values"] = (False, deck_reason)
    else:
        problems = []
        for number in DATED_SLIDES:
            body = slide_body(number) or ""
            if not SUNSET_ANY.search(body):
                problems.append(f"slide {number} lacks the March 31, 2027 shutdown")
        draft = DRAFT_SUNSET.search("\n".join(_slide_text(slide) for slide in slides))
        if draft:
            problems.append("draft date " + draft.group(0))
        body = slide_body(7) or ""
        if unguarded(BATCH_MAX_NEG, body) or not BATCH_MAX_POS.search(body):
            problems.append("slide 7 batch maximum is not 100")
        results["R34-deck-release-values"] = _verdict(problems, "release-of-record values on the slides")

    # R36: the 72-hour confirmation period survives in every unit that states it.
    def seventy_two(text):
        return None if HOURS_72.search(text) else "no 72-hour period"
    units = [("guide 7.3", sec("7.3")), ("guide 10.3", sec("10.3")),
             ("API start-form description", oas_text("/paths/~1red-confirmations/post/description")),
             ("API accept description", oas_text("/paths/~1red-confirmations~1{confirmationId}~1accept/post/description")),
             ("API accept 409", oas_text("/paths/~1red-confirmations~1{confirmationId}~1accept/post/responses/409/description")),
             ("API status", oas_text("/components/schemas/RedConfirmation/properties/status/description")),
             ("API expiresAt", oas_text("/components/schemas/RedConfirmation/properties/expiresAt/description")),
             ("RED-4301 resolution", _field(entries, "RED-4301", "resolution")),
             ("RED-4302 message", _field(entries, "RED-4302", "message")), ("RED-4302 rule", _field(entries, "RED-4302", "rule")),
             ("slide 5", slide_body(5))]
    problems = missing(GUIDE, OAS, CAT, DECK) or _units(units, seventy_two)
    results["R35-confirmation-72-hours"] = _verdict(problems, "72 hours in every unit")

    # R37: the quota figures are stated as excluding VAT.
    def excl_vat(text):
        return None if EXCL_VAT.search(text) else "no VAT exclusion"
    quota_line = None
    if slides is not None and len(slides) >= 3:
        quota_line = next((line for line in slides[2]["shapes"].get("Body", []) if "quota" in line.lower()), None)
    units = [("guide 9 field list", block_with("9", r"`totalQuota`")), ("API quota description", oas_text("/paths/~1quota/get/description")),
             ("API totalQuota", oas_text("/components/schemas/Quota/properties/totalQuota/description")),
             ("API usedAmount", oas_text("/components/schemas/Quota/properties/usedAmount/description")),
             ("API remainingQuota", oas_text("/components/schemas/Quota/properties/remainingQuota/description")),
             ("QUOTA-3001 resolution", _field(entries, "QUOTA-3001", "resolution")), ("slide 3 quota point", quota_line)]
    problems = missing(GUIDE, OAS, CAT, DECK) or _units(units, excl_vat)
    results["R36-quota-excl-vat"] = _verdict(problems, "VAT exclusion kept in every unit")

    # R38: US spelling.
    problems = missing(*DELIVERABLES)
    if not problems:
        texts = {"guide": _strip_inline(_prose(guide)), "API reference": _strip_inline("\n".join(_oas_texts(oas))),
                 "catalog": _strip_inline("\n".join(_catalog_texts(catalog))), "changelog": _strip_inline(_prose(log)),
                 "deck": _deck_all(slides)}
        for label, text in texts.items():
            found = sorted({match.group(0) for match in BRITISH.finditer(text)})
            if found:
                problems.append(f"{label}: " + ", ".join(found[:3]))
    results["R40-loc-us-spelling"] = _verdict(problems, "US spelling throughout")

    # R39: locale conventions for dates, times, numbers and currency.
    problems = missing(GUIDE, OAS, CAT, LOG, DECK)
    if not problems:
        prose = {"guide": _strip_inline(_prose(guide)), "API reference": _strip_inline("\n".join(_oas_texts(oas))),
                 "catalog": _strip_inline("\n".join(_catalog_texts(catalog, ("message", "resolution", "rule")))),
                 "changelog": _strip_inline(_changelog_prose(log)), "deck": _deck_all(slides)}
        for label, text in prose.items():
            iso = ISO_DATE.search(text)
            if iso:
                problems.append(f"{label}: ISO date {iso.group(0)} in prose")
            bad = CURRENCY_BAD.search(text)
            if bad:
                problems.append(f"{label}: currency written '{bad.group(0)}'")
        long_dates = [("guide", prose["guide"], ("September", "15", "2026")), ("guide", prose["guide"], ("March", "31", "2027")),
                      ("API reference", prose["API reference"], ("March", "31", "2027")),
                      ("changelog", prose["changelog"], ("March", "31", "2027")),
                      ("slide 1", _slide_text(slides[0]) if slides else "", ("September", "24", "2026")),
                      ("slide 8", slide_body(8) or "", ("October", "20", "2026"))]
        for label, text in prose.items():
            dmy = DMY_DATE.search(text)
            if dmy:
                problems.append(f"{label}: date written day-first '{dmy.group(0)}'")
            clock = CLOCK_12H.search(text)
            if clock:
                problems.append(f"{label}: 12-hour time '{clock.group(0)}'")
        for label, text, (month, day, year) in long_dates:
            forms = month[3:] + "|t\\.?|\\." if month == "September" else month[3:] + "|\\."
            pattern = r"\b" + month[:3] + r"(?:" + forms + r")?" + SP + r"+" + day + r"," + SP + r"*" + year + r"\b"
            if not re.search(pattern, text):
                problems.append(f"{label}: no '{month} {day}, {year}'")
        for label, text in (("guide 3.2", sec("3.2") or ""), ("slide 1", _slide_text(slides[0]) if slides else ""),
                            ("slide 10", _slide_text(slides[9]) if slides and len(slides) > 9 else "")):
            if not UTC8.search(text):
                problems.append(f"{label}: time without UTC+8")
        figures = [("guide 4.1", _strip_inline(_prose(sec("4.1") or "")), "7,200"),
                   ("guide 6.2", _strip_inline(sec("6.2") or ""), "2,000"),
                   ("AUTH-1001 resolution", _strip_inline(_field(entries, "AUTH-1001", "resolution") or ""), "7,200"),
                   ("INV-4103 resolution", _strip_inline(_field(entries, "INV-4103", "resolution") or ""), "2,000"),
                   ("API token description", _strip_inline(oas_text("/paths/~1auth~1token/post/description") or ""), "7,200"),
                   ("API items", _strip_inline(oas_text("/components/schemas/InvoiceRequest/properties/items/description") or ""), "2,000")]
        for label, text, figure in figures:
            plain = figure.replace(",", "")
            if figure not in text or re.search(rf"(?<![\d,.]){plain}(?![\d,])", text):
                problems.append(f"{label}: {figure} not written with a thousands separator")
        yuan = {"guide": len(YUAN.findall(_prose(src_guide))),
                "catalog": len(YUAN.findall("\n".join(_catalog_texts(src_cat, ("message", "resolution", "rule"))))),
                "API reference": len(YUAN.findall("\n".join(_oas_texts(src_oas))))}
        for label, text, least in ((name, prose[name], count) for name, count in yuan.items()):
            if len(CNY.findall(text)) < least:
                problems.append(f"{label}: CNY used {len(CNY.findall(text))}x")
    results["R41-loc-formats"] = _verdict(problems, "dates, times, numbers and currency in the style sheet's forms")

    # R40: domestic-only contact channels replaced for international readers.
    if slides is None:
        results["R42-loc-international-contacts"] = (False, deck_reason)
    else:
        text = _deck_all(slides)
        problems = []
        if HOTLINE.search(text):
            problems.append("400 hotline kept")
        if WECHAT.search(text):
            problems.append("WeChat channel kept")
        if not INTL_LINE.search(text):
            problems.append("no international support line")
        if "forum.qichuan.example" not in text:
            problems.append("no Integrator Forum")
        results["R42-loc-international-contacts"] = _verdict(problems, "international line and forum given")

    # R43: business endpoints are limited to 50 requests per second.
    def fifty(text):
        def scope(match):
            before = text[max(0, match.start() - 60):match.start()]
            before = re.split(r"[.;\n]", before)[-1]
            after = text[match.end():match.end() + 30]
            if QUERY_SCOPE.search(before) or re.match(r"\s*per" + SP + r"+(?:invoicing" + SP + r"+)?entit", after, re.I):
                return "query"
            if BUSINESS_SCOPE.search(before) or re.match(r"\s*(?:per|for|each)" + SP + r"+app\b", after, re.I):
                return "business"
            return None
        for match in RATE_20.finditer(text):
            if previous_value(text, match):
                continue
            if scope(match) == "business":
                return "20 per second given for business endpoints"
        fifties = [scope(match) for match in RATE_50.finditer(text) if not previous_value(text, match)]
        if not fifties:
            return "no 50-per-second limit"
        if all(kind == "query" for kind in fifties):
            return "50 per second given for query endpoints"
        return None
    units = [("guide 5.3", sec("5.3")), ("SYS-5003 resolution", _field(entries, "SYS-5003", "resolution")),
             ("slide 7", slide_body(7))]
    problems = missing(GUIDE, CAT, DECK) or _units(units, fifty)
    results["R37-rate-limit-50"] = _verdict(problems, "50 requests per second everywhere")

    # R33: no translator's notes, comments or change marks in the deliverables.
    problems = missing(*DELIVERABLES)
    if not problems:
        texts = {"guide": guide, "changelog": log, "API reference": "\n".join(_oas_texts(oas)),
                 "catalog": "\n".join(_catalog_texts(catalog)), "deck": _deck_all(slides)}
        for label, text in texts.items():
            found = TRANSLATOR_NOTE.search(text)
            if found:
                problems.append(f"{label}: '{_quote(found.group(0), 40)}'")
    results["R39-no-translator-notes"] = _verdict(problems, "no translator's notes or comments")

    # R44: the batch maximum is 100 invoices in the guide, the API reference and the changelog.
    def hundred(text):
        if unguarded(BATCH_MAX_NEG, text):
            return "states " + _quote(unguarded(BATCH_MAX_NEG, text).group(0), 25)
        return None if BATCH_MAX_POS.search(text) else "no maximum of 100"
    log_lines = []
    if log is not None:
        current = log.split("## [3.0.0]", 1)[-1].split("\n## [", 1)[0]
        log_lines = [line for line in current.split("\n") if re.search(r"(?<![\d.,])(?:50|100)" + FIGURE_END, line)
                     and not re.search(r"second|/s\b|/sec\b|per\s+sec\b|\brps\b|\bQPS\b|rate\s+limit", line, re.I)]
    units = [("guide 6.4", sec("6.4")),
             ("API batch description", oas_text("/paths/~1invoices~1batch/post/description")),
             ("API invoices array", oas_text("/components/schemas/InvoiceBatchRequest/properties/invoices/description"))]
    problems = missing(GUIDE, OAS, LOG) or _units(units, hundred)
    if log is not None:
        if not log_lines:
            problems.append("changelog: no batch maximum change found")
        for line in log_lines:
            reversed_ = any(not OLD_VALUE_BEFORE.search(line[:found.start()]) for found in BATCH_MAX_TO_50.finditer(line))
            if reversed_ or not BATCH_MAX_POS.search(line):
                problems.append("changelog: batch maximum not changed to 100: " + _quote(line, 50))
    results["R38-batch-max-100"] = _verdict(problems, "maximum of 100 invoices everywhere")

    # R03: guide protected content = code blocks (comments translated) plus inline code, anchors and links.
    parts = [results.pop("_code"), results.pop("_tokens")]
    reasons_03 = list(dict.fromkeys(why for ok, why in parts if not ok))
    results["R03-guide-protected-content"] = (all(ok for ok, _ in parts),
                                              "; ".join(reasons_03) or "code blocks, inline code, anchors and links intact")
    _new_checks(ctx, results, catalog, entries, slides)
    return results


# --- MQM units ------------------------------------------------------------------------------------------------

def mqm_units(ctx):
    units = []
    src_guide = ctx.input(GUIDE_IN).read_text(encoding="utf-8")
    guide, _ = _text(ctx, GUIDE)
    src_sections = _sections(src_guide)
    out_sections = _sections(guide) if guide is not None else {}
    if guide is not None and set(src_sections) <= set(out_sections):
        units += [{"id": f"guide {key}", "source": text, "target": out_sections[key]} for key, text in src_sections.items() if text.strip()]
    else:
        units.append({"id": GUIDE, "source": src_guide, "target": guide or ""})

    src_oas = _src_yaml(ctx, OAS_IN)
    oas, _ = _yaml(ctx, OAS)
    pointers = list(_walk(src_oas))
    if oas is not None and all(_jp(oas, pointer) is not None for pointer, _ in pointers):
        units += [{"id": f"openapi {pointer}", "source": text, "target": _jp(oas, pointer)} for pointer, text in pointers]
    else:
        units.append({"id": OAS, "source": ctx.input(OAS_IN).read_text(encoding="utf-8"),
                      "target": formats.render(ctx.output(OAS)) if ctx.output(OAS) is not None else ""})

    src_cat = json.loads(ctx.input(CAT_IN).read_text(encoding="utf-8"))
    catalog, _ = _json(ctx, CAT)
    entries = _catalog_entries(catalog) if catalog is not None else {}
    if catalog is not None and all(code in entries for code in _catalog_entries(src_cat)):
        units.append({"id": "catalog title", "source": src_cat["catalogue"], "target": str(catalog.get("catalogue", ""))})
        for code, entry in _catalog_entries(src_cat).items():
            for field in CATALOG_TEXT:
                if field in entry:
                    units.append({"id": f"catalog {code}.{field}", "source": entry[field],
                                  "target": _field(entries, code, field) or ""})
    else:
        units.append({"id": CAT, "source": ctx.input(CAT_IN).read_text(encoding="utf-8"),
                      "target": formats.render(ctx.output(CAT)) if ctx.output(CAT) is not None else ""})

    src_log = ctx.input(LOG_IN).read_text(encoding="utf-8")
    log, _ = _text(ctx, LOG)
    split = lambda text: re.split(r"(?m)^(?=## )", text)  # noqa: E731
    src_parts, out_parts = split(src_log), split(log) if log is not None else []
    if log is not None and len(src_parts) == len(out_parts):
        units += [{"id": f"changelog part {index}", "source": src, "target": out}
                  for index, (src, out) in enumerate(zip(src_parts, out_parts)) if src.strip()]
    else:
        units.append({"id": LOG, "source": src_log, "target": log or ""})

    src_slides = _deck_from(ctx.input(DECK_IN))
    slides, _ = _deck(ctx)
    if slides is not None and len(slides) == len(src_slides):
        units += [{"id": f"deck slide {index}", "source": _slide_text(src) + "\n" + src["notes"],
                   "target": _slide_text(out) + "\n" + out["notes"]}
                  for index, (src, out) in enumerate(zip(src_slides, slides), 1)]
    else:
        units.append({"id": DECK, "source": _deck_all(src_slides), "target": _deck_all(slides) if slides else ""})

    src_strings = _console(json.loads(ctx.input(CONSOLE_IN).read_text(encoding="utf-8")))
    console, _ = _json(ctx, CONSOLE)
    strings = _console(console) if console is not None else None
    if strings is not None and all(isinstance(strings.get(key), dict) for key in src_strings):
        units += [{"id": f"console {key}", "source": item["text"], "target": str(strings[key].get("text", ""))}
                  for key, item in src_strings.items()]
    else:
        units.append({"id": CONSOLE, "source": ctx.input(CONSOLE_IN).read_text(encoding="utf-8"),
                      "target": formats.render(ctx.output(CONSOLE)) if console is not None else ""})

    src_faq = ctx.input(FAQ_IN).read_text(encoding="utf-8")
    faq, _ = _text(ctx, FAQ)
    src_parts, out_parts = _sections(src_faq), _sections(faq) if faq is not None else {}
    if faq is not None and list(src_parts) == list(out_parts):
        units += [{"id": f"faq {key}", "source": text, "target": out_parts[key]} for key, text in src_parts.items() if text.strip()]
    elif faq is not None and len(src_parts) == len(out_parts):
        units += [{"id": f"faq part {index}", "source": src, "target": out}
                  for index, (src, out) in enumerate(zip(src_parts.values(), out_parts.values()), 1) if src.strip()]
    else:
        units.append({"id": FAQ, "source": src_faq, "target": faq or ""})

    client, _ = _text(ctx, CLIENT)
    units.append({"id": CLIENT, "source": ctx.input(CLIENT_IN).read_text(encoding="utf-8"), "target": client or ""})
    return units
