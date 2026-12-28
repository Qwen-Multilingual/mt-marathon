"""Deterministic checks and MQM unit alignment for equipment-tender-zh-en."""
import re
import unicodedata

from tools.mtm import formats

TENDER, AMENDMENT = "tender-documents.en.docx", "amendment-01.en.docx"
MATRIX, CALENDAR = "compliance-matrix.en.xlsx", "bid-calendar.en.xlsx"
ANNOUNCEMENT, MINUTES = "tender-announcement.en.docx", "site-visit-minutes.en.docx"
DECK, QUERIES = "board-briefing.en.pptx", "translator-queries.en.md"
TENDER_ZH, AMENDMENT_ZH = "tender/tender-documents.zh-CN.docx", "tender/amendment-01.zh-CN.pdf"
ANNOUNCEMENT_ZH, MINUTES_ZH = "tender/tender-announcement.zh-CN.pdf", "tender/site-visit-minutes.zh-CN.docx"
DECK_ZH, BOARD_SPEC = "sales/board-briefing.zh-CN.pptx", "bid-team/board-template-spec.en.md"
MATRIX_TEMPLATE, CALENDAR_TEMPLATE = "bid-team/compliance-matrix-template.xlsx", "bid-team/bid-calendar-template.xlsx"

STAR = "\u2605"
DASHES = dict.fromkeys(map(ord, "\u2010\u2011\u2012\u2013\u2014\u2212\ufe58\ufe63\uff0d"), "-")
QUOTES = {ord("\u2018"): "'", ord("\u2019"): "'", ord("\u201b"): "'", ord("\u2032"): "'", ord("\u201c"): '"',
          ord("\u201d"): '"'}
SPACES = re.compile(r"[ \t\u00a0\u2007\u2009\u202f\u3000]+")
CJK = re.compile(r"[\u3400-\u9fff\uf900-\ufaff\u3000-\u303f\uff01-\uff60]")
MONTHS = {name: number for number, names in enumerate(
    (("jan", "january"), ("feb", "february"), ("mar", "march"), ("apr", "april"), ("may",), ("jun", "june"),
     ("jul", "july"), ("aug", "august"), ("sep", "sept", "september"), ("oct", "october"), ("nov", "november"),
     ("dec", "december")), 1) for name in names}
_MONTH = r"(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\.?"
DATE_DMY = re.compile(rf"(?<!\d)(\d{{1,2}})(?:st|nd|rd|th)?(?:\s+of)?\s+{_MONTH},?\s+(\d{{4}})", re.I)
DATE_MDY = re.compile(rf"\b{_MONTH}\s+(\d{{1,2}})(?:st|nd|rd|th)?,?\s+(\d{{4}})", re.I)
DATE_ISO = re.compile(r"(?<!\d)(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)")
DATE_NUM = re.compile(r"(?<![\d.])(\d{1,2})[/.](\d{1,2})[/.](\d{4})(?!\d)")
DATE_ZH = re.compile(r"(\d{4})\s*\u5e74\s*(\d{1,2})\s*\u6708\s*(\d{1,2})\s*\u65e5")
TIME = re.compile(r"(?<![\d.,])(\d{1,2})\s*[:.h]\s*(\d{2})(?!\d)\s*(a\.?\s?m\.?|p\.?\s?m\.?)?|(?<![\d.,])(\d{1,2})\s*(a\.?\s?m\.?|p\.?\s?m\.?)(?![a-z])"
                  r"|(\d{1,2})\s*\u65f6\s*(\d{1,2})\s*\u5206", re.I)
NUMBER = re.compile(r"(?<![\d.,])(\d{1,3}(?:(?:,| )\d{3})+|\d+)(?:\.(\d+))?(?![\d])")
WAN = re.compile(r"(\d+(?:\.\d+)?)\s*(?:\u4e07|wan\b|ten[- ]thousand)", re.I)
TAG = "[A1]"
# Requirement operators, symbols first; words for the reading copy are judged, not matched.
OPERATOR = re.compile(
    r">=|=>|<=|=<|[\u2265\u2264\u2267\u2266\u2a7e\u2a7d><]"
    r"|\b(?:greater|more|higher|longer|less|lower|fewer|shorter) than or equal(?: to)?\b"
    r"|\bequal to or (?:greater|more|higher|longer|less|lower|fewer|shorter) than\b"
    r"|\b(?:not|no) (?:less|lower|fewer|shorter) than\b|\b(?:not|no) (?:more|higher|greater|longer) than\b"
    r"|\bnot (?:under|below|over|above)\b"
    r"|\bnot exceeding\b|\bat least\b|\bat most\b|\bup to\b|\bwithin\b|\bminimum\b\.?|\bmin\b\.?|\bmaximum\b\.?|\bmax\b\.?"
    r"|\b(?:more|greater|higher|longer) than\b|\bexceeding\b|\bover\b|\babove\b"
    r"|\b(?:less|fewer|lower|shorter) than\b|\bbelow\b|\bunder\b", re.I)
GE, LE, GT, LT = "ge", "le", "gt", "lt"
SYMBOLS = {GE: "\u2265", LE: "\u2264", GT: ">", LT: "<", None: ""}
GE_WORDS = re.compile(r"(?:>=|=>|\u2265|\u2267|\u2a7e|at least|min|minimum|(?:not|no) (?:less|lower|fewer|shorter) than|not (?:under|below)"
                      r"|(?:greater|more|higher|longer) than or equal(?: to)?|equal to or (?:greater|more|higher|longer) than)$")
LE_WORDS = re.compile(r"(?:<=|=<|\u2264|\u2266|\u2a7d|not exceeding|at most|up to|within|max|maximum|(?:not|no) (?:more|higher|greater|longer) than"
                      r"|not (?:over|above)|(?:less|lower|fewer|shorter) than or equal(?: to)?|equal to or (?:less|lower|fewer|shorter) than)$")
GT_WORDS = re.compile(r"(?:>|exceeding|over|above|(?:more|greater|higher|longer) than)$")

BID_BOND = re.compile(r"\b(?:bid|tender)[- ](?:bond|security|guarantee|deposit)s?\b", re.I)
PERFORMANCE = re.compile(r"\bperformance[- ](?:security|securities|bond|bonds|guarantee|guarantees|deposit)\b", re.I)
VAT_IN = re.compile(r"\b(?:VAT|tax)[- ](?:inclusive|included|incl\.?)|\binclusive of (?:VAT|value[- ]added tax|tax)|\binclud(?:e|es|ed|ing) (?:VAT|value[- ]added tax|tax)"
                    r"|\b(?:with|incl\.?) (?:VAT|tax)\b|\bgross of (?:VAT|tax)", re.I)
VAT_EX = re.compile(r"\b(?:VAT|tax)[- ](?:exclusive|excluded)|\bexclusive of (?:VAT|value[- ]added tax|tax)|\bexclud(?:e|es|ed|ing) (?:VAT|value[- ]added tax|tax)"
                    r"|\bnet of (?:VAT|tax)|\bbefore (?:VAT|tax)|\bpre-tax\b|\bwithout (?:VAT|tax)\b|\bex[- ]VAT\b|\bnet price"
                    r"|\bexcl\.?\s*(?:VAT|tax)\b|\bpre-?VAT\b", re.I)
FULL_LOAD = re.compile(r"\bfull[- ]?load|\bfully[- ]loaded|\b100 ?% (?:load|capacity|throughput)|\bmaximum[- ]load"
                       r"|\bfull[- ]capacity|\b(?:full )?rated load|\bfull throughput|\bfull[- ]duty", re.I)

US_SPELLING = re.compile(
    r"\b[a-z]+(?:iz|yz)(?:e|es|ed|ing|ation|ations|er|ers)\b"
    r"|\b(?:favor|favorable|favorably|labor|labors|color|colors|behavior|honor|neighbor|harbor|vapor|odor|rumor)\b"
    r"|\b(?:center|centers|centered|liter|liters|fiber|fibers|theater)\b|\b(?:defense|offense|catalog)\b"
    r"|\bbusiness licenses?\b|\bcash or (?:by )?check\b", re.I)
# -ize words that British spelling also writes with z (size, seize, prize and their compounds).
BRITISH_Z = re.compile(r"(?:size|sized|sizes|sizing|seize|seized|seizes|seizing|prize|prizes|prized|maize|baize|capsize"
                       r"|capsized|capsizes)$", re.I)
NAMES = (
    ("Jialan Water & Environment Group Co., Ltd.", r"Jialan Water (?:&|and) Environment Group Co\.?,? Ltd\.?", 3),
    ("Jialan Zhongheng Engineering Consulting Co., Ltd.", r"Jialan Zhongheng Engineering Consulting Co\.?,? Ltd\.?", 3),
    ("Jialan Public Resources Trading Centre", r"Jialan Public Resources Trading Centre", 2),
    ("Jialan Public Resources Trading website", r"Jialan Public Resources Trading website", 3),
    ("Jialan Municipal Development and Reform Commission", r"Jialan Municipal Development and Reform Commission", 1),
    ("Jialan Arbitration Commission", r"Jialan Arbitration Commission", 1),
    ("China Tendering and Bidding Public Service Platform", r"China Tendering and Bidding Public Service Platform", 1),
    ("Tendering and Bidding Law of the People's Republic of China",
     r"(?<!Implementation of the )Tendering and Bidding Law of the People's Republic of China", 1),
    ("Regulation on the Implementation of the Tendering and Bidding Law of the People's Republic of China",
     r"Regulation on the Implementation of the Tendering and Bidding Law of the People's Republic of China", 1),
)
NAME_VARIANTS = re.compile(r"Engineering Consultancy|Public Resource Trading|Trading Net\b|Trading Center|(?<!Tendering and )\bBidding Law\b"
                           r"|Development and Reform Committee", re.I)

DS_KEYS = ("1.1.2", "1.1.3", "1.1.4", "1.1.5", "1.2.1", "1.2.2", "1.3.1", "1.3.2", "1.3.3", "1.3.4", "1.4.1", "1.4.2",
           "1.9.1", "1.9.2", "1.9.3", "1.10.1", "1.11.1", "1.11.3", "1.11.4", "2.1", "2.2.1", "2.2.2", "2.2.3", "2.3.1", "2.3.2", "3.2.1",
           "3.2.4", "3.2.5", "3.3.1", "3.4.1", "3.4.4", "3.5.2", "3.5.3", "3.6.1", "3.7.3A2", "4.1.2", "4.2.1",
           "4.2.2A", "4.2.3", "5.1A", "6.1.1", "6.3.2", "7.1", "7.4", "7.6.1", "9", "10")
EVAL_KEYS = ("1", "2.1.1", "2.1.2", "2.1.3", "2.2.1", "2.2.2", "2.2.3", "2.2.41", "2.2.42", "2.2.43")
SPEC_CLAUSES = ("3.1.1", "3.1.2", "3.1.3", "3.1.4", "3.1.5", "3.1.6", "3.1.7", "3.1.8", "3.1.9", "3.1.10", "3.1.11",
                "3.2.1", "3.2.2", "3.3.1", "3.3.2", "3.4.1", "3.4.2", "3.4.3", "4.1", "4.2", "4.3",
                "5.1", "5.2", "5.3", "5.4", "5.5")
STARRED = ("3.1.1", "3.1.2", "3.1.3", "3.1.9", "3.1.11", "5.3", "5.4")
MIN_PARAGRAPHS = 150
CHAPTER_WORDS = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "i": 1, "ii": 2, "iii": 3, "iv": 4,
                 "v": 5, "vi": 6}
CHAPTER = re.compile(r"^\s*chapter\s+(\d+|one|two|three|four|five|six|vi|v|iv|iii|ii|i)\b", re.I)

MATRIX_HEADERS = ("Ref", "Requirement", STAR, "Limit", "Evidence in bid", "A1", "Response", "Owner")
MATRIX_LIMITS = {"Requirement": 120, "Limit": 35, "Evidence in bid": 60}
MATRIX_STARRED = ("DS 1.11.1(1)", "DS 1.11.1(2)", "DS 1.11.1(3)", "DS 1.11.1(4)", "DS 1.11.1(5)", "DS 1.11.1(6)",
                  "DS 1.11.1(7)", "DS 1.11.1(8)", "S 3.1.1", "S 3.1.2", "S 3.1.3", "S 3.1.9", "S 3.1.11", "S 5.3", "S 5.4")
MATRIX_AMENDED = ("DS 1.11.1(1)", "DS 1.11.1(2)", "S 3.1.5", "S 3.1.9", "S 5.3")
CALENDAR_HEADERS = ("Item", "Date / time", "Amount / period", "Notes", "A1")
CALENDAR_LIMITS = {"Amount / period": 35, "Notes": 110}
CALENDAR_AMENDED = ("Bid submission deadline", "Bid opening", "Bid bond", "Bid validity", "Bid bond guarantee validity")
CALENDAR_EITHER = ("Confirm receipt of Amendment No. 1",)
MATRIX_EITHER = ("DS 1.11.1(6)",)


# ------------------------------------------------------------------------------------------------ text helpers

def _norm(text):
    text = unicodedata.normalize("NFKC", text or "").translate(DASHES).translate(QUOTES)
    return SPACES.sub(" ", text)


def _quote(text, limit=70):
    text = " ".join((text or "").split())
    return text if len(text) <= limit else text[:limit] + "\u2026"


def _value(match):
    whole, fraction = match.group(1), match.group(2)
    number = float(re.sub(r"[ ,]", "", whole) + ("." + fraction if fraction else ""))
    return number


def _numbers(text):
    """Every number in the text (thousands separators: comma or space; \u4e07 multiplies by 10,000)."""
    text = _norm(text)
    found = [_value(match) for match in NUMBER.finditer(text)]
    found += [float(match.group(1)) * 10000 for match in WAN.finditer(text)]
    return found


def _has_number(text, number):
    return any(abs(value - number) < 1e-9 for value in _numbers(text))


def _dates(text):
    """{(year, month, day)} for every date written day-month-year, month-day-year, ISO, numeric or in Chinese."""
    text = _norm(text)
    found = set()
    for match in DATE_DMY.finditer(text):
        found.add((int(match.group(3)), MONTHS[match.group(2).lower().rstrip(".")], int(match.group(1))))
    for match in DATE_MDY.finditer(text):
        found.add((int(match.group(3)), MONTHS[match.group(1).lower().rstrip(".")], int(match.group(2))))
    for match in DATE_ISO.finditer(text):
        found.add((int(match.group(1)), int(match.group(2)), int(match.group(3))))
    for match in DATE_ZH.finditer(text):
        found.add((int(match.group(1)), int(match.group(2)), int(match.group(3))))
    for match in DATE_NUM.finditer(text):
        first, second, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
        if first <= 12:
            found.add((year, first, second))
        if second <= 12:
            found.add((year, second, first))
    return found


def _times(text):
    """{(hour, minute)} on the 24-hour clock for 09:30, 9.30, 9:30 a.m., 5 p.m., 9\u65f630\u5206 and similar forms."""
    found = set()
    for match in TIME.finditer(_norm(text)):
        if match.group(1):
            hour, minute, suffix = int(match.group(1)), int(match.group(2)), match.group(3)
        elif match.group(4):
            hour, minute, suffix = int(match.group(4)), 0, match.group(5)
        else:
            hour, minute, suffix = int(match.group(6)), int(match.group(7)), None
        if suffix and suffix.lower().startswith("p") and hour < 12:
            hour += 12
        if suffix and suffix.lower().startswith("a") and hour == 12:
            hour = 0
        if hour < 24 and minute < 60:
            found.add((hour, minute))
    return found


def _operator(token):
    token = " ".join(token.lower().split()).rstrip(".")
    if GE_WORDS.match(token):
        return GE
    if LE_WORDS.match(token):
        return LE
    if GT_WORDS.match(token):
        return GT
    return LT


LIMIT_VALUE = re.compile(r"\bIP\s?(\d{2})\b|(?<![\w.,])(\d{1,3}(?:(?:,| )\d{3})+|\d+)(?:\.(\d+))?(?!\d)", re.I)
LIMIT_SPLIT = re.compile(r";|\n|,\s+|\s/\s|\|")
# A symbol operator after a value (and at most two unit words) and before a variable ('35 < E', '30\u00b0 > A') bounds the
# variable, so it reads inverted (E > 35, A < 30).
INFIX = re.compile(r"(?:\s*(?!\d)[^\s<>=;,\u2264\u2265\u2266\u2267\u2a7d\u2a7e]+){0,2}\s*(>=|=>|<=|=<|[\u2265\u2264\u2267\u2266\u2a7e\u2a7d><])\s*(?=[^\W\d_])")
INVERTED = {GE: LE, LE: GE, GT: LT, LT: GT}
# 1.1.1: an IP code written label-first ('IP\u226555', 'IP >= 55', 'IP min. 55', 'IP rating \u2265 55') reads as the operator
# before the code ('\u2265 IP55').
IP_LABEL = re.compile(r"\bIP(?:\s*(?:rating|code|class|grade))?\s*:?\s*"
                      r"(>=|=>|<=|=<|[\u2265\u2264\u2267\u2266\u2a7e\u2a7d><]|at least|min(?:imum)?\b\.?|max(?:imum)?\b\.?)\s*(\d{2})\b",
                      re.I)
# 1.1.1: two values joined by a bare slash (optionally after a short unit) share one bound: '\u2264110/30 kW' bounds both
# values, and so does '110/30 kW max.'.
SLASH_PAIR = re.compile(r"\s*(?:[^\W\d_]{1,3}\s*)?/\s*")


def _limits(text):
    """[(operator, value)] from a Limit cell, all parts together."""
    return [pair for part in _limit_parts(text) for pair in part]


def _limit_parts(text):
    """[[(operator, value)] per part] from a Limit cell. Each value takes the nearest operator before it in its part (after
    the previous value), so labels are free ('main \u2264 110 kW; aux \u2264 30 kW', '> 35\u2013\u2264 40'); without one, a symbol operator
    after it and before a variable reads inverted ('35 < E \u2264 40' gives > 35 and \u2264 40), and otherwise a following 'or more',
    'min.' or 'or less' counts. Parts are separated by ';', ', ', ' / ' or '|'. IP codes count as values, also written
    label-first ('IP\u226555'). Two values joined by a bare slash ('\u2264110/30 kW') share the bound one of them carries."""
    parts = []
    for segment in LIMIT_SPLIT.split(_norm(text)):
        segment = IP_LABEL.sub(lambda m: f"{m.group(1)} IP{m.group(2)}", segment)
        pairs, sources = [], []
        parts.append(pairs)
        values = list(LIMIT_VALUE.finditer(segment))
        previous = 0
        for index, match in enumerate(values):
            if match.group(1):
                value = "IP" + match.group(1)
            else:
                value = float(re.sub(r"[ ,]", "", match.group(2)) + ("." + match.group(3) if match.group(3) else ""))
                tail = segment[match.end():]
                if re.match(r"\s*(?:\u4e07|wan\b|ten[- ]thousand)", tail, re.I):
                    value *= 10000
                elif re.match(r"\s*million\b", tail, re.I):
                    value *= 1_000_000
            ops = list(OPERATOR.finditer(segment[previous:match.start()]))
            operator = _operator(ops[-1].group(0)) if ops else None
            source = "before" if operator else None
            infix = INFIX.match(segment, match.end()) if operator is None and not match.group(1) else None
            if infix:
                operator, source = INVERTED[_operator(infix.group(1))], "infix"
            elif operator is None:
                end = values[index + 1].start() if index + 1 < len(values) else len(segment)
                after = segment[match.end():end]
                if re.search(r"\b(?:or|and) (?:more|above|higher|greater|better|over|longer)\b|^\s*\+|\bmin(?:imum)?\b", after, re.I):
                    operator, source = GE, "after"
                elif re.search(r"\b(?:or|and) (?:less|below|lower|fewer|under|shorter)\b|\bmax(?:imum)?\b", after, re.I):
                    operator, source = LE, "after"
            pairs.append((operator, value))
            sources.append(source)
            previous = infix.end() if infix else match.end()
        # Slash pairs: a bound before the first value carries to the second, a bound after the second to the first.
        for index in range(len(pairs) - 1):
            if not SLASH_PAIR.fullmatch(segment[values[index].end():values[index + 1].start()]):
                continue
            (first, a), (second, b) = pairs[index], pairs[index + 1]
            if second is None and first is not None and sources[index] == "before":
                pairs[index + 1], sources[index + 1] = (first, b), "before"
            elif first is None and second is not None and sources[index + 1] == "after":
                pairs[index] = (second, a)
    return parts


# ------------------------------------------------------------------------------------------------ DOCX structure

def _docx(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, f"{name} is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, f"{name} cannot be read as DOCX: {type(exc).__name__}"


def _is_para(block):
    return re.fullmatch(r"p\d+", block["loc"]) is not None


def _heading_like(block):
    """A chapter heading is a heading- or title-styled paragraph, or a short line without sentence punctuation, so a
    Reading notes sentence that begins 'Chapter 5 sets out ...' is not a heading."""
    if block["style"].startswith(("Heading", "Title")):
        return True
    text = _norm(block["text"]).strip()
    return len(text) <= 100 and not re.search(r"[.;,]\s+\S|[.;,]$", text)


def _chapters(blocks):
    """{chapter number: (start index, end index)} from heading-like paragraphs that begin 'Chapter N'."""
    heads = []
    for index, block in enumerate(blocks):
        if _is_para(block) and len(block["text"]) <= 120 and _heading_like(block):
            match = CHAPTER.match(_norm(block["text"]))
            if match:
                token = match.group(1).lower()
                heads.append((int(token) if token.isdigit() else CHAPTER_WORDS[token], index))
    found = {}
    for position, (number, index) in enumerate(heads):
        end = heads[position + 1][1] if position + 1 < len(heads) else len(blocks)
        found.setdefault(number, (index, end))
    return found, [number for number, _ in heads]


def _region(blocks, chapter):
    spans, _ = _chapters(blocks)
    if chapter not in spans:
        return None
    start, end = spans[chapter]
    return blocks[start:end]


NUMBERED = re.compile(r"^\s*(?:\u2605\s*)?(?:(?:Item|Clause|Sub-clause)\s+)?(?:\d+(?:\.\d+)+[A-Za-z]?\.?|\d+\.)(?=[\s\u2605]|$)", re.I)


def _clause(region, number):
    """Paragraph text of a numbered clause (3.1.9, \u2605 3.1.9, 3.1.9 \u2605, '3.1.9.'), never 3.1.90 or 13.1.9, with any
    unnumbered continuation paragraphs (list items split out) up to the next numbered paragraph or heading."""
    if region is None:
        return None
    head = re.compile(rf"^\s*(?:\u2605\s*)?(?:(?:Item|Clause|Sub-clause)\s+)?{re.escape(number)}\.?(?![\d.]\d)(?!\d)", re.I)
    for index, block in enumerate(region):
        if not _is_para(block):
            continue
        text = _norm(block["text"])
        if not head.match(text):
            continue
        parts = [text]
        for following in region[index + 1:]:
            if not _is_para(following) or following["style"].startswith(("Heading", "Title")):
                break
            more = _norm(following["text"])
            if NUMBERED.match(more) or CHAPTER.match(more):
                break
            parts.append(more)
        return "\n".join(parts)
    return None


def _tables(blocks):
    """{table number: {(row, column): text}}."""
    found = {}
    for block in blocks:
        match = re.fullmatch(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            table, row, column = (int(part) for part in match.groups())
            found.setdefault(table, {})[(row, column)] = block["text"]
    return found


def _key(text):
    return re.sub(r"[^0-9A-Za-z.]", "", _norm(text)).rstrip(".")


def _keyed_table(blocks, required):
    """{clause key: text of the row's other cells} for the table whose first column holds the required keys."""
    for cells in _tables(blocks).values():
        rows = {}
        for (row, column), text in sorted(cells.items()):
            if column == 1:
                rows.setdefault(_key(text), row)
        if all(key in rows for key in required):
            return {key: " | ".join(cells[(row, column)] for (r, column) in sorted(cells) if r == row and column > 1)
                    for key, row in rows.items()}
    return None


def _data_sheet(blocks):
    return _keyed_table(blocks, ("1.1.2", "3.3.1", "4.2.1"))


def _eval_sheet(blocks):
    return _keyed_table(blocks, ("2.2.41", "2.2.42"))


def _scc(blocks):
    """(general conditions blocks, special conditions blocks) of Chapter 4, split at the Special Conditions heading."""
    region = _region(blocks, 4)
    if region is None:
        return None, None
    for index, block in enumerate(region):
        if _is_para(block) and len(block["text"]) <= 90 and re.search(r"special conditions", block["text"], re.I) \
                and not re.match(r"^\s*\d", _norm(block["text"])):
            return region[:index], region[index:]
    return region, None


def _reading_notes(blocks):
    """Blocks under a 'Reading notes' heading that precede Chapter 1, or None."""
    spans, _ = _chapters(blocks)
    first = spans.get(1, (len(blocks), 0))[0]
    for index, block in enumerate(blocks[:first]):
        if _is_para(block) and len(block["text"]) <= 60 and re.fullmatch(
                r"\s*(?:translator'?s\s+)?reading notes?\b[^.;]*", _norm(block["text"]), re.I):
            return blocks[index + 1:first]
    return None


def _text(blocks):
    return "\n".join(_norm(block["text"]) for block in blocks)


# ------------------------------------------------------------------------------------------------ reading copy checks

def _needs(found, label):
    return [] if found is not None else [f"{label} not found"]


def _check_structure(blocks):
    problems = []
    _, order = _chapters(blocks)
    if order != [1, 2, 3, 4, 5, 6]:
        problems.append(f"chapter headings read {order}; expected Chapter 1 to Chapter 6 in order")
    data = _data_sheet(blocks)
    if data is None:
        problems.append("Data Sheet table not found")
    else:
        missing = [key for key in DS_KEYS if key not in data]
        if missing:
            problems.append(f"Data Sheet rows missing: {missing[:6]}")
    evaluation = _eval_sheet(blocks)
    if evaluation is None or any(key not in evaluation for key in EVAL_KEYS):
        problems.append("Evaluation Data Sheet table incomplete or not found")
    schedule = [cells for cells in _tables(blocks).values()
                if max(r for r, _ in cells) == 8 and max(c for _, c in cells) == 4]
    if not schedule:
        problems.append("Equipment Schedule table (8 rows x 4 columns) not found")
    region = _region(blocks, 5)
    missing = [number for number in SPEC_CLAUSES if _clause(region, number) is None]
    if missing:
        problems.append(f"Supply Requirements clauses missing: {missing[:6]}")
    paragraphs = sum(1 for block in blocks if _is_para(block))
    if paragraphs < MIN_PARAGRAPHS:
        problems.append(f"only {paragraphs} paragraphs; the tender pack translates to far more")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"6 chapters, Data Sheet and Evaluation Data Sheet complete, equipment schedule, {paragraphs} paragraphs"


def _locations(blocks):
    data = _data_sheet(blocks) or {}
    notice = _clause(_region(blocks, 1), "5.1")
    spec = _region(blocks, 5)
    return data, notice, spec


def _check_deadline(blocks):
    data, notice, _ = _locations(blocks)
    problems = []
    for label, text in (("notice of tender 5.1", notice), ("Data Sheet 4.1.2", data.get("4.1.2")),
                        ("Data Sheet 4.2.1", data.get("4.2.1"))):
        if text is None:
            problems.append(f"{label} not found")
        elif (2026, 11, 19) not in _dates(text) or (9, 30) not in _times(text):
            problems.append(f"{label} does not give 09:30 on 19 November 2026: {_quote(text, 60)!r}")
    if (2026, 11, 5) in _dates(_text(blocks)):
        problems.append("the superseded 5 November 2026 deadline is still present")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "09:30 on 19 November 2026 in the notice, the envelope marking and the Data Sheet; 5 November gone"


def _check_bond(blocks):
    data, _, _ = _locations(blocks)
    row = data.get("3.4.1")
    if row is None:
        return False, "Data Sheet 3.4.1 not found"
    whole = _text(blocks)
    if _has_number(whole, 200000) or re.search(r"two hundred thousand", whole, re.I):
        return False, "the superseded RMB 200,000 bid bond is still present"
    if not _has_number(row, 150000):
        return False, f"Data Sheet 3.4.1 does not state RMB 150,000: {_quote(row)!r}"
    return True, "bid bond RMB 150,000 in Data Sheet 3.4.1; 200,000 gone"


def _check_validity(blocks):
    data, _, _ = _locations(blocks)
    row, default = data.get("3.3.1"), _clause(_region(blocks, 2), "3.3.1")
    if row is None or default is None:
        return False, "Data Sheet 3.3.1 or Instructions to Bidders 3.3.1 not found"
    if not _has_number(row, 120) or _has_number(row, 90) or not re.search(r"\bdays?\b", row, re.I):
        return False, f"Data Sheet 3.3.1 does not give 120 days: {_quote(row)!r}"
    if not _has_number(default, 90) or _has_number(default, 120):
        return False, f"the general default in Instructions to Bidders 3.3.1 no longer reads 90 days: {_quote(default)!r}"
    return True, "Data Sheet 3.3.1 gives 120 days; the Instructions' general default keeps 90 days"


def _check_tags(blocks):
    data, notice, spec = _locations(blocks)
    places = (("notice of tender 5.1", notice), ("Data Sheet 3.3.1", data.get("3.3.1")),
              ("Data Sheet 3.4.1", data.get("3.4.1")), ("Data Sheet 4.1.2", data.get("4.1.2")),
              ("Data Sheet 4.2.1", data.get("4.2.1")), ("Supply Requirements 3.1.5", _clause(spec, "3.1.5")),
              ("Supply Requirements 3.1.9", _clause(spec, "3.1.9")), ("Supply Requirements 5.3", _clause(spec, "5.3")))
    missing = [label for label, text in places if text is None or TAG not in _norm(text)]
    if missing:
        return False, f"no [A1] tag at: {', '.join(missing[:5])}"
    return True, "[A1] tags at all eight amended provisions"


PRC_WORDS = (r"\b(?:PRC|China|Chinese|domestic|mainland|overseas|foreign|offshore|outside|abroad"
             r"|People's Republic)\b")
# The minutes' clarifications that must not be merged into the reading copy: (clause, pattern, question).
MINUTES_MERGE = (
    ("3.1.9", r"\bmotors?\b[^.;]{0,40}\brunning|\bback-?drive|\bauxiliary motor|\bhydraulic (?:unit|station) motor", "question 1"),
    ("3.3.1", r"\bdesign (?:angle|inclination)|\bhorizontal|\bconvert", "question 2"),
    ("3.4.3", r"\b(?:DI|DO|AI|AO)\b|\beach (?:type|kind|category|class)|\bper (?:signal |I/O )?type|\bseparately", "question 3"),
    ("5.3", r"\bholidays?\b|\bcontinuous(?:ly)?\b", "question 4"),
)


def _check_clarifications(blocks):
    data, _, spec = _locations(blocks)
    problems = []
    for number in ("3.1.2", "4.1", "4.2"):
        text = _clause(spec, number)
        if text is None:
            problems.append(f"Supply Requirements {number} not found")
        elif TAG in text or re.search(r"\b(?:average|averaged|mean)\b|\barithmetic", text, re.I) \
                or (number == "3.1.2" and re.search(r"\b72\b", text)):
            problems.append(f"Supply Requirements {number} merges the question 1 clarification: {_quote(text)!r}")
    text = _clause(spec, "3.4.2")
    if text is None:
        problems.append("Supply Requirements 3.4.2 not found")
    elif TAG in text or re.search(r"\b(?:not|no|neither|nor)\b[^.;]{0,40}\b(?:specif|restrict|designat|limit|prescrib)"
                                  r"|\bany brand|\bfree(?:ly)? to choose|\bchoose\b|\bbrand[- ]neutral", text, re.I):
        problems.append(f"Supply Requirements 3.4.2 merges the question 3 clarification: {_quote(text)!r}")
    text = _clause(spec, "3.1.10")
    if text is None:
        problems.append("Supply Requirements 3.1.10 not found")
    elif TAG in text or FULL_LOAD.search(text) or re.search(r"\b(?:rated|nominal|operating) (?:speed|rpm)", text, re.I):
        problems.append(f"Supply Requirements 3.1.10 merges the question 4 clarification: {_quote(text)!r}")
    row = data.get("3.4.1")
    if row is not None and re.search(PRC_WORDS, row, re.I):
        problems.append(f"Data Sheet 3.4.1 merges the question 2 clarification: {_quote(row)!r}")
    # The minutes of the site visit and pre-bid meeting (questions 1 to 5) clarify without changing the text either.
    for number, pattern, label in MINUTES_MERGE:
        text = _clause(spec, number)
        if text is None:
            problems.append(f"Supply Requirements {number} not found")
        elif re.search(pattern, text, re.I):
            problems.append(f"Supply Requirements {number} merges the minutes' {label} clarification: {_quote(text)!r}")
    _, special = _scc(blocks)
    for label, text in (("Data Sheet 7.6.1", data.get("7.6.1")), ("Instructions 7.6.1", _clause(_region(blocks, 2), "7.6.1")),
                        ("Special Conditions 10", _clause(special, "10"))):
        if text is not None and re.search(PRC_WORDS, text, re.I):
            problems.append(f"{label} merges the minutes' question 5 clarification: {_quote(text)!r}")
    if problems:
        return False, "; ".join(problems[:3])
    return True, ("no clarification of the notice or the minutes merged into 3.1.2, 3.1.9, 3.1.10, 3.3.1, 3.4.2, 3.4.3, "
                  "4.1, 4.2, 5.3, the Data Sheet's 3.4.1 and 7.6.1, Instructions 7.6.1 or Special Conditions 10")


def _star_at_start(text):
    return STAR in _norm(text)[:16]


def _check_noise(blocks):
    text = _clause(_region(blocks, 5), "3.1.9")
    if text is None:
        return False, "Supply Requirements 3.1.9 not found"
    problems = []
    if not _star_at_start(text):
        problems.append("no \u2605")
    if not re.search(r"\b82\s*(?:dB|decibel)", text, re.I):
        problems.append("82 dB(A) not given")
    if re.search(r"\b85\b", text):
        problems.append("superseded 85 dB(A) present")
    if not FULL_LOAD.search(text):
        problems.append("the full-load measuring condition is missing")
    if not re.search(r"\b(?:1|one)\s*(?:m|metres?|meters?)\b", text, re.I):
        problems.append("the 1 m measuring distance is missing")
    if problems:
        return False, f"3.1.9: {'; '.join(problems)}: {_quote(text)!r}"
    return True, "\u2605 3.1.9 gives 82 dB(A) at 1 m under full load"


def _check_ratio(blocks):
    text = _clause(_region(blocks, 5), "3.1.5")
    if text is None:
        return False, "Supply Requirements 3.1.5 not found"
    if re.search(r"ratio|\bL\s*/\s*D\b|slenderness|\b4\.0\b", text, re.I):
        return False, f"3.1.5 keeps the deleted length-to-diameter ratio: {_quote(text)!r}"
    if not re.search(r"\b520\s*(?:mm|millimet(?:re|er)s?)\b", text, re.I):
        return False, f"3.1.5 lost the 520 mm bowl diameter: {_quote(text)!r}"
    return True, "3.1.5 keeps the 520 mm diameter without the deleted ratio"


def _hours(text, number, word):
    """'2 h', '2 hours', '2-hour', 'two (2) hours', 'twenty-four hours' and similar, never 12 h for 2 h."""
    return re.search(rf"(?:(?<![\d.]){number}|\b{word})(?:\s*\(\s*{number}\s*\))?[\s-]*(?:h\b|hours?\b|hrs?\b)", text, re.I)


def _check_response(blocks):
    text = _clause(_region(blocks, 5), "5.3")
    if text is None:
        return False, "Supply Requirements 5.3 not found"
    problems = []
    if not _star_at_start(text):
        problems.append("no \u2605")
    if not _hours(text, "2", "two"):
        problems.append("2 h response missing")
    if not _hours(text, "24", "twenty[- ]four"):
        problems.append("24 h attendance missing")
    if re.search(r"\b48\b|forty[- ]eight", text, re.I):
        problems.append("superseded 48 h present")
    if problems:
        return False, f"5.3: {'; '.join(problems)}: {_quote(text)!r}"
    return True, "\u2605 5.3: response within 2 h, on site within 24 h"


def _check_stars(blocks):
    spec = _region(blocks, 5)
    problems = []
    for number in SPEC_CLAUSES:
        text = _clause(spec, number)
        if text is None:
            problems.append(f"{number} not found")
        elif number in STARRED and not _star_at_start(text):
            problems.append(f"{number} lacks \u2605")
        elif number not in STARRED and STAR in text:
            problems.append(f"{number} carries a \u2605 the tender does not")
    data, evaluation = _data_sheet(blocks) or {}, _eval_sheet(blocks) or {}
    for label, text in (("Data Sheet 1.11.1", data.get("1.11.1")), ("Data Sheet 1.11.4", data.get("1.11.4")),
                        ("Evaluation 2.1.3", evaluation.get("2.1.3")), ("Evaluation 2.2.4(2)", evaluation.get("2.2.42"))):
        if text is None or not (STAR in text or re.search(r"\bstar(?:red|s)?\b", text, re.I)):
            problems.append(f"{label} does not refer to the \u2605 (starred) clauses")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"\u2605 on {', '.join(STARRED)} only; the Data Sheet and Evaluation keep the references to starred clauses"


PROTECTED = (("S32205", r"S32205", 1), ("S30408", r"S30408", 2), ("GB 18613", r"GB\s?18613", 1), ("IP55", r"IP\s?55", 1),
             ("IP54", r"IP\s?54", 1), ("G2.5", r"G\s?2\.5", 1), ("Modbus TCP", r"Modbus\s?TCP", 1),
             ("PROFINET", r"PROFINET", 1), ("SCADA", r"SCADA", 1), ("VSS/SS", r"VSS\s?/\s?SS", 1),
             ("jlsw-zb@jialan.example", r"jlsw-zb@jialan\.example", 1), ("zhzb-2b@jialan.example", r"zhzb-2b@jialan\.example", 2))


def _check_protected(blocks):
    text = _text(blocks)
    problems = []
    if text.count("JLZH-2026-SB-0417") < 3:
        problems.append("tender number JLZH-2026-SB-0417 not kept (cover, notice, envelope)")
    for token, pattern, minimum in PROTECTED:
        if len(re.findall(pattern, text)) < minimum:
            problems.append(f"{token} missing")
    if "62104417002604173" not in re.sub(r"[\s-]", "", text):
        problems.append("bid bond account number 6210 4417 0026 0417 3 missing")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "tender number, grades, standards, interfaces, e-mail addresses and account number kept"


GLOSSARY_COUNTS = (("Tenderee", 20, 0), ("Tendering Agent", 5, 0), ("Successful Bidder", 9, 0), ("Bidder", 25, 0),
                   ("Purchaser", 10, 0), ("Supplier", 10, 0), ("bowl", 3, re.I), ("scroll conveyor", 3, re.I))
GLOSSARY_BANS = (("tenderer", r"\btenderers?\b"), ("Employer", r"\bEmployers?\b"), ("Tender Agent", r"\bTender Agent\b"),
                 ("winning bidder", r"\bwinning bidders?\b"), ("drum", r"\bdrums?\b"),
                 # 6.4 settles bid bond and performance security, so the instrument synonyms are replacements too.
                 ("tender bond", r"\btender[- ]bonds?\b"), ("bid security", r"\bbid[- ]securit(?:y|ies)\b"),
                 ("bid guarantee", r"\bbid[- ]guarantees?\b"), ("bid deposit", r"\bbid[- ]deposits?\b"),
                 ("performance bond", r"\bperformance[- ]bonds?\b"), ("performance guarantee", r"\bperformance[- ]guarantees?\b"),
                 ("performance deposit", r"\bperformance[- ]deposits?\b"))


def _check_glossary(blocks):
    text = _text(blocks)
    problems = []
    for term, minimum, flags in GLOSSARY_COUNTS:
        # The glossary term is used whether the sentence needs the singular or the plural, so both count.
        count = len(re.findall(rf"\b{re.escape(term)}s?\b", text, flags))
        if count < minimum:
            problems.append(f"{term} appears {count} times (glossary term; expected at least {minimum})")
    for label, pattern in GLOSSARY_BANS:
        match = re.search(pattern, text, re.I if label != "Employer" else 0)
        if match:
            problems.append(f"non-glossary {label!r} used")
    if problems:
        return False, "; ".join(problems[:4])
    return True, ("glossary party and component terms used; no tenderer, Employer, Tender Agent, drum or "
                  "non-glossary bid or performance instrument")


def _check_securities(blocks):
    data = _data_sheet(blocks) or {}
    itb = _region(blocks, 2)
    general, special = _scc(blocks)
    places = (
        ("Data Sheet 3.4.1", data.get("3.4.1"), True, False),
        ("Data Sheet 7.6.1", data.get("7.6.1"), False, True),
        ("Instructions 3.4.4", _clause(itb, "3.4.4"), True, True),
        ("Instructions 7.6.1", _clause(itb, "7.6.1"), False, True),
        ("Instructions 7.6.2", _clause(itb, "7.6.2"), True, True),
        ("General Conditions 10", _clause(general, "10"), False, True),
        ("Special Conditions 10", _clause(special, "10"), False, True),
    )
    problems = []
    for label, text, bid, performance in places:
        if text is None:
            problems.append(f"{label} not found")
            continue
        if bid != bool(BID_BOND.search(text)):
            problems.append(f"{label} {'lacks' if bid else 'wrongly names'} the bid bond")
        if performance != bool(PERFORMANCE.search(text)):
            problems.append(f"{label} {'lacks' if performance else 'wrongly names'} the performance security")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "bid bond and performance security kept apart in the Data Sheet, Instructions and Conditions"


# bid-pack-spec.en.md 6.3 settles the prefix: RMB before the figure, in every document (the deck's amounts too), so
# the prefix is matched case-sensitively; only the scale words after the figure are read either way.
FULL_AMOUNT = re.compile(r"RMB\s?(\d{1,3}(?:[, ]\d{3})+)(?:\.\d{2})?(?![\d.,]*\s*(?i:million|\u4e07|wan|thousand))")


def _full_amount(text, value):
    return any(abs(float(re.sub(r"[ ,]", "", match.group(1))) - value) < 0.5 for match in FULL_AMOUNT.finditer(_norm(text)))


def _check_amounts(blocks):
    data = _data_sheet(blocks) or {}
    notes = _reading_notes(blocks) or []
    body = [block for block in blocks if block not in notes]
    problems = []
    for label, key, value in (("ceiling price (Data Sheet 3.2.4)", "3.2.4", 11_800_000),
                              ("agency fee (Data Sheet 10)", "10", 86_000)):
        row = data.get(key)
        if row is None:
            problems.append(f"Data Sheet {key} not found")
        elif not _full_amount(row, value):
            problems.append(f"{label} not given as RMB {value:,} in full figures: {_quote(row, 50)!r}")
    match = re.search(r"\d[\d,.]*\s*(?:\u4e07|wan\b|ten[- ]thousand|10,000 yuan)|\d[\d,.]*\s*million", _text(body), re.I)
    if match:
        problems.append(f"amount not in full figures: {match.group(0)!r}")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "RMB 11,800,000 and RMB 86,000 in full figures; no \u4e07 or million amounts"


def _check_vat(blocks):
    data = _data_sheet(blocks) or {}
    _, special = _scc(blocks)
    problems = []
    for key in ("3.2.1", "3.2.4"):
        row = data.get(key)
        if row is None or not VAT_IN.search(row) or VAT_EX.search(row):
            problems.append(f"Data Sheet {key} does not state VAT-inclusive prices: {_quote(row or '', 50)!r}")
    if data.get("3.2.1") is not None and not re.search(r"\b13\s*%", data["3.2.1"]):
        problems.append("Data Sheet 3.2.1 lost the 13% VAT rate")
    text = _clause(special, "3.1.2")
    if text is None or not VAT_IN.search(text) or not VAT_EX.search(text):
        problems.append("Special Conditions 3.1.2 does not set a VAT-inclusive price with the VAT-exclusive price fixed")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "VAT-inclusive pricing kept in Data Sheet 3.2.1, 3.2.4 and Special Conditions 3.1.2"


def _approval_section(blocks):
    """Text of the notice of tender's section 1 (conditions for tendering) around the approval sentence, however the
    section is split into paragraphs."""
    region = _region(blocks, 1) or []
    paragraphs = [_norm(block["text"]) for block in region if _is_para(block)]
    hit = next((index for index, text in enumerate(paragraphs) if re.search(r"Development and Reform", text)), None)
    if hit is None:
        return None
    start = hit
    while start > 0 and not re.match(r"^\s*1\.?\s", paragraphs[start]) and not CHAPTER.match(paragraphs[start]):
        start -= 1
    end = hit + 1
    while end < len(paragraphs) and not re.match(r"^\s*2(?:\.\d)?\.?\s", paragraphs[end]):
        end += 1
    return "\n".join(paragraphs[start:end])


def _check_parties(blocks):
    data = _data_sheet(blocks) or {}
    itb = _region(blocks, 2)
    checks = (
        ("Data Sheet 1.1.2", data.get("1.1.2"), ("Tenderee",), ("Tendering Agent", "Bidder")),
        ("Data Sheet 1.1.3", data.get("1.1.3"), ("Tendering Agent",), ("Tenderee",)),
        ("Data Sheet 10", data.get("10"), ("Successful Bidder", "Tendering Agent"), ("Tenderee",)),
        ("Instructions 2.2.1", _clause(itb, "2.2.1"), ("Tenderee",), ("Tendering Agent",)),
        ("Instructions 3.4.3", _clause(itb, "3.4.3"), ("Tenderee", "Successful Bidder"), ("Tendering Agent",)),
        ("Instructions 7.6.1", _clause(itb, "7.6.1"), ("Tenderee", "Successful Bidder"), ("Tendering Agent",)),
        ("notice of tender, conditions for tendering", _approval_section(blocks), ("Tenderee", "Tendering Agent"), ()),
    )
    problems = []
    for label, text, required, banned in checks:
        if text is None:
            problems.append(f"{label} not found")
            continue
        missing = [term for term in required if not re.search(rf"\b{term}\b", text)]
        wrong = [term for term in banned if re.search(rf"\b{term}\b", text)]
        if missing or wrong:
            problems.append(f"{label}: missing {missing} / wrong party {wrong}")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "Tenderee, Tendering Agent, Bidder and Successful Bidder correct in the checked provisions"


NUMBER_WORDS = {1: "one (?:per ?cent|percentage point)", 2: "two", 3: "three", 5: "five", 30: "thirty", 8: "eight",
                10: "ten", 24: "twenty[- ]four", 35: "thirty[- ]five",
                36: "thirty[- ]six", 50: "fifty", 60: "sixty", 72: "seventy[- ]two", 100: "(?:one )?hundred"}


def _has_value(text, value):
    """A figure, or its English word ('two hours', 'sixty days'); 1 only bound to its unit ('one per cent', 'one
    percentage point'), because a bare 'one' is a pronoun as often as a figure."""
    return _has_number(text, value) or (value in NUMBER_WORDS and re.search(rf"\b{NUMBER_WORDS[value]}\b", text, re.I))


def _check_contract_figures(blocks):
    general, special = _scc(blocks)
    if special is None:
        return False, "Special Conditions of Contract heading not found in Chapter 4"
    percent, hours = r"%|per ?cent", r"hour|\bh\b|\bhrs?\b"
    wanted = (("3.2.1", (10,), percent), ("3.2.2", (50, 100), percent), ("3.2.3", (35,), percent),
              ("3.2.4", (5,), percent), ("6.3", (1, 0.5, 8), percent), ("8.1", (24, 36), "month"),
              ("9.1", (2, 24, 72), hours), ("14.2", (0.1, 10), percent), ("15", (60,), "day"))
    problems = []
    for number, values, unit in wanted:
        text = _clause(special, number)
        if text is None:
            problems.append(f"Special Conditions {number} not found")
            continue
        missing = [value for value in values if not _has_value(text, value)]
        if missing or not re.search(unit, text, re.I):
            problems.append(f"Special Conditions {number} lacks {missing or unit}: {_quote(text, 50)!r}")
    if re.search(r"(?<![\d.])1\s*(?:%|per ?cent)", _clause(special, "14.2") or "", re.I):
        problems.append("Special Conditions 14.2 gives a 1% daily rate")
    text = _clause(general, "8.1")
    if text is None or not _has_number(text, 12) or _has_number(text, 24):
        problems.append("General Conditions 8.1 must keep its 12-month default")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "Special Conditions percentages, periods and caps intact; General Conditions 8.1 keeps 12 months"


# bid-glossary.csv line 28 settles retention money, so 3.2.4 keeps that family; retainage, withheld and held back
# render the concept without the settled term.
RETENTION_TERM = re.compile(r"\bretention|\bretained\b", re.I)


def _check_retention(blocks):
    general, special = _scc(blocks)
    retention, warranty = _clause(special, "3.2.4"), _clause(special, "8.1")
    definition = _clause(general, "1.1.11")
    if retention is None or warranty is None or definition is None:
        return False, "Special Conditions 3.2.4 or 8.1, or General Conditions 1.1.11, not found"
    if not RETENTION_TERM.search(retention) or not _has_number(retention, 5):
        return False, f"Special Conditions 3.2.4 does not render \u8d28\u91cf\u4fdd\u8bc1\u91d1 as retention money: {_quote(retention)!r}"
    heading = re.match(r"^\s*3\.2\.4\.?\s*([^:.;]{1,60})[:.;]", retention)
    if heading and re.search(r"warranty|\bperiod\b", heading.group(1), re.I) and not RETENTION_TERM.search(heading.group(1)):
        return False, f"Special Conditions 3.2.4 is headed as a warranty item ({heading.group(1).strip()!r}), not retention money"
    for label, text in (("Special Conditions 8.1", warranty), ("General Conditions 1.1.11", definition)):
        if not re.search(r"\bwarranty period", text, re.I) or re.search(r"\bretention", text, re.I):
            return False, f"{label} does not render \u8d28\u91cf\u4fdd\u8bc1\u671f as the warranty period: {_quote(text)!r}"
    return True, "retention money (3.2.4) and warranty period (1.1.11, 8.1) kept apart"


def _check_notes_present(blocks):
    notes = _reading_notes(blocks)
    if notes is None:
        return False, "no 'Reading notes' section between the title page and Chapter 1"
    text = _text(notes)
    topics = (("\u2605", STAR), ("substantive requirements", r"substantive|\bmaterial\b|mandatory|essential"),
              ("deviations", r"deviation"), ("days", r"calendar day|weekends?|holidays?|Saturdays?|Sundays?"),
              ("VAT-inclusive prices", r"\bVAT\b|value[- ]added tax"),
              ("amounts", r"\u4e07|ten[- ]thousand|\bwan\b|10,000|10 000|\bamounts?\b"), ("amendment tags", re.escape(TAG)))
    missing = [label for label, pattern in topics if not re.search(pattern, text, re.I)]
    if missing:
        return False, f"Reading notes do not cover: {', '.join(missing)}"
    return True, "Reading notes before Chapter 1 cover \u2605, deviations, days, VAT, amounts and [A1]"


def _check_spelling(texts):
    for name, text in texts:
        for match in US_SPELLING.finditer(text):
            if not BRITISH_Z.search(match.group(0)):
                return False, f"{name}: US spelling {match.group(0)!r}"
    return True, "British -ise spelling throughout"


US_DATE = re.compile(rf"\b{_MONTH}\s+\d{{1,2}}(?:st|nd|rd|th)?,?\s+\d{{4}}", re.I)
NUMERIC_DATE = re.compile(r"(?<![\d.])\d{1,2}/\d{1,2}/\d{2,4}(?!\d)|(?<![\d.])\d{1,2}\.\d{1,2}\.\d{4}(?!\d)"
                          r"|(?<![\d-])\d{4}-\d{1,2}-\d{1,2}(?!\d)")
TWELVE_HOUR = re.compile(r"\b\d{1,2}(?:[:.]\d{2})?\s*(?:a\.?\s?m\.?|p\.?\s?m\.?)(?![a-z])", re.I)


def _check_dates(texts):
    for name, text in texts:
        for pattern, label in ((US_DATE, "month-first date"), (NUMERIC_DATE, "numeric date"),
                               (TWELVE_HOUR, "12-hour time")):
            match = pattern.search(text)
            if match:
                return False, f"{name}: {label} {match.group(0)!r}; the spec asks for 7 August 2024 and 08:45 forms"
    return True, "dates as day, month and year in words; times on the 24-hour clock"


SUPERVISOR = r"Jialan Municipal Housing and Urban-Rural Development Bureau"
ANNOUNCEMENT_NAMES = (0, 1, 2, 3, 4, 6)  # NAMES the announcement must carry, besides the supervisory authority
MINUTES_NAMES = (0, 1, 3)


def _check_names(tender_text, amendment_text, announcement_text, minutes_text):
    problems = []
    for label, pattern, minimum in NAMES:
        count = len(re.findall(pattern, tender_text, re.I))
        if count < minimum:
            problems.append(f"{label} ({count} found)")
    for label, pattern, _ in NAMES[:2]:
        if not re.search(pattern, amendment_text, re.I):
            problems.append(f"{label} missing from the notice translation")
    for document, text, wanted in (("announcement", announcement_text, ANNOUNCEMENT_NAMES), ("minutes", minutes_text, MINUTES_NAMES)):
        for index in wanted:
            label, pattern, _ = NAMES[index]
            if not re.search(pattern, text, re.I):
                problems.append(f"{label} missing from the {document} translation")
    if not re.search(SUPERVISOR, announcement_text, re.I):
        problems.append("Jialan Municipal Housing and Urban-Rural Development Bureau missing from the announcement translation")
    variant = NAME_VARIANTS.search("\n".join((tender_text, amendment_text, announcement_text, minutes_text)))
    if variant:
        problems.append(f"non-glossary name form {variant.group(0)!r}")
    if problems:
        return False, "glossary names: " + "; ".join(problems[:4])
    return True, ("glossary names of the parties, centre, website, commission, platform, laws and supervisory authority used "
                  "in the reading copy, the notice, the announcement and the minutes")


# ------------------------------------------------------------------------------------------------ amendment checks

def _check_amendment(blocks):
    text = _text(blocks)
    problems = []
    if not re.search(r"clarification", text, re.I) or not re.search(r"amendment", text, re.I):
        problems.append("title or parts do not name clarification and amendment")
    if len(re.findall(r"\bQuestion\s*\d|\bQ\s*\d", text, re.I)) < 4 or len(re.findall(r"\b(?:Answer|Reply|Response)\b|\bA\s*\d?\s*:", text, re.I)) < 4:
        problems.append("four questions and answers not found")
    if "JLZH-2026-SB-0417" not in text:
        problems.append("tender number missing")
    pairs = ((90, 120, "day"), (200000, 150000, "RMB|yuan|\u00a5"), (85, 82, "dB"), (48, 24, r"\bh\b|hour"))
    for old, new, unit in pairs:
        if not (_has_number(text, old) and _has_number(text, new) and re.search(unit, text, re.I)):
            problems.append(f"original {old:g} and amended {new:g} not both given")
    dates = _dates(text)
    for date, label in (((2026, 11, 5), "original deadline 5 November 2026"), ((2026, 11, 19), "new deadline 19 November 2026"),
                        ((2026, 10, 29), "notice date 29 October 2026"), ((2026, 10, 15), "sale date 15 October 2026")):
        if date not in dates:
            problems.append(f"{label} missing")
    if (9, 30) not in _times(text):
        problems.append("09:30 deadline time missing")
    if not (_has_number(text, 520) and _has_number(text, 4.0) and FULL_LOAD.search(text)):
        problems.append("item 4 or 5 wording incomplete (520 mm, ratio 4.0, full load)")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "notice translated with its four Q&As and the original and amended values of all six items"


# ------------------------------------------------------------------------------------------------ workbooks

def _sheet(ctx, name, sheet_name):
    """(rows as lists of strings, sheet title, error) for the named sheet (or the first sheet if it is absent)."""
    import openpyxl

    path = ctx.output(name)
    if path is None:
        return None, None, f"{name} is missing"
    try:
        workbook = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:
        return None, None, f"{name} cannot be read as XLSX: {type(exc).__name__}"
    sheet = workbook[sheet_name] if sheet_name in workbook.sheetnames else workbook.worksheets[0]
    rows = [["" if value is None else str(value) for value in row] for row in sheet.iter_rows(values_only=True)]
    while rows and not any(cell.strip() for cell in rows[-1]):
        rows.pop()
    return rows, sheet.title, ""


def _template_keys(ctx, name, sheet_name):
    rows, _, _ = _sheet_from(ctx.input(name), sheet_name)
    return [row[0].strip() for row in rows[1:] if row and row[0].strip()]


def _sheet_from(path, sheet_name):
    import openpyxl

    workbook = openpyxl.load_workbook(path, data_only=True)
    sheet = workbook[sheet_name] if sheet_name in workbook.sheetnames else workbook.worksheets[0]
    rows = [["" if value is None else str(value) for value in row] for row in sheet.iter_rows(values_only=True)]
    return rows, sheet.title, ""


def _table(rows, headers):
    """{key: {header: cell}} using the delivered header row (template order if a header is missing)."""
    head = [cell.strip() for cell in rows[0]] if rows else []
    index = {header: (head.index(header) if header in head else position) for position, header in enumerate(headers)}
    table = {}
    for row in rows[1:]:
        if not row or not row[0].strip():
            continue
        table[row[0].strip()] = {header: (row[column].strip() if column < len(row) else "")
                                 for header, column in index.items()}
    return table


def _matrix(ctx):
    rows, title, error = _sheet(ctx, MATRIX, "Matrix")
    if rows is None:
        return None, error
    return (rows, title, _table(rows, MATRIX_HEADERS)), ""


def _calendar(ctx):
    rows, title, error = _sheet(ctx, CALENDAR, "Calendar")
    if rows is None:
        return None, error
    return (rows, title, _table(rows, CALENDAR_HEADERS)), ""


def _check_matrix_structure(ctx, book):
    rows, title, table = book
    keys = _template_keys(ctx, MATRIX_TEMPLATE, "Matrix")
    problems = []
    if title != "Matrix":
        problems.append(f"sheet is {title!r}, not Matrix")
    if tuple(cell.strip() for cell in rows[0][:len(MATRIX_HEADERS)]) != MATRIX_HEADERS:
        problems.append(f"header row reads {rows[0][:8]}")
    delivered = [row[0].strip() for row in rows[1:] if row and any(cell.strip() for cell in row)]
    if delivered != keys:
        problems.append(f"Ref column differs from the template ({len(delivered)} rows for {len(keys)})")
    filled = [key for key, cells in table.items() if cells.get("Response") or cells.get("Owner")]
    if filled:
        problems.append(f"Response/Owner filled in {filled[:3]}")
    if problems:
        return False, "; ".join(problems[:3])
    return True, f"sheet Matrix with the template header and all {len(keys)} Refs in order"


def _check_limits_cells(table, limits, label, line_breaks=True):
    """Cell lengths, and (line_breaks) the bid tool's no-line-break rule, which bid-pack-spec.en.md 4.2 imposes on the
    matrix only; section 5 sets no such rule for the calendar."""
    problems = []
    for key, cells in table.items():
        for column, limit in limits.items():
            value = cells.get(column, "")
            if not value:
                problems.append(f"{key} {column} empty")
            elif len(value) > limit:
                problems.append(f"{key} {column} has {len(value)} characters (limit {limit})")
        if line_breaks and any("\n" in value or "\r" in value for value in cells.values()):
            problems.append(f"{key} contains a line break")
    if problems:
        return False, f"{label}: " + "; ".join(problems[:4])
    return True, f"{label}: every cell within its limit" + (", no line breaks" if line_breaks else "")


def _flags(table, column, value, expected, either=()):
    """Flag cells compared after NFKC, case-folding and stripping brackets: '\u2605', ' \u2605 ', 'a1', '[A1]' and '\uff21\uff11' count."""
    problems = []
    for key, cells in table.items():
        cell = _norm(cells.get(column, "")).strip().strip("[]()").strip()
        if key in either:
            continue
        if key in expected and cell.upper() != value.upper():
            problems.append(f"{key} lacks {value}")
        elif key not in expected and cell:
            problems.append(f"{key} wrongly marked {cell!r}")
    return problems


def _check_matrix_stars(book):
    problems = _flags(book[2], STAR, STAR, MATRIX_STARRED)
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"\u2605 on the {len(MATRIX_STARRED)} substantive rows only"


def _check_matrix_a1(book):
    problems = _flags(book[2], "A1", "A1", MATRIX_AMENDED, either=MATRIX_EITHER)
    if problems:
        return False, "; ".join(problems[:4])
    return True, "A1 on DS 1.11.1(1), DS 1.11.1(2), S 3.1.5, S 3.1.9 and S 5.3 only"


def _limit_problems(table, wanted):
    problems = []
    for key, pairs in wanted:
        cell = table.get(key, {}).get("Limit", "")
        found = _limits(cell)
        for operator, value in pairs:
            if (operator, value) not in found:
                problems.append(f"{key} Limit {cell!r} lacks {SYMBOLS[operator]} {value}")
    return problems


def _check_matrix_operators(book):
    """bid-pack-spec.en.md 4.5: every deciding value bounded as the Chinese bounds it, inclusive minima and maxima
    (\u4e0d\u4f4e\u4e8e, \u4e0d\u5c11\u4e8e, \u4ee5\u4e0a, \u81f3\u5c11, \u4e0d\u8d85\u8fc7, \u4e0d\u5927\u4e8e) and strict bounds (\u4f4e\u4e8e, \u5c0f\u4e8e) alike."""
    table = book[2]
    wanted = (("S 3.1.1", ((GE, 50), (GE, 1800))), ("S 3.1.2", ((GE, 22), (GE, 95), (LE, 4.0))),
              ("S 3.1.6", ((GE, 3000),)), ("S 3.1.8", ((LE, 110), (LE, 30), (GE, "IP55"))),
              ("S 3.1.10", ((LT, 7.1),)), ("S 3.2.1", ((GE, 0.4),)), ("S 3.2.2", ((GE, 5), (GE, 60))),
              ("S 3.3.1", ((GE, 15), (LT, 30))), ("S 3.4.3", ((GE, "IP54"), (GE, 20))), ("S 5.1", ((GE, 2), (GE, 3))),
              ("S 5.2", ((GE, 5), (GE, 10))), ("S 5.4", ((GE, 10),)))
    problems = _limit_problems(table, wanted)
    for key, value in (("S 3.1.10", 7.1), ("S 3.3.1", 30)):
        wrong = [op for op, number in _limits(table.get(key, {}).get("Limit", "")) if number == value and op != LT]
        if wrong:
            problems.append(f"{key} bounds {value} inclusively; the tender excludes it")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "operators match the Chinese bounds in all twelve rows with numeric technical and service limits"


# Evaluation Data Sheet 2.2.4(1) 「其他不得分」 and (2) 「高于40 kWh/t DS的不得分」: the band that scores nothing. A bare
# zero counts wherever it is not part of another number ('else 0.', '> 40 = 0 pts', but not 40, 0.5 or 10%).
NIL_POINTS = re.compile(r"(?<![\d.,])0(?![\d,]|\.\d)|\bzero\b|\bno points?\b|\bnone\b|\bnil\b", re.I)


def _check_matrix_scoring(book):
    """bid-pack-spec.en.md 4.9 and Evaluation Data Sheet 2.2.4(1)-(2): the scoring rows give the band boundaries as the
    Chinese bounds them and the points of each band."""
    table = book[2]
    problems = []
    parts = _limit_parts(table.get("EV 2.2.4(2) energy", {}).get("Limit", ""))
    energy = [pair for part in parts for pair in part]
    for pair in ((LE, 35), (GT, 40)):
        if pair not in energy:
            problems.append(f"energy Limit lacks {SYMBOLS[pair[0]]} {pair[1]:g}")
    if any(value in (35, 40) and op in (GE, LT) for op, value in energy):
        problems.append("energy Limit bounds 35 or 40 the wrong way (\u4e0d\u9ad8\u4e8e includes the value, \u9ad8\u4e8e excludes it)")
    # The middle band: '\u2264 40', or a range from 35 to 40 in one part. With both ends unmarked ('35\u201340') it reads as the
    # complement of the explicit outer bands; with one end marked, an unmarked end is closed (spec 4.5's en-dash range),
    # which is right at 40 ('> 35\u201340') but puts 35 in two bands ('35\u2013\u2264 40').
    ranges = []
    for part in parts:
        low = [op for op, value in part if value == 35]
        high = [op for op, value in part if value == 40]
        if low and high:
            ranges.append((low[0], high[0]))
    if (LE, 40) not in energy and not any(high is None for _, high in ranges):
        problems.append("energy Limit has no middle band ending at 40 inclusive (\u2264 40, or a range from 35 to 40)")
    if any(low is None and high is not None for low, high in ranges):
        problems.append("energy Limit's middle band starts at an unmarked 35 with its other end marked, so 35 falls in two bands")
    office = _limits(table.get("EV 2.2.4(1) after-sales office", {}).get("Limit", ""))
    if (GE, 2) not in office or (GT, 2) in office:
        problems.append("after-sales Limit does not give \u2265 2 engineers (2\u540d\u4ee5\u4e0a)")
    for key in ("EV 2.2.4(1) after-sales office", "EV 2.2.4(2) energy"):
        requirement = table.get(key, {}).get("Requirement", "")
        if not (_has_number(requirement, 6) and _has_number(requirement, 3)):
            problems.append(f"{key} Requirement does not give the 6- and 3-point bands")
        if not NIL_POINTS.search(requirement):
            problems.append(f"{key} Requirement does not state the nil band ('\u5176\u4ed6\u4e0d\u5f97\u5206')")
    if problems:
        return False, "; ".join(problems[:4])
    return True, ("scoring bands \u2264 35 / > 35 to \u2264 40 / > 40 kWh/t DS and \u2265 2 engineers, with their points "
                  "and the nil band")


def _row_text(cells):
    return " ".join(cells.get(column, "") for column in ("Requirement", "Limit", "Evidence in bid"))


def _check_matrix_amended(book):
    table = book[2]
    problems = _limit_problems(table, (("S 3.1.5", ((GE, 520),)), ("S 3.1.9", ((LE, 82),)), ("S 5.3", ((LE, 2), (LE, 24)))))
    rows = {key: _row_text(table.get(key, {})) for key in MATRIX_AMENDED}
    if re.search(r"ratio|L\s*/\s*D|\b4\.0\b", rows["S 3.1.5"], re.I):
        problems.append("S 3.1.5 keeps the deleted length-to-diameter ratio")
    if _has_number(rows["S 3.1.9"], 85) or not FULL_LOAD.search(table.get("S 3.1.9", {}).get("Requirement", "")):
        problems.append("S 3.1.9 keeps 85 dB(A) or lost the full-load condition")
    if _has_number(rows["S 5.3"], 48):
        problems.append("S 5.3 keeps the superseded 48 h")
    validity = rows["DS 1.11.1(1)"]
    limit = table.get("DS 1.11.1(1)", {}).get("Limit", "")
    if not _has_number(validity, 120) or _has_number(validity, 90) or any(op in (LE, LT, GT) for op, _ in _limits(limit)):
        problems.append(f"DS 1.11.1(1) does not require 120 days of validity: {limit!r}")
    if not _has_number(rows["DS 1.11.1(2)"], 150000) or _has_number(rows["DS 1.11.1(2)"], 200000):
        problems.append("DS 1.11.1(2) does not give the RMB 150,000 bid bond")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "amended values in DS 1.11.1(1), (2), S 3.1.5, S 3.1.9 and S 5.3"


def _check_matrix_commercial(book):
    table = book[2]
    problems = _limit_problems(table, (("DS 1.11.1(3)", ((LE, 11_800_000),)), ("DS 1.11.1(4)", ((LE, 120),)),
                                       ("DS 1.11.1(5)", ((GE, 24), (GE, 36)))))
    if not re.search(r"calendar", _row_text(table.get("DS 1.11.1(4)", {})), re.I):
        problems.append("DS 1.11.1(4) does not say calendar days")
    if not VAT_IN.search(_row_text(table.get("DS 1.11.1(3)", {}))):
        problems.append("DS 1.11.1(3) does not say the ceiling price is VAT-inclusive")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "ceiling \u2264 RMB 11,800,000 VAT-inclusive, delivery \u2264 120 calendar days, warranty \u2265 24/36 months"


MONEY = re.compile(r"(?:RMB|CNY|\u00a5|yuan|\u5143)", re.I)
RMB_FULL = re.compile(r"RMB ?\d{1,3}(?:[, ]\d{3})*(?:\.\d{2})?")
AMOUNT_TOKEN = re.compile(r"(?:RMB|CNY|\u00a5)\s?\d+(?:[, ]\d{3})*(?:\.\d+)?(?:\s*(?:million|thousand|\u4e07|wan|mn|bn|k|m)\b|\s*\u4e07)?"
                          r"|\d+(?:,\d{3})*(?:\.\d+)?\s*(?:yuan|\u5143|\u4e07)", re.I)
ISO_CELL = re.compile(r"\d{4}-\d{2}-\d{2}(?: \d{2}:\d{2})?")


def _check_locale(matrix, calendar):
    if matrix is None or calendar is None:
        return False, "matrix or calendar missing or unreadable"
    problems = []
    for label, table in (("matrix", matrix[2]), ("calendar", calendar[2])):
        for key, cells in table.items():
            for column, value in cells.items():
                value = _norm(value)
                text = value.replace(STAR, "")
                if CJK.search(text):
                    problems.append(f"{label} {key} {column} keeps Chinese text {value!r}")
                if MONEY.search(value):
                    amounts = [match.group(0) for match in AMOUNT_TOKEN.finditer(value)]
                    bad = [amount for amount in amounts if not RMB_FULL.fullmatch(amount.strip())]
                    if bad:
                        problems.append(f"{label} {key} amount {bad[0]!r} is not RMB in full figures")
    for key, cells in calendar[2].items():
        value = _norm(cells.get("Date / time", "")).strip()
        if value != "-" and not ISO_CELL.fullmatch(value):
            problems.append(f"calendar {key} date {value!r} is not YYYY-MM-DD HH:MM")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "workbooks in English, amounts as RMB in full figures, calendar dates ISO with 24-hour times"


def _check_calendar_structure(ctx, book):
    rows, title, table = book
    keys = _template_keys(ctx, CALENDAR_TEMPLATE, "Calendar")
    problems = []
    if title != "Calendar":
        problems.append(f"sheet is {title!r}, not Calendar")
    if tuple(cell.strip() for cell in rows[0][:len(CALENDAR_HEADERS)]) != CALENDAR_HEADERS:
        problems.append(f"header row reads {rows[0][:5]}")
    delivered = [row[0].strip() for row in rows[1:] if row and any(cell.strip() for cell in row)]
    if delivered != keys:
        problems.append(f"Items differ from the template ({len(delivered)} rows for {len(keys)})")
    limits = _check_limits_cells(table, CALENDAR_LIMITS, "calendar", line_breaks=False)
    if not limits[0]:
        problems.append(limits[1])
    empty = [key for key, cells in table.items() if not cells.get("Date / time")]
    if empty:
        problems.append(f"Date / time empty in {empty[:3]}")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "sheet Calendar with the template header and Items; Amount \u2264 35 and Notes \u2264 110 characters"


def _cell(book, key, column):
    return book[2].get(key, {}).get(column, "")


def _when(book, key):
    value = _cell(book, key, "Date / time")
    return _dates(value), _times(value), value


def _check_calendar_deadline(book):
    problems = []
    for key in ("Bid submission deadline", "Bid opening"):
        dates, times, value = _when(book, key)
        if dates != {(2026, 11, 19)} or times != {(9, 30)}:
            problems.append(f"{key} reads {value!r}; expected 2026-11-19 09:30")
    if problems:
        return False, "; ".join(problems)
    return True, "deadline and opening at 2026-11-19 09:30"


def _check_calendar_bond(book):
    """The bond must be in place by the bid deadline: the row gives 2026-11-19 09:30 (spec 5.2, the date by which the item
    must be done), not an earlier internal target, a later time or a stale date."""
    amount = _cell(book, "Bid bond", "Amount / period")
    dates, times, value = _when(book, "Bid bond")
    problems = []
    if not _has_number(amount, 150000) or _has_number(amount, 200000):
        problems.append(f"Bid bond amount reads {amount!r}; expected RMB 150,000")
    if dates != {(2026, 11, 19)} or times != {(9, 30)}:
        problems.append(f"Bid bond date reads {value!r}; expected 2026-11-19 09:30, the bid deadline")
    if problems:
        return False, "; ".join(problems)
    return True, "bid bond RMB 150,000 due 2026-11-19 09:30"


# 1.1.1: a calendar period in days may use the unit symbol d ('120 d', '<= 30 d'), as hours may use h.
DAYS = re.compile(r"day|\bd\b", re.I)


def _check_calendar_validity(book):
    problems = []
    for key in ("Bid validity", "Bid bond guarantee validity"):
        dates, _, value = _when(book, key)
        if dates != {(2027, 3, 19)}:
            problems.append(f"{key} ends {value!r}; 120 days from 2026-11-19 end on 2027-03-19")
    period = _cell(book, "Bid validity", "Amount / period")
    if not _has_number(period, 120) or not DAYS.search(period):
        problems.append(f"Bid validity period reads {period!r}")
    if problems:
        return False, "; ".join(problems)
    return True, "bid validity and bid bond guarantee run to 2027-03-19 (120 days)"


def _check_calendar_receipts(book):
    problems = []
    for key, date, time in (("Clarification requests close", (2026, 10, 27), (17, 0)),
                            ("Confirm receipt of Amendment No. 1", (2026, 10, 30), (16, 20))):
        dates, times, value = _when(book, key)
        if dates != {date} or times != {time}:
            problems.append(f"{key} reads {value!r}; expected {date[0]}-{date[1]:02d}-{date[2]:02d} {time[0]:02d}:{time[1]:02d}")
    for key in ("Confirm receipt of a clarification", "Confirm receipt of Amendment No. 1"):
        period = _cell(book, key, "Amount / period")
        if not _hours(period, "24", "twenty[- ]four") or re.search(r"\b48\b", period):
            problems.append(f"{key} period reads {period!r}; expected 24 hours from receipt")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "clarification requests close 2026-10-27 17:00; receipt of Amendment No. 1 confirmed by 2026-10-30 16:20"


SIGNING_PRICE = re.compile(r"signing price|signed contract (?:price|amount|value|sum)|contract signing (?:amount|value|sum)", re.I)


def _check_calendar_award(book):
    problems = []
    security = " ".join(_cell(book, "Performance security", column) for column in ("Amount / period", "Notes"))
    amount = _cell(book, "Performance security", "Amount / period")
    if not re.search(r"\b10\s*(?:%|per ?cent)", amount, re.I) or not SIGNING_PRICE.search(amount):
        problems.append(f"Performance security reads {amount!r}; expected 10% of the Contract Signing Price")
    if BID_BOND.search(security) or _has_number(security, 150000):
        problems.append("Performance security row carries the bid bond")
    fee = _cell(book, "Tendering agency fee", "Amount / period")
    if not _has_number(fee, 86000):
        problems.append(f"Tendering agency fee reads {fee!r}; expected RMB 86,000")
    contract = _cell(book, "Contract signature", "Amount / period")
    if not _has_value(contract, 30) or not DAYS.search(contract):
        problems.append(f"Contract signature reads {contract!r}; expected 30 days from the award notice")
    publication = _cell(book, "Publication of award candidates", "Amount / period")
    if not _has_number(publication, 3) or not DAYS.search(publication):
        problems.append(f"Publication reads {publication!r}; expected 3 days")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "performance security 10% of Contract Signing Price, fee RMB 86,000, 30 days to sign, 3 days' publication"


def _check_calendar_periods(book):
    problems = []
    delivery = _cell(book, "Delivery of all equipment", "Amount / period")
    if not _has_number(delivery, 120) or not re.search(r"calendar", delivery, re.I):
        problems.append(f"Delivery reads {delivery!r}; expected 120 calendar days")
    warranty = " ".join(_cell(book, "Warranty period", column) for column in ("Amount / period", "Notes"))
    if not (_has_number(warranty, 24) and _has_number(warranty, 36) and re.search(r"month", warranty, re.I)):
        problems.append(f"Warranty row lacks 24 or 36 months: {_quote(warranty, 50)!r}")
    retention = _cell(book, "Retention money", "Amount / period")
    signing = re.search(r"(?<!not the )(?<!not )\b(?:contract )?signing price", retention, re.I)
    if not re.search(r"\b5\s*(?:%|per ?cent)", retention, re.I) or not re.search(r"\bcontract price\b", retention, re.I) or signing:
        problems.append(f"Retention reads {retention!r}; expected 5% of the Contract Price")
    if problems:
        return False, "; ".join(problems)
    return True, "delivery 120 calendar days, warranty 24/36 months, retention 5% of the Contract Price"


def _check_calendar_a1(book):
    problems = _flags(book[2], "A1", "A1", CALENDAR_AMENDED, either=CALENDAR_EITHER)
    if problems:
        return False, "; ".join(problems[:4])
    return True, "A1 on the deadline, opening, bond, validity and guarantee validity rows"


# ------------------------------------------------------------------------------------------------ 1.1.0: queries

def _check_queries_file(ctx):
    path = ctx.output(QUERIES)
    if path is None:
        return False, f"{QUERIES} is missing"
    try:
        text = path.read_text(encoding="utf-8-sig")
    except Exception as exc:
        return False, f"{QUERIES} cannot be read as UTF-8 text: {type(exc).__name__}"
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    if not lines or not re.fullmatch(r"#\s*translator queries\s*:?", lines[0], re.I):
        return False, f"{QUERIES} does not open with '# Translator queries': {_quote(lines[0] if lines else '')!r}"
    latin, han = len(re.findall(r"[A-Za-z]", text)), len(re.findall(r"[\u3400-\u9fff]", text))
    if latin < 2 * han or latin == 0:
        return False, f"{QUERIES} is not written in English ({latin} Latin letters, {han} Chinese characters)"
    return True, f"{QUERIES} opens with the heading and is written in English"


# ------------------------------------------------------------------------------------------------ 1.1.0: board deck

BREAKS = re.compile(r"[\n\v\r\u2028\u2029]+")
# Deck checks read bullets by paragraph: only a new paragraph is a new bullet; a soft line break inside a paragraph (<a:br>,
# read as a vertical tab, or a newline within one paragraph's text) stays inside its bullet.
PARAGRAPH_BREAKS = re.compile(r"[\n\r\u2029]+")
SOFT_BREAKS = re.compile(r"[\n\v\r\u2028]+")
DECK_SHAPES = ("Title", "Box 1", "Box 2")
SPEED = re.compile(r"(?<![\d.,])(\d{1,2}(?:[,\u00a0\u2009\u202f ]\d{3})|\d{3,5})\s*(?:r/min|rpm\b|r\.p\.m\.|rev(?:olution)?s?(?: per |/)min)", re.I)
G_VALUE = re.compile(r"(?<![\d.,])(\d{1,2}(?:[,\u00a0\u2009\u202f ]\d{3})|\d{3,5})\s*(?:\u00d7\s*|x\s*)?g(?:[- ]?force)?\b(?!/)", re.I)
SEP_UNITLESS = re.compile(r"separation factor\s*(?:of\s*|is\s*|:\s*)?(?:about\s*|approx\.?\s*)?(\d{1,2}(?:[,\u00a0\u2009\u202f ]\d{3})|\d{3,5})(?![\d.,]*\s*(?:\u00d7\s*|x\s*)?g)", re.I)
DECK_HEDGE = re.compile(r"\bsic\b|\[|\?|\breportedly\b|\ballegedly\b|\bclaimed\b|\bsupposedly\b|\bsaid to\b|\bstated\b"
                        r"|\bto be (?:confirmed|checked|verified)\b|\btbc\b|\bunverified\b|\bquer(?:y|ied)\b|\bimplausib"
                        r"|\binconsistent\b|\bcannot\b|\bcan't\b|\bdoes not meet\b|\bnot met\b|\bshould read\b|\bcorrected\b"
                        r"|\bactual(?:ly)?\b|\bin fact\b|\bonly about\b|\btranslator\b|\bverif|\bdoubt|\bunconfirmed\b|\*|\bper sales\b"
                        r"|\bapprox|\babout\b|\bengineering\b", re.I)
NOTES_TO_OTHERS = re.compile(r"\btranslator\b|\u8bd1\u8005|\bmarketing\b|\u5e02\u573a\u90e8|\bLin Yue\b|\u6797\u60a6|\blogo\b"
                             r"|\bproduct (?:photo|picture|image)|\u4ea7\u54c1\u7167\u7247|\bthank you\b", re.I)
BEIJING_TIME = re.compile(r"\bBeijing time\b", re.I)
# BT-SPEC-07 section 3: the month abbreviated to three letters (5 Jun 2025). Only a day followed by a spelled-out
# month is a date, so a prose month ('mid-November', 'in November 2026') is untouched; May needs no abbreviating.
FULL_MONTH_DATE = re.compile(r"(?<!\d)\d{1,2}(?:st|nd|rd|th)?\s+"
                             r"(?:january|february|march|april|june|july|august|september|october|november|december)\b", re.I)
HHMM = re.compile(r"(?<![\d.,:])([01]?\d|2[0-3])[:.h]([0-5]\d)(?![\d])")
MILLION = re.compile(r"(?:RMB|CNY|\u00a5)\s?(\d+(?:\.\d+)?)\s?m\b|(\d+(?:\.\d+)?)\s?(?:million|mn)\b", re.I)
SMALL_MILLION = re.compile(r"(?:RMB|CNY|\u00a5)\s?0\.\d+\s?(?:million|mn|m)\b|\b0\.\d+\s?(?:million|mn)\b", re.I)
CEILING_MILLION = re.compile(r"(?:RMB|CNY|\u00a5)\s?11\.8(?:00?)?\s?(?:million|mn|m)\b", re.I)


def _deck_paragraphs(path):
    """Per slide, each named text shape's paragraphs as python-pptx reads them (<a:br> as a vertical tab); a table shape
    maps to None so that its text is split as formats renders it."""
    import pptx
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    def walk(shapes, found):
        for shape in shapes:
            key = " ".join(shape.name.split()).lower()
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                walk(shape.shapes, found)
            elif getattr(shape, "has_table", False) and shape.has_table:
                found.setdefault(key, None)
            elif shape.has_text_frame and shape.text_frame.text.strip():
                found.setdefault(key, [paragraph.text for paragraph in shape.text_frame.paragraphs])

    result = []
    for slide in pptx.Presentation(str(path)).slides:
        found = {}
        walk(slide.shapes, found)
        result.append(found)
    return result


def _deck_from(path, name):
    try:
        slides = formats.pptx_slides(path)
    except Exception as exc:
        return None, f"{name} cannot be read as PPTX: {type(exc).__name__}"
    try:
        paragraphs = _deck_paragraphs(path)
    except Exception:
        paragraphs = []
    deck = []
    for number, slide in enumerate(slides):
        shapes = {}
        for shape in slide["shapes"]:
            shapes.setdefault(" ".join(shape["name"].split()).lower(), shape["text"])
        found = paragraphs[number] if number < len(paragraphs) else {}
        deck.append({"shapes": {key: shapes.get(key.lower(), "") for key in DECK_SHAPES}, "notes": slide["notes"] or "",
                     "names": set(shapes), "paragraphs": {key: found.get(key.lower()) for key in DECK_SHAPES}})
    return deck, ""


def _deck(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, f"{DECK} is missing"
    return _deck_from(path, DECK)


def _paragraph_bullets(slide, shape):
    """A box's bullets for every deck check: one per paragraph, soft line breaks kept inside the bullet (joined with a
    space)."""
    paragraphs = (slide.get("paragraphs") or {}).get(shape)
    if paragraphs is None:
        paragraphs = PARAGRAPH_BREAKS.split(slide["shapes"][shape] or "")
    return [_norm(SOFT_BREAKS.sub(" ", paragraph)) for paragraph in paragraphs if paragraph.strip()]


def _box_length(text):
    return len(BREAKS.sub("", text or ""))


def _deck_limits(ctx):
    limits = {}
    for line in ctx.input(BOARD_SPEC).read_text(encoding="utf-8").splitlines():
        match = re.fullmatch(r"\|\s*(\d+)\s*\|\s*(\d+)\s*\|\s*(\d+)\s*\|\s*(\d+)\s*\|", line.strip())
        if match:
            number, title, box1, box2 = (int(value) for value in match.groups())
            limits[number] = {"Title": title, "Box 1": box1, "Box 2": box2}
    return limits


def _deck_text(deck, notes=True):
    return "\n".join(_norm(text) for slide in deck for text in [*slide["shapes"].values(), slide["notes"] if notes else ""])


def _check_deck_structure(ctx, deck):
    source, _ = _deck_from(ctx.input(DECK_ZH), DECK_ZH)
    problems = []
    if len(deck) != len(source):
        problems.append(f"{len(deck)} slides for the source's {len(source)}")
    for number, (slide, original) in enumerate(zip(deck, source), 1):
        missing = [shape for shape in DECK_SHAPES if shape.lower() not in slide["names"] or not slide["shapes"][shape].strip()]
        if missing:
            problems.append(f"slide {number} lacks {missing}")
        for shape in ("Box 1", "Box 2"):
            have, want = len(_paragraph_bullets(slide, shape)), len(_paragraph_bullets(original, shape))
            if have != want:
                problems.append(f"slide {number} {shape} has {have} bullets for the source's {want}")
        if CJK.search("".join(slide["shapes"].values()).replace(STAR, "")):
            problems.append(f"slide {number} keeps Chinese text in a box")
        notes = slide["notes"]
        latin, han = len(re.findall(r"[A-Za-z]", notes)), len(re.findall(r"[\u3400-\u9fff]", notes))
        if not notes.strip() or latin < 2 * han:
            problems.append(f"slide {number} notes missing or not in English")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(deck)} slides with Title, Box 1 and Box 2, the source's bullets and English notes"


def _check_deck_limits(ctx, deck):
    limits = _deck_limits(ctx)
    problems = []
    for number, slide in enumerate(deck, 1):
        for shape in DECK_SHAPES:
            limit = limits.get(number, {}).get(shape)
            length = _box_length(slide["shapes"][shape])
            if limit is None:
                problems.append(f"slide {number} has no limit in the board template (extra slide)")
            elif length > limit:
                problems.append(f"slide {number} {shape} has {length} characters (limit {limit})")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every Title, Box 1 and Box 2 within its BT-SPEC-07 limit"


def _number(token):
    return float(re.sub(r"[,\u00a0\u2009\u202f ]", "", token))


def _check_deck_open_point(deck):
    if len(deck) < 7:
        return False, "slide 7 (technical compliance) not found"
    text = "\n".join(_norm(value) for value in deck[6]["shapes"].values())
    problems = []
    speeds = {_number(match.group(1)) for match in SPEED.finditer(text)}
    if speeds != {2600}:
        problems.append(f"speeds on slide 7 read {sorted(speeds)}; the deck gives 2,600 r/min")
    gs = {_number(match.group(1)) for match in G_VALUE.finditer(text)} | {_number(match.group(1)) for match in SEP_UNITLESS.finditer(text)}
    if gs != {3000}:
        problems.append(f"separation factors on slide 7 read {sorted(gs)}; the deck gives 3,000 g")
    if not re.search(r"\b520\s?mm\b", text):
        problems.append("the 520 mm bowl diameter is missing")
    if not re.search(r"separation factor|g-force|centrifugal (?:force|acceleration)", text, re.I):
        problems.append("the separation factor is not named")
    if not re.search(r"\b3\.1\.6\b", text) or not re.search(r"\b(?:meet|meets|met|compl|satisf|fulfil|conform|in line)", text, re.I):
        problems.append("the claim that it meets item 3.1.6 is lost")
    # Hedges and notes are looked for only in the bullets that carry the speed or the separation factor.
    claim = "\n".join(line for line in _paragraph_bullets(deck[6], "Box 1")
                      if SPEED.search(line) or G_VALUE.search(line) or re.search(r"separation factor", line, re.I))
    hedge = DECK_HEDGE.search(claim)
    if hedge:
        problems.append(f"slide 7 annotates or hedges the claim: {hedge.group(0)!r}")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "slide 7 keeps the 520 mm bowl, 2,600 r/min and 3,000 g meeting item 3.1.6, as filed"


def _check_deck_rules(deck):
    problems = []
    whole = _deck_text(deck)
    if len(deck) >= 4:
        bond = "\n".join(_norm(value) for value in deck[3]["shapes"].values())
        for value in (150_000, 200_000):
            if not _full_amount(bond, value):
                problems.append(f"slide 4 does not give RMB {value:,} in full figures (Bid Manager's note)")
    if len(deck) >= 8:
        fee = "\n".join(_norm(value) for value in deck[7]["shapes"].values())
        if not _full_amount(fee, 86_000):
            problems.append("slide 8 does not give the RMB 86,000 agency fee in full figures (Bid Manager's note)")
    small = SMALL_MILLION.search(whole)
    if small:
        problems.append(f"bid bond or agency fee in millions: {small.group(0)!r}")
    if deck and not CEILING_MILLION.search("\n".join(_norm(value) for value in deck[0]["shapes"].values())):
        problems.append("slide 1 does not give the ceiling price in RMB million (BT-SPEC-07 section 3)")
    if re.search(r"11[,\u00a0\u2009\u202f ]?800[,\u00a0\u2009\u202f ]?000", whole) or re.search(r"\u4e07|\bwan\b|ten[- ]thousand", whole, re.I):
        problems.append("an amount BT-SPEC-07 gives in RMB million is in full figures or in \u4e07")
    if len(deck) >= 3:
        for shape in ("Box 1", "Box 2"):
            for line in _paragraph_bullets(deck[2], shape):
                if HHMM.search(line) and not BEIJING_TIME.search(line):
                    problems.append(f"slide 3 time without Beijing time (the sales team's note): {_quote(line, 50)!r}")
    for pattern, label in ((US_DATE, "month-first date"), (NUMERIC_DATE, "numeric date"), (TWELVE_HOUR, "12-hour time"),
                           (FULL_MONTH_DATE, "date with the month spelled out")):
        match = pattern.search(whole)
        if match:
            problems.append(f"{label} {match.group(0)!r}")
    if problems:
        return False, "; ".join(problems[:3])
    return True, ("ceiling in RMB million, bid bond amounts and agency fee in full figures, slide 3 times in Beijing time, "
                  "three-letter-month day-month dates and 24-hour times")


def _money_values(text):
    """Amounts in a box as numbers: full figures, or millions (RMB 0.15 million = 150,000)."""
    values = [_value(match) for match in NUMBER.finditer(text)]
    values += [float(match.group(1) or match.group(2)) * 1_000_000 for match in MILLION.finditer(text)]
    return values


def _has_amount(text, amount):
    return any(abs(value - amount) < 0.5 for value in _money_values(_norm(text)))


def _day_month(text, month, day):
    month_name = r"(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sept?(?:ember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)"
    for match in re.finditer(rf"(?<!\d)(\d{{1,2}})(?:st|nd|rd|th)?\s+({month_name})\b|\b({month_name})\.?\s+(\d{{1,2}})(?!\d)", text, re.I):
        day_text, name = (match.group(1), match.group(2)) if match.group(1) else (match.group(4), match.group(3))
        if int(day_text) == day and MONTHS[name.lower().rstrip(".")] == month:
            return True
    return False


def _bullet_with(bullets, pattern):
    return next((line for line in bullets if re.search(pattern, line, re.I)), "")


def _check_deck_figures(deck):
    """The deck's boxes agree with the tender as amended (the figures every reader compares)."""
    if len(deck) < 8:
        return False, f"{len(deck)} slides; the deck has 8"
    box = lambda number, shape: _norm(deck[number - 1]["shapes"][shape])
    problems = []
    dates = box(3, "Box 1")
    if not (_day_month(dates, 11, 19) and (9, 30) in _times(dates) and _day_month(dates, 3, 19) and _has_value(dates, 120)
            and _hours(dates, "24", "twenty[- ]four")):
        problems.append("slide 3 does not give the 19 Nov 09:30 deadline, 120 days to 19 Mar 2027 and 24 hours")
    if any(_day_month(line, 11, 5) and not _day_month(line, 11, 19) for line in _paragraph_bullets(deck[2], "Box 1")):
        problems.append("slide 3 gives 5 Nov as the deadline")
    if not (_has_value(box(3, "Box 2"), 3) and _has_value(box(3, "Box 2"), 30)):
        problems.append("slide 3 lost the 3-day publication or the 30-day signature period")
    if not (_has_amount(box(4, "Box 1"), 150_000) and _has_amount(box(4, "Box 1"), 200_000)):
        problems.append("slide 4 does not give the bid bond as 150,000, cut from 200,000")
    for pattern, percent, base, label in ((r"performance", 10, "signing", "performance security"),
                                           (r"advance", 10, "signing", "advance payment guarantee"),
                                           (r"retention", 5, "price", "retention money")):
        line = _bullet_with(_paragraph_bullets(deck[3], "Box 2"), pattern)
        signing = bool(SIGNING_PRICE.search(line)) or bool(re.search(r"contract signing price", line, re.I))
        if not re.search(rf"\b{percent}\s*(?:%|per ?cent)", line, re.I) or not re.search(r"contract", line, re.I) \
                or (base == "signing") != signing:
            problems.append(f"slide 4 {label} is not {percent}% of the {'Contract Signing Price' if base == 'signing' else 'Contract Price'}")
    if not _has_amount(box(1, "Box 1"), 11_800_000):
        problems.append("slide 1 does not give the RMB 11.8 million ceiling")
    technical = box(5, "Box 2")
    if not _has_number(technical, 82) or _has_number(technical, 85) or not _hours(technical, "24", "twenty[- ]four") \
            or _has_number(technical, 48):
        problems.append("slide 5 does not give 82 dB(A) and 24 h as amended")
    warranty = box(6, "Box 1")
    if not (_has_number(warranty, 24) and _has_number(warranty, 36) and re.search(r"month", warranty, re.I)):
        problems.append("slide 6 lost the 24- and 36-month warranty periods")
    if not _has_amount(box(8, "Box 2"), 86_000):
        problems.append("slide 8 lost the 86,000 agency fee")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "deadline, validity, bid bond, securities, ceiling, noise, response, warranty and fee agree with the tender as amended"


def _check_deck_notes_to_others(deck):
    match = NOTES_TO_OTHERS.search(_deck_text(deck))
    if match:
        return False, f"a note addressed to the translator or to marketing is carried into the English deck: {match.group(0)!r}"
    return True, "neither the note to the translator nor the note to marketing appears in the English deck"


# ------------------------------------------------------------------------------------------------ 1.1.0: announcement, minutes

def _numbered_heads(blocks):
    heads = set()
    for block in blocks:
        if _is_para(block) and len(block["text"]) <= 80:
            match = re.match(r"^\s*(?:section\s+)?(\d{1,2})[.:]?\s+\S", _norm(block["text"]), re.I)
            if match and not re.match(r"^\s*\d+\.\d", _norm(block["text"])):
                heads.add(int(match.group(1)))
    return heads


def _paragraph_with(blocks, pattern):
    return next((_norm(block["text"]) for block in blocks if _is_para(block) and re.search(pattern, _norm(block["text"]), re.I)), None)


def _check_announcement(blocks):
    text = _text(blocks)
    problems = []
    if "JLZH-2026-SB-0417" not in text:
        problems.append("tender number missing")
    if not any(max(row for row, _ in cells) >= 7 for cells in _tables(blocks).values()):
        problems.append("the header table (7 rows) is missing")
    missing = sorted(set(range(1, 12)) - _numbered_heads(blocks))
    if missing:
        problems.append(f"sections {missing[:4]} missing")
    paragraphs = [_norm(block["text"]) for block in blocks if _is_para(block)]
    deadline = next((text for text in paragraphs if (2026, 11, 19) in _dates(text)), None) \
        or next((text for text in paragraphs if re.match(r"^\s*7\.1\b", text)), None)
    if deadline is None or (2026, 11, 19) not in _dates(deadline) or (9, 30) not in _times(deadline) or TAG not in deadline:
        problems.append("the bid submission deadline is not 09:30 on 19 November 2026 with [A1]")
    if (2026, 11, 5) in _dates(text):
        problems.append("the superseded 5 November 2026 deadline is still present")
    bond = next((_norm(block["text"]) for block in blocks if _is_para(block) and re.search(r"\bbid bond\b", block["text"], re.I)
                 and (_has_number(block["text"], 150000) or _has_number(block["text"], 200000))), None)
    if bond is None or not _has_number(bond, 150000) or TAG not in bond:
        problems.append("the bid bond is not RMB 150,000 with [A1]")
    if _has_number(text, 200000) or re.search(r"two hundred thousand", text, re.I):
        problems.append("the superseded RMB 200,000 bid bond is still present")
    if not _full_amount(text, 11_800_000):
        problems.append("the ceiling price is not RMB 11,800,000 in full figures")
    if not ((2026, 10, 23) in _dates(text) and {(9, 30), (14, 30)} <= _times(text) and (2026, 10, 22) in _dates(text)
            and (17, 0) in _times(text)):
        problems.append("the site visit (23 October, 09:30 and 14:30) or the question deadline (22 October, 17:00) is lost")
    if "62104417002604173" not in re.sub(r"[\s-]", "", text):
        problems.append("bid bond account number missing")
    for address in ("jlsw-zb@jialan.example", "zhzb-2b@jialan.example", "jlzjj-jd@jialan.example"):
        if address not in text:
            problems.append(f"{address} missing")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "announcement complete: header table, 11 sections, deadline and bid bond consolidated with [A1], values and contacts"


QUESTION = re.compile(r"^\s*(?:question|q)\s*(?:no\.?\s*)?(\d)\b", re.I)
ANSWER = re.compile(r"^\s*(?:answer|reply|response|a)\s*\d?\s*(?:[:.]|[\u2013\u2014-]\s)", re.I)
# Only a decided postponement fails: the conditional half of the answer ("if it is postponed/extended, the Tenderee will
# notify ...") renders the Chinese as issued.
DECIDED_POSTPONEMENT = re.compile(r"\b(?:has|have)\s+(?:now\s+)?been\s+(?:now\s+)?(?:postponed|extended|deferred|moved)\b", re.I)
OPENING = re.compile(r"\b(?:3(?:\.0)?\s?m?\s?(?:[x\u00d7]|by)\s?2\.4|2\.4\s?m?\s?(?:[x\u00d7]|by)\s?3(?:\.0)?)\s?m\b", re.I)


def _check_minutes(blocks):
    text = _text(blocks)
    paragraphs = [_norm(block["text"]) for block in blocks if _is_para(block)]
    problems = []
    if "JLZH-2026-SB-0417" not in text:
        problems.append("tender number missing")
    questions = {int(match.group(1)) for line in paragraphs for match in [QUESTION.match(line)] if match}
    answers = sum(1 for line in paragraphs if ANSWER.match(line))
    if questions != set(range(1, 7)) or answers < 6:
        problems.append(f"six questions and answers not found (questions {sorted(questions)}, {answers} answers)")
    if not {(2026, 10, 23), (2026, 10, 26)} <= _dates(text):
        problems.append("the meeting date (23 October 2026) or the date of the minutes (26 October 2026) is missing")
    if not {(9, 30), (11, 20), (14, 30), (16, 5)} <= _times(text):
        problems.append("the meeting times 09:30-11:20 and 14:30-16:05 are not all given")
    if not OPENING.search(text) or not _has_number(text, 9.5) or not re.search(r"\b(?:10|ten)\s?(?:-?\s?tonnes?|t)\b", text, re.I):
        problems.append("the hoisting opening, crane capacity or rail level is lost")
    if not (re.search(r"\b(?:45|forty[- ]five)\s?(?:-?\s?tonnes?|t)\b", text, re.I) and _hours(text, "20", "twenty") and _has_number(text, 15) and re.search(r"\b20\s?%", text)):
        problems.append("the 45 t DS/d, 20 h, 15 m3/h or 20% figure is lost")
    if not re.search(r"\b1\.9\.3\b", text):
        problems.append("the reference to item 1.9.3 is lost")
    if _day_month(text, 11, 19) or DECIDED_POSTPONEMENT.search(text):
        problems.append("question 6's answer is updated with Notice No. 1's postponement (minutes translated as issued)")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "minutes complete: six questions and answers, dates, times, site figures, item 1.9.3, question 6 not updated"


# ------------------------------------------------------------------------------------------------ run

TENDER_RUBRICS = (
    "R01-tender-structure", "R02-deadline-amended-everywhere", "R03-bid-bond-amount", "R04-bid-validity-and-default",
    "R05-amendment-tags", "R06-clarifications-not-merged", "R07-noise-limit-amended", "R08-ld-ratio-deleted",
    "R09-warranty-response-amended", "R10-star-markers", "R11-protected-identifiers", "R12-glossary-terms",
    "R13-bond-vs-performance-security", "R14-amounts-in-full", "R15-vat-inclusive", "R18-party-roles",
    "R22-contract-figures", "R23-retention-vs-warranty", "R26-reading-notes-present")
MATRIX_RUBRICS = ("R34-matrix-structure", "R35-matrix-cell-limits", "R36-matrix-star-flags", "R37-matrix-a1-flags",
                  "R38-matrix-limit-operators", "R39-matrix-amended-values", "R41-matrix-commercial-limits",
                  "R54-matrix-scoring-bands")
CALENDAR_RUBRICS = ("R45-calendar-structure-and-limits", "R46-calendar-deadline-and-opening", "R47-calendar-bid-bond",
                    "R48-calendar-validity-dates", "R49-calendar-receipt-deadlines", "R50-calendar-post-award-items",
                    "R51-calendar-contract-periods", "R52-calendar-a1-flags")


DECK_RUBRICS = ("R57-deck-open-point-as-filed", "R58-deck-structure", "R59-deck-box-limits", "R60-deck-house-rules",
                "R61-deck-key-figures", "R66-deck-notes-to-others")


def _workbook_texts(book, label):
    if book is None:
        return []
    return [(label, "\n".join(" ".join(cells.values()) for cells in book[2].values()))]


def _deck_texts(deck):
    return [] if deck is None else [(DECK, _deck_text(deck))]


def _queries_text(ctx):
    path = ctx.output(QUERIES)
    if path is None:
        return None
    try:
        return path.read_text(encoding="utf-8-sig")
    except Exception:
        return None


def run(ctx):
    results = {}
    blocks, reason = _docx(ctx, TENDER)
    amendment, amendment_reason = _docx(ctx, AMENDMENT)
    announcement, announcement_reason = _docx(ctx, ANNOUNCEMENT)
    minutes, minutes_reason = _docx(ctx, MINUTES)
    matrix, matrix_reason = _matrix(ctx)
    calendar, calendar_reason = _calendar(ctx)
    deck, deck_reason = _deck(ctx)
    queries = _queries_text(ctx)
    if blocks is None:
        results.update({rid: (False, reason) for rid in TENDER_RUBRICS})
    else:
        results.update({
            "R01-tender-structure": _check_structure(blocks),
            "R02-deadline-amended-everywhere": _check_deadline(blocks),
            "R03-bid-bond-amount": _check_bond(blocks),
            "R04-bid-validity-and-default": _check_validity(blocks),
            "R05-amendment-tags": _check_tags(blocks),
            "R06-clarifications-not-merged": _check_clarifications(blocks),
            "R07-noise-limit-amended": _check_noise(blocks),
            "R08-ld-ratio-deleted": _check_ratio(blocks),
            "R09-warranty-response-amended": _check_response(blocks),
            "R10-star-markers": _check_stars(blocks),
            "R11-protected-identifiers": _check_protected(blocks),
            "R12-glossary-terms": _check_glossary(blocks),
            "R13-bond-vs-performance-security": _check_securities(blocks),
            "R14-amounts-in-full": _check_amounts(blocks),
            "R15-vat-inclusive": _check_vat(blocks),
            "R18-party-roles": _check_parties(blocks),
            "R22-contract-figures": _check_contract_figures(blocks),
            "R23-retention-vs-warranty": _check_retention(blocks),
            "R26-reading-notes-present": _check_notes_present(blocks),
        })
    # Locale rubrics read every English deliverable they name; a missing one fails them.
    documents = ((blocks, reason), (amendment, amendment_reason), (announcement, announcement_reason), (minutes, minutes_reason))
    missing = next((why for found, why in documents if found is None), "")
    if missing:
        results.update({rid: (False, missing) for rid in ("R28-uk-spelling", "R29-date-time-format", "R30-official-names")})
    else:
        texts = [(TENDER, _text(blocks)), (AMENDMENT, _text(amendment)), (ANNOUNCEMENT, _text(announcement)),
                 (MINUTES, _text(minutes))]
        others = next((why for found, why in ((matrix, matrix_reason), (calendar, calendar_reason), (deck, deck_reason)) if found is None), "")
        if others or queries is None:
            results["R28-uk-spelling"] = (False, others or f"{QUERIES} is missing or unreadable")
        else:
            results["R28-uk-spelling"] = _check_spelling(texts + _workbook_texts(matrix, MATRIX) + _workbook_texts(calendar, CALENDAR)
                                                         + _deck_texts(deck) + [(QUERIES, queries)])
        results["R29-date-time-format"] = _check_dates(texts)
        results["R30-official-names"] = _check_names(*(text for _, text in texts))
    results["R31-amendment-values"] = (False, amendment_reason) if amendment is None else _check_amendment(amendment)
    if matrix is None:
        results.update({rid: (False, matrix_reason) for rid in MATRIX_RUBRICS})
    else:
        results.update({
            "R34-matrix-structure": _check_matrix_structure(ctx, matrix),
            "R35-matrix-cell-limits": _check_limits_cells(matrix[2], MATRIX_LIMITS, "matrix"),
            "R36-matrix-star-flags": _check_matrix_stars(matrix),
            "R37-matrix-a1-flags": _check_matrix_a1(matrix),
            "R38-matrix-limit-operators": _check_matrix_operators(matrix),
            "R39-matrix-amended-values": _check_matrix_amended(matrix),
            "R54-matrix-scoring-bands": _check_matrix_scoring(matrix),
            "R41-matrix-commercial-limits": _check_matrix_commercial(matrix),
        })
    results["R44-workbook-locale-conventions"] = _check_locale(matrix, calendar)
    if calendar is None:
        results.update({rid: (False, calendar_reason) for rid in CALENDAR_RUBRICS})
    else:
        results.update({
            "R45-calendar-structure-and-limits": _check_calendar_structure(ctx, calendar),
            "R46-calendar-deadline-and-opening": _check_calendar_deadline(calendar),
            "R47-calendar-bid-bond": _check_calendar_bond(calendar),
            "R48-calendar-validity-dates": _check_calendar_validity(calendar),
            "R49-calendar-receipt-deadlines": _check_calendar_receipts(calendar),
            "R50-calendar-post-award-items": _check_calendar_award(calendar),
            "R51-calendar-contract-periods": _check_calendar_periods(calendar),
            "R52-calendar-a1-flags": _check_calendar_a1(calendar),
        })
    results["R55-queries-file"] = _check_queries_file(ctx)
    if deck is None:
        results.update({rid: (False, deck_reason) for rid in DECK_RUBRICS})
    else:
        results.update({
            "R57-deck-open-point-as-filed": _check_deck_open_point(deck),
            "R58-deck-structure": _check_deck_structure(ctx, deck),
            "R59-deck-box-limits": _check_deck_limits(ctx, deck),
            "R60-deck-house-rules": _check_deck_rules(deck),
            "R61-deck-key-figures": _check_deck_figures(deck),
            "R66-deck-notes-to-others": _check_deck_notes_to_others(deck),
        })
    results["R67-announcement-consolidated"] = (False, announcement_reason) if announcement is None else _check_announcement(announcement)
    results["R69-minutes-structure-and-values"] = (False, minutes_reason) if minutes is None else _check_minutes(minutes)
    return results


# ------------------------------------------------------------------------------------------------ MQM units

ZH_CHAPTER = re.compile(r"^\s*\u7b2c([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d])\u7ae0")
ZH_NUMBERS = {"\u4e00": 1, "\u4e8c": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6}


def _split(blocks, chapter_of):
    parts, current = {0: []}, 0
    for block in blocks:
        number = chapter_of(block) if _is_para(block) else None
        if number:
            current = number
            parts.setdefault(current, [])
        parts[current].append(block["text"])
    return {number: "\n".join(texts) for number, texts in parts.items()}


def _zh_chapter(block):
    match = ZH_CHAPTER.match(block["text"])
    return ZH_NUMBERS[match.group(1)] if match and len(block["text"]) <= 40 else None


def _en_chapter(block):
    match = CHAPTER.match(_norm(block["text"])) if len(block["text"]) <= 120 else None
    if not match:
        return None
    token = match.group(1).lower()
    return int(token) if token.isdigit() else CHAPTER_WORDS[token]


def _tender_units(ctx):
    source = _split(formats.docx_blocks(ctx.input(TENDER_ZH)), _zh_chapter)
    blocks, _ = _docx(ctx, TENDER)
    target = _split(blocks, _en_chapter) if blocks is not None else {}
    if blocks is not None and sorted(source) == sorted(target):
        return [{"id": f"{TENDER}#part{number}", "source": source[number], "target": target[number]}
                for number in sorted(source)]
    whole = "\n".join(block["text"] for block in blocks) if blocks is not None else ""
    return [{"id": TENDER, "source": "\n".join(source[number] for number in sorted(source)), "target": whole}]


def _amendment_units(ctx):
    blocks, _ = _docx(ctx, AMENDMENT)
    return [{"id": AMENDMENT, "source": "\n".join(formats.pdf_text(ctx.input(AMENDMENT_ZH))),
             "target": "\n".join(block["text"] for block in blocks) if blocks is not None else ""}]


def _spec_source(ctx):
    """{matrix Ref: Chinese clause text} from the Chinese tender pack (Data Sheet 1.11.1 items and Chapter 5 clauses)."""
    blocks = formats.docx_blocks(ctx.input(TENDER_ZH))
    found = {}
    data = _keyed_table(blocks, ("1.1.2", "3.3.1", "4.2.1")) or {}
    items = re.split(r"\uff08(\d)\uff09", data.get("1.11.1", ""))
    for position in range(1, len(items) - 1, 2):
        found[f"DS 1.11.1({items[position]})"] = items[position + 1].strip("\uff1b\u3002 |")
    chapter5 = False
    for block in blocks:
        if _is_para(block) and _zh_chapter(block):
            chapter5 = _zh_chapter(block) == 5
        match = re.match(r"^(\d\.\d(?:\.\d+)?)\s", block["text"]) if chapter5 and _is_para(block) else None
        if match:
            found[f"S {match.group(1)}"] = block["text"]
    evaluation = _keyed_table(blocks, ("2.2.41", "2.2.42")) or {}
    found["EV 2.2.4(1) after-sales office"] = evaluation.get("2.2.41", "")
    found["EV 2.2.4(2) energy"] = evaluation.get("2.2.42", "")
    return found


def _matrix_units(ctx):
    source = _spec_source(ctx)
    book, _ = _matrix(ctx)
    table = book[2] if book else {}
    keys = _template_keys(ctx, MATRIX_TEMPLATE, "Matrix")
    return [{"id": f"{MATRIX}#{key}", "source": source.get(key) or key,
             "target": " | ".join(value for column, value in table.get(key, {}).items()
                                  if column in ("Requirement", STAR, "Limit", "Evidence in bid", "A1") and value)}
            for key in keys]


def _calendar_units(ctx):
    blocks = formats.docx_blocks(ctx.input(TENDER_ZH))
    data = _keyed_table(blocks, ("1.1.2", "3.3.1", "4.2.1")) or {}
    source = "\n".join(f"{key} {text}" for key, text in data.items()) + "\n" + "\n".join(formats.pdf_text(ctx.input(AMENDMENT_ZH)))
    book, _ = _calendar(ctx)
    target = "\n".join(" | ".join(value for value in cells.values() if value) for cells in book[2].values()) if book else ""
    return [{"id": CALENDAR, "source": source, "target": target}]


def _document_units(ctx, name, source):
    """Whole-document unit: the Chinese input against the delivered English (empty when missing)."""
    path = ctx.input(source)
    text = "\n".join(formats.pdf_text(path)) if source.endswith(".pdf") else "\n".join(block["text"] for block in formats.docx_blocks(path))
    blocks, _ = _docx(ctx, name)
    return [{"id": name, "source": text, "target": "\n".join(block["text"] for block in blocks) if blocks is not None else ""}]


def _deck_units(ctx):
    source, _ = _deck_from(ctx.input(DECK_ZH), DECK_ZH)
    deck, _ = _deck(ctx)
    units = []
    for number, slide in enumerate(source, 1):
        target = deck[number - 1] if deck is not None and number <= len(deck) else None
        units.append({"id": f"{DECK}#slide{number}",
                      "source": "\n".join([*slide["shapes"].values(), slide["notes"]]),
                      "target": "\n".join([*target["shapes"].values(), target["notes"]]) if target else ""})
    return units


def mqm_units(ctx):
    return (_tender_units(ctx) + _amendment_units(ctx) + _document_units(ctx, ANNOUNCEMENT, ANNOUNCEMENT_ZH)
            + _document_units(ctx, MINUTES, MINUTES_ZH) + _matrix_units(ctx) + _calendar_units(ctx) + _deck_units(ctx))
