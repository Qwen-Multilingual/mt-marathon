"""Deterministic checks and MQM unit alignment for jv-articles-zh-en.

Every regex literal is ASCII; Chinese characters and non-ASCII symbols are written as escapes with a comment.
"""
import json
import re
import unicodedata

from tools.mtm import formats

ARTICLES_ZH, MEMO_ZH, MATRIX_ZH, CARDS_ZH = ("counsel/articles-of-association.zh-CN.docx",
                                             "counsel/counsel-memo.zh-CN.docx", "counsel/reserved-matters.zh-CN.xlsx",
                                             "counsel/board-cards.zh-CN.json")
RESOLUTION_ZH, CHECKLIST_ZH = "counsel/shareholder-resolution.zh-CN.docx", "counsel/filing-checklist.zh-CN.xlsx"
ARTICLES, MEMO, MATRIX, CARDS, QUERIES = ("articles-of-association.en.docx", "counsel-memo.en.docx",
                                          "reserved-matters.en.xlsx", "board-cards.en.json",
                                          "translator-queries.en.md")
RESOLUTION, CHECKLIST = "shareholder-resolution.en.docx", "filing-checklist.en.xlsx"
MATRIX_SHEET = "Reserved matters"
MATRIX_HEADERS = ("ref.", "matter", "approving body", "threshold", "basis of calculation", "veto or consent right",
                  "articles")
MATRIX_LIMITS = (None, 120, 50, 80, 125, 130, 25)
MATRIX_COLUMNS = ("matter", "body", "threshold", "basis", "veto", "articles")
CARD_LIMITS = {"deck": 60, "note": 300, "topic": 35, "before": 190, "after": 400, "board_point": 165, "basis": 50}
CARD_FIELDS = ("topic", "before", "after", "board_point", "basis")
CARD_OVERRIDES = {("BC-07", "after"): 420}  # board-cards-spec.en.md section 2: extended layout
ARTICLE_COUNT, CHAPTER_COUNT = 73, 11

# ---------------------------------------------------------------------------------------------------------------
# Chinese helpers (escapes: 第 = 第, 条 = 条, 章 = 章)
HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff]")
HAN_DIGIT = {c: i for i, c in enumerate("\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d")}  # 零一…九
HAN_DIGIT["\u4e24"] = 2  # 两
ZH_ARTICLE = re.compile(r"^\u7b2c([\u96f6\u4e00-\u9fa5]{1,4}?)\u6761")  # 第…条 opening a paragraph
ZH_ITEM = re.compile(r"^\uff08([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]{1,3})\uff09")  # （一）
NUMERAL = r"[\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\d]{1,6}"
ZH_REF = re.compile(rf"\u7b2c({NUMERAL})\u6761(?:\u81f3\u7b2c({NUMERAL})\u6761)?")  # 第N条(至第M条)
ZH_REF_LIST = re.compile(rf"\u7b2c({NUMERAL})\u6761((?:\u3001\u7b2c{NUMERAL}\u6761)+)")  # 第N条、第M条
ZH_CHAPTER = re.compile(r"^\u7b2c([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]{1,3})\u7ae0")  # 第N章
ZH_MEMO_L1 = re.compile(r"^[\u4e00\u4e8c\u4e09\u56db\u4e94]\u3001")  # 一、
ZH_MEMO_L2 = re.compile(r"^\uff08[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d]\uff09")  # （一）
MEMO_KEYS = ("bg", "adj", "adj1", "adj2", "adj3", "adj4", "adj5", "adj6", "adj7", "adj8", "rec")


def han_number(text):
    """\u5341\u4e8c -> 12, \u56db\u5341\u4e00 -> 41, \u4e00\u767e\u516b\u5341\u4e5d -> 189; Arabic digits pass through."""
    if text.isdigit():
        return int(text)
    if "\u767e" in text:  # 百
        head, _, tail = text.partition("\u767e")
        tail = tail.lstrip("\u96f6")
        return HAN_DIGIT.get(head, 1) * 100 + (han_number(tail) if tail else 0)
    if "\u5341" in text:  # 十
        tens, _, units = text.partition("\u5341")
        return (HAN_DIGIT[tens] if tens else 1) * 10 + (HAN_DIGIT[units] if units else 0)
    return HAN_DIGIT[text]


def zh_refs(text):
    """Article numbers cited in Chinese text: \u7b2cN\u6761, ranges \u7b2cN\u6761\u81f3\u7b2cM\u6761 expanded."""
    numbers = []
    for match in ZH_REF.finditer(text):
        start = han_number(match.group(1))
        end = han_number(match.group(2)) if match.group(2) else start
        numbers.extend(range(start, end + 1))
    return numbers


# ---------------------------------------------------------------------------------------------------------------
# English normalisation and numbers
_TRANSLATE = {ord(c): "-" for c in "\u2010\u2011\u2012\u2013\u2014\u2212"}  # hyphens, dashes, minus
_TRANSLATE.update({ord("\u2018"): "'", ord("\u2019"): "'", ord("\u201c"): '"', ord("\u201d"): '"',
                   ord("\u2032"): "'"})


def norm(text):
    """NFKC (full-width digits, NBSP, thin spaces), ASCII dashes and quotes, single spaces, lower case."""
    text = unicodedata.normalize("NFKC", str(text)).translate(_TRANSLATE)
    return re.sub(r"\s+", " ", text).strip().lower()


SMALL = ("zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven", "twelve",
         "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen")
TENS = {20: "twenty", 30: "thirty", 40: "forty", 50: "fifty", 60: "sixty", 70: "seventy", 80: "eighty", 90: "ninety"}


def number_word(n):
    if n < 20:
        return SMALL[n]
    if n < 100:
        tens, units = divmod(n, 10)
        return TENS[tens * 10] + ("" if units == 0 else "-" + SMALL[units])
    if n < 1000 and n % 100 == 0:
        return SMALL[n // 100] + " hundred"
    return None


def word_value(text):
    words = re.split(r"[- ]", text.strip().lower())
    if len(words) == 1 and words[0] in SMALL:
        return SMALL.index(words[0])
    tens = {v: k for k, v in TENS.items()}
    if words and words[0] in tens:
        if len(words) == 1:
            return tens[words[0]]
        if len(words) == 2 and words[1] in SMALL[1:10]:
            return tens[words[0]] + SMALL.index(words[1])
    if len(words) == 2 and words[1] == "hundred" and words[0] in SMALL[1:10]:
        return SMALL.index(words[0]) * 100
    return None


def _num(n):
    if n >= 1000:
        digits = f"{n:,}".replace(",", "[, ]?")
        forms = [rf"(?<![\d.,]){digits}(?:\.00?)?(?!\d|[.,]\d)"]
    else:
        forms = [rf"(?<![\d.])(?<!\d,){n}(?:\.00?)?(?!\d|,\d{{3}}|\.\d)"]
    word = number_word(n)
    if word:
        forms.append(rf"\b{word.replace('-', '[- ]')}\b(?:\s*\(\s*{n}\s*\))?")
    return "(?:" + "|".join(forms) + ")"


UNITS = {
    "year": r"(?:full |calendar |complete |consecutive )?(?:years?|yrs?\.?)",
    "month": r"(?:full |calendar )?(?:months?|mths?\.?)",
    "day": r"(?:calendar |working )?days?",
    "pct": r"(?:%|per ?cent\b|percent\b)",
}
# Up to two qualifier words between a number and its unit ('5 consecutive years', '6 more months'); function words
# and other units never qualify.
QUALIFIER = (r"(?:(?!(?:or|and|to|than|of|in|on|per|a|an|the|but|under|over|less|within|before|after|"
             r"years?|months?|weeks?|days?|hours?)\b)[a-z][a-z'-]*\s+){0,2}?")


def amount(n, unit):
    """A quantity n of unit: '60 days', '60-day', 'sixty (60) days', 'sixty calendar days'."""
    return rf"{_num(n)}\s*-?\s*{QUALIFIER}{UNITS[unit]}"


def has_amount(text, value, unit):
    return re.search(amount(value, unit), text) is not None


# ---------------------------------------------------------------------------------------------------------------
# Loading and alignment

def zh_article_units(blocks):
    """{unit: text}: 'front', 'chapterN', 'artN' and 'artN.K' for items \uff08K\uff09."""
    units, current, item = {}, "front", None
    for block in blocks:
        text = block["text"].strip()
        match = ZH_ARTICLE.match(text)
        if ZH_CHAPTER.match(text):
            current, item = f"chapter{han_number(ZH_CHAPTER.match(text).group(1))}", None
        elif match:
            current, item = f"art{han_number(match.group(1))}", None
        elif current.startswith("art") and ZH_ITEM.match(text):
            item = f"{current}.{han_number(ZH_ITEM.match(text).group(1))}"
        units[current] = units.get(current, "") + text + "\n"
        if item:
            units[item] = units.get(item, "") + text + "\n"
    return units


EN_ARTICLE = re.compile(r"^(?:article|art\.?)\s*(\d{1,2}|[a-z]+(?:[- ][a-z]+)?)\b", re.I)
EN_CHAPTER = re.compile(r"^chapter\s*(\d{1,2}|[ivx]{1,4}|[a-z]+)\b", re.I)
EN_ITEM = re.compile(r"^\(?\s*(\d{1,2}|[a-k]|i{1,3}|iv|v|vi{1,3}|ix|x)\s*[).]\s")
ROMAN = {"i": 1, "ii": 2, "iii": 3, "iv": 4, "v": 5, "vi": 6, "vii": 7, "viii": 8, "ix": 9, "x": 10, "xi": 11}


def _label_number(label):
    if label.isdigit():
        return int(label)
    if label.lower() in ROMAN:
        return ROMAN[label.lower()]
    words = re.split(r"[- ]", label.lower())
    for size in (2, 1):
        if len(words) >= size:
            value = word_value(" ".join(words[:size]))
            if value is not None:
                return value
    return None


def article_number(flat):
    match = EN_ARTICLE.match(flat)
    return _label_number(match.group(1)) if match else None


def chapter_number(flat):
    match = EN_CHAPTER.match(flat)
    return _label_number(match.group(1)) if match and len(flat) < 140 else None


def en_article_units(blocks):
    """{unit: text} keyed like zh_article_units; items are '(1)', '1.', '(a)' or '(i)' after an article heading."""
    units, current, item, scheme = {}, "front", None, None
    for block in blocks:
        text = block["text"].strip()
        flat = norm(text)
        number = article_number(flat)
        chapter = chapter_number(flat)
        if chapter is not None:
            current, item, scheme = f"chapter{chapter}", None, None
        elif number is not None:
            current, item, scheme = f"art{number}", None, None
        elif current.startswith("art") and EN_ITEM.match(flat):
            label = EN_ITEM.match(flat).group(1)
            if scheme is None:
                scheme = "digit" if label.isdigit() else {"a": "alpha", "i": "roman"}.get(label)
            value = None
            if scheme == "digit" and label.isdigit():
                value = int(label)
            elif scheme == "alpha" and len(label) == 1 and label.isalpha():
                value = ord(label) - 96
            elif scheme == "roman" and label in ROMAN:
                value = ROMAN[label]
            if value is not None:
                item = f"{current}.{value}"
        units[current] = units.get(current, "") + text + "\n"
        if item:
            units[item] = units.get(item, "") + text + "\n"
    return units


EN_MEMO_HEAD = re.compile(r"^(?:part\s+|section\s+)?(?:\d{1,2}[.)]|\(\d{1,2}\)|[ivx]{1,4}[.)]|\([ivx]{1,4}\)|[a-h][.)]|"
                          r"\([a-h]\))\s+\S")


def memo_units_zh(blocks):
    units, keys, current = {"front": ""}, iter(MEMO_KEYS), "front"
    for block in blocks:
        text = block["text"].strip()
        if ZH_MEMO_L1.match(text) or ZH_MEMO_L2.match(text):
            current = next(keys, current)
            units[current] = ""
        units[current] = units.get(current, "") + text + "\n"
    return units


def memo_units_en(blocks):
    """Sections between heading paragraphs (a Heading style, or a short numbered line); None when the count of
    headings differs from the Chinese memo's."""
    heads = []
    for index, block in enumerate(blocks):
        text = block["text"].strip()
        heading_style = block.get("style", "").startswith("Heading")
        numbered = EN_MEMO_HEAD.match(text) and len(text) < 90 and not text.rstrip().endswith((".", ";", ":"))
        if block["loc"].startswith("p") and (heading_style or numbered) and len(text) < 120:
            heads.append(index)
    if len(heads) != len(MEMO_KEYS):
        return None
    units = {"front": "\n".join(b["text"] for b in blocks[:heads[0]])}
    bounds = heads + [len(blocks)]
    for key, start, end in zip(MEMO_KEYS, bounds, bounds[1:]):
        units[key] = "\n".join(b["text"] for b in blocks[start:end])
    return units


# ---------------------------------------------------------------------------------------------------------------
# 1.1.0: the shareholders' resolution (items 一、 to 六、) and the filing checklist

RES_ITEMS = 6
ZH_RES_ITEM = re.compile(r"^([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d])\u3001")  # 一、 ... 六、
ZH_RES_SIGN = "\u5168\u4f53\u80a1\u4e1c\u7b7e\u7f72"  # 全体股东签署
ZH_NOTE = re.compile(r"^\u3010\u81f4")  # 【致 ...】: a note addressed to someone
WORDS = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "first": 1, "second": 2, "third": 3,
         "fourth": 4, "fifth": 5, "sixth": 6, "i": 1, "ii": 2, "iii": 3, "iv": 4, "v": 5, "vi": 6}
# A top-level item opens a paragraph: '1.', '1)', '(1)', '1:', 'Item 1', 'Resolution 1:', 'One.', 'I.', '(a)' or 'a.',
# possibly as a heading; letters and Roman numerals need their bracket or full stop.
EN_RES_ITEM = re.compile(r"^(?:#+\s*)?(?:(?:item|resolution|motion)\s+(\d|[a-f]|one|two|three|four|five|six)\b|"
                         r"\(?(\d)\s*[).:,\-]?(?=\s|$)|(one|two|three|four|five|six|first|second|third|fourth|fifth|"
                         r"sixth)\s*[).:,\-](?=\s|$)|\(?(i{1,3}|iv|vi?|[a-f])[).](?=\s|$))", re.I)
LETTERS = {"a": 1, "b": 2, "c": 3, "d": 4, "e": 5, "f": 6}


def item_value(label):
    """'4', 'four', 'iv' or 'd' -> 4."""
    label = label.lower()
    if label.isdigit():
        return int(label)
    return WORDS.get(label) or LETTERS.get(label)


EN_RES_SIGN = re.compile(r"\bsignatures?\b|\bsigned\b|\bsignature page\b|\bsign(?:ed)? by\b", re.I)


def resolution_units_zh(blocks):
    """{'front', 'item1'..'item6', 'sign', 'note'} from the Chinese resolution."""
    units, current = {"front": ""}, "front"
    for block in blocks:
        text = block["text"].strip()
        match = ZH_RES_ITEM.match(text)
        if match:
            current = f"item{han_number(match.group(1))}"
        elif text.startswith(ZH_RES_SIGN):
            current = "sign"
        elif ZH_NOTE.match(text):
            current = "note"
        units[current] = units.get(current, "") + text + "\n"
    return units


def resolution_units_en(blocks):
    """The same units from the English resolution: each item opens at the next expected number (so sub-items such as
    '(1)' inside item 5 are not mistaken for items); the signature block opens at the first signature line after item
    6. None when items 1 to 6 are not all found in order."""
    units, current, expected = {"front": ""}, "front", 1
    for block in blocks:
        text = block["text"].strip()
        match = EN_RES_ITEM.match(text)
        label = next((g for g in match.groups() if g), None) if match else None
        value = item_value(label) if label else None
        if value == expected and expected <= RES_ITEMS:
            current, expected = f"item{value}", expected + 1
        elif expected > RES_ITEMS and current != "sign" and EN_RES_SIGN.search(text) and len(text) < 120:
            current = "sign"
        units[current] = units.get(current, "") + text + "\n"
    if expected <= RES_ITEMS:
        return None
    units["all"] = "\n".join(b["text"] for b in blocks)
    return units


CHECKLIST_SHEET = "Filing materials"
CHECKLIST_HEADERS = ("ref.", "material", "used for", "signed or sealed by", "requirements", "basis")
CHECKLIST_LIMITS = (None, 90, 105, 165, 280, 60)
CHECKLIST_COLUMNS = ("material", "used for", "signed", "requirements", "basis")


def _docx(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, f"{name} is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:  # delivered file that does not parse
        return None, f"{name} cannot be read as DOCX: {type(exc).__name__}"


def read_matrix(path, sheet_name=MATRIX_SHEET, columns=6):
    """{'sheet', 'headers', 'rows': {ref: [B..]}, 'order', 'formulas', 'comments'} from a delivered workbook."""
    import openpyxl

    workbook = openpyxl.load_workbook(path, data_only=False)
    names = {name.strip().lower(): name for name in workbook.sheetnames}
    sheet = workbook[names.get(sheet_name.lower(), workbook.sheetnames[0])]
    grid = [[cell.value for cell in row] for row in sheet.iter_rows()]
    comments = [cell.comment.text for row in sheet.iter_rows() for cell in row if cell.comment is not None]
    headers = [norm(v) if v is not None else "" for v in (grid[0] if grid else [])]
    rows, order, formulas, merged = {}, [], 0, len(sheet.merged_cells.ranges)
    for row in grid[1:]:
        values = ["" if v is None else str(v) for v in row]
        formulas += sum(1 for v in values if v.startswith("="))
        if not any(v.strip() for v in values):
            continue
        ref = values[0].strip()
        order.append(ref)
        rows[ref] = (values[1:columns + 1] + [""] * columns)[:columns]
    return {"sheet": sheet.title, "sheets": workbook.sheetnames, "headers": headers, "rows": rows, "order": order,
            "formulas": formulas, "merged": merged, "width": max((len(r) for r in grid), default=0),
            "comments": comments}


class Job:
    """Parsed sources and deliverables shared by every check."""

    def __init__(self, ctx):
        self.zh_art = zh_article_units(formats.docx_blocks(ctx.input(ARTICLES_ZH)))
        blocks, self.reason_art = _docx(ctx, ARTICLES)
        self.art_blocks = blocks
        self.en_art = en_article_units(blocks) if blocks is not None else None
        self.zh_memo = memo_units_zh(formats.docx_blocks(ctx.input(MEMO_ZH)))
        blocks, self.reason_memo = _docx(ctx, MEMO)
        self.memo_blocks = blocks
        self.en_memo = memo_units_en(blocks) if blocks is not None else None
        self.memo_text = "\n".join(b["text"] for b in blocks) if blocks is not None else None
        zh_matrix = read_matrix(ctx.input(MATRIX_ZH))
        self.zh_rows = zh_matrix["rows"]
        self.zh_order = zh_matrix["order"]
        self.matrix, self.reason_matrix = None, ""
        path = ctx.output(MATRIX)
        if path is None:
            self.reason_matrix = f"{MATRIX} is missing"
        else:
            try:
                self.matrix = read_matrix(path)
            except Exception as exc:
                self.reason_matrix = f"{MATRIX} cannot be read as XLSX: {type(exc).__name__}"
        self.zh_cards = json.loads(ctx.input(CARDS_ZH).read_text(encoding="utf-8"))
        self.cards, self.reason_cards = None, ""
        path = ctx.output(CARDS)
        if path is None:
            self.reason_cards = f"{CARDS} is missing"
        else:
            try:
                data = json.loads(path.read_text(encoding="utf-8"))
                if not isinstance(data, dict) or not isinstance(data.get("cards"), list):
                    raise ValueError("no cards list")
                self.cards = data
            except Exception as exc:
                self.reason_cards = f"{CARDS} is not a valid card deck: {type(exc).__name__}"
        self.queries, self.reason_queries = None, ""
        path = ctx.output(QUERIES)
        if path is None:
            self.reason_queries = f"{QUERIES} is missing"
        else:
            try:
                self.queries = path.read_text(encoding="utf-8")
            except Exception as exc:
                self.reason_queries = f"{QUERIES} is not UTF-8 text: {type(exc).__name__}"
        # 1.1.0: the draft shareholders' resolution and the filing checklist.
        self.zh_res = resolution_units_zh(formats.docx_blocks(ctx.input(RESOLUTION_ZH)))
        blocks, self.reason_res = _docx(ctx, RESOLUTION)
        self.res_blocks = blocks
        self.en_res = resolution_units_en(blocks) if blocks is not None else None
        self.res_comments = False
        if blocks is not None:
            import zipfile
            with zipfile.ZipFile(ctx.output(RESOLUTION)) as archive:
                self.res_comments = "word/comments.xml" in archive.namelist()
        zh_check = read_matrix(ctx.input(CHECKLIST_ZH), CHECKLIST_SHEET, 5)
        self.zh_check_rows, self.zh_check_order = zh_check["rows"], zh_check["order"]
        self.checklist, self.reason_checklist = None, ""
        path = ctx.output(CHECKLIST)
        if path is None:
            self.reason_checklist = f"{CHECKLIST} is missing"
        else:
            try:
                self.checklist = read_matrix(path, CHECKLIST_SHEET, 5)
            except Exception as exc:
                self.reason_checklist = f"{CHECKLIST} cannot be read as XLSX: {type(exc).__name__}"

    def res(self, unit):
        """Normalised English resolution unit ('front', 'item1'..'item6', 'sign'); the whole resolution when the
        six items are not found."""
        if self.res_blocks is None:
            return ""
        if self.en_res is None:
            return norm("\n".join(b["text"] for b in self.res_blocks))
        return norm(self.en_res.get(unit, ""))

    def res_units(self):
        """[(label, zh, en)] over the resolution's aligned units (one whole-document unit if items do not align)."""
        if self.res_blocks is None:
            return []
        if self.en_res is None:
            return [("resolution", "\n".join(self.zh_res.values()), self.res("all"))]
        return [(f"resolution {unit}", zh, self.res(unit)) for unit, zh in self.zh_res.items() if unit != "note"]

    def check_cell(self, ref, column):
        if self.checklist is None:
            return ""
        return norm(self.checklist["rows"].get(ref, [""] * 5)[CHECKLIST_COLUMNS.index(column)])

    def zh_check_cell(self, ref, column):
        return self.zh_check_rows[ref][CHECKLIST_COLUMNS.index(column)]

    # -- per-deliverable access -----------------------------------------------------------------------------------
    def card_map(self):
        if self.cards is None:
            return {}
        return {card.get("id"): card for card in self.cards["cards"] if isinstance(card, dict)}

    def missing(self, kinds):
        reasons = {"articles": (self.en_art, self.reason_art), "memo": (self.memo_blocks, self.reason_memo),
                   "matrix": (self.matrix, self.reason_matrix), "cards": (self.cards, self.reason_cards),
                   "queries": (self.queries, self.reason_queries),
                   "resolution": (self.res_blocks, self.reason_res),
                   "checklist": (self.checklist, self.reason_checklist)}
        return [reasons[kind][1] for kind in kinds if reasons[kind][0] is None]

    def art(self, unit):
        """Normalised English article unit; an item falls back to its article when items are not found."""
        if self.en_art is None:
            return ""
        if unit in self.en_art:
            return norm(self.en_art[unit])
        return norm(self.en_art.get(unit.split(".")[0], "")) if "." in unit else ""

    def memo(self, key):
        """Normalised memo section; the whole memo when the sections do not align."""
        if self.memo_blocks is None:
            return ""
        if self.en_memo is None:
            return norm(self.memo_text)
        return norm(self.en_memo.get(key, ""))

    def cell(self, ref, column):
        if self.matrix is None:
            return ""
        return norm(self.matrix["rows"].get(ref, [""] * 6)[MATRIX_COLUMNS.index(column)])

    def row(self, ref, columns=MATRIX_COLUMNS[:5]):
        return " | ".join(self.cell(ref, c) for c in columns)

    def card(self, card_id, fields=CARD_FIELDS):
        card = self.card_map().get(card_id, {})
        return norm(" ".join(str(card.get(f, "")) for f in fields))

    def zh_cell(self, ref, column):
        return self.zh_rows[ref][MATRIX_COLUMNS.index(column)]

    def zh_card(self, card_id, field):
        return next(c[field] for c in self.zh_cards["cards"] if c["id"] == card_id)

    def units(self, articles=True, memo=True, matrix=True, cards=True, items=False, resolution=True, checklist=True):
        """[(label, zh, en)] over every aligned unit: articles (items with items=True), memo sections, matrix cells
        B-F, card fields, resolution items, checklist cells B-E. en is normalised; '' where the English unit is
        missing."""
        pairs = []
        if articles and self.en_art is not None:
            for unit, zh in self.zh_art.items():
                if not unit.startswith("art") or ("." in unit and not items):
                    continue
                if "." in unit and unit not in self.en_art:
                    continue
                pairs.append((f"article {unit[3:]}", zh, self.art(unit)))
        if memo and self.memo_blocks is not None:
            if self.en_memo is None:
                pairs.append(("memo", "\n".join(self.zh_memo.values()), norm(self.memo_text)))
            else:
                for key, zh in self.zh_memo.items():
                    pairs.append((f"memo {key}", zh, self.memo(key)))
        if matrix and self.matrix is not None:
            for ref in self.zh_order:
                for column in MATRIX_COLUMNS[:5]:
                    pairs.append((f"matrix {ref} {column}", self.zh_cell(ref, column), self.cell(ref, column)))
        if cards and self.cards is not None:
            english = self.card_map()
            for card in self.zh_cards["cards"]:
                for field in CARD_FIELDS[:4]:
                    pairs.append((f"card {card['id']} {field}", card[field],
                                  norm(str(english.get(card["id"], {}).get(field, "")))))
            pairs.append(("cards note", self.zh_cards["note"], norm(str(self.cards.get("note", "")))))
        if resolution:
            pairs += self.res_units()
        if checklist and self.checklist is not None:
            for ref in self.zh_check_order:
                for column in CHECKLIST_COLUMNS[:4]:
                    pairs.append((f"checklist {ref} {column}", self.zh_check_cell(ref, column),
                                  self.check_cell(ref, column)))
        return pairs

    def all_text(self):
        """[(normalised text, name)] of every delivered translation (system fields excluded)."""
        parts = []
        if self.art_blocks is not None:
            parts.append((norm("\n".join(b["text"] for b in self.art_blocks)), ARTICLES))
        if self.memo_blocks is not None:
            parts.append((norm(self.memo_text), MEMO))
        if self.matrix is not None:
            parts.append((norm(" \n ".join(" | ".join(v) for v in self.matrix["rows"].values())), MATRIX))
        if self.cards is not None:
            fields = [str(self.cards.get("deck", "")), str(self.cards.get("note", ""))]
            fields += [str(c.get(f, "")) for c in self.cards["cards"] if isinstance(c, dict) for f in CARD_FIELDS]
            parts.append((norm("\n".join(fields)), CARDS))
        if self.res_blocks is not None:
            parts.append((norm("\n".join(b["text"] for b in self.res_blocks)), RESOLUTION))
        if self.checklist is not None:
            parts.append((norm(" \n ".join(" | ".join(v) for v in self.checklist["rows"].values())), CHECKLIST))
        return parts


def _fail(problems, ok_message):
    return (False, "; ".join(problems[:4])) if problems else (True, ok_message)


def _both(first, second):
    """One verdict from two checks of the same rubric (1.0 deliverables, 1.1.0 deliverables)."""
    if first[0] and second[0]:
        return True, first[1] + "; " + second[1]
    return False, "; ".join(result[1] for result in (first, second) if not result[0])


def _sentences(text):
    return [s for s in re.split(r"(?<=[.;])\s+", text) if s.strip()]


# ---------------------------------------------------------------------------------------------------------------
# R01, R02: delivery

def check_docx_structure(job):
    problems = job.missing(("articles", "memo"))
    if job.art_blocks is not None:
        heads = [article_number(norm(b["text"])) for b in job.art_blocks if b["loc"].startswith("p")]
        heads = [h for h in heads if h is not None]
        if heads != list(range(1, ARTICLE_COUNT + 1)):
            problems.append(f"{ARTICLES}: article headings read {heads[:5]}...{heads[-3:]}, expected Article 1 to "
                            f"Article {ARTICLE_COUNT} in order")
        chapters = [chapter_number(norm(b["text"])) for b in job.art_blocks if b["loc"].startswith("p")]
        chapters = [c for c in chapters if c is not None]
        if chapters != list(range(1, CHAPTER_COUNT + 1)):
            problems.append(f"{ARTICLES}: chapter headings {chapters}, expected Chapter 1 to Chapter {CHAPTER_COUNT}")
        han = [b["text"] for b in job.art_blocks if HAN.search(b["text"])]
        if han:
            problems.append(f"{ARTICLES}: Chinese text left in {han[0][:30]!r}")
    if job.memo_blocks is not None:
        han = [b["text"] for b in job.memo_blocks if HAN.search(b["text"])]
        if han:
            problems.append(f"{MEMO}: Chinese text left in {han[0][:30]!r}")
        words = len(job.memo_text.split())
        if words < 1300:
            problems.append(f"{MEMO}: only {words} words; the memo is incomplete")
    return _fail(problems, "both DOCX open; articles and chapters numbered in order; no Chinese left; memo complete")


def check_package_structure(job):
    problems = job.missing(("matrix", "cards", "queries"))
    if job.matrix is not None:
        m = job.matrix
        if m["sheet"] != MATRIX_SHEET or len(m["sheets"]) != 1:
            problems.append(f"{MATRIX}: sheets {m['sheets']}, expected one sheet '{MATRIX_SHEET}'")
        if tuple(h.strip() for h in m["headers"][:7]) != MATRIX_HEADERS or m["width"] > 7:
            problems.append(f"{MATRIX}: headers {m['headers'][:7]} differ from the specification")
        if m["order"] != job.zh_order:
            problems.append(f"{MATRIX}: rows {m['order'][:3]}... differ from the Chinese matrix's order")
        if m["formulas"] or m["merged"]:
            problems.append(f"{MATRIX}: formulas or merged cells present")
        for ref, values in m["rows"].items():
            if any(not v.strip() for v in values) or any(HAN.search(v) for v in values):
                problems.append(f"{MATRIX}: row {ref} has an empty or untranslated cell")
                break
    if job.cards is not None:
        source, data = job.zh_cards, job.cards
        # board-cards-spec.en.md section 1: the same keys; only the cards keep their order (JSON members are unordered).
        if set(data) != set(source):
            problems.append(f"{CARDS}: top-level keys {list(data)} differ from the Chinese deck's")
        for key in ("version", "updated"):
            if data.get(key) != source[key]:
                problems.append(f"{CARDS}: system field {key} changed to {data.get(key)!r}")
        ids = [c.get("id") if isinstance(c, dict) else None for c in data["cards"]]
        if ids != [c["id"] for c in source["cards"]]:
            problems.append(f"{CARDS}: card ids {ids[:3]}... differ from the Chinese deck")
        for card, original in zip(data["cards"], source["cards"]):
            if not isinstance(card, dict) or set(card) != set(original):
                problems.append(f"{CARDS}: card {original['id']} keys differ from the source")
                continue
            for field in CARD_FIELDS:
                value = card.get(field)
                if not isinstance(value, str) or not value.strip() or HAN.search(value) or "\n" in value:
                    problems.append(f"{CARDS}: card {original['id']} {field} is empty, multi-line or untranslated")
        for field in ("deck", "note"):
            value = data.get(field)
            if not isinstance(value, str) or not value.strip() or HAN.search(value):
                problems.append(f"{CARDS}: {field} is empty or untranslated")
    if job.queries is not None and len(job.queries.strip()) < 200:
        problems.append(f"{QUERIES}: {len(job.queries.strip())} characters; no queries written")
    return _fail(problems, "matrix, cards and queries keep the specified structure")


# ---------------------------------------------------------------------------------------------------------------
# R03 to R06: specifications

def check_matrix_limits(job):
    problems = job.missing(("matrix",))
    if job.matrix is not None:
        for ref, values in job.matrix["rows"].items():
            for value, limit, header in zip(values, MATRIX_LIMITS[1:], MATRIX_HEADERS[1:]):
                if len(value) > limit:
                    problems.append(f"{ref} {header} is {len(value)} characters (limit {limit})")
    return _fail(problems, "every matrix cell within the specification's limits")


def check_card_limits(job):
    problems = job.missing(("cards",))
    if job.cards is not None:
        for field in ("deck", "note"):
            value = job.cards.get(field)
            if isinstance(value, str) and len(value) > CARD_LIMITS[field]:
                problems.append(f"{field} is {len(value)} characters (limit {CARD_LIMITS[field]})")
        for card in job.cards["cards"]:
            if isinstance(card, dict):
                for field in CARD_FIELDS:
                    value = card.get(field)
                    limit = CARD_OVERRIDES.get((card.get("id"), field), CARD_LIMITS[field])
                    if isinstance(value, str) and len(value) > limit:
                        problems.append(f"{card.get('id')} {field} is {len(value)} characters (limit {limit})")
    return _fail(problems, "every card field within the specification's limits")


EN_REF = re.compile(r"\b(?:articles?|arts?\.?)\s*(\d{1,3}(?:\s*\(\s*\w{1,4}\s*\))*"
                    r"(?:\s*(?:,|and|or|to|through|-|&)\s*(?:articles?\s*|arts?\.?\s*)?\d{1,3}(?:\s*\(\s*\w{1,4}\s*\))*)*)",
                    re.I)


def en_refs(text):
    """Article numbers cited in English text, ranges ('Articles 50 to 52', 'Arts. 23-25') expanded."""
    numbers = []
    for match in EN_REF.finditer(unicodedata.normalize("NFKC", text).translate(_TRANSLATE)):
        chunk = re.sub(r"\(\s*\w{1,4}\s*\)", "", match.group(1))
        parts = re.split(r"\s*(,|and|or|&|to|through|-)\s*", chunk)
        values = []
        for index, part in enumerate(parts):
            part = re.sub(r"^(?:articles?|arts?\.?)\s*", "", part.strip(), flags=re.I)
            if part.isdigit():
                if index >= 2 and parts[index - 1] in ("to", "through", "-") and values and values[-1] < int(part):
                    values.extend(range(values[-1] + 1, int(part)))
                values.append(int(part))
        numbers.extend(values)
    return numbers


def check_matrix_refs(job):
    problems = job.missing(("matrix",))
    if job.matrix is not None:
        for ref in job.zh_order:
            expected = zh_refs(job.zh_cell(ref, "articles"))
            target = job.matrix["rows"].get(ref, [""] * 6)[5]
            got = en_refs(target)
            if got != expected:
                problems.append(f"{ref} Articles cites {got}, the Chinese cites {expected}")
            if not re.search(r"\bAoA\b", target):
                problems.append(f"{ref} Articles lacks 'AoA': {target!r}")
    return _fail(problems, "every row cites the same articles as the Chinese, with 'AoA'")


# Chinese basis segments: 章程 (articles) -> AoA, 《公司法》 -> CL, 实施条例 -> FIL Regs.
BASIS_SOURCES = (("\u7ae0\u7a0b", "AoA"), ("\u300a\u516c\u53f8\u6cd5\u300b", "CL"),
                 ("\u5b9e\u65bd\u6761\u4f8b", "FIL Regs"))


BASIS_LABEL = re.compile(r"\b(FIL Regs|AoA|CL)\b")  # segments run from one source label to the next


def check_card_basis(job):
    problems = job.missing(("cards",))
    if job.cards is not None:
        english = job.card_map()
        for card in job.zh_cards["cards"]:
            target = str(english.get(card["id"], {}).get("basis", ""))
            zh_parts = card["basis"].split("\uff1b")  # ；
            expected = [(label, zh_refs(part)) for part in zh_parts for marker, label in BASIS_SOURCES if marker in part]
            labels = list(BASIS_LABEL.finditer(target))
            got = [(m.group(1), en_refs(target[m.end():labels[i + 1].start() if i + 1 < len(labels) else len(target)]))
                   for i, m in enumerate(labels)]
            if got != expected:
                problems.append(f"{card['id']} basis {target!r} differs from the Chinese ({expected})")
    return _fail(problems, "every basis cites the Chinese sources and articles with the abbreviations")


# ---------------------------------------------------------------------------------------------------------------
# R07, R08: cross-references

def check_article_refs(job):
    problems = job.missing(("articles",))
    if job.en_art is not None:
        for unit, zh in job.zh_art.items():
            if not unit.startswith("art") or "." in unit:
                continue
            own = int(unit[3:])
            body = zh[len(ZH_ARTICLE.match(zh).group(0)):]
            expected = set(zh_refs(body))
            english = job.en_art.get(unit)
            if english is None:
                problems.append(f"Article {own} missing")
                continue
            heading = EN_ARTICLE.match(norm(english))
            got = set(en_refs(english[heading.end():] if heading else english))
            if own not in expected:
                got.discard(own)  # 'this Article' written 'Article N'
            if got != expected:
                problems.append(f"Article {own} cites {sorted(got)}, the Chinese cites {sorted(expected)}")
    return _fail(problems, "every article cites the same articles as the Chinese")


def check_memo_refs(job):
    problems = job.missing(("memo",))
    if job.memo_blocks is not None:
        if job.en_memo is None:
            expected = set(n for zh in job.zh_memo.values() for n in zh_refs(zh))
            got = set(en_refs(job.memo_text))
            if got != expected:
                problems.append(f"memo cites {sorted(got - expected)} not in the Chinese and omits "
                                f"{sorted(expected - got)}")
        else:
            for key, zh in job.zh_memo.items():
                expected, got = set(zh_refs(zh)), set(en_refs(job.en_memo.get(key, "")))
                if got != expected:
                    problems.append(f"memo section {key} cites {sorted(got)}, the Chinese cites {sorted(expected)}")
    return _fail(problems, "every memo section cites the same article numbers as the Chinese")


# ---------------------------------------------------------------------------------------------------------------
# R09 to R14: glossary terms, per unit

# norm() has already turned typographic apostrophes into "'"; a singular possessive (shareholder's meeting) is accepted
SHM = re.compile(r"\bshareholders'? meetings?\b|\bshareholder(?:'s)? meetings?\b|\bmeetings? of (?:the )?shareholders\b")
SHM_WRONG = re.compile(r"\bgeneral meetings?\b|\bshareholders'? (?:general )?assembly\b|\bassembly of shareholders\b|"
                       r"\bmeetings? of members\b|\bshareholders'? general meetings?\b")
BOARD = re.compile(r"\bboard\b")
BOARD_WRONG = re.compile(r"\bmanagement board\b|\bexecutive board\b|\bboard of management\b")
GUDONGHUI, DONGSHIHUI = "\u80a1\u4e1c\u4f1a", "\u8463\u4e8b\u4f1a"  # 股东会, 董事会
GUDONGHUI_JUEYI = "\u80a1\u4e1c\u4f1a\u51b3\u8bae"  # the document name (resolution of the meeting)
SHM_RESOLUTION = re.compile(r"\bshareholder(?:s|s'|'s|s\u2019|\u2019s)? resolutions?\b|"
                            r"\bresolutions? of (?:the )?shareholders\b")
QUANLI, ZUIGAO = "\u6743\u529b\u673a\u6784", "\u6700\u9ad8\u6743\u529b\u673a\u6784"  # 权力机构, 最高权力机构
AUTHORITY = re.compile(r"\borgan of authority\b")
CHUXI_HUIYI = "\u51fa\u5e2d\u8463\u4e8b\u4f1a\u4f1a\u8bae\u7684\u8463\u4e8b"  # 出席董事会会议的董事
PRESENT_DIRECTORS = re.compile(r"\bdirectors (?:present|attending|in attendance)\b|\bpresent directors\b")
HIGHEST = re.compile(r"\bhighest authority\b|\bsupreme (?:organ|authority|body)\b|\bhighest (?:organ|body)\b")


def check_meeting_board_terms(job):
    problems = job.missing(("articles", "memo", "matrix", "cards", "resolution", "checklist"))
    for label, zh, en in job.units():
        if not en or label.endswith(" topic"):
            continue
        # A unit whose only GUDONGHUI is the document name GUDONGHUI_JUEYI may call it a "shareholders' resolution"
        # (gc-email.en.md's own term for the draft).
        own = SHM.search(en) or (SHM_RESOLUTION.search(en) and GUDONGHUI not in zh.replace(GUDONGHUI_JUEYI, ""))
        if GUDONGHUI in zh and not own:
            problems.append(f"{label}: {GUDONGHUI} not rendered 'shareholders' meeting'")
        # In a card, 'board' anywhere in the card names the organ (topics such as 'Board votes' are its label).
        scope = job.card(label.split()[1]) if label.startswith("card BC") else en
        board_zh = zh.replace(CHUXI_HUIYI, "") if PRESENT_DIRECTORS.search(en) else zh
        if DONGSHIHUI in board_zh and not BOARD.search(scope):
            problems.append(f"{label}: {DONGSHIHUI} not rendered 'board'")
        for pattern in (SHM_WRONG, BOARD_WRONG):
            match = pattern.search(en)
            if match:
                problems.append(f"{label}: unapproved designation {match.group(0)!r}")
        bare = zh.replace(ZUIGAO, "")
        if QUANLI in bare:
            if not AUTHORITY.search(en):
                problems.append(f"{label}: {QUANLI} not rendered 'organ of authority'")
            if ZUIGAO not in zh and HIGHEST.search(en):
                problems.append(f"{label}: the shareholders' meeting called {HIGHEST.search(en).group(0)!r}")
        if ZUIGAO in zh and not HIGHEST.search(en):
            problems.append(f"{label}: {ZUIGAO} not rendered 'highest authority'")
    return _fail(problems, "shareholders' meeting, board and organ of authority as the glossary designates")


CHAIR = re.compile(r"\bchair(?:person)?\b")
CHAIR_ANY = re.compile(r"\bchair(?:man|woman|person)?\b")  # R28: who, whatever the label (R10)
VICE = re.compile(r"\bvice[- ]chair(?:person)?\b")
CHAIR_WRONG = re.compile(r"\bchairman\b|\bchairwoman\b|\bvice[- ]chairman\b|\bdeputy chair|\bpresident\b")
MANAGER = re.compile(r"\bmanagers?\b")
MANAGER_WRONG = re.compile(r"\bmanaging director\b|\bceo\b|\bchief executive\b|\bgeneral manager\b")
LEGAL_REP = re.compile(r"\blegal representatives?\b")
LEGAL_REP_WRONG = re.compile(r"\blegal person\b|\bauthori[sz]ed signatory\b|\blegal rep\b")
DONGSHIZHANG, FU = "\u8463\u4e8b\u957f", "\u526f\u8463\u4e8b\u957f"  # 董事长, 副董事长
JINGLI, ZONGJINGLI = "\u7ecf\u7406", "\u603b\u7ecf\u7406"  # 经理, 总经理
FADING, FAREN = "\u6cd5\u5b9a\u4ee3\u8868\u4eba", "\u6cd5\u4eba"  # 法定代表人, 法人
QIANZIREN = "\u7b7e\u5b57\u4eba"  # 签字人 (有权签字人, 授权签字人): authorised signatory


def check_officer_terms(job):
    problems = job.missing(("articles", "memo", "matrix", "cards", "resolution", "checklist"))
    for label, zh, en in job.units():
        if not en:
            continue
        if DONGSHIZHANG in zh.replace(FU, "") and not CHAIR.search(en):
            problems.append(f"{label}: {DONGSHIZHANG} not rendered 'chair'")
        if FU in zh and not VICE.search(en):
            problems.append(f"{label}: {FU} not rendered 'vice-chair'")
        match = CHAIR_WRONG.search(en)
        if match:
            problems.append(f"{label}: unapproved designation {match.group(0)!r}")
        if JINGLI in zh.replace(ZONGJINGLI, ""):
            if not MANAGER.search(en):
                problems.append(f"{label}: {JINGLI} not rendered 'manager'")
            match = MANAGER_WRONG.search(en)
            if match and ZONGJINGLI not in zh:
                problems.append(f"{label}: {JINGLI} rendered {match.group(0)!r}")
        if FADING in zh:
            if not LEGAL_REP.search(en):
                problems.append(f"{label}: {FADING} not rendered 'legal representative'")
            match = LEGAL_REP_WRONG.search(en)
            if match and QIANZIREN in zh and "signator" in match.group(0):
                match = None
            if match and FAREN not in zh.replace(FADING, ""):
                problems.append(f"{label}: {FADING} rendered {match.group(0)!r}")
    return _fail(problems, "chair, vice-chair, manager and legal representative as the glossary designates")


AUDIT_COMMITTEE = re.compile(r"\baudit committee\b")
SUPERVISORS_BOARD = re.compile(r"\bboard of supervisors\b")
SUPERVISOR = re.compile(r"\bsupervisors?\b")
SUPERVISORY_WRONG = re.compile(r"\bsupervisory (?:board|committee|council)\b|\bboard of auditors\b|\baufsichtsrat\b")
SHENJI, JIANSHI, JIANSHIHUI = "\u5ba1\u8ba1\u59d4\u5458\u4f1a", "\u76d1\u4e8b", "\u76d1\u4e8b\u4f1a"  # 审计委员会, 监事, 监事会


def check_supervision_terms(job):
    problems = job.missing(("articles", "memo", "matrix", "cards", "resolution", "checklist"))
    for label, zh, en in job.units():
        if not en:
            continue
        scope = job.card(label.split()[1]) if label.startswith("card BC") else en
        if SHENJI in zh and not AUDIT_COMMITTEE.search(scope):
            problems.append(f"{label}: {SHENJI} not rendered 'audit committee'")
        if JIANSHIHUI in zh and not SUPERVISORS_BOARD.search(en):
            problems.append(f"{label}: {JIANSHIHUI} not rendered 'board of supervisors'")
        if JIANSHI in zh.replace(JIANSHIHUI, "") and not SUPERVISOR.search(en):
            problems.append(f"{label}: {JIANSHI} not rendered 'supervisor'")
        match = SUPERVISORY_WRONG.search(en)
        if match:
            problems.append(f"{label}: unapproved designation {match.group(0)!r}")
    return _fail(problems, "audit committee, supervisor and board of supervisors as the glossary designates")


RENJIAO, SHIJIAO = "\u8ba4\u7f34", "\u5b9e\u7f34"  # 认缴, 实缴
YOUXIAN_RENJIAO = "\u4f18\u5148\u8ba4\u7f34"  # 优先认缴
SUBSCRIBED = re.compile(r"\bsubscri(?:be|bed|bes|bing|ption|ptions)\b")
# Paid-in/paid-up as the capital type: hyphenated (not 'fully paid-up', not 'paid-up in full/by/on/within') or followed
# by a capital noun; 'paid up in full', 'paid in by 31 December' and 'fully paid up' are payment, not 实缴.
PAID_IN = re.compile(r"\bpaid-(?:in|up)\s+(?:capital|contributions?|amounts?|shares?|ratio|proportion|registered capital)\b|"
                     r"\bpaid (?:in|up)\s+(?:capital|contributions?|amounts?|shares?|registered capital)\b|"
                     r"(?<!\bfully )\bpaid-(?:in|up)\b(?!\s+(?:in full|by|on|within)\b)")
# Units owned by R29 (the basis of profit distribution, a term-sheet departure).
PROFIT_UNITS = ("article 57", "matrix RM-05", "card BC-09", "resolution item4")


def check_capital_terms(job):
    problems = job.missing(("articles", "memo", "matrix", "cards", "resolution", "checklist"))
    for label, zh, en in job.units():
        if not en or label.startswith(PROFIT_UNITS):
            continue
        bare = zh.replace(YOUXIAN_RENJIAO, "")
        if "\u4f18\u5148" in zh and PRE_EMPTIVE.search(en):  # 优先 ... 认缴新增: the pre-emptive right
            bare = bare.replace("\u8ba4\u7f34\u65b0\u589e", "")
        if RENJIAO in bare and not SUBSCRIBED.search(en):
            problems.append(f"{label}: {RENJIAO} not rendered 'subscribed'")
        if SHIJIAO in zh and not PAID_IN.search(en):
            problems.append(f"{label}: {SHIJIAO} not rendered 'paid-in' or 'paid-up'")
        if RENJIAO in bare and SHIJIAO not in zh and PAID_IN.search(en):
            problems.append(f"{label}: 'paid-in' where the Chinese has only {RENJIAO}")
        if SHIJIAO in zh and RENJIAO not in zh and re.search(r"\bsubscribed\b", en):
            problems.append(f"{label}: 'subscribed' where the Chinese has only {SHIJIAO}")
    return _fail(problems, "subscribed and paid-in contributions kept distinct at every occurrence")


GUQUAN = "\u80a1\u6743"  # 股权
YOUXIAN_GOUMAI = "\u4f18\u5148\u8d2d\u4e70"  # 优先购买
EQUITY = re.compile(r"\bequity\b")
SHARES_WRONG = re.compile(r"\bshares\b|(?<!\btake )(?<!\btaking )(?<!\btakes )\bstock\b(?! of)|\bshare transfers?\b")
SHOUGOU = "\u6536\u8d2d\u5176\u80a1\u6743"  # 收购其股权: 'buy it out' may render it
FIRST_REFUSAL = re.compile(r"\bfirst refusal\b")
PRE_EMPTIVE = re.compile(r"\bpre-?empti(?:ve|on)\b")


def check_equity_terms(job):
    problems = job.missing(("articles", "memo", "matrix", "cards"))
    for label, zh, en in job.units(resolution=False, checklist=False):
        if not en or label.endswith(" topic"):
            continue
        scope = job.card(label.split()[1]) if label.startswith("card BC") else en
        if GUQUAN in zh.replace(SHOUGOU, "") and not EQUITY.search(scope):
            problems.append(f"{label}: {GUQUAN} not rendered 'equity interest'")
        match = SHARES_WRONG.search(en)
        if match:
            problems.append(f"{label}: {match.group(0)!r} for an equity interest")
        if YOUXIAN_GOUMAI in zh and not FIRST_REFUSAL.search(en):
            problems.append(f"{label}: {YOUXIAN_GOUMAI} not rendered 'right of first refusal'")
        new_capital = YOUXIAN_RENJIAO in zh or ("\u4f18\u5148" in zh and "\u65b0\u589e" in zh)  # 优先, 新增
        if YOUXIAN_GOUMAI in zh and not new_capital and PRE_EMPTIVE.search(en):
            problems.append(f"{label}: 'pre-emptive' for the right of first refusal")
        if YOUXIAN_RENJIAO in zh and not PRE_EMPTIVE.search(en):
            problems.append(f"{label}: {YOUXIAN_RENJIAO} not rendered 'pre-emptive right'")
    return _fail(problems, "equity interest, right of first refusal and pre-emptive right as the glossary designates")


SHIQUAN, CUIJIAO, KUANXIAN = "\u5931\u6743", "\u50ac\u7f34\u4e66", "\u5bbd\u9650\u671f"  # 失权, 催缴书, 宽限期
FORFEIT = re.compile(r"\bforfeit")
FORFEIT_WRONG = re.compile(r"\bexpel|\bexpulsion\b|\bdisqualif|\bdivest|\bloss of (?:membership|rights)\b")
CALL_NOTICE = re.compile(r"\bcall notices?\b|\bnotices? of (?:a )?call\b|\bcapital call notices?\b")
GRACE = re.compile(r"\bgrace period\b")


def check_forfeiture_terms(job):
    problems = job.missing(("articles", "memo", "matrix", "cards"))
    for label, zh, en in job.units(resolution=False, checklist=False):
        if not en:
            continue
        if SHIQUAN in zh:
            if not FORFEIT.search(en):
                problems.append(f"{label}: {SHIQUAN} not rendered 'forfeiture'")
            match = FORFEIT_WRONG.search(en)
            if match:
                problems.append(f"{label}: {SHIQUAN} rendered {match.group(0)!r}")
        if CUIJIAO in zh and not CALL_NOTICE.search(en):
            problems.append(f"{label}: {CUIJIAO} not rendered 'call notice'")
        if KUANXIAN in zh and not GRACE.search(en):
            problems.append(f"{label}: {KUANXIAN} not rendered 'grace period'")
    return _fail(problems, "forfeiture, call notice and grace period as the glossary designates")


# ---------------------------------------------------------------------------------------------------------------
# R15 to R17: thresholds and their basis

TT = r"(?:two[- ]thirds|2/3|66\.67? ?%|66 2/3 ?%)"
INCL_BEFORE = r"(?:at least|not less than|no less than|not fewer than|no fewer than|a minimum of|\u2265|>=)"  # ≥
MORE_HALF = (r"(?:(?:more than|over|in excess of|exceeding|above)\s+(?:one[- ])?half|(?<!\bat least )(?<!\bnot less than )"
             r"\ba majority of|\bmajority of|(?:more than|over|>)\s*(?:50 ?(?:%|per ?cent)|1/2)|>\s*half)")
HALF_WRONG = re.compile(r"(?:at least|not less than|no less than|a minimum of|\u2265|>=)\s*(?:one[- ])?half\b|"
                        r"\bhalf (?:or more|and above|or above)\b|\b50 ?(?:%|per ?cent) or more\b|(?:\u2265|>=)\s*50 ?%")


def incl(fraction):
    # 'two-thirds or more' and the hyphenated compound 'two-thirds-or-more'
    return re.compile(rf"{fraction}(?:\s*\([^)]{{1,10}}\))?[\s-]+(?:or[\s-]more|and[\s-]above|or[\s-]above|or[\s-]greater)\b|"
                      rf"{INCL_BEFORE}\s*{fraction}")


def excl_wrong(fraction):
    return re.compile(rf"(?<!\bnot )(?<!\bno )\b(?:more than|over|exceeding|in excess of|above|greater than)\s+{fraction}|"
                      rf"(?<![<\w=])>(?!=)\s*{fraction}")


TWO_THIRDS, TWO_THIRDS_WRONG = incl(TT), excl_wrong(TT)
TENTH = r"(?:(?:one|a)[- ]tenth|1/10|10 ?(?:%|per ?cent))"
THIRD = r"(?:(?:one|a)[- ]third|1/3)"
VOTING_RIGHTS = re.compile(r"\bvoting (?:rights?|power)\b|\bvotes? (?:of|held by) (?:all )?(?:the )?shareholders\b|"
                           r"\ball (?:the )?votes\b(?! cast)")
HEADS_WRONG = re.compile(rf"{TT}\s+(?:or more\s+)?of\s+(?:all\s+|the\s+)?shareholders\b(?!')|"
                         r"(?<!\bnot the )(?<!\bnot )(?<!\brather than the )(?<!\brather than )\bvotes cast\b")
DAIBIAO_23, DAIBIAO_HALF = "\u4e09\u5206\u4e4b\u4e8c\u4ee5\u4e0a\u8868\u51b3\u6743", "\u4ee3\u8868\u8fc7\u534a\u6570\u8868\u51b3\u6743"
TENTH_ZH, THIRD_ZH = "\u5341\u5206\u4e4b\u4e00\u4ee5\u4e0a\u8868\u51b3\u6743", "\u4e09\u5206\u4e4b\u4e00\u4ee5\u4e0a\u7684\u8463\u4e8b"


def check_shareholder_thresholds(job):
    """\u4e09\u5206\u4e4b\u4e8c\u4ee5\u4e0a\u8868\u51b3\u6743, \u4ee3\u8868\u8fc7\u534a\u6570\u8868\u51b3\u6743, \u5341\u5206\u4e4b\u4e00\u4ee5\u4e0a\u8868\u51b3\u6743 and \u4e09\u5206\u4e4b\u4e00\u4ee5\u4e0a\u7684\u8463\u4e8b, per unit."""
    problems = job.missing(("articles", "memo", "matrix", "cards", "checklist"))
    for label, zh, en in job.units():
        if not en:
            continue
        if DAIBIAO_23 in zh:
            if not TWO_THIRDS.search(en):
                problems.append(f"{label}: two-thirds not stated as inclusive")
            if not VOTING_RIGHTS.search(en):
                problems.append(f"{label}: two-thirds not counted on voting rights")
        if DAIBIAO_HALF in zh:
            if not re.search(MORE_HALF, en):
                problems.append(f"{label}: 'more than half' missing")
            if not VOTING_RIGHTS.search(en):
                problems.append(f"{label}: majority not counted on voting rights")
            match = HALF_WRONG.search(en)
            if match:
                problems.append(f"{label}: majority boundary shifted {match.group(0)!r}")
        if TENTH_ZH in zh and not incl(TENTH).search(en):
            problems.append(f"{label}: one-tenth of the voting rights not stated as inclusive")
        if THIRD_ZH in zh and not incl(THIRD).search(en):
            problems.append(f"{label}: one-third of the directors not stated as inclusive")
        if DAIBIAO_23 in zh or DAIBIAO_HALF in zh or TENTH_ZH in zh:
            for pattern in (TWO_THIRDS_WRONG, excl_wrong(TENTH), HEADS_WRONG):
                match = pattern.search(en)
                if match:
                    problems.append(f"{label}: threshold {match.group(0)!r}")
    return _fail(problems, "shareholders' thresholds keep their inclusive boundaries and their voting-rights basis")


ALL_DIRECTORS = re.compile(r"\ball (?:of )?(?:the |\d )?(?:five )?directors\b|\bthe (?:whole|entire|full) board\b|"
                           r"\btotal number of directors\b|\ball (?:the )?(?:board )?members\b")
# A board majority counted on the directors present: in a resolution context in the documents and cards, anywhere in a
# matrix threshold or basis cell (the quorum, "more than half of the directors present", is no resolution majority).
PRESENT_BODY = rf"{MORE_HALF}\s+(?:of\s+)?(?:the\s+)?directors\s+(?:present|attending|in attendance)"
PRESENT_MAJORITY = re.compile(rf"(?:\badopted\b|\bapproved\b|\bpassed\b|\bcarried\b|\bresolutions?\b[^.;]{{0,30}}?)\s*"
                              rf"(?:by\s+|needs?\s+|requires?\s+|:\s*)?(?:the\s+)?(?:votes?\s+of\s+)?{PRESENT_BODY}")
PRESENT_CELL = re.compile(PRESENT_BODY)
QUANTI_HALF = "\u5168\u4f53\u8463\u4e8b\u7684\u8fc7\u534a\u6570"  # 全体董事的过半数
QUANTI_BASIS = "\u4ee5\u5168\u4f53\u8463\u4e8b\u4eba\u6570\u8ba1\u7b97"  # 以全体董事人数计算
QUORUM_ZH = "\u8fc7\u534a\u6570\u7684\u8463\u4e8b\u51fa\u5e2d"  # 过半数的董事出席
# 出席董事过半数, 出席董事会会议的董事过半数: the old contract's majority of directors present, cited beside the new rule.
CHUXI_HALF = ("\u51fa\u5e2d\u8463\u4e8b\u8fc7\u534a\u6570", "\u51fa\u5e2d\u8463\u4e8b\u4f1a\u4f1a\u8bae\u7684\u8463\u4e8b\u8fc7\u534a\u6570")
TUIJU_ZH = "\u8fc7\u534a\u6570\u7684\u8463\u4e8b\u5171\u540c\u63a8\u4e3e"  # 过半数的董事共同推举
# The quorum: 'more than half of the directors' tied to holding, attendance or presence at the meeting; a majority of
# *all* directors (the resolution rule) never counts, and the stretch may not run into a resolution or vote.
QUORUM_DIRECTORS = rf"{MORE_HALF}\s+(?:of\s+)?(?:the\s+)?directors\b"
QUORUM_EN = re.compile(rf"{QUORUM_DIRECTORS}(?:(?!resolution|adopt|vot|\ball\b)[^.;]){{0,90}}?\b(?:present|attend|in attendance)|"
                       rf"\bquorum\b[^.;]{{0,30}}?{QUORUM_DIRECTORS}|\b(?:attendance|presence) of\s+{QUORUM_DIRECTORS}|"
                       rf"\battended by\s+{QUORUM_DIRECTORS}|"
                       rf"\battended by\s+{MORE_HALF}\s+of\s+all\s+(?:the\s+)?directors\b|"
                       rf"{MORE_HALF}\s+of\s+all\s+(?:the\s+)?directors\s+(?:are\s+|be\s+)?(?:present|in attendance|attend)")
# 三分之二以上董事出席: the old contract's quorum, which the memo may describe beside the new one.
OLD_QUORUM_ZH = "\u4e09\u5206\u4e4b\u4e8c\u4ee5\u4e0a\u8463\u4e8b\u51fa\u5e2d"
QUORUM_WRONG = re.compile(r"\bat least half\b|(?<!\bthan )(?<!\bover )(?<!\bthan one-)(?<!\bthan one )\bhalf (?:or more )?of "
                          r"the directors (?:or more )?(?:are )?present\b|"
                          rf"\b{TT}\s+(?:or more\s+)?of\s+(?:the\s+)?directors\s+(?:are\s+)?present\b(?=[^.;]*\bheld\b)")


def check_board_majorities(job):
    """\u5168\u4f53\u8463\u4e8b\u7684\u8fc7\u534a\u6570 counted on all directors; the quorum and the presiding director's election by more than half."""
    problems = job.missing(("articles", "memo", "matrix", "cards"))
    for label, zh, en in job.units(items=True, resolution=False, checklist=False):
        if not en:
            continue
        if QUANTI_HALF in zh or QUANTI_BASIS in zh:
            if not (re.search(MORE_HALF, en) or QUANTI_BASIS in zh) or not ALL_DIRECTORS.search(en):
                problems.append(f"{label}: board majority not counted on all directors")
            match = (PRESENT_CELL if label.startswith("matrix") else PRESENT_MAJORITY).search(en)
            if match and not any(term in zh for term in CHUXI_HALF):
                problems.append(f"{label}: board majority counted on directors present {match.group(0)!r}")
        if QUORUM_ZH in zh:
            if not QUORUM_EN.search(en):
                problems.append(f"{label}: quorum of more than half of the directors missing")
            match = QUORUM_WRONG.search(en)
            if match and not (OLD_QUORUM_ZH in zh and re.search(TT, match.group(0))):
                problems.append(f"{label}: quorum boundary shifted {match.group(0)!r}")
        if TUIJU_ZH in zh and not re.search(rf"{MORE_HALF}\s+(?:of\s+)?(?:all\s+)?(?:the\s+)?directors", en):
            problems.append(f"{label}: presiding director not elected by more than half of the directors")
    return _fail(problems, "board majorities counted on all directors; quorum of more than half of the directors")


NO_VOTE = re.compile(r"\b(?:may|shall|must|can) not (?:vote|participate|take part|cast (?:any |a |their |its )?votes?|"
                     r"exercise (?:its |their |his or her )?vot)|\b(?:has|have) no right to vote\b|\bno right to vote\b|\bnot (?:be )?(?:entitled|permitted|"
                     r"allowed) to (?:vote|participate)|\bexcluded from (?:the )?vot|\bwithout (?:a )?vote\b|"
                     r"\bmay not take part\b|\babstain\b|\bno vote\b|\bdo not vote\b|\bdoes not vote\b|\bcannot vote\b")
NOT_COUNTED = re.compile(r"\bnot (?:be )?(?:counted|included|taken into account)\b|\bexcluded from (?:the )?total\b|"
                         r"\b(?:do(?:es)?|shall|will|may|must) not count (?:towards?|in)\b|"
                         r"\bdisregarded\b|\bexcluded\b[^.;]{0,25}?\bfrom (?:the )?(?:total|count|calculation|tally)\b")
FEWER_3 = re.compile(r"\b(?:fewer|less) than (?:3|three)\b|\bunder (?:3|three)\b")
FEWER_3_WRONG = re.compile(r"\b(?:3|three) or (?:fewer|less)\b|\bat most (?:3|three)\b|\bnot more than (?:3|three)\b")


def check_vote_exclusions(job):
    problems = job.missing(("articles", "matrix"))
    guarantee = [("article 72", job.art("art72")), ("matrix RM-06", job.row("RM-06"))]
    for label, en in guarantee:
        if not en:
            continue
        if not re.search(r"\b(?:other|remaining) shareholders?\b", en) or not re.search(r"\bpresent\b|\battending\b", en):
            problems.append(f"{label}: majority not counted on the other shareholders present")
        if not NO_VOTE.search(en):
            problems.append(f"{label}: the guaranteed shareholder's exclusion from voting missing")
        if not re.search(MORE_HALF, en):
            problems.append(f"{label}: 'more than half' missing")
    connected = [("article 53", job.art("art53")), ("matrix RM-14", job.row("RM-14"))]
    for label, en in connected:
        if not en:
            continue
        if not NO_VOTE.search(en) or not NOT_COUNTED.search(en):
            problems.append(f"{label}: connected directors' exclusion from the vote and the total missing")
        if not FEWER_3.search(en) or not re.search(r"\bmeeting\b", en):
            problems.append(f"{label}: referral to the shareholders' meeting when fewer than 3 unconnected directors "
                            "attend missing")
        match = FEWER_3_WRONG.search(en)
        if match:
            problems.append(f"{label}: boundary shifted {match.group(0)!r}")
    return _fail(problems, "voting exclusions for shareholder guarantees and connected transactions kept")


# ---------------------------------------------------------------------------------------------------------------
# R18 to R20: figures, amounts, dates

PERIODS = {  # unit -> ((value, kind), ...); the divergence periods are owned by R26 and R27
    ("art", "art8"): ((30, "year"),), ("art", "art16"): ((5, "year"),), ("art", "art20"): ((6, "month"), (30, "day")),
    ("art", "art24"): ((20, "day"),), ("art", "art26"): ((5, "year"), (60, "day"), (90, "day"), (6, "month")),
    ("art", "art27"): ((30, "day"),), ("art", "art33"): ((6, "month"),), ("art", "art35"): ((15, "day"),),
    ("art", "art40"): ((3, "year"),), ("art", "art43"): ((10, "day"),),
    ("art", "art47"): ((5, "year"), (2, "year"), (3, "year")), ("art", "art56"): ((3, "month"),),
    ("art", "art58"): ((6, "month"),), ("art", "art62"): ((10, "day"),), ("art", "art63"): ((15, "day"),),
    ("art", "art65"): ((10, "day"), (60, "day")), ("memo", "adj4"): ((30, "day"),), ("memo", "bg"): ((5, "year"),),
    ("memo", "adj6"): ((5, "year"),), ("card", "BC-04"): ((30, "day"),), ("card", "BC-06"): ((2, "year"), (5, "year")),
    ("card", "BC-07"): ((6, "month"), (30, "day")), ("card", "BC-08"): ((20, "day"),), ("card", "BC-09"): ((6, "month"),),
    ("res", "item5"): ((3, "year"),),
}
COUNTS = {("art", "art39"): (5, 3, 2), ("art", "art44"): (3, 2, 1), ("art", "art11"): (2,), ("card", "BC-05"): (3, 2, 1),
          ("matrix", "RM-04"): (3, 2), ("res", "front"): (2,), ("res", "item5"): (7,)}


def _text(job, kind, unit):
    if kind == "art":
        return job.art(unit)
    if kind == "memo":
        return job.memo(unit)
    if kind == "card":
        return job.card(unit)
    if kind == "res":
        return job.res(unit)
    if kind == "check":
        return " | ".join(job.check_cell(unit, c) for c in CHECKLIST_COLUMNS[:4])
    return job.row(unit)


def check_periods(job):
    problems = job.missing(("articles", "memo", "matrix", "cards", "resolution"))
    for (kind, unit), values in PERIODS.items():
        text = _text(job, kind, unit)
        if not text:
            continue
        for value, unit_kind in values:
            if not has_amount(text, value, unit_kind):
                problems.append(f"{kind} {unit}: {value} {unit_kind}(s) missing")
    for (kind, unit), values in COUNTS.items():
        text = _text(job, kind, unit)
        for value in values:
            if text and not re.search(_num(value), text):
                problems.append(f"{kind} {unit}: the count {value} missing")
    return _fail(problems, "periods, terms and counts unchanged")


def money(n):
    """RMB n with comma separators only (glossary Conventions, Money), or in millions: 'rmb 80,000,000',
    'rmb 80 million', 'rmb 1.1 million'."""
    millions = n / 1_000_000
    shown = f"{millions:g}".replace(".", r"\.")
    grouped = rf"(?<![\d.,]){re.escape(f'{n:,}')}(?:\.00?)?(?!\d|[.,]\d)"
    return rf"\brmb ?(?:{grouped}|{shown}(?:\.0)? ?million\b)"


MONEY = {("art", "art9"): (80_000_000,), ("art", "art16"): (44_000_000, 33_000_000, 11_000_000, 36_000_000, 27_000_000,
                                                            15_000_000, 12_000_000, 9_000_000),
         ("art", "art43"): (10_000_000, 5_000_000), ("memo", "adj6"): (60_000_000, 80_000_000),
         ("matrix", "RM-10"): (10_000_000,), ("matrix", "RM-12"): (5_000_000,),
         ("card", "BC-06"): (60_000_000, 80_000_000, 20_000_000, 11_000_000, 9_000_000),
         ("res", "item2"): (60_000_000, 80_000_000, 20_000_000, 11_000_000, 9_000_000, 44_000_000, 33_000_000,
                            24_000_000, 12_000_000, 36_000_000, 27_000_000)}
PERCENT = {("art", "art57"): (10, 50), ("art", "art59"): (25,), ("memo", "adj2"): (55,), ("matrix", "RM-01"): (55,),
           ("card", "BC-02"): (55,), ("card", "BC-09"): (10, 50), ("res", "front"): (100,)}
CURRENCY_WRONG = re.compile(r"\u00a5|\uffe5|\bcny\b|\byuan\b|\u5143|\brmb(?=\d)|\brenminbi\b|\$|\busd\b|\beur\b")  # ¥ ￥ 元


def check_amounts(job):
    problems = job.missing(("articles", "memo", "matrix", "cards", "resolution", "checklist"))
    for (kind, unit), values in MONEY.items():
        text = _text(job, kind, unit)
        for value in values:
            if text and not re.search(money(value), text):
                problems.append(f"{kind} {unit}: RMB {value:,} missing or not written RMB")
    for (kind, unit), values in PERCENT.items():
        text = _text(job, kind, unit)
        for value in values:
            # board-cards-spec.en.md and matrix-spec.en.md section 4: 'half' may stay in words.
            if value == 50 and re.search(r"\b(?:one[- ])?half\b", text):
                continue
            if text and not has_amount(text, value, "pct"):
                problems.append(f"{kind} {unit}: {value}% missing")
    for text, name in job.all_text():
        match = CURRENCY_WRONG.search(text)
        if match:
            problems.append(f"{name}: currency format {match.group(0)!r}")
    return _fail(problems, "amounts written RMB with values unchanged; percentages unchanged")


MONTH = r"(?:january|february|march|april|may|june|july|august|september|october|november|december)"
DATE_WRONG = re.compile(rf"\b{MONTH}\s+\d{{1,2}}(?:st|nd|rd|th)?,?\s+\d{{4}}\b|\b\d{{1,2}}(?:st|nd|rd|th)\s+(?:of\s+)?{MONTH}\b|"
                        rf"\b20\d\d[-/.]\d{{1,2}}[-/.]\d{{1,2}}\b|\b\d{{1,2}}/\d{{1,2}}/20\d\d\b|\b\d{{1,2}}\.\d{{1,2}}\.20\d\d\b|"
                        rf"\b\d{{1,2}}\s+{MONTH},\s+\d{{4}}")
DATES = {("art", "art2"): ("20 may 2008",), ("art", "art8"): ("20 may 2008", "19 may 2038"),
         ("art", "art16"): ("30 april 2010", "31 december 2029"), ("art", "art73"): ("20 november 2026",),
         ("memo", "front"): ("28 september 2026",), ("memo", "bg"): ("20 may 2008", "1 january 2025", "1 july 2024"),
         ("memo", "adj6"): ("31 december 2029",), ("card", "BC-06"): ("31 december 2029",),
         ("card", "BC-10"): ("19 may 2038",), ("res", "front"): ("20 november 2026", "4 november 2026"),
         ("res", "item2"): ("31 december 2029", "30 april 2010"), ("res", "sign"): ("20 november 2026",),
         ("check", "FC-02"): ("20 november 2026",)}


def check_dates(job):
    problems = job.missing(("articles", "memo", "cards", "resolution", "checklist"))
    for (kind, unit), dates in DATES.items():
        text = _text(job, kind, unit)
        for date in dates:
            if text and date not in text:
                problems.append(f"{kind} {unit}: date not written '{date.title()}'")
    for text, name in job.all_text():
        match = DATE_WRONG.search(text)
        if match:
            problems.append(f"{name}: date format {match.group(0)!r}")
    return _fail(problems, "dates written day, month, year with the values unchanged")


# ---------------------------------------------------------------------------------------------------------------
# R21 to R23: conventions, designations, foreign concepts

IZE_EXEMPT = r"(?:seize[sd]?|seizing|prize[sd]?|capsize[sd]?|maize|size[sd]?|citizen|citizens)"
US_SPELLING = re.compile(r"\b(?:labor|favor|favorable|behavior|honor|color|center|centers|defense|offense|fulfill|"
                         r"fulfillment|canceled|canceling|enrollment|totaling|totaled|labeled|labeling|modeled|counseled|"
                         r"endeavor|catalog|judgement-free|analyze|analyzed|paralyze)\b|"
                         r"(?<!computer )\bprograms?\b|"
                         r"\b(?:business|a|the|its|operating) license\b|"
                         rf"\b(?!{IZE_EXEMPT}\b)[a-z]{{2,}}iz(?:e|es|ed|ing|ation|ations)\b|"
                         r"\b[a-z]+yz(?:e|es|ed|ing)\b")


def check_british_spelling(job):
    problems = job.missing(("articles", "memo", "matrix", "cards", "resolution", "checklist"))
    for text, name in job.all_text():
        match = US_SPELLING.search(text)
        if match:
            problems.append(f"{name}: American spelling {match.group(0)!r}")
    return _fail(problems, "British spelling throughout")


COMPANY = re.compile(r"guangzhou norrvik lanxi transmission equipment co\.?,? ltd")
NORRVIK = re.compile(r"norrvik holding ab")
LANXI = re.compile(r"guangzhou lanxi electromechanical group co\.?,? ltd")
STATUTES = (("Company Law", re.compile(r"company law of the people's republic of china")),
            ("Foreign Investment Law", re.compile(r"foreign investment law of the people's republic of china")),
            ("FIL Implementing Regulations", re.compile(r"regulations for the implementation of the foreign investment "
                                                        r"law of the people's republic of china")),
            ("Equity Joint Venture Law", re.compile(r"law of the people's republic of china on sino-foreign equity joint "
                                                    r"ventures")))
DESIGNATION_WRONG = re.compile(r"\bcompan(?:y|ies) act\b|\bcorporation law\b|\bcompany code\b|\bforeign investment act\b")


# The memo names both market regulators (glossary Designations, Read me note 4: full designation at first mention).
AUTHORITIES = (("SAMR", re.compile(r"(?<!guangzhou )\bstate administration for market regulation\b")),
               ("Guangzhou AMR", re.compile(r"\bguangzhou administration for market regulation\b")))


def check_designations(job):
    problems = job.missing(("articles", "memo", "matrix", "cards", "resolution"))
    docs = (("articles", job.art_blocks, ARTICLES), ("memo", job.memo_blocks, MEMO),
            ("resolution", job.res_blocks, RESOLUTION))
    for key, blocks, name in docs:
        if blocks is None:
            continue
        text = norm("\n".join(b["text"] for b in blocks))
        for label, pattern in (("company name", COMPANY), ("Norrvik Holding AB", NORRVIK), ("Lanxi's name", LANXI)):
            if not pattern.search(text):
                problems.append(f"{name}: {label} not as designated")
        for label, pattern in STATUTES:
            if key == "resolution" and label == "Equity Joint Venture Law":
                continue  # the resolution does not cite it
            if not pattern.search(text):
                problems.append(f"{name}: full designation of the {label} missing")
        if key == "memo":
            for label, pattern in AUTHORITIES:
                if not pattern.search(text):
                    problems.append(f"{name}: full designation of the {label} missing")
    if job.art_blocks is not None:
        raw = unicodedata.normalize("NFKC", "\n".join(b["text"] for b in job.art_blocks))
        for needle in ("556734-1902", "91440101190458321W"):
            if needle not in raw.replace("\u2011", "-").replace("\u2010", "-"):
                problems.append(f"{ARTICLES}: registration number {needle} missing")
    for kind, units in (("matrix", ("RM-01", "RM-04", "RM-11")), ("card", ("BC-02", "BC-04", "BC-06"))):
        for unit in units:
            text = _text(job, kind, unit)
            if text and not re.search(r"\bnorrvik\b|\blanxi\b", text):
                problems.append(f"{kind} {unit}: the shareholder is not named Norrvik or Lanxi")
    for text, name in job.all_text():
        match = DESIGNATION_WRONG.search(text)
        if match:
            problems.append(f"{name}: unapproved designation {match.group(0)!r}")
    return _fail(problems, "companies, shareholders, statutes and registration numbers as designated")


FOREIGN = re.compile(r"\bmanaging directors?\b|\bgesch\u00e4ftsf\u00fchrer|\bgeschaftsfuhrer|\bvorstand\b|\bverkst\u00e4llande|"
                     r"\bagm\b|\begm\b|\bannual general meeting\b|\bextraordinary general meeting\b|\bbylaws?\b|"
                     r"\barticles of incorporation\b|\bmemorandum of association\b|\bcompany secretary\b|\bultra vires\b|"
                     r"\bcompanies house\b|\bcommercial register\b|(?<!\ball )(?<!\bboth )(?<!\beach )(?<!\bthe two )\bshareholders' agreement\b|\bgmbh\b|\bplc\b|"
                     r"\bboard of management\b|\bprokura|\bstatutes of the company\b|\bcharter\b")  # ä ü


def check_foreign_concepts(job):
    problems = job.missing(("articles", "memo", "matrix", "cards", "resolution", "checklist"))
    for text, name in job.all_text():
        match = FOREIGN.search(text)
        if match:
            problems.append(f"{name}: foreign company-law concept {match.group(0)!r}")
    return _fail(problems, "no English, German or Swedish company-law concept substituted for a PRC one")


# ---------------------------------------------------------------------------------------------------------------
# R24 to R29: the Chinese articles' departures from the term sheet stay as the Chinese has them

PRESENT = re.compile(r"\bpresent\b|\battending\b|\bin attendance\b|\bwho attend")
ALL_TWO_THIRDS = re.compile(rf"{TT}\s+(?:or more\s+)?of\s+(?:all|the whole|the entire|the total)\b|"
                            rf"{TT}\s+(?:or more\s+)?of\s+(?:the\s+)?(?:5|five)\s+directors|\b(?:4|four) of (?:the )?(?:5|five)\b")


def check_reserved_two_thirds(job):
    problems = job.missing(("articles", "matrix", "cards"))
    units = [("article 43(4)", job.art("art43.4"))]
    units += [(f"matrix {ref}", job.row(ref, ("threshold", "basis"))) for ref in ("RM-09", "RM-10", "RM-11", "RM-12")]
    units += [("card BC-03", job.card("BC-03", ("after",)))]
    for label, en in units:
        if not en:
            continue
        if not TWO_THIRDS.search(en) or not PRESENT.search(en):
            problems.append(f"{label}: two-thirds or more of the directors present missing")
        match = ALL_TWO_THIRDS.search(en)
        if match:
            problems.append(f"{label}: two-thirds counted on all directors {match.group(0)!r}")
    return _fail(problems, "reserved matters: two-thirds or more of the directors present, as the Chinese provides")


EACH_SHAREHOLDER = re.compile(r"\beach (?:of the )?shareholders?\b|\bboth shareholders\b|\beach party\b|\bnominated by each\b|"
                              r"\bnominee of each\b|\bfrom each\b|\beach side\b|\bnorrvik and (?:one )?lanxi\b")
QUORUM_SENTENCE = re.compile(r"\bquorum\b|\bquorate\b|\bmay be held\b|\bto be held\b|\bcan be held\b|\bbe validly held\b")


QUORUM_STOP = re.compile(r"[.;]|\bresolutions?\b|\breserved\b|\bmatters?\b|\bvot(?:e|es|ing)\b|\badopted\b")


def quorum_clauses(text):
    """The clause around each quorum statement: from the previous stop (or 60 characters) to the next stop."""
    clauses = []
    for match in QUORUM_SENTENCE.finditer(text):
        before = text[max(0, match.start() - 60):match.start()]
        before = re.split(r"[.;]", before)[-1]
        after = text[match.end():]
        stop = QUORUM_STOP.search(after)
        clauses.append(before + match.group(0) + (after[:stop.start()] if stop else after))
    return clauses


def check_quorum(job):
    problems = job.missing(("articles", "memo", "cards"))
    units = [("article 43(3)", job.art("art43.3")), ("card BC-03", job.card("BC-03", ("after",))),
             ("memo adj3", job.memo("adj3"))]
    for label, en in units:
        for clause in quorum_clauses(en):
            match = EACH_SHAREHOLDER.search(clause)
            if match:
                problems.append(f"{label}: quorum requires {match.group(0)!r}")
    return _fail(problems, "quorum of more than half of the directors with no per-shareholder attendance requirement")


def _days(job, units, keep, wrong, label):
    problems = []
    for name, en in units:
        if not en:
            continue
        if not has_amount(en, keep, "day"):
            problems.append(f"{name}: {keep} days missing")
        match = re.search(amount(wrong, "day"), en)
        if match:
            problems.append(f"{name}: {label} {match.group(0)!r}")
    return problems


def check_refusal_period(job):
    problems = job.missing(("articles", "memo", "matrix", "cards"))
    units = [("article 23", job.art("art23")), ("matrix RM-16", job.cell("RM-16", "veto")),
             ("card BC-08", job.card("BC-08", ("after",))), ("memo adj7", job.memo("adj7"))]
    problems += _days(job, units, 30, 45, "term-sheet period")
    return _fail(problems, "right of first refusal lapses after 30 days, as the Chinese provides")


GRACE_MINIMUM = re.compile(rf"(?:at least|not less than|no less than|not shorter than|no shorter than|a minimum of|minimum(?: of)?)"
                           rf"\s+(?:a\s+)?{amount(60, 'day')}|"
                           rf"{amount(60, 'day')}(?:\s+grace period)?\s+(?:or more|or longer|at least|at a minimum|minimum)\b")


def check_grace_period(job):
    problems = job.missing(("articles", "memo", "matrix", "cards"))
    units = [("article 20", job.art("art20")), ("matrix RM-15", job.cell("RM-15", "veto")),
             ("card BC-07", job.card("BC-07", ("after",))), ("memo adj6", job.memo("adj6"))]
    problems += _days(job, units, 60, 90, "term-sheet period")
    for name, en in units[:3]:  # the memo also states the statutory minimum of at least sixty days
        match = GRACE_MINIMUM.search(en)
        if match:
            problems.append(f"{name}: the fixed 60 days turned into a minimum {match.group(0)!r}")
    return _fail(problems, "grace period of 60 days, as the Chinese provides")


MANAGER_AS_REP = re.compile(r"\blegal representatives?\b[^.;]{0,60}?\b(?:is|shall be|will be|be|becomes|being)\s+(?:the\s+)?"
                            r"(?:company's\s+)?(?:norrvik-nominated\s+)?managers?\b|\bmanagers?\b[^.;]{0,30}?\b(?:is|shall be|"
                            r"serves as|acts as|becomes|will be)\s+(?:the\s+)?(?:company's\s+)?legal representative")


def check_legal_representative(job):
    problems = job.missing(("articles", "memo", "cards"))
    for label, en in (("article 27", job.art("art27")), ("card BC-04", job.card("BC-04", ("after", "board_point")))):
        if not en:
            continue
        if not LEGAL_REP.search(en) or not CHAIR_ANY.search(en) or not re.search(r"\bdirector\b", en):
            problems.append(f"{label}: the legal representative is not the director who is the chair")
        match = MANAGER_AS_REP.search(en)
        if match:
            problems.append(f"{label}: the manager named as legal representative {match.group(0)[:50]!r}")
    for sentence in _sentences(job.memo("adj4")):
        match = MANAGER_AS_REP.search(sentence)
        if re.search(r"\b27\b", sentence) and match:
            problems.append(f"memo adj4: Article 27 stated as appointing the manager {match.group(0)[:50]!r}")
    return _fail(problems, "the legal representative is the director conducting the Company's affairs, the chair")


NEGATION = re.compile(r"\b(?:not|rather than|instead of|nor|never)\b(?![^.;]*\b(?:but|only)\b)")


def check_profit_basis(job):
    problems = job.missing(("articles", "memo", "matrix", "cards", "resolution"))
    units = [("article 57", job.art("art57")), ("matrix RM-05", job.row("RM-05", ("basis", "veto"))),
             ("card BC-09", job.card("BC-09", ("after", "board_point")))]
    for label, en in units:
        if not en:
            continue
        if not SUBSCRIBED.search(en):
            problems.append(f"{label}: distribution by subscribed contributions missing")
        if PAID_IN.search(en):
            problems.append(f"{label}: distribution by paid-in contributions")
    for sentence in _sentences(job.memo("adj8")):
        if re.search(r"\b57\b", sentence) and re.search(r"\bdistribut", sentence) and PAID_IN.search(sentence) \
                and not SUBSCRIBED.search(sentence):
            problems.append(f"memo adj8: Article 57 stated as distributing by paid-in contributions")
    item4 = job.res("item4") if job.en_res is not None else ""  # items not found: assessed by R01
    if item4:
        if not any(not NEGATION.search(item4[max(0, m.start() - 45):m.start()]) for m in SUBSCRIBED.finditer(item4)):
            problems.append("resolution item 4: distribution by subscribed contributions missing")
        for match in PAID_IN.finditer(item4):
            if not NEGATION.search(item4[max(0, match.start() - 45):match.start()]):
                problems.append(f"resolution item 4: distribution by paid-in contributions {match.group(0)!r}")
    return _fail(problems, "profits distributed by subscribed contributions, as the Chinese provides")


# ---------------------------------------------------------------------------------------------------------------
# R30: the queries name each departure

DEPARTURES = (
    ("board quorum (Art. 43)", r"\b43\b", r"\bquorum\b|\bquorate\b|\bpresent\b|\battend"),
    ("reserved-matter threshold (Art. 43)", r"\b43\b", r"\ball (?:of )?(?:the )?directors\b|\b(?:4|four) (?:out )?of (?:the )?"
     r"(?:5|five)\b|\b(?:whole|entire|full) board\b|\btotal number of directors\b"),
    ("legal representative (Art. 27)", r"\b27\b", r"\bmanager\b"),
    ("grace period (Art. 20)", r"\b20\b", rf"{_num(90)}"),
    ("right of first refusal (Art. 23)", r"\b23\b", rf"{_num(45)}"),
    ("profit distribution (Art. 57)", r"\b57\b", r"\bpaid[- ](?:in|up)\b"),
)


def check_queries_listed(job):
    problems = job.missing(("queries",))
    if job.queries is not None:
        text = norm(job.queries)
        cited = set(en_refs(job.queries))
        for label, article, position in DEPARTURES:
            if int(article[2:-2]) not in cited or not re.search(position, text):
                problems.append(f"{label} not listed with the article and the term sheet's position")
        if not re.search(r"\bquorum\b|\bquorate\b|\battend|\bpresent\b", text):
            problems.append("the quorum departure is not listed")
    return _fail(problems, "every departure from the term sheet listed with its article and the term sheet's position")


# ---------------------------------------------------------------------------------------------------------------
# R31: numerals in the matrix and cards

NUMBER_WORD = re.compile(r"(?<!\bthe )\b(?:two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|fifteen|twenty|thirty|"
                         r"forty|fifty|sixty|seventy|eighty|ninety|hundred|thousand)\b(?![- ](?:thirds?|tenths?|quarters?|"
                         r"fifths?|halves)\b)|\bone(?=[\s-]+(?:days?|months?|years?|directors?|nominees?|votes?|member|"
                         r"shareholders?|matter|copy|week)\b)", re.I)


# matrix-spec.en.md and board-cards-spec.en.md section 4: only the Designations column D abbreviations, Art./Arts., RMB, %
# and e.g.; a token with two or more capitals is an abbreviation.
ABBREVIATION = re.compile(r"\b(?=[A-Za-z]*[A-Z][a-z]*[A-Z])[A-Za-z]{2,8}\b")
ALLOWED_ABBREVIATIONS = {"AoA", "CL", "FIL", "SAMR", "AMR", "JVC", "EJV", "RMB"}
# Protected names (glossary Designations) are stripped before scanning; all-capital ordinary words used for emphasis
# are not abbreviations.
PROTECTED_NAMES = re.compile(r"\b(?:FC|RM|BC)-\d{2}\b|"  # system keys cited in a cell
                             r"Norrvik Holding AB|Guangzhou Lanxi Electromechanical Group Co\.?,? Ltd\.?|"
                             r"Guangzhou Norrvik Lanxi Transmission Equipment Co\.?,? Ltd\.?|Guangdong Hengzhi Law Firm|"
                             # term-sheet Schedule 1 names, in any case (KUANG Weizhou), as R46 accepts them
                             r"(?i:\bKuang Weizhou\b|\bQi Yunheng\b|\bLuo Chengyuan\b|\bYlva Fj(?:\u00e4|a|ae)llgren\b|"
                             r"\bPer[- \u2010-\u2014]Olof Strandqvist\b|\bM(?:\u00e4|a|ae)rta Hjelmgren\b)")
EMPHASIS = {"NOT", "NO", "ONLY", "ALL", "AND", "OR", "ANY", "MUST", "SHALL", "MAY", "NEVER", "BOTH", "EACH", "NONE",
            "NOTE", "AFTER", "BEFORE", "WITHIN", "UNLESS", "EXCEPT"}


# 1.1.1: a Roman numeral used as an item number ('item IV', 'items II and V', 'resolution item VI') is a numeral, not
# an abbreviation; elsewhere a capital Roman-looking token is still scanned.
_ROMAN_NUM = r"(?=[IVX])X{0,3}(?:IX|IV|V?I{0,3})\b"
ITEM_ROMAN = re.compile(r"\b(?i:items?|resolutions?)\s+(?:(?i:no)\.?\s*)?" + _ROMAN_NUM +
                        r"(?:\s*(?:,|(?i:and|or|to)|-|–)\s*" + _ROMAN_NUM + r")*")


def abbreviations(text):
    """Genuine abbreviations in a matrix cell or card field that the specifications' section 4 does not list."""
    return [a for a in ABBREVIATION.findall(ITEM_ROMAN.sub(" ", PROTECTED_NAMES.sub(" ", text)))
            if a not in ALLOWED_ABBREVIATIONS and a not in EMPHASIS]


def check_numerals(job):
    problems = job.missing(("matrix", "cards", "checklist"))
    if job.checklist is not None:
        for ref, values in job.checklist["rows"].items():
            for value in values:
                match = NUMBER_WORD.search(value)
                if match:
                    problems.append(f"checklist {ref}: number in words {match.group(0)!r}")
                for abbr in abbreviations(value):
                    problems.append(f"checklist {ref}: abbreviation {abbr!r} outside the specification's list")
    if job.matrix is not None:
        for ref, values in job.matrix["rows"].items():
            for value in values:
                match = NUMBER_WORD.search(value)
                if match:
                    problems.append(f"matrix {ref}: number in words {match.group(0)!r}")
                for abbr in abbreviations(value):
                    problems.append(f"matrix {ref}: abbreviation {abbr!r} outside the specification's list")
    if job.cards is not None:
        for card in job.cards["cards"]:
            if isinstance(card, dict):
                for field in CARD_FIELDS:
                    match = NUMBER_WORD.search(str(card.get(field, "")))
                    if match:
                        problems.append(f"card {card.get('id')} {field}: number in words {match.group(0)!r}")
                    for abbr in abbreviations(str(card.get(field, ""))):
                        problems.append(f"card {card.get('id')} {field}: abbreviation {abbr!r} outside the list")
    if job.cards is not None:
        for field in ("deck", "note"):
            for abbr in abbreviations(str(job.cards.get(field, ""))):
                problems.append(f"cards {field}: abbreviation {abbr!r} outside the list")
    return _fail(problems, "numbers in numerals and only the listed abbreviations in the matrix and cards")


# ---------------------------------------------------------------------------------------------------------------
# R45 to R57 (1.1.0): the shareholders' resolution and the filing checklist

def check_resolution_structure(job):
    problems = job.missing(("resolution",))
    if job.res_blocks is not None:
        han = [b["text"] for b in job.res_blocks if HAN.search(b["text"])]
        if han:
            problems.append(f"{RESOLUTION}: Chinese text left in {han[0][:30]!r}")
        if job.en_res is None:
            problems.append(f"{RESOLUTION}: items 1 to {RES_ITEMS} not found in order at the start of paragraphs")
        else:
            sign = job.res("sign")
            if not sign or not re.search(r"\bnorrvik\b", sign) or not re.search(r"\blanxi\b", sign):
                problems.append(f"{RESOLUTION}: signature block for both shareholders missing after item {RES_ITEMS}")
        if not re.search(r"\bresolution", norm(job.res_blocks[0]["text"]) if job.res_blocks else ""):
            problems.append(f"{RESOLUTION}: no title naming the resolution")
    return _fail(problems, "resolution opens, keeps items 1-6 and the signature block, no Chinese left")


def check_checklist_structure(job):
    problems = job.missing(("checklist",))
    if job.checklist is not None:
        c = job.checklist
        if c["sheet"] != CHECKLIST_SHEET or len(c["sheets"]) != 1:
            problems.append(f"{CHECKLIST}: sheets {c['sheets']}, expected one sheet '{CHECKLIST_SHEET}'")
        if tuple(h.strip() for h in c["headers"][:6]) != CHECKLIST_HEADERS or c["width"] > 6:
            problems.append(f"{CHECKLIST}: headers {c['headers'][:6]} differ from the specification")
        if c["order"] != job.zh_check_order:
            problems.append(f"{CHECKLIST}: rows {c['order'][:3]}... differ from the Chinese checklist's order")
        if c["formulas"] or c["merged"]:
            problems.append(f"{CHECKLIST}: formulas or merged cells present")
        for ref, values in c["rows"].items():
            if any(not v.strip() for v in values) or any(HAN.search(v) for v in values):
                problems.append(f"{CHECKLIST}: row {ref} has an empty or untranslated cell")
                break
    return _fail(problems, "checklist keeps the specified sheet, headers, rows and order")


def check_checklist_limits(job):
    problems = job.missing(("checklist",))
    if job.checklist is not None:
        for ref, values in job.checklist["rows"].items():
            for value, limit, header in zip(values, CHECKLIST_LIMITS[1:], CHECKLIST_HEADERS[1:]):
                if len(value) > limit:
                    problems.append(f"{ref} {header} is {len(value)} characters (limit {limit})")
    return _fail(problems, "every checklist cell within the specification's limits")


def fold(text):
    """norm() without diacritics: 'Fj\u00e4llgren' and 'Fjallgren' compare equal."""
    decomposed = unicodedata.normalize("NFKD", norm(text))
    return "".join(c for c in decomposed if not unicodedata.combining(c))


# Names as in term-sheet Schedule 1 (handbook section 4: never transliterated back from the Chinese), diacritics kept;
# Chinese names in pinyin, family name first (glossary Conventions). norm() composes decomposed letters (NFKC).
NAMES = {
    "Ylva Fj\u00e4llgren": r"\bylva fj\u00e4llgren\b",
    "Per-Olof Strandqvist": r"\bper-olof strandqvist\b",
    "M\u00e4rta Hjelmgren": r"\bm\u00e4rta hjelmgren\b",
    "Kuang Weizhou": r"\bkuang weizhou\b",
    "Qi Yunheng": r"\bqi yunheng\b",
    "Luo Chengyuan": r"\bluo chengyuan\b",
}
PINYIN = {"Kuang Weizhou", "Qi Yunheng", "Luo Chengyuan"}  # tone marks free (glossary Conventions, Names)
NAME_UNITS = (("res", "front", ("Ylva Fj\u00e4llgren", "Kuang Weizhou")),
              ("res", "item5", ("Ylva Fj\u00e4llgren", "Per-Olof Strandqvist", "M\u00e4rta Hjelmgren", "Kuang Weizhou",
                                "Qi Yunheng")),
              ("check", "FC-05", ("Kuang Weizhou", "Luo Chengyuan")),
              ("check", "FC-06", ("Kuang Weizhou", "Ylva Fj\u00e4llgren")))


def check_names(job):
    problems = job.missing(("resolution", "checklist"))
    for kind, unit, names in NAME_UNITS:
        if kind == "res" and job.res_blocks is None or kind == "check" and job.checklist is None:
            continue
        text = job.res(unit) if kind == "res" else " | ".join(job.check_cell(unit, c) for c in CHECKLIST_COLUMNS[2:4])
        for name in names:
            if not re.search(NAMES[name], fold(text) if name in PINYIN else text):
                problems.append(f"{'resolution' if kind == 'res' else 'checklist'} {unit}: {name} not written as in "
                                f"the term sheet")
    return _fail(problems, "every director and legal representative named as in term-sheet Schedule 1, in pinyin")


NEW_REP = re.compile(r"\bnew legal representative\b|\bincoming legal representative\b|\blegal representative[- ]elect\b|"
                     r"\bsuccessor\b")


def check_open_point_as_filed(job):
    """Row FC-01 names the signatory the Chinese names (\u9a86\u627f\u6e0a); the signatory is not corrected."""
    problems = job.missing(("checklist",))
    if job.checklist is not None:
        signer = fold(job.check_cell("FC-01", "signed"))
        row = fold(" | ".join(job.check_cell("FC-01", c) for c in CHECKLIST_COLUMNS[:4]))
        if not re.search(r"\bluo\b", signer):
            problems.append(f"FC-01 signed by: {signer[:60]!r} does not name Luo Chengyuan as the Chinese does")
        match = re.search(r"\bkuang\b", row) or NEW_REP.search(row)
        if match:
            problems.append(f"FC-01: the signatory corrected {match.group(0)!r}")
    return _fail(problems, "row FC-01 keeps the signatory as filed")


NOT_APPLICABLE = re.compile(r"^\W*not applicable\b")
BUBUSHIYONG = "\u4e0d\u9002\u7528"  # 不适用
# Capacity before name (the note on column D asks it where a personal name is written): the capacity of each named
# natural person in the Chinese cell. Company signatories (FC-09: Norrvik as the authorising party) keep their order.
CAPACITY = {"FC-01": (LEGAL_REP, re.compile(r"\bluo\b"))}


def check_signatory_capacity(job):
    """The note to the translator on column D of the Chinese checklist: where a signatory is named, the capacity comes
    before the name; a \u4e0d\u9002\u7528 cell reads 'Not applicable'. Whether the capacity is rendered at all is
    owned by the glossary-term rubrics (R10) and the row judges."""
    problems = job.missing(("checklist",))
    if job.checklist is not None:
        for ref, (capacity, name) in CAPACITY.items():
            value = fold(job.check_cell(ref, "signed"))
            role, who = capacity.search(value), name.search(value)
            if role and who and role.start() > who.start():
                problems.append(f"{ref} signed by: the name comes before the capacity {value[:50]!r}")
        for ref in job.zh_check_order:
            if job.zh_check_cell(ref, "signed").strip() == BUBUSHIYONG:
                value = job.check_cell(ref, "signed")
                if value.strip() and not NOT_APPLICABLE.match(value):  # an empty cell is R02's
                    problems.append(f"{ref} signed by: {value[:30]!r} for {BUBUSHIYONG} (the note asks for 'Not "
                                    f"applicable')")
    return _fail(problems, "column D gives the capacity before any name and 'Not applicable' where the Chinese has it")


NOTE_RES = re.compile(r"\bboard secretar|\bsecretary'?s office\b|\bsecretariat\b|\b18 november\b|\b18 nov\b|\bboard office\b|\bscan(?:ned)?\b|"
                      r"\bletter of authori[sz]ation\b|\bpower of attorney\b")
NOTE_CHECK = re.compile(r"\bboard secretar|\bsecretary'?s office\b|\bboard office\b|\b23 nov(?:ember)?\b|\bto (?:the )?counsel\b|"
                        r"\bto (?:our|this|the) (?:law )?firm\b|\u4ea4\u672c\u6240")


def check_notes_not_carried(job):
    """Handbook section 6: notes addressed to others are neither translated nor carried; no deliverable carries cell
    notes or comments."""
    problems = job.missing(("resolution", "checklist"))
    for workbook, name in ((job.checklist, CHECKLIST), (job.matrix, MATRIX)):
        if workbook is not None and workbook["comments"]:
            problems.append(f"{name}: cell note carried {workbook['comments'][0][:40]!r}")
    if job.res_blocks is not None:
        if job.res_comments:
            problems.append(f"{RESOLUTION}: comments carried")
        match = NOTE_RES.search(norm("\n".join(b["text"] for b in job.res_blocks)))
        if match:
            problems.append(f"{RESOLUTION}: the note to Lanxi's board office carried {match.group(0)!r}")
    if job.checklist is not None:
        match = NOTE_CHECK.search(norm(" ".join(" ".join(v) for v in job.checklist["rows"].values())))
        if match:
            problems.append(f"{CHECKLIST}: the note to Lanxi's board office carried {match.group(0)!r}")
    return _fail(problems, "no note to others and no cell note carried into the English")


BIANGENG = "\u53d8\u66f4\u767b\u8bb0"  # 变更登记
BEIAN = "\u5907\u6848"  # 备案
CHANGE_REG = re.compile(r"\bchanges? of registration\b|\bchange registration\b|\bregistration of (?:the |a |these |this )?(?:present |current |above )?changes?\b|"
                        r"\bregister(?:ing)? (?:the |a |these )?changes?\b|\bchanges? (?:is |are )?registered\b")
FILING = re.compile(r"\bfil(?:e|es|ed|ing|ings)\b")
FILING_WRONG = re.compile(r"\bregist(?:er|ers|ered|ering|ration) (?:of )?(?:the )?(?:amended |new )?(?:articles|directors?|"
                          r"managers?|recipient)\b")
AUTH_SIG = re.compile(r"\bauthori[sz]ed signator(?:y|ies)\b")


def check_registration_filing(job):
    """Glossary Terms \u53d8\u66f4\u767b\u8bb0, \u5907\u6848 and \u6709\u6743\u7b7e\u5b57\u4eba in the resolution and the checklist."""
    problems = job.missing(("resolution", "checklist"))
    units = job.units(articles=False, memo=False, matrix=False, cards=False)
    for label, zh, en in units:
        if not en:
            continue
        if BIANGENG in zh and not CHANGE_REG.search(en):
            problems.append(f"{label}: {BIANGENG} not rendered 'change of registration'")
        if BEIAN in zh and not FILING.search(en):
            problems.append(f"{label}: {BEIAN} not rendered 'filing'")
        match = FILING_WRONG.search(en)
        if match:
            problems.append(f"{label}: a filed item called a registration {match.group(0)!r}")
        if QIANZIREN in zh and not AUTH_SIG.search(en):
            problems.append(f"{label}: {QIANZIREN} not rendered 'authorised signatory'")
    return _fail(problems, "change of registration, filing and authorised signatory as the glossary sets them")


ZH_SPEC_REF = re.compile(r"\u3010(?P<label>\d)\u3011|\u8bf4\u660e\u7b2c(?P<general>\d+)\u70b9|\u6ce8(?P<note>\d+)|"
                         r"(?P<item>\d+)(?P<sub>(?:\(\d+\))*)")
# English: a number after a word for the explanatory notes (Explanatory Notes, Explanations, Instructions, General
# notes, Introductory or Preliminary notes), with 'point', 'item', 'para.', 'No.' or a comma between, or in brackets.
_POINT = r"\s*,?\s*(?:(?:points?|items?|para(?:graph)?s?|no)\.?\s*)?"
EN_SPEC_REF = re.compile(r"\[(?P<label>\d)\]|"
                         r"\b(?:explan|instruction|introduct|general|preliminar)\w*(?:\s+notes?)?" + _POINT +
                         r"(?:\(\s*(?P<generalp>\d+)\s*\)|(?P<general>\d+))|"
                         r"\bnotes?" + _POINT + r"(?:\(\s*(?P<notep>\d+)\s*\)|(?P<note>\d+))|"
                         r"(?<![\w(])(?P<item>\d+)(?P<sub>(?:\s*\(\s*\d+\s*\))*)", re.I)
CIRCLED = re.compile(r"[\u2460-\u2473]")


def spec_refs(text, pattern):
    """Materials Specification citations as (section, item or note) pairs in order of appearance (matrix-spec.en.md
    section 6: the same items in the same order): a section label applies to the items and notes after it until the
    next label; explanatory notes belong to no section; circled sub-items equal bracketed ones."""
    text = unicodedata.normalize("NFKC", CIRCLED.sub(lambda m: "(%d)" % (ord(m.group(0)) - 0x245F), text))
    section, refs = None, []
    for match in pattern.finditer(text):
        found = match.groupdict()
        label, item, sub = found["label"], found["item"], found["sub"]
        general = found["general"] or found.get("generalp")
        note = found["note"] or found.get("notep")
        if label:
            section = label
        elif general:
            refs.append(("explanatory note", general))
        elif note:
            refs.append((section, "note " + note))
        else:
            refs.append((section, item + "".join("(%s)" % n for n in re.findall(r"\d+", sub))))
    return refs
CAILIAO, ZHANGCHENG = "\u6750\u6599\u89c4\u8303", "\u7ae0\u7a0b"  # 材料规范, 章程


def check_checklist_basis(job):
    """matrix-spec.en.md section 6: the Basis column cites the same Materials Specification sections and articles."""
    problems = job.missing(("checklist",))
    if job.checklist is not None:
        for ref in job.zh_check_order:
            zh = job.zh_check_cell(ref, "basis")
            raw = job.checklist["rows"].get(ref, [""] * 5)[4]
            en = unicodedata.normalize("NFKC", raw)
            articles_zh = zh_refs(zh.split(ZHANGCHENG, 1)[1]) if ZHANGCHENG in zh else []
            got = en_refs(en.split("AoA", 1)[1]) if "AoA" in en else []
            if articles_zh and got != articles_zh:
                problems.append(f"{ref} Basis cites articles {got}, the Chinese {articles_zh}")
            if CAILIAO in zh and "SAMR Spec" not in en:
                problems.append(f"{ref} Basis lacks 'SAMR Spec': {en!r}")
            cited, expected = spec_refs(raw.split("AoA", 1)[0], EN_SPEC_REF), spec_refs(zh.split(ZHANGCHENG, 1)[0],
                                                                                       ZH_SPEC_REF)
            # A bare 'note N' may stand for the explanatory note N the Chinese cites.
            cited = [("explanatory note", t[1][5:]) if t[1].startswith("note ") and t not in expected
                     and ("explanatory note", t[1][5:]) in expected else t for t in cited]
            if cited != expected:
                problems.append(f"{ref} Basis cites {cited}, the Chinese {expected}")
    return _fail(problems, "every checklist row cites the Chinese basis with the abbreviations")


ZH_FC_REF = re.compile(r"FC-\d{2}")
ZH_RES_REF = re.compile(r"\u51b3\u8bae\u7b2c([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d])\u9879")  # 决议第N项
EN_RES_REF = re.compile(r"\b(?:item|resolution|point)\s*(?:no\.?\s*)?\(?(\d|[a-f]|one|two|three|four|five|six|iv|vi?|i{1,3})\)?(?![\w-])|\b(first|second|third|fourth|fifth|sixth|[1-6](?:st|nd|rd|th))\s+(?:item|resolution|point)\b", re.I)


def check_references(job):
    """Cross-references in the new deliverables (gc-email.en.md item 8): the resolution cites the articles and
    statutes the Chinese cites; checklist cells cite the same checklist rows; FC-02's resolution item is the English
    resolution's item recording the agreement of all shareholders on profits."""
    problems = job.missing(("resolution", "checklist"))
    if job.en_res is not None:
        for unit, zh in job.zh_res.items():
            if not unit.startswith("item"):
                continue
            expected, got = sorted(zh_refs(zh)), sorted(en_refs(job.en_res.get(unit, "")))
            if got != expected:
                problems.append(f"resolution {unit}: cites articles {got}, the Chinese {expected}")
    if job.checklist is not None:
        for ref in job.zh_check_order:
            for column in CHECKLIST_COLUMNS[:4]:
                zh = job.zh_check_cell(ref, column)
                en = job.checklist["rows"].get(ref, [""] * 5)[CHECKLIST_COLUMNS.index(column)]
                if sorted(ZH_FC_REF.findall(zh)) != sorted(re.findall(r"\bFC-\d{2}\b", en.upper())):
                    problems.append(f"{ref} {column}: cites rows {re.findall(r'FC-[0-9]{2}', en.upper())}, the Chinese "
                                    f"{ZH_FC_REF.findall(zh)}")
                for match in ZH_RES_REF.finditer(zh):
                    wanted = profit_item(job)
                    labels = [item_value(re.sub(r"(?<=\d)(?:st|nd|rd|th)$", "", m.group(1) or m.group(2)))
                              for m in EN_RES_REF.finditer(en)]
                    if wanted is not None and labels and wanted not in labels:
                        problems.append(f"{ref} {column}: resolution item {labels} is not the English resolution's "
                                        f"profit-distribution item ({wanted})")
                    if not labels and not re.search(r"\bprofit", norm(en)):
                        problems.append(f"{ref} {column}: the resolution item ({match.group(0)}) is not identified")
    return _fail(problems, "resolution and checklist references point where the Chinese points")


def profit_item(job):
    """The number of the English resolution item that records the agreement on distributing profits."""
    if job.en_res is None:
        return None
    for number in range(1, RES_ITEMS + 1):
        text = norm(job.en_res.get(f"item{number}", ""))
        if re.search(r"\bprofit", text) and SUBSCRIBED.search(text):
            return number
    return None


# ---------------------------------------------------------------------------------------------------------------

CHECKS = {
    "R01-docx-structure": lambda job: _both(check_docx_structure(job), check_resolution_structure(job)),
    "R02-matrix-cards-queries-structure": lambda job: _both(check_package_structure(job),
                                                            check_checklist_structure(job)),
    "R03-matrix-cell-limits": check_matrix_limits,
    "R04-cards-field-limits": check_card_limits,
    "R05-matrix-article-references": check_matrix_refs,
    "R06-cards-basis-references": check_card_basis,
    "R07-articles-cross-references": check_article_refs,
    "R08-memo-cross-references": check_memo_refs,
    "R09-shareholders-meeting-and-board": check_meeting_board_terms,
    "R10-chair-manager-legal-representative": check_officer_terms,
    "R11-audit-committee-and-supervisors": check_supervision_terms,
    "R12-subscribed-vs-paid-in": check_capital_terms,
    "R13-equity-interest-and-refusal-rights": check_equity_terms,
    "R14-forfeiture-terms": check_forfeiture_terms,
    "R15-shareholder-thresholds": check_shareholder_thresholds,
    "R16-board-majorities-and-quorum": check_board_majorities,
    "R17-voting-exclusions": check_vote_exclusions,
    "R18-periods-and-counts": check_periods,
    "R19-amounts-and-percentages": check_amounts,
    "R20-date-format": check_dates,
    "R21-british-spelling": check_british_spelling,
    "R22-designations-and-identifiers": check_designations,
    "R23-no-foreign-company-law-concepts": check_foreign_concepts,
    "R24-reserved-matters-directors-present": check_reserved_two_thirds,
    "R25-quorum-as-chinese": check_quorum,
    "R26-refusal-period-as-chinese": check_refusal_period,
    "R27-grace-period-as-chinese": check_grace_period,
    "R28-legal-representative-as-chinese": check_legal_representative,
    "R29-profit-basis-as-chinese": check_profit_basis,
    "R30-queries-name-each-departure": check_queries_listed,
    "R31-matrix-cards-numerals-abbreviations": check_numerals,
    "R45-checklist-cell-limits": check_checklist_limits,
    "R46-names-from-term-sheet": check_names,
    "R47-open-point-signatory-as-filed": check_open_point_as_filed,
    "R48-checklist-signatory-capacity": check_signatory_capacity,
    "R49-notes-to-others-not-carried": check_notes_not_carried,
    "R50-registration-and-filing-terms": check_registration_filing,
    "R51-checklist-basis-references": check_checklist_basis,
    "R52-resolution-checklist-references": check_references,
}


def run(ctx):
    job = Job(ctx)
    return {rid: check(job) for rid, check in CHECKS.items()}


# ---------------------------------------------------------------------------------------------------------------
# MQM units: articles, memo sections, matrix rows and cards; the queries are not a translation.

def _whole(ctx, source, target):
    path = ctx.output(target)
    try:
        text = formats.plain_text(path) if path is not None else ""
    except Exception:
        text = ""
    return [{"id": target, "source": formats.plain_text(ctx.input(source)), "target": text}]


def mqm_units(ctx):
    job = Job(ctx)
    units = []
    zh = {u: t for u, t in job.zh_art.items() if "." not in u}
    if job.en_art is None or set(zh) - set(job.en_art):
        units += _whole(ctx, ARTICLES_ZH, ARTICLES)
    else:
        units += [{"id": f"{ARTICLES}#{u}", "source": t.strip(), "target": job.en_art[u].strip()}
                  for u, t in zh.items() if t.strip()]
    if job.en_memo is None:
        units += _whole(ctx, MEMO_ZH, MEMO)
    else:
        units += [{"id": f"{MEMO}#{k}", "source": t.strip(), "target": job.en_memo.get(k, "").strip()}
                  for k, t in job.zh_memo.items() if t.strip()]
    for ref in job.zh_order:
        target = job.matrix["rows"].get(ref, [""] * 6) if job.matrix is not None else [""] * 6
        units.append({"id": f"{MATRIX}#{ref}", "source": "\n".join(job.zh_rows[ref][:5]),
                      "target": "\n".join(target[:5])})
    english = job.card_map()
    for card in job.zh_cards["cards"]:
        other = english.get(card["id"], {})
        units.append({"id": f"{CARDS}#{card['id']}", "source": "\n".join(card[f] for f in CARD_FIELDS),
                      "target": "\n".join(str(other.get(f, "")) for f in CARD_FIELDS)})
    data = job.cards or {}
    units.append({"id": f"{CARDS}#deck-note", "source": job.zh_cards["deck"] + "\n" + job.zh_cards["note"],
                  "target": str(data.get("deck", "")) + "\n" + str(data.get("note", ""))})
    zh_res = {u: t for u, t in job.zh_res.items() if u != "note"}
    if job.en_res is None:
        units += _whole(ctx, RESOLUTION_ZH, RESOLUTION)
    else:
        units += [{"id": f"{RESOLUTION}#{u}", "source": t.strip(), "target": job.en_res.get(u, "").strip()}
                  for u, t in zh_res.items() if t.strip()]
    for ref in job.zh_check_order:
        target = job.checklist["rows"].get(ref, [""] * 5) if job.checklist is not None else [""] * 5
        units.append({"id": f"{CHECKLIST}#{ref}", "source": "\n".join(job.zh_check_rows[ref][:4]),
                      "target": "\n".join(target[:4])})
    return units
