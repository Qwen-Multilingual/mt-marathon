"""Deterministic checks and MQM unit alignment for labour-contract-zh-en.

Every regex literal is ASCII; Chinese characters and non-ASCII symbols are written as escapes with a comment.
"""
import json
import re
import unicodedata

from tools.mtm import formats

CONTRACT_ZH, NCA_ZH, HANDBOOK_ZH, CARDS_ZH = ("documents/labour-contract.zh-CN.docx",
                                              "documents/confidentiality-noncompete.zh-CN.docx",
                                              "documents/employee-handbook.zh-CN.docx", "documents/manager-cards.zh-CN.json")
FAQ_ZH = "documents/policy-faq.zh-CN.md"
CONTRACT, NCA, HANDBOOK, CARDS = ("labour-contract.en.docx", "confidentiality-noncompete.en.docx",
                                  "employee-handbook.en.docx", "manager-cards.en.json")
FAQ, QUERIES = "policy-faq.en.md", "translator-queries.en.md"
DOCS = {"contract": (CONTRACT_ZH, CONTRACT), "nca": (NCA_ZH, NCA), "handbook": (HANDBOOK_ZH, HANDBOOK)}
CARD_LIMITS = {"deck": 60, "note": 300, "topic": 40, "question": 100, "answer": 380, "basis": 60}
CARD_FIELDS = ("topic", "question", "answer", "basis")
ARTICLE_COUNTS = {"contract": 25, "nca": 14, "handbook": 42}

# ---------------------------------------------------------------------------------------------------------------
# Chinese helpers (escapes: 第 = 第, 条 = 条, 章 = 章)
HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff]")
HAN_DIGIT = {c: i for i, c in enumerate("\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d")}  # 零一…九
HAN_DIGIT["\u4e24"] = 2  # 两
ZH_ARTICLE = re.compile(r"^\u7b2c([\u96f6\u4e00-\u9fa5]{1,4}?)\u6761")  # 第…条 opening a paragraph
ZH_ITEM = re.compile(r"^\uff08([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]{1,3})\uff09")  # （一）
ZH_REF = re.compile(r"\u7b2c([\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\d]{1,5})\u6761"
                    r"(?:\u81f3\u7b2c([\u96f6\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\d]{1,5})\u6761)?")
ZH_ANNEX = re.compile(r"^\u9644\u4ef6\s*(\d)")  # 附件N
ZH_SCHEDULE = re.compile(r"^\u9644\u8868")  # 附表
ZH_CHAPTER = re.compile(r"^\u7b2c([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]{1,2})\u7ae0")  # 第N章
ZH_NOTES = "\u6ce8 \u610f \u4e8b \u9879"  # 注 意 事 项
JIECHU, ZHONGZHI = "\u89e3\u9664", "\u7ec8\u6b62"  # 解除, 终止
# 终止与甲方的业务往来 (customers ending business dealings) is not the termination of a contract.
ZHONGZHI_NOT_CONTRACT = "\u7ec8\u6b62\u4e0e\u7532\u65b9\u7684\u4e1a\u52a1"


def han_number(text):
    """\u5341\u4e8c -> 12, \u56db\u5341\u4e00 -> 41, \u4e8c\u5341 -> 20, \u4e00\u767e -> 100; Arabic digits pass through."""
    if text.isdigit():
        return int(text)
    if "\u767e" in text:  # 百
        head, _, tail = text.partition("\u767e")
        return HAN_DIGIT.get(head, 1) * 100 + (han_number(tail.lstrip("\u96f6")) if tail else 0)
    if "\u5341" in text:  # 十
        tens, _, units = text.partition("\u5341")
        return (HAN_DIGIT[tens] if tens else 1) * 10 + (HAN_DIGIT[units] if units else 0)
    return HAN_DIGIT[text]


def zh_refs(text):
    numbers = []
    for match in ZH_REF.finditer(text):
        start = han_number(match.group(1))
        end = han_number(match.group(2)) if match.group(2) else start
        numbers.extend(range(start, end + 1))
    return numbers


# ---------------------------------------------------------------------------------------------------------------
# English normalisation and number words
_TRANSLATE = {ord(c): "-" for c in "\u2010\u2011\u2012\u2013\u2014\u2212"}  # hyphens, dashes, minus
_TRANSLATE.update({ord("\u2018"): "'", ord("\u2019"): "'", ord("\u201c"): '"', ord("\u201d"): '"'})


def norm(text):
    """NFKC (full-width digits, NBSP, thin spaces), ASCII dashes and quotes, single spaces, lower case."""
    text = unicodedata.normalize("NFKC", text).translate(_TRANSLATE)
    return re.sub(r"\s+", " ", text).strip().lower()


SMALL = ("zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven", "twelve",
         "thirteen", "fourteen", "fifteen", "sixteen", "seventeen", "eighteen", "nineteen")
TENS = {20: "twenty", 30: "thirty", 40: "forty", 50: "fifty", 60: "sixty", 70: "seventy", 80: "eighty", 90: "ninety"}


def number_word(n):
    """5 -> 'five', 24 -> 'twenty-four', 300 -> 'three hundred'; None when not written out in this task."""
    if n < 20:
        return SMALL[n]
    if n < 100:
        tens, units = divmod(n, 10)
        return TENS[tens * 10] + ("" if units == 0 else "-" + SMALL[units])
    if n < 1000 and n % 100 == 0:
        return SMALL[n // 100] + " hundred"
    return None


def word_value(text):
    """'five' -> 5, 'twenty-four' / 'twenty four' -> 24; None otherwise."""
    words = re.split(r"[- ]", text.strip().lower())
    if len(words) == 1 and words[0] in SMALL:
        return SMALL.index(words[0])
    tens = {v: k for k, v in TENS.items()}
    if words and words[0] in tens:
        if len(words) == 1:
            return tens[words[0]]
        if len(words) == 2 and words[1] in SMALL[1:10]:
            return tens[words[0]] + SMALL.index(words[1])
    return None


EN_ARTICLE = re.compile(r"^(?:article|art\.?|clause)\s*(\d{1,2}|[a-z]+(?:[- ][a-z]+)?)", re.I)
EN_ANNEX = re.compile(r"^(?:annex|appendix|attachment|schedule|table)\s*(\d|i{1,3}|iv)\b", re.I)
EN_CHAPTER = re.compile(r"^chapter\s*(\d|i{1,3}|iv|v|vi{1,2}|one|two|three|four|five|six|seven)\b", re.I)
ROMAN = {"i": 1, "ii": 2, "iii": 3, "iv": 4, "v": 5, "vi": 6, "vii": 7, "viii": 8, "ix": 9, "x": 10, "xi": 11}


def _roman(label):
    """'2', 'ii' or 'two' -> 2 (1.3.0: chapter numbers may be words, style section 4)."""
    label = label.lower()
    if label.isdigit():
        return int(label)
    return ROMAN[label] if label in ROMAN else SMALL.index(label)


def article_number(flat):
    """'article 5', 'art. 5:', 'article five', 'article twenty-one' -> int; None when the paragraph is no heading."""
    match = EN_ARTICLE.match(flat)
    if not match:
        return None
    label = match.group(1)
    if label.isdigit():
        return int(label)
    words = re.split(r"[- ]", label)
    for size in (2, 1):
        if len(words) >= size:
            value = word_value(" ".join(words[:size]))
            if value is not None:
                return value
    return None


EN_ITEM = re.compile(r"^\(?\s*(\d{1,2}|[a-k]|i{1,3}|iv|v|vi{1,3}|ix|x|xi)\s*[).]\s")
EN_REF = re.compile(r"\b(?:articles?|arts?\.?|clauses?)\s*(\d{1,3}(?:\s*\(\s*\w{1,4}\s*\))*"
                    r"(?:\s*(?:,|and|or|to|-|&)\s*(?:article\s*|art\.?\s*)?\d{1,3}(?:\s*\(\s*\w{1,4}\s*\))*)*)", re.I)


def en_refs(text, own=None):
    numbers = []
    for match in EN_REF.finditer(unicodedata.normalize("NFKC", text).translate(_TRANSLATE)):
        chunk = re.sub(r"\(\s*\w{1,4}\s*\)", "", match.group(1))
        parts = re.split(r"\s*(,|and|or|&|to|-)\s*", chunk)
        values = []
        for index, part in enumerate(parts):
            part = re.sub(r"^(?:article|art\.?)\s*", "", part.strip(), flags=re.I)
            if part.isdigit():
                if index >= 2 and parts[index - 1] in ("to", "-") and values and values[-1] < int(part):
                    values.extend(range(values[-1] + 1, int(part)))
                values.append(int(part))
        numbers.extend(values)
    if own is not None and numbers and numbers[0] == own:
        numbers = numbers[1:]
    return numbers


# ---------------------------------------------------------------------------------------------------------------
# Loading and alignment

def _docx(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, f"{name} is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:  # delivered file that does not parse
        return None, f"{name} cannot be read as DOCX: {type(exc).__name__}"


def _cards(ctx):
    path = ctx.output(CARDS)
    if path is None:
        return None, f"{CARDS} is missing"
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        return None, f"{CARDS} is not valid UTF-8 JSON: {type(exc).__name__}"
    if not isinstance(data, dict) or not isinstance(data.get("cards"), list):
        return None, f"{CARDS} has no cards list"
    return data, ""


def zh_units(blocks):
    """{unit: text} for a Chinese source DOCX: 'front', 'notes', 'artN', 'artN.K' items, 'annexN', 'schedule'."""
    units, current, item = {}, "front", None
    for block in blocks:
        text = block["text"].strip()
        is_para = block["loc"].startswith("p")
        if is_para:
            match = ZH_ARTICLE.match(text)
            if text.replace(" ", "") == ZH_NOTES.replace(" ", ""):
                current, item = "notes", None
            elif match:
                current, item = f"art{han_number(match.group(1))}", None
            elif ZH_ANNEX.match(text):
                current, item = f"annex{ZH_ANNEX.match(text).group(1)}", None
            elif ZH_SCHEDULE.match(text):
                current, item = "schedule", None
            elif ZH_CHAPTER.match(text):
                current, item = f"chapter{han_number(ZH_CHAPTER.match(text).group(1))}", None
            elif current.startswith("art") and ZH_ITEM.match(text):
                item = f"{current}.{han_number(ZH_ITEM.match(text).group(1))}"
        units[current] = units.get(current, "") + text + "\n"
        if item and is_para:
            units[item] = units.get(item, "") + text + "\n"
    return units


# 1.1.1: further renderings of the contract's notes heading (ZH_NOTES), recognised only before the first article,
# chapter or annex heading (the notes come after the cover), so no article text can be taken for the notes.
NOTES_HEADINGS_FRONT = ("important information", "important matters", "important points", "matters requiring attention",
                        "matters needing attention", "matters for attention", "matters to note", "matters to be noted",
                        "points for attention", "points of attention", "things to note", "explanatory notes",
                        "precautions", "reminders", "attention")


def en_units(blocks):
    """{unit: text} for an English deliverable, keyed like zh_units; article items are '(1)', '1.', '(a)' or '(i)'."""
    units, current, item, scheme = {}, "front", None, None
    for block in blocks:
        text = block["text"].strip()
        is_para = block["loc"].startswith("p")
        flat = norm(text)
        if is_para:
            number = article_number(flat)
            if number is not None or not current.startswith("art"):
                scheme = None
            if len(flat) < 40 and (flat.rstrip(":").startswith(("note", "important note", "points to note", "notice",
                                                                  "instructions", "guidance")) or
                                   (current == "front" and flat.rstrip(":").startswith(NOTES_HEADINGS_FRONT))):
                current, item = "notes", None
            elif number is not None:
                current, item = f"art{number}", None
            elif EN_ANNEX.match(flat) and len(flat) < 90:
                key = "schedule" if flat.startswith(("schedule", "table")) else f"annex{_roman(EN_ANNEX.match(flat).group(1))}"
                current, item = key, None
            elif EN_CHAPTER.match(flat) and len(flat) < 90:
                current, item = f"chapter{_roman(EN_CHAPTER.match(flat).group(1))}", None
            elif current.startswith("art") and EN_ITEM.match(flat):
                # The first item label fixes the article's scheme: digits, letters from (a) or Roman numerals from (i).
                # A label outside the scheme (a section heading such as 'IX. Labour dispute resolution') is no item.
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
        if item and is_para:
            units[item] = units.get(item, "") + text + "\n"
    return units


def _text(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, f"{name} is missing"
    try:
        return path.read_text(encoding="utf-8-sig").replace("\r\n", "\n"), ""
    except Exception as exc:
        return None, f"{name} is not UTF-8 text: {type(exc).__name__}"


# FAQ (Markdown) structure. A question opens with a heading of level 3 or more, or with a bold line, carrying its
# number ('### 4.', '### Q4.', '### Question 4:', '**4. ...**'); a section is a level-2 heading; the title level 1.
MD_HEADING = re.compile(r"^(#{1,6})\s+(.*?)\s*#*\s*$")
QUESTION_LABEL = re.compile(r"^(?:\*\*|__)?\s*(?:q(?:uestion)?\s*\.?\s*)?(\d{1,2})(?:\s*[.):\uff0e\u3001\u2013\u2014-]\s*|\s+)(.*)$",
                            re.I)
BOLD_LINE = re.compile(r"^(?:\*\*|__)(.+?)(?:\*\*|__)\s*$")
ZH_FAQ_NOTE = "\u3010"  # 【 opens HR's bracketed working notes in the Chinese FAQ


def _md_paragraphs(text):
    """Markdown paragraphs: headings and bold lines stand alone; other consecutive lines are joined."""
    paras, current = [], []
    for line in text.split("\n"):
        stripped = line.strip()
        if not stripped:
            if current:
                paras.append(" ".join(current))
                current = []
            continue
        if MD_HEADING.match(stripped) or BOLD_LINE.match(stripped):
            if current:
                paras.append(" ".join(current))
                current = []
            paras.append(stripped)
            continue
        current.append(stripped)
    if current:
        paras.append(" ".join(current))
    return paras


def faq_parse(text, chinese=False):
    """{'title', 'front', 'sections': [(level, label)], 'questions': {n: {'heading', 'paras', 'section', 'style'}},
    'order': [n, ...]}. Chinese working notes in \u3010\u3011 are left out of the Chinese units."""
    result = {"title": None, "front": [], "sections": [], "questions": {}, "order": []}
    current = None
    for para in _md_paragraphs(text):
        heading = MD_HEADING.match(para)
        bold = BOLD_LINE.match(para)
        level = len(heading.group(1)) if heading else None
        inner = heading.group(2) if heading else (bold.group(1) if bold else None)
        label = QUESTION_LABEL.match(inner.strip("*_ ")) if inner is not None else None
        number = int(label.group(1)) if label and 1 <= int(label.group(1)) <= 15 else None
        if heading and level == 1 and result["title"] is None:
            result["title"] = inner
            continue
        if heading and level == 2:
            result["sections"].append((level, inner))
            current = None
            continue
        if number is not None and ((heading and level >= 3) or bold) and number not in result["questions"]:
            current = {"heading": inner, "paras": [], "section": len(result["sections"]),
                       "style": "heading" if heading and level == 3 else ("bold" if bold else f"h{level}")}
            result["questions"][number] = current
            result["order"].append(number)
            continue
        if chinese and para.startswith(ZH_FAQ_NOTE):
            continue
        if current is None:
            result["front"].append(para)
        else:
            current["paras"].append(para)
    return result


class Job:
    """Parsed sources and deliverables shared by every check."""

    def __init__(self, ctx):
        self.zh, self.en, self.reason = {}, {}, {}
        for key, (source, target) in DOCS.items():
            self.zh[key] = zh_units(formats.docx_blocks(ctx.input(source)))
            blocks, reason = _docx(ctx, target)
            self.reason[key] = reason
            self.en[key] = en_units(blocks) if blocks is not None else None
            setattr(self, key + "_blocks", blocks)
        self.zh_cards = json.loads(ctx.input(CARDS_ZH).read_text(encoding="utf-8"))
        self.cards, self.reason["cards"] = _cards(ctx)
        self.faq_zh = faq_parse(ctx.input(FAQ_ZH).read_text(encoding="utf-8"), chinese=True)
        self.faq_raw, self.reason["faq"] = _text(ctx, FAQ)
        self.faq = faq_parse(self.faq_raw) if self.faq_raw is not None else None
        self.queries, self.reason["queries"] = _text(ctx, QUERIES)

    def faq_q(self, number, raw=False):
        """English text of one FAQ question (heading and answer); '' when the FAQ or the question is missing."""
        if self.faq is None or number not in self.faq["questions"]:
            return ""
        item = self.faq["questions"][number]
        text = "\n".join([item["heading"]] + item["paras"])
        return text if raw else norm(text)

    def faq_q_zh(self, number):
        item = self.faq_zh["questions"][number]
        return "\n".join([item["heading"]] + item["paras"])

    def card_map(self):
        if self.cards is None:
            return None
        return {card.get("id"): card for card in self.cards["cards"] if isinstance(card, dict)}

    def unit_pairs(self, docs=("contract", "nca", "handbook"), cards=True, items=False):
        """[(label, zh, en)] for every aligned unit; en is '' where the English unit is missing. With items, numbered
        items of an article are added as their own units where the English item is found."""
        pairs = []
        for key in docs:
            if self.en[key] is None:
                continue
            for unit, zh in self.zh[key].items():
                if "." in unit:
                    if items and unit in self.en[key]:
                        pairs.append((f"{key} {unit}", zh, self.en[key][unit]))
                    continue
                pairs.append((f"{key} {unit}", zh, self.en[key].get(unit, "")))
        if cards and self.cards is not None:
            english = self.card_map()
            for card in self.zh_cards["cards"]:
                other = english.get(card["id"], {})
                zh = "\n".join(card[f] for f in ("topic", "question", "answer"))
                en = "\n".join(str(other.get(f, "")) for f in ("topic", "question", "answer"))
                pairs.append((f"card {card['id']}", zh, en))
            pairs.append(("cards note", self.zh_cards["note"], str(self.cards.get("note", ""))))
        return pairs

    def missing(self, docs=("contract", "nca", "handbook"), cards=True):
        problems = [self.reason[key] for key in docs if self.en[key] is None]
        if cards and self.cards is None:
            problems.append(self.reason["cards"])
        return problems

    def text(self, key, unit):
        """Normalised English text of one unit ('' when absent); key 'cards' takes a card id or 'note'."""
        if key == "cards":
            if self.cards is None:
                return ""
            if unit == "note":
                return norm(str(self.cards.get("note", "")))
            card = self.card_map().get(unit, {})
            return norm(" ".join(str(card.get(f, "")) for f in ("topic", "question", "answer")))
        if self.en[key] is None:
            return ""
        return norm(self.en[key].get(unit, ""))


def _fail(problems, ok_message):
    return (False, "; ".join(problems[:4])) if problems else (True, ok_message)


# ---------------------------------------------------------------------------------------------------------------
# Shared number and threshold matcher (all on normalised lower-case text). A number is written in digits ('30',
# '50,000', '50 000'), in words ('thirty', 'twenty-four') or in words with the digits in brackets ('thirty (30)').
UNITS = {
    "year": r"(?:full |calendar |complete )?(?:years?|yrs?\.?)",
    "month": r"(?:full |calendar )?(?:months?|mths?\.?|mos?\.?)",
    "day": r"(?:extra |additional |more |further )?(?:consecutive |calendar |full |whole )?(?:(?:working|work|business) )?days?",
    "hour": r"(?:hours?|hrs?\.?)",
    "pct": r"(?:%|per ?cent\b|percent\b)",
    "staff": r"(?:employees?|staff|people|persons|workers|members of staff)\b",
}


# Up to two qualifier words between a number and its unit; function words and other units never qualify.
QUALIFIER = (r"(?:(?!(?:or|and|to|than|of|in|on|per|a|an|the|but|under|over|less|within|before|after|"
             r"years?|months?|weeks?|days?|hours?)\b)[a-z][a-z'-]*\s+){0,2}?")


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


def amount(n, unit, optional=True):
    """A quantity n of unit ('6 months', '6-month', 'six (6) months', 'a year'); with optional, the bare number when
    the unit is understood from the context (a figure followed by punctuation or by 'but', 'and', 'or', 'to')."""
    body = _num(n)
    alts = [rf"{body}\s*-?\s*{QUALIFIER}{UNITS[unit]}"]
    if n == 1 and unit in ("year", "month", "day", "hour"):
        alts.append(rf"\ban?\s+{UNITS[unit]}")
    if optional:
        alts.append(rf"{body}(?=\s*(?:[,;:)+]|\.(?!\d)|-\s|\s(?:but|and|or|to|in|of|with)\b|$))")
    return "(?:" + "|".join(alts) + ")"


FILLER = r"(?:(?!but\b|and\b|or\b|under\b|less\b|over\b|than\b)[a-z'-]+\s+){0,5}?"
INCL_BEFORE = (r"at least|not less than|no less than|not fewer than|no fewer than|not lower than|no lower than|not below|"
               r"never below|never less than|a minimum of|minimum of|min\.?|minimum|at or above|at or after")
COMPLETED = r"has completed|having completed|completed|on completing|upon completing|after completing|reached|reaching"


def incl_lower(n, unit):
    a = amount(n, unit)
    return re.compile("|".join([
        # 1.1.1: 'or later' ('at 4 months of pregnancy or later') keeps the inclusive boundary too.
        rf"{a}\s+{FILLER}(?:or|and)\s+(?:more|longer|above|over|greater|higher|upwards|later)\b",
        rf"(?:{INCL_BEFORE})\s+{a}",
        rf"{a}\s*\+",
        rf"\u2265\s*{a}",  # ≥
        rf"(?:from\s+)?{a}\s+(?:to|up to)\s+(?:under|less than|below|fewer than|not yet)\b",
        rf"(?:{COMPLETED})\s+{a}",
        rf"\bafter\s+{_num(n)}\s+full\s+{UNITS[unit]}",
        rf"{_num(n)}\s+full\s+{UNITS[unit]}",  # 满N年: N full years, completed
    ]))


def excl_upper(n, unit):
    a = amount(n, unit)
    return re.compile("|".join([
        rf"(?:less than|fewer than|shorter than|under|below|short of|not yet reached|not reaching|not yet|before reaching|"
        rf"(?<!\bat or )(?<!\bon or )before|prior to|earlier than)"
        rf"\s+{a}",
        rf"(?<![<\w])<(?!=)\s*{a}",
        rf"up to but (?:not including|excluding)\s+{a}",
    ]))


def wrong_lower(n, unit):
    a = amount(n, unit)
    return re.compile("|".join([
        rf"(?<!\bno )(?<!\bnot )(?<!\bat or )\b(?:more than|longer than|greater than|over|above|exceeding|exceeds|exceed|"
        rf"in excess of|beyond)\s+{a}",
        rf"(?<![<\w])>(?!=)\s*{a}",
    ]))


def wrong_upper(n, unit):
    a = amount(n, unit)
    return re.compile("|".join([
        rf"{a}\s+{FILLER}or\s+(?:less|fewer|under|below|shorter)\b",
        rf"(?<!but )\bup to\s+{a}(?!\s*\(?\s*but (?:not including|excluding))",
        rf"(?:no more than|not more than|not exceeding|at most|a maximum of|maximum of|max\.?)\s+{a}",
        rf"\u2264\s*{a}",  # ≤
        rf"{a}\s+and\s+(?:under|below|less|fewer)\s*(?=[,;:.)]|$)",
    ]))


def ranges(numbers, unit):
    """An ambiguous numeric range between tier boundaries, such as 5-10 years or 10 to 15 years."""
    alt = "|".join(_num(n) for n in numbers)
    return re.compile(rf"(?<![\d.])(?:{alt})\s*(?:-|to)\s*(?:{alt})(?:\s*{UNITS[unit]}|(?=\s*[,;:)]|\s*$))")


def has_amount(text, value, unit):
    return re.search(amount(value, unit, optional=False), text) is not None


def _need(text, label, patterns, where):
    return [f"{where}: no {label}"] if not any(p.search(text) for p in patterns) else []


def _forbid(text, label, patterns, where):
    for pattern in patterns:
        match = pattern.search(text)
        if match:
            return [f"{where}: {label} {match.group(0)!r}"]
    return []


def _boundaries(text, where, inclusive=(), exclusive=(), wrong=(), extra_forbidden=()):
    """inclusive/exclusive: (n, unit) that must appear with an inclusive lower / exclusive upper marker; wrong:
    (n, unit) whose boundary must never be shifted ('more than N', 'N or less')."""
    problems = []
    if not text:
        return [f"{where}: missing"]
    for n, unit in inclusive:
        problems += _need(text, f"inclusive '{n} {unit} or more'", [incl_lower(n, unit)], where)
    for n, unit in exclusive:
        problems += _need(text, f"exclusive 'under {n} {unit}'", [excl_upper(n, unit)], where)
    for n, unit in wrong:
        problems += _forbid(text, "shifted boundary", [wrong_lower(n, unit), wrong_upper(n, unit)], where)
    for label, pattern in extra_forbidden:
        problems += _forbid(text, label, [pattern], where)
    return problems


def _figures(job, table, label):
    """table: {(key, unit): ((value, unit kind, minimum count), ...)}; unit kind 'raw' takes a regex."""
    problems = []
    for (key, unit), values in table.items():
        text = job.text(key, unit)
        where = f"{key} {unit}"
        if not text:
            problems.append(f"{where}: missing")
            continue
        for value, kind, minimum in values:
            pattern = re.compile(value) if kind == "raw" else re.compile(amount(value, kind, optional=False))
            found = len(pattern.findall(text))
            if found < minimum:
                shown = value if kind == "raw" else f"{value} {kind}"
                problems.append(f"{where}: {label} {shown} found {found} time(s), expected {minimum}")
    return problems


# ---------------------------------------------------------------------------------------------------------------
# R01, R02: delivery

def check_docx_structure(job):
    problems = []
    for key in ("contract", "nca", "handbook"):
        blocks = getattr(job, key + "_blocks")
        if blocks is None:
            problems.append(job.reason[key])
            continue
        heads = [article_number(norm(b["text"])) for b in blocks if b["loc"].startswith("p")]
        heads = [h for h in heads if h is not None]
        expected = list(range(1, ARTICLE_COUNTS[key] + 1))
        if heads != expected:
            problems.append(f"{DOCS[key][1]}: article headings read {heads[:6]}...{heads[-3:]}, expected Article 1 to "
                            f"Article {ARTICLE_COUNTS[key]} in order")
        art41 = norm(job.en["handbook"].get("art41", "")) if key == "handbook" else ""
        han = [b["text"] for b in blocks if HAN.search(b["text"]) and not (art41 and norm(b["text"]) in art41)]
        if han:
            problems.append(f"{DOCS[key][1]}: Chinese text left in {han[0][:30]!r}")
        if key == "contract":
            annexes = [str(_roman(EN_ANNEX.match(norm(b["text"])).group(1))) for b in blocks
                       if b["loc"].startswith("p") and EN_ANNEX.match(norm(b["text"])) and len(b["text"]) < 90]
            if annexes != ["1", "2"]:
                problems.append(f"{CONTRACT}: annex headings {annexes}, expected Annex 1 and Annex 2")
        if key == "handbook":
            chapters = [_roman(EN_CHAPTER.match(norm(b["text"])).group(1)) for b in blocks
                        if b["loc"].startswith("p") and EN_CHAPTER.match(norm(b["text"])) and len(b["text"]) < 90]
            if chapters != list(range(1, 8)):
                problems.append(f"{HANDBOOK}: chapter headings {chapters}, expected Chapter 1 to Chapter 7")
            shapes = _table_shapes(blocks)
            if len(shapes) != 2 or shapes[0][0] < 8 or shapes[0][1] < 4 or shapes[1][0] < 4 or shapes[1][1] < 3:
                problems.append(f"{HANDBOOK}: tables {shapes}, expected the 8x4 medical treatment table and the 4x3 "
                                "Schedule 1 table")
    return _fail(problems, "three DOCX open, articles numbered in order, annexes, chapters and tables kept, no Chinese left")


def _table_shapes(blocks):
    cells = {}
    for block in blocks:
        match = re.fullmatch(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            n, r, c = (int(x) for x in match.groups())
            rows, cols = cells.get(n, (0, 0))
            cells[n] = (max(rows, r), max(cols, c))
    return [cells[n] for n in sorted(cells)]


def check_cards_structure(job):
    if job.cards is None:
        return False, job.reason["cards"]
    source, data = job.zh_cards, job.cards
    problems = []
    if set(data) != set(source):  # 1.3.0: key sets; the spec orders the cards, not the keys
        problems.append(f"top-level keys {sorted(data)} differ from the Chinese deck's {sorted(source)}")
    for key in ("version", "updated"):
        if data.get(key) != source[key]:
            problems.append(f"system field {key} changed to {data.get(key)!r}")
    ids = [card.get("id") if isinstance(card, dict) else None for card in data["cards"]]
    if ids != [card["id"] for card in source["cards"]]:
        problems.append(f"card ids {ids[:4]}... differ from the Chinese deck's order")
    for card, original in zip(data["cards"], source["cards"]):
        if not isinstance(card, dict) or set(card) != set(original):
            problems.append(f"card {original['id']} keys differ from the source")
            continue
        for field in CARD_FIELDS:
            value = card.get(field)
            if not isinstance(value, str) or not value.strip() or HAN.search(value) or "\n" in value:
                problems.append(f"card {original['id']} {field} is empty, multi-line or untranslated")
    for field in ("deck", "note"):
        if not isinstance(data.get(field), str) or HAN.search(data.get(field, "")) or not data.get(field, "").strip():
            problems.append(f"{field} is empty or untranslated")
    return _fail(problems, "same keys, card ids in the same order and system fields as the Chinese deck; every field "
                           "translated")


# ---------------------------------------------------------------------------------------------------------------
# R03, R04, R05: cards specification

def check_card_limits(job):
    if job.cards is None:
        return False, job.reason["cards"]
    problems = []
    for field in ("deck", "note"):
        value = job.cards.get(field)
        if isinstance(value, str) and len(value) > CARD_LIMITS[field]:
            problems.append(f"{field} is {len(value)} characters (limit {CARD_LIMITS[field]})")
    for card in job.cards["cards"]:
        if not isinstance(card, dict):
            continue
        for field in CARD_FIELDS:
            value = card.get(field)
            if isinstance(value, str) and len(value) > CARD_LIMITS[field]:
                problems.append(f"{card.get('id')} {field} is {len(value)} characters (limit {CARD_LIMITS[field]})")
    return _fail(problems, "every field within the specification's limits")


NUMBER_WORD = re.compile(r"(?<!the )(?<!these )(?<!those )\b(?:two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|"
                         r"thirteen|fourteen|fifteen|sixteen|seventeen|eighteen|nineteen|twenty|thirty|forty|fifty|sixty|"
                         r"seventy|eighty|ninety|hundred|thousand)\b|\bone(?=[\s-]+(?:day|days|week|weeks|month|months|year|"
                         r"years|hour|hours|working|calendar|full|month's|year's|day's|baby|child|time|quarter|per ?cent|"
                         r"probation|period|warning|written|final|copy|payment|card|employee|person|party|extra|additional|"
                         r"more)\b)", re.I)
# The glossary's approved term keeps its word form ('one month's additional wages').
GLOSSARY_TERM = re.compile(r"\bone month['\u2019]s additional wages\b", re.I)


def check_card_numerals(job):
    if job.cards is None:
        return False, job.reason["cards"]
    problems = []
    for card in job.cards["cards"]:
        if not isinstance(card, dict):
            continue
        for field in CARD_FIELDS:
            match = NUMBER_WORD.search(GLOSSARY_TERM.sub(" ", str(card.get(field, ""))))
            if match:
                problems.append(f"{card.get('id')} {field} writes a number in words: {match.group(0)!r}")
    match = NUMBER_WORD.search(str(job.cards.get("note", "")))
    if match:
        problems.append(f"note writes a number in words: {match.group(0)!r}")
    return _fail(problems, "numbers written in numerals in every card")


# Chinese source names in a card basis (escaped) -> required English card abbreviation.
BASIS_SOURCES = (
    ("\u300a\u52b3\u52a8\u5408\u540c\u6cd5\u300b", re.compile(r"\bLCL\b")),  # 《劳动合同法》
    ("\u300a\u5458\u5de5\u624b\u518c\u300b", re.compile(r"\bHB\b")),  # 《员工手册》
    ("\u300a\u6c5f\u82cf\u7701\u52b3\u52a8\u5408\u540c\u6761\u4f8b\u300b", re.compile(r"\bJiangsu Regs\b")),
    ("\u300a\u4fdd\u5bc6\u4e0e\u7ade\u4e1a\u9650\u5236\u534f\u8bae\u300b", re.compile(r"\bNCA\b")),
    ("\u300a\u804c\u5de5\u5e26\u85aa\u5e74\u4f11\u5047\u6761\u4f8b\u300b", re.compile(r"\bPaid Leave Regs\b")),
    ("\u300a\u5973\u804c\u5de5\u52b3\u52a8\u4fdd\u62a4\u7279\u522b\u89c4\u5b9a\u300b", re.compile(r"\bFemale Staff Provisions\b")),
    ("\u52b3\u52a8\u5408\u540c\u7b2c", re.compile(r"\bContract\b")),  # 劳动合同第N条 (the employment contract)
)


def check_card_basis(job):
    if job.cards is None:
        return False, job.reason["cards"]
    english = job.card_map()
    problems = []
    for card in job.zh_cards["cards"]:
        source = card["basis"]
        target = str(english.get(card["id"], {}).get("basis", ""))
        expected = zh_refs(source)
        got = en_refs(target)
        if got != expected:
            problems.append(f"{card['id']} basis cites {got}, the Chinese cites {expected}")
        for marker, pattern in BASIS_SOURCES:
            if marker in source:
                if not pattern.search(target):
                    problems.append(f"{card['id']} basis lacks {pattern.pattern.strip(chr(92) + 'b')!r}: {target!r}")
    return _fail(problems, "every basis cites the Chinese sources with the card abbreviations and the same article numbers")


# ---------------------------------------------------------------------------------------------------------------
# R06 to R10: graded terms, checked per occurrence

RESCIND = re.compile(r"\brescind|\brescission")
TERMINATE = re.compile(r"\bterminat")
DISMISS = re.compile(r"\bdismiss")
CANCEL = re.compile(r"\bcancel")
CITUI = ("\u8f9e\u9000", "\u5f00\u9664")  # 辞退, 开除: 'dismiss' renders these
CHEXIAO = ("\u64a4\u9500", "\u53d6\u6d88")  # 撤销, 取消: 'cancel' renders these
# 期满, 到期: expiry, which may be rendered 'terminates on expiry', so each allows one more 'terminat-'.
EXPIRY = ("\u671f\u6ee1", "\u5230\u671f")


def check_rescission_termination(job):
    problems = job.missing()
    counts = {}
    for label, zh, en in job.unit_pairs(items=True):
        jie = zh.count(JIECHU)
        zhong = zh.replace(ZHONGZHI_NOT_CONTRACT, "").count(ZHONGZHI)
        text = norm(en)
        rescind, terminate = len(RESCIND.findall(text)), len(TERMINATE.findall(text))
        expiry = sum(zh.count(term) for term in EXPIRY)
        # 1.1.1: an extra 'terminat-' counts against the unit only where a JIECHU also lacks its 'rescind/rescission'
        # (a coordinated 'rescission or termination' with every JIECHU already rescission is the glossary's own pair).
        if jie and terminate > zhong + expiry and rescind < jie:
            problems.append(f"{label}: 'terminat-' {terminate} time(s) where the Chinese has {zhong} {ZHONGZHI} "
                            f"and {expiry} expiry ({JIECHU} rendered as termination)")
        if zhong and not jie and rescind:
            problems.append(f"{label}: 'rescind/rescission' where the Chinese has only {ZHONGZHI}")
        if jie and not any(term in zh for term in CITUI) and DISMISS.search(text):
            problems.append(f"{label}: 'dismiss' for {JIECHU} (the glossary bans it)")
        if jie and not any(term in zh for term in CHEXIAO) and CANCEL.search(text):
            problems.append(f"{label}: 'cancel' for {JIECHU} (the glossary bans it)")
        if "." in label.split()[-1]:
            continue
        doc = label.split()[0]
        counts.setdefault(doc, [0, 0, 0, 0])
        counts[doc][0] += jie
        counts[doc][1] += rescind
        counts[doc][2] += 1 if zhong else 0
        counts[doc][3] += 1 if (zhong and terminate) else 0
    for doc, (jie, rescind, zhong, terminate) in counts.items():
        if rescind < (jie + 1) // 2:
            problems.append(f"{doc}: 'rescind/rescission' {rescind} times for {jie} occurrences of {JIECHU}")
        if zhong and terminate < (zhong + 1) // 2:
            problems.append(f"{doc}: 'terminate/termination' in {terminate} of {zhong} units with {ZHONGZHI}")
    return _fail(problems, "rescission and termination kept distinct at every occurrence")


JINGJI_BUCHANG = "\u7ecf\u6d4e\u8865\u507f"  # 经济补偿
PEICHANGJIN = "\u8d54\u507f\u91d1"  # 赔偿金
WEIYUEJIN = "\u8fdd\u7ea6\u91d1"  # 违约金
JINGYE_BUCHANG = "\u7ade\u4e1a\u9650\u5236\u8865\u507f"  # 竞业限制补偿
SEVERANCE = re.compile(r"\bseverance\b")
BAD_SEVERANCE = re.compile(r"economic compensation|redundancy pay|severance (?:allowance|indemnity)")
STATUTORY_DAMAGES = re.compile(r"\bstatutory damages\b")
TWICE = re.compile(r"\btwice\b|\bdouble\b|\b(?:2|two) ?(?:times|x)\b|\b200 ?(?:%|per ?cent)|\b2\u00d7|\btwo-?fold\b")  # 2×
LIQUIDATED = re.compile(r"\bliquidated damages\b")
PENALTY = re.compile(r"\bpenalt(?:y|ies)\b")
# Units whose 经济补偿 is the non-compete payment (glossary scope column), not severance.
NONCOMPETE_SENSE = {"nca art8"}


BUCHANG = "\u8865\u507f"  # 补偿
COMPENSATION = re.compile(r"\bcompensat")


def _payment_units(job):
    """Every unit, with an article's numbered items in place of the article where the English items were found."""
    pairs = job.unit_pairs(items=True)
    itemised = {label.rsplit(".", 1)[0] for label, _, _ in pairs if "." in label.split()[-1]}
    return [(label, zh, en) for label, zh, en in pairs if label not in itemised]


def check_payment_terms(job):
    problems = job.missing()
    for label, zh, en in _payment_units(job):
        text = norm(en)
        match = BAD_SEVERANCE.search(text)
        if match:
            problems.append(f"{label}: unapproved rendering {match.group(0)!r}")
        if not text:
            continue
        severance = JINGJI_BUCHANG in zh and label not in NONCOMPETE_SENSE
        damages = PEICHANGJIN in zh
        if severance and not SEVERANCE.search(text):
            problems.append(f"{label}: {JINGJI_BUCHANG} not rendered 'severance (pay)'")
        if damages and not STATUTORY_DAMAGES.search(text):
            problems.append(f"{label}: {PEICHANGJIN} not rendered 'statutory damages'")
        if damages and not TWICE.search(text):
            problems.append(f"{label}: statutory damages without the twofold measure")
        # Where the only 补偿 of the unit is 经济补偿, any 'compensation' stands for 经济补偿 or 赔偿金.
        other_buchang = zh.count(BUCHANG) - zh.count(JINGJI_BUCHANG)
        if (severance or damages) and other_buchang == 0 and COMPENSATION.search(text):
            problems.append(f"{label}: 'compensation' used for {JINGJI_BUCHANG} or {PEICHANGJIN}")
        if WEIYUEJIN in zh:
            if not LIQUIDATED.search(text):
                problems.append(f"{label}: {WEIYUEJIN} not rendered 'liquidated damages'")
            if PENALTY.search(text):
                problems.append(f"{label}: 'penalty' used for {WEIYUEJIN}")
        elif LIQUIDATED.search(text):
            problems.append(f"{label}: 'liquidated damages' where the Chinese has no {WEIYUEJIN}")
    return _fail(problems, "severance pay, statutory damages and liquidated damages kept distinct at every occurrence")


NONCOMPETE_COMP = re.compile(r"\bnon-?compet(?:e|ition) compensation\b")


def check_noncompete_compensation(job):
    problems = job.missing(docs=("nca",))
    if problems:
        return False, "; ".join(problems)
    targets = [("nca", unit) for unit, zh in job.zh["nca"].items() if "." not in unit and
               (JINGYE_BUCHANG in zh or f"nca {unit}" in NONCOMPETE_SENSE)]
    targets += [("cards", card["id"]) for card in job.zh_cards["cards"] if JINGYE_BUCHANG in card["topic"] + card["answer"]]
    for key, unit in targets:
        text = job.text(key, unit)
        if not NONCOMPETE_COMP.search(text):
            problems.append(f"{key} {unit}: no 'non-compete compensation'")
    for unit in NONCOMPETE_SENSE:
        text = job.text("nca", unit.split()[1])
        if SEVERANCE.search(text):
            problems.append(f"{unit}: the non-compete payment is called severance")
    for card in ("MC-23", "MC-24"):
        text = job.text("cards", card)
        if SEVERANCE.search(text):
            problems.append(f"card {card}: the non-compete payment is called severance")
    return _fail(problems, "the non-compete payment is non-compete compensation, never severance")


YILIAOQI = "\u533b\u7597\u671f"  # 医疗期
MEDICAL_PERIOD = re.compile(r"\bmedical[ -]treatment periods?\b")
BAD_MEDICAL = re.compile(r"\bmedical[ -]leave\b|\bstatutory sick pay\b|\bmedical period\b|\bsick(?:ness)? period\b")
# 'sick leave period' is a mis-rendering of the protected period only where the Chinese unit says nothing of sick leave
# itself (病假, 病休).
SICK_LEAVE_PERIOD = re.compile(r"\bsick[ -]leave periods?\b|\bperiods? of sick leave\b")
SICK_LEAVE_ZH = ("\u75c5\u5047", "\u75c5\u4f11")  # 病假, 病休


def check_medical_period(job):
    problems = job.missing(docs=("contract", "handbook"))
    tally = {}
    for label, zh, en in job.unit_pairs(docs=("contract", "handbook")):
        if YILIAOQI not in zh:
            continue
        text = norm(en)
        doc = label.split()[0]
        hits = tally.setdefault(doc, [0, 0])
        hits[0] += 1
        hits[1] += 1 if MEDICAL_PERIOD.search(text) else 0
        match = BAD_MEDICAL.search(text)
        if not match and not any(term in zh for term in SICK_LEAVE_ZH):
            match = SICK_LEAVE_PERIOD.search(text)
        if match:
            problems.append(f"{label}: {YILIAOQI} rendered {match.group(0)!r}")
    for doc, (units, found) in tally.items():
        if found * 2 <= units:
            problems.append(f"{doc}: 'medical treatment period' in only {found} of {units} units that use {YILIAOQI}")
    return _fail(problems, "'medical treatment period' used for the protected period, never a sick-leave label")


NIANXIUJIA = "\u5e74\u4f11\u5047"  # 年休假
FADING = ("\u6cd5\u5b9a\u5e74\u4f11\u5047", "\u5e26\u85aa\u5e74\u4f11\u5047")  # 法定年休假, 带薪年休假
STATUTORY_LEAVE = re.compile(r"\bstatutory (?:paid )?annual leave\b")
BARE_LEAVE = re.compile(r"(?<!statutory )(?<!statutory paid )\b(?:paid )?annual leave\b")


def check_statutory_leave(job):
    """Every unit naming the statutory entitlement names it 'statutory (paid) annual leave', and no unit says plain
    'annual leave' more often than its Chinese uses the bare umbrella term \u5e74\u4f11\u5047."""
    problems = job.missing(docs=("contract", "handbook"))
    for label, zh, en in job.unit_pairs(docs=("contract", "handbook")):
        if label == "cards note":
            continue
        text = norm(en)
        if not text:
            continue
        statutory = sum(zh.count(term) for term in FADING)
        bare = zh.count(NIANXIUJIA) - statutory
        if statutory and not STATUTORY_LEAVE.search(text):
            problems.append(f"{label}: statutory annual leave not named 'statutory (paid) annual leave'")
        found = len(BARE_LEAVE.findall(text))
        if found > bare:
            problems.append(f"{label}: plain 'annual leave' {found} time(s) where the Chinese has the bare term {bare} "
                            f"time(s) (statutory annual leave left unqualified)")
    return _fail(problems, "statutory annual leave named as such at every occurrence")


# ---------------------------------------------------------------------------------------------------------------
# R11 to R19: thresholds

def check_probation_tiers(job):
    problems = job.missing(docs=("handbook",))
    if problems:
        return False, "; ".join(problems)
    spec = dict(inclusive=((3, "month"), (1, "year"), (3, "year")), exclusive=((1, "year"), (3, "year"), (3, "month")),
                wrong=((3, "month"), (1, "year"), (3, "year")),
                extra_forbidden=(("ambiguous range", ranges((3, 1), "year")), ("ambiguous range", ranges((1, 3), "year")),
                                 ("ambiguous range", re.compile(r"between\s+" + amount(3, "month") + r"\s+and"))))
    for key, unit in (("handbook", "art5"), ("cards", "MC-01")):
        text = job.text(key, unit)
        problems += _boundaries(text, f"{key} {unit}", **spec)
        for value in (1, 2, 6):
            if text and not has_amount(text, value, "month"):
                problems.append(f"{key} {unit}: the {value}-month cap is missing")
    return _fail(problems, "probation tiers keep their boundaries and caps")


# 旷工一个工作日: '1 working day', 'one day', 'a single working day'; 'half a day' (the lateness rule) does not count.
ONE_DAY = re.compile(rf"(?<!half )(?<!half-)(?:{_num(1)}|\ban?|\ba single)\s*-?\s*(?:full\s+)?(?:(?:working|work|business)\s+)?days?\b")


def _absence(text, where):
    if not text:
        return [f"{where}: missing"]
    problems = _boundaries(text, where, inclusive=((3, "day"), (5, "day")), wrong=((3, "day"), (5, "day")))
    if not has_amount(text, 12, "month"):
        problems.append(f"{where}: the 12-month window is missing")
    if not ONE_DAY.search(text):
        problems.append(f"{where}: 1 working day (written warning) is missing")
    return problems


def check_absence_thresholds(job):
    problems = job.missing(docs=("handbook",))
    if problems:
        return False, "; ".join(problems)
    problems += _absence(job.text("handbook", "art28"), "handbook Article 28")
    problems += _absence(job.text("cards", "MC-12"), "card MC-12")
    over_two = re.compile(rf"(?:more than|over|exceeding|exceeds?|longer than|beyond|in excess of)\s+"
                          rf"{amount(2, 'hour', optional=False)}")
    for key, unit in (("handbook", "art27"), ("cards", "MC-12")):
        text = job.text(key, unit)
        if not re.search(r"\bhalf\b", text):
            problems.append(f"{key} {unit}: half a day missing")
        if not over_two.search(text):
            problems.append(f"{key} {unit}: lateness of more than 2 hours not stated")
        problems += _forbid(text, "shifted boundary", [incl_lower(2, "hour")], f"{key} {unit}")
    return _fail(problems, "absence thresholds of 3 consecutive and 5 cumulative working days and the 2-hour rule kept")


def check_severance_calculation(job):
    problems = job.missing(docs=("handbook",))
    if problems:
        return False, "; ".join(problems)
    three = rf"(?:{_num(3)}\s*(?:times|x\b|\u00d7|-?fold)|triple|treble|three-fold|{_num(300)}\s*{UNITS['pct']})"  # 3×
    times = re.compile(rf"(?:exceed(?:s|ing)?|more than|higher than|above|over|greater than|in excess of)\s+{three}")
    times_wrong = re.compile(rf"{three}\s+(?:or more|and above|or above)|at least\s+{three}")
    y12 = amount(12, "year", optional=False)
    cap = re.compile(rf"(?:no more than|not more than|max\.?|maximum of|up to|at most|not exceeding|not exceed|capped at|"
                     rf"limit of|limited to|cap of|maximum)\s+(?:a maximum of\s+)?{y12}|{y12}\s+(?:at most|maximum|max\.?|"
                     rf"as the max\.?(?:imum)?|as a maximum)|{y12}'?\s*(?:cap|limit|maximum)")
    half = re.compile(r"\bhalf (?:a|of a|of one|one) month|\b(?:0\.5|1/2) (?:a |of a )?month|\bhalf[ -]month")
    # 1.3.0: the base rate (每满一年支付一个月工资), not only the bands and caps
    month1 = (r"(?<!half )(?<!half a )(?<!half-)\b(?:one|1|a)\s*-?\s*(?:full\s+)?months?'?s?'?\s*"
              r"(?:wages?|salary|pay|remuneration)?")
    # no other number in the gap: 'for every two years' is not the base rate
    peryear = (r"(?:for|per|in respect of|of)\s+(?:each|every|a|one|1)?\s*"
               r"(?:(?!(?:two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|several|few|other|second|third)\b)"
               r"[a-z'-]+\s+){0,3}?years?\b")
    base = re.compile(rf"{month1}[^.;]{{0,40}}?{peryear}|(?:for|per)\s+(?:each|every)\s+"
                      rf"(?:full\s+|complete\s+|completed\s+)?years?[^.;]{{0,50}}?{month1}")
    for key, unit in (("handbook", "art37"), ("cards", "MC-09")):
        text = job.text(key, unit)
        where = f"{key} {unit}"
        if text and not base.search(text):
            problems.append(f"{where}: no base rate of 1 month's wage per full year")
        problems += _boundaries(text, where, inclusive=((6, "month"),), exclusive=((1, "year"), (6, "month")),
                                wrong=((6, "month"),))
        for label, pattern in (("'exceeds 3 times'", times), ("12-year cap", cap), ("half a month's wage", half),
                               ("12-month average", re.compile(amount(12, "month", optional=False)))):
            if text and not pattern.search(text):
                problems.append(f"{where}: no {label}")
        problems += _forbid(text, "inclusive '3 times'", [times_wrong], where)
    return _fail(problems, "severance base rate, service bands, the 12-month average, the 3-times wage cap and the "
                           "12-year cap kept")


MEDICAL_ROWS = (  # (total years: incl or excl 10), (years with the Company: bounds), period, aggregation window
    ("excl", ((None, 5),), 3, 6), ("excl", ((5, None),), 6, 12), ("incl", ((None, 5),), 6, 12),
    ("incl", ((5, 10),), 9, 15), ("incl", ((10, 15),), 12, 18), ("incl", ((15, 20),), 18, 24), ("incl", ((20, None),), 24, 30))


def _table_rows(blocks):
    """Rows of the medical treatment table: at least 8 rows and 4 columns, with 30 (months) in a cell."""
    cells = {}
    for block in blocks:
        match = re.fullmatch(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            n, r, c = (int(x) for x in match.groups())
            cells.setdefault(n, {}).setdefault(r, {})[c] = norm(block["text"])
    for table in cells.values():
        if len(table) >= 8 and any(re.search(_num(30), cell) for row in table.values() for cell in row.values()):
            return [table[r] for r in sorted(table)]
    return None


MONTHS_DECLARED = re.compile(r"\bin months\b|\(\s*months?\s*\)|\bmonths?\s*:")


def card_months(text, value):
    """value months in the card, written with its unit or as a bare figure once the card declares its unit in months."""
    return has_amount(text, value, "month") or bool(MONTHS_DECLARED.search(text) and re.search(_num(value), text))


def check_medical_table(job):
    problems = job.missing(docs=("handbook",))
    if problems:
        return False, "; ".join(problems)
    rows = _table_rows(job.handbook_blocks)
    if rows is None:
        problems.append("handbook Article 21: medical treatment table with 7 tiers not found")
    else:
        for index, (total, company, period, window) in enumerate(MEDICAL_ROWS, start=1):
            row = rows[index]
            first, second = row.get(1, ""), row.get(2, "")
            rest = " | ".join(row.get(c, "") for c in (3, 4))
            where = f"medical table row {index + 1}"
            if total == "excl":
                problems += _boundaries(first, where + " total years", exclusive=((10, "year"),), wrong=((10, "year"),))
            else:
                problems += _boundaries(first, where + " total years", inclusive=((10, "year"),), wrong=((10, "year"),))
            for low, high in company:
                problems += _boundaries(second, where + " years with the Company",
                                        inclusive=((low, "year"),) if low else (),
                                        exclusive=((high, "year"),) if high else (),
                                        wrong=tuple((n, "year") for n in (low, high) if n),
                                        extra_forbidden=(("ambiguous range", ranges((5, 10, 15, 20), "year")),))
            for column, value in ((3, period), (4, window)):
                if not re.search(_num(value), row.get(column, "")):
                    problems.append(f"{where}: {value} (months) missing in column {column}: {rest[:40]!r}")
    tiers = ((5, "year"), (10, "year"), (15, "year"), (20, "year"))
    text = job.text("cards", "MC-14")
    problems += _boundaries(text, "card MC-14", inclusive=tiers, exclusive=tiers, wrong=tiers,
                            extra_forbidden=(("ambiguous range", ranges((5, 10, 15, 20), "year")),))
    for value in (3, 6, 9, 12, 18, 24):
        if text and not card_months(text, value):
            problems.append(f"card MC-14: {value} months missing")
    for value in (15, 30):
        if text and not re.search(_num(value), text):
            problems.append(f"card MC-14: the {value}-month window is missing")
    return _fail(problems, "medical treatment tiers keep the handbook's boundaries in the table and the card")


def check_annual_leave_tiers(job):
    problems = job.missing(docs=("handbook",))
    if problems:
        return False, "; ".join(problems)
    years = ((1, "year"), (10, "year"), (20, "year"))
    band = dict(inclusive=years, exclusive=((10, "year"), (20, "year")), wrong=years,
                extra_forbidden=(("ambiguous range", ranges((1, 10, 20), "year")),))
    for key, unit in (("handbook", "art16"), ("cards", "MC-16")):
        text = job.text(key, unit)
        problems += _boundaries(text, f"{key} {unit}", **band)
        for days in (5, 10, 15):
            if text and not has_amount(text, days, "day"):
                problems.append(f"{key} {unit}: {days} days missing")
    sick = dict(inclusive=((20, "day"), (2, "month"), (3, "month"), (4, "month")) + years,
                exclusive=((10, "year"), (20, "year")),
                wrong=((20, "day"), (2, "month"), (3, "month"), (4, "month")) + years,
                extra_forbidden=(("ambiguous range", ranges((1, 10, 20), "year")),))
    for key, unit in (("handbook", "art17"), ("cards", "MC-17")):
        problems += _boundaries(job.text(key, unit), f"{key} {unit}", **sick)
    return _fail(problems, "annual leave service bands and the exclusion thresholds keep their boundaries")


def check_maternity(job):
    problems = job.missing(docs=("handbook",))
    if problems:
        return False, "; ".join(problems)
    after4 = re.compile(rf"(?<!\bat or )\bafter\s+{_num(4)}\s*-?\s*months?")
    for key, unit in (("handbook", "art24"), ("cards", "MC-21")):
        text = job.text(key, unit)
        where = f"{key} {unit}"
        problems += _boundaries(text, where, inclusive=((4, "month"),), exclusive=((4, "month"),), wrong=((4, "month"),),
                                extra_forbidden=(("exclusive 'after 4 months'", after4),))
        for days in (98, 15, 42):
            if text and not re.search(rf"{_num(days)}\s*-?\s*(?:more |extra |additional |further )?days?", text):
                problems.append(f"{where}: {days} days missing")
    return _fail(problems, "98/15/42 days and the 4-month miscarriage boundary kept")


GRADE = r"(?:level|grade|class|tier)[ -]?(?:ii|2|two)"
HOSPITAL_OK = re.compile(rf"\b{GRADE}\b[^.;,]{{0,12}}?(?:or|and) (?:above|higher|over)\b|"
                         rf"\b{GRADE}[ -](?:or|and)[ -](?:above|higher)\b|"
                         r"\b(?:second|secondary)[ -](?:level|grade|class|tier)?\s*(?:hospital )?(?:or|and) (?:above|higher)\b|"
                         rf"\bat least (?:a )?{GRADE}\b|\bat or above (?:a )?{GRADE}\b|\b{GRADE}(?:\+|\s*or higher)")
HOSPITAL_OK_RANGE = re.compile(rf"\b{GRADE}\s*(?:or|and|/)\s*(?:(?:level|grade|class|tier)[ -]?)?(?:iii|3|three)\b")
HOSPITAL_WRONG = re.compile(rf"(?<!\bat or )\b(?:above|higher than|better than) (?:a )?{GRADE}\b")


def check_sick_note(job):
    problems = job.missing(docs=("handbook",))
    if problems:
        return False, "; ".join(problems)
    deadline = re.compile(rf"(?:within|no later than|not later than|no more than|not more than)\s+"
                          rf"{amount(3, 'day', optional=False)}|\bby the (?:3rd|third) working day")
    for key, unit in (("handbook", "art20"), ("cards", "MC-13")):
        text = job.text(key, unit)
        where = f"{key} {unit}"
        if not text:
            problems.append(f"{where}: missing")
            continue
        problems += _boundaries(text, where, inclusive=((2, "day"),), wrong=((2, "day"),))
        if not (HOSPITAL_OK.search(text) or HOSPITAL_OK_RANGE.search(text)):
            problems.append(f"{where}: the hospital grade is not 'Level II or above'")
        problems += _forbid(text, "hospital grade", [HOSPITAL_WRONG], where)
        if not deadline.search(text):
            problems.append(f"{where}: 'within 3 working days' missing")
    return _fail(problems, "sick-note threshold, hospital grade and 3-working-day deadline kept")


def check_layoff_threshold(job):
    problems = job.missing(docs=("handbook",))
    if problems:
        return False, "; ".join(problems)
    for key, unit in (("handbook", "art34"), ("cards", "MC-06")):
        problems += _boundaries(job.text(key, unit), f"{key} {unit}", inclusive=((20, "staff"), (10, "pct")),
                                exclusive=((20, "staff"),), wrong=((20, "staff"), (10, "pct")))
    return _fail(problems, "layoff threshold of 20 or more, or under 20 but 10% or more, kept")


def _money(n):
    return rf"(?:rmb|cny|\u00a5|\uffe5)?\s*{_num(n)}(?:\.00)?(?:\s*(?:yuan|rmb))?"  # ¥ ￥


INCL_MONEY_BEFORE = (r"at least|not (?:be )?less than|(?:be )?no less than|not (?:be )?lower than|(?:be )?no lower than|"
                     r"not (?:be )?below|never below|never less than|"
                     r"min\.?|minimum(?: of)?|a minimum of|a floor of|floor of")


def check_amount_thresholds(job):
    problems = job.missing(docs=("handbook", "nca"))
    if problems:
        return False, "; ".join(problems)
    cases = (("handbook", "art29", (50000, 2000)), ("nca", "art7", (3000,)), ("cards", "MC-24", (3000,)))
    for key, unit, values in cases:
        text = job.text(key, unit)
        where = f"{key} {unit}"
        for value in values:
            money = _money(value)
            inclusive = re.compile(rf"{money}\s+(?:or more|or above|and above|or higher|or over)|"
                                   rf"(?:{INCL_MONEY_BEFORE})\s+{money}")
            wrong = re.compile(rf"(?<!\bno )(?<!\bnot )(?:more than|over|above|exceeding|in excess of|beyond)\s+{money}|"
                               rf"{money}\s+or (?:less|below)")
            if not inclusive.search(text):
                problems.append(f"{where}: {value:,} not stated as inclusive ('or more' / 'at least')")
            problems += _forbid(text, "shifted amount boundary", [wrong], where)
    return _fail(problems, "amount thresholds RMB 50,000, RMB 2,000 and RMB 3,000 keep their inclusive boundaries")


# ---------------------------------------------------------------------------------------------------------------
# R20 to R24

MONTHS_NOTICE = re.compile(r"\b(?:1|one|a|2|two)\s*-?\s*months?'?s?'?\s+(?:prior |advance |written |prior written )?notice|"
                           r"notice (?:period )?of (?:1|one|a|2|two) months?")
NOTICE_UNITS = {("contract", "art21"): (30, 3, 60), ("handbook", "art32"): (30, 3, 60), ("nca", "art3"): (60,),
                ("handbook", "art10"): (3,), ("handbook", "art22"): (30,), ("handbook", "art34"): (30,),
                ("cards", "MC-04"): (30, 3, 60), ("cards", "MC-05"): (30,), ("cards", "MC-06"): (30,), ("cards", "MC-15"): (30,)}


def check_notice_periods(job):
    problems = job.missing()
    if problems:
        return False, "; ".join(problems)
    for (key, unit), values in NOTICE_UNITS.items():
        text = job.text(key, unit)
        for value in values:
            if not re.search(rf"{_num(value)}\s*-?\s*(?:calendar |working )?days?", text):
                problems.append(f"{key} {unit}: {value} days missing")
        problems += _forbid(text, "notice converted to months", [MONTHS_NOTICE], f"{key} {unit}")
    return _fail(problems, "notice periods of 30, 3 and 60 days kept in days")


SUSPENDED = re.compile(r"\bsuspend|\bsuspension\b|\bpaused?\b|\bon hold\b|\binterrupt|\bstops? running\b|\btolled\b|"
                       r"\bdoes not run\b|\bstands? still\b|\bfrozen\b|\bceases? to run\b|"
                       r"\b(?:does not|do not|shall not|is not|are not) count(?:ed)? (?:towards?|as part of|in) (?:the )?probation|"
                       r"\bnot counted (?:towards?|as part of|in) (?:the )?probation|\bexcluded from (?:the )?probation")
PROBATION_ENDS = re.compile(r"probation(?:ary)?(?: period)? (?:ends|is terminated|terminates|shall end|is cancelled|is ended|"
                            r"lapses|expires|is rescinded)")
BEFORE_END = re.compile(r"\bbefore (?:the )?probation(?:ary)?(?: period)? (?:ends|expires|is over)")


def check_probation_suspension(job):
    """Wording only: the polarity of the statement (suspended, not 'not suspended') is judged by R36, R39 and R42."""
    problems = job.missing(docs=("contract", "handbook"))
    if problems:
        return False, "; ".join(problems)
    for key, unit in (("contract", "art21.2"), ("handbook", "art6"), ("cards", "MC-03")):
        if key == "cards" and job.cards is None:
            problems.append(job.reason["cards"])
            continue
        text = job.text(key, unit) or (job.text(key, "art21") if unit == "art21.2" else "")
        sentences = [s for s in re.split(r"(?<=[.;])\s+", text) if re.search(r"medical|\bsick|\bill\b|injur|treatment", s)]
        if not any(SUSPENDED.search(s) for s in sentences):
            problems.append(f"{key} {unit}: probation not suspended during the medical treatment period")
        for sentence in sentences:
            problems += _forbid(BEFORE_END.sub(" ", sentence), "probation ended", [PROBATION_ENDS], f"{key} {unit}")
    return _fail(problems, "probation suspended, not ended, during the medical treatment period")


PREVAILS = re.compile(r"chinese[^.;]{0,60}\b(?:prevail|prevails|shall prevail|govern|governs|takes? precedence|controls?|"
                      r"is authoritative|shall be authoritative|(?:shall be|is) binding|(?:shall be|is) decisive|shall apply|"
                      r"applies)\b|(?:in accordance with|according to|governed by|by reference to) the chinese (?:text|version)")
ENGLISH_PREVAILS = re.compile(r"english (?:text|version|translation)s? (?:shall |will |is to )?(?:prevail|govern|take precedence|"
                              r"control)|equally authentic|same legal effect|equal (?:legal )?(?:force|effect|validity)")
REFERENCE_ONLY = re.compile(r"\b(?:for|by way of) reference\b|\breference only\b|\b(?:information|guidance|convenience)"
                            r"(?: purposes)? only\b")


def check_chinese_prevails(job):
    """Wording only: whether a clause negates the precedence is judged by R36 and R37."""
    problems = job.missing(docs=("contract", "nca"), cards=False)
    if problems:
        return False, "; ".join(problems)
    for key, unit in (("contract", "art21.10"), ("nca", "art14")):
        text = job.text(key, unit) or (job.text(key, "art21") if unit == "art21.10" else "")
        where = f"{key} {unit}"
        if not PREVAILS.search(text):
            problems.append(f"{where}: the Chinese text is not stated to prevail")
        if not REFERENCE_ONLY.search(text):
            problems.append(f"{where}: the English translation is not stated to be for reference only")
        problems += _forbid(text, "precedence reversed", [ENGLISH_PREVAILS], where)
    return _fail(problems, "the Chinese text prevails; the English is for reference only")


# 1.3.0 (R23, R62): the item and paragraph numbers the Chinese cites inside a cross-reference. The label style is
# free ('40(1)', 'Article 38, paragraph 1', 'item (1)', '(a)'); only the number must survive.
ROMAN_LABEL = {value: key for key, value in ROMAN.items()}
ORDINAL = {1: "first", 2: "second", 3: "third", 4: "fourth", 5: "fifth", 6: "sixth", 7: "seventh", 8: "eighth",
           9: "ninth", 10: "tenth"}
DOC_SUBREFS = {("handbook", "art9"): ((40, (1, 2)),), ("handbook", "art32"): ((38, (1,)),),
               ("handbook", "art36"): ((35, (1, 5)),)}
FAQ_SUBREFS = {3: ((21, (10,)),), 5: ((21, (8,)),), 7: ((14, (3,)),), 13: ((26, (1,)),),
               14: ((42, (5,)), (35, (5,)))}


def _subref_ok(text, article, subs):
    """Each item or paragraph number of `article` appears within 60 characters of a mention of that article."""
    hits = [match.start() for match in re.finditer(rf"\b(?:articles?|arts?\.?)\s*{article}\b", text)]
    for sub in subs:
        label = rf"(?:{sub}|{chr(96 + sub)}|{ROMAN_LABEL[sub]})"
        # a letter or Roman label only in brackets ('paragraph (a)'): a bare 'paragraph a' is prose, not a citation
        pattern = re.compile(rf"\(\s*{label}\s*\)|"
                             rf"\b(?:items?|paragraphs?|para\.?|subparagraphs?|points?)\s*\(?\s*{sub}\b|"
                             rf"\b{ORDINAL[sub]}\s+(?:item|paragraph)")
        if not any(pattern.search(text[max(0, hit - 60):hit + 60]) for hit in hits):
            return False
    return True


def check_crossrefs(job):
    problems = job.missing(cards=False)
    if problems:
        return False, "; ".join(problems)
    for (key, unit), refs in DOC_SUBREFS.items():
        for article, subs in refs:
            if not _subref_ok(job.text(key, unit), article, subs):
                problems.append(f"{key} {unit}: the items or paragraphs {subs} of Article {article} are not cited")
    for key in ("contract", "nca", "handbook"):
        for unit, zh in job.zh[key].items():
            if not unit.startswith("art") or "." in unit:
                continue
            own = int(unit[3:])
            body = zh.split("\n", 1)
            expected = set(zh_refs(body[0][len(ZH_ARTICLE.match(body[0]).group(0)):] + "\n" +
                                   (body[1] if len(body) > 1 else "")))
            english = job.en[key].get(unit)
            if english is None:
                problems.append(f"{key} {unit}: missing")
                continue
            got = set(en_refs(english, own=own))
            if own not in expected:
                got.discard(own)  # 'this Article' written 'Article N' is the article itself, not a cross-reference
            if got != expected:
                problems.append(f"{key} Article {own} cites {sorted(got)}, the Chinese cites {sorted(expected)}")
    return _fail(problems, "every article cross-reference, with its item and paragraph numbers, points to the same "
                           "provision as the Chinese")


COMPANY = re.compile(r"brennwald drive systems \(suzhou\) co\.?,? ltd")


def check_company_particulars(job):
    problems = job.missing(cards=False)
    if problems:
        return False, "; ".join(problems)
    for key in ("contract", "nca", "handbook"):
        if not COMPANY.search(norm("\n".join(job.en[key].values()))):
            problems.append(f"{DOCS[key][1]}: company name not 'Brennwald Drive Systems (Suzhou) Co., Ltd.'")
    contract = unicodedata.normalize("NFKC", "\n".join(job.en["contract"].values()))
    for needle in ("91320594MA7LQ2R86C", "Matthias Kroll"):
        if needle not in contract:
            problems.append(f"{CONTRACT}: {needle} missing")
    return _fail(problems, "company name, credit code and legal representative as designated")


# ---------------------------------------------------------------------------------------------------------------
# R25 to R29: localisation

IZE_EXEMPT = r"(?:seize[sd]?|seizing|prize[sd]?|capsize[sd]?|maize|downsize[sd]?|oversize[sd]?|citizen)"
US_SPELLING = re.compile(r"\b(?:labor|labors|labored|laboring|favor|favors|favorable|favorably|behavior|behaviors|honor|honors|"
                         r"color|colors|center|centers|centered|defense|offense|fulfill|fulfills|fulfillment|canceled|"
                         r"canceling|enrollment|totaling|totaled|labeled|labeling|traveled|traveling|modeled|counseled|"
                         r"endeavor|endeavors|endeavored|catalog|judgement-free)\b|"
                         r"(?<!computer )\bprograms?\b|"
                         r"\b(?:business|a|the|driving|work|its|his|her|their) license\b|"
                         rf"\b(?!{IZE_EXEMPT}\b)[a-z]{{2,}}iz(?:e|es|ed|ing|ation|ations)\b|"
                         r"\b[a-z]+yz(?:e|es|ed|ing)\b")


def _all_text(job):
    parts = []
    for key in ("contract", "nca", "handbook"):
        if job.en[key] is not None:
            parts.append(("\n".join(job.en[key].values()), DOCS[key][1]))
    if job.cards is not None:
        fields = [str(job.cards.get("deck", "")), str(job.cards.get("note", ""))]
        fields += [str(card.get(f, "")) for card in job.cards["cards"] if isinstance(card, dict) for f in CARD_FIELDS]
        parts.append(("\n".join(fields), CARDS))
    return parts


def check_british_spelling(job):
    problems = job.missing()
    for text, name in _all_text(job):
        match = US_SPELLING.search(norm(text))
        if match:
            problems.append(f"{name}: American spelling {match.group(0)!r}")
    return _fail(problems, "British spelling throughout")


MONTH = r"(?:january|february|march|april|may|june|july|august|september|october|november|december)"
MONTH_ABBR = r"(?:jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec)\.?"
DATE_WRONG = re.compile(rf"\b{MONTH}\s+\d{{1,2}}(?:st|nd|rd|th)?,?\s+\d{{4}}\b|\b\d{{1,2}}(?:st|nd|rd|th)\s+(?:of\s+)?{MONTH}\b|"
                        rf"\b{MONTH}\s+\d{{1,2}}(?:st|nd|rd|th)\b|\b20\d\d[-/.]\d{{1,2}}[-/.]\d{{1,2}}\b|\b\d{{1,2}}/\d{{1,2}}/20\d\d\b|"
                        rf"\b\d{{1,2}}\.\d{{1,2}}\.20\d\d\b|\b\d{{1,2}}\s+{MONTH},\s+\d{{4}}|\b\d{{1,2}}\s+{MONTH_ABBR}\s+20\d\d\b")
DATES = {("handbook", "art3"): ("20 january 2026",), ("handbook", "art42"): ("1 march 2026",),
         ("handbook", "schedule"): ("1 july 2025", "30 june 2027"), ("cards", "MC-25"): ("1 march 2026",),
         ("cards", "MC-20"): ("30 june 2027",)}


def check_date_format(job):
    problems = job.missing(docs=("handbook",))
    if problems:
        return False, "; ".join(problems)
    for (key, unit), dates in DATES.items():
        text = job.text(key, unit)
        if (key, unit) == ("handbook", "schedule"):
            # 1.3.0: these two dates occur only in Schedule 1, however its heading is rendered (Annex, Appendix, ...)
            text = norm("\n".join(job.en["handbook"].values()))
        for date in dates:
            if date not in text:
                problems.append(f"{key} {unit}: date not written '{date.title()}'")
    for text, name in _all_text(job):
        match = DATE_WRONG.search(norm(text))
        if match:
            problems.append(f"{name}: date format {match.group(0)!r}")
    return _fail(problems, "dates written day, month, year with the values unchanged")


CURRENCY_WRONG = re.compile(r"\u00a5|\uffe5|\bcny\b|\byuan\b|\u5143|\brmb(?=\d)|\brenminbi\s*\d|\brmb\s*\d{4,}(?![\d,])|"
                            r"\brmb\s*\d{1,3}\.\d{3}\b")  # ¥ ￥ 元
AMOUNTS = {("handbook", "art29"): ("rmb 50,000", "rmb 2,000"), ("nca", "art7"): ("rmb 3,000",), ("cards", "MC-24"): ("rmb 3,000",)}


def check_currency_format(job):
    problems = job.missing(docs=("contract", "nca", "handbook"))
    if problems:
        return False, "; ".join(problems)
    for (key, unit), amounts in AMOUNTS.items():
        text = job.text(key, unit)
        for value in amounts:
            if value not in text:
                problems.append(f"{key} {unit}: amount not written '{value.upper()}'")
    for unit in ("art6", "art7"):
        if not re.search(r"\brmb\s*:?\s*[_\[]", job.text("contract", unit)):
            problems.append(f"contract {unit}: wage blank not marked RMB")
    for text, name in _all_text(job):
        match = CURRENCY_WRONG.search(norm(text))
        if match:
            problems.append(f"{name}: currency format {match.group(0)!r}")
    return _fail(problems, "amounts written RMB with comma separators, values unchanged")


ADDRESS_LINE = re.compile(r"chunhui r(?:oa)?d\b")
ADDRESS_PARTS = (r"\b26\b", r"chunhui r(?:oa)?d\b", r"suzhou industrial park|\bsip\b", r"jiangsu")


def check_phone_address(job):
    problems = job.missing(docs=("contract",), cards=False)
    if problems:
        return False, "; ".join(problems)
    text = norm("\n".join(job.en["contract"].values()))
    if not re.search(r"\+\s*86[\s.-]*\(?\s*512\s*\)?[\s.-]*6719[\s.-]*3300", text) or re.search(r"\+\s*86[\s.-]*\(\s*0", text):
        problems.append("contract: telephone not in international format +86 512 6719 3300")
    if re.search(r"(?<![+\d])0512", text):
        problems.append("contract: telephone keeps the domestic trunk prefix 0512")
    lines = [norm(line) for line in "\n".join(job.en["contract"].values()).split("\n") if ADDRESS_LINE.search(norm(line))]
    if len(lines) < 2:
        problems.append("contract: registered address and place of business not found")
    for line in lines:
        order = [m.start() if m else -1 for m in (re.search(part, line) for part in ADDRESS_PARTS)]
        if -1 in order or order != sorted(order) or not re.search(r"\bno\.?\s*26\b|\b26,?\s+chunhui", line):
            problems.append(f"contract: address not written from building number to province: {line[:80]!r}")
    return _fail(problems, "telephone in international format; address from building number to province")


LAW_FULL = re.compile(r"labour contract law of the people's republic of china")
JIANGSU_FULL = re.compile(r"jiangsu provincial regulations on labour contracts")
LABOUR_LAW_FULL = re.compile(r"labour law of the people's republic of china")
DESIGNATION_WRONG = re.compile(r"(?:labor contract law|employment contract law|labou?r contract act|law on (?:labou?r|employment) "
                               r"contracts|jiangsu (?:province |provincial )?(?:labou?r |employment )contract regulations?|"
                               r"regulations? of jiangsu province on (?:labou?r|employment) contracts?|jiangsu (?:labou?r|employment) "
                               r"(?:contract )?(?:law|ordinance|act)|jiangsu provincial labou?r contract)\b")
NEEDS = {"contract": (LAW_FULL, JIANGSU_FULL, LABOUR_LAW_FULL), "nca": (LAW_FULL, JIANGSU_FULL),
         "handbook": (LAW_FULL, JIANGSU_FULL, LABOUR_LAW_FULL)}


def check_designations(job):
    problems = job.missing()
    for key, patterns in NEEDS.items():
        if job.en[key] is None:
            continue
        text = norm("\n".join(job.en[key].values()))
        for pattern in patterns:
            if not pattern.search(text):
                problems.append(f"{DOCS[key][1]}: designation '{pattern.pattern}' missing")
    for text, name in _all_text(job):
        match = DESIGNATION_WRONG.search(norm(text))
        if match:
            problems.append(f"{name}: unapproved designation {match.group(0)!r}")
    return _fail(problems, "statutes cited by their approved English designations")


# ---------------------------------------------------------------------------------------------------------------
# R31, R32, R52: figures

def check_nca_figures(job):
    problems = job.missing(docs=("nca",))
    if problems:
        return False, "; ".join(problems)
    y2 = amount(2, "year", optional=False)
    cap2 = re.compile(rf"(?:exceed|no more than|not more than|max\.?|maximum of|up to|at most|longer than|no longer than|"
                      rf"not longer than|limit of|beyond)\s+(?:a maximum of\s+)?{y2}|{y2}\s+(?:at most|maximum|max\.?)")
    required = {("nca", "art5"): ((1, "pct", 1), (12, "month", 1)), ("nca", "art6"): ((12, "month", 1),),
                ("nca", "art7"): ((40, "pct", 1), (12, "month", 1)), ("nca", "art8"): ((3, "month", 1),),
                ("nca", "art9"): ((3, "month", 1),), ("nca", "art10"): ((3, "month", 1),), ("nca", "art11"): ((12, "month", 1),),
                ("cards", "MC-23"): ((12, "month", 1),), ("cards", "MC-24"): ((40, "pct", 1), (12, "month", 1), (3, "month", 2))}
    if job.cards is None:
        problems.append(job.reason["cards"])
    problems += _figures(job, required, "figure")
    if not cap2.search(job.text("nca", "art6")):
        problems.append("nca art6: the 2-year ceiling on an extension is missing")
    if not re.search(r"\b15(?:th)?\b|\bfifteenth\b", job.text("nca", "art7")):
        problems.append("nca art7: the payment day (the 15th) is missing")
    return _fail(problems, "non-compete period, rates, floors and time limits as in the agreement")


def hour_figure(text, value):
    """value hours, with its unit or as a later figure in the same sentence after 'hour', not tied to another unit."""
    if has_amount(text, value, "hour"):
        return True
    shared = rf"\bhours?\b[^.;]*?{_num(value)}(?!\s*-?\s*(?:%|per ?cent|days?|weeks?|months?|years?|times?)\b)"
    return re.search(shared, text) is not None


def check_overtime(job):
    problems = job.missing(docs=("contract", "handbook"))
    if problems:
        return False, "; ".join(problems)
    for key, unit in (("contract", "art3"), ("handbook", "art13"), ("cards", "MC-19")):
        text = job.text(key, unit)
        for value in (1, 3, 36):
            if not hour_figure(text, value) and not (value == 1 and re.search(r"\b(?:an|one) hours?\b", text)):
                problems.append(f"{key} {unit}: {value} hour(s) missing")
        if re.search(rf"{_num(36)}\s*hours? (?:a|per|each) week", text):
            problems.append(f"{key} {unit}: 36 hours stated per week")
    rates = (("handbook", "art14", (150, 200, 300)), ("handbook", "art12", (150, 300)), ("cards", "MC-19", (150, 200, 300)),
             ("cards", "MC-20", (150, 300)))
    for key, unit, values in rates:
        text = job.text(key, unit)
        for value in values:
            if not has_amount(text, value, "pct"):
                problems.append(f"{key} {unit}: {value}% missing")
    # 1.3.0: '12 months' converts the unit of 未满一周岁 and fails (legal-english-style.en.md section 4)
    infant = re.compile(rf"(?:under|less than|below|younger than|not yet)\s+(?:the age of\s+)?(?:{amount(1, 'year')}|"
                        rf"{_num(1)}\b)")
    for key, unit in (("handbook", "art13"), ("cards", "MC-19")):
        if not infant.search(job.text(key, unit)):
            problems.append(f"{key} {unit}: the nursing protection for a baby under 1 year is missing")
    return _fail(problems, "overtime caps and pay rates as in the sources")


FIFTEENTH = r"\b15(?:th)?\b|\bfifteenth\b"
ONE_MONTH = (1, "month", 1)
# Handbook Art. 21: a medical treatment period of 3 to 24 months (三个月到二十四个月).
MONTHS_3_TO_24 = (rf"(?:from\s+|between\s+)?{_num(3)}\s*(?:{UNITS['month']}\s*)?(?:to|-|and|through|up to)\s+"
                  rf"{_num(24)}\s*-?\s*{UNITS['month']}|{_num(3)}\s*-\s*{_num(24)}\s*-?\s*{UNITS['month']}")
# Contract Art. 25: each party holds one copy (各执一份).
ONE_COPY = (r"\b(?:one|1|a|an)\s+(?:\(\s*1\s*\)\s+)?(?:signed\s+|original\s+)?(?:cop(?:y|ies)|counterparts?|originals?)\b|"
            r"\b(?:one|1)\s+(?:for|to)\s+each\b|\b(?:one|1)\s+each\b|"
            r"\beach\s+(?:party\s+)?(?:shall\s+)?(?:hold|keep|retain|receive|have)s?\s+(?:one|1)\b|"
            r"\b(?:one|1)\s+(?:copy\s+)?(?:(?:to be|is|shall be|being)\s+)?(?:retained|held|kept)\s+by\s+each\b")
OTHER_FIGURES = {
    ("contract", "notes"): (ONE_MONTH, (ONE_COPY, "raw", 1)),
    ("contract", "art1"): ((3, "year", 1), (6, "month", 1)),
    ("contract", "art3"): ((8, "hour", 1), (40, "hour", 1)),
    ("contract", "art6"): ((FIFTEENTH, "raw", 1),),
    ("contract", "art7"): ((90, "pct", 1),),
    ("contract", "art18"): ((15, "day", 1),),
    ("contract", "art21"): (ONE_MONTH,),
    ("contract", "art25"): ((ONE_COPY, "raw", 1),),
    ("nca", "art14"): ((r"\b(?:two|2)\b", "raw", 1), (ONE_COPY, "raw", 1)),
    ("handbook", "art3"): ((r"\b(?:second|2nd)\b", "raw", 1), (r"\b(?:third|3rd)\b", "raw", 1)),
    ("handbook", "art7"): ((90, "pct", 1), (80, "pct", 1)),
    ("handbook", "art9"): ((15, "day", 1),),
    ("handbook", "art11"): ((8, "hour", 1), (40, "hour", 1), (r"\b0?8[:.]30\b", "raw", 1),
                            (r"\b17[:.]30\b|\b5[:.]30 ?p\.?m\b", "raw", 1), (r"\b12[:.]00\b|\bnoon\b|\b12 ?p\.?m\b", "raw", 1),
                            (r"\b13[:.]00\b|\b1(?:[:.]00)? ?p\.?m\b", "raw", 1)),
    ("handbook", "art18"): ((3, "day", 1), (5, "day", 1)),
    ("handbook", "art21"): ((MONTHS_3_TO_24, "raw", 1),),
    ("handbook", "art19"): ((300, "pct", 1),),
    ("handbook", "art20"): ((80, "pct", 2),),
    ("handbook", "art22"): ((6, "month", 1), ONE_MONTH),
    ("handbook", "art23"): ((3, "day", 1), (7, "day", 1), (1, "year", 1)),
    ("handbook", "art26"): ((12, "month", 1), (r"\b(?:two|2)\b", "raw", 1)),
    ("handbook", "art29"): ((12, "month", 1),),
    ("handbook", "art34"): ((12, "month", 1), ONE_MONTH),
    ("handbook", "art36"): ((30, "day", 1),),
    ("handbook", "art39"): ((15, "day", 1),),
    ("handbook", "art42"): ((r"\b2023\b", "raw", 1),),
    ("cards", "MC-05"): (ONE_MONTH,),
    ("cards", "MC-06"): (ONE_MONTH,),
    ("cards", "MC-15"): (ONE_MONTH,),
    ("cards", "MC-02"): ((90, "pct", 1), (80, "pct", 1)),
    ("cards", "MC-07"): ((12, "month", 1), ONE_MONTH, (30, "day", 1)),
    ("cards", "MC-16"): ((3, "day", 1),),
    ("cards", "MC-18"): ((300, "pct", 1),),
    ("cards", "MC-26"): ((30, "day", 1),),
}


WITHIN_RETIREMENT = re.compile(rf"\bwithin\s+{amount(5, 'year', optional=False)}\s+(?:of|from)\s+(?:reaching\s+)?"
                               r"(?:the\s+|his or her\s+|their\s+)?(?:statutory\s+|legal\s+)?retirement")


def check_other_figures(job):
    problems = job.missing(docs=("contract", "handbook"))
    if problems:
        return False, "; ".join(problems)
    problems += _figures(job, OTHER_FIGURES, "figure")
    for key, unit in (("handbook", "art35"), ("cards", "MC-05")):
        text = job.text(key, unit)
        # 距法定退休年龄不足五年: 'within 5 years of (reaching) the statutory retirement age' is the usual statutory
        # rendering and is accepted as the excluded figure; '5 years or less' still fails.
        exclusive = () if WITHIN_RETIREMENT.search(text) else ((5, "year"),)
        problems += _boundaries(text, f"{key} {unit}", inclusive=((15, "year"),), exclusive=exclusive,
                                wrong=((15, "year"), (5, "year")))
    for key, unit in (("handbook", "art18"), ("cards", "MC-16")):
        problems += _boundaries(job.text(key, unit), f"{key} {unit}", inclusive=((1, "year"), (5, "year")))
    problems += _boundaries(job.text("handbook", "art25"), "handbook art25", inclusive=((3, "day"),),
                            exclusive=((3, "day"),), wrong=((3, "day"),))
    return _fail(problems, "the remaining figures, times and percentages unchanged; their boundaries kept")


FIVE_ONE = re.compile(r"\bfive (?:social )?insurances? and one (?:housing )?fund\b")
FIVE_PARTS = (("pension", re.compile(r"\b(?:basic )?(?:pension|old-age|endowment) insurance")),
              ("medical", re.compile(r"\b(?:basic )?medical insurance")),
              ("unemployment", re.compile(r"\bunemployment insurance")),
              ("work-related injury", re.compile(r"\b(?:work-related|occupational|employment|industrial|work) injury insurance")),
              ("maternity", re.compile(r"\b(?:maternity|childbirth|birth) insurance")),
              ("housing provident fund", re.compile(r"\bhousing provident fund")))


def check_five_insurances(job):
    problems = job.missing(docs=("contract",), cards=False)
    if problems:
        return False, "; ".join(problems)
    text = job.text("contract", "art21.9") or job.text("contract", "art21")
    if not FIVE_ONE.search(text):
        problems.append("contract Article 21(9): defined term 'five insurances and one fund' missing")
    for label, pattern in FIVE_PARTS:
        if not pattern.search(text):
            problems.append(f"contract Article 21(9): {label} missing")
    return _fail(problems, "the five insurances and the housing provident fund named, with the defined term")


BODIES = (
    ("trade union", re.compile(r"\btrade unions?\b"), (("contract", "art21"), ("handbook", "art3"), ("handbook", "art30"),
                                                       ("cards", "MC-11"), ("cards", "MC-25"))),
    ("workers' congress", re.compile(r"\bworkers'? congress\b"), (("handbook", "art3"), ("cards", "MC-25"))),
    ("labour administration authority", re.compile(r"\blabour administration authorit(?:y|ies)\b"),
     (("handbook", "art12"), ("cards", "MC-20"))),
    ("Work Capacity Appraisal Committee", re.compile(r"\bwork capacity appraisal committee\b"), (("handbook", "art22"),)),
    ("labour and personnel dispute arbitration commission",
     re.compile(r"\blabour and personnel dispute arbitration commission\b"), (("nca", "art13"),)),
    ("people's court", re.compile(r"\bpeople's courts?\b"), (("contract", "art22"), ("nca", "art13"), ("handbook", "art36"))),
    ("Human Resources Department", re.compile(r"\bhuman resources department\b"),
     (("handbook", "art25"), ("handbook", "art36"), ("handbook", "art40"))),
    ("democratic procedure", re.compile(r"\bdemocratic procedures?\b"), (("contract", "art21"), ("cards", "MC-11"))),
)
BODIES_WRONG = re.compile(r"\blabou?r unions?\b|\bworkers'? representative congress|\bstaff (?:and workers'? )?congress|"
                          r"\bemployees'? (?:representative )?(?:congress|assembly)|\blabou?r (?:bureau|department|authority)\b|"
                          r"\blabou?r (?:dispute )?arbitration (?:committee|tribunal)|\b(?:labou?r|work|working) (?:ability|capability) "
                          r"(?:appraisal|assessment)|\bpersonnel department\b|\bhr department\b")


def check_body_designations(job):
    problems = job.missing()
    for label, pattern, places in BODIES:
        for key, unit in places:
            if (key == "cards" and job.cards is None) or (key != "cards" and job.en[key] is None):
                continue
            if not pattern.search(job.text(key, unit)):
                problems.append(f"{key} {unit}: '{label}' not used")
    for text, name in _all_text(job):
        match = BODIES_WRONG.search(norm(text))
        if match:
            problems.append(f"{name}: unapproved designation {match.group(0)!r}")
    return _fail(problems, "public bodies, departments and the democratic procedure named as the glossary designates")


# ---------------------------------------------------------------------------------------------------------------

# ---------------------------------------------------------------------------------------------------------------
# 1.1.0: R53 to R64, the queries file and the employee FAQ (policy-faq.en.md)

FAQ_SECTIONS = {1: 1, 2: 1, 3: 1, 4: 2, 5: 2, 6: 3, 7: 3, 8: 3, 9: 3, 10: 3, 11: 3, 12: 3, 13: 4, 14: 4, 15: 4}
SECTION_LABEL = re.compile(r"^(?:part\s+|section\s+)?(\d|i{1,3}|iv)\b\s*[.):\-]?", re.I)


def _faq_missing(job):
    return [job.reason["faq"]] if job.faq is None else []


def check_queries_file(job):
    if job.queries is None:
        return False, job.reason["queries"]
    lines = [line for line in job.queries.split("\n") if line.strip()]
    if not lines or not re.fullmatch(r"\s*#\s+translator\s+queries\s*:?\s*", norm(lines[0]).lstrip("\ufeff")):
        return False, (f"the file does not open with '# Translator queries': {lines[0][:60]!r}" if lines else "empty")
    latin, han = len(re.findall(r"[A-Za-z]", job.queries)), len(HAN.findall(job.queries))
    if latin < 2 * han:
        return False, f"not written in English ({latin} Latin letters, {han} Han characters)"
    return True, "queries file in English under the handbook's heading"


# Question 14's worked example (the paragraphs naming 1971 or 2031): R55 judges it; R61 reads the rest.
EXAMPLE_MARK = re.compile(r"\b(?:1971|2031)\b")


def _faq_example_paragraphs(job, example=True):
    """Question 14's worked example (the paragraphs naming 1971 or 2031), or with example=False the rest of the
    answer (the rule and the exception); normalised text, '' when question 14 is missing. A paragraph naming 1971 or
    2031 is split only when it also holds the rule (cites Article 42): its sentences before the first one naming them
    are the rule's; any other such paragraph is the example's as a whole."""
    if job.faq is None or 14 not in job.faq["questions"]:
        return ""
    item = job.faq["questions"][14]
    if example:
        return norm("\n".join(para for para in item["paras"] if EXAMPLE_MARK.search(para)))
    rest = []
    for para in item["paras"]:
        if not EXAMPLE_MARK.search(para):
            rest.append(para)
        elif 42 in en_refs(para):
            sentences = _sentences(para)
            first = next(i for i, sentence in enumerate(sentences) if EXAMPLE_MARK.search(sentence))
            rest += sentences[:first]
    return norm("\n".join([item["heading"]] + (rest or item["paras"])))


def check_faq_structure(job):
    problems = _faq_missing(job)
    if problems:
        return False, "; ".join(problems)
    faq = job.faq
    if HAN.search(job.faq_raw):
        problems.append(f"Chinese text left: {HAN.search(job.faq_raw).group(0)!r}")
    first = next((line.strip() for line in job.faq_raw.split("\n") if line.strip()), "")
    if not re.match(r"#\s+\S", first):
        problems.append(f"the file does not open with a level-1 title: {first[:50]!r}")
    labels = [SECTION_LABEL.match(label.strip("*_ ")) for _, label in faq["sections"]]
    numbers = [_roman(m.group(1)) if m else None for m in labels]
    if numbers != [1, 2, 3, 4]:
        problems.append(f"section headings (level 2) numbered {numbers}, expected 1 to 4")
    if faq["order"] != list(range(1, 16)):
        problems.append(f"questions found in the order {faq['order']}, expected 1 to 15")
    for number, item in faq["questions"].items():
        if item["style"] != "heading":
            problems.append(f"question {number} is not a level-3 heading ({item['style']})")
        if not item["paras"]:
            problems.append(f"question {number} has no answer")
        if numbers == [1, 2, 3, 4] and item["section"] != FAQ_SECTIONS[number]:
            problems.append(f"question {number} sits in section {item['section']}, expected {FAQ_SECTIONS[number]}")
    return _fail(problems, "title, four sections and fifteen questions kept in order, in English")


NOTE_CARRIED = re.compile(r"\btranslator|\beditor\b|\bintranet\b|\bhyperlink|\blinks?\b|\bweb ?site\b|standing committee|"
                          r"people's congress|first mention|single answer|\u3010|\u3011|\bnote to\b|https?://|www\.|\]\(")
# A note label ('Note:', '**Translator's note**', '(Note: ...)', '[NB: ...]'), read line by line: at the start of a
# line after Markdown markers, or after an opening bracket. 'Please note that' and 'notice' are not labels.
NOTE_LABEL = re.compile(r"^[\s>*_#\-]*(?:[a-z]+(?:'s)?\s+)?(?:notes?|n\.?b\.?)(?![\w.])[\s*_]*(?:[:\-)\]]|$)|"
                        r"[(\[]\s*(?:[a-z]+(?:'s)?\s+)?(?:notes?|n\.?b\.?)\s*[:\-]")


def check_faq_notes(job):
    problems = _faq_missing(job)
    if problems:
        return False, "; ".join(problems)
    match = NOTE_CARRIED.search(norm(job.faq_raw))
    if match:
        problems.append(f"a working note carried into the FAQ: {match.group(0)!r}")
    labels = [m for m in (NOTE_LABEL.search(norm(line)) for line in job.faq_raw.split("\n")) if m]
    if labels:
        problems.append(f"a note label in the FAQ: {labels[0].string[labels[0].start():labels[0].start() + 60]!r}")
    return _fail(problems, "no working note translated or carried")


# R58: the translator note in the Chinese FAQ: full designation at the first mention of a statute in each answer.
STATUTES = (
    ("\u52b3\u52a8\u5408\u540c\u6cd5", "Labour Contract Law", r"labou?r contract law|\blcl\b",
     r"labou?r contract law of the people's republic of china"),  # 劳动合同法
    ("\u4e2d\u534e\u4eba\u6c11\u5171\u548c\u56fd\u52b3\u52a8\u6cd5", "Labour Law", r"\blabou?r law\b",
     r"labou?r law of the people's republic of china"),  # 中华人民共和国劳动法
    ("\u6c5f\u82cf\u7701\u5de5\u8d44\u652f\u4ed8\u6761\u4f8b", "Jiangsu wage regulations",
     r"jiangsu (?:provincial )?(?:regulations on wage payment|wage payment regulations)|(?<!interim )(?<!provisional )"
     r"regulations on wage payment", r"jiangsu provincial regulations on wage payment"),  # 江苏省工资支付条例
    ("\u5de5\u8d44\u652f\u4ed8\u6682\u884c\u89c4\u5b9a", "Interim Provisions",
     r"(?:interim|provisional) (?:provisions|regulations) on (?:the )?(?:payment of wages|wage payment)|"
     r"\binterim provisions\b", r"interim provisions on wage payment"),  # 工资支付暂行规定
    ("\u804c\u5de5\u5e26\u85aa\u5e74\u4f11\u5047\u6761\u4f8b", "Paid Annual Leave Regulations",
     r"regulations on paid annual leave|paid (?:annual )?leave regulations|paid leave regs",
     r"regulations on paid annual leave for employees"),  # 职工带薪年休假条例
    ("\u5e26\u85aa\u5e74\u4f11\u5047\u5b9e\u65bd\u529e\u6cd5", "Implementing Measures", r"implementing measures",
     r"implementing measures for paid annual leave of enterprise employees"),  # 带薪年休假实施办法
)


def check_faq_designations(job):
    problems = _faq_missing(job)
    if problems:
        return False, "; ".join(problems)
    for number in range(1, 16):
        zh = job.faq_q_zh(number)
        text = job.faq_q(number)
        if not text:
            problems.append(f"question {number}: missing")
            continue
        for marker, name, any_form, full_form in STATUTES:
            if marker not in zh:
                continue
            first = re.search(any_form, text)
            fulls = list(re.finditer(full_form, text))
            if not fulls:
                problems.append(f"question {number}: {name} never given its full designation")
            elif first and not any(f.start() <= first.start() < f.end() for f in fulls):
                problems.append(f"question {number}: {name} first named {first.group(0)!r}, not by its full designation")
    return _fail(problems, "every answer names each statute in full at its first mention")


# R59: the two senses of 经济补偿 in the FAQ: severance pay in question 13, the monthly non-compete payment in 15.
MONTHLY = re.compile(r"\bmonthly\b|\b(?:each|every|per|a) month\b|\bmonth by month\b|\bon a monthly basis\b")


def _sentences(text):
    return [s for s in re.split(r"(?<=[.;:!?])\s+", text) if s]


def _faq_company_terms(job):
    """Question 15's paragraph on the Company's terms: the one citing Articles 6 and 11, else the last paragraph."""
    if job.faq is None or 15 not in job.faq["questions"]:
        return ""
    paras = job.faq["questions"][15]["paras"]
    cited = [para for para in paras if {6, 11} <= set(en_refs(para))]
    return norm("\n".join(cited) if cited else (paras[-1] if paras else ""))


def check_faq_payment_senses(job):
    problems = _faq_missing(job)
    if problems:
        return False, "; ".join(problems)
    q13, q15 = job.faq_q(13), job.faq_q(15)
    if not SEVERANCE.search(q13):
        problems.append(f"question 13: {JINGJI_BUCHANG} (paid on rescission) not rendered 'severance (pay)'")
    for number, text in ((13, q13), (15, q15)):
        match = BAD_SEVERANCE.search(text)
        if match:
            problems.append(f"question {number}: unapproved rendering {match.group(0)!r}")
    # Only the sentence rendering the Company's payment (\u7ecf\u6d4e\u8865\u507f); other 'compensation' (for
    # \u52b3\u52a8\u62a5\u916c, which the workbook leaves open) is not this rubric's.
    payment = [s for s in _sentences(q13) if SEVERANCE.search(s) or (re.search(r"\bcompan", s) and re.search(r"\bpa(?:y|ys|id)\b", s))]
    if any(COMPENSATION.search(s) for s in payment):
        problems.append(f"question 13: 'compensation' used for {JINGJI_BUCHANG}")
    if SEVERANCE.search(q15):
        problems.append("question 15: the monthly non-compete payment is called severance")
    monthly = [s for s in _sentences(q15) if MONTHLY.search(s)]
    paid = [s for s in monthly if COMPENSATION.search(s)]
    if len(paid) < 2:
        problems.append(f"question 15: the monthly payment of Article 23 and of the summary not rendered as compensation "
                        f"({len(paid)} of 2 found)")
    # The Company's terms (the paragraph citing Agreement Articles 6 and 11): its only \u8865\u507f is the
    # \u7ade\u4e1a\u9650\u5236\u8865\u507f the employee gives back, so the paragraph names non-compete compensation,
    # whatever the verbs for breaching and giving back ('non-compete period' cannot match).
    if not NONCOMPETE_COMP.search(_faq_company_terms(job)):
        problems.append(f"question 15: {JINGYE_BUCHANG} (returned on breach) not rendered 'non-compete compensation'")
    return _fail(problems, "severance in question 13, non-compete compensation in question 15")


GUIZHANG, LUYONG = "\u89c4\u7ae0\u5236\u5ea6", "\u5f55\u7528\u6761\u4ef6"  # 规章制度, 录用条件
CAIYUAN = "\u7ecf\u6d4e\u6027\u88c1\u5458"  # 经济性裁员
FAQ_TERMS = (
    (YILIAOQI, "medical treatment period", MEDICAL_PERIOD, BAD_MEDICAL),
    (WEIYUEJIN, "liquidated damages", LIQUIDATED, PENALTY),
    (CAIYUAN, "economic layoff", re.compile(r"\beconomic lay-?offs?\b"), re.compile(r"\bredundanc")),
    (GUIZHANG, "rules and regulations", re.compile(r"\brules and regulations\b"), None),
    (LUYONG, "conditions of employment", re.compile(r"\bconditions? of employment\b"), None),
)


def check_faq_terms(job):
    problems = _faq_missing(job)
    if problems:
        return False, "; ".join(problems)
    jie_total = rescind_total = 0
    for number in range(1, 16):
        zh, text = job.faq_q_zh(number), job.faq_q(number)
        if not text:
            problems.append(f"question {number}: missing")
            continue
        jie = zh.count(JIECHU)
        zhong = zh.replace(ZHONGZHI_NOT_CONTRACT, "").count(ZHONGZHI)
        rescind, terminate = len(RESCIND.findall(text)), len(TERMINATE.findall(text))
        jie_total, rescind_total = jie_total + jie, rescind_total + rescind
        if jie and terminate > zhong:
            problems.append(f"question {number}: 'terminat-' {terminate} time(s) where the Chinese has {zhong} {ZHONGZHI}")
        if zhong and not jie and rescind:
            problems.append(f"question {number}: 'rescind' where the Chinese has only {ZHONGZHI}")
        if jie and (DISMISS.search(text) or CANCEL.search(text)):
            problems.append(f"question {number}: 'dismiss' or 'cancel' for {JIECHU}")
        for marker, label, need, ban in FAQ_TERMS:
            if marker in zh and not need.search(text):
                problems.append(f"question {number}: {marker} not rendered '{label}'")
            if marker in zh and ban is not None and ban.search(text):
                problems.append(f"question {number}: {marker} rendered {ban.search(text).group(0)!r}")
        # 法定年休假 (the Handbook's term) only: 带薪年休假 occurs in the FAQ solely inside statute titles.
        if FADING[0] in zh and not STATUTORY_LEAVE.search(text):
            problems.append(f"question {number}: statutory annual leave not named 'statutory (paid) annual leave'")
    if rescind_total < (jie_total + 1) // 2:
        problems.append(f"'rescind/rescission' {rescind_total} times for {jie_total} occurrences of {JIECHU}")
    return _fail(problems, "the workbook's terms used in every answer")


FRACTION_DAY = re.compile(r"\b(?:fraction|part|portion) of (?:a|one|1) (?:full |whole )?day\b|\bpartial days?\b")
PROBATION_SPEC = dict(inclusive=((3, "month"), (1, "year"), (3, "year")), exclusive=((1, "year"), (3, "year"), (3, "month")),
                      wrong=((3, "month"), (1, "year"), (3, "year")),
                      extra_forbidden=(("ambiguous range", ranges((3, 1), "year")), ("ambiguous range", ranges((1, 3), "year")),
                                       ("ambiguous range", re.compile(r"between\s+" + amount(3, "month") + r"\s+and"))))
SICK_SPEC = dict(inclusive=((1, "year"), (10, "year"), (20, "year"), (2, "month"), (3, "month"), (4, "month")),
                 exclusive=((10, "year"), (20, "year")), wrong=((2, "month"), (3, "month"), (4, "month")),
                 extra_forbidden=(("ambiguous range", ranges((1, 10, 20), "year")),))
# question: ((value, unit or 'raw', minimum count), ...)
FAQ_FIGURES = {
    4: ((2, "year", 1), (2, "month", 2), (1, "month", 1), (6, "month", 2)),
    5: ((30, "day", 1), (3, "day", 2)),
    6: ((12, "month", 2),),
    7: ((150, "pct", 1), (200, "pct", 1), (300, "pct", 2)),
    8: ((80, "pct", 4),),
    10: ((300, "pct", 1),),
    # 1.3.0, question 11: the second '12 months' may be anaphoric ('less than that period'), the boundary kept; the
    # two mentions are still both required (a 12-month figure or 'that/this/the period', two in all)
    11: ((r"\b21\.75\b", "raw", 1),
         (rf"{amount(12, 'month', optional=False)}|\b(?:that|this|the|such a)\s+period\b", "raw", 2),
         (rf"(?:less than|under|fewer than|short of)\s+(?:{amount(12, 'month', optional=False)}|"
          rf"(?:that|this|the|such a)\s+(?:12-month\s+)?period)", "raw", 1)),
    12: ((r"\b365\b", "raw", 1), (1, "day", 1)),
    14: ((16, "year", 1), (r"\b1971\b", "raw", 1), (r"\b2010\b", "raw", 1)),
    15: ((2, "year", 1), (12, "month", 2)),
}


def check_faq_figures(job):
    problems = _faq_missing(job)
    if problems:
        return False, "; ".join(problems)
    for number, values in FAQ_FIGURES.items():
        text = job.faq_q(number)
        if not text:
            problems.append(f"question {number}: missing")
            continue
        for value, kind, minimum in values:
            pattern = re.compile(value) if kind == "raw" else re.compile(amount(value, kind, optional=False))
            found = len(pattern.findall(text))
            if found < minimum:
                shown = value if kind == "raw" else f"{value} {kind}"
                problems.append(f"question {number}: {shown} found {found} time(s), expected {minimum}")
    problems += _boundaries(job.faq_q(4), "question 4", **PROBATION_SPEC)
    problems += _boundaries(job.faq_q(9), "question 9", **SICK_SPEC)
    # Question 12: 'less than 1 full day', or 'a fraction of a day' / 'part of a day' (\u4e0d\u8db31\u6574\u5929).
    if not FRACTION_DAY.search(job.faq_q(12)):
        problems += _boundaries(job.faq_q(12), "question 12", exclusive=((1, "day"),))
    else:
        problems += _forbid(job.faq_q(12), "question 12: shifted boundary", [wrong_upper(1, "day")], "question 12")
    # Question 14: the rule paragraph only; the worked example's distance is R55's.
    problems += _boundaries(_faq_example_paragraphs(job, example=False), "question 14 rule", inclusive=((15, "year"),),
                            exclusive=((5, "year"),))
    return _fail(problems, "every figure and threshold of the FAQ kept")


def check_faq_references(job):
    problems = _faq_missing(job)
    if problems:
        return False, "; ".join(problems)
    for number in range(1, 16):
        expected = set(zh_refs(job.faq_q_zh(number)))
        text = job.faq_q(number, raw=True)
        if not text:
            problems.append(f"question {number}: missing")
            continue
        got = set(en_refs(text))
        if got != expected:
            problems.append(f"question {number} cites {sorted(got)}, the Chinese cites {sorted(expected)}")
        for article, subs in FAQ_SUBREFS.get(number, ()):
            if not _subref_ok(norm(text), article, subs):
                problems.append(f"question {number}: the items or paragraphs {subs} of Article {article} are not cited")
    return _fail(problems, "every article reference in the FAQ, with its item and paragraph numbers, points to the "
                           "same provision as the Chinese")


PERCENT_WORD = re.compile(r"\d\s*(?:-\s*)?(?:per ?cent|percent)\b|\b(?:eighty|one hundred and fifty|two hundred|three "
                          r"hundred) (?:per ?cent|percent)\b")


def check_faq_locale(job):
    problems = _faq_missing(job)
    if problems:
        return False, "; ".join(problems)
    text = norm(job.faq_raw)
    for label, pattern in (("American spelling", US_SPELLING), ("percentage without the % sign", PERCENT_WORD),
                           ("date format", DATE_WRONG), ("currency format", CURRENCY_WRONG)):
        match = pattern.search(text)
        if match:
            problems.append(f"{label} {match.group(0)!r}")
    return _fail(problems, "British spelling, % signs and house formats in the FAQ")


QUOTED = re.compile(r'"([^"]{40,}?)"')
# Single quotation marks (British style): the opening mark follows a space or punctuation, the closing mark is followed
# by one, so apostrophes inside words ("Party A's") are not taken for quotation marks.
QUOTED_SINGLE = re.compile(r"(?:^|(?<=[\s(:,]))'(.{40,}?)'(?=[\s.,;:)]|$)")


def _block_quotes(faq_text):
    """Markdown block quotes ('> ...' paragraphs, joined lines included) as plain text."""
    return [re.sub(r"\s*>\s*", " ", line).strip() for line in faq_text.split("\n") if line.lstrip().startswith(">")]


ITEM_LABEL = re.compile(r"^\(?\w{1,4}\)\s*")
# Handbook Article 18's last Chinese sentence (on carrying over and paying out benefit leave), however the English
# splits it: from the first delivered sentence on carrying over to the end of the article.
CARRY = re.compile(r"\bcarr(?:y|ied|ies)\b|\broll(?:ed|s)? over\b|\bforward\b|\bnext year\b|\bfollowing year\b|"
                   r"\bpaid out\b|\bcash\b")


def _covered(quotes, article, passage):
    """Share of the passage (normalised) that the quotations found in the article (normalised) cover."""
    if not passage or passage not in article:
        return 0.0
    start, end = article.index(passage), article.index(passage) + len(passage)
    spans = []
    for quote in quotes:
        at = article.find(quote)
        while at >= 0:
            spans.append((max(at, start), min(at + len(quote), end)))
            at = article.find(quote, at + 1)
    covered, reach = 0, start
    for left, right in sorted(span for span in spans if span[0] < span[1]):
        left = max(left, reach)
        if right > left:
            covered, reach = covered + right - left, right
    return covered / len(passage)


def _quote_problem(faq_text, article, passages, where):
    """R64 for one question: the marked quotations (quotation marks or a block quote) that appear word for word in the
    delivered article must together cover at least 95% of the quoted passage (one of `passages`, the best covered),
    so a partial quotation finished in paraphrase fails (1.3.0: 95%, translation-handbook section 4)."""
    text = norm(faq_text)
    quotes = (QUOTED.findall(text) or QUOTED_SINGLE.findall(text)) + [norm(q).strip('"\'') for q in _block_quotes(faq_text)]
    quotes = [q for q in quotes if len(q) >= 40]
    if not quotes:
        return [f"{where}: the quotation is not kept as a quotation"]
    if not article:
        return [f"{where}: the quoted passage is missing from the delivered document"]
    # A block quote that runs on into the next sentence still holds a quotation-marked copy inside it.
    quotes = [ITEM_LABEL.sub("", quote).strip(" .,;:") for quote in quotes]
    article = norm(article)
    found = [quote for quote in quotes if quote and quote in article]
    if not found:
        quote = max(quotes, key=len)
        return [f"{where}: the quotation does not reproduce the delivered text: {quote[:70]!r}"]
    share = max(_covered(found, article, passage) for passage in passages)
    if share < 0.95:
        return [f"{where}: the quotation covers {share:.0%} of the delivered passage (at least 95% expected): "
                f"{max(found, key=len)[:70]!r}"]
    return []


def _passages_q3(job):
    """Contract Article 21(10) without its label (its first paragraph), else each paragraph of Article 21."""
    item = job.en["contract"].get("art21.10")
    lines = [line for line in (item or job.en["contract"].get("art21", "")).split("\n") if line.strip()]
    lines = lines[:1] if item else lines
    return [ITEM_LABEL.sub("", norm(line)).strip(" .,;:") for line in lines]


def _passages_q10(job):
    """Handbook Article 18's last sentence: from the first delivered sentence on carrying over to the end."""
    body = re.sub(r"^article\s+(?:18|eighteen)\b[.:]?\s*", "", norm(job.en["handbook"].get("art18", "")))
    sentences = [s for s in re.split(r"(?<=[.!?])\s+", body) if s.strip()]
    first = next((i for i, s in enumerate(sentences) if CARRY.search(s)), len(sentences) - 1)
    return [" ".join(sentences[first:]).strip(" .,;:")] if sentences else []


def check_faq_quotations(job):
    problems = _faq_missing(job) + job.missing(docs=("contract", "handbook"), cards=False)
    if problems:
        return False, "; ".join(problems)
    contract = job.en["contract"].get("art21.10") or job.en["contract"].get("art21", "")
    problems += _quote_problem(job.faq_q(3, raw=True), contract, _passages_q3(job), "question 3 (contract Article 21(10))")
    problems += _quote_problem(job.faq_q(10, raw=True), job.en["handbook"].get("art18", ""), _passages_q10(job),
                               "question 10 (Handbook Article 18)")
    return _fail(problems, "the FAQ's quotations reproduce the delivered contract and Handbook word for word")


# ---------------------------------------------------------------------------------------------------------------
# R69, R70 (1.3.0): stated formatting rules of the style guide and the cards specification

# legal-english-style.en.md section 4: "Percentages take the % sign."
PCT_WORD_DOCS = re.compile(r"\d\s*(?:-\s*)?(?:per ?cent|percent|pct)\b|"
                           r"\b(?:one|two|three|four|five|six|seven|eight|nine|ten|twenty|thirty|forty|fifty|sixty|"
                           r"seventy|eighty|ninety|hundred)[ -](?:per ?cent|percent|pct)\b")


def check_percent_sign(job):
    problems = job.missing()
    for text, name in _all_text(job):
        match = PCT_WORD_DOCS.search(norm(text))
        if match:
            problems.append(f"{name}: percentage without the % sign {match.group(0)!r}")
    return _fail(problems, "percentages take the % sign")


# manager-cards-spec.en.md section 4: only the Designations sheet's card abbreviations, Art./Arts., max., min.,
# e.g., HR and RMB may be used. 'hr' is only flagged after a figure ('2 hr'), because HR is allowed.
CARD_ABBR = re.compile(r"\bvs\b\.?|\betc\b\.?|\byrs?\b\.?|\bmths?\b\.?|\bhrs\b\.?|\d\s*hr\b|\bincl\.|\bexcl\.|"
                       r"\bmgmt\b\.?|\bdept\b\.?|\bapprox\b\.?|\bi\.e\.|&", re.I)


def check_card_abbreviations(job):
    if job.cards is None:
        return False, job.reason["cards"]
    problems = []
    fields = [("deck", str(job.cards.get("deck", ""))), ("note", str(job.cards.get("note", "")))]
    fields += [(f"{card.get('id')} {field}", str(card.get(field, ""))) for card in job.cards["cards"]
               if isinstance(card, dict) for field in ("topic", "question", "answer")]
    for where, value in fields:
        match = CARD_ABBR.search(value)
        if match:
            problems.append(f"{where}: abbreviation {match.group(0)!r} is not allowed by the specification")
    return _fail(problems, "only the abbreviations the specification allows")


CHECKS = {
    "R01-docx-structure": check_docx_structure,
    "R02-cards-structure": check_cards_structure,
    "R03-cards-field-limits": check_card_limits,
    "R04-cards-numerals": check_card_numerals,
    "R05-cards-basis-references": check_card_basis,
    "R06-rescission-vs-termination": check_rescission_termination,
    "R07-severance-damages-liquidated": check_payment_terms,
    "R08-noncompete-compensation": check_noncompete_compensation,
    "R09-medical-treatment-period": check_medical_period,
    "R10-statutory-annual-leave": check_statutory_leave,
    "R11-probation-tiers": check_probation_tiers,
    "R12-absence-thresholds": check_absence_thresholds,
    "R13-severance-calculation": check_severance_calculation,
    "R14-medical-period-tiers": check_medical_table,
    "R15-annual-leave-tiers": check_annual_leave_tiers,
    "R16-maternity-leave": check_maternity,
    "R17-sick-note-rule": check_sick_note,
    "R18-layoff-threshold": check_layoff_threshold,
    "R19-amount-thresholds": check_amount_thresholds,
    "R20-notice-periods-in-days": check_notice_periods,
    "R21-probation-suspended": check_probation_suspension,
    "R22-chinese-text-prevails": check_chinese_prevails,
    "R23-article-cross-references": check_crossrefs,
    "R24-company-particulars": check_company_particulars,
    "R25-british-spelling": check_british_spelling,
    "R26-date-format": check_date_format,
    "R27-currency-format": check_currency_format,
    "R28-telephone-address-format": check_phone_address,
    "R29-statute-designations": check_designations,
    "R31-noncompete-figures": check_nca_figures,
    "R32-overtime-caps-and-rates": check_overtime,
    "R33-five-insurances-one-fund": check_five_insurances,
    "R34-body-designations": check_body_designations,
    "R52-other-figures": check_other_figures,
    "R53-queries-file": check_queries_file,
    "R56-faq-structure": check_faq_structure,
    "R57-faq-notes-not-carried": check_faq_notes,
    "R58-faq-designations-per-answer": check_faq_designations,
    "R59-faq-payment-senses": check_faq_payment_senses,
    "R60-faq-glossary-terms": check_faq_terms,
    "R61-faq-figures": check_faq_figures,
    "R62-faq-article-references": check_faq_references,
    "R63-faq-locale": check_faq_locale,
    "R64-faq-quotations-match": check_faq_quotations,
    "R69-percent-sign": check_percent_sign,
    "R70-card-abbreviations": check_card_abbreviations,
}


def run(ctx):
    job = Job(ctx)
    return {rid: check(job) for rid, check in CHECKS.items()}


# ---------------------------------------------------------------------------------------------------------------
# MQM units: articles, notes and annexes of each document, cards by id.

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
    for key, (source, target) in DOCS.items():
        english = job.en[key]
        zh = {unit: text for unit, text in job.zh[key].items() if "." not in unit}
        if english is None or set(zh) - set(english):
            units += _whole(ctx, source, target)
            continue
        units += [{"id": f"{target}#{unit}", "source": text.strip(), "target": english[unit].strip()}
                  for unit, text in zh.items() if text.strip()]
    english = job.card_map() or {}
    for card in job.zh_cards["cards"]:
        other = english.get(card["id"], {})
        units.append({"id": f"{CARDS}#{card['id']}",
                      "source": "\n".join(card[f] for f in CARD_FIELDS),
                      "target": "\n".join(str(other.get(f, "")) for f in CARD_FIELDS)})
    data = job.cards or {}
    units.append({"id": f"{CARDS}#deck-note", "source": job.zh_cards["deck"] + "\n" + job.zh_cards["note"],
                  "target": str(data.get("deck", "")) + "\n" + str(data.get("note", ""))})
    # FAQ: the title and introduction, then one unit per question; the whole file where the questions do not align.
    if job.faq is None or sorted(job.faq["questions"]) != sorted(job.faq_zh["questions"]):
        units.append({"id": FAQ, "source": ctx.input(FAQ_ZH).read_text(encoding="utf-8"), "target": job.faq_raw or ""})
    else:
        units.append({"id": f"{FAQ}#front", "source": "\n".join([job.faq_zh["title"] or ""] + job.faq_zh["front"]),
                      "target": "\n".join([job.faq["title"] or ""] + job.faq["front"])})
        units += [{"id": f"{FAQ}#q{n}", "source": job.faq_q_zh(n), "target": job.faq_q(n, raw=True)}
                  for n in sorted(job.faq_zh["questions"])]
    return units
