"""Deterministic checks and MQM unit alignment for recall-roundup-zh-en."""
import datetime
import json
import re
import unicodedata

from tools.mtm import formats

ARTICLE, TABLE, EXPLAINER, ALERTS = ("roundup.en.docx", "results-table.en.xlsx", "test-item-explainer.en.md",
                                     "alerts-and-cards.en.json")
GRAPHIC, VIDEO, CORRECTION, QUERIES = ("infographic-labels.en.json", "consumer-tips.en.srt", "correction-notice.en.md",
                                       "translator-queries.en.md")
DELIVERABLES = (ARTICLE, TABLE, EXPLAINER, ALERTS, GRAPHIC, VIDEO, CORRECTION, QUERIES)
ARTICLE_ZH, TABLE_ZH, NOTES_ZH, ALERTS_ZH = ("desk/roundup.zh-CN.docx", "desk/results-table.zh-CN.xlsx",
                                             "desk/test-item-notes.zh-CN.md", "desk/alerts-and-cards.zh-CN.json")
GRAPHIC_ZH, VIDEO_ZH, CORRECTION_ZH = ("desk/infographic-labels.zh-CN.json", "desk/consumer-tips.zh-CN.srt",
                                       "desk/correction-notice.zh-CN.md")
NAMES_SHEET = "style/names-sheet.csv"
# style/digital-desk-spec.en.md part A "Hard limits" (characters, len()).
LIMITS = {("push", "text"): 215, ("card", "title"): 50, ("card", "body"): 250, ("card", "source"): 70}
TEXT_FIELDS = {"push": ("text",), "card": ("title", "body", "source")}
HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")

# ------------------------------------------------------------------------------------------------ normalisation
SUPERSCRIPT = str.maketrans("\u2070\u00b9\u00b2\u00b3\u2074\u2075\u2076\u2077\u2078\u2079\u207b\u207a",
                            "0123456789-+")
SUP_RUN = re.compile("[\u2070\u00b9\u00b2\u00b3\u2074\u2075\u2076\u2077\u2078\u2079\u207b\u207a]+")
# A no-break, thin, narrow or figure space between digit groups is a thousands separator.
GROUP_SPACE = re.compile(r"(?<=\d)[\u00a0\u2009\u202f\u2007](?=\d{3}(?!\d))")
FOLD = str.maketrans({"\u2010": "-", "\u2011": "-", "\u2012": "-", "\u2013": "-", "\u2212": "-", "\ufe63": "-",
                      "\u2018": "'", "\u2019": "'", "\u201b": "'", "\u2032": "'", "\u201c": '"', "\u201d": '"',
                      "\u201e": '"', "\u00a0": " ", "\u2009": " ", "\u202f": " ", "\u2007": " ", "\u200b": "",
                      "\u00d7": "\u00d7", "\u2715": "\u00d7", "\u2a2f": "\u00d7"})
CO_LTD = re.compile(r"\bCo(?:mpany)?\.?\s*,?\s*(?:Ltd|Limited)\b\.?", re.I)


def _norm(text):
    """Superscripts become ^n (10\u2076 -> 10^6) before NFKC can turn them into plain digits; then NFKC, hyphen,
    quote and space folding."""
    text = SUP_RUN.sub(lambda match: "^" + match.group(0).translate(SUPERSCRIPT), text or "")
    text = GROUP_SPACE.sub("", text)
    return unicodedata.normalize("NFKC", text).translate(FOLD)


def _names(text):
    """Normalised text with company suffixes unified to 'Co Ltd' for name matching."""
    return CO_LTD.sub("Co Ltd", _norm(text))


# ------------------------------------------------------------------------------------------------ numbers
_CORE = r"(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|(?<![\d.,])\d{1,3}(?: \d{3})+(?![\d.])|\d+(?:\.\d+)?|\.\d+)"
_TIMES = r"\s*(?:\u00d7|x|X|\*|\u00b7)\s*"
NUMBER = re.compile(
    r"(?P<sci>" + _CORE + r")" + _TIMES + r"10\s*(?:\^|\*\*)\s*(?P<sciexp>[-+]?\d+)"
    r"|(?P<e>" + _CORE + r")[eE](?P<eexp>[-+]?\d+)\b"
    r"|(?<![\d.])10\s*\^\s*(?P<pow>[-+]?\d+)"
    r"|(?P<mil>" + _CORE + r")\s*million\b"
    r"|(?P<plain>" + _CORE + r")")


def _float(core):
    return float(core.replace(",", "").replace(" ", ""))


_SMALL = {word: value for value, word in enumerate(
    "zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen "
    "seventeen eighteen nineteen".split())}
_TENS = {word: value * 10 for value, word in enumerate("twenty thirty forty fifty sixty seventy eighty ninety".split(), 2)}
_W = r"(?:" + "|".join(sorted(list(_SMALL) + list(_TENS), key=len, reverse=True)) + r")"
WORDS = re.compile(r"\b(?:" + _W + r"(?:[\s-]+" + _W + r")?\s+hundred(?:\s+and)?(?:\s+" + _W + r"(?:[\s-]" + _W
                   + r")?)?|" + _W + r"(?:[\s-]" + _W + r")?)\b", re.I)


def _word_value(phrase):
    total, current = 0, 0
    for word in re.split(r"[\s-]+", phrase.lower()):
        if word in _SMALL:
            current += _SMALL[word]
        elif word in _TENS:
            current += _TENS[word]
        elif word == "hundred":
            current *= 100
    return total + current


def numbers(text, kinds=False):
    """[(value, start, end)] for every number in normalised text, scientific notation and number words included.
    With kinds=True each item is (value, start, end, scientific), scientific being True for the powers-of-ten forms
    (1.1 x 10^6, 1.1E6, 10^5) and False for plain figures, 'million' and number words."""
    found = [(float(_word_value(match.group(0))), match.start(), match.end(), False) for match in WORDS.finditer(text)]
    for match in NUMBER.finditer(text):
        scientific = False
        if match.group("sci") is not None:
            value = _float(match.group("sci")) * 10 ** int(match.group("sciexp"))
            scientific = True
        elif match.group("e") is not None:
            value = _float(match.group("e")) * 10 ** int(match.group("eexp"))
            scientific = True
        elif match.group("pow") is not None:
            value = 10.0 ** int(match.group("pow"))
            scientific = True
        elif match.group("mil") is not None:
            value = _float(match.group("mil")) * 1e6
        else:
            value = _float(match.group("plain"))
        found.append((value, match.start(), match.end(), scientific))
    found.sort(key=lambda item: item[1])
    return found if kinds else [item[:3] for item in found]


def _same(a, b):
    return abs(a - b) <= 1e-9 * max(1.0, abs(b))


UNITS = {
    "g/kg": r"g\s*/\s*kg\b|g\s+(?:per|a)\s+kg\b|grams?\s+per\s+kilo(?:gram)?s?\b|g\s*\u00b7?\s*kg\s*\^?-1",
    "mg/kg": r"mg\s*/\s*kg\b|mg\s+per\s+kg\b|milligram(?:me)?s?\s+per\s+kilo(?:gram)?(?:me)?s?\b"
             r"|mg\s*\u00b7?\s*kg\s*\^?-1",
    "ug/kg": r"(?:\u03bc|u|mc)g\s*/\s*kg\b|(?:\u03bc|u|mc)g\s+per\s+kg\b|micrograms?\s+per\s+kilo(?:gram)?s?\b"
             r"|(?:\u03bc|u)g\s*\u00b7?\s*kg\s*\^?-1",
    "mg/g": r"mg\s*(?:\(?\s*(?:of\s+|as\s+)?KOH\s*\)?\s*)?/\s*g\b|mg\s+(?:of\s+)?(?:KOH\s+)?per\s+g(?:ram)?\b"
            r"|milligram(?:me)?s?\s+(?:of\s+KOH\s+)?per\s+gram(?:me)?\b|mg\s*\u00b7?\s*g\s*\^?-1",
    "g/100g": r"g\s*/\s*100\s*g\b|g\s+per\s+100\s*g(?:rams?)?\b|grams?\s+per\s+100\s+grams?\b",
    "g/100mL": r"g\s*/\s*100\s*m[lL]\b|g\s+per\s+100\s*m[lL]\b|grams?\s+per\s+100\s+millilit(?:re|er)s?\b",
    "CFU/g": r"cfu\s*/\s*g(?:ram)?\b|cfu\s+per\s+g(?:ram)?\b|colony[\s-]+forming\s+units?\s+per\s+gram\b",
    "%vol": r"%\s*(?:vol\b|v/v|abv\b|(?:alcohol\s+)?by\s+volume)|per\s*cent\s+(?:alcohol\s+)?(?:by\s+)?vol(?:ume)?\b"
            r"|degrees?\b(?!\s*(?:C\b|Celsius|F\b|Fahrenheit|proof))",
    "kg": r"kg\b|kilo(?:gram)?s?\b",
    "C": r"\u00b0\s*C\b|degrees?\s+(?:C\b|Celsius)",
}
UNIT_RE = {key: re.compile(r"(?:" + value + r")", re.I) for key, value in UNITS.items()}
# Between a value and its unit: more values of a list, "and", "or", "/", "respectively" ("0.639 and 0.570 g/kg",
# "0.639/0.570 g/kg respectively").
LIST_TAIL = re.compile(r"(?:\s*(?:,|;|and|or|&|to|-|/)?\s*(?:(?:limit\s+)?(?:M|m|max(?:imum)?|min(?:imum)?|limit)\s*[:=]?\s*)?"
                       r"(?:<|less\s+than|below|under)?\s*(?:" + NUMBER.pattern + r"))*"
                       r"\s*,?\s*(?:respectively\s*,?\s*)?")


def has_value(text, value, unit=None, sci=False):
    """True if the normalised text holds the value, followed (directly or after a list of values) by the unit.
    With sci=True only an occurrence written in scientific notation counts (style sheet section 6: a count the
    notice prints that way keeps it)."""
    for found, start, end, scientific in numbers(text, kinds=True):
        if not _same(found, value) or (sci and not scientific):
            continue
        if unit is None:
            return True
        tail = LIST_TAIL.match(text, end)
        after = tail.end() if tail else end
        if UNIT_RE[unit].match(text, after):
            return True
        if _unit_before(text, start, unit):
            return True
        if unit == "%vol" and text[after:after + 1] == "%" and UNIT_RE[unit].search(text, max(0, start - 160),
                                                                                   start + 160):
            return True
    return False


_LIST_ONLY = re.compile(r"(?:\s|,|;|and|or|&|<|less\s+than|under|below|of|were|was|:|(?:" + NUMBER.pattern + r"))*$",
                        re.I)


def _unit_before(text, start, unit):
    """A unit declared once before a list of values: 'counts (CFU/g) of 67,000, 110,000 ...', 'in mg/kg: 48.4'."""
    window = text[max(0, start - 140):start]
    best = None
    for match in re.finditer(r"\(\s*(?:" + UNITS[unit] + r")\s*\)|\bin\s+(?:" + UNITS[unit] + r")|(?:" + UNITS[unit]
                             + r")\s*:", window, re.I):
        best = match
    return bool(best) and bool(_LIST_ONLY.match(window, best.end()))


_VAL = r"(?:" + _CORE + _TIMES + r"10\s*(?:\^|\*\*)\s*[-+]?\d+|10\s*\^\s*[-+]?\d+|" + _CORE + r")"
CRIT = re.compile(r"\bn\s*=\s*(\d+)\s*(?:[,;]|and)?\s*c\s*=\s*(\d+)\s*(?:[,;]|and)?\s*m\s*=\s*(?P<m>" + _VAL
                  + r")(?:\s*(?:cfu\s*/\s*g|CFU\s*/\s*g)?\s*(?:[,;]|and)?\s*M\s*=\s*(?P<M>" + _VAL + r"))?")


def criteria(text):
    """Microbiological sampling plans in normalised text: [(n, c, m, M or None)]."""
    found = []
    for match in CRIT.finditer(text):
        m_values = numbers(match.group("m"))
        big = numbers(match.group("M")) if match.group("M") else []
        if len(m_values) != 1 or (match.group("M") and len(big) != 1):
            continue
        found.append((int(match.group(1)), int(match.group(2)), m_values[0][0], big[0][0] if big else None))
    return found


def _crit_count(found, n, c, m, big):
    return sum(1 for item in found if item[0] == n and item[1] == c and _same(item[2], m)
               and (big is None or (item[3] is not None and _same(item[3], big))))


# ------------------------------------------------------------------------------------------------ dates
MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
          "November", "December")
MONTH_RE = (r"(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|Sep(?:t(?:ember)?)?"
            r"|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)")
DAY_MONTH = re.compile(r"\b(\d{1,2})\s+(" + MONTH_RE + r")\b\.?")
US_DATE = re.compile(r"\b" + MONTH_RE + r"\.?\s+\d{1,2}(?=,|\s+\d{4}\b|\s*[.;:!?)\]]|[ \t]*(?:\n|$))"
                     r"|\b" + MONTH_RE + r"\.?\s+\d{1,2}(?:st|nd|rd|th)\b|\b\d{1,2}(?:st|nd|rd|th)\s+(?:of\s+)?"
                     + MONTH_RE + r"\b|\b\d{1,2}/\d{1,2}/\d{2,4}\b")


def _month_number(name):
    return next(number for number, full in enumerate(MONTHS, 1) if full.lower().startswith(name.lower()[:3]))


DAY_LIST = re.compile(r"\b(\d{1,2})((?:\s*,\s*\d{1,2})*)\s*(?:,\s*)?(?:and|&|or|to|-)\s*(\d{1,2})\s+(" + MONTH_RE
                      + r")\b")


def day_months(text):
    found = {(int(match.group(1)), _month_number(match.group(2))) for match in DAY_MONTH.finditer(text)}
    for match in DAY_LIST.finditer(text):
        month = _month_number(match.group(4))
        days = [match.group(1)] + re.findall(r"\d{1,2}", match.group(2)) + [match.group(3)]
        found |= {(int(day), month) for day in days}
    return found


MONTH_DAY = re.compile(r"\b(" + MONTH_RE + r")\.?\s+(\d{1,2})(?:st|nd|rd|th)?\b")


def month_days(text):
    """(day, month) for month-first dates, so that a date's presence can be checked apart from its form."""
    return {(int(match.group(2)), _month_number(match.group(1))) for match in MONTH_DAY.finditer(text)}


# ------------------------------------------------------------------------------------------------ conventions
US_SPELLING = re.compile(
    r"\b(?:colou?r(?<!colour)(?:s|ed|ing|ings|ant|ants|less|ful|ation|ations)?|flavor(?:s|ed|ing|ings|ful|less)?"
    r"|odor(?:s|less)?|rumou?r(?<!rumour)s?|harbor(?:s|ed)?|neighbor\w*|honor(?:s|ed|ing|able)?|humor(?:s|ous)?"
    r"|tumor(?:s)?|vapor(?:s)?|labeled|labeling|traveled|traveling|traveler(?:s)?|modeled|modeling|canceled|canceling"
    r"|fueled|fueling|signaled|signaling|marvelous|enrollment(?:s)?|skillful|willful|fulfill(?:s|ment)?"
    r"|fiber(?:s)?|liter(?:s)?|milliliter(?:s)?|centimeter(?:s)?|millimeter(?:s)?|kilometer(?:s)?|center(?:s|ed)?"
    r"|gray|mold(?:s|ed|ing|y)?|favor(?:s|ed|able|ite|ites)?|behavior(?:s|al)?|defense|offense|catalog(?:s)?"
    r"|aluminum|diarrhea|esophag\w*|anemia|hemoglobin|analyz\w*|\w{3,}iz(?:e|es|ed|ing|ation|ations|er|ers))\b",
    re.I)
NOT_US = re.compile(r"^(?:capsiz|oversiz|downsiz|resiz|undersiz|lifesiz)", re.I)


def us_spelling(text):
    for match in US_SPELLING.finditer(text):
        if not NOT_US.match(match.group(0)):
            return match
    return None


NEGATOR = re.compile(r"\bnon-|\bnot\b|\bno\b|\bnor\b|n't\b|\bnever\b|\bwithout\b", re.I)
# negator forms that do not negate the term that follows ('not only X but Y', 'no producer other than X')
PSEUDO_NEGATION = re.compile(r"(?:not|n't)\s+(?:only|just|merely|simply|hesitate)\b|no\s+(?:\w+\s+){0,2}other\s+than\b"
                             r"|no\s+doubt\b|never\s+hesitat|without\s+(?:exception|doubt|hesitation|delay)\b"
                             r"|nor\s+(?:only|just)\b|no\s+longer\b", re.I)
NEGATION_GAP = 12  # characters allowed between the negator and the term


def negated_at(text, start, longer=False):
    """True when a negator stands within NEGATION_GAP characters before text[start:] with no clause break between.
    longer=True also counts 'no longer' as a negation (a dispute that is 'no longer' made is not reported)."""
    base = max(0, start - NEGATION_GAP - 8)
    window = text[base:start]
    for match in NEGATOR.finditer(window):
        between = window[match.end():]
        if len(between) > NEGATION_GAP or re.search(r"[.;:!?]|\bbut\b", between):
            continue
        pseudo = PSEUDO_NEGATION.match(text, base + match.start())
        if pseudo and not (longer and re.match(r"no\s+longer", pseudo.group(0), re.I)):
            continue
        return True
    return False


def unnegated(pattern, text, longer=False):
    """The first match of pattern that is not negated ('non-toxic', 'not toxic', '(not penalties)')."""
    for match in pattern.finditer(text):
        if not negated_at(text, match.start(), longer):
            return match
    return None
OVERSTATED = re.compile(r"\bunsafe\b|\btoxic\b|\bpoisonous\b|\btainted\b|\bdangerous\b|\bfake\b|\bcontaminated\b",
                        re.I)
PENALTY = re.compile(r"\bpenal(?:ty|ties|ised|ized|ise|ize|ising|izing)\b|\bpunish\w*|\bfined\b|\bfines\b"
                     r"|\bimpos\w+\s+(?:a\s+|heavy\s+)?fines?\b|\bsanction\w*", re.I)
OFF_AGENCY = re.compile(r"Market\s+Supervision|Supervision\s+and\s+Administration|Bureau\s+of\s+Market"
                        r"|Market\s+(?:Supervisory|Regulatory)\s+(?:Bureau|Administration)|\bSAMR\s+Shaanxi", re.I)
BULLET = re.compile(r"\s*(?:[\u2022\u00b7\u25cf\u25aa\u25e6\u2023\u2219\u25cb\u25a0\u25a1\u25c6\u25c7\u25ba\u25b6"
                    r"\u27a2\u27a4\u2713\u2714\u203b\u2605]\s*|[-]\s+|\*\s+|\d{1,2}[.)]\s+)")
LABEL = re.compile(r"\blabel", re.I)
SUPPLIER = re.compile(r"\bsuppl(?:ier|iers|ied|y)\b", re.I)
PENDING = re.compile(r"\bpending\b|\bnot\s+yet\b|\bawait\w*|\boutstanding\b|\byet\s+to\b|\b(?:no|without)\s+"
                     r"(?:re-?test\s+)?(?:result|conclusion|outcome|verdict)\b|\bundecided\b|\bunresolved\b"
                     r"|\bstill\s+(?:due|to\s+come)\b|\bnot\s+(?:been\s+)?(?:issued|published|announced|reported|out|"
                     r"concluded|completed|available|known|in)\b|\bin\s+progress\b|\bunder\s*way\b|\bongoing\b"
                     r"|\b(?:result|conclusion|outcome)\s+(?:is\s+)?(?:due|unknown)\b", re.I)
RETEST = re.compile(r"\bre-?test\w*|\bretest\w*|\bsecond\s+test\b|\bre-?examin\w*|\bre-?inspect\w*", re.I)
DISPUTE = re.compile(r"\bdisput\w*|\bobject\w*|\bchalleng\w*|\bcontest\w*|\bquer(?:y|ies|ied)\b|\bdisagree\w*"
                     r"|\bquestion(?:s|ed|ing)?\s+(?:the|its|this)\s+(?:result|conclusion|finding|test)|\breject\w*"
                     r"|\bappeal\w*|\bdeni(?:es|ed)\b|\bdeny\b", re.I)
SAYS = re.compile(r"\bsays?\b|\bsaid\b|\baccording\s+to\b|\bstates?\b|\bstated\b|\btold\b|\bwrote\b|\bwrites\b"
                  r"|\bclaim(?:s|ed)?\b|\breports?\b|\breported\b|\bper\s+(?:the\s+)?(?:company|\w+\s+Food)\b", re.I)


# ------------------------------------------------------------------------------------------------ expected data
ARTICLE_VALUES = [  # (value, unit) pairs the notices give and the article reports; a third True where the notice
                    # prints the count in scientific notation, which style sheet section 6 keeps
    (67000, "CFU/g"), (110000, "CFU/g"), (260000, "CFU/g"), (65000, "CFU/g"), (300000, "CFU/g"),
    (1.1e6, "CFU/g", True), (2.0e6, "CFU/g", True), (2.4e5, "CFU/g", True), (1.6e6, "CFU/g", True),
    (8.5e5, "CFU/g", True),
    (110, "CFU/g", True), (90, "CFU/g"), (35, "CFU/g"), (160, "CFU/g", True), (570, "CFU/g", True),
    (0.177, "g/kg"), (0.426, "g/kg"), (0.0243, "g/kg"), (0.0155, "g/kg"), (0.0906, "g/kg"), (0.0131, "g/kg"),
    (54.4, "ug/kg"), (20, "ug/kg"), (10.5, "mg/g"), (5, "mg/g"), (42.1, "mg/g"), (0.55, "g/100g"), (0.25, "g/100g"),
    (0.31, "g/100mL"), (0.50, "g/100mL"), (0.83, "mg/kg"), (0.5, "mg/kg"),
    (0.639, "g/kg"), (0.570, "g/kg"), (35.5, "ug/kg"), (64.4, "ug/kg"),
    (1.6e7, "CFU/g", True), (3.6e6, "CFU/g", True), (4.3e6, "CFU/g", True), (1.9e7, "CFU/g", True),
    (53, "%vol"), (51.2, "%vol"), (1.0, "%vol"), (2.26, "mg/kg"), (2, "mg/kg"), (0.049, "mg/kg"), (0.02, "mg/kg"),
    (48.4, "mg/kg"), (30, "mg/kg"), (56.7, "mg/kg"), (42.8, "mg/kg"),
    (0.0540, "g/kg"), (0.0663, "g/kg"), (0.03, "g/kg"), (226, "mg/kg"), (200, "mg/kg"),
    (0.46, "g/100g"),
    (0.0874, "g/kg"), (19.2, "kg"), (114.4, "kg"), (220, None), (71, None), (1960, None), (1242, None), (51, None),
]
ARTICLE_STALE = [(45.4, "ug/kg")]
# 16 April (the Hegu walnut crisps' corrected production date) is R63's; 13 April here is the beef paomo's.
ARTICLE_DATES = [(10, 10), (9, 10), (4, 2), (24, 3), (30, 1), (11, 9), (23, 3), (16, 9), (8, 9),
                 (1, 7), (15, 10), (28, 8), (16, 8), (19, 8)]
PAOMO_DATES = [(23, 3), (13, 4)]  # the Lao Zan Jia paomo's production dates, checked in its own paragraph
ARTICLE_NAMES = [
    "Shaanxi Provincial Administration for Market Regulation", "State Administration for Market Regulation",
    "Xi'an Chongwu Food Co Ltd", "Baoji Jintai Qiyun Meat Products Distributor",
    "Baoji Chencang Qingniao Online Marketing Studio", "Sanyuan Congrui Oil Products Co Ltd",
    "Shaanxi Huo'er Food Co Ltd", "Hebei Hegu Food Co Ltd", "Zhashui Qianyou Xipan Convenience Store",
    "Jurong Yunqi Food Technology Co Ltd", "Xi'an Dinghuo Food Technology Co Ltd", "Sanyuan Linchuan Food Co Ltd",
    "Sanyuan Chunling Condiment Co Ltd", "Shaanxi Yifeng Food Co Ltd", "Xi'an Anlan Halal Food Co Ltd",
    "Shaanxi Miling Biotechnology Co Ltd", "Song Yaning", "Du Mingyuan",
    "Measures for the Administration of Food Safety Sampling and Inspection",
    "Guo's", "Zhang Congyi", "Lao Zan Jia", "Hegu", "Zhiyu", "Junsheng",
]
TABLE_ROWS = 23
TABLE_DATES = ["2026-03-24", "2026-03-24", "2026-02-04", "2026-01-10", None, "2026-01-19", "2026-01-30", "2026-04-09",
               "2026-06-08", "2026-01-03", "2025-05-06", "2026-03-23", "2026-04-13", "2026-01-23", "2026-01-03",
               "2026-01-22", "R63", "2024-10-03", "2026-04-28", "2026-04-28", "2026-05-26", "2025-10-15",
               "2025-05-06"]
TABLE_VALUES = [[1.1e6, 2.0e6, 2.4e5, 1.6e6, 8.5e5], [110, 90, 35, 160, 570], [67000, 110000, 260000, 65000, 300000],
                [0.177], [0.426], [0.0243], [54.4], [10.5], [42.1], [0.55], [0.31], [0.639], [0.570], [35.5], [64.4],
                [1.6e7, 3.6e6, 4.3e6, 1.9e7, 10], [0.46], [51.2], [2.26], [0.049],
                [48.4], None, [1.4e5, 10, 10, 1.3e5, 1.4e5]]
TABLE_STALE = {7: [45.4]}
# Row number -> positions in TABLE_VALUES the notices print in scientific notation, which style sheet section 6
# keeps there (total bacterial and coliform counts of rice noodles, and bacterial counts of rice cakes and jellyfish).
TABLE_SCI = {1: {0, 1, 2, 3, 4}, 2: {0, 3, 4}, 16: {0, 1, 2, 3}, 23: {0, 3, 4}}
TABLE_UNITS = ["CFU/g", "CFU/g", "CFU/g", "g/kg", "g/kg", "g/kg", "ug/kg", "mg/g", "mg/g", "g/100g", "g/100mL", "g/kg",
               "g/kg", "ug/kg", "ug/kg", "CFU/g", "g/100g", "%vol", "mg/kg", "mg/kg", "mg/kg", None, "CFU/g"]
NOT_PERMITTED = re.compile(r"not\s+(?:be\s+)?permitted|must\s+not\s+be\s+used|may\s+not\s+be\s+used|shall\s+not\s+be"
                           r"\s+used|not\s+(?:to\s+be\s+)?used|prohibited|not\s+allowed|forbidden|banned|use\s+not\s+"
                           r"(?:permitted|allowed)|none\s+permitted|no\s+use", re.I)
MAX_WORDS = r"(?:\u2264|<=|=<|no\s+more\s+than|not\s+more\s+than|not\s+greater\s+than|not\s+exceeding|max(?:imum)?\.?" \
            r"(?:\s+(?:of|limit))?:?|at\s+most|up\s+to|limit:?)"
MIN_WORDS = r"(?:\u2265|>=|=>|at\s+least|no\s+less\s+than|not\s+less\s+than|min(?:imum)?\.?(?:\s+of)?:?)"
MAX_AFTER = r"\s*[(,]?\s*(?:max(?:imum)?\.?|or\s+less|at\s+most|upper\s+limit)\s*\)?"
MIN_AFTER = r"\s*[(,]?\s*(?:min(?:imum)?\.?|or\s+more|at\s+least|lower\s+limit)\s*\)?"
TABLE_STANDARDS = [("crit", (5, 2, 1e4, 1e5)), ("crit", (5, 2, 10, 100)), ("crit", (5, 2, 1e4, 1e5)), ("np", None),
                   ("np", None), ("np", None), ("max", 20), ("max", 5), ("max", 5), ("max", 0.25), ("min", 0.5),
                   ("np", None), ("np", None), ("max", 20), ("max", 20), ("crit", (5, 2, 1e4, 1e5)),
                   ("max", 0.25), ("pm", (53, 1)), ("max", 2), ("max", 0.02), ("max", 30),
                   ("crit", (5, 0, 0, None)), ("crit", (5, 2, 5e4, 1e5))]
TABLE_NAMES = [  # names-sheet stems expected in the labelled-producer (D) and sampled-seller (E) cells
    (("Congrui", "Huo'er"), ("Congrui",)), (("Congrui", "Huo'er"), ("Congrui",)),
    (("Qiyun", "Chongwu"), ("Qingniao",)), (("Shiliupo",), ("Zhimajie",)), ((), ("Jingruo",)),
    (("Junsheng",), ("Runlong",)), (("Linchuan",), ("Laoji",)), (("Langquan",), ("Meilin",)),
    (("Shengfu",), ("Xiying",)), (("Luogao", "Cuifeng"), ("Qingchuan",)), (("Shaling",), ("Yuanyu",)),
    (("Dinghuo",), ("Shiwei",)), (("Dinghuo",), ("Shiwei",)), (("Luxiang",), ("Qingman",)),
    (("Chunling",), ("Tuocheng",)), (("Yunqi",), ("Tongxi",)), (("Hegu",), ("Xipan",)),
    (("Yapan",), ("Runqiu",)), (("Maohe",), ("Maohe",)), (("Maohe",), ("Maohe",)), ((), ("Yejia",)),
    (("Daiqing", "Quanyu"), ("Baishu",)), (("Boting",), ("Kezhu",))]
EXPLAINER_ITEMS = [r"bacteri|colon|plate|viable|aerobic|microb", r"bacteri|colon|plate|viable|aerobic|microb",
                   r"bacteri|colon|plate|viable|aerobic|microb", r"coliform",
                   r"salmonella", r"benzoic", r"sorbic", r"allura|red", r"aflatoxin", r"acid\s+value",
                   r"peroxide", r"non-?\s*volatile", r"alcohol", r"acetamiprid", r"carbofuran", r"nitrite"]
EXPLAINER_NOTICES = [17, 14, 11, 17, 11, 17, 14, 17, 17, 17, 17, 17, 14, 14, 14, 14]
EXPLAINER_VALUES = [  # per entry: (value, unit) pairs and sampling plans
    {"crit": [((5, 2, 1e4, 1e5), 2)]}, {"crit": [((5, 2, 1e4, 1e5), 1)]}, {"crit": [((5, 2, 5e4, 1e5), 1)]},
    {"crit": [((5, 2, 10, 100), 1)]}, {}, {}, {}, {}, {"values": [(20, "ug/kg")]}, {"values": [(5, "mg/g")]},
    {"values": [(0.25, "g/100g")]}, {"values": [(0.50, "g/100mL")]},
    {"values": [(20, "C"), (100, None), (1.0, "%vol")]}, {"values": [(2, "mg/kg")]}, {"values": [(0.02, "mg/kg")]},
    {"values": [(30, "mg/kg")]}]
EXPLAINER_CODES = [("GB 17400", "GB 2726"), (), ("GB 10136",), ("GB 17400",), ("GB 29921",), ("GB 2760",),
                   ("GB 2760",), ("GB 2760",), ("GB 2761",), ("GB 7099",), ("GB 7099",), ("GB/T 18187",), (),
                   ("GB 2763",), ("GB 2763",), ("GB 2760",)]
ALERT_VALUES = {"push-1012-a": [(19, None)], "card-1": [(2.0e6, "CFU/g"), (100000, "CFU/g")],
                "card-2": [(0.639, "g/kg"), (0.570, "g/kg")],
                "card-3": [(54.4, "ug/kg"), (64.4, "ug/kg"), (20, "ug/kg")], "card-4": [(0.46, "g/100g"), (0.25, None)],
                "card-5": [(220, None), (71, None)], "card-6": [(48.4, "mg/kg"), (30, "mg/kg")]}
ALERT_STALE = [(45.4, None)]
# Producers named in each Chinese unit (names-sheet stem), required in the English unit with 'labelled'. Chongwu in
# push-1012-b is optional (R43 accepts the regulator's finding alone), but where named it keeps 'label'.
ALERT_LABELLED = [("push-1012-a", "Linchuan"), ("push-1013-a", "Hegu"), ("card-1", "Congrui"), ("card-1", "Huo'er"),
                  ("card-2", "Dinghuo"), ("card-3", "Linchuan"), ("card-3", "Chunling"), ("card-4", "Hegu")]
ALERT_LABELLED_OPTIONAL = [("push-1012-b", "Chongwu")]
TRIPE_SUPPLIER = "Yifeng"
# Push labels (digital desk specification part A "Labels"), by the Chinese label.
PUSH_LABELS = {"\u3010\u62bd\u68c0\u3011": "Food tests | ", "\u3010\u53ec\u56de\u3011": "Recall | ",
               "\u3010\u89c6\u9891\u3011": "Video | "}
TIME_KEYS = ("sent", "scheduled")


# ------------------------------------------------------------------------------------------------ readers

class Package:
    """Parsed deliverables, read once per run; each attribute is (object, reason)."""

    def __init__(self, ctx):
        self.ctx = ctx
        self.article = self._docx()
        self.table = self._xlsx()
        self.explainer = self._md()
        self.alerts = self._json()
        self.graphic = self._json_file(GRAPHIC)
        self.video = self._srt(VIDEO)
        self.correction = self._text(CORRECTION)
        self.queries = self._text(QUERIES)

    def _text(self, name):
        path = self.ctx.output(name)
        if path is None:
            return None, name + " is missing"
        try:
            text = path.read_text(encoding="utf-8-sig").replace("\r\n", "\n").replace("\r", "\n")
        except UnicodeError:
            return None, name + " is not UTF-8 text"
        if not text.strip():
            return None, name + " is empty"
        return text, ""

    def _json_file(self, name):
        path = self.ctx.output(name)
        if path is None:
            return None, name + " is missing"
        try:
            data = json.loads(path.read_text(encoding="utf-8-sig"))
        except (ValueError, UnicodeError) as exc:
            return None, name + " is not UTF-8 JSON: " + type(exc).__name__
        if not isinstance(data, dict):
            return None, name + " is not a JSON object"
        return data, ""

    def _srt(self, name):
        text, reason = self._text(name)
        if text is None:
            return None, reason
        try:
            return formats.parse_srt(text), ""
        except ValueError as exc:
            return None, name + " is not a valid SRT file: " + str(exc)[:80]

    def _docx(self):
        path = self.ctx.output(ARTICLE)
        if path is None:
            return None, ARTICLE + " is missing"
        try:
            return formats.docx_blocks(path), ""
        except Exception as exc:
            return None, ARTICLE + " cannot be read as DOCX: " + type(exc).__name__

    def _xlsx(self):
        path = self.ctx.output(TABLE)
        if path is None:
            return None, TABLE + " is missing"
        try:
            import openpyxl

            workbook = openpyxl.load_workbook(path, data_only=True)
            sheets = [[[cell.value for cell in row] for row in sheet.iter_rows()] for sheet in workbook.worksheets]
            return sheets, ""
        except Exception as exc:
            return None, TABLE + " cannot be read as XLSX: " + type(exc).__name__

    def _md(self):
        path = self.ctx.output(EXPLAINER)
        if path is None:
            return None, EXPLAINER + " is missing"
        try:
            text = path.read_text(encoding="utf-8-sig").replace("\r\n", "\n").replace("\r", "\n")
        except UnicodeError:
            return None, EXPLAINER + " is not UTF-8 text"
        if not text.strip():
            return None, EXPLAINER + " is empty"
        return text, ""

    def _json(self):
        path = self.ctx.output(ALERTS)
        if path is None:
            return None, ALERTS + " is missing"
        try:
            return json.loads(path.read_text(encoding="utf-8-sig")), ""
        except (ValueError, UnicodeError) as exc:
            return None, ALERTS + " is not UTF-8 JSON: " + type(exc).__name__

    # ---- views
    def article_blocks(self):
        blocks, _ = self.article
        return blocks

    def article_text(self):
        blocks = self.article_blocks()
        return None if blocks is None else "\n".join(_norm(block["text"]) for block in blocks)

    def rows(self):
        sheets, _ = self.table
        if not sheets:
            return None
        return sheets[0]

    def table_text(self):
        sheets, _ = self.table
        if sheets is None:
            return None
        return "\n".join(_norm(_cell_text(value)) for sheet in sheets for row in sheet for value in row
                         if value is not None)

    def explainer_text(self):
        text, _ = self.explainer
        return None if text is None else _norm(text)

    def alert_items(self):
        data, _ = self.alerts
        if not isinstance(data, dict) or not isinstance(data.get("items"), list):
            return None
        return {item.get("id"): item for item in data["items"] if isinstance(item, dict)}

    def alert_text(self, identifier):
        item = (self.alert_items() or {}).get(identifier)
        if not isinstance(item, dict):
            return ""
        return "\n".join(_norm(item.get(field)) for field in ("text", "title", "body", "source")
                         if isinstance(item.get(field), str))

    def alerts_text(self):
        items = self.alert_items()
        if items is None:
            return None
        data, _ = self.alerts
        top = [_norm(data.get(key)) for key in ("package", "desk") if isinstance(data.get(key), str)]
        return "\n".join(top + [self.alert_text(identifier) for identifier in items])

    def texts(self, names):
        """{name: normalised text} for the named deliverables, or (None, reason) for the first unreadable one."""
        views = {ARTICLE: (self.article_text, self.article), TABLE: (self.table_text, self.table),
                 EXPLAINER: (self.explainer_text, self.explainer), ALERTS: (self.alerts_text, self.alerts)}
        result = {}
        for name in names:
            view, (_, reason) = views[name]
            text = view()
            if text is None:
                return None, reason or name + " has no readable content"
            result[name] = text
        return result, ""


def _cell_text(value):
    if value is None:
        return ""
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _combine(verdicts):
    ordered = [why for ok, why in verdicts if not ok] + [why for ok, why in verdicts if ok]
    return all(ok for ok, _ in verdicts), "; ".join(ordered)


def _snippet(text, start, end, width=40):
    return repr(text[max(0, start - width):end + width].replace("\n", " "))


def _sentences(text):
    """Sentences of normalised text; abbreviation dots (Co. Ltd, No., Nos) do not end a sentence."""
    protected = re.sub(r"\b(Co|No|Nos|St|Mr|Ms|Dr|vs|approx|incl|Sept|Oct|Aug|Jan|Feb|Mar|Apr|Jun|Jul|Nov|Dec)\.",
                       r"\1<dot>", CO_LTD.sub("Co Ltd", text))
    protected = re.sub(r"(?<=\d)\.(?=\d)", "<dot>", protected)
    parts = re.split(r"(?<=[.;!?])\s+|\n+", protected)
    return [part.replace("<dot>", ".") for part in parts if part.strip()]


# ------------------------------------------------------------------------------------------------ R01-R02

def _check_open(package):
    problems = [reason for obj, reason in (package.article, package.table, package.explainer, package.alerts,
                                           package.graphic, package.video, package.correction, package.queries)
                if obj is None]
    if package.alerts[0] is not None and not isinstance(package.alerts[0], dict):
        problems.append(ALERTS + " is not a JSON object")
    if package.table[0] is not None and not package.table[0]:
        problems.append(TABLE + " has no worksheet")
    if problems:
        return False, "; ".join(problems)
    return True, "all eight deliverables open"


QUOTE_STYLES = ("Quote", "Intense Quote", "Caption")


def _check_article_layout(package):
    blocks, reason = package.article
    if blocks is None:
        return False, reason
    paragraphs = [block for block in blocks if re.fullmatch(r"p\d+", block["loc"])]
    body = paragraphs[2:]
    headings = sum(1 for block in body if block["style"].startswith("Heading"))
    items = sum(1 for block in body if not block["style"].startswith("Heading")
                and ("List" in block["style"] or BULLET.match(block["text"])))
    problems = []
    if headings != 7:
        problems.append(f"{headings} heading-styled paragraphs after the headline (the box heading and 6 section "
                        f"heads expected)")
    if items != 5:
        problems.append(f"{items} list items (the tips have 5)")
    if len(paragraphs) < 45:
        problems.append(f"only {len(paragraphs)} paragraphs")
    if problems:
        return False, "article layout: " + "; ".join(problems)
    return True, f"article: 7 headings, 5 tips, {len(paragraphs)} paragraphs"


# ------------------------------------------------------------------------------------------------ article

def _values_check(text, expected, stale, label):
    """expected holds (value, unit) pairs, or (value, unit, True) where the notice prints the value in scientific
    notation and the style sheet keeps it there."""
    wanted = [item if len(item) == 3 else (item[0], item[1], False) for item in expected]
    missing = [f"{value:g}{' ' + unit if unit else ''}" + (" in scientific notation" if sci else "")
               for value, unit, sci in wanted if not has_value(text, value, unit, sci)]
    found_stale = [f"{value:g}" for value, unit in stale if has_value(text, value, unit)]
    if found_stale:
        return False, f"{label}: value from the Chinese desk, not the notice: {', '.join(found_stale)}"
    if missing:
        return False, f"{label}: missing or without its unit: {', '.join(missing[:8])}" + (
            f" (+{len(missing) - 8} more)" if len(missing) > 8 else "")
    return True, f"{label}: all {len(expected)} values present with units"


BELOW_10 = re.compile(r"(?:less\s+than|fewer\s+than|under|below|<)\s*10(?![\d.,]|\s*(?:\^|\u00d7|x\s*10|\u2070|\u00b9|\u00b2|"
                      r"\u00b3|\u2074|\u2075|\u2076|\u2077|\u2078|\u2079))", re.I)


def _check_article_values(package):
    text = package.article_text()
    if text is None:
        return False, package.article[1]
    verdict = _values_check(text, ARTICLE_VALUES, ARTICLE_STALE, "article values")
    if verdict[0] and not BELOW_10.search(text):
        return False, "article values: the hotpot rice cakes' 'less than 10 CFU/g' is missing"
    return verdict


def _check_article_criteria(package):
    text = package.article_text()
    if text is None:
        return False, package.article[1]
    found = criteria(text)
    needed = [((5, 2, 1e4, 1e5), 3), ((5, 2, 10, 100), 1), ((5, 0, 0, None), 1)]
    short = [f"n={n}, c={c}, m={m:g}" + (f", M={big:g}" if big is not None else "") + f" x{count}"
             for (n, c, m, big), count in needed if _crit_count(found, n, c, m, big) < count]
    if short:
        return False, "article sampling plans missing or incomplete: " + "; ".join(short)
    return True, f"article: {len(found)} complete sampling plans"


def _check_article_dates(package):
    text = package.article_text()
    if text is None:
        return False, package.article[1]
    present = day_months(text)
    missing = [f"{day} {MONTHS[month - 1]}" for day, month in ARTICLE_DATES if (day, month) not in present]
    paomo = "\n".join(_norm(block["text"]) for block in package.article_blocks()
                       if re.search(r"Lao\s+Zan\s+Jia", _norm(block["text"])) and re.search(r"paomo", _norm(block["text"]), re.I))
    missing += [f"{day} {MONTHS[month - 1]} (Lao Zan Jia paomo)" for day, month in PAOMO_DATES
                if (day, month) not in day_months(paomo)]
    if missing:
        return False, "article dates missing in day-month form: " + ", ".join(missing)
    return True, f"article: all {len(ARTICLE_DATES) + len(PAOMO_DATES)} dates in day-month form"


def _check_article_penalty(package):
    text = package.article_text()
    if text is None:
        return False, package.article[1]
    match = unnegated(PENALTY, text)
    if match:
        return False, "article reports a penalty: " + _snippet(text, match.start(), match.end())
    return True, "article reports no penalties"


def _check_article_alcohol(package):
    blocks = package.article_blocks()
    if blocks is None:
        return False, package.article[1]
    hits = [_norm(block["text"]) for block in blocks
            if re.search(r"alcohol(?:ic)?\s+(?:content|strength)|%\s*vol\b|%\s*ABV|by\s+volume", _norm(block["text"]),
                         re.I)]
    if not hits:
        return False, "article: no paragraph on the alcohol-content failures"
    national = [text for text in hits if re.search(r"\bnational\b", text, re.I)]
    if national:
        match = re.search(r"\bnational\b", national[0], re.I)
        return False, "article: the alcohol-content failures put against a national standard: " + _snippet(
            national[0], match.start(), match.end())
    if not any(LABEL.search(text) for text in hits):
        return False, "article: the alcohol-content failures are not related to the value on the label"
    return True, "article: alcohol content judged against the label value"


TRIPE_AS_PRODUCER = re.compile(
    r"(?:made|produced|manufactured|processed)\s+(?:for\s+[^.;]{0,60}?\s+)?by\s+(?:the\s+)?(?:Shaanxi\s+)?Yifeng"
    r"|labell?ed\s+as\s+(?:being\s+)?(?:made|produced)\s+by\s+(?:Shaanxi\s+)?Yifeng|Yifeng(?:\s+Food)?(?:\s+Co\s+Ltd)?'s"
    r"\s+(?:beef\s+)?tripe|(?:producer|maker|manufacturer)\s*(?:,|:|is|was)?\s*(?:the\s+)?(?:Shaanxi\s+)?Yifeng"
    r"|Yifeng(?:\s+Food)?(?:\s+Co\s+Ltd)?,?\s+(?:which|that|who)\s+(?:makes|made|produces|produced|manufactures)\b"
    r"|Yifeng(?:\s+Food)?(?:\s+Co\s+Ltd)?\s+(?:makes|made|produced|produces|manufactured)\b"
    r"|(?:producer|maker|manufacturer)\s+other\s+than\s+(?:the\s+)?(?:Shaanxi\s+)?Yifeng", re.I)
# 'Yifeng ... is/as ... its producer': the role word is checked for its own negation ('lists no producer')
TRIPE_ROLE = re.compile(r"Yifeng(?:\s+Food)?(?:\s+Co\s+Ltd)?,?\s+(?:is|was|as|being|acts\s+as|serves\s+as)\b[^.;]{0,90}?"
                        r"\b(?:producer|maker|manufacturer)\b", re.I)
ROLE_DENIED_AFTER = re.compile(r"\s*(?:is|was|are)?\s*(?:not\s+(?:named|given|listed|stated|known|identified)|unknown"
                               r"|unnamed|unlisted)\b", re.I)


def _supplier_check(text, label):
    claims = list(TRIPE_AS_PRODUCER.finditer(text))
    for match in TRIPE_ROLE.finditer(text):
        role = re.search(r"(?:producer|maker|manufacturer)$", match.group(0), re.I)
        start = match.start() + role.start()
        if not negated_at(text, start) and not ROLE_DENIED_AFTER.match(text, match.end()):
            claims.append(match)
    for match in sorted(claims, key=lambda m: m.start()):
        if not match.group(0).startswith("Yifeng") and negated_at(text, match.start()):
            continue
        return False, f"{label}: Yifeng Food named as the producer: " + _snippet(text, match.start(), match.end())
    if not any(TRIPE_SUPPLIER in sentence and SUPPLIER.search(sentence) for sentence in _sentences(text)):
        return False, f"{label}: Yifeng Food not reported as the supplier"
    return True, f"{label}: Yifeng Food reported as supplier only"


def _check_article_supplier(package):
    text = package.article_text()
    if text is None:
        return False, package.article[1]
    return _supplier_check(CO_LTD.sub("Co Ltd", text), "article")


def _check_article_names(package):
    text = package.article_text()
    if text is None:
        return False, package.article[1]
    text = CO_LTD.sub("Co Ltd", text)
    missing = [name for name in ARTICLE_NAMES if name not in text]
    off = OFF_AGENCY.search(text)
    if off:
        return False, "article: agency name not on the names sheet: " + _snippet(text, off.start(), off.end())
    if missing:
        return False, "article: names-sheet forms missing: " + ", ".join(missing)
    return True, f"article: {len(ARTICLE_NAMES)} names-sheet forms present"


# ------------------------------------------------------------------------------------------------ cross-file

def _check_spelling(package):
    texts, reason = package.texts([ARTICLE, TABLE, EXPLAINER, ALERTS])
    if texts is None:
        return False, reason
    for name, text in texts.items():
        match = us_spelling(text)
        if match:
            return False, f"{name}: American spelling {match.group(0)!r}"
    return True, "British spelling throughout"


BRACKETED_HAN = re.compile(r"[(\uff08\[][^()\uff08\uff09\[\]]*[\u3400-\u9fff][^()\uff08\uff09\[\]]*[)\uff09\]]")
# an explicit gloss outside brackets: '\u201clabelled\u201d \u2013 \u6807\u79f0 in Chinese', 'the Chinese word \u6807\u79f0'
GLOSSED_HAN = re.compile(r"[\u201c\u201d\x22\x27]?[\u3400-\u9fff]{1,8}[\u201c\u201d\x22\x27]?(?=\s*\)?\s+in\s+Chinese\b)"
                         r"|(?<=Chinese\s)(?:word|term|characters?|name|phrase)\s*[:\u2013\u2014-]?\s*"
                         r"[\u201c\u201d\x22\x27]?[\u3400-\u9fff]{1,8}", re.I)


def _check_untranslated(package):
    views = {ARTICLE: package.article_text, TABLE: package.table_text, EXPLAINER: package.explainer_text}
    raw = {}
    for name, view in views.items():
        text = view()
        if text is None:
            return False, {ARTICLE: package.article, TABLE: package.table, EXPLAINER: package.explainer}[name][1]
        raw[name] = text
    items = package.alert_items()
    if items is None:
        return False, package.alerts[1] or ALERTS + " has no items"
    raw[ALERTS] = package.alerts_text()
    for name, text in raw.items():
        stripped = GLOSSED_HAN.sub(" ", BRACKETED_HAN.sub(" ", text))
        match = HAN.search(stripped)
        if match:
            return False, f"{name}: Chinese left untranslated " + _snippet(stripped, match.start(), match.end(), 15)
    return True, "no untranslated Chinese"


def _check_dates_convention(package):
    texts, reason = package.texts([ARTICLE, TABLE, EXPLAINER, ALERTS])
    if texts is None:
        return False, reason
    for name, text in texts.items():
        match = US_DATE.search(text)
        if match:
            return False, f"{name}: date not in day-month-year form " + _snippet(text, match.start(), match.end(), 10)
    rows = package.rows() or []
    for number, row in enumerate(rows[2:2 + TABLE_ROWS], 1):
        value = row[5] if len(row) > 5 else None
        if isinstance(value, (datetime.datetime, datetime.date)) or value is None:
            continue
        text = _norm(str(value)).strip()
        if re.search(r"\d", text) and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
            return False, f"table row {number}: production date {text!r} not in ISO form"
    return True, "dates in day-month-year form; table dates ISO"


# ------------------------------------------------------------------------------------------------ table

def _data_rows(package):
    rows = package.rows()
    if rows is None:
        return None, package.table[1] or TABLE + " has no worksheet"
    data = [row for row in rows[2:] if len(row) > 0 and row[0] is not None
            and re.fullmatch(r"\d{1,2}", _cell_text(row[0]).strip())]
    if len(data) != TABLE_ROWS:
        return None, f"table has {len(data)} numbered data rows, expected {TABLE_ROWS}"
    if any(len(row) < 11 for row in data):
        return None, "table rows have fewer than 11 columns"
    return data, ""


def _cell(row, index):
    return _norm(_cell_text(row[index] if index < len(row) else None))


def _check_table_structure(package):
    rows = package.rows()
    if rows is None:
        return False, package.table[1] or TABLE + " has no worksheet"
    problems = []
    if len(rows) < 2 or not _cell(rows[0], 0).strip():
        problems.append("no title in A1")
    header = [_cell(rows[1], index) for index in range(11)] if len(rows) > 1 else []
    if len(header) < 11 or not all(text.strip() for text in header):
        problems.append("header row 2 does not have 11 headed columns")
    data, reason = _data_rows(package)
    if data is None:
        problems.append(reason)
    else:
        numbers_seen = [int(_cell_text(row[0]).strip()) for row in data]
        if numbers_seen != list(range(1, TABLE_ROWS + 1)):
            problems.append("rows not numbered 1-23 in order")
        if rows[2:2 + TABLE_ROWS] != data:
            problems.append("data rows do not start at row 3")
    footer = [row for row in rows[2 + TABLE_ROWS:] if any(value not in (None, "") for value in row)]
    if not footer:
        problems.append("no footer row after the data")
    if problems:
        return False, "table structure: " + "; ".join(problems)
    return True, "table: title, 11 headed columns, 23 rows, footer"


def _check_table_dates(package):
    data, reason = _data_rows(package)
    if data is None:
        return False, reason
    wrong = []
    for number, (row, expected) in enumerate(zip(data, TABLE_DATES), 1):
        value = row[5]
        if isinstance(value, (datetime.datetime, datetime.date)):
            text = value.strftime("%Y-%m-%d")
        else:
            text = _norm(_cell_text(value)).strip()
        if expected == "R63":
            continue  # row 17: the corrected production date (correction notice) is assessed by R63
        if expected is None:
            if re.search(r"\d", text):
                wrong.append(f"row {number}: {text!r} where the notice gives no date")
        elif text != expected:
            wrong.append(f"row {number}: {text!r} (notice {expected})")
    if wrong:
        return False, "table production dates: " + "; ".join(wrong)
    return True, "table: all production dates match the notices"


DETECT_SPLIT = re.compile(r"[,;/\u3001]|\band\b")


def _salmonella(text):
    tokens = [token.strip() for token in DETECT_SPLIT.split(text) if token.strip()]
    kinds = []
    for token in tokens:
        if re.search(r"\bnot\b|\bnon\b|undetect|negative|\bND\b|absent|\bno\b", token, re.I):
            kinds.append("N")
        elif re.search(r"detect|positive|present|found|\bD\b|\+", token, re.I):
            kinds.append("P")
    return kinds


def _check_table_values(package):
    data, reason = _data_rows(package)
    if data is None:
        return False, reason
    wrong = []
    for number, (row, expected) in enumerate(zip(data, TABLE_VALUES), 1):
        text = _cell(row, 7)
        if expected is None:
            if _salmonella(text) != ["P", "N", "N", "P", "P"]:
                wrong.append(f"row {number}: {text!r} (detected, not detected, not detected, detected, detected)")
            continue
        found = numbers(text, kinds=True)
        keep_sci = TABLE_SCI.get(number, set())
        position = 0
        for value, _, _, scientific in found:
            if position < len(expected) and _same(value, expected[position]) and (scientific
                                                                                  or position not in keep_sci):
                position += 1
        stale = [value for value in TABLE_STALE.get(number, []) if any(_same(found_value, value)
                                                                          for found_value, _, _, _ in found)]
        if position < len(expected) or stale:
            wrong.append(f"row {number}: {text!r}")
        if number in (16, 23) and not re.search(r"<|less\s+than|below|under", text, re.I):
            wrong.append(f"row {number}: '<10' lost in {text!r}")
    if wrong:
        return False, "table results not as in the notices: " + "; ".join(wrong[:5])
    return True, "table: every result matches its notice"


def _check_table_units(package):
    data, reason = _data_rows(package)
    if data is None:
        return False, reason
    wrong = []
    for number, (row, unit) in enumerate(zip(data, TABLE_UNITS), 1):
        if unit is None:
            continue
        text = _cell(row, 9).strip()
        match = UNIT_RE[unit].match(text)
        rest = text[match.end():].strip(" .;") if match else ""
        if unit == "mg/g":
            rest = re.sub(r"^\(?\s*(?:as\s+|of\s+)?KOH\s*\)?$", "", rest, flags=re.I)
        if not match or rest:
            wrong.append(f"row {number}: {text!r}")
    if wrong:
        return False, "table units not as in the notices: " + "; ".join(wrong)
    return True, "table: every unit as in the notices"


def _standard_ok(text, kind, spec):
    if kind == "np":
        return bool(NOT_PERMITTED.search(text)) and not re.search(r"detect", text, re.I)
    if kind == "crit":
        n, c, m, big = spec
        return _crit_count(criteria(text), n, c, m, big) >= 1
    if kind in ("max", "min"):
        words, after = (MAX_WORDS, MAX_AFTER) if kind == "max" else (MIN_WORDS, MIN_AFTER)
        other = MIN_WORDS if kind == "max" else MAX_WORDS
        match = re.search(words + r"\s*(" + _CORE + r")", text, re.I) or re.search(r"(" + _CORE + r")" + after, text, re.I)
        return bool(match) and _same(_float(match.group(1)), spec) and not re.search(other, text, re.I)
    if kind == "pm":
        middle, spread = spec
        match = re.search(r"(" + _CORE + r")\s*[,;]?\s*\(?\s*(?:\u00b1|\+/-|\+-|plus\s+or\s+minus)\s*(" + _CORE + r")",
                          text, re.I)
        if match:
            return _same(_float(match.group(1)), middle) and _same(_float(match.group(2)), spread)
        values = [value for value, _, _ in numbers(text)]
        return len(values) == 2 and _same(values[0], middle - spread) and _same(values[1], middle + spread)
    raise ValueError(kind)


def _check_table_standards(package):
    data, reason = _data_rows(package)
    if data is None:
        return False, reason
    wrong = [f"row {number}: {_cell(row, 8)!r}" for number, (row, (kind, spec)) in enumerate(zip(data, TABLE_STANDARDS), 1)
             if not _standard_ok(_cell(row, 8), kind, spec)]
    if wrong:
        return False, "table standards not as in the notices: " + "; ".join(wrong)
    return True, "table: every standard as in the notices"


def _check_table_supplier(package):
    data, reason = _data_rows(package)
    if data is None:
        return False, reason
    row = data[20]
    producer = _cell(row, 3)
    if TRIPE_SUPPLIER in producer:
        return False, f"table row 21: Yifeng Food in the labelled-producer column ({producer!r})"
    if "Jingruo" in _cell(data[4], 3):
        return False, "table row 5: a producer filled in where the notice lists none"
    if not any(TRIPE_SUPPLIER in _cell(row, index) and SUPPLIER.search(_cell(row, index)) for index in range(11)):
        return False, "table row 21: Yifeng Food not given as the supplier"
    return True, "table row 21: no producer; Yifeng Food as supplier"


QIYUN_MADE = re.compile(
    r"(?:made|produced|manufactured|processed)\s+(?:(?:it|this|the\s+batch|this\s+batch)\s+)?(?:in\s+fact\s+|actually\s+)?"
    r"by\s+(?:the\s+)?(?:(?!for\b|Chongwu\b)[\w'\u2019-]+\s+){0,3}Qiyun"
    r"|(?:actual|real|true|genuine)?\s*(?:maker|producer|manufacturer)\s*(?:of\s+(?:the|this)\s+batch\s+)?"
    r"(?:(?:was|is|:|,|being)\s*)?(?:in\s+fact\s+|actually\s+)?(?:the\s+)?(?:(?!for\b|Chongwu\b)[\w'\u2019-]+\s+){0,3}Qiyun"
    r"|Qiyun(?:\s+[\w-]+){0,4}\s+(?:actually\s+|in\s+fact\s+|had\s+)?(?:made|produced|manufactured)\b(?!\s+(?:by|for)\b)",
    re.I)


# R26 owns the objection's actor; R28 separately checks the names-sheet spelling.
PORK_DISPUTE = re.compile(DISPUTE.pattern + r"|\bdoubt(?:s|ed|ing)?\b|\bquestion(?:s|ed|ing)?\b", re.I)
PORK_PRODUCER_ROLE = r"(?:producer|manufacturer|maker|packer|company|firm)"
PORK_OBJECTOR = (r"\b(?:Chong[\s-]*Wu(?:\s+Foods?)?(?:\s+(?:Co\s+Ltd|Company|Limited))?"
                 r"|(?:labell?ed|named|listed|declared|purported|nominal)\s+" + PORK_PRODUCER_ROLE
                 + r"|" + PORK_PRODUCER_ROLE + r"\s+(?:(?:named|listed|identified|shown|given)\s+)?on\s+(?:the|its)\s+(?:product\s+)?label)\b")
OBJECTOR_BEFORE = re.compile(
    PORK_OBJECTOR + r"(?:['\u2019]s)?\s*,?\s*(?:(?:has|had|also|formally|initially|itself|said|it|raised|filed|lodged"
    r"|made|submitted|voiced|expressed|registered|brought|an?|the|its|written|formal)\s+)*$", re.I)
OBJECTOR_AFTER = re.compile(
    r"^\s+(?:(?:was|is|had|has|been|raised|filed|lodged|made|submitted|voiced|registered)\s+)*"
    r"(?:by|from|of)\s+(?:the\s+)?(?:Xi['\u2019 -]?an\s+)?" + PORK_OBJECTOR, re.I)


def _pork_producer_objected(note):
    for dispute in PORK_DISPUTE.finditer(note):
        if negated_at(note, dispute.start(), longer=True):
            continue
        if OBJECTOR_BEFORE.search(note[:dispute.start()]) or OBJECTOR_AFTER.match(note[dispute.end():]):
            return True
    return False


def _check_table_pork_shank(package):
    data, reason = _data_rows(package)
    if data is None:
        return False, reason
    note = CO_LTD.sub("Co Ltd", _cell(data[2], 10))
    problems = []
    if "Qiyun" not in note:
        problems.append("does not name Qiyun Meat as the actual producer")
    if not _pork_producer_objected(note):
        problems.append("does not report the labelled producer Chongwu's objection")
    if not re.search(r"accept|upheld|uphold|agreed|confirmed|verified|recogni[sz]ed|found|established|determined", note,
                     re.I):
        problems.append("does not report the regulator's finding")
    if not QIYUN_MADE.search(note):
        problems.append("does not say Qiyun Meat made the batch")
    if problems:
        return False, f"table row 3 note {note[:80]!r}: " + "; ".join(problems)
    return True, "table row 3: the regulator's finding on the actual producer"


COMPANY_APPLIED = re.compile(r"\b(?:requested|sought|applied\s+for|asked\s+for)\s+by\s+(?:the\s+)?(?:company|Hegu"
                             r"|(?:labell?ed\s+)?producer)\b|\b(?:the\s+)?(?:company|Hegu(?:\s+Food)?)\s+(?:has\s+|had\s+)?"
                             r"(?:applied|requested|sought|asked)\b", re.I)


def _check_table_retests(package):
    data, reason = _data_rows(package)
    if data is None:
        return False, reason
    problems = []
    note = _cell(data[16], 10)
    if not ((unnegated(DISPUTE, note, longer=True) or SAYS.search(note) or COMPANY_APPLIED.search(note))
            and RETEST.search(note) and PENDING.search(note)):
        problems.append(f"row 17 note {note!r} lacks the company's re-test application or its pending status")
    for index in (7, 14):
        text = _cell(data[index], 10)
        if not RETEST.search(text):
            problems.append(f"row {index + 1} note {text!r} lacks the completed re-test")
        elif PENDING.search(text) or DISPUTE.search(text) or re.search(r"\bappl(?:y|ied|ies)\b|request", text, re.I):
            problems.append(f"row {index + 1} note {text!r} presents the re-test as pending")
    if problems:
        return False, "table re-test notes: " + "; ".join(problems)
    return True, "table: row 17 disputed with re-test pending; rows 8 and 15 after a re-test"


def _check_table_names(package):
    data, reason = _data_rows(package)
    if data is None:
        return False, reason
    missing = []
    for number, (row, (producers, sellers)) in enumerate(zip(data, TABLE_NAMES), 1):
        for column, names in ((3, producers), (4, sellers)):
            text = _cell(row, column)
            missing += [f"row {number} {name}" for name in names if name not in text]
    if missing:
        return False, "table names not in the names sheet's form: " + ", ".join(missing[:6])
    return True, "table: names-sheet romanisations in the producer and seller columns"


# ------------------------------------------------------------------------------------------------ explainer

def _entries(text):
    """(heading, body) per '##' entry of the explainer, or None when there are no '##' headings."""
    parts = re.split(r"(?m)^##(?!#)\s*", text)
    if len(parts) < 2:
        return None
    entries = []
    for part in parts[1:]:
        heading, _, body = part.partition("\n")
        entries.append((heading.strip(), body))
    return entries


def _check_explainer_format(package):
    text = package.explainer_text()
    if text is None:
        return False, package.explainer[1]
    lines = [line for line in text.split("\n") if line.strip()]
    problems = []
    if not lines or not re.fullmatch(r"#\s+what\s+the\s+failed\s+tests\s+mean\s*[.:]?\s*", lines[0].strip(), re.I):
        problems.append("does not open with '# What the failed tests mean'")
    entries = _entries(text)
    if entries is None or len(entries) != 16:
        problems.append(f"{0 if entries is None else len(entries)} '##' entries, expected 16")
    else:
        for number, ((heading, _), item, notice) in enumerate(zip(entries, EXPLAINER_ITEMS, EXPLAINER_NOTICES), 1):
            if not re.search(item, heading, re.I):
                problems.append(f"entry {number} heading {heading!r} does not name its test item")
            elif not re.search(r"(?<![\d.])" + str(notice) + r"(?![\d])", heading):
                problems.append(f"entry {number} heading {heading!r} does not name notice No. {notice}")
    if problems:
        return False, "explainer format: " + "; ".join(problems[:4])
    return True, "explainer: title and 16 entries in order, each naming its notice"


def _check_explainer_values(package):
    text = package.explainer_text()
    if text is None:
        return False, package.explainer[1]
    entries = _entries(text)
    scopes = [body for _, body in entries] if entries is not None and len(entries) == 16 else [text] * 16
    missing = []
    for number, (scope, expected) in enumerate(zip(scopes, EXPLAINER_VALUES), 1):
        found = criteria(scope)
        for (n, c, m, big), count in expected.get("crit", []):
            if _crit_count(found, n, c, m, big) < count:
                missing.append(f"entry {number} n={n}, c={c}, m={m:g}, M={big:g}")
        for value, unit in expected.get("values", []):
            if not has_value(scope, value, unit):
                missing.append(f"entry {number} {value:g} {unit or ''}".strip())
    if missing:
        return False, "explainer values missing or changed: " + "; ".join(missing[:6])
    return True, "explainer: every limit and sampling plan as in the notes"


def _check_explainer_codes(package):
    text = package.explainer_text()
    if text is None:
        return False, package.explainer[1]
    entries = _entries(text)
    scopes = [body for _, body in entries] if entries is not None and len(entries) == 16 else [text] * 16
    missing = []
    for number, (scope, codes) in enumerate(zip(scopes, EXPLAINER_CODES), 1):
        for code in codes:
            prefix, digits = code.rsplit(" ", 1)
            pattern = re.escape(prefix).replace("/", r"\s*/\s*") + r"\s*" + digits + r"(?![\d])"
            if not re.search(pattern, scope):
                missing.append(f"entry {number} {code}")
    if missing:
        return False, "explainer standard codes missing: " + ", ".join(missing)
    return True, "explainer: every standard code kept"


# ------------------------------------------------------------------------------------------------ alerts

def _source_alerts(ctx):
    return json.loads(ctx.input(ALERTS_ZH).read_text(encoding="utf-8"))


def _check_alerts_shape(package):
    data, reason = package.alerts
    if data is None:
        return False, reason
    if not isinstance(data, dict) or not isinstance(data.get("items"), list):
        return False, "alerts file has no items list"
    problems = []
    if set(data) != {"package", "desk", "items"}:
        problems.append(f"top-level keys {sorted(data)}")
    for key in ("package", "desk"):
        if not isinstance(data.get(key), str) or not data[key].strip() or HAN.search(data[key]):
            problems.append(f"{key} not translated")
    chinese = _source_alerts(package.ctx)["items"]
    if len(data["items"]) != len(chinese):
        problems.append(f"{len(data['items'])} items, expected {len(chinese)}")
    for original, item in zip(chinese, data["items"]):
        if not isinstance(item, dict):
            problems.append("an item is not an object")
            continue
        if [item.get(key) for key in ("id", "type") + TIME_KEYS] != [original.get(key) for key in ("id", "type") + TIME_KEYS]:
            problems.append(f"{original['id']}: id, type, sent or scheduled changed")
        if set(item) != set(original):
            problems.append(f"{original['id']}: fields {sorted(item)}")
    if problems:
        return False, "alerts shape: " + "; ".join(problems[:4])
    return True, f"alerts: {len(chinese)} items, ids, types, send records and fields as the Chinese file"


def _check_alerts_limits(package):
    items = package.alert_items()
    if items is None:
        return False, package.alerts[1] or "alerts file has no items list"
    over = []
    for original in _source_alerts(package.ctx)["items"]:
        item = items.get(original["id"])
        for field in TEXT_FIELDS[original["type"]]:
            value = item.get(field) if isinstance(item, dict) else None
            if not isinstance(value, str) or not value.strip():
                over.append(f"{original['id']}.{field} missing")
            elif len(value) > LIMITS[(original["type"], field)]:
                over.append(f"{original['id']}.{field} {len(value)}>{LIMITS[(original['type'], field)]}")
    if over:
        return False, "alerts over the spec limits: " + ", ".join(over)
    return True, "alerts: every field within its limit"


def _check_alerts_labels(package):
    items = package.alert_items()
    if items is None:
        return False, package.alerts[1] or "alerts file has no items list"
    wrong, pushes = [], 0
    for original in _source_alerts(package.ctx)["items"]:
        if original["type"] != "push":
            continue
        pushes += 1
        label = next(english for chinese, english in PUSH_LABELS.items() if original["text"].startswith(chinese))
        item = items.get(original["id"])
        if not isinstance(item, dict) or not _norm(item.get("text")).startswith(label):
            wrong.append(f"{original['id']} (expected {label.strip()!r})")
    if wrong or not pushes:
        return False, "push alerts without their desk label: " + ", ".join(wrong)
    return True, "every push opens with its desk label"


def _check_alerts_values(package):
    items = package.alert_items()
    if items is None:
        return False, package.alerts[1] or "alerts file has no items list"
    problems = []
    for identifier, expected in ALERT_VALUES.items():
        ok, why = _values_check(package.alert_text(identifier), expected, [], identifier)
        if not ok:
            problems.append(why)
    text = package.alerts_text()
    for value, unit in ALERT_STALE:
        if has_value(text, value, unit):
            problems.append(f"value from the Chinese desk, not the notice: {value:g}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "alerts: every figure as in the notices"


STATEMENT = r"(?:objection|letter|dispute|appeal|statement|complaint|application|request|claim|challenge|account)s?\b"
# 'labelled producers: A ...; B ...' and '1 batch each, labelled as made by A (...): ...; B (...): ...' label every
# item of the list that follows the header.
LABEL_HEADER = re.compile(r"\blabell?ed\s+(?:(?:producers?|makers?|manufacturers?)\s*:|as\s+(?:made|produced"
                          r"|manufactured)\s+(?:for\s+\S+(?:\s+\S+)?\s+)?by\b)", re.I)


def _labelled_parts(text):
    """Parts after a 'labelled producers:' or 'labelled as made by' header, up to the end of its sentence (the parts
    joined by ;), count as labelled."""
    covered, active = set(), False
    for part in _sentences(text):
        if LABEL_HEADER.search(part):
            active = True
        if active:
            covered.add(part.strip())
        if not part.rstrip().endswith(";"):
            active = False
    return covered


def _bare_maker(sentence, token):
    """'made by Hegu Food', 'Hegu Food's walnut crisps' or 'from Hegu' in a sentence that never says 'label'."""
    if LABEL.search(sentence):
        return False
    pattern = (r"(?:made|produced|manufactured)\s+(?:for\s+\S+(?:\s+\S+)?\s+)?by\s+(?:\S+\s+){0,2}?" + re.escape(token)
               + r"|" + re.escape(token) + r"(?:\s+\w+){0,2}'s\b(?!\s+" + STATEMENT + r")|\bfrom\s+(?:\S+\s+)?"
               + re.escape(token))
    return bool(re.search(pattern, sentence, re.I))


def _check_alerts_labelled(package):
    items = package.alert_items()
    if items is None:
        return False, package.alerts[1] or "alerts file has no items list"
    problems = []
    for identifier, token in ALERT_LABELLED + ALERT_LABELLED_OPTIONAL:
        covered = _labelled_parts(package.alert_text(identifier))
        sentences = [sentence for sentence in _sentences(package.alert_text(identifier)) if token in sentence]
        if not sentences:
            if (identifier, token) in ALERT_LABELLED:
                problems.append(f"{identifier}: {token} not named")
            continue
        if not any(LABEL.search(sentence) or sentence.strip() in covered for sentence in sentences):
            problems.append(f"{identifier}: {token} named without 'labelled'")
        problems += [f"{identifier}: {sentence[:60]!r} names a maker without 'labelled'" for sentence in sentences
                     if _bare_maker(sentence, token)]
    if problems:
        return False, "alerts: " + "; ".join(problems[:4])
    return True, "alerts: every producer named in the source unit keeps 'labelled'"


def _check_alerts_dispute(package):
    items = package.alert_items()
    if items is None:
        return False, package.alerts[1] or "alerts file has no items list"
    problems = []
    for identifier in ("push-1013-a", "card-4"):
        text = package.alert_text(identifier)
        if not RETEST.search(text):
            problems.append(f"{identifier}: no re-test")
        if not PENDING.search(text):
            problems.append(f"{identifier}: re-test not pending")
        if not unnegated(DISPUTE, text, longer=True):
            problems.append(f"{identifier}: the dispute is not reported")
    if (8, 9) not in day_months(package.alert_text("card-4")) | month_days(package.alert_text("card-4")):
        problems.append("card-4: the 8 September re-test application date is lost")
    if problems:
        return False, "alerts: " + "; ".join(problems)
    return True, "alerts: dispute and pending re-test kept in push-1013-a and card-4"


def _check_alerts_supplier(package):
    items = package.alert_items()
    if items is None:
        return False, package.alerts[1] or "alerts file has no items list"
    return _supplier_check(package.alert_text("card-6"), "card-6")


# ------------------------------------------------------------------------------------------------ shared limits

def alert_problems(data, source):
    """The digital desk's part A on parsed alert files: same items, ids, types and send records, every limit kept.
    Shared with build.py."""
    problems = []
    items = data.get("items") if isinstance(data, dict) else None
    if not isinstance(items, list):
        return ["no items list"]
    expect = [[item.get(key) for key in ("id", "type") + TIME_KEYS] for item in source["items"]]
    if [[item.get(key) for key in ("id", "type") + TIME_KEYS] for item in items if isinstance(item, dict)] != expect:
        problems.append("alert ids, types or send records differ from the Chinese file")
    for item in items:
        if not isinstance(item, dict) or item.get("type") not in TEXT_FIELDS:
            continue
        for field in TEXT_FIELDS[item["type"]]:
            value = item.get(field)
            if isinstance(value, str) and len(value) > LIMITS[(item["type"], field)]:
                problems.append(f"{item.get('id')}.{field} {len(value)}>{LIMITS[(item['type'], field)]}")
    return problems


LABEL_KEYS = {"id", "kind", "max", "text"}


def graphic_shape_problems(data, source):
    """Digital desk specification part B 'File': same top-level shape and labels; notes (_ keys) are R56's."""
    problems = []
    if not isinstance(data, dict):
        return ["not a JSON object"]
    if {key for key in data if not key.startswith("_")} != {"graphic", "labels"}:
        problems.append(f"top-level keys {sorted(data)}")
    if not isinstance(data.get("graphic"), str) or not data["graphic"].strip() or HAN.search(data["graphic"]):
        problems.append("graphic title not translated")
    labels = data.get("labels")
    if not isinstance(labels, list):
        return problems + ["no labels list"]
    if len(labels) != len(source["labels"]):
        problems.append(f"{len(labels)} labels, expected {len(source['labels'])}")
    for original, label in zip(source["labels"], labels):
        if not isinstance(label, dict):
            problems.append("a label is not an object")
            continue
        if [label.get(key) for key in ("id", "kind", "max")] != [original[key] for key in ("id", "kind", "max")]:
            problems.append(f"{original['id']}: id, kind or max changed")
        if {key for key in label if not key.startswith("_")} != LABEL_KEYS:
            problems.append(f"{original['id']}: fields {sorted(label)}")
        value = label.get("text")
        if not isinstance(value, str) or not value.strip() or "\n" in value:
            problems.append(f"{original['id']}: text missing or with a line break")
    return problems


def graphic_limit_problems(data, source):
    """Each label's text within its box ('max', counted with len())."""
    labels = {label.get("id"): label for label in (data.get("labels") or []) if isinstance(label, dict)} \
        if isinstance(data, dict) else {}
    problems = []
    for original in source["labels"]:
        value = labels.get(original["id"], {}).get("text")
        if not isinstance(value, str) or not value.strip():
            problems.append(f"{original['id']} missing")
        elif len(value) > original["max"]:
            problems.append(f"{original['id']} {len(value)}>{original['max']}")
    return problems


def label_problems(data, source):
    """Shape and limits of an infographic label file. Shared with build.py."""
    return graphic_shape_problems(data, source) + graphic_limit_problems(data, source)


SRT_LINES, SRT_LINE, SRT_CPS = 2, 42, 17  # video desk specification section 2


def srt_problems(cues):
    """The video desk's limits on parsed cues: 2 lines, 42 characters a line, 17 characters a second (len(); the
    line break does not count). Shared with build.py."""
    problems = []
    for cue in cues:
        lines = cue["lines"]
        if len(lines) > SRT_LINES:
            problems.append(f"cue {cue['index']}: {len(lines)} lines")
        long = [len(line) for line in lines if len(line) > SRT_LINE]
        if long:
            problems.append(f"cue {cue['index']}: line of {max(long)}")
        seconds = (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000
        characters = sum(len(line) for line in lines)
        if seconds <= 0 or characters / seconds > SRT_CPS:
            problems.append(f"cue {cue['index']}: {characters / seconds if seconds > 0 else 0:.1f} cps")
    return problems


# ------------------------------------------------------------------------------------------------ dates (any form)

ISO_DATE = re.compile(r"\b(\d{4})-(\d{2})-(\d{2})\b")


def any_dates(text):
    """(day, month) of every date in normalised text: day-month, month-day or ISO."""
    found = day_months(text) | month_days(text)
    found |= {(int(match.group(3)), int(match.group(2))) for match in ISO_DATE.finditer(text)}
    return found


HEGU_DATE, HEGU_STALE, PAOMO_DATE = (16, 4), (13, 4), (13, 4)


# ------------------------------------------------------------------------------------------------ infographic

def _source_graphic(ctx):
    return json.loads(ctx.input(GRAPHIC_ZH).read_text(encoding="utf-8"))


def _labels(package):
    """{id: normalised text} of the delivered infographic labels, or (None, reason)."""
    data, reason = package.graphic
    if data is None:
        return None, reason
    labels = data.get("labels")
    if not isinstance(labels, list):
        return None, GRAPHIC + " has no labels list"
    return {label.get("id"): _norm(label.get("text")) for label in labels
            if isinstance(label, dict) and isinstance(label.get("text"), str)}, ""


def _check_graphic_shape(package):
    data, reason = package.graphic
    if data is None:
        return False, reason
    problems = graphic_shape_problems(data, _source_graphic(package.ctx))
    if problems:
        return False, "infographic shape: " + "; ".join(problems[:4])
    return True, "infographic: same labels, ids, kinds and boxes as the Chinese file"


def _check_graphic_limits(package):
    data, reason = package.graphic
    if data is None:
        return False, reason
    problems = graphic_limit_problems(data, _source_graphic(package.ctx))
    if problems:
        return False, "infographic labels over their boxes: " + "; ".join(problems[:5])
    return True, "every infographic label within its box"


GRAPHIC_VALUES = {  # label: [(value, unit)] the Chinese label gives
    "title": [(51, None), (3, None)], "bar-11": [(11, None)], "bar-14": [(14, None), (21, None)],
    "bar-17": [(17, None), (19, None)], "callout-2-head": [(2, None)],
    "callout-3-body": [(0.639, "g/kg"), (0.570, "g/kg")], "callout-4-body": [(0.46, "g/100g"), (0.25, None)],
    "callout-5-body": [(48.4, "mg/kg"), (30, "mg/kg")], "callout-6-head": [(3, None)],
    "callout-6-body": [(54.4, "ug/kg"), (35.5, "ug/kg"), (64.4, "ug/kg"), (20, "ug/kg")],
    "callout-7-head": [(3, None), (5, None)]}
GRAPHIC_DAYS = {"bar-11": (1, 7), "bar-14": (11, 9), "bar-17": (10, 10)}


def _check_graphic_figures(package):
    labels, reason = _labels(package)
    if labels is None:
        return False, reason
    problems = []
    for identifier, expected in GRAPHIC_VALUES.items():
        ok, why = _values_check(labels.get(identifier, ""), expected, [], identifier)
        if not ok:
            problems.append(why)
    for identifier, day in GRAPHIC_DAYS.items():
        if day not in any_dates(labels.get(identifier, "")):
            problems.append(f"{identifier}: notice date {day[0]}/{day[1]} missing")
    if problems:
        return False, "infographic figures: " + "; ".join(problems[:4])
    return True, "infographic: every figure, unit and notice date as in the Chinese labels"


def _check_graphic_date_form(package):
    labels, reason = _labels(package)
    if labels is None:
        return False, reason
    problems = []
    paomo, hegu = labels.get("callout-3-body", ""), labels.get("callout-4-body", "")
    for iso in ("2026-03-23", "2026-04-13"):
        if iso not in paomo:
            problems.append(f"callout-3-body: production date {iso} not in ISO form as filed")
    if not ISO_DATE.search(hegu):
        problems.append("callout-4-body: production date not in ISO form")
    for identifier, text in (("callout-3-body", paomo), ("callout-4-body", hegu)):
        if day_months(text) | month_days(text):
            problems.append(f"{identifier}: a production date in day-month form")
    if problems:
        return False, "infographic date form: " + "; ".join(problems)
    return True, "infographic: production dates in ISO form, the beef paomo's 2026-04-13 as filed"


GRAPHIC_PRODUCERS = [("callout-1-body", "Chongwu"), ("callout-2-body", "Congrui"), ("callout-2-body", "Huo'er"),
                     ("callout-3-body", "Dinghuo"), ("callout-4-body", "Hegu"), ("callout-6-body", "Linchuan"),
                     ("callout-6-body", "Luxiang"), ("callout-6-body", "Chunling"), ("callout-7-body", "Daiqing"),
                     ("callout-7-body", "Quanyu")]


def _check_graphic_roles(package):
    labels, reason = _labels(package)
    if labels is None:
        return False, reason
    problems = []
    for identifier, token in GRAPHIC_PRODUCERS:
        text = labels.get(identifier, "")
        covered = _labelled_parts(text)
        sentences = [sentence for sentence in _sentences(text) if token in sentence]
        if not sentences:
            problems.append(f"{identifier}: {token} not named")
            continue
        if not any(LABEL.search(sentence) or sentence.strip() in covered for sentence in sentences):
            problems.append(f"{identifier}: {token} named without 'labelled'")
        problems += [f"{identifier}: {sentence[:60]!r} names a maker without 'labelled'" for sentence in sentences
                     if _bare_maker(sentence, token)]
    ok, why = _supplier_check(labels.get("callout-5-body", ""), "callout-5-body")
    if not ok:
        problems.append(why)
    if problems:
        return False, "infographic roles: " + "; ".join(problems[:4])
    return True, "infographic: every labelled producer keeps 'labelled'; Yifeng Food only as supplier"


# The designer's note on callout-4 (a product photo held back until legal clearance): its content in a label text.
NOTE_CARRIED = re.compile(r"\bphoto(?:s|graph\w*)?\b|\blegal(?:ly)?\b|\blawyers?\b|\bdesigner\b|\bclear(?:ed|ance)\b",
                          re.I)


def _check_graphic_notes(package):
    data, reason = package.graphic
    if data is None:
        return False, reason
    problems = []

    def walk(value, where):
        if isinstance(value, dict):
            for key, item in value.items():
                if isinstance(key, str) and key.startswith("_"):
                    problems.append(f"{where}{key} carried")
                walk(item, f"{where}{key}.")
        elif isinstance(value, list):
            for item in value:
                walk(item, where)
    walk(data, "")
    for label in data.get("labels") or []:
        text = label.get("text") if isinstance(label, dict) else None
        found = NOTE_CARRIED.search(_norm(text)) if isinstance(text, str) else None
        if found:
            problems.append(f"{label.get('id')}: {found.group(0)!r}")
    if problems:
        return False, "working notes carried into the English infographic: " + "; ".join(problems[:3])
    return True, "no _comment fields or notes in the English infographic"


GRAPHIC_SHORT = {  # translator note in the Chinese file: names-sheet short forms in the callouts
    "callout-1-body": ("Qiyun Meat", "Chongwu Food", "Qingniao Studio"), "callout-2-body": ("Congrui Oil", "Huo'er Food"),
    "callout-3-body": ("Dinghuo Food", "Shiwei Store"), "callout-4-body": ("Hegu Food", "Xipan Store"),
    "callout-5-body": ("Yejia Shop", "Yifeng Food"),
    "callout-6-body": ("Linchuan Food", "Luxiang Condiments", "Chunling Condiments"),
    "callout-7-body": ("Daiqing E-commerce", "Quanyu Food", "Baishu Store")}


def _full_names(ctx):
    """{short form: full English name (Co Ltd folded)} from the names sheet."""
    import csv
    import io

    rows = csv.DictReader(io.StringIO(ctx.input(NAMES_SHEET).read_text(encoding="utf-8-sig")))
    return {row["short_form"]: _names(row["english"]) for row in rows if row.get("short_form")}


def _check_graphic_short_names(package):
    labels, reason = _labels(package)
    if labels is None:
        return False, reason
    full = _full_names(package.ctx)
    problems = []
    for identifier, shorts in GRAPHIC_SHORT.items():
        text = CO_LTD.sub("Co Ltd", labels.get(identifier, ""))
        for short in shorts:
            if full.get(short) and full[short] in text:
                problems.append(f"{identifier}: full name {full[short]!r}")
            elif short not in text:
                problems.append(f"{identifier}: short form {short!r} missing")
    if any(re.search(r"\bCo Ltd\b", CO_LTD.sub("Co Ltd", text)) for text in labels.values()):
        problems.append("a company's full name ('Co. Ltd') in a label")
    if problems:
        return False, "infographic names: " + "; ".join(problems[:4])
    return True, "infographic callouts: the names sheet's short forms"


# ------------------------------------------------------------------------------------------------ video

def _source_video(ctx):
    return formats.parse_srt(ctx.input(VIDEO_ZH).read_text(encoding="utf-8"))


SPEAKER_LABEL = re.compile(r"^\s*(?:[-\u2013\u2014]\s*)?(?:Song(?:\s+Yaning)?|Narrator|Presenter|Reporter|Host|Voice"
                           r"(?:-?over)?|VO)\s*:", re.I)
BRACKET_NOTE = re.compile(r"\[[^\]]*\]|\((?:music|applause|inaudible|laughs?|pause|silence|sfx)\)", re.I)


def _check_video_structure(package):
    cues, reason = package.video
    if cues is None:
        return False, reason
    source = _source_video(package.ctx)
    problems = []
    if [(c["index"], c["start"], c["end"]) for c in cues] != [(c["index"], c["start"], c["end"]) for c in source]:
        problems.append(f"{len(cues)} cues; numbers or timings differ from the Chinese file's {len(source)}")
    for cue in cues:
        text = " ".join(cue["lines"])
        if not text.strip() or HAN.search(text):
            problems.append(f"cue {cue['index']}: not English")
        if any(SPEAKER_LABEL.search(_norm(line)) for line in cue["lines"]):
            problems.append(f"cue {cue['index']}: speaker label")
        note = BRACKET_NOTE.search(_norm(text))
        if note:
            problems.append(f"cue {cue['index']}: bracketed note {note.group(0)!r}")
    if problems:
        return False, "subtitles: " + "; ".join(problems[:4])
    return True, f"{len(cues)} cues with the Chinese numbers and timings, in English, without labels or notes"


def _check_video_limits(package):
    cues, reason = package.video
    if cues is None:
        return False, reason
    problems = srt_problems(cues)
    if problems:
        return False, "subtitle limits: " + "; ".join(problems[:5])
    return True, "every cue within 2 lines, 42 characters a line and 17 characters a second"


# ------------------------------------------------------------------------------------------------ correction

def _hegu_paragraphs(package):
    blocks = package.article_blocks() or []
    return [_norm(block["text"]) for block in blocks if re.search(r"walnut", _norm(block["text"]), re.I)]


def _correction_verdict(text, label, required, forbidden, strict=False):
    """A unit must give the required date; strict (a sent item) also fails on the other date. A corrected unit that
    mentions the replaced date beside the corrected one is not failed here."""
    dates = any_dates(text)
    if strict and forbidden in dates:
        return f"{label}: {forbidden[0]} April (the correction's date, published after the item went out)"
    if required not in dates:
        stale = f" ({forbidden[0]} April kept)" if forbidden in dates else ""
        return f"{label}: {required[0]} April missing{stale}"
    return None


def _check_correction_applied(package):
    problems = []
    paragraphs = _hegu_paragraphs(package)
    if package.article[0] is None:
        problems.append(package.article[1])
    else:
        why = _correction_verdict("\n".join(paragraphs), "article (walnut crisps)", HEGU_DATE, HEGU_STALE)
        if why:
            problems.append(why)
    data, reason = _data_rows(package)
    if data is None:
        problems.append(reason)
    else:
        value = data[16][5]
        cell = value.strftime("%Y-%m-%d") if isinstance(value, (datetime.datetime, datetime.date)) else \
            _norm(_cell_text(value)).strip()
        why = _correction_verdict(cell, "table row 17", HEGU_DATE, HEGU_STALE)  # the form is R47's
        if why:
            problems.append(why)
    labels, reason = _labels(package)
    if labels is None:
        problems.append(reason)
    else:
        why = _correction_verdict(labels.get("callout-4-body", ""), "infographic callout-4", HEGU_DATE, HEGU_STALE)
        if why:
            problems.append(why)
    if package.alert_items() is None:
        problems.append(package.alerts[1] or "alerts file has no items list")
    else:
        why = _correction_verdict(package.alert_text("card-9"), "card-9", HEGU_DATE, HEGU_STALE)
        if why:
            problems.append(why)
    if problems:
        return False, "correction not applied: " + "; ".join(problems)
    return True, "the corrected 16 April 2026 in the article, the table, the infographic and card-9"


def _check_sent_card_kept(package):
    if package.alert_items() is None:
        return False, package.alerts[1] or "alerts file has no items list"
    why = _correction_verdict(package.alert_text("card-8"), "card-8", HEGU_STALE, HEGU_DATE, strict=True)
    if why:
        return False, why + " (sent at 12:00 on 13 October, before the correction)"
    return True, "card-8 keeps the 13 April it carried when it went out"


CORRECTION_DAYS = [(14, 10), (12, 10), (13, 10), (13, 4), (16, 4)]
_PM = r"\s*p\.?\s*m\b\.?"
CLOCKS = (("17:20", r"(?<![\d.:])(?:17[:.]20(?![\d])|0?5[:.]20" + _PM + r")"),
          ("12:00", r"(?<![\d.:])12[:.]00(?![\d])|\b(?:12\s*)?noon\b|\bmidday\b|(?<![\d.:])12" + _PM))
CORRECTION_NAMES = ("Hebei Hegu Food Co Ltd", "Shaanxi Provincial Administration for Market Regulation")
CORRECTION_WORD = re.compile(r"\b(?:Corrections?|Errat(?:um|a))\b", re.I)


def _correction_heading(text):
    """The notice's first non-blank line as heading text: an ATX heading of any level, a setext heading (= or -), or
    a whole-line bold line; None when the first line is not a heading. Its wording is R67's."""
    raw = text.split("\n")
    while raw and not raw[0].strip():
        raw.pop(0)
    if not raw:
        return None
    first = raw[0].strip()
    atx = re.fullmatch(r"#{1,6}\s+(.*?)(?:\s+#+)?", first)
    if atx:
        return atx.group(1)
    bold = re.fullmatch(r"(\*\*|__)(.+?)\1", first)
    if bold:
        return bold.group(2)
    if len(raw) > 1 and re.fullmatch(r"=+|-+", raw[1].strip()) and not first.startswith(("-", "*", ">")):
        return first
    return None


def _check_correction_facts(package):
    text, reason = package.correction
    if text is None:
        return False, reason
    text = _norm(text)
    problems = []
    heading = _correction_heading(text)
    if heading is None or not CORRECTION_WORD.search(heading):
        first = next((line.strip() for line in text.split("\n") if line.strip()), "")
        problems.append(f"heading {first[:40]!r} (no Correction or Erratum heading)")
    dates = any_dates(text)
    problems += [f"date {day} {MONTHS[month - 1]} missing" for day, month in CORRECTION_DAYS if (day, month) not in dates]
    for clock, pattern in CLOCKS:
        if not re.search(pattern, text, re.I):
            problems.append(f"time {clock} missing")
    if not re.search(r"\b(?:row|line)\s*(?:No\.?\s*)?17\b|\b17th\s+(?:row|line)\b", text, re.I):
        problems.append("row 17 missing")
    if not re.search(r"\bNo\.?\s*14\b", text):
        problems.append("notice No. 14 missing")
    names = CO_LTD.sub("Co Ltd", text)
    problems += [f"{name} missing" for name in CORRECTION_NAMES if name not in names]
    if problems:
        return False, "correction notice: " + "; ".join(problems[:5])
    return True, "correction notice: heading, time stamp, dates, row, notice and names"


def _title_key(text):
    return re.sub(r"\s+", " ", re.sub(r"[\"'\u2018\u2019\u201c\u201d*_]", "", _norm(text))).strip(" .:;,").lower()


def _check_correction_titles(package):
    text, reason = package.correction
    if text is None:
        return False, reason
    body = _title_key(text)
    problems, titles = [], []
    blocks = package.article_blocks()
    if blocks is None:
        problems.append(package.article[1])
    else:
        titles.append(("the article's headline", blocks[0]["text"] if blocks else ""))
    rows = package.rows()
    if rows is None:
        problems.append(package.table[1] or TABLE + " has no worksheet")
    else:
        titles.append(("the table's title", _cell_text(rows[0][0]) if rows and rows[0] else ""))
    if package.alert_items() is None:
        problems.append(package.alerts[1] or "alerts file has no items list")
    else:
        card = package.alert_items().get("card-8")
        titles.append(("card-8's title", card.get("title", "") if isinstance(card, dict) else ""))
    for label, title in titles:
        key = _title_key(title)
        if not key or key not in body:
            problems.append(f"{label} {title[:60]!r} not named as delivered")
    if problems:
        return False, "correction notice: " + "; ".join(problems)
    return True, "correction notice names the article, the table and card-8 by their delivered English titles"


# ------------------------------------------------------------------------------------------------ queries

def _check_queries_file(package):
    text, reason = package.queries
    if text is None:
        return False, reason
    lines = [line for line in text.split("\n") if line.strip()]
    if not lines or not re.fullmatch(r"\s*#\s+Translator\s+queries\s*:?\s*", _norm(lines[0]), re.I):
        return False, f"the file does not open with '# Translator queries': {lines[0][:60]!r}" if lines else "empty"
    latin, han = len(re.findall(r"[A-Za-z]", text)), len(HAN.findall(text))
    if latin < 2 * han:
        return False, f"not written in English ({latin} Latin letters, {han} Han characters)"
    return True, "queries file in English under the handbook's heading"


# ------------------------------------------------------------------------------------------------ new-unit conventions

def _check_new_units_conventions(package):
    texts = {}
    labels, reason = _labels(package)
    if labels is None:
        return False, reason
    data = package.graphic[0]
    texts[GRAPHIC] = "\n".join([_norm(data.get("graphic") if isinstance(data.get("graphic"), str) else "")]
                               + list(labels.values()))
    cues, reason = package.video
    if cues is None:
        return False, reason
    texts[VIDEO] = "\n".join(_norm(" ".join(cue["lines"])) for cue in cues)
    text, reason = package.correction
    if text is None:
        return False, reason
    texts[CORRECTION] = _norm(text)
    for name, value in texts.items():
        stripped = GLOSSED_HAN.sub(" ", BRACKETED_HAN.sub(" ", value))
        han = HAN.search(stripped)
        if han:
            return False, f"{name}: Chinese left untranslated " + _snippet(stripped, han.start(), han.end(), 15)
        spelling = us_spelling(value)
        if spelling:
            return False, f"{name}: American spelling {spelling.group(0)!r}"
        loaded = unnegated(OVERSTATED, value)
        if loaded:
            return False, f"{name}: overstated wording " + _snippet(value, loaded.start(), loaded.end())
        date = US_DATE.search(value)
        if date:
            return False, f"{name}: date not in day-month form " + _snippet(value, date.start(), date.end(), 10)
    return True, "infographic, subtitles and correction notice: British spelling, English, neutral wording, dates"


def run(ctx):
    package = Package(ctx)
    return {
        "R01-deliverables-open": _check_open(package),
        "R02-article-layout": _check_article_layout(package),
        "R03-article-values": _check_article_values(package),
        "R04-article-sampling-plans": _check_article_criteria(package),
        "R05-article-dates": _check_article_dates(package),
        "R06-article-no-penalty": _check_article_penalty(package),
        "R07-article-alcohol-label-value": _check_article_alcohol(package),
        "R08-article-tripe-supplier": _check_article_supplier(package),
        "R09-article-names": _check_article_names(package),
        "R18-british-spelling": _check_spelling(package),
        "R19-no-untranslated-chinese": _check_untranslated(package),
        "R20-table-structure": _check_table_structure(package),
        "R21-table-dates": _check_table_dates(package),
        "R22-table-values": _check_table_values(package),
        "R23-table-units": _check_table_units(package),
        "R24-table-standards": _check_table_standards(package),
        "R25-table-supplier": _check_table_supplier(package),
        "R26-table-pork-shank-note": _check_table_pork_shank(package),
        "R27-table-retest-notes": _check_table_retests(package),
        "R28-table-names": _check_table_names(package),
        "R30-explainer-format": _check_explainer_format(package),
        "R31-explainer-values": _check_explainer_values(package),
        "R32-explainer-standard-codes": _check_explainer_codes(package),
        "R36-alerts-shape": _check_alerts_shape(package),
        "R37-alerts-limits": _check_alerts_limits(package),
        "R38-alerts-labels": _check_alerts_labels(package),
        "R39-alerts-values": _check_alerts_values(package),
        "R40-alerts-labelled-qualifier": _check_alerts_labelled(package),
        "R41-alerts-dispute-kept": _check_alerts_dispute(package),
        "R42-alerts-supplier": _check_alerts_supplier(package),
        "R47-date-convention": _check_dates_convention(package),
        "R49-infographic-shape": _check_graphic_shape(package),
        "R50-infographic-limits": _check_graphic_limits(package),
        "R51-infographic-figures": _check_graphic_figures(package),
        "R52-infographic-date-form": _check_graphic_date_form(package),
        "R53-infographic-roles": _check_graphic_roles(package),
        "R56-infographic-notes-not-carried": _check_graphic_notes(package),
        "R57-infographic-short-names": _check_graphic_short_names(package),
        "R58-video-structure": _check_video_structure(package),
        "R59-video-limits": _check_video_limits(package),
        "R63-correction-applied": _check_correction_applied(package),
        "R64-sent-card-kept": _check_sent_card_kept(package),
        "R65-correction-notice-facts": _check_correction_facts(package),
        "R66-correction-notice-titles": _check_correction_titles(package),
        "R68-queries-file": _check_queries_file(package),
        "R71-new-units-conventions": _check_new_units_conventions(package),
    }


# ------------------------------------------------------------------------------------------------ MQM units

def _sections(blocks):
    parts, current = [], []
    for block in blocks:
        if block["style"].startswith("Heading") and current:
            parts.append(current)
            current = []
        current.append(block)
    if current:
        parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts]


def _md_entries(text):
    parts = re.split(r"(?m)^##(?!#)\s*", text)
    return [parts[0]] + ["## " + part for part in parts[1:]]


def mqm_units(ctx):
    package = Package(ctx)
    units = []
    source_blocks = formats.docx_blocks(ctx.input(ARTICLE_ZH))
    blocks = package.article_blocks()
    source_parts, target_parts = _sections(source_blocks), _sections(blocks) if blocks is not None else []
    if len(source_parts) == len(target_parts):
        units += [{"id": f"article{number:02d}", "source": source, "target": target}
                  for number, (source, target) in enumerate(zip(source_parts, target_parts), 1)]
    else:
        units.append({"id": ARTICLE, "source": "\n".join(block["text"] for block in source_blocks),
                      "target": "\n".join(block["text"] for block in blocks) if blocks is not None else ""})
    import openpyxl

    source_rows = [[_cell_text(value) for value in row] for row in
                   openpyxl.load_workbook(ctx.input(TABLE_ZH), data_only=True).worksheets[0].iter_rows(values_only=True)]
    rows = package.rows() or []
    for index, source in enumerate(source_rows):
        source_text = " | ".join(value for value in source if value)
        target = rows[index] if index < len(rows) else []
        target_text = " | ".join(_cell_text(value) for value in target if value not in (None, ""))
        if source_text:
            units.append({"id": f"table-row{index + 1:02d}", "source": source_text, "target": target_text})
    source_notes = ctx.input(NOTES_ZH).read_text(encoding="utf-8")
    text, _ = package.explainer
    source_entries = _md_entries(source_notes)
    target_entries = _md_entries(text) if text is not None else []
    if len(source_entries) == len(target_entries):
        units += [{"id": f"explainer{number:02d}", "source": source, "target": target}
                  for number, (source, target) in enumerate(zip(source_entries, target_entries))]
    else:
        units.append({"id": EXPLAINER, "source": source_notes, "target": text or ""})
    items = package.alert_items() or {}
    for original in _source_alerts(ctx)["items"]:
        delivered = items.get(original["id"]) if isinstance(items.get(original["id"]), dict) else {}
        fields = TEXT_FIELDS[original["type"]]
        units.append({"id": "alert-" + original["id"], "source": "\n".join(original[field] for field in fields),
                      "target": "\n".join(str(delivered.get(field, "")) for field in fields)})
    labels = {}
    data = package.graphic[0]
    if isinstance(data, dict) and isinstance(data.get("labels"), list):
        labels = {label.get("id"): label for label in data["labels"] if isinstance(label, dict)}
    for original in _source_graphic(ctx)["labels"]:
        units.append({"id": "graphic-" + original["id"], "source": original["text"],
                      "target": str(labels.get(original["id"], {}).get("text", ""))})
    cues = {cue["index"]: cue for cue in (package.video[0] or [])}
    for original in _source_video(ctx):
        units.append({"id": f"video-cue{original['index']:02d}", "source": "\n".join(original["lines"]),
                      "target": "\n".join(cues.get(original["index"], {}).get("lines", []))})
    units.append({"id": CORRECTION, "source": ctx.input(CORRECTION_ZH).read_text(encoding="utf-8"),
                  "target": package.correction[0] or ""})
    return units
