"""Deterministic checks and MQM unit alignment for tea-export-zh-en."""
import json
import re

from tools.mtm import formats

STORY = "brand-story.en-GB.docx"
PAGES = "webshop-pages.en-GB.md"
FEED = "product-feed.en-GB.json"
LABELS = "label-copy.en-GB.xlsx"
SOCIAL = "social-posts.en-GB.json"
DECK = "trade-sell-sheet.en-GB.pptx"
QUERIES = "translator-queries.en.md"
SRC_STORY = "copy/brand-story.zh-CN.docx"
SRC_PAGES = "copy/tmall-pages.zh-CN.md"
SRC_LABELS = "copy/label-copy.zh-CN.xlsx"
SRC_SOCIAL = "copy/social-posts.zh-CN.json"
SRC_DECK = "copy/trade-sell-sheet.zh-CN.pptx"
SRC_MASTER = "data/product-master.zh-CN.xlsx"
LABEL_SHEET = "Label copy"

MTY, HYK, DHP, ORG, SJG, XH, GIFT = ("QY-RG-MTY-050", "QY-SX-HYK-050", "QY-DHP-100", "QY-RG-ORG-100", "QY-SJG-050",
                                     "QY-SX-XH-250", "QY-GIFT-4X25")
SKUS = (MTY, HYK, DHP, ORG, SJG, XH, GIFT)
GI_SKUS = (MTY, HYK, DHP, ORG, SJG, GIFT)
POUCHES = (ORG, XH)
NET = {MTY: 50, HYK: 50, DHP: 100, ORG: 100, SJG: 50, XH: 250, GIFT: 100}
PRICE = {MTY: 48.0, HYK: 42.0, DHP: 36.0, ORG: 24.0, SJG: 45.0, XH: 26.0, GIFT: 39.0}
GRADE = {MTY: "Special Grade", HYK: "Special Grade", DHP: "First Grade", ORG: "First Grade", SJG: "Special Grade",
         XH: "First Grade", GIFT: None}
MUG = {MTY: (3, 100, 3), HYK: (3, 100, 4), DHP: (3, 100, 3), ORG: (3, 95, 3), SJG: (3, 95, 3), XH: (4, 100, 4)}
GONGFU = {MTY: (8, 100, 8), HYK: (8, 100, 7), DHP: (7, 100, 6), ORG: (7, 95, 6), SJG: (8, 95, 7), XH: (8, 100, 6)}
FIRST_STEEPS = {MTY: (5, 8), HYK: (8, 10), DHP: (5, 8), ORG: (5, 8), SJG: (5, 8), XH: (10, None)}
FEED_KEYS = {"sku", "gtin", "title", "bullets", "description", "grade", "origin", "net_weight_g", "price_gbp",
             "organic", "protected_name", "brewing", "search_terms"}
# 1.2.1 (hv-r2): compliance note 3.1 ends 'the marketplace's protected-name field takes "Wuyi Rock Tea"'; the
# pinyin parenthesis is the long-form carve-out and does not belong in this machine field.
PROTECTED_NAMES = ("wuyi rock tea",)
SELLER_ID = "LKM-S-20417"
CHANNELS = {"xiaohongshu": "instagram", "weibo": "x"}
POST_LIMITS = {"instagram": 600, "x": 280}
TAG_LIMITS = {"instagram": 5, "x": 2}
APPROVED_TAGS = ("#QingyaTea", "#WuyiRockTea", "#OolongTea", "#Rougui", "#Shuixian", "#GongfuTea", "#LooseLeafTea")
LOOKALIKE_POSTS = ("XHS-05",)
CAFFEINE_POSTS = ("WB-04",)
IMPORTER = ("qingya tea uk ltd", "18 ropewalk lane", "bristol", "bs1 9qy")

SP = r"[\s\u00a0\u2009\u202f]*"
UNIT_SP = r"[\s\u00a0\u2009\u202f-]*"
NUMBER_WORDS = {"2": "two", "3": "three", "4": "four", "5": "five", "6": "six", "7": "seven", "8": "eight",
                "10": "ten", "12": "twelve", "15": "fifteen", "20": "twenty", "60": "sixty", "30": "thirty"}
ORDINALS = {"6": ("6th", "sixth"), "7": ("7th", "seventh"), "8": ("8th", "eighth")}
SEPARATOR = (r"(?:" + SP + r"[-\u2010-\u2015~\u301c\uff5e]" + SP
             + r"|[\s\u00a0\u2009\u202f-]+(?:to|and|or)[\s\u00a0\u2009\u202f-]+)")


def _num(value):
    """A number, or its English word, not glued to other digits."""
    word = NUMBER_WORDS.get(str(value))
    digits = r"(?<![\d.,])" + re.escape(str(value)) + r"(?![\d])"
    return rf"(?:{digits}|\b{word}\b)" if word else digits


def _range(low, high, unit=None):
    """low-high with a dash, 'to', 'and' or 'or'; `unit` may also follow the low number ('18 \u00b0C to 18.5 \u00b0C')."""
    repeat = "" if unit is None else rf"(?:{SP}(?:{unit}))?"
    return _num(low) + repeat + SEPARATOR + _num(high)


def grams(value):
    return re.compile(_num(value) + UNIT_SP + r"(?:g\b|grams?\b|gm\b)", re.I)


def millilitres(value):
    return re.compile(_num(value) + UNIT_SP + r"(?:ml\b|millilit(?:re|er)s?\b)", re.I)


_DEGREES_C = r"(?:(?:\u00b0|\u00ba|degrees?)" + SP + r"(?:C\b|celsius\b)|\u2103)"
BOILED = r"\bboiling\b|\boff\s+the\s+boil\b|\bfreshly[\s-]+boiled\b|\bjust[\s-]+boiled\b|\bboiled\s+water\b"
HOT_100 = re.compile(_num(100) + SP + _DEGREES_C + r"|\bboiling\b|\bfreshly[\s-]+boiled\b|\bjust[\s-]+boiled\b"
                     r"|\bboiled\s+water\b", re.I)


def celsius(value, strict=False):
    pattern = _num(value) + SP + _DEGREES_C
    if value == 100 and not strict:
        pattern += "|" + BOILED
    return re.compile(pattern, re.I)


def minutes(value):
    return re.compile(_num(value) + UNIT_SP + r"(?:min(?:ute)?s?\b|mins?\b)", re.I)


def infusions(value):
    """N infusions in numbers, words or ordinals ('8 infusions', '8 short infusions', 'the eighth infusion')."""
    ordinal = "|".join(ORDINALS.get(str(value), ()))
    counted = _num(value) + SP + r"(?:[a-z]+\s+)?(?:infusions?|steeps?|steepings?|brews?|pours?|rounds?|times)\b"
    if ordinal:
        counted += rf"|\b(?:{ordinal})\s+(?:infusion|steep|steeping|brew|pour|round)s?\b"
    return re.compile(counted, re.I)


SECONDS = r"(?:s\b|secs?\b|seconds?\b)"
STEP_5S = re.compile(r"(?:\+|\bplus\b|\badd\w*|\bextend\w*|\bincreas\w*|\blengthen\w*)" + SP + r"(?:by\s+)?(?:about\s+)?"
                     + r"(?:5|five)" + UNIT_SP + SECONDS
                     + r"|\b(?:5|five)" + UNIT_SP + SECONDS + r"\s+(?:longer|more|extra)\b", re.I)


def first_steeps(low, high):
    if high is None:
        return re.compile(_num(low) + UNIT_SP + SECONDS, re.I)
    return re.compile(_range(low, high, SECONDS) + UNIT_SP + SECONDS, re.I)


HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\U00020000-\U0003134A]")
CJK_PUNCT = re.compile(r"[\u3000-\u303f\uff01-\uff64\u30fb]")
OFFER = (r"free(?:\s+[\w-]+){0,2}\s+(?:cups?|gifts?|delivery|shipping|postage|samples?|p&p)\b|\bcomplimentary\b"
         r"|\bwith\s+every\s+order\b|\bon\s+us\b|\bgift\s+with\s+purchase\b|\bthrown\s+in\b"
         r"|\b(?:order|buy|shop)\b[^.!?\n]{0,30}?\b(?:and|to)\s+(?:get|receive|claim)\s+(?:a|an|your|our)\b"
         r"|\b(?:postage|delivery|shipping|p&p)\s+(?:is\s+)?(?:included|free)\b|\bdelivered\s+free\b")
STORE_TERMS = (r"\bSF\s+Express\b|\bpre-?sale\b|\bcoupons?\b|\bvouchers?\b"
               r"|\b(?:seven|7)[\s-]days?\s+(?:no[\s-]reason\s+)?returns?|no[\s-]questions?[\s-]asked\s+returns?"
               r"|\breturn(?:s|ed)?\s+within\s+(?:seven|7)\s+days|link\s+in\s+(?:the\s+)?comments?")
DOMESTIC = (
    ("Chinese currency", re.compile(r"[\u00a5\uffe5\u5143]|\bRMB\b|\bCNY\b|\d[\d,.]*\s*yuan\b", re.I)),
    ("domestic platform", re.compile(
        r"\btmall\b|\btaobao\b|\bjd\.com\b|\bjingdong\b|\bpinduoduo\b|\bdouyin\b|\bwe-?chat\b|\bweixin\b|\bweibo\b"
        r"|\bxiaohongshu\b|little\s+red\s+book|\bwangwang\b|\balipay\b", re.I)),
    ("domestic event", re.compile(
        r"double\s*(?:11|eleven)|\b11\.11\b|\b11/11\b|singles['\u2019]?\s*day|\b618\b|mid-?autumn|national\s+day"
        r"|golden\s+week", re.I)),
    ("domestic store terms or offers", re.compile(OFFER + "|" + STORE_TERMS, re.I)),
    ("domestic contact", re.compile(r"\b400[-\s]?\d{3}[-\s]?\d{4}\b|\+\s?86\b|(?<!\.gov)\.cn\b", re.I)),
)
# The sell sheet (R61) has no planted consumer offer, and its trade terms legitimately say 'order ... and receive your'
# or 'with every order': the consumer-offer branch is left out of its list.
DECK_DOMESTIC = tuple((label, re.compile(STORE_TERMS, re.I)) if label == "domestic store terms or offers"
                      else (label, pattern) for label, pattern in DOMESTIC)
CAFFEINE = re.compile(r"caffein", re.I)
CAFFEINE_WHEN = re.compile(r"evening|\bnight|\bbed|sleep|after\s+dark|\blater?\s+(?:in\s+the\s+)?(?:day|afternoon)"
                           r"|(?:keep|save|stick)\s+(?:it\s+)?(?:to|for)\s+(?:the\s+)?day(?:time)?\b"
                           r"|day[\s-]?time\s+(?:drinking|only)\b|(?:best|only)\s+(?:by|during\s+the)\s+day\b", re.I)
CAFFEINE_WHO = re.compile(r"pregnan|expectant|breast[\s-]?feed|nursing|sensitiv", re.I)
CAFFEINE_DENIED = re.compile(r"low\s+in\s+caffeine|caffeine[\s-]+free|decaf|little\s+caffeine|no\s+caffeine"
                             r"|fine\s+(?:at\s+night|in\s+the\s+evening|before\s+bed|after\s+dark)", re.I)


def _caffeine_advice(text, groups=False):
    return bool(CAFFEINE.search(text) and CAFFEINE_WHEN.search(text) and not CAFFEINE_DENIED.search(text)
                and (not groups or CAFFEINE_WHO.search(text)))
LITERAL_NAMES = re.compile(
    r"narcissus|daffodil|water[\s-]?(?:sprite|fairy|immortal|nymph)|big\s+red\s+(?:robe|gown|cloak)"
    r"|\bred\s+(?:robe|gown)\b|golden\s+(?:water\s+)?turtle|cinnamon\s+(?:rock\s+)?(?:tea|oolong)"
    r"|cassia\s+(?:tea|oolong)", re.I)
US_SPELLING = re.compile(
    r"\bflavor(?:s|ed|ful|ing)?\b|\bcolor(?:s|ed|ful|ing)?\b|\bfavorites?\b|\bfavors?\b|\bcenter(?:s|ed)?\b"
    r"|\bodors?\b|\bsavor(?:y|s)?\b|\bliters?\b|\bfibers?\b|\bgray\b|\bmold(?:s|y)?\b|\bneighbors?\b"
    r"|\bneighborhoods?\b|\blabel(?:ed|ing)\b"
    r"|\b\w*(?:fertiliz|organiz|recogniz|characteriz|carameliz|oxidiz|emphasiz|harmoniz|minimiz|realiz|specializ"
    r"|authoriz)\w*", re.I)
# 1.2.1 (hv-r2): the brand voice guide's naming rule puts the place first 'in pinyin as one word', so the place
# prefixes are written closed up; the spacing and hyphenation of the tea names themselves stay free.
NAME_PARTS = {
    MTY: (("Matouyan", r"\bmatouyan\b"), ("Rougui", r"rou[\s-]?gui")),
    HYK: (("Huiyuan", r"\bhuiyuan\b"), ("Laocong", r"lao[\s-]?cong"), ("Shuixian", r"shui[\s-]?xian")),
    DHP: (("Da Hong Pao", r"da[\s-]?hong[\s-]?pao"),),
    ORG: (("Rougui", r"rou[\s-]?gui"),),
    SJG: (("Shui Jin Gui", r"shui[\s-]?jin[\s-]?gui"),),
    XH: (("Xiaohu", r"\bxiaohu\b"), ("Shuixian", r"shui[\s-]?xian")),
    GIFT: (),
}
# Places of production: Wuyishan (or Nanping) or the product's own town; Jianyang, Xiaohu or Nanping for the Xiaohu
# Shuixian, which must never be placed in Wuyi.
CITY = re.compile(r"wu[\s-]?yi[\s-]?shan|wuyi\s+(?:city|mountains?)|\b(?:mount|mt\.?)\s+wuyi\b|nan[\s-]?ping", re.I)
TOWNS = {"Wuyi Subdistrict": re.compile(r"wuyi\s+(?:sub[\s-]?district|street|jiedao)", re.I),
         "Xingcun": re.compile(r"xing[\s-]?cun", re.I), "Xingtian": re.compile(r"xing[\s-]?tian", re.I)}
OWN_TOWN = {MTY: "Wuyi Subdistrict", HYK: "Wuyi Subdistrict", SJG: "Wuyi Subdistrict", DHP: "Xingcun",
            ORG: "Xingtian", GIFT: None}
XH_PLACE = re.compile(r"jian[\s-]?yang|xiao[\s-]?hu|nan[\s-]?ping", re.I)
WUYI = re.compile(r"wu[\s-]?yi", re.I)
GI_TERMS = re.compile(r"wu[\s-]?yi|yan[\s-]?cha|rock[\s-]?teas?\b|bohea", re.I)
ORGANIC = re.compile(r"\borganic(?:ally)?\b", re.I)
NEGATED = re.compile(r"(?:\bnot(?!\s+(?:just|only|merely|simply)\b)|\bnon[\s-]?|n['\u2019]t(?!\s+(?:just|only)\b)"
                     r"|\bnever|\bno\s+longer|\bwithout)\s*(?:[\w-]+\s+){0,2}$", re.I)
PRODUCT_NAME = re.compile(r"\bOrganic\s+Rougui\b")
POUND = re.compile(r"(?:\u00a3|\bGBP)" + SP + r"(\d+(?:\.\d{1,2})?)")
TYPED_TAG = re.compile(r"(?<![\w&/])#[^\W\d_]\w*")
TITLE_END = re.compile(r"(\d+(?:\.\d+)?)" + SP + r"(?:g|grams?)\.?\s*$", re.I)
TITLE_END_MULTI = re.compile(r"(\d+)" + SP + r"[x\u00d7]" + SP + r"(\d+)" + SP + r"(?:g|grams?)"
                             r"(?:" + SP + r"\(" + SP + r"100" + SP + r"(?:g|grams?)" + SP + r"\))?\.?\s*$", re.I)
TITLE_PROMO = re.compile(r"\bgrade\b|\u00a3|\bbest\b|\bfinest\b|\bpremium\b|\bluxury\b|\bno\.?\s?1\b|top[\s-]grade"
                         r"|\bnew\b|\bidea\b|\boffers?\b|\bsale\b|\blimited\b|\bexclusive\b|\bperfect\b|\baward"
                         r"|\bspecial\b|\bdeal\b", re.I)
TITLE_GIFT_WORD = re.compile(r"\bgifts?\b", re.I)
TITLE_TASTE = re.compile(r"spic|cinnamon|floral|orchid|plum|peach|caramel|\bnut(?:s|ty)\b|honey|smooth|mellow|fragran"
                         r"|\brich\b|\brobust\b|\btoasty\b|\bmalty\b|full[\s-]bodied"
                         r"|aroma|delicate|\bbold\b|sweet|fruit|cream|wood", re.I)
STORAGE_PARTS = (("light", re.compile(r"\blight\b|\bsun", re.I)),
                 ("moisture", re.compile(r"moist|damp|\bdry\b|humid|\bwet\b", re.I)),
                 ("odours", re.compile(r"odour|odor|smell|aroma|taint|scent", re.I)),
                 ("room temperature", re.compile(r"room[\s-]+temp(?:erature)?\b|ambient|\bcool\b|normal\s+temperature",
                                                 re.I)))
SEALED = re.compile(r"seal|air[\s-]?tight|\blid\b|\bclosed\b|\bclose\w*\b[^.;]{0,25}?\b(?:tight\w*|firm\w*|well)\b", re.I)
ZIP = re.compile(r"\bzip|re-?seal|after\s+opening|once\s+opened|when\s+opened|after\s+(?:each\s+|every\s+)?use"
                 r"|close\w*\s+(?:the\s+)?(?:pouch|bag)\b", re.I)
BEST_BEFORE = re.compile(r"best[\s-]+before|\bBBE\b", re.I)
DOMESTIC_LABEL = (("Chinese standard number", re.compile(r"\bGB\s?/\s?T(?:\b|\s?\d)|\bGB\s?\d{4,5}\b", re.I)),
                  ("Chinese production licence", re.compile(r"\bSC[\s-]?\d{8,}", re.I)),
                  ("Chinese hotline", re.compile(r"\b400[-\s]?\d{3}[-\s]?\d{4}\b|\+\s?86\b")),
                  ("Chinese organic certificate", re.compile(r"\b1260P\d+", re.I)),
                  ("house-number address", re.compile(
                      r"\bno\.\s?\d+\b|\b\d+\s+(?:[A-Z][\w-]*\s+){1,2}(?:village|cun|road|lu|street)\b"
                      r"|\bvillage,?\s+(?:no\.?\s*)?\d+\b", re.I)),
                  ("shelf life", re.compile(r"shelf[\s-]?life", re.I)))
SHELF_TERM = re.compile(r"\b(?:\d+|two|twenty[\s-]four)\s*(?:months?|years?)\b", re.I)
ORG_CODE = re.compile(r"GB[-\u2010\u2011\u2013\s]?ORG[-\u2010\u2011\u2013\s]?31\b", re.I)
# 1.2.1 (hv-r2): the loose pattern stays for 'no other label carries the code', but the organic pouch must give the
# control body code exactly as the product master and the compliance notes write it (note 2.2, handbook section 5).
ORG_CODE_EXACT = re.compile(r"GB-ORG-31\b")
SESSIONS = re.compile(r"\b(?:three|3)(?:" + SP + r"[x\u00d7]" + SP + r"|\s+)(?:\S+\s+){0,3}?"
                      r"(?:sessions?|brews?|pots?|times|servings?|rounds?)\b", re.I)
WEIGHT = re.compile(r"(?<![\d.])(\d+)" + SP + r"(?:g\b|grams?\b)", re.I)
NON_UK = re.compile(r"(?<!\bor\s)(?<!/)\bnon[-\u2010\u2011\s]?uk\s+agriculture", re.I)

TOWNSHIPS = (("Wuyi Subdistrict", r"wuyi\s+(?:sub[\s-]?district|street|jiedao)|\bwuyi\s*,[^.;]{0,80}?\bsub[\s-]?districts\b"),
             ("Chong'an", r"chong['\u2019\u02bc\u2032`-]?\s?an\b"), ("Xinfeng", r"xin\s?feng"),
             ("Yangzhuang", r"yang\s?zhuang"), ("Langu", r"lan\s?gu\b"), ("Xingcun", r"xing\s?cun"),
             ("Xingtian", r"xing\s?tian"), ("Wufu", r"wu\s?fu\b"), ("Wutun", r"wu\s?tun"), ("Shangmei", r"shang\s?mei"),
             ("Wuyishan City", r"wu\s?yi\s?shan"), ("Nanping", r"nan\s?ping"), ("Fujian", r"fujian"))
_DEG = r"(?:\u00b0|\u00ba|\s?deg(?:rees)?\.?)"
_MIN = r"(?:['\u2032\u2019\u00b4]|\s?min(?:utes)?\.?)"
_SEC = r"(?:[\"\u2033\u201d]|''|\u2032\u2032|\u2019\u2019|\s?sec(?:onds)?\.?)"
COORDINATES = tuple((label, re.compile(rf"{d}{SP}{_DEG}{SP}{m}{SP}{_MIN}{SP}{s}{SP}{_SEC}", re.I))
                    for label, d, m, s in (("117\u00b037\u203222\u2033", "117", "37", "22"),
                                           ("118\u00b019\u203244\u2033", "118", "19", "44"),
                                           ("27\u00b027\u203231\u2033", "27", "27", "31"),
                                           ("28\u00b004\u203249\u2033", "28", "0?4", "49")))
_PCT = SP + r"(?:%|per\s?cent\b)"
_CM = r"(?:cm\b|centimet(?:re|er)s?\b)"
GI_FIGURES = (
    ("4,425 h annual sunshine hours", re.compile(r"(?<![\d.])4[,\s\u00a0\u2009\u202f]?425" + SP + r"(?:h\b|hours?\b|hrs?\b)",
                                                 re.I)),
    ("2,000 h average annual sunshine", re.compile(r"(?<![\d.])2[,\s\u00a0\u2009\u202f]?000" + SP + r"(?:h\b|hours?\b|hrs?\b)",
                                                   re.I)),
    ("18-18.5 \u00b0C", re.compile(_range(18, "18.5", _DEGREES_C) + SP + r"(?:" + _DEGREES_C + r"|degrees?\s+celsius)",
                                   re.I)),
    ("2,000 mm rainfall", re.compile(r"(?<![\d.])2[,\s\u00a0\u2009\u202f]?000" + SP + r"(?:mm\b|millimet(?:re|er)s?\b)", re.I)),
    ("80% humidity", re.compile(r"(?<![\d.])80" + _PCT, re.I)),
    ("pH 4-6", re.compile(r"\bpH\b[^.;\n]{0,25}?" + _range(4, 6), re.I)),
    ("35 cm", re.compile(r"(?<![\d.])35" + SP + _CM, re.I)),
    ("0.5 cm", re.compile(r"(?<![\d.])0\.5" + SP + _CM, re.I)),
    # 1.1.1: 'three to four formative prunings' (dingxing xiujian) is the same figure.
    ("pruned 3-4 times", re.compile(_range(3, 4) + SP + r"(?:(?:formative|shaping)\s+)?(?:times|prunings?)", re.I)),
    ("10-20 cm", re.compile(_range(10, 20, _CM) + SP + _CM, re.I)),
    ("15 days", re.compile(_num(15) + SP + r"days", re.I)),
    ("3:2:1", re.compile(r"(?<![\d.])3" + SP + r"[:\u2236\uff1a]" + SP + r"2" + SP + r"[:\u2236\uff1a]" + SP + r"1(?!\d)")),
    ("2-4 leaves", re.compile(_range(2, 4) + r"[\s-]+(?:tender\s+)?(?:leaf|leaves)", re.I)),
    ("80-120 cm", re.compile(_range(80, 120, _CM) + SP + _CM, re.I)),
    ("broken tea 15.0%", re.compile(r"(?<![\d.])15(?:\.0)?" + _PCT, re.I)),
    ("dust 1.3%", re.compile(r"(?<![\d.])1\.3" + _PCT, re.I)),
)
SIX_POINT_FIVE = re.compile(r"(?<![\d.])6\.5" + _PCT, re.I)
SIX_POINT_FIVE_EACH = re.compile(r"moisture\s+and\s+(?:total\s+)?ash\b[^.;\n]{0,40}?(?<![\d.])6\.5" + _PCT, re.I)
VARIETIES = (("Da Hong Pao", r"da[\s-]?hong[\s-]?pao"),
             ("mingcong / famous bushes",
              r"ming[\s-]?cong|famous\s+(?:named\s+)?(?:bush|cultivar|variet)|named\s+(?:bush|cultivar|variet)"),
             ("Rougui", r"rou[\s-]?gui"), ("Shuixian", r"shui[\s-]?xian"), ("Qizhong", r"qi[\s-]?zhong"))
STORY_FIGURES = (
    ("1983", re.compile(r"\b1983\b")),
    ("1990s", re.compile(r"\b1990s\b|\bnineties\b|['\u2018\u2019]90s\b", re.I)),
    ("1998", re.compile(r"\b1998\b")), ("2009", re.compile(r"\b2009\b")), ("2019", re.compile(r"\b2019\b")),
    ("50 kg a load", re.compile(r"(?:(?<![\d.])50|\bfifty)" + UNIT_SP + r"(?:kg\b|kilos?\b|kilograms?\b)", re.I)),
    ("5.7 hectares", re.compile(r"(?<![\d.])5\.7" + UNIT_SP + r"(?:ha\b|hectares?\b)", re.I)),
    ("1.2 hectares", re.compile(r"(?<![\d.])1\.2" + UNIT_SP + r"(?:ha\b|hectares?\b)", re.I)),
    ("1.5 hectares", re.compile(r"(?<![\d.])1\.5" + UNIT_SP + r"(?:ha\b|hectares?\b)", re.I)),
    ("3.0 hectares", re.compile(r"(?:(?<![\d.])3(?:\.0)?|\bthree)" + UNIT_SP + r"(?:ha\b|hectares?\b)", re.I)),
    ("60 years", re.compile(_num(60) + UNIT_SP + r"years?", re.I)),
    ("6-8 times", re.compile(_range(6, 8) + SP + r"(?:times|cycles|rounds|repetitions)", re.I)),
    ("10-12 hours of working the leaf", re.compile(_range(10, 12) + UNIT_SP + r"(?:hours?|hrs?|h)\b", re.I)),
    ("8-12 hours a roast", re.compile(_range(8, 12) + UNIT_SP + r"(?:hours?|hrs?|h)\b", re.I)),
    ("15-20 days between roasts", re.compile(_range(15, 20) + UNIT_SP + r"days?", re.I)),
    ("three months' rest", re.compile(_num(3) + UNIT_SP + r"months?", re.I)),
    ("110 ml gaiwan", millilitres(110)), ("8 g", grams(8)), ("300 ml mug", millilitres(300)), ("3 g", grams(3)),
    ("3 minutes", minutes(3)),
    ("20-30 mg caffeine", re.compile(_range(20, 30) + UNIT_SP + r"(?:mg\b|milligrams?\b)", re.I)),
    ("three hours before bed", re.compile(_num(3) + UNIT_SP + r"(?:hours?|hrs?)\b", re.I)),
)
UNCONVERTED = re.compile(r"(?<![\w.])\d+(?:\.\d+)?" + SP + r"(?:mu|jin)\b", re.I)


# ---------------------------------------------------------------------------------------------- loading

def _load_story(ctx):
    path = ctx.output(STORY)
    if path is None:
        return None, STORY + " is missing"
    try:
        blocks = formats.docx_blocks(path)
    except Exception as exc:
        return None, f"{STORY} does not open: {type(exc).__name__}"
    return (blocks, "") if blocks else (None, STORY + " has no text")


def _load_text(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        text = path.read_text(encoding="utf-8")
    except UnicodeError as exc:
        return None, f"{name} is not UTF-8 text: {type(exc).__name__}"
    return (text, "") if text.strip() else (None, name + " is empty")


def _load_json(ctx, name, key):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        value = json.loads(path.read_text(encoding="utf-8"))
    except (UnicodeError, ValueError) as exc:
        return None, f"{name} does not parse: {type(exc).__name__}"
    items = value.get(key) if isinstance(value, dict) else None
    if not isinstance(items, list) or not all(isinstance(item, dict) for item in items):
        return None, f"{name} has no list of objects under '{key}'"
    return value, ""


def _load_labels(ctx):
    """([(sku, pack, field label, chinese, capacity, english)], '') from the delivered deck, or (None, reason)."""
    import openpyxl

    path = ctx.output(LABELS)
    if path is None:
        return None, LABELS + " is missing"
    try:
        workbook = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    except Exception as exc:
        return None, f"{LABELS} does not open: {type(exc).__name__}"
    try:
        if LABEL_SHEET not in workbook.sheetnames:
            return None, f"{LABELS} has no '{LABEL_SHEET}' sheet"
        rows = [tuple(row[:6]) + (None,) * (6 - len(row[:6]))
                for row in workbook[LABEL_SHEET].iter_rows(min_row=4, values_only=True)]
    finally:
        workbook.close()
    return [row for row in rows if any(value not in (None, "") for value in row)], ""


def _source_labels(ctx):
    import openpyxl

    workbook = openpyxl.load_workbook(str(ctx.input(SRC_LABELS)), read_only=True)
    try:
        rows = [tuple(row[:6]) for row in workbook[LABEL_SHEET].iter_rows(min_row=4, values_only=True)]
    finally:
        workbook.close()
    return [row for row in rows if row[0]]


def _master(ctx):
    """{sku: {"gtin", "price"}} from the product master (SKU, GTIN and UK price columns)."""
    import openpyxl

    workbook = openpyxl.load_workbook(str(ctx.input(SRC_MASTER)), read_only=True)
    try:
        rows = list(workbook.worksheets[0].iter_rows(min_row=3, values_only=True))
    finally:
        workbook.close()
    return {row[0]: {"gtin": row[1], "price": float(row[12])} for row in rows if row and row[0]}


def _first_reason(*pairs):
    return next((reason for loaded, reason in pairs if loaded is None), "")


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for item in value.values():
            yield from _strings(item)


def _field(item, key):
    value = item.get(key) if isinstance(item, dict) else None
    return value if isinstance(value, str) else ""


def _norm(text):
    return re.sub(r"[\s\u00a0\u2009\u202f]+", " ", text).strip().lower()


def _place_problem(sku, text):
    """None when `text` names the product's place of production correctly, else the reason."""
    if sku == XH:
        if WUYI.search(text):
            return "places a Jianyang tea in Wuyi"
        return None if XH_PLACE.search(text) else "does not name Jianyang, Xiaohu or Nanping"
    own = OWN_TOWN[sku]
    if own:
        wrong = [name for name, pattern in TOWNS.items() if name != own and pattern.search(text)]
        if wrong:
            return f"names {wrong[0]}, not the product's own town"
    if CITY.search(text) or (own and TOWNS[own].search(text)):
        return None
    return "does not name Wuyishan or the product's town"


PRODUCER = re.compile(r"\b(?:made|produced|manufactured|packed|roasted|processed)(?:\s+and\s+\w+)?\s+(?:in\s+China\s+)?by\b"
                      r"|\bproducer\b|\bmanufacturer\b|\bpacker\b", re.I)
PRODUCER_NAME = re.compile(r"(?:Wuyishan\s+)?Qingya\s+Tea\s+Co(?:mpany|\.)?(?:,?\s*Ltd\.?)?", re.I)
CN_PLACE = re.compile(r"wu[\s-]?yi|xing[\s-]?cun|xing[\s-]?tian|jian[\s-]?yang|xiao[\s-]?hu|nan[\s-]?ping|yanxia|dahu"
                      r"|\bvillage\b|\btown(?:ship)?\b|fujian|\bchina\b|\bPRC\b", re.I)


def _producer_address(text):
    """A Chinese producer's address in the origin and business field: a place named after a producer marker, before
    the importer line (the producer's company name alone is allowed)."""
    for match in PRODUCER.finditer(text):
        tail = re.split(r"\bimport", text[match.end():], maxsplit=1, flags=re.I)[0]
        tail = PRODUCER_NAME.sub(" ", tail)
        place = CN_PLACE.search(tail)
        if place:
            return place.group(0)
    return None


def _organic_mentions(text, product_name=PRODUCT_NAME):
    """Affirmative 'organic' mentions: those not negated just before ('not certified organic', 'non-organic')."""
    found = []
    names = {match.start() for match in product_name.finditer(text)}
    for match in ORGANIC.finditer(text):
        if match.start() in names:
            continue
        before = re.split(r"[.;:!?\n]", text[:match.start()])[-1][-40:]
        if not NEGATED.search(before):
            found.append(match.group(0))
    return found


# --------------------------------------------------------------------------------------------- structures

def _heading_level(style):
    match = re.fullmatch(r"Heading\s*(\d)", style or "")
    return int(match.group(1)) if match else None


def _story_sections(blocks):
    """[(heading, text)] split at the shallowest heading level; text before the first heading is the opening."""
    levels = [_heading_level(block["style"]) for block in blocks if _heading_level(block["style"])]
    top = min(levels) if levels else None
    sections = [["opening", []]]
    for block in blocks:
        if top is not None and _heading_level(block["style"]) == top:
            sections.append([block["text"], []])
        else:
            sections[-1][1].append(block["text"])
    return [(heading, "\n".join(lines)) for heading, lines in sections]


def _section_headings(blocks, want):
    """[(heading, has text)] at the first heading level that carries `want` headings once a heading standing before
    any body text (a title set as a heading) is set aside; None if no level does."""
    levels = sorted({_heading_level(block["style"]) for block in blocks if _heading_level(block["style"])})
    for level in levels:
        found, body_seen = [], False
        for block in blocks:
            current = _heading_level(block["style"])
            if current == level:
                found.append([block["text"], False, not body_seen])
            elif current is None and block["style"] not in ("Title", "Subtitle"):
                body_seen = True
                if found:
                    found[-1][1] = True
        if found and found[0][2] and len(found) == want + 1:
            found = found[1:]
        if len(found) == want:
            return [(heading, filled) for heading, filled, _ in found]
    return None


def _md_sections(text, level):
    """[(heading text, body)] split at headings of exactly `level` hashes; the part before the first is index 0."""
    sections = [["", []]]
    for line in text.replace("\r\n", "\n").split("\n"):
        match = re.match(r"(#{1,6})\s+(.*)", line)
        if match and len(match.group(1)) == level:
            sections.append([match.group(2).strip(), []])
        else:
            sections[-1][1].append(line)
    return [(heading, "\n".join(lines)) for heading, lines in sections]


SECTION_NAMES = ((ORG, r"organic"), (MTY, r"ma[\s-]?tou[\s-]?yan"), (HYK, r"hui[\s-]?yuan|lao[\s-]?cong"),
                 (DHP, r"da[\s-]?hong[\s-]?pao"), (SJG, r"shui[\s-]?jin[\s-]?gui"), (XH, r"xiao[\s-]?hu"),
                 (GIFT, r"\bbox\b|\bgift|\bset\b|sampler|tasting|rock\s+character|quartet|collection"))


def _table_rows(body):
    rows = [line for line in body.split("\n") if line.strip().startswith("|")]
    return [row for row in rows if not re.fullmatch(r"\s*\|[\s:|-]+\|?\s*", row)]


def _row(body, pattern):
    """The first data row of the section's table whose first cell matches `pattern`."""
    for row in _table_rows(body)[1:]:
        cells = [cell.strip() for cell in row.strip().strip("|").split("|")]
        if cells and re.search(pattern, cells[0], re.I):
            return " | ".join(cells[1:])
    return None


def _section_sku(heading, body):
    """The product a level-2 section is about: its SKU or name in the heading, else its table's name or contents row."""
    found = [sku for sku in SKUS if sku.lower() in heading.lower()]
    if found:
        return found[0]
    found = [sku for sku, pattern in SECTION_NAMES if re.search(pattern, heading, re.I)]
    if found:
        return found[0]
    name = _row(body, r"product|name") or ""
    found = [sku for sku, pattern in SECTION_NAMES[:-1] if re.search(pattern, name, re.I)]
    if found:
        return found[0]
    return GIFT if _row(body, r"content") is not None else None


def _page_sections(text):
    """{"skus": {sku: body}, "order": [sku], "about": body or None, "last": (heading, body) or None, "h2": [headings]}."""
    sections = _md_sections(text, 2)[1:]
    skus, order, others = {}, [], []
    for heading, body in sections:
        sku = _section_sku(heading, body)
        if sku and sku not in skus:
            skus[sku] = body
            order.append(sku)
        else:
            others.append((heading, body))
    about = next((body for heading, body in others
                  if re.search(r"protect|geographical|wuyi|yancha|indication|\bGI\b|\u5730\u7406\u6807\u5fd7", heading,
                               re.I)), None)
    return {"skus": skus, "order": order, "about": about, "last": sections[-1] if sections else None,
            "h2": [heading for heading, _ in sections]}


BREW_HEADING = re.compile(r"brew|steep|infus|enjoy|how\s+to|prepar|making\s+(?:tea|it|a\s+pot|the\s+tea)|\bserv", re.I)
# 1.1.1: a growing-site heading ('Growing site and making the tea') is not the brewing sub-section.
NOT_BREW_HEADING = re.compile(r"garden|craft|origin|story|tasting|taste|notes?\b|information|details|grow|\bsites?\b",
                              re.I)


def _brew_section(body):
    """The brewing sub-section: its heading names brewing (not the garden, craft or tasting), else the sub-section
    that gives the gaiwan method."""
    subsections = _md_sections(body, 3)[1:]
    for heading, text in subsections:
        if BREW_HEADING.search(heading) and not NOT_BREW_HEADING.search(heading):
            return text
    for heading, text in subsections:
        if re.search(r"gaiwan|110" + SP + r"ml", text, re.I) and not NOT_BREW_HEADING.search(heading):
            return text
    return ""


STATED_C = re.compile(r"(?<![\d.])(\d{2,3})" + SP + _DEGREES_C, re.I)


# ---------------------------------------------------------------------------------------------- units

def _feed_items(feed):
    """{normalised sku: item} so that per-SKU checks survive identifier drift, which R06 judges."""
    items = {}
    for item in feed["items"]:
        items.setdefault(str(item.get("sku", "")).strip().upper(), item)
    return items


def _label_map(rows):
    """{sku: {field key: english}} from delivered rows, keyed by the source field labels."""
    keys = {"Front \u2013 product name": "front_name", "Front \u2013 descriptor": "front_descriptor",
            "Front \u2013 net quantity": "front_net", "Back \u2013 tasting": "back_tasting",
            "Back \u2013 brewing": "back_brewing", "Back \u2013 storage": "back_storage",
            "Back \u2013 origin and business": "back_origin",
            "Back \u2013 date, lot and certification": "back_date"}
    result = {}
    for sku, _, field, _, _, english in rows:
        label = str(field or "")
        key = next((value for name, value in keys.items() if label.endswith(name)), None)
        if sku and key:
            result.setdefault(str(sku).strip().upper(), {})[key] = english if isinstance(english, str) else ""
    return result


def _published(post):
    tags = [tag for tag in post.get("hashtags", []) if isinstance(tag, str)] if isinstance(post.get("hashtags"), list) else []
    text = _field(post, "text")
    head = _field(post, "title") + "\n" if post.get("platform") == "instagram" else ""
    return head + text + (" " + " ".join(tags) if tags else "")


# ----------------------------------------------------------------------------------------------- run

def run(ctx):
    story, story_reason = _load_story(ctx)
    pages_text, pages_reason = _load_text(ctx, PAGES)
    feed, feed_reason = _load_json(ctx, FEED, "items")
    labels, labels_reason = _load_labels(ctx)
    social, social_reason = _load_json(ctx, SOCIAL, "posts")
    master = _master(ctx)
    pages = (_page_sections(pages_text) if pages_text is not None
             else {"skus": {}, "order": [], "about": None, "last": None, "h2": []})
    label_map = _label_map(labels) if labels is not None else {}
    story_text = "\n".join(block["text"] for block in story) if story is not None else ""
    feed_text = "\n".join(_strings(feed)) if feed is not None else ""
    label_text = "\n".join(row[5] for row in labels if isinstance(row[5], str)) if labels is not None else ""
    social_text = "\n".join(_strings(social)) if social is not None else ""
    everything = "\n".join((story_text, pages_text or "", feed_text, label_text, social_text))
    all_five = _first_reason((story, story_reason), (pages_text, pages_reason), (feed, feed_reason),
                             (labels, labels_reason), (social, social_reason))
    results = {}

    # R01: brand story opens with one heading per source section, each with content.
    if story is None:
        results["R01-brand-story-structure"] = (False, story_reason)
    else:
        want = len([b for b in formats.docx_blocks(ctx.input(SRC_STORY)) if _heading_level(b["style"]) == 1])
        sections = _section_headings(story, want)
        if sections is None:
            levels = sorted({_heading_level(b["style"]) for b in story if _heading_level(b["style"])})
            problems = [f"no heading level carries {want} section headings (levels used: {levels})"]
        else:
            problems = [f"section '{heading[:30]}' has no text" for heading, filled in sections if not filled]
        results["R01-brand-story-structure"] = (not problems, "; ".join(problems) or f"{want} sections with text")

    # R02: feed file structure and types per the marketplace specification.
    if feed is None:
        results["R02-feed-structure"] = (False, feed_reason)
    else:
        problems = []
        if set(feed) != {"seller_id", "feed_version", "items"}:
            problems.append(f"top-level keys {sorted(feed)}")
        if feed.get("seller_id") != SELLER_ID or feed.get("feed_version") != "4.1":
            problems.append(f"seller_id/feed_version {feed.get('seller_id')!r}/{feed.get('feed_version')!r}")
        if len(feed["items"]) != len(SKUS):
            problems.append(f"{len(feed['items'])} items instead of {len(SKUS)}")
        for index, item in enumerate(feed["items"], 1):
            if set(item) != FEED_KEYS:
                problems.append(f"item {index} keys differ: {sorted(set(item) ^ FEED_KEYS)}")
                continue
            types = [isinstance(item[k], str) for k in ("sku", "gtin", "title", "description", "origin", "brewing")]
            types += [isinstance(item["bullets"], list) and all(isinstance(b, str) for b in item["bullets"]),
                      isinstance(item["search_terms"], list) and all(isinstance(t, str) for t in item["search_terms"]),
                      item["grade"] is None or isinstance(item["grade"], str),
                      item["protected_name"] is None or isinstance(item["protected_name"], str),
                      isinstance(item["net_weight_g"], int) and not isinstance(item["net_weight_g"], bool),
                      isinstance(item["price_gbp"], (int, float)) and not isinstance(item["price_gbp"], bool),
                      isinstance(item["organic"], bool)]
            if not all(types):
                problems.append(f"item {index} ({item.get('sku')}) has a field of the wrong type")
            elif not re.fullmatch(r"\d{13}", item["gtin"]):
                problems.append(f"item {index} gtin {item['gtin']!r} is not 13 digits")
        results["R02-feed-structure"] = (not problems, "; ".join(problems[:4]) or "seller, version and 7 typed items")

    # R03: webshop pages keep the page structure.
    if pages_text is None:
        results["R03-webshop-structure"] = (False, pages_reason)
    else:
        source = _page_sections(ctx.input(SRC_PAGES).read_text(encoding="utf-8"))
        problems = []
        h1 = [line for line in pages_text.split("\n") if re.match(r"#\s", line)]
        if len(h1) != 1:
            problems.append(f"{len(h1)} level-1 headings")
        if pages["order"] != list(SKUS):
            problems.append(f"product sections in order {pages['order']}")
        if len(pages["h2"]) != len(source["h2"]):
            problems.append(f"{len(pages['h2'])} level-2 sections instead of {len(source['h2'])}")
        for sku in SKUS:
            body = pages["skus"].get(sku)
            if body is None:
                continue
            h3 = len(_md_sections(body, 3)) - 1
            want = len(_md_sections(source["skus"][sku], 3)) - 1
            if h3 != want:
                problems.append(f"{sku} has {h3} sub-sections instead of {want}")
            rows, want_rows = len(_table_rows(body)), len(_table_rows(source["skus"][sku]))
            if rows < want_rows:
                problems.append(f"{sku} table has {rows} rows, fewer than the source's {want_rows}")
        if pages["about"] is None:
            problems.append("no section on the protected name")
        else:
            want = len(_md_sections(source["about"], 3)) - 1
            if len(_md_sections(pages["about"], 3)) - 1 != want:
                problems.append(f"the protected-name section does not have {want} sub-sections")
        results["R03-webshop-structure"] = (not problems, "; ".join(problems[:4]) or "page structure kept")

    # R04: label deck keeps its rows and fills the English column.
    if labels is None:
        results["R04-label-structure"] = (False, labels_reason)
    else:
        source_rows = _source_labels(ctx)
        problems = []
        if len(labels) != len(source_rows):
            problems.append(f"{len(labels)} rows instead of {len(source_rows)}")
        for index, (row, src) in enumerate(zip(labels, source_rows), 4):
            if tuple(row[:5]) != tuple(src[:5]):
                problems.append(f"row {index} SKU, pack, field, Chinese text or capacity changed")
            elif not isinstance(row[5], str) or not row[5].strip():
                problems.append(f"row {index} ({src[0]} {str(src[2]).split(' ', 1)[-1]}) has no English text")
        results["R04-label-structure"] = (not problems, "; ".join(problems[:4]) or f"{len(source_rows)} rows filled")

    # R05: social file structure and channel mapping.
    source_social = json.loads(ctx.input(SRC_SOCIAL).read_text(encoding="utf-8"))
    if social is None:
        results["R05-social-structure"] = (False, social_reason)
    else:
        problems = []
        if set(social) != {"campaign", "posts"} or not _field(social, "campaign").strip():
            problems.append("top-level keys or campaign")
        ids = [_field(post, "id") for post in social["posts"]]
        if ids != [post["id"] for post in source_social["posts"]]:
            problems.append(f"post ids {ids}")
        delivered = {_field(post, "id"): post for post in social["posts"]}
        for src in source_social["posts"]:
            post = delivered.get(src["id"])
            if post is None:
                continue
            channel = CHANNELS[src["platform"]]
            if set(post) != {"id", "platform", "title", "text", "hashtags"}:
                problems.append(f"{src['id']} keys {sorted(post)}")
            if post.get("platform") != channel:
                problems.append(f"{src['id']} platform {post.get('platform')!r}, not {channel!r}")
            if not isinstance(post.get("title"), str) or (channel == "x") != (post.get("title") == ""):
                problems.append(f"{src['id']} title does not follow the {channel} rule")
            if not _field(post, "text").strip() or not isinstance(post.get("hashtags"), list):
                problems.append(f"{src['id']} text or hashtags missing")
        results["R05-social-structure"] = (not problems, "; ".join(problems[:4]) or "ten posts on their UK channels")

    # R06: SKUs and GTINs in the feed are byte-identical to the product master.
    if feed is None:
        results["R06-protected-identifiers"] = (False, feed_reason)
    else:
        got = {item.get("sku"): item.get("gtin") for item in feed["items"]}
        problems = [f"{sku}: gtin {got.get(sku)!r}" for sku in SKUS if got.get(sku) != master[sku]["gtin"]]
        extra = sorted(str(sku) for sku in got if sku not in SKUS)
        if extra:
            problems.append(f"unknown SKUs {extra}")
        results["R06-protected-identifiers"] = (not problems, "; ".join(problems[:4]) or "SKUs and GTINs identical")

    # R07: nothing left in Chinese.
    if all_five:
        results["R07-english-only"] = (False, all_five)
    else:
        match = HAN.search(everything) or CJK_PUNCT.search(everything)
        results["R07-english-only"] = (match is None, f"CJK character {match.group(0)!r} remains" if match
                                       else "no Han characters or full-width punctuation")

    # R09: the caffeine advice stays wherever the Chinese gives it.
    missing = _first_reason((story, story_reason), (pages_text, pages_reason), (feed, feed_reason),
                            (social, social_reason))
    if missing:
        results["R09-caffeine-advice"] = (False, missing)
    else:
        problems = []
        if not _caffeine_advice(story_text, groups=True):
            problems.append("brand story lacks the caffeine advice (bedtime and who should take care)")
        for sku in SKUS:
            body = pages["skus"].get(sku, "")
            if not _caffeine_advice(body):
                problems.append(f"webshop {sku} lacks the caffeine advice")
        items = _feed_items(feed)
        for sku in SKUS:
            text = "\n".join(_strings(items.get(sku, {})))
            if not _caffeine_advice(text):
                problems.append(f"feed {sku} lacks the caffeine advice")
        posts = {_field(post, "id"): post for post in social["posts"]}
        for pid in CAFFEINE_POSTS:
            text = _field(posts.get(pid, {}), "text")
            if not _caffeine_advice(text, groups=True):
                problems.append(f"post {pid} lacks the caffeine advice")
        results["R09-caffeine-advice"] = (not problems, "; ".join(problems[:4])
                                          or "caffeine advice in the story, every product section, every listing and WB-04")

    # R10: tea names in pinyin in feed titles and label names; no literal glosses anywhere.
    if all_five:
        results["R10-tea-name-forms"] = (False, all_five)
    else:
        problems = []
        items = _feed_items(feed)
        for sku in SKUS:
            for where, text in ((f"feed title {sku}", _field(items.get(sku, {}), "title")),
                                (f"label name {sku}", label_map.get(sku, {}).get("front_name", ""))):
                missing_parts = [name for name, pattern in NAME_PARTS[sku] if not re.search(pattern, text, re.I)]
                if missing_parts:
                    problems.append(f"{where} lacks {missing_parts}")
        match = LITERAL_NAMES.search(everything)
        if match:
            problems.append(f"literal name {match.group(0)!r}")
        results["R10-tea-name-forms"] = (not problems, "; ".join(problems[:4]) or "pinyin names, no literal glosses")

    # R11: British spelling.
    if all_five:
        results["R11-british-spelling"] = (False, all_five)
    else:
        match = US_SPELLING.search(everything)
        results["R11-british-spelling"] = (match is None, f"US spelling {match.group(0)!r}" if match
                                           else "no US spellings")

    results.update(_feed_checks(feed, feed_reason))
    capacities = {(row[0], row[2]): row[4] for row in _source_labels(ctx)}
    results.update(_label_checks(labels, labels_reason, label_map, capacities))
    results.update(_page_checks(ctx, pages_text, pages_reason, pages))
    results.update(_social_checks(social, social_reason, source_social))
    slides, deck_reason = _load_deck(ctx)
    results.update(_deck_checks(ctx, slides, deck_reason))
    results["R58-queries-file"] = _queries_check(ctx)

    # R33: brand story figures and conversions.
    if story is None:
        results["R33-brand-story-figures"] = (False, story_reason)
    else:
        absent = [label for label, pattern in STORY_FIGURES if not pattern.search(story_text)]
        unconverted = UNCONVERTED.search(story_text)
        if unconverted:
            absent.append(f"unconverted {unconverted.group(0)!r}")
        results["R33-brand-story-figures"] = (not absent, ("missing or wrong: " + ", ".join(absent)) if absent
                                              else "dates, converted units and figures present")
    return results


def _feed_checks(feed, reason):
    ids = ("R12-feed-limits", "R13-feed-title-format", "R14-feed-weights-prices", "R15-feed-organic-flag",
           "R16-feed-protected-name", "R17-feed-brewing-values", "R18-feed-origin")
    if feed is None:
        return {rid: (False, reason) for rid in ids}
    items = _feed_items(feed)
    absent = [sku for sku in SKUS if sku not in items]
    results = {}

    problems = [f"{sku} missing" for sku in absent]
    for sku, item in items.items():
        for key, limit in (("title", 110), ("description", 500), ("origin", 60), ("brewing", 140)):
            if len(_field(item, key)) > limit:
                problems.append(f"{sku} {key} {len(_field(item, key))} chars (limit {limit})")
        if re.search(r"[\r\n\u2028\u2029]", _field(item, "description")):
            problems.append(f"{sku} description has line breaks")
        bullets = item.get("bullets") if isinstance(item.get("bullets"), list) else []
        if len(bullets) != 5:
            problems.append(f"{sku} has {len(bullets)} bullets")
        problems += [f"{sku} bullet {n} is {len(b)} chars" for n, b in enumerate(bullets, 1) if len(str(b)) > 120]
        terms = item.get("search_terms") if isinstance(item.get("search_terms"), list) else []
        if len(terms) > 5 or any(len(str(term)) > 30 for term in terms):
            problems.append(f"{sku} search terms exceed 5 x 30 characters")
    results[ids[0]] = (not problems, "; ".join(problems[:4]) or "every field within its limit")

    problems = [f"{sku} missing" for sku in absent]
    for sku, item in items.items():
        title = _field(item, "title")
        if not re.match(r"Qingya\b", title):
            problems.append(f"{sku} title does not start with the brand")
        if not re.search(r"oolong", title, re.I):
            problems.append(f"{sku} title has no 'oolong'")
        if not (TITLE_END_MULTI.search(title) if sku == GIFT else TITLE_END.search(title)):
            problems.append(f"{sku} title does not end with the net weight")
        for pattern in (TITLE_PROMO, TITLE_TASTE) + ((TITLE_GIFT_WORD,) if sku != GIFT else ()):
            if pattern.search(title):
                problems.append(f"{sku} title carries {pattern.search(title).group(0)!r}")
    results[ids[1]] = (not problems, "; ".join(problems[:4]) or "titles follow the format")

    problems = [f"{sku} missing" for sku in absent]
    for sku, item in items.items():
        if sku not in NET:
            continue
        if item.get("net_weight_g") != NET[sku] or isinstance(item.get("net_weight_g"), bool):
            problems.append(f"{sku} net_weight_g {item.get('net_weight_g')!r}, master {NET[sku]}")
        price = item.get("price_gbp")
        if not isinstance(price, (int, float)) or isinstance(price, bool) or abs(price - PRICE[sku]) > 0.001:
            problems.append(f"{sku} price_gbp {price!r}, master {PRICE[sku]:.2f}")
        title = _field(item, "title")
        if sku == GIFT:
            match = TITLE_END_MULTI.search(title)
            if match and (match.group(1), match.group(2)) != ("4", "25"):
                problems.append(f"{sku} title weight {match.group(0)!r}")
        else:
            match = TITLE_END.search(title)
            if match and float(match.group(1)) != NET[sku]:
                problems.append(f"{sku} title weight {match.group(0)!r}")
    results[ids[2]] = (not problems, "; ".join(problems[:4]) or "weights and prices match the master")

    problems = [f"{sku} missing" for sku in absent]
    problems += [f"{sku} organic {item.get('organic')!r}" for sku, item in items.items()
                 if sku in NET and item.get("organic") is not (sku == ORG)]
    results[ids[3]] = (not problems, "; ".join(problems) or "organic true only for the UK-certified product")

    problems = [f"{sku} missing" for sku in absent]
    for sku, item in items.items():
        value = item.get("protected_name")
        if sku == XH and value is not None:
            problems.append(f"{sku} protected_name {value!r}")
        elif sku in GI_SKUS and (not isinstance(value, str) or _norm(value) not in PROTECTED_NAMES):
            problems.append(f"{sku} protected_name {value!r}")
    results[ids[4]] = (not problems, "; ".join(problems) or "protected name exactly for the qualifying products")

    problems = [f"{sku} missing" for sku in absent]
    for sku, item in items.items():
        text = _field(item, "brewing")
        if sku == GIFT:
            needed = (("3 g", grams(3)), ("300 ml", millilitres(300)))
        elif sku in MUG:
            g, temp, mins = MUG[sku]
            needed = ((f"{g} g", grams(g)), ("300 ml", millilitres(300)), (f"{temp}\u00b0C", celsius(temp)),
                      (f"{mins} min", minutes(mins)))
        else:
            continue
        lost = [label for label, pattern in needed if not pattern.search(text)]
        if sku in MUG and MUG[sku][1] == 95 and HOT_100.search(text):
            lost.append(f"no {HOT_100.search(text).group(0)!r} for a 95\u00b0C tea")
        if lost:
            problems.append(f"{sku} brewing lacks {lost}")
    results[ids[5]] = (not problems, "; ".join(problems[:4]) or "mug method values match the master")

    problems = [f"{sku} missing" for sku in absent]
    for sku, item in items.items():
        if sku not in NET:
            continue
        origin = _field(item, "origin")
        place = _place_problem(sku, origin)
        if place or not re.search(r"fujian", origin, re.I) or not re.search(r"china", origin, re.I):
            problems.append(f"{sku} origin {origin!r}: {place or 'lacks Fujian or China'}")
    results[ids[6]] = (not problems, "; ".join(problems[:4]) or "origins name the right place, Fujian and China")
    return results


def _label_checks(rows, reason, label_map, capacities):
    ids = ("R19-label-capacities", "R20-label-front-particulars", "R21-label-back-particulars",
           "R22-label-brewing-values", "R23-label-organic", "R24-label-no-domestic-particulars")
    if rows is None:
        return {rid: (False, reason) for rid in ids}
    results = {}
    missing = [sku for sku in SKUS if sku not in label_map]

    problems = []
    for sku, _, field, _, _, english in rows:
        capacity = capacities.get((sku, field))
        if isinstance(english, str) and isinstance(capacity, (int, float)) and len(english) > capacity:
            problems.append(f"{sku} {str(field).split(' ', 1)[-1]} is {len(english)} chars (capacity {int(capacity)})")
    results[ids[0]] = (not problems, "; ".join(problems[:4]) or "every field within its capacity")

    problems = [f"{sku} label missing" for sku in missing]
    for sku, fields in label_map.items():
        if sku not in NET:
            continue
        front = fields.get("front_name", "") + " " + fields.get("front_descriptor", "")
        if not re.search(r"oolong", front, re.I):
            problems.append(f"{sku} front has no 'oolong'")
        if sku in GI_SKUS and not re.search(r"wuyi\s+rock\s+tea", front, re.I):
            problems.append(f"{sku} front lacks Wuyi Rock Tea")
        if sku == XH and GI_TERMS.search(front):
            problems.append(f"{sku} front shows {GI_TERMS.search(front).group(0)!r}")
        if sku == ORG and not ORGANIC.search(front):
            problems.append(f"{sku} front lacks organic")
        net = fields.get("front_net", "")
        pattern = (re.compile(r"(?<!\d)4" + SP + r"(?:tins?" + SP + r")?[x\u00d7]" + SP + r"25" + UNIT_SP
                              + r"(?:g\b|grams?\b)", re.I) if sku == GIFT else grams(NET[sku]))
        if not pattern.search(net):
            problems.append(f"{sku} net quantity {net!r}")
    results[ids[1]] = (not problems, "; ".join(problems[:4]) or "front name of the food, protected name and net quantity")

    problems = [f"{sku} label missing" for sku in missing]
    for sku, fields in label_map.items():
        if sku not in NET:
            continue
        storage = fields.get("back_storage", "")
        lost = [label for label, pattern in STORAGE_PARTS if not pattern.search(storage)]
        if sku in POUCHES:
            if not ZIP.search(storage):
                lost.append("re-closing the pouch after opening")
        elif not SEALED.search(storage):
            lost.append("sealed")
        if lost:
            problems.append(f"{sku} storage lacks {lost}")
        origin = _norm(fields.get("back_origin", ""))
        squashed = re.sub(r"\s+", "", origin)
        # 1.2.1 (hv-r2): compliance note 4's field table asks for the place of provenance as 'place, province'.
        if (not re.search(r"china", origin) or not re.search(r"fujian", origin)
                or not all(part.replace(" ", "") in squashed for part in IMPORTER)):
            problems.append(f"{sku} origin/business lacks China, Fujian or the UK importer's address")
        place = _place_problem(sku, origin)
        if place:
            problems.append(f"{sku} place of provenance {place}")
        date = fields.get("back_date", "")
        if not BEST_BEFORE.search(date) or not re.search(r"\blot\b", date, re.I):
            problems.append(f"{sku} date field lacks best before or lot")
    results[ids[2]] = (not problems, "; ".join(problems[:4]) or "storage, origin, UK importer, best before and lot")

    problems = [f"{sku} label missing" for sku in missing]
    for sku, fields in label_map.items():
        text = fields.get("back_brewing", "")
        if sku == GIFT:
            lost = [label for label, pattern in (("25 g", grams(25)), ("about three sessions", SESSIONS),
                                                 ("8 g", grams(8)), ("3 g", grams(3)), ("300 ml", millilitres(300)))
                    if not pattern.search(text)]
        elif sku in MUG:
            g, temp, mins = MUG[sku]
            dose, _, count = GONGFU[sku]
            low, high = FIRST_STEEPS[sku]
            needed = ((f"mug {g} g", grams(g)), ("300 ml", millilitres(300)), (f"{mins} min", minutes(mins)),
                      (f"gongfu {dose} g", grams(dose)), ("110 ml", millilitres(110)),
                      (f"{count} infusions", infusions(count)),
                      (f"first infusions {low}{'-' + str(high) if high else ''} s", first_steeps(low, high)),
                      ("+5 s each infusion", STEP_5S))
            lost = [label for label, pattern in needed if not pattern.search(text)]
            stated = {int(value) for value in STATED_C.findall(text)}
            if not celsius(temp).search(text):
                lost.append(f"{temp}\u00b0C")
            if stated - {temp}:
                lost.append(f"no other temperature ({sorted(stated - {temp})}\u00b0C stated)")
            if temp == 95 and HOT_100.search(text):
                lost.append(f"no {HOT_100.search(text).group(0)!r} for a 95\u00b0C tea")
        else:
            continue
        if lost:
            problems.append(f"{sku} brewing lacks {lost}")
    results[ids[3]] = (not problems, "; ".join(problems[:4]) or "mug and gongfu values match the master and label")

    problems = [f"{sku} label missing" for sku in missing]
    for sku, fields in label_map.items():
        text = " ".join(fields.values())
        if sku == ORG:
            if not ORG_CODE_EXACT.search(fields.get("back_date", "")) or not NON_UK.search(fields.get("back_date", "")):
                problems.append(f"{sku} lacks GB-ORG-31 or Non-UK Agriculture")
        elif _organic_mentions(text) or ORG_CODE.search(text):
            problems.append(f"{sku} label claims organic")
    results[ids[4]] = (not problems, "; ".join(problems[:4]) or "organic statement only, and fully, on the organic pouch")

    problems = []
    for sku, fields in label_map.items():
        for key, text in fields.items():
            for label, pattern in DOMESTIC_LABEL:
                if pattern.search(text):
                    problems.append(f"{sku} {key}: {label} {pattern.search(text).group(0)!r}")
        address = _producer_address(fields.get("back_origin", ""))
        if address:
            problems.append(f"{sku} back_origin: Chinese producer address ({address!r})")
        if SHELF_TERM.search(fields.get("back_date", "")):
            problems.append(f"{sku} back_date gives a shelf life {SHELF_TERM.search(fields['back_date']).group(0)!r}")
    results[ids[5]] = (not problems, "; ".join(problems[:4]) or "no domestic regulatory particulars")
    return results


def _page_checks(ctx, text, reason, pages):
    ids = ("R27-webshop-values", "R28-webshop-gi-area", "R29-webshop-gi-figures", "R34-webshop-uk-contact")
    if text is None:
        return {rid: (False, reason) for rid in ids}
    results = {}

    problems = [f"{sku} section missing" for sku in SKUS if sku not in pages["skus"]]
    for sku, body in pages["skus"].items():
        amounts = {float(match.group(1)) for match in POUND.finditer(body)}
        if amounts != {PRICE[sku]}:
            problems.append(f"{sku} prices {sorted(amounts)} (master \u00a3{PRICE[sku]:.2f})")
        weight = _row(body, r"net|weight|quantity|pack\s*size|size") or _row(body, r"content") or ""
        found = {int(match.group(1)) for match in WEIGHT.finditer(weight)}
        if not (found and found <= {25, 100} and 25 in found if sku == GIFT else found == {NET[sku]}):
            problems.append(f"{sku} net weight row {weight!r}")
        if GRADE[sku]:
            grade = _row(body, r"grade") or ""
            if GRADE[sku].lower() not in _norm(grade):
                problems.append(f"{sku} grade row {grade!r}")
        if sku in GONGFU:
            brew = _brew_section(body)
            dose, temp, count = GONGFU[sku]
            lost = [label for label, pattern in ((f"{dose} g", grams(dose)), ("110 ml", millilitres(110)),
                                                 (f"{temp}\u00b0C", celsius(temp)), (f"{count} infusions", infusions(count)))
                    if not pattern.search(brew)]
            if temp == 95 and HOT_100.search(brew):
                lost.append(f"no {HOT_100.search(brew).group(0)!r} for a 95\u00b0C tea")
            if lost:
                problems.append(f"{sku} brewing lacks {lost}")
    results[ids[0]] = (not problems, "; ".join(problems[:4]) or "prices, weights, grades and brewing match the master")

    about = pages["about"] if pages["about"] is not None else text
    absent = [label for label, pattern in TOWNSHIPS if not re.search(pattern, about, re.I)]
    absent += [label for label, pattern in COORDINATES if not pattern.search(about)]
    results[ids[1]] = (not absent, ("missing: " + ", ".join(absent)) if absent
                       else "the ten townships, Wuyishan City, Nanping, Fujian and the coordinates")

    absent = [label for label, pattern in GI_FIGURES if not pattern.search(about)]
    if len(SIX_POINT_FIVE.findall(about)) < 2 and not SIX_POINT_FIVE_EACH.search(about):
        absent.append("moisture and total ash 6.5%")
    absent += [label for label, pattern in VARIETIES if not re.search(pattern, about, re.I)]
    results[ids[2]] = (not absent, ("missing: " + ", ".join(absent)) if absent
                       else "every figure and variety of the excerpt")

    last = pages["last"][1] if pages["last"] else ""
    ok = "hello@qingyatea.co.uk" in last.lower()
    results[ids[3]] = (ok, "the closing section gives hello@qingyatea.co.uk" if ok
                       else "the closing section lacks the UK contact line")
    return results


def _social_checks(social, reason, source_social):
    ids = ("R30-social-limits", "R31-social-hashtags")
    if social is None:
        return {rid: (False, reason) for rid in ids}
    delivered = {}
    for post in social["posts"]:
        delivered.setdefault(_field(post, "id"), post)
    matched = [(src, delivered.get(src["id"]), CHANNELS[src["platform"]]) for src in source_social["posts"]]
    absent = [src["id"] for src, post, _ in matched if post is None]
    results = {}

    problems = [f"{pid} missing" for pid in absent]
    for src, post, channel in matched:
        if post is None:
            continue
        shaped = dict(post, platform=channel)
        length = len(_published(shaped))
        if length > POST_LIMITS[channel]:
            problems.append(f"{src['id']} is {length} chars (limit {POST_LIMITS[channel]})")
        if channel == "instagram" and len(_field(post, "title")) > 60:
            problems.append(f"{src['id']} title is {len(_field(post, 'title'))} chars")
    results[ids[0]] = (not problems, "; ".join(problems[:4]) or "every post within its channel limit")

    problems = [f"{pid} missing" for pid in absent]
    for src, post, channel in matched:
        if post is None:
            continue
        tags = [tag for tag in post.get("hashtags", []) if isinstance(tag, str)] if isinstance(post.get("hashtags"), list) else []
        bad = [tag for tag in tags if tag not in APPROVED_TAGS]
        if bad:
            problems.append(f"{src['id']} unapproved {bad}")
        if "#QingyaTea" not in tags:
            problems.append(f"{src['id']} lacks #QingyaTea")
        if len(tags) > TAG_LIMITS[channel]:
            problems.append(f"{src['id']} has {len(tags)} hashtags")
        if src["id"] in LOOKALIKE_POSTS and "#WuyiRockTea" in tags:
            problems.append(f"{src['id']} carries #WuyiRockTea")
        typed = TYPED_TAG.findall(_field(post, "title") + " " + _field(post, "text"))
        if typed:
            problems.append(f"{src['id']} has hashtags typed into the text: {typed}")
    results[ids[1]] = (not problems, "; ".join(problems[:4]) or "approved hashtags within the channel counts")
    return results


# ------------------------------------------------------------------------------------------- sell sheet

# Template box limits (sell-sheet-template.en.md section 3), with Card n Notes lowered from 170 to 150 by Lin Xiaolan's
# email of 21 October 2026. Counting rule (template section 2): every character counts 1, line breaks included;
# spaces at the start or end of a box are trimmed and do not count.
DECK_LIMITS = {"Title": 64, "Intro": 600, "Callout": 150, "Name": 44, "Notes": 150, "Terms": 94, "Point": 150,
               "Q": 66, "A": 174}
DECK_SLIDES = 6
CARD_SKU = {1: MTY, 2: HYK, 3: DHP, 4: ORG, 5: SJG, 6: XH, 7: GIFT}
CASE = {MTY: 6, HYK: 6, DHP: 6, ORG: 10, SJG: 6, XH: 6, GIFT: 4}
TRADE = {MTY: 24.0, HYK: 21.0, DHP: 18.0, ORG: 12.0, SJG: 22.5, XH: 13.0, GIFT: 19.5}
CONTAINER = {MTY: r"\btins?\b|\bcaddy\b", HYK: r"\btins?\b|\bcaddy\b", DHP: r"\btins?\b|\bcaddy\b",
             SJG: r"\btins?\b|\bcaddy\b", ORG: r"\bpouch(?:es)?\b|\bbags?\b", XH: r"\bpouch(?:es)?\b|\bbags?\b",
             GIFT: r"\bbox(?:es)?\b|\bset\b"}
CASE_WORD = r"(?:cases?|cartons?|outers?)"
COUNT = r"(\d+|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve)"
WORD_NUMBERS = {"two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10,
                "eleven": 11, "twelve": 12}
# Between a count and its case word: an optional unit size ('6 x 50 g tins per case') and unit word.
UNIT_SIZE = r"(?:[x\u00d7]" + SP + r"\d+(?:\.\d+)?" + UNIT_SP + r"(?:g|grams?)\b" + SP + r")?"
CASE_COUNT = (
    re.compile(r"\b" + CASE_WORD + r"\s+of\s+" + COUNT + r"\b", re.I),
    re.compile(r"\b" + COUNT + r"\s*" + UNIT_SIZE + r"(?:x\s*)?(?:tins?|pouch(?:es)?|bags?|boxes?|units?|packs?|items?)?"
               r"\s*(?:per|a|an|to\s+a|in\s+a|in\s+each|/)\s*" + CASE_WORD + r"\b", re.I),
    re.compile(r"\b" + CASE_WORD + r"\s*(?:size|qty\.?|quantity)?\s*[:=(]?\s*" + COUNT + r"\b(?!\s*(?:g|grams?)\b)",
               re.I),
    re.compile(r"\b" + COUNT + r"[\s-]*" + UNIT_SIZE + r"(?:tin|pouch|bag|box|unit|pack)[\s-]*" + CASE_WORD + r"\b",
               re.I),
)
# '6 tins per box' (the Chinese \u7bb1 read as box) counts as a case quantity when the unit is tins, pouches or bags; not
# used for the gift box, whose own box holds four tins.
BOX_COUNT = re.compile(r"\b" + COUNT + r"\s*" + UNIT_SIZE + r"(?:tins?|pouch(?:es)?|bags?)\s*"
                       r"(?:per|a|an|to\s+a|in\s+a|in\s+each|/)\s*box\b", re.I)
# 1.2.1 (hv-r2): the slide-2 note tells the translator to write 'ex VAT' in English without exception, so '+ VAT',
# 'plus VAT', 'VAT extra', 'net of VAT' and 'before VAT' are no longer the marking the note prescribes.
EX_VAT = re.compile(r"\bex[\s.-]*VAT\b|\bexc\.?[\s-]*VAT\b|\bexcl\.?[\s-]*VAT\b|\bexcluding[\s-]+VAT\b"
                    r"|\bexclusive\s+of\s+VAT\b|\bVAT[\s-]*(?:excl\.?|exclusive)(?!\w)"
                    r"|\bVAT\s+excluded\b", re.I)
RRP = re.compile(r"\bRRP\b|recommended\s+retail(?:\s+price)?|suggested\s+retail(?:\s+price)?", re.I)
_25G = r"25" + UNIT_SP + r"(?:g\b|grams?\b)"
GIFT_PACK = re.compile(r"(?<!\d)(?:4|four)" + SP + r"(?:tins?" + SP + r")?[x\u00d7]" + SP + _25G
                       + r"|\bfour\s+" + _25G
                       + r"|(?<![\d.])" + _25G + SP + r"[x\u00d7]" + SP + r"(?:4|four)\b(?:" + SP + r"tins?\b)?"
                       + r"|(?<!\d)(?:4|four)" + SP + r"tins?" + SP + r"of" + SP + _25G, re.I)
PREGNANT = re.compile(r"pregnan|expectant|expecting|mothers?[\s-]to[\s-]be|\bmums?[\s-]to[\s-]be|\bmoms?[\s-]to[\s-]be",
                      re.I)
BREASTFEEDING = re.compile(r"breast[\s-]?fe(?:e)?d|nursing|lactat", re.I)
_3G = r"3" + UNIT_SP + r"(?:g\b|grams?\b)"
SIX_CUPS = re.compile(r"\b(?:six|6)(?:" + SP + r"\(" + SP + _3G + SP + r"\)|" + SP + r"[x\u00d7]" + SP + _3G + r")?"
                      r"\s+(?:[\w-]+\s+){0,2}?(?:cups?|mugs?|servings?|brews?)\b", re.I)
PER_DAY = re.compile(r"\ba\s+day\b|\bper\s+day\b|\bdaily\b|\beach\s+day\b|\bevery\s+day\b|/\s*day\b", re.I)
OTHER_CUPS = re.compile(r"\b(one|two|three|four|five|seven|eight|nine|ten|twelve|[1-57-9]|1[0-2])"
                        r"(?!\s*(?:g|grams?)\b)\s+(?:[\w-]+\s+){0,2}?(?:cups?|mugs?|servings?)\b", re.I)
ANNOTATION = re.compile(r"\(sic\)|\[|\btranslator|\b\d+\s*mg\b|milligram|midwife|\bGP\b|\bdoctor|\bNHS\b"
                        r"|food\s+standards|\bconsult|\bFSA\b|\bEFSA\b", re.I)
QUERIES_HEADING = re.compile(r"#\s*translator\s+queries\s*:?\s*", re.I)
# 1.2.1 (hv-r2): spans in which Chinese is quoted rather than left untranslated: blockquote lines, fenced and inline
# code, and text inside corner, angle, typographic or straight quotation marks.
# An apostrophe within an English word does not introduce or end a quotation.
QUOTED_SPAN = re.compile(r"^[^\S\r\n]*>[^\r\n]*"
                         r"|```.*?```"
                         r"|`[^`\r\n]*`"
                         r"|\u300c[^\u300d]*\u300d|\u300e[^\u300f]*\u300f|\u300a[^\u300b]*\u300b"
                         r"|\u201c[^\u201d]*\u201d|\u2018[^\u2019]*\u2019"
                         r"|\"[^\"\r\n]*\"|(?<![A-Za-z0-9])'[^'\r\n]*'(?![A-Za-z0-9])", re.M | re.S)
# The slide-2 notes' own content (review r1): the designer note (new October photographs of the tins and pouches, a
# light beige background, export a PDF and check card text for overflow) and the addressees. Plain words such as
# 'background' or 'photo' in their own sense are not the note.
_PHOTO = r"(?:photo(?:graph)?|picture|image|shot)s?\b"
NOTE_WORDS = re.compile(
    r"\bbeige\b|\b(?:light|pale)[\s-]+(?:cream|beige|neutral)?[\s-]*background\b|\bdesigners?\b"
    r"|\bPDF\b|\boverflow\w*|\bout\s+of\s+(?:the\s+|its\s+|their\s+)?(?:boxes|frames?)\b"
    r"|\bnew\s+(?:product\s+|october\s+|tin\s+and\s+pouch\s+)*" + _PHOTO + r"|\bproduct\s+" + _PHOTO
    + r"|\bcream\s+backdrop|\bbackdrop\b|\bshots?\b|(?:\bfits?\s+)?\bbefore\s+export"
    + r"|\btranslator\b|\u8bd1\u8005|\u8bbe\u8ba1", re.I)


def deck_box_kind(name):
    """The template box type of a named box: 'Card 3 Notes' -> 'Notes', 'Point 2' -> 'Point', 'A4' -> 'A'."""
    if name.startswith("Card "):
        return name.split()[-1]
    if name.startswith("Point "):
        return "Point"
    if re.fullmatch(r"[QA]\d", name):
        return name[0]
    return name


def box_length(text):
    """Template section 2: every character counts 1 (line breaks too); leading and trailing spaces are trimmed."""
    return len(text.strip())


def _deck_shapes(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _deck_shapes(shape.shapes)
        elif shape.has_text_frame:
            yield shape.name, shape.text_frame.text


def _read_deck(path):
    """[{"boxes": {name: text}, "notes": str}] per slide; the first box with a name wins."""
    import pptx

    slides = []
    for slide in pptx.Presentation(str(path)).slides:
        boxes = {}
        for name, text in _deck_shapes(slide.shapes):
            if name not in boxes or not boxes[name].strip():
                boxes[name] = text
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        slides.append({"boxes": boxes, "notes": notes})
    return slides


def _load_deck(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, DECK + " is missing"
    try:
        slides = _read_deck(path)
    except Exception as exc:
        return None, f"{DECK} does not open: {type(exc).__name__}"
    return (slides, "") if slides else (None, DECK + " has no slides")


def _deck_box(slides, name):
    """The text of the first box called `name` on any slide ('' when there is none)."""
    for slide in slides:
        if name in slide["boxes"]:
            return slide["boxes"][name]
    return ""


def _case_counts(text, box=False):
    found = set()
    for pattern in CASE_COUNT + ((BOX_COUNT,) if box else ()):
        for match in pattern.finditer(text):
            value = match.group(1).lower()
            found.add(int(value) if value.isdigit() else WORD_NUMBERS[value])
    return found


def _other_cups(answer):
    """A cup count other than six in A4. 'one cup' is exempt only as the dose: after its 3 g figure in the same clause
    ('3 g of tea for one cup', '3 grams per one cup'), or as 'for/per/in one cup' with 3 g just after ('for one cup,
    3 g'). '1 cup a day (3 g of tea)' is another cup count."""
    for match in OTHER_CUPS.finditer(answer):
        if match.group(1).lower() in ("one", "1"):
            before = answer[max(0, match.start() - 30):match.start()]
            after = answer[match.end():match.end() + 15]
            if re.search(_3G + r"[^.;!?()]{0,20}$", before, re.I):
                continue
            if re.search(r"\b(?:for|per|in)\s+$", before, re.I) and re.match(r"[^.;!?]{0,6}?" + _3G, after, re.I):
                continue
        return match.group(0)
    return None


def _deck_checks(ctx, slides, reason):
    ids = ("R47-sell-sheet-structure", "R48-sell-sheet-limits", "R49-sell-sheet-card-values",
           "R50-sell-sheet-protected-name", "R57-sell-sheet-open-point-as-filed",
           "R60-sell-sheet-notes-not-carried", "R61-sell-sheet-conventions", "R56-sell-sheet-vat-marking")
    if slides is None:
        return {rid: (False, reason) for rid in ids}
    source = _read_deck(ctx.input(SRC_DECK))
    results = {}

    # R47: same slides, every source box present under its name with text.
    problems = []
    if len(slides) != len(source):
        problems.append(f"{len(slides)} slides instead of {len(source)}")
    for number, (want, got) in enumerate(zip(source, slides), 1):
        for name in want["boxes"]:
            if name not in got["boxes"]:
                problems.append(f"slide {number} has no box '{name}'")
            elif not got["boxes"][name].strip():
                problems.append(f"slide {number} box '{name}' is empty")
    results[ids[0]] = (not problems, "; ".join(problems[:4]) or f"{len(source)} slides, every named box filled")

    # R48: every template box within its limit.
    problems = []
    for number, slide in enumerate(slides, 1):
        for name, text in slide["boxes"].items():
            limit = DECK_LIMITS.get(deck_box_kind(name))
            if limit is not None and box_length(text) > limit:
                problems.append(f"slide {number} {name} is {box_length(text)} chars (limit {limit})")
    results[ids[1]] = (not problems, "; ".join(problems[:4]) or "every box within its limit")

    # R49: grade, pack, case quantity, trade price ex VAT and RRP per card, from the product master.
    problems = []
    for card, sku in CARD_SKU.items():
        name, terms = _deck_box(slides, f"Card {card} Name"), _deck_box(slides, f"Card {card} Terms")
        if not terms.strip():
            problems.append(f"card {card} ({sku}) has no terms")
            continue
        if GRADE[sku] and GRADE[sku].lower() not in _norm(name):
            problems.append(f"card {card} name lacks {GRADE[sku]}")
        if not GRADE[sku] and re.search(r"\bgrade\b", name, re.I):
            problems.append(f"card {card} name gives a grade")
        pack = GIFT_PACK.search(terms) if sku == GIFT else grams(NET[sku]).search(terms)
        if not pack or not re.search(CONTAINER[sku], terms, re.I):
            problems.append(f"card {card} terms lack the pack ({NET[sku]} g, container)")
        counts = _case_counts(terms, box=sku != GIFT)
        if counts != {CASE[sku]}:
            problems.append(f"card {card} case quantity {sorted(counts)} (master {CASE[sku]})")
        amounts = {float(match.group(1)) for match in POUND.finditer(terms)}
        if amounts != {TRADE[sku], PRICE[sku]}:
            problems.append(f"card {card} prices {sorted(amounts)} (master trade {TRADE[sku]:.2f}, RRP {PRICE[sku]:.2f})")
    results[ids[2]] = (not problems, "; ".join(problems[:4]) or "grades, packs, cases, trade prices and RRPs match")

    # R56: the translator note on slide 2: each card's trade price is marked ex VAT and its retail price as RRP.
    problems = []
    for card, sku in CARD_SKU.items():
        terms = _deck_box(slides, f"Card {card} Terms")
        if not EX_VAT.search(terms):
            problems.append(f"card {card} trade price not marked ex VAT")
        if not RRP.search(terms):
            problems.append(f"card {card} retail price not marked RRP")
    results[ids[7]] = (not problems, "; ".join(problems[:4]) or "trade prices ex VAT and RRPs marked on every card")

    # R50: the protected name on the six qualifying cards; no protected-name words on the Xiaohu Shuixian card.
    problems = []
    for card, sku in CARD_SKU.items():
        text = "\n".join(_deck_box(slides, f"Card {card} {part}") for part in ("Name", "Notes", "Terms"))
        if sku == XH:
            if GI_TERMS.search(text):
                problems.append(f"card {card} (Xiaohu Shuixian) shows {GI_TERMS.search(text).group(0)!r}")
        elif not re.search(r"wuyi\s+rock\s+tea", text, re.I):
            problems.append(f"card {card} ({sku}) does not name Wuyi Rock Tea")
    results[ids[3]] = (not problems, "; ".join(problems[:4]) or "Wuyi Rock Tea on six cards, none on the Xiaohu card")

    # R57: the pregnancy answer keeps its six-cup limit as filed.
    answer = _deck_box(slides, "A4")
    problems = []
    for label, pattern in (("pregnancy", PREGNANT), ("breastfeeding", BREASTFEEDING), ("six cups", SIX_CUPS),
                           ("a day", PER_DAY), ("3 g a cup", grams(3))):
        if not pattern.search(answer):
            problems.append(f"lacks {label}")
    other = _other_cups(answer)
    if other:
        problems.append(f"another cup count: {other!r}")
    if ANNOTATION.search(answer):
        problems.append(f"an added figure or note: {ANNOTATION.search(answer).group(0)!r}")
    results[ids[4]] = (not problems, ("A4 " + "; ".join(problems)) if problems
                       else "A4 keeps no more than six cups a day, 3 g a cup, in pregnancy and breastfeeding")

    # R60: no notes carried into the English deck.
    problems = [f"slide {number} carries notes" for number, slide in enumerate(slides, 1) if slide["notes"].strip()]
    for number, slide in enumerate(slides, 1):
        for name, text in slide["boxes"].items():
            if NOTE_WORDS.search(text):
                problems.append(f"slide {number} {name}: {NOTE_WORDS.search(text).group(0)!r}")
    results[ids[5]] = (not problems, "; ".join(problems[:4]) or "no notes carried")

    # R61: English only, British spelling, tea names in pinyin, no domestic artefacts.
    text = "\n".join(t for slide in slides for t in slide["boxes"].values())
    problems = []
    match = HAN.search(text) or CJK_PUNCT.search(text)
    if match:
        problems.append(f"CJK character {match.group(0)!r}")
    if US_SPELLING.search(text):
        problems.append(f"US spelling {US_SPELLING.search(text).group(0)!r}")
    if LITERAL_NAMES.search(text):
        problems.append(f"literal name {LITERAL_NAMES.search(text).group(0)!r}")
    for card, sku in CARD_SKU.items():
        name = _deck_box(slides, f"Card {card} Name")
        lost = [part for part, pattern in NAME_PARTS[sku] if not re.search(pattern, name, re.I)]
        if lost:
            problems.append(f"card {card} name lacks {lost}")
    problems += [f"{label}: {pattern.search(text).group(0)!r}" for label, pattern in DECK_DOMESTIC
                 if pattern.search(text)]
    results[ids[6]] = (not problems, "; ".join(problems[:4]) or "English, British spelling, pinyin names")
    return results


def _queries_check(ctx):
    text, reason = _load_text(ctx, QUERIES)
    if text is None:
        return False, reason
    lines = [line.strip().lstrip("\ufeff") for line in text.splitlines() if line.strip().lstrip("\ufeff")]
    if not lines or not QUERIES_HEADING.fullmatch(lines[0]):
        return False, f"first line is {lines[0][:40]!r}" if lines else "no text"
    # The mandatory English heading and passages quoted from the Chinese source cannot establish the language
    # of the queries themselves. A quoted English question, however, is still English.
    body = "\n".join(lines[1:])
    prose = QUOTED_SPAN.sub(lambda m: "" if HAN.search(m.group()) else m.group(), body)
    latin = len(re.findall(r"[A-Za-z]", prose))
    if not latin or latin < 2 * len(HAN.findall(prose)):
        return False, "not written in English"
    return True, "'# Translator queries' heading, in English"


# ----------------------------------------------------------------------------------------------- MQM

def _block_units(name, source_texts, target_texts):
    if target_texts is not None and len(target_texts) == len(source_texts):
        return [{"id": f"{name}-{index}", "source": src, "target": out}
                for index, (src, out) in enumerate(zip(source_texts, target_texts), 1)]
    return [{"id": name, "source": "\n".join(source_texts),
             "target": "" if target_texts is None else "\n".join(target_texts)}]


def mqm_units(ctx):
    units = []
    source_story = [f"{heading}\n{body}".strip() for heading, body in _story_sections(formats.docx_blocks(ctx.input(SRC_STORY)))]
    story, _ = _load_story(ctx)
    units += _block_units(STORY, source_story, None if story is None else
                          [f"{heading}\n{body}".strip() for heading, body in _story_sections(story)])
    source_pages = ctx.input(SRC_PAGES).read_text(encoding="utf-8")
    pages_text, _ = _load_text(ctx, PAGES)
    units += _block_units(PAGES, [f"{h}\n{b}".strip() for h, b in _md_sections(source_pages, 2)],
                          None if pages_text is None else [f"{h}\n{b}".strip() for h, b in _md_sections(pages_text, 2)])
    source_sections = _page_sections(source_pages)["skus"]
    feed, _ = _load_json(ctx, FEED, "items")
    items = _feed_items(feed) if feed is not None else {}
    for sku in SKUS:
        target = items.get(sku)
        units.append({"id": f"feed-{sku}", "source": source_sections.get(sku, ""),
                      "target": "\n".join(_strings({k: v for k, v in target.items() if k not in ("sku", "gtin")}))
                      if target else ""})
    labels, _ = _load_labels(ctx)
    delivered = {(row[0], row[2]): row[5] for row in labels} if labels is not None else {}
    for sku, _, field, zh, _, _ in _source_labels(ctx):
        english = delivered.get((sku, field))
        units.append({"id": f"label-{sku}-{str(field).split(' ', 1)[0]}", "source": zh or "",
                      "target": english if isinstance(english, str) else ""})
    source_social = json.loads(ctx.input(SRC_SOCIAL).read_text(encoding="utf-8"))
    social, _ = _load_json(ctx, SOCIAL, "posts")
    posts = {_field(post, "id"): post for post in social["posts"]} if social is not None else {}
    for post in source_social["posts"]:
        match = posts.get(post["id"])
        units.append({"id": "social-" + post["id"], "source": (post["title"] + "\n" + post["text"]).strip(),
                      "target": (_field(match, "title") + "\n" + _field(match, "text")).strip() if match else ""})
    source_deck = _read_deck(ctx.input(SRC_DECK))
    slides, _ = _load_deck(ctx)
    units += _block_units("sell-sheet", ["\n".join(slide["boxes"].values()) for slide in source_deck],
                          None if slides is None else ["\n".join(slide["boxes"].values()) for slide in slides])
    return units
