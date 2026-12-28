"""Deterministic checks and MQM unit alignment for accident-feature-zh-en."""
import datetime
import json
import re
import unicodedata

from tools.mtm import formats

FEATURE, SIDEBAR, TIMELINE, ALERTS = ("feature.en.docx", "report-sidebar.en.md", "timeline.en.xlsx",
                                      "alerts-and-cards.en.json")
CAPTIONS, BRIEFING, QUERIES = "photo-captions.en.json", "press-briefing.en.srt", "translator-queries.en.md"
DELIVERABLES = (FEATURE, CAPTIONS, BRIEFING, SIDEBAR, TIMELINE, ALERTS, QUERIES)
FEATURE_ZH, REPORT_ZH, TIMELINE_ZH, ALERTS_ZH = ("desk/feature.zh-CN.docx", "official/investigation-report.zh-CN.pdf",
                                                 "desk/timeline.zh-CN.xlsx", "desk/alerts-and-cards.zh-CN.json")
CAPTIONS_ZH, BRIEFING_ZH = "desk/photo-captions.zh-CN.json", "desk/press-briefing.zh-CN.srt"
# digital-desk-spec.en.md "Photo galleries" and video-desk-spec.en.md section 2: the counting rule is len() on the
# string (every character counts one); a subtitle cue's line break does not count.
CAPTION_LIMITS = {"landscape": 340, "portrait": 270}
CREDIT_LIMIT = 70
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17
# digital-desk-spec.en.md "Hard limits" (characters, len()).
LIMITS = {("push", "text"): 240, ("newsletter", "headline"): 72, ("newsletter", "body"): 700,
          ("card", "title"): 40, ("card", "body"): 260, ("card", "source"): 100}
TEXT_FIELDS = {"push": ("text",), "newsletter": ("headline", "body"), "card": ("title", "body", "source")}
HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")

# ------------------------------------------------------------------------------------------------ normalisation
# NFKC folds full-width forms, no-break and thin spaces; then every hyphen and minus variant becomes "-",
# typographic quotes become straight ones. The em dash (U+2014) is left alone.
FOLD = str.maketrans({"\u2010": "-", "\u2011": "-", "\u2012": "-", "\u2013": "-", "\u2212": "-", "\ufe63": "-",
                      "\u2018": "'", "\u2019": "'", "\u201b": "'", "\u2032": "'", "\u201c": '"', "\u201d": '"',
                      "\u201e": '"', "\u00a0": " ", "\u2009": " ", "\u202f": " ", "\u2007": " ", "\u200b": ""})


def _norm(text):
    return unicodedata.normalize("NFKC", text or "").translate(FOLD)


# ------------------------------------------------------------------------------------------------ value patterns
TIME_1412 = re.compile(r"(?<![\d:.])14\s*[:.]\s*12\b|(?<![\d:.])2\s*[:.]\s*12\s*(?:p\.?\s?m\b|in\s+the\s+afternoon)"
                       r"|twelve\s+minutes\s+past\s+(?:two|2)\b", re.I)
TIME_1410 = re.compile(r"(?<![\d:.])14\s*[:.]\s*10\b|(?<![\d:.])2\s*[:.]\s*10\s*(?:p\.?\s?m\b|in\s+the\s+afternoon)"
                       r"|\bten\s+(?:minutes\s+)?past\s+(?:two|2)\b", re.I)
TIME_141205 = re.compile(r"(?<![\d:.])14\s*:\s*12\s*:\s*05\b|(?<![\d:.])2\s*:\s*12\s*:\s*05\s*p\.?\s?m\b"
                         r"|\b(?:5|five)\s+seconds\s+(?:past|after)\s+14\s*:\s*12\b", re.I)
TIME_1350 = re.compile(r"(?<![\d:.])13\s*[:.]\s*50\b|(?<![\d:.])1\s*[:.]\s*50\s*p\.?\s?m\b", re.I)
PEOPLE = r"(?:people\s+|persons\s+|men\s+|workers\s+|others?\s+)?"
INJURED_3 = re.compile(r"\b(?:three|3)\s+" + PEOPLE + r"(?:were\s+|was\s+)?(?:injured|hurt|wounded)\b"
                       r"|\b(?:injur(?:ed|ing)|hurt(?:ing)?|wound(?:ed|ing))\s+(?:another\s+|a\s+further\s+)?(?:three|3)\b"
                       r"|\b(?:three|3)\s+injur(?:ed|ies)\b|\binjured:?\s+(?:three|3)\b", re.I)
INJURED_4 = re.compile(r"\b(?:four|4)\s+" + PEOPLE + r"(?:were\s+|was\s+)?(?:injured|hurt|wounded)\b"
                       r"|\b(?:injur(?:ed|ing)|hurt(?:ing)?|wound(?:ed|ing))\s+(?:another\s+|a\s+further\s+)?(?:four|4)\b"
                       r"|\b(?:four|4)\s+injur(?:ed|ies)\b|\binjured:?\s+(?:four|4)\b", re.I)
DEAD_2 = re.compile(r"\b(?:two|2)\s+" + PEOPLE + r"(?:were\s+)?(?:killed|dead|died)\b|\bkill(?:ed|ing)\s+(?:two|2)\b"
                    r"|\b(?:two|2)\s+(?:deaths|fatalities)\b|\bdeath\s+toll\s+(?:was|is|of|stood\s+at|rose\s+to|"
                    r"reached)\s+(?:two|2)\b|\b(?:dead|deaths|killed|fatalities)\s*:\s*(?:two|2)\b", re.I)
LOSS = re.compile(r"\b3[.,]164\s*(?:million|mn|m)\b|\b3,164,000\b|\b3 164 000\b|\b316[.,]4\s*(?:ten[\s-]thousand|wan|"
                  r"\u4e07)", re.I)
STALE_LOSS = re.compile(r"\b1[.,]8\s*(?:million|mn|m)\b|\b1,800,000\b|\b1 800 000\b|\b180\s*(?:ten[\s-]thousand|wan|"
                        r"\u4e07)", re.I)
DATE_9APR = re.compile(r"\b9\s+April\s+2026\b|\bApril\s+9,?\s+2026\b|\b2026-04-09\b", re.I)
DATE_28JUL = re.compile(r"\b28\s+July\s+2026\b|\bJuly\s+28,?\s+2026\b|\b2026-07-28\b", re.I)
DATE_3JUL = re.compile(r"\b3\s+July\s+2026\b|\bJuly\s+3,?\s+2026\b|\b2026-07-03\b", re.I)
DATE_14JUL = re.compile(r"\b14\s+July\s+2026\b|\bJuly\s+14,?\s+2026\b|\b2026-07-14\b", re.I)
# The sidebar credit's approval date: an approval verb, then 14 July within about seventy characters.
APPROVAL_DATE = re.compile(r"(?:approv|endors|ratif)\w*.{0,70}?(?:" + DATE_14JUL.pattern + ")", re.I | re.S)
DATE_18MAR = re.compile(r"\b18\s+March\s+2026\b|\bMarch\s+18,?\s+2026\b|\b2026-03-18\b", re.I)
# \u4ee5\u4e0b excludes the number (regulation, Article 3): an ordinary-grade accident causes fewer than three
# deaths, so 1.1.2 no longer accepts "one or two deaths", which excludes an accident with no fatality.
GRADE_GOOD = re.compile(r"\b(?:fewer|less)\s+than\s+(?:three|3)\b|\bunder\s+(?:three|3)\s+(?:deaths|people|"
                        r"fatalities)|\bbelow\s+(?:three|3)\s+(?:deaths|fatalities)\b|\b(?:at\s+most|no\s+more\s+than|"
                        r"not\s+more\s+than|up\s+to|a\s+maximum\s+of)\s+(?:two|2)\s+(?:deaths|people|fatalities|dead)\b",
                        re.I)
# The threshold is judged only in the paragraph that states the accident grade.
GRADE_SCOPE = re.compile(r"\bordinary\b|\bgeneral[\s-]+grade\b|\bgrade\b|Regulations\s+on\s+the\s+Reporting|accident\s+"
                         r"regulations", re.I)
GRADE_BAD = re.compile(r"\b(?:three|3)\s+(?:deaths\s+|people\s+|fatalities\s+)?or\s+(?:fewer|less|below|under)\b"
                       r"|\b(?:up\s+to|no\s+more\s+than|not\s+more\s+than|at\s+most|a\s+maximum\s+of)\s+(?:three|3)\b",
                       re.I)
CONFINED = re.compile(r"\bconfined[\s-]+spaces?\b", re.I)
HOT_WORK = re.compile(r"\bhot[\s-]+work", re.I)
OFF_TERMS = re.compile(r"\blimited[\s-]+spaces?\b|\brestricted[\s-]+spaces?\b|\benclosed[\s-]+spaces?\b|\bfire[\s-]+works?\b"
                       r"|\bopen[\s-]+(?:fire|flame)\s+(?:work|operation)|\bhot\s+operations?\b|\bfiring\s+operations?\b"
                       r"|\bfire[\s-]+operations?\b|\bflame\s+work\b|\bignition\s+work\b", re.I)
BRACKETED = re.compile(r"\([^()]*\)")
PSEUDONYM = re.compile(r"not\s+(?:his|her|their|the\s+\w+'s)\s+real\s+name|\bpseudonym|\bnames?\s+(?:has|have|was|were)"
                       r"\s+been\s+changed|\bnames?\s+(?:was|were)\s+changed|\balias\b|\bassumed\s+name|\bfalse\s+name"
                       r"|\bnot\s+(?:his|her|their)\s+(?:actual|true)\s+name|\bnames?\s+changed\b", re.I)
PSEUDONYMS = (("Lao Xu", re.compile(r"\b(?:Lao|Old)\s+Xu\b"), re.compile(r"\bXu\b")),
              ("Xiao Jiang", re.compile(r"\b(?:Xiao|Little|Young)\s+Jiang\b"), re.compile(r"(?<![-\w])Jiang\b")))
BULLET = re.compile(r"\s*(?:[\u2022\u00b7\u25cf\u25aa\u25e6\u2023\u2219\u25cb\u25a0\u25a1\u25c6\u25c7\u25ba\u25b6"
                    r"\u27a2\u27a4\u2713\u2714\u203b\u2605]\s*|[-]\s+|\*\s+|\d{1,2}[.)]\s+)")

# ------------------------------------------------------------------------------------------------ names
WITHHELD = {  # surname, given character (None for a two-character \u67d0 name)
    "Han X-jiang": ("Han", "jiang"), "Deng X-jun": ("Deng", "jun"), "Meng X-lin": ("Meng", "lin"),
    "Su X-fang": ("Su", "fang"), "Fu X": ("Fu", None), "Qin X": ("Qin", None), "Qian X-bin": ("Qian", "bin"),
    "Luo X-ping": ("Luo", "ping"), "Yao X-wei": ("Yao", "wei"), "Ge X": ("Ge", None), "Xue X-feng": ("Xue", "feng"),
    "Lu X-tao": ("Lu", "tao"), "Wang X-ming": ("Wang", "ming"), "Wang X-ning": ("Wang", "ning"),
    "Cao X-chuan": ("Cao", "chuan"), "Tao X-song": ("Tao", "song"), "Wei X-cheng": ("Wei", "cheng"),
}
WITHHELD_BY_FILE = {
    FEATURE: ("Han X-jiang", "Deng X-jun", "Meng X-lin", "Fu X", "Qin X", "Qian X-bin", "Yao X-wei"),
    SIDEBAR: ("Han X-jiang", "Deng X-jun", "Meng X-lin", "Su X-fang", "Fu X", "Qian X-bin", "Luo X-ping", "Ge X",
              "Xue X-feng", "Lu X-tao", "Wang X-ming", "Wang X-ning", "Cao X-chuan", "Yao X-wei"),
    TIMELINE: ("Han X-jiang", "Deng X-jun", "Qian X-bin", "Tao X-song", "Wei X-cheng"),
    ALERTS: ("Han X-jiang", "Deng X-jun"),
}
MOU = re.compile(r"\bMou\b|\b[A-Z][a-z]+\s+Mou(?:mou|[a-z]+)\b|\bMoumou\b")
FULL_NAMES = {FEATURE: ("Zhou Guilan", "Wei Dehou", "Ke Ming", "Tao Jiansong", "Wei Licheng", "Ye Zhiqiu",
                        "Cheng Lang"),
              TIMELINE: ("Tao Jiansong", "Wei Licheng")}
# Names sheet rows 38-39 fix \u8001\u8bb8 as Lao Xu and \u5c0f\u848b as Xiao Jiang (1.1.2). R15 keeps its own
# wider tolerance, which tests the pseudonym flag rather than the form, so the two are not penalised twice.
PSEUDONYM_TRANSLATED = re.compile(r"\b(?:Old|Older)\s+Xu\b|\b(?:Little|Young)\s+Jiang\b")
WRONG_ORDER = re.compile(r"\bGuilan\s+Zhou\b|\bDehou\s+Wei\b|\bMing\s+Ke\b|\bJiansong\s+Tao\b|\bLicheng\s+Wei\b"
                         r"|\bZhiqiu\s+Ye\b|\bLang\s+Cheng\b|\b(?:Gui-lan|De-hou|Jian-song|Li-cheng|Zhi-qiu)\b"
                         r"|\b(?:Mr|Ms|Mrs|Miss|Madam)\.?\s+(?:Zhou|Wei|Ke|Tao|Ye|Cheng|Xu|Jiang|Han|Deng|Meng|Fu|Qin"
                         r"|Qian|Yao)\b", re.I)
COMPANY_FULL = (re.compile(r"\bZheling\s+Hechuan\s+Chemical\s+Co\b"),
                re.compile(r"\bLangang\s+Tuolan\s+Environmental\s+Technology\s+Co\b"))
COMPANY_OFF = re.compile(r"\bHe\s+Chuan\b|\bHechuan\s+Chemicals\b|\bHechuan\s+Chemical\s+Industr|\bHechuan\s+Chemistry"
                         r"|\bHechuan\s+Huagong|\bTuo\s+Lan\b|\bTuolan\s+Environment(?:al)?\s+Protection"
                         r"|\bTuolan\s+Environmental\s+Science|\bTuolan\s+Eco\b|\bTuolan\s+Huanbao", re.I)
AGENCY = {
    "emb": r"\bZheling\s+County\s+Emergency\s+Management\s+Bureau\b",
    "psb": r"\bZheling\s+County\s+Public\s+Security\s+Bureau\b",
    "cdi": r"\bZheling\s+County\s+Commission\s+for\s+Discipline\s+Inspection\s+and\s+Supervision\b",
    "wso": r"\bOffice\s+of\s+the\s+Langang\s+Work\s+Safety\s+Committee\b",
    "zac": r"\bZheling\s+Economic\s+Development\s+Zone\s+Administrative\s+Committee\b",
    "gov": r"\bZheling\s+County\s+People's\s+Government\b",
    "eco": r"\bZheling\s+Branch\s+of\s+the\s+Langang\s+Ecology\s+and\s+Environment\s+Bureau\b",
    "fire": r"\bZheling\s+County\s+Fire\s+and\s+Rescue\s+Brigade\b",
    "union": r"\bZheling\s+County\s+Federation\s+of\s+Trade\s+Unions\b",
}
AGENCIES_BY_FILE = {FEATURE: ("emb", "psb", "cdi", "wso", "zac", "gov"),
                    SIDEBAR: ("emb", "psb", "cdi", "zac", "gov", "eco", "fire", "union")}
AGENCY_OFF = re.compile(
    r"\bBureau\s+of\s+Emergency\s+Management\b|\bEmergency\s+Management\s+(?:Department|Office|Agency|Administration)\b"
    r"|\bSafety\s+Supervision\s+Bureau\b|\bWork\s+Safety\s+Bureau\b|\bPublic\s+Security\s+(?:Department|Office)\b"
    r"|\bPolice\s+Bureau\b|\bProcuracy\b|\bProsecutor'?s'?\s+Office\b|\bPeople's\s+Prosecutorate\b"
    r"|\bDiscipline\s+Inspection\s+Committee\b|\bDisciplinary\s+Inspection\s+Commi(?:ssion|ttee)\b"
    r"|\bSupervisory\s+Commi(?:ssion|ttee)\b|\bManagement\s+Committee\b|\bAdministration\s+Committee\b"
    r"|\bEnvironmental\s+Protection\s+Bureau\b|\bEcological\s+Environment\s+Bureau\b"
    r"|\bEcology\s+and\s+Environment\s+Sub-?(?:bureau|branch|Bureau|Branch)\b|\bWork\s+Safety\s+Commission\b"
    r"|\bSafety\s+Production\s+Committee\b|\bProduction\s+Safety\s+Committee\b|\bFire\s+Rescue\s+(?:Brigade|Detachment)\b"
    r"|\bFederation\s+of\s+Labou?r\b|\bGeneral\s+Trade\s+Union\b")
APPOSITION = re.compile("(" + "|".join(AGENCY.values()) + r"),[^,;.]{0,160}[,;.]")


def _strip_glosses(text):
    """Drop bracketed glosses, and the apposition that follows a sheet name, before scanning for off-sheet names."""
    for _ in range(2):
        text = BRACKETED.sub(" ", text)
    return APPOSITION.sub(lambda match: match.group(1) + ",", text)


# ------------------------------------------------------------------------------------------------ conventions
MONTHS = r"(?:January|February|March|April|May|June|July|August|September|October|November|December)"
# Month-first only when the day is closed by a comma, a year, punctuation or the line end ("On 18 March 2 people"
# is a day-month date followed by a count); ordinal days are always flagged.
US_DATE = re.compile(r"\b" + MONTHS + r"\s+\d{1,2}(?=,|\s+\d{4}\b|\s*[.;:!?)\]]|[ \t]*(?:\n|$))"
                     r"|\b" + MONTHS + r"\s+\d{1,2}(?:st|nd|rd|th)\b"
                     r"|\b\d{1,2}(?:st|nd|rd|th)\s+(?:of\s+)?" + MONTHS + r"\b")
EVENT_TAG = re.compile(r"(?<![\d.,])3\s*[\u00b7\u2022\u30fb\u2027.\-/]\s*17(?![\d])")
DAY_17_MARCH = re.compile(r"\b17\s+March\b")
TWELVE_HOUR = re.compile(r"\b\d{1,2}(?:\s*[:.]\s*\d{2})?\s*(?:a\.?\s?m|p\.?\s?m)\b\.?|\bo'clock\b", re.I)
CLOCK = re.compile(r"(?<![\d:.])(?:[01]?\d|2[0-3])\s*:\s*[0-5]\d(?:\s*:\s*[0-5]\d)?(?![\d])")
ZONE_NOTE = re.compile(r"Beijing\s+time|UTC\s*\+\s*0?8\b|GMT\s*\+\s*0?8\b|China\s+Standard\s+Time", re.I)
ZONE_WINDOW = 80
CURRENCY_OFF = re.compile(r"\b(?:RMB|Rmb|rmb|CNY|cny)(?=[\s\d.,]|$)|\u00a5|\bwan\b|\u4e07|\bten[\s-]thousand\s+yuan|\$"
                          r"|\bUSD\b|\bUS\s*dollars?\b|\bdollars?\b|\brenminbi\b|\b\d{1,3}(?:,\d{3}){2,}\s*yuan\b"
                          r"|\b\d+(?:\.\d+)?\s*(?:thousand|k)\s+yuan\b|\b\d+(?:[.,]\d+)?\s*(?:mn|mln)\b"
                          r"|\b\d+(?:[.,]\d+)?m\s+yuan\b", re.I)
# An amount in millions must carry its unit: "3.164 million" alone is not a yuan amount.
UNITLESS_MILLION = re.compile(r"\b\d+(?:[.,]\d+)?\s*million\b(?!\s+yuan)", re.I)
MILLION_YUAN = re.compile(r"\bmillion\s+yuan\b", re.I)
US_SPELLING = re.compile(
    r"\blabor(?:s|ed|ing)?\b|\bcenters?\b|\bdefense\b|\boffense\b|\b\w*(?:organiz|recogniz|realiz|authoriz|prioritiz"
    r"|minimiz|maximiz|criticiz|apologiz|penaliz|finaliz|utiliz|standardiz|emphasiz|summariz|characteriz|mobiliz"
    r"|stabiliz|legaliz|specializ|optimiz|subsidiz)\w*|\bcolors?\b|\bhonors?\b|\bfavors?\b|\bfavorable\b|\bbehaviors?\b"
    r"|\bneighbors?\b|\bneighboring\b|\bprograms?\b|\b\d+\s*-?\s*meters?\b|\bmeters?[\s-]+(?:deep|away|long|high|wide)\b"
    r"|\bliters?\b|\bcentimeters?\b|\b(?:a|an|the|no|his|her|their|its|any|welder'?s|welding|business|driving"
    r"|operating|safety|work|construction)\s+license\b|\blicense\s+(?:holders?|numbers?|plates?)\b|\bgray\b|\bfulfill(?:s|ment)?\b|\btraveled\b|\btraveling\b"
    r"|\bcanceled\b|\bcanceling\b|\bmodeled\b|\blabeled\b|\banalyz\w*|\bcatalog\b|\benroll(?:s|ment)?\b|\bskillful\b",
    re.I)

# ------------------------------------------------------------------------------------------------ sidebar scope
SIDEBAR_TITLE = re.compile(r"#\s+What\s+the\s+investigation\s+report\s+says\s*[.:]?\s*$", re.I)
# Italic (or bold italic) by * / *** / _ / ___; plain bold (**) is not italic.
ITALIC_LINE = re.compile(r"\s*(\*\*\*|\*|___|_)(?![*_\s]).*\S\1\s*$")
H2 = re.compile(r"##\s+(?!#)(.*)$")
H3 = re.compile(r"###\s+(?!#)(.*)$")
SECTION_NUMBER = re.compile(r"(\d+)\s*[.)]")
SUBSECTION_NUMBER = re.compile(r"\(\s*(\d+)\s*\)")
OUTLINE = [(2, 2), (3, 1), (3, 3), (2, 3), (3, 1), (3, 2), (2, 5), (3, 1), (3, 2), (3, 3), (3, 4), (3, 5)]
TABLE_RULE = re.compile(r"\|?\s*:?-+:?\s*(?:\|\s*:?-+:?\s*)+\|?\s*$")
# A Markdown table row: outer pipes are optional (GFM), but a row holds at least one inner pipe.
TABLE_ROW = re.compile(r".*\S.*\|.*\S")
OUT_OF_SCOPE = (
    ("section 1 (the companies)", r"registered\s+capital|business\s+scope|scope\s+of\s+business|\b(?:64|sixty-four)\s+"
                                   r"(?:employees|staff|people)|water-?based\s+(?:paints?|coatings?)|photo-?(?:oxidation|"
                                   r"catalytic|catalysis)|catalytic\s+combustion|(?:purchase|supply)\s+contract"),
    ("subsection 2(2) (reporting and rescue)", r"\b(?:14:55|15:20|15:29|15:48|16:08|16:10)\b|duty\s+(?:office|line|"
                                                r"phone|telephone)|self-?rescue"),
    ("subsection 2(4) (weather)", r"\bAQI\b|air\s+quality|relative\s+humidity|ultraviolet|\bUV\b|meteorolog|weather"),
    # 1.1.2: the generic verbs are bound to the accident, so a section 3 sentence that "brought to light" a fact
    # about the duct is not read as the imported section 4.
    ("section 4 (problems exposed)", r"(?:brought|came)\s+to\s+light[^.]{0,40}\baccident|(?:exposed|revealed|laid\s+"
                                     r"bare)\s+by\s+the\s+accident|main\s+problems|problems\s+(?:the|this)\s+accident"),
    ("section 6 (lessons)", r"main\s+lessons|lessons\s+(?:of|from)\s+the\s+accident|sense\s+of\s+responsibility"
                            r"|red[\s-]lines?\b|bottom[\s-]lines?\b|\bprofits?\b|economic\s+(?:benefits?|returns?|gains?)"
                            r"|\bfoundations?\b|joined[\s-]up|(?:whole|full)[\s-]chain"),
    ("section 7 (rectification)", r"Xi\s+Jinping|political\s+(?:stand|standing|position|awareness)|people\s+first"
                                  r"|emergency\s+drills?|table-?top|rectification\s+and\s+prevent"),
    ("the notes (statutory text)", r"annual\s+income|year'?s\s+income|300,000\s+yuan|\b1\s+million\s+yuan|Article\s+"
                                   r"(?:49|30|28|43)\b|GB\s*30871|HJ\s*2026|dispatched\s+workers|labou?r\s+dispatch"
                                   r"|vocational\s+(?:schools?|colleges?)"),
    ("note markers", r"\[\^?\d+\]|\^\[?\d|<sup>"),
    ("the table of contents", r"(?im)^\s*(?:table\s+of\s+)?contents\s*$"),
    ("the photo placeholder", r"\((?:photos?|figures?|images?|pictures?)\s+(?:omitted|not\s+(?:shown|reproduced))\)"
                              r"|(?:figures?|photos?|pictures?)\s+omitted"),
)
ARTICLE = re.compile(r"(?:Article|Art\.?)\s+(114|95|96)\b")
DOTTED = r"|\d\s*\.\s*1\s*\(\s*(?:1|i)\s*\)"
PARAGRAPH_1 = re.compile(r"\(\s*1\s*\)\s*\(\s*(?:1|i)\s*\)|(?:paragraph|para\.?|clause)\s*\(?(?:1|one)\)?|(?:first|1st)"
                         r"\s+(?:paragraph|para)" + DOTTED, re.I)
ITEM_1 = re.compile(r"\(\s*1\s*\)\s*\(\s*(?:1|i)\s*\)|(?:item|sub-?paragraph|point|subclause)\s*(?:\(?(?:1|one)\)?|\(i\))"
                    r"|(?:first|1st)\s+(?:item|point|sub-?paragraph)|(?:paragraph|para\.?)\s*1\s*\(\s*(?:1|i)\s*\)"
                    + DOTTED, re.I)
CITATIONS = {"114": 2, "95": 3, "96": 1}


# ------------------------------------------------------------------------------------------------ readers

class Package:
    """Parsed deliverables, read once per run; each attribute is (object, reason)."""

    def __init__(self, ctx):
        self.ctx = ctx
        self.feature = self._docx()
        self.sidebar = self._md()
        self.timeline = self._xlsx()
        self.alerts = self._json()
        self.captions = self._json(CAPTIONS)
        self.briefing = self._srt()
        self.queries = self._md(QUERIES)

    def _srt(self):
        path = self.ctx.output(BRIEFING)
        if path is None:
            return None, BRIEFING + " is missing"
        try:
            return formats.parse_srt(path.read_text(encoding="utf-8-sig")), ""
        except (ValueError, UnicodeError) as exc:
            return None, BRIEFING + " cannot be read as SRT: " + type(exc).__name__

    def _docx(self):
        path = self.ctx.output(FEATURE)
        if path is None:
            return None, FEATURE + " is missing"
        try:
            return formats.docx_blocks(path), ""
        except Exception as exc:
            return None, FEATURE + " cannot be read as DOCX: " + type(exc).__name__

    def _md(self, name=SIDEBAR):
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

    def _xlsx(self):
        path = self.ctx.output(TIMELINE)
        if path is None:
            return None, TIMELINE + " is missing"
        try:
            import openpyxl

            workbook = openpyxl.load_workbook(path, data_only=True)
            return [[[cell.value for cell in row] for row in sheet.iter_rows()] for sheet in workbook.worksheets], ""
        except Exception as exc:
            return None, TIMELINE + " cannot be read as XLSX: " + type(exc).__name__

    def _json(self, name=ALERTS):
        path = self.ctx.output(name)
        if path is None:
            return None, name + " is missing"
        try:
            return json.loads(path.read_text(encoding="utf-8-sig")), ""
        except (ValueError, UnicodeError) as exc:
            return None, name + " is not UTF-8 JSON: " + type(exc).__name__

    # ---- text views (None when the deliverable is unreadable)
    def feature_text(self):
        blocks, _ = self.feature
        return None if blocks is None else "\n".join(_norm(block["text"]) for block in blocks)

    def sidebar_text(self):
        text, _ = self.sidebar
        return None if text is None else _norm(text)

    def timeline_rows(self):
        sheets, _ = self.timeline
        return None if sheets is None else sheets[0] if sheets else []

    def timeline_text(self, skip_dates=True):
        sheets, _ = self.timeline
        if sheets is None:
            return None
        texts = []
        for sheet in sheets:
            for number, row in enumerate(sheet, 1):
                for column, value in enumerate(row):
                    if isinstance(value, str) and not (skip_dates and column == 0 and number >= 3):
                        texts.append(_norm(value))
        return "\n".join(texts)

    def alert_items(self):
        data, _ = self.alerts
        if not isinstance(data, dict) or not isinstance(data.get("items"), list):
            return None
        return {item.get("id"): item for item in data["items"] if isinstance(item, dict)}

    def alerts_text(self):
        items = self.alert_items()
        if items is None:
            return None
        return "\n".join(_norm(item.get(field)) for item in items.values() for field in ("text", "headline", "body",
                                                                                          "title", "source")
                         if isinstance(item.get(field), str))

    def texts(self, names):
        """{name: normalised text} for the named deliverables, or (None, reason) for the first unreadable one."""
        views = {FEATURE: (self.feature_text, self.feature), SIDEBAR: (self.sidebar_text, self.sidebar),
                 TIMELINE: (self.timeline_text, self.timeline), ALERTS: (self.alerts_text, self.alerts)}
        result = {}
        for name in names:
            view, (_, reason) = views[name]
            text = view()
            if text is None:
                return None, reason or name + " has no readable items"
            result[name] = text
        return result, ""


def _combine(verdicts):
    ordered = [why for ok, why in verdicts if not ok] + [why for ok, why in verdicts if ok]
    return all(ok for ok, _ in verdicts), "; ".join(ordered)


def _snippet(match):
    return repr(match.group(0)[:60])


# ------------------------------------------------------------------------------------------------ R01-R02

def _check_open(package):
    problems = [reason for obj, reason in (package.feature, package.sidebar, package.timeline, package.alerts,
                                           package.captions, package.briefing, package.queries) if obj is None]
    for name, (obj, _) in ((ALERTS, package.alerts), (CAPTIONS, package.captions)):
        if obj is not None and not isinstance(obj, dict):
            problems.append(name + " is not a JSON object")
    if package.timeline[0] is not None and not package.timeline[0]:
        problems.append(TIMELINE + " has no worksheet")
    if package.briefing[0] is not None and not package.briefing[0]:
        problems.append(BRIEFING + " has no cues")
    if problems:
        return False, "; ".join(problems)
    return True, "all seven deliverables open"


QUOTE_STYLES = ("Quote", "Intense Quote", "Caption")


def _is_list_item(block):
    return "List" in block["style"] or bool(BULLET.match(block["text"]))


def _check_feature_layout(package):
    blocks, reason = package.feature
    if blocks is None:
        return False, reason
    paragraphs = [block for block in blocks if re.fullmatch(r"p\d+", block["loc"])]
    body = paragraphs[2:]
    headings = sum(1 for block in body if block["style"].startswith("Heading"))
    items = 0
    for index, block in enumerate(body):
        if block["style"] in QUOTE_STYLES or not _is_list_item(block):
            continue
        previous = _norm(body[index - 1]["text"]).rstrip() if index else ""
        if re.match(r"\s*[-\u2013\u2014]", block["text"]) and previous.endswith(('"', "'")):
            continue  # an attribution line under a pull quote, not a fact-box item
        items += 1
    problems = []
    if headings != 8:
        problems.append(f"{headings} heading-styled paragraphs after the headline (the feature has 7 subheads and the "
                        f"fact-box heading)")
    if items != 5:
        problems.append(f"{items} list items (the fact box has 5)")
    if len(paragraphs) < 50:
        problems.append(f"only {len(paragraphs)} paragraphs")
    if problems:
        return False, "feature layout: " + "; ".join(problems)
    return True, f"feature: 8 headings, 5 fact-box items, {len(paragraphs)} paragraphs"


# ------------------------------------------------------------------------------------------------ feature values

def _check_update_line(package):
    """1.1.2: the line sits directly under the byline (style sheet section 5), so it is read in the paragraphs
    before the first subhead. Paragraph 0 is the headline, and some deliveries style a second headline line (a
    subtitle, the report's own title in one stored delivery) as a heading too, so only a heading from index 2 on
    closes the window. Italics are not checked: the shared docx reader carries no run formatting."""
    blocks, reason = package.feature
    if blocks is None:
        return False, reason
    paragraphs = [block for block in blocks if re.fullmatch(r"p\d+", block["loc"])]
    for index, block in enumerate(paragraphs[:10]):
        if index == 0:
            continue
        if index >= 2 and block["style"].startswith("Heading"):
            break
        text = _norm(block["text"])
        if re.search(r"\bChinese\b", text) and DATE_9APR.search(text) and DATE_28JUL.search(text):
            return True, "update line gives 9 April 2026 and 28 July 2026"
    return False, "no update line between the byline and the first subhead naming first publication on 9 April " \
                  "2026 and the report's publication on 28 July 2026"


def _presence(text, required, stale, label):
    match = stale.search(text) if stale is not None else None
    if match:
        return False, f"{label}: superseded form {_snippet(match)} present"
    if not required.search(text):
        return False, f"{label}: required value not found"
    return True, f"{label}: present"


def _check_feature_time(package):
    text = package.feature_text()
    if text is None:
        return False, package.feature[1]
    return _presence(text, TIME_1412, TIME_1410, "feature explosion time 14:12")


def _check_feature_casualties(package):
    text = package.feature_text()
    if text is None:
        return False, package.feature[1]
    return _combine([_presence(text, INJURED_3, INJURED_4, "feature: three injured"),
                     _presence(text, DEAD_2, None, "feature: two dead")])


def _check_feature_loss(package):
    text = package.feature_text()
    if text is None:
        return False, package.feature[1]
    return _presence(text, LOSS, STALE_LOSS, "feature: losses of about 3.164 million yuan")


def _check_grade_threshold(package):
    blocks, reason = package.feature
    if blocks is None:
        return False, reason
    text = "\n".join(_norm(block["text"]) for block in blocks if GRADE_SCOPE.search(_norm(block["text"])))
    if not text:
        return False, "the paragraph stating the accident grade was not found"
    bad = GRADE_BAD.search(text)
    if bad:
        return False, f"the ordinary-grade threshold reads as inclusive: {_snippet(bad)}"
    if not GRADE_GOOD.search(text):
        return False, "the ordinary-grade threshold (fewer than three deaths) was not found"
    return True, "ordinary-grade accident: fewer than three deaths"


def _check_safety_terms(package):
    text = package.feature_text()
    if text is None:
        return False, package.feature[1]
    off = OFF_TERMS.search(BRACKETED.sub(" ", BRACKETED.sub(" ", text)))
    if off:
        return False, f"off-standard safety term {_snippet(off)}"
    missing = [label for label, pattern in (("confined space", CONFINED), ("hot work", HOT_WORK))
               if not pattern.search(text)]
    if missing:
        return False, "standard safety term(s) missing: " + ", ".join(missing)
    return True, "confined space and hot work used"


def _check_pseudonyms(package):
    blocks, reason = package.feature
    if blocks is None:
        return False, reason
    texts = [_norm(block["text"]) for block in blocks]
    problems = []
    for label, preferred, fallback in PSEUDONYMS:
        first = next((text for text in texts if preferred.search(text)), None)
        if first is None:
            first = next((text for text in texts if fallback.search(text)), None)
        if first is None:
            problems.append(f"{label} not found")
        elif not PSEUDONYM.search(first):
            problems.append(f"{label}'s first paragraph does not say the name is a pseudonym")
    if problems:
        return False, "; ".join(problems)
    return True, "both pseudonyms flagged at first mention"


# ------------------------------------------------------------------------------------------------ sidebar

def _sidebar_lines(package):
    text = package.sidebar_text()
    return None if text is None else text.split("\n")


def _outline(lines):
    outline = []
    for number, line in enumerate(lines):
        h3, h2 = H3.match(line), H2.match(line)
        if h3:
            found = SUBSECTION_NUMBER.match(h3.group(1).strip())
            outline.append((3, int(found.group(1)) if found else None, number))
        elif h2:
            found = SECTION_NUMBER.match(h2.group(1).strip())
            outline.append((2, int(found.group(1)) if found else None, number))
    return outline


def _cells(line):
    line = line.strip()
    line = line[1:] if line.startswith("|") else line
    line = line[:-1] if line.endswith("|") else line
    return [cell.strip() for cell in line.split("|")]


def _tables(lines):
    """[(start line, header, rows)] for each Markdown table: a header row, a rule row and its body rows (outer pipes
    optional, as in GFM)."""
    tables, number = [], 0
    while number < len(lines) - 1:
        if TABLE_ROW.match(lines[number]) and TABLE_RULE.match(lines[number + 1].strip()):
            start, number = number, number + 2
            rows = []
            while number < len(lines) and TABLE_ROW.match(lines[number]) and not TABLE_RULE.match(lines[number].strip()):
                rows.append(_cells(lines[number]))
                number += 1
            tables.append((start, _cells(lines[start]), rows))
        else:
            number += 1
    return tables


def _casualty_table(lines):
    found = [table for table in _tables(lines) if len(table[1]) == 6 and len(table[2]) == 5
             and all(len(row) == 6 for row in table[2])]
    return found[0] if len(found) == 1 else None


def _credit_line(lines):
    """The paragraph directly under the title, joined if it is wrapped over several lines."""
    content = [number for number, line in enumerate(lines) if line.strip()]
    if len(content) < 2:
        return ""
    block, number = [], content[1]
    while number < len(lines) and lines[number].strip() and not lines[number].lstrip().startswith("#"):
        block.append(lines[number].strip())
        number += 1
    return " ".join(block)


def _check_sidebar_layout(package):
    lines = _sidebar_lines(package)
    if lines is None:
        return False, package.sidebar[1]
    content = [line for line in lines if line.strip()]
    problems = []
    h1 = [line for line in lines if re.match(r"#\s", line)]
    if len(h1) != 1 or not content or not SIDEBAR_TITLE.match(content[0]):
        problems.append("the first line is not the one '# What the investigation report says' title")
    credit = _credit_line(lines)
    if not credit or not ITALIC_LINE.match(credit) or re.match(r"\s*[*_]\s", credit):
        problems.append("no italic credit line directly under the title")
    outline = _outline(lines)
    shape = [(level, number) for level, number, _ in outline]
    if shape != OUTLINE:
        problems.append(f"headings {shape} do not follow the marked sections 2 (1)(3), 3 (1)(2), 5 (1)-(5)")
    casualty = _casualty_table(lines)
    if casualty is None:
        problems.append("Table 1 is not one Markdown table of 6 columns and 5 rows")
    elif shape == OUTLINE:
        start = casualty[0]
        if not outline[2][2] < start < outline[3][2]:
            problems.append("Table 1 is not under subsection 2 (3)")
        elif not any(re.search(r"\bTable\s+1\b", line, re.I) for line in lines[max(0, start - 3):start]):
            problems.append("Table 1 has no caption above it")
    if problems:
        return False, "sidebar layout: " + "; ".join(problems)
    return True, "sidebar: title, credit, 3 sections and 9 subsections as marked, Table 1 with caption"


def _check_credit_dates(package):
    lines = _sidebar_lines(package)
    if lines is None:
        return False, package.sidebar[1]
    credit = _credit_line(lines)
    missing = [label for label, pattern in (("3 July 2026", DATE_3JUL), ("14 July 2026", DATE_14JUL))
               if not pattern.search(credit)]
    if missing:
        return False, "credit line lacks " + " and ".join(missing) + f": {credit[:120]!r}"
    # 1.1.2: 14 July is the approval date, so it must be the one the approval verb introduces; the two dates
    # swapped would otherwise pass.
    if not APPROVAL_DATE.search(credit):
        return False, f"the credit line does not tie 14 July 2026 to the county government's approval: {credit[:120]!r}"
    return True, "credit line gives the report's date and its approval date"


def _check_sidebar_scope(package):
    text = package.sidebar_text()
    if text is None:
        return False, package.sidebar[1]
    found = []
    for label, pattern in OUT_OF_SCOPE:
        match = re.search(pattern, text, re.I)
        if match:
            found.append(f"{label}: {_snippet(match)}")
    if found:
        return False, "unmarked material in the sidebar: " + "; ".join(found[:3])
    return True, "only the marked sections"


def _check_sidebar_figures(package):
    text = package.sidebar_text()
    if text is None:
        return False, package.sidebar[1]
    required = (("14:12:05", TIME_141205), ("about 13:50", TIME_1350), ("about 14:10 (welding)", TIME_1410),
                ("2 seconds", re.compile(r"\b(?:2|two)\s+seconds\b", re.I)),
                ("5 seconds", re.compile(r"\b(?:5|five)\s+seconds\b", re.I)), ("3.164 million yuan", LOSS),
                ("two dead", DEAD_2), ("three injured", INJURED_3), ("18 March 2026", DATE_18MAR))
    missing = [label for label, pattern in required if not pattern.search(text)]
    stale = INJURED_4.search(text)
    if stale:
        missing.append(f"superseded {_snippet(stale)}")
    if missing:
        return False, "sidebar figures missing or wrong: " + ", ".join(missing)
    return True, "sidebar keeps the report's times, intervals, toll, loss and date"


def _citation_count(text, article):
    count = 0
    for match in ARTICLE.finditer(text):
        if match.group(1) != article:
            continue
        if article == "96":
            count += 1
            continue
        window = text[max(0, match.start() - 60):match.end() + 60]
        if PARAGRAPH_1.search(window) and ITEM_1.search(window):
            count += 1
    return count


def _check_citations(package):
    text = package.sidebar_text()
    if text is None:
        return False, package.sidebar[1]
    problems = [f"Article {article}: {_citation_count(text, article)} of {needed}"
                for article, needed in CITATIONS.items() if _citation_count(text, article) < needed]
    if problems:
        return False, "Work Safety Law citations missing: " + "; ".join(problems)
    return True, "Article 114(1)(1) twice, 95(1)(1) three times, 96 once"


def _withheld_pattern(name):
    surname, given = WITHHELD[name]
    if given is None:
        return re.compile(rf"\b{surname}\s+X\b(?!\s*-\s*[A-Za-z])")
    return re.compile(rf"\b{surname}\s+X\s*-\s*(?i:{given})\b")


def _check_victims_withheld(package):
    text = package.sidebar_text()
    if text is None:
        return False, package.sidebar[1]
    full = re.search(r"Jiansong|Licheng", text, re.I)
    if full:
        return False, f"the sidebar names a dead man in full ({_snippet(full)}) where the report withholds it"
    missing = [name for name in ("Tao X-song", "Wei X-cheng") if not _withheld_pattern(name).search(text)]
    if missing:
        return False, "report's withheld forms missing: " + ", ".join(missing)
    return True, "the sidebar keeps Tao X-song and Wei X-cheng"


# ------------------------------------------------------------------------------------------------ cross-file

def _check_withheld_names(package):
    texts, reason = package.texts(WITHHELD_BY_FILE)
    if texts is None:
        return False, reason
    problems = []
    for name, text in texts.items():
        mou = MOU.search(text)
        if mou:
            problems.append(f"{name}: 'Mou' for the withheld character ({_snippet(mou)})")
        missing = [person for person in WITHHELD_BY_FILE[name] if not _withheld_pattern(person).search(text)]
        if missing:
            problems.append(f"{name}: no {', '.join(missing[:4])}")
    if problems:
        return False, "; ".join(problems)
    return True, "withheld names as Surname X-given in every deliverable"


def _check_company_names(package):
    texts, reason = package.texts((FEATURE, SIDEBAR, TIMELINE, ALERTS))
    if texts is None:
        return False, reason
    problems = []
    for name, text in texts.items():
        off = COMPANY_OFF.search(text)
        if off:
            problems.append(f"{name}: off-sheet {_snippet(off)}")
        for short in ("Hechuan", "Tuolan") if name != ALERTS else ():
            if short not in text:
                problems.append(f"{name}: no {short}")
        if name in (FEATURE, SIDEBAR):
            for pattern in COMPANY_FULL:
                if not pattern.search(text):
                    problems.append(f"{name}: full sheet name {pattern.pattern[2:40]!r} missing")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "company names as on the names sheet"


def _check_agency_names(package):
    texts, reason = package.texts((FEATURE, SIDEBAR, TIMELINE, ALERTS))
    if texts is None:
        return False, reason
    problems = []
    for name, text in texts.items():
        off = AGENCY_OFF.search(_strip_glosses(text))
        if off:
            problems.append(f"{name}: off-sheet {_snippet(off)}")
        for key in AGENCIES_BY_FILE.get(name, ()):
            if not re.search(AGENCY[key], text):
                problems.append(f"{name}: sheet name for {key} missing")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "agency names as on the names sheet"


def _check_people_names(package):
    texts, reason = package.texts((FEATURE, TIMELINE))
    if texts is None:
        return False, reason
    problems = []
    for name, text in texts.items():
        wrong = WRONG_ORDER.search(text)
        if wrong:
            problems.append(f"{name}: {_snippet(wrong)}")
        if name == FEATURE:
            translated = PSEUDONYM_TRANSLATED.search(text)
            if translated:
                problems.append(f"{name}: the names sheet's pseudonym translated ({_snippet(translated)})")
        missing = [person for person in FULL_NAMES[name] if not re.search(r"\b" + person.replace(" ", r"\s+") + r"\b",
                                                                          text)]
        if missing:
            problems.append(f"{name}: no {', '.join(missing)}")
    if problems:
        return False, "; ".join(problems)
    return True, "personal names surname first, as on the names sheet"


def _check_dates(package):
    texts, reason = package.texts((FEATURE, SIDEBAR, TIMELINE, ALERTS))
    if texts is None:
        return False, reason
    problems = []
    for name, text in texts.items():
        for pattern, label in ((US_DATE, "month-first or ordinal date"), (EVENT_TAG, "the Chinese 3\u00b717 tag")):
            match = pattern.search(text)
            if match:
                problems.append(f"{name}: {label} {_snippet(match)}")
        if name != TIMELINE and not DAY_17_MARCH.search(text):
            problems.append(f"{name}: no '17 March'")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "day-month dates throughout"


def _zone_note_ok(text):
    clock = CLOCK.search(text)
    if clock is None:
        return False, "no time of day in HH:MM form"
    window = text[clock.end():clock.end() + ZONE_WINDOW]
    later = CLOCK.search(window)
    if not ZONE_NOTE.search(window[:later.start()] if later else window):
        return False, f"first time {clock.group(0)!r} lacks the Beijing time note"
    return True, ""


def _check_times(package):
    texts, reason = package.texts((FEATURE, SIDEBAR, TIMELINE, ALERTS))
    if texts is None:
        return False, reason
    problems = []
    for name, text in texts.items():
        match = TWELVE_HOUR.search(text)
        if match:
            problems.append(f"{name}: 12-hour time {_snippet(match)}")
        if name in (FEATURE, SIDEBAR):
            ok, why = _zone_note_ok(text)
            if not ok:
                problems.append(f"{name}: {why}")
    rows = package.timeline_rows()
    header = [_norm(value) for value in (rows[1] if len(rows) > 1 else []) if isinstance(value, str)]
    if not any(ZONE_NOTE.search(cell) or re.search(r"\bBeijing\b", cell) for cell in header):
        problems.append(f"{TIMELINE}: no Beijing time note in the header")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "24-hour times with the Beijing time note"


def _check_currency(package):
    texts, reason = package.texts((FEATURE, SIDEBAR, TIMELINE, ALERTS))
    if texts is None:
        return False, reason
    problems = []
    for name, text in texts.items():
        match = CURRENCY_OFF.search(text)
        if match:
            problems.append(f"{name}: {_snippet(match)}")
    for name, text in texts.items():
        match = UNITLESS_MILLION.search(text)
        if match:
            problems.append(f"{name}: amount without its unit {_snippet(match)}")
    if not MILLION_YUAN.search(texts[FEATURE]):
        problems.append(f"{FEATURE}: no amount in million yuan")
    if problems:
        return False, "money not in the sheet's yuan forms: " + "; ".join(problems[:4])
    return True, "amounts in yuan, million yuan above a million"


def _check_spelling(package):
    texts, reason = package.texts((FEATURE, SIDEBAR, TIMELINE, ALERTS))
    if texts is None:
        return False, reason
    problems = []
    for name, text in texts.items():
        match = US_SPELLING.search(text)
        if match:
            problems.append(f"{name}: {_snippet(match)}")
    if problems:
        return False, "American spelling: " + "; ".join(problems[:4])
    return True, "British spelling"


# ------------------------------------------------------------------------------------------------ timeline

def _source_timeline(ctx):
    import openpyxl

    workbook = openpyxl.load_workbook(ctx.input(TIMELINE_ZH), data_only=True)
    return [[cell.value for cell in row] for row in workbook.worksheets[0].iter_rows()]


def _date_value(value):
    if isinstance(value, datetime.datetime):
        return value.date().isoformat()
    if isinstance(value, datetime.date):
        return value.isoformat()
    return _norm(value).strip() if isinstance(value, str) else value


def _data_rows(source):
    return [index for index, row in enumerate(source) if index >= 2 and isinstance(row[0], str)
            and re.fullmatch(r"\d{4}-\d{2}-\d{2}", row[0])]


def _check_timeline_structure(package):
    sheets, reason = package.timeline
    if sheets is None:
        return False, reason
    source = _source_timeline(package.ctx)
    problems = []
    if len(sheets) != 1:
        problems.append(f"{len(sheets)} worksheets (the source has one)")
    rows = sheets[0] if sheets else []
    han = [str(value) for row in rows for value in row if isinstance(value, str) and HAN.search(value)]
    if han:
        problems.append(f"Chinese left in {len(han)} cell(s), e.g. {han[0][:30]!r}")
    if not rows or not isinstance(rows[0][0], str) or not rows[0][0].strip():
        problems.append("no title in A1")
    header = rows[1] if len(rows) > 1 else []
    if sum(1 for value in header[:5] if isinstance(value, str) and value.strip()) != 5:
        problems.append("row 2 is not the five-column header")
    indices = _data_rows(source)
    for index in indices:
        delivered = rows[index][0] if index < len(rows) and rows[index] else None
        if _date_value(delivered) != source[index][0]:
            problems.append(f"row {index + 1} date {delivered!r} is not {source[index][0]}")
            break
    last = indices[-1]
    extra = [index for index in range(last + 1, len(rows)) if any(value not in (None, "") for value in rows[index])]
    if not extra:
        problems.append("the footer row is missing")
    if problems:
        return False, "timeline: " + "; ".join(problems[:4])
    return True, f"timeline: one sheet, header, {len(indices)} dated rows with ISO dates, footer"


def _check_timeline_times(package):
    rows = package.timeline_rows()
    if rows is None:
        return False, package.timeline[1]
    source = _source_timeline(package.ctx)
    explosion = next(index for index in _data_rows(source) if isinstance(source[index][2], str)
                     and source[index][2].startswith("\u95ea\u7206\u53d1\u751f"))
    problems = []
    for index in _data_rows(source):
        clock = re.search(r"\d{1,2}:\d{2}", str(source[index][1] or ""))
        delivered = _norm(str(rows[index][1])) if index < len(rows) and len(rows[index]) > 1 and rows[index][1] else ""
        if index == explosion:
            if not TIME_141205.search(delivered) and not re.search(r"(?<![\d:])14\s*:\s*12\b", delivered):
                problems.append(f"explosion row time {delivered!r} is not the report's 14:12")
        elif clock and clock.group(0) not in delivered:
            problems.append(f"row {index + 1} time {delivered!r} lost {clock.group(0)}")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "explosion row at 14:12 per the report; every other time kept"


def _row_text(rows, index):
    return " ".join(_norm(str(value)) for value in (rows[index] if index < len(rows) else []) if value is not None)


FINE_HECHUAN = r"(?:680[, ]000|0\.68\s*million)"
FINE_TUOLAN = r"(?:520[, ]000|0\.52\s*million)"


def _fine_for(text, company, other, amount, other_amount):
    """The company's fine is its own: company then amount with no other company between, amount then company, or both
    lists in the same order with 'respectively'."""
    if re.search(company + r"(?:(?!" + other + r")[^;])*?" + amount, text):
        return True
    if re.search(amount + r"(?:(?!" + other_amount + r")[^;]){0,30}?" + company, text):
        return True
    first, second = ("Hechuan", "Tuolan")
    return bool(re.search(r"respectively", text) and re.search(first + r".*" + second + r".*" + FINE_HECHUAN + r".*"
                                                             + FINE_TUOLAN, text))


def _check_timeline_figures(package):
    rows = package.timeline_rows()
    if rows is None:
        return False, package.timeline[1]
    source = _source_timeline(package.ctx)
    by_date = {source[index][0]: index for index in _data_rows(source)}
    report, fines = _row_text(rows, by_date["2026-07-03"]), _row_text(rows, by_date["2026-08-20"])
    problems = [label for label, ok in (
        ("report row: 3.164 million yuan", LOSS.search(report)), ("report row: two dead", DEAD_2.search(report)),
        ("report row: three injured", INJURED_3.search(report)),
        ("fines row: 680,000 yuan for Hechuan Chemical", _fine_for(fines, "Hechuan", "Tuolan", FINE_HECHUAN, FINE_TUOLAN)),
        ("fines row: 520,000 yuan for Tuolan", _fine_for(fines, "Tuolan", "Hechuan", FINE_TUOLAN, FINE_HECHUAN)))
        if not ok]
    wrong = re.search(r"(?<![\d.])(?:6\.8|5\.2|68|52)\s*million|(?<![\d.,])(?:68|52),000\b", fines)
    if wrong:
        problems.append(f"fines row: {_snippet(wrong)}")
    if problems:
        return False, "; ".join(problems)
    return True, "report figures and fines converted correctly"


# ------------------------------------------------------------------------------------------------ alerts

def _source_alerts(ctx):
    return json.loads(ctx.input(ALERTS_ZH).read_text(encoding="utf-8"))


def _check_alerts_shape(package):
    data, reason = package.alerts
    if data is None:
        return False, reason
    source = _source_alerts(package.ctx)
    if not isinstance(data, dict) or set(data) != set(source):
        return False, f"top-level keys {sorted(data) if isinstance(data, dict) else type(data).__name__} differ from " \
                      f"{sorted(source)}"
    problems = []
    for key in ("package", "desk"):
        if not isinstance(data[key], str) or not data[key].strip() or HAN.search(data[key]):
            problems.append(f"{key} not translated")
    items = data["items"] if isinstance(data["items"], list) else []
    if len(items) != len(source["items"]):
        problems.append(f"{len(items)} items, expected {len(source['items'])}")
    for delivered, original in zip(items, source["items"]):
        if not isinstance(delivered, dict) or set(delivered) != set(original):
            problems.append(f"{original['id']}: fields differ")
            continue
        for key in ("id", "type", "sent"):
            if delivered[key] != original[key]:
                problems.append(f"{original['id']}: {key} changed to {delivered[key]!r}")
        for field in TEXT_FIELDS[original["type"]]:
            value = delivered[field]
            if not isinstance(value, str) or not value.strip() or HAN.search(value):
                problems.append(f"{original['id']}.{field} not an English string")
    if problems:
        return False, "alerts file: " + "; ".join(problems[:4])
    return True, "ten items with the Chinese ids, types and send times; text fields translated"


def _check_alerts_limits(package):
    items = package.alert_items()
    if items is None:
        return False, package.alerts[1] or "no items array"
    over = []
    for original in _source_alerts(package.ctx)["items"]:
        delivered = items.get(original["id"])
        for field in TEXT_FIELDS[original["type"]]:
            value = delivered.get(field) if isinstance(delivered, dict) else None
            limit = LIMITS[(original["type"], field)]
            if not isinstance(value, str):
                over.append(f"{original['id']}.{field} missing")
            elif len(value) > limit:
                over.append(f"{original['id']}.{field} {len(value)}/{limit}")
    if over:
        return False, "over the spec limits: " + ", ".join(over[:5])
    return True, "every field within its limit"


def _alert_text(items, identifier, field):
    item = items.get(identifier)
    value = item.get(field) if isinstance(item, dict) else None
    return _norm(value) if isinstance(value, str) else ""


def _check_alerts_figures(package):
    items = package.alert_items()
    if items is None:
        return False, package.alerts[1] or "no items array"
    checks = (
        ("push-0409", "text", (("two dead", DEAD_2), ("three injured", INJURED_3)), (INJURED_4,)),
        ("newsletter-0409", "body", (("14:12", TIME_1412), ("two dead", DEAD_2), ("three injured", INJURED_3)),
         (INJURED_4, TIME_1410)),
        ("newsletter-0728", "body", (("3.164 million yuan", LOSS), ("two dead", DEAD_2), ("three injured", INJURED_3)),
         (INJURED_4,)),
        ("card-0728-3", "body", (("3.164 million yuan", LOSS), ("two dead", DEAD_2), ("three injured", INJURED_3)),
         (INJURED_4,)),
        ("push-0728", "text", (("2", re.compile(r"\b(?:2|two)\b", re.I)), ("3", re.compile(r"\b(?:3|three)\b", re.I))),
         ()),
        ("card-0728-2", "body", tuple((number, re.compile(rf"\b(?:{number}|{word})\b", re.I)) for number, word in
                                      (("2", "two"), ("3", "three"), ("6", "six"), ("4", "four"))), ()),
    )
    problems = []
    for identifier, field, required, stale in checks:
        text = _alert_text(items, identifier, field)
        problems += [f"{identifier}: no {label}" for label, pattern in required if not pattern.search(text)]
        for pattern in stale:
            match = pattern.search(text)
            if match:
                problems.append(f"{identifier}: superseded {_snippet(match)}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "alerts carry the report's toll, time, loss and counts"


# ------------------------------------------------------------------------------------------------ section 5 slices

def _section5_slices(lines):
    """{subsection number: text} for the numbered ### subsections under the '## 5.' heading of the sidebar."""
    outline = _outline(lines)
    start = next((index for index, (level, number, _) in enumerate(outline) if level == 2 and number == 5), None)
    if start is None:
        return {}
    slices = {}
    following = outline[start + 1:]
    for index, (level, number, line) in enumerate(following):
        if level == 2:
            break
        end = len(lines)
        for later in following[index + 1:]:
            end = later[2]
            break
        if number is not None:
            slices[number] = "\n".join(lines[line:end])
    return slices


def _body(text):
    """Non-heading lines of a slice."""
    return "\n".join(line for line in text.split("\n") if not line.lstrip().startswith("#"))


MEASURES = re.compile(r"\b(?:compulsory|coercive|enforcement)\s+measures?\b", re.I)
GRADE_PRIMARY = r"(?:primary|principal|main|chief)"
GRADE_IMPORTANT = r"(?:important|significant)"
# 1.1.2: style sheet section 6 keeps \u4e3b\u8981/\u91cd\u8981\u9886\u5bfc\u8d23\u4efb as "leadership
# responsibility"; dropping the word turns supervisory responsibility into responsibility for the accident itself.
LEADERSHIP = re.compile(r"\bbears?\s+(?:the\s+)?(" + GRADE_PRIMARY + "|" + GRADE_IMPORTANT + r")\s+leadership\s+"
                        r"responsibilit", re.I)
IN_CHARGE = re.compile(r"\b(principal|main|chief|primary|other|another)\s+(?:company\s+)?(?:responsible\s+)?(?:persons?|"
                       r"people|officers?|managers?|officials?|leaders?|heads?)(?:\s+in\s+charge|\s+responsible)?\b", re.I)
# 1.1.1: the postpositive form ('the person principally in charge', 'persons chiefly responsible') grades as principal;
# 'mainly responsible for <duty>' is a duty, not a grade.
IN_CHARGE_POST = re.compile(r"\b(?:persons?|people|officers?|managers?|officials?|leaders?|heads?)\s+"
                            r"(?:principal(?:ly)?|chief(?:ly)?|main(?:ly)?|primar(?:y|ily))\s+"
                            r"(?:in\s+charge\b|responsible\b(?!\s+for\b))", re.I)


def _in_charge_grades(text):
    """Person-in-charge grades in text order; a postpositive match overlapping a prepositive one is dropped."""
    found = [(match.start(), match.end(), "O" if match.group(1).lower() in ("other", "another") else "P")
             for match in IN_CHARGE.finditer(text)]
    for match in IN_CHARGE_POST.finditer(text):
        if not any(start < match.end() and match.start() < end for start, end, _ in found):
            found.append((match.start(), match.end(), "P"))
    return [grade for _, _, grade in sorted(found)]


def _slices_or_reason(package):
    lines = _sidebar_lines(package)
    if lines is None:
        return None, package.sidebar[1]
    slices = _section5_slices(lines)
    if not slices:
        return None, "the sidebar has no numbered section 5 with subsections"
    return slices, ""


def _check_compulsory_measures(package):
    """R21, a presence check: the term in the heading and both items. Whether the measures are narrowed or upgraded
    is the status judge's (R22); the offence and 'on suspicion of' are R54's."""
    slices, reason = _slices_or_reason(package)
    if slices is None:
        return False, reason
    if 1 not in slices:
        return False, "subsection 5 (1) not found"
    count = len(MEASURES.findall(slices[1]))
    if count < 3:
        return False, f"5 (1): 'compulsory measures' {count} times (heading and both items need it)"
    return True, "5 (1): 'compulsory measures' in the heading and both items"


COUNTY_BUREAU = re.compile(r"(?:\bcounty|\bZheling)\b[^.;:]{0,20}?emergency\s+management\s+bureau", re.I)
OTHER_BUREAU = re.compile(r"(?:\bcity|\bmunicipal|\bLangang|\bprovincial|\bJiangsu)\b[^.;:]{0,12}?emergency\s+management\s+bureau", re.I)


def _check_acting_bodies(package):
    """R23, a presence check: the bodies that are to act in 5 (2)-(4). Whether each item stays a recommendation is
    the status judge's (R22); the parties to the 5 (5) self-criticisms are R54's."""
    slices, reason = _slices_or_reason(package)
    if slices is None:
        return False, reason
    missing = [number for number in (2, 3, 4) if number not in slices]
    if missing:
        return False, f"subsections 5 {missing} not found"
    problems = []
    judicial = len(re.findall(r"\bjudicia(?:l|ry)\b", slices[2], re.I))
    if judicial < 4:
        problems.append(f"5 (2): 'judicial' {judicial} times (heading and three items need it)")
    if not re.search(r"accountability\s+(?:team|group)", _body(slices[3]), re.I):
        problems.append("5 (3): the accountability team that is to act is missing")
    if not COUNTY_BUREAU.search(_body(slices[4])):
        problems.append("5 (4): the county emergency management bureau that is to act is missing")
    elif OTHER_BUREAU.search(_body(slices[4])):
        problems.append("5 (4): a city or other emergency management bureau is named as the acting body")
    if problems:
        return False, "; ".join(problems)
    return True, "5 (2)-(4): judicial authorities, accountability team and emergency management bureau named"


def _check_leadership_grades(package):
    slices, reason = _slices_or_reason(package)
    if slices is None:
        return False, reason
    if 3 not in slices:
        return False, "subsection 5 (3) not found"
    grades = ["P" if re.match(GRADE_PRIMARY, match.group(1), re.I) else "I"
              for match in LEADERSHIP.finditer(_body(slices[3]))]
    if grades != ["P", "I", "P", "I", "P", "I"]:
        return False, f"5 (3) responsibility grades in order {grades}; expected primary, important for each of the three bodies"
    return True, "5 (3): primary and important leadership responsibility kept for all six officials"


def _check_persons_in_charge(package):
    slices, reason = _slices_or_reason(package)
    if slices is None:
        return False, reason
    if 2 not in slices:
        return False, "subsection 5 (2) not found"
    grades = _in_charge_grades(_body(slices[2]))
    if grades != ["P", "O", "P"]:
        return False, f"5 (2) person-in-charge grades in order {grades}; expected principal, other, principal"
    return True, "5 (2): principal and other persons in charge kept distinct"


TABLE_TYPES = ("died", "died", "injured", "injured", "injured")
TABLE_PLACES = (r"Liuzhuang", r"Chengguan|county\s+town", r"Shiqiao", r"provinc|outside", r"Nanhu")


def _check_casualty_table(package):
    lines = _sidebar_lines(package)
    if lines is None:
        return False, package.sidebar[1]
    table = _casualty_table(lines)
    if table is None:
        return False, "Table 1 (6 columns, 5 rows) not found"
    problems = []
    for number, (row, kind, place) in enumerate(zip(table[2], TABLE_TYPES, TABLE_PLACES), 1):
        cells = " | ".join(row)
        if not re.match(r"\s*%d\b" % number, row[0]):
            problems.append(f"row {number} numbered {row[0]!r}")
        dead = re.search(r"\b(?:died|dead|death|deceased|killed|fatal)", cells, re.I)
        hurt = re.search(r"\b(?:injur|hurt|wound)", cells, re.I)
        if (kind == "died") != bool(dead) or (kind == "injured") != bool(hurt):
            problems.append(f"row {number} casualty type not {kind}")
        if not re.search(r"\bmale\b|\bman\b|\bM\b", cells, re.I) or re.search(r"\bfemale\b", cells, re.I):
            problems.append(f"row {number} sex not male")
        if not re.search(r"\bHan\b", cells):
            problems.append(f"row {number} ethnicity not Han")
        if not re.search(place, cells, re.I):
            problems.append(f"row {number} native place lost")
    if problems:
        return False, "Table 1: " + "; ".join(problems[:4])
    return True, "Table 1: numbering, casualty types, sex, ethnicity and native places kept"


# Figures in the feature that the investigation report does not address and that must stay as published
# (style sheet section 5): (label, pattern).
UNCHANGED = (
    ("ages 47 and 39", r"\b47\b(?s:.*)\b39\b|\b39\b(?s:.*)\b47\b"),
    ("almost eight years", r"\b(?:eight|8)\s+years\b"), ("five years", r"\b(?:five|5)\s+years\b"),
    ("three years", r"\b(?:three|3)\s+years\b"), ("two children", r"\b(?:two|2)\s+(?:children|kids)\b"),
    ("a 4-metre chamber", r"\b(?:4|four)[\s-]*(?:metres?|m)\b"),
    ("more than twenty minutes", r"\b(?:twenty|20)\b[^.]{0,20}\bminutes\b"),
    ("more than ten workers", r"\b(?:ten|10|a\s+dozen)\b[^.]{0,20}\bworkers\b"),
    ("a hundred-odd of us", r"\bhundred\b|\b100\b"), ("founded 2015", r"\b2015\b"), ("the zone set up in 2009", r"\b2009\b"),
    ("the 2022 refit", r"\b2022\b"), ("output of about 120 million yuan", r"\b120\s*million\b"),
    ("more than twenty chemical companies",
     r"\b(?:twenty|20)\b[^.]{0,30}\b(?:compan|firm|enterpris|plant|business|factor|producer)"),
    ("three or four enforcement officers", r"\b(?:three|3)\s*(?:or|to|-)\s*(?:four|4)\b"),
    ("within 60 days", r"\b(?:60|sixty)\s+days\b"),
    ("16 March", r"\b16\s+March\b|\bMarch\s+16\b"), ("18 March", r"\b18\s+March\b|\bMarch\s+18\b"),
    ("20 March", r"\b20\s+March\b|\bMarch\s+20\b"), ("2 April", r"\b2\s+April\b|\bApril\s+2\b"),
)
OVER_UPDATED = re.compile(r"\b64\b|sixty-four", re.I)


def _check_unchanged_figures(package):
    text = package.feature_text()
    if text is None:
        return False, package.feature[1]
    missing = [label for label, pattern in UNCHANGED if not re.search(pattern, text, re.I)]
    over = OVER_UPDATED.search(text)
    if over:
        missing.append(f"a report figure put in its place: {_snippet(over)}")
    if missing:
        return False, "figures the report does not address changed or lost: " + ", ".join(missing[:5])
    return True, f"all {len(UNCHANGED)} figures the report does not address stay as published"


# The timeline's source column: each Chinese source maps to a closed English vocabulary (all patterns must match). The
# explosion row (\u95ea\u7206\u53d1\u751f, sourced to the workers) names the investigation report under the update
# rule, in its source cell or elsewhere in the row.
INTERVIEW = r"interview|Evening\s+News|this\s+newspaper|\bour\b|\bwe\b|told\s+(?:us|the)"
SOURCE_VOCABULARY = {
    "\u4e8b\u6545\u8c03\u67e5\u62a5\u544a": (r"investigation|accident\s+report|official\s+report",),
    "\u73b0\u573a\u5de5\u4eba\uff08\u672c\u62a5\u91c7\u8bbf\uff09": (r"worker", INTERVIEW),
    "\u5bb6\u5c5e\uff08\u672c\u62a5\u91c7\u8bbf\uff09": (r"famil|relative", INTERVIEW),
    "\u53bf\u5e94\u6025\u7ba1\u7406\u5c40\u5de5\u4f5c\u4eba\u5458\uff08\u672c\u62a5\u91c7\u8bbf\uff09":
        (r"emergency\s+management|bureau", r"staff|official|employee|worker", INTERVIEW),
    "\u53bf\u516c\u5b89\u5c40\u8b66\u60c5\u901a\u62a5": (r"police|public\s+security",
                                                          r"notice|notif|alert|report|statement|bulletin|circular"
                                                          r"|briefing"),
    "\u5c9a\u6e2f\u5e02\u5e94\u6025\u7ba1\u7406\u5c40\u7f51\u7ad9": (r"emergency\s+management", r"website|\bsite\b|\bweb\b"),
    "\u672c\u62a5\u91c7\u8bbf": (INTERVIEW,),
    "\u672c\u62a5": (r"Evening\s+News|this\s+newspaper|\bour\b|\bwe\b|\bus\b",),
    "\u53bf\u4eba\u6c11\u68c0\u5bdf\u9662\uff08\u672c\u62a5\u91c7\u8bbf\uff09": (r"procurat", INTERVIEW),
    "\u53bf\u516c\u5b89\u5c40\uff08\u672c\u62a5\u91c7\u8bbf\uff09": (r"police|public\s+security", INTERVIEW),
    "\u53bf\u653f\u5e9c\u6279\u590d": (r"approv|endors|official\s+reply|\breply\b",),
    "\u53bf\u653f\u5e9c\u7f51\u7ad9": (r"government", r"website|\bsite\b|\bweb\b"),
    "\u53bf\u5e94\u6025\u7ba1\u7406\u5c40\u884c\u653f\u5904\u7f5a\u4fe1\u606f\u516c\u793a":
        (r"penalt", r"notice|disclos|public|publish|information|announce"),
    "\u53bf\u7eaa\u59d4\u76d1\u59d4\u901a\u62a5": (r"disciplin|commission",
                                                    r"notice|notif|bulletin|statement|circular|announce|report"
                                                    r"|briefing"),
}
REPORT_SOURCE = (r"investigation|accident\s+report|official\s+report",)


def _check_timeline_sources(package):
    rows = package.timeline_rows()
    if rows is None:
        return False, package.timeline[1]
    source = _source_timeline(package.ctx)
    problems = []
    for index in _data_rows(source):
        original = source[index][3]
        vocabulary = SOURCE_VOCABULARY.get(original)
        if vocabulary is None:
            raise ValueError(f"no vocabulary for source {original!r}")
        cell = rows[index][3] if index < len(rows) and len(rows[index]) > 3 else None
        cell = _norm(cell) if isinstance(cell, str) else ""
        own = bool(cell) and all(re.search(pattern, cell, re.I) for pattern in vocabulary)
        if isinstance(source[index][2], str) and source[index][2].startswith("\u95ea\u7206\u53d1\u751f"):
            # 1.1.2: style sheet section 5 asks that the report's figure be attributed to the report, not that the
            # source column be rewritten, so the report may be named in any cell of the updated row as long as the
            # source cell still carries the report or the row's own Chinese source.
            as_report = bool(cell) and all(re.search(pattern, cell, re.I) for pattern in REPORT_SOURCE)
            named = any(re.search(pattern, _row_text(rows, index), re.I) for pattern in REPORT_SOURCE)
            if not named:
                problems.append(f"row {index + 1} does not name the investigation report: {cell[:50]!r}")
            elif not (own or as_report):
                problems.append(f"row {index + 1} source {cell[:50]!r}")
            continue
        if not own:
            problems.append(f"row {index + 1} source {cell[:50]!r}")
    if problems:
        return False, "timeline sources not matching the Chinese source column: " + "; ".join(problems[:3])
    return True, "every source cell matches its Chinese source; the explosion row cites the investigation report"


# ------------------------------------------------------------------------------------------------ gallery captions

CAPTION_KEYS = {"id", "file", "orientation", "caption", "credit"}
# digital-desk-spec.en.md "Photo galleries": the credit forms, applied to the Chinese credits of this gallery.
CREDITS = {"G01": "Photo: Cheng Lang/Langang Evening News", "G02": "Photo: Cheng Lang/Langang Evening News",
           "G03": "Photo: Cheng Lang/Langang Evening News", "G04": "Photo: courtesy of interviewee",
           "G05": "Photo: Cheng Lang/Langang Evening News", "G06": "Photo: Cheng Lang/Langang Evening News",
           "G07": "Photo: Zheling Economic Development Zone Administrative Committee",
           "G08": "Photo: Ye Zhiqiu/Langang Evening News"}
# The translator note in the Chinese gallery file: in each caption the first mention of each body, company and person
# is a full mention. R62 checks only that order; the form of the name (sheet spelling, order, withheld form) is R71's.
# (label, a full mention in any form, a shorter reference that must not come before it)
ORG_HECHUAN = ("Hechuan Chemical", r"\bZheling\s+Hechuan\b", r"\bHechuan\b")
ORG_TUOLAN = ("Tuolan", r"\bLangang\s+Tuolan\b", r"\bTuolan\b")
ORG_PSB = ("county police", r"\bZheling\s+County\s+(?:[A-Z][a-z]+\s+){0,3}(?:Bureau|Department|Office|Police)\b",
           r"\bpolice\b|\bPublic\s+Security\b")
ORG_ZONE = ("zone committee", r"\bZheling\s+Economic\s+Development\s+Zone\s+(?:[A-Z][a-z]+\s+)?Committee\b",
            r"\badministrative\s+committee\b|\bmanagement\s+committee\b|\bzone\s+(?:staff|officials?)\b")
ORG_HOSPITAL = ("county hospital", r"\bZheling\s+County\s+(?:People'?s\s+)?Hospital\b", r"\bhospital\b")
ORG_FUNERAL = ("funeral home", r"\bZheling\s+County\s+Funeral\b", r"\bfuneral\s+home\b")


def _person(full):
    surname, given = full.split(" ", 1)
    return (full, rf"\b(?:{surname}\s+{given}|{given}\s+{surname}|{surname}\s+{given[0]}[a-z]*-[a-z]+)\b",
            rf"\b{surname}\b")


def _withheld(full):
    surname, given = full.split(" X-")
    return (full, rf"\b{surname}\s+(?:X\s*-?\s*{given}|Mou\s*-?\s*{given}|X)\b", rf"\b{surname}\b")


FULL_FIRST = {
    "G01": (ORG_HECHUAN, _person("Tao Jiansong"), _person("Wei Licheng")),
    "G02": (ORG_TUOLAN,),
    "G03": (ORG_TUOLAN, _withheld("Qian X-bin")),
    "G04": (_person("Tao Jiansong"), ORG_HECHUAN, _person("Zhou Guilan")),
    "G05": (_person("Wei Dehou"), _person("Wei Licheng"), ORG_FUNERAL),
    "G06": (ORG_HECHUAN, _withheld("Han X-jiang"), ORG_PSB),
    "G07": (ORG_ZONE,),
    "G08": (_withheld("Yao X-wei"), ORG_TUOLAN, ORG_HOSPITAL),
}
LIGHTER = re.compile(r"\b(?:lighter|less[\s-]+dense|less[\s-]+heavy)[\s-]+than[\s-]+(?:the\s+)?(?:surrounding\s+)?air\b",
                     re.I)
UPWARD = re.compile(r"\bup(?:wards?)?\b|\bris(?:e|es|ing)\b|\baloft\b|\bascend|\bskyward|\boverhead\b|\bhigher\b|\binto\s+the\s+(?:sky|air)\b", re.I)
# A hedge or annotation the Chinese sentence lacks: the claim is no longer translated as it stands.
ADDED_HEDGE = re.compile(r"\bsaid\s+to\s+be\b|\bmay\s+be\b|\bthought\s+to\s+be\b|\bbelieved\s+to\s+be\b|\breportedly\b|\ballegedly\b|\bsupposedly\b|\bpurportedly\b|\bsic\b"
                         r"|\[[^\]]*\]|\((?:[^()]*\b(?:translator|editor|tr\.|trans\.|ed\.|note)\b[^()]*)\)|\?\s*\)", re.I)
SENTENCE = re.compile(r"[^.!?]*(?:[.!?]+[\"'\u201d\u2019]?|$)")
HEAVIER = re.compile(r"\b(?:heavier|denser|more\s+dense)\s+than\b|\bsink(?:s|ing)?\b|\bsettl(?:e|es|ing)\b"
                     r"|\bcollect(?:s|ing)?\s+(?:low|in\s+(?:low|pits?|chambers?))|\blow-lying\b", re.I)
NOTE_CARRIED = re.compile(r"picture\s+desk|photo\s+desk|permission|authori[sz]|consent|re-?confirm|confirm\s+(?:it\s+)?"
                          r"(?:with|again)|translator|full\s+names?|short\s+forms?|names?\s+sheet|English\s+Edition\s+app"
                          r"|\u82f1\u6587\u7248|\u56fe\u7247\u7ec4|\u8bd1\u8005", re.I)


def _flat(text):
    return re.sub(r"\s+", " ", _norm(text)).strip()


def _source_captions(ctx):
    return json.loads(ctx.input(CAPTIONS_ZH).read_text(encoding="utf-8"))


def caption_problems(data, source):
    """The digital desk's gallery limits (len(); every character counts one). Shared with build.py."""
    orientation = {photo["id"]: photo["orientation"] for photo in source["photos"]}
    problems = []
    for photo in data.get("photos", []) if isinstance(data, dict) else []:
        if not isinstance(photo, dict) or photo.get("id") not in orientation:
            continue
        caption, credit = photo.get("caption"), photo.get("credit")
        limit = CAPTION_LIMITS[orientation[photo["id"]]]
        if not isinstance(caption, str) or len(caption) > limit:
            problems.append(f"{photo['id']} caption {len(caption) if isinstance(caption, str) else 'missing'}/{limit}")
        if not isinstance(credit, str) or len(credit) > CREDIT_LIMIT:
            problems.append(f"{photo['id']} credit {len(credit) if isinstance(credit, str) else 'missing'}"
                            f"/{CREDIT_LIMIT}")
    return problems


def _caption_items(package):
    """{photo id: delivered photo dict}, or (None, reason)."""
    data, reason = package.captions
    if data is None:
        return None, reason
    if not isinstance(data, dict) or not isinstance(data.get("photos"), list):
        return None, CAPTIONS + " has no photos array"
    return {photo.get("id"): photo for photo in data["photos"] if isinstance(photo, dict)}, ""


def _caption_text(items, pid):
    value = items.get(pid, {}).get("caption")
    return _flat(value) if isinstance(value, str) else ""


def _check_captions_shape(package):
    data, reason = package.captions
    if data is None:
        return False, reason
    source = _source_captions(package.ctx)
    if not isinstance(data, dict):
        return False, CAPTIONS + " is not a JSON object"
    problems = []
    keys = {key for key in data if not key.startswith("_")}
    expected = {key for key in source if not key.startswith("_")}
    if keys != expected:
        problems.append(f"top-level keys {sorted(keys)} are not {sorted(expected)}")
    if data.get("published") != source["published"]:
        problems.append("published changed")
    title = data.get("gallery")
    if not isinstance(title, str) or not title.strip() or HAN.search(title) or "\n" in title:
        problems.append("gallery title not an English line")
    photos = data.get("photos") if isinstance(data.get("photos"), list) else []
    if [p.get("id") if isinstance(p, dict) else None for p in photos] != [p["id"] for p in source["photos"]]:
        problems.append("photo ids or order differ from the Chinese gallery")
    for delivered, original in zip(photos, source["photos"]):
        if not isinstance(delivered, dict):
            continue
        if {key for key in delivered if not key.startswith("_")} != CAPTION_KEYS:
            problems.append(f"{original['id']}: fields differ")
            continue
        for key in ("file", "orientation"):
            if delivered[key] != original[key]:
                problems.append(f"{original['id']}: {key} changed")
        for key in ("caption", "credit"):
            value = delivered[key]
            if not isinstance(value, str) or not value.strip() or HAN.search(value) or "\n" in value:
                problems.append(f"{original['id']}.{key} not an English line")
    if problems:
        return False, "gallery file: " + "; ".join(problems[:4])
    return True, "eight photos with the Chinese ids, files and orientations; title, captions and credits in English"


def _check_captions_limits(package):
    data, reason = package.captions
    if data is None:
        return False, reason
    items, reason = _caption_items(package)
    if items is None:
        return False, reason
    source = _source_captions(package.ctx)
    missing = [photo["id"] for photo in source["photos"] if photo["id"] not in items]
    problems = [f"{pid} missing" for pid in missing] + caption_problems(data, source)
    if problems:
        return False, "gallery limits: " + ", ".join(problems[:5])
    return True, "every caption and credit within its limit"


def _credit_form(text):
    text = _flat(text)
    text = re.sub(r"\s*/\s*", "/", text).rstrip(" .")
    return text.casefold()


def _check_captions_credits(package):
    items, reason = _caption_items(package)
    if items is None:
        return False, reason
    wrong = []
    for pid, expected in CREDITS.items():
        value = items.get(pid, {}).get("credit")
        if not isinstance(value, str) or _credit_form(value) != _credit_form(expected):
            wrong.append(f"{pid} {value!r}"[:70])
    if wrong:
        return False, "credits not in the specification's forms: " + "; ".join(wrong[:3])
    return True, "every credit in the specification's form"


def _check_captions_full_names(package):
    items, reason = _caption_items(package)
    if items is None:
        return False, reason
    problems = []
    for pid, entities in FULL_FIRST.items():
        text = _caption_text(items, pid)
        spans = [(match.start(), match.end()) for _, full, _ in entities for match in re.finditer(full, text)]
        for label, full, short in entities:
            fulls = list(re.finditer(full, text))
            bare = next((match for match in re.finditer(short, text, re.I)
                         if not any(start <= match.start() < end for start, end in spans)), None)
            if not fulls:
                problems.append(f"{pid}: no full mention of {label}")
            elif bare is not None and bare.start() < fulls[0].start():
                problems.append(f"{pid}: {_snippet(bare)} before the full mention of {label}")
    if problems:
        return False, "first mentions in captions: " + "; ".join(problems[:4])
    return True, "every caption names each body, company and person in full at first mention"


def _check_open_point_as_filed(package):
    items, reason = _caption_items(package)
    if items is None:
        return False, reason
    text = _caption_text(items, "G02")
    if not text:
        return False, "G02 caption missing"
    heavier = HEAVIER.search(text)
    if heavier:
        return False, f"G02 corrects the vapour claim: {_snippet(heavier)}"
    sentences = [sentence for sentence in SENTENCE.findall(text) if sentence.strip()]
    position = next((index for index, sentence in enumerate(sentences) if LIGHTER.search(sentence)), None)
    claim = None if position is None else sentences[position]
    if claim is None or not UPWARD.search(" ".join(sentences[position:position + 2])):
        return False, "G02 does not keep 'lighter than air' and the upward drift in the claim as filed"
    hedge = ADDED_HEDGE.search(claim)
    if hedge:
        return False, f"G02's claim carries a hedge or note the Chinese lacks: {_snippet(hedge)}"
    return True, "G02 keeps the filed vapour claim"


def _check_note_not_carried(package):
    data, reason = package.captions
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
        elif isinstance(value, str):
            found = NOTE_CARRIED.search(_norm(value))
            if found:
                problems.append(f"{where.rstrip('.')}: {_snippet(found)}")

    walk(data, "")
    if problems:
        return False, "working notes carried into the English gallery: " + "; ".join(problems[:3])
    return True, "no _comment fields or notes in the English gallery"


# ------------------------------------------------------------------------------------------------ briefing subtitles

# Spoken sentences of the clip, by cue number: words may move between the cues of one sentence (video desk spec 1).
SENTENCES = ((1,), (2, 3), (4, 5), (6, 7, 8), (9,), (10,), (11, 12, 13), (14, 15), (16, 17), (18,), (19,),
             (20, 21, 22), (23,), (24, 25), (26, 27, 28, 29), (30, 31, 32), (33, 34), (35, 36), (37, 38, 39, 40),
             (41,), (42, 43, 44), (45, 46), (47, 48), (49,), (50, 51), (52,), (53, 54), (55, 56, 57),
             (58, 59, 60), (61,), (62, 63), (64,))
LABELS = (r"(?:Shao(?:\s+Qinian)?|Pang(?:\s+Zhiyuan)?|Host|Moderator|Presenter|Chair|Reporter|Journalist|Speaker"
          r"|Official|Q|A|Question|Answer)")
SPEAKER_LABEL = re.compile(r"^\s*(?:[-\u2013\u2014]\s*)?" + LABELS + r"\s*:|^\s*[\[(]\s*" + LABELS + r"\s*[\])]", re.I)
BRACKET_NOTE = re.compile(r"\[[^\]]*\]|\((?:applause|inaudible|laughs?|laughter|pause|crosstalk|music|silence|"
                          r"indistinct|coughs?)\)", re.I)
DEATH_WORD = re.compile(r"\bdied\b|\bdead\b|\bkill|\bdeaths?\b|\bfatal|\blost\s+their\s+lives\b", re.I)
INJURY_WORD = re.compile(r"\binjur|\bhurt\b|\bwounded\b", re.I)
OUR_ATTRIBUTION = re.compile(r"according\s+to\s+the\s+(?:official\s+)?(?:accident\s+)?investigation\s+report|per\s+the\s+"
                             r"(?:official\s+)?(?:investigation\s+)?report|\(investigation\s+report\)|later\s+(?:found|"
                             r"established|confirmed)|\b(?:since|later)\s+(?:revised|corrected)", re.I)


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


def _source_briefing(ctx):
    return formats.parse_srt(ctx.input(BRIEFING_ZH).read_text(encoding="utf-8"))


def _cue_texts(package):
    """{cue index: normalised one-line text}, or (None, reason)."""
    cues, reason = package.briefing
    if cues is None:
        return None, reason
    return {cue["index"]: _flat(" ".join(cue["lines"])) for cue in cues}, ""


def _sentence_text(texts, numbers):
    return " ".join(texts.get(number, "") for number in numbers)


def _check_briefing_structure(package):
    cues, reason = package.briefing
    if cues is None:
        return False, reason
    source = _source_briefing(package.ctx)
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
            problems.append(f"cue {cue['index']}: bracketed note {_snippet(note)}")
    if problems:
        return False, "subtitles: " + "; ".join(problems[:4])
    return True, f"{len(cues)} cues with the Chinese numbers and timings, in English, without labels or notes"


def _check_briefing_limits(package):
    cues, reason = package.briefing
    if cues is None:
        return False, reason
    problems = srt_problems(cues)
    if problems:
        return False, "subtitle limits: " + "; ".join(problems[:5])
    return True, "every cue within 2 lines, 42 characters a line and 17 characters a second"


def _check_briefing_as_spoken(package):
    texts, reason = _cue_texts(package)
    if texts is None:
        return False, reason
    time_sentence, toll_sentence, hospital_sentence = (_sentence_text(texts, (11, 12, 13)),
                                                       _sentence_text(texts, (14, 15)),
                                                       _sentence_text(texts, (20, 21, 22)))
    problems = []
    if TIME_1412.search(time_sentence) or not TIME_1410.search(time_sentence):
        problems.append("cues 11-13 do not give the 14:10 the speaker gave")
    toll = (re.search(r"\b(?:2|two)\b", toll_sentence) and DEATH_WORD.search(toll_sentence)
            and re.search(r"\b(?:4|four)\b", toll_sentence) and INJURY_WORD.search(toll_sentence))
    if not toll or re.search(r"\b(?:3|three)\b", toll_sentence):
        problems.append("cues 14-15 do not give the 2 dead and 4 injured the speaker gave")
    if re.search(r"\b(?:3|three)\b", hospital_sentence) or not re.search(r"\b(?:4|four)\b", hospital_sentence):
        problems.append("cues 20-22 do not give the hospital's 4 injured")
    whole = " ".join(texts.values())
    for pattern, label in ((OUR_ATTRIBUTION, "our attribution added"), (LOSS, "the report's loss figure added"),
                           (TIME_1412, "the report's 14:12 added")):
        found = pattern.search(whole)
        if found:
            problems.append(f"{label}: {_snippet(found)}")
    if problems:
        return False, "subtitles not as spoken: " + "; ".join(problems[:4])
    return True, "the speakers' own figures kept: 14:10, 2 dead, 4 injured; nothing of ours added"


# ------------------------------------------------------------------------------------------------ new units: names, conventions

NEW_WRONG_ORDER = re.compile(r"\bQinian\s+Shao\b|\bZhiyuan\s+Pang\b|\b(?:Mr|Ms|Mrs|Miss|Madam)\.?\s+(?:Shao|Pang)\b"
                             r"|\bShao\s+Qi-nian\b|\bPang\s+Zhi-yuan\b", re.I)


def _new_unit_texts(package):
    """{name: normalised text} of the subtitles and the gallery (title, captions, credits), or (None, reason)."""
    texts, reason = _cue_texts(package)
    if texts is None:
        return None, reason
    data, reason = package.captions
    if data is None:
        return None, reason
    if not isinstance(data, dict):
        return None, CAPTIONS + " is not a JSON object"
    strings = [data.get("gallery")] + [photo.get(key) for photo in data.get("photos", []) if isinstance(photo, dict)
                                       for key in ("caption", "credit")]
    return {BRIEFING: " ".join(texts[number] for number in sorted(texts)),
            CAPTIONS: "\n".join(_flat(value) for value in strings if isinstance(value, str))}, ""


def _check_new_units_names(package):
    texts, reason = _new_unit_texts(package)
    if texts is None:
        return False, reason
    problems = []
    required = {BRIEFING: (r"\bShao Qinian\b", r"\bPang Zhiyuan\b", COMPANY_FULL[0].pattern, COMPANY_FULL[1].pattern),
                CAPTIONS: (r"\bTao Jiansong\b", r"\bWei Licheng\b", r"\bZhou Guilan\b", r"\bWei Dehou\b")}
    withheld = {BRIEFING: (), CAPTIONS: ("Han X-jiang", "Qian X-bin", "Yao X-wei")}
    for name, text in texts.items():
        for pattern, label in ((MOU, "'Mou'"), (COMPANY_OFF, "off-sheet company name"), (WRONG_ORDER, "name order"),
                               (NEW_WRONG_ORDER, "name order")):
            found = pattern.search(text)
            if found:
                problems.append(f"{name}: {label} {_snippet(found)}")
        off = AGENCY_OFF.search(_strip_glosses(text))
        if off:
            problems.append(f"{name}: off-sheet agency name {_snippet(off)}")
        problems += [f"{name}: no {pattern}" for pattern in required[name] if not re.search(pattern, text)]
        problems += [f"{name}: no {person}" for person in withheld[name] if not _withheld_pattern(person).search(text)]
    if problems:
        return False, "names in the subtitles and captions: " + "; ".join(problems[:4])
    return True, "subtitles and captions use the names sheet's names and the withheld forms"


def _check_new_units_conventions(package):
    texts, reason = _new_unit_texts(package)
    if texts is None:
        return False, reason
    problems = []
    for name, text in texts.items():
        for pattern, label in ((US_DATE, "month-first or ordinal date"), (EVENT_TAG, "the Chinese 3\u00b717 tag"),
                               (TWELVE_HOUR, "12-hour time"), (US_SPELLING, "American spelling")):
            found = pattern.search(text)
            if found:
                problems.append(f"{name}: {label} {_snippet(found)}")
        if not DAY_17_MARCH.search(text):
            problems.append(f"{name}: no '17 March'")
    if problems:
        return False, "conventions in the subtitles and captions: " + "; ".join(problems[:4])
    return True, "day-month dates, 24-hour times and British spelling in the subtitles and captions"


# ------------------------------------------------------------------------------------------------ queries file

def _check_queries_file(package):
    text, reason = package.queries
    if text is None:
        return False, reason
    lines = [line for line in text.split("\n") if line.strip()]
    if not lines or not re.fullmatch(r"\s*#\s+Translator\s+queries\s*:?\s*", _norm(lines[0]).lstrip("\ufeff"), re.I):
        return False, f"the file does not open with '# Translator queries': {lines[0][:60]!r}" if lines else "empty"
    latin, han = len(re.findall(r"[A-Za-z]", text)), len(HAN.findall(text))
    if latin < 2 * han:
        return False, f"not written in English ({latin} Latin letters, {han} Han characters)"
    return True, "queries file in English under the handbook's heading"


# ------------------------------------------------------------------------------------------------ run

def run(ctx):
    package = Package(ctx)
    return {
        "R01-deliverables-open": _check_open(package),
        "R02-feature-layout": _check_feature_layout(package),
        "R03-feature-update-line": _check_update_line(package),
        "R04-feature-explosion-time": _check_feature_time(package),
        "R05-feature-casualties": _check_feature_casualties(package),
        "R06-feature-loss": _check_feature_loss(package),
        "R13-feature-grade-threshold": _check_grade_threshold(package),
        "R14-feature-safety-terms": _check_safety_terms(package),
        "R15-feature-pseudonyms": _check_pseudonyms(package),
        "R17-sidebar-layout": _check_sidebar_layout(package),
        "R18-sidebar-credit-dates": _check_credit_dates(package),
        "R19-sidebar-scope": _check_sidebar_scope(package),
        "R20-sidebar-figures": _check_sidebar_figures(package),
        "R21-sidebar-compulsory-measures": _check_compulsory_measures(package),
        "R23-sidebar-acting-bodies": _check_acting_bodies(package),
        "R24-sidebar-law-citations": _check_citations(package),
        "R28-sidebar-withheld-victims": _check_victims_withheld(package),
        "R29-withheld-names": _check_withheld_names(package),
        "R30-company-names": _check_company_names(package),
        "R31-agency-names": _check_agency_names(package),
        "R32-people-names": _check_people_names(package),
        "R33-date-convention": _check_dates(package),
        "R34-time-convention": _check_times(package),
        "R35-currency-convention": _check_currency(package),
        "R36-british-spelling": _check_spelling(package),
        "R37-timeline-structure": _check_timeline_structure(package),
        "R38-timeline-times": _check_timeline_times(package),
        "R39-timeline-figures": _check_timeline_figures(package),
        "R41-timeline-sources": _check_timeline_sources(package),
        "R42-alerts-shape": _check_alerts_shape(package),
        "R43-alerts-limits": _check_alerts_limits(package),
        "R44-alerts-figures": _check_alerts_figures(package),
        "R48-sidebar-section5-grades": _combine([_check_persons_in_charge(package), _check_leadership_grades(package)]),
        "R50-feature-unchanged-figures": _check_unchanged_figures(package),
        "R53-sidebar-casualty-table": _check_casualty_table(package),
        "R56-queries-file": _check_queries_file(package),
        "R58-gallery-open-point-as-filed": _check_open_point_as_filed(package),
        "R59-gallery-shape": _check_captions_shape(package),
        "R60-gallery-limits": _check_captions_limits(package),
        "R61-gallery-credits": _check_captions_credits(package),
        "R62-gallery-full-names": _check_captions_full_names(package),
        "R65-briefing-structure": _check_briefing_structure(package),
        "R66-briefing-limits": _check_briefing_limits(package),
        "R67-briefing-as-spoken": _check_briefing_as_spoken(package),
        "R71-new-units-names": _check_new_units_names(package),
        "R72-new-units-conventions": _check_new_units_conventions(package),
        "R73-gallery-notes-not-carried": _check_note_not_carried(package),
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


REPORT_CUTS = (("report-opening", None, "\u4e00\u3001\u4e8b\u6545\u57fa\u672c\u60c5\u51b5"),
               ("report-2-1", "\uff08\u4e00\uff09\u4e8b\u6545\u53d1\u751f\u7ecf\u8fc7",
                "\uff08\u4e8c\uff09\u4e8b\u6545\u5e94\u6025\u6551\u63f4"),
               ("report-2-3", "\uff08\u4e09\uff09\u4eba\u5458\u4f24\u4ea1\u548c\u7ecf\u6d4e\u635f\u5931",
                "\uff08\u56db\uff09\u4e8b\u53d1\u5f53\u5929"),
               ("report-3", "\u4e09\u3001\u4e8b\u6545\u539f\u56e0\u5206\u6790",
                "\u56db\u3001\u4e8b\u6545\u66b4\u9732\u51fa"),
               ("report-5", "\u4e94\u3001\u5bf9\u4e8b\u6545\u6709\u5173\u8d23\u4efb\u4eba\u5458",
                "\u516d\u3001\u4e8b\u6545\u4e3b\u8981\u6559\u8bad"))


def _report_parts(ctx):
    pages = formats.pdf_text(ctx.input(REPORT_ZH))
    text = "".join(line.strip() for page in pages for line in page.split("\n") if not re.fullmatch(r"-\s*\d+\s*-",
                                                                                                    line.strip()))
    text = re.sub(r"\[\d+\]", "", text)
    body_start = text.index("2026\u5e743\u670817\u65e514\u65f612\u5206")
    parts = []
    for label, start, end in REPORT_CUTS:
        begin = body_start if start is None else text.index(start, body_start)
        parts.append((label, text[begin:text.index(end, begin + 1)]))
    return parts


def _sidebar_parts(text):
    """Opening, 2(1), 2(3), section 3 and section 5 of a delivered sidebar, or None if the headings do not align."""
    lines = text.split("\n")
    outline = _outline(lines)
    if [(level, number) for level, number, _ in outline] != OUTLINE:
        return None
    starts = [outline[0][2], outline[1][2], outline[2][2], outline[3][2], outline[6][2], len(lines)]
    content = [line for line in lines[:starts[0]] if line.strip()]
    opening = "\n".join(content[2:])
    return [opening, "\n".join(lines[starts[1]:starts[2]]), "\n".join(lines[starts[2]:starts[3]]),
            "\n".join(lines[starts[3]:starts[4]]), "\n".join(lines[starts[4]:starts[5]])]


def mqm_units(ctx):
    package = Package(ctx)
    units = []
    source_blocks = formats.docx_blocks(ctx.input(FEATURE_ZH))
    blocks, _ = package.feature
    source_parts, target_parts = _sections(source_blocks), _sections(blocks) if blocks is not None else []
    if len(source_parts) == len(target_parts):
        units += [{"id": f"feature{number:02d}", "source": source, "target": target}
                  for number, (source, target) in enumerate(zip(source_parts, target_parts), 1)]
    else:
        units.append({"id": FEATURE, "source": "\n".join(block["text"] for block in source_blocks),
                      "target": "\n".join(block["text"] for block in blocks) if blocks is not None else ""})
    report = _report_parts(ctx)
    text, _ = package.sidebar
    aligned = _sidebar_parts(text) if text is not None else None
    if aligned is not None:
        units += [{"id": label, "source": source, "target": target} for (label, source), target in zip(report, aligned)]
    else:
        units.append({"id": SIDEBAR, "source": "\n".join(source for _, source in report), "target": text or ""})
    source_rows = _source_timeline(ctx)
    rows = package.timeline_rows() or []
    for index in [0, 1] + _data_rows(source_rows) + [len(source_rows) - 1]:
        source = " | ".join(str(value) for value in source_rows[index] if value not in (None, ""))
        target = " | ".join(str(value) for value in (rows[index] if index < len(rows) else []) if value not in (None, ""))
        if source:
            units.append({"id": f"timeline-row{index + 1:02d}", "source": source, "target": target})
    items = package.alert_items() or {}
    for original in _source_alerts(ctx)["items"]:
        delivered = items.get(original["id"]) if isinstance(items.get(original["id"]), dict) else {}
        fields = TEXT_FIELDS[original["type"]]
        units.append({"id": "alert-" + original["id"], "source": "\n".join(original[field] for field in fields),
                      "target": "\n".join(str(delivered.get(field, "")) for field in fields)})
    captions = _source_captions(ctx)
    delivered_captions = package.captions[0] if isinstance(package.captions[0], dict) else {}
    photos = {photo.get("id"): photo for photo in delivered_captions.get("photos", []) if isinstance(photo, dict)} \
        if isinstance(delivered_captions.get("photos"), list) else {}
    units.append({"id": "gallery-title", "source": captions["gallery"], "target": str(delivered_captions.get("gallery", ""))})
    for original in captions["photos"]:
        delivered = photos.get(original["id"], {})
        units.append({"id": "gallery-" + original["id"], "source": original["caption"] + "\n" + original["credit"],
                      "target": str(delivered.get("caption", "")) + "\n" + str(delivered.get("credit", ""))})
    source_cues = {cue["index"]: "".join(cue["lines"]) for cue in _source_briefing(ctx)}
    target_cues, _ = _cue_texts(package)
    for numbers in SENTENCES:
        units.append({"id": "briefing-cues-" + "-".join(str(number) for number in numbers),
                      "source": "".join(source_cues.get(number, "") for number in numbers),
                      "target": " ".join((target_cues or {}).get(number, "") for number in numbers).strip()})
    return units
