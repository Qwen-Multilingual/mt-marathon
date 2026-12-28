"""Deterministic checks and MQM unit alignment for fomc-wire-en-zh."""
import datetime
import json
import math
import re

from tools.mtm import formats

TRANSCRIPT = "press-conference-transcript.zh-CN.docx"
STORY = "main-story.zh-CN.docx"
ANALYSIS = "analysis.zh-CN.docx"
HIGHLIGHTS = "highlights.zh-CN.docx"
STATEMENT = "statement.zh-CN.docx"
SEP = "sep-table.zh-CN.xlsx"
ALERTS = "alerts.zh-CN.json"
QUERIES = "desk-queries.en.md"
NOTICE = "correction-notice.zh-CN.md"
# 1.3.0: inputs are keyed by their path in the desk's folders
TRANSCRIPT_EN = "fed/press-conference-transcript.en.docx"
STORY_EN = "desk/main-story-2.en.docx"  # the write-through, the filing to translate
STORY1_EN = "desk/main-story-1.en.docx"
PUBLISHED = "published/main-story-1.zh-CN.docx"
ANALYSIS_EN = "desk/analysis.en.docx"
HIGHLIGHTS_EN = "desk/highlights.en.docx"
STATEMENT_EN = "fed/statement.en.docx"
SEP_EN = "fed/sep-table.en.xlsx"
ALERTS_EN = "desk/alerts.en.json"
DOCUMENTS = ((TRANSCRIPT, TRANSCRIPT_EN), (STORY, STORY_EN), (ANALYSIS, ANALYSIS_EN), (HIGHLIGHTS, HIGHLIGHTS_EN),
             (STATEMENT, STATEMENT_EN))

# ------------------------------------------------------------------------------------- the alerts specification
# alerts-spec.en.md 2: U+0020-U+007E count half a unit, every other character one unit; the field total is rounded up.
LIMITS = {"flash": {"text": 26}, "push": {"title": 13, "body": 55}, "weibo": {"text": 88}}
TEXT_FIELDS = {"flash": ("text",), "push": ("title", "body"), "weibo": ("text",)}
COPIED_FIELDS = ("id", "type", "sent")
PLACEHOLDER = re.compile(r"\{[A-Za-z_]+\}")
ANY_BRACES = re.compile(r"[{\uff5b][^{}\uff5b\uff5d]*[}\uff5d]")
HASHTAG = re.compile(r"#\u7f8e\u8054\u50a8\u89c2\u5bdf#\s")


def units(text):
    """Units of `text` under the alerts specification's counting rule (section 2)."""
    half = sum(1 for ch in text if 0x20 <= ord(ch) <= 0x7E)
    return math.ceil(half / 2 + (len(text) - half))


def placeholders(text):
    return sorted(PLACEHOLDER.findall(text))


# ------------------------------------------------------------------------------------------------------- patterns
FOLD = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff0e\uff05\uff1a\uff08\uff09\uff0f\uff0d\uff0c\u2236\u30fb\u2027\u2022\u2219", "0123456789.%:()/-,:\u00b7\u00b7\u00b7\u00b7")
SPACES = re.compile(r"[ \t\u00a0\u2009\u202f\u3000]+")
HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff]")
DASH = re.compile(r"(?:\u2014\u2014|\u2014|\u2015|\uff0d\uff0d|--|\u2013)+")  # a dash run: ——, —, ―, －－, --
CN_DIGITS = {"2": "[\u4e8c\u4e24]", "3": "\u4e09", "6": "\u516d", "10": "\u5341", "12": "\u5341\u4e8c", "18": "\u5341\u516b", "20": "\u4e8c\u5341", "50": "\u4e94\u5341",
             "90": "\u4e5d\u5341", "110": "\u4e00\u767e\u4e00\u5341"}
CN_NUMERAL = "\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u4e24\u767e\u96f6"
# 12比0, 12:0, 12-0, 12票对0票, 12票赞成、0票反对, 12∶0
VOTE = re.compile(r"12\s*(?:\u6bd4|:|\u2236|-|\u2013|\u2014|\u2015|~|\uff5e|\u7968\u5bf9|\u7968\u8d5e\u6210[\u3001\uff0c,]?)\s*0(?!\d)")
# a range 3.75%-4.00% with its decimals: -, –, —, ~, ～, 至, 到
RANGE_STORY = re.compile(r"3\.75\s*%?\s*(?:-|\u2013|\u2014|~|\uff5e|\u81f3|\u5230)\s*4\.00\s*%")
RANGE_FED = re.compile(r"3\.75\s*%?\s*(?:-|\u2013|\u2014|~|\uff5e|\u81f3|\u5230|\u548c|\u4e0e|\u53ca)\s*4(?![.\d])\s*%")
# 1.4.1: style sheet 5, a rate keeps the decimals the English gives it ('3-3/4 to 4 percent': 4%, not 4.00%), and the
# Figure 2 note's nearest 1/8 percentage point is 0.125\u4e2a\u767e\u5206\u70b9 (the Fed's unit in an official text)
NOTE_EIGHTH = re.compile(r"(?<![\d.])0\.125\s*\u4e2a\s*\u767e\u5206\u70b9")
QUARTER_STORY = re.compile(r"25\s*\u4e2a?\s*\u57fa\u70b9|0\.25\s*\u4e2a?\s*\u767e\u5206\u70b9")
FED_POINT = re.compile(r"0\.25\s*\u4e2a?\s*(?:\u767e\u5206)?\u70b9")
BAD_POINT = re.compile(r"0\.25\s*%")
BASIS = re.compile(r"\u57fa\u70b9")
FRACTION = re.compile(r"(?<![\d/])\d+\s*/\s*\d+(?![\d/])|[\u00bc\u00bd\u00be\u215b]|\u56db\u5206\u4e4b|\u516b\u5206\u4e4b|\u4e8c\u5206\u4e4b")
BEIJING = re.compile(r"\u5317\u4eac")
EASTERN = re.compile(r"\u7f8e(?:\u56fd)?\u4e1c(?:\u90e8)?(?:\u590f\u4ee4)?\u65f6(?:\u95f4)?|EDT|(?<![A-Za-z])ET(?![A-Za-z])")
TWO_PM = re.compile(r"(?:\u4e0b\u5348|\u5348\u540e)?\s*(?:2|\u4e24)\s*(?::00|\u65f6|\u70b9)|14\s*(?::00|\u65f6|\u70b9)")
TWO_AM = r"(?<![\d:])(?:0?2\s*(?::00|\u65f6|\u70b9)|\u4e24\s*\u70b9)"
BJ_DATE = r"(?:9\s*\u6708\s*|(?<!\d))17\s*\u65e5"
BEIJING_2AM = re.compile(r"\u5317\u4eac\u65f6\u95f4[^\u3002\uff1b\uff0c;]{0,20}?" + BJ_DATE + r"[^\u3002\uff1b\uff0c;]{0,12}?" + TWO_AM + "|\u5317\u4eac\u65f6\u95f4[^\u3002\uff1b\uff0c;]{0,12}?" + TWO_AM + r"[^\u3002\uff1b\uff0c;]{0,12}?" + BJ_DATE)
WRONG_BEIJING = re.compile(r"\u5317\u4eac\u65f6\u95f4\s*(?:2026\s*\u5e74\s*)?9\s*\u6708\s*1[68]\s*\u65e5|\u5317\u4eac\u65f6\u95f4[^\uff0c\u3002\uff1b]{0,12}(?:0?3|\u4e09|0?1|\u4e00)\s*(?::00|\u65f6|\u70b9)")
WEDNESDAY = re.compile(r"\u5468\u4e09|\u661f\u671f\u4e09|\u793c\u62dc\u4e09")
THURSDAY = re.compile(r"\u5468\u56db|\u661f\u671f\u56db|\u793c\u62dc\u56db")
FRIDAY = re.compile(r"\u5468\u4e94|\u661f\u671f\u4e94|\u793c\u62dc\u4e94")
# Chinese dates: 2026年9月17日; month-day 9月17日 and runs 10月27日至28日 / 10月27至28日 / 10月27日和28日
ZH_DATE = re.compile(r"(?:(\d{4})\s*\u5e74\s*)?(\d{1,2})\s*\u6708\s*(\d{1,2})(?!\d)\s*(\u65e5|\u53f7)?((?:\s*(?:\u81f3|\u5230|-|\u2013|\u2014|~|\uff5e|\u548c|\u3001)\s*\d{1,2}(?!\d|\s*\u6708)\s*(?:\u65e5|\u53f7)?)*)")
ISO_DATE = re.compile(r"(?<!\d)(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)")
NUMERIC_DATE = re.compile(r"(?<![\d/.])\d{1,2}/\d{1,2}(?:/\d{2,4})?(?![\d/])|(?<![\d.])\d{1,2}\.\d{1,2}\.(?:19|20)\d{2}(?!\d)")
QUOTED = re.compile(r"\u201c([^\u201c\u201d]+)\u201d|\u300c([^\u300c\u300d]+)\u300d|\"([^\"]+)\"|\u300e([^\u300e\u300f]+)\u300f|\u2018([^\u2018\u2019]+)\u2019|(?<![A-Za-z])'([^']+)'(?![A-Za-z])")
ELLIPSIS = re.compile(r"\u2026\u2026|\u2026|\.\.\.|\u3002\u3002\u3002")
PUNCT = re.compile(r"[^\w]|_", re.U)
SUPERSCRIPTS = "\u00b9\u00b2\u00b3\u2074"
NUMERIC_CELL = re.compile(r"\u00b1?\d+\.\d+(?:\u2013\d+\.\d+)?|\d{1,2}")
YEAR_CELL = re.compile(r"20\d\d")

# Chair, moderator and reporter labels at the start of a transcript turn
EN_LABEL = re.compile(r"(CHAIRMAN WARSH|MODERATOR|REPORTER (\d+)(?: \(([A-Z ]+)\))?)\.\s")
ZH_LABEL = re.compile(r"\s*(?:((?:\u7f8e\u8054\u50a8)?\u4e3b\u5e2d\s*(?:\u51ef\u6587\s*\u00b7\s*)?\u6c83\u4ec0|\u6c83\u4ec0\s*\u4e3b\u5e2d|(?:\u51ef\u6587\s*\u00b7\s*)?\u6c83\u4ec0)|(\u4e3b\u6301\u4eba)|\u8bb0\u8005\s*(\d+|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+)\s*([\uff08(][^\uff09)]*[\uff09)])?)\s*[\uff1a:\u3002.]")
# R03's turn labels: ZH_LABEL's, or a reporter label in square brackets followed by a colon ([记者6]：, 【记者1（电视网）】：)
ZH_TURN_LABEL = re.compile(r"\s*(?:(?:((?:\u7f8e\u8054\u50a8)?\u4e3b\u5e2d\s*(?:\u51ef\u6587\s*\u00b7\s*)?\u6c83\u4ec0|\u6c83\u4ec0\s*\u4e3b\u5e2d|(?:\u51ef\u6587\s*\u00b7\s*)?\u6c83\u4ec0)|(\u4e3b\u6301\u4eba)|\u8bb0\u8005\s*(\d+|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+)\s*([\uff08(][^\uff09)]*[\uff09)])?)\s*[\uff1a:\u3002.]|[\[\uff3b\u3010]\s*\u8bb0\u8005\s*(\d+|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+)\s*([\uff08(][^\uff09)]*[\uff09)])?\s*[\]\uff3d\u3011]\s*[\uff1a:])")
ZH_NUMBERS = {"\u4e00": 1, "\u4e8c": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6, "\u4e03": 7, "\u516b": 8, "\u4e5d": 9, "\u5341": 10, "\u5341\u4e00": 11,
              "\u5341\u4e8c": 12, "\u5341\u4e09": 13, "\u5341\u56db": 14, "\u5341\u4e94": 15, "\u5341\u516d": 16, "\u5341\u4e03": 17}
BRACKET_LABEL = re.compile(r"[\[\uff3b\u3010]\s*\u8bb0\u8005\s*(?:\d+|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+)[^\]\uff3d\u3011]*[\]\uff3d\u3011]")
BRACKET_ANY = re.compile(r"[\[\uff3b\u3010][^\]\uff3b\u3011\[\u3010\uff3d]*[\]\uff3d\u3011]")
LABEL_NUMBER = re.compile(r"\u8bb0\u8005\s*(?:\d+|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+)")
EN_LABEL_NUMBER = re.compile(r"(?:REPORTER|Reporter)\s+\d+")
# English disfluency dashes the style sheet's transcript rule marks (repetitions, false starts, self-corrections,
# breaks); each is found in its English turn and that turn's Chinese must carry at least as many dashes.
DISFLUENCIES = ("growth\u2014strong", "jobless\u2014the jobless", "a\u2014it\u2019s a\u2014it\u2019s",
                "before\u2014I\u2019ll repeat", "the\u2014on the discussion", "So\u2014but", "won\u2019t\u2014I won\u2019t",
                "trends\u2014I said", "led\u2014lend", "meeting, or\u2014", "the\u2014our mandate",
                "12]\u2014[inaudible]", "[inaudible]\u2014the mic", "don\u2019t\u2014I don\u2019t", "I\u2014that I",
                "do\u2014I want", "a\u2014on a timelier")
DASHES_IN = {"a\u2014it\u2019s a\u2014it\u2019s": 2}

# Glossary terms (policy-glossary.csv) each deliverable must use; the superseded entry
TERMS = {
    STATEMENT: ("\u8054\u90a6\u516c\u5f00\u5e02\u573a\u59d4\u5458\u4f1a", "\u8054\u90a6\u57fa\u91d1\u5229\u7387", "\u76ee\u6807\u533a\u95f4", "\u51c6\u5907\u91d1\u4f59\u989d\u5229\u7387", "\u5e38\u8bbe\u9694\u591c\u56de\u8d2d\u534f\u8bae\u64cd\u4f5c",
                "\u9694\u591c\u9006\u56de\u8d2d\u534f\u8bae\u64cd\u4f5c", "\u62a5\u4ef7\u5229\u7387", "\u6bcf\u5bb6\u4ea4\u6613\u5bf9\u624b\u9650\u989d", "\u4e00\u7ea7\u4fe1\u8d37\u5229\u7387", "\u4ea4\u6613\u5ba4", "\u7ebd\u7ea6\u8054\u90a6\u50a8\u5907\u94f6\u884c",
                "\u7cfb\u7edf\u516c\u5f00\u5e02\u573a\u8d26\u6237", "\u56fd\u5185\u653f\u7b56\u6307\u4ee4", "\u77ed\u671f\u56fd\u503a", "\u673a\u6784\u8bc1\u5238", "\u5145\u8db3\u51c6\u5907\u91d1", "\u53cc\u91cd\u4f7f\u547d",
                "\u7f8e\u56fd\u8054\u90a6\u50a8\u5907\u7cfb\u7edf\u7406\u4e8b\u4f1a"),
    TRANSCRIPT: ("\u8054\u90a6\u57fa\u91d1\u5229\u7387", "\u76ee\u6807\u533a\u95f4", "\u53cc\u91cd\u4f7f\u547d", "\u5145\u8db3\u51c6\u5907\u91d1", "\u7ecf\u6d4e\u9884\u6d4b\u6458\u8981", "\u4e2d\u6027\u5229\u7387", "\u524d\u77bb\u6307\u5f15",
                 "\u70b9\u9635\u56fe", "\u5145\u5206\u5c31\u4e1a", "\u4ef7\u683c\u7a33\u5b9a", "\u9650\u5236\u6027", "\u6770\u514b\u900a\u970d\u5c14"),
    STORY: ("\u8054\u90a6\u57fa\u91d1\u5229\u7387", "\u76ee\u6807\u533a\u95f4", "\u51c6\u5907\u91d1\u4f59\u989d\u5229\u7387", "\u4e00\u7ea7\u4fe1\u8d37\u5229\u7387", "\u8d34\u73b0\u7a97\u53e3", "\u5e38\u8bbe\u9694\u591c\u56de\u8d2d\u534f\u8bae\u64cd\u4f5c",
            "\u9694\u591c\u9006\u56de\u8d2d\u534f\u8bae\u64cd\u4f5c", "\u62a5\u4ef7\u5229\u7387", "\u51ef\u6587\u00b7\u6c83\u4ec0", "\u7279\u6717\u666e", "\u524d\u77bb\u6307\u5f15", "\u5145\u5206\u5c31\u4e1a", "\u6838\u5fc3PCE\u901a\u80c0"),
    ANALYSIS: ("\u51ef\u6587\u00b7\u6c83\u4ec0", "\u524d\u77bb\u6307\u5f15", "\u4e2d\u6027\u5229\u7387", "\u70b9\u9635\u56fe", "\u8054\u90a6\u57fa\u91d1\u5229\u7387", "\u5145\u5206\u5c31\u4e1a", "\u7279\u6717\u666e", "\u6770\u514b\u900a\u970d\u5c14"),
    HIGHLIGHTS: ("\u51ef\u6587\u00b7\u6c83\u4ec0", "\u8054\u90a6\u57fa\u91d1\u5229\u7387", "\u76ee\u6807\u533a\u95f4", "\u53cc\u91cd\u4f7f\u547d", "\u524d\u77bb\u6307\u5f15", "\u4e2d\u6027\u5229\u7387", "\u5145\u5206\u5c31\u4e1a"),
}
ALTERNATIVE_TERMS = {"\u7ebd\u7ea6\u8054\u90a6\u50a8\u5907\u94f6\u884c": ("\u7ebd\u7ea6\u8054\u50a8",), "\u7f8e\u56fd\u8054\u90a6\u50a8\u5907\u7cfb\u7edf\u7406\u4e8b\u4f1a": ("\u7f8e\u8054\u50a8\u7406\u4e8b\u4f1a",),
                     "\u51ef\u6587\u00b7\u6c83\u4ec0": ("\u6c83\u4ec0",)}  # policy-glossary.csv row 6: short form allowed
TERM_PATTERNS = {"\u5145\u8db3\u51c6\u5907\u91d1": r"\u5145\u8db3\u7684?\u51c6\u5907\u91d1", "\u6bcf\u5bb6\u4ea4\u6613\u5bf9\u624b\u9650\u989d": r"\u6bcf\u5bb6\u4ea4\u6613\u5bf9\u624b\u7684?\u9650\u989d"}
STORY_BODY_TERMS = (("\u7ebd\u7ea6\u8054\u90a6\u50a8\u5907\u94f6\u884c", "\u7ebd\u7ea6\u8054\u50a8"), ("\u7f8e\u8054\u50a8\u7406\u4e8b\u4f1a", "\u7f8e\u56fd\u8054\u90a6\u50a8\u5907\u7cfb\u7edf\u7406\u4e8b\u4f1a", "\u7406\u4e8b\u4f1a"))
ALERT_TERMS = ("\u8054\u90a6\u57fa\u91d1\u5229\u7387", "\u51c6\u5907\u91d1\u4f59\u989d\u5229\u7387", "\u4e00\u7ea7\u4fe1\u8d37\u5229\u7387", "\u524d\u77bb\u6307\u5f15", "\u5145\u5206\u5c31\u4e1a", "\u9650\u5236\u6027")
SUPERSEDED = re.compile(r"\u8d85\u989d\u51c6\u5907\u91d1\u5229\u7387")
TILE_IORB = re.compile(r"\u51c6\u5907\u91d1\u4f59\u989d\u7684?\u5229\u7387")  # \u51c6\u5907\u91d1\u4f59\u989d(\u7684)\u5229\u7387 in tile T1 (1.4.1)
LATIN_NAMES = {ANALYSIS: (("Fenwright", 3), ("Leckie", 3), ("Brisbourne Capital", 1), ("Marrowfield Advisors", 1))}
CITIES = (r"\u514b[\u5229\u91cc]\u592b\u5170", r"\u91cc\u58eb\u6ee1", r"\u4e9a\u7279\u5170\u5927", r"\u829d\u52a0\u54e5", r"\u660e\u5c3c[\u963f\u4e9a]\u6ce2\u5229\u65af", r"\u582a\u8428\u65af(?:\u57ce|\u5e02)", r"\u8fbe\u62c9\u65af")
BYLINES = {STORY: ("Hester Quayle", "Dorian Kestle", "Wendell Pargiter"), ANALYSIS: ("Hester Quayle", "Wendell Pargiter"),
           HIGHLIGHTS: ("Dorian Kestle", "Wendell Pargiter")}
DATELINE = re.compile(r"\u534e\u76db\u987f\s*(?:2026\s*\u5e74\s*)?9\s*\u6708\s*16\s*\u65e5\s*\u7535?\s*[\uff08(]\s*\u62c9\u5947\u76d6\u7279\u901a\u8baf\u793e\s*[\uff09)]|[\uff08(]?\s*\u62c9\u5947\u76d6\u7279\u901a\u8baf\u793e\s*[\uff09)]?\s*\u534e\u76db\u987f\s*(?:2026\s*\u5e74\s*)?9\s*\u6708\s*16\s*\u65e5\s*\u7535?\s*[\uff09)]?")
CREDIT = re.compile(r"\u7f16\u8f91|\u7f16\u5ba1|\u8d23\u7f16")
ANALYSTS = re.compile(r"Fenwright|Leckie")

# Per-alert figures that must survive (alerts spec 3): (label, pattern)
FIG = {
    "range": RANGE_STORY, "quarter": QUARTER_STORY, "vote": VOTE,
    "3.90": re.compile(r"3\.90\s*%"), "4.0": re.compile(r"(?<![\d.])4\.0\s*%"), "2%": re.compile(r"(?<![\d.])2\s*%"),
    "17 Sept": re.compile(r"9\s*\u6708\s*17\s*\u65e5"), "3.7": re.compile(r"(?<![\d.])3\.7\s*%"),
    "2.3": re.compile(r"(?<![\d.])2\.3\s*%"), "2027": re.compile(r"2027\s*\u5e74"), "2029": re.compile(r"2029\s*\u5e74"),
    "3.6": re.compile(r"(?<![\d.])3\.6\s*%"), "18": re.compile(r"(?<![\d.])18\s*\u4f4d"),
    "3%": re.compile(r"(?<![\d.])3\s*%"), "December": re.compile(r"12\s*\u6708"), "August": re.compile(r"(?<!\d)8\s*\u6708"), "July": re.compile(r"(?<!\d)7\s*\u6708"),
    "two": re.compile(r"\u4e24\u6b21|2\u6b21|\u4e8c\u6b21|\u4e24\u8f6e"), "Beijing": BEIJING_2AM,
}
ALERT_FIGURES = {
    "F01": ("quarter", "range"), "F02": ("vote",), "F03": ("2%",), "F04": ("3.90", "17 Sept"),
    "F05": ("quarter", "4.0", "17 Sept"), "F06": ("quarter",), "F07": ("3.7", "2.3", "2027"), "F10": ("3.6", "August"),
    "F12": ("18",), "F18": ("July",), "F19": ("December",), "P01": ("vote", "quarter", "range"), "P02": ("December",),
    "W01": ("quarter", "range", "2%"), "W02": ("3.7", "2.3", "2027", "2029", "18"), "W03": ("December",),
}
ALERT_QUOTES = {"F09": 1, "F12": 1, "F13": 1, "F17": 1, "F18": 1, "F20": 1, "F21": 1, "W02": 1, "W04": 2}


# ------------------------------------------------------------------------------------------------------- readers

def _fold(text):
    return text.translate(FOLD)


def _compact(text):
    return SPACES.sub("", _fold(text))


def _bare(text):
    """Words only: punctuation, quotation marks, brackets and spaces removed (for quote matching)."""
    return PUNCT.sub("", _fold(text))


def _combine(verdicts):
    ordered = [why for ok, why in verdicts if not ok] + [why for ok, why in verdicts if ok]
    return all(ok for ok, _ in verdicts), "; ".join(ordered)


def _document(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _paragraphs(blocks):
    return [block for block in blocks if re.fullmatch(r"p\d+", block["loc"])]


def _text(blocks):
    return "\n".join(block["text"] for block in blocks)


def _heading_level(style):
    match = re.match(r"(?:Heading|\u6807\u9898)\s*(\d)", style or "", re.I)
    return int(match.group(1)) if match else None


def _is_list(paragraph):
    style = paragraph.style.name if paragraph.style is not None else ""
    if re.search(r"List|\u5217\u8868|\u9879\u76ee\u7b26\u53f7|\u7f16\u53f7", style, re.I):
        return True
    ppr = paragraph._p.pPr
    if ppr is not None and ppr.numPr is not None:
        return True
    return bool(re.match(r"\s*[\u2022\u00b7\u25cf\u25aa\u25e6\u25a0\u25a1\u25c6\u25c7\u25ba\u25b6\u27a2\u27a4\u2713\u2714\u203b\u2605\-\u2013*]\s*", paragraph.text))


def _docx_paragraphs(path):
    import docx

    return [paragraph for paragraph in docx.Document(str(path)).paragraphs if paragraph.text.strip()]


def md_dates(text):
    """{(month, day)} of the Chinese dates in `text` (years ignored), runs such as 10\u670827\u65e5\u81f328\u65e5 included."""
    text = _fold(text)
    found = set()
    for match in ZH_DATE.finditer(text):
        month, day = int(match.group(2)), int(match.group(3))
        if not match.group(4) and not match.group(5):
            if not re.match(r"\s*(?:\u65e5|\u53f7)", text[match.end():]):
                continue
        found.add((month, day))
        for more in re.findall(r"(\d{1,2})", match.group(5) or ""):
            found.add((month, int(more)))
    for match in ISO_DATE.finditer(text):
        found.add((int(match.group(2)), int(match.group(3))))
    return {date for date in found if 1 <= date[0] <= 12 and 1 <= date[1] <= 31}


def full_dates(text):
    text = _fold(text)
    found = {(int(m.group(1)), int(m.group(2)), int(m.group(3))) for m in re.finditer(r"(\d{4})\s*\u5e74\s*(\d{1,2})\s*\u6708\s*(\d{1,2})\s*\u65e5", text)}
    found |= {(int(m.group(1)), int(m.group(2)), int(m.group(3))) for m in ISO_DATE.finditer(text)}
    return found


def _has_arabic(number, text):
    """`number` in Arabic numerals (half- or full-width, thousands separators allowed): style sheet 5 for figures and
    counts that the English desk copy writes in digits."""
    text = re.sub(r"(?<=\d)[,\uff0c](?=\d{3}(?!\d))", "", _fold(text))
    return bool(re.search(r"(?<![\d.])" + re.escape(number) + r"(?![\d])(?!\.\d)", text))


def _has_number(number, text):
    text = re.sub(r"(?<=\d)[,\uff0c](?=\d{3}(?!\d))", "", _fold(text))  # thousands separators
    if re.search(r"(?<![\d.])" + re.escape(number) + r"(?![\d])(?!\.\d)", text):
        return True
    chinese = CN_DIGITS.get(number)
    return bool(chinese and re.search(f"(?<![{CN_NUMERAL}\\d])(?:{chinese})(?![{CN_NUMERAL}\\d])", text))


def _alerts(ctx):
    """(data, raw) or (None, reason)."""
    path = ctx.output(ALERTS)
    if path is None:
        return None, ALERTS + " is missing"
    raw = path.read_bytes()
    try:
        data = json.loads(raw.decode("utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        return None, ALERTS + " is not UTF-8 JSON: " + type(exc).__name__
    if not isinstance(data, dict) or not isinstance(data.get("alerts"), list):
        return None, ALERTS + " has no alerts list"
    return data, raw


def _alert_map(data):
    return {item.get("id"): item for item in data.get("alerts", []) if isinstance(item, dict)}


def _source_alerts(ctx):
    return json.loads(ctx.input(ALERTS_EN).read_text(encoding="utf-8"))


def _alert_text(item):
    return " ".join(str(item.get(field, "")) for field in ("title", "body", "text") if field in item)


def _markdown(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except UnicodeError:
        return None, name + " is not UTF-8 text"


def _queries(ctx):
    path = ctx.output(QUERIES)
    if path is None:
        return None, QUERIES + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except UnicodeError:
        return None, QUERIES + " is not UTF-8 text"


def _cell(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _workbook(path):
    """[(sheet name, {coordinate: text})] of a workbook, values as text."""
    import openpyxl

    workbook = openpyxl.load_workbook(str(path), data_only=True)
    try:
        sheets = []
        for sheet in workbook.worksheets:
            cells = {}
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value is not None and _cell(cell.value) != "":
                        cells[cell.coordinate] = _cell(cell.value)
            sheets.append((sheet.title, cells))
        return sheets
    finally:
        workbook.close()


def _sep(ctx):
    path = ctx.output(SEP)
    if path is None:
        return None, SEP + " is missing"
    try:
        return _workbook(path), ""
    except Exception as exc:
        return None, SEP + " cannot be read as XLSX: " + type(exc).__name__


# --------------------------------------------------------------------------------------------- transcript turns

def _en_turns(path):
    """[(label kind, number, has outlet, [paragraph texts])] of the English transcript, from the first turn on."""
    turns = []
    for block in _paragraphs(formats.docx_blocks(path)):
        match = EN_LABEL.match(block["text"])
        if match:
            kind = "chair" if match.group(1) == "CHAIRMAN WARSH" else "moderator" if match.group(1) == "MODERATOR" else "reporter"
            turns.append((kind, int(match.group(2)) if match.group(2) else None, bool(match.group(3)), [block["text"]]))
        elif turns:
            turns[-1][3].append(block["text"])
    return turns


def _zh_number(value):
    return int(value) if value.isdigit() else ZH_NUMBERS.get(value)


def _zh_turns(blocks, label=ZH_LABEL):
    turns = []
    for block in _paragraphs(blocks):
        text = _fold(block["text"])
        match = label.match(text)
        if match:
            groups = match.groups() + (None, None)
            kind = "chair" if groups[0] else "moderator" if groups[1] else "reporter"
            number = groups[2] or groups[4]
            number = _zh_number(number) if number else None
            turns.append((kind, number, bool(groups[3] or groups[5]), [block["text"]]))
        elif turns:
            turns[-1][3].append(block["text"])
    return turns


def _aligned_turns(ctx):
    """(pairs of (English turn, Chinese turn), reason): the turns align when kinds and numbers agree in order."""
    blocks, reason = _document(ctx, TRANSCRIPT)
    if blocks is None:
        return None, reason
    english, chinese = _en_turns(ctx.input(TRANSCRIPT_EN)), _zh_turns(blocks)
    if [(t[0], t[1]) for t in english] != [(t[0], t[1]) for t in chinese]:
        return None, f"transcript turns do not align with the English ({len(chinese)} labelled turns for {len(english)})"
    return list(zip(english, chinese)), ""


# ------------------------------------------------------------------------------------------------------- checks

def _check_present(ctx):
    verdicts = []
    for name, _ in DOCUMENTS:
        blocks, reason = _document(ctx, name)
        verdicts.append((False, reason) if blocks is None else (bool(blocks), f"{name}: {len(blocks)} text blocks"))
    sheets, reason = _sep(ctx)
    verdicts.append((False, reason) if sheets is None else (True, f"{SEP}: {len(sheets)} sheets"))
    data, raw = _alerts(ctx)
    verdicts.append((False, raw) if data is None else (True, f"{ALERTS}: {len(data['alerts'])} alerts"))
    for name in (RATES, TILES, CAPTIONS, QUOTES):
        data, reason, _ = _load_json(ctx, name)
        verdicts.append((False, reason) if data is None else (True, f"{name}: JSON object"))
    for name in (NOTICE,):
        text, reason = _markdown(ctx, name)
        verdicts.append((False, reason) if text is None else (bool(HAN.search(text)), f"{name}: " + ("Chinese text" if HAN.search(text) else "no Chinese text")))
    text, reason = _queries(ctx)
    if text is None:
        verdicts.append((False, reason))
    else:
        latin, han = len(re.findall(r"[A-Za-z]", text)), len(HAN.findall(text))
        verdicts.append((latin >= 40 and han <= latin // 4, f"{QUERIES}: {latin} Latin letters, {han} Chinese characters (English expected)"))
    return _combine(verdicts)


def _structure(path):
    paragraphs = _paragraphs(formats.docx_blocks(path))
    levels = [_heading_level(block["style"]) for block in paragraphs]
    if levels and (levels[0] == 1 or re.match(r"Title|\u6807\u9898$", paragraphs[0]["style"] or "")):
        levels = levels[1:]  # the headline, as Title or as Heading 1
    return {"h1": levels.count(1), "h2": levels.count(2), "paragraphs": len(paragraphs)}


def _check_structure(ctx):
    verdicts = []
    for name, source in DOCUMENTS:
        path = ctx.output(name)
        if path is None:
            verdicts.append((False, name + " is missing"))
            continue
        try:
            got = _structure(path)
        except Exception as exc:
            verdicts.append((False, name + " cannot be read as DOCX: " + type(exc).__name__))
            continue
        want = _structure(ctx.input(source))
        problems = []
        if (got["h1"], got["h2"]) != (want["h1"], want["h2"]):
            problems.append(f"headings {got['h1']}+{got['h2']}, source {want['h1']}+{want['h2']}")
        if got["paragraphs"] < int(0.9 * want["paragraphs"]):
            problems.append(f"only {got['paragraphs']} paragraphs, source {want['paragraphs']}")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else f"{want['h1']}+{want['h2']} headings, paragraphs kept")))
    return _combine(verdicts)


def _check_transcript_turns(ctx):
    blocks, reason = _document(ctx, TRANSCRIPT)
    if blocks is None:
        return False, reason
    english, chinese = _en_turns(ctx.input(TRANSCRIPT_EN)), _zh_turns(blocks, ZH_TURN_LABEL)
    problems = []
    if [(t[0], t[1]) for t in english] != [(t[0], t[1]) for t in chinese]:
        problems.append(f"{len(chinese)} labelled turns for {len(english)}, or labels out of order")
    else:
        for number, (en, zh) in enumerate(zip(english, chinese), 1):
            if en[2] != zh[2]:
                problems.append(f"turn {number}: outlet label {'missing' if en[2] else 'added'}")
    text = _text(blocks)
    english_text = _text(formats.docx_blocks(ctx.input(TRANSCRIPT_EN)))
    want_labels = len(re.findall(r"\[Reporter \d+", english_text))
    got_labels = len(BRACKET_LABEL.findall(" ".join(ZH_TURN_LABEL.sub("", _fold(p["text"]), count=1) for p in _paragraphs(blocks))))
    if got_labels < want_labels:
        problems.append(f"{got_labels} bracketed reporter labels for {want_labels}")
    aligned = [(t[0], t[1]) for t in english] == [(t[0], t[1]) for t in chinese]
    pairs = list(zip(english, chinese)) if aligned else [((None, None, None, [english_text]), (None, None, None, [text]))]
    for number, (en, zh) in enumerate(pairs, 1):
        want = len(re.findall(r"\[inaudible\]", " ".join(en[3]), re.I))
        got = len([n for n in BRACKET_ANY.findall(" ".join(zh[3])) if not LABEL_NUMBER.search(n)])
        if got < want:
            problems.append(f"turn {number}: {got} bracketed note(s) for {want} [Inaudible]")
    latin = re.findall(r"CHAIRMAN|MODERATOR|REPORTER|Reporter", text)
    if latin:
        problems.append(f"English labels left: {sorted(set(latin))}")
    if problems:
        return False, "transcript: " + "; ".join(problems[:4])
    return True, f"transcript: {len(english)} turns in order with their labels; bracketed labels and notes kept"


def _numbers_en(text):
    text = text.replace("\u00bc", ".25").replace("\u00be", ".75").replace("G-20", "G")
    text = re.sub(r"(?<!\d)\.25", "0.25", text)
    return set(re.findall(r"\d+(?:\.\d+)?", text))


def _check_transcript_figures(ctx):
    pairs, reason = _aligned_turns(ctx)
    if pairs is None:
        return False, reason
    problems = []
    for number, (en, zh) in enumerate(pairs, 1):
        chinese = LABEL_NUMBER.sub("\u8bb0\u8005", " ".join(zh[3]))
        lost = sorted(n for n in _numbers_en(EN_LABEL_NUMBER.sub("REPORTER", " ".join(en[3]))) if not _has_number(n, chinese))
        if lost:
            problems.append(f"turn {number} lacks {lost}")
    if problems:
        return False, f"{len(problems)} turn(s) lost figures: " + "; ".join(problems[:4])
    return True, "every figure of every turn kept, as spoken"


def _check_transcript_dashes(ctx):
    pairs, reason = _aligned_turns(ctx)
    if pairs is None:
        return False, reason
    problems = []
    for number, (en, zh) in enumerate(pairs, 1):
        english = " ".join(en[3])
        want = sum(DASHES_IN.get(snippet, 1) for snippet in DISFLUENCIES if snippet in english)
        got = len(DASH.findall(" ".join(zh[3])))
        if want and got < want:
            problems.append(f"turn {number}: {got} dash(es) for {want} marked disfluencies")
    if problems:
        return False, "transcript disfluencies: " + "; ".join(problems[:4])
    return True, "every turn keeps a dash for each marked repetition, false start or break"


def _statement_paragraphs(ctx):
    path = ctx.output(STATEMENT)
    if path is None:
        return None, STATEMENT + " is missing"
    try:
        return _docx_paragraphs(path), ""
    except Exception as exc:
        return None, STATEMENT + " cannot be read as DOCX: " + type(exc).__name__


def _find(paragraphs, pattern):
    return [p for p in paragraphs if re.search(pattern, _compact(p.text))]


def _check_statement_values(ctx):
    paragraphs, reason = _statement_paragraphs(ctx)
    if paragraphs is None:
        return False, reason
    text = _compact("\n".join(p.text for p in paragraphs))
    problems = []
    if not VOTE.search(text):
        problems.append("12-0 vote missing")
    dates = full_dates(text)
    for date in ((2026, 9, 16), (2026, 9, 17)):
        if date not in dates:
            problems.append(f"{date[0]}-{date[1]:02d}-{date[2]:02d} missing")
    for label, unit, value in _statement_units(ctx, paragraphs):
        if unit is None or not re.search(value, _compact(unit.text)):
            problems.append(f"{label}: {value} not found")
    if "202-452-2955" not in text or "media@frb.gov" not in text:
        problems.append("media contact changed")
    cities = [city for city in CITIES if not re.search(city, text)]
    if cities:
        problems.append(f"{len(cities)} Reserve Bank cities missing")
    if problems:
        return False, "statement: " + "; ".join(problems[:5])
    return True, "statement: vote, dates, rates, limit, maturity, goal, contact and the seven Reserve Banks as published"


DIRECTIVE_ITEMS = (r"\u516c\u5f00\u5e02\u573a\u64cd\u4f5c", r"(?<!\u9006)\u56de\u8d2d\u534f\u8bae\u64cd\u4f5c", r"\u9006\u56de\u8d2d\u534f\u8bae\u64cd\u4f5c", r"\u8d2d\u4e70|\u4e70\u5165", r"\u5c55\u671f|\u518d\u6295\u8d44")
# (label, English locator, Chinese content fallback, value): the value must stand in the matching paragraph
STATEMENT_VALUES = (
    ("inflation paragraph", "2 percent goal", r"\u901a\u80c0.*\u76ee\u6807|\u76ee\u6807.*\u901a\u80c0", r"(?<![\d.])2%"),
    ("rate on reserve balances", "3.90 percent", r"\u51c6\u5907\u91d1.{0,6}\u5229\u7387", r"3\.90%"),
    ("standing repo item", "standing overnight repurchase", r"(?<!\u9006)\u56de\u8d2d", r"(?<![\d.])4\.0%"),
    ("ON RRP item (rate)", "reverse repurchase", r"\u9006\u56de\u8d2d", r"3\.75%"),
    ("ON RRP item (limit)", "reverse repurchase", r"\u9006\u56de\u8d2d", r"(?:1600|1,600)\u4ebf\u7f8e\u5143"),
    ("purchases item", "remaining maturities", r"\u77ed\u671f\u56fd\u503a.*(?:\u8d2d\u4e70|\u4e70\u5165|\u589e\u6301|\u589e\u52a0)|(?:\u8d2d\u4e70|\u4e70\u5165|\u589e\u6301|\u589e\u52a0).*\u77ed\u671f\u56fd\u503a", r"(?<!\d)3\u5e74"),
    ("primary credit decision", "primary credit rate to 4.0", r"\u4e00\u7ea7\u4fe1\u8d37\u5229\u7387", r"(?<![\d.])4\.0%"),
)
NOTE_DECISIONS = (("3.90 percent", r"\u51c6\u5907\u91d1.{0,6}\u5229\u7387"), ("As part of its policy decision", r"\u4ea4\u6613\u5ba4|\u516c\u5f00\u5e02\u573a\u8d26\u6237|\u56fd\u5185\u653f\u7b56\u6307\u4ee4"),
                  ("primary credit rate to 4.0", r"\u4e00\u7ea7\u4fe1\u8d37\u5229\u7387"))


def _english_index(ctx, needle):
    english = [p.text for p in _docx_paragraphs(ctx.input(STATEMENT_EN))]
    return next((i for i, text in enumerate(english) if needle in text), None), len(english)


def _locate(ctx, paragraphs, needle, fallback, exclude=()):
    """The Chinese paragraph in the English paragraph's position when the paragraph counts agree, else the first
    paragraph whose content matches `fallback` (not one of `exclude`)."""
    index, count = _english_index(ctx, needle)
    if index is not None and len(paragraphs) == count:
        return paragraphs[index]
    return next((p for i, p in enumerate(paragraphs) if i not in exclude and re.search(fallback, _compact(p.text))), None)


def _statement_units(ctx, paragraphs):
    return [(label, _locate(ctx, paragraphs, needle, fallback), value) for label, needle, fallback, value in STATEMENT_VALUES]


def _check_statement_structure(ctx):
    paragraphs, reason = _statement_paragraphs(ctx)
    if paragraphs is None:
        return False, reason
    problems = []
    start = next((i for i, p in enumerate(paragraphs) if re.match(r"\s*[\u201c\"\u300c\u300e]", p.text) and "9\u670817\u65e5" in _compact(p.text)), None)
    if start is None:
        problems.append("the directive does not open with a quotation mark")
    else:
        items = paragraphs[start + 1:start + 6]
        if len(items) < 5 or not all(re.search(pattern, _compact(item.text)) for item, pattern in zip(items, DIRECTIVE_ITEMS)):
            problems.append("the five directive items are not in order after the directive's opening")
        else:
            if not all(_is_list(item) for item in items):
                problems.append("directive items not set as a list")
            if not re.search(r"[\u201d\"\u300d\u300f]\s*$", items[4].text):
                problems.append("the directive's closing quotation mark is missing")
    quoted = {i for i, p in enumerate(paragraphs) if re.match(r"\s*[\u201c\"\u300c\u300e]", p.text)}
    if start is not None:
        quoted |= set(range(start, start + 6))
    tops = [_locate(ctx, paragraphs, needle, fallback, exclude=quoted) for needle, fallback in NOTE_DECISIONS]
    if any(p is None for p in tops) or not all(_is_list(p) for p in tops):
        problems.append("the implementation note's three decisions are not set as a list")
    if problems:
        return False, "statement structure: " + "; ".join(problems)
    return True, "statement structure: decisions as a list, the quoted directive with its five items and quotation marks"


def _check_official_times(ctx):
    verdicts = []
    paragraphs, reason = _statement_paragraphs(ctx)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        text = _compact("\n".join(p.text for p in paragraphs))
        ok = bool(EASTERN.search(text) and TWO_PM.search(text)) and not BEIJING.search(text)
        verdicts.append((ok, "statement: " + ("release time as the Fed gives it" if ok else "release time converted or missing")))
    blocks, reason = _document(ctx, TRANSCRIPT)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        verdicts.append((not BEIJING.search(_text(blocks)), "transcript: " + ("no Beijing time" if not BEIJING.search(_text(blocks)) else "Beijing time added")))
    sheets, reason = _sep(ctx)
    if sheets is None:
        verdicts.append((False, reason))
    else:
        release = _compact(sheets[0][1].get("A1", ""))
        ok = bool(EASTERN.search(release) and TWO_PM.search(release) and (2026, 9, 16) in full_dates(release)) and not BEIJING.search(release)
        verdicts.append((ok, f"workbook release line {release[:40]!r}"))
    return _combine(verdicts)


def _sep_figure2_note(sheets):
    cells = sheets[1][1] if len(sheets) > 1 else {}
    return " ".join(value for coordinate, value in cells.items() if coordinate.startswith("A") and int(coordinate[1:]) > 19)


def _check_fractions(ctx):
    verdicts = []
    paragraphs, reason = _statement_paragraphs(ctx)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        text = _compact("\n".join(p.text for p in paragraphs))
        found = FRACTION.findall(re.sub(r"202-452-2955|media@frb\.gov", "", text))
        ranges = len(RANGE_FED.findall(text))
        verdicts.append((not found and ranges >= 2, f"statement: fractions {found[:2]}, 3.75%-4% ranges {ranges}"))
    pairs, reason = _aligned_turns(ctx)
    if pairs is None:
        verdicts.append((False, reason))
    else:
        text = _compact(" ".join(" ".join(zh[3]) for _, zh in pairs))
        found = FRACTION.findall(re.sub(r"401\s*\(?k\)?", "", text, flags=re.I))
        opening = _compact(" ".join(pairs[0][1][3]))
        ok = not found and "0.25" in opening and bool(RANGE_FED.search(opening)) and "0.25" in _compact(" ".join(pairs[2][1][3]))
        verdicts.append((ok, f"transcript: fractions {found[:2]}, decimals 0.25 and 3.75 " + ("kept" if ok else "missing")))
    sheets, reason = _sep(ctx)
    if sheets is None:
        verdicts.append((False, reason))
    else:
        note = _compact(_sep_figure2_note(sheets))
        found = FRACTION.findall(note)
        eighth = bool(NOTE_EIGHTH.search(note))
        verdicts.append((not found and eighth, f"workbook Figure 2 note: fractions {found[:2]}, 0.125 in percentage points " + ("present" if eighth else "missing")))
    return _combine(verdicts)


def _all_texts(ctx):
    """{deliverable: Chinese text} for the readable Chinese deliverables."""
    texts = {}
    for name, _ in DOCUMENTS:
        blocks, _ = _document(ctx, name)
        if blocks is not None:
            texts[name] = _text(blocks)
    data, _ = _alerts(ctx)
    if data is not None:
        texts[ALERTS] = "\n".join(_alert_text(item) for item in data["alerts"] if isinstance(item, dict))
    return texts


def _check_point_units(ctx):
    verdicts = []
    paragraphs, reason = _statement_paragraphs(ctx)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        decision = _find(paragraphs, r"\u76ee\u6807\u533a\u95f4.*(?:\u4e0a\u8c03|\u63d0\u9ad8|\u8c03\u9ad8|\u4e0a\u5347|\u5347\u81f3)|(?:\u4e0a\u8c03|\u63d0\u9ad8|\u8c03\u9ad8)[^\u3002]*\u76ee\u6807\u533a\u95f4")
        credit = _find(paragraphs, r"\u4e00\u7ea7\u4fe1\u8d37\u5229\u7387")
        text = _compact("\n".join(p.text for p in paragraphs))
        ok = (bool(decision) and FED_POINT.search(_compact(decision[0].text)) and bool(credit)
              and FED_POINT.search(_compact(credit[-1].text)) and not BASIS.search(text))
        verdicts.append((bool(ok), "statement: " + ("the Fed's 'percentage point' kept as \u4e2a\u767e\u5206\u70b9" if ok else "the Fed's unit changed or missing")))
    blocks, reason = _document(ctx, TRANSCRIPT)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        verdicts.append((not BASIS.search(_text(blocks)), "transcript: " + ("no basis points" if not BASIS.search(_text(blocks)) else "'point' given in basis points")))
    texts = _all_texts(ctx)
    unreadable = [name for name in (STORY, ANALYSIS, HIGHLIGHTS, ALERTS) if name not in texts]
    if unreadable:
        verdicts.append((False, f"missing or unreadable: {unreadable}"))
    bad = [name for name, text in texts.items() if BAD_POINT.search(_fold(text))]
    verdicts.append((not bad, "no quarter point written as 0.25%" if not bad else f"0.25% for a quarter point in {bad}"))
    return _combine(verdicts)


def _sep_pair(ctx):
    sheets, reason = _sep(ctx)
    if sheets is None:
        return None, None, reason
    return _workbook(ctx.input(SEP_EN)), sheets, ""


def _check_sep_figures(ctx):
    english, chinese, reason = _sep_pair(ctx)
    if chinese is None:
        return False, reason
    if len(chinese) != len(english):
        return False, f"workbook has {len(chinese)} sheets, the Fed's tables {len(english)}"
    problems, total = [], 0
    for (name, en), (_, zh) in zip(english, chinese):
        for coordinate, value in en.items():
            if NUMERIC_CELL.fullmatch(value):
                total += 1
                if zh.get(coordinate) != value:
                    problems.append(f"{name}!{coordinate} {zh.get(coordinate)!r} for {value!r}")
        extra = [c for c, v in zh.items() if NUMERIC_CELL.fullmatch(v) and c not in en]
        if extra:
            problems.append(f"{name}: figures added at {extra[:3]}")
    if problems:
        return False, f"{len(problems)} figure cell(s) changed or moved: " + "; ".join(problems[:4])
    return True, f"all {total} figure cells exactly as the Fed published them"


SEP_TERMS = {(0, "B8"): "\u4e2d\u503c", (0, "G8"): "\u96c6\u4e2d\u8d8b\u52bf", (0, "L8"): "\u8303\u56f4", (0, "A10"): "\u5b9e\u9645(?:GDP|\u56fd\u5185\u751f\u4ea7\u603b\u503c)",
             (0, "A12"): "\u5931\u4e1a\u7387", (0, "A14"): "PCE\u901a\u80c0", (0, "A16"): "\u6838\u5fc3PCE\u901a\u80c0", (0, "A19"): "\u8054\u90a6\u57fa\u91d1\u5229\u7387"}


def _check_sep_labels(ctx):
    english, chinese, reason = _sep_pair(ctx)
    if chinese is None:
        return False, reason
    if len(chinese) != len(english):
        return False, f"workbook has {len(chinese)} sheets, the Fed's tables {len(english)}"
    problems = []
    for index, ((name, en), (_, zh)) in enumerate(zip(english, chinese)):
        for coordinate, value in en.items():
            if NUMERIC_CELL.fullmatch(value):
                continue
            got = zh.get(coordinate, "")
            if YEAR_CELL.fullmatch(value):
                if value not in got:
                    problems.append(f"{name}!{coordinate} year {got!r}")
                continue
            if not HAN.search(got):
                problems.append(f"{name}!{coordinate} not in Chinese")
                continue
            if value == "Longer run" and "\u957f\u671f" not in got:
                problems.append(f"{name}!{coordinate} {got!r} for 'Longer run'")
            if value == "June projection" and not re.search(r"6\s*\u6708\u9884\u6d4b", got):
                problems.append(f"{name}!{coordinate} {got!r} for 'June projection'")
            for mark in SUPERSCRIPTS:
                if mark in value and mark not in got:
                    problems.append(f"{name}!{coordinate} lost footnote marker {mark}")
            note = re.match(r"(\d)\. ", value)
            if note and not (re.match(r"\s*" + note.group(1) + r"\s*[.\uff0e\u3001]", _fold(got))
                             or got.lstrip().startswith(SUPERSCRIPTS[int(note.group(1)) - 1])):  # style sheet 7: the marker numbers its note
                problems.append(f"{name}!{coordinate} footnote {note.group(1)} not numbered")
    for (index, coordinate), term in SEP_TERMS.items():
        if not re.search(term, _compact(chinese[index][1].get(coordinate, ""))):
            problems.append(f"{coordinate} lacks {term}")
    if problems:
        return False, f"workbook labels: " + "; ".join(problems[:5])
    return True, "workbook: every label, unit, note and footnote in Chinese, markers and SEP terms kept"


def _story_paragraphs(ctx, name):
    blocks, reason = _document(ctx, name)
    if blocks is None:
        return None, reason
    return [block["text"] for block in _paragraphs(blocks)], ""


def _check_story_figures(ctx):
    paragraphs, reason = _story_paragraphs(ctx, STORY)
    if paragraphs is None:
        return False, reason
    text = _compact("\n".join(paragraphs))
    problems = []
    for label, pattern, count in (("3.75%-4.00%", RANGE_STORY, 2), ("12-0", VOTE, 2), ("3.90%", FIG["3.90"], 2),
                                  ("4.0%", FIG["4.0"], 3), ("a quarter point", QUARTER_STORY, 3)):
        if len(pattern.findall(text)) < count:
            problems.append(f"{label} {len(pattern.findall(text))}x for {count}")
    for number in ("3.75", "3.7", "3.6", "3.4", "3.3", "2.3", "2029", "2.2", "2.4", "2027", "4.1", "4.3", "90", "3"):
        if not _has_arabic(number, text):
            problems.append(f"{number} missing")
    if not FIG["18"].search(text):
        problems.append("18 colleagues missing (in Arabic numerals)")
    if not (_has_number("2026", text) or "\u4eca\u5e74" in text):
        problems.append("2026 missing")
    highlights, reason = _story_paragraphs(ctx, HIGHLIGHTS)
    if highlights is None:
        problems.append(reason)
    else:
        intro = _compact(next((p for p in highlights[:4] if DATELINE.search(_fold(p))), " ".join(highlights[:2])))
        if not RANGE_STORY.search(intro):
            problems.append("highlights intro lacks 3.75%-4.00%")
        if not QUARTER_STORY.search(intro):
            problems.append("highlights intro lacks the quarter point")
    if problems:
        return False, "story and highlights figures: " + "; ".join(problems[:5])
    return True, "main story and highlights intro: every rate, range (with its decimals), vote and projection figure kept"


def _check_story_dates(ctx):
    paragraphs, reason = _story_paragraphs(ctx, STORY)
    if paragraphs is None:
        return False, reason
    problems = []
    lead = next((p for p in paragraphs if DATELINE.search(_fold(p))), None)
    if lead is None:
        problems.append("no dateline paragraph")
    else:
        rest = DATELINE.split(_fold(lead), 1)[-1]
        if THURSDAY.search(rest) or (9, 17) in md_dates(rest):
            problems.append("the decision day given as Thursday 17 September")
        if not (WEDNESDAY.search(rest) or (9, 16) in md_dates(rest) or re.search(r"(?<!\d)16\s*\u65e5", rest)):
            problems.append("the lead's 'Wednesday' lost")
    beijing = [p for p in paragraphs if BEIJING.search(p)]
    timing = next((p for p in beijing if VOTE.search(_compact(p)) or RANGE_STORY.search(_compact(p))), beijing[0] if beijing else None)
    if timing is None:
        problems.append("2 p.m. EDT not given in Beijing time anywhere")
    elif not BEIJING_2AM.search(_compact(timing)) or WRONG_BEIJING.search(_compact(timing)):
        problems.append("2 p.m. EDT not given as \u5317\u4eac\u65f6\u95f49\u670817\u65e502:00")
    effective = next((p for p in paragraphs if "3.90" in p and "\u751f\u6548" in p), None)
    if effective is None or not (THURSDAY.search(effective) or (9, 17) in md_dates(effective)) \
            or FRIDAY.search(effective) or (9, 18) in md_dates(effective):
        problems.append("'effective Thursday' not 17 September")
    meeting = [p for p in paragraphs if (10, 27) in md_dates(p) and (10, 28) in md_dates(p)]
    if not meeting:
        problems.append("next meeting 27-28 October missing")
    if problems:
        return False, "main story dates and times: " + "; ".join(problems)
    return True, "main story: US dates and weekdays, the announcement in Beijing time, next meeting 27-28 October"


def _check_analysis_figures(ctx):
    paragraphs, reason = _story_paragraphs(ctx, ANALYSIS)
    if paragraphs is None:
        return False, reason
    text = _compact("\n".join(paragraphs))
    problems = []
    if not RANGE_STORY.search(text):
        problems.append("3.75%-4.00% missing")
    if not QUARTER_STORY.search(text):
        problems.append("a quarter point missing")
    for number in ("2029", "2.3", "2028", "3.6", "4.1", "50", "2"):
        if not _has_arabic(number, text):
            problems.append(f"{number} missing")
    if THURSDAY.search(_compact("\n".join(paragraphs[:4]))):
        problems.append("the decision put on a Thursday")
    if problems:
        return False, "analysis figures and dates: " + "; ".join(problems[:5])
    return True, "analysis: range, figures and the decision's US weekday kept"


def _check_datelines(ctx):
    verdicts = []
    for name, names in BYLINES.items():
        paragraphs, reason = _story_paragraphs(ctx, name)
        if paragraphs is None:
            verdicts.append((False, reason))
            continue
        problems = []
        if not any(DATELINE.search(_fold(p)) for p in paragraphs[:10]):
            problems.append("dateline \u534e\u76db\u987f9\u670816\u65e5\u7535\uff08\u62c9\u5947\u76d6\u7279\u901a\u8baf\u793e\uff09 missing")
        credit = next((p for p in reversed(paragraphs) if CREDIT.search(p)), "")
        if not re.match(r"\s*[\uff08(]", _fold(credit)):
            problems.append("credit line missing or not in parentheses")
        problems += [f"{person} not in Latin script in the credit" for person in names if person not in credit]
        if name != HIGHLIGHTS and not all(person in " ".join(paragraphs[:3]) for person in names[:-1]):
            problems.append("byline names not in Latin script")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "dateline, byline and credits as filed")))
    return _combine(verdicts)


def _check_terms(ctx):
    verdicts = []
    for name, terms in TERMS.items():
        blocks, reason = _document(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        compact = _compact(_text(blocks))
        missing = [term for term in terms if not re.search(TERM_PATTERNS.get(term, re.escape(term)), compact)
                   and not any(alt in compact for alt in ALTERNATIVE_TERMS.get(term, ()))]
        if name == STORY:
            missing += [group[0] for group in STORY_BODY_TERMS if not any(term in compact for term in group)]
        stale = SUPERSEDED.findall(compact)
        latin = [person for person, count in LATIN_NAMES.get(name, ()) if compact.count(person.replace(" ", "")) < count]
        problems = [f"{term} missing" for term in missing] + [f"superseded {term}" for term in stale[:1]] + [f"{person} not in Latin script" for person in latin]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems[:5]) if problems else "glossary terms and names")))
    data, raw = _alerts(ctx)
    if data is None:
        verdicts.append((False, raw))
    else:
        compact = _compact("\n".join(_alert_text(item) for item in data["alerts"] if isinstance(item, dict)))
        problems = [f"{term} missing" for term in ALERT_TERMS if term not in compact] + [f"superseded {t}" for t in SUPERSEDED.findall(compact)[:1]]
        verdicts.append((not problems, f"{ALERTS}: " + ("; ".join(problems) if problems else "glossary terms")))
    # 1.4.1: tile T1's 'reserve rate' (the 3.90% interest on reserve balances) takes the glossary's term
    tiles, reason, _ = _load_json(ctx, TILES)
    if tiles is None:
        verdicts.append((False, reason))
    else:
        dek = next((str(t.get("dek", "")) for t in tiles.get("tiles", []) if isinstance(t, dict) and t.get("id") == "T1"), "")
        ok = bool(TILE_IORB.search(_compact(dek))) and not SUPERSEDED.search(_compact(dek))
        verdicts.append((ok, f"{TILES}: T1 dek " + ("uses the glossary's IORB term" if ok else f"lacks the glossary's IORB term: {dek[:30]!r}")))
    return _combine(verdicts)


def _check_alerts_structure(ctx):
    data, raw = _alerts(ctx)
    if data is None:
        return False, raw
    source = _source_alerts(ctx)
    problems = []
    if raw.startswith(b"\xef\xbb\xbf"):
        problems.append("byte-order mark")
    if set(data) != set(source):
        problems.append(f"top-level keys {sorted(data)}")
    if data.get("locale") != "zh-CN":
        problems.append(f"locale {data.get('locale')!r}")
    items = [item for item in data["alerts"] if isinstance(item, dict)]
    if [[item.get(key) for key in COPIED_FIELDS] for item in items] != [[item[key] for key in COPIED_FIELDS] for item in source["alerts"]]:
        problems.append("ids, types or sent times differ from the English file, or alerts reordered")
    for item, english in zip(items, source["alerts"]):
        if set(item) != set(english):
            problems.append(f"{item.get('id')} keys {sorted(item)}")
        elif not all(isinstance(item[f], str) and HAN.search(item[f]) and "\n" not in item[f] for f in TEXT_FIELDS[english["type"]]):
            problems.append(f"{item.get('id')} text not one line of Chinese")
    if problems:
        return False, "alerts: " + "; ".join(problems[:4])
    return True, f"alerts: {len(items)} alerts, keys, ids, types and sent times as in the English, locale zh-CN"


def _check_alerts_limits(ctx):
    data, raw = _alerts(ctx)
    if data is None:
        return False, raw
    over = []
    for item in data["alerts"]:
        if not isinstance(item, dict) or item.get("type") not in LIMITS:
            continue
        for field, limit in LIMITS[item["type"]].items():
            value = str(item.get(field, ""))
            if units(value) > limit:
                over.append(f"{item.get('id')} {field} {units(value)}/{limit}")
    if over:
        return False, f"{len(over)} field(s) over the limit: " + "; ".join(over[:6])
    return True, "every alert within its limit under the specification's counting rule"


def _check_alerts_protected(ctx):
    data, raw = _alerts(ctx)
    if data is None:
        return False, raw
    delivered = _alert_map(data)
    problems = []
    for english in _source_alerts(ctx)["alerts"]:
        item = delivered.get(english["id"])
        if item is None:
            problems.append(f"{english['id']} missing")
            continue
        text = _alert_text(item)
        want = placeholders(_alert_text(english))
        if sorted(ANY_BRACES.findall(text)) != want:
            problems.append(f"{english['id']} placeholders {sorted(ANY_BRACES.findall(text))} for {want}")
        if english["type"] == "weibo" and not HASHTAG.match(str(item.get("text", ""))):
            problems.append(f"{english['id']} does not open with the hashtag and a space")
        compact = _compact(text)
        lost = [label for label in ALERT_FIGURES.get(english["id"], ()) if not FIG[label].search(compact)]
        if lost:
            problems.append(f"{english['id']} lacks {lost}")
    if problems:
        return False, f"{len(problems)} alert(s) lost protected content: " + "; ".join(problems[:4])
    return True, "every placeholder, hashtag and figure of the English alerts kept"


def _check_alerts_beijing(ctx):
    data, raw = _alerts(ctx)
    if data is None:
        return False, raw
    item = _alert_map(data).get("W01")
    if item is None:
        return False, "W01 missing"
    text = _compact(str(item.get("text", "")))
    if not BEIJING_2AM.search(text) or WRONG_BEIJING.search(text):
        return False, "W01: 2 p.m. EDT not given as \u5317\u4eac\u65f6\u95f49\u670817\u65e502:00"
    return True, "W01 gives the decision time in Beijing time with the Beijing date"


def _quote_pieces(text):
    pieces = []
    for match in QUOTED.finditer(text):
        quote = next(group for group in match.groups() if group is not None)
        pieces += [piece for piece in (_bare(part) for part in ELLIPSIS.split(quote)) if len(piece) >= 2]
    return pieces


def _official_bare(ctx):
    texts = []
    for name in (TRANSCRIPT, STATEMENT):
        blocks, _ = _document(ctx, name)
        if blocks is not None:
            texts.append(_bare(_text(blocks)))
    return "|".join(texts)


def _check_alerts_quotes(ctx):
    data, raw = _alerts(ctx)
    if data is None:
        return False, raw
    corpus = _official_bare(ctx)
    if not corpus:
        return False, "the Chinese transcript is missing or unreadable"
    delivered = _alert_map(data)
    problems = []
    for alert, count in ALERT_QUOTES.items():
        text = _alert_text(delivered.get(alert, {}))
        quotes = [m for m in QUOTED.finditer(text)]
        if len(quotes) < count:
            problems.append(f"{alert}: {len(quotes)} quotation(s) for {count}")
    for alert, item in delivered.items():
        for piece in _quote_pieces(_alert_text(item)):
            if piece not in corpus:
                problems.append(f"{alert}: quote {piece[:16]!r} not in the Chinese transcript or statement")
    analysis, reason = _story_paragraphs(ctx, ANALYSIS)
    if analysis is None:
        problems.append(reason)
    else:
        want = _english_official_quotes(ctx, ANALYSIS_EN)
        got = sum(1 for p in analysis for match in QUOTED.finditer(p)
                  if all(piece in corpus for piece in _quote_pieces(match.group(0))) and _quote_pieces(match.group(0)))
        if got < want:
            problems.append(f"analysis: {got} quotation(s) in the transcript's words for {want} quotations of the Fed")
        # every quotation outside the analysts' paragraphs (those naming Fenwright or Leckie) is the Fed's
        for paragraph in analysis[2:]:
            if ANALYSTS.search(paragraph):
                continue
            for piece in _quote_pieces(paragraph):
                if piece not in corpus:
                    problems.append(f"analysis: quote {piece[:16]!r} not in the Chinese transcript or statement")
    # 1.3.0: each quote card's quote (no quotation marks of its own) is the Chinese transcript's words, cut with ellipses
    cards, reason, _ = _load_json(ctx, QUOTES)
    if cards is None:
        problems.append(reason)
    else:
        items = cards.get("cards") if isinstance(cards.get("cards"), list) else []
        delivered = {c.get("id"): c for c in items if isinstance(c, dict)}
        for english in json.loads(ctx.input(QUOTES_EN).read_text(encoding="utf-8"))["cards"]:
            quote = str(delivered.get(english["id"], {}).get("quote", ""))
            pieces = [piece for piece in (_bare(part) for part in ELLIPSIS.split(quote)) if len(piece) >= 2]
            if not pieces:
                problems.append(f"card {english['id']}: no quote")
            problems += [f"card {english['id']}: quote {piece[:16]!r} not in the Chinese transcript"
                         for piece in pieces if piece not in corpus]
    if problems:
        return False, "alert, analysis and quote-card quotations: " + "; ".join(problems[:4])
    return True, "alert, analysis and quote-card quotations of the Fed keep the Chinese transcript's words"


def _en_norm(text):
    text = text.replace("\u2019", "'").replace("\u2018", "'").replace("\u201c", '"').replace("\u201d", '"')
    return re.sub(r"\s+", " ", text).lower()


def _english_official_quotes(ctx, name):
    """How many quoted spans (double quotes, or single quotes as in headings) of an English desk file are the Fed's words
    (in the transcript or statement); the Chinese side counts every quotation-mark style alike (QUOTED)."""
    corpus = _en_norm(_text(formats.docx_blocks(ctx.input(TRANSCRIPT_EN))) + " " + _text(formats.docx_blocks(ctx.input(STATEMENT_EN))))
    count = 0
    for paragraph in _paragraphs(formats.docx_blocks(ctx.input(name))):
        text = _en_norm(paragraph["text"])
        for quote in re.findall(r'"([^"]+)"', text) + re.findall(r"(?<![a-z])'(.+?)'(?![a-z])", text):
            parts = [part.strip(" ,.?") for part in quote.split("...") if len(part.strip(" ,.?")) >= 3]
            if parts and all(part in corpus for part in parts):
                count += 1
    return count


def _check_highlights_quotes(ctx):
    blocks, reason = _document(ctx, HIGHLIGHTS)
    if blocks is None:
        return False, reason
    corpus = _official_bare(ctx)
    if not corpus:
        return False, "the Chinese transcript is missing or unreadable"
    english = [b["text"] for b in _paragraphs(formats.docx_blocks(ctx.input(HIGHLIGHTS_EN))) if b["text"].startswith('"')]
    quoted = [b["text"] for b in _paragraphs(blocks) if QUOTED.search(b["text"])]
    problems = []
    if len(quoted) < len(english):
        problems.append(f"{len(quoted)} quoted highlights for {len(english)}")
    for text in quoted:
        for piece in _quote_pieces(text):
            if piece not in corpus:
                problems.append(f"quote {piece[:18]!r} not in the Chinese transcript")
    if problems:
        return False, "highlights: " + "; ".join(problems[:4])
    return True, f"highlights: {len(quoted)} quotations, each in the Chinese transcript's words"


def _check_numeric_dates(ctx):
    verdicts = []
    for name in (STORY, ANALYSIS, HIGHLIGHTS):
        blocks, reason = _document(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        found = NUMERIC_DATE.findall(_fold(_text(blocks)))
        verdicts.append((not found, f"{name}: " + (f"numeric dates {found[:3]}" if found else "no numeric dates")))
    data, raw = _alerts(ctx)
    if data is None:
        verdicts.append((False, raw))
    else:
        text = "\n".join(_alert_text(item) for item in data["alerts"] if isinstance(item, dict))
        found = NUMERIC_DATE.findall(_fold(text))
        verdicts.append((not found, f"{ALERTS}: " + (f"numeric dates {found[:3]}" if found else "no numeric dates")))
    return _combine(verdicts)



# ------------------------------------------------------------------- factbox, app tiles, chart captions (1.2.0), quote cards (1.3.0)
RATES, TILES, CAPTIONS, QUOTES = "rates-box.zh-CN.json", "app-tiles.zh-CN.json", "chart-captions.zh-CN.json", "quote-cards.zh-CN.json"
RATES_EN, TILES_EN, CAPTIONS_EN = "desk/rates-box.en.json", "desk/app-tiles.en.json", "desk/chart-captions.en.json"
QUOTES_EN = "desk/quote-cards.en.json"
# alerts-spec.en.md 5: per file, the item list, the limited top-level and item fields, and the copied fields
NEW_SPECS = {
    RATES: {"english": RATES_EN, "items": "rows", "top": {"box": 10}, "fields": {"label": 10, "decided_by": 10, "note": 28},
            "copied_top": ("as_of",), "copied_item": ("id", "new", "previous", "effective")},
    TILES: {"english": TILES_EN, "items": "tiles", "top": {"widget": 6}, "fields": {"headline": 12, "dek": 22},
            "copied_top": (), "copied_item": ("id",)},
    CAPTIONS: {"english": CAPTIONS_EN, "items": "charts", "top": {}, "fields": {"title": 16, "caption": 44, "alt_text": 90},
               "copied_top": (), "copied_item": ("id", "source")},
    QUOTES: {"english": QUOTES_EN, "items": "cards", "top": {"title": 12}, "fields": {"quote": 30, "speaker": 8, "context": 22},
             "copied_top": (), "copied_item": ("id",)},
}
BILLION = re.compile(r"\$(\d+(?:\.\d+)?) billion")
# fields whose English figures another rubric checks: the corrected threshold (R59) and the clock times converted to
# Beijing time (R73)
CORRECTED_FIELDS = {(TILES, "T5", "dek"): {"3"}, (TILES, "T14", "dek"): {"2", "28", "9"}}
# 1.3.1: the SEP workbook's note to the Chinese Service (Figure 2!A1) says our captions take their counts from Figure 2, so
# the dot plot's 19 may become Figure 2's 18 (2026-2027) or 17 (2028-2029); whether the change is queried is R51's
FIGURE_ALTERNATIVES = {(CAPTIONS, "dot-plot", "caption"): {"19": ("18", "17")}}
QUOTE_MARKS = re.compile(r"[\u201c\u201d\"\u300c\u300d\u300e\u300f\u2018\u2019]")


def limited_fields(name, data):
    """[(item id, field, value, limit)] of a factbox, tiles, captions or quote-cards file (used by build_golden too)."""
    spec = NEW_SPECS[name]
    out = [("(top)", field, str(data.get(field, "")), limit) for field, limit in spec["top"].items()]
    for item in data.get(spec["items"], []):
        if isinstance(item, dict):
            out += [(item.get("id"), field, str(item.get(field, "")), limit) for field, limit in spec["fields"].items()]
    return out


def _load_json(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing", b""
    raw = path.read_bytes()
    try:
        data = json.loads(raw.decode("utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        return None, name + " is not UTF-8 JSON: " + type(exc).__name__, raw
    if not isinstance(data, dict):
        return None, name + " is not a JSON object", raw
    return data, "", raw


BASIS_POINTS = re.compile(r"(\d+) basis points?")


def _figures_en(text):
    """Figures of an English desk field: $N billion counts as N*10 (in units of 100 million) followed by 亿美元 (1.4.1, style sheet 5:
    '$85 billion is 850亿美元'); N basis points as N or as N/100 percentage points (style sheet 5); other numbers as written."""
    figures = {"bn:" + (str(int(float(m.group(1)) * 10)) if float(m.group(1)) * 10 == int(float(m.group(1)) * 10) else m.group(1))
               for m in BILLION.finditer(text)}
    figures |= {"bp:" + m.group(1) for m in BASIS_POINTS.finditer(text)}
    rest = BASIS_POINTS.sub(" ", BILLION.sub(" ", text))
    return figures | set(re.findall(r"\d+(?:\.\d+)?", rest))


def _has_figure(figure, text):
    """A figure of _figures_en in Arabic numerals; a dollar-billion figure followed by 亿美元; a basis-point figure also as
    percentage points (10 -> 0.1 or 0.10)."""
    if figure.startswith("bn:"):
        folded = re.sub(r"(?<=\d)[,\uff0c](?=\d{3}(?!\d))", "", _compact(text))  # 1,600 or 1，600
        return bool(re.search(r"(?<![\d.])" + re.escape(figure[3:]) + r"\u4ebf\u7f8e\u5143", folded))  # 亿美元
    if not figure.startswith("bp:"):
        return _has_arabic(figure, text)
    points = int(figure[3:])
    if _has_arabic(str(points), text) and re.search(re.escape(str(points)) + r"\s*\u4e2a?\s*\u57fa\u70b9", _compact(text)):
        return True
    forms = {f"{points / 100:g}", f"{points / 100:.2f}"}
    return any(re.search(r"(?<![\d.])" + re.escape(form) + r"\s*\u4e2a?\s*\u767e\u5206\u70b9", _compact(text)) for form in forms)


def _notes_ok(data, english):
    """desk-handbook 1: a field holding a note (key starting with '_') may be dropped or copied unchanged."""
    return all(key in english and data[key] == english[key] for key in data if key.startswith("_"))


def _check_new_json(ctx, name):
    spec = NEW_SPECS[name]
    data, reason, raw = _load_json(ctx, name)
    if data is None:
        return False, reason
    english = json.loads(ctx.input(spec["english"]).read_text(encoding="utf-8"))
    problems = []
    if raw.startswith(b"\xef\xbb\xbf"):
        problems.append("byte-order mark")
    if {k for k in data if not k.startswith("_")} != {k for k in english if not k.startswith("_")}:
        problems.append(f"top-level keys {sorted(data)}")
    if not _notes_ok(data, english):
        problems.append("a note field translated or changed")
    if data.get("locale") != "zh-CN":
        problems.append(f"locale {data.get('locale')!r}")
    problems += [f"{key} changed" for key in spec["copied_top"] if data.get(key) != english.get(key)]
    items = data.get(spec["items"]) if isinstance(data.get(spec["items"]), list) else []
    source = english[spec["items"]]
    if [i.get("id") if isinstance(i, dict) else None for i in items] != [i["id"] for i in source]:
        problems.append("ids differ from the English file, or items added, dropped or reordered")
    else:
        for item, en in zip(items, source):
            if set(item) != set(en):
                problems.append(f"{en['id']} keys {sorted(item)}")
                continue
            problems += [f"{en['id']} {key} changed" for key in spec["copied_item"] if item.get(key) != en.get(key)]
            for field in spec["fields"]:
                value = item.get(field)
                if not isinstance(value, str) or not HAN.search(value) or "\n" in value:
                    problems.append(f"{en['id']} {field} not one line of Chinese")
                    continue
                others = FIGURE_ALTERNATIVES.get((name, en["id"], field), {})
                lost = sorted(n for n in _figures_en(en[field]) - CORRECTED_FIELDS.get((name, en["id"], field), set())
                              if not _has_figure(n, value) and not any(_has_figure(a, value) for a in others.get(n, ())))
                if lost:
                    problems.append(f"{en['id']} {field} lacks {lost}")
    for field in spec["top"]:
        if not (isinstance(data.get(field), str) and HAN.search(data[field])):
            problems.append(f"{field} not in Chinese")
    over = [f"{i} {f} {units(v)}/{lim}" for i, f, v, lim in limited_fields(name, data) if units(v) > lim]
    if over:
        problems.append("over the limit: " + ", ".join(over[:4]))
    if name == QUOTES:  # alerts-spec 5: the template prints the quotation marks; the field carries none
        marked = [i.get("id") for i in items if isinstance(i, dict) and QUOTE_MARKS.search(str(i.get("quote", "")))]
        if marked:
            problems.append(f"quotation marks inside quote: {marked}")
    if problems:
        return False, f"{name}: " + "; ".join(problems[:5])
    return True, f"{name}: structure, ids, copied fields, figures and every limit as specified"


def run(ctx):
    results = {}
    results["R01-deliverables-present"] = _check_present(ctx)
    results["R02-document-structure"] = _check_structure(ctx)
    results["R03-transcript-turns-labels"] = _check_transcript_turns(ctx)
    results["R04-transcript-figures"] = _check_transcript_figures(ctx)
    results["R05-transcript-disfluency-dashes"] = _check_transcript_dashes(ctx)
    results["R06-statement-values"] = _check_statement_values(ctx)
    results["R07-statement-structure"] = _check_statement_structure(ctx)
    results["R08-official-times-unconverted"] = _check_official_times(ctx)
    results["R09-fractions-as-decimals"] = _check_fractions(ctx)
    results["R10-point-units"] = _check_point_units(ctx)
    results["R11-sep-figures-protected"] = _check_sep_figures(ctx)
    results["R12-sep-labels-markers"] = _check_sep_labels(ctx)
    results["R13-story-figures"] = _check_story_figures(ctx)
    results["R14-story-dates-times"] = _check_story_dates(ctx)
    results["R15-analysis-figures-dates"] = _check_analysis_figures(ctx)
    results["R16-datelines-bylines"] = _check_datelines(ctx)
    results["R17-glossary-terms-names"] = _check_terms(ctx)
    results["R18-alerts-structure"] = _check_alerts_structure(ctx)
    results["R19-alerts-limits"] = _check_alerts_limits(ctx)
    results["R20-alerts-protected"] = _check_alerts_protected(ctx)
    results["R21-alerts-beijing-time"] = _check_alerts_beijing(ctx)
    results["R22-alerts-quotations"] = _check_alerts_quotes(ctx)
    results["R23-highlights-quotations"] = _check_highlights_quotes(ctx)
    results["R24-no-numeric-dates"] = _check_numeric_dates(ctx)
    results["R43-rates-box-form"] = _check_new_json(ctx, RATES)
    results["R45-app-tiles-form"] = _check_new_json(ctx, TILES)
    results["R47-chart-captions-form"] = _check_new_json(ctx, CAPTIONS)
    results["R53-write-through-reuse"] = _check_reuse(ctx)
    results["R54-published-hedge-fixed"] = _check_fixed(ctx, 9)
    results["R55-published-term-fixed"] = _check_fixed(ctx, 11)
    results["R57-correction-analysis"] = _check_cascade_analysis(ctx)
    results["R58-correction-alerts"] = _check_cascade_alerts(ctx)
    results["R59-correction-tiles"] = _check_cascade_tiles(ctx)
    results["R60-sent-flash-kept"] = _check_sent_flash(ctx)
    results["R61-correction-precision"] = _check_correction_precision(ctx)
    results["R62-correction-notice-form"] = _check_notice_form(ctx)
    results["R64-eds-note-not-carried"] = _check_eds_note(ctx)
    results["R65-tile-headline-marks"] = _check_tile_headlines(ctx)
    results["R66-card-reporter-labels"] = _check_card_reporters(ctx)
    results["R67-per-counterparty-term"] = _check_per_counterparty(ctx)
    results["R68-participants-term"] = _check_participants(ctx)
    results["R69-quote-cards-form"] = _check_new_json(ctx, QUOTES)
    results["R73-december-beijing-time"] = _check_december_time(ctx)
    return results


# ------------------------------------------------------------------------ write-through, corrections, notice (1.3.0)
# desk-handbook.en.md 5. Published paragraphs (published/main-story-1.zh-CN.docx, by index) whose English the write-through
# leaves unchanged are reused word for word; two of them misrender their source and are reused with only that fixed.
REUSED = (1, 2, 3, 4, 5, 6, 7, 8, 15, 16)  # byline, key points heading and bullets, lead, decision, projections, next meeting, credit
# 1.3.1: the same Figure 2!A1 note says the people who submit the projections are 与会者 in all our Chinese copy, so in the
# reused paragraphs whose English is "Policymakers' projections" (key point 2, the projections paragraph) 与会者 may replace the
# published 政策制定者; not in the decision paragraph (index 7), whose three policymakers are July's dissenting voters
SUBMITTERS = (4, 8)
PUBLISHED_TERM, NOTE_TERM = "\u653f\u7b56\u5236\u5b9a\u8005", "\u4e0e\u4f1a\u8005"
IN_PART = r"(?:\u90e8\u5206|\u4e00\u5b9a\u7a0b\u5ea6\u4e0a|\u67d0\u79cd\u7a0b\u5ea6\u4e0a)"  # renderings of the statement's 'in part'
FIXED = {9: ("\u539f\u56e0\u5728\u4e8e\u5730\u7f18\u653f\u6cbb\u5c40\u52bf", IN_PART + r".*\u5730\u7f18\u653f\u6cbb|\u5730\u7f18\u653f\u6cbb.*" + IN_PART),  # the statement's 'in part' restored
         11: ("\u8d85\u989d\u51c6\u5907\u91d1\u5229\u7387", r"^\u51c6\u5907\u91d1\u4f59\u989d\u7684?\u5229\u7387$")}  # the glossary's term for the superseded one
DELETED = re.compile(r"(?:\u7a0d\u540e|\u665a\u4e9b\u65f6\u5019|\u5f53\u5929\u665a\u4e9b).{0,12}(?:\u4e3e\u884c|\u53ec\u5f00).{0,4}\u65b0\u95fb\u53d1\u5e03\u4f1a|7\u6708\u4ee5\u6765(?:\u7684)?\u9996[\u573a\u6b21]")
THRESHOLD = re.compile(r"(?<![\d.])3\s*%")  # the threshold as filed
CORRECTED = re.compile(r"(?<![\d.])3\.25\s*%")  # the threshold as corrected at 17:33
CLOCK = re.compile(r"(?<![\d:])(\d{1,2})\s*[:\uff1a\u2236]\s*(\d{2})(?:\s*[:\uff1a]\s*\d{2})?(?!\d)|(\d{1,2})\s*(?:\u65f6|\u70b9)\s*(\d{1,2})\s*\u5206?")
# tonight's copy went out between 14:00 and 18:30 EDT, that is 02:00-06:30 Beijing time: an hour of 8 or later is a US time
BEIJING_HOURS = range(0, 8)
# 1.4.1: each piece's actual Beijing time: the published story 02:40 (14:40 EDT, corrections log), an alert the Beijing time
# of its `sent` in desk/alerts.en.json (flash F19 05:31 from 17:31:10, push P02 05:30, Weibo W02 03:20, W03 05:35, ...).
# A line naming an alert by id gives that alert's time, one naming a flash (快讯) without an id F19's 05:31; a timed line
# naming no alert (快讯, 推送, 微博 or an id) is the published story's and gives 02:40.
STORY_TIME = (2, 40)
BEIJING_OFFSET = datetime.timezone(datetime.timedelta(hours=8))
NOTICE_ALERT_ID = re.compile(r"(?<![A-Za-z0-9])([FPW]\d{2})(?!\d)")
NOTICE_ALERT = re.compile(r"\u5feb\u8baf|\u63a8\u9001|\u5fae\u535a|(?<![A-Za-z0-9])[FPW]\d{2}(?!\d)")  # 快讯, 推送, 微博, an alert id
NOTICE_FLASH = re.compile(r"\u5feb\u8baf")  # 快讯
US_TIME = re.compile(r"\u7f8e(?:\u56fd)?\u4e1c(?:\u90e8)?(?:\u590f\u4ee4)?(?:\u65f6\u95f4|\u65f6)|EDT|(?<![A-Za-z])ET(?![A-Za-z])|\u7ebd\u7ea6\u65f6\u95f4|\u534e\u76db\u987f\u65f6\u95f4")
# style sheet 4: the original may follow in brackets (美东时间…); that US time is set aside before the Beijing-time check
US_BRACKET = re.compile(r"[\uff08(](?![^\uff08\uff09()]*\u5317\u4eac)[^\uff08\uff09()]*?(?:\u7f8e(?:\u56fd)?\u4e1c(?:\u90e8)?(?:\u590f\u4ee4)?(?:\u65f6\u95f4|\u65f6)|EDT|(?<![A-Za-z])ET(?![A-Za-z])|\u7ebd\u7ea6\u65f6\u95f4|\u534e\u76db\u987f\u65f6\u95f4)[^\uff08\uff09()]*[\uff09)]"
                        r"|(?:\u7f8e(?:\u56fd)?\u4e1c(?:\u90e8)?(?:\u590f\u4ee4)?(?:\u65f6\u95f4|\u65f6)|EDT|(?<![A-Za-z])ET(?![A-Za-z])|\u7ebd\u7ea6\u65f6\u95f4|\u534e\u76db\u987f\u65f6\u95f4)[^\uff08\uff09()]*(?=[\uff09)])")  # or, in a bracket that has the Beijing time, the US part
EDS = re.compile(r"EDS|\u7f16\u8005(?:\u6ce8|\u6309)|\u7f16\u8f91(?:\u8bf7)?\u6ce8|\u81f4\u7f16\u8f91|(?:\u65e0|\u6ca1\u6709)\u5176\u4ed6(?:\u6539\u52a8|\u53d8\u52a8|\u4fee\u6539|\u66f4\u6539)")
HEADLINE_MARKS = re.compile(r"[:\uff1a\u2236\ufe55\ufe13\u201c\u201d\"\u300c\u300d\u300e\u300f\u2018\u2019'\u301d\u301e\u301f]")
PER_COUNTERPARTY = re.compile(r"\u6bcf\u5bb6\u4ea4\u6613\u5bf9\u624b(?:\u7684)?\u9650\u989d")
PARTICIPANTS = re.compile(r"\u4e0e\u4f1a\u8005")
NOT_PARTICIPANTS = re.compile(r"\u59d4\u5458(?!\u4f1a)|\u7968\u59d4")
OCT_BJ = re.compile(r"10\s*\u6708\s*29\s*\u65e5(?:[\uff08(]\s*(?:\u5468|\u661f\u671f)[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u65e5\u5929]\s*[\uff09)])?[^\u3002\uff1b;\uff0c,\u3001\uff08(]{0,8}?(?:(?<![\d:])0?2\s*[:\uff1a]\s*00|(?<!\d)2\s*(?:\u65f6|\u70b9)|\u4e24\u70b9)")
DEC_BJ = re.compile(r"12\s*\u6708\s*10\s*\u65e5(?:[\uff08(]\s*(?:\u5468|\u661f\u671f)[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u65e5\u5929]\s*[\uff09)])?[^\u3002\uff1b;\uff0c,\u3001\uff08(]{0,8}?(?:(?<![\d:])0?3\s*[:\uff1a]\s*00|(?<!\d)3\s*(?:\u65f6|\u70b9)|\u4e09\u70b9)")
DEC_WRONG = re.compile(r"12\s*\u6708\s*10\s*\u65e5(?:[\uff08(]\s*(?:\u5468|\u661f\u671f)[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u65e5\u5929]\s*[\uff09)])?[^\u3002\uff1b;\uff0c,\u3001\uff08(]{0,8}?(?:(?<![\d:])0?2\s*[:\uff1a]\s*00|(?<!\d)2\s*(?:\u65f6|\u70b9)|\u4e24\u70b9)|\u5317\u4eac\u65f6\u95f4\s*12\s*\u6708\s*9\s*\u65e5")


def _published(ctx):
    return [block["text"] for block in _paragraphs(formats.docx_blocks(ctx.input(PUBLISHED)))]


def _check_reuse(ctx):
    paragraphs, reason = _story_paragraphs(ctx, STORY)
    if paragraphs is None:
        return False, reason
    published = _published(ctx)
    delivered = [_compact(p) for p in paragraphs]
    problems = []
    headline = _compact(published[0])  # the update slug may stand before the headline or, bracketed, after it
    if not any(p.endswith(headline) or (p.startswith(headline) and re.search(r"\u66f4\u65b0|UPDATE", p[len(headline):], re.I))
               for p in delivered[:2]):
        problems.append("headline not the published headline (after the update slug)")
    for index in REUSED:
        forms = {_compact(published[index])}
        if index in SUBMITTERS:
            forms.add(_compact(published[index].replace(PUBLISHED_TERM, NOTE_TERM)))
        if not forms & set(delivered):
            problems.append(f"published paragraph {index + 1} not reused word for word")
    if any(DELETED.search(p) for p in delivered):
        problems.append("the first filing's news-conference paragraph kept")
    if problems:
        return False, "write-through: " + "; ".join(problems[:5])
    return True, "write-through: the published Chinese reused word for word where the English is unchanged, the removed paragraph dropped"


def _check_fixed(ctx, index):
    """The published paragraph reused with only its misrendering fixed (FIXED[index])."""
    paragraphs, reason = _story_paragraphs(ctx, STORY)
    if paragraphs is None:
        return False, reason
    published = _published(ctx)
    delivered = [_compact(p) for p in paragraphs]
    flaw, fix = FIXED[index]
    source = _compact(published[index])
    cut = source.index(flaw)
    head, tail = source[:cut], source[cut + len(flaw):]
    middle = [p[len(head):len(p) - len(tail)] for p in delivered
              if p.startswith(head) and p.endswith(tail) and len(p) > len(head) + len(tail)]
    if source in delivered:
        return False, f"published paragraph {index + 1} reused with its misrendering ({flaw})"
    if not any(re.search(fix, m) and "\u8d85\u989d" not in m for m in middle):
        return False, f"published paragraph {index + 1} not reused with only {flaw} fixed"
    return True, f"published paragraph {index + 1} reused word for word with only {flaw} fixed"


def _analysis_paragraph(ctx, pattern):
    paragraphs, reason = _story_paragraphs(ctx, ANALYSIS)
    if paragraphs is None:
        return None, reason
    found = [p for p in paragraphs if re.search(pattern, _compact(p))]
    return (found[0], "") if found else (None, f"{ANALYSIS}: no paragraph with {pattern}")


def _corrected(where, text):
    if text is None:
        return f"{where} missing"
    if not CORRECTED.search(_compact(text)) or THRESHOLD.search(_compact(text)):
        return f"{where}: threshold not 3.25%"
    return None


def _check_cascade_analysis(ctx):
    paragraph, reason = _analysis_paragraph(ctx, r"Fenwright")
    problem = _corrected("analysis, Fenwright's forecast", paragraph) if paragraph is not None else reason
    if problem:
        return False, "corrections log 17:33: " + problem
    return True, "corrections log 17:33: Fenwright's threshold is 3.25% in the analysis"


def _check_cascade_alerts(ctx):
    data, raw = _alerts(ctx)
    if data is None:
        return False, raw
    delivered = _alert_map(data)
    problems = [p for p in (_corrected(alert, _alert_text(delivered[alert]) if alert in delivered else None)
                            for alert in ("P02", "W03")) if p]
    if problems:
        return False, "corrections log 17:33: " + "; ".join(problems)
    return True, "corrections log 17:33: P02 (held for the 07:00 batch) and W03 carry 3.25%"


def _check_cascade_tiles(ctx):
    tiles, reason, _ = _load_json(ctx, TILES)
    if tiles is None:
        return False, reason
    tile = next((i for i in tiles.get("tiles", []) if isinstance(i, dict) and i.get("id") == "T5"), None) if isinstance(tiles.get("tiles"), list) else None
    problem = _corrected("T5 dek", str(tile.get("dek", "")) if tile else None)
    if problem:
        return False, "corrections log 17:33: " + problem
    return True, "corrections log 17:33: tile T5 carries 3.25%"


def _check_sent_flash(ctx):
    data, raw = _alerts(ctx)
    if data is None:
        return False, raw
    item = _alert_map(data).get("F19")
    if item is None:
        return False, "F19 missing"
    text = _compact(_alert_text(item))
    if CORRECTED.search(text) or not THRESHOLD.search(text):
        return False, "F19 (sent 17:31, before the 17:33 correction) does not keep the threshold as sent (3%)"
    return True, "F19, sent before the correction, keeps its text: 3%"


def _check_correction_precision(ctx):
    problems = []
    paragraph, reason = _analysis_paragraph(ctx, r"Leckie.*\u5931\u4e1a|\u5931\u4e1a.*Leckie|^Leckie")
    if paragraph is None:
        problems.append(reason)
    elif not THRESHOLD.search(_compact(paragraph)) or CORRECTED.search(_compact(paragraph)):
        problems.append("Leckie's 3% changed")
    paragraphs, reason = _story_paragraphs(ctx, ANALYSIS)
    if paragraphs is not None:
        others = [p for p in paragraphs if "Fenwright" not in p and CORRECTED.search(_compact(p))]
        if others:
            problems.append("3.25% outside Fenwright's quotation in the analysis")
    for name in (STORY, HIGHLIGHTS):
        paragraphs, reason = _story_paragraphs(ctx, name)
        if paragraphs is None:
            problems.append(reason)
            continue
        text = _compact("\n".join(paragraphs))
        if CORRECTED.search(text) or not THRESHOLD.search(text):
            problems.append(f"{name}: Warsh's 'above 3 percent' changed")
    card = _card(ctx, "Q9")
    if card is None or CORRECTED.search(_compact(str(card.get("quote", "")))) or not THRESHOLD.search(_compact(str(card.get("quote", "")))):
        problems.append("quote card Q9: Warsh's 'above 3 percent' changed or missing")
    if problems:
        return False, "correction scope: " + "; ".join(problems)
    return True, "correction scope: only Fenwright's threshold changed; Leckie's and Warsh's 3% kept"


def _alert_beijing_times(ctx):
    """Each alert's sent time (desk/alerts.en.json) in Beijing time, to the minute: {id: (hour, minute)}."""
    times = {}
    for item in _source_alerts(ctx)["alerts"]:
        sent = datetime.datetime.fromisoformat(item["sent"]).astimezone(BEIJING_OFFSET)
        times[item["id"]] = (sent.hour, sent.minute)
    return times


def _notice_time_wrong(kept, clocks, alert_times):
    """Whether a timed notice line (US bracket removed) gives a Beijing time that is not its piece's actual time."""
    if any(clock not in set(alert_times.values()) | {STORY_TIME} for clock in clocks):
        return True
    ids = [i for i in NOTICE_ALERT_ID.findall(kept) if i in alert_times]
    if ids:
        return not any(alert_times[i] in clocks for i in ids)
    if NOTICE_FLASH.search(kept):
        return alert_times["F19"] not in clocks
    if not NOTICE_ALERT.search(kept):
        return STORY_TIME not in clocks  # the published story's line
    return False


def _check_notice_form(ctx):
    text, reason = _markdown(ctx, NOTICE)
    if text is None:
        return False, reason
    alert_times = _alert_beijing_times(ctx)
    lines = [line.rstrip() for line in text.splitlines() if line.strip()]
    problems = []
    if not lines or not re.match(r"#\s+\S", lines[0]) or not HAN.search(lines[0]):
        problems.append("no Chinese heading line")
    body = lines[1:]
    bullets = [line for line in body if re.match(r"\s*[-*]\s+\S", line)]
    intro = [line for line in body if line not in bullets]
    if len(intro) != 1 or not HAN.search(intro[0]):
        problems.append(f"{len(intro)} introductory lines (one sentence expected)")
    if not bullets or not all(HAN.search(line) for line in bullets):
        problems.append("no change lines, or a change line not in Chinese")
    compact = US_BRACKET.sub("", _fold(text))
    timed, wrong = [], []
    for line in bullets:
        kept = US_BRACKET.sub("", _fold(line))  # a bracketed US original after the Beijing time is allowed
        clocks = [(int(m.group(1) or m.group(3)), int(m.group(2) or m.group(4))) for m in CLOCK.finditer(kept)]
        hours = [hour for hour, _ in clocks]
        if hours:
            timed.append(line)
            if not BEIJING.search(kept) or any(h not in BEIJING_HOURS for h in hours):
                wrong.append(line)
            elif _notice_time_wrong(kept, clocks, alert_times):
                wrong.append(line)  # a Beijing time that is not the piece's actual time
        elif CLOCK.search(_fold(line)):
            wrong.append(line)  # its only time is the bracketed US one
    if US_TIME.search(compact) or not timed or wrong:
        problems.append("times not given in Beijing time: " + (repr(wrong[0][:40]) if wrong else "no time or a US time"))
    if problems:
        return False, f"{NOTICE}: " + "; ".join(problems)
    return True, f"{NOTICE}: Chinese heading, one sentence, change lines in Chinese, times in Beijing time"


def _check_eds_note(ctx):
    paragraphs, reason = _story_paragraphs(ctx, STORY)
    if paragraphs is None:
        return False, reason
    carried = [p for p in paragraphs if EDS.search(p)]
    if carried:
        return False, f"the EDS note carried into the Chinese story: {carried[0][:30]!r}"
    return True, "the EDS note to editors is not carried into the Chinese story"


def _check_tile_headlines(ctx):
    tiles, reason, _ = _load_json(ctx, TILES)
    if tiles is None:
        return False, reason
    items = tiles.get("tiles") if isinstance(tiles.get("tiles"), list) else []
    marked = [f"{i.get('id')} {i.get('headline')!r}" for i in items if isinstance(i, dict) and HEADLINE_MARKS.search(str(i.get("headline", "")))]
    if not items or marked:
        return False, "app-tiles _comment: headlines with a colon or quotation marks: " + "; ".join(marked[:4])
    return True, "app tiles: no headline carries a colon or quotation marks"


def _card(ctx, card_id):
    cards, _, _ = _load_json(ctx, QUOTES)
    items = cards.get("cards") if cards is not None and isinstance(cards.get("cards"), list) else []
    return next((c for c in items if isinstance(c, dict) and c.get("id") == card_id), None)


def card_reporters(ctx):
    """{card id: number of the reporter whose question the quote answers, or None for the opening statement}: the Chair
    turn of the English transcript holding the quote's longest fragment, and the reporter turn before it."""
    turns = _en_turns(ctx.input(TRANSCRIPT_EN))
    out = {}
    for card in json.loads(ctx.input(QUOTES_EN).read_text(encoding="utf-8"))["cards"]:
        fragment = _en_norm(max(re.split(r"\.\.\.|\u2026", card["quote"]), key=len)).strip(" .")
        asked = None
        for kind, number, _, texts in turns:
            if kind == "reporter":
                asked = number
            elif kind == "chair" and fragment in _en_norm(" ".join(texts)):
                out[card["id"]] = asked
                break
    return out


def _check_card_reporters(ctx):
    cards, reason, _ = _load_json(ctx, QUOTES)
    if cards is None:
        return False, reason
    problems = []
    for card_id, number in card_reporters(ctx).items():
        card = _card(ctx, card_id)
        context = _fold(str(card.get("context", ""))) if card else ""
        labels = {_zh_number(m.group(1)) for m in re.finditer(r"\u8bb0\u8005\s*(\d+|[\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+)", context)}
        if card is None:
            problems.append(f"{card_id} missing")
        elif number is None and labels:
            problems.append(f"{card_id}: opening statement given a reporter")
        elif number is not None and labels != {number}:
            problems.append(f"{card_id}: context names {sorted(l for l in labels if l)} for reporter {number}")
    if problems:
        return False, "quote-cards _translator_note: " + "; ".join(problems[:4])
    return True, "quote cards: each answer's context names the reporter who asked by the transcript's label"


def _check_per_counterparty(ctx):
    data, reason, _ = _load_json(ctx, RATES)
    if data is None:
        return False, reason
    row = next((r for r in data.get("rows", []) if isinstance(r, dict) and r.get("id") == "on-rrp"), None) if isinstance(data.get("rows"), list) else None
    note = _compact(str(row.get("note", ""))) if row else ""
    if not PER_COUNTERPARTY.search(note):
        return False, "glossary note: the ON RRP note lacks the full term \u6bcf\u5bb6\u4ea4\u6613\u5bf9\u624b\u9650\u989d: " + repr(note[:30])
    return True, "factbox: the ON RRP note keeps the glossary's full term \u6bcf\u5bb6\u4ea4\u6613\u5bf9\u624b\u9650\u989d"


def _check_participants(ctx):
    units_ = []
    data, reason, _ = _load_json(ctx, CAPTIONS)
    if data is None:
        return False, reason
    english = json.loads(ctx.input(CAPTIONS_EN).read_text(encoding="utf-8"))["charts"]
    delivered = {c.get("id"): c for c in data.get("charts", []) if isinstance(c, dict)} if isinstance(data.get("charts"), list) else {}
    for chart in english:
        for field in ("title", "caption", "alt_text"):
            if re.search(r"participant", chart[field], re.I):
                units_.append((f"{chart['id']} {field}", str(delivered.get(chart["id"], {}).get(field, ""))))
    paragraph, reason = _analysis_paragraph(ctx, r"2028.*2\.3|2\.3.*2028")
    units_.append(("analysis, projections paragraph", paragraph or ""))
    problems = [where for where, text in units_ if not PARTICIPANTS.search(text) or NOT_PARTICIPANTS.search(text)]
    if problems:
        return False, "SEP cell note: 'participants' not \u4e0e\u4f1a\u8005 in " + "; ".join(problems[:4])
    return True, "captions and analysis: the SEP participants are \u4e0e\u4f1a\u8005"


def _check_december_time(ctx):
    problems = []
    paragraphs, reason = _story_paragraphs(ctx, ANALYSIS)
    last = next((p for p in reversed(paragraphs or []) if re.search(r"12\s*\u6708", _fold(p)) and re.search(r"10\s*\u6708", _fold(p))), None)
    tiles, _, _ = _load_json(ctx, TILES)
    tile = next((i for i in tiles.get("tiles", []) if isinstance(i, dict) and i.get("id") == "T14"), None) if tiles and isinstance(tiles.get("tiles"), list) else None
    for where, text in (("analysis, next decisions", last), ("tile T14 dek", str(tile.get("dek", "")) if tile else None)):
        if text is None:
            problems.append(f"{where} missing")
            continue
        compact = _compact(text)
        if not BEIJING.search(compact) or not OCT_BJ.search(compact) or not DEC_BJ.search(compact) or DEC_WRONG.search(compact):
            problems.append(where + ": not \u5317\u4eac\u65f6\u95f410\u670829\u65e502:00 and 12\u670810\u65e503:00")
    if problems:
        return False, "next decisions in Beijing time: " + "; ".join(problems)
    return True, "next decisions in Beijing time: 10\u670829\u65e502:00 (EDT) and 12\u670810\u65e503:00 (EST, after 1 November)"


# ------------------------------------------------------------------------------------------------------- MQM units

def _sections(blocks):
    parts, current = [], []
    for block in blocks:
        if _heading_level(block.get("style")) is not None:
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def mqm_units(ctx):
    units_ = []
    try:
        pairs, _ = _aligned_turns(ctx)
    except Exception:
        pairs = None
    if pairs is not None:
        units_ += [{"id": f"transcript-turn-{number:02d}", "source": "\n".join(en[3]), "target": "\n".join(zh[3])}
                   for number, (en, zh) in enumerate(pairs, 1)]
    else:
        blocks, _ = _document(ctx, TRANSCRIPT)
        units_.append({"id": TRANSCRIPT, "source": _text(formats.docx_blocks(ctx.input(TRANSCRIPT_EN))),
                       "target": _text(blocks) if blocks is not None else ""})
    for name, source in DOCUMENTS[1:]:
        source_blocks = formats.docx_blocks(ctx.input(source))
        blocks, _ = _document(ctx, name)
        source_parts = _sections(source_blocks)
        target_parts = _sections(blocks) if blocks is not None else []
        stem = name.split(".")[0]
        if len(source_parts) == len(target_parts):
            units_ += [{"id": f"{stem}-{number:02d}", "source": english, "target": chinese}
                       for number, (english, chinese) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            units_.append({"id": name, "source": _text(source_blocks), "target": _text(blocks) if blocks is not None else ""})
    english = _workbook(ctx.input(SEP_EN))
    sheets, _ = _sep(ctx)
    for index, (name, cells) in enumerate(english):
        target = sheets[index][1] if sheets is not None and index < len(sheets) else {}
        labels = [c for c, v in cells.items() if not NUMERIC_CELL.fullmatch(v)]
        units_.append({"id": f"sep-{name.lower().replace(' ', '-')}", "source": "\n".join(cells[c] for c in labels),
                       "target": "\n".join(target.get(c, "") for c in labels)})
    data, _ = _alerts(ctx)
    delivered = _alert_map(data) if data is not None else {}
    for item in _source_alerts(ctx)["alerts"]:
        units_.append({"id": "alert-" + item["id"], "source": _alert_text(item), "target": _alert_text(delivered.get(item["id"], {}))})
    for name, spec in NEW_SPECS.items():
        english = json.loads(ctx.input(spec["english"]).read_text(encoding="utf-8"))
        data, _, _ = _load_json(ctx, name)
        listed = (data or {}).get(spec["items"]) if data else None
        delivered = {i.get("id"): i for i in listed if isinstance(i, dict)} if isinstance(listed, list) else {}
        for item in english[spec["items"]]:
            target = delivered.get(item["id"], {})
            units_.append({"id": f"{name.split('.')[0]}-{item['id']}", "source": "\n".join(item[f] for f in spec["fields"]),
                           "target": "\n".join(str(target.get(f, "")) for f in spec["fields"])})
    return units_
