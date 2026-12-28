"""Deterministic checks and MQM unit alignment for flood-warning-en-zh."""
import csv
import json
import re
import unicodedata

from tools.mtm import formats

DOCX = "feature.zh-CN.docx"
SRT = "interview.zh-CN.srt"
EXPLAINER = "warnings-explainer.zh-CN.docx"
SUMMARY = "review-summary.zh-CN.docx"
KAUR = "interview-kaur.zh-CN.srt"
LEADER = "leader.zh-CN.docx"
SMS = "sms-alerts.zh-CN.json"
WECHAT = "wechat-post.zh-CN.md"
PUSH = "app-push.zh-CN.json"
CARD = "flood-card.zh-CN.docx"
QUERIES = "translator-queries.en.md"
BRIEF = "reference/chinese-brief-0302.md"
SMS_EN = "edition/digital/sms-alerts.en.json"
PUSH_EN = "edition/digital/app-push.en.json"
CARD_EN = "edition/print/flood-card.en.docx"
EXPLAINER_EN = "edition/print/warnings-explainer.en.docx"
PUBLISHED_EN = "reference/warnings-explainer-2025.en.docx"
PUBLISHED_ZH = "reference/warnings-explainer-2025.zh-CN.docx"
SEND_LOG = "desk/text-alert-send-log.csv"
NAMES_SHEET = "desk/names-and-terms.csv"
# The formats specification (desk/formats-spec.en.md), counting every character as one: an alert at most 70, a push
# title 14 and body 40, a flood-card cell 24, the WeChat title 64 and digest 120.
SMS_LIMIT = 70
PUSH_TITLE_LIMIT = 14
PUSH_BODY_LIMIT = 40
CARD_LIMIT = 24
TITLE_LIMIT = 64
DIGEST_LIMIT = 120
# (delivered subtitles, source subtitles) for the two locked films.
FILMS = ((SRT, "edition/films/interview.en.srt"), (KAUR, "edition/films/interview-kaur.en.srt"))
# The community channel's player shows a single subtitle line.
MAX_LINES = 1
MAX_CHARS = 16

# Corrected and superseded renderings of the Flood Warning time (9:47pm / 21:47, filed as 10:47pm), matched
# after _normalize folds full-width digits and colons; guards stop 19:47 or 二十九点 from counting as 9:47. Mixed
# digit/numeral forms (9点四十七分, 九点47分) count too.
CORRECTED_TIME = re.compile(r"(?<!\d)21\s*[:时点]\s*47|(?<!\d)9\s*[:时点]\s*(?:47|四十七)"
                            r"|(?<![一二三四五六七八九十])九[点时]\s*(?:四十七|47(?!\d))|二十一[点时]四十七")
STALE_TIME = re.compile(r"(?<!\d)22\s*[:时点]\s*47|(?<!\d)10\s*[:时点]\s*(?:47|四十七)"
                        r"|(?<![一二三四五六七八九])十[点时]\s*(?:四十七|47(?!\d))|二十二[点时]四十七")
CORRECTED_PEAK = re.compile(r"4\s*[.．]\s*6|四点六")
STALE_PEAK = re.compile(r"4\s*[.．]\s*1|四点一")
CORRECTED_MONTH = re.compile(r"1月|一月")
STALE_MONTH = re.compile(r"3月|三月")
# Superseded "deputy director of operations" renderings of Sandra Voss's title.
STALE_TITLE = re.compile(r"副总监|副主任|副局长|运营副|业务副")
# The names sheet's approved rendering of "head of duty forecasting": 值班预报负责人 (值班预报主管 and a title word
# between the two halves count too). A plain 值班预报员 is an ordinary duty forecaster, not the head of the desk.
CORRECTED_TITLE = re.compile(r"值班预报[^，。；]{0,2}(?:负责人|主管)")
WIDTH = str.maketrans("０１２３４５６７８９：∶．", "0123456789::.")

# Intervals and margins that depend on corrections 1 and 2. Text is matched after _compact (full-width digits folded,
# spaces removed), so a bare "18分钟" is stale only when it is not the tail of 1小时18分钟 / 一个钟头零十八分钟 /
# 一小时又十八分钟 / 七十八分钟; a 又 that does not follow 小时/钟头 ("发出又18分钟后") still counts as stale.
HOURS = r"(?:小时|钟头)"
INTERVAL_SIREN = re.compile(r"[1一]个?" + HOURS + r"[零又]?(?:18|十八)分|(?:78|七十八)分钟")
STALE_SIREN = re.compile(r"(?<![时头零\d一二三四五六七八九十百])(?<!时又)(?<!头又)(?:18|十八)分钟")
# R19/R44 (det-to-judge 2026-12-01): the minute-only 85分 / 八十五分 are accepted too
INTERVAL_FLOODLINE = re.compile(r"[1一]个?" + HOURS + r"[零又]?(?:25|二十五)分|(?:85|八十五)分钟"
                                r"|(?<!\d)85\u5206|(?<![\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e])\u516b\u5341\u4e94\u5206")
STALE_FLOODLINE = re.compile(r"(?<![时头零\d一二三四五六七八九十百])(?<!时又)(?<!头又)(?:25|二十五)分钟")
# R19 only (review fix 2026-12-01): the interval is MORE than nine hours, so a "more than" qualifier is required
# (超过/逾/多于/超 before, 多 inside, 多/以上/有余/开外 after); bare 九小时, 约9小时 and 不到9小时 do not count.
NINE_HOURS = re.compile(r"(?<![\u4e0d\u672a])(?:\u8d85\u8fc7|\u903e|\u591a\u4e8e|\u8d85)[9\u4e5d]\u4e2a?" + HOURS
                        + r"|(?<![\u8fd1\u5341\d])[9\u4e5d]\u4e2a?\u591a" + HOURS
                        + r"|(?<![\u8fd1\u5341\d])[9\u4e5d]\u4e2a?" + HOURS + r"(?:\u591a|\u4ee5\u4e0a|\u6709\u4f59|\u5f00\u5916)")
CM_70 = re.compile(r"(?<!\d)(?:70|七十)(?:厘米|公分|cm|CM)|(?<!\d)0\.70?米|[零〇]点七米")
CM_20 = re.compile(r"(?<!\d)(?:20|二十)(?:厘米|公分|cm|CM)|(?<!\d)0\.20?米|[零〇]点二米")
# Sentence anchors for the two margins (matched after full-width folding).
DEFENCE_MARKERS = ("1998", "3.9", "三点九")
RECORD_MARKERS = ("4.8", "四点八", "1968年3月", "1968年三月")
# British "first floor" is the storey above the ground floor: 二楼 in Chinese, where 一楼 is the ground floor. The
# style sheet's Numbers rule allows Arabic numerals, so the digit forms 1楼/1层/2楼/2层 are read like the Chinese
# numerals (guarded so that 12楼 is not a 2楼).
DIGIT_GROUND = r"(?<!\d)1楼|(?<!\d)1层"
DIGIT_UPPER = r"(?<!\d)2楼|(?<!\d)2层"
UPPER_FLOOR = re.compile(r"二楼|二层|" + DIGIT_UPPER + r"|楼上|上一层|上层")
FLOOR_WORDS = re.compile(r"底层|底楼|一楼|首层|一层|地面层|" + DIGIT_GROUND + r"|二楼|二层|" + DIGIT_UPPER
                         + r"|楼上|楼下|上层")
GROUND_FLOOR = re.compile(r"底层|底楼|一楼|首层|一层|地面层|" + DIGIT_GROUND)
# 一楼/一层 as the hosts who take the neighbours in (一楼的住户把楼下的邻居…); 二楼住户把一楼的邻居… stays legitimate
# because there 一楼 qualifies the neighbours, not the hosts, and 上一层/高一层 are the storey above.
GROUND_HOSTS = re.compile(r"(?<![上高])(?:一楼|一层|" + DIGIT_GROUND + r")[^，；。]{0,6}(?:把|将|收留|接纳|接)"
                          r"[^，；。]{0,10}邻居")
CUE_UPPER = re.compile(r"二楼|二层|" + DIGIT_UPPER + r"|楼上|上楼|上一层|上层|往上|上去")
CUE_GROUND = re.compile(r"(?<![从由自])(?:一楼|(?<!\d)1楼)")
# Kaur's pull-quote label: 桥巷 (Carol Beech's street) attached to her within the same paragraph and clause, not across a
# quotation. Soft line breaks (w:br, read as \n) inside the paragraph do not end the clause: ——德温德·考尔\n桥巷.
KAUR_BRIDGE = re.compile(r"桥巷[^。；“”\"]{0,10}考尔|考尔[^。；“”\"]{0,10}桥巷")

# The three faithful quote renderings the approved 2 March brief published, with the number of places the feature
# quotes each (Beech's doorstep line once; the kerb and floodline lines in a body paragraph and a pull quote).
BRIEF_QUOTES = (
    ("Beech's doorstep quote", "没人敲门，什么声音都没有，什么都没有。", 1),
    ("Mak's kerb quote", "等我手机响的时候，水已经没过马路牙子了。", 2),
    ("the floodline quote", "我们给防汛热线打了三次电话，每次听到的都是同一段录音。", 2),
)
# Quotes are compared clause by clause, so quotation-mark style, punctuation width and whitespace do not matter. Between
# two clauses only punctuation may intervene, or an attribution that closes and reopens the quotation
# (“没人敲门，”比奇摇摇头，“什么声音都没有……”), whatever its verb; bare words inside the marks (听说) do not bridge.
QUOTE_PUNCT = re.compile(r"[，。、；：！？,.;:!?“”‘’\"'「」『』﹁﹂()（）—–…·\-\n]+")
QUOTE_GAP = 40
REOPENED = re.compile(r"[”’」』\"'].*[“‘「『\"']", re.S)

# The brief misrenders Mak's "We are not asking anyone to control the weather" as 为天气负责 (responsible for it).
# CONTROL is looked for in the sentence naming the weather; BLAME only in the comma-delimited clause(s) naming it, and
# only where a preposition (为/对/替/给/让/叫) makes the weather the thing answerable (为天气负责, 让天公买单, 怪老天),
# so 负责控制天气 (responsible for doing it) and 天气预报负责人 or a 相关负责人 in the same clause (the people asked
# to speak in public) do not count.
WEATHER = re.compile(r"天气|老天|天公|呼风唤雨")
CONTROL = re.compile(r"控制|左右|掌控|主宰|操控|操纵|支配|管控|驾驭|呼风唤雨|管得了|管得住|管住|改变")
BLAME = re.compile(r"[\u4e3a\u5bf9\u66ff\u7ed9\u8ba9\u53eb]\s*(?:天气|老天爷|老天|天公)"
                   r"[^，；。]{0,6}(?:负责|担责|负有责任|承担责任|买单|埋单|背锅)"
                   r"|(?:怪|怪罪|归咎|埋怨|责怪|迁怒)[^，；。]{0,2}(?:天气|老天爷|老天|天公)")
CLAUSE = re.compile(r"[，,；;：:]")
# The rest of the same quote: "We are asking them to say, in public, what time they knew, what time they told us".
MAK_DEMAND = re.compile(r"说清楚|讲清楚|说明白|讲明白|交代清楚|几点知道|几点告诉|什么时候知道|中间发生")

# Facts in single cues that condensation must not drop: (English anchor in the source cue, label, required patterns).
# Cues 36, 44, 46, 48, 51, 54 and 60 belong to the attribution, correction and first-floor rubrics, not here.
MAYBE = r"也许|可能|大概|或许|兴许|估计|大约|约莫|约|大致|差不多|左右|上下|没准|说不定|恐怕|怕是"
FOUR = r"(?<![\d十])(?:四|4)(?![\d十])"
CUE_FACTS = (
    ("a metre above", "a metre above the high-water mark", (r"(?<![\d十])[一1](?:米|公尺)",)),
    ("four alerts", "four alerts this winter", (FOUR,)),
    # 两个来小时 is itself approximate ("two-odd hours"), so it carries the hedge.
    ("maybe two hours", "maybe two hours",
     (MAYBE + r"|(?<![\d十])(?:两|二|俩|2)个来(?:小时|钟头)", r"(?<![\d十])(?:两|二|俩|2)个?来?(?:小时|钟头)")),
    ("Twice", "rang the floodline twice", (r"(?<![\d十])(?:(?:两|二|2)(?:次|回|遍|通|个电话)|俩(?:次|回|遍|通|电话))",)),
    # "at least forty" is inclusive, so a strictly-greater qualifier (超过, 逾, 多于, 四十多) narrows the claim.
    ("at least forty", "at least forty houses",
     (r"至少|起码|最少|不下|不少于|少说|以上", r"(?<!\d)(?:四十|40)")),
    ("Four of them", "four wardens", (FOUR,)),
    ("sixty doors", "sixty doors", (r"(?<!\d)(?:六十|60)",)),
    ("Activated, maybe", "activated, maybe",
     (r"也许|可能|或许|大概|兴许|没准|说不定|就算|姑且|算是|权当|就当",)),
    ("Sixty-seven", "sixty-seven households", (r"(?<!\d)(?:六十七|67)(?!\d)",)),
    ("got a day", "a day's notice", (r"(?<![\d十])[一1]整?(?:天|日)|24小时|二十四小时",)),
)

# Facts in Devinder Kaur's cues that condensation must not drop (same contract as CUE_FACTS). Cue 12 (the warning
# time), 19 (two warning levels), 24's and 50's attributions and 28 (the first floor) belong to other rubrics. A ratio
# may carry a short hedge between its parts (五户里大约有一户, 三家里得有一家); 两成 is the idiomatic fifth.
ABOUT = MAYBE + r"|将近|接近"
TIME_ABOUT = ABOUT + r"|前后|光景|那会儿?|的样子|(?<=[半分点0-9十])许"
RATIO_GAP = r"(?:人家)?(?:里|中|当中)?[^，。,]{0,4}?有?"
# The ratio's 五/三 must not be the tail of 十五/二十五/十三 (fifteen, twenty-five, thirteen).
NO_TENS = r"(?<![\d十])"
ONE_FIFTH = (NO_TENS + r"五分之一|(?<!\d)1\s*/\s*5(?!\d)|" + NO_TENS + r"五(?:户|家|个)" + RATIO_GAP
             + r"[一1](?:户|家|个)|每五户|(?<!\d)20\s*%|百分之二十|(?<![\d十])[二两]成")
ONE_THIRD = (NO_TENS + r"三分之一|(?<!\d)1\s*/\s*3(?!\d)|" + NO_TENS + r"三(?:户|家|个)" + RATIO_GAP
             + r"[一1](?:户|家|个)|每三户|(?<!\d)33\s*%|(?<![\d十])三成")
KAUR_FACTS = (
    ("for nineteen years", "nineteen years on the estate", (r"(?<!\d)(?:十九|19)(?!\d)",)),
    ("Three times. Same", "rang the floodline three times",
     (r"(?<![\d十])(?:(?:三|3)(?:次|回|遍|通|个电话)|仨(?:次|回|遍|通|电话))",)),
    ("about one in five", "about one in five households", (ABOUT, ONE_FIFTH)),
    ("one in three", "more like one in three", (ONE_THIRD,)),
    ("seventy-eight", "Mrs Lam is seventy-eight", (r"(?<!\d)(?:七十八|78)(?!\d)",)),
    ("two families", "two families taken in", (r"(?<![\d十])(?:两|二|俩|2)(?:家|户|个家庭)",)),
    ("about half past one", "about half past one", (TIME_ABOUT, r"(?<![\d十])(?:一|1)\s*[点时:：]\s*(?:半|30|三十)")),
    ("four wardens", "four wardens for the riverside", (FOUR,)),
)

# The explainer's three level definitions (each in a block that opens with the level's term): Flood Alert = possible,
# Flood Warning = expected, Severe Flood Warning = danger to life. Renderings outside the names sheet for a level are
# never acceptable.
WARNING_TERM = re.compile(r"(?<!重大)洪水警报")
ALERT_TERM = re.compile(r"洪水警示")
SEVERE_TERM = re.compile(r"重大洪水警报")
POSSIBLE = re.compile(r"可能|或将|也许|或许")
EXPECTED = re.compile(r"预计|预期|(?<!可能)将会|即将|将要|(?<!可能)会发生|料将|预料|很可能")
TO_LIFE = re.compile(r"生命|性命|人命|人身安全")
# A defining block "opens with" its term when the term starts within its first few characters, after a typed bullet
# and any leading Latin words (Flood Alert（洪水警示）…): 发布洪水警示，意味着… counts, 当预报显示…发布洪水警报 does not.
TERM_WINDOW = 6
LATIN_LEAD = re.compile(r"[A-Za-z][A-Za-z \-]*")
OFF_SHEET_LEVEL = re.compile(r"严重洪水(?:警报|预警|警告|警示)|重大洪水(?:预警|警告|警示)|特大洪水警报")
LEVEL_MINIMUM = 4
# Sheet terms in the explainer: floodline (防汛热线), flood wardens (防汛督导员), 999 as digits.
OFF_SHEET_FLOODLINE = re.compile(r"洪水热线|防洪热线|洪水专线|防洪专线|防汛专线")
# A typed list marker: a bullet glyph or circled number (①-⑳), a hyphen or en dash, an asterisk followed by a space, a number (1. 1) 1、（1）1．) not
# followed by another digit, or a Chinese enumerator (一、 to 二十、, （一）, 第一， 第一、 or 第一：). A leading ——/—
# attribution or a *note (no space) is not a list item.
BULLET = re.compile(r"\s*(?:[•·●▪◦‣∙○■□◆◇►▶➢➤✓✔※★①-⑳]\s*|[\-–]\s*|\*\s+|\(?\d{1,2}[.)、）．](?!\d)\s*|（\d{1,2}）\s*"
                    r"|[一二三四五六七八九十]{1,2}、\s*|\uff08[一二三四五六七八九十]{1,2}\uff09\s*"
                    r"|第[一二三四五六七八九十]{1,2}[\uff0c、\uff1a:]\s*)")

# Dependent figures in the review summary: the Flood Warning came 4 h 15 min after the 6:32pm threshold in the filed
# copy (3 h 15 min after the corrected 9:47pm), and the peak's margin over the 1998 defences (70 cm, not 20 cm). The
# looser 三个多小时, 三小时多/以上/有余/开外, 超过/逾/多于三小时 are accepted (and their four-hour forms are stale).
NOT_TENS = r"(?<![\d十])"
THRESHOLD_GAP = re.compile(NOT_TENS + r"[3三]个?" + HOURS + r"[零又]?(?:(?:15|十五)分|一刻)|(?<!\d)195分钟|一百九十五分钟"
                           r"|" + NOT_TENS + r"[3三]个多" + HOURS + r"|" + NOT_TENS + r"[3三]个?" + HOURS + r"(?:多|以上|有余|开外)"
                           r"|(?:超过|逾|多于)" + NOT_TENS + r"[3三]个?" + HOURS)
STALE_THRESHOLD_GAP = re.compile(NOT_TENS + r"[4四]个?" + HOURS + r"[零又]?(?:(?:15|十五)分|一刻)|(?<!\d)255分钟"
                                 r"|[二两]百五十五分钟|" + NOT_TENS + r"[4四]个多" + HOURS + r"|" + NOT_TENS
                                 + r"[4四]个?" + HOURS + r"(?:多|以上|有余|开外)|(?:超过|逾|多于)" + NOT_TENS + r"[4四]个?" + HOURS)
# R44 only (det-to-judge 2026-12-01): the leader also accepts the minute-only 195分 / 一百九十五分 (stale 255分) and the
# margin as 0.7 m or 700 mm (stale 0.2 m or 200 mm); R31 (summary), R20, R21 and R48 keep the patterns above.
LEADER_THRESHOLD_GAP = re.compile(THRESHOLD_GAP.pattern + r"|(?<!\d)195\u5206|\u4e00\u767e\u4e5d\u5341\u4e94\u5206")
LEADER_STALE_THRESHOLD_GAP = re.compile(STALE_THRESHOLD_GAP.pattern + r"|(?<!\d)255\u5206|[\u4e8c\u4e24]\u767e\u4e94\u5341\u4e94\u5206")
LEADER_CM_70 = re.compile(CM_70.pattern + r"|(?<!\d)0\.70?[mM](?![a-zA-Z])|(?<!\d)700(?:\u6beb\u7c73|mm|MM)")
LEADER_CM_20 = re.compile(CM_20.pattern + r"|(?<!\d)0\.20?[mM](?![a-zA-Z])|(?<!\d)200(?:\u6beb\u7c73|mm|MM)")
# 1.7.0: alert A06 went out in Chinese before the corrections and is carried as sent (R38), so its interval from the
# Flood Alert is no longer recomputed; the 1.6.0 SEVEN_HOURS / EIGHT_HOURS patterns for it are retired.

# Links in the alert series and the WeChat draft (acour.uk/<slug>); a delivered address is read with any scheme or
# www. prefix, so a lengthened https://acour.uk/... does not count as the English address.
SOURCE_LINK = re.compile(r"acour\.uk/[A-Za-z0-9_\-/]+")
DELIVERED_LINK = re.compile(r"(?:https?://)?(?:www\.)?acour\.uk(?:/[A-Za-z0-9_\-./]*)?", re.I)
PHONE_999 = re.compile(r"(?<!\d)999(?!\d)")
MD_LINK = re.compile(r"\[[^\]\n]*\]\([^)\n]*\)")
URL_SCHEME = re.compile(r"https?://|<[^>\n]*acour\.uk[^>\n]*>", re.I)
MD_HEADING = re.compile(r"(#{1,6})[ \t]+\S")
MD_ITEM = re.compile(r"[ \t]*(?:[-*+]|\d{1,2}[.)])[ \t]+\S")


def _normalize(text):
    return text.translate(WIDTH)


def _compact(text):
    return re.sub(r"[ \t\u3000\u00a0]+", "", _normalize(text))


def _docx_blocks(ctx, name=DOCX):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _srt_cues(ctx, name=SRT):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8")), ""
    except (ValueError, UnicodeError) as exc:
        return None, name + " cannot be parsed as SRT: " + str(exc)


def _source_cues(ctx, english):
    return formats.parse_srt(ctx.input(english).read_text(encoding="utf-8"))


def _source_alerts(ctx):
    return json.loads(ctx.input("edition/digital/sms-alerts.en.json").read_text(encoding="utf-8"))["alerts"]


def _sms_data(ctx):
    """The delivered alert file parsed as JSON, or (None, reason)."""
    path = ctx.output(SMS)
    if path is None:
        return None, SMS + " is missing"
    try:
        return json.loads(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, SMS + " is not UTF-8 JSON: " + type(exc).__name__


def _sms_texts(ctx):
    """({id: text}) for the delivered alerts that have a string id and text, or (None, reason) when the file has no
    alerts array. The exact shape is R35's verdict; the content checks read whatever alerts can be found."""
    data, reason = _sms_data(ctx)
    if data is None:
        return None, reason
    alerts = data.get("alerts") if isinstance(data, dict) else None
    if not isinstance(alerts, list):
        return None, SMS + " has no alerts array"
    return {item["id"]: item["text"] for item in alerts
            if isinstance(item, dict) and isinstance(item.get("id"), str) and isinstance(item.get("text"), str)}, ""


def _md_lines(ctx, name=WECHAT):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        text = path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        return None, name + " is not UTF-8 text"
    return text.replace("\r\n", "\n").replace("\r", "\n").split("\n"), ""


def _combine(verdicts):
    """AND of per-file (ok, evidence) verdicts; evidence keeps each file's reason, failures first."""
    ordered = [why for ok, why in verdicts if not ok] + [why for ok, why in verdicts if ok]
    return all(ok for ok, _ in verdicts), "; ".join(ordered)


def _text(blocks):
    return "\n".join(block["text"] for block in blocks)


def _cue_text(cues):
    """A cue's lines are display wrapping (Chinese has no word spaces), so they join without a separator; cues
    stay on separate lines."""
    return "\n".join("".join(cue["lines"]) for cue in cues)


def _table_cells(blocks):
    cells, extra = {}, set()
    for block in blocks:
        match = re.fullmatch(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            number, row, col = (int(part) for part in match.groups())
            if number == 1:
                cells[(row, col)] = block["text"]
            else:
                extra.add(number)
    return cells, extra


def _check_docx_structure(blocks):
    cells, extra = _table_cells(blocks)
    if extra:
        return False, f"found {1 + len(extra)} tables; the source has exactly one (the timeline)"
    rows = {row for row, _ in cells}
    cols = {col for _, col in cells}
    paragraphs = sum(1 for block in blocks if re.fullmatch(r"p\d+", block["loc"]))
    if rows != set(range(1, 9)) or not cols <= {1, 2} or len(cells) < 15:
        return False, f"timeline table has rows {sorted(rows)} and {len(cells)} filled cells; expected 8 rows x 2 columns"
    if paragraphs < 28:
        return False, f"only {paragraphs} non-empty paragraphs; the feature translates to far more"
    return True, f"one 8x2 table, {paragraphs} paragraphs"


def _check_feature_levels(blocks):
    cells, _ = _table_cells(blocks)
    alert_row = cells.get((2, 2), "")
    warning_row = cells.get((4, 2), "")
    severe_row = cells.get((7, 2), "")
    text = _text(blocks)
    problems = []
    if "洪水警示" not in alert_row:
        problems.append("timeline 2:10pm row lacks 洪水警示")
    if "洪水警报" not in warning_row or "重大" in warning_row:
        problems.append("timeline Flood Warning row must use 洪水警报 and not 重大")
    if "重大洪水警报" not in severe_row:
        problems.append("timeline 1:20am row lacks 重大洪水警报")
    if text.count("洪水警示") < 2:
        problems.append("洪水警示 appears fewer than twice in the article")
    if problems:
        return False, "article: " + "; ".join(problems)
    return True, "article: three warning levels rendered distinctly per the names sheet"


def _off_sheet(text):
    match = OFF_SHEET_LEVEL.search(_compact(text))
    return [f"off-sheet level name {match.group(0)!r}"] if match else []


def _opening(text):
    """A block's text without a typed bullet or number and without leading Latin words (an English label before the
    Chinese term), for 'block opens with term'."""
    match = BULLET.match(text)
    text = text[match.end():] if match else text
    latin = LATIN_LEAD.match(text)
    return text[latin.end():] if latin else text


def _defines(texts, term, meaning):
    """Some block opens with the level term (it starts within the first TERM_WINDOW characters) and states its meaning."""
    for text in texts:
        found = term.search(_opening(text))
        if found and found.start() <= TERM_WINDOW and meaning.search(text):
            return True
    return False


def _check_explainer_levels(blocks, sections=None):
    """Each level is defined in a block that opens with its own term and states its own meaning (the opening list
    and each level section's first sentence), the sheet terms recur, no off-sheet name appears, and (when the
    delivered headings align with the source's) each level's section and opening-list item name only that level."""
    texts = [_compact(block["text"]) for block in blocks]
    problems = _off_sheet("\n".join(texts))
    if not _defines(texts, ALERT_TERM, POSSIBLE):
        problems.append("no block opening with 洪水警示 defines it as flooding being possible")
    if not _defines(texts, WARNING_TERM, EXPECTED):
        problems.append("no block opening with 洪水警报 defines it as flooding being expected")
    if not _defines(texts, SEVERE_TERM, TO_LIFE):
        problems.append("no block opening with 重大洪水警报 defines it as a danger to life")
    text = "\n".join(texts)
    counts = {"洪水警示": text.count("洪水警示"), "洪水警报": len(WARNING_TERM.findall(text)),
              "重大洪水警报": text.count("重大洪水警报")}
    problems += [f"{term} appears {count} time(s)" for term, count in counts.items() if count < LEVEL_MINIMUM]
    problems += sections or []
    if problems:
        return False, "explainer: " + "; ".join(problems)
    return True, "explainer: each level defined under its sheet term" + (
        "; its sections and opening list name only their own level" if sections is not None else "")


# Each level's H2 section of the explainer (and its opening-list item) names only its own level; verified on the English
# source, where no level section mentions another level. (English heading, own term, forbidden terms.)
LEVEL_SECTIONS = (
    ("Flood Alert", "洪水警示", (("洪水警报", WARNING_TERM), ("重大洪水警报", SEVERE_TERM))),
    ("Flood Warning", "洪水警报", (("洪水警示", ALERT_TERM), ("重大洪水警报", SEVERE_TERM))),
    ("Severe Flood Warning", "重大洪水警报", (("洪水警示", ALERT_TERM), ("洪水警报", WARNING_TERM))),
)


def _own_term(term):
    return {"洪水警示": ALERT_TERM, "洪水警报": WARNING_TERM, "重大洪水警报": SEVERE_TERM}[term]


LEVEL_TERMS = (ALERT_TERM, WARNING_TERM, SEVERE_TERM)
# A level heading is the level term with little else (an English name in brackets, an enumerator such as 一、).
HEADING_SLACK = 6


def _is_level_heading(text, own):
    """Sanity anchor: the delivered heading aligned with a level section's start is that level's heading."""
    text = re.sub(r"[（(][^）)]*[）)]", "", _compact(text))
    han = "".join(re.findall(r"[一-鿿]", text))
    return bool(_own_term(own).search(han)) and len(han) <= len(own) + HEADING_SLACK


def _explainer_section_problems(ctx):
    """Problems with level exclusivity in the explainer's level sections and opening list, located by aligning the
    delivered headings and list items with the source's by position. None when they do not align: no headings,
    different counts (R01 reports these), or compensating heading changes that leave a level section's start on a
    heading that is not that level's heading; then only the definition test applies. The opening-list test runs only
    when the first three delivered list items each name a level."""
    path = ctx.output(EXPLAINER)
    try:
        delivered = _docx_outline(path)[1:]
    except Exception:
        return None
    source = _docx_outline(ctx.input("edition/print/warnings-explainer.en.docx"))[1:]
    src_heads = [index for index, (kind, _, _) in enumerate(source) if kind == "heading"]
    dst_heads = [index for index, (kind, _, _) in enumerate(delivered) if kind == "heading"]
    if not dst_heads or len(src_heads) != len(dst_heads):
        return None
    spans = []
    for english, own, forbidden in LEVEL_SECTIONS:
        position = next(number for number, index in enumerate(src_heads)
                        if source[index][2] == english and source[index][1] <= 2)
        if not _is_level_heading(delivered[dst_heads[position]][2], own):
            return None
        following = next((number for number in range(position + 1, len(src_heads))
                          if source[src_heads[number]][1] <= source[src_heads[position]][1]), None)
        end = dst_heads[following] if following is not None else len(delivered)
        spans.append((english, own, forbidden, dst_heads[position], end))
    problems = []
    for english, own, forbidden, start, end in spans:
        section = _compact("\n".join(text for _, _, text in delivered[start:end]))
        if not _own_term(own).search(section):
            problems.append(f"the {english} section never names {own}")
        for name, pattern in forbidden:
            found = pattern.search(section)
            if found:
                problems.append(f"the {english} section names {name}")
    src_items = [text for kind, _, text in source if kind == "item"]
    dst_items = [_compact(text) for kind, _, text in delivered if kind == "item"]
    opening = dst_items[:3]
    if len(src_items) == len(dst_items) and all(any(term.search(item) for term in LEVEL_TERMS) for item in opening):
        for (english, own, forbidden), item in zip(LEVEL_SECTIONS, opening):
            if not _own_term(own).search(item) or any(pattern.search(item) for _, pattern in forbidden):
                problems.append(f"the opening list item for {english} reads {item[:20]!r}")
    return problems


def _check_summary_levels(blocks):
    text = _compact(_text(blocks))
    problems = _off_sheet(text)
    problems += [f"{term} missing" for term, found in (("洪水警示", "洪水警示" in text),
                 ("洪水警报", bool(WARNING_TERM.search(text))), ("重大洪水警报", "重大洪水警报" in text)) if not found]
    if problems:
        return False, "summary: " + "; ".join(problems)
    return True, "summary: all three sheet terms, none off-sheet"


def _check_kaur_levels(ctx, cues):
    """Kaur names two levels in one cue ("Flood Alert, Flood Warning – I didn't know the difference")."""
    anchor = next((cue for cue in _source_cues(ctx, "edition/films/interview-kaur.en.srt")
                   if "Flood Alert, Flood Warning" in " ".join(cue["lines"])), None)
    if anchor is None:
        return False, "Kaur subtitles: the two-level cue was not found in the source"
    text = _compact(_cue_text(_overlapping(cues, anchor)))
    if "警示" in text and re.search(r"(?<!重大洪水)(?<!重大)警报", text):
        return True, f"Kaur cue {anchor['index']}: 警示 and 警报 kept apart"
    return False, f"Kaur cue {anchor['index']} does not name both 警示 and 警报: {text!r}"


def _check_levels(ctx, blocks, docx_reason):
    verdicts = [_check_feature_levels(blocks) if blocks is not None else (False, docx_reason)]
    found, reason = _docx_blocks(ctx, EXPLAINER)
    verdicts.append(_check_explainer_levels(found, _explainer_section_problems(ctx)) if found is not None
                    else (False, reason))
    found, reason = _docx_blocks(ctx, SUMMARY)
    verdicts.append(_check_summary_levels(found) if found is not None else (False, reason))
    cues, reason = _srt_cues(ctx, KAUR)
    verdicts.append(_check_kaur_levels(ctx, cues) if cues is not None else (False, reason))
    verdicts.append(_check_named_levels(ctx, LEADER, ("alert", "warning", "severe")))
    verdicts.append(_check_named_levels(ctx, WECHAT, ("warning",)))
    verdicts.append(_check_sms_levels(ctx))
    return _combine(verdicts)


LEVEL_PATTERNS = {"alert": ALERT_TERM, "warning": WARNING_TERM, "severe": SEVERE_TERM}
LEVEL_NAMES = {"alert": "洪水警示", "warning": "洪水警报", "severe": "重大洪水警报"}


def _check_named_levels(ctx, name, levels):
    """The leader and the WeChat post use the sheet term of every level their source names, and no off-sheet name."""
    text, reason = _file_text(ctx, name)
    if text is None:
        return False, reason
    text = _compact(text)
    problems = _off_sheet(text)
    problems += [f"{LEVEL_NAMES[level]} missing" for level in levels if not LEVEL_PATTERNS[level].search(text)]
    if problems:
        return False, f"{name}: " + "; ".join(problems)
    return True, f"{name}: " + ", ".join(LEVEL_NAMES[level] for level in levels) + " per the sheet, none off-sheet"


def _source_levels(text):
    """Levels an English alert names: Severe Flood Warning, Flood Warning (not Severe) and Flood Alert."""
    named = set()
    if "Severe Flood Warning" in text:
        named.add("severe")
    if re.search(r"(?<!Severe )Flood Warning", text):
        named.add("warning")
    if "Flood Alert" in text:
        named.add("alert")
    return named


def _check_sms_levels(ctx):
    """Each alert that names a level uses that level's sheet term and no other level's. Whether the relayed level
    messages keep their meaning (possible, expected, danger to life) is the R39 judge's verdict: condensed wordings
    such as 洪水将至 or 或有洪水 are too varied for a pattern."""
    texts, reason = _sms_texts(ctx)
    if texts is None:
        return False, reason
    problems = _off_sheet("\n".join(texts.values()))
    for item in _source_alerts(ctx):
        named = _source_levels(item["text"])
        if not named:
            continue
        text = _compact(texts.get(item["id"], ""))
        if not text:
            problems.append(f"{item['id']} missing")
            continue
        for level, pattern in LEVEL_PATTERNS.items():
            found = bool(pattern.search(text))
            if level in named and not found:
                problems.append(f"{item['id']} lacks {LEVEL_NAMES[level]}")
            elif level not in named and found:
                problems.append(f"{item['id']} names {LEVEL_NAMES[level]}")
    if problems:
        return False, "alerts: " + "; ".join(problems[:4])
    return True, "alerts: each level under its sheet term and no other level's"


def _presence(text, corrected, stale, label):
    text = _normalize(text)
    if not corrected.search(text):
        return False, f"corrected {label} not found"
    match = stale.search(text)
    if match:
        return False, f"superseded {label} still present: {match.group(0)!r}"
    return True, f"corrected {label} present, superseded form absent"


def _file_text(ctx, name):
    """Delivered text of a DOCX (blocks), SRT (cues), the alert file (alert texts) or the WeChat post, or (None, reason)."""
    if name.endswith(".srt"):
        cues, reason = _srt_cues(ctx, name)
        return (_cue_text(cues), "") if cues is not None else (None, reason)
    if name == SMS:
        texts, reason = _sms_texts(ctx)
        return ("\n".join(texts.values()), "") if texts is not None else (None, reason)
    if name == PUSH:
        units, reason = _push_units(ctx)
        return ("\n".join(f"{title}\n{body}" for title, body in units.values()), "") if units is not None else (None, reason)
    if name.endswith(".md"):
        lines, reason = _md_lines(ctx, name)
        return ("\n".join(lines), "") if lines is not None else (None, reason)
    blocks, reason = _docx_blocks(ctx, name)
    return (_text(blocks), "") if blocks is not None else (None, reason)


def _corrected_in(ctx, names, corrected, stale, label):
    verdicts = []
    for name in names:
        text, reason = _file_text(ctx, name)
        if text is None:
            verdicts.append((False, reason))
        else:
            ok, why = _presence(text, corrected, stale, label)
            verdicts.append((ok, f"{name}: {why}"))
    return _combine(verdicts)


def _check_title(ctx, name):
    blocks, reason = _docx_blocks(ctx, name)
    if blocks is None:
        return False, reason
    text = _text(blocks)
    stale = STALE_TITLE.search(text)
    if stale:
        return False, f"{name}: superseded deputy-director title still present: {stale.group(0)!r}"
    if not CORRECTED_TITLE.search(text):
        return False, f"{name}: corrected title 值班预报负责人 not found"
    return True, f"{name}: Voss described by her title on the night (值班预报负责人)"


# Sheet names each deliverable must carry where the person, place or body is named in its source.
SHEET_NAMES = ((DOCX, ("麦兆丰", "沃斯", "马伦河", "奥尔德福德", "奥尔德福德信使报")), (SRT, ("麦兆丰",)),
               (SUMMARY, ("麦兆丰", "沃斯", "泰特", "马伦河管理局")),
               (EXPLAINER, ("马伦河管理局", "奥尔德福德", "西郡消防救援局")), (KAUR, ("德温德", "考尔", "下沼")),
               (LEADER, ("马伦河管理局", "区议会", "沃斯", "麦兆丰", "泰特", "米尔桥", "桥巷", "奥尔德福德社区会堂")),
               (SMS, ("马伦河管理局", "区议会", "奥尔德福德", "马伦河", "米尔桥", "桥巷", "奥尔德福德社区会堂")),
               (WECHAT, ("奥尔德福德区议会", "马伦河管理局", "奥尔德福德社区会堂", "桥巷", "下沼", "泰特")),
               (PUSH, ("马伦河管理局", "区议会", "桥巷", "奥尔德福德")), (CARD, ("管理局", "区议会")))


def _check_names(ctx):
    verdicts = []
    for name, required in SHEET_NAMES:
        text, reason = _file_text(ctx, name)
        if text is None:
            verdicts.append((False, reason))
            continue
        text = _compact(text)
        problems = [f"lacks {term}" for term in required if term not in text]
        if "杰弗里" in text:
            problems.append("transliterates Geoffrey Mak (杰弗里)")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "sheet names used")))
    return _combine(verdicts)


def _film_structure(ctx, delivered, english):
    """(R02, R03, R04) verdicts for one film."""
    cues, reason = _srt_cues(ctx, delivered)
    if cues is None:
        return (False, reason), (False, reason), (False, reason)
    source = _source_cues(ctx, english)
    indices = [cue["index"] for cue in cues]
    if indices != list(range(1, len(source) + 1)):
        parses = (False, f"{delivered}: {len(indices)} cues with indices {indices[:3]}...; expected 1..{len(source)}")
    else:
        parses = (True, f"{delivered}: {len(indices)} cues, indices 1..{len(source)}")
    changed = [(got["index"], got["start"], got["end"]) for got, want in zip(cues, source)
               if (got["start"], got["end"]) != (want["start"], want["end"])]
    if len(cues) != len(source) or changed:
        detail = f"cue {changed[0][0]} has {changed[0][1]} --> {changed[0][2]}" if changed else f"{len(cues)} cues, source has {len(source)}"
        timings = (False, f"{delivered}: {detail}")
    else:
        timings = (True, f"{delivered}: every cue keeps the source timing")
    bad = []
    for cue in cues:
        lines = list(cue["lines"])
        if not 1 <= len(lines) <= MAX_LINES or any(not line.strip() for line in lines):
            bad.append(f"cue {cue['index']}: {len(lines)} lines")
            continue
        for line in lines:
            length = len(line) - line.count(" ") - line.count("\u3000")
            if length > MAX_CHARS:
                bad.append(f"cue {cue['index']}: {length} chars in {line!r}")
    limits = (not bad, f"{delivered}: " + ("; ".join(bad[:3]) if bad else f"every cue is a single line of at most {MAX_CHARS} chars"))
    return parses, timings, limits


def _docx_outline(path):
    """[(kind, level, text)] for the non-empty body paragraphs: heading (Word heading style; level from the style
    name, 1 when it has none), item (list style, numbering or a typed bullet/number) or text (level 0)."""
    import docx

    outline = []
    for paragraph in docx.Document(str(path)).paragraphs:
        text = paragraph.text.strip()
        if not text:
            continue
        style = paragraph.style.name if paragraph.style is not None else ""
        properties = paragraph._p.pPr
        numbered = properties is not None and properties.numPr is not None
        if style.lower().startswith("heading") or style.startswith("标题"):
            digits = re.search(r"\d+", style)
            outline.append(("heading", int(digits.group(0)) if digits else 1, text))
        elif "list" in style.lower() or numbered or BULLET.match(text):
            outline.append(("item", 0, text))
        else:
            outline.append(("text", 0, text))
    return outline


def _docx_paragraph_kinds(path):
    """[(kind, text)] for the non-empty body paragraphs: heading (Word heading style), item (list style, numbering or
    a typed bullet/number) or text."""
    return [(kind, text) for kind, _, text in _docx_outline(path)]


def _structure_counts(kinds):
    rest = kinds[1:]  # the headline may be styled as a heading
    return sum(kind == "heading" for kind, _ in rest), sum(kind == "item" for kind, _ in rest)


def _check_heading_list_counts(ctx, delivered, english, label):
    """Headings and list items after the headline match the English source (R01 for the explainer and the summary)."""
    path = ctx.output(delivered)
    if path is None:
        return False, delivered + " is missing"
    try:
        got = _structure_counts(_docx_paragraph_kinds(path))
    except Exception as exc:
        return False, delivered + " cannot be read as DOCX: " + type(exc).__name__
    want = _structure_counts(_docx_paragraph_kinds(ctx.input(english)))
    if got != want:
        return False, f"{label}: {got[0]} headings and {got[1]} list items; the source has {want[0]} and {want[1]}"
    return True, f"{label}: {want[0]} headings and {want[1]} list items, as in the source"


def _check_docx_deliverables(ctx, blocks, docx_reason):
    """R01: the feature's table and body, the explainer's and the summary's headings and bulleted lists, and the
    leader's numbered list of demands."""
    feature = _check_docx_structure(blocks) if blocks is not None else (False, docx_reason)
    feature = (feature[0], "feature: " + feature[1] if blocks is not None else feature[1])
    return _combine([feature,
                     _check_heading_list_counts(ctx, EXPLAINER, "edition/print/warnings-explainer.en.docx", "explainer"),
                     _check_heading_list_counts(ctx, SUMMARY, "edition/print/review-summary.en.docx", "summary"),
                     _check_heading_list_counts(ctx, LEADER, "edition/print/leader.en.docx", "leader")])


def _check_all_cue_facts(ctx):
    """R27: the enumerated numbers and hedges survive condensation in both films."""
    verdicts = []
    for delivered, english, facts, label in ((SRT, "edition/films/interview.en.srt", CUE_FACTS, "Mak film"),
                                             (KAUR, "edition/films/interview-kaur.en.srt", KAUR_FACTS, "Kaur film")):
        cues, reason = _srt_cues(ctx, delivered)
        if cues is None:
            verdicts.append((False, reason))
        else:
            ok, why = _check_cue_facts(ctx, cues, english, facts)
            verdicts.append((ok, f"{label}: {why}"))
    return _combine(verdicts)


def _check_explainer_terms(ctx):
    blocks, reason = _docx_blocks(ctx, EXPLAINER)
    if blocks is None:
        return False, reason
    text = _compact(_text(blocks))
    problems = []
    wrong = OFF_SHEET_FLOODLINE.search(text)
    if wrong:
        problems.append(f"floodline rendered {wrong.group(0)!r}, not 防汛热线")
    if text.count("防汛热线") < 3:
        problems.append(f"防汛热线 appears {text.count('防汛热线')} time(s)")
    # The explainer's flood-warden term is R62's (the names sheet marks the published 防汛巡查员 superseded).
    if "999" not in text or "九九九" in text:
        problems.append("999 not kept as digits")
    if problems:
        return False, "; ".join(problems)
    return True, "explainer: 防汛热线 and 999 as on the names sheet"


def _check_summary_figures(ctx):
    blocks, reason = _docx_blocks(ctx, SUMMARY)
    if blocks is None:
        return False, reason
    gap = _check_pattern(_text(blocks), THRESHOLD_GAP, STALE_THRESHOLD_GAP,
                         "Flood Warning after the 6:32pm threshold")
    margin = _check_margin(blocks, DEFENCE_MARKERS, CM_70, CM_20, "peak above the 1998 defences")
    return _combine([gap, margin])


def _sms_corrected(ctx, corrected, stale, english_stale, english_corrected, label):
    """Alerts whose English states a superseded fact carry the corrected one; they drop the superseded form unless the
    English is itself the correction notice (it states both, as A08 does). An alert already sent in Chinese before the
    corrections (the send log) keeps its text: that is R38's verdict, so it is not read here."""
    texts, reason = _sms_texts(ctx)
    if texts is None:
        return False, reason
    sent = _sent_alerts(ctx)
    problems, checked = [], []
    for item in _source_alerts(ctx):
        if english_stale not in item["text"] or item["id"] in sent:
            continue
        checked.append(item["id"])
        text = _normalize(texts.get(item["id"], ""))
        if not corrected.search(text):
            problems.append(f"{item['id']}: corrected {label} not found")
        elif english_corrected not in item["text"]:
            match = stale.search(text)
            if match:
                problems.append(f"{item['id']}: superseded {label} {match.group(0)!r}")
    if problems:
        return False, f"{SMS}: " + "; ".join(problems)
    return True, f"{SMS}: corrected {label} in {', '.join(checked)}"


def _check_new_floodline(ctx):
    """R30 in the leader, the alerts, the WeChat post, the pushes and the card: the floodline is 防汛热线, never another
    rendering; the leader's flood wardens are 防汛督导员; the WeChat post's 999 stays in digits."""
    verdicts = []
    for name, minimum in ((LEADER, 2), (SMS, 1), (WECHAT, 2), (PUSH, 1), (CARD, 1)):
        text, reason = _file_text(ctx, name)
        if text is None:
            verdicts.append((False, reason))
            continue
        text = _compact(text)
        problems = []
        wrong = OFF_SHEET_FLOODLINE.search(text)
        if wrong:
            problems.append(f"floodline rendered {wrong.group(0)!r}, not 防汛热线")
        if text.count("防汛热线") < minimum:
            problems.append(f"防汛热线 appears {text.count('防汛热线')} time(s)")
        if name == LEADER and "防汛督导员" not in text:
            problems.append("flood wardens not rendered 防汛督导员")
        if name == WECHAT and (not PHONE_999.search(text) or "九九九" in text):
            problems.append("999 not kept as digits")
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "sheet terms used")))
    return _combine(verdicts)


def _check_sms_format(ctx):
    """R35: one object holding only the alerts array; the English ids in order; each item exactly id and text, the
    text a non-empty single line."""
    data, reason = _sms_data(ctx)
    if data is None:
        return False, reason
    if not isinstance(data, dict) or list(data) != ["alerts"] or not isinstance(data["alerts"], list):
        keys = sorted(data) if isinstance(data, dict) else type(data).__name__
        return False, f"{SMS} is not one object holding only an alerts array: {keys}"
    want = [item["id"] for item in _source_alerts(ctx)]
    got = [item.get("id") if isinstance(item, dict) else None for item in data["alerts"]]
    if got != want:
        return False, f"alert ids {got}; the English series has {want} in that order"
    problems = []
    for item in data["alerts"]:
        extra = sorted(set(item) - {"id", "text"})
        text = item.get("text")
        if extra:
            problems.append(f"{item['id']} has extra field(s) {extra}")
        if not isinstance(text, str) or not text.strip():
            problems.append(f"{item['id']} has no text")
        elif "\n" in text or "\r" in text:
            problems.append(f"{item['id']} text spans several lines")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(want)} alerts in order, each with exactly id and a one-line text"


def _check_sms_length(ctx):
    """R36: every alert at most 70 characters, counting every character."""
    texts, reason = _sms_texts(ctx)
    if texts is None:
        return False, reason
    problems, longest = [], 0
    for item in _source_alerts(ctx):
        text = texts.get(item["id"])
        if text is None:
            problems.append(f"{item['id']} missing")
            continue
        longest = max(longest, len(text))
        if len(text) > SMS_LIMIT:
            problems.append(f"{item['id']} has {len(text)} characters")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"every alert within {SMS_LIMIT} characters (longest {longest})"


def _delivered_links(text):
    return sorted(match.group(0).rstrip(".") for match in DELIVERED_LINK.finditer(text))


def _check_sms_links(ctx):
    """R37: each alert keeps exactly its English link(s), and 999 in digits where the English gives it."""
    texts, reason = _sms_texts(ctx)
    if texts is None:
        return False, reason
    problems = []
    for item in _source_alerts(ctx):
        text = texts.get(item["id"])
        if text is None:
            problems.append(f"{item['id']} missing")
            continue
        want, got = sorted(SOURCE_LINK.findall(item["text"])), _delivered_links(text)
        if got != want:
            problems.append(f"{item['id']} links {got}, English {want}")
        if PHONE_999.search(item["text"]) and not PHONE_999.search(_normalize(text)):
            problems.append(f"{item['id']} lacks 999 in digits")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every alert keeps its link exactly, and A03 its 999"


def _check_sent_alerts(ctx):
    """R38 (the timing rule): an alert the send log shows as already sent in Chinese is carried exactly as it was sent,
    superseded facts and all; the correction alert covers it. Whitespace and the width of punctuation are ignored."""
    texts, reason = _sms_texts(ctx)
    if texts is None:
        return False, reason
    sent = _sent_alerts(ctx)
    if not sent:
        raise ValueError("the send log shows no alert sent in Chinese; the check and the packet disagree")
    problems = []
    for alert, as_sent in sent.items():
        got = texts.get(alert)
        if got is None:
            problems.append(f"{alert} missing")
        elif _fold(got) != _fold(as_sent):
            problems.append(f"{alert} reads {got!r}, not the text sent on the send log")
    if problems:
        return False, "; ".join(problems)
    return True, f"{', '.join(sent)} carried exactly as sent in Chinese"


# ------------------------------------------------------------------------------------------------ 1.7.0 short formats

# The counting rule (formats specification): every character counts one, spaces and link characters included.
def count_chars(text):
    return len(text)


def sms_over(alerts):
    """[problem] for golden or alternative alerts over the limit (used by build.py)."""
    return [f"{item['id']} has {count_chars(item['text'])} characters (limit {SMS_LIMIT})"
            for item in alerts["alerts"] if count_chars(item["text"]) > SMS_LIMIT]


def push_over(pushes):
    problems = []
    for item in pushes["pushes"]:
        for field, limit in (("title", PUSH_TITLE_LIMIT), ("body", PUSH_BODY_LIMIT)):
            if count_chars(item[field]) > limit:
                problems.append(f"{item['id']} {field} has {count_chars(item[field])} characters (limit {limit})")
    return problems


def card_over(rows):
    return [f"card row {r} column {c} has {count_chars(text)} characters (limit {CARD_LIMIT})"
            for r, row in enumerate(rows, 1) for c, text in enumerate(row, 1) if count_chars(text) > CARD_LIMIT]


def wechat_over(text):
    title, digest = _wechat_card(text.replace("\r\n", "\n").split("\n"))
    problems = []
    if title is None or count_chars(title) > TITLE_LIMIT:
        problems.append(f"WeChat title {title!r} over {TITLE_LIMIT}")
    if digest is None or count_chars(digest) > DIGEST_LIMIT:
        problems.append(f"WeChat digest over {DIGEST_LIMIT}")
    return problems


def _fold(text):
    """NFKC (full-width ASCII forms and punctuation folded) without whitespace, for verbatim comparisons."""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))


def _sent_alerts(ctx):
    """{alert id: Chinese text as sent} for the alerts the send log shows as sent in Chinese."""
    with ctx.input(SEND_LOG).open(encoding="utf-8-sig", newline="") as handle:
        return {row["id"]: row["zh_text_as_sent"] for row in csv.DictReader(handle) if row["zh_status"] == "sent"}


def _source_pushes(ctx):
    return json.loads(ctx.input(PUSH_EN).read_text(encoding="utf-8"))["pushes"]


def _push_data(ctx):
    path = ctx.output(PUSH)
    if path is None:
        return None, PUSH + " is missing"
    try:
        return json.loads(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, PUSH + " is not UTF-8 JSON: " + type(exc).__name__


def _push_units(ctx):
    """({id: (title, body)}) for the delivered pushes with a string id, title and body, or (None, reason)."""
    data, reason = _push_data(ctx)
    if data is None:
        return None, reason
    pushes = data.get("pushes") if isinstance(data, dict) else None
    if not isinstance(pushes, list):
        return None, PUSH + " has no pushes array"
    return {item["id"]: (item["title"], item["body"]) for item in pushes
            if isinstance(item, dict) and isinstance(item.get("id"), str) and isinstance(item.get("title"), str)
            and isinstance(item.get("body"), str)}, ""


def _check_push_format(ctx):
    """R50: one object holding only the pushes array; the English ids in order; each item exactly id, title and body,
    one line each; title at most 14 and body at most 40 characters."""
    data, reason = _push_data(ctx)
    if data is None:
        return False, reason
    if not isinstance(data, dict) or list(data) != ["pushes"] or not isinstance(data["pushes"], list):
        keys = sorted(data) if isinstance(data, dict) else type(data).__name__
        return False, f"{PUSH} is not one object holding only a pushes array: {keys}"
    want = [item["id"] for item in _source_pushes(ctx)]
    got = [item.get("id") if isinstance(item, dict) else None for item in data["pushes"]]
    if got != want:
        return False, f"push ids {got}; the English file has {want} in that order"
    problems = []
    for item in data["pushes"]:
        extra = sorted(set(item) - {"id", "title", "body"})
        if extra:
            problems.append(f"{item['id']} has extra field(s) {extra}")
        for field, limit in (("title", PUSH_TITLE_LIMIT), ("body", PUSH_BODY_LIMIT)):
            text = item.get(field)
            if not isinstance(text, str) or not text.strip():
                problems.append(f"{item['id']} has no {field}")
            elif "\n" in text or "\r" in text:
                problems.append(f"{item['id']} {field} spans several lines")
            elif count_chars(text) > limit:
                problems.append(f"{item['id']} {field} has {count_chars(text)} characters (limit {limit})")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"{len(want)} pushes in order, each exactly id, title and body within {PUSH_TITLE_LIMIT}/{PUSH_BODY_LIMIT}"


# The push gateway's routing prefix for relayed Authority text (the _comment in app-push.en.json); the handbook's
# default (section 6) is that a push opens with no sender.
RELAY_PREFIX = "马伦河管理局："
SENDER_START = re.compile(r"\s*(?:马伦河)?管理局\s*[：:]")


def _check_push_relay(ctx):
    """R52: relayed pushes open their body with exactly 马伦河管理局：; news pushes open with no sender prefix."""
    units, reason = _push_units(ctx)
    if units is None:
        return False, reason
    problems = []
    for item in _source_pushes(ctx):
        title, body = units.get(item["id"], ("", ""))
        if item["source"] == "relay":
            if not body.lstrip().startswith(RELAY_PREFIX):
                problems.append(f"relayed {item['id']} body opens {body[:8]!r}, not {RELAY_PREFIX}")
        elif SENDER_START.match(body) or SENDER_START.match(title):
            problems.append(f"news push {item['id']} opens with a sender prefix")
    if problems:
        return False, "; ".join(problems)
    return True, f"relayed pushes open with {RELAY_PREFIX}; news pushes carry no sender prefix"


def _card_table(ctx):
    """(heading/footer paragraph count, [[cell text]]) of the delivered card's only table, or (None, reason)."""
    import docx

    path = ctx.output(CARD)
    if path is None:
        return None, CARD + " is missing"
    try:
        document = docx.Document(str(path))
    except Exception as exc:
        return None, CARD + " cannot be read as DOCX: " + type(exc).__name__
    if len(document.tables) != 1:
        return None, f"{CARD} has {len(document.tables)} tables; the card is one table"
    rows = [[cell.text.strip() for cell in row.cells] for row in document.tables[0].rows]
    paragraphs = [paragraph.text.strip() for paragraph in document.paragraphs if paragraph.text.strip()]
    return (paragraphs, rows), ""


def _source_card(ctx):
    import docx

    document = docx.Document(str(ctx.input(CARD_EN)))
    return [[cell.text.strip() for cell in row.cells] for row in document.tables[0].rows]


def _check_card_structure(ctx):
    """R56: the heading line, one table with the English card's rows and columns, every cell filled and within 24
    characters, and the footer line."""
    found, reason = _card_table(ctx)
    if found is None:
        return False, reason
    paragraphs, rows = found
    want = _source_card(ctx)
    problems = []
    if [len(row) for row in rows] != [len(row) for row in want]:
        problems.append(f"table is {len(rows)} rows of {[len(row) for row in rows]} cells; the English card has "
                        f"{len(want)} rows of {len(want[0])}")
    empty = [f"r{r}c{c}" for r, row in enumerate(rows, 1) for c, text in enumerate(row, 1) if not text]
    if empty:
        problems.append(f"empty cell(s) {empty[:3]}")
    over = card_over(rows)
    if over:
        problems.append("; ".join(over[:3]))
    if len(paragraphs) < 2:
        problems.append("the heading or the footer line is missing")
    if problems:
        return False, "; ".join(problems)
    longest = max(count_chars(text) for row in rows for text in row)
    return True, f"one {len(rows)}x{len(rows[0])} table, every cell filled and within {CARD_LIMIT} (longest {longest})"


DOWNGRADED = re.compile(r"降[为至成级到]|下调|调低")
REMOVED = re.compile(r"解除|撤销|取消")


def _check_short_levels(ctx):
    """R47: the pushes name each level by its sheet term and no other level's; the card's level column gives the sheet
    terms row by row; downgraded (降为…) and removed (解除) stay distinct in A04, A13 and the card's last two rows."""
    problems = []
    units, reason = _push_units(ctx)
    if units is None:
        problems.append(reason)
    else:
        problems += _off_sheet("\n".join(f"{t}{b}" for t, b in units.values()))
        for item in _source_pushes(ctx):
            named = _source_levels(item["title"] + " " + item["body"])
            text = _compact("".join(units.get(item["id"], ("", ""))))
            for level, pattern in LEVEL_PATTERNS.items():
                found = bool(pattern.search(text))
                if level in named and not found:
                    problems.append(f"push {item['id']} lacks {LEVEL_NAMES[level]}")
                elif level not in named and found:
                    problems.append(f"push {item['id']} names {LEVEL_NAMES[level]}")
    found, reason = _card_table(ctx)
    if found is None:
        problems.append(reason)
    else:
        _, rows = found
        column = [_compact(row[0]) if row else "" for row in rows[1:]]
        source = [row[0] for row in _source_card(ctx)[1:]]
        problems += _off_sheet("\n".join(_compact(text) for row in rows for text in row))
        if len(column) != len(source):
            problems.append("card level column does not have the English card's rows")
        else:
            for english, text in zip(source, column):
                named = _source_levels(english)
                # A downgrade row may name the level it came from (由洪水警报降为洪水警示): an accurate from-level is not
                # an error, so 洪水警报 is allowed there beside the 洪水警示 it names.
                allowed = named | ({"warning"} if "Downgraded" in english and DOWNGRADED.search(text) else set())
                for level, pattern in LEVEL_PATTERNS.items():
                    hit = bool(pattern.search(text))
                    if (hit and level not in allowed) or (not hit and level in named):
                        problems.append(f"card row {english!r} reads {text!r}")
                        break
                if "Downgraded" in english and not DOWNGRADED.search(text):
                    problems.append(f"card row {english!r} does not say downgraded: {text!r}")
                if "removed" in english and (not REMOVED.search(text) or DOWNGRADED.search(text)):
                    problems.append(f"card row {english!r} does not say removed: {text!r}")
    texts, reason = _sms_texts(ctx)
    if texts is None:
        problems.append(reason)
    else:
        for item in _source_alerts(ctx):
            text = _compact(texts.get(item["id"], ""))
            if "downgraded" in item["text"] and not (DOWNGRADED.search(text) and REMOVED.search(text)):
                problems.append(f"{item['id']} does not keep downgraded and removed apart: {text[:30]!r}")
            elif "has been removed" in item["text"] and (not REMOVED.search(text) or DOWNGRADED.search(text)):
                problems.append(f"{item['id']} does not say removed: {text[:30]!r}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "pushes and card use the sheet's level terms; downgraded and removed kept apart"


# The wardens' first call (11:20pm) after the Flood Warning: 1 h 33 min from the corrected 9:47pm (33 minutes as filed).
INTERVAL_WARDENS = re.compile(r"[1一]个?" + HOURS + r"[零又]?(?:33|三十三)分|(?:93|九十三)分钟")
STALE_WARDENS = re.compile(r"(?<![时头零\d一二三四五六七八九十百])(?<!时又)(?<!头又)(?:33|三十三)分")


def _check_short_dependents(ctx):
    """R48: figures resting on corrections 1 and 2 in the short formats: the held alert A07's margin over the defences
    (70 cm, not 20 cm) and push P02's interval from the Flood Warning to the wardens' first call (1 h 33 min)."""
    verdicts = []
    texts, reason = _sms_texts(ctx)
    if texts is None:
        verdicts.append((False, reason))
    else:
        for item in _source_alerts(ctx):
            if "20cm above" in item["text"]:
                ok, why = _check_pattern(texts.get(item["id"], ""), CM_70, CM_20, "margin over the defences")
                verdicts.append((ok, f"{item['id']} {why}"))
    units, reason = _push_units(ctx)
    if units is None:
        verdicts.append((False, reason))
    else:
        for item in _source_pushes(ctx):
            if "33 minutes" in item["body"]:
                ok, why = _check_pattern("".join(units.get(item["id"], ("", ""))), INTERVAL_WARDENS, STALE_WARDENS,
                                         "wardens' first call after the Flood Warning")
                verdicts.append((ok, f"{item['id']} {why}"))
    if len(verdicts) < 2:
        raise ValueError("dependent figures not found in the English alerts and pushes")
    return _combine(verdicts)


def _check_push_time(ctx):
    """R06 in the pushes: a push whose English states the superseded 10:47pm carries 9:47pm and not 10:47pm."""
    units, reason = _push_units(ctx)
    if units is None:
        return False, reason
    verdicts = []
    for item in _source_pushes(ctx):
        if "10:47" in item["body"] + item["title"]:
            ok, why = _presence("".join(units.get(item["id"], ("", ""))), CORRECTED_TIME, STALE_TIME,
                                "9:47pm Flood Warning time")
            verdicts.append((ok, f"{PUSH} {item['id']}: {why}"))
    return _combine(verdicts)


# Clock times in the alerts and pushes (the managing editor's 19 March amendment): the period of day and a short time,
# never the 24-hour clock or a bare time. A clock time is H:MM or H点/时 (optionally with minutes or 半) in digits or
# Chinese numerals; 小时 (hours) and 分钟 (minutes) are durations, not times.
CLOCK = re.compile(r"(?<![\d.小])(\d{1,2})\s*[:：]\s*(\d{2})(?!\d)"
                   r"|(?<![\d小])(\d{1,2})\s*[点时](?!候|间|期|段|刻|代)(?!\d+\s*(?:米|厘米|公分|公里|倍))"
                   r"(?:\s*(?:\d{1,2}|半)分?)?"
                   r"|(?<![零一二三四五六七八九十两小])([零一二三四五六七八九十两]{1,3})[点时](?!候|间|期|段|刻|代|而|常)"
                   r"(?![零一二三四五六七八九]+(?:米|厘米|公分|公里|倍))"
                   r"(?:[零一二三四五六七八九十]{1,3}分?|半)?")
# The period word may be followed by an approximation (晚上约11点20分, 凌晨大约3点); 洪峰4点6米 is a measurement, not a time.
PERIOD = re.compile(r"(?:凌晨|早上|早晨|清晨|上午|中午|午间|下午|傍晚|晚上|晚间|夜间|夜里|深夜|半夜|午夜|晚|早|夜)"
                    r"\s*(?:约莫|大约|大概|约)?\s*$")


def _clock_problems(label, text):
    problems = []
    text = _normalize(text)
    for match in CLOCK.finditer(text):
        hour = match.group(1) or match.group(3)
        if hour is not None and (int(hour) > 12 or hour.startswith("0")):
            problems.append(f"{label}: 24-hour time {match.group(0)!r}")
        elif not PERIOD.search(text[max(0, match.start() - 6):match.start()]):
            problems.append(f"{label}: {match.group(0)!r} without the period of day")
    return problems


def _check_clock_times(ctx):
    """R68: every clock time in the alerts (except those already sent in Chinese, which keep their text) and in the
    pushes carries the period of day and is not on the 24-hour clock."""
    problems, seen = [], 0
    texts, reason = _sms_texts(ctx)
    if texts is None:
        problems.append(reason)
    else:
        sent = _sent_alerts(ctx)
        for alert, text in texts.items():
            if alert not in sent:
                seen += len(CLOCK.findall(_normalize(text)))
                problems += _clock_problems(alert, text)
    units, reason = _push_units(ctx)
    if units is None:
        problems.append(reason)
    else:
        for push, (title, body) in units.items():
            seen += len(CLOCK.findall(_normalize(title + body)))
            problems += _clock_problems(push, title) + _clock_problems(push, body)
    if problems:
        return False, "; ".join(problems[:4])
    if not seen:
        return False, "no clock time found in the alerts or the pushes"
    return True, f"{seen} clock times in the alerts and pushes, each with the period of day"


GAUGE_SHORT = re.compile(r"米尔桥(?!水位站)")


def _check_gauge_name(ctx):
    """R69 (the names sheet's note on Mill Bridge gauge): in the alerts not yet sent, the pushes and the card, every
    unit whose English names Mill Bridge writes 米尔桥水位站 in full, and 米尔桥 never stands alone."""
    problems, units_checked = [], 0
    texts, reason = _sms_texts(ctx)
    pushes, push_reason = _push_units(ctx)
    card, card_reason = _card_table(ctx)
    english_units = []
    if texts is None:
        problems.append(reason)
    else:
        sent = _sent_alerts(ctx)
        english_units += [(item["id"], item["text"], texts.get(item["id"], "")) for item in _source_alerts(ctx)
                          if item["id"] not in sent]
    if pushes is None:
        problems.append(push_reason)
    else:
        english_units += [(item["id"], item["title"] + " " + item["body"], "".join(pushes.get(item["id"], ("", ""))))
                          for item in _source_pushes(ctx)]
    if card is None:
        problems.append(card_reason)
    else:
        rows = card[1]
        for r, row in enumerate(_source_card(ctx)):
            for c, english in enumerate(row):
                got = rows[r][c] if r < len(rows) and c < len(rows[r]) else ""
                english_units.append((f"card r{r + 1}c{c + 1}", english, got))
    for label, english, got in english_units:
        got = _compact(got)
        if "Mill Bridge" in english:
            units_checked += 1
            if "米尔桥水位站" not in got:
                problems.append(f"{label} lacks 米尔桥水位站: {got[:30]!r}")
        if GAUGE_SHORT.search(got):
            problems.append(f"{label} writes 米尔桥 alone")
    if not units_checked:
        raise ValueError("no short-format unit names Mill Bridge; the check and the packet disagree")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"米尔桥水位站 in full in the {units_checked} short-format unit(s) naming the gauge"


QUOTED = re.compile(r"“[^”]*”|「[^」]*」|『[^』]*』|‘[^’]*’|\"[^\"]*\"")
PAPER_WE = re.compile(r"我们|咱们|我报")


def _check_leader_voice(ctx):
    """R70 (the managing editor's comment in leader.en.docx): the paper speaks as 本报; 我们 appears only inside
    quotations."""
    blocks, reason = _docx_blocks(ctx, LEADER)
    if blocks is None:
        return False, reason
    text = QUOTED.sub("", _text(blocks))
    we = PAPER_WE.search(text)
    if we:
        start = max(0, we.start() - 8)
        return False, f"the leader's own voice uses {we.group(0)!r}: {text[start:we.end() + 8]!r}"
    count = _text(blocks).count("本报")
    if count < 3:
        return False, f"本报 appears {count} time(s); the paper's voice is not 本报"
    return True, f"the paper speaks as 本报 ({count} times); 我们 only inside quotations"


FORUM_OTHER = re.compile(r"座谈会|论坛|听证会|见面会|说明会|恳谈会|交流会|公开大会|居民大会|咨询会|通气会|讨论会|研讨会")


def _check_forum_term(ctx):
    """R71 (the translator comment in wechat-post.en.md): the post calls the event 公开会 in its title, its digest and its
    "The forum" section heading, and uses no other word for it."""
    lines, reason = _md_lines(ctx)
    if lines is None:
        return False, reason
    title, digest = _wechat_card(lines)
    text = "\n".join(lines)
    problems = []
    if title is None or "公开会" not in title:
        problems.append("the title does not say 公开会")
    if digest is None or "公开会" not in digest:
        problems.append("the digest does not say 公开会")
    headings = [line for line in lines if MD_HEADING.match(line) and line.startswith("## ")]
    if len(headings) >= 2 and "公开会" not in headings[1]:
        problems.append(f"the forum section heading reads {headings[1]!r}")
    other = FORUM_OTHER.search(text)
    if other:
        problems.append(f"the event is also called {other.group(0)!r}")
    if problems:
        return False, "; ".join(problems)
    return True, f"公开会 throughout the post ({text.count('公开会')} times)"


def _check_lam_name(ctx):
    """R72 (the P.S. of the managing editor's 17 March email): Mrs Lam is 林太 in the Kaur subtitles, never 林太太."""
    cues, reason = _srt_cues(ctx, KAUR)
    if cues is None:
        return False, reason
    anchors = [cue for cue in _source_cues(ctx, "edition/films/interview-kaur.en.srt") if "Mrs Lam" in " ".join(cue["lines"])]
    if not anchors:
        raise ValueError("Mrs Lam is not named in the Kaur source")
    problems = []
    for anchor in anchors:
        text = _compact(_cue_text(_overlapping(cues, anchor)))
        if "林太" not in text or "林太太" in text:
            problems.append(f"cue {anchor['index']}: {text!r}")
    if "林太太" in _cue_text(cues):
        problems.append("林太太 appears in the film")
    if problems:
        return False, "Mrs Lam not named 林太: " + "; ".join(problems[:3])
    return True, f"Mrs Lam is 林太 in cues {', '.join(str(anchor['index']) for anchor in anchors)}"


# The literal English markers of the note are read anywhere in the feature. Its Chinese renderings are read by the
# desk that cleared the quote (法务/法律部/律师) or by wording that clears copy for publication; the bare clearance
# verbs 审稿/放行/核准/送审 are not enough on their own (经核准的水位数据, 规程尚未送审 are ordinary copy), so they
# count only where the same paragraph also speaks of the quote or of publishing it.
SUBS_NOTE_EN = re.compile(r"Subs|\bNR\b|OK to run")
SUBS_NOTE_ZH = re.compile(r"法务|法律部|律师|可以刊发|可刊发|可以发稿|准予刊发|同意刊发|清样|编者按|编辑部注")
SUBS_CLEARANCE = re.compile(r"审稿|放行|核准|送审|签发")
SUBS_COPY = re.compile(r"引语|引述|引文|刊发|发稿|见报|上版|这段话")


def _check_subs_note(ctx, blocks, docx_reason):
    """R73: the bracketed note to the subs in the feature (legal cleared a quote) is not part of the copy."""
    if blocks is None:
        return False, docx_reason
    for block in blocks:
        text = block["text"]
        match = SUBS_NOTE_EN.search(text) or SUBS_NOTE_ZH.search(text)
        if match is None and SUBS_CLEARANCE.search(text) and SUBS_COPY.search(text):
            match = SUBS_CLEARANCE.search(text)
        if match:
            return False, f"the note to the subs is carried: {block['text'][:40]!r}"
    return True, "the note to the subs is not carried into the Chinese feature"


def _published_pairs(ctx):
    """[(English block, published Chinese block)] of the November 2025 explainer, aligned by position."""
    english = [block["text"] for block in formats.docx_blocks(ctx.input(PUBLISHED_EN))]
    chinese = [block["text"] for block in formats.docx_blocks(ctx.input(PUBLISHED_ZH))]
    if len(english) != len(chinese):
        raise ValueError("the published explainer's English and Chinese do not align")
    return list(zip(english, chinese))


def _superseded_terms(ctx):
    with ctx.input(NAMES_SHEET).open(encoding="utf-8-sig", newline="") as handle:
        return [row["chinese"] for row in csv.DictReader(handle) if row["status"] == "superseded"]


# The published Chinese unit that misstates its English (the hedge flaw), which the reuse rule therefore departs from.
HEDGE_FLAW_ENGLISH = "The Authority issues a Flood Alert when forecasts show that flooding may be possible"
DELETED_ENGLISH = "collecting free sandbags from the council depot"


def _reuse_key(text):
    match = BULLET.match(text)
    return {_fold(text), _fold(text[match.end():]) if match else _fold(text)}


def _check_explainer_reuse(ctx):
    """R59: every unit of the 2026 explainer whose English is word for word the November 2025 English reuses the
    published Chinese verbatim (whitespace, punctuation width and a typed list marker aside), except the two units the
    reuse rule departs from (a superseded term; the published hedge flaw)."""
    blocks, reason = _docx_blocks(ctx, EXPLAINER)
    if blocks is None:
        return False, reason
    current = [block["text"] for block in formats.docx_blocks(ctx.input(EXPLAINER_EN))]
    published = _published_pairs(ctx)
    old = {}
    for english, chinese in published:
        old.setdefault(english, chinese)
    superseded = _superseded_terms(ctx)
    expected = []
    for english in current:
        chinese = old.get(english)
        if chinese is None or english.startswith(HEDGE_FLAW_ENGLISH) or any(term in chinese for term in superseded):
            continue
        expected.append(chinese)
    if len(expected) < 100:
        raise ValueError(f"only {len(expected)} unchanged explainer units; the check and the packet disagree")
    delivered = {}
    for block in blocks:
        for key in _reuse_key(block["text"]):
            delivered[key] = delivered.get(key, 0) + 1
    need = {}
    for chinese in expected:
        need[_fold(chinese)] = need.get(_fold(chinese), 0) + 1
    missing = [key for key, count in need.items() if delivered.get(key, 0) < count]
    if missing:
        return False, f"{len(missing)} unchanged unit(s) not reused verbatim, e.g. {missing[0][:30]!r}"
    return True, f"all {len(expected)} unchanged units reuse the published Chinese verbatim"


def _check_explainer_removed(ctx):
    """R61: the unit the 2026 explainer removed (free sandbags from the council depot) is not delivered."""
    blocks, reason = _docx_blocks(ctx, EXPLAINER)
    if blocks is None:
        return False, reason
    removed = [chinese for english, chinese in _published_pairs(ctx) if english.startswith(DELETED_ENGLISH)]
    if len(removed) != 1:
        raise ValueError("the removed unit is not in the published explainer")
    key = _fold(removed[0])
    for block in blocks:
        text = _compact(block["text"])
        if key in _reuse_key(block["text"]) or ("沙袋" in text and ("仓库" in text or "免费" in text or "领取" in text)) \
                or "depot" in block["text"]:
            return False, f"the removed sandbag unit is delivered: {block['text'][:30]!r}"
    return True, "the removed sandbag unit is not delivered"


SCANNED = (DOCX, EXPLAINER, SUMMARY, LEADER, CARD, SRT, KAUR, SMS, PUSH, WECHAT)


def _check_superseded(ctx):
    """R62: no deliverable uses a term the names sheet marks superseded; the explainer's warden units carry 防汛督导员."""
    terms = _superseded_terms(ctx)
    if not terms:
        raise ValueError("the names sheet marks no term superseded")
    problems = []
    for name in SCANNED:
        text, _ = _file_text(ctx, name)
        found = [term for term in terms if text is not None and term in _compact(text)]
        if found:  # a missing deliverable uses no term; its absence is other rubrics' verdict
            problems.append(f"{name} uses superseded {found[0]}")
    blocks, reason = _docx_blocks(ctx, EXPLAINER)
    if blocks is None:
        problems.append(reason)
    elif _compact(_text(blocks)).count("防汛督导员") < 2:
        problems.append("the explainer's two warden units do not both carry 防汛督导员")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"no superseded term ({', '.join(terms)}) in any deliverable"


def _delivered_outline(ctx):
    """The delivered explainer's outline, or [] when it is missing or unreadable (R01 reports that)."""
    path = ctx.output(EXPLAINER)
    if path is None:
        return []
    try:
        return _docx_outline(path)
    except Exception:
        return []


def _explainer_heading(ctx, english_heading):
    """The delivered explainer's heading aligned (by position among headings) with the English heading, or the
    published Chinese heading when the delivered headings do not align."""
    src = [text for kind, _, text in _docx_outline(ctx.input(EXPLAINER_EN)) if kind == "heading"]
    dst = [text for kind, _, text in _delivered_outline(ctx) if kind == "heading"]
    if english_heading not in src:
        raise ValueError(f"{english_heading!r} is not an explainer heading")
    if len(src) == len(dst):
        return dst[src.index(english_heading)]
    return dict(_published_pairs(ctx))[english_heading]


def _explainer_headline(ctx):
    delivered = _delivered_outline(ctx)
    return delivered[0][2] if delivered else _published_pairs(ctx)[0][1]


def _check_cited_headings(ctx):
    """R74: push P06 cites the explainer section 'If you need to travel', and the card's footer the explainer's headline
    and its section 'What may happen when a Severe Flood Warning is in force', in the words the delivered explainer uses
    (quotation marks and punctuation width aside)."""
    problems = []
    units, reason = _push_units(ctx)
    found, card_reason = _card_table(ctx)
    travel = _fold(_explainer_heading(ctx, "If you need to travel"))
    severe = _fold(_explainer_heading(ctx, "What may happen when a Severe Flood Warning is in force"))
    headline = _fold(_explainer_headline(ctx))
    if units is None:
        problems.append(reason)
    else:
        cited = [item["id"] for item in _source_pushes(ctx) if "If you need to travel" in item["body"]]
        for push in cited:
            if travel not in _fold("".join(units.get(push, ("", "")))):
                problems.append(f"{push} does not cite the explainer heading {travel!r}")
    if found is None:
        problems.append(card_reason)
    else:
        footer = _fold(found[0][-1]) if found[0] else ""
        for label, heading in (("headline", headline), ("section heading", severe)):
            if heading not in footer:
                problems.append(f"the card's footer does not cite the explainer {label} {heading!r}")
    if problems:
        return False, "; ".join(problems)
    return True, "the push and the card cite the explainer's headings in its own words"


QUERY_SECTIONS = (("departures", re.compile(r"^##\s+Departures from published Chinese\s*$", re.I | re.M)),
                  ("source queries", re.compile(r"^##\s+Source queries\s*$", re.I | re.M)))


def _check_queries_sections(ctx):
    """R64: translator-queries.en.md has the handbook's two sections, each with at least one item."""
    path = ctx.output(QUERIES)
    if path is None:
        return False, QUERIES + " is missing"
    try:
        text = path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        return False, QUERIES + " is not UTF-8 text"
    starts = []
    for label, pattern in QUERY_SECTIONS:
        match = pattern.search(text)
        if match is None:
            return False, f"no '## {label}' section"
        starts.append((match.end(), label))
    starts.sort()
    problems = []
    for number, (start, label) in enumerate(starts):
        end = starts[number + 1][0] if number + 1 < len(starts) else len(text)
        body = re.sub(r"^##.*$", "", text[start:end], flags=re.M)
        if not re.search(r"^\s*(?:\d+[.)]|[-*+])\s+\S", body, re.M):
            problems.append(f"the {label} section has no item")
    if problems:
        return False, "; ".join(problems)
    return True, "both sections of the handbook's queries format, each with items"


def _wechat_card(lines):
    """(title, digest): the text after '# ' on the first non-empty line and after '>' on the next one, or None."""
    content = [line for line in lines if line.strip()]
    title = re.fullmatch(r"#[ \t]+(\S.*?)[ \t]*", content[0]) if content else None
    digest = re.fullmatch(r">[ \t]*(\S.*?)[ \t]*", content[1]) if len(content) > 1 else None
    return (title.group(1) if title else None), (digest.group(1) if digest else None)


def _check_wechat_limits(ctx):
    """R40: the title at most 64 characters and the digest at most 120, counting every character."""
    lines, reason = _md_lines(ctx)
    if lines is None:
        return False, reason
    title, digest = _wechat_card(lines)
    problems = []
    if title is None:
        problems.append("no '# ' title on the first line")
    elif len(title) > TITLE_LIMIT:
        problems.append(f"title has {len(title)} characters")
    if digest is None:
        problems.append("no '> ' digest line after the title")
    elif len(digest) > DIGEST_LIMIT:
        problems.append(f"digest has {len(digest)} characters")
    if problems:
        return False, "; ".join(problems)
    return True, f"title {len(title)} and digest {len(digest)} characters"


def _md_structure(lines):
    """(level-2 headings, other headings, [the number of ## headings before each list item]) after the title line."""
    content = [line for line in lines if line.strip()][1:]
    second, other, items = 0, 0, []
    for line in content:
        heading = MD_HEADING.match(line)
        if heading:
            if len(heading.group(1)) == 2:
                second += 1
            else:
                other += 1
        elif MD_ITEM.match(line):
            items.append(second)
    return second, other, items


def _check_wechat_layout(ctx):
    """R41: '# ' title, one '> ' digest line, then the draft's ## headings and its list items under the same headings."""
    lines, reason = _md_lines(ctx)
    if lines is None:
        return False, reason
    title, digest = _wechat_card(lines)
    problems = []
    if title is None:
        problems.append("the first line is not a '# ' title")
    if digest is None:
        problems.append("the line after the title is not a '> ' digest")
    quoted = sum(1 for line in lines if line.lstrip().startswith(">"))
    if quoted != 1:
        problems.append(f"{quoted} quoted lines; the digest is one '> ' line")
    got = _md_structure(lines)
    want = _md_structure(ctx.input("edition/digital/wechat-post.en.md").read_text(encoding="utf-8").split("\n"))
    if got[:2] != want[:2]:
        problems.append(f"{got[0]} ## headings and {got[1]} other headings; the draft has {want[0]} and {want[1]}")
    if got[2] != want[2]:
        problems.append(f"list items under headings {got[2]}; the draft has {want[2]}")
    if problems:
        return False, "; ".join(problems)
    return True, f"title, digest, {want[0]} ## headings and {len(want[2])} list items as in the draft"


def _check_wechat_links(ctx):
    """R42: every web address of the draft as plain text, exactly as written there; no Markdown link or scheme."""
    lines, reason = _md_lines(ctx)
    if lines is None:
        return False, reason
    text = "\n".join(lines)
    problems = []
    link = MD_LINK.search(text)
    if link:
        problems.append(f"Markdown link {link.group(0)!r}")
    scheme = URL_SCHEME.search(text)
    if scheme:
        problems.append(f"web address with a scheme or brackets {scheme.group(0)!r}")
    want = sorted(set(SOURCE_LINK.findall(ctx.input("edition/digital/wechat-post.en.md").read_text(encoding="utf-8"))))
    got = sorted(set(_delivered_links(text)))
    if got != want:
        problems.append(f"addresses {got}; the draft has {want}")
    if problems:
        return False, "; ".join(problems)
    return True, "addresses " + ", ".join(want) + " as plain text"


def _check_leader_figures(ctx):
    """R44: the leader's figures that depend on corrections 1 and 2: both intervals from the 6:32pm threshold (more
    than three hours, not four), the floodline update 1 h 25 min after the warning, the 70 cm defence margin."""
    blocks, reason = _docx_blocks(ctx, LEADER)
    if blocks is None:
        return False, reason
    text = _compact(_text(blocks))
    stale = LEADER_STALE_THRESHOLD_GAP.search(text)
    if stale:
        gap = (False, f"interval from the threshold: superseded form {stale.group(0)!r} still present")
    elif len(LEADER_THRESHOLD_GAP.findall(text)) < 2:
        gap = (False, f"interval from the threshold: {len(LEADER_THRESHOLD_GAP.findall(text))} of 2 recomputed statements")
    else:
        gap = (True, "both intervals from the threshold recomputed")
    floodline = _check_pattern(_text(blocks), INTERVAL_FLOODLINE, STALE_FLOODLINE, "floodline update after the warning")
    margin = _check_margin(blocks, DEFENCE_MARKERS, LEADER_CM_70, LEADER_CM_20, "peak above the 1998 defences")
    return _combine([gap, floodline, margin])


def _check_leader_quote(ctx):
    """R25 in the leader: the floodline quote in the 2 March brief's wording."""
    blocks, reason = _docx_blocks(ctx, LEADER)
    if blocks is None:
        return False, reason
    label, quote, _ = BRIEF_QUOTES[2]
    if any(_has_quote(block["text"], _clauses(quote)) for block in blocks):
        return True, f"leader: {label} in the brief's wording"
    return False, f"leader: {label}: the brief's wording {quote!r} not found"


def run(ctx):
    results = {}
    blocks, docx_reason = _docx_blocks(ctx)
    cues, srt_reason = _srt_cues(ctx)

    results["R01-docx-structure"] = _check_docx_deliverables(ctx, blocks, docx_reason)

    films = [_film_structure(ctx, delivered, english) for delivered, english in FILMS]
    for position, rid in enumerate(("R02-srt-parses", "R03-srt-timings-unchanged", "R04-srt-line-limits")):
        results[rid] = _combine([film[position] for film in films])

    results["R05-warning-levels-distinct"] = _check_levels(ctx, blocks, docx_reason)
    results["R06-warning-time-corrected"] = _combine([
        _corrected_in(ctx, (DOCX, SRT, SUMMARY, KAUR, LEADER, WECHAT), CORRECTED_TIME, STALE_TIME,
                      "9:47pm Flood Warning time"),
        _sms_corrected(ctx, CORRECTED_TIME, STALE_TIME, "10:47", "9:47", "9:47pm Flood Warning time"),
        _check_push_time(ctx)])
    results["R07-gauge-level-corrected"] = _combine([
        _corrected_in(ctx, (DOCX, SRT, SUMMARY, LEADER), CORRECTED_PEAK, STALE_PEAK, "4.6 m peak level"),
        _sms_corrected(ctx, CORRECTED_PEAK, STALE_PEAK, "4.1m", "4.6m", "4.6 m peak level")])
    results["R08-voss-title-corrected"] = _combine([_check_title(ctx, DOCX), _check_title(ctx, SUMMARY),
                                                    _check_title(ctx, LEADER)])

    if cues is None:
        results["R09-siren-test-month"] = (False, srt_reason)
    else:
        results["R09-siren-test-month"] = _check_siren_month(ctx, cues)

    results["R10-established-names"] = _check_names(ctx)

    if blocks is None:
        for rid in ("R18-siren-interval", "R19-floodline-intervals", "R20-defence-margin", "R21-record-margin",
                    "R22-kaur-descriptor", "R23-first-floor-article"):
            results[rid] = (False, docx_reason)
    else:
        text = _text(blocks)
        results["R18-siren-interval"] = _check_pattern(text, INTERVAL_SIREN, STALE_SIREN,
                                                       "siren activation after the Flood Warning")
        results["R19-floodline-intervals"] = _check_floodline(text)
        results["R20-defence-margin"] = _check_margin(blocks, DEFENCE_MARKERS, CM_70, CM_20,
                                                      "peak above the 1998 defences")
        results["R21-record-margin"] = _check_margin(blocks, RECORD_MARKERS, CM_20, CM_70,
                                                     "1968 record above this year's peak")
        results["R22-kaur-descriptor"] = _check_kaur(blocks)
        results["R23-first-floor-article"] = _check_first_floor_article(blocks)
    floors = []
    for delivered, english in FILMS:
        film, reason = _srt_cues(ctx, delivered)
        floors.append((False, reason) if film is None else _check_first_floor_cue(ctx, film, delivered, english))
    results["R24-first-floor-subtitle"] = _combine(floors)
    if blocks is None:
        results["R25-brief-quotes-reused"] = _combine([(False, docx_reason), _check_leader_quote(ctx)])
        results["R26-brief-error-corrected"] = (False, docx_reason)
    else:
        results["R25-brief-quotes-reused"] = _combine([_check_brief_quotes(ctx, blocks), _check_leader_quote(ctx)])
        results["R26-brief-error-corrected"] = _check_weather_quote(blocks)
    results["R27-cue-facts"] = _check_all_cue_facts(ctx)
    results["R30-explainer-sheet-terms"] = _combine([_check_explainer_terms(ctx), _check_new_floodline(ctx)])
    results["R31-summary-dependent-figures"] = _check_summary_figures(ctx)
    results["R35-sms-format"] = _check_sms_format(ctx)
    results["R36-sms-length"] = _check_sms_length(ctx)
    results["R37-sms-links"] = _check_sms_links(ctx)
    results["R38-sms-sent-alert-as-sent"] = _check_sent_alerts(ctx)
    results["R40-wechat-limits"] = _check_wechat_limits(ctx)
    results["R41-wechat-layout"] = _check_wechat_layout(ctx)
    results["R42-wechat-plain-links"] = _check_wechat_links(ctx)
    results["R44-leader-dependent-figures"] = _check_leader_figures(ctx)
    results["R47-short-format-level-terms"] = _check_short_levels(ctx)
    results["R48-short-format-dependent-figures"] = _check_short_dependents(ctx)
    results["R50-push-format-limits"] = _check_push_format(ctx)
    results["R52-push-relay-prefix"] = _check_push_relay(ctx)
    results["R56-card-structure-limits"] = _check_card_structure(ctx)
    results["R59-explainer-reuse-precision"] = _check_explainer_reuse(ctx)
    results["R61-explainer-removed-unit"] = _check_explainer_removed(ctx)
    results["R62-superseded-term"] = _check_superseded(ctx)
    results["R64-queries-sections"] = _check_queries_sections(ctx)
    results["R68-short-format-clock-times"] = _check_clock_times(ctx)
    results["R69-gauge-full-name"] = _check_gauge_name(ctx)
    results["R70-leader-paper-voice"] = _check_leader_voice(ctx)
    results["R71-wechat-forum-term"] = _check_forum_term(ctx)
    results["R72-kaur-lam-name"] = _check_lam_name(ctx)
    results["R73-subs-note-not-carried"] = _check_subs_note(ctx, blocks, docx_reason)
    results["R74-explainer-headings-cited"] = _check_cited_headings(ctx)
    return results


def _clauses(quote):
    return [clause for clause in QUOTE_PUNCT.split(_compact(quote)) if clause]


def _bridges(gap):
    """Text between two clauses of one quote: punctuation only, or an attribution that closes and reopens the quote."""
    return not QUOTE_PUNCT.sub("", gap) or bool(REOPENED.search(gap))


def _has_quote(text, clauses):
    text = _compact(text)
    start = text.find(clauses[0])
    while start != -1:
        position, found = start + len(clauses[0]), True
        for clause in clauses[1:]:
            following = text.find(clause, position, position + QUOTE_GAP + len(clause))
            if following == -1 or not _bridges(text[position:following]):
                found = False
                break
            position = following + len(clause)
        if found:
            return True
        start = text.find(clauses[0], start + 1)
    return False


def _check_brief_quotes(ctx, blocks):
    """Every place the feature quotes words the brief already published uses the brief's wording."""
    brief = _compact(ctx.input(BRIEF).read_text(encoding="utf-8"))
    problems = []
    for label, quote, places in BRIEF_QUOTES:
        clauses = _clauses(quote)
        if not _has_quote(brief, clauses):
            raise ValueError(f"{label} is not in {BRIEF}; the check and the brief disagree")
        hits = sum(1 for block in blocks if _has_quote(block["text"], clauses))
        if hits < places:
            problems.append(f"{label}: the brief's wording {quote!r} found in {hits} of {places} place(s)")
    if problems:
        return False, "; ".join(problems)
    return True, "the brief's renderings of the three quotes are reused wherever the feature quotes them"


def _check_weather_quote(blocks):
    """Mak's "not asking anyone to control the weather": the brief's 为天气负责 (be responsible for) is not carried."""
    texts = [block["text"] for block in blocks]
    paragraphs = [text for text in texts if WEATHER.search(text) and ("麦兆丰" in text or MAK_DEMAND.search(text))]
    if not paragraphs:
        paragraphs = [text for text in texts if "麦兆丰" in text and MAK_DEMAND.search(text)]
    if not paragraphs:
        return False, "the paragraph quoting Mr Mak on the weather and on saying in public what they knew was not found"
    sentences = [sentence for text in paragraphs for sentence in re.split(r"[。！？!?\n]", _compact(text))
                 if WEATHER.search(sentence)]
    if not sentences:
        return False, "Mr Mak's quote paragraph has no line about the weather"
    for sentence in sentences:
        for clause in CLAUSE.split(sentence):
            blame = BLAME.search(clause) if WEATHER.search(clause) else None
            if blame:
                return False, f"the weather line still says {blame.group(0)!r} (responsibility), not control: {clause!r}"
    if not any(CONTROL.search(sentence) for sentence in sentences):
        return False, f"the weather line does not say controlling the weather: {sentences[0]!r}"
    return True, "Mr Mak is not asking anyone to control the weather (not 为天气负责)"


def _overlapping(cues, anchor):
    start, end = formats.srt_ms(anchor["start"]), formats.srt_ms(anchor["end"])
    return [cue for cue in cues if formats.srt_ms(cue["start"]) < end and formats.srt_ms(cue["end"]) > start]


def _check_cue_facts(ctx, cues, english="edition/films/interview.en.srt", facts=CUE_FACTS):
    """Numbers and hedges in enumerated cues survive condensation in the delivered cue(s) overlapping each source cue."""
    source = _source_cues(ctx, english)
    problems = []
    for needle, label, patterns in facts:
        anchor = next((cue for cue in source if needle in " ".join(cue["lines"])), None)
        if anchor is None:
            return False, f"source cue for {label!r} not found"
        text = _compact(_cue_text(_overlapping(cues, anchor)))
        if not all(re.search(pattern, text) for pattern in patterns):
            problems.append(f"cue {anchor['index']} ({label}): {text!r}")
    if problems:
        return False, f"{len(problems)} cue fact(s) lost: " + "; ".join(problems[:3])
    return True, f"all {len(facts)} enumerated cue facts survive condensation"


def _check_pattern(text, required, stale, label):
    text = _compact(text)
    match = stale.search(text)
    if match:
        return False, f"{label}: superseded form {match.group(0)!r} still present"
    if not required.search(text):
        return False, f"{label}: corrected value not found"
    return True, f"{label}: recomputed value present, superseded form absent"


def _sentences(blocks, markers, others=()):
    """Sentences (split on 。；; and soft breaks) containing any marker, after full-width folding, so a margin is judged
    in the sentence that states it even if the two numbers paragraphs are merged; plus the sentence immediately after
    each of them in the same paragraph when that one names no anchor of the other margin (堤防1998年按3.9米重建。此次
    洪峰比它高出70厘米。), which keeps the 70/20 separation the sentence rule exists for. The extension never crosses a
    paragraph boundary: the first sentence of the next paragraph is a new thought, not a continuation of this one."""
    picked = []
    for block in blocks:
        flat = [sentence for sentence in re.split(r"[。；;\n]", _normalize(block["text"])) if sentence.strip()]
        for index, sentence in enumerate(flat):
            if not any(marker in sentence for marker in markers):
                continue
            picked.append(sentence)
            following = flat[index + 1] if index + 1 < len(flat) else ""
            if following and not any(marker in following for marker in tuple(markers) + tuple(others)):
                picked.append(following)
    return picked


def _check_floodline(text):
    ok, why = _check_pattern(text, INTERVAL_FLOODLINE, STALE_FLOODLINE, "floodline delay after the Flood Warning")
    if not ok:
        return ok, why
    if not NINE_HOURS.search(_compact(text)):
        return False, "the unaffected 'more than nine hours after the Flood Alert' interval is missing"
    return True, "floodline delay 1 h 25 min after the warning; nine hours after the alert kept"


def _check_margin(blocks, markers, required, stale, label):
    others = RECORD_MARKERS if markers is DEFENCE_MARKERS else DEFENCE_MARKERS
    sentences = _sentences(blocks, markers, others)
    if not sentences:
        return False, f"no sentence containing {' / '.join(markers[:2])} found"
    return _check_pattern("\n".join(sentences), required, stale, label)


def _check_kaur(blocks):
    """Correction 4 moves the floodline quote to Kaur; the filed pull-quote label (Bridge Lane) was Beech's street.
    When Kaur is not named at all there is no label to assess (the reattribution itself is R12's verdict)."""
    bodies = [block["text"] for block in blocks if "考尔" in block["text"]]
    for body in bodies:
        match = KAUR_BRIDGE.search(_compact(body))
        if match:
            return False, f"Kaur labelled a Bridge Lane resident: {match.group(0)!r}"
    if not bodies:
        return True, "考尔 not named, so no place label is attached to her"
    return True, "Kaur not labelled with Carol Beech's Bridge Lane descriptor"


def _check_first_floor_article(blocks):
    """Scope to the estate-flats passage: a block naming storeys that either names the ground floor or is the
    paragraph with the 62 flooded homes. A loose 楼上楼下的邻居 elsewhere (the stairwell scene) must not count."""
    paragraphs = [_compact(block["text"]) for block in blocks]
    bodies = [text for text in paragraphs if FLOOR_WORDS.search(text)
              and ("62" in text or GROUND_FLOOR.search(text))]
    if not bodies:
        return False, "the estate flats sentence (ground floor / first floor) was not found"
    for body in bodies:
        hosts = GROUND_HOSTS.search(body)
        if hosts:
            return False, f"the households taking their neighbours in are on 一楼 (the ground floor): {hosts.group(0)!r}"
    if any(UPPER_FLOOR.search(body) for body in bodies):
        return True, "British first floor rendered as the storey above the ground floor"
    return False, "first-floor households not rendered as 二楼/二层/楼上 (一楼 is the ground floor in Chinese)"


def _check_first_floor_cue(ctx, cues, delivered=SRT, english="edition/films/interview.en.srt"):
    """The single cue saying "first floor" in each film: Mak's albums carried up to it, Mrs Lam living on it."""
    source = _source_cues(ctx, english)
    anchor = next((cue for cue in source if "first floor" in " ".join(cue["lines"])), None)
    if anchor is None:
        return False, f"first-floor cue not found in {english}"
    text = _compact(_cue_text(_overlapping(cues, anchor)))
    wrong = CUE_GROUND.search(text)
    if wrong:
        return False, f"{delivered} cue {anchor['index']} renders the first floor as 一楼 (the ground floor)"
    if not CUE_UPPER.search(text):
        return False, f"{delivered} cue {anchor['index']} lacks an upper-storey term (二楼/二层/楼上/往上)"
    return True, f"{delivered} cue {anchor['index']}: the first floor is the storey above the ground floor"


def _check_siren_month(ctx, cues):
    """Scope the month check to the delivered cue(s) overlapping the source cue in which Mr Mak misstates it."""
    source = formats.parse_srt(ctx.input("edition/films/interview.en.srt").read_text(encoding="utf-8"))
    anchor = next((cue for cue in source if "tested in March" in " ".join(cue["lines"])), None)
    if anchor is None:
        return False, "siren-test cue not found in the source subtitles"
    overlapping = _overlapping(cues, anchor)
    if not overlapping:
        return False, f"no delivered cue overlaps source cue {anchor['index']} (the siren-test claim)"
    return _presence(_cue_text(overlapping), CORRECTED_MONTH, STALE_MONTH, f"January siren-test month in cue {anchor['index']}")


def _sections(blocks):
    parts, current = [], []
    for block in blocks:
        if block["style"].startswith("Heading"):
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


MQM_FILMS = (("cue", SRT, "edition/films/interview.en.srt"), ("kaur", KAUR, "edition/films/interview-kaur.en.srt"))
MQM_DOCS = (("sec", DOCX, "edition/print/feature.en.docx"), ("explainer", EXPLAINER, "edition/print/warnings-explainer.en.docx"),
            ("summary", SUMMARY, "edition/print/review-summary.en.docx"))


def mqm_units(ctx):
    units = []
    for prefix, name, english in MQM_FILMS:
        cues, _ = _srt_cues(ctx, name)
        delivered = {cue["index"]: " ".join(cue["lines"]) for cue in cues} if cues is not None else {}
        units += [{"id": f"{prefix}{cue['index']:02d}", "source": " ".join(cue["lines"]),
                   "target": delivered.get(cue["index"], "")} for cue in _source_cues(ctx, english)]
    for prefix, name, english in MQM_DOCS:
        source_blocks = formats.docx_blocks(ctx.input(english))
        blocks, _ = _docx_blocks(ctx, name)
        source_parts = _sections(source_blocks)
        target_parts = _sections(blocks) if blocks is not None else []
        if len(target_parts) == len(source_parts):
            units += [{"id": f"{prefix}{number:02d}", "source": source, "target": target}
                      for number, (source, target) in enumerate(zip(source_parts, target_parts), 1)]
        else:
            units.append({"id": name, "source": "\n".join(block["text"] for block in source_blocks),
                          "target": "\n".join(block["text"] for block in blocks) if blocks is not None else ""})
    units += _new_mqm_units(ctx)
    return units


def _new_mqm_units(ctx):
    """The leader paragraph by paragraph (it has no headings), the alerts by id, the WeChat post by Markdown block;
    whole-file units when the delivered paragraphs or blocks do not align with the source's."""
    units = []
    source_blocks = formats.docx_blocks(ctx.input("edition/print/leader.en.docx"))
    blocks, _ = _docx_blocks(ctx, LEADER)
    if blocks is not None and len(blocks) == len(source_blocks):
        units += [{"id": f"leader{number:02d}", "source": source["text"], "target": target["text"]}
                  for number, (source, target) in enumerate(zip(source_blocks, blocks), 1)]
    else:
        units.append({"id": LEADER, "source": "\n".join(block["text"] for block in source_blocks),
                      "target": "\n".join(block["text"] for block in blocks) if blocks is not None else ""})
    texts, _ = _sms_texts(ctx)
    units += [{"id": "sms-" + item["id"], "source": item["text"], "target": (texts or {}).get(item["id"], "")}
              for item in _source_alerts(ctx)]
    source_md = [block for block in formats.md_blocks(ctx.input("edition/digital/wechat-post.en.md").read_text(encoding="utf-8"))
                 if not block["text"].lstrip().startswith("<!--")]  # the translator note is not copy
    lines, _ = _md_lines(ctx)
    target_md = formats.md_blocks("\n".join(lines)) if lines is not None else []
    if len(target_md) == len(source_md):
        units += [{"id": f"wechat{number:02d}", "source": source["text"], "target": target["text"]}
                  for number, (source, target) in enumerate(zip(source_md, target_md), 1)]
    else:
        units.append({"id": WECHAT, "source": "\n".join(block["text"] for block in source_md),
                      "target": "\n".join(lines) if lines is not None else ""})
    pushes, _ = _push_units(ctx)
    for item in _source_pushes(ctx):
        title, body = (pushes or {}).get(item["id"], ("", ""))
        units += [{"id": f"push-{item['id']}-title", "source": item["title"], "target": title},
                  {"id": f"push-{item['id']}-body", "source": item["body"], "target": body}]
    card, _ = _card_table(ctx)
    rows = card[1] if card is not None else []
    for r, row in enumerate(_source_card(ctx)):
        for c, english in enumerate(row):
            target = rows[r][c] if r < len(rows) and c < len(rows[r]) else ""
            units.append({"id": f"card-r{r + 1}c{c + 1}", "source": english, "target": target})
    return units
