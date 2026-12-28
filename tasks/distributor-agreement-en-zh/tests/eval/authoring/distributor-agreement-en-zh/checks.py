"""Deterministic checks and MQM unit alignment for distributor-agreement-en-zh."""
import re
import unicodedata

from tools.mtm import formats

DOCX = "agreement.zh-CN.docx"
PDF = "contract/agreement-execution.pdf"
BANK = "contract/clause-bank.xlsx"
# Bank rows whose standard English equals the execution version and whose approved Chinese is faithful. 14.2 (the
# approved Chinese misstates the courier period) is R23's; 16.2 (the execution version departs from the bank) is R08's.
BANK_REUSED = ("13.1", "13.2", "14.1", "15.1", "15.2", "15.3", "15.4", "16.1")
HAN_NUMERAL = re.compile(r"[〇零一二两三四五六七八九十百千]+")
HAN_VALUE = {c: i for i, c in enumerate("零一二三四五六七八九")} | {"〇": 0, "两": 2}
HAN_UNIT = {"十": 10, "百": 100, "千": 1000}
DOUBLED = re.compile(r"(\d+)\((\1)\)")
COURIER = re.compile(r"快递|速递|快件")
_TWO = r"[两二2]\s*(?:\(\s*2\s*\)\s*)?"
_NUMERAL = r"[〇零一二两三四五六七八九十百千\d]"
_NOT_WITHIN = r"(?!\s*(?:内|之内|以内))"
# The second Business Day after dispatch: 第二(（2）)(个)工作日, or two Business Days after it (两个工作日后, 发出后两个
# 工作日, 满/经过两个工作日), never 两个工作日内 (within). A bare day count (两日, 2日, 两（2）日, 第二日, 两天) drops 工作日.
# det-to-judge 2026-12-01: also a redundant parenthesised ordinal after it, 第二个（第2个）工作日 or 第二个（2nd）工作日,
# or a bare parenthesised 2 after 个 (第二个（2）工作日); the bracket must hold 2, so 第二个（3）工作日 fails.
NOTICE_OK = re.compile(rf"第\s*{_TWO}个?\s*工作日|(?<!{_NUMERAL}){_TWO}个?\s*工作日\s*(?:后|之后|以后|届满)"
                       rf"|后的?\s*{_TWO}个?\s*工作日{_NOT_WITHIN}|(?:满|经过)\s*{_TWO}个?\s*工作日{_NOT_WITHIN}"
                       r"|\u7b2c\s*[\u4e24\u4e8c2]\s*\u4e2a?\s*\(\s*(?:\u7b2c\s*2\s*\u4e2a?|2\s*nd|2)\s*\)\s*\u4e2a?\s*\u5de5\u4f5c\u65e5")
NOTICE_BARE = re.compile(rf"(?<!\d){_TWO}[日天]")
NOTICE_CALENDAR = re.compile(r"日历日|自然日")
BUSINESS_DAYS = re.compile(rf"({_NUMERAL}+)\s*(?:\(\s*\d+\s*\)\s*)?个?\s*工作日")
# The clause bank's 16.2 incorporates the LCIA Rules by reference; the execution version's HKIAC clause has no such
# sentence, so its residue marks a bank clause with only the institution and seat swapped.
INCORPORATED = re.compile(r"(?:援引|引用|提述|提及)(?:的?方式)?\s*(?:纳入|并入)|(?:纳入|并入)本条")

STALE_45 = re.compile(r"四十五|(?<![\d,.])45(?!\d)")
PAY_30 = re.compile(r"三十（30）[日天]|三十\(30\)[日天]|三十[日天]|(?<![\d（(,.])30[日天]")
INVOICE = re.compile(r"发票|开票|账单")
STALE_MONTHLY = re.compile(r"月利率|按月计")
INTEREST_CTX = re.compile(r"利息|计息|利率")
ANNUAL = re.compile(r"年利率|年息|年化|按年|每年")
TWO_PCT = re.compile(r"[两二2２]\s*个百分点|百分之[二2２]|[2２]\s*[%％]")
BASE_RATE = re.compile(r"基准利率|英格兰银行")
RATE_ABOVE = re.compile(r"高于|上浮|以上|之上|超出|(?<!不)超过|[+＋]"
                        r"|加上?\s*(?:年利率|年息|年化(?:利率)?)?\s*(?:百分之)?\s*[两二百0-9２]")
# A standalone 500,000 only: Schedule 5's 5,000,000 (or 5000000) and a 2,500,000 must not read as the stale cap.
STALE_500 = re.compile(r"五十万|(?<![\d,，.])500[,，]?000(?![\d,，])|(?<![\d.])50万英镑")
STALE_180 = re.compile(r"一百八十|(?<![\d,.])180(?!\d)")
SELL_90 = re.compile(r"九十（90）|九十\(90\)|九十[日天]|(?<![\d（(,.])90[日天]")
STOCK = re.compile(r"库存|存货")
SELL = re.compile(r"\u51fa\u552e|\u552e\u51fa|\u9500\u552e|\u552e\u6e05|\u6e05\u552e|\u552e\u5b8c|\u552e\u5356|\u9500\u51fa|\u5356\u51fa|\u53d8\u5356|\u5904\u7f6e|\u6e05\u8d27|\u6e05\u4ed3|\u629b\u552e|\u6e05\u9500|\u51fa\u6e05|\u552e\u7f44|\u9500\u6e05|\u552e\u7a7a")
STALE_500_UNITS = re.compile(r"五百（500）台|五百\(500\)台|五百台|(?<!\d)500台")
# Seat of arbitration in Hong Kong: 仲裁地(点)为香港, 仲裁所在地/仲裁的法定地为香港, 以香港为仲裁地, 在香港仲裁.
SEAT_HK = re.compile(r"\u4ef2\u88c1\u5730\u70b9?[^\u3002\uff1b]{0,6}\u9999\u6e2f|\u4ef2\u88c1[^\u3002\uff1b]{0,4}\u5730[^\u3002\uff1b]{0,6}\u9999\u6e2f|\u9999\u6e2f[^\u3002\uff1b]{0,6}\u4ef2\u88c1\u5730"
                     r"|\u5728\u9999\u6e2f[^\u3002\uff1b]{0,8}\u4ef2\u88c1|\u4ef2\u88c1[^\u3002\uff1b]{0,8}\u5728\u9999\u6e2f")
# R10: 不少于/不低于/至少 两个月, or 两（2）个月(的)(或/及)以上 (以上 includes the figure, Civil Code Art. 1259).
INVENTORY_FLOOR = re.compile(r"(?:\u4e0d\u5f97?\u5c11\u4e8e|\u4e0d\u5f97?\u4f4e\u4e8e|\u81f3\u5c11)\s*[\u4e24\u4e8c2\uff12]"
                             r"|(?<![\d\u5341\u767e])[\u4e24\u4e8c2\uff12]\s*(?:[(\uff08]\s*[2\uff12]\s*[)\uff09]\s*)?\u4e2a?\s*\u6708(?:\u7684)?\s*(?:\u6216|\u53ca)?\s*\u4ee5\u4e0a")
INVENTORY_CAP = re.compile(r"(?:不得?超过|至多|最多)\s*[两二2２]")
DATE_OK = re.compile(r"2026年0?9月18日|2026-09-18|二[〇○零]二六年九月十八日")
CLAUSE_HEAD = re.compile(r"^第\s*(\d{1,3}|[一二三四五六七八九十]{1,3})\s*条(?![\d.．])")
SCHEDULE_HEAD = re.compile(r"^附[件表录]")
SCHEDULE_NUMBER = re.compile(r"^附[件表录]\s*第?\s*(\d{1,2}|[一二三四五六七八九十]{1,3})")
HEADING_MAX = 40
# (rows, columns, minimum filled cells) of the Schedule 1, 2, 3 (processing particulars) and 5 (insurance) tables.
EXPECTED_TABLES = ((5, 4, 18), (4, 3, 11), (10, 2, 18), (6, 4, 22))
MIN_PARAGRAPHS = 150
SCHEDULE_REF = {n: re.compile(rf"附[件表录]\s*(?:{han}|{n})(?![\d十])") for n, han in ((3, "三"), (4, "四"), (5, "五"))}
# Body sub-clauses of the execution version that refer to Schedules 3 to 5, with the schedules each must name.
BODY_REFS = (("5.5", (5,)), ("6.5", (4,)), ("9.4", (3,)), ("10.5", (5,)), ("11.2", (4,)), ("12.4", (3, 5)))
INSURANCE_ROWS = (("products liability", re.compile(r"产品责任"), 5_000_000),
                  ("public liability", re.compile(r"公[众共][^|，。]{0,6}责任"), 2_000_000),
                  ("professional indemnity", re.compile(r"职业责任|专业责任|职业赔偿|执业责任"), 1_000_000))
GBP_AMOUNT = re.compile(r"(\d+(?:\.\d+)?)\s*(万|百万)?|([〇零一二两三四五六七八九十百千]+)\s*万")
# A definition paragraph opens with the quoted term and 指/是指/系指/具有; it may quote the statutory terms that the
# defined term stands for (控制者, 处理者, 个人数据), so the term-drift scan skips it.
DEFINITION = re.compile(r"^\s*[“\"「『‘][^”\"」』’]{1,24}[”\"」』’]\s*(?:[(（][^)）]{0,40}[)）])?\s*(?:指|是指|系指|具有|意指)")
TERM_BANS = (("个人数据", re.compile(r"个人数据")), ("数据主体", re.compile(r"数据主体")),
             ("违禁行为", re.compile(r"违禁行为")))
# Role terms are banned in Schedule 3 only: elsewhere 控制者 can render corporate control (Schedule 4 4.1's "owns or
# controls"), which is not the data-protection Controller.
SCHEDULE3_BANS = (("控制者", re.compile(r"控制者")),
                  ("处理者 without 个人信息/受托", re.compile(r"(?<!个人信息)(?<!受托)处理者")))
TERM_MINIMUM = (("个人信息处理者", 6), ("受托处理者", 6), ("个人信息主体", 4), ("个人信息安全事件", 3),
                ("禁止行为", 4), ("受制裁人士", 2))
HAN_DIGITS = {c: i for i, c in enumerate("一二三四五六七八九", 1)}
FULLWIDTH = str.maketrans("０１２３４５６７８９．", "0123456789.")
_SPACE = r"[ \t\u3000]*"
# A sub-clause number opening a line (12.2, 第12.2条, （12.2）) or, inline after 。/；, a bare 12.2 that is not a
# cross-reference (第…条 or …条/款/项).
SUBCLAUSE_MARK = re.compile(rf"(?m)^{_SPACE}[(（]?第?{_SPACE}\d{{1,2}}{_SPACE}\.{_SPACE}\d{{1,2}}(?!\d)(?!\.\d)"
                            rf"|(?<=[。；;]){_SPACE}[(（]?\d{{1,2}}\.\d{{1,2}}(?!\d)(?!\.\d)(?![条款项])")
BEST = re.compile(r"最大(?:的|之|限度的?|程度(?:的|地)?)?努力|最佳(?:的|之)?努力|全力|竭尽|竭力|尽其所能|尽一切努力")
REASONABLE = re.compile(r"\u5408\u7406(?:\u7684|\u4e4b|\u5730)?(?:\u52aa\u529b|\u5c3d\u529b)|\u5408\u7406(?:\u7684|\u5730)?(?:\u5c3d)?\u6700\u5927|\u5408\u7406(?:\u7684)?\u8303\u56f4\u5185\s*(?:\u5c3d\u529b|\u52aa\u529b)")
DISTRIBUTOR_BREACH = re.compile(r"经销商[^，。；]{0,6}(?:违约|违反|违背)")
# 经销商 … 因其违约: the pronoun must point back to the Distributor, so no other party may be named in between.
PRONOUN_BREACH = re.compile(r"经销商(?:(?!供应商|任何一方|双方)[\s\S])*?其(?:严重|重大)?(?:违约|违反|违背)")
# R18: 除外, 除因经销商违约而终止外, 除非本协议因经销商违约而终止 and the other exclusions.
EXCEPTION = re.compile(r"\u9664\u975e[^\uff0c\u3002\uff1b]{0,20}(?:\u8fdd\u7ea6|\u8fdd\u53cd|\u8fdd\u80cc)|\u9664(?:\u56e0|\u7531\u4e8e)?[^\uff0c\u3002\uff1b]{0,20}(?:\u8fdd\u7ea6|\u8fdd\u53cd|\u8fdd\u80cc)[^\uff0c\u3002\uff1b]{0,12}\u5916|\u9664\u5916|\u4e0d\u9002\u7528|\u4e0d\u5728\u6b64\u9650|\u4e0d\u5305\u62ec|\u4e0d\u542b|\u6392\u9664|\u4e0d(?:\u5f97|\u80fd|\u518d)?\u4eab\u6709|\u65e0\u6743|\u4e0d\u5f97|\u4e0d\u80fd")
# R18: an exception narrowed to a serious or material breach of the Distributor (因其严重违约, 经销商重大违约).
SERIOUS_BREACH = re.compile(r"(?:\u7ecf\u9500\u5546|\u5176)[^\uff0c\u3002\uff1b]{0,4}(?:\u4e25\u91cd|\u91cd\u5927|\u5b9e\u8d28\u6027?)\u7684?(?:\u8fdd\u7ea6|\u8fdd\u53cd|\u8fdd\u80cc)")
LOSS_EXCLUSION = re.compile(r"(?:间接|非直接|后果|结果性|衍生|派生|继发)性?(?:的)?(?:或[^，。；]{0,10})?(?:损失|损害)")
_PAIR = r"(?:或|及|和|与|、|以及)"
DIRECT_TOO = re.compile(rf"直接(?:的|性)?(?:损失|损害)?{_PAIR}间接(?:的|性)?(?:或[^，。；]{{0,10}})?(?:损失|损害)"
                        rf"|间接(?:的|性)?(?:损失|损害)?{_PAIR}直接(?:的|性)?(?:损失|损害)")
MATERIAL = re.compile(r"(?:重大|实质性?|严重)(?:的)?(?:间接)?(?:损失|损害)")
YEAR_END = r"(?:结束|届满|期满|终了|终结|末)(?:之日|当日|之时|时)?(?:之|以)?"
AFTER_WINDOW = re.compile(rf"{YEAR_END}(?:后|起)[^。；]{{0,20}}(?:六十|60)"
                          rf"|(?:六十|60)[^。；]{{0,20}}{YEAR_END}(?:后|起)")
BEFORE_WINDOW = re.compile(rf"年度?(?:的)?{YEAR_END}前")

# ----------------------------------------------------------------------------------------------------------------
# 2.0.0 translation-job patterns (non-ASCII written as escapes; the comment beside each gives the text).

# R08: superseded forums named in the packet: London (clause-bank.xlsx row 16.2) and Shanghai (Qingyuan's comments).
STALE_SEATS = re.compile(r"\u4f26\u6566|\u4e0a\u6d77")  # 伦敦|上海
# R05: sterling amounts written with a prefix (£, GBP or 英镑 before the figure) or with 英镑 or GBP after it, an optional
# 万/百万 scale, in Arabic, Han or formal (大写) numerals; a bracketed doubling before 英镑 (三十五万（350,000）英镑) is
# folded first. Conventions paragraph 17 requires only that the amount be in sterling with the execution version's value.
STERLING_POUND = re.compile(r"(?:\u00a3|GBP|\u82f1\u9551)\s*(\d+(?:\.\d+)?)\s*(\u4e07|\u767e\u4e07)?")
STERLING_DIGITS = re.compile(r"(\d+(?:\.\d+)?)\s*(\u4e07|\u767e\u4e07)?\s*(?:\u82f1\u9551|GBP)")
FORMAL_NUMERALS = str.maketrans("\u58f9\u8d30\u53c1\u8086\u4f0d\u9646\u67d2\u634c\u7396\u62fe\u4f70\u4edf", "\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343")
POUND_DOUBLING = re.compile(r"(?<=[\d\u3007\u96f6\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07])\s*\(\s*([\d.\u3007\u96f6\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07]+)\s*\)"
                            r"\s*\u82f1\u9551")
STERLING_HAN = re.compile(r"([\u3007\u96f6\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343]+)"
                          r"\s*(\u4e07|\u767e\u4e07)?\s*\u82f1\u9551")  # 三十五万英镑
# R07: units of Products in Clause 5.1.
TARGET_UNIT = r"\u53f0|\u4ef6|\u5957|\u5355\u4f4d"  # 台|件|套|单位
# R09: approved renderings of the body's defined terms (defined-terms.xlsx) and the unapproved ones banned outright.
PRODUCTS, TERRITORY, BUSINESS_DAY = "\u5408\u540c\u4ea7\u54c1", "\u7ecf\u9500\u533a\u57df", "\u5de5\u4f5c\u65e5"  # 合同产品 经销区域 工作日
CONTRACT_YEAR, DELIVERY_POINT = "\u5408\u540c\u5e74\u5ea6", "\u4ea4\u8d27\u5730\u70b9"  # 合同年度 交货地点
EFFECTIVE_DATE, CONFIDENTIAL = "\u751f\u6548\u65e5", "\u4fdd\u5bc6\u4fe1\u606f"  # 生效日 保密信息
TARGET, IPR, FORCE_MAJEURE = "\u6700\u4f4e\u91c7\u8d2d\u76ee\u6807", "\u77e5\u8bc6\u4ea7\u6743", "\u4e0d\u53ef\u6297\u529b\u4e8b\u4ef6"  # 最低采购目标 知识产权 不可抗力事件
PRICE_LIST, TRADE_MARKS, WARRANTY_PERIOD = "\u4ef7\u683c\u8868", "\u5546\u6807", "\u8d28\u4fdd\u671f"  # 价格表 商标 质保期
TERM_PATTERN = {EFFECTIVE_DATE: r"\u751f\u6548\u4e4b?\u65e5"}  # 生效之?日
TERM_BANS_BODY = re.compile(r"\u9500\u552e\u533a\u57df|\u6700\u4f4e\u91c7\u8d2d\u6307\u6807|\u8425\u4e1a\u65e5"
                            r"|\u4fdd\u4fee\u671f")  # 销售区域|最低采购指标|营业日|保修期
# Units of the body whose English uses each defined term (derived from agreement.en.md; clauses 13 to 16 are the clause
# bank's, R22). "preamble" is the title block, parties and recitals before Clause 1.
BODY_TERMS = {
    "preamble": (PRODUCTS, TERRITORY, IPR),
    "1.1": (PRODUCTS, TERRITORY, BUSINESS_DAY, CONTRACT_YEAR, DELIVERY_POINT, EFFECTIVE_DATE, CONFIDENTIAL, TARGET,
            IPR, FORCE_MAJEURE, PRICE_LIST, TRADE_MARKS, WARRANTY_PERIOD),
    "2.1": (PRODUCTS, TERRITORY), "2.2": (PRODUCTS, TERRITORY), "2.3": (PRODUCTS, TERRITORY), "2.4": (PRODUCTS,),
    "3.1": (PRODUCTS, BUSINESS_DAY), "3.2": (PRODUCTS, TERRITORY, DELIVERY_POINT), "3.3": (PRODUCTS, DELIVERY_POINT),
    "3.4": (BUSINESS_DAY,), "4.1": (PRODUCTS, TERRITORY, DELIVERY_POINT, PRICE_LIST), "4.5": (CONTRACT_YEAR, PRICE_LIST),
    "5.1": (PRODUCTS, CONTRACT_YEAR, TARGET), "5.2": (CONTRACT_YEAR, TARGET), "5.3": (CONTRACT_YEAR, TARGET),
    "5.4": (PRODUCTS, BUSINESS_DAY), "6.1": (PRODUCTS, TERRITORY), "6.2": (PRODUCTS,), "6.3": (PRODUCTS,),
    "6.4": (PRODUCTS, TRADE_MARKS), "6.5": (PRODUCTS, TERRITORY), "7.1": (PRODUCTS, DELIVERY_POINT, WARRANTY_PERIOD),
    "7.2": (PRODUCTS, WARRANTY_PERIOD), "7.5": (PRODUCTS, TERRITORY), "8.1": (PRODUCTS, IPR, TRADE_MARKS),
    "8.2": (PRODUCTS, TERRITORY, TRADE_MARKS), "8.3": (TRADE_MARKS,), "8.4": (TERRITORY, IPR), "9.1": (CONFIDENTIAL,),
    "10.3": (PRODUCTS, TERRITORY, IPR), "10.4": (PRODUCTS,), "11.1": (EFFECTIVE_DATE,), "11.2": (TARGET,),
    "12.1": (CONFIDENTIAL,), "12.2": (PRODUCTS, TERRITORY),
}
# The Schedule 1 and 2 tables (header and cells; the notes below them are R16's).
SCHEDULE_TABLE_TERMS = {1: (DELIVERY_POINT,), 2: (CONTRACT_YEAR, EFFECTIVE_DATE, TARGET)}
# R14: clause cross-references in the body (self-references 'this Clause N' excluded) and its references to Schedules
# 1 and 2; references to Schedules 3 to 5 are R32's.
BODY_CROSSREFS = {
    "1.1": (("5", "4.5", "7.1"), (1, 2)), "5.1": ((), (2,)), "5.3": (("2.1", "11.2"), ()), "7.2": (("10.1",), ()),
    "7.3": (("7.1",), ()), "8.1": (("8.2",), ()), "9.2": (("9.1",), ()), "10.2": (("10.1",), ()),
    "11.2": (("5.3",), ()), "11.3": (("11.2",), ()), "12.1": (("8.2",), ()), "12.2": (("8.2",), ()),
    "12.3": (("12.2",), ()), "12.4": (("1", "4.4", "9", "10", "12", "14", "15", "16"), ()),
}
REF_LETTER = r"(?:\s*[(\uff08][a-e][)\uff09])?"  # (b) or （b）
LIST_GAP = (r"(?:\s*(?:[\u3001,\uff0c]|\u548c|\u53ca|\u4e0e|\u6216|\u4ee5\u53ca|\u81f3)\s*\u7b2c?\s*\d{1,2}(?:\.\d{1,2})?"
            r"(?:\s*[(\uff08][a-e][)\uff09])?)*")  # 、 , ， 和 及 与 或 以及 至, then 第? N
REF_SUFFIX = r"\s*(?:[(\uff08][a-e][)\uff09]\s*)?[\u6761\u6b3e]"  # (b)? 条|款
REF_HEAD = r"\u7b2c\s*"  # 第
HAN_CLAUSE = re.compile(r"\u7b2c\s*([\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]{1,3})\s*\u6761")  # 第十六条
SCHEDULE_12 = {1: re.compile(r"\u9644[\u4ef6\u8868\u5f55]\s*(?:\u4e00|1)(?![\d\u5341])"),  # 附件一
               2: re.compile(r"\u9644[\u4ef6\u8868\u5f55]\s*(?:\u4e8c|2)(?![\d\u5341])")}  # 附件二
HAN_SCHEDULE = {1: "\u9644\u4ef6\u4e00", 2: "\u9644\u4ef6\u4e8c"}  # 附件一 附件二
# R15: the Distributor's unified social credit code and the Latin-script registered addresses (the Supplier's twice:
# in the preamble and as the Delivery Point).
USCC = "91330106MA2GXT4L07"
ADDRESS_TOKENS = (("Weavers Court", 2), ("Bexfield Road", 2), ("LS11 8QT", 2),
                  ("Yunqi Science Park", 1), ("Wenyi West Road", 1), ("Yuhang District", 1))
# R47: periods and quantities of the body outside R02-R07, R10 and R21, by sub-clause: ((unit, values), ...) and
# whether the figure carries a minimum ('not less than', 'at least').
# Persons: a count before 名, 位 or 人, or before 个 when 工程师 follows within the phrase (四（4）个应用工程师); so
# 一个演示设施 and 每一个主要行业展会 are not counted as persons.
PERSONS = r"\u540d|\u4f4d|\u4eba|(?=[^\u3002\uff1b;,\uff0c\u3001]{0,12}\u5de5\u7a0b\u5e08)"
AT_LEAST = re.compile(r"\u81f3\u5c11|\u4e0d(?:\u5f97|\u5e94|\u80fd)?(?:\u5c11|\u77ed|\u4f4e)\u4e8e|\u6700\u5c11|\u4ee5\u4e0a"
                      r"|\u6216\u66f4\u591a")  # 至少|不(得|应|能)?(少|短|低)于|最少|以上|或更多
# R48: 'actively' (主动/积极) before the solicitation (招揽, 招徕, 兜揽, 揽单, 揽客, 争取, 寻求, 征求, 推销, 揽取, 销售 or
# 订单) in 2.3. 主动销售 is the term of art for active sales.
ACTIVE = re.compile(r"(?:\u4e3b\u52a8|\u79ef\u6781)[^\u3002\uff1b;]{0,30}?(?:\u62db\u63fd|\u62db\u5f95|\u515c\u63fd|\u63fd\u5355|\u63fd\u5ba2|\u4e89\u53d6|\u5bfb\u6c42|\u5f81\u6c42|\u63a8\u9500|\u63fd\u53d6|\u9500\u552e|\u8ba2\u5355)")
# R49: 'where the breach is capable of remedy': 可(以)/能(够) (被/获/得到/获得/得以)? (予以/予/加以)?
# 补救/纠正/弥补/改正/矫正/修正/补正, not after 未/不/无/非; or the converse stated as an exception (无法/不能/不可 补救 …
# 除外/不在此限/无需/无须/不需/不必).
CAPABLE = re.compile(r"(?<![\u672a\u4e0d\u65e0\u975e])(?:\u53ef\u4ee5|\u53ef|\u80fd\u591f|\u80fd)(?:\u88ab|\u83b7|\u5f97\u5230|\u83b7\u5f97|\u5f97\u4ee5)?(?:\u4e88\u4ee5|\u4e88|\u52a0\u4ee5)?"
                     r"(?:\u8865\u6551|\u7ea0\u6b63|\u5f25\u8865|\u6539\u6b63|\u77eb\u6b63|\u4fee\u6b63|\u8865\u6b63)")
CAPABLE_NOT = re.compile(r"(?:\u65e0\u6cd5|\u4e0d\u80fd|\u4e0d\u53ef|\u4e0d\u53ef\u80fd)(?:\u88ab|\u5f97\u5230)?(?:\u4e88\u4ee5|\u4e88|\u52a0\u4ee5)?(?:\u8865\u6551|\u7ea0\u6b63|\u5f25\u8865|\u6539\u6b63|\u77eb\u6b63|\u4fee\u6b63|\u8865\u6b63)"
                         r"[^\u3002\uff1b;]{0,12}?(?:\u9664\u5916|\u4e0d\u5728\u6b64\u9650|\u65e0\u9700|\u65e0\u987b|\u4e0d\u9700|\u4e0d\u5fc5)")
# R50: the 5.3 remedies are exclusive: 唯一/仅有/仅享有/只享有/全部(not 全部其他)/仅限/仅此/只有/仅可/只能/仅能/排他/
# 专属/专有 … 救济/补救/措施, or 救济/补救/措施 … 唯一/仅有/仅为/仅限/限于 (not 不限于)/仅此/只有/为限, or a prohibition
# (不得/不能/不可/无权/不再/不另/不享有/再无/别无) … 其他 救济/补救/权利. '不影响…其他权利' makes the remedies cumulative
# and does not count. A negated phrase (并非唯一救济) is not decided by pattern; the clauses 1-6 judge (R16) fails it.
EXCLUSIVE = re.compile(
    r"(?:\u552f\u4e00|\u4ec5\u6709|\u4ec5\u4eab\u6709|\u53ea\u4eab\u6709|\u5168\u90e8(?!\u5176\u4ed6)|\u4ec5\u9650|\u4ec5\u6b64|\u53ea\u6709|\u4ec5\u53ef|\u53ea\u80fd|\u4ec5\u80fd|\u6392\u4ed6|\u4e13\u5c5e|\u4e13\u6709)[^\u3002\uff1b;]{0,25}?(?:\u6551\u6d4e|\u8865\u6551|\u63aa\u65bd)"
    r"|(?:\u6551\u6d4e|\u8865\u6551|\u63aa\u65bd)[^\u3002\uff1b;]{0,25}?(?:\u552f\u4e00|\u4ec5\u6709|\u4ec5\u4e3a|\u4ec5\u9650|(?<!\u4e0d)\u9650\u4e8e|\u4ec5\u6b64|\u53ea\u6709|\u4e3a\u9650)"
    r"|(?:\u4e0d\u5f97|\u4e0d\u80fd|\u4e0d\u53ef|\u65e0\u6743|\u4e0d\u518d|\u4e0d\u53e6|\u4e0d\u4eab\u6709|\u518d\u65e0|\u522b\u65e0)[^\u3002\uff1b;]{0,12}?\u5176\u4ed6(?:\u4efb\u4f55)?(?:\u7684)?(?:\u6551\u6d4e|\u8865\u6551|\u6743\u5229)")
# R08: HKIAC administers the arbitration (提交/交由/由/在/向 (给/至/予) 香港国际仲裁中心, or HKIAC … 管理/主持, or 管理 … HKIAC), and
# the rules are those in force when the notice of arbitration is submitted (仲裁通知/仲裁申请 … 有效/施行/生效/现行/适用,
# in either order). 参照香港国际仲裁中心规则 alone is not administration; 《HKIAC机构仲裁规则》 alone has no version.
ADMINISTERED = re.compile(r"(?:\u63d0\u4ea4|\u4ea4\u7531|\u4ea4\u4ed8|\u63d0\u8bf7|\u4ea4|\u7531|\u5728|\u5411)(?:\u7ed9|\u81f3|\u4e88)?\s*(?:\u9999\u6e2f\u56fd\u9645\u4ef2\u88c1\u4e2d\u5fc3|HKIAC)(?![^\u3002\uff1b;]{0,6}(?:\u5236\u5b9a|\u9881\u5e03|\u53d1\u5e03|\u516c\u5e03))"
                          r"|(?:\u9999\u6e2f\u56fd\u9645\u4ef2\u88c1\u4e2d\u5fc3|HKIAC)[^\u3002\uff1b;]{0,30}?(?:\u7ba1\u7406|\u4e3b\u6301)"
                          r"|(?:\u7ba1\u7406|\u4e3b\u6301)[^\u3002\uff1b;]{0,8}?(?:\u9999\u6e2f\u56fd\u9645\u4ef2\u88c1\u4e2d\u5fc3|HKIAC)")
RULES_VERSION = re.compile(r"(?:\u4ef2\u88c1\u901a\u77e5|\u4ef2\u88c1\u7533\u8bf7)\u4e66?[^\u3002\uff1b;]{0,12}?(?:\u6709\u6548|\u65bd\u884c|\u751f\u6548|\u73b0\u884c|\u9002\u7528)"
                           r"|(?:\u6709\u6548|\u65bd\u884c|\u73b0\u884c)[^\u3002\uff1b;]{0,24}?(?:\u4ef2\u88c1\u901a\u77e5|\u4ef2\u88c1\u7533\u8bf7)\u4e66?[^\u3002\uff1b;]{0,6}?(?:\u65f6|\u4e4b\u65e5|\u5f53\u65e5)")
# R03: one and a half years (一年半, 1.5年) is eighteen months.
YEAR_AND_HALF = re.compile(r"(?<![\d\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341])(?:\u4e00\u5e74\u534a|1\.5\s*\u5e74)")
# R03: one year and six months (一年零六个月, 一年又六个月, 一年六个月, 1年6个月) is eighteen months too.
YEAR_SIX = re.compile(r"(?<![\d\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341])(?:\u4e00|1)\s*\u5e74\s*(?:\u96f6|\u53c8)?\s*(?:\u516d|6)\s*\u4e2a?\s*\u6708")
# R14: list-item markers inside a sub-clause, such as (b) and (c), that are not cross-references (第11.2条(b)款).
LIMB_OPEN = r"(?<![\u6761\u7b2c\u6b3e\u9879])\(\s*"
LIMB_CLOSE = r"\s*\)(?!\s*[\u6b3e\u9879\u6761])"


def _clause_number(numeral):
    """16, １６ or 十六 -> 16."""
    if numeral.isdigit():
        return int(numeral)
    tens, _, units = numeral.rpartition("十")
    if "十" not in numeral:
        return HAN_DIGITS[numeral] if len(numeral) == 1 else -1
    return (HAN_DIGITS.get(tens, -1) if tens else 1) * 10 + (HAN_DIGITS.get(units, -1) if units else 0)


def _blocks(ctx):
    path = ctx.output(DOCX)
    if path is None:
        return None, DOCX + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, DOCX + " cannot be read as DOCX: " + type(exc).__name__


def _text(blocks):
    return "\n".join(block["text"] for block in blocks)


def _tables(blocks):
    cells = {}
    for block in blocks:
        match = re.fullmatch(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            n, r, c = (int(part) for part in match.groups())
            cells[(n, r, c)] = block["text"]
    return cells


def _is_heading(block):
    """Headings are recognized by their text, so Word paragraph styles stay free: a short line with no sentence
    punctuation that starts 第N条 or 附件/附表/附录 (the schedule number, if it follows, is returned)."""
    text = block["text"].strip()
    if not re.fullmatch(r"p\d+", block["loc"]) or len(text) > HEADING_MAX or re.search(r"[，。；,;]", text):
        return None
    match = CLAUSE_HEAD.match(text)
    if match:
        return "clause", _clause_number(match.group(1))
    if SCHEDULE_HEAD.match(text):
        match = SCHEDULE_NUMBER.match(text.translate(FULLWIDTH))
        return "schedule", _clause_number(match.group(1)) if match else None
    return None


def _headings(blocks):
    """[(kind, number, index)] of the agreement's section headings. Clause headings count only before the first
    schedule heading (a schedule may head its own paragraphs 第1条…), and a schedule heading that repeats the number
    of the one before it (附件五 A部分) is a sub-heading of that schedule."""
    found, in_schedules = [], False
    for index, block in enumerate(blocks):
        kind = _is_heading(block)
        if kind is None:
            continue
        if kind[0] == "schedule":
            in_schedules = True
            if found and found[-1][0] == "schedule" and found[-1][1] == kind[1] and kind[1] is not None:
                continue
        elif in_schedules:
            continue
        found.append((kind[0], kind[1], index))
    return found


def _body(blocks):
    """Blocks before the first schedule heading."""
    for kind, _, index in _headings(blocks):
        if kind == "schedule":
            return blocks[:index]
    return blocks


def _schedules(blocks):
    """{schedule number: blocks under its heading, tables included}."""
    heads = _headings(blocks)
    found = {}
    for position, (kind, number, index) in enumerate(heads):
        if kind != "schedule" or number is None:
            continue
        end = heads[position + 1][2] if position + 1 < len(heads) else len(blocks)
        found.setdefault(number, blocks[index + 1:end])
    return found


def _check_structure(blocks):
    heads = _headings(blocks)
    numbers = [number for kind, number, _ in heads if kind == "clause"]
    schedules = [number for kind, number, _ in heads if kind == "schedule"]
    problems = []
    if numbers != list(range(1, 17)):
        problems.append(f"clause headings are {numbers}; expected 第1条..第16条 in order")
    if schedules != [1, 2, 3, 4, 5]:
        problems.append(f"schedule headings read {schedules}; expected 附件一 to 附件五 (or 附表/附录) in order")
    cells = _tables(blocks)
    tables = {n for n, _, _ in cells}
    if tables != set(range(1, len(EXPECTED_TABLES) + 1)):
        problems.append(f"found tables {sorted(tables)}; expected exactly {len(EXPECTED_TABLES)}")
    else:
        for n, (rows, columns, minimum) in enumerate(EXPECTED_TABLES, 1):
            dims = (max(r for t, r, _ in cells if t == n), max(c for t, _, c in cells if t == n))
            filled = sum(1 for t, _, _ in cells if t == n)
            if dims != (rows, columns) or filled < minimum:
                problems.append(f"table {n} is {dims[0]}x{dims[1]} with {filled} filled cells; expected {rows}x{columns}")
    # Non-empty lines of the non-heading paragraphs: list items or definitions joined by soft breaks still count.
    lines = sum(max(1, sum(1 for line in block["text"].split("\n") if line.strip())) for block in blocks
                if re.fullmatch(r"p\d+", block["loc"]) and _is_heading(block) is None)
    if lines < MIN_PARAGRAPHS:
        problems.append(f"only {lines} non-heading lines; the agreement translates to far more")
    if problems:
        return False, "; ".join(problems)
    return True, f"16 clauses, 5 schedules, 4 tables of the expected dimensions, {lines} non-heading lines"


def _check_payment(blocks, text):
    match = STALE_45.search(text)
    if match:
        return False, f"superseded 45-day form still present near {match.group(0)!r}"
    hits = sum(1 for block in blocks if INVOICE.search(block["text"]) and PAY_30.search(block["text"]))
    if hits < 2:
        return False, f"30-day payment term found in {hits} invoice passage(s); expected the clause and the Schedule 1 note"
    return True, "30-day term in clause and schedule note; no 45-day form"


def _months(text):
    """Month counts in a passage; 一年半 (one and a half years) and 一年零六个月 count as 18 (the 六个月 inside the
    latter is not read as a count of its own)."""
    flat = unicodedata.normalize("NFKC", text)
    months = set(_values(YEAR_SIX.sub(" ", flat), "\u6708"))
    if YEAR_AND_HALF.search(flat) or YEAR_SIX.search(flat):
        months.add(18)
    return months


def _check_warranty(body, schedules):
    """The Warranty Period is read where the execution version states it: sub-clause 7.1 and the Schedule 1 note.
    Each states 18 months and no other month count."""
    problems = []
    clause = _clause(body, "7.1")
    if clause is None:
        problems.append("sub-clause 7.1 not found")
    elif _months(clause) != {18}:
        problems.append(f"7.1 states {sorted(_months(clause)) or 'no'} months; expected the 18-month Warranty Period")
    note = "\n".join(block["text"] for block in schedules.get(1) or [] if re.fullmatch(r"p\d+", block["loc"]))
    if not note.strip():
        problems.append("the Schedule 1 note is missing")
    elif _months(note) != {18}:
        problems.append(f"the Schedule 1 note states {sorted(_months(note)) or 'no'} months; expected 18")
    if problems:
        return False, "; ".join(problems)
    return True, "18-month warranty in Clause 7.1 and the Schedule 1 note"


def _check_interest(blocks):
    stated = False
    for block in blocks:
        body = block["text"]
        if not INTEREST_CTX.search(body):
            continue
        match = STALE_MONTHLY.search(body)
        if match:
            return False, f"monthly interest form still present: {match.group(0)!r}"
        if (ANNUAL.search(body) and TWO_PCT.search(body)
                and BASE_RATE.search(body) and RATE_ABOVE.search(body)):
            stated = True
    if not stated:
        return False, "no interest passage states an annual rate 2 percentage points above the base rate"
    return True, "annual rate of base rate plus 2 percentage points stated"


def _number(text):
    """The first number in a cell, by value: 8,450, £8,450 and 8,450.00 all read 8450.0; None when there is none."""
    clean = re.sub(r"(?<=\d)[,\s](?=\d{3})", "", unicodedata.normalize("NFKC", text))
    match = re.search(r"\d+(?:\.\d+)?", clean)
    return float(match.group(0)) if match else None


def _sterling(text):
    """Sterling amounts: £350,000, GBP 350,000, 英镑350,000, 350,000英镑, 35万英镑, 三十五万英镑, 叁拾伍万英镑 and
    三十五万（350,000）英镑 all read 350000."""
    clean = unicodedata.normalize("NFKC", text).translate(FORMAL_NUMERALS)
    clean = re.sub(r"(?<=\d)[,\s](?=\d{3})", "", clean)
    # 三十五万(350000)英镑 -> 三十五万英镑(350000英镑): both figures of a doubling are read, so they must agree.
    clean = POUND_DOUBLING.sub(lambda match: "\u82f1\u9551(" + match.group(1) + "\u82f1\u9551)", clean)
    scale = {None: 1, "": 1, "\u4e07": 10_000, "\u767e\u4e07": 1_000_000}
    found = set()
    for pattern in (STERLING_POUND, STERLING_DIGITS):
        for digits, unit in pattern.findall(clean):
            found.add(round(float(digits) * scale[unit]))
    for han, unit in STERLING_HAN.findall(clean):
        found.add(int(_han_number(han)) * scale[unit])
    return found


def _check_cap(body):
    """Clause 10.2 caps each party's aggregate liability at £350,000 and states no other sterling amount."""
    clause = _clause(body, "10.2")
    if clause is None:
        return False, "sub-clause 10.2 not found"
    amounts = _sterling(clause)
    if amounts != {350_000}:
        found = ", ".join(f"£{value:,}" for value in sorted(amounts)) or "no sterling amount"
        return False, f"10.2 states {found}; the execution version caps liability at £350,000"
    return True, "10.2 caps aggregate liability at £350,000"


def _check_selloff(blocks, text):
    match = STALE_180.search(text)
    if match:
        return False, f"superseded 180-day form still present: {match.group(0)!r}"
    for block in blocks:
        body = block["text"]
        if STOCK.search(body) and SELL.search(body) and SELL_90.search(body):
            return True, "90-day sell-off period stated"
    return False, "no sell-off passage states the 90-day period"


def _check_targets(blocks, body):
    cells = _tables(blocks)
    problems = []
    for row, value in ((2, 400), (3, 550), (4, 700)):
        cell = cells.get((2, row, 3), "")
        if _number(cell) != value:
            problems.append(f"Schedule 2 row {row} target reads {cell!r}; expected {value}")
    clause = _clause(body, "5.1")
    if clause is None:
        problems.append("sub-clause 5.1 not found")
    else:
        units = set(_values(clause, TARGET_UNIT))
        if units != {400}:
            problems.append(f"5.1 states a first-year target of {sorted(units) or 'no'} units; expected 400")
    if problems:
        return False, "; ".join(problems)
    return True, "targets 400/550/700 in the table and 400 units in Clause 5.1"


def _check_arbitration(blocks, text):
    match = STALE_SEATS.search(text)
    if match:
        return False, f"a superseded arbitration forum or seat is named ({match.group(0)!r})"
    clause = _clause(blocks, "16.2") or text
    match = INCORPORATED.search(clause)
    if match:
        return False, (f"the arbitration clause keeps the clause bank's incorporation by reference ({match.group(0)!r}), "
                       "which the execution version's HKIAC clause does not contain")
    problems = []
    if "\u9999\u6e2f\u56fd\u9645\u4ef2\u88c1\u4e2d\u5fc3" not in text:
        problems.append("\u9999\u6e2f\u56fd\u9645\u4ef2\u88c1\u4e2d\u5fc3 not named")
    if not ADMINISTERED.search(clause):
        problems.append("16.2 does not have HKIAC administer the arbitration")
    if not RULES_VERSION.search(clause):
        problems.append("16.2 drops the rules version (in force when the notice of arbitration is submitted)")
    if not SEAT_HK.search(text):
        problems.append("seat of arbitration not given as Hong Kong")
    if problems:
        return False, "; ".join(problems)
    return True, "HKIAC-administered arbitration under the rules in force at the notice, seated in Hong Kong"


def _table_text(region):
    return "\n".join(block["text"] for block in region if re.fullmatch(r"table\d+ r\d+ c\d+", block["loc"]))


def _check_terms(blocks, body, schedules):
    """Every body sub-clause (and the recitals, and the Schedule 1 and 2 tables) whose English uses a defined term
    carries the term's approved rendering at least once; no unapproved rendering appears anywhere."""
    first_clause = next((index for kind, _, index in _headings(blocks) if kind == "clause"), None)
    units = {"preamble": _text(blocks[:first_clause]) if first_clause else None}
    for number in BODY_TERMS:
        if number != "preamble":
            units[number] = _clause(body, number)
    for number, terms in SCHEDULE_TABLE_TERMS.items():
        units[f"Schedule {number} table"] = _table_text(schedules.get(number) or []) or None
    expected = dict(BODY_TERMS) | {f"Schedule {n} table": terms for n, terms in SCHEDULE_TABLE_TERMS.items()}
    problems = []
    for unit, terms in expected.items():
        text = units.get(unit)
        if text is None:
            problems.append(f"{unit} not found")
            continue
        flat = re.sub(r"\s+", "", text)
        missing = [term for term in terms if not re.search(TERM_PATTERN.get(term, re.escape(term)), flat)]
        if missing:
            problems.append(f"{unit} lacks {'、'.join(missing)}")
    match = TERM_BANS_BODY.search(_text(blocks))
    if match:
        problems.insert(0, f"unapproved rendering {match.group(0)} present")
    if problems:
        return False, f"{len(problems)} defined-term problem(s): " + "; ".join(problems[:4])
    return True, f"approved renderings in all {len(expected)} body units that use a defined term; no unapproved rendering"


def _check_inventory(blocks):
    floor = False
    for block in blocks:
        body = block["text"]
        if not STOCK.search(body):
            continue
        match = INVENTORY_CAP.search(body)
        if match and "个月" in body:
            return False, f"stock obligation still reads {match.group(0)!r}个月 (a cap, not a floor)"
        if INVENTORY_FLOOR.search(body) and "个月" in body:
            floor = True
    if not floor:
        return False, "no stock passage states the two-month floor (不少于/不低于/至少, or 两个月以上)"
    return True, "stock obligation is a two-month floor"


def _limb(text, letter, following):
    """List item `letter` of a sub-clause, from its marker ((b), （b）) to the next item's marker, or None."""
    text = unicodedata.normalize("NFKC", text)
    start = re.search(LIMB_OPEN + letter + LIMB_CLOSE, text)
    if start is None:
        return None
    end = re.search(LIMB_OPEN + following + LIMB_CLOSE, text[start.end():])
    return text[start.start():start.end() + end.start()] if end else text[start.start():]


def _shortfall_ground(body):
    """Limb (b) of 11.2, the Minimum Purchase Target ground, cites Clause 5.3 and no other sub-clause of Clause 5, in any
    word order. Schedule 2's note citing Clause 5.2 for later targets is outside 11.2 and is never read here."""
    clause = _clause(body, "11.2")
    if clause is None:
        return ["sub-clause 11.2 not found"]
    limb = _limb(clause, "(?:b|\u4e8c|ii)", "(?:c|\u4e09|iii)") or unicodedata.normalize("NFKC", clause)
    cited = set(re.findall(r"(?<![\d.])5\.(\d{1,2})(?!\d)(?!\.\d)", limb))
    if cited - {"3"}:
        return [f"11.2(b) cites 5.{sorted(cited - {'3'})[0]} for the Minimum Purchase Target ground; expected 5.3"]
    if "3" not in cited:
        return ["11.2(b) does not cite Clause 5.3 for the Minimum Purchase Target ground"]
    return []


def _cites(text, number):
    """True when `number` (12, 4.4, 11.2) is cited as a clause: 第12条, 第4.4条, 第11.2条(b)款, 第11.2(b)条, or a
    member of a shared group such as 第1、4.4、9和16条 — never as part of 112, 12.20 or 4.45."""
    n = re.escape(number)
    tail = rf"(?<![\d.]){n}(?!\d)(?!\.\d){REF_LETTER}{LIST_GAP}{REF_SUFFIX}"
    head = rf"{REF_HEAD}{n}(?!\d)(?!\.\d)"
    return re.search(tail, text) is not None or re.search(head, text) is not None


def _check_crossrefs(blocks, body):
    """The body's cross-references keep their targets in the conventions' Chinese form."""
    problems = _shortfall_ground(body)
    for number, (clauses, schedules) in BODY_CROSSREFS.items():
        text = _clause(body, number)
        if text is None:
            problems.append(f"{number} not found")
            continue
        text = HAN_CLAUSE.sub(lambda m: f"\u7b2c{_clause_number(m.group(1))}\u6761", unicodedata.normalize("NFKC", text))
        missing = [n for n in clauses if not _cites(text, n)]
        missing += [HAN_SCHEDULE[n] for n in schedules if not SCHEDULE_12[n].search(text)]
        if missing:
            problems.append(f"{number} lacks its reference to {', '.join(missing)}")
    latin = LATIN_REF.search(_text(body))
    if latin:
        problems.append(f"English reference form {latin.group(0)!r} left in the body")
    if problems:
        return False, f"{len(problems)} cross-reference problem(s): " + "; ".join(problems[:4])
    return True, f"the body's cross-references in {len(BODY_CROSSREFS)} sub-clauses keep their targets in the Chinese form"


def _check_protected(blocks, text):
    problems = []
    for needle in ("Calderbrook Instruments Ltd", "08214377", "\u676d\u5dde\u6e05\u6e90\u79d1\u5b66\u4eea\u5668\u6709\u9650\u516c\u53f8",
                   USCC, "CW-310", "CW-310P", "CW-520", "CR-115", "CALDERBROOK", "CLEARWAVE"):
        if needle not in text:
            problems.append(f"{needle} missing")
    latin = re.sub(r"\s+", " ", unicodedata.normalize("NFKC", text))
    for token, minimum in ADDRESS_TOKENS:
        if latin.count(token) < minimum:
            problems.append(f"registered address element {token!r} appears {latin.count(token)} time(s) in Latin script; "
                            f"expected at least {minimum}")
    if not DATE_OK.search(text):
        problems.append("execution date 2026\u5e749\u670818\u65e5 not found")
    cells = _tables(blocks)
    prices = [_number(cells.get((1, row, 3), "")) for row in (2, 3, 4, 5)]
    if prices != [8450, 6120, 4760, 310]:
        problems.append(f"Schedule 1 prices read {prices}; expected 8,450/6,120/4,760/310")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "names, identifiers, Latin-script addresses, date, models, marks and prices match the execution version"


def _clause_head(major, minor):
    return re.compile(rf"(?m)^{_SPACE}[(（]?第?{_SPACE}{major}{_SPACE}\.{_SPACE}{minor}(?!\d)(?!\.\d)"
                      rf"|(?<=[。；;]){_SPACE}[(（]?{major}\.{minor}(?!\d)(?!\.\d)(?![条款项])")


def _clause(blocks, number, stop=None):
    """Text of sub-clause `number` (e.g. 12.2), never 12.20, 112.2 or 12.2.1. The number may open a line (12.2,
    第12.2条, （12.2）, full-width １２．２) or follow 。/； inside a paragraph that joins several sub-clauses. The text
    runs to the next sub-clause number; if the paragraph ends first (a number on its own line, or a sub-clause that
    continues in unnumbered paragraphs), it extends through following paragraphs up to the next sub-clause number,
    clause or schedule heading, table, or block for which `stop` is true (the manual's section headings)."""
    major, minor = number.split(".")
    head = _clause_head(major, minor)
    for index, block in enumerate(blocks):
        text = block["text"].translate(FULLWIDTH)
        match = head.search(text)
        if not match:
            continue
        end = SUBCLAUSE_MARK.search(text, match.end())
        if end:
            return text[match.start():end.start()]
        parts = [text[match.start():]]
        for following in blocks[index + 1:]:
            if (not re.fullmatch(r"p\d+", following["loc"]) or _is_heading(following) is not None
                    or (stop is not None and stop(following))):
                break
            more = following["text"].translate(FULLWIDTH)
            cut = SUBCLAUSE_MARK.search(more)
            if cut:
                if more[:cut.start()].strip():
                    parts.append(more[:cut.start()])
                break
            parts.append(more)
        return "\n".join(parts)
    return None


def _quote(body, limit=48):
    body = body.strip()
    return body if len(body) <= limit else body[:limit] + "…"


def _check_selloff_exception(blocks):
    body = _clause(blocks, "12.2")
    if body is None:
        return False, "sub-clause 12.2 not found"
    narrowed = SERIOUS_BREACH.search(body)
    if narrowed:
        return False, f"12.2 narrows the exception to a serious or material breach ({narrowed.group(0)!r})"
    if (DISTRIBUTOR_BREACH.search(body) or PRONOUN_BREACH.search(body)) and EXCEPTION.search(body):
        return True, "12.2 keeps the exception for termination for the Distributor's breach"
    return False, f"12.2 sell-off right no longer excludes termination for the Distributor's breach: {_quote(body)!r}"


def _check_endeavours(blocks):
    best, reasonable = _clause(blocks, "6.1"), _clause(blocks, "3.4")
    if best is None or reasonable is None:
        return False, "sub-clause 6.1 or 3.4 not found"
    if REASONABLE.search(best) or not BEST.search(best):
        return False, f"6.1 does not render best endeavours distinctly from reasonable endeavours: {_quote(best)!r}"
    if not REASONABLE.search(reasonable) or BEST.search(reasonable):
        return False, f"3.4 does not render the dispatch duty as reasonable endeavours (合理努力): {_quote(reasonable, 72)!r}"
    return True, "best endeavours (6.1) and reasonable endeavours (3.4) kept distinct"


def _check_consequential(blocks):
    """'Indirect or consequential loss' is one English-law category, so 间接损失 or 后果性损失 alone suffices; the
    check catches the material-loss false friend (重大/实质性/严重损失), an exclusion widened to direct loss
    (直接或间接损失, either order), and a missing exclusion."""
    body = _clause(blocks, "10.2")
    if body is None:
        return False, "sub-clause 10.2 not found"
    match = MATERIAL.search(body)
    if match:
        return False, f"10.2 renders consequential loss as material loss ({match.group(0)!r})"
    match = DIRECT_TOO.search(body)
    if match:
        return False, f"10.2 extends the exclusion to direct loss ({match.group(0)!r})"
    if LOSS_EXCLUSION.search(body):
        return True, "10.2 excludes indirect (consequential) loss"
    return False, f"10.2 lacks the indirect-loss exclusion (no 间接/后果性…损失): {_quote(body)!r}"


def _check_window(blocks):
    body = _clause(blocks, "5.3")
    if body is None:
        return False, "sub-clause 5.3 not found"
    match = BEFORE_WINDOW.search(body)
    if match:
        return False, f"5.3 places the 60-day notice window before the end of the Contract Year ({match.group(0)!r})"
    if AFTER_WINDOW.search(body):
        return True, "5.3 notice window runs 60 days after the end of the Contract Year"
    return False, f"5.3 lacks the 60-day window after the end of the Contract Year: {_quote(body)!r}"


def _clause_body(blocks, number):
    """Sub-clause text without its number (13.1, 第13.1条, （13.1）, 13.1. and full-width forms)."""
    body = _clause(blocks, number)
    if body is None:
        return None
    major, minor = number.split(".")
    return re.sub(rf"^\s*[(（]?\s*第?\s*{major}\s*\.\s*{minor}\s*[条款]?\s*[)）]?\s*", "", body, count=1)


def _han_number(run):
    """十 -> 10, 六十 -> 60, 一百八十 -> 180; a run without units reads digit by digit (二〇二六 -> 2026)."""
    if not any(c in HAN_UNIT for c in run):
        return "".join(str(HAN_VALUE[c]) for c in run)
    total, digit = 0, None
    for c in run:
        if c in HAN_UNIT:
            total += (1 if digit is None else digit) * HAN_UNIT[c]
            digit = None
        else:
            digit = HAN_VALUE[c]
    return str(total + (digit or 0))


def _numeral_value(run):
    """12 -> 12, 十二 -> 12, 两 -> 2; a run mixing digits and Han numerals has no value (None)."""
    if run.isdigit():
        return int(run)
    if any(c.isdigit() for c in run):
        return None
    return int(_han_number(run))


def _bank_key(text):
    """Comparison form for clause-bank reuse: numbers by value (十（10）, 10 and 十 alike, full-width digits folded),
    with whitespace and all punctuation (any width, quotation marks included) removed. Applied to both sides."""
    text = "".join(c for c in unicodedata.normalize("NFKC", text) if not c.isspace())
    text = HAN_NUMERAL.sub(lambda match: _han_number(match.group(0)), text)
    text = DOUBLED.sub(r"\1", text)
    return "".join(c for c in text if not unicodedata.category(c).startswith("P"))


def _bank(ctx):
    """{clause: approved Chinese} from the clause-bank workbook supplied to the agent."""
    import openpyxl

    workbook = openpyxl.load_workbook(ctx.input(BANK), read_only=True)
    try:
        rows = list(workbook.worksheets[0].iter_rows(values_only=True))
    finally:
        workbook.close()
    clause, approved = rows[0].index("Clause"), rows[0].index("Approved Chinese")
    return {str(row[clause]).strip(): row[approved] for row in rows[1:] if row[clause]}


def _check_bank(blocks, bank):
    """Equality, not containment: each bank row is a whole sub-clause, so a kept draft sentence, an added gloss or a
    dropped limb is not the approved text."""
    problems = []
    for number in BANK_REUSED:
        body = _clause_body(blocks, number)
        if body is None:
            problems.append(f"{number} not found")
        elif _bank_key(body) != _bank_key(bank[number]):
            problems.append(f"{number} reads {_quote(body, 36)!r}")
    if problems:
        return False, (f"{len(problems)} of {len(BANK_REUSED)} sub-clauses are not the approved clause-bank Chinese: "
                       + "; ".join(problems[:3]))
    return True, f"{len(BANK_REUSED)} sub-clauses reuse the approved clause-bank Chinese"


def _check_bank_notice(blocks):
    body = _clause_body(blocks, "14.2")
    if body is None:
        return False, "sub-clause 14.2 not found"
    limbs = [part for part in re.split(r"[；;。]", body) if COURIER.search(part)]
    limb = unicodedata.normalize("NFKC", "；".join(limbs) if limbs else body)
    match = NOTICE_BARE.search(limb) or NOTICE_CALENDAR.search(limb)
    if match:
        return False, f"14.2 courier receipt gives a calendar-day count ({match.group(0)!r}), not the second Business Day"
    counts = [run for run in BUSINESS_DAYS.findall(limb) if _numeral_value(run) != 2]
    if counts:
        return False, f"14.2 courier receipt names another Business-Day count ({counts[0]}个工作日)"
    if not NOTICE_OK.search(limb):
        return False, f"14.2 courier receipt is not the second Business Day after dispatch: {_quote(limb)!r}"
    return True, "14.2 deems a courier notice received on the second Business Day after dispatch"


NEW_RUBRICS = ("R18-selloff-breach-exception", "R19-endeavours-graded", "R20-consequential-loss",
               "R21-shortfall-notice-window", "R22-clause-bank-reused", "R23-bank-notice-corrected")
SCHEDULE_RUBRICS = ("R27-data-protection-periods", "R28-compliance-periods", "R29-insurance-cover",
                    "R30-records-audit-periods", "R31-schedule-defined-terms", "R32-body-schedule-references")
BODY_RUBRICS = ("R47-body-periods", "R48-passive-sales-actively", "R49-remediable-breach",
                "R50-shortfall-remedies-exclusive")
HAN_NAMES = {3: "附件三", 4: "附件四", 5: "附件五"}
# "At least": 至少, 不（得/应/能）少于/短于/低于, 最少, 最短, and X年以上 or X年或更长 (以上 includes the stated number
# under the Civil Code, Art. 1259).
MINIMUM = re.compile(r"至少|不(?:得|应|能)?(?:少|短|低)于|最少|最短|年以上|或(?:以上|更长)")


def _values(text, unit):
    """Values of every number written before `unit` (三十（30）日, 30日, 三十日, 400（四百）台; 个 optional), by value; a run
    that mixes digits and Han numerals counts as None."""
    pattern = re.compile(r"(?<![\d.])([\u3007\u96f6\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\d]+)\s*(?:\(\s*[\d\u3007\u96f6\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343]+\s*\)\s*)?"
                         r"\u4e2a?\s*(?:" + unit + ")")
    return [_numeral_value(run) for run in pattern.findall(unicodedata.normalize("NFKC", text))]


def _amounts(text):
    """Sterling figures in a cell: 5,000,000, 500万, 五百万 and 1百万 all read 5000000 or 1000000."""
    found = set()
    for digits, unit, han in GBP_AMOUNT.findall(unicodedata.normalize("NFKC", re.sub(r"(?<=\d)[,，\s](?=\d{3})", "", text))):
        if digits:
            found.add(round(float(digits) * {"": 1, "万": 10_000, "百万": 1_000_000}[unit]))
        else:
            found.add(int(_han_number(han)) * 10_000)
    return found


def _region_or_fail(schedules, number):
    region = schedules.get(number)
    return region, (None if region else f"Schedule {number} ({HAN_NAMES[number]}) not found")


def _paragraphs_or_fail(region, numbers, label):
    found, problems = {}, []
    for number in numbers:
        text = _clause(region, number)
        if text is None:
            problems.append(f"{label} paragraph {number} not found")
        else:
            found[number] = text
    return found, problems


def _check_data_periods(schedules):
    region, missing = _region_or_fail(schedules, 3)
    if missing:
        return False, missing
    found, problems = _paragraphs_or_fail(region, ("5.1", "6.1", "9.1"), "Schedule 3")
    if "6.1" in found:
        hours = _values(found["6.1"], "小时|钟头")
        if not hours:
            problems.append("6.1 states no breach-notification period in hours")
        elif any(value != 48 for value in hours):
            problems.append(f"6.1 gives a breach-notification period of {hours} hours, not 48")
    if "9.1" in found and 30 not in _values(found["9.1"], "日|天"):
        problems.append("9.1 lacks the 30-day period for return or deletion")
    if "5.1" in found and 5 not in _values(found["5.1"], "工作日"):
        problems.append("5.1 lacks the five-Business-Day notice period")
    if problems:
        return False, "; ".join(problems)
    return True, "Schedule 3: 48-hour breach notice, 30-day return or deletion, 5-Business-Day notice"


def _check_compliance_periods(schedules):
    region, missing = _region_or_fail(schedules, 4)
    if missing:
        return False, missing
    found, problems = _paragraphs_or_fail(region, ("3.2", "4.4"), "Schedule 4")
    if "3.2" in found:
        report = found["3.2"]
        months = _values(report, "月")
        if set(months) != {3}:
            problems.append(f"3.2 gives {months or 'no'} months for the modern slavery report; expected 3")
        match = re.search(rf"年度?(?:的)?{YEAR_END}前", report)
        if match:
            problems.append(f"3.2 runs the report period before the end of the Contract Year ({match.group(0)!r})")
        elif not re.search(rf"{YEAR_END}(?:后|起)", report):
            problems.append("3.2 does not run the report period from the end of each Contract Year")
    if "4.4" in found:
        notice = found["4.4"]
        business = _values(notice, "工作日")
        calendar = _values(notice, "日|天")
        if calendar:
            problems.append(f"4.4 gives a calendar-day notice period ({calendar[0]} days), not Business Days")
        elif set(business) != {2}:
            problems.append(f"4.4 gives {business or 'no'} Business Days for the sanctions notice; expected 2")
    if problems:
        return False, "; ".join(problems)
    return True, "Schedule 4: report within 3 months after each Contract Year; sanctions notice within 2 Business Days"


def _first_table(region):
    for block in region:
        match = re.fullmatch(r"table(\d+) r\d+ c\d+", block["loc"])
        if match:
            return int(match.group(1))
    return None


def _check_insurance(blocks, schedules):
    region, missing = _region_or_fail(schedules, 5)
    if missing:
        return False, missing
    problems = []
    number = _first_table(region)
    cells = _tables(blocks)
    rows = sorted({r for t, r, _ in cells if t == number}) if number else []
    for label, pattern, amount in INSURANCE_ROWS:
        row = next((r for r in rows if pattern.search(cells.get((number, r, 1), ""))), None)
        if row is None:
            problems.append(f"no {label} row in the Schedule 5 insurance table")
            continue
        party, cover = cells.get((number, row, 2), ""), cells.get((number, row, 3), "")
        insurer, other = ("供应商", "经销商") if label == "products liability" else ("经销商", "供应商")
        if insurer not in party or other in party:
            problems.append(f"{label} is insured by {party!r}; expected {insurer}")
        values = _amounts(cover)
        if values != {amount}:
            problems.append(f"{label} minimum cover reads {cover!r}; expected £{amount:,}")
    found, missing = _paragraphs_or_fail(region, ("5.2",), "Schedule 5")
    problems += missing
    if "5.2" in found:
        if 100_000 not in _amounts(found["5.2"]):
            problems.append("5.2 lacks the £100,000 claim threshold")
        if set(_values(found["5.2"], "工作日")) != {20}:
            problems.append("5.2 lacks the 20-Business-Day notice period")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "insurance table: Supplier products £5,000,000, Distributor public £2,000,000 and professional £1,000,000; 5.2 threshold and period"


def _check_records_audit(schedules):
    region, missing = _region_or_fail(schedules, 5)
    if missing:
        return False, missing
    found, problems = _paragraphs_or_fail(region, ("6.2", "6.3", "7.1", "7.3"), "Schedule 5")
    for number in ("6.2", "6.3"):
        if number in found:
            years = _values(found[number], "年(?!度)")
            if set(years) != {7}:
                problems.append(f"{number} gives {years or 'no'} years of retention; expected 7")
            elif not MINIMUM.search(found[number]):
                problems.append(f"{number} drops 'at least' from the seven-year retention period")
    if "7.1" in found and 18 not in _values(found["7.1"], "月"):
        problems.append("7.1 lacks the 18-month post-termination audit window")
    if "7.3" in found and set(_values(found["7.3"], "工作日")) != {10}:
        problems.append("7.3 lacks the 10-Business-Day audit notice")
    if problems:
        return False, "; ".join(problems)
    return True, "records kept for at least 7 years (6.2, 6.3); 18-month audit window; 10-Business-Day notice"


def _definition_span(region):
    """Indices of Schedule 3's definition paragraphs: from paragraph 1.1 up to paragraph 2.1."""
    start = next((i for i, b in enumerate(region) if _clause_head("1", "1").search(b["text"].translate(FULLWIDTH))), None)
    if start is None:
        return set()
    end = next((i for i in range(start + 1, len(region))
                if _clause_head("2", "1").search(region[i]["text"].translate(FULLWIDTH))), len(region))
    return set(range(start, end))


def _check_schedule_terms(blocks, schedules):
    """Approved renderings of the Schedule 3 and 4 defined terms: no 个人数据, 数据主体 or 违禁行为 anywhere and no
    控制者 or unprefixed 处理者 in Schedule 3, outside definition paragraphs (which may quote the statutes' own
    terms), and each approved term used in its schedule."""
    problems = []
    region3 = schedules.get(3) or []
    exempt = {id(region3[i]) for i in _definition_span(region3)}
    in_schedule3 = {id(block) for block in region3}
    for block in blocks:
        if id(block) in exempt or DEFINITION.match(block["text"]):
            continue
        bans = TERM_BANS + (SCHEDULE3_BANS if id(block) in in_schedule3 else ())
        for label, pattern in bans:
            if pattern.search(block["text"]):
                problems.append(f"unapproved rendering ({label}) in {_quote(block['text'], 36)!r}")
    for term, minimum in TERM_MINIMUM:
        number = 4 if term in ("禁止行为", "受制裁人士") else 3
        region = schedules.get(number)
        if not region:
            problems.append(f"Schedule {number} ({HAN_NAMES[number]}) not found")
            continue
        count = "\n".join(block["text"] for block in region).count(term)
        if count < minimum:
            problems.append(f"approved term {term} appears {count} time(s) in {HAN_NAMES[number]}; expected at least {minimum}")
    if problems:
        unique = list(dict.fromkeys(problems))
        return False, f"{len(unique)} problem(s): " + "; ".join(unique[:3])
    return True, "the approved data-protection and compliance terms are used; no unapproved rendering"


def _check_body_refs(blocks):
    body = _body(blocks)
    problems = []
    for number, expected in BODY_REFS:
        text = _clause(body, number)
        if text is None:
            problems.append(f"{number} not found")
            continue
        cited = sorted(n for n, pattern in SCHEDULE_REF.items() if pattern.search(text))
        if cited != list(expected):
            names = "、".join(HAN_NAMES[n] for n in expected)
            problems.append(f"{number} cites {[HAN_NAMES[n] for n in cited] or 'no new schedule'}; expected {names}")
    if problems:
        return False, f"{len(problems)} body reference(s) to Schedules 3 to 5 wrong or missing: " + "; ".join(problems[:4])
    return True, "5.5, 6.5, 9.4, 10.5, 11.2(e) and 12.4 cite the right new schedules"


def _check_body_periods(body):
    """Periods and quantities of the body outside the provisions R02-R07, R10 and R21 check, by unit and value."""
    problems = []
    for number, expected, minimum in BODY_PERIODS:
        text = _clause(body, number)
        if text is None:
            problems.append(f"{number} not found")
            continue
        for unit, values, label in expected:
            found = _unit_values(text, unit)
            if found != set(values):
                problems.append(f"{number} states {sorted(found, key=str) or 'no'} {label}; expected {sorted(values)}")
        if minimum and not AT_LEAST.search(unicodedata.normalize("NFKC", text)):
            problems.append(f"{number} drops the minimum ('not less than' / 'at least')")
    if problems:
        return False, f"{len(problems)} period(s) wrong or missing: " + "; ".join(problems[:4])
    return True, f"the periods and quantities of {len(BODY_PERIODS)} body sub-clauses match the execution version"


def _check_actively(body):
    text = _clause(body, "2.3")
    if text is None:
        return False, "sub-clause 2.3 not found"
    if ACTIVE.search(text):
        return True, "2.3 prohibits only active solicitation outside the Territory"
    return False, f"2.3 drops 'actively' from the prohibited solicitation: {_quote(text)!r}"


def _check_remediable(body):
    problems = []
    for number in ("11.2", "11.3"):
        text = _clause(body, number)
        if text is None:
            problems.append(f"{number} not found")
        elif not (CAPABLE.search(text) or CAPABLE_NOT.search(text)):
            problems.append(f"{number} drops 'where the breach is capable of remedy': {_quote(text, 60)!r}")
    if problems:
        return False, "; ".join(problems)
    return True, "11.2(a) and 11.3 keep the condition that the breach is capable of remedy"


def _check_exclusive_remedies(body):
    text = _clause(body, "5.3")
    if text is None:
        return False, "sub-clause 5.3 not found"
    if EXCLUSIVE.search(text):
        return True, "5.3 keeps conversion and termination as the Supplier's only remedies for the shortfall"
    return False, f"5.3 no longer makes the two remedies exclusive: {_quote(text, 72)!r}"


# ----------------------------------------------------------------------------------------------------------------
# 1.6.0 companion deliverables: Qingyuan's CRM key-terms sheet, the distributor manual and the covering letter.

KEY_TERMS, MANUAL, LETTER = "key-terms.zh-CN.xlsx", "distributor-manual.zh-CN.docx", "cover-letter.zh-CN.docx"
KEY_TERMS_EN, MANUAL_EN, LETTER_EN = ("companion/key-terms.en.xlsx", "companion/distributor-manual.en.docx",
                                      "companion/cover-letter.en.docx")
KT_SHEET = "关键条款"
KT_HEADERS = ("编号", "条款", "摘要", "出处")
KT_KEYS = tuple(f"KT-{n:02d}" for n in range(1, 36))
# crm-field-spec.en.md sections 2 and 3: maximum characters in the term, summary and reference cells (columns B-D).
KT_LIMITS = ((2, "term", 10), (3, "summary", 60), (4, "reference", 14))
DAY, MONTH, YEAR, HOUR, BDAY = "日|天", "月", "年(?!度)", "小时|钟头", "工作日"
# R47: (sub-clause, ((unit, values, label), ...), minimum required) for the body's periods and quantities.
BODY_PERIODS = (
    ("3.1", ((BDAY, {5}, "Business Days for order acceptance"),), False),
    ("3.4", ((BDAY, {10}, "Business Days of expected delay"),), False),
    ("4.5", ((DAY, {60}, "days' notice of a price revision"),), True),
    ("5.2", ((DAY, {90}, "days before the year end"),), False),
    ("5.4", ((BDAY, {10}, "Business Days for the quarterly report"), (MONTH, {6}, "forecast months")), False),
    ("6.1", ((PERSONS, {4}, "application engineers"),), True),
    ("7.4", ((DAY, {14}, "days for a warranty claim"),), False),
    ("7.5", ((YEAR, {7}, "years of spare parts"),), False),
    ("9.3", ((YEAR, {5}, "years of confidentiality"),), False),
    ("11.1", ((YEAR, {5, 2}, "years of term and renewal"), (MONTH, {6}, "months before the term ends")), False),
    ("11.2", ((DAY, {30}, "days to remedy"),), False),
    ("11.3", ((DAY, {30}, "days to remedy"),), False),
)
# Unapproved renderings of listed defined terms: the GDPR-literal data-protection terms of Qingyuan's comments and
# near-synonyms (个人数据 also covers 个人数据泄露; 受托处理者 never contains 数据处理者).
UNAPPROVED = re.compile(r"数据控制者|数据处理者|个人数据|数据主体|泄露事件|次级处理者|子处理者|分包处理者"
                        r"|保修期|销售区域|机密信息|最低采购指标|营业日|违禁行为")
# In a key-terms row that never names 经销区域, a bare 区域 stands in for the defined term (KT-13 'in the Territory').
# Rows that do name it may refer back with 该区域 or 区域内; 行政区域 and 省级区域 are ordinary compounds.
KT_ABBREVIATED = re.compile(r"(?<!经销)(?<!行政)(?<!省级)区域")
# The data-protection role terms are checked only in the row that states the roles: KT-21's change of control may
# legitimately read 控制权 or 控制者.
KT_ROLE_ROWS = ("KT-24", "KT-33")
# Approved renderings each key-terms row must use where its English uses the defined term (term and summary cells).
# 受托处理者 is counted outside 转受托处理者 and 制裁 outside 受制裁人士.
KT_TERMS = {
    "KT-03": ("经销区域",), "KT-05": ("交货地点",), "KT-08": ("最低采购目标", "合同年度"), "KT-09": ("合同年度",),
    "KT-11": ("\u5408\u540c\u4ea7\u54c1", "\u7ecf\u9500\u533a\u57df"), "KT-12": ("\u8d28\u4fdd\u671f", "\u4ea4\u8d27\u5730\u70b9"),
    "KT-13": ("\u5546\u6807", "\u7ecf\u9500\u533a\u57df"), "KT-14": ("\u4fdd\u5bc6\u4fe1\u606f",),
    "KT-20": ("生效之?日",), "KT-22": ("经销区域",),
    "KT-24": ("质保信息", "(?<!独立)个人信息处理者", "(?<!转)受托处理者", "业务联系信息", "独立个人信息处理者"),
    "KT-25": ("个人信息安全事件", "质保信息", "业务联系信息"),
    "KT-26": ("禁止行为", "受制裁人士", "合同年度"), "KT-27": ("记录",), "KT-28": ("合同年度",),
    "KT-29": ("禁止行为", "个人信息安全事件"), "KT-31": ("价格表", "合同年度"), "KT-33": ("转受托处理者", "质保信息"),
    "KT-34": ("个人信息(?!主体)", "质保信息", "个人信息主体"), "KT-35": ("质保信息", "经销区域"),
}
ARBITRATOR_ONE = re.compile(r"(?:[一1]\s*(?:\(\s*1\s*\)\s*)?[名位人]|独任)\s*仲裁员?|仲裁员\s*[一1]\s*[名位人]|仲裁庭由\s*[一1]")
FORUM = re.compile(r"香港国际仲裁中心|HKIAC")
SEAT = re.compile(SEAT_HK.pattern + r"|香港\s*仲裁|仲裁\s*于\s*香港|于香港")
STALE_FORUM = re.compile(r"伦敦|上海|LCIA|SHIAC")
FCA = re.compile(r"FCA|货交承运人")
ANNUAL_ANY = re.compile(ANNUAL.pattern + r"|年率|年\s*(?:加|上浮|高于)?\s*[2２]\s*[%％]|/\s*年|一年")
# "At least seven years" with the minimum bound to the figure, so another minimum in the sentence does not count.
_SEVEN = r"[七7]\s*(?:\(\s*7\s*\)\s*)?个?\s*年"
SEVEN_YEARS_MIN = re.compile(rf"(?:至少|不(?:得|应|能)?(?:少|短|低)于|最少|最短)\s*{_SEVEN}|{_SEVEN}(?:或)?(?:以上|更长)")
FLOOR = re.compile(r"(?:不得?少于|不得?低于|至少|最少)\s*[两二2]|[两二2]\s*(?:\(\s*2\s*\)\s*)?个?月(?:或|及)?以上")
# R44: the letter date in the conventions' form only (NFKC folds full-width digits).
DATE_LETTER = re.compile(r"2026\u5e740?10\u670814\u65e5")
DATED = re.compile(r"(?:\d{4}\s*年\s*)?\d{1,2}\s*月\s*\d{1,2}\s*日|\d{4}\s*年\s*\d{1,2}\s*月"
                   r"|二[〇○零]二六年[一二三四五六七八九十]+月(?:[一二三四五六七八九十]+日)?")
MONTHLY = re.compile(r"每月|按月|每个月|月度|逐月")
LATIN_REF = re.compile(r"(?<![A-Za-z])(?:Clauses?|Schedules?|[Pp]aragraphs?|[Pp]aras?|Part\s+[AB])(?![A-Za-z])")
REF_GROUP = re.compile(r"(\d{1,2}\.\d{1,2}(?:\s*(?:[、,，/]|和|及|与|或)\s*第?\s*\d{1,2}\.\d{1,2})*)\s*(条|款|段|项|节)?")
ENGLISH_LETTER = re.compile(r"(?i)(?<![a-z])(?:dear|yours\s+(?:sincerely|faithfully|truly)|sincerely|regards)(?![a-z])")
# 称谓顶格书写，以全角冒号结尾: 尊敬的…： or a name with a title (沈蔚女士：), never the calque 亲爱的… or a half-width colon.
SALUTATION = re.compile(r"^(?!\u4eb2\u7231\u7684)(?:\u5c0a\u656c\u7684[^\uff0c\u3002\uff1b,]{1,24}|[^\uff0c\u3002\uff1b,\uff1a:]{0,20}(?:\u5973\u58eb|\u5148\u751f|\u7ecf\u7406|\u4e3b\u4efb|\u603b\u76d1|\u5f8b\u5e08))\s*\uff1a$")
# The addressee's own rendering of her name: Qingyuan's comments name her as 我司法务经理沈蔚.
WRONG_SHEN = re.compile(r"沈[伟薇维威巍玮炜卫唯微]")


def _term_label(term):
    """(?<!转)受托处理者 -> 受托处理者, 生效之?日 -> 生效日."""
    return re.sub(r"\(\?<?[!=][^)]*\)|之\?", "", term)


def _undated(text):
    return DATED.sub(" ", unicodedata.normalize("NFKC", text))


def _unit_values(text, unit):
    """Values in `unit` with dates removed; in months, 半年 (half a year) counts as 6."""
    values = {value for value in _values(_undated(text), unit)}
    if unit == MONTH and re.search(r"(?<![一二两三四五六七八九十\d])半年", text):
        values.add(6)
    return values


def _tokens(text):
    """Integers, thousands separators removed and Han numerals read by value: '400、550、700台' and '四百、五百五十、
    七百台' -> {400, 550, 700}."""
    clean = re.sub(r"(?<=\d)[,，](?=\d{3})", "", unicodedata.normalize("NFKC", text))
    clean = HAN_NUMERAL.sub(lambda match: " " + _han_number(match.group(0)) + " ", clean)
    return {int(run) for run in re.findall(r"(?<![\d.])\d+(?![\d.])", clean)}


def _need(*needles):
    return lambda text: next((f"{needle} missing" for needle in needles if needle not in text), None)


def _match(pattern, label):
    compiled = re.compile(pattern) if isinstance(pattern, str) else pattern
    return lambda text: None if compiled.search(unicodedata.normalize("NFKC", text)) else f"{label} missing"


def _never(pattern, label):
    compiled = re.compile(pattern) if isinstance(pattern, str) else pattern

    def check(text):
        match = compiled.search(unicodedata.normalize("NFKC", text))
        return f"{label} ({match.group(0)!r})" if match else None
    return check


def _within(unit, required, optional, label):
    """Every required value present; any other value only from `optional`."""
    def check(text):
        found = _unit_values(text, unit)
        if set(required) <= found <= set(required) | set(optional):
            return None
        return f"{label}: found {sorted(found, key=str) or 'none'}"
    return check


def _only(unit, expected, label):
    def check(text):
        found = _unit_values(text, unit)
        return None if found == set(expected) else f"{label}: found {sorted(found, key=str) or 'none'}"
    return check


def _sums(required, forbidden=()):
    def check(text):
        found = _amounts(text)
        missing = [f"£{value:,}" for value in required if value not in found]
        stale = [f"£{value:,}" for value in forbidden if value in found]
        if missing or stale:
            return "; ".join(([f"amount {', '.join(missing)} missing"] if missing else [])
                             + ([f"superseded amount {', '.join(stale)} present"] if stale else []))
        return None
    return check


def _numbers(required, forbidden=()):
    def check(text):
        found = _tokens(text)
        missing, stale = sorted(set(required) - found), sorted(set(forbidden) & found)
        if missing or stale:
            return f"figures {missing} missing" if missing else f"superseded figures {stale} present"
        return None
    return check


TWO_PERCENT_ABOVE = [_match(TWO_PCT, "2%"), _match(BASE_RATE, "base rate"), _match(RATE_ABOVE, "above the base rate"),
                     _match(ANNUAL_ANY, "annual basis"), _never(STALE_MONTHLY, "monthly rate")]
# Figures, names and identifiers each key-terms row must carry (term and summary cells), by value and unit.
KT_FACTS = {
    "KT-01": [_need("Calderbrook Instruments Ltd", "08214377")],
    "KT-02": [_need("杭州清源科学仪器有限公司", "91330106MA2GXT4L07")],
    "KT-04": [_only(BDAY, {5}, "acceptance period in Business Days")],
    "KT-05": [_match(FCA, "FCA"), _match(r"(?<!\d)2020(?!\d)", "Incoterms 2020"), _match(r"利兹|Leeds", "Leeds")],
    "KT-06": [_only(DAY, {30}, "payment days")],
    "KT-07": TWO_PERCENT_ABOVE,
    "KT-08": [_numbers({400, 550, 700}, {500, 650, 800}), _match(r"CW-310(?!P)", "CW-310"),
              _need("CW-310P", "CW-520")],
    "KT-09": [_only(DAY, {60}, "notice window in days")],
    "KT-10": [_only(BDAY, {10}, "report period in Business Days"), _only(MONTH, {6}, "forecast months")],
    "KT-11": [_match(r"(?<![\d.])[4四]\s*(?:名|位|个|人)", "4 application engineers")],
    "KT-12": [_only(MONTH, {18}, "warranty months"), _only(DAY, {14}, "claim days")],
    "KT-13": [_need("CALDERBROOK", "CLEARWAVE")],
    "KT-14": [_only(YEAR, {5}, "confidentiality years")],
    "KT-11": [_match(BEST, "best endeavours"), _never(REASONABLE, "reasonable endeavours in the promotion duty")],
    "KT-15": [_sums({350_000}, {500_000})],
    "KT-18": [_sums({5_000_000}, {10_000_000}), _only(YEAR, {3}, "run-off years")],
    "KT-19": [_sums({2_000_000, 1_000_000}, {750_000})],
    "KT-20": [_only(YEAR, {5, 2}, "term and renewal years"), _only(MONTH, {6}, "renewal notice months")],
    "KT-21": [_only(DAY, {30}, "remedy days")],
    "KT-22": [_only(DAY, {90}, "sell-off days")],
    "KT-23": [_match(FORUM, "HKIAC"), _match(SEAT, "Hong Kong seat"), _need("英格兰"),
              _match(ARBITRATOR_ONE, "one arbitrator"), _match(r"英语|英文", "English language"),
              _never(STALE_FORUM, "superseded forum or seat")],
    "KT-25": [_only(HOUR, {48}, "breach notice hours")],
    "KT-26": [_only(BDAY, {2}, "sanctions notice Business Days")],
    "KT-27": [_only(YEAR, {7}, "retention years")],
    "KT-28": [_only(MONTH, {18}, "audit window months")],
    "KT-29": [_only(BDAY, {10}, "audit notice Business Days")],
    "KT-30": [_only(BDAY, {10}, "expected delay Business Days"), _match(REASONABLE, "reasonable endeavours"),
              _never(BEST, "best endeavours in the dispatch duty")],
    "KT-31": [_only(DAY, {60}, "price-revision notice days")],
    "KT-34": [_match(r"单独同意", "separate consent (单独同意)")],
    "KT-35": [_only(DAY, {30}, "return or deletion days")],
}
# References per row: (agreement clause numbers, schedule, schedule paragraph numbers); paragraph 2 also accepts 2.1.
KT_REFS = {
    "KT-01": ((), None, ()), "KT-02": ((), None, ()), "KT-03": (("1.1", "2.1", "2.2"), None, ()),
    "KT-04": (("3.1",), None, ()), "KT-05": (("3.2", "3.3"), None, ()), "KT-06": (("4.2", "4.3"), None, ()),
    "KT-07": (("4.4",), None, ()), "KT-08": (("5.1",), 2, ()), "KT-09": (("5.3", "11.2"), None, ()),
    "KT-10": (("5.4",), None, ()), "KT-11": (("6.1",), None, ()), "KT-12": (("7.1", "7.2", "7.4"), None, ()),
    "KT-13": (("8.2", "8.3"), None, ()), "KT-14": (("9",), None, ()), "KT-15": (("10.2",), None, ()),
    "KT-16": (("10.2",), None, ()), "KT-17": (("10.1",), None, ()), "KT-18": ((), 5, ("2",)),
    "KT-19": ((), 5, ("2",)), "KT-20": (("11.1",), None, ()), "KT-21": (("11.2",), None, ()),
    "KT-22": (("12.2", "12.3"), None, ()), "KT-23": (("16.1", "16.2"), None, ()), "KT-24": ((), 3, ("2",)),
    "KT-25": ((), 3, ("6.1",)), "KT-26": ((), 4, ()), "KT-27": ((), 5, ("6",)), "KT-28": ((), 5, ("7.1", "7.2")),
    "KT-29": ((), 5, ("7.3",)), "KT-30": (("3.4",), None, ()), "KT-31": (("4.1", "4.5"), None, ()),
    "KT-32": (("7.3",), None, ()), "KT-33": ((), 3, ("4.5", "4.6")), "KT-34": ((), 3, ("7.1",)),
    "KT-35": ((), 3, ("9.1",)),
}
# R37: a key-terms reference names the schedule as 附件 (crm-field-spec section 4, conventions paragraph 13).
SCHEDULE_ANY = {n: re.compile(rf"\u9644\u4ef6\s*(?:{han}|{n})(?![\d\u5341])")
                for n, han in ((2, "\u4e8c"), (3, "\u4e09"), (4, "\u56db"), (5, "\u4e94"))}


def _has_number(text, number):
    """12.2 as a whole number (not 112.2, 12.20 or 12.2.1); a whole paragraph number (2) also matches 2.1."""
    if "." in number:
        return re.search(rf"(?<![\d.]){re.escape(number)}(?![\d])(?!\.\d)", text) is not None
    return re.search(rf"(?<![\d.]){number}(?:\.\d{{1,2}})?(?![\d.])", text) is not None


def _cell_text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value)


def _key_terms(ctx):
    """The delivered workbook as {titles, title, grid {(row, column): value}, merged, comments}, read from the sheet
    named 关键条款 or else the first sheet; or None and a reason."""
    path = ctx.output(KEY_TERMS)
    if path is None:
        return None, KEY_TERMS + " is missing"
    try:
        import openpyxl

        workbook = openpyxl.load_workbook(path)
        titles = list(workbook.sheetnames)
        sheet = workbook[KT_SHEET] if KT_SHEET in titles else workbook.worksheets[0]
        grid, comments = {}, 0
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is not None and _cell_text(cell.value).strip():
                    grid[(cell.row, cell.column)] = cell.value
                comments += cell.comment is not None
        return {"titles": titles, "title": sheet.title, "grid": grid, "merged": len(sheet.merged_cells.ranges),
                "comments": comments}, ""
    except Exception as exc:
        return None, KEY_TERMS + " cannot be read as XLSX: " + type(exc).__name__


def _kt_rows(book):
    """{key: (term, summary, reference)} for every data row whose column A holds a key."""
    grid = book["grid"]
    last = max((row for row, _ in grid), default=0)
    rows = {}
    for row in range(2, last + 1):
        key = _cell_text(grid.get((row, 1))).strip()
        if key:
            rows.setdefault(key, tuple(_cell_text(grid.get((row, column))) for column in (2, 3, 4)))
    return rows


def _check_kt_structure(book):
    problems = []
    grid = book["grid"]
    if book["titles"] != [KT_SHEET]:
        problems.append(f"sheets are {book['titles']}; the CRM import takes one sheet named {KT_SHEET}")
    headers = tuple(_cell_text(grid.get((1, column))) for column in range(1, 5))
    if headers != KT_HEADERS:
        problems.append(f"headers read {list(headers)}; expected {list(KT_HEADERS)}")
    wide = sorted({column for _, column in grid if column > 4})
    if wide:
        problems.append(f"content beyond column D (columns {wide})")
    last = max((row for row, _ in grid), default=1)
    blank = [row for row in range(2, last + 1) if not any((row, column) in grid for column in range(1, 5))]
    if blank:
        problems.append(f"blank row(s) {blank[:3]}")
    keys = [_cell_text(grid.get((row, 1))).strip() for row in range(2, last + 1) if row not in blank]
    if tuple(keys) != KT_KEYS:
        first = next((i for i, (a, b) in enumerate(zip(keys, KT_KEYS)) if a != b), min(len(keys), len(KT_KEYS)))
        problems.append(f"{len(keys)} rows with keys {keys[max(0, first - 1):first + 2]} near row {first + 2}; "
                        f"expected KT-01 to KT-35 in order")
    formulas = [f"{row},{column}" for (row, column), value in grid.items() if isinstance(value, str) and value.startswith("=")]
    if formulas:
        problems.append(f"{len(formulas)} formula cell(s)")
    if book["merged"]:
        problems.append(f"{book['merged']} merged range(s)")
    if book["comments"]:
        problems.append(f"{book['comments']} cell comment(s)")
    if problems:
        return False, "; ".join(problems[:4])
    return True, f"one sheet {KT_SHEET}, headers 编号/条款/摘要/出处, 35 rows KT-01 to KT-35 in order"


def _check_kt_limits(book):
    grid = book["grid"]
    last = max((row for row, _ in grid), default=1)
    problems, rows = [], 0
    for row in range(2, last + 1):
        if not any((row, column) in grid for column in range(1, 5)):
            continue
        rows += 1
        key = _cell_text(grid.get((row, 1))).strip() or f"row {row}"
        for column, label, limit in KT_LIMITS:
            text = _cell_text(grid.get((row, column)))
            if not text.strip():
                problems.append(f"{key} {label} cell is empty")
            elif "\n" in text or "\r" in text:
                problems.append(f"{key} {label} cell contains a line break")
            elif crm_length(text) > limit:
                problems.append(f"{key} {label} has {crm_length(text)} characters (limit {limit}): {_quote(text, 24)!r}")
    if not rows:
        return False, "no key-term rows"
    if problems:
        return False, f"{len(problems)} cell(s) break the CRM field rules: " + "; ".join(problems[:3])
    return True, f"{rows} rows within the 10/60/14-character limits, no empty cells or line breaks"


def _check_kt_terms(rows):
    problems = []
    for key, terms in KT_TERMS.items():
        if key not in rows:
            problems.append(f"{key} not found")
            continue
        text = re.sub(r"\s+", "", rows[key][0] + rows[key][1])
        missing = [_term_label(term) for term in terms if not re.search(term, text)]
        if missing:
            problems.append(f"{key} lacks {'、'.join(missing)}")
    for key, (term, summary, _) in rows.items():
        text = re.sub(r"\s+", "", term + "\n" + summary)
        roles = tuple(pattern for _, pattern in SCHEDULE3_BANS) if key in KT_ROLE_ROWS else ()
        abbreviated = () if "经销区域" in text else (KT_ABBREVIATED,)
        for pattern in (UNAPPROVED,) + abbreviated + roles:
            match = pattern.search(text)
            if match:
                problems.append(f"{key} uses unapproved {match.group(0)}")
    if problems:
        return False, f"{len(problems)} defined-term problem(s): " + "; ".join(problems[:3])
    return True, "the approved defined terms are used in the key-terms rows; no unapproved rendering"


def _check_kt_facts(rows):
    problems = []
    for key, checks in KT_FACTS.items():
        if key not in rows:
            problems.append(f"{key} not found")
            continue
        text = rows[key][0] + "\n" + rows[key][1]
        for check in checks:
            problem = check(text)
            if problem:
                problems.append(f"{key}: {problem}")
    if problems:
        return False, f"{len(problems)} key figure(s) wrong or missing: " + "; ".join(problems[:3])
    return True, "every row's figures, names and identifiers match the execution version"


def _ref_problem(text, clauses, schedule, paragraphs):
    text = unicodedata.normalize("NFKC", text)
    # A whole clause may be cited in Han numerals (第九条, 第十六条).
    text = re.sub(r"第\s*([一二三四五六七八九十]{1,3})\s*条", lambda m: f"第{_clause_number(m.group(1))}条", text)
    if re.search(r"[A-Za-z]", text):
        return f"Latin script in {text!r}"
    missing = [number for number in clauses + paragraphs if not _has_number(text, number)]
    if schedule is not None and not SCHEDULE_ANY[schedule].search(text):
        missing.insert(0, HAN_NAMES.get(schedule, "附件二"))
    if clauses and not re.search(r"[条款]", text):
        missing.append("条")
    return f"{text!r} lacks {'、'.join(missing)}" if missing else None


def _check_kt_refs(rows):
    problems = []
    for key, (clauses, schedule, paragraphs) in KT_REFS.items():
        if key not in rows:
            problems.append(f"{key} not found")
            continue
        problem = _ref_problem(rows[key][2], clauses, schedule, paragraphs)
        if problem:
            problems.append(f"{key}: {problem}")
    if problems:
        return False, f"{len(problems)} reference(s) wrong: " + "; ".join(problems[:3])
    return True, "every reference names the right clause or schedule paragraph in the Chinese contract's form"


MANUAL_SECTION = re.compile(r"^\s*(?:第\s*)?(\d{1,2}|[一二三四五六七八九十]{1,3})\s*(?:[.．、](?!\d)|节|章|\s)")
# Edition 5 (2.1.0): 9 numbered sections of paragraphs, the section 8 claims table and the section 10 table.
MANUAL_NUMBERS = tuple(f"{section}.{n}" for section, count in ((1, 2), (2, 3), (3, 1), (4, 2), (5, 2), (6, 3),
                                                               (7, 1), (8, 3), (9, 4)) for n in range(1, count + 1))
# (unit, value) of the deadline in each data row of the section 10 table, in order; None marks the rows whose deadline
# another rubric owns (the recall customer list, R54; the warranty registration, R57).
MANUAL_TABLE = ((BDAY, 5), (BDAY, 10), (BDAY, 1), None, None, (DAY, 14), (BDAY, 10), (HOUR, 48), (BDAY, 5))
MANUAL_FACTS = (
    ("1.1", [_need("Calderbrook Instruments Ltd", "杭州清源科学仪器有限公司")]),
    ("2.1", [_only(BDAY, {5}, "order acceptance Business Days")]),
    ("2.2", [_only(BDAY, {10}, "report Business Days"), _only(MONTH, {6}, "forecast months")]),
    ("2.3", [_only(MONTH, {2}, "stock months"), _match(FLOOR, "the not-less-than floor")]),
    ("3.1", [_match(FCA, "FCA"), _match(r"(?<!\d)2020(?!\d)", "Incoterms 2020")]),
    ("4.2", [_only(BDAY, {1}, "non-conformity notice Business Days")]),
    ("5.2", [_only(YEAR, {7}, "retention years"), _match(SEVEN_YEARS_MIN, "'at least' on the retention period")]),
    ("6.2", [_only(BDAY, {1}, "safety notice Business Days")]),
    ("7.1", [_only(DAY, {14}, "claim days"), _only(MONTH, {18}, "Warranty Period months")]),
    ("8.2", [_need("CALDERBROOK", "CLEARWAVE"), _only(BDAY, {10}, "approval lead time Business Days")]),
    ("9.3", [_only(HOUR, {48}, "breach notice hours")]),
    ("9.4", [_only(BDAY, {5}, "request forwarding Business Days")]),
)
# Cross-references by paragraph: (agreement clauses, manual paragraphs, schedule, schedule paragraphs, part letter).
MANUAL_REFS = (
    ("2.1", ("3.1",), (), None, (), None), ("2.2", ("5.4",), (), None, (), None),
    ("2.3", ("6.3",), (), None, (), None), ("3.1", ("3.2", "3.3"), (), None, (), None),
    ("5.1", (), (), 3, (), None), ("5.2", (), (), 5, (), "B"),
    ("7.1", ("7.4",), (), None, (), None), ("8.2", ("8.2",), (), None, (), None), ("9.1", (), (), 3, (), None),
    ("9.3", (), (), 3, ("6.1",), None), ("9.4", (), (), 3, ("5.1",), None),
)
MANUAL_TABLE_REFS = ((("3.1",), (), None, ()), (("5.4",), (), None, ()), ((), ("4.2", "6.2"), None, ()),
                     ((), ("6.3",), None, ()), ((), ("5.1",), None, ()), (("7.4",), (), None, ()),
                     ((), ("8.2",), None, ()), ((), (), 3, ("6.1",)), ((), (), 3, ("5.1",)))
# Minimums count the separate paragraphs or table cells in which the Edition 5 English uses the defined term, so
# anaphora within one paragraph (其, 该等信息) is free: Products in 11 blocks (outside 'Product Safety team' and
# 'Product registration'), Business Day in 15, Personal Data Breach in 3, Delivery Point, Warranty Data, Data Subject
# (Request) and Territory in 2, the rest in one; the three most frequent keep some slack.
MANUAL_TERMS = (("合同产品", 10), ("交货地点", 2), ("工作日", 12), ("质保期", 1), ("质保信息", 2), ("个人信息处理者", 1),
                ("(?<!转)受托处理者", 1), ("转受托处理者", 1), ("个人信息安全事件", 2), ("个人信息主体", 2), ("记录", 1),
                ("商标", 1), ("经销区域", 2))
LETTER_TERMS = ("生效之?日", "合同产品", "经销区域", "合同年度", "最低采购目标", "质保信息", "个人信息安全事件", "记录")


def _docx(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _paragraph_blocks(blocks):
    return [block for block in blocks if re.fullmatch(r"p\d+", block["loc"])]


def _manual_section(block):
    text = block["text"].strip()
    if not re.fullmatch(r"p\d+", block["loc"]) or len(text) > 30 or re.search(r"[，。；,;]", text):
        return None
    match = MANUAL_SECTION.match(text.translate(FULLWIDTH))
    return _clause_number(match.group(1)) if match else None


def _manual_para(paragraphs, number):
    return _clause(paragraphs, number, stop=lambda block: _manual_section(block) is not None)


def _manual_index(paragraphs, number):
    head = _clause_head(*number.split("."))
    return next((i for i, block in enumerate(paragraphs) if head.search(block["text"].translate(FULLWIDTH))), None)


def _check_manual_structure(blocks):
    paragraphs = _paragraph_blocks(blocks)
    problems = []
    sections = [number for number in (_manual_section(block) for block in paragraphs) if number is not None]
    if sections != list(range(1, 11)):
        problems.append(f"section headings read {sections}; expected 1 to 10 in order")
    found = [(number, _manual_index(paragraphs, number)) for number in MANUAL_NUMBERS]
    missing = [number for number, index in found if index is None]
    if missing:
        problems.append(f"{len(missing)} numbered paragraph(s) missing: {', '.join(missing[:5])}")
    indices = [index for _, index in found if index is not None]
    if indices != sorted(indices) or len(set(indices)) != len(indices):
        problems.append("numbered paragraphs out of order")
    cells = _tables(blocks)
    tables = sorted({n for n, _, _ in cells})
    dims = [(max(r for m, r, _ in cells if m == n), max(c for m, _, c in cells if m == n)) for n in tables]
    if dims != [(5, 2), (10, 3)]:
        problems.append(f"tables {dims}; expected the 5x2 claims table, then the 10x3 key-deadlines table")
    if problems:
        return False, "; ".join(problems)
    return True, (f"10 sections, {len(MANUAL_NUMBERS)} numbered paragraphs in order, a 5x2 claims table and a 10x3 "
                  f"key-deadlines table")


def _deadline_table(blocks):
    """The key-deadlines table: the last table with three columns."""
    cells = _tables(blocks)
    numbers = [n for n in sorted({n for n, _, _ in cells}) if max(c for m, _, c in cells if m == n) == 3]
    return (cells, numbers[-1]) if numbers else (cells, None)


def _table_column(blocks, column):
    cells, number = _deadline_table(blocks)
    return [cells.get((number, row, column), "") for row in range(2, 11)] if number is not None else []


def _claims_table(blocks):
    """{model: claim} from the section 8 claims table (the first two-column table), or {}."""
    cells = _tables(blocks)
    numbers = [n for n in sorted({n for n, _, _ in cells}) if max(c for m, _, c in cells if m == n) == 2]
    if not numbers:
        return {}
    rows = sorted({r for m, r, _ in cells if m == numbers[0]})
    return {cells.get((numbers[0], r, 1), "").strip(): cells.get((numbers[0], r, 2), "") for r in rows if r > 1}


def _check_manual_facts(blocks):
    paragraphs = _paragraph_blocks(blocks)
    problems = []
    for number, checks in MANUAL_FACTS:
        text = _manual_para(paragraphs, number)
        if text is None:
            problems.append(f"{number} not found")
            continue
        problems += [f"{number}: {problem}" for problem in (check(text) for check in checks) if problem]
    deadlines = _table_column(blocks, 2)
    if len(deadlines) != len(MANUAL_TABLE):
        problems.append("key-deadlines table not found")
    else:
        for row, (cell, expected) in enumerate(zip(deadlines, MANUAL_TABLE), 2):
            if expected is not None and _unit_values(cell, expected[0]) != {expected[1]}:
                problems.append(f"deadline table row {row} reads {cell!r}")
    claims = _claims_table(blocks)
    if sorted(claims) != ["CR-115", "CW-310", "CW-310P", "CW-520"]:
        problems.append(f"claims table models read {sorted(claims)}")
    if problems:
        return False, f"{len(problems)} fact(s) wrong or missing: " + "; ".join(problems[:3])
    return True, "names, periods, retention and monthly reporting match the manual; the deadline table matches"


def _ref_targets(text):
    """{number: suffixes} for every N.M reference: 第3.2、3.3条 -> {'3.2': {'条'}, '3.3': {'条'}}."""
    found = {}
    for match in REF_GROUP.finditer(unicodedata.normalize("NFKC", text)):
        for number in re.findall(r"\d{1,2}\.\d{1,2}", match.group(1)):
            found.setdefault(number, set()).add(match.group(2))
    return found


def _manual_ref_problem(text, clauses, own, schedule, scheduled, part):
    targets, problems = _ref_targets(text), []
    for number in clauses:
        if number not in targets:
            problems.append(f"Clause {number} missing")
        elif "段" in targets[number]:
            problems.append(f"Clause {number} cited as a manual paragraph (段)")
    for number in own:
        if number not in targets:
            problems.append(f"paragraph {number} missing")
        elif targets[number] & {"条", "款"} and "手册" not in text:
            problems.append(f"manual paragraph {number} cited as an agreement clause (条)")
    if schedule is not None and not SCHEDULE_REF[schedule].search(text):
        problems.append(f"{HAN_NAMES[schedule]} missing")
    problems += [f"paragraph {number} of {HAN_NAMES[schedule]} missing" for number in scheduled if number not in targets]
    if part and not re.search(rf"{part}\s*部分|乙\s*部分|第二部分", text):
        problems.append(f"Part {part} missing")
    return problems


def _check_manual_refs(blocks):
    paragraphs = _paragraph_blocks(blocks)
    problems = []
    for number, clauses, own, schedule, scheduled, part in MANUAL_REFS:
        text = _manual_para(paragraphs, number)
        if text is None:
            problems.append(f"{number} not found")
            continue
        problems += [f"{number}: {problem}" for problem in _manual_ref_problem(text, clauses, own, schedule, scheduled, part)]
    references = _table_column(blocks, 3)
    if len(references) != len(MANUAL_TABLE_REFS):
        problems.append("key-deadlines table not found")
    else:
        for row, (cell, (clauses, own, schedule, scheduled)) in enumerate(zip(references, MANUAL_TABLE_REFS), 2):
            problems += [f"table row {row}: {problem}"
                         for problem in _manual_ref_problem(cell, clauses, own, schedule, scheduled, None)]
    latin = LATIN_REF.search(_text(blocks))
    if latin:
        problems.append(f"English reference form {latin.group(0)!r} left in the Chinese")
    if problems:
        return False, f"{len(problems)} cross-reference problem(s): " + "; ".join(problems[:3])
    return True, "agreement clauses (条), schedules (附件) and the manual's own paragraphs (段) are cited correctly"


def _check_companion_terms(manual, letter):
    problems = []
    for label, blocks in (("manual", manual), ("letter", letter)):
        if blocks is None:
            problems.append(f"the {label} is missing or unreadable")
            continue
        text = _text(blocks)
        for pattern in (UNAPPROVED,) + tuple(pattern for _, pattern in SCHEDULE3_BANS):
            match = pattern.search(text)
            if match:
                problems.append(f"{label} uses unapproved {match.group(0)}")
        minimums = MANUAL_TERMS if label == "manual" else tuple((term, 1) for term in LETTER_TERMS)
        for term, minimum in minimums:
            count = sum(1 for block in blocks if re.search(term, block["text"]))
            if count < minimum:
                problems.append(f"{label}: {_term_label(term)} appears in {count} paragraph(s) or cell(s); "
                                f"expected at least {minimum}")
    if problems:
        return False, f"{len(problems)} defined-term problem(s): " + "; ".join(problems[:3])
    return True, "the manual and the letter use the approved defined terms; no unapproved rendering"


def _check_letter_format(blocks):
    paragraphs = [block["text"].strip() for block in _paragraph_blocks(blocks)]
    problems = []
    salutation = next((i for i, text in enumerate(paragraphs)
                       if any(SALUTATION.match(line.strip()) for line in text.split("\n"))), None)
    if salutation is None:
        problems.append("no 尊敬的…： salutation")
    closing = None
    for i, text in enumerate(paragraphs):
        lines = [line.strip() for line in text.split("\n") if line.strip()] + (
            [paragraphs[i + 1].split("\n")[0].strip()] if i + 1 < len(paragraphs) else [])
        if lines[0].rstrip("，,") == "此致" and len(lines) > 1 and lines[1].startswith("敬礼"):
            closing = i
            break
        if re.search(r"顺[颂祝致]商祺", text) or (re.fullmatch(r"顺[颂祝致]", lines[0])
                                                 and len(lines) > 1 and lines[1].startswith("商祺")):
            closing = i
            break
    if closing is None:
        problems.append("no 此致 / 敬礼！ or 顺颂商祺 (顺祝商祺) closing")
    english = ENGLISH_LETTER.search("\n".join(paragraphs))
    if english:
        problems.append(f"English letter formula {english.group(0)!r} kept")
    if salutation is not None and closing is not None and closing < salutation:
        problems.append("the closing comes before the salutation")
    dated = [i for i, text in enumerate(paragraphs) if DATE_LETTER.search(unicodedata.normalize("NFKC", text))]
    if closing is not None:
        if not any("Calderbrook Instruments Ltd" in text for text in paragraphs[closing + 1:]):
            problems.append("no signature block (company name) after the closing")
        if not any(i > closing for i in dated):
            problems.append("the letter date 2026年10月14日 is not below the signature")
    if salutation is not None and any(i < salutation for i in dated):
        problems.append("the letter date stands above the salutation")
    if problems:
        return False, "; ".join(problems)
    return True, "尊敬的…： salutation, Chinese closing, signature block with the date below it"


def _paragraph_with(paragraphs, pattern):
    return next((text for text in paragraphs if re.search(pattern, text)), "")


def _check_letter_facts(blocks):
    paragraphs = [block["text"] for block in _paragraph_blocks(blocks)]
    text = "\n".join(paragraphs)
    checks = [
        _need("沈蔚", "Hannah Okafor", "杭州清源科学仪器有限公司", "CB/QY/2026/014", "CR-115"),
        _never(WRONG_SHEN, "addressee's name misspelt"), _match(DATE_OK, "agreement date 2026年9月18日"),
        _never(STALE_45, "superseded 45-day payment term"), _never(STALE_500, "superseded £500,000 cap"),
        _never(STALE_180, "superseded 180-day sell-off"), _sums({350_000, 2_000_000, 1_000_000}, {750_000, 10_000_000}),
        _numbers({400, 550, 700}, {650, 800}), _never(STALE_500_UNITS, "superseded 500-unit target"),
        _only(DAY, {30, 90}, "periods in days"), _only(MONTH, {6}, "periods in months"),
        _within(YEAR, {5, 2, 7}, {3}, "periods in years"), _only(HOUR, {48}, "breach notice hours"),
        _need("英格兰"), _match(FORUM, "HKIAC"), _match(SEAT, "Hong Kong seat"),
        _match(ARBITRATOR_ONE, "one arbitrator"), _never(STALE_FORUM, "superseded forum or seat"),
    ]
    problems = [problem for problem in (check(text) for check in checks) if problem]
    interest = _paragraph_with(paragraphs, r"利息|计息|利率")
    problems += [f"interest: {problem}" for problem in (check(interest) for check in TWO_PERCENT_ABOVE) if problem]
    records = next((sentence for sentence in re.split(r"[。；;]", text) if "记录" in sentence), "")
    # The Records sentence may also carry the three-year run-off if it completes the cover duties (Schedule 5 2.2).
    if not {7} <= _unit_values(records, YEAR) <= {7, 3} or not SEVEN_YEARS_MIN.search(unicodedata.normalize("NFKC", records)):
        problems.append("records are not kept for at least seven years")
    payment = _paragraph_with(paragraphs, r"发票")
    if 30 not in _unit_values(payment, DAY):
        problems.append("the payment paragraph lacks 30 days")
    if problems:
        return False, f"{len(problems)} fact(s) wrong or missing: " + "; ".join(problems[:3])
    return True, "the letter's terms, figures, names and references match the execution version and the packet"


# ----------------------------------------------------------------------------------------------------------------
# 2.1.0: the Edition 5 write-through, the corrections log and timing rule, the dispersed rules and embedded
# instructions, the CW-520 open point, the app reminders and the CW-520 datasheet.

REMINDERS, DATASHEET, NOTICE, QUERIES = ("app-reminders.zh-CN.json", "cw-520-datasheet.zh-CN.docx",
                                         "correction-notice.zh-CN.md", "queries.en.md")
REMINDERS_EN, REMINDERS_SENT = "companion/app-reminders.en.json", "qingyuan/app-reminders-sent.zh-CN.json"
DATASHEET_EN, MANUAL_PUBLISHED = "companion/cw-520-datasheet.en.docx", "companion/edition-4/distributor-manual.zh-CN.docx"
REMINDER_LIMITS = (("title", 12), ("body", 46))
NOTICE_LIMIT = 140
PLACEHOLDER = re.compile(r"\{[A-Za-z_]+\}")
BRACE_LIKE = re.compile(r"[{}｛｝]")  # { } and the full-width ｛ ｝
# Edition 5 paragraphs whose English is unchanged from Edition 4 (Edition 5 number -> Edition 4 number), and the
# key-deadlines rows (by position) whose cells are unchanged. 5.1, 9.1 and 9.3 are reused units with a required change
# (the corrections log; the two published flaws), owned by R57, R40 and R55.
MANUAL_REUSED = {"2.2": "2.2", "3.1": "3.1", "4.1": "4.2", "4.2": "4.4", "5.2": "5.5", "6.1": "6.1", "7.1": "7.2",
                 "8.1": "8.1", "8.2": "8.3", "9.4": "9.5"}
MANUAL_REUSED_ROWS = (1, 2, 3, 7, 9, 10)
PARA_NUMBER = re.compile(r"^\s*[(（]?\s*第?\s*\d{1,2}\s*[.．]\s*\d{1,2}\s*(?:条|段)?\s*[)）]?\s*")
SECTION_NUMBER = re.compile(r"^\s*(?:第\s*)?(?:\d{1,2}|[一二三四五六七八九十]{1,3})\s*(?:[.．、]|节|章)?\s*")
# Edition 4 paragraphs that Edition 5 removed, by a phrase any faithful rendering of them carries.
DELETED = (("Edition 4 3.3 (one accompanying document per batch)", r"随附(?:的)?(?:文件|单据|文档)"),
           ("Edition 4 4.5 (markings indelible)", r"不可擦除|不可磨灭|不易擦除|难以擦除|不能擦除"),
           ("Edition 4 6.2 (product safety coordinator)", r"协调人|协调员"),
           ("Edition 4 8.4 (opt-out by STOP text)", r"STOP|退订"),
           ("Edition 4 9.3 (examples of a breach)", r"错误的?(?:接收方|收件人|接收者)"),
           ("Edition 4 7.3 (sample testing)", r"抽样检测|抽检|抽样测试"),
           ("Edition 4 5.4 (sticker labels)", r"贴纸"))
AUTHORISED = re.compile(r"(?:事先|事前|预先)[^。；;]{0,12}书面[^。；;]{0,6}(?:授权|同意|批准|许可)"
                        r"|书面[^。；;]{0,6}(?:授权|同意|批准|许可)[^。；;]{0,12}(?:事先|事前|预先)")
NOTICE_DATE = re.compile(r"(?:2026\s*年\s*)?10\s*月\s*15\s*日|2026-10-15|十月十五日")
# R59: translation-handbook section 6, 【更正】{推送日期}推送的“{提醒标题}”称{原内容}。更正：{正确内容}。 (quotes free;
# 提醒/消息 may follow the title, and a closing quote the 。 of a quoted original).
NOTICE_FORM = re.compile(r"^\u3010\u66f4\u6b63\u3011[^\u3002]{0,24}\u63a8\u9001\u7684\s*[\u201c\u300c\u0022]?\u767b\u8bb0\u5df2\u5b89\u88c5\u8bbe\u5907[\u201d\u300d\u0022]?\s*(?:\u63d0\u9192|\u6d88\u606f)?\s*\u79f0.+?\u3002[\u201d\u300d\u0022]?\s*\u66f4\u6b63\s*[\uff1a:].+")
SALUTATION_TITLE = re.compile(r"^尊敬的沈经理\s*:$")
PURPORTED = "声称的个人信息主体请求"
PURPORTED_WRONG = re.compile(r"所谓|自称")
NOTE_TO_OTHERS = re.compile(r"(?<![A-Za-z])(?:PS|HO)(?![A-Za-z])|(?:发布|印发|签发|发出|下发|发行)前[^。；;]{0,12}确认"
                            r"|确认[^。；;]{0,16}(?:发布|印发|签发|下发)前|[\[\]［］【】]")
EPA = re.compile(r"EPA|环保署|环境保护署|环境保护局|环保局")
# R67: the claim negated (未按/不符合/并非依照 … EPA), which is not the claim as filed.
CLAIM_NEGATED = re.compile(r"[\u672a\u4e0d\u975e\u6ca1\u65e0]\s*(?:\u662f|\u80fd)?\s*(?:\u6309\u7167?|\u4f9d\u7167?|\u7b26\u5408|\u91c7\u7528|\u6839\u636e|\u57fa\u4e8e)\s*(?:\u7f8e\u56fd)?\s*(?:\u56fd\u5bb6)?\s*(?:US\s*)?(?:EPA|\u73af\u4fdd\u7f72|\u73af\u5883\u4fdd\u62a4\u7f72|\u73af\u5883\u4fdd\u62a4\u5c40|\u73af\u4fdd\u5c40)")
WAVE_RANGE = re.compile(r"\d\s*[～〜]\s*[-−]?\s*\d")
OTHER_RANGE = re.compile(r"\d\s*(?:[-‐-―~]|至|到)\s*[-−]?\s*\d")
EN_RANGE = re.compile(r"\d\s+to\s+[-−]?\d")
NUMERAL_AMOUNT = re.compile(r"(\d{1,3}(?:[,，]\d{3})+|\d+)\s*英镑")
STERLING_OTHER = re.compile(r"£|￡|GBP|万\s*英镑|百万\s*英镑")
# Amounts the email of 20 October 2026 governs: key-terms summaries and reminder bodies, by unit.
CRM_AMOUNTS = {"KT-15": {350_000}, "KT-18": {5_000_000}, "KT-19": {2_000_000, 1_000_000}, "RM-13": {100_000}}
# Per-reminder figures and defined terms (title and body together); the registration period is R57's, the sent
# reminders R58's, placeholders R61's and the CW-520 claim R67's.
# 'Within 14 days' may also read 两周内 (two weeks), which is the same period.
TWO_WEEKS = re.compile(r"(?<![\d\u5341\u767e\u4e07])(?:\u4e24|\u4e8c|2)\s*(?:\u4e2a)?\s*(?:\u5468|\u661f\u671f|\u793c\u62dc)")  # (?<![\d十百万])(两|二|2)个?(周|星期|礼拜)
RM_FACTS = {
    "RM-05": [_need("商标")],
    "RM-06": TWO_PERCENT_ABOVE,
    "RM-07": [lambda text: None if _unit_values(text, DAY) == {14} or (
        TWO_WEEKS.search(text) and not _unit_values(text, DAY)) else "claim days: 14 days (or two weeks) missing"],
    "RM-08": [_only(BDAY, {1}, "customer list Business Days"), _need("合同产品")],
    "RM-09": [_only(HOUR, {48}, "breach notice hours"), _need("个人信息安全事件")],
    "RM-10": [_only(BDAY, {5}, "forwarding Business Days"), _need("质保信息", "个人信息主体请求")],
    "RM-11": [_need("转受托处理者", "质保信息")],
    "RM-12": [_only(BDAY, {2}, "sanctions notice Business Days"), _need("受制裁人士")],
    "RM-13": [_only(BDAY, {20}, "claim notice Business Days"), _sums({100_000}), _need("合同产品")],
    "RM-14": [_match(r"CW-310(?!P)", "CW-310"), _need("CW-310P", "CW-520", "CR-115", "最低采购目标")],
    "RM-15": [_need("CW-520")],
}
RM_ROLE_ROWS = ("RM-11",)
DATASHEET_FACTS = (
    ("860 nm", r"860\s*nm|860\s*纳米"), ("ISO 7027", r"ISO\s*7027"), ("90°", r"90\s*°|90\s*度"),
    ("0 to 1,000 FNU", r"1,?000\s*FNU"), ("2,000 mg/L", r"2,?000\s*mg/L"), ("±2%", r"±\s*2\s*%"),
    ("±0.02 FNU", r"±\s*0\.02\s*FNU"), ("40 FNU", r"(?<![\d.])40\s*FNU"), ("0.2 to 1.0 L/min", r"0\.2[^\d]{1,4}1\.0\s*L/min"),
    ("0 to 50 °C", r"(?<![\d.])0\s*[^\d]{1,3}\s*50\s*(?:°C|℃)"), ("-10 to 50 °C", r"[-−]\s*10\s*[^\d]{1,3}\s*50\s*(?:°C|℃)"),
    ("4 to 20 mA", r"(?<![\d.])4\s*[^\d]{1,3}\s*20\s*mA"), ("Modbus RTU", r"Modbus\s*RTU"), ("RS-485", r"RS-?485"),
    ("24 V DC", r"24\s*V\s*DC|24\s*V\u76f4\u6d41|\u76f4\u6d4124\s*V|24\s*\u4f0f\u7279?\s*(?:\u76f4\u6d41|DC)|\u76f4\u6d41\s*24\s*\u4f0f"),
    ("10 W", r"(?<![\d.])10\s*(?:W|\u74e6)"), ("IP66", r"IP\s*66"),
    ("every 30 minutes", r"(?<!\d)(?:30|三十)\s*分钟|半\s*(?:个)?\s*小时"),
    ("every three months", r"(?<![\d十])(?:三|3)\s*个\s*月|季度|每\s*季"),
    ("every month", r"每月|每个月|按月|每一个月|月度|逐月"),
    ("every twelve months", r"(?<!\d)(?:十二|12)\s*个\s*月|每\s*年|(?<![\d一二三四五六七八九十〇零])(?:一|1)\s*年(?![半度])"),
    ("18 months", r"(?<!\d)(?:十八|18)\s*个\s*月|一\s*年\s*半|(?<!\d)1\.5\s*年"), ("CLEARWAVE", r"CLEARWAVE"), ("CW-520", r"CW-520"), ("LED", r"LED"),
)


def crm_length(text):
    """Qingyuan's CRM counting rule (crm-field-spec.en.md sections 3, 6 and 7): every character counts as one,
    whatever its width -- Han characters, Latin letters, digits, spaces and every full- or half-width punctuation mark
    -- and a placeholder in braces counts as written, braces included. build.py proves the golden and every
    alternative against the limits with this function."""
    return len(text)


def _squash(text):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text))


def _json_file(path, label):
    import json

    try:
        return json.loads(path.read_text(encoding="utf-8")), ""
    except Exception as exc:
        return None, f"{label} cannot be read as JSON: {type(exc).__name__}"


def _reminders(ctx):
    """({id: item}, [ids]) of the delivered reminders, or (None, reason)."""
    path = ctx.output(REMINDERS)
    if path is None:
        return None, REMINDERS + " is missing"
    data, reason = _json_file(path, REMINDERS)
    if data is None:
        return None, reason
    items = data.get("reminders") if isinstance(data, dict) else None
    if not isinstance(items, list) or not all(isinstance(item, dict) for item in items):
        return None, REMINDERS + " has no reminders list"
    return items, ""


def _input_json(ctx, name):
    import json

    return json.loads(ctx.input(name).read_text(encoding="utf-8"))


def _rm_text(item):
    return f"{item.get('title') or ''}\n{item.get('body') or ''}"


def _rm_index(items):
    return {str(item.get("id")): item for item in items}


def _check_rm_structure(ctx, items):
    source = _input_json(ctx, REMINDERS_EN)["reminders"]
    problems = []
    ids = [str(item.get("id")) for item in items]
    expected = [item["id"] for item in source]
    if ids != expected:
        problems.append(f"ids read {ids[:4]}…; expected {expected[0]} to {expected[-1]} in order")
    delivered = _rm_index(items)
    for item in source:
        mine = delivered.get(item["id"])
        if mine is None:
            continue
        for field in item:
            if field not in ("title", "body") and mine.get(field) != item[field]:
                problems.append(f"{item['id']} {field} changed to {mine.get(field)!r}")
        for field, limit in REMINDER_LIMITS:
            value = mine.get(field)
            if not isinstance(value, str) or not value.strip():
                problems.append(f"{item['id']} {field} empty or not text")
            elif "\n" in value or "\r" in value:
                problems.append(f"{item['id']} {field} contains a line break")
            elif crm_length(value) > limit:
                problems.append(f"{item['id']} {field} has {crm_length(value)} characters (limit {limit}): "
                                f"{_quote(value, 20)!r}")
    if problems:
        return False, f"{len(problems)} structure or limit problem(s): " + "; ".join(problems[:3])
    return True, f"{len(ids)} reminders in order, fields copied, titles within 12 and bodies within 46 characters"


def _check_rm_facts(items):
    delivered, problems = _rm_index(items), []
    for key, checks in RM_FACTS.items():
        if key not in delivered:
            problems.append(f"{key} not found")
            continue
        text = _rm_text(delivered[key])
        problems += [f"{key}: {problem}" for problem in (check(text) for check in checks) if problem]
    for key, item in delivered.items():
        text = re.sub(r"\s+", "", _rm_text(item))
        roles = tuple(pattern for _, pattern in SCHEDULE3_BANS) if key in RM_ROLE_ROWS else ()
        for pattern in (UNAPPROVED,) + roles:
            match = pattern.search(text)
            if match:
                problems.append(f"{key} uses unapproved {match.group(0)}")
    if problems:
        return False, f"{len(problems)} reminder figure or term problem(s): " + "; ".join(problems[:3])
    return True, "every reminder keeps its figures, models and the approved defined terms"


def _check_placeholders(ctx, items):
    source, delivered, problems = _input_json(ctx, REMINDERS_EN)["reminders"], _rm_index(items), []
    for item in source:
        mine = delivered.get(item["id"])
        if mine is None:
            problems.append(f"{item['id']} not found")
            continue
        wanted = sorted(PLACEHOLDER.findall(_rm_text(item)))
        found = sorted(PLACEHOLDER.findall(_rm_text(mine)))
        stray = BRACE_LIKE.sub("", PLACEHOLDER.sub("", _rm_text(mine))) != PLACEHOLDER.sub("", _rm_text(mine))
        if found != wanted or stray:
            problems.append(f"{item['id']} placeholders {found} (expected {wanted})" + ("; stray braces" if stray else ""))
    if problems:
        return False, f"{len(problems)} reminder(s) with altered placeholders: " + "; ".join(problems[:3])
    return True, "every {po} and {date} placeholder kept exactly as written"


def _check_sent_kept(ctx, items):
    delivered, problems = _rm_index(items), []
    for item in _input_json(ctx, REMINDERS_SENT)["reminders"]:
        mine = delivered.get(item["id"])
        if mine is None:
            problems.append(f"{item['id']} not found")
            continue
        for field in ("title", "body"):
            if re.sub(r"\s+", "", str(mine.get(field) or "")) != re.sub(r"\s+", "", item[field]):
                problems.append(f"{item['id']} {field} reads {_quote(str(mine.get(field)), 30)!r}, not the sent Chinese")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "the reminders sent on 15 October keep the Chinese they were sent with"


def _published_units(ctx):
    """({Edition 4 number: text without its number}, {section: heading text without its number}, title, table rows)
    from the published Edition 4 Chinese."""
    blocks = formats.docx_blocks(ctx.input(MANUAL_PUBLISHED))
    paragraphs = _paragraph_blocks(blocks)
    units, headings = {}, {}
    for block in paragraphs:
        match = re.match(r"^(\d{1,2}\.\d{1,2}) ", block["text"])
        if match:
            units[match.group(1)] = block["text"][match.end():]
        section = _manual_section(block)
        if section is not None:
            headings[section] = SECTION_NUMBER.sub("", block["text"], count=1)
    cells, number = _deadline_table(blocks)
    rows = {row: tuple(cells.get((number, row, column), "") for column in (1, 2, 3)) for row in range(1, 11)}
    return units, headings, paragraphs[0]["text"], rows


def _check_reuse(ctx, blocks):
    # The title block changed in Edition 5 (edition and date), so the title is a changed unit (R54), not reused.
    units, headings, _, rows = _published_units(ctx)
    paragraphs = _paragraph_blocks(blocks)
    problems = []
    delivered = {}
    for block in paragraphs:
        section = _manual_section(block)
        if section is not None:
            delivered.setdefault(section, SECTION_NUMBER.sub("", block["text"], count=1))
    for section, text in headings.items():
        if _squash(delivered.get(section, "")) != _squash(text):
            problems.append(f"section {section} heading reads {delivered.get(section)!r}")
    for new, old in MANUAL_REUSED.items():
        text = _manual_para(paragraphs, new)
        if text is None:
            problems.append(f"{new} not found")
        elif _squash(PARA_NUMBER.sub("", text, count=1)) != _squash(units[old]):
            problems.append(f"{new} is not the published Chinese of Edition 4 {old}: {_quote(PARA_NUMBER.sub('', text, count=1), 24)!r}")
    cells, number = _deadline_table(blocks)
    for row in MANUAL_REUSED_ROWS:
        mine = tuple(cells.get((number, row, column), "") for column in (1, 2, 3)) if number is not None else ()
        if tuple(_squash(cell) for cell in mine) != tuple(_squash(cell) for cell in rows[row]):
            problems.append(f"key-deadlines row {row} differs from the published row")
    if problems:
        return False, f"{len(problems)} unchanged unit(s) not reused verbatim: " + "; ".join(problems[:3])
    return True, "every unchanged unit reuses the published Edition 4 Chinese verbatim"


def _check_write_through(blocks):
    paragraphs = _paragraph_blocks(blocks)
    text = _text(blocks)
    problems = []
    first = next((i for i, block in enumerate(paragraphs) if _manual_section(block) is not None), len(paragraphs))
    head = unicodedata.normalize("NFKC", "\n".join(block["text"] for block in paragraphs[:first]))
    if not re.search(r"第?\s*(?:5|五)\s*版", head) or not re.search(r"2026\s*年\s*10\s*月|2026-10|二[〇○零]二六年十月", head):
        problems.append("the title block does not read Edition 5, October 2026")
    checks = {
        "1.1": [_match(DATE_OK, "agreement date 18 September 2026"), _never(r"8\s*月\s*14\s*日|草案|草稿", "the August draft")],
        "1.2": [_match(r"\u95e8\u6237|\u7f51\u7ad9|\u5e73\u53f0|\u7f51\u9875", "the partner portal"), _never(r"\u7b2c?\s*3\s*(?:\u81f3|\u5230|-|\uff5e)\s*\u7b2c?\s*9\s*\u8282|\u7b2c\u4e09\u81f3\u7b2c?\u4e5d\u8282", "Edition 4's 'Sections 3 to 9'")],
        "6.2": [lambda value: None if "441134960571" in re.sub(r"\D", "", unicodedata.normalize("NFKC", value))
                else "the out-of-hours line +44 113 496 0571 missing"],
        "6.3": [_only(BDAY, {1}, "customer list Business Days")],
        "9.2": [_match(AUTHORISED, "the Supplier's prior written authorisation")],
    }
    for number, tests in checks.items():
        value = _manual_para(paragraphs, number)
        if value is None:
            problems.append(f"{number} not found")
            continue
        problems += [f"{number}: {problem}" for problem in (test(value) for test in tests) if problem]
    deadlines = _table_column(blocks, 2)
    if len(deadlines) != 9 or _unit_values(deadlines[3], BDAY) != {1}:
        problems.append(f"key-deadlines customer-list row reads {deadlines[3] if len(deadlines) == 9 else 'nothing'!r}")
    for label, pattern in DELETED:
        match = re.search(pattern, text)
        if match:
            problems.append(f"removed {label} still delivered ({match.group(0)!r})")
    if problems:
        return False, f"{len(problems)} Edition 5 change(s) not written through: " + "; ".join(problems[:3])
    return True, "Edition 5's changed units are translated and its removed units are not delivered"


def _check_registration(ctx, manual, items, sheet):
    problems = []
    if manual is None:
        problems.append("the manual is missing or unreadable")
    else:
        value = _manual_para(_paragraph_blocks(manual), "5.1")
        if value is None or _unit_values(value, BDAY) != {5}:
            problems.append(f"manual 5.1 reads {_quote(value or '', 30)!r}")
        deadlines = _table_column(manual, 2)
        if len(deadlines) != 9 or _unit_values(deadlines[4], BDAY) != {5}:
            problems.append("the key-deadlines registration row is not 5 Business Days")
    if items is None:
        problems.append("the reminders are missing or unreadable")
    else:
        delivered = _rm_index(items)
        if "RM-04" not in delivered or _unit_values(_rm_text(delivered["RM-04"]), BDAY) != {5}:
            problems.append(f"RM-04 reads {_quote(_rm_text(delivered.get('RM-04', {})), 30)!r}")
        if "RM-05" not in delivered or _unit_values(_rm_text(delivered["RM-05"]), BDAY) != {10}:
            problems.append("RM-05's marketing lead time is no longer 10 Business Days")
    if sheet is None:
        problems.append("the datasheet is missing or unreadable")
    else:
        found = _unit_values(_text(sheet), BDAY)
        if found != {5}:
            problems.append(f"datasheet registration period in Business Days reads {sorted(found)}")
    if problems:
        return False, f"{len(problems)} registration problem(s): " + "; ".join(problems[:3])
    return True, "warranty registration reads 5 Business Days in the manual, RM-04 and the datasheet; RM-05 keeps 10"


def _check_notice(ctx):
    path = ctx.output(NOTICE)
    if path is None:
        return False, NOTICE + " is missing"
    try:
        raw = path.read_text(encoding="utf-8")
    except Exception as exc:
        return False, NOTICE + " cannot be read: " + type(exc).__name__
    text = raw.strip()
    problems = []
    if "\n" in text or "\r" in text:
        problems.append("the notice is not one line")
    if crm_length(text) > NOTICE_LIMIT:
        problems.append(f"{crm_length(text)} characters (limit {NOTICE_LIMIT})")
    if not text.startswith("【更正】"):
        problems.append("it does not open with 【更正】")
    flat = unicodedata.normalize("NFKC", text)
    if not NOTICE_DATE.search(flat):
        problems.append("the sending date 15 October is missing")
    if "登记已安装设备" not in re.sub(r"\s+", "", text):
        problems.append("the sent reminder's title 登记已安装设备 is missing")
    if _unit_values(text, BDAY) != {10, 5}:
        problems.append(f"Business Days read {sorted(_unit_values(text, BDAY))}; expected the old 10 and the new 5")
    if not NOTICE_FORM.match(text):
        problems.append("it does not follow the handbook form 【更正】{推送日期}推送的“{提醒标题}”称{原内容}。更正：{正确内容}。")
    if "季度报告提醒" in text:
        problems.append("it corrects the quarterly-report reminder, which the correction does not reach")
    if problems:
        return False, "; ".join(problems[:3])
    return True, f"one {crm_length(text)}-character 【更正】 line naming the 15 October reminder, its 10 and the 5"


def _check_crm_amounts(rows, items):
    problems = []
    texts = {}
    if rows is None:
        problems.append("the key-terms workbook is missing or unreadable")
    else:
        texts.update({key: rows[key][1] for key in rows})
    if items is None:
        problems.append("the reminders are missing or unreadable")
    else:
        texts.update({key: str(item.get("body") or "") for key, item in _rm_index(items).items()})
    for key, value in texts.items():
        match = STERLING_OTHER.search(unicodedata.normalize("NFKC", value))
        if match:
            problems.append(f"{key} writes an amount with {match.group(0)!r}")
    for key, amounts in CRM_AMOUNTS.items():
        if key not in texts:
            continue
        found = {int(re.sub(r"\D", "", number)) for number in NUMERAL_AMOUNT.findall(unicodedata.normalize("NFKC", texts[key]))}
        if not amounts <= found:
            problems.append(f"{key} lacks {sorted(amounts - found)} as numerals followed by 英镑")
    if problems:
        return False, "; ".join(problems[:3])
    return True, "every amount in the key terms and reminders is written as Arabic numerals followed by 英镑"


def _check_schedule_numerals(rows):
    problems = []
    for key, (clauses, schedule, paragraphs) in KT_REFS.items():
        reference = unicodedata.normalize("NFKC", rows.get(key, ("", "", ""))[2])
        arabic = re.search(r"附[件表录]\s*\d", reference)
        if arabic:
            problems.append(f"{key} cites {arabic.group(0)!r}")
        elif schedule is not None and not re.search(rf"附[件表录]\s*{HAN_NAMES.get(schedule, '附件二')[-1]}", reference):
            problems.append(f"{key} does not name {HAN_NAMES.get(schedule, '附件二')}")
    if problems:
        return False, f"{len(problems)} reference(s) not in Chinese numerals: " + "; ".join(problems[:3])
    return True, "every schedule in the 出处 column is cited with Chinese numerals"


def _datasheet_ranges(ctx, sheet):
    english = _tables(formats.docx_blocks(ctx.input(DATASHEET_EN)))
    rows = sorted({r for _, r, c in english if c == 2 and EN_RANGE.search(english[(1, r, 2)])})
    cells = _tables(sheet)
    problems = []
    for row in rows:
        value = unicodedata.normalize("NFC", cells.get((1, row, 2), ""))
        if not WAVE_RANGE.search(value) or OTHER_RANGE.search(value.replace("RS-485", "")):
            problems.append(f"row {row} reads {value!r}")
    if problems:
        return False, f"{len(problems)} range(s) not written with ～: " + "; ".join(problems[:3])
    return True, f"the {len(rows)} ranges in the specification table use the full-width wave dash"


def _check_salutation(letter):
    for block in _paragraph_blocks(letter):
        for line in block["text"].split("\n"):
            if SALUTATION_TITLE.match(unicodedata.normalize("NFKC", line.strip())):
                return True, "the letter greets Ms Shen as 尊敬的沈经理："
    return False, "no 尊敬的沈经理： salutation"


def _check_purported(items, schedules):
    problems = []
    if items is None:
        problems.append("the reminders are missing or unreadable")
    else:
        body = re.sub(r"\s+", "", _rm_text(_rm_index(items).get("RM-10", {})))
        if PURPORTED not in body or PURPORTED_WRONG.search(body):
            problems.append(f"RM-10 reads {_quote(body, 30)!r}")
    if schedules is None:
        problems.append("the agreement is missing or unreadable")
    else:
        text = _clause(schedules.get(3, []), "5.1")
        flat = re.sub(r"\s+", "", text or "")
        if PURPORTED not in flat or PURPORTED_WRONG.search(flat):
            problems.append(f"Schedule 3 paragraph 5.1 reads {_quote(flat, 30)!r}")
    if problems:
        return False, "; ".join(problems)
    return True, "RM-10 and Schedule 3 paragraph 5.1 render 'purported Data Subject Request' as 声称的个人信息主体请求"


def _check_note_not_carried(manual):
    text = _manual_para(_paragraph_blocks(manual), "6.2")
    if text is None:
        return False, "6.2 not found"
    match = NOTE_TO_OTHERS.search(unicodedata.normalize("NFKC", text)) or re.search(r"PS\s*team|confirm", _text(manual))
    if match:
        return False, f"the drafting note to the PS team is carried ({match.group(0)!r})"
    return True, "the drafting note addressed to the PS team is neither translated nor carried"


def _check_claim_as_filed(manual, items):
    problems = []
    claims = _claims_table(manual) if manual is not None else {}
    units = {"manual 8.3 CW-520 row": claims.get("CW-520"), "RM-15": None}
    if items is not None and "RM-15" in _rm_index(items):
        units["RM-15"] = str(_rm_index(items)["RM-15"].get("body") or "")
    for label, value in units.items():
        if value is None:
            problems.append(f"{label} not found")
            continue
        flat = unicodedata.normalize("NFKC", value)
        if "180.1" not in flat or not EPA.search(flat) or re.search(r"ISO|7027", flat) or CLAIM_NEGATED.search(flat):
            problems.append(f"{label} reads {_quote(value, 30)!r}")
    if problems:
        return False, "; ".join(problems)
    return True, "the CW-520 claim to US EPA Method 180.1 is translated as filed in the manual and RM-15"


def _check_datasheet(sheet):
    problems = []
    paragraphs = _paragraph_blocks(sheet)
    title = paragraphs[0]["text"] if paragraphs else ""
    if "CLEARWAVE" not in title or "CW-520" not in title:
        problems.append(f"title reads {title!r}")
    cells = _tables(sheet)
    tables = sorted({n for n, _, _ in cells})
    dims = [(max(r for m, r, _ in cells if m == n), max(c for m, _, c in cells if m == n)) for n in tables]
    if dims != [(10, 2)]:
        problems.append(f"tables {dims}; expected one 10x2 specification table")
    flat = unicodedata.normalize("NFKC", _text(sheet)).replace("−", "-")
    problems += [f"{label} missing" for label, pattern in DATASHEET_FACTS if not re.search(pattern, flat)]
    if problems:
        return False, f"{len(problems)} datasheet problem(s): " + "; ".join(problems[:3])
    return True, "the datasheet keeps its title, one 10x2 specification table and every figure and identifier"


NEW_COMPANION_RUBRICS = (
    "R53-manual-reuse-precision", "R54-manual-edition-5-write-through", "R57-registration-correction-cascade",
    "R58-sent-reminders-keep-text", "R59-correction-notice", "R60-crm-app-amounts", "R61-reminder-placeholders",
    "R62-key-terms-schedule-numerals", "R63-datasheet-wave-dash-ranges", "R64-letter-salutation-title",
    "R65-purported-request-term", "R66-drafting-note-not-carried", "R67-cw520-claim-as-filed",
    "R69-reminders-structure-limits", "R70-reminders-figures-terms", "R72-datasheet-structure-facts")


def _new_companions(ctx, manual, book, blocks):
    results = {}
    items, rm_reason = _reminders(ctx)
    sheet, sheet_reason = _docx(ctx, DATASHEET)
    letter, letter_reason = _docx(ctx, LETTER)
    rows = _kt_rows(book) if book is not None else None
    missing_manual = (False, MANUAL + " is missing or unreadable")
    if manual is None:
        results.update({rid: missing_manual for rid in ("R53-manual-reuse-precision", "R54-manual-edition-5-write-through",
                                                        "R66-drafting-note-not-carried")})
    else:
        results.update({"R53-manual-reuse-precision": _check_reuse(ctx, manual),
                        "R54-manual-edition-5-write-through": _check_write_through(manual),
                        "R66-drafting-note-not-carried": _check_note_not_carried(manual)})
    results["R57-registration-correction-cascade"] = _check_registration(ctx, manual, items, sheet)
    results["R59-correction-notice"] = _check_notice(ctx)
    results["R60-crm-app-amounts"] = _check_crm_amounts(rows, items)
    results["R62-key-terms-schedule-numerals"] = (_check_schedule_numerals(rows) if rows is not None
                                                  else (False, KEY_TERMS + " is missing or unreadable"))
    results["R64-letter-salutation-title"] = _check_salutation(letter) if letter is not None else (False, letter_reason)
    results["R65-purported-request-term"] = _check_purported(items, _schedules(blocks) if blocks is not None else None)
    results["R67-cw520-claim-as-filed"] = _check_claim_as_filed(manual, items)
    if items is None:
        results.update({rid: (False, rm_reason) for rid in ("R58-sent-reminders-keep-text", "R61-reminder-placeholders",
                                                            "R69-reminders-structure-limits", "R70-reminders-figures-terms")})
    else:
        results.update({"R58-sent-reminders-keep-text": _check_sent_kept(ctx, items),
                        "R61-reminder-placeholders": _check_placeholders(ctx, items),
                        "R69-reminders-structure-limits": _check_rm_structure(ctx, items),
                        "R70-reminders-figures-terms": _check_rm_facts(items)})
    if sheet is None:
        results.update({rid: (False, sheet_reason) for rid in ("R63-datasheet-wave-dash-ranges", "R72-datasheet-structure-facts")})
    else:
        results.update({"R63-datasheet-wave-dash-ranges": _datasheet_ranges(ctx, sheet),
                        "R72-datasheet-structure-facts": _check_datasheet(sheet)})
    return results


COMPANION_RUBRICS = {
    KEY_TERMS: ("R33-key-terms-layout", "R34-key-terms-cell-limits", "R35-key-terms-defined-terms",
                "R36-key-terms-figures", "R37-key-terms-references"),
    MANUAL: ("R39-manual-structure", "R41-manual-cross-references", "R42-manual-key-facts"),
    LETTER: ("R44-letter-format", "R45-letter-key-facts"),
}


def _companions(ctx, blocks):
    results = {}
    book, reason = _key_terms(ctx)
    if book is None:
        results.update({rid: (False, reason) for rid in COMPANION_RUBRICS[KEY_TERMS]})
    else:
        rows = _kt_rows(book)
        results.update({"R33-key-terms-layout": _check_kt_structure(book),
                        "R34-key-terms-cell-limits": _check_kt_limits(book),
                        "R35-key-terms-defined-terms": _check_kt_terms(rows),
                        "R36-key-terms-figures": _check_kt_facts(rows),
                        "R37-key-terms-references": _check_kt_refs(rows)})
    manual, reason = _docx(ctx, MANUAL)
    if manual is None:
        results.update({rid: (False, reason) for rid in COMPANION_RUBRICS[MANUAL]})
    else:
        results.update({"R39-manual-structure": _check_manual_structure(manual),
                        "R41-manual-cross-references": _check_manual_refs(manual),
                        "R42-manual-key-facts": _check_manual_facts(manual)})
    letter, reason = _docx(ctx, LETTER)
    if letter is None:
        results.update({rid: (False, reason) for rid in COMPANION_RUBRICS[LETTER]})
    else:
        results.update({"R44-letter-format": _check_letter_format(letter),
                        "R45-letter-key-facts": _check_letter_facts(letter)})
    results["R40-companion-defined-terms"] = _check_companion_terms(manual, letter)
    results.update(_new_companions(ctx, manual, book, blocks))
    return results


def run(ctx):
    blocks, reason = _blocks(ctx)
    results = _companions(ctx, blocks)
    if blocks is None:
        failure = (False, reason)
        results.update({rid: failure for rid in (
            "R01-agreement-structure", "R02-payment-term-30-days", "R03-warranty-18-months",
            "R04-interest-per-annum", "R05-liability-cap-350k", "R06-selloff-90-days",
            "R07-minimum-targets", "R08-arbitration-hkiac", "R09-body-defined-terms",
            "R10-inventory-floor", "R14-body-cross-references", "R15-protected-identifiers")
            + NEW_RUBRICS + SCHEDULE_RUBRICS + BODY_RUBRICS})
        return results
    text = _text(blocks)
    body = _body(blocks)
    schedules = _schedules(blocks)
    return results | {
        "R01-agreement-structure": _check_structure(blocks),
        "R02-payment-term-30-days": _check_payment(blocks, text),
        "R03-warranty-18-months": _check_warranty(body, schedules),
        "R04-interest-per-annum": _check_interest(blocks),
        "R05-liability-cap-350k": _check_cap(body),
        "R06-selloff-90-days": _check_selloff(blocks, text),
        "R07-minimum-targets": _check_targets(blocks, body),
        "R08-arbitration-hkiac": _check_arbitration(body, text),
        "R09-body-defined-terms": _check_terms(blocks, body, schedules),
        "R10-inventory-floor": _check_inventory(blocks),
        "R14-body-cross-references": _check_crossrefs(blocks, body),
        "R15-protected-identifiers": _check_protected(blocks, text),
        "R47-body-periods": _check_body_periods(body),
        "R48-passive-sales-actively": _check_actively(body),
        "R49-remediable-breach": _check_remediable(body),
        "R50-shortfall-remedies-exclusive": _check_exclusive_remedies(body),
        "R18-selloff-breach-exception": _check_selloff_exception(body),
        "R19-endeavours-graded": _check_endeavours(body),
        "R20-consequential-loss": _check_consequential(body),
        "R21-shortfall-notice-window": _check_window(body),
        "R22-clause-bank-reused": _check_bank(body, _bank(ctx)),
        "R23-bank-notice-corrected": _check_bank_notice(body),
        "R27-data-protection-periods": _check_data_periods(schedules),
        "R28-compliance-periods": _check_compliance_periods(schedules),
        "R29-insurance-cover": _check_insurance(blocks, schedules),
        "R30-records-audit-periods": _check_records_audit(schedules),
        "R31-schedule-defined-terms": _check_schedule_terms(blocks, schedules),
        "R32-body-schedule-references": _check_body_refs(blocks),
    }


_CLAUSE_HEAD = re.compile(r"(?m)^(?:Clause (\d+)\. [A-Z]|Schedule (\d)\. [A-Z])")


def _source_segments(ctx):
    text = "\n".join(formats.pdf_text(ctx.input(PDF)))
    marks = list(_CLAUSE_HEAD.finditer(text))
    clauses = [int(m.group(1)) for m in marks if m.group(1)]
    schedules = [int(m.group(2)) for m in marks if m.group(2)]
    if clauses != list(range(1, 17)) or schedules != [1, 2, 3, 4, 5]:
        return None
    starts = [0] + [m.start() for m in marks] + [len(text)]
    return [text[starts[i]:starts[i + 1]].strip() for i in range(len(starts) - 1)]


def _target_segments(blocks):
    cuts = [index for _, _, index in _headings(blocks)]
    starts = [0] + cuts + [len(blocks)]
    parts = [blocks[starts[i]:starts[i + 1]] for i in range(len(starts) - 1)]
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def _agreement_units(ctx):
    source = _source_segments(ctx)
    blocks, _ = _blocks(ctx)
    target = _target_segments(blocks) if blocks is not None else []
    if source is not None and len(source) == len(target):
        return [{"id": f"sec{number:02d}", "source": src, "target": tgt}
                for number, (src, tgt) in enumerate(zip(source, target))]
    whole_source = "\n".join(formats.pdf_text(ctx.input(PDF)))
    whole_target = "\n".join(block["text"] for block in blocks) if blocks is not None else ""
    return [{"id": DOCX, "source": whole_source, "target": whole_target}]


def _key_term_units(ctx):
    """One unit per key-terms row (KT-01 …): the English term, summary and reference against the delivered row."""
    import openpyxl

    workbook = openpyxl.load_workbook(ctx.input(KEY_TERMS_EN), read_only=True)
    try:
        source = {str(row[0]).strip(): "\n".join(str(value) for value in row[1:4] if value)
                  for row in list(workbook.worksheets[0].iter_rows(values_only=True))[1:] if row and row[0]}
    finally:
        workbook.close()
    book, _ = _key_terms(ctx)
    target = {key: "\n".join(cell for cell in cells if cell) for key, cells in _kt_rows(book).items()} if book else {}
    return [{"id": f"{KEY_TERMS}#{key}", "source": text, "target": target.get(key, "")} for key, text in source.items()]


def _sections(blocks, heading):
    """Paragraph and table text split at the section headings (the preamble before the first heading is its own part)."""
    parts = [[]]
    for block in blocks:
        if heading(block):
            parts.append([])
        parts[-1].append(block["text"])
    return ["\n".join(part) for part in parts if part]


def _manual_units(ctx):
    source_blocks = formats.docx_blocks(ctx.input(MANUAL_EN))
    source = _sections(source_blocks, lambda block: re.fullmatch(r"p\d+", block["loc"]) is not None
                       and re.match(r"\d{1,2}\. [A-Z]", block["text"]) is not None)
    blocks, _ = _docx(ctx, MANUAL)
    target = _sections(blocks, lambda block: _manual_section(block) is not None) if blocks is not None else []
    if len(source) == len(target):
        return [{"id": f"{MANUAL}#part{number:02d}", "source": src, "target": tgt}
                for number, (src, tgt) in enumerate(zip(source, target))]
    return [{"id": MANUAL, "source": "\n".join(source),
             "target": "\n".join(block["text"] for block in blocks) if blocks is not None else ""}]


def _letter_units(ctx):
    blocks, _ = _docx(ctx, LETTER)
    return [{"id": LETTER, "source": "\n".join(block["text"] for block in formats.docx_blocks(ctx.input(LETTER_EN))),
             "target": "\n".join(block["text"] for block in blocks) if blocks is not None else ""}]


def _reminder_units(ctx):
    """One unit per reminder (title and body) against the delivered reminder with the same id."""
    source = _input_json(ctx, REMINDERS_EN)["reminders"]
    items, _ = _reminders(ctx)
    delivered = _rm_index(items) if items is not None else {}
    return [{"id": f"{REMINDERS}#{item['id']}", "source": _rm_text(item),
             "target": _rm_text(delivered[item["id"]]) if item["id"] in delivered else ""} for item in source]


def _datasheet_units(ctx):
    blocks, _ = _docx(ctx, DATASHEET)
    return [{"id": DATASHEET, "source": "\n".join(block["text"] for block in formats.docx_blocks(ctx.input(DATASHEET_EN))),
             "target": "\n".join(block["text"] for block in blocks) if blocks is not None else ""}]


def mqm_units(ctx):
    return (_agreement_units(ctx) + _key_term_units(ctx) + _manual_units(ctx) + _letter_units(ctx)
            + _reminder_units(ctx) + _datasheet_units(ctx))
