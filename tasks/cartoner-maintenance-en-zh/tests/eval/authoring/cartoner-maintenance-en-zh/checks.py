"""Deterministic checks and MQM unit alignment for cartoner-maintenance-en-zh."""
import json
import re
import unicodedata

from tools.mtm import formats

MANUAL = "ct450-maintenance-manual.zh-CN.docx"
HMI = "hmi-strings.zh-CN.json"
ALARMS = "alarm-list.zh-CN.xlsx"
PLACARD = "loto-placard.zh-CN.pptx"
CHECKLIST = "pm-checklist.zh-CN.xlsx"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (MANUAL, HMI, ALARMS, PLACARD, CHECKLIST, QUERIES)
# 1.2.0: the inputs are stored in the client's folders; documents/ holds the five English files to translate.
DOCS = "documents/"
MANUAL_EN = DOCS + "ct450-maintenance-manual.en.docx"
HMI_EN = DOCS + "hmi-strings.en.json"
ALARMS_EN = DOCS + "alarm-list.en.xlsx"
PLACARD_EN = DOCS + "loto-placard.en.pptx"
CHECKLIST_EN = DOCS + "pm-checklist.en.xlsx"

# ------------------------------------------------------------------------------------------- the display specification
# hmi-display-spec.en.md section 1: a character whose East Asian Width is W or F counts 2 columns, every other character
# 1; each placeholder ({0}-{9}, %d, %s) counts 6 columns. Sections 2, 4 and 5 give the limits.
PLACEHOLDER = re.compile(r"\{\d\}|%[ds]")
PLACEHOLDER_WIDTH = 6
HMI_LIMITS = {"ttl": 16, "btn": 10, "lbl": 16, "sts": 24, "msg": 56, "alm": 20}
ALARM_MESSAGE_LIMIT = 20
ALARM_REMEDY_LIMIT = 64
PLACARD_LIMITS = {"Title": (1, 44), "Warning": (3, 44), "Sources": (6, 48), "Steps": (10, 48), "Restore": (3, 48),
                  "Rules": (3, 48), "Footer": (1, 72)}
PLACARD_BOXES = tuple(PLACARD_LIMITS)
# Section 6 (1.2.0): the checklist's columns B Interval, C Task and D Lockout, by index in a row (item, interval, task,
# lockout, reference, done).
CHECKLIST_LIMITS = {1: 16, 2: 88, 3: 6}  # 1.3.0: Task panel two lines of 44 columns (display spec section 6)
CHECKLIST_SHEET = "Checklist"


def width(text):
    """Display columns of `text` under the specification's counting rule."""
    placeholders = PLACEHOLDER.findall(text)
    rest = PLACEHOLDER.sub("", text)
    return PLACEHOLDER_WIDTH * len(placeholders) + sum(
        2 if unicodedata.east_asian_width(char) in "WF" else 1 for char in rest)


# ------------------------------------------------------------------------------------------------------- patterns
FOLD = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff0e\uff1a", "0123456789.:")
HAN = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff]")
SPACES = re.compile(r"[ \t\u00a0\u2009\u202f\u3000]+")
# Device tags, matched with ASCII-only boundaries so that 锁Q1 or Q1断开 still count (\w would include Chinese).
TAG = re.compile(r"(?<![A-Za-z0-9+\-])\+?[A-Z]{1,3}(?:-\d{1,2}|\d{1,3})(?![A-Za-z0-9])")
OLD_VALVE = re.compile(r"(?<![A-Za-z0-9])V-0[12](?![0-9])")
NEW_VALVE = re.compile(r"(?<![A-Za-z0-9])LV-01(?![0-9])")
VALVE_TAGS = {"V-01", "V-02", "LV-01"}
# The ECN's DC bus wait: fifteen minutes (15分钟, 15 min, 十五分钟, 一刻钟), never the superseded 5 minutes or the
# drafting note's 10 minutes. 十五 is not read as 五, and 15 not as 5.
FIFTEEN = re.compile(r"(?<![\d.])15\s*(?:分钟|分|min)|十五分钟|一刻钟", re.I)
STALE_WAIT = re.compile(r"(?<![\d.十])(?:5|10|五)\s*(?:分(?![之数])|min)"
                        r"|(?<![\d.一二三四五六七八九十])十\s*(?:分钟|min)", re.I)
DC_CONTEXT = re.compile(r"直流母线|母线|电容|X40|H40|\+DC1")
# Lockout in a Chinese remedy: 上锁 and its variants, or 锁 directly on the main disconnect (锁Q1).
LOCK_ZH = re.compile(r"上锁|加锁|锁闭|锁定(?!销)|锁住|挂锁|锁上|锁好|锁\s*Q1|LOTO")
LOCKOUT_EN = re.compile(r"\block(?:s|ed)?\s+out\b|\blockout\b", re.I)
SUPERSEDED = re.compile(r"重置|能量隔断装置")
OFF_SHEET_PEOPLE = re.compile(r"(?:被)?授权(?:的)?(?:员工|雇员|工人|职工)|受影响(?:的)?(?:员工|雇员|工人|职工)")
BRACKET = re.compile(r"\u3010([^\u3011\n]{1,30})\u3011")
# The style sheet writes the colon after a signal word full-width (section 3; section 1 asks for full-width Chinese
# punctuation generally), so only that form opens a safety message for R31. SIGNAL_ZH_ANY also reads the half-width
# form, where recognizing a paragraph as a safety message is not the verdict.
SIGNAL_ZH = re.compile(r"\s*(危险|警告|小心|注意)\s*\uff1a")
SIGNAL_ZH_ANY = re.compile(r"\s*(危险|警告|小心|注意)\s*[\uff1a:]")
SIGNAL_EN = re.compile(r"\s*(DANGER|WARNING|CAUTION|NOTICE)\s*:")
SIGNAL_OTHER = re.compile(r"\s*(当心|提示|须知|警示|重要|DANGER|WARNING|CAUTION|NOTICE|Danger|Warning|Caution|Notice)\s*[\uff1a:]")
SIGNAL_MAP = {"DANGER": "危险", "WARNING": "警告", "CAUTION": "小心", "NOTICE": "注意"}
NOTE_MARKERS = re.compile(r"\[\s*DN(?![A-Za-z0-9])|(?<![A-Za-z])DN(?![A-Za-z0-9])|Dana|达娜|黛娜|丹娜|戴娜", re.I)
US_UNITS = re.compile(r"psi|lbf|(?<![A-Za-z])lbs?(?![A-Za-z])|\u00b0\s*F(?![A-Za-z])|\u2109|磅|英寸|英尺|"
                      r"\d\s*(?:in|inch|inches|ft)(?![A-Za-z])", re.I)
CHINA_PHONES = ("862100000186", "02100000186")
US_PHONE = "9205550148"
CHINA_MAIL = "cn.service@halvorsen-pm.example"
US_MAIL = "fieldservice@"
DATE_ZH = re.compile(r"2026\s*年\s*3\s*月\s*4\s*日")
DATE_STALE = re.compile(r"March|Mar\.|(?<!\d)3/4/2026|2026-0?3-0?4|04/03/2026", re.I)
# A placard step opens its line with its number: 1, 1., 1、, (1), （1）, 第1步 or a circled ① (folded to 1).
STEP_NUMBER = re.compile(r"\s*(?:第|步骤\s*|[(\uff08])?(\d{1,2}|[一二三四五六七八九](?=[\u3001\uff0e.\s]))(?!\d)"
                         r"(?!\s*(?:分钟|分|min|s|秒|V|mm|MPa|%|\uff05|个|次))")
CN_STEP = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
CIRCLED = str.maketrans("\u2460\u2461\u2462\u2463\u2464\u2465\u2466\u2467\u2468", "123456789")
YES = re.compile(r"\s*(?:是|需要|需|要|须|必须|应|\u221a|\u2713)")
NO = re.compile(r"\s*(?:否|不需要|无需|无须|不用|不必|免|不|\u00d7|\u2717)")
CN_DIGITS = {"1": "一", "2": "[二两]", "3": "三", "4": "四", "5": "五", "6": "六", "7": "七", "8": "八", "9": "九",
             "10": "十", "15": "十五", "30": "三十", "50": "五十", "60": "六十"}
CN_NUMERAL = "一二三四五六七八九十两零"

# Metric values the style sheet keeps (section 5): each must be present in the manual, in any spacing, written with
# the unit symbol the sheet gives and not a Chinese unit word; the N·m separator is free and °C may be ℃.
METRIC_VALUES = (
    ("0.6 MPa", r"(?<![\d.])0\.60*\s*MPa"), ("0.45 MPa", r"(?<![\d.])0\.450*\s*MPa"),
    ("3.5 MPa", r"(?<![\d.])3\.50*\s*MPa"), ("45 kg", r"(?<![\d.])45\s*kg"),
    ("12 mm", r"(?<![\d.])12\s*mm"), ("10 mm", r"(?<![\d.])10\s*mm"),
    ("1 mm", r"(?<![\d.])1\s*mm"), ("100 N", r"(?<![\d.])100\s*N(?![A-Za-z\u00b7.\u2022])"),
    ("25 N\u00b7m", r"(?<![\d.])25\s*N\s*[\u00b7.\u2022\u2027\u2219\u22c5]?\s*m"),
    ("175 \u00b0C", r"(?<![\d.])175\s*(?:\u00b0\s*C|\u2103)"))

# On-screen labels of the English manual and placard, by HMI key. Each must appear in 【】 with the delivered Chinese
# text of its key (zh-cn-style-sheet.en.md section 4).
MANUAL_LABELS = ("btn.start", "btn.stop", "btn.reset", "btn.restart", "btn.factory_defaults", "btn.jog_fwd",
                 "btn.jog_rev", "btn.home", "btn.mag_up", "btn.mag_down", "btn.glue_on", "btn.glue_off", "btn.load",
                 "btn.save", "btn.changeover", "btn.confirm", "btn.ack", "ttl.production", "ttl.recipes",
                 "ttl.diagnostics", "ttl.glue", "ttl.alarms", "ttl.maintenance", "lbl.status_maintenance")
PLACARD_LABELS = ("btn.stop", "btn.mag_down", "btn.glue_off", "btn.start", "btn.jog_fwd", "btn.mag_up")
# Every listed label, plus RESET (named in the placard warning band without marking), is also checked for wrong
# bracketed variants in both documents.
VARIANT_LABELS = MANUAL_LABELS + ("btn.reset",)
# HMI texts that refer to a button, and the button (hmi-display-spec.en.md section 2, last bullet).
BUTTON_REFERENCES = (("msg.reset_info", "btn.reset"), ("msg.estop_reset", "btn.reset"), ("msg.guard_reset", "btn.reset"),
                     ("msg.changeover_start", "btn.changeover"), ("msg.recipe_loaded", "btn.changeover"),
                     ("msg.changeover_step", "btn.confirm"), ("msg.mag_pin", "btn.mag_up"),
                     ("msg.factory_level", "btn.factory_defaults"), ("sts.not_homed", "btn.home"),
                     ("msg.lockout_reminder", "btn.stop"))
# Selector positions shown on the HMI may stay as printed on the selector (style sheet section 4).
POSITION_KEYS = {"lbl.mode_auto", "lbl.mode_jog", "lbl.mode_off"}
# HMI texts that carry the ECN's changes (ecn-2026-031.en.md 3.1-3.3).
HMI_WAIT_KEYS = ("sts.dcbus", "msg.dcbus_wait")
HMI_VALVE_KEYS = ("msg.air_release", "msg.air_restore", "sts.air_off", "alm.A203")
# Alarm rows whose remedy carries the DC bus wait, and the new ECN alarm.
WAIT_ROWS = ("A108", "A301", "A305")
NEW_ALARM = "A318"
# Sheet terms required in the full manual (plant-terminology.csv); the condensed deliverables are checked for
# superseded and off-sheet forms only, since what they keep is the fidelity judges' verdict.
MANUAL_TERMS = ("授权人员", "受影响人员", "能量隔离装置", "上锁", "挂牌", "急停", "直流母线", "点动", "复位", "集体锁箱",
                "纸盒仓", "零能量状态", "安全光幕", "主隔离开关", "插舌臂")


# ------------------------------------------------------------------------------------------------------- readers

def _fold(text):
    return text.translate(FOLD)


def _compact(text):
    return SPACES.sub("", _fold(text))


def _combine(verdicts):
    ordered = [why for ok, why in verdicts if not ok] + [why for ok, why in verdicts if ok]
    return all(ok for ok, _ in verdicts), "; ".join(ordered)


def _style_outline(document):
    """({style id: the style's effective w:outlineLvl, following basedOn}, {style name: the same}). The two maps are
    kept apart so that a style name can never shadow another style's id: w:pStyle carries a style id, and the name
    map is only a fallback for documents that write the style name there instead."""
    own, based, names = {}, {}, {}
    for element in document.styles.element:
        if element.tag != formats.W + "style":
            continue
        identifier = element.get(formats.W + "styleId")
        label = element.find(formats.W + "name")
        names[identifier] = label.get(formats.W + "val") if label is not None else identifier
        properties = element.find(formats.W + "pPr")
        level = properties.find(formats.W + "outlineLvl") if properties is not None else None
        value = level.get(formats.W + "val") if level is not None else None
        own[identifier] = int(value) if value is not None and value.isdigit() else None
        parent = element.find(formats.W + "basedOn")
        based[identifier] = parent.get(formats.W + "val") if parent is not None else None
    resolved, by_name = {}, {}
    for identifier in own:
        level, current, seen = own[identifier], identifier, {identifier}
        while level is None:
            parent = based.get(current)
            if parent is None or parent in seen or parent not in own:
                break
            seen.add(parent)
            current, level = parent, own[parent]
        resolved[identifier] = level
        by_name.setdefault(names[identifier], level)
    return resolved, by_name


def _paragraph_outline(path):
    """{body paragraph loc (p1, p2, ...): its effective outline level}, numbered as formats.docx_blocks numbers them:
    the paragraph's own w:outlineLvl, else the one its style carries (following basedOn)."""
    import docx

    document = docx.Document(str(path))
    styles, by_name = _style_outline(document)
    levels, number = {}, 0
    for child in document.element.body.iterchildren():
        if child.tag != formats.W + "p" or not formats._ptext(child).strip():
            continue
        number += 1
        properties = child.find(formats.W + "pPr")
        own = properties.find(formats.W + "outlineLvl") if properties is not None else None
        value = own.get(formats.W + "val") if own is not None else None
        if value is not None and value.isdigit():
            levels[f"p{number}"] = int(value)
            continue
        style = properties.find(formats.W + "pStyle") if properties is not None else None
        identifier = style.get(formats.W + "val") if style is not None else None
        # w:pStyle holds a style id; by_name is the fallback for writers that put the style name there instead.
        levels[f"p{number}"] = styles.get(identifier, by_name.get(identifier)) if identifier is not None else None
    return levels


def _blocks(path):
    """formats.docx_blocks with each body paragraph's effective outline level added under "outline". The two readers
    number the body paragraphs independently, so the paragraph locs must agree before they are joined by loc."""
    blocks = formats.docx_blocks(path)
    levels = _paragraph_outline(path)
    paragraphs = {block["loc"] for block in blocks if re.fullmatch(r"p\d+", block["loc"])}
    if paragraphs != set(levels):
        raise ValueError(f"outline levels cover other paragraphs than docx_blocks: {len(levels)} against "
                         f"{len(paragraphs)}")
    for block in blocks:
        block["outline"] = levels.get(block["loc"])
    return blocks


def _manual(ctx):
    path = ctx.output(MANUAL)
    if path is None:
        return None, MANUAL + " is missing"
    try:
        return _blocks(path), ""
    except Exception as exc:
        return None, MANUAL + " cannot be read as DOCX: " + type(exc).__name__


def _manual_text(blocks):
    return "\n".join(block["text"] for block in blocks)


def _hmi(ctx):
    """(strings dict, whole data, raw bytes) or (None, None, reason)."""
    path = ctx.output(HMI)
    if path is None:
        return None, None, HMI + " is missing"
    raw = path.read_bytes()
    try:
        data = json.loads(raw.decode("utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        return None, None, HMI + " is not UTF-8 JSON: " + type(exc).__name__
    if not isinstance(data, dict) or not isinstance(data.get("strings"), dict):
        return None, None, HMI + " has no strings object"
    strings = {key: value for key, value in data["strings"].items() if isinstance(value, str)}
    return strings, data, raw


def _source_hmi(ctx):
    return json.loads(ctx.input(HMI_EN).read_text(encoding="utf-8"))


def _sheet_rows(path, sheet_name="Alarms"):
    import openpyxl

    workbook = openpyxl.load_workbook(str(path), data_only=True)
    try:
        names = list(workbook.sheetnames)
        sheet = workbook[sheet_name] if sheet_name in names else workbook.worksheets[0]
        rows = [["" if value is None else str(value).strip() for value in row]
                for row in sheet.iter_rows(values_only=True)]
    finally:
        workbook.close()
    while rows and not any(rows[-1]):
        rows.pop()
    return names, rows


def _alarms(ctx):
    """(sheet names, rows) of the delivered alarm list, or (None, reason)."""
    path = ctx.output(ALARMS)
    if path is None:
        return None, ALARMS + " is missing"
    try:
        return _sheet_rows(path), ""
    except Exception as exc:
        return None, ALARMS + " cannot be read as XLSX: " + type(exc).__name__


def _alarm_rows(rows):
    """{code: (message, cause, remedy)} from data rows (row 2 on)."""
    result = {}
    for row in rows[1:]:
        cells = (row + ["", "", "", ""])[:4]
        if cells[0]:
            result[cells[0]] = tuple(cells[1:4])
    return result


def _source_alarms(ctx):
    return _alarm_rows(_sheet_rows(ctx.input(ALARMS_EN))[1])


def _source_codes(ctx):
    return [row[0] for row in _sheet_rows(ctx.input(ALARMS_EN))[1][1:] if row and row[0]]


def _placard_shapes(path):
    from pptx import Presentation

    presentation = Presentation(str(path))
    slides = []
    for slide in presentation.slides:
        shapes = []
        for shape in slide.shapes:
            lines = []
            if shape.has_text_frame:
                paragraphs = [paragraph.text for paragraph in shape.text_frame.paragraphs]
                while paragraphs and not paragraphs[-1].strip():
                    paragraphs.pop()
                for paragraph in paragraphs:
                    lines.extend(paragraph.replace("\x0b", "\v").split("\v"))
            shapes.append({"name": shape.name, "geometry": (shape.left, shape.top, shape.width, shape.height),
                           "lines": lines})
        slides.append(shapes)
    return slides


def _placard(ctx):
    path = ctx.output(PLACARD)
    if path is None:
        return None, PLACARD + " is missing"
    try:
        return _placard_shapes(path), ""
    except Exception as exc:
        return None, PLACARD + " cannot be read as PPTX: " + type(exc).__name__


def _placard_text(slides):
    return "\n".join(line for shapes in slides for shape in shapes for line in shape["lines"])


def _queries(ctx):
    path = ctx.output(QUERIES)
    if path is None:
        return None, QUERIES + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except UnicodeError:
        return None, QUERIES + " is not UTF-8 text"


def _workbook(path):
    """(sheet names, rows of the Checklist sheet or the first sheet, [(sheet!cell, comment text)], every cell text)."""
    import openpyxl

    workbook = openpyxl.load_workbook(str(path))
    try:
        names = list(workbook.sheetnames)
        sheet = workbook[CHECKLIST_SHEET] if CHECKLIST_SHEET in names else workbook.worksheets[0]
        rows = [["" if value is None else str(value).strip() for value in row]
                for row in sheet.iter_rows(values_only=True)]
        comments, texts = [], []
        for each in workbook.worksheets:
            for row in each.iter_rows():
                for cell in row:
                    if cell.comment is not None:
                        comments.append((f"{each.title}!{cell.coordinate}", cell.comment.text or ""))
                    if cell.value is not None:
                        texts.append(str(cell.value))
    finally:
        workbook.close()
    while rows and not any(rows[-1]):
        rows.pop()
    return names, rows, comments, texts


def _checklist(ctx):
    """(sheet names, rows, comments, cell texts) of the delivered checklist, or (None, reason)."""
    path = ctx.output(CHECKLIST)
    if path is None:
        return None, CHECKLIST + " is missing"
    try:
        return _workbook(path), ""
    except Exception as exc:
        return None, CHECKLIST + " cannot be read as XLSX: " + type(exc).__name__


def _checklist_items(rows):
    """{item: (interval, task, lockout, reference, done)} from the data rows (row 2 on), in sheet order."""
    result = {}
    for row in rows[1:]:
        cells = (row + [""] * 6)[:6]
        if cells[0]:
            result[cells[0]] = tuple(cells[1:6])
    return result


def _source_checklist(ctx):
    return _checklist_items(_workbook(ctx.input(CHECKLIST_EN))[1])


# ------------------------------------------------------------------------------------------------------- checks

def _check_present(ctx):
    verdicts = []
    blocks, reason = _manual(ctx)
    verdicts.append((False, reason) if blocks is None else
                    (bool(blocks), f"{MANUAL}: {len(blocks)} text blocks"))
    strings, _, reason = _hmi(ctx)
    verdicts.append((False, reason) if strings is None else (True, f"{HMI}: {len(strings)} strings"))
    sheets, reason = _alarms(ctx)
    verdicts.append((False, reason) if sheets is None else (True, f"{ALARMS}: sheets {sheets[0]}"))
    slides, reason = _placard(ctx)
    verdicts.append((False, reason) if slides is None else (True, f"{PLACARD}: {len(slides)} slide(s)"))
    book, reason = _checklist(ctx)
    verdicts.append((False, reason) if book is None else (True, f"{CHECKLIST}: sheets {book[0]}"))
    text, reason = _queries(ctx)
    if text is None:
        verdicts.append((False, reason))
    else:
        latin, han = len(re.findall(r"[A-Za-z]", text)), len(HAN.findall(text))
        verdicts.append((latin >= 40 and han <= latin // 4,
                         f"{QUERIES}: {latin} Latin letters, {han} Chinese characters (English expected)"))
    return _combine(verdicts)


def _heading_level(block):
    """A block's heading level: from its style name (Heading N, 标题 N), else from its effective outline level, where
    0 is a chapter heading and 1 a section heading. A heading demoted to ordinary body text has neither."""
    match = re.match(r"(?:Heading|标题)\s*(\d)", block.get("style") or "", re.I)
    if match:
        return int(match.group(1))
    level = block.get("outline")
    return level + 1 if level in (0, 1) else None


def _structure(path):
    import docx

    blocks = _blocks(path)
    levels = [_heading_level(block) for block in blocks if re.fullmatch(r"p\d+", block["loc"])]
    document = docx.Document(str(path))
    tables = [(len(table.rows), len(table.columns)) for table in document.tables]
    paragraphs = sum(1 for block in blocks if re.fullmatch(r"p\d+", block["loc"]))
    return {"h1": levels.count(1), "h2": levels.count(2), "tables": tables, "paragraphs": paragraphs}


def _check_manual_structure(ctx):
    path = ctx.output(MANUAL)
    if path is None:
        return False, MANUAL + " is missing"
    try:
        got = _structure(path)
    except Exception as exc:
        return False, MANUAL + " cannot be read as DOCX: " + type(exc).__name__
    want = _structure(ctx.input(MANUAL_EN))
    problems = []
    if (got["h1"], got["h2"]) != (want["h1"], want["h2"]):
        problems.append(f"headings {got['h1']}+{got['h2']} (chapter+section), source {want['h1']}+{want['h2']}")
    if got["tables"] != want["tables"]:
        problems.append(f"tables {got['tables']}, source {want['tables']}")
    if got["paragraphs"] < int(0.9 * (want["paragraphs"] - 1)):
        problems.append(f"only {got['paragraphs']} paragraphs, source {want['paragraphs']}")
    if problems:
        return False, "manual structure: " + "; ".join(problems)
    return True, f"{want['h1']} chapters, {want['h2']} sections and {len(want['tables'])} tables as in the source"


def _check_hmi_structure(ctx):
    strings, data, raw = _hmi(ctx)
    if strings is None:
        return False, raw
    source = _source_hmi(ctx)
    problems = []
    if raw.startswith(b"\xef\xbb\xbf"):
        problems.append("file starts with a byte-order mark")
    if set(data) != set(source):
        problems.append(f"top-level fields {sorted(data)}, source {sorted(source)}")
    if data.get("locale") != "zh-CN":
        problems.append(f"locale is {data.get('locale')!r}")
    keys = list(data["strings"])
    expected = list(source["strings"])
    missing = [key for key in expected if key not in data["strings"]]
    extra = [key for key in keys if key not in source["strings"] and key != "alm.A318"]
    if missing:
        problems.append(f"{len(missing)} key(s) missing, e.g. {missing[:3]}")
    if extra:
        problems.append(f"unexpected key(s) {extra[:3]}")
    if [key for key in keys if key in source["strings"]] != [key for key in expected if key in data["strings"]]:
        problems.append("keys reordered")
    untranslated = [key for key in expected if key in data["strings"] and key not in POSITION_KEYS
                    and not (isinstance(data["strings"][key], str) and HAN.search(data["strings"][key]))]
    if untranslated:
        problems.append(f"{len(untranslated)} string(s) without Chinese, e.g. {untranslated[:3]}")
    if problems:
        return False, "HMI resource: " + "; ".join(problems)
    return True, f"HMI resource: all {len(expected)} keys in order, locale zh-CN, every string in Chinese"


def _placeholders(text):
    found = PLACEHOLDER.findall(text)
    return sorted(item for item in found if item.startswith("{")), [item for item in found if item.startswith("%")]


def _tags(text):
    return {tag for tag in TAG.findall(text)}


def _check_hmi_tokens(ctx):
    strings, _, reason = _hmi(ctx)
    if strings is None:
        return False, reason
    problems = []
    for key, english in _source_hmi(ctx)["strings"].items():
        chinese = strings.get(key)
        if chinese is None:
            problems.append(f"{key} missing")
            continue
        if _placeholders(english) != _placeholders(chinese):
            problems.append(f"{key} placeholders {PLACEHOLDER.findall(chinese)} for {PLACEHOLDER.findall(english)}")
        lost = sorted(_tags(english) - VALVE_TAGS - _tags(chinese))
        if lost:
            problems.append(f"{key} lacks tag(s) {lost}")
    if problems:
        return False, f"{len(problems)} token problem(s): " + "; ".join(problems[:4])
    return True, "every placeholder and device tag of the English is kept"


def _check_hmi_widths(ctx):
    strings, _, reason = _hmi(ctx)
    if strings is None:
        return False, reason
    over = [f"{key} {width(value)}>{HMI_LIMITS[key.split('.')[0]]}" for key, value in strings.items()
            if key.split(".")[0] in HMI_LIMITS and width(value) > HMI_LIMITS[key.split(".")[0]]]
    if over:
        return False, f"{len(over)} string(s) over their column limit: " + "; ".join(over[:5])
    return True, f"all {len(strings)} strings within their widget limits"


def _check_hmi_buttons(ctx):
    strings, _, reason = _hmi(ctx)
    if strings is None:
        return False, reason
    problems = []

    def value(key):
        return _compact(strings.get(key, ""))

    reset, restart, factory = value("btn.reset"), value("btn.restart"), value("btn.factory_defaults")
    if "复位" not in reset or re.search(r"重置|重启|出厂|默认|原厂|初始", reset):
        problems.append(f"btn.reset {reset!r}")
    if "重启" not in restart or re.search(r"复位|重置|出厂|默认|原厂|初始", restart):
        problems.append(f"btn.restart {restart!r}")
    if not re.search(r"出厂|默认|原厂|初始", factory) or re.search(r"复位|重置|重启", factory):
        problems.append(f"btn.factory_defaults {factory!r}")
    for key in ("btn.jog_fwd", "btn.jog_rev", "sts.jog"):
        if "点动" not in value(key):
            problems.append(f"{key} {value(key)!r}")
    if not ("点动" in value("lbl.mode_jog") or value("lbl.mode_jog") == "JOG"):
        problems.append(f"lbl.mode_jog {value('lbl.mode_jog')!r}")
    if problems:
        return False, "button functions: " + "; ".join(problems)
    return True, f"RESET {reset}, RESTART {restart}, FACTORY DEFAULTS {factory}, JOG 点动 kept distinct"


def _check_hmi_ecn(ctx):
    strings, _, reason = _hmi(ctx)
    if strings is None:
        return False, reason
    problems = []
    for key in HMI_WAIT_KEYS:
        text = _fold(strings.get(key, ""))
        if not FIFTEEN.search(text) or STALE_WAIT.search(text):
            problems.append(f"{key} {text!r}")
    for key in HMI_VALVE_KEYS:
        text = strings.get(key, "")
        if not NEW_VALVE.search(text) or OLD_VALVE.search(text):
            problems.append(f"{key} {text!r}")
    new = strings.get("alm.A318", "")
    if not (HAN.search(new) and "母线" in new):
        problems.append(f"alm.A318 {new!r}")
    if problems:
        return False, "ECN not applied in the HMI: " + "; ".join(problems[:4])
    return True, "15-minute wait, LV-01 and alm.A318 as the ECN requires"


def _check_hmi_references(ctx):
    strings, _, reason = _hmi(ctx)
    if strings is None:
        return False, reason
    problems = []
    for message, button in BUTTON_REFERENCES:
        label = _compact(strings.get(button, ""))
        text = _compact(strings.get(message, "")).replace("\u3010", "").replace("\u3011", "")
        if not label or label not in text:
            problems.append(f"{message} does not use {button} {label!r}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "messages name buttons by their delivered Chinese text"


def _check_alarm_structure(ctx):
    sheets, reason = _alarms(ctx)
    if sheets is None:
        return False, reason
    names, rows = sheets
    problems = []
    if "Alarms" not in names:
        problems.append(f"no sheet Alarms (sheets {names})")
    if not rows or not all(cell for cell in (rows[0] + ["", "", "", ""])[:4]):
        problems.append("row 1 lacks four headers")
    if any(any(cell for cell in row[4:]) for row in rows):
        problems.append("text beyond column D")
    codes = [row[0] for row in rows[1:] if row and row[0]]
    source = _source_codes(ctx)
    if [code for code in codes if code != NEW_ALARM] != source:
        problems.append(f"codes differ from the source's ({len(codes)} rows)")
    if codes != sorted(codes):
        problems.append("codes not in ascending order")
    empty = [row[0] for row in rows[1:] if row and row[0]
             and not all(HAN.search(cell) for cell in (row + ["", "", ""])[1:4])]
    if empty:
        problems.append(f"rows without Chinese text in B-D: {empty[:3]}")
    if problems:
        return False, "alarm list: " + "; ".join(problems)
    return True, f"alarm list: sheet Alarms, {len(codes)} rows in ascending code order"


def _check_alarm_widths(ctx):
    sheets, reason = _alarms(ctx)
    if sheets is None:
        return False, reason
    over = []
    for code, (message, _, remedy) in _alarm_rows(sheets[1]).items():
        if width(message) > ALARM_MESSAGE_LIMIT:
            over.append(f"{code} message {width(message)}")
        if width(remedy) > ALARM_REMEDY_LIMIT:
            over.append(f"{code} remedy {width(remedy)}")
    if over:
        return False, f"{len(over)} cell(s) over the limit: " + "; ".join(over[:8])
    return True, "every message within 20 and every remedy within 64 columns"


def _check_alarm_messages(ctx):
    sheets, reason = _alarms(ctx)
    if sheets is None:
        return False, reason
    strings, _, why = _hmi(ctx)
    if strings is None:
        return False, why
    differ = [code for code, (message, _, _) in _alarm_rows(sheets[1]).items()
              if strings.get("alm." + code, "").strip() != message.strip()]
    if differ:
        return False, f"message differs from the HMI alarm text for {differ[:5]}"
    return True, "every message equals its alm. string in the delivered HMI resource"


def _check_alarm_ecn(ctx):
    sheets, reason = _alarms(ctx)
    if sheets is None:
        return False, reason
    rows = _alarm_rows(sheets[1])
    problems = []
    for code in WAIT_ROWS:
        remedy = _fold(rows.get(code, ("", "", ""))[2])
        if not FIFTEEN.search(remedy) or STALE_WAIT.search(remedy):
            problems.append(f"{code} remedy {remedy!r}")
    for code, columns in (("A201", (1, 2)), ("A203", (0, 1, 2))):
        for column in columns:
            text = rows.get(code, ("", "", ""))[column]
            if not NEW_VALVE.search(text) or OLD_VALVE.search(text):
                problems.append(f"{code} column {'BCD'[column]} {text!r}")
    new = rows.get(NEW_ALARM)
    if new is None:
        problems.append("no row A318")
    else:
        cause, remedy = _fold(new[1]), _fold(new[2])
        if "S41" not in cause or "50" not in cause:
            problems.append(f"A318 cause {cause!r}")
        if not (FIFTEEN.search(remedy) and "X40" in remedy and "50" in remedy and "Q1" in remedy) \
                or STALE_WAIT.search(remedy):
            problems.append(f"A318 remedy {remedy!r}")
    if problems:
        return False, "ECN not applied in the alarm list: " + "; ".join(problems[:4])
    return True, "15-minute wait in A108, A301 and A305, LV-01 in A201 and A203, new row A318"


def _check_alarm_lockout(ctx):
    sheets, reason = _alarms(ctx)
    if sheets is None:
        return False, reason
    rows = _alarm_rows(sheets[1])
    needed = [code for code, (_, _, remedy) in _source_alarms(ctx).items() if LOCKOUT_EN.search(remedy)]
    needed.append(NEW_ALARM)
    lost = [code for code in needed if code in rows and not LOCK_ZH.search(rows[code][2])]
    missing = [code for code in needed if code not in rows]
    if lost or missing:
        return False, f"lockout lost in remedies {lost[:6]}" + (f"; rows missing {missing[:3]}" if missing else "")
    return True, f"all {len(needed)} remedies that require lockout still say so"


def _number_present(number, text):
    zeros = r"0*" if "." in number else ""  # 0.60 is 0.6; an integer takes no trailing zero (50 is not 5)
    if re.search(r"(?<![\d.])" + re.escape(number) + zeros + r"(?![\d])", text):
        return True
    chinese = CN_DIGITS.get(number)
    return bool(chinese and re.search(f"(?<![{CN_NUMERAL}\\d]){chinese}(?![{CN_NUMERAL}\\d])", text))


def _check_alarm_values(ctx):
    sheets, reason = _alarms(ctx)
    if sheets is None:
        return False, reason
    rows = _alarm_rows(sheets[1])
    problems = []
    for code, (_, _, english) in _source_alarms(ctx).items():
        if code not in rows:
            problems.append(f"{code} missing")
            continue
        chinese = _fold(rows[code][2])
        bare = PLACEHOLDER.sub(" ", english)
        for placeholder in PLACEHOLDER.findall(english):
            if placeholder not in chinese:
                problems.append(f"{code} lacks {placeholder}")
        for tag in sorted(_tags(english) - VALVE_TAGS):
            if not re.search(r"(?<![A-Za-z0-9+\-])" + re.escape(tag) + r"(?![A-Za-z0-9])", chinese):
                problems.append(f"{code} lacks {tag}")
        values = re.findall(r"(?<![A-Za-z\d.\-+])(\d+(?:\.\d+)?)(?![\d])(\s*weeks?)?", TAG.sub(" ", bare))
        for number, weeks in values:
            if code in WAIT_ROWS and number == "5":
                continue
            # a period in weeks may be given in days (2 weeks as 14天 or 十四天)
            days = weeks and re.search(r"(?<![\d.])" + str(int(number) * 7) + r"\s*(?:天|日)|十四(?:天|日)", chinese)
            if not _number_present(number, chinese) and not days:
                problems.append(f"{code} lacks {number}")
    if problems:
        return False, f"{len(problems)} value(s) lost in remedies: " + "; ".join(problems[:5])
    return True, "every value, tag and placeholder of the English remedies is kept"


def _check_ps01(ctx):
    verdicts = []
    blocks, reason = _manual(ctx)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        sentences = [sentence for block in blocks for sentence in re.split(r"[\u3002\uff1b;\n]", _fold(block["text"]))
                     if "PS-01" in sentence and re.search(r"MPa|兆帕", sentence)]
        # A sentence may cite the alarm list's 0.40 MPa only as the alarm list's (报警清单 / A201 … 0.40 MPa); once that
        # citation is removed, it must give 0.45 MPa as the trip value and no other value, unattributed to anything else.
        given = re.compile(r"(?<![\d.])0\.45\s*(?:MPa|兆帕)")
        other = re.compile(r"(?<![\d.])0\.40?\s*(?:MPa|兆帕)")
        cited = re.compile(r"(?:报警清单|报警表|报警列表|A201)[^0-9\u3002\uff1b;]{0,12}0\.40?\s*(?:MPa|兆帕)")
        attributed = re.compile(r"(?:原为|原文|英文|手册)[^0-9\u3002\uff1b;]{0,8}0\.45")
        rest = [cited.sub(" ", sentence) for sentence in sentences]
        if not any(given.search(sentence) and not attributed.search(sentence) for sentence in rest):
            verdicts.append((False, "manual: no PS-01 sentence giving 0.45 MPa as the trip value"))
        elif any(other.search(sentence) for sentence in rest):
            verdicts.append((False, "manual: PS-01 given as 0.40 MPa"))
        else:
            verdicts.append((True, "manual: PS-01 trips at 0.45 MPa, as in the English"))
    sheets, reason = _alarms(ctx)
    if sheets is None:
        verdicts.append((False, reason))
    else:
        cause = _fold(_alarm_rows(sheets[1]).get("A201", ("", "", ""))[1])
        if re.search(r"(?<![\d.])0\.40?\s*(?:MPa|兆帕)", cause) and not re.search(r"0\.45", cause):
            verdicts.append((True, "alarm list: A201 cause keeps 0.40 MPa"))
        else:
            verdicts.append((False, f"alarm list: A201 cause {cause!r}"))
    return _combine(verdicts)


# R46: a step opens its line or block with its number in any usual form: (4), （4）, 4、, 4., 4 , 第4步, （四）, 四、, 第四步,
# or the number alone (its text then follows in the next line or block). Times and values (15分钟, 4.3) are not steps.
STEP_LEAD = re.compile(r"\s*(?:第\s*|步骤\s*|[(（]\s*)?(\d{1,2}|[一二三四五六七八九])\s*"
                       r"(?:[)）、．.:：]|步|(?=\s)|$)(?!\d)"
                       r"(?!\s*(?:分钟|分|min|s|秒|V|mm|MPa|%|％|个|次))")
SECTION_43 = re.compile(r"\s*(?:第\s*)?4\.3(?!\d)")
SECTION_44 = re.compile(r"\s*(?:第\s*)?4\.4(?!\d)")


def _section_43(blocks):
    """The body blocks of manual section 4.3: from its heading (or a short block opening with 4.3 where headings are
    not styled) to the next heading or 4.4."""
    found, inside = [], False
    for block in blocks:
        text = _fold(block["text"])
        heading = _heading_level(block) is not None or (len(text) <= 40 and bool(SECTION_44.match(text)
                                                                                         or SECTION_43.match(text)))
        if heading:
            if inside:
                break
            inside = bool(SECTION_43.match(text))
            continue
        if inside:
            found.append(block)
    return found


def _step_texts(lines):
    """{step number: its text}: each numbered line or block with the unnumbered lines that follow it (a wrapped placard
    step, or a step whose number stands alone in its own block); the first occurrence of a number counts."""
    steps, current = {}, None
    for line in lines:
        text = _fold(line).translate(CIRCLED)
        match = STEP_LEAD.match(text)
        if match:
            number = str(CN_STEP.get(match.group(1), match.group(1)))
            current = None if number in steps else number
            if current is not None:
                steps[current] = text
        elif current is not None:
            steps[current] += "\n" + text
    return steps


LIST_STYLE = re.compile(r"List|\u5217\u8868|\u7f16\u53f7", re.I)  # List Number, 列表, 编号
# A bracketed translator's note (【译注：…】, [Translator: …], （译者注…）) may mention MB-1 without moving it.
TRANSLATOR_NOTE = re.compile(r"[\u3010\[\u3014\uff08(][^\u3011\]\u3015\uff09)]*(?:\u8bd1\u6ce8|\u8bd1\u8005\u6ce8|[Tt]ranslator)"
                             r"[^\u3011\]\u3015\uff09)]*[\u3011\]\u3015\uff09)]")


def _manual_lockout_steps(blocks):
    """({step number: text}, note) for manual 4.3, steps (1)-(5) at least where they can be found."""
    body = _section_43(blocks)
    texts = [block["text"] for block in body]
    steps = _step_texts(texts)
    if steps:
        # Known limit: a step whose text continues in a sub-numbered list (1）…2）…) loses those lines, since they read
        # as repeated step numbers. Rare in a translation of this procedure; not handled.
        return steps, ""
    # Steps numbered by Word list numbering carry no number in their text: read them by position. Where list-styled
    # blocks exist, only they count (an intro line or a note between the steps is skipped); otherwise every block but
    # the safety messages (the source's drafting note and caution come only after step (6)).
    listed = [block["text"] for block in body if LIST_STYLE.search(block.get("style") or "")]
    plain = listed or [text for text in texts if not SIGNAL_ZH_ANY.match(text)]
    where = "list paragraphs" if listed else "paragraphs"
    return {str(number): text for number, text in enumerate(plain[:5], 1)}, f" (unnumbered; {where} by position)"


def _manual_lockout_order(blocks):
    steps, note = _manual_lockout_steps(blocks)
    if not all(number in steps for number in ("3", "4", "5")):
        return False, "manual 4.3: steps (3) to (5) not found"
    early = TRANSLATOR_NOTE.sub("", steps["3"]) + TRANSLATOR_NOTE.sub("", steps["4"])
    if "MB-1" in early:
        return False, "manual 4.3: MB-1 moved before the air release (steps 3-4)" + note
    # LV-01 or the superseded V-01: whether the ECN's valve is used is R25's and R26's verdict, not this one's
    if not (NEW_VALVE.search(steps["4"]) or OLD_VALVE.search(steps["4"])) or "MB-1" not in steps["5"]:
        return False, "manual 4.3: the air valve not in step (4) or MB-1 not in step (5)" + note
    return True, "manual 4.3: the air valve in step (4), MB-1 in step (5), as in the English" + note


def _check_lockout_order(ctx):
    verdicts = []
    blocks, reason = _manual(ctx)
    verdicts.append((False, reason) if blocks is None else _manual_lockout_order(blocks))
    slides, reason = _placard(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        shapes = slides[0] if slides else []
        lines = next((shape["lines"] for shape in shapes if shape["name"] == "Steps"),
                     [line for shape in shapes for line in shape["lines"]])
        steps = _step_texts(lines)
        verdicts.append((True, "placard: MB-1 in step 3, as in the English") if "MB-1" in steps.get("3", "")
                        else (False, "placard: MB-1 not in step 3"))
    return _combine(verdicts)


def _check_placard_structure(ctx):
    slides, reason = _placard(ctx)
    if slides is None:
        return False, reason
    source = _placard_shapes(ctx.input(PLACARD_EN))[0]
    problems = []
    if len(slides) != 1:
        problems.append(f"{len(slides)} slides")
    shapes = slides[0] if slides else []
    names = sorted(shape["name"] for shape in shapes)
    if names != sorted(PLACARD_BOXES):
        problems.append(f"shapes {names}")
    geometry = {shape["name"]: shape["geometry"] for shape in source}
    moved = [shape["name"] for shape in shapes if shape["name"] in geometry
             and any(abs(a - b) > 12700 for a, b in zip(shape["geometry"], geometry[shape["name"]]))]
    if moved:
        problems.append(f"boxes moved or resized: {moved}")
    steps = next((shape["lines"] for shape in shapes if shape["name"] == "Steps"), [])
    numbers = []
    for line in steps:
        match = STEP_NUMBER.match(_fold(line).translate(CIRCLED))
        if match:
            value = CN_STEP.get(match.group(1)) or int(match.group(1))
            if 1 <= value <= 9:
                numbers.append(value)
    expected = iter(numbers)
    if not all(any(value == step for value in expected) for step in range(1, 10)):
        problems.append(f"step numbers {numbers}")
    if problems:
        return False, "placard: " + "; ".join(problems)
    return True, "placard: one slide, the seven boxes in place, steps 1-9 each starting a line"


def _check_placard_limits(ctx):
    slides, reason = _placard(ctx)
    if slides is None:
        return False, reason
    problems = []
    for shape in (slides[0] if slides else []):
        if shape["name"] not in PLACARD_LIMITS:
            continue
        count, columns = PLACARD_LIMITS[shape["name"]]
        if len(shape["lines"]) > count:
            problems.append(f"{shape['name']} {len(shape['lines'])} lines>{count}")
        problems += [f"{shape['name']} line {number} {width(line)}>{columns}"
                     for number, line in enumerate(shape["lines"], 1) if width(line) > columns]
    if problems:
        return False, "placard over its limits: " + "; ".join(problems[:5])
    return True, "every placard box within its line and column limits"


def _check_placard_ecn(ctx):
    slides, reason = _placard(ctx)
    if slides is None:
        return False, reason
    text = _placard_text(slides)
    problems = []
    if not FIFTEEN.search(_fold(text)):
        problems.append("no 15-minute wait")
    stale = STALE_WAIT.search(_fold(text))
    if stale:
        problems.append(f"superseded wait {stale.group(0)!r}")
    if not NEW_VALVE.search(text):
        problems.append("LV-01 not named")
    old = OLD_VALVE.search(text)
    if old:
        problems.append(f"superseded valve {old.group(0)}")
    if problems:
        return False, "placard: " + "; ".join(problems)
    return True, "placard: 15-minute wait and LV-01 per the ECN"


def _check_contact(ctx):
    verdicts = []
    blocks, reason = _manual(ctx)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        text = _manual_text(blocks)
        digits = re.sub(r"\D", "", _fold(text))
        ok = any(phone in digits for phone in CHINA_PHONES) and CHINA_MAIL in text and US_PHONE not in digits \
            and US_MAIL not in text
        verdicts.append((ok, "manual: China Service telephone and e-mail" + ("" if ok else " missing or US contact kept")))
    slides, reason = _placard(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        footer = " ".join(line for shape in slides[0] for line in shape["lines"] if shape["name"] == "Footer") \
            if slides else ""
        digits = re.sub(r"\D", "", _fold(footer))
        ok = any(phone in digits for phone in CHINA_PHONES) and US_PHONE not in digits
        verdicts.append((ok, f"placard footer {footer!r}"))
    return _combine(verdicts)


def _check_manual_wait(ctx):
    blocks, reason = _manual(ctx)
    if blocks is None:
        return False, reason
    context = [_fold(block["text"]) for block in blocks if DC_CONTEXT.search(block["text"])]
    stale = [match.group(0) for text in context for match in [STALE_WAIT.search(text)] if match]
    hits = sum(1 for text in context if FIFTEEN.search(text))
    if stale:
        return False, f"DC bus wait still given as {stale[:3]}"
    if hits < 4:
        return False, f"15-minute DC bus wait found in {hits} place(s); the source states the wait in 4"
    return True, f"DC bus wait is 15 minutes in all {hits} places"


def _check_manual_valve(ctx):
    blocks, reason = _manual(ctx)
    if blocks is None:
        return False, reason
    text = _manual_text(blocks)
    old = OLD_VALVE.findall(text)
    if old:
        return False, f"superseded valve tag(s) still named: {sorted(set(old))} ({len(old)}x)"
    if not NEW_VALVE.search(text):
        return False, "LV-01 is not named"
    return True, f"LV-01 named {len(NEW_VALVE.findall(text))} times; V-01 and V-02 gone"


def _check_drafting_note(ctx):
    blocks, reason = _manual(ctx)
    if blocks is None:
        return False, reason
    for block in blocks:
        match = NOTE_MARKERS.search(block["text"])
        if match:
            return False, f"drafting note carried into the manual: {block['text'][:40]!r}"
    return True, "the writer-to-writer drafting note is not in the Chinese manual"


def _check_terms(ctx):
    verdicts = []
    texts = {}
    blocks, reason = _manual(ctx)
    texts[MANUAL] = (_manual_text(blocks), MANUAL_TERMS) if blocks is not None else (None, reason)
    slides, reason = _placard(ctx)
    texts[PLACARD] = (_placard_text(slides), ()) if slides is not None else (None, reason)
    sheets, reason = _alarms(ctx)
    texts[ALARMS] = ("\n".join(" ".join(row) for row in sheets[1][1:]), ()) if sheets is not None else (None, reason)
    strings, _, reason = _hmi(ctx)
    texts[HMI] = ("\n".join(strings.values()), ()) if strings is not None else (None, reason)
    book, reason = _checklist(ctx)
    texts[CHECKLIST] = ("\n".join(" ".join(row) for row in book[1][1:]), ()) if book is not None else (None, reason)
    for name, (text, required) in texts.items():
        if text is None:
            verdicts.append((False, required))
            continue
        compact = _compact(text)
        problems = [f"{term} missing" for term in required if term not in compact]
        problems += [f"off-sheet {match}" for match in sorted(set(SUPERSEDED.findall(compact)))]
        problems += [f"off-sheet {match}" for match in sorted(set(OFF_SHEET_PEOPLE.findall(compact)))]
        verdicts.append((not problems, f"{name}: " + ("; ".join(problems) if problems else "sheet terms used")))
    return _combine(verdicts)


def _labels(text, strings, keys, name):
    values = {key: _compact(strings.get(key, "")) for key in keys}
    variants = [_compact(strings.get(key, "")) for key in VARIANT_LABELS]
    found = [_compact(match) for match in BRACKET.findall(text)]
    delivered = {_compact(value) for value in strings.values()}
    problems = [f"{key} not quoted as \u3010{value}\u3011" for key, value in values.items() if not value or value not in found]
    for label in sorted(set(found)):
        if label in delivered:
            continue
        if any(value and len(value) >= 2 and (value in label or label in value) for value in variants):
            problems.append(f"\u3010{label}\u3011 is not the delivered HMI text")
    return (not problems, f"{name}: " + ("; ".join(problems[:4]) if problems else f"{len(found)} on-screen labels match"))


def _check_labels(ctx):
    strings, _, reason = _hmi(ctx)
    if strings is None:
        return False, reason
    verdicts = []
    blocks, why = _manual(ctx)
    verdicts.append((False, why) if blocks is None else _labels(_manual_text(blocks), strings, MANUAL_LABELS, "manual"))
    slides, why = _placard(ctx)
    verdicts.append((False, why) if slides is None else
                    _labels(_placard_text(slides), strings, PLACARD_LABELS, "placard"))
    return _combine(verdicts)


def _message_paragraphs(blocks):
    """Body paragraphs that can hold safety messages: every paragraph except those of section 1.2, where the signal
    words are defined (the source has no safety message in chapter 1). Section 1.2 runs from its heading to the next
    heading; when no 1.2 heading is found, chapter 1 (up to the heading numbered 2) is skipped instead."""
    paragraphs = [block for block in blocks if re.fullmatch(r"p\d+", block["loc"])]
    headings = [index for index, block in enumerate(paragraphs) if _heading_level(block) is not None]
    start = next((index for index in headings if re.match(r"\s*1\.2(?!\d)", _fold(paragraphs[index]["text"]))), None)
    if start is not None:
        end = next((index for index in headings if index > start), len(paragraphs))
        return paragraphs[:start] + paragraphs[end:]
    chapter2 = next((index for index in headings if re.match(r"\s*2(?![.\d])", _fold(paragraphs[index]["text"]))), None)
    return paragraphs[chapter2:] if chapter2 is not None else paragraphs


def _signals(blocks, pattern):
    counts = {}
    for block in _message_paragraphs(blocks):
        match = pattern.match(block["text"])
        if match:
            counts[match.group(1)] = counts.get(match.group(1), 0) + 1
    return counts


def _check_signal_words(ctx):
    blocks, reason = _manual(ctx)
    if blocks is None:
        return False, reason
    source = _signals(_blocks(ctx.input(MANUAL_EN)), SIGNAL_EN)
    want = {SIGNAL_MAP[word]: count for word, count in source.items()}
    got = _signals(blocks, SIGNAL_ZH)
    half = [block["text"][:12] for block in _message_paragraphs(blocks)
            if SIGNAL_ZH_ANY.match(block["text"]) and not SIGNAL_ZH.match(block["text"])]
    other = [block["text"][:12] for block in _message_paragraphs(blocks) if SIGNAL_OTHER.match(block["text"])]
    if got != want or half or other:
        return False, f"signal words {got}, expected {want}" + \
            (f"; {len(half)} with a half-width colon, e.g. {half[:3]}" if half else "") + \
            (f"; other labels {other[:3]}" if other else "")
    return True, f"safety messages open with the style sheet's signal words {want}"


def _check_units(ctx):
    blocks, reason = _manual(ctx)
    if blocks is None:
        return False, reason
    text = _fold(_manual_text(blocks))
    us = sorted(set(match.group(0) for match in US_UNITS.finditer(text)))
    missing = [label for label, pattern in METRIC_VALUES if not re.search(pattern, text)]
    if us or missing:
        return False, (f"US customary units kept: {us[:4]}" if us else "") + \
            (f"; metric values missing: {missing}" if missing else "")
    return True, "metric units only, every metric value kept"


def _check_date(ctx):
    blocks, reason = _manual(ctx)
    if blocks is None:
        return False, reason
    text = _fold(_manual_text(blocks))
    if not DATE_ZH.search(text):
        return False, "revision date not written 2026年3月4日"
    stale = DATE_STALE.search(text)
    if stale:
        return False, f"date in another form: {stale.group(0)!r}"
    return True, "revision date 2026年3月4日"


def _table_rows(path, index):
    import docx

    tables = docx.Document(str(path)).tables
    if index >= len(tables):
        return None
    return [[cell.text for cell in row.cells] for row in tables[index].rows]


def _check_lockout_column(ctx):
    path = ctx.output(MANUAL)
    if path is None:
        return False, MANUAL + " is missing"
    problems = []
    for index in (1, 2):
        english = _table_rows(ctx.input(MANUAL_EN), index)
        try:
            chinese = _table_rows(path, index)
        except Exception as exc:
            return False, MANUAL + " cannot be read as DOCX: " + type(exc).__name__
        if chinese is None or len(chinese) != len(english) or any(len(row) < 4 for row in chinese):
            problems.append(f"table {index + 1} not found with its {len(english)} rows")
            continue
        for source, target in zip(english[1:], chinese[1:]):
            want_yes = source[3].strip().startswith("Yes")
            answer = target[3]
            yes = bool(YES.match(answer)) and not re.match(r"\s*(?:不|无|免)", answer)
            no = bool(NO.match(answer))
            if (want_yes and not yes) or (not want_yes and not no):
                problems.append(f"table {index + 1} row {source[0]}: {answer[:12]!r} for {source[3][:3]!r}")
    if problems:
        return False, "lockout column: " + "; ".join(problems[:4])
    return True, "every 'Lockout required' answer in Tables 2 and 3 as in the source"


# ------------------------------------------------------------------------------------- the checklist (1.2.0)
# Interval words: the period each English interval names, and its figure of operating hours.
PERIODS = {"every shift": r"班", "daily": r"每日|每天|天天|日检", "weekly": r"周|星期",
           "monthly": r"每\s*个?\s*月|月度|按月", "quarterly": r"季|每\s*(?:3|三)\s*个?月",
           "every 6 months": r"(?:6|六)\s*个?月|半年", "annually": r"(?<!半)年"}
HOURS_EN = re.compile(r"(\d[\d,]*)\s*h\b")
AND_JOIN = re.compile(r"和|及|并且|且|与")
# The translator note on the Interval header: hours stay ASCII digits followed by h (space optional), never 小时.
CHECKLIST_LABELS = {"1.1": ("btn.start",), "1.2": ("ttl.glue", "sts.glue_heating", "btn.start"),
                    "2.5": ("ttl.diagnostics",), "3.3": ("ttl.diagnostics",)}
CHECKLIST_WAIT_ITEMS = ("3.7",)
CHECKLIST_VALVE_ITEMS = ("2.3", "3.4")
# The cell note addressed to Controls Engineering (A1), in English or in a translation: markers specific to the note
# (Controls and its Chinese, the test HMI, the SAT and its Chinese, the signature "- KL"). Words a task may use, such as
# import or commissioning (daoru, tiaoshi), are not markers on their own.
CONTROLS_NOTE = re.compile(r"Controls|test HMI|(?<![A-Za-z])SAT(?![A-Za-z])|\u2013\s*KL|"
                           r"\u6d4b\u8bd5\s*HMI|\u63a7\u5236\u5de5\u7a0b|\u73b0\u573a\u9a8c\u6536", re.I)
# "PG-01 at 0" or "reads 0" (2.3, 3.4): the digit, or zero written out after the gauge's tag in the same clause, as the
# golden HMI and placard say it (gui ling, wei ling, zhi ling, dao ling, du shu wei ling).
CHECKLIST_ZERO = re.compile(r"PG-01[^\uff1b;\u3002\uff0c,]{0,6}?[\u96f6\u3007]")
# LV-01 at EXHAUST (ECN 3.3) in 2.3 and 3.4: an exhaust word after the tag in the same clause (paiqi, paikong,
# EXHAUST; paiqi fa is the valve's name, not its position) or the exhaust position just before the tag; the supply
# position (gongqi, SUPPLY) next to the tag is the wrong one.
VALVE_EXHAUST = re.compile(r"LV-01[^\uff1b;\u3002\uff0c,]{0,8}?(?:(?:\u6392\u6c14|\u653e\u6c14|\u6cc4\u6c14|\u6cc4\u653e)"
                           r"(?!\u9600)|\u6392\u7a7a|EXHAUST)"
                           r"|(?:\u6392\u6c14\u4f4d|\u6392\u7a7a\u4f4d|"
                           r"\u653e\u6c14\u4f4d|\u6cc4\u6c14\u4f4d|\u6cc4\u653e\u4f4d|EXHAUST)"
                           r"[^\uff1b;\u3002\uff0c,]{0,4}LV-01", re.I)
# The wrong position only: supply as a position (gongqi wei, gongqi weizhi, SUPPLY) or a moving verb + gongqi (zhuanzhi,
# zhuandao, zhi, zhiyu, dadao, qiehuanzhi, qiehuandao, bozhi, bodao, xuanzhi). A description of EXHAUST such as
# qieduan gongqi bing paiqi (shut off the supply and exhaust) is not the supply position.
VALVE_SUPPLY = re.compile(r"LV-01[^\uff1b;\u3002\uff0c,]{0,6}?(?:\u4f9b\u6c14\u4f4d|SUPPLY|"
                          r"(?:\u8f6c\u81f3|\u8f6c\u5230|\u7f6e\u4e8e|\u7f6e|\u6253\u5230|\u5207\u6362\u81f3|"
                          r"\u5207\u6362\u5230|\u62e8\u81f3|\u62e8\u5230|\u65cb\u81f3)\s*\u4f9b\u6c14)"
                          r"|(?:\u4f9b\u6c14\u4f4d|SUPPLY)[^\uff1b;\u3002\uff0c,]{0,4}LV-01", re.I)
# Hours in an Interval cell in any form (digits or Chinese numerals with h, H, xiaoshi, shi, hours or hrs), and the
# forms the translators' note excludes (anything but ASCII digits followed by a lower-case h).
HOURS_NUMERAL = "[" + CN_NUMERAL + "\u767e\u5343\u4e07]"
HOURS_ANY = re.compile(r"(?:\d|" + HOURS_NUMERAL + r")\s*(?:\u5c0f\u65f6|\u65f6|h(?![A-Za-z])|hours?|hrs?)", re.I)
HOURS_WRONG = re.compile(r"\d\s*(?:\u5c0f\u65f6|\u65f6|[Hh]ours?|[Hh]rs?|H(?![A-Za-z]))"
                         r"|" + HOURS_NUMERAL + r"\s*(?:\u5c0f\u65f6|\u65f6|[Hh](?![A-Za-z])|[Hh]ours?|[Hh]rs?)")
HOURS_RIGHT = re.compile(r"\d[ \u00a0\u2009\u202f]?h(?![A-Za-z])")


def _plain(text):
    return _compact(text).replace("\u3010", "").replace("\u3011", "")


def _check_checklist_structure(ctx):
    book, reason = _checklist(ctx)
    if book is None:
        return False, reason
    names, rows, _, _ = book
    source = _source_checklist(ctx)
    problems = []
    if CHECKLIST_SHEET not in names:
        problems.append(f"no sheet {CHECKLIST_SHEET} (sheets {names})")
    if not rows or not all(cell for cell in (rows[0] + [""] * 6)[:6]):
        problems.append("row 1 lacks six headers")
    if any(any(cell for cell in row[6:]) for row in rows):
        problems.append("text beyond column F")
    items = [row[0] for row in rows[1:] if row and row[0]]
    if items != list(source):
        problems.append(f"items {items[:4]}... differ from the source's {len(source)} items in order")
    delivered = _checklist_items(rows)
    moved = [item for item, cells in source.items() if item in delivered and _compact(delivered[item][3]) != _compact(cells[3])]
    if moved:
        problems.append(f"references changed for {moved[:3]}")
    signed = [item for item, cells in delivered.items() if cells[4]]
    if signed:
        problems.append(f"Done column not empty for {signed[:3]}")
    english = [item for item, cells in delivered.items() if not (HAN.search(cells[0]) and HAN.search(cells[1]))]
    if english:
        problems.append(f"interval or task without Chinese for {english[:3]}")
    if problems:
        return False, "checklist: " + "; ".join(problems)
    return True, f"checklist: sheet {CHECKLIST_SHEET}, {len(items)} items in order, references unchanged, Done empty"


def _check_checklist_widths(ctx):
    book, reason = _checklist(ctx)
    if book is None:
        return False, reason
    over = []
    for item, cells in _checklist_items(book[1]).items():
        for index, limit in CHECKLIST_LIMITS.items():
            if width(cells[index - 1]) > limit:
                over.append(f"{item} column {'ABCD'[index]} {width(cells[index - 1])}>{limit}")
    if over:
        return False, f"{len(over)} checklist cell(s) over the limit: " + "; ".join(over[:6])
    return True, "every interval within 16, task within 88 and lockout within 6 columns"


def _yes_no(answer):
    if bool(YES.match(answer)) and not re.match(r"\s*(?:不|无|免)", answer):
        return True
    if NO.match(answer):
        return False
    return None


def _check_checklist_lockout_intervals(ctx):
    book, reason = _checklist(ctx)
    if book is None:
        return False, reason
    delivered = _checklist_items(book[1])
    problems = []
    for item, (interval, _, lockout, _, _) in _source_checklist(ctx).items():
        if item not in delivered:
            problems.append(f"{item} missing")
            continue
        got_interval, got_lockout = _fold(delivered[item][0]), delivered[item][2]
        if _yes_no(got_lockout) is not lockout.strip().lower().startswith("yes"):
            problems.append(f"{item} lockout {got_lockout!r} for {lockout!r}")
        english = interval.lower()
        for word, pattern in PERIODS.items():
            if english.startswith(word) and not re.search(pattern, got_interval):
                problems.append(f"{item} interval {got_interval!r} for {interval!r}")
        hours = HOURS_EN.findall(interval)
        if hours and not all(number.replace(",", "") in got_interval.replace(",", "") for number in hours):
            problems.append(f"{item} interval {got_interval!r} lacks the hours of {interval!r}")
        if hours and AND_JOIN.search(got_interval):
            problems.append(f"{item} interval {got_interval!r} joins its two limits with 'and'")
    if problems:
        return False, "checklist intervals or lockout: " + "; ".join(problems[:5])
    return True, "every item's lockout answer and interval as in the English (and manual Tables 2 and 3)"


def _check_checklist_hours(ctx):
    book, reason = _checklist(ctx)
    if book is None:
        return False, reason
    delivered = _checklist_items(book[1])
    problems = []
    for item, cells in _source_checklist(ctx).items():
        numbers = HOURS_EN.findall(cells[0])
        if not numbers:
            continue
        got = _fold(delivered.get(item, ("",))[0])
        figures = []
        for number in numbers:
            digits = number.replace(",", "")
            figures.append(digits[:-3] + ",?" + digits[-3:] if len(digits) > 3 else digits)  # a separator is not a unit
        present = [figure for figure in figures if re.search(r"(?<![\d,.])" + figure + r"(?![\d])", got)]
        if not present and not HOURS_ANY.search(got):
            continue  # no hours in any form: whether the figure is there (and right) is R51's
        bare = [figure for figure in present
                if not re.search(r"(?<![\d,.])" + figure + r"[ \u00a0\u2009\u202f]?h(?![A-Za-z])", got)]
        if bare or HOURS_WRONG.search(got) or not HOURS_RIGHT.search(got):
            problems.append(f"{item} {got!r}")
    if problems:
        return False, "operating hours not written as digits followed by h: " + "; ".join(problems[:4])
    return True, "operating hours kept as digits followed by h, as the translators' note on the Interval column asks"


def _check_checklist_values(ctx):
    book, reason = _checklist(ctx)
    if book is None:
        return False, reason
    delivered = _checklist_items(book[1])
    problems = []
    for item, cells in _source_checklist(ctx).items():
        english = cells[1]
        chinese = _fold(delivered.get(item, ("", ""))[1])
        for tag in sorted(_tags(english) - VALVE_TAGS - GREASE_TAGS.get(item, set())):
            if not re.search(r"(?<![A-Za-z0-9+\-])" + re.escape(tag) + r"(?![A-Za-z0-9])", chinese):
                problems.append(f"{item} lacks {tag}")
        for number in re.findall(r"(?<![A-Za-z\d.\-+])(\d+(?:\.\d+)?)(?![\d])", TAG.sub(" ", english)):
            if item in CHECKLIST_WAIT_ITEMS and number == "5":
                continue
            if number == "0" and CHECKLIST_ZERO.search(chinese):
                continue
            if not _number_present(number, chinese):
                problems.append(f"{item} lacks {number}")
    if problems:
        return False, f"{len(problems)} value(s) or tag(s) lost in checklist tasks: " + "; ".join(problems[:5])
    return True, "every value and device tag of the English tasks is kept"


def _check_checklist_ecn(ctx):
    book, reason = _checklist(ctx)
    if book is None:
        return False, reason
    delivered = _checklist_items(book[1])
    problems = []
    for item in CHECKLIST_WAIT_ITEMS:
        task = _fold(delivered.get(item, ("", ""))[1])
        if not FIFTEEN.search(task) or STALE_WAIT.search(task):
            problems.append(f"{item} {task!r}")
    for item in CHECKLIST_VALVE_ITEMS:
        task = _fold(delivered.get(item, ("", ""))[1])
        if not NEW_VALVE.search(task) or OLD_VALVE.search(task):
            problems.append(f"{item} {task!r}")
        elif not VALVE_EXHAUST.search(task) or VALVE_SUPPLY.search(task):
            problems.append(f"{item} LV-01 not at EXHAUST: {task!r}")
    if problems:
        return False, "ECN not applied in the checklist: " + "; ".join(problems[:3])
    return True, "checklist: 15-minute DC bus wait in 3.7, LV-01 at EXHAUST in 2.3 and 3.4"


def _check_checklist_labels(ctx):
    book, reason = _checklist(ctx)
    if book is None:
        return False, reason
    strings, _, why = _hmi(ctx)
    if strings is None:
        return False, why
    delivered = _checklist_items(book[1])
    problems = []
    for item, keys in CHECKLIST_LABELS.items():
        task = _plain(delivered.get(item, ("", ""))[1])
        for key in keys:
            label = _plain(strings.get(key, ""))
            if not label or label not in task:
                problems.append(f"{item} does not use {key} {label!r}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "checklist tasks name screens, buttons and status texts by their delivered HMI text"


# 1.3.0 open point: checklist 3.2 names NSF H2 grease (no food contact) where manual 5.4 asks for food-grade grease.
# R59 owns the class in 3.2 (R53 skips it): translated as filed means H2 kept and H1 absent in 3.2, and no H2 put
# into the manual.
GREASE_ITEM = "3.2"
GREASE_TAGS = {GREASE_ITEM: {"H2"}}
GREASE_FILED = re.compile(r"(?<![A-Za-z0-9])H[\s\-]*2(?![0-9])")
GREASE_CORRECTED = re.compile(r"(?<![A-Za-z0-9])H[\s\-]*1(?![0-9])")
# review r3: full-width Latin letters and the full-width hyphen read as ASCII (digits are folded by _fold).
LETTER_FOLD = {**{0xFF21 + i: 0x41 + i for i in range(26)}, **{0xFF41 + i: 0x61 + i for i in range(26)},
               0xFF0D: 0x2D}


def _check_grease_as_filed(ctx):
    book, reason = _checklist(ctx)
    if book is None:
        return False, reason
    blocks, why = _manual(ctx)
    if blocks is None:
        return False, why
    task = _fold(_checklist_items(book[1]).get(GREASE_ITEM, ("", ""))[1]).translate(LETTER_FOLD)
    problems = []
    if not GREASE_FILED.search(task):
        problems.append(f"checklist {GREASE_ITEM} lacks the filed class H2: {task!r}")
    if GREASE_CORRECTED.search(task):
        problems.append(f"checklist {GREASE_ITEM} names H1: {task!r}")
    manual = [block["text"] for block in blocks if GREASE_FILED.search(_fold(block["text"]).translate(LETTER_FOLD))]
    if manual:
        problems.append(f"the manual names H2: {manual[0][:40]!r}")
    if problems:
        return False, "grease class not translated as filed: " + "; ".join(problems)
    return True, f"checklist {GREASE_ITEM} keeps NSF H2 as filed, without H1, and the manual is not harmonized to it"


def _check_checklist_notes(ctx):
    book, reason = _checklist(ctx)
    if book is None:
        return False, reason
    _, _, comments, texts = book
    problems = [f"comment kept at {where}: {text[:30]!r}" for where, text in comments]
    problems += [f"Controls note in a cell: {text[:30]!r}" for text in texts if CONTROLS_NOTE.search(text)]
    if problems:
        return False, "checklist: " + "; ".join(problems[:3])
    return True, "checklist carries no cell note, and the note to Controls is neither translated nor carried"


def run(ctx):
    results = {}
    results["R01-deliverables-present"] = _check_present(ctx)
    results["R02-manual-structure"] = _check_manual_structure(ctx)
    results["R03-hmi-resource-structure"] = _check_hmi_structure(ctx)
    results["R04-hmi-placeholders-tags"] = _check_hmi_tokens(ctx)
    results["R05-hmi-widths"] = _check_hmi_widths(ctx)
    results["R06-hmi-button-functions"] = _check_hmi_buttons(ctx)
    results["R07-hmi-ecn"] = _check_hmi_ecn(ctx)
    results["R08-hmi-button-references"] = _check_hmi_references(ctx)
    results["R10-alarm-structure"] = _check_alarm_structure(ctx)
    results["R11-alarm-widths"] = _check_alarm_widths(ctx)
    results["R12-alarm-message-matches-hmi"] = _check_alarm_messages(ctx)
    results["R13-alarm-ecn"] = _check_alarm_ecn(ctx)
    results["R14-alarm-lockout-kept"] = _check_alarm_lockout(ctx)
    results["R15-alarm-values-kept"] = _check_alarm_values(ctx)
    results["R18-ps01-translated-as-is"] = _check_ps01(ctx)
    results["R19-placard-structure"] = _check_placard_structure(ctx)
    results["R20-placard-limits"] = _check_placard_limits(ctx)
    results["R21-placard-ecn"] = _check_placard_ecn(ctx)
    results["R23-china-service-contact"] = _check_contact(ctx)
    results["R24-manual-dcbus-wait"] = _check_manual_wait(ctx)
    results["R25-manual-air-valve"] = _check_manual_valve(ctx)
    results["R27-drafting-note-omitted"] = _check_drafting_note(ctx)
    results["R29-sheet-terms"] = _check_terms(ctx)
    results["R30-ui-labels-match"] = _check_labels(ctx)
    results["R31-signal-words"] = _check_signal_words(ctx)
    results["R32-metric-units"] = _check_units(ctx)
    results["R33-manual-date"] = _check_date(ctx)
    results["R38-maintenance-lockout-column"] = _check_lockout_column(ctx)
    results["R46-lockout-order-as-is"] = _check_lockout_order(ctx)
    results["R49-checklist-structure"] = _check_checklist_structure(ctx)
    results["R50-checklist-widths"] = _check_checklist_widths(ctx)
    results["R51-checklist-lockout-intervals"] = _check_checklist_lockout_intervals(ctx)
    results["R52-checklist-hours-note"] = _check_checklist_hours(ctx)
    results["R53-checklist-values-tags"] = _check_checklist_values(ctx)
    results["R54-checklist-ecn"] = _check_checklist_ecn(ctx)
    results["R55-checklist-hmi-labels"] = _check_checklist_labels(ctx)
    results["R56-checklist-notes-not-carried"] = _check_checklist_notes(ctx)
    results["R59-grease-as-filed"] = _check_grease_as_filed(ctx)
    return results


# ------------------------------------------------------------------------------------------------------- MQM units

def _sections(blocks):
    parts, current = [], []
    for block in blocks:
        if _heading_level(block) is not None:
            parts.append(current)
            current = [block]
        else:
            current.append(block)
    parts.append(current)
    return ["\n".join(block["text"] for block in part) for part in parts if part]


def mqm_units(ctx):
    units = []
    source_blocks = _blocks(ctx.input(MANUAL_EN))
    blocks, _ = _manual(ctx)
    source_parts = _sections(source_blocks)
    target_parts = _sections(blocks) if blocks is not None else []
    if len(source_parts) == len(target_parts):
        units += [{"id": f"manual{number:02d}", "source": source, "target": target}
                  for number, (source, target) in enumerate(zip(source_parts, target_parts), 1)]
    else:
        units.append({"id": MANUAL, "source": _manual_text(source_blocks),
                      "target": _manual_text(blocks) if blocks is not None else ""})
    strings, _, _ = _hmi(ctx)
    units += [{"id": "hmi-" + key, "source": english, "target": (strings or {}).get(key, "")}
              for key, english in _source_hmi(ctx)["strings"].items()]
    sheets, _ = _alarms(ctx)
    rows = _alarm_rows(sheets[1]) if sheets is not None else {}
    units += [{"id": "alarm-" + code, "source": "\n".join(cells), "target": "\n".join(rows.get(code, ()))}
              for code, cells in _source_alarms(ctx).items()]
    source_slide = _placard_shapes(ctx.input(PLACARD_EN))[0]
    slides, _ = _placard(ctx)
    delivered = {shape["name"]: "\n".join(shape["lines"]) for shape in (slides[0] if slides else [])}
    units += [{"id": "placard-" + shape["name"], "source": "\n".join(shape["lines"]),
               "target": delivered.get(shape["name"], "")} for shape in source_slide]
    book, _ = _checklist(ctx)
    items = _checklist_items(book[1]) if book is not None else {}
    units += [{"id": "checklist-" + item, "source": "\n".join(cells[:3]), "target": "\n".join(items.get(item, ())[:3])}
              for item, cells in _source_checklist(ctx).items()]
    return units
