"""Deterministic checks and MQM unit alignment for data-transfer-zh-en.

Limits follow app/ui-text-spec.zh-CN.md: sections 1 and 3 (characters; placeholders count 12; SMS in GSM-7 septets,
extension characters 2), implemented once in ui_len() and sms_len(); build.py enforces the same limits on the golden
package and the alternatives. Which policy blocks are unchanged, changed, new or removed is computed from the 2025 and
2026 Chinese inputs at run time. Non-ASCII characters in regex and string literals are written as escapes, except CJK
ideographs.
"""
import json
import re

from tools.mtm import formats

CONTRACT, POLICY, ASSESSMENT, INVENTORY, STRINGS, NOTICES, QUERIES = (
    "standard-contract.en.docx", "privacy-policy.en.md", "impact-assessment.en.docx", "data-inventory.en.xlsx",
    "consent-strings.en.json", "user-notices.en.json", "translator-queries.en.md")
DELIVERABLES = (CONTRACT, POLICY, ASSESSMENT, INVENTORY, STRINGS, NOTICES, QUERIES)
SRC_CONTRACT, SRC_ASSESSMENT, SRC_INVENTORY = ("contract/standard-contract.zh-CN.docx", "assessment/pipia-summary.zh-CN.docx",
                                               "assessment/data-inventory.zh-CN.xlsx")
SRC_POLICY, OLD_POLICY_ZH, OLD_POLICY_EN = ("policy/privacy-policy-2026.zh-CN.md", "policy/privacy-policy-2025.zh-CN.md",
                                            "policy/privacy-policy-2025.en.md")
SRC_STRINGS, SRC_NOTICES = "app/consent-strings.zh-CN.json", "app/user-notices.zh-CN.json"

# ------------------------------------------------------------------------------------------- counting rule (spec 1, 3)
PLACEHOLDER = re.compile(r"\{[A-Za-z_][A-Za-z0-9_]*\}")
PLACEHOLDER_LEN = 12
SMS_LIMIT = 160
GSM_BASIC = ("@\u00a3$\u00a5\u00e8\u00e9\u00f9\u00ec\u00f2\u00c7\n\u00d8\u00f8\r\u00c5\u00e5\u0394_\u03a6\u0393\u039b\u03a9\u03a0\u03a8"
             "\u03a3\u0398\u039e\u00c6\u00e6\u00df\u00c9 !\"#\u00a4%&'()*+,-./0123456789:;<=>?\u00a1ABCDEFGHIJKLMNOPQRSTUVWXYZ"
             "\u00c4\u00d6\u00d1\u00dc\u00a7\u00bfabcdefghijklmnopqrstuvwxyz\u00e4\u00f6\u00f1\u00fc\u00e0")
GSM_EXT = "^{}\\[~]|\u20ac\f"


def ui_len(text):
    return len(PLACEHOLDER.sub("x" * PLACEHOLDER_LEN, text))


def sms_len(text):
    return sum(2 if ch in GSM_EXT else 1 for ch in PLACEHOLDER.sub("x" * PLACEHOLDER_LEN, text))


def gsm_bad(text):
    return sorted({ch for ch in PLACEHOLDER.sub("", text) if ch not in GSM_BASIC and ch not in GSM_EXT})


def strings_over(delivered, source):
    """Limit problems of a delivered strings object, measured against the source's maxLen per key."""
    limits = {item["key"]: item["maxLen"] for item in source["strings"]}
    problems = []
    for item in delivered.get("strings", []) if isinstance(delivered, dict) else []:
        if not isinstance(item, dict) or item.get("key") not in limits or not isinstance(item.get("text"), str):
            continue
        size = ui_len(item["text"])
        if size > limits[item["key"]]:
            problems.append(f"{item['key']} {size} characters (limit {limits[item['key']]})")
    return problems


def notices_over(delivered, source):
    limits = {template["id"]: (template["channel"], template["maxLen"]) for template in source["templates"]}
    problems = []
    for template in delivered.get("templates", []) if isinstance(delivered, dict) else []:
        if not isinstance(template, dict) or template.get("id") not in limits:
            continue
        channel, fields = limits[template["id"]]
        for field, limit in fields.items():
            value = template.get(field)
            if not isinstance(value, str):
                continue
            size = sms_len(value) if channel == "sms" else ui_len(value)
            cap = min(limit, SMS_LIMIT) if channel == "sms" else limit
            if size > cap:
                problems.append(f"{template['id']} {field} {size} (limit {cap})")
    return problems


# ------------------------------------------------------------------------------------------- normalisation and patterns
SP = "[\\s\u00a0\u2002\u2009\u200a\u202f]"
QUOTES = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                        "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2013": "-", "\u2014": "-", "\u2212": "-"})
NOT_DIGIT_BEFORE, NOT_DIGIT_AFTER = "(?<![\\d.,])", "(?![\\d]|[.,]\\d)"
M12 = re.compile(NOT_DIGIT_BEFORE + "(?:(?:12|twelve)" + SP + "*-?" + SP + "*(?:calendar" + SP + "+)?months?|(?:1|one)" + SP + "*-?" + SP + "*year)\\b", re.I)
M24 = re.compile(NOT_DIGIT_BEFORE + "(?:(?:24|twenty-four|twenty" + SP + "four)" + SP + "*-?" + SP + "*(?:consecutive" + SP + "+|calendar" + SP + "+)?months?|(?:2|two)" + SP + "*-?" + SP + "*years?)\\b", re.I)
NEW_EMAIL, OLD_EMAIL = "dpo-cn@kestrelyn-analytics.sg", "privacy@kestrelyn-analytics.sg"
MONTHS = "(?:Nov(?:ember|\\.)?)"
END_2027 = re.compile("15(?:th)?" + SP + "*" + MONTHS + ",?" + SP + "*2027|" + MONTHS + SP + "*15(?:th)?,?" + SP + "*2027|2027[-/.]11[-/.]15|15[-/.]11[-/.]2027", re.I)
START_2026 = re.compile("16(?:th)?" + SP + "*" + MONTHS + ",?" + SP + "*2026|" + MONTHS + SP + "*16(?:th)?,?" + SP + "*2026|2026[-/.]11[-/.]16|16[-/.]11[-/.]2026", re.I)
US_FORMS = re.compile(r"\b(?:organiz|authoriz|anonymiz|minimiz|recogniz|utiliz|prioritiz|summariz|categoriz|characteriz|pseudonymiz"
                      r"|standardiz|finaliz|emphasiz|digitiz|optimiz|apologiz|realiz|analyz)\w*|\bbehaviors?\b", re.I)
BRITISH_FORMS = re.compile(r"\b(?:organis|authoris|anonymis|minimis|recognis|utilis|prioritis|summaris|categoris|characteris"
                           r"|pseudonymis|standardis|finalis|digitis|optimis|apologis|realis)(?:e|es|ed|ing|ation|ations|ational)\b"
                           r"|\banalys(?:e|ed|ing)\b|\bbehaviours?\b|\bcolours?\b|\bfavour\w*|\bcentres?\b|\blabour\b", re.I)
SEPARATE = re.compile(r"\bseparate" + SP + "+consent\\b", re.I)
SPECIFIC = re.compile(r"\bspecific" + SP + "+consent\\b", re.I)


def num(value):
    """A figure with or without a thousands separator (comma or any space)."""
    text = f"{value:d}"
    groups = []
    while len(text) > 3:
        groups.insert(0, text[-3:])
        text = text[:-3]
    groups.insert(0, text)
    return NOT_DIGIT_BEFORE + ("[,\u00a0\u2009\u202f ]?".join(groups)) + NOT_DIGIT_AFTER


def norm(text):
    return re.sub(r"\s+", " ", text.translate(QUOTES)).strip()


NUMBER_WORDS = "(?:one|two|three|four|five|six|ten|twelve|fifteen|twenty-four|thirty)"


def figures(text):
    """norm() with legal doubled figures reduced to digits: 'twelve (12) months' and '12 (twelve) months' read '12 months'."""
    text = norm(text)
    text = re.sub(r"\b" + NUMBER_WORDS + r"\s*\((\d[\d,]*)\)", r"\1", text, flags=re.I)
    return re.sub(r"(?<![\d.,])(\d[\d,]*)\s*\(" + NUMBER_WORDS + r"\)", r"\1", text, flags=re.I)


def canon(text):
    """A policy block reduced for reuse comparison: quotes, dashes and spaces normalised, list markers and table-cell
    padding removed, and the glossary's new term mapped back to the superseded one."""
    text = norm(text)
    text = re.sub(r"^\s*(?:[-*+]|\d+[.)])\s+", "", text)
    text = re.sub(r"\s*\|\s*", "|", text)
    return SEPARATE.sub("specific consent", text).lower()


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


# ------------------------------------------------------------------------------------------- readers
def _input_text(ctx, name):
    return ctx.input(name).read_text(encoding="utf-8")


def _input_json(ctx, name):
    return json.loads(_input_text(ctx, name))


def _md_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except UnicodeError:
        return None, name + " is not UTF-8 text"


def _json_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except (ValueError, UnicodeError) as exc:
        return None, name + " is not UTF-8 JSON: " + type(exc).__name__
    if not isinstance(data, dict):
        return None, name + " is not a JSON object"
    return data, ""


def _paragraphs(blocks):
    return [block["text"] for block in blocks if block["loc"].startswith("p")]


def _docx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _docx_input(ctx, name):
    return formats.docx_blocks(ctx.input(name))


def _workbook(path):
    import openpyxl

    return openpyxl.load_workbook(str(path))


def _xlsx_output(ctx):
    path = ctx.output(INVENTORY)
    if path is None:
        return None, INVENTORY + " is missing"
    try:
        return _workbook(path), ""
    except Exception as exc:
        return None, INVENTORY + " cannot be read as XLSX: " + type(exc).__name__


def _blocks(text):
    return [block["text"] for block in formats.md_blocks(text)]


def _strings_map(data):
    return {item.get("key"): item for item in data.get("strings", []) if isinstance(item, dict)} if isinstance(data, dict) else {}


def _notice(data, template_id, field, index=None):
    for template in data.get("templates", []) if isinstance(data, dict) and isinstance(data.get("templates"), list) else []:
        if isinstance(template, dict) and template.get("id") == template_id:
            value = template.get(field)
            if index is not None:
                value = value[index] if isinstance(value, list) and len(value) > index else None
            return value if isinstance(value, str) else None
    return None


# ------------------------------------------------------------------------------------------- policy alignment
def _policy_units(ctx):
    """(new zh blocks, old zh blocks, old en blocks) of the policy inputs."""
    new_zh, old_zh, old_en = (_blocks(_input_text(ctx, name)) for name in (SRC_POLICY, OLD_POLICY_ZH, OLD_POLICY_EN))
    if len(old_zh) != len(old_en):
        raise ValueError("the 2025 Chinese and English policies do not align")
    return new_zh, old_zh, old_en


def _policy_index(new_zh, marker):
    found = [i for i, text in enumerate(new_zh) if marker in text]
    if len(found) != 1:
        raise ValueError(f"policy marker {marker!r} found {len(found)} times")
    return found[0]


def _policy_delivered(ctx):
    text, reason = _md_output(ctx, POLICY)
    if text is None:
        return None, None, reason
    return text, _blocks(text), ""


INCIDENT_MARKER = "如境外接收方发生个人信息泄露等安全事件"  # the published flaw whose fix is judged (R43)
MARK_KESTRELYN_RETENTION = "受理询问和投诉的联系方式"
MARK_HALVIKKO_RETENTION = "Halvikko Sleep Labs Oy 的联系方式"
MARK_INACTIVE = "连续24个月未登录"
MARK_WITHDRAW = "境外接收方应当在收到通知后30日内删除"
MARK_SETTINGS_VIEW = "中查阅\u3001复制\u3001更正您的个人信息"
MARK_SETTINGS_WITHDRAW = "健康数据出境\u201d中点击"
MARK_CONTACT_KESTRELYN = "直接联系 Kestrelyn"
CHANGED_MARKERS = {"更新日期": "date line", "血氧饱和度属于敏感个人信息": "Section 2 first paragraph",
                   "其他个人信息处理者提供您的健康数据": "Section 3 second paragraph",
                   "分别订立个人信息出境标准合同": "Section 4 standard contract paragraph",
                   MARK_WITHDRAW: "Section 4 withdrawal paragraph", MARK_SETTINGS_WITHDRAW: "Section 6 second paragraph"}
CHANGED_OLD = {"更新日期": "更新日期", "血氧饱和度属于敏感个人信息": "运动轨迹\u3001心率数据和睡眠数据属于敏感个人信息",
               "其他个人信息处理者提供您的健康数据": "我们不会向第三方提供您的健康数据",
               "分别订立个人信息出境标准合同": "订立个人信息出境标准合同",
               MARK_WITHDRAW: "并通知其在15个工作日内删除", MARK_SETTINGS_WITHDRAW: "睡眠数据出境"}


def _unit(ctx, marker):
    """(delivered block or whole delivered text if not aligned, aligned?, reason)."""
    text, blocks, reason = _policy_delivered(ctx)
    if text is None:
        return None, False, reason
    new_zh, _, _ = _policy_units(ctx)
    if len(blocks) == len(new_zh):
        return blocks[_policy_index(new_zh, marker)], True, ""
    return text, False, ""


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (POLICY, QUERIES):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (STRINGS, NOTICES):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    for name in (CONTRACT, ASSESSMENT):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    book, reason = _xlsx_output(ctx)
    verdicts.append((book is not None, f"{INVENTORY} opens" if book is not None else reason))
    rows, _, reason = _kt(ctx)
    verdicts.append((rows is not None, f"{KEYTERMS} opens" if rows is not None else reason))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02-R06 structure
ARTICLE = re.compile(r"^Art(?:icle|\.)" + SP + "*(\\d+)\\b", re.I)
APPENDIX = re.compile(r"^(?:Appendix|Annex|Schedule|Attachment|Exhibit)" + SP + "+(1|2|I|II|One|Two)\\b", re.I)
ITEM = re.compile(r"^\((\d+)\)")
REMINDER = "起草提示"


def _check_contract_structure(ctx):
    blocks, reason = _docx_output(ctx, CONTRACT)
    if blocks is None:
        return False, reason
    source = _paragraphs(_docx_input(ctx, SRC_CONTRACT))
    got = _paragraphs(blocks)
    want = len(source) - sum(REMINDER in text for text in source)
    problems = []
    if len(got) not in (want, want + 1):
        problems.append(f"{len(got)} paragraphs; the Chinese has {want} besides the drafting note")
    articles = [int(m.group(1)) for m in (ARTICLE.match(text.strip()) for text in got) if m]
    if articles != list(range(1, 10)):
        problems.append(f"article headings {articles}; Articles 1 to 9 expected in order")
    appendices = [text for text in got if APPENDIX.match(text.strip())]
    if len(appendices) != 2:
        problems.append(f"{len(appendices)} appendix headings; 2 expected")
    else:
        start = got.index(appendices[0])
        end = got.index(appendices[1])
        items = [int(m.group(1)) for m in (ITEM.match(text.strip()) for text in got[start:end]) if m]
        if items != list(range(1, 11)):
            problems.append(f"Appendix 1 items {items}; (1) to (10) expected")
    if problems:
        return False, "contract: " + "; ".join(problems)
    return True, f"contract: {len(got)} paragraphs, Articles 1-9, Appendix 1 items (1)-(10), Appendix 2"


def _tables(blocks):
    tables = {}
    for block in blocks:
        match = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            number, row, column = map(int, match.groups())
            shape = tables.setdefault(number, [0, 0])
            shape[0], shape[1] = max(shape[0], row), max(shape[1], column)
    return [tuple(shape) for _, shape in sorted(tables.items())]


def _check_assessment_structure(ctx):
    blocks, reason = _docx_output(ctx, ASSESSMENT)
    if blocks is None:
        return False, reason
    source = _docx_input(ctx, SRC_ASSESSMENT)
    problems = []
    if len(_paragraphs(blocks)) != len(_paragraphs(source)):
        problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {len(_paragraphs(source))}")
    if _tables(blocks) != _tables(source):
        problems.append(f"tables {_tables(blocks)}; the Chinese has {_tables(source)}")
    if problems:
        return False, "impact assessment: " + "; ".join(problems)
    return True, "impact assessment: paragraphs and the risk table as in the Chinese"


HEADING = re.compile(r"(#{1,6})\s")


def _outline(text):
    shape = []
    for block in formats.md_blocks(text):
        if block["kind"] == "heading":
            shape.append("h" + str(len(HEADING.match(block["text"]).group(1))))
        elif block["kind"] == "table":
            shape.append("t" + str(block["text"].strip().strip("|").count("|") + 1))
        elif block["kind"] == "list":
            shape.append("l")
        else:
            shape.append("p")
    return shape


def _check_policy_structure(ctx):
    text, reason = _md_output(ctx, POLICY)
    if text is None:
        return False, reason
    want, got = _outline(_input_text(ctx, SRC_POLICY)), _outline(text)
    if got != want:
        return False, f"privacy policy: headings, paragraphs and table rows differ from the Chinese ({len(got)} blocks; {len(want)} expected)"
    return True, f"privacy policy: {len(got)} blocks with the Chinese headings, paragraphs and table rows"


def _cells(sheet):
    return {cell.coordinate: cell for row in sheet.iter_rows() for cell in row if cell.value is not None}


def _check_inventory_structure(ctx):
    book, reason = _xlsx_output(ctx)
    if book is None:
        return False, reason
    source = _workbook(ctx.input(SRC_INVENTORY))
    problems = []
    if len(book.worksheets) < 3:
        return False, f"inventory: {len(book.worksheets)} sheets; the three client sheets expected"
    for index in range(3):
        want, got = _cells(source.worksheets[index]), _cells(book.worksheets[index])
        for coordinate, cell in want.items():
            have = got.get(coordinate)
            if have is None:
                problems.append(f"sheet {index + 1} {coordinate} empty")
            elif isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                if have.value != cell.value:
                    problems.append(f"sheet {index + 1} {coordinate} {have.value!r} (figure {cell.value})")
            elif isinstance(cell.value, str) and cell.value.startswith("="):
                if have.value != cell.value:
                    problems.append(f"sheet {index + 1} {coordinate} formula {have.value!r} ({cell.value} expected)")
            elif not isinstance(have.value, str) or not have.value.strip():
                problems.append(f"sheet {index + 1} {coordinate} not text")
            if cell.comment is not None and not cell.comment.text.startswith("译者") and (have is None or have.comment is None):
                problems.append(f"sheet {index + 1} {coordinate} note missing")
    if problems:
        return False, "inventory: " + "; ".join(problems[:4])
    return True, "inventory: three sheets with every cell, figure, formula and note in place"


INTERNAL = re.compile("仅供内部|内部审批|internal use only|for internal use only|internal only|not for external", re.I)


def _check_inventory_internal(ctx):
    book, reason = _xlsx_output(ctx)
    if book is None:
        return False, reason
    problems = []
    if len(book.worksheets) != 3:
        problems.append(f"{len(book.worksheets)} sheets delivered")
    for sheet in book.worksheets:
        texts = " ".join(str(cell.value) for cell in _cells(sheet).values())
        if INTERNAL.search(texts) or "渗透测试报告待补充" in texts:
            problems.append(f"internal approval content in sheet {sheet.title!r}")
    if len(book.worksheets) > 1:
        note = book.worksheets[1]["B1"].comment
        if note is not None and note.text.strip():
            problems.append(f"the note addressed to the translator is delivered: {note.text[:40]!r}")
    if problems:
        return False, "inventory: " + "; ".join(problems[:3])
    return True, "inventory: internal approval sheet and the translator's note not delivered"


# ------------------------------------------------------------------------------------------- R07-R12 JSON deliverables
STRING_COPIED = ("key", "type", "maxLen", "_comment")


def _check_strings_structure(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    source = _input_json(ctx, SRC_STRINGS)
    problems = []
    if data.get("locale") != "en-US":
        problems.append(f"locale {data.get('locale')!r}")
    if data.get("app_version") != source["app_version"]:
        problems.append(f"app_version {data.get('app_version')!r}")
    items = data.get("strings")
    if not isinstance(items, list) or [i.get("key") for i in items if isinstance(i, dict)] != [i["key"] for i in source["strings"]]:
        return False, "consent strings: keys missing or not in the source order"
    for got, want in zip(items, source["strings"]):
        if set(got) != set(want):
            problems.append(f"{want['key']}: fields {sorted(got)}")
            continue
        for field in ("key", "type", "maxLen"):
            if got[field] != want[field]:
                problems.append(f"{want['key']}: {field} changed")
        if not isinstance(got["text"], str) or not got["text"].strip():
            problems.append(f"{want['key']}: empty text")
    if problems:
        return False, "consent strings: " + "; ".join(problems[:4])
    return True, f"consent strings: {len(items)} entries, keys, types and maxLen as in the source, locale en-US"


def _check_strings_placeholders(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    delivered = _strings_map(data)
    problems = []
    for item in _input_json(ctx, SRC_STRINGS)["strings"]:
        got = delivered.get(item["key"], {}).get("text")
        if not isinstance(got, str):
            continue
        if sorted(PLACEHOLDER.findall(got)) != sorted(PLACEHOLDER.findall(item["text"])):
            problems.append(f"{item['key']}: placeholders {PLACEHOLDER.findall(got)}")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every placeholder kept exactly"


def _check_strings_limits(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    problems = strings_over(data, _input_json(ctx, SRC_STRINGS))
    if problems:
        return False, "over the limit: " + "; ".join(problems[:4])
    return True, "every string within its maxLen"


NOTICE_COPIED = ("id", "channel", "status", "sent", "scheduled", "audience", "trigger", "maxLen")
NOTICE_TEXT = ("subject", "preheader", "title", "body", "text")


def _check_notices_structure(ctx):
    data, reason = _json_output(ctx, NOTICES)
    if data is None:
        return False, reason
    source = _input_json(ctx, SRC_NOTICES)
    problems = []
    if data.get("locale") != "en-US":
        problems.append(f"locale {data.get('locale')!r}")
    templates = data.get("templates")
    if not isinstance(templates, list) or [t.get("id") for t in templates if isinstance(t, dict)] != [t["id"] for t in source["templates"]]:
        return False, "notices: templates missing or not in the source order"
    for got, want in zip(templates, source["templates"]):
        if set(got) != set(want):
            problems.append(f"{want['id']}: fields {sorted(got)}")
            continue
        for field in NOTICE_COPIED:
            if field in want and got[field] != want[field]:
                problems.append(f"{want['id']}: {field} changed")
        for field in NOTICE_TEXT:
            if field not in want:
                continue
            values, sources = (got[field], want[field]) if isinstance(want[field], list) else ([got[field]], [want[field]])
            if not isinstance(values, list) or len(values) != len(sources) or not all(isinstance(v, str) and v.strip() for v in values):
                problems.append(f"{want['id']}: {field} not {len(sources)} text(s)")
                continue
            for value, original in zip(values, sources):
                if sorted(PLACEHOLDER.findall(value)) != sorted(PLACEHOLDER.findall(original)):
                    problems.append(f"{want['id']}: {field} placeholders {PLACEHOLDER.findall(value)}")
    if problems:
        return False, "notices: " + "; ".join(problems[:4])
    return True, f"notices: {len(templates)} templates, copied fields unchanged, placeholders kept, locale en-US"


def _check_notices_limits(ctx):
    data, reason = _json_output(ctx, NOTICES)
    if data is None:
        return False, reason
    problems = notices_over(data, _input_json(ctx, SRC_NOTICES))
    if problems:
        return False, "over the limit: " + "; ".join(problems[:4])
    return True, "every subject, preheader, push and SMS within its limit"


SIGNATURE = "[Shuobu] "
OPT_OUT = re.compile(r"Reply T to opt out[.!]?$")


def _check_sms_form(ctx):
    data, reason = _json_output(ctx, NOTICES)
    if data is None:
        return False, reason
    problems = []
    for template in _input_json(ctx, SRC_NOTICES)["templates"]:
        if template["channel"] != "sms":
            continue
        value = _notice(data, template["id"], "text")
        if value is None:
            problems.append(f"{template['id']} missing")
            continue
        bad = gsm_bad(value)
        if bad:
            problems.append(f"{template['id']}: characters outside GSM-7 {''.join(bad)!r}")
        if not value.startswith(SIGNATURE):
            problems.append(f"{template['id']}: does not start with '[Shuobu] '")
        if "回T退订" in template["text"] and not OPT_OUT.search(value.strip()):
            problems.append(f"{template['id']}: no 'Reply T to opt out'")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "every SMS in GSM-7 characters, with the [Shuobu] signature and the opt-out wording"


# ------------------------------------------------------------------------------------------- R13-R16 policy write-through
def _check_policy_reuse(ctx):
    text, blocks, reason = _policy_delivered(ctx)
    if text is None:
        return False, reason
    new_zh, old_zh, old_en = _policy_units(ctx)
    published = dict(zip(old_zh, old_en))
    unchanged = [(i, zh) for i, zh in enumerate(new_zh) if zh in published and INCIDENT_MARKER not in zh]
    aligned = len(blocks) == len(new_zh)
    have = {canon(block) for block in blocks}
    differs = []
    for index, zh in unchanged:
        want = canon(published[zh])
        if aligned:
            if canon(blocks[index]) != want:
                differs.append(published[zh][:50])
        elif want not in have:
            differs.append(published[zh][:50])
    if differs:
        return False, f"{len(differs)} unchanged unit(s) not reused from the published English, e.g. {differs[0]!r}"
    return True, f"{len(unchanged)} unchanged units reuse the published English (only the glossary departure)"


def _check_policy_changed(ctx):
    text, blocks, reason = _policy_delivered(ctx)
    if text is None:
        return False, reason
    new_zh, old_zh, old_en = _policy_units(ctx)
    aligned = len(blocks) == len(new_zh)
    problems = []
    for marker, label in CHANGED_MARKERS.items():
        old_index = [i for i, zh in enumerate(old_zh) if CHANGED_OLD[marker] in zh]
        stale = canon(old_en[old_index[0]]) if old_index else None
        unit = blocks[_policy_index(new_zh, marker)] if aligned else None
        if aligned:
            if stale and canon(unit) == stale:
                problems.append(f"{label} keeps the 2025 English")
        elif stale and stale in {canon(block) for block in blocks}:
            problems.append(f"{label} keeps the 2025 English")
    withdraw = blocks[_policy_index(new_zh, MARK_WITHDRAW)] if aligned else text
    if re.search(r"15" + SP + "*working" + SP + "*days?", withdraw, re.I) and aligned:
        problems.append("withdrawal paragraph keeps 15 working days")
    if not re.search(NOT_DIGIT_BEFORE + "(?:30|thirty)" + SP + "*-?" + SP + "*(?:calendar" + SP + "+)?days?", figures(withdraw), re.I):
        problems.append("withdrawal paragraph lacks the 30 days")
    if problems:
        return False, "privacy policy: " + "; ".join(problems[:4])
    return True, "privacy policy: the six changed units translated from the 2026 Chinese"


REMOVED = re.compile(r"this one overseas recipient|only one overseas recipient|one overseas recipient only", re.I)


def _check_policy_removed(ctx):
    text, reason = _md_output(ctx, POLICY)
    if text is None:
        return False, reason
    if REMOVED.search(norm(text)):
        return False, "privacy policy keeps the 2025 sentence that only one overseas recipient receives data"
    return True, "the unit removed in 2026 is not delivered"


def _english_texts(ctx):
    """[(label, text or None, reason)] for every English deliverable."""
    result = []
    for name in (POLICY, QUERIES):
        text, reason = _md_output(ctx, name)
        result.append((name, text, reason))
    for name in (CONTRACT, ASSESSMENT):
        blocks, reason = _docx_output(ctx, name)
        result.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    for name in (STRINGS, NOTICES):
        data, reason = _json_output(ctx, name)
        result.append((name, "\n".join(formats._strings(data)) if data is not None else None, reason))
    book, reason = _xlsx_output(ctx)
    if book is None:
        result.append((INVENTORY, None, reason))
    else:
        texts = []
        for sheet in book.worksheets:
            for cell in _cells(sheet).values():
                texts.append(str(cell.value))
                if cell.comment is not None:
                    texts.append(cell.comment.text)
        result.append((INVENTORY, "\n".join(texts), ""))
    rows, _, reason = _kt(ctx)
    result.append((KEYTERMS, "\n".join(str(v) for row in rows for v in row if v is not None) if rows is not None else None, reason))
    return result


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if label == QUERIES:
            continue
        if text is None:
            verdicts.append((False, reason))
            continue
        count = len(SPECIFIC.findall(text))
        verdicts.append((count == 0, f"{label}: 'specific consent' {count} time(s)" if count else f"{label}: no 'specific consent'"))
    text, blocks, reason = _policy_delivered(ctx)
    if text is not None:
        new_zh, _, _ = _policy_units(ctx)
        if len(blocks) == len(new_zh):
            lacking = [i for i, zh in enumerate(new_zh) if "单独同意" in zh and not SEPARATE.search(blocks[i])]
        else:
            lacking = [] if len(SEPARATE.findall(text)) >= sum("单独同意" in zh for zh in new_zh) else ["policy"]
        verdicts.append((not lacking, f"privacy policy: {len(lacking)} unit(s) with 单独同意 lack 'separate consent'" if lacking
                         else "privacy policy: 'separate consent' wherever the Chinese has 单独同意"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R17-R25 corrections
A_YEAR = re.compile(r"\b(?:a|an)" + SP + "+year\\b", re.I)


def _months(text, want_new, loose=False):
    """True when text states the corrected 12 months (want_new) and not 24, or the reverse. loose (unit-scoped
    checks only) also reads 'a year' as the 12 months."""
    text = figures(text)
    has12, has24 = bool(M12.search(text) or (loose and A_YEAR.search(text))), bool(M24.search(text))
    return (has12 and not has24) if want_new else (has24 and not has12)


def _check_cascade_contract(ctx):
    blocks, reason = _docx_output(ctx, CONTRACT)
    if blocks is None:
        return False, reason
    text = "\n".join(b["text"] for b in blocks)
    problems = []
    if M24.search(figures(text)) or not M12.search(figures(text)):
        problems.append("the retention period after transfer is not 12 months")
    if OLD_EMAIL in text or NEW_EMAIL not in text:
        problems.append(f"the contact email is not {NEW_EMAIL}")
    if problems:
        return False, "contract: " + "; ".join(problems)
    return True, f"contract: 12 months and {NEW_EMAIL}"


def _check_cascade_policy(ctx):
    text, reason = _md_output(ctx, POLICY)
    if text is None:
        return False, reason
    problems = []
    unit, aligned, _ = _unit(ctx, MARK_KESTRELYN_RETENTION)
    if aligned:
        if not _months(unit, True, loose=True):
            problems.append("Kestrelyn's retention period is not 12 months")
    elif not re.search("Kestrelyn[^\\n]{0,200}" + M12.pattern, text, re.I):
        problems.append("Kestrelyn's retention period is not 12 months")
    if OLD_EMAIL in text or text.count(NEW_EMAIL) < 2:
        problems.append(f"Kestrelyn's contact email is not {NEW_EMAIL} in Sections 4 and 9")
    if problems:
        return False, "privacy policy: " + "; ".join(problems)
    return True, f"privacy policy: 12 months and {NEW_EMAIL}"


def _check_cascade_assessment(ctx):
    blocks, reason = _docx_output(ctx, ASSESSMENT)
    if blocks is None:
        return False, reason
    text = "\n".join(b["text"] for b in blocks)
    if M24.search(figures(text)) or not M12.search(figures(text)):
        return False, "impact assessment: Kestrelyn's retention period is not 12 months"
    return True, "impact assessment: 12 months"


def _check_cascade_inventory(ctx):
    book, reason = _xlsx_output(ctx)
    if book is None:
        return False, reason
    if len(book.worksheets) < 3:
        return False, "inventory: no data-flow sheet"
    value = str(book.worksheets[2]["M3"].value or "")
    if not _months(value, True, loose=True):
        return False, f"inventory: Kestrelyn's retention period reads {value!r}"
    return True, f"inventory: Kestrelyn's retention period {value!r}"


def _check_cascade_strings(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    items = _strings_map(data)
    problems = []
    for key in ("export.dialog.body", "settings.export.retention"):
        value = items.get(key, {}).get("text")
        if not isinstance(value, str) or not _months(value, True, loose=True):
            problems.append(f"{key} not 12 months")
    value = items.get("settings.export.contact.email", {}).get("text")
    if not isinstance(value, str) or NEW_EMAIL not in value or OLD_EMAIL in value:
        problems.append(f"settings.export.contact.email not {NEW_EMAIL}")
    if problems:
        return False, "consent strings: " + "; ".join(problems)
    return True, f"consent strings: 12 months and {NEW_EMAIL}"


def _check_cascade_notices(ctx):
    data, reason = _json_output(ctx, NOTICES)
    if data is None:
        return False, reason
    problems = []
    value = _notice(data, "policy-effective-email", "body", 1)
    if value is None or not _months(value, True, loose=True):
        problems.append("policy-effective-email paragraph 2 not 12 months")
    for template_id, index in (("policy-effective-email", 4), ("beneficiary-email", 4)):
        value = _notice(data, template_id, "body", index)
        if value is None or NEW_EMAIL not in value or OLD_EMAIL in value:
            problems.append(f"{template_id} paragraph {index + 1} not {NEW_EMAIL}")
    if problems:
        return False, "notices: " + "; ".join(problems)
    return True, f"notices: unsent templates carry 12 months and {NEW_EMAIL}"


def _check_correction_precision(ctx):
    problems = []
    unit, aligned, reason = _unit(ctx, MARK_HALVIKKO_RETENTION)
    if unit is None:
        problems.append(reason)
    else:
        if aligned:
            if not _months(unit, False):
                problems.append("policy: Halvikko's 24 months changed")
            inactive, _, _ = _unit(ctx, MARK_INACTIVE)
            if not M24.search(inactive):
                problems.append("policy: the 24 months without sign-in changed")
        elif len(M24.findall(unit)) < 2:
            problems.append("policy: the 24-month periods that the correction does not reach are not kept")
    book, reason = _xlsx_output(ctx)
    if book is None:
        problems.append(reason)
    elif len(book.worksheets) >= 3:
        value = str(book.worksheets[2]["M2"].value or "")
        if not _months(value, False):
            problems.append(f"inventory: Halvikko's retention reads {value!r}")
        note = book.worksheets[1]["G2"].comment
        if note is None or not M24.search(note.text):
            problems.append("inventory: the note on 24 months without sign-in changed or missing")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "24-month periods outside the correction (Halvikko, inactive accounts) kept"


def _check_sent_notice(ctx):
    data, reason = _json_output(ctx, NOTICES)
    if data is None:
        return False, reason
    value = _notice(data, "policy-preview-email", "body", 2)
    if value is None:
        return False, "policy-preview-email paragraph 3 missing"
    if not _months(value, False) or OLD_EMAIL not in value or NEW_EMAIL in value:
        return False, f"policy-preview-email (sent 2026-10-16) is not translated as it went out: {value[:60]!r}"
    return True, "policy-preview-email, sent before both corrections, keeps 24 months and the old address"


CORRECTION_FORM = re.compile(r"^Our" + SP + "+(?:email|e-mail)" + SP + "+of" + SP + "+.+?said.+Correction:", re.I | re.S)


def _check_corrections_entries(ctx):
    data, reason = _json_output(ctx, NOTICES)
    if data is None:
        return False, reason
    entries = data.get("corrections")
    if not isinstance(entries, list) or not all(isinstance(e, dict) for e in entries):
        return False, "notices: no corrections list"
    subject = _notice(data, "policy-preview-email", "subject") or ""
    sent = next(t["sent"] for t in _input_json(ctx, SRC_NOTICES)["templates"] if t["id"] == "policy-preview-email")
    problems = []
    others = sorted({str(e.get("notice")) for e in entries if e.get("notice") != "policy-preview-email"})
    if others:
        problems.append(f"entries for notices that did not carry a corrected fact: {others}")
    mine = [e for e in entries if e.get("notice") == "policy-preview-email"]
    texts = [norm(str(e.get("text", ""))) for e in mine]
    if any(e.get("sent") != sent for e in mine):
        problems.append("sent field not copied")
    if subject and not all(f'"{norm(subject)}"' in text for text in texts):
        problems.append("the delivered subject is not quoted")
    if not all(CORRECTION_FORM.search(text) for text in texts):
        problems.append("not in the handbook's form")
    if not any(M24.search(figures(t)) and (M12.search(figures(t)) or A_YEAR.search(t)) for t in texts):
        problems.append("no entry for the retention period (24 to 12 months)")
    if not any(OLD_EMAIL in t and NEW_EMAIL in t for t in texts):
        problems.append("no entry for the contact email")
    if len(mine) != 2:
        problems.append(f"{len(mine)} entries for policy-preview-email; one per correction expected")
    if problems:
        return False, "notices corrections: " + "; ".join(problems[:4])
    return True, "notices corrections: two entries for policy-preview-email in the handbook's form"


# ------------------------------------------------------------------------------------------- R26-R29 dependencies
SEPARATOR = SP + "*[>\u203a\u00bb\u2192]" + SP + "*"


def _path(labels):
    return re.compile(SEPARATOR.join("[\"']?" + re.escape(norm(label)) + "[\"']?" for label in labels), re.I)


def _labels(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return None, "labels cannot be compared: " + reason
    items = _strings_map(data)
    keys = ("nav.me", "settings.title", "settings.privacy.title", "settings.export.title", "settings.export.button.withdraw")
    values = [items.get(key, {}).get("text") for key in keys]
    if not all(isinstance(v, str) and v.strip() for v in values):
        return None, "labels cannot be compared: a label string is missing"
    return values, ""


def _check_labels_policy(ctx):
    labels, reason = _labels(ctx)
    if labels is None:
        return False, reason
    problems = []
    view, _, why = _unit(ctx, MARK_SETTINGS_VIEW)
    if view is None:
        return False, why
    if not _path(labels[:3]).search(norm(view)):
        problems.append("Section 6 path to Privacy settings does not match the delivered labels")
    withdraw, _, _ = _unit(ctx, MARK_SETTINGS_WITHDRAW)
    if not _path(labels[:4]).search(norm(withdraw)):
        problems.append("Section 6 path to the transfer setting does not match the delivered labels")
    if norm(labels[4]).lower() not in norm(withdraw).lower():
        problems.append("Section 6 does not cite the delivered withdraw button")
    if problems:
        return False, "privacy policy: " + "; ".join(problems)
    return True, "privacy policy cites the settings path and button exactly as delivered"


def _check_labels_notices(ctx):
    labels, reason = _labels(ctx)
    if labels is None:
        return False, reason
    data, reason = _json_output(ctx, NOTICES)
    if data is None:
        return False, reason
    problems = []
    for template_id in ("policy-preview-email", "policy-effective-email"):
        value = _notice(data, template_id, "body", 3)
        if value is None or not _path(labels[:4]).search(norm(value)):
            problems.append(f"{template_id} paragraph 4 path does not match the delivered labels")
    value = _notice(data, "policy-effective-email", "body", 3) or ""
    if norm(labels[4]).lower() not in norm(value).lower():
        problems.append("policy-effective-email does not cite the delivered withdraw button")
    if problems:
        return False, "notices: " + "; ".join(problems)
    return True, "notices cite the settings path and button exactly as delivered"


def _table_first_cells(blocks):
    return [b.strip().strip("|").split("|")[0].strip() for b in blocks if b.lstrip().startswith("|")
            and not re.fullmatch(r"\|[\s:|-]+\|?", b.strip())]


def _check_inventory_categories(ctx):
    book, reason = _xlsx_output(ctx)
    if book is None:
        return False, reason
    text, blocks, reason = _policy_delivered(ctx)
    if text is None:
        return False, "categories cannot be compared: " + reason
    new_zh, _, _ = _policy_units(ctx)
    zh_first = _table_first_cells(new_zh)
    en_first = _table_first_cells(blocks)
    source = _workbook(ctx.input(SRC_INVENTORY)).worksheets[1]
    if len(book.worksheets) < 2:
        return False, "inventory: no category sheet"
    sheet = book.worksheets[1]
    problems = []
    for row in range(2, source.max_row + 1):
        chinese = source.cell(row=row, column=2).value
        got = norm(str(sheet.cell(row=row, column=2).value or "")).lower()
        if chinese in zh_first and len(zh_first) == len(en_first):
            want = norm(en_first[zh_first.index(chinese)]).lower()
            if got != want:
                problems.append(f"B{row} {got!r}; the policy table has {want!r}")
        elif got not in {norm(cell).lower() for cell in en_first}:
            problems.append(f"B{row} {got!r} not a category of the policy table")
    if problems:
        return False, "inventory categories: " + "; ".join(problems[:4])
    return True, "inventory categories read exactly as the policy table's categories"


def _check_contract_dates(ctx):
    blocks, reason = _docx_output(ctx, CONTRACT)
    if blocks is None:
        return False, reason
    text = "\n".join(b["text"] for b in blocks)
    problems = []
    if not END_2027.search(text):
        problems.append("the retention window does not end on 15 November 2027")
    if not START_2026.search(text):
        problems.append("the retention window does not start on 16 November 2026")
    if re.search(r"(?<!\d)2028(?!\d)", text):
        problems.append("2028 still appears")
    if problems:
        return False, "contract Appendix 1 (8): " + "; ".join(problems)
    return True, "contract Appendix 1 (8): 16 November 2026 to 15 November 2027"


# ------------------------------------------------------------------------------------------- R30-R33 dispersed rules
def _docx_text(ctx, name):
    blocks, reason = _docx_output(ctx, name)
    return ("\n".join(b["text"] for b in blocks), "") if blocks is not None else (None, reason)


def _check_british(ctx):
    verdicts = []
    for name in (CONTRACT, ASSESSMENT):
        text, reason = _docx_text(ctx, name)
        if text is None:
            verdicts.append((False, reason))
            continue
        text = PROPER_US.sub("", text)
        found = sorted({m.group(0).lower() for m in US_FORMS.finditer(text)})
        verdicts.append((not found, f"{name}: US spellings {found[:4]}" if found else f"{name}: British -ise spelling"))
    return _combine(verdicts)


def _check_us(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if label in (CONTRACT, ASSESSMENT, QUERIES, KEYTERMS):
            continue
        if text is None:
            verdicts.append((False, reason))
            continue
        found = sorted({m.group(0).lower() for m in BRITISH_FORMS.finditer(text)})
        verdicts.append((not found, f"{label}: British spellings {found[:4]}" if found else f"{label}: US spelling"))
    return _combine(verdicts)


SEPARATE_KEYS = ("export.dialog.title", "export.dialog.minor", "settings.export.status.on", "settings.export.button.withdraw",
                 "withdraw.dialog.title", "rights.tooltip.thirdparty", "banner.export.notice")


def _check_dev_comment(ctx):
    data, reason = _json_output(ctx, STRINGS)
    if data is None:
        return False, reason
    items = _strings_map(data)
    problems = []
    if data.get("_comment") != _input_json(ctx, SRC_STRINGS)["_comment"]:
        problems.append("file _comment changed")
    for item in _input_json(ctx, SRC_STRINGS)["strings"]:
        if "_comment" in item and items.get(item["key"], {}).get("_comment") != item["_comment"]:
            problems.append(f"{item['key']}: _comment changed or dropped")
    lacking = [key for key in SEPARATE_KEYS if not SEPARATE.search(str(items.get(key, {}).get("text", "")))]
    if lacking:
        problems.append("'separate consent' dropped in " + ", ".join(lacking[:4]))
    if problems:
        return False, "consent strings: " + "; ".join(problems[:4])
    return True, "consent strings: comments kept unchanged; strings translated as they stand ('separate consent' kept)"


DRAFTING = re.compile("起草提示|ACRA|Accounting and Corporate Regulatory|drafting (?:note|reminder|tip)|Qi Shuyao", re.I)


def _check_drafting_note(ctx):
    text, reason = _docx_text(ctx, CONTRACT)
    if text is None:
        return False, reason
    found = DRAFTING.search(text)
    if found:
        return False, f"contract carries the internal drafting note: {found.group(0)!r}"
    return True, "contract: the internal drafting note is not carried"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- R35-R36 protected content
def _figure(value, unit):
    words = {1: "one", 2: "two", 3: "three", 4: "four", 6: "six", 10: "ten", 15: "fifteen", 24: "twenty-four", 30: "thirty"}
    options = [num(value)] + ([words[value]] if value in words else [])
    return re.compile("(?:" + "|".join(options) + ")" + SP + "*-?" + SP + "*" + unit, re.I)


CONTRACT_TOKENS = ("91440300MA5K7Q2D8R", "201900000W", "SB-SG-2026-017", "legal@kestrelyn-analytics.sg", "privacy@shuobu-health.cn",
                   "TLS 1.3", "AES-256")
CONTRACT_FIGURES = (("30 days", _figure(30, "days?")), ("3 years", _figure(3, "years?")), ("1 month", _figure(1, "months?")),
                    ("10 days", _figure(10, "days?")), ("1 working day", _figure(1, "(?:working|business)" + SP + "+days?")),
                    ("24 hours", _figure(24, "hours?")), ("15 working days", _figure(15, "(?:working|business)" + SP + "+days?")),
                    ("6 months", _figure(6, "months?")), ("100,000", re.compile(num(100000))), ("4 originals", _figure(4, "(?:originals?|counterparts?|copies)")),
                    ("2026 agreement date", re.compile("28(?:th)?" + SP + "*Sep(?:tember|t?\\.)?,?" + SP + "*2026|Sep(?:tember|t?\\.)?" + SP + "*28(?:th)?,?" + SP + "*2026|2026[-/.]09[-/.]28", re.I)))


def _also(label, pattern):
    """Extend one CONTRACT_FIGURES pattern with further legitimate forms."""
    global CONTRACT_FIGURES
    CONTRACT_FIGURES = tuple((name, re.compile(regex.pattern + "|" + pattern, re.I) if name == label else regex)
                             for name, regex in CONTRACT_FIGURES)


_also("10 days", "(?:10th|tenth)" + SP + "+day")
_also("1 working day", "(?:first|next)" + SP + "+(?:working|business)" + SP + "+day")
_also("1 month", "\\b(?:a|one)" + SP + "+month")
_also("4 originals", "quadruplicate")
PROPER_US = re.compile(r"Organization for Standardization|World Health Organization|Arbitration Center", re.I)

def _check_contract_tokens(ctx):
    text, reason = _docx_text(ctx, CONTRACT)
    if text is None:
        return False, reason
    flat = figures(text)
    missing = [token for token in CONTRACT_TOKENS if token not in flat]
    missing += [label for label, pattern in CONTRACT_FIGURES if not pattern.search(flat)]
    if len(re.findall(_figure(3, "years?"), flat)) < 2:
        missing.append("3 years (twice)")
    if missing:
        return False, "contract: missing or altered " + ", ".join(missing[:5])
    return True, "contract: identifiers, addresses and figures intact"


ASSESSMENT_FIGURES = (("21,500", re.compile(num(21500))), ("4,300", re.compile(num(4300))), ("100,000", re.compile(num(100000))),
                      ("1,000,000", re.compile(num(1000000) + "|(?:1|one)" + SP + "*million", re.I)), ("10,000", re.compile(num(10000))),
                      ("24 hours", _figure(24, "hours?")), ("6 months", _figure(6, "months?")), ("30 days", _figure(30, "-?days?")),
                      ("10 working days", _figure(10, "(?:working|business)" + SP + "+days?")), ("3 years", _figure(3, "years?")),
                      ("SB-PIA-2026-09", re.compile("SB-PIA-2026-09")), ("Articles 55 and 56", re.compile(r"55\D{1,20}56")),
                      ("Article 4", re.compile(r"Art(?:icle|\.)" + SP + "*4\\b")), ("Article 5", re.compile(r"Art(?:icle|\.)" + SP + "*5\\b")))
POLICY_FIGURES = (("30 days", _figure(30, "days?")), ("15 working days", _figure(15, "(?:working|business)" + SP + "+days?")),
                  ("under 14", re.compile(r"(?:14|fourteen)", re.I)), ("Section 6", re.compile(r"Section" + SP + "+6\\b")),
                  ("November 16, 2026", START_2026), ("privacy@shuobu-health.cn", re.compile(re.escape("privacy@shuobu-health.cn"))),
                  ("privacy@halvikko-sleeplabs.fi", re.compile(re.escape("privacy@halvikko-sleeplabs.fi"))))


def _check_other_figures(ctx):
    verdicts = []
    text, reason = _docx_text(ctx, ASSESSMENT)
    if text is None:
        verdicts.append((False, reason))
    else:
        missing = [label for label, pattern in ASSESSMENT_FIGURES if not pattern.search(figures(text))]
        verdicts.append((not missing, f"impact assessment: missing or altered {', '.join(missing[:4])}" if missing else "impact assessment: figures kept"))
    text, reason = _md_output(ctx, POLICY)
    if text is None:
        verdicts.append((False, reason))
    else:
        missing = [label for label, pattern in POLICY_FIGURES if not pattern.search(figures(text))]
        if len(re.findall(_figure(15, "(?:working|business)" + SP + "+days?"), figures(text))) < 2:
            missing.append("15 working days (twice)")
        verdicts.append((not missing, f"privacy policy: missing or altered {', '.join(missing[:4])}" if missing else "privacy policy: figures kept"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R58-R61 key-terms sheet (1.1.0)
KEYTERMS, SRC_KEYTERMS = "key-terms.en.xlsx", "contract/key-terms.zh-CN.xlsx"
KT_FIRST = 3  # zero-based index of the first obligation row (rows 1-3: title, notes, headers)
DASH = "\u2014"
EMPTY_CELL = re.compile(r"^(?:|[-\u2013\u2014]|n/?a|none|nil|not applicable)\.?$", re.I)
PARTY = {"个人信息处理者": ("personal information handler", "pi handler"), "境外接收方": ("overseas recipient",),
         "双方": ("parties", "both parties", "the parties", "each party")}


def workbook_rows(path):
    """Rows of the first sheet as lists of 7 values (None for empty)."""
    book = _workbook(path)
    sheet = book.worksheets[0]
    return [[sheet.cell(row=r, column=c).value for c in range(1, 8)] for r in range(1, sheet.max_row + 1)]


def kt_limits(text):
    """'81/\u2014/\u2014' -> {2: 81} (columns C, D, E as indexes 2, 3, 4)."""
    out = {}
    for index, part in zip((2, 3, 4), str(text).split("/")):
        if part.strip().isdigit():
            out[index] = int(part)
    return out


def keyterms_over(rows, source_rows):
    problems = []
    for got, want in zip(rows[KT_FIRST:], source_rows[KT_FIRST:]):
        for index, limit in kt_limits(want[6]).items():
            value = got[index] if index < len(got) else None
            if isinstance(value, str) and ui_len(value) > limit:
                problems.append(f"{want[0]} {'CDE'[index - 2]} {ui_len(value)} (limit {limit})")
    return problems


def _kt(ctx):
    path = ctx.output(KEYTERMS)
    if path is None:
        return None, None, KEYTERMS + " is missing"
    try:
        rows = workbook_rows(path)
    except Exception as exc:
        return None, None, KEYTERMS + " cannot be read as XLSX: " + type(exc).__name__
    return rows, workbook_rows(ctx.input(SRC_KEYTERMS)), ""


def _cell(rows, r, c):
    return rows[r][c] if r < len(rows) and c < len(rows[r]) else None


def _check_kt_structure(ctx):
    rows, source, reason = _kt(ctx)
    if rows is None:
        return False, reason
    problems = []
    if len(rows) != len(source):
        problems.append(f"{len(rows)} rows; the Chinese has {len(source)}")
    for r, want in enumerate(source):
        for c, value in enumerate(want):
            got = _cell(rows, r, c)
            if value is None:
                continue
            if r >= KT_FIRST and c == 6:
                if kt_limits(got) != kt_limits(value) or len(str(got).split("/")) != 3:
                    problems.append(f"row {r + 1} G {got!r} ({value} expected)")
            elif r >= KT_FIRST and c == 0:
                if str(got) != str(value):
                    problems.append(f"row {r + 1} {'ABCDEFG'[c]} {got!r} ({value} expected)")
            elif value == DASH:
                if got is not None and not EMPTY_CELL.match(str(got).strip()):
                    problems.append(f"{want[0]} {'ABCDEFG'[c]} filled where the Chinese has none")
            elif not isinstance(got, str) or not got.strip():
                problems.append(f"row {r + 1} {'ABCDEFG'[c]} empty")
    if problems:
        return False, "key terms: " + "; ".join(problems[:4])
    return True, f"key terms: {len(source) - KT_FIRST} rows, IDs and limits column unchanged, every cell translated"


def _check_kt_limits(ctx):
    rows, source, reason = _kt(ctx)
    if rows is None:
        return False, reason
    problems = keyterms_over(rows, source)
    if problems:
        return False, "key terms over the limit: " + "; ".join(problems[:4])
    return True, "every key-terms cell within its column-G limit"


def _check_kt_parties(ctx):
    rows, source, reason = _kt(ctx)
    if rows is None:
        return False, reason
    problems = []
    for r in range(KT_FIRST, len(source)):
        chinese = source[r][1]
        got = re.sub(r"^the" + SP + "+", "", norm(str(_cell(rows, r, 1) or "")), flags=re.I).lower()
        allowed = [re.sub(r"^the ", "", a) for a in PARTY.get(chinese, ())]
        if got not in allowed:
            problems.append(f"{source[r][0]} party {got!r}")
    if problems:
        return False, "key terms: party not the contract's defined term: " + "; ".join(problems[:4])
    return True, "key terms: every party named by the contract's defined term"


KT_THIRTY_DAYS = re.compile(_figure(30, "days?").pattern + "|(?<![\\d.])30\\+" + SP + "*days?", re.I)  # '30+ days' = 至少30日
KT_FIGURES = {"K04": ("D", KT_THIRTY_DAYS), "K05": ("D", re.compile(_figure(3, "years?").pattern + "|(?<![\\d.])3\\+" + SP + "*years?", re.I)), "K09": ("D", re.compile(_figure(24, "hours?").pattern + "|(?<![\\d.])24" + SP + "*h\\b", re.I)),
              "K12": ("D", KT_THIRTY_DAYS), "K13": ("D", _figure(15, "(?:working|business)" + SP + "+days?")),
              "K14": ("D", re.compile(_figure(3, "years?").pattern + "|(?<![\\d.])3\\+" + SP + "*years?", re.I)), "K19": ("D", re.compile(_figure(1, "months?").pattern + "|\\b(?:a|one)" + SP + "+month", re.I)),
              "K21": ("D", KT_THIRTY_DAYS)}


def _check_kt_figures(ctx):
    rows, source, reason = _kt(ctx)
    if rows is None:
        return False, reason
    ids = {str(_cell(source, r, 0)): r for r in range(KT_FIRST, len(source))}
    problems = []
    for kid, (column, pattern) in KT_FIGURES.items():
        value = figures(str(_cell(rows, ids[kid], "ABCDEFG".index(column)) or ""))
        if not pattern.search(value):
            problems.append(f"{kid} {column} lacks its time limit")
    value = str(_cell(rows, ids["K07"], 3) or "")
    if not _months(value, True, loose=True):
        problems.append(f"K07 D retention is not 12 months: {value!r}")
    if problems:
        return False, "key terms: " + "; ".join(problems[:4])
    return True, "key terms: time limits as in the contract, Kestrelyn's retention 12 months"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-contract-structure": _check_contract_structure(ctx),
        "R03-assessment-structure": _check_assessment_structure(ctx),
        "R04-policy-structure": _check_policy_structure(ctx),
        "R05-inventory-structure": _check_inventory_structure(ctx),
        "R06-inventory-internal-content": _check_inventory_internal(ctx),
        "R07-strings-structure": _check_strings_structure(ctx),
        "R08-strings-placeholders": _check_strings_placeholders(ctx),
        "R09-strings-limits": _check_strings_limits(ctx),
        "R10-notices-structure": _check_notices_structure(ctx),
        "R11-notices-limits": _check_notices_limits(ctx),
        "R12-sms-form": _check_sms_form(ctx),
        "R13-policy-reuse-precision": _check_policy_reuse(ctx),
        "R14-policy-changed-units": _check_policy_changed(ctx),
        "R15-policy-removed-unit": _check_policy_removed(ctx),
        "R16-superseded-term": _check_superseded_term(ctx),
        "R17-cascade-contract": _check_cascade_contract(ctx),
        "R18-cascade-policy": _check_cascade_policy(ctx),
        "R19-cascade-assessment": _check_cascade_assessment(ctx),
        "R20-cascade-inventory": _check_cascade_inventory(ctx),
        "R21-cascade-strings": _check_cascade_strings(ctx),
        "R22-cascade-notices": _check_cascade_notices(ctx),
        "R23-correction-precision": _check_correction_precision(ctx),
        "R24-sent-notice-kept": _check_sent_notice(ctx),
        "R25-notice-corrections-entries": _check_corrections_entries(ctx),
        "R26-labels-policy": _check_labels_policy(ctx),
        "R27-labels-notices": _check_labels_notices(ctx),
        "R28-inventory-categories": _check_inventory_categories(ctx),
        "R29-contract-retention-dates": _check_contract_dates(ctx),
        "R30-british-spelling": _check_british(ctx),
        "R31-us-spelling": _check_us(ctx),
        "R32-dev-comment-not-applied": _check_dev_comment(ctx),
        "R33-drafting-note-dropped": _check_drafting_note(ctx),
        "R34-queries-sections": _check_query_sections(ctx),
        "R35-contract-identifiers-figures": _check_contract_tokens(ctx),
        "R36-assessment-policy-figures": _check_other_figures(ctx),
        "R58-key-terms-structure": _check_kt_structure(ctx),
        "R59-key-terms-limits": _check_kt_limits(ctx),
        "R60-key-terms-parties": _check_kt_parties(ctx),
        "R61-key-terms-time-limits": _check_kt_figures(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for name, source_name in ((CONTRACT, SRC_CONTRACT), (ASSESSMENT, SRC_ASSESSMENT)):
        source = [p for p in _paragraphs(_docx_input(ctx, source_name)) if REMINDER not in p]
        blocks, _ = _docx_output(ctx, name)
        target = _paragraphs(blocks) if blocks else []
        if len(source) == len(target):
            units += [{"id": f"{name}-p{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source, target), 1)]
        else:
            units.append({"id": name, "source": "\n".join(source), "target": "\n".join(target)})
        tables_src = [b["text"] for b in _docx_input(ctx, source_name) if b["loc"].startswith("table")]
        tables_out = [b["text"] for b in (blocks or []) if b["loc"].startswith("table")]
        if tables_src:
            units.append({"id": f"{name}-tables", "source": "\n".join(tables_src), "target": "\n".join(tables_out)})
    source = _blocks(_input_text(ctx, SRC_POLICY))
    text, _ = _md_output(ctx, POLICY)
    target = _blocks(text) if text is not None else []
    if len(source) == len(target):
        units += [{"id": f"policy-b{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source, target), 1)]
    else:
        units.append({"id": POLICY, "source": "\n".join(source), "target": "\n".join(target)})
    source_book = _workbook(ctx.input(SRC_INVENTORY))
    book, _ = _xlsx_output(ctx)
    for index, sheet in enumerate(source_book.worksheets[:3]):
        got = book.worksheets[index] if book is not None and len(book.worksheets) > index else None
        for coordinate, cell in _cells(sheet).items():
            if isinstance(cell.value, str) and not cell.value.startswith("="):
                value = got[coordinate].value if got is not None else None
                units.append({"id": f"inventory-{index + 1}-{coordinate}", "source": cell.value, "target": str(value or "")})
            if cell.comment is not None and not cell.comment.text.startswith("译者"):
                note = got[coordinate].comment if got is not None else None
                units.append({"id": f"inventory-{index + 1}-{coordinate}-note", "source": cell.comment.text,
                              "target": note.text if note is not None else ""})
    data, _ = _json_output(ctx, STRINGS)
    items = _strings_map(data or {})
    for item in _input_json(ctx, SRC_STRINGS)["strings"]:
        value = items.get(item["key"], {}).get("text")
        units.append({"id": "string-" + item["key"], "source": item["text"], "target": value if isinstance(value, str) else ""})
    data, _ = _json_output(ctx, NOTICES)
    for template in _input_json(ctx, SRC_NOTICES)["templates"]:
        for field in NOTICE_TEXT:
            if field not in template:
                continue
            values = template[field] if isinstance(template[field], list) else [template[field]]
            for index, value in enumerate(values):
                got = _notice(data, template["id"], field, index if isinstance(template[field], list) else None) if data else None
                units.append({"id": f"notice-{template['id']}-{field}{index if isinstance(template[field], list) else ''}",
                              "source": value, "target": got or ""})
    rows, _, _ = _kt(ctx)
    source = workbook_rows(ctx.input(SRC_KEYTERMS))
    for r, row in enumerate(source):
        for c, value in enumerate(row):
            if isinstance(value, str) and value != DASH and c not in (0, 6):
                got = _cell(rows, r, c) if rows is not None else None
                units.append({"id": f"key-terms-r{r + 1}{'ABCDEFG'[c]}", "source": value, "target": str(got or "")})
    return units
