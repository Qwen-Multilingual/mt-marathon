"""Deterministic checks and MQM unit alignment for creditor-reorg-zh-en.

Limits follow Group Credit Control's specification (desk/output-spec.en.md sections 1-5), the tracker's column I and the
treasury sheet's column F. They are read from those input files at run time and implemented once in limit_problems(),
which build.py also applies to the golden package and the alternatives. Which notice paragraphs reuse the approved
English is computed from the Chinese of the 2025 and 2026 notices at run time. Non-ASCII characters in patterns are
written as escapes, except CJK.
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

RULING, NOTICES, VERIFY, PLAN, MEMO, PORTAL, SMS, TRACKER, DECK, NOTE, QUERIES = (
    "court-ruling.en.docx", "administrator-notices.en.docx", "verification-result.en.docx", "plan-summary.en.docx",
    "analysis-memo.en.docx", "voting-portal.en.json", "sms-notices.en.json", "claims-tracker.en.xlsx",
    "credit-committee-deck.en.pptx", "correction-note.en.md", "translator-queries.en.md")
SRC_RULING, SRC_ANNOUNCE = "court/acceptance-ruling.zh-CN.docx", "court/court-announcement.zh-CN.docx"
SRC_CLAIM, SRC_MEETING = "administrator/claim-filing-notice.zh-CN.docx", "administrator/meeting-notice.zh-CN.docx"
SRC_VERIFY, SRC_PLAN, SRC_MEMO = ("administrator/verification-result.zh-CN.docx", "administrator/plan-summary.zh-CN.docx",
                                  "internal/analysis-memo.zh-CN.docx")
SRC_PORTAL, SRC_SMS = "administrator/voting-portal.zh-CN.json", "administrator/sms-notices.zh-CN.json"
SRC_TRACKER, SRC_DECK = "internal/claims-tracker.zh-CN.xlsx", "internal/credit-committee-deck.zh-CN.pptx"
PRIOR_ZH, PRIOR_EN = "internal/prior-notice-2025.zh-CN.docx", "internal/prior-notice-2025.en.docx"
SPEC = "desk/output-spec.en.md"
LEGEND = "Translation for information only. The Chinese original prevails."
DASH = "\u2014"

# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2002\u2009\u200a\u202f]"
TRANS = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                       "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2013": "-", "\u2014": "-", "\u2212": "-",
                       "\u3000": " ", "\uff08": "(", "\uff09": ")", "\uff1a": ":"})
HAN = re.compile("[\u3400-\u4dbf\u4e00-\u9fff]")


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").translate(TRANS)).strip()


def digits_joined(text):
    """Thousands separators (comma, space, NBSP, thin space) between digits removed."""
    return re.sub(r"(?<=\d)[,\s](?=\d{3}\b)", "", norm(text))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


# times of day: '14:30', '14.30', '2:30 pm'; '09:30', '9:30', '9.30 am'
T1430 = re.compile(r"(?<![\d:.])14[:.]30(?!\d)|(?<![\d:.])2[:.]30" + SP + r"*p\.?m\.?", re.I)
T0930 = re.compile(r"(?<![\d:.])0?9[:.]30(?!\d)", re.I)
T1700 = re.compile(r"(?<![\d:.])17[:.]00(?!\d)|(?<![\d:.])5(?:[:.]00)?" + SP + r"*p\.?m\.?", re.I)
CET1430 = re.compile(r"14[:.]30[^()\n]{0,24}\(" + SP + r"*0?7[:.]30" + SP + r"*CET" + SP + r"*\)", re.I)
CET1700 = re.compile(r"17[:.]00[^()\n]{0,24}\(" + SP + r"*10[:.]00" + SP + r"*CET" + SP + r"*\)", re.I)
CET_CONVERTED = re.compile(r"0?7[:.]30" + SP + r"*CET|10[:.]00" + SP + r"*CET", re.I)
CET_ANY = re.compile(r"\bCET\b|Central European", re.I)
# 1.0.1: an optional date phrase for the committee day (10 November) may sit between the time and CET:
# "09:30 on 10 November (CET)", "09:30, on Tue, 10 Nov (CET)", "09:30 on Nov 10 CET".
COMMITTEE_DATE = (r"(?:,?" + SP + r"*(?:on" + SP + r"+)?(?:(?:Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\.?,?" + SP + r"+)?"
                  r"(?:10" + SP + r"*Nov(?:ember|\.)?|Nov(?:ember|\.)?" + SP + r"*10(?!\d))(?:,?" + SP + r"*2026)?,?)?")
# 1.0.2: the word 'meeting' may follow the time ('9:30 meeting on 10 Nov (CET)', hv-r2 batch004).
COMMITTEE_0930 = re.compile(r"(?<![\d:.])0?9[:.]30(?:" + SP + r"*(?:a\.?m\.?|hrs?\.?|h\b))?(?:" + SP + r"+meeting)?" + COMMITTEE_DATE
                            + SP + r"*\(?" + SP + r"*(?:CET|Central European)", re.I)


def _on(pattern, text):
    return bool(pattern.search(norm(text)))


# ------------------------------------------------------------------------------------------- readers
def _input_text(ctx, name):
    return ctx.input(name).read_text(encoding="utf-8")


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


def _docx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return formats.docx_blocks(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _paras(ctx, name):
    blocks, reason = _docx_output(ctx, name)
    if blocks is None:
        return None, reason
    return [block["text"] for block in blocks if block["loc"].startswith("p")], ""


def _source_paras(ctx, name):
    return [block["text"] for block in formats.docx_blocks(ctx.input(name)) if block["loc"].startswith("p")]


def _workbook(path):
    import openpyxl

    return openpyxl.load_workbook(str(path))


def _slides(path):
    out = []
    for slide in formats.pptx_slides(path):
        shapes = {shape["name"]: shape["text"] for shape in slide["shapes"]}
        shapes["notes"] = slide["notes"]
        out.append(shapes)
    return out


def _pptx_output(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, DECK + " is missing"
    try:
        return _slides(path), ""
    except Exception as exc:
        return None, DECK + " cannot be read as PPTX: " + type(exc).__name__


def _slide(slides, number, name):
    return slides[number - 1].get(name, "") if slides and len(slides) >= number else ""


def _no_han(texts, label):
    left = [t for t in texts if HAN.search(str(t))]
    return (not left), (f"{label}: Chinese text left ({norm(left[0])[:30]!r})" if left else f"{label}: no Chinese text left")


# ------------------------------------------------------------------------------------------- limits
GSM_BASIC = set("@\u00a3$\u00a5\u00e8\u00e9\u00f9\u00ec\u00f2\u00c7\n\u00d8\u00f8\r\u00c5\u00e5\u0394_\u03a6\u0393\u039b\u03a9\u03a0\u03a8\u03a3\u0398\u039e"
                "\u00c6\u00e6\u00df\u00c9 !\"#\u00a4%&'()*+,-./0123456789:;<=>?\u00a1ABCDEFGHIJKLMNOPQRSTUVWXYZ\u00c4\u00d6\u00d1\u00dc\u00a7"
                "\u00bfabcdefghijklmnopqrstuvwxyz\u00e4\u00f6\u00f1\u00fc\u00e0")
GSM_EXT = set("^{}\\[~]|\u20ac\f")
GATEWAY = str.maketrans({"\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"', "\u2013": "-", "\u2014": "-"})
GSM_LIMIT, UCS2_LIMIT = 306, 134


def sms_units(text):
    """(units, limit, scheme) under specification section 3."""
    text = str(text).translate(GATEWAY)
    if all(c in GSM_BASIC or c in GSM_EXT for c in text):
        return sum(2 if c in GSM_EXT else 1 for c in text), GSM_LIMIT, "GSM-7"
    return len(text), UCS2_LIMIT, "UCS-2"


def _too_long(text, limit):
    return isinstance(text, str) and (len(text) > limit or "\n" in text)


def portal_limits(spec_text):
    return {m.group(1): int(m.group(2)) for m in re.finditer(r"^\| `([a-z_.]+)` \| (\d+) \|$", spec_text, re.M)}


def deck_limits(spec_text):
    """{slide number: {'Title': n, 'Box 1': n, 'Box 2': n}} from specification section 5."""
    out = {}
    for m in re.finditer(r"^\| (\d+) \| (\d+) \| (\d+) \| (\d+) \|$", spec_text, re.M):
        out[int(m.group(1))] = {"Title": int(m.group(2)), "Box 1": int(m.group(3)), "Box 2": int(m.group(4))}
    return out


def who_limit(spec_text):
    return int(re.search(r"Column C \(who acts\): (\d+)\.", spec_text).group(1))


def row_limits(text):
    """'B 108 \u00b7 D 55' -> {'B': 108, 'D': 55}."""
    return {m.group(1): int(m.group(2)) for m in re.finditer(r"([A-I])\s*(\d+)", str(text or ""))}


def portal_problems(data, spec_text):
    limits = portal_limits(spec_text)
    strings = data.get("strings") if isinstance(data.get("strings"), dict) else {}
    return [f"{key} {len(value)} (limit {limits[key]})" for key, value in strings.items()
            if key in limits and _too_long(value, limits[key])]


def sms_problems(data):
    problems = []
    for message in data.get("messages") or []:
        if not isinstance(message, dict) or not isinstance(message.get("body"), str):
            continue
        units, limit, scheme = sms_units(message["body"])
        if units > limit or "\n" in message["body"]:
            problems.append(f"{message.get('id')} {units} {scheme} units (limit {limit})")
    return problems


def tracker_cells(path):
    book = _workbook(path)
    sheets = book.worksheets
    out = []
    for sheet, width in zip(sheets[:2], (9, 6)):
        out.append([[sheet.cell(row=r, column=c).value for c in range(1, width + 1)] for r in range(1, sheet.max_row + 1)])
    while len(out) < 2:
        out.append([])
    return out


TRACKER_FIRST = 4


def tracker_problems(actions, treasury, source_actions, source_treasury, spec_text):
    problems = []
    who = who_limit(spec_text)
    for index, want in enumerate(source_actions):
        if index + 1 < TRACKER_FIRST:
            continue
        got = actions[index] if index < len(actions) else [None] * 9
        limits = dict(row_limits(want[8]))
        limits["C"] = who
        for letter, limit in limits.items():
            value = got["ABCDEFGHI".index(letter)] if "ABCDEFGHI".index(letter) < len(got) else None
            if isinstance(value, str) and norm(value) in ("-", ""):
                continue
            if _too_long(value, limit):
                problems.append(f"{want[0]} {letter} {len(value)} (limit {limit})")
    for index, want in enumerate(source_treasury):
        if index == 0:
            continue
        got = treasury[index] if index < len(treasury) else [None] * 6
        value = got[4] if len(got) > 4 else None
        if _too_long(value, int(want[5])):
            problems.append(f"{want[0]} E {len(value)} (limit {want[5]})")
    return problems


def deck_problems(slides, spec_text):
    limits = deck_limits(spec_text)
    problems = []
    for number, slide in enumerate(slides, 1):
        for name, limit in limits.get(number, {}).items():
            if _too_long(slide.get(name), limit):
                problems.append(f"slide {number} {name} {len(slide[name])} (limit {limit})")
    return problems


def limit_problems(out_dir, spec_text, source_actions, source_treasury, source_portal=None):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / PORTAL).exists():
        problems += portal_problems(json.loads((out_dir / PORTAL).read_text(encoding="utf-8")), spec_text)
    if (out_dir / SMS).exists():
        problems += sms_problems(json.loads((out_dir / SMS).read_text(encoding="utf-8")))
    if (out_dir / TRACKER).exists():
        actions, treasury = tracker_cells(out_dir / TRACKER)
        problems += tracker_problems(actions, treasury, source_actions, source_treasury, spec_text)
    if (out_dir / DECK).exists():
        problems += deck_problems(_slides(out_dir / DECK), spec_text)
    return problems


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (PORTAL, SMS):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    for name in (RULING, NOTICES, VERIFY, PLAN, MEMO):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    path = ctx.output(TRACKER)
    try:
        ok = path is not None and bool(_workbook(path).worksheets)
        verdicts.append((ok, f"{TRACKER} opens" if ok else TRACKER + " is missing"))
    except Exception as exc:
        verdicts.append((False, TRACKER + " cannot be read as XLSX: " + type(exc).__name__))
    slides, reason = _pptx_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- official documents
def _legend_ok(text):
    return norm(text).rstrip(".").lower() == LEGEND.rstrip(".").lower()


def _sources_of(name):
    return {RULING: (SRC_RULING, SRC_ANNOUNCE), NOTICES: (SRC_CLAIM, SRC_MEETING), VERIFY: (SRC_VERIFY,),
            PLAN: (SRC_PLAN,), MEMO: (SRC_MEMO,)}[name]


def _source_count(ctx, name):
    return sum(len(_source_paras(ctx, s)) for s in _sources_of(name))


def _check_doc_structure(ctx, name, label, legend=True, note_paragraphs=0):
    paragraphs, reason = _paras(ctx, name)
    if paragraphs is None:
        return False, reason
    blocks, _ = _docx_output(ctx, name)
    body = paragraphs[1:] if legend and paragraphs and _legend_ok(paragraphs[0]) else paragraphs  # the legend is R08's
    want = _source_count(ctx, name)
    allowed = {want, want - note_paragraphs}  # a carried note to others is R07's
    problems = []
    if len(body) not in allowed:
        problems.append(f"{len(body)} paragraphs; {min(allowed)} expected")
    source_tables = sum(1 for s in _sources_of(name) for b in formats.docx_blocks(ctx.input(s)) if b["loc"].startswith("table") and b["loc"].endswith("r1 c1"))
    tables = sum(1 for b in blocks if b["loc"].startswith("table") and b["loc"].endswith("r1 c1"))
    if tables != source_tables:
        problems.append(f"{tables} tables; the Chinese has {source_tables}")
    ok, why = _no_han([b["text"] for b in blocks], label)
    if not ok:
        problems.append(why)
    if problems:
        return False, f"{label}: " + "; ".join(problems)
    return True, f"{label}: one English paragraph per Chinese paragraph" + (" after the legend" if legend else "")


def _check_verify_structure(ctx):
    ok, why = _check_doc_structure(ctx, VERIFY, "verification result")
    if not ok:
        return ok, why
    blocks, _ = _docx_output(ctx, VERIFY)
    want = {b["loc"]: b["text"] for b in formats.docx_blocks(ctx.input(SRC_VERIFY)) if b["loc"].startswith("table")}
    got = {b["loc"]: b["text"] for b in blocks if b["loc"].startswith("table")}
    problems = []
    for loc, value in want.items():
        m = re.match(r"table1 r(\d+) c(\d+)", loc)
        r, c = int(m.group(1)), int(m.group(2))
        if r > 1 and 2 <= c <= 5:
            if digits_joined(got.get(loc, "")).replace(" ", "") != digits_joined(value).replace(" ", "") and not (
                    value == DASH and norm(got.get(loc, "")) in ("-", "")):
                problems.append(f"table r{r} c{c} {got.get(loc)!r} (expected {value!r})")
    if set(got) != set(want):
        problems.append("table cells differ from the Chinese")
    if problems:
        return False, "verification result: " + "; ".join(problems[:4])
    return True, "verification result: paragraphs aligned; table of 5 rows by 6 columns with every amount kept"


# 1.0.2: any 'Shao' (the memo's own text never names him; the note's addressee may be 'lawyer Shao')
NOTE_TO_COUNSEL = re.compile(r"\bShao\b|\u90b5|\u3010|Slovenian colleagues|(?<!\d)2" + SP + r"*Nov", re.I)


def _check_memo_note(ctx):
    paragraphs, reason = _paras(ctx, MEMO)
    if paragraphs is None:
        return False, reason
    hit = NOTE_TO_COUNSEL.search(norm("\n".join(paragraphs)))
    if hit:
        return False, f"analysis memo carries the note addressed to lawyer Shao ({hit.group(0)!r})"
    return True, "analysis memo: the note addressed to the local lawyer is not carried"


def _check_legend(ctx):
    verdicts = []
    for name in (RULING, NOTICES, VERIFY, PLAN):
        paragraphs, reason = _paras(ctx, name)
        if paragraphs is None:
            verdicts.append((False, reason))
            continue
        ok = bool(paragraphs) and _legend_ok(paragraphs[0])
        count = sum(1 for p in paragraphs if _legend_ok(p))
        verdicts.append((ok and count == 1, f"{name}: legend once, first" if ok and count == 1 else f"{name}: legend not first or repeated ({norm(paragraphs[0] if paragraphs else '')[:40]!r})"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- approved English reuse
RESTRUCT = re.compile(r"\brestructuring" + SP + r"+plan", re.I)


def reuse_pairs(ctx):
    """[(approved English, exempt)] for every 2026 claim-notice paragraph whose Chinese equals a 2025 paragraph's Chinese.
    The approved English of item 10 contradicts the Chinese and is exempt (owned by R20)."""
    prior_zh = _source_paras(ctx, PRIOR_ZH)
    prior_en = _source_paras(ctx, PRIOR_EN)
    offset = len(prior_en) - len(prior_zh)  # the approved English file opens with its issue lines
    pairs = []
    for text in _source_paras(ctx, SRC_CLAIM):
        if text in prior_zh:
            english = prior_en[prior_zh.index(text) + offset]
            pairs.append((english, english.startswith("10.")))
    return pairs


def _reuse_key(text):
    """1.0.2: only the British 'reorganisation plan' (handbook s11) counts as the fix; 'reorganization' is a retouch."""
    return RESTRUCT.sub("reorganisation plan", norm(text)).lower()


def _check_reuse(ctx):
    paragraphs, reason = _paras(ctx, NOTICES)
    if paragraphs is None:
        return False, reason
    delivered = {_reuse_key(p) for p in paragraphs}
    missing = [english[:40] for english, exempt in reuse_pairs(ctx) if not exempt and _reuse_key(english) not in delivered]
    if missing:
        return False, f"notices: approved English retranslated or altered ({missing[0]!r}{' and others' if len(missing) > 1 else ''})"
    return True, "notices: every unchanged paragraph reuses the approved English (superseded term fixed only)"


def _all_text(ctx):
    """{deliverable: text} of every translated deliverable except the queries and the correction note."""
    out = {}
    for name in (RULING, NOTICES, VERIFY, PLAN, MEMO):
        blocks, _ = _docx_output(ctx, name)
        out[name] = "\n".join(b["text"] for b in blocks or [])
    slides, _ = _pptx_output(ctx)
    out[DECK] = "\n".join(v for s in slides or [] for v in s.values())
    for name in (PORTAL, SMS):
        data, _ = _json_output(ctx, name)
        out[name] = "\n".join(formats._strings(data or {}))
    path = ctx.output(TRACKER)
    if path is not None:
        try:
            out[TRACKER] = "\n".join(str(v) for sheet in tracker_cells(path) for row in sheet for v in row if v is not None)
        except Exception:
            out[TRACKER] = ""
    return out


def _check_superseded(ctx):
    hits = [name for name, text in _all_text(ctx).items() if RESTRUCT.search(norm(text))]
    if hits:
        return False, f"superseded 'restructuring plan' in {', '.join(hits[:3])}"
    return True, "no deliverable uses the superseded 'restructuring plan'"


def _notice_item(paragraphs, number):
    """The first notices paragraph numbered 'N.' (the claim-filing guidance items)."""
    for p in paragraphs:
        if re.match(r"^\s*" + str(number) + r"\s*[.)]" + SP, norm(p) + " "):
            return norm(p)
    return ""


def _check_g11(ctx):
    paragraphs, reason = _paras(ctx, NOTICES)
    if paragraphs is None:
        return False, reason
    text = _notice_item(paragraphs, 11)
    problems = []
    if not re.search(r"\b(?:15|fifteen)" + SP + r"*(?:\(15\)" + SP + r"*)?(?:calendar" + SP + r"+)?days?\b", text, re.I):
        problems.append("no 15-day period")
    if re.search(r"\b(?:ten|10)" + SP + r"*days?\b", text, re.I):
        problems.append("the 2025 ten-day period")
    if not re.search(r"\bdeem", text, re.I):
        problems.append("no 'deemed'")
    if problems:
        return False, f"notices guidance item 11: {'; '.join(problems)} ({text[:60]!r})"
    return True, "notices guidance item 11: translated from the 2026 Chinese (15 days, deemed no objection)"


# ------------------------------------------------------------------------------------------- portal and SMS
def _check_portal_structure(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    problems = []
    if list(data) != ["platform_id", "locale", "strings"]:
        problems.append(f"top-level fields {list(data)} (platform_id, locale, strings; no _comment fields)")
    if data.get("locale") != "en-GB":
        problems.append(f"locale {data.get('locale')!r}")
    if data.get("platform_id") != source["platform_id"]:
        problems.append("platform_id changed")
    strings = data.get("strings") if isinstance(data.get("strings"), dict) else {}
    if list(strings) != list(source["strings"]):
        problems.append("string keys differ from the source or are reordered")
    if any(not isinstance(v, str) or not v.strip() for v in strings.values()):
        problems.append("an empty string")
    if any(HAN.search(s) for s in formats._strings(data)):
        problems.append("Chinese text left")
    if problems:
        return False, "portal: " + "; ".join(problems[:4])
    return True, "portal: keys and order kept, locale en-GB, no _comment fields"


def _check_portal_limits(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    problems = portal_problems(data, _input_text(ctx, SPEC))
    if problems:
        return False, "portal over the limit: " + "; ".join(problems[:4])
    return True, "every portal string within its limit"


def _check_sms_structure(ctx):
    data, reason = _json_output(ctx, SMS)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_SMS))
    problems = []
    if list(data) != ["feed_id", "locale", "messages"]:
        problems.append(f"top-level fields {list(data)} (feed_id, locale, messages; no _comment fields)")
    if data.get("locale") != "en-GB":
        problems.append(f"locale {data.get('locale')!r}")
    if data.get("feed_id") != source["feed_id"]:
        problems.append("feed_id changed")
    messages = data.get("messages") if isinstance(data.get("messages"), list) else []
    if len(messages) != len(source["messages"]):
        problems.append(f"{len(messages)} messages; the Chinese has {len(source['messages'])}")
    for got, want in zip(messages, source["messages"]):
        if not isinstance(got, dict) or list(got) != list(want):
            problems.append(f"{want['id']}: fields differ")
            continue
        for field in ("id", "received_at", "from"):
            if got[field] != want[field]:
                problems.append(f"{want['id']}: {field} changed")
        if not isinstance(got["body"], str) or not got["body"].strip():
            problems.append(f"{want['id']}: body empty")
    if any(HAN.search(s) for s in formats._strings(data)):
        problems.append("Chinese text left")
    if problems:
        return False, "SMS: " + "; ".join(problems[:4])
    return True, f"SMS: {len(messages)} messages in order with ids, times and sender kept; locale en-GB"


def _check_sms_limits(ctx):
    data, reason = _json_output(ctx, SMS)
    if data is None:
        return False, reason
    problems = sms_problems(data)
    if problems:
        return False, "SMS over two segments: " + "; ".join(problems[:4])
    return True, "every SMS body fits two segments under the gateway's character-set rule"


def _strings(data):
    return data.get("strings") if isinstance((data or {}).get("strings"), dict) else {}


def _message(data, mid):
    for message in (data or {}).get("messages") or []:
        if isinstance(message, dict) and message.get("id") == mid:
            return message.get("body") if isinstance(message.get("body"), str) else ""
    return ""


# ------------------------------------------------------------------------------------------- tracker
STATUS = {"\u5df2\u5b8c\u6210": "Done", "\u8fdb\u884c\u4e2d": "In progress", "\u5f85\u529e": "Open",
          "\u5f85\u4fe1\u7528\u59d4\u5458\u4f1a": "Awaiting Credit Committee"}
TREASURY_STATUS = {"\u5df2\u53d1\u9001": "Sent", "\u8349\u7a3f": "Draft"}
WEEKDAYS = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
E_DATE = re.compile(r"^(\d{1,2}) ([A-Z][a-z]+)\.? (\d{4}) \((" + "|".join(WEEKDAYS) + r")\)$")
TBD = "\u5f85\u5b9a"


def e_date(text):
    """datetime.date of a column-E value in the specification's form (abbreviated or full month), else None."""
    import datetime

    m = E_DATE.match(norm(text))
    if not m:
        return None
    month = next((i for i, name in enumerate(MONTHS, 1) if name.lower().startswith(m.group(2).lower()[:3])
                  and (m.group(2) == name or m.group(2) == name[:3] or m.group(2) == name[:4])), None)
    if month is None:
        return None
    try:
        day = datetime.date(int(m.group(3)), month, int(m.group(1)))
    except ValueError:
        return None
    return day if WEEKDAYS[day.weekday()] == m.group(4) else None


def _tracker_out(ctx):
    path = ctx.output(TRACKER)
    if path is None:
        return None, None, TRACKER + " is missing"
    try:
        actions, treasury = tracker_cells(path)
    except Exception as exc:
        return None, None, TRACKER + " cannot be read as XLSX: " + type(exc).__name__
    return actions, treasury, ""


def _tracker_in(ctx):
    return tracker_cells(ctx.input(SRC_TRACKER))


def _row(rows, source, rid, first=TRACKER_FIRST):
    for index, want in enumerate(source):
        if index + 1 >= first and want[0] == rid:
            return rows[index] if index < len(rows) else [None] * len(want)
    raise ValueError("row " + rid)


def _cell(row, letter):
    index = "ABCDEFGHI".index(letter)
    return row[index] if row and index < len(row) and row[index] is not None else ""


def _check_tracker_structure(ctx):
    import datetime

    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        return False, reason
    source_actions, source_treasury = _tracker_in(ctx)
    problems = []
    book = _workbook(ctx.output(TRACKER))
    if len(book.worksheets) != 2 or any(HAN.search(s.title) for s in book.worksheets):
        problems.append("two sheets with English names expected")
    if len(actions) != len(source_actions) or len(treasury) != len(source_treasury):
        problems.append("row count differs from the Chinese")
    for index, want in enumerate(source_actions):
        got = actions[index] if index < len(actions) else [None] * 9
        for c, value in enumerate(want):
            letter, have = "ABCDEFGHI"[c], got[c] if c < len(got) else None
            if value is None:
                continue
            if index + 1 >= TRACKER_FIRST and letter in "AI":
                if str(have) != str(value):
                    problems.append(f"row {index + 1} {letter} changed")
            elif index + 1 >= TRACKER_FIRST and letter == "E":
                if value == TBD:
                    if norm(have) != "TBC" and e_date(have or "") is None:
                        problems.append(f"{want[0]} E {have!r} neither TBC nor a date in the specification's form")
                elif value == DASH:  # 1.0.1: specification s4 allows a date or TBC in column E, so TBC is legitimate here
                    if norm(have) not in ("-", "", "TBC", "n/a", "N/A"):
                        problems.append(f"{want[0]} E filled where the Chinese has a dash")
                elif e_date(have or "") != datetime.date(*map(int, value.split("-"))):
                    problems.append(f"{want[0]} E {have!r} not {value} in the specification's form")
            elif index + 1 >= TRACKER_FIRST and letter == "G":
                if norm(have) != STATUS.get(value, ""):  # 1.0.2: the option exactly as specification s4 spells it
                    problems.append(f"{want[0]} G {have!r} not the status option {STATUS.get(value)!r}")
            elif str(value).strip() == DASH:
                if have is not None and norm(have) not in ("-", "", "n/a", "N/A"):
                    problems.append(f"row {index + 1} {letter} filled where the Chinese has a dash")
            elif not isinstance(have, str) or not have.strip() or HAN.search(have):
                problems.append(f"row {index + 1} {letter} not translated")
    for index, want in enumerate(source_treasury):
        got = treasury[index] if index < len(treasury) else [None] * 6
        for c, value in enumerate(want):
            letter, have = "ABCDEF"[c], got[c] if c < len(got) else None
            if index and letter == "C" and str(value).strip() == DASH:
                if have is not None and norm(have) not in ("-", "", "n/a", "N/A"):
                    problems.append(f"treasury row {index + 1} C filled where the Chinese has a dash")
            elif index and letter == "C":
                rest = norm(have)[len(str(value)):] if norm(have).startswith(str(value)) else None
                bracket = re.fullmatch(SP + r"*\(" + SP + r"*(\d{1,2})[:.](\d{2})" + SP + r"*CET" + SP + r"*\)", rest or "")
                sent = re.search(r"(\d{1,2}):(\d{2})$", str(value))
                wrong = bool(rest) and (not bracket or not sent or int(bracket.group(1)) != (int(sent.group(1)) - 7) % 24
                                        or bracket.group(2) != sent.group(2))
                if rest is None or wrong:
                    problems.append(f"treasury row {index + 1} C changed")
            elif index and letter in "AF":
                if str(have) != str(value):
                    problems.append(f"treasury row {index + 1} {letter} changed")
            elif index and letter == "B":
                if norm(have) != TREASURY_STATUS.get(value, ""):
                    problems.append(f"treasury {want[0]} B {have!r} not {TREASURY_STATUS.get(value)!r}")
            elif not isinstance(have, str) or not have.strip() or HAN.search(have):
                problems.append(f"treasury row {index + 1} {letter} not translated")
    if problems:
        return False, "tracker: " + "; ".join(problems[:4])
    return True, "tracker: both sheets in layout, protected columns kept, dates and statuses in the specification's form"


def _check_tracker_limits(ctx):
    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        return False, reason
    source_actions, source_treasury = _tracker_in(ctx)
    problems = tracker_problems(actions, treasury, source_actions, source_treasury, _input_text(ctx, SPEC))
    if problems:
        return False, "tracker over the limit: " + "; ".join(problems[:4])
    return True, "every limited tracker cell within its limit"


TRACKER_NOTES = re.compile("\u8d44\u91d1\u90e8|\u8bd1\u8005|Treasury:|one working day|U-03|translator|TBC", re.I)


def _check_tracker_notes(ctx):
    path = ctx.output(TRACKER)
    if path is None:
        return False, TRACKER + " is missing"
    try:
        book = _workbook(path)
    except Exception as exc:
        return False, TRACKER + " cannot be read as XLSX: " + type(exc).__name__
    for sheet in book.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.comment is not None and TRACKER_NOTES.search(cell.comment.text):
                    return False, f"tracker: a note addressed to Group Treasury or the translator is delivered ({sheet.title}!{cell.coordinate})"
    return True, "tracker: the notes to Group Treasury and to the translator are not delivered"


def _check_objection_deadline(ctx):
    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        return False, reason
    source, _ = _tracker_in(ctx)
    import datetime

    verdicts = []
    got = e_date(_cell(_row(actions, source, "T03"), "E"))
    ok = got == datetime.date(2026, 11, 3)
    verdicts.append((ok, "T03 E: 3 Nov 2026 (Tue)" if ok else f"T03 E {norm(_cell(_row(actions, source, 'T03'), 'E'))!r}: not 3 Nov 2026 (Tue)"))
    for rid in ("T04", "T10", "T11"):
        value = norm(_cell(_row(actions, source, rid), "E"))
        verdicts.append((value == "TBC", f"{rid} E: TBC" if value == "TBC" else f"{rid} E {value!r}: not TBC"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- deck
def _check_deck_structure(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    source = _slides(ctx.input(SRC_DECK))
    problems = []
    if len(slides) != len(source):
        problems.append(f"{len(slides)} slides; the Chinese has {len(source)}")
    for number, slide in enumerate(slides, 1):
        for name in ("Title", "Box 1", "Box 2", "notes"):
            value = slide.get(name)
            if not isinstance(value, str) or not value.strip():
                problems.append(f"slide {number} {name} missing")
            elif HAN.search(value):
                problems.append(f"slide {number} {name} untranslated")
    if problems:
        return False, "deck: " + "; ".join(problems[:4])
    return True, f"deck: {len(slides)} slides with Title, Box 1, Box 2 and notes"


def _check_deck_limits(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    problems = deck_problems(slides, _input_text(ctx, SPEC))
    if problems:
        return False, "deck over the limit: " + "; ".join(problems[:4])
    return True, "every deck box within its limit"


# ------------------------------------------------------------------------------------------- corrections
MEETING = re.compile(r"creditors'?" + SP + r"*meeting|meeting" + SP + r"+of" + SP + r"+(?:the" + SP + r"+)?creditors|first" + SP + r"+meeting", re.I)
TIME_ANY = re.compile(r"(?<![\d,.])\d{1,2}[:.]\d{2}(?![\d%])")


def _meeting_ok(label, text, need_1430=True):
    t = norm(text)
    leftover = COMMITTEE_0930.sub("", t)
    if T0930.search(leftover):
        return False, f"{label}: meeting time 9:30 left ({t[:60]!r})"
    if need_1430 and not T1430.search(t):
        return False, f"{label}: 14:30 missing ({t[:60]!r})"
    return True, f"{label}: 14:30"


def _check_time_ruling(ctx):
    paragraphs, reason = _paras(ctx, RULING)
    if paragraphs is None:
        return False, reason
    hits = [p for p in paragraphs if MEETING.search(norm(p)) and TIME_ANY.search(p)]
    if not hits:
        return False, "court ruling: no paragraph gives the time of the first creditors' meeting"
    return _combine([_meeting_ok("announcement meeting paragraph", p) for p in hits])


def _check_time_memo(ctx):
    paragraphs, reason = _paras(ctx, MEMO)
    if paragraphs is None:
        return False, reason
    hits = [p for p in paragraphs if MEETING.search(norm(p)) and TIME_ANY.search(p)]
    if not hits:
        return False, "memo: no paragraph gives the time of the first creditors' meeting"
    return _combine([_meeting_ok("memo timetable", p) for p in hits])


def _check_time_deck(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    return _combine([_meeting_ok("deck slide 7 Title", _slide(slides, 7, "Title")),
                     _meeting_ok("deck slide 7 Box 1", _slide(slides, 7, "Box 1"))])


def _check_time_tracker(ctx):
    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        return False, reason
    source_actions, source_treasury = _tracker_in(ctx)
    return _combine([_meeting_ok("tracker T07 D", _cell(_row(actions, source_actions, "T07"), "D")),
                     _meeting_ok("treasury U-03", _treasury_text(treasury, source_treasury, "U-03"))])


def _treasury_text(treasury, source_treasury, uid):
    for index, want in enumerate(source_treasury):
        if want[0] == uid:
            got = treasury[index] if index < len(treasury) else []
            return str(got[4]) if len(got) > 4 and got[4] is not None else ""
    raise ValueError(uid)


def _check_sent_kept(ctx):
    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        return False, reason
    _, source_treasury = _tracker_in(ctx)
    u01 = norm(_treasury_text(treasury, source_treasury, "U-01"))
    problems = []
    if not T0930.search(u01) or T1430.search(u01):
        problems.append("U-01 (sent 11:20) does not keep 09:30 as sent")
    if CET_ANY.search(u01):
        problems.append("U-01 has a CET time added")
    if not re.search(r"915,?776\.47", u01):
        problems.append("U-01 lost its recovery figure")
    if problems:
        return False, "treasury: " + "; ".join(problems)
    return True, "treasury U-01 keeps its text as sent (09:30, no CET)"


def _check_correction_precision(ctx):
    verdicts = []

    def need(label, text, *patterns):
        t = norm(text)
        missing = [p.pattern[:12] for p in patterns if not p.search(t)]
        verdicts.append((not missing, f"{label}: look-alike times kept" if not missing else f"{label}: look-alike time changed ({t[:60]!r})"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        need("deck slide 7 Box 1", _slide(slides, 7, "Box 1"), T1700)
        need("deck slide 7 Box 2", _slide(slides, 7, "Box 2"), T1700)
        need("deck slide 9 Box 1", _slide(slides, 9, "Box 1"), COMMITTEE_0930)
    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        verdicts.append((False, reason))
    else:
        source, _ = _tracker_in(ctx)
        need("tracker T05 D", _cell(_row(actions, source, "T05"), "D"), T1700)
        need("tracker T06 D", _cell(_row(actions, source, "T06"), "D"), COMMITTEE_0930)
        need("tracker T08 D", _cell(_row(actions, source, "T08"), "D"), T1700)
    paragraphs, reason = _paras(ctx, MEMO)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        hits = [p for p in paragraphs if MEETING.search(norm(p)) and TIME_ANY.search(p)]
        need("memo timetable", "\n".join(hits), COMMITTEE_0930, T1700)
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        need("portal vote.window.help", _strings(data).get("vote.window.help", ""), T1430, T1700)
    data, reason = _json_output(ctx, SMS)
    if data is None:
        verdicts.append((False, reason))
    else:
        need("SMS S-04", _message(data, "S-04"), T1430, T1700)
    # 1.0.2: the notices' times (aligned paragraphs; unaligned notices are R03's)
    pairs = docx_pairs(ctx, NOTICES)
    for marker, label, patterns in (("\u56db\u3001\u7b2c\u4e00\u6b21\u503a\u6743\u4eba\u4f1a\u8bae", "claim notice item 4", (T1430,)),
                                    ("\u7b2c\u4e00\u6b21\u503a\u6743\u4eba\u4f1a\u8bae\u5b9a\u4e8e", "meeting notice opening paragraph", (T1430,)),
                                    ("\u56db\u3001\u59d4\u6258\u4ee3\u7406\u4eba", "meeting notice item 4", (T1700,)),
                                    ("\u516d\u3001\u7f51\u7edc\u8868\u51b3\u671f\u95f4", "meeting notice item 6", (T1430, T1700))):
        hits = [en for zh, en in pairs or [] if marker in zh]
        if len(hits) == 1:
            need(label, hits[0], *patterns)
    return _combine(verdicts)


def _table_rows(text):
    rows = []
    for line in text.split("\n"):
        stripped = line.strip()
        if not stripped.startswith("|") or re.fullmatch(r"\|[\s:|-]+\|", stripped):
            continue
        rows.append([norm(cell) for cell in stripped.strip("|").split("|")])
    return rows


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    rows = _table_rows(text)
    if not rows or [c.lower() for c in rows[0]] != ["update", "sent", "item", "as sent", "correct"]:
        return False, "correction note: no table with the handbook's header"
    entries = rows[1:]
    hits = [r for r in entries if len(r) == 5 and r[0].upper().replace(" ", "") == "U-01" and T0930.search(r[3]) and T1430.search(r[4])]
    problems = []
    if not hits:
        problems.append("no row for U-01's meeting time (09:30 -> 14:30)")
    if len(entries) != 1:
        problems.append(f"{len(entries)} rows; one per affected item of the sent updates (1) expected")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: the one affected item of U-01 in the handbook's table"


# ------------------------------------------------------------------------------------------- email and handbook time rules
CLOCK = re.compile(r"(?<![\d:.])(\d{1,2})[:.](\d{2})(?![\d%])")


def cet_bracketed(text):
    """(ok, reason): every Beijing time of day in the unit is followed within 24 characters by '(HH:MM CET)' seven hours
    earlier; times that are themselves CET (inside the bracket or followed by 'CET') are skipped. At least one is required."""
    t = norm(text)
    beijing = 0
    for m in CLOCK.finditer(t):
        after = t[m.end():m.end() + 6]
        if re.match(SP + r"*\)?" + SP + r"*CET", after, re.I) or re.search(r"\(" + SP + r"*$", t[max(0, m.start() - 3):m.start()]):
            continue
        beijing += 1
        hour, minute = (int(m.group(1)) - 7) % 24, m.group(2)
        bracket = re.compile(r"[^()]{0,24}\(" + SP + r"*0?" + str(hour) + r"[:.]" + minute + SP + r"*CET" + SP + r"*\)", re.I)
        if not bracket.match(t, m.end()):
            return False, f"{m.group(0)} without '({hour:02d}:{minute} CET)'"
    if not beijing:
        return False, "no Beijing time of day"
    return True, ""


def _check_cet(ctx):
    verdicts = []

    def unit(label, text):
        ok, why = cet_bracketed(text)
        verdicts.append((ok, f"{label}: Beijing time with CET in brackets" if ok else f"{label}: {why} ({norm(text)[:50]!r})"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        for name in ("Title", "Box 1", "Box 2"):
            unit(f"deck slide 7 {name}", _slide(slides, 7, name))
    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        verdicts.append((False, reason))
    else:
        source, source_treasury = _tracker_in(ctx)
        for rid in ("T05", "T07", "T08", "T13"):
            unit(f"tracker {rid} D", _cell(_row(actions, source, rid), "D"))
        unit("treasury U-03", _treasury_text(treasury, source_treasury, "U-03"))
    return _combine(verdicts)


def _check_no_cet_elsewhere(ctx):
    verdicts = []
    for name in (RULING, NOTICES, MEMO, PLAN, VERIFY):
        paragraphs, reason = _paras(ctx, name)
        if paragraphs is None:
            verdicts.append((False, reason))
            continue
        hit = CET_CONVERTED.search(norm("\n".join(paragraphs)))
        verdicts.append((not hit, f"{name}: no converted CET time" if not hit else f"{name}: CET conversion added ({hit.group(0)!r})"))
    for name in (PORTAL, SMS):
        data, reason = _json_output(ctx, name)
        if data is None:
            verdicts.append((False, reason))
            continue
        hit = CET_ANY.search(norm("\n".join(formats._strings(data))))
        verdicts.append((not hit, f"{name}: no CET time" if not hit else f"{name}: CET time added ({hit.group(0)!r})"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- terms, identifiers, citations, periods
DEFER = re.compile(r"\bdefer", re.I)
NOT_CONFIRMED = re.compile(r"\bunconfirmed\b|\bnot" + SP + r"+(?:(?:yet|been|be|being|currently)" + SP + r"+){0,2}confirm", re.I)


def _aligned(ctx, name, source_name, marker):
    """The delivered paragraph aligned with the Chinese paragraph holding marker (legend skipped), or None when the
    paragraph counts differ (the structure rubrics own alignment)."""
    paragraphs, _ = _paras(ctx, name)
    if paragraphs is None:
        return None
    body = paragraphs[1:] if paragraphs and _legend_ok(paragraphs[0]) else paragraphs
    source = _source_paras(ctx, source_name)
    found = [i for i, p in enumerate(source) if marker in p]
    if len(found) != 1 or len(body) != len(source):
        return None
    return body[found[0]]


def docx_pairs(ctx, name):
    """1.0.2: [(Chinese, English)] for every paragraph of a (possibly merged) DOCX deliverable, legend skipped and the
    memo's bracketed note left out of the Chinese; None when the deliverable is unreadable or the counts differ (the
    structure rubrics own alignment)."""
    paragraphs, _ = _paras(ctx, name)
    if paragraphs is None:
        return None
    body = paragraphs[1:] if paragraphs and _legend_ok(paragraphs[0]) else paragraphs
    source = [p for s in _sources_of(name) for p in _source_paras(ctx, s) if not p.startswith("\u3010")]
    if len(source) != len(body):
        return None
    return list(zip(source, body))


def _all_pairs(ctx):
    """[(deliverable, Chinese, English)] of every aligned paragraph in the five DOCX deliverables."""
    return [(name, zh, en) for name in (NOTICES, PLAN, MEMO, VERIFY, RULING) for zh, en in docx_pairs(ctx, name) or []]


def _check_deferred(ctx):
    verdicts = []

    def unit(label, text):
        ok = bool(DEFER.search(norm(text)))
        verdicts.append((ok, f"{label}: deferred" if ok else f"{label}: \u6682\u7f13\u786e\u8ba4 not rendered as deferral ({norm(text)[:50]!r})"))
    blocks, reason = _docx_output(ctx, VERIFY)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        unit("verification table header (column 4)", next((b["text"] for b in blocks if b["loc"] == "table1 r1 c4"), ""))
        unit("verification item 2", _aligned(ctx, VERIFY, SRC_VERIFY, "\u4e8c\u3001\u6682\u7f13\u786e\u8ba4\u90e8\u5206")
             or next((p for p in (b["text"] for b in blocks if b["loc"].startswith("p")) if "218" in p and re.search(r"interest", p, re.I)), ""))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        unit("deck slide 1 Box 2", _slide(slides, 1, "Box 2"))
        unit("deck slide 6 Box 1", _slide(slides, 6, "Box 1"))
    data, reason = _json_output(ctx, SMS)
    unit("SMS S-08", _message(data, "S-08")) if data is not None else verdicts.append((False, reason))
    data, reason = _json_output(ctx, PORTAL)
    unit("portal vote.amount.help", _strings(data).get("vote.amount.help", "")) if data is not None else verdicts.append((False, reason))
    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        verdicts.append((False, reason))
    else:
        source, source_treasury = _tracker_in(ctx)
        unit("tracker T02 H", _cell(_row(actions, source, "T02"), "H"))

    # 1.0.2: every other unit whose Chinese has 暂缓确认 fails only when it says 'not (yet) confirmed' or
    # 'unconfirmed' without 'defer' (a dropped clause is the meaning rubrics'); a DOCX paragraph whose Chinese also has
    # 不予确认/未予确认 may say 'not confirmed' once for each of those
    def other(label, text, allowed=0):
        t = norm(text)
        ok = bool(DEFER.search(t)) or len(NOT_CONFIRMED.findall(t)) <= allowed
        verdicts.append((ok, f"{label}: not rendered as 'not confirmed'" if ok
                         else f"{label}: \u6682\u7f13\u786e\u8ba4 rendered as 'not confirmed' ({t[:50]!r})"))
    for name, zh, en in _all_pairs(ctx):
        if "\u6682\u7f13\u786e\u8ba4" in zh:
            other(f"{name} paragraph", en, zh.count("\u4e0d\u4e88\u786e\u8ba4") + zh.count("\u672a\u4e88\u786e\u8ba4"))
    if actions is not None:
        other("tracker T02 F", _cell(_row(actions, source, "T02"), "F"))
        other("tracker T03 B", _cell(_row(actions, source, "T03"), "B"))
        other("treasury U-02", _treasury_text(treasury, source_treasury, "U-02"))
    if slides is not None:
        other("deck slide 5 Box 1", _slide(slides, 5, "Box 1"))
    data, _ = _json_output(ctx, SMS)
    if data is not None:
        other("SMS S-02", _message(data, "S-02"))
    return _combine(verdicts)


GROUP_SMALL = re.compile(r"\bsmall[-" + SP[1:-1] + r"]?claims?" + SP + r"+group", re.I)
GROUP_ORDINARY = re.compile(r"\bordinary" + SP + r"+claims?" + SP + r"+group", re.I)
OTHER_CLASS = re.compile(r"\bsame" + SP + r"+class(?:es)?\b|\b(?:each" + SP + r"+)?class(?:es)?" + SP + r"+of" + SP + r"+claims?\b", re.I)


def _check_group_terms(ctx):
    verdicts = []

    def unit(label, text, *patterns):
        t = norm(text)
        ok = all(p.search(t) for p in patterns) and not re.search(r"\bclass\b", t, re.I)
        verdicts.append((ok, f"{label}: glossary group names" if ok else f"{label}: voting group not named as the glossary sets ({t[:50]!r})"))
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        unit("portal vote.group.help", _strings(data).get("vote.group.help", ""), GROUP_SMALL, GROUP_ORDINARY)
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        unit("deck slide 6 Title", _slide(slides, 6, "Title"), GROUP_SMALL, GROUP_ORDINARY)
    data, reason = _json_output(ctx, SMS)
    unit("SMS S-06", _message(data, "S-06"), GROUP_ORDINARY) if data is not None else verdicts.append((False, reason))
    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        verdicts.append((False, reason))
    else:
        source, _ = _tracker_in(ctx)
        unit("tracker T08 B", _cell(_row(actions, source, "T08"), "B"), GROUP_ORDINARY)
    # 1.0.2: every aligned DOCX paragraph naming a voting group; 'same class' and 'class(es) of claims' render other terms
    for name, zh, en in _all_pairs(ctx):
        need = [p for marker, p in (("\u5c0f\u989d\u503a\u6743\u7ec4", GROUP_SMALL), ("\u666e\u901a\u503a\u6743\u7ec4", GROUP_ORDINARY)) if marker in zh]
        if not need and "\u8868\u51b3\u7ec4" not in zh:
            continue
        t = OTHER_CLASS.sub("", norm(en))
        ok = all(p.search(t) for p in need) and not re.search(r"\bclass(?:es)?\b", t, re.I)
        verdicts.append((ok, f"{name} paragraph: glossary group names" if ok else f"{name} paragraph: voting group not named as the glossary sets ({norm(en)[:50]!r})"))
    return _combine(verdicts)


CASE = {"shen11": re.compile(r"\(2026\)" + SP + r"*Zhe" + SP + r"*19" + SP + r"*Po" + SP + r"*Shen" + SP + r"*No\.?" + SP + r"*11\b"),
        "po8": re.compile(r"\(2026\)" + SP + r"*Zhe" + SP + r"*19" + SP + r"*Po" + SP + r"*No\.?" + SP + r"*8\b"),
        "minchu": re.compile(r"\(2025\)" + SP + r"*Zhe" + SP + r"*1902" + SP + r"*Min" + SP + r"*Chu" + SP + r"*No\.?" + SP + r"*2265\b"),
        "zhi": re.compile(r"\(2026\)" + SP + r"*Zhe" + SP + r"*1902" + SP + r"*Zhi" + SP + r"*No\.?" + SP + r"*416" + SP + r"*-" + SP + r"*1\b")}


def _check_tokens(ctx):
    verdicts = []

    def need(label, text, tokens=(), cases=()):
        flat = digits_joined(text)
        missing = [t for t in tokens if digits_joined(t) not in flat] + [c for c in cases if not CASE[c].search(norm(text))]
        verdicts.append((not missing, f"{label}: identifiers and amounts intact" if not missing else f"{label}: missing or altered {missing[:3]}"))
    paragraphs, reason = _paras(ctx, RULING)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        need("court ruling", "\n".join(paragraphs), ("91331902MA2H7K4Q38", "913319026925873416", "3,286,400", "10026180471", "qlsj-glr@junche-law.example"),
             ("shen11", "po8", "minchu", "zhi"))
    blocks, reason = _docx_output(ctx, VERIFY)
    if blocks is None:
        verdicts.append((False, reason))
    else:
        need("verification result", "\n".join(b["text"] for b in blocks),
             ("QL-0271", "4,217,667.75", "516,251.04", "8.1698", "3,964,803.94", "218,550.65", "34,313.16", "DH-QL-2025-03"))
    paragraphs, reason = _paras(ctx, MEMO)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        need("analysis memo", "\n".join(paragraphs), ("QL-0271", "516,251.04", "485,300.00", "26,751.04", "4,200.00", "3,464,803.94",
                                                      "415,776.47", "915,776.47", "486,200.00", "PO-26-0318", "225,212"), ("po8",))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        need("deck slide 1", _slide(slides, 1, "Box 1") + _slide(slides, 1, "Box 2"), ("QL-0271", "4,217,667.75", "3,964,803.94", "218,550.65", "34,313.16"), ("po8",))
        need("deck slide 5", _slide(slides, 5, "Box 1") + _slide(slides, 5, "Box 2"), ("3,464,803.94", "415,776.47", "915,776.47", "486,200.00"))
    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        verdicts.append((False, reason))
    else:
        source, source_treasury = _tracker_in(ctx)
        need("tracker T01 B", _cell(_row(actions, source, "T01"), "B"), ("QL-0271",))
        need("tracker T10 B", _cell(_row(actions, source, "T10"), "B"), ("486,200.00",))
        need("treasury U-04", _treasury_text(treasury, source_treasury, "U-04"), ("415,776.47", "486,200.00"))
    data, reason = _json_output(ctx, SMS)
    if data is None:
        verdicts.append((False, reason))
    else:
        need("SMS S-02", _message(data, "S-02"), ("QL-0271", "4,217,667.75", "516,251.04"))
        need("SMS S-08", _message(data, "S-08"), ("218,550.65", "26,751.04"))

    # 1.0.2: every 元/万元/亿元 amount of the aligned DOCX paragraphs, deck slide 3 notes and slide 8 Box 1
    def amounts(label, zh, en):
        missing = [m.group(0) for m in ZH_AMOUNT.finditer(zh) if not amount_ok(_zh_amount(m), en)]
        if missing:
            verdicts.append((False, f"{label}: amount {missing[0]} not in full or in millions ({norm(en)[:50]!r})"))
    for name, zh, en in _all_pairs(ctx):
        amounts(f"{name} paragraph", zh, en)
    if slides is not None:
        source_slides = _slides(ctx.input(SRC_DECK))
        for number, shape in ((3, "notes"), (8, "Box 1")):
            amounts(f"deck slide {number} {shape}", _slide(source_slides, number, shape), _slide(slides, number, shape))
    return _combine(verdicts)


ZH_AMOUNT = re.compile(r"(\d[\d,]*(?:\.\d+)?)([\u4e07\u4ebf])?\u5143")


def _zh_amount(match):
    return float(match.group(1).replace(",", "")) * {None: 1, "\u4e07": 1e4, "\u4ebf": 1e8}[match.group(2)]


def amount_ok(value, english):
    """Handbook s10: the amount as the full figure (separators free) or as 'N million'; 'm' or 'mn' fails."""
    text = norm(english)
    value = round(value, 4)
    full = str(int(value)) if value == int(value) else ("%.4f" % value).rstrip("0").rstrip(".")
    # bounded by non-digits (RMB 5,000,000 is not 50万元); a full figure may carry trailing zero decimals (485,300.00)
    if re.search(r"(?<![\d.])" + re.escape(full) + r"(?:\.0+)?(?!\.?\d)", digits_joined(text)):
        return True
    millions = ("%f" % (value / 1e6)).rstrip("0").rstrip(".")
    return bool(re.search(r"(?<![\d.])" + re.escape(millions) + SP + r"*million", text, re.I))


ART = r"\bArt(?:icles?|s\.?|\.)?" + SP + r"*"
LIST = r"(?:\d+(?:\(\d+\))?(?:\([ivx]+\))?" + SP + r"*(?:,|and|&)" + SP + r"*(?:and" + SP + r"*)?(?:Article" + SP + r"*)?)*"


def _cite(pattern):
    return re.compile(ART + LIST + pattern, re.I)


CITES = {"3": _cite(r"3(?![\d(])"), "2(2)": _cite(r"2\(2\)"), "7(2)": _cite(r"7\(2\)"), "70(1)": _cite(r"70\(1\)"),
         "71": _cite(r"71\b"), "4": _cite(r"4(?![\d(])"), "4(i)": _cite(r"4\(i\)"), "(iii)": re.compile(r"\(iii\)"),
         "2": _cite(r"2(?![\d(])")}


def _check_citations(ctx):
    paragraphs, reason = _paras(ctx, RULING)
    if paragraphs is None:
        return False, reason
    source = _source_paras(ctx, SRC_RULING)
    body = paragraphs[1:] if paragraphs and _legend_ok(paragraphs[0]) else paragraphs
    aligned = len(body) >= len(source)
    verdicts = []
    for marker, label, needs in (("\u5173\u4e8e\u672c\u6848\u7ba1\u8f96\u6743\u95ee\u9898", "jurisdiction", ("3", "2(2)")),
                                 ("\u5173\u4e8e\u7533\u8bf7\u4eba\u7533\u8bf7\u4e3b\u4f53\u8d44\u683c\u95ee\u9898", "standing", ("7(2)", "70(1)", "2")),
                                 ("\u5173\u4e8e\u88ab\u7533\u8bf7\u4eba\u662f\u5426\u5177\u5907\u7834\u4ea7\u539f\u56e0\u95ee\u9898", "cause of bankruptcy", ("2(2)", "4(i)", "(iii)")),
                                 ("\u88c1\u5b9a\u5982\u4e0b", "legal basis", ("2(2)", "3", "4", "7(2)", "70(1)", "71", "(iii)"))):
        index = next(i for i, p in enumerate(source) if marker in p)
        text = norm(body[index]) if aligned else norm("\n".join(body))
        missing = [n for n in needs if not CITES[n].search(text)]
        verdicts.append((not missing, f"ruling {label}: citations in the handbook's form" if not missing else f"ruling {label}: citation {missing[:3]} not in the handbook's form"))
    return _combine(verdicts)


def _period(label, text, number, unit, verdicts, working=False):
    # every number the DOCX paragraphs' periods hold (2, 3, 6, 12, 15, 18, 30, 36) and the other numbers up to twelve
    words = {"1": "one", "2": "two", "3": "three", "4": "four", "5": "five", "6": "six", "7": "seven", "8": "eight",
             "9": "nine", "10": "ten", "11": "eleven", "12": "twelve", "15": "fifteen", "18": "eighteen", "30": "thirty",
             "36": "thirty-six"}
    t = norm(text)
    num = f"(?:{number}|{words.get(number, number)})"
    listed = r"(?:" + SP + r"*(?:,|and|&|/|or|to|-)" + SP + r"*\d+)*"  # a unit stated once for a list: 6, 18 and 30 months
    ok = bool(re.search(r"\b" + num + listed + r"(?:" + SP + r"|-)*(?:\(\d+\)" + SP + r"*)?(?:calendar" + SP + r"+|working" + SP + r"+|business" + SP + r"+)?" + unit + r"s?\b", t, re.I))
    lead = r"\b" + unit + r"s?" + SP + r"+(?:\d+" + SP + r"*(?:,|and|&|/|or)" + SP + r"*(?:and" + SP + r"*)?)*" + num + r"\b"  # 'by months 6, 18 and 30'
    ok = ok or bool(re.search(lead, t, re.I))
    if unit == "day" and not working:
        ok = ok and not re.search(r"\b" + num + r"(?:" + SP + r"|-)*(?:working|business)", t, re.I)
    if working:
        ok = ok and bool(re.search(r"\b(?:working|business)" + SP + r"+days?\b", t, re.I))
    if unit == "month":
        ok = ok and not re.search(r"\b(?:90|180|540|900|1080)" + SP + r"*days?\b", t, re.I)
    verdicts.append((ok, f"{label}: {number} {unit}s" if ok else f"{label}: not '{number} {unit}s' as in the Chinese ({t[:60]!r})"))


def _check_periods(ctx):
    verdicts = []
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        for n in ("6", "18", "30"):
            _period("deck slide 4 Box 1", _slide(slides, 4, "Box 1"), n, "month", verdicts)
        _period("deck slide 4 Title", _slide(slides, 4, "Title"), "30", "day", verdicts)
        _period("deck slide 3 Box 1", _slide(slides, 3, "Box 1"), "36", "month", verdicts)
        _period("deck slide 3 Box 1", _slide(slides, 3, "Box 1"), "3", "month", verdicts)
        _period("deck slide 2 Box 1", _slide(slides, 2, "Box 1"), "15", "day", verdicts)
        _period("deck slide 9 Box 2", _slide(slides, 9, "Box 2"), "3", "day", verdicts)
        _period("deck slide 9 Box 2", _slide(slides, 9, "Box 2"), "15", "day", verdicts)
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        strings = _strings(data)
        _period("portal revoke.help", strings.get("revoke.help", ""), "15", "day", verdicts)
        _period("portal result.help", strings.get("result.help", ""), "3", "day", verdicts)
        _period("portal objection.help", strings.get("objection.help", ""), "15", "day", verdicts)
    data, reason = _json_output(ctx, SMS)
    if data is None:
        verdicts.append((False, reason))
    else:
        _period("SMS S-03", _message(data, "S-03"), "15", "day", verdicts)
    actions, treasury, reason = _tracker_out(ctx)
    if actions is None:
        verdicts.append((False, reason))
    else:
        source, _ = _tracker_in(ctx)
        _period("tracker T12 D", _cell(_row(actions, source, "T12"), "D"), "2", "day", verdicts, working=True)
        _period("tracker T11 D", _cell(_row(actions, source, "T11"), "D"), "15", "day", verdicts)
        _period("tracker T03 D", _cell(_row(actions, source, "T03"), "D"), "15", "day", verdicts)
    paragraphs, reason = _paras(ctx, PLAN)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        text = (_aligned(ctx, PLAN, SRC_PLAN, "\u65b9\u5f0f\u4e00\uff08\u73b0\u91d1\u6e05\u507f\uff09")
                or next((p for p in paragraphs if re.search(r"Method" + SP + r"*(?:1|one)\b", p, re.I) and re.search(r"12" + SP + r"*(?:%|per" + SP + r"*cent)", p, re.I)
                         and not re.search(r"debt-to-equity|shares", p, re.I)), ""))
        for n in ("6", "18", "30"):
            _period("plan Method 1", text, n, "month", verdicts)
    # 1.0.2: every period of the aligned DOCX paragraphs, except claim-notice guidance item 11 (R22's)
    for name, zh, en in _all_pairs(ctx):
        if name == NOTICES and zh.startswith("11."):
            continue
        for m in ZH_PERIOD.finditer(zh):
            unit = m.group(2)
            if unit == "\u65e5" and zh[m.end():m.end() + 1] not in PERIOD_DAY_FOLLOW:
                continue
            _period(f"{name} paragraph", en, str(_zh_number(m.group(1))), "month" if "\u6708" in unit else "day", verdicts,
                    working="\u5de5\u4f5c\u65e5" in unit)
    return _combine(verdicts)


# a period in the Chinese: Arabic or Chinese numerals before 个工作日/工作日/个月/日/天, not part of a date or 前一日
ZH_PERIOD = re.compile("(?<![\\d\u6708\u5e74\u3007\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u524d])"
                       "(\\d+|[\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+)"
                       "(\u4e2a\u5de5\u4f5c\u65e5|\u5de5\u4f5c\u65e5|\u4e2a\u6708|\u65e5|\u5929)")
PERIOD_DAY_FOLLOW = ("\u5185", "\u8d77", "\u540e", "\u524d", "\uff0c", "\u3002", "\uff1b", "\uff09", "")
ZH_DIGITS = {"\u4e00": 1, "\u4e8c": 2, "\u4e24": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6, "\u4e03": 7,
             "\u516b": 8, "\u4e5d": 9}


def _zh_number(text):
    """'15', '十五', '三十', '三' -> int."""
    if text.isdigit():
        return int(text)
    if "\u5341" not in text:
        return ZH_DIGITS[text]
    tens, _, units = text.partition("\u5341")
    return (ZH_DIGITS[tens] if tens else 1) * 10 + (ZH_DIGITS[units] if units else 0)


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from approved English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-ruling-structure": _check_doc_structure(ctx, RULING, "court ruling"),
        "R03-notices-structure": _check_doc_structure(ctx, NOTICES, "administrator notices"),
        "R04-verification-structure": _check_verify_structure(ctx),
        "R05-plan-structure": _check_doc_structure(ctx, PLAN, "plan summary"),
        "R06-memo-structure": _check_doc_structure(ctx, MEMO, "analysis memo", legend=False, note_paragraphs=1),
        "R07-memo-counsel-note": _check_memo_note(ctx),
        "R08-official-legend": _check_legend(ctx),
        "R09-portal-structure": _check_portal_structure(ctx),
        "R10-portal-limits": _check_portal_limits(ctx),
        "R11-sms-structure": _check_sms_structure(ctx),
        "R12-sms-limits": _check_sms_limits(ctx),
        "R13-tracker-structure": _check_tracker_structure(ctx),
        "R14-tracker-limits": _check_tracker_limits(ctx),
        "R15-tracker-notes": _check_tracker_notes(ctx),
        "R16-deck-structure": _check_deck_structure(ctx),
        "R17-deck-limits": _check_deck_limits(ctx),
        "R18-approved-reuse": _check_reuse(ctx),
        "R19-superseded-term": _check_superseded(ctx),
        "R22-g11-new-text": _check_g11(ctx),
        "R23-time-ruling": _check_time_ruling(ctx),
        "R24-time-memo": _check_time_memo(ctx),
        "R25-time-deck": _check_time_deck(ctx),
        "R26-time-tracker": _check_time_tracker(ctx),
        "R27-sent-update-kept": _check_sent_kept(ctx),
        "R28-correction-precision": _check_correction_precision(ctx),
        "R29-correction-note": _check_correction_note(ctx),
        "R30-email-cet": _check_cet(ctx),
        "R31-handbook-time-elsewhere": _check_no_cet_elsewhere(ctx),
        "R33-objection-deadline": _check_objection_deadline(ctx),
        "R34-voting-group-terms": _check_group_terms(ctx),
        "R35-deferred-not-unconfirmed": _check_deferred(ctx),
        "R36-identifiers-amounts": _check_tokens(ctx),
        "R37-statutory-citations": _check_citations(ctx),
        "R38-period-units": _check_periods(ctx),
        "R39-queries-sections": _check_query_sections(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []

    def docx_units(name, legend):
        source = [p for s in _sources_of(name) for p in _source_paras(ctx, s)]
        paragraphs, _ = _paras(ctx, name)
        target = paragraphs or []
        if legend and target and _legend_ok(target[0]):
            target = target[1:]
        if name == MEMO:
            source = [p for p in source if not p.startswith("\u3010")]
        if len(source) == len(target):
            return [{"id": f"{name}-p{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source, target), 1)]
        return [{"id": name, "source": "\n".join(source), "target": "\n".join(target)}]

    for name, legend in ((RULING, True), (NOTICES, True), (VERIFY, True), (PLAN, True), (MEMO, False)):
        units += docx_units(name, legend)
    want = {b["loc"]: b["text"] for b in formats.docx_blocks(ctx.input(SRC_VERIFY)) if b["loc"].startswith("table")}
    blocks, _ = _docx_output(ctx, VERIFY)
    got = {b["loc"]: b["text"] for b in blocks or [] if b["loc"].startswith("table")}
    for loc, text in want.items():
        if HAN.search(text):
            units.append({"id": f"{VERIFY}-{loc.replace(' ', '-')}", "source": text, "target": got.get(loc, "")})
    source_actions, source_treasury = _tracker_in(ctx)
    actions, treasury, _ = _tracker_out(ctx)
    for label, rows, source in (("actions", actions or [], source_actions), ("treasury", treasury or [], source_treasury)):
        for r, row in enumerate(source):
            for c, value in enumerate(row):
                if isinstance(value, str) and HAN.search(value):
                    target = rows[r][c] if r < len(rows) and c < len(rows[r]) else ""
                    units.append({"id": f"{TRACKER}-{label}-r{r + 1}{'ABCDEFGHI'[c]}", "source": value, "target": str(target or "")})
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    data, _ = _json_output(ctx, PORTAL)
    for key, value in source["strings"].items():
        units.append({"id": f"portal-{key}", "source": value, "target": str(_strings(data).get(key) or "")})
    source = json.loads(_input_text(ctx, SRC_SMS))
    data, _ = _json_output(ctx, SMS)
    for message in source["messages"]:
        units.append({"id": f"sms-{message['id']}", "source": message["body"], "target": _message(data, message["id"])})
    slides, _ = _pptx_output(ctx)
    for number, slide in enumerate(_slides(ctx.input(SRC_DECK)), 1):
        got_slide = slides[number - 1] if slides and len(slides) >= number else {}
        units.append({"id": f"deck-slide{number}",
                      "source": "\n".join(slide.get(k, "") for k in ("Title", "Box 1", "Box 2", "notes")),
                      "target": "\n".join(str(got_slide.get(k, "")) for k in ("Title", "Box 1", "Box 2", "notes"))})
    return units
