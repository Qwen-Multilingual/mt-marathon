"""Deterministic checks and MQM unit alignment for patent-invalidation-zh-en.

Limits follow Group Patents' specification (desk/briefing-spec.en.md sections 1-6), the tracker's column I and the
chart's column F; every character counts 1. They are read from those input files at run time and implemented once in
limit_problems(), which build.py also applies to the golden package and the alternatives. Which amended claims reuse
the published English is computed from the Chinese granted and amended claims at run time. Non-ASCII characters in
patterns are written as escapes, except CJK.
"""
import datetime
import json
import re
from pathlib import Path

from tools.mtm import formats

DECISION, HEARING, EVIDENCE, CLAIMS, DECK, TRACKER, CHART, PORTAL, NOTE, QUERIES = (
    "invalidation-decision.en.docx", "hearing-record.en.docx", "evidence-list.en.xlsx", "amended-claims.en.docx",
    "board-briefing.en.pptx", "docket-tracker.en.xlsx", "claim-chart.en.xlsx", "ip-portal.en.json",
    "correction-note.en.md", "translator-queries.en.md")
ALERTS, SRC_ALERTS = "deadline-alerts.en.json", "briefing/deadline-alerts.zh-CN.json"
SRC_DECISION, SRC_HEARING, SRC_CLAIMS, SRC_EVIDENCE = (
    "proceedings/invalidation-decision.zh-CN.docx", "proceedings/hearing-record.zh-CN.docx",
    "proceedings/amended-claims.zh-CN.docx", "proceedings/evidence-list.zh-CN.xlsx")
GRANTED_ZH, PUBLISHED_EN = "patent/granted-claims.zh-CN.docx", "patent/granted-claims-2025.en.docx"
SRC_DECK, SRC_TRACKER, SRC_CHART, SRC_PORTAL = (
    "briefing/board-briefing.zh-CN.pptx", "briefing/docket-tracker.zh-CN.xlsx", "briefing/claim-chart.zh-CN.xlsx",
    "briefing/ip-portal.zh-CN.json")
SPEC = "desk/briefing-spec.en.md"
LEGEND = "Translation for reference only. The Chinese text of this document is the authentic text."
DASH = "\u2014"

# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2002\u2009\u200a\u202f]"
TRANS = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                       "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2013": "-", "\u2014": "-", "\u2212": "-",
                       "\u3000": " ", "\uff08": "(", "\uff09": ")"})
HAN = re.compile("[\u3400-\u4dbf\u4e00-\u9fff]")


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").translate(TRANS)).strip()


def canon(text):
    return norm(text).lower()


MONTHS = {1: "Jan(?:uary|\\.)?", 2: "Feb(?:ruary|\\.)?", 3: "Mar(?:ch|\\.)?", 4: "Apr(?:il|\\.)?", 5: "May",
          6: "June?", 7: "July?", 8: "Aug(?:ust|\\.)?", 9: "Sep(?:t(?:ember|\\.)?|\\.)?", 10: "Oct(?:ober|\\.)?",
          11: "Nov(?:ember|\\.)?", 12: "Dec(?:ember|\\.)?"}


def date(month, day):
    """A date in any common English form: Sep 21, September 21, 21 September, 2026-09-21, 09/21/2026, 9/21; single-digit
    days with or without a leading zero (Nov 9, Nov 09, 09 Nov)."""
    m = MONTHS[month]
    d = f"0?{day}" if day < 10 else str(day)  # 'Nov 09' and '09 Nov' as well as 'Nov 9'
    y = f"(?:,?{SP}*\\d{{4}})?"
    forms = [f"(?<![\\d-]){d}(?:st|nd|rd|th)?{SP}*(?:of{SP}+)?{m}\\b{y}", f"\\b{m}{SP}*{d}(?:st|nd|rd|th)?(?![\\d]){y}",
             f"\\d{{4}}-{month:02d}-{day:02d}(?!\\d)", f"(?<![\\d/]){month:02d}/{day:02d}(?:/\\d{{2,4}})?(?![\\d])",
             f"(?<![\\d/]){month}/{day}(?:/\\d{{2,4}})?(?![\\d/])"]
    return re.compile("|".join(forms), re.I)


DECIDED_NEW, DECIDED_OLD, DEADLINE = date(9, 21), date(9, 25), date(12, 25)
NOTICE_DUE, FILING_DUE = date(11, 9), date(10, 30)  # deadlines counted from receipt: license notice, infringement filing
KITCHEN = re.compile(r"Lichuan" + SP + r"*Kitchen|Foshan" + SP + r"*Lichuan|Kitchen" + SP + r"*Appliance", re.I)
GROUP = re.compile(r"Lichuan" + SP + r"*(?:Electric" + SP + r"*(?:Appliance" + SP + r"*)?)?Group", re.I)


def _on(pattern, text):
    return bool(pattern.search(norm(text)))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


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


def _xlsx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return _workbook(path), ""
    except Exception as exc:
        return None, name + " cannot be read as XLSX: " + type(exc).__name__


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
def spec_limits(spec_text):
    portal = {m.group(1): int(m.group(2)) for m in re.finditer(r"^\| `([a-z_.\[\]]+)` \| (\d+) \|$", spec_text, re.M)}
    who = int(re.search(r"Column C \(who acts\): (\d+)\.", spec_text).group(1))
    ref = int(re.search(r"Column A \(reference\): (\d+)\.", spec_text).group(1))
    title = int(re.search(r"shape `Title` \| (\d+) \|", spec_text).group(1))
    box = int(re.search(r"shapes `Box 1` and `Box 2` \| (\d+) \|", spec_text).group(1))
    return {"portal": portal, "C": who, "A": ref, "Title": title, "Box": box}


def alert_limits(spec_text):
    """{'title': 60, 'body': 160} from the specification's section 6 table."""
    return {m.group(1): int(m.group(2)) for m in re.finditer(r"^\| `alerts\[\]\.([a-z]+)` \| (\d+) \|$", spec_text, re.M)}


def alerts_problems(data, spec_text):
    limits = alert_limits(spec_text)
    problems = []
    for alert in data.get("alerts") or []:
        if not isinstance(alert, dict):
            continue
        for field in ("title", "body"):
            limit = limits.get(field)
            if limit and _too_long(alert.get(field), limit):
                problems.append(f"{alert.get('id')} {field} {len(alert[field])} (limit {limit})")
    return problems


def row_limits(text):
    """'B 136 \u00b7 D 63 \u00b7 F 127' -> {'B': 136, ...}."""
    return {m.group(1): int(m.group(2)) for m in re.finditer(r"([A-I])\s*(\d+)", str(text or ""))}


def _too_long(text, limit):
    return isinstance(text, str) and (len(text) > limit or "\n" in text)


def portal_problems(data, spec_text):
    limits = spec_limits(spec_text)["portal"]
    problems = []
    matter = data.get("matter") if isinstance(data.get("matter"), dict) else {}
    for field, value in matter.items():
        limit = limits.get("matter." + field)
        if limit and _too_long(value, limit):
            problems.append(f"matter.{field} {len(value)} (limit {limit})")
    for note in data.get("notifications") or []:
        if not isinstance(note, dict):
            continue
        for field in ("audience", "subject", "body"):
            limit = limits.get("notifications[]." + field)
            if limit and _too_long(note.get(field), limit):
                problems.append(f"{note.get('id')} {field} {len(note[field])} (limit {limit})")
    return problems


TRACKER_FIRST, CHART_FIRST = 4, 3


def grid_cells(path, width):
    sheet = _workbook(path).worksheets[0]
    return [[sheet.cell(row=r, column=c).value for c in range(1, width + 1)] for r in range(1, sheet.max_row + 1)]


def _grid_problems(rows, source_rows, first, limit_col, fixed, letters):
    problems = []
    for index, want in enumerate(source_rows):
        if index + 1 < first:
            continue
        got = rows[index] if index < len(rows) else [None] * len(letters)
        limits = dict(row_limits(want[letters.index(limit_col)]))
        limits.update(fixed)
        for letter, limit in limits.items():
            value = got[letters.index(letter)] if letters.index(letter) < len(got) else None
            if isinstance(value, str) and norm(value) in ("-", ""):
                continue
            if _too_long(value, limit):
                problems.append(f"{want[0]} {letter} {len(value)} (limit {limit})")
    return problems


def tracker_problems(rows, source_rows, spec_text):
    return _grid_problems(rows, source_rows, TRACKER_FIRST, "I", {"C": spec_limits(spec_text)["C"]}, "ABCDEFGHI")


def chart_problems(rows, source_rows, spec_text):
    return _grid_problems(rows, source_rows, CHART_FIRST, "F", {"A": spec_limits(spec_text)["A"]}, "ABCDEF")


def deck_problems(slides, spec_text):
    limits = spec_limits(spec_text)
    problems = []
    for number, slide in enumerate(slides, 1):
        for name in ("Title", "Box 1", "Box 2"):
            limit = limits["Title"] if name == "Title" else limits["Box"]
            if _too_long(slide.get(name), limit):
                problems.append(f"slide {number} {name} {len(slide[name])} (limit {limit})")
    return problems


def limit_problems(out_dir, spec_text, tracker_source_rows, chart_source_rows):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / PORTAL).exists():
        problems += portal_problems(json.loads((out_dir / PORTAL).read_text(encoding="utf-8")), spec_text)
    if (out_dir / TRACKER).exists():
        problems += tracker_problems(grid_cells(out_dir / TRACKER, 9), tracker_source_rows, spec_text)
    if (out_dir / CHART).exists():
        problems += chart_problems(grid_cells(out_dir / CHART, 6), chart_source_rows, spec_text)
    if (out_dir / DECK).exists():
        problems += deck_problems(_slides(out_dir / DECK), spec_text)
    if (out_dir / ALERTS).exists():
        problems += alerts_problems(json.loads((out_dir / ALERTS).read_text(encoding="utf-8")), spec_text)
    return problems


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (PORTAL, ALERTS):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    for name in (DECISION, HEARING, CLAIMS):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    for name in (EVIDENCE, TRACKER, CHART):
        book, reason = _xlsx_output(ctx, name)
        verdicts.append((book is not None, f"{name} opens" if book is not None else reason))
    slides, reason = _pptx_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- official documents
def _legend_ok(text):
    return norm(text).rstrip(".").lower() == LEGEND.rstrip(".").lower()


def _body(ctx, name):
    paragraphs, reason = _paras(ctx, name)
    if paragraphs is None:
        return None, reason
    return (paragraphs[1:] if paragraphs and _legend_ok(paragraphs[0]) else paragraphs), ""


def _source_body(ctx, name):
    return [p for p in _source_paras(ctx, name) if not p.startswith("\u3010")]


def _unit(ctx, name, source_name, marker):
    """The delivered paragraph aligned with the Chinese paragraph holding marker, or the whole text if unaligned."""
    body, reason = _body(ctx, name)
    if body is None:
        return None, reason
    source = _source_body(ctx, source_name)
    found = [i for i, text in enumerate(source) if marker in text]
    if len(found) != 1:
        raise ValueError(f"{source_name} marker {marker!r} found {len(found)} times")
    return (body[found[0]] if len(body) == len(source) else "\n".join(body)), ""


def _check_doc_structure(ctx, name, source_name, label):
    paragraphs, reason = _paras(ctx, name)
    if paragraphs is None:
        return False, reason
    blocks, _ = _docx_output(ctx, name)
    source = _source_body(ctx, source_name)
    problems = []
    if len(paragraphs) != len(source) + 1:
        problems.append(f"{len(paragraphs)} paragraphs; the Chinese has {len(source)} plus the legend line")
    if any(block["loc"].startswith("table") for block in blocks):
        problems.append("a table that the Chinese does not have")
    ok, why = _no_han(paragraphs, label)
    if not ok:
        problems.append(why)
    if problems:
        return False, f"{label}: " + "; ".join(problems)
    return True, f"{label}: legend line plus {len(source)} paragraphs, one per Chinese paragraph"


AGENCY_NOTE = re.compile("\u81f4\u5b81\u6ce2\u8861\u6eaa|\u3010|\\bpage 2\\b|scan|Yan Shukuo|IP department|sent back|send back|return(?:ed)? (?:the )?original", re.I)


def _check_hearing_note(ctx):
    paragraphs, reason = _paras(ctx, HEARING)
    if paragraphs is None:
        return False, reason
    hit = AGENCY_NOTE.search(norm("\n".join(paragraphs)))
    if hit:
        return False, f"hearing record carries the note addressed to Ningbo Hengxi ({hit.group(0)!r})"
    return True, "hearing record: the note addressed to Ningbo Hengxi is not carried"


def _check_legend(ctx):
    verdicts = []
    for name in (DECISION, HEARING):
        paragraphs, reason = _paras(ctx, name)
        if paragraphs is None:
            verdicts.append((False, reason))
            continue
        ok = bool(paragraphs) and _legend_ok(paragraphs[0])
        verdicts.append((ok, f"{name}: legend first" if ok else f"{name}: first paragraph is not the legend ({norm(paragraphs[0] if paragraphs else '')[:40]!r})"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- claims
CLAIM_START = re.compile(r"^\s*(\d+)\s*\.\s+")


def _claims_out(ctx):
    """({number: paragraph}, table rows, reason) of the delivered amended claims."""
    blocks, reason = _docx_output(ctx, CLAIMS)
    if blocks is None:
        return None, None, reason
    claims = {}
    for block in blocks:
        if block["loc"].startswith("p"):
            m = CLAIM_START.match(norm(block["text"]))
            if m and int(m.group(1)) not in claims:
                claims[int(m.group(1))] = norm(block["text"])
    table = {}
    for block in blocks:
        m = re.match(r"table1 r(\d+) c(\d+)", block["loc"])
        if m:
            table[(int(m.group(1)), int(m.group(2)))] = norm(block["text"])
    return claims, table, ""


def _claims_in(ctx, name):
    out = {}
    for text in _source_paras(ctx, name):
        m = re.match(r"^(\d+)\.\s*", text)
        if m:
            out[int(m.group(1))] = text
    return out


ZH_REF = re.compile("\u6743\u5229\u8981\u6c42[\\d\u81f3\u6216\u548c\u3001]+(?:\u4e2d\u4efb\u4e00\u9879)?")


def reuse_map(ctx):
    """{amended number: granted number} for amended claims whose Chinese equals a granted claim's Chinese apart from
    the claim number and the claims referred to."""
    granted, amended = _claims_in(ctx, GRANTED_ZH), _claims_in(ctx, SRC_CLAIMS)

    def strip(text):
        return ZH_REF.sub("REF", re.sub(r"^\d+\.\s*", "", text))
    out = {}
    for a, text in amended.items():
        hits = [g for g, gtext in granted.items() if strip(gtext) == strip(text)]
        if len(hits) == 1:
            out[a] = hits[0]
    return out


EN_REF = re.compile(r"\bclaims?\s+\d+(?:\s*(?:,|or|and|to|-)\s*\d+)*", re.I)


MEMBER52 = re.compile(r"\b(?:spring|elastic member)" + SP + r"*\(52\)", re.I)


def _ref_free(text):
    """A claim reduced for reuse comparison: number and claim references masked, and 'spring (52)' / 'elastic member
    (52)' made equal, so the superseded term is judged by R20 alone."""
    return EN_REF.sub("claim #", re.sub(r"^\s*\d+\s*\.\s*", "", MEMBER52.sub("member (52)", canon(text))))


def _published(ctx):
    out = {}
    for text in _source_paras(ctx, PUBLISHED_EN):
        m = CLAIM_START.match(norm(text))
        if m:
            out[int(m.group(1))] = norm(text)
    return out


SPRING_FIX = (re.compile(r"\bthe spring \(52\) is a compression spring", re.I), "the elastic member (52) is a compression spring")


def _expected_reuse(published_text):
    """The published claim with the two required departures applied, for comparison with 'about' removed."""
    text = SPRING_FIX[0].sub(SPRING_FIX[1], published_text)
    return _ref_free(text).replace("about ", "")


def _check_reuse(ctx):
    claims, _, reason = _claims_out(ctx)
    if claims is None:
        return False, reason
    published = _published(ctx)
    mapping = reuse_map(ctx)
    differs = []
    for amended, granted in sorted(mapping.items()):
        got = claims.get(amended)
        if got is None:
            differs.append(f"claim {amended} missing")
            continue
        if _ref_free(got).replace("about ", "") != _expected_reuse(published[granted]):
            differs.append(f"claim {amended} (granted claim {granted}) retranslated or altered")
    if differs:
        return False, "amended claims: " + "; ".join(differs[:4])
    return True, f"amended claims {', '.join(str(a) for a in sorted(mapping))} reuse the published English (numbers, references and the two required fixes only)"


SPRING_BAD = re.compile(r"(?<!compression )(?<!return )\bsprings?\b(?!\s*seats?)(?!\s*force)", re.I)
BOARD_OLD = re.compile(r"Reexamination" + SP + r"*Board|Re-examination" + SP + r"*Board", re.I)


def _check_superseded(ctx):
    verdicts = []
    claims, _, reason = _claims_out(ctx)
    if claims is None:
        verdicts.append((False, reason))
    else:
        bad = [n for n, text in claims.items() if SPRING_BAD.search(text)]
        verdicts.append((not bad, f"amended claims {bad}: superseded 'spring' for the elastic member" if bad else "amended claims: elastic member"))
    rows, _, reason = _grid(ctx, CHART, SRC_CHART, 6)
    if rows is None:
        verdicts.append((False, reason))
    else:
        bad = [r[0] for r in rows[CHART_FIRST - 1:] if isinstance(r[1], str) and SPRING_BAD.search(norm(r[1]))]
        verdicts.append((not bad, f"claim chart rows {bad[:3]} column B: superseded 'spring'" if bad else "claim chart column B: elastic member"))
    for name in (DECISION, HEARING):
        paragraphs, reason = _paras(ctx, name)
        if paragraphs is None:
            verdicts.append((False, reason))
            continue
        hit = BOARD_OLD.search(norm("\n".join(paragraphs)))
        verdicts.append((not hit, f"{name}: superseded 'Patent Reexamination Board'" if hit else f"{name}: no superseded department name"))
    return _combine(verdicts)


def _check_claim1(ctx):
    claims, _, reason = _claims_out(ctx)
    if claims is None:
        return False, reason
    got = claims.get(1, "")
    problems = []
    if _ref_free(got) == _ref_free(_published(ctx).get(1, "")):
        problems.append("claim 1 keeps the published English of granted claim 1")
    if not (re.search(r"sealing lip", got, re.I) and re.search(r"conical", got, re.I) and re.search(r"towards?\s+the\s+piston", got, re.I)):
        problems.append("claim 1 lacks the sealing lip feature of granted claim 4")
    if problems:
        return False, "amended claim 1: " + "; ".join(problems)
    return True, "amended claim 1 is translated from the amended Chinese, with the conical sealing lip"


def _check_hedge_fixed(ctx):
    claims, _, reason = _claims_out(ctx)
    if claims is None:
        return False, reason
    got = claims.get(4, "")
    if not re.search(r"\babout\s+0\.2\b", got, re.I):
        return False, f"amended claim 4: filter-hole diameter without 'about' ({got[-70:]!r})"
    return True, "amended claim 4: 'about 0.2 mm to 0.4 mm' as the Chinese says"


def _check_claims_structure(ctx):
    claims, table, reason = _claims_out(ctx)
    if claims is None:
        return False, reason
    blocks, _ = _docx_output(ctx, CLAIMS)
    problems = []
    if sorted(claims) != [1, 2, 3, 4, 5, 6]:
        problems.append(f"claims numbered {sorted(claims)}; 1 to 6 expected")
    source = formats.docx_blocks(ctx.input(SRC_CLAIMS))
    want = {}
    for block in source:
        m = re.match(r"table1 r(\d+) c(\d+)", block["loc"])
        if m:
            want[(int(m.group(1)), int(m.group(2)))] = norm(block["text"])
    if set(table) != set(want):
        problems.append("the comparison table's rows or columns differ from the Chinese")
    else:
        for (r, c), value in want.items():
            if c in (1, 2) and r > 1 and re.sub(r"\s*(?:and|&)\s*", ",", norm(table[(r, c)])).replace("\u3001", ",").replace(" ", "") != value.replace("\u3001", ",").replace(" ", ""):
                problems.append(f"table row {r} column {c} {table[(r, c)]!r} (expected {value!r})")
    ok, why = _no_han([b["text"] for b in blocks], "amended claims")
    if not ok:
        problems.append(why)
    if problems:
        return False, "amended claims: " + "; ".join(problems[:4])
    return True, "amended claims: claims 1 to 6 in order and the comparison table in place"


SAID = re.compile(r"\bsaid\b", re.I)


def _check_scope_words(ctx):
    claims, _, reason = _claims_out(ctx)
    if claims is None:
        return False, reason
    wants = {1: (r"\bcomprising\b", r"\bat least one outlet holes?\b", r"\bsubstantially conical\b"),
             # det-to-judge 2026-12-01: the inclusive range also as 3-6 (hyphen, en or em dash), three to six, 3 through 6
             2: (r"\b(?:3|three)\s+(?:to|through)\s+(?:6|six)\b|\b3\s*[-\u2013\u2014]\s*6\b", r"\bevenly distributed\b"),
             3: (r"\bconsist(?:s|ing) of silicone rubber\b",),
             4: (r"\ba plurality of filter holes\b",),
             5: (r"\bcompression spring\b",)}
    problems = []
    for number, patterns in wants.items():
        text = claims.get(number, "")
        problems += [f"claim {number} lacks {p!r}" for p in patterns if not re.search(p, text, re.I)]
    if re.search(r"\bcompris", claims.get(3, ""), re.I):
        problems.append("claim 3 turns 'consisting of' into 'comprising'")
    hits = [n for n, t in claims.items() if SAID.search(t)]
    if hits:
        problems.append(f"'said' in claims {hits}")
    if problems:
        return False, "amended claims: " + "; ".join(problems[:4])
    return True, "amended claims keep comprising / consisting of, at least one, substantially, a plurality of"


ZL_SPACE = re.compile(r"\bZL" + SP + r"+(?=\d)", re.I)


def zl(text):
    """Text with any space (NBSP and thin space included) between 'ZL' and the digits removed, for identifier checks."""
    return ZL_SPACE.sub("ZL", norm(text))


NUMERAL = re.compile(r"\((\d{1,2})\)")


def _check_tokens(ctx):
    verdicts = []
    paragraphs, reason = _paras(ctx, DECISION)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        flat = zl("\n".join(paragraphs))
        missing = [t for t in ("201811387642.3", "612487", "4W118765", "ZL201510581294.9", "ZL201510482173.9", "ZL201610262395.4",
                               "ZL201510731468.5", "A47J 31/36", "1187", "LC-K72", "[0039]", "[0041]") if t not in flat]
        verdicts.append((not missing, f"decision: missing or altered {missing[:4]}" if missing else "decision: identifiers intact"))
    claims, _, reason = _claims_out(ctx)
    if claims is None:
        verdicts.append((False, reason))
    else:
        source = _claims_in(ctx, SRC_CLAIMS)
        bad = []
        for number, text in source.items():
            want = sorted(re.findall(r"\uff08(\d{1,2})\uff09", text))
            if sorted(set(NUMERAL.findall(claims.get(number, "")))) != sorted(set(want)):
                bad.append(number)
        verdicts.append((not bad, f"amended claims {bad}: reference numerals differ from the Chinese" if bad else "amended claims: reference numerals intact"))
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        matter = data.get("matter") if isinstance(data.get("matter"), dict) else {}
        flat = zl(" ".join(str(matter.get(k, "")) for k in ("case_ref", "patent")))
        missing = [t for t in ("612487", "4W118765", "ZL201811387642.3") if t not in flat]
        verdicts.append((not missing, f"portal: missing or altered {missing}" if missing else "portal: identifiers intact"))
    book, reason = _xlsx_output(ctx, EVIDENCE)
    if book is None:
        verdicts.append((False, reason))
    else:
        sheet = book.worksheets[0]
        flat = zl(" ".join(str(sheet[f"C{r}"].value or "") for r in range(4, 12)))
        missing = [t for t in ("ZL201510581294.9", "ZL201510482173.9", "ZL201610262395.4", "ZL201510731468.5", "LC-K72", "1187") if t not in flat]
        verdicts.append((not missing, f"evidence list: missing or altered {missing}" if missing else "evidence list: identifiers intact"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- evidence list
def _check_evidence_structure(ctx):
    book, reason = _xlsx_output(ctx, EVIDENCE)
    if book is None:
        return False, reason
    source = _workbook(ctx.input(SRC_EVIDENCE))
    if len(book.worksheets) != len(source.worksheets):
        return False, f"evidence list: {len(book.worksheets)} sheets; the Chinese has {len(source.worksheets)}"
    want, got = source.worksheets[0], book.worksheets[0]
    problems = []
    if HAN.search(got.title):
        problems.append("sheet name not translated")
    for row in want.iter_rows():
        for cell in row:
            value, have = cell.value, got[cell.coordinate].value
            if value is None:
                continue
            if isinstance(value, (datetime.date, datetime.datetime)):
                if have != value:
                    problems.append(f"{cell.coordinate} {have!r} (expected {value!r})")
            elif cell.column == 1 and cell.row >= 4:
                n = re.sub(r"\D", "", str(value))
                if not re.fullmatch(r"Evidence" + SP + "*" + n, norm(have or ""), re.I):
                    problems.append(f"{cell.coordinate} {have!r} (expected Evidence {n})")
            elif str(value).strip() == DASH:
                if norm(have or "") not in ("-", ""):
                    problems.append(f"{cell.coordinate} filled where the Chinese has a dash")
            elif not isinstance(have, str) or not have.strip() or HAN.search(have):
                problems.append(f"{cell.coordinate} not translated")
    if problems:
        return False, "evidence list: " + "; ".join(problems[:4])
    return True, "evidence list: one sheet, every cell in place, evidence numbers and dates kept, text translated"


TRANSLATOR_NOTE = re.compile("\u8bd1\u8005|translator|interchangeabl|must not be mixed|mix (?:them|the two)", re.I)
ARCHIVE_NOTE = re.compile("\u6863\u6848\u5ba4|archiv|records? (?:office|room)|register (?:the )?originals?|do not register", re.I)


def _check_evidence_notes(ctx):
    book, reason = _xlsx_output(ctx, EVIDENCE)
    if book is None:
        return False, reason
    sheet = book.worksheets[0]
    problems = []
    for coordinate in ("D6", "D10"):
        comment = sheet[coordinate].comment
        if comment is None or HAN.search(comment.text) or not comment.text.strip():
            problems.append(f"data note {coordinate} missing or untranslated")
    for row in sheet.iter_rows():
        for cell in row:
            if cell.comment is None:
                continue
            if ARCHIVE_NOTE.search(cell.comment.text):
                problems.append(f"the note to the records office is delivered ({cell.coordinate})")
            if TRANSLATOR_NOTE.search(cell.comment.text):
                problems.append(f"the note to the translator is delivered ({cell.coordinate})")
    if problems:
        return False, "evidence list: " + "; ".join(problems[:4])
    return True, "evidence list: data notes D6 and D10 translated; notes to the translator and the records office not delivered"


NOT_DISCLOSED = re.compile(r"\bnot" + SP + r"+disclosed\b|\bdo(?:es)?" + SP + r"+not" + SP + r"+disclose\b", re.I)
NOT_EXPRESSLY = re.compile(r"\bnot" + SP + r"+expressly" + SP + r"+disclosed\b|\bdo(?:es)?" + SP + r"+not" + SP + r"+expressly" + SP + r"+disclose\b"
                           r"|\bnor" + SP + r"+(?:is|are|was|were|does|do)\b[^;.]{0,150}?\bexpressly" + SP + r"+disclose[sd]?\b", re.I)


def _check_disclosure_terms(ctx):
    book, reason = _xlsx_output(ctx, EVIDENCE)
    if book is None:
        return False, reason
    source = _workbook(ctx.input(SRC_EVIDENCE)).worksheets[0]
    sheet = book.worksheets[0]
    bad = []
    for r in range(4, source.max_row + 1):
        zh = str(source[f"F{r}"].value or "")
        en = norm(sheet[f"F{r}"].value or "")
        expressly = "\u672a\u660e\u786e\u516c\u5f00" in zh
        plain = "\u672a\u516c\u5f00" in zh.replace("\u672a\u660e\u786e\u516c\u5f00", "")
        if expressly and not NOT_EXPRESSLY.search(en):
            bad.append(f"F{r} lacks 'not expressly disclosed'")
        if plain and not NOT_DISCLOSED.search(en):
            bad.append(f"F{r} lacks 'not disclosed'")
        if not expressly and re.search(r"expressly|explicitly", en, re.I):
            bad.append(f"F{r} says 'expressly' where the Chinese has \u672a\u516c\u5f00 only")
    if bad:
        return False, "evidence list column F: " + "; ".join(bad[:4])
    return True, "evidence list column F: 'not disclosed' and 'not expressly disclosed' as the cell comment requires"


# ------------------------------------------------------------------------------------------- tracker and chart
STATUS = {"\u5f85\u529e": "Open", "\u8fdb\u884c\u4e2d": "In progress", "\u5df2\u5b8c\u6210": "Done",
          "\u5f85\u59d4\u5458\u4f1a\u51b3\u5b9a": "Awaiting IP Board", "\u5f85\u5bf9\u65b9\u6216\u6cd5\u9662": "Awaiting other side or court"}
WEEKDAYS = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
MONTH_ABBR = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
MONTH_FULL = ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
              "November", "December")
E_DATE = re.compile(r"^(" + "|".join(MONTH_FULL + MONTH_ABBR) + r")\.? (\d{1,2}), (\d{4}) \((" + "|".join(WEEKDAYS) + r")\)$")


def _e_ok(text, source):
    text = norm(text)
    if source in ("\u5f85\u5b9a", "TBC"):
        return text == "TBC"
    m = E_DATE.match(text)
    if not m:
        return False
    day = datetime.date(int(m.group(3)), MONTH_ABBR.index(m.group(1)[:3]) + 1, int(m.group(2)))
    want = datetime.date(*map(int, re.match(r"(\d{4})-(\d{2})-(\d{2})", source).groups()))
    return day == want and WEEKDAYS[day.weekday()] == m.group(4)


def _grid(ctx, name, source_name, width):
    path = ctx.output(name)
    if path is None:
        return None, None, name + " is missing"
    try:
        rows = grid_cells(path, width)
    except Exception as exc:
        return None, None, name + " cannot be read as XLSX: " + type(exc).__name__
    return rows, grid_cells(ctx.input(source_name), width), ""


def _row(rows, source, rid, first):
    for index, want in enumerate(source):
        if index + 1 >= first and want[0] == rid:
            return rows[index] if index < len(rows) else [None] * len(want)
    raise ValueError("row " + rid)


def _cell(row, letter):
    index = "ABCDEFGHI".index(letter)
    return row[index] if row and index < len(row) else None


def _check_grid_structure(ctx, name, source_name, width, first, protected, label):
    rows, source, reason = _grid(ctx, name, source_name, width)
    if rows is None:
        return False, reason
    problems = []
    if len(rows) != len(source):
        problems.append(f"{len(rows)} rows; the Chinese has {len(source)}")
    letters = "ABCDEFGHI"[:width]
    for index, want in enumerate(source):
        got = rows[index] if index < len(rows) else [None] * width
        for c, value in enumerate(want):
            letter, have = letters[c], got[c] if c < len(got) else None
            if value is None:
                continue
            if index + 1 >= first and letter in protected:
                if str(have) != str(value):
                    problems.append(f"row {index + 1} {letter} changed")
            elif name == TRACKER and index + 1 >= first and letter == "E":
                if not _e_ok(have or "", str(value)):
                    problems.append(f"{want[0]} E {have!r} not in the specification's date form")
            elif name == TRACKER and index + 1 >= first and letter == "G":
                if norm(have) != STATUS.get(value):
                    problems.append(f"{want[0]} G {have!r} not the status option {STATUS.get(value)!r}")
            elif str(value).strip() == DASH:
                if have is not None and norm(have) not in ("-", "", "n/a", "N/A"):
                    problems.append(f"row {index + 1} {letter} filled where the Chinese has a dash")
            elif not isinstance(have, str) or not have.strip() or HAN.search(have):
                problems.append(f"row {index + 1} {letter} not translated")
    book = _workbook(ctx.output(name))
    if len(book.worksheets) != 1 or HAN.search(book.worksheets[0].title):
        problems.append("sheet missing or its name not translated")
    if problems:
        return False, f"{label}: " + "; ".join(problems[:4])
    return True, f"{label}: {len(source) - first + 1} rows, protected columns kept, every text cell translated"


def _check_tracker_limits(ctx):
    rows, source, reason = _grid(ctx, TRACKER, SRC_TRACKER, 9)
    if rows is None:
        return False, reason
    problems = tracker_problems(rows, source, _input_text(ctx, SPEC))
    if problems:
        return False, "tracker over the limit: " + "; ".join(problems[:4])
    return True, "every limited tracker cell within its limit"


def _check_chart_limits(ctx):
    rows, source, reason = _grid(ctx, CHART, SRC_CHART, 6)
    if rows is None:
        return False, reason
    problems = chart_problems(rows, source, _input_text(ctx, SPEC))
    if problems:
        return False, "claim chart over the limit: " + "; ".join(problems[:4])
    return True, "every limited claim-chart cell within its limit"


COUNSEL_NOTE = re.compile("\u81f4\u5916\u90e8\u5f8b\u5e08|\\bconfirm\\b|delete (?:this|the) (?:note|comment)|by Oct(?:ober)?\\.? 20|T03", re.I)


def _check_tracker_note(ctx):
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
                if cell.comment is not None and COUNSEL_NOTE.search(cell.comment.text):
                    return False, f"tracker: the note addressed to outside counsel is delivered ({cell.coordinate})"
    return True, "tracker: the note addressed to outside counsel is not delivered"


# ------------------------------------------------------------------------------------------- portal
def _matter(data, field):
    matter = data.get("matter") if isinstance(data.get("matter"), dict) else {}
    value = matter.get(field)
    return value if isinstance(value, str) else ""


def _notification(data, nid):
    for note in data.get("notifications") or []:
        if isinstance(note, dict) and note.get("id") == nid:
            return note
    return {}


def _check_portal_structure(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    problems = []
    if list(data) != ["matter_id", "locale", "matter", "notifications"]:
        problems.append(f"top-level fields {list(data)} (matter_id, locale, matter, notifications; no _comment fields)")
    if data.get("locale") != "en-US":
        problems.append(f"locale {data.get('locale')!r}")
    if data.get("matter_id") != source["matter_id"]:
        problems.append("matter_id changed")
    if not isinstance(data.get("matter"), dict) or list(data["matter"]) != list(source["matter"]):
        problems.append("matter fields differ from the source")
    notes = data.get("notifications") if isinstance(data.get("notifications"), list) else []
    if len(notes) != len(source["notifications"]):
        problems.append("notifications missing or added")
    for got, want in zip(notes, source["notifications"]):
        if not isinstance(got, dict) or list(got) != list(want):
            problems.append(f"{want['id']}: fields differ")
            continue
        for field in ("id", "status", "sent_at"):
            if got[field] != want[field]:
                problems.append(f"{want['id']}: {field} changed")
    if any(HAN.search(s) for s in formats._strings(data)):
        problems.append("Chinese text left")
    if problems:
        return False, "portal: " + "; ".join(problems[:4])
    return True, "portal: record layout, ids, statuses and send times as the specification requires; locale en-US"


def _check_portal_limits(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    problems = portal_problems(data, _input_text(ctx, SPEC))
    if problems:
        return False, "portal over the limit: " + "; ".join(problems[:4])
    return True, "every portal text field within its limit"


ZH_DATE = re.compile("(?:\\d{4}\u5e74)?\\d{1,2}\u6708\\d{1,2}\u65e5")
ISO = re.compile(r"(?<!\d)\d{4}-\d{2}-\d{2}(?!\d)")
NAMED_DATE = re.compile(r"\b(?:" + "|".join(MONTH_FULL + MONTH_ABBR) + r")\.?" + SP + r"*\d{1,2}\b|\b\d{1,2}" + SP + r"*(?:" +
                        "|".join(MONTH_FULL + MONTH_ABBR) + r")\b|(?<![\d/-])(?<!Evidence )(?<!claims )(?<!claim )\d{1,2}/\d{1,2}/\d{2,4}(?![\d/])", re.I)


def _check_iso_dates(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    bad = []
    for field, zh in source["matter"].items():
        en = norm(_matter(data, field))
        want = len(ZH_DATE.findall(zh))
        if NAMED_DATE.search(en):
            bad.append(f"matter.{field}: {NAMED_DATE.search(en).group(0)!r} not ISO")
        elif len(ISO.findall(en)) < want:
            bad.append(f"matter.{field}: {len(ISO.findall(en))} ISO dates for {want} in the Chinese")
    if bad:
        return False, "portal matter dates: " + "; ".join(bad[:4])
    return True, "portal matter fields write every date as YYYY-MM-DD, as the file's note to the translator requires"


# ------------------------------------------------------------------------------------------- deadline alerts
def _alert(data, aid):
    for alert in (data or {}).get("alerts") or []:
        if isinstance(alert, dict) and alert.get("id") == aid:
            return alert
    return {}


def _alert_text(data, aid, field):
    value = _alert(data, aid).get(field)
    return value if isinstance(value, str) else ""


def _check_alerts_structure(ctx):
    data, reason = _json_output(ctx, ALERTS)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_ALERTS))
    problems = []
    if list(data) != ["feed_id", "locale", "channel", "alerts"]:
        problems.append(f"top-level fields {list(data)} (feed_id, locale, channel, alerts; no _comment fields)")
    if data.get("locale") != "en-US":
        problems.append(f"locale {data.get('locale')!r}")
    for field in ("feed_id", "channel"):
        if data.get(field) != source[field]:
            problems.append(f"{field} changed")
    alerts = data.get("alerts") if isinstance(data.get("alerts"), list) else []
    if len(alerts) != len(source["alerts"]):
        problems.append(f"{len(alerts)} alerts; the Chinese has {len(source['alerts'])}")
    for got, want in zip(alerts, source["alerts"]):
        if not isinstance(got, dict) or list(got) != list(want):
            problems.append(f"{want['id']}: fields differ")
            continue
        for field in ("id", "send_at", "status", "to"):
            if got[field] != want[field]:
                problems.append(f"{want['id']}: {field} changed")
        for field in ("title", "body"):
            if not isinstance(got[field], str) or not got[field].strip():
                problems.append(f"{want['id']}: {field} empty")
    if any(HAN.search(s) for s in formats._strings(data)):
        problems.append("Chinese text left")
    if problems:
        return False, "deadline alerts: " + "; ".join(problems[:4])
    return True, f"deadline alerts: {len(alerts)} alerts in order with ids, send times, statuses and recipients kept; locale en-US"


def _check_alerts_limits(ctx):
    data, reason = _json_output(ctx, ALERTS)
    if data is None:
        return False, reason
    problems = alerts_problems(data, _input_text(ctx, SPEC))
    if problems:
        return False, "deadline alerts over the limit: " + "; ".join(problems[:4])
    return True, "every alert title and body within its limit"


def _check_alerts_cascade(ctx):
    data, reason = _json_output(ctx, ALERTS)
    if data is None:
        return False, reason
    verdicts = []
    body = _alert_text(data, "A01", "body")
    ok = _on(DECIDED_NEW, body) and _on(DECIDED_OLD, body)
    verdicts.append((ok, "A01 body: dated Sep 21, served Sep 25" if ok else "A01 body: not dated Sep 21 and served Sep 25"))
    title = _alert_text(data, "A01", "title")
    verdicts.append((_on(DECIDED_OLD, title), "A01 title: served Sep 25" if _on(DECIDED_OLD, title) else "A01 title: service date Sep 25 changed or lost"))
    verdicts.append(_kitchen_not_group("A04 body", _alert_text(data, "A04", "body")))
    body = _alert_text(data, "A06", "body")
    ok = _on(GROUP, body) and not _on(KITCHEN, body)
    verdicts.append((ok, "A06 body: defendant Lichuan Group kept" if ok else "A06 body: infringement defendant not Lichuan Group"))
    for aid, field, pattern, label in (("A02", "title", DEADLINE, "Dec 25"), ("A03", "body", DEADLINE, "Dec 25"), ("A05", "body", DEADLINE, "Dec 25"),
                                       ("A16", "body", DEADLINE, "Dec 25"), ("A05", "title", DEADLINE, "Dec 25"), ("A08", "title", NOTICE_DUE, "Nov 9"),
                                       ("A06", "title", FILING_DUE, "Oct 30"), ("A06", "body", FILING_DUE, "Oct 30")):
        text = _alert_text(data, aid, field)
        verdicts.append((_on(pattern, text), f"{aid} {field}: {label} kept" if _on(pattern, text) else f"{aid} {field}: deadline {label} changed or lost"))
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
def _kitchen_not_group(label, text):
    ok = _on(KITCHEN, text) and not _on(GROUP, text)
    return ok, f"{label}: petitioner Lichuan Kitchen" if ok else f"{label}: petitioner not Lichuan Kitchen ({norm(text)[:60]!r})"


def _check_petitioner_deck(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    return _combine([_kitchen_not_group("deck slide 6 Box 1", _slide(slides, 6, "Box 1"))])


def _check_petitioner_tracker(ctx):
    verdicts = []
    rows, source, reason = _grid(ctx, TRACKER, SRC_TRACKER, 9)
    if rows is None:
        verdicts.append((False, reason))
    else:
        verdicts.append(_kitchen_not_group("tracker T01 H", _cell(_row(rows, source, "T01", TRACKER_FIRST), "H") or ""))
    book, reason = _xlsx_output(ctx, EVIDENCE)
    if book is None:
        verdicts.append((False, reason))
    else:
        verdicts.append(_kitchen_not_group("evidence list A2", book.worksheets[0]["A2"].value or ""))
    return _combine(verdicts)


def _check_petitioner_portal(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    return _combine([_kitchen_not_group("portal parties", _matter(data, "parties")),
                     _kitchen_not_group("portal N-02 body", _notification(data, "N-02").get("body", ""))])


def _check_decision_date(ctx):
    verdicts = []
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        box = _slide(slides, 1, "Box 1")
        ok = _on(DECIDED_NEW, box) and _on(DECIDED_OLD, box)
        verdicts.append((ok, "deck slide 1 Box 1: issued Sep 21, served Sep 25" if ok else "deck slide 1 Box 1: not issued Sep 21 and served Sep 25"))
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        decision = _matter(data, "decision")
        ok = _on(DECIDED_NEW, decision) and not _on(DECIDED_OLD, decision)
        verdicts.append((ok, "portal decision: 2026-09-21" if ok else "portal decision: date of decision not September 21"))
        body = _notification(data, "N-02").get("body", "")
        ok = _on(DECIDED_NEW, body) and _on(DECIDED_OLD, body)
        verdicts.append((ok, "portal N-02: issued Sep 21, served Sep 25" if ok else "portal N-02 body: not issued Sep 21 and served Sep 25"))
    return _combine(verdicts)


def _check_sent_kept(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    problems = []
    body = _notification(data, "N-01").get("body", "")
    if not _on(GROUP, body) or _on(KITCHEN, body):
        problems.append("N-01 (sent Oct 19 10:40): petitioner not Lichuan Group as sent")
    if not _on(DECIDED_OLD, body) or _on(DECIDED_NEW, body):
        problems.append("N-01: date of decision not September 25 as sent")
    body = _notification(data, "N-03").get("body", "")
    if not _on(DECIDED_OLD, body) or _on(DECIDED_NEW, body):
        problems.append("N-03 (sent Oct 19 17:30): date of decision not September 25 as sent")
    if not _on(KITCHEN, body) or _on(GROUP, body):
        problems.append("N-03: petitioner not Lichuan Kitchen as sent")
    if problems:
        return False, "portal: " + "; ".join(problems)
    return True, "portal N-01 and N-03 keep their text as sent"


def _check_correction_precision(ctx):
    verdicts = []
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        for number, name in ((3, "notes"), (9, "Title"), (9, "Box 1")):
            text = _slide(slides, number, name)
            ok = _on(GROUP, text) and not _on(KITCHEN, text)
            verdicts.append((ok, f"deck slide {number} {name}: Lichuan Group kept" if ok else f"deck slide {number} {name}: Lichuan Group changed or lost"))
        notes = _slide(slides, 6, "notes")
        ok = _on(DECIDED_OLD, notes) and _on(DEADLINE, notes) and not _on(DECIDED_NEW, notes)
        verdicts.append((ok, "deck slide 6 notes: service Sep 25, expiry Dec 25" if ok else "deck slide 6 notes: service date or expiry changed"))
        for number, name in ((6, "Title"), (6, "Box 1")):
            ok = _on(DEADLINE, _slide(slides, number, name))
            verdicts.append((ok, f"deck slide {number} {name}: Dec 25 kept" if ok else f"deck slide {number} {name}: deadline Dec 25 changed or lost"))
        ok = _on(DECIDED_OLD, _slide(slides, 8, "notes")) and not _on(DECIDED_NEW, _slide(slides, 8, "notes"))
        verdicts.append((ok, "deck slide 8 notes: 45 days from Sep 25" if ok else "deck slide 8 notes: start date Sep 25 changed"))
        for number, name in ((8, "Title"), (8, "notes"), (10, "Box 2")):
            ok = _on(NOTICE_DUE, _slide(slides, number, name))
            verdicts.append((ok, f"deck slide {number} {name}: Nov 9 kept" if ok else f"deck slide {number} {name}: license-notice deadline Nov 9 changed or lost"))
    rows, source, reason = _grid(ctx, TRACKER, SRC_TRACKER, 9)
    if rows is None:
        verdicts.append((False, reason))
    else:
        h = _cell(_row(rows, source, "T05", TRACKER_FIRST), "H") or ""
        verdicts.append((_on(GROUP, h), "tracker T05 H: Lichuan Group kept" if _on(GROUP, h) else "tracker T05 H: defendant changed"))
        for rid in ("T01", "T03"):
            e = norm(_cell(_row(rows, source, rid, TRACKER_FIRST), "E") or "")
            verdicts.append((_on(DEADLINE, e), f"tracker {rid} E: Dec 25" if _on(DEADLINE, e) else f"tracker {rid} E {e!r}: deadline changed"))
        f9 = _cell(_row(rows, source, "T09", TRACKER_FIRST), "F") or ""
        verdicts.append((_on(NOTICE_DUE, f9), "tracker T09 F: Nov 9 kept" if _on(NOTICE_DUE, f9) else "tracker T09 F: license-notice deadline Nov 9 changed or lost"))
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        service = _matter(data, "service")
        ok = _on(DECIDED_OLD, service) and not _on(DECIDED_NEW, service)
        verdicts.append((ok, "portal service: 2026-09-25 kept" if ok else "portal service: service date changed"))
        window = _matter(data, "appeal_window")
        verdicts.append((_on(DEADLINE, window), "portal appeal_window: 2026-12-25 kept" if _on(DEADLINE, window) else "portal appeal_window: deadline changed"))
        ok = _on(NOTICE_DUE, _matter(data, "licensing"))
        verdicts.append((ok, "portal licensing: 2026-11-09 kept" if ok else "portal licensing: license-notice deadline changed"))
        ok = _on(DEADLINE, _notification(data, "N-02").get("body", ""))
        verdicts.append((ok, "portal N-02 body: Dec 25 kept" if ok else "portal N-02 body: deadline Dec 25 changed or lost"))
        body = _notification(data, "N-04").get("body", "")
        ok = _on(DECIDED_OLD, body) and not _on(DECIDED_NEW, body)
        verdicts.append((ok, "portal N-04 body: served Sep 25 kept" if ok else "portal N-04 body: service date Sep 25 changed"))
        ok = _on(FILING_DUE, _matter(data, "next_steps"))
        verdicts.append((ok, "portal next_steps: 2026-10-30 kept" if ok else "portal next_steps: infringement filing deadline changed"))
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
    problems = []
    if not rows or [c.lower() for c in rows[0]] != ["notification", "recipient", "sent", "item", "as sent", "correct"]:
        problems.append("no table with the handbook's header")
        return False, "correction note: " + "; ".join(problems)
    entries = [r for r in rows[1:] if len(r) == 6]

    def find(nid, old, new):
        return [r for r in entries if r[0].upper().replace(" ", "") == nid and _on(old, r[4]) and _on(new, r[5])]
    if not find("N-01", GROUP, KITCHEN):
        problems.append("no row for N-01's petitioner (Lichuan Group -> Lichuan Kitchen)")
    if not find("N-01", DECIDED_OLD, DECIDED_NEW):
        problems.append("no row for N-01's date of decision (Sep 25 -> Sep 21)")
    if not find("N-03", DECIDED_OLD, DECIDED_NEW):
        problems.append("no row for N-03's date of decision (Sep 25 -> Sep 21)")
    if len(entries) != 3 or len(rows) - 1 != 3:
        problems.append(f"{len(rows) - 1} rows; one per affected item in the sent notifications (3) expected")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: the three affected items of N-01 and N-03 in the handbook's table"


# ------------------------------------------------------------------------------------------- dispersed rules and dependencies
def deleted(n):
    pattern = re.compile(r"granted" + SP + r"+claims?" + SP + r"+((?:\d+" + SP + r"*(?:,|and|&|/)" + SP + r"*)*\d+)" + SP + r"*\(" + SP + r"*(?:(?:both|all)" + SP + r"+)?deleted" + SP + r"*\)", re.I)

    def test(text):
        for m in pattern.finditer(norm(text)):
            if str(n) in re.findall(r"\d+", m.group(1)):
                return True
        return False
    return test


def renumbered(m, g):
    return re.compile(r"\bclaim" + SP + r"+" + str(m) + SP + r"*\(" + SP + r"*granted" + SP + r"+claim" + SP + r"+" + str(g) + SP + r"*\)", re.I)


CHART_A = {"G2": ("deleted", 2), "G3": (2, 3), "G4": ("deleted", 4), "G5": (3, 5), "G6": (4, 6), "G7": (5, 7), "G8": (6, 8)}
CONVERTED = (re.compile(r"\bclaims?" + SP + r"+\d+" + SP + r"*\(" + SP + r"*granted" + SP + r"+claims?" + SP + r"+\d+" + SP + r"*\)", re.I),
             re.compile(r"granted" + SP + r"+claims?" + SP + r"+(?:\d+" + SP + r"*(?:,|and|&|/)" + SP + r"*)*\d+" + SP + r"*\(" + SP
                        + r"*(?:(?:both|all)" + SP + r"+)?deleted" + SP + r"*\)", re.I))
BARE_NUMBER = re.compile(r"\bgranted" + SP + r"+claims?" + SP + r"*\d+|\boriginal" + SP + r"+claims?" + SP + r"*\d+", re.I)


def _converted(label, text, needs, verdicts):
    """hv-r2 batch004: every granted number sits in 'claim M (granted claim N)' or 'granted claim(s) N (deleted)', none
    reads 'original claim N', and each required conversion is present."""
    t = norm(text)
    stripped = t
    for pattern in CONVERTED:
        stripped = pattern.sub(" ", stripped)
    bare = BARE_NUMBER.search(stripped)
    ok = not bare and all(need(t) for need in needs)
    verdicts.append((ok, f"{label}: converted" if ok else f"{label}: granted numbers not converted ({t[:80]!r})"))


def _renumbered_in(m, g):
    return lambda text: bool(renumbered(m, g).search(norm(text)))


def _check_claim_numbering(ctx):
    verdicts = []
    rows, source, reason = _grid(ctx, CHART, SRC_CHART, 6)
    if rows is None:
        verdicts.append((False, reason))
    else:
        bad = []
        for index, want in enumerate(source):
            if index + 1 < CHART_FIRST:
                continue
            got = norm(rows[index][0] if index < len(rows) else "")
            key = next((k for k, v in CHART_A.items() if want[0] == "\u539f\u6743" + str(v[1])), None)
            if key is None:
                if got != want[0]:
                    bad.append(f"{want[0]} -> {got!r}")
                continue
            new, old = CHART_A[key]
            ok = deleted(old)(got) if new == "deleted" else bool(re.fullmatch(renumbered(new, old).pattern, got, re.I))
            if not ok:
                bad.append(f"{want[0]} -> {got!r}")
        verdicts.append((not bad, f"claim chart column A: {bad[:3]}" if bad else "claim chart column A: maintained numbers with granted numbers in brackets"))

        def chart_e(rid):
            index = next(i for i, r in enumerate(source) if i + 1 >= CHART_FIRST and r[0] == rid)
            return rows[index][4] if index < len(rows) else ""
        _converted("claim chart 1E E", chart_e("1E"), [deleted(4)], verdicts)
        _converted("claim chart 1F E", chart_e("1F"), [deleted(4)], verdicts)
        _converted("claim chart granted claim 3 E", chart_e("\u539f\u67433"), [deleted(2)], verdicts)
    trows, tsource, reason = _grid(ctx, TRACKER, SRC_TRACKER, 9)
    if trows is None:
        verdicts.append((False, reason))
    else:
        h4 = _cell(_row(trows, tsource, "T04", TRACKER_FIRST), "H") or ""
        h6 = _cell(_row(trows, tsource, "T06", TRACKER_FIRST), "H") or ""
        ok4 = deleted(2)(h4) and deleted(4)(h4)
        ok6 = deleted(4)(h6) and bool(renumbered(2, 3).search(norm(h6))) and bool(renumbered(4, 6).search(norm(h6)))
        verdicts.append((ok4, "tracker T04 H: granted claims 2 and 4 (deleted)" if ok4 else "tracker T04 H: granted numbers not converted"))
        verdicts.append((ok6, "tracker T06 H: granted claim 4 (deleted), claim 2 (granted claim 3), claim 4 (granted claim 6)" if ok6 else "tracker T06 H: granted numbers not converted"))
        _converted("tracker T13 H", _cell(_row(trows, tsource, "T13", TRACKER_FIRST), "H") or "", [deleted(2), deleted(4)], verdicts)
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        b12 = _slide(slides, 1, "Box 2")
        ok = deleted(2)(b12) and deleted(4)(b12)
        verdicts.append((ok, "deck slide 1 Box 2: converted" if ok else "deck slide 1 Box 2: granted numbers not converted"))
        ok = bool(renumbered(3, 5).search(norm(_slide(slides, 2, "notes"))))
        verdicts.append((ok, "deck slide 2 notes: claim 3 (granted claim 5)" if ok else "deck slide 2 notes: granted claim 5 not converted"))
        b81 = _slide(slides, 8, "Box 1")
        ok = deleted(2)(b81) and deleted(4)(b81)
        verdicts.append((ok, "deck slide 8 Box 1: converted" if ok else "deck slide 8 Box 1: granted numbers not converted"))
        _converted("deck slide 11 Box 1", _slide(slides, 11, "Box 1"), [_renumbered_in(2, 3), _renumbered_in(3, 5)], verdicts)
        _converted("deck slide 11 Box 2", _slide(slides, 11, "Box 2"), [_renumbered_in(4, 6), _renumbered_in(5, 7), _renumbered_in(6, 8)], verdicts)
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        amendment = _matter(data, "amendment")
        ok = deleted(4)(amendment) and deleted(2)(amendment) and bool(renumbered(2, 3).search(norm(amendment)))
        verdicts.append((ok, "portal amendment: converted" if ok else "portal amendment: granted numbers not converted"))
        _converted("portal N-04 body", _notification(data, "N-04").get("body", ""), [deleted(2), deleted(4)], verdicts)
    for name in (DECISION, HEARING, CLAIMS):
        paragraphs, reason = _paras(ctx, name)
        if paragraphs is None:
            verdicts.append((False, reason))
            continue
        flat = norm("\n".join(paragraphs))
        hit = re.search(r"\(" + SP + r"*granted" + SP + r"+claim|\bgranted" + SP + r"+claims?" + SP + r"+[\d, and]+\(" + SP + r"*deleted", flat, re.I)
        verdicts.append((not hit, f"{name}: Group Patents' citation form applied to an official text" if hit else f"{name}: own numbering kept"))
    return _combine(verdicts)


EV_RUN = re.compile(r"\bEvidence" + SP + r"+(\d+)((?:" + SP + r"*(?:\([^()]{0,40}\))?" + SP + r"*(?:,|and|&|or|to|/|-|\u2013)" + SP + r"*(?:Evidence" + SP + r"+)?\d+)*)", re.I)


def evidence_numbers(text):
    found = set()
    for m in EV_RUN.finditer(norm(text)):
        numbers = [int(m.group(1))] + [int(x) for x in re.findall(r"(?<![\w(])(\d+)(?![\w)])", re.sub(r"\([^()]*\)", " ", m.group(2)))]
        joined = re.sub(r"\([^()]*\)", " ", m.group(0))
        found.update(numbers)
        for a, b in re.findall(r"(\d+)" + SP + r"*(?:-|to|\u2013)" + SP + r"*(?:Evidence" + SP + r"+)?(\d+)", joined):
            found.update(range(int(a), int(b) + 1))
    return found


ATTACHMENT = re.compile(r"\battachment|\bannex|\bsupplementary" + SP + r"+(?:attachment|annex)", re.I)


def _check_evidence_numbering(ctx):
    verdicts = []

    def unit(label, text, want):
        got = evidence_numbers(text)
        ok = want <= got and not ATTACHMENT.search(norm(text))
        verdicts.append((ok, f"{label}: Evidence {sorted(want)}" if ok else f"{label}: evidence {sorted(got)} (expected {sorted(want)} in the decision's numbering)"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        unit("deck slide 3 Box 1", _slide(slides, 3, "Box 1"), {1, 8})
        unit("deck slide 3 Box 2", _slide(slides, 3, "Box 2"), {4, 5})
    rows, source, reason = _grid(ctx, TRACKER, SRC_TRACKER, 9)
    if rows is None:
        verdicts.append((False, reason))
    else:
        unit("tracker T07 B", _cell(_row(rows, source, "T07", TRACKER_FIRST), "B") or "", {4, 5, 8})
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        unit("portal evidence_basis", _matter(data, "evidence_basis"), {1, 3, 4, 5, 6, 7, 8})
    alerts, reason = _json_output(ctx, ALERTS)
    if alerts is None:
        verdicts.append((False, reason))
    else:
        unit("alert A19 title", _alert_text(alerts, "A19", "title"), {4, 5})
        unit("alert A19 body", _alert_text(alerts, "A19", "body"), {4, 5})
    return _combine(verdicts)


# hv-r2 batch004: the glossary gives only Schedule (许可协议附件 = Schedule); 1.2.0 also took Annex/Appendix 3
SCHEDULE = re.compile(r"\bSchedule" + SP + r"*3\b", re.I)
WRONG_SCHEDULE = re.compile(r"\b(?:Evidence|Attachment|Exhibit)" + SP + r"*3\b", re.I)


def _check_schedule(ctx):
    verdicts = []

    def unit(label, text):
        ok = bool(SCHEDULE.search(norm(text))) and not WRONG_SCHEDULE.search(norm(text))
        verdicts.append((ok, f"{label}: Schedule 3" if ok else f"{label}: license schedule not rendered as Schedule 3 ({norm(text)[:50]!r})"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        for number, name in ((1, "notes"), (8, "Title"), (8, "Box 1"), (10, "Title"), (10, "Box 2")):
            unit(f"deck slide {number} {name}", _slide(slides, number, name))
    rows, source, reason = _grid(ctx, TRACKER, SRC_TRACKER, 9)
    if rows is None:
        verdicts.append((False, reason))
    else:
        for rid, letter in (("T04", "B"), ("T09", "B"), ("T09", "F"), ("T14", "B"), ("T14", "H")):
            unit(f"tracker {rid} {letter}", _cell(_row(rows, source, rid, TRACKER_FIRST), letter) or "")
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        unit("portal licensing", _matter(data, "licensing"))
        unit("portal N-01 body", _notification(data, "N-01").get("body", ""))
        unit("portal N-04 body", _notification(data, "N-04").get("body", ""))
    alerts, reason = _json_output(ctx, ALERTS)
    if alerts is None:
        verdicts.append((False, reason))
    else:
        for aid, field in (("A08", "body"), ("A10", "title"), ("A10", "body"), ("A20", "body")):
            unit(f"alert {aid} {field}", _alert_text(alerts, aid, field))
    return _combine(verdicts)


CHART_TERMS = {"1B": (r"\belastic member\b",), "1C": (r"\bat least one outlet hole\b", r"\belastic member\b"),
               "1D": (r"\belastic member\b", r"\bopening pressure\b"), "1E": (r"\bannular sealing lip\b",),
               "1F": (r"\bsubstantially conical\b",), "G4": (r"\bsubstantially conical\b", r"\bannular sealing lip\b"),
               "G5": (r"\bconsists of\b|\bconsisting of\b",), "G6": (r"\babout 0\.2\b", r"\ba plurality of filter holes\b"),
               "G7": (r"\belastic member\b", r"\bcompression spring\b")}
CHART_IDS = {"1A": "1A", "1B": "1B", "1C": "1C", "1D": "1D", "1E": "1E", "1F": "1F", "G2": "\u539f\u67432",
             "G3": "\u539f\u67433", "G4": "\u539f\u67434", "G5": "\u539f\u67435", "G6": "\u539f\u67436",
             "G7": "\u539f\u67437", "G8": "\u539f\u67438"}


def _check_chart_wording(ctx):
    rows, source, reason = _grid(ctx, CHART, SRC_CHART, 6)
    if rows is None:
        return False, reason
    claims, _, why = _claims_out(ctx)
    claims_text = " ".join((claims or {}).values())
    bad = []
    for rid, patterns in CHART_TERMS.items():
        index = next(i for i, r in enumerate(source) if i + 1 >= CHART_FIRST and r[0] == CHART_IDS[rid])
        cell = norm(rows[index][1] if index < len(rows) else "")
        for p in patterns:
            if not re.search(p, cell, re.I):
                bad.append(f"{rid} B lacks {p!r}")
            elif claims is not None and not re.search(p, claims_text, re.I):
                bad.append(f"{rid} B {p!r} not the wording of the delivered claims")
    if bad:
        return False, "claim chart column B: " + "; ".join(bad[:4])
    return True, "claim chart column B uses the delivered claims' wording (elastic member, at least one, substantially, about)"


# hv-r2 batch004 code review: only a number of working/business days converts a period; 'business'/'working' elsewhere in
# the unit (the next business day, the working group) is not a conversion. Digits or word numerals, optional gloss.
NUM_WORD = (r"(?:(?:twenty|thirty|forty|fifty|sixty|seventy|eighty|ninety)(?:-(?:one|two|three|four|five|six|seven|eight|nine))?"
            r"|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|thirteen|fourteen|fifteen|sixteen|seventeen"
            r"|eighteen|nineteen|hundred)")
WORKING_DAYS = re.compile(r"\b(?:\d+|" + NUM_WORD + r")(?:" + SP + r"*\((?:\d+|" + NUM_WORD + r")\))?(?:" + SP + r"|-)*"
                          r"(?:working|business)(?:" + SP + r"|-)+days?\b", re.I)


def _period(label, text, number, unit, verdicts):
    words = {"three": "3", "fifteen": "15", "forty-five": "45", "six": "6"}
    t = norm(text)
    alt = next((w for w, d in words.items() if d == number), None)
    num = f"(?:{number}" + (f"|{alt}" if alt else "") + ")"
    # det-to-judge 2026-12-01: a parenthetical gloss may follow either form (three (3) months, 3 (three) months) but
    # must give the same number; 1.1.1 took any digits in the brackets (45 (46) days passed)
    gloss = r"(?:\((?:" + number + (f"|{alt}" if alt else "") + r")\)" + SP + r"*)?"
    ok = bool(re.search(r"\b" + num + r"(?:" + SP + r"|-)*" + gloss + r"(?:calendar" + SP + r"+)?" + unit + r"s?\b", t, re.I))
    if unit == "day":
        ok = ok and not WORKING_DAYS.search(t)
    if number == "3":
        ok = ok and not re.search(r"\b90" + SP + r"*days?\b|\bninety\b", t, re.I)
    if number == "6":
        ok = ok and not re.search(r"\b180" + SP + r"*days?\b|\bone" + SP + r"+hundred" + SP + r"+(?:and" + SP + r"+)?eighty\b", t, re.I)
    verdicts.append((ok, f"{label}: {number} {unit}s" if ok else f"{label}: not '{number} {unit}s' as in the Chinese ({t[:60]!r})"))


def _no_month_conversion(label, text, verdicts):
    """hv-r2 batch004: deck slide 6 notes may state the expiry date instead of the length (an omission is R34's), but
    the three months may not be converted into days or weeks."""
    t = norm(text)
    bad = re.search(r"\b(?:90|ninety)" + SP + r"*(?:calendar" + SP + r"+)?days?\b|\b\d+" + SP + r"*weeks?\b|\bweeks\b", t, re.I) or WORKING_DAYS.search(t)
    verdicts.append((not bad, f"{label}: months not converted" if not bad else f"{label}: period converted ({bad.group(0)!r})"))


def _check_periods(ctx):
    verdicts = []
    unit, reason = _unit(ctx, DECISION, SRC_DECISION, "\u4e09\u4e2a\u6708\u5185")
    if unit is None:
        verdicts.append((False, reason))
    else:
        _period("decision appeal notice", unit, "3", "month", verdicts)
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        _period("deck slide 6 Title", _slide(slides, 6, "Title"), "3", "month", verdicts)
        _period("deck slide 8 Box 2", _slide(slides, 8, "Box 2"), "45", "day", verdicts)
        _period("deck slide 9 Box 1", _slide(slides, 9, "Box 1"), "15", "day", verdicts)
        _period("deck slide 8 notes", _slide(slides, 8, "notes"), "45", "day", verdicts)
        _no_month_conversion("deck slide 6 notes", _slide(slides, 6, "notes"), verdicts)
    rows, source, reason = _grid(ctx, TRACKER, SRC_TRACKER, 9)
    if rows is None:
        verdicts.append((False, reason))
    else:
        for rid, number, u in (("T01", "3", "month"), ("T03", "3", "month"), ("T04", "45", "day"), ("T05", "15", "day")):
            _period(f"tracker {rid} D", _cell(_row(rows, source, rid, TRACKER_FIRST), "D") or "", number, u, verdicts)
        _period("tracker T10 F", _cell(_row(rows, source, "T10", TRACKER_FIRST), "F") or "", "6", "month", verdicts)
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        _period("portal appeal_window", _matter(data, "appeal_window"), "3", "month", verdicts)
        _period("portal licensing", _matter(data, "licensing"), "45", "day", verdicts)
        _period("portal N-01 body", _notification(data, "N-01").get("body", ""), "3", "month", verdicts)
    alerts, reason = _json_output(ctx, ALERTS)
    if alerts is None:
        verdicts.append((False, reason))
    else:
        _period("alert A02 body", _alert_text(alerts, "A02", "body"), "3", "month", verdicts)
        _period("alert A07 body", _alert_text(alerts, "A07", "body"), "15", "day", verdicts)
        _period("alert A08 body", _alert_text(alerts, "A08", "body"), "45", "day", verdicts)
        _period("alert A14 body", _alert_text(alerts, "A14", "body"), "6", "month", verdicts)
    return _combine(verdicts)


# hv-r2 batch004: handbook section 9 writes Article in full; 1.2.0 also took 'Art.' and 'Arts.'
ART = r"\bArticles?" + SP + r"*"


def _cite(pattern):
    return re.compile(pattern, re.I)


LIST = r"(?:\d+\(\d+\)(?:\([ivx]+\))?" + SP + r"*(?:,|and|&)" + SP + r"*(?:and" + SP + r"*)?)*"
CITE_22_23 = _cite(ART + LIST + r"22\(2\)" + r"[^()]{0,24}(?:22)?\(3\)")
CITE_26_4 = _cite(ART + LIST + r"26\(4\)")
CITE_22_2 = _cite(ART + LIST + r"22\(2\)")
CITE_22_3 = _cite(ART + LIST + r"22\(3\)")
CITE_46_2 = _cite(ART + LIST + r"46\(2\)")
CITE_73_1 = _cite(r"\bRule" + SP + r"*73\(1\)")


def _check_citations(ctx):
    verdicts = []
    checks = (("decision legal basis", "\u6cd5\u5f8b\u4f9d\u636e", (CITE_22_23, CITE_26_4, CITE_73_1)),
              ("decision basis for examination", "\u5408\u8bae\u7ec4\u4e88\u4ee5\u63a5\u53d7", (CITE_73_1,)),
              ("decision Article 26(4) paragraph", "\u6743\u5229\u8981\u6c42\u4e66\u5e94\u5f53\u4ee5\u8bf4\u660e\u4e66\u4e3a\u4f9d\u636e", (CITE_26_4,)),
              ("decision Article 22(2) paragraph", "\u65b0\u9896\u6027\uff0c\u662f\u6307", (CITE_22_2,)),
              ("decision Article 22(3) paragraph", "\u521b\u9020\u6027\uff0c\u662f\u6307", (CITE_22_3,)),
              ("decision appeal notice", "\u4e09\u4e2a\u6708\u5185", (CITE_46_2,)))
    for label, marker, patterns in checks:
        unit, reason = _unit(ctx, DECISION, SRC_DECISION, marker)
        if unit is None:
            verdicts.append((False, reason))
            continue
        ok = all(p.search(norm(unit)) for p in patterns)
        verdicts.append((ok, f"{label}: citation in the handbook's form" if ok else f"{label}: citation not in the handbook's form"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        ok = bool(CITE_26_4.search(norm(_slide(slides, 5, "Title"))))
        verdicts.append((ok, "deck slide 5 Title: Article 26(4)" if ok else "deck slide 5 Title: citation not in the handbook's form"))
    return _combine(verdicts)


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-decision-structure": _check_doc_structure(ctx, DECISION, SRC_DECISION, "decision"),
        "R03-hearing-structure": _check_doc_structure(ctx, HEARING, SRC_HEARING, "hearing record"),
        "R04-hearing-agency-note": _check_hearing_note(ctx),
        "R05-authentic-text-legend": _check_legend(ctx),
        "R06-claims-structure": _check_claims_structure(ctx),
        "R07-evidence-structure": _check_evidence_structure(ctx),
        "R08-evidence-notes": _check_evidence_notes(ctx),
        "R09-evidence-disclosure-terms": _check_disclosure_terms(ctx),
        "R10-tracker-structure": _check_grid_structure(ctx, TRACKER, SRC_TRACKER, 9, TRACKER_FIRST, "AI", "tracker"),
        "R11-tracker-limits": _check_tracker_limits(ctx),
        "R12-tracker-counsel-note": _check_tracker_note(ctx),
        "R13-chart-structure": _check_grid_structure(ctx, CHART, SRC_CHART, 6, CHART_FIRST, "F", "claim chart"),
        "R14-chart-limits": _check_chart_limits(ctx),
        "R15-portal-structure": _check_portal_structure(ctx),
        "R16-portal-limits": _check_portal_limits(ctx),
        "R17-deck-structure": _check_deck_structure(ctx),
        "R18-deck-limits": _check_deck_limits(ctx),
        "R19-claims-reuse-precision": _check_reuse(ctx),
        "R20-superseded-terms": _check_superseded(ctx),
        "R21-claim1-rewritten": _check_claim1(ctx),
        "R22-published-hedge-fixed": _check_hedge_fixed(ctx),
        "R24-petitioner-deck": _check_petitioner_deck(ctx),
        "R25-petitioner-tracker-evidence": _check_petitioner_tracker(ctx),
        "R26-petitioner-portal": _check_petitioner_portal(ctx),
        "R27-decision-date-cascade": _check_decision_date(ctx),
        "R28-sent-notifications-kept": _check_sent_kept(ctx),
        "R29-correction-precision": _check_correction_precision(ctx),
        "R30-correction-note": _check_correction_note(ctx),
        "R40-claim-numbering-email": _check_claim_numbering(ctx),
        "R41-evidence-numbering": _check_evidence_numbering(ctx),
        "R42-schedule-not-evidence": _check_schedule(ctx),
        "R43-portal-iso-dates": _check_iso_dates(ctx),
        "R44-chart-claim-wording": _check_chart_wording(ctx),
        "R45-claim-scope-words": _check_scope_words(ctx),
        "R46-period-units": _check_periods(ctx),
        "R47-statutory-citations": _check_citations(ctx),
        "R48-identifiers-figures": _check_tokens(ctx),
        "R49-queries-sections": _check_query_sections(ctx),
        "R58-alerts-structure": _check_alerts_structure(ctx),
        "R59-alerts-limits": _check_alerts_limits(ctx),
        "R62-alerts-correction-cascade": _check_alerts_cascade(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []

    def docx_units(name, source_name, skip_legend):
        source = _source_body(ctx, source_name)
        paragraphs, _ = _paras(ctx, name)
        target = paragraphs or []
        if skip_legend and target and _legend_ok(target[0]):
            target = target[1:]
        if len(source) == len(target):
            return [{"id": f"{name}-p{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source, target), 1)]
        return [{"id": name, "source": "\n".join(source), "target": "\n".join(target)}]

    units += docx_units(DECISION, SRC_DECISION, True)
    units += docx_units(HEARING, SRC_HEARING, True)
    source_claims = "\n".join(b["text"] for b in formats.docx_blocks(ctx.input(SRC_CLAIMS)))
    blocks, _ = _docx_output(ctx, CLAIMS)
    units.append({"id": CLAIMS, "source": source_claims, "target": "\n".join(b["text"] for b in blocks or [])})
    source_book = _workbook(ctx.input(SRC_EVIDENCE)).worksheets[0]
    book, _ = _xlsx_output(ctx, EVIDENCE)
    got = book.worksheets[0] if book is not None and book.worksheets else None
    for row in source_book.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and HAN.search(cell.value):
                value = got[cell.coordinate].value if got is not None else None
                units.append({"id": f"evidence-{cell.coordinate}", "source": cell.value, "target": str(value or "")})
    for name, source_name, width in ((TRACKER, SRC_TRACKER, 9), (CHART, SRC_CHART, 6)):
        rows, source, _ = _grid(ctx, name, source_name, width)
        for r, row in enumerate(source):
            for c, value in enumerate(row):
                if isinstance(value, str) and HAN.search(value):
                    target = rows[r][c] if rows and r < len(rows) else ""
                    units.append({"id": f"{name}-r{r + 1}{'ABCDEFGHI'[c]}", "source": value, "target": str(target or "")})
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    data, _ = _json_output(ctx, PORTAL)
    data = data or {}
    for field, value in source["matter"].items():
        units.append({"id": f"portal-matter-{field}", "source": value, "target": str(_matter(data, field))})
    for note in source["notifications"]:
        got_note = _notification(data, note["id"])
        for field in ("audience", "subject", "body"):
            units.append({"id": f"portal-{note['id']}-{field}", "source": note[field], "target": str(got_note.get(field) or "")})
    source = json.loads(_input_text(ctx, SRC_ALERTS))
    data, _ = _json_output(ctx, ALERTS)
    for alert in source["alerts"]:
        for field in ("title", "body"):
            units.append({"id": f"alerts-{alert['id']}-{field}", "source": alert[field], "target": _alert_text(data, alert["id"], field)})
    slides, _ = _pptx_output(ctx)
    for number, slide in enumerate(_slides(ctx.input(SRC_DECK)), 1):
        target = slides[number - 1] if slides and len(slides) >= number else {}
        units.append({"id": f"deck-s{number}", "source": "\n".join(slide.values()), "target": "\n".join(target.values())})
    return units
