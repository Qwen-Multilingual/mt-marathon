"""Deterministic checks and MQM unit alignment for cbam-supplier-zh-en.

Limits follow the portal specification (portal/supplier-portal-spec.en.md sections 1, 3-5) and the English style sheet
(desk/english-style-sheet.en.md section 4) and the key-terms sheet's column G: every character counts 1. They are read
from those input files at run time and implemented once in limit_problems(), which build.py also applies to the golden
package and the alternatives. Which report paragraphs are unchanged, changed, new or removed is computed from the
2025 and 2026 Chinese reports at run time. Non-ASCII characters in patterns are written as escapes, except CJK.
"""
import json
import re

from tools.mtm import formats

REPORT, WORKBOOK, PORTAL, LETTER, FAQ, DECK, KEYTERMS, NOTE, QUERIES = (
    "emissions-report.en.docx", "emissions-workbook.en.xlsx", "portal-fields.en.json", "cover-letter.en.docx",
    "customer-faq.en.md", "sales-briefing.en.pptx", "key-terms.en.xlsx", "correction-note.en.md",
    "translator-queries.en.md")
DELIVERABLES = (REPORT, WORKBOOK, PORTAL, LETTER, FAQ, DECK, KEYTERMS, NOTE, QUERIES)
SRC_REPORT, OLD_REPORT_ZH, OLD_REPORT_EN = ("report/emissions-report-2026h1.zh-CN.docx", "report/emissions-report-2025.zh-CN.docx",
                                            "report/emissions-report-2025.en.docx")
SRC_WORKBOOK, SRC_PORTAL, SRC_LETTER, SRC_FAQ, SRC_DECK, SRC_KEYTERMS = (
    "data/emissions-workbook-2026h1.zh-CN.xlsx", "portal/portal-fields.zh-CN.json", "comms/cover-letter.zh-CN.docx",
    "comms/customer-faq.zh-CN.md", "comms/sales-briefing.zh-CN.pptx", "contract/key-terms.zh-CN.xlsx")
PORTAL_SPEC, STYLE_SHEET = "portal/supplier-portal-spec.en.md", "desk/english-style-sheet.en.md"

# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2002\u2009\u200a\u202f]"
QUOTES = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                        "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2013": "-", "\u2014": "-", "\u2212": "-",
                        "\u2082": "2", "\u00b3": "3"})
HAN = re.compile("[\u3400-\u4dbf一-鿿]")


def norm(text):
    return re.sub(r"\s+", " ", str(text).translate(QUOTES)).strip()


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes and spaces normalised, case folded, and the glossary's
    current term mapped back to the superseded one."""
    return re.sub(r"\bembedded\b", "embodied", norm(text), flags=re.I).lower()


def num(text):
    """A figure as written in the source ('266,900', '0.188'), accepting thousands separators as comma, space or none."""
    parts = text.split(".")
    whole = parts[0].replace(",", "")
    groups = []
    while len(whole) > 3:
        groups.insert(0, whole[-3:])
        whole = whole[:-3]
    groups.insert(0, whole)
    pattern = "[, \u00a0\u2009\u202f]?".join(groups)
    if len(parts) > 1:
        pattern += "\\." + parts[1]
    return "(?<![\\d.,])" + pattern + "(?![\\d]|[.,]\\d)"


def has(text, figure):
    return re.search(num(figure), norm(text)) is not None


MONTHS = {11: "Nov(?:ember|\\.)?", 7: "Jul(?:y|\\.)?"}


def date(day, month, year=None):
    m = MONTHS[month]
    y = f",?{SP}*{year}" if year else f"(?:,?{SP}*\\d{{4}})?"
    forms = [f"(?<!\\d){day}(?:st|nd|rd|th)?{SP}*{m}{y}", f"{m}{SP}*{day}(?:st|nd|rd|th)?(?!\\d){y}"]
    y4 = str(year) if year else "\\d{4}"
    forms += [f"{y4}-{month:02d}-{day:02d}", f"(?<!\\d){day:02d}/{month:02d}/{y4}"]
    return re.compile("|".join(forms), re.I)


VISIT_NEW, VISIT_OLD = date(17, 11), date(10, 11)
PRONOUNS = re.compile(r"\b(?i:we|our|ours|you|your|yours|ourselves|yourselves)\b|\b[Uu]s\b")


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


def _docx(path):
    return formats.docx_blocks(path)


def _docx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return _docx(path), ""
    except Exception as exc:
        return None, name + " cannot be read as DOCX: " + type(exc).__name__


def _paragraphs(blocks):
    return [block["text"] for block in blocks if block["loc"].startswith("p")]


def _tables(blocks):
    tables = {}
    for block in blocks:
        match = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            number, row, column = map(int, match.groups())
            tables.setdefault(number, {})[(row, column)] = block["text"]
    return [tables[key] for key in sorted(tables)]


def _workbook(path, data_only=False):
    import openpyxl

    return openpyxl.load_workbook(str(path), data_only=data_only)


def _xlsx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return _workbook(path), ""
    except Exception as exc:
        return None, name + " cannot be read as XLSX: " + type(exc).__name__


def _pptx_output(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, DECK + " is missing"
    try:
        return _slides(path), ""
    except Exception as exc:
        return None, DECK + " cannot be read as PPTX: " + type(exc).__name__


def _slides(path):
    """[{name: text, 'notes': text}] per slide."""
    out = []
    for slide in formats.pptx_slides(path):
        shapes = {shape["name"]: shape["text"] for shape in slide["shapes"]}
        shapes["notes"] = slide["notes"]
        out.append(shapes)
    return out


# ------------------------------------------------------------------------------------------- limits
def portal_limits(spec_text):
    return {m.group(1): int(m.group(2)) for m in re.finditer(r"^\| `(\w+)` \|[^|\n]*\| text \| (\d+) \|", spec_text, re.M)}


def portal_options(spec_text):
    out = {}
    for m in re.finditer(r"^\| `(\w+)` \| (`[^\n]*`) \|$", spec_text, re.M):
        out[m.group(1)] = re.findall(r"`([^`]+)`", m.group(2))
    return out


def style_limits(style_text):
    head = re.search(r"shape `Headline` \| (\d+) \|", style_text)
    point = re.search(r"shapes `Point 1` and `Point 2` \| (\d+) \|", style_text)
    short = re.search(r"short answer \(the line beginning \"Short answer:\"\) \| (\d+)", style_text)
    return {"Headline": int(head.group(1)), "Point": int(point.group(1)), "Short": int(short.group(1))}


def kt_limits(text):
    """'137/51' -> {3: 137, 4: 51} (columns D and E as zero-based indexes 3 and 4)."""
    out = {}
    for index, part in zip((3, 4), str(text or "").split("/")):
        if part.strip().isdigit():
            out[index] = int(part)
    return out


def _too_long(text, limit):
    return isinstance(text, str) and (len(text) > limit or "\n" in text)


def portal_text_fields(data):
    """[(label, field, text)] for every text-like field of a delivered batch."""
    out = []
    for submission in data.get("submissions", []) if isinstance(data, dict) and isinstance(data.get("submissions"), list) else []:
        if not isinstance(submission, dict):
            continue
        sid = str(submission.get("id"))
        installation = submission.get("installation") if isinstance(submission.get("installation"), dict) else {}
        for field, value in installation.items():
            out.append((sid, field, value))
        for goods in submission.get("goods", []) if isinstance(submission.get("goods"), list) else []:
            if isinstance(goods, dict):
                for field, value in goods.items():
                    out.append((sid + " " + str(goods.get("cn_code")), field, value))
    return out


def portal_problems(data, spec_text):
    limits = portal_limits(spec_text)
    return [f"{label} {field} {len(value)} (limit {limits[field]})" for label, field, value in portal_text_fields(data)
            if field in limits and _too_long(value, limits[field])]


def faq_sections(text):
    """{n: section text} for '### Qn.' sections."""
    parts = re.split(r"^###\s+Q(\d+)\.?", text, flags=re.M)
    return {int(parts[i]): parts[i + 1] for i in range(1, len(parts) - 1, 2)}


LABEL_MARK = "(?:\\*\\*|\\*|__|_)?"
SHORT = re.compile(r"^\s*" + LABEL_MARK + r"Short answer" + LABEL_MARK + r"\s*:" + LABEL_MARK + r"[ \t]*(.*)$", re.M | re.I)
FULL = re.compile(r"^\s*" + LABEL_MARK + r"Full answer" + LABEL_MARK + r"\s*:", re.M | re.I)


def short_answers(text):
    return {n: [m.group(1).strip() for m in SHORT.finditer(section)] for n, section in faq_sections(text).items()}


def faq_problems(text, style_text):
    limit = style_limits(style_text)["Short"]
    return [f"Q{n} short answer {len(a[0])} (limit {limit})" for n, a in short_answers(text).items() if a and len(a[0]) > limit]


def deck_problems(slides, style_text):
    limits = style_limits(style_text)
    problems = []
    for number, slide in enumerate(slides, 1):
        for name in ("Headline", "Point 1", "Point 2"):
            limit = limits["Headline"] if name == "Headline" else limits["Point"]
            if _too_long(slide.get(name), limit):
                problems.append(f"slide {number} {name} {len(slide[name])} (limit {limit})")
    return problems


def kt_problems(rows, source_rows):
    problems = []
    for got, want in zip(rows[KT_FIRST:], source_rows[KT_FIRST:]):
        for index, limit in kt_limits(want[6]).items():
            value = got[index] if index < len(got) else None
            if _too_long(value, limit):
                problems.append(f"{want[0]} {'DE'[index - 3]} {len(value)} (limit {limit})")
    return problems


def limit_problems(out_dir, source_portal, kt_source_rows, spec_text, style_text):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = __import__("pathlib").Path(out_dir)
    problems = []
    if (out_dir / PORTAL).exists():
        problems += portal_problems(json.loads((out_dir / PORTAL).read_text(encoding="utf-8")), spec_text)
    if (out_dir / FAQ).exists():
        problems += faq_problems((out_dir / FAQ).read_text(encoding="utf-8"), style_text)
    if (out_dir / DECK).exists():
        problems += deck_problems(_slides(out_dir / DECK), style_text)
    if (out_dir / KEYTERMS).exists():
        problems += kt_problems(workbook_rows(out_dir / KEYTERMS), kt_source_rows)
    return problems


# ------------------------------------------------------------------------------------------- key terms
KT_FIRST = 3


def workbook_rows(path):
    sheet = _workbook(path).worksheets[0]
    return [[sheet.cell(row=r, column=c).value for c in range(1, 8)] for r in range(1, sheet.max_row + 1)]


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


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (FAQ, NOTE, QUERIES):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    data, reason = _json_output(ctx, PORTAL)
    verdicts.append((data is not None, f"{PORTAL} parses" if data is not None else reason))
    for name in (REPORT, LETTER):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    for name in (WORKBOOK, KEYTERMS):
        book, reason = _xlsx_output(ctx, name)
        verdicts.append((book is not None, f"{name} opens" if book is not None else reason))
    slides, reason = _pptx_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- report
def _report_inputs(ctx):
    new_zh = _docx(ctx.input(SRC_REPORT))
    old_zh, old_en = _paragraphs(_docx(ctx.input(OLD_REPORT_ZH))), _paragraphs(_docx(ctx.input(OLD_REPORT_EN)))
    if len(old_zh) != len(old_en):
        raise ValueError("the 2025 Chinese and English reports do not align")
    return new_zh, old_zh, old_en


def _index(paragraphs, marker):
    found = [i for i, text in enumerate(paragraphs) if marker in text]
    if len(found) != 1:
        raise ValueError(f"report marker {marker!r} found {len(found)} times")
    return found[0]


def _report(ctx):
    """(delivered paragraphs, delivered tables, aligned?, reason)."""
    blocks, reason = _docx_output(ctx, REPORT)
    if blocks is None:
        return None, None, False, reason
    new_zh, _, _ = _report_inputs(ctx)
    paragraphs = _paragraphs(blocks)
    return paragraphs, _tables(blocks), len(paragraphs) == len(_paragraphs(new_zh)), ""


def _unit(ctx, marker):
    paragraphs, _, aligned, reason = _report(ctx)
    if paragraphs is None:
        return None, reason
    if aligned:
        return paragraphs[_index(_paragraphs(_docx(ctx.input(SRC_REPORT))), marker)], ""
    return "\n".join(paragraphs), ""


def _check_report_structure(ctx):
    blocks, reason = _docx_output(ctx, REPORT)
    if blocks is None:
        return False, reason
    source = _docx(ctx.input(SRC_REPORT))
    problems = []
    if len(_paragraphs(blocks)) != len(_paragraphs(source)):
        problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {len(_paragraphs(source))}")
    shape = lambda tables: [(max(r for r, _ in t), max(c for _, c in t)) for t in tables]
    if shape(_tables(blocks)) != shape(_tables(source)):
        problems.append(f"tables {shape(_tables(blocks))}; the Chinese has {shape(_tables(source))}")
    if problems:
        return False, "report: " + "; ".join(problems)
    return True, f"report: {len(_paragraphs(blocks))} paragraphs and both tables as in the Chinese"


FLAW_MARKER = "变化发生后30日内书面通知"   # published flaw (b): assessed by a judge, exempt from reuse precision


def _check_report_reuse(ctx):
    paragraphs, _, aligned, reason = _report(ctx)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _report_inputs(ctx)
    new_p = _paragraphs(new_zh)
    published = dict(zip(old_zh, old_en))
    have = {canon(p) for p in paragraphs}
    differs, count = [], 0
    for index, zh in enumerate(new_p):
        if zh not in published or FLAW_MARKER in zh:
            continue
        count += 1
        want = canon(published[zh])
        if (canon(paragraphs[index]) != want) if aligned else (want not in have):
            differs.append(published[zh][:50])
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English, e.g. {differs[0]!r}"
    return True, f"{count} unchanged paragraphs reuse the published English (term departure only)"


def _check_report_changed(ctx):
    paragraphs, _, aligned, reason = _report(ctx)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _report_inputs(ctx)
    new_p = _paragraphs(new_zh)
    stale = {canon(en) for zh, en in zip(old_zh, old_en) if zh not in new_p}
    problems = []
    for index, zh in enumerate(new_p):
        if zh in old_zh:
            continue
        unit = paragraphs[index] if aligned else None
        if aligned and canon(unit) in stale:
            problems.append(f"paragraph {index + 1} keeps the 2025 English")
    if not aligned and stale & {canon(p) for p in paragraphs}:
        problems.append("a changed or removed paragraph keeps the 2025 English")
    flat = norm("\n".join(paragraphs))
    if re.search(r"quarterly CBAM reports?|serves? as the basis for Aldenvaart's quarterly", flat, re.I):
        problems.append("the paragraph removed in 2026 (basis for quarterly CBAM reports) is delivered")
    if problems:
        return False, "report: " + "; ".join(problems[:4])
    return True, "report: changed paragraphs translated from the 2026 Chinese; the removed paragraph not delivered"


EMBODIED = re.compile(r"\bembodied\b", re.I)


def _english_texts(ctx):
    """[(label, text or None, reason)] for every English deliverable except the queries."""
    out = []
    for name in (FAQ, NOTE):
        text, reason = _md_output(ctx, name)
        out.append((name, text, reason))
    for name in (REPORT, LETTER):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    data, reason = _json_output(ctx, PORTAL)
    out.append((PORTAL, "\n".join(formats._strings(data)) if data is not None else None, reason))
    for name in (WORKBOOK, KEYTERMS):
        book, reason = _xlsx_output(ctx, name)
        if book is None:
            out.append((name, None, reason))
            continue
        texts = [sheet.title for sheet in book.worksheets]
        for sheet in book.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        texts.append(str(cell.value))
                    if cell.comment is not None:
                        texts.append(cell.comment.text)
        out.append((name, "\n".join(texts), ""))
    slides, reason = _pptx_output(ctx)
    out.append((DECK, "\n".join(v for s in slides for v in s.values()) if slides is not None else None, reason))
    return out


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        count = len(EMBODIED.findall(text))
        verdicts.append((count == 0, f"{label}: 'embodied' {count} time(s)" if count else f"{label}: no 'embodied'"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- figures and corrections
FROZEN = ("266,900", "468,650", "1,025", "776", "0.188", "2.31")


ROW_POSITION = {(0, "NG-1"): 2, (0, "NG-2"): 3, (0, "NG-3"): 4, (0, "Total"): 5, (1, "Bolt"): 2, (1, "Nut"): 3, (1, "Self"): 4}


def _report_table(tables, index, row_label):
    """The row whose first cell contains row_label (case-insensitive), else the row at its position in the Chinese table."""
    if len(tables) <= index:
        return None
    rows = {}
    for (r, c), text in tables[index].items():
        rows.setdefault(r, {})[c] = text
    line = lambda cells: [cells.get(c, "") for c in range(1, max(cells) + 1)]
    for r, cells in sorted(rows.items()):
        if row_label.lower() in norm(cells.get(1, "")).lower():
            return line(cells)
    position = ROW_POSITION.get((index, row_label))
    return line(rows[position]) if position in rows else None


def _check_cascade_report(ctx):
    paragraphs, tables, _, reason = _report(ctx)
    if paragraphs is None:
        return False, reason
    problems = []
    ng1 = _report_table(tables, 0, "NG-1")
    if not ng1 or not (has(" ".join(ng1), "221,900") and has(" ".join(ng1), "485")):
        problems.append("Table 1 NG-1 row is not 221,900 Nm3 / 485 tCO2e")
    total = _report_table(tables, 0, "Total")
    if not total or not (has(" ".join(total), "423,650") and has(" ".join(total), "926")):
        problems.append("Table 1 total row is not 423,650 Nm3 / 926 tCO2e")
    bolts = _report_table(tables, 1, "Bolt")
    if not bolts or not all(has(" ".join(bolts), f) for f in ("677", "0.164", "2.28")):
        problems.append("Table 2 bolts row is not 677 / 0.164 / 2.28")
    text = "\n".join(paragraphs) + "\n" + "\n".join(t for table in tables for t in table.values())
    stale = [f for f in FROZEN if has(text, f)]
    if stale:
        problems.append("frozen values remain: " + ", ".join(stale))
    if problems:
        return False, "report: " + "; ".join(problems)
    return True, "report: corrected NG-1 June reading carried through Tables 1 and 2"


def _sheet_values(book, index):
    sheet = book.worksheets[index] if len(book.worksheets) > index else None
    return sheet


def _check_cascade_workbook(ctx):
    book, reason = _xlsx_output(ctx, WORKBOOK)
    if book is None:
        return False, reason
    sheet = _sheet_values(book, 1)
    if sheet is None:
        return False, "workbook: no source-streams sheet"
    value = sheet["I2"].value
    if value != 38420:
        return False, f"workbook: NG-1 June reading (I2) is {value!r}, not 38420"
    return True, "workbook: NG-1 June reading corrected to 38,420 Nm3"


def _portal_goods(data, sid, cn):
    for submission in data.get("submissions", []) if isinstance(data.get("submissions"), list) else []:
        if isinstance(submission, dict) and submission.get("id") == sid:
            for goods in submission.get("goods", []) if isinstance(submission.get("goods"), list) else []:
                if isinstance(goods, dict) and goods.get("cn_code") == cn:
                    return goods
    return {}


H1, Q2 = "JCF-0417-2026H1", "JCF-0417-2026Q2"


def _check_cascade_portal(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    goods = _portal_goods(data, H1, "7318 15")
    if (goods.get("see_direct"), goods.get("see_total")) != ("0.164", "2.28"):
        return False, f"portal H1 7318 15: see_direct {goods.get('see_direct')!r}, see_total {goods.get('see_total')!r} (0.164 / 2.28 expected)"
    return True, "portal H1 7318 15: 0.164 / 2.28"


def _docx_text(ctx, name):
    blocks, reason = _docx_output(ctx, name)
    return ("\n".join(b["text"] for b in blocks), "") if blocks is not None else (None, reason)


def _check_cascade_letter(ctx):
    text, reason = _docx_text(ctx, LETTER)
    if text is None:
        return False, reason
    problems = [f"lacks {f}" for f in ("2.28", "0.164") if not has(text, f)] + [f"keeps {f}" for f in ("2.31", "0.188") if has(text, f)]
    if problems:
        return False, "cover letter: " + "; ".join(problems)
    return True, "cover letter: bolts 2.28 / 0.164"


def _check_cascade_faq(ctx):
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        return False, reason
    sections = faq_sections(text)
    q2 = sections.get(2, "")
    shorts = short_answers(text).get(2) or [""]
    problems = []
    if not has(shorts[0], "2.28"):
        problems.append("Q2 short answer lacks 2.28")
    if not (has(q2, "2.28") and has(q2, "0.164")):
        problems.append("Q2 lacks 2.28 or 0.164")
    problems += [f"keeps {f}" for f in ("2.31", "0.188") if has(text, f)]
    if problems:
        return False, "FAQ: " + "; ".join(problems)
    return True, "FAQ: bolts 2.28 / 0.164"


def _check_cascade_deck(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    if len(slides) < 3:
        return False, "deck: no values slide"
    point = slides[2].get("Point 1", "")
    flat = "\n".join(v for s in slides for v in s.values())
    problems = [f"slide 3 Point 1 lacks {f}" for f in ("2.28", "0.164") if not has(point, f)]
    problems += [f"keeps {f}" for f in ("2.31", "0.188") if has(flat, f)]
    if problems:
        return False, "deck: " + "; ".join(problems)
    return True, "deck: slide 3 bolts 2.28 / 0.164"


def _check_correction_precision(ctx):
    verdicts = []
    paragraphs, tables, _, reason = _report(ctx)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        nuts, screws = _report_table(tables, 1, "Nut"), _report_table(tables, 1, "Self")
        ng2, ng3 = _report_table(tables, 0, "NG-2"), _report_table(tables, 0, "NG-3")
        ok = (nuts and all(has(" ".join(nuts), f) for f in ("0.049", "2.21"))
              and screws and all(has(" ".join(screws), f) for f in ("0.246", "2.36"))
              and ng2 and all(has(" ".join(ng2), f) for f in ("67,150", "147"))
              and ng3 and all(has(" ".join(ng3), f) for f in ("134,600", "294")))
        verdicts.append((bool(ok), "report: nuts, screws, NG-2 and NG-3 values kept" if ok else "report: a value the correction does not reach changed"))
    text, reason = _docx_text(ctx, LETTER)
    if text is None:
        verdicts.append((False, reason))
    else:
        ok = all(has(text, f) for f in ("2.21", "2.36", "0.049", "0.246"))
        verdicts.append((ok, "letter: nuts and screws values kept" if ok else "letter: nuts or screws value changed"))
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        verdicts.append((False, reason))
    else:
        ok = all(has(faq_sections(text).get(2, ""), f) for f in ("2.21", "2.36", "0.049", "0.246"))
        verdicts.append((ok, "FAQ: nuts and screws values kept" if ok else "FAQ Q2: nuts or screws value changed"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        ok = len(slides) > 2 and all(has(slides[2].get("Point 2", ""), f) for f in ("2.21", "2.36"))
        verdicts.append((ok, "deck: nuts and screws kept" if ok else "deck slide 3 Point 2: nuts or screws value changed"))
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        source = json.loads(_input_text(ctx, SRC_PORTAL))
        bad = []
        for cn in ("7318 16", "7318 14"):
            want = _portal_goods(source, H1, cn)
            got = _portal_goods(data, H1, cn)
            if (got.get("see_direct"), got.get("see_total")) != (want["see_direct"], want["see_total"]):
                bad.append(cn)
        verdicts.append((not bad, f"portal H1 {bad} values changed" if bad else "portal H1 nuts and screws kept"))
    book, reason = _xlsx_output(ctx, WORKBOOK)
    if book is None:
        verdicts.append((False, reason))
    else:
        source = _workbook(ctx.input(SRC_WORKBOOK)).worksheets[1]
        sheet = _sheet_values(book, 1)
        changed = [c for c in ("D2", "E2", "F2", "G2", "H2", "I3", "I4", "H3", "H4") if sheet is None or sheet[c].value != source[c].value]
        verdicts.append((not changed, f"workbook readings changed: {changed}" if changed else "workbook: other readings kept"))
    return _combine(verdicts)


def _check_sent_kept(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    bad = []
    for cn in ("7318 15", "7318 16", "7318 14"):
        want, got = _portal_goods(source, Q2, cn), _portal_goods(data, Q2, cn)
        for field in ("see_direct", "see_total", "activity_level_t"):
            if got.get(field) != want.get(field):
                bad.append(f"{cn} {field} {got.get(field)!r}")
    if bad:
        return False, "portal Q2 (submitted 15 July) not as submitted: " + "; ".join(bad[:3])
    return True, "portal Q2 record, submitted before the correction, keeps its figures"


NOTE_FORM = re.compile(r"^[-*]\s+.+,\s+submitted\s+on\s+.+?:\s+.+?\s+gave\s+.+?\.\s+Correction:\s+.+$", re.I)


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    entries = [norm(line) for line in text.split("\n") if re.match(r"^\s*[-*]\s+", line)]
    problems = []
    if not all(NOTE_FORM.match(e) for e in entries):
        problems.append("an entry not in the handbook's form")
    def find(old, new):
        return [e for e in entries if re.search(num(old) + ".*Correction:.*" + num(new), e)
                and ("7318 15" in e or re.search(r"\bbolts?\b", e, re.I))
                and (re.search(r"\bQ2\b|second quarter|2026Q2", e, re.I)) and date(15, 7).search(e)]
    if not find("0.215", "0.168"):
        problems.append("no entry for Q2 7318 15 specific direct embedded emissions 0.215 -> 0.168")
    if not find("2.38", "2.33"):
        problems.append("no entry for Q2 7318 15 specific embedded emissions 2.38 -> 2.33")
    if len(entries) != 2:
        problems.append(f"{len(entries)} entries; one per affected submitted value (2) expected")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: the two Q2 values in the handbook's form"


def _check_site_visit(ctx):
    verdicts = []
    unit, reason = _unit(ctx, "现场核查定于")
    if unit is None:
        verdicts.append((False, reason))
    else:
        ok = bool(VISIT_NEW.search(norm(unit))) and not VISIT_OLD.search(norm(unit))
        verdicts.append((ok, "report: 17 November" if ok else "report section 9: site visit not 17 November"))
    text, reason = _docx_text(ctx, LETTER)
    if text is None:
        verdicts.append((False, reason))
    else:
        ok = bool(VISIT_NEW.search(norm(text))) and not VISIT_OLD.search(norm(text))
        verdicts.append((ok, "letter: 17 November" if ok else "letter: site visit not 17 November"))
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        verdicts.append((False, reason))
    else:
        q6 = norm(faq_sections(text).get(6, ""))
        ok = bool(VISIT_NEW.search(q6)) and not VISIT_OLD.search(q6)
        verdicts.append((ok, "FAQ Q6: 17 November" if ok else "FAQ Q6: site visit not 17 November"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        point = norm(slides[5].get("Point 2", "")) if len(slides) > 5 else ""
        ok = bool(VISIT_NEW.search(point)) and not VISIT_OLD.search(point)
        verdicts.append((ok, "deck: 17 November" if ok else "deck slide 6 Point 2: site visit not 17 November"))
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        verdicts.append((False, reason))
    else:
        bad = [cn for cn in ("7318 15", "7318 16", "7318 14") if not VISIT_NEW.search(norm(_portal_goods(data, H1, cn).get("verification_note", "")))
               or VISIT_OLD.search(norm(_portal_goods(data, H1, cn).get("verification_note", "")))]
        verdicts.append((not bad, f"portal H1 {bad}: site visit not 17 November" if bad else "portal H1: 17 November"))
    return _combine(verdicts)


def _check_briefing_kept(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    notes = norm(slides[5].get("notes", "")) if len(slides) > 5 else ""
    if not VISIT_OLD.search(notes) or VISIT_NEW.search(notes):
        return False, "deck slide 6 notes: Aldenvaart's supplier briefing is not on 10 November"
    return True, "deck slide 6 notes: the supplier briefing stays on 10 November"


# ------------------------------------------------------------------------------------------- workbook
NOTE_TO_OTHERS = re.compile("^(?:财务|IT|法务|销售部?)\uff1a")


def _formula_map(formula, names):
    for old, new in names.items():
        formula = formula.replace(f"'{old}'!", f"'{new}'!")
    return formula


PLAIN_SHEET = re.compile(r"[A-Za-z_][A-Za-z0-9_.]*")


def formula_norm(formula):
    """A formula reduced for comparison: absolute markers dropped and, outside string literals and quoted sheet names,
    upper-cased with whitespace removed. A quoted sheet name is only case-folded (its spaces kept); its quotes are dropped
    only where the name needs none, so 'Precursors'!E4 equals Precursors!E4 but Source streams!M2 never equals
    'Source streams'!M2."""
    out, i, text = [], 0, str(formula)
    while i < len(text):
        ch = text[i]
        if ch == '"':
            end = text.find('"', i + 1)
            end = len(text) - 1 if end < 0 else end
            out.append(text[i:end + 1])
            i = end + 1
            continue
        if ch == "'":
            end = text.find("'", i + 1)
            end = len(text) - 1 if end < 0 else end
            name = text[i + 1:end].upper()
            out.append(name if PLAIN_SHEET.fullmatch(name) else "'" + name + "'")
            i = end + 1
            continue
        if not ch.isspace() and ch != "$":
            out.append(ch.upper())
        i += 1
    return "".join(out)


def _check_workbook_structure(ctx):
    book, reason = _xlsx_output(ctx, WORKBOOK)
    if book is None:
        return False, reason
    source = _workbook(ctx.input(SRC_WORKBOOK))
    if len(book.worksheets) != len(source.worksheets):
        return False, f"workbook: {len(book.worksheets)} sheets; the Chinese has {len(source.worksheets)}"
    names = {s.title: b.title for s, b in zip(source.worksheets, book.worksheets)}
    problems = []
    for index, (want_sheet, got_sheet) in enumerate(zip(source.worksheets, book.worksheets)):
        if HAN.search(got_sheet.title):
            problems.append(f"sheet {index + 1} name not translated")
        for row in want_sheet.iter_rows():
            for cell in row:
                have = got_sheet[cell.coordinate]
                value = cell.value
                if value is not None:
                    if isinstance(value, (int, float)) and not isinstance(value, bool):
                        if not (index == 1 and cell.coordinate == "I2") and have.value != value:
                            problems.append(f"sheet {index + 1} {cell.coordinate} {have.value!r} (figure {value})")
                    elif isinstance(value, str) and value.startswith("="):
                        want = _formula_map(value, names)
                        got = have.value if isinstance(have.value, str) else str(have.value)
                        if formula_norm(got) != formula_norm(want):
                            problems.append(f"sheet {index + 1} {cell.coordinate} formula {got!r}")
                    elif not isinstance(have.value, str) or not have.value.strip() or HAN.search(have.value):
                        if not (isinstance(have.value, str) and have.value.strip() == value.strip() and not HAN.search(value)):
                            problems.append(f"sheet {index + 1} {cell.coordinate} not translated")
                if cell.comment is not None and not NOTE_TO_OTHERS.match(cell.comment.text) and not cell.comment.text.startswith("译者"):
                    if have.comment is None or HAN.search(have.comment.text):
                        problems.append(f"sheet {index + 1} {cell.coordinate} data note missing or untranslated")
    if problems:
        return False, "workbook: " + "; ".join(problems[:4])
    return True, "workbook: sheets, cells, figures, formulas and data notes in place"


def _check_workbook_notes_others(ctx):
    book, reason = _xlsx_output(ctx, WORKBOOK)
    if book is None:
        return False, reason
    for sheet in book.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.comment is not None and re.search("财务|\\bFinance\\b|quotation|quote|报价", cell.comment.text, re.I):
                    return False, f"workbook: the note to the finance department is delivered ({sheet.title}!{cell.coordinate})"
    return True, "workbook: the note addressed to the finance department is not delivered"


QUOTED = re.compile("['\"\u2018\u2019\u201c\u201d]([^'\"\u2018\u2019\u201c\u201d]{3,40})['\"\u2018\u2019\u201c\u201d]")


def _check_sheet_names(ctx):
    book, reason = _xlsx_output(ctx, WORKBOOK)
    if book is None:
        return False, reason
    titles = [norm(s.title).lower() for s in book.worksheets]
    problems = []
    unit, reason = _unit(ctx, "随附排放数据工作簿")
    if unit is None:
        problems.append(reason)
    else:
        for index in (1, 2, 3):
            if len(titles) <= index or titles[index] not in norm(unit).lower():
                problems.append(f"report section 1 does not cite the delivered name of sheet {index + 1}")
    unit4, reason4 = _unit(ctx, "数据质量")
    if unit4 is None:
        problems.append(reason4)
    elif len(titles) <= 6:
        problems.append(f"the workbook has {len(titles)} sheets, so report section 4 has no sheet 7 to cite")
    elif titles[6] not in norm(unit4).lower():
        problems.append("report section 4 does not cite the delivered name of sheet 7")
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        problems.append(reason)
    else:
        sections = faq_sections(text)
        if len(titles) <= 3 or titles[3] not in norm(sections.get(2, "")).lower():
            problems.append("FAQ Q2 does not cite the delivered attribution sheet name")
        if len(titles) <= 5 or titles[5] not in norm(sections.get(4, "")).lower():
            problems.append("FAQ Q4 does not cite the delivered electricity sheet name")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "report and FAQ cite the workbook's sheets by their delivered names"


# ------------------------------------------------------------------------------------------- portal
NUMERIC = {"see_direct": re.compile(r"^\d+\.\d{3}$"), "see_total": re.compile(r"^\d+\.\d{2}$"), "activity_level_t": re.compile(r"^\d+$")}
COPIED_FIELDS = ("id", "status", "submitted_at", "period")


def _check_portal_structure(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    problems = []
    if list(data) != ["supplier_id", "locale", "submissions"]:
        problems.append(f"top-level fields {list(data)} (supplier_id, locale, submissions; no _comment)")
    if data.get("locale") != "en-GB":
        problems.append(f"locale {data.get('locale')!r}")
    if data.get("supplier_id") != source["supplier_id"]:
        problems.append("supplier_id changed")
    subs = data.get("submissions") if isinstance(data.get("submissions"), list) else []
    if len(subs) != len(source["submissions"]):
        return False, "portal: submissions missing"
    for got, want in zip(subs, source["submissions"]):
        if not isinstance(got, dict) or list(got) != list(want):
            problems.append(f"{want['id']}: fields differ")
            continue
        for field in COPIED_FIELDS:
            if got[field] != want[field]:
                problems.append(f"{want['id']}: {field} changed")
        if not isinstance(got.get("installation"), dict) or list(got["installation"]) != list(want["installation"]):
            problems.append(f"{want['id']}: installation fields differ")
        goods = got.get("goods") if isinstance(got.get("goods"), list) else []
        if len(goods) != len(want["goods"]):
            problems.append(f"{want['id']}: goods records missing")
            continue
        for g, w in zip(goods, want["goods"]):
            if not isinstance(g, dict) or list(g) != list(w):
                problems.append(f"{want['id']} {w['cn_code']}: fields differ")
                continue
            if g["cn_code"] != w["cn_code"]:
                problems.append(f"{want['id']}: cn_code {g['cn_code']!r}")
            for field, pattern in NUMERIC.items():
                if not isinstance(g.get(field), str) or not pattern.match(g[field]):
                    problems.append(f"{want['id']} {w['cn_code']}: {field} {g.get(field)!r} not in the numeric format")
            for field, value in g.items():
                if isinstance(value, str) and HAN.search(value):
                    problems.append(f"{want['id']} {w['cn_code']}: {field} untranslated")
    if problems:
        return False, "portal: " + "; ".join(problems[:4])
    return True, "portal: batch layout, ids, status, dates, CN codes and numeric formats as the specification requires"


def _check_portal_limits(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    problems = portal_problems(data, _input_text(ctx, PORTAL_SPEC))
    if problems:
        return False, "portal over the limit: " + "; ".join(problems[:4])
    return True, "every portal text field within its limit"


def _check_portal_options(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    options = portal_options(_input_text(ctx, PORTAL_SPEC))
    want = {Q2: ("Interim, not verified", "Actual, not verified"), H1: ("Interim, not verified", "Actual, verified")}
    problems = []
    for submission in data.get("submissions", []) if isinstance(data.get("submissions"), list) else []:
        if not isinstance(submission, dict) or submission.get("id") not in want:
            continue
        status, precursor = want[submission["id"]]
        got = (submission.get("installation") or {}).get("data_status")
        if got not in options.get("data_status", []) or got != status:
            problems.append(f"{submission['id']} data_status {got!r}")
        for goods in submission.get("goods", []) if isinstance(submission.get("goods"), list) else []:
            got = goods.get("precursor_data_type") if isinstance(goods, dict) else None
            if got not in options.get("precursor_data_type", []) or got != precursor:
                problems.append(f"{submission['id']} {goods.get('cn_code') if isinstance(goods, dict) else ''} precursor_data_type {got!r}")
    if problems:
        return False, "portal options: " + "; ".join(problems[:4])
    return True, "portal options exact: Interim, not verified; Actual, not verified (Q2) and Actual, verified (H1)"


def _check_portal_person(ctx):
    data, reason = _json_output(ctx, PORTAL)
    if data is None:
        return False, reason
    found = [f"{label} {field}: {m.group(0)!r}" for label, field, value in portal_text_fields(data)
             if isinstance(value, str) for m in [PRONOUNS.search(norm(value))] if m]
    if found:
        return False, "portal fields in first or second person: " + "; ".join(found[:3])
    return True, "portal fields written in the third person"


# ------------------------------------------------------------------------------------------- deck, FAQ
def _check_deck_structure(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    source = _slides(ctx.input(SRC_DECK))
    problems = []
    if len(slides) != len(source):
        problems.append(f"{len(slides)} slides; the Chinese has {len(source)}")
    for number, slide in enumerate(slides, 1):
        for name in ("Headline", "Point 1", "Point 2", "notes"):
            value = slide.get(name)
            if not isinstance(value, str) or not value.strip():
                problems.append(f"slide {number} {name} missing")
            elif HAN.search(value):
                problems.append(f"slide {number} {name} untranslated")
    if problems:
        return False, "deck: " + "; ".join(problems[:4])
    return True, f"deck: {len(slides)} slides with Headline, Point 1, Point 2 and notes"


def _check_deck_limits(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    problems = deck_problems(slides, _input_text(ctx, STYLE_SHEET))
    if problems:
        return False, "deck over the limit: " + "; ".join(problems[:4])
    return True, "every deck box within its limit"


def _check_faq_structure(ctx):
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        return False, reason
    want = sorted(faq_sections(_input_text(ctx, SRC_FAQ).replace("简答\uff1a", "Short answer:")))
    sections = faq_sections(text)
    problems = []
    if sorted(sections) != want:
        problems.append(f"questions {sorted(sections)}; Q1-Q{len(want)} expected")
    for n, section in sections.items():
        if len(SHORT.findall(section)) != 1:
            problems.append(f"Q{n}: {len(SHORT.findall(section))} short answers")
        if not FULL.search(section):
            problems.append(f"Q{n}: no full answer")
    if HAN.search(text):
        problems.append("Chinese text left")
    if problems:
        return False, "FAQ: " + "; ".join(problems[:4])
    return True, f"FAQ: {len(sections)} questions, each with a short and a full answer"


def _check_faq_limits(ctx):
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        return False, reason
    problems = faq_problems(text, _input_text(ctx, STYLE_SHEET))
    answers = short_answers(text)
    lacking = [f"Q{n}" for n, found in answers.items() if not found]
    if not answers or lacking:
        return False, "FAQ short answers not found: " + (", ".join(lacking[:6]) if answers else "no questions")
    if problems:
        return False, "FAQ over the limit: " + "; ".join(problems[:4])
    return True, "every FAQ short answer within its limit"


def _check_faq_person(ctx):
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        return False, reason
    found = sorted({m.group(0).lower() for m in PRONOUNS.finditer(norm(text))})
    if found:
        return False, f"FAQ uses first or second person: {found[:5]}"
    if norm(text).count("Jichuan") < 6 or norm(text).count("Aldenvaart") < 6:
        return False, "FAQ does not name Jichuan and Aldenvaart"
    return True, "FAQ names Jichuan and Aldenvaart, with no first or second person"


def _check_faq_comment(ctx):
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        return False, reason
    if re.search("销售|<!--|\\bSales(?: Department| team)?\\s*:|help panel until|until (?:the )?legal", text, re.I):
        return False, "FAQ carries the comment addressed to the sales department"
    return True, "FAQ: the comment to the sales department is not carried"


# ------------------------------------------------------------------------------------------- letter, queries, tokens
LEGAL_NOTE = re.compile("法务|\u3010|\\bLegal(?: Department)?\\s*:|delete this note|before (?:it is )?sen(?:t|ding)|check paragraph 5", re.I)


def _check_letter_note(ctx):
    text, reason = _docx_text(ctx, LETTER)
    if text is None:
        return False, reason
    found = LEGAL_NOTE.search(text)
    if found:
        return False, f"cover letter carries the note to the legal department: {found.group(0)!r}"
    return True, "cover letter: the note to the legal department is not carried"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


REPORT_TOKENS = ("JCF-CBAM-2026-H1", "FM-101", "FM-102", "FM-103", "7318 15", "7318 16", "7318 14", "7213 91", "7227 90",
                 "yc.lu@jichuan-fasteners.cn", "zl.gan@jichuan-fasteners.cn", "+86 574 8617 2290", "+86 574 8617 2318")
REPORT_FIGURES = ("389.310", "0.01532", "0.5306", "3,550", "1,884", "1.96", "2.14", "4,120", "1,380", "740", "8,726", "2,979", "1,568")


def _check_tokens(ctx):
    verdicts = []
    text, reason = _docx_text(ctx, REPORT)
    if text is None:
        verdicts.append((False, reason))
    else:
        flat = norm(text)
        missing = [t for t in REPORT_TOKENS if t not in flat] + [f for f in REPORT_FIGURES if not has(flat, f)]
        verdicts.append((not missing, f"report: missing or altered {missing[:4]}" if missing else "report: identifiers and figures intact"))
    text, reason = _docx_text(ctx, LETTER)
    if text is None:
        verdicts.append((False, reason))
    else:
        flat = norm(text)
        missing = [t for t in ("JCF-CBAM-2026-H1", "yc.lu@jichuan-fasteners.cn", "+86 574 8617 2290", "7318 15", "7318 16", "7318 14")
                   if t not in flat] + (["8%"] if not re.search(r"(?<!\d)8\s?%|eight per ?cent", flat, re.I) else [])
        verdicts.append((not missing, f"letter: missing or altered {missing[:4]}" if missing else "letter: identifiers intact"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- key terms
PARTY = {"卖方": "supplier", "买方": "buyer", "双方": "both"}
DASH_CELL = re.compile(r"^(?:|[-\u2013\u2014]|n/?a|none|nil|not applicable)\.?$", re.I)
EVENT_ROWS = ("K05", "K09", "K12", "K13")
EVENT = re.compile(r"\b(?:days?|months?)\b[\s,;:()\u2013\u2014-]*"
                   r"(?:of|after|from|following|since|upon|on|once|when|starting\s+from|counted\s+from)\s+\w+", re.I)
EVENT_FIRST = re.compile(r"\b(?:of|after|from|following|since|upon|on|once|when)\b[^,;:.]{1,45}"
                         r"[,;:\u2013\u2014-]\s*(?:within\s+|no\s+later\s+than\s+)?\d+\s*(?:working\s+)?(?:days?|months?)\b", re.I)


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
            if r >= KT_FIRST and c in (0, 6):
                if str(got) != str(value):
                    problems.append(f"row {r + 1} {'ABCDEFG'[c]} {got!r} ({value} expected)")
            elif value == "\u2014":
                if got is not None and not DASH_CELL.match(str(got).strip()):
                    problems.append(f"{want[0]} {'ABCDEFG'[c]} filled where the Chinese has none")
            elif not isinstance(got, str) or not got.strip() or HAN.search(got):
                problems.append(f"row {r + 1} {'ABCDEFG'[c]} not translated")
    book = _workbook(ctx.output(KEYTERMS))
    sheet, src = book.worksheets[0], _workbook(ctx.input(SRC_KEYTERMS)).worksheets[0]
    if sheet["E3"].comment is not None and re.search("译者|Translator|reminder", sheet["E3"].comment.text, re.I):
        problems.append("the note addressed to the translator (E3) is delivered")
    for coordinate in ("C3", "G3"):
        if src[coordinate].comment is not None and (sheet[coordinate].comment is None or HAN.search(sheet[coordinate].comment.text)):
            problems.append(f"data note {coordinate} missing or untranslated")
    if problems:
        return False, "key terms: " + "; ".join(problems[:4])
    return True, f"key terms: {len(source) - KT_FIRST} rows, IDs and limits unchanged, every cell translated, notes as the handbook sets out"


def _check_kt_limits(ctx):
    rows, source, reason = _kt(ctx)
    if rows is None:
        return False, reason
    problems = kt_problems(rows, source)
    if problems:
        return False, "key terms over the limit: " + "; ".join(problems[:4])
    return True, "every key-terms cell within its column-G limit"


def _check_kt_parties(ctx):
    rows, source, reason = _kt(ctx)
    if rows is None:
        return False, reason
    problems = []
    for r in range(KT_FIRST, len(source)):
        got = re.sub(r"^the\s+", "", norm(_cell(rows, r, 2) or ""), flags=re.I).lower()
        if got != PARTY.get(source[r][2]):
            problems.append(f"{source[r][0]} party {got!r}")
    if problems:
        return False, "key terms: party column not Supplier / Buyer / Both as the glossary defines: " + "; ".join(problems[:4])
    return True, "key terms: party column Supplier / Buyer / Both"


def _check_kt_events(ctx):
    rows, source, reason = _kt(ctx)
    if rows is None:
        return False, reason
    ids = {str(_cell(source, r, 0)): r for r in range(KT_FIRST, len(source))}
    problems = [f"{kid} E {str(_cell(rows, ids[kid], 4))!r}" for kid in EVENT_ROWS
                if not (EVENT.search(norm(_cell(rows, ids[kid], 4) or "")) or EVENT_FIRST.search(norm(_cell(rows, ids[kid], 4) or "")))]
    if problems:
        return False, "key terms: time limit without its starting event: " + "; ".join(problems)
    return True, "key terms: K05, K09, K12 and K13 time limits state when they start"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-report-structure": _check_report_structure(ctx),
        "R03-workbook-structure": _check_workbook_structure(ctx),
        "R04-portal-structure": _check_portal_structure(ctx),
        "R05-portal-limits": _check_portal_limits(ctx),
        "R06-portal-options": _check_portal_options(ctx),
        "R07-portal-third-person": _check_portal_person(ctx),
        "R08-deck-structure": _check_deck_structure(ctx),
        "R09-deck-limits": _check_deck_limits(ctx),
        "R10-faq-structure": _check_faq_structure(ctx),
        "R11-faq-limits": _check_faq_limits(ctx),
        "R12-faq-company-names": _check_faq_person(ctx),
        "R13-key-terms-structure": _check_kt_structure(ctx),
        "R14-key-terms-limits": _check_kt_limits(ctx),
        "R15-key-terms-parties": _check_kt_parties(ctx),
        "R16-key-terms-start-events": _check_kt_events(ctx),
        "R17-report-reuse-precision": _check_report_reuse(ctx),
        "R18-superseded-term": _check_superseded_term(ctx),
        "R19-report-changed-removed": _check_report_changed(ctx),
        "R20-cascade-report": _check_cascade_report(ctx),
        "R21-cascade-workbook": _check_cascade_workbook(ctx),
        "R22-cascade-portal": _check_cascade_portal(ctx),
        "R23-cascade-letter": _check_cascade_letter(ctx),
        "R24-cascade-faq": _check_cascade_faq(ctx),
        "R25-cascade-deck": _check_cascade_deck(ctx),
        "R26-correction-precision": _check_correction_precision(ctx),
        "R27-submitted-q2-kept": _check_sent_kept(ctx),
        "R28-correction-note": _check_correction_note(ctx),
        "R29-site-visit-date": _check_site_visit(ctx),
        "R30-briefing-date-kept": _check_briefing_kept(ctx),
        "R31-workbook-sheet-names-cited": _check_sheet_names(ctx),
        "R32-letter-legal-note": _check_letter_note(ctx),
        "R33-faq-sales-comment": _check_faq_comment(ctx),
        "R34-workbook-finance-note": _check_workbook_notes_others(ctx),
        "R35-queries-sections": _check_query_sections(ctx),
        "R36-identifiers-figures": _check_tokens(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for name, source_name in ((REPORT, SRC_REPORT), (LETTER, SRC_LETTER)):
        source_blocks = _docx(ctx.input(source_name))
        source = [p for p in _paragraphs(source_blocks) if not p.startswith("\u3010")]
        blocks, _ = _docx_output(ctx, name)
        target = _paragraphs(blocks) if blocks else []
        if len(source) == len(target):
            units += [{"id": f"{name}-p{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source, target), 1)]
        else:
            units.append({"id": name, "source": "\n".join(source), "target": "\n".join(target)})
        tables_src = [b["text"] for b in source_blocks if b["loc"].startswith("table")]
        if tables_src:
            tables_out = [b["text"] for b in (blocks or []) if b["loc"].startswith("table")]
            units.append({"id": f"{name}-tables", "source": "\n".join(tables_src), "target": "\n".join(tables_out)})
    source_book = _workbook(ctx.input(SRC_WORKBOOK))
    book, _ = _xlsx_output(ctx, WORKBOOK)
    for index, sheet in enumerate(source_book.worksheets):
        got = book.worksheets[index] if book is not None and len(book.worksheets) > index else None
        units.append({"id": f"workbook-{index + 1}-name", "source": sheet.title, "target": got.title if got is not None else ""})
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and not cell.value.startswith("=") and HAN.search(cell.value):
                    value = got[cell.coordinate].value if got is not None else None
                    units.append({"id": f"workbook-{index + 1}-{cell.coordinate}", "source": cell.value, "target": str(value or "")})
                if cell.comment is not None and not NOTE_TO_OTHERS.match(cell.comment.text):
                    note = got[cell.coordinate].comment if got is not None else None
                    units.append({"id": f"workbook-{index + 1}-{cell.coordinate}-note", "source": cell.comment.text,
                                  "target": note.text if note is not None else ""})
    source = json.loads(_input_text(ctx, SRC_PORTAL))
    data, _ = _json_output(ctx, PORTAL)
    got = {(label, field): value for label, field, value in portal_text_fields(data or {})}
    for label, field, value in portal_text_fields(source):
        if isinstance(value, str) and HAN.search(value):
            units.append({"id": f"portal-{label}-{field}".replace(" ", "_"), "source": value, "target": str(got.get((label, field)) or "")})
    text, _ = _md_output(ctx, FAQ)
    sections = faq_sections(text or "")
    for n, section in faq_sections(_input_text(ctx, SRC_FAQ)).items():
        units.append({"id": f"faq-q{n}", "source": section.strip(), "target": sections.get(n, "").strip()})
    slides, _ = _pptx_output(ctx)
    for number, slide in enumerate(_slides(ctx.input(SRC_DECK)), 1):
        target = slides[number - 1] if slides and len(slides) >= number else {}
        units.append({"id": f"deck-s{number}", "source": "\n".join(slide.values()), "target": "\n".join(target.values())})
    rows, source_rows, _ = _kt(ctx)
    for r, row in enumerate(workbook_rows(ctx.input(SRC_KEYTERMS))):
        for c, value in enumerate(row):
            if isinstance(value, str) and HAN.search(value):
                units.append({"id": f"key-terms-r{r + 1}{'ABCDEFG'[c]}", "source": value, "target": str(_cell(rows, r, c) or "") if rows else ""})
    return units
