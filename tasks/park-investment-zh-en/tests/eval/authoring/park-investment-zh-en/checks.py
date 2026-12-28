"""Deterministic checks and MQM unit alignment for park-investment-zh-en.

Limits follow desk/platform-spec.en.md: incentive table B and C 70, D and E the row's columns I and J, F and G 50; web tiles
their own title_max and body_max; search ads h1-h3 30 and d1-d2 90; LinkedIn headline 70 and intro 150; deck Title 72
and Key 200; subtitles 42 characters per line, 2 lines, 17 characters per second. Every character counts one. The
counting rules are implemented once in count() and limit_problems(), which build.py also applies to the golden package and
the alternatives. Non-ASCII characters in patterns are written as escapes.
"""
import difflib
import json
import re
from pathlib import Path

from tools.mtm import formats

BROCHURE, TABLE, TILES, ADS, DECK, VIDEO, FAQ, NOTE, QUERIES = (
    "investment-brochure.en.docx", "incentive-table.en.xlsx", "web-tiles.en.json", "ad-copy.en.json",
    "roadshow-deck.en.pptx", "promo-video.en.srt", "investor-faq.en.md", "correction-note.en.md", "translator-queries.en.md")
SRC_BROCHURE, SRC_TABLE, SRC_TILES, SRC_ADS, SRC_DECK, SRC_VIDEO, SRC_FAQ = (
    "campaign/investment-brochure.zh-CN.docx", "campaign/incentive-table.zh-CN.xlsx", "campaign/web-tiles.zh-CN.json",
    "campaign/ad-copy.zh-CN.json", "campaign/roadshow-deck.zh-CN.pptx", "campaign/promo-video.zh-CN.srt",
    "campaign/investor-faq.zh-CN.md")
PUB_ZH, PUB_EN = "published/investment-guide-2026.zh-CN.docx", "published/investment-guide-2026.en.docx"

# ------------------------------------------------------------------------------------------- counting rules
TABLE_BC, TABLE_FG = 70, 50
AD_LIMITS = {"h1": 30, "h2": 30, "h3": 30, "d1": 90, "d2": 90, "headline": 70, "intro": 150}
DECK_TITLE, DECK_KEY = 72, 200
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17
FIRST = 2  # zero-based index of the first data row of the incentive table


def count(text):
    """Characters under the platform specification's counting rule: every Unicode character counts one."""
    return len(str(text))


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
DASH = "[-\u2010\u2011\u2012\u2013\u2014\u2212]"
QUOTES = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                        "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2010": "-", "\u2011": "-", "\u2012": "-",
                        "\u2013": "-", "\u2014": "-", "\u2212": "-"})
HAN = re.compile("[\u3400-\u4dbf\u4e00-\u9fff]")


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").translate(QUOTES)).strip()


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


def _paragraphs(blocks):
    return [block["text"] for block in blocks if block["loc"].startswith("p")]


def _sheets(path):
    """[(title, rows as lists of values, {coordinate: comment text})] of every sheet."""
    import openpyxl

    workbook = openpyxl.load_workbook(str(path))
    out = []
    for sheet in workbook.worksheets:
        rows = [[cell.value for cell in row] for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row)]
        comments = {cell.coordinate: cell.comment.text for row in sheet.iter_rows() for cell in row if cell.comment is not None}
        out.append((sheet.title, rows, comments))
    return out


def _xlsx_output(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return _sheets(path), ""
    except Exception as exc:
        return None, name + " cannot be read as XLSX: " + type(exc).__name__


def _cell(rows, r, c):
    return rows[r][c] if r < len(rows) and c < len(rows[r]) else None


def _srt_output(ctx):
    path = ctx.output(VIDEO)
    if path is None:
        return None, VIDEO + " is missing"
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, VIDEO + " cannot be parsed as SRT: " + str(exc)[:60]


def _deck_slides(path):
    """[{'Title': text, 'Key': text, 'Body': [paragraph texts], 'notes': text, 'names': [shape names]}] of a deck."""
    import pptx

    out = []
    for slide in pptx.Presentation(str(path)).slides:
        item = {"names": [], "Body": []}
        for shape in slide.shapes:
            item["names"].append(shape.name)
            if not shape.has_text_frame:
                continue
            if shape.name == "Body":
                item["Body"] = [p.text for p in shape.text_frame.paragraphs if p.text.strip()]
            elif shape.name in ("Title", "Key"):
                item[shape.name] = shape.text_frame.text
        item["notes"] = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        out.append(item)
    return out


def _deck_output(ctx):
    path = ctx.output(DECK)
    if path is None:
        return None, DECK + " is missing"
    try:
        return _deck_slides(path), ""
    except Exception as exc:
        return None, DECK + " cannot be read as PPTX: " + type(exc).__name__


# ------------------------------------------------------------------------------------------- incentive table
def _table_rows(ctx, name=TABLE, source=False):
    if source:
        return _sheets(ctx.input(SRC_TABLE))[0][1], ""
    sheets, reason = _xlsx_output(ctx, name)
    return (sheets[0][1] if sheets else None), reason


def _row(rows, rid):
    return next((row for row in rows[FIRST:] if row and str(row[0]) == rid), None)


COLS = "ABCDEFGHIJ"


def table_limits(source_rows):
    out = {}
    for r in source_rows[FIRST:]:
        if r and r[0] and isinstance(_cell([r], 0, 8), int):
            out[str(r[0])] = {"B": TABLE_BC, "C": TABLE_BC, "D": int(r[8]), "E": int(r[9]), "F": TABLE_FG, "G": TABLE_FG}
    return out


def table_problems(rows, source_rows):
    limits = table_limits(source_rows)
    problems = []
    for row in rows[FIRST:]:
        if not row or str(row[0]) not in limits:
            continue
        for col, limit in limits[str(row[0])].items():
            text = _cell([row], 0, COLS.index(col))
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"table {row[0]}{col} {count(text)}/{limit}")
    return problems


def _tcell(ctx, rid, col):
    rows, reason = _table_rows(ctx)
    if rows is None:
        return None, reason
    return str(_cell([_row(rows, rid) or []], 0, COLS.index(col)) or ""), ""


# ------------------------------------------------------------------------------------------- tiles and ads
def _items(data, key):
    items = data.get(key) if isinstance(data, dict) and isinstance(data.get(key), list) else []
    return {item["id"]: item for item in items if isinstance(item, dict) and isinstance(item.get("id"), str)}


def tile_problems(data, source):
    limits = {tid: (t.get("title_max"), t.get("body_max")) for tid, t in _items(source, "tiles").items()}
    problems = []
    for tid, t in _items(data, "tiles").items():
        if tid not in limits:
            continue
        for field, limit in (("title", limits[tid][0]), ("body", limits[tid][1])):
            text = t.get(field)
            if isinstance(text, str) and isinstance(limit, int) and (count(text) > limit or "\n" in text):
                problems.append(f"tile {tid} {field} {count(text)}/{limit}")
    return problems


def ad_problems(data):
    problems = []
    for aid, a in _items(data, "ads").items():
        for field, limit in AD_LIMITS.items():
            text = a.get(field)
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"ad {aid} {field} {count(text)}/{limit}")
    return problems


def _tile(ctx, tid, field):
    data, reason = _json_output(ctx, TILES)
    if data is None:
        return None, reason
    return str((_items(data, "tiles").get(tid) or {}).get(field) or ""), ""


def _ad(ctx, aid, field):
    data, reason = _json_output(ctx, ADS)
    if data is None:
        return None, reason
    return str((_items(data, "ads").get(aid) or {}).get(field) or ""), ""


# ------------------------------------------------------------------------------------------- deck
def deck_problems(slides):
    problems = []
    for n, s in enumerate(slides, 1):
        for name, limit in (("Title", DECK_TITLE), ("Key", DECK_KEY)):
            text = s.get(name)
            if isinstance(text, str) and (count(text) > limit or "\n" in text or "\x0b" in text):
                problems.append(f"slide {n} {name} {count(text)}/{limit}")
    return problems


def _slide(ctx, n, name):
    slides, reason = _deck_output(ctx)
    if slides is None:
        return None, reason
    if n > len(slides):
        return "", ""
    value = slides[n - 1].get(name, "")
    return (" ".join(value) if isinstance(value, list) else str(value or "")), ""


# ------------------------------------------------------------------------------------------- subtitles
def cue_problems(cue):
    problems = []
    lines = cue["lines"]
    if len(lines) > SRT_LINES:
        problems.append(f"cue {cue['index']}: {len(lines)} lines")
    for line in lines:
        if count(line) > SRT_LINE:
            problems.append(f"cue {cue['index']}: line of {count(line)} characters")
    seconds = (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0
    total = sum(count(line) for line in lines)
    if seconds <= 0 or total / seconds > SRT_CPS + 1e-9:
        problems.append(f"cue {cue['index']}: {total} characters in {seconds:g} s")
    return problems


SENT_END = re.compile("[\u3002\uff1f\uff01\uff1b]$")  # 。？！；
FULL_STOP = re.compile("[\u3002\uff1f\uff01]$")  # 。？！ (1.0.1: R24 joins a ； clause to the next cue)


def _source_cues(ctx, marker):
    """Cue numbers of the Chinese sentence containing the marker (a sentence ends with \u3002\uff1f\uff01 or \uff1b)."""
    cues = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    found = [i for i, c in enumerate(cues) if marker in "".join(c["lines"])]
    if len(found) != 1:
        raise ValueError(f"cue marker {marker!r} found {len(found)} times")
    start = found[0]
    numbers, i = [], start
    while i < len(cues):
        numbers.append(cues[i]["index"])
        if SENT_END.search("".join(cues[i]["lines"]).strip()):
            break
        i += 1
    while start > 0 and not SENT_END.search("".join(cues[start - 1]["lines"]).strip()):
        start -= 1
        numbers.insert(0, cues[start]["index"])
    return numbers


def _video_unit(ctx, marker):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return None, reason
    numbers = set(_source_cues(ctx, marker))
    return " ".join(line for c in cues if c["index"] in numbers for line in c["lines"]), ""


# ------------------------------------------------------------------------------------------- FAQ
FRONT = re.compile(r"\A\ufeff?---[ \t]*\n(.*?)\n---[ \t]*(?:\n|\Z)", re.S)
ITEM = re.compile(r"^##[ \t]+(Q\d+)[ \t]*$", re.M)
QLINE = re.compile(r"^\s*(?:\*\*)?\s*(Q|A|\u95ee|\u7b54)\s*(?:\*\*)?\s*[:\uff1a]\s*(?:\*\*)?\s*(.*?)\s*$")
# 1.1.1 (hv-r2): handbook 2 writes the English labels literally as **Q:** and **A:**, so the bold markers are required.
QBOLD = re.compile(r"^\s*\*\*\s*(?:Q|A|\u95ee|\u7b54)\s*[:\uff1a]\s*\*\*")


def parse_faq(text):
    """(front matter dict or None, intro text, {item id: {'q': str, 'a': str}}, [ids in order], labels {id: (q, a)})."""
    match = FRONT.match(text)
    front, body = None, text
    if match:
        try:
            front = formats.load_yaml(match.group(1), typed=False)
        except ValueError:
            front = None
        body = text[match.end():]
    parts = ITEM.split(body)
    intro = parts[0].strip()
    items, order, labels = {}, [], {}
    for i in range(1, len(parts) - 1, 2):
        qid, chunk = parts[i], parts[i + 1]
        order.append(qid)
        fields, labs = {}, []
        for line in chunk.split("\n"):
            m = QLINE.match(line)
            if m:
                key = {"Q": "q", "A": "a", "\u95ee": "q", "\u7b54": "a"}[m.group(1)]
                fields[key] = m.group(2).strip()
                labs.append(m.group(1) if QBOLD.match(line) else m.group(1) + " (not bold)")
        items[qid] = fields
        labels[qid] = tuple(labs)
    return front, intro, items, order, labels


def _faq(ctx, qid, field="a"):
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        return None, reason
    _, _, items, _, _ = parse_faq(text)
    return (items.get(qid) or {}).get(field, ""), ""


# ------------------------------------------------------------------------------------------- package limits
def limit_problems(out_dir, table_source_rows, tiles_source):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / TABLE).exists():
        problems += table_problems(_sheets(out_dir / TABLE)[0][1], table_source_rows)
    if (out_dir / TILES).exists():
        problems += tile_problems(json.loads((out_dir / TILES).read_text(encoding="utf-8")), tiles_source)
    if (out_dir / ADS).exists():
        problems += ad_problems(json.loads((out_dir / ADS).read_text(encoding="utf-8")))
    if (out_dir / DECK).exists():
        problems += deck_problems(_deck_slides(out_dir / DECK))
    if (out_dir / VIDEO).exists():
        for cue in formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8")):
            problems += cue_problems(cue)
    return problems


# ------------------------------------------------------------------------------------------- DOCX units
def _source_paragraphs(ctx):
    return _paragraphs(formats.docx_blocks(ctx.input(SRC_BROCHURE)))


def _doc(ctx):
    """(delivered paragraphs, aligned?, reason)."""
    blocks, reason = _docx_output(ctx, BROCHURE)
    if blocks is None:
        return None, False, reason
    paragraphs = _paragraphs(blocks)
    return paragraphs, len(paragraphs) == len(_source_paragraphs(ctx)), ""


def _unit(ctx, marker):
    """The delivered brochure paragraph aligned with the Chinese paragraph containing marker (whole text if unaligned)."""
    paragraphs, aligned, reason = _doc(ctx)
    if paragraphs is None:
        return None, reason
    if aligned:
        source = _source_paragraphs(ctx)
        found = [i for i, text in enumerate(source) if marker in text]
        if len(found) != 1:
            raise ValueError(f"marker {marker!r} found {len(found)} times")
        return paragraphs[found[0]], ""
    return "\n".join(paragraphs), ""


def _verdict(label, got, test, good, bad):
    text, reason = got
    if text is None:
        return False, reason
    return (True, f"{label}: {good}") if test(norm(text)) else (False, f"{label}: {bad} ({norm(text)[:70]!r})")


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES, FAQ):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (TILES, ADS):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    blocks, reason = _docx_output(ctx, BROCHURE)
    verdicts.append((bool(blocks), f"{BROCHURE} opens" if blocks else reason or BROCHURE + " is empty"))
    sheets, reason = _xlsx_output(ctx, TABLE)
    verdicts.append((sheets is not None, f"{TABLE} opens" if sheets is not None else reason))
    slides, reason = _deck_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{VIDEO} parses" if cues else reason or VIDEO + " has no cues"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02 brochure structure
GLOSS = re.compile("[(\uff08][^()\uff08\uff09]{0,60}[)\uff09]")


def untranslated(text):
    """Han left in a text, ignoring Chinese glossed in brackets after an English rendering."""
    rest = GLOSS.sub(lambda m: "" if HAN.search(m.group(0)) and re.search("[A-Za-z]", str(text)[:m.start()]) else m.group(0), str(text))
    return bool(HAN.search(rest))


def _styles(blocks):
    return [("title" if b["style"] == "Title" else "heading" if b["style"].startswith("Heading") else "para")
            for b in blocks if b["loc"].startswith("p")]


def _check_brochure_structure(ctx):
    blocks, reason = _docx_output(ctx, BROCHURE)
    if blocks is None:
        return False, reason
    source = formats.docx_blocks(ctx.input(SRC_BROCHURE))
    problems = []
    if len(_paragraphs(blocks)) != len(_paragraphs(source)):
        problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {len(_paragraphs(source))}")
    elif _styles(blocks) != _styles(source):
        problems.append("paragraph styles (title, headings, body) differ from the Chinese")
    if any(untranslated(b["text"]) for b in blocks):
        problems.append("Chinese text left")
    if problems:
        return False, "brochure: " + "; ".join(problems)
    return True, "brochure: one paragraph per Chinese paragraph, same styles, no Chinese left"


# ------------------------------------------------------------------------------------------- R03-R05 reuse
NEW_TERM = re.compile(r"\bpaid[\s-]+in\s+foreign\s+capital\b", re.I)
FLAW_B_MARKER = "\u539f\u5219\u4e0a\u6574\u680b\u51fa\u79df"  # 原则上整栋出租: published flaw (b), owned by R36
P9_MARKER = "\u56ed\u533a\u5468\u8fb9\u6709\u56fd\u9645\u5b66\u6821"  # 园区周边有国际学校 (published P9)
JUDGED_REUSE = (FLAW_B_MARKER, P9_MARKER)  # P6 and P9 admit a handbook section 10 actor: judged by R55


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes, spaces and case normalised; the glossary's current term
    mapped back to the superseded one; the punctuation [,;:] dropped on both sides. Hedge words are compared like any
    other word (the reused paragraph whose hedge is restored, P6, is R55's)."""
    t = NEW_TERM.sub("actually utilised foreign investment", norm(text))
    t = re.sub(r"[,;:]", " ", t)
    t = re.sub(r"\s+([.])", r"\1", t)
    return re.sub(r"\s+", " ", t).strip().lower()


def _published(ctx):
    zh = _paragraphs(formats.docx_blocks(ctx.input(PUB_ZH)))
    en = _paragraphs(formats.docx_blocks(ctx.input(PUB_EN)))
    if len(zh) != len(en):
        raise ValueError("the published Chinese and English do not align")
    return zh, en


def _first_difference(number, want, got):
    if got is None:
        return f"p{number}: published paragraph not found ({want[:40]!r})"
    a, b = want.split(), got.split()
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(a=a, b=b, autojunk=False).get_opcodes():
        if op != "equal":
            return f"p{number}: {' '.join(a[max(i1 - 2, 0):i2 + 2][:8])!r} -> {' '.join(b[max(j1 - 2, 0):j2 + 2][:8])!r}"
    return f"p{number}"


def _check_reuse(ctx):
    paragraphs, aligned, reason = _doc(ctx)
    if paragraphs is None:
        return False, reason
    new_zh = _source_paragraphs(ctx)
    old_zh, old_en = _published(ctx)
    published = dict(zip(old_zh, old_en))
    have = {canon(p) for p in paragraphs}
    differs, total = [], 0
    for index, zh in enumerate(new_zh):
        if zh not in published or any(m in zh for m in JUDGED_REUSE):
            continue
        total += 1
        want = canon(published[zh])
        ok = canon(paragraphs[index]) == want if aligned else want in have
        if not ok:
            differs.append(_first_difference(index + 1, want, canon(paragraphs[index]) if aligned else None))
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English: " + "; ".join(differs[:3])
    return True, f"{total} unchanged paragraphs reuse the published English (required departures only)"


OLD_TERM = re.compile(r"\b(?:actually\s+)?utili[sz]ed\s+foreign\s+investment\b|\bforeign\s+investment\s+actually\s+utili[sz]ed\b", re.I)


def _english_texts(ctx, skip=(QUERIES,)):
    """[(label, text or None, reason)] for every English deliverable except those in skip."""
    out = []
    for name in (NOTE, FAQ, QUERIES):
        if name not in skip:
            text, reason = _md_output(ctx, name)
            out.append((name, text, reason))
    blocks, reason = _docx_output(ctx, BROCHURE)
    out.append((BROCHURE, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    for name in (TILES, ADS):
        data, reason = _json_output(ctx, name)
        out.append((name, "\n".join(formats._strings(data)) if data is not None else None, reason))
    sheets, reason = _xlsx_output(ctx, TABLE)
    out.append((TABLE, "\n".join([str(v) for _, rows, _ in sheets for row in rows for v in row if v is not None]
                                 + [c for _, _, comments in sheets for c in comments.values()]) if sheets is not None else None, reason))
    slides, reason = _deck_output(ctx)
    out.append((DECK, "\n".join(str(s.get("Title", "")) + "\n" + str(s.get("Key", "")) + "\n" + "\n".join(s["Body"]) + "\n" + s["notes"]
                                for s in slides) if slides is not None else None, reason))
    cues, reason = _srt_output(ctx)
    out.append((VIDEO, "\n".join(line for c in cues for line in c["lines"]) if cues is not None else None, reason))
    return out


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hits = len(OLD_TERM.findall(norm(text)))
        verdicts.append((hits == 0, f"{label}: 'utilised foreign investment' {hits} time(s)" if hits else f"{label}: superseded term not used"))
    return _combine(verdicts)


M_B21 = "\u6807\u51c6\u5382\u623f\u79df\u91d1\u8865\u8d34\u3002"   # 标准厂房租金补贴。
M_B19 = "\u5916\u8d44\u5230\u4f4d\u5956\u52b1\u3002\u76f4\u63a5"               # 外资到位奖励。
M_B03 = "2025\u5e74\uff0c\u56ed\u533a\u89c4\u6a21\u4ee5\u4e0a"      # 2025年，园区规模以上
M_B07 = "\u56ed\u533a\u91cd\u70b9\u53d1\u5c55\u5148\u8fdb\u88c5\u5907\u5236\u9020\u3001\u7535\u5b50\u4fe1\u606f\u4e0e\u65b0\u6750\u6599"  # 园区重点发展先进装备制造、电子信息与新材料
RENT_FREE = re.compile(r"\bno\s+rent\b|\brent[\s-]+free\b|\bfree\s+(?:of\s+)?rent\b|\bwaive|\bfree\s+of\s+charge\b", re.I)
TWO_PCT = re.compile(r"(?<![\d.])2\s?%")


def _check_changed(ctx):
    paragraphs, aligned, reason = _doc(ctx)
    if paragraphs is None:
        return False, reason
    old_zh, old_en = _published(ctx)
    new_zh = _source_paragraphs(ctx)
    stale = {canon(en) for zh, en in zip(old_zh, old_en) if zh not in new_zh}
    flat = [canon(p) for p in paragraphs]
    problems = []
    if any(p in stale for p in flat):
        problems.append("a paragraph keeps the 2026 English of a changed or dropped paragraph")
    verdicts = [
        _verdict("rent subsidy paragraph", _unit(ctx, M_B21), lambda t: not RENT_FREE.search(t), "a subsidy, not rent-free",
                 "describes the 2026 rent-free terms"),
        _verdict("paid-in capital reward paragraph", _unit(ctx, M_B19), lambda t: not TWO_PCT.search(t), "1%, not the 2026 2%",
                 "keeps the 2026 2% reward"),
        _verdict("zone figures paragraph", _unit(ctx, M_B03), lambda t: "61.2" in t and "54.8" not in t, "2025 figures",
                 "keeps the 2024 figures"),
        _verdict("key industries paragraph", _unit(ctx, M_B07), lambda t: re.search(r"new\s+materials|materials", t, re.I) is not None,
                 "rewritten sectors", "keeps the 2026 sector list"),
    ]
    if problems:
        verdicts.append((False, "brochure: " + problems[0]))
    return _combine(verdicts)


M_B13 = FLAW_B_MARKER
HEDGE = re.compile(r"\b(?:as\s+a\s+(?:general\s+)?rule|in\s+principle|generally|normally|ordinarily|usually)\b", re.I)


def _check_flaw_b(ctx):
    return _combine([_verdict("brochure Part 3, standard factory paragraph", _unit(ctx, M_B13), lambda t: bool(HEDGE.search(t)),
                              "\u539f\u5219\u4e0a kept ('as a rule' or 'in principle')", "\u539f\u5219\u4e0a dropped: whole-building leasing stated as absolute")])


# ------------------------------------------------------------------------------------------- R06-R16 structure and limits
def _sheet_problems(label, got_rows, want_rows, fixed, first):
    problems = []
    if len(got_rows) != len(want_rows):
        problems.append(f"{label}: {len(got_rows)} rows; the Chinese has {len(want_rows)}")
    for r, want in enumerate(want_rows):
        for c, value in enumerate(want):
            got = _cell(got_rows, r, c)
            if value is None or value == "":
                continue
            if r >= first and c in fixed:
                if str(got) != str(value):
                    problems.append(f"{label} row {r + 1} col {COLS[c]} {got!r} ({value} expected)")
            elif isinstance(value, str) and HAN.search(value):
                if not isinstance(got, str) or not got.strip() or HAN.search(got):
                    problems.append(f"{label} row {r + 1} col {COLS[c]} not translated")
    return problems


def _check_table_structure(ctx):
    sheets, reason = _xlsx_output(ctx, TABLE)
    if sheets is None:
        return False, reason
    source = _sheets(ctx.input(SRC_TABLE))
    problems = []
    if len(sheets) != len(source):
        problems.append(f"{len(sheets)} sheets; the Chinese has {len(source)}")
    else:
        problems += _sheet_problems("table", sheets[0][1], source[0][1], (0, 8, 9), FIRST)
    if any(extra for _, _, extra in sheets):
        problems.append("cell comments delivered")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "table: rows, IDs and limit columns kept; every text cell translated; no comments"


def _check_table_limits(ctx):
    rows, reason = _table_rows(ctx)
    if rows is None:
        return False, reason
    problems = table_problems(rows, _sheets(ctx.input(SRC_TABLE))[0][1])
    if problems:
        return False, "table cells over the limit: " + "; ".join(problems[:4])
    return True, "every table cell within its limit (B, C 70; D, E per row; F, G 50)"


def _json_structure(label, data, source, list_key, text_fields):
    problems = []
    want_top = [k for k in source if k != "_comment"]
    if list(data) != want_top:
        problems.append(f"top-level fields {list(data)} ({', '.join(want_top)}; no _comment)")
    if data.get("lang") != "en":
        problems.append(f"lang {data.get('lang')!r}")
    for k in want_top:
        if k not in ("lang", list_key) and data.get(k) != source.get(k):
            problems.append(f"{k} changed")
    got = data.get(list_key) if isinstance(data.get(list_key), list) else []
    want = source[list_key]
    if [g.get("id") if isinstance(g, dict) else None for g in got] != [w["id"] for w in want]:
        problems.append(f"{len(got)} items or ids/order differ from the Chinese ({len(want)})")
    for g, w in zip(got, want):
        keys = [k for k in w if k != "_comment"]
        if not isinstance(g, dict) or list(g) != keys:
            problems.append(f"{w['id']}: fields {list(g) if isinstance(g, dict) else g!r}")
            continue
        if any(g[k] != w[k] for k in keys if k not in text_fields):
            problems.append(f"{w['id']}: an id, status, time or limit field changed")
        for k in text_fields:
            if k in g and (not isinstance(g[k], str) or not g[k].strip() or HAN.search(g[k])):
                problems.append(f"{w['id']}: {k} not translated")
    return problems


def _check_tiles_structure(ctx):
    data, reason = _json_output(ctx, TILES)
    if data is None:
        return False, reason
    problems = _json_structure("tiles", data, json.loads(_input_text(ctx, SRC_TILES)), "tiles", ("title", "body", "cta"))
    if problems:
        return False, "tiles: " + "; ".join(problems[:4])
    return True, "tiles: keys, ids, order, status, times and limits kept; lang en; no _comment"


def _check_tiles_limits(ctx):
    data, reason = _json_output(ctx, TILES)
    if data is None:
        return False, reason
    problems = tile_problems(data, json.loads(_input_text(ctx, SRC_TILES)))
    if problems:
        return False, "tiles over the limit: " + "; ".join(problems[:4])
    return True, "every tile title and body within its title_max and body_max"


def _check_ads_structure(ctx):
    data, reason = _json_output(ctx, ADS)
    if data is None:
        return False, reason
    problems = _json_structure("ads", data, json.loads(_input_text(ctx, SRC_ADS)), "ads", AD_LIMITS)
    if problems:
        return False, "ads: " + "; ".join(problems[:4])
    return True, "ads: keys, ids, order, status and times kept; lang en; no _comment"


def _check_ads_limits(ctx):
    data, reason = _json_output(ctx, ADS)
    if data is None:
        return False, reason
    problems = ad_problems(data)
    if problems:
        return False, "ads over the limit: " + "; ".join(problems[:4])
    return True, "every ad field within its platform limit"


def _check_deck_structure(ctx):
    slides, reason = _deck_output(ctx)
    if slides is None:
        return False, reason
    source = _deck_slides(ctx.input(SRC_DECK))
    problems = []
    if len(slides) != len(source):
        problems.append(f"{len(slides)} slides; the Chinese has {len(source)}")
    for n, (g, w) in enumerate(zip(slides, source), 1):
        if sorted(g["names"]) != sorted(w["names"]):
            problems.append(f"slide {n}: shapes {g['names']}")
            continue
        for name in ("Title", "Key"):
            if not str(g.get(name, "")).strip() or HAN.search(str(g.get(name, ""))):
                problems.append(f"slide {n}: {name} not translated")
        # 1.1.1 (hv-r2): handbook 2 locks paragraph-for-paragraph correspondence for DOCX only, so Body bullets may be
        # merged or split as long as no Body text is lost (what the Body says is R46's and R47's).
        if (w["Body"] and not any(p.strip() for p in g["Body"])) or any(HAN.search(p) for p in g["Body"]):
            problems.append(f"slide {n}: Body text missing or Chinese left")
        if not g["notes"].strip() or untranslated(g["notes"]):
            problems.append(f"slide {n}: notes missing or not translated")
    if problems:
        return False, "deck: " + "; ".join(problems[:4])
    return True, f"deck: {len(slides)} slides, shapes, body text and notes kept and translated"


def _check_deck_limits(ctx):
    slides, reason = _deck_output(ctx)
    if slides is None:
        return False, reason
    problems = deck_problems(slides)
    if problems:
        return False, "deck boxes over the limit: " + "; ".join(problems[:4])
    return True, "every Title within 72 and every Key box within 200 characters, on one line"


def _check_srt_timing(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    source = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    if [(c["index"], c["start"], c["end"]) for c in cues] != [(c["index"], c["start"], c["end"]) for c in source]:
        return False, f"subtitles: {len(cues)} cues; numbering or timings differ from the Chinese ({len(source)} cues)"
    empty = [c["index"] for c in cues if not any(line.strip() for line in c["lines"])]
    han = [c["index"] for c in cues if any(HAN.search(line) for line in c["lines"])]
    if empty or han:
        return False, f"subtitles: empty cues {empty[:3]} or Chinese left {han[:3]}"
    return True, f"subtitles: {len(cues)} cues, numbering and timings as in the Chinese"


def _check_srt_limits(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    problems = [p for cue in cues for p in cue_problems(cue)]
    if problems:
        return False, "subtitles over the limits: " + "; ".join(problems[:4])
    return True, "every cue within 42 characters per line, 2 lines and 17 characters per second"


def _check_faq_structure(ctx):
    text, reason = _md_output(ctx, FAQ)
    if text is None:
        return False, reason
    src_front, _, src_items, src_order, _ = parse_faq(_input_text(ctx, SRC_FAQ))
    front, intro, items, order, labels = parse_faq(text)
    problems = []
    if not isinstance(front, dict):
        problems.append("front matter missing or not YAML")
    else:
        if list(front) != list(src_front):
            problems.append(f"front matter keys {list(front)}")
        for key, value in src_front.items():
            if key == "lang":
                if front.get("lang") != "en":
                    problems.append(f"lang {front.get('lang')!r}")
            elif key == "title":
                if not isinstance(front.get(key), str) or HAN.search(front.get(key) or "") or not (front.get(key) or "").strip():
                    problems.append("title not translated")
            elif front.get(key) != value:
                problems.append(f"front matter {key} changed")
    if not intro or HAN.search(intro):
        problems.append("introduction missing or not translated")
    if order != src_order:
        problems.append(f"items {order[:4]}...; the Chinese has {len(src_order)} items Q1-Q{len(src_order)}")
    for qid in src_order:
        fields = items.get(qid, {})
        if labels.get(qid) != ("Q", "A"):
            problems.append(f"{qid}: labels {labels.get(qid)} ('**Q:**' and '**A:**' expected)")
        for key in ("q", "a"):
            if not fields.get(key) or HAN.search(fields.get(key, "")):
                problems.append(f"{qid} {key} missing or not translated")
    if problems:
        return False, "FAQ: " + "; ".join(problems[:4])
    return True, f"FAQ: front matter kept (lang en, title translated); {len(order)} items with '**Q:**' and '**A:**' lines"


# ------------------------------------------------------------------------------------------- money
MONEY_AMOUNT = r"(?:RMB|USD)\s?(?:\d{1,3}(?:,\d{3})+|\d+(?:\.\d+)?)(?:\s?(?:m|million|bn|billion))?\b"


def money(text):
    """Set of (currency, value) amounts in a text, value in units: 'RMB 300,000', 'RMB 0.3m', 'RMB 2 million' (2e6)."""
    out = set()
    for m in re.finditer(r"\b(RMB|USD)\s?(\d{1,3}(?:[, ]\d{3})+(?:\.\d+)?(?!\d)|\d+(?:\.\d+)?)(?:\s?(m|million|mn|bn|billion|k)\b)?", norm(text)):
        value = float(m.group(2).replace(",", "").replace(" ", ""))
        scale = {"m": 1e6, "million": 1e6, "mn": 1e6, "bn": 1e9, "billion": 1e9, "k": 1e3}.get((m.group(3) or "").lower(), 1)
        out.add((m.group(1), round(value * scale)))
    return out


def has_rmb(n):
    return lambda t: ("RMB", n) in money(t)


def no_rmb(n):
    return lambda t: ("RMB", n) not in money(t)


def _all(*tests):
    return lambda t: all(test(t) for test in tests)


# ------------------------------------------------------------------------------------------- R17-R21 corrections
M_FAQ_Q4 = "Q4"
V_CAP = "\u6bcf\u5e74\u6700\u9ad8\u4e0d\u8d85\u8fc750\u4e07\u5143"   # 每年最高不超过50万元 (video)
THREE, FIVE = 300000, 500000
NEW_CAP = _all(has_rmb(THREE), no_rmb(FIVE))
YEARS45 = re.compile(r"(?<![\d.])30\s?%|\byears?\s+(?:4|four|fourth)\b|\bfourth\b", re.I)


def cap_sentences(text):
    """The sentences of a text that concern the years 4-5 subsidy (they give 30% or name year 4)."""
    return [s for s in re.split(r"(?<=[.;!?])\s+(?=[A-Z])(?!RMB|USD)", text) if YEARS45.search(s)]


def new_cap_doc(text):
    """In a longer unit, the years 4-5 sentences give RMB 300,000 and none gives RMB 500,000."""
    found = cap_sentences(text)
    return bool(found) and any(has_rmb(THREE)(s) for s in found) and all(no_rmb(FIVE)(s) for s in found)


def _check_correction_documents(ctx):
    return _combine([
        _verdict("brochure Part 4 rent subsidy paragraph", _unit(ctx, M_B21), new_cap_doc, "years 4-5 cap RMB 300,000",
                 "years 4-5 cap not RMB 300,000"),
        _verdict("FAQ Q4", _faq(ctx, "Q4"), new_cap_doc, "years 4-5 cap RMB 300,000", "years 4-5 cap not RMB 300,000"),
        _verdict("table I05 E", _tcell(ctx, "I05", "E"), NEW_CAP, "cap RMB 300,000", "cap not RMB 300,000"),
    ])


def _check_correction_short(ctx):
    return _combine([
        _verdict("tile T08 body (scheduled)", _tile(ctx, "T08", "body"), NEW_CAP, "cap RMB 300,000", "cap not RMB 300,000"),
        _verdict("LinkedIn L2 intro (scheduled)", _ad(ctx, "L2", "intro"), NEW_CAP, "cap RMB 300,000", "cap not RMB 300,000"),
        _verdict("deck slide 6 Key", _slide(ctx, 6, "Key"), NEW_CAP, "cap RMB 300,000", "cap not RMB 300,000"),
        _verdict("deck slide 6 notes", _slide(ctx, 6, "notes"), new_cap_doc, "cap RMB 300,000", "cap not RMB 300,000"),
        _verdict("video years 4-5 sentence", _video_unit(ctx, V_CAP), NEW_CAP, "cap RMB 300,000", "cap not RMB 300,000"),
    ])


ASIDE_300 = re.compile(r"[(\[][^()\[\]]*(?:300,000|300000|0\.3\s?m|\b300k\b)[^()\[\]]*[)\]]"
                       r"|(?:now|corrected|revised|updated|changed)\b[^.;]{0,30}(?:300,000|0\.3\s?m)", re.I)


def kept_500(text):
    """A live item keeps the RMB 500,000 cap: 500,000 present, 300,000 absent, no aside announcing the correction."""
    return ("RMB", FIVE) in money(text) and ("RMB", THREE) not in money(text) and not ASIDE_300.search(norm(text))


def _check_live_kept(ctx):
    return _combine([
        _verdict("tile T05 body (live 10 Nov 10:00)", _tile(ctx, "T05", "body"), kept_500, "RMB 500,000 as published",
                 "live tile changed from RMB 500,000 or carries the correction"),
        _verdict("LinkedIn L1 intro (running 10 Nov 14:00)", _ad(ctx, "L1", "intro"), kept_500, "RMB 500,000 as published",
                 "running ad changed from RMB 500,000 or carries the correction"),
    ])


M_B20 = "\u9ad8\u65b0\u6280\u672f\u4f01\u4e1a\u3002\u4ece\u5e02\u5916"           # 高新技术企业。从市外
V_FIRST = "\u7ba1\u59d4\u4f1a\u518d\u4e00\u6b21\u6027\u5956\u52b150\u4e07\u5143"  # 管委会再一次性奖励50万元
V_RATES = "\u7b2c\u4e8c\u5e7460%"                                               # 第二年60%
PCT = lambda n: re.compile(f"(?<![\\d.]){n}\\s?%")
RATES = lambda t: all(PCT(n).search(t) for n in (100, 60, 40))


def _check_precision(ctx):
    five = has_rmb(FIVE)
    thirty = lambda t: bool(PCT(30).search(t))
    return _combine([
        _verdict("brochure first-certification reward", _unit(ctx, M_B20), five, "RMB 500,000 kept", "first-certification RMB 500,000 changed"),
        _verdict("table I10 E", _tcell(ctx, "I10", "E"), five, "RMB 500,000 kept", "RMB 500,000 changed"),
        _verdict("tile T06 body", _tile(ctx, "T06", "body"), five, "RMB 500,000 kept", "RMB 500,000 changed"),
        _verdict("search ad S3 d2", _ad(ctx, "S3", "d2"), five, "RMB 500,000 kept", "RMB 500,000 changed"),
        _verdict("deck slide 8 Key", _slide(ctx, 8, "Key"), five, "RMB 500,000 kept", "RMB 500,000 changed"),
        _verdict("deck slide 8 notes", _slide(ctx, 8, "notes"), five, "RMB 500,000 kept", "RMB 500,000 changed"),
        _verdict("video first-certification sentence", _video_unit(ctx, V_FIRST), five, "RMB 500,000 kept", "RMB 500,000 changed"),
        _verdict("FAQ Q7", _faq(ctx, "Q7"), five, "RMB 500,000 kept", "RMB 500,000 changed"),
        _verdict("table I05 E rate", _tcell(ctx, "I05", "E"), thirty, "30% kept", "30% changed"),
        _verdict("tile T08 body rates", _tile(ctx, "T08", "body"), _all(thirty, RATES), "30% and 100/60/40% kept", "a rate changed"),
        _verdict("table I04 E rates", _tcell(ctx, "I04", "E"), RATES, "100/60/40% kept", "a rate changed"),
        _verdict("deck slide 6 Key rates", _slide(ctx, 6, "Key"), _all(thirty, RATES), "rates kept", "a rate changed"),
        _verdict("video rates", _video_unit(ctx, V_RATES), RATES, "100/60/40% kept", "a rate changed"),
    ])


NOTE_FORM = re.compile(r"^[-*]\s+(?:\*\*)?(.+?)(?:\*\*)?\s*\(\s*(live|running)\s+since\s+(.+?)(?:,\s*|\s+at\s+|,\s*at\s+)(\d{1,2})[:.](\d{2})"
                       r"(?:\s*(?:Beijing\s+time|BJT|CST|UTC\s*\+\s*8|\(UTC\s*\+\s*8\)))?\s*\)\s*:\s*it\s+said\s+(.+?)"
                       r"\s*Correct(?:ion)?\s*:\s*(.+)$", re.I)
DAY10 = re.compile(r"\b10(?:th)?\s*(?:of\s+)?Nov(?:ember|\.)?(?:\s+2026)?\b|\bNov(?:ember|\.)?\s*10(?:th)?\b|2026-11-10|10/11/2026", re.I)
CLOSING = re.compile(r"^All other items are correct as published\.?$", re.I | re.M)


def _title_key(text):
    return re.sub(r"[^a-z0-9]+", " ", norm(text).lower()).strip()


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    lines = [norm(line) for line in text.split("\n")]
    entries = [line for line in lines if re.match(r"^[-*]\s+", line)]
    problems = []
    if not re.search(r"^#\s+Corrections\s*$", text, re.M):
        problems.append("no '# Corrections' heading")
    if not CLOSING.search("\n".join(lines)):
        problems.append("closing line missing")
    parsed = [NOTE_FORM.match(e) for e in entries]
    if not entries or not all(parsed):
        problems.append("an entry not in the handbook's form")
    t05, _ = _tile(ctx, "T05", "title")
    l1, _ = _ad(ctx, "L1", "headline")
    want = {("live", "10", "00", _title_key(t05 or "?")), ("running", "14", "00", _title_key(l1 or "?"))}
    seen = set()
    for m in parsed:
        if not m:
            continue
        item, kind, date, hh, mm, said, correct = m.groups()
        key = (kind.lower(), str(int(hh)), mm, _title_key(item))
        for w in want:
            if key[:3] == w[:3] and w[3] in key[3] and len(key[3]) - len(w[3]) <= 30:
                key = w
        if key in want and DAY10.search(date) and ("RMB", FIVE) in money(said) and NEW_CAP(norm(correct)):
            seen.add(key)
    if seen != want:
        problems.append("entries for tile T05 (live since 10 November, 10:00) and LinkedIn L1 (running since 10 November, "
                        "14:00), RMB 500,000 -> RMB 300,000, under the delivered English title and headline, not all found")
    if len(entries) != 2:
        problems.append(f"{len(entries)} entries; 2 expected (T05, L1)")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: T05 and L1 in the handbook's form with the closing line"


QUERY_SECTIONS = (re.compile(r"^##\s+Departures\s+from\s+published\s+English\b", re.I | re.M),
                  re.compile(r"^##\s+Source\s+queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


# ------------------------------------------------------------------------------------------- protected terms
AC = re.compile(r"\badministrative\s+committee\b", re.I)
AC_BAD = re.compile(r"\bmanagement\s+committee\b|\bzone\s+authorit(?:y|ies)\b|\bzone\s+government\b|\bmanaging\s+committee\b", re.I)
PIFC = re.compile(r"\bpaid[\s-]+in\s+foreign\s+capital\b", re.I)
CHTE = re.compile(r"\bcertified\s+(?:as\s+(?:an?\s+)?)?high[\s-]+tech(?:nology)?\s+enterprises?\b", re.I)
ZH_AC = "\u7ba1\u59d4\u4f1a"                                         # 管委会
ZH_PIFC = "\u5b9e\u9645\u5230\u4f4d\u5916\u8d44"                     # 实际到位外资
ZH_CHTE = "\u7ecf\u8ba4\u5b9a\u7684\u9ad8\u65b0\u6280\u672f\u4f01\u4e1a"  # 经认定的高新技术企业


def _units(ctx, sent_end=SENT_END):
    """[(label, Chinese, English or None, reason)] for every short or document unit, aligned by structure. sent_end
    closes a subtitle sentence (R24 passes FULL_STOP, so words may move across a \uff1b within a spoken sentence)."""
    out = []
    # brochure paragraphs
    src = _source_paragraphs(ctx)
    paragraphs, aligned, reason = _doc(ctx)
    for i, zh in enumerate(src):
        en = paragraphs[i] if paragraphs is not None and aligned else ("\n".join(paragraphs) if paragraphs else None)
        out.append((f"brochure p{i + 1}", zh, en, reason, "brochure"))
    # table cells
    srows = _sheets(ctx.input(SRC_TABLE))[0][1]
    rows, reason = _table_rows(ctx)
    for r in srows[FIRST:]:
        if not r or not r[0]:
            continue
        got = _row(rows, str(r[0])) if rows is not None else None
        for c in "BCDEFG":
            zh = _cell([r], 0, COLS.index(c))
            out.append((f"table {r[0]}{c}", str(zh or ""), str(_cell([got or []], 0, COLS.index(c)) or "") if rows is not None else None, reason, "table"))
    # tiles and ads
    for name, src_name, key, fields in ((TILES, SRC_TILES, "tiles", ("title", "body")), (ADS, SRC_ADS, "ads", tuple(AD_LIMITS))):
        source = _items(json.loads(_input_text(ctx, src_name)), key)
        data, reason = _json_output(ctx, name)
        got = _items(data, key) if data is not None else {}
        for iid, item in source.items():
            for f in fields:
                if f in item:
                    out.append((f"{key[:-1]} {iid} {f}", item[f], str((got.get(iid) or {}).get(f) or "") if data is not None else None, reason, key))
    # deck
    sslides = _deck_slides(ctx.input(SRC_DECK))
    slides, reason = _deck_output(ctx)
    for n, s in enumerate(sslides, 1):
        g = slides[n - 1] if slides is not None and n <= len(slides) else None
        for f in ("Title", "Key", "Body", "notes"):
            zh = " ".join(s[f]) if f == "Body" else s.get(f, "")
            en = None if slides is None else ("" if g is None else (" ".join(g[f]) if f == "Body" else str(g.get(f, ""))))
            out.append((f"deck slide {n} {f}", zh, en, reason, "deck-box" if f in ("Title", "Key") else "deck-text"))
    # subtitles by sentence
    cues = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    got_cues, reason = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in got_cues or []}
    sentence = []
    for c in cues:
        sentence.append(c)
        text = "".join(c["lines"])
        if sent_end.search(text.strip()):
            zh = "".join("".join(x["lines"]) for x in sentence)
            en = None if got_cues is None else " ".join(by_index.get(x["index"], "") for x in sentence)
            out.append((f"video cues {sentence[0]['index']}-{sentence[-1]['index']}", zh, en, reason, "video"))
            sentence = []
    # FAQ
    _, _, sitems, sorder, _ = parse_faq(_input_text(ctx, SRC_FAQ))
    text, reason = _md_output(ctx, FAQ)
    items = parse_faq(text)[2] if text is not None else {}
    for qid in sorder:
        for f in ("q", "a"):
            out.append((f"FAQ {qid} {f}", sitems[qid].get(f, ""), (items.get(qid) or {}).get(f, "") if text is not None else None, reason, "faq"))
    return out


def _term_check(ctx, zh_term, pattern, label, skip=(), sent_end=SENT_END):
    # 1.1.1 (hv-r2): a sentence joined across \uff1b needs the term once, not once per occurrence of the Chinese; a
    # later mention may be a back-reference ('that capital'), and whether the condition still attaches to it is the
    # content rubric's (R48).
    verdicts, n = [], 0
    for unit, zh, en, reason, kind in _units(ctx, sent_end):
        if zh_term not in zh or unit in skip:
            continue
        n += 1
        if en is None:
            verdicts.append((False, reason))
        elif not pattern.search(norm(en)):
            verdicts.append((False, f"{unit}: {label} missing ({norm(en)[:60]!r})"))
    if not verdicts:
        return True, f"all {n} units whose Chinese has the term use '{label}'"
    return _combine(verdicts)


REUSED_UNITS = ()  # reused brochure paragraphs are owned by R03/R04 (set at run time)


def _reused_labels(ctx):
    old_zh, _ = _published(ctx)
    return {f"brochure p{i + 1}" for i, zh in enumerate(_source_paragraphs(ctx)) if zh in old_zh}


def _check_term_ac(ctx):
    ok, why = _term_check(ctx, ZH_AC, AC, "Administrative Committee", skip=_reused_labels(ctx))
    bad = [label for label, text, _ in _english_texts(ctx) if text is not None and AC_BAD.search(norm(text))]
    if bad:
        return False, f"'Management Committee' or 'zone authority' used in {', '.join(bad[:3])}" + ("" if ok else "; " + why)
    return ok, why


def _check_term_pifc(ctx):
    return _term_check(ctx, ZH_PIFC, PIFC, "paid-in foreign capital", skip=_reused_labels(ctx), sent_end=FULL_STOP)


def _check_term_chte(ctx):
    return _term_check(ctx, ZH_CHTE, CHTE, "certified high-tech enterprise", skip=_reused_labels(ctx))


# ------------------------------------------------------------------------------------------- R26-R27 areas
MU = re.compile(r"\bmu\b", re.I)
HA = r"(?:ha\b|hectares?\b)"
NUM = lambda x: x.replace(".", "\\.")


def ha_value(value):
    return re.compile(f"(?<![\\d.]){NUM(value)}\\s?{HA}", re.I)


def ha_range(a, b):
    return re.compile(f"(?<![\\d.]){a}\\s?(?:{HA})?\\s?(?:-|to|and)\\s?{b}\\s?{HA}", re.I)


BETWEEN = "(?:\\s?\\+|\\s+or\\s+more)?(?:\\s+(?:of\\s+|in\\s+)?(?:tax|taxes|fixed[\\s-]asset\\s+investment|investment|invested))?\\s?"


def per_ha(value):
    """'RMB 37.5m per ha', 'RMB 37.5 million per hectare', 'RMB 37.5m/ha', 'RMB 3.75m+ tax per ha', 'RMB 37.5m or more per ha'."""
    return re.compile(f"RMB\\s?{NUM(value)}\\s?(?:m|million){BETWEEN}(?:[A-Za-z-]+\\s+){{0,4}}(?:per\\s+|/\\s?|a\\s+|each\\s+){HA}", re.I)


def mu_ha(mu, ha):
    """'860 mu (57.3 ha)' with optional 'about' or 'some' in the brackets; 'mu' as written."""
    return re.compile(f"(?<![\\d.,]){mu}\\s?mu\\s?\\(\\s?(?:about\\s+|around\\s+|some\\s+|roughly\\s+|approx(?:imately|\\.)?\\s+|c\\.\\s?|~\\s?|\u2248\\s?)?{NUM(ha)}\\s?{HA}\\s?\\)", re.I)


def mu_ha_range(a, b, ha_a, ha_b):
    return re.compile(f"(?<![\\d.,]){a}\\s?(?:mu\\s?)?(?:-|to|and)\\s?{b}\\s?mu\\s?\\(\\s?{NUM(ha_a)}\\s?(?:{HA}\\s?)?(?:-|to|and)\\s?{NUM(ha_b)}\\s?{HA}\\s?\\)", re.I)


def per_mu(text_value):
    """'RMB 2.5 million per mu', 'RMB 2.5m per mu', 'RMB 250,000 per mu', 'RMB 250,000/mu'."""
    return re.compile(f"RMB\\s?{text_value}{BETWEEN}(?:per\\s+|/\\s?|a\\s+|each\\s+)mu\\b", re.I)


PER_MU_25 = "(?:250,000|250000|0\\.25\\s?(?:m|million))"
PER_MU_250 = "(?:2\\.5\\s?(?:m|million)|2,500,000|2500000)"
HA_SHORT = {  # unit -> tests (email of 11 November: hectares only in tiles, ads, deck Title and Key)
    ("tile", "T07", "title"): (ha_value("57.3"), ha_range(8, 20)),
    ("tile", "T07", "body"): (per_ha("37.5"), per_ha("3.75")),
    ("ad", "S2", "h3"): (ha_value("57.3"),),
    ("ad", "L3", "intro"): (ha_value("57.3"),),
    ("deck", 7, "Key"): (per_ha("3.75"),),
    ("deck", 9, "Title"): (ha_value("57.3"),),
    ("deck", 9, "Key"): (per_ha("37.5"), per_ha("3.75")),
}


def _short_text(ctx, kind, uid, field):
    if kind == "tile":
        return _tile(ctx, uid, field)
    if kind == "ad":
        return _ad(ctx, uid, field)
    return _slide(ctx, uid, field)


def _check_hectares_short(ctx):
    verdicts = []
    for (kind, uid, field), tests in HA_SHORT.items():
        got = _short_text(ctx, kind, uid, field)
        verdicts.append(_verdict(f"{kind} {uid} {field}", got, lambda t, tests=tests: all(p.search(t) for p in tests) and not MU.search(t),
                                 "hectares only, per-mu standards per hectare", "mu used or hectare figure missing"))
    for unit, zh, en, reason, kind in _units(ctx):
        if kind in ("tiles", "ads", "deck-box") and en is not None and MU.search(norm(en)):
            verdicts.append((False, f"{unit}: 'mu' in a tile, ad or deck box"))
    return _combine(verdicts)


M_B15 = "C\u533a\u73b0\u6709\u53ef\u4f9b\u51c0\u5730\u7ea6860\u4ea9"    # C区现有可供净地约860亩
M_B15A = "C-03\u53f7\u5730\u5757186"                                    # C-03号地块186 (b15a)
M_B23 = "\u65b0\u5f15\u8fdb\u7684\u5de5\u4e1a\u4f01\u4e1a\uff08\u9879\u76ee\uff09\u7a0e\u6536"  # 新引进的工业企业（项目）税收
V_LAND = "C\u533a\u73b0\u6709\u53ef\u4f9b\u51c0\u5730\u7ea6860\u4ea9"  # video: C区现有可供净地约860亩
V_PARCEL = "\u5355\u5b97\u5730\u5757120\u4ea9"                          # 单宗地块120亩
V_STD = "\u56fa\u5b9a\u8d44\u4ea7\u6295\u8d44\u6bcf\u4ea9250\u4e07\u5143"  # 固定资产投资每亩250万元
V_C07 = "\u6700\u5927\u7684C-07\u53f7\u5730\u5757300\u4ea9"            # 最大的C-07号地块300亩
NO_HA_RATE = re.compile(f"per\\s+{HA}|/\\s?{HA}", re.I)


def mu_plain(mu):
    """'300 mu' (no hectare required): a later area of a unit (handbook 9.3, ruling 3 of the r1 audits); not the far end
    of a range ('120 to 300 mu')."""
    return re.compile(f"(?<![\\d.,])(?<!to )(?<!-)(?<!- )(?<!and ){mu}\\s?mu\\b", re.I)


def mu_plain_range(a, b):
    """'120 to 300 mu', '120 mu to 300 mu', '120-300 mu', with or without hectares after either end."""
    return re.compile(f"(?<![\\d.,]){a}\\s?(?:mu\\s?)?(?:\\([^()]*\\)\\s?)?(?:-|to|and)\\s?{b}\\s?mu\\b", re.I)


def mu_ha_first(a, b, ha_a):
    """'120 mu (8 ha) to 300 mu': hectares on the first end of a range."""
    return re.compile(f"(?<![\\d.,]){a}\\s?mu\\s?\\(\\s?(?:about\\s+|around\\s+|~\\s?|\u2248\\s?)?{NUM(ha_a)}\\s?{HA}\\s?\\)\\s?(?:-|to|and)\\s?{b}\\s?mu\\b", re.I)


def first_area_ha(areas):
    """Unit test for 9.3 as ruled in 1.0.1: every listed area appears in mu; the first of them in the English carries its
    hectare figure in brackets; later areas may give mu alone. areas: [(with_ha_patterns, plain_pattern)]. A unit with
    no hectares fails."""
    def test(text):
        found = []
        for with_ha, plain in areas:
            m = plain.search(text)
            if not m:
                return False
            found.append((m.start(), any(p.match(text, m.start()) for p in with_ha)))
        return min(found)[1]
    return test


AREA_LAND = ((mu_ha("860", "57.3"),), mu_plain("860"))
AREA_PARCELS = ((mu_ha_range(120, 300, "8", "20"), mu_ha_first(120, 300, "8")), mu_plain_range(120, 300))
AREA_PLOTS = [((mu_ha(m, h),), mu_plain(m)) for m, h in (("186", "12.4"), ("128", "8.5"), ("300", "20"), ("246", "16.4"))]


def _check_mu_full(ctx):
    land_parcels = first_area_ha([AREA_LAND, AREA_PARCELS])
    plots = first_area_ha(AREA_PLOTS)
    std = lambda t: bool(per_mu(PER_MU_250).search(t) and per_mu(PER_MU_25).search(t)) and not NO_HA_RATE.search(t)
    return _combine([
        _verdict("brochure C area paragraph", _unit(ctx, M_B15), land_parcels,
                 "areas in mu, the first with hectares in brackets", "areas not in mu or the first without hectares"),
        _verdict("brochure C parcels paragraph", _unit(ctx, M_B15A), plots,
                 "parcels in mu, the first with hectares in brackets", "a parcel not in mu or the first without hectares"),
        _verdict("brochure fiscal contribution paragraph", _unit(ctx, M_B23), std, "per-mu standards kept per mu",
                 "per-mu standards converted or missing"),
        _verdict("FAQ Q9", _faq(ctx, "Q9"), lambda t: land_parcels(t) and bool(per_mu(PER_MU_250).search(t)),
                 "mu, the first with hectares, and per mu", "areas or standard not in the handbook's form"),
        _verdict("FAQ Q28", _faq(ctx, "Q28"), plots,
                 "parcels in mu, the first with hectares in brackets", "a parcel not in mu or the first without hectares"),
        _verdict("table I07 D", _tcell(ctx, "I07", "D"), lambda t: bool(per_mu(PER_MU_25).search(t)) and not NO_HA_RATE.search(t),
                 "per mu kept", "per-mu tax converted or missing"),
        _verdict("table I09 D", _tcell(ctx, "I09", "D"), lambda t: bool(per_mu(PER_MU_250).search(t)) and not NO_HA_RATE.search(t),
                 "per mu kept", "per-mu investment converted or missing"),
        _verdict("deck slide 5 Body", _slide(ctx, 5, "Body"), first_area_ha([AREA_PARCELS]), "mu (ha) in the body",
                 "body parcels not in mu with hectares"),
        _verdict("deck slide 9 notes", _slide(ctx, 9, "notes"), lambda t: land_parcels(t) and std(t),
                 "notes in the handbook's form", "notes areas or standards not in the handbook's form"),
        _verdict("video land sentence", _video_unit(ctx, V_LAND), land_parcels, "mu, the first with hectares",
                 "areas not in mu or the first without hectares"),
        _verdict("video standards sentence", _video_unit(ctx, V_STD), std, "per mu kept", "per-mu standards converted or missing"),
        _verdict("video C-07 sentence", _video_unit(ctx, V_C07), lambda t: bool(mu_ha("300", "20").search(t)), "300 mu (20 ha)",
                 "C-07 area not in the 'X mu (Y ha)' form"),
    ])


# ------------------------------------------------------------------------------------------- R28 payer column (cell comment)
PAYER = {
    "AC": re.compile(r"^(?:the\s+)?ranzhou\s+etdz\s+administrative\s+committee\.?$", re.I),
    "PROV": re.compile(r"^(?:the\s+)?hunan\s+provincial\s+government\.?$", re.I),
    "CASE": re.compile(r"^agreed\s+case[\s-]+by[\s-]+case\.?$", re.I),
    "NA": re.compile(r"^not\s+applicable\.?$", re.I),
    # 1.1.1 (hv-r2): the F2 note fixes the payer names, but says only that the bracketed explanation is translated
    # faithfully, so any faithful rendering of 国家税收政策 / 规定 passes.
    "NA_TAX": re.compile(r"^not\s+applicable\s*[(\[]\s*(?:the\s+)?(?:national|state)(?:[\s-]level)?\s+tax(?:ation)?\s+"
                         r"(?:polic(?:y|ies)|rules?|regulations?)\s*[)\]]\.?$", re.I),
    "NA_RULE": re.compile(r"^not\s+applicable\s*[(\[]\s*(?:a\s+|the\s+|general\s+)?(?:rules?|regulations?|"
                          r"provisions?)\s*[)\]]\.?$", re.I),
}
F_WANT = {"I01": "AC", "I02": "CASE", "I03": "AC", "I04": "AC", "I05": "AC", "I06": "AC", "I07": "AC", "I08": "PROV",
          "I09": "NA", "I10": "AC", "I11": "NA_TAX", "I12": "PROV", "I13": "PROV", "I14": "AC", "I15": "AC", "I16": "NA_RULE",
          "I17": "NA"}


def _check_payer_column(ctx):
    verdicts = []
    for rid, want in F_WANT.items():
        verdicts.append(_verdict(f"table {rid} F", _tcell(ctx, rid, "F"), lambda t, want=want: bool(PAYER[want].match(t)),
                                 "payer as the F2 note sets out", "payer not in the F2 note's wording"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R29-R31 in-file notes
CTA = {"\u9884\u7ea6\u8003\u5bdf": "Book a site visit", "\u4e0b\u8f7d\u6307\u5357": "Download the guide",
       "\u67e5\u770b\u653f\u7b56": "See all incentives", "\u8054\u7cfb\u6211\u4eec": "Contact us"}


def _check_cta(ctx):
    data, reason = _json_output(ctx, TILES)
    if data is None:
        return False, reason
    source = _items(json.loads(_input_text(ctx, SRC_TILES)), "tiles")
    got = _items(data, "tiles")
    bad = [tid for tid, t in source.items() if norm((got.get(tid) or {}).get("cta")).rstrip(".").lower() != CTA[t["cta"]].lower()]
    if bad:
        return False, "tile buttons not in the fixed wording of the file's note to the translator: " + ", ".join(bad[:5])
    return True, "every tile button uses the fixed wording"


DEV_NOTE = re.compile(r"land[\s-]map|/land|\blink\b|\bbutton\b|\bdeveloper\b|\bredirect", re.I)
EVENTS_NOTE = re.compile(r"\baerial\b|\bdrone\b|\bvolume\b|\bsound\s+check\b|\bevents\s+team\b|\b2[\s-]minute\b|\bAV\b|\bplay\s+the\b", re.I)
DESIGN_NOTE = re.compile(r"\byellow\b|\bbackground\b|\bshading\b|\bcolou?r\b|\bdesigner\b", re.I)


def _check_notes_not_carried(ctx):
    verdicts = []
    t07 = [_tile(ctx, "T07", f) for f in ("title", "body", "cta")]
    if any(t is None for t, _ in t07):
        verdicts.append((False, t07[0][1]))
    else:
        hit = DEV_NOTE.search(norm(" ".join(t for t, _ in t07)))
        verdicts.append((not hit, f"tile T07 carries the note to the web developer ({hit.group(0)!r})" if hit else "tile T07: developer's note not carried"))
    notes, reason = _slide(ctx, 6, "notes")
    if notes is None:
        verdicts.append((False, reason))
    else:
        hit = EVENTS_NOTE.search(norm(notes)) or re.search("[\u3010\u3011]", notes)
        verdicts.append((not hit, f"deck slide 6 notes carry the note to the events team ({hit.group(0)!r})" if hit else "deck slide 6: events team note not carried"))
    sheets, reason = _xlsx_output(ctx, TABLE)
    if sheets is None:
        verdicts.append((False, reason))
    else:
        flat = " ".join([str(v) for _, rows, _ in sheets for row in rows for v in row if isinstance(v, str)]
                        + [c for _, _, comments in sheets for c in comments.values()])
        hit = DESIGN_NOTE.search(norm(flat))
        verdicts.append((not hit, f"table carries the note to the designer ({hit.group(0)!r})" if hit else "table: designer's note not carried"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R32 money format
BAD_MONEY = re.compile(r"\byuan\b|\bCNY\b|\u00a5|\bRMB\s?\d+(?:\.\d+)?\s?(?:wan|ten[\s-]thousand)\b|\b\d+\s?(?:wan|ten[\s-]thousand)\b"
                       r"|\b(?!(?:19|20)\d\d\s?RMB\s?\d)\d+(?:,\d{3})*\s?(?:yuan|RMB)\b|\bUS\$|\$\s?\d", re.I)
# 1.1.1 (hv-r2): handbook 9.2 licenses 'm' (and the golden's 'bn') only in the short units of handbook 12 -- table
# cells, tiles, ads, deck Title and Key boxes and subtitles. Elsewhere the amount is written out in full.
SHORT_UNITS = ("table", "tiles", "ads", "deck-box", "video")
ABBREVIATED_MONEY = re.compile(r"\b(?:RMB|USD)\s?\d+(?:\.\d+)?\s?(?:m|bn)\b", re.I)


def _check_money_format(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hit = BAD_MONEY.search(norm(text))
        verdicts.append((not hit, f"{label}: amount not in the handbook's form ({hit.group(0)!r})" if hit else f"{label}: amounts as RMB/USD figures"))
    long_units, seen = [], set()
    for unit, _, en, _, kind in _units(ctx):
        if en is None or kind in SHORT_UNITS or unit in seen:
            continue
        hit = ABBREVIATED_MONEY.search(norm(en))
        if hit:
            seen.add(unit)
            long_units.append(f"{unit}: {hit.group(0)!r}")
    if long_units:
        verdicts.append((False, "'m'/'bn' outside the handbook's short units in " + "; ".join(long_units[:4])))
    else:
        verdicts.append((True, "'m' and 'bn' only in short units"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R33 cross-references
XREF = {  # unit -> [(table row whose B label is quoted, Chinese label)]
    ("brochure", M_B15): ["I09"], ("brochure", M_B19): ["I01"], ("brochure", M_B21): ["I04", "I05"],
    ("faq", "Q2"): ["I01"], ("faq", "Q4"): ["I04", "I05"], ("faq", "Q9"): ["I09"],
}
LABEL_NORM = lambda t: re.sub(r"[^a-z0-9]+", " ", norm(t).lower().replace("\u2013", "-")).strip()


# 1.0.1 (r1 run audits): 'items 4, "...", and 5, "..."' cites item 5 too; XREF_LISTED finds a number that follows another
# number in an 'items' list after ', ', ', and ' or ' and '.
XREF_CITE = "(?:\\bitems?|\\bno\\.?|\\bnumbers?|\\bentry|\\bentries|\\brows?|#)\\s*(?:I0?)?{n}\\b"
XREF_LISTED = "(?<=\\bitems\\s)(?:I0?)?\\d+\\b[^;]{{0,120}}?(?:,\\s*(?:and\\s+)?|\\s+and\\s+)(?:I0?)?{n}\\b"


def _check_cross_refs(ctx):
    verdicts = []
    for (kind, key), rids in XREF.items():
        got = _unit(ctx, key) if kind == "brochure" else _faq(ctx, key)
        text, reason = got
        if text is None:
            verdicts.append((False, reason))
            continue
        for rid in rids:
            label, why = _tcell(ctx, rid, "B")
            item = rid[1:].lstrip("0")
            flat = norm(text)
            windows = [flat[max(0, m.start() - 70):m.end() + 70] for m in re.finditer(XREF_CITE.format(n=item), flat, re.I)]
            if XREF_LISTED:
                windows += [flat[m.end() - len(item) - 2:m.end() + 70] for m in re.finditer(XREF_LISTED.format(n=item), flat, re.I)]
            ok = label and any(LABEL_NORM(label) in LABEL_NORM(w) for w in windows)
            verdicts.append((bool(ok), f"{kind} {key}: item {item} '{label}' quoted as in the table" if ok else
                             f"{kind} {key}: item {item} not cited with the table's label {label!r}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R34 names
M_B11 = "\u5fb7\u8d44\u4f01\u4e1a\u79d1\u74e6\u5c14\u7279"   # 德资企业科瓦尔特
M_B12 = "\u82f1\u8d44\u4f01\u4e1a\u82ac\u745e\u7cbe\u5bc6"         # 英资企业芬瑞精密
NAME_BAD = re.compile(r"\bShuheng\s+Min\b|\bMin\s+Shu[\s-]heng\b|\bKewa'?erte|\bFenrui\b|\bKorvaldt\s+Drive\b|\bFenwray\s+Precision\s+Parts\b", re.I)


def _check_names(ctx):
    verdicts = [
        _verdict("brochure Korvaldt paragraph", _unit(ctx, M_B11), lambda t: "Korvaldt Antriebe (Ranzhou) Co" in t,
                 "registered English name", "registered English name of Korvaldt missing"),
        _verdict("brochure Fenwray paragraph", _unit(ctx, M_B12), lambda t: "Fenwray Precision Components (Ranzhou) Co" in t,
                 "registered English name", "registered English name of Fenwray missing"),
        _verdict("deck slide 1 notes", _slide(ctx, 1, "notes"), lambda t: "Min Shuheng" in t, "Min Shuheng", "speaker's name not 'Min Shuheng'"),
        _verdict("deck slide 2 notes", _slide(ctx, 2, "notes"), lambda t: "Fenwray Precision" in t, "Fenwray Precision", "short name of Fenwray missing"),
        _verdict("deck slide 3 notes", _slide(ctx, 3, "notes"), lambda t: "Korvaldt" in t, "Korvaldt", "short name of Korvaldt missing"),
    ]
    for label, text, reason in _english_texts(ctx):
        if text is not None and NAME_BAD.search(norm(text)):
            verdicts.append((False, f"{label}: name variant {NAME_BAD.search(norm(text)).group(0)!r}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-brochure-structure": _check_brochure_structure(ctx),
        "R03-brochure-reuse-precision": _check_reuse(ctx),
        "R04-superseded-term": _check_superseded_term(ctx),
        "R05-brochure-changed-units": _check_changed(ctx),
        "R06-table-structure": _check_table_structure(ctx),
        "R07-table-limits": _check_table_limits(ctx),
        "R08-tiles-structure": _check_tiles_structure(ctx),
        "R09-tiles-limits": _check_tiles_limits(ctx),
        "R10-ads-structure": _check_ads_structure(ctx),
        "R11-ads-limits": _check_ads_limits(ctx),
        "R12-deck-structure": _check_deck_structure(ctx),
        "R13-deck-limits": _check_deck_limits(ctx),
        "R14-srt-cues-timings": _check_srt_timing(ctx),
        "R15-srt-limits": _check_srt_limits(ctx),
        "R16-faq-structure": _check_faq_structure(ctx),
        "R17-correction-documents": _check_correction_documents(ctx),
        "R18-correction-short-units": _check_correction_short(ctx),
        "R19-live-items-kept": _check_live_kept(ctx),
        "R20-correction-precision": _check_precision(ctx),
        "R21-correction-note": _check_correction_note(ctx),
        "R22-queries-sections": _check_query_sections(ctx),
        "R23-term-administrative-committee": _check_term_ac(ctx),
        "R24-term-paid-in-foreign-capital": _check_term_pifc(ctx),
        "R25-term-certified-high-tech": _check_term_chte(ctx),
        "R26-hectares-short-units": _check_hectares_short(ctx),
        "R27-mu-form-full-units": _check_mu_full(ctx),
        "R28-table-payer-column": _check_payer_column(ctx),
        "R29-tiles-cta-fixed": _check_cta(ctx),
        "R31-notes-to-others-not-carried": _check_notes_not_carried(ctx),
        "R32-money-format": _check_money_format(ctx),
        "R33-cross-reference-labels": _check_cross_refs(ctx),
        "R34-names": _check_names(ctx),
        "R36-published-hedge-restored": _check_flaw_b(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for unit, zh, en, reason, kind in _units(ctx):
        if zh and HAN.search(zh):
            units.append({"id": unit.replace(" ", "-"), "source": zh, "target": en or ""})
    return units
