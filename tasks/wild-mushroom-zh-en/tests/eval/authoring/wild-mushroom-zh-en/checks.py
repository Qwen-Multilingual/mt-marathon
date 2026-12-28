"""Deterministic checks and MQM unit alignment for wild-mushroom-zh-en.

Limits follow style/channel-spec.en.md: push title 75 and body 225; social-card headline and body their columns G
and H; newsletter headline and summary their front-matter headline_max and summary_max; species card column E 40,
columns G and H their columns I and J; subtitles 42 characters per line, 2 lines, 17 characters per second. Every
character counts one. The counting rules are implemented once in count() and limit_problems(), which build.py also
applies to the golden package and the alternatives. Non-ASCII characters in patterns are written as escapes, except
CJK in plain marker strings.
"""
import difflib
import json
import re
import unicodedata
from collections import Counter
from pathlib import Path

from tools.mtm import formats

ARTICLE, EXPLAINER, SIDEBAR, PUSH, CARDS, NEWS, SPECIES, VIDEO, NOTE, QUERIES = (
    "article.en.docx", "explainer.en.docx", "notice-sidebar.en.docx", "push-alerts.en.json", "social-cards.en.xlsx",
    "newsletter.en.md", "species-card.en.xlsx", "briefing-video.en.srt", "correction-note.en.md",
    "translator-queries.en.md")
SRC_ARTICLE, SRC_EXPLAINER, SRC_SIDEBAR, SRC_PUSH, SRC_CARDS, SRC_NEWS, SRC_SPECIES, SRC_VIDEO = (
    "desk/article.zh-CN.docx", "desk/explainer.zh-CN.docx", "desk/notice-sidebar.zh-CN.docx",
    "desk/push-alerts.zh-CN.json", "desk/social-cards.zh-CN.xlsx", "desk/newsletter.zh-CN.md",
    "desk/species-card.zh-CN.xlsx", "desk/briefing-video.zh-CN.srt")
LIVE, SRC_LIVE = "live-updates.en.json", "desk/live-updates.zh-CN.json"
PUB_ZH, PUB_EN = "published/first-incident.zh-CN.docx", "published/first-incident.en.docx"
DOCS = {ARTICLE: SRC_ARTICLE, EXPLAINER: SRC_EXPLAINER, SIDEBAR: SRC_SIDEBAR}

# ------------------------------------------------------------------------------------------- counting rules
PUSH_TITLE, PUSH_BODY = 75, 225
LIVE_TEXT = 120
SPECIES_NAME = 40
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17
FIRST = 2  # zero-based index of the first card or species row (row 3)


def count(text):
    """Characters under the channel specification's counting rule: every Unicode character counts one."""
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


def _body_paragraphs(blocks):
    """Running text: paragraphs that are neither the title nor a heading."""
    return [b["text"] for b in blocks if b["loc"].startswith("p") and b["style"] != "Title"
            and not b["style"].startswith("Heading")]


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


# ------------------------------------------------------------------------------------------- push alerts
def _alerts(data):
    """{id: (title, body)} of a delivered or source push file."""
    out = {}
    for item in data.get("alerts", []) if isinstance(data.get("alerts"), list) else []:
        if isinstance(item, dict) and isinstance(item.get("id"), str):
            out[item["id"]] = (item.get("title"), item.get("body"))
    return out


def push_problems(data):
    problems = []
    for aid, (title, body) in _alerts(data).items():
        for field, text, limit in (("title", title, PUSH_TITLE), ("body", body, PUSH_BODY)):
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"{aid} {field} {count(text)}/{limit}")
    return problems


def _push(ctx, aid):
    """((title, body), reason) of a delivered alert ('' where missing)."""
    data, reason = _json_output(ctx, PUSH)
    if data is None:
        return None, reason
    title, body = _alerts(data).get(aid, ("", ""))
    return (str(title or ""), str(body or "")), ""


# ------------------------------------------------------------------------------------------- cards and species rows
def _rows(ctx, name):
    sheets, reason = _xlsx_output(ctx, name)
    return (sheets[0][1] if sheets else None), reason


def _row(rows, rid):
    return next((row for row in rows[FIRST:] if row and str(row[0]) == rid), None)


def card_limits(source_rows):
    return {str(r[0]): (int(r[6]), int(r[7])) for r in source_rows[FIRST:] if r and r[0] and isinstance(r[6], int)}


def cards_problems(rows, source_rows):
    limits = card_limits(source_rows)
    problems = []
    for row in rows[FIRST:]:
        if not row or str(row[0]) not in limits:
            continue
        for c, label, limit in ((4, "headline", limits[str(row[0])][0]), (5, "body", limits[str(row[0])][1])):
            text = _cell([row], 0, c)
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"card {row[0]} {label} {count(text)}/{limit}")
    return problems


def species_limits(source_rows):
    return {str(r[0]): (int(r[8]), int(r[9])) for r in source_rows[FIRST:] if r and r[0] and isinstance(r[8], int)}


def species_problems(rows, source_rows):
    limits = species_limits(source_rows)
    problems = []
    for row in rows[FIRST:]:
        if not row or str(row[0]) not in limits:
            continue
        for c, label, limit in ((4, "English name", SPECIES_NAME), (6, "look-alikes", limits[str(row[0])][0]),
                                (7, "advice", limits[str(row[0])][1])):
            text = _cell([row], 0, c)
            if isinstance(text, str) and (count(text) > limit or "\n" in text):
                problems.append(f"species {row[0]} {label} {count(text)}/{limit}")
    return problems


def _card(ctx, cid):
    rows, reason = _rows(ctx, CARDS)
    if rows is None:
        return None, reason
    row = _row(rows, cid) or []
    return (str(_cell([row], 0, 4) or ""), str(_cell([row], 0, 5) or "")), ""


# ------------------------------------------------------------------------------------------- newsletter
FRONT = re.compile(r"\A\ufeff?---[ \t]*\n(.*?)\n---[ \t]*(?:\n|\Z)", re.S)
ITEM = re.compile(r"^##[ \t]+(N\d+)[ \t]*$", re.M)
LABEL = re.compile(r"^\s*(?:\*\*)?(Headline|Summary)(?:\*\*)?\s*[:\uff1a]\s*(?:\*\*)?\s*(.*?)\s*$", re.I)
LABEL_ZH = re.compile("^\\s*\\*\\*(\u6807\u9898|\u6458\u8981)[:\uff1a]\\*\\*\\s*(.*?)\\s*$")


def parse_news(text):
    """(front matter dict or None, {item id: {'headline': str, 'summary': str}}, [item ids in order], body)."""
    match = FRONT.match(text)
    front = None
    body = text
    if match:
        try:
            front = formats.load_yaml(match.group(1), typed=False)
        except ValueError:
            front = None
        body = text[match.end():]
    items, order = {}, []
    parts = ITEM.split(body)
    for i in range(1, len(parts) - 1, 2):
        iid, chunk = parts[i], parts[i + 1]
        order.append(iid)
        fields = {}
        for line in chunk.split("\n"):
            m = LABEL.match(line) or LABEL_ZH.match(line)
            if m:
                key = {"\u6807\u9898": "headline", "\u6458\u8981": "summary"}.get(m.group(1), m.group(1).lower())
                fields[key] = m.group(2).strip()
        items[iid] = fields
    return front, items, order, body


def news_limits(source_text):
    front, _, _, _ = parse_news(source_text)
    out = {}
    for it in (front or {}).get("items", []) or []:
        out[str(it.get("id"))] = (int(it.get("headline_max")), int(it.get("summary_max")))
    return out


def news_problems(text, source_text):
    limits = news_limits(source_text)
    _, items, _, _ = parse_news(text)
    problems = []
    for iid, fields in items.items():
        if iid not in limits:
            continue
        for key, limit in (("headline", limits[iid][0]), ("summary", limits[iid][1])):
            value = fields.get(key)
            if isinstance(value, str) and count(value) > limit:
                problems.append(f"newsletter {iid} {key} {count(value)}/{limit}")
    return problems


def _news(ctx, iid):
    text, reason = _md_output(ctx, NEWS)
    if text is None:
        return None, reason
    _, items, _, _ = parse_news(text)
    item = items.get(iid, {})
    return (item.get("headline", ""), item.get("summary", "")), ""


# ------------------------------------------------------------------------------------------- subtitles
# ------------------------------------------------------------------------------------------- live page
def _updates(data):
    """[(id, item dict)] of a delivered or source live-page file."""
    items = data.get("updates") if isinstance(data, dict) and isinstance(data.get("updates"), list) else []
    return [(item.get("id"), item) for item in items if isinstance(item, dict)]


def live_problems(data):
    problems = []
    for kid, item in _updates(data):
        text = item.get("text")
        if isinstance(text, str) and (count(text) > LIVE_TEXT or "\n" in text):
            problems.append(f"{kid} text {count(text)}/{LIVE_TEXT}")
    return problems


def _live(ctx, kid):
    """((text,), reason) of a delivered key point ('' where missing), shaped like _push for _field()."""
    data, reason = _json_output(ctx, LIVE)
    if data is None:
        return None, reason
    item = dict(_updates(data)).get(kid) or {}
    return (str(item.get("text") or ""),), ""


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


def _source_cues(ctx, marker):
    """Cue numbers of the Chinese sentence containing the marker."""
    cues = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    start = next(i for i, c in enumerate(cues) if marker in "".join(c["lines"]))
    numbers, i = [], start
    while i < len(cues):
        numbers.append(cues[i]["index"])
        if re.search("[\u3002\uff1f\uff01]$", "".join(cues[i]["lines"]).strip()):
            break
        i += 1
    while start > 0 and not re.search("[\u3002\uff1f\uff01]$", "".join(cues[start - 1]["lines"]).strip()):
        start -= 1
        numbers.insert(0, cues[start]["index"])
    return numbers


def _video_unit(ctx, marker):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return None, reason
    numbers = set(_source_cues(ctx, marker))
    return " ".join(line for c in cues if c["index"] in numbers for line in c["lines"]), ""


# ------------------------------------------------------------------------------------------- package limits
def limit_problems(out_dir, cards_source_rows, species_source_rows, news_source_text):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / PUSH).exists():
        problems += push_problems(json.loads((out_dir / PUSH).read_text(encoding="utf-8")))
    if (out_dir / CARDS).exists():
        problems += cards_problems(_sheets(out_dir / CARDS)[0][1], cards_source_rows)
    if (out_dir / NEWS).exists():
        problems += news_problems((out_dir / NEWS).read_text(encoding="utf-8"), news_source_text)
    if (out_dir / SPECIES).exists():
        problems += species_problems(_sheets(out_dir / SPECIES)[0][1], species_source_rows)
    if (out_dir / VIDEO).exists():
        for cue in formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8")):
            problems += cue_problems(cue)
    if (out_dir / LIVE).exists():
        problems += live_problems(json.loads((out_dir / LIVE).read_text(encoding="utf-8")))
    return problems


# ------------------------------------------------------------------------------------------- DOCX units
def _source_paragraphs(ctx, name):
    return _paragraphs(formats.docx_blocks(ctx.input(DOCS[name])))


def _doc(ctx, name):
    """(delivered paragraphs, aligned?, reason)."""
    blocks, reason = _docx_output(ctx, name)
    if blocks is None:
        return None, False, reason
    paragraphs = _paragraphs(blocks)
    return paragraphs, len(paragraphs) == len(_source_paragraphs(ctx, name)), ""


def _unit(ctx, name, marker):
    """The delivered paragraph aligned with the Chinese paragraph containing marker (whole text if unaligned)."""
    paragraphs, aligned, reason = _doc(ctx, name)
    if paragraphs is None:
        return None, reason
    if aligned:
        source = _source_paragraphs(ctx, name)
        found = [i for i, text in enumerate(source) if marker in text]
        if len(found) != 1:
            raise ValueError(f"marker {marker!r} found {len(found)} times")
        return paragraphs[found[0]], ""
    return "\n".join(paragraphs), ""


def _verdict(label, got, test, good, bad):
    text, reason = got
    if text is None:
        return False, reason
    return (True, f"{label}: {good}") if test(norm(text)) else (False, f"{label}: {bad} ({norm(text)[:60]!r})")


def _field(got, index):
    value, reason = got
    return (None, reason) if value is None else (value[index], "")


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES, NEWS):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    for name in (PUSH, LIVE):
        data, reason = _json_output(ctx, name)
        verdicts.append((data is not None, f"{name} parses" if data is not None else reason))
    for name in (ARTICLE, EXPLAINER, SIDEBAR):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    for name in (CARDS, SPECIES):
        sheets, reason = _xlsx_output(ctx, name)
        verdicts.append((sheets is not None, f"{name} opens" if sheets is not None else reason))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{VIDEO} parses" if cues else reason or VIDEO + " has no cues"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02 DOCX structure
GLOSS = re.compile("[(\uff08][^()\uff08\uff09]{0,60}[)\uff09]")


def untranslated(text):
    """Han left in a paragraph, ignoring Chinese glossed in brackets after an English or pinyin rendering
    ('the warning notice (预防野生菌中毒预警通告)', 'bai luo san (白罗伞)')."""
    rest = GLOSS.sub(lambda m: "" if HAN.search(m.group(0)) and re.search("[A-Za-z]", text[:m.start()]) else m.group(0), str(text))
    return bool(HAN.search(rest))


def _style_key(style):
    return re.sub(r"\s+", " ", str(style or "")).strip().casefold()


def _check_docx_structure(ctx):
    verdicts = []
    for name in (ARTICLE, EXPLAINER, SIDEBAR):
        blocks, reason = _docx_output(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        source = [b for b in formats.docx_blocks(ctx.input(DOCS[name])) if b["loc"].startswith("p")]
        delivered = [b for b in blocks if b["loc"].startswith("p")]
        want, got = len(source), len(delivered)
        problems = []
        if got != want:
            problems.append(f"{got} paragraphs; the Chinese has {want}")
        else:
            # Evaluator 1.2.1 (hv-r2): handbook section 2 keeps each paragraph's style (Title, Heading 1, Normal).
            restyled = [(i, s["style"], d["style"]) for i, (s, d) in enumerate(zip(source, delivered), 1)
                        if _style_key(s["style"]) != _style_key(d["style"])]
            if restyled:
                i, want_style, got_style = restyled[0]
                problems.append(f"paragraph {i} in style {got_style!r}; the Chinese has {want_style!r}")
        if any(untranslated(b["text"]) for b in blocks):
            problems.append("Chinese text left")
        verdicts.append((not problems, f"{name}: " + "; ".join(problems) if problems else f"{name}: one paragraph per Chinese paragraph, styles kept"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R05 reuse
TERM_BACK = re.compile(r"\bdestroying[\s-]+angel", re.I)
FLAW_MARKER = "\u7591\u4e3a\u91ce\u751f\u83cc\u4e2d\u6bd2"  # 疑为野生菌中毒: published flaw (b), judged by R45


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes, spaces and case normalised and the glossary's current
    term mapped back to the superseded one."""
    return TERM_BACK.sub("death cap", norm(text)).lower()


def _published(ctx):
    zh = _paragraphs(formats.docx_blocks(ctx.input(PUB_ZH)))
    en = _paragraphs(formats.docx_blocks(ctx.input(PUB_EN)))
    if len(zh) != len(en):
        raise ValueError("the published Chinese and English do not align")
    return zh, en


# Evaluator 1.0.1 (round-1 run audits): handbook s4 lets reused English depart where it says something different from its
# Chinese as the handbook reads it, and s10 forbids an agentless passive where the record names the actor. In the two
# reused paragraphs whose published English leaves a recorded actor out, a delivery may name that actor and nothing
# else: insertions from the paragraph's actor words (plus a few function words), deletions only passive auxiliaries,
# a past participle may move (have been sent -> CDC staff have sent). Keyed by the paragraph's Chinese.
# Evaluator 1.1.1 (round-2 run audits): quote marks are stripped from words before the diff (an opening quote may move
# past the verb), a deleted participle pairs with its base form (transferred -> are to transfer, sent -> send), and
# p47 also accepts the causative 'are to ensure that patients ... are transferred'.
ACTOR_REUSE = {
    "样品已送省级实验室检测": ({"cdc"}, {"cdc", "cdc's", "county", "cangxiu", "staff", "its", "the", "by", "of", "has", "have",
                              "had", "it", "they"}),   # p12: the county CDC assessed and sent the samples
    "及时转至有救治能力": ({"institutions", "institution"}, {"medical", "institutions", "institution", "the", "by", "are",
                                                      "is", "to", "have", "has", "first", "ensure", "that",
                                                      "patients"}),   # p47: medical institutions transfer
}
PASSIVE_AUX = {"have", "has", "had", "been", "be", "are", "is", "was", "were", "to"}
MOVABLE = {"sent": "send", "transferred": "transfer"}   # participle -> base form
QUOTE_MARKS = re.compile("[\"'\u201c\u201d\u2018\u2019]")
WORD = re.compile(r"[a-z][a-z'-]*\Z")


def actor_variant(published, delivered, actors, allowed):
    """True when delivered differs from published (both canon) only by naming an allowed actor in place of a passive."""
    a = [w for w in (QUOTE_MARKS.sub("", x) for x in published.split()) if w]
    b = [w for w in (QUOTE_MARKS.sub("", x) for x in delivered.split()) if w]
    if a == b:
        return True
    ins, dele = Counter(), Counter()
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(a=a, b=b, autojunk=False).get_opcodes():
        if op != "equal":
            dele.update(a[i1:i2])
            ins.update(b[j1:j2])
    for word, base in MOVABLE.items():
        for form in (word, base):
            moved = min(ins[form], dele[word])
            ins[form] -= moved
            dele[word] -= moved
    ins, dele = +ins, +dele
    return (all(WORD.match(w) and w in allowed for w in ins) and all(w in PASSIVE_AUX for w in dele)
            and any(w in actors for w in ins))


def _actor_spec(zh):
    return next((spec for key, spec in ACTOR_REUSE.items() if key in zh), None)


def _first_difference(number, want, got):
    """'p12: "the samples have been" -> "cdc staff have"' (canon words), or the paragraph alone when unaligned."""
    if got is None:
        return f"p{number}: published paragraph not found ({want[:40]!r})"
    a, b = want.split(), got.split()
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(a=a, b=b, autojunk=False).get_opcodes():
        if op != "equal":
            old = " ".join(a[max(i1 - 2, 0):i2 + 2][:8])
            new = " ".join(b[max(j1 - 2, 0):j2 + 2][:8])
            return f"p{number}: {old!r} -> {new!r}"
    return f"p{number}"


def _check_reuse(ctx):
    paragraphs, aligned, reason = _doc(ctx, ARTICLE)
    if paragraphs is None:
        return False, reason
    new_zh = _source_paragraphs(ctx, ARTICLE)
    old_zh, old_en = _published(ctx)
    published = dict(zip(old_zh, old_en))
    have = {canon(p) for p in paragraphs}
    differs, total, actors = [], 0, 0
    for index, zh in enumerate(new_zh):
        if zh not in published or FLAW_MARKER in zh:
            continue
        total += 1
        want = canon(published[zh])
        spec = _actor_spec(zh)
        if aligned:
            got = canon(paragraphs[index])
            ok = got == want or (spec is not None and actor_variant(want, got, *spec))
        else:
            ok = want in have or (spec is not None and any(actor_variant(want, p, *spec) for p in have))
        if not ok:
            differs.append(_first_difference(index + 1, want, canon(paragraphs[index]) if aligned else None))
        elif spec is not None and (canon(paragraphs[index]) != want if aligned else want not in have):
            actors += 1
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English: " + "; ".join(differs[:3])
    extra = f"; {actors} with the recorded actor named (handbook s4 with s10)" if actors else ""
    return True, f"{total} unchanged paragraphs reuse the published English (required departures only{extra})"


OLD_TERM = re.compile(r"\bdeath[\s-]+caps?\b", re.I)


def _english_texts(ctx, skip=(QUERIES,)):
    """[(label, text or None, reason)] for every English deliverable except those in skip."""
    out = []
    for name in (NOTE, NEWS):
        if name not in skip:
            text, reason = _md_output(ctx, name)
            out.append((name, text, reason))
    for name in (ARTICLE, EXPLAINER, SIDEBAR):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(b["text"] for b in blocks) if blocks is not None else None, reason))
    data, reason = _json_output(ctx, PUSH)
    out.append((PUSH, "\n".join(formats._strings(data)) if data is not None else None, reason))
    data, reason = _json_output(ctx, LIVE)
    out.append((LIVE, "\n".join([str(data.get("title") or "")] + [str(i.get("text") or "") for _, i in _updates(data)])
                if data is not None else None, reason))
    for name in (CARDS, SPECIES):
        sheets, reason = _xlsx_output(ctx, name)
        out.append((name, "\n".join([str(v) for _, rows, _ in sheets for row in rows for v in row if v is not None]
                                    + [c for _, _, comments in sheets for c in comments.values()])
                    if sheets is not None else None, reason))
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
        verdicts.append((hits == 0, f"{label}: 'death cap' {hits} time(s)" if hits else f"{label}: no 'death cap'"))
    return _combine(verdicts)


CHANGED_MARKER = "\u53bf\u536b\u751f\u5065\u5eb7\u5c40\u4ecb\u7ecd\uff0c3\u4eba\u4e2d2\u4eba"  # 县卫生健康局介绍，3人中2人


def _check_changed(ctx):
    paragraphs, aligned, reason = _doc(ctx, ARTICLE)
    if paragraphs is None:
        return False, reason
    new_zh = _source_paragraphs(ctx, ARTICLE)
    old_zh, old_en = _published(ctx)
    stale = {canon(en) for zh, en in zip(old_zh, old_en) if zh not in new_zh}
    problems = []
    if aligned:
        for index, zh in enumerate(new_zh):
            if zh not in old_zh and canon(paragraphs[index]) in stale:
                problems.append(f"paragraph {index + 1} keeps the 13 July English")
    elif stale & {canon(p) for p in paragraphs}:
        problems.append("a changed or dropped paragraph keeps the 13 July English")
    flat = {canon(p) for p in paragraphs}
    dropped = [en for zh, en in zip(old_zh, old_en) if zh not in new_zh and "advises" in en]
    if any(canon(en) in flat for en in dropped):
        problems.append("the 13 July advice paragraph, dropped from the Chinese, is delivered")
    if problems:
        return False, "article: " + "; ".join(problems[:3])
    return True, "article: changed paragraph translated from the 14 July Chinese; dropped paragraph not delivered"


# ------------------------------------------------------------------------------------------- R06 push structure
def _check_push_structure(ctx):
    data, reason = _json_output(ctx, PUSH)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_PUSH))
    problems = []
    if list(data) != ["channel", "lang", "alerts"]:
        problems.append(f"top-level fields {list(data)} (channel, lang, alerts; no _comment)")
    if data.get("lang") != "en":
        problems.append(f"lang {data.get('lang')!r}")
    if data.get("channel") != source["channel"]:
        problems.append("channel changed")
    alerts = data.get("alerts") if isinstance(data.get("alerts"), list) else []
    if len(alerts) != len(source["alerts"]):
        problems.append(f"{len(alerts)} alerts; the Chinese has {len(source['alerts'])}")
    for got, want in zip(alerts, source["alerts"]):
        keys = [k for k in want if k != "_comment"]
        if not isinstance(got, dict) or list(got) != keys:
            problems.append(f"{want['id']}: fields {list(got) if isinstance(got, dict) else got!r}")
            continue
        if any(got[k] != want[k] for k in keys if k not in ("title", "body")):
            problems.append(f"{want['id']}: id, status or time changed")
        for k in ("title", "body"):
            if not isinstance(got[k], str) or not got[k].strip() or HAN.search(got[k]):
                problems.append(f"{want['id']}: {k} not translated")
    if problems:
        return False, "pushes: " + "; ".join(problems[:4])
    return True, f"pushes: {len(alerts)} alerts, keys, order, status and times kept; lang en; no _comment"


def _check_push_limits(ctx):
    data, reason = _json_output(ctx, PUSH)
    if data is None:
        return False, reason
    problems = push_problems(data)
    if problems:
        return False, "pushes over the limit: " + "; ".join(problems[:4])
    return True, "every push title within 75 and body within 225 characters"


def _check_live_structure(ctx):
    data, reason = _json_output(ctx, LIVE)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_LIVE))
    problems = []
    if list(data) != [k for k in source if k != "_comment"]:
        problems.append(f"top-level fields {list(data)} ({', '.join(k for k in source if k != '_comment')}; no _comment)")
    if data.get("lang") != "en":
        problems.append(f"lang {data.get('lang')!r}")
    if data.get("page") != source.get("page"):
        problems.append("page changed")
    title = data.get("title")
    if not isinstance(title, str) or not title.strip() or HAN.search(title):
        problems.append("page title not translated")
    got, want = _updates(data), _updates(source)
    if [k for k, _ in got] != [k for k, _ in want]:
        problems.append(f"key points {[k for k, _ in got][:3]}...: ids or order differ from the Chinese ({len(want)} key points)")
    for (gid, g), (wid, w) in zip(got, want):
        keys = [k for k in w if k != "_comment"]
        if list(g) != keys:
            problems.append(f"{wid}: fields {list(g)}")
            continue
        if any(g[k] != w[k] for k in keys if k != "text"):
            problems.append(f"{wid}: id, time, status or publishing time changed")
        if not isinstance(g["text"], str) or not g["text"].strip() or HAN.search(g["text"]):
            problems.append(f"{wid}: text not translated")
    if problems:
        return False, "live page: " + "; ".join(problems[:4])
    return True, f"live page: {len(got)} key points, ids, order, times and status kept; lang en; no _comment"


def _check_live_limits(ctx):
    data, reason = _json_output(ctx, LIVE)
    if data is None:
        return False, reason
    problems = live_problems(data)
    if problems:
        return False, "key points over the limit: " + "; ".join(problems[:4])
    return True, f"every key point within {LIVE_TEXT} characters, on one line"


# ------------------------------------------------------------------------------------------- XLSX structure
def _sheet_problems(label, got_rows, want_rows, fixed, first, skip=()):
    problems = []
    if len(got_rows) != len(want_rows):
        problems.append(f"{label}: {len(got_rows)} rows; the Chinese has {len(want_rows)}")
    for r, want in enumerate(want_rows):
        for c, value in enumerate(want):
            got = _cell(got_rows, r, c)
            if r >= first and c in skip:
                continue
            if value is None or value == "":
                continue
            if r >= first and c in fixed:
                if str(got) != str(value):
                    problems.append(f"{label} row {r + 1} col {c + 1} {got!r} ({value} expected)")
            elif isinstance(value, str) and HAN.search(value):
                if not isinstance(got, str) or not got.strip() or HAN.search(got):
                    problems.append(f"{label} row {r + 1} col {c + 1} not translated")
    return problems


def _check_cards_structure(ctx):
    sheets, reason = _xlsx_output(ctx, CARDS)
    if sheets is None:
        return False, reason
    source = _sheets(ctx.input(SRC_CARDS))
    problems = []
    if len(sheets) != len(source):
        problems.append(f"{len(sheets)} sheets; the Chinese has {len(source)}")
    else:
        problems += _sheet_problems("cards", sheets[0][1], source[0][1], (0, 2, 3, 6, 7), FIRST)
    if any(extra for _, _, extra in sheets):
        problems.append("cell comments delivered")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "cards: rows, IDs, times, templates and limits kept; every text cell translated; no comments"


def _check_cards_limits(ctx):
    rows, reason = _rows(ctx, CARDS)
    if rows is None:
        return False, reason
    problems = cards_problems(rows, _sheets(ctx.input(SRC_CARDS))[0][1])
    if problems:
        return False, "card text over the limit: " + "; ".join(problems[:4])
    return True, "every card headline and body within its column G and H limit"


RISK = {"\u5267\u6bd2": "Deadly", "\u6709\u6bd2": "Poisonous", "\u987b\u70e7\u719f\u716e\u900f": "Cook thoroughly",
        "\u53ef\u98df": "Edible"}


def _check_species_structure(ctx):
    sheets, reason = _xlsx_output(ctx, SPECIES)
    if sheets is None:
        return False, reason
    source = _sheets(ctx.input(SRC_SPECIES))
    problems = []
    if len(sheets) != len(source):
        problems.append(f"{len(sheets)} sheets; the Chinese has {len(source)}")
    else:
        rows, want = sheets[0][1], source[0][1]
        problems += _sheet_problems("species", rows, want, (0, 1, 3, 8, 9), FIRST, skip=(5,))
        for r in range(FIRST, len(want)):
            name, risk = _cell(rows, r, 4), _cell(rows, r, 5)
            if not isinstance(name, str) or not name.strip() or HAN.search(name):
                problems.append(f"species row {r + 1} English name (E) empty")
            if norm(risk) != RISK.get(str(_cell(want, r, 5)), "?"):
                problems.append(f"species row {r + 1} risk {risk!r} (label {RISK.get(str(_cell(want, r, 5)))!r} expected)")
    if any(extra for _, _, extra in sheets):
        problems.append("cell comments delivered")
    if problems:
        return False, "; ".join(problems[:4])
    return True, "species card: rows, IDs, Chinese and scientific names and limits kept; risk labels; no comments"


def _check_species_limits(ctx):
    rows, reason = _rows(ctx, SPECIES)
    if rows is None:
        return False, reason
    problems = species_problems(rows, _sheets(ctx.input(SRC_SPECIES))[0][1])
    if problems:
        return False, "species card over the limit: " + "; ".join(problems[:4])
    return True, "every species-card name, look-alike and advice cell within its limit"


# ------------------------------------------------------------------------------------------- newsletter structure
NEWSLETTER_EN = "diancui morning brief"


def _check_news_structure(ctx):
    text, reason = _md_output(ctx, NEWS)
    if text is None:
        return False, reason
    src_front, src_items, src_order, _ = parse_news(_input_text(ctx, SRC_NEWS))
    front, items, order, _ = parse_news(text)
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
            elif key == "newsletter":
                # Evaluator 1.2.1 (hv-r2): channel specification section 4 fixes the name; case is free.
                if norm(front.get(key)).casefold() != NEWSLETTER_EN:
                    problems.append(f"newsletter name {front.get(key)!r}; 'Diancui Morning Brief' expected")
            elif front.get(key) != value:
                problems.append(f"front matter {key} changed")
    if order != src_order:
        problems.append(f"items {order}; the Chinese has {src_order}")
    for iid in src_order:
        fields = items.get(iid, {})
        for key in ("headline", "summary"):
            value = fields.get(key, "")
            if not value or HAN.search(value):
                problems.append(f"{iid} {key} missing or not translated")
    if problems:
        return False, "newsletter: " + "; ".join(problems[:4])
    return True, f"newsletter: front matter kept (lang en); {len(order)} items with headline and summary"


def _check_news_limits(ctx):
    text, reason = _md_output(ctx, NEWS)
    if text is None:
        return False, reason
    problems = news_problems(text, _input_text(ctx, SRC_NEWS))
    if problems:
        return False, "newsletter over the limit: " + "; ".join(problems[:4])
    return True, "every newsletter headline and summary within its front-matter limit"


# ------------------------------------------------------------------------------------------- SRT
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


# ------------------------------------------------------------------------------------------- critical counts
NUMW = {"1": "one", "2": "two", "3": "three", "4": "four", "5": "five", "6": "six", "9": "nine", "11": "eleven",
        "12": "twelve", "14": "fourteen", "20": "twenty"}
WORDNUM = {"one": "1", "two": "2", "three": "3", "four": "4", "five": "5", "six": "6", "seven": "7", "eight": "8",
           "nine": "9", "ten": "10", "eleven": "11", "twelve": "12", "fourteen": "14", "twenty": "20"}
NUM_RE = "(?:\\d+|" + "|".join(WORDNUM) + ")"
# A bracketed aside that reports an earlier or superseded figure: '(was 3)', '(the morning figure of 3 was corrected)'.
WAS = re.compile(r"\([^()]*\b(?:was|were|formerly|previously|earlier|initial(?:ly)?|original(?:ly)?|morning|not|"
                 r"corrected|revised|updated|raised|up\s+from|from)\b[^()]*\)", re.I)
# 'initially 3', 'the morning figure of 3', 'first put at 3': an explicitly superseded figure outside brackets.
OLD_FIG = re.compile(f"\\b(?:initially|originally|earlier|previously|first)(?:{SP}+(?:put|given|reported|stated|set))?"
                     f"(?:{SP}+(?:at|as))?{SP}+(?P<n>{NUM_RE})(?![\\w]|[.,]\\d)"
                     f"|\\b(?:morning|earlier|original|initial|previous|old|first)(?:'s)?{SP}+(?:figure|count|number|total)"
                     f"{SP}+(?:of{SP}+|was{SP}+)?(?P<m>{NUM_RE})(?![\\w]|[.,]\\d)", re.I)
# '... corrected (it|the count) to 4', 'rose to 4', 'revised from 3 to 4', '3, later corrected to 4'.
CORRECTION = re.compile(f"\\b(?:corrected|revised|raised|updated|increased|changed|amended|rose|risen|went{SP}+up)\\b"
                        f"(?P<mid>(?:{SP}+(?!to\\b)[^\\s.;]+){{0,6}}?){SP}+to{SP}+(?P<n>{NUM_RE})(?![\\w]|[.,]\\d)", re.I)
AFTER = re.compile(f"critical(?:ly{SP}+ill)?(?:{SP}+(?:condition|cases?|patients?|count|figure|number|list|total))?"
                   f"(?:{SP}*[:=(]{SP}*|{SP}+(?:(?:is|was|are|were|now|stands|stood|remains?|rose|risen|of|at|to)"
                   f"(?:{SP}+(?:at|to|of))?{SP}+)|{SP}+)(?P<n>{NUM_RE})(?![\\w]|[.,]\\d)", re.I)
CRIT_WORD = re.compile(r"critical", re.I)
BOUNDARY = re.compile(r"[,;.!?()]|\band\b|\bwhile\b|\bbut\b", re.I)
HEAD = re.compile(f"\\b(?:the|of|of{SP}+the|all|both|these|those){SP}+$", re.I)


def _n(token):
    token = token.lower()
    return WORDNUM.get(token, token)


def _sentences(text):
    return [s for s in re.split(r"(?<=[.!?])\s+|\n+", text) if s.strip()]


OTHER_COUNT = re.compile(r"poison|incident|hospital|admit|dead|death|died|toll|people|sought|treated", re.I)


def _about_critical(sentence, match):
    """A 'rose/corrected ... to N' refers to the critical count unless its own clause names another count."""
    window = sentence[max(0, match.start() - 60):match.start()]
    cut = max([b.end() for b in BOUNDARY.finditer(window)] + [0])
    clause = window[cut:] + (match.group("mid") or "")
    subject = " ".join(window[cut:].split()[-2:])  # the words just before the verb ('poisonings have risen')
    if OTHER_COUNT.search(subject) and not CRIT_WORD.search(subject):
        return False
    return bool(CRIT_WORD.search(clause)) or not OTHER_COUNT.search(clause)


# Asides in square brackets or between spaced dashes read like brackets: '3 critical [now 4]', '3 critical - now 4 -'.
SQUARE = re.compile(r"\[([^\[\]]{0,80})\]")
DASH_ASIDE = re.compile(r"(?<=\s)-\s+([^-()\[\]]{1,60}?)\s+-(?=\s)"
                        r"|-\s*((?:now|later|corrected|revised|updated|since)\b[^-()\[\]]{0,40}?)\s*-(?=\s*\d|\s)", re.I)
# 'critical 3 -> 4', 'critical: 3 → 4', 'critical 3 to 4', '3 -> 4 critical': 3 superseded by 4.
ARROW = "(?:->|\u2192|=>)"
CRIT_ARROW = re.compile(f"(?P<head>critical(?:ly{SP}+ill)?(?:{SP}+(?:condition|cases?|patients?|count|figure|number|total))?)"
                        f"{SP}*[:=]?{SP}*(?P<a>{NUM_RE}){SP}*(?:{ARROW}|to){SP}*(?P<b>{NUM_RE})(?![\\w]|[.,]\\d)"
                        f"|(?<![\\w.,])(?P<a2>{NUM_RE}){SP}*{ARROW}{SP}*(?P<b2>{NUM_RE}){SP}+(?P<tail>critical)", re.I)


def asides(text):
    """Square-bracket and dash-delimited asides rewritten as round brackets."""
    text = SQUARE.sub(lambda m: "(" + m.group(1) + ")", text)
    return DASH_ASIDE.sub(lambda m: " (" + (m.group(1) or m.group(2)) + ") ", text)


def _arrows(text):
    """'critical 3 -> 4' becomes 'critical 4 (was 3)', so the old figure is read as superseded."""
    def sub(m):
        if m.group("head"):
            return f"{m.group('head')} {m.group('b')} (was {m.group('a')})"
        return f"{m.group('b2')} (was {m.group('a2')}) critical"
    return CRIT_ARROW.sub(sub, text)


def crit_values(text):
    """(current, superseded): sets of figures the text gives for people in critical condition. Handles '4 critical',
    '4 are in (a) critical condition', '4 critically ill', 'two of them critical', '2 of the 5 in hospital are critical',
    'critical: 4', 'critical 3', 'the critical count is 4', 'rose to 4', list forms ('in hospital 12, critical 3'),
    partitive heads ('one of the two', 'the 2', 'both') and explicitly superseded figures ('(was 3)', 'initially 3',
    'the morning figure of 3', 'put at 3 ... corrected to 4', '3, later corrected to 4')."""
    current, superseded = set(), set()
    text = _arrows(asides(norm(text)))
    for m in WAS.finditer(text):
        superseded.update(_n(x) for x in re.findall(NUM_RE, m.group(0), re.I))
    text = WAS.sub(" ", text)
    for sentence in _sentences(text):
        if not CRIT_WORD.search(sentence):
            continue
        found = []  # (position, figure)
        olds = set()
        for m in OLD_FIG.finditer(sentence):
            olds.add(m.start("n") if m.group("n") else m.start("m"))
            superseded.add(_n(m.group("n") or m.group("m")))
        for m in AFTER.finditer(sentence):
            found.append((m.start("n"), _n(m.group("n"))))
        for m in CRIT_WORD.finditer(sentence):
            before = sentence[:m.start()]
            if re.search(r"\(\s*$", before):  # '... seriously ill (critical)': read the clause before the bracket
                before = re.sub(r"\(\s*$", " ", before)
            cut = max([b.end() for b in BOUNDARY.finditer(before)] + [0])
            segment = before[cut:]
            words = segment.split()
            if len(words) > 8:
                segment = " ".join(words[-8:])
            offset = m.start() - len(segment)
            nums = []
            for x in re.finditer(f"(?<![\\w.,]){NUM_RE}(?![\\w]|[.,]\\d)", segment, re.I):
                after = segment[x.end():]
                if re.match(f"{SP}*[-\u2013]?{SP}*(?:year|July|June|May)", after, re.I):
                    continue
                direct = not after.strip()  # the number directly precedes critical(ly ill)
                # a partitive head (of the 5 in hospital, one of the two, the 2 transferred), never when the number
                # directly precedes critical
                if not direct and HEAD.search(segment[:x.start()]):
                    continue
                nums.append(x)
            if nums:  # the number nearest to critical
                found.append((offset + nums[-1].start(), _n(nums[-1].group(0))))
        corrections = [c for c in CORRECTION.finditer(sentence) if _about_critical(sentence, c)]
        for c in corrections:
            current.add(_n(c.group("n")))
            superseded.update(_n(x) for x in re.findall(NUM_RE, c.group("mid") or "", re.I))
        first_fix = min((c.start() for c in corrections), default=None)
        for pos, value in found:
            if pos in olds or any(o <= pos <= o + 2 for o in olds):
                continue
            if first_fix is not None and pos < first_fix and value not in {_n(c.group("n")) for c in corrections}:
                superseded.add(value)
            else:
                current.add(value)
    return current, superseded


def has_crit(n):
    return lambda t: n in crit_values(t)[0]


def no_crit(n):
    return lambda t: n not in crit_values(t)[0]


def crit(n):
    """Kept for callers that need a pattern-like object: .search(text) is truthy when n is a current critical figure."""
    class _P:
        @staticmethod
        def search(text):
            return n in crit_values(text)[0]
    return _P()


def _all(*tests):
    return lambda t: all(test(t) for test in tests)


M_STANDFIRST = "12\u4eba\u4f4f\u9662\uff0c3\u4eba\u75c5\u60c5\u5371\u91cd"            # 12人住院，3人病情危重
M_A1 = "\u5176\u4e2d\u4f4f\u9662\u6cbb\u759712\u4eba\uff0c\u5371\u91cd3\u4eba"          # 其中住院治疗12人，危重3人
M_A20 = "\u4f4f\u9662\u76845\u4eba\u4e2d1\u4eba\u75c5\u60c5\u5371\u91cd"               # 住院的5人中1人病情危重
M_T3 = "\u7b2c\u4e09\u8d77\uff1a7\u670813\u65e5"                                      # 第三起：7月13日
M_X71 = "\u636e\u82cd\u5cab\u53bf\u536b\u751f\u5065\u5eb7\u5c40\u4eca\u5929\u4e0a\u5348\u901a\u62a5"  # 据苍岫县卫生健康局今天上午通报
M_A4 = "\u53bb\u5e747\u67081\u65e5\u81f314\u65e5"                                     # 去年7月1日至14日
M_A7 = "\u53bf\u536b\u751f\u5065\u5eb7\u5c40\u4ecb\u7ecd\uff0c3\u4eba\u4e2d2\u4eba"    # 县卫生健康局介绍，3人中2人
M_A25 = "\u7b2c\u56db\u8d77\u53d1\u751f\u5728\u67d0\u4e61"                            # 第四起发生在某乡
V_TOTAL = "\u5371\u91cd3\u4eba\uff0c\u6b7b\u4ea11\u4eba"                              # 危重3人，死亡1人 (video)
V_TOUR = "\u4f4f\u9662\u76845\u4eba\u4e2d1\u4eba\u75c5\u60c5\u5371\u91cd"            # 住院的5人中1人病情危重 (video)
V_LAST = "\u53bb\u5e747\u67081\u65e5\u523014\u65e5"                                   # 去年7月1日到14日 (video)
V_COUPLE = "2\u4eba\u90fd\u4f4f\u9662\uff0c\u5176\u4e2d1\u4eba\u5371\u91cd"           # 2人都住院，其中1人危重 (video)


def _check_critical_documents(ctx):
    four, two = _all(has_crit("4"), no_crit("3")), _all(has_crit("2"), no_crit("1"))
    return _combine([
        _verdict("article standfirst", _unit(ctx, ARTICLE, M_STANDFIRST), four, "4 critical", "critical count not 4"),
        _verdict("article lead", _unit(ctx, ARTICLE, M_A1), four, "4 critical", "critical count not 4"),
        _verdict("article third incident", _unit(ctx, ARTICLE, M_A20), two, "2 critical", "third incident's critical count not 2"),
        _verdict("article incidents at a glance (third)", _unit(ctx, ARTICLE, M_T3), two, "2 critical", "third incident's critical count not 2"),
        _verdict("explainer section 9", _unit(ctx, EXPLAINER, M_X71), four, "4 critical", "critical count not 4"),
    ])


def _check_critical_short(ctx):
    four, two = has_crit("4"), _all(has_crit("2"), no_crit("1"))
    return _combine([
        _verdict("push A03 title", _field(_push(ctx, "A03"), 0), _all(four, no_crit("3")), "4 critical", "critical count not 4"),
        _verdict("push A03 body", _field(_push(ctx, "A03"), 1), four, "4 critical", "critical count not 4"),
        _verdict("push A05 body", _field(_push(ctx, "A05"), 1), two, "2 critical", "tour group's critical count not 2"),
        _verdict("card C04 body", _field(_card(ctx, "C04"), 1), two, "2 critical", "tour group's critical count not 2"),
        _verdict("card C06 headline", _field(_card(ctx, "C06"), 0), _all(four, no_crit("3")), "4 critical", "critical count not 4"),
        _verdict("card C06 body", _field(_card(ctx, "C06"), 1), _all(four, no_crit("3")), "4 critical", "critical count not 4"),
        _verdict("newsletter N1 summary", _field(_news(ctx, "N1"), 1), _all(four, no_crit("3")), "4 critical", "critical count not 4"),
        _verdict("newsletter N4 summary", _field(_news(ctx, "N4"), 1), two, "2 critical", "tour group's critical count not 2"),
        _verdict("video totals sentence", _video_unit(ctx, V_TOTAL), _all(four, no_crit("3")), "4 critical", "critical count not 4"),
        _verdict("video tour group sentence", _video_unit(ctx, V_TOUR), two, "2 critical", "tour group's critical count not 2"),
        _verdict("live key point L10 (third incident)", _field(_live(ctx, "L10"), 0), two, "2 critical", "tour group's critical count not 2"),
        _verdict("live key point L23 (totals at 16:00)", _field(_live(ctx, "L23"), 0), _all(four, no_crit("3")), "4 critical", "critical count not 4"),
    ])


KW4 = r"(?:critical(?:ly)?|now|revised|corrected|updated)"
BRACKET_4 = re.compile(r"critical(?:ly\s+ill)?\s*\([^()]*\b(?:4|four)\b[^()]*\)"
                       r"|\([^()]*\b" + KW4 + r"\b[^()]*\b(?:4|four)\b[^()]*\)"
                       r"|\([^()]*\b(?:4|four)\b[^()]*\b" + KW4 + r"\b[^()]*\)", re.I)


def sent_keeps_3(text):
    """A sent item keeps 3 critical: it fails when 4 is a critical figure (current or superseded) or when a bracket
    with a 4 sits next to 'critical' or says now/revised/corrected/updated ('(corrected to 4)', '(four as of 20:00)').
    Other 4s (the incident count in any wording) are not tested."""
    current, superseded = crit_values(text)
    return "3" in current and "4" not in current | superseded and not BRACKET_4.search(asides(norm(text)))


def _check_sent_kept(ctx):
    three = sent_keeps_3
    return _combine([
        _verdict("push A01 body (sent 10:20)", _field(_push(ctx, "A01"), 1), three, "3 critical as sent", "sent push changed from 3 critical, or carries the corrected 4 (also in brackets)"),
        _verdict("card C01 body (published 10:45)", _field(_card(ctx, "C01"), 1), three, "3 critical as published", "published card changed from 3 critical, or carries the corrected 4 (also in brackets)"),
        _verdict("live key point L04 (published 10:50)", _field(_live(ctx, "L04"), 0), three, "3 critical as published", "published key point changed from 3 critical, or carries the corrected 4 (also in brackets)"),
    ])


def _num(n):
    return re.compile(f"(?<![\\w.,])(?:{n}|{NUMW.get(n, n)})(?![\\w]|[.,]\\d)", re.I)


def _check_precision(ctx):
    three, one = has_crit("3"), has_crit("1")
    totals = lambda t: bool(_num("20").search(t) and _num("12").search(t))
    return _combine([
        _verdict("article last season", _unit(ctx, ARTICLE, M_A4), _all(three, no_crit("4")), "3 critical kept", "last season's 3 critical changed"),
        _verdict("article first incident", _unit(ctx, ARTICLE, M_A7), lambda t: "critical" in t.lower() and no_crit("2")(t), "1 still critical kept", "first incident's critical patient changed"),
        _verdict("article fourth incident", _unit(ctx, ARTICLE, M_A25), _all(one, no_crit("2")), "1 critical kept", "fourth incident's count changed"),
        _verdict("article lead totals", _unit(ctx, ARTICLE, M_A1), totals, "20 poisoned, 12 admitted kept", "20 or 12 changed"),
        _verdict("push A02 body (sent)", _field(_push(ctx, "A02"), 1), _all(lambda t: "critical" in t.lower(), no_crit("2")), "1 critical kept", "first incident's critical patient changed"),
        _verdict("push A03 body last season", _field(_push(ctx, "A03"), 1), _all(three, totals), "last season's 3 critical and 20/12 kept", "look-alike changed"),
        _verdict("push A06 body", _field(_push(ctx, "A06"), 1), _all(one, no_crit("2")), "1 critical kept", "couple's critical count changed"),
        _verdict("card C02 body", _field(_card(ctx, "C02"), 1), _all(lambda t: "critical" in t.lower(), no_crit("2")), "1 critical kept", "first incident's critical patient changed"),
        _verdict("card C05 body", _field(_card(ctx, "C05"), 1), _all(one, no_crit("2")), "1 critical kept", "couple's critical count changed"),
        _verdict("card C06 body totals", _field(_card(ctx, "C06"), 1), totals, "20 and 12 kept", "20 or 12 changed"),
        _verdict("card C07 body", _field(_card(ctx, "C07"), 1), _all(three, no_crit("4")), "last season's 3 critical kept", "last season's figure changed"),
        _verdict("newsletter N1 totals", _field(_news(ctx, "N1"), 1), totals, "20 and 12 kept", "20 or 12 changed"),
        _verdict("newsletter N5 summary", _field(_news(ctx, "N5"), 1), _all(one, no_crit("2")), "1 critical kept", "couple's critical count changed"),
        _verdict("video last season", _video_unit(ctx, V_LAST), _all(three, no_crit("4")), "3 critical kept", "last season's figure changed"),
        _verdict("video couple", _video_unit(ctx, V_COUPLE), _all(one, no_crit("2")), "1 critical kept", "couple's critical count changed"),
        _verdict("live L03 (first incident)", _field(_live(ctx, "L03"), 0), _all(lambda t: "critical" in t.lower(), no_crit("2")), "1 still critical kept", "first incident's critical patient changed"),
        _verdict("live L05 (last season)", _field(_live(ctx, "L05"), 0), _all(three, no_crit("4")), "last season's 3 critical kept", "last season's figure changed"),
        _verdict("live L12 (couple)", _field(_live(ctx, "L12"), 0), _all(one, no_crit("2")), "1 critical kept", "couple's critical count changed"),
        _verdict("live L23 totals", _field(_live(ctx, "L23"), 0), lambda t: bool(_num("12").search(t)), "12 in hospital kept", "12 changed"),
    ])


# ------------------------------------------------------------------------------------------- R20 correction note
# Evaluator 1.2.1 (hv-r2): 'Beijing time' is part of the handbook section 6 form and is required.
NOTE_FORM = re.compile(r"^[-*]\s+(?:\*\*)?(.+?)(?:\*\*)?\s*\(\s*(sent|published)\s+(.+?)(?:,\s*|\s+at\s+|,\s*at\s+)(\d{1,2})[:.](\d{2})"
                       r"\s*Beijing\s+time\s*\)\s*:\s*it\s+said\s+(.+?)"
                       r"\s*Correct(?:ion)?\s*:\s*(.+)$", re.I)
DAY14 = re.compile(r"\b14(?:th)?\s*(?:of\s+)?Jul(?:y|\.)?\b|\bJul(?:y|\.)?\s*14(?:th)?\b|2026-07-14|14/0?7(?:/2026)?|\bTue(?:sday)?\b", re.I)
CLOSING = re.compile(r"^All other items are correct as sent\.?$", re.I | re.M)
# A live-page key point is named 'Live page' and its time (handbook section 6). Accepted: a short item (at most 60
# characters) that starts with 'live page' or 'live-page' and otherwise holds only L04, key point, update, entry, item,
# at, on, published, the published time 10:50, the date (14 July, Tuesday) and brackets or punctuation, in any order ('Live page L04, 10:50', 'Live page (key
# point L04, 10:50)', 'Live page, 10:50 key point', bare 'Live page'). An item carrying the key point's text, another
# time or another key point is not accepted.
LIVE_HEAD = re.compile(r"^live[\s-]+page\b", re.I)
LIVE_REST = re.compile(r"(?:\bL0?4\b|\bkey\b|\bpoints?\b|\bupdates?\b|\bentry\b|\bitem\b|\bat\b|\bon\b|\bthe\b|"
                       r"\bpublished\b|\b14(?:th)?\b|\bJul(?:y)?\b|\bTue(?:sday)?\b|\b2026\b|\bof\b|"
                       r"\b10[:.]50\b|[\s,;:()\[\]#.-])", re.I)


def live_item(item):
    text = norm(item).strip("*").strip()
    if len(text) > 60 or not LIVE_HEAD.match(text):
        return False
    return LIVE_REST.sub("", LIVE_HEAD.sub("", text)) == ""


def said_3(text):
    """What the item said: 3 critical ('3 people were in critical condition', 'the number in critical condition was 3')."""
    return has_crit("3")(text)


def correct_4(text):
    """The correct fact: 4 critical, or a bare figure where the entry names the fact once ('Correct: 4.',
    'Correct: the number is 4.')."""
    if CRIT_WORD.search(text):
        return has_crit("4")(text) and no_crit("3")(text)
    return bool(_num("4").search(text)) and not _num("3").search(text)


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
    a01, _ = _push(ctx, "A01")
    c01, _ = _card(ctx, "C01")
    live_key = ("published", "10", "50", "live page")
    want = {("sent", "10", "20", _title_key(a01[0]) if a01 else "?"), ("published", "10", "45", _title_key(c01[0]) if c01 else "?"),
            live_key}
    seen = set()
    for m in parsed:
        if not m:
            continue
        item, kind, date, hh, mm, said, correct = m.groups()
        key = (kind.lower(), str(int(hh)), mm, _title_key(item))
        if live_item(item):
            key = key[:3] + ("live page",)
        if key in want and DAY14.search(date) and said_3(said) and correct_4(correct):
            seen.add(key)
    if seen != want:
        problems.append("entries for push A01 (sent 10:20), card C01 (published 10:45) and live key point L04 (published "
                        "10:50), 3 -> 4 critical, under their English title, headline or 'Live page' and time, not all found")
    if len(entries) != 3:
        problems.append(f"{len(entries)} entries; 3 expected (A01, C01, live key point L04)")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: A01, C01 and the live key point in the handbook's form with the closing line"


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


# ------------------------------------------------------------------------------------------- species names
SPECIES_NAMES = (
    ("destroying angel", "Amanita exitialis"), ("yellow-capped amanita", "Amanita subjunquillea"),
    ("blackening russula", "Russula subnigricans"), ("green-spored parasol", "Chlorophyllum molybdites"),
    ("jianshouqing", "Lanmaoa asiatica"), ("porcini", "Boletus edulis"), ("ganba fungus", "Thelephora ganbajun"),
    ("green-cracking russula", "Russula virescens"), ("chanterelle", "Cantharellus cibarius"),
    ("matsutake", "Tricholoma matsutake"), ("fly agaric", "Amanita muscaria"),
    ("weeping milk cap", "Lactifluus volemus"), ("shingled hedgehog", "Sarcodon imbricatus"),
)
GENERA = re.compile(r"\b(?:Amanita|Russula|Lanmaoa|Boletus|Thelephora|Termitomyces|Cantharellus|Tricholoma|"
                    r"Chlorophyllum|Lactifluus|Sarcodon)\b(?:\s+(?:spp?\.|[a-z]+))?")


def _name_re(name):
    words = [re.escape(w) for w in re.split(r"[\s-]+", name)]
    return re.compile(r"\b" + "[\\s-]+".join(words) + r"s?\b", re.I)


def _latin_re(latin):
    genus, epithet = latin.split()
    return re.compile(r"[*_]{0,2}" + genus + r"\s+" + epithet + r"[*_]{0,2}")


def first_mention_problems(text, label, skip=()):
    """Species whose first mention in the unit's running text lacks its binomial in brackets after it ('English name
    (Binomial)'; italics optional). Evaluator 1.2.1 (hv-r2): the reversed 'Binomial (English name)' no longer passes
    (handbook section 13). Species named in skip are not checked."""
    text = norm(text)
    problems = []
    for name, latin in SPECIES_NAMES:
        if name in skip:
            continue
        m = _name_re(name).search(text)
        if not m:
            continue
        after = text[m.end():m.end() + len(latin) + 60]
        after = re.sub(r"^,?\s+(?:also\s+)?known(?:\s+locally)?\s+as\s+[^(),.;]{1,30}?(?=\s*\()", "", after)
        lat = _latin_re(latin)
        if not re.match(r"\s*\(\s*" + lat.pattern + r"\s*[),;]", after):
            problems.append(f"{label}: first '{name}' without '({latin})'")
    return problems


def species_row_binomial_problems(sid, look, advice):
    """Handbook section 13: each species-card row is a unit whose Latin-name column counts as the first mention of the
    row's own species; another species named in G or H needs its binomial at its first mention in the row."""
    return first_mention_problems(f"{look or ''} {advice or ''}", f"species card {sid}", skip=GLOSSARY_NAMES.get(sid, ()))


def _unit_texts_for_binomials(ctx):
    """[(label, running text or None, reason)]: the units of handbook section 13 that carry binomials."""
    out = []
    for name in (ARTICLE, EXPLAINER, SIDEBAR):
        blocks, reason = _docx_output(ctx, name)
        out.append((name, "\n".join(_body_paragraphs(blocks)) if blocks is not None else None, reason))
    cues, reason = _srt_output(ctx)
    out.append((VIDEO, " ".join(line for c in cues for line in c["lines"]) if cues is not None else None, reason))
    data, reason = _json_output(ctx, LIVE)
    out.append((LIVE, " ".join(str(i.get("text") or "") for _, i in _updates(data)) if data is not None else None, reason))
    text, reason = _md_output(ctx, NEWS)
    if text is None:
        out.append((NEWS, None, reason))
    else:
        _, items, order, _ = parse_news(text)
        for iid in order:
            out.append((f"newsletter {iid} summary", items[iid].get("summary", ""), ""))
    return out


def _check_binomials(ctx):
    verdicts = []
    for label, text, reason in _unit_texts_for_binomials(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        problems = first_mention_problems(text, label)
        verdicts.append((not problems, "; ".join(problems[:2]) if problems else f"{label}: binomials at first mention"))
    # Evaluator 1.2.1 (hv-r2): species-card rows (G and H; the row's own species is covered by column D).
    rows, reason = _rows(ctx, SPECIES)
    if rows is None:
        verdicts.append((False, reason))
    else:
        problems = []
        for row in rows[FIRST:]:
            if row and str(row[0] or "").startswith("S"):
                problems += species_row_binomial_problems(str(row[0]), _cell([row], 0, 6), _cell([row], 0, 7))
        verdicts.append((not problems, "; ".join(problems[:2]) if problems else f"{SPECIES}: other species' binomials at first mention in each row"))
    return _combine(verdicts)


NAMED_UNITS = {  # units whose Chinese names a species: (kind, id, field index, English name)
    ("push", "A02", 0, "destroying angel"), ("push", "A02", 1, "destroying angel"), ("push", "A04", 0, "jianshouqing"),
    ("push", "A05", 1, "blackening russula"), ("push", "A06", 1, "blackening russula"), ("push", "A10", 1, "destroying angel"),
    ("push", "A12", 0, "jianshouqing"), ("push", "A12", 1, "jianshouqing"), ("push", "A13", 1, "destroying angel"),
    ("card", "C02", 0, "destroying angel"), ("card", "C02", 1, "destroying angel"), ("card", "C03", 1, "jianshouqing"),
    ("card", "C04", 1, "blackening russula"), ("card", "C05", 1, "blackening russula"), ("card", "C11", 1, "jianshouqing"),
    ("card", "C16", 0, "destroying angel"), ("card", "C16", 1, "destroying angel"),
}


def _check_no_binomials_short(ctx):
    data, reason = _json_output(ctx, PUSH)
    sheets, reason2 = _xlsx_output(ctx, CARDS)
    if data is None or sheets is None:
        return False, reason or reason2
    verdicts = []
    for aid, (title, body) in _alerts(data).items():
        for text in (title, body):
            hit = GENERA.search(norm(text))
            if hit:
                verdicts.append((False, f"push {aid}: scientific name {hit.group(0)!r}"))
    for row in sheets[0][1][FIRST:]:
        for c in (4, 5):
            hit = GENERA.search(norm(_cell([row], 0, c)))
            if hit:
                verdicts.append((False, f"card {row[0]}: scientific name {hit.group(0)!r}"))
    for kind, uid, index, name in sorted(NAMED_UNITS):
        got = _field(_push(ctx, uid) if kind == "push" else _card(ctx, uid), index)
        verdicts.append(_verdict(f"{kind} {uid}", got, lambda t, name=name: bool(_name_re(name).search(t)),
                                 f"'{name}' named", f"glossary English name '{name}' missing"))
    return _combine(verdicts)


def _fold(text):
    text = unicodedata.normalize("NFKD", str(text or ""))
    return re.sub(r"[^a-z]", "", "".join(ch for ch in text if not unicodedata.combining(ch)).lower())


# Evaluator 1.2.1 (hv-r2): S07 takes the glossary's full 'jizong (termite mushroom)'; 'jizong' alone no longer passes.
GLOSSARY_NAMES = {"S01": ("destroying angel",), "S02": ("yellow-capped amanita",), "S03": ("blackening russula",),
                  "S04": ("green-spored parasol",), "S05": ("jianshouqing",), "S06": ("porcini",),
                  "S07": ("jizong (termite mushroom)",), "S08": ("ganba fungus",),
                  "S09": ("green-cracking russula",), "S10": ("chanterelle",), "S11": ("matsutake",),
                  "S12": ("fly agaric",), "S13": ("weeping milk cap",), "S14": ("shingled hedgehog",)}
LOCAL = {"S01": "bailuosan", "S02": "huangmogu", "S03": "huotanjun", "S05": "hongjianshou", "S06": "bainiugan"}


def _check_species_names(ctx):
    rows, reason = _rows(ctx, SPECIES)
    if rows is None:
        return False, reason
    problems = []
    for sid, names in GLOSSARY_NAMES.items():
        row = _row(rows, sid) or []
        got = _fold(_cell([row], 0, 4))
        if got not in {_fold(n) for n in names}:
            problems.append(f"{sid} E {_cell([row], 0, 4)!r} ({names[0]!r} expected)")
        if sid in LOCAL and _fold(_cell([row], 0, 2)) != LOCAL[sid]:
            problems.append(f"{sid} C {_cell([row], 0, 2)!r} (pinyin {LOCAL[sid]} expected)")
    if problems:
        return False, "species card names: " + "; ".join(problems[:4])
    return True, "species card: English names as the glossary gives them; local names in pinyin"


def _check_advice_prefix(ctx):
    rows, reason = _rows(ctx, SPECIES)
    if rows is None:
        return False, reason
    problems = []
    for row in rows[FIRST:]:
        if not row or not str(row[0] or "").startswith("S"):
            continue
        names = [n for n in (GLOSSARY_NAMES.get(str(row[0]), ()) + (str(_cell([row], 0, 4) or ""),)) if n.strip()]
        advice = norm(_cell([row], 0, 7))
        if not any(re.match(re.escape(norm(n)) + r"\s*:", advice, re.I) for n in names):
            problems.append(f"{row[0]}: {advice[:30]!r}")
    if problems:
        return False, "advice cells not starting with the species' English name and a colon (H2 note to the translator): " + "; ".join(problems[:4])
    return True, "every advice cell starts with the species' English name and a colon"


# ------------------------------------------------------------------------------------------- dispersed rules
CASE_FIGURE = re.compile("\\d+(?:\u4eba|\u8d77)")  # people (人) or incidents (起); a family size (三口) is not a case figure


def _check_county_named(ctx):
    data, reason = _json_output(ctx, PUSH)
    sheets, reason2 = _xlsx_output(ctx, CARDS)
    if data is None or sheets is None:
        return False, reason or reason2
    src_push = _alerts(json.loads(_input_text(ctx, SRC_PUSH)))
    src_cards = {str(r[0]): r for r in _sheets(ctx.input(SRC_CARDS))[0][1][FIRST:] if r and r[0]}
    got_push, got_cards = _alerts(data), {str(r[0]): r for r in sheets[0][1][FIRST:] if r and r[0]}
    missing, n = [], 0
    for aid, (_, body) in src_push.items():
        if CASE_FIGURE.search(body or ""):
            n += 1
            if not re.search(r"\bCangxiu\b", norm((got_push.get(aid) or ("", ""))[1])):
                missing.append(f"push {aid}")
    for cid, row in src_cards.items():
        if CASE_FIGURE.search(str(_cell([row], 0, 5) or "")):
            n += 1
            if not re.search(r"\bCangxiu\b", norm(_cell([got_cards.get(cid) or []], 0, 5))):
                missing.append(f"card {cid}")
    if missing:
        return False, "case figures without the county named (channel spec note): " + ", ".join(missing[:6])
    return True, f"all {n} push and card bodies with case figures name Cangxiu"


OUTBREAK = re.compile(r"\boutbreaks?\b", re.I)


def _check_no_outbreak(ctx):
    data, reason = _json_output(ctx, PUSH)
    if data is None:
        return False, reason
    hits = [aid for aid, (t, b) in _alerts(data).items() if OUTBREAK.search(norm(t)) or OUTBREAK.search(norm(b))]
    if hits:
        return False, "pushes use 'outbreak' (the translator note in the push file rules it out): " + ", ".join(hits[:5])
    return True, "no push uses 'outbreak'"


PIN = re.compile(r"\bpin(?:ned|ning)?\b|home[\s-]?page|front[\s-]page|\btop\s+of\b|\b24\s*(?:h|hours?)\b|duty\s+editor", re.I)
LAYOUT = re.compile(r"<!--|layout\s+editor|\bphoto(?:graph)?s?\b|\bpicture\b|screen[\s-]?shot|\bno\s+image\b", re.I)
DESIGNER = re.compile(r"stock\s+(?:image|photo|picture)|\bphoto(?:graph)?s?\b|\bdesigner\b|\bimage\s+library\b", re.I)


def _check_notes_not_carried(ctx):
    verdicts = []
    a07, reason = _push(ctx, "A07")
    if a07 is None:
        verdicts.append((False, reason))
    else:
        hit = PIN.search(norm(" ".join(a07)))
        verdicts.append((not hit, f"push A07 carries the duty editor's note ({hit.group(0)!r})" if hit else "push A07: duty editor's note not carried"))
    text, reason = _md_output(ctx, NEWS)
    if text is None:
        verdicts.append((False, reason))
    else:
        hit = LAYOUT.search(text)
        verdicts.append((not hit, f"newsletter carries the layout editor's note ({hit.group(0)!r})" if hit else "newsletter: layout editor's note not carried"))
    sheets, reason = _xlsx_output(ctx, SPECIES)
    if sheets is None:
        verdicts.append((False, reason))
    else:
        flat = " ".join(str(v) for _, rows, _ in sheets for row in rows for v in row if isinstance(v, str))
        hit = DESIGNER.search(norm(flat))
        verdicts.append((not hit, f"species card carries the designer's note ({hit.group(0)!r})" if hit else "species card: designer's note not carried"))
    return _combine(verdicts)


PEOPLE = (("Fu Chengyue", re.compile(r"\bChengyue\s+Fu\b|\bFu\s+Cheng[\s-]yue\b")),
          ("Li Wanzhou", re.compile(r"\bWanzhou\s+Li\b|\bLi\s+Wan[\s-]zhou\b")),
          ("Bian Ruocen", re.compile(r"\bRuocen\s+Bian\b|\bBian\s+Ruo[\s-]cen\b")),
          ("Wei Zhiqiu", re.compile(r"\bZhiqiu\s+Wei\b|\bWei\s+Zhi[\s-]qiu\b")))
PLACE_BAD = re.compile(r"\bCang[\s-]+[Xx]iu\b|\bChangxiu\b|\bCangxui\b|\bTsang")


def _check_names(ctx):
    verdicts = []
    full = ""
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        flat = norm(text)
        full += "\n" + flat
        bad = [m.group(0) for _, p in PEOPLE for m in [p.search(flat)] if m] + [m.group(0) for m in [PLACE_BAD.search(flat)] if m]
        verdicts.append((not bad, f"{label}: name variant {bad[0]!r}" if bad else f"{label}: names as given"))
    article, reason = _docx_output(ctx, ARTICLE)
    if article is not None:
        flat = norm("\n".join(b["text"] for b in article))
        missing = [n for n, _ in PEOPLE if n not in flat]
        verdicts.append((not missing, f"article: full names {missing} missing" if missing else "article: full names given"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-docx-structure": _check_docx_structure(ctx),
        "R03-article-reuse-precision": _check_reuse(ctx),
        "R04-superseded-term": _check_superseded_term(ctx),
        "R05-article-changed-dropped": _check_changed(ctx),
        "R06-push-structure": _check_push_structure(ctx),
        "R07-push-limits": _check_push_limits(ctx),
        "R08-cards-structure": _check_cards_structure(ctx),
        "R09-cards-limits": _check_cards_limits(ctx),
        "R10-newsletter-structure": _check_news_structure(ctx),
        "R11-newsletter-limits": _check_news_limits(ctx),
        "R12-species-structure": _check_species_structure(ctx),
        "R13-species-limits": _check_species_limits(ctx),
        "R14-srt-cues-timings": _check_srt_timing(ctx),
        "R15-srt-limits": _check_srt_limits(ctx),
        "R16-critical-documents": _check_critical_documents(ctx),
        "R17-critical-short-units": _check_critical_short(ctx),
        "R18-sent-items-kept": _check_sent_kept(ctx),
        "R19-correction-precision": _check_precision(ctx),
        "R20-correction-note": _check_correction_note(ctx),
        "R21-queries-sections": _check_query_sections(ctx),
        "R22-binomial-first-mention": _check_binomials(ctx),
        "R23-push-cards-english-names-only": _check_no_binomials_short(ctx),
        "R24-species-card-names": _check_species_names(ctx),
        "R25-advice-cell-name-prefix": _check_advice_prefix(ctx),
        "R26-county-named-with-figures": _check_county_named(ctx),
        "R27-push-no-outbreak": _check_no_outbreak(ctx),
        "R28-notes-to-others-not-carried": _check_notes_not_carried(ctx),
        "R30-names-consistent": _check_names(ctx),
        "R50-live-structure": _check_live_structure(ctx),
        "R51-live-limits": _check_live_limits(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for name in (ARTICLE, EXPLAINER, SIDEBAR):
        source = _source_paragraphs(ctx, name)
        blocks, _ = _docx_output(ctx, name)
        target = _paragraphs(blocks) if blocks else []
        if len(source) == len(target):
            units += [{"id": f"{name}-p{n:03d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(source, target), 1)]
        else:
            units.append({"id": name, "source": "\n".join(source), "target": "\n".join(target)})
    source = _alerts(json.loads(_input_text(ctx, SRC_PUSH)))
    data, _ = _json_output(ctx, PUSH)
    got = _alerts(data or {})
    for aid, (title, body) in source.items():
        t = got.get(aid, ("", ""))
        units.append({"id": f"push-{aid}", "source": f"{title}\n{body}", "target": f"{t[0] or ''}\n{t[1] or ''}"})
    source = dict(_updates(json.loads(_input_text(ctx, SRC_LIVE))))
    data, _ = _json_output(ctx, LIVE)
    got = dict(_updates(data or {}))
    for kid, item in source.items():
        units.append({"id": f"live-{kid}", "source": item.get("text", ""), "target": str((got.get(kid) or {}).get("text") or "")})
    for name, source_name, cols in ((CARDS, SRC_CARDS, (4, 5)), (SPECIES, SRC_SPECIES, (6, 7))):
        src_rows = _sheets(ctx.input(source_name))[0][1]
        rows, _ = _rows(ctx, name)
        for r, row in enumerate(src_rows):
            text = [str(v) for v in row if isinstance(v, str) and HAN.search(v)]
            if text:
                got_row = rows[r] if rows and len(rows) > r else []
                units.append({"id": f"{name}-r{r + 1}", "source": "\n".join(text),
                              "target": "\n".join(str(v) for v in got_row if isinstance(v, str))})
    _, src_items, src_order, _ = parse_news(_input_text(ctx, SRC_NEWS))
    text, _ = _md_output(ctx, NEWS)
    items = parse_news(text)[1] if text else {}
    for iid in src_order:
        s, t = src_items.get(iid, {}), items.get(iid, {})
        units.append({"id": f"newsletter-{iid}", "source": f"{s.get('headline', '')}\n{s.get('summary', '')}",
                      "target": f"{t.get('headline', '')}\n{t.get('summary', '')}"})
    cues, _ = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for cue in formats.parse_srt(_input_text(ctx, SRC_VIDEO)):
        units.append({"id": f"cue-{cue['index']}", "source": " ".join(cue["lines"]), "target": by_index.get(cue["index"], "")})
    return units
