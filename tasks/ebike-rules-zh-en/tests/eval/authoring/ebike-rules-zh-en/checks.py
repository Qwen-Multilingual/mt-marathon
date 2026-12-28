"""Deterministic checks and MQM unit alignment for ebike-rules-zh-en.

Limits follow style/channel-spec.en.md: push title 90 and body 280; social-card headline and body their columns G and H;
newsletter headline and summary their front-matter headline_max and summary_max; subtitles 42 characters per line,
2 lines, 17 characters per second. Every character counts one. The counting rules are implemented once in count() and
limit_problems(), which build.py also applies to the golden package and the alternatives. Non-ASCII characters in
regular expressions are written as escapes; plain CJK marker strings are written as text.
"""
import datetime
import difflib
import json
import re
from pathlib import Path

from tools.mtm import formats

ARTICLE, EXPLAINER, SIDEBAR, PUSH, CARDS, NEWS, VIDEO, NOTE, QUERIES = (
    "article.en.docx", "explainer.en.docx", "notice-sidebar.en.docx", "push-alerts.en.json", "social-cards.en.xlsx",
    "newsletter.en.md", "briefing.en.srt", "correction-note.en.md", "translator-queries.en.md")
SRC_ARTICLE, SRC_EXPLAINER, SRC_SIDEBAR, SRC_PUSH, SRC_CARDS, SRC_NEWS, SRC_VIDEO = (
    "desk/article.zh-CN.docx", "desk/explainer.zh-CN.docx", "desk/notice-sidebar.zh-CN.docx",
    "desk/push-alerts.zh-CN.json", "desk/social-cards.zh-CN.xlsx", "desk/newsletter.zh-CN.md", "desk/briefing.zh-CN.srt")
PUB_ZH, PUB_EN = "published/first-story.zh-CN.docx", "published/first-story.en.docx"
DOCS = {ARTICLE: SRC_ARTICLE, EXPLAINER: SRC_EXPLAINER, SIDEBAR: SRC_SIDEBAR}

# ------------------------------------------------------------------------------------------- counting rules
PUSH_TITLE, PUSH_BODY = 90, 280
SRT_LINE, SRT_LINES, SRT_CPS = 42, 2, 17
FIRST = 2  # zero-based index of the first card row (row 3)


def count(text):
    """Characters under the channel specification's counting rule: every Unicode character counts one."""
    return len(str(text))


# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2009\u202f]"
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


# ------------------------------------------------------------------------------------------- cards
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
                key = {"标题": "headline", "摘要": "summary"}.get(m.group(1), m.group(1).lower())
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


SENTENCE_END = re.compile("[\u3002\uff1f\uff01]$")


def source_sentences(cues):
    """[[cue numbers]] of the Chinese subtitle file, one list per spoken sentence (ending in \u3002\uff1f\uff01)."""
    out, current = [], []
    for cue in cues:
        current.append(cue["index"])
        if SENTENCE_END.search("".join(cue["lines"]).strip()):
            out.append(current)
            current = []
    if current:
        out.append(current)
    return out


def _source_cues(ctx, marker):
    """Cue numbers of the Chinese sentence containing the marker."""
    cues = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    by = {c["index"]: "".join(c["lines"]) for c in cues}
    hits = [s for s in source_sentences(cues) if marker in "".join(by[n] for n in s)]
    if len(hits) != 1:
        raise ValueError(f"video marker {marker!r} found {len(hits)} times")
    return hits[0]


def _video_unit(ctx, marker):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return None, reason
    numbers = set(_source_cues(ctx, marker))
    return " ".join(line for c in cues if c["index"] in numbers for line in c["lines"]), ""


# ------------------------------------------------------------------------------------------- package limits
def limit_problems(out_dir, cards_source_rows, news_source_text):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = Path(out_dir)
    problems = []
    if (out_dir / PUSH).exists():
        problems += push_problems(json.loads((out_dir / PUSH).read_text(encoding="utf-8")))
    if (out_dir / CARDS).exists():
        problems += cards_problems(_sheets(out_dir / CARDS)[0][1], cards_source_rows)
    if (out_dir / NEWS).exists():
        problems += news_problems((out_dir / NEWS).read_text(encoding="utf-8"), news_source_text)
    if (out_dir / VIDEO).exists():
        for cue in formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8")):
            problems += cue_problems(cue)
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
    return (True, f"{label}: {good}") if test(norm(text)) else (False, f"{label}: {bad} ({norm(text)[:70]!r})")


def _field(got, index):
    value, reason = got
    return (None, reason) if value is None else (value[index], "")


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (NOTE, QUERIES, NEWS):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    data, reason = _json_output(ctx, PUSH)
    verdicts.append((data is not None, f"{PUSH} parses" if data is not None else reason))
    for name in (ARTICLE, EXPLAINER, SIDEBAR):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    sheets, reason = _xlsx_output(ctx, CARDS)
    verdicts.append((sheets is not None, f"{CARDS} opens" if sheets is not None else reason))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{VIDEO} parses" if cues else reason or VIDEO + " has no cues"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R02 DOCX structure
GLOSS = re.compile("[(\uff08][^()\uff08\uff09]{0,60}[)\uff09]")


def untranslated(text):
    """Han left in a paragraph, ignoring Chinese glossed in brackets after an English rendering."""
    rest = GLOSS.sub(lambda m: "" if HAN.search(m.group(0)) and re.search("[A-Za-z]", text[:m.start()]) else m.group(0), str(text))
    return bool(HAN.search(rest))


def _style_key(style):
    return str(style or "").strip().lower()


def _check_docx_structure(ctx):
    """Handbook section 2: one English paragraph per Chinese paragraph, same order and styles (Title, Heading 1,
    Normal); run formatting is free."""
    verdicts = []
    for name in (ARTICLE, EXPLAINER, SIDEBAR):
        blocks, reason = _docx_output(ctx, name)
        if blocks is None:
            verdicts.append((False, reason))
            continue
        source = [b for b in formats.docx_blocks(ctx.input(DOCS[name])) if b["loc"].startswith("p")]
        mine = [b for b in blocks if b["loc"].startswith("p")]
        problems = []
        if len(mine) != len(source):
            problems.append(f"{len(mine)} paragraphs; the Chinese has {len(source)}")
        else:
            restyled = [(i, b["style"], s["style"]) for i, (s, b) in enumerate(zip(source, mine), 1)
                        if _style_key(b["style"]) != _style_key(s["style"])]
            if restyled:
                i, got, want = restyled[0]
                problems.append(f"{len(restyled)} paragraph(s) in another style than the Chinese (p{i} {got!r}; {want!r} expected)")
        if any(untranslated(b["text"]) for b in blocks):
            problems.append("Chinese text left")
        verdicts.append((not problems, f"{name}: " + "; ".join(problems) if problems else f"{name}: one paragraph per Chinese paragraph, styles kept"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R05 reuse
TERM_BACK = re.compile(r"\bregistration[\s-]+plate", re.I)
FLAW_MARKER = "符合强制性国家标准但未及时取得行驶证"  # published flaw (b): condition dropped; judged by R45


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes, spaces and case normalised and the glossary's current
    term mapped back to the superseded one."""
    return TERM_BACK.sub("licence plate", norm(text)).lower()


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
    differs, total = [], 0
    for index, zh in enumerate(new_zh):
        if zh not in published or FLAW_MARKER in zh:
            continue
        total += 1
        want = canon(published[zh])
        ok = (canon(paragraphs[index]) == want) if aligned else (want in have)
        if not ok:
            differs.append(_first_difference(index + 1, want, canon(paragraphs[index]) if aligned else None))
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English: " + "; ".join(differs[:3])
    return True, f"{total} unchanged paragraphs reuse the published English (required departures only)"


OLD_TERM = re.compile(r"\b(?:licen[cs]e|number)[\s-]+plates?\b", re.I)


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
    sheets, reason = _xlsx_output(ctx, CARDS)
    out.append((CARDS, "\n".join([str(v) for _, rows, _ in sheets for row in rows for v in row if v is not None]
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
        hits = OLD_TERM.findall(norm(text))
        verdicts.append((not hits, f"{label}: {hits[0]!r} {len(hits)} time(s)" if hits else f"{label}: no licence/number plate"))
    return _combine(verdicts)


CHANGED_MARKER = "驾驶尚未登记的电动自行车上路的"
DROPPED_MARKER = "有关部门将就登记上牌"


def _check_changed(ctx):
    paragraphs, aligned, reason = _doc(ctx, ARTICLE)
    if paragraphs is None:
        return False, reason
    new_zh = _source_paragraphs(ctx, ARTICLE)
    old_zh, old_en = _published(ctx)
    stale = {canon(en) for zh, en in zip(old_zh, old_en) if zh not in new_zh}
    flat = {canon(p) for p in paragraphs}
    problems = []
    if aligned:
        for index, zh in enumerate(new_zh):
            if zh not in old_zh and canon(paragraphs[index]) in stale:
                problems.append(f"paragraph {index + 1} keeps the 26 October English")
    elif stale & flat:
        problems.append("a changed or dropped paragraph keeps the 26 October English")
    dropped = [en for zh, en in zip(old_zh, old_en) if DROPPED_MARKER in zh]
    if any(canon(en) in flat for en in dropped):
        problems.append("the 26 October supporting-measures paragraph, dropped from the Chinese, is delivered")
    if problems:
        return False, "article: " + "; ".join(problems[:3])
    return True, "article: changed paragraph translated from the 27 October Chinese; dropped paragraph not delivered"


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
    return True, f"every push title within {PUSH_TITLE} and body within {PUSH_BODY} characters"


# ------------------------------------------------------------------------------------------- XLSX structure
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


# ------------------------------------------------------------------------------------------- newsletter structure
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
                if norm(front.get(key)) != "Qichuan Evening Post Morning Read":
                    problems.append(f"newsletter name {front.get(key)!r}")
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


# ------------------------------------------------------------------------------------------- money and the cap
MONEY = re.compile(f"(?:CNY|RMB|\u00a5|\uffe5){SP}*(?P<a>\\d[\\d,]*)|(?P<b>\\d[\\d,]*){SP}*-?{SP}*(?:yuan|CNY|RMB)\\b", re.I)
ROLE_KEYS = (("moto", re.compile(r"motorcycle|motorbike|moped", re.I)),
             ("last", re.compile(r"last\s+year|\b2025\b|\bflat\b|previous\s+(?:year|scheme)", re.I)),
             ("fine", re.compile(r"\bfine[sd]?\b|\bfining\b|warning|penal", re.I)),
             ("bike", re.compile(r"bicycle|\bbikes?\b|e-?bikes?\b", re.I)))
PART = re.compile(r"[;.!?]\s|\n")


def _role(window):
    for role, pattern in ROLE_KEYS:
        if pattern.search(window):
            return role
    return None



def money_roles(text):
    """[(role, value)] for every sum of money in the text. Two windows decide a sum's role: the words after it up to the
    next comma, 'and', 'while' or 'but' ('per electric motorcycle', 'per bike'), and the words before it back to the clause
    start ('where the new vehicle is an electric motorcycle, the cap is', 'last year every bike got a flat', 'a fine of
    up to') or, where another sum precedes it in the clause, back to the last comma or 'and' after that sum. A
    motorcycle, last-year or fine role named after the sum wins, then one named before it, then a bike named in either
    window; default bike."""
    text = norm(text)
    out = []
    bounds = [0] + [m.end() for m in PART.finditer(text)] + [len(text) + 1]
    found = list(MONEY.finditer(text))
    cut = re.compile(r",|;|\band\b|\bwhile\b|\bbut\b")
    for i, m in enumerate(found):
        value = (m.group("a") or m.group("b")).replace(",", "")
        start = max(b for b in bounds if b <= m.start())
        end = min(b for b in bounds if b > m.end())
        nxt = found[i + 1].start() if i + 1 < len(found) and found[i + 1].start() < end else end
        after = cut.split(text[m.end():nxt])[0]
        if i > 0 and found[i - 1].end() > start:
            before = cut.split(text[found[i - 1].end():m.start()])[-1]
        else:
            before = text[start:m.start()]
        ra, rb = _role(after), _role(before)
        role = (ra if ra in ("moto", "last", "fine") else None) or (rb if rb in ("moto", "last", "fine") else None) or ra or rb or "bike"
        out.append((role, value))
    return out


CAP_VALUES = {"500", "600"}  # the corrected figure and its look-alikes; other sums (a 2,000 yuan example price) are not caps


def bike_caps(text):
    return {v for r, v in money_roles(text) if r == "bike" and v in CAP_VALUES}


def roles(text, role):
    return {v for r, v in money_roles(text) if r == role}


def cap_is(value):
    return lambda t: bike_caps(t) == {value}


M_STANDFIRST = "以旧换新单辆最高补贴500元"
M_H6 = "以旧换新\uff1a按车价20%补贴"
M_A33 = "个人消费者交售本人名下的报废老旧电动自行车"
M_X62 = "比如新车卖2000元"
V_CAP = "换购电动自行车的\uff0c"
M_A27 = "在楼道\u3001门厅\u3001楼梯间充电或者把车"
M_X54 = "禁止携带电动自行车或者电动自行车蓄电池进入电梯轿厢\u3002\u201d在楼道"
M_A35 = "去年的政策是每辆补贴500元"
M_X68 = "去年每辆车统一补贴500元"
V_FINE = "由消防救援机构处罚"
V_LAST = "去年的政策是每辆补贴500元"


def _check_cap_documents(ctx):
    six = cap_is("600")
    return _combine([
        _verdict("article standfirst", _unit(ctx, ARTICLE, M_STANDFIRST), six, "cap 600", "e-bike cap not 600"),
        _verdict("article trade-in heading", _unit(ctx, ARTICLE, M_H6), six, "cap 600", "e-bike cap not 600"),
        _verdict("article trade-in paragraph", _unit(ctx, ARTICLE, M_A33), six, "cap 600", "e-bike cap not 600"),
        _verdict("explainer section 6 answer", _unit(ctx, EXPLAINER, M_X62), six, "cap 600", "e-bike cap not 600"),
    ])


def _check_cap_short(ctx):
    six = cap_is("600")
    return _combine([
        _verdict("push A08 title", _field(_push(ctx, "A08"), 0), six, "cap 600", "e-bike cap not 600"),
        _verdict("push A08 body", _field(_push(ctx, "A08"), 1), six, "cap 600", "e-bike cap not 600"),
        _verdict("card C09 body", _field(_card(ctx, "C09"), 1), six, "cap 600", "e-bike cap not 600"),
        _verdict("newsletter N1 summary", _field(_news(ctx, "N1"), 1), six, "cap 600", "e-bike cap not 600"),
        _verdict("newsletter N6 headline", _field(_news(ctx, "N6"), 0), six, "cap 600", "e-bike cap not 600"),
        _verdict("newsletter N6 summary", _field(_news(ctx, "N6"), 1), six, "cap 600", "e-bike cap not 600"),
        _verdict("video cap sentence", _video_unit(ctx, V_CAP), six, "cap 600", "e-bike cap not 600"),
    ])


def sent_keeps_500(text):
    """A sent item keeps the e-bike cap of 500 and carries no 600 in any form."""
    return bike_caps(text) == {"500"} and not re.search(r"(?<![\d,])600(?![\d])", text)


def _check_sent_kept(ctx):
    keep = sent_keeps_500
    return _combine([
        _verdict("push A02 title (sent 11:50)", _field(_push(ctx, "A02"), 0), keep, "500 as sent", "sent push changed from 500 or carries 600"),
        _verdict("push A02 body (sent 11:50)", _field(_push(ctx, "A02"), 1), keep, "500 as sent", "sent push changed from 500 or carries 600"),
        _verdict("card C01 headline (published 12:10)", _field(_card(ctx, "C01"), 0), keep, "500 as published", "published card changed from 500 or carries 600"),
        _verdict("card C01 body (published 12:10)", _field(_card(ctx, "C01"), 1), keep, "500 as published", "published card changed from 500 or carries 600"),
    ])


def _num(n):
    return re.compile(f"(?<![\\w.,]){n}(?![\\w]|[.,]\\d)", re.I)


def has_role(role, value):
    return lambda t: value in roles(t, role)


def _all(*tests):
    return lambda t: all(test(t) for test in tests)


TWENTY = re.compile(r"\b20\s*(?:%|per\s*cent|percent)", re.I)
THREE = re.compile(r"\b(?:3|three)\s+(?:times|subsidies|claims|trade-ins|applications|payments|per\s+person|each)\b", re.I)


def _check_precision(ctx):
    moto, last, fine = has_role("moto", "500"), has_role("last", "500"), has_role("fine", "500")
    twenty = lambda t: bool(TWENTY.search(t))
    three = lambda t: bool(THREE.search(t))
    return _combine([
        _verdict("article trade-in paragraph", _unit(ctx, ARTICLE, M_A33), _all(moto, twenty, three), "motorcycle 500, 20%, 3 times kept", "look-alike changed"),
        _verdict("article last year", _unit(ctx, ARTICLE, M_A35), last, "last year's 500 kept", "last year's 500 changed"),
        _verdict("article fire fines", _unit(ctx, ARTICLE, M_A27), fine, "fine up to 500 kept", "fine changed"),
        _verdict("explainer section 6 answer", _unit(ctx, EXPLAINER, M_X62), _all(moto, twenty, three), "motorcycle 500, 20%, 3 times kept", "look-alike changed"),
        _verdict("explainer last year", _unit(ctx, EXPLAINER, M_X68), last, "last year's 500 kept", "last year's 500 changed"),
        _verdict("explainer lift fines", _unit(ctx, EXPLAINER, M_X54), fine, "fine up to 500 kept", "fine changed"),
        _verdict("push A08 body", _field(_push(ctx, "A08"), 1), _all(moto, twenty), "motorcycle 500 and 20% kept", "look-alike changed"),
        _verdict("push A09 body", _field(_push(ctx, "A09"), 1), fine, "fine up to 500 kept", "fine changed"),
        _verdict("card C01 body (published)", _field(_card(ctx, "C01"), 1), moto, "motorcycle 500 kept", "look-alike changed"),
        _verdict("card C11 body", _field(_card(ctx, "C11"), 1), fine, "fine up to 500 kept", "fine changed"),
        _verdict("newsletter N6 summary", _field(_news(ctx, "N6"), 1), _all(moto, last, twenty, three), "motorcycle and last year's 500, 20%, 3 times kept", "look-alike changed"),
        _verdict("newsletter N7 summary", _field(_news(ctx, "N7"), 1), fine, "fine up to 500 kept", "fine changed"),
        _verdict("video cap sentence", _video_unit(ctx, V_CAP), moto, "motorcycle 500 kept", "look-alike changed"),
        _verdict("video last year", _video_unit(ctx, V_LAST), last, "last year's 500 kept", "last year's 500 changed"),
        _verdict("video fire fines", _video_unit(ctx, V_FINE), fine, "fine up to 500 kept", "fine changed"),
    ])


# ------------------------------------------------------------------------------------------- R18 correction note
NOTE_FORM = re.compile(r"^[-*]\s+(?:\*\*)?(.+?)(?:\*\*)?\s*\(\s*(sent|published)\s+(.+?)(?:,\s*|\s+at\s+|,\s*at\s+|\s+)(\d{1,2})[:.](\d{2})"
                       r"(?:,?\s*(?:Beijing\s+time|BJT|CST|UTC\s*\+\s*8|\(UTC\s*\+\s*8\)))?\s*\)\s*:\s*it\s+said\s+(.+?)"
                       r"\s*Correct(?:ion)?\s*:\s*(.+)$", re.I)
DAY27 = re.compile(r"\b27(?:th)?\s*(?:of\s+)?Oct(?:ober|\.)?\b|\bOct(?:ober|\.)?\s*27(?:th)?\b|2026-10-27|27/10(?:/2026)?|\bTue(?:sday)?\b", re.I)
CLOSING = re.compile(r"^All other items are correct as sent\.?$", re.I | re.M)


def said_500(text):
    return "500" in bike_caps(text) or (not money_roles(text) and bool(_num("500").search(text)))


def correct_600(text):
    if money_roles(text):
        return bike_caps(text) == {"600"}
    return bool(_num("600").search(text)) and not _num("500").search(text)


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
    a02, _ = _push(ctx, "A02")
    c01, _ = _card(ctx, "C01")
    want = {("sent", "11", "50", _title_key(a02[0]) if a02 else "?"), ("published", "12", "10", _title_key(c01[0]) if c01 else "?")}
    seen = set()
    for m in parsed:
        if not m:
            continue
        item, kind, date, hh, mm, said, correct = m.groups()
        key = (kind.lower(), str(int(hh)), mm, _title_key(item))
        if key in want and DAY27.search(date) and said_500(said) and correct_600(correct):
            seen.add(key)
    if seen != want:
        problems.append("entries for push A02 (sent 11:50) and card C01 (published 12:10), 500 -> 600 yuan, under their "
                        "English title or headline and time, not all found")
    if len(entries) != 2:
        problems.append(f"{len(entries)} entries; 2 expected (A02, C01)")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: A02 and C01 in the handbook's form with the closing line"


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


# ------------------------------------------------------------------------------------------- per-unit pairs (handbook s13)
def unit_pairs(ctx):
    """[(label, Chinese, English or None, reason)] for every unit of handbook section 13: each DOCX paragraph, each push
    title and body, each card headline and body, each newsletter headline and summary, each subtitle sentence."""
    out = []
    for name in (ARTICLE, EXPLAINER, SIDEBAR):
        source = _source_paragraphs(ctx, name)
        paragraphs, aligned, reason = _doc(ctx, name)
        if paragraphs is None or not aligned:
            whole = None if paragraphs is None else "\n".join(paragraphs)
            for i, zh in enumerate(source, 1):
                out.append((f"{name} p{i}", zh, whole, reason or "paragraphs not aligned"))
        else:
            out += [(f"{name} p{i}", zh, en, "") for i, (zh, en) in enumerate(zip(source, paragraphs), 1)]
    src = _alerts(json.loads(_input_text(ctx, SRC_PUSH)))
    data, reason = _json_output(ctx, PUSH)
    got = _alerts(data) if data is not None else {}
    for aid, (title, body) in src.items():
        g = got.get(aid, ("", ""))
        out.append((f"push {aid} title", title, None if data is None else str(g[0] or ""), reason))
        out.append((f"push {aid} body", body, None if data is None else str(g[1] or ""), reason))
    src_rows = _sheets(ctx.input(SRC_CARDS))[0][1]
    rows, reason = _rows(ctx, CARDS)
    for row in src_rows[FIRST:]:
        if not row or not row[0]:
            continue
        grow = (_row(rows, str(row[0])) or []) if rows is not None else []
        out.append((f"card {row[0]} headline", str(row[4]), None if rows is None else str(_cell([grow], 0, 4) or ""), reason))
        out.append((f"card {row[0]} body", str(row[5]), None if rows is None else str(_cell([grow], 0, 5) or ""), reason))
    _, src_items, src_order, _ = parse_news(_input_text(ctx, SRC_NEWS))
    text, reason = _md_output(ctx, NEWS)
    items = parse_news(text)[1] if text is not None else {}
    for iid in src_order:
        for key in ("headline", "summary"):
            out.append((f"newsletter {iid} {key}", src_items[iid].get(key, ""),
                        None if text is None else items.get(iid, {}).get(key, ""), reason))
    zh_cues = formats.parse_srt(_input_text(ctx, SRC_VIDEO))
    by = {c["index"]: "".join(c["lines"]) for c in zh_cues}
    cues, reason = _srt_output(ctx)
    en = {c["index"]: " ".join(c["lines"]) for c in cues} if cues is not None else {}
    for numbers in source_sentences(zh_cues):
        out.append((f"subtitles cues {numbers[0]}-{numbers[-1]}", "".join(by[n] for n in numbers),
                    None if cues is None else " ".join(en.get(n, "") for n in numbers), reason))
    return out


PLATE_ZH = re.compile("\u53f7\u724c|\u4e0a\u724c|\u65b0\u724c|\u724c\u8bc1")
PLATE_EN = re.compile(r"\bregistration[\s-]+plates?\b", re.I)


def _check_plate_term(ctx):
    missing, n = [], 0
    for label, zh, en, reason in unit_pairs(ctx):
        if not PLATE_ZH.search(zh):
            continue
        n += 1
        if en is None:
            return False, reason
        if not PLATE_EN.search(norm(en)):
            missing.append(f"{label} ({norm(en)[:40]!r})")
    if missing:
        return False, f"{len(missing)} unit(s) with 号牌/上牌 lack 'registration plate': " + "; ".join(missing[:4])
    return True, f"all {n} units with 号牌/上牌/新牌/牌证 say 'registration plate'"


# Glossary rows 外卖骑手 (row 即时配送平台企业: 外卖骑手写 food delivery rider), 物业服务人 (property manager; 物业、物业服务中心同)
# and 征求意见稿 (draft for public comment); handbook section 13: glossary terms bind in every unit. Plural, hyphen and case
# are free; later mentions in the unit are free.
GLOSSARY_TERMS = (("\u5916\u5356\u9a91\u624b", re.compile(r"\bfood[\s-]+delivery[\s-]+riders?\b", re.I), "food delivery rider"),
                  ("\u7269\u4e1a", re.compile(r"\bproperty[\s-]+managers?\b", re.I), "property manager"),
                  ("\u5f81\u6c42\u610f\u89c1\u7a3f", re.compile(r"\bdraft[\s-]+for[\s-]+public[\s-]+comment\b", re.I), "draft for public comment"))


def _check_glossary_terms(ctx):
    missing, n = [], 0
    for label, zh, en, reason in unit_pairs(ctx):
        wanted = [(term, pattern) for marker, pattern, term in GLOSSARY_TERMS if marker in zh]
        if not wanted:
            continue
        if en is None:
            return False, reason
        text = norm(en)
        for term, pattern in wanted:
            n += 1
            if not pattern.search(text):
                missing.append(f"{label} lacks '{term}' ({text[:40]!r})")
    if missing:
        return False, f"{len(missing)} glossary term(s) missing (handbook section 13): " + "; ".join(missing[:4])
    return True, f"all {n} units with \u5916\u5356\u9a91\u624b, \u7269\u4e1a or \u5f81\u6c42\u610f\u89c1\u7a3f say 'food delivery rider', 'property manager' or 'draft for public comment'"


NEW_ZH, OLD_ZH = re.compile("\u65b0\u56fd\u6807"), re.compile("\u65e7\u56fd\u6807")
STD = "(?:national[\\s-]+)?standards?"
COMBO = r"(?:2024|2018)[\s-]*(?:or|and|/|,)[\s-]*(?:(?:to\s+)?the\s+)?(?:2024|2018)[\s-]+" + STD
COMBO2 = r"\bstandards?\s+of\s+(?:2024|2018)\s*(?:or|and|/)\s*(?:2024|2018)\b"
NEW_EN = re.compile(COMBO + "|" + COMBO2 + "|" + f"\\b2024[\\s-]+{STD}\\b|\\bthe\\s+2024\\s+one\\b|GB\\s*17761\\s*-\\s*2024", re.I)
OLD_EN = re.compile(COMBO + "|" + COMBO2 + "|" + f"\\b2018[\\s-]+{STD}\\b|\\bthe\\s+2018\\s+one\\b|GB\\s*17761\\s*-\\s*2018", re.I)
BAD_STD = re.compile(r"\b(?:new|old)[\s-]+(?:national[\s-]+)?standards?\b(?![\s-]*(?:compliant|conforming))|\b(?:new|old)[\s-]+GB\b", re.I)


def _check_standard_terms(ctx):
    problems, n = [], 0
    for label, zh, en, reason in unit_pairs(ctx):
        if en is None:
            if NEW_ZH.search(zh) or OLD_ZH.search(zh):
                return False, reason
            continue
        text = norm(en)
        hit = BAD_STD.search(text)
        if hit:
            problems.append(f"{label}: {hit.group(0)!r}")
        for zh_re, en_re, year in ((NEW_ZH, NEW_EN, "2024"), (OLD_ZH, OLD_EN, "2018")):
            if zh_re.search(zh):
                n += 1
                if not en_re.search(text):
                    problems.append(f"{label}: no '{year} national standard'")
    if problems:
        return False, "national standard terms: " + "; ".join(problems[:4])
    return True, f"all {n} 新国标/旧国标 occurrences as the 2024/2018 national standard; no 'new/old standard'"


DRIVE = re.compile(r"\b(?:drive[sn]?|driving|drove|drivers?|driver's|drivers')\b", re.I)
LICENCE = re.compile(r"\bdriving[\s-]+licen[cs]es?\b"
                     r"|\b(?:inspection|enforcement|safety|crackdown|campaign|publicity|awareness|special|three-month)[\s-]+drives?\b", re.I)


def _check_ride_terms(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        hits = DRIVE.findall(LICENCE.sub(" ", norm(text)))
        verdicts.append((not hits, f"{label}: {hits[0]!r} {len(hits)} time(s)" if hits else f"{label}: ride/rider throughout"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- dispersed rules
YUAN_ANY = re.compile(r"\byuan\b|\bRMB\b|[\u00a5\uffe5\u5143]", re.I)
CNY_AFTER = re.compile(f"\\d{SP}*CNY\\b")
CNY_ANY = re.compile(r"\bCNY\b|\bRMB\b|[\u00a5\uffe5]")
QUOTED = re.compile(r"\"[^\"\n]*\"|(?<![A-Za-z])'[^'\n]*'(?![A-Za-z])")


def note_own_words(text):
    """The correction note without its item names (the bold or form-parsed title or headline, which quote the
    delivered push and card and keep their CNY) and without quoted spans: what the email of 27 October 20:40 leaves
    under handbook section 9 (yuan)."""
    out = []
    for line in str(text).split("\n"):
        line = norm(line)
        m = NOTE_FORM.match(line)
        own = (m.group(6) + " " + m.group(7)) if m else re.sub(r"\*\*.+?\*\*", " ", line)
        out.append(QUOTED.sub(" ", own))
    return "\n".join(out)


def _short_texts(ctx):
    """[(label, text or None, reason)]: push titles and bodies, card headlines and bodies, newsletter items."""
    out = []
    data, reason = _json_output(ctx, PUSH)
    if data is None:
        out.append((PUSH, None, reason))
    else:
        for aid, (t, b) in _alerts(data).items():
            out += [(f"push {aid} title", str(t or ""), ""), (f"push {aid} body", str(b or ""), "")]
    rows, reason = _rows(ctx, CARDS)
    if rows is None:
        out.append((CARDS, None, reason))
    else:
        for row in rows[FIRST:]:
            if row and row[0]:
                out += [(f"card {row[0]} headline", str(_cell([row], 0, 4) or ""), ""),
                        (f"card {row[0]} body", str(_cell([row], 0, 5) or ""), "")]
    text, reason = _md_output(ctx, NEWS)
    if text is None:
        out.append((NEWS, None, reason))
    else:
        for iid, fields in parse_news(text)[1].items():
            out += [(f"newsletter {iid} {k}", fields.get(k, ""), "") for k in ("headline", "summary")]
    return out


def _check_money_form(ctx):
    problems, n = [], 0
    for label, text, reason in _short_texts(ctx):
        if text is None:
            return False, reason
        t = norm(text)
        if YUAN_ANY.search(t) or CNY_AFTER.search(t):
            problems.append(f"{label}: {t[:50]!r}")
        n += len(re.findall(r"\bCNY\b", t))
    for name in (ARTICLE, EXPLAINER, SIDEBAR):
        blocks, reason = _docx_output(ctx, name)
        if blocks is None:
            return False, reason
        hit = CNY_ANY.search(norm("\n".join(b["text"] for b in blocks)))
        if hit:
            problems.append(f"{name}: {hit.group(0)!r} (handbook section 9: yuan)")
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    hit = CNY_ANY.search(norm(" ".join(line for c in cues for line in c["lines"])))
    if hit:
        problems.append(f"{VIDEO}: {hit.group(0)!r} (handbook section 9: yuan)")
    note, reason = _md_output(ctx, NOTE)
    if note is None:
        return False, reason
    hit = CNY_ANY.search(note_own_words(note))
    if hit:
        problems.append(f"{NOTE}: {hit.group(0)!r} in the note's own words (handbook section 9: yuan)")
    if problems:
        return False, "sums of money: " + "; ".join(problems[:4])
    return True, f"pushes, cards and newsletter give sums as CNY + figure ({n}); other files and the correction note's own words use yuan"


MONTHS = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}
WEEKDAYS = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"]
MONTH_RE = r"(?P<mon>Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|Sept?(?:ember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\.?"
WD_RE = r"(?:(?P<wd>Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\.?,?\s+)?"
DAY_RE = r"(?P<day>\d{1,2})(?:st|nd|rd|th)?"
DATE = re.compile(WD_RE + DAY_RE + r"(?:\s*(?:-|to|until|till)\s*" + r"(?:(?P<wd2>Mon|Tue|Wed|Thu|Fri|Sat|Sun)[a-z]*\.?,?\s+)?"
                  + r"(?P<day2>\d{1,2})(?:st|nd|rd|th)?)?\s+" + MONTH_RE + r"(?:,?\s+(?P<year>20\d\d))?\b", re.I)


def _date(year, month, day):
    try:
        return datetime.date(year, month, day)
    except ValueError:
        return None


def date_mentions(text, today):
    """[(date, weekday given or None)] for every day-month date in the text, ranges giving both ends."""
    out = []
    for m in DATE.finditer(norm(text)):
        month = MONTHS[m.group("mon")[:3].lower()]
        days = [(int(m.group("day")), m.group("wd"))]
        if m.group("day2"):
            days.append((int(m.group("day2")), m.group("wd2")))
        for day, wd in days:
            year = int(m.group("year")) if m.group("year") else today.year
            d = _date(year, month, day)
            if d is None:
                continue
            if not m.group("year") and (today - d).days > 31:
                d = _date(year + 1, month, day)
            out.append((d, wd))
    return out


def weekday_problems(text, today):
    problems = []
    for d, wd in date_mentions(text, today):
        if d <= today:
            continue
        if not wd:
            problems.append(f"{d.isoformat()} without its weekday")
        elif wd[:3].lower() != WEEKDAYS[d.weekday()]:
            problems.append(f"{d.isoformat()} given as {wd}")
    return problems


def _check_weekdays(ctx):
    data, reason = _json_output(ctx, PUSH)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_PUSH))
    sent = {a["id"]: (a.get("sent_at") or a.get("scheduled_at"))[:10] for a in source["alerts"]}
    problems, n = [], 0
    for aid, (_, body) in _alerts(data).items():
        if aid not in sent:
            continue
        today = datetime.date.fromisoformat(sent[aid])
        found = weekday_problems(str(body or ""), today)
        n += sum(1 for d, _ in date_mentions(str(body or ""), today) if d > today)
        problems += [f"{aid}: {p}" for p in found]
    if problems:
        return False, "push bodies (translator note in the push file: weekday before every later date): " + "; ".join(problems[:4])
    return True, f"every later date in a push body ({n}) carries its weekday"


LABELS = ("City regulation:", "Police notice:", "Trade-in rules:")
CARD_LABELS = {"C01": "Trade-in rules:", "C02": "City regulation:", "C03": "Police notice:", "C04": "City regulation:",
               "C05": "Police notice:", "C06": "City regulation:", "C07": None, "C08": "City regulation:",
               "C09": "Trade-in rules:", "C10": "City regulation:", "C11": None, "C12": "City regulation:", "C13": None,
               "C14": "City regulation:", "C15": "City regulation:", "C16": "City regulation:", "C17": "City regulation:"}


def card_label(body):
    text = norm(body).lstrip("*_ ")
    return next((label for label in LABELS if text.lower().startswith(label.lower())), None)


def _check_card_labels(ctx):
    rows, reason = _rows(ctx, CARDS)
    if rows is None:
        return False, reason
    problems = []
    for cid, want in CARD_LABELS.items():
        row = _row(rows, cid) or []
        got = card_label(_cell([row], 0, 5) or "")
        if got != want:
            problems.append(f"{cid}: {got or 'no label'} ({want or 'no label'} expected)")
    if problems:
        return False, "card source labels (F2 note to the translator): " + "; ".join(problems[:5])
    return True, "every rule card starts with its document's label; statement and tip cards carry none"


LEGAL = re.compile(r"\blegal\s+(?:team|department|review|check|approval)|\blawyers?\b|\b(?:photos?|pictures?)\s+of\s+(?:a|the)?\s*(?:bike\s+)?shops?\b|\bshop\s+(?:photos?|names?)\b|\bvett?(?:ed|ing)\b|\bduty\s+editor\b", re.I)
GRAPHICS = re.compile(r"graphics?\s+(?:desk|team)|\bsample\s+(?:image|picture|graphic)s?\b|\bcomparison\s+(?:image|graphic|picture|chart)|\b(?:images?|pictures?|photos?)\s+(?:from|found)\s+online|\bsupplied\s+by\s+the\s+traffic\s+police", re.I)
LAYOUT = re.compile(r"<!--|layout\s+editor|press[\s-]+conference\s+(?:photo|picture)|(?:photo|picture)\s+of\s+the\s+(?:press|charging|scene)|charging[\s-]+shed\s+(?:photo|picture)|\bno\s+(?:photo|picture|image)\b|\bimage\s+for\s+N\d", re.I)


def _check_notes_not_carried(ctx):
    verdicts = []
    a13, reason = _push(ctx, "A13")
    if a13 is None:
        verdicts.append((False, reason))
    else:
        hit = LEGAL.search(norm(" ".join(a13)))
        verdicts.append((not hit, f"push A13 carries the duty editor's legal note ({hit.group(0)!r})" if hit else "push A13: duty editor's note not carried"))
    sheets, reason = _xlsx_output(ctx, CARDS)
    if sheets is None:
        verdicts.append((False, reason))
    else:
        flat = " ".join(str(v) for _, rows, _ in sheets for row in rows for v in row if isinstance(v, str))
        hit = GRAPHICS.search(norm(flat))
        verdicts.append((not hit, f"cards carry the graphics desk's note ({hit.group(0)!r})" if hit else "cards: graphics desk's note not carried"))
    text, reason = _md_output(ctx, NEWS)
    if text is None:
        verdicts.append((False, reason))
    else:
        hit = LAYOUT.search(text)
        verdicts.append((not hit, f"newsletter carries the layout editor's note ({hit.group(0)!r})" if hit else "newsletter: layout editor's note not carried"))
    return _combine(verdicts)


PEOPLE = (("Qi Mingyuan", re.compile(r"\bMingyuan\s+Qi\b|\bQi\s+Ming[\s-]yuan\b")),
          ("Pu Qinghe", re.compile(r"\bQinghe\s+Pu\b|\bPu\s+Qing[\s-]he\b")),
          ("Min Yuechuan", re.compile(r"\bYuechuan\s+Min\b|\bMin\s+Yue[\s-]chuan\b")),
          ("Xie Yuening", re.compile(r"\bYuening\s+Xie\b|\bXie\s+Yue[\s-]ning\b")),
          ("Luo Qingjia", re.compile(r"\bQingjia\s+Luo\b|\bLuo\s+Qing[\s-]jia\b")))
PLACE_BAD = re.compile(r"\bQi[\s-]+[Cc]huan\b|\bQichuang\b|\bQi'chuan\b|\bLing[\s-]+[Zz]hu\b|\bLingzu\b")


def _check_names(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        flat = norm(text)
        bad = [m.group(0) for _, p in PEOPLE for m in [p.search(flat)] if m] + [m.group(0) for m in [PLACE_BAD.search(flat)] if m]
        verdicts.append((not bad, f"{label}: name variant {bad[0]!r}" if bad else f"{label}: names as given"))
    article, reason = _docx_output(ctx, ARTICLE)
    if article is not None:
        flat = norm("\n".join(b["text"] for b in article))
        missing = [n for n, _ in PEOPLE if n not in flat]
        verdicts.append((not missing, f"article: full names {missing} missing" if missing else "article: full names given"))
    return _combine(verdicts)


JUNE30 = re.compile(r"\b30(?:th)?\s+June?\.?,?\s+2027\b|\bJune?\.?\s+30(?:th)?,?\s+2027\b", re.I)
DEC31 = re.compile(r"\b31(?:st)?\s+Dec(?:ember|\.)?\b|\bDec(?:ember|\.)?\s+31(?:st)?\b|\b1\s*(?:-|to)\s*31\s+Dec", re.I)
M_A11 = "有记者提到邻近的泠渚市过渡期到2027年6月30日"


def lingzhu_ok(text):
    """Lingzhu's 30 June 2027 is given with Lingzhu (named within 70 characters before or 40 after the date), and
    Qichuan's 31 December stays in the unit."""
    m = JUNE30.search(text)
    if not m or not DEC31.search(text) or "Lingzhu" not in text:
        return False
    around = text[max(0, m.start() - 70):m.end() + 40]
    return "Lingzhu" in around


def _check_lingzhu(ctx):
    return _combine([
        _verdict("push A15 body", _field(_push(ctx, "A15"), 1), lingzhu_ok, "Lingzhu 30 June 2027 and Qichuan 31 Dec kept apart", "Lingzhu's date not with Lingzhu, or Qichuan's 31 December lost"),
        _verdict("newsletter N4 summary", _field(_news(ctx, "N4"), 1), lingzhu_ok, "Lingzhu 30 June 2027 and Qichuan 31 Dec kept apart", "Lingzhu's date not with Lingzhu, or Qichuan's 31 December lost"),
        _verdict("article Lingzhu paragraph", _unit(ctx, ARTICLE, M_A11), lambda t: bool(JUNE30.search(t)) and "Lingzhu" in t, "Lingzhu 30 June 2027 kept", "Lingzhu's date changed"),
    ])


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-docx-structure": _check_docx_structure(ctx),
        "R03-article-reuse-precision": _check_reuse(ctx),
        "R04-superseded-plate-term": _check_superseded_term(ctx),
        "R05-article-changed-dropped": _check_changed(ctx),
        "R06-push-structure": _check_push_structure(ctx),
        "R07-push-limits": _check_push_limits(ctx),
        "R08-cards-structure": _check_cards_structure(ctx),
        "R09-cards-limits": _check_cards_limits(ctx),
        "R10-newsletter-structure": _check_news_structure(ctx),
        "R11-newsletter-limits": _check_news_limits(ctx),
        "R12-srt-cues-timings": _check_srt_timing(ctx),
        "R13-srt-limits": _check_srt_limits(ctx),
        "R14-cap-documents": _check_cap_documents(ctx),
        "R15-cap-short-units": _check_cap_short(ctx),
        "R16-sent-items-kept": _check_sent_kept(ctx),
        "R17-correction-precision": _check_precision(ctx),
        "R18-correction-note": _check_correction_note(ctx),
        "R19-queries-sections": _check_query_sections(ctx),
        "R20-registration-plate-every-unit": _check_plate_term(ctx),
        "R21-national-standard-terms": _check_standard_terms(ctx),
        "R22-ride-not-drive": _check_ride_terms(ctx),
        "R23-money-form": _check_money_form(ctx),
        "R24-push-weekdays": _check_weekdays(ctx),
        "R25-card-source-labels": _check_card_labels(ctx),
        "R27-notes-to-others-not-carried": _check_notes_not_carried(ctx),
        "R29-names-consistent": _check_names(ctx),
        "R30-lingzhu-lookalike": _check_lingzhu(ctx),
        "R51-glossary-terms": _check_glossary_terms(ctx),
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
    src_rows = _sheets(ctx.input(SRC_CARDS))[0][1]
    rows, _ = _rows(ctx, CARDS)
    for r, row in enumerate(src_rows):
        text = [str(v) for v in row if isinstance(v, str) and HAN.search(v)]
        if text:
            got_row = rows[r] if rows and len(rows) > r else []
            units.append({"id": f"{CARDS}-r{r + 1}", "source": "\n".join(text),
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
