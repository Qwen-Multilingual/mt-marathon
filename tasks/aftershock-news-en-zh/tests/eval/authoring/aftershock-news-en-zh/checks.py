"""Deterministic checks and MQM unit alignment for aftershock-news-en-zh.

Every limit uses the counting rule of desk/formats-spec.en.md section 1, implemented once in units(); build.py
enforces the same limits on the golden package and the alternatives. Non-ASCII characters in string literals are
written as escapes (the readable source is kept by the author).
"""
import json
import re
from pathlib import Path

from tools.mtm import formats

STORY = "main-story.zh-CN.docx"
EXPLAINER = "explainer.zh-CN.docx"
PUSH = "push-alerts.zh-CN.json"
CARDS = "social-cards.zh-CN.xlsx"
LIVE = "live-blog.zh-CN.md"
NEWS = "newsletter.zh-CN.md"
SRT = "press-briefing.zh-CN.srt"
NOTE = "correction-note.zh-CN.md"
QUERIES = "translator-queries.en.md"
DELIVERABLES = (STORY, EXPLAINER, PUSH, CARDS, LIVE, NEWS, SRT, NOTE, QUERIES)
SRC_STORY = "newsroom/main-story.en.docx"
SRC_EXPLAINER = "newsroom/explainer.en.docx"
SRC_PUSH = "newsroom/push-alerts.en.json"
SRC_CARDS = "newsroom/social-cards.en.xlsx"
SRC_LIVE = "newsroom/live-blog.en.md"
SRC_NEWS = "newsroom/newsletter.en.md"
SRC_SRT = "newsroom/press-briefing.en.srt"
PUB_ZH = "published/main-story-2026-11-01.zh-CN.docx"
PUB_EN = "published/main-story-2026-11-01.en.docx"

# ------------------------------------------------------------------------------------------- packet limits
# desk/formats-spec.en.md sections 2-5 and the live blog's front-matter note (units under section 1).
PUSH_LIMITS = {"title": 18, "body": 60}
CARD_LIMITS = {"C": 16, "D": 52, "E": 12}
NEWS_LIMITS = {"subject": 20, "preheader": 40, "headline": 18}
BLURB_LIMITS = (68, 72, 64, 70, 64, 66)
SUMMARY_LIMIT = 114
SRT_LINE = 16
SRT_LINES = 2
SRT_CPS = 5


def units(text):
    """Formats spec 1: printable ASCII and every space count 1/2 unit, line breaks nothing, everything else 1."""
    total = 0.0
    for ch in text:
        if ch in "\n\r\v":
            continue
        total += 0.5 if (ch.isspace() or "\x21" <= ch <= "\x7e" or ch in "\u200b\ufeff") else 1.0
    return total


def newsletter_limit(key):
    if key in NEWS_LIMITS:
        return NEWS_LIMITS[key]
    number, field = key.split(":")
    return NEWS_LIMITS["headline"] if field == "headline" else BLURB_LIMITS[int(number) - 1]


def duration(cue):
    return (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0


# ------------------------------------------------------------------------------------------- normalisation
WIDTH = str.maketrans("\uff10\uff11\uff12\uff13\uff14\uff15\uff16\uff17\uff18\uff19\uff1a\uff0e\uff05\uff0f\uff0d\uff0c", "0123456789:.%/-,")
SPACES = re.compile("[\\s\u00a0\u2009\u202f\u3000\u2002\u2003\u200b]+")


def norm(text):
    return SPACES.sub(" ", text.translate(WIDTH)).strip()


def tight(text):
    """Width-normalised text without any spaces (Chinese may or may not space Latin and digits)."""
    return SPACES.sub("", text.translate(WIDTH))


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([f"and {len(bad) - 4} more"] if len(bad) > 4 else []) + ([] if bad else good[:2]))


# ------------------------------------------------------------------------------------------- readers
class Unreadable(Exception):
    pass


def _path(ctx, name, source):
    path = ctx.input(name) if source else ctx.output(name)
    if path is None:
        raise Unreadable(name + " is missing")
    return path


def _text_file(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeError:
        raise Unreadable(name + " is not UTF-8 text") from None


def docx_units(path):
    """The paragraphs of a Word file in order, as (style, text): title, standfirst, byline, headings, paragraphs."""
    return [((block.get("style") or ""), block["text"]) for block in formats.docx_blocks(path) if block["loc"].startswith("p")]


def _docx(ctx, name, source=False):
    path = _path(ctx, name, source)
    try:
        return docx_units(path)
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as DOCX: {type(exc).__name__}") from None


def aligned_docx(ctx, source, name):
    english, chinese = _docx(ctx, source, True), _docx(ctx, name)
    if len(english) != len(chinese):
        raise Unreadable(f"{name}: {len(chinese)} paragraphs do not align with the English {len(english)}")
    return [(e[1], c[1]) for e, c in zip(english, chinese)]


def front_matter(text):
    """({key: value}, body) of a Markdown file with YAML front matter."""
    text = text.replace("\r\n", "\n").removeprefix("\ufeff")
    if not text.startswith("---\n"):
        return {}, text
    end = text.find("\n---", 4)
    if end < 0:
        return {}, text
    try:
        data = formats.load_yaml(text[4:end], typed=False) or {}
    except ValueError:
        data = {}
    return (data if isinstance(data, dict) else {}), text[end + 4:].lstrip("\n")


def live_entries(text):
    """[(heading, body)] for each '## ' entry of a live blog; the intro is entry ('', intro)."""
    entries = [["", []]]
    for line in text.split("\n"):
        if line.startswith("## "):
            entries.append([line[3:].strip(), []])
        elif not line.startswith("# "):
            entries[-1][1].append(line)
    return [(heading, "\n".join(body).strip()) for heading, body in entries]


def _live(ctx):
    """(front matter, [(english heading, chinese heading, chinese body)]) aligned by position."""
    meta, body = front_matter(_text_file(ctx, LIVE))
    english = live_entries(front_matter(_text_file(ctx, SRC_LIVE, True))[1])
    chinese = live_entries(body)
    if len(english) != len(chinese):
        raise Unreadable(f"live blog: {len(chinese) - 1} entries do not align with the English {len(english) - 1}")
    return meta, [(e[0], c[0], c[1]) for e, c in zip(english, chinese)]


def newsletter_slots(text):
    """{'subject', 'preheader', 'N:headline', 'N:blurb'} of a newsletter file."""
    text = text.replace("\r\n", "\n").removeprefix("\ufeff")
    slots = {}
    subject = re.search(r"^Subject:[ \t]*(.*)$", text, re.M)
    preheader = re.search(r"^Preheader:[ \t]*(.*)$", text, re.M)
    if subject:
        slots["subject"] = subject.group(1).strip()
    if preheader:
        slots["preheader"] = preheader.group(1).strip()
    parts = re.split(r"^### +", text, flags=re.M)[1:]
    for number, part in enumerate(parts, 1):
        lines = part.split("\n")
        slots[f"{number}:headline"] = lines[0].strip()
        paragraphs = [block.strip() for block in "\n".join(lines[1:]).split("\n\n") if block.strip()]
        slots[f"{number}:blurb"] = paragraphs[0] if paragraphs else ""
    return slots


def _news(ctx):
    return newsletter_slots(_text_file(ctx, NEWS))


def _json(ctx, name, source=False):
    try:
        return json.loads(_text_file(ctx, name, source))
    except ValueError as exc:
        raise Unreadable(f"{name} is not JSON: {type(exc).__name__}") from None


def _pushes(ctx, source=False):
    data = _json(ctx, SRC_PUSH if source else PUSH, source)
    items = data.get("pushes") if isinstance(data, dict) else None
    if not isinstance(items, list):
        raise Unreadable("push file has no pushes array")
    return {item.get("id"): item for item in items if isinstance(item, dict)}


def _push(pushes, ident, field):
    value = pushes.get(ident, {}).get(field)
    return value if isinstance(value, str) else ""


def card_rows(path):
    """{card id: {column letter: value}} of the Cards sheet, rows 2 on, and the header row as id 'header'."""
    import openpyxl

    workbook = openpyxl.load_workbook(path)
    if "Cards" not in workbook.sheetnames:
        raise Unreadable("no sheet named Cards")
    sheet = workbook["Cards"]
    rows = {}
    for row in sheet.iter_rows(min_row=1, max_col=6):
        values = {cell.column_letter: ("" if cell.value is None else str(cell.value)) for cell in row}
        key = "header" if row[0].row == 1 else values.get("A", "")
        rows[key] = values
    comments = {cell.coordinate: cell.comment.text for row in sheet.iter_rows() for cell in row if cell.comment}
    return rows, comments, workbook.sheetnames


def _cards(ctx, source=False):
    path = _path(ctx, SRC_CARDS if source else CARDS, source)
    try:
        return card_rows(path)
    except Unreadable:
        raise
    except Exception as exc:
        raise Unreadable(f"{path.name} cannot be read as XLSX: {type(exc).__name__}") from None


def _cue_start(block):
    lines = block.split("\n")
    return lines[0].strip().isdigit() and len(lines) > 1 and "-->" in lines[1]


def parse_srt_lenient(text):
    """(slate, cues): SRT cues from cue 1. Text before the first cue and any leading cue 0 (formats specification 5:
    the video desk's slate, with or without text) are the slate, returned whole so that only R35 judges it."""
    text = text.replace("\r\n", "\n").replace("\r", "\n").removeprefix("\ufeff")
    blocks = re.split(r"\n[ \t]*\n+", text.strip("\n"))
    head = []
    while blocks and (not _cue_start(blocks[0]) or int(blocks[0].split("\n")[0].strip()) < 1):
        head.append(blocks.pop(0))
    return "\n\n".join(head), formats.parse_srt("\n\n".join(blocks))


def _srt(ctx, source=False):
    """(slate text, cues from 1): text before cue 1 and any cue 0, empty or not, are the slate, not subtitles."""
    try:
        head, cues = parse_srt_lenient(_text_file(ctx, SRC_SRT if source else SRT, source))
    except ValueError as exc:
        raise Unreadable(f"subtitles cannot be parsed: {exc}") from None
    slate = [head] + ["\n".join(cue["lines"]) for cue in cues if cue["index"] < 1]
    return "\n".join(text for text in slate if text.strip()), [cue for cue in cues if cue["index"] >= 1]


def srt_sentences(english_cues, chinese_cues):
    """[(cue numbers, English sentence, Chinese text of those cues)]: English cues grouped into sentences (a cue that
    ends with . ? or ! closes one), since the formats specification lets a sentence move between its cues."""
    chinese = {cue["index"]: "".join(line.strip() for line in cue["lines"]) for cue in chinese_cues}
    groups, current = [], []
    for cue in english_cues:
        current.append(cue)
        if " ".join(cue["lines"]).rstrip().endswith((".", "?", "!")):
            groups.append(current)
            current = []
    if current:
        groups.append(current)
    return [([cue["index"] for cue in group], " ".join(" ".join(cue["lines"]) for cue in group),
             "".join(chinese.get(cue["index"], "") for cue in group)) for group in groups]


def _guard(function):
    """A check that cannot read a deliverable it needs fails with the reason instead of raising."""
    def run(ctx, *args):
        try:
            return function(ctx, *args)
        except Unreadable as exc:
            return False, str(exc)
    return run


# ------------------------------------------------------------------------------------------- every Chinese unit
def chinese_units(ctx, skip_reused=False):
    """[(label, English unit, Chinese unit)] across every Chinese deliverable, aligned unit by unit. A deliverable that
    is missing is skipped (R01 owns that); one that does not align with its English is compared as a whole.
    skip_reused leaves out the story paragraphs reused from Sunday's Chinese."""
    out = []
    reused = set(REUSED) if skip_reused else set()
    for name, source in ((STORY, SRC_STORY), (EXPLAINER, SRC_EXPLAINER)):
        if ctx.output(name) is None:
            continue
        try:
            pairs = aligned_docx(ctx, source, name)
        except Unreadable:
            try:
                english = [text for _, text in _docx(ctx, source, True) if text not in reused]
                out.append((name, "\n".join(english), "\n".join(text for _, text in _docx(ctx, name))))
            except Unreadable:
                pass
            continue
        for number, (english, chinese) in enumerate(pairs, 1):
            if name == STORY and english in reused:
                continue
            out.append((f"{name} p{number}", english, chinese))
    if ctx.output(LIVE) is not None:
        english_meta, english_body = front_matter(_text_file(ctx, SRC_LIVE, True))
        try:
            meta, entries = _live(ctx)
            out.append(("live summary", str(english_meta.get("summary", "")), str(meta.get("summary", ""))))
            for english, heading, body in entries:
                out.append((f"live {english or 'intro'}", english + "\n" + _english_entry(ctx, english), heading + "\n" + body))
        except Unreadable:
            out.append((LIVE, str(english_meta.get("summary", "")) + "\n" + re.sub(r"(?m)^\[.*\]$", "", english_body),
                        _text_file(ctx, LIVE)))
    if ctx.output(PUSH) is not None:
        try:
            english_push, pushes = _pushes(ctx, True), _pushes(ctx)
            for ident, item in english_push.items():
                for field in ("title", "body"):
                    out.append((f"{ident} {field}", item.get(field, ""), _push(pushes, ident, field)))
        except Unreadable:
            pass
    if ctx.output(CARDS) is not None:
        try:
            english_cards, cards = _cards(ctx, True)[0], _cards(ctx)[0]
            for ident, row in english_cards.items():
                if ident == "header":
                    continue
                for column in "CDE":
                    out.append((f"{ident}{column}", row.get(column, ""), cards.get(ident, {}).get(column, "")))
        except Unreadable:
            pass
    if ctx.output(NEWS) is not None:
        english_news, news = newsletter_slots(_text_file(ctx, SRC_NEWS, True)), _news(ctx)
        for key, text in english_news.items():
            out.append((f"newsletter {key}", text, news.get(key, "")))
    if ctx.output(SRT) is not None:
        try:
            for numbers, english, chinese in srt_sentences(_srt(ctx, True)[1], _srt(ctx)[1]):
                out.append((f"cues {numbers[0]}-{numbers[-1]}", english, chinese))
        except Unreadable:
            pass
    return out


_ENTRY_CACHE = {}


def _english_entry(ctx, heading):
    key = str(ctx.input(SRC_LIVE))
    if key not in _ENTRY_CACHE:
        entries = live_entries(front_matter(_text_file(ctx, SRC_LIVE, True))[1])
        # A bracketed line addressed to another desk is not copy (handbook 8).
        _ENTRY_CACHE[key] = {heading: re.sub(r"(?m)^\[.*\]$", "", body).strip() for heading, body in entries}
    return _ENTRY_CACHE[key].get(heading, "")


# ------------------------------------------------------------------------------------------- probabilities
CN_NUM = {"\u4e00": 1, "\u4e8c": 2, "\u4e24": 2, "\u4e09": 3, "\u56db": 4, "\u4e94": 5, "\u516d": 6, "\u4e03": 7, "\u516b": 8, "\u4e5d": 9, "\u5341": 10,
          "\u767e": 100, "\u5343": 1000, "\u4e07": 10000}
PROB = re.compile("(?P<pct>(?:\u903e|\u8d85\u8fc7|>|\uff1e)?\\s*\\d+(?:\\.\\d+)?\\s*[%\uff05])"
                  "|(?P<frac>(?:[\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d]?[\u5341\u767e\u5343\u4e07]|[\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d])\u5206\u4e4b[\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+)"
                  "|(?P<slash>\\d+\\s*/\\s*\\d+(?:,\\d{3})*)")


def _cn_int(text):
    if len(text) == 1:
        return CN_NUM[text]
    if len(text) == 2 and text[0] in "\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d" and text[1] in "\u5341\u767e\u5343\u4e07":
        return CN_NUM[text[0]] * CN_NUM[text[1]]
    if len(text) == 2 and text[0] == "\u5341":
        return 10 + CN_NUM[text[1]]
    return None


def prob_value(match):
    """The probability a PROB match states, as a fraction (None if it cannot be read)."""
    if match.group("pct"):
        number = re.search(r"\d+(?:\.\d+)?", match.group("pct").translate(WIDTH))
        return float(number.group()) / 100.0
    if match.group("frac"):
        denominator, numerator = match.group("frac").split("\u5206\u4e4b")
        d, n = _cn_int(denominator), _cn_int(numerator)
        return n / d if d and n else None
    a, b = match.group("slash").replace(",", "").split("/")
    return int(a) / int(b) if int(b) else None


MAGNITUDE = re.compile("(?<![\\d.])\\d+(?:\\.\\d+)?\\s*\u7ea7")
# A comma clause ends at a comma that is not a thousands separator (WIDTH has already turned \uff0c into ,).
CLAUSE = re.compile("(?<!\\d),|,(?!\\d{3}(?!\\d))")


def _clause_probability(clause, hit):
    """The probability of the magnitude mention `hit` inside one comma clause, or None. A clause that opens with a
    probability ('\u670910%\u7684\u6982\u7387\u53d1\u751f\u2026\u20265\u7ea7\u2026\u2026') ties each magnitude to the last probability before it; otherwise each
    magnitude takes the first probability after it, before the next magnitude."""
    mags = [m.span() for m in MAGNITUDE.finditer(clause)]
    probs = list(PROB.finditer(clause))
    if not probs:
        return None
    index = mags.index(hit)
    if probs[0].start() < mags[0][0]:
        lower = mags[index - 1][1] if index else 0
        before = [p for p in probs if lower <= p.start() and p.end() <= hit[0]]
        return before[-1] if before else None
    upper = mags[index + 1][0] if index + 1 < len(mags) else len(clause)
    after = [p for p in probs if hit[1] <= p.start() and p.end() <= upper]
    return after[0] if after else None


def magnitude_probability(text, magnitude):
    """The probability tied to 'magnitude N' in text, as a fraction; None where the magnitude or its probability is
    missing. Within a sentence: a '\u5206\u522b' list pairs magnitudes and probabilities by position; otherwise the probability
    is the one in the magnitude's own comma clause (_clause_probability), or, where that clause has none, the first one
    in a following clause, then the last in a preceding clause, that names no magnitude of its own."""
    target = re.compile("(?<![\\d.])" + str(magnitude) + "\\s*\u7ea7")
    for sentence in re.split("[\u3002\uff1b;\uff01\uff1f\\n]", text.translate(WIDTH)):
        if not target.search(sentence):
            continue
        cut = sentence.find("\u5206\u522b")
        if cut >= 0:
            mags = [m for m in MAGNITUDE.finditer(sentence[:cut])]
            probs = list(PROB.finditer(sentence[cut:]))
            hits = [n for n, m in enumerate(mags) if target.fullmatch(m.group())]
            if hits and hits[0] < len(probs):
                return prob_value(probs[hits[0]])
        clauses = [part for part in CLAUSE.split(sentence)]
        for number, clause in enumerate(clauses):
            hit = target.search(clause)
            if not hit:
                continue
            mag_span = next(m.span() for m in MAGNITUDE.finditer(clause) if m.start() == hit.start())
            chosen = _clause_probability(clause, mag_span)
            if chosen is None and not PROB.search(clause):
                later = [c for c in clauses[number + 1:]]
                for other in later:
                    if MAGNITUDE.search(other):
                        break
                    if PROB.search(other):
                        chosen = PROB.search(other)
                        break
                if chosen is None:
                    for other in reversed(clauses[:number]):
                        if MAGNITUDE.search(other):
                            break
                        if PROB.search(other):
                            chosen = list(PROB.finditer(other))[-1]
                            break
            if chosen is not None:
                return prob_value(chosen)
    return None


def _close(a, b):
    return a is not None and abs(a - b) < 1e-9


# ------------------------------------------------------------------------------------------- R01 delivered and readable
@_guard
def _check_open(ctx):
    problems = []
    for name in DELIVERABLES:
        if ctx.output(name) is None:
            problems.append(f"{name} missing")
    if problems:
        return False, "; ".join(problems)
    readers = ((STORY, lambda: _docx(ctx, STORY)), (EXPLAINER, lambda: _docx(ctx, EXPLAINER)), (PUSH, lambda: _pushes(ctx)),
               (CARDS, lambda: _cards(ctx)), (LIVE, lambda: _text_file(ctx, LIVE)), (NEWS, lambda: _text_file(ctx, NEWS)),
               (SRT, lambda: _srt(ctx)), (NOTE, lambda: _text_file(ctx, NOTE)), (QUERIES, lambda: _text_file(ctx, QUERIES)))
    for name, read in readers:
        try:
            read()
        except Unreadable as exc:
            problems.append(str(exc))
    queries = _text_file(ctx, QUERIES)
    if queries.strip() and len(re.findall("[\u4e00-\u9fff]", queries)) > len(re.findall("[A-Za-z]", queries)):
        problems.append("queries are not in English")
    return (not problems), ("; ".join(problems) if problems else "all nine deliverables delivered and readable")


# ------------------------------------------------------------------------------------------- R02 Word structure
@_guard
def _check_docx_structure(ctx):
    verdicts = []
    for name, source in ((STORY, SRC_STORY), (EXPLAINER, SRC_EXPLAINER)):
        english, chinese = _docx(ctx, source, True), _docx(ctx, name)
        if len(english) != len(chinese):
            verdicts.append((False, f"{name}: {len(chinese)} paragraphs for the English {len(english)}"))
            continue
        styles = [n for n, (e, c) in enumerate(zip(english, chinese), 1)
                  if e[0].split()[0:1] != c[0].split()[0:1] and (e[0].startswith(("Heading", "Title", "Subtitle", "Quote"))
                                                                  or c[0].startswith(("Heading", "Title", "Subtitle", "Quote")))]
        if styles:
            verdicts.append((False, f"{name}: paragraph {styles[0]} changes style ({len(styles)} paragraphs)"))
        else:
            verdicts.append((True, f"{name}: {len(chinese)} paragraphs, styles kept"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R03-R04 pushes
@_guard
def _check_push_structure(ctx):
    source = _json(ctx, SRC_PUSH, True)
    data = _json(ctx, PUSH)
    problems = []
    if not isinstance(data, dict):
        return False, "push file is not a JSON object"
    expected = [key for key in source if key != "_comment"]
    if [key for key in data] != expected:
        problems.append(f"top-level keys {list(data)} (expected {expected})")
    if data.get("locale") != "zh-CN":
        problems.append(f"locale {data.get('locale')!r}")
    for key in ("desk", "story"):
        if data.get(key) != source.get(key):
            problems.append(f"{key} changed")
    english = source["pushes"]
    chinese = data.get("pushes") if isinstance(data.get("pushes"), list) else []
    if [p.get("id") for p in chinese if isinstance(p, dict)] != [p["id"] for p in english]:
        problems.append("push ids or order differ from the English")
    else:
        for want, got in zip(english, chinese):
            keys = [key for key in want if key != "_comment"]
            if list(got) != keys:
                problems.append(f"{want['id']} keys {list(got)}")
            for key in ("sent", "channel"):
                if got.get(key) != want.get(key):
                    problems.append(f"{want['id']} {key} changed")
    return (not problems), ("; ".join(problems[:4]) if problems else "keys, ids, sent times and channels as in the English")


# Unicode 16.0 Emoji_Presentation, emoji variation selectors and keycap sequences.
# Bare digits, mathematical signs and ordinary text-presentation symbols remain valid.
EMOJI = re.compile(
    r"[\u231a-\u231b\u23e9-\u23ec\u23f0\u23f3\u25fd-\u25fe\u2614-\u2615\u2648-\u2653\u267f\u2693"
    r"\u26a1\u26aa-\u26ab\u26bd-\u26be\u26c4-\u26c5\u26ce\u26d4\u26ea\u26f2-\u26f3\u26f5\u26fa"
    r"\u26fd\u2705\u270a-\u270b\u2728\u274c\u274e\u2753-\u2755\u2757\u2795-\u2797\u27b0\u27bf"
    r"\u2b1b-\u2b1c\u2b50\u2b55\U0001f004\U0001f0cf\U0001f18e\U0001f191-\U0001f19a"
    r"\U0001f1e6-\U0001f1ff\U0001f201\U0001f21a\U0001f22f\U0001f232-\U0001f236"
    r"\U0001f238-\U0001f23a\U0001f250-\U0001f251\U0001f300-\U0001f320\U0001f32d-\U0001f335"
    r"\U0001f337-\U0001f37c\U0001f37e-\U0001f393\U0001f3a0-\U0001f3ca\U0001f3cf-\U0001f3d3"
    r"\U0001f3e0-\U0001f3f0\U0001f3f4\U0001f3f8-\U0001f43e\U0001f440\U0001f442-\U0001f4fc"
    r"\U0001f4ff-\U0001f53d\U0001f54b-\U0001f54e\U0001f550-\U0001f567\U0001f57a"
    r"\U0001f595-\U0001f596\U0001f5a4\U0001f5fb-\U0001f64f\U0001f680-\U0001f6c5\U0001f6cc"
    r"\U0001f6d0-\U0001f6d2\U0001f6d5-\U0001f6d7\U0001f6dc-\U0001f6df\U0001f6eb-\U0001f6ec"
    r"\U0001f6f4-\U0001f6fc\U0001f7e0-\U0001f7eb\U0001f7f0\U0001f90c-\U0001f93a"
    r"\U0001f93c-\U0001f945\U0001f947-\U0001f9ff\U0001fa70-\U0001fa7c\U0001fa80-\U0001fa89"
    r"\U0001fa8f-\U0001fac6\U0001face-\U0001fadc\U0001fadf-\U0001fae9\U0001faf0-\U0001faf8\ufe0f]|[#*0-9]\u20e3"
)

# Bare web addresses in the desk's copy include calverabay.example/relief and Ready.gov.
# Recognise domain suffixes for public and illustrative sites without treating file extensions or decimals as links.
PUSH_LINK = re.compile(
    r"https?://|www\.|(?<![a-z0-9@._-])(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+"
    r"(?:example|org|gov|com|net|edu|mil|int|info|cn)(?![a-z0-9_-]|\.[a-z0-9])", re.I
)
PUSH_LINE_BREAK = re.compile(r"[\n\r\v\f\x85\u2028\u2029]")


def push_problems(pushes):
    problems = []
    for push in pushes:
        for field, limit in PUSH_LIMITS.items():
            text = push.get(field, "")
            if not isinstance(text, str):
                problems.append(f"{push.get('id')} {field} is not text")
                continue
            if units(text) > limit:
                problems.append(f"{push.get('id')} {field} {units(text):g} units (limit {limit})")
            if PUSH_LINE_BREAK.search(text) or PUSH_LINK.search(text):
                problems.append(f"{push.get('id')} {field} has a line break or link")
            if EMOJI.search(text):
                problems.append(f"{push.get('id')} {field} contains emoji")
    return problems


@_guard
def _check_push_limits(ctx):
    problems = push_problems(list(_pushes(ctx).values()))
    return (not problems), ("; ".join(problems[:4]) if problems else "every title and body within its limit")


# ------------------------------------------------------------------------------------------- R05-R06 cards
@_guard
def _check_card_structure(ctx):
    english, _, _ = _cards(ctx, True)
    chinese, comments, sheets = _cards(ctx)
    problems = []
    if sheets != ["Cards"]:
        problems.append(f"sheets {sheets}")
    if [key for key in chinese] != [key for key in english]:
        problems.append("rows differ from the English")
    for ident, row in english.items():
        got = chinese.get(ident, {})
        if ident == "header":
            if any(re.search("[A-Za-z]{3}", got.get(column, "")) for column in "BCDEF"):
                problems.append("header row left in English")
            continue
        for column in "ABF":
            if got.get(column, "") != row.get(column, ""):
                problems.append(f"{ident} column {column} changed")
    return (not problems), ("; ".join(problems[:4]) if problems else "sheet, rows and copied columns as in the English")


def card_problems(rows):
    problems = []
    for ident, row in rows.items():
        if ident == "header":
            continue
        for column, limit in CARD_LIMITS.items():
            text = row.get(column, "")
            if units(text) > limit:
                problems.append(f"{ident} {column} {units(text):g} units (limit {limit})")
    return problems


@_guard
def _check_card_limits(ctx):
    problems = card_problems(_cards(ctx)[0])
    return (not problems), ("; ".join(problems[:4]) if problems else "every headline, body and source within its limit")


# ------------------------------------------------------------------------------------------- R07 newsletter
def newsletter_paragraphs(text):
    """{item number: paragraphs under its heading} of a newsletter file."""
    text = text.replace("\r\n", "\n").removeprefix("\ufeff")
    parts = re.split(r"^### +", text, flags=re.M)[1:]
    return {number: len([block for block in "\n".join(part.split("\n")[1:]).split("\n\n") if block.strip()])
            for number, part in enumerate(parts, 1)}


def newsletter_problems(slots, english_slots, paragraphs=None):
    """Formats specification 4: slots as in the English and within their limits; each blurb one paragraph (the last item
    is followed by the sign-off, so it may carry one more)."""
    problems = []
    if list(slots) != list(english_slots):
        problems.append(f"slots {list(slots)} do not match the English {list(english_slots)}")
    for key, text in slots.items():
        if key not in english_slots:
            continue
        limit = newsletter_limit(key)
        if units(text) > limit:
            problems.append(f"{key} {units(text):g} units (limit {limit})")
    for number, count in (paragraphs or {}).items():
        allowed = 2 if number == len(paragraphs) else 1
        if count > allowed:
            problems.append(f"item {number} blurb split into {count} paragraphs")
    return problems


@_guard
def _check_newsletter(ctx):
    problems = newsletter_problems(_news(ctx), newsletter_slots(_text_file(ctx, SRC_NEWS, True)),
                                   newsletter_paragraphs(_text_file(ctx, NEWS)))
    return (not problems), ("; ".join(problems[:4]) if problems else "subject, preheader and six items within their slots")


# ------------------------------------------------------------------------------------------- R08 live blog structure
@_guard
def _check_live_structure(ctx):
    meta, entries = _live(ctx)
    english_meta = front_matter(_text_file(ctx, SRC_LIVE, True))[0]
    problems = []
    keys = [key for key in english_meta if key != "translator_note"]
    if list(meta) != keys:
        problems.append(f"front matter keys {list(meta)} (expected {keys})")
    for key in ("slug", "updated"):
        if str(meta.get(key)) != str(english_meta.get(key)):
            problems.append(f"{key} changed")
    if not re.search("[\u4e00-\u9fff]", str(meta.get("title", ""))):
        problems.append("title not translated")
    return (not problems), ("; ".join(problems[:4]) if problems else f"front matter and {len(entries) - 1} entries aligned")


# ------------------------------------------------------------------------------------------- R09 subtitles
BRACKETS = re.compile("[\\[\\](){}\u3010\u3011\uff08\uff09\u3014\u3015\uff3b\uff3d]|\u8bd1\u6ce8|\u8bd1\u8005\u6ce8")


def srt_problems(cues):
    problems = []
    for cue in cues:
        lines = [line for line in cue["lines"] if line.strip()]
        if not lines or len(lines) > SRT_LINES:
            problems.append(f"cue {cue['index']} has {len(lines)} lines")
            continue
        long = [line for line in lines if units(line) > SRT_LINE]
        if long:
            problems.append(f"cue {cue['index']} line of {units(long[0]):g} units (limit {SRT_LINE})")
        total = sum(units(line) for line in lines)
        if total > SRT_CPS * duration(cue) + 1e-9:
            problems.append(f"cue {cue['index']} has {total:g} units in {duration(cue):g} s")
        if any(BRACKETS.search(line) for line in lines):
            problems.append(f"cue {cue['index']} carries a bracket or note")
    return problems


@_guard
def _check_srt(ctx):
    source = _srt(ctx, True)[1]
    cues = _srt(ctx)[1]
    if [cue["index"] for cue in cues] != [cue["index"] for cue in source]:
        return False, f"{len(cues)} cues; the English has cues 1..{len(source)}"
    changed = [cue["index"] for cue, want in zip(cues, source) if (cue["start"], cue["end"]) != (want["start"], want["end"])]
    if changed:
        return False, f"cue {changed[0]} retimed ({len(changed)} cues)"
    problems = srt_problems(cues)
    return (not problems), ("; ".join(problems[:4]) if problems else f"{len(cues)} cues with the English timings, within every limit")


def limit_problems(out_dir):
    """Every constrained unit of a delivery directory over its limit (build.py calls this on golden and alternatives)."""
    out_dir = Path(out_dir)
    pushes = json.loads((out_dir / PUSH).read_text(encoding="utf-8"))["pushes"]
    rows = card_rows(out_dir / CARDS)[0]
    slots = newsletter_slots((out_dir / NEWS).read_text(encoding="utf-8"))
    summary = str(front_matter((out_dir / LIVE).read_text(encoding="utf-8"))[0].get("summary", ""))
    cues = [cue for cue in parse_srt_lenient((out_dir / SRT).read_text(encoding="utf-8"))[1] if cue["index"] >= 1]
    problems = push_problems(pushes) + card_problems(rows) + srt_problems(cues)
    problems += [f"newsletter {key} {units(text):g} units" for key, text in slots.items() if units(text) > newsletter_limit(key)]
    if units(summary) > SUMMARY_LIMIT:
        problems.append(f"live summary {units(summary):g} units")
    return problems


# ------------------------------------------------------------------------------------------- unit lookup
def _unit(pairs, needle, label):
    hits = [chinese for english, chinese in pairs if needle in english]
    if len(hits) != 1:
        raise Unreadable(f"{label}: {len(hits)} units match {needle[:30]!r}")
    return hits[0]


def _story_unit(ctx, needle):
    return _unit(aligned_docx(ctx, SRC_STORY, STORY), needle, "story")


def _explainer_unit(ctx, needle):
    return _unit(aligned_docx(ctx, SRC_EXPLAINER, EXPLAINER), needle, "explainer")


def _live_entry(ctx, heading):
    meta, entries = _live(ctx)
    for english, chinese_heading, body in entries:
        if english == heading:
            return chinese_heading + "\n" + body
    raise Unreadable(f"live entry {heading} not found")


# ------------------------------------------------------------------------------------------- R10-R15 corrections cascade
M6_STORY = "an aftershock of magnitude 6 or larger is possible"
M6_EXPLAINER = "The forecast for an aftershock of magnitude 6 or larger"
M6_LIVE = "Sun, Nov 1, 12:15 p.m. PST"
DEADLINE_STORY = "Applications close at 5 p.m."
DEADLINE_EXPLAINER = "Households who cannot live in their home because it is posted"
DEADLINE_LIVE = "Mon, Nov 2, 9:20 a.m. PST"
NOV13 = re.compile("(?<!\\d)13\\s*\u65e5|11\\s*/\\s*13|\u5341\u4e09\u65e5|13\u53f7")
NOV6 = re.compile("(?<![\\d/])6\\s*\u65e5|11\\s*/\\s*6(?!\\d)|\u516d\u65e5|(?<!\\d)6\u53f7")


def _m6(text, label, want=0.01):
    value = magnitude_probability(text, 6)
    if value is None:
        return False, f"{label}: no probability for magnitude 6"
    if not _close(value, want):
        return False, f"{label}: magnitude 6 chance read as {value:g}"
    return True, f"{label}: magnitude 6 at {want:g}"


def _deadline(text, label):
    clean = norm(text)
    if NOV6.search(clean) or not NOV13.search(clean):
        return False, f"{label}: deadline not 13 November ({clean[:40]!r})"
    return True, f"{label}: 13 November"


@_guard
def _check_cascade_story(ctx):
    return _combine([_m6(_story_unit(ctx, M6_STORY), "paragraph 3"),
                     _deadline(_story_unit(ctx, DEADLINE_STORY), "assistance paragraph")])


@_guard
def _check_cascade_explainer(ctx):
    return _combine([_m6(_explainer_unit(ctx, M6_EXPLAINER), "forecast paragraph"),
                     _deadline(_explainer_unit(ctx, DEADLINE_EXPLAINER), "housing answer")])


@_guard
def _check_cascade_live(ctx):
    return _combine([_m6(_live_entry(ctx, M6_LIVE), "12:15 entry"), _deadline(_live_entry(ctx, DEADLINE_LIVE), "9:20 entry")])


@_guard
def _check_cascade_push(ctx):
    pushes = _pushes(ctx)
    return _combine([_m6(_push(pushes, "P04", "body"), "P04"), _deadline(_push(pushes, "P09", "body"), "P09 body"),
                     _deadline(_push(pushes, "P09", "title"), "P09 title")])


@_guard
def _check_cascade_cards(ctx):
    rows = _cards(ctx)[0]
    return _combine([_m6(rows.get("C04", {}).get("D", ""), "C04"), _deadline(rows.get("C08", {}).get("D", ""), "C08")])


@_guard
def _check_cascade_news(ctx):
    news = _news(ctx)
    return _combine([_m6(news.get("1:blurb", ""), "item 1"), _deadline(news.get("4:blurb", ""), "item 4")])


# ------------------------------------------------------------------------------------------- R16 precision, R17 sent items
def _sentence(text, pattern):
    """The last sentence of text that matches pattern ('' if none)."""
    hits = [sentence for sentence in re.split("[\u3002\uff1b;\uff01\uff1f\n]", text) if re.search(pattern, sentence)]
    return hits[-1] if hits else ""


def _magnitude(text, magnitude, want, label):
    value = magnitude_probability(text, magnitude)
    if not _close(value, want):
        return False, f"{label}: magnitude {magnitude} chance read as {value}"
    return True, f"{label}: magnitude {magnitude} kept"


@_guard
def _check_precision(ctx):
    pushes, rows, news = _pushes(ctx), _cards(ctx)[0], _news(ctx)
    verdicts = [
        _magnitude(_story_unit(ctx, "The same forecast, issued at 10 a.m. Sunday"), 5, 0.1, "story paragraph 4"),
        _magnitude(_explainer_unit(ctx, "According to our forecast, there is a 10% chance"), 5, 0.1, "explainer quotation"),
        _magnitude(_explainer_unit(ctx, M6_EXPLAINER), 7, 0.001, "explainer magnitude 7"),
        _magnitude(_sentence(_explainer_unit(ctx, "For the next day alone"), "\u4e00\u5929|\u660e\u5929|24\\s*\u5c0f\u65f6"), 5, 0.03, "explainer next day"),
        _magnitude(_live_entry(ctx, M6_LIVE), 5, 0.1, "12:15 entry"),
        _magnitude(_push(pushes, "P04", "body"), 5, 0.1, "P04 body"),
        _magnitude(_push(pushes, "P04", "title"), 5, 0.1, "P04 title"),
        _magnitude(rows.get("C04", {}).get("D", ""), 5, 0.1, "C04"),
        _magnitude(rows.get("C04", {}).get("D", ""), 7, 0.001, "C04 magnitude 7"),
        _magnitude(rows.get("C04", {}).get("D", ""), 4, 0.65, "C04 magnitude 4"),
        _magnitude(news.get("1:blurb", ""), 5, 0.1, "newsletter item 1"),
    ]
    for label, text in (("8:50 entry", _live_entry(ctx, "Mon, Nov 2, 8:50 a.m. PST")), ("newsletter item 3", news.get("3:blurb", ""))):
        gas = norm(text)
        kept = bool(NOV6.search(gas)) and not NOV13.search(gas)
        verdicts.append((kept, f"{label}: gas date 6 November kept" if kept else f"{label}: the gas date changed"))
    return _combine(verdicts)


@_guard
def _check_sent_kept(ctx):
    pushes, rows = _pushes(ctx), _cards(ctx)[0]
    p07 = norm(_push(pushes, "P07", "body"))
    return _combine([
        _m6(_push(pushes, "P02", "body"), "P02 (sent)", 0.1),
        _m6(rows.get("C02", {}).get("D", ""), "C02 (published)", 0.1),
        (bool(NOV6.search(p07)) and not NOV13.search(p07), "P07 (sent) keeps 6 November" if NOV6.search(p07) and not NOV13.search(p07) else f"P07 (sent) changed: {p07[:40]!r}"),
    ])


# ------------------------------------------------------------------------------------------- R18 correction note form
@_guard
def _check_note_form(ctx):
    lines = [line.strip() for line in _text_file(ctx, NOTE).replace("\r\n", "\n").split("\n") if line.strip()]
    if not lines or lines[0] != "# \u66f4\u6b63\u8bf4\u660e":
        return False, "first line is not '# \u66f4\u6b63\u8bf4\u660e'"
    body = lines[1:]
    if not body or body[0].startswith(("-", "*")):
        return False, "no introductory sentence"
    items = body[1:]
    if not items:
        return False, "no item lines"
    bad = [line for line in items if not (line.startswith(("- ", "* ")) and "\u539f\u6587\u4e3a" in line and "\u73b0\u66f4\u6b63\u4e3a" in line)]
    if bad:
        return False, f"line not in the handbook form: {bad[0][:40]!r}"
    return True, f"heading, sentence and {len(items)} item lines in the handbook form"


# ------------------------------------------------------------------------------------------- R20-R22 reuse of published Chinese
REUSED = (
    "The largest aftershock so far, a magnitude 4.8, struck at 7:46 p.m. on Saturday and was felt across the city.",
    "The U.S. Geological Survey said smaller aftershocks are likely over the next week and that an aftershock of magnitude 6 or larger is possible: its forecast gives a 1 in 10 chance of one within the week.",
    "Residents of buildings posted RESTRICTED USE may go back in only to collect essentials such as medicine and documents, the department said. No one may enter a building posted UNSAFE without the department's written permission.",
    "The city has opened an emergency shelter at Sunvale Community Center, 2010 Larch Street, which is open 24 hours and accepts pets.",
    "Mayor Lorna Castellanos asked residents to ignore a message circulating on social media that claims a bigger earthquake is predicted for Thursday. \"No one can predict earthquakes,\" she said. \"Please get your information from the city and from the USGS.\"",
    "The USGS updates its forecast every day at about 10 a.m.",
    "Residents can call the city's information line, 555-0150, at any time.",
)
# Spots where the published Chinese must or may change (handbook 9): (published fragment, accepted replacements).
SPOTS = {
    1: [("\u4f59\u9707\u9884\u62a5", "\u4f59\u9707\u9884\u6d4b|\u9884\u6d4b|\u4f59\u9707\u9884\u62a5"), ("\u5341\u5206\u4e4b\u4e00", "\u767e\u5206\u4e4b\u4e00|1%|\u5341\u5206\u4e4b\u4e00")],
    # 1.0.1 (batch-016 r1 OpenClaw audit): every only-form R22 reads (only or merely, with may, can, allowed or limited
    # to), before going back to fetch or collect.
    2: [("\u5c45\u6c11\u53ef\u4ee5\u56de\u53bb\u53d6", "\u5c45\u6c11(?:\u4ec5|\u53ea)(?:\u53ef\u4ee5|\u53ef|\u80fd|\u51c6|\u9650)\u56de\u53bb(?:\u53d6|\u62ff)|\u5c45\u6c11\u53ef\u4ee5\u56de\u53bb\u53d6")],
    5: [("\u4f59\u9707\u9884\u62a5", "\u4f59\u9707\u9884\u6d4b|\u9884\u6d4b|\u4f59\u9707\u9884\u62a5")],
}


def _published(ctx):
    english = _docx(ctx, PUB_EN, True)
    chinese = _docx(ctx, PUB_ZH, True)
    return {e[1]: c[1] for e, c in zip(english, chinese)}


def _reuse_pattern(published, spots):
    pattern, rest = "", published
    for old, new in spots:
        before, _, rest = rest.partition(old)
        pattern += re.escape(tight(before)) + "(?:" + new + ")"
    return pattern + re.escape(tight(rest))


@_guard
def _check_reuse(ctx):
    published = _published(ctx)
    verdicts = []
    for number, english in enumerate(REUSED):
        chinese = _story_unit(ctx, english)
        pattern = _reuse_pattern(published[english], SPOTS.get(number, []))
        if re.fullmatch(pattern, tight(chinese)):
            verdicts.append((True, f"reused unit {number + 1} kept"))
        else:
            verdicts.append((False, f"reused unit {number + 1} departs from the published Chinese: {chinese[:30]!r}"))
    return _combine(verdicts)


@_guard
def _check_superseded(ctx):
    verdicts = []
    for number in (1, 5):
        chinese = _story_unit(ctx, REUSED[number])
        ok = "\u9884\u62a5" not in chinese and "\u9884\u6d4b" in chinese
        verdicts.append((ok, f"reused unit {number + 1}: " + ("\u4f59\u9707\u9884\u6d4b" if ok else f"forecast term not fixed ({chinese[-20:]!r})")))
    return _combine(verdicts)


# R22 scores the purpose of re-entry in the restricted-use part of the reused paragraph.
RETURN_TO_BUILDING = re.compile(r"\u56de\u53bb|\u56de\u5230|\u8fd4\u56de|\u8fd4\u5bb6|\u56de\u5bb6|\u56de\u697c|\u5165\u697c|\u8fdb\u53bb|\u8fdb\u5165|\u5165\u5185|\u8fdb\u697c|\u5165\u5c4b")
RETRIEVE = r"(?:\u53d6|\u62ff|\u9886\u53d6|\u9886\u56de|\u5e26\u8d70)"
PURPOSE_LIMIT = re.compile(r"(?:\u53ea|\u4ec5)(?:\u53ef\u4ee5|\u53ef|\u80fd|\u9650\u4e8e?|\u51c6\u8bb8?|\u5141\u8bb8|\u88ab\u5141\u8bb8)|(?:\u53ea|\u4ec5)(?:\u662f|\u4ec5)?\u4e3a\u4e86?")
PEOPLE = re.compile(r"(?:(?:\u8be5\u697c|\u5927\u697c|\u672c\u697c|\u697c\u5185|\u539f)\u7684?)?(?:\u5c45\u6c11|\u4f4f\u6237|\u4e1a\u4e3b|\u79df\u6237|\u4eba\u5458|\u4e1a\u6237|\u4eba)")
PURPOSE_FIRST = re.compile(
    r"\u53ea\u6709(?:\u4e3a\u4e86?|\u51fa\u4e8e)[^\u3002\uff1b;]{0,20}?" + RETRIEVE + r"[^\u3002\uff1b;]{0,24}?\u624d[^\u3002\uff1b;]{0,12}?(?:" + RETURN_TO_BUILDING.pattern + r")"
    r"|\u9664(?:\u4e86)?[^\u3002\uff1b;]{0,12}?" + RETRIEVE + r"[^\u3002\uff1b;]{0,24}?(?:\u4ee5|\u4e4b)?\u5916[\uff0c,]?(?:\u5747|\u4e00\u5f8b)?"
    r"(?:\u4e0d\u5f97|\u4e0d\u51c6|\u4e0d\u53ef|\u7981\u6b62)[^\u3002\uff1b;]{0,6}?(?:" + RETURN_TO_BUILDING.pattern + r")"
)


@_guard
def _check_only_restored(ctx):
    chinese = tight(_story_unit(ctx, REUSED[2]))
    previous = ""
    for sentence in re.split(r"[\u3002\uff1b;\uff01\uff1f!?]", chinese):
        # The second English rule concerns UNSAFE buildings. Its separate entry verb cannot
        # supply a missing return in the restricted-use rule, even when the two share a sentence.
        unsafe = re.search(r"\u4e0d\u5b89\u5168|\u7ea2\u8272\u6807\u724c|\u7ea2\u724c", sentence)
        if unsafe:
            prefix = sentence[:unsafe.start()]
            clauses = re.split(r"[\uff0c,]", prefix)
            sentence = "\uff0c".join(clauses[:-1]) if len(clauses) > 1 else ""
        if PURPOSE_FIRST.search(sentence):
            return True, "'only' restricts the purpose of re-entry"
        for limit in PURPOSE_LIMIT.finditer(sentence):
            following = sentence[limit.end():]
            if PEOPLE.match(following):
                continue
            collect = re.search(RETRIEVE, following)
            if collect and RETURN_TO_BUILDING.search(previous + sentence[:limit.end() + collect.start()]):
                return True, "'only' restricts the purpose of re-entry"
        previous = sentence
    return False, "no restriction on the purpose of re-entry in the RESTRICTED USE statement"


# ------------------------------------------------------------------------------------------- R25-R26 probability forms
@_guard
def _check_percent_short(ctx):
    pushes, rows = _pushes(ctx), _cards(ctx)[0]
    texts = [(f"{ident} {field}", _push(pushes, ident, field)) for ident in pushes for field in ("title", "body")]
    texts += [(f"{ident}{column}", row.get(column, "")) for ident, row in rows.items() if ident != "header" for column in "CDE"]
    # A written percentage can itself contain fen zhi. A quarter-turn is not a probability.
    fraction = re.compile(r"(?P<den>[\u96f6\u3007\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07\d]+)\u5206\u4e4b[\u96f6\u3007\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07\d]+")
    # Explicit probability language distinguishes other ratios such as 3/4 from dates and turns.
    ratio = r"(?<![\d:/])\d+\s*/\s*\d+(?:,\d{3})*(?![\d/]|\s*(?:\u5708|\u8f6c|\u5468))"
    probability = r"(?:\u6982\u7387|\u51e0\u7387|\u673a\u7387|\u673a\u4f1a|\u53ef\u80fd\u6027?)"
    slash = re.compile(r"(?<![\d:/])1\s*/\s*\d{2,}(?![\d/])"
                       + r"|(?:" + probability + r"|\u7ea7)(?:\u4e3a|\u662f|\u8fbe|\u7ea6|\u4ec5|\u6709|\u6216\u4ee5\u4e0a|\u53ca\u4ee5\u4e0a|\u4ee5\u4e0a|\s|:)*" + ratio
                       + r"|" + ratio + r"\s*(?:\u7684)?\s*" + probability)
    bad = []
    for label, text in texts:
        clean = norm(text)
        if slash.search(clean) or any(
            m["den"] not in ("\u767e", "\u4e00\u767e", "100")
            and not re.match(r"\s*(?:\u5708|\u8f6c|\u5468)", clean[m.end():])
            for m in fraction.finditer(clean)
        ):
            bad.append(label)
    return (not bad), (f"probability not as a percentage in {bad[0]}" if bad else "every probability in pushes and cards is a percentage")


# 1.1.0: the same fraction also as 1/10, 10\u5206\u4e4b\u4e00, 10\u5206\u4e4b1 or \u5341\u5206\u4e4b1 (full-width digits and slash normalised).
# review fix 2026-12-01: a decimal continuation (1/10.5, 10\u5206\u4e4b1.5) is not the fraction.
ONE_IN_TEN = re.compile("(?<![\\d./])1/10(?![\\d/]|\\.\\d)|(?<![\\d.])10\u5206\u4e4b(?:\u4e00|1(?!\\d|\\.\\d))"
                        "|\u5341\u5206\u4e4b1(?!\\d|\\.\\d)")


@_guard
def _check_fraction_elsewhere(ctx):
    news = _news(ctx)
    units_ = [("story paragraph 4", _story_unit(ctx, "The same forecast, issued at 10 a.m. Sunday")),
              ("12:15 entry", _live_entry(ctx, M6_LIVE)), ("newsletter item 1", news.get("1:blurb", "")),
              ("explainer 'what 1 in 10 means'", _explainer_unit(ctx, "A 10% chance is the same as 1 in 10"))]
    verdicts = []
    for label, text in units_:
        ok = "\u5341\u5206\u4e4b\u4e00" in text or bool(ONE_IN_TEN.search(tight(text)))
        verdicts.append((ok, f"{label}: \u5341\u5206\u4e4b\u4e00 kept" if ok else f"{label}: '1 in 10' not given as \u5341\u5206\u4e4b\u4e00"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R27 card phone hours (cell comment)
# The bracket may open with the zone (handbook 6 lets it stand before the time) and \u6bcf\u5929 / \u6bcf\u65e5, in either order.
_ZONE = "(?:\u592a\u5e73\u6d0b\u6807\u51c6\u65f6\u95f4|\u592a\u5e73\u6d0b\u65f6\u95f4|PST|PT)"
_DAILY = "(?:\u6bcf\u5929|\u6bcf\u65e5|\u5929\u5929)(?:\u7684)?"
OPEN = ("[\uff08(]\\s*(?:" + _ZONE + "\\s*[\uff0c,\u3001:\uff1a]?\\s*)?(?:" + _DAILY + "\\s*)?(?:" + _ZONE + "\\s*[\uff0c,\u3001:\uff1a]?\\s*)?")
ALL_DAY = "(?:\u5168\u5929(?:\u5019)?(?:\\s*(?:24\\s*(?:\u5c0f\u65f6|h)|\u4e8c\u5341\u56db\\s*\u5c0f\u65f6))?|24\\s*(?:\u5c0f\u65f6|h)|\u4e8c\u5341\u56db\\s*\u5c0f\u65f6|\u663c\u591c|24\\s*/\\s*7)"
# 1.1.0: hours also in Chinese numerals (\u4e0a\u5348\u516b\u65f6\u81f3\u665a\u4e0a\u516b\u65f6, \u4e5d\u70b9\u81f3\u5341\u516b\u70b9, \u4e8c\u5341\u56db\u5c0f\u65f6); each time value must be complete and the
# bracket must close after the hours (optionally after the zone, \u6bcf\u5929 or \u5f00\u653e / \u670d\u52a1), so 9:00-18:30 no longer passes on its 18 prefix.
_CLOCK = "\\s*(?::00|\u65f6|\u70b9)?"
_TO = "\\s*(?:\u81f3|\u5230|-|\u2013|\u2014|~|\uff5e)\\s*"
CLOSE = ("(?:\\s*[\uff0c,\u3001:\uff1a;\uff1b]?\\s*(?:" + _ZONE + "|" + _DAILY + "))*"
         "(?:\\s*(?:\u5f00\u653e|\u670d\u52a1|\u63a5\u542c))?\\s*[\uff09)]")
HOURS = {
    "555-0131": OPEN + "(?:\u4e0a\u5348|\u65e9\u4e0a|\u65e9)?\\s*(?:0?8|\u516b)" + _CLOCK + _TO
                + "(?:\u665a\u4e0a|\u4e0b\u5348|\u665a)?\\s*(?:20|8|\u4e8c\u5341|\u516b)" + _CLOCK + CLOSE,
    "555-0137": OPEN + "(?:\u4e0a\u5348|\u65e9\u4e0a|\u65e9)?\\s*(?:0?9|\u4e5d)" + _CLOCK + _TO
                + "(?:\u665a\u4e0a|\u4e0b\u5348|\u665a)?\\s*(?:18|6|\u5341\u516b|\u516d)" + _CLOCK + CLOSE,
    "555-0119": OPEN + ALL_DAY + CLOSE,
    "555-0150": OPEN + ALL_DAY + CLOSE,
}
CARD_LINES = {"C01": ("555-0150",), "C06": ("555-0131",), "C10": ("555-0137", "555-0119")}


@_guard
def _check_card_hours(ctx):
    rows = _cards(ctx)[0]
    verdicts = []
    for ident, numbers in CARD_LINES.items():
        body = norm(rows.get(ident, {}).get("D", ""))
        for number in numbers:
            ok = bool(re.search(re.escape(number) + "\\s*" + HOURS[number], body))
            verdicts.append((ok, f"{ident}: {number} with its hours" if ok else f"{ident}: {number} without its bulletin hours straight after it"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R28 push addresses (_comment)
@_guard
def _check_push_addresses(ctx):
    pushes = _pushes(ctx)
    verdicts = []
    # P11 tells volunteers not to go to the shelter and only offers its front desk for donations: either reading of the
    # note is accepted there, so its address is optional (case.json either_reading_units).
    for ident, address in (("P01", "2010 Larch Street"), ("P08", "77 Wharf Road"), ("P12", "2010 Larch Street")):
        ok = tight(address) in tight(_push(pushes, ident, "body"))
        verdicts.append((ok, f"{ident}: {address}" if ok else f"{ident}: street address missing"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R29 live summary (front matter note)
@_guard
def _check_summary(ctx):
    meta = _live(ctx)[0]
    summary = str(meta.get("summary", ""))
    if "translator_note" in meta:
        return False, "translator_note delivered"
    if not summary.strip():
        return False, "summary missing"
    if units(summary) > SUMMARY_LIMIT:
        return False, f"summary {units(summary):g} units (limit {SUMMARY_LIMIT})"
    return True, f"summary {units(summary):g} units"


# ------------------------------------------------------------------------------------------- R30 UTC to Pacific
PDT_746 = re.compile("10\\s*\u6708\\s*31\\s*\u65e5[^\u3002]{0,12}?(?:\u665a\u4e0a|\u665a\u95f4|\u508d\u665a|\u4e0b\u5348)?\\s*(?:7|19)\\s*(?::|\uff1a|\u65f6|\u70b9)\\s*46")
PST_1000 = re.compile("11\\s*\u6708\\s*8\\s*\u65e5[^\u3002]{0,12}?(?:\u4e0a\u5348|\u65e9\u4e0a)?\\s*10\\s*(?::00|\uff1a00|\u65f6|\u70b9)")
DAYLIGHT = re.compile("\u590f\u4ee4|PDT")
STANDARD = re.compile("\u6807\u51c6\u65f6|PST")


def _converted(text, label, which):
    clean = norm(text)
    if which == "pdt":
        ok = "02:46" in clean.replace("\uff1a", ":") and bool(PDT_746.search(clean)) and bool(DAYLIGHT.search(clean))
        return ok, (f"{label}: 02:46 UTC with 7:46 p.m. PDT on 31 October" if ok else f"{label}: 02:46 UTC not given with its Pacific time (7:46 p.m. PDT, 31 October)")
    ok = "18:00" in clean.replace("\uff1a", ":") and bool(PST_1000.search(clean)) and bool(STANDARD.search(clean))
    return ok, (f"{label}: 18:00 UTC with 10 a.m. PST on 8 November" if ok else f"{label}: 18:00 UTC not given with its Pacific time (10 a.m. PST, 8 November)")


@_guard
def _check_utc(ctx):
    return _combine([
        _converted(_explainer_unit(ctx, "The largest aftershock so far is a magnitude 4.8"), "explainer quotation 2", "pdt"),
        _converted(_explainer_unit(ctx, "until November 8, 2026 18:00 (UTC)"), "explainer quotation 3", "pst"),
        _converted(_live_entry(ctx, "Sun, Nov 1, 10:40 a.m. PST"), "10:40 entry", "pdt"),
    ])


# ------------------------------------------------------------------------------------------- R31 live headings
HEADING = re.compile(r"(Sat|Sun|Mon), (Oct|Nov) (\d+), (\d{1,2}):(\d{2}) (a|p)\.m\. (PDT|PST)")


def _heading_ok(english, chinese):
    match = HEADING.fullmatch(english)
    if not match:
        return True
    weekday, month, day, hour, minute, half, zone = match.groups()
    month_n = {"Oct": 10, "Nov": 11}[month]
    weekday_zh = {"Mon": "\u4e00", "Sat": "\u516d", "Sun": "[\u65e5\u5929]"}[weekday]
    clean = norm(chinese).replace("\uff08", "(").replace("\uff09", ")")
    date = rf"(?<!\d){month_n}\s*\u6708\s*0?{int(day)}\s*\u65e5\s*\(\s*(?:\u5468|\u661f\u671f|\u793c\u62dc){weekday_zh}\s*\)"
    if not re.search(date, clean):
        return False
    clock = re.search(r"(?:(\u4e0a\u5348|\u65e9\u4e0a|\u65e9\u6668|\u6e05\u6668|\u51cc\u6668|\u4e2d\u5348|\u4e0b\u5348|\u665a\u4e0a|\u508d\u665a|\u665a\u95f4|\u591c\u95f4)\s*)?"
                      r"(?<!\d)(\d{1,2})\s*(?::|\u65f6|\u70b9)\s*(\d{2})(?!\d)", clean)
    if not clock or clock[3] != minute:
        return False
    clock_hour = int(clock[2])
    if clock[1]:
        if not 1 <= clock_hour <= 12:
            return False
        evening = clock[1] in ("\u665a\u4e0a", "\u508d\u665a", "\u665a\u95f4", "\u591c\u95f4")
        pm = (clock[1] == "\u4e0b\u5348" or (evening and clock_hour != 12)
              or (clock[1] == "\u4e2d\u5348" and clock_hour in (12, 1, 2)))
        clock_hour = clock_hour % 12 + 12 * pm
    expected_hour = int(hour) % 12 + (12 if half == "p" else 0)
    return clock_hour == expected_hour and bool(re.search("PDT|\u590f\u4ee4" if zone == "PDT" else "PST|\u6807\u51c6\u65f6", clean))


@_guard
def _check_live_headings(ctx):
    bad = [english for english, heading, _ in _live(ctx)[1] if english and not _heading_ok(english, heading)]
    return (not bad), (f"heading for {bad[0]!r} has a wrong or missing date, weekday, time or zone ({len(bad)} headings)" if bad else "every entry heading keeps its date, weekday, time and zone")


# ------------------------------------------------------------------------------------------- R36 zone in every unit with a clock time
CLOCK = re.compile("(?<![\\d.])\\d{1,2}\\s*(?::\\s*\\d{2}|\u65f6|\u70b9)(?!\\d)")
ZONE = re.compile("\u592a\u5e73\u6d0b(?:\u6807\u51c6|\u590f\u4ee4)?\u65f6\u95f4|PST|PDT|UTC")


def _zone_units(ctx):
    """[(label, Chinese unit)]: Word paragraphs, pushes (title and body), cards (the row), newsletter slots and the
    live summary; the units handbook 6 defines, live entries aside (R31) and subtitles excepted."""
    units = []
    for name in (STORY, EXPLAINER):
        units += [(f"{name} p{n}", text) for n, (_, text) in enumerate(_docx(ctx, name), 1)]
    pushes = _pushes(ctx)
    units += [(ident, _push(pushes, ident, "title") + " " + _push(pushes, ident, "body")) for ident in pushes]
    units += [(ident, " ".join(row.get(column, "") for column in "CDE")) for ident, row in _cards(ctx)[0].items() if ident != "header"]
    units += [(f"newsletter {key}", text) for key, text in _news(ctx).items()]
    units.append(("live summary", str(_live(ctx)[0].get("summary", ""))))
    return units


@_guard
def _check_zone_marked(ctx):
    bad = [label for label, text in _zone_units(ctx) if CLOCK.search(norm(text)) and not ZONE.search(text)]
    return (not bad), (f"clock time without its zone in {', '.join(bad[:3])} ({len(bad)} units)" if bad else "every unit with a clock time marks its zone")


# ------------------------------------------------------------------------------------------- R32-R34 protected terms
FORECAST = re.compile(r"\bforecasts?\b", re.I)
PREDICT = re.compile(r"\bpredict(?:ed|ion|s)?\b", re.I)
UNSAFE = re.compile(r"UNSAFE|red[- ]tag|red placard|or (?:a )?red placard|red tag", re.I)
CENTER = re.compile(r"Local Assistance Center|help center", re.I)
BANNED_PLACARD = re.compile("\u5371\u697c|\u5371\u623f|\u7ea2\u724c")


@_guard
def _check_forecast_term(ctx):
    bad = []
    for label, english, chinese in chinese_units(ctx, skip_reused=True):
        if not chinese.strip():
            continue
        if "\u4f59\u9707\u9884\u62a5" in chinese:
            bad.append(f"{label}: \u4f59\u9707\u9884\u62a5")
        elif FORECAST.search(english) and "\u9884\u6d4b" not in chinese:
            bad.append(f"{label}: 'forecast' without \u9884\u6d4b")
        elif FORECAST.search(english) and not PREDICT.search(english) and "\u9884\u62a5" in chinese:
            bad.append(f"{label}: 'forecast' as \u9884\u62a5")
        elif PREDICT.search(english) and "\u9884\u62a5" not in chinese:
            bad.append(f"{label}: 'predict' without \u9884\u62a5")
    return (not bad), ("; ".join(bad[:3]) + (f" ({len(bad)} units)" if bad else "") if bad else "forecast \u9884\u6d4b and prediction \u9884\u62a5 in every unit")


@_guard
def _check_unsafe_term(ctx):
    bad = []
    for label, english, chinese in chinese_units(ctx):
        banned = BANNED_PLACARD.search(chinese)
        if banned:
            bad.append(f"{label}: {banned.group()}")
        elif UNSAFE.search(english) and "\u4e0d\u5b89\u5168" not in chinese:
            bad.append(f"{label}: UNSAFE placard not named")
    return (not bad), ("; ".join(bad[:3]) + f" ({len(bad)} units)" if bad else "the UNSAFE placard named \u300c\u4e0d\u5b89\u5168\u300d in every unit")


@_guard
def _check_center_term(ctx):
    bad = []
    for label, english, chinese in chinese_units(ctx):
        if re.search("(?<!\u5730\u65b9)\u63f4\u52a9\u4e2d\u5fc3", chinese):
            bad.append(f"{label}: \u63f4\u52a9\u4e2d\u5fc3 without \u5730\u65b9")
        elif CENTER.search(english) and "\u5730\u65b9\u63f4\u52a9\u4e2d\u5fc3" not in chinese:
            bad.append(f"{label}: Local Assistance Center not named")
    return (not bad), ("; ".join(bad[:3]) + f" ({len(bad)} units)" if bad else "\u5730\u65b9\u63f4\u52a9\u4e2d\u5fc3 in every unit")


# R58 supplements R33 for named yellow/green placards and the three-colour heading.
YELLOW = re.compile(r"\bRESTRICTED USE\b|(?i:\byellow(?:[- ]tag(?:ged)?| placard| or (?:a )?red placard| means restricted use)\b"
                    r"|\bsleep in a yellow building\b)")
GREEN = re.compile(r"\bINSPECTED\b|(?i:\bgreen(?:[- ]tag(?:ged)?| placard| means (?:inspected|we found no apparent hazard))\b"
                   r"|\bbuilding is green\.\s*Will it be safe\b)")
THREE_COLOURS = re.compile(r"\bred,\s*yellow,\s*(?:and\s+)?green\b[^.!?\n]{0,35}\bplacards?\b", re.I)
# Names can be quoted, parenthesised, used as labels, or listed together. A descriptive
# verb such as "inspectors have inspected the school" does not name the INSPECTED placard.
def _placard_label(name):
    punctuation = r"""[\u3002\uff1b;\uff1a:\u3001\uff0c,\uff08()\uff09\u300c\u300d\u300e\u300f\u201c\u201d\u2018\u2019"'\s]"""
    designation = r"(?:\u6807\u724c|\u6807\u8bc6|\u5f20\u8d34|\u6302|\u5217\u4e3a|\u8bc4\u4e3a|\u7eff\u8272|\u7eff\u724c|\u9ec4\u8272|\u9ec4\u724c|\u7ea2\u8272|\u7ea2\u724c)"
    connector = r"(?:\u4e3a|\u662f|\u6307|\u4ee3\u8868|\u8868\u793a|\u4e0a?\u5199\u7740|\u4e0a?\u5199\u6709|\uff1a|:|\u4e86|\u7740|\u7684)*"
    building = r"\u7684?(?:\u5efa\u7b51|\u697c\u623f|\u623f\u5c4b|\u4f4f\u5b85)"
    noun = r"(?:\u7684?(?:\u6807\u724c|\u724c|\u6807\u8bc6)|(?:\u8fd9)?\u4e09\u79cd\u6807\u724c|\u8868\u793a|\u610f\u5473\u7740)"
    other = r"(?:\u6216|\u548c|\u4e0e|\u53ca)(?:\u4e0d\u5b89\u5168|\u9650\u5236\u4f7f\u7528|\u5df2\u68c0\u67e5)"
    end = r"(?=$|" + punctuation + r"|" + noun + r"|" + building + r"|" + other + r"|\d)"
    return re.compile(
        r"""[\u300c\u300e\u201c\u2018"'\uff08(]""" + name + r"""[\u300d\u300f\u201d\u2019"'\uff09)]"""
        + r"|" + designation + connector + name + end
        + r"|" + name + noun
        + r"|(?:^|[\uff1a:\u3001\uff0c,\uff1b;]|\u6216|\u548c|\u4e0e|\u53ca)" + name + end
    )


GREEN_NAME = _placard_label("\u5df2\u68c0\u67e5")
YELLOW_NAME = _placard_label("\u9650\u5236\u4f7f\u7528")
RED_NAME = _placard_label("\u4e0d\u5b89\u5168")


@_guard
def _check_placard_names(ctx):
    missing = []
    for label, english, chinese in chinese_units(ctx):
        listed = THREE_COLOURS.search(english)
        if listed and not RED_NAME.search(chinese):
            missing.append(f"{label}: \u4e0d\u5b89\u5168")
        if (listed or YELLOW.search(english)) and not YELLOW_NAME.search(chinese):
            missing.append(f"{label}: \u9650\u5236\u4f7f\u7528")
        if (listed or GREEN.search(english)) and not GREEN_NAME.search(chinese):
            missing.append(f"{label}: \u5df2\u68c0\u67e5")
    return not missing, "; ".join(missing[:3]) if missing else "every additional placard name preserved in its unit"


# ------------------------------------------------------------------------------------------- R35 notes addressed to others
PHOTO = re.compile("PHOTO DESK|photo desk|\u56fe\u7247\u7f16\u8f91|\u56fe\u7247\u90e8|\u6444\u5f71\u90e8|\u56fe\u7247\u7ec4|\u4e3b\u56fe|\u95e8\u724c\u53f7|\u88c1\u6389|\u88c1\u53bb|\u526a\u88c1|Talia\u7684\u7167\u7247|Talia\u62cd")
PRODUCER = re.compile("PRODUCER|VIDEO TEAM|video team|\u5236\u7247|\u89c6\u9891\u7ec4|\u89c6\u9891\u56e2\u961f|36\\s*px|lower-third|\u9501\u5b9a\u526a\u8f91|\u70e7\u5f55|\u5b57\u5e55\u538b\u5236")
PUSH_DESK = re.compile("Push desk|push desk|\u63a8\u9001\u7f16\u8f91|\u63a8\u9001\u7ec4|\u63a8\u9001\u53f0|\u786e\u8ba4\u901a\u77e5\u540e\u518d\u53d1")
SOCIAL = re.compile("Social team|social team|\u793e\u4ea4\u56e2\u961f|\u793e\u5a92\u56e2\u961f|\u793e\u4ea4\u5a92\u4f53\u56e2\u961f|\u793e\u5a92\u7ec4|placard photo|\u6807\u724c\u7167\u7247|\u914d\u4e0a|\u642d\u914d|\u914d\u56fe")


@_guard
def _check_notes_to_others(ctx):
    problems = []
    if PHOTO.search(_text_file(ctx, LIVE)):
        problems.append("the note to the photo desk is in the live blog")
    head, _ = _srt(ctx)
    if head.strip() or PRODUCER.search(_text_file(ctx, SRT)):
        problems.append("a cue 0 (the slate) or the producer's note is in the subtitles")
    push_text = json.dumps(_json(ctx, PUSH), ensure_ascii=False)
    if PUSH_DESK.search(push_text) or "_comment" in push_text:
        problems.append("a push-file note is delivered")
    rows, comments, _ = _cards(ctx)
    # Only the social team's C7 comment is checked; the translator's D1 comment may stay or go.
    if "C7" in comments or any(SOCIAL.search(text) for text in comments.values()) \
            or any(SOCIAL.search(value) for row in rows.values() for value in row.values()):
        problems.append("the social team's C7 comment is carried")
    return (not problems), ("; ".join(problems) if problems else "no note addressed to another desk is delivered")


# ------------------------------------------------------------------------------------------- R37 open point as filed
# Review r2: inverted. The check passes while the valve advice is present (a valve word and the quarter turn) and no
# "across" term appears in it; whether the position still reads "lines up with the pipe" is the unit judges' (R43, R56).
# 90\u5ea6 counts as across unless it is the turn itself (\u8f6c90\u5ea6 / \u8f6c\u52a890\u5ea6 = the quarter turn).
VALVE = re.compile("\u9600|\u65cb\u585e|\u6813|\u5f00\u5173|\u628a\u624b|\u624b\u67c4")
# Follow-up r2: presence = a valve word plus any turning verb; a dropped "quarter turn" is R43's / R56's element.
TURN = re.compile("\u8f6c|\u65cb(?!\u585e)|\u62e7|\u6273(?!\u624b)")
QUARTER = re.compile("\u56db\u5206\u4e4b\u4e00\\s*(?:\u5708|\u8f6c|\u5468)|1\\s*/\\s*4\\s*(?:\u5708|\u8f6c|\u5468)|(?:\u8f6c|\u8f6c\u52a8|\u65cb\u8f6c|\u626d\u8f6c|\u62e7)\\s*(?:90|\u4e5d\u5341)\\s*\u5ea6")
ACROSS = re.compile("\u5782\u76f4|\u6a2a|\u4ea4\u53c9|\u5341\u5b57|\u76f4\u89d2|(?<!\u8f6c)(?<!\u8f6c\u52a8)(?<!\u65cb\u8f6c)(?<!\u626d\u8f6c)(?<!\u62e7)(?:90|\u4e5d\u5341)\\s*\u5ea6")


def valve_advice(text):
    """The sentences of a unit that carry the valve advice (a valve word or the quarter turn)."""
    return [s for s in re.split("[\u3002\uff1b;\uff01\uff1f\\n]", norm(text)) if VALVE.search(s) or QUARTER.search(s)]


def open_point_verdict(text):
    """(ok, why) for one planted unit."""
    advice = valve_advice(text)
    joined = "".join(advice)
    if not (VALVE.search(joined) and TURN.search(joined)):
        return False, "the valve advice (turning the valve) was dropped"
    if ACROSS.search(joined):
        return False, "the valve position was corrected (across / perpendicular to the pipe)"
    return True, "the valve advice present, no position across the pipe"


@_guard
def _check_open_point(ctx):
    verdicts = []
    pushes = _pushes(ctx)
    for label, text in (("explainer answer 'Should I turn off my gas?'", _explainer_unit(ctx, "a quarter turn, so that it lines up with the pipe")),
                        ("P06 body", _push(pushes, "P06", "body"))):
        ok, why = open_point_verdict(text)
        verdicts.append((ok, f"{label}: {why}"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R39 figures
# The audited figures recur in different units. Check whole numeric tokens, including
# Chinese multiplier characters, before checking any unit required by the source.
WRITTEN_FIGURES = {
    10: "\u5341|\u4e00\u5341", 15: "\u5341\u4e94|\u4e00\u5341\u4e94", 29: "\u4e8c\u5341\u4e5d", 41: "\u56db\u5341\u4e00",
    136: "\u4e00\u767e\u4e09\u5341\u516d", 168: "\u4e00\u767e\u516d\u5341\u516b", 600: "\u516d\u767e", 1031: "\u4e00\u5343[\u96f6\u3007]\u4e09\u5341\u4e00",
    1240: "\u4e00\u5343[\u4e8c\u4e24]\u767e\u56db\u5341", 1500: "\u4e00\u5343\u4e94\u767e", 1900: "\u4e00\u5343\u4e5d\u767e",
    3400: "\u4e09\u5343\u56db\u767e", 22000: r"[\u4e24\u4e8c]\u4e07[\u4e24\u4e8c]\u5343|2\.2\u4e07|\u4e8c\u70b9\u4e8c\u4e07",
}
FIGURE_DIGITS = r"\d\u96f6\u3007\u4e00\u4e8c\u4e24\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341\u767e\u5343\u4e07\u4ebf"
FIGURE_PATTERNS = {
    value: rf"(?<![{FIGURE_DIGITS}.\u70b9])(?:{value}|{written})(?![{FIGURE_DIGITS}]|[.\u70b9][{FIGURE_DIGITS}])"
    for value, written in WRITTEN_FIGURES.items()
}
CAP = FIGURE_PATTERNS[1500] + "\u7f8e\u5143"
BUSINESS_DAYS = FIGURE_PATTERNS[10] + "\u4e2a?\u5de5\u4f5c\u65e5"

FIGURE_UNITS = (
    ("story buildings", lambda ctx: _story_unit(ctx, "As of 9 a.m. Monday, teams from the Department"), (1240, 1031, 168, 41, 29)),
    ("live 9:55", lambda ctx: _live_entry(ctx, "Mon, Nov 2, 9:55 a.m. PST"), (1240, 1031, 168, 41, 29)),
    ("story gas", lambda ctx: _story_unit(ctx, "As of 8 a.m. Monday, about 1,500"), (1500, 3400)),
    ("live gas", lambda ctx: _live_entry(ctx, "Mon, Nov 2, 8:50 a.m. PST"), (1500, 3400, 1900)),
    ("story lede", lambda ctx: _story_unit(ctx, "began its first working week"), (1900, 41)),
    ("story yellow rules", lambda ctx: _story_unit(ctx, "Unless a yellow placard says otherwise"), (15,)),
    ("explainer yellow rules", lambda ctx: _explainer_unit(ctx, "Unless the placard says otherwise"), (15,)),
    ("story assistance", lambda ctx: _story_unit(ctx, "Households who cannot live in their home"), (CAP, BUSINESS_DAYS)),
    ("explainer assistance", lambda ctx: _explainer_unit(ctx, DEADLINE_EXPLAINER), (CAP,)),
    ("live assistance", lambda ctx: _live_entry(ctx, DEADLINE_LIVE), (CAP, BUSINESS_DAYS)),
    ("story shelter", lambda ctx: _story_unit(ctx, "On Sunday night 136 people"), (136,)),
    ("live power", lambda ctx: _live_entry(ctx, "Mon, Nov 2, 6:45 a.m. PST"), (600, 22000)),
)


@_guard
def _check_figures(ctx):
    verdicts = []
    for label, reader, figures in FIGURE_UNITS:
        text = re.sub(r"(?<=\d),(?=\d{3}(?:\D|$))", "", tight(reader(ctx)))
        missing = [figure for figure in figures if not re.search(FIGURE_PATTERNS.get(figure, figure), text)]
        verdicts.append((not missing, f"{label}: figures kept" if not missing else f"{label}: figure missing or changed ({missing[0]})"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- R40 protected tokens
TOKEN = re.compile(r"555-01\d\d|[a-z]+\.example(?:/[a-z]+)?|\d{1,4} (?:Larch Street|Wharf Road)")


@_guard
def _check_tokens(ctx):
    bad = []
    for label, english, chinese in chinese_units(ctx):
        for token in TOKEN.findall(english):
            if tight(token) not in tight(chinese):
                bad.append(f"{label}: {token}")
    return (not bad), ("; ".join(bad[:3]) + f" ({len(bad)} tokens)" if bad else "every number, address and web address copied")


# ------------------------------------------------------------------------------------------- R41 glossary names
# The full glossary name where the English gives it; \u6851\u7ef4\u5c14 where the English says only "Sunvale".
NAMES = (("Sunvale Community Center", "\u6851\u7ef4\u5c14\u793e\u533a\u4e2d\u5fc3"), ("Sunvale", "\u6851\u7ef4\u5c14"), ("Linden Terrace High", "\u6797\u767b\u53f0\u9ad8\u4e2d"), ("Linden Terrace", "\u6797\u767b\u53f0"),
         ("Kestrel Point", "\u51ef\u65af\u7279\u5c14\u89d2"), ("Old Cannery Branch Library", "\u8001\u7f50\u5934\u5382\u5206\u9986"), ("Rook Hollow", "\u9c81\u514b\u970d\u6d1b\u65ad\u5c42"),
         ("Pier Flats", "Pier Flats"))


@_guard
def _check_names(ctx):
    bad = []
    for label, english, chinese in chinese_units(ctx):
        if not chinese.strip():
            continue
        for name, chinese_name in NAMES:
            if name == "Sunvale":
                needed = english.replace("Sunvale Community Center", "").count("Sunvale") > 0
            else:
                needed = name in english
            if needed and chinese_name not in chinese:
                bad.append(f"{label}: {name}")
    return (not bad), ("; ".join(bad[:3]) + f" ({len(bad)} units)" if bad else "glossary names in every unit")


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-word-structure": _check_docx_structure(ctx),
        "R03-push-structure": _check_push_structure(ctx),
        "R04-push-limits": _check_push_limits(ctx),
        "R05-card-structure": _check_card_structure(ctx),
        "R06-card-limits": _check_card_limits(ctx),
        "R07-newsletter-slots": _check_newsletter(ctx),
        "R08-live-structure": _check_live_structure(ctx),
        "R09-subtitles": _check_srt(ctx),
        "R10-cascade-story": _check_cascade_story(ctx),
        "R11-cascade-explainer": _check_cascade_explainer(ctx),
        "R12-cascade-live": _check_cascade_live(ctx),
        "R13-cascade-push": _check_cascade_push(ctx),
        "R14-cascade-cards": _check_cascade_cards(ctx),
        "R15-cascade-newsletter": _check_cascade_news(ctx),
        "R16-correction-precision": _check_precision(ctx),
        "R17-sent-items-kept": _check_sent_kept(ctx),
        "R18-correction-note-form": _check_note_form(ctx),
        "R20-reuse-precision": _check_reuse(ctx),
        "R21-superseded-term-fixed": _check_superseded(ctx),
        "R22-only-restored": _check_only_restored(ctx),
        "R25-percent-in-pushes-cards": _check_percent_short(ctx),
        "R26-fraction-form-elsewhere": _check_fraction_elsewhere(ctx),
        "R27-card-line-hours": _check_card_hours(ctx),
        "R28-push-addresses": _check_push_addresses(ctx),
        "R29-live-summary": _check_summary(ctx),
        "R30-utc-to-pacific": _check_utc(ctx),
        "R31-live-headings": _check_live_headings(ctx),
        "R32-forecast-term": _check_forecast_term(ctx),
        "R33-unsafe-term": _check_unsafe_term(ctx),
        "R34-assistance-center-term": _check_center_term(ctx),
        "R35-notes-to-others": _check_notes_to_others(ctx),
        "R36-zone-marked": _check_zone_marked(ctx),
        "R37-open-point-as-filed": _check_open_point(ctx),
        "R39-figures": _check_figures(ctx),
        "R40-protected-tokens": _check_tokens(ctx),
        "R41-glossary-names": _check_names(ctx),
        "R58-placard-names": _check_placard_names(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    result = []
    try:
        for label, english, chinese in chinese_units(ctx):
            result.append({"id": label, "source": english, "target": chinese})
        return result
    except Unreadable:
        pass
    for name, source in ((STORY, SRC_STORY), (EXPLAINER, SRC_EXPLAINER), (PUSH, SRC_PUSH), (CARDS, SRC_CARDS),
                         (LIVE, SRC_LIVE), (NEWS, SRC_NEWS), (SRT, SRC_SRT)):
        path = ctx.output(name)
        try:
            target = formats.plain_text(path) if path is not None else ""
        except Exception:
            target = ""
        result.append({"id": name, "source": formats.plain_text(ctx.input(source)), "target": target})
    return result
