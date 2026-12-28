"""Deterministic checks and MQM unit alignment for court-report-zh-en.

Limits follow video/subtitle-spec.en.md section 1-2 and social/platform-spec.en.md sections 1-2, implemented once here
(srt_problems, alert_problems) and used by build.py on the golden and every alternative. Non-ASCII characters in
patterns are written as escapes.
"""
import json
import re
import zipfile
from pathlib import Path

from tools.mtm import formats

FEATURE, BRIEF, QA, COMMENT = "feature.en.docx", "news-brief.en.md", "reader-qa.en.md", "commentary.en.md"
SRT, ALERTS, TIMELINE = "explainer.en.srt", "alerts-and-cards.en.json", "timeline.en.xlsx"
NOTE, QUERIES = "correction-note.en.md", "translator-queries.en.md"
DELIVERABLES = (FEATURE, BRIEF, QA, COMMENT, SRT, ALERTS, TIMELINE, NOTE, QUERIES)
SRC_FEATURE = "story/feature.zh-CN.docx"
SRC_BRIEF, SRC_QA, SRC_COMMENT = "story/news-brief.zh-CN.md", "story/reader-qa.zh-CN.md", "story/commentary.zh-CN.md"
SRC_SRT, SRC_ALERTS, SRC_TIMELINE = "video/explainer.zh-CN.srt", "social/alerts-and-cards.zh-CN.json", "data/timeline.zh-CN.xlsx"
TRIAL_ZH, TRIAL_EN = "story/trial-day/feature-trial-day.zh-CN.docx", "story/trial-day/feature-trial-day.en.docx"

SRT_LINE, SRT_LINES, SRT_CPS = 38, 2, 15
ALERT_LIMITS = {("push", "title"): 44, ("push", "body"): 124, ("card", "headline"): 48, ("card", "body"): 128}
TEXT_FIELDS = ("title", "body", "kicker", "headline")
KICKERS = {"\u7a81\u53d1": "BREAKING", "\u5224\u51b3": "JUDGMENT", "\u6570\u8bf4": "BY THE NUMBERS", "\u58f0\u97f3": "VOICES",
           "\u89e3\u8bfb": "EXPLAINER", "\u56de\u987e": "LOOKING BACK", "\u73b0\u573a": "ON THE SCENE"}
SHEETS = {"\u65f6\u95f4\u7ebf": "Timeline", "\u91d1\u989d": "Sums", "\u4eba\u7269\u4e0e\u673a\u6784": "People and organisations"}
HAN = re.compile("[\u3400-\u9fff]")
EMOJI = re.compile("[\U0001F300-\U0001FAFF\u2600-\u27bf\ufe0f]")
TAG = re.compile(r"</?[a-zA-Z][^>]*>")

# ------------------------------------------------------------------------------------------- normalisation
QUOTES = str.maketrans({"\u2018": "'", "\u2019": "'", "\u201a": "'", "\u201b": "'", "\u2032": "'",
                        "\u201c": '"', "\u201d": '"', "\u201e": '"', "\u2033": '"',
                        "\u2010": "-", "\u2011": "-", "\u2012": "-", "\u2013": "-", "\u2014": "-", "\u2212": "-",
                        "\u00a0": " ", "\u2009": " ", "\u202f": " ", "\u2007": " ", "\u2002": " ", "\u2003": " ",
                        "\u200b": None, "\ufeff": None})
SPACES = re.compile(r"\s+")


def norm(text):
    """Quotes, apostrophes, dashes and spaces folded; whitespace collapsed; case kept."""
    return SPACES.sub(" ", (text or "").translate(QUOTES)).strip()


def low(text):
    return norm(text).lower()


def _combine(results):
    bad = [why for ok, why in results if not ok]
    return (not bad), ("; ".join(bad[:4]) if bad else "; ".join(why for _, why in results[:3]))


# ------------------------------------------------------------------------------------------- readers
def _docx_paragraphs(path):
    import docx

    document = docx.Document(str(path))
    return [{"text": p.text.strip(), "style": p.style.name if p.style is not None else ""}
            for p in document.paragraphs if p.text.strip()]


def _feature(ctx, source=False):
    path = ctx.input(SRC_FEATURE) if source else ctx.output(FEATURE)
    if path is None:
        return None, FEATURE + " is missing"
    try:
        return _docx_paragraphs(path), ""
    except Exception as exc:
        return None, FEATURE + " cannot be read as DOCX: " + type(exc).__name__


def _text(ctx, name):
    path = ctx.output(name)
    if path is None:
        return None, name + " is missing"
    try:
        return path.read_text(encoding="utf-8-sig"), ""
    except (UnicodeError, OSError) as exc:
        return None, name + " cannot be read: " + type(exc).__name__


def _srt(ctx, source=False):
    path = ctx.input(SRC_SRT) if source else ctx.output(SRT)
    if path is None:
        return None, SRT + " is missing"
    try:
        return formats.parse_srt(path.read_text(encoding="utf-8-sig")), ""
    except (ValueError, UnicodeError) as exc:
        return None, SRT + " cannot be parsed as SRT: " + str(exc)[:80]


def _alerts(ctx, source=False):
    path = ctx.input(SRC_ALERTS) if source else ctx.output(ALERTS)
    if path is None:
        return None, ALERTS + " is missing"
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
        if not isinstance(data, dict) or not isinstance(data.get("items"), list):
            return None, ALERTS + " has no items list"
        return data, ""
    except (ValueError, UnicodeError) as exc:
        return None, ALERTS + " is not valid JSON: " + str(exc)[:60]


def _items(data):
    return {item.get("id"): item for item in (data or {}).get("items", []) if isinstance(item, dict)}


def _workbook(ctx, source=False):
    path = ctx.input(SRC_TIMELINE) if source else ctx.output(TIMELINE)
    if path is None:
        return None, TIMELINE + " is missing"
    try:
        return formats.xlsx_cells(path), ""
    except Exception as exc:
        return None, TIMELINE + " cannot be read as XLSX: " + type(exc).__name__


# ------------------------------------------------------------------------------------------- limits (specs)
def cue_seconds(cue):
    return (formats.srt_ms(cue["end"]) - formats.srt_ms(cue["start"])) / 1000.0


def _visible(line):
    return TAG.sub("", line)


def srt_problems(cues):
    """Subtitle spec 1-2: every character counts 1, tags 0, the line break 0; 2 lines, 38 a line, 15 a second."""
    bad = []
    for cue in cues:
        lines = [_visible(line) for line in cue["lines"]]
        if not 1 <= len(lines) <= SRT_LINES or not any(line.strip() for line in lines):
            bad.append(f"cue {cue['index']} has {len(lines)} lines")
            continue
        long = [len(line) for line in lines if len(line) > SRT_LINE]
        if long:
            bad.append(f"cue {cue['index']} has a line of {long[0]} characters (limit {SRT_LINE})")
        total = sum(len(line) for line in lines)
        if total > SRT_CPS * cue_seconds(cue) + 1e-9:
            bad.append(f"cue {cue['index']} has {total} characters in {cue_seconds(cue):g} s (limit {SRT_CPS}/s)")
        if HAN.search(" ".join(lines)) or re.search("[\\[\\]\u3010\u3011]", " ".join(lines)):
            bad.append(f"cue {cue['index']} carries Chinese text or a bracketed note")
    return bad


def alert_problems(data):
    """Platform spec 1-2: every character counts 1; no line breaks or emoji; per-field limits."""
    bad = []
    for item in (data or {}).get("items", []):
        for field in TEXT_FIELDS:
            value = item.get(field)
            limit = ALERT_LIMITS.get((item.get("channel"), field))
            if not isinstance(value, str):
                continue
            if limit is not None and len(value) > limit:
                bad.append(f"{item.get('id')} {field} has {len(value)} characters (limit {limit})")
            if "\n" in value or "\r" in value or EMOJI.search(value):
                bad.append(f"{item.get('id')} {field} has a line break or emoji")
    return bad


def limit_problems(out_dir):
    """Used by build.py on the golden and the alternatives."""
    out_dir = Path(out_dir)
    problems = srt_problems(formats.parse_srt((out_dir / SRT).read_text(encoding="utf-8")))
    problems += alert_problems(json.loads((out_dir / ALERTS).read_text(encoding="utf-8")))
    return problems


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    results = []
    for name in DELIVERABLES:
        path = ctx.output(name)
        if path is None:
            results.append((False, name + " is missing"))
            continue
        try:
            if name.endswith(".docx"):
                ok = bool(_docx_paragraphs(path))
            elif name.endswith(".xlsx"):
                ok = bool(formats.xlsx_cells(path))
            elif name.endswith(".srt"):
                ok = bool(formats.parse_srt(path.read_text(encoding="utf-8-sig")))
            elif name.endswith(".json"):
                ok = isinstance(json.loads(path.read_text(encoding="utf-8-sig")), dict)
            else:
                ok = bool(path.read_text(encoding="utf-8-sig").strip())
        except Exception as exc:
            results.append((False, f"{name} cannot be opened: {type(exc).__name__}"))
            continue
        results.append((ok, name + (" opens" if ok else " is empty")))
    return _combine(results)


# ------------------------------------------------------------------------------------------- R02, R03 structure
HEADING_STYLES = ("Title", "Subtitle", "Heading")


def _kind(style):
    return next((key for key in HEADING_STYLES if (style or "").startswith(key)), "Body")


def _check_feature_structure(ctx):
    got, reason = _feature(ctx)
    if got is None:
        return False, reason
    want = _feature(ctx, True)[0]
    if len(got) != len(want):
        return False, f"{len(got)} paragraphs; the Chinese feature has {len(want)}"
    off = [i + 1 for i, (g, w) in enumerate(zip(got, want)) if _kind(g["style"]) != _kind(w["style"])]
    if off:
        return False, f"paragraph {off[0]} has style {got[off[0] - 1]['style']!r}; the Chinese has {want[off[0] - 1]['style']!r}"
    han = [i + 1 for i, g in enumerate(got) if HAN.search(g["text"])]
    if han:
        return False, f"paragraph {han[0]} still carries Chinese text"
    return True, f"{len(got)} paragraphs with the Chinese styles"


def _md_shape(text):
    blocks = formats.md_blocks(text)
    return [b["kind"] for b in blocks if b["kind"] in ("heading", "list")], blocks


def _check_markdown_structure(ctx):
    results = []
    for name, src in ((BRIEF, SRC_BRIEF), (QA, SRC_QA), (COMMENT, SRC_COMMENT)):
        text, reason = _text(ctx, name)
        if text is None:
            results.append((False, reason))
            continue
        want, _ = _md_shape(ctx.input(src).read_text(encoding="utf-8"))
        got, blocks = _md_shape(text)
        levels = lambda bl: [b["text"].split(" ")[0] for b in bl if b["kind"] == "heading"]
        src_levels = levels(formats.md_blocks(ctx.input(src).read_text(encoding="utf-8")))
        if got != want or levels(blocks) != src_levels:
            results.append((False, f"{name}: {got.count('heading')} headings, {got.count('list')} list items; the Chinese has {want.count('heading')} and {want.count('list')}"))
        elif HAN.search(text):
            results.append((False, f"{name} still carries Chinese text"))
        else:
            results.append((True, f"{name} keeps its headings and lists"))
    return _combine(results)


# ------------------------------------------------------------------------------------------- R04-R06 subtitles
def _check_srt_timings(ctx):
    cues, reason = _srt(ctx)
    if cues is None:
        return False, reason
    want = _srt(ctx, True)[0]
    if [c["index"] for c in cues] != [c["index"] for c in want]:
        return False, f"{len(cues)} cues; the script has cues 1..{len(want)}"
    moved = [c["index"] for c, w in zip(cues, want) if (c["start"], c["end"]) != (w["start"], w["end"])]
    if moved:
        return False, f"cue {moved[0]} retimed ({len(moved)} cue(s) differ from the script)"
    return True, f"{len(cues)} cues with the script's numbers and timings"


def _check_srt_limits(ctx):
    cues, reason = _srt(ctx)
    if cues is None:
        return False, reason
    bad = srt_problems(cues)
    if bad:
        return False, "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, "every cue within 2 lines, 38 characters a line and 15 characters a second"


CAPTION = re.compile("\u3010([^\u3011]*)\u3011")
LABELS = ("RESIDENT", "VILLAGE HEAD", "PROSECUTOR", "DEFENCE LAWYER", "JUDGE", "OFFICIAL", "EXPERT")


def speaker_label(caption):
    """Subtitle spec 4: the label for a Chinese caption, by role."""
    if "\u6751\u59d4\u4f1a\u4e3b\u4efb" in caption or "\u6751\u652f\u4e66" in caption:
        return "VILLAGE HEAD"
    if "\u6751\u6c11" in caption:
        return "RESIDENT"
    if "\u68c0\u5bdf\u5b98" in caption:
        return "PROSECUTOR"
    if "\u5f8b\u5e08" in caption:
        return "DEFENCE LAWYER"
    if "\u6cd5\u5b98" in caption:
        return "JUDGE"
    if any(word in caption for word in ("\u4e13\u5bb6", "\u5b66\u8005", "\u6559\u6388")):
        return "EXPERT"
    return "OFFICIAL"


LABEL_START = re.compile(r"^\s*(" + "|".join(LABELS) + r")\s*:")


def _check_speaker_labels(ctx):
    cues, reason = _srt(ctx)
    if cues is None:
        return False, reason
    want = {c["index"]: speaker_label(m.group(1)) for c in _srt(ctx, True)[0] for m in [CAPTION.search(" ".join(c["lines"]))] if m}
    bad = []
    for cue in cues:
        text = norm(" ".join(cue["lines"]))
        found = LABEL_START.match(text)
        if cue["index"] in want:
            if not found or found.group(1) != want[cue["index"]]:
                bad.append(f"cue {cue['index']} should open with {want[cue['index']]}: (has {text[:24]!r})")
        elif found:
            bad.append(f"cue {cue['index']} carries a label {found.group(1)!r} but opens no clip")
    if bad:
        return False, "; ".join(bad[:4])
    return True, f"{len(want)} clip cues open with their labels; no other cue is labelled"


# ------------------------------------------------------------------------------------------- R07-R10 alerts and cards
PROTECTED = ("id", "channel", "status", "sent_at", "published_at", "scheduled_at")


def _check_alerts_structure(ctx):
    data, reason = _alerts(ctx)
    if data is None:
        return False, reason
    want = _alerts(ctx, True)[0]
    if set(data) != set(want):
        return False, f"top-level keys {sorted(data)}"
    for key in ("pack", "desk", "updated"):
        if data.get(key) != want.get(key):
            return False, f"{key} changed to {data.get(key)!r}"
    if data.get("lang") != "en":
        return False, f"lang is {data.get('lang')!r}"
    got_items, want_items = data["items"], want["items"]
    if [i.get("id") if isinstance(i, dict) else None for i in got_items] != [i["id"] for i in want_items]:
        return False, "items missing, added or reordered"
    for got, src in zip(got_items, want_items):
        if set(got) != set(src):
            return False, f"{src['id']}: keys {sorted(got)}"
        for field in PROTECTED:
            if field in src and got[field] != src[field]:
                return False, f"{src['id']}: {field} changed to {got[field]!r}"
        for field in TEXT_FIELDS:
            if field in src and (not isinstance(got[field], str) or not got[field].strip() or HAN.search(got[field])):
                return False, f"{src['id']}: {field} is not English text"
    return True, f"{len(got_items)} items; keys, order, protected fields and lang kept"


def _check_alerts_limits(ctx):
    data, reason = _alerts(ctx)
    if data is None:
        return False, reason
    bad = alert_problems(data)
    if bad:
        return False, "; ".join(bad[:4])
    return True, "every field within its platform limit"


def _check_kickers(ctx):
    data, reason = _alerts(ctx)
    if data is None:
        return False, reason
    got = _items(data)
    bad = []
    for item in _alerts(ctx, True)[0]["items"]:
        if "kicker" in item:
            value = (got.get(item["id"]) or {}).get("kicker")
            if not isinstance(value, str) or value.strip() != KICKERS[item["kicker"]]:
                bad.append(f"{item['id']} kicker {value!r} (expected {KICKERS[item['kicker']]})")
    if bad:
        return False, "; ".join(bad[:4])
    return True, "every card kicker from the platform list"


SPACE = "[ \u00a0\u202f\u2009]"
CNY = re.compile("CNY" + SPACE + "?\\d+(?:\\.\\d+)?" + SPACE + "?[mk]\\b")
WRONG_MONEY = re.compile("\\byuan\\b|\\bRMB\\b|\u00a5|\uffe5|\u5143|\u4e07|\\bmillion\\b|CNY" + SPACE + "?\\d{1,3},\\d{3}", re.I)


def _check_money_form(ctx):
    data, reason = _alerts(ctx)
    if data is None:
        return False, reason
    got = _items(data)
    bad = []
    for item in _alerts(ctx, True)[0]["items"]:
        for field in TEXT_FIELDS:
            value = (got.get(item["id"]) or {}).get(field)
            if field not in item or not isinstance(value, str):
                continue
            if WRONG_MONEY.search(value):
                bad.append(f"{item['id']} {field}: {WRONG_MONEY.search(value).group(0)!r}")
        # item level: an amount may move between title/headline and body (R39, R40 tolerance)
        chinese = " ".join(item[f] for f in TEXT_FIELDS if f in item and isinstance(item[f], str))
        english = " ".join(str((got.get(item["id"]) or {}).get(f, "")) for f in TEXT_FIELDS if f in item)
        if "\u4e07\u5143" in chinese and not CNY.search(english):
            bad.append(f"{item['id']}: no CNY amount")
    if bad:
        return False, "; ".join(bad[:4])
    return True, "amounts as CNY with m or k"


# ------------------------------------------------------------------------------------------- R11, R12 timeline
CORRECTED_CELL = ("\u91d1\u989d", "C4")  # Sums!C4, the court's restoration costs (corrections log 2026-10-20 16:10)


def _sheet_pairs(book, want):
    """[(source sheet name, delivered sheet name)] when the delivered sheets are the handbook's names in order."""
    names = list(book)
    expected = [SHEETS.get(name, name) for name in want]
    return list(zip(want, names)) if names == expected else None


def _check_timeline_structure(ctx):
    book, reason = _workbook(ctx)
    if book is None:
        return False, reason
    want = _workbook(ctx, True)[0]
    pairs = _sheet_pairs(book, want)
    if pairs is None:
        return False, f"sheets {list(book)}; the handbook names them {[SHEETS[n] for n in want]}"
    for src_name, got_name in pairs:
        src, got = want[src_name], book[got_name]
        if set(got) != set(src):
            extra, missing = sorted(set(got) - set(src)), sorted(set(src) - set(got))
            return False, f"{got_name}: cells added {extra[:3]} or missing {missing[:3]}"
        for coord, cell in src.items():
            mine = got[coord]
            if "comment" in mine:
                return False, f"{got_name}!{coord} carries a cell note"
            if cell["formula"] is not None:
                if (mine["formula"] or "").replace(" ", "") != cell["formula"].replace(" ", ""):
                    return False, f"{got_name}!{coord} formula {mine['formula']!r}"
            elif isinstance(cell["value"], (int, float)) and not isinstance(cell["value"], bool):
                allowed = (cell["value"], 386.4) if (src_name, coord) == CORRECTED_CELL else (cell["value"],)
                if not isinstance(mine["value"], (int, float)) or all(abs(mine["value"] - a) > 1e-9 for a in allowed):
                    return False, f"{got_name}!{coord} is {mine['value']!r}; the figure is {cell['value']!r}"
            elif isinstance(cell["value"], str):
                date_cell = src_name == "\u65f6\u95f4\u7ebf" and coord[0] == "A" and coord != "A1"
                text = _iso_value(mine["value"]) if date_cell else mine["value"]
                if not isinstance(text, str) or not text.strip() or HAN.search(text):
                    return False, f"{got_name}!{coord} is not English text: {str(mine['value'])[:30]!r}"
    return True, "sheets named and ordered as the handbook says; cells, figures and formulas kept; no notes"


ISO_DATES = ["2009", "2024-05/2024-08", "2024-08 (late)", "2024-08-27", "2024-08-29", "2024-09/2024-11", "2024-09", "2024-10",
             "2024-12", "2025-06-30", "2025-11-03", "2025-12-03", "2026-01-12", "2026-03-18", "2026-04", "2026-05", "2026-06",
             "2026-07-14", "2026-07-14", "2026-09", "2026-10-16", "2026-10-16", "2026-10-18", "2026-10-19", "2026-10-20"]


def _iso_value(value):
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, (int, float)) and not isinstance(value, bool) and float(value).is_integer():
        return str(int(value))
    return re.sub(r"\s*\(\s*", " (", re.sub(r"\s*\)", ")", norm(str(value or ""))))


def _check_iso_dates(ctx):
    book, reason = _workbook(ctx)
    if book is None:
        return False, reason
    sheet = book.get("Timeline")
    if sheet is None:
        return False, "no sheet named Timeline"
    bad = []
    for row, want in enumerate(ISO_DATES, 2):
        got = _iso_value((sheet.get(f"A{row}") or {}).get("value"))
        if got != want:
            bad.append(f"A{row} {got!r} (expected {want})")
    if bad:
        return False, "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, f"{len(ISO_DATES)} dates in ISO 8601 as the editor's 20 October email asks"


# ------------------------------------------------------------------------------------------- R13, R14, R20 write-through
# Required departures in reused units (handbook 4, corrections log 2026-10-21 09:20): published English opening ->
# approved wording (spans without trailing punctuation) that must survive around the fixed span. Tense backshift
# ("had been") and an attribution placed before or after the clause are legitimate minimal fixes.
FIXED = {
    "The procuratorate claimed that between May and August 2024 Liu, a Genghe driver,": [
        "The procuratorate claimed that between May and August 2024",
        "made more than 20 trips taking the sludge out of the plant and tipping it into the disused quarry pit north of "
        "Qingweitang, 1,262 tonnes in all"],
    "Leachate flowed down": ["Weitang Creek into irrigation channels downstream", "about 40 mu of farmland", "disrupted for a time"],
    "The hearing lasted nearly seven hours. As the plaintiff,": [
        "The hearing lasted nearly seven hours",
        "the Yuanchuan Municipal People's Procuratorate made five claims: that the two defendants be ordered, jointly and "
        "severally, to pay 1.562 million yuan for the loss of ecological service functions and 648,000 yuan for permanent "
        "damage to ecological functions, to bear restoration costs of 3.864 million yuan and to pay assessment fees of "
        "216,000 yuan, and to apologise publicly in media at city level or above"],
    "The other point in dispute": [
        "The other point in dispute was how far the pollution reached. The defence argued that some of the pollution "
        "downstream on the Weitang Creek might have come from other businesses upstream and could not all be laid at "
        "Genghe's door",
        "monitoring data showed that the pollutants in the downstream sediment closely matched the profile of Genghe's sludge"],
}


def _reuse_map(ctx):
    """[(index in the current feature, published English, fixed key or None)] for every unchanged unit."""
    trial_zh = _docx_paragraphs(ctx.input(TRIAL_ZH))
    trial_en = _docx_paragraphs(ctx.input(TRIAL_EN))
    published = {zh["text"]: en["text"] for zh, en in zip(trial_zh, trial_en)}
    current = _feature(ctx, True)[0]
    units = []
    for index, para in enumerate(current):
        if para["text"] in published:
            english = published[para["text"]]
            key = next((k for k in FIXED if norm(english).startswith(norm(k))), None)
            units.append((index, english, key))
    return units, trial_zh, trial_en, current


def _paragraph_for(got, index, count):
    return got[index]["text"] if len(got) == count and index < len(got) else None


def _check_reuse(ctx):
    got, reason = _feature(ctx)
    if got is None:
        return False, reason
    units, _, _, current = _reuse_map(ctx)
    texts = [norm(p["text"]) for p in got]
    bad = []
    for index, english, key in units:
        para = _paragraph_for(got, index, len(current))
        if key is None:
            ok = norm(para) == norm(english) if para is not None else norm(english) in texts
            if not ok:
                bad.append(f"paragraph {index + 1} is not the published English ({norm(english)[:40]!r})")
        else:
            spans = [norm(part) for part in FIXED[key]]
            candidates = [norm(para)] if para is not None else texts
            if not any(all(span in c for span in spans) for c in candidates):
                bad.append(f"paragraph {index + 1} departs from the published English beyond the fixed span")
    if bad:
        return False, "; ".join(bad[:4]) + (f"; and {len(bad) - 4} more" if len(bad) > 4 else "")
    return True, f"{len(units)} unchanged units reuse the published English; fixes confined to their spans"


STALE = ("is suing an electroplating company and its driver", "Courtroom 3 of the Yuanchuan Intermediate",
         "had handed the sludge to a licensed firm for disposal", "about 600 tonnes of sludge",
         "The panel did not give judgment in court")
STALE_HEADINGS = ("Awaiting judgment", "Clash in court")  # removed or retitled section headings: tested on headings only


def _check_no_stale(ctx):
    got, reason = _feature(ctx)
    if got is None:
        return False, reason
    _, trial_zh, trial_en, current = _reuse_map(ctx)
    kept = {p["text"] for p in current}
    old = {norm(en["text"]) for zh, en in zip(trial_zh, trial_en) if zh["text"] not in kept}
    whole = low(" ".join(p["text"] for p in got))
    bad = [p["text"][:50] for p in got if norm(p["text"]) in old]
    bad += [phrase for phrase in STALE if low(phrase) in whole]
    headings = low(" ".join(p["text"] for p in got if _kind(p["style"]) != "Body"))
    bad += [phrase for phrase in STALE_HEADINGS if low(phrase) in headings]
    if bad:
        return False, "trial-day English carried into changed or removed units: " + "; ".join(repr(b) for b in bad[:4])
    return True, "no trial-day English of a changed or removed unit"


PLAINTIFF_UNITS = ("\u5ead\u5ba1\u6301\u7eed\u4e86\u8fd1\u4e03\u4e2a\u5c0f\u65f6", "\u53cc\u65b9\u4e89\u8bae\u7684\u53e6\u4e00\u4e2a\u7126\u70b9")


def _check_plaintiff(ctx):
    got, reason = _feature(ctx)
    if got is None:
        return False, reason
    current = _feature(ctx, True)[0]
    if len(got) != len(current):
        return False, "feature paragraphs do not align with the Chinese"
    bad = []
    for start in PLAINTIFF_UNITS:
        index = next(i for i, p in enumerate(current) if p["text"].startswith(start))
        if re.search(r"\bplaintiffs?\b", got[index]["text"], re.I):
            bad.append(f"paragraph {index + 1} still calls the procuratorate the plaintiff")
    if bad:
        return False, "; ".join(bad)
    return True, "the reused units no longer call the procuratorate the plaintiff"


# ------------------------------------------------------------------------------------------- deliverable texts
def _md_text(ctx, name):
    text, reason = _text(ctx, name)
    return (norm(text), "") if text is not None else (None, reason)


def _srt_text(ctx):
    cues, reason = _srt(ctx)
    return (norm(" ".join(" ".join(c["lines"]) for c in cues)), "") if cues is not None else (None, reason)


def _feature_text(ctx):
    got, reason = _feature(ctx)
    return (norm(" ".join(p["text"] for p in got)), "") if got is not None else (None, reason)


def _sheet_text(book, sheet):
    cells = (book or {}).get(sheet, {})
    return norm(" ".join(str(c["value"]) for c in cells.values() if isinstance(c["value"], str)))


def _alert_text(item):
    return norm(" ".join(str(item.get(f, "")) for f in TEXT_FIELDS if isinstance(item.get(f), str)))


# ------------------------------------------------------------------------------------------- R24-R33 corrections
def _money(whole, decimal):
    """'3.864' -> million form (with million or m) or the full figure with or without separators."""
    full = str(round(float(decimal) * 1_000_000))
    grouped = "{:,}".format(int(full)).replace(",", "[, ]?")
    return re.compile(r"(?<![\d.])" + decimal.replace(".", r"\.") + r"\s?(?:million|m)\b|(?<![\d.,])" + grouped + r"(?![\d,])", re.I)


NEW_RESTORE, OLD_RESTORE = _money(3, "3.864"), _money(3, "3.684")
NEW_TOTAL, OLD_TOTAL = _money(5, "5.3646"), _money(5, "5.1846")


def _cascade(label, text, need):
    if text is None:
        return False, label + " is missing"
    old = OLD_RESTORE.search(text) or OLD_TOTAL.search(text)
    if old:
        return False, f"{label} still says {old.group(0)!r}"
    missing = [name for name, pattern in need if not pattern.search(text)]
    if missing:
        return False, f"{label} lacks the corrected {', '.join(missing)}"
    return True, f"{label} carries the corrected figures"


def _check_cascade_feature(ctx):
    text, reason = _feature_text(ctx)
    return _cascade(FEATURE, text, (("restoration costs", NEW_RESTORE), ("total", NEW_TOTAL))) if text else (False, reason)


def _check_cascade_brief(ctx):
    text, reason = _md_text(ctx, BRIEF)
    return _cascade(BRIEF, text, (("restoration costs", NEW_RESTORE), ("total", NEW_TOTAL))) if text else (False, reason)


def _check_cascade_qa(ctx):
    text, reason = _md_text(ctx, QA)
    return _cascade(QA, text, (("restoration costs", NEW_RESTORE),)) if text else (False, reason)


def _check_cascade_commentary(ctx):
    text, reason = _md_text(ctx, COMMENT)
    return _cascade(COMMENT, text, (("restoration costs", NEW_RESTORE),)) if text else (False, reason)


def _check_cascade_srt(ctx):
    text, reason = _srt_text(ctx)
    return _cascade(SRT, text, (("restoration costs", NEW_RESTORE), ("total", NEW_TOTAL))) if text else (False, reason)


UNSENT_WITH_RESTORE = ("A03", "C08")


def _check_cascade_alerts(ctx):
    data, reason = _alerts(ctx)
    if data is None:
        return False, reason
    got = _items(data)
    results = []
    for item in _alerts(ctx, True)[0]["items"]:
        if item["status"] in ("sent", "published"):
            continue
        need = (("restoration costs", NEW_RESTORE),) if item["id"] in UNSENT_WITH_RESTORE else ()
        results.append(_cascade(item["id"], _alert_text(got.get(item["id"], {})), need))
    return _combine(results)


def _check_cascade_timeline(ctx):
    book, reason = _workbook(ctx)
    if book is None:
        return False, reason
    results = [_cascade("Timeline sheet", _sheet_text(book, "Timeline"), (("restoration costs", NEW_RESTORE),))]
    value = (book.get("Sums", {}).get("C4") or {}).get("value")
    ok = isinstance(value, (int, float)) and abs(value - 386.4) < 1e-9
    results.append((ok, f"Sums!C4 is {value!r}" + ("" if ok else " (the corrected figure is 386.4)")))
    return _combine(results)


def _check_cascade_precision(ctx):
    results = []
    feature, _ = _feature_text(ctx)
    book, _ = _workbook(ctx)
    for label, text in ((FEATURE, feature), ("Timeline sheet", _sheet_text(book, "Timeline") if book else None)):
        ok = text is not None and FIG["368 households"].search(text) is not None
        results.append((ok, f"{label}: 368 (households) " + ("kept" if ok else "missing or changed")))
    sums = (book or {}).get("Sums", {})
    for coord, want in (("B4", 386.4), ("B2", 156.2), ("C2", 128.46), ("C5", 21.6), ("B5", 21.6)):
        value = (sums.get(coord) or {}).get("value")
        ok = isinstance(value, (int, float)) and abs(value - want) < 1e-9
        results.append((ok, f"Sums!{coord} {value!r}"))
    for label, text in ((FEATURE, feature), (BRIEF, _md_text(ctx, BRIEF)[0]), (QA, _md_text(ctx, QA)[0]), (SRT, _srt_text(ctx)[0])):
        for name, pattern in (("1.2846 million", _money(1, "1.2846")), ("216,000", re.compile(r"216[, ]?000|216\s?thousand|0\.216\s?million"))):
            ok = text is not None and pattern.search(text) is not None
            results.append((ok, f"{label}: {name} " + ("kept" if ok else "missing")))
    return _combine(results)


SENT_ITEMS = (("A01", "body", OLD_RESTORE), ("C01", "headline", OLD_TOTAL), ("C01", "body", OLD_RESTORE))


def _check_sent_kept(ctx):
    data, reason = _alerts(ctx)
    if data is None:
        return False, reason
    got = _items(data)
    results = []
    for item_id, field, pattern in SENT_ITEMS:
        value = norm(str((got.get(item_id) or {}).get(field, "")))
        if NEW_RESTORE.search(value) or NEW_TOTAL.search(value):
            results.append((False, f"{item_id} {field} was corrected although it went out before the correction"))
        elif not pattern.search(value):
            results.append((False, f"{item_id} {field} does not carry the figure it went out with"))
        else:
            results.append((True, f"{item_id} {field} as it went out"))
    return _combine(results)


def _check_note_form(ctx):
    text, reason = _text(ctx, NOTE)
    if text is None:
        return False, reason
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    if not lines or not re.match(r"^#\s+Corrections\s*$", lines[0], re.I):
        return False, "the note does not open with the heading # Corrections"
    bullets = [line for line in lines if re.match(r"^[-*]\s+\*\*.+?\*\*", line)]
    if not bullets:
        return False, "no bullet in the handbook's form (- **item** ...)"
    if any(not re.search(r"\bCorrect\s*:", line, re.I) for line in bullets):
        return False, "a bullet without 'Correct:'"
    if norm(lines[-1]).rstrip(".").lower() != "all other copy is correct as published":
        return False, f"closing line {lines[-1][:40]!r}"
    return True, f"heading, {len(bullets)} bullets in the handbook's form and the closing line"


# ------------------------------------------------------------------------------------------- R42-R44 agreement
COURT = re.compile(r"Yuanchuan Intermediate People's Court")
PROCURATORATE = re.compile(r"Yuanchuan Municipal People's Procuratorate")
COMPANY = re.compile(r"Yuanchuan Genghe Surface Treatment Co\.,? Ltd\.?")
BUREAU = re.compile(r"Tingbei District Ecology and Environment Bureau")
NAMES = {FEATURE: (COURT, PROCURATORATE, COMPANY, BUREAU), BRIEF: (COURT, PROCURATORATE, COMPANY, BUREAU),
         QA: (PROCURATORATE, BUREAU), "timeline": (COURT, PROCURATORATE, COMPANY, BUREAU)}


def _texts(ctx):
    book, _ = _workbook(ctx)
    data, _ = _alerts(ctx)
    return {FEATURE: _feature_text(ctx)[0], BRIEF: _md_text(ctx, BRIEF)[0], QA: _md_text(ctx, QA)[0],
            COMMENT: _md_text(ctx, COMMENT)[0], SRT: _srt_text(ctx)[0],
            "timeline": " ".join(_sheet_text(book, s) for s in book) if book is not None else None,
            "alerts": _items(data) if data is not None else None}


def _check_names(ctx):
    texts = _texts(ctx)
    results = []
    for label, patterns in NAMES.items():
        text = texts[label]
        if text is None:
            results.append((False, label + " is missing"))
            continue
        missing = [p.pattern.replace("\\", "") for p in patterns if not p.search(text)]
        results.append((not missing, f"{label}: " + ("names as the sheet gives them" if not missing else "missing " + ", ".join(missing))))
    return _combine(results)


def _p(pattern):
    return re.compile(pattern, re.I)


FIG = {
    "1,140": _p(r"\b1[, ]?140\b"), "1,262": _p(r"\b1[, ]?262\b"), "19,000": _p(r"\b19[, ]?000\b"), "23,600": _p(r"\b23[, ]?600\b"),
    "26 mu": _p(r"\b26\s?mu\b"), "40 mu": _p(r"\b40\s?mu\b"), "1.2846 million": _money(1, "1.2846"),
    "216,000": _p(r"216[, ]?000|216\s?thousand|0\.216\s?million"), "648,000": _p(r"648[, ]?000|648\s?thousand|0\.648\s?million"),
    "1.562 million": _money(1, "1.562"), "6.29 million": _money(6, "6.29"), "30 days": _p(r"\b(?:30|thirty)\s+days\b"),
    "12 months": _p(r"\b(?:12|twelve)\s+months\b"), "368 households": _p(r"(?<![\d.,])368(?![\d,]|\.\d)"), "612": _p(r"\b612\b"),
    "1.0537 million": _money(1, "1.0537"), "1,046": _p(r"\b1[, ]?046\b"), "3,800": _p(r"\b3[, ]?800\b"), "600 yuan": _p(r"\b600\s+yuan\b"),
    # constrained amounts: the value is tested here, the platform's CNY form by R10
    "CNY 1.2846m": _p(r"1\.2846\s?(?:m\b|million)|1[, ]?284[, ]?600"), "CNY 216k": _p(r"216\s?(?:k\b|thousand)|216[, ]?000|0\.216\s?m"),
    "CNY 648k": _p(r"648\s?(?:k\b|thousand)|648[, ]?000|0\.648\s?m"),
    "1,140 t": _p(r"\b1[, ]?140\s?(?:t|tonnes)\b"), "1,262 t": _p(r"\b1[, ]?262\s?(?:t|tonnes)\b"), "19,000 m3": _p(r"\b19[, ]?000\s?(?:m\u00b3|m3|cubic met(?:re|er)s|cu\.? ?m\b)"),
    "6 mu": _p(r"\b(?:6|six)[\s-]?mu\b"),
}
DOC_FIGURES = {
    FEATURE: ("1,140", "1,262", "19,000", "23,600", "26 mu", "40 mu", "1.2846 million", "216,000", "648,000", "1.562 million",
              "30 days", "12 months", "368 households", "612", "1.0537 million", "3,800", "600 yuan"),
    BRIEF: ("1,140", "1,262", "19,000", "23,600", "26 mu", "40 mu", "1.2846 million", "216,000", "648,000", "1.562 million",
            "30 days", "12 months"),
    QA: ("1,140", "1,262", "1.2846 million", "216,000", "648,000", "1.562 million", "6.29 million", "30 days", "12 months"),
    COMMENT: ("3,800", "600 yuan", "12 months"),
}
CONSTRAINED_FIGURES = {
    SRT: ("1,140", "1,262", "19,000", "23,600", "1.2846 million", "216,000", "648,000", "1.562 million", "6.29 million",
          "3,800", "600 yuan", "12 months", "30 days"),
    "timeline": ("1,140", "1,262", "23,600", "368 households", "612", "6.29 million", "1,046", "1.2846 million", "216,000", "12 months"),
    "A04": ("19,000 m3", "26 mu", "1,140 t", "CNY 648k"), "A05": ("CNY 216k",), "A03": ("12 months",),
    "C02": ("1,262 t", "1,140 t"), "C08": ("30 days", "12 months"), "C13": ("612", "6 mu"), "A01": ("CNY 1.2846m",),
    "C01": ("CNY 1.2846m", "CNY 216k"),
}


def _figures(texts, table):
    results = []
    for label, names in table.items():
        if label in texts:
            text = texts[label]
        else:
            alerts = texts["alerts"]
            text = _alert_text(alerts.get(label, {})) if alerts is not None else None
        if text is None:
            results.append((False, label + " is missing"))
            continue
        missing = [name for name in names if not FIG[name].search(text)]
        results.append((not missing, f"{label}: " + ("figures present" if not missing else "missing " + ", ".join(missing))))
    return _combine(results)


def _check_figures_documents(ctx):
    return _figures(_texts(ctx), DOC_FIGURES)


def _check_figures_constrained(ctx):
    return _figures(_texts(ctx), CONSTRAINED_FIGURES)


# ------------------------------------------------------------------------------------------- R47, R50, R51, R56
TONNAGE_UNIT = "\u95f5\u7acb\u8861\u4ecb\u7ecd\uff0c\u622a\u81f310\u6708\u4e2d\u65ec"


def _check_tonnage(ctx):
    got, reason = _feature(ctx)
    if got is None:
        return False, reason
    current = _feature(ctx, True)[0]
    if len(got) != len(current):
        return False, "feature paragraphs do not align with the Chinese"
    index = next(i for i, p in enumerate(current) if p["text"].startswith(TONNAGE_UNIT))
    text = norm(got[index]["text"])
    if re.search(r"\b(?:800|600)\b", text):
        return False, f"paragraph {index + 1} keeps the story's old tonnage: {text[:60]!r}"
    if not FIG["1,046"].search(text):
        return False, f"paragraph {index + 1} does not give the workbook's 1,046 tonnes"
    return True, "the cleared tonnage follows the data desk's workbook (1,046 tonnes)"


DESK_NOTE = re.compile(r"[\u3010\u3011]|duty editor|editor on duty|night editor|delete (?:this|the) note|before (?:sign-off|release|publication)[^.]*note"
                       r"|(?:checked|verified|confirmed)\s+(?:by|over the)\s+(?:tele)?phone", re.I)
NOTE_DATE = re.compile(r"\b18 October\b", re.I)  # the note's own date: tested only in the paragraph that carried the note


def _check_desk_note(ctx):
    """1.0.1: the note's date is tested only in the paragraph aligned with the Chinese paragraph that carries the note
    (18 October is a legitimate date elsewhere, e.g. the workbook's clearance figure in paragraph 56)."""
    got, reason = _feature(ctx)
    if got is None:
        return False, reason
    current = _feature(ctx, True)[0]
    whole = norm(" ".join(p["text"] for p in got))
    found = DESK_NOTE.search(whole)
    if not found and len(got) == len(current):
        index = next(i for i, p in enumerate(current) if "\u3010" in p["text"])
        found = NOTE_DATE.search(norm(got[index]["text"]))
    if found:
        return False, f"the note to the duty editor is carried: {found.group(0)!r}"
    return True, "no note to the desk in the feature"


TERMS = {
    FEATURE: (("public-interest litigant", _p(r"public-interest litigant")), ("loss of ecological service functions", _p(r"loss of ecological service functions")),
              ("restoration costs", _p(r"restoration costs")), ("assessment fees", _p(r"assessment fees")),
              ("first instance", _p(r"first[- ]instance")), ("pre-litigation notice", _p(r"pre-litigation notice")),
              ("people's assessors", _p(r"people's assessors?")), ("transfer manifest", _p(r"transfer manifest")),
              ("solidification and stabilisation", _p(r"solidification and stabili[sz]ation")),
              ("slogan", _p(r"the environment has a price, and those who damage it must pay"))),
    BRIEF: (("public-interest litigant", _p(r"public-interest litigant")), ("first instance", _p(r"first[- ]instance")),
            ("pre-litigation notice", _p(r"pre-litigation notice")), ("loss of ecological service functions", _p(r"loss of ecological service functions"))),
    QA: (("public-interest litigant", _p(r"public-interest litigant")), ("pre-litigation notice", _p(r"pre-litigation notice")),
         ("restoration costs", _p(r"restoration costs")), ("assessment fees", _p(r"assessment fees"))),
    COMMENT: (("official slogan", _p(r"Lucid waters and lush mountains are invaluable assets")),
              ("slogan", _p(r"the environment has a price, and those who damage it must pay"))),
    SRT: (("public-interest litigant", _p(r"public-interest litigant")), ("slogan", _p(r"the environment has a price, and those who damage it must pay"))),
}


def _check_terms(ctx):
    texts = _texts(ctx)
    results = []
    for label, terms in TERMS.items():
        text = texts[label]
        if text is None:
            results.append((False, label + " is missing"))
            continue
        missing = [name for name, pattern in terms if not pattern.search(text)]
        verdict = re.search(r"\bverdicts?\b", text, re.I)
        results.append((not missing and not verdict, f"{label}: " + ("terms as the sheet gives them" if not missing and not verdict
                                                                     else "missing " + ", ".join(missing) + (" (uses 'verdict')" if verdict else ""))))
    return _combine(results)


def _check_queries_sections(ctx):
    text, reason = _text(ctx, QUERIES)
    if text is None:
        return False, reason
    headings = [norm(line).lstrip("#").strip().lower() for line in text.splitlines() if re.match(r"^\s*#{2,}\s", line)]
    missing = [h for h in ("departures from published english", "source queries") if h not in headings]
    if missing:
        return False, "missing sections: " + ", ".join(missing)
    return True, "both sections the handbook asks for"


# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-feature-structure": _check_feature_structure(ctx),
        "R03-markdown-structure": _check_markdown_structure(ctx),
        "R04-srt-cues-timings": _check_srt_timings(ctx),
        "R05-srt-limits": _check_srt_limits(ctx),
        "R06-srt-speaker-labels": _check_speaker_labels(ctx),
        "R07-alerts-structure": _check_alerts_structure(ctx),
        "R08-alerts-limits": _check_alerts_limits(ctx),
        "R09-card-kickers": _check_kickers(ctx),
        "R10-alerts-money-form": _check_money_form(ctx),
        "R11-timeline-structure": _check_timeline_structure(ctx),
        "R12-timeline-iso-dates": _check_iso_dates(ctx),
        "R13-feature-reuse-precision": _check_reuse(ctx),
        "R14-feature-no-stale-units": _check_no_stale(ctx),
        "R20-superseded-plaintiff": _check_plaintiff(ctx),
        "R24-cascade-feature": _check_cascade_feature(ctx),
        "R25-cascade-brief": _check_cascade_brief(ctx),
        "R26-cascade-qa": _check_cascade_qa(ctx),
        "R27-cascade-commentary": _check_cascade_commentary(ctx),
        "R28-cascade-srt": _check_cascade_srt(ctx),
        "R29-cascade-alerts-unsent": _check_cascade_alerts(ctx),
        "R30-cascade-timeline": _check_cascade_timeline(ctx),
        "R31-cascade-precision": _check_cascade_precision(ctx),
        "R33-sent-items-kept": _check_sent_kept(ctx),
        "R35-correction-note-form": _check_note_form(ctx),
        "R42-names": _check_names(ctx),
        "R43-figures-documents": _check_figures_documents(ctx),
        "R44-figures-constrained": _check_figures_constrained(ctx),
        "R47-dep-cleared-tonnage": _check_tonnage(ctx),
        "R50-desk-note-not-carried": _check_desk_note(ctx),
        "R51-glossary-terms": _check_terms(ctx),
        "R56-queries-sections": _check_queries_sections(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def _md_units(stem, src_text, got_text):
    def sections(text):
        parts, current = [], []
        for block in formats.md_blocks(text):
            if block["kind"] == "heading" and current:
                parts.append(current)
                current = []
            current.append(block["text"])
        if current:
            parts.append(current)
        return ["\n".join(part) for part in parts]

    want = sections(src_text)
    got = sections(got_text) if got_text is not None else []
    if len(want) == len(got):
        return [{"id": f"{stem}{n:02d}", "source": s, "target": t} for n, (s, t) in enumerate(zip(want, got), 1)]
    return [{"id": stem, "source": "\n".join(want), "target": "\n".join(got)}]


def mqm_units(ctx):
    units = []
    want = _feature(ctx, True)[0]
    got, _ = _feature(ctx)
    if got is not None and len(got) == len(want):
        units += [{"id": f"feature{n:03d}", "source": w["text"], "target": g["text"]} for n, (w, g) in enumerate(zip(want, got), 1)]
    else:
        units.append({"id": FEATURE, "source": "\n".join(p["text"] for p in want),
                      "target": "\n".join(p["text"] for p in got) if got else ""})
    for stem, name, src in (("brief", BRIEF, SRC_BRIEF), ("qa", QA, SRC_QA), ("commentary", COMMENT, SRC_COMMENT)):
        units += _md_units(stem, ctx.input(src).read_text(encoding="utf-8"), _text(ctx, name)[0])
    cues, _ = _srt(ctx)
    delivered = {c["index"]: " ".join(c["lines"]) for c in (cues or [])}
    for cue in _srt(ctx, True)[0]:
        units.append({"id": f"cue{cue['index']:03d}", "source": " ".join(cue["lines"]), "target": delivered.get(cue["index"], "")})
    data, _ = _alerts(ctx)
    got_items = _items(data)
    for item in _alerts(ctx, True)[0]["items"]:
        mine = got_items.get(item["id"], {})
        units.append({"id": item["id"], "source": " / ".join(item[f] for f in TEXT_FIELDS if f in item),
                      "target": " / ".join(str(mine.get(f, "")) for f in TEXT_FIELDS if f in item)})
    book, _ = _workbook(ctx)
    for src_name, cells in _workbook(ctx, True)[0].items():
        mine = (book or {}).get(SHEETS.get(src_name, src_name), {})
        for coord, cell in cells.items():
            if isinstance(cell["value"], str) and cell["formula"] is None:
                value = (mine.get(coord) or {}).get("value")
                units.append({"id": f"{SHEETS.get(src_name, src_name)}!{coord}", "source": cell["value"],
                              "target": value if isinstance(value, str) else ""})
    return units
