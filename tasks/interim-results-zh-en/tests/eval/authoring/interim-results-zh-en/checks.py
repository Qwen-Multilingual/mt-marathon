"""Deterministic checks and MQM unit alignment for interim-results-zh-en.

Limits follow the IR platform field specification (ir/ir-field-spec.en.md sections 1-5), read from that input file at
run time and implemented once in limit_problems(), which build.py also applies to the golden package and the
alternatives. Which announcement paragraphs are unchanged, changed, new or removed is computed from the 2025 and 2026
Chinese announcements at run time. Subtitle checks read the sentence (the cues it spans), as the specification lets
words and figures move between the cues of one sentence. Non-ASCII characters in patterns are written as escapes,
except CJK.
"""
import json
import re

from tools.mtm import formats

ANN, NOTICE, WORKBOOK, DECK, QA, TILES, VIDEO, NOTE, QUERIES = (
    "results-announcement.en.docx", "dividend-notice.en.docx", "key-figures.en.xlsx", "investor-deck.en.pptx",
    "investor-qa.en.md", "ir-tiles.en.json", "results-video.en.srt", "correction-note.en.md", "translator-queries.en.md")
DELIVERABLES = (ANN, NOTICE, WORKBOOK, DECK, QA, TILES, VIDEO, NOTE, QUERIES)
SRC_ANN, OLD_ANN_ZH, OLD_ANN_EN, SRC_NOTICE = (
    "announcement/interim-results-2026h1.zh-CN.docx", "announcement/interim-results-2025h1.zh-CN.docx",
    "announcement/interim-results-2025h1.en.docx", "announcement/dividend-notice-2026h1.zh-CN.docx")
SRC_WORKBOOK = "data/key-figures-2026h1.zh-CN.xlsx"
SRC_DECK, SRC_QA, SRC_TILES, SRC_VIDEO = ("ir/investor-deck-2026h1.zh-CN.pptx", "ir/investor-qa-2026h1.zh-CN.md",
                                          "ir/ir-tiles-2026h1.zh-CN.json", "ir/results-video-2026h1.zh-CN.srt")
SPEC = "ir/ir-field-spec.en.md"

# ------------------------------------------------------------------------------------------- normalisation
SP = "[\\s\u00a0\u2002\u2009\u200a\u202f]"
QUOTES = str.maketrans({"\u201c": '"', "\u201d": '"', "\u2018": "'", "\u2019": "'", "\u00a0": " ", "\u2009": " ",
                        "\u202f": " ", "\u2002": " ", "\u200a": " ", "\u2013": "-", "\u2014": "-", "\u2212": "-",
                        "\u2011": "-"})
HAN = re.compile("[㐀-䶿一-鿿]")


def norm(text):
    return re.sub(r"\s+", " ", str(text).translate(QUOTES)).strip()


def canon(text):
    """A paragraph reduced for reuse comparison: quotes, dashes and spaces normalised, case folded, and the glossary's
    current terms mapped back to the superseded ones."""
    text = norm(text).lower()
    text = text.replace("net profit after non-recurring items", "net profit after extraordinary items")
    return text.replace("non-recurring gains and losses", "extraordinary items")


def num(text):
    """A figure as written ('1,486.2', '34.8'), accepting thousands separators as comma, space or none."""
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


def money(yi):
    """A pattern for an amount given in the Chinese in 亿元 ('14.86'): RMB million at that precision or more, any
    value that rounds to it (1,486, 1,486.2 or 1,485.5, not 1,486.9; 1.0.2, hv-r2: 3,108.7 for 31.09 passes), or RMB
    billion at three decimals or more on the same rounding range (1.486, 1.4862 or 1.4855, not 1.4869; 3.1087 for
    31.09 passes), with or without RMB, spaces, m/bn."""
    whole, _, frac = yi.partition(".")
    frac = (frac + "00")[:2]
    million = int(whole) * 100 + int(frac)
    tail = "(?![\\d]|[.,]\\d)"
    exact = num(f"{million:,}").replace(tail, "(?:\\.[0-4]\\d*)?(?!\\d)")
    below = num(f"{million - 1:,}").replace(tail, "\\.[5-9]\\d*(?!\\d)")

    def billion(value, rest):
        return str(value // 1000) + "\\." + f"{value % 1000:03d}" + rest

    b = ("(?<![\\d.,])(?:" + billion(million, "(?:[0-4]\\d*)?(?!\\d)") + "|"
         + billion(million - 1, "[5-9]\\d*(?!\\d)") + ")")
    return f"(?:(?:{exact}|{below}){SP}*(?:million|mn|m)\\b|{b}{SP}*(?:billion|bn)\\b)"


def has_money(text, yi):
    return re.search(money(yi), norm(text), re.I) is not None


def pct(value):
    return num(value) + SP + "*(?:%|per ?cent)"


def has_pct(text, value):
    return re.search(pct(value), norm(text), re.I) is not None


def _combine(verdicts):
    bad = [why for ok, why in verdicts if not ok]
    good = [why for ok, why in verdicts if ok]
    return (not bad), "; ".join(bad[:4] + ([] if bad else good[:3]))


PRONOUNS = re.compile(r"\b(?i:we|our|ours|ourselves)\b|\b[Uu]s\b")
NINE_THIRTY = re.compile(r"(?<![\d:.])0?9[:.]30(?!\d)")
TEN_THIRTY = re.compile(r"(?<![\d:.])10[:.]30(?!\d)")
ELEVEN_THIRTY = re.compile(r"(?<![\d:.])11[:.]30(?!\d)")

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


def _source_paragraphs(blocks):
    """Chinese paragraphs that are translated (the \u3010\u2026\u3011 note to the financial printer is not)."""
    return [p for p in _paragraphs(blocks) if not p.startswith("\u3010")]


def _tables(blocks):
    tables = {}
    for block in blocks:
        match = re.match(r"table(\d+) r(\d+) c(\d+)", block["loc"])
        if match:
            number, row, column = map(int, match.groups())
            tables.setdefault(number, {})[(row, column)] = block["text"]
    return [tables[key] for key in sorted(tables)]


def _docx_text(ctx, name):
    blocks, reason = _docx_output(ctx, name)
    return ("\n".join(b["text"] for b in blocks), "") if blocks is not None else (None, reason)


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


def _slides(path):
    """[{name: text, 'notes': text}] per slide."""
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


def _srt_output(ctx):
    text, reason = _md_output(ctx, VIDEO)
    if text is None:
        return None, reason
    try:
        return formats.parse_srt(text), ""
    except ValueError as exc:
        return None, VIDEO + " cannot be parsed as SRT: " + str(exc)[:60]


# ------------------------------------------------------------------------------------------- Q&A layout
LABEL_MARK = "(?:\\*\\*|\\*|__|_)?"
SHORT = re.compile(r"^\s*" + LABEL_MARK + r"Short answer" + LABEL_MARK + r"\s*:" + LABEL_MARK + r"[ \t]*(.*)$", re.M | re.I)
FULL = re.compile(r"^\s*" + LABEL_MARK + r"Full answer" + LABEL_MARK + r"\s*:" + LABEL_MARK + r"[ \t]*(.*)$", re.M | re.I)
PLAIN_SHORT = re.compile(r"^Short answer: ?", re.M)   # R05 only (spec section 4: the widget reads the line beginning 'Short answer:')


def qa_sections(text):
    """{n: section text} for '### Qn.' sections."""
    parts = re.split(r"^###\s+Q(\d+)\.?", text, flags=re.M)
    return {int(parts[i]): parts[i + 1] for i in range(1, len(parts) - 1, 2)}


def short_answers(text):
    return {n: [m.group(1).strip() for m in SHORT.finditer(section)] for n, section in qa_sections(text).items()}


def full_answers(text):
    """{n: full answer text (the 'Full answer:' paragraph and any paragraphs after it in the section)}."""
    out = {}
    for n, section in qa_sections(text).items():
        m = FULL.search(section)
        out[n] = (m.group(1) + section[m.end():]).strip() if m else ""
    return out


# ------------------------------------------------------------------------------------------- limits
def spec_limits(spec_text):
    tiles = {}
    for field in ("title", "body", "cta"):
        m = re.search(r"^\| `" + field + r"` \| (\d+) \| (\d+) \| (\d+) \|", spec_text, re.M)
        tiles[field] = dict(zip("SML", map(int, m.groups())))
    title = int(re.search(r"^\| `Title` \| (\d+) \|", spec_text, re.M).group(1))
    box = int(re.search(r"^\| `Box 1`, `Box 2` \| (\d+) each \|", spec_text, re.M).group(1))
    short = int(re.search(r"^\| Short answer [^|]*\| (\d+) \|", spec_text, re.M).group(1))
    line = int(re.search(r"^\| Characters per line \| (\d+) \|", spec_text, re.M).group(1))
    lines = int(re.search(r"^\| Lines per cue \| (\d+) \|", spec_text, re.M).group(1))
    cps = int(re.search(r"^\| Reading speed \| (\d+) characters per second", spec_text, re.M).group(1))
    return {"tiles": tiles, "Title": title, "Box": box, "short": short, "line": line, "lines": lines, "cps": cps}


def _too_long(text, limit):
    return isinstance(text, str) and (len(text) > limit or "\n" in text)


def tiles_problems(data, limits):
    problems = []
    for tile in data.get("tiles", []) if isinstance(data.get("tiles"), list) else []:
        if not isinstance(tile, dict):
            continue
        size = tile.get("size") if tile.get("size") in ("S", "M", "L") else "S"
        for field in ("title", "body", "cta"):
            value = tile.get(field)
            if _too_long(value, limits["tiles"][field][size]):
                problems.append(f"tile {tile.get('id')} {field} {len(value)} (limit {limits['tiles'][field][size]})")
    return problems


def deck_problems(slides, limits):
    problems = []
    for number, slide in enumerate(slides, 1):
        for name in ("Title", "Box 1", "Box 2"):
            limit = limits["Title"] if name == "Title" else limits["Box"]
            if _too_long(slide.get(name), limit):
                problems.append(f"slide {number} {name} {len(slide[name])} (limit {limit})")
    return problems


def qa_problems(text, limits):
    return [f"Q{n} short answer {len(a[0])} (limit {limits['short']})" for n, a in short_answers(text).items()
            if a and len(a[0]) > limits["short"]]


def _ms(value):
    return formats.srt_ms(value)


def cue_problems(cue, limits):
    problems = []
    lines = cue["lines"]
    if len(lines) > limits["lines"]:
        problems.append(f"cue {cue['index']}: {len(lines)} lines")
    for line in lines:
        if len(line) > limits["line"]:
            problems.append(f"cue {cue['index']}: line of {len(line)} characters")
    seconds = (_ms(cue["end"]) - _ms(cue["start"])) / 1000.0
    total = sum(len(line) for line in lines)
    if seconds <= 0 or total / seconds > limits["cps"] + 1e-9:
        problems.append(f"cue {cue['index']}: {total} characters in {seconds:g} s")
    return problems


def limit_problems(out_dir, spec_text):
    """Every limit breach in a delivered package directory (build-time guard for golden and alternatives)."""
    out_dir = __import__("pathlib").Path(out_dir)
    limits = spec_limits(spec_text)
    problems = []
    if (out_dir / TILES).exists():
        problems += tiles_problems(json.loads((out_dir / TILES).read_text(encoding="utf-8")), limits)
    if (out_dir / DECK).exists():
        problems += deck_problems(_slides(out_dir / DECK), limits)
    if (out_dir / QA).exists():
        problems += qa_problems((out_dir / QA).read_text(encoding="utf-8"), limits)
    if (out_dir / VIDEO).exists():
        for cue in formats.parse_srt((out_dir / VIDEO).read_text(encoding="utf-8")):
            problems += cue_problems(cue, limits)
    return problems


def _limits(ctx):
    return spec_limits(_input_text(ctx, SPEC))


# ------------------------------------------------------------------------------------------- unit access
def _tile_map(data):
    return {t.get("id"): t for t in data.get("tiles", []) if isinstance(t, dict)} if isinstance(data.get("tiles"), list) else {}


def _tile_text(data, tid, field=None):
    tile = _tile_map(data).get(tid, {})
    if field:
        return str(tile.get(field) or "")
    return " ".join(str(tile.get(f) or "") for f in ("title", "body", "cta"))


def _source_cues(ctx):
    return formats.parse_srt(_input_text(ctx, SRC_VIDEO))


def sentence_cues(source_cues, marker):
    """Cue numbers of the Chinese sentence containing marker: from the cue after the previous sentence end to the
    cue that ends it (\u3002\uff01\uff1f)."""
    numbers = [c["index"] for c in source_cues]
    texts = {c["index"]: "".join(c["lines"]) for c in source_cues}
    hit = next(n for n in numbers if marker in texts[n])
    start = hit
    while start - 1 in texts and not re.search("[\u3002\uff01\uff1f]$", texts[start - 1]):
        start -= 1
    end = hit
    while not re.search("[\u3002\uff01\uff1f]$", texts[end]) and end + 1 in texts:
        end += 1
    return list(range(start, end + 1))


def _sentence(ctx, cues, marker):
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues}
    return " ".join(by_index.get(n, "") for n in sentence_cues(_source_cues(ctx), marker))


def _ann_source_index(ctx, marker):
    paragraphs = _source_paragraphs(_docx(ctx.input(SRC_ANN)))
    found = [i for i, text in enumerate(paragraphs) if marker in text]
    if len(found) != 1:
        raise ValueError(f"announcement marker {marker!r} found {len(found)} times")
    return found[0]


def _announcement(ctx):
    """(delivered paragraphs, tables, aligned?, reason)."""
    blocks, reason = _docx_output(ctx, ANN)
    if blocks is None:
        return None, None, False, reason
    paragraphs = _paragraphs(blocks)
    return paragraphs, _tables(blocks), len(paragraphs) == len(_source_paragraphs(_docx(ctx.input(SRC_ANN)))), ""


def _ann_unit(ctx, marker):
    paragraphs, _, aligned, reason = _announcement(ctx)
    if paragraphs is None:
        return None, reason
    if aligned:
        return paragraphs[_ann_source_index(ctx, marker)], ""
    return "\n".join(paragraphs), ""


def _row(tables, index, label, position):
    """The row of table `index` whose first cell contains label (case-insensitive), else the row at its position."""
    if len(tables) <= index:
        return None
    rows = {}
    for (r, c), text in tables[index].items():
        rows.setdefault(r, {})[c] = text
    line = lambda cells: [cells.get(c, "") for c in range(1, max(cells) + 1)]
    for r, cells in sorted(rows.items()):
        if label.lower() in norm(cells.get(1, "")).lower():
            return line(cells)
    return line(rows[position]) if position in rows else None


# ------------------------------------------------------------------------------------------- R01 delivery
def _check_open(ctx):
    verdicts = []
    for name in (QA, NOTE, QUERIES):
        text, reason = _md_output(ctx, name)
        verdicts.append((bool(text and text.strip()), f"{name} readable" if text and text.strip() else reason or name + " is empty"))
    data, reason = _json_output(ctx, TILES)
    verdicts.append((data is not None, f"{TILES} parses" if data is not None else reason))
    for name in (ANN, NOTICE):
        blocks, reason = _docx_output(ctx, name)
        verdicts.append((bool(blocks), f"{name} opens" if blocks else reason or name + " is empty"))
    book, reason = _xlsx_output(ctx, WORKBOOK)
    verdicts.append((book is not None, f"{WORKBOOK} opens" if book is not None else reason))
    slides, reason = _pptx_output(ctx)
    verdicts.append((bool(slides), f"{DECK} opens" if slides else reason or DECK + " has no slides"))
    cues, reason = _srt_output(ctx)
    verdicts.append((bool(cues), f"{VIDEO} parses" if cues else reason or VIDEO + " has no cues"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- structure
def _check_ann_structure(ctx):
    blocks, reason = _docx_output(ctx, ANN)
    if blocks is None:
        return False, reason
    source = _docx(ctx.input(SRC_ANN))
    problems = []
    want = len(_source_paragraphs(source))
    if len(_paragraphs(blocks)) != want:
        problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {want} (printer's note excluded)")
    shape = lambda tables: [(max(r for r, _ in t), max(c for _, c in t)) for t in tables]
    if shape(_tables(blocks)) != shape(_tables(source)):
        problems.append(f"tables {shape(_tables(blocks))}; the Chinese has {shape(_tables(source))}")
    if any(HAN.search(b["text"]) for b in blocks):
        problems.append("Chinese text left")
    if problems:
        return False, "announcement: " + "; ".join(problems)
    return True, f"announcement: {want} paragraphs and {len(_tables(source))} tables as in the Chinese"


def _check_notice_structure(ctx):
    blocks, reason = _docx_output(ctx, NOTICE)
    if blocks is None:
        return False, reason
    want = len(_paragraphs(_docx(ctx.input(SRC_NOTICE))))
    problems = []
    if len(_paragraphs(blocks)) != want:
        problems.append(f"{len(_paragraphs(blocks))} paragraphs; the Chinese has {want}")
    if any(HAN.search(b["text"]) for b in blocks):
        problems.append("Chinese text left")
    if problems:
        return False, "dividend notice: " + "; ".join(problems)
    return True, f"dividend notice: {want} paragraphs as in the Chinese"


PLAIN_SHEET = re.compile(r"[A-Za-z_][A-Za-z0-9_.]*")


def formula_norm(formula):
    """A formula reduced for comparison: absolute markers dropped and, outside string literals and quoted sheet names,
    upper-cased with whitespace removed; a quoted sheet name is only case-folded, its quotes dropped where the name
    needs none."""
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


def _formula_map(formula, names):
    for old, new in names.items():
        formula = formula.replace(f"'{old}'!", f"'{new}'!")
    return formula


NOT_DELIVERED_NOTE = re.compile("^(?:译者|投资者关系部)\uff1a")   # 译者\uff1a 投资者关系部\uff1a
CORRECTED_CELLS = {(2, "B2"), (2, "B4")}   # segments sheet: robotics and industrial revenue (corrections log)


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
                        if (index, cell.coordinate) not in CORRECTED_CELLS and have.value != value:
                            problems.append(f"sheet {index + 1} {cell.coordinate} {have.value!r} (figure {value})")
                    elif isinstance(value, str) and value.startswith("="):
                        got = have.value if isinstance(have.value, str) else str(have.value)
                        if formula_norm(got) != formula_norm(_formula_map(value, names)):
                            problems.append(f"sheet {index + 1} {cell.coordinate} formula {got!r}")
                    elif not isinstance(have.value, str) or not have.value.strip() or HAN.search(have.value):
                        problems.append(f"sheet {index + 1} {cell.coordinate} not translated")
                if cell.comment is not None and not NOT_DELIVERED_NOTE.match(cell.comment.text):
                    if have.comment is None or HAN.search(have.comment.text):
                        problems.append(f"sheet {index + 1} {cell.coordinate} data note missing or untranslated")
    if problems:
        return False, "workbook: " + "; ".join(problems[:4])
    return True, "workbook: sheets, cells, figures, formulas and data notes in place"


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


def _check_qa_structure(ctx):
    text, reason = _md_output(ctx, QA)
    if text is None:
        return False, reason
    want = sorted(qa_sections(_input_text(ctx, SRC_QA)))
    sections = qa_sections(text)
    problems = []
    if sorted(sections) != want:
        problems.append(f"questions {sorted(sections)}; Q1-Q{len(want)} expected")
    for n, section in sections.items():
        if len(SHORT.findall(section)) != 1:
            problems.append(f"Q{n}: {len(SHORT.findall(section))} short answers")
        elif len(PLAIN_SHORT.findall(section)) != 1:
            problems.append(f"Q{n}: short answer label not at line start")
        if not FULL.search(section):
            problems.append(f"Q{n}: no full answer")
    if HAN.search(text):
        problems.append("Chinese text left")
    if problems:
        return False, "Q&A: " + "; ".join(problems[:4])
    return True, f"Q&A: {len(sections)} questions, each with a short and a full answer"


TILE_KEYS = ["id", "size", "status", "published_at", "title", "body", "cta"]


def _check_tiles_structure(ctx):
    data, reason = _json_output(ctx, TILES)
    if data is None:
        return False, reason
    source = json.loads(_input_text(ctx, SRC_TILES))
    problems = []
    if list(data) != ["site", "locale", "release", "tiles"]:
        problems.append(f"top-level fields {list(data)} (site, locale, release, tiles; no _comment)")
    if data.get("locale") != "en-HK":
        problems.append(f"locale {data.get('locale')!r}")
    for field in ("site", "release"):
        if data.get(field) != source[field]:
            problems.append(f"{field} changed")
    tiles = data.get("tiles") if isinstance(data.get("tiles"), list) else []
    if len(tiles) != len(source["tiles"]):
        return False, "tiles: " + "; ".join(problems + [f"{len(tiles)} tiles; the Chinese has {len(source['tiles'])}"])
    for got, want in zip(tiles, source["tiles"]):
        if not isinstance(got, dict) or list(got) != TILE_KEYS:
            problems.append(f"{want['id']}: fields differ")
            continue
        for field in ("id", "size", "status", "published_at"):
            if got[field] != want[field]:
                problems.append(f"{want['id']}: {field} changed")
        for field in ("title", "body", "cta"):
            if not isinstance(got[field], str) or not got[field].strip() or HAN.search(got[field]):
                problems.append(f"{want['id']}: {field} empty or untranslated")
    if problems:
        return False, "tiles: " + "; ".join(problems[:4])
    return True, "tiles: keys, order, ids, sizes, status and publication times as imported; locale en-HK; no _comment"


def _check_video_timing(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    source = _source_cues(ctx)
    if [(c["index"], c["start"], c["end"]) for c in cues] != [(c["index"], c["start"], c["end"]) for c in source]:
        return False, f"cue numbers or timings differ from the Chinese ({len(cues)} cues; {len(source)} expected)"
    if any(not " ".join(c["lines"]).strip() or HAN.search(" ".join(c["lines"])) for c in cues):
        return False, "an empty or untranslated cue"
    return True, f"all {len(cues)} cues keep their numbers and timings"


# ------------------------------------------------------------------------------------------- limits
def _check_tiles_limits(ctx):
    data, reason = _json_output(ctx, TILES)
    if data is None:
        return False, reason
    problems = tiles_problems(data, _limits(ctx))
    if problems:
        return False, "tiles over the limit: " + "; ".join(problems[:4])
    return True, "every tile field within its limit for its size"


def _check_deck_limits(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    problems = deck_problems(slides, _limits(ctx))
    if problems:
        return False, "deck over the limit: " + "; ".join(problems[:4])
    return True, "every deck title and box within its limit"


def _check_qa_limits(ctx):
    text, reason = _md_output(ctx, QA)
    if text is None:
        return False, reason
    answers = short_answers(text)
    lacking = [f"Q{n}" for n, found in answers.items() if not found]
    if not answers or lacking:
        return False, "Q&A short answers not found: " + (", ".join(lacking[:6]) if answers else "no questions")
    problems = qa_problems(text, _limits(ctx))
    if problems:
        return False, "Q&A over the limit: " + "; ".join(problems[:4])
    return True, "every Q&A short answer within its limit"


def _check_video_limits(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    limits = _limits(ctx)
    problems = [p for cue in cues for p in cue_problems(cue, limits)]
    if problems:
        return False, "subtitles break a rule: " + "; ".join(problems[:4])
    return True, "every cue within 42 characters per line, 2 lines and 17 characters per second"


# ------------------------------------------------------------------------------------------- write-through
FLAW_MARKER = "累计未分配利润为正"   # 累计未分配利润为正: published flaw (b), judged by R39


def _ann_inputs(ctx):
    new_zh = _source_paragraphs(_docx(ctx.input(SRC_ANN)))
    old_zh, old_en = _paragraphs(_docx(ctx.input(OLD_ANN_ZH))), _paragraphs(_docx(ctx.input(OLD_ANN_EN)))
    if len(old_zh) != len(old_en):
        raise ValueError("the 2025 Chinese and English announcements do not align")
    return new_zh, old_zh, old_en


def _check_ann_reuse(ctx):
    paragraphs, _, aligned, reason = _announcement(ctx)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _ann_inputs(ctx)
    published = dict(zip(old_zh, old_en))
    have = {canon(p) for p in paragraphs}
    differs, count = [], 0
    for index, zh in enumerate(new_zh):
        if zh not in published or FLAW_MARKER in zh:
            continue
        count += 1
        want = canon(published[zh])
        if (canon(paragraphs[index]) != want) if aligned else (want not in have):
            differs.append(published[zh][:50])
    if differs:
        return False, f"{len(differs)} unchanged paragraph(s) not reused from the published English, e.g. {differs[0]!r}"
    return True, f"{count} unchanged paragraphs reuse the published English (term departure only)"


EXTRAORDINARY = re.compile(r"\bextraordinary\b(?!\s+general\s+meeting)", re.I)   # an extraordinary general meeting is not the superseded term


def _english_texts(ctx):
    """[(label, text or None, reason)] for every English deliverable except the queries."""
    out = []
    for name in (QA, NOTE):
        text, reason = _md_output(ctx, name)
        out.append((name, text, reason))
    for name in (ANN, NOTICE):
        text, reason = _docx_text(ctx, name)
        out.append((name, text, reason))
    data, reason = _json_output(ctx, TILES)
    out.append((TILES, "\n".join(formats._strings(data)) if data is not None else None, reason))
    book, reason = _xlsx_output(ctx, WORKBOOK)
    if book is None:
        out.append((WORKBOOK, None, reason))
    else:
        texts = [sheet.title for sheet in book.worksheets]
        for sheet in book.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and not cell.value.startswith("="):
                        texts.append(cell.value)
                    if cell.comment is not None:
                        texts.append(cell.comment.text)
        out.append((WORKBOOK, "\n".join(texts), ""))
    slides, reason = _pptx_output(ctx)
    out.append((DECK, "\n".join(v for s in slides for v in s.values()) if slides is not None else None, reason))
    cues, reason = _srt_output(ctx)
    out.append((VIDEO, "\n".join(" ".join(c["lines"]) for c in cues) if cues is not None else None, reason))
    return out


def _check_superseded_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        count = len(EXTRAORDINARY.findall(text))
        verdicts.append((count == 0, f"{label}: 'extraordinary' {count} time(s)" if count else f"{label}: no 'extraordinary'"))
    return _combine(verdicts)


def _check_ann_changed(ctx):
    paragraphs, _, aligned, reason = _announcement(ctx)
    if paragraphs is None:
        return False, reason
    new_zh, old_zh, old_en = _ann_inputs(ctx)
    stale = {canon(en) for zh, en in zip(old_zh, old_en) if zh not in new_zh}
    problems = []
    for index, zh in enumerate(new_zh):
        if zh in old_zh:
            continue
        if aligned and canon(paragraphs[index]) in stale:
            problems.append(f"paragraph {index + 1} keeps the 2025 English")
    if not aligned and stale & {canon(p) for p in paragraphs}:
        problems.append("a changed or removed paragraph keeps the 2025 English")
    if re.search(r"Supervisory Committee|\bSupervisors?\b", norm("\n".join(paragraphs))):
        problems.append("the Supervisory Committee wording removed in 2026 is delivered")
    if problems:
        return False, "announcement: " + "; ".join(problems[:4])
    return True, "announcement: changed paragraphs translated from the 2026 Chinese; the removed paragraph not delivered"


# ------------------------------------------------------------------------------------------- segment correction
FROZEN_YI = ("13.94", "20.04")             # robotics and industrial revenue as frozen (亿元)
FROZEN_TABLE = ("1,394.2", "2,004.4")
FROZEN_PCT = ("26.5", "20.4", "2.3", "29.3")


UNIT_M = re.compile(r"RMB" + SP + r"?(?:m|mn|million)\b", re.I)


def _tile_money(text, yi):
    """has_money, or a bare figure in RMB million where the tile states the unit once ('H1 2026, RMBm, YoY: ... 1,912,
    -2.4%'). Used for the segments tile only (1.0.1); the full documents keep has_money."""
    if has_money(text, yi):
        return True
    whole, _, frac = yi.partition(".")
    million = int(whole) * 100 + int((frac + "00")[:2])
    return bool(UNIT_M.search(norm(text))) and has(text, f"{million:,}")


def _stale(text, money=None):
    money = money or has_money
    found = [f for f in FROZEN_YI if money(text, f)] + [f for f in FROZEN_TABLE if has(text, f)]
    found += [f + "%" for f in FROZEN_PCT if has_pct(text, f)]
    return found


def _robotics_ok(text, share=True, money=None):
    money = money or has_money
    return money(text, "14.86") and has_pct(text, "34.8") and (not share or has_pct(text, "21.7"))


def _industrial_ok(text, share=True, money=None):
    money = money or has_money
    return money(text, "19.12") and has_pct(text, "2.4") and (not share or has_pct(text, "27.9"))


def _check_cascade_ann(ctx):
    paragraphs, tables, _, reason = _announcement(ctx)
    if paragraphs is None:
        return False, reason
    problems = []
    robotics, _ = _ann_unit(ctx, "机器人与自动化减速器分部实现收入")
    industrial, _ = _ann_unit(ctx, "工业传动分部实现收入")
    if not _robotics_ok(robotics):
        problems.append("robotics paragraph lacks RMB1,486 million / 34.8% / 21.7%")
    if not _industrial_ok(industrial):
        problems.append("industrial drives paragraph lacks RMB1,912 million / 2.4% / 27.9%")
    rob = _row(tables, 2, "Robotics", 2)
    ind = _row(tables, 2, "Industrial", 4)
    if not rob or not all(has(" ".join(rob), f) for f in ("1,486.2", "34.8", "21.7")):
        problems.append("segment table robotics row is not 1,486.2 / 34.8% / 21.7%")
    if not ind or not all(has(" ".join(ind), f) for f in ("1,912.4", "2.4", "27.9")):
        problems.append("segment table industrial drives row is not 1,912.4 / -2.4% / 27.9%")
    text = "\n".join(paragraphs) + "\n" + "\n".join(t for table in tables for t in table.values())
    stale = _stale(text)
    if stale:
        problems.append("frozen values remain: " + ", ".join(stale))
    if problems:
        return False, "announcement: " + "; ".join(problems)
    return True, "announcement: corrected robotics and industrial drives figures in the text and segment table"


def _check_cascade_workbook(ctx):
    book, reason = _xlsx_output(ctx, WORKBOOK)
    if book is None:
        return False, reason
    sheet = book.worksheets[2] if len(book.worksheets) > 2 else None
    if sheet is None:
        return False, "workbook: no segments sheet"
    got = (sheet["B2"].value, sheet["B4"].value)
    if got != (1486.2, 1912.4):
        return False, f"workbook: segment revenue B2/B4 is {got!r}, not 1486.2 / 1912.4"
    return True, "workbook: robotics 1,486.2 and industrial drives 1,912.4 on the segments sheet"


def _check_cascade_deck(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    if len(slides) < 3:
        return False, "deck: no segment slide"
    s = slides[2]
    problems = []
    if not _robotics_ok(s.get("Box 1", "")):
        problems.append("slide 3 Box 1 lacks RMB1,486m / 34.8% / 21.7%")
    if not _industrial_ok(s.get("Box 2", ""), share=False):
        problems.append("slide 3 Box 2 lacks RMB1,912m / 2.4%")
    if not (_robotics_ok(s.get("notes", "")) and _industrial_ok(s.get("notes", ""), share=False)):
        problems.append("slide 3 notes lack the corrected segment figures")
    stale = _stale("\n".join(v for sl in slides for v in sl.values()))
    if stale:
        problems.append("frozen values remain: " + ", ".join(stale))
    if problems:
        return False, "deck: " + "; ".join(problems)
    return True, "deck: slide 3 boxes and notes carry the corrected segment figures"


def _check_cascade_qa(ctx):
    text, reason = _md_output(ctx, QA)
    if text is None:
        return False, reason
    shorts, fulls = short_answers(text), full_answers(text)
    problems = []
    if not has_pct((shorts.get(1) or [""])[0], "34.8"):
        problems.append("Q1 short answer lacks 34.8%")
    if not _robotics_ok(fulls.get(1, ""), share=False):
        problems.append("Q1 full answer lacks RMB1,486 million / 34.8%")
    if not _industrial_ok((shorts.get(5) or [""])[0]):
        problems.append("Q5 short answer lacks RMB1,912m / 2.4% / 27.9%")
    if not _industrial_ok(fulls.get(5, "")):
        problems.append("Q5 full answer lacks RMB1,912 million / 2.4% / 27.9%")
    stale = _stale(text)
    if stale:
        problems.append("frozen values remain: " + ", ".join(stale))
    if problems:
        return False, "Q&A: " + "; ".join(problems)
    return True, "Q&A: Q1 and Q5 carry the corrected segment figures"


def _check_cascade_tiles(ctx):
    data, reason = _json_output(ctx, TILES)
    if data is None:
        return False, reason
    problems = []
    if not has_pct(_tile_text(data, "robotics", "title"), "34.8"):
        problems.append("robotics title lacks 34.8%")
    if not _robotics_ok(_tile_text(data, "robotics", "body")):
        problems.append("robotics body lacks RMB1,486m / 34.8% / 21.7%")
    segments = _tile_text(data, "segments", "body")
    if not (_robotics_ok(segments, share=False, money=_tile_money) and _industrial_ok(segments, share=False, money=_tile_money)):
        problems.append("segments body lacks the corrected robotics and industrial drives figures")
    stale = sorted(set(_stale("\n".join(formats._strings(data))) + _stale(segments, money=_tile_money)))
    if stale:
        problems.append("frozen values remain: " + ", ".join(stale))
    if problems:
        return False, "tiles: " + "; ".join(problems)
    return True, "tiles: robotics and segments tiles carry the corrected figures"


def _check_cascade_video(ctx):
    cues, reason = _srt_output(ctx)
    if cues is None:
        return False, reason
    problems = []
    robotics = _sentence(ctx, cues, "收入13.94亿元")
    industrial = _sentence(ctx, cues, "工业传动收入")
    if not _robotics_ok(robotics):
        problems.append("robotics sentence lacks RMB1,486 million / 34.8% / 21.7%")
    if not _industrial_ok(industrial, share=False):
        problems.append("industrial drives sentence lacks RMB1,912 million / 2.4%")
    stale = _stale("\n".join(" ".join(c["lines"]) for c in cues))
    if stale:
        problems.append("frozen values remain: " + ", ".join(stale))
    if problems:
        return False, "video: " + "; ".join(problems)
    return True, "video: the segment sentences carry the corrected figures"


def _check_correction_precision(ctx):
    verdicts = []
    paragraphs, tables, _, reason = _announcement(ctx)
    if paragraphs is None:
        verdicts.append((False, reason))
    else:
        ev = _row(tables, 2, "NEV", 3)
        total = _row(tables, 2, "Total", 6)
        rob, ind = _row(tables, 2, "Robotics", 2), _row(tables, 2, "Industrial", 4)
        ok = (ev and all(has(" ".join(ev), f) for f in ("3,108.7", "2,754.9", "12.8", "45.4"))
              and total and all(has(" ".join(total), f) for f in ("6,842.6", "6,089.3", "12.4"))
              and rob and has(" ".join(rob), "1,102.5") and ind and has(" ".join(ind), "1,958.6"))
        unit, _ = _ann_unit(ctx, "按地区划分")
        ok = ok and all(has_money(unit, f) for f in ("49.27", "12.32", "6.84"))
        verdicts.append((bool(ok), "announcement: other segments, totals, H1 2025 and regions kept" if ok else
                         "announcement: a figure the correction does not reach changed"))
    book, reason = _xlsx_output(ctx, WORKBOOK)
    if book is None:
        verdicts.append((False, reason))
    else:
        sheet = book.worksheets[2] if len(book.worksheets) > 2 else None
        got = [sheet[c].value for c in ("B3", "B5", "C2", "C3", "C4", "C5")] if sheet is not None else []
        ok = got == [3108.7, 335.3, 1102.5, 2754.9, 1958.6, 273.3]
        verdicts.append((ok, "workbook: other segment figures kept" if ok else f"workbook: segment figures changed {got}"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        box = slides[2].get("Box 2", "") if len(slides) > 2 else ""
        ok = has_money(box, "31.09") and has_pct(box, "12.8")
        verdicts.append((ok, "deck: NEV e-drive figures kept" if ok else "deck slide 3 Box 2: NEV e-drive figures changed"))
    data, reason = _json_output(ctx, TILES)
    if data is None:
        verdicts.append((False, reason))
    else:
        seg, q2 = _tile_text(data, "segments", "body"), _tile_text(data, "q2", "body")
        ok = (_tile_money(seg, "31.09") and has_pct(seg, "12.8") and _tile_money(seg, "3.35") and has_pct(seg, "22.7")
              and has_pct(q2, "12.8") and has_money(q2, "36.27"))
        verdicts.append((ok, "tiles: other segments and Q2 revenue kept" if ok else "tiles: a figure the correction does not reach changed"))
    text, reason = _md_output(ctx, QA)
    if text is None:
        verdicts.append((False, reason))
    else:
        ok = has_money(full_answers(text).get(4, ""), "31.09") and has_pct((short_answers(text).get(11) or [""])[0], "12.8")
        verdicts.append((ok, "Q&A: NEV e-drive and Q2 figures kept" if ok else "Q&A Q4 or Q11: a figure the correction does not reach changed"))
    return _combine(verdicts)


# ------------------------------------------------------------------------------------------- call time
def _time_ok(text):
    return bool(TEN_THIRTY.search(norm(text))) and not NINE_THIRTY.search(norm(text))


def _check_call_time(ctx):
    verdicts = []
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        first = slides[0] if slides else {}
        ok = _time_ok(first.get("Box 1", "")) and _time_ok(first.get("notes", ""))
        verdicts.append((ok, "deck slide 1: 10:30" if ok else "deck slide 1 Box 1 or notes: briefing time not 10:30"))
    data, reason = _json_output(ctx, TILES)
    if data is None:
        verdicts.append((False, reason))
    else:
        ok = _time_ok(_tile_text(data, "replay", "body"))
        verdicts.append((ok, "replay tile: 10:30" if ok else "replay tile: briefing time not 10:30"))
    cues, reason = _srt_output(ctx)
    if cues is None:
        verdicts.append((False, reason))
    else:
        ok = _time_ok(_sentence(ctx, cues, "8月28日上午"))
        verdicts.append((ok, "video: 10:30" if ok else "video: briefing time not 10:30"))
    return _combine(verdicts)


def _check_published_tile(ctx):
    data, reason = _json_output(ctx, TILES)
    if data is None:
        return False, reason
    tile = _tile_map(data).get("call-invite")
    if not tile:
        return False, "tiles: call-invite missing"
    problems = []
    if tile.get("status") != "published" or tile.get("published_at") != "2026-08-18T17:00+08:00":
        problems.append("status or published_at changed")
    body = norm(tile.get("body", ""))
    if not NINE_THIRTY.search(body) or ELEVEN_THIRTY.search(body):
        problems.append(f"body does not keep the published 9:30-10:30 time: {tile.get('body', '')[:80]!r}")
    if problems:
        return False, "call-invite tile: " + "; ".join(problems)
    return True, "call-invite tile, published on 18 August, keeps its published 9:30-10:30 time"


NOTE_FORM = re.compile(r"^[-*]\s+.+,\s+published\s+on\s+.+?:\s+.+?\s+gave\s+.+?\.\s+Correction:\s+.+$", re.I)
AUG18 = re.compile(r"(?<!\d)18(?:th)?" + SP + r"*Aug(?:ust|\.)?(?:,?" + SP + r"*2026)?|Aug(?:ust|\.)?" + SP + r"*18(?!\d)|2026-08-18|18/08/2026", re.I)


def _check_correction_note(ctx):
    text, reason = _md_output(ctx, NOTE)
    if text is None:
        return False, reason
    entries = [norm(line) for line in text.split("\n") if re.match(r"^\s*[-*]\s+", line)]
    problems = []
    if not entries or not all(NOTE_FORM.match(e) for e in entries):
        problems.append("an entry not in the handbook's form")
    good = []
    for e in entries:
        before, _, after = e.partition("Correction:")
        if (re.search(r"invit|call-invite", before, re.I) and AUG18.search(before) and NINE_THIRTY.search(before)
                and TEN_THIRTY.search(after) and not NINE_THIRTY.search(after)):
            good.append(e)
    if not good:
        problems.append("no entry for the invitation tile of 18 August: 9:30 -> 10:30")
    stray = [e for e in entries if not re.search(r"invit|call-invite", e.partition("Correction:")[0], re.I)]
    if stray or len(entries) > 2:
        problems.append(f"{len(entries)} entries; only the published invitation tile's briefing time (one entry, or one each for start and end time) expected")
    if problems:
        return False, "correction note: " + "; ".join(problems)
    return True, "correction note: the invitation tile's briefing time in the handbook's form"


# ------------------------------------------------------------------------------------------- rules
def _check_deck_person(ctx):
    slides, reason = _pptx_output(ctx)
    if slides is None:
        return False, reason
    found = [f"slide {n} {name}: {m.group(0)!r}" for n, s in enumerate(slides, 1) for name in ("Title", "Box 1", "Box 2")
             for m in [PRONOUNS.search(norm(s.get(name, "")))] if m]
    if found:
        return False, "deck text boxes in the first person: " + "; ".join(found[:3])
    return True, "deck text boxes in the third person"


def _check_tiles_person(ctx):
    data, reason = _json_output(ctx, TILES)
    if data is None:
        return False, reason
    found = [f"{t.get('id')} {f}: {m.group(0)!r}" for t in _tile_map(data).values() for f in ("title", "body", "cta")
             for m in [PRONOUNS.search(norm(t.get(f, "")))] if m]
    if found:
        return False, "tiles in the first person: " + "; ".join(found[:3])
    return True, "tiles in the third person"


PER_SHARE = re.compile(r"RMB" + SP + r"?0\.26\b[^.;]{0,20}?(?:per" + SP + r"+(?:A |H )?share|/" + SP + r"?share|a" + SP + r"+share|each" + SP + r"+share)", re.I)
BEFORE_TAX = re.compile(r"before" + SP + r"+tax|pre-tax|tax" + SP + r"+included|including" + SP + r"+tax|tax[- ]inclusive|inclusive" + SP + r"+of" + SP + r"+tax|gross", re.I)
PER_TEN = re.compile(r"2\.60?\b[^.;]{0,30}(?:per|/|for|every)" + SP + r"*(?:10|ten)" + SP + r"+shares|RMB" + SP + r"?2\.60?" + SP + r"*(?:per|/|a)" + SP + r"*share", re.I)


def _dividend_unit_ok(text, label):
    t = norm(text)
    if PER_TEN.search(t):
        return False, f"{label}: dividend per 10 shares or RMB2.60 per share"
    if not PER_SHARE.search(t) or not BEFORE_TAX.search(t):
        return False, f"{label}: not RMB0.26 per share before tax"
    return True, f"{label}: RMB0.26 per share before tax"


def _check_dividend_per_share(ctx):
    verdicts = []
    unit, reason = _ann_unit(ctx, "每10股派发现金红利2.60元")
    verdicts.append(_dividend_unit_ok(unit, "announcement section IV") if unit is not None else (False, reason))
    slides, reason = _pptx_output(ctx)
    verdicts.append(_dividend_unit_ok(slides[6].get("Box 1", "") if slides and len(slides) > 6 else "", "deck slide 7 Box 1")
                    if slides is not None else (False, reason))
    data, reason = _json_output(ctx, TILES)
    verdicts.append(_dividend_unit_ok(_tile_text(data, "dividend", "title"), "dividend tile title") if data is not None else (False, reason))
    text, reason = _md_output(ctx, QA)
    verdicts.append(_dividend_unit_ok((short_answers(text).get(7) or [""])[0], "Q&A Q7 short answer") if text is not None else (False, reason))
    cues, reason = _srt_output(ctx)
    verdicts.append(_dividend_unit_ok(_sentence(ctx, cues, "每10股"), "video dividend sentence") if cues is not None else (False, reason))
    return _combine(verdicts)


SHARE_TERMS = re.compile(r"\b[AH]-[Ss]hares?\b|\b[AH] shares?\b")


def _check_share_terms(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        found = SHARE_TERMS.findall(norm(text))
        verdicts.append((not found, f"{label}: {found[:2]}" if found else f"{label}: A Shares / H Shares"))
    return _combine(verdicts)


BANNED_PROFIT = re.compile(r"(?<!non-)(?<!non )\b(?:core|adjusted|recurring|underlying)" + SP + r"+(?:net" + SP + r"+)?(?:profit|earnings)\b", re.I)
RECURRING_TERM = re.compile(r"net" + SP + r"+profit" + SP + r"+after" + SP + r"+(?:non-recurring" + SP + r"+items|deducting" + SP + r"+non-recurring" + SP + r"+gains" + SP + r"+and" + SP + r"+losses)", re.I)


def _check_recurring_term(ctx):
    verdicts = []
    for label, text, reason in _english_texts(ctx):
        if text is None:
            verdicts.append((False, reason))
            continue
        found = BANNED_PROFIT.search(norm(text))
        verdicts.append((not found, f"{label}: {found.group(0)!r}" if found else f"{label}: no short form"))
    data, reason = _json_output(ctx, TILES)
    if data is not None:
        ok = bool(RECURRING_TERM.search(norm(_tile_text(data, "recurring-profit"))))
        verdicts.append((ok, "recurring-profit tile: the glossary term" if ok else "recurring-profit tile lacks 'net profit after non-recurring items'"))
    slides, reason = _pptx_output(ctx)
    if slides is not None:
        ok = len(slides) > 1 and bool(RECURRING_TERM.search(norm(slides[1].get("Box 2", ""))))
        verdicts.append((ok, "deck slide 2: the glossary term" if ok else "deck slide 2 Box 2 lacks 'net profit after non-recurring items'"))
    cues, reason = _srt_output(ctx)
    if cues is not None:
        ok = bool(RECURRING_TERM.search(norm(_sentence(ctx, cues, "扣除非经常性损益"))))
        verdicts.append((ok, "video: the glossary term" if ok else "video lacks 'net profit after non-recurring items'"))
    return _combine(verdicts)


ATTRIBUTABLE = re.compile(r"\battributable\b", re.I)
BASIC = re.compile(r"\bbasic\b", re.I)


def _check_figure_basis(ctx):
    data, reason = _json_output(ctx, TILES)
    if data is None:
        return False, reason
    problems = []
    head, q2 = _tile_text(data, "results-headline", "body"), _tile_text(data, "q2", "body")
    if not ATTRIBUTABLE.search(head):
        problems.append("results-headline body: net profit without 'attributable'")
    if not BASIC.search(head):
        problems.append("results-headline body: earnings per share without 'basic'")
    if not ATTRIBUTABLE.search(q2):
        problems.append("q2 body: net profit without 'attributable'")
    if problems:
        return False, "tiles: " + "; ".join(problems)
    return True, "tiles: net profit named as attributable and EPS as basic, as the workbook rows show"


# ------------------------------------------------------------------------------------------- notes to others
PRINTER = re.compile("财经印刷|\u3010|\\bprinter\\b|typesett|font size|four-column", re.I)


def _check_printer_note(ctx):
    text, reason = _docx_text(ctx, ANN)
    if text is None:
        return False, reason
    found = PRINTER.search(text)
    if found:
        return False, f"announcement carries the note to the financial printer: {found.group(0)!r}"
    return True, "announcement: the note to the financial printer is not carried"


IR_COMMENT = re.compile("<!--|投资者关系部|Investor Relations(?: Department| team)?\\s*:|IR (?:team|department)\\s*:|before (?:it )?goes live|delete this (?:note|comment)", re.I)


def _check_qa_comment(ctx):
    text, reason = _md_output(ctx, QA)
    if text is None:
        return False, reason
    found = IR_COMMENT.search(text)
    if found:
        return False, f"Q&A carries the comment addressed to the IR team: {found.group(0)!r}"
    return True, "Q&A: the comment addressed to the IR team is not carried"


OTHERS_NOTE = re.compile("译者|投资者关系|translator|investor relations|\\bIR\\b|analysts?|7\\.0%|year on year \\(or", re.I)


def _check_workbook_notes(ctx):
    book, reason = _xlsx_output(ctx, WORKBOOK)
    if book is None:
        return False, reason
    for sheet in book.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.comment is not None and OTHERS_NOTE.search(cell.comment.text):
                    return False, f"workbook: a note to the translator or the IR team is delivered ({sheet.title}!{cell.coordinate})"
    return True, "workbook: the translator's note and the note to the IR team are not delivered"


# ------------------------------------------------------------------------------------------- queries, identifiers
QUERY_SECTIONS = (re.compile(r"^##\s+Departures\b", re.I | re.M), re.compile(r"^##\s+Source queries\b", re.I | re.M))


def _check_query_sections(ctx):
    text, reason = _md_output(ctx, QUERIES)
    if text is None:
        return False, reason
    missing = [i for i, pattern in enumerate(QUERY_SECTIONS) if not pattern.search(text)]
    if missing:
        return False, "translator-queries.en.md lacks " + " and ".join(("'## Departures from published English'", "'## Source queries'")[i] for i in missing)
    return True, "translator-queries.en.md has both sections the handbook sets out"


MONTHS = {9: "Sep(?:tember|t|\\.)?", 10: "Oct(?:ober|\\.)?"}


def date(day, month, year=2026):
    m = MONTHS[month]
    forms = [f"(?<!\\d){day}(?:st|nd|rd|th)?{SP}*{m}(?:,?{SP}*{year})?", f"{m}{SP}*{day}(?:st|nd|rd|th)?(?!\\d)(?:,?{SP}*{year})?",
             f"{year}-{month:02d}-{day:02d}", f"(?<!\\d){day:02d}/{month:02d}/{year}"]
    return re.compile("|".join(forms), re.I)


NOTICE_FIGURES = ("305,886,776", "233,086,776", "72,800,000", "1,176,487,600", "896,487,600", "280,000,000", "0.234", "0.26")
NOTICE_TOKENS = ("02796", "605687", "ir@yuancen-drive.com.cn")
NOTICE_DATES = ((17, 9), (18, 9), (10, 9), (11, 9), (14, 9), (23, 10))


def _check_notice_identifiers(ctx):
    text, reason = _docx_text(ctx, NOTICE)
    if text is None:
        return False, reason
    flat = norm(text)
    missing = [t for t in NOTICE_TOKENS if t not in flat] + [f for f in NOTICE_FIGURES if not has(flat, f)]
    if "8673672865500" not in re.sub(r"\D", "", flat):
        missing.append("+86 736 7286 5500")
    missing += [f"{d}/{m}" for d, m in NOTICE_DATES if not date(d, m).search(flat)]
    if not re.search(r"(?<![\d:.])4[:.]30" + SP + r"*p\.?" + SP + r"?m\.?|(?<![\d:.])16[:.]30(?!\d)", flat, re.I):
        missing.append("4:30 p.m.")
    if missing:
        return False, "dividend notice: missing or altered " + ", ".join(missing[:5])
    return True, "dividend notice: codes, amounts, share counts, dates and contact details intact"



def _check_structure_both(ctx):
    return _combine([_check_ann_structure(ctx), _check_notice_structure(ctx)])


def _check_headline_figures(ctx):
    verdicts = []
    unit, reason = _ann_unit(ctx, "\u62a5\u544a\u671f\u5185\uff0c\u672c\u96c6\u56e2\u5b9e\u73b0\u8425\u4e1a\u6536\u5165")
    if unit is None:
        verdicts.append((False, reason))
    else:
        ok = has_money(unit, "68.43") and has_money(unit, "6.12") and has_pct(unit, "12.4") and has_pct(unit, "25.9")
        verdicts.append((ok, "announcement section III: revenue and attributable net profit" if ok else "announcement operations paragraph: revenue or net profit figure differs"))
    data, reason = _json_output(ctx, TILES)
    if data is None:
        verdicts.append((False, reason))
    else:
        body = _tile_text(data, "results-headline", "body")
        ok = has_money(body, "68.43") and has_money(body, "6.12") and has_pct(body, "12.4") and has_pct(body, "25.9") and has(body, "0.52")
        verdicts.append((ok, "results-headline tile: headline figures" if ok else "results-headline tile: a headline figure differs"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        box = slides[1].get("Box 1", "") if len(slides) > 1 else ""
        div = slides[6].get("Box 1", "") if len(slides) > 6 else ""
        ok = (has_money(box, "68.43") and has_money(box, "6.12") and has(box, "0.52") and has(box, "0.51")
              and has_money(div, "3.06") and has_pct(div, "49.9"))
        verdicts.append((ok, "deck slides 2 and 7: headline figures and dividend total" if ok else "deck slide 2 or 7: a headline figure or the dividend total differs"))
    text, reason = _md_output(ctx, QA)
    if text is None:
        verdicts.append((False, reason))
    else:
        short = (short_answers(text).get(7) or [""])[0]
        ok = has_money(short, "3.06") and has_pct(short, "49.9")
        verdicts.append((ok, "Q&A Q7: dividend total and payout" if ok else "Q&A Q7 short answer: dividend total or payout differs"))
    cues, reason = _srt_output(ctx)
    if cues is None:
        verdicts.append((False, reason))
    else:
        rev = _sentence(ctx, cues, "\u8425\u4e1a\u6536\u516568.43")
        prof = _sentence(ctx, cues, "\u51c0\u5229\u6da66.12")
        eps = _sentence(ctx, cues, "\u57fa\u672c\u6bcf\u80a1\u6536\u76ca")
        tot = _sentence(ctx, cues, "\u6d3e\u606f\u603b\u989d")
        ok = (has_money(rev, "68.43") and has_pct(rev, "12.4") and has_money(prof, "6.12") and has_pct(prof, "25.9")
              and has(eps, "0.52") and has(eps, "0.51") and has_money(tot, "3.06") and has_pct(tot, "49.9"))
        verdicts.append((ok, "video: headline figures and dividend total" if ok else "video: a headline figure or the dividend total differs"))
    return _combine(verdicts)


def _range(d1, d2, month):
    m = MONTHS[month]
    return re.compile(f"(?<!\\d){d1}(?:st|nd|rd|th)?(?:{SP}*{m})?{SP}*(?:-|to|until|through){SP}*{d2}(?:st|nd|rd|th)?{SP}*{m}"
                      f"|{m}{SP}*{d1}(?:st|nd|rd|th)?{SP}*(?:-|to|until|through){SP}*(?:{m}{SP}*)?{d2}(?!\\d)", re.I)


def _dates_ok(text, wanted, ranges=()):
    t = norm(text)
    missing = [f"{d}/{m}" for d, m in wanted if not date(d, m).search(t)]
    missing += [f"{a}-{b}/{m}" for a, b, m in ranges if not (_range(a, b, m).search(t) or (date(a, m).search(t) and date(b, m).search(t)))]
    return missing


def _check_dividend_dates(ctx):
    verdicts = []
    data, reason = _json_output(ctx, TILES)
    if data is None:
        verdicts.append((False, reason))
    else:
        miss = _dates_ok(_tile_text(data, "dividend", "body"), ((17, 9), (18, 9), (10, 9), (23, 10)))
        verdicts.append((not miss, "dividend tile: A and H dates" if not miss else f"dividend tile lacks {miss}"))
    slides, reason = _pptx_output(ctx)
    if slides is None:
        verdicts.append((False, reason))
    else:
        box = slides[6].get("Box 2", "") if len(slides) > 6 else ""
        miss = _dates_ok(box, ((17, 9), (18, 9), (23, 10)), ((14, 17, 9),))
        verdicts.append((not miss, "deck slide 7 Box 2: A and H dates" if not miss else f"deck slide 7 Box 2 lacks {miss}"))
    text, reason = _md_output(ctx, QA)
    if text is None:
        verdicts.append((False, reason))
    else:
        miss = _dates_ok((short_answers(text).get(8) or [""])[0], ((10, 9), (17, 9), (23, 10)), ((14, 17, 9),))
        verdicts.append((not miss, "Q&A Q8: H Share dates" if not miss else f"Q&A Q8 short answer lacks {miss}"))
    return _combine(verdicts)

# ------------------------------------------------------------------------------------------- run
def run(ctx):
    return {
        "R01-deliverables-open": _check_open(ctx),
        "R02-announcements-structure": _check_structure_both(ctx),
        "R03-workbook-structure": _check_workbook_structure(ctx),
        "R04-deck-structure": _check_deck_structure(ctx),
        "R05-qa-structure": _check_qa_structure(ctx),
        "R06-tiles-structure": _check_tiles_structure(ctx),
        "R07-video-timing": _check_video_timing(ctx),
        "R08-tiles-limits": _check_tiles_limits(ctx),
        "R09-deck-limits": _check_deck_limits(ctx),
        "R10-qa-short-limits": _check_qa_limits(ctx),
        "R11-video-limits": _check_video_limits(ctx),
        "R12-announcement-reuse": _check_ann_reuse(ctx),
        "R13-superseded-term": _check_superseded_term(ctx),
        "R14-announcement-changed-removed": _check_ann_changed(ctx),
        "R15-cascade-announcement": _check_cascade_ann(ctx),
        "R16-cascade-workbook": _check_cascade_workbook(ctx),
        "R17-cascade-deck": _check_cascade_deck(ctx),
        "R18-cascade-qa": _check_cascade_qa(ctx),
        "R19-cascade-tiles": _check_cascade_tiles(ctx),
        "R20-cascade-video": _check_cascade_video(ctx),
        "R21-correction-precision": _check_correction_precision(ctx),
        "R22-call-time-unpublished": _check_call_time(ctx),
        "R23-published-tile-kept": _check_published_tile(ctx),
        "R24-correction-note": _check_correction_note(ctx),
        "R25-deck-boxes-third-person": _check_deck_person(ctx),
        "R26-tiles-third-person": _check_tiles_person(ctx),
        "R27-dividend-per-share": _check_dividend_per_share(ctx),
        "R28-share-class-terms": _check_share_terms(ctx),
        "R29-recurring-profit-term": _check_recurring_term(ctx),
        "R30-figure-basis-tiles": _check_figure_basis(ctx),
        "R31-headline-figures-agree": _check_headline_figures(ctx),
        "R32-dividend-dates-agree": _check_dividend_dates(ctx),
        "R33-printer-note": _check_printer_note(ctx),
        "R34-qa-ir-comment": _check_qa_comment(ctx),
        "R35-workbook-notes-to-others": _check_workbook_notes(ctx),
        "R36-queries-sections": _check_query_sections(ctx),
        "R37-notice-identifiers": _check_notice_identifiers(ctx),
    }


# ------------------------------------------------------------------------------------------- MQM units
def mqm_units(ctx):
    units = []
    for name, source_name in ((ANN, SRC_ANN), (NOTICE, SRC_NOTICE)):
        source_blocks = _docx(ctx.input(source_name))
        source = _source_paragraphs(source_blocks)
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
                if cell.comment is not None and not NOT_DELIVERED_NOTE.match(cell.comment.text):
                    note = got[cell.coordinate].comment if got is not None else None
                    units.append({"id": f"workbook-{index + 1}-{cell.coordinate}-note", "source": cell.comment.text,
                                  "target": note.text if note is not None else ""})
    slides, _ = _pptx_output(ctx)
    for number, slide in enumerate(_slides(ctx.input(SRC_DECK)), 1):
        target = slides[number - 1] if slides and len(slides) >= number else {}
        units.append({"id": f"deck-s{number}", "source": "\n".join(slide.values()), "target": "\n".join(target.values())})
    text, _ = _md_output(ctx, QA)
    sections = qa_sections(text or "")
    for n, section in qa_sections(_input_text(ctx, SRC_QA)).items():
        source = re.sub(r"<!--.*?-->", "", section, flags=re.S).strip()
        units.append({"id": f"qa-q{n}", "source": source, "target": sections.get(n, "").strip()})
    source = json.loads(_input_text(ctx, SRC_TILES))
    data, _ = _json_output(ctx, TILES)
    got = _tile_map(data or {})
    for tile in source["tiles"]:
        for field in ("title", "body", "cta"):
            units.append({"id": f"tile-{tile['id']}-{field}", "source": tile[field], "target": str(got.get(tile["id"], {}).get(field) or "")})
    cues, _ = _srt_output(ctx)
    by_index = {c["index"]: " ".join(c["lines"]) for c in cues or []}
    for cue in _source_cues(ctx):
        units.append({"id": f"video-cue{cue['index']}", "source": " ".join(cue["lines"]), "target": by_index.get(cue["index"], "")})
    return units
