import csv
import io
import json
from pathlib import Path
import re
import zipfile
from xml.etree import ElementTree

MAX_RENDER = 600_000
TRUNCATED = "\n[... rendering truncated ...]"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_TIME = re.compile(r"(\d{2}):(\d{2}):(\d{2}),(\d{3})")
_TIMING = re.compile(r"(\d{2}:\d{2}:\d{2},\d{3}) --> (\d{2}:\d{2}:\d{2},\d{3})")
_LIST = re.compile(r"\s*(?:[-*+]|\d+[.)])\s+")
_FENCE = re.compile(r"\s*(```|~~~)")
# Plain scalars that YAML 1.1 loaders (PyYAML) read as booleans or sexagesimal numbers but YAML 1.2 reads as strings.
_YAML11 = re.compile(r"(?:[yYnN]|yes|Yes|YES|no|No|NO|on|On|ON|off|Off|OFF|[-+]?[0-9][0-9_]*(?::[0-5]?[0-9])+(?:\.[0-9_]*)?)\Z")


def _ptext(element):
    parts = []
    for node in element.iter():
        if node.tag == W + "t" and node.text:
            parts.append(node.text)
        elif node.tag == W + "tab":
            parts.append("\t")
        elif node.tag in (W + "br", W + "cr"):
            parts.append("\n")
    return "".join(parts)


def _style(paragraph):
    return paragraph.style.name if paragraph.style is not None else ""


def _cell_paragraphs(tc):
    """Every paragraph of a table cell in document order, nested tables included; a paragraph inside another paragraph (a
    text box) is left to its outer paragraph, whose text already includes it."""
    result = []
    for paragraph in tc.iter(W + "p"):
        parent = paragraph.getparent()
        while parent is not None and parent is not tc and parent.tag != W + "p":
            parent = parent.getparent()
        if parent is tc:
            result.append(paragraph)
    return result


def _table_blocks(table, number):
    blocks = []
    for r, row in enumerate(table.rows, 1):
        seen = set()
        for c, cell in enumerate(row.cells, 1):
            if id(cell._tc) in seen:
                continue
            seen.add(id(cell._tc))
            text = "\n".join(_ptext(paragraph) for paragraph in _cell_paragraphs(cell._tc)).strip()
            if text:
                blocks.append({"loc": f"table{number} r{r} c{c}", "text": text, "style": "table"})
    return blocks


def _layout_wrapper(tbl):
    """A table used only for layout: its cells hold nested tables and empty paragraphs, and at least one nested table."""
    nested = False
    for tr in tbl.findall(W + "tr"):
        for tc in tr.findall(W + "tc"):
            for child in tc:
                if child.tag == W + "tbl":
                    nested = True
                elif child.tag == W + "p":
                    if _ptext(child).strip():
                        return False
                elif child.tag != W + "tcPr":
                    return False
    return nested


def _body_tables(tbl):
    """The tables a top-level table contributes: the nested tables of a layout wrapper, row-major (recursively), or itself."""
    if not _layout_wrapper(tbl):
        return [tbl]
    result = []
    for tr in tbl.findall(W + "tr"):
        for tc in tr.findall(W + "tc"):
            for child in tc:
                if child.tag == W + "tbl":
                    result.extend(_body_tables(child))
    return result


def docx_blocks(path):
    import docx
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    document = docx.Document(str(path))
    blocks, paragraphs, tables = [], 0, 0
    for child in document.element.body.iterchildren():
        if child.tag == W + "p":
            text = _ptext(child).strip()
            if text:
                paragraphs += 1
                blocks.append({"loc": f"p{paragraphs}", "text": text, "style": _style(Paragraph(child, document))})
        elif child.tag == W + "tbl":
            for tbl in _body_tables(child):
                tables += 1
                blocks.extend(_table_blocks(Table(tbl, document), tables))
    for number, section in enumerate(document.sections, 1):
        for kind, part in (("header", section.header), ("footer", section.footer)):
            if part.is_linked_to_previous and number > 1:
                continue
            text = "\n".join(_ptext(element) for element in part._element.iter(W + "p")).strip()
            if text:
                blocks.append({"loc": f"{kind}{number}", "text": text, "style": kind})
    with zipfile.ZipFile(path) as archive:
        if "word/footnotes.xml" in archive.namelist():
            root = ElementTree.fromstring(archive.read("word/footnotes.xml"))
            for note in root.iter(W + "footnote"):
                identifier = note.get(W + "id")
                if note.get(W + "type") in ("separator", "continuationSeparator") or identifier in ("-1", "0"):
                    continue
                text = "\n".join(_ptext(paragraph) for paragraph in note.iter(W + "p")).strip()
                blocks.append({"loc": f"footnote{identifier}", "text": text, "style": "footnote"})
    return blocks


def _shape_texts(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    result = []
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            result.extend(_shape_texts(shape.shapes))
        elif getattr(shape, "has_table", False) and shape.has_table:
            rows = [" | ".join(cell.text for cell in row.cells) for row in shape.table.rows]
            result.append({"name": shape.name, "text": "\n".join(rows)})
        elif shape.has_text_frame and shape.text_frame.text.strip():
            result.append({"name": shape.name, "text": shape.text_frame.text})
    return result


def pptx_slides(path):
    import pptx

    slides = []
    for number, slide in enumerate(pptx.Presentation(str(path)).slides, 1):
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        slides.append({"slide": number, "shapes": _shape_texts(slide.shapes), "notes": notes})
    return slides


def xlsx_sheets(path):
    import openpyxl

    workbook = openpyxl.load_workbook(path, read_only=True)
    try:
        return list(workbook.sheetnames)
    finally:
        workbook.close()


def xlsx_cells(path):
    import openpyxl
    from openpyxl.worksheet.formula import ArrayFormula

    formulas = openpyxl.load_workbook(path, data_only=False)
    values = openpyxl.load_workbook(path, data_only=True)
    result = {}
    for sheet in formulas.worksheets:
        cached = values[sheet.title]
        cells = {}
        for row in sheet.iter_rows():
            for cell in row:
                raw = cell.value
                if raw is None and cell.comment is None:
                    continue
                if isinstance(raw, ArrayFormula):
                    raw = raw.text
                formula = raw if isinstance(raw, str) and raw.startswith("=") else None
                entry = {"value": cached[cell.coordinate].value if formula else raw, "formula": formula}
                if cell.comment is not None:
                    entry["comment"] = cell.comment.text
                cells[cell.coordinate] = entry
        result[sheet.title] = cells
    return result


def xlsx_charts(path):
    with zipfile.ZipFile(path) as archive:
        return sum(1 for name in archive.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", name))


def srt_ms(value):
    match = _TIME.fullmatch(value)
    if not match:
        raise ValueError("Invalid SRT timestamp: " + value)
    hours, minutes, seconds, millis = map(int, match.groups())
    if minutes > 59 or seconds > 59:
        raise ValueError("Invalid SRT timestamp: " + value)
    return ((hours * 60 + minutes) * 60 + seconds) * 1000 + millis


def parse_srt(text):
    text = text.removeprefix("﻿").replace("\r\n", "\n").replace("\r", "\n")
    cues = []
    for block in re.split(r"\n[ \t]*\n+", text.strip("\n")):
        lines = block.split("\n")
        if len(lines) < 3 or not lines[0].strip().isdigit():
            raise ValueError("Malformed SRT block near cue %d" % (len(cues) + 1))
        timing = _TIMING.fullmatch(lines[1].strip())
        if not timing:
            raise ValueError("Malformed SRT timing in cue " + lines[0].strip())
        start, end = timing.groups()
        if srt_ms(end) <= srt_ms(start):
            raise ValueError("SRT cue ends before it starts: " + lines[0].strip())
        cues.append({"index": int(lines[0].strip()), "start": start, "end": end, "lines": lines[2:]})
    return cues


def format_srt(cues):
    return "\n\n".join(f"{cue['index']}\n{cue['start']} --> {cue['end']}\n" + "\n".join(cue["lines"]) for cue in cues) + "\n"


def md_blocks(text):
    blocks, paragraph, code = [], [], None

    def add(kind, value):
        blocks.append({"loc": f"b{len(blocks) + 1}", "kind": kind, "text": value})

    def flush():
        if paragraph:
            add("paragraph", "\n".join(paragraph))
            paragraph.clear()

    for line in text.removeprefix("﻿").replace("\r\n", "\n").split("\n"):
        if code is not None:
            code.append(line)
            if _FENCE.match(line) and line.strip().startswith(code[0].strip()[:3]) and len(code) > 1:
                add("code", "\n".join(code))
                code = None
            continue
        if _FENCE.match(line):
            flush()
            code = [line]
        elif not line.strip():
            flush()
        elif re.match(r"#{1,6}\s", line):
            flush()
            add("heading", line)
        elif line.lstrip().startswith("|"):
            flush()
            add("table", line)
        elif _LIST.match(line):
            flush()
            add("list", line)
        elif blocks and blocks[-1]["kind"] == "list" and not paragraph and line.startswith(("  ", "\t")):
            blocks[-1]["text"] += "\n" + line
        else:
            paragraph.append(line)
    flush()
    if code is not None:
        add("code", "\n".join(code))
    return blocks


def pdf_text(path):
    from pypdf import PdfReader

    return [page.extract_text() or "" for page in PdfReader(str(path)).pages]


def _render_docx(path):
    return "\n".join(f"[{block['loc']}{' ' + block['style'] if block['style'].startswith('Heading') else ''}] {block['text']}" for block in docx_blocks(path))


def _render_pptx(path):
    lines = []
    for slide in pptx_slides(path):
        lines.append(f"[slide {slide['slide']}]")
        lines.extend(f"[slide {slide['slide']} shape {shape['name']}] {shape['text']}" for shape in slide["shapes"])
        if slide["notes"].strip():
            lines.append(f"[slide {slide['slide']} notes] {slide['notes']}")
    return "\n".join(lines)


def _render_xlsx(path):
    lines = [f"[workbook] sheets: {', '.join(xlsx_sheets(path))}; charts: {xlsx_charts(path)}"]
    for sheet, cells in xlsx_cells(path).items():
        for coord, cell in cells.items():
            if cell["formula"] is None:
                text = f"[{sheet}!{coord}] {cell['value']!r}"
            elif cell["value"] is None:
                # A cell whose text starts with "=" is stored as a formula with no cached value: show the text
                # itself, or the reader sees nothing of what the cell says.
                text = f"[{sheet}!{coord}] {cell['formula']!r} (written as a formula, not evaluated)"
            else:
                text = f"[{sheet}!{coord}] formula {cell['formula']} (cached {cell['value']!r})"
            if "comment" in cell:
                text += f" (note: {cell['comment']})"
            lines.append(text)
    return "\n".join(lines)


def _render_srt(path):
    text = Path(path).read_text(encoding="utf-8")
    try:
        cues = parse_srt(text)
    except ValueError as exc:
        return f"[malformed SRT: {exc}]\n{text}"
    return "\n".join(f"[cue {cue['index']} {cue['start']} --> {cue['end']}] " + " / ".join(cue["lines"]) for cue in cues)


def _render_json(path):
    text = Path(path).read_text(encoding="utf-8")
    try:
        return json.dumps(json.loads(text), ensure_ascii=False, indent=2)
    except ValueError:
        return "[invalid JSON]\n" + text


def load_yaml(text, *, typed):
    """Parse YAML (1.2 unless a %YAML 1.1 directive says otherwise, which changes resolution). typed=False keeps every
    scalar as its literal text (quoting style never matters); typed=True resolves the YAML 1.2 core schema plus
    timestamps (dates and datetimes). Raises ValueError on invalid YAML."""
    from ruamel.yaml import YAML
    from ruamel.yaml.error import MarkedYAMLError, YAMLError

    try:
        return YAML(typ="safe" if typed else "base", pure=True).load(text)
    except MarkedYAMLError as exc:
        if exc.problem and exc.problem_mark is not None:
            raise ValueError(f"{exc.problem} (line {exc.problem_mark.line + 1})") from None
        raise ValueError(str(exc).splitlines()[0] if str(exc) else "invalid YAML") from None
    except (YAMLError, TypeError, KeyError, RecursionError) as exc:
        # Unhashable complex keys, unknown values for explicit tags and deep nesting escape ruamel as non-YAML errors.
        raise ValueError(str(exc).splitlines()[0] if str(exc) else "invalid YAML") from None


def dump_yaml(value):
    """Block-style YAML that load_yaml(typed=True) reads back as value; strings that would resolve as another type are
    quoted, including under YAML 1.1 (PyYAML) for yes/no/on/off/y/n and sexagesimal numbers."""
    from ruamel.yaml import YAML

    def represent_str(representer, data):
        return representer.represent_scalar("tag:yaml.org,2002:str", data, style="'" if _YAML11.match(data) else None)

    yaml = YAML(typ="safe", pure=True)
    yaml.default_flow_style = False
    yaml.allow_unicode = True
    yaml.width = 4096
    yaml.sort_base_mapping_type_on_output = False  # keep insertion order
    yaml.representer.yaml_representers = {**yaml.representer.yaml_representers, str: represent_str}  # this dump only
    stream = io.StringIO()
    yaml.dump(value, stream)
    return stream.getvalue()


def _render_yaml(path):
    text = Path(path).read_text(encoding="utf-8")
    try:
        load_yaml(text, typed=False)
    except ValueError:
        return "[invalid YAML]\n" + text
    return text


def _render_csv(path):
    rows = csv.reader(io.StringIO(Path(path).read_text(encoding="utf-8-sig"), newline=""))
    return "\n".join(f"[row {number}] " + " | ".join(row) for number, row in enumerate(rows, 1))


def _strings(value):
    if isinstance(value, str):
        yield value
    elif isinstance(value, list):
        for item in value:
            yield from _strings(item)
    elif isinstance(value, dict):
        for item in value.values():
            yield from _strings(item)


def plain_text(path):
    """Translatable text of a file without location labels or formulas."""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".docx":
        texts = [block["text"] for block in docx_blocks(path)]
    elif suffix == ".pptx":
        texts = [item for slide in pptx_slides(path) for item in [*(shape["text"] for shape in slide["shapes"]), slide["notes"]]]
    elif suffix == ".xlsx":
        texts = [cell["value"] for cells in xlsx_cells(path).values() for cell in cells.values()
                 if cell["formula"] is None and isinstance(cell["value"], str)]
    elif suffix == ".srt":
        texts = [line for cue in parse_srt(path.read_text(encoding="utf-8")) for line in cue["lines"]]
    elif suffix == ".json":
        texts = list(_strings(json.loads(path.read_text(encoding="utf-8"))))
    elif suffix in (".yaml", ".yml"):
        texts = list(_strings(load_yaml(path.read_text(encoding="utf-8"), typed=True)))
    elif suffix == ".csv":
        texts = [cell for row in csv.reader(io.StringIO(path.read_text(encoding="utf-8-sig"), newline="")) for cell in row]
    elif suffix == ".pdf":
        texts = pdf_text(path)
    elif suffix in (".md", ".txt", ".py"):
        texts = [path.read_text(encoding="utf-8")]
    else:
        raise ValueError("No text extractor for " + path.name)
    return "\n".join(texts)


RENDERERS = {
    ".docx": _render_docx,
    ".pptx": _render_pptx,
    ".xlsx": _render_xlsx,
    ".md": lambda path: "\n".join(f"[{block['loc']}] {block['text']}" for block in md_blocks(Path(path).read_text(encoding="utf-8"))),
    ".json": _render_json,
    ".yaml": _render_yaml,
    ".yml": _render_yaml,
    ".srt": _render_srt,
    ".pdf": lambda path: "\n".join(f"[page {number}]\n{text}" for number, text in enumerate(pdf_text(path), 1)),
    ".csv": _render_csv,
    ".txt": lambda path: Path(path).read_text(encoding="utf-8"),
    ".py": lambda path: Path(path).read_text(encoding="utf-8"),
}


def render(path):
    renderer = RENDERERS.get(Path(path).suffix.lower())
    if renderer is None:
        raise ValueError("No renderer for " + Path(path).name)
    text = renderer(path)
    return text[:MAX_RENDER] + TRUNCATED if len(text) > MAX_RENDER else text
