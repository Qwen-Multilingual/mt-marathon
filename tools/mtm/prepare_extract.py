"""Reconstruct the pilot references in memory from the registered source editions."""
import hashlib
import io
import re
from html.parser import HTMLParser


BINARY_SHA256 = {
    "A10.20": "fb4c1fdc11f7ed9bb6153ba281d72f3801d7774a11beb65e21c2c4aee2250185",
    "A37.19": "2ceadc064ff390d8b53cbf5f24cdf7757ec0794c77639d09f46a7b243bd9e540",
    "A45.23": "cf8cdf9af698712add00bb769963318910776fe45e449e27704105dd484e8981",
    "A52.26": "fa205773a2ef5fcffeeb986e2e237a744526c76cb66a31c673896b0415f22396",
    "A52.27": "e1bf07cfa9f63e1375c073de3d1ea6c57daffc39a92912cf130d2d8290bfaa22",
}
PDF_RANGES = {
    "A10.20": [
        [(3, 20, 180)],
        [(4, 64, 70), (4, 226, 239), (4, 271, 327), (4, 715, 722), (4, 734, 756), (4, 779, 786),
         (4, 800, 822), (5, 1, 9), (5, 26, 67), (5, 86, 107)],
        [(9, 791, 802), (10, 318, 564)],
        [(10, 1115, 1375)],
        [(19, 2, 5), (19, 12, 45), (19, 47, 77), (19, 528, 544), (19, 546, 553)],
    ],
    "A37.19": [
        [(809, 131, 220)],
        [(809, 220, 415), (810, 3, 124)],
        [(811, 377, 504), (812, 3, 128)],
    ],
    "A45.23": [
        [(190, 6, 16), (190, 324, 595)],
        [(191, 107, 595), (192, 500, 863), (193, 25, 27)],
        [(436, 6, 22), (437, 67, 197), (437, 598, 661)],
        [(438, 186, 300)],
        [(446, 6, 32), (446, 103, 488)],
    ],
    "A52.26": [
        [(552, 16, 29), (552, 199, 370)],
        [(559, 3, 17), (559, 18, 227)],
        [(559, 227, 470)],
        [(559, 470, 809)],
    ],
}
SLOT = re.compile(r"\{([1-9][0-9]*)\}")
SUNSCREEN_BODY = (703, "0db4c840f34dd4922842ded461ba44c988fbee2b24b8df5b07de22d87fde249b")


def digest(data):
    return hashlib.sha256(data).hexdigest()


def pdf_sections(key, raw):
    from pypdf import PdfReader

    reader = PdfReader(io.BytesIO(raw))
    pages = {}
    sections = []
    for ranges in PDF_RANGES[key]:
        parts = []
        for page, start, stop in ranges:
            if page not in pages:
                pages[page] = "".join(reader.pages[page - 1].extract_text().split())
            parts.append(pages[page][start:stop])
        sections.append("".join(parts))
    if key == "A10.20":
        sections[4] = sections[4].replace("104Nm3", "10⁴Nm³")
    if key == "A52.26":
        sections[0] = sections[0].replace(",", "，")
    return sections


def sunscreen_sections(text):
    return [text[17:261], text[261:470]]


def docx_sections(raw):
    from docx import Document

    document = Document(io.BytesIO(raw))
    text = "".join("".join(paragraph.text.split()) for paragraph in document.paragraphs)
    return sunscreen_sections(text)


class PageText(HTMLParser):
    def __init__(self):
        super().__init__()
        self.ignored = None
        self.parts = []

    def handle_starttag(self, tag, attrs):
        if self.ignored is None and tag in ("head", "script", "style", "noscript"):
            self.ignored = tag

    def handle_endtag(self, tag):
        if tag == self.ignored:
            self.ignored = None

    def handle_data(self, data):
        if self.ignored is None:
            self.parts.append("".join(data.split()))


def html_sections(item, text):
    key = item["id"]
    if len(text) > 120000:
        raise ValueError("unexpected HTML text length")
    if key == "A52.27":
        length, checksum = SUNSCREEN_BODY
        for start in range(len(text) - length + 1):
            body = text[start:start + length]
            if digest(body.encode()) == checksum:
                return sunscreen_sections(body)
        raise ValueError("complete sunscreen attachment text does not match the DOCX edition")
    sections = []
    cursor = 0
    for number, section in enumerate(item["sections"], 1):
        length = section["characters"]
        if key == "A52.24" and number == 4:
            start = text.find("第二十条", cursor)
            rest = text.find("（三）", start)
            if min(start, rest) < 0:
                raise ValueError(f"missing article in section {number}")
            sections.append(text[start:start + 15] + text[rest:rest + length - 15])
            cursor = rest + length - 15
            continue
        for start in range(cursor, len(text) - length + 1):
            part = text[start:start + length]
            if digest(part.encode()) == section["sha256"]:
                sections.append(part)
                cursor = start + length
                break
        else:
            raise ValueError(f"no matching HTML passage for section {number}")
    return sections


def render(section, text):
    position = 0

    def take(match):
        nonlocal position
        start = position
        position += int(match.group(1))
        return text[start:position]

    formatted = SLOT.sub(take, section["layout"])
    if position != len(text):
        raise ValueError("invalid layout length")
    return formatted


def reconstruct(item, raw, *, alternate_html=False):
    key = item["id"]
    if alternate_html and key not in ("A52.25", "A52.27"):
        raise ValueError("unregistered HTML conversion")
    if not alternate_html and key in BINARY_SHA256 and digest(raw) != BINARY_SHA256[key]:
        raise ValueError("source SHA-256 mismatch; wrong or changed binary edition")
    try:
        if key in PDF_RANGES:
            parts = pdf_sections(key, raw)
        elif key == "A52.27" and not alternate_html:
            parts = docx_sections(raw)
        else:
            encoding = "gb18030" if key == "A52.25" and not alternate_html else "utf-8-sig"
            parser = PageText()
            parser.feed(raw.decode(encoding))
            parser.close()
            parts = html_sections(item, "".join(parser.parts))
    except ImportError:
        raise ValueError("missing parser dependency; install tools/mtm/requirements.txt") from None
    except UnicodeError:
        raise ValueError("unexpected document encoding") from None
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"source parser failed: {type(exc).__name__}") from None
    return assemble(item, parts)


def assemble(item, parts):
    output = [item["title"], "\n\n", item["source_note"], "\n\n"]
    for section, text in zip(item["sections"], parts, strict=True):
        if len(text) != section["characters"] or digest(text.encode()) != section["sha256"]:
            raise ValueError(f"passage SHA-256 mismatch: {section['where']}")
        output.append(render(section, text))
    data = "".join(output).encode()
    if digest(data) != item["sha256"]:
        raise ValueError("reconstructed file SHA-256 mismatch")
    return data
