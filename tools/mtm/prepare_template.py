"""Restore selected passages in redacted task templates, never from the verifier."""
import base64
import html
import io
import re
import zlib
from zipfile import ZipFile

from .prepare_extract import PageText, digest


SLOT = re.compile(rb"@@MTM:(\d+):(\d+):(\d+)@@")
PAGE = re.compile(rb"@@MTM_PAGE:(\d+)@@")
ARTICLE_ONLY_BODIES = {
    49: (
        (49, 205, 9, "045b494beaa53b6a333686fb9acbcc1be5e3769760ae75386815ca16bb8b3636"),
        (49, 252, 5200, "5ccefca0b8aa982d9945f5553f820b579c5f654f0dd0afa8a77af96b6f3325c5"),
    ),
    69: ((69, 59, 3006, "e5bcc39c8dc428fbcc5513636f04c140339806c3bf495c6494e9b337b9a9d51e"),),
}


def source_text(raw, pdf):
    if pdf and digest(raw) != pdf["sha256"]:
        raise ValueError("source PDF SHA-256 mismatch")
    try:
        if pdf:
            from pypdf import PdfReader

            book = PdfReader(io.BytesIO(raw))
            return "".join("".join(book.pages[number - 1].extract_text().split()) for number in pdf["pages"])
        parser = PageText()
        parser.feed(raw.decode("utf-8-sig"))
        parser.close()
        text = "".join(parser.parts)
    except ImportError:
        raise ValueError("missing parser dependency; install tools/mtm/requirements.txt") from None
    except Exception as exc:
        raise ValueError(f"source parser failed: {type(exc).__name__}") from None
    if len(text) > 120000:
        raise ValueError("unexpected HTML text length")
    return text


def passage(text, slot):
    row, offset, length, checksum = slot
    part = text[offset:offset + length]
    if len(part) == length and digest(part.encode()) == checksum:
        return part
    for position in range(len(text) - length + 1):
        part = text[position:position + length]
        if digest(part.encode()) == checksum:
            return part
    raise ValueError(f"source {row}: no matching passage at reference offset {offset}")


def verified_source(raw, edition, pdf=None):
    if "docx" in edition:
        if digest(raw) != edition["docx"]:
            raise ValueError("wrong DOCX edition")
        try:
            from docx import Document
        except ImportError:
            raise ValueError("missing parser dependency; install tools/mtm/requirements.txt") from None

        superscript = str.maketrans("0123456789", "⁰¹²³⁴⁵⁶⁷⁸⁹")
        document = Document(io.BytesIO(raw))
        return "".join("".join((run.text.translate(superscript) if run.font.superscript else run.text).split())
                       for paragraph in document.paragraphs for run in paragraph.runs)
    return edition_body(source_text(raw, pdf), edition)


def edition_body(text, edition):
    if "body" not in edition:
        return text
    body = edition["body"]
    article = ARTICLE_ONLY_BODIES.get(body[0][0]) if len(body) == 1 else None
    if article:
        try:
            return passage(text, body[0])
        except ValueError:
            body = article
    parts = []
    cursor = 0
    for row, offset, length, checksum in body:
        found = passage(text[cursor:], (row, max(offset - cursor, 0), length, checksum))
        cursor = text.index(found, cursor) + length
        parts.append(found)
    return "".join(parts)


def pdf_literal(text):
    return b"".join(b"\\%03o" % value if value < 32 or value > 126 else
                    b"\\" + bytes([value]) if value in b"()\\" else bytes([value])
                    for value in text.encode("utf-16-be"))


def office_document(template, fill):
    output = io.BytesIO()
    with ZipFile(io.BytesIO(template)) as source, ZipFile(output, "w") as target:
        for member in source.infolist():
            data = source.read(member)
            if member.filename == "word/document.xml":
                data = fill(data, lambda text: html.escape(text, quote=False).encode())
            elif re.fullmatch(r"xl/worksheets/sheet[0-9]+\.xml", member.filename):
                data = fill(data, lambda text: html.escape(text, quote=False).encode("ascii", "xmlcharrefreplace"))
            target.writestr(member, data)
    return output.getvalue()


def pdf_document(template, fill):
    with ZipFile(io.BytesIO(template)) as pages:
        def render_page(match):
            stream = fill(pages.read(match[1].decode("ascii")), pdf_literal)
            return base64.a85encode(zlib.compress(stream, 6)) + b"~>"

        return PAGE.sub(render_page, pages.read("frame"))


def read_template(item, root):
    path = root / "prepare_templates" / item["id"]
    if path.parent.is_symlink() or path.is_symlink() or not path.is_file():
        raise ValueError("missing or unsafe redacted template")
    template = path.read_bytes()
    if digest(template) != item["template_sha256"]:
        raise ValueError("redacted template SHA-256 mismatch")
    return template


def rebuild(item, sources, root):
    template = read_template(item, root)
    parts = [passage(sources[slot[0]], slot) for slot in item["slices"]]

    def fill(data, encode):
        def insert(match):
            index, start, end = map(int, match.groups())
            return encode(parts[index][start:end])

        return SLOT.sub(insert, data)

    if item["path"].endswith((".docx", ".xlsx")):
        data = office_document(template, fill)
    elif item["path"].endswith(".pdf"):
        data = pdf_document(template, fill)
    else:
        data = fill(template, str.encode)
    if digest(data) != item["sha256"]:
        raise ValueError("reconstructed file SHA-256 mismatch")
    return data
