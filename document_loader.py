from pathlib import Path
import re
import xml.etree.ElementTree as ET

from models import (
    DocumentModel,
    ParagraphBlock,
)


# ==========================================================
# TEXT NORMALIZATION
# ==========================================================

def normalize_text(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def is_blank(text: str) -> bool:
    return not normalize_text(text)


def looks_like_page_number(text: str) -> bool:
    t = normalize_text(text)

    if re.fullmatch(r"\d{1,4}", t):
        return True

    return False


def looks_like_chapter(text: str) -> bool:
    t = normalize_text(text)

    if not t:
        return False

    if re.fullmatch(r"[IVXLCDM]+\.", t):
        return True

    if t.startswith("BOOK "):
        return True

    if t.isupper() and 3 <= len(t) <= 90:
        return True

    return False


def looks_like_section(text: str) -> bool:
    t = normalize_text(text)

    if not t:
        return False

    if len(t) > 140:
        return False

    if t.endswith(":"):
        return True

    words = t.split()

    if 2 <= len(words) <= 12 and t.istitle():
        return True

    return False


def line_ends_paragraph(text: str) -> bool:
    t = normalize_text(text)

    if not t:
        return True

    if t.endswith((
        ".",
        "!",
        "?",
        ":",
        ";",
        '"',
        "'",
        "”",
        "’",
        ")",
        "]",
    )):
        return True

    return False


def should_force_paragraph_break(
    current_lines,
    next_line,
) -> bool:
    if not current_lines:
        return False

    current_text = normalize_text(
        " ".join(current_lines)
    )

    next_text = normalize_text(next_line)

    if not next_text:
        return True

    if looks_like_chapter(next_text):
        return True

    if looks_like_section(next_text):
        if line_ends_paragraph(current_text):
            return True

    if line_ends_paragraph(current_text):
        return True

    return False


def join_lines_as_paragraph(lines) -> str:
    cleaned = [
        normalize_text(line)
        for line in lines
        if normalize_text(line)
    ]

    text = " ".join(cleaned)

    text = re.sub(r"-\s+", "", text)

    text = re.sub(r"\s+", " ", text)

    return text.strip()


# ==========================================================
# DOCUMENT HELPERS
# ==========================================================

def add_block(
    document,
    text,
    page,
    chapter,
    section,
):
    text = normalize_text(text)

    if not text:
        return

    block = ParagraphBlock(
        index=len(document.paragraphs),
        text=text,
        source_file=document.source_file,
        source_type=document.source_type,
        page=page,
        chapter=chapter,
        section=section,
    )

    document.paragraphs.append(block)


def flush_paragraph_buffer(
    document,
    buffer,
    page,
    chapter,
    section,
):
    if not buffer:
        return

    text = join_lines_as_paragraph(buffer)

    if text:
        add_block(
            document=document,
            text=text,
            page=page,
            chapter=chapter,
            section=section,
        )

    buffer.clear()


# ==========================================================
# RECONSTRUCTION CORE
# ==========================================================

def build_document_from_lines(
    lines,
    source_file,
    source_type,
    default_chapter,
    page_lookup=None,
):

    document = DocumentModel(
        source_file=str(source_file),
        source_type=source_type,
    )

    paragraph_buffer = []
    current_page = None

    def flush():

        nonlocal paragraph_buffer

        if not paragraph_buffer:
            return

        text = join_lines_as_paragraph(paragraph_buffer)

        if text:

            add_block(
                document=document,
                text=text,
                page=current_page,
                chapter=default_chapter,
                section=None,
            )

        paragraph_buffer = []

    for raw_index, raw_line in enumerate(lines):

        if page_lookup:
            current_page = page_lookup(raw_index)

        line = normalize_text(raw_line)

        if not line:

            flush()
            continue

        if looks_like_page_number(line):

            flush()
            continue

        #
        # Stand-alone title / heading
        #
        if (
            len(line) <= 80
            and (
                line.isupper()
                or line.endswith(":")
            )
        ):

            flush()

            add_block(
                document=document,
                text=line,
                page=current_page,
                chapter=default_chapter,
                section=None,
            )

            continue

        #
        # Start new paragraph after sentence end
        #
        if paragraph_buffer:

            previous = paragraph_buffer[-1]

            if line_ends_paragraph(previous):

                flush()

        paragraph_buffer.append(line)

    flush()

    return document


# ==========================================================
# TXT
# ==========================================================

def load_txt(path: Path):
    text = path.read_text(
        encoding="utf-8",
        errors="replace",
    )

    lines = text.splitlines()

    return build_document_from_lines(
        lines=lines,
        source_file=path,
        source_type="txt",
        default_chapter="Text Document",
    )


# ==========================================================
# DOCX
# ==========================================================

def load_docx(path: Path):
    from docx import Document

    word = Document(path)

    lines = []

    for para in word.paragraphs:
        text = normalize_text(para.text)

        if not text:
            lines.append("")
            continue

        style_name = ""

        if para.style:
            style_name = para.style.name

        if style_name.startswith("Heading 1"):
            lines.append("")
            lines.append(text)
            lines.append("")
            continue

        if style_name.startswith("Heading 2"):
            lines.append("")
            lines.append(text)
            lines.append("")
            continue

        lines.append(text)

    return build_document_from_lines(
        lines=lines,
        source_file=path,
        source_type="docx",
        default_chapter="Front Matter",
    )

# ==========================================================
# HTML
# ==========================================================

def load_html(path: Path):

    from bs4 import BeautifulSoup

    html = path.read_text(
        encoding="utf-8",
        errors="replace",
    )

    soup = BeautifulSoup(html, "html.parser")

    lines = []

    for tag in soup.find_all([
        "h1",
        "h2",
        "h3",
        "p",
        "blockquote",
        "li",
    ]):

        text = normalize_text(
            tag.get_text(" ")
        )

        if not text:
            continue

        if tag.name == "h1":
            lines.append("")
            lines.append(text)
            lines.append("")
            continue

        if tag.name in ["h2", "h3"]:
            lines.append("")
            lines.append(text)
            lines.append("")
            continue

        lines.append(text)
        lines.append("")

    return build_document_from_lines(
        lines=lines,
        source_file=path,
        source_type="html",
        default_chapter="HTML Document",
    )


# ==========================================================
# XML
# ==========================================================

def load_xml(path: Path):

    tree = ET.parse(path)
    root = tree.getroot()

    lines = []

    for elem in root.iter():

        text = normalize_text(
            " ".join(elem.itertext())
        )

        if not text:
            continue

        tag = elem.tag.lower()

        if (
            "chapter" in tag
            or "title" in tag
        ):
            lines.append("")
            lines.append(text)
            lines.append("")
            continue

        if (
            "section" in tag
            or "heading" in tag
        ):
            lines.append("")
            lines.append(text)
            lines.append("")
            continue

        if len(text) < 2:
            continue

        lines.append(text)

    return build_document_from_lines(
        lines=lines,
        source_file=path,
        source_type="xml",
        default_chapter="XML Document",
    )


# ==========================================================
# PDF
# ==========================================================

def load_pdf(path: Path):

    import fitz

    pdf = fitz.open(path)

    lines = []
    pages = []

    for page_number, page in enumerate(pdf, start=1):

        text = page.get_text("text")

        for line in text.splitlines():

            lines.append(line)
            pages.append(page_number)

        lines.append("")
        pages.append(page_number)

    pdf.close()

    def page_lookup(index):

        if index < len(pages):
            return pages[index]

        return None

    return build_document_from_lines(
        lines=lines,
        source_file=path,
        source_type="pdf",
        default_chapter="PDF Document",
        page_lookup=page_lookup,
    )


# ==========================================================
# DISPATCH
# ==========================================================

def load_document(path: Path):

    if not path.exists():
        raise FileNotFoundError(path)

    ext = path.suffix.lower()

    if ext == ".txt":
        return load_txt(path)

    if ext == ".docx":
        return load_docx(path)

    if ext == ".pdf":
        return load_pdf(path)

    if ext == ".html":
        return load_html(path)

    if ext == ".htm":
        return load_html(path)

    if ext == ".xml":
        return load_xml(path)

    raise Exception(
        f"Unsupported file type: {ext}"
    )

