from pathlib import Path

from docx import Document
from docx.shared import Pt


# ==========================================================
# PUBLIC
# ==========================================================

def write_output(
    result_sets,
    output_file: Path,
):

    output_file.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    ext = output_file.suffix.lower()

    if ext == ".txt":

        write_txt(
            result_sets=result_sets,
            output_file=output_file,
        )

        return

    if ext == ".docx":

        write_docx(
            result_sets=result_sets,
            output_file=output_file,
        )

        return

    raise Exception(
        f"Unsupported output type: {ext}"
    )


# ==========================================================
# TXT OUTPUT
# ==========================================================

def write_txt(
    result_sets,
    output_file,
):

    lines = []

    for result in result_sets:

        lines.extend(
            render_clean_text(result)
        )

    output_file.write_text(
        "\n".join(lines),
        encoding="utf-8",
    )


def render_clean_text(result):

    lines = []

    last_chapter = None

    for fragment in result.fragments:

        if fragment.chapter != last_chapter:

            lines.append("")
            lines.append("----------------------------------------")
            lines.append(f"CHAPTER: {fragment.chapter}")
            lines.append("----------------------------------------")
            lines.append("")

            last_chapter = fragment.chapter

        lines.append("*****")
        lines.append("")

        for paragraph in fragment.paragraphs:

            lines.append(paragraph.text)
            lines.append("")

    return lines


# ==========================================================
# DOCX OUTPUT
# ==========================================================

def write_docx(
    result_sets,
    output_file,
):

    doc = Document()

    configure_docx_styles(doc)

    for result in result_sets:

        last_chapter = None

        for fragment in result.fragments:

            if fragment.chapter != last_chapter:

                doc.add_paragraph(
                    "----------------------------------------",
                    style="Normal",
                )

                doc.add_heading(
                    f"CHAPTER: {fragment.chapter}",
                    level=1,
                )

                doc.add_paragraph(
                    "----------------------------------------",
                    style="Normal",
                )

                last_chapter = fragment.chapter

            doc.add_paragraph(
                "*****",
                style="Normal",
            )

            for paragraph in fragment.paragraphs:

                doc.add_paragraph(
                    paragraph.text,
                    style="Normal",
                )

    doc.save(output_file)


def configure_docx_styles(doc):

    normal = doc.styles["Normal"]

    normal.font.name = "Calibri"

    normal.font.size = Pt(11)

    for style_name in [
        "Heading 1",
        "Heading 2",
        "Heading 3",
    ]:

        if style_name in doc.styles:

            style = doc.styles[style_name]

            style.font.name = "Calibri"

            style.font.size = Pt(12)


# ==========================================================
# CLEAN DOCUMENT EXPORT
# ==========================================================

def write_clean_document(
    document,
    output_file,
):

    doc = Document()

    configure_docx_styles(doc)

    last_chapter = None
    last_section = None

    output_file.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    for paragraph in document.paragraphs:

        if paragraph.chapter != last_chapter:

            if last_chapter is not None:
                doc.add_page_break()

            doc.add_heading(
                paragraph.chapter,
                level=1,
            )

            last_chapter = paragraph.chapter
            last_section = None

        if (
            paragraph.section
            and paragraph.section != last_section
        ):

            doc.add_heading(
                paragraph.section,
                level=2,
            )

            last_section = paragraph.section

        doc.add_paragraph(
            paragraph.text,
            style="Normal",
        )

    doc.save(output_file)