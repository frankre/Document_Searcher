from pathlib import Path
import re

import fitz  # PyMuPDF
from docx import Document


# ==========================================================
# QUICK CONFIG
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent

INPUT_PDF = (
    BASE_DIR
    / "input-files"
    / "Tyler-The-Blueprint.pdf"
)

OUTPUT_FILE = (
    BASE_DIR
    / "output-files"
    / "Tyler-The-Blueprint_boxed_extract.docx"
)

CLIP_MARGIN = 1.5

TEXT_SEPARATOR = "\n\n" + ("*" * 60) + "\n\n"


# ==========================================================
# BOX DETECTION CONFIG
# ==========================================================

BORDER_THICKNESS_MAX = 3.0

# Slightly looser than previous pass.
MIN_BOX_WIDTH = 200
MIN_BOX_HEIGHT = 25

EDGE_TOLERANCE = 2.5

# Allow more fragmented vertical box sides.
MIN_VERTICAL_COVERAGE = 0.50

# Rectangle dedupe tolerance.
DEDUP_TOLERANCE = 4.0


# ==========================================================
# TEXT FILTER CONFIG
# ==========================================================

# Ignore captures with almost no useful text.
MIN_TEXT_LENGTH = 20

# Require at least this many letters/numbers.
MIN_ALNUM_COUNT = 10


# ==========================================================
# GEOMETRY HELPERS
# ==========================================================

def is_horizontal_border(rect: fitz.Rect) -> bool:
    return (
        rect.width >= MIN_BOX_WIDTH
        and rect.height <= BORDER_THICKNESS_MAX
    )


def is_vertical_border(rect: fitz.Rect) -> bool:
    return (
        rect.width <= BORDER_THICKNESS_MAX
        and rect.height >= 2
    )


def nearly_equal(a, b, tolerance=EDGE_TOLERANCE):
    return abs(a - b) <= tolerance


def rects_nearly_equal(
    a: fitz.Rect,
    b: fitz.Rect,
) -> bool:
    return (
        abs(a.x0 - b.x0) <= DEDUP_TOLERANCE
        and abs(a.y0 - b.y0) <= DEDUP_TOLERANCE
        and abs(a.x1 - b.x1) <= DEDUP_TOLERANCE
        and abs(a.y1 - b.y1) <= DEDUP_TOLERANCE
    )


def dedupe_rects(rects):
    unique = []

    for rect in rects:
        if not any(
            rects_nearly_equal(rect, existing)
            for existing in unique
        ):
            unique.append(rect)

    return unique


# ==========================================================
# VERTICAL SIDE COVERAGE
# ==========================================================

def vertical_coverage(
    vertical_rects,
    x,
    top_y,
    bottom_y,
):
    """
    Measure how much of the vertical span of a proposed box
    is covered by thin vertical drawing segments near x.
    """

    intervals = []

    for rect in vertical_rects:
        rect_x = (rect.x0 + rect.x1) / 2

        if not nearly_equal(rect_x, x):
            continue

        y0 = max(rect.y0, top_y)
        y1 = min(rect.y1, bottom_y)

        if y1 > y0:
            intervals.append((y0, y1))

    if not intervals:
        return 0.0

    intervals.sort()

    merged = []

    for start, end in intervals:
        if not merged:
            merged.append([start, end])
            continue

        previous = merged[-1]

        # Merge adjacent or almost-adjacent PDF fragments.
        if start <= previous[1] + EDGE_TOLERANCE:
            previous[1] = max(previous[1], end)
        else:
            merged.append([start, end])

    covered = sum(
        end - start
        for start, end in merged
    )

    total = bottom_y - top_y

    if total <= 0:
        return 0.0

    return covered / total


# ==========================================================
# BOX RECONSTRUCTION
# ==========================================================

def find_box_rectangles(page):
    """
    Reconstruct rectangular boxes from thin horizontal
    and vertical PDF drawing fragments.
    """

    drawing_rects = [
        fitz.Rect(drawing["rect"])
        for drawing in page.get_drawings()
    ]

    horizontals = [
        rect
        for rect in drawing_rects
        if is_horizontal_border(rect)
    ]

    verticals = [
        rect
        for rect in drawing_rects
        if is_vertical_border(rect)
    ]

    horizontals.sort(
        key=lambda r: (
            r.y0,
            r.x0,
        )
    )

    boxes = []

    for top in horizontals:
        left_x = top.x0
        right_x = top.x1
        top_y = (top.y0 + top.y1) / 2

        possible_bottoms = []

        for bottom in horizontals:
            bottom_y = (bottom.y0 + bottom.y1) / 2

            if bottom_y <= top_y:
                continue

            height = bottom_y - top_y

            if height < MIN_BOX_HEIGHT:
                continue

            if not nearly_equal(
                bottom.x0,
                left_x,
            ):
                continue

            if not nearly_equal(
                bottom.x1,
                right_x,
            ):
                continue

            possible_bottoms.append(
                (
                    bottom_y,
                    bottom,
                )
            )

        possible_bottoms.sort(
            key=lambda item: item[0]
        )

        for bottom_y, bottom in possible_bottoms:
            left_coverage = vertical_coverage(
                vertical_rects=verticals,
                x=left_x,
                top_y=top_y,
                bottom_y=bottom_y,
            )

            right_coverage = vertical_coverage(
                vertical_rects=verticals,
                x=right_x,
                top_y=top_y,
                bottom_y=bottom_y,
            )

            if (
                left_coverage >= MIN_VERTICAL_COVERAGE
                and right_coverage >= MIN_VERTICAL_COVERAGE
            ):
                boxes.append(
                    fitz.Rect(
                        left_x,
                        top_y,
                        right_x,
                        bottom_y,
                    )
                )

                # Use nearest valid bottom border.
                break

    boxes = dedupe_rects(boxes)

    boxes.sort(
        key=lambda r: (
            round(r.y0, 1),
            round(r.x0, 1),
        )
    )

    return boxes


# ==========================================================
# TEXT EXTRACTION
# ==========================================================

def expanded_rect(rect, page_rect):
    clip = fitz.Rect(
        rect.x0 - CLIP_MARGIN,
        rect.y0 - CLIP_MARGIN,
        rect.x1 + CLIP_MARGIN,
        rect.y1 + CLIP_MARGIN,
    )

    return clip & page_rect


def extract_box_text(page, rect):
    clip = expanded_rect(
        rect,
        page.rect,
    )

    text = page.get_text(
        "text",
        clip=clip,
        sort=True,
    )

    return text.strip()


# ==========================================================
# TEXT CLEANING / VALIDATION
# ==========================================================

def normalize_text_for_compare(text):
    """
    Make text comparable for duplicate detection.
    """

    text = text.lower()

    text = re.sub(
        r"\s+",
        " ",
        text,
    )

    return text.strip()


def text_looks_valid(text):
    """
    Reject only obviously bad captures.

    Do NOT require RULE, PRINCIPLE, DEFINITION,
    numbered headings, etc.
    """

    if len(text.strip()) < MIN_TEXT_LENGTH:
        return False

    alnum_count = sum(
        1
        for char in text
        if char.isalnum()
    )

    if alnum_count < MIN_ALNUM_COUNT:
        return False

    words = re.findall(
        r"\b[\w’'-]+\b",
        text,
    )

    if len(words) < 4:
        return False

    return True


def dedupe_results_by_text(results):
    """
    Remove duplicate captures even when their rectangle
    coordinates differ slightly.
    """

    unique = []
    seen = set()

    for result in results:
        key = normalize_text_for_compare(
            result["text"]
        )

        if key in seen:
            continue

        seen.add(key)
        unique.append(result)

    return unique


# ==========================================================
# EXTRACT ALL BOXES
# ==========================================================

def extract_all_boxes(pdf_path):
    results = []

    pdf = fitz.open(pdf_path)

    try:
        for page_number, page in enumerate(
            pdf,
            start=1,
        ):
            rects = find_box_rectangles(page)

            page_results = []

            for rect in rects:
                text = extract_box_text(
                    page,
                    rect,
                )

                if not text:
                    continue

                if not text_looks_valid(text):
                    continue

                page_results.append(
                    {
                        "page": page_number,
                        "rect": rect,
                        "text": text,
                    }
                )

            page_results = dedupe_results_by_text(
                page_results
            )

            results.extend(page_results)

            if page_results:
                print(
                    f"Page {page_number}: "
                    f"{len(page_results)} box(es)"
                )

    finally:
        pdf.close()

    results = dedupe_results_by_text(
        results
    )

    return results


# ==========================================================
# OUTPUT
# ==========================================================

def write_docx(results, output_file):
    doc = Document()

    for index, result in enumerate(results):
        if index:
            doc.add_paragraph("*****")

        doc.add_paragraph(
            result["text"]
        )

    output_file.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    doc.save(output_file)


def write_txt(results, output_file):
    chunks = [
        result["text"]
        for result in results
    ]

    output_file.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    output_file.write_text(
        TEXT_SEPARATOR.join(chunks),
        encoding="utf-8",
    )


def write_output(results, output_file):
    ext = output_file.suffix.lower()

    if ext == ".docx":
        write_docx(
            results,
            output_file,
        )
        return

    if ext == ".txt":
        write_txt(
            results,
            output_file,
        )
        return

    raise ValueError(
        "OUTPUT_FILE must end in .docx or .txt"
    )


# ==========================================================
# MAIN
# ==========================================================

def main():
    if not INPUT_PDF.exists():
        raise FileNotFoundError(
            INPUT_PDF
        )

    print(
        f"Reading: {INPUT_PDF}"
    )

    results = extract_all_boxes(
        INPUT_PDF
    )

    print()
    print(
        f"Found {len(results)} boxed text region(s)."
    )

    print()

    for result in results:
        preview = (
            result["text"]
            .replace("\n", " ")
            [:100]
        )

        print(
            f'Page {result["page"]}: {preview}'
        )

    write_output(
        results=results,
        output_file=OUTPUT_FILE,
    )

    print()
    print(
        f"Written: {OUTPUT_FILE}"
    )


if __name__ == "__main__":
    main()