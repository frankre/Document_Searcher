from document_loader import load_document
from search_engine import run_searches
from output_writer import write_output

from pathlib import Path


# =============================
# RUNTIME CONFIG
# =============================

BASE_DIR = Path(__file__).resolve().parent

INPUT_FILE = (
    BASE_DIR
    / "input-files"
    / "DemonsFlesh.txt"
)

OUTPUT_FILE = (
    BASE_DIR
    / "output-files"
    / "DemonsFlesh-extract.docx"
)

SEARCH_SETS = [
    {
        "name": "Kundalini",
        "terms": [
            "kundalini",
            "tantra",
            "kunda",
            "kali",
            "krishna",
            "hatha yoga",
            "yoga trance",
            "trance",
        ],
    },
]


def main():

    print("Loading...")
    document = load_document(INPUT_FILE)

    print("Searching...")
    result_sets = run_searches(
        document=document,
        search_sets=SEARCH_SETS,
    )

    print("Writing extract...")
    write_output(
        result_sets=result_sets,
        output_file=OUTPUT_FILE,
    )

    print("Done.")


if __name__ == "__main__":
    main()