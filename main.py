from config import (
    INPUT_FILE,
    OUTPUT_FILE,
    CLEAN_WORD_FILE_OF_INPUT,
    SEARCH_SETS,
)

from document_loader import load_document
from search_engine import run_searches
from output_writer import (
    write_output,
    write_clean_document,
)


def main():

    print("Loading...")

    document = load_document(INPUT_FILE)

    print("Writing clean document...")

    write_clean_document(
        document=document,
        output_file=CLEAN_WORD_FILE_OF_INPUT,
    )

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