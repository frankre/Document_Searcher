from pathlib import Path
from datetime import datetime


# =========================
# HARDCODED CONFIG
# =========================

TIMESTAMP = datetime.now().strftime("%Y%m%d_%H%M%S")

INPUT_FILE = Path(r"C:\_input\DemonsFlesh.txt")

OUTPUT_FILE = Path(rf"C:\_output\{TIMESTAMP}_DemonsFlesh_extract.docx")

CLEAN_WORD_FILE_OF_INPUT = Path(rf"C:\_output\{TIMESTAMP}_DemonsFlesh_cleandocx.docx"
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

CONTEXT_BEFORE = 0
CONTEXT_AFTER = 0