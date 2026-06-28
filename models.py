from dataclasses import dataclass, field
from typing import List, Optional


# ==========================================
# CORE DOCUMENT MODEL
# ==========================================

@dataclass
class ParagraphBlock:

    index: int

    text: str

    source_file: str

    source_type: str

    page: Optional[int] = None

    chapter: str = "Unknown"

    section: Optional[str] = None

    matched_terms: List[str] = field(default_factory=list)


@dataclass
class DocumentModel:

    source_file: str

    source_type: str

    paragraphs: List[ParagraphBlock] = field(default_factory=list)


# ==========================================
# SEARCH MODEL
# ==========================================

@dataclass
class ExtractFragment:

    chapter: str

    section: Optional[str]

    start_index: int

    end_index: int

    paragraphs: List[ParagraphBlock]


@dataclass
class SearchResultSet:

    name: str

    terms: List[str]

    fragments: List[ExtractFragment] = field(default_factory=list)