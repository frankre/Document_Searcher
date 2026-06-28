from config import (
    CONTEXT_AFTER,
    CONTEXT_BEFORE,
)

from models import (
    ExtractFragment,
    SearchResultSet,
)


# ==========================================================
# MATCHING
# ==========================================================

def paragraph_matches(paragraph, terms):

    lower = paragraph.text.lower()

    found = []

    for term in terms:

        if term.lower() in lower:
            found.append(term)

    return found


def get_matching_indices(document, terms):

    matches = {}

    for paragraph in document.paragraphs:

        found = paragraph_matches(
            paragraph,
            terms,
        )

        if found:
            matches[paragraph.index] = found

    return matches


# ==========================================================
# SEGMENT BUILDING
# ==========================================================

def expand_indices_with_context(
    document,
    matching_indices,
):

    wanted = set()

    for index in matching_indices:

        start = max(
            0,
            index - CONTEXT_BEFORE,
        )

        end = min(
            len(document.paragraphs) - 1,
            index + CONTEXT_AFTER,
        )

        for i in range(start, end + 1):
            wanted.add(i)

    return sorted(wanted)


def build_fragments(
    document,
    matches,
):

    wanted_indices = expand_indices_with_context(
        document=document,
        matching_indices=matches.keys(),
    )

    fragments = []

    current = []

    for index in wanted_indices:

        paragraph = document.paragraphs[index]

        if index in matches:
            paragraph.matched_terms = matches[index]
        else:
            paragraph.matched_terms = []

        if not current:

            current.append(paragraph)

            continue

        previous = current[-1]

        is_contiguous = (
            paragraph.index ==
            previous.index + 1
        )

        same_chapter = (
            paragraph.chapter ==
            previous.chapter
        )

        if is_contiguous and same_chapter:

            current.append(paragraph)

        else:

            fragments.append(
                make_fragment(current)
            )

            current = [paragraph]

    if current:

        fragments.append(
            make_fragment(current)
        )

    return fragments


def make_fragment(paragraphs):

    first = paragraphs[0]

    last = paragraphs[-1]

    return ExtractFragment(

        chapter=first.chapter,

        section=first.section,

        start_index=first.index,

        end_index=last.index,

        paragraphs=paragraphs,

    )


# ==========================================================
# PUBLIC ENTRY
# ==========================================================

def run_searches(
    document,
    search_sets,
):

    result_sets = []

    for search in search_sets:

        matches = get_matching_indices(
            document=document,
            terms=search["terms"],
        )

        fragments = build_fragments(
            document=document,
            matches=matches,
        )

        result_sets.append(

            SearchResultSet(

                name=search["name"],

                terms=search["terms"],

                fragments=fragments,

            )

        )

    return result_sets