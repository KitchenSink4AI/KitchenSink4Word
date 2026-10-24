"""Document statistics: word counts overall and per heading section."""

from __future__ import annotations

import re

from ..core.package import DocxPackage
from .localization import cjk_aware_word_count
from .read import (
    _outline_level,
    _style_outline_map,
    flow_items,
    paragraph_text,
)


def _count_words(text: str) -> int:
    return len(re.findall(r"\S+", text))


def word_count(pkg: DocxPackage, *, by_section: bool = True) -> dict:
    """Total and per-heading-section word/character/paragraph counts. A
    'section' runs from one heading to the next heading of the same or higher
    level; table text counts toward the section containing the table.

    'words' is the space-delimited (\\S+) token count, unchanged for every
    document. For Japanese/Chinese text (which has no word spaces) that
    under-counts, so totals additionally carry 'cjk_chars' (CJK characters,
    the academic zh/ja count unit) and the result carries 'counting'
    ("spaces"|"cjk"|"mixed") flagging when cjk_chars is the number to use.

    As Word counts (measured in Word): heading text and
    the text of block-level content controls (a table of contents, a
    bibliography, a form section), custom XML and compatibility branches
    count in the totals; a section's own 'words' stay the words under its
    heading. Word counts each CJK character as a word only in text whose
    run is marked with an East Asian language (w:lang w:eastAsia ja, zh or
    ko); where the document has such text, totals carry 'words_like_word',
    the count Word's own statistics give."""
    style_outline = _style_outline_map(pkg)
    totals = {
        "words": 0, "characters": 0, "paragraphs": 0, "tables": 0,
        "cjk_chars": 0,
    }
    non_cjk_words = 0
    like_word = 0
    sections: list[dict] = []
    stack: list[dict] = []  # open sections by level

    def close_to_level(level: int) -> None:
        while stack and stack[-1]["level"] >= level:
            stack.pop()

    def add_counts(words: int, chars: int, text: str, tagged: str | None = None) -> None:
        nonlocal non_cjk_words, like_word
        totals["words"] += words
        like_word += words if tagged is None else _count_words(tagged)
        totals["characters"] += chars
        cjk = cjk_aware_word_count(text)
        totals["cjk_chars"] += cjk["cjk_chars"]
        non_cjk_words += cjk["words"] - cjk["cjk_chars"]
        for s in stack:
            s["words"] += words

    for kind, idx, el, _wrapper in flow_items(pkg):
        if kind == "paragraph":
            text = paragraph_text(el)
            tagged = _east_asian_split(el)
            level = _outline_level(el, style_outline) if idx is not None else None
            if level is not None and text.strip():
                close_to_level(level)
                # Word counts the heading itself in the totals; the new
                # section counts only the words under it
                totals["paragraphs"] += 1
                add_counts(_count_words(text), len(text), text, tagged)
                entry = {
                    "heading": text.strip(),
                    "level": level,
                    "paragraph_index": idx,
                    "words": 0,
                }
                sections.append(entry)
                stack.append(entry)
                continue
            totals["paragraphs"] += 1
            add_counts(_count_words(text), len(text), text, tagged)
        else:
            totals["tables"] += 1
            from .read import _table_dict

            table = _table_dict(el, idx)
            table_text = " ".join(
                c["text"] for row in table["cells"] for c in row
            )
            add_counts(_count_words(table_text), len(table_text), table_text)

    if like_word != totals["words"]:
        totals["words_like_word"] = like_word
    result = {
        "totals": totals,
        "counting": (
            "spaces"
            if not totals["cjk_chars"]
            else ("cjk" if not non_cjk_words else "mixed")
        ),
    }
    if by_section:
        result["sections"] = sections
    # Content Word imports when it opens the file (altChunk) is not counted.
    from .altchunks import find_alt_chunks

    chunks = find_alt_chunks(pkg)
    if chunks:
        result["alt_chunks"] = chunks
        result["alt_chunks_note"] = (
            "Word imports this content when it opens the file; its words are not counted "
            "here (this server does not read inside it).")
    return result


_EAST_ASIAN = ("ja", "zh", "ko")


def _east_asian_split(p) -> str | None:
    """The paragraph's text with every CJK character of a run marked with an
    East Asian language set apart as a word of its own, as Word counts it;
    None when no run is so marked (Word then counts space-separated words)."""
    from ..core.package import qn
    from .localization import _CJK_CHAR, _CJK_PUNCT
    from .read import _in_removed, run_text, shown_runs

    lang_tag = qn("w:lang")
    parts: list[str] = []
    marked = False
    for r in shown_runs(p):
        if _in_removed(r, p):
            continue
        text = run_text(r)
        lang = r.find(f"{qn('w:rPr')}/{lang_tag}")
        ea = (lang.get(qn("w:eastAsia")) or "") if lang is not None else ""
        if ea[:2].lower() in _EAST_ASIAN and _CJK_CHAR.search(text):
            marked = True
            text = _CJK_CHAR.sub(lambda m: f" {m.group(0)} ", _CJK_PUNCT.sub(" ", text))
        parts.append(text)
    return "".join(parts) if marked else None
