"""A tracked move reads once, at its new place.

Word keeps a moved sentence twice: inside w:moveFrom at the old place (shown
struck through, gone from the final text) and inside w:moveTo at the new
one. Both copies hold w:t text. The readers took the moveFrom copy as live
text, so the sentence read twice and word_count counted it twice, while the
change list gave every move_to entry an empty text.

Made-up document: paragraph 0 had "Moved sentence about the alpha crate."
moved to the end of paragraph 1. Word's final view: "Staying sentence
bravo." and "Second paragraph charlie. Moved sentence about the alpha
crate.", 12 words."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read, stats

MOVED = "Moved sentence about the alpha crate."


def _doc(tmp_path):
    return cs.build(tmp_path / "moved.docx", cs.MOVE_BODY)


def test_the_moved_sentence_reads_only_at_its_new_place(tmp_path):
    paras = [e["text"] for e in read.get_paragraphs(DocxPackage(_doc(tmp_path))) if e["index"] is not None]
    assert paras == ["Staying sentence bravo.", "Second paragraph charlie. " + MOVED]


def test_word_count_counts_the_moved_sentence_once(tmp_path):
    assert stats.word_count(DocxPackage(_doc(tmp_path)))["totals"]["words"] == 12


def test_both_halves_of_the_move_carry_the_moved_text(tmp_path):
    changes = read.get_tracked_changes(DocxPackage(_doc(tmp_path)))
    by_type = {c["type"]: c["text"] for c in changes}
    assert by_type.get("move_from") == MOVED + " "
    assert by_type.get("move_to") == MOVED


def test_the_original_text_still_reads_the_moved_from_copy(tmp_path):
    """include_deleted keeps showing what the paragraph held before the move."""
    pkg = DocxPackage(_doc(tmp_path))
    first = next(el for kind, _i, el in read.body_items(pkg) if kind == "paragraph")
    assert read.paragraph_text(first, include_deleted=True) == MOVED + " Staying sentence bravo."
