"""A tracked replace inside an earlier insertion.

Inside one's own insertion the change is made in place, as Word makes it:
cut words are removed outright rather than marked deleted, and new words
join that insertion. Inside another author's insertion the change is a
normal tracked change: the cut words are marked deleted inside that
insertion and the new words go in an insertion of their own beside it,
splitting the other insertion when they land in its middle.
"""

from __future__ import annotations

import pytest

import family_harness as fh
import tracked_docs as td
from word_mcp import server as srv

ME = "Pat Lee"
OTHER = "Kim Park"


@pytest.fixture(scope="module")
def h():
    return fh.start()


def _replace(f, find, replace):
    return srv.search_and_replace(f, [{"find": find, "replace": replace}],
                                  track=True, author=ME)


def _count_line(tmp_path, author, text="Word Count: 8427"):
    return td.make(tmp_path / "w.docx", td.run("Lead: ") + td.ins(text, author) + td.run(" end."))


def test_a_change_inside_ones_own_insertion_edits_it_in_place(tmp_path):
    f = _count_line(tmp_path, ME)
    out = _replace(f, "Word Count: 8427", "Word Count: 8445")
    assert td.marks(f) == [("ins", ME, "Word Count: 8445", "p")]
    assert out["tracked_changes"] == [{"where": 'paragraph 0, right after "Lead: Word Count: "',
                                       "deleted": "8427", "inserted": "8445", "in_place": True}]
    assert td.accepted(f) == "Lead: Word Count: 8445 end."
    assert td.rejected(f) == "Lead:  end."
    td.healthy(f)


def test_words_cut_from_ones_own_insertion_are_removed(tmp_path):
    f = _count_line(tmp_path, ME, "Word total Count: 8427")
    _replace(f, "Word total Count", "Word Count")
    assert td.marks(f) == [("ins", ME, "Word Count: 8427", "p")]
    td.healthy(f)


def test_words_added_inside_ones_own_insertion_join_it(tmp_path):
    f = _count_line(tmp_path, ME)
    _replace(f, "Word Count", "Word total Count")
    assert td.marks(f) == [("ins", ME, "Word total Count: 8427", "p")]
    td.healthy(f)


def test_a_change_from_plain_text_into_ones_own_insertion(tmp_path):
    f = td.make(tmp_path / "x.docx",
                td.ins("health", ME) + td.run(". The Pilot Model holds."))
    _replace(f, "health. The", "wellbeing; the")
    assert td.marks(f) == [("del", ME, ". The", "p"), ("ins", ME, "wellbeing; the", "p")]
    assert td.accepted(f) == "wellbeing; the Pilot Model holds."
    assert td.rejected(f) == ". The Pilot Model holds."
    td.healthy(f)


def test_a_change_inside_another_authors_insertion_is_tracked_inside_it(tmp_path):
    f = _count_line(tmp_path, OTHER)
    out = _replace(f, "Word Count: 8427", "Word Count: 8445")
    assert td.marks(f) == [("ins", OTHER, "Word Count: ", "p"), ("del", ME, "8427", "ins"),
                           ("ins", ME, "8445", "p")]
    assert out["tracked_changes"] == [{"where": 'paragraph 0, right after "Lead: Word Count: "',
                                       "deleted": "8427", "inserted": "8445"}]
    assert td.accepted(f) == "Lead: Word Count: 8445 end."
    assert td.rejected(f, author=ME) == "Lead: Word Count: 8427 end."
    assert td.rejected(f) == "Lead:  end."
    td.healthy(f)


def test_new_words_in_the_middle_of_another_authors_insertion_split_it(tmp_path):
    f = _count_line(tmp_path, OTHER)
    _replace(f, "Word Count", "Word total Count")
    assert td.marks(f) == [("ins", OTHER, "Word ", "p"), ("ins", ME, "total ", "p"),
                           ("ins", OTHER, "Count: 8427", "p")]
    assert td.rejected(f, author=ME) == "Lead: Word Count: 8427 end."
    assert td.accepted(f) == "Lead: Word total Count: 8427 end."
    td.healthy(f)


def test_the_in_place_edit_is_reported(h, tmp_path):
    f = _count_line(tmp_path, ME)
    payload, is_error, _ = h.call("word_edit", {"op": "search_and_replace", "args": {
        "file_path": f, "replacements": [{"find": "8427", "replace": "8445"}],
        "track": True, "author": ME}})
    assert not is_error, payload
    assert payload["tracked_changes"] == [{
        "where": 'paragraph 0, right after "Lead: Word Count: "',
        "deleted": "8427", "inserted": "8445", "in_place": True}]
    assert td.marks(f) == [("ins", ME, "Word Count: 8445", "p")]
