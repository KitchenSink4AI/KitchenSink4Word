"""Adding words inside a paragraph is easy to choose, and every answer says
exactly where the words went.

Asked to add a sentence right after another sentence, a model used
insert_paragraphs with a search location, which made a new paragraph after
the whole paragraph, and the result said only "inserted": 1, so the model
told the user the sentence went "immediately after the sentence". Now:

- insert_paragraphs says where its paragraphs went, quoting the paragraph
  beside them, and warns when a search location matched words in the middle
  of a paragraph;
- a tracked search_and_replace names, for each change, its paragraph and
  the words just before it;
- the op lines point an in-paragraph addition at search_and_replace.
"""

from __future__ import annotations

import pytest

import family_harness as fh
import tracked_docs as td
from word_mcp import server as srv

ANCHOR = "a limit addressed later."
SENTENCE = "The model applies to every case in the sample."


def _manuscript(tmp_path) -> str:
    return td.make(tmp_path / "m.docx",
                   td.run("Results"),
                   td.run(f"The sample is small, {ANCHOR} Future work follows."),
                   td.run("A second paragraph stays as it is."))


def test_a_search_location_in_mid_paragraph_says_the_paragraph_went_after_all_of_it(tmp_path):
    f = _manuscript(tmp_path)
    out = srv.insert_paragraphs(f, [{"text": SENTENCE}],
                                location={"search": {"text": "a limit addressed later"}},
                                track=True, author="Pat Lee")
    assert out["where"] == 'new paragraph 2, after paragraph 1 (which ends "...addressed later. Future work follows.")'
    assert "middle of paragraph 1" in out["note"]
    assert "not right after the search text" in out["note"]
    assert "search_and_replace" in out["note"]


def test_a_search_that_ends_its_paragraph_needs_no_note(tmp_path):
    f = _manuscript(tmp_path)
    out = srv.insert_paragraphs(f, [{"text": SENTENCE}],
                                location={"search": {"text": "Future work follows."}})
    assert out["where"].startswith("new paragraph 2, after paragraph 1")
    assert "note" not in out


def test_a_paragraph_number_location_says_where_without_a_note(tmp_path):
    f = _manuscript(tmp_path)
    out = srv.insert_paragraphs(f, [{"text": "One."}, {"text": "Two."}], location={"paragraph": 0})
    assert out["where"] == 'new paragraphs 1-2, after paragraph 0 (which ends "Results")'
    assert "note" not in out


def test_before_says_which_paragraph_moved_down(tmp_path):
    f = _manuscript(tmp_path)
    out = srv.insert_paragraphs(f, [{"text": "Lead-in."}],
                                location={"paragraph": 2, "position": "before"})
    assert out["where"] == ('new paragraph 2, before the paragraph that starts '
                            '"A second paragraph stays as it is." (now paragraph 3)')


def test_a_search_before_mid_paragraph_words_warns_too(tmp_path):
    f = _manuscript(tmp_path)
    out = srv.insert_paragraphs(f, [{"text": "Lead-in."}],
                                location={"search": {"text": "Future work"}, "position": "before"})
    assert "went before that whole paragraph" in out["note"]


def test_no_location_keeps_its_end_of_document_answer(tmp_path):
    f = _manuscript(tmp_path)
    out = srv.insert_paragraphs(f, [{"text": "Closing."}])
    assert out["where"] == "added at the end, after paragraph 2"


def test_a_tracked_append_names_the_paragraph_and_the_words_before_it(tmp_path):
    f = _manuscript(tmp_path)
    out = srv.search_and_replace(f, [{"find": ANCHOR, "replace": f"{ANCHOR} {SENTENCE}"}],
                                 track=True, author="Pat Lee")
    assert out["tracked_changes"] == [{
        "where": 'paragraph 1, right after "...is small, a limit addressed later."',
        "deleted": "", "inserted": " " + SENTENCE}]
    assert td.shown(f, 1) == f"The sample is small, {ANCHOR} {SENTENCE} Future work follows."
    assert td.marks(f, 1) == [("ins", "Pat Lee", " " + SENTENCE, "p")]


def test_a_change_at_the_start_of_a_paragraph_says_so(tmp_path):
    f = _manuscript(tmp_path)
    out = srv.search_and_replace(f, [{"find": "A second", "replace": "The second"}],
                                 track=True, author="Pat Lee")
    assert out["tracked_changes"][0]["where"] == "at the start of paragraph 2"


def test_a_change_in_a_table_cell_names_the_table(tmp_path):
    f = _manuscript(tmp_path)
    srv.create_table(f, [["Group", "Cases"], ["A", "8,427"]], backup=False)
    out = srv.search_and_replace(f, [{"find": "8,427", "replace": "8,445"}],
                                 track=True, author="Pat Lee")
    assert out["tracked_changes"] == [{"where": "at the start of a cell of table 0",
                                       "deleted": "8,427", "inserted": "8,445"}]


def test_the_op_lines_point_an_in_paragraph_addition_at_search_and_replace():
    h = fh.start()
    tools = {t.name: t for t in h.list_tools()}
    text = tools["word_edit"].description + " " + str(tools["word_edit"].inputSchema)
    assert ("Each item becomes a new paragraph; to add words inside an existing paragraph, use "
            "search_and_replace.") in text
    assert "To add words inside a paragraph, replace the words just before the spot" in text
    assert ("Leave author out to sign with the user's own name, or pass author=\"assistant\" "
            "to sign as \"AI Assistant via KS4Word\"") in text
    review = tools["word_review"].description + " " + str(tools["word_review"].inputSchema)
    assert "One tracked edit needs only track=true on that op." in review


@pytest.mark.parametrize("op", ["insert_paragraphs", "search_and_replace"])
def test_word_help_carries_the_same_guidance(op):
    h = fh.start()
    payload, is_error, _ = h.call("word_help", {"op": op})
    assert not is_error
    assert "search_and_replace" in str(payload) and "inside" in str(payload)
