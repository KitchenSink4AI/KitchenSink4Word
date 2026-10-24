"""structured_diff reports a modified paragraph's changes as whole words.

"predicts" -> "forecasts" is one changed word, not the fragments "p" -> "fo",
"di" and "as"; neighbouring changed words separated only by a space read as
one phrase. The words match what a tracked replace marks, because both read
text through the same tokenizer.
"""

from __future__ import annotations

import shutil

from docx import Document

import tracked_docs as td
from word_mcp import server as srv
from word_mcp.ops import reviewcycle as rc


def _pair(tmp_path, old: str, new: str):
    a, b = tmp_path / "old.docx", tmp_path / "new.docx"
    for path, text in ((a, old), (b, new)):
        doc = Document()
        doc.add_paragraph("Results")
        doc.add_paragraph(text)
        doc.save(str(path))
    diff = rc.structured_diff(str(a), str(b))
    assert diff["counts"]["modified"] == 1, diff["counts"]
    return diff["modified"][0]["changes"]


def test_a_changed_word_is_one_change(tmp_path):
    changes = _pair(tmp_path, "The model predicts outcomes well.",
                    "The model forecasts outcomes well.")
    assert changes == [{"op": "replace", "old": "predicts", "new": "forecasts"}]


def test_neighbouring_changed_words_read_as_one_phrase(tmp_path):
    changes = _pair(tmp_path, "We read through 210 documents in total.",
                    "We coded as 210 records in total.")
    assert changes == [{"op": "replace", "old": "read through", "new": "coded as"},
                       {"op": "replace", "old": "documents", "new": "records"}]


def test_several_edits_in_one_paragraph(tmp_path):
    changes = _pair(tmp_path, "The roadmap held firm under pressure from rivals.",
                    "The timeline held steady under pressure from its rivals.")
    assert [(c["op"], c["old"].strip(), c["new"].strip()) for c in changes] == [
        ("replace", "roadmap", "timeline"), ("replace", "firm", "steady"),
        ("insert", "", "its")]


def test_inserted_and_deleted_words(tmp_path):
    changes = _pair(tmp_path, "The very old model works.", "The model works well.")
    assert [(c["op"], c["old"].strip(), c["new"].strip()) for c in changes] == [
        ("delete", "very old", ""), ("insert", "", "well")]


def test_numbers_and_punctuation_stay_whole(tmp_path):
    changes = _pair(tmp_path, "Word Count: 8,427; checked.", "Word Count: 8,445, checked.")
    assert changes == [{"op": "replace", "old": "8,427;", "new": "8,445,"}]


def test_the_diff_names_the_words_a_tracked_replace_marks(tmp_path):
    old = td.make(tmp_path / "a.docx", td.run("The model predicts outcomes well."))
    new = tmp_path / "b.docx"
    shutil.copyfile(old, new)
    out = srv.search_and_replace(str(new), [{"find": "model predicts outcomes",
                                             "replace": "model forecasts outcomes"}],
                                 track=True, author="Pat Lee")
    accepted = tmp_path / "c.docx"
    shutil.copyfile(new, accepted)
    srv.resolve_revisions(str(accepted), "accept", backup=False)
    diff = rc.structured_diff(old, str(accepted))
    changes = diff["modified"][0]["changes"]
    assert changes == [{"op": "replace", "old": "predicts", "new": "forecasts"}]
    assert out["tracked_changes"] == [{"where": 'paragraph 0, right after "The model "',
                                       "deleted": "predicts", "inserted": "forecasts"}]
