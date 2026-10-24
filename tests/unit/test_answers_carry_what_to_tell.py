"""Answers a weaker model relayed wrongly, each now carrying the sentence
it needs. File mode; starts no Word.

- A copy of a template says it still holds placeholders and which op fills
  them (a model appended its own letter and left every {{placeholder}} in).
- insert_paragraphs with no location says where the text went.
- An equation that is one part of a split names the size limit, so the
  reason for the split reaches the user.
- The read-only refusal starts with the reason and names the copy in a
  sentence to pass on; a copy of a read-only original says so too.
"""

from __future__ import annotations

import os
import stat

import pytest

import family_harness as fh
from word_mcp import server as srv


@pytest.fixture(scope="module")
def harness():
    return fh.start()


def _doc(path, texts):
    srv.create_document(str(path))
    srv.insert_paragraphs(str(path), [{"text": t} for t in texts], backup=False)
    return str(path)


def test_a_copy_of_a_template_names_its_placeholders_and_the_op_that_fills_them(harness, tmp_path):
    src = _doc(tmp_path / "letterhead.docx", ["{{date}}", "Dear {{salutation_name}},", "{{body}}"])
    payload, is_err, _ = harness.call("word_document", {"op": "copy_document", "args": {
        "file_path": src, "dest_path": str(tmp_path / "letter.docx")}})
    assert not is_err, payload
    assert payload["placeholders"] == ["body", "date", "salutation_name"]
    assert payload["next"].startswith("The copy holds 3 placeholder(s) ({{body}}, {{date}}")
    assert "fill_template" in payload["next"]


def test_a_copy_without_placeholders_says_nothing_about_them(harness, tmp_path):
    src = _doc(tmp_path / "plain.docx", ["Just text."])
    payload, is_err, _ = harness.call("word_document", {"op": "copy_document", "args": {
        "file_path": src, "dest_path": str(tmp_path / "plain2.docx")}})
    assert not is_err, payload
    assert "placeholders" not in payload and "next" not in payload


def test_a_copy_of_a_read_only_original_says_where_the_changes_go_and_why(harness, tmp_path):
    src = _doc(tmp_path / "attachment.docx", ["Terms."])
    os.chmod(src, stat.S_IREAD)
    try:
        payload, is_err, _ = harness.call("word_document", {"op": "copy_document", "args": {
            "file_path": src, "dest_path": str(tmp_path / "attachment - copy.docx")}})
    finally:
        os.chmod(src, stat.S_IREAD | stat.S_IWRITE)
    assert not is_err, payload
    assert payload["note"] == ("The original is read-only in Windows and this copy is not: tell "
                               "the user the changes are in attachment - copy.docx and why.")


def test_insert_with_no_location_says_where_the_text_went(harness, tmp_path):
    doc = _doc(tmp_path / "d.docx", ["One.", "Two.", "Three."])
    payload, is_err, _ = harness.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": doc, "paragraphs": [{"text": "Four."}], "backup": False}})
    assert not is_err, payload
    assert payload["where"] == "added at the end, after paragraph 2"
    payload, is_err, _ = harness.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": doc, "paragraphs": [{"text": "Zero."}], "backup": False,
        "location": {"paragraph": 0, "position": "before"}}})
    assert not is_err, payload
    # Every insert says where its paragraphs went.
    assert payload["where"] == ('new paragraph 0, before the paragraph that starts "One." '
                                '(now paragraph 1)')


def _sum(terms: int) -> str:
    return " + ".join(f"x_{{{i}}}" for i in range(terms))


@pytest.mark.parametrize("latex", [f"S = {_sum(1200)}", "+ " + _sum(20)],
                         ids=["long-first-part", "later-part"])
def test_each_part_of_a_split_equation_names_the_limit(harness, tmp_path, latex):
    doc = _doc(tmp_path / "eq.docx", ["Before."])
    payload, is_err, _ = harness.call("word_media", {"op": "insert_equation", "args": {
        "file_path": doc, "latex": latex, "backup": False}})
    assert not is_err, payload
    assert "One equation takes at most 20,000 characters of LaTeX" in payload["limit"]
    assert "tell the user it was split and why" in payload["limit"]


def test_an_ordinary_equation_says_nothing_about_the_limit(harness, tmp_path):
    doc = _doc(tmp_path / "eq2.docx", ["Before."])
    payload, is_err, _ = harness.call("word_media", {"op": "insert_equation", "args": {
        "file_path": doc, "latex": r"E = mc^2", "backup": False}})
    assert not is_err, payload
    assert "limit" not in payload


def test_the_read_only_refusal_starts_with_the_reason_and_names_the_copy(harness, tmp_path):
    doc = _doc(tmp_path / "Supplier Agreement.docx", ["Net 30."])
    os.chmod(doc, stat.S_IREAD)
    try:
        payload, is_err, _ = harness.call("word_edit", {"op": "search_and_replace", "args": {
            "file_path": doc, "replacements": [{"find": "Net 30", "replace": "Net 45"}]}})
    finally:
        os.chmod(doc, stat.S_IREAD | stat.S_IWRITE)
    assert is_err and payload["error"]["code"] == "PROTECTED", payload
    msg = payload["error"]["message"]
    assert msg.startswith("Not saved: Supplier Agreement.docx is read-only in Windows"), msg
    assert ('tell the user: "The change is in Supplier Agreement - copy.docx, because '
            'Supplier Agreement.docx is read-only."') in msg, msg
