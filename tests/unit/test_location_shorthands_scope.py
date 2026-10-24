"""The location shorthands ({"search": "text"}, {"after_heading": "x"},
{"header": 0}) are read only inside the arguments that hold a location.

The defect: the shorthands were applied to every object in every call, so
ordinary keys with the same names were rewritten. fill_template's data
{"header": "Quarterly"} filled {{header}} with the text
"{'ref_type': 'Quarterly'}" and answered ok; margins_pt {"header": 36}
refused; move_section's after_heading text always refused. File mode only;
starts no Word.
"""

from __future__ import annotations

import re
import zipfile

import pytest

import family_harness as fh


@pytest.fixture(scope="module")
def harness():
    return fh.start()


def _text(p) -> str:
    with zipfile.ZipFile(p) as z:
        xml = z.read("word/document.xml").decode("utf8")
    return "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml))


def test_fill_template_keeps_data_named_like_a_location(harness, tmp_path):
    p = str(tmp_path / "t.docx")
    harness.call("word_document", {"op": "create_document", "args": {"file_path": p}})
    harness.call("word_edit", {"op": "insert_paragraphs", "args": {"file_path": p, "backup": False, "paragraphs": [
        {"text": "H={{header}} F={{footer}} S={{search}} A={{after_heading}}"}]}})
    payload, is_err, _ = harness.call("word_document", {"op": "fill_template", "args": {
        "file_path": p, "backup": False,
        "data": {"header": "Quarterly", "footer": "Page", "search": "Found", "after_heading": "Methods"}}})
    assert not is_err, payload
    assert "H=Quarterly F=Page S=Found A=Methods" in _text(p)
    assert "normalized_from" not in payload, payload


def test_header_and_footer_margins_are_margins(harness, tmp_path):
    p = str(tmp_path / "m.docx")
    harness.call("word_document", {"op": "create_document", "args": {"file_path": p}})
    payload, is_err, _ = harness.call("word_structure", {"op": "set_section_properties", "args": {
        "file_path": p, "backup": False, "margins_pt": {"header": 36, "footer": "18pt"}}})
    assert not is_err, payload
    assert payload["state"]["margins_pt"]["header"] == 36.0
    assert payload["state"]["margins_pt"]["footer"] == 18.0


def test_move_section_after_heading_is_heading_text(harness, tmp_path):
    p = str(tmp_path / "s.docx")
    harness.call("word_document", {"op": "create_document", "args": {"file_path": p}})
    harness.call("word_edit", {"op": "insert_paragraphs", "args": {"file_path": p, "backup": False, "paragraphs": [
        {"text": "One", "heading_level": 1}, {"text": "a"}, {"text": "Two", "heading_level": 1}, {"text": "b"}]}})
    payload, is_err, _ = harness.call("word_structure", {"op": "move_section", "args": {
        "file_path": p, "backup": False, "heading_text": "One", "after_heading": "Two"}})
    assert not is_err, payload
    assert _text(p).index("Two") < _text(p).index("One")


def test_shorthands_still_work_in_a_location(harness, tmp_path):
    p = str(tmp_path / "l.docx")
    harness.call("word_document", {"op": "create_document", "args": {"file_path": p}})
    harness.call("word_edit", {"op": "insert_paragraphs", "args": {"file_path": p, "backup": False,
                                                                     "paragraphs": [{"text": "Anchor here."}]}})
    payload, is_err, _ = harness.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": p, "backup": False, "paragraphs": [{"text": "After it."}],
        "location": {"search": "Anchor here.", "position": "after"}}})
    assert not is_err, payload
    assert payload["normalized_from"]["args"]["location"] == {"search": "Anchor here.", "position": "after"}
    payload, is_err, _ = harness.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": p, "backup": False, "paragraphs": [{"text": "In the header."}], "location": {"header": 0}}})
    assert not is_err, payload
    assert payload["header"]["ref_type"] == "default"
