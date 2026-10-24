"""define_style (and every character-formatting route) refuses a font size
outside Word's 1 to 1638 points in plain words, and nothing is written.
Before, 0 and 5000 were stored (as 0 and 10,000 half-points). File mode;
starts no Word."""

from __future__ import annotations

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


@pytest.mark.parametrize("size", [0, 0.5, 1639, 5000, -12])
def test_define_style_refuses_a_size_outside_words_limits(harness, tmp_path, size):
    doc = _doc(tmp_path / "s.docx", ["Text."])
    before = open(doc, "rb").read()
    payload, is_err, _ = harness.call("word_format", {"op": "define_style", "args": {
        "file_path": doc, "style_id": "Big", "name": "Big", "backup": False,
        "character_formatting": {"size_pt": size}}})
    assert is_err and payload["error"]["code"] == "BAD_PARAMS", payload
    assert "size_pt must be from 1 to 1638 points" in payload["error"]["message"]
    assert open(doc, "rb").read() == before


@pytest.mark.parametrize("size", [1, 1638, 11.5])
def test_define_style_takes_sizes_inside_words_limits(harness, tmp_path, size):
    doc = _doc(tmp_path / "s2.docx", ["Text."])
    payload, is_err, _ = harness.call("word_format", {"op": "define_style", "args": {
        "file_path": doc, "style_id": "Ok", "name": "Ok", "backup": False,
        "character_formatting": {"size_pt": size}}})
    assert not is_err, payload
