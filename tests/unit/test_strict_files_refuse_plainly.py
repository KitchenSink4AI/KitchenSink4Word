"""A Strict Open XML file is refused plainly, by reads and edits alike.

Word opens a file saved as "Strict Open XML Document" cleanly. This server
reads and writes the Transitional vocabulary only: the reads refused with
"document.xml has no w:body", which blames the file, while set_track_changes
"succeeded" by writing a Transitional element into the Strict settings part,
which Word ignores, and diagnose_document said nothing at all. Every call now
names the format and what to do, and nothing is written.

Made-up document only."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.errors import UnsupportedStructure
from word_mcp.core.package import DocxPackage
from word_mcp.ops import diagnostics, read


def _strict(tmp_path):
    return cs.build(tmp_path / "strict.docx", cs.p("Strict conformance body text."), ns=cs.WS, rns=cs.RS,
                    with_styles=False)


def test_a_read_names_the_strict_format(tmp_path):
    with pytest.raises(UnsupportedStructure, match="Strict Open XML"):
        read.get_paragraphs(DocxPackage(_strict(tmp_path)))


def test_an_edit_refuses_and_writes_nothing(tmp_path):
    path = _strict(tmp_path)
    before = path.read_bytes()
    with pytest.raises(UnsupportedStructure, match="Strict Open XML"):
        srv.set_track_changes(str(path), True, backup=False)
    assert path.read_bytes() == before


def test_diagnose_says_what_it_cannot_check(tmp_path):
    report = diagnostics.diagnose_document(DocxPackage(_strict(tmp_path)))
    assert report["ok"] is True          # Word opens it
    assert [p["category"] for p in report["problems"]] == ["strict_format"]
