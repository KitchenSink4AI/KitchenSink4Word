"""A bare package edits like any document, and a refusal names the document's
cause, not the call.

The smallest package Word opens clean holds the content types, the package
relationships and the main part: no relationships of the main part, no
styles, no settings and no section properties. Edits on it refused with
BAD_PARAMS ("part not in package: word/_rels/document.xml.rels"; "a nested
parameter probably has the wrong shape") or NOT_FOUND ("section 0 out of
range (document has 0)", where Word counts one section), as if the caller had
erred. The main part's relationships and styles are now supplied when the
file lacks them, written only when an edit changes them, with their
relationship and content type; the body's own section is there for the ops
that set it up, as Word has it. A part an op needs that is still missing,
and a re-tracking that cannot place its marks, refuse as the document's
content (UNSUPPORTED_CONTENT), not as a bad call.

Made-up documents only; Word opens every output clean (measured)."""

from __future__ import annotations

import zipfile

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.errors import UnsupportedStructure
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read


def _bare(tmp_path, name="bare.docx"):
    return cs.build(tmp_path / name, cs.p("First made-up line.") + cs.p("Second made-up line."),
                    settings=None, with_rels=False, with_styles=False, sect=False)


def _names(path):
    with zipfile.ZipFile(path) as z:
        return set(z.namelist())


def _types(path):
    return cs.part(path, "[Content_Types].xml")


def test_track_changes_switch_on(tmp_path):
    path = _bare(tmp_path)
    srv.set_track_changes(str(path), True, backup=False)
    assert "trackRevisions" in cs.part(path, "word/settings.xml")
    assert "settings.xml" in cs.part(path, "word/_rels/document.xml.rels")
    assert "/word/settings.xml" in _types(path)


def test_a_heading_style_is_applied_with_a_styles_part_of_its_own(tmp_path):
    path = _bare(tmp_path)
    srv.apply_style(str(path), "Heading 2", range={"start": 0, "end": 0}, backup=False)
    assert 'w:styleId="Heading2"' in cs.part(path, "word/styles.xml")
    assert "styles.xml" in cs.part(path, "word/_rels/document.xml.rels")
    assert "/word/styles.xml" in _types(path)
    assert '<w:pStyle w:val="Heading2"/>' in cs.part(path)


def test_a_header_goes_on_the_one_section(tmp_path):
    path = _bare(tmp_path)
    srv.set_header_footer(str(path), "header", "Made-up header line", backup=False)
    xml = cs.part(path)
    assert "<w:headerReference" in xml
    rels = cs.part(path, "word/_rels/document.xml.rels")
    assert "header" in rels
    assert any(n.startswith("word/header") for n in _names(path))


@pytest.mark.parametrize("call", ["comment", "link", "landscape", "protect"])
def test_other_edits_work(tmp_path, call):
    path = _bare(tmp_path)
    if call == "comment":
        srv.manage_comment(str(path), "add", text="A made-up remark.",
                           location={"search": {"text": "Second made-up"}}, backup=False)
        assert "word/comments.xml" in _names(path)
    elif call == "link":
        srv.insert_hyperlink(str(path), url="https://example.com", at_text="Second", backup=False)
        assert "https://example.com" in cs.part(path, "word/_rels/document.xml.rels")
    elif call == "landscape":
        srv.set_section_properties(str(path), orientation="landscape", backup=False)
        assert 'w:orient="landscape"' in cs.part(path)
    else:
        srv.set_document_protection(str(path), "read_only", backup=False)
        assert "documentProtection" in cs.part(path, "word/settings.xml")


def test_reads_count_the_one_section(tmp_path):
    path = _bare(tmp_path)
    assert srv.get_document_info(str(path))["sections"] == 1


def test_an_edit_that_needs_no_new_part_adds_none(tmp_path):
    path = _bare(tmp_path)
    before = _names(path)
    srv.insert_paragraphs(str(path), [{"text": "A made-up third line."}], location={"paragraph": 1},
                          backup=False)
    assert _names(path) == before
    assert [p["text"] for p in read.get_paragraphs(DocxPackage(path))][-1] == "A made-up third line."


def test_a_retrack_that_cannot_place_its_marks_refuses_as_content(tmp_path, monkeypatch):
    from word_mcp.ops import retrack

    base = cs.build(tmp_path / "base.docx", cs.p("Alpha made-up words stay here."))
    cur = cs.build(tmp_path / "cur.docx", cs.p("Alpha words stay here."))
    real = retrack._spot

    def lost_when_applying(*a, **k):
        # the plan finds its place; putting the marks back then does not
        import inspect
        return None if inspect.stack()[1].function == "_apply_plan" else real(*a, **k)

    monkeypatch.setattr(retrack, "_spot", lost_when_applying)
    with pytest.raises(UnsupportedStructure, match="lost its place"):
        srv.retrack_changes(str(cur), str(base), backup=False)
