"""Paragraphs inside block-level wrappers read where Word shows them.

Word shows the paragraphs of a block-level content control, of custom XML
markup (w:customXml) and of the branch of an mc:AlternateContent a current
reader takes as ordinary text. get_text listed content-control paragraphs
after the whole body, out of order, and did not see the other two wrappers
at all; find_text did not find their text.

The paragraphs keep index None (edits address body-level paragraphs) and
say what holds them.

Made-up documents only."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read

SDT = '<w:sdt><w:sdtPr><w:id w:val="71"/></w:sdtPr><w:sdtContent>%s</w:sdtContent></w:sdt>'
WRAPPERS = (cs.p("Before the wrappers.")
            + '<w:customXml w:uri="urn:sample:order" w:element="order">'
            + cs.p("Paragraph inside custom XML markup.") + '</w:customXml>'
            + '<mc:AlternateContent><mc:Choice Requires="w14">' + cs.p("Choice paragraph for newer readers.")
            + '</mc:Choice><mc:Fallback>' + cs.p("Fallback paragraph for older readers.")
            + '</mc:Fallback></mc:AlternateContent>'
            + '<mc:AlternateContent xmlns:zz="urn:sample:future"><mc:Choice Requires="zz">'
            + cs.p("Choice for a reader that does not exist yet.") + '</mc:Choice><mc:Fallback>'
            + cs.p("Fallback a current reader shows.") + '</mc:Fallback></mc:AlternateContent>'
            + cs.p("After the wrappers."))


def _texts(path):
    return [(e["index"], e["text"]) for e in read.get_paragraphs(DocxPackage(path))]


def test_content_control_paragraphs_read_in_document_order(tmp_path):
    body = cs.p("First body paragraph.") + SDT % cs.p("Middle paragraph in a block control.") + cs.p(
        "Last body paragraph.")
    path = cs.build(tmp_path / "order.docx", body)
    assert _texts(path) == [(0, "First body paragraph."), (None, "Middle paragraph in a block control."),
                            (1, "Last body paragraph.")]
    middle = read.get_paragraphs(DocxPackage(path))[1]
    assert middle["in_sdt"] is True


def test_custom_xml_and_alternate_content_paragraphs_are_read(tmp_path):
    path = cs.build(tmp_path / "wrappers.docx", WRAPPERS)
    assert _texts(path) == [
        (0, "Before the wrappers."),
        (None, "Paragraph inside custom XML markup."),
        (None, "Choice paragraph for newer readers."),
        (None, "Fallback a current reader shows."),
        (1, "After the wrappers."),
    ]
    inside = {e["text"]: e.get("inside") for e in read.get_paragraphs(DocxPackage(path))}
    assert inside["Paragraph inside custom XML markup."] == "custom_xml"
    assert inside["Choice paragraph for newer readers."] == "alternate_content"


def test_a_slice_stays_about_body_indexes(tmp_path):
    path = cs.build(tmp_path / "wrappers.docx", WRAPPERS)
    got = read.get_paragraphs(DocxPackage(path), 1, 2)
    assert [(e["index"], e["text"]) for e in got] == [(1, "After the wrappers.")]


def test_find_text_finds_wrapped_text_and_says_where(tmp_path):
    path = cs.build(tmp_path / "wrappers.docx", WRAPPERS)
    hits = read.find_text(DocxPackage(path), "inside custom XML")
    assert len(hits) == 1
    assert hits[0]["paragraph_index"] is None and hits[0]["inside"] == "custom_xml"
    assert read.find_text(DocxPackage(path), "Fallback paragraph for older readers") == []
