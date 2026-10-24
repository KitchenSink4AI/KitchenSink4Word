"""list_elements section_blocks reads a long document in one pass.

Each heading's block (the heading and everything up to the next heading of
the same or a higher level) was found by searching the whole body again for
the heading's text, block by block: on a 300-page document the list took
13.8 seconds while every other read took under one. One pass now gives the
same blocks.

Made-up documents only."""

from __future__ import annotations

import time

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.errors import AmbiguousTarget
from word_mcp.core.package import DocxPackage
from word_mcp.ops import structure


def _heading(text, level):
    return ('<w:p><w:pPr><w:pStyle w:val="Heading%d"/></w:pPr><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>'
            % (level, text))


TABLE = ('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>'
         '<w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
BREAK = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr></w:p>'


def _doc(tmp_path, headings, body_per_heading=9):
    parts = []
    for i in range(headings):
        level = (1, 2, 2, 3)[i % 4]
        name = "Repeated topic" if i in (5, 17) else "Made-up topic %d" % i
        parts.append(_heading(name, level))
        parts.extend(cs.p("Made-up body line %d of topic %d." % (j, i)) for j in range(body_per_heading))
        if i % 25 == 3:
            parts.append(TABLE)
        if i % 60 == 30:
            parts.append(BREAK)
    return cs.build(tmp_path / ("long_%d.docx" % headings), "".join(parts), with_styles=False,
                    extra={"word/styles.xml": cs.STYLES.replace(
                        "</w:styles>", '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/>'
                        '<w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style></w:styles>')
                        % cs.W},
                    rels=[("rIdS", "styles", "styles.xml")],
                    ct=[("/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml")])


def _one_by_one(pkg):
    """The blocks as _section_block reads them, heading by heading."""
    from word_mcp.ops.read import get_outline

    out = []
    for h in get_outline(pkg):
        try:
            out.append({"heading": h["text"], "level": h["level"],
                        "elements": len(structure._section_block(pkg, h["text"]))})
        except AmbiguousTarget:
            out.append({"heading": h["text"], "level": h["level"], "elements": None,
                        "note": "duplicate heading text; not addressable by name"})
    return out


def test_the_blocks_are_the_ones_section_block_reads(tmp_path):
    pkg = DocxPackage(_doc(tmp_path, 70))
    blocks = structure.list_section_blocks(pkg)
    assert blocks == _one_by_one(pkg)
    assert [b["elements"] for b in blocks if b["heading"] == "Repeated topic"] == [None, None]
    assert blocks[0] == {"heading": "Made-up topic 0", "level": 1, "elements": 41}


def test_a_long_document_lists_its_blocks_in_well_under_a_second_per_hundred_pages(tmp_path):
    path = _doc(tmp_path, 1200)
    start = time.perf_counter()
    out = srv.list_elements(str(path), "section_blocks")
    seconds = time.perf_counter() - start
    assert out["count"] == 1200
    assert seconds < 4.0, "section_blocks took %.1f s on 13,000 body elements" % seconds
