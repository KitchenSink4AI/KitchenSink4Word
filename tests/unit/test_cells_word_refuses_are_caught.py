"""A table cell or row Word refuses is called unhealthy.

A cell must end with a paragraph and a row must hold a cell; Word refuses a
file with a cell that has no paragraph (or ends with a nested table) or a
row with no cell, while diagnose_document said healthy and validate passed
(measured in Word on made-up files). A table with no row opens clean (Word
drops it) and stays healthy.

Made-up documents only."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.package import DocxPackage
from word_mcp.ops import diagnostics

GRID = '<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>'
INNER = '<w:tbl>%s<w:tr><w:tc>%s</w:tc></w:tr></w:tbl>' % (GRID, cs.p("Inner cell"))
REFUSED = {
    "cell_without_paragraph": '<w:tbl>%s<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr></w:tc></w:tr></w:tbl>' % GRID,
    "cell_with_only_a_bookmark": ('<w:tbl>%s<w:tr><w:tc><w:bookmarkStart w:id="3" w:name="B"/><w:bookmarkEnd w:id="3"/>'
                                  '</w:tc></w:tr></w:tbl>' % GRID),
    "cell_ending_with_a_table": '<w:tbl>%s<w:tr><w:tc>%s%s</w:tc></w:tr></w:tbl>' % (GRID, cs.p("Outer cell"), INNER),
    "row_without_cell": ('<w:tbl>%s<w:tr><w:tc>%s</w:tc></w:tr><w:tr><w:trPr><w:cantSplit/></w:trPr></w:tr></w:tbl>'
                         % (GRID, cs.p("Only cell"))),
}
OPENS = {
    "nested_table_then_paragraph": '<w:tbl>%s<w:tr><w:tc>%s%s</w:tc></w:tr></w:tbl>' % (GRID, INNER, cs.p("Outer cell")),
    "table_without_row": '<w:tbl>%s</w:tbl>' % GRID,
    "cell_in_a_content_control": ('<w:tbl>%s<w:tr><w:sdt><w:sdtPr><w:id w:val="81"/></w:sdtPr><w:sdtContent><w:tc>%s'
                                  '</w:tc></w:sdtContent></w:sdt></w:tr></w:tbl>' % (GRID, cs.p("Wrapped cell"))),
}


@pytest.mark.parametrize("name", sorted(REFUSED))
def test_a_cell_or_row_word_refuses_is_unhealthy(tmp_path, name):
    path = cs.build(tmp_path / "cell.docx", REFUSED[name] + cs.p("After."))
    report = diagnostics.diagnose_document(DocxPackage(path))
    assert report["ok"] is False
    assert any(p["category"] == "word_refuses" for p in report["problems"])
    assert srv.validate(str(path))["results"]["core"]["passed"] is False


@pytest.mark.parametrize("name", sorted(OPENS))
def test_a_table_word_opens_stays_healthy(tmp_path, name):
    path = cs.build(tmp_path / "cell.docx", OPENS[name] + cs.p("After."))
    report = diagnostics.diagnose_document(DocxPackage(path))
    assert not [p for p in report["problems"] if p["category"] == "word_refuses"]
