"""Rows and cells inside content controls read and write where Word shows them.

A repeating section wraps each row of a table in a content control (w:sdt),
and a control can wrap a single cell. get_table, find_text and the view
walked only the direct w:tr and w:tc children, so those rows and cells were
invisible, and set_cells counted rows without them: row 0 in the answer was
a row Word shows further down, so a write landed in the wrong cell.

Made-up table: row 0 inside a control ("Row in a control" | "its value"),
row 1 with its first cell inside a control ("Cell in a control" | "plain
cell")."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp.core.errors import UnsupportedStructure
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read, tables, view

GRID = ('<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/>'
        '<w:gridCol w:w="3000"/></w:tblGrid>')
BODY = ('<w:tbl>' + GRID
        + '<w:sdt><w:sdtPr><w:id w:val="80"/></w:sdtPr><w:sdtContent><w:tr><w:tc>%s</w:tc><w:tc>%s</w:tc>'
          '</w:tr></w:sdtContent></w:sdt>'
          '<w:tr><w:sdt><w:sdtPr><w:id w:val="81"/></w:sdtPr><w:sdtContent><w:tc>%s</w:tc></w:sdtContent>'
          '</w:sdt><w:tc>%s</w:tc></w:tr></w:tbl>'
        % (cs.p("Row in a control"), cs.p("its value"), cs.p("Cell in a control"), cs.p("plain cell"))
        + cs.p("After the table."))
SHOWN = [["Row in a control", "its value"], ["Cell in a control", "plain cell"]]


def _doc(tmp_path):
    return cs.build(tmp_path / "rows.docx", BODY)


def _texts(table):
    return [[c["text"] for c in row] for row in table["cells"]]


def test_get_table_shows_every_row_and_cell(tmp_path):
    t = read.get_table(DocxPackage(_doc(tmp_path)), 0)
    assert t["rows"] == 2
    assert _texts(t) == SHOWN


def test_set_cells_writes_the_cell_word_shows_at_that_place(tmp_path):
    path = _doc(tmp_path)
    pkg = DocxPackage(path)
    tables.set_cells(pkg, 0, [{"row": 0, "cell": 0, "text": "Written here"},
                              {"row": 1, "cell": 0, "text": "And here"}])
    pkg.save()
    assert _texts(read.get_table(DocxPackage(path), 0)) == [["Written here", "its value"],
                                                            ["And here", "plain cell"]]


def test_find_text_finds_text_in_a_wrapped_cell(tmp_path):
    hits = read.find_text(DocxPackage(_doc(tmp_path)), "Cell in a control")
    assert len(hits) == 1
    loc = hits[0]
    assert (loc.get("table_index"), loc.get("row"), loc.get("cell")) == (0, 1, 0)


def test_the_view_shows_the_wrapped_rows(tmp_path):
    out = view.get_document_view(DocxPackage(_doc(tmp_path)))
    text = out["view"] if isinstance(out, dict) else str(out)
    for word in ("Row in a control", "its value", "Cell in a control"):
        assert word in text


def test_a_structural_change_to_such_a_table_refuses_with_the_reason(tmp_path):
    pkg = DocxPackage(_doc(tmp_path))
    with pytest.raises(UnsupportedStructure, match="content control"):
        tables.delete_rows(pkg, 0, 0)
