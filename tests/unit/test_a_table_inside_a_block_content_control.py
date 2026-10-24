"""A table inside a block-level content control is read and edited where Word shows it.

A form section, a cover block or a quoted block is often a content control
around whole paragraphs and tables. get_document_view showed such a table
("[control] table 2x2"), but get_table, list_elements tables and
get_document_info did not count it, so a table_index edit could not reach it
and the word count dropped its text.

Numbering (the same as Word's own Tables collection, and as the open-document
route): tables count in document order, a table inside a control, custom XML
markup or an alternate-content branch among them. A body-level table after
such a table therefore has the next number. Paragraph numbers are unchanged:
a paragraph inside a control still has no number.

Made-up documents only."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read, stats, tables, view

GRID = ('<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/>'
        '<w:gridCol w:w="3000"/></w:tblGrid>')


def _tbl(a, b):
    return '<w:tbl>%s<w:tr><w:tc>%s</w:tc><w:tc>%s</w:tc></w:tr></w:tbl>' % (GRID, cs.p(a), cs.p(b))


BODY = (cs.p("Intro") + _tbl("First A", "First B")
        + cs.p("Between")
        + '<w:sdt><w:sdtPr><w:id w:val="90"/><w:alias w:val="Form block"/></w:sdtPr><w:sdtContent>'
        + cs.p("Inside the control") + _tbl("Control A", "Control B") + cs.p("After the table inside")
        + '</w:sdtContent></w:sdt>'
        + _tbl("Last A", "Last B") + cs.p("End"))


def _path(tmp_path):
    return cs.build(tmp_path / "ctl.docx", BODY)


def _texts(t):
    return [[c["text"] for c in row] for row in t["cells"]]


def test_the_counts_include_the_table(tmp_path):
    pkg = DocxPackage(_path(tmp_path))
    assert read.get_document_info(pkg)["tables"] == 3
    assert [t["index"] for t in read.list_tables(pkg)] == [0, 1, 2]


def test_get_table_reads_each_table_by_its_number(tmp_path):
    pkg = DocxPackage(_path(tmp_path))
    assert _texts(read.get_table(pkg, 0)) == [["First A", "First B"]]
    assert _texts(read.get_table(pkg, 1)) == [["Control A", "Control B"]]
    assert _texts(read.get_table(pkg, 2)) == [["Last A", "Last B"]]


def test_the_listing_says_where_the_table_sits(tmp_path):
    listed = read.list_tables(DocxPackage(_path(tmp_path)))
    assert [t.get("inside") for t in listed] == [None, "content_control", None]


def test_the_word_count_counts_its_words(tmp_path):
    words = stats.word_count(DocxPackage(_path(tmp_path)))["totals"]["words"]
    # Intro, First A/B (4), Between, Inside the control (3), Control A/B (4), After the table inside (4),
    # Last A/B (4), End
    assert words == 1 + 4 + 1 + 3 + 4 + 4 + 4 + 1


def test_the_view_gives_the_number_that_reaches_it(tmp_path):
    text = view.get_document_view(DocxPackage(_path(tmp_path)))["view"]
    line = next(x for x in text.splitlines() if x.startswith("[control] table"))
    assert "table_index 1" in line


def test_a_cell_edit_by_number_reaches_the_table(tmp_path):
    path = _path(tmp_path)
    pkg = DocxPackage(path)
    tables.set_cells(pkg, 1, [{"row": 0, "cell": 1, "text": "Changed"}])
    pkg.save()
    again = DocxPackage(path)
    assert _texts(read.get_table(again, 1)) == [["Control A", "Changed"]]
    assert _texts(read.get_table(again, 0)) == [["First A", "First B"]]
    assert _texts(read.get_table(again, 2)) == [["Last A", "Last B"]]


def test_deleting_it_leaves_the_control_and_the_other_tables(tmp_path):
    path = _path(tmp_path)
    pkg = DocxPackage(path)
    tables.delete_table(pkg, 1)
    pkg.save()
    again = DocxPackage(path)
    assert [t["index"] for t in read.list_tables(again)] == [0, 1]
    assert _texts(read.get_table(again, 1)) == [["Last A", "Last B"]]
    assert any("Inside the control" == p["text"] for p in read.get_paragraphs(again, include_sdt=True))


def test_a_row_added_by_number_lands_in_the_control_table(tmp_path):
    path = _path(tmp_path)
    pkg = DocxPackage(path)
    tables.insert_rows(pkg, 1, at=1)
    pkg.save()
    assert len(read.get_table(DocxPackage(path), 1)["cells"]) == 2
    assert len(read.get_table(DocxPackage(path), 0)["cells"]) == 1


def test_the_paragraph_numbers_do_not_move(tmp_path):
    texts = [(p["index"], p["text"]) for p in read.get_paragraphs(DocxPackage(_path(tmp_path)))
             if p["index"] is not None]
    assert [t for _i, t in texts] == ["Intro", "Between", "End"]
    assert [i for i, _t in texts] == [0, 1, 2]
