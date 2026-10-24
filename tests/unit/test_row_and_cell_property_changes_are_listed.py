"""Tracked table-property changes are listed and counted.

Word tracks a change to a row's properties (w:trPrChange), a cell's
(w:tcPrChange), a table's exceptions (w:tblPrExChange) or grid
(w:tblGridChange), a merge of cells (w:cellMerge) and an old numbering
(w:numberingChange). Accept All and Reject All already resolved them, but
get_tracked_changes, get_revision_report and get_document_info left them out,
so a document whose only change was "row can't split" read as having none
while Word counted one.

Made-up document: one table whose row property was changed with tracking on."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read


def _table(row_extra: str = "", cell_extra: str = "") -> str:
    return ('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/>'
            '</w:tblGrid><w:tr><w:trPr><w:cantSplit/>%s</w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>%s'
            '</w:tcPr>%s</w:tc></w:tr></w:tbl>' % (row_extra, cell_extra, cs.p("Row whose property was changed.")))


def test_a_tracked_row_property_change_is_listed_and_counted(tmp_path):
    body = _table('<w:trPrChange w:id="6" %s><w:trPr/></w:trPrChange>' % cs.D) + cs.p("After the table.")
    pkg = DocxPackage(cs.build(tmp_path / "row.docx", body, settings="<w:trackRevisions/>"))
    changes = read.get_tracked_changes(pkg)
    assert [(c["type"], c["author"]) for c in changes] == [("format_change_row", "Sample Editor")]
    assert read.get_document_info(pkg)["revisions"] == 1
    assert read.revision_summary(pkg)["by_type"] == {"format_change_row": 1}


def test_cell_merge_and_cell_property_changes_are_listed(tmp_path):
    cell = ('<w:tcPrChange w:id="7" %s><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr></w:tcPrChange>'
            '<w:cellMerge w:id="8" w:vMerge="cont" %s/>' % (cs.D, cs.D))
    pkg = DocxPackage(cs.build(tmp_path / "cell.docx", _table(cell_extra=cell)))
    types = sorted(c["type"] for c in read.get_tracked_changes(pkg))
    assert types == ["cell_merge", "format_change_cell"]
