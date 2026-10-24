"""get_document_info counts sections as Word does.

A tracked change to a section's page setup keeps the old setup inside
w:sectPrChange, as a w:sectPr of its own. The count took every w:sectPr in
the body, so a document with one tracked page-setup change reported one
section too many, while list_elements sections counted right.

Made-up document: two sections, the first one's page size changed with
tracking on. Word counts 2."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read


def test_a_tracked_page_setup_change_is_not_a_section(tmp_path):
    body = (cs.p("Only paragraph of the page-size sample.")
            + '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:sectPrChange w:id="5" %s>'
              '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:sectPrChange></w:sectPr></w:pPr></w:p>'
            % cs.D + cs.p("Second section text."))
    path = cs.build(tmp_path / "sections.docx", body)
    assert read.get_document_info(DocxPackage(path))["sections"] == 2
