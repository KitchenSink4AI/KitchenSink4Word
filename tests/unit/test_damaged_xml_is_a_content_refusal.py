"""A part that is not well-formed XML is refused as damaged content, not as a
bad call.

The reads answered BAD_PARAMS for a document whose main part is cut off
mid-element, which tells the caller to fix the arguments. They now refuse
as content (UNSUPPORTED_CONTENT, DocumentCorrupt), naming the part and what
to do; diagnose_document already said healthy=false.

Made-up document only."""

from __future__ import annotations

import zipfile

import pytest

import corpus_shapes as cs
from word_mcp.core.errors import DocumentCorrupt
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read


def test_a_cut_off_main_part_is_refused_as_damaged(tmp_path):
    good = cs.build(tmp_path / "good.docx", cs.p("Paragraph that will be cut off."))
    bad = tmp_path / "damaged.docx"
    with zipfile.ZipFile(good) as src, zipfile.ZipFile(bad, "w") as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "word/document.xml":
                data = data[: data.index(b"</w:t>")]
            dst.writestr(item, data)
    with pytest.raises(DocumentCorrupt, match="word/document.xml .* not well-formed XML"):
        read.get_paragraphs(DocxPackage(bad))
