"""A table number names the same table in every operation that takes one.

get_table, list_elements tables and the edit operations number the tables the
way Word's own Tables collection does: document order, a table inside a
content control, custom XML markup or a compatibility branch counted in its
place. copy_table (the source table) and add_caption (the table to caption)
still counted only the direct body tables, so after the numbering change
copy_table(1) silently copied a different table than get_table(1) names and
add_caption(1) refused a table get_table(1) reads.

Made-up documents only."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp.core.errors import TargetNotFound, WordMcpError
from word_mcp.core.package import DocxPackage
from word_mcp.ops import assembly, fields, read

GRID = ('<w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/>'
        '<w:gridCol w:w="3000"/></w:tblGrid>')


def _tbl(a, b):
    return '<w:tbl>%s<w:tr><w:tc>%s</w:tc><w:tc>%s</w:tc></w:tr></w:tbl>' % (GRID, cs.p(a), cs.p(b))


def _wrap(kind, t):
    if kind == "control":
        return '<w:sdt><w:sdtPr><w:id w:val="90"/></w:sdtPr><w:sdtContent>' + t + '</w:sdtContent></w:sdt>'
    if kind == "custom_xml":
        return '<w:customXml w:uri="urn:synthetic" w:element="table">' + t + '</w:customXml>'
    return ('<mc:AlternateContent><mc:Choice Requires="unknown"><w:p/></mc:Choice>'
            '<mc:Fallback>' + t + '</mc:Fallback></mc:AlternateContent>')


KINDS = ("control", "custom_xml", "alternate")


def _source(tmp_path, kind, name="source.docx"):
    body = (cs.p("Start") + _tbl("FIRST-A", "FIRST-B") + _wrap(kind, _tbl("WRAPPED-A", "WRAPPED-B"))
            + _tbl("LAST-A", "LAST-B") + cs.p("End"))
    return cs.build(tmp_path / name, body)


def _texts(t):
    return [[c["text"] for c in row] for row in t["cells"]]


@pytest.mark.parametrize("kind", KINDS)
def test_copy_table_copies_the_table_get_table_names(tmp_path, kind):
    src = _source(tmp_path, kind)
    source = DocxPackage(src)
    for n, first in ((0, "FIRST-A"), (1, "WRAPPED-A"), (2, "LAST-A")):
        assert _texts(read.get_table(source, n))[0][0] == first
        dst = cs.build(tmp_path / f"dst{n}.docx", cs.p("Destination"))
        pkg = DocxPackage(dst)
        result = assembly.copy_table(pkg, str(src), n, at_end=True)
        pkg.save()
        assert result["source_table_index"] == n
        copied = DocxPackage(dst)
        assert _texts(read.get_table(copied, 0))[0][0] == first, (kind, n)


@pytest.mark.parametrize("kind", KINDS)
def test_copy_table_range_counts_every_table_word_shows(tmp_path, kind):
    src = _source(tmp_path, kind)
    pkg = DocxPackage(cs.build(tmp_path / "d.docx", cs.p("Destination")))
    with pytest.raises(TargetNotFound) as e:
        assembly.copy_table(pkg, str(src), 3, at_end=True)
    assert "3 table" in str(e.value) and "0-2" in str(e.value)


@pytest.mark.parametrize("kind", KINDS)
def test_a_caption_goes_on_the_table_the_number_names_or_is_refused_by_name(tmp_path, kind):
    path = _source(tmp_path, kind)
    pkg = DocxPackage(path)
    fields.add_caption(pkg, table_index=2, label="Table", text="Last one")
    body = pkg.body()
    kids = list(body)
    last = [k for k in kids if k.tag == read.qn("w:tbl")][-1]
    assert "Last one" in "".join(last.getprevious().itertext())
    pkg = DocxPackage(path)
    before = len(list(pkg.body().iter()))
    with pytest.raises(WordMcpError) as e:
        fields.add_caption(pkg, table_index=1, label="Table", text="Wrapped one")
    msg = str(e.value)
    assert "table 1" in msg and "inside" in msg
    assert len(list(pkg.body().iter())) == before
