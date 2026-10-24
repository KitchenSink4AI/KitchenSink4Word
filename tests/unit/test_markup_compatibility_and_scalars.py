"""Inactive markup is not read as content, and malformed numbers are refused in words.

Markup compatibility (ECMA-376 Part 3): of an mc:AlternateContent, a reader
acts on the FIRST mc:Choice whose Requires names only namespaces it
understands, else on the mc:Fallback. The text-box reader listed every box
outside a Fallback, so a Choice that requires a namespace nobody here knows
became a second box, and a box that only its Fallback holds was read from the
inactive Choice. Elements from a namespace the document declares ignorable are
not Word's paragraphs, tables, text or breaks, but the body and run readers
matched p, tbl, t and br by local name alone, so such an element shifted every
paragraph number and its words showed up in the text.

Malformed numbers: a table cell's w:gridSpan or a grid column's w:w that is
not a number raised the engine's ValueError. A span below 1 or a width that is
not a whole number of twips (or a measure with its unit, which the standard
allows) is now refused with a sentence naming the table, and a width written
with its unit is read. Every document is made up and built in code.
"""
from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

from word_mcp import server as srv
from word_mcp.core.errors import DocumentCorrupt

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
V = "urn:schemas-microsoft-com:vml"
FUTURE = "urn:ks4corpus:future"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
NS = (f'xmlns:w="{W}" xmlns:r="{R}" xmlns:mc="{MC}" xmlns:wps="{WPS}" xmlns:wp="{WP}" '
      f'xmlns:a="{A}" xmlns:v="{V}" xmlns:x="{FUTURE}" mc:Ignorable="x"')


def _doc(path: Path, body: str) -> str:
    parts = {
        "[Content_Types].xml": (
            f'{DECL}<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.'
            'openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType='
            '"application/xml"/><Override PartName="/word/document.xml" ContentType="application/'
            'vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
        "_rels/.rels": (f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" '
                        f'Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>'),
        "word/document.xml": (f"{DECL}<w:document {NS}><w:body>{body}<w:sectPr/></w:body>"
                              "</w:document>"),
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return str(path)


def _p(text: str) -> str:
    return f'<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'


def _box(text: str) -> str:
    return f"<w:txbxContent>{_p(text)}</w:txbxContent>"


def _drawing(name: str, text: str) -> str:
    return (f'<w:drawing><wp:anchor><wp:docPr id="1" name="{name}"/><a:graphic><a:graphicData>'
            f"<wps:wsp><wps:txbx>{_box(text)}</wps:txbx></wps:wsp></a:graphicData></a:graphic>"
            "</wp:anchor></w:drawing>")


def _pict(text: str) -> str:
    return f'<w:pict><v:shape id="b1"><v:textbox>{_box(text)}</v:textbox></v:shape></w:pict>'


def _host(*branches: str) -> str:
    return (f'<w:p><w:r><w:t>Made-up host line.</w:t></w:r><w:r><mc:AlternateContent>'
            f'{"".join(branches)}</mc:AlternateContent></w:r></w:p>')


def _boxes(f):
    out = srv.get_text(f, textbox=True, live="off")
    return [b["text"] for b in out["boxes"]]


# ------------------------------------------------------------------ choices


def test_a_choice_that_requires_an_unknown_namespace_is_not_a_second_box(tmp_path):
    f = _doc(tmp_path / "two.docx", _host(
        f'<mc:Choice Requires="x">{_drawing("Future", "Made-up future box")}</mc:Choice>',
        f'<mc:Choice Requires="wps">{_drawing("Modern", "Made-up modern box")}</mc:Choice>',
        f"<mc:Fallback>{_pict('Made-up modern box')}</mc:Fallback>"))
    assert _boxes(f) == ["Made-up modern box"]


def test_a_box_only_its_fallback_can_show_is_read_from_the_fallback(tmp_path):
    f = _doc(tmp_path / "fallback.docx", _host(
        f'<mc:Choice Requires="x">{_drawing("Future", "Made-up future box")}</mc:Choice>',
        f"<mc:Fallback>{_pict('Made-up fallback box')}</mc:Fallback>"))
    assert _boxes(f) == ["Made-up fallback box"]


def test_an_edit_writes_the_active_box_and_its_fallback_and_leaves_the_inactive_choice(tmp_path):
    f = _doc(tmp_path / "edit.docx", _host(
        f'<mc:Choice Requires="x">{_drawing("Future", "Made-up future box")}</mc:Choice>',
        f'<mc:Choice Requires="wps">{_drawing("Modern", "Made-up modern box")}</mc:Choice>',
        f"<mc:Fallback>{_pict('Made-up modern box')}</mc:Fallback>"))
    out = srv.set_textbox_text(f, 0, "Made-up new words")
    assert out["fallback_copy_updated"] is True
    with zipfile.ZipFile(f) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    assert xml.count("Made-up new words") == 2 and "Made-up future box" in xml
    assert _boxes(f) == ["Made-up new words"]


def test_an_edit_of_a_box_read_from_its_fallback_writes_it_once(tmp_path):
    f = _doc(tmp_path / "fbedit.docx", _host(
        f'<mc:Choice Requires="x">{_drawing("Future", "Made-up future box")}</mc:Choice>',
        f"<mc:Fallback>{_pict('Made-up fallback box')}</mc:Fallback>"))
    out = srv.set_textbox_text(f, 0, "Made-up new words")
    assert out["fallback_copy_updated"] is False
    assert _boxes(f) == ["Made-up new words"]


# ------------------------------------------------------- ignorable lookalikes


def _lookalikes(tmp_path):
    body = (_p("Made-up first line.")
            + '<x:p><w:r><w:t>Made-up foreign line.</w:t></w:r></x:p>'
            + '<x:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></x:tbl>'
            + '<w:p><w:r><w:t xml:space="preserve">Made-up second line.</w:t>'
              '<x:t>hidden words</x:t><x:br/><x:tab/></w:r></w:p>')
    return _doc(tmp_path / "lookalike.docx", body)


def test_foreign_paragraphs_and_tables_are_not_counted(tmp_path):
    f = _lookalikes(tmp_path)
    info = srv.get_document_info(f, live="off")
    assert (info["paragraphs"], info["tables"]) == (2, 0), info
    assert [p["text"] for p in srv.get_text(f, live="off")] == [
        "Made-up first line.", "Made-up second line."]


def test_an_edit_addresses_the_documents_own_paragraphs(tmp_path):
    f = _lookalikes(tmp_path)
    srv.insert_paragraphs(f, [{"text": "Made-up inserted line."}], location={"paragraph": 0},
                          live="off")
    texts = [p["text"] for p in srv.get_text(f, live="off")]
    assert texts == ["Made-up first line.", "Made-up inserted line.", "Made-up second line."]
    with zipfile.ZipFile(f) as z:
        assert "Made-up foreign line." in z.read("word/document.xml").decode("utf-8")


# ------------------------------------------------------------ malformed numbers


def _table(tmp_path, *, span="2", width="2400", name="t.docx"):
    tc = '<w:tc><w:tcPr>{}</w:tcPr><w:p><w:r><w:t>Made-up cell</w:t></w:r></w:p></w:tc>'
    gs = f'<w:gridSpan w:val="{span}"/>' if span is not None else '<w:gridSpan/>'
    tbl = (f'<w:tbl><w:tblGrid><w:gridCol w:w="{width}"/><w:gridCol w:w="2400"/></w:tblGrid>'
           f"<w:tr>{tc.format(gs)}</w:tr><w:tr>{tc.format('')}{tc.format('')}</w:tr></w:tbl>")
    return _doc(tmp_path / name, _p("Made-up intro.") + tbl + _p("Made-up outro."))


@pytest.mark.parametrize("span", ["banana", "", "0", "-1", "1.5"])
def test_a_column_span_that_is_not_a_count_is_refused_in_words(tmp_path, span):
    f = _table(tmp_path, span=span)
    for call in (lambda: srv.get_table(f, 0),
                 lambda: srv.modify_table_structure(f, 0, "insert", target="columns", at=1)):
        with pytest.raises(DocumentCorrupt) as caught:
            call()
        said = str(caught.value)
        assert "Table 0" in said and "span" in said and "Nothing was changed" in said, said


@pytest.mark.parametrize("width", ["banana", "", "12.5"])
def test_a_column_width_that_is_not_a_measure_is_refused_in_words(tmp_path, width):
    f = _table(tmp_path, width=width)
    with pytest.raises(DocumentCorrupt) as caught:
        srv.get_table(f, 0)
    said = str(caught.value)
    assert "Table 0" in said and "width" in said and "Nothing was changed" in said, said


@pytest.mark.parametrize("width,twips", [("1in", 1440), ("2.54cm", 1440), ("72pt", 1440),
                                         (" 720 ", 720), ("1440", 1440)])
def test_a_width_with_its_unit_is_read(tmp_path, width, twips):
    f = _table(tmp_path, width=width)
    assert srv.get_table(f, 0)["grid_widths_twips"][0] == twips


def test_a_span_without_a_value_counts_one(tmp_path):
    f = _table(tmp_path, span=None)
    table = srv.get_table(f, 0)
    assert table["has_merges"] is False and len(table["cells"][0]) == 1, table
