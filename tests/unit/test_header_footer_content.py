"""Pictures, tables and paragraphs in a header or footer, read back; and
set_header_footer deleting a header's logo and table and answering ok. Every
call goes through the family surface the way a client makes it."""

from __future__ import annotations

import struct
import zipfile
import zlib
from pathlib import Path

from lxml import etree

import family_harness as fh
from word_mcp import server as srv

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, err


def make_png(path, w=80, h=40, rgb=(30, 60, 200)):
    def chunk(tag, data):
        c = tag + data
        return struct.pack(">I", len(data)) + c + struct.pack(">I", zlib.crc32(c) & 0xFFFFFFFF)
    raw = b"".join(b"\x00" + bytes(rgb) * w for _ in range(h))
    path.write_bytes(b"\x89PNG\r\n\x1a\n"
                     + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return str(path)


def part_xml(path, name) -> etree._Element:
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read(name))


def letterhead(tmp_path) -> tuple[str, str]:
    """A document whose default header holds a logo, a two-cell table and a
    contact line, built through the surface."""
    f = str(tmp_path / "letterhead.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Body"}])
    logo = make_png(tmp_path / "logo.png")
    out, err = call("word_media", "insert_image", file_path=f, image_path=logo,
                    location={"header": {}}, width_pt=120, alignment="left")
    assert not err, out
    out, err = call("word_structure", "create_table", file_path=f,
                    data=[["Larkspur Studio Ltd", "KitchenSink4AI"]], header_row=False,
                    location={"header": {"section": 0, "ref_type": "default"}})
    assert not err, out
    out, err = call("word_edit", "insert_paragraphs", file_path=f,
                    paragraphs=[{"text": "Port Wren, Eastmarch"}], location={"header": {}})
    assert not err, out
    return f, logo


# --------------------------------------------------------------------- headers and footers read back


def test_960_image_table_and_text_go_into_the_header_and_read_back(tmp_path):
    f, _logo = letterhead(tmp_path)
    hf, err = call("word_read", "get_headers_footers", file_path=f)
    assert not err, hf
    [hdr] = hf["headers"]
    assert hdr["sections"] == [{"section": 0, "ref_type": "default"}], hdr
    assert len(hdr.get("images", [])) == 1 and hdr["images"][0]["width_pt"] == 120.0, hdr
    assert hdr.get("tables") == [{"rows": 1, "columns": 2}], hdr
    assert "Port Wren, Eastmarch" in hdr["text"] and "KitchenSink4AI" in hdr["text"]
    part = hdr["part"]
    root = part_xml(f, part)
    # the image's relationship lives in the header's own relationship part
    rels = part_xml(f, part.replace("word/", "word/_rels/") + ".rels")
    assert any(r.get("Target") == "media/image1.png" for r in rels), etree.tostring(rels)
    # the header ends with a paragraph and its text paragraphs carry Header
    blocks = [etree.QName(c).localname for c in root]
    assert blocks[-1] == "p", blocks
    styles = [p.find(f"{{{W_NS}}}pPr/{{{W_NS}}}pStyle") for p in root.findall(f"{{{W_NS}}}p")]
    assert any(s is not None and s.get(f"{{{W_NS}}}val") == "Header" for s in styles)
    # the body was not touched
    assert [p["text"] for p in srv.get_text(f)] == ["Body"]


def test_960_drawing_ids_are_unique_across_body_and_header(tmp_path):
    f, logo = letterhead(tmp_path)
    out, err = call("word_media", "insert_image", file_path=f, image_path=logo)
    assert not err, out
    ids = []
    with zipfile.ZipFile(f) as z:
        for n in z.namelist():
            if n.startswith("word/") and n.endswith(".xml") and "/_rels/" not in n:
                ids += [d.get("id") for d in etree.fromstring(z.read(n)).iter(f"{{{WP_NS}}}docPr")]
    assert len(ids) == 2 and len(set(ids)) == 2, ids


def test_960_position_start_and_an_inner_selector(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    out, err = call("word_edit", "insert_paragraphs", file_path=f,
                    paragraphs=[{"text": "second"}], location={"footer": {}})
    assert not err, out
    assert out["footer"]["created"] is True and out["footer"]["part"].startswith("word/footer")
    out, err = call("word_edit", "insert_paragraphs", file_path=f,
                    paragraphs=[{"text": "first"}],
                    location={"footer": {}, "position": "start"})
    assert not err, out
    out, err = call("word_edit", "insert_paragraphs", file_path=f,
                    paragraphs=[{"text": "between"}],
                    location={"footer": {}, "paragraph": 0, "position": "after"})
    assert not err, out
    [ftr] = call("word_read", "get_headers_footers", file_path=f)[0]["footers"]
    assert ftr["text"].split("\n") == ["first", "between", "second"], ftr
    out, err = call("word_edit", "insert_paragraphs", file_path=f,
                    paragraphs=[{"text": "x"}], location={"footer": {}, "position": "replace"})
    assert err and out["error"]["code"] == "BAD_PARAMS" and "'start'" in out["error"]["message"]


def test_960_first_page_and_even_headers_turn_their_switches_on_in_schema_order(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    for ref in ("first", "even"):
        out, err = call("word_edit", "insert_paragraphs", file_path=f,
                        paragraphs=[{"text": ref}], location={"header": {"ref_type": ref}})
        assert not err, out
    doc = part_xml(f, "word/document.xml")
    sect = doc.find(f".//{{{W_NS}}}sectPr")
    order = [etree.QName(c).localname for c in sect]
    assert "titlePg" in order and order.index("titlePg") > order.index("cols"), order
    settings = part_xml(f, "word/settings.xml")
    names = [etree.QName(c).localname for c in settings]
    assert "evenAndOddHeaders" in names
    if "defaultTabStop" in names:
        assert names.index("evenAndOddHeaders") > names.index("defaultTabStop"), names


def test_960_shorthands_are_accepted_and_echoed(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    for loc, want in (({"header": 0}, ("header", "default")),
                      ({"header": "first"}, ("header", "first")),
                      ({"footer": {"type": "odd"}}, ("footer", "default"))):
        out, err = call("word_edit", "insert_paragraphs", file_path=f,
                        paragraphs=[{"text": "x"}], location=loc)
        assert not err, (loc, out)
        kind, ref = want
        assert out[kind]["ref_type"] == ref, out
        assert "location" in ((out.get("normalized_from") or {}).get("args") or {}), out


def test_960_ops_that_work_on_the_body_say_where_header_locations_go(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "a"}])
    out, err = call("word_structure", "insert_list", file_path=f, items=["x"],
                    location={"header": {}})
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    assert "insert_paragraphs, insert_image and create_table" in out["error"]["message"]


# ------------------------------------- logos and tables in headers and footers


def test_w01_set_header_footer_refuses_to_delete_a_logo_and_table(tmp_path):
    f, _logo = letterhead(tmp_path)
    before = Path(f).read_bytes()
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header",
                    text="New text", alignment="right")
    assert err and out["error"]["code"] == "CONFLICT", out
    would = out["error"]["details"]["would_remove"]
    assert would == {"pictures_or_shapes": 1, "tables": 1}, would
    assert Path(f).read_bytes() == before
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header",
                    text="New text", replace_content=True)
    assert not err and out["removed"] == {"pictures_or_shapes": 1, "tables": 1}, out
    [hdr] = call("word_read", "get_headers_footers", file_path=f)[0]["headers"]
    assert hdr["text"] == "New text" and "images" not in hdr


def test_w01_a_page_number_footer_can_still_be_reset_with_its_number(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.set_header_footer(f, "footer", "Draft", include_page_number=True)
    out, err = call("word_structure", "set_header_footer", file_path=f, part="footer",
                    text="Final", include_page_number=True)
    assert not err, out
    out, err = call("word_structure", "set_header_footer", file_path=f, part="footer",
                    text="Final")
    assert err and out["error"]["details"]["would_remove"] == {"fields": 1}, out


def _letterhead_made_elsewhere(path: Path) -> str:
    """A made-up letterhead built with python-docx rather than through the
    server: one header holding a logo, a two-cell table and a name line."""
    import docx
    from docx.shared import Inches, Pt

    d = docx.Document()
    header = d.sections[0].header
    header.paragraphs[0].add_run().add_picture(make_png(path.parent / "logo.png"), width=Pt(120))
    table = header.add_table(rows=1, cols=2, width=Inches(6))
    table.cell(0, 0).text = "Larkspur Studio Ltd"
    table.cell(0, 1).text = "Port Wren"
    header.add_paragraph("Larkspur Studio Ltd, Port Wren")
    d.add_paragraph("Body")
    d.save(path)
    return str(path)


def test_w01_a_letterhead_made_elsewhere_keeps_its_header(tmp_path):
    f = Path(_letterhead_made_elsewhere(tmp_path / "lh.docx"))
    before = f.read_bytes()
    out, err = call("word_structure", "set_header_footer", file_path=str(f), part="header",
                    text="x", alignment="right")
    assert err and out["error"]["code"] == "CONFLICT", out
    assert f.read_bytes() == before
    hf, err = call("word_read", "get_headers_footers", file_path=str(f))
    [hdr] = hf["headers"]
    assert len(hdr["images"]) == 1 and hdr["tables"][0]["columns"] == 2, hdr
