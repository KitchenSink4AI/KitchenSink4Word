"""set_image(width_pt=...) writes the new size only where a size belongs.

A picture Word inserts carries extension lists: the blip's useLocalDpi
extension and, from Word 2016 on, a creationId extension under docPr. Their
a:ext elements share a name with the picture's size element (a:xfrm/a:ext)
but take a single uri attribute, so a resize that wrote cx and cy onto every
a:ext left markup the schema does not allow. Only wp:extent and the shape's
a:xfrm/a:ext take the size; every extension element keeps only its uri.
"""

from __future__ import annotations

import struct
import zlib
from pathlib import Path

import pytest
from lxml import etree

import tracked_docs as td
from word_mcp import server as srv
from word_mcp.core.package import DocxPackage

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
A16 = "http://schemas.microsoft.com/office/drawing/2014/main"
EMU = 12700


def _png(path: Path, w: int, h: int, rgb=(200, 30, 30)) -> str:
    raw = b"".join(b"\x00" + bytes(rgb) * w for _ in range(h))

    def chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF))
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return str(path)


def _word_like_picture(tmp_path, **insert) -> str:
    """A picture with the extension lists Word writes on every picture it
    inserts (useLocalDpi on the blip, creationId on docPr)."""
    f = td.make(tmp_path / "pic.docx", td.run("Figure 1 shows the model."))
    srv.insert_image(f, _png(tmp_path / "old.png", 40, 20), width_pt=144, **insert)
    pkg = DocxPackage(f)
    for blip in pkg.root().iter(f"{{{A}}}blip"):
        lst = etree.SubElement(blip, f"{{{A}}}extLst")
        ext = etree.SubElement(lst, f"{{{A}}}ext")
        ext.set("uri", "{28A0092B-C50C-407E-A947-70E740481C1C}")
        etree.SubElement(ext, f"{{{A14}}}useLocalDpi").set("val", "0")
    for docpr in pkg.root().iter(f"{{{WP}}}docPr"):
        lst = etree.SubElement(docpr, f"{{{A}}}extLst")
        ext = etree.SubElement(lst, f"{{{A}}}ext")
        ext.set("uri", "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}")
        etree.SubElement(ext, f"{{{A16}}}creationId").set(
            "id", "{00000000-0000-0000-0000-000000000001}")
    pkg.mark_dirty()
    pkg.save(do_backup=False)
    return f


def _extension_attrs(f) -> list[dict]:
    root = DocxPackage(f).root()
    return [dict(e.attrib) for e in root.iter(f"{{{A}}}ext")
            if etree.QName(e.getparent()).localname == "extLst"]


def _sizes(f) -> list[tuple[str, str]]:
    root = DocxPackage(f).root()
    out = [(e.get("cx"), e.get("cy")) for e in root.iter(f"{{{WP}}}extent")]
    out += [(e.get("cx"), e.get("cy")) for e in root.iter(f"{{{A}}}ext")
            if etree.QName(e.getparent()).localname == "xfrm"]
    return out


@pytest.mark.parametrize("placement", [{}, {"wrap": "square"}], ids=["inline", "floating"])
def test_a_resize_leaves_every_extension_element_with_its_uri_only(tmp_path, placement):
    f = _word_like_picture(tmp_path, **placement)
    out = srv.set_image(f, image_id=0, width_pt=72)
    assert (out["width_pt"], out["height_pt"]) == (72.0, 36.0)
    exts = _extension_attrs(f)
    assert len(exts) == 2
    assert all(set(a) == {"uri"} for a in exts), exts
    assert set(_sizes(f)) == {(str(72 * EMU), str(36 * EMU))}
    td.healthy(f)


def test_a_resize_after_a_tracked_swap_stays_schema_valid(tmp_path):
    f = _word_like_picture(tmp_path)
    new = _png(tmp_path / "new.png", 20, 40, (30, 30, 200))
    swap = srv.set_image(f, image_id=0, source=new, track=True, author="Pat Lee")
    out = srv.set_image(f, image_id=swap["image_id"], width_pt=50)
    assert (out["width_pt"], out["height_pt"]) == (50.0, 100.0)
    assert all(set(a) == {"uri"} for a in _extension_attrs(f)), _extension_attrs(f)
    td.healthy(f)


def test_track_with_width_and_no_source_resizes_cleanly_and_says_so(tmp_path):
    f = _word_like_picture(tmp_path)
    out = srv.set_image(f, image_id=0, width_pt=90, track=True, author="Pat Lee")
    assert "not_tracked" in out
    assert all(set(a) == {"uri"} for a in _extension_attrs(f)), _extension_attrs(f)
    assert set(_sizes(f)) == {(str(90 * EMU), str(45 * EMU))}
