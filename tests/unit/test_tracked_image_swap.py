"""set_image with track: a picture swap recorded as a tracked change.

The run holding the old drawing is marked deleted and a copy pointing at the
new picture is inserted beside it, as Word records a swap made with Track
Changes on. The new picture has its own relationship and media part, the old
picture's width with its own proportions (or its own size, or a given
width), a drawing id no other drawing uses, and no Word 2010 drawing ids.
Rejecting the change brings back the old picture as it was; accepting it
leaves the new one.
"""

from __future__ import annotations

import hashlib
import struct
import zlib
from pathlib import Path

import pytest

import family_harness as fh
import tracked_docs as td
from word_mcp import server as srv
from word_mcp.core.errors import UnsupportedStructure, WordMcpError
from word_mcp.core.package import DocxPackage, qn

ME = "Pat Lee"
OTHER = "Kim Park"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W14D = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"

#: A valid one-pixel GIF (a different picture type from the PNGs below).
GIF_1PX = (b"GIF89a\x01\x00\x01\x00\x80\x00\x00\xff\xff\xff\x00\x00\x00!\xf9\x04\x01\x00"
           b"\x00\x00\x00,\x00\x00\x00\x00\x01\x00\x01\x00\x00\x02\x02D\x01\x00;")


@pytest.fixture(scope="module")
def h():
    return fh.start()


def png(path: Path, w: int, h: int, rgb=(200, 30, 30)) -> str:
    raw = b"".join(b"\x00" + bytes(rgb) * w for _ in range(h))

    def chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF))
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return str(path)


def _doc_with_picture(tmp_path, **insert) -> tuple[str, str]:
    f = td.make(tmp_path / "pic.docx", td.run("Figure 1 shows the model."))
    srv.insert_image(f, png(tmp_path / "old.png", 40, 20), width_pt=144, **insert)
    return f, png(tmp_path / "new.png", 20, 40, (30, 30, 200))


def _list(f):
    from word_mcp.ops import media
    return media.list_images(DocxPackage(f))


def _sha(path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def test_a_tracked_swap_marks_the_old_picture_deleted_and_inserts_the_new(tmp_path):
    f, new = _doc_with_picture(tmp_path)
    out = srv.set_image(f, image_id=0, source=new, track=True, author=ME)
    assert out["image_id"] == 1 and out["replaced_tracked"] == 0
    assert (out["width_pt"], out["height_pt"]) == (144.0, 288.0)
    assert out["tracked_as"] == ME
    images = _list(f)
    assert [(i["tracked"], i["tracked_by"]) for i in images] == [("deleted", ME), ("inserted", ME)]
    assert images[0]["target"] != images[1]["target"]
    assert (images[0]["width_pt"], images[0]["height_pt"]) == (144.0, 72.0)
    assert (images[1]["width_pt"], images[1]["height_pt"]) == (144.0, 288.0)
    pkg = DocxPackage(f)
    assert pkg.has_part("word/" + images[1]["target"]) and pkg.has_part("word/" + images[0]["target"])
    ids = [d.get("id") for d in pkg.root().iter(f"{{{WP}}}docPr")]
    assert len(ids) == len(set(ids)) == 2
    new_container = list(pkg.root().iter(f"{{{WP}}}inline"))[1]
    assert new_container.get(f"{{{W14D}}}anchorId") is None
    assert new_container.get(f"{{{W14D}}}editId") is None
    xfrm = new_container.find(f".//{{{A}}}xfrm/{{{A}}}ext")
    assert (xfrm.get("cx"), xfrm.get("cy")) == (str(144 * 12700), str(288 * 12700))
    td.healthy(f)
    # Reject brings back the old picture as it was; accept keeps the new one.
    rej = tmp_path / "rej.docx"
    rej.write_bytes(Path(f).read_bytes())
    srv.resolve_revisions(str(rej), "reject", backup=False)
    after = _list(rej)
    assert len(after) == 1 and after[0]["target"] == images[0]["target"]
    assert (after[0]["width_pt"], after[0]["height_pt"]) == (144.0, 72.0)
    acc = tmp_path / "acc.docx"
    acc.write_bytes(Path(f).read_bytes())
    srv.resolve_revisions(str(acc), "accept", backup=False)
    after = _list(acc)
    assert len(after) == 1 and after[0]["target"] == images[1]["target"]
    assert after[0].get("tracked") is None


def test_keep_width_false_uses_the_new_pictures_own_size(tmp_path):
    f, new = _doc_with_picture(tmp_path)
    out = srv.set_image(f, image_id=0, source=new, track=True, author=ME, keep_width=False)
    assert (out["width_pt"], out["height_pt"]) == (15.0, 30.0)  # 20 x 40 px at 96 dpi


def test_width_pt_sizes_the_new_picture(tmp_path):
    f, new = _doc_with_picture(tmp_path)
    out = srv.set_image(f, image_id=0, source=new, track=True, author=ME, width_pt=100)
    assert (out["width_pt"], out["height_pt"]) == (100.0, 200.0)


def test_a_tracked_swap_may_change_the_picture_type(tmp_path):
    f, _ = _doc_with_picture(tmp_path)
    gif = tmp_path / "new.gif"
    gif.write_bytes(GIF_1PX)
    out = srv.set_image(f, image_id=0, source=str(gif), track=True, author=ME)
    assert out["image_added"].endswith(".gif")
    assert (out["width_pt"], out["height_pt"]) == (144.0, 144.0)
    td.healthy(f)


def test_a_floating_picture_keeps_its_placement(tmp_path):
    f, new = _doc_with_picture(tmp_path, wrap="square",
                               position={"horizontal": {"relative_to": "margin", "align": "right"},
                                         "vertical": {"relative_to": "paragraph", "offset_pt": 6}})
    srv.set_image(f, image_id=0, alt_text="The old model")
    out = srv.set_image(f, image_id=0, source=new, track=True, author=ME)
    assert out["placement"] == "anchored"
    assert out["alt_text_kept"] == "The old model"
    old, added = _list(f)
    for key in ("wrap", "position", "z_order", "behind_text"):
        assert old[key] == added[key], key
    td.healthy(f)


def test_alt_text_in_the_same_call_goes_to_the_new_picture(tmp_path):
    f, new = _doc_with_picture(tmp_path)
    srv.set_image(f, image_id=0, alt_text="The old model")
    out = srv.set_image(f, image_id=0, source=new, track=True, author=ME,
                        alt_text="The new model")
    assert "alt_text_kept" not in out
    pkg = DocxPackage(f)
    descr = [d.get("descr") for d in pkg.root().iter(f"{{{WP}}}docPr")]
    assert descr == ["The old model", "The new model"]


def test_a_picture_in_ones_own_insertion_is_swapped_in_place(tmp_path):
    f, new = _doc_with_picture(tmp_path)
    pkg = DocxPackage(f)
    run = next(pkg.root().iter(f"{{{WP}}}inline")).getparent().getparent()
    from lxml import etree
    ins = etree.Element(qn("w:ins"))
    for k, v in (("w:id", "77"), ("w:author", ME), ("w:date", "2026-10-01T10:00:00Z")):
        ins.set(qn(k), v)
    run.addprevious(ins)
    ins.append(run)
    pkg.mark_dirty()
    pkg.save(do_backup=False)
    out = srv.set_image(f, image_id=0, source=new, track=True, author=ME)
    assert out["in_place"] is True and out["image_id"] == 0
    images = _list(f)
    assert len(images) == 1 and images[0]["tracked"] == "inserted"
    assert not list(DocxPackage(f).root().iter(qn("w:del")))
    td.healthy(f)


def test_a_picture_in_another_authors_insertion_is_deleted_inside_it(tmp_path):
    f, new = _doc_with_picture(tmp_path)
    pkg = DocxPackage(f)
    run = next(pkg.root().iter(f"{{{WP}}}inline")).getparent().getparent()
    from lxml import etree
    ins = etree.Element(qn("w:ins"))
    for k, v in (("w:id", "77"), ("w:author", OTHER), ("w:date", "2026-10-01T10:00:00Z")):
        ins.set(qn(k), v)
    run.addprevious(ins)
    ins.append(run)
    pkg.mark_dirty()
    pkg.save(do_backup=False)
    srv.set_image(f, image_id=0, source=new, track=True, author=ME)
    dels = list(DocxPackage(f).root().iter(qn("w:del")))
    assert len(dels) == 1 and dels[0].getparent().tag == qn("w:ins")
    assert dels[0].getparent().get(qn("w:author")) == OTHER
    images = _list(f)
    assert [i["tracked"] for i in images] == ["deleted", "inserted"]
    td.healthy(f)


def test_a_picture_already_marked_deleted_is_refused(tmp_path):
    f, new = _doc_with_picture(tmp_path)
    srv.set_image(f, image_id=0, source=new, track=True, author=ME)
    before = _sha(f)
    with pytest.raises(UnsupportedStructure, match="already marked deleted"):
        srv.set_image(f, image_id=0, source=new, track=True, author=ME)
    assert _sha(f) == before


def test_an_svg_of_the_old_picture_does_not_follow_the_new_one(tmp_path):
    f, new = _doc_with_picture(tmp_path)
    pkg = DocxPackage(f)
    blip = next(pkg.root().iter(f"{{{A}}}blip"))
    from lxml import etree
    ext_lst = etree.SubElement(blip, f"{{{A}}}extLst")
    ext = etree.SubElement(ext_lst, f"{{{A}}}ext")
    ext.set("uri", "{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
    svg = etree.SubElement(
        ext, "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip")
    svg.set(f"{{{R}}}embed", blip.get(f"{{{R}}}embed"))
    pkg.mark_dirty()
    pkg.save(do_backup=False)
    srv.set_image(f, image_id=0, source=new, track=True, author=ME)
    old_blip, new_blip = list(DocxPackage(f).root().iter(f"{{{A}}}blip"))
    assert old_blip.find(f"{{{A}}}extLst") is not None
    assert new_blip.find(f"{{{A}}}extLst") is None


def test_track_without_source_applies_the_rest_directly_and_says_so(tmp_path):
    f, _ = _doc_with_picture(tmp_path)
    out = srv.set_image(f, image_id=0, alt_text="A model", track=True, author=ME)
    assert "not_tracked" in out and out["alt_text_set"] is True
    assert not list(DocxPackage(f).root().iter(qn("w:ins")))


def test_keep_width_needs_a_tracked_swap(tmp_path):
    f, new = _doc_with_picture(tmp_path)
    with pytest.raises(WordMcpError, match="keep_width"):
        srv.set_image(f, image_id=0, source=new, keep_width=False)


def test_a_document_that_tracks_changes_gets_a_tracked_swap(h, tmp_path):
    f, new = _doc_with_picture(tmp_path)
    srv.set_track_changes(f, enabled=True)
    payload, is_error, _ = h.call("word_media", {"op": "set_image", "args": {
        "file_path": f, "image_id": 0, "source": new, "author": ME}})
    assert not is_error, payload
    assert payload["track_from_document_setting"] is True and payload["image_id"] == 1
    assert [i["tracked"] for i in _list(f)] == ["deleted", "inserted"]
