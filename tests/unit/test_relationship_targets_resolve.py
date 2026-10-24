"""Relationship targets in every legal spelling name the same part.

A relationship's Target names a part from the folder of the part whose
relationships it is ("header1.xml" from word/document.xml), or from the
package root when it starts with "/" ("/word/header1.xml"). "./" and "../"
segments, upper or lower case (part names compare case-insensitively) and
percent-escapes ("%68eader1.xml", "image%202.png") are the same name too.
Each document here is made up by code: the product writes a conventional
two-section document with headers, a footer, a footnote, a comment, a
picture in a header, one in the body and a chart, and the test then respells
every relationship target. An edit must change the part the document
already has, never add a second header and a second reference beside it.
"""

from __future__ import annotations

import posixpath
import shutil
import struct
import zipfile
import zlib
from pathlib import Path

import pytest
from lxml import etree

import family_harness as fh
from word_mcp import server as srv
from word_mcp.core.package import DocxPackage

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
VML = "urn:schemas-microsoft-com:vml"

#: the relationship parts whose targets each variant respells
RESPELLED = ("word/_rels/document.xml.rels", "word/_rels/header1.xml.rels",
             "word/charts/_rels/chart1.xml.rels")
VARIANTS = ("absolute", "dotted", "case", "escaped")


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, err


def make_png(path: Path, w=8, h=4, rgb=(30, 60, 200)) -> str:
    def chunk(tag, data):
        c = tag + data
        return struct.pack(">I", len(data)) + c + struct.pack(">I", zlib.crc32(c) & 0xFFFFFFFF)
    raw = b"".join(b"\x00" + bytes(rgb) * w for _ in range(h))
    path.write_bytes(b"\x89PNG\r\n\x1a\n"
                     + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return str(path)


@pytest.fixture(scope="module")
def conventional(tmp_path_factory) -> Path:
    """The product's own two-section document (made-up text throughout)."""
    d = tmp_path_factory.mktemp("conventional")
    f = str(d / "plain.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Orchard notes for the first section."},
                              {"text": "Harbour notes for the second section."}])
    srv.insert_break(f, "section_next", location={"paragraph": 0})
    for section, kind, text in ((0, "header", "Alpha header line"),
                                (0, "footer", "Alpha footer line"),
                                (1, "header", "Beta header line")):
        srv.set_header_footer(f, kind, text, section=section)
    srv.insert_image(f, make_png(d / "seal.png"), location={"header": {"section": 0}},
                     width_pt=30)
    srv.insert_image(f, make_png(d / "dot.png", rgb=(200, 10, 10)), width_pt=40)
    srv.insert_chart(f, "bar", [["", "Plums"], ["North", 3], ["South", 5]])
    srv.manage_note(f, "insert", "footnote", text="A made-up note.",
                    location={"search": {"text": "Orchard notes"}})
    srv.manage_comment(f, "add", text="A made-up remark.", author="Robin Example",
                       location={"search": {"text": "Harbour notes"}})
    with zipfile.ZipFile(f) as z:
        names = set(z.namelist())
    assert {"word/header1.xml", "word/header2.xml", "word/footer1.xml",
            "word/media/image1.png", "word/media/image2.png", "word/charts/chart1.xml",
            "word/_rels/header1.xml.rels"} <= names
    return Path(f)


def _source(rels_name: str) -> str:
    folder, _, leaf = rels_name.rpartition("/")
    return posixpath.join(posixpath.dirname(folder), leaf[: -len(".rels")])


def _named(source: str, target: str) -> str:
    folder = posixpath.dirname(source)
    if target.startswith("/"):
        return posixpath.normpath(target).lstrip("/")
    return posixpath.normpath(posixpath.join(folder, target)).lstrip("/")


def _respell(variant: str, source: str, name: str) -> str:
    folder = posixpath.dirname(source)
    relative = posixpath.relpath(name, folder or ".")
    if variant == "absolute":
        return "/" + name
    if variant == "dotted":
        if relative.startswith(".."):
            return "./" + relative
        depth = len(folder.split("/")) if folder else 0
        return "../" * depth + name if depth else "./" + name
    if variant == "case":
        return relative.upper()
    head, _, leaf = relative.rpartition("/")
    leaf = "%{:02X}".format(ord(leaf[0])) + leaf[1:]
    return f"{head}/{leaf}" if head else leaf


def variant_doc(conventional: Path, tmp_path: Path, variant: str, *, space_entry: bool = True) -> Path:
    """A copy of the conventional document with every target in RESPELLED
    written the variant's way. "escaped" also gives the body picture a ZIP
    entry with a space, its target the escaped form ("image%202.png"),
    unless space_entry is False: Word refuses a package with a space in a
    ZIP entry name ("The file appears to be corrupted", measured), while it
    opens the percent-escaped targets."""
    out = tmp_path / f"{variant}.docx"
    renamed = ({"word/media/image2.png": "word/media/image 2.png"}
               if variant == "escaped" and space_entry else {})
    with zipfile.ZipFile(conventional) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename in RESPELLED:
                root = etree.fromstring(data)
                source = _source(info.filename)
                for rel in root:
                    if rel.get("TargetMode") == "External":
                        continue
                    name = _named(source, rel.get("Target"))
                    if name in renamed:
                        rel.set("Target", posixpath.relpath(renamed[name], posixpath.dirname(source))
                                .replace(" ", "%20"))
                    else:
                        rel.set("Target", _respell(variant, source, name))
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(renamed.get(info.filename, info.filename), data)
    return out


@pytest.fixture(params=VARIANTS)
def doc(request, conventional, tmp_path) -> Path:
    return variant_doc(conventional, tmp_path, request.param)


def names(path) -> set[str]:
    with zipfile.ZipFile(path) as z:
        return set(z.namelist())


def part(path, name) -> etree._Element:
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read(name))


def text_of(path, name) -> str:
    return "".join(t.text or "" for t in part(path, name).iter(f"{{{W_NS}}}t"))


def references(path) -> list[list[tuple[str, str]]]:
    """Per section, its (kind, type) header/footer references."""
    body = part(path, "word/document.xml").find(f"{{{W_NS}}}body")
    out = []
    for sp in body.iter(f"{{{W_NS}}}sectPr"):
        out.append(sorted(
            (etree.QName(r).localname, r.get(f"{{{W_NS}}}type", "default"))
            for r in sp if etree.QName(r).localname in ("headerReference", "footerReference")))
    return out


def assert_one_reference_per_type(path):
    for refs in references(path):
        assert len(refs) == len(set(refs)), refs


# ----------------------------------------------------------- headers, footers


def test_headers_and_footers_read_through_every_target_form(doc):
    out = srv.get_headers_footers(str(doc))
    headers = {h["part"]: h for h in out["headers"]}
    footers = {h["part"]: h for h in out["footers"]}
    assert headers["word/header1.xml"]["text"] == "Alpha header line"
    assert [s["section"] for s in headers["word/header1.xml"]["sections"]] == [0]
    assert [s["section"] for s in headers["word/header2.xml"]["sections"]] == [1]
    assert [s["section"] for s in footers["word/footer1.xml"]["sections"]] == [0]
    assert not any(h.get("orphan") for h in [*headers.values(), *footers.values()]), out
    assert len(headers["word/header1.xml"].get("images", [])) == 1


def test_set_header_footer_changes_the_header_the_document_has(doc):
    before = names(doc)
    srv.set_header_footer(str(doc), "header", "Gamma header line", section=1)
    assert names(doc) == before
    assert text_of(doc, "word/header2.xml") == "Gamma header line"
    assert text_of(doc, "word/header1.xml") == "Alpha header line"
    assert_one_reference_per_type(doc)
    assert references(doc) == [[("footerReference", "default"), ("headerReference", "default")],
                               [("headerReference", "default")]]


def test_replacing_a_header_with_a_picture_keeps_to_that_header(doc):
    hf = {n for n in names(doc) if n.startswith(("word/header", "word/footer"))}
    srv.set_header_footer(str(doc), "header", "Gamma header line", section=0,
                          replace_content=True)
    assert {n for n in names(doc) if n.startswith(("word/header", "word/footer"))} == hf
    assert text_of(doc, "word/header1.xml") == "Gamma header line"
    assert_one_reference_per_type(doc)


def test_set_header_footer_changes_the_footer_the_document_has(doc):
    before = names(doc)
    srv.set_header_footer(str(doc), "footer", "Gamma footer line", section=0)
    assert names(doc) == before
    assert text_of(doc, "word/footer1.xml") == "Gamma footer line"
    assert_one_reference_per_type(doc)


def test_insert_into_a_header_location_changes_the_existing_part(doc):
    before = names(doc)
    out, err = call("word_edit", "insert_paragraphs", file_path=str(doc),
                    paragraphs=[{"text": "Delta line in the header"}],
                    location={"header": {"section": 1}})
    assert not err, out
    assert names(doc) == before
    assert "Delta line in the header" in text_of(doc, "word/header2.xml")
    assert_one_reference_per_type(doc)


def test_watermark_reaches_every_header_without_new_parts(doc):
    before = names(doc)
    srv.set_watermark(str(doc), {"text": "SAMPLE"})
    assert names(doc) == before
    for name in ("word/header1.xml", "word/header2.xml"):
        shapes = [s for s in part(doc, name).iter(f"{{{VML}}}shape")
                  if (s.get("id") or "").startswith("PowerPlusWaterMarkObject")]
        assert len(shapes) == 1, name


def test_chapter_header_lookup_names_the_existing_part(doc):
    from word_mcp.ops.chapterheaders import _rid_to_part

    pkg = DocxPackage(str(doc))
    rid = next(r.get(f"{{{R_NS}}}id") for r in pkg.body().iter(f"{{{W_NS}}}headerReference"))
    assert _rid_to_part(pkg, rid) == "word/header1.xml"


# ---------------------------------------------------------------- pictures


def body_picture(path) -> str:
    return "word/media/image 2.png" if "word/media/image 2.png" in names(path) else "word/media/image2.png"


def test_body_picture_swap_replaces_the_picture_the_document_has(doc, tmp_path):
    before = names(doc)
    new = make_png(tmp_path / "swap.png", w=12, h=6, rgb=(10, 200, 10))
    out, err = call("word_media", "set_image", file_path=str(doc), image_id=0, source=new)
    assert not err, out
    assert names(doc) == before
    with zipfile.ZipFile(doc) as z:
        assert z.read(body_picture(doc)) == Path(new).read_bytes()


def test_deleting_the_body_picture_removes_its_media_part(doc):
    picture = body_picture(doc)
    srv.delete_element(str(doc), "image", id=0)
    assert picture not in names(doc)
    assert "word/media/image1.png" in names(doc)  # the header's picture stays


def test_image_resolution_check_reads_every_picture(doc):
    from word_mcp.ops.accessibility import check_image_resolution

    out = check_image_resolution(DocxPackage(str(doc)), min_dpi=10)
    statuses = [im["status"] for im in out["images"]]
    assert len(statuses) == 2, out
    assert not any("missing" in s or "unchecked" in s for s in statuses), out


def test_export_images_finds_the_header_picture_in_use(doc, tmp_path):
    out = srv.export_images(str(doc), str(tmp_path / "exported"))
    images = out.get("images", out)
    flat = repr(images)
    assert "word/header1.xml" in flat, out
    assert "unreferenced" not in flat.lower(), out


def test_pruning_unused_pictures_keeps_the_header_picture(doc):
    from word_mcp.ops.dataio import _prune_unused_images

    pkg = DocxPackage(str(doc))
    dropped = _prune_unused_images(pkg)
    assert dropped == [], dropped


# ------------------------------------------------------------------- charts


def test_chart_is_read_and_deleted_through_every_target_form(doc):
    from word_mcp.ops.charts import list_charts
    from word_mcp.ops.objrender import _chart_kind, _Rels

    pkg = DocxPackage(str(doc))
    charts = list_charts(pkg)
    assert len(charts) == 1 and charts[0].get("part") == "word/charts/chart1.xml", charts
    chart_el = next(pkg.root().iter("{http://schemas.openxmlformats.org/drawingml/2006/chart}chart"))
    assert _chart_kind(pkg, _Rels(pkg), chart_el) == "bar"
    srv.delete_element(str(doc), "chart", id=0)
    left = names(doc)
    assert "word/charts/chart1.xml" not in left
    assert not any(n.startswith("word/embeddings/") for n in left), left


# ----------------------------------------------- other parts, other readers


def test_removing_the_comments_leaves_no_relationship_to_them(doc):
    from urllib.parse import unquote

    srv.prepare_for_submission(str(doc))
    left = {n.lower() for n in names(doc)}
    assert "word/comments.xml" not in left
    for rel in part(doc, "word/_rels/document.xml.rels"):
        if rel.get("TargetMode") != "External":
            named = _named("word/document.xml", unquote(rel.get("Target")))
            assert named.lower() in left, rel.get("Target")


def test_diagnose_reports_no_missing_parts(doc):
    out = srv.diagnose_document(str(doc))
    assert "missing part" not in repr(out), out


def test_theme_fonts_found_through_the_theme_relationship(doc):
    from word_mcp.ops.read import theme_fonts

    fonts = theme_fonts(DocxPackage(str(doc)))
    assert set(fonts) == {"major", "minor"}, fonts


def test_bibliography_store_found_through_every_target_form(doc):
    from word_mcp.ops.bibliography import _find_store

    assert _find_store(DocxPackage(str(doc))) == "customXml/item1.xml"


def test_inserting_the_document_elsewhere_carries_its_body_picture(doc, tmp_path):
    dest = str(tmp_path / "dest.docx")
    srv.create_document(dest)
    srv.insert_paragraphs(dest, [{"text": "Receiving document."}])
    srv.insert_document(dest, str(doc))
    media = [n for n in names(dest) if n.startswith("word/media/")]
    assert len(media) == 1, media
    with zipfile.ZipFile(dest) as z, zipfile.ZipFile(doc) as zs:
        assert z.read(media[0]) == zs.read(body_picture(doc))


def test_conventional_twin_reads_the_same(conventional, tmp_path):
    """The respelled copies read as the conventional document does (each
    picture's target is reported as the file spells it)."""
    def read(path):
        out = srv.get_headers_footers(str(path))
        for entry in [*out["headers"], *out["footers"]]:
            for image in entry.get("images", []):
                image.pop("target", None)
        return out

    want = read(conventional)
    for variant in VARIANTS:
        assert read(variant_doc(conventional, tmp_path, variant)) == want, variant
