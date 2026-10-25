"""The main document part is the one the package's officeDocument
relationship names, wherever it sits and however its name is cased.

A package may keep its main part at word/document2.xml, at Word/Document.xml
(part names compare ignoring case) or at content/main.xml with its other
parts beside it; its styles may sit at word/styles2.xml and a header in a
sub-folder. Each document here is made up by code (part_layouts): the
product writes a conventional document, then its parts are renamed with
every relationship and content-type override kept naming them. The product
must read each one as it reads the conventional twin, and an edit must keep
every original part name, link what it adds from those names, and leave a
part nothing relates to (a stale word/document.xml) alone.
"""

from __future__ import annotations

import shutil
import zipfile
from pathlib import Path
from urllib.parse import unquote

import pytest
from lxml import etree

import family_harness as fh
from part_layouts import (CT_NS, build_conventional, make_png, named, names, read,
                          relocate, source_of)
from word_mcp import server as srv

MAIN_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
STALE = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
         b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
         b'<w:body><w:p><w:r><w:t>Stale draft paragraph.</w:t></w:r></w:p></w:body></w:document>')

#: layout -> (the main part's name in the file, relocate keyword arguments)
LAYOUTS = {
    "document2": ("word/document2.xml", {"moves": {"word/document.xml": "word/document2.xml"}}),
    "case": ("Word/Document.xml", {"moves": {"word/document.xml": "Word/Document.xml"},
                                   "retarget": False}),
    "content": ("content/main.xml", None),  # every word/ part under content/
    "styles2": ("word/document.xml", {"moves": {"word/styles.xml": "word/styles2.xml"}}),
    "headerdir": ("word/document.xml", {"moves": {"word/header2.xml": "word/hf/beta.xml"}}),
    "stale": ("word/document2.xml", {"moves": {"word/document.xml": "word/document2.xml"},
                                     "extra": {"word/document.xml": STALE}}),
}


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, err


def layout_of(conventional: Path, folder: Path, layout: str) -> Path:
    main, kwargs = LAYOUTS[layout]
    if kwargs is None:
        kwargs = {"moves": {n: ("content/main.xml" if n == "word/document.xml" else "content/" + n[5:])
                            for n in names(conventional)
                            if n.startswith("word/") and not n.endswith(".rels")}}
    out = relocate(conventional, folder / f"{layout}.docx", **kwargs)
    assert main in names(out)
    return out


@pytest.fixture(scope="module")
def conventional(tmp_path_factory) -> Path:
    return build_conventional(tmp_path_factory.mktemp("conventional"))


@pytest.fixture(params=sorted(LAYOUTS))
def layout(request) -> str:
    return request.param


@pytest.fixture
def doc(conventional, tmp_path, layout) -> Path:
    return layout_of(conventional, tmp_path, layout)


def reads(path) -> dict:
    """What a client reads from a document, minus the targets each file
    spells its own way."""
    f = str(path)
    hf = srv.get_headers_footers(f)
    for entry in [*hf["headers"], *hf["footers"]]:
        for image in entry.get("images", []):
            image.pop("target", None)
    images = srv.list_elements(f, "images")
    for image in images["items"]:
        image.pop("target", None)
    info = srv.get_document_info(f)
    info.pop("path", None)
    info.pop("parts", None)  # each file's own names (test_document_info_names_the_kind)
    return {"text": srv.get_text(f), "headers_footers": hf, "comments": srv.get_comments(f),
            "count": srv.word_count(f), "images": images, "info": info}


def main_of(layout: str) -> str:
    return LAYOUTS[layout][0]


# ------------------------------------------------------------------ reads


def test_reads_match_the_conventional_twin(conventional, doc):
    assert reads(doc) == reads(conventional)


def test_document_info_names_the_kind(doc):
    info = srv.get_document_info(str(doc))
    assert info.get("file_type") == "document", info
    assert "file_type_mismatch" not in info, info
    assert set(info["parts"]) == names(doc)  # the file's own part names


# ------------------------------------------------------------------ edits


def test_an_edit_keeps_every_part_name_and_leaves_other_parts_alone(doc, layout):
    before = names(doc)
    package_rels, types = read(doc, "_rels/.rels"), read(doc, "[Content_Types].xml")
    srv.insert_paragraphs(str(doc), [{"text": "Quince notes added later."}])
    assert names(doc) == before
    assert b"Quince notes added later." in read(doc, main_of(layout))
    assert read(doc, "_rels/.rels") == package_rels
    assert read(doc, "[Content_Types].xml") == types
    if layout == "stale":
        assert read(doc, "word/document.xml") == STALE


def test_added_parts_are_linked_from_the_original_names(doc, layout, tmp_path):
    before = names(doc)
    srv.insert_image(str(doc), make_png(tmp_path / "leaf.png", rgb=(5, 150, 5)), width_pt=20)
    srv.manage_comment(str(doc), "add", text="A second made-up remark.",
                       author="Robin Example", location={"search": {"text": "Orchard notes"}})
    srv.set_header_footer(str(doc), "header", "Gamma header line", section=1)
    after = names(doc)
    assert before <= after
    present = {n.lower() for n in after}
    for rels in sorted(n for n in after if n.endswith(".rels")):
        source = source_of(rels)
        assert not source or source.lower() in present, rels  # no relationship part of nothing
        for rel in etree.fromstring(read(doc, rels)):
            if rel.get("TargetMode") != "External":
                assert named(source, unquote(rel.get("Target"))).lower() in present, (rels, rel.get("Target"))
    hf = srv.get_headers_footers(str(doc))
    assert [h["text"] for h in hf["headers"]].count("Gamma header line") == 1
    assert sorted(c["text"] for c in srv.get_comments(str(doc))) == [
        "A made-up remark.", "A second made-up remark."]
    assert srv.list_elements(str(doc), "images")["count"] == 2


def test_one_content_type_override_per_part(doc, layout, tmp_path):
    srv.insert_image(str(doc), make_png(tmp_path / "leaf.png", rgb=(5, 150, 5)), width_pt=20)
    types = etree.fromstring(read(doc, "[Content_Types].xml"))
    overrides = [o.get("PartName").lstrip("/").lower() for o in types.findall(f"{{{CT_NS}}}Override")]
    assert len(overrides) == len(set(overrides)), overrides
    present = {n.lower() for n in names(doc)}
    assert set(overrides) <= present
    main = [o for o in types.findall(f"{{{CT_NS}}}Override")
            if o.get("PartName").lstrip("/").lower() == main_of(layout).lower()]
    assert len(main) == 1 and main[0].get("ContentType") == MAIN_TYPE


def test_a_copy_as_a_template_relabels_the_main_part(doc, layout, tmp_path):
    dest = tmp_path / "as_template.dotx"
    srv.copy_document(str(doc), str(dest))
    types = etree.fromstring(read(dest, "[Content_Types].xml"))
    main = [o for o in types.findall(f"{{{CT_NS}}}Override")
            if o.get("PartName").lstrip("/").lower() == main_of(layout).lower()]
    assert len(main) == 1, [o.get("PartName") for o in types]
    assert main[0].get("ContentType").endswith("template.main+xml")


def test_inserting_the_document_elsewhere_carries_its_picture_and_chart(doc, tmp_path):
    dest = str(tmp_path / "dest.docx")
    srv.create_document(dest)
    srv.insert_paragraphs(dest, [{"text": "Receiving document."}])
    srv.insert_document(dest, str(doc))
    got = names(dest)
    assert len([n for n in got if n.startswith("word/media/")]) == 1, got
    assert len([n for n in got if n.startswith("word/charts/chart")]) == 1, got
    assert any("Harbour notes" in (p.get("text") or "") for p in srv.get_text(dest))


# --------------------------------------------------- protection, tracking


@pytest.fixture(scope="module")
def protected(conventional, tmp_path_factory) -> Path:
    f = tmp_path_factory.mktemp("protected") / "protected.docx"
    shutil.copyfile(conventional, f)
    srv.set_document_protection(str(f), "read_only")
    return f


@pytest.fixture(scope="module")
def tracking(conventional, tmp_path_factory) -> Path:
    f = tmp_path_factory.mktemp("tracking") / "tracking.docx"
    shutil.copyfile(conventional, f)
    srv.set_track_changes(str(f), True)
    return f


def test_protection_is_found_through_the_relationships(protected, tmp_path, layout):
    twin = tmp_path / "twin.docx"
    shutil.copyfile(protected, twin)
    out, err = call("word_edit", "insert_paragraphs", file_path=str(twin),
                    paragraphs=[{"text": "Should not land."}])
    assert err and out["error"]["code"] == "PROTECTED", out
    doc = layout_of(protected, tmp_path, layout)
    before = doc.read_bytes()
    out, err = call("word_edit", "insert_paragraphs", file_path=str(doc),
                    paragraphs=[{"text": "Should not land."}])
    assert err and out["error"]["code"] == "PROTECTED", out
    assert doc.read_bytes() == before


def test_a_tracking_document_records_the_edit_as_tracked(tracking, tmp_path, layout):
    doc = layout_of(tracking, tmp_path, layout)
    out, err = call("word_edit", "insert_paragraphs", file_path=str(doc),
                    paragraphs=[{"text": "Tracked quince line."}])
    assert not err, out
    main = etree.fromstring(read(doc, main_of(layout)))
    w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    assert any("Tracked quince line." in "".join(t.text or "" for t in ins.iter(f"{{{w}}}t"))
               for ins in main.iter(f"{{{w}}}ins")), "the insert was not tracked"


# ------------------------------------------------------------ more cases


def test_upper_case_override_names_are_not_doubled(conventional, tmp_path):
    f = tmp_path / "upper.docx"
    with zipfile.ZipFile(conventional) as zin, zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                root = etree.fromstring(data)
                for o in root.findall(f"{{{CT_NS}}}Override"):
                    o.set("PartName", o.get("PartName").upper())
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info.filename, data)
    assert srv.get_document_info(str(f)).get("file_type") == "document"
    srv.insert_paragraphs(str(f), [{"text": "Quince notes added later."}])
    types = etree.fromstring(read(f, "[Content_Types].xml"))
    overrides = [o.get("PartName").lower() for o in types.findall(f"{{{CT_NS}}}Override")]
    assert len(overrides) == len(set(overrides)), overrides


def test_a_main_part_typed_by_its_default_reads_as_a_document(conventional, tmp_path):
    f = tmp_path / "by_default.docx"
    with zipfile.ZipFile(conventional) as zin, zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                root = etree.fromstring(data)
                for o in root.findall(f"{{{CT_NS}}}Override"):
                    if o.get("PartName") == "/word/document.xml":
                        root.remove(o)
                for d in root.findall(f"{{{CT_NS}}}Default"):
                    if d.get("Extension") == "xml":
                        d.set("ContentType", MAIN_TYPE)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(info.filename, data)
    info = srv.get_document_info(str(f))
    assert info.get("file_type") == "document", info
    assert "file_type_mismatch" not in info, info


def assert_every_target_resolves(path):
    """Every relationship part belongs to a part in the file, and every
    internal target names a part in the file (read from the folder of the
    part whose relationships they are)."""
    present = {n.lower() for n in names(path)}
    for rels in sorted(n for n in names(path) if n.endswith(".rels")):
        source = source_of(rels)
        assert not source or source.lower() in present, rels
        for rel in etree.fromstring(read(path, rels)):
            if rel.get("TargetMode") != "External":
                assert named(source, unquote(rel.get("Target"))).lower() in present, (
                    rels, rel.get("Target"))


def test_a_new_first_page_header_is_linked_from_the_original_names(doc):
    before = names(doc)
    srv.set_header_footer(str(doc), "header", "First page head", section=0, ref_type="first")
    after = names(doc)
    # the new header, and the first page's own footer (it keeps showing the
    # footer it showed before the switch): both at usual names
    assert sorted(after - before) == ["word/footer2.xml", "word/header3.xml"], after - before
    assert_every_target_resolves(doc)
    texts = [h["text"] for h in srv.get_headers_footers(str(doc))["headers"]]
    assert sorted(texts) == ["Alpha header line", "Beta header line", "First page head"]


def test_a_picture_in_the_second_header_is_linked_from_that_header(doc, tmp_path):
    out, err = call("word_media", "insert_image", file_path=str(doc),
                    image_path=make_png(tmp_path / "mark.png", rgb=(90, 90, 20)),
                    location={"header": {"section": 1}}, width_pt=20)
    assert not err, out
    assert_every_target_resolves(doc)
    headers = srv.get_headers_footers(str(doc))["headers"]
    beta = [h for h in headers if h["text"] == "Beta header line"]
    assert len(beta) == 1 and len(beta[0].get("images", [])) == 1, headers


def test_two_saves_of_one_package_keep_the_names(doc, layout, tmp_path):
    from word_mcp.core.package import DocxPackage, qn

    before = names(doc)
    pkg = DocxPackage(str(doc))

    def add_paragraph(text):
        body = pkg.body()
        p = etree.Element(qn("w:p"))
        etree.SubElement(etree.SubElement(p, qn("w:r")), qn("w:t")).text = text
        body.insert(len(body) - 1, p)
        pkg.mark_dirty()

    add_paragraph("First saved line.")
    pkg.save(do_backup=False)
    pkg.set_raw_part("word/media/extra.png", Path(make_png(tmp_path / "x.png")).read_bytes())
    rels = pkg.root("word/_rels/document.xml.rels")
    rel = etree.SubElement(rels, "{http://schemas.openxmlformats.org/package/2006/relationships}"
                                 "Relationship")
    rel.set("Id", "rIdExtra")
    rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
    rel.set("Target", "media/extra.png")
    pkg.mark_dirty("word/_rels/document.xml.rels")
    add_paragraph("Second saved line.")
    pkg.save(do_backup=False)
    assert names(doc) == before | {"word/media/extra.png"}
    main = read(doc, main_of(layout))
    assert b"First saved line." in main and b"Second saved line." in main
    assert_every_target_resolves(doc)
    assert any("Second saved line." == p.get("text") for p in srv.get_text(str(doc)))


def test_anonymizing_also_reaches_a_part_nothing_relates(conventional, tmp_path):
    """A stale part is still in the file: a name in it is not anonymized
    until it is gone from every part."""
    stale = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             b'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
             b'<w:body><w:p><w:ins w:id="7" w:author="Robin Example" '
             b'w:date="2026-01-01T00:00:00Z"><w:r><w:t>Stale tracked words.</w:t></w:r></w:ins>'
             b'</w:p></w:body></w:document>')
    doc = relocate(conventional, tmp_path / "stale_tracked.docx",
                   {"word/document.xml": "word/document2.xml"}, extra={"word/document.xml": stale})
    srv.anonymize_for_review(str(doc), ["Robin Example"], mapping_path=str(tmp_path / "map.json"))
    left = [n for n in names(doc) if b"Robin Example" in read(doc, n)]
    assert left == [], left


def test_diagnose_names_the_files_own_parts(doc, layout):
    out = srv.diagnose_document(str(doc))
    assert "missing part" not in repr(out), out
    own = names(doc)
    for problem in out["problems"]:
        if "location" in problem:
            assert problem["location"] in own, problem
    if layout == "stale":
        assert any(p.get("location") == "word/document.xml" and p["category"] == "orphan_parts"
                   for p in out["problems"]), out["problems"]


def test_a_new_picture_takes_a_name_free_ignoring_case(conventional, tmp_path):
    """Media kept under word/MEDIA/: the next picture must not be named
    word/media/image1.png beside word/MEDIA/image1.png (equal ignoring case,
    which Word refuses)."""
    moves = {n: "word/MEDIA/" + n.rsplit("/", 1)[1] for n in names(conventional)
             if n.startswith("word/media/")}
    doc = relocate(conventional, tmp_path / "upper_media.docx", moves)
    srv.insert_image(str(doc), make_png(tmp_path / "leaf.png", rgb=(5, 150, 5)), width_pt=20)
    lowered = [n.lower() for n in names(doc)]
    assert len(lowered) == len(set(lowered)), sorted(names(doc))
    assert srv.list_elements(str(doc), "images")["count"] == 2


def test_redaction_reports_text_left_in_a_part_nothing_relates(conventional, tmp_path):
    """Word never shows the stale part, but its words are in the file: the
    redaction must not call the file clean, and must name the part as the
    file names it."""
    doc = relocate(conventional, tmp_path / "stale_redact.docx",
                   {"word/document.xml": "word/document2.xml"}, extra={"word/document.xml": STALE})
    out = srv.redact_text(str(doc), [{"find": "Stale draft"}])
    assert out["ok"] is False and out["error"]["code"] == "REDACTION_INCOMPLETE", out
    residual = out["error"]["details"]["residual"]
    assert {r["part"] for r in residual} == {"word/document.xml"}, residual


def test_a_first_page_header_copied_with_its_picture_links_relatively(doc):
    """A new first-page header starts as a copy of what the page showed,
    picture included: its relationship part is new, so its target is
    written relative to the new header, as Word writes it."""
    before = names(doc)
    out, err = call("word_edit", "insert_paragraphs", file_path=str(doc),
                    paragraphs=[{"text": "First page head"}],
                    location={"header": {"section": 0, "ref_type": "first"}})
    assert not err, out
    assert_every_target_resolves(doc)
    new_rels = [n for n in names(doc) - before if n.endswith(".rels")]
    assert new_rels, sorted(names(doc) - before)
    for rels in new_rels:
        for rel in etree.fromstring(read(doc, rels)):
            assert not rel.get("Target").startswith("/"), (rels, rel.get("Target"))
    headers = srv.get_headers_footers(str(doc))["headers"]
    copied = [h for h in headers if "First page head" in h["text"]]
    assert len(copied) == 1 and len(copied[0].get("images", [])) == 1, headers
