"""Document kind (the package follows the file extension), header and footer
stories and related items, the parts that need no Word. Every call goes
through the family surface the way a client makes it (family_harness), so
argument names, location shapes and refusal codes are tested as shipped.

The hidden-Word halves (Word's own verdict on the files written here) are in
test_written_files_open_clean.py."""

from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

import pytest
from lxml import etree

import family_harness as fh
from word_mcp import server as srv

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

MAIN = {
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    ".dotx": "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
    ".docm": "application/vnd.ms-word.document.macroEnabled.main+xml",
    ".dotm": "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
}
KIND = {".docx": "document", ".dotx": "template", ".docm": "macro_enabled_document",
        ".dotm": "macro_enabled_template"}


def main_type(path) -> str | None:
    with zipfile.ZipFile(path) as z:
        ct = etree.fromstring(z.read("[Content_Types].xml"))
    for el in ct:
        if el.get("PartName") == "/word/document.xml":
            return el.get("ContentType")
    return None


def names(path) -> set[str]:
    with zipfile.ZipFile(path) as z:
        return set(z.namelist())


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, err


def _rewrite(path, edit):
    """Rewrite a package's parts through edit(parts: dict) -> dict."""
    with zipfile.ZipFile(path) as z:
        parts = {i.filename: z.read(i.filename) for i in z.infolist()}
    parts = edit(parts)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    Path(path).write_bytes(buf.getvalue())


def _set_main_type(parts, ctype):
    ct = etree.fromstring(parts["[Content_Types].xml"])
    for el in ct:
        if el.get("PartName") == "/word/document.xml":
            el.set("ContentType", ctype)
    parts["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True,
                                                  encoding="UTF-8", standalone=True)
    return parts


def _add_fake_vba(parts):
    """A macro-enabled package's VBA chain: vbaProject.bin (related from the
    document), its own rels to vbaData.xml, the bin Default and the vbaData
    Override. The bytes are not a real VBA project; only the package
    structure matters here."""
    ct = etree.fromstring(parts["[Content_Types].xml"])
    d = etree.SubElement(ct, f"{{{CT_NS}}}Default")
    d.set("Extension", "bin")
    d.set("ContentType", "application/vnd.ms-office.vbaProject")
    o = etree.SubElement(ct, f"{{{CT_NS}}}Override")
    o.set("PartName", "/word/vbaData.xml")
    o.set("ContentType", "application/vnd.ms-word.vbaData+xml")
    parts["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True,
                                                  encoding="UTF-8", standalone=True)
    rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
    r = etree.SubElement(rels, f"{{{REL_NS}}}Relationship")
    r.set("Id", "rIdVba1")
    r.set("Type", "http://schemas.microsoft.com/office/2006/relationships/vbaProject")
    r.set("Target", "vbaProject.bin")
    parts["word/_rels/document.xml.rels"] = etree.tostring(
        rels, xml_declaration=True, encoding="UTF-8", standalone=True)
    parts["word/vbaProject.bin"] = b"\xd0\xcf\x11\xe0not-a-real-vba-project"
    parts["word/_rels/vbaProject.bin.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/'
        b'relationships/wordVbaData" Target="vbaData.xml"/></Relationships>')
    parts["word/vbaData.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"/>')
    return _set_main_type(parts, MAIN[".docm"])


# =========================================================================
# A .dotx path wrote a .docx package (and the same mismatch elsewhere)


@pytest.mark.parametrize("ext", [".docx", ".dotx", ".docm", ".dotm"])
def test_959_create_document_writes_the_kind_its_extension_names(tmp_path, ext):
    f = tmp_path / f"new{ext}"
    out, err = call("word_document", "create_document", file_path=str(f))
    assert not err, out
    assert main_type(f) == MAIN[ext]
    assert out.get("file_type") == KIND[ext], out


@pytest.mark.parametrize("name", ["new.txt", "new.doc", "new.pptx", "new"])
def test_959_create_document_refuses_an_extension_word_cannot_open_as_written(tmp_path, name):
    f = tmp_path / name
    out, err = call("word_document", "create_document", file_path=str(f))
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    assert ".dotx" in out["error"]["message"], out
    assert not f.exists()


@pytest.mark.parametrize("src_ext,dst_ext", [(".docx", ".dotx"), (".dotx", ".docx"),
                                             (".docx", ".docm"), (".dotx", ".dotm")])
def test_959_copy_document_to_another_kind_converts_the_package(tmp_path, src_ext, dst_ext):
    src = tmp_path / f"src{src_ext}"
    srv.create_document(str(src))
    srv.insert_paragraphs(str(src), [{"text": "Letterhead body"}])
    dst = tmp_path / f"dst{dst_ext}"
    out, err = call("word_document", "copy_document", file_path=str(src), dest_path=str(dst))
    assert not err, out
    assert main_type(dst) == MAIN[dst_ext]
    assert out.get("file_type") == KIND[dst_ext], out
    assert out.get("converted_from") == KIND[src_ext], out
    assert main_type(src) == MAIN[src_ext]  # the source is untouched
    assert "Letterhead body" in " ".join(p["text"] for p in srv.get_text(str(dst)))


def test_959_copy_document_same_kind_stays_byte_for_byte(tmp_path):
    src = tmp_path / "a.dotx"
    srv.create_document(str(src))
    dst = tmp_path / "b.dotx"
    out, err = call("word_document", "copy_document", file_path=str(src), dest_path=str(dst))
    assert not err, out
    assert dst.read_bytes() == src.read_bytes()
    assert "converted_from" not in out


def test_959_macros_are_removed_when_the_output_kind_cannot_hold_them(tmp_path):
    src = tmp_path / "macro.docm"
    srv.create_document(str(src))
    _rewrite(src, _add_fake_vba)
    assert "word/vbaProject.bin" in names(src)
    dst = tmp_path / "plain.docx"
    out, err = call("word_document", "copy_document", file_path=str(src), dest_path=str(dst))
    assert not err, out
    assert out.get("macros_removed") is True, out
    assert main_type(dst) == MAIN[".docx"]
    left = names(dst)
    assert not {"word/vbaProject.bin", "word/vbaData.xml",
                "word/_rels/vbaProject.bin.rels"} & left, left
    with zipfile.ZipFile(dst) as z:
        rels = z.read("word/_rels/document.xml.rels").decode()
        ct = z.read("[Content_Types].xml").decode()
    assert "vbaProject" not in rels and "vbaProject" not in ct and "vbaData" not in ct
    # macro-enabled to macro-enabled keeps them
    dst2 = tmp_path / "keep.dotm"
    out, err = call("word_document", "copy_document", file_path=str(src), dest_path=str(dst2))
    assert not err and "macros_removed" not in out, out
    assert "word/vbaProject.bin" in names(dst2) and main_type(dst2) == MAIN[".dotm"]


def test_959_mail_merge_from_a_template_writes_real_documents(tmp_path):
    tpl = tmp_path / "letter.dotx"
    srv.create_document(str(tpl))
    srv.insert_paragraphs(str(tpl), [{"text": "Dear {{name}},"}])
    _rewrite(tpl, lambda p: _set_main_type(p, MAIN[".dotx"]))  # a real template
    out, err = call("word_document", "mail_merge", template_path=str(tpl),
                    data_rows=[{"name": "Ann"}, {"name": "Bo"}],
                    output_dir=str(tmp_path / "out"))
    assert not err, out
    assert len(out["outputs"]) == 2
    for o in out["outputs"]:
        assert o.endswith(".docx")
        assert main_type(o) == MAIN[".docx"], o
    assert out.get("file_type") == "document" and out.get("converted_from") == "template", out
    assert main_type(tpl) == MAIN[".dotx"]


def test_959_split_of_a_template_writes_real_documents(tmp_path):
    tpl = tmp_path / "book.dotx"
    srv.create_document(str(tpl))
    srv.insert_paragraphs(str(tpl), [{"text": "One", "heading_level": 1},
                                     {"text": "body one"},
                                     {"text": "Two", "heading_level": 1},
                                     {"text": "body two"}])
    _rewrite(tpl, lambda p: _set_main_type(p, MAIN[".dotx"]))  # a real template
    out, err = call("word_document", "split_document", file_path=str(tpl),
                    output_dir=str(tmp_path / "parts"))
    assert not err, out
    files = sorted((tmp_path / "parts").glob("*.docx"))
    assert len(files) >= 2
    for f in files:
        assert main_type(f) == MAIN[".docx"], f


def test_959_an_edit_repairs_a_file_whose_type_disagrees_with_its_name(tmp_path):
    """The symptom file: a .dotx holding a document package. Any save
    now writes the type the name says, and the result says so."""
    f = tmp_path / "broken.dotx"
    srv.create_document(str(tmp_path / "x.docx"))
    (tmp_path / "x.docx").rename(f)
    _rewrite(f, lambda p: _set_main_type(p, MAIN[".docx"]))
    info, err = call("word_read", "get_document_info", file_path=str(f))
    assert not err, info
    assert info.get("file_type") == "document", info
    assert "file_type_mismatch" in info, info
    out, err = call("word_edit", "insert_paragraphs", file_path=str(f),
                    paragraphs=[{"text": "fixed"}])
    assert not err, out
    assert main_type(f) == MAIN[".dotx"]
    assert out.get("file_type") == "template" and out.get("converted_from") == "document", out
    info, err = call("word_read", "get_document_info", file_path=str(f))
    assert info.get("file_type") == "template" and "file_type_mismatch" not in info, info


def test_959_diagnose_document_reports_a_type_that_disagrees_with_the_name(tmp_path):
    f = tmp_path / "broken.dotx"
    srv.create_document(str(tmp_path / "x.docx"))
    (tmp_path / "x.docx").rename(f)
    out, err = call("word_read", "diagnose_document", file_path=str(f))
    assert not err, out
    blob = json.dumps(out)
    assert "file_type_mismatch" in blob, blob[:2000]
