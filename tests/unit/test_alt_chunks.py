"""altChunk documents: content Word imports when it opens the file.

A w:altChunk points at a part in another format (HTML, MHT, RTF, plain text
or a whole .docx). Server-side generators insert HTML this way, and Word
shows it as ordinary paragraphs. The reads saw nothing of it, and redaction
listed the HTML part as "binary content, not examined" while reporting the
document clean. Now the reads say a chunk is there, where, and what format;
redaction and anonymization refuse with a plain reason; verification never
says clean while a chunk is unexamined.

Every document here is made up in code."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read, redaction

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL = R
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
AF = f"{REL}/aFChunk"
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
SECRET = "Imported made-up passphrase"


def _p(text: str) -> str:
    return f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"


def make_doc(path: Path, *, chunks: bool = True) -> Path:
    """Body: p0, an HTML chunk, p1, a table whose cell holds a text chunk,
    p2; a header holding an RTF chunk. chunks=False: the same without them."""
    alt = (lambda rid: f'<w:altChunk r:id="{rid}"/>') if chunks else (lambda rid: "")
    body = (_p("Opening made-up paragraph.") + alt("rIdA1") + _p("Middle made-up paragraph.")
            + "<w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc>"
            + _p("Cell made-up text.") + alt("rIdA2") + "</w:tc></w:tr></w:tbl>"
            + _p("Closing made-up paragraph."))
    sect = '<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr>'
    doc = (f'{DECL}<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}{sect}'
           "</w:body></w:document>")
    header = (f'{DECL}<w:hdr xmlns:w="{W}" xmlns:r="{R}">' + _p("Made-up header.")
              + alt("rIdA1") + "</w:hdr>")
    rels = [("rIdH1", f"{REL}/header", "header1.xml")]
    if chunks:
        rels += [("rIdA1", AF, "afchunk1.htm"), ("rIdA2", AF, "/word/afchunk2.txt")]
    doc_rels = "".join(f'<Relationship Id="{i}" Type="{t}" Target="{g}"/>' for i, t, g in rels)
    overrides = ('<Override PartName="/word/document.xml" ContentType="application/vnd.'
                 'openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                 '<Override PartName="/word/header1.xml" ContentType="application/vnd.'
                 'openxmlformats-officedocument.wordprocessingml.header+xml"/>')
    if chunks:
        overrides += ('<Override PartName="/word/afchunk1.htm" ContentType="text/html"/>'
                      '<Override PartName="/word/afchunk2.txt" ContentType="text/plain"/>'
                      '<Override PartName="/word/afchunk3.rtf" ContentType="application/rtf"/>')
    parts = {
        "[Content_Types].xml": (
            f'{DECL}<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.'
            'openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType='
            f'"application/xml"/>{overrides}</Types>'),
        "_rels/.rels": (f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" '
                        f'Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>'),
        "word/document.xml": doc,
        "word/_rels/document.xml.rels": f'{DECL}<Relationships xmlns="{PKG_REL}">{doc_rels}</Relationships>',
        "word/header1.xml": header,
    }
    if chunks:
        parts["word/_rels/header1.xml.rels"] = (
            f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rIdA1" Type="{AF}" '
            'Target="afchunk3.rtf"/></Relationships>')
        parts["word/afchunk1.htm"] = (
            "<!DOCTYPE html><html><body><h1>Made-up imported heading</h1>"
            f"<p>{SECRET} sits in a paragraph Word shows.</p></body></html>")
        parts["word/afchunk2.txt"] = f"{SECRET} in a table cell."
        parts["word/afchunk3.rtf"] = "{\\rtf1\\ansi " + SECRET + " in the header.}"
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def _call(tool, op, args):
    payload, is_error, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, is_error


EXPECTED = [
    {"part": "word/document.xml", "where": "body", "after_paragraph": 0,
     "before_paragraph": 1, "chunk_part": "word/afchunk1.htm", "content_type": "text/html",
     "format": "HTML"},
    {"part": "word/document.xml", "where": "table", "table": 0,
     "chunk_part": "word/afchunk2.txt", "content_type": "text/plain", "format": "plain text"},
    {"part": "word/header1.xml", "where": "header",
     "chunk_part": "word/afchunk3.rtf", "content_type": "application/rtf", "format": "RTF"},
]


def _strip(chunks):
    return [{k: v for k, v in c.items() if k in EXPECTED[0] or k in EXPECTED[1]} for c in chunks]


# ------------------------------------------------------------------ reads

def test_document_info_says_where_each_chunk_is(tmp_path):
    info = read.get_document_info(DocxPackage(make_doc(tmp_path / "a.docx")))
    assert _strip(info["alt_chunks"]) == EXPECTED
    assert "imports" in info["alt_chunks_note"]


def test_the_read_surface_reports_chunks_on_every_main_read(tmp_path):
    f = str(make_doc(tmp_path / "s.docx"))
    info, err = _call("word_read", "get_document_info", {"file_path": f, "live": "off"})
    assert not err and len(info["alt_chunks"]) == 3
    text, err = _call("word_read", "get_text", {"file_path": f, "live": "off"})
    extras = [e for e in text["result"] if e.get("source") == "alt_chunk"]
    assert not err and [e["chunk_part"] for e in extras] == [
        "word/afchunk1.htm", "word/afchunk2.txt", "word/afchunk3.rtf"]
    assert all(e["index"] is None for e in extras)
    body = [e["text"] for e in text["result"] if e.get("index") is not None]
    assert body == ["Opening made-up paragraph.", "Middle made-up paragraph.",
                    "Closing made-up paragraph."]
    outline, err = _call("word_read", "get_outline", {"file_path": f, "live": "off"})
    assert not err and len(outline["alt_chunks"]) == 3
    count, err = _call("word_read", "word_count", {"file_path": f, "live": "off"})
    assert not err and len(count["alt_chunks"]) == 3 and "not counted" in count["alt_chunks_note"]
    view, err = _call("word_read", "get_document_view", {"file_path": f})
    assert not err and len(view["alt_chunks"]) == 3


def test_a_document_without_chunks_reads_exactly_as_before(tmp_path):
    f = str(make_doc(tmp_path / "plain.docx", chunks=False))
    for op in ("get_document_info", "get_outline", "word_count", "get_document_view"):
        res, err = _call("word_read", op, {"file_path": f})
        assert not err and "alt_chunks" not in res, op
    text, _ = _call("word_read", "get_text", {"file_path": f})
    assert not [e for e in text["result"] if e.get("source") == "alt_chunk"]


def test_a_sliced_read_lists_only_the_chunks_inside_the_slice(tmp_path):
    pkg = DocxPackage(make_doc(tmp_path / "slice.docx"))
    first = [e for e in read.get_paragraphs(pkg, 0, 1) if e.get("source") == "alt_chunk"]
    assert first == []
    second = [e for e in read.get_paragraphs(pkg, 1, 2) if e.get("source") == "alt_chunk"]
    assert [e["chunk_part"] for e in second] == ["word/afchunk1.htm"]


# ------------------------------------------------------- redaction refuses

def test_redact_text_refuses_and_changes_nothing(tmp_path):
    f = make_doc(tmp_path / "r.docx")
    before = f.read_bytes()
    res, err = _call("word_edit", "redact_text",
                     {"file_path": str(f), "targets": [{"find": SECRET}]})
    assert err and res["error"]["code"] == "UNSUPPORTED_CONTENT", res
    msg = res["error"]["message"]
    assert "altChunk" in msg and "word/afchunk1.htm" in msg and "Nothing was changed" in msg
    assert f.read_bytes() == before


def test_anonymize_refuses_and_writes_no_mapping(tmp_path):
    f = make_doc(tmp_path / "an.docx")
    before = f.read_bytes()
    res, err = _call("word_review", "anonymize_for_review",
                     {"file_path": str(f), "author_names": ["Made Up Author"]})
    assert err and res["error"]["code"] == "UNSUPPORTED_CONTENT", res
    assert "altChunk" in res["error"]["message"]
    assert f.read_bytes() == before
    assert not list(tmp_path.glob("*.anonymization.json"))


def test_verification_never_says_clean_while_a_chunk_is_unexamined(tmp_path):
    res = redaction.verify_redaction(DocxPackage(make_doc(tmp_path / "v.docx")),
                                     [{"find": SECRET}])
    assert res["clean"] is False
    entry = next(e for e in res["not_examined"] if e["class"] == "imported content (altChunk)")
    assert entry["names"] == ["word/afchunk1.htm", "word/afchunk2.txt", "word/afchunk3.rtf"]
    assert not any(e["class"] == "other binary parts" for e in res["not_examined"])
    control = redaction.verify_redaction(
        DocxPackage(make_doc(tmp_path / "c.docx", chunks=False)), [{"find": SECRET}])
    assert control["clean"] is True


def test_validate_redaction_check_fails_on_a_chunk(tmp_path):
    f = str(make_doc(tmp_path / "val.docx"))
    res, err = _call("word_read", "validate", {"file_path": f, "checks": ["redaction"],
                                               "options": {"redaction": {"targets": [
                                                   {"find": SECRET}]}}})
    assert not err, res
    assert res["results"]["redaction"]["passed"] is False, res
