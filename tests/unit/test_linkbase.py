"""core/linkbase.py: a copy written into another folder keeps each relative
link naming the same file (file level; starts no Word)."""

from __future__ import annotations

import io
import os
import zipfile

from word_mcp.core import linkbase

R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _package(targets: list[tuple[str, str, bool]]) -> bytes:
    rels = "".join(
        f'<Relationship Id="rId{i}" Type="{R}/{kind}" Target="{t}"'
        + (' TargetMode="External"' if external else "") + "/>"
        for i, (kind, t, external) in enumerate(targets, start=1))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", "<w:document/>")
        z.writestr("word/_rels/document.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns='
                   f'"http://schemas.openxmlformats.org/package/2006/relationships">{rels}'
                   "</Relationships>")
    return buf.getvalue()


def _targets(payload: bytes) -> list[str]:
    import re

    with zipfile.ZipFile(io.BytesIO(payload)) as z:
        x = z.read("word/_rels/document.xml.rels").decode()
    return re.findall(r'Target="([^"]*)"', x)


def test_relative_links_name_the_same_files_from_the_new_folder(tmp_path):
    src, out = tmp_path / "a" / "links", tmp_path / "b"
    payload = _package([("hyperlink", "Source.docx", True), ("hyperlink", "sub/Two.docx", True),
                        ("hyperlink", "../Up.docx", True), ("image", "pic.png", True),
                        ("hyperlink", "My%20Notes.docx#_Toc1", True)])
    new, n = linkbase.rebase(payload, src, out)
    assert n == 5
    got = _targets(new)
    assert got == ["../a/links/Source.docx", "../a/links/sub/Two.docx", "../a/Up.docx",
                   "../a/links/pic.png", "../a/links/My%20Notes.docx#_Toc1"]
    for before, after in zip(_targets(payload), got):
        path = lambda base, t: os.path.normpath(os.path.join(base, t.split("#")[0].replace("%20", " ")))  # noqa: E731
        assert path(out, after) == path(src, before)


def test_other_links_and_parts_are_left_as_they_are(tmp_path):
    payload = _package([("hyperlink", "https://example.com/a", True),
                        ("hyperlink", "mailto:someone@example.com", True),
                        ("hyperlink", "file:///C:/Docs/Abs.docx", True),
                        ("hyperlink", "#_Bookmark", True),
                        ("image", "media/image1.png", False)])
    new, n = linkbase.rebase(payload, tmp_path / "a", tmp_path / "b")
    assert n == 0 and new == payload


def test_the_same_folder_changes_nothing(tmp_path):
    payload = _package([("hyperlink", "Source.docx", True)])
    new, n = linkbase.rebase(payload, tmp_path, tmp_path / "." )
    assert n == 0 and new is payload


def test_a_link_on_another_drive_is_written_in_full(tmp_path, monkeypatch):
    def other_drive(path, start):
        raise ValueError("path is on mount 'D:', start on mount 'C:'")

    monkeypatch.setattr(linkbase.os.path, "relpath", other_drive)
    new, n = linkbase.rebase(_package([("hyperlink", "Source.docx", True)]), tmp_path / "a",
                             tmp_path / "b")
    assert n == 1
    (target,) = _targets(new)
    assert target.startswith("file:///") and target.endswith("/a/Source.docx"), target
