"""Every save route says when it could not keep a file's own permissions or other streams.

Where Windows' ReplaceFileW is not available (some network and WebDAV drives), a save replaces
the file by hand and puts its permissions and named streams back itself; when Windows will not
let it, the answer says so in `save_warning` (core/safesave.py replace_preserving). The single
edit and the restore said it; the routes through Word, the multi-file batch, the split parts and
the PDF import's own round trip now say it too. File tier: Word's step is played by a copy.
"""
from __future__ import annotations

import sys

import pytest

from word_mcp import server as srv
from word_mcp.com import bridge
from word_mcp.core import safesave

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="Windows file permissions")


@pytest.fixture
def by_hand_without_permissions(monkeypatch):
    """ReplaceFileW unavailable (error 50), and the file's own permissions
    cannot be put back afterwards."""
    monkeypatch.setattr(safesave, "_replace_file_w_error", lambda src, dst, backup=None: 50)
    monkeypatch.setattr(safesave, "_own_dacl", lambda path: ("its own", True))
    monkeypatch.setattr(safesave, "_put_dacl", lambda path, own: False)


def _doc(tmp_path, name="Report.docx"):
    p = tmp_path / name
    srv.create_document(str(p), title="R")
    srv.insert_paragraphs(str(p), [{"text": "Body."}], live="off")
    return p


def test_a_pdf_export_over_an_existing_pdf_says_so(tmp_path, monkeypatch, by_hand_without_permissions):
    p = _doc(tmp_path)
    pdf = tmp_path / "Report.pdf"
    pdf.write_bytes(b"%PDF-1.7\n% the earlier export\n")

    def word_exports(src, staged, out, timeout=None):
        staged.write_bytes(b"%PDF-1.7\n% the new export\n")
        return {}

    monkeypatch.setattr(bridge, "_export_pdf_in_word", word_exports)
    out = bridge.export_pdf(str(p), str(pdf), overwrite=True)
    assert "Report.pdf's own permissions" in out.get("save_warning", ""), out
    assert pdf.read_bytes().endswith(b"the new export\n")


def test_a_field_refresh_says_so(tmp_path, monkeypatch, by_hand_without_permissions):
    p = _doc(tmp_path)

    def word_refreshes(src, staged, timeout=None):
        return {"fields_updated": 0}

    monkeypatch.setattr(bridge, "_refresh_fields_in_word", word_refreshes)
    out = bridge.refresh_fields(str(p))
    assert "Report.docx's own permissions" in out.get("save_warning", ""), out


def test_a_route_with_nothing_lost_says_nothing(tmp_path, monkeypatch):
    p = _doc(tmp_path)
    monkeypatch.setattr(bridge, "_refresh_fields_in_word", lambda src, staged, timeout=None: {})
    out = bridge.refresh_fields(str(p))
    assert "save_warning" not in out, out
    assert bridge._warned({}) == {}, "a warning outlived the route that had it"


def test_the_multi_file_batch_says_so_per_file(tmp_path, by_hand_without_permissions):
    from word_mcp.ops import batch

    a, b = _doc(tmp_path, "a.docx"), _doc(tmp_path, "b.docx")
    res = batch.batch_apply([str(a), str(b)],
                            [{"tool": "add_watermark", "params": {"text": "DRAFT"}}], backup=False)
    assert res["saved"] == [str(a), str(b)], res
    for entry in res["files"]:
        assert "own permissions" in entry.get("save_warning", ""), entry


def test_a_split_part_says_so(tmp_path, by_hand_without_permissions):
    """A part is a copy of the source saved in place; under the same drive
    condition its answer says what that save could not keep."""
    from word_mcp.ops import dataio

    src = tmp_path / "book.docx"
    srv.create_document(str(src))
    srv.insert_paragraphs(str(src), [{"text": "One", "style": "Heading 1"}, {"text": "a"},
                                     {"text": "Two", "style": "Heading 1"}, {"text": "b"}], live="off")
    out = tmp_path / "parts"
    res = dataio.split_document(str(src), str(out))
    assert res["files"] and all("own permissions" in f.get("save_warning", "")
                                for f in res["files"]), res
