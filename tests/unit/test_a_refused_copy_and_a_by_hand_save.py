"""A refused copy overwrite answers in the family's typed words and leaves nothing behind, and
a save that cannot use Windows' replace keeps the file's own permissions and other streams, or
says it could not. File tier, no Word.

copy_document overwrite=True used to answer INTERNAL_ERROR when another program held the
destination, and left a visible temporary file beside it. Where ReplaceFileW is unavailable
(error 50: some network and WebDAV drives) a save replaced the file by hand: a document
restricted to its owner took its folder's permissions and lost its other named streams, and the
answer said nothing.
"""
from __future__ import annotations

import os
import subprocess
import sys

import pytest

from word_mcp import server as srv
from word_mcp.core import safesave
from word_mcp.core.errors import DocumentLocked

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="Windows file semantics")


def _make(p, text):
    srv.create_document(str(p))
    srv.insert_paragraphs(str(p), [{"text": text}], live="off")


def test_a_refused_copy_overwrite_is_document_locked_and_leaves_nothing(tmp_path):
    win32file = pytest.importorskip("win32file")
    import win32con

    src, dest = tmp_path / "src.docx", tmp_path / "Report.docx"
    _make(src, "source")
    _make(dest, "destination")
    before = dest.read_bytes()
    holder = win32file.CreateFile(str(dest), win32con.GENERIC_READ,
                                  win32con.FILE_SHARE_READ | win32con.FILE_SHARE_WRITE, None,
                                  win32con.OPEN_EXISTING, 0, None)
    try:
        with pytest.raises(DocumentLocked) as caught:
            srv.copy_document(str(src), str(dest), overwrite=True)
    finally:
        holder.Close()
    assert "nothing was changed" in str(caught.value)
    assert dest.read_bytes() == before
    left = sorted(x.name for x in tmp_path.iterdir()
                  if x.name not in ("src.docx", "Report.docx") and not x.name.startswith("."))
    assert left == [], f"a refused copy left {left} beside the document"


def _sddl(p):
    import win32security

    sd = win32security.GetFileSecurity(str(p), win32security.DACL_SECURITY_INFORMATION)
    return win32security.ConvertSecurityDescriptorToStringSecurityDescriptor(
        sd, win32security.SDDL_REVISION_1, win32security.DACL_SECURITY_INFORMATION)


def _restricted(tmp_path):
    p = tmp_path / "Restricted.docx"
    _make(p, "x")
    subprocess.run(["icacls", str(p), "/inheritance:r", "/grant:r", f"{os.environ['USERNAME']}:(F)"],
                   capture_output=True, stdin=subprocess.DEVNULL, creationflags=0x08000000)
    with open(f"{p}:ks4note", "wb") as fh:
        fh.write(b"other stream")
    return p


def test_a_by_hand_save_keeps_the_files_own_permissions_and_streams(tmp_path, monkeypatch):
    pytest.importorskip("win32security")
    p = _restricted(tmp_path)
    before = _sddl(p)
    monkeypatch.setattr(safesave, "_replace_file_w_error", lambda src, dst, backup=None: 50)
    out = srv.insert_paragraphs(str(p), [{"text": "y"}], live="off")
    assert _sddl(p) == before, "the owner-only permissions became the folder's"
    with open(f"{p}:ks4note", "rb") as fh:
        assert fh.read() == b"other stream"
    assert "save_warning" not in out


def test_a_by_hand_save_that_cannot_keep_the_permissions_says_so(tmp_path, monkeypatch):
    pytest.importorskip("win32security")
    p = _restricted(tmp_path)
    monkeypatch.setattr(safesave, "_replace_file_w_error", lambda src, dst, backup=None: 50)
    monkeypatch.setattr(safesave, "_put_dacl", lambda path, own: False)
    out = srv.insert_paragraphs(str(p), [{"text": "y"}], live="off")
    assert "permissions" in out.get("save_warning", ""), out
