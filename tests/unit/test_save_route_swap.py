"""The in-place save route through ReplaceFileW, in the cases a sibling
editor's release check found failing (file mode only; starts no Word).

- A folder where owners may not change permissions (OWNER RIGHTS: Modify,
  a common share hardening): a save must still succeed and keep the Mark
  of the Web and the creation time.
- A save cut off between ReplaceFileW's two moves leaves the document
  missing, its old file at the backup name and the new one at its temporary
  name: a read names where it is and moves nothing, and the next edit puts
  the old file back. A leftover copy beside a document that is there goes
  on the next save.
- A read that arrives while another server's save has the old file aside
  waits for it, on every route that reads the document.
- A refused save or restore keeps the backup the user would undo to.
"""

from __future__ import annotations

import os
import subprocess
import sys
import threading
import time
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp import server as srv
from word_mcp.core import safesave
from word_mcp.core.package import DocxPackage

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="Windows file identity and ReplaceFileW")
NO_WINDOW = 0x08000000


@pytest.fixture(scope="module")
def harness():
    return fh.start()


def _doc(path: Path, text: str = "v1") -> Path:
    srv.create_document(str(path))
    srv.insert_paragraphs(str(path), [{"text": text}], backup=False)
    return path


def _text(path) -> str:
    import re
    import zipfile

    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf8")
    return " ".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml))


# ------------------------------------------------ owners may not change permissions


def _icacls(*args):
    return subprocess.run(["icacls", *map(str, args)], capture_output=True, text=True,
                          stdin=subprocess.DEVNULL, creationflags=NO_WINDOW, timeout=60)


def _my_sid() -> str:
    out = subprocess.run(["whoami", "/user", "/fo", "csv", "/nh"], capture_output=True, text=True,
                         stdin=subprocess.DEVNULL, creationflags=NO_WINDOW, timeout=60).stdout
    return out.strip().split(",")[-1].strip('"')


def test_a_save_where_owners_may_not_change_permissions_succeeds_and_keeps_identity(tmp_path):
    import file_identity as fid

    folder = tmp_path / "share"
    folder.mkdir()
    r = _icacls(folder, "/inheritance:r", "/grant:r", f"*{_my_sid()}:(OI)(CI)M", "*S-1-3-4:(OI)(CI)M")
    assert r.returncode == 0, r.stdout + r.stderr
    doc = _doc(folder / "shared.docx")
    with open(f"{doc}:Zone.Identifier", "wb") as fh_:
        fh_.write(fid.MOTW)
    import pywintypes
    import win32con
    import win32file

    h = win32file.CreateFile(str(doc), win32con.GENERIC_WRITE, 7, None, win32con.OPEN_EXISTING,
                             win32file.FILE_FLAG_BACKUP_SEMANTICS, None)
    try:
        win32file.SetFileTime(h, pywintypes.Time(fid.OLD_CREATION), None, None)
    finally:
        h.Close()
    acl_before = fid.owner_only_sddl(doc)
    out = srv.insert_paragraphs(str(doc), [{"text": "Edited in the share."}])
    assert out.get("saved"), out
    assert "Edited in the share." in _text(doc)
    assert fid.read_stream(doc, "Zone.Identifier") == fid.MOTW
    assert fid.creation_time(doc) == fid.OLD_CREATION
    assert fid.owner_only_sddl(doc) == acl_before


# ------------------------------------------------ a save cut off mid-swap


def _cut_off_mid_swap(doc: Path, new_text: str = "the new version") -> tuple[Path, Path]:
    """The state a save leaves when its process ends between ReplaceFileW's
    two moves: the old file at the backup name, the new one at the save's
    temporary name, nothing at the document's path."""
    tmp = doc.with_name(doc.name + ".word-mcp-tmp")
    pkg = DocxPackage(doc)
    from word_mcp.ops import text as tx

    tx.insert_paragraphs(pkg, [{"text": new_text}], at_end=True)
    pkg.save(tmp, do_backup=False)
    aside = doc.with_name(f"{safesave._swap_prefix(doc.name)}{'7' * 32}.tmp")
    os.replace(doc, aside)
    old = time.time() - 30
    os.utime(tmp, (old, old))
    return aside, tmp


def test_a_read_names_a_document_a_cut_off_save_left_aside_and_moves_nothing(tmp_path):
    from word_mcp.core.errors import DocumentNotFound

    doc = _doc(tmp_path / "cut.docx", "the old version")
    aside, tmp = _cut_off_mid_swap(doc)
    assert not doc.exists()
    with pytest.raises(DocumentNotFound) as caught:
        DocxPackage(doc)  # a read never moves a file
    assert aside.name in str(caught.value) and "puts it back" in str(caught.value)
    assert aside.exists() and tmp.exists() and not doc.exists()


def test_the_next_edit_puts_it_back_and_applies(harness, tmp_path):
    doc = _doc(tmp_path / "cut2.docx", "the old version")
    _cut_off_mid_swap(doc)
    payload, is_err, _ = harness.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": str(doc), "paragraphs": [{"text": "after the put-back"}], "backup": False}})
    assert not is_err, payload
    text = _text(doc)
    assert "the old version" in text and "after the put-back" in text


def test_a_document_the_user_deleted_is_not_brought_back(tmp_path):
    """A leftover copy alone (no interrupted save beside it) is not proof the
    document went missing in a save: the user may have deleted it."""
    from word_mcp.core.errors import DocumentNotFound

    doc = _doc(tmp_path / "gone.docx", "the old version")
    aside = doc.with_name(f"{safesave._swap_prefix(doc.name)}{'8' * 32}.tmp")
    os.replace(doc, aside)
    with pytest.raises(DocumentNotFound):
        DocxPackage(doc)
    assert not doc.exists() and aside.exists()


def test_a_leftover_beside_a_present_document_goes_on_the_next_save(tmp_path):
    doc = _doc(tmp_path / "stray.docx")
    stray = doc.with_name(f"{safesave._swap_prefix(doc.name)}{'9' * 32}.tmp")
    stray.write_bytes(doc.read_bytes())
    old = time.time() - 3600
    os.utime(stray, (old, old))
    srv.insert_paragraphs(str(doc), [{"text": "a save"}], backup=False)
    assert not stray.exists()


# ------------------------------------------------ reads during another server's swap

HOLD_S = 0.15


def _while_swapped(doc: Path, fn):
    aside = doc.with_name(f"{safesave._swap_prefix(doc.name)}{'5' * 32}.tmp")
    os.replace(doc, aside)
    assert safesave.replace_in_flight(doc) and not doc.exists()
    t = threading.Thread(target=lambda: (time.sleep(HOLD_S), os.replace(aside, doc)))
    t.start()
    try:
        return fn()
    finally:
        t.join()


@pytest.mark.parametrize("route", ["get_text", "copy_document", "snapshot", "split_document"])
def test_a_read_route_waits_out_another_servers_swap(harness, tmp_path, route):
    doc = _doc(tmp_path / "source.docx")
    srv.insert_paragraphs(str(doc), [{"text": "Part one", "heading_level": 1}, {"text": "Body."}],
                          backup=False)
    calls = {
        "get_text": ("word_read", "get_text", {"file_path": str(doc)}),
        "copy_document": ("word_document", "copy_document",
                          {"file_path": str(doc), "dest_path": str(tmp_path / "copy.docx")}),
        "snapshot": ("word_document", "manage_backups",
                     {"action": "snapshot", "file_path": str(doc), "dest_dir": str(tmp_path)}),
        "split_document": ("word_document", "split_document",
                           {"file_path": str(doc), "output_dir": str(tmp_path / "parts")}),
    }
    tool, op, args = calls[route]
    payload, is_err, _ = _while_swapped(doc, lambda: harness.call(tool, {"op": op, "args": args}))
    assert not is_err or payload["error"]["code"] != "NOT_FOUND", payload


def test_the_word_routes_wait_out_another_servers_swap(tmp_path):
    """Every hidden-Word route checks its files with one helper; tested at
    the check, so no Word is started."""
    from word_mcp.com import bridge

    doc = _doc(tmp_path / "source.docx")
    got = _while_swapped(doc, lambda: bridge._require_file(doc))
    assert Path(got) == doc


# ------------------------------------------------ a refused save keeps the undo


def _three_versions(tmp_path):
    doc = _doc(tmp_path / "undo.docx", "v1")
    srv.insert_paragraphs(str(doc), [{"text": "v2"}])
    srv.insert_paragraphs(str(doc), [{"text": "v3"}])
    prev = safesave.slot_dir(doc) / safesave.PREV_SLOT
    assert "v3" in _text(doc) and "v3" not in _text(prev) and "v2" in _text(prev)
    return doc, prev


def test_a_refused_save_keeps_the_undo_of_the_last_change(harness, tmp_path, monkeypatch):
    doc, prev = _three_versions(tmp_path)
    monkeypatch.setattr(safesave, "_RETRY_DELAYS", (0.0,))
    with open(doc, "rb"):  # shares read and write, not delete: the swap is refused
        payload, is_err, _ = harness.call("word_edit", {"op": "insert_paragraphs", "args": {
            "file_path": str(doc), "paragraphs": [{"text": "v4"}], "live": "off"}})
    assert is_err, payload
    assert "v4" not in _text(doc)
    assert "v3" not in _text(prev), "a refused save replaced the undo of the last change"


def test_a_refused_restore_keeps_the_backup_it_was_restoring(harness, tmp_path, monkeypatch):
    doc, prev = _three_versions(tmp_path)
    monkeypatch.setattr(safesave, "_RETRY_DELAYS", (0.0,))
    with open(doc, "rb"):
        payload, is_err, _ = harness.call("word_document", {"op": "manage_backups", "args": {
            "action": "restore", "file_path": str(doc), "source": "prev"}})
    assert is_err, payload
    assert "v3" not in _text(prev), "a refused restore deleted the version it was restoring"
