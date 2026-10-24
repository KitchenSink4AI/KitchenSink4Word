"""Edge cases around the backup folder and live edits:

An edit aimed at a file INSIDE .ks4w-backups was accepted and rewrote
     the restore point itself. Refused now, pointing to manage_backups
     restore and copy_document.
a FILE named .ks4w-backups beside the document made every edit answer
     Word's raw "[WinError 183] Cannot create a file when that file already
     exists". The answer now names the blocked backup folder.
a live edit while the user's Word showed a modal dialog answered
     DOCUMENT_LOCKED "locked by another program (Word is not running)". It
     answers APP_BUSY now, naming the dialog (verified against a real Word
     on a private desktop; here the route's mapping is tested directly)."""

from __future__ import annotations

import hashlib
import shutil
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp import server as srv
from word_mcp.core.errors import DocumentLocked, WordBusy, WordNotRunning


def _sha(p) -> str:
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def _doc(path: Path) -> str:
    srv.create_document(str(path))
    srv.insert_paragraphs(str(path), [{"text": "Alpha."}])
    srv.insert_paragraphs(str(path), [{"text": "Beta."}])  # rotates a backup
    return str(path)


# ---------------------------------------------- an edit of a backup is refused

def test_an_edit_of_a_backup_is_refused_and_the_restore_still_works(tmp_path):
    f = _doc(tmp_path / "a.docx")
    slot = tmp_path / ".ks4w-backups" / "a.docx"
    anchor = next(p for p in slot.iterdir() if p.suffix == ".docx")
    kept = _sha(anchor)
    h = fh.start()
    payload, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": str(anchor), "paragraphs": [{"text": "edited the backup"}]}})
    assert err and payload["error"]["code"] == "BAD_PARAMS", payload
    assert "manage_backups" in payload["error"]["message"]
    assert _sha(anchor) == kept
    assert not (slot / ".ks4w-backups").exists()  # no nested backup folder
    payload, err, _ = h.call("word_document", {"op": "manage_backups", "args": {
        "action": "restore", "file_path": f, "source": anchor.stem}})
    assert not err, payload


def test_reading_a_backup_still_works(tmp_path):
    _doc(tmp_path / "r.docx")
    anchor = next(p for p in (tmp_path / ".ks4w-backups" / "r.docx").iterdir()
                  if p.suffix == ".docx")
    payload, err, _ = fh.start().call("word_read", {"op": "get_text", "args": {
        "file_path": str(anchor)}})
    assert not err, payload


# ------------------------------------------- a file blocking the backup folder

def test_a_file_blocking_the_backup_folder_is_named_and_backup_false_still_edits(tmp_path):
    f = _doc(tmp_path / "b.docx")
    shutil.rmtree(tmp_path / ".ks4w-backups")
    (tmp_path / ".ks4w-backups").write_text("not a folder")
    before = _sha(f)
    h = fh.start()
    payload, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": f, "paragraphs": [{"text": "x"}]}})
    assert err and payload["error"]["code"] == "CONFLICT", payload
    msg = payload["error"]["message"]
    assert "WinError" not in msg and ".ks4w-backups" in msg and "is a file" in msg, msg
    assert _sha(f) == before
    payload, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": f, "paragraphs": [{"text": "x"}], "backup": False}})
    assert not err, payload


# --------------------------------------------------- a locked or busy document

class _Rejected(Exception):
    """A com_error-shaped refusal: Word answered RPC_E_CALL_REJECTED."""
    hresult = -2147418111


def _route(why):
    def file_call():
        raise DocumentLocked("w8.docx is open", path="C:/docs/w8.docx")

    def live_call():
        raise why

    return srv._route_live("auto", file_call, live_call)


def _not_running(cause=None, running=False):
    err = WordNotRunning("Word is running but not attachable" if running else "Word is not running")
    if running:
        err.running = True
    err.__cause__ = cause
    return err


@pytest.mark.parametrize("cause", [AttributeError("<unknown>.Documents"), _Rejected("rejected")],
                         ids=["late-bound refusal", "call rejected"])
def test_word_refusing_the_attach_is_busy_not_another_program(cause):
    with pytest.raises(WordBusy, match="did not answer"):
        _route(_not_running(cause, running=True))


def test_word_running_with_a_dialog_open_is_busy(monkeypatch):
    from word_mcp.com import live

    monkeypatch.setattr(live, "pending_dialog_titles", lambda: ["Save As"])
    with pytest.raises(WordBusy):
        _route(_not_running(running=True))


def test_a_lock_with_word_not_running_still_names_another_program(monkeypatch):
    from word_mcp.com import live

    monkeypatch.setattr(live, "pending_dialog_titles", lambda: [])
    with pytest.raises(DocumentLocked, match=r"another program \(Word is not running\)"):
        _route(_not_running())
    with pytest.raises(DocumentLocked, match="running but could not be reached"):
        _route(_not_running(running=True))
