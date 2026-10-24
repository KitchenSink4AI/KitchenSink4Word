"""A refused restore or save never costs a backup, and says so plainly
(file mode; starts no Word).

The restore moved the document's current content into prev BEFORE its swap.
When the swap was then refused (another program holding the file, or the
replace failing), prev already held what the document still was: the backup
being restored was gone, and a later "restore prev" answered ok and changed
nothing. The restore now stages that move and makes it only once the
restored content is in place, as a save does. A swap refused by Windows
answers DOCUMENT_LOCKED and says nothing changed (it answered INTERNAL_ERROR,
"something inside the server failed"); a restore that would change nothing
says so instead of answering ok; and backup slots that cannot be updated
after a good restore are a warning, not a failure.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp import server as srv
from word_mcp.core import safesave

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="Windows sharing modes")


@pytest.fixture(scope="module")
def harness():
    return fh.start()


def _text(path) -> str:
    import re
    import zipfile

    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf8")
    return " ".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml))


def _three_versions(tmp_path) -> Path:
    doc = tmp_path / "undo.docx"
    srv.create_document(str(doc))
    srv.insert_paragraphs(str(doc), [{"text": "v1"}], backup=False)
    srv.insert_paragraphs(str(doc), [{"text": "v2"}])
    srv.insert_paragraphs(str(doc), [{"text": "v3"}])
    assert "v3" in _text(doc) and "v3" not in _text(_slot(doc, safesave.PREV_SLOT))
    return doc


def _slot(doc: Path, name: str) -> Path:
    return safesave.slot_dir(doc) / name


def _state(doc: Path) -> dict:
    """The bytes of the document and of each backup slot."""
    out = {"doc": doc.read_bytes()}
    for name in (safesave.PREV_SLOT, safesave.ANCHOR_SLOT):
        p = _slot(doc, name)
        out[name] = p.read_bytes() if p.exists() else None
    return out


def _leftovers(doc: Path) -> list[str]:
    """Temporary files a refused call must not leave behind."""
    left = [n for n in os.listdir(safesave.slot_dir(doc))
            if n.startswith((".slot-", ".restore-"))]
    left += [n for n in os.listdir(doc.parent) if n.startswith(".ks4w-replaced-")]
    return left


def _restore(harness, doc: Path, source: str = "prev"):
    payload, is_err, _ = harness.call("word_document", {"op": "manage_backups", "args": {
        "action": "restore", "file_path": str(doc), "source": source}})
    return payload, is_err


def _plain_refusal(payload, is_err):
    assert is_err, payload
    error = payload["error"]
    assert error["code"] == "DOCUMENT_LOCKED", payload
    assert "nothing was changed" in error["message"].lower(), payload
    assert "inside the server" not in error["message"], payload


def _fail_the_swap_onto(doc: Path, monkeypatch) -> None:
    """Make every replace ONTO the document fail as Windows refuses it,
    after whatever the route did before its swap; replaces onto the backup
    slots still work."""
    real = safesave.replace_with_retry

    def refused(src, dst):
        if Path(os.path.abspath(os.fspath(dst))) == doc:
            raise PermissionError(13, "Access is denied", str(dst))
        return real(src, dst)

    monkeypatch.setattr(safesave, "replace_with_retry", refused)
    if hasattr(safesave, "_replace_file_w_error"):
        monkeypatch.setattr(safesave, "_replace_file_w_error", lambda src, dst, backup: 5)


def test_a_restore_whose_swap_fails_keeps_every_backup_and_says_nothing_changed(
        harness, tmp_path, monkeypatch):
    doc = _three_versions(tmp_path)
    before = _state(doc)
    _fail_the_swap_onto(doc, monkeypatch)
    payload, is_err = _restore(harness, doc)
    monkeypatch.undo()
    assert is_err, payload
    assert _state(doc) == before, "a refused restore changed the document or a backup slot"
    assert _leftovers(doc) == []
    _plain_refusal(payload, is_err)
    payload, is_err = _restore(harness, doc)
    assert not is_err, payload
    assert "v3" not in _text(doc) and "v2" in _text(doc), "restore prev did not change the document"


def test_a_restore_refused_by_another_programs_handle_keeps_every_backup(
        harness, tmp_path, monkeypatch):
    doc = _three_versions(tmp_path)
    before = _state(doc)
    monkeypatch.setattr(safesave, "_RETRY_DELAYS", (0.0,))
    with open(doc, "rb"):  # shares read and write, not delete: the swap is refused
        payload, is_err = _restore(harness, doc)
    monkeypatch.undo()
    assert is_err, payload
    assert _state(doc) == before, "a refused call changed the document or a backup slot"
    assert _leftovers(doc) == []
    _plain_refusal(payload, is_err)
    payload, is_err = _restore(harness, doc)
    assert not is_err, payload
    assert "v3" not in _text(doc) and "v2" in _text(doc)


def test_a_refused_save_keeps_the_undo_and_says_nothing_changed(harness, tmp_path, monkeypatch):
    doc = _three_versions(tmp_path)
    before = _state(doc)
    monkeypatch.setattr(safesave, "_RETRY_DELAYS", (0.0,))
    with open(doc, "rb"):
        payload, is_err, _ = harness.call("word_edit", {"op": "insert_paragraphs", "args": {
            "file_path": str(doc), "paragraphs": [{"text": "v4"}], "live": "off"}})
    monkeypatch.undo()
    assert is_err, payload
    assert _state(doc) == before, "a refused call changed the document or a backup slot"
    assert _leftovers(doc) == []
    _plain_refusal(payload, is_err)
    payload, is_err = _restore(harness, doc)
    assert not is_err, payload
    assert "v3" not in _text(doc) and "v2" in _text(doc), "undo no longer reaches the last change"


def test_a_restore_that_would_change_nothing_says_so_and_keeps_the_undo(harness, tmp_path):
    doc = _three_versions(tmp_path)
    payload, is_err = _restore(harness, doc)  # document v2, prev v3
    assert not is_err, payload
    payload, is_err = _restore(harness, doc)  # document v3, prev v2
    assert not is_err, payload
    # prev now holds v2 and the document v3. Make the document match prev
    # by hand, as a user restoring an old copy themselves would.
    doc.write_bytes(_slot(doc, safesave.PREV_SLOT).read_bytes())
    before = _state(doc)
    payload, is_err = _restore(harness, doc)
    assert is_err, "a restore that changed nothing answered ok"
    assert payload["error"]["code"] == "CONFLICT", payload
    assert "would change nothing" in payload["error"]["message"], payload
    assert _state(doc) == before
    assert _leftovers(doc) == []


def test_backup_slots_that_cannot_move_after_a_good_restore_are_a_warning(
        harness, tmp_path, monkeypatch):
    doc = _three_versions(tmp_path)

    def held(self):
        raise PermissionError(13, "the slot is held", str(safesave.PREV_SLOT))

    monkeypatch.setattr(safesave.RotationTicket, "commit", held)
    payload, is_err = _restore(harness, doc)
    monkeypatch.undo()
    assert not is_err, "the restore went through but answered as a failure"
    result = payload.get("result", payload)
    assert "v2" in _text(doc) and "v3" not in _text(doc)
    assert "could not be updated" in result.get("backup_warning", ""), payload
    assert _leftovers(doc) == []
