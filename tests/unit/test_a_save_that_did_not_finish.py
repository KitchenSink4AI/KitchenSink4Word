"""A save that did not finish never costs the last saved version.

ReplaceFileW moves the document aside and then moves the new version in; between the two moves
the path is empty. A server stopped there, or a move back that Windows refuses after error 1177,
used to leave the document missing, and the next save's sweep deleted the old version aside even
when it was the only copy of the last saved version. Each swap is now written down first in a
saves-in-progress journal; the document's next write (or the next start of a server) puts it
back, only for its own unfinished save, and an old version that is no longer the document's is
kept under a visible name unless a backup slot holds its bytes. A read never moves a file: it
says where the document is and what puts it back. File tier, no Word.
"""
from __future__ import annotations

import json
import os
import shutil
import sys
import threading
import time
import uuid
import zipfile

import pytest

from word_mcp import server as srv
from word_mcp.core import safesave
from word_mcp.core.errors import DocumentNotFound, SaveInterrupted, SurfaceRefusal
from word_mcp.ops import backups


#: The interrupted save is the Windows swap's (core/safesave.replace_preserving moves the old
#: version aside and the new one in with ReplaceFileW); off Windows a save is one atomic replace
#: and has no instant in which it can be cut off.
windows_swap = pytest.mark.skipif(sys.platform != "win32",
                                  reason="the interrupted save is the Windows ReplaceFileW swap")


@pytest.fixture(autouse=True)
def journal(tmp_path, monkeypatch):
    j = tmp_path / "journal"
    monkeypatch.setenv("KS4W_SAVE_JOURNAL_DIR", str(j))
    monkeypatch.setattr(safesave, "RECOVERY_ALLOWED", True)
    return j


def _marks(p):
    with zipfile.ZipFile(p) as z:
        x = z.read("word/document.xml").decode("utf8")
    return [v for v in ("USER-V1", "USER-V2", "USER-V3", "NEW") if v in x]


def _doc(tmp_path, name="Report.docx"):
    folder = tmp_path / "docs"
    folder.mkdir(exist_ok=True)
    p = folder / name
    srv.create_document(str(p), title="R")
    for v in ("USER-V1", "USER-V2"):
        srv.insert_paragraphs(str(p), [{"text": v}], live="off")
    return p


def _cut_off(p, monkeypatch):
    """A save whose ReplaceFileW answers 1177 (the original went aside, the new version did
    not follow) and whose move back Windows refuses."""
    real_rwr = safesave.replace_with_retry

    def rfw(src, dst, backup=None):
        if backup:
            os.rename(dst, backup)
        return 1177

    def rwr(src, dst):
        if os.path.basename(src).startswith(".ks4w-replaced"):
            raise PermissionError(5, "Access is denied")
        return real_rwr(src, dst)

    with monkeypatch.context() as m:
        m.setattr(safesave, "_replace_file_w_error", rfw)
        m.setattr(safesave, "replace_with_retry", rwr)
        with pytest.raises(SaveInterrupted) as caught:
            srv.insert_paragraphs(str(p), [{"text": "USER-V3"}], live="off")
    return caught.value


def _leftovers(folder):
    return sorted(e.name for e in folder.iterdir()
                  if e.name.startswith(".ks4w-replaced") or e.name.endswith(".word-mcp-tmp"))


def _files(*folders):
    """Every file under the folders with its size and modification time."""
    out = {}
    for folder in folders:
        if folder.exists():
            for f in folder.rglob("*"):
                if f.is_file():
                    st = f.stat()
                    out[str(f)] = (st.st_size, st.st_mtime_ns)
    return out


@windows_swap
def test_a_read_names_where_the_document_is_and_the_next_change_puts_it_back(
        tmp_path, monkeypatch, journal):
    p = _doc(tmp_path)
    exc = _cut_off(p, monkeypatch)
    assert "The next change to Report.docx through this server puts it back" in str(exc)
    assert not p.exists() and os.listdir(journal), "the entry is kept while the document is aside"
    aside = [n for n in _leftovers(p.parent) if n.startswith(".ks4w-replaced-")]
    before = _files(p.parent, journal)
    for read in (lambda: srv.get_text(str(p), live="off"),
                 lambda: srv.get_document_info(str(p), live="off")):
        with pytest.raises(DocumentNotFound) as caught:
            read()
        said = str(caught.value)
        assert aside and aside[0] in said and "The next change to Report.docx" in said, said
        assert "reading it moves nothing" in caught.value.hint
    assert _files(p.parent, journal) == before and not p.exists(), "a read moved a file"
    srv.insert_paragraphs(str(p), [{"text": "NEW"}], live="off")  # the next write puts it back first
    assert _marks(p) == ["USER-V1", "USER-V2", "NEW"]
    assert _leftovers(p.parent) == [] and not [n for n in os.listdir(journal) if n.endswith(".json")]


@windows_swap
def test_a_read_only_server_says_where_the_document_is_and_moves_nothing(tmp_path, monkeypatch):
    p = _doc(tmp_path)
    _cut_off(p, monkeypatch)
    monkeypatch.setattr(safesave, "RECOVERY_ALLOWED", False)
    with pytest.raises(DocumentNotFound) as caught:
        srv.get_text(str(p), live="off")
    said = str(caught.value)
    assert ".ks4w-replaced-" in said and "This server only reads files" in said
    assert "rename that file back to Report.docx" in said
    assert not p.exists()
    assert safesave.put_back_before_write(p) is False and not p.exists()
    monkeypatch.setattr(safesave, "RECOVERY_ALLOWED", True)
    srv.insert_paragraphs(str(p), [{"text": "NEW"}], live="off")  # the next write puts it back first
    assert _marks(p) == ["USER-V1", "USER-V2", "NEW"]


def test_a_leftover_with_no_save_behind_it_is_named_as_a_maybe(tmp_path):
    """No journal entry and no new version beside it: nothing will put it back, and the
    answer does not say anything will."""
    p = _doc(tmp_path)
    aside = _aside_name(p)
    os.rename(p, aside)
    with pytest.raises(DocumentNotFound) as caught:
        srv.get_text(str(p), live="off")
    said = str(caught.value)
    assert aside.name in said and "may be this document" in said and "puts it back on its own" in said
    assert "The next change" not in said and aside.exists() and not p.exists()


@pytest.fixture
def harness():
    import family_harness as fh

    return fh.start()


@windows_swap
def test_a_writing_call_puts_back_a_document_it_names_before_it_runs(
        tmp_path, monkeypatch, journal, harness):
    p = _doc(tmp_path)
    _cut_off(p, monkeypatch)
    dest = tmp_path / "copy.docx"
    payload, err, _ = harness.call("word_document", {"op": "copy_document", "args": {
        "file_path": str(p), "dest_path": str(dest)}})
    assert not err, payload
    assert _marks(p) == ["USER-V1", "USER-V2"] and _marks(dest) == ["USER-V1", "USER-V2"]
    assert _leftovers(p.parent) == [] and not [n for n in os.listdir(journal) if n.endswith(".json")]


@windows_swap
def test_a_reading_call_through_the_server_moves_nothing(tmp_path, monkeypatch, journal, harness):
    p = _doc(tmp_path)
    _cut_off(p, monkeypatch)
    before = _files(p.parent, journal)
    for op in ("get_text", "get_document_view", "get_document_info", "validate"):
        payload, err, _ = harness.call("word_read", {"op": op, "args": {"file_path": str(p)}})
        assert err and payload["error"]["code"] == "NOT_FOUND", (op, payload)
        assert ".ks4w-replaced-" in payload["error"]["message"], (op, payload)
    assert _files(p.parent, journal) == before and not p.exists()


def test_only_an_op_that_writes_carries_the_put_back_step():
    from word_mcp import registry

    for name, spec in registry.public_ops().items():
        if spec.read_only:
            assert spec.before_write is None, f"{name} is read-only and must never move a file"
        else:
            assert spec.before_write is safesave.put_back_named_documents, name


@windows_swap
def test_a_restore_through_the_server_refuses_after_the_calls_own_put_back(
        tmp_path, monkeypatch, harness):
    """The writing call's step before the call put the document back, so the restore never
    replaces the last saved version that its caller has not seen."""
    p = _doc(tmp_path)
    prev = safesave.slot_dir(p) / safesave.PREV_SLOT
    prev_bytes = prev.read_bytes()
    _cut_off(p, monkeypatch)
    payload, err, _ = harness.call("word_document", {"op": "manage_backups", "args": {
        "file_path": str(p), "action": "restore", "source": "prev"}})
    assert err and payload["error"]["code"] == "CONFLICT", payload
    assert "earlier save did not finish" in payload["error"]["message"]
    assert _marks(p) == ["USER-V1", "USER-V2"] and prev.read_bytes() == prev_bytes


@windows_swap
def test_the_protection_check_reads_the_document_put_back(tmp_path, monkeypatch, harness):
    """A document whose own settings track changes still gets a tracked edit when the call that
    puts it back is the edit itself: the step runs before the protection check."""
    from word_mcp.core.package import DocxPackage, qn

    p = _doc(tmp_path)
    pkg = DocxPackage(p)
    settings = pkg.root("word/settings.xml")
    settings.insert(0, settings.makeelement(qn("w:trackRevisions")))
    pkg.mark_dirty("word/settings.xml")
    pkg.save(do_backup=False)
    _cut_off(p, monkeypatch)
    payload, err, _ = harness.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": str(p), "paragraphs": [{"text": "NEW"}], "live": "off"}})
    assert not err, payload
    assert payload.get("track_from_document_setting") is True, payload
    with zipfile.ZipFile(p) as z:
        assert b"<w:ins " in z.read("word/document.xml"), "the edit was not tracked"


@windows_swap
def test_a_route_through_word_names_where_the_document_is(tmp_path, monkeypatch):
    from word_mcp.com import bridge

    p = _doc(tmp_path)
    _cut_off(p, monkeypatch)
    before = _files(p.parent)
    with pytest.raises(DocumentNotFound) as caught:
        bridge._require_file(str(p))
    assert ".ks4w-replaced-" in str(caught.value) and "The next change" in str(caught.value)
    assert _files(p.parent) == before


def _refuse_swaps(m):
    real_rwr = safesave.replace_with_retry

    def rfw(src, dst, backup=None):
        if backup:
            os.rename(dst, backup)
        return 1177

    def rwr(src, dst):
        if os.path.basename(src).startswith(".ks4w-replaced"):
            raise PermissionError(5, "Access is denied")
        return real_rwr(src, dst)

    m.setattr(safesave, "_replace_file_w_error", rfw)
    m.setattr(safesave, "replace_with_retry", rwr)


@windows_swap
def test_a_restore_cut_off_keeps_its_copy_so_the_next_change_puts_the_document_back(
        tmp_path, monkeypatch, journal):
    p = _doc(tmp_path)
    with monkeypatch.context() as m:
        _refuse_swaps(m)
        with pytest.raises(SaveInterrupted):
            backups.restore_backup(str(p), "prev")
    assert not p.exists()
    assert list(safesave.slot_dir(p).glob(".restore-*.tmp")), "the restore removed its copy"
    srv.insert_paragraphs(str(p), [{"text": "NEW"}], live="off")
    assert _marks(p) == ["USER-V1", "USER-V2", "NEW"]
    assert not list(safesave.slot_dir(p).glob(".restore-*.tmp"))


@windows_swap
def test_a_word_route_cut_off_keeps_its_copy_so_the_next_change_puts_the_document_back(
        tmp_path, monkeypatch, journal):
    """The hidden-Word route's save (bridge._writing), with Word's own step played by a byte
    copy: a swap cut off with the move back refused keeps Word's copy beside the document."""
    from word_mcp.com import bridge

    p = _doc(tmp_path)
    with monkeypatch.context() as m:
        _refuse_swaps(m)
        with pytest.raises(SaveInterrupted):
            with bridge._writing(p, output=False) as staged:
                shutil.copy(p, staged)
    assert not p.exists()
    assert [e for e in os.listdir(p.parent) if e.startswith(safesave.staged_prefix(p.name))], (
        "the Word route removed the copy the put-back needs")
    srv.insert_paragraphs(str(p), [{"text": "NEW"}], live="off")
    assert _marks(p) == ["USER-V1", "USER-V2", "NEW"]
    assert not [e for e in os.listdir(p.parent) if e.startswith(safesave.staged_prefix(p.name))]


def test_an_old_working_copy_a_save_still_needs_is_never_swept(tmp_path, journal):
    from word_mcp.com import bridge

    p = _doc(tmp_path)
    tag = safesave.staged_prefix(p.name)
    needed = p.parent / f"{tag}0a1b2c3d.docx"
    stale = p.parent / f"{tag}4e5f6a7b.docx"
    for f in (needed, stale):
        shutil.copy(p, f)
        old = time.time() - 3 * 3600
        os.utime(f, (old, old))
    _entry(journal, p, _aside_name(p), needed)
    bridge._sweep_stale_staged(p.parent)
    assert needed.exists(), "the sweep removed the new version a journal entry names"
    assert not stale.exists()


@windows_swap
def test_a_restore_after_the_put_back_refuses_rather_than_go_back_further(tmp_path, monkeypatch):
    p = _doc(tmp_path)
    prev = safesave.slot_dir(p) / safesave.PREV_SLOT
    prev_bytes = prev.read_bytes()
    _cut_off(p, monkeypatch)
    with pytest.raises(SurfaceRefusal) as caught:
        backups.restore_backup(str(p), "prev")
    assert "earlier save did not finish" in str(caught.value)
    assert _marks(p) == ["USER-V1", "USER-V2"] and prev.read_bytes() == prev_bytes
    srv.insert_paragraphs(str(p), [{"text": "NEW"}], live="off")
    assert "USER-V2" in _marks(p)


def _entry(journal, doc, aside, new, *, pid=None, token=None):
    journal.mkdir(parents=True, exist_ok=True)
    record = {"doc": str(doc), "aside": str(aside), "new": str(new), "staged": [],
              "pid": os.getpid() if pid is None else pid,
              "token": safesave._OWNER_TOKEN if token is None else token,
              "pid_created": None, "host": safesave._local_host(), "time": time.time()}
    (journal / f"{uuid.uuid4().hex}.json").write_text(json.dumps(record), encoding="utf-8")


def _aside_name(p):
    return p.parent / f"{safesave._swap_prefix(p.name)}{uuid.uuid4().hex}.tmp"


def test_a_finished_save_never_brings_an_old_version_back_over_a_delete(tmp_path, journal):
    p = _doc(tmp_path)
    aside = _aside_name(p)
    shutil.copy(p, aside)  # the old version a finished swap could not remove
    srv.insert_paragraphs(str(p), [{"text": "NEW"}], live="off")
    _entry(journal, p, aside, p.parent / f"{p.name}.0a1b2c3d.word-mcp-tmp")  # moved in: finished
    os.remove(p)  # the user deletes the document
    with safesave.write_lock(p):
        pass
    assert not p.exists(), "an old version was brought back over the user's delete"
    # its bytes are in the prev slot, so the old version is removed, not kept twice
    assert not aside.exists() and not (p.parent / f"Report{safesave.KEPT_SUFFIX}.docx").exists()
    assert "USER-V2" in _marks(safesave.slot_dir(p) / safesave.PREV_SLOT)


def test_an_old_version_nothing_else_holds_is_kept_visibly_never_deleted(tmp_path):
    p = _doc(tmp_path)
    held = _aside_name(p)
    shutil.copy(safesave.slot_dir(p) / safesave.PREV_SLOT, held)  # prev holds these bytes
    lone = _aside_name(p)
    other = tmp_path / "other.docx"
    srv.create_document(str(other))
    srv.insert_paragraphs(str(other), [{"text": "ONLY-COPY"}], live="off")
    shutil.copy(other, lone)  # nothing else holds these bytes
    srv.insert_paragraphs(str(p), [{"text": "NEW"}], live="off")
    assert not held.exists() and not lone.exists()
    kept = p.parent / f"Report{safesave.KEPT_SUFFIX}.docx"
    assert kept.exists() and kept.read_bytes() == other.read_bytes()


@pytest.mark.parametrize("op", ["create", "copy"])
def test_a_document_mid_save_is_not_created_or_copied_over(tmp_path, op):
    p = _doc(tmp_path)
    src = tmp_path / "src.docx"
    srv.create_document(str(src))
    started = threading.Event()

    def in_flight():
        with safesave.write_lock(p):
            aside = _aside_name(p)
            os.rename(p, aside)
            started.set()
            time.sleep(0.4)
            os.replace(aside, p)

    t = threading.Thread(target=in_flight, daemon=True)
    t.start()
    assert started.wait(10)
    with pytest.raises(FileExistsError):
        if op == "create":
            srv.create_document(str(p))
        else:
            srv.copy_document(str(src), str(p))
    t.join(10)
    assert _marks(p) == ["USER-V1", "USER-V2"]


@pytest.mark.parametrize("op", ["create", "copy"])
def test_a_save_cut_off_mid_swap_is_put_back_not_replaced(tmp_path, op):
    p = _doc(tmp_path)
    aside = _aside_name(p)
    os.rename(p, aside)
    shutil.copy(aside, p.parent / (p.name + ".word-mcp-tmp"))  # the cut-off save's new version
    src = tmp_path / "src.docx"
    srv.create_document(str(src))
    with pytest.raises(FileExistsError):
        if op == "create":
            srv.create_document(str(p))
        else:
            srv.copy_document(str(src), str(p))
    assert _marks(p) == ["USER-V1", "USER-V2"]


def test_a_new_server_puts_back_what_a_stopped_server_left_aside(tmp_path, journal):
    p = _doc(tmp_path)
    aside = _aside_name(p)
    new = p.parent / f"{p.name}.0a1b2c3d.word-mcp-tmp"
    shutil.copy(p, new)
    os.rename(p, aside)
    _entry(journal, p, aside, new, pid=999_999_9, token="gone")  # a server that has stopped
    assert safesave.recover_interrupted_saves() == [str(p)]
    assert _marks(p) == ["USER-V1", "USER-V2"] and not new.exists() and not aside.exists()
