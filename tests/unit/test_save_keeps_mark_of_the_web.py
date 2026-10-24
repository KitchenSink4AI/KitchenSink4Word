"""An in-place file-mode save preserves the document's Mark of the Web (its
Zone.Identifier
alternate data stream), its creation time and its attributes.

Before, the atomic save wrote a new file and os.replace'd it over the
original, so an edited download reopened without Protected View. The save
now replaces through a path that keeps those (safesave.replace_preserving).
Windows only (the Zone.Identifier ADS and ReplaceFileW are Windows)."""

from __future__ import annotations

import os
import sys
import time

import pytest

from word_mcp import server as srv

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="ADS/MotW is Windows-only")

MOTW = b"[ZoneTransfer]\r\nZoneId=3\r\nHostUrl=https://example.com/report.docx\r\n"


def _zone(path) -> bytes | None:
    try:
        with open(f"{path}:Zone.Identifier", "rb") as fh:
            return fh.read()
    except OSError:
        return None


def _make_download(path) -> None:
    srv.create_document(str(path))
    srv.insert_paragraphs(str(path), [{"text": "Body text."}])
    with open(f"{path}:Zone.Identifier", "wb") as fh:  # mark it as downloaded
        fh.write(MOTW)


def test_an_in_place_edit_keeps_the_mark_of_the_web(tmp_path):
    f = tmp_path / "download.docx"
    _make_download(f)
    assert _zone(f) == MOTW  # precondition
    created_before = os.stat(f).st_ctime
    time.sleep(0.05)
    srv.insert_paragraphs(str(f), [{"text": "An edit."}])  # a file-mode save in place
    assert _zone(f) == MOTW, "the Mark of the Web was dropped by the save"
    # creation time preserved (ReplaceFileW, or the manual reapply)
    assert abs(os.stat(f).st_ctime - created_before) < 1.0


def test_a_plain_document_without_motw_stays_without_one(tmp_path):
    f = tmp_path / "local.docx"
    srv.create_document(str(f))
    srv.insert_paragraphs(str(f), [{"text": "Body text."}])
    assert _zone(f) is None
    srv.insert_paragraphs(str(f), [{"text": "An edit."}])
    assert _zone(f) is None  # none created where there was none


def test_replace_preserving_falls_back_cleanly_for_a_new_destination(tmp_path):
    """A new destination has nothing to preserve: a plain atomic replace."""
    from word_mcp.core import safesave

    src = tmp_path / "src.bin"
    src.write_bytes(b"new content")
    dst = tmp_path / "brand_new.bin"
    safesave.replace_preserving(src, dst)
    assert dst.read_bytes() == b"new content" and not src.exists()


def test_replace_file_w_succeeds_on_an_ordinary_pair(tmp_path):
    """ReplaceFileW is called with valid flags (an invalid flag made every
    call fail with error 87, so the save always fell back to a plain
    replace and lost the ACL)."""
    import ctypes

    from word_mcp.core import safesave

    dst, src = tmp_path / "dst.docx", tmp_path / "src.tmp"
    dst.write_bytes(b"old")
    src.write_bytes(b"new")
    ok = safesave._replace_file_w(str(src), str(dst))
    assert ok, f"ReplaceFileW failed, GetLastError {ctypes.get_last_error()}"
    assert dst.read_bytes() == b"new" and not src.exists()


def test_an_in_place_edit_keeps_acl_motw_creation_time_and_streams(tmp_path):
    """A downloaded document someone restricted to its owner keeps all of
    it after an edit: the owner-only ACL, the Mark of the Web, another named
    stream and its creation time. The backup taken before the edit still
    holds the old content."""
    import file_identity as fid

    f = tmp_path / "restricted.docx"
    srv.create_document(str(f))
    srv.insert_paragraphs(str(f), [{"text": "Before."}])
    before = fid.mark(f)
    assert before["acl"].startswith("D:P")  # explicit, inheritance off
    old_bytes = f.read_bytes()
    srv.insert_paragraphs(str(f), [{"text": "An edit."}])  # backs up, then saves in place
    assert fid.snapshot(f) == before
    assert f.read_bytes() != old_bytes
    prev = tmp_path / ".ks4w-backups"
    slots = [p for p in prev.rglob("prev.docx")]
    assert slots and slots[0].read_bytes() == old_bytes


def test_a_reader_waits_out_the_instant_a_save_swaps_the_file(tmp_path):
    """ReplaceFileW moves the old file aside for an instant before the new
    one takes its place. A read in that instant waits for the document
    instead of answering that there is no file."""
    import threading

    from word_mcp.core import safesave
    from word_mcp.core.package import DocxPackage

    f = tmp_path / "swapped.docx"
    srv.create_document(str(f))
    aside = tmp_path / f"{safesave._swap_prefix(f.name)}0123.tmp"
    os.replace(f, aside)  # the old file aside, as during a swap

    def finish():
        time.sleep(0.15)
        os.replace(aside, f)

    t = threading.Thread(target=finish)
    t.start()
    started = time.monotonic()
    DocxPackage(f)  # would raise DocumentNotFound without the wait
    t.join()
    assert time.monotonic() - started < 1.0


def test_a_missing_document_is_reported_at_once(tmp_path):
    from word_mcp.core.errors import DocumentNotFound
    from word_mcp.core.package import DocxPackage

    started = time.monotonic()
    with pytest.raises(DocumentNotFound):
        DocxPackage(tmp_path / "absent.docx")
    assert time.monotonic() - started < 0.2


def test_many_saves_keep_the_document_readable_throughout(tmp_path):
    """A hundred in-place saves while another thread keeps reading the
    document: no read is told the file is missing. (A reader that holds the
    file open without sharing delete makes a save wait, as before.)"""
    import threading

    from word_mcp.core.errors import DocumentNotFound
    from word_mcp.core.package import DocxPackage

    f = tmp_path / "busy.docx"
    srv.create_document(str(f))
    srv.insert_paragraphs(str(f), [{"text": "Start."}])
    stop, missing, reads = threading.Event(), [], [0]

    def reader():
        while not stop.is_set():
            try:
                DocxPackage(f)
                reads[0] += 1
            except DocumentNotFound as exc:
                missing.append(str(exc))
            except Exception:  # noqa: BLE001 - a locked moment is not this test's subject
                pass
            time.sleep(0.003)

    t = threading.Thread(target=reader)
    t.start()
    try:
        for i in range(100):
            srv.insert_paragraphs(str(f), [{"text": f"Edit {i}."}], backup=False)
    finally:
        stop.set()
        t.join()
    assert reads[0] > 0 and not missing, missing[:3]
