"""Hidden-Word checks for compare and document creation (a compare of
documents with tracked changes completes, a hung compare is cancelled within
its timeout, a created document opens clean). Every Word here is a PRIVATE
hidden instance the server starts with DispatchEx; nothing attaches to a
user's Word. Each test ends, by PID and creation time, only WINWORD.EXE
processes that appeared while it ran and are /Automation instances, and
asserts none is left."""

from __future__ import annotations

import os
import shutil
import subprocess
import time
from pathlib import Path

import pytest

import family_harness as fh
import hidden_word as hw
from word_mcp import server as srv

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")]

@pytest.fixture
def no_word_left(monkeypatch):
    """Every hidden Word the server starts must be gone after the test
    (hidden_word.server_words_checked: a bounded wait, never a foreign Word)."""
    yield from hw.server_words_checked(monkeypatch)


def _tracked_pair(tmp_path: Path) -> tuple[str, str]:
    a, b = tmp_path / "a.docx", tmp_path / "b.docx"
    for p, word in ((a, "March"), (b, "April")):
        srv.create_document(str(p))
        srv.insert_paragraphs(str(p), [{"text": "The hearing is on 12 March 2026."},
                                       {"text": "The memo closes the quarterly review."}])
        srv.search_and_replace(str(p), [{"find": "March", "replace": word}], track=True)
    return str(a), str(b)


def _writable(path: str) -> bool:
    try:
        with open(path, "r+b"):
            return True
    except OSError:
        return False


def _compare(h, files, out, timeout=None):
    args = {"action": "compare", "files": files, "output_path": out}
    if timeout is not None:
        args["timeout"] = timeout
    t0 = time.monotonic()
    payload, err, _ = h.call("word_app", {"op": "com_multi_document", "args": args})
    return payload, err, time.monotonic() - t0


def _status(h):
    payload, err, _ = h.call("word_read", {"op": "com_word_status", "args": {}})
    assert not err, payload
    return payload


@pytest.mark.timeout(400)
def test_b2_compare_of_documents_with_tracked_changes_completes(tmp_path, no_word_left):
    """The reported case, no timeout argument: two documents that each
    hold a tracked change, compared. It completes within the default
    timeout, the inputs stay writable, no Word is left and last_op holds the
    outcome."""
    a, b = _tracked_pair(tmp_path)
    h = fh.start()
    out = str(tmp_path / "redline.docx")
    with hw.guard(tmp_path):
        payload, err, took = _compare(h, [a, b], out)
        assert not err, payload
        assert took < 100, took
        assert payload.get("compared_as_if_accepted") is True, payload
        assert Path(out).exists()
        status = _status(h)
    ser = status.get("com_serialization") or {}
    assert ser.get("held") is False, status
    last = ser.get("last_op") or {}
    assert last.get("ok") is True and last.get("output") == out, last
    assert _writable(a) and _writable(b)


@pytest.mark.timeout(400)
def test_b2_a_long_pair_with_many_revisions_compares(tmp_path, no_word_left):
    """A long document holding 126 tracked revisions (the generated
    tracked_changes.docx) against an edited copy, with timeout=30: the
    compare completes in time and the inputs stay writable."""
    from make_corpus import corpus_dir

    a = tmp_path / "long_tracked.docx"
    b = tmp_path / "long_tracked_edited.docx"
    shutil.copyfile(corpus_dir() / "tracked_changes.docx", a)
    shutil.copyfile(a, b)
    srv.insert_paragraphs(str(b), [{"text": "An added closing paragraph."}])
    h = fh.start()
    with hw.guard(tmp_path):
        payload, err, took = _compare(h, [str(a), str(b)], str(tmp_path / "out.docx"),
                                      timeout=30)
    assert not err, payload
    assert took < 45, took
    assert _writable(str(a)) and _writable(str(b))


@pytest.mark.timeout(400)
def test_b2_a_hung_compare_is_cancelled_within_its_timeout(tmp_path, monkeypatch, no_word_left):
    """A compare that never returns (a hang once seen in practice). timeout=30:
    the call answers APP_BLOCKED within the timeout, the hidden Word is
    ended, the COM lock and the input files are free, and last_op records
    the cancellation.

    The hang is simulated WITHOUT a dialog: the worker keeps polling Word
    over COM instead of comparing, so it is stuck inside Word's apartment
    exactly as a prompt would leave it, and unwinds the moment its Word is
    ended. (The red run used Word's own compare prompt by switching the
    prevention off; that prompt is a modal window, and a hidden instance's
    modal can still surface on the desktop, so it is never raised here.)"""
    from word_mcp.com import bridge

    def stuck(doc):
        while True:  # a COM call every half second; raises once Word is gone
            doc.Revisions.Count
            time.sleep(0.5)
    monkeypatch.setattr(bridge, "_accept_in_memory", stuck)
    a, b = _tracked_pair(tmp_path)
    h = fh.start()
    try:
        with hw.guard(tmp_path):
            payload, err, took = _compare(h, [a, b], str(tmp_path / "hung.docx"), timeout=30)
            assert err and payload["error"]["code"] == "APP_BLOCKED", payload
            assert took < 45, took
            assert payload["error"].get("details", {}).get("cancelled") is True, payload
            status = _status(h)
        ser = status.get("com_serialization") or {}
        assert ser.get("held") is False, status
        assert (ser.get("last_op") or {}).get("cancelled") is True, ser
        assert _writable(a) and _writable(b)
        assert not (tmp_path / "hung.docx").exists()
        # The Word the cancellation ended kept a recovery record for each file
        # it had open; the server removes those, so no Word offers them later.
        assert hw.recovery_records_naming(a, b) == [], hw.recovery_records_naming(a, b)
    finally:
        hw.drop_recovery_records(a, b)


@pytest.mark.timeout(300)
def test_b4_a_created_document_opens_clean_in_word(tmp_path, no_word_left):
    f = str(tmp_path / "new.docx")
    h = fh.start()
    with hw.guard(tmp_path):
        out, err, _ = h.call("word_document", {"op": "create_document",
                                               "args": {"file_path": f}})
        assert not err, out
        out, err, _ = h.call("word_app", {"op": "com_validate_opens_clean",
                                          "args": {"file_path": f}})
    assert not err and out["opens_clean"] is True, out
