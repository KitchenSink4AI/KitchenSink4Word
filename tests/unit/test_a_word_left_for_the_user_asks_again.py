"""A Word the server leaves running for the user gets Word's usual questions back.

The server runs its hidden Word with Word's questions off (DisplayAlerts none). When a user's
document lands in that Word, the server leaves the Word running for them. At the end of an
operation the operation's own thread turns the questions back on. After a timeout (the
operation's thread is stuck in a call) or at the server's exit (the thread is about to be killed
with the process), nobody did, so Word could close the user's document without asking to save.
Now the questions come back through that Word's own object model, asked through its document
window from a thread of the server's own, bounded in time, and the answer or the server's log
says whether that worked. The fakes stand in for the Word; the last test reaches a real hidden
Word on the test's private desktop through its window.
"""
from __future__ import annotations

import sys
import threading

import pytest

from word_mcp.com import bridge


def _left_for_the_user(pid):
    def end(journal, handed=None):
        return {"ended": [], "left": [{"pid": pid, "user": True,
                                       "why": "it shows a document the user can see (user_doc.docx)"}]}
    return end


@pytest.mark.parametrize("reached", [True, False], ids=["reached", "not_reached"])
def test_a_timeout_gives_the_users_word_its_questions_back(monkeypatch, reached):
    from word_mcp.core import deadline as _deadline

    asked = []
    monkeypatch.setattr(bridge, "_end_owned_word_at_exit", _left_for_the_user(4321))
    monkeypatch.setattr(bridge, "_alerts_back_from_outside", lambda pid: asked.append(pid) or reached)
    tid = 515151
    bridge._OWNED_JOURNAL[tid] = {4321: 1}
    done = threading.Event()
    done.set()
    try:
        assert bridge._cancel_hung_call("com_validate_opens_clean", tid,
                                        _deadline.Deadline(None), done) == []
        kept = bridge._KEPT_FOR_USER.get(tid)
        left = bridge._LEFT_AT_TIMEOUT.get(tid)
    finally:
        for d in (bridge._OWNED_JOURNAL, bridge._INVISIBLE_PIDS, bridge._KEPT_FOR_USER,
                  bridge._LEFT_AT_TIMEOUT):
            d.pop(tid, None)
    assert asked == [4321], "the timeout never tried to give the user's Word its questions back"
    assert kept == {"why": "it shows a document the user can see (user_doc.docx)", "pid": 4321,
                    "alerts_back": reached}
    assert left == 4321


@pytest.mark.parametrize("reached", [True, False], ids=["reached", "not_reached"])
def test_the_timeouts_answer_says_whether_word_asks_again(monkeypatch, reached):
    def cancel(name, tid, call_deadline, done):
        bridge._KEPT_FOR_USER[tid] = {"why": "it shows a document the user can see (x.docx)",
                                      "pid": 7, "alerts_back": reached}
        return []

    monkeypatch.setattr(bridge, "_cancel_hung_call", cancel)
    release = threading.Event()
    with pytest.raises(Exception) as caught:
        try:
            bridge._run_bounded("stuck-for-test", 1.0, lambda: release.wait(20))
        finally:
            release.set()
    said = str(caught.value)
    assert "x.docx" in said and "left running" in said, said
    if reached:
        assert "Word asks its usual questions again" in said, said
    else:
        assert "could not reach that Word" in said and "before closing it" in said, said


@pytest.mark.parametrize("reached", [True, False], ids=["reached", "not_reached"])
def test_the_exit_drain_gives_the_users_word_its_questions_back(monkeypatch, reached):
    notes = []
    asked = []
    monkeypatch.setattr(bridge, "_note", notes.append)
    monkeypatch.setattr(bridge, "_end_owned_word_at_exit", _left_for_the_user(999995))
    monkeypatch.setattr(bridge, "_alerts_back_from_outside", lambda pid: asked.append(pid) or reached)
    release = threading.Event()
    worker = threading.Thread(target=release.wait, daemon=True)
    worker.start()
    bridge._OWNED_JOURNAL[worker.ident] = {999995: 1}
    with bridge._COM_WORKERS_LOCK:
        bridge._COM_WORKERS.add(worker)
    try:
        report = bridge._drain_on_exit(0.2)
    finally:
        release.set()
        worker.join(5)
        with bridge._COM_WORKERS_LOCK:
            bridge._COM_WORKERS.discard(worker)
        bridge._OWNED_JOURNAL.pop(worker.ident, None)
    assert asked == [999995]
    assert [x["alerts_back"] for x in report["left"]] == [reached]
    said = " ".join(notes)
    if reached:
        assert "Word asks its usual questions again" in said, said
    else:
        assert "could not reach Word (999995)" in said, said
    assert "safe to end via Task Manager" not in said, said


def test_a_word_left_at_a_timeout_is_never_called_safe_to_end_at_exit(monkeypatch):
    """A worker whose Word was left for the user at its timeout can still be stuck when the
    server exits. That Word is the user's: its questions are asked for again, and the exit
    never calls it safe to end."""
    notes = []
    asked = []
    monkeypatch.setattr(bridge, "_note", notes.append)
    monkeypatch.setattr(bridge, "_alerts_back_from_outside", lambda pid: asked.append(pid) or True)
    release = threading.Event()
    worker = threading.Thread(target=release.wait, daemon=True)
    worker.start()
    bridge._LEFT_AT_TIMEOUT[worker.ident] = 999994
    with bridge._COM_WORKERS_LOCK:
        bridge._COM_WORKERS.add(worker)
    try:
        report = bridge._drain_on_exit(0.2)
    finally:
        release.set()
        worker.join(5)
        with bridge._COM_WORKERS_LOCK:
            bridge._COM_WORKERS.discard(worker)
        bridge._LEFT_AT_TIMEOUT.pop(worker.ident, None)
    assert asked == [999994]
    said = " ".join(notes)
    assert "safe to end via Task Manager" not in said, said
    assert "999994" in said and "the user may be working in it" in said, said
    assert [x["pid"] for x in report["left"]] == [999994]


@pytest.mark.hidden_word
@pytest.mark.timeout(240)
@pytest.mark.skipif(sys.platform != "win32", reason="Word on Windows")
@pytest.mark.parametrize("visible", [False, True], ids=["hidden", "visible"])
def test_the_questions_come_back_through_the_words_own_window(tmp_path, visible):
    """The route itself, on a real Word of the test's own (on its private desktop): the server
    reaches that Word through its document window and turns its questions back on."""
    import hidden_word as hw

    if not hw.word_available():
        pytest.skip("needs Word installed")
    doc = tmp_path / "w.docx"
    hw.make_doc(doc, ["One paragraph."])
    word = hw.HiddenWord()
    try:
        word.open(str(doc))
        word.app.Visible = visible
        word.app.DisplayAlerts = 0
        pid = next(iter(word.pids))
        assert bridge._document_panes(pid), "the Word shows no document window to ask through"
        assert bridge._alerts_back_from_outside(pid) is True
        assert int(word.app.DisplayAlerts) == -1
    finally:
        word.close()
        hw.drop_recovery_records(doc)
