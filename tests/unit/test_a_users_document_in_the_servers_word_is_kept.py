"""A user's document that lands in the server's hidden Word is never closed
or lost by the server.

While the server's hidden Word is idle between two calls inside an operation, a document the
user opens from Explorer or an email (a shell open) opens INSIDE that Word, and Word makes the
instance visible (measured, every time, on a desktop of its own). The user then types in it. The
server used to close every document unsaved and quit at the end of the operation, end that Word
when the operation timed out, and end it again at its own exit: each lost the typing.

Expected: close only what the server opened; leave an instance that is visible or holds a
document the server did not open running, with Word's own questions back on; never end it.
The 'emulated' arrival opens the user's document in the server's Word through COM and makes it
visible (the measured end state of a shell open); the 'shell' variant uses os.startfile itself.
Each test runs its Word work in a child on a private desktop of its own."""
from __future__ import annotations

import json
import os
import sys

import pytest
from pathlib import Path

import hidden_word as hw
import private_desktop as privdesk

HERE = os.path.dirname(os.path.abspath(__file__))
TREE = str(Path(__file__).resolve().parents[2])  # the repository

privdesk.DESKTOP = f"ks4w-own-{os.getpid()}"

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(sys.platform != "win32", reason="Word on Windows"),
              pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")]


def _run(tmp_path, path, arrival, timeout=600):
    out = tmp_path / "result.json"
    log = tmp_path / "child.txt"
    code, timed_out = privdesk.run([sys.executable, "-X", "utf8", os.path.join(HERE, "users_document_child.py"), TREE,
                                    str(tmp_path / "w"), str(out), path, arrival], str(log), timeout)
    assert not timed_out, log.read_text("utf8", "replace")[-2000:]
    assert out.exists(), log.read_text("utf8", "replace")[-2000:]
    res = json.loads(out.read_text("utf8"))
    assert "error" not in res, res["error"]
    assert res.get("arrived_in_server_word"), f"precondition: the user's document did not reach the server's Word: {res}"
    assert res.get("typed_saved_flag") is False, res
    return res


@pytest.mark.timeout(900)
def test_the_operations_own_close_keeps_a_users_document_and_its_typing(tmp_path):
    res = _run(tmp_path, "perop", "emulated")
    assert res["user_doc_kept"] and res["typed_kept"], (
        "the operation's cleanup closed the user's document unsaved (or quit the Word it was in): " + json.dumps(res))


@pytest.mark.timeout(900)
def test_a_timeout_never_ends_a_word_the_user_is_working_in(tmp_path):
    res = _run(tmp_path, "timeout", "emulated")
    assert res["user_doc_kept"] and res["typed_kept"], (
        "the timeout ended the server's Word while it was visible and held the user's document: " + json.dumps(res))
    assert "user_doc.docx" in res["recovery_records"], (
        "the server touched the recovery records of a Word it left for the user: " + json.dumps(res))
    assert res["alerts_after"] == -1, (
        "the Word left for the user at the timeout still has Word's questions off: " + json.dumps(res))


@pytest.mark.timeout(900)
def test_the_exit_drain_never_ends_a_word_the_user_is_working_in(tmp_path):
    res = _run(tmp_path, "exitdrain", "emulated")
    assert res["user_doc_kept"] and res["typed_kept"], (
        "the exit drain ended the server's Word while it was visible and held the user's document: "
        + json.dumps(res))
    assert "user_doc.docx" in res["recovery_records"], (
        "the server touched the recovery records of a Word it left for the user: " + json.dumps(res))
    assert res["alerts_after"] == -1, (
        "the Word left for the user at the server's exit still has Word's questions off: "
        + json.dumps(res))


@pytest.mark.timeout(900)
def test_a_real_double_click_during_an_operation_is_not_lost(tmp_path):
    """The same as the first test with the real arrival: os.startfile on the server's desktop."""
    res = _run(tmp_path, "perop", "shell")
    assert res["user_doc_kept"] and res["typed_kept"], (
        "a document the user double-clicked during the operation was closed unsaved: " + json.dumps(res))
