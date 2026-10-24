"""A server exit after a timed-out COM call leaves no Word, and a timed-out
purge deletes nothing."""

from __future__ import annotations

import json
import queue
import subprocess
import threading
import time
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp import server as srv
from word_mcp.settings import Settings
from word_mcp.surface import dispatch


def _created(pid: int) -> float | None:
    """Process creation time (epoch seconds), or None if it is gone."""
    try:
        import pywintypes
        import win32api
        import win32con
        import win32process
        h = win32api.OpenProcess(win32con.PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
        try:
            return win32process.GetProcessTimes(h)["CreationTime"].timestamp()
        finally:
            win32api.CloseHandle(h)
    except Exception:  # noqa: BLE001 (gone or not ours to open)
        return None


def _word_pids() -> set[int]:
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True, stdin=subprocess.DEVNULL,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout
    return {int(ln.split('","')[1]) for ln in out.splitlines() if '","' in ln}


# --------------------------------------------------------------------------
# Regression from an earlier fix: a call that timed out while its
# COM worker was still inside the private Word keeps running on a DAEMON
# thread. When the client then goes away (stdin closes, the normal end of a
# Claude Code session), the server exits at once and the daemon thread dies
# mid-COM: the hidden WINWORD.EXE it started is orphaned and keeps the
# caller's document locked. On 8b8aae6 (asyncio.to_thread, non-daemon
# executor threads) the exit waited for the worker, which closed the document
# and quit Word. Runs on a private hidden Word; ends only the PIDs it created.

@pytest.mark.hidden_word
@pytest.mark.timeout(600)
def test_r1_server_exit_after_a_timed_out_com_call_leaves_no_word(tmp_path):
    import hidden_word as hw
    if not hw.word_available():
        pytest.skip("Word not installed")
    doc = tmp_path / "o.docx"
    srv.create_document(str(doc))
    srv.insert_paragraphs(str(doc), [{"text": "x"}] * 20)
    prelude = tmp_path / "slow_open.py"
    prelude.write_text(
        "import time\nfrom word_mcp.com import bridge as _b\n_o = _b._open\n"
        "def _slow(*a, **k):\n    d = _o(*a, **k); time.sleep(10); return d\n"
        "_b._open = _slow\n", encoding="utf-8")
    launch = fh.LAUNCH.replace("from ks4word_community_launch import main",
                               f"exec(open({str(prelude)!r}, encoding='utf-8').read()); "
                               "from ks4word_community_launch import main")
    cmd = fh.launch_cmd()
    cmd[-1] = launch.format(paths=[*fh.PKG_SRC, str(Path(fh.__file__).resolve().parent)])
    before = _word_pids()
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                            stderr=subprocess.DEVNULL, creationflags=flags,
                            env=fh._env({"KS4W_TEST_ROT_ROOT": str(tmp_path),
                                         "KS4W_CALL_TIMEOUT_S": "1",
                                         "KS4W_MAX_CALL_TIMEOUT_S": "1"}))
    lines: queue.Queue = queue.Queue()
    threading.Thread(target=lambda: [lines.put(ln) for ln in iter(proc.stdout.readline, b"")],
                     daemon=True).start()

    def send(msg):
        proc.stdin.write((json.dumps(msg) + "\n").encode())
        proc.stdin.flush()

    orphans: set[int] = set()
    sent_at = answered_at = 0.0
    try:
        send({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
            "protocolVersion": "2025-06-18", "capabilities": {},
            "clientInfo": {"name": "verify", "version": "0"}}})
        lines.get(timeout=120)
        send({"jsonrpc": "2.0", "method": "notifications/initialized"})
        sent_at = time.time() - 1
        send({"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {
            "name": "word_app", "arguments": {"op": "com_validate_opens_clean",
                                              "args": {"file_path": str(doc)}}}})
        answer = json.loads(lines.get(timeout=120))
        answered_at = time.time() + 1
        assert "TIMEOUT" in json.dumps(answer), answer
        proc.stdin.close()  # the client goes away
        proc.wait(60)
        end = time.monotonic() + 30  # poll, no fixed margin
        while time.monotonic() < end:
            # only a Word started while OUR call ran (another test may run Word)
            orphans = {p for p in _word_pids() - before
                       if (c := _created(p)) is not None and sent_at <= c <= answered_at}
            if not orphans:
                break
            time.sleep(1)
        assert not orphans, f"hidden Word left running after the server exited: {orphans}"
    finally:
        if proc.poll() is None:
            proc.kill()
        for pid in orphans:  # only the Word processes this call started
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True,
                           stdin=subprocess.DEVNULL, creationflags=flags)


# --------------------------------------------------------------------------
# The write-site census covers writes, not deletions:
# manage_backups action='purge' (dry_run=false) deletes the backup slots
# after the call has answered TIMEOUT "nothing was saved". The purge should
# commit the deadline before its first deletion.

@pytest.mark.timeout(120)
def test_r2_a_timed_out_purge_deletes_nothing(tmp_path, monkeypatch):
    from word_mcp.core import safesave
    from word_mcp.ops import backups
    monkeypatch.setattr(dispatch, "BACKSTOP_GRACE_S", 0.2)
    doc = tmp_path / "p.docx"
    srv.create_document(str(doc))
    srv.insert_paragraphs(str(doc), [{"text": "a"}])
    srv.insert_paragraphs(str(doc), [{"text": "b"}])
    slots = sorted(safesave.slot_dir(str(doc)).glob("*.docx"))
    assert slots
    real = backups._collect_purge_targets

    def slow(*a, **k):  # a large folder to scan
        time.sleep(4)
        return real(*a, **k)
    monkeypatch.setattr(backups, "_collect_purge_targets", slow)
    payload, err, _ = fh.start(Settings(call_timeout_s=1.0, max_call_timeout_s=1.0)).call(
        "word_document", {"op": "manage_backups", "args": {
            "action": "purge", "scope": "slots", "file_path": str(doc), "dry_run": False}})
    assert err and payload["error"]["code"] == "TIMEOUT", payload
    end = time.monotonic() + 30
    while time.monotonic() < end and any(
            t.name.startswith("asyncio") and t.is_alive() for t in threading.enumerate()):
        time.sleep(0.2)
    assert all(s.exists() for s in slots), "TIMEOUT answered, but the purge deleted the backups"
