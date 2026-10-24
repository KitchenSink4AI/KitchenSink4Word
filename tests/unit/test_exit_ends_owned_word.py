"""At server exit, after the bounded wait for COM workers, a hidden Word
that THIS server started for a worker that is still stuck is ended, and
only when its journal entry (pid plus creation time) still matches the live
process. Nothing else anywhere in the package can end a process.

1. A call held past the 60 s exit wait (Word busy 90 s):
   the Word the call started is ended, none is left, the document unlocks.
2. A journal entry whose creation time does not match the live process is
   never touched (a harmless child process stands in for a reused pid).
3. The source rule: process-ending calls exist only inside
   bridge._end_owned_word_at_exit, which only _drain_on_exit calls, which
   only server._drain_com_workers calls, which only runs in server.main's
   finally after the transport closed. No op reaches any of them.
"""

from __future__ import annotations

import ast
import json
import pathlib
import queue
import subprocess
import sys
import threading
import time
from pathlib import Path

import pytest

import family_harness as fh
import word_mcp
from word_mcp import server as srv
from word_mcp.com import bridge

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
PKG = pathlib.Path(word_mcp.__file__).parent
KILL_WORDS = ("taskkill", "TerminateProcess", ".Terminate(", "signal.SIGKILL", "SIGTERM")
#: os.kill(pid, 0) is the POSIX liveness probe in xproc and safesave (it
#: sends nothing); any other os.kill is a process-ending call.
OS_KILL = __import__("re").compile(r"os\.kill\([^,]+,\s*+(?!0\s*\))")


def _created(pid: int) -> float | None:
    try:
        import win32api
        import win32con
        import win32process
        h = win32api.OpenProcess(win32con.PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
        try:
            return win32process.GetProcessTimes(h)["CreationTime"].timestamp()
        finally:
            win32api.CloseHandle(h)
    except Exception:  # noqa: BLE001
        return None


def _word_pids() -> set[int]:
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True, stdin=subprocess.DEVNULL,
                         creationflags=NO_WINDOW).stdout
    return {int(ln.split('","')[1]) for ln in out.splitlines() if '","' in ln}


@pytest.mark.hidden_word
@pytest.mark.timeout(900)
def test_a_word_stuck_past_the_exit_wait_is_ended_and_the_document_unlocks(tmp_path):
    import hidden_word as hw
    if not hw.word_available():
        pytest.skip("Word not installed")
    doc = tmp_path / "held.docx"
    srv.create_document(str(doc))
    srv.insert_paragraphs(str(doc), [{"text": "x"}] * 20)
    prelude = tmp_path / "held_open.py"
    prelude.write_text(  # Word holds the document 90 s, past the 60 s exit wait
        "import time\nfrom word_mcp.com import bridge as _b\n_o = _b._open\n"
        "def _slow(*a, **k):\n    d = _o(*a, **k); time.sleep(90); return d\n"
        "_b._open = _slow\n", encoding="utf-8")
    launch = fh.LAUNCH.replace("from ks4word_community_launch import main",
                               f"exec(open({str(prelude)!r}, encoding='utf-8').read()); "
                               "from ks4word_community_launch import main")
    cmd = fh.launch_cmd()
    cmd[-1] = launch.format(paths=[*fh.PKG_SRC, str(Path(fh.__file__).resolve().parent)])
    before = _word_pids()
    err_path = tmp_path / "stderr.txt"
    orphans: set[int] = set()
    with open(err_path, "wb") as err_file:
        proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                stderr=err_file, creationflags=NO_WINDOW,
                                env=fh._env({"KS4W_TEST_ROT_ROOT": str(tmp_path),
                                             "KS4W_CALL_TIMEOUT_S": "1",
                                             "KS4W_MAX_CALL_TIMEOUT_S": "1"}))
        lines: queue.Queue = queue.Queue()
        threading.Thread(target=lambda: [lines.put(ln) for ln in iter(proc.stdout.readline, b"")],
                         daemon=True).start()

        def send(msg):
            proc.stdin.write((json.dumps(msg) + "\n").encode())
            proc.stdin.flush()
        try:
            send({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
                "protocolVersion": "2025-06-18", "capabilities": {},
                "clientInfo": {"name": "fix3", "version": "0"}}})
            lines.get(timeout=120)
            send({"jsonrpc": "2.0", "method": "notifications/initialized"})
            sent_at = time.time() - 1
            send({"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {
                "name": "word_app", "arguments": {"op": "com_validate_opens_clean",
                                                  "args": {"file_path": str(doc)}}}})
            answer = json.loads(lines.get(timeout=120))
            answered_at = time.time() + 1
            assert "TIMEOUT" in json.dumps(answer), answer
            # Word started by THIS call, while it ran (other tests may run Word)
            ours = {p for p in _word_pids() - before
                    if (c := _created(p)) is not None and sent_at <= c <= answered_at}
            assert ours, "the call should have started a hidden Word"
            proc.stdin.close()  # the client goes away while Word is still busy
            proc.wait(200)
            end = time.monotonic() + 30  # poll, no fixed margin
            while time.monotonic() < end:
                orphans = ours & _word_pids()
                if not orphans:
                    break
                time.sleep(1)
            assert not orphans, f"hidden Word left running after the server exited: {orphans}"
            with open(doc, "r+b"):
                pass  # unlocked
            said = err_path.read_bytes().decode("utf-8", "replace")
            assert any(str(p) in said for p in ours) and "ended the hidden Word" in said, said
            # The Word the exit ended kept a recovery record for the document;
            # the server removes it, so the next Word start does not offer it.
            assert hw.recovery_records_naming(doc) == [], hw.recovery_records_naming(doc)
        finally:
            hw.drop_recovery_records(doc)
            if proc.poll() is None:
                proc.kill()
            for pid in orphans:  # only the Word this call started
                subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True,
                               stdin=subprocess.DEVNULL, creationflags=NO_WINDOW)


@pytest.mark.skipif(sys.platform != "win32", reason="Windows process identity")
def test_a_journal_entry_whose_creation_time_does_not_match_is_never_touched():
    child = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(60)"],
                             stdin=subprocess.DEVNULL, creationflags=NO_WINDOW)
    try:
        real = bridge._creation_time(child.pid)
        assert real is not None
        out = bridge._end_owned_word_at_exit({child.pid: real - 10_000_000})  # 1 s off
        assert out["ended"] == [] and out["left"][0]["why"] == "creation time does not match"
        assert child.poll() is None, "a mismatched pid was ended"
        # A matching creation time is still not enough: it is not WINWORD.EXE.
        out = bridge._end_owned_word_at_exit({child.pid: real})
        assert out["ended"] == [] and out["left"][0]["why"] == "not WINWORD.EXE"
        assert child.poll() is None, "a process that is not Word was ended"
    finally:
        child.kill()
        child.wait(20)


def _refs(name: str) -> list[str]:
    """Every place in the package that names `name` (call or reference),
    as module:function."""
    hits = []
    for path in sorted(PKG.rglob("*.py")):
        tree = ast.parse(path.read_text("utf-8"))
        for fn in ast.walk(tree):
            if isinstance(fn, (ast.FunctionDef, ast.AsyncFunctionDef)):
                for node in ast.walk(fn):
                    if (isinstance(node, ast.Name) and node.id == name) or (
                            isinstance(node, ast.Attribute) and node.attr == name):
                        hits.append(f"{path.relative_to(PKG).as_posix()}:{fn.name}")
                        break
    return sorted(set(hits))


def test_the_exit_route_is_the_only_route_that_can_end_a_process():
    """Every process-ending word in the package sits inside
    _end_owned_word_at_exit; it is reached only from _drain_on_exit, which
    only server._drain_com_workers calls, which only server.main calls."""
    offenders = []
    tree = ast.parse((PKG / "com" / "bridge.py").read_text("utf-8"))
    fn = next(n for n in tree.body if isinstance(n, ast.FunctionDef)
              and n.name == "_end_owned_word_at_exit")
    allowed = range(fn.lineno, fn.end_lineno + 1)
    for path in sorted(PKG.rglob("*.py")):
        rel = path.relative_to(PKG).as_posix()
        for i, line in enumerate(path.read_text("utf-8").splitlines(), 1):
            code = line.split("#", 1)[0]
            hits = [w for w in KILL_WORDS if w in code] + (["os.kill"] if OS_KILL.search(code)
                                                            else [])
            for word in hits:
                if not (rel == "com/bridge.py" and i in allowed):
                    offenders.append(f"{rel}:{i} {word}")
    assert offenders == [], offenders
    # The second caller is a hung operation's
    # timeout, after its deadline is cancelled (test_com_lifecycle pins the order).
    assert _refs("_end_owned_word_at_exit") == ["com/bridge.py:_cancel_hung_call",
                                                "com/bridge.py:_drain_on_exit"]
    assert _refs("_cancel_hung_call") == ["com/bridge.py:_run_bounded"]
    assert _refs("_drain_on_exit") == ["server.py:_drain_com_workers"]
    assert _refs("_drain_com_workers") == ["server.py:main"]
    assert _refs("_OWNED_JOURNAL") == ["com/bridge.py:_cancel_hung_call",
                                       "com/bridge.py:_drain_on_exit", "com/bridge.py:_word"]
