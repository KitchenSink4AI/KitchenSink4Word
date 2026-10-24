"""a client that sends unknown methods before initialize, and never
reads the server's stderr, must still get every answer, then initialize,
then a tool call. The mcp library logs each bad request to stderr; with a
4 KB Windows pipe nobody drains, the server used to block on that write and
answer nothing. Same proof shape as Excel's (xlsx-mcp 1b38942), so the
family stays alike."""

from __future__ import annotations

import json
import queue
import subprocess
import threading
import time

import pytest

import family_harness as fh
from word_mcp import server as srv

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def _rpc_session(messages, drain_stderr: bool, wait_for: int, timeout: float = 60.0):
    proc = subprocess.Popen(fh.launch_cmd(), stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                            stderr=subprocess.PIPE, env=fh._env(None),
                            creationflags=NO_WINDOW)
    got: dict = {}
    q: queue.Queue = queue.Queue()

    def reader():
        for line in proc.stdout:
            try:
                q.put(json.loads(line))
            except ValueError:
                pass

    threading.Thread(target=reader, daemon=True).start()
    if drain_stderr:
        threading.Thread(target=proc.stderr.read, daemon=True).start()

    def writer():
        # A server that stopped reading stdin must fail the test, not hang it.
        try:
            for m in messages:
                proc.stdin.write((json.dumps(m) + "\n").encode())
                proc.stdin.flush()
        except (OSError, ValueError):
            pass

    threading.Thread(target=writer, daemon=True).start()
    try:
        end = time.monotonic() + timeout
        while wait_for not in got and time.monotonic() < end:
            try:
                msg = q.get(timeout=0.5)
            except queue.Empty:
                continue
            if "id" in msg:
                got[msg["id"]] = msg
    finally:
        if wait_for not in got:
            proc.kill()  # silent: nothing more will come
        try:
            proc.stdin.close()
        except OSError:
            pass
        try:
            proc.wait(timeout=30)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait(timeout=30)
    return got


def _probe(n_unknown: int) -> list[dict]:
    msgs = [{"jsonrpc": "2.0", "id": 1, "method": "server/discover", "params": {}}]
    msgs += [{"jsonrpc": "2.0", "id": i, "method": f"nope/unknown{i}", "params": {}}
             for i in range(2, n_unknown + 1)]
    msgs.append({"jsonrpc": "2.0", "id": 100000, "method": "initialize", "params": {
        "protocolVersion": "2025-06-18", "capabilities": {},
        "clientInfo": {"name": "p948", "version": "0"}}})
    msgs.append({"jsonrpc": "2.0", "method": "notifications/initialized"})
    msgs.append({"jsonrpc": "2.0", "id": 100001, "method": "tools/call", "params": {
        "name": "word_read", "arguments": {"op": "get_workflows", "args": {}}}})
    return msgs


@pytest.mark.timeout(240)
@pytest.mark.parametrize("drain", [False, True], ids=["stderr-never-read", "stderr-read"])
def test_948_unknown_methods_before_initialize_are_answered_and_the_server_stays_up(drain):
    n = 120
    got = _rpc_session(_probe(n), drain_stderr=drain, wait_for=100001, timeout=120)
    assert 100000 in got, f"initialize never answered ({len(got)} answers came back)"
    assert "result" in got[100000]
    assert 100001 in got and "result" in got[100001], "the server died after initialize"
    errors = [got[i] for i in range(1, n + 1) if i in got]
    assert len(errors) == n, f"only {len(errors)} of {n} unknown requests were answered"
    assert all("error" in e and isinstance(e["error"].get("code"), int) for e in errors)


def test_948_the_log_writer_drops_lines_instead_of_waiting():
    """The unit form of the guarantee: a stderr that never accepts a byte
    stalls only the writer thread; emitting stays instant."""
    import logging

    class _Stuck:
        def write(self, s):
            threading.Event().wait()  # never returns

        def flush(self):
            pass

    w = srv._NonBlockingStderr(stream=_Stuck(), maxsize=8)
    log = logging.getLogger("ks4w-test-948")
    log.propagate = False
    log.addHandler(w.handler)
    try:
        t0 = time.monotonic()
        for i in range(200):
            log.warning("line %d", i)
        assert time.monotonic() - t0 < 2.0
        assert w.dropped >= 200 - 8 - 1
    finally:
        log.removeHandler(w.handler)


# ---------------------------------------------- follow-up


@pytest.mark.timeout(240)
def test_948_the_server_exits_after_stdin_closes_with_stderr_never_read():
    """A writer blocked on a full, unread stderr pipe must not hold up
    the exit. It used to hold sys.stderr's buffer lock, so the interpreter's
    shutdown flush failed ("_enter_buffered_busy") and the process never
    exited after stdin closed."""
    proc = subprocess.Popen(fh.launch_cmd(), stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                            stderr=subprocess.PIPE, env=fh._env(None),
                            creationflags=NO_WINDOW)
    q: queue.Queue = queue.Queue()

    def reader():
        for line in proc.stdout:
            try:
                q.put(json.loads(line))
            except ValueError:
                pass
    threading.Thread(target=reader, daemon=True).start()
    try:
        for m in _probe(120)[:-2]:  # the flood, then initialize
            proc.stdin.write((json.dumps(m) + "\n").encode())
        proc.stdin.flush()
        end = time.monotonic() + 120
        got_init = False
        while time.monotonic() < end and not got_init:
            try:
                got_init = q.get(timeout=0.5).get("id") == 100000
            except queue.Empty:
                continue
        assert got_init, "initialize never answered"
        proc.stdin.close()
        try:
            rc = proc.wait(timeout=20)
        except subprocess.TimeoutExpired:
            rc = None
    finally:
        if proc.poll() is None:
            proc.kill()
            proc.wait(20)
    assert rc == 0, f"the server did not exit cleanly within 20 s of stdin closing ({rc})"


def test_948_python_reported_exceptions_go_through_logging(monkeypatch, caplog):
    """An exception escaping a thread (or an unraisable one) is logged,
    so it reaches stderr through the non-blocking writer, not directly."""
    import logging
    import sys as _sys

    monkeypatch.setattr(threading, "excepthook", threading.excepthook)
    monkeypatch.setattr(_sys, "unraisablehook", _sys.unraisablehook)
    monkeypatch.setattr(_sys, "excepthook", _sys.excepthook)
    srv._route_python_hooks_to_logging()
    assert _sys.unraisablehook is not _sys.__unraisablehook__
    assert _sys.excepthook is not _sys.__excepthook__  # the main thread too

    def boom():
        raise RuntimeError("thread failure for the test")
    with caplog.at_level(logging.WARNING, logger="kitchensink4word"):
        t = threading.Thread(target=boom, name="ks4w-test-thread")
        t.start()
        t.join(10)
        try:
            raise ValueError("main-thread failure for the test")
        except ValueError as exc:
            _sys.excepthook(type(exc), exc, exc.__traceback__)
    messages = [r.getMessage() for r in caplog.records]
    assert any("thread failure for the test" in m for m in messages)
    assert any("ValueError: main-thread failure for the test (test_stderr_never_blocks.py line" in m
               for m in messages), messages


def test_948_f8_flush_waits_for_the_line_being_written():
    """Flush returns only when the line the writer has already taken is
    written, not when the queue is merely empty; and it gives up after its
    bound when stderr never accepts a byte."""
    import logging

    written: list[str] = []
    gate = threading.Event()

    class _Slow:
        def write(self, s):
            gate.wait(0.3)
            written.append(s)

        def flush(self):
            pass

    w = srv._NonBlockingStderr(stream=_Slow(), maxsize=8)
    log = logging.getLogger("ks4w-test-948-f8")
    log.propagate = False
    log.addHandler(w.handler)
    try:
        log.warning("the last line")
        time.sleep(0.05)  # the writer has taken it; the queue is empty
        assert w.queue.empty()
        assert w.flush(2.0) is True
        assert written == ["the last line\n"]

        class _Stuck:
            def write(self, s):
                threading.Event().wait()

            def flush(self):
                pass
        stuck = srv._NonBlockingStderr(stream=_Stuck(), maxsize=8)
        log.addHandler(stuck.handler)
        log.warning("nobody reads this")
        t0 = time.monotonic()
        assert stuck.flush(0.5) is False
        assert time.monotonic() - t0 < 1.5
    finally:
        for h in list(log.handlers):
            log.removeHandler(h)


def test_948_children_never_share_the_servers_pipes():
    """F2 (the Windows half): every child process the server starts gets its
    own stdin, stdout and stderr, so it cannot block on the server's pipes."""
    import ast
    from pathlib import Path
    src = Path(srv.__file__).resolve().parent
    bad = []
    for path in src.rglob("*.py"):
        for node in ast.walk(ast.parse(path.read_text("utf-8"))):
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute) \
                    and node.func.attr in ("run", "Popen", "call", "check_output") \
                    and getattr(node.func.value, "id", None) == "subprocess":
                kw = {k.arg for k in node.keywords}
                if "stdin" not in kw or not ({"capture_output"} & kw
                                             or {"stdout", "stderr"} <= kw):
                    bad.append(f"{path.name}:{node.lineno}")
    assert bad == [], bad


# ---------------------------------------- lines written just before exit
# A queued stderr writer must not lose what is written just before the
# process exits, for a client that DOES read stderr: the retired-setting
# refusal (the user must see which setting to remove) and the last
# line of an uncaught exception. And it must still exit when nobody reads.

RUNS = 10

#: The launcher with fastmcp's run replaced by a crash: a few log lines
#: through the queued writer, then an uncaught exception in the main thread.
CRASH = ("import os, sys, logging; sys.path[:0] = {paths!r}; import fastmcp\n"
         "def boom(self, *a, **k):\n"
         "    sys.stdout.write('F8-READY' + chr(10)); sys.stdout.flush()\n"
         "    n = int(os.environ.get('F8_LINES', '5'))\n"
         "    for i in range(n):\n"
         "        logging.getLogger('ks4w-f8').warning('before the crash %d', i)\n"
         "    raise RuntimeError('f8 crash probe')\n"
         "fastmcp.FastMCP.run = boom\n"
         "from ks4word_community_launch import main; main()\n")


def _crash_cmd() -> list[str]:
    import sys as _sys
    from pathlib import Path
    here = str(Path(fh.__file__).resolve().parent)
    return [_sys.executable, "-X", "utf8", "-c", CRASH.format(paths=[*fh.PKG_SRC, here])]


@pytest.mark.timeout(1800)
def test_948_f8_the_retired_setting_refusal_reaches_a_reading_client_every_time():
    seen = []
    for _ in range(RUNS):
        # the per-run bound covers interpreter start,
        # which took up to a minute on a loaded machine; it is a hang guard,
        # not the measure.
        r = subprocess.run(fh.launch_cmd(), stdin=subprocess.DEVNULL, capture_output=True,
                           timeout=180, env=fh._env({"KS4W_PACK_POLICY": "locked"}),
                           creationflags=NO_WINDOW)
        err = r.stderr.decode("utf-8", "replace")
        seen.append((r.returncode, "KS4W_PACK_POLICY is set" in err and "did not start" in err))
    assert seen == [(2, True)] * RUNS, seen


@pytest.mark.timeout(1800)
def test_948_f8_a_crash_reports_its_last_line_to_a_reading_client_every_time():
    seen = []
    for _ in range(RUNS):
        r = subprocess.run(_crash_cmd(), stdin=subprocess.DEVNULL, capture_output=True,
                           timeout=180, env=fh._env(None), creationflags=NO_WINDOW)
        err = r.stderr.decode("utf-8", "replace")
        seen.append((r.returncode != 0, "RuntimeError: f8 crash probe" in err,
                     "before the crash 4" in err))
    assert seen == [(True, True, True)] * RUNS, seen


@pytest.mark.timeout(400)
def test_948_f8_a_crash_with_stderr_never_read_still_exits():
    """The flush at exit is bounded: a stderr pipe that is full and never
    read costs a second or two, not a process that never ends.
    The 20 s budget runs from the child's own marker, printed
    once its imports are done, so a slow interpreter start is not counted."""
    proc = subprocess.Popen(_crash_cmd(), stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                            stderr=subprocess.PIPE, env=fh._env({"F8_LINES": "2000"}),
                            creationflags=NO_WINDOW)
    ready = threading.Event()

    def watch_stdout():
        for line in proc.stdout:
            if line.strip() == b"F8-READY":
                ready.set()
    threading.Thread(target=watch_stdout, daemon=True).start()
    rc = None
    try:
        assert ready.wait(300), "the server never got past start-up"
        t0 = time.monotonic()
        try:
            rc = proc.wait(timeout=20)
        except subprocess.TimeoutExpired:
            rc = None
        took = time.monotonic() - t0
    finally:
        if proc.poll() is None:
            proc.kill()
            proc.wait(30)
        proc.stderr.close()
    assert rc is not None and rc != 0, f"the crashed server did not exit within 20 s of the crash ({rc})"
    assert took < 20, took
