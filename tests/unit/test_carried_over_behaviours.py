"""Behaviours from the 2.2.1 line, re-checked on 3.0.

An enabled pack used to vanish after 24 h and could not be re-enabled. 3.0
has no packs and no per-session tool visibility at all; these tests pin that,
so the class cannot come back.

Also covered: save and close tearing down the calling thread's COM apartment,
com_word_status dropping live_lock, and live_repair queueing for up to two
minutes. Two live-route items (reads leaving the open document's Saved flag
alone, and the allowed-roots setting) are covered by test_family_foldins.py,
run with Word."""

from __future__ import annotations

import ast
import threading
import time
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp import registry

SRC = Path(__file__).resolve().parents[2] / "src" / "word_mcp"


# --------------------------------------------------------------------- no packs


def test_933_no_pack_ops_and_no_runtime_visibility_changes():
    ops = set(registry.public_ops())
    assert not {"enable_tools", "disable_tools"} & ops
    banned = ("enable_components", "disable_components", "set_visibility",
              "_visibility", "send_tool_list_changed")
    hits = []
    for path in SRC.rglob("*.py"):
        text = path.read_text("utf-8")
        for name in banned:
            if name in text:
                hits.append(f"{path.relative_to(SRC)}: {name}")
    assert hits == [], hits


def test_933_the_tool_list_is_the_same_a_day_later(monkeypatch):
    """No session state decides the list: with the clock moved 25 hours on
    between two listings in one session, the list is byte-identical."""
    import asyncio
    import json

    from fastmcp import Client
    from word_mcp import server

    mcp = server.create_server()

    async def go():
        async with Client(mcp) as c:
            first = [t.model_dump() for t in await c.list_tools()]
            await c.call_tool_mcp("word_read", {"op": "get_server_info", "args": {}})
            real = time.time
            monkeypatch.setattr(time, "time", lambda: real() + 25 * 3600)
            later = [t.model_dump() for t in await c.list_tools()]
            return first, later
    first, later = asyncio.run(go())
    assert json.dumps(first, sort_keys=True) == json.dumps(later, sort_keys=True)


# --------------------------------------------------------------------- COM apartment and live lock


def _function(tree, name):
    for node in ast.walk(tree):
        if isinstance(node, ast.FunctionDef) and node.name == name:
            return node
    raise AssertionError(name)


def test_943_save_and_close_never_uninitialize_the_callers_com():
    tree = ast.parse((SRC / "com" / "bridge.py").read_text("utf-8"))
    for name in ("_find_open_document", "save_open_document", "close_open_document",
                 "validate_opens_clean"):
        fn = _function(tree, name)
        # (validate_opens_clean's private-Word branch uninitializes inside
        # _word(), on its own worker thread; the function itself must not)
        calls = [n.func.attr for n in ast.walk(fn)
                 if isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)]
        assert "CoUninitialize" not in calls, name


@pytest.mark.hidden_word
def test_943_com_word_status_reports_the_live_lock(tmp_path):
    import hidden_word as hw
    h = fh.start()
    with hw.guard(tmp_path):
        out, err, _ = h.call("word_read", {"op": "com_word_status", "args": {}})
    assert not err, out
    assert "live_lock" in out, out


def test_943_live_repair_refuses_at_once_while_word_is_busy():
    pytest.importorskip("pythoncom")
    from word_mcp.com import live
    from word_mcp.com import serial as com_serial
    from word_mcp.core.errors import CallNotStarted

    held = threading.Event()
    release = threading.Event()

    def hold():
        with com_serial.com_operation("a long export"):
            held.set()
            release.wait(30)
    t = threading.Thread(target=hold, daemon=True)
    t.start()
    assert held.wait(10)
    try:
        t0 = time.monotonic()
        with pytest.raises(CallNotStarted):
            live.live_repair()
        assert time.monotonic() - t0 < 5
    finally:
        release.set()
        t.join(10)
