"""Launch settings that restrict the server must hold everywhere.

1. FORBID word_app closes every live route to the user's running Word: the
   14 ops outside word_app with a live route (8 of them writers) work on the
   closed file or refuse NOT_AVAILABLE naming the setting; none reaches Word.
2. A tool hidden by KS4W_READ_ONLY or KS4W_FORBID answers a call by name
   with the NOT_AVAILABLE envelope, not the library's bare "Unknown tool".
(The retired lock settings failing closed are in test_family_stdio.py and
test_launch_toggles.py.)"""

from __future__ import annotations

import copy
import json

import pytest

import family_harness as fh
from word_mcp import server as srv
from word_mcp.settings import Settings
from word_mcp.surface.examples import EXAMPLES

LIVE_OPS = {
    "get_document_info": "word_read", "get_text": "word_read", "find_text": "word_read",
    "get_outline": "word_read", "word_count": "word_read", "get_comments": "word_read",
    "insert_paragraphs": "word_edit", "delete_paragraphs": "word_edit",
    "set_paragraph_text": "word_edit", "search_and_replace": "word_edit",
    "apply_edits": "word_edit", "format_text": "word_format",
    "set_paragraph_format": "word_format", "set_cells": "word_structure",
}


def _doc(tmp_path) -> str:
    f = str(tmp_path / "doc.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Alpha paragraph."}, {"text": "Beta paragraph."},
                              {"text": "Gamma"}, {"text": "Delta"}])
    srv.create_table(f, [["a", "b"], ["c", "d"]])
    return f


def _args(op: str, f: str) -> dict:
    args = copy.deepcopy(EXAMPLES.get(op, {}))
    if op == "apply_edits":
        args = {"edits": [{"op": "insert", "location": {"paragraph": 0}, "markdown": "Added."}]}
    args["file_path"] = f
    return args


@pytest.fixture(autouse=True)
def _restore_started_plan():
    """create_server() records its plan process-wide; a restricted plan
    left behind here made a later file's get_server_info report 9 tools."""
    from word_mcp import runtime
    saved = runtime._plan
    yield
    runtime._plan = saved


@pytest.fixture
def no_word_reached(monkeypatch):
    """Any attempt to reach a running Word fails the test."""
    from word_mcp.com import live, live_ops

    def boom(*a, **k):
        raise AssertionError("a live route reached Word although word_app is forbidden")
    monkeypatch.setattr(live, "run_live", boom)
    for name in dir(live_ops):
        if name in ("run_live",):
            monkeypatch.setattr(live_ops, name, boom)


@pytest.mark.parametrize("op", sorted(LIVE_OPS))
def test_forbidding_word_app_closes_the_live_route_of(op, tmp_path, no_word_reached):
    f = _doc(tmp_path)
    h = fh.start(Settings(forbid=("word_app",)))
    args = {**_args(op, f), "live": "force"}
    payload, err, _ = h.call(LIVE_OPS[op], {"op": op, "args": args})
    assert err and payload["error"]["code"] == "NOT_AVAILABLE", (op, payload)
    assert "KS4W_FORBID" in payload["error"]["message"], payload


@pytest.mark.parametrize("op", ["get_text", "insert_paragraphs", "format_text"])
def test_forbidding_word_app_still_lets_closed_files_be_edited(op, tmp_path, no_word_reached):
    f = _doc(tmp_path)
    h = fh.start(Settings(forbid=("word_app",)))
    payload, err, _ = h.call(LIVE_OPS[op], {"op": op, "args": _args(op, f)})
    assert not err, (op, payload)


def test_an_open_document_is_refused_not_reached(tmp_path, no_word_reached):
    """A document Word holds (the file is locked): with word_app forbidden
    the auto route refuses NOT_AVAILABLE instead of switching to Word."""
    win32file = pytest.importorskip("win32file")  # Windows only
    f = _doc(tmp_path)
    handle = win32file.CreateFile(f, win32file.GENERIC_READ, 0, None,
                                  win32file.OPEN_EXISTING, 0, None)
    try:
        h = fh.start(Settings(forbid=("word_app",)))
        payload, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": _args(
            "insert_paragraphs", f)})
    finally:
        handle.Close()
    assert err and payload["error"]["code"] == "NOT_AVAILABLE", payload


@pytest.mark.parametrize("settings,tool", [
    (Settings(read_only=True), "word_edit"),
    (Settings(read_only=True), "word_app"),
    (Settings(forbid=("word_app",)), "word_app"),
])
def test_a_hidden_tool_answers_with_the_not_available_envelope(settings, tool):
    h = fh.start(settings)
    names = [t.name for t in h.list_tools()]
    assert tool not in names
    payload, err, _ = h.call(tool, {"op": "get_server_info", "args": {}})
    assert err, payload
    assert payload["error"]["code"] == "NOT_AVAILABLE", payload
    assert payload["error"]["details"]["tool"] == tool
    assert "decided_by" in payload["error"]["details"]
