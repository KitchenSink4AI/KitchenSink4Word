"""Word fold-ins on the family surface on a PRIVATE HIDDEN Word
(hidden_word.py): never a user's instance, never a visible window.

- every read-only op with a live route leaves the open document's Saved
      flag as it found it, judged by Word through COM, over the class:
      every word_read op that takes `live`.
- with KS4W_ALLOWED_ROOTS set to a folder that EXCLUDES %TEMP%, live
      edits that take a text location (search, after_heading, outline,
      anchor) are not refused: the server's own temp snapshot is server-made
      and exempt; caller paths stay checked.

Both are marked `hidden_word` and skip where Word is not installed (CI).
"""

from __future__ import annotations

import json
import os
import tempfile
from pathlib import Path

import pytest

import family_harness as fh
import hidden_word as hw
from word_mcp import registry
from word_mcp.surface import help as help_mod

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(not hw.word_available(), reason="Word not installed"),
              # Each test cold-starts a private Word. Standalone they take 40 to
              # 80 s; on a machine shared with other builds a cold start
              # alone has taken over a minute, so the 120 s default is too short.
              pytest.mark.timeout(600)]

ROOT = Path(__file__).resolve().parents[2]


def _outside_temp_dir(name: str) -> Path:
    """A folder that is NOT under %TEMP% (so an allowed root on it excludes
    the server's temp snapshot): beside the worktree, in the excluded Temp
    tree of the build (or KS4W_TEST_OUTSIDE_TEMP)."""
    base = Path(os.environ.get("KS4W_TEST_OUTSIDE_TEMP") or (ROOT.parent / "scratch"))
    d = base / "hidden_word_tests" / name
    d.mkdir(parents=True, exist_ok=True)
    for f in d.glob("*"):
        if f.is_file():
            f.unlink()
    tmp = os.path.normcase(os.path.abspath(tempfile.gettempdir())).lower()
    assert not os.path.normcase(str(d.resolve())).lower().startswith(tmp), d
    return d


LIVE_READ_ARGS = {
    "find_text": {"query": "Alpha"},
    "get_table": {"table_index": 0},
    "list_elements": {"type": "paragraphs"},
}


def _live_read_ops():
    return sorted(n for n, s in registry.public_ops().items()
                  if s.group == "word_read" and "live" in s.args.model_fields)


def test_950_class_every_live_read_leaves_saved_unchanged(tmp_path):
    root = tmp_path / "w950"
    root.mkdir()
    doc = hw.make_doc(root / "saved.docx", ["Title line", "Alpha paragraph.", "Beta paragraph."])
    ops = _live_read_ops()
    assert "get_document_info" in ops
    word = hw.HiddenWord()
    try:
        word.open(doc)
        assert word.saved(doc) is True
        h = fh.start()
        dirtied = []
        with hw.guard(root):
            for op in ops:
                args = {**help_mod.example(registry.REGISTRY[op]), **LIVE_READ_ARGS.get(op, {}),
                        "file_path": doc, "live": "force"}
                out, err, _ = h.call("word_read", {"op": op, "args": args})
                if not word.saved(doc):
                    dirtied.append(f"{op} (err={err}: {json.dumps(out)[:120]})")
                    word.docs[doc].Saved = True
        assert dirtied == [], dirtied
    finally:
        assert word.close() == set()


LOCATIONS = [
    {"search": {"text": "Alpha paragraph."}},
    {"after_heading": {"text": "Methods"}},
    {"outline": "1"},
]


def test_949_live_text_locations_work_with_allowed_roots_excluding_temp(monkeypatch):
    root = _outside_temp_dir("w949")
    doc = hw.make_doc(root / "roots.docx", ["Title line", "Methods", "Alpha paragraph."],
                      headings={1: "Heading1"})
    from word_mcp import server as srv
    import re
    view = srv.get_document_view(doc)["view"]
    anchor = re.search(r"\[([0-9a-f]+)\] Alpha paragraph\.", view).group(1)
    # anchor first: after an unsaved live insert an anchor resolved against the
    # saved file is refused as STALE_ANCHOR by design (save-then-anchor cycle)
    locations = [{"anchor": anchor}] + list(LOCATIONS)
    monkeypatch.setenv("KS4W_ALLOWED_ROOTS", str(root))
    word = hw.HiddenWord()
    try:
        word.open(doc)
        h = fh.start()
        refused = []
        with hw.guard(root):
            for loc in locations:
                out, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
                    "file_path": doc, "paragraphs": [{"text": "Inserted."}],
                    "location": loc, "live": "force"}})
                if err:
                    refused.append((loc, out["error"]["code"], out["error"]["message"][:160]))
            # caller paths stay checked, on the file route and on the live
            # route that the exemption serves
            outside = str(Path(tempfile.gettempdir()) / "elsewhere.docx")
            out, err, _ = h.call("word_read", {"op": "get_document_info", "args": {
                "file_path": outside}})
            assert err and out["error"]["code"] == "BAD_PARAMS"
            out, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
                "file_path": outside, "paragraphs": [{"text": "x"}],
                "location": {"search": {"text": "Alpha"}}, "live": "force"}})
            assert err and "refusing" in out["error"]["message"], out
        assert refused == [], refused
    finally:
        assert word.close() == set()
