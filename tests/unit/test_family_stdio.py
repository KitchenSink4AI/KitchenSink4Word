"""The family surface over REAL stdio through the Community launcher: the
fixed list, no listChanged, the compact single emission on the wire,
launch settings enforced inside the call, legacy settings, and the setup
refusals."""

from __future__ import annotations

import json

import pytest

import family_harness as fh


def _body(r):
    return json.loads(r["text"])


def test_wire_fixed_list_every_tool_once_and_no_list_changed(tmp_path):
    from word_mcp import server as srv
    doc = tmp_path / "wire.docx"
    srv.create_document(str(doc), title="Wire")
    calls = [
        ("word_help", {}),
        ("word_read", {"op": "get_server_info"}),
        ("word_read", {"op": "get_document_info", "args": {"file_path": str(doc)}}),
        ("word_edit", {"op": "insert_paragraphs",
                       "args": {"file_path": str(doc), "paragraphs": [{"text": "Hi"}]}}),
        ("word_format", {"op": "apply_style", "args": {"file_path": str(doc), "style": "Emphasis",
                                                       "target": {"search": {"text": "Hi"}}}}),
        ("word_structure", {"op": "create_table", "args": {"file_path": str(doc),
                                                            "data": [["a", "b"], ["c", "d"]]}}),
        ("word_media", {"op": "insert_hyperlink", "args": {"file_path": str(doc), "anchor_text": "Hi",
                                                            "url": "https://example.com"}}),
        ("word_review", {"op": "manage_comment", "args": {"file_path": str(doc),
                                                          "action": "add", "text": "note",
                                                          "location": {"search": {"text": "Hi"}}}}),
        ("word_references", {"op": "insert_bookmark", "args": {"file_path": str(doc),
                                                               "name": "bm1", "anchor_text": "Hi"}}),
        ("word_document", {"op": "manage_backups", "args": {"file_path": str(doc),
                                                            "action": "list"}}),
        # word_app is called with arguments its op refuses before running, so
        # this test never reaches any Word (a user's included).
        ("word_app", {"op": "live_scroll_to", "args": {}}),
        ("word_read", {"op": "get_document_info", "args": {"file_path": str(doc), "bogus": 1}}),
    ]
    res = fh.stdio_session(calls)
    assert not (res["capabilities"].get("tools") or {}).get("listChanged")
    assert [t["name"] for t in res["tools"]] == [
        "word_read", "word_edit", "word_format", "word_structure", "word_media",
        "word_review", "word_references", "word_document", "word_app", "word_help"]
    assert json.dumps(res["tools_raw"], sort_keys=True) == \
        json.dumps(res["tools_after_raw"], sort_keys=True)
    for t in res["tools"]:
        assert "outputSchema" not in t
    for r in res["results"]:
        assert r["structured"] is None and r["blocks"] == 1, r
        json.loads(r["text"])
    info = _body(res["results"][1])
    assert info["version"] == res["server_version"] and info["edition"] == "community"
    assert info["surface"]["tools"] == 10 and info["surface"]["ops"] == 115
    assert _body(res["results"][2])["ok"] is True
    # every writing tool's call succeeded except word_app's deliberate refusal
    for r in res["results"][3:10]:
        assert not r["is_error"], r["text"][:300]
    assert _body(res["results"][-2])["error"]["code"] == "BAD_PARAMS"
    bad = res["results"][-1]
    assert bad["is_error"] and _body(bad)["error"]["code"] == "BAD_PARAMS"
    assert "enable_tools" not in res["instructions"]


def test_wire_forbid_and_read_only_refuse_inside_the_call():
    res = fh.stdio_session(
        [("word_read", {"op": "word_count", "args": {"file_path": "x.docx"}}),
         ("word_edit", {"op": "insert_paragraphs", "args": {"file_path": "x.docx"}}),
         ("word_read", {"op": "get_server_info"})],
        env={"KS4W_READ_ONLY": "1", "KS4W_FORBID": "word_count"})
    assert [t["name"] for t in res["tools"]] == ["word_read", "word_help"]
    a, b, info = res["results"]
    assert a["is_error"] and _body(a)["error"]["code"] == "NOT_AVAILABLE"
    assert _body(a)["error"]["details"]["decided_by"]
    # word_edit is not listed, but a client calling it by name still reaches
    # the server; the refusal is decided inside the call.
    assert b["is_error"] and ("NOT_AVAILABLE" in b["text"] or "Unknown tool" in b["text"]
                              or "not found" in b["text"].lower())
    body = _body(info)
    assert body["surface"]["read_only"] is True and body["surface"]["forbidden"] == ["word_count"]


def test_unknown_forbid_name_stops_the_server():
    code, err = fh.stdio_start_only({"KS4W_FORBID": "no_such_op"})
    assert code == 2 and "KS4W_FORBID" in err


def test_old_default_settings_start_normally_with_one_notice():
    # Old defaults (the released bundles' false switches, MODE=lite) start
    # normally with ONE notice line; a value that limited the tools fails
    # closed (next test).
    env = {"KS4W_ALL_TOOLS": "1", "KS4W_LOCK_TOOLS": "false", "KS4W_MODE": "lite"}
    res = fh.stdio_session([("word_read", {"op": "get_server_info"})], env=env)
    assert len(res["tools"]) == 10
    notice = [ln for ln in res["stderr"].splitlines() if "Ignored old settings" in ln]
    assert len(notice) == 1, res["stderr"]
    for name in env:
        assert notice[0].count(name) == 1, (name, notice)
    assert not res["results"][0]["is_error"]


@pytest.mark.parametrize("env", [{"KS4W_PACK_POLICY": "locked"}, {"KS4W_LOCK_TOOLS": "1"},
                                 {"KS4W_MODE": "references,review"},
                                 {"KS4W_MODE": "lite", "KS4W_LOCK_TOOLS": "true"}])
def test_a_retired_lock_setting_stops_the_server(env):
    """Fail closed: a 2.x setting that limited the tools must not start the
    full surface (COM included) with only a notice."""
    code, err = fh.stdio_start_only(env)
    name = next(n for n in env if n != "KS4W_MODE" or env[n] != "lite")
    assert code == 2, (code, err)
    assert name in err and "KS4W_READ_ONLY" in err and "KS4W_FORBID" in err, err
    assert err.strip().count("\n") == 0, err  # one line


def test_core_refuses_to_start_without_a_policy():
    import subprocess
    import sys
    code = "from word_mcp.server import main; main()"
    r = subprocess.run([sys.executable, "-X", "utf8", "-c", code], stdin=subprocess.DEVNULL,
                       capture_output=True, timeout=60, env=fh._env(None),
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    # The core raises at import (edition split), before any op registers.
    assert r.returncode != 0
    assert b"No license policy is installed" in r.stderr


# ------------------------------------------------------------ load pin

#: The measured surface over real stdio (scripts/measure_surface.py, Word's
#: counter) was 8,877 tokens with the copy slots UNFILLED
#: (placeholder facts). Pinned with a 5% margin. Filling the slots changes
#: the figure; a raise has to be explained in the release notes, never silent.
SURFACE_TOKEN_CEILING = 9321


def _measure():
    import importlib.util
    from pathlib import Path
    root = Path(__file__).resolve().parents[2]
    spec = importlib.util.spec_from_file_location("measure_surface",
                                                  root / "scripts" / "measure_surface.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.measure()


def within_ceiling(report: dict, ceiling: int) -> bool:
    return report["approx_tokens"] <= ceiling


def test_dg4_surface_load_is_within_the_pinned_ceiling():
    report = _measure()
    assert report["tools"] == 10 and report["ops"] == 115
    assert within_ceiling(report, SURFACE_TOKEN_CEILING), report["approx_tokens"]
    for row in report["rows"]:
        assert row["description_chars"] <= 2048 and row["schema_bytes"] <= 5000, row


def test_dg4_red_the_pin_fails_over_its_ceiling():
    assert not within_ceiling({"approx_tokens": SURFACE_TOKEN_CEILING + 1},
                              SURFACE_TOKEN_CEILING)
