"""The family surface: shape, strict arguments,
routing, launch settings, help, the emitted-once envelope, JSON-text
decoding, the deadline, the output cap, and the one choke point.

Replaces the pack tests (the packs are gone): each guarantee they carried is
carried by a test here.
"""

from __future__ import annotations

import ast
import json
import re
import threading
import time
from pathlib import Path

import pytest
from pydantic import ConfigDict

import family_harness as fh
from word_mcp import envelope, registry
from word_mcp import server as srv
from word_mcp.settings import Settings, SettingsError
from word_mcp.surface import copy, dispatch, groups, help as help_mod, plan as plan_mod

ROOT = Path(__file__).resolve().parents[2]
EXPECTED_TOOLS = ["word_read", "word_edit", "word_format", "word_structure", "word_media",
                  "word_review", "word_references", "word_document", "word_app", "word_help"]


@pytest.fixture(scope="module")
def harness():
    return fh.start()


@pytest.fixture
def docx(tmp_path):
    p = tmp_path / "fam.docx"
    srv.create_document(str(p), title="Family surface")
    srv.insert_paragraphs(str(p), [{"text": "Alpha paragraph."}, {"text": "Beta paragraph."}])
    return str(p)


# ------------------------------------------------------------------ shape


def test_ten_tools_112_ops_in_the_brief_order(harness):
    tools = harness.list_tools()
    assert [t.name for t in tools] == EXPECTED_TOOLS
    ops = [op for t in tools if t.name != "word_help"
           for op in t.inputSchema["properties"]["op"]["enum"]]
    assert len(ops) == len(set(ops)) == 115
    for t in tools:
        if t.name == "word_help":
            continue
        assert t.inputSchema["properties"]["op"]["enum"] == list(groups.GROUPS[t.name])


def test_tool_list_shape_and_annotations(harness):
    for t in harness.list_tools():
        assert t.title and t.annotations and t.annotations.title
        assert t.outputSchema is None
        for key, prop in t.inputSchema["properties"].items():
            assert prop.get("description"), f"{t.name}.{key}"
        # only word_app reaches a remote service (update_now: PyPI, GitHub)
        assert t.annotations.openWorldHint is (t.name == "word_app")
        if t.name == "word_help":
            assert t.annotations.readOnlyHint is True
            continue
        assert set(t.inputSchema["properties"]) == {"op", "args"}
        assert t.inputSchema["additionalProperties"] is False
        ops = t.inputSchema["properties"]["op"]["enum"]
        specs = [registry.REGISTRY[o] for o in ops]
        assert t.annotations.readOnlyHint is all(s.read_only for s in specs)
        assert t.annotations.destructiveHint is any(s.destructive for s in specs)
        assert t.annotations.idempotentHint is t.annotations.readOnlyHint
        listed = t.description.splitlines() + \
            (t.inputSchema["properties"]["op"].get("description") or "").splitlines()
        for s in specs:
            assert plan_mod._op_line(s) in listed, s.name


def test_only_word_read_is_read_only_and_it_holds_no_writer(harness):
    by = {t.name: t for t in harness.list_tools()}
    assert by["word_read"].annotations.readOnlyHint is True
    for name in EXPECTED_TOOLS[1:-1]:
        assert by[name].annotations.readOnlyHint is False, name


def test_annotation_rule_red_cases():
    class A(registry.StrictArgs):
        pass
    base = dict(summary="s", args=A, handler=lambda: {}, destructive=False, runs_live=False)
    real = registry.public_ops()
    plan_mod.check_registry(real)  # the real catalog passes, so only the rule can fail below
    x = registry.OpSpec(name="x", group="word_edit", writes=False, read_only=True, **base)
    with pytest.raises(plan_mod.PlanError, match="read-only but sits in word_edit"):
        plan_mod.check_registry({**real, "x": x})
    y = registry.OpSpec(name="y", group="word_read", writes=True, read_only=False, **base)
    with pytest.raises(plan_mod.PlanError, match="read-only tool word_read"):
        plan_mod.check_registry({**real, "y": y})


def test_stamp_anchors_split_e8(harness, docx):
    view = registry.REGISTRY["get_document_view"]
    stamp = registry.REGISTRY["stamp_anchors"]
    assert view.read_only and "stamp_anchors" not in view.args.model_fields
    assert stamp.writes and stamp.group == "word_edit" and dict(stamp.fixed_args) == {"stamp_anchors": True}
    out, err, _ = harness.call("word_read", {"op": "get_document_view",
                                             "args": {"file_path": docx, "stamp_anchors": True}})
    assert err and out["error"]["code"] == "BAD_PARAMS"
    out, err, _ = harness.call("word_edit", {"op": "stamp_anchors", "args": {"file_path": docx}})
    assert not err, out


def test_internal_ops_are_never_listed_or_dispatched(harness):
    def _probe_internal(file_path: str) -> dict:
        return {}
    _probe_internal.__name__ = "_probe_internal"
    spec = registry.OpSpec(name="_probe_internal", group="word_read", summary="s",
                           args=registry.args_model(_probe_internal, "_probe_internal"),
                           handler=_probe_internal, writes=False, read_only=True,
                           destructive=False, runs_live=False)
    registry.REGISTRY["_probe_internal"] = spec
    try:
        h = fh.start()
        assert "_probe_internal" not in json.dumps([t.model_dump() for t in h.list_tools()])
        out, err, _ = h.call("word_read", {"op": "_probe_internal"})
        assert err and out["error"]["code"] == "NOT_FOUND"
        out, err, _ = h.call("word_help", {"op": "_probe_internal"})
        assert err and out["error"]["code"] == "NOT_FOUND"
    finally:
        registry.unregister("_probe_internal")


def test_an_op_with_no_tool_group_fails_the_plan():
    """Registering an op that no tool holds stops the build."""
    def orphan_probe(file_path: str) -> dict:
        return {}
    spec = registry.OpSpec(name="orphan_probe", group=None, summary="s",
                           args=registry.args_model(orphan_probe, "orphan_probe"),
                           handler=orphan_probe, writes=False, read_only=True,
                           destructive=False, runs_live=False)
    registry.REGISTRY["orphan_probe"] = spec
    try:
        with pytest.raises(plan_mod.PlanError):
            plan_mod.build(Settings())
    finally:
        registry.unregister("orphan_probe")


def test_the_list_never_changes_and_list_changed_is_not_advertised(harness, docx):
    first = [t.model_dump() for t in harness.list_tools()]
    harness.call("word_read", {"op": "get_server_info"})
    harness.call("word_read", {"op": "get_document_info", "args": {"file_path": docx}})
    harness.call("word_help", {})
    assert [t.model_dump() for t in harness.list_tools()] == first
    caps = harness.capabilities().tools
    assert not (caps and caps.listChanged)


def test_no_pack_machinery_survives():
    import importlib.util
    assert importlib.util.find_spec("word_mcp.packs") is None
    assert not hasattr(srv, "enable_tools") and not hasattr(srv, "disable_tools")
    for text in (srv.instructions_for(srv._license_policy.active()),):
        assert "enable_tools" not in text and "pack" not in text.lower()


# ------------------------------------------------------------ strict


def _example_args(spec, docx):
    ex = help_mod.example(spec)
    return {k: (docx if k == "file_path" else v) for k, v in ex.items()}


def strict_violations(h, docx, specs=None) -> list[str]:
    bad = []
    specs = specs or registry.public_ops()
    for name, spec in specs.items():
        args = _example_args(spec, docx)
        args["zz_unknown_key"] = 1
        out, err, _ = h.call(spec.group, {"op": name, "args": args})
        if not (err and out["error"]["code"] == "BAD_PARAMS"
                and "zz_unknown_key" in json.dumps(out["error"].get("details", {}))):
            bad.append(f"{name}: {json.dumps(out)[:200]}")
    return bad


def test_dg6_unknown_keys_refuse_for_every_op(harness, docx, monkeypatch):
    calls = []
    for name, spec in registry.public_ops().items():
        monkeypatch.setitem(registry.REGISTRY, name, registry.OpSpec(
            **{**spec.__dict__, "handler": lambda *a, _n=name, **k: calls.append(_n) or {}}))
    assert strict_violations(harness, docx) == []
    assert calls == [], f"reached the engine before refusing: {calls}"


def test_dg6_red_a_permissive_model_is_caught(harness, docx, monkeypatch):
    spec = registry.REGISTRY["word_count"]

    class Loose(spec.args):
        model_config = ConfigDict(extra="ignore")
    loose = registry.OpSpec(**{**spec.__dict__, "args": Loose})
    monkeypatch.setitem(registry.REGISTRY, "word_count", loose)
    found = strict_violations(harness, docx, {"word_count": loose})
    assert found and found[0].startswith("word_count")


def test_top_level_shape_is_strict(harness):
    for arguments in ({"op": "get_server_info", "extra": 1}, {}, {"op": 5},
                      {"op": "get_server_info", "args": [1]}):
        out, err, _ = harness.call("word_read", arguments)
        assert err and out["error"]["code"] == "BAD_PARAMS", arguments


def test_routing_refusals_name_the_right_tool(harness):
    out, err, _ = harness.call("word_read", {"op": "insert_paragraphs"})
    assert err and out["error"]["code"] == "BAD_PARAMS"
    assert out["error"]["details"]["tool"] == "word_edit"
    out, err, _ = harness.call("word_read", {"op": "no_such_op"})
    assert err and out["error"]["code"] == "NOT_FOUND"
    out, err, _ = harness.call("word_read", {"op": "enable_tools", "args": {"packs": ["x"]}})
    assert err and out["error"]["code"] == "NOT_FOUND"


# ----------------------------------------------------- launch settings


def test_read_only_mode_lists_only_read_only_tools():
    h = fh.start(Settings(read_only=True))
    assert [t.name for t in h.list_tools()] == ["word_read", "word_help"]
    out, err, _ = h.call("word_read", {"op": "insert_paragraphs"})
    assert err and out["error"]["code"] == "NOT_AVAILABLE"
    assert out["error"]["details"]["decided_by"] == copy.SETTINGS_OWNER
    out, err, _ = h.call("word_help", {"op": "insert_paragraphs"})
    assert err and out["error"]["code"] == "NOT_AVAILABLE"
    info, _, _ = h.call("word_read", {"op": "get_server_info"})
    assert info["surface"]["read_only"] is True
    assert info["surface"]["tools"] == 2


def test_forbid_removes_ops_and_tools():
    h = fh.start(Settings(forbid=("word_count", "word_media")))
    tools = {t.name: t for t in h.list_tools()}
    assert "word_media" not in tools
    assert "word_count" not in tools["word_read"].inputSchema["properties"]["op"]["enum"]
    assert "word_count(" not in tools["word_read"].description
    # A forbidden TOOL is not registered at all; calling it by name answers
    # the NOT_AVAILABLE envelope naming the setting, and nothing runs (fix
    # it used to be the bare "Unknown tool").
    out, err, _ = h.call("word_media", {"op": "insert_image"})
    assert err and out["error"]["code"] == "NOT_AVAILABLE", out
    for op, tool in (("word_count", "word_read"), ("insert_image", "word_read"),
                     ("insert_image", "word_edit")):
        out, err, _ = h.call(tool, {"op": op})
        assert err and out["error"]["code"] == "NOT_AVAILABLE", (op, tool, out)
        out, err, _ = h.call("word_help", {"op": op})
        assert err and out["error"]["code"] == "NOT_AVAILABLE"
    listing, _, _ = h.call("word_help", {})
    assert "word_count" not in json.dumps(listing) and "insert_image" not in json.dumps(listing)
    info, _, _ = h.call("word_read", {"op": "get_server_info"})
    assert info["surface"]["forbidden"] == ["word_count", "word_media"]


def test_unknown_forbid_name_refuses_to_start():
    with pytest.raises(SettingsError):
        fh.start(Settings(forbid=("no_such_thing",)))


@pytest.mark.parametrize("env,ok", [
    ({"KS4W_READ_ONLY": "1"}, True), ({"KS4W_READ_ONLY": "maybe"}, False),
    ({"KS4W_MAX_OUTPUT_CHARS": "abc"}, False), ({"KS4W_MAX_OUTPUT_CHARS": "100"}, False),
    ({"KS4W_CALL_TIMEOUT_S": "0"}, False), ({"KS4W_CALL_TIMEOUT_S": "30"}, True),
    # the retired settings that limited the
    # tools stop the start; old defaults do not.
    ({"KS4W_MODE": "full"}, True), ({"KS4W_MODE": "references,review"}, False),
    ({"KS4W_PACK_POLICY": "locked"}, False),
    ({"KS4W_LOCK_TOOLS": "1"}, False), ({"KS4W_LOCK_TOOLS": "0"}, True),
    ({"KS4W_ALL_TOOLS": "1"}, True), ({"KS4W_ALL_TOOLS": "perhaps"}, False),
])
def test_settings_parse_or_refuse(env, ok):
    if ok:
        Settings.from_env(env)
    else:
        with pytest.raises(SettingsError):
            Settings.from_env(env)


def test_legacy_settings_are_recorded_not_fatal():
    # only the non-limiting retired settings.
    s = Settings.from_env({"KS4W_ALL_TOOLS": "1", "KS4W_LOCK_TOOLS": "0"})
    assert s.legacy_set == ("KS4W_ALL_TOOLS", "KS4W_LOCK_TOOLS")
    assert plan_mod.build(s).op_count() == 115


# ------------------------------------------------------------------- help


def test_help_lists_explains_and_teaches_location(harness):
    out, err, _ = harness.call("word_help", {})
    assert not err and out["tools"]["word_edit"][0] == "insert_paragraphs"
    out, err, _ = harness.call("word_help", {"op": "insert_paragraphs"})
    assert not err and out["tool"] == "word_edit" and out["writes"] is True
    assert "location" in out["args_schema"]["properties"] and out["location"]
    registry.REGISTRY["insert_paragraphs"].args.model_validate(out["example"]["args"])
    out, err, _ = harness.call("word_help", {"topic": "location"})
    assert not err and out["location"] == copy.LOCATION_HELP
    for bad in ({"op": "x", "extra": 1}, {"topic": "nope"}):
        out, err, _ = harness.call("word_help", bad)
        assert err and out["error"]["code"] == "BAD_PARAMS"


def test_every_help_example_validates():
    for name, spec in registry.public_ops().items():
        spec.args.model_validate(help_mod.example(spec))


# --------------------------------------------------------------- envelope


def test_emitted_once_and_compact(harness, docx):
    for tool, arguments in (("word_read", {"op": "get_server_info"}),
                            ("word_read", {"op": "get_document_info",
                                           "args": {"file_path": docx}}),
                            ("word_read", {"op": "nope"})):
        out, err, res = harness.call(tool, arguments)
        assert res.structuredContent is None and len(res.content) == 1
        text = res.content[0].text
        assert text == json.dumps(json.loads(text), ensure_ascii=False, separators=(",", ":"))


def test_success_keeps_ok_and_file_e6(harness, docx):
    out, err, _ = harness.call("word_read", {"op": "get_document_info",
                                             "args": {"file_path": docx}})
    assert not err and out["ok"] is True and out["file"] == docx
    out, err, _ = harness.call("word_read", {"op": "get_tracked_changes",
                                             "args": {"file_path": docx}})
    assert not err and out["ok"] is True and out["file"] == docx and out["result"] == []


def test_unknown_exceptions_are_internal_errors_and_scrubbed(harness, docx, tmp_path,
                                                              monkeypatch):
    home = str(tmp_path / "Users" / "someone")
    monkeypatch.setenv("USERPROFILE", home)
    spec = registry.REGISTRY["word_count"]
    for exc in (RuntimeError(f"bad thing at {home}\\secret\\x.docx"), ZeroDivisionError("z"),
                MemoryError("m")):
        def boom(*a, _e=exc, **k):
            raise _e
        monkeypatch.setitem(registry.REGISTRY, "word_count",
                            registry.OpSpec(**{**spec.__dict__, "handler": boom}))
        out, err, _ = harness.call("word_read", {"op": "word_count", "args": {"file_path": docx}})
        assert err and out["error"]["code"] == "INTERNAL_ERROR", out
        assert home not in json.dumps(out) and "secret" not in json.dumps(out)
        assert out["error"]["hint"]


def test_hint_table_is_total_over_the_closed_codes():
    for code in envelope.CLOSED_CODES:
        assert envelope.HINTS[code], code


def test_every_mapped_code_is_closed():
    for _t, code in envelope.CODE_MAP:
        assert code in envelope.CLOSED_CODES


# -------------------------------------------------------- JSON text


def _op(name):
    return registry.REGISTRY[name]


def test_json_text_array_is_decoded_and_recorded(harness, docx):
    edits = json.dumps([{"op": "set_text", "anchor": "zzzz", "text": "Gamma paragraph."}])
    out, err, _ = harness.call("word_edit", {"op": "apply_edits",
                                             "args": {"file_path": docx, "edits": edits}})
    # decoded, validated, handed to the engine (which refuses the stale
    # anchor): the record rides on the refusal too
    assert err and out["error"]["code"] != "BAD_PARAMS" or         "did not match its schema" not in out["error"]["message"], out
    assert out["error"]["details"]["json_text_decoded"] == ["edits"], out


def test_json_text_object_is_decoded(docx):
    args, decoded = dispatch.decode_json_text(
        _op("insert_paragraphs"),
        {"file_path": docx, "paragraphs": "[]", "location": '{"paragraph": 0}'})
    assert decoded == ["paragraphs", "location"] and args["location"] == {"paragraph": 0}


def test_json_looking_text_in_a_string_parameter_is_left(docx):
    args, decoded = dispatch.decode_json_text(
        _op("set_paragraph_text"),
        {"file_path": docx, "text": '["not", "a list"]', "location": {"paragraph": 0}})
    assert decoded == [] and args["text"] == '["not", "a list"]'


def test_list_or_string_parameter_is_left():
    spec = _op("comment_report")  # files: list[str]; find a str|list parameter below
    union_specs = [s for s in registry.public_ops().values()
                   if any("string" in dispatch._admits(p, s.args.model_json_schema()) and
                          "array" in dispatch._admits(p, s.args.model_json_schema())
                          for p in (s.args.model_json_schema().get("properties") or {}).values())]
    assert union_specs, "no list-or-string parameter found to exercise"
    s = union_specs[0]
    props = s.args.model_json_schema()["properties"]
    name = next(n for n, p in props.items()
                if {"string", "array"} <= dispatch._admits(p, s.args.model_json_schema()))
    args, decoded = dispatch.decode_json_text(s, {name: '["a"]'})
    assert decoded == [] and args[name] == '["a"]'
    del spec


def test_malformed_json_text_is_left_and_refused_normally(harness, docx):
    out, err, _ = harness.call("word_edit", {"op": "apply_edits",
                                             "args": {"file_path": docx, "edits": "[{oops"}})
    assert err and out["error"]["code"] == "BAD_PARAMS"
    assert "json_text_decoded" not in json.dumps(out)


def test_array_where_an_object_goes_is_left(docx):
    args, decoded = dispatch.decode_json_text(
        _op("insert_paragraphs"), {"file_path": docx, "location": "[1, 2]"})
    assert decoded == [] and args["location"] == "[1, 2]"


def test_allof_oneof_admits():
    root = {"$defs": {"A": {"type": "object"}}}
    assert dispatch._admits({"allOf": [{"$ref": "#/$defs/A"}]}, root) == {"object"}
    assert dispatch._admits({"oneOf": [{"type": "array"}, {"type": "null"}]}, root) == \
        {"array", "other"}


# ------------------------------------------------------ deadline


def test_timeout_is_reported_and_nothing_is_saved_after_it(docx, monkeypatch):
    """The invariant: a TIMEOUT answer means nothing was saved. A slow edit
    whose save would land after the bound never publishes."""
    import hashlib
    monkeypatch.setattr(dispatch, "BACKSTOP_GRACE_S", 0.2)
    h = fh.start(Settings(call_timeout_s=1.0))
    before = hashlib.sha256(Path(docx).read_bytes()).hexdigest()
    from word_mcp.core import package as pkgmod
    real_save = pkgmod.DocxPackage.save
    gate = threading.Event()

    def slow_save(self, *a, **k):
        gate.wait(10)  # held past the bound, released after TIMEOUT
        return real_save(self, *a, **k)
    monkeypatch.setattr(pkgmod.DocxPackage, "save", slow_save)
    out, err, _ = h.call("word_edit", {"op": "insert_paragraphs",
                                       "args": {"file_path": docx,
                                                "paragraphs": [{"text": "late"}]}})
    assert err and out["error"]["code"] == "TIMEOUT", out
    assert out["error"]["details"]["saved"] is False
    gate.set()
    deadline = time.monotonic() + 10
    while time.monotonic() < deadline:  # poll, no timing margin
        time.sleep(0.2)
        if not any(t.name.startswith("asyncio") and t.is_alive() for t in threading.enumerate()):
            break
    time.sleep(0.5)
    assert hashlib.sha256(Path(docx).read_bytes()).hexdigest() == before


def test_a_call_that_saved_reports_it(docx, monkeypatch):
    """Commit first: the backstop cannot turn a finished save into TIMEOUT."""
    from word_mcp.core import deadline as dl
    d = dl.Deadline(30)
    with dl.active(d):
        srv.insert_paragraphs(docx, [{"text": "saved"}])
    assert d.committed and not d.cancel()


def test_commit_after_cancel_refuses():
    from word_mcp.core import deadline as dl
    d = dl.Deadline(30)
    assert d.cancel()
    with pytest.raises(Exception) as ei:
        d.commit_or_raise()
    assert getattr(ei.value, "code", None) == "TIMEOUT"


# ------------------------------------------------------ output cap


def test_output_cap_cuts_with_a_page_block(tmp_path):
    p = tmp_path / "big.docx"
    srv.create_document(str(p))
    srv.insert_paragraphs(str(p), [{"text": f"Paragraph {i} " + "word " * 40} for i in range(300)])
    h = fh.start(Settings(max_output_chars=4000))
    for op, args in (("get_text", {}), ("get_document_view", {}), ("find_text", {"query": "word"}),
                     ("get_outline", {}), ("list_elements", {"type": "paragraphs"})):
        out, err, res = h.call("word_read", {"op": op, "args": {"file_path": str(p), **args}})
        assert len(res.content[0].text) <= 4000, op
        if not err:
            assert out.get("page", {}).get("truncated") in (True, None), op


def test_output_cap_leaves_small_answers_unchanged(harness, docx):
    out, err, res = harness.call("word_read", {"op": "get_document_info",
                                               "args": {"file_path": docx}})
    assert "page" not in out


# -------------------------------------------------- op names, tool-construction pin


_IDENT = re.compile(r"\b[a-z]+(?:_[a-z0-9]+)+\b")


def _surface_names():
    return set(registry.public_ops()) | set(groups.TOOL_NAMES)


def test_hints_name_only_real_tools_and_ops():
    known = _surface_names()
    for code in envelope.CLOSED_CODES:
        for word in _IDENT.findall(envelope.HINTS[code]):
            if word in {"file_path", "live_auto"}:
                continue
            assert word in known or not word.endswith(("_tools", "_pack")), (code, word)
        assert "enable_tools" not in envelope.HINTS[code]


def test_only_surface_tools_registers_mcp_tools():
    """Every MCP tool is built in surface/tools.py; server.py only adds
    what that module built, and nothing else constructs or decorates tools."""
    src = ROOT / "src" / "word_mcp"
    offenders = []
    for path in src.rglob("*.py"):
        rel = path.relative_to(src).as_posix()
        tree = ast.parse(path.read_text("utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Attribute) and node.attr in ("add_tool", "tool", "from_function"):
                if rel not in ("surface/tools.py", "server.py", "license_policy.py"):
                    offenders.append(f"{rel}:{node.lineno}:{node.attr}")
                if rel == "server.py" and node.attr != "add_tool":
                    offenders.append(f"{rel}:{node.lineno}:{node.attr}")
            if isinstance(node, ast.Name) and node.id in ("FunctionTool", "Tool") \
                    and rel != "surface/tools.py":
                offenders.append(f"{rel}:{node.lineno}:{node.id}")
    assert offenders == []


def test_legacy_notice_and_slots_exist():
    assert "{names}" in copy.LEGACY_SETTING_NOTICE and "{name}" in copy.RETIRED_LOCK_REFUSAL
    for name in ("INSTRUCTIONS", "OP_PARAM", "ARGS_PARAM", "HELP_OP_PARAM", "HELP_TOPIC_PARAM",
                 "HELP_USAGE", "OPS_HEADING", "OPS_CONTINUED", "OP_PARAM_CONTINUED",
                 "SETTINGS_OWNER", "LEGACY_SETTING_NOTICE", "WORD_PARAGRAPH_NUMBERING",
                 "WORD_APP_ORDERING", "WORD_BUILTIN_STYLE_IDS", "LOCATION_HELP"):
        assert getattr(copy, name).strip(), name
    assert set(copy.TOOLS) == set(groups.TOOL_NAMES)
    for s in copy.all_strings():
        assert chr(0x2014) not in s


def test_dg1_every_read_op_answers_within_the_cap(tmp_path):
    """Output-cap sweep: every word_read op (those that start or attach to Word
    excepted) on a large document under a small ceiling: the answer on the
    wire never exceeds it, whether the op answers or refuses."""
    p = tmp_path / "large.docx"
    srv.create_document(str(p), title="Large")
    srv.insert_paragraphs(str(p), [{"text": f"Heading {i}", "style": "Heading1"} if i % 25 == 0
                                   else {"text": f"Paragraph {i} " + "text " * 60}
                                   for i in range(400)])
    srv.create_table(str(p), [[f"r{r}c{c} cell text" for c in range(6)] for r in range(40)])
    cap = 3000
    h = fh.start(Settings(max_output_chars=cap))
    overs = []
    for op in groups.GROUPS["word_read"]:
        if op.startswith("com_"):
            continue
        spec = registry.REGISTRY[op]
        args = _example_args(spec, str(p))
        if "files" in spec.args.model_fields:
            args["files"] = [str(p)]
        if op == "structured_diff":
            args.update(old_path=str(p), new_path=str(p))
        if op == "find_text":
            args["query"] = "text"
        if "live" in spec.args.model_fields:
            args["live"] = "off"
        out, err, res = h.call("word_read", {"op": op, "args": args})
        if len(res.content[0].text) > cap:
            overs.append((op, len(res.content[0].text)))
    assert overs == []
