"""Regressions found when the family surface was checked against the product.

Two kinds of test live here:
- Tests that were red on the original surface: the product was wrong and the
  fix made them green.
- Gap guards (marked in the docstring): green on the original surface, but red
  under the mutant or the weakened product that the existing suite lets
  through. They are the regressions the existing tests should have carried.

Nothing here opens a visible Word. The output-guard test starts no Word at all
(the guard fires before any COM call); the stderr test uses the stdio launcher.
"""

from __future__ import annotations

import hashlib
import json
import os
import queue
import subprocess
import sys
import threading
import time
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp import envelope, registry
from word_mcp import server as srv
from word_mcp.settings import Settings
from word_mcp.surface import dispatch

ROOT = Path(__file__).resolve().parents[2]


@pytest.fixture
def docx(tmp_path):
    p = tmp_path / "v.docx"
    srv.create_document(str(p), title="Verify")
    srv.insert_paragraphs(str(p), [{"text": "Alpha paragraph."}, {"text": "Beta paragraph."}])
    srv.create_table(str(p), [["a", "b"], ["c", "d"]])
    return str(p)


def _wait_for_worker_threads(limit: float = 30.0) -> None:
    """Poll until no asyncio worker thread is alive (no timing margin, T6)."""
    end = time.monotonic() + limit
    while time.monotonic() < end:
        if not any(t.name.startswith("asyncio") and t.is_alive() for t in threading.enumerate()):
            return
        time.sleep(0.2)


# --------------------------------------------------------------------------
# "a TIMEOUT answer means nothing was saved" holds only for
# DocxPackage.save / copy_document / restore. Writers of NEW files write after
# the TIMEOUT answer: the output exists although the refusal says
# "nothing was saved" and details.saved is false.

def _slow(monkeypatch, target, attr, seconds=4.0):
    real = getattr(target, attr)

    def slow(*a, **k):
        time.sleep(seconds)
        return real(*a, **k)
    monkeypatch.setattr(target, attr, slow)


@pytest.mark.timeout(120)
@pytest.mark.parametrize("case", ["export_table", "create_document", "export_images",
                                  "anonymize_mapping"])
def test_f1_timeout_answer_means_no_new_file_was_written(case, docx, tmp_path, monkeypatch):
    monkeypatch.setattr(dispatch, "BACKSTOP_GRACE_S", 0.2)
    h = fh.start(Settings(call_timeout_s=1.0, max_call_timeout_s=1.0))
    if case == "export_table":
        from word_mcp.ops import dataio
        _slow(monkeypatch, dataio, "_table_grid_data")
        out = tmp_path / "t.csv"
        call = ("word_document", {"op": "export_table", "args": {
            "file_path": docx, "table_index": 0, "output_path": str(out)}})
    elif case == "create_document":
        import docx as _docx
        _slow(monkeypatch, _docx, "Document")
        out = tmp_path / "new.docx"
        call = ("word_document", {"op": "create_document", "args": {"file_path": str(out)}})
    elif case == "export_images":
        import base64
        png = tmp_path / "p.png"
        png.write_bytes(base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="))
        srv.insert_image(docx, str(png))
        from word_mcp.ops import media as _media
        _slow(monkeypatch, _media, "_image_size_px")
        outdir = tmp_path / "imgs"
        out = outdir
        call = ("word_media", {"op": "export_images", "args": {
            "file_path": docx, "output_dir": str(outdir)}})
    else:  # anonymize_mapping: the mapping JSON is written before the save commits
        from word_mcp.ops import anonymize as _an
        _slow(monkeypatch, _an, "_reference_section_span")
        out = tmp_path / "map.json"
        call = ("word_review", {"op": "anonymize_for_review", "args": {
            "file_path": docx, "author_names": ["Ann Alpha"], "mapping_path": str(out)}})
    payload, err, _ = h.call(*call)
    assert err and payload["error"]["code"] == "TIMEOUT", payload
    assert payload["error"]["details"]["saved"] is False
    _wait_for_worker_threads()
    exists = out.exists() and (not out.is_dir() or any(out.iterdir()))
    assert not exists, f"{case}: TIMEOUT said nothing was saved, but {out.name} was written"


# --------------------------------------------------------------------------
# GAP guard: the survivor "backstop raises TIMEOUT without
# cancelling" is NOT equivalent: a save that COMMITS before the bound and
# whose post-commit work runs past bound + grace is reported as TIMEOUT
# ("nothing was saved") by the mutant, although the file changed. Green on
# 8b8aae6; red under the mutant (the existing test_a_call_that_saved_reports_it
# never goes through run_bounded).

@pytest.mark.timeout(120)
def test_f2_a_committed_save_that_overruns_is_still_reported_as_saved(docx, monkeypatch):
    monkeypatch.setattr(dispatch, "BACKSTOP_GRACE_S", 0.2)
    from word_mcp.core import package as pkgmod
    real_save = pkgmod.DocxPackage.save

    def save_then_linger(self, *a, **k):
        out = real_save(self, *a, **k)  # commits well inside the bound
        time.sleep(3.0)                 # post-commit work past bound + grace
        return out
    monkeypatch.setattr(pkgmod.DocxPackage, "save", save_then_linger)
    before = hashlib.sha256(Path(docx).read_bytes()).hexdigest()
    h = fh.start(Settings(call_timeout_s=1.0, max_call_timeout_s=1.0))
    payload, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": docx, "paragraphs": [{"text": "committed"}]}})
    _wait_for_worker_threads()
    changed = hashlib.sha256(Path(docx).read_bytes()).hexdigest() != before
    assert changed
    assert not err, f"the file changed but the answer was a refusal: {payload}"


# --------------------------------------------------------------------------
# GAP guard: test_dg12_... asserts only "some refusal": with the
# outguard removed everywhere, 5 of its 6 cases stay green (existing-file
# checks, a missing password, a missing PDF and identical inputs refuse
# first). This asserts the GUARD's own refusal at each guarded site with
# arguments that would otherwise reach Word. Green on 8b8aae6; red with the
# guard removed. No Word is started: the guard fires first.

GUARD_SITES = [
    ("word_app", "com_save_document", lambda d, o, t: {"file_path": d, "password": "pw",
                                                       "output_path": t}),
    ("word_app", "com_multi_document", lambda d, o, t: {"action": "compare", "files": [d, o],
                                                        "output_path": t}),
    ("word_app", "com_multi_document", lambda d, o, t: {"action": "merge", "files": [d, o],
                                                        "output_path": t}),
    ("word_app", "com_multi_document", lambda d, o, t: {"action": "combine", "files": [d, o],
                                                        "output_path": t}),
    ("word_app", "com_export_pdf", lambda d, o, t: {"file_path": d, "pdf_path": t}),
]


@pytest.mark.parametrize("site", range(len(GUARD_SITES)))
def test_f3_the_outguard_itself_refuses_backup_slots(site, tmp_path, monkeypatch):
    from word_mcp.core import safesave
    from word_mcp.com import bridge

    def no_word(*a, **k):  # the guard must refuse before Word is ever asked
        raise AssertionError("Word was reached: the output guard did not fire")
    monkeypatch.setattr(bridge, "_word", no_word, raising=False)
    doc, other = tmp_path / "s.docx", tmp_path / "o.docx"
    srv.create_document(str(doc))
    srv.insert_paragraphs(str(doc), [{"text": "a"}])
    srv.insert_paragraphs(str(doc), [{"text": "b"}])
    srv.create_document(str(other))
    slots = sorted(safesave.slot_dir(str(doc)).glob("*.docx"))
    assert slots
    tool, op, mk = GUARD_SITES[site]
    h = fh.start()
    for target in slots:
        payload, err, _ = h.call(tool, {"op": op, "args": mk(str(doc), str(other), str(target))})
        assert err, payload
        assert "backup folder" in payload["error"]["message"], payload


# --------------------------------------------------------------------------
# An invalid path string (Windows filename syntax) is reported as
# INTERNAL_ERROR "... The arguments are not the cause.": the argument IS the
# cause. OSError from a caller path should refuse BAD_PARAMS (or NOT_FOUND).

@pytest.mark.skipif(os.name != "nt", reason="Windows filename syntax")
@pytest.mark.parametrize("op,tool,key", [("create_document", "word_document", "file_path"),
                                         ("export_table", "word_document", "output_path")])
def test_f4_invalid_path_syntax_is_not_an_internal_error(op, tool, key, docx, tmp_path):
    bad = str(tmp_path / 'bad"name<>.docx')
    args = {key: bad}
    if op == "export_table":
        args.update(file_path=docx, table_index=0)
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    assert err
    assert payload["error"]["code"] != "INTERNAL_ERROR", payload


# --------------------------------------------------------------------------
# NOT_FOUND for an unknown OP carries the document hint
# ("re-run get_document_view or get_outline ..."), which cannot help: the
# recovery is word_help. The surface design lists a NOT_FOUND (op) hint.

def test_f5_unknown_op_hint_points_at_help_not_the_document():
    payload, err, _ = fh.start().call("word_read", {"op": "no_such_op", "args": {}})
    assert err and payload["error"]["code"] == "NOT_FOUND"
    hint = payload["error"]["hint"]
    assert "get_document_view" not in hint and "word_help" in hint, hint


# --------------------------------------------------------------------------
# Release path: the README/site figure tests were moved behind
# KS4W_RELEASE_GATE=1 "which the release ship gate sets", but nothing in the
# repository sets it: publish.yml runs no tests, tests.yml never sets it, and
# build_editions.py never runs pytest. A release can ship with them red.

def test_f6_the_release_path_runs_the_public_copy_gate():
    hits = []
    for rel in (".github/workflows/publish.yml", ".github/workflows/tests.yml",
                "scripts/build_editions.py", "scripts/smoke_editions.py"):
        p = ROOT / rel
        if p.exists() and "KS4W_RELEASE_GATE" in p.read_text("utf-8"):
            hits.append(rel)
    assert hits, "no release-path file sets KS4W_RELEASE_GATE=1; the public_copy gate never runs"


# --------------------------------------------------------------------------
# The op sweep's STATE_REFUSALS_BY_OP accepts four BAD_PARAMS
# refusals as "resources the machine lacks". They are fixture choices: the
# repository already builds a synthetic Zotero database
# (test_zotero_stylefind._make_zotero_db), a legacy form-field document
# (test_business_bundle._FORM_XML), and anonymize writes the mapping
# deanonymize needs. With those fixtures all four ops succeed through the
# surface, so the allowlist only hides their success paths from the sweep.

def test_f7_the_four_allowlisted_ops_succeed_with_in_repo_fixtures(tmp_path):
    import test_business_bundle as tb
    import test_zotero_stylefind as tz
    from word_mcp.core.package import DocxPackage
    zdb = tz._make_zotero_db(str(tmp_path / "zotero.sqlite"))
    doc = tmp_path / "d.docx"
    srv.create_document(str(doc))
    srv.insert_paragraphs(str(doc), [{"text": "Beta paragraph."}])
    form = tmp_path / "form.docx"
    srv.create_document(str(form))
    pkg = DocxPackage(str(form))
    tb._append_body_xml(pkg, tb._FORM_XML)
    pkg.save(do_backup=False)
    h = fh.start()
    calls = [
        ("word_references", {"op": "search_zotero_library", "args": {"query": "vexley",
                                                                    "db_path": str(zdb)}}),
        ("word_references", {"op": "insert_zotero_citation", "args": {
            "file_path": str(doc), "item_keys": ["AAAA1111"], "db_path": str(zdb),
            "location": {"search": {"text": "Beta"}}}}),
        ("word_media", {"op": "set_form_fields", "args": {"file_path": str(form),
                                                          "values": {"applicant": "Jane"}}}),
        ("word_review", {"op": "anonymize_for_review", "args": {"file_path": str(doc),
                                                                "author_names": ["D Vexley"]}}),
        ("word_review", {"op": "deanonymize_document", "args": {"file_path": str(doc)}}),
    ]
    for (tool, call), (payload, err, _) in zip(calls, h.calls(calls)):
        assert not err, (call["op"], payload)
    import test_family_op_sweep as sweep
    assert sweep.STATE_REFUSALS_BY_OP == {}, (
        "the sweep can exercise these ops with in-repo fixtures; drop the allowlist")


# --------------------------------------------------------------------------
# get_server_info on Windows calls platform.platform(), whose
# WMI query (_wmi.exec_query, Python 3.12 platform._get_machine_win32 and the
# 3.12+/3.14 _win32_ver path) blocked a get_server_info for over 10 minutes
# on this machine (py-spy stack in the verification report). The call now
# answers TIMEOUT after 300 s instead of answering at all, and every later
# get_server_info repeats the blocked query (uname is only cached on
# success). get_server_info is a MUST_SUCCEED op and the bug-report path.

@pytest.mark.skipif(os.name != "nt", reason="the WMI path exists on Windows only")
@pytest.mark.timeout(120)
def test_f8_get_server_info_does_not_wait_on_wmi(monkeypatch):
    import platform
    if not hasattr(platform, "_wmi_query"):
        pytest.skip("this Python has no WMI query path")
    monkeypatch.setattr(dispatch, "BACKSTOP_GRACE_S", 0.2)
    release = threading.Event()

    def hung_wmi(*a, **k):  # what the stuck WMI provider did for 10+ minutes
        release.wait(30)
        raise OSError("wmi unavailable")
    monkeypatch.setattr(platform, "_wmi_query", hung_wmi)
    monkeypatch.setattr(platform, "_uname_cache", None, raising=False)
    # the harness joins its worker threads on exit, so the stand-in hang ends
    # by itself after 30 s; the call's own bound is 10 s
    timer = threading.Timer(30, release.set)
    timer.start()
    try:
        payload, err, _ = fh.start(Settings(call_timeout_s=10.0)).call(
            "word_read", {"op": "get_server_info", "args": {}})
    finally:
        release.set()
        timer.cancel()
    assert not err, payload


# --------------------------------------------------------------------------
# A call that times out leaves its thread running (E17: threads
# cannot be killed). Enough of them fill asyncio's default executor
# (min(32, cpu + 4) threads), and from then on EVERY call, however trivial,
# answers TIMEOUT: the server is unusable until the stuck threads end.

@pytest.mark.timeout(300)
def test_f9_stuck_calls_do_not_starve_every_later_call(docx, tmp_path, monkeypatch):
    monkeypatch.setattr(dispatch, "BACKSTOP_GRACE_S", 0.2)
    from word_mcp.core import package as pkgmod
    release = threading.Event()
    real_init = pkgmod.DocxPackage.__init__

    def init(self, path, *a, **k):
        if str(path).endswith("hang.docx"):
            release.wait(200)
        return real_init(self, path, *a, **k)
    monkeypatch.setattr(pkgmod.DocxPackage, "__init__", init)
    hang = tmp_path / "hang.docx"
    srv.create_document(str(hang))
    n = min(32, (os.cpu_count() or 1) + 4) + 2
    calls = [("word_read", {"op": "get_text", "args": {"file_path": str(hang)}})] * n
    calls.append(("word_read", {"op": "get_document_info", "args": {"file_path": docx}}))
    # the stuck calls are released well after the last call has been answered
    # (each call answers TIMEOUT at 1.2 s), so the harness can join its threads
    timer = threading.Timer(n * 1.5 + 30, release.set)
    timer.start()
    try:
        results = fh.start(Settings(call_timeout_s=1.0)).calls(calls)
        last_payload, last_err, _ = results[-1]
    finally:
        release.set()
        timer.cancel()
    assert not last_err, last_payload


# --------------------------------------------------------------------------
# Watch item: one malformed request before initialize makes
# the server (the mcp library's request validation) write a ~6 KB pydantic
# dump to stderr. A client that pipes stderr and does not drain it (the
# Windows pipe buffer is 4 KB) blocks the server on that write, and from then
# on nothing is answered, initialize included: the stderr symptom. When stderr is
# drained the server answers -32602 and then initializes normally. The stderr
# line for one bad message should stay small.

@pytest.mark.timeout(300)
def test_f10_one_bad_pre_initialize_request_writes_little_to_stderr(tmp_path):
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    err_path = tmp_path / "stderr.txt"
    with open(err_path, "wb") as err_file:
        proc = subprocess.Popen(fh.launch_cmd(), stdin=subprocess.PIPE, stdout=subprocess.PIPE,
                                stderr=err_file, env=fh._env(None), creationflags=flags)
        lines: queue.Queue = queue.Queue()
        threading.Thread(target=lambda: [lines.put(ln) for ln in iter(proc.stdout.readline, b"")],
                         daemon=True).start()

        def send(msg):
            proc.stdin.write((json.dumps(msg) + "\n").encode())
            proc.stdin.flush()
        try:
            send({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {
                "protocolVersion": "2025-06-18", "capabilities": {},
                "clientInfo": {"name": "verify", "version": "0"}}})
            end = time.monotonic() + 120
            while time.monotonic() < end:  # started and initialized
                try:
                    if json.loads(lines.get(timeout=1)).get("id") == 1:
                        break
                except queue.Empty:
                    continue
            time.sleep(1)
            before = err_path.stat().st_size
            send({"jsonrpc": "2.0", "id": 2, "method": "bogus/method", "params": {}})
            end = time.monotonic() + 60
            while time.monotonic() < end:
                try:
                    if json.loads(lines.get(timeout=1)).get("id") == 2:
                        break
                except queue.Empty:
                    continue
            time.sleep(1)
            grew = err_path.stat().st_size - before
        finally:
            proc.kill()
            proc.wait(20)
    assert grew <= 1024, f"one bad request wrote {grew} bytes to stderr"


# --------------------------------------------------------------------------
# Engine messages name ops that do not exist. The
# DOCUMENT_LOCKED message every file-mode op raises on a document open in
# Word says "com_save_open_document / com_close_open_document"; the op is
# com_save_document (save=True / close=True). The existing hint-table test reads
# only the hint table.

_NOT_OPS = {"com_serialization", "com_tools", "com_error", "com_operation", "live_lock",
            "live_ops", "live_session", "hint_tools"}  # result keys and module names


def test_fw1_engine_strings_name_only_real_ops():
    import ast
    import re
    ops = set(registry.public_ops())
    pat = re.compile(r"\b((?:com|live)_[a-z][a-z_]*[a-z])\b")
    bad = []
    src = ROOT / "src" / "word_mcp"
    for path in src.rglob("*.py"):
        tree = ast.parse(path.read_text("utf-8"))
        served = path.name == "server.py"  # only server.py docstrings are served
        docs = set() if served else {
            id(n.body[0].value) for n in ast.walk(tree)
            if isinstance(n, (ast.Module, ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef))
            and n.body and isinstance(n.body[0], ast.Expr)
            and isinstance(n.body[0].value, ast.Constant)}
        for node in ast.walk(tree):
            if id(node) in docs:
                continue
            if isinstance(node, ast.Constant) and isinstance(node.value, str):
                for name in pat.findall(node.value):
                    if name not in ops and name not in _NOT_OPS:
                        bad.append(f"{path.relative_to(src).as_posix()}:{node.lineno}: {name}")
    assert bad == [], bad


@pytest.mark.skipif(os.name != "nt", reason="exclusive share mode is a Windows lock")
def test_fw1_the_locked_document_refusal_names_a_real_op(docx):
    import re
    import win32file
    handle = win32file.CreateFile(docx, win32file.GENERIC_READ, 0, None,
                                  win32file.OPEN_EXISTING, 0, None)
    try:
        payload, err, _ = fh.start().call("word_read", {"op": "get_styles",
                                                        "args": {"file_path": docx}})
    finally:
        handle.Close()
    assert err and payload["error"]["code"] == "DOCUMENT_LOCKED", payload
    named = set(re.findall(r"\b((?:com|live)_[a-z_]+[a-z])\b", payload["error"]["message"]))
    assert named <= set(registry.public_ops()), named


# --------------------------------------------------------------------------
# envelope.HINTS = {**NEW_HINTS,
# **_SHIPPED_HINTS}: the shipped English wins over surface/copy.py, so the
# copy pass cannot reach the ten older codes, and those hints name ops with
# no tool (NOT_FOUND "get_document_view or get_outline", STALE_ANCHOR
# "com_save_document"). Over stdio a caller receives exactly these strings.

def test_fw2_a_copy_hint_overrides_the_shipped_hint(monkeypatch):
    import importlib
    from word_mcp.surface import copy as copy_mod
    monkeypatch.setitem(copy_mod.NEW_HINTS, "NOT_FOUND", "COPY-OVERRIDE")
    try:
        importlib.reload(envelope)
        got = envelope.HINTS["NOT_FOUND"]
    finally:
        monkeypatch.undo()
        importlib.reload(envelope)
    assert got == "COPY-OVERRIDE", got


def test_fw2_every_op_a_hint_names_comes_with_its_tool():
    import re
    from word_mcp.surface.groups import OP_GROUP
    bad = []
    for code, hint in envelope.HINTS.items():
        for op in set(re.findall(r"\b[a-z]+(?:_[a-z]+)+\b", hint)) & set(OP_GROUP):
            if OP_GROUP[op] not in hint:
                bad.append(f"{code}: {op} without {OP_GROUP[op]}")
    assert bad == [], bad


# --------------------------------------------------------------------------
# Ops that save through Word itself are outside the deadline's
# commit check: com_refresh_fields that overruns its bound answers TIMEOUT
# "nothing was saved" while the private Word goes on to Save() the caller's
# own document. Reproduced twice over stdio (verification report). Runs on a
# private hidden Word (DispatchEx, Visible False).

@pytest.mark.hidden_word
@pytest.mark.timeout(600)
def test_fw3_timeout_on_a_word_save_means_the_document_was_not_saved(tmp_path, monkeypatch):
    import hidden_word as hw
    if not hw.word_available():
        pytest.skip("Word not installed")
    from word_mcp.com import bridge
    monkeypatch.setattr(dispatch, "BACKSTOP_GRACE_S", 0.2)
    real_open = bridge._open

    def slow_open(*a, **k):  # Word is slow on a large document
        doc = real_open(*a, **k)
        time.sleep(8)
        return doc
    monkeypatch.setattr(bridge, "_open", slow_open)
    doc = tmp_path / "f.docx"
    srv.create_document(str(doc))
    srv.insert_paragraphs(str(doc), [{"text": "Alpha"}])
    srv.insert_field(str(doc), "DATE", location={"search": {"text": "Alpha"}})
    before = hashlib.sha256(doc.read_bytes()).hexdigest()
    with hw.guard(tmp_path):
        payload, err, _ = fh.start(Settings(call_timeout_s=1.0, max_call_timeout_s=1.0)).call(
            "word_app", {"op": "com_refresh_fields", "args": {"file_path": str(doc)}})
    _wait_for_worker_threads(120)
    assert err and payload["error"]["code"] == "TIMEOUT", payload
    assert hashlib.sha256(doc.read_bytes()).hexdigest() == before, (
        "TIMEOUT said nothing was saved, but Word saved the document afterwards")


# --------------------------------------------------------------------------
# The owner-test gate refuses AFTER writing: a refused
# `build_editions.py --owner-test` leaves the core wheel, the launcher wheel,
# the adapter wheel and the .mcpb in --output, indistinguishable from a
# passing build's output. A refused build should leave nothing shippable.

@pytest.mark.timeout(900)
def test_f11_a_refused_owner_test_build_leaves_nothing_shippable(tmp_path):
    from word_mcp.surface import copy as copy_mod
    if not any(copy_mod.SLOT in s for s in copy_mod.all_strings()):
        pytest.skip("copy slots are filled; the refusal case needs an unfilled slot")
    out = tmp_path / "out"
    res = subprocess.run(
        [sys.executable, "-X", "utf8", str(ROOT / "scripts" / "build_editions.py"),
         "--edition", "community", "--output", str(out), "--release-date", "2026-10-01",
         "--owner-test"],
        capture_output=True, text=True, stdin=subprocess.DEVNULL, cwd=ROOT,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    assert res.returncode != 0 and "owner-test ship gate refused" in (res.stderr + res.stdout)
    left = sorted(p.name for p in out.rglob("*") if p.suffix in (".whl", ".mcpb"))
    assert left == [], f"a refused build left shippable artifacts: {left}"
