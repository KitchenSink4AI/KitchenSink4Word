"""The deadline's guarantee holds at EVERY final write site, not only the
safe save.

The guarantee is "a TIMEOUT answer means nothing was saved, and a call that
saved always reports it". Writers of new files and Word's own saves once
published after TIMEOUT. Each site now commits the call's deadline
immediately before its first change on disk (core/deadline.py
commit_or_raise), and the COM worker thread inherits the caller's deadline.

1. A static census: every call in src/word_mcp that writes a file (write_text,
   write_bytes, python-docx save, Word's Save / SaveAs2 / Close with save,
   shutil copies, open for writing, json.dump) either follows a
   commit_or_raise call in the same function, or is listed in SITE_EXEMPT
   with the reason it is not a caller-visible publish. A new writer that
   does neither fails here.
2. The deadline's own contract: commits are idempotent, a live edit never
   starts after cancel and one that started is named in the TIMEOUT, a
   committed call's wait is bounded and never answered "nothing was saved".
3. The COM worker thread runs under the caller's deadline.
"""

from __future__ import annotations

import ast
import asyncio
import threading
import time
from pathlib import Path

import pytest

from word_mcp.core import deadline
from word_mcp.core.deadline import Deadline
from word_mcp.surface import dispatch

SRC = Path(__file__).resolve().parents[2] / "src" / "word_mcp"

#: Attribute calls that write a file.
WRITE_ATTRS = {"write_text", "write_bytes", "SaveAs2", "Save", "copy2", "copyfile", "copy",
               "copytree", "move", "dump"}

#: Attribute calls that DELETE or replace a file: a purge
#: that deletes the user's backups after TIMEOUT breaks "nothing was saved"
#: as surely as a late write. os.remove / os.unlink / os.rmdir / os.replace /
#: os.rename count only on the os module; unlink and rmtree anywhere.
DELETE_ATTRS = {"unlink", "rmtree"}
OS_DELETE_ATTRS = {"remove", "unlink", "rmdir", "replace", "rename", "removedirs"}

#: (module path, function) -> why its writes are not a caller-visible publish
#: that the deadline must gate. Every entry is a temp, lock, cache or backup
#: file, or a write that happens only AFTER the call already committed.
SITE_EXEMPT = {
    ("core/package.py", "_write_and_swap"): "the .word-mcp-tmp payload is written before the "
                                            "commit and removed when the commit refuses; the "
                                            "replace follows the commit",
    ("core/safesave.py", "slot_dir"): "the backup folder's breadcrumb file, written during a "
                                      "rotation that follows the commit",
    ("core/safesave.py", "_link_or_copy"): "backup slot rotation, reached only after the commit",
    ("core/safesave.py", "_publish_lockfile"): "the per-file write lock, not an output",
    ("com/xproc.py", "_publish_lockfile"): "the cross-process live lock file, not an output",
    ("core/lockrelease.py", "break_stale"): "removes a dead holder's lock file (the per-file "
                                            "write lock or the cross-process live lock), one "
                                            "breaker at a time, not user data",
    ("core/lockrelease.py", "break_guard"): "removes the guard file it made beside a lock file "
                                            "while a stale one is broken, not user data",
    ("core/lockrelease.py", "unlink_once"): "removes our own advisory lockfile (the per-file "
                                            "write lock or the cross-process live lock) on "
                                            "release, not user data",
    ("core/safesave.py", "replace_with_retry"): "the atomic replace helper; every caller "
                                                "(DocxPackage.save, copy_document, restore, slot "
                                                "placement) commits before calling it",
    ("core/safesave.py", "_place_onto_slot"): "backup slot placement (its temp link cleanup), "
                                              "reached only after the commit",
    ("core/update_check.py", "*"): "the update-check cache in the user's cache folder",
    ("core/update_flow.py", "_state_lock"): "removes the update notice's own advisory lock "
                                            "file in the server's cache folder, not a document",
    ("core/update_flow.py", "_run_bundle"): "saves the downloaded update bundle in the server's "
                                            "cache folder (temp file, then replace) and hands it "
                                            "to the OS; never a document write",
    ("server.py", "_disk_snapshot_pkg"): "a server-made temp snapshot, deleted in the same call",
    ("ops/zoterolib.py", "_open_db"): "a temp copy of the Zotero database, never an output",
    ("com/live_ops.py", "_saved_layout"): "a server-made temp copy of the saved file, read and "
                                          "deleted in the same call, never an output",
    ("ops/backups.py", "restore_backup"): "the restore's temp copy inside the slot folder; the "
                                          "commit precedes its placement onto the document",
    ("com/bridge.py", "combine_documents"): "removes the private copy of the revised file "
                                             "that Word combined (the user's files are never "
                                             "written); cleanup, never an output",
    ("com/bridge.py", "_drain_on_exit"): "removes the temp .ks4w-merge-* work folder of a merge "
                                         "the exit drain ended; server-exit cleanup "
                                         "of a server-made temp folder, never a caller output",
    ("core/safesave.py", "_write_zone_identifier"): "restores the Mark of the Web onto the file "
                                                    "DocxPackage.save just replaced; "
                                                    "reached only after that save's commit",
    ("core/safesave.py", "_journal_open"): "writes the saves-in-progress journal entry before a "
                                           "swap, bookkeeping in the server's own folder, not "
                                           "an output",
    ("core/safesave.py", "_journal_close"): "removes a settled journal entry, not an output",
    ("core/safesave.py", "temp_mark_open"): "writes a save's pending mark in the server's own "
                                            "journal folder before the payload, not an output",
    ("core/safesave.py", "temp_mark_close"): "removes the save's own pending mark when the save "
                                             "ends, not an output",
    ("core/safesave.py", "_remove_quietly"): "recovery removes a stopped save's own temporary "
                                             "files and staged links, never a document",
    ("core/safesave.py", "_land_staged"): "recovery lands a stopped save's staged backup on its "
                                          "slot, only while the slot is unchanged",
    ("core/safesave.py", "_retire_aside"): "recovery renames an old version a save left aside to "
                                           "a visible kept name, never over anything",
    ("core/safesave.py", "_replace_by_hand"): "the save's own by-hand replace (its caller "
                                              "committed): puts the file's other named streams "
                                              "back onto it",
    ("core/safesave.py", "abort"): "removes a refused save's staged backup links in the slot "
                                   "folder; the slots stay as they were",
    ("com/bridge.py", "_sweep_stale_staged"): "removes this server's own private copies that "
                                              "an operation which never finished left beside a "
                                              "file, after two hours; never a user's file",
    ("com/bridge.py", "_work_copy"): "writes the byte copy Word opens beside the file, a private "
                                     "temp that _writing removes; the file is replaced only after "
                                     "Word's job committed",
    ("core/safesave.py", "replace_preserving"): "removes the old file's backup name after the "
                                                "in-place swap that DocxPackage.save makes after "
                                                "its commit; the prev slot keeps those bytes",
}


def _write_calls(func: ast.AST):
    """Every place in func that writes a file, called directly or handed to a
    helper (_args.call(doc.SaveAs2, ...), _retry_word_call(doc.Save),
    _with_retry(shutil.copy2, ...))."""
    for node in ast.walk(func):
        if isinstance(node, ast.Attribute):
            name = node.attr
            if name == "save":
                # DocxPackage.save commits itself; python-docx Document.save
                # (create_document) does not.
                if isinstance(node.value, ast.Name) and node.value.id == "doc":
                    yield node, "Document.save"
            elif name in ("copy", "move", "copytree", "dump"):
                if ast.unparse(node.value) in ("shutil", "json"):
                    yield node, name
            elif name in WRITE_ATTRS or name in DELETE_ATTRS:
                yield node, name
            elif name in OS_DELETE_ATTRS and ast.unparse(node.value) in ("os", "_os"):
                yield node, f"os.{name}"
        elif isinstance(node, ast.Call):
            f = node.func
            if isinstance(f, ast.Attribute) and f.attr == "Close":
                plain_discard = node.args and all(
                    isinstance(a, (ast.Name, ast.Attribute)) and ast.unparse(a).endswith(
                        "DO_NOT_SAVE") for a in node.args)
                if not plain_discard:
                    yield node, "Close"  # closing with a save (or a choice of one)
            elif isinstance(f, ast.Name) and f.id == "open" and len(node.args) >= 2:
                mode = node.args[1]
                if isinstance(mode, ast.Constant) and isinstance(mode.value, str)                         and any(c in mode.value for c in "wax"):
                    yield node, f"open({mode.value!r})"


def _commits_before(func: ast.AST, line: int) -> bool:
    for node in ast.walk(func):
        if isinstance(node, ast.Call) and node.lineno < line:
            name = ast.unparse(node.func)
            if name.endswith("commit_or_raise"):
                return True
    return False


def _functions(tree: ast.AST):
    """Each function with its OWN write calls (a nested def is its own
    function; a lambda belongs to the function it is written in)."""
    for node in ast.walk(tree):
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            nested: set[int] = set()
            for sub in ast.walk(node):
                if sub is not node and isinstance(sub, (ast.FunctionDef, ast.AsyncFunctionDef)):
                    nested.update(id(n) for n in ast.walk(sub))
            yield node, [(c, k) for c, k in _write_calls(node) if id(c) not in nested]


def test_every_final_write_site_commits_the_deadline_first():
    ungated, stale = [], set(SITE_EXEMPT)
    for path in sorted(SRC.rglob("*.py")):
        rel = path.relative_to(SRC).as_posix()
        tree = ast.parse(path.read_text("utf-8"))
        for func, calls in _functions(tree):
            for call, kind in calls:
                key = (rel, func.name)
                if key in SITE_EXEMPT or (rel, "*") in SITE_EXEMPT:
                    stale.discard(key)
                    stale.discard((rel, "*"))
                    continue
                if not _commits_before(func, call.lineno):
                    ungated.append(f"{rel}:{call.lineno} {func.name}: {kind}")
    assert ungated == [], (
        "these sites write a file with no commit_or_raise before them in the same function; "
        "commit first (core/deadline.py) or add a reasoned SITE_EXEMPT entry:\n"
        + "\n".join(ungated))
    assert stale == set(), f"SITE_EXEMPT names sites that no longer write: {sorted(stale)}"


def test_the_census_finds_the_known_write_sites():
    """The scan is not vacuous: it sees each known write site, Word's own
    saves among them."""
    seen = set()
    for path in sorted(SRC.rglob("*.py")):
        rel = path.relative_to(SRC).as_posix()
        for func, calls in _functions(ast.parse(path.read_text("utf-8"))):
            if calls:
                seen.add((rel, func.name))
    for site in [("server.py", "_create_new_document"), ("ops/dataio.py", "export_table"),
                 ("ops/dataio.py", "extract_images"), ("ops/anonymize.py", "anonymize_for_review"),
                 ("com/bridge.py", "_refresh_fields_in_word"),
                 ("com/bridge.py", "_export_pdf_in_word"),
                 ("com/bridge.py", "save_open_document"), ("com/bridge.py", "close_open_document"),
                 ("com/bridge.py", "_encrypt_in_word"), ("com/bridge.py", "_writing"),
                 ("com/convert.py", "import_pdf"),
                 ("ops/backups.py", "create_snapshot"),
                 ("ops/dataio.py", "split_document")]:
        assert site in seen, site


# ------------------------------------------------------------ the contract


def test_a_commit_is_idempotent_even_past_the_bound():
    d = Deadline(0.2)
    assert d.try_commit()
    time.sleep(0.3)
    assert d.try_commit(), "a committed call is past its point of no return"
    assert not d.cancel()


def test_a_cancelled_deadline_refuses_every_commit():
    d = Deadline(30)
    assert d.cancel()
    assert not d.try_commit()
    with deadline.active(d), pytest.raises(Exception) as info:
        deadline.commit_or_raise("the export")
    assert info.value.code == "TIMEOUT" and info.value.details["saved"] is False


def test_a_live_edit_never_starts_after_cancel():
    d = Deadline(30)
    d.cancel()
    with deadline.active(d), pytest.raises(Exception) as info:
        deadline.start_live_edit()
    assert info.value.code == "TIMEOUT"
    assert "open_document_edit_started" not in info.value.details


def test_a_timeout_after_a_live_edit_started_says_the_open_document_may_change():
    d = Deadline(30)
    with deadline.active(d):
        deadline.start_live_edit()
    assert d.cancel()
    err = d.timeout_error()
    assert err.details == {"bound_s": 30, "saved": False, "open_document_edit_started": True}
    assert "document open in Word" in err.message and "unsaved" in err.message


def test_a_committed_call_that_never_finishes_is_not_told_nothing_was_saved(monkeypatch):
    monkeypatch.setattr(dispatch, "BACKSTOP_GRACE_S", 0.1)
    monkeypatch.setattr(deadline, "MIN_POST_COMMIT_WAIT_S", 0.5)
    release = threading.Event()
    d = Deadline(0.3)

    def work():
        with deadline.active(d):
            deadline.commit_or_raise("the save")
        release.wait(20)  # Word hung inside its own Save
        return {"saved": True}

    async def go():
        return await dispatch.run_bounded(work, d)
    try:
        with pytest.raises(Exception) as info:
            asyncio.run(go())
    finally:
        release.set()
    assert info.value.code == "TIMEOUT"
    assert info.value.details["saved"] is None
    assert "nothing was saved" not in info.value.message
    assert "check the file" in info.value.message


def test_the_com_worker_thread_runs_under_the_callers_deadline():
    from word_mcp.com import bridge
    d = Deadline(30)
    with deadline.active(d):
        seen = bridge._run_bounded("probe", 10, lambda: deadline.current())
    assert seen is d


def test_a_live_session_that_mutates_asks_the_deadline_before_editing():
    tree = ast.parse((SRC / "com" / "live.py").read_text("utf-8"))
    fn = next(n for n in ast.walk(tree) if isinstance(n, ast.FunctionDef)
              and n.name == "live_session")
    calls = [ast.unparse(n.func) for n in ast.walk(fn) if isinstance(n, ast.Call)]
    assert "_deadline.start_live_edit" in calls


# ----------------------------------------------------- worker threads


def test_calls_do_not_run_on_the_default_executor():
    """Each call gets its own daemon thread: a stuck call can never
    hold a pool slot another call waits for."""
    names = []

    async def go():
        d = Deadline(10)
        return await dispatch.run_bounded(lambda: names.append(
            (threading.current_thread().name, threading.current_thread().daemon)) or 1, d)
    assert asyncio.run(go()) == 1
    name, daemon = names[0]
    assert name.startswith(dispatch.WORKER_PREFIX) and daemon


# ------------------------------------------- the OS line never calls platform


def test_get_server_info_os_line_never_calls_platform_on_windows(monkeypatch):
    import platform
    import sys
    from word_mcp import server as srv
    if sys.platform != "win32":
        pytest.skip("the WMI path exists on Windows only")

    def boom(*a, **k):
        raise AssertionError("platform reached: WMI may hang here")
    for name in ("platform", "uname", "win32_ver", "machine", "release", "version", "node"):
        monkeypatch.setattr(platform, name, boom)
    line = srv._os_line()
    assert line.startswith("Windows-") and line.count("-") >= 2


# ------------------------------------------------------------- exit drain


def test_the_exit_drain_waits_for_a_com_worker_to_finish(monkeypatch):
    """A COM call that answered TIMEOUT keeps its worker inside Word; the
    server's exit waits for it so it can close its document and Quit."""
    from word_mcp.com import bridge
    monkeypatch.setattr(bridge, "TIMEOUT_GRACE_SECONDS", 0.1)
    finished, gate = threading.Event(), threading.Event()

    def slow():  # still inside "Word" until the test lets it go (no timing margin)
        gate.wait(20)
        time.sleep(0.5)
        finished.set()
        return 1
    with pytest.raises(Exception):  # the caller gave up (WordBlocked)
        bridge._run_bounded("probe_exit", 0.2, slow)
    gate.set()
    report = bridge._drain_on_exit(30)
    assert finished.is_set(), "the exit did not wait for the COM worker"
    assert report["still_running"] == 0 and report["waited_for"] >= 1


def test_the_exit_drain_is_bounded_and_ends_nothing(monkeypatch):
    """A worker that never finishes does not hold the exit past the bound;
    it is reported with the Word PIDs recorded for it, and nothing is ended
    (the module's no-force-end rule)."""
    from word_mcp.com import bridge
    monkeypatch.setattr(bridge, "TIMEOUT_GRACE_SECONDS", 0.1)
    release = threading.Event()

    def stuck():
        bridge._INVISIBLE_PIDS[threading.get_ident()] = {424242}
        release.wait(30)
        bridge._INVISIBLE_PIDS.pop(threading.get_ident(), None)
    try:
        with pytest.raises(Exception):
            bridge._run_bounded("probe_stuck", 0.2, stuck)
        t0 = time.monotonic()
        report = bridge._drain_on_exit(0.5)
        assert time.monotonic() - t0 < 5
        assert report["still_running"] == 1 and report["word_pids"] == [424242]
        assert "424242" in bridge._LIFECYCLE_NOTES[-1] and "not ended" in bridge._LIFECYCLE_NOTES[-1]
    finally:
        release.set()


def test_server_main_drains_com_workers_after_the_transport_closes():
    tree = ast.parse((SRC / "server.py").read_text("utf-8"))
    main = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "main")
    tries = [n for n in ast.walk(main) if isinstance(n, ast.Try) and n.finalbody]
    assert any("_drain_com_workers" in ast.unparse(t.finalbody) and
               "mcp.run" in ast.unparse(t.body) for t in tries)
