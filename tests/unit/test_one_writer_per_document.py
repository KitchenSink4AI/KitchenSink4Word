"""One document has one writer at a time inside a server, whatever the path's spelling.

Parallel tool calls of one client run on threads of one server. The write lock's in-process key
used to come from realpath, which keeps the extended-length form of a path when the file goes
missing between its two looks, as it does for an instant while a save swaps it. A thread that
got that form took a second mutex, found the document's lockfile carrying its own process's token
and took it over as a leftover: two saves wrote at once, through one shared temporary name, and
an edit answered ok was missing from the document. File tier, no Word.
"""
from __future__ import annotations

import os
import threading
import time

import pytest

from word_mcp import server as srv
from word_mcp.core import safesave


def _doc(tmp_path):
    p = tmp_path / "t.docx"
    srv.create_document(str(p))
    srv.insert_paragraphs(str(p), [{"text": "seed"}])
    return p


def test_the_lock_key_does_not_depend_on_the_files_state(tmp_path):
    p = _doc(tmp_path)
    plain = str(p)
    prefixed = "\\\\?\\" + os.path.abspath(plain)
    key = safesave.lock_key(plain)
    assert safesave.lock_key(prefixed) == key
    if os.path.normcase("A") != "A":  # an upper-case spelling names the same file only where paths ignore case
        assert safesave.lock_key(plain.upper()) == key
    aside = p.with_name("aside.tmp")
    os.rename(p, aside)  # the instant a save has the file aside
    try:
        assert safesave.lock_key(plain) == key
        assert safesave.lock_key(prefixed) == key
    finally:
        os.rename(aside, p)


def test_two_spellings_of_one_file_share_one_write_lock(tmp_path):
    p = _doc(tmp_path)
    plain = str(p)
    prefixed = "\\\\?\\" + os.path.abspath(plain)
    entered = threading.Event()
    marks = {}

    def holder():
        with safesave.write_lock(prefixed):
            entered.set()
            time.sleep(0.8)
            marks["a_out"] = time.monotonic()

    t = threading.Thread(target=holder, daemon=True)
    t.start()
    assert entered.wait(10)
    with safesave.write_lock(plain):
        marks["b_in"] = time.monotonic()
    t.join(10)
    assert marks["b_in"] >= marks["a_out"], "a second holder entered while the first was inside"


def test_a_lockfile_held_by_another_hold_here_is_waited_for_not_adopted(tmp_path, monkeypatch):
    """Even if two keys ever named one lockfile, the second outermost hold waits for the first
    instead of taking the lockfile over as a leftover."""
    p = _doc(tmp_path)
    real_key = safesave.lock_key
    monkeypatch.setattr(safesave, "lock_key",
                        lambda path: real_key(path) + ("|b" if "B" in threading.current_thread().name else ""))
    entered = threading.Event()
    marks = {}

    def a():
        with safesave.write_lock(str(p)):
            entered.set()
            time.sleep(0.8)
            marks["a_out"] = time.monotonic()

    def b():
        with safesave.write_lock(str(p)):
            marks["b_in"] = time.monotonic()

    ta = threading.Thread(target=a, name="A", daemon=True)
    ta.start()
    assert entered.wait(10)
    tb = threading.Thread(target=b, name="B", daemon=True)
    tb.start()
    ta.join(10)
    tb.join(10)
    assert marks["b_in"] >= marks["a_out"], "the second hold adopted a lockfile held in this process"


def test_each_save_writes_its_new_version_under_a_name_of_its_own(tmp_path):
    p = tmp_path / "R.docx"
    a, b = safesave.save_temp_path(p), safesave.save_temp_path(p)
    assert a != b
    assert safesave.is_save_temp_of("R.docx", a.name) and safesave.is_save_temp_of("R.docx", b.name)
    assert safesave.is_save_temp_of("R.docx", "R.docx.word-mcp-tmp")  # the earlier fixed name
    assert not safesave.is_save_temp_of("R.docx", "S.docx.0a1b2c3d.word-mcp-tmp")


@pytest.mark.parametrize("rep", range(5))
def test_parallel_edits_of_one_document_are_all_kept(tmp_path, rep):
    p = _doc(tmp_path)
    ok, errors = [], []

    def ins(i):
        try:
            srv.insert_paragraphs(str(p), [{"text": f"parallel insert {i}"}], live="off")
            ok.append(f"parallel insert {i}")
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{type(exc).__name__}: {exc}")

    def fmt(_i):
        try:
            srv.format_text(str(p), {"bold": True}, find="seed", occurrence=1, live="off")
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{type(exc).__name__}: {exc}")

    ts = [threading.Thread(target=ins, args=(i,)) for i in range(6)]
    ts += [threading.Thread(target=fmt, args=(i,)) for i in range(6)]
    for t in ts:
        t.start()
    for t in ts:
        t.join()
    texts = [x["text"] for x in srv.get_text(str(p), live="off")]
    lost = [s for s in ok if s not in texts]
    raw = [e for e in errors if e.startswith(("PermissionError", "FileNotFoundError", "OSError"))]
    assert not lost and not raw, f"answered ok but missing: {lost}; raw errors: {raw}"
