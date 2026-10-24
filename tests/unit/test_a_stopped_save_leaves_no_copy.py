"""A save stopped before its new version took the document's place leaves nothing beside it.

Each save writes its new version beside the document under a name of its own
(<name>.<8 hex>.word-mcp-tmp) and then moves it in. A server ended after that
file was started and before the save's journal entry was in place (a client
that quits its servers, a crash, a shutdown) used to leave that copy of the
unconfirmed content visible beside the document for good, and an unfinished
entry (<id>.writing) in the journal: the put-back read only finished entries,
and no sweep matched the per-save name. The next change to the document, and
the next start of a server, now remove it, and the document stays the last
version a call reported saved. A new version that a running save is writing,
or that a cut-off swap still needs, is never removed. File tier, no Word.
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import time
import uuid
import zipfile
from pathlib import Path

import pytest

from word_mcp import server as srv
from word_mcp.core import safesave

TREE = str(Path(__file__).resolve().parents[2])

#: A child server that saves once and is ended at a chosen point inside that save.
CHILD = r'''
import os, sys
doc, where, tree = sys.argv[1:4]
sys.path[:0] = [os.path.join(tree, "tests", "unit"), os.path.join(tree, "tests"), os.path.join(tree, "src")]
import importlib.util
s = importlib.util.spec_from_file_location("_c", os.path.join(tree, "tests", "conftest.py"))
m = importlib.util.module_from_spec(s); s.loader.exec_module(m)
from word_mcp import server as srv
from word_mcp.core import safesave
import pathlib
if where == "writing_new_version":
    real_wb = pathlib.Path.write_bytes
    def dying_write(self, data):
        if self.name.endswith(".word-mcp-tmp"):
            real_wb(self, data[: len(data) // 2])
            os._exit(9)
        return real_wb(self, data)
    pathlib.Path.write_bytes = dying_write
elif where == "before_journal":
    safesave.replace_preserving = lambda *a, **k: os._exit(9)
else:  # between the journal entry's write and its rename
    real = os.replace
    def dying_replace(a, b, *x, **k):
        if str(a).endswith(".writing"):
            os._exit(9)
        return real(a, b, *x, **k)
    safesave.os.replace = dying_replace
srv.insert_paragraphs(doc, [{"text": "UNANSWERED"}], live="off")
'''

WHERE = [
    "writing_new_version",
    "before_journal",
    # The journal entry is the Windows swap's (replace_preserving writes it before ReplaceFileW);
    # off Windows a save is one atomic replace and has no entry to be stopped before.
    pytest.param("journal_rename", marks=pytest.mark.skipif(
        sys.platform != "win32", reason="the journal entry belongs to the Windows ReplaceFileW swap")),
]


@pytest.fixture(autouse=True)
def journal(tmp_path, monkeypatch):
    j = tmp_path / "journal"
    monkeypatch.setenv("KS4W_SAVE_JOURNAL_DIR", str(j))
    monkeypatch.setattr(safesave, "RECOVERY_ALLOWED", True)
    return j


def _doc(tmp_path, name="Report.docx"):
    folder = tmp_path / "docs"
    folder.mkdir(exist_ok=True)
    p = folder / name
    srv.create_document(str(p), title="R")
    srv.insert_paragraphs(str(p), [{"text": "ANSWERED"}], live="off")
    return p


def _marks(p):
    with zipfile.ZipFile(p) as z:
        x = z.read("word/document.xml").decode("utf8")
    return [v for v in ("ANSWERED", "UNANSWERED", "NEXT") if v in x]


def _temps(folder):
    return sorted(n for n in os.listdir(folder) if n.endswith(".word-mcp-tmp"))


def _journal_files(journal):
    return sorted(os.listdir(journal)) if journal.exists() else []


def _stop_a_save(p, where):
    child = p.parent.parent / f"child_{uuid.uuid4().hex[:6]}.py"
    child.write_text(CHILD, encoding="utf8")
    r = subprocess.run([sys.executable, "-X", "utf8", str(child), str(p), where, TREE],
                       capture_output=True, text=True, timeout=180, stdin=subprocess.DEVNULL,
                       env=dict(os.environ, PYTHONDONTWRITEBYTECODE="1"))
    assert r.returncode == 9, (r.returncode, r.stderr[-2000:])
    assert _temps(p.parent), "the setup did not leave the stopped save's new version"
    assert _marks(p) == ["ANSWERED"], "the stopped save changed the document"


@pytest.mark.parametrize("where", WHERE)
def test_the_next_change_removes_what_a_stopped_save_left(tmp_path, journal, where):
    p = _doc(tmp_path)
    _stop_a_save(p, where)
    srv.insert_paragraphs(str(p), [{"text": "NEXT"}], live="off")
    assert _temps(p.parent) == [], "the stopped save's new version is still beside the document"
    assert _journal_files(journal) == [], "the journal still holds the stopped save's records"
    assert _marks(p) == ["ANSWERED", "NEXT"]


@pytest.mark.parametrize("where", WHERE)
def test_the_next_start_removes_what_a_stopped_save_left(tmp_path, journal, where):
    p = _doc(tmp_path)
    _stop_a_save(p, where)
    safesave.recover_interrupted_saves()  # what a server runs once when it starts
    assert _temps(p.parent) == [], "the next start left the stopped save's new version"
    assert _journal_files(journal) == []
    assert _marks(p) == ["ANSWERED"]


def _sleeper():
    return subprocess.Popen([sys.executable, "-c", "import time; time.sleep(120)"],
                            stdin=subprocess.DEVNULL, creationflags=0x08000000 if sys.platform == "win32" else 0)


def _mark_for(journal, doc, new, pid):
    journal.mkdir(parents=True, exist_ok=True)
    record = {"doc": str(doc), "new": str(new), "pid": pid, "token": f"{pid}-other",
              "pid_created": safesave._process_create_time(pid), "host": safesave._local_host(),
              "time": time.time()}
    mark = journal / f"{uuid.uuid4().hex}.pending"
    mark.write_text(json.dumps(record), encoding="utf-8")
    return mark


def test_a_new_version_another_running_server_is_writing_is_never_removed(tmp_path, journal):
    p = _doc(tmp_path)
    new = p.parent / f"{p.name}.0a1b2c3d.word-mcp-tmp"
    shutil.copy(p, new)
    other = _sleeper()
    try:
        mark = _mark_for(journal, p, new, other.pid)
        with safesave.write_lock(p):
            pass
        assert new.exists() and mark.exists(), "a running server's new version was removed"
        assert safesave.recover_interrupted_saves() == [] and new.exists()
    finally:
        other.kill()
        other.wait(30)
    with safesave.write_lock(p):  # its server has ended: the next hold removes it
        pass
    assert not new.exists() and not mark.exists()


def test_only_this_documents_own_new_versions_are_removed(tmp_path, journal):
    p = _doc(tmp_path)
    keep = [p.parent / n for n in ("Report.docx.notes.word-mcp-tmp", "Other.docx.0a1b2c3d.word-mcp-tmp",
                                   "Report.docx.0a1b2c3d.word-mcp-tmp.bak", "Report.docx.0A1B2C3D9.word-mcp-tmp",
                                   f"Report{safesave.KEPT_SUFFIX}.docx")]
    for f in keep:
        shutil.copy(p, f)
    stray = [p.parent / f"{p.name}.0a1b2c3d.word-mcp-tmp", p.parent / f"{p.name}.word-mcp-tmp"]
    for f in stray:
        shutil.copy(p, f)
    srv.insert_paragraphs(str(p), [{"text": "NEXT"}], live="off")
    assert [f.name for f in stray if f.exists()] == []
    assert [f.name for f in keep if not f.exists()] == []
    assert _marks(p) == ["ANSWERED", "NEXT"]


def test_a_new_version_a_cut_off_swap_needs_is_kept_until_the_document_is_back(tmp_path, journal):
    """A save cut off between ReplaceFileW's two moves, with no journal entry (an earlier
    version of the server): its new version is the evidence the put-back reads, so nothing
    removes it while the document is aside; once the document is back it goes."""
    p = _doc(tmp_path)
    aside = p.parent / f"{safesave._swap_prefix(p.name)}{uuid.uuid4().hex}.tmp"
    new = p.parent / f"{p.name}.0a1b2c3d.word-mcp-tmp"
    shutil.copy(p, new)
    os.rename(p, aside)
    with safesave.write_lock(p):
        pass
    assert p.exists() and _marks(p) == ["ANSWERED"], "the document was not put back"
    assert not aside.exists() and not new.exists()


def test_a_save_that_works_leaves_no_record(tmp_path, journal):
    p = _doc(tmp_path)
    out = tmp_path / "docs" / "Copy.docx"
    srv.copy_document(str(p), str(out))
    srv.insert_paragraphs(str(out), [{"text": "NEXT"}], live="off")
    assert _temps(p.parent) == [] and _journal_files(journal) == []
