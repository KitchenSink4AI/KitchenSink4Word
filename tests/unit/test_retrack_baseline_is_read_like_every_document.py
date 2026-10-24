"""retrack_changes reads its baseline the way every reader reads a document.

The baseline was checked with a bare os.path.isfile: it was the one reader
that neither waited out another save's swap instant (the path is missing for
a few milliseconds while a new version takes its place) nor said where a
baseline was that a cut-off save had left aside, and it answered "no
baseline file" about a path outside the allowed folders that existed. It now
checks the folder first, waits out a swap and names the file a cut-off save
left. Reading the baseline never moves it. File tier, no Word.
"""
from __future__ import annotations

import os
import sys
import threading
import time
import uuid

import pytest

from word_mcp import server as srv
from word_mcp.core import safesave
from word_mcp.core.errors import DocumentNotFound, SaveInterrupted
from word_mcp.core.sandbox import SandboxViolation


#: The interrupted save is the Windows swap's (core/safesave.replace_preserving moves the old
#: version aside and the new one in with ReplaceFileW); off Windows a save is one atomic replace
#: and has no instant in which it can be cut off.
windows_swap = pytest.mark.skipif(sys.platform != "win32",
                                  reason="the interrupted save is the Windows ReplaceFileW swap")


@pytest.fixture(autouse=True)
def journal(tmp_path, monkeypatch):
    monkeypatch.setenv("KS4W_SAVE_JOURNAL_DIR", str(tmp_path / "journal"))
    monkeypatch.setattr(safesave, "RECOVERY_ALLOWED", True)


def _pair(tmp_path):
    folder = tmp_path / "docs"
    folder.mkdir(exist_ok=True)
    base, cur = folder / "Submitted.docx", folder / "Revised.docx"
    srv.create_document(str(base), title="R")
    srv.insert_paragraphs(str(base), [{"text": "The model forecasts growth in the sample."}],
                          live="off")
    srv.copy_document(str(base), str(cur))
    srv.search_and_replace(str(cur), [{"find": "forecasts", "replace": "predicts"}], track=False)
    return base, cur


def test_a_baseline_mid_swap_is_waited_for(tmp_path):
    base, cur = _pair(tmp_path)
    started = threading.Event()

    def in_flight():
        with safesave.write_lock(base):
            aside = base.parent / f"{safesave._swap_prefix(base.name)}{uuid.uuid4().hex}.tmp"
            os.rename(base, aside)
            started.set()
            time.sleep(0.4)
            os.rename(aside, base)

    t = threading.Thread(target=in_flight, daemon=True)
    t.start()
    assert started.wait(10)
    out = srv.retrack_changes(str(cur), str(base))
    t.join(10)
    assert out["marked"]["changes"] >= 1, out


@windows_swap
def test_a_baseline_a_cut_off_save_left_aside_is_named_and_not_moved(tmp_path, monkeypatch):
    base, cur = _pair(tmp_path)
    real_rwr = safesave.replace_with_retry

    def rfw(src, dst, backup=None):
        if backup:
            os.rename(dst, backup)
        return 1177

    def rwr(src, dst):
        if os.path.basename(src).startswith(".ks4w-replaced"):
            raise PermissionError(5, "Access is denied")
        return real_rwr(src, dst)

    with monkeypatch.context() as m:
        m.setattr(safesave, "_replace_file_w_error", rfw)
        m.setattr(safesave, "replace_with_retry", rwr)
        with pytest.raises(SaveInterrupted):
            srv.insert_paragraphs(str(base), [{"text": "late"}], live="off")
    aside = [f.name for f in base.parent.iterdir() if f.name.startswith(".ks4w-replaced-")]
    assert len(aside) == 1 and not base.exists()
    with pytest.raises(DocumentNotFound) as caught:
        srv.retrack_changes(str(cur), str(base))
    assert aside[0] in str(caught.value) and "baseline" in str(caught.value)
    assert not base.exists(), "reading the baseline moved it back"


def test_a_baseline_outside_the_allowed_folders_is_refused_whether_or_not_it_exists(
        tmp_path, monkeypatch):
    base, cur = _pair(tmp_path)
    outside = tmp_path / "elsewhere"
    outside.mkdir()
    there = outside / "There.docx"
    srv.copy_document(str(base), str(there))
    monkeypatch.setenv("KS4W_ALLOWED_ROOTS", str(base.parent))
    said = []
    for baseline in (there, outside / "Missing.docx"):
        with pytest.raises(SandboxViolation) as caught:
            srv.retrack_changes(str(cur), str(baseline))
        said.append(str(caught.value).replace(str(baseline), "<baseline>"))
    assert said[0] == said[1], said
