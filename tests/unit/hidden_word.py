"""A PRIVATE, HIDDEN Word for the family surface's live gates.

Never attaches to a user's Word. The instance is started with DispatchEx
(a new process, Visible stays False), holds documents only under the test's
own root, and the server's two ways of finding an open document are
confined to that root for the duration of the fixture (the harness
guard):

1. word_mcp.com.rot.iter_entries yields only monikers under the root;
2. win32com.client.GetActiveObject("Word.Application") returns the
   Application of a document under the root, or raises the com_error Word
   raises when nothing is running.

So a user's open documents are never seen and never bound. The process is
ended by Quit and then, only if it survives, by its own PID (the PID this
fixture started, checked by creation time), never by image name.

The server's live layer works only on a document a person can see (a
visible Word or one under the user's control, and the document's own window
visible: com/rot.py user_can_see). This fixture's Word stays hidden, so the
guard lets the live layer treat a Word THIS fixture started as seen: such a
Word carries TEST_CAPTION as its Application.Caption. Any other hidden Word,
another server's included, is still refused.
"""

from __future__ import annotations

import os
import time
from contextlib import contextmanager
from pathlib import Path


def word_available() -> bool:
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
        import winreg
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application")
        return True
    except Exception:
        return False


def _word_pids() -> set[int]:
    import subprocess
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True, stdin=subprocess.DEVNULL,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout
    pids = set()
    for line in out.splitlines():
        parts = [p.strip('"') for p in line.split('","')]
        if len(parts) > 1 and parts[1].isdigit():
            pids.add(int(parts[1]))
    return pids


#: The Application.Caption a HiddenWord sets: the guard's mark for a Word this
#: fixture started (never a server's or a user's Word).
TEST_CAPTION = "KS4W hidden test Word"


@contextmanager
def guard(root: str | os.PathLike):
    try:
        import pythoncom  # noqa: F401
    except ImportError:
        # No pywin32 (Linux CI): no Word can be reached, nothing to confine.
        yield
        return
    import pythoncom
    import pywintypes
    import win32com.client
    from word_mcp.com import rot as _rot

    root_low = os.path.normcase(os.path.abspath(str(root))).lower()
    orig_iter = _rot.iter_entries
    orig_gao = win32com.client.GetActiveObject

    def iter_entries(pc):
        for rot, moniker, name in orig_iter(pc):
            if os.path.normcase(name).lower().startswith(root_low):
                yield rot, moniker, name

    def get_active_object(progid, *a, **k):
        if str(progid).lower().startswith("word.application"):
            for rot, moniker, name in iter_entries(pythoncom):
                doc = _rot.bind_document(pythoncom, win32com.client, rot, moniker, name)
                if doc is not None:
                    return doc.Application
            raise pywintypes.com_error(-2147221021, "Operation unavailable", None, None)
        return orig_gao(progid, *a, **k)

    orig_seen = _rot.user_can_see

    def user_can_see(app, doc):
        try:
            if str(app.Caption) == TEST_CAPTION:
                return True
        except Exception:
            pass
        return orig_seen(app, doc)

    _rot.iter_entries = iter_entries
    win32com.client.GetActiveObject = get_active_object
    _rot.user_can_see = user_can_see
    try:
        yield
    finally:
        _rot.iter_entries = orig_iter
        win32com.client.GetActiveObject = orig_gao
        _rot.user_can_see = orig_seen


class HiddenWord:
    """One hidden Word process of our own, with documents opened in it."""

    def __init__(self):
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        before = _word_pids()
        self.app = win32com.client.DispatchEx("Word.Application")
        self.app.Visible = False
        self.app.DisplayAlerts = 0
        self.app.Caption = TEST_CAPTION  # the guard's mark (see the module docstring)
        deadline = time.monotonic() + 20
        self.pids: set[int] = set()
        while time.monotonic() < deadline and not self.pids:
            self.pids = _word_pids() - before
            time.sleep(0.2)
        self.docs = {}

    def open(self, path: str):
        doc = self.app.Documents.Open(str(path))
        self.docs[str(path)] = doc
        self._pin_pid(doc)
        return doc

    def _pin_pid(self, doc) -> None:
        """Narrow self.pids to the process that owns this instance's window:
        a before/after process diff also catches a Word that
        another program started at the same moment, and close() must never
        end that one."""
        try:
            import ctypes
            hwnd = int(doc.ActiveWindow.Hwnd)
            pid = ctypes.c_ulong()
            ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            if pid.value:
                self.pids = {pid.value}
        except Exception:
            pass

    def saved(self, path: str) -> bool:
        return bool(self.docs[str(path)].Saved)

    def close(self):
        import pythoncom
        try:
            for doc in list(self.docs.values()):
                try:
                    doc.Close(0)
                except Exception:
                    pass
            self.app.Quit(0)
        except Exception:
            pass
        self.app = None
        self.docs = {}
        deadline = time.monotonic() + 15
        while time.monotonic() < deadline and (self.pids & _word_pids()):
            time.sleep(0.25)
        survivors = self.pids & _word_pids()
        for pid in survivors:  # our own process only
            import subprocess
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True,
                           stdin=subprocess.DEVNULL,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        pythoncom.CoUninitialize()
        return survivors


def recovery_records_naming(*paths) -> list[dict]:
    """Word's recovery records (the DocumentRecovery key of its Resiliency settings) that name any of
    these files: a Word ended by its PID leaves one for each document it had
    open, and the next Word start offers those files as recovered."""
    from word_mcp.com import resiliency

    wanted = {os.path.normcase(os.path.abspath(str(p))) for p in paths}
    return [r for r in resiliency.recovery_records()
            if os.path.normcase(os.path.abspath(r["path"])) in wanted]


def drop_recovery_records(*paths) -> None:
    """Test hygiene: remove the recovery records that name this test's own
    files (path-scoped, whatever wrote them), so a failing run never leaves the
    machine's next Word start offering them as recovered."""
    import winreg

    for rec in recovery_records_naming(*paths):
        try:
            parent, _sep, leaf = rec["key"].rpartition("\\")
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, parent, 0,
                                winreg.KEY_SET_VALUE | winreg.KEY_QUERY_VALUE) as up:
                with winreg.OpenKey(up, leaf, 0, winreg.KEY_SET_VALUE) as k:
                    winreg.DeleteValue(k, rec["name"])
                winreg.DeleteKey(up, leaf)
        except OSError:
            pass


def make_doc(path: Path, paragraphs: list[str], headings: dict[int, str] | None = None) -> str:
    from word_mcp import server as srv
    srv.create_document(str(path), title=paragraphs[0])
    items = []
    for i, text in enumerate(paragraphs[1:], start=1):
        item = {"text": text}
        if headings and i in headings:
            item["style"] = headings[i]
        items.append(item)
    srv.insert_paragraphs(str(path), items)
    srv.get_document_view(str(path), stamp_anchors=True)
    return str(path)


def server_words_checked(monkeypatch, *, settle_s: float = 20.0):
    """Generator behind the no_word_left fixtures.

    Records each hidden Word the server under test starts, by the bridge's
    own acquisition reading. Afterwards it WAITS (up to settle_s) for those
    to exit; only one still running then is ended, by PID with its creation
    time checked, and the test fails. Two changes from the 2 s version:
    the wait is a poll, not a flat 2 s (Word took longer than that to exit
    on a loaded machine and failed tests that were right), and an
    acquisition that saw MORE than one new Word records none of them (on a
    machine where another program started Word at the same moment, the old
    fixture could have ended that program's Word)."""
    from word_mcp.com import bridge

    started: dict[int, int | None] = {}
    real = bridge._acquisition_token

    def recording(before, after):
        created = real(before, after)
        if created and len(created) == 1:
            for pid in created:
                started[pid] = bridge._creation_time(pid)
        return created

    monkeypatch.setattr(bridge, "_acquisition_token", recording)
    yield started

    def alive() -> set[int]:
        return {pid for pid, c in started.items()
                if c is not None and bridge._creation_time(pid) == c}

    end = time.monotonic() + settle_s
    left = alive()
    while left and time.monotonic() < end:
        time.sleep(0.25)
        left = alive()
    for pid in left:
        bridge._end_owned_word_at_exit({pid: started[pid]})
    assert not left, f"hidden Word still running {settle_s:.0f} s after the test: {sorted(left)}"


def heading_census(paths) -> list[dict]:
    """Word's own layout of each document, read in a private hidden Word of
    the test's own: the page count and, for every outline
    level 1 paragraph, the physical page it lands on and the page NUMBER
    shown there. The instance is quit, and only its own PID ended if it
    lingers; no other Word is touched."""
    import uuid

    import pythoncom
    import win32com.client
    import win32gui
    import win32process

    pythoncom.CoInitialize()
    before = _word_pids()
    app = win32com.client.DispatchEx("Word.Application")
    pid = None
    try:
        app.Visible = False
        app.DisplayAlerts = 0
        app.Caption = "ks4w-test-" + uuid.uuid4().hex[:8]
        hwnd = win32gui.FindWindow(None, app.Caption)
        if hwnd:
            pid = win32process.GetWindowThreadProcessId(hwnd)[1]
        if not pid:
            new = _word_pids() - before
            pid = new.pop() if len(new) == 1 else None
        out = []
        dummy = "ks4w-test-not-a-password"
        for path in paths:
            # positional: late-bound keywords do not survive (callargs.py)
            doc = app.Documents.Open(str(Path(path).resolve()), False, True, False, dummy, dummy)
            try:
                heads = []
                for i in range(1, doc.Paragraphs.Count + 1):
                    para = doc.Paragraphs(i)
                    if para.OutlineLevel == 1:
                        rng = para.Range
                        heads.append((rng.Text.strip()[:40], int(rng.Information(3)),
                                       str(rng.Information(1))))
                out.append({"pages": int(doc.ComputeStatistics(2)), "headings": heads})
            finally:
                doc.Close(0)
        return out
    finally:
        try:
            app.Quit(0)
        except Exception:
            pass
        app = None
        pythoncom.CoUninitialize()
        end = time.monotonic() + 15
        while pid and pid in _word_pids() and time.monotonic() < end:
            time.sleep(0.3)
        if pid and pid in _word_pids():
            import subprocess
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True,
                           stdin=subprocess.DEVNULL,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
