"""Word's crash record must never stop the server's hidden Word.

When a Word stops while it is opening a file, Word keeps a record naming
that file, and the next Word to open it asks first ("The last time you
opened '<file>', it caused a serious error. Do you still want to open it?").
DisplayAlerts does not suppress that question, so it blocked the hidden
Word until its timeout and could show on the user's desktop. The server's
own timeout path made such records: it ends its hidden Word by PID, and a
Word ended mid-open leaves the record.

Now every hidden-Word route refuses a recorded file before Word starts, and
after the server ends its own Word it removes the records that ending caused
(the crash records and the recovery record Word keeps for each open
document), and nothing else. A Word the server leaves running for the user
(it shows a document the user can see, or holds one the server never opened)
is never ended, and none of its records is touched. Most tests here read and write a scratch registry key of
their own (com/resiliency.py's OFFICE_ROOT is pointed at it); the one test
that needs Word runs the server on a private desktop (private_desktop.py)."""

from __future__ import annotations

import contextlib
import json
import os
import sys
import textwrap
import threading
import uuid
import zipfile
from pathlib import Path

import pytest

import family_harness as fh
import hidden_word as hw
from word_mcp import server as srv
from word_mcp.com import bridge, convert, resiliency
from word_mcp.core.errors import CrashRecorded

windows_only = pytest.mark.skipif(sys.platform != "win32", reason="Word's records live in the Windows registry")


# ---------------------------------------------------------------- the layouts

def _disabled_record(path: str, kind: int = 2) -> bytes:
    """A DisabledItems value as Word 16 writes it (measured)."""
    text = (path.lower() + "\0").encode("utf-16-le")
    return (kind.to_bytes(4, "little") + len(text).to_bytes(4, "little")
            + (4).to_bytes(4, "little") + text + b"\0" * 4)


def _startup_record(path: str, pid: int = 30216) -> bytes:
    """A StartupItems value as Word 16 writes it while an open runs: a
    24-byte header (an id, Word's PID, 6, 1, a FILETIME), the length, then
    the same record DisabledItems gets. The PID at header bytes 4-7 is what
    the cleanup attributes ownership by."""
    inner = _disabled_record(path)
    header = (bytes.fromhex("6e2c3600") + pid.to_bytes(4, "little") + (6).to_bytes(4, "little")
              + (1).to_bytes(4, "little") + bytes.fromhex("079f6d62515edd01"))
    return header + len(inner).to_bytes(4, "little") + inner


def _recovery_record(path: str, pid: int) -> bytes:
    """A DocumentRecovery value as Word 16 writes it when Documents.Open
    returns (measured): DWORD 4, the writing Word's PID, the path's length
    in characters with its NUL, the path in UTF-16, then the file name and
    other fields."""
    text = (path + "\0").encode("utf-16-le")
    name = (os.path.basename(path) + "\0").encode("utf-16-le")
    return ((4).to_bytes(4, "little") + pid.to_bytes(4, "little")
            + (len(path) + 1).to_bytes(4, "little") + text + name + b"\0" * 64)


def test_a_recovery_record_names_its_document_and_its_writer():
    p = r"C:\Docs\Report.docx"
    assert resiliency.recovery_path(_recovery_record(p, 17840)) == p
    assert resiliency.recovery_pid(_recovery_record(p, 17840)) == 17840
    assert resiliency.recovery_path(_disabled_record(p)) is None
    assert resiliency.recovery_pid(b"") is None


def test_both_record_layouts_name_their_document():
    p = r"C:\Docs\Report.docx"
    assert resiliency.document_path(_disabled_record(p)) == p.lower()
    assert resiliency.document_path(_startup_record(p)) == p.lower()


def test_only_a_startup_record_carries_a_writer_pid():
    p = r"C:\Docs\Report.docx"
    assert resiliency.startup_pid(_startup_record(p, pid=4242)) == 4242
    assert resiliency.startup_pid(_disabled_record(p)) is None  # DisabledItems has no PID
    assert resiliency.startup_pid(b"") is None


def test_an_add_in_record_and_noise_name_no_document():
    assert resiliency.document_path(_disabled_record(r"c:\addins\x.dll", kind=1)) is None
    assert resiliency.document_path(b"\x02\x00\x00\x00\xff\xff\x00\x00") is None
    assert resiliency.document_path(b"") is None
    assert resiliency.document_path("not bytes") is None


# ------------------------------------------------------- a scratch registry

@pytest.fixture
def office(monkeypatch):
    """resiliency pointed at HKCU\\Software\\KS4WTests\\<id>\\Office, with
    Word 16's two keys; the whole tree is removed afterwards."""
    if sys.platform != "win32":
        pytest.skip("Word's records live in the Windows registry")
    import winreg

    top = rf"Software\KS4WTests\{uuid.uuid4().hex[:12]}"
    root = top + r"\Office"
    monkeypatch.setattr(resiliency, "OFFICE_ROOT", root)

    class Office:
        def key(self, kind, version="16.0"):
            return rf"{root}\{version}\Word\Resiliency\{kind}"

        def plant(self, kind, name, blob, version="16.0"):
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, self.key(kind, version)) as k:
                winreg.SetValueEx(k, name, 0, winreg.REG_BINARY, blob)

        def plant_recovery(self, sub, blob, version="16.0"):
            self.plant(rf"DocumentRecovery\{sub}", sub, blob, version)

        def recovery(self, version="16.0"):
            """The recovery subkeys (by name) that still hold a value."""
            out = set()
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                    self.key("DocumentRecovery", version)) as k:
                    i = 0
                    while True:
                        try:
                            sub = winreg.EnumKey(k, i)
                        except OSError:
                            break
                        i += 1
                        if self.names(rf"DocumentRecovery\{sub}", version):
                            out.add(sub)
            except OSError:
                pass
            return out

        def names(self, kind, version="16.0"):
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, self.key(kind, version)) as k:
                    out, i = set(), 0
                    while True:
                        try:
                            out.add(winreg.EnumValue(k, i)[0])
                        except OSError:
                            return out
                        i += 1
            except OSError:
                return set()

    o = Office()
    for kind in resiliency.KINDS:
        winreg.CreateKey(winreg.HKEY_CURRENT_USER, o.key(kind)).Close()
    yield o

    def drop(path):
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path) as k:
                subs = []
                i = 0
                while True:
                    try:
                        subs.append(winreg.EnumKey(k, i))
                    except OSError:
                        break
                    i += 1
            for s in subs:
                drop(path + "\\" + s)
            winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path)
        except OSError:
            pass

    drop(top)
    with contextlib.suppress(OSError):
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, r"Software\KS4WTests")


@windows_only
def test_records_are_found_by_path_in_either_key_and_any_office_version(office, tmp_path):
    a, b, c = (tmp_path / n for n in ("a.docx", "b.docx", "c.docx"))
    office.plant("DisabledItems", "A1", _disabled_record(str(a)))
    office.plant("StartupItems", "b,1", _startup_record(str(b)))
    office.plant("DisabledItems", "C1", _disabled_record(str(c)), version="15.0")
    office.plant("DisabledItems", "ADDIN", _disabled_record(str(a), kind=1))
    assert [r["name"] for r in resiliency.naming(a)] == ["A1"]  # the add-in record is not a document
    assert [r["kind"] for r in resiliency.naming(str(b).upper())] == ["StartupItems"]
    assert [r["name"] for r in resiliency.naming(str(c).replace("\\", "/"))] == ["C1"]
    assert resiliency.naming(tmp_path / "other.docx") == []


@windows_only
def test_cleanup_removes_only_records_our_ended_word_wrote(office, tmp_path):
    """The cleanup removes a StartupItems value only when its
    writer PID is one the server ended, and a DisabledItems value only when
    it is the promotion of such a StartupItems value for the same path. A
    foreign same-file PID record, an ownerless DisabledItems record and a
    pre-existing record all survive."""
    handed, other = tmp_path / "handed.docx", tmp_path / "other.docx"
    office.plant("DisabledItems", "OLD", _disabled_record(str(handed)))  # the user's own, from before
    office.plant("DisabledItems", "ADDIN", _disabled_record(r"c:\addins\x.dll", kind=1))
    before = resiliency.snapshot()
    office.plant("StartupItems", "ours", _startup_record(str(handed), pid=5000))   # our ended Word
    office.plant("StartupItems", "theirs", _startup_record(str(handed), pid=6000))  # another Word, same file
    office.plant("DisabledItems", "NEW", _disabled_record(str(handed)))  # the promotion of ours
    office.plant("DisabledItems", "OTHER", _disabled_record(str(other)))  # not this call's file
    removed, owned = resiliency.remove_owned([str(handed)], before, {5000})
    assert sorted(r["name"] for r in removed) == ["NEW", "ours"]
    # theirs (foreign PID), OTHER (another file), OLD/ADDIN (pre-existing) all stay.
    assert office.names("StartupItems") == {"theirs"}
    assert office.names("DisabledItems") == {"OLD", "ADDIN", "OTHER"}
    assert resiliency.remove_owned([str(handed)], None, {5000})[0] == []  # no baseline: touch nothing
    assert resiliency.remove_owned([str(handed)], before, set())[0] == []  # nothing ended: touch nothing


@windows_only
def test_cleanup_removes_only_the_recovery_records_our_ended_word_wrote(office, tmp_path):
    """Word keeps a recovery record for every document it has open; a Word ended
    by its PID leaves it, and the next Word start offers the file as recovered.
    Only the records our ended Word wrote for the files it was handed go."""
    handed, other = tmp_path / "handed.docx", tmp_path / "other.docx"
    office.plant_recovery("OLDREC01", _recovery_record(str(handed), 5000))  # before the call
    before = resiliency.snapshot()
    office.plant_recovery("OURS0001", _recovery_record(str(handed), 5000))
    office.plant_recovery("THEIRS01", _recovery_record(str(handed), 6000))  # the user's Word
    office.plant_recovery("OTHER001", _recovery_record(str(other), 5000))   # not handed
    removed, _owned = resiliency.remove_owned([str(handed)], before, {5000})
    assert [r["kind"] for r in removed] == ["DocumentRecovery"]
    assert office.recovery() == {"OLDREC01", "THEIRS01", "OTHER001"}
    assert resiliency.remove_owned([str(handed)], before, set())[0] == []


@windows_only
def test_an_ownerless_disabled_record_is_never_removed_without_a_startup_owner(office, tmp_path):
    """A DisabledItems record (no PID) naming a handed file, with no owned
    StartupItems behind it, is left alone: it could be the user's own."""
    handed = tmp_path / "handed.docx"
    before = resiliency.snapshot()
    office.plant("DisabledItems", "LONE", _disabled_record(str(handed)))
    removed, owned = resiliency.remove_owned([str(handed)], before, {5000})
    assert removed == []
    assert office.names("DisabledItems") == {"LONE"}


@windows_only
def test_an_unreadable_baseline_makes_the_snapshot_untrustworthy(office, tmp_path, monkeypatch):
    """A key that exists but cannot be read makes snapshot
    return None, so no cleanup treats a later-readable record as new."""
    import winreg
    real_open = winreg.OpenKey

    def deny(root, path, *a, **k):
        if path.endswith(r"\StartupItems"):
            raise PermissionError(5, "Access is denied")
        return real_open(root, path, *a, **k)

    monkeypatch.setattr(winreg, "OpenKey", deny)
    assert resiliency.snapshot() is None


# --------------------------------------- every route refuses before Word starts

class WordWouldStart(AssertionError):
    pass


@pytest.fixture
def no_word(monkeypatch):
    @contextlib.contextmanager
    def guard(*_a, **_k):
        raise WordWouldStart("a hidden Word was about to start")
        yield  # pragma: no cover
    monkeypatch.setattr(bridge, "_word", guard)
    monkeypatch.setattr(convert, "_word", guard)
    monkeypatch.setattr(bridge, "_open_in_running_word", lambda p: False, raising=False)


def _plain(path: Path) -> Path:
    srv.create_document(str(path))
    srv.insert_paragraphs(str(path), [{"text": "Body text."}])
    return path


ROUTES = {
    "validate_opens_clean": lambda f, o: bridge.validate_opens_clean(str(f)),
    "export_pdf": lambda f, o: bridge.export_pdf(str(f), str(o / "x.pdf")),
    "refresh_fields": lambda f, o: bridge.refresh_fields(str(f)),
    "readability_statistics": lambda f, o: bridge.readability_statistics(str(f)),
    "proofing_errors": lambda f, o: bridge.proofing_errors(str(f)),
    "compare_documents": lambda f, o: bridge.compare_documents(str(o / "plain.docx"), str(f), str(o / "c.docx")),
    "combine_documents": lambda f, o: bridge.combine_documents(str(f), str(o / "plain.docx"), str(o / "k.docx")),
    "merge_documents": lambda f, o: bridge.merge_documents([str(o / "plain.docx"), str(f)], str(o / "m.docx")),
    "save_with_password": lambda f, o: bridge.save_with_password(str(f), str(o / "p.docx"), password="x"),
}


@windows_only
@pytest.mark.parametrize("kind", ["DisabledItems", "StartupItems"])
@pytest.mark.parametrize("route", sorted(ROUTES))
def test_a_recorded_file_is_refused_before_word_starts_on_every_route(route, kind, office, tmp_path, no_word):
    _plain(tmp_path / "plain.docx")
    f = _plain(tmp_path / "flagged.docx")
    blob = _disabled_record(str(f)) if kind == "DisabledItems" else _startup_record(str(f))
    office.plant(kind, "R1", blob)
    with pytest.raises(CrashRecorded) as exc:
        ROUTES[route](f, tmp_path)
    msg = str(exc.value)
    assert "flagged.docx" in msg and "answer Yes" in msg, msg
    assert not (tmp_path / "m.docx").exists()  # the merge wrote nothing
    assert office.names(kind) == {"R1"}  # a refusal never touches the record


@windows_only
def test_a_merge_whose_output_path_is_recorded_is_refused_before_anything_is_written(office, tmp_path, no_word):
    a, b = _plain(tmp_path / "a.docx"), _plain(tmp_path / "b.docx")
    out = tmp_path / "merged.docx"
    office.plant("DisabledItems", "R1", _disabled_record(str(out)))
    with pytest.raises(CrashRecorded):
        bridge.merge_documents([str(a), str(b)], str(out))
    assert not out.exists()


@windows_only
def test_a_recorded_pdf_is_refused_before_word_starts(office, tmp_path, no_word):
    pdf = tmp_path / "scan.pdf"
    pdf.write_bytes(b"%PDF-1.7\n1 0 obj << /Type /Catalog >> endobj\ntrailer\n<< /Root 1 0 R >>\n%%EOF\n")
    office.plant("DisabledItems", "R1", _disabled_record(str(pdf)))
    with pytest.raises(CrashRecorded):
        convert.import_pdf(str(pdf), str(tmp_path / "out.docx"))


@windows_only
def test_the_surface_answers_unsupported_content_with_the_remedy(office, tmp_path, no_word):
    f = _plain(tmp_path / "flagged.docx")
    office.plant("DisabledItems", "R1", _disabled_record(str(f)))
    payload, is_error, _ = fh.start().call("word_app", {"op": "com_export_pdf",
                                                        "args": {"file_path": str(f)}})
    assert is_error and payload["error"]["code"] == "UNSUPPORTED_CONTENT", payload
    assert "answer Yes" in payload["error"]["message"]


@windows_only
def test_the_open_itself_refuses_a_recorded_path(office, tmp_path):
    """The backstop: the one place every hidden-Word open passes checks too,
    so a record that appears after the route's check still never reaches
    Word's Documents.Open."""
    f = _plain(tmp_path / "late.docx")
    office.plant("DisabledItems", "R1", _disabled_record(str(f)))

    class App:
        class Documents:
            @staticmethod
            def Open(*a, **k):  # noqa: N802 (Word's name)
                raise AssertionError("Word was handed a recorded file")

    with pytest.raises(CrashRecorded):
        bridge._open(App(), f, read_only=True)


# ------------------------- ending its own Word, the server removes what that left

@windows_only
def test_a_timeout_cancellation_removes_the_records_its_ended_word_left(office, tmp_path, monkeypatch):
    """_cancel_hung_call with the Word ending simulated: the records naming
    the files that call handed to Word, and new since it began, go; the
    user's own earlier record and other files' records stay."""
    from word_mcp.core import deadline as _deadline

    handed, other = tmp_path / "handed.docx", tmp_path / "other.docx"
    office.plant("DisabledItems", "OLD", _disabled_record(str(handed)))
    tid = 424242
    bridge._HANDED_TO_WORD[tid] = {str(handed.resolve())}
    bridge._RECORDS_BEFORE[tid] = resiliency.snapshot()
    bridge._OWNED_JOURNAL[tid] = {999999: 1}

    def ended(journal, handed_paths=None):
        # what Word leaves when it is ended mid-open: its StartupItems record
        # and its recovery record carry the ended PID; OTHER names a different
        # file and THEIRS is another Word's record of the same file.
        assert handed_paths == frozenset({str(handed.resolve())})
        office.plant("StartupItems", "n,6", _startup_record(str(handed), pid=999999))
        office.plant("DisabledItems", "OTHER", _disabled_record(str(other)))
        office.plant_recovery("ENDED001", _recovery_record(str(handed), 999999))
        office.plant_recovery("THEIRS01", _recovery_record(str(handed), 4242))
        return {"ended": [999999], "left": []}

    monkeypatch.setattr(bridge, "_end_owned_word_at_exit", ended)
    monkeypatch.setattr(bridge._serial, "record_outcome_override", lambda *a, **k: None)
    done = threading.Event()
    done.set()
    try:
        out = bridge._cancel_hung_call("com_export_pdf", tid, _deadline.Deadline(None), done)
    finally:
        for d in (bridge._HANDED_TO_WORD, bridge._RECORDS_BEFORE, bridge._OWNED_JOURNAL,
                  bridge._INVISIBLE_PIDS):
            d.pop(tid, None)
        bridge._CANCELLED_TIDS.discard(tid)
        bridge._CANCELLING.discard(tid)
    assert out == [999999]
    assert office.names("StartupItems") == set()
    assert office.names("DisabledItems") == {"OLD", "OTHER"}
    assert office.recovery() == {"THEIRS01"}


@windows_only
def test_the_exit_drain_removes_the_records_its_ended_word_left(office, tmp_path, monkeypatch):
    handed = tmp_path / "stuck.docx"
    release = threading.Event()
    worker = threading.Thread(target=release.wait, daemon=True)
    worker.start()
    tid = worker.ident
    bridge._HANDED_TO_WORD[tid] = {str(handed.resolve())}
    bridge._RECORDS_BEFORE[tid] = resiliency.snapshot()
    bridge._OWNED_JOURNAL[tid] = {999998: 1}
    with bridge._COM_WORKERS_LOCK:
        bridge._COM_WORKERS.add(worker)

    def ended(journal, handed_paths=None):
        assert handed_paths == frozenset({str(handed.resolve())})
        office.plant("StartupItems", "s,1", _startup_record(str(handed), pid=999998))
        office.plant_recovery("ENDED002", _recovery_record(str(handed), 999998))
        return {"ended": [999998], "left": []}

    monkeypatch.setattr(bridge, "_end_owned_word_at_exit", ended)
    try:
        report = bridge._drain_on_exit(0.2)
    finally:
        release.set()
        worker.join(5)
        with bridge._COM_WORKERS_LOCK:
            bridge._COM_WORKERS.discard(worker)
        for d in (bridge._HANDED_TO_WORD, bridge._RECORDS_BEFORE, bridge._OWNED_JOURNAL):
            d.pop(tid, None)
    assert report["ended"] == [999998]
    assert office.names("StartupItems") == set()
    assert office.recovery() == set()


def _left_for_the_user(office, handed, pid):
    """What the user's own use of the server's Word leaves: its open records
    carry that Word's PID, and the end reports the Word as the user's."""
    def end(journal, handed_paths=None):
        office.plant("StartupItems", "u,1", _startup_record(str(handed), pid=pid))
        office.plant_recovery("USERS001", _recovery_record(str(handed), pid))
        return {"ended": [], "left": [{"pid": pid, "why": "it shows a document the user can "
                                       "see (user_doc.docx)", "user": True}]}
    return end


@windows_only
def test_a_timeout_never_touches_the_records_of_a_word_left_for_the_user(office, tmp_path, monkeypatch):
    from word_mcp.core import deadline as _deadline

    handed = tmp_path / "handed.docx"
    tid = 424243
    bridge._HANDED_TO_WORD[tid] = {str(handed.resolve())}
    bridge._RECORDS_BEFORE[tid] = resiliency.snapshot()
    bridge._OWNED_JOURNAL[tid] = {999997: 1}
    monkeypatch.setattr(bridge, "_end_owned_word_at_exit", _left_for_the_user(office, handed, 999997))
    removed = []
    real = bridge._clear_crash_records
    monkeypatch.setattr(bridge, "_clear_crash_records",
                        lambda *a, **k: removed.append(a) or real(*a, **k))
    done = threading.Event()
    done.set()
    try:
        out = bridge._cancel_hung_call("com_export_pdf", tid, _deadline.Deadline(None), done)
        kept = bridge._KEPT_FOR_USER.get(tid)
    finally:
        for d in (bridge._HANDED_TO_WORD, bridge._RECORDS_BEFORE, bridge._OWNED_JOURNAL,
                  bridge._INVISIBLE_PIDS, bridge._KEPT_FOR_USER):
            d.pop(tid, None)
        bridge._CANCELLED_TIDS.discard(tid)
        bridge._CANCELLING.discard(tid)
    assert out == [] and kept and "user can see" in kept["why"]
    assert removed == [], "the cleanup ran for a Word left for the user"
    assert office.names("StartupItems") == {"u,1"} and office.recovery() == {"USERS001"}


@windows_only
def test_the_exit_drain_never_touches_the_records_of_a_word_left_for_the_user(office, tmp_path, monkeypatch):
    handed = tmp_path / "stuck.docx"
    release = threading.Event()
    worker = threading.Thread(target=release.wait, daemon=True)
    worker.start()
    tid = worker.ident
    bridge._HANDED_TO_WORD[tid] = {str(handed.resolve())}
    bridge._RECORDS_BEFORE[tid] = resiliency.snapshot()
    bridge._OWNED_JOURNAL[tid] = {999996: 1}
    with bridge._COM_WORKERS_LOCK:
        bridge._COM_WORKERS.add(worker)
    monkeypatch.setattr(bridge, "_end_owned_word_at_exit", _left_for_the_user(office, handed, 999996))
    removed = []
    real = bridge._clear_crash_records
    monkeypatch.setattr(bridge, "_clear_crash_records",
                        lambda *a, **k: removed.append(a) or real(*a, **k))
    try:
        report = bridge._drain_on_exit(0.2)
    finally:
        release.set()
        worker.join(5)
        with bridge._COM_WORKERS_LOCK:
            bridge._COM_WORKERS.discard(worker)
        for d in (bridge._HANDED_TO_WORD, bridge._RECORDS_BEFORE, bridge._OWNED_JOURNAL):
            d.pop(tid, None)
    assert report["ended"] == [] and [x["pid"] for x in report["left"]] == [999996]
    assert removed == [], "the cleanup ran for a Word left for the user"
    assert office.names("StartupItems") == {"u,1"} and office.recovery() == {"USERS001"}


def test_the_cancelled_answer_no_longer_calls_a_plain_retry_safe():
    """The old APP_BLOCKED said "it is safe to retry", which invited
    a retry straight into the same dialog."""
    import inspect

    src = inspect.getsource(bridge._run_bounded)
    assert "it is safe to retry; for a" not in src
    assert "The same dialog would stop a retry" in src


# --------------------------------------------------- the real thing, in Word

CHILD = textwrap.dedent(r"""
    import json, os, sys, threading, time
    tree, f, out = sys.argv[1:4]
    sys.path[:0] = [os.path.join(tree, "src"), os.path.join(tree, "tests"),
                    os.path.join(tree, "tests", "unit")]
    import conftest  # the Community policy, as the suite installs it
    import family_harness as fh, hidden_word as hw, private_desktop as pd
    from word_mcp.com import bridge, resiliency
    started = {}
    real = bridge._acquisition_token
    def rec(b, a):
        c = real(b, a)
        for pid in (c or {}):
            started[pid] = bridge._creation_time(pid)
        return c
    bridge._acquisition_token = rec
    # Candidate PIDs owning a window on THIS private desktop, with a readable
    # creation time. The cleanup ends the server's own hidden Word even when it
    # could not attribute it (two Words starting at once under concurrent load
    # left an orphan holding the slow file). The desktop is
    # private, so a window on it is this run's; _end_owned_word_at_exit still
    # confirms the PID is a WINWORD /Automation instance with the exact
    # creation time before it ends anything.
    def _pids_on_my_desktop():
        out = {}
        for r in pd.windows():
            if r["pid"] not in out:
                ct = bridge._creation_time(r["pid"])
                if ct is not None:
                    out[r["pid"]] = ct
        return out
    pre_pids = set(_pids_on_my_desktop())
    dialogs, seen_records, stop = [], [], threading.Event()
    def watch():
        while not stop.is_set():
            for r in pd.windows():
                if r["visible"] and r["pid"] in started and r["class"] in ("NUIDialog", "#32770", "bosa_sdm_msword"):
                    if [r["class"], r["title"]] not in dialogs:
                        dialogs.append([r["class"], r["title"]])
            for r in resiliency.naming(f):
                if r["kind"] not in seen_records:
                    seen_records.append(r["kind"])
            time.sleep(0.1)
    threading.Thread(target=watch, daemon=True).start()
    calls = []
    for _ in range(2):
        t0 = time.monotonic()
        with hw.guard(os.path.dirname(f)):
            p, err, _ = fh.start().call("word_app", {"op": "com_validate_opens_clean",
                                                     "args": {"file_path": f, "timeout": 5}})
        calls.append({"secs": round(time.monotonic() - t0, 1), "is_error": err, "payload": p,
                      "records_after": [r["kind"] for r in resiliency.naming(f)]})
    stop.set()
    # The server's own hidden Word(s), plus any WINWORD new on my private
    # desktop since the run began (the unattributed orphan case).
    owned = dict(started)
    for pid, ct in _pids_on_my_desktop().items():
        if pid not in pre_pids:
            owned.setdefault(pid, ct)
    end = time.monotonic() + 20
    alive = lambda: [q for q, c in owned.items() if c and bridge._creation_time(q) == c]
    while alive() and time.monotonic() < end:
        time.sleep(0.25)
    left = []
    for q in alive():
        bridge._end_owned_word_at_exit({q: owned[q]})  # exact PID + creation time + /automation
    # anything that genuinely survived (not ours to end) is reported
    left = [q for q in alive()]
    json.dump({"calls": calls, "dialogs": dialogs, "seen_records": seen_records,
               "word_left": left, "attributed": list(started)}, open(out, "w"), default=str)
""")


def _drop_records_naming(path) -> None:
    """Test hygiene: remove any crash record (either key, any PID) naming this
    test's own temp file, so a stalled run never leaves the machine with a
    record of a file that is about to be deleted. Path-based on purpose (the
    product's own cleanup is PID-attributed; this is teardown of our file)."""
    if sys.platform != "win32":
        return
    import winreg

    target = os.path.normcase(str(Path(path)))
    for rec in resiliency.records():
        if os.path.normcase(rec["path"]) == target:
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rec["key"], 0,
                                    winreg.KEY_SET_VALUE) as k:
                    winreg.DeleteValue(k, rec["name"])
            except OSError:
                pass


def _slow_to_open(path: Path) -> None:
    """A document whose attached template sits on a network share that does
    not answer: Word waits on it for most of a minute while opening, the
    common case of a work file opened off the office network."""
    _plain(path)
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/settings.xml":
                data = data.replace(b"<w:zoom", b'<w:attachedTemplate r:id="rIdT1"/><w:zoom', 1)
                if b"xmlns:r=" not in data[:800]:
                    data = data.replace(b"<w:settings ", b'<w:settings xmlns:r="http://schemas.'
                                        b'openxmlformats.org/officeDocument/2006/relationships" ', 1)
            zout.writestr(item, data)
        zout.writestr("word/_rels/settings.xml.rels", (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://'
            'schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdT1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'attachedTemplate" Target="file:///\\\\10.255.255.1\\share\\Normal2.dotm" '
            'TargetMode="External"/></Relationships>'))
    os.replace(tmp, path)


@pytest.mark.hidden_word
@pytest.mark.timeout(240)
@pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")
def test_a_word_ended_mid_open_leaves_no_record_and_the_retry_shows_no_dialog(tmp_path):
    """The whole chain, end to end, on a private desktop: a slow open
    outruns timeout=5 and the server ends its Word mid-open (Word has
    recorded the file by then); the server removes that record; a second
    call starts a fresh Word, which would pick a leftover record up and ask
    about it, and shows no dialog."""

    import private_desktop as pd

    if not pd.available():
        pytest.skip("needs a Windows desktop of its own")
    f = tmp_path / "slow.docx"
    _slow_to_open(f)
    before = resiliency.snapshot()
    child, out = tmp_path / "child.py", tmp_path / "out.json"
    child.write_text(CHILD, encoding="utf-8")
    tree = str(Path(__file__).resolve().parents[2])
    try:
        code, timed_out = pd.run([sys.executable, "-X", "utf8", str(child), tree, str(f), str(out)],
                                 str(tmp_path / "child.log"), timeout=200)
        assert out.exists(), (code, timed_out, (tmp_path / "child.log").read_text("utf-8", "replace")[-3000:])
        res = json.loads(out.read_text(encoding="utf-8"))
    finally:
        _drop_records_naming(f)  # test hygiene: whatever happened, leave the machine clean
    first = res["calls"][0]
    if not (first["is_error"] and (first["payload"].get("error", {}).get("details") or {}).get("cancelled")):
        pytest.skip(f"the open did not stall on this machine's network: {str(first)[:300]}")
    if "StartupItems" not in res["seen_records"]:
        pytest.skip("Word recorded nothing during this open; there was nothing to clean")
    assert res["dialogs"] == [], res
    assert first["records_after"] == [], res
    assert res["calls"][1]["records_after"] == [], res
    assert res["word_left"] == [], res
    for call in res["calls"]:
        assert call["secs"] < 60, res
        assert "safe to retry" not in json.dumps(call["payload"]), call
