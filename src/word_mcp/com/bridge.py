"""COM bridge: the operations only a running Word can perform.

Every function opens its own dedicated invisible Word instance (DispatchEx —
never attaches to the user's visible Word), disables alerts, and guarantees
Quit in a finally block, EXCEPT the message-the-visible-instance trio
(word_status, save_open_document, close_open_document), which talk to the
user's Word deliberately and suppress alerts around every call.

Serialization: every public function here runs
under the process-wide COM lock (com/serial.py) — via @_serial.serialized,
via _run_bounded's worker, or via a bounded try-acquire for status — so
no bridge call can interleave with a live-layer edit or another bridge
call. Long invisible-instance operations additionally run under a bounded
timeout, which turns the report's 30-minute silent hang into a structured
WordBlocked. The deadline bounds how long the CALLER waits; it cancels
nothing.

NOTHING IN THIS PACKAGE FORCE-ENDS A WORD PROCESS WHILE IT SERVES (the
KitchenSink4PPT 1.3.1 rule).
The invisible instance an operation starts is released with an
orderly Quit() on its own COM object, and that is all. ONE EXCEPTION, at
server exit only, after the bounded exit wait
(_drain_on_exit): a hidden Word THIS server started for a worker that is
still stuck is ended,
and only when its journal entry (PID plus process creation time, recorded
at DispatchEx) still matches the live process, the live process is
WINWORD.EXE and its command line is read as /Automation. Never by image
name, never a Word it did not start, never on any op's path. A timed-out operation is
reported, not killed: a timeout cannot revalidate a hung apartment, so a
PID recorded minutes earlier is not proof of what that process is now.
Ownership needs POSITIVE evidence, and a reading that fails is a no: an
unreadable process table is unknown, never empty, and an unreadable
command line owns nothing.
"""

from __future__ import annotations

import collections
import contextlib
import contextvars
import functools
import subprocess
import sys
import threading
import time
from pathlib import Path

from ..core import deadline as _deadline
from ..core import doctype as _doctype
from ..core.errors import (
    DocumentNotFound,
    ReadOnlyFile,
    WordBlocked,
    WordBusy,
    WordMcpError,
    WordNotRunning,
)
from ..core.safesave import refuse_protected_output as _outguard
from ..core.sandbox import check_path
from ..surface.copy import NEEDS_THE_PERSON
from . import callargs as _args
from . import resiliency as _res
from . import rot as _rot
from . import serial as _serial
from . import xproc as _xproc

_WD_ALERTS_NONE = 0
_WD_FORMAT_PDF = 17
_WD_FORMAT_DOCX_DEFAULT = 16

#: msoAutomationSecurityForceDisable: Word disables all macros in a document
#: opened through automation, with no prompt (SECURITY). The default
#: for a DispatchEx instance is msoAutomationSecurityLow (1), which runs
#: AutoOpen and Document_Open macros silently.
_MSO_AUTO_SEC_FORCE_DISABLE = 3


def _save_as_word(doc, out: Path) -> None:
    """Document.SaveAs2 with the format the output's extension names.
    Without one Word keeps the document's current format, so a .dotx output
    held a document and Word then refused to open it. Any other extension
    keeps Word's own choice, as before."""
    fmt = _doctype.save_format(out)
    # Every caller has committed already; commits are idempotent, and the
    # deadline-site guard sees this function commit before it writes.
    _deadline.commit_or_raise("the save")
    # The document takes this name: it stays this call's own.
    _hand_to_word(out)
    # AddToRecentFiles off: the hidden Word shares the user's recent-files
    # list, and the file it writes is a private copy (see _writing).
    if fmt is None:
        _args.call(doc.SaveAs2, "Document.SaveAs2",
                   FileName=str(out.resolve()), AddToRecentFiles=False)
        return
    _args.call(doc.SaveAs2, "Document.SaveAs2",
               FileName=str(out.resolve()), FileFormat=fmt, AddToRecentFiles=False)


# --------------------------------------------- writing a file the user named
#
# Word never writes a file the user named. It writes a private copy beside
# it, in the same folder under a short name, and the calling thread, holding
# that file's write lock from before Word opens anything until the copy is
# in place, checks the copy, backs up the file it replaces and puts the copy
# in place with the file tier's replace_preserving, which keeps the replaced
# file's ACL, creation time, attributes and named streams (the Mark of the
# Web among them). A COM timeout releases the lock and promotes nothing, so
# a late Word can only ever write its private copy.
#
# Where the document itself is what Word changes (a field refresh, an
# encrypted copy), Word opens a byte copy and saves it IN PLACE: Word's Save
# As writes every relative link (a hyperlink to "Source.docx") as an
# absolute file:/// path, even into the same folder, while a document saved
# in place keeps its links as stored (measured). The same folder matters
# too: a copy saved anywhere else would read its relative links from there.

#: The name start of the copy Word writes beside a target.
_STAGED_PREFIX = ".ks4w-w-"
#: A copy this old was left by an operation that never finished.
_STAGED_STALE_S = 2 * 3600
#: The longest full path Word's Save As takes (measured: 255 characters
#: work, 258 fail with "String is longer than 255 characters"). Every path
#: this server hands Word to save is held to it.
_WORD_PATH_MAX = 255


def _staged_beside(target: Path) -> Path:
    """The private copy's name: short (Word saves no path over 255
    characters), hidden from casual view by its leading dot, and tied to the
    target's name so a save cut off mid-swap can be recognised
    (core/safesave.py put_back_if_aside)."""
    import uuid

    from ..core.safesave import staged_prefix

    return target.with_name(f"{staged_prefix(target.name)}{uuid.uuid4().hex[:8]}{target.suffix}")


def _owner_file(path: Path) -> Path:
    """The lock file Word keeps beside a document it has open (~$ and the
    name less its first two characters)."""
    return path.with_name("~$" + path.name[2:])


def _refuse_long_word_path(path: Path, beside: Path) -> None:
    """A path Word could not save is refused before Word starts."""
    if len(str(path)) <= _WORD_PATH_MAX:
        return
    raise WordMcpError(
        f"Word cannot save a file whose full path is longer than {_WORD_PATH_MAX} characters, "
        f"and the working copy this call needs beside {beside.name} would be {len(str(path))} "
        f"characters long (its folder's path is {len(str(beside.parent))}). Nothing was "
        "changed. Move the file to a folder with a shorter path, or shorten the folder names, "
        "then retry.")


def _require_file(path) -> Path:
    """The file a route is about to hand to Word, or DocumentNotFound. A
    file another server's save has aside for an instant is waited for; one
    a save that did not finish left aside is named, never moved (a writing
    call has put it back before it ran)."""
    from ..core.safesave import require_document

    p = Path(path)
    require_document(p, f"no file at {path}")
    return p


def _sweep_stale_staged(folder: Path) -> None:
    """Remove copies a timed-out or ended operation left in this folder."""
    import re

    pattern = re.compile(r"(?:" + re.escape(_STAGED_PREFIX) + r"|~\$" + re.escape(_STAGED_PREFIX[2:])
                         + r")[0-9a-f]{8}-[0-9a-f]{8}\.[A-Za-z0-9]{1,8}")
    import os

    now = time.time()
    named = None
    with contextlib.suppress(OSError):
        for entry in folder.iterdir():
            if pattern.fullmatch(entry.name):
                with contextlib.suppress(OSError):
                    if now - entry.stat().st_mtime > _STAGED_STALE_S:
                        if named is None:
                            from ..core.safesave import journal_new_versions

                            named = journal_new_versions()
                        if os.path.normcase(os.path.abspath(entry)) in named:
                            continue  # a save that did not finish: the put-back needs it
                        entry.unlink()


def _file_stamp(path: Path):
    try:
        st = path.stat()
    except FileNotFoundError:
        return None
    return st.st_size, st.st_mtime_ns


def _check_word_copy(copy: Path) -> None:
    """Word's copy of a Word document opens as one."""
    from ..core.package import DocxPackage

    DocxPackage(copy)


#: What the last _writing on this thread could not keep of the file it
#: replaced (safesave.replace_preserving's warnings), for that route's answer.
_SAVE_WARNINGS = threading.local()


def _warned(result: dict) -> dict:
    """A route's answer, with `save_warning` when its _writing replaced the
    file by hand and could not keep its own permissions or other streams."""
    warnings = getattr(_SAVE_WARNINGS, "items", None) or []
    _SAVE_WARNINGS.items = []
    if warnings:
        result["save_warning"] = " ".join(warnings)
    return result


@contextlib.contextmanager
def _writing(target: Path, *, lock: bool = True, backup: bool = True, check=_check_word_copy,
             output: bool = True):
    """Yield the private path Word writes; then check it and put it in
    place of target. Run on the calling thread, never on a COM worker
    (whose own write_lock would wait for this caller). A target with
    Windows' Read-only attribute is refused before Word starts, since the
    copy could not replace it (`output` False: the document itself)."""
    from ..core import safesave

    target = Path(target)
    _SAVE_WARNINGS.items = []
    holder = safesave.write_lock(target) if lock else contextlib.nullcontext()
    with holder:
        _sweep_stale_staged(target.parent)
        import os

        if target.exists() and not os.access(target, os.W_OK):
            from ..core.package import read_only_refusal

            raise read_only_refusal(target, output=output)
        stamp = _file_stamp(target)
        staged = _staged_beside(target)
        _refuse_long_word_path(staged, target)
        from ..core.errors import SaveInterrupted

        evidence = False
        try:
            yield staged
            if not staged.exists():
                raise WordMcpError("Word reported success but produced no output")
            check(staged)
            if _file_stamp(target) != stamp:
                raise WordMcpError(
                    f"{target.name} changed on disk while Word worked on it (another program "
                    "wrote it), so Word's result was not put in its place and the file is "
                    "as that program left it. Retry once it has finished.")
            _deadline.commit_or_raise("the save")  # committed in Word's job already
            ticket = None
            if backup and target.exists():
                # Every edit backs the file up first; the slots move only once
                # the copy is in place, so a refused replace keeps them.
                ticket = safesave.prepare_rotation(target)
            try:
                safesave.sweep_swap_leftovers(target)
                _SAVE_WARNINGS.items = safesave.replace_preserving(
                    staged, target, ticket=ticket) or []
            except SaveInterrupted:
                # The target is aside and this copy is the new version its
                # journal entry names: kept, it is what lets the next change
                # (or the next start) put the target back.
                evidence = True
                if ticket is not None:
                    ticket.abort()
                raise
            except BaseException:
                if ticket is not None:
                    ticket.abort()
                raise
            if ticket is not None:
                ticket.commit()
        finally:
            if not evidence:
                with contextlib.suppress(OSError):
                    staged.unlink()
            with contextlib.suppress(OSError):
                _owner_file(staged).unlink()  # left only if Word was ended with the copy open


def _work_copy(source: Path, staged: Path) -> None:
    """The byte copy Word opens and saves in place at `staged`, its relative
    links rewritten to name the same files from the copy's folder."""
    from ..core import linkbase

    payload, _n = linkbase.rebase(source.read_bytes(), source.parent, staged.parent)
    staged.write_bytes(payload)


def _mark_bridge_entry(fn, name: str, default: float):
    """A public entry that runs its Word part through a bounded job of
    that name (the entry-point audit reads these marks)."""
    fn._com_serialized = name
    fn._com_bounded = default
    return fn


#: An encrypted Office document is an OLE compound file; a plain
#: one is a zip starting PK. Four bytes settle it, with no
#: password prompt and no second Word instance.
_OLE_MAGIC = bytes.fromhex("d0cf11e0")
_WD_DO_NOT_SAVE = 0
_WD_SAVE = -1

# Invisible WINWORD.EXE PIDs started by _word(), keyed by spawning thread.
# EVIDENCE, not a target list: nothing in this package force-ends a
# process. An entry exists only when _word() READ the process table before
# and after DispatchEx and found exactly one new WINWORD.EXE
# (_acquisition_token). It records what was OBSERVED at start-up, that the
# pid was not running when the call began; it is not proof of what that
# process is now. A timed-out operation only NAMES these in its refusal.
_INVISIBLE_PIDS: dict[int, set] = {}

#: The owned-process journal: for each worker thread, the
#: Word it started as {pid: creation time}, the creation time read from the
#: process itself right after DispatchEx. A pid whose creation time cannot
#: be read is not journalled at all, so it can never be ended. Only
#: _end_owned_word_at_exit reads it.
_OWNED_JOURNAL: dict[int, dict[int, int]] = {}

#: Documents a hidden Word of this server has open right now, keyed by the
#: normalised path: {path: (operation name, worker thread)}.
#: Lets DOCUMENT_LOCKED and the view say that the holder is this server's
#: own operation, not the user's Word.
_HELD_BY_SERVER: dict[str, tuple[str, int]] = {}

#: for each worker thread inside _word(), every path its
#: hidden Word was handed (opened, or inserted by InsertFile), and the
#: identity of every crash-record value that existed when the call began
#: (com/resiliency.py). When this server ends that Word, the records naming
#: those paths that are NEW are removed (_clear_crash_records); a record
#: that was there before the call is never touched.
_HANDED_TO_WORD: dict[int, set] = {}
_RECORDS_BEFORE: dict[int, frozenset] = {}
_HANDED_LOCK = threading.Lock()

#: the work folder a running merge owns, keyed by
#: its worker thread. The merge builds its output in this folder and removes
#: it in its own finally, but a worker the exit drain ends mid-merge is a
#: daemon thread killed before that finally runs; the drain removes the
#: folder for it. The output itself is never left partial: it is created only
#: by the merge's final atomic replace.
_MERGE_WORK: dict[int, str] = {}

#: Worker threads whose hidden Word a timeout cancellation is ending right
#: now. The worker's own cleanup reads it, so a Quit that fails because the
#: Word was ended is not reported as a failure.
_CANCELLING: set = set()


def _hand_to_word(path) -> None:
    """Record that this thread's hidden Word is about to be handed `path`.
    Called before Word opens or inserts the file, so a Word ended
    mid-open leaves no record this server cannot find again."""
    tid = threading.get_ident()
    with _HANDED_LOCK:
        handed = _HANDED_TO_WORD.get(tid)
        if handed is not None:
            try:
                handed.add(str(Path(path).resolve()))
            except OSError:
                handed.add(str(path))


def _crash_record_scope(tid) -> tuple[frozenset, frozenset | None]:
    """What one worker's cleanup may touch: the paths its Word was handed
    and the snapshot taken before its Word started. Read BEFORE the Word is
    ended, because the worker clears both when it unwinds."""
    with _HANDED_LOCK:
        return (frozenset(_HANDED_TO_WORD.get(tid) or ()),
                _RECORDS_BEFORE.get(tid))


def _clear_crash_records(handed, before, ended_pids, owned=None) -> tuple[list, set]:
    """Remove the crash records the server's own ending of a Word caused, and
    only those: values naming a file Word was handed, new since the call
    began, and attributed to a PID this server just ended (StartupItems) or
    the promotion of one (DisabledItems). Returns (records
    removed, the owned paths so far) so a second pass carries ownership
    forward. Never raises (a cleanup must not turn a cancellation into a
    crash); a record left behind makes the next call refuse with the remedy
    instead of opening into Word's question."""
    try:
        return _res.remove_owned(handed, before, ended_pids, owned)
    except Exception as exc:  # noqa: BLE001
        _note(f"could not check Word's crash records after ending its hidden Word: {exc}")
        return [], set(owned or ())


def _path_key(path) -> str:
    import os

    try:
        return os.path.normcase(str(Path(path).resolve()))
    except OSError:
        return os.path.normcase(str(path))


def _server_holder(path) -> str | None:
    """A plain description of this server's own operation holding `path`
    open in its hidden Word, or None."""
    held = _HELD_BY_SERVER.get(_path_key(path))
    if held is None:
        return None
    snap = _serial.lock_snapshot().get("current_op") or {}
    running = ""
    if snap.get("name") == held[0] and snap.get("running_ms") is not None:
        running = f", running for {snap['running_ms'] / 1000:.0f} s"
    return (f"this server's own Word operation {held[0]}{running}, in the hidden Word it "
            "started (com_word_status shows it; it lets go when the operation ends or "
            "times out)")

#: Nothing this module spawns may flash a console on the user's desktop.
#: tasklist and the command-line probe are
#: console programs, so every launch carries the flag on Windows and 0
#: elsewhere.
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)

#: How long to wait for a PID to actually leave the process table after
#: Quit. Word exits in well under a second when Quit is honored; the
#: budget is for the case where it is not.
_EXIT_WAIT_SECONDS = 6.0

#: How much longer a timed-out operation is given before the refusal is
#: built. The deadline bounds the CALLER's wait and cancels nothing, so a
#: worker that finishes in this window has finished and its result is
#: returned instead of a false timeout (KitchenSink4PPT 1.3.1). The
#: grace actually used is never longer than the timeout itself: a 5 s call
#: answered at 15 s when the grace was always the full 10 s.
TIMEOUT_GRACE_SECONDS = 10.0

#: The default bound of every hidden-Word operation: well under a client's own
#: limit (a typical client's is about 4 minutes), so the
#: caller always gets the answer. It was 300 s, longer than the client
#: waited, and the late answer was lost. A long job passes a larger timeout.
COM_DEFAULT_TIMEOUT_S = 90.0

#: After a hung operation's Word is ended, how long the caller waits for the
#: worker to unwind (release the COM lock and its file handles).
CANCEL_JOIN_S = 20.0

#: TEST SEAM (KitchenSink4PPT 1.3.1). _run_bounded builds its internal
#: completion signal through this factory, so a test can substitute an event
#: whose waits it drives and pin WHICH stage observed completion without
#: assuming anything about thread scheduling. Production behaviour is
#: unchanged: this is threading.Event, with its real wait(), and nothing in
#: the package reassigns it.
_COMPLETION_EVENT_FACTORY = threading.Event

#: The last few lifecycle diagnostics, for tests and for com_word_status.
#: A failed Quit used to be swallowed by contextlib.suppress, which is how
#: an orphan could exist with nothing anywhere recording that it did.
_LIFECYCLE_NOTES: collections.deque = collections.deque(maxlen=20)


def _note(message: str) -> None:
    """Record and announce one lifecycle event. stderr, never stdout:
    stdout carries the MCP protocol."""
    _LIFECYCLE_NOTES.append(message)
    with contextlib.suppress(Exception):
        sys.stderr.write(f"[kitchensink4word] {message}\n")


def _winword_pids() -> set | None:
    """WINWORD.EXE process ids via the process table (never COM), or None
    when the table could not be READ.

    NONE MEANS UNKNOWN AND NEVER MEANS "NOTHING WAS RUNNING" (the
    KitchenSink4PPT 1.3.1 rule). This used to return an
    empty set for both, so a failed tasklist at the start of a call read as
    an empty machine, and every Word already running was then counted as
    one this call had started. Nothing that decides ownership may act on
    None.

    A genuine no-match is NOT a failure: tasklist prints its INFO line,
    exits 0, and the answer is an empty set. Unknown is the subprocess
    raising or timing out, ANY non-zero exit (tasklist prints "ERROR:
    Access is denied." to stdout and exits 1), no output at all, or a row
    naming WINWORD.EXE whose pid column will not parse.
    """
    try:
        result = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV",
             "/NH"],
            capture_output=True,
            text=True,
            timeout=30,
            creationflags=_NO_WINDOW,
            stdin=subprocess.DEVNULL,
        )
    except Exception:
        return None
    if result.returncode != 0:
        return None
    stdout = result.stdout or ""
    if not stdout.strip():
        return None
    pids = set()
    for ln in stdout.splitlines():
        if "WINWORD.EXE" not in ln.upper():
            continue
        parts = ln.split('","')
        if len(parts) < 2:
            return None
        try:
            pids.add(int(parts[1].strip('"')))
        except ValueError:
            return None
    return pids


def _acquisition_token(before, after) -> set | None:
    """The pids this call may record as the instance it started, or None.

    ALL of these must hold, and a read that failed is a no:

    - the process table was READ before DispatchEx (before is not None);
    - it was READ again after DispatchEx (after is not None);
    - exactly ONE WINWORD.EXE appeared in between. Word starts one private
      process per DispatchEx, so one is the only count that names it; two
      means someone else started Word in the same instant, and there is
      then no telling which one is ours.

    Word already running is normal here, unlike PowerPoint's singleton: the
    user's Word is simply in both readings and never in the difference.
    """
    if before is None or after is None:
        return None
    created = set(after) - set(before)
    if len(created) != 1:
        return None
    return created


def _is_automation_instance(pid: int) -> bool | None:
    """Is this PID a Word started for automation, rather than the user's?

    True / False when the command line settles it, None when it cannot be
    read. An interactive WINWORD.EXE never carries /Automation, and the
    one started by DispatchEx always does. The policy at every call site
    is: this server claims a process only on a definite True. None means
    the command line could not be read, and an unreadable command line
    OWNS NOTHING, exactly like False: no claim is made about it and no
    advice is given about ending it.
    """
    if sys.platform != "win32":
        return None
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command",
             "(Get-CimInstance Win32_Process -Filter "
             f"\"ProcessId={int(pid)}\").CommandLine"],
            capture_output=True, text=True, timeout=20,
            creationflags=_NO_WINDOW, stdin=subprocess.DEVNULL,
        )
    except Exception:
        return None
    if out.returncode != 0:
        return None
    line = (out.stdout or "").strip()
    if not line:
        return None  # already gone, or unreadable: not a definite "no"
    return "/automation" in line.lower()


def _claims(pid: int) -> bool:
    """Whether this server may say a recorded pid is the instance it
    launched. Only a command line READ as carrying /Automation says yes;
    False and None (unreadable) both own nothing."""
    return _is_automation_instance(pid) is True


def _survivors(pids, timeout: float = _EXIT_WAIT_SECONDS) -> set:
    """Which of these PIDs are still in the process table after a bounded
    wait. Quit is asynchronous: Word acknowledges it and then takes a
    moment, so checking once would report a false orphan.

    If the table goes unreadable mid-poll the answer is the empty set:
    unknown is not evidence that anything survived, and polling it again
    cannot become evidence either."""
    remaining = {int(p) for p in pids}
    if not remaining:
        return remaining
    deadline = time.monotonic() + timeout
    while True:
        now = _winword_pids()
        if now is None:
            return set()
        remaining &= now
        if not remaining or time.monotonic() >= deadline:
            return remaining
        time.sleep(0.25)


def _close_open_documents(app) -> None:
    """Close whatever this instance still has open, before Quit.

    This is where the orphan came from. Individual operations close their
    own document, but any path that raised before its close left one open,
    and Word will not Quit an instance holding a document it considers
    unsaved. The refusal was swallowed and the PID record was dropped on
    the very next line, unchecked: exactly the two /Automation orphans that a
    field test found still running.

    wdDoNotSaveChanges, always: this instance is private to one operation
    and everything it was asked to persist was persisted by that operation.
    """
    try:
        count = int(app.Documents.Count)
    except Exception:  # noqa: BLE001 - a dead app has nothing to close
        return
    for _ in range(count):
        try:
            app.Documents(1).Close(_WD_DO_NOT_SAVE)
        except Exception as exc:  # noqa: BLE001
            _note(f"could not close a document before Quit: {exc}")
            return  # one refusal is enough; do not spin on the same doc


#: wdAlertsAll: Word asks its usual questions (save before closing, and so on).
_WD_ALERTS_ALL = -1

#: _close_own_documents could not read the instance at all (dead or hung).
_UNREADABLE = "unreadable"

#: Ends of a Word window title that name a file (not an untitled document).
_DOCUMENT_ENDS = (".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot", ".rtf", ".odt",
                  ".txt", ".xml", ".htm", ".html", ".mht", ".mhtml", ".pdf", ".wps")


def _title_document(title: str) -> str:
    """The document a Word window's title names ("Report.docx  -  Read-Only
    - Word" gives "Report.docx")."""
    name = (title or "").strip().split("  -  ")[0].strip()
    if name.endswith(" - Word"):
        name = name[: -len(" - Word")].strip()
    return name


def _user_has_it(pid: int, handed=None) -> str | None:
    """Why the Word process ``pid`` now belongs to the user and must be left
    running, read from the window layer (no COM, so it answers while that
    Word is hung); None when nothing says so.

    A user's double-click (or an email attachment) opened while the
    server's hidden Word is idle opens INSIDE that Word and makes it visible
    (measured, every time). So a visible document window means someone
    is working in it, and a document window titled with a file this server
    never handed that Word means a document arrived that is not the
    server's. A Word stuck on its own dialog shows the dialog, not a
    document, and is not the user's. Windows that cannot be read are doubt,
    and doubt means the user's."""
    from . import dialogs as _dialogs

    windows = _dialogs.document_windows({int(pid)})
    if windows is None:
        return "its windows could not be read"
    names = None
    if handed is not None:
        names = set()
        for p in handed:
            names.add(Path(p).name.lower())
            names.add(Path(p).stem.lower())
    for w in windows:
        doc = _title_document(w.get("title", ""))
        if w.get("visible"):
            return f"it shows a document the user can see ({doc or 'a Word window'})"
        if names is not None and doc and doc.lower().endswith(_DOCUMENT_ENDS) \
                and doc.lower() not in names:
            return f"it holds a document this server did not open ({doc})"
    return None


def _close_own_documents(app, handed) -> str | None:
    """Close the documents this call's Word opened or made, and only those;
    return why the instance must then be left running for the user, or
    None when it may be quit (_UNREADABLE when Word could not be read).

    The server's own: a file it handed Word (opened, inserted or saved
    under that name), or an untitled document Word made for it whose window
    is not visible (a comparison, a merge). Never a document whose window
    is visible with unsaved changes: someone typed into it. Anything else
    arrived from outside (a double-click opens inside this Word),
    and it, its unsaved typing and the instance stay. Afterwards a visible
    instance, or one the user has taken control of, is theirs too
    (KitchenSink4PPT's rule: doubt means not ours)."""
    import os

    keys = {os.path.normcase(str(p)) for p in (handed or ())}
    names = {os.path.normcase(Path(p).name) for p in (handed or ())}
    try:
        count = int(app.Documents.Count)
    except Exception:  # noqa: BLE001 - dead or hung: the windows decide
        return _UNREADABLE
    docs = []
    for i in range(count, 0, -1):
        try:
            docs.append(app.Documents(i))
        except Exception:  # noqa: BLE001
            return "Word would not list its documents"
    foreign: list[str] = []
    for d in docs:
        try:
            full = str(d.FullName)
            folder = str(d.Path)
        except Exception:  # noqa: BLE001
            foreign.append("a document Word would not name")
            continue
        try:
            visible = int(d.Windows.Count) > 0 and bool(d.Windows(1).Visible)
        except Exception:  # noqa: BLE001 - doubt
            visible = True
        try:
            saved = bool(d.Saved)
        except Exception:  # noqa: BLE001 - doubt
            saved = False
        if folder:
            ours = os.path.normcase(full) in keys or (
                not visible and os.path.normcase(Path(full).name) in names)
        else:
            ours = not visible
        if ours and visible and not saved:
            ours = False
        if not ours:
            foreign.append(Path(full).name or "an unsaved document")
            continue
        try:
            d.Close(_WD_DO_NOT_SAVE)
        except Exception as exc:  # noqa: BLE001
            _note(f"could not close a document before Quit: {exc}")
    del docs
    if foreign:
        shown = ", ".join(foreign[:3]) + (f" and {len(foreign) - 3} more" if len(foreign) > 3 else "")
        return f"it holds a document this server did not open ({shown})"
    try:
        if bool(app.Visible):
            return "it is visible"
        if bool(app.UserControl):
            return "the user has taken control of it"
    except Exception:  # noqa: BLE001
        return _UNREADABLE
    return None


def _give_back_to_user(app) -> bool:
    """A Word left running for the user asks its usual questions again
    (save before closing), instead of the server's silence. True when Word
    reads the setting back."""
    try:
        app.DisplayAlerts = _WD_ALERTS_ALL
        return int(app.DisplayAlerts) == _WD_ALERTS_ALL
    except Exception:  # noqa: BLE001 - Word would not answer
        return False


#: How long the server waits, in all, to reach a Word left for the user from
#: outside the operation's own thread (that thread may be stuck in a call).
_GIVE_BACK_WAIT_S = 5.0

#: The window message that hands out a window's native object model, the
#: route accessibility tools use, asked with SendMessageTimeout so a hung
#: Word answers nothing rather than holding the caller.
_WM_GETOBJECT = 0x003D
_OBJID_NATIVEOM = -16  # 0xFFFFFFF0
_SMTO_ABORTIFHUNG = 0x0002


def _document_panes(pid: int) -> list[int]:
    """The document panes (window class _WwG) of one Word process, from the
    window layer: the windows its own object model can be asked through."""
    if sys.platform != "win32":
        return []
    import ctypes
    from ctypes import wintypes

    user32 = ctypes.windll.user32
    found: list[int] = []
    frames: list[int] = []
    proc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    buf = ctypes.create_unicode_buffer(64)

    def top(hwnd, _lp):
        owner = wintypes.DWORD(0)
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(owner))
        if owner.value == int(pid):
            user32.GetClassNameW(hwnd, buf, 64)
            if buf.value == "OpusApp":
                frames.append(hwnd)
        return True

    def child(hwnd, _lp):
        user32.GetClassNameW(hwnd, buf, 64)
        if buf.value == "_WwG":
            found.append(hwnd)
        return True

    with contextlib.suppress(Exception):
        user32.EnumWindows(proc(top), 0)
        for frame in frames:
            user32.EnumChildWindows(frame, proc(child), 0)
    return found


def _alerts_back_from_outside(pid: int, wait: float = _GIVE_BACK_WAIT_S) -> bool:
    """Give a Word left running for the user its usual questions back (save
    before closing) when the operation's own thread cannot: it is stuck in a
    call (a timeout), or the server is exiting (the drain). The route is that
    Word's own object model, asked through its document window, on a thread
    of its own and bounded in time, so a hung Word costs the caller at most
    ``wait`` seconds. True when Word reads wdAlertsAll back; False when no
    route answered (a Word stuck on a dialog, or with no document window)."""
    panes = _document_panes(pid)
    if not panes:
        return False
    outcome: list[bool] = []

    def run() -> None:
        try:
            import pythoncom
            import win32com.client
            import win32gui
        except ImportError:
            return
        pythoncom.CoInitialize()
        try:
            for hwnd in panes:
                try:
                    _rc, lres = win32gui.SendMessageTimeout(
                        hwnd, _WM_GETOBJECT, 0, _OBJID_NATIVEOM, _SMTO_ABORTIFHUNG, 2000)
                    if not lres:
                        continue
                    window = win32com.client.Dispatch(
                        pythoncom.ObjectFromLresult(lres, pythoncom.IID_IDispatch, 0))
                    if _give_back_to_user(window.Application):
                        outcome.append(True)
                        return
                except Exception:  # noqa: BLE001 - the next pane, or no route
                    continue
        finally:
            pythoncom.CoUninitialize()

    worker = threading.Thread(target=run, daemon=True, name="ks4w-alerts-back")
    worker.start()
    worker.join(max(0.0, float(wait)))
    return bool(outcome)


@contextlib.contextmanager
def _word():
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:  # pragma: no cover
        raise WordMcpError(
            "pywin32 is not available; COM operations need it"
        ) from exc
    pythoncom.CoInitialize()
    app = None
    tid = threading.get_ident()
    # which crash-record values exist BEFORE this call's Word starts,
    # so ending that Word later removes only the records it caused.
    try:
        records_before = _res.snapshot()
    except Exception:  # noqa: BLE001 - unreadable: the cleanup then touches nothing
        records_before = None
    with _HANDED_LOCK:
        _HANDED_TO_WORD[tid] = set()
        if records_before is not None:
            _RECORDS_BEFORE[tid] = records_before
    # OWNERSHIP NEEDS POSITIVE EVIDENCE. before is None when tasklist could
    # not be read, and then nothing is recorded for this call at all.
    before = _winword_pids()
    try:
        app = win32com.client.DispatchEx("Word.Application")
        created = _acquisition_token(before, _winword_pids())
        if created:
            _INVISIBLE_PIDS[tid] = created
            stamps = {pid: _creation_time(pid) for pid in created}
            stamps = {pid: c for pid, c in stamps.items() if c is not None}
            if stamps:
                _OWNED_JOURNAL[tid] = stamps
        # SECURITY: a Word started for automation runs with
        # AutomationSecurity = msoAutomationSecurityLow by default, under which
        # Word runs a document's AutoOpen/AutoClose and Document_Open macros
        # without asking. This server opens whatever file it is handed, so
        # before any document is opened the instance is set to
        # msoAutomationSecurityForceDisable (3), which disables all macros in
        # files opened programmatically. Read back to confirm: an instance
        # that will not lock down is not used.
        app.AutomationSecurity = _MSO_AUTO_SEC_FORCE_DISABLE
        if int(app.AutomationSecurity) != _MSO_AUTO_SEC_FORCE_DISABLE:
            raise WordMcpError(
                "the hidden Word instance would not disable macros "
                "(AutomationSecurity could not be set to force-disable); "
                "refusing to open a document in it"
            )
        app.Visible = False
        app.DisplayAlerts = _WD_ALERTS_NONE
        # Word signs with its own user name (Application.UserName, or the
        # signed-in account's). It is never set here: that setting is the
        # SHARED Office identity in the user's registry, and a server ended
        # mid-call could not put it back.
        yield app
    finally:
        # Take the PID record BEFORE anything can fail. It is evidence for
        # a timeout refusal while the call runs, and nothing after this
        # call acts on it: no op path force-ends a process (the one exit
        # route, _end_owned_word_at_exit, reads the journal, not this).
        pids = _INVISIBLE_PIDS.pop(tid, None) or set()
        for key in [k for k, v in _HELD_BY_SERVER.items() if v[1] == tid]:
            _HELD_BY_SERVER.pop(key, None)
        with _HANDED_LOCK:
            handed = frozenset(_HANDED_TO_WORD.pop(tid, None) or ())
            _RECORDS_BEFORE.pop(tid, None)
        # A timeout cancellation ended this Word: its Quit fails, and
        # that is the expected end, not a failure to report.
        ended_by_cancel = tid in _CANCELLING
        _CANCELLING.discard(tid)
        # The worker reached its own cleanup: its Word is released by Quit
        # below, never ended, so its journal entry goes now (and the record of
        # a Word left for the user at this worker's timeout: the thread id can
        # be used again).
        _OWNED_JOURNAL.pop(tid, None)
        _LEFT_AT_TIMEOUT.pop(tid, None)
        if app is not None and ended_by_cancel:
            with contextlib.suppress(Exception):
                app.Quit(_WD_DO_NOT_SAVE)
        elif app is not None:
            # Close only what this call opened. A document the user
            # opened lands in this Word when it is idle (a double-click);
            # it and the instance are then theirs, and stay.
            left_for_user = _close_own_documents(app, handed)
            if left_for_user == _UNREADABLE:
                left_for_user = next(
                    (why for why in (_user_has_it(p, handed) for p in sorted(pids)) if why), None)
            if left_for_user:
                back = _give_back_to_user(app)
                _note(
                    "the Word instance this call started was left running because "
                    f"{left_for_user}: the user may be working in it, so nothing in it was "
                    "closed or saved by the server, and "
                    + ("Word asks its usual questions again." if back else
                       "the server could not turn Word's usual questions (save before "
                       "closing) back on: save any work there before closing it."))
                pids = set()  # theirs now: never reported as a lingering instance
            else:
                try:
                    app.Quit(_WD_DO_NOT_SAVE)
                except Exception as exc:  # noqa: BLE001
                    _note(
                        "Word.Quit failed on the invisible instance "
                        f"{sorted(pids) or '(pid unknown)'}: {exc}"
                    )
        if pids:
            # Verified, not assumed: Quit is asynchronous, so the record is
            # checked against the process table before it is dropped. A
            # survivor is REPORTED, never ended, and only when its command
            # line is read as an automation instance: an unreadable one owns
            # nothing, so no claim is made and no advice is given about it.
            # A cleanup problem is announced, not raised over the top of an
            # operation that already succeeded.
            alive = _survivors(pids)
            if any(_claims(pid) for pid in sorted(alive)):
                _note(
                    "the Word instance this call launched did not exit "
                    f"within {_EXIT_WAIT_SECONDS:.0f}s of Quit(); a "
                    "WINWORD.EXE process may be lingering (zombie_check() "
                    "to confirm). It was launched by this tool and is safe "
                    "to end via Task Manager."
                )
        pythoncom.CoUninitialize()



_PROCESS_TERMINATE = 0x0001
_PROCESS_QUERY_LIMITED_INFORMATION = 0x1000


def _kernel32():
    """kernel32 with explicit prototypes (a HANDLE is 64 bits; ctypes'
    default int return would truncate it)."""
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.OpenProcess.restype = wintypes.HANDLE
    k32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    k32.GetProcessTimes.argtypes = [wintypes.HANDLE] + [ctypes.POINTER(wintypes.FILETIME)] * 4
    k32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD,
                                               wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
    return k32


def _creation_time(pid: int, handle=None) -> int | None:
    """The process's creation time (FILETIME, 100 ns ticks), read from the
    process itself; None when it cannot be read (gone, or not ours to open)."""
    if sys.platform != "win32":
        return None
    import ctypes
    from ctypes import wintypes

    k32 = _kernel32()
    own = handle is None
    h = handle or k32.OpenProcess(_PROCESS_QUERY_LIMITED_INFORMATION, False, int(pid))
    if not h:
        return None
    try:
        times = [wintypes.FILETIME() for _ in range(4)]
        if not k32.GetProcessTimes(h, *[ctypes.byref(t) for t in times]):
            return None
        c = times[0]
        return (c.dwHighDateTime << 32) | c.dwLowDateTime
    finally:
        if own:
            k32.CloseHandle(h)


def _end_owned_word_at_exit(journal: dict[int, int], handed=None) -> dict:
    """End the hidden Word processes named in this server's own journal.
    Two callers only: _drain_on_exit at server exit (after its bounded wait)
    and _cancel_hung_call when an operation outran its timeout and its
    deadline was cancelled before any save started.
    No op reaches it directly. A pid is ended only when ALL hold, read through one
    handle so the pid cannot be reused in between: the process's creation
    time equals the journal's, its image is WINWORD.EXE, and its command
    line is read as an /Automation instance, and its windows do not say
    the user is working in it (_user_has_it: a visible document, or
    one this server never handed it, from ``handed``). Anything else is
    left alone and reported; a Word left for the user carries "user": True.
    Returns {"ended": [...], "left": [...]}."""
    out: dict = {"ended": [], "left": []}
    if sys.platform != "win32":
        return out
    import ctypes
    from ctypes import wintypes

    k32 = _kernel32()
    k32.TerminateProcess.argtypes = [wintypes.HANDLE, wintypes.UINT]
    k32.GetExitCodeProcess.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
    for pid, created in sorted(journal.items()):
        h = k32.OpenProcess(_PROCESS_TERMINATE | _PROCESS_QUERY_LIMITED_INFORMATION,
                            False, int(pid))
        if not h:
            out["left"].append({"pid": pid, "why": "gone or not openable"})
            continue
        try:
            if _creation_time(pid, handle=h) != created:
                out["left"].append({"pid": pid, "why": "creation time does not match"})
                continue
            buf = ctypes.create_unicode_buffer(1024)
            size = wintypes.DWORD(len(buf))
            ok = k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size))
            if not ok or not buf.value.lower().endswith("\\winword.exe"):
                out["left"].append({"pid": pid, "why": "not WINWORD.EXE"})
                continue
            if _is_automation_instance(pid) is not True:
                out["left"].append({"pid": pid, "why": "not read as an /Automation instance"})
                continue
            users = _user_has_it(pid, handed)
            if users:
                out["left"].append({"pid": pid, "why": users, "user": True})
                continue
            if k32.TerminateProcess(h, 1):
                out["ended"].append(pid)
                # termination is asynchronous; wait (bounded) until the
                # process is really gone, so whatever Word wrote on its way
                # out is in the registry before the crash-record cleanup.
                code = wintypes.DWORD(_STILL_ACTIVE)
                end = time.monotonic() + _END_WAIT_SECONDS
                while time.monotonic() < end:
                    if not k32.GetExitCodeProcess(h, ctypes.byref(code)) or \
                            code.value != _STILL_ACTIVE:
                        break
                    time.sleep(0.05)
            else:
                out["left"].append({"pid": pid, "why": "could not be ended"})
        finally:
            k32.CloseHandle(h)
    return out


#: GetExitCodeProcess's answer for a process that is still running.
_STILL_ACTIVE = 259

#: How long _end_owned_word_at_exit waits for an ended Word to be gone.
_END_WAIT_SECONDS = 5.0


#: COM worker threads still running. They are daemon
#: threads, so a server that exits while one is inside the private Word used
#: to kill it mid-call and orphan the hidden WINWORD.EXE it started, which
#: then held the caller's document locked. The server's exit now waits for
#: them (_drain_on_exit), bounded, so each can close its document and Quit.
_COM_WORKERS: set = set()
_COM_WORKERS_LOCK = threading.Lock()

#: How long the server's exit waits, in total, for COM workers still inside
#: Word: long enough for a save or a close to finish.
SHUTDOWN_JOIN_S = 60.0


def _drain_on_exit(timeout: float = SHUTDOWN_JOIN_S) -> dict:
    """Wait (bounded) for COM workers still running when the server exits.

    Called once by server.main after the transport closes. Each worker that
    finishes has closed its documents and quit its private Word in _word()'s
    finally. For a worker still running after the bound, the hidden Word it
    started is ended through _end_owned_word_at_exit, only when its journal
    entry (pid plus creation time) still matches the live process (the
    one exception to the module's no-force-end rule); anything that
    does not match is reported on stderr and left alone."""
    end = time.monotonic() + max(0.0, float(timeout))
    with _COM_WORKERS_LOCK:
        workers = list(_COM_WORKERS)
    for t in workers:
        t.join(max(0.0, end - time.monotonic()))
    # A worker whose Word was already ended by its timeout has nothing
    # left to end or report.
    still = [t for t in workers if t.is_alive() and t.ident not in _CANCELLED_TIDS]
    pids = sorted(p for t in still for p in (_INVISIBLE_PIDS.get(t.ident) or ()))
    # each stuck worker's Word is ended and its crash records
    # cleaned PER WORKER, so a scope is only ever cleaned with the PID(s) that
    # that worker's Word used. Ending all of them under one merged journal and
    # then cleaning every scope against "any PID ended" could reach another
    # worker's records.
    all_ended: list[int] = []
    all_left: list[dict] = []
    cleared: list = []
    import shutil as _shutil
    for t in still:
        wjournal = dict(_OWNED_JOURNAL.get(t.ident) or {})
        if not wjournal:
            continue
        handed, before = _crash_record_scope(t.ident)  # read before the Word is ended
        res = _end_owned_word_at_exit(wjournal, handed)
        all_ended += res["ended"]
        all_left += res["left"]
        if res["ended"]:
            # A merge the drain ended cannot run its own finally (its
            # daemon worker is about to be killed), so remove its work folder
            # here. The output is never left partial: it is written
            # only by the merge's final atomic replace, after Word's save.
            path = _MERGE_WORK.pop(t.ident, None)
            if path:
                _shutil.rmtree(path, ignore_errors=True)
            removed, _owned = _clear_crash_records(handed, before, set(res["ended"]))
            cleared += removed
    ended = {"ended": all_ended, "left": all_left}
    if ended["ended"]:
        _note(
            f"the server is exiting while {len(still)} Word operation(s) were still running "
            f"after {timeout:.0f}s; it ended the hidden Word instance(s) it had started for "
            f"them ({', '.join(map(str, ended['ended']))}), so none keeps a document locked."
            + (f" It removed the {len(cleared)} crash or recovery record(s) that left in "
               "Word's settings." if cleared else ""))
    for_user = [x for x in ended["left"] if x.get("user")]
    # A worker whose Word was left for the user at its own timeout may still
    # be stuck in a call; that Word is the user's too.
    for t in still:
        pid = _LEFT_AT_TIMEOUT.get(t.ident)
        if pid is not None:
            entry = {"pid": pid, "why": "it was left for the user when its operation timed out",
                     "user": True}
            ended["left"].append(entry)
            for_user.append(entry)
    # The workers are stuck or about to be killed with this process, so a
    # Word left for the user gets Word's usual questions back from outside.
    for x in for_user:
        x["alerts_back"] = _alerts_back_from_outside(x["pid"])
    if for_user:
        quiet = [str(x["pid"]) for x in for_user if not x["alerts_back"]]
        _note(
            "the server is exiting while a Word operation was still running, and it left the "
            f"Word instance(s) it had started ({', '.join(str(x['pid']) for x in for_user)}) "
            f"running because {for_user[0]['why']}: the user may be working in it. "
            + ("Word asks its usual questions again; save your work there as usual." if not quiet
               else f"The server could not reach Word ({', '.join(quiet)}) to turn its usual "
                    "questions (save before closing) back on: save your work there before "
                    "you close it."))
    user_pids = {x["pid"] for x in for_user}
    unended = [p for p in pids if p not in ended["ended"] and p not in user_pids]
    unclaimed = [t for t in still if t.ident not in _LEFT_AT_TIMEOUT]
    if unclaimed and (unended or not pids) and not (user_pids and not unended):
        _note(
            f"the server is exiting while {len(unclaimed)} Word operation(s) are still running "
            f"after {timeout:.0f}s; the Word instance(s) they started "
            f"({', '.join(map(str, unended)) or 'pid unknown'}) were not ended and may keep a "
            "document locked. They were launched by this tool and are safe to end via "
            "Task Manager.")
    return {"waited_for": len(workers), "still_running": len(still), "word_pids": pids,
            "ended": ended["ended"], "left": ended["left"]}


def _run_bounded(name: str, timeout: float, fn):
    """Run fn on a worker thread under the COM lock, bounding how long the
    CALLER waits.

    On expiry: if the worker never got the lock, that is queue contention
    and WordBusy names the operation actually running. If it got the lock
    and then stalled, NOTHING IS CANCELLED AND NOTHING IS FORCE-ENDED: the
    deadline bounds how long the caller waits, not how long the work runs.
    The worker is still inside the COM call, can finish later, and can
    still save its output.

    It used to force-end the invisible instance the worker had started.
    That is gone (the KitchenSink4PPT 1.3.1 rule): a timeout cannot
    revalidate a hung apartment, so the PID recorded at start-up is not
    proof that the process is still only this call's.

    The completion check is TWO-STAGE, as in KitchenSink4PPT 1.3.1: once
    the instant the grace wait ends, before any dialog inspection, and once
    more after it. Either way the worker's own answer wins, its result
    returned or its exception raised, because reporting a timeout for an
    operation that succeeded is a false failure the caller acts on.
    Only if it is still not done is the refusal built, and everything it
    says about a process is state-neutral: what was observed, and what
    this path did not do.

    QUEUE ABANDONMENT (KitchenSink4PPT 1.3.1). A caller that gave up
    while its worker was still QUEUED on the lock used to get WordBusy and
    an invitation to retry, while the worker stayed in the queue and ran fn
    anyway once the holder released, so a retried call ran twice. There is
    now ONE decision per call, taken atomically, with two outcomes: the
    caller marks the call ABANDONED when its wait expires, or the worker
    marks it STARTED after it acquires the lock and BEFORE it calls fn.
    Whichever side reaches the decision first wins and the other stands
    down, so an abandoned call never runs and a started one is never
    reported as queued."""
    result: dict = {}
    done = _COMPLETION_EVENT_FACTORY()
    worker_tid: list = []

    # ONE decision per call, taken under this lock, with exactly two
    # outcomes: the caller ABANDONED the queued call, or the worker STARTED
    # it. The first to arrive wins; the other is told it lost.
    decision_lock = threading.Lock()
    decision: list = []

    def _elect(outcome: str) -> bool:
        """Take this call's one decision, or lose it to the other side."""
        with decision_lock:
            if decision:
                return False
            decision.append(outcome)
            return True

    def worker():
        worker_tid.append(threading.get_ident())
        # The caller may hold the document's write lock for this operation;
        # a hold taken here would wait for that caller.
        from ..core.safesave import forbid_write_lock_on_this_thread

        forbid_write_lock_on_this_thread()
        try:
            with _serial.com_operation(name):
                # Winning the serialization lock is not permission to run.
                # The caller may have given up while this thread sat in the
                # queue, and it was told the operation had not happened; an
                # abandoned call releases the lock and exits WITHOUT
                # touching Word.
                if not _elect("started"):
                    return
                try:
                    result["value"] = fn()
                except BaseException as exc:  # noqa: BLE001
                    # the outcome outlives a client that gave up.
                    _serial.record_outcome(False, error_code=_error_code(exc))
                    raise
                _serial.record_outcome(True, output=_output_of(result["value"]))
        except BaseException as exc:  # noqa: BLE001 — re-raised in caller
            result["error"] = exc
        finally:
            done.set()
            with _COM_WORKERS_LOCK:
                _COM_WORKERS.discard(threading.current_thread())

    # the worker runs under a copy of the caller's context, so the
    # call's deadline (core/deadline.py) is active in it and Word's own saves
    # commit against it: once the call has answered TIMEOUT, Word never saves.
    # outside a dispatched call there is no deadline, so the worker gets
    # an unbounded one of its own. Cancelling it is what makes ending a hung
    # Word safe: once cancelled, the worker can no longer start a save.
    call_deadline = _deadline._CURRENT.get()
    ctx = contextvars.copy_context()
    if call_deadline is None:
        call_deadline = _deadline.Deadline(None)
        ctx.run(_deadline._CURRENT.set, call_deadline)
    t = threading.Thread(target=ctx.run, args=(worker,), daemon=True, name=f"ks4w-{name}")
    # registered so the server's exit waits for it (_drain_on_exit).
    with _COM_WORKERS_LOCK:
        _COM_WORKERS.add(t)
    t.start()
    # The two waits (the bound, then the grace) together take `timeout` when
    # that is more than twice the grace, so the caller hears back within the
    # timeout it asked for (B2 done-when). A shorter timeout keeps the whole
    # grace as a second chance (work that finishes in it is a success,
    # never a false timeout) but the grace is never longer than the timeout
    # itself, so the answer comes by timeout + grace at the latest (timeout=5
    # answered at 15 s with a flat 10 s grace; now by 10 s).
    grace = min(TIMEOUT_GRACE_SECONDS, timeout)
    first = timeout - grace if timeout > 2 * grace else timeout
    if done.wait(first):
        if "error" in result:
            raise result["error"]
        return result["value"]
    if _elect("abandoned"):
        # The worker had NOT started fn when this decision was taken, so it
        # never will: it is still queued on the lock, and when it reaches
        # the front it loses this same decision, releases the lock and
        # exits. Nothing ran and nothing was changed.
        if "error" in result:
            # It failed before it could reach the decision at all, so its
            # own error is the honest answer, not a queue-contention one.
            raise result["error"]
        snap = _serial.lock_snapshot()
        running = (snap.get("current_op") or {}).get(
            "name", "another COM operation"
        )
        raise WordBusy(
            f"{name} waited {timeout:.0f}s for the COM serialization lock "
            f"({running} is still running); retry when it finishes. "
            "com_word_status reports the running operation."
            " The queued call was abandoned before its operation ran; it "
            "made no document changes. It is safe to retry after "
            "com_word_status reports no COM operation in progress."
        )
    # The worker won the decision, so fn IS running, or has already
    # finished. This is no longer queue contention and the caller must not
    # be told to simply retry. The deadline has passed but the work has NOT
    # been cancelled, so the grace wait is a real second chance rather than
    # a formality.
    done.wait(grace)

    def _completed():
        """The worker's own answer, when it has one."""
        if not done.is_set():
            return False
        if "error" in result:
            raise result["error"]
        return "value" in result

    if _completed():
        return result["value"]

    dialogs_seen = []
    with contextlib.suppress(Exception):
        from . import dialogs as _dialogs

        dialogs_seen = _dialogs.pending_dialogs()

    if _completed():
        return result["value"]
    # Evidence is read HERE, at the moment the refusal is built: a worker
    # that finished and released its instance meanwhile has cleared it.
    ours = set(
        _INVISIBLE_PIDS.get(worker_tid[0] if worker_tid else None) or set()
    )
    # STATE-NEUTRAL: an empty record is not evidence that no Word was
    # started. The table may have been unreadable, two processes may have
    # appeared at once, or the worker may never have reached DispatchEx.
    if ours:
        pids = ", ".join(str(p) for p in sorted(ours))
        detail = (
            f" (Word process pid {pids} was not running when this "
            "call began; this call did not force-end it, and its current "
            "state was not re-checked)"
        )
    else:
        detail = (
            " (no newly started Word process could be identified; no "
            "process was force-ended)"
        )
    titles = ""
    if dialogs_seen:
        titles = ", ".join(
            d.get("title") or d.get("class", "?") for d in dialogs_seen[:3]
        )
        detail += f". Word has a dialog open: {titles}"
    cancelled = _cancel_hung_call(
        name, worker_tid[0] if worker_tid else None, call_deadline, done)
    kept_for_user = _KEPT_FOR_USER.pop(worker_tid[0] if worker_tid else None, None)
    if kept_for_user:
        detail += (f". Its Word was not ended because {kept_for_user['why']}: the user may be "
                   "working in it, so it was left running"
                   + ("; Word asks its usual questions again, so save any work there as usual"
                      if kept_for_user["alerts_back"] else
                      "; the server could not reach that Word to turn its usual questions (save "
                      "before closing) back on, so save any work there before closing it"))
    if cancelled:
        # the operation is over. Its hidden Word was ended, the worker
        # unwound (COM lock and file handles released), nothing was saved.
        # the next step never invites a plain retry into the
        # same stop. A dialog would stop the retry too, so the user deals
        # with it in Word first; a slow open gets a larger timeout.
        if titles:
            next_step = (" Its files are free. The same dialog would stop a retry, so open "
                         "the file in Word, answer what Word asks there, then retry.")
        else:
            next_step = (" Its files are free. A long document, or a template or link on a "
                         "network location that does not answer, can take this long: retry "
                         "with a larger timeout, or open the file in Word to see what it "
                         "waits for.")
        raise WordBlocked(
            f"Word did not answer within {timeout:.0f} s"
            + (f" because it was showing a dialog ({titles})" if titles else "")
            + ", so the operation was cancelled: the hidden Word it started was closed "
            "and nothing was saved." + next_step,
            details={"cancelled": True, "dialog": titles or None,
                     "ended_pids": cancelled})
    # NOTHING WAS ENDED. The old sentence said the operation "was aborted",
    # which stopped being true the moment nothing was ended: a caller told it
    # was aborted retries on top of a live operation. What the answer
    # says about the output is read from the call's deadline at this moment:
    # a save that had started may have written the file, a cancelled
    # deadline means no save can start any more, and otherwise nothing has
    # been saved yet but the operation may still get there.
    if call_deadline.committed:
        saving = ("Its save had already started, so the output file may exist and may be "
                  "incomplete; the operation was NOT cancelled and may still finish. ")
        details = {"cancelled": False, "saved": None, "may_still_save": True}
    elif call_deadline.cancelled:
        saving = ("Nothing was saved, and the operation can no longer save: it was stopped "
                  "from saving, though it may still be running in Word. ")
        details = {"cancelled": False, "saved": False, "may_still_save": False}
    else:
        saving = ("Nothing had been saved when this answer was given. The operation was NOT "
                  "cancelled: it may still be running and may still finish and save its "
                  "output. ")
        details = {"cancelled": False, "saved": False, "may_still_save": True}
    raise WordBlocked(
        f"Word did not answer within {timeout:.0f} s. " + saving
        + "Do not retry yet: call com_word_status and wait until it reports no COM "
        "operation in progress, then check the output file before repeating the call."
        + detail,
        details=details,
    )


def _error_code(exc: BaseException) -> str:
    from ..envelope import classify

    return getattr(exc, "code", None) or classify(exc)


#: Result keys that name the file an operation wrote, in order of preference.
_OUTPUT_KEYS = ("comparison", "output", "pdf", "output_path", "saved", "saved_to")


def _output_of(value) -> str | None:
    if isinstance(value, dict):
        for key in _OUTPUT_KEYS:
            if isinstance(value.get(key), str):
                return value[key]
    return None


#: Worker threads whose hidden Word was ended by a timeout cancellation.
_CANCELLED_TIDS: set = set()

#: Worker threads whose timed-out Word was left running for the user: the
#: reason, the Word's pid and whether its questions came back, for the
#: timeout's answer.
_KEPT_FOR_USER: dict = {}

#: Worker threads whose Word was left for the user at their timeout, with that
#: Word's pid; the exit drain reads it (the worker may still be stuck).
_LEFT_AT_TIMEOUT: dict = {}


def _cancel_hung_call(name: str, tid, call_deadline, done) -> list:
    """Cancel an operation that outran its timeout: when the
    call's deadline can still be cancelled (no save has started) and the
    worker's journal names the hidden Word it started, end that Word through
    the identity-checked route and wait (bounded) for the worker to unwind.
    Returns the PIDs ended; [] when nothing was ended (no journal entry, a
    save already under way, or the identity check refused)."""
    journal = dict(_OWNED_JOURNAL.get(tid) or {}) if tid is not None else {}
    if not journal or not call_deadline.cancel():
        return []
    # the files this Word was handed, read before it is ended (the
    # worker forgets them as it unwinds).
    handed, before = _crash_record_scope(tid)
    _CANCELLING.add(tid)
    res = _end_owned_word_at_exit(journal, handed)
    ended = res["ended"]
    if not ended:
        _CANCELLING.discard(tid)
        kept = [x for x in res["left"] if x.get("user")]
        if kept:
            # The user is working in that Word; it is theirs now. This worker
            # is stuck in a call, so Word's questions come back from outside.
            back = _alerts_back_from_outside(kept[0]["pid"])
            _KEPT_FOR_USER[tid] = {"why": kept[0]["why"], "pid": kept[0]["pid"],
                                   "alerts_back": back}
            _LEFT_AT_TIMEOUT[tid] = kept[0]["pid"]
            _OWNED_JOURNAL.pop(tid, None)
            _INVISIBLE_PIDS.pop(tid, None)
        return ended
    # That Word is gone: the exit drain must not try (and misreport) it.
    _OWNED_JOURNAL.pop(tid, None)
    _INVISIBLE_PIDS.pop(tid, None)
    _CANCELLED_TIDS.add(tid)
    # a Word ended while it was opening a file leaves a crash record
    # naming that file, and the next Word to open it stops to ask about it.
    # Removed now, while this worker still holds the COM lock so no other
    # Word of this server can start and pick the record up first; and once
    # more after the worker has unwound. Bound to the PID(s) this call ended,
    # with the owned paths carried across the two passes.
    cleared, owned = _clear_crash_records(handed, before, ended)
    _note(f"{name} outran its timeout, so the server ended the hidden Word it had "
          f"started for it ({', '.join(map(str, ended))}) and cancelled the call.")
    _serial.record_outcome_override(name, ok=False, error_code="APP_BLOCKED",
                                    cancelled=True)
    done.wait(CANCEL_JOIN_S)
    more, owned = _clear_crash_records(handed, before, ended, owned)
    cleared += more
    if done.is_set():
        _CANCELLING.discard(tid)
    if cleared:
        _note(f"{name}: removed {len(cleared)} crash or recovery record(s) that ending its "
              "hidden Word left in Word's settings, so the next open of those files does not "
              "stop to ask and the next Word start does not offer them as recovered.")
    return ended


def _bounded_op(name: str, default: float):
    """Public-function wrapper: adds a tunable timeout parameter and runs
    the body via _run_bounded (which serializes). Marks the function for
    the entry-point coverage audit."""

    def deco(fn):
        @functools.wraps(fn)
        def wrapper(*args, timeout: float = default, **kwargs):
            try:
                timeout = float(timeout)
            except (TypeError, ValueError):
                raise WordMcpError(
                    f"timeout must be a number of seconds, got {timeout!r}"
                ) from None
            if not 5 <= timeout <= 3600:
                raise WordMcpError(
                    "timeout must be between 5 and 3600 seconds"
                )
            return _run_bounded(name, timeout, lambda: fn(*args, **kwargs))

        wrapper._com_serialized = name
        wrapper._com_bounded = default
        return wrapper

    return deco


def _open_in_running_word(path) -> bool:
    """Is this file open in ANY running Word instance? (primary instance
    scan + ROT file-moniker scan; read-only, best-effort). Guards the
    invisible-open name-collision cascade from the stress report: opening
    a second copy of an open document triggers Word's same-name dialog."""
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return False
    pythoncom.CoInitialize()
    target = str(Path(path).resolve()).lower()
    try:
        with contextlib.suppress(Exception):
            app = win32com.client.GetActiveObject("Word.Application")
            for doc in app.Documents:
                if doc.FullName.lower() == target:
                    return True
        with contextlib.suppress(Exception):
            for _, _moniker, name in _rot.iter_entries(pythoncom):
                if name == target:
                    return True
        return False
    finally:
        pythoncom.CoUninitialize()


def _refuse_unopenable(*paths) -> None:
    """Every hidden-Word route calls this on every file it will
    hand to Word, BEFORE Word starts. An encrypted file (password to open)
    makes Word stop and ask in a dialog that DisplayAlerts does not suppress;
    in the server's invisible Word that dialog appeared on the user's
    desktop. Such a file is refused here instead, with the same remedy file
    mode gives. So is a file Word holds a crash record for.

    Measured on a private desktop with Word-made files: a
    password to modify or "read-only recommended" no longer refuses here.
    Word opens such a file with no dialog wherever the route only reads it
    (validate, export_pdf, compare, combine, readability, a file merged in
    after the first). The routes that write need more, and call
    _refuse_write_protected themselves."""
    from ..core.package import refuse_if_encrypted

    for raw in paths:
        refuse_if_encrypted(Path(raw))
    _refuse_crash_recorded(*paths)


def _refuse_write_protected(*paths, kinds=("password_to_modify", "read_only_recommended"),
                            why: str = "this call saves it in place") -> None:
    """The write protections a route that WRITES cannot pass,
    refused before Word starts. Measured with Word-made files: Word opens a
    read-only-recommended file read-only without asking, and saving it in
    place then stops at Word's Save As dialog in the hidden Word
    (com_refresh_fields, and a merge, whose output starts as a copy of its
    first file). A file with a password to modify does not open for editing
    at all ("Command failed"), so every route that opens for editing refuses
    it with this remedy instead."""
    from ..core.errors import DocumentProtected
    from ..core.package import write_protection

    for raw in paths:
        p = Path(raw)
        wp = write_protection(p) or {}
        hit = [k for k in kinds if wp.get(k)]
        if not hit:
            continue
        what = ("has a password to modify" if "password_to_modify" in hit
                else "is marked read-only recommended")
        raise DocumentProtected(
            f"{p.name} {what}, so Word opens it only read-only, and {why}. The user can "
            "remove it in Word (File, Save As, Tools, General Options: clear Password to "
            f"modify and Read-only recommended). {NEEDS_THE_PERSON} The file-mode tools "
            "work on it as it is."
        )


def _established_writable(doc) -> bool | None:
    """Did Word confirm this open document is writable? True (ReadOnly read
    as False), False (read as True), or None when the property could not be
    read at all. A read that FAILS is
    not writable. The old backstop defaulted to writable and swallowed the
    exception, so an unreadable COM state passed as writable and the save
    ran into Word's Save As dialog."""
    try:
        return not bool(doc.ReadOnly)
    except Exception:  # noqa: BLE001 - unreadable is unknown, never "writable"
        return None


def _refuse_if_opened_read_only(doc, path) -> None:
    """Backstop: a document a route will save in place is
    allowed to the save only when Word has CONFIRMED it is writable. Word
    opening it read-only all the same (a write protection the pre-check
    cannot read, in a Strict, flat XML or RTF file; or a read-only file) is
    refused before the save, which would otherwise stop at Word's Save As
    dialog; and so is a writable state that could not be established, because
    an unreadable ReadOnly must never be treated as writable."""
    from ..core.errors import DocumentProtected

    writable = _established_writable(doc)
    if writable is True:
        return
    if writable is False:
        raise DocumentProtected(
            f"Word opened {Path(path).name} read-only (it is marked read-only recommended, "
            "has a password to modify, or cannot be written), so the change cannot be saved "
            "in place and nothing was saved. The user can clear Password to modify and "
            "Read-only recommended in Word (File, Save As, Tools, General Options), or make "
            f"the file writable. {NEEDS_THE_PERSON}"
        )
    raise DocumentProtected(
        f"Word did not report whether {Path(path).name} is writable, so the change was not "
        "saved rather than risk a save that stops at Word's Save As dialog. Close any open "
        "copy of the file in Word and retry; if it opens read-only in Word, make it writable "
        "there first. The file-mode tools work on it as it is."
    )


def _refuse_crash_recorded(*paths) -> None:
    """Word keeps a crash record for a file whose open a Word
    did not survive, and asks before opening it again ("caused a serious
    error. Do you still want to open it?"), a modal question DisplayAlerts
    does not suppress. Every path a hidden Word is about to be handed is
    checked against those records first (com/resiliency.py), so the question
    never reaches the hidden Word.

    While a Word is OPENING a file it keeps a
    StartupItems value naming it; that is not a crash. When the only record
    for a path is a StartupItems value whose writer PID is a Word running
    right now, the file is being opened, not broken, so the answer is busy
    (retry when it has opened), never "caused a serious error"."""
    from ..core.errors import CrashRecorded

    live = _winword_pids()  # None when the table could not be read: then unknown
    for raw in paths:
        recs = _res.naming(raw)
        if not recs:
            continue
        # A pending open (a StartupItems value whose writer is a live Word) is
        # not a crash; a DisabledItems value, or a StartupItems value whose
        # writer is gone, is.
        opening = [r for r in recs if r["kind"] == "StartupItems"
                   and live is not None and r["pid"] in live]
        a_real_crash = [r for r in recs if r not in opening]
        if a_real_crash:
            name = Path(raw).name
            raise CrashRecorded(
                f"Word has recorded that {name} caused a serious error the "
                "last time it was opened, so Word would stop to ask before opening it "
                "again, and this server's hidden Word cannot answer. Word's question is: "
                f"\"The last time you opened '{name}', it caused a serious error. Do you "
                "still want to open it?\" The user can open the file in Word once and "
                f"answer Yes; that clears Word's record. {NEEDS_THE_PERSON} The "
                "file-mode tools work on it as it is."
            )
        if opening:
            raise WordBusy(
                f"{Path(raw).name} is being opened in Word right now, so this operation "
                "cannot open its own copy yet. Wait for it to finish opening and retry; "
                "if it is open in your Word, save and close it first (com_save_document "
                "with close=true)."
            )


#: Belt and braces: Word raises "the password is incorrect" for a
#: protected file when it is given a password, and PROMPTS when it is given
#: none. No real file uses this value.
_NO_PASSWORD = "ks4w-not-a-password-7f3c"


def _open(app, path: Path, *, read_only: bool):
    """Open a document in this invisible Word.

    Routed through callargs because a keyword argument here does not
    survive the trip: pywin32 drops it when it is bound late, and this
    call is exactly where that mattered, since read_only silently became
    false on every machine with no makepy cache.
    """
    # Backstop: the routes check before Word starts; this is the one
    # place every hidden-Word open passes, so a path is checked again here,
    # and recorded as handed to Word before Word sees it.
    _refuse_crash_recorded(path)
    _hand_to_word(path)
    snap = _serial.lock_snapshot().get("current_op") or {}
    _HELD_BY_SERVER[_path_key(path)] = (snap.get("name") or "a Word operation",
                                        threading.get_ident())
    doc = _args.call(
        app.Documents.Open, "Documents.Open",
        FileName=str(path.resolve()),
        ConfirmConversions=False,
        ReadOnly=read_only,
        AddToRecentFiles=False,
        PasswordDocument=_NO_PASSWORD,
        PasswordTemplate=_NO_PASSWORD,
        WritePasswordDocument=_NO_PASSWORD,
        WritePasswordTemplate=_NO_PASSWORD,
        OpenAndRepair=False,
    )
    if doc is None:
        # Word answered without a document and without an error. Seen for a
        # file under a folder named like a device (COM1 to COM9), which
        # Word cannot open; the callers' cleanup then failed on nothing.
        raise WordMcpError(
            f"Word opened nothing for {path.name} and gave no reason, so nothing was "
            "changed. Word cannot open a file under a folder named like a device "
            "(COM1 to COM9, LPT1 to LPT9); move the file or rename that folder, then retry."
        )
    return doc


def word_status() -> dict:
    """Is Word installed / running, and which documents are open in the USER's
    Word instance (best effort via the running-object table)? Uses a bounded
    lock acquire so a long-running COM operation cannot hang the status
    probe; when the lock is busy the probe is skipped and says so."""
    out = {"word_running": False, "open_documents": []}
    if not _serial.acquire(timeout=2.0):
        out["note"] = (
            "COM serialization lock held by a running operation; process "
            "state not probed"
        )
        return out
    try:
        try:
            import pythoncom
            import win32com.client

            pythoncom.CoInitialize()
            try:
                app = win32com.client.GetActiveObject("Word.Application")
                out["word_running"] = True
                for doc in app.Documents:
                    out["open_documents"].append(doc.FullName)
            except Exception:
                pass
            finally:
                pythoncom.CoUninitialize()
        except ImportError:
            out["error"] = "pywin32 not installed"
        return out
    finally:
        _serial.release()


word_status._com_serialized = "com_word_status"  # bounded try-acquire form


# wdStoryType -> the name reported in fields_by_story.
_STORY_NAMES = {
    1: "body",
    2: "footnotes",
    3: "endnotes",
    4: "comments",
    5: "text_frames",
    6: "even_pages_header",
    7: "primary_header",
    8: "even_pages_footer",
    9: "primary_footer",
    10: "first_page_header",
    11: "first_page_footer",
}


def _merge_counts(a: dict, b: dict) -> dict:
    """Per-story field counts across two update passes over the SAME fields:
    the larger count per story, never the sum."""
    return {k: max(a.get(k, 0), b.get(k, 0)) for k in set(a) | set(b)}


def _update_every_story(doc) -> dict:
    """Update fields in EVERY story, walking NextStoryRange so each
    section's header and footer is reached and not just the first story of
    each type. Returns per-story field counts."""
    counts: dict[str, int] = {}
    for story in doc.StoryRanges:
        rng = story
        hops = 0
        while rng is not None and hops < 500:
            hops += 1
            try:
                story_type = int(rng.StoryType)
            except Exception:
                story_type = 0
            name = _STORY_NAMES.get(story_type, f"story_{story_type}")
            try:
                n = int(rng.Fields.Count)
                if n:
                    rng.Fields.Update()
                    counts[name] = counts.get(name, 0) + n
            except Exception:
                pass  # a story that refuses enumeration blocks nothing
            try:
                rng = rng.NextStoryRange
            except Exception:
                rng = None
    return counts


def refresh_fields(path: str, *, timeout: float = COM_DEFAULT_TIMEOUT_S) -> dict:
    """Open invisibly, update every field in every story (body, headers,
    footers, notes, text frames), update TOC-family tables explicitly,
    save, close. This is the immediate alternative to the update-on-open
    flag.

    The document's write lock is held from before Word opens it until
    Word's copy is in place, the document is backed up first, and it keeps
    its ACL, creation time and Mark of the Web (see _writing)."""
    path = check_path(path, "refresh fields")
    p = Path(path)
    _require_file(p)
    with _writing(p, output=False) as staged:
        _refuse_unopenable(p)
        _refuse_write_protected(p, why="this call saves the refreshed fields into it")
        # Word silently refuses to update fields in a protected document.
        from ..core.package import DocxPackage
        from ..ops.protection import get_protection

        state = get_protection(DocxPackage(p))
        if state.get("protected"):
            raise WordMcpError(
                f"document is protected (edit={state.get('edit')}); Word will not "
                "update fields under protection; lift it first (word_document "
                "set_document_protection protection='none'), refresh, then re-protect"
            )
        _work_copy(p, staged)
        was = _last_modified_by(p)
        result = _refresh_fields_in_word(p, staged, timeout=timeout)
    result["saved"] = str(p)
    _report_last_modified_by(result, was, _last_modified_by(p))
    return _warned(result)


def _last_modified_by(path) -> str | None:
    """The name docProps/core.xml records as the last person to save the
    file, or None (no name, or a file that is not a plain package)."""
    import re
    import zipfile

    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("docProps/core.xml").decode("utf-8", "replace")
    except Exception:  # noqa: BLE001 - unreadable: nothing to report
        return None
    m = re.search(r"<cp:lastModifiedBy>(.*?)</cp:lastModifiedBy>", xml, re.S)
    if not m:
        return None
    from xml.sax.saxutils import unescape

    return unescape(m.group(1)).strip() or None


def _report_last_modified_by(result: dict, was: str | None, now: str | None) -> None:
    """Say so when a save through Word changed who the file records as its
    last editor (docProps lastModifiedBy): Word writes its own user name
    there, and combine reads that name for unmarked changes."""
    if was != now:
        result["last_modified_by_changed"] = {"from": was, "to": now}


_mark_bridge_entry(refresh_fields, "com_refresh_fields", COM_DEFAULT_TIMEOUT_S)


@_bounded_op("com_refresh_fields", default=COM_DEFAULT_TIMEOUT_S)
def _refresh_fields_in_word(p: Path, staged: Path) -> dict:
    """refresh_fields' Word part: update the byte copy of `p` at `staged`
    and save it in place (its own format, its links as stored)."""
    _refuse_unopenable(p)  # again, under the COM lock, right before Word starts
    with _word() as app:
        doc = _open(app, staged, read_only=False)
        try:
            _refuse_if_opened_read_only(doc, p)  # never into Save As
            by_story = _update_every_story(doc)
            for i in range(1, doc.TablesOfContents.Count + 1):
                doc.TablesOfContents(i).Update()
            for i in range(1, doc.TablesOfFigures.Count + 1):
                doc.TablesOfFigures(i).Update()
            toc_count = doc.TablesOfContents.Count
            tof_count = doc.TablesOfFigures.Count
            # Page-dependent fields (PAGE, NUMPAGES, PAGEREF) resolve off the
            # layout, so repaginate and update the page furniture again.
            with contextlib.suppress(Exception):
                doc.Repaginate()
            by_story = _merge_counts(by_story, _update_every_story(doc))
            _deadline.commit_or_raise("the field refresh")  # before Word saves
            doc.Save()
        finally:
            doc.Close(_WD_DO_NOT_SAVE)
    return {
        "fields_refreshed": True,
        "tocs_updated": toc_count,
        "tables_of_figures_updated": tof_count,
        "fields_by_story": by_story,
    }


def export_pdf(path: str, pdf_path: str | None = None, *, overwrite: bool = False,
               timeout: float = COM_DEFAULT_TIMEOUT_S) -> dict:
    """Export to PDF via Word (highest fidelity available on this machine).
    A PDF already at the output path is refused unless overwrite is true.
    Word writes a private copy that then replaces the PDF, so a PDF already
    there keeps its ACL, creation time and Mark of the Web."""
    path = check_path(path, "PDF export source")
    if pdf_path:
        pdf_path = check_path(pdf_path, "PDF export output")
    _outguard(pdf_path or str(Path(path).with_suffix(".pdf")), path, purpose="export the PDF")
    p = Path(path)
    _require_file(p)
    _refuse_unopenable(p)
    out = Path(pdf_path) if pdf_path else p.with_suffix(".pdf")
    from ..core.safesave import exists_after_swap

    if not overwrite and exists_after_swap(out):
        # Refused before Word starts, with nothing written. The same
        # type the other output writers raise, which the envelope maps to CONFLICT.
        raise FileExistsError(
            f"{out} already exists; refusing to overwrite it. Pass overwrite:true "
            "to replace it.")
    # No write lock and no backup slot: the server never edits a PDF.
    with _writing(out, lock=False, backup=False, check=_check_pdf) as staged:
        _export_pdf_in_word(p, staged, out, timeout=timeout)
    return _warned({"pdf": str(out), "bytes": out.stat().st_size})


_mark_bridge_entry(export_pdf, "com_export_pdf", COM_DEFAULT_TIMEOUT_S)


def _check_pdf(copy: Path) -> None:
    with open(copy, "rb") as fh:
        if fh.read(5) != b"%PDF-":
            raise WordMcpError("Word reported success but the file it wrote is not a PDF")


@_bounded_op("com_export_pdf", default=COM_DEFAULT_TIMEOUT_S)
def _export_pdf_in_word(p: Path, staged: Path, out: Path) -> dict:
    _refuse_unopenable(p)  # again, under the COM lock, right before Word starts
    with _word() as app:
        doc = _open(app, p, read_only=True)
        try:
            _deadline.commit_or_raise("the PDF export")  # before Word saves
            _hand_to_word(staged)
            _args.call(
                doc.SaveAs2, "Document.SaveAs2",
                FileName=str(staged.resolve()), FileFormat=_WD_FORMAT_PDF,
                AddToRecentFiles=False,
            )
        finally:
            doc.Close(_WD_DO_NOT_SAVE)
    return {"pdf": str(out)}  # names the output in last_op


def _accept_in_memory(doc) -> int:
    """Accept every tracked change in an open (read-only, never saved)
    document; returns how many there were."""
    try:
        n = int(doc.Revisions.Count)
    except Exception:  # noqa: BLE001 - nothing readable, nothing to accept
        return 0
    if n:
        with contextlib.suppress(Exception):
            doc.TrackRevisions = False
        doc.Revisions.AcceptAll()
    return n


def compare_documents(
    original_path: str,
    revised_path: str,
    output_path: str | None = None,
    *,
    author: str | None = None,
    timeout: float = COM_DEFAULT_TIMEOUT_S,
) -> dict:
    """Word-native compare: produces a NEW document where every difference
    between original and revised appears as a tracked change. Neither input is
    modified. Perfect for diffing two DTG versions of a draft. An existing
    output is backed up first and keeps its ACL, creation time and Mark of
    the Web (see _writing)."""
    if not author:
        from ..core import authorship as _authorship

        author = _authorship.for_file(None)  # the name every other edit signs with
    original_path = check_path(original_path, "compare original")
    revised_path = check_path(revised_path, "compare revised")
    if output_path:
        output_path = check_path(output_path, "compare output")
        _outguard(output_path, original_path, revised_path, purpose="write the comparison")
    orig = Path(original_path)
    rev = Path(revised_path)
    for p in (orig, rev):
        _require_file(p)
    _refuse_unopenable(orig, rev)
    out = (
        Path(output_path)
        if output_path
        else rev.with_name(f"{rev.stem}_COMPARE{rev.suffix}")
    )
    with _writing(out) as staged:
        accepted = _compare_in_word(orig, rev, staged, out, author, timeout=timeout)["accepted"]
    from ..core.package import DocxPackage
    from ..ops.read import revision_summary

    summary = revision_summary(DocxPackage(out))
    out_dict = {"comparison": str(out), "revisions": summary}
    had = {k: v for k, v in accepted.items() if v}
    if had:
        out_dict["inputs_had_tracked_changes"] = had
        out_dict["compared_as_if_accepted"] = True
    return _warned(out_dict)


_mark_bridge_entry(compare_documents, "com_multi_document", COM_DEFAULT_TIMEOUT_S)


@_bounded_op("com_multi_document", default=COM_DEFAULT_TIMEOUT_S)
def _compare_in_word(orig: Path, rev: Path, staged: Path, out: Path, author: str) -> dict:
    _refuse_unopenable(orig, rev)  # again, under the COM lock, right before Word starts
    with _word() as app:
        doc_a = _open(app, orig, read_only=True)
        doc_b = _open(app, rev, read_only=True)
        try:
            # Word asks "compare as if all changes were
            # accepted?" when an input holds tracked changes, a modal prompt
            # in a hidden Word that nobody can answer. Accepting them in the
            # in-memory copies (both opened read-only, closed unsaved) is
            # exactly what that prompt offers, so Word never asks.
            accepted = {orig.name: _accept_in_memory(doc_a),
                        rev.name: _accept_in_memory(doc_b)}
            result = _args.call(
                app.CompareDocuments, "Application.CompareDocuments",
                OriginalDocument=doc_a,
                RevisedDocument=doc_b,
                Destination=2,  # wdCompareDestinationNew
                Granularity=1,  # wdGranularityWordLevel
                CompareFormatting=True,
                CompareTables=True,
                CompareFootnotes=True,
                CompareHeaders=True,
                CompareFields=False,
                RevisedAuthor=author,
            )
            _deadline.commit_or_raise("the comparison")  # before Word saves
            _save_as_word(result, staged)
            result.Close(_WD_DO_NOT_SAVE)
        finally:
            doc_a.Close(_WD_DO_NOT_SAVE)
            doc_b.Close(_WD_DO_NOT_SAVE)
    if not staged.exists():
        raise WordMcpError("Word reported success but produced no output")
    # a signed-in Word ignores RevisedAuthor and signs every compare
    # revision with the account's name. The output is a new file of our
    # own, so its revisions are signed with the author asked for.
    _sign_revisions(staged, author)
    # "comparison" names the output in com_word_status's last_op.
    return {"accepted": accepted, "comparison": str(out)}


@_bounded_op("com_validate_opens_clean", default=60.0)
def validate_opens_clean(path: str) -> dict:
    """Open in invisible Word and confirm no repair/recovery path triggers.

    Name-collision guard (stress report bug 6): when the file is ALREADY
    open in a running Word, no second invisible copy is opened — the check
    routes to the open document (which by definition opened clean) and
    says so, instead of triggering Word's same-name dialog cascade."""
    path = check_path(path, "validate opens clean")
    p = Path(path)
    _require_file(p)
    _refuse_unopenable(p)
    if _open_in_running_word(p):
        pythoncom, app, doc = _find_open_document(str(p))
        try:
            paragraphs = doc.Paragraphs.Count
            words = int(doc.ComputeStatistics(0))  # wdStatisticWords
        finally:
            del doc, app  # the apartment stays
        return {
            "opens_clean": True,
            "paragraphs": paragraphs,
            "words": words,
            "note": (
                "document is OPEN in Word: the verdict reflects the open "
                "copy (unsaved changes included); no second invisible copy "
                "was opened, avoiding Word's same-name dialog"
            ),
        }
    with _word() as app:
        try:
            doc = _open(app, p, read_only=True)
        except Exception as exc:
            return {"opens_clean": False, "error": str(exc)}
        try:
            paragraphs = doc.Paragraphs.Count
            # NEVER doc.Words.Count: it counts punctuation runs and paragraph
            # marks as "words" (~18% high on real prose).
            # ComputeStatistics(wdStatisticWords) is the number Word's own
            # status bar shows.
            words = int(doc.ComputeStatistics(0))  # wdStatisticWords
        finally:
            doc.Close(_WD_DO_NOT_SAVE)
    return {"opens_clean": True, "paragraphs": paragraphs, "words": words}


def merge_documents(
    paths: list[str],
    output_path: str,
    *,
    section_break_between: bool = True,
    timeout: float = COM_DEFAULT_TIMEOUT_S,
) -> dict:
    """Merge documents in order into one file through Word's InsertFile.

    Each file keeps its own sections: page size and margins, headers and
    footers, and page numbering (the files after the first used
    to run on inside the first file's last section, so a manuscript's body
    took the front matter's margin and roman numbering). With
    section_break_between every file starts on a new page; without it a file
    starts the way its own first section says, so the chapters split_document
    wrote come back with the original page flow. A join never adds an empty
    paragraph or a blank page. Styles: where two files define a style of the
    same name, the first file's definition governs (Word's InsertFile).

    An existing output is backed up first and keeps its ACL, creation time
    and Mark of the Web (see _writing)."""
    if len(paths) < 2:
        raise WordMcpError("give at least two documents to merge")
    paths = [check_path(p, "merge input") for p in paths]
    output_path = check_path(output_path, "merge output")
    _outguard(output_path, *paths, purpose="write the merge")
    srcs = [Path(p) for p in paths]
    for p in srcs:
        _require_file(p)
    _refuse_unopenable(*srcs)
    # the merged document starts as a copy of the first file and is
    # saved in place, so that file's write protection would stop the save.
    _refuse_write_protected(
        srcs[0], why="the merge starts from a copy of it and saves into that copy")
    out = Path(output_path)
    # the merge opens its OUTPUT in the hidden Word, so a crash record
    # naming the output path would stop it too; checked before anything is
    # written.
    _refuse_crash_recorded(out)
    with _writing(out) as staged_out:
        info = _merge_in_word(srcs, out, staged_out, section_break_between, timeout=timeout)
    from ..core.package import DocxPackage as _Pkg
    from ..ops.furniture import _sect_prs

    merged = _Pkg(out)
    result = {
        "merged": [str(p) for p in srcs],
        "output": str(out),
        "paragraphs": len(merged.body().findall(".//" + _qn_w("p"))),
        "sections": len(_sect_prs(merged)),
        "each_file_starts": "on a new page" if section_break_between
        else "as its own first section says",
    }
    if info["tidy"]:
        result["joins"] = info["tidy"]
    if info["sources_merged"]:
        result["bibliography_sources_carried"] = info["sources_merged"]
    return _warned(result)


_mark_bridge_entry(merge_documents, "com_multi_document", COM_DEFAULT_TIMEOUT_S)


@_bounded_op("com_multi_document", default=COM_DEFAULT_TIMEOUT_S)
def _merge_in_word(srcs: list, out: Path, staged_out: Path, section_break_between: bool) -> dict:
    """merge_documents' Word part: build the merge in a work folder beside
    the output and move the finished file to `staged_out`."""
    _refuse_unopenable(*srcs)  # again, under the COM lock, before Word starts
    # Merging into a NEW Word document gave the result
    # Word's Normal template: every chapter's Normal and heading styles were
    # replaced by Calibri 11 and the first file's section setup (roman
    # front-matter numbering) was lost, though the text arrived. The merge
    # now starts from a copy of the FIRST file, so its styles, theme and
    # sections govern, and inserts the others after it. The copy is written
    # as the kind the output's name says.
    from ..core import doctype as _dt

    import shutil as _shutil

    # the merge is built entirely in a
    # staged file inside the work folder and only moved onto the output when
    # every step (the read-only backstop, Word's save, the tidy pass) has
    # succeeded. An existing output is therefore never touched until success,
    # so a refusal (a read-only first file, a Word error) leaves it exactly as
    # it was, and "nothing was saved" is true. The work folder sits beside the
    # output so a sandboxed server may write it, and the moves stay on one
    # volume.
    _deadline.commit_or_raise("the merge")  # the staged output is written from here on
    work = _make_work_folder(out.parent)
    staged = work / f"output{out.suffix}"
    _MERGE_WORK[threading.get_ident()] = str(work)  # the drain cleans it if we are ended
    try:
        # Each input's relative links are rewritten to name the same files
        # from the output's folder (core/linkbase.py); Word's in-place save
        # below keeps them as written.
        from ..core import linkbase as _linkbase

        for path in [staged, *(work / f"{i:03d}.docx" for i in range(1, len(srcs)))]:
            _refuse_long_word_path(path, out)
        payload, _report = _dt.conform_bytes(srcs[0].read_bytes(), staged)
        payload, _n = _linkbase.rebase(payload, srcs[0].parent, out.parent)
        staged.write_bytes(payload)
        _prepare_merge_input(staged, 0)
        firsts: list = [None]  # the first file is opened, not inserted
        copies = []
        for i, src in enumerate(srcs[1:], start=1):
            copy = work / f"{i:03d}.docx"
            copy.write_bytes(_linkbase.rebase(src.read_bytes(), src.parent, out.parent)[0])
            firsts.append(_prepare_merge_input(copy, i))
            copies.append(copy)
        with _word() as app:
            doc = _open(app, staged, read_only=False)
            try:
                _refuse_if_opened_read_only(doc, srcs[0])  # never into Save As
                for copy in copies:
                    # A section break, then the file into the empty section
                    # after it: with its own last section closed (above),
                    # Word brings every section of the file along. After a
                    # plain page break the file ran on inside the previous
                    # file's last section, and its first section break took
                    # over the content before it.
                    rng = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
                    rng.InsertBreak(2)  # wdSectionBreakNextPage
                    rng = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
                    _hand_to_word(copy)  # Word opens it to insert it
                    rng.InsertFile(str(copy.resolve()))
                doc.Save()
            finally:
                doc.Close(_WD_DO_NOT_SAVE)
        tidy = _tidy_merge(staged, firsts, new_page=section_break_between)
        if not staged.exists():
            raise WordMcpError("Word reported success but produced no output")
        # Word's InsertFile does not carry the customXml bibliography store;
        # union the inputs' sources into the merged output ourselves.
        sources_merged = _merge_bibliography_stores(staged, srcs)
        import os as _os
        _os.replace(staged, staged_out)  # the caller puts it in place of the output
    finally:
        _MERGE_WORK.pop(threading.get_ident(), None)
        _shutil.rmtree(work, ignore_errors=True)
    return {"tidy": tidy, "sources_merged": sources_merged, "output": str(out)}


# ------------------------------------------------ merge: whole sections
#
# Word's InsertFile brings a file's sections along (page setup, headers,
# footers, numbering) only when the file HAS a section break: a file with
# one section (every chapter split_document writes) arrives as bare content
# in the section it is inserted into, which is why a merged manuscript's
# body took the front matter's margin and roman numbering. Each input
# therefore goes in through a copy whose last section is closed by its own
# section break, with two bookmarks marking where its content starts and
# ends. Even then Word gives a file's FIRST section the page setup of the
# section it went into (its headers and footers it keeps; measured on Word
# 16 with three files of different margins), so that section's page setup
# is put back from the file afterwards, and the merge's own leftovers
# between the marks go.

#: How many fresh names a merge tries for its work folder (a clash is rare).
_WORK_FOLDER_TRIES = 16


def _make_work_folder(parent: Path) -> Path:
    """A fresh folder for a merge's work files beside its output, made with a
    plain mkdir so it takes the folder's own permissions, as every other
    file this server writes does.

    tempfile.mkdtemp asks Windows for an owner-only folder (mode 0o700). In
    a folder where users may write but not change permissions (OWNER RIGHTS:
    Modify) Windows refuses that, mkdtemp takes the refusal for a name clash
    and tries again up to 2,147,483,647 times, and the merge held Word and
    the COM lock until the server restarted. Here a name clash gets
    a bounded number of new names, and a refusal answers at once."""
    import os
    import uuid

    for _ in range(_WORK_FOLDER_TRIES):
        work = parent / f".ks4w-merge-{uuid.uuid4().hex[:12]}"
        try:
            os.mkdir(work)
        except FileExistsError:
            continue
        except PermissionError as exc:
            why = (exc.strerror or "access is denied").rstrip(".").lower()
            raise WordMcpError(
                f"Nothing was merged: Windows did not let the server create the working folder "
                f"the merge needs beside the output, in {parent} ({why}). Choose an output in a "
                "folder where you can create folders, then retry.") from None
        return work
    raise WordMcpError(
        f"Nothing was merged: the server could not find a free name for the merge's working "
        f"folder in {parent} after {_WORK_FOLDER_TRIES} tries. Retry.")


_MERGE_MARK = "_ks4wMerge"


def _mark(p, name: str, bid: int, *, at_start: bool) -> None:
    from lxml import etree as _et

    from ..core.package import qn

    start = _et.Element(qn("w:bookmarkStart"))
    start.set(qn("w:id"), str(bid))
    start.set(qn("w:name"), name)
    end = _et.Element(qn("w:bookmarkEnd"))
    end.set(qn("w:id"), str(bid))
    if at_start:
        ppr = p.find(qn("w:pPr"))
        at = 0 if ppr is None else list(p).index(ppr) + 1
        p.insert(at, end)
        p.insert(at, start)
    else:
        p.append(start)
        p.append(end)


def _prepare_merge_input(path: Path, index: int):
    """In place (a copy): close the last section with a section break on
    the last paragraph, end the body in one empty paragraph, and mark the
    content's first and last paragraph. Returns a copy of the file's first
    section properties (what its first section must have in the merge)."""
    import copy as _copy

    from lxml import etree as _et

    from ..core.package import DocxPackage, qn

    pkg = DocxPackage(path)
    body = pkg.body()
    blocks = [c for c in body if _et.QName(c).localname in ("p", "tbl", "sdt")]
    final = body.find(qn("w:sectPr"))
    if not blocks or final is None:
        return None
    last = blocks[-1]
    if _et.QName(last).localname != "p" or \
            last.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None:
        last = _et.Element(qn("w:p"))
        blocks[-1].addnext(last)
    ppr = last.find(qn("w:pPr"))
    if ppr is None:
        ppr = _et.Element(qn("w:pPr"))
        last.insert(0, ppr)
    ppr.append(_copy.deepcopy(final))
    final.addprevious(_et.Element(qn("w:p")))
    first = blocks[0]
    if _et.QName(first).localname != "p":
        first = next(first.iter(qn("w:p")), None)
    if first is not None:
        _mark(first, f"{_MERGE_MARK}Start{index}", 990000 + 2 * index, at_start=True)
    _mark(last, f"{_MERGE_MARK}End{index}", 990001 + 2 * index, at_start=False)
    first_props = next((p.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") for p in body.findall(qn("w:p"))
                        if p.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None), None)
    pkg.mark_dirty()
    pkg.save(do_backup=False)
    return _copy.deepcopy(first_props) if first_props is not None else None


def _top_block(el, body):
    while el is not None and el.getparent() is not body:
        el = el.getparent()
    return el


def _tidy_merge(out: Path, firsts: list, *, new_page: bool) -> dict:
    """After the Word merge: between each file's end mark and the next
    file's start mark only the merge's own empty paragraphs (and section
    breaks) stand; they go. With new_page, a file whose first section would
    run on from the previous page starts a new page. Where a file starts on
    a new page anyway, page breaks at the end of the file before it and at
    its own start go, so a join never makes a blank page. The last file's
    section becomes the document's own, and the marks go. Returns what
    changed, or why the joins were left as Word wrote them. firsts[i] is
    file i's own first section properties (None for the first file, which
    Word opened rather than inserted)."""
    from ..core.package import DocxPackage, qn
    from ..ops.pageflow import (
        _local,
        is_empty_paragraph,
        section_start,
        set_section_start,
        strip_leading_page_breaks,
        strip_trailing_page_breaks,
    )

    pkg = DocxPackage(out)
    body = pkg.body()
    marks = {}
    for bm in body.iter(qn("w:bookmarkStart")):
        name = bm.get(qn("w:name")) or ""
        if name.startswith(_MERGE_MARK):
            marks[name[len(_MERGE_MARK):]] = bm
    count = len(firsts)
    starts = [marks.get(f"Start{i}") for i in range(1, count)]
    ends = [marks.get(f"End{i}") for i in range(count)]
    report = {"merge_paragraphs_removed": 0, "page_breaks_removed": 0,
              "files_moved_to_a_new_page": 0, "first_sections_restored": 0}
    ok = all(m is not None for m in starts + ends)
    if ok:
        for i in range(1, count):
            first = _top_block(starts[i - 1], body)
            prev_end = _top_block(ends[i - 1], body)
            own = firsts[i]
            sp = _governing_sect_pr(first, body)
            if own is not None and sp is not None:
                _restore_page_setup(sp, own)
                report["first_sections_restored"] += 1
            node = first.getprevious()
            while node is not None and node is not prev_end:
                before = node.getprevious()
                if _local(node) == "p" and is_empty_paragraph(node):
                    body.remove(node)
                    report["merge_paragraphs_removed"] += 1
                node = before
            sp = _governing_sect_pr(first, body)
            if sp is not None:
                start = section_start(sp)
                if new_page and start == "continuous":
                    set_section_start(sp, "nextPage")
                    report["files_moved_to_a_new_page"] += 1
                    start = "nextPage"
                if start == "nextPage":
                    if _local(prev_end) == "p":
                        report["page_breaks_removed"] += strip_trailing_page_breaks(prev_end)
                    if _local(first) == "p":
                        report["page_breaks_removed"] += strip_leading_page_breaks(first)
        last_end = _top_block(ends[-1], body)
        node = last_end.getnext()
        while node is not None and _local(node) == "p" and is_empty_paragraph(node) \
                and node.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is None:
            nxt = node.getnext()
            body.remove(node)
            report["merge_paragraphs_removed"] += 1
            node = nxt
        own = last_end.find(f"{qn('w:pPr')}/{qn('w:sectPr')}")
        final = body.find(qn("w:sectPr"))
        if own is not None and final is not None and \
                not [c for c in body if _local(c) in ("p", "tbl", "sdt")
                     and body.index(c) > body.index(last_end)]:
            body.replace(final, own)  # the last file's section is the document's own
    for name, bm in marks.items():
        bid = bm.get(qn("w:id"))
        bm.getparent().remove(bm)
        for end in list(body.iter(qn("w:bookmarkEnd"))):
            if end.get(qn("w:id")) == bid:
                end.getparent().remove(end)
    pkg.mark_dirty()
    pkg.save(do_backup=False)
    if not ok:
        return {"joins_left_as_word_wrote_them": "a file's start or end mark did not survive"}
    return {k: v for k, v in report.items() if v}


def _restore_page_setup(sp, own) -> None:
    """Every section property but the header/footer references, from `own`
    (the file's), into `sp` (the merged section's)."""
    import copy as _copy

    from lxml import etree as _et

    refs = ("headerReference", "footerReference")
    for child in [c for c in sp if _et.QName(c).localname not in refs]:
        sp.remove(child)
    for child in own:
        if _et.QName(child).localname not in refs:
            sp.append(_copy.deepcopy(child))


def _governing_sect_pr(block, body):
    """The section properties governing a top-level body block."""
    from ..core.package import qn

    node = block
    while node is not None:
        if node.tag == qn("w:sectPr"):
            return node
        sp = node.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") if node.tag == qn("w:p") else None
        if sp is not None:
            return sp
        node = node.getnext()
    return None

def _qn_w(local: str) -> str:
    return "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}" + local


#: Revision elements whose w:author names who made the change.
_REVISION_TAGS = ("ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange",
                  "sectPrChange", "tblPrChange", "trPrChange", "tcPrChange",
                  "tblGridChange", "numberingChange", "cellIns", "cellDel", "cellMerge")


def _sign_revisions(out_path, author: str) -> int:
    """Set w:author on every revision element of a file this server just
    produced. Comments keep their own authors."""
    from ..core.package import DocxPackage, qn
    from ..ops.stories import story_parts

    pkg = DocxPackage(out_path)
    changed = 0
    for part in ["word/document.xml", *story_parts(pkg)]:
        if not pkg.has_part(part):
            continue
        root = pkg.root(part)
        hit = False
        for tag in _REVISION_TAGS:
            for el in root.iter(qn(f"w:{tag}")):
                if el.get(qn("w:author")) not in (None, author):
                    el.set(qn("w:author"), author)
                    changed += 1
                    hit = True
        if hit:
            pkg.mark_dirty(part)
    if changed:
        pkg.save(do_backup=False)
    return changed


def _merge_bibliography_stores(out_path, src_paths) -> int:
    import copy as _copy

    from ..core.package import DocxPackage
    from ..ops import bibliography as _bib

    collected = []
    seen_tags = set()
    for sp in src_paths:
        try:
            spkg = DocxPackage(sp)
        except Exception:
            continue
        store = _bib._find_store(spkg)
        if not store:
            continue
        for s in spkg.root(store).findall(_bib._bq("Source")):
            tag = s.findtext(_bib._bq("Tag")) or ""
            if tag and tag not in seen_tags:
                seen_tags.add(tag)
                collected.append(_copy.deepcopy(s))
    if not collected:
        return 0
    opkg = DocxPackage(out_path)
    part = _bib._ensure_store(opkg)
    root = opkg.root(part)
    existing = {
        s.findtext(_bib._bq("Tag")) for s in root.findall(_bib._bq("Source"))
    }
    added = 0
    for s in collected:
        if s.findtext(_bib._bq("Tag")) not in existing:
            root.append(s)
            added += 1
    if added:
        opkg.mark_dirty(part)
        opkg.save(do_backup=False)
    return added


def combine_documents(
    original_path: str,
    revised_path: str,
    output_path: str | None = None,
    *,
    author: str | None = None,
    timeout: float = COM_DEFAULT_TIMEOUT_S,
) -> dict:
    """Combine two documents' TRACKED CHANGES into one (Word's Combine, for
    merging two reviewers' edits of the same draft; both authors' revisions
    survive as separate attributions). Distinct from compare, which diffs
    content. `author` labels the differences no reviewer had tracked
    (default: the name every other edit signs with), never a revision that
    already has an author. Word ignores its RevisedAuthor argument and signs
    those differences with the name the revised copy records as its last
    editor (docProps lastModifiedBy), so Word combines a private copy of the
    revised file that records `author` there (_as_last_editor). The answer
    says whether the output's revision authors prove it (author_confirmed:
    every author is one the inputs' tracked changes already had, or
    `author`) and lists them. An existing output is backed up first and
    keeps its ACL, creation time and Mark of the Web (see _writing)."""
    if not author:
        from ..core import authorship as _authorship

        author = _authorship.for_file(None)
    original_path = check_path(original_path, "combine original")
    revised_path = check_path(revised_path, "combine revised")
    if output_path:
        output_path = check_path(output_path, "combine output")
        _outguard(output_path, original_path, revised_path, purpose="write the combination")
    orig = Path(original_path)
    rev = Path(revised_path)
    for p in (orig, rev):
        _require_file(p)
    _refuse_unopenable(orig, rev)
    out = (
        Path(output_path)
        if output_path
        else rev.with_name(f"{rev.stem}_COMBINED{rev.suffix}")
    )
    try:
        known = _revision_authors(orig) | _revision_authors(rev)
    except Exception:  # noqa: BLE001 - an input this reader cannot parse: no proof
        known = None
    with _writing(out) as staged:
        rev_copy = staged.with_name(f"{staged.stem}.revised{rev.suffix}")
        try:
            _work_copy(rev, rev_copy)
            try:
                relabelled = _as_last_editor(rev_copy, author)
            except Exception:  # noqa: BLE001 - Word combines the user's file as it is
                relabelled = False
            _combine_in_word(orig, rev_copy if relabelled else rev, staged, out, author,
                             timeout=timeout)
        finally:
            with contextlib.suppress(OSError):
                rev_copy.unlink()
    from ..core.package import DocxPackage
    from ..ops.read import revision_summary

    summary = revision_summary(DocxPackage(out))
    authors = sorted(_revision_authors(out))
    confirmed = bool(relabelled and known is not None and set(authors) <= known | {author})
    return _warned({"combined": str(out), "revisions": summary,
                    "revision_authors": authors, "author_confirmed": confirmed})


def _revision_authors(path) -> set[str]:
    """Every w:author on a revision element of a .docx (body and stories)."""
    from ..core.package import DocxPackage, qn
    from ..ops.stories import story_parts

    pkg = DocxPackage(path)
    out: set[str] = set()
    for part in dict.fromkeys(["word/document.xml", *story_parts(pkg)]):
        if not pkg.has_part(part):
            continue
        root = pkg.root(part)
        for tag in _REVISION_TAGS:
            for el in root.iter(qn(f"w:{tag}")):
                if el.get(qn("w:author")) is not None:
                    out.add(el.get(qn("w:author")))
    return out


def _as_last_editor(path, author: str) -> bool:
    """Record `author` as the last editor (docProps lastModifiedBy) of the
    private copy at `path`, which Word then combines: Word signs the
    differences no reviewer tracked with that name. False, with the copy
    left as it was, when the copy has no core properties part to hold it."""
    from ..core.package import DocxPackage

    pkg = DocxPackage(path)
    part = "docProps/core.xml"
    if not pkg.has_part(part):
        return False
    root = pkg.root(part)
    cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
    el = root.find(f"{{{cp}}}lastModifiedBy")
    if el is None:
        from lxml import etree

        el = etree.SubElement(root, f"{{{cp}}}lastModifiedBy")
    el.text = author
    pkg.mark_dirty(part)
    pkg.save(do_backup=False)
    return True


_mark_bridge_entry(combine_documents, "com_multi_document", COM_DEFAULT_TIMEOUT_S)


@_bounded_op("com_multi_document", default=COM_DEFAULT_TIMEOUT_S)
def _combine_in_word(orig: Path, rev: Path, staged: Path, out: Path, author: str) -> dict:
    _refuse_unopenable(orig, rev)  # again, under the COM lock, right before Word starts
    with _word() as app:
        doc_a = _open(app, orig, read_only=True)
        doc_b = _open(app, rev, read_only=True)
        try:
            result = _args.call(
                app.MergeDocuments, "Application.MergeDocuments",
                OriginalDocument=doc_a,
                RevisedDocument=doc_b,
                Destination=2,  # wdCompareDestinationNew
                # Word ignores this and signs the untracked differences with
                # the revised copy's last editor (_as_last_editor sets it)
                RevisedAuthor=author,
            )
            _deadline.commit_or_raise("the combination")  # before Word saves
            _save_as_word(result, staged)
            result.Close(_WD_DO_NOT_SAVE)
        finally:
            doc_a.Close(_WD_DO_NOT_SAVE)
            doc_b.Close(_WD_DO_NOT_SAVE)
    return {"output": str(out)}  # names the output in last_op


def _find_open_document(path: str):
    """(pythoncom, app, doc) for a document open in ANY running interactive
    Word instance, else raise.

    Multi-instance aware: GetActiveObject returns only
    whichever instance registered first — and that instance can be busy
    (modal dialog) or simply not the one holding the document. Open
    documents register their full path as a ROT file moniker, so the
    fallback binds the document directly, exactly like the live layer's
    _find_doc_via_rot."""
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    path = check_path(path, "find open document")
    target = str(Path(path).resolve()).lower()
    word_seen = False
    hidden = False
    try:
        app = win32com.client.GetActiveObject("Word.Application")
        word_seen = True
        for doc in app.Documents:
            if doc.FullName.lower() == target:
                # Never another program's hidden copy of the file.
                if _rot.user_can_see(app, doc):
                    return pythoncom, app, doc
                hidden = True
    except Exception:
        # not running, busy, or dying — the ROT scan below still works for
        # documents held by OTHER instances
        pass
    with contextlib.suppress(Exception):
        for rot, moniker, name in _rot.iter_entries(pythoncom):
            if name != target:
                continue
            with contextlib.suppress(Exception):
                doc = _rot.bind_document(
                    pythoncom, win32com.client, rot, moniker, name
                )
                if doc is not None:
                    if _rot.user_can_see(doc.Application, doc):
                        return pythoncom, doc.Application, doc
                    hidden = True
                    continue
            word_seen = True  # moniker exists but binding failed
    if hidden:
        from ..core.errors import DocumentLocked

        name = Path(path).name
        raise DocumentLocked(
            f"{name} is open only in a hidden Word that a program is running in the "
            "background (not a Word window anyone can see), so the server did not work on it "
            "there: a change made in that copy is lost when that program closes it. Nothing "
            f"was changed. Retry once that program has finished with {name}, or open it in "
            "Word yourself.", path=str(path))
    # no CoUninitialize here or in the callers. pywin32's
    # CoInitialize is a no-op on a thread that already has COM, while
    # CoUninitialize always decrements, so the pair tore down the host
    # thread's apartment (live._ensure_com states the same rule).
    if not word_seen:
        # A state, not the caller's arguments (found by the family op sweep):
        # APP_NOT_RUNNING, the code every other "Word is not running" carries.
        raise WordNotRunning("Word is not running")
    raise DocumentNotFound(
        f"{Path(path).name} is not open in any running Word instance"
    )


@contextlib.contextmanager
def _alerts_suppressed(app):
    """DisplayAlerts off around a call into the USER's Word, restored
    after — contention then raises a catchable com_error instead of
    freezing Word behind a modal dialog (stress report bug 3)."""
    prev = None
    with contextlib.suppress(Exception):
        prev = app.DisplayAlerts
        app.DisplayAlerts = _WD_ALERTS_NONE
    try:
        yield
    finally:
        if prev is not None:
            with contextlib.suppress(Exception):
                app.DisplayAlerts = prev


#: the COM errors Word raises when Save is
#: refused because the document is read-only (it answers Save with its "Save
#: As" dialog, not suppressed by DisplayAlerts). -2146823133 is 0x800A1263,
#: "This command is not available because the document is read-only"
#: (wdSaveReadOnly / Word error 24635); 4198 / -2146822298 is the save that
#: was cancelled at the Save As dialog. A save that fails this way is NEVER
#: retried: the retry would raise the same dialog again.
_WORD_READONLY_HRESULTS = frozenset({-2146823133})


def _is_read_only_save_error(exc: BaseException) -> bool:
    nums = {getattr(exc, "hresult", None), getattr(exc, "winerror", None)}
    args = getattr(exc, "args", None) or ()
    if args and isinstance(args[0], int):
        nums.add(args[0])
    if len(args) >= 3 and isinstance(args[2], tuple) and len(args[2]) >= 6:
        nums.add(args[2][5])  # the scode inside a pywintypes.com_error excepinfo
    return bool(nums & _WORD_READONLY_HRESULTS)


def _refuse_if_user_doc_read_only(doc, path) -> None:
    """The passwordless save and close drive the
    USER's own Word. When that Word holds the document read-only (read-only
    recommended accepted, a read-only share, a file open elsewhere, the
    read-only attribute), doc.Save raises Word's Save As dialog, which
    DisplayAlerts does not suppress. Refuse before Save, with the remedy, so
    the dialog never appears and the save is never looped. A ReadOnly that
    cannot be read is left to the save itself (the read-only error is caught
    there and never retried)."""
    try:
        read_only = bool(doc.ReadOnly)
    except Exception:  # noqa: BLE001
        return
    if read_only:
        raise ReadOnlyFile(
            f"Word is holding {Path(path).name} read-only, so it cannot be saved in place "
            "and nothing was saved. The user can use Save As in Word to save a writable "
            "copy, or reopen the document for editing (it may be read-only recommended, "
            f"open elsewhere, or carry the read-only attribute). {NEEDS_THE_PERSON}"
        )


def _retry_word_call(fn, *, attempts: int = 5, first_delay: float = 0.5, read_only_path=None):
    """Bounded retry with exponential backoff for save/close contention
    (Word's write-to-temp-then-rename save can transiently collide).
    Total worst-case wait: 0.5+1+2+4 = 7.5s.

    a failure that is Word refusing a read-only document is
    NOT contention and is never retried; it refuses at once with the
    read-only remedy, so the Save As dialog is shown at most once and the
    false "no dialog is pending" is never returned for it."""
    delay = first_delay
    last_exc = None
    for attempt in range(attempts):
        try:
            return fn(), attempt
        except Exception as exc:
            if _is_read_only_save_error(exc):
                name = Path(read_only_path).name if read_only_path else "the document"
                raise ReadOnlyFile(
                    f"Word refused to save {name} because it is read-only, so nothing was "
                    "saved. The user can use Save As in Word to save a writable copy, or "
                    f"reopen the document for editing. {NEEDS_THE_PERSON}"
                ) from exc
            last_exc = exc
            if attempt < attempts - 1:
                time.sleep(delay)
                delay *= 2
    raise WordBusy(
        f"Word refused the operation {attempts} times (file contention or "
        f"a permission error; last error: {last_exc}). Alerts were "
        "suppressed, so no dialog is pending; wait a moment and retry, "
        "or save manually in Word."
    ) from last_exc


#: The passwordless save and close drive the
#: USER's Word and flip its DisplayAlerts, the application state the
#: cross-process live lock exists for, so they take both lock layers
#: the way a live session does, and without waiting: a held layer refuses
#: with CallNotStarted before Word is touched, and nothing stays queued to
#: save or close after the client has given up.
_SAVE_CLOSE_LOCK = "com_save_document"


def _file_word_rewrites_on_open(path: str) -> bool:
    """True when the saved file holds block or inline custom XML markup or an imported part (an altChunk).
    Word drops the markup and brings the imported part in as paragraphs when it opens the file, so a
    document opened from such a file is already numbered differently from it."""
    import re
    import zipfile

    try:
        with zipfile.ZipFile(path) as z:
            data = z.read("word/document.xml")
    except Exception:  # noqa: BLE001 - not readable here: Word saves as it always did
        return False
    return re.search(rb"<(?:\w+:)?(?:customXml|altChunk)[\s/>]", data) is not None


def _word_numbers_differently_from_file(doc) -> bool:
    """True when the paragraph numbering of the open document, read from Word's own XML of it, differs from
    the numbering of its saved file: the condition under which an edit by number or by text on the saved
    file's numbering refuses STALE_ANCHOR (com/live_ops.py, _saved_file_guard). Whatever the markup that
    makes Word number the document differently from its file (custom XML, an imported part, block alternate
    content, a repeating section, anything else), a save that writes the file clears it. False when either
    reading is unavailable: the save is then made as it always was."""
    from . import live_ops

    try:
        saved = live_ops._saved_layout(str(doc.FullName))
        body = live_ops._word_xml_body(doc)
        if saved is None or body is None:
            return False
        live_kinds = [kind for kind, _el in live_ops._xml_entries(body) if kind in ("body", "wrapped")]
        file_kinds = [kind for kind in saved[0] if kind in ("body", "wrapped")]
        return live_kinds != file_kinds
    except Exception:  # noqa: BLE001 - not readable here: Word saves as it always did
        return False


@_serial.serialized(_SAVE_CLOSE_LOCK, refuse_if_busy=True)
def save_open_document(path: str) -> dict:
    """Tell the USER's running Word to save a document it has open, so
    file-based tools can read the current state. Runs under the COM
    serialization lock with alerts suppressed and a bounded retry —
    concurrent saves were the report's 11/11 dialog-blocked failure.
    Refuses without waiting when a COM lock is held."""
    with _xproc.cross_process_lock(_SAVE_CLOSE_LOCK, refuse_if_held=True):
        pythoncom, app, doc = _find_open_document(path)
        try:
            _refuse_if_user_doc_read_only(doc, path)  # never into Save As
            _deadline.commit_or_raise("the save")  # before Word saves
            try:
                # Word writes nothing for a document it thinks nobody changed, so the file kept whatever made
                # Word number the document differently on opening it (custom XML markup, an imported part,
                # block alternate content, a repeating section), and the numbers the refusal tells the caller
                # to read again stayed the file's. Mark it changed so that the save writes the file, whenever
                # Word's numbering differs from the file's (the cheap markup check first); a document whose
                # numbering matches is saved as before, and Word writes nothing.
                if bool(doc.Saved) and (_file_word_rewrites_on_open(str(doc.FullName))
                                        or _word_numbers_differently_from_file(doc)):
                    doc.Saved = False
            except Exception:  # noqa: BLE001 - Word would not say: save as before
                pass
            with _alerts_suppressed(app):
                _, retries = _retry_word_call(doc.Save, read_only_path=path)
            out = {"saved": doc.FullName}
            if retries:
                out["retries"] = retries
            return out
        finally:
            del doc, app  # release the proxies; the apartment stays (m-new-1)


@_serial.serialized(_SAVE_CLOSE_LOCK, refuse_if_busy=True)
def close_open_document(path: str, *, save: bool = True) -> dict:
    """Tell the USER's running Word to close a document (saving by default),
    releasing the lock so file-based tools can edit it. Serialized, alerts
    suppressed, bounded retry (same contention path as save). Refuses
    without waiting when a COM lock is held."""
    with _xproc.cross_process_lock(_SAVE_CLOSE_LOCK, refuse_if_held=True):
        pythoncom, app, doc = _find_open_document(path)
        try:
            if save:
                _refuse_if_user_doc_read_only(doc, path)  # never into Save As
            # a close (saving or discarding) is a point of no return too.
            _deadline.commit_or_raise("the close")
            with _alerts_suppressed(app):
                _, retries = _retry_word_call(
                    lambda: doc.Close(
                        _WD_SAVE if save else _WD_DO_NOT_SAVE
                    ),
                    attempts=3,
                    read_only_path=path if save else None,
                )
            out = {"closed": str(Path(path).resolve()), "saved": save}
            if retries:
                out["retries"] = retries
            return out
        finally:
            del doc, app  # release the proxies; the apartment stays (m-new-1)


@_bounded_op("com_proofing_errors", default=60.0)
def proofing_errors(path: str, *, limit: int = 100) -> dict:
    """Word's own spelling and grammar error lists (with context). Slower on
    long documents; capped by limit per category.

    Name-collision guard (stress report bug 6): proofing needs a WRITE
    open in the invisible instance (the proofed flags are reset), and
    opening a second writable copy of an open document triggers Word's
    same-name dialog cascade — refused up front instead."""
    path = check_path(path, "proofing errors")
    p = Path(path)
    _require_file(p)
    _refuse_unopenable(p)
    _refuse_write_protected(p, kinds=("password_to_modify",),
                            why="proofing opens it for editing, which needs that password")
    if _open_in_running_word(p):
        raise WordBusy(
            f"{p.name} is open in Word right now; proofing opens a second "
            "writable copy invisibly, which triggers Word's same-name "
            "dialog cascade. Save and close it first (com_save_document "
            "with close=true), or proof a copy (copy_document)."
        )
    with _word() as app:
        doc = _open(app, p, read_only=False)
        try:
            # Word marks documents as already-proofed; without resetting these
            # flags SpellingErrors is silently empty (verified).
            doc.SpellingChecked = False
            doc.GrammarChecked = False
            spelling = []
            for err in doc.SpellingErrors:
                if len(spelling) >= limit:
                    break
                spelling.append(err.Text)
            grammar = []
            for err in doc.GrammaticalErrors:
                if len(grammar) >= limit:
                    break
                text = err.Text
                grammar.append(text[:120])
        finally:
            doc.Close(_WD_DO_NOT_SAVE)
    return {
        "spelling_errors": spelling,
        "spelling_truncated": len(spelling) >= limit,
        "grammar_flagged_ranges": grammar,
        "grammar_truncated": len(grammar) >= limit,
        "note": (
            "Word's proofing engine; includes proper nouns and citations it "
            "does not recognize; review, do not auto-fix"
        ),
    }


@_bounded_op("com_readability_statistics", default=60.0)
def readability_statistics(path: str) -> dict:
    """Word's readability statistics (Flesch Reading Ease, grade level, word
    and sentence counts...). Refuses when the file is open in Word (the
    invisible read-only copy would compute stats for the stale saved state
    while risking instance contention); save and close first, or run on a
    copy."""
    path = check_path(path, "readability statistics")
    p = Path(path)
    _require_file(p)
    _refuse_unopenable(p)
    if _open_in_running_word(p):
        raise WordBusy(
            f"{p.name} is open in Word right now; close it first "
            "(com_save_document with close=true) or run the statistics on "
            "a copy (copy_document); a second invisible copy of an open "
            "document risks Word's same-name dialog cascade."
        )
    with _word() as app:
        doc = _open(app, p, read_only=True)
        try:
            stats = {}
            for st in doc.Content.ReadabilityStatistics:
                stats[st.Name] = st.Value
        finally:
            doc.Close(_WD_DO_NOT_SAVE)
    return {"readability": stats}


def save_with_password(
    path: str, output_path: str | None = None, *, password: str,
    timeout: float = COM_DEFAULT_TIMEOUT_S,
) -> dict:
    """Save a copy encrypted with an open-password (real encryption, unlike
    document protection). Word will demand the password to open the copy.
    An existing file at the output is backed up first and keeps its ACL,
    creation time and Mark of the Web, and it is replaced only by a copy
    that is really encrypted (see _writing)."""
    path = check_path(path, "encrypt source")
    if output_path:
        output_path = check_path(output_path, "encrypt output")
        _outguard(output_path, path, purpose="write the encrypted copy")
    p = Path(path)
    _require_file(p)
    _refuse_unopenable(p)
    _refuse_write_protected(p, kinds=("password_to_modify",),
                            why="the encrypted copy is made by opening it for editing, which "
                                "needs that password")
    if not password:
        raise WordMcpError("password must be non-empty")
    out = (
        Path(output_path)
        if output_path
        else p.with_name(f"{p.stem}_PROTECTED{p.suffix}")
    )
    with _writing(out, check=_check_encrypted) as staged:
        from ..core.package import write_protection

        # Word opens a read-only-recommended file read-only, where only Save
        # As can write; so does an output of another file kind.
        in_place = (staged.suffix.lower() == p.suffix.lower()
                    and not (write_protection(p) or {}).get("read_only_recommended"))
        if in_place:
            _work_copy(p, staged)
        _encrypt_in_word(p, staged, out, password, in_place, timeout=timeout)
    return _warned({
        "encrypted_copy": str(out),
        "verified": "the copy is an encrypted OLE container, not a plain zip",
        "note": "keep the password safe; there is no recovery",
    })


_mark_bridge_entry(save_with_password, "com_save_document", COM_DEFAULT_TIMEOUT_S)


def _check_encrypted(copy: Path) -> None:
    # Never report an encryption that did not happen. An encrypted OOXML
    # file is an OLE compound file; a plain one is a ZIP, so the first four
    # bytes settle it without a password prompt.
    if not _is_encrypted(copy):
        raise WordMcpError(
            "Word saved the copy without applying the password, so it was NOT "
            "encrypted and nothing was written in its place (a file already at that "
            "name is unchanged). Encrypt it in Word (File, Info, Protect Document, "
            "Encrypt with Password); set_document_protection is a different thing and "
            "does not encrypt."
        )


@_bounded_op("com_save_document", default=COM_DEFAULT_TIMEOUT_S)
def _encrypt_in_word(p: Path, staged: Path, out: Path, password: str, in_place: bool) -> None:
    """Encrypt the byte copy at `staged` and save it in place, so its links
    stay as stored. A read-only-recommended source, or an output of another
    kind than the source (a .docx source written as .docm, say), needs
    Word's Save As instead, from the source itself, and its relative links
    come out absolute."""
    _refuse_unopenable(p)  # again, under the COM lock, right before Word starts
    with _word() as app:
        # Read-write on purpose: the Password PROPERTY is what actually
        # encrypts, and Word refuses to set it on a read-only document.
        # The source itself is never saved.
        doc = _open(app, staged if in_place else p, read_only=False)
        try:
            if in_place:
                _refuse_if_opened_read_only(doc, p)  # never into Save As
            doc.Password = password
            _deadline.commit_or_raise("the encrypted copy")  # before Word saves
            if in_place:
                doc.Save()
            else:
                _hand_to_word(staged)
                _args.call(
                    doc.SaveAs2, "Document.SaveAs2",
                    FileName=str(staged.resolve()),
                    FileFormat=_doctype.save_format(out, _WD_FORMAT_DOCX_DEFAULT),
                    AddToRecentFiles=False,
                )
        finally:
            doc.Close(_WD_DO_NOT_SAVE)


def _is_encrypted(path: Path) -> bool:
    """Is this file an encrypted Office document?

    Encryption rewraps the .docx zip inside an OLE compound file, so the
    magic bytes answer it: D0CF11E0 for encrypted, PK for a plain package.
    Cheap, offline, and no password prompt.
    """
    try:
        with open(path, "rb") as fh:
            return fh.read(4) == _OLE_MAGIC
    except OSError:
        return False


def zombie_check() -> dict:
    """Count WINWORD.EXE processes (diagnostic for leak detection)."""
    import subprocess

    result = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"],
        capture_output=True,
        text=True,
        timeout=30,
        creationflags=_NO_WINDOW,
        stdin=subprocess.DEVNULL,
    )
    lines = [
        ln for ln in result.stdout.splitlines() if "WINWORD.EXE" in ln.upper()
    ]
    return {"winword_processes": len(lines)}
