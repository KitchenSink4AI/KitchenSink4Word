"""Slot-based backup rotation + per-file write serialization for the save path.

Backup model (v1.6 redesign, replacing per-mutation ``*.bak-*`` accumulation):

- A hidden ``.ks4w-backups/`` folder sits next to each mutated document
  (dot-prefix everywhere; FILE_ATTRIBUTE_HIDDEN is additionally set on
  Windows, non-fatal if that fails).
- Inside it, one subfolder per document (the document's own file name,
  hash-suffixed when the name is very long; Korean/unicode names work).
- Exactly two stable slots per document (SLOT_POLICY below):
    ``prev.docx``   - state before the most recent mutation, rotates every call
    ``anchor.docx`` - session-start state, rotates only when the document has
                      been idle ANCHOR_IDLE_SECONDS or more, measured from the
                      prev slot's mtime (no state database).
- Rotation mechanism (crash-window-free): HARDLINK the current target file to
  a temp name inside the slot folder, then os.replace that link onto the slot.
  The document is never absent from its own path during the rotation; the
  old content survives the caller's final target replace under the slot
  link. Hardlink failure (non-NTFS, cloud placeholders, cross-volume) falls
  back to shutil.copy2. Link/replace calls are retried with backoff to ride
  out transient AV sharing violations.
- The final in-place replace (``replace_preserving``) uses ReplaceFileW, so
  the document keeps its ACL, creation time, attributes and named streams.
  ReplaceFileW moves the old file aside for an instant before the new one
  takes its place; readers wait that instant out (``exists_after_swap``).

Write serialization (fixes the parallel read-modify-save race):

- ``write_lock(path)`` context manager, held across the FULL
  read-modify-validate-save cycle of a mutation.
- In-process: one threading.RLock per file, keyed on
  normcase(realpath(path)).
- Cross-process: an advisory lockfile inside the document's slot folder
  carrying PID, a per-process-instance token, the holder's process creation
  time, host, and a timestamp. Same-host locks with dead or recycled PIDs
  are broken; age never revokes live ownership. Named foreign-host locks
  are never reclaimed locally. Otherwise acquisition waits up to
  LOCK_WAIT_SECONDS and then refuses with MutationLockTimeout naming the
  holder. Two server processes on one machine is the normal case.

  The lockfile is PUBLISHED ATOMICALLY (payload written to a private temp
  file, then hardlinked into place) and RELEASED ONLY WHILE STILL OURS.
  Both rules are load-bearing; the Excel editor's concurrency tests
  disproved the original two-syscall design: creating the
  file with O_CREAT|O_EXCL and writing the payload as a second syscall left
  a window in which the lockfile existed but was EMPTY, and a concurrent
  acquirer reading it there parsed no pid, declared a LIVE lock stale,
  deleted it and took its own. Two holders then unlinked each other's files
  and the lock outlived every writer (reproduced 4/4 at four concurrent
  writers; see tests/unit/test_safesave_lock_contention.py).

  A release that cannot delete the file never leaves it behind
  (core/lockrelease.py): a waiter polling the lockfile holds it open for a
  moment, and on Windows that makes the holder's unlink fail. The release
  retries, then hands a lockfile that is still ours to a sweeper thread, and
  the outermost hold in this process adopts a lockfile carrying our own
  token instead of mistaking it for a nested hold and never releasing it.
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import socket
import sys
import threading
import time
import uuid
from contextlib import contextmanager
from pathlib import Path

from . import lockrelease
from .errors import WordMcpError
from .sandbox import check_path

# ---------------------------------------------------------------- constants

BACKUP_DIR_NAME = ".ks4w-backups"

#: Slot policy: stable slot file names, at most these per document ever.
#: (Two slots by design; a third, prior-anchor slot was considered and
#: declined.)
SLOT_POLICY: tuple[str, ...] = ("prev.docx", "anchor.docx")
PREV_SLOT = "prev.docx"
ANCHOR_SLOT = "anchor.docx"

#: Idle gap (seconds) after which the next mutation is a "new session" and
#: the anchor slot rotates to the current pre-mutation state.
ANCHOR_IDLE_SECONDS = 60 * 60

#: Advisory lockfile name inside a document's slot folder.
LOCK_FILE_NAME = "write.lock"
#: How long an acquirer waits for a live holder before refusing.
LOCK_WAIT_SECONDS = 10.0
#: Deprecated compatibility constant, unused; elapsed time never overrides live ownership.
#: Retained for integrations which import it; waiters use LOCK_WAIT_SECONDS.
LOCK_STALE_SECONDS = 10 * 60

#: Slot folder names longer than this are truncated + hash-suffixed
#: (keeps total path length sane for Windows even without long-path opt-in).
_MAX_FOLDER_NAME = 80

#: Breadcrumb written when the folder name had to be truncated, so orphan
#: detection can still map the folder back to its source document name.
_SOURCE_NAME_FILE = "source-name.txt"

_RETRY_DELAYS = (0.05, 0.1, 0.2, 0.4)  # seconds, between retries
_TRANSIENT_WINERRORS = {5, 32, 33}  # access denied / sharing violations


class MutationLockTimeout(WordMcpError):
    """Another process holds the write lock on this file and did not release
    it within the wait window; the mutation was refused, nothing changed."""


# ------------------------------------------------------------ path plumbing


def _strip_long_prefix(path: str) -> str:
    """``path`` without Windows' extended-length prefix (backslash backslash
    question-mark backslash, or its UNC form)."""
    if path.startswith("\\\\?\\UNC\\"):
        return "\\\\" + path[8:]
    if path.startswith("\\\\?\\"):
        return path[4:]
    return path


def canonical_key(path: str | os.PathLike) -> str:
    """Stable per-file identity: normcase(realpath), never in the
    extended-length form (realpath keeps that form when the file goes
    missing between its two looks, as it does for an instant while a save
    swaps it)."""
    return os.path.normcase(_strip_long_prefix(
        os.path.realpath(os.path.abspath(_strip_long_prefix(os.fspath(path))))))


def lock_key(path: str | os.PathLike) -> str:
    """The write lock's key for one document: its absolute path with only
    the FOLDER resolved (links, short names, case) and the name as given.
    It never depends on the file's own state, so a save that has the file
    aside for an instant cannot give the same document a second key, and
    with it a second writer (realpath of a file mid-swap kept the
    extended-length form, so one thread took another mutex and adopted the
    lockfile its own process held)."""
    p = os.path.abspath(_strip_long_prefix(os.fspath(path)))
    folder, name = os.path.split(p)
    try:
        folder = _strip_long_prefix(os.path.realpath(folder))
    except (OSError, ValueError):
        pass
    return os.path.normcase(os.path.join(folder, name))


def _folder_name_for(doc_name: str) -> str:
    """Slot subfolder name for a document file name. The document's own name
    when it fits (trivial reverse mapping); truncated + 8-hex-hash when long."""
    if len(doc_name) <= _MAX_FOLDER_NAME:
        return doc_name
    digest = hashlib.sha1(
        os.path.normcase(doc_name).encode("utf-8", "surrogatepass")
    ).hexdigest()[:8]
    return f"{doc_name[: _MAX_FOLDER_NAME - 9]}-{digest}"


def refuse_protected_output(output: str | os.PathLike, *sources: str | os.PathLike,
                            purpose: str = "write output") -> None:
    """An output a writer is about to create may never be one of the op's
    own source documents, nor any file inside a backup slot folder
    (.ks4w-backups): com_export_pdf given a backup slot as pdf_path once
    wrote the PDF over the anchor slot."""
    from .errors import WordMcpError

    out_key = canonical_key(output)
    for src in sources:
        if src and canonical_key(src) == out_key:
            raise WordMcpError(
                f"refusing to {purpose}: the output is the source document itself; "
                "choose a new output path")
    parts = {os.path.normcase(p) for p in Path(out_key).parts}
    if os.path.normcase(BACKUP_DIR_NAME) in parts:
        raise WordMcpError(
            f"refusing to {purpose}: the output is inside a backup folder "
            f"({BACKUP_DIR_NAME}); backups are never overwritten by an output")


def refuse_backup_edit(doc_path: str | os.PathLike) -> None:
    """A file inside a backup folder is never edited in place. An edit of a
    slot file (anchor.docx, prev.docx) rewrote the restore point itself and
    nested another backup folder inside it; refuse_protected_output kept
    outputs out of backup folders, not in-place edits."""
    parts = {os.path.normcase(p) for p in Path(canonical_key(doc_path)).parts}
    if os.path.normcase(BACKUP_DIR_NAME) in parts:
        raise WordMcpError(
            f"{Path(doc_path).name} is a backup kept in a {BACKUP_DIR_NAME} folder, and "
            "backups are never edited in place, so nothing was changed. To go back to "
            "it, restore it onto the document with word_document manage_backups "
            "(action='restore'); to work on its content, copy it out first with "
            "copy_document and edit the copy.")


def _blocked_backup_folder(doc_path, exc: OSError):
    """The plain answer when the backup folder cannot be made because a FILE
    stands where it belongs. The operating system's own wording was
    "[WinError 183] Cannot create a file when that file already exists"."""
    from .errors import SurfaceRefusal

    root = Path(doc_path).resolve().parent / BACKUP_DIR_NAME
    blocked = root if root.exists() and not root.is_dir() else None
    if blocked is None:
        return None
    return SurfaceRefusal(
        "CONFLICT",
        f"The backup folder for {Path(doc_path).name} cannot be made: {blocked} is a file, "
        f"not a folder. Nothing was changed. Move or rename that file so the "
        f"{BACKUP_DIR_NAME} folder can be made, then retry; or pass backup=false to edit "
        "without a restore point.",
        details={"blocked_by": str(blocked)})


def backup_root(doc_path: str | os.PathLike) -> Path:
    """The .ks4w-backups folder next to a document (not created)."""
    return Path(doc_path).resolve().parent / BACKUP_DIR_NAME


def slot_dir(doc_path: str | os.PathLike, *, create: bool = False) -> Path:
    """This document's slot folder inside .ks4w-backups (created on demand)."""
    p = Path(doc_path).resolve()
    root = p.parent / BACKUP_DIR_NAME
    folder = _folder_name_for(p.name)
    d = root / folder
    if create:
        try:
            d.mkdir(parents=True, exist_ok=True)
        except (FileExistsError, NotADirectoryError, FileNotFoundError) as exc:
            plain = _blocked_backup_folder(p, exc)
            if plain is not None:
                raise plain from None
            raise
        _hide(root)  # dot-prefix everywhere + real hidden bit on Windows
        if folder != p.name:
            crumb = d / _SOURCE_NAME_FILE
            if not crumb.exists():
                try:
                    crumb.write_text(p.name, encoding="utf-8")
                except OSError:
                    pass  # breadcrumb is best-effort
    return d


def source_doc_for(folder: Path) -> Path:
    """Map a slot folder back to its source document path (may not exist)."""
    name = folder.name
    crumb = folder / _SOURCE_NAME_FILE
    if crumb.exists():
        try:
            name = crumb.read_text(encoding="utf-8").strip() or folder.name
        except OSError:
            pass
    return folder.parent.parent / name


def _hide(path: Path) -> None:
    """Set FILE_ATTRIBUTE_HIDDEN on Windows. Non-fatal on any failure."""
    if sys.platform != "win32":
        return
    try:
        import ctypes

        target = str(path)
        if len(target) > 240 and not target.startswith("\\\\?\\"):
            target = "\\\\?\\" + target
        FILE_ATTRIBUTE_HIDDEN = 0x2
        attrs = ctypes.windll.kernel32.GetFileAttributesW(target)
        if attrs != -1 and not (attrs & FILE_ATTRIBUTE_HIDDEN):
            ctypes.windll.kernel32.SetFileAttributesW(
                target, attrs | FILE_ATTRIBUTE_HIDDEN
            )
    except Exception:
        pass  # hidden bit is cosmetic; the dot-prefix stands on its own


# ------------------------------------------------------- retry / placement


def _is_transient(exc: OSError) -> bool:
    winerr = getattr(exc, "winerror", None)
    return isinstance(exc, PermissionError) or winerr in _TRANSIENT_WINERRORS


def _with_retry(fn, *args):
    """Run an os-level file op, retrying briefly on AV sharing violations."""
    for delay in _RETRY_DELAYS:
        try:
            return fn(*args)
        except OSError as exc:
            if not _is_transient(exc):
                raise
            time.sleep(delay)
    return fn(*args)  # final attempt, exceptions propagate


def replace_with_retry(src: str | os.PathLike, dst: str | os.PathLike) -> None:
    """os.replace with transient-error backoff (used by the save path too)."""
    _with_retry(os.replace, os.fspath(src), os.fspath(dst))


# ------------------------------------------------- metadata-preserving replace
#
# An atomic save writes a new file and replaces the original. A plain
# os.replace drops what belonged to the original file: its Mark of the Web
# (the Zone.Identifier alternate data stream), its other named streams, its
# creation time, its attributes and its ACL (the new file takes the folder's
# instead). An edited download would then reopen without Protected View, and
# a document someone restricted would become readable by whoever can read
# the folder.
#
# The in-place save therefore replaces through ReplaceFileW, which keeps the
# replaced file's ACL, creation time, attributes and named streams (the Mark
# of the Web among them) on the result. If ReplaceFileW fails, a plain
# replace is used and the Mark of the Web, the creation time and the
# attributes are put back by hand; the ACL then comes from the folder and
# other named streams are lost. Off Windows, and for a destination that does
# not exist yet, the save is a plain replace.

# ReplaceFileW flags (winbase.h).
_REPLACEFILE_IGNORE_MERGE_ERRORS = 0x2
_REPLACEFILE_IGNORE_ACL_ERRORS = 0x4


def _read_zone_identifier(path: str) -> bytes | None:
    try:
        with open(f"{path}:Zone.Identifier", "rb") as fh:
            return fh.read()
    except OSError:
        return None


def _write_zone_identifier(path: str, data: bytes) -> None:
    try:
        with open(f"{path}:Zone.Identifier", "wb") as fh:
            fh.write(data)
    except OSError:
        pass  # best effort: a lost MotW is a missing safety flag, not data loss


def _file_times_and_attrs(path: str):
    """(creation_time_filetime_pair, attributes) or (None, None); Windows."""
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    GENERIC_READ = 0x80000000
    OPEN_EXISTING = 3
    FILE_FLAG_BACKUP_SEMANTICS = 0x02000000
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                                ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    k32.GetFileAttributesW.restype = wintypes.DWORD
    k32.GetFileAttributesW.argtypes = [wintypes.LPCWSTR]
    h = k32.CreateFileW(path, GENERIC_READ, 0x7, None, OPEN_EXISTING,
                        FILE_FLAG_BACKUP_SEMANTICS, None)
    if h == wintypes.HANDLE(-1).value or not h:
        return None, None
    try:
        ctime, atime, mtime = wintypes.FILETIME(), wintypes.FILETIME(), wintypes.FILETIME()
        if not k32.GetFileTime(h, ctypes.byref(ctime), ctypes.byref(atime), ctypes.byref(mtime)):
            ctime = None
    finally:
        k32.CloseHandle(h)
    attrs = k32.GetFileAttributesW(path)
    if attrs == 0xFFFFFFFF:
        attrs = None
    return ctime, attrs


def _set_creation_time(path: str, ctime) -> None:
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    GENERIC_WRITE = 0x40000000
    OPEN_EXISTING = 3
    FILE_FLAG_BACKUP_SEMANTICS = 0x02000000
    k32.CreateFileW.restype = wintypes.HANDLE
    k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD,
                                ctypes.c_void_p, wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    h = k32.CreateFileW(path, GENERIC_WRITE, 0x7, None, OPEN_EXISTING,
                        FILE_FLAG_BACKUP_SEMANTICS, None)
    if h == wintypes.HANDLE(-1).value or not h:
        return
    try:
        k32.SetFileTime(h, ctypes.byref(ctime), None, None)
    finally:
        k32.CloseHandle(h)


#: ReplaceFileW errors (winerror.h).
_ERROR_UNABLE_TO_REMOVE_REPLACED = 1175     # nothing changed: the file is held
_ERROR_UNABLE_TO_MOVE_REPLACEMENT = 1176    # with a backup name: nothing changed
_ERROR_UNABLE_TO_MOVE_REPLACEMENT_2 = 1177  # the original is at the backup name

#: How long a reader waits for a document whose old file a save has moved
#: aside (about 0.9 s in all).
SWAP_POLL_S = (0.002, 0.005, 0.01, 0.02, 0.05, 0.1, 0.2, 0.5)


def _long_path(path: str) -> str:
    """``path`` absolute, in the extended-length form the Win32 calls need
    past 240 characters (a different prefix for a network path)."""
    target = os.path.abspath(path)
    if len(target) > 240 and not target.startswith("\\\\?\\"):
        if target.startswith("\\\\"):
            target = "\\\\?\\UNC\\" + target[2:]
        else:
            target = "\\\\?\\" + target
    return target


def _swap_prefix(doc_name: str) -> str:
    """The start of the name a document's old file has while a save moves
    the new one into its place, for this document name only."""
    tag = hashlib.sha1(
        os.path.normcase(doc_name).encode("utf-8", "surrogatepass")).hexdigest()[:8]
    return f".ks4w-replaced-{tag}-"


def replace_in_flight(path: str | os.PathLike) -> bool:
    """Whether a save has this document's old file aside right now.

    ReplaceFileW moves the old file to a backup name and then moves the new
    one into its place, so the path itself is missing for an instant. The
    backup name exists for exactly that instant (and until it is removed),
    which is how a reader tells a document being swapped from one that is
    not there."""
    folder, name = os.path.split(os.path.abspath(os.fspath(path)))
    prefix = _swap_prefix(name)
    try:
        return any(entry.startswith(prefix) for entry in os.listdir(folder or "."))
    except OSError:
        return False


def exists_after_swap(path: str | os.PathLike) -> bool:
    """os.path.exists, except that a document a save is swapping right now
    is waited for (at most about 0.9 s) instead of reported missing.

    It never moves a file. A document still aside after the wait was left
    there by a save that did not finish: a reader names where it is
    (document_not_found), and only a write puts it back (the document's
    write lock, or put_back_before_write for a writing call), or the next
    start of a server."""
    for pause in (0.0, *SWAP_POLL_S):
        if pause:
            time.sleep(pause)
        if os.path.exists(path):
            return True
        if not replace_in_flight(path):
            return os.path.exists(path)
    return os.path.exists(path)


def _swap_leftovers(path: str | os.PathLike) -> list[Path]:
    """This document's old files at the swap's backup name, beside it."""
    folder, name = os.path.split(os.path.abspath(os.fspath(path)))
    prefix = _swap_prefix(name)
    try:
        return [Path(folder) / e for e in os.listdir(folder or ".") if e.startswith(prefix)]
    except OSError:
        return []


def _cut_off_save_evidence(path: str | os.PathLike) -> list[Path]:
    """The new version a save was about to move in, still at its temporary
    name: DocxPackage.save's .word-mcp-tmp, a hidden-Word route's private
    copy, a restore's copy. Its presence is what says the document went
    missing in a save, not by the user's hand."""
    doc = Path(os.path.abspath(os.fspath(path)))
    found = []
    staged = staged_prefix(doc.name)
    try:
        found += [doc.parent / e for e in os.listdir(doc.parent)
                  if e.startswith(staged) or is_save_temp_of(doc.name, e)]
    except OSError:
        pass
    try:
        found += list(slot_dir(doc).glob(".restore-*.tmp"))
    except (OSError, WordMcpError):
        pass
    return found


def staged_prefix(doc_name: str) -> str:
    """The start of the name of a hidden-Word route's private copy of this
    document (com/bridge.py _writing)."""
    return ".ks4w-w-" + _swap_prefix(doc_name)[len(".ks4w-replaced-"):]


#: The end of the name of DocxPackage.save's new version beside a document.
SAVE_TMP_SUFFIX = ".word-mcp-tmp"


def save_temp_path(doc: str | os.PathLike) -> Path:
    """Where one save writes its new version: beside the document, under a
    name of its own (one fixed name shared by two saves let one take
    the other's file)."""
    doc = Path(doc)
    return doc.with_name(f"{doc.name}.{uuid.uuid4().hex[:8]}{SAVE_TMP_SUFFIX}")


def is_save_temp_of(doc_name: str, entry: str) -> bool:
    """Whether ``entry`` is a save's new version of ``doc_name``: the name
    save_temp_path gives, or the one fixed name earlier versions used."""
    if not entry.endswith(SAVE_TMP_SUFFIX):
        return False
    if os.path.normcase(entry) == os.path.normcase(doc_name + SAVE_TMP_SUFFIX):
        return True
    head = entry[: -len(SAVE_TMP_SUFFIX)]
    stem, _dot, tag = head.rpartition(".")
    return (os.path.normcase(stem) == os.path.normcase(doc_name) and len(tag) == 8
            and all(c in "0123456789abcdef" for c in tag))


def _held_by_another_writer(path: str | os.PathLike) -> bool:
    """Whether a save other than this thread's holds the document's lock."""
    try:
        lock_path = slot_dir(path) / LOCK_FILE_NAME
    except (OSError, WordMcpError):
        return False
    if not lockrelease.present(lock_path):
        return False
    info = _read_lock_info(lock_path)
    if not info:
        return True  # being written, or unreadable: assume a writer
    if _is_ours(info):
        mutex = _MUTEXES.get(lock_key(path))
        return not (mutex is not None and mutex._is_owned())
    return not _is_stale(info)


# ------------------------------------------------ a save that did not finish
#
# ReplaceFileW moves the document to its aside name and then moves the new
# version in. A server stopped between those two moves (a crash, a client
# that ends its servers), or a move back that Windows refuses after error
# 1177, leaves the document's path empty and the document under the aside
# name. Each swap is written down first in a small per-user journal (the
# family's design, as KitchenSink4XL keeps it), so the document's next
# write lock, or the next start of a server, puts it back. A version is put
# back only for its own unfinished save (its new version is still beside
# it): once a swap has finished, a missing document was renamed or deleted
# by someone since, and an older version is never brought back over that.
# An old version that is no longer the document's to put back is kept under
# a visible name beside it unless a backup slot holds its bytes; nothing
# removes one by age. A read never moves a file (reads are marked read-only,
# and clients run those without asking): it names where the document is and
# what puts it back (document_not_found). A writing call that names the
# document puts it back before it runs (put_back_named_documents, the step
# every op that writes carries and no read-only op has), so everything the
# call reads, its protection check included, sees the document in its place.

_JOURNAL_ENV = "KS4W_SAVE_JOURNAL_DIR"

#: Journal entries of swaps running in this process right now.
_IN_FLIGHT: set[str] = set()
_IN_FLIGHT_GUARD = threading.Lock()

#: Whether this server may put documents back (False in a read-only server:
#: its reads say where a document is instead). server.main sets it.
RECOVERY_ALLOWED = True

#: MoveFileExW: on disk before it returns. Without REPLACE_EXISTING it never
#: moves an old version over anything at the document's path.
_MOVEFILE_WRITE_THROUGH = 0x8

#: What an old version left aside is renamed to once it is no longer the
#: document's to put back: beside it, visible, never over anything.
KEPT_SUFFIX = " (kept from a save that did not finish)"


def _journal_dir() -> Path:
    override = os.environ.get(_JOURNAL_ENV)
    if override:
        return Path(override)
    import tempfile

    base = os.environ.get("LOCALAPPDATA") or tempfile.gettempdir()
    return Path(base) / "word-mcp" / "saves-in-progress"


def _journal_open(doc: str, aside: str, new: str, ticket=None) -> str | None:
    """Write a swap down before it starts. Best effort: without the entry a
    document is still put back from the files beside it (the cut-off save's
    new version is the evidence). The entry appears whole (written under a
    temporary name, then renamed). An entry still under its temporary name
    (<id>.writing: a server ended between the two steps) is read like a
    finished one by the put-back and the next start (_journal_entries), so
    it never stays behind."""
    staging = None
    try:
        folder = _journal_dir()
        folder.mkdir(parents=True, exist_ok=True)
        name = uuid.uuid4().hex
        entry = str(folder / f"{name}.json")
        staging = folder / f"{name}.writing"
        staged = []
        for tmp, slot in getattr(ticket, "_moves", None) or []:
            staged.append([str(tmp), str(slot), _slot_identity(slot)])
        with _IN_FLIGHT_GUARD:
            _IN_FLIGHT.add(str(staging))
        staging.write_text(json.dumps({
            "doc": os.path.abspath(doc), "aside": os.path.abspath(aside),
            "new": os.path.abspath(new), "staged": staged,
            "pid": os.getpid(), "token": _OWNER_TOKEN, "pid_created": _OWNER_CREATED,
            "host": _local_host(), "time": time.time(),
        }), encoding="utf-8")
        os.replace(staging, entry)
    except Exception:  # noqa: BLE001 - the files beside the document still tell
        if staging is not None:
            with _IN_FLIGHT_GUARD:
                _IN_FLIGHT.discard(str(staging))
            try:
                os.remove(staging)
            except OSError:
                pass
        return None
    with _IN_FLIGHT_GUARD:
        _IN_FLIGHT.discard(str(staging))
        _IN_FLIGHT.add(entry)
    return entry


def _journal_close(entry: str | None, *, keep: bool = False) -> None:
    if entry is None:
        return
    with _IN_FLIGHT_GUARD:
        _IN_FLIGHT.discard(entry)
    if not keep:
        try:
            os.remove(entry)
        except OSError:
            pass


#: The end of the name of a pending mark (temp_mark_open).
_MARK_SUFFIX = ".pending"


def _journal_entries() -> list[tuple[str, dict]]:
    """The swaps written down: finished entries (<id>.json) and entries a
    server ended before it could rename them (<id>.writing), which carry the
    same record."""
    return _journal_records((".json", ".writing"))


def _temp_marks() -> list[tuple[str, dict]]:
    """The pending marks: new versions written down before they were written."""
    return _journal_records((_MARK_SUFFIX,))


def _journal_records(suffixes: tuple[str, ...]) -> list[tuple[str, dict]]:
    folder = _journal_dir()
    try:
        names = sorted(n for n in os.listdir(folder) if n.endswith(suffixes))
    except OSError:
        return []
    found = []
    for name in names:
        entry = str(folder / name)
        try:
            with open(entry, encoding="utf-8") as fh:
                record = json.loads(fh.read())
        except (OSError, ValueError):
            record = None
        found.append((entry, record if isinstance(record, dict) else {}))
    return found


def journal_new_versions() -> set[str]:
    """Every new version a saves-in-progress entry names (normcased absolute
    paths): a sweep of old temporary files leaves these alone, since a save
    that did not finish is put back from them."""
    named: set[str] = set()
    for _entry, record in _journal_entries():
        new = record.get("new")
        if isinstance(new, str) and new:
            try:
                named.add(os.path.normcase(os.path.abspath(new)))
            except (TypeError, ValueError):
                pass
    return named


def _owner_gone(record: dict) -> bool:
    """The server that wrote a journal entry is no longer running."""
    pid = record.get("pid", -1)
    if not isinstance(pid, int) or not _pid_alive(pid):
        return True
    if pid == os.getpid():
        return record.get("token") != _OWNER_TOKEN
    born = record.get("pid_created")
    now_born = _process_create_time(pid)
    return born is not None and now_born is not None and born != now_born


def _settled(entry: str, record: dict) -> bool:
    """A journal entry whose swap is not running: its server is gone, or it
    is this server's and not running now."""
    with _IN_FLIGHT_GUARD:
        if entry in _IN_FLIGHT:
            return False
    if _foreign_host(record):
        return False
    return _is_ours(record) or _owner_gone(record)


def _remove_quietly(path) -> None:
    try:
        os.remove(_long_path(os.fspath(path)))
    except OSError:
        pass


def _own_temp_of(doc: str, new: object) -> bool:
    """Whether a journal entry's ``new`` is a temporary file this server's
    saves of ``doc`` write, the only thing recovery may remove: a save's new
    version or a hidden-Word route's private copy beside the document, or a
    restore's copy in its backup folder. Never the document itself."""
    if not isinstance(new, str) or not new:
        return False
    try:
        d = os.path.abspath(doc)
        nw = os.path.abspath(new)
    except (TypeError, ValueError):
        return False
    if os.path.normcase(nw) == os.path.normcase(d):
        return False
    folder, name = os.path.split(nw)
    doc_name = os.path.basename(d)
    in_folder = os.path.normcase(folder) == os.path.normcase(os.path.dirname(d))
    try:
        in_slots = os.path.normcase(folder) == os.path.normcase(str(slot_dir(d)))
    except (OSError, WordMcpError):
        in_slots = False
    if not ((in_folder and (is_save_temp_of(doc_name, name)
                            or name.startswith(staged_prefix(doc_name))))
            or (in_slots and name.startswith(".restore-") and name.endswith(".tmp"))):
        return False
    try:
        if os.path.lexists(_long_path(d)) and os.path.samefile(_long_path(nw), _long_path(d)):
            return False
    except (OSError, ValueError):
        pass
    return True


def _new_still_there(doc: str, record: dict) -> bool:
    """The entry's new version is still beside the document: its swap did not
    move it in (it never started, or it stopped between the two moves)."""
    new = record.get("new")
    return _own_temp_of(doc, new) and os.path.lexists(_long_path(new))


def _slot_identity(slot) -> dict | None:
    """Which file a backup slot is right now (file id, size, time), or None."""
    try:
        st = os.stat(_long_path(os.fspath(slot)))
    except OSError:
        return None
    return {"ino": int(st.st_ino), "size": int(st.st_size), "mtime_ns": int(st.st_mtime_ns)}


def _staged_moves(doc: str, record: dict) -> list[tuple[str, str, object]]:
    """The backup rotation a journal entry staged: (temp, slot, the slot's
    identity when staged), kept only when both sit in this document's own
    backup folder."""
    try:
        folder = os.path.normcase(str(slot_dir(doc)))
    except (OSError, WordMcpError):
        return []
    moves = []
    for item in record.get("staged") or []:
        if not (isinstance(item, list) and len(item) == 3
                and all(isinstance(p, str) for p in item[:2])):
            continue
        tmp, slot, recorded = item
        if not (recorded is None or isinstance(recorded, dict)):
            continue
        if (os.path.normcase(os.path.dirname(tmp)) == folder
                and os.path.basename(tmp).startswith(".slot-")
                and os.path.normcase(os.path.dirname(slot)) == folder
                and os.path.basename(slot) in (PREV_SLOT, ANCHOR_SLOT)):
            moves.append((tmp, slot, recorded))
    return moves


def _land_staged(doc: str, record: dict) -> None:
    """Land a stopped save's staged rotation, each move only while its slot
    is still the file it was when staged (a newer save's slot is never
    replaced by an older copy)."""
    for tmp, slot, recorded in _staged_moves(doc, record):
        if not os.path.lexists(_long_path(tmp)):
            continue
        if _slot_identity(slot) != recorded:
            _remove_quietly(tmp)
            continue
        try:
            os.replace(_long_path(tmp), _long_path(slot))
        except OSError:
            _remove_quietly(tmp)


def _drop_staged(doc: str, record: dict) -> None:
    for tmp, _slot, _recorded in _staged_moves(doc, record):
        _remove_quietly(tmp)


def _same_bytes_as(a, b) -> bool:
    """Whether two files hold exactly the same bytes (or are one file)."""
    try:
        if os.path.samefile(_long_path(os.fspath(a)), _long_path(os.fspath(b))):
            return True
    except (OSError, ValueError):
        return False
    try:
        if os.path.getsize(_long_path(os.fspath(a))) != os.path.getsize(_long_path(os.fspath(b))):
            return False

        def digest(p):
            h = hashlib.sha256()
            with open(_long_path(os.fspath(p)), "rb") as fh:
                for chunk in iter(lambda: fh.read(1 << 20), b""):
                    h.update(chunk)
            return h.digest()
        return digest(a) == digest(b)
    except OSError:
        return False


def _held_elsewhere(doc: str, candidate: str) -> bool:
    """Whether the document or one of its backup slots already holds
    ``candidate``'s bytes, so removing it loses nothing."""
    places = [doc]
    try:
        folder = slot_dir(doc)
        places += [str(folder / PREV_SLOT), str(folder / ANCHOR_SLOT)]
    except (OSError, WordMcpError):
        pass
    return any(os.path.lexists(_long_path(p)) and _same_bytes_as(p, candidate)
               for p in places)


def _clear_hidden(path: str) -> None:
    """Make a kept file visible (an aside keeps the document's attributes)."""
    if sys.platform != "win32":
        return
    import ctypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    attrs = k32.GetFileAttributesW(_long_path(path))
    if attrs != 0xFFFFFFFF and attrs & 0x2:
        k32.SetFileAttributesW(_long_path(path), attrs & ~0x2)


def _retire_aside(doc: str, aside: str) -> str | None:
    """An old version left aside that is no longer this document's to put
    back. Removed when the document or a backup slot holds its bytes;
    otherwise renamed beside the document under a visible name (KEPT_SUFFIX),
    never over anything, so nothing later takes it for the document or
    sweeps it away. Returns the new name, or None."""
    if not os.path.lexists(_long_path(aside)):
        return None
    if _held_elsewhere(doc, aside):
        _remove_quietly(aside)
        return None
    folder = os.path.dirname(os.path.abspath(doc))
    stem, ext = os.path.splitext(os.path.basename(doc))
    for n in range(1, 100):
        target = os.path.join(folder, f"{stem}{KEPT_SUFFIX}{'' if n == 1 else f' {n}'}{ext}")
        if os.path.lexists(_long_path(target)):
            continue
        try:
            os.rename(_long_path(aside), _long_path(target))  # never replaces a file
        except FileExistsError:
            continue
        except OSError:
            return None
        try:
            _clear_hidden(target)
        except OSError:
            pass
        return target
    return None


def _move_back(aside: str, doc: str) -> bool:
    """Move the old document back to its path, never over anything there."""
    if sys.platform != "win32":
        try:
            os.link(aside, doc)
        except OSError:
            return False
        _remove_quietly(aside)
        return True
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.MoveFileExW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD]
    k32.MoveFileExW.restype = wintypes.BOOL
    return bool(k32.MoveFileExW(_long_path(aside), _long_path(doc), _MOVEFILE_WRITE_THROUGH))


def _settle_present(doc: str, record: dict) -> None:
    """A journal entry for a document that is in place: its swap never
    started, the path has been given newer content since, or it ran to its
    end and only the clean-up was cut short."""
    new, aside = record.get("new"), record.get("aside")
    if _new_still_there(doc, record):
        _remove_quietly(new)  # never swapped in: what is at the path stays
        _drop_staged(doc, record)
        if isinstance(aside, str):
            _retire_aside(doc, aside)
        return
    _settle_finished(doc, record)


def _settle_finished(doc: str, record: dict) -> None:
    """A journal entry whose swap ran to its end: the backups take the
    version from before it, and the old version still aside is no longer the
    document's to put back (kept visibly unless a slot holds it)."""
    _land_staged(doc, record)
    aside = record.get("aside")
    if isinstance(aside, str):
        _retire_aside(doc, aside)


def _never_swapped(entry: str, record: dict) -> bool:
    """An entry still under its temporary name whose old version was never
    moved aside: the server ended before the entry was in place, and the
    swap only starts once it is."""
    aside = record.get("aside")
    return entry.endswith(".writing") and not (
        isinstance(aside, str) and os.path.lexists(_long_path(aside)))


def _entries_for(doc: str) -> list[tuple[str, dict]]:
    """The document's settled journal entries. An entry a server ended before
    it could rename counts only once it can matter to the put-back: while the
    document is missing, only when its old version is aside (one whose swap
    never started is settled by _sweep_cut_off_temps once nothing is left to
    put back)."""
    key = lock_key(doc)
    present = None
    out = []
    for entry, record in _journal_entries():
        named = record.get("doc")
        if isinstance(named, str) and lock_key(named) == key and _settled(entry, record):
            if _never_swapped(entry, record):
                if present is None:
                    present = os.path.lexists(_long_path(doc))
                if not present:
                    continue
            out.append((entry, record))
    return out


# ------------------------------------------- a new version never moved in
#
# A save writes its new version beside the document under a name of its own
# (save_temp_path) and moves it in afterwards. A server ended after that file
# was started and before the swap's journal entry was in place used to leave
# it beside the document for good. Each new version is now written down
# first, as a pending mark in the journal folder that the save removes when
# it ends, so the next start of a server visits the document; and the
# document's write lock, at its outermost hold and only while it holds the
# lock across processes (so no save of this document is running in any
# server), removes the document's new versions that nothing still needs: no
# journal entry names one (a cut-off swap is put back from those), no running
# save of this or another server marked one, and nothing of the document is
# aside. An earlier version of the server wrote no marks, and its leftovers
# are removed the same way.

#: New versions this server's saves are writing or moving in right now
#: (normcased absolute paths).
_LIVE_TEMPS: set[str] = set()


def temp_mark_open(doc: str | os.PathLike, new: str | os.PathLike):
    """Write a save's new version down before it is written (best effort).
    Returns the token temp_mark_close takes when the save ends."""
    key = os.path.normcase(os.path.abspath(os.fspath(new)))
    mark = None
    with _IN_FLIGHT_GUARD:
        _LIVE_TEMPS.add(key)
    try:
        folder = _journal_dir()
        folder.mkdir(parents=True, exist_ok=True)
        mark = str(folder / f"{uuid.uuid4().hex}{_MARK_SUFFIX}")
        with _IN_FLIGHT_GUARD:
            _IN_FLIGHT.add(mark)
        with open(mark, "x", encoding="utf-8") as fh:
            fh.write(json.dumps({
                "doc": os.path.abspath(os.fspath(doc)), "new": os.path.abspath(os.fspath(new)),
                "pid": os.getpid(), "token": _OWNER_TOKEN, "pid_created": _OWNER_CREATED,
                "host": _local_host(), "time": time.time(),
            }))
    except Exception:  # noqa: BLE001 - the write lock still removes it later
        if mark is not None:
            with _IN_FLIGHT_GUARD:
                _IN_FLIGHT.discard(mark)
            try:
                os.remove(mark)
            except OSError:
                pass
        mark = None
    return mark, key


def temp_mark_close(token) -> None:
    """The save has ended: its new version is in place, removed, or named by
    the journal entry of a swap that did not finish."""
    mark, key = token
    with _IN_FLIGHT_GUARD:
        _LIVE_TEMPS.discard(key)
        if mark is not None:
            _IN_FLIGHT.discard(mark)
    if mark is not None:
        try:
            os.remove(mark)
        except OSError:
            pass


def _sweep_cut_off_temps(doc: str) -> None:
    """Remove the document's new versions that a save stopped before its swap
    left beside it, with their pending marks. Called only while this thread
    holds the document's write lock across processes (write_lock's outermost
    hold); see the comment above."""
    folder, name = os.path.split(doc)
    present = os.path.lexists(_long_path(doc))
    if not present and _swap_leftovers(doc):
        return  # a put-back may still need what is beside the document
    key = lock_key(doc)

    def is_mine(record: dict) -> bool:
        named = record.get("doc")
        return isinstance(named, str) and lock_key(named) == key

    named: set[str] = set()
    for entry, record in _journal_entries():
        new = record.get("new")
        if is_mine(record) and _settled(entry, record) and _never_swapped(entry, record):
            # Its server ended before the entry was in place, so its swap
            # never started: the new version was never confirmed.
            if _own_temp_of(doc, new):
                _remove_quietly(new)
            _drop_staged(doc, record)
            _journal_close(entry)
            continue
        if isinstance(new, str) and new:
            named.add(os.path.normcase(os.path.abspath(new)))
    marks = [(m, r) for m, r in _temp_marks() if is_mine(r)]
    with _IN_FLIGHT_GUARD:
        live = set(_LIVE_TEMPS)
    for mark, record in marks:
        new = record.get("new")
        if isinstance(new, str) and new and not _settled(mark, record):
            live.add(os.path.normcase(os.path.abspath(new)))
    try:
        entries = os.listdir(folder or ".")
    except OSError:
        entries = []
    for e in entries:
        if not is_save_temp_of(name, e):
            continue
        path = os.path.join(folder, e)
        k = os.path.normcase(path)
        if k in named or k in live or not _own_temp_of(doc, path):
            continue
        _remove_quietly(path)
    for mark, record in marks:
        new = record.get("new")
        if _settled(mark, record) and not (
                isinstance(new, str) and new and os.path.lexists(_long_path(new))):
            _journal_close(mark)


def put_back_if_aside(doc_path: str | os.PathLike, *, exclusive: bool = False) -> bool:
    """Put back a document that a save which did not finish left aside, and
    tidy up after swaps that did finish. Runs with the document's write lock
    held (write_lock calls it at its outermost hold), so no save of this
    document is running, here or in another server. True when it moved the
    document back.

    Only the document's own aside files are moved, only onto an empty path,
    and none is removed while the document is missing. The new version of
    the save that did not finish is removed once the document is back: its
    call never answered ok, so the document returns to the last version a
    call reported saved. ``exclusive``: the hold has the lock across
    processes, so the new versions of saves stopped before their swap are
    removed too (_sweep_cut_off_temps)."""
    doc = os.path.abspath(os.fspath(doc_path))
    try:
        return _put_back(doc)
    finally:
        if exclusive:
            try:
                _sweep_cut_off_temps(doc)
            except Exception:  # noqa: BLE001 - tidying never fails the hold
                pass


def _put_back(doc: str) -> bool:
    ours = _entries_for(doc)
    if os.path.lexists(_long_path(doc)):
        for entry, record in ours:
            _settle_present(doc, record)
            _journal_close(entry)
        return False
    unfinished = [(e, r) for e, r in ours if _new_still_there(doc, r)]
    for entry, record in ours:
        if (entry, record) not in unfinished:
            _settle_finished(doc, record)  # finished: never brought back over a delete
            _journal_close(entry)
    if ours:
        waiting = sorted(
            ((r.get("time") if isinstance(r.get("time"), (int, float)) else 0.0, r["aside"])
             for _e, r in unfinished
             if isinstance(r.get("aside"), str) and os.path.lexists(_long_path(r["aside"]))),
            reverse=True)
        if not waiting:
            for entry, _record in unfinished:
                _journal_close(entry)  # its old version was moved by hand
            return False
        chosen = waiting[0][1]  # the save that began last: the newest version
    else:
        # No entry (the journal could not be written, or an earlier version
        # of this server): only with a cut-off save's new version beside it,
        # since a leftover alone could be a document the user deleted.
        found = _swap_leftovers(doc)
        if not found or not _cut_off_save_evidence(doc):
            return False
        chosen = str(max(found, key=lambda f: f.stat().st_mtime))
    if not _move_back(chosen, doc):
        return False
    for entry, record in unfinished:
        if _own_temp_of(doc, record.get("new")):
            _remove_quietly(record["new"])
        _drop_staged(doc, record)
        aside = record.get("aside")
        if isinstance(aside, str) and os.path.normcase(aside) != os.path.normcase(chosen):
            _retire_aside(doc, aside)  # an older save's, not the document now
        _journal_close(entry)
    return True


#: How long a writing call waits for a document's write lock to put it back
#: before it runs (a writer that holds the lock puts it back itself).
PUT_BACK_WAIT_SECONDS = 2.0


def put_back_before_write(path: str | os.PathLike) -> bool:
    """Before a writing call that names ``path``: when the document is
    missing and a save that did not finish has an old version of it aside,
    take its write lock, whose outermost hold puts it back (with every check
    put_back_if_aside makes). A read never comes here. Never in a read-only
    server, never outside the allowed folders, and it never raises: the call
    itself answers whatever is wrong with the path. True when it put the
    document back."""
    if not RECOVERY_ALLOWED:
        return False
    try:
        check_path(path, "modify document")
        doc = os.path.abspath(os.fspath(path))
        if os.path.lexists(_long_path(doc)) or not _swap_leftovers(doc):
            return False
        mutex = _MUTEXES.get(lock_key(doc))
        if mutex is not None and mutex._is_owned():
            return put_back_if_aside(doc)  # this thread's own hold
        with write_lock(doc, wait_seconds=PUT_BACK_WAIT_SECONDS):
            moved = put_back_on_this_hold(doc)
        return moved
    except Exception:  # noqa: BLE001
        return False


#: The arguments of a writing call that name a document it writes, or the
#: document it works on.
WRITE_TARGETS = ("file_path", "dest_path", "target_path", "output_path", "pdf_path")


def put_back_named_documents(kwargs: dict) -> frozenset:
    """The step an op that writes runs before the call (the dispatcher runs
    it from the op's spec, before the protection check; a read-only op has
    no such step): put back each document the call names that a save which
    did not finish left aside, so the call starts from the document in its
    place and never writes over it or strands it. Returns the lock keys of
    the documents put back, which the call keeps on its deadline
    (put_back_on_this_hold)."""
    done = set()
    for name in WRITE_TARGETS:
        target = kwargs.get(name)
        if isinstance(target, str) and target.strip() and put_back_before_write(target):
            done.add(lock_key(target))
    return frozenset(done)


def _would_put_back(doc: str) -> str | None:
    """The old version the document's next write lock would put back
    (put_back_if_aside's own choice, made here without moving anything),
    or None when it would put nothing back."""
    ours = _entries_for(doc)
    unfinished = [r for _e, r in ours
                  if _new_still_there(doc, r) and isinstance(r.get("aside"), str)
                  and os.path.lexists(_long_path(r["aside"]))]
    if unfinished:
        newest = max(unfinished, key=lambda r: r.get("time")
                     if isinstance(r.get("time"), (int, float)) else 0.0)
        return newest["aside"]
    if ours:
        return None  # its entries are for finished saves, or their old versions are gone
    found = _swap_leftovers(doc)
    if not found or not _cut_off_save_evidence(doc):
        return None
    try:
        return str(max(found, key=lambda f: f.stat().st_mtime))
    except OSError:
        return str(found[0])


def document_not_found(path: str | os.PathLike, first: str | None = None):
    """The refusal for a document that is not at its path. ``first`` is the
    route's own sentence (default "No file at <path>"). When a save that did
    not finish left the document aside, the answer says where it is and what
    puts it back; nothing here moves a file (reads change nothing)."""
    from .errors import DocumentNotFound

    doc = os.path.abspath(os.fspath(path))
    name = os.path.basename(doc)
    first = (first or f"No file at {path}").rstrip(". ")
    try:
        back = _would_put_back(doc)
        found = [] if back else _swap_leftovers(doc)
    except Exception:  # noqa: BLE001 - the plain answer is still true
        back, found = None, []
    if back:
        aside = os.path.basename(back)
        said = (f"{first}. A save that did not finish left the document as it was last "
                f"saved beside it, as {aside}, and its content is safe there. ")
        if RECOVERY_ALLOWED:
            exc = DocumentNotFound(
                said + f"The next change to {name} through this server puts it back, and so "
                f"does the next start of the server; you can also rename that file back to "
                f"{name}.")
            exc.hint = ("Nothing in the document was lost, and reading it moves nothing. Make "
                        "the change you wanted (the call puts the document back first), "
                        "restart the server, or rename the file named in the message back to "
                        "the document's name.")
        else:
            exc = DocumentNotFound(
                said + f"This server only reads files, so it leaves it there: rename that file "
                f"back to {name}, or make any change to {name} through a server that may change "
                "files, which puts it back first.")
            exc.hint = ("Nothing in the document was lost. Rename the file named in the "
                        "message back to the document's name, or make the change through a "
                        "server that may change files.")
        exc.aside = back
        return exc
    if found:
        try:
            aside = max(found, key=lambda f: f.stat().st_mtime).name
        except OSError:
            aside = found[0].name
        exc = DocumentNotFound(
            f"{first}. A file that a save left beside it, {aside}, may be this document as it "
            f"was: open it to check, and if it is, rename it back to {name}. Nothing puts it "
            "back on its own.")
        exc.hint = ("Open the file named in the message to check that it is this document, "
                    "then rename it back to the document's name.")
        return exc
    return DocumentNotFound(first)


def require_document(path: str | os.PathLike, first: str | None = None) -> None:
    """The check a route makes before it reads a document: the document is at
    its path, or comes back from another save's swap within the wait;
    otherwise document_not_found's refusal. Moves nothing."""
    if not exists_after_swap(path):
        raise document_not_found(path, first)


def where_aside(path: str | os.PathLike) -> str | None:
    """The name of the old version a save left aside for this missing
    document, for an answer that says where it is; None when there is none."""
    found = _swap_leftovers(path)
    if not found:
        return None
    try:
        return max(found, key=lambda f: f.stat().st_mtime).name
    except OSError:
        return found[0].name


def sweep_swap_leftovers(path: str | os.PathLike) -> None:
    """Old files a save left beside a document that is there, and that no
    journal entry accounts for (the journal could not be written, or an
    earlier version of this server): removed when the document or a backup
    slot holds their bytes, otherwise kept under a visible name. Never
    deleted otherwise (a sweep used to delete the only copy of the last
    saved version). Called by saves, under the document's lock."""
    if not os.path.exists(path):
        return
    leftovers = _swap_leftovers(path)
    if not leftovers:
        return
    named = set()
    for _entry, record in _journal_entries():
        aside = record.get("aside")
        if isinstance(aside, str):
            named.add(os.path.normcase(os.path.abspath(aside)))
    doc = os.path.abspath(os.fspath(path))
    for leftover in leftovers:
        if os.path.normcase(str(leftover)) in named:
            continue  # put_back_if_aside settles it
        _retire_aside(doc, str(leftover))


def recover_interrupted_saves(*, wait_seconds: float = 0.5,
                              budget_seconds: float = 5.0) -> list[str]:
    """Put back every document that a save which did not finish left aside,
    for the journal entries whose server is gone. Run once when a server
    starts (never in a read-only one), off the start's own path. A document
    whose lock another server holds is left to that server. Returns the
    documents put back."""
    restored: list[str] = []
    if not RECOVERY_ALLOWED:
        return restored
    seen: set[str] = set()
    stop = time.monotonic() + budget_seconds
    for entry, record in _journal_entries() + _temp_marks():
        if time.monotonic() > stop:
            break
        if not _settled(entry, record):
            continue
        doc = record.get("doc")
        if not isinstance(doc, str):
            try:
                if time.time() - os.path.getmtime(entry) > 3600:
                    _journal_close(entry)  # unreadable, and long settled
            except OSError:
                pass
            continue
        if entry.endswith(_MARK_SUFFIX):
            new = record.get("new")
            if not (isinstance(new, str) and new and os.path.lexists(_long_path(new))):
                _journal_close(entry)  # its save ended with nothing left behind
                continue
        key = lock_key(doc)
        if key in seen or not os.path.isdir(os.path.dirname(doc)):
            continue
        seen.add(key)
        missing = not os.path.lexists(_long_path(doc))
        try:
            with write_lock(doc, wait_seconds=wait_seconds):
                pass  # the outermost hold puts the document back
        except Exception:  # noqa: BLE001
            continue
        if missing and os.path.lexists(_long_path(doc)):
            restored.append(doc)
    return restored


def _replace_file_w_error(src: str, dst: str, backup: str | None = None) -> int:
    """One ReplaceFileW call: 0 when it worked, else the Windows error."""
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.ReplaceFileW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.LPCWSTR,
                                 wintypes.DWORD, ctypes.c_void_p, ctypes.c_void_p]
    k32.ReplaceFileW.restype = wintypes.BOOL
    ok = k32.ReplaceFileW(_long_path(dst), _long_path(src),
                          _long_path(backup) if backup else None,
                          _REPLACEFILE_IGNORE_MERGE_ERRORS | _REPLACEFILE_IGNORE_ACL_ERRORS,
                          None, None)
    return 0 if ok else (ctypes.get_last_error() or -1)


def _replace_file_w(src: str, dst: str) -> bool:
    """ReplaceFileW with no backup name; True when it worked."""
    return _replace_file_w_error(src, dst) == 0


#: Other named streams larger than this in all are not carried by hand.
_STREAMS_CARRY_MAX = 64 * 1024 * 1024


def _own_dacl(path: str):
    """The file's DACL when it has permissions of its own (a protected DACL
    or any entry not inherited from its folder), else None."""
    try:
        import win32security
    except ImportError:
        return None
    try:
        sd = win32security.GetFileSecurity(_long_path(path),
                                           win32security.DACL_SECURITY_INFORMATION)
        control, _rev = sd.GetSecurityDescriptorControl()
        dacl = sd.GetSecurityDescriptorDacl()
    except Exception:  # noqa: BLE001
        return None
    if dacl is None:
        return None
    protected = bool(control & win32security.SE_DACL_PROTECTED)
    explicit = any(not (dacl.GetAce(i)[0][1] & win32security.INHERITED_ACE)
                   for i in range(dacl.GetAceCount()))
    return (dacl, protected) if (protected or explicit) else None


def _own_dacl_key(path: str):
    """What makes the file's permissions its own, comparable across a swap:
    whether its DACL is protected, and its entries not inherited from its
    folder. None when it cannot be read."""
    try:
        import win32security
    except ImportError:
        return None
    try:
        sd = win32security.GetFileSecurity(_long_path(path),
                                           win32security.DACL_SECURITY_INFORMATION)
        control, _rev = sd.GetSecurityDescriptorControl()
        dacl = sd.GetSecurityDescriptorDacl()
        explicit = []
        for i in range(dacl.GetAceCount() if dacl is not None else 0):
            ace = dacl.GetAce(i)
            (kind, flags), mask = ace[0], ace[1]
            if not flags & win32security.INHERITED_ACE:
                explicit.append((kind, flags, mask,
                                 win32security.ConvertSidToStringSid(ace[-1])))
    except Exception:  # noqa: BLE001
        return None
    return bool(control & win32security.SE_DACL_PROTECTED), tuple(sorted(explicit))


def _permissions_warning(name: str) -> str:
    return (f"The change was saved, but Windows would not let the server keep {name}'s own "
            "permissions on this drive, so it now has its folder's permissions. If it was "
            "restricted (for example to you alone), set that again in its Properties, "
            "Security tab.")


def _keep_own_permissions(dst: str, own, own_key) -> list[str]:
    """After ReplaceFileW: the document's own permissions, put back when the
    swap could not carry them (REPLACEFILE_IGNORE_ACL_ERRORS lets it go on
    without them, as in a folder where users may change files but not their
    permissions), or a warning for the answer when Windows does not let the
    server set them either."""
    if own is None or own_key is None or _own_dacl_key(dst) == own_key:
        return []
    if _put_dacl(dst, own) and _own_dacl_key(dst) == own_key:
        return []
    return [_permissions_warning(os.path.basename(dst))]


def _put_dacl(path: str, own) -> bool:
    """Give the file the DACL it had (own: from _own_dacl)."""
    try:
        import win32security

        dacl, protected = own
        info = win32security.DACL_SECURITY_INFORMATION | (
            win32security.PROTECTED_DACL_SECURITY_INFORMATION if protected
            else win32security.UNPROTECTED_DACL_SECURITY_INFORMATION)
        win32security.SetNamedSecurityInfo(_long_path(path), win32security.SE_FILE_OBJECT,
                                           info, None, None, dacl, None)
        return True
    except Exception:  # noqa: BLE001
        return False


def _other_streams(path: str) -> list[str] | None:
    """Names (":name:$DATA") of the file's named streams other than its
    content and the Mark of the Web; None when they cannot be listed."""
    if sys.platform != "win32":
        return []
    import ctypes
    from ctypes import wintypes

    class _Data(ctypes.Structure):
        _fields_ = [("StreamSize", ctypes.c_longlong), ("cStreamName", ctypes.c_wchar * 296)]

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.FindFirstStreamW.restype = wintypes.HANDLE
    k32.FindFirstStreamW.argtypes = [wintypes.LPCWSTR, ctypes.c_int, ctypes.c_void_p,
                                     wintypes.DWORD]
    k32.FindNextStreamW.argtypes = [wintypes.HANDLE, ctypes.c_void_p]
    k32.FindClose.argtypes = [wintypes.HANDLE]
    data = _Data()
    h = k32.FindFirstStreamW(_long_path(path), 0, ctypes.byref(data), 0)
    if h in (None, wintypes.HANDLE(-1).value):
        return [] if ctypes.get_last_error() == 38 else None  # 38: no streams at all
    names = []
    try:
        while True:
            names.append(data.cStreamName)
            if not k32.FindNextStreamW(h, ctypes.byref(data)):
                break
    finally:
        k32.FindClose(h)
    return [n for n in names if n.lower() not in ("::$data", ":zone.identifier:$data")]


def _replace_by_hand(src: str, dst: str) -> list[str]:
    """A plain replace, then the Mark of the Web, the creation time, the
    attributes, the file's own permissions and its other named streams put
    back by hand. Returns a warning for the answer for whatever Windows
    would not let it keep (the by-hand route used to give an
    owner-only document its folder's permissions and drop its streams, and
    say nothing)."""
    import contextlib

    zone = _read_zone_identifier(dst)
    ctime = attrs = None
    with contextlib.suppress(Exception):
        ctime, attrs = _file_times_and_attrs(dst)
    own = _own_dacl(dst) if sys.platform == "win32" else None
    stream_names = _other_streams(dst)
    streams: dict[str, bytes] = {}
    streams_lost = stream_names is None
    total = 0
    for name in stream_names or []:
        short = name[1:].rsplit(":", 1)[0]
        try:
            with open(f"{dst}:{short}", "rb") as fh:
                data = fh.read(_STREAMS_CARRY_MAX + 1)
        except OSError:
            streams_lost = True
            continue
        total += len(data)
        if total > _STREAMS_CARRY_MAX:
            streams_lost = True
            break
        streams[short] = data
    replace_with_retry(src, dst)
    warnings: list[str] = []
    name = os.path.basename(dst)
    if own is not None and not _put_dacl(dst, own):
        warnings.append(_permissions_warning(name))
    for short, data in streams.items():
        try:
            with open(f"{dst}:{short}", "wb") as fh:
                fh.write(data)
        except OSError:
            streams_lost = True
    if streams_lost:
        warnings.append(
            f"The change was saved, but some extra information attached to {name} (its "
            "other named data streams, which some programs add) could not be kept.")
    if attrs is not None:
        with contextlib.suppress(Exception):
            import ctypes
            ctypes.WinDLL("kernel32", use_last_error=True).SetFileAttributesW(dst, attrs)
    if ctime is not None:
        with contextlib.suppress(Exception):
            _set_creation_time(dst, ctime)
    if zone is not None:
        _write_zone_identifier(dst, zone)
    return warnings


def replace_preserving(src: str | os.PathLike, dst: str | os.PathLike, *,
                       ticket: "RotationTicket | None" = None) -> list[str]:
    """Replace dst with src, keeping dst's ACL, creation time, attributes
    and named streams (the Mark of the Web among them) through ReplaceFileW.

    The old file goes to a backup name beside it first (so a failure can
    put it back) and is removed after; the backup slots are hard links of
    it and keep its bytes. The path is missing for the instant between the
    two moves, which readers wait out (exists_after_swap). Transient sharing
    violations are retried. If ReplaceFileW still fails, a plain replace
    keeps only the Mark of the Web, the creation time and the attributes. A
    new destination, or a platform other than Windows, is a plain atomic
    replace.

    Every swap is written down in the saves-in-progress journal first
    (``ticket``: the backup rotation staged for it, recorded so a stopped
    save still ends with the right undo). Returns warnings for the answer:
    a replace that could not keep the file's own permissions (either route:
    ReplaceFileW goes on without them where Windows will not let it set
    them) or, by hand, its other named streams says so."""
    import contextlib

    src, dst = os.fspath(src), os.fspath(dst)
    if sys.platform != "win32" or not os.path.exists(dst):
        replace_with_retry(src, dst)
        return []
    folder = os.path.dirname(os.path.abspath(dst)) or "."
    backup = os.path.join(
        folder, f"{_swap_prefix(os.path.basename(dst))}{uuid.uuid4().hex}.tmp")
    # The document's own permissions, to check after the swap: ReplaceFileW
    # goes on without them where Windows will not let it set them.
    own = _own_dacl(dst)
    own_key = _own_dacl_key(dst) if own is not None else None
    # Written down before the swap starts, so a server stopped between the
    # two moves leaves a record the next write lock or start acts on.
    entry = _journal_open(dst, backup, src, ticket)
    try:
        for delay in _RETRY_DELAYS + (None,):
            try:
                err = _replace_file_w_error(src, dst, backup)
            except (OSError, AttributeError):  # no ReplaceFileW here
                break
            if err == 0:
                with contextlib.suppress(OSError):
                    _with_retry(os.remove, backup)  # the old file; the prev slot keeps it
                return _keep_own_permissions(dst, own, own_key)
            if err == _ERROR_UNABLE_TO_MOVE_REPLACEMENT_2:
                # The old file went to the backup name and the new one could
                # not take its place: put the old one back before anything else.
                try:
                    replace_with_retry(backup, dst)
                except OSError:
                    from .errors import SaveInterrupted

                    # The journal entry and the new version stay: the next
                    # change to the document (or the next start of a server)
                    # puts it back from them. A read leaves it and names it.
                    _journal_close(entry, keep=True)
                    entry = None
                    name = os.path.basename(dst)
                    exc = SaveInterrupted(
                        f"The save could not finish, and {name} as it was is beside it as "
                        f"{os.path.basename(backup)}. The next change to {name} through this "
                        "server puts it back, and so does the next start of the server; you "
                        f"can also rename that file back to {name}.")
                    exc.aside = backup
                    raise exc from None
                break
            if delay is None or err not in (_TRANSIENT_WINERRORS
                                            | {_ERROR_UNABLE_TO_REMOVE_REPLACED}):
                break
            time.sleep(delay)
    finally:
        _journal_close(entry, keep=entry is not None and os.path.lexists(_long_path(backup)))
    try:
        return _replace_by_hand(src, dst)
    except PermissionError as exc:
        # Windows refused the replace itself, so dst is as it was (a refused
        # rename changes nothing). Callers stage their backups to move only
        # after this returns, so those are as they were too.
        from .errors import DocumentLocked

        name = os.path.basename(dst)
        why = (exc.strerror or "access denied").rstrip(".").lower()
        raise DocumentLocked(
            f"Windows refused to replace {name} ({why}), so nothing was changed: {name} "
            "and its undo backup are as they were. Another program may have the file open "
            "(a sync, backup or antivirus tool, or a viewer), or the file or its folder may "
            "not allow changes. Retry once the file is free.", path=dst) from None


def _link_or_copy(src: Path, dst: Path) -> None:
    """Hardlink src as dst; copy2 fallback for non-NTFS / cloud placeholders /
    anything the link call rejects. copy2 preserves mtime, which the anchor
    idle measurement relies on."""
    try:
        _with_retry(os.link, str(src), str(dst))
    except OSError:
        _with_retry(shutil.copy2, str(src), str(dst))


def _place_onto_slot(current: Path, slot_path: Path) -> None:
    """Capture `current`'s present content into a slot without the document
    ever leaving its own path: link (or copy) to a temp name in the slot
    folder, then atomically replace the slot."""
    tmp = slot_path.parent / f".slot-{uuid.uuid4().hex}.tmp"
    try:
        _link_or_copy(current, tmp)
        replace_with_retry(tmp, slot_path)
    except BaseException:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        raise


# ------------------------------------------------------------- slot rotation


class RotationTicket:
    """A slot rotation in two phases, so a save that is refused at the swap
    keeps the backup the user would undo to.

    prepare_rotation links (or copies) the CURRENT content to temp names in
    the slot folder and touches no slot. commit(), called only after the new
    content is in place, moves those temps onto the slots; the links still
    hold the old bytes after the swap. abort() removes the temps and leaves
    every slot as it was. (Rotating first, the old order, put the current
    content into prev before a swap that could still be refused, so a
    refused save or restore left prev holding what the document still was.)"""

    def __init__(self) -> None:
        self._moves: list[tuple[Path, Path]] = []
        self.rotated = {"prev": False, "anchor": False}

    def commit(self) -> dict:
        for tmp, slot in self._moves:
            replace_with_retry(tmp, slot)
            self.rotated["prev" if slot.name == PREV_SLOT else "anchor"] = True
        self._moves = []
        return self.rotated

    def abort(self) -> None:
        for tmp, _slot in self._moves:
            try:
                tmp.unlink(missing_ok=True)
            except OSError:
                pass
        self._moves = []


def prepare_rotation(doc_path: str | os.PathLike) -> RotationTicket:
    """Stage the rotation of `doc_path`'s slots from its CURRENT content,
    without touching a slot. The policy:

    - anchor.docx: created if absent (first mutation ever / after purge), or
      rotated when the prev slot says the document has been idle 60+ minutes
      (new session).
    - prev.docx: rotated on every call.

    Never unlinks or renames the document itself."""
    doc = Path(doc_path).resolve()
    d = slot_dir(doc, create=True)
    prev = d / PREV_SLOT
    anchor = d / ANCHOR_SLOT
    ticket = RotationTicket()

    def _stage(slot_path: Path) -> None:
        tmp = slot_path.parent / f".slot-{uuid.uuid4().hex}.tmp"
        _link_or_copy(doc, tmp)
        ticket._moves.append((tmp, slot_path))

    try:
        if not anchor.exists():
            _stage(anchor)
        elif prev.exists():
            try:
                idle = time.time() - prev.stat().st_mtime
            except OSError:
                idle = 0.0
            if idle >= ANCHOR_IDLE_SECONDS:
                _stage(anchor)
        _stage(prev)
    except BaseException:
        ticket.abort()
        raise
    return ticket


def rotate_slots(doc_path: str | os.PathLike) -> dict:
    """Rotate `doc_path`'s backup slots from its current content at once
    (prepare_rotation, then commit). A save uses the two phases itself, so
    that a refused swap leaves the slots as they were."""
    return prepare_rotation(doc_path).commit()


# ------------------------------------------------------------------ locking

_MUTEXES: dict[str, threading.RLock] = {}
_MUTEX_GUARD = threading.Lock()

#: Open write_lock holds per file in this process, nested ones included.
#: Read and changed only by the thread holding that file's mutex, so zero
#: means no hold in this process is open: a lockfile carrying our token is
#: then a leftover from a release that could not delete it, not a hold.
_DEPTH: dict[str, int] = {}

#: Deletes lockfiles a release could not, while this process lives.
_SWEEPER = lockrelease.Sweeper("ks4w-write-lock-sweeper")


def _mutex_for(key: str) -> threading.RLock:
    with _MUTEX_GUARD:
        lock = _MUTEXES.get(key)
        if lock is None:
            lock = _MUTEXES[key] = threading.RLock()
        return lock


def _pid_alive(pid: int) -> bool:
    if pid <= 0:
        return False
    if sys.platform == "win32":
        # NEVER os.kill(pid, 0) on Windows - it terminates the process.
        try:
            import ctypes

            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            STILL_ACTIVE = 259
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.OpenProcess(
                PROCESS_QUERY_LIMITED_INFORMATION, False, pid
            )
            if not handle:
                # Access denied means it exists (another user's process).
                return ctypes.get_last_error() == 5 or kernel32.GetLastError() == 5
            try:
                code = ctypes.c_ulong()
                if kernel32.GetExitCodeProcess(handle, ctypes.byref(code)):
                    return code.value == STILL_ACTIVE
                return True  # could not query; assume alive (conservative)
            finally:
                kernel32.CloseHandle(handle)
        except Exception:
            return True  # cannot tell; assume alive (never break a live lock)
    try:
        os.kill(pid, 0)
        return True
    except ProcessLookupError:
        return False
    except OSError:
        return True


def _process_create_time(pid: int) -> float | None:
    """Process creation time as a float, or None when it cannot be read.

    Windows only (ctypes GetProcessTimes, no psutil dependency); returns None
    elsewhere, which downgrades staleness detection to plain PID liveness
    rather than breaking it.
    """
    if pid <= 0 or sys.platform != "win32":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.OpenProcess(
            PROCESS_QUERY_LIMITED_INFORMATION, False, pid
        )
        if not handle:
            return None
        try:
            creation = wintypes.FILETIME()
            exit_t = wintypes.FILETIME()
            kernel_t = wintypes.FILETIME()
            user_t = wintypes.FILETIME()
            ok = kernel32.GetProcessTimes(
                handle,
                ctypes.byref(creation),
                ctypes.byref(exit_t),
                ctypes.byref(kernel_t),
                ctypes.byref(user_t),
            )
            if not ok:
                return None
            return float(
                (creation.dwHighDateTime << 32) | creation.dwLowDateTime
            )
        finally:
            kernel32.CloseHandle(handle)
    except Exception:
        return None


#: A token unique to THIS process instance, minted once at import. A bare PID
#: is not an identity: PIDs are recycled, so a process that inherited a dead
#: writer's number read that writer's leaked lockfile as its OWN (the
#: re-entrancy amnesty below) and never cleaned it up, while a process that
#: merely shared the number with some unrelated python.exe was reported as the
#: holder in the refusal message. The token settles both: re-entrancy is token
#: equality, and a lock carrying our PID but a foreign token is a recycled-PID
#: leftover, which is stale by definition.
_OWNER_TOKEN = f"{os.getpid()}-{uuid.uuid4().hex}"

#: This process's own creation time, recorded in the payload so a later
#: acquirer can tell "the PID that wrote this is still running" from "some
#: other process now holds that number".
_OWNER_CREATED = _process_create_time(os.getpid())

#: A lockfile whose content we cannot parse is only assumed abandoned after
#: this long. Zero grace was the bug that made the lock leak under load: the
#: old acquire created the file with O_CREAT|O_EXCL and wrote the payload as a
#: SECOND syscall, so a concurrent acquirer that read it in between saw an
#: EMPTY file, parsed no pid, declared it stale, deleted a LIVE lock and took
#: its own. Two writers then believed they held it, and each one's release
#: unlinked the other's file. Writing the payload before the file is visible
#: (below) makes the window impossible; this grace covers a torn write from
#: any other source. Kept under LOCK_WAIT_SECONDS so a genuinely abandoned
#: unreadable lockfile is still cleared inside one wait window.
_UNREADABLE_GRACE_SECONDS = 5.0

#: Poll interval while waiting for a live holder to release.
_POLL_SECONDS = 0.1


def _read_lock_info(lock_path: Path) -> dict:
    try:
        info = json.loads(lock_path.read_text(encoding="utf-8"))
        if isinstance(info, dict):
            return info
    except (OSError, ValueError):
        pass
    return {}


def _publish_lockfile(lock_path: Path) -> bool:
    """Make a COMPLETE lockfile appear atomically, or report that one is
    already there. The payload is written to a private temp file first and
    linked into place, so the lockfile is never observable in a half-written
    state and its timestamp is minted at the instant it becomes visible (the
    old code computed the payload once BEFORE the retry loop, so a lock
    acquired after a wait was born already aged)."""
    payload = json.dumps({
        "pid": os.getpid(),
        "token": _OWNER_TOKEN,
        "pid_created": _OWNER_CREATED,
        "time": time.time(),
        "host": _local_host(),
    })
    tmp = lock_path.parent / f".lock-{uuid.uuid4().hex}.tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as fh:
            fh.write(payload)
        try:
            os.link(str(tmp), str(lock_path))
            return True
        except FileExistsError:
            return False
        except OSError:
            # No hardlink support (non-NTFS, some network shares): fall back
            # to the exclusive-create path, still writing the payload before
            # closing the handle.
            try:
                fd = os.open(str(lock_path),
                             os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            except FileExistsError:
                return False
            try:
                os.write(fd, payload.encode("utf-8"))
            finally:
                os.close(fd)
            return True
    finally:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass


def _local_host() -> str:
    return os.environ.get("COMPUTERNAME") or socket.gethostname()


def _foreign_host(info: dict) -> bool:
    # Legacy payloads without host metadata retain same-machine behavior.
    # A named remote host cannot be assessed using this machine's PID table.
    host = info.get("host")
    return bool(host) and (not isinstance(host, str)
                           or host.casefold() != _local_host().casefold())


def _is_ours(info: dict) -> bool:
    return not _foreign_host(info) and info.get("token") == _OWNER_TOKEN


def _break_lock(lock_path: Path, judged: dict) -> None:
    """Delete a lock nobody holds (stale or unreadable), with one winner
    (core/lockrelease.py break_stale): ``judged`` is the record the acquire
    loop read, or {} for a file it could not read, and the file goes only
    while it is still that one. Two waiters that had both read a dead
    holder's lockfile used to both delete "the lockfile", and the slower one
    deleted the live lock the faster one had just published. A failure is
    left to the acquire loop, which looks again on its next pass."""
    lockrelease.break_stale(lock_path, judged, _read_lock_info,
                            _UNREADABLE_GRACE_SECONDS)


def _deletable(lock_path: Path) -> bool:
    """The lockfile is there and this process may remove it: it carries our
    token, or it cannot be read at all (the old release's rule)."""
    if not lockrelease.present(lock_path):
        return False
    info = _read_lock_info(lock_path)
    return not info or _is_ours(info)


def _is_stale(info: dict) -> bool:
    """A lock nobody can still be holding. Callers must rule out _is_ours
    first, so our own PID reaching here means the number was recycled."""
    if _foreign_host(info):
        return False  # Wait/refuse; only the remote host can establish liveness.
    pid = info.get("pid", -1)
    if not isinstance(pid, int) or not _pid_alive(pid):
        return True
    # A slow live holder retains ownership regardless of elapsed time.
    # Timeout the waiter; never admit a second writer based on age alone.
    if pid == os.getpid():
        # Our own PID under a foreign token: the number was recycled and the
        # writer that held this lock is gone.
        return True
    born = info.get("pid_created")
    now_born = _process_create_time(pid)
    if born is not None and now_born is not None and born != now_born:
        # Same number, different process: Windows recycled the PID. Asking
        # only "is that PID alive" would treat a stranger's process as the
        # live holder and wait the full window for a lock nobody holds.
        return True
    return False


def _acquire_lockfile(
    lock_path: Path, doc_name: str, *, adopt_own: bool = False,
    held_here=None, wait_seconds: float | None = None,
) -> bool:
    """Create the advisory lockfile. Returns True when this call created it
    (and must therefore remove it); False for a re-entrant same-process hold.
    Raises MutationLockTimeout when a live holder does not release in time.

    ``adopt_own`` is set by the outermost hold in this process. A lockfile
    with our token is then a leftover that an earlier release could not
    delete, not a hold, so this call takes it over (returns True) and the
    hold releases it when it ends; but only while ``held_here()`` says no
    hold in this process has that lockfile open. Otherwise it is a live
    hold of this process and this call waits for it (a thread that
    reached the lock under another key adopted a lockfile another thread
    held, and two saves wrote at once)."""
    deadline = time.monotonic() + (LOCK_WAIT_SECONDS if wait_seconds is None else wait_seconds)
    while True:
        if _publish_lockfile(lock_path):
            return True
        info = _read_lock_info(lock_path)
        if _is_ours(info):
            if adopt_own and held_here is not None and held_here():
                if time.monotonic() > deadline:
                    raise MutationLockTimeout(
                        f"{doc_name} is being modified by another call in this server. "
                        f"Waited {int(LOCK_WAIT_SECONDS if wait_seconds is None else wait_seconds)}s; "
                        "retry once that operation finishes.")
                time.sleep(_POLL_SECONDS)
                continue
            if adopt_own:
                return True
            # This process instance already holds it; the in-process mutex
            # (held by the caller) is the real serializer and a nested
            # acquisition must not deadlock.
            return False
        if not info:
            # Unparseable: give a torn write a moment to settle, then treat a
            # persistently unreadable lock as abandoned.
            try:
                born = lock_path.stat().st_mtime
            except OSError:
                continue                      # it vanished; try again
            if time.time() - born > _UNREADABLE_GRACE_SECONDS:
                _break_lock(lock_path, info)
            elif time.monotonic() > deadline:
                raise MutationLockTimeout(
                    f"{doc_name} is locked by a write.lock this process "
                    f"cannot read. Waited {int(LOCK_WAIT_SECONDS)}s; retry, "
                    f"or delete {lock_path} if no other kitchensink4word "
                    "process is running."
                )
            else:
                time.sleep(_POLL_SECONDS)
            continue
        if _is_stale(info):
            _break_lock(lock_path, info)
            continue
        if time.monotonic() > deadline:
            pid = info.get("pid")
            stamp = info.get("time", 0.0)
            age = (
                time.time() - stamp
                if isinstance(stamp, (int, float))
                else None
            )
            holder = f"PID {pid}"
            if age is not None:
                holder += f", held for {int(age)}s"
            raise MutationLockTimeout(
                f"{doc_name} is being modified by another kitchensink4word "
                f"process ({holder}). Waited {int(LOCK_WAIT_SECONDS)}s; "
                "retry once that operation finishes."
            )
        time.sleep(_POLL_SECONDS)


def _release_lockfile(lock_path: Path) -> bool:
    """Remove the lockfile ONLY while it is still ours, and make sure it went.

    Unconditional unlink is how a leaked lock outlived every writer: once two
    processes believed they held the lock, each release deleted whichever file
    happened to be there, including a live one, and the last writer to publish
    was left with nobody to clean up after it.

    A failed unlink is retried (a waiter reading the file blocks the delete
    for a moment on Windows). Returns True once nothing of ours is left, and
    False when the file is still ours after every retry; write_lock then
    hands it to the sweeper."""
    return lockrelease.release_lockfile(lock_path, _deletable)


#: Threads that must never take a write lock (see forbid_write_lock_on_this_thread).
_NO_LOCK_HERE = threading.local()


def forbid_write_lock_on_this_thread() -> None:
    """Mark the current thread as one that never takes a write lock: a COM
    worker, whose caller holds the document's lock for the whole operation
    and waits for the worker. A hold taken on the worker would wait for its
    own caller, so write_lock refuses at once there instead."""
    _NO_LOCK_HERE.forbidden = True


#: Lockfiles this process has open right now, by normcased path, with the
#: number of outermost holds on them. A lockfile carrying this
#: process's token is a leftover only while this says none is open.
_LOCKFILE_HOLDS: dict[str, int] = {}

#: Per thread: the documents (lock keys) whose outermost hold, open now,
#: put the document back from where a save that did not finish left it.
_PUT_BACK = threading.local()


def put_back_on_this_hold(doc_path: str | os.PathLike) -> bool:
    """Whether the document was left aside by a save that did not finish and
    was put back for this call: by this thread's open hold of its write lock,
    or by the call's own before-write step just before it ran
    (put_back_named_documents, kept on the call's deadline). A restore uses
    it to refuse rather than restore an older version over the last saved
    one its caller has not seen."""
    from . import deadline as _deadline

    key = lock_key(doc_path)
    return (key in getattr(_PUT_BACK, "keys", ())
            or key in getattr(_deadline._CURRENT.get(), "put_back", ()))


@contextmanager
def write_lock(doc_path: str | os.PathLike, *, wait_seconds: float | None = None):
    """Serialize the full read-modify-validate-save cycle of one document.

    In-process mutex (per lock_key) + cross-process advisory lockfile in
    the document's slot folder. Hold this around DocxPackage(...) through
    pkg.save() so every mutation sees the previous one's result and response
    metadata (paragraph indices etc.) is computed against settled state.

    The outermost hold first puts the document back if a save that did not
    finish left it aside, and settles that save's journal entries
    (put_back_if_aside). ``wait_seconds`` bounds the wait for another
    holder (default LOCK_WAIT_SECONDS).
    """
    if getattr(_NO_LOCK_HERE, "forbidden", False):
        raise RuntimeError(
            "a COM worker thread never takes a document's write lock: its caller "
            "holds it for the whole operation")
    # Public entry that takes an arbitrary path (server.py copy_document and
    # ops/batch call it directly); slot/backup paths all derive from doc_path,
    # so gating it here covers them too. No-op unless KS4W_ALLOWED_ROOTS is set.
    check_path(doc_path, "modify document")
    refuse_backup_edit(doc_path)  # never in place inside a backup folder
    key = lock_key(doc_path)
    mutex = _mutex_for(key)
    if wait_seconds is None:
        mutex.acquire()
    elif not mutex.acquire(timeout=max(0.0, float(wait_seconds))):
        raise MutationLockTimeout(
            f"{Path(doc_path).name} is being modified by another call in this server. "
            f"Waited {int(wait_seconds)}s; retry once that operation finishes.")
    depth = _DEPTH.get(key, 0)
    _DEPTH[key] = depth + 1
    owns_lockfile = False
    lock_path: Path | None = None
    lp_key: str | None = None
    counted = False
    put_back_here = False
    try:
        try:
            d = slot_dir(doc_path, create=True)
            lock_path = d / LOCK_FILE_NAME
        except (OSError, WordMcpError):
            # Cannot host a lockfile (a file may block the backup
            # folder; the save that needs the folder says so); the mutex
            # still serializes.
            lock_path = None
        if lock_path is not None:
            lp_key = os.path.normcase(str(lock_path))
            owns_lockfile = _acquire_lockfile(
                lock_path, Path(doc_path).name, adopt_own=depth == 0,
                held_here=lambda: _LOCKFILE_HOLDS.get(lp_key, 0) > 0,
                wait_seconds=wait_seconds,
            )
            if owns_lockfile:
                _SWEEPER.forget(key)
            if depth == 0:
                with _MUTEX_GUARD:
                    _LOCKFILE_HOLDS[lp_key] = _LOCKFILE_HOLDS.get(lp_key, 0) + 1
                counted = True
        if depth == 0 and RECOVERY_ALLOWED:
            try:
                put_back_here = put_back_if_aside(doc_path, exclusive=owns_lockfile)
            except Exception:  # noqa: BLE001 - recovery never fails the hold
                put_back_here = False
            if put_back_here:
                keys = getattr(_PUT_BACK, "keys", None)
                if keys is None:
                    keys = _PUT_BACK.keys = set()
                keys.add(key)
        yield
    finally:
        try:
            if put_back_here:
                getattr(_PUT_BACK, "keys", set()).discard(key)
            if (
                owns_lockfile and lock_path is not None
                and not _release_lockfile(lock_path)
            ):
                _SWEEPER.add(key, lock_path, mutex, _deletable)
        finally:
            if counted and lp_key is not None:
                with _MUTEX_GUARD:
                    left = _LOCKFILE_HOLDS.get(lp_key, 0) - 1
                    if left > 0:
                        _LOCKFILE_HOLDS[lp_key] = left
                    else:
                        _LOCKFILE_HOLDS.pop(lp_key, None)
            if depth:
                _DEPTH[key] = depth
            else:
                _DEPTH.pop(key, None)
            mutex.release()
