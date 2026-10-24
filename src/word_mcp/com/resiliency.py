"""Word's crash records.

When Word stops while it is opening a document, it keeps a record of that
document, and the next time any Word opens the same path it asks first:
"The last time you opened '<file>', it caused a serious error. Do you still
want to open it?" DisplayAlerts does not suppress that question, so in this
server's hidden Word nobody could answer it: the call blocked until its
timeout and the dialog could appear on the user's desktop.

Measured on Word 16 (on a private desktop, the process ended by
its own PID):

- While Documents.Open runs, Word writes a value naming the file under
  HKCU\\Software\\Microsoft\\Office\\<version>\\Word\\Resiliency\\StartupItems
  and removes it when the open completes.
- If the process ends mid-open, that value stays. The next Word to start
  (this server's next hidden Word or the user's own) moves it into
  ...\\Resiliency\\DisabledItems as a document record (type 2) before it
  opens anything, and opening that path then raises the question.
- Answering Yes in Word removes the record.

This server ends its own hidden Word when an operation outruns its timeout,
so it can cause such a record itself. Two uses follow:

- every hidden-Word route refuses a path that either key names, before Word
  starts, with the remedy (`naming`);
- after the server ends its own hidden Word, it removes only the records that
  Word wrote, attributed by its PID (`snapshot`, `remove_owned`). A
  StartupItems value carries the writing Word's PID in its 24-byte header
  (bytes 4-7, measured on Word 16); the cleanup removes a StartupItems value
  only when that PID is one the server just ended, and a DisabledItems value
  (which carries no PID) only when it is the promotion of a StartupItems
  value the same cleanup owned for the same path. A record the server did not
  cause (the user's own, an add-in's, another program's), an ownerless
  DisabledItems value with no owned StartupItems behind it, and anything at
  all when the baseline could not be read in full, are never touched.

Word also keeps a recovery record for every document it has open, under
...\\Resiliency\\DocumentRecovery: one subkey per document, holding one binary
value whose bytes 4-7 are the PID of the Word that wrote it and whose path
follows at byte 12 (measured on Word 16: written when Documents.Open
returns, a read-only open included, and removed by Word when it closes the
document). A Word ended by its PID leaves it, and the next Word to start
offers that file as recovered. The cleanup removes such a record by the same
rule as a StartupItems value: new since the call began, naming a file that
Word was handed, written by a PID the server just ended. A recovery record
never makes a route refuse a file (`naming` reads only the two crash keys).

Every function here reads or writes the registry only; none raises on a
registry it cannot read.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

#: The Office root under HKEY_CURRENT_USER. A module constant so tests can
#: point the whole module at a scratch key of their own.
OFFICE_ROOT = r"Software\Microsoft\Office"

#: The two keys that name a document Word will ask about: StartupItems while
#: the record is pending, DisabledItems once a Word start has moved it.
KINDS = ("StartupItems", "DisabledItems")

#: The key whose subkeys are Word's per-document recovery records.
RECOVERY = "DocumentRecovery"

#: The first DWORD of a recovery record's value (measured on Word 16).
_RECOVERY_LAYOUT = 4

#: The record type Word uses for a document (1 is an add-in).
_DOCUMENT = 2


def _norm(path) -> str:
    return os.path.normcase(os.path.normpath(str(path)))


def _forms(path) -> set[str]:
    """The forms of a path Word may have recorded: as given (made absolute)
    and fully resolved. The hidden-Word routes hand Word the resolved form."""
    out = {_norm(os.path.abspath(str(path)))}
    try:
        out.add(_norm(Path(path).resolve()))
    except OSError:
        pass
    return out


def _looks_like_a_path(text: str) -> bool:
    return len(text) > 3 and (text[1:3] in (":\\", ":/") or text[:2] in ("\\\\", "//"))


def document_path(blob) -> str | None:
    """The document path a StartupItems or DisabledItems value names, or None
    (an add-in record, or a layout this reader does not know).

    DisabledItems: DWORD type | DWORD path bytes | DWORD name bytes | the
    path in UTF-16 with its NUL | the name. StartupItems: a 24-byte header
    and a DWORD length, then the same record. Other offsets up to 64 bytes
    are tried as well, so a header of another length in another Office
    version is still read; a candidate counts only when its text is a path.
    """
    if not isinstance(blob, (bytes, bytearray)):
        return None
    data = bytes(blob)
    for start in (0, 28, *range(4, 68, 4)):
        rec = data[start:]
        if len(rec) < 14:
            continue
        if int.from_bytes(rec[0:4], "little") != _DOCUMENT:
            continue
        size = int.from_bytes(rec[4:8], "little")
        if size < 4 or size % 2 or 12 + size > len(rec):
            continue
        text = rec[12:12 + size].decode("utf-16-le", "replace").split("\x00", 1)[0]
        if _looks_like_a_path(text):
            return text
    return None


def startup_pid(blob) -> int | None:
    """The PID of the Word that wrote a StartupItems value, from its 24-byte
    header (bytes 4-7; measured on Word 16), or None when
    the value is not a StartupItems document record. The header is
    id(4) | PID(4) | 6(4) | 1(4) | FILETIME(8), then a DWORD length, then the
    same record DisabledItems holds (its document type DWORD at offset 28).
    DisabledItems values carry no PID, so this returns None for them."""
    if not isinstance(blob, (bytes, bytearray)):
        return None
    data = bytes(blob)
    if len(data) < 28:
        return None
    inner = data[28:]
    if len(inner) < 4 or int.from_bytes(inner[0:4], "little") != _DOCUMENT:
        return None
    return int.from_bytes(data[4:8], "little")


def recovery_path(blob) -> str | None:
    """The document path a DocumentRecovery value names, or None: DWORD 4 |
    DWORD PID | DWORD path length in characters (its NUL included) | the path
    in UTF-16."""
    if not isinstance(blob, (bytes, bytearray)):
        return None
    data = bytes(blob)
    if len(data) < 16 or int.from_bytes(data[0:4], "little") != _RECOVERY_LAYOUT:
        return None
    chars = int.from_bytes(data[8:12], "little")
    if chars < 4 or 12 + 2 * chars > len(data):
        return None
    text = data[12:12 + 2 * chars].decode("utf-16-le", "replace").split("\x00", 1)[0]
    return text if _looks_like_a_path(text) else None


def recovery_pid(blob) -> int | None:
    """The PID of the Word that wrote a DocumentRecovery value (bytes 4-7),
    or None when the value is not one this reader knows."""
    if recovery_path(blob) is None:
        return None
    return int.from_bytes(bytes(blob)[4:8], "little")


def _version_keys(winreg) -> list[str]:
    """Every installed Office version key ("16.0", "15.0", ...)."""
    out = []
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, OFFICE_ROOT) as key:
            i = 0
            while True:
                try:
                    name = winreg.EnumKey(key, i)
                except OSError:
                    break
                i += 1
                parts = name.split(".")
                if len(parts) == 2 and all(p.isdigit() for p in parts):
                    out.append(name)
    except OSError:
        pass
    return out


def _values():
    """(key path, value name, value, value type, kind) for every value in
    the two keys of every Office version. Unreadable keys are skipped."""
    if sys.platform != "win32":
        return
    import winreg

    for version in _version_keys(winreg):
        for kind in KINDS:
            path = rf"{OFFICE_ROOT}\{version}\Word\Resiliency\{kind}"
            try:
                key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, path)
            except OSError:
                continue
            with key:
                i = 0
                while True:
                    try:
                        name, value, vtype = winreg.EnumValue(key, i)
                    except OSError:
                        break
                    i += 1
                    yield path, name, value, vtype, kind


def records() -> list[dict]:
    """Every document record in both keys: {key, name, kind, path, pid}.
    pid is the writing Word's PID for a StartupItems value, None otherwise."""
    out = []
    for path, name, value, _vtype, kind in _values():
        doc = document_path(value)
        if doc:
            out.append({"key": path, "name": name, "kind": kind, "path": doc,
                        "pid": startup_pid(value) if kind == "StartupItems" else None})
    return out


def recovery_records() -> list[dict]:
    """Every DocumentRecovery record Word keeps: {key (its subkey), name (the
    value), kind, path, pid}. Unreadable keys are skipped."""
    if sys.platform != "win32":
        return []
    import winreg

    out = []
    for version in _version_keys(winreg):
        base = rf"{OFFICE_ROOT}\{version}\Word\Resiliency\{RECOVERY}"
        try:
            top = winreg.OpenKey(winreg.HKEY_CURRENT_USER, base)
        except OSError:
            continue
        with top:
            subs, i = [], 0
            while True:
                try:
                    subs.append(winreg.EnumKey(top, i))
                except OSError:
                    break
                i += 1
        for sub in subs:
            path = rf"{base}\{sub}"
            try:
                key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, path)
            except OSError:
                continue
            with key:
                j = 0
                while True:
                    try:
                        name, value, _vtype = winreg.EnumValue(key, j)
                    except OSError:
                        break
                    j += 1
                    doc = recovery_path(value)
                    if doc:
                        out.append({"key": path, "name": name, "kind": RECOVERY, "path": doc,
                                    "pid": recovery_pid(value)})
    return out


def naming(*paths) -> list[dict]:
    """The document records that name any of these paths."""
    wanted: set[str] = set()
    for p in paths:
        wanted |= _forms(p)
    if not wanted:
        return []
    return [r for r in records() if _norm(r["path"]) in wanted]


#: winreg's EnumValue / EnumKey raise OSError with this winerror when there
#: are no more items; any other winerror is a real read failure.
_ERROR_NO_MORE_ITEMS = 259


def snapshot() -> frozenset | None:
    """The identity (key, value name) of every value in both keys now, of
    any kind, so a later cleanup can tell which values are new.

    Returns None when the baseline cannot be read IN FULL: a key
    that exists but cannot be opened or enumerated makes the whole baseline
    untrustworthy, and a cleanup that gets None touches nothing. A key that
    simply does not exist is not a failure (it holds no records)."""
    if sys.platform != "win32":
        return frozenset()
    import winreg

    out: set = set()

    def values_of(path) -> bool:
        """Add every value of one key; False when the key exists but could
        not be read in full."""
        try:
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, path)
        except FileNotFoundError:
            return True  # the key does not exist: no records, nothing missed
        except OSError:
            return False  # exists but unreadable: the baseline is not trustworthy
        with key:
            i = 0
            while True:
                try:
                    name, _value, _vtype = winreg.EnumValue(key, i)
                except OSError as exc:
                    if getattr(exc, "winerror", None) == _ERROR_NO_MORE_ITEMS:
                        return True
                    return False  # a partial read is not a trustworthy baseline
                i += 1
                out.add((path, name))

    for version in _version_keys(winreg):
        for kind in KINDS:
            if not values_of(rf"{OFFICE_ROOT}\{version}\Word\Resiliency\{kind}"):
                return None
        base = rf"{OFFICE_ROOT}\{version}\Word\Resiliency\{RECOVERY}"
        try:
            top = winreg.OpenKey(winreg.HKEY_CURRENT_USER, base)
        except FileNotFoundError:
            continue
        except OSError:
            return None
        with top:
            subs, i = [], 0
            while True:
                try:
                    subs.append(winreg.EnumKey(top, i))
                except OSError as exc:
                    if getattr(exc, "winerror", None) == _ERROR_NO_MORE_ITEMS:
                        break
                    return None
                i += 1
        for sub in subs:
            if not values_of(rf"{base}\{sub}"):
                return None
    return frozenset(out)


def _delete_if_unchanged(winreg, rec) -> bool:
    """Delete rec's value only if its CURRENT bytes still name the same path
    (and, for a StartupItems value, still carry the same PID). Rereading
    immediately before the delete means a value another writer replaced
    between the enumeration and here is left alone, not deleted on its stale
    identity. Not an atomic compare-and-delete: it only
    narrows the race."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rec["key"], 0,
                            winreg.KEY_QUERY_VALUE | winreg.KEY_SET_VALUE) as key:
            try:
                value, vtype = winreg.QueryValueEx(key, rec["name"])
            except FileNotFoundError:
                return False
            if vtype != winreg.REG_BINARY:
                return False
            doc = document_path(value)
            if doc is None or _norm(doc) != _norm(rec["path"]):
                return False
            if rec["kind"] == "StartupItems" and startup_pid(value) != rec["pid"]:
                return False
            winreg.DeleteValue(key, rec["name"])
            return True
    except OSError:
        return False


def remove_owned(paths, before, ended_pids, owned_paths=None) -> tuple[list[dict], set]:
    """Remove the crash records the server's own ending of a Word caused, and
    only those. A record is the server's only when:

    - it names one of `paths` (a file that Word was handed), and
    - its identity (key, value name) is not in `before` (so it is new since
      the call began; `before` None means the baseline was not trustworthy,
      and then nothing is removed), and
    - for a StartupItems value, the writing PID in its header is one of
      `ended_pids` (a Word this server just ended); for a DisabledItems value
      (no PID), the path is one already owned through such a StartupItems
      value in this cleanup (its promotion by a later Word start); for a
      DocumentRecovery record, the writing PID it carries is one of
      `ended_pids`.

    Returns (records removed, the owned paths so far) so a second pass over
    the same scope carries the ownership forward. Never raises; a value that
    cannot be removed is left and reported only in the return value. Foreign
    same-file records, ownerless DisabledItems values and pre-existing
    records are never removed."""
    owned = set(owned_paths or ())
    if before is None or not paths or not ended_pids or sys.platform != "win32":
        return [], owned
    import winreg

    wanted: set[str] = set()
    for p in paths:
        wanted |= _forms(p)
    ended = {int(p) for p in ended_pids}
    removed: list[dict] = []
    # First the StartupItems values a PID we ended wrote: they are provably
    # ours, and each makes its path owned for the DisabledItems pass.
    current = [r for r in records() if _norm(r["path"]) in wanted
               and (r["key"], r["name"]) not in before]
    for rec in current:
        if rec["kind"] == "StartupItems" and rec["pid"] in ended:
            if _delete_if_unchanged(winreg, rec):
                removed.append(rec)
                owned.add(_norm(rec["path"]))
    # Then DisabledItems values that are the promotion of an owned StartupItems
    # value for the same path (no PID of their own to go by).
    for rec in current:
        if rec["kind"] == "DisabledItems" and _norm(rec["path"]) in owned:
            if _delete_if_unchanged(winreg, rec):
                removed.append(rec)
    # And the recovery records a PID we ended wrote for a file it was handed.
    for rec in recovery_records():
        if (_norm(rec["path"]) in wanted and (rec["key"], rec["name"]) not in before
                and rec["pid"] in ended and _delete_recovery_if_unchanged(winreg, rec)):
            removed.append(rec)
    return removed, owned


def _delete_recovery_if_unchanged(winreg, rec) -> bool:
    """Delete a recovery record's value only if its CURRENT bytes still name
    the same path with the same PID, then its subkey once nothing is left in
    it (as _delete_if_unchanged: a reread right before the delete)."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rec["key"], 0,
                            winreg.KEY_QUERY_VALUE | winreg.KEY_SET_VALUE) as key:
            try:
                value, vtype = winreg.QueryValueEx(key, rec["name"])
            except FileNotFoundError:
                return False
            if vtype != winreg.REG_BINARY:
                return False
            doc = recovery_path(value)
            if doc is None or _norm(doc) != _norm(rec["path"]) or recovery_pid(value) != rec["pid"]:
                return False
            winreg.DeleteValue(key, rec["name"])
            subkeys, values, _when = winreg.QueryInfoKey(key)
        if not subkeys and not values:
            parent, _sep, leaf = rec["key"].rpartition("\\")
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, parent, 0,
                                    winreg.KEY_SET_VALUE | winreg.KEY_QUERY_VALUE) as up:
                    winreg.DeleteKey(up, leaf)
            except OSError:
                pass  # an empty subkey left behind names no document
        return True
    except OSError:
        return False
