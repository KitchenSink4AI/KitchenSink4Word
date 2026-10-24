"""What belongs to a document file rather than to its contents, for tests
that check a save keeps it: the Mark of the Web (the Zone.Identifier
stream), another named stream, an owner-only ACL and the creation time.
Windows only; pywin32 is a product dependency."""

from __future__ import annotations

import datetime

MOTW = b"[ZoneTransfer]\r\nZoneId=3\r\nHostUrl=https://example.com/report.docx\r\n"
CUSTOM_STREAM = "ks4w.test"
OLD_CREATION = datetime.datetime(2020, 1, 2, 3, 4, 5, tzinfo=datetime.timezone.utc)


def read_stream(path, name: str) -> bytes | None:
    try:
        with open(f"{path}:{name}", "rb") as fh:
            return fh.read()
    except OSError:
        return None


def owner_only_sddl(path) -> str:
    import win32security

    sd = win32security.GetFileSecurity(str(path), win32security.DACL_SECURITY_INFORMATION)
    return win32security.ConvertSecurityDescriptorToStringSecurityDescriptor(
        sd, win32security.SDDL_REVISION_1, win32security.DACL_SECURITY_INFORMATION)


def creation_time(path) -> datetime.datetime:
    import pywintypes  # noqa: F401  (loads the time type)
    import win32con
    import win32file

    h = win32file.CreateFile(str(path), win32con.GENERIC_READ, 7, None, win32con.OPEN_EXISTING,
                             win32file.FILE_FLAG_BACKUP_SEMANTICS, None)
    try:
        created, _accessed, _written = win32file.GetFileTime(h)
    finally:
        h.Close()
    return created.astimezone(datetime.timezone.utc)


def mark(path) -> dict:
    """Give the file a Mark of the Web, a custom stream, an old creation time
    and an explicit owner-only ACL (inheritance off). Returns snapshot()."""
    import ntsecuritycon as con
    import win32api
    import win32con
    import win32file
    import win32security
    import pywintypes

    with open(f"{path}:Zone.Identifier", "wb") as fh:
        fh.write(MOTW)
    with open(f"{path}:{CUSTOM_STREAM}", "wb") as fh:
        fh.write(b"custom")
    h = win32file.CreateFile(str(path), win32con.GENERIC_WRITE, 7, None, win32con.OPEN_EXISTING,
                             win32file.FILE_FLAG_BACKUP_SEMANTICS, None)
    try:
        win32file.SetFileTime(h, pywintypes.Time(OLD_CREATION), None, None)
    finally:
        h.Close()
    tok = win32security.OpenProcessToken(win32api.GetCurrentProcess(), win32security.TOKEN_QUERY)
    me = win32security.GetTokenInformation(tok, win32security.TokenUser)[0]
    acl = win32security.ACL()
    acl.AddAccessAllowedAce(win32security.ACL_REVISION, con.FILE_ALL_ACCESS, me)
    win32security.SetNamedSecurityInfo(
        str(path), win32security.SE_FILE_OBJECT,
        win32security.DACL_SECURITY_INFORMATION | win32security.PROTECTED_DACL_SECURITY_INFORMATION,
        None, None, acl, None)
    return snapshot(path)


def snapshot(path) -> dict:
    return {
        "motw": read_stream(path, "Zone.Identifier"),
        "custom_stream": read_stream(path, CUSTOM_STREAM),
        "acl": owner_only_sddl(path),
        "created": creation_time(path),
    }
