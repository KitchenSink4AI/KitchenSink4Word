"""A document's own permissions are kept, or the answer says they were not.

In a folder where users may change files but not their permissions (an OWNER
RIGHTS entry that grants Modify, as shared folders often have), Windows lets
nobody but an administrator set a file's permissions. A save in place makes a
new file there, and ReplaceFileW (with REPLACEFILE_IGNORE_ACL_ERRORS) cannot
give it the old file's own permissions: a document restricted to its owner
came out with the folder's permissions after its first edit, and the answer
said nothing. The save now compares the document's own permissions after the
swap, puts them back where Windows allows it, and otherwise says so in
save_warning, on the normal route as on the by-hand one. In an ordinary folder
nothing changes: the permissions are kept and no warning is given. File tier,
no Word.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import sys

import pytest

from word_mcp import server as srv
from word_mcp.core import safesave
from word_mcp.ops import backups

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="Windows permissions")

QUIET = dict(creationflags=0x08000000, capture_output=True, stdin=subprocess.DEVNULL, text=True)


def _icacls(*args):
    return subprocess.run(["icacls", *map(str, args)], **QUIET)


@pytest.fixture
def share(tmp_path):
    """A folder where the user may change files but not their permissions."""
    folder = tmp_path / "share"
    folder.mkdir()
    user = os.environ["USERNAME"]
    r = _icacls(folder, "/inheritance:r", "/grant:r", f"{user}:(OI)(CI)(M)",
                "/grant:r", "*S-1-3-4:(OI)(CI)(M)", "/grant:r", "*S-1-5-18:(OI)(CI)(F)")
    assert r.returncode == 0, r.stdout + r.stderr
    yield folder
    _icacls(folder, "/grant", f"{user}:(OI)(CI)(F)", "/T")


def _own_key(path):
    """The file's own permissions: whether its DACL is protected, and its explicit entries."""
    import win32security

    sd = win32security.GetFileSecurity(str(path), win32security.DACL_SECURITY_INFORMATION)
    control, _rev = sd.GetSecurityDescriptorControl()
    dacl = sd.GetSecurityDescriptorDacl()
    own = []
    for i in range(dacl.GetAceCount()):
        (kind, flags), mask, sid = dacl.GetAce(i)[:3]
        if not flags & win32security.INHERITED_ACE:
            own.append((kind, flags, mask, win32security.ConvertSidToStringSid(sid)))
    return bool(control & win32security.SE_DACL_PROTECTED), sorted(own)


def _restricted(tmp_path, folder, name):
    """A made-up document restricted to its owner and SYSTEM, moved into ``folder`` (a move
    keeps a file's own permissions)."""
    user = os.environ["USERNAME"]
    p = tmp_path / name
    srv.create_document(str(p), title="Own")
    srv.insert_paragraphs(str(p), [{"text": "Restricted to its owner."}], live="off")
    r = _icacls(p, "/inheritance:r", "/grant:r", f"{user}:(F)", "/grant:r", "*S-1-5-18:(F)")
    assert r.returncode == 0, r.stdout + r.stderr
    q = folder / name
    old_prev = safesave.slot_dir(p) / safesave.PREV_SLOT
    os.rename(p, q)
    # Its undo slot made in the new folder, as the server makes it there (the slot folder and
    # the copy take that folder's permissions).
    shutil.copyfile(old_prev, safesave.slot_dir(q, create=True) / safesave.PREV_SLOT)
    assert safesave._own_dacl(str(q)) is not None
    return q


def _edit(op, q):
    if op == "insert_paragraphs":
        return srv.insert_paragraphs(str(q), [{"text": "An edit."}], live="off")
    if op == "set_track_changes":
        return srv.set_track_changes(str(q), True)
    return backups.restore_backup(str(q), "prev")


OPS = ["insert_paragraphs", "set_track_changes", "restore_backup"]


@pytest.mark.parametrize("op", OPS)
def test_where_permissions_cannot_be_kept_the_answer_says_so(tmp_path, share, op):
    q = _restricted(tmp_path, share, f"{op}.docx")
    before = _own_key(q)
    result = _edit(op, q)
    kept = _own_key(q) == before
    assert kept or "permissions" in result.get("save_warning", ""), (
        "the document's own permissions were replaced by the folder's and the answer said "
        f"nothing: {result}\n{_icacls(q).stdout}")


@pytest.mark.parametrize("op", OPS)
def test_in_an_ordinary_folder_they_are_kept_without_a_warning(tmp_path, op):
    folder = tmp_path / "plain"
    folder.mkdir()
    q = _restricted(tmp_path, folder, f"{op}.docx")
    before = _own_key(q)
    result = _edit(op, q)
    assert _own_key(q) == before, _icacls(q).stdout
    assert "save_warning" not in result, result


def test_a_document_with_only_its_folders_permissions_gets_no_warning(tmp_path, share):
    q = share / "Plain.docx"
    srv.create_document(str(q), title="Plain")
    assert safesave._own_dacl(str(q)) is None
    result = srv.insert_paragraphs(str(q), [{"text": "An edit."}], live="off")
    assert "save_warning" not in result, result
