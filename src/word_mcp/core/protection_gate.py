"""Document protection is honoured by every write.

A document carrying an enforced w:documentProtection in word/settings.xml
restricts what may change. Before, every write op edited such a document with
no check and no warning (a trackedChanges-protected document took an untracked
search_and_replace; a readOnly one took insert_paragraphs).

ONE preflight, in the dispatcher, before the op runs (`preflight`):

    readOnly        every write that changes the document refuses PROTECTED
    comments        only manage_comment
    forms           only set_form_fields and set_content_control
    trackedChanges  ops that take `track` run with track=true (forced);
                    every other write refuses PROTECTED (apply_edits
                    included: it cannot record tracked changes)

set_document_protection and manage_backups stay callable on any document (the
user lifts protection, or restores from a backup, explicitly). Ops that never
change their source document (exports, copies to a new path, Word's own com_
and live_ ops, where Word enforces protection itself) are not gated.

A BACKSTOP in the shared write path: during a dispatched call, DocxPackage.save
refuses an in-place save of a document whose ORIGINAL bytes carried enforced
protection unless the preflight cleared that path (`check_save`). A write route
the preflight does not know about therefore cannot change a protected document
silently either. Outside a dispatched call (in-process engine use, scripts) the
backstop is inert: the engine functions keep their raw behaviour.

A document whose own settings switch
Track Changes on (w:trackRevisions) gets track=true on ops that take it, unless
the caller passed track explicitly.
"""

from __future__ import annotations

import contextlib
import contextvars
import os
import re
import zipfile
from pathlib import Path
from typing import Any, Iterator

from lxml import etree

from . import xmlsafe
from .errors import SurfaceRefusal

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

#: Ops that are always callable on a protected document.
ALWAYS_ALLOWED = frozenset({"set_document_protection", "manage_backups"})

#: Write ops that never change the document they read (they write a new
#: file, or the work happens in Word, which enforces protection itself).
NOT_A_SOURCE_CHANGE = frozenset({
    "create_document", "copy_document", "export_table", "export_images",
    "split_document", "mail_merge", "search_zotero_library",
    "com_export_pdf", "com_import_pdf", "com_multi_document", "com_save_document",
    "com_proofing_errors", "com_readability_statistics", "com_validate_opens_clean",
    "live_insert_at_cursor", "live_scroll_to", "live_set_track_changes", "live_repair",
})

#: Ops whose in-place target is not file_path.
TARGET_ARG = {"insert_document": "target_path", "copy_table": "target_path"}

PERMITTED = {
    "comments": frozenset({"manage_comment"}),
    "forms": frozenset({"set_form_fields", "set_content_control"}),
    "readOnly": frozenset(),
}

#: Plain names for the modes, used in the refusal.
_MODE_WORDS = {
    "readOnly": "read-only",
    "comments": "comments only",
    "trackedChanges": "tracked changes only",
    "forms": "form filling only",
}


def protection_of_settings(xml: bytes | None, *, doc: str = "the document") -> tuple[str | None, bool]:
    """(enforced protection mode or None, w:trackRevisions on) from the bytes
    of word/settings.xml, in any encoding (the hardened parser reads UTF-16
    too). A settings part that declares a DTD is refused (DocumentCorrupt),
    never read as unprotected."""
    if not xml:
        return None, False
    try:
        root = xmlsafe.fromstring(xml, doc=doc, part="word/settings.xml")
    except etree.XMLSyntaxError:
        return _protection_in_text(xmlsafe.text_of(xml))
    mode = None
    dp = root.find(f"{{{_W}}}documentProtection")
    if dp is not None:
        enforced = dp.get(f"{{{_W}}}enforcement")
        if enforced is None or enforced.strip().lower() in ("1", "true", "on"):
            edit = dp.get(f"{{{_W}}}edit")
            if edit and edit != "none":
                mode = edit
    tr = root.find(f"{{{_W}}}trackRevisions")
    track = tr is not None and (tr.get(f"{{{_W}}}val") or "true").lower() not in (
        "0", "false", "off")
    return mode, track


_DP = re.compile(r"<(?:[\w.-]+:)?documentProtection\b([^>]*)>")
_TR = re.compile(r"<(?:[\w.-]+:)?trackRevisions\b([^>]*)>")


def _attr(attrs: str, name: str) -> str | None:
    m = re.search(r"(?:[\w.-]+:)?" + name + r"\s*=\s*([\"'])(.*?)\1", attrs)
    return m.group(2) if m else None


def _protection_in_text(text: str) -> tuple[str | None, bool]:
    """protection_of_settings for a settings part that does not parse (Word
    offers to repair such a file): the two elements are looked for in the
    decoded text, so a protected document is never read as unprotected."""
    mode = None
    m = _DP.search(text)
    if m is not None:
        enforced = _attr(m.group(1), "enforcement")
        if enforced is None or enforced.strip().lower() in ("1", "true", "on"):
            edit = _attr(m.group(1), "edit")
            if edit and edit != "none":
                mode = edit
    t = _TR.search(text)
    track = t is not None and (_attr(t.group(1), "val") or "true").lower() not in (
        "0", "false", "off")
    return mode, track


def read_file_state(path: str | os.PathLike) -> tuple[str | None, bool]:
    """The protection mode and tracking setting of a .docx on disk; (None,
    False) for anything that cannot be read as one (the op reports that)."""
    from .package import _zip_reader, related_bytes

    try:
        with zipfile.ZipFile(path) as zf:
            # the settings part the main document relates, wherever it sits
            xml = related_bytes(_zip_reader(zf), "settings", "word/settings.xml")
    except (OSError, zipfile.BadZipFile, ValueError):
        return None, False
    if xml is None:
        return None, False
    return protection_of_settings(xml, doc=Path(path).name)


def refusal(path: str, mode: str, op: str) -> SurfaceRefusal:
    name = Path(path).name
    words = _MODE_WORDS.get(mode, mode)
    allowed = sorted(PERMITTED.get(mode, ()))
    also = (f" On this document only {', '.join(allowed)} may change it." if allowed else "")
    return SurfaceRefusal(
        "PROTECTED",
        f"{name} is protected for {words} editing, so {op} cannot change it.{also} "
        "Nothing was changed.",
        details={"op": op, "protection": mode, "file": str(path)},
    )


# --------------------------------------------------------------- the gate

class _Gate:
    def __init__(self) -> None:
        self.cleared: set[str] = set()


_GATE: contextvars.ContextVar[_Gate | None] = contextvars.ContextVar(
    "ks4w_protection_gate", default=None)


def _key(path: str | os.PathLike) -> str:
    try:
        return os.path.normcase(str(Path(path).resolve()))
    except OSError:
        return os.path.normcase(os.path.abspath(str(path)))


@contextlib.contextmanager
def dispatched_call() -> Iterator[_Gate]:
    """Mark the current context as a dispatched call: the save backstop is
    armed for its duration."""
    gate = _Gate()
    token = _GATE.set(gate)
    try:
        yield gate
    finally:
        _GATE.reset(token)


def preflight(op: str, writes: bool, kwargs: dict[str, Any], takes_track: bool) -> dict[str, Any]:
    """Apply the protection rules to one dispatched call. Returns the
    (possibly adjusted) kwargs plus result notes under the key
    "_protection_notes" (popped by the dispatcher); raises PROTECTED."""
    gate = _GATE.get()
    notes: dict[str, Any] = {}
    if not writes or op in NOT_A_SOURCE_CHANGE:
        return kwargs
    arg = TARGET_ARG.get(op, "file_path")
    path = kwargs.get(arg)
    if not isinstance(path, str) or not path:
        return kwargs
    mode, doc_tracks = read_file_state(path)
    out = dict(kwargs)
    if mode is None:
        if doc_tracks and takes_track and "track" not in kwargs:
            out["track"] = True
            notes["track_from_document_setting"] = True
    elif op in ALWAYS_ALLOWED or op in PERMITTED.get(mode, frozenset()):
        pass
    elif mode == "trackedChanges" and takes_track:
        out["track"] = True
        notes["track_forced_by_protection"] = True
    else:
        raise refusal(path, mode, op)
    if gate is not None and mode is not None:
        gate.cleared.add(_key(path))
    if notes:
        out["_protection_notes"] = notes
    return out


def check_save(path: str | os.PathLike, original_settings: bytes | None) -> None:
    """The backstop, called by DocxPackage.save for an in-place save."""
    gate = _GATE.get()
    if gate is None:
        return
    mode, _ = protection_of_settings(original_settings)
    if mode is None or _key(path) in gate.cleared:
        return
    raise refusal(str(path), mode, "this call")
