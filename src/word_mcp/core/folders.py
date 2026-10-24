"""What a folder holds, for the refusals that meet one where a file belongs.

A model that is given a folder, or that adds ".docx" to a folder's name, has
no tool to list it, and may reach for a shell it does not have. The refusal
says which Word files the folder holds. Names only, never contents, at
most five of them, and only for a folder inside the allowed roots
(KS4W_ALLOWED_ROOTS): the sandbox check runs before the folder is read.
"""

from __future__ import annotations

import os

from .doctype import WORD_EXTENSIONS
from .sandbox import SandboxViolation, check_path

#: How many names a refusal lists.
LIST_LIMIT = 5

#: Entries looked at in one folder, so a huge folder cannot hold a refusal up.
_SCAN_LIMIT = 5000


def word_files_in(folder: str) -> tuple[list[str], int]:
    """(up to LIST_LIMIT Word file names, in sorted order; how many Word
    files the folder holds). Word's own "~$" owner files are not listed. An
    unreadable folder, or one outside the allowed roots, holds nothing here."""
    try:
        check_path(folder, "list folder")
        found: list[str] = []
        with os.scandir(folder) as it:
            for n, entry in enumerate(it):
                if n >= _SCAN_LIMIT:
                    break
                name = entry.name
                if name.startswith("~$") or not name.lower().endswith(WORD_EXTENSIONS):
                    continue
                try:
                    if entry.is_file():
                        found.append(name)
                except OSError:
                    continue  # one unreadable entry does not hide the others
    except (SandboxViolation, OSError, ValueError):
        return [], 0
    found.sort(key=str.lower)
    return found[:LIST_LIMIT], len(found)


def describe(names: list[str], total: int) -> str:
    """'a.docx, b.docx' or 'a.docx, b.docx and 3 more'."""
    text = ", ".join(names)
    if total > len(names):
        text += f" and {total - len(names)} more"
    return text


def folder_hint(folder: str) -> str:
    """The hint for a folder given where a file belongs."""
    from ..surface import copy

    names, total = word_files_in(folder)
    if names:
        return copy.FOLDER_HOLDS_HINT.format(files=describe(names, total))
    if total == 0 and _is_readable_folder(folder):
        return copy.FOLDER_EMPTY_HINT
    return copy.FOLDER_GIVEN_HINT


def _is_readable_folder(folder: str) -> bool:
    try:
        check_path(folder, "list folder")
        return os.path.isdir(folder)
    except (SandboxViolation, OSError, ValueError):
        return False


def folder_beside_missing(path: str) -> tuple[str, str] | None:
    """(message sentence, hint) when `path` names a file that does not exist
    but a folder with its name minus the extension does (q3_reports.docx
    when there is a folder q3_reports); None otherwise. A model that adds
    ".docx" to a folder's name gets NOT_FOUND for a file that was never
    there."""
    if not isinstance(path, str) or not path.strip():
        return None
    try:
        check_path(path, "look for folder")
        if os.path.lexists(path):
            return None
        stem, ext = os.path.splitext(path)
        if not ext or not os.path.isdir(stem):
            return None
    except (SandboxViolation, OSError, ValueError):
        return None
    from ..surface import copy

    name = os.path.basename(stem.rstrip("\\/"))
    names, total = word_files_in(stem)
    if names:
        sentence = copy.FOLDER_BESIDE_MISSING.format(
            path=path, name=name, files=describe(names, total))
        return sentence, copy.FOLDER_CHOOSE_HINT
    return (copy.FOLDER_BESIDE_MISSING_EMPTY.format(path=path, name=name),
            copy.FOLDER_GIVEN_HINT)
