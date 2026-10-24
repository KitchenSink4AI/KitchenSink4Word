"""Relative links in a copy that will live in another folder.

A document's links to other files (hyperlinks, linked pictures, linked
objects) are stored as relationship targets, and a relative target such as
"Source.docx" or "../Up.docx" is read from the folder the document is in.
When a route writes its output into a different folder than its input (an
encrypted copy, a merge), the same text would name a different file. Word's
Save As avoids that by writing every link as an absolute path, which then
breaks once the folder is moved or shared. Instead, the copy Word works on
gets each relative target rewritten to name the same file from the output's
folder, and Word saves it in place, which keeps targets as stored.

Field codes that name a file (INCLUDETEXT "Source.docx") are text, not
relationships, and are left as they are.
"""

from __future__ import annotations

import io
import os
import re
import zipfile
from urllib.parse import quote, unquote
from xml.sax.saxutils import escape, unescape

_REL = re.compile(r"<Relationship\b[^>]*>")
_TARGET = re.compile(r'(\bTarget=")([^"]*)(")')
_ATTR_ENTITIES = {'"': "&quot;"}


def _is_relative(target: str) -> bool:
    if not target or target.startswith(("/", "\\", "#")):
        return False
    head = re.split(r"[/\\]", target, maxsplit=1)[0]
    return ":" not in head  # a scheme (http:, file:, mailto:) or a drive (C:)


def _rebased(target: str, from_dir: str, to_dir: str) -> str:
    path, hash_, fragment = target.partition("#")
    full = os.path.normpath(os.path.join(from_dir, unquote(path).replace("/", os.sep)))
    try:
        new = os.path.relpath(full, to_dir).replace(os.sep, "/")
    except ValueError:  # another drive: no relative path names it
        return "file:///" + quote(full.replace(os.sep, "/"), safe="/:") + hash_ + fragment
    return quote(new, safe="/") + hash_ + fragment


def rebase(payload: bytes, from_dir: str | os.PathLike, to_dir: str | os.PathLike) -> tuple[bytes, int]:
    """The package `payload` with each relative external relationship target
    rewritten so that, read from `to_dir`, it names the file it named from
    `from_dir`; and how many targets changed. Nothing changes when the two
    folders are the same."""
    from_dir, to_dir = os.path.abspath(from_dir), os.path.abspath(to_dir)
    if os.path.normcase(from_dir) == os.path.normcase(to_dir):
        return payload, 0
    try:
        with zipfile.ZipFile(io.BytesIO(payload)) as z:
            infos = z.infolist()
            data = {i.filename: z.read(i.filename) for i in infos}
    except zipfile.BadZipFile:  # not a zip package (a binary .doc): nothing to rewrite
        return payload, 0
    changed = 0
    for name in [n for n in data if n.endswith(".rels")]:
        try:
            text = data[name].decode("utf-8")
        except UnicodeDecodeError:  # not the UTF-8 Word writes: left as it is
            continue

        def fix(m: re.Match) -> str:
            nonlocal changed
            rel = m.group(0)
            if 'TargetMode="External"' not in rel:
                return rel
            t = _TARGET.search(rel)
            if t is None:
                return rel
            target = unescape(t.group(2), {"&quot;": '"', "&apos;": "'"})
            if not _is_relative(target):
                return rel
            new = _rebased(target, from_dir, to_dir)
            if new == target:
                return rel
            changed += 1
            return rel[:t.start(2)] + escape(new, _ATTR_ENTITIES) + rel[t.end(2):]

        new_text = _REL.sub(fix, text)
        if new_text != text:
            data[name] = new_text.encode("utf-8")
    if not changed:
        return payload, 0
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        for info in infos:
            z.writestr(info, data[info.filename], compress_type=info.compress_type)
    return out.getvalue(), changed
