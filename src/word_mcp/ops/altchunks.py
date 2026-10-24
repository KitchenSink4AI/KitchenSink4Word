"""altChunk: content Word imports when it opens the file.

A w:altChunk element (in the body, a table cell, a header or footer, a note
or a comment) points by relationship at a part in another format: HTML,
MHT, RTF, plain text, or a whole Word document. Server-side generators use
it to insert HTML, and Word shows the imported content as ordinary
paragraphs. This server does not read inside those parts, so its text
reads, counts and outlines leave the content out; they say where each chunk
is instead. Redaction and anonymization refuse such a document rather than
report it clean while the imported text remains.
"""

from __future__ import annotations

import posixpath

from lxml import etree

from ..core import xmlsafe
from ..core.package import DocxPackage, qn

_TAG = qn("w:altChunk")
_RID = qn("r:id")
_CT_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"

NOTE = ("Word imports this content when it opens the file. This server does not read "
        "inside it, so the text, counts and outline here leave it out.")

#: content type -> the format's plain name
_FORMATS = {
    "text/html": "HTML",
    "application/xhtml+xml": "HTML",
    "message/rfc822": "MHT",
    "multipart/related": "MHT",
    "application/rtf": "RTF",
    "text/rtf": "RTF",
    "text/plain": "plain text",
    "application/xml": "XML",
    "text/xml": "XML",
}
_WORD_TYPES = ("wordprocessingml.document", "macroEnabled", "wordprocessingml.template")


def _format(ctype: str | None, part: str) -> str:
    if ctype in _FORMATS:
        return _FORMATS[ctype]
    if ctype and any(k in ctype for k in _WORD_TYPES):
        return "Word document"
    ext = posixpath.splitext(part)[1].lower()
    return {".htm": "HTML", ".html": "HTML", ".mht": "MHT", ".mhtml": "MHT",
            ".rtf": "RTF", ".txt": "plain text", ".docx": "Word document",
            ".xml": "XML"}.get(ext, "unknown")


def _story_parts(pkg: DocxPackage) -> list[str]:
    from .stories import story_parts

    parts = ["word/document.xml", *story_parts(pkg)]
    if pkg.has_part("word/comments.xml"):
        parts.append("word/comments.xml")
    return parts


def _may_hold(data: bytes) -> bool:
    """A cheap look before parsing: the element's name in the part's own
    encoding (a UTF-16 part is decoded; a byte search would miss it)."""
    if xmlsafe.byte_encoding(data) == "utf-8":
        return b"altChunk" in data
    return "altChunk" in xmlsafe.text_of(data)


def _rels(pkg: DocxPackage, part: str) -> dict[str, str]:
    """r:id -> package part name for the part's internal relationships."""
    folder, leaf = posixpath.split(part)
    rels_part = posixpath.join(folder, "_rels", leaf + ".rels")
    if not pkg.has_part(rels_part):
        return {}
    out = {}
    for rel in pkg.root(rels_part):
        if not isinstance(rel.tag, str) or (rel.get("TargetMode") or "").lower() == "external":
            continue
        target = (rel.get("Target") or "").replace("\\", "/")
        if not target:
            continue
        name = (posixpath.normpath(target.lstrip("/")) if target.startswith("/")
                else posixpath.normpath(posixpath.join(folder, target)))
        out[rel.get("Id")] = name
    return out


def _content_types(pkg: DocxPackage) -> tuple[dict[str, str], dict[str, str]]:
    overrides: dict[str, str] = {}
    defaults: dict[str, str] = {}
    if pkg.has_part("[Content_Types].xml"):
        for el in pkg.root("[Content_Types].xml"):
            if not isinstance(el.tag, str):
                continue
            if el.tag == _CT_NS + "Override" and el.get("PartName"):
                overrides[el.get("PartName").lstrip("/").lower()] = el.get("ContentType") or ""
            elif el.tag == _CT_NS + "Default" and el.get("Extension"):
                defaults[el.get("Extension").lower()] = el.get("ContentType") or ""
    return overrides, defaults


def _where(pkg: DocxPackage, part: str, el: etree._Element, body_pos: dict) -> dict:
    if part != "word/document.xml":
        kind = posixpath.basename(part).split(".")[0].rstrip("0123456789")
        return {"where": {"hdr": "header", "ftr": "footer"}.get(kind, kind)}
    body = pkg.body()
    child = el
    while child.getparent() is not None and child.getparent() is not body:
        child = child.getparent()
    if child.getparent() is not body:
        return {"where": "nested"}
    if child is not el:
        if child.tag == qn("w:tbl"):
            return {"where": "table", "table": body_pos[id(child)][1]}
        return {"where": "content control" if child.tag == qn("w:sdt") else "nested"}
    after = before = None
    for sib in el.itersiblings(preceding=True):
        if id(sib) in body_pos and body_pos[id(sib)][0] == "paragraph":
            after = body_pos[id(sib)][1]
            break
    for sib in el.itersiblings():
        if id(sib) in body_pos and body_pos[id(sib)][0] == "paragraph":
            before = body_pos[id(sib)][1]
            break
    return {"where": "body", "after_paragraph": after, "before_paragraph": before}


def find_alt_chunks(pkg: DocxPackage) -> list[dict]:
    """Every altChunk, in story order (body, headers and footers, notes,
    comments): {part, where, after_paragraph/before_paragraph (body) or
    table (inside a body table), chunk_part, content_type, format}."""
    out: list[dict] = []
    overrides = defaults = None
    body_pos = None
    keepalive = None  # lxml proxies must stay alive while keyed by id()
    for part in _story_parts(pkg):
        if not pkg.has_part(part) or not _may_hold(pkg.raw_part(part)):
            continue
        found = list(pkg.root(part).iter(_TAG))
        if not found:
            continue
        if overrides is None:
            overrides, defaults = _content_types(pkg)
        if body_pos is None and part == "word/document.xml":
            from .read import body_items

            keepalive = body_items(pkg)
            body_pos = {id(e): (k, i) for k, i, e in keepalive}
        rels = _rels(pkg, part)
        for el in found:
            target = rels.get(el.get(_RID))
            ctype = None
            if target:
                ext = posixpath.splitext(target)[1].lstrip(".").lower()
                ctype = overrides.get(target.lower()) or defaults.get(ext)
            entry = {"part": part, **_where(pkg, part, el, body_pos or {}),
                     "chunk_part": target, "content_type": ctype,
                     "format": _format(ctype, target or "")}
            if target and not pkg.has_part(target):
                entry["missing"] = True
            out.append(entry)
    return out


def _place(c: dict) -> str:
    if c["where"] == "body":
        if c.get("after_paragraph") is None:
            return "at the start of the body"
        return f"in the body after paragraph {c['after_paragraph']}"
    if c["where"] == "table":
        return f"in body table {c['table']}"
    return f"in {c['part']}"


def refuse_if_present(pkg: DocxPackage, op: str) -> None:
    """The refusal for an op that would otherwise report a document clean
    (or anonymized) while imported text it cannot see remains."""
    chunks = find_alt_chunks(pkg)
    if not chunks:
        return
    from ..core.errors import UnsupportedStructure

    first = chunks[0]
    more = f" and {len(chunks) - 1} more" if len(chunks) > 1 else ""
    raise UnsupportedStructure(
        f"{pkg.path.name} holds content Word imports when it opens the file (an altChunk: "
        f"{first['format']} in {first['chunk_part']}, {_place(first)}{more}). {op} cannot "
        "see or change the text inside it, so it would report the document done while that "
        "text remained. Nothing was changed. Open the document in Word and save it, so the "
        f"imported content is stored as ordinary text, then run {op} again.")
