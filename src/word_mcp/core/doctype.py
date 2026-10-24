"""The four Word package kinds and the extension that names each.

Word decides how to open a file by its extension and refuses a package
whose main part content type disagrees ("Word was unable to read this
document. It may be corrupt."): a .dotx must carry the template content
type, a .docm the macro-enabled one, and so on. Every package this server
writes therefore gets the content type its file name says, wherever the
bytes came from (python-docx's blank document, a byte copy, a template being
filled into documents, a split, Word's own SaveAs2).

A kind that cannot hold macros (.docx, .dotx) never carries a VBA project:
when such a file is written from a macro-enabled source, the VBA parts are
removed and the result says so, which is what Word itself does when a
macro-enabled file is saved as a macro-free one.

Unknown extensions are left alone here; ops that create a Word document
from nothing (create_document) refuse them up front.
"""

from __future__ import annotations

import io
import os
import posixpath
import zipfile
from pathlib import Path

from lxml import etree

from . import xmlsafe
from .package import part_key, rels_source, resolve_target

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_OFFICE_DOC_REL = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
)
_VBA_REL = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
_VBA_TYPES = {
    "application/vnd.ms-office.vbaProject",
    "application/vnd.ms-word.vbaData+xml",
}

#: extension -> (file_type value, main part content type, Word's SaveAs2 format)
KINDS: dict[str, tuple[str, str, int]] = {
    ".docx": (
        "document",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        12,  # wdFormatXMLDocument
    ),
    ".dotx": (
        "template",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
        14,  # wdFormatXMLTemplate
    ),
    ".docm": (
        "macro_enabled_document",
        "application/vnd.ms-word.document.macroEnabled.main+xml",
        13,  # wdFormatXMLDocumentMacroEnabled
    ),
    ".dotm": (
        "macro_enabled_template",
        "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
        15,  # wdFormatXMLTemplateMacroEnabled
    ),
}
_KIND_OF_TYPE = {ctype: kind for kind, ctype, _fmt in KINDS.values()}
WORD_EXTENSIONS = tuple(KINDS)


def kind_of_path(path: str | os.PathLike) -> str | None:
    """The file_type a path's extension names, or None for any other."""
    entry = KINDS.get(Path(os.fspath(path)).suffix.lower())
    return entry[0] if entry else None


def kind_of_content_type(ctype: str | None) -> str | None:
    return _KIND_OF_TYPE.get(ctype or "")


def holds_macros(kind: str | None) -> bool:
    return bool(kind) and kind.startswith("macro_enabled")


def save_format(path: str | os.PathLike, default: int | None = None) -> int | None:
    """The WdSaveFormat for Word's SaveAs2 that matches the output's
    extension; `default` for any other extension."""
    entry = KINDS.get(Path(os.fspath(path)).suffix.lower())
    return entry[2] if entry else default


def require_word_extension(path: str | os.PathLike, *, op: str) -> None:
    """Refuse a path whose extension is not one of the four Word kinds."""
    from .errors import WordMcpError

    suffix = Path(os.fspath(path)).suffix
    if suffix.lower() in KINDS:
        return
    got = f"'{suffix}'" if suffix else "no extension"
    raise WordMcpError(
        f"{op} writes Word files ending in .docx (document), .dotx (template), "
        f".docm (macro-enabled document) or .dotm (macro-enabled template); "
        f"got {got}. Give the file one of those extensions."
    )


# --------------------------------------------------------------- the package


def _actual(parts: dict[str, bytes], name: str) -> str | None:
    """The package's own name for part `name` (names compare ignoring case
    and percent-escapes), or None."""
    if name in parts:
        return name
    key = part_key(name)
    return next((n for n in parts if part_key(n) == key), None)


def _main_part(parts: dict[str, bytes]) -> str:
    """The main part's own name: the one the officeDocument relationship
    (transitional or Strict) names, else word/document.xml."""
    rels = parts.get(_actual(parts, "_rels/.rels") or "_rels/.rels")
    if rels:
        try:
            root = xmlsafe.fromstring(rels, part="_rels/.rels")
        except etree.XMLSyntaxError:
            root = None
        if root is not None:
            for rel in root:
                if ((rel.get("Type") or "").endswith("/officeDocument") and rel.get("Target")
                        and (rel.get("TargetMode") or "").lower() != "external"):
                    named = resolve_target("", rel.get("Target"))
                    return _actual(parts, named) or named
    return _actual(parts, "word/document.xml") or "word/document.xml"


def _rels_name(part: str) -> str:
    folder, leaf = posixpath.split(part)
    return posixpath.join(folder, "_rels", leaf + ".rels")


def _resolve(rels_part: str, target: str) -> str:
    return resolve_target(rels_source(rels_part) or "", target)


def _main_type(ct: etree._Element, main: str) -> tuple[etree._Element | None, str | None]:
    """(the main part's Override or None, its content type: the Override's,
    else the Default for its extension)."""
    key = part_key(main)
    for el in ct:
        if (isinstance(el.tag, str) and etree.QName(el).localname == "Override"
                and part_key(el.get("PartName") or "") == key):
            return el, el.get("ContentType")
    ext = main.rpartition(".")[2].lower()
    for el in ct:
        if (isinstance(el.tag, str) and etree.QName(el).localname == "Default"
                and (el.get("Extension") or "").lower() == ext):
            return None, el.get("ContentType")
    return None, None


def main_content_type(parts: dict[str, bytes]) -> str | None:
    ct = parts.get(_actual(parts, "[Content_Types].xml") or "[Content_Types].xml")
    if not ct:
        return None
    return _main_type(xmlsafe.fromstring(ct, part="[Content_Types].xml"), _main_part(parts))[1]


def file_type_report(parts: dict[str, bytes], path: str | os.PathLike) -> dict:
    """{file_type} from the package, plus file_type_mismatch when the name
    says otherwise (a file Word refuses to open as named)."""
    actual = kind_of_content_type(main_content_type(parts))
    out: dict = {"file_type": actual or "unknown"}
    named = kind_of_path(path)
    if named and actual != named:
        out["file_type_mismatch"] = {
            "extension": Path(os.fspath(path)).suffix.lower(),
            "extension_means": named,
            "package_is": actual or "unknown",
        }
    return out


def conform(parts: dict[str, bytes], dest: str | os.PathLike) -> tuple[dict[str, bytes], dict | None]:
    """The package as the kind dest's extension names. Returns (parts,
    report); report is None when nothing changed, else {file_type,
    converted_from, macros_removed?}. Parts are bytes in package order; the
    dict returned keeps that order."""
    want = KINDS.get(Path(os.fspath(dest)).suffix.lower())
    if want is None or "[Content_Types].xml" not in parts:
        return parts, None
    want_kind, want_type, _fmt = want
    main = _main_part(parts)
    ct = xmlsafe.fromstring(parts["[Content_Types].xml"], doc=Path(os.fspath(dest)).name,
                            part="[Content_Types].xml")
    main_el, have_type = _main_type(ct, main)
    have_kind = kind_of_content_type(have_type)
    vba = _vba_parts(parts, main) if not holds_macros(want_kind) else set()
    if have_type == want_type and not vba:
        return parts, None
    if have_type != want_type and have_kind is None and main_el is not None:
        # Some other kind of main part (a glossary, a foreign package): not
        # ours to relabel.
        return parts, None
    if main_el is None:
        main_el = etree.SubElement(ct, f"{{{CT_NS}}}Override")
        main_el.set("PartName", "/" + main)
    main_el.set("ContentType", want_type)
    out = dict(parts)
    report: dict = {"file_type": want_kind}
    if have_type != want_type:
        report["converted_from"] = have_kind or "unknown"
    if vba:
        for name in vba:
            out.pop(name, None)
        vba_keys = {part_key(name) for name in vba}
        for el in list(ct):
            if el.get("PartName") and part_key(el.get("PartName")) in vba_keys:
                ct.remove(el)
        remaining_bins = [n for n in out if n.lower().endswith(".bin")]
        for el in list(ct):
            if (el.tag == f"{{{CT_NS}}}Default" and el.get("ContentType") in _VBA_TYPES
                    and not remaining_bins):
                ct.remove(el)
        main_rels = _actual(out, _rels_name(main))
        if main_rels is not None:
            rels = xmlsafe.fromstring(out[main_rels], part=main_rels)
            for rel in list(rels):
                if rel.get("Type") == _VBA_REL:
                    rels.remove(rel)
            out[main_rels] = etree.tostring(rels, xml_declaration=True,
                                            encoding="UTF-8", standalone=True)
        report["macros_removed"] = True
    out["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True,
                                                encoding="UTF-8", standalone=True)
    return out, report


def _vba_parts(parts: dict[str, bytes], main: str) -> set[str]:
    """The VBA project the main part relates to, its own relationship part
    and what that relates to (vbaData.xml)."""
    found: set[str] = set()
    main_rels = _actual(parts, _rels_name(main))
    if main_rels is not None:
        try:
            rels = xmlsafe.fromstring(parts[main_rels], part=main_rels)
        except etree.XMLSyntaxError:
            return found
        for rel in rels:
            if rel.get("Type") == _VBA_REL and rel.get("TargetMode") != "External":
                target = _actual(parts, _resolve(main_rels, rel.get("Target", "")))
                if target is not None:
                    found.add(target)
    for part in list(found):
        prels = _actual(parts, _rels_name(part))
        if prels is not None:
            found.add(prels)
            try:
                for rel in xmlsafe.fromstring(parts[prels], part=prels):
                    if rel.get("TargetMode") != "External":
                        target = _actual(parts, _resolve(prels, rel.get("Target", "")))
                        if target is not None:
                            found.add(target)
            except etree.XMLSyntaxError:
                pass
    return {p for p in found if p in parts}


def conform_bytes(data: bytes, dest: str | os.PathLike) -> tuple[bytes, dict | None]:
    """conform() for a whole package held as bytes (a byte copy)."""
    with zipfile.ZipFile(io.BytesIO(data)) as src:
        infos = src.infolist()
        parts = {i.filename: src.read(i.filename) for i in infos}
    new, report = conform(parts, dest)
    if report is None:
        return data, None
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as out:
        for name, body in new.items():
            out.writestr(name, body)
    return buf.getvalue(), report

