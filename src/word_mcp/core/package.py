"""DocxPackage: safe load/save layer for .docx files.

Design guarantees:
- Parts that were never touched are written back byte-for-byte identical.
- Saves are atomic: temp file -> validation -> os.replace. The original is never
  left half-written, and validation failure leaves it untouched.
- Auto-backup on by default: before each in-place save the current content is
  rotated into stable slots (prev.docx / anchor.docx) inside a hidden
  .ks4w-backups/ folder next to the document (see core.safesave).
- Files locked by Word are detected before any work happens.
"""

from __future__ import annotations

import io
import os
import re
import zipfile
import zlib
from pathlib import Path

from lxml import etree

from . import xmlsafe
from .errors import (
    DocumentCorrupt,
    DocumentLocked,
    DocumentNotFound,
    DocumentProtected,
    MissingPart,
    UnsupportedStructure,
    WordMcpError,
)
from .sandbox import check_path

NSMAP = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
}


def qn(tag: str) -> str:
    """'w:tbl' -> '{http://...}tbl' (Clark notation)."""
    prefix, local = tag.split(":")
    return f"{{{NSMAP[prefix]}}}{local}"


#: A literal line break, carriage return or tab inside w:t: Word shows each
#: as a space. Word stores them as w:br and w:tab.
_CTRL_IN_T = re.compile(rb"<w:t(?:\s[^>]*)?>[^<]*[\r\n\t][^<]*</w:t>")
_TEXT_PARTS = re.compile(r"word/(document|header\d+|footer\d+|footnotes|endnotes|comments)\.xml")
_CTRL_SPLIT = re.compile(r"(\r\n|\r|\n|\t)")


#: a control character written as a character reference (&#9; &#10; &#13;)
_CTRL_REF = re.compile(rb"&#(?:0*(?:9|10|13)|[xX]0*(?:9|[aA]|[dD]));")
#: the longest paragraph pair compared character by character when working out
#: which control characters a document already held
_DIFF_LIMIT = 20000


def _has_controls(raw: bytes) -> bool:
    """Whether a text part, as it is stored, may hold a tab, line feed or
    carriage return inside w:t (written literally or as a character
    reference)."""
    return bool(_CTRL_IN_T.search(raw) or _CTRL_REF.search(raw) or b"<![CDATA[" in raw)


def _paragraph_streams(root: etree._Element):
    """([paragraph text], [[(w:t, offset in its paragraph's text)]]): each
    paragraph's w:t text joined in order, and where each w:t sits in it."""
    t_tag, p_tag = qn("w:t"), qn("w:p")
    index: dict = {}
    texts: list[list[str]] = []
    members: list[list] = []
    lengths: list[int] = []
    for t in root.iter(t_tag):
        para = next(t.iterancestors(p_tag), None)
        # keyed on the paragraph element itself, which `index` keeps alive
        slot = index.get(para)
        if slot is None:
            slot = index[para] = len(texts)
            texts.append([])
            members.append([])
            lengths.append(0)
        piece = t.text or ""
        texts[slot].append(piece)
        members[slot].append((t, lengths[slot]))
        lengths[slot] += len(piece)
    return ["".join(x) for x in texts], members, list(index)


def _kept_positions(original: str, current: str) -> set[int]:
    """Positions of `current` that hold characters the original paragraph
    already had (equal blocks of a diff). Text past the size limit counts as
    supplied."""
    if original == current:
        return set(range(len(current)))
    lo = 0
    top = min(len(original), len(current))
    while lo < top and original[lo] == current[lo]:
        lo += 1
    hi = 0
    while hi < top - lo and original[len(original) - 1 - hi] == current[len(current) - 1 - hi]:
        hi += 1
    kept = set(range(lo)) | set(range(len(current) - hi, len(current)))
    mid_o, mid_c = original[lo:len(original) - hi], current[lo:len(current) - hi]
    if mid_o and mid_c and len(mid_o) <= _DIFF_LIMIT and len(mid_c) <= _DIFF_LIMIT:
        import difflib

        for blk in difflib.SequenceMatcher(None, mid_o, mid_c, autojunk=False).get_matching_blocks():
            kept.update(range(lo + blk.b, lo + blk.b + blk.size))
    return kept


def _original_controls(original_root: etree._Element | None, root: etree._Element) -> dict:
    """{paragraph element of `root`: positions of control characters the
    document already held, as written}. Paragraphs are matched between the
    stored text and the current one by a diff of their texts."""
    if original_root is None:
        return {}
    import difflib

    o_texts, _, _ = _paragraph_streams(original_root)
    c_texts, _, c_paras = _paragraph_streams(root)
    out: dict = {}
    if not any(c in x for x in o_texts for c in "\r\n\t"):
        return out
    pairs: list[tuple[str, int]] = []
    sm = difflib.SequenceMatcher(None, o_texts, c_texts, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for k in range(j2 - j1):
                pairs.append((o_texts[i1 + k], j1 + k))
        elif tag == "replace":
            if i2 - i1 == j2 - j1:
                for k in range(j2 - j1):
                    pairs.append((o_texts[i1 + k], j1 + k))
            else:
                # different counts: each current paragraph takes the next
                # stored one it is mostly like
                i = i1
                for j in range(j1, j2):
                    for cand in range(i, i2):
                        m = difflib.SequenceMatcher(None, o_texts[cand], c_texts[j], autojunk=False)
                        if m.real_quick_ratio() >= 0.6 and m.quick_ratio() >= 0.6 and m.ratio() >= 0.6:
                            pairs.append((o_texts[cand], j))
                            i = cand + 1
                            break
    for orig, j in pairs:
        para = c_paras[j]
        if para is not None:
            out[para] = _kept_positions(orig, c_texts[j])
    return out


def explode_text_controls(root: etree._Element, original_root: etree._Element | None = None) -> int:
    """Every w:t whose text holds a line break or tab becomes the
    runs' own elements (w:t, w:br, w:tab), the way Word stores them. One
    rule for every op that writes text: a line feed is a line break, a tab
    character a tab.
    A control character the document already held in w:t (original_root is
    the part as it was opened) is left exactly as it was: Word shows it as a
    space. Returns how many w:t were split."""
    t_tag, br_tag, tab_tag = qn("w:t"), qn("w:br"), qn("w:tab")
    space = "{http://www.w3.org/XML/1998/namespace}space"
    split = 0
    kept_by_para = _original_controls(original_root, root)
    offsets: dict = {}
    if kept_by_para:
        _, members, paras = _paragraph_streams(root)
        for para, mem in zip(paras, members):
            for t, off in mem:
                offsets[t] = (para, off)
    for t in list(root.iter(t_tag)):
        text = t.text or ""
        if not any(c in text for c in "\r\n\t"):
            continue
        kept: set[int] = set()
        if t in offsets:
            para, off = offsets[t]
            keep_para = kept_by_para.get(para, ())
            kept = {i for i in range(len(text)) if (off + i) in keep_para}
        new = []
        buf = []
        pos = 0

        def flush():
            piece = "".join(buf)
            buf.clear()
            if piece:
                el = etree.Element(t_tag)
                el.text = piece
                if piece != piece.strip() or (t.get(space) == "preserve" and any(c in piece for c in "\r\n\t")):
                    el.set(space, "preserve")
                new.append(el)
        for m in _CTRL_SPLIT.finditer(text):
            buf.append(text[pos:m.start()])
            pos = m.end()
            if m.start() in kept:
                buf.append(m.group(0))          # a character the document held: as written
                continue
            flush()
            piece = m.group(0)
            new.append(etree.Element(tab_tag if piece == "\t" else br_tag))
        buf.append(text[pos:])
        flush()
        if len(new) == 1 and new[0].tag == t_tag and new[0].text == text:
            continue                              # nothing to convert: leave the element alone
        for el in reversed(new):
            t.addnext(el)
        t.getparent().remove(t)
        split += 1
    return split


_P_OPEN = re.compile(rb"<w:p[\s>/]")
_P_STAMPED = re.compile(rb"<w:p\s[^>]*?w14:paraId=")


def _fully_stamped(document_xml: bytes) -> bool:
    """Every <w:p> carries a w14:paraId (true of an empty body too)."""
    return len(_P_OPEN.findall(document_xml)) == len(_P_STAMPED.findall(document_xml))


def _is_ole_encrypted(head: bytes) -> bool:
    # OLE compound file magic = password-protected / legacy binary, not a ZIP.
    return head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1")


def _ole_refusal(path: Path) -> DocumentProtected:
    # the old binary container holds both a legacy .doc and an
    # encrypted (password-to-open) .docx; the remedy differs.
    if path.suffix.lower() in (".doc", ".dot"):
        return DocumentProtected(
            f"{path.name} is a legacy Word 97-2003 file, which this "
            "server does not read. Open it in Word and save it as a .docx "
            "(File, Save As, Word Document), then use the .docx."
        )
    from ..surface.copy import NEEDS_THE_PERSON

    return DocumentProtected(
        f"{path.name} is encrypted with a password to open (or is a "
        "legacy binary file with a new name). The user can remove the password "
        "in Word (File, Info, Protect Document, Encrypt with Password, clear it), "
        f"or save it as a .docx there. {NEEDS_THE_PERSON}"
    )


def refuse_if_encrypted(path: str | os.PathLike) -> None:
    """The same refusal file mode gives, for callers that are
    about to hand the file to Word. Word asks for an open password in a
    dialog that DisplayAlerts does not suppress, so an encrypted file must
    never reach Word's Documents.Open."""
    with open(path, "rb") as fh:
        head = fh.read(8)
    if _is_ole_encrypted(head):
        raise _ole_refusal(Path(path))


#: The two WordprocessingML namespaces: transitional (Word's default save)
#: and Strict (ISO/IEC 29500 Strict, Word's "Strict Open XML Document").
_W_NAMESPACES = (NSMAP["w"], "http://purl.oclc.org/ooxml/wordprocessingml/main")
#: The flat XML package ("Word XML Document", one .xml file holding every part).
_FLAT_PACKAGE = "http://schemas.microsoft.com/office/2006/xmlPackage"
#: The parts read as XML (VML drawings included); a DTD in any of them is
#: refused at open. Other parts (pictures, an HTML altChunk, which may carry
#: its own <!DOCTYPE html>) are never parsed as XML.
_XML_PART_SUFFIXES = (".xml", ".rels", ".vml")


# ------------------------------------------------------------- part names
#
# A relationship's Target names a part from the folder of the part whose
# relationships it is ("header1.xml" from word/document.xml is
# word/header1.xml), or from the package root when it starts with "/"
# ("/word/header1.xml"). "./" and "../" segments, upper or lower case (part
# names compare case-insensitively in a package) and percent-escapes
# ("image%202.png") spell the same part. Every place that turns a Target into
# a part name goes through resolve_target and DocxPackage.find_part (or
# target_part, which is both), never through string joins.

#: a URI scheme ("http:", "file:") or a drive ("C:"): a Target naming no part
_SCHEME = re.compile(r"^[A-Za-z][A-Za-z0-9+.\-]*:")


def part_rels_name(part: str) -> str:
    """The relationships part of `part`; "" is the package itself:
    'word/document.xml' -> 'word/_rels/document.xml.rels', '' -> '_rels/.rels'."""
    folder, _, leaf = part.rpartition("/")
    return f"{folder}/_rels/{leaf}.rels" if folder else f"_rels/{leaf}.rels"


def rels_source(rels_name: str) -> str | None:
    """The part a relationships part belongs to ("" for the package's own
    _rels/.rels), or None when the name is not a relationships part."""
    folder, _, leaf = rels_name.rpartition("/")
    head, _, rels_dir = folder.rpartition("/")
    if rels_dir.lower() != "_rels" or not leaf.lower().endswith(".rels"):
        return None
    leaf = leaf[: -len(".rels")]
    return f"{head}/{leaf}" if head and leaf else leaf


def resolve_target(source_part: str, target: str | None) -> str:
    """The part name a relationship Target names, read from the
    relationships of `source_part` ("" for the package's own): an absolute
    target from the package root, a relative one (./ and ../ included) from
    the source part's folder; backslashes read as "/", percent-escapes
    decoded, no leading slash. Its case is the target's own: find_part
    matches it to the package's actual name. "" when the target names no
    part (empty, a fragment, a URI with a scheme)."""
    import posixpath
    from urllib.parse import unquote

    t = (target or "").strip().replace("\\", "/").split("#", 1)[0]
    if not t or _SCHEME.match(t):
        return ""
    t = unquote(t)
    if not t.startswith("/"):
        folder = source_part.rpartition("/")[0]
        t = f"/{folder}/{t}" if folder else "/" + t
    # From "/", excess ".." segments stop at the package root (RFC 3986).
    name = posixpath.normpath(t).lstrip("/")
    return "" if name == "." else name


def _paragraph_deleted(sdt: etree._Element) -> bool:
    """Whether the paragraph holding a content control (or, for a control
    holding paragraphs, each of them) has its mark tracked as deleted: a
    tracked delete of the paragraph, not an edit of the control's text."""
    holder = next(sdt.iterancestors(qn("w:p")), None)
    paras = [holder] if holder is not None else list(sdt.iter(qn("w:p")))
    mark = f"{qn('w:pPr')}/{qn('w:rPr')}/{qn('w:del')}"
    return bool(paras) and all(p.find(mark) is not None for p in paras)


def part_key(name: str) -> str:
    """The form part names compare in: case and percent-escapes ignored."""
    from urllib.parse import unquote

    return unquote(name.lstrip("/")).lower()


def _rel_target(read, rels_name: str, folder: str, kind: str,
                doc: str = "the document") -> str | None:
    """The part a relationship of this kind ("officeDocument", "settings")
    points to, from the relationships part `rels_name`, as a package part
    name; transitional and Strict relationship types alike (both end in
    /<kind>). None when there is none or it cannot be read. A relationships
    part that declares a DTD is refused (xmlsafe), not read as absent."""
    data = read(rels_name)
    if data is None:
        return None
    try:
        root = xmlsafe.fromstring(data, doc=doc, part=rels_name)
    except etree.XMLSyntaxError:
        return None
    for rel in root:
        if not isinstance(rel.tag, str) or etree.QName(rel).localname != "Relationship":
            continue
        if (rel.get("TargetMode") or "").lower() == "external":
            continue
        if not (rel.get("Type") or "").endswith("/" + kind):
            continue
        name = resolve_target(rels_source(rels_name) or "", rel.get("Target"))
        if name:
            return name
    return None


def related_bytes(read, kind: str, fallback: str, doc: str = "the document") -> bytes | None:
    """The bytes of the main document's part of this kind ("settings",
    "styles"), found the way Word finds it: the package's officeDocument
    relationship, then that part's relationship of the kind; `fallback`
    (its usual name) when the relationships do not say. `read` is a part
    reader (_zip_reader, _flat_reader). A relationships part that declares
    a DTD is refused (xmlsafe), never read as absent."""
    main = _rel_target(read, "_rels/.rels", "", "officeDocument", doc) or "word/document.xml"
    named = _rel_target(read, part_rels_name(main), "", kind, doc)
    for name in dict.fromkeys(n for n in (named, fallback) if n):
        data = read(name)
        if data is not None:
            return data
    return None


def _settings_bytes(read, doc: str = "the document") -> bytes | None:
    """The main document's settings part (related_bytes)."""
    return related_bytes(read, "settings", "word/settings.xml", doc)


def _zip_reader(zf: zipfile.ZipFile):
    """Part name -> bytes (None when absent). Part names compare ignoring
    case and percent-escapes in a package, so the lookup does too."""
    names = {part_key(n): n for n in zf.namelist()}

    def read(name: str) -> bytes | None:
        actual = names.get(part_key(name))
        if actual is None:
            return None
        try:
            return zf.read(actual)
        except (KeyError, OSError, zipfile.BadZipFile, RuntimeError):
            return None

    return read


def _flat_reader(path):
    """Part name -> bytes for a flat XML package ("Word XML Document"), or
    None when the file is not one. Only XML parts are kept; binary parts
    (pictures, as base64) are passed over and freed as they are read. A
    file that declares a DTD is refused (xmlsafe) before any part is read."""
    parts: dict[str, bytes] = {}
    part_tag = f"{{{_FLAT_PACKAGE}}}part"
    data_tag = f"{{{_FLAT_PACKAGE}}}xmlData"
    name_attr = f"{{{_FLAT_PACKAGE}}}name"
    seen_package = False
    try:
        for event, el in xmlsafe.iterparse(str(path), events=("start", "end"),
                                           huge_tree=True):
            if event == "start":
                if not seen_package:
                    if xmlsafe.has_doctype(el):
                        raise xmlsafe.dtd_refusal(Path(path).name, "the flat XML package")
                    if el.tag != f"{{{_FLAT_PACKAGE}}}package":
                        return None  # some other XML (Word 2003 XML, or not Word's)
                    seen_package = True
                continue
            if el.tag != part_tag:
                continue
            name = (el.get(name_attr) or "").lstrip("/").lower()
            xml = el.find(data_tag)
            if name and xml is not None and len(xml):
                parts[name] = etree.tostring(xml[0])
            el.clear()
    except etree.XMLSyntaxError as exc:
        if xmlsafe.is_amplification(exc):
            raise xmlsafe.dtd_refusal(Path(path).name, "the flat XML package") from None
        return None
    except (OSError, ValueError):
        return None
    if not seen_package:
        return None
    return lambda name: parts.get(name.lower())


def read_only_refusal(path: Path, *, output: bool = False):
    """The PROTECTED refusal for a file with Windows' Read-only attribute:
    the reason first, then what to do, then the sentence to pass on.
    `output` is a file a call would write over rather than edit."""
    from .errors import ReadOnlyFile

    if output:
        return ReadOnlyFile(
            f"Not saved: {path.name} is read-only in Windows (its Read-only attribute is "
            "set), so it was not replaced and is unchanged. Choose another output_path, or "
            "clear Read-only in the file's Properties.")
    suggested = f"{path.stem} - copy{path.suffix}"
    return ReadOnlyFile(
        f"Not saved: {path.name} is read-only in Windows (its Read-only "
        "attribute is set, as on a saved email attachment), so the file is "
        f"unchanged. Copy it with copy_document to \"{suggested}\" and edit the "
        "copy, or clear Read-only in the file's Properties. If you edit the copy, "
        f"tell the user: \"The change is in {suggested}, because "
        f"{path.name} is read-only.\"")


def write_protection(path: str | os.PathLike) -> dict | None:
    """The document's w:writeProtection (a password to modify, or "read-only
    recommended"), or None when it has none or is not a file this can read.

    Read from a .docx-family package in either conformance class
    (transitional or Strict) and from a flat XML package (
    for Strict and flat XML Word does not take the dummy write password and
    asks for the real one in a dialog DisplayAlerts does not suppress, so
    the pre-check is the only thing between those files and that dialog).
    Measured with Word 16's own saves: opening such a file read-only shows
    nothing but reports WriteReserved False, so Word cannot be asked
    instead; and its Word 2003 XML saves carry no write protection at all."""
    try:
        with open(path, "rb") as fh:
            head = fh.read(4)
    except OSError:
        return None
    doc = Path(path).name
    try:
        if head.startswith(b"PK"):
            with zipfile.ZipFile(path) as zf:
                data = _settings_bytes(_zip_reader(zf), doc)
        else:
            read = _flat_reader(path)
            data = _settings_bytes(read, doc) if read is not None else None
    except (OSError, zipfile.BadZipFile, RuntimeError, ValueError):
        return None
    if not data:
        return None
    # No byte pre-filter: the part may be UTF-16, where the
    # element's name is not the ASCII bytes "writeProtection". The parse
    # reads every encoding; a part that declares a DTD is refused (Word
    # refuses it too), never read as unprotected.
    try:
        root = xmlsafe.fromstring(data, doc=doc, part="the settings part")
    except etree.XMLSyntaxError:
        return _write_protection_in_text(xmlsafe.text_of(data))
    for ns in _W_NAMESPACES:
        el = root.find(f"{{{ns}}}writeProtection")
        if el is None:
            continue
        has_password = any(el.get(f"{{{ns}}}{a}") for a in ("hash", "hashValue"))
        return {"password_to_modify": bool(has_password),
                "read_only_recommended": el.get(f"{{{ns}}}recommended") in ("1", "true", "on")}
    return None


_WP_ELEMENT = re.compile(r"<(?:[\w.-]+:)?writeProtection\b([^>]*)>")
_WP_PASSWORD = re.compile(r"(?:[\w.-]+:)?(?:hash|hashValue)\s*=\s*([\"'])\s*[^\"'\s]")
_WP_RECOMMENDED = re.compile(r"(?:[\w.-]+:)?recommended\s*=\s*([\"'])\s*(?:1|true|on)\s*\1")


def _write_protection_in_text(text: str) -> dict | None:
    """The pre-check for a settings part that does not parse (Word offers to
    repair such a file): the element is looked for in the decoded text, so
    a protected file is still reported as protected, never as clean."""
    m = _WP_ELEMENT.search(text)
    if m is None:
        return None
    attrs = m.group(1)
    return {"password_to_modify": bool(_WP_PASSWORD.search(attrs)),
            "read_only_recommended": bool(_WP_RECOMMENDED.search(attrs))}


class DocxPackage:
    """One .docx opened for inspection or editing."""

    def __init__(self, path: str | os.PathLike):
        check_path(path, "open document")  # no-op unless KS4W_ALLOWED_ROOTS is set
        self.path = Path(path)
        self._raw: dict[str, bytes] = {}  # part name -> original bytes
        self._order: list[str] = []  # original entry order, preserved on save
        self._trees: dict[str, etree._ElementTree] = {}  # parsed parts
        self._dirty: set[str] = set()  # parts whose tree must be re-serialized
        self.last_snapshot: str | None = None
        #: what the last save changed to match the file name, or None
        self.last_conform: dict | None = None
        #: True once any part was replaced with raw bytes; with no
        #: dirty part either, an in-place save has nothing to write.
        self._raw_touched = False
        #: True when the last save() found nothing to write (no file write,
        #: no backup rotation).
        self.last_save_skipped = False
        #: Set when the last save wrote its content but could not update the
        #: backup slots (the sentence for the caller), else None.
        self.last_backup_warning: str | None = None
        #: the usual-names view of a package that keeps its parts elsewhere
        #: (core.partview); None for a conventional package
        self._view = None
        #: parts supplied for a bare package (_supply_missing_parts)
        self._supplied: dict[str, tuple] = {}
        self._load()

    # ---------- loading ----------

    def _load(self) -> None:
        from . import safesave

        # A save that is swapping the new file in leaves the path missing for
        # an instant; that is waited out, not reported as no file. A document
        # a save that did not finish left aside is named, never moved: a read
        # changes nothing, and a writing call has put it back before this.
        safesave.require_document(self.path, f"No file at {self.path}")
        if self.path.is_dir():
            # a folder read as "locked by another
            # program" in the lock probe below.
            from . import folders as _folders
            from .errors import SurfaceRefusal

            raise SurfaceRefusal(
                "BAD_PARAMS", f"{self.path} is a folder, not a Word document. Nothing was "
                "changed.", hint=_folders.folder_hint(str(self.path)))
        self._check_lock()
        # Eight bytes, not the whole file: read_bytes()[:8] pulled a 6 MB
        # document into memory to look at its magic number on every open.
        with open(self.path, "rb") as fh:
            head = fh.read(8)
        if _is_ole_encrypted(head):
            raise _ole_refusal(self.path)
        try:
            with zipfile.ZipFile(self.path) as zf:
                # No testzip() pre-pass. testzip() decompresses and
                # CRC-checks every entry, and the loop below then reads
                # (and so CRC-checks) every entry again: the same
                # verification, done twice, for 53% of open time. zf.read
                # raises BadZipFile on a CRC mismatch, so catching it per
                # entry keeps the guarantee, the refusal, and the message.
                for info in zf.infolist():
                    try:
                        self._raw[info.filename] = zf.read(info.filename)
                    except zipfile.BadZipFile as exc:
                        raise DocumentCorrupt(
                            f"{self.path.name}: corrupt ZIP entry "
                            f"'{info.filename}'."
                        ) from exc
                    except (zlib.error, EOFError) as exc:
                        # an invalid or cut-off compressed stream
                        raise DocumentCorrupt(
                            f"{self.path.name}: corrupt ZIP entry "
                            f"'{info.filename}' (its compressed data is damaged)."
                        ) from exc
                    except NotImplementedError as exc:
                        # a compression method this server cannot read
                        raise DocumentCorrupt(
                            f"{self.path.name}: ZIP entry '{info.filename}' uses a "
                            "compression method this server cannot read; Word does "
                            "not open such a file either."
                        ) from exc
                    except RuntimeError as exc:
                        # an entry flagged as encrypted (password required)
                        raise DocumentCorrupt(
                            f"{self.path.name}: ZIP entry '{info.filename}' is flagged "
                            "as encrypted and cannot be read; Word does not open such "
                            "a file either."
                        ) from exc
                    self._order.append(info.filename)
        except zipfile.BadZipFile as exc:
            raise DocumentCorrupt(
                f"{self.path.name} is not a valid .docx (bad ZIP): {exc}"
            ) from exc
        # A part that declares a DTD is refused here, before any op parses
        # anything (xmlsafe): a walk of each XML part's prolog, a few bytes.
        # It runs on the file's own part names, before the view below.
        for name, data in self._raw.items():
            if name.lower().endswith(_XML_PART_SUFFIXES):
                xmlsafe.refuse_dtd(data, doc=self.path.name, part=name)
        # The main part is the one the officeDocument relationship names; a
        # package that keeps it (or its styles, notes, headers...) at other
        # names is seen under the usual ones from here on.
        from . import partview as _partview

        self._view = _partview.attach(self)
        #: a document whose every body paragraph already
        #: carries a w14:paraId (Word's saves, and every document this server
        #: creates) keeps that true: paragraphs an op adds get a paraId and a
        #: textId at save. A document that was never stamped is left as it
        #: is (stamp_anchors is the opt-in for those).
        self._stamped_mode = _fully_stamped(self._raw["word/document.xml"]) \
            if "word/document.xml" in self._raw else False
        #: word/settings.xml as loaded: the protection backstop judges the
        #: document by what it WAS, not by what this call made of it.
        self._original_settings = self._raw.get("word/settings.xml")
        if "word/document.xml" not in self._raw:
            raise DocumentCorrupt(
                f"{self.path.name} has no Word document part (none at word/document.xml, "
                "and none named by the package's officeDocument relationship and typed "
                "as a Word document); not a Word document."
            )
        self._supply_missing_parts()

    #: an empty relationships part and the smallest styles part Word reads
    _EMPTY_RELS = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
                   b'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>')
    _BARE_STYLES = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles xmlns:w="'
        b'http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" '
        b'w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style '
        b'w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default '
        b'Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>'
        b'</w:styles>')
    _STYLES_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"
    _STYLES_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"

    def _supply_missing_parts(self) -> None:
        """The smallest package Word opens clean holds only the content
        types, the package relationships and the main part. The main part's
        relationships and styles parts are then supplied here (empty
        relationships, a styles part with Word's Normal), so an edit that
        adds a relationship or a style works as on any document. A supplied
        part is written only when an edit changes it, together with its
        relationship and content type (_write_supplied); reads and
        part_names() do not see one that was not."""
        # supplied part name -> (content type, relationship type) or (None, None)
        self._supplied = {}
        if self._view is not None:
            return                      # a package that keeps its parts elsewhere
        rels = part_rels_name("word/document.xml")
        if rels not in self._raw:
            self._raw[rels] = self._EMPTY_RELS
            self._order.append(rels)
            self._supplied[rels] = (None, None)
        has_styles = "word/styles.xml" in self._raw or any(
            isinstance(r.tag, str) and (r.get("Type") or "").endswith("/styles")
            for r in xmlsafe.fromstring(self._raw[rels], part=rels))
        if not has_styles:
            self._raw["word/styles.xml"] = self._BARE_STYLES
            self._order.append("word/styles.xml")
            self._supplied["word/styles.xml"] = (self._STYLES_TYPE, self._STYLES_REL)

    def _write_supplied(self) -> None:
        """Before a save: a supplied part an edit changed gets its content
        type and the main part's relationship to it."""
        ct_ns = NSMAP["ct"]
        for name, (ctype, rtype) in self._supplied.items():
            if name not in self._dirty or name not in self._raw or ctype is None:
                continue
            types = self.root("[Content_Types].xml")
            if not any(o.get("PartName", "").lower() == "/" + name.lower()
                       for o in types.findall(f"{{{ct_ns}}}Override")):
                o = etree.SubElement(types, f"{{{ct_ns}}}Override")
                o.set("PartName", "/" + name)
                o.set("ContentType", ctype)
                self.mark_dirty("[Content_Types].xml")
            rels_name = part_rels_name("word/document.xml")
            rels = self.root(rels_name)
            if not any(r.get("Type") == rtype for r in rels):
                ids = {r.get("Id") for r in rels}
                n = 1
                while f"rId{n}" in ids:
                    n += 1
                r = etree.SubElement(rels, f"{{{NSMAP['rel']}}}Relationship")
                r.set("Id", f"rId{n}")
                r.set("Type", rtype)
                r.set("Target", name.split("/", 1)[1])
                self.mark_dirty(rels_name)

    def _check_lock(self) -> None:
        """Word holds an exclusive lock on open docs; detect it up front."""
        owner_file = self.path.with_name("~$" + self.path.name[-153:])
        #: a file with Windows' read-only attribute cannot be opened
        #: for writing by anyone, so the write probe below says nothing about
        #: Word. It is read as it is (Word itself opens it read-only and
        #: keeps no lock), and a save in place refuses with that reason.
        self.readonly_attr = not os.access(self.path, os.W_OK)
        if self.readonly_attr:
            return
        try:
            with open(self.path, "r+b"):
                pass
        except PermissionError:
            import sys as _sys

            bridge = _sys.modules.get("word_mcp.com.bridge")
            holder = bridge._server_holder(self.path) if bridge is not None else None
            if holder:
                # name the actual holder.
                raise DocumentLocked(
                    f"{self.path.name} is open in {holder}. This call needs the file "
                    "free; retry once that operation has finished.",
                    path=str(self.path),
                ) from None
            hint = " (Word owner file present)" if owner_file.exists() else ""
            raise DocumentLocked(
                f"{self.path.name} is open in Word or locked by another process{hint}. "
                "Dual-mode tools route to the open document automatically "
                "(live='auto'); word_app com_save_document saves it, or closes "
                "it with close=true. This call has "
                "no live route (or live routing was turned off) and needs "
                "the file closed.",
                path=str(self.path),
            ) from None

    # ---------- part access ----------

    def has_part(self, name: str) -> bool:
        return name in self._raw

    def part_names(self) -> list[str]:
        supplied = getattr(self, "_supplied", {})
        return [n for n in self._order if n not in supplied or n in self._dirty]

    def find_part(self, name: str | None) -> str | None:
        """The package's own name for part `name`: the exact entry, else the
        one equal to it ignoring case and percent-escapes (part names compare
        that way). None when the package has no such part."""
        if not name:
            return None
        if name in self._raw:
            return name
        key = part_key(name)
        keys = self.__dict__.get("_part_keys")
        hit = keys.get(key) if keys else None
        if hit is None or hit not in self._raw:
            # parts come and go (set_raw_part, removals): rebuild on a miss
            keys = self._part_keys = {}
            for actual in self._raw:
                keys.setdefault(part_key(actual), actual)
            hit = keys.get(key)
        return hit

    def target_part(self, source_part: str, target: str | None) -> str | None:
        """The part a relationship Target of `source_part` names, as the
        package's own name (resolve_target, then find_part); None when the
        package does not hold it."""
        return self.find_part(resolve_target(source_part, target))

    def rels_target_part(self, rels_name: str, target: str | None) -> str | None:
        """target_part, for a Target read from the relationships part
        `rels_name`."""
        source = rels_source(rels_name)
        return None if source is None else self.target_part(source, target)

    def rel_parts(self, source_part: str) -> dict[str, str]:
        """rId -> the part it names, for every internal relationship of
        `source_part` whose part the package holds."""
        rels = self.find_part(part_rels_name(source_part))
        out: dict[str, str] = {}
        if rels is None:
            return out
        for rel in self.root(rels):
            if (not isinstance(rel.tag, str) or not rel.get("Id")
                    or (rel.get("TargetMode") or "").lower() == "external"):
                continue
            name = self.target_part(source_part, rel.get("Target"))
            if name is not None:
                out[rel.get("Id")] = name
        return out

    def rel_name(self, source_part: str, rid: str | None) -> str | None:
        """The part name relationship `rid` of `source_part` names: the
        package's own name for the part when it holds it, else the resolved
        name (a part a repair may write). None when `source_part` has no
        internal relationship `rid`."""
        rels = self.find_part(part_rels_name(source_part))
        if not rid or rels is None:
            return None
        for rel in self.root(rels):
            if isinstance(rel.tag, str) and rel.get("Id") == rid:
                if (rel.get("TargetMode") or "").lower() == "external":
                    return None
                name = resolve_target(source_part, rel.get("Target"))
                return (self.find_part(name) or name) if name else None
        return None

    def rel_part(self, source_part: str, rid: str | None) -> str | None:
        """The part relationship `rid` of `source_part` names, or None (no
        such relationship, an external one, or a part the package lacks)."""
        name = self.rel_name(source_part, rid)
        return name if name is not None and name in self._raw else None

    def own_name(self, name: str) -> str:
        """The name part `name` has in the file (a package that keeps its
        parts at other names is seen under the usual ones, core.partview)."""
        return self._view.own_name(name) if self._view is not None else name

    def tree(self, name: str = "word/document.xml") -> etree._ElementTree:
        """Parsed XML for a part, with the hardened parser (xmlsafe). Parsing
        is cached; call mark_dirty() after edits.

        XML comments and processing instructions are dropped from Word's own
        parts: they carry no content there, and a traversal that
        meets one where it expects an element fails.
        customXml data parts keep both (a SharePoint content-type part names
        itself with an <?mso-contentType?> instruction)."""
        if name not in self._trees:
            if name not in self._raw:
                raise MissingPart(
                    f"{self.path.name} has no {name} part, which this operation needs. Nothing "
                    "was changed. Word adds the parts it uses when it saves a file: open it in "
                    "Word, save it, then retry.")
            drop = not name.lower().startswith("customxml/")
            try:
                parsed = xmlsafe.fromstring(
                    self._raw[name], doc=self.path.name, part=name,
                    remove_blank_text=False, strip_cdata=False,
                    remove_comments=drop, remove_pis=drop)
            except etree.XMLSyntaxError as exc:
                # the file is damaged, not the call
                raise DocumentCorrupt(
                    f"{self.own_name(name)} in {self.path.name} is not well-formed XML "
                    f"({exc}), so the document cannot be read. Nothing was changed. Word "
                    "may offer to repair it: open it in Word, save it, then retry.") from None
            self._trees[name] = etree.ElementTree(parsed)
        return self._trees[name]

    def root(self, name: str = "word/document.xml") -> etree._Element:
        return self.tree(name).getroot()

    def body(self) -> etree._Element:
        body = self.root().find(qn("w:body"))
        if body is None:
            if self.is_strict():
                raise UnsupportedStructure(self.strict_refusal())
            raise DocumentCorrupt("document.xml has no w:body")
        return body

    #: the Strict Open XML vocabulary (ISO/IEC 29500 Strict); this server
    #: reads and writes the Transitional one Word saves by default
    STRICT_W = "http://purl.oclc.org/ooxml/wordprocessingml/main"

    def is_strict(self) -> bool:
        """Whether the main part is in the Strict Open XML vocabulary."""
        try:
            return etree.QName(self.root()).namespace == self.STRICT_W
        except (KeyError, DocumentCorrupt):
            return False

    def strict_refusal(self) -> str:
        return (f"{self.path.name} is saved as a Strict Open XML Document, a format Word opens "
                "but this server does not read or write. Nothing was changed. "
                "In Word, save it as a Word Document (*.docx), then retry.")

    def raw_part(self, name: str) -> bytes:
        return self._raw[name]

    def set_raw_part(self, name: str, data: bytes) -> None:
        """Add or replace a part with raw bytes (images, new XML parts)."""
        if name not in self._raw:
            self._order.append(name)
        self._raw[name] = data
        self._raw_touched = True
        self._trees.pop(name, None)
        self._dirty.discard(name)  # raw bytes are authoritative now

    def mark_dirty(self, name: str = "word/document.xml") -> None:
        if name not in self._trees:
            raise RuntimeError(f"mark_dirty before tree() for {name}")
        self._dirty.add(name)

    # ---------- saving ----------

    def _serialize(self, name: str) -> bytes:
        tree = self._trees[name]
        # text an op wrote with "\n" or "\t" is stored as Word stores
        # it. A part that ALREADY held such characters when it was opened
        # (another program's file) is left exactly as it was.
        if _TEXT_PARTS.fullmatch(name):
            held = None
            if name in self._raw and _has_controls(self._raw[name]):
                held = xmlsafe.fromstring(self._raw[name], doc=self.path.name, part=name,
                                          remove_blank_text=False, strip_cdata=False)
            explode_text_controls(tree.getroot(), held)
        return etree.tostring(
            tree, xml_declaration=True, encoding="UTF-8", standalone=True
        )

    def _stamp_new_paragraphs(self) -> None:
        """Give every paragraph of document.xml that lacks one a unique
        w14:paraId and w14:textId. Only in stamped mode, only when the
        body changed."""
        if not self._stamped_mode or "word/document.xml" not in self._dirty:
            return
        import random

        root = self.root()
        pid_attr, tid_attr = qn("w14:paraId"), qn("w14:textId")
        paras = list(root.iter(qn("w:p")))
        used = {p.get(pid_attr).upper() for p in paras if p.get(pid_attr)}
        used |= {p.get(tid_attr).upper() for p in paras if p.get(tid_attr)}

        def fresh() -> str:
            while True:
                # MS-DOCX: nonzero and below 0x80000000.
                v = f"{random.randrange(1, 0x80000000):08X}"
                if v not in used:
                    used.add(v)
                    return v
        for p in paras:
            if p.get(pid_attr) is None:
                p.set(pid_attr, fresh())
            if p.get(tid_attr) is None:
                p.set(tid_attr, fresh())

    def save(self, dest: str | os.PathLike | None = None, *, do_backup: bool = True,
             snapshot: str | None = None) -> Path:
        """Atomic save. dest=None means save in place (with slot backup rotation
        by default: prev.docx/anchor.docx under .ks4w-backups/, see core.safesave).
        do_backup=False skips the rotation only; the atomic validated save always
        applies."""
        from . import safesave

        dest_path = Path(dest) if dest else self.path
        check_path(dest_path, "save document")
        in_place = dest_path.resolve() == self.path.resolve()
        self.last_save_skipped = False
        if in_place and not self._dirty and not self._raw_touched:
            # a call that changed nothing (a query through a setter,
            # a replace with no match) writes nothing and rotates no backup:
            # the prev slot keeps the real state before the last change.
            self.last_save_skipped = True
            return dest_path
        if in_place and getattr(self, "readonly_attr", False):
            raise read_only_refusal(self.path)
        if self.is_strict():
            # a Transitional element written into a Strict part is ignored
            # by Word: the change would be reported but not happen
            raise UnsupportedStructure(self.strict_refusal())
        if in_place:
            # B1 backstop: a dispatched call may change a protected document
            # in place only when the protection preflight cleared it.
            from . import protection_gate as _pg

            _pg.check_save(dest_path, self._original_settings)

        self._stamp_new_paragraphs()
        self._refuse_what_word_refuses()
        self._refuse_undone_bound_edits()
        self._write_supplied()
        parts = {
            name: (self._serialize(name) if name in self._dirty else self._raw[name])
            for name in self._order
            # a part supplied for a bare package is written once an edit changed it
            if name not in self._supplied or name in self._dirty
        }
        # the package is written as the kind its file name says (a
        # .dotx is a template, a .docx a document, and so on); Word refuses
        # a file whose main content type disagrees with its extension.
        from . import doctype as _doctype

        parts, self.last_conform = _doctype.conform(parts, dest_path)
        # a package seen under the usual names is written under its own
        written = self._view.file_parts(parts) if self._view is not None else parts
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for name, data in written.items():
                zf.writestr(name, data)
        payload = buf.getvalue()

        # Validate the payload before touching the destination.
        self._validate_payload(payload)

        tmp = safesave.save_temp_path(dest_path)
        # Written down before it is written, so a server ended before the
        # swap leaves a record the next start acts on (safesave.temp_mark_open).
        mark = safesave.temp_mark_open(dest_path, tmp)
        try:
            return self._write_and_swap(payload, parts, written, dest_path, tmp, in_place,
                                        do_backup=do_backup, snapshot=snapshot)
        finally:
            safesave.temp_mark_close(mark)

    def _write_and_swap(self, payload: bytes, parts: dict, written: dict, dest_path: Path,
                        tmp: Path, in_place: bool, *, do_backup: bool,
                        snapshot: str | None) -> Path:
        from . import safesave

        try:
            tmp.write_bytes(payload)
        except BaseException:
            tmp.unlink(missing_ok=True)  # a part-written new version is nobody's
            raise
        ticket = None
        self.last_backup_warning = None
        self.last_identity_warnings = []
        try:
            # the point of no return. The active call's deadline commits
            # here or the call refuses TIMEOUT with nothing on disk changed.
            from . import deadline as _deadline

            _deadline.commit_or_raise("the save")
            # a labelled copy of the document as it was, before a
            # destructive op replaces it (snapshot names the op).
            if in_place and snapshot and dest_path.exists():
                from ..ops import backups as _backups

                self.last_snapshot = _backups.write_auto_snapshot(dest_path, snapshot)
            # Stage the current (pre-mutation) content for the backup slots:
            # hard links in the slot folder that keep the old bytes across
            # the replace below. The slots themselves change only once the
            # new content is in place, so a refused replace keeps the backup
            # the user would undo to.
            if in_place and do_backup and dest_path.exists():
                try:
                    ticket = safesave.prepare_rotation(dest_path)
                except PermissionError as exc:
                    raise WordMcpError(
                        f"cannot rotate backup slots for {dest_path.name}: "
                        f"another process holds a handle on a slot file. "
                        f"Close any program reading the backups and retry. "
                        f"({exc})"
                    ) from exc
            # In place: keep the original's ACL, creation time, attributes
            # and named streams, the Mark of the Web among them (see
            # safesave.replace_preserving). A new destination has nothing to
            # keep and takes a plain replace.
            if in_place:
                safesave.sweep_swap_leftovers(dest_path)
                self.last_identity_warnings = safesave.replace_preserving(
                    tmp, dest_path, ticket=ticket) or []
            else:
                safesave.replace_with_retry(tmp, dest_path)
        except BaseException as exc:
            if ticket is not None:
                ticket.abort()
            from .errors import SaveInterrupted

            if not isinstance(exc, SaveInterrupted):
                # A save that left the document aside keeps its new version:
                # it is the evidence the put-back reads (the journal names it).
                tmp.unlink(missing_ok=True)
            raise
        if ticket is not None:
            try:
                ticket.commit()
            except OSError as exc:
                # The new content is in place; only the backup could not move.
                ticket.abort()
                self.last_backup_warning = (
                    "The change was saved, but the backup slots could not be updated "
                    f"({type(exc).__name__}), so prev still holds the version before the "
                    "previous change, not this one.")
        # After a successful save the written bytes are the new baseline.
        if in_place:
            self._supplied = {n: v for n, v in self._supplied.items() if n not in parts}
            for name in self._dirty:
                self._raw[name] = self._serialize(name)
            self._dirty.clear()
            self._raw_touched = False
            if self.last_conform is not None:
                # What was written is the baseline, relabelled parts included.
                for name in [n for n in self._order if n not in parts]:
                    self._order.remove(name)
                    self._raw.pop(name, None)
                    self._trees.pop(name, None)
                for name in ("[Content_Types].xml",) + tuple(
                        n for n in parts if n.endswith(".rels")):
                    if parts.get(name) != self._raw.get(name):
                        self._raw[name] = parts[name]
                        self._trees.pop(name, None)
            if self._view is not None:
                self._view.saved(parts, written)
        return dest_path

    def _refuse_what_word_refuses(self) -> None:
        """Refuse a change that adds a shape Word refuses to open (well-formed
        XML Word nevertheless calls corrupted; core.wordrefuses lists them,
        each measured in Word). A part that already held such a shape when it
        was opened may keep it: the change did not make the file worse."""
        from . import wordrefuses
        from .errors import ValidationFailed

        for name in sorted(self._dirty):
            if not _TEXT_PARTS.fullmatch(name):
                continue
            now = wordrefuses.findings(self._trees[name].getroot())
            if not now:
                continue
            before = []
            if name in self._raw:
                before = wordrefuses.findings(xmlsafe.fromstring(self._raw[name], part=name))
            if len(now) > len(before):
                raise ValidationFailed(
                    "this change would make a file Word refuses to open: "
                    + now[-1]["detail"] + ". Nothing was saved.")

    def _refuse_undone_bound_edits(self) -> None:
        """Refuse a change to the text of a content control bound to the
        document's data when the data does not hold the new text: Word
        refills a bound control from its data every time it opens the file,
        so the change would be silently undone, tracked or not. For a date,
        drop-down or check box the data keeps another form of the value, so
        the text is compared with what Word shows from it (the date in the
        control's format, the item, the box). set_content_control and
        set_form_fields write the data as well."""
        from . import boundstore
        from .errors import ValidationFailed

        for name in sorted(self._dirty):
            if not _TEXT_PARTS.fullmatch(name) or name not in self._raw:
                continue
            now = list(boundstore.bound_controls(self._trees[name].getroot()))
            if not now:
                continue
            before: dict = {}
            for sdt in boundstore.bound_controls(xmlsafe.fromstring(self._raw[name], part=name)):
                before.setdefault(boundstore.binding(sdt)[:2], []).append(boundstore.shown_text(sdt))
            seen: dict = {}
            for sdt in now:
                kind = boundstore.control_kind(sdt)
                key = boundstore.binding(sdt)[:2]
                k = seen[key] = seen.get(key, -1) + 1
                old = before.get(key, [])
                if kind == "picture" or k >= len(old):
                    continue                     # a picture, or a control this change added
                text = boundstore.shown_text(sdt)
                if text == old[k]:
                    continue
                held = boundstore.value(self, sdt)
                if held is None:
                    continue                     # Word cannot fill it either
                shows = held
                if kind == "text":
                    if held == text:
                        continue
                else:
                    if held != boundstore.value(self, sdt, before=True):
                        continue                 # the change wrote the data too
                    shows = boundstore.shown_for(sdt, held)
                    if shows is not None and shows == text:
                        continue
                pr = sdt.find(qn("w:sdtPr"))
                alias = next((el.get(qn("w:val")) for el in (pr.find(qn("w:alias")), pr.find(qn("w:tag")))
                              if el is not None and el.get(qn("w:val"))), "(unnamed)")
                what = {"date": "date picker", "dropdown": "drop-down list",
                        "checkbox": "check box"}.get(kind)
                subject = (f"the text of the content control {alias!r} is"
                           if what is None else f"the content control {alias!r}, a {what}, is")
                prop = boundstore.property_name(sdt)
                source = (f"the document's {prop} property" if prop else "the document's data")
                again = "that property" if prop else "that data"
                day = boundstore.data_day(held) if shows is None and kind == "date" else None
                if shows == "":
                    shown = "Word would show it empty"
                elif shows is not None:
                    shown = f"Word would show {shows!r} from it"
                elif day:
                    shown = f"Word would show the date {day} from it"
                else:
                    shown = f"the data still reads {held!r}"
                if text == "" and _paragraph_deleted(sdt):
                    # a tracked delete of the paragraph holding the control
                    way_on = ("Delete the paragraph without tracking (track=false), which takes the "
                              "control out with it, or delete it with Track Changes on in Word, which "
                              "marks the control itself as deleted.")
                else:
                    way_on = ("Set the control with word_media set_content_control, which writes "
                              f"the {'property' if prop else 'data'} too, or edit it in Word.")
                raise ValidationFailed(
                    f"{subject} bound to {source}, and Word refills it from {again} "
                    f"each time the file opens, so this change would be undone ({shown}). Nothing "
                    f"was saved. {way_on}")

    @staticmethod
    def _validate_payload(payload: bytes) -> None:
        """Structural sanity: valid ZIP, well-formed XML in every dirty-able part."""
        from .errors import ValidationFailed

        try:
            with zipfile.ZipFile(io.BytesIO(payload)) as zf:
                names = set(zf.namelist())
                # the main part: the one the officeDocument relationship names
                main = _rel_target(_zip_reader(zf), "_rels/.rels", "", "officeDocument")                     or "word/document.xml"
                if part_key(main) not in {part_key(n) for n in names}:
                    raise ValidationFailed(f"output lost its main document part {main}")
                if "[Content_Types].xml" not in names:
                    raise ValidationFailed("output lost [Content_Types].xml")
                for name in names:
                    if name.endswith((".xml", ".rels")):
                        try:
                            xmlsafe.fromstring(zf.read(name), part=name)
                        except etree.XMLSyntaxError as exc:
                            raise ValidationFailed(
                                f"output part {name} is not well-formed XML: {exc}"
                            ) from exc
                        except DocumentCorrupt:
                            raise ValidationFailed(
                                f"output part {name} carries a document type declaration, "
                                "which a Word document never has; nothing was saved."
                            ) from None
        except zipfile.BadZipFile as exc:  # pragma: no cover
            raise ValidationFailed(f"output is not a valid ZIP: {exc}") from exc
