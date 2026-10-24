"""One hardened way to parse the XML inside a Word package.

Every XML part this server reads goes through `parser()` or `fromstring()`:
no DTD loading, no network access, entities never substituted, and
libxml2's default size limits (huge_tree off).

A part that carries a document type declaration (<!DOCTYPE ...>) is refused
with a plain sentence, never parsed for its content. The Open Packaging
Conventions do not allow a DTD in a package's XML (ECMA-376 Part 2), so a
file Word wrote never has one. Refusing is the only safe reading:
- expanding the entities a DTD declares is how a "billion laughs" part
  makes a reader build gigabytes, and how an external entity reads another
  file or a network address;
- leaving them unexpanded keeps "&name;" references in the tree, which
  every text read skips, so the text would read wrong and a save would
  write the references back.

The check runs twice: a walk of each XML part's prolog (the bytes before
its root element, the only place XML allows the declaration) when a
package is opened, so the refusal comes before any parsing whichever op
asked; and a look at the parsed document's own DOCTYPE after every parse
(a part added later, or an encoding the walk could not read).
"""

from __future__ import annotations

from lxml import etree

#: The parser options every parse takes. dtd_validation and
#: attribute_defaults would read the DTD; all three entity switches are off.
_FLAGS = dict(
    resolve_entities=False,
    no_network=True,
    load_dtd=False,
    dtd_validation=False,
    attribute_defaults=False,
    huge_tree=False,
)

#: "<!DOCTYPE" as it reads in the encodings an XML part may use: any
#: ASCII-compatible one (UTF-8 and the legacy single-byte and CJK
#: encodings), UTF-16 and UTF-32 in both byte orders.
_MARK = "<!DOCTYPE"
_MARKS = {
    "utf-8": _MARK.encode("ascii"),
    "utf-16-le": _MARK.encode("utf-16-le"),
    "utf-16-be": _MARK.encode("utf-16-be"),
    "utf-32-le": _MARK.encode("utf-32-le"),
    "utf-32-be": _MARK.encode("utf-32-be"),
}


_FIXED = ("resolve_entities", "no_network", "load_dtd", "dtd_validation", "attribute_defaults")


def _checked(overrides: dict) -> dict:
    for key in _FIXED:
        if key in overrides:
            raise ValueError(f"xmlsafe: {key} is fixed")
    return {**_FLAGS, **overrides}


def parser(**overrides) -> etree.XMLParser:
    """A new hardened parser (lxml parsers are not shared between threads).
    `overrides` may set layout options (remove_blank_text, strip_cdata,
    remove_comments, remove_pis); never an entity or DTD switch."""
    return etree.XMLParser(**_checked(overrides))


def iterparse(source, **overrides):
    """lxml's iterparse with the same fixed switches. Only the flat XML
    package reader passes huge_tree=True: a picture is one base64 text node
    there, and libxml2's default limit (10 MB per text node) would make a
    large flat file unreadable to the write-protection pre-check. Entities
    are still never expanded, so the lifted limit amplifies nothing: memory
    stays bounded by the file's own size. The caller checks the DOCTYPE at
    the first event (`has_doctype`)."""
    return etree.iterparse(source, **_checked(overrides))


def byte_encoding(data: bytes) -> str:
    """The encoding family of an XML part's bytes, from its byte order mark
    or its first character ("<" or the BOM-less first byte pair):
    "utf-32-le", "utf-32-be", "utf-16-le", "utf-16-be", or "utf-8" for
    every ASCII-compatible encoding."""
    head = data[:4]
    if head.startswith(b"\xff\xfe\x00\x00") or head == b"<\x00\x00\x00":
        return "utf-32-le"
    if head.startswith(b"\x00\x00\xfe\xff") or head == b"\x00\x00\x00<":
        return "utf-32-be"
    if head.startswith(b"\xff\xfe") or head.startswith(b"<\x00"):
        return "utf-16-le"
    if head.startswith(b"\xfe\xff") or head.startswith(b"\x00<"):
        return "utf-16-be"
    return "utf-8"


def _prolog_has_doctype(data, lt, qm, pi_end, com_start, com_end, mark) -> bool:
    """Walk the prolog (XML declaration, comments, processing instructions,
    white space) up to the root element's start tag; True when a "<!DOCTYPE"
    comes first. XML allows the declaration nowhere else, so the walk reads
    only the few bytes before the root, however large the part."""
    i = 0
    while True:
        i = data.find(lt, i)
        if i < 0:
            return False
        if data.startswith(mark, i):
            return True
        if data.startswith(com_start, i):
            j = data.find(com_end, i + len(com_start))
        elif data.startswith(lt + qm, i):
            j = data.find(pi_end, i + len(lt + qm))
        else:
            return False  # the root element: no declaration before it
        if j < 0:
            return False
        i = j + 1


def declares_dtd(data: bytes) -> bool:
    """True when the part's prolog holds "<!DOCTYPE", read in the part's own
    encoding (UTF-16 and UTF-32 parts are decoded first)."""
    if byte_encoding(data) == "utf-8":
        return _prolog_has_doctype(data, b"<", b"?", b"?>", b"<!--", b"-->", _MARKS["utf-8"])
    return _prolog_has_doctype(text_of(data), "<", "?", "?>", "<!--", "-->", _MARK)


def text_of(data: bytes) -> str:
    """The part's characters, decoded by its byte order mark or first bytes
    (undecodable bytes replaced): for the fallback reads that look for one
    element in a part that does not parse."""
    enc = byte_encoding(data)
    for bom in (b"\xef\xbb\xbf", b"\xff\xfe\x00\x00", b"\x00\x00\xfe\xff",
                b"\xff\xfe", b"\xfe\xff"):
        if data.startswith(bom) and (enc != "utf-8" or bom == b"\xef\xbb\xbf"):
            data = data[len(bom):]
            break
    return data.decode(enc, errors="replace")


def dtd_refusal(doc: str, part: str):
    """The UNSUPPORTED_CONTENT refusal for a part that declares a DTD."""
    from .errors import DocumentCorrupt

    return DocumentCorrupt(
        f"{doc}: its part {part} contains a document type declaration "
        "(<!DOCTYPE ...>), which a Word document never has (the Open XML package rules "
        "do not allow one). It was not read: such a declaration can make an XML reader "
        "expand text without limit or read other files. Nothing was changed. If another "
        "program made this file, export it again from that program as a Word document.")


def has_doctype(root: etree._Element) -> bool:
    """True when the document that `root` belongs to declared a DTD."""
    info = root.getroottree().docinfo
    return bool(info.doctype) or info.internalDTD is not None or info.externalDTD is not None


_has_doctype = has_doctype


def is_amplification(exc: Exception) -> bool:
    """libxml2's stop for an entity that expands past its amplification
    limit (measured with lxml 6.1.3 / libxml2 2.11.9: "Maximum entity
    amplification factor exceeded"), which only a DTD's entities reach."""
    text = str(exc).lower()
    return "entity" in text and "amplification" in text


def refuse_dtd(data: bytes, *, doc: str, part: str) -> None:
    """Raise the refusal when `data` declares a DTD. A prolog hit is
    confirmed by a hardened parse; a hit that does not parse at all (a
    "billion laughs" stops libxml2) is refused too."""
    if not declares_dtd(data):
        return
    try:
        root = etree.fromstring(data, parser=parser())
    except etree.XMLSyntaxError:
        raise dtd_refusal(doc, part) from None
    if _has_doctype(root):
        raise dtd_refusal(doc, part)


def fromstring(data: bytes | str, *, doc: str = "the document", part: str = "an XML part",
               **overrides) -> etree._Element:
    """Parse one part's bytes with the hardened parser. A part that declares
    a DTD is refused (DocumentCorrupt, before parsing when the byte scan sees
    it); a part that does not parse raises lxml's XMLSyntaxError as before,
    except libxml2's entity-amplification stop, which is the refusal too.
    A str (markup this server builds) is parsed as UTF-8."""
    if isinstance(data, str):
        data = data.encode("utf-8")
    if declares_dtd(data):
        refuse_dtd(data, doc=doc, part=part)
    try:
        root = etree.fromstring(data, parser=parser(**overrides))
    except etree.XMLSyntaxError as exc:
        if is_amplification(exc):
            raise dtd_refusal(doc, part) from None
        raise
    if _has_doctype(root):
        raise dtd_refusal(doc, part)
    return root
