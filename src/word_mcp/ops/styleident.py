"""Built-in style identity, by name rather than by style ID.

Word identifies a built-in style by its name. A file saved by Word in
another language keeps the canonical English name in w:name ("heading 1",
"Normal", "header", "caption") but derives the style ID from the localized
display name, with non-ASCII letters dropped: German Word writes
"berschrift1" for Heading 1, "Standard" for Normal and "Kopfzeile" for the
header style; French "Titre1"; Spanish "Ttulo1"; East Asian Word writes
"a", "a0"... for Normal and its kin and the bare digits "1" to "9" for the
headings. Code that matched the literal IDs "Heading1" or "Header" missed
every one of those.

Here a style ID is resolved to its built-in key ("heading1", "normal",
"header"...) through its w:name: the canonical English name (case and white
space ignored), or a localized display name from the alias table
(localization.py) for files whose names were localized by another program.
An ID the styles part does not define keeps today's reading: a canonical
English ID ("Heading1") still counts.

The German, French and Spanish ID patterns come from the alias table's
sources. The Korean and other East Asian
patterns ("a" series, digit headings) are UNCONFIRMED against a real Korean
Word: the tests build them as described and nothing here depends on the IDs
themselves, only on w:name.
"""

from __future__ import annotations

import re

from ..core.package import DocxPackage, qn

#: built-in key -> canonical English w:name (what every language version writes)
BUILTIN_NAMES: dict[str, str] = {
    "normal": "Normal",
    **{f"heading{i}": f"heading {i}" for i in range(1, 10)},
    "header": "header",
    "footer": "footer",
    "caption": "caption",
    "list_paragraph": "List Paragraph",
    **{f"toc{i}": f"toc {i}" for i in range(1, 10)},
    "toc_heading": "TOC Heading",
    "hyperlink": "Hyperlink",
    "footnote_reference": "footnote reference",
    "footnote_text": "footnote text",
    "endnote_reference": "endnote reference",
    "endnote_text": "endnote text",
    "comment_reference": "annotation reference",
    "comment_text": "annotation text",
    "title": "Title",
    "subtitle": "Subtitle",
    "quote": "Quote",
    "block_text": "Block Text",
    "default_paragraph_font": "Default Paragraph Font",
    "index1": "index 1",
    "index2": "index 2",
    "index_heading": "index heading",
    "bibliography": "Bibliography",
    "table_of_figures": "table of figures",
}

#: built-in key -> the style ID English Word writes
CANONICAL_IDS: dict[str, str] = {
    "normal": "Normal",
    **{f"heading{i}": f"Heading{i}" for i in range(1, 10)},
    "header": "Header",
    "footer": "Footer",
    "caption": "Caption",
    "list_paragraph": "ListParagraph",
    **{f"toc{i}": f"TOC{i}" for i in range(1, 10)},
    "toc_heading": "TOCHeading",
    "hyperlink": "Hyperlink",
    "footnote_reference": "FootnoteReference",
    "footnote_text": "FootnoteText",
    "endnote_reference": "EndnoteReference",
    "endnote_text": "EndnoteText",
    "comment_reference": "CommentReference",
    "comment_text": "CommentText",
    "title": "Title",
    "subtitle": "Subtitle",
    "quote": "Quote",
    "block_text": "BlockText",
    "default_paragraph_font": "DefaultParagraphFont",
    "index1": "Index1",
    "index2": "Index2",
    "index_heading": "IndexHeading",
    "bibliography": "Bibliography",
    "table_of_figures": "TableofFigures",
}


def _norm(name: str | None) -> str:
    return re.sub(r"\s+", "", name or "").casefold()


_KEY_BY_NAME = {_norm(n): k for k, n in BUILTIN_NAMES.items()}
#: The ID English Word writes, plus the "heading 1" ID form some producers
#: use, for references to a style the styles part does not define.
_KEY_BY_UNDEFINED_ID = {_norm(i): k for k, i in CANONICAL_IDS.items()}


def canonical_key(name: str | None) -> str | None:
    """The built-in key of a style name: canonical English (case and white
    space ignored), else a localized display name from the alias table."""
    key = _KEY_BY_NAME.get(_norm(name))
    if key is not None:
        return key
    from .localization import canonical_for_name

    return canonical_for_name(name)


class StyleIdentity:
    """One package's styles: ID -> built-in key, and the reverse."""

    def __init__(self, pkg: DocxPackage):
        self.key_by_id: dict[str, str | None] = {}
        self.type_by_id: dict[str, str] = {}
        self.id_by_key: dict[str, str] = {}
        if not pkg.has_part("word/styles.xml"):
            return
        for st in pkg.root("word/styles.xml").iter(qn("w:style")):
            sid = st.get(qn("w:styleId"))
            if not sid or sid in self.key_by_id:
                continue
            name_el = st.find(qn("w:name"))
            name = name_el.get(qn("w:val")) if name_el is not None else None
            key = canonical_key(name) if name else _KEY_BY_UNDEFINED_ID.get(_norm(sid))
            self.key_by_id[sid] = key
            self.type_by_id[sid] = st.get(qn("w:type")) or "paragraph"
            if key is not None:
                # English Word's own ID wins when two styles claim one name.
                if key not in self.id_by_key or sid == CANONICAL_IDS.get(key):
                    self.id_by_key[key] = sid

    def key_of(self, style_id: str | None) -> str | None:
        """The built-in key of a style ID; an ID the styles part does not
        define is read by its canonical English form ("Heading1")."""
        if not style_id:
            return None
        if style_id in self.key_by_id:
            return self.key_by_id[style_id]
        return _KEY_BY_UNDEFINED_ID.get(_norm(style_id))

    def id_of(self, key: str) -> str | None:
        """The document's own ID for a built-in style, or None when the
        styles part does not define it."""
        return self.id_by_key.get(key)

    def heading_ids(self) -> dict[str, int]:
        """styleId -> level 1-9 for the built-in Heading styles, by name;
        plus the canonical IDs ("Heading1", "heading 1") when the styles
        part does not define them, as before."""
        out = {}
        for i in range(1, 10):
            for undefined in (f"Heading{i}", f"heading {i}"):
                if undefined not in self.key_by_id:
                    out[undefined] = i
        for sid, key in self.key_by_id.items():
            if key and key.startswith("heading") and self.type_by_id.get(sid) == "paragraph":
                out[sid] = int(key[len("heading"):])
        return out


def identity(pkg: DocxPackage) -> StyleIdentity:
    """The package's StyleIdentity, cached until its styles part changes
    (re-read, or a style added or removed)."""
    root = pkg.root("word/styles.xml") if pkg.has_part("word/styles.xml") else None
    stamp = (id(root), len(root) if root is not None else 0)
    cached = getattr(pkg, "_ks4_style_identity", None)
    if cached is not None and cached[0] == stamp and cached[2] is root:
        return cached[1]
    ident = StyleIdentity(pkg)
    pkg._ks4_style_identity = (stamp, ident, root)
    return ident


def style_id(pkg: DocxPackage, key: str) -> str:
    """The ID to write for a built-in style: the document's own, else the
    one English Word writes (a style the caller then defines)."""
    return identity(pkg).id_of(key) or CANONICAL_IDS[key]


def heading_ids(pkg: DocxPackage) -> dict[str, int]:
    return identity(pkg).heading_ids()


def own_or_new(pkg: DocxPackage, key: str) -> tuple[str, bool]:
    """(style ID, defined) for a built-in style a writer is about to use:
    the document's own ID when its styles part defines the style (found by
    name, so a localized file's "Beschriftung" is its caption style), and
    then nothing is created; otherwise the ID to create it under, the one
    English Word writes, or that ID with a number after it when another
    style already uses it, so no style is ever defined twice."""
    ident = identity(pkg)
    own = ident.id_of(key)
    if own is not None:
        return own, True
    want = CANONICAL_IDS[key]
    sid, n = want, 1
    while sid in ident.key_by_id:
        n += 1
        sid = f"{want}{n}"
    return sid, False


def is_builtin(pkg: DocxPackage, style_id: str | None, *keys: str) -> bool:
    """Whether a style ID is one of the built-in styles ``keys``, by name."""
    return identity(pkg).key_of(style_id) in keys
