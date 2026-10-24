"""Block content as Word shows it, looking inside the wrappers Word sees through.

Word displays what these wrappers hold as ordinary paragraphs, tables, rows
and cells:
- w:sdt, a content control (a table of contents, a bibliography, a form
  field, each row or cell of a repeating section), through its w:sdtContent;
- w:customXml, custom XML markup (kept by older Word and other editors);
- mc:AlternateContent, through the one branch a current reader shows: the
  first mc:Choice whose Requires names only namespaces Office defines, else
  mc:Fallback.

The readers that walked only the direct children of the body, a table or a
row did not see this content at all. Body-level paragraph and table numbers are unchanged: a block inside
a wrapper has no number of its own (the edits address body-level blocks).
"""

from __future__ import annotations

from collections.abc import Iterator

from lxml import etree

from ..core.package import qn

_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_P, _TBL, _TR, _TC = qn("w:p"), qn("w:tbl"), qn("w:tr"), qn("w:tc")
_SDT, _SDTC, _CXML = qn("w:sdt"), qn("w:sdtContent"), qn("w:customXml")
_ALT, _CHOICE, _FALLBACK = (f"{{{_MC}}}AlternateContent", f"{{{_MC}}}Choice",
                            f"{{{_MC}}}Fallback")
#: namespaces a current Office reader understands in a Requires list
_KNOWN = ("http://schemas.microsoft.com/office/", "http://schemas.openxmlformats.org/",
          "urn:schemas-microsoft-com:")

#: what each wrapper is called in an answer
KIND = {_SDT: "content_control", _CXML: "custom_xml", _ALT: "alternate_content"}


def chosen_branch(alt: etree._Element) -> etree._Element | None:
    """The branch of an mc:AlternateContent a current Office reader shows."""
    for choice in alt.findall(_CHOICE):
        needs = (choice.get("Requires") or "").split()
        if all((choice.nsmap.get(prefix) or "").startswith(_KNOWN) for prefix in needs):
            return choice
    return alt.find(_FALLBACK)


def inner(el: etree._Element) -> etree._Element | None:
    """The element whose children a wrapper shows, or None for a non-wrapper."""
    if el.tag == _SDT:
        return el.find(_SDTC)
    if el.tag == _CXML:
        return el
    if el.tag == _ALT:
        return chosen_branch(el)
    return None


def blocks(container: etree._Element, tags: tuple = (_P, _TBL)
           ) -> Iterator[tuple[etree._Element, etree._Element | None]]:
    """(block, outermost wrapper or None) for each element of `tags` the
    container shows, in document order, never entering a block itself (a
    table's cells are not the body's paragraphs)."""
    for child in container:
        if child.tag in tags:
            yield child, None
            continue
        content = inner(child)
        if content is not None:
            for el, _w in blocks(content, tags):
                yield el, child


def rows(tbl: etree._Element) -> list[etree._Element]:
    """The table's rows as Word shows them, with rows inside a content
    control or custom XML (a repeating section) in their place."""
    return [tr for tr, _w in blocks(tbl, (_TR,))]


def cells(tr: etree._Element) -> list[etree._Element]:
    """The row's cells as Word shows them, wrapped cells in their place."""
    return [tc for tc, _w in blocks(tr, (_TC,))]


def cell_paragraphs(tc: etree._Element) -> list[etree._Element]:
    """The paragraphs a cell shows, those inside a content control too (not
    those of a table nested in the cell)."""
    return [p for p, _w in blocks(tc, (_P,))]


def wrapped_grid(tbl: etree._Element) -> bool:
    """Whether any row or cell of the table sits inside a wrapper."""
    for tr, wrapper in blocks(tbl, (_TR,)):
        if wrapper is not None:
            return True
        if any(w is not None for _tc, w in blocks(tr, (_TC,))):
            return True
    return False
