"""Shapes Word refuses to open, found in the XML.

Each shape here was measured in Word on a made-up file: the file with it
fails to open ("The file appears to be corrupted"), with and without repair,
while the same file without it opens clean. The XML stays well-formed, so
the package checks never saw them, and diagnose_document and validate
called such a file healthy.

- comment_in_closed_control: a comment reference (the run holding
  w:commentReference) inside a plain-text, date, drop-down or combo-box
  content control, or any control bound to the document's data
  (w:dataBinding); the range marks alone are accepted;
- field_in_plain_text_control: a field (w:fldChar or w:fldSimple) inside a
  plain-text content control;
- cell_without_paragraph: a table cell whose last block is not a paragraph
  (no paragraph at all, or a nested table at the end);
- row_without_cell: a table row that holds no cell.

findings() reads one story part; the save path refuses a change that adds
one of these (core.package), and the health checks report them.
"""

from __future__ import annotations

from lxml import etree

from .package import qn

_SDT, _SDTPR, _SDTC = qn("w:sdt"), qn("w:sdtPr"), qn("w:sdtContent")
_TEXT = qn("w:text")
_TC, _TR, _P = qn("w:tc"), qn("w:tr"), qn("w:p")
_REF, _BINDING = qn("w:commentReference"), qn("w:dataBinding")
_FIELDS = (qn("w:fldChar"), qn("w:fldSimple"))
#: control kinds whose content cannot hold a comment reference (measured)
CLOSED_KINDS = (qn("w:text"), qn("w:date"), qn("w:dropDownList"), qn("w:comboBox"))


def _closed_controls(root: etree._Element):
    """(sdt, content, plain) for every control of a closed kind or bound
    to the document's data; plain says it is a plain-text control."""
    for sdt in root.iter(_SDT):
        pr = sdt.find(_SDTPR)
        if pr is None:
            continue
        plain = pr.find(_TEXT) is not None
        if any(pr.find(k) is not None for k in CLOSED_KINDS) or pr.find(_BINDING) is not None:
            content = sdt.find(_SDTC)
            if content is not None:
                yield sdt, content, plain


def _alias(sdt: etree._Element) -> str:
    pr = sdt.find(_SDTPR)
    for tag in ("w:alias", "w:tag"):
        el = pr.find(qn(tag)) if pr is not None else None
        if el is not None and el.get(qn("w:val")):
            return el.get(qn("w:val"))
    return ""


def findings(root: etree._Element) -> list[dict]:
    """Every shape Word refuses, in one story part's tree."""
    out: list[dict] = []
    for sdt, content, plain in _closed_controls(root):
        name = _alias(sdt)
        label = f" {name!r}" if name else ""
        kind = ("plain-text" if plain else
                next((etree.QName(k).localname for k in CLOSED_KINDS if sdt.find(_SDTPR).find(k) is not None),
                     "data-bound"))
        if next(content.iter(_REF), None) is not None:
            out.append({
                "kind": "comment_in_closed_control",
                "detail": (f"a comment reference sits inside the {kind} content control{label}; "
                           "Word refuses to open a file with one there (anchor the comment "
                           "on the whole control instead)"),
            })
        if plain and next(content.iter(*_FIELDS), None) is not None:
            out.append({
                "kind": "field_in_plain_text_control",
                "detail": (f"a field sits inside the plain-text content control{label}; Word "
                           "refuses to open a file with one there"),
            })
    from ..ops import _flow

    for tc in root.iter(_TC):
        blocks = [el for el, _w in _flow.blocks(tc)]
        if not blocks or blocks[-1].tag != _P:
            out.append({
                "kind": "cell_without_paragraph",
                "detail": ("a table cell does not end with a paragraph (every cell must); "
                           "Word refuses to open a file with such a cell"),
            })
    for tr in root.iter(_TR):
        if not _flow.cells(tr):
            out.append({
                "kind": "row_without_cell",
                "detail": "a table row holds no cell; Word refuses to open a file with such a row",
            })
    return out


def count(root: etree._Element) -> int:
    return len(findings(root))
