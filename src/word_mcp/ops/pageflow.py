"""Page flow at the seams between documents: empty
paragraphs, page breaks before and after a join, and how a section starts.
Shared by the Word merge (com/bridge.py) and split_document (ops/dataio.py)."""

from __future__ import annotations

#: What a paragraph may hold and still be an EMPTY paragraph (no text, no
#: break, no picture, no field): the join paragraph Word leaves behind.
_EMPTY_OK = {"pPr", "bookmarkStart", "bookmarkEnd", "proofErr", "permStart", "permEnd"}
_RUN_EMPTY_OK = {"rPr", "lastRenderedPageBreak"}


def _local(el) -> str:
    from lxml import etree as _et

    return _et.QName(el).localname


def _is_page_break(el) -> bool:
    from ..core.package import qn

    return _local(el) == "br" and el.get(qn("w:type")) == "page"


def is_empty_paragraph(p) -> bool:
    """No text, break, picture, field or anything else that shows."""
    for child in p:
        name = _local(child)
        if name in _EMPTY_OK:
            continue
        if name == "r" and all(_local(c) in _RUN_EMPTY_OK for c in child):
            continue
        return False
    return True


def strip_leading_page_breaks(p) -> int:
    """Remove page breaks that come before any other content in paragraph p
    (a run holding only the break goes with it). Returns how many."""
    removed = 0
    for run in [c for c in p if _local(c) == "r"]:
        content = [c for c in run if _local(c) not in _RUN_EMPTY_OK]
        if not content:
            continue
        for c in content:
            if _is_page_break(c):
                run.remove(c)
                removed += 1
            else:
                return removed
        if not [c for c in run if _local(c) not in _RUN_EMPTY_OK]:
            p.remove(run)
    return removed


def strip_trailing_page_breaks(p) -> int:
    """Remove page breaks that come after all other content in paragraph p.
    Returns how many."""
    removed = 0
    for run in reversed([c for c in p if _local(c) == "r"]):
        content = [c for c in run if _local(c) not in _RUN_EMPTY_OK]
        if not content:
            continue
        for c in reversed(content):
            if _is_page_break(c):
                run.remove(c)
                removed += 1
            else:
                return removed
        if not [c for c in run if _local(c) not in _RUN_EMPTY_OK]:
            p.remove(run)
    return removed


def section_start(sp) -> str:
    from ..core.package import qn

    t = sp.find(qn("w:type"))
    return t.get(qn("w:val"), "nextPage") if t is not None else "nextPage"


def set_section_start(sp, value: str) -> None:
    from lxml import etree as _et

    from ..core.package import qn
    from .furniture import _after_refs_index

    t = sp.find(qn("w:type"))
    if t is None:
        t = _et.Element(qn("w:type"))
        sp.insert(_after_refs_index(sp), t)
    t.set(qn("w:val"), value)
