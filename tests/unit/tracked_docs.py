"""Documents with hand-written paragraph markup for the tracked-change tests
(the insertions, deletions, moves and links earlier reviews leave behind),
and readers for each view of a result: as it stands, with every revision
accepted, and with every revision rejected."""

from __future__ import annotations

import shutil
from pathlib import Path

from lxml import etree

from word_mcp import server as srv
from word_mcp.core.package import DocxPackage, qn
from word_mcp.ops import _runmap

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_NS = (f'xmlns:w="{W}" '
       'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')


def make(path: Path, *paragraphs: str) -> str:
    """A document whose body is the given paragraphs, each the inner markup
    of one w:p."""
    srv.create_document(str(path))
    pkg = DocxPackage(str(path))
    body = pkg.body()
    sect = body.find(qn("w:sectPr"))
    for child in list(body):
        if child is not sect:
            body.remove(child)
    for inner in paragraphs:
        p = etree.fromstring(f"<w:p {_NS}>{inner}</w:p>")
        if sect is not None:
            sect.addprevious(p)
        else:
            body.append(p)
    pkg.mark_dirty()
    pkg.save(do_backup=False)
    return str(path)


def ins(text: str, author: str, rid: int = 900) -> str:
    return (f'<w:ins w:id="{rid}" w:author="{author}" w:date="2026-10-01T10:00:00Z">'
            f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:ins>')


def run(text: str, rpr: str = "") -> str:
    return f'<w:r>{rpr}<w:t xml:space="preserve">{text}</w:t></w:r>'


def paragraph(path, index: int = 0) -> etree._Element:
    return DocxPackage(str(path)).body().findall(qn("w:p"))[index]


def shown(path, index: int = 0) -> str:
    return _runmap.build_map(paragraph(path, index))[0]


def _resolved(path, action: str, index: int, author: str | None) -> str:
    copy = Path(str(path) + f".{action}.docx")
    shutil.copyfile(path, copy)
    srv.resolve_revisions(str(copy), action, author=author, backup=False)
    return shown(copy, index)


def accepted(path, index: int = 0, author: str | None = None) -> str:
    return _resolved(path, "accept", index, author)


def rejected(path, index: int = 0, author: str | None = None) -> str:
    return _resolved(path, "reject", index, author)


def marks(path, index: int = 0) -> list[tuple[str, str, str, str]]:
    """Every w:ins and w:del in the paragraph, in document order:
    (kind, author, the text directly inside it, the kind of its parent)."""
    out = []
    for el in paragraph(path, index).iter(qn("w:ins"), qn("w:del")):
        parent = el.getparent()
        if etree.QName(parent).localname == "rPr":
            continue  # a paragraph-mark revision
        text = "".join(t.text or "" for r in el.findall(qn("w:r"))
                       for t in r if etree.QName(t).localname in ("t", "delText"))
        out.append((etree.QName(el).localname, el.get(qn("w:author")), text,
                    etree.QName(parent).localname))
    return out


def revision_ids(path) -> list[str]:
    root = DocxPackage(str(path)).root()
    return [el.get(qn("w:id")) for tag in ("w:ins", "w:del", "w:moveFrom", "w:moveTo",
                                           "w:rPrChange")
            for el in root.iter(qn(tag))]


def healthy(path) -> None:
    """The product's own checks pass, and no revision id repeats."""
    assert srv.validate(str(path))["passed"], srv.validate(str(path))
    ids = revision_ids(path)
    assert len(ids) == len(set(ids)), ids
