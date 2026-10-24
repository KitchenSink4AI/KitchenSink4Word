"""One paragraph as an agent reads it.

The view used to render images, charts and equations as empty paragraphs
(an agent could delete a chart as an "empty" one), linked text was
indistinguishable from plain text, and a comment marker inside a tracked
insertion was lost. render_paragraph() walks a w:p once, in document order:

- text runs as text (tabs, breaks, note references as read.run_text does);
- a picture as [image: alt text], a chart as [chart: bar], an equation as
  [equation: linear text], a text box as [text box];
- a hyperlink as [text](target) (an internal one as [text](#bookmark));
- with marks=True (detail="full"): {++inserted++}, {--deleted--} and [cN]
  comment markers, also inside a tracked insertion.

structured_diff uses the same rendering (marks=False), so an object-only
paragraph is a visible insertion there too.
"""

from __future__ import annotations

from lxml import etree

from ..core.package import DocxPackage, qn
from . import read as _rd

_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"


class _Rels:
    """document.xml.rels, read once per render pass."""

    def __init__(self, pkg: DocxPackage | None):
        self.pkg = pkg
        self._map: dict[str, str] | None = None

    def target(self, rid: str | None) -> str | None:
        if self.pkg is None or not rid:
            return None
        if self._map is None:
            self._map = {}
            name = "word/_rels/document.xml.rels"
            if self.pkg.has_part(name):
                for rel in self.pkg.root(name):
                    self._map[rel.get("Id")] = rel.get("Target")
        return self._map.get(rid)


def _chart_kind(pkg: DocxPackage | None, rels: _Rels, chart_el) -> str:
    target = rels.target(chart_el.get(f"{{{_R}}}id"))
    if not target or pkg is None:
        return "chart"
    part = pkg.target_part("word/document.xml", target)
    if part is None:
        return "chart"
    plot = pkg.root(part).find(f".//{{{_C}}}plotArea")
    if plot is not None:
        for child in plot:
            local = etree.QName(child).localname
            if local.endswith("Chart"):
                return local[:-5].lower()
    return "chart"


def _drawing_label(pkg, rels, drawing) -> str:
    chart = drawing.find(f".//{{{_C}}}chart")
    if chart is not None:
        return f"[chart: {_chart_kind(pkg, rels, chart)}]"
    if drawing.find(f".//{{{_WPS}}}txbx") is not None:
        return "[text box]"
    doc_pr = drawing.find(f".//{{{_WP}}}docPr")
    alt = (doc_pr.get("descr") or doc_pr.get("title") or "").strip() if doc_pr is not None \
        else ""
    return f"[image: {alt}]" if alt else "[image]"


def _math_label(el) -> str:
    text = "".join(t.text or "" for t in el.iter(f"{{{_M}}}t")).strip()
    return f"[equation: {text}]" if text else "[equation]"


def render_paragraph(p: etree._Element, pkg: DocxPackage | None = None, *,
                     marks: bool = False, rels: _Rels | None = None) -> str:
    rels = rels or _Rels(pkg)
    parts: list[str] = []
    # per open field: past its separate yet. Between a field's begin and its
    # separate there is its code, and the only text there is the stored
    # result of a field nested in the instructions, which Word does not show
    # (the same reading read.shown_runs gives get_text).
    fields: list[bool] = []

    def runs(el, deleted=False) -> str:
        out: list[str] = []
        walk(el, out, deleted)
        return "".join(out)

    def walk(el, out: list[str], deleted: bool = False) -> None:
        for child in el:
            if not isinstance(child.tag, str):
                continue
            ns = etree.QName(child).namespace
            tag = etree.QName(child).localname
            if ns == _M and tag in ("oMath", "oMathPara"):
                out.append(_math_label(child))
            elif tag == "r" and ns == etree.QName(p).namespace:
                chars = child.findall(_rd._FLD_CHAR)
                if not chars:
                    if not all(fields):
                        continue
                for fc in chars:
                    kind = fc.get(_rd._FLD_TYPE)
                    if kind == "begin":
                        fields.append(False)
                    elif kind == "separate" and fields:
                        fields[-1] = True
                    elif kind == "end" and fields:
                        fields.pop()
                drawing = child.find(qn("w:drawing"))
                if drawing is None:
                    alt = child.find(f"{{{_MC}}}AlternateContent")
                    if alt is not None:
                        drawing = alt.find(f".//{qn('w:drawing')}")
                if drawing is not None:
                    out.append(_drawing_label(pkg, rels, drawing))
                if child.find(qn("w:pict")) is not None:
                    out.append("[image]")
                out.append(_rd.run_text(child, include_deleted=deleted))
                ruby = child.find(qn("w:ruby"))
                if ruby is not None:
                    # a phonetic guide: the base text is what the line reads
                    base = ruby.find(qn("w:rubyBase"))
                    if base is not None:
                        out.append(runs(base, deleted))
            elif tag == "hyperlink":
                text = runs(child, deleted)
                target = rels.target(child.get(f"{{{_R}}}id"))
                anchor = child.get(qn("w:anchor"))
                if target:
                    out.append(f"[{text}]({target})")
                elif anchor:
                    out.append(f"[{text}](#{anchor})")
                else:
                    out.append(text)
            elif tag in ("ins", "moveTo"):
                text = runs(child)
                if marks and text:
                    out.append("{++" + text + "++}")
                else:
                    out.append(text)
            elif tag in ("del", "moveFrom"):
                # walked without marks too: a field can begin or end in it
                text = runs(child, deleted=True)
                if marks and text:
                    out.append("{--" + text + "--}")
            elif tag == "commentRangeEnd":
                if marks:
                    out.append(f"[c{child.get(qn('w:id'))}]")
            elif tag in ("smartTag", "sdt", "sdtContent", "fldSimple", "customXml",
                         "dir", "bdo"):
                # dir and bdo: a bidirectional embedding or override, whose
                # runs read in place
                walk(child, out, deleted)
    walk(p, parts)
    return "".join(parts)


def has_object(p: etree._Element) -> bool:
    return (p.find(f".//{qn('w:drawing')}") is not None
            or p.find(f".//{{{_M}}}oMath") is not None
            or p.find(f".//{qn('w:pict')}") is not None)


def is_toc_block(el: etree._Element) -> bool:
    """A body-level w:sdt holding a table of contents."""
    if etree.QName(el).localname != "sdt":
        return False
    gallery = el.find(f"{qn('w:sdtPr')}//{qn('w:docPartGallery')}")
    if gallery is not None and "contents" in (gallery.get(qn("w:val")) or "").lower():
        return True
    return any((t.text or "").strip().upper().startswith("TOC")
               for t in el.iter(qn("w:instrText")))
