"""Read layer: extraction of text, structure, tables, notes, comments, revisions.

All functions take a DocxPackage and return plain dict/list structures ready to
be serialized by the MCP layer. Indices returned here (paragraph index, table
index) are the stable addressing scheme the edit layers accept as targets:
body-level paragraphs and tables are numbered in document order, separately.
"""

from __future__ import annotations

import re

from lxml import etree

from ..core.package import NSMAP, DocxPackage, qn

# ---------------------------------------------------------------- text helpers

_HEADING_STYLES = {f"Heading{i}": i for i in range(1, 10)}
_HEADING_STYLES.update({f"heading {i}": i for i in range(1, 10)})


class _StyleOutline(dict):
    """styleId -> heading level from w:outlineLvl (see _style_outline_map),
    carrying `headings`: styleId -> level of the document's built-in Heading
    styles, found by name (localized Word writes "berschrift1" or
    "1" as the ID of "heading 1"). A plain dict passed instead falls back
    to the canonical IDs."""

    headings: dict[str, int] = _HEADING_STYLES


def _outline_val(lvl: etree._Element, where: str) -> int:
    """w:outlineLvl's value as a number; a value that is not one (
    "banana", empty, missing) is refused with the place it sits, never an
    engine error."""
    raw = lvl.get(qn("w:val"))
    try:
        return int(raw)
    except (TypeError, ValueError):
        from ..core.errors import DocumentCorrupt

        raise DocumentCorrupt(
            f"{where} has the outline level {raw!r}, which is not a whole number (Word "
            "writes 0 to 9), so the document's headings cannot be read. Nothing was "
            "changed. Correct the value, or open the file in Word and save it again, then "
            "retry.") from None


# ------------------------------------------------- numbers in a table's markup


_WRAP_CONTENT, _CXML_TAG = qn("w:sdtContent"), qn("w:customXml")
_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_MC_CHOICE, _MC_FALLBACK = f"{{{_MC_NS}}}Choice", f"{{{_MC_NS}}}Fallback"
_MC_ALT = f"{{{_MC_NS}}}AlternateContent"


def table_place(tbl: etree._Element | None) -> str:
    """How an answer names a table: "Table N" for a body-level table (its
    index among them, as get_table counts), else where it sits."""
    parent = tbl.getparent() if tbl is not None else None
    # A table in the body, or in a content control, custom XML markup or the
    # branch of an alternate-content block that holds body blocks, is
    # numbered in document order (see flow_items).
    body = next((a for a in tbl.iterancestors(qn("w:body"))), None) if tbl is not None else None
    if body is not None and (parent is body or parent.tag in (_WRAP_CONTENT, _CXML_TAG, _MC_CHOICE, _MC_FALLBACK)):
        from ._flow import blocks

        tables = [el for el, _w in blocks(body, (qn("w:tbl"),))]
        if tbl in tables:
            return f"Table {tables.index(tbl)}"
    if parent is not None and parent.tag == qn("w:tc"):
        return "A table inside a table cell"
    return "A table outside the body text (in a header, footer or note)"


def _refuse_number(where: str, what: str, raw: object, wanted: str) -> None:
    from ..core.errors import DocumentCorrupt

    raise DocumentCorrupt(
        f"{where} has {what} {raw!r}, which is not {wanted}, so the table cannot be read. "
        "Nothing was changed. Correct the value, or open the file in Word and save it "
        "again, then retry.") from None


def _whole(raw: object, least: int) -> int | None:
    try:
        value = int(raw)  # " 2 " and "+2" read as before
    except (TypeError, ValueError):
        return None
    return value if value >= least else None


def grid_span(tcpr: etree._Element | None, where: str) -> int:
    """A cell's w:gridSpan: the grid columns it covers (1 when absent or
    given no value). One that is not a whole number of at least 1 is
    refused with the place it sits, never an engine error."""
    gs = tcpr.find(qn("w:gridSpan")) if tcpr is not None else None
    raw = gs.get(qn("w:val")) if gs is not None else None
    if raw is None:
        return 1
    value = _whole(raw, 1)
    if value is None:
        _refuse_number(where, "a cell whose column span is", raw,
                       "a whole number of columns (Word writes 1 or more)")
    return value


def grid_skip(el: etree._Element | None, where: str) -> int:
    """A row's w:gridBefore or w:gridAfter: grid columns it skips (0 when
    absent)."""
    raw = el.get(qn("w:val")) if el is not None else None
    if raw is None:
        return 0
    value = _whole(raw, 0)
    if value is None:
        _refuse_number(where, "a row that skips", raw,
                       "a whole number of grid columns (Word writes 0 or more)")
    return value


#: Twips per unit of a measure written with its unit (ECMA-376 allows
#: "2.5cm" or "1in" where Word itself writes whole twips).
_TWIPS_PER = {"mm": 1440 / 25.4, "cm": 1440 / 2.54, "in": 1440.0, "pt": 20.0,
              "pc": 240.0, "pi": 240.0}
_MEASURE = re.compile(r"\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))\s*(mm|cm|in|pt|pc|pi)\s*")


def twips(raw: object, where: str) -> int:
    """A width in twips: a whole number, or a measure with its unit (read
    and converted); 0 when absent. Anything else is refused with the place
    it sits."""
    if raw is None:
        return 0
    try:
        return int(raw)
    except (TypeError, ValueError):
        pass
    m = _MEASURE.fullmatch(raw) if isinstance(raw, str) else None
    if m is None:
        _refuse_number(where, "a column width of", raw,
                       "a whole number of twips or a measure with its unit (such as 2.5cm)")
    return round(float(m.group(1)) * _TWIPS_PER[m.group(2)])


#: Characters Word displays as a space when they sit inside w:t.
#: Word's own elements: "{namespace}" of WordprocessingML, before the local name.
_W_PREFIX = "{" + NSMAP["w"] + "}"
_SHOWN_AS_SPACE = {10: " ", 13: " "}


def _run_children(r: etree._Element):
    """The elements a run shows, in order: its children, with an
    mc:AlternateContent in the run read through the one branch a current
    reader shows (the first Choice whose Requires it understands, else the
    Fallback), as Word shows it; one inside the branch of another is read the
    same way, at every level."""
    for child in r:
        if child.tag == _MC_ALT:
            from ._flow import chosen_branch

            branch = chosen_branch(child)
            if branch is not None:
                yield from _run_children(branch)
        else:
            yield child


def run_text(r: etree._Element, *, include_deleted: bool = False) -> str:
    """Text of one w:r, honoring tabs and breaks. Deleted text excluded by default."""
    parts: list[str] = []
    for child in _run_children(r):
        if not isinstance(child.tag, str) or not child.tag.startswith(_W_PREFIX):
            continue  # another namespace's lookalike (x:t, x:br) is not Word's text
        tag = child.tag[len(_W_PREFIX):]
        if tag == "t":
            # a literal line break inside w:t displays as a space.
            parts.append((child.text or "").translate(_SHOWN_AS_SPACE))
        elif tag == "delText" and include_deleted:
            parts.append((child.text or "").translate(_SHOWN_AS_SPACE))
        elif tag == "tab":
            parts.append("\t")
        elif tag == "br":
            # Page/column breaks are layout, not text.
            if child.get(qn("w:type")) not in ("page", "column"):
                parts.append("\n")
        elif tag == "cr":
            parts.append("\n")
        elif tag == "noBreakHyphen":
            parts.append("-")
        elif tag == "footnoteReference":
            parts.append(f"[fn:{child.get(qn('w:id'))}]")
        elif tag == "endnoteReference":
            parts.append(f"[en:{child.get(qn('w:id'))}]")
    return "".join(parts)


def paragraph_text(p: etree._Element, *, include_deleted: bool = False) -> str:
    """Full visible text of a w:p, descending into w:ins/hyperlinks/smartTags.
    Text-box content is excluded — it is a separate story that Word stores
    TWICE (mc:Choice + mc:Fallback), so counting it here doubles it; use
    ops/textboxes.py for box text."""
    parts: list[str] = []
    for r in shown_runs(p):
        # A run inside w:del or w:moveFrom is gone from the final text. A
        # moved-from run keeps its words in w:t (only w:del uses w:delText),
        # so without this a moved sentence read twice: at its old place and
        # at its new one (w:moveTo).
        if not include_deleted and _in_removed(r, p):
            continue
        parts.append(run_text(r, include_deleted=include_deleted))
    return "".join(parts)


_FLD_CHAR, _FLD_TYPE = qn("w:fldChar"), qn("w:fldCharType")
_MC_IGNORABLE = f"{{{_MC_NS}}}Ignorable"
_W_NS = NSMAP["w"]


def ignorable_namespaces(el: etree._Element) -> set[str]:
    """The namespaces the document lists in mc:Ignorable at el or above it:
    a reader that does not understand one skips its elements, with
    everything inside them, and Word skips these."""
    out: set[str] = set()
    node: etree._Element | None = el
    while node is not None:
        listed = node.get(_MC_IGNORABLE)
        if listed:
            for prefix in listed.split():
                uri = node.nsmap.get(prefix)
                if uri:
                    out.add(uri)
        node = node.getparent()
    return out


def _in_ignorable(el: etree._Element, stop: etree._Element) -> bool:
    """Inside an element of an ignorable namespace, below stop. The
    namespaces an element may skip are the ones listed in mc:Ignorable on
    itself or on any element above it (the root, the paragraph, or a wrapper
    below the paragraph that declares its own), so each element is judged by
    its own scope."""
    for anc in el.iterancestors():
        if anc is stop:
            break
        ns = etree.QName(anc).namespace if isinstance(anc.tag, str) else None
        if ns is None or ns == _W_NS or ns == _MC_NS:
            continue
        if ns in ignorable_namespaces(anc):
            return True
    return False


def shown_runs(p: etree._Element):
    """The runs of a paragraph whose text Word can show, in order: runs in a
    text box (a story of its own) are left out, and so are the runs inside a
    field's code, between its begin and its separate. There the only text is
    the stored result of a field nested in the instructions, such as the REF
    in { IF { REF Budget } > 1000 "Over plan" "Under plan" }, which Word does
    not show. A field nested in another field's result is shown. A field
    begun in an earlier paragraph is not tracked here."""
    from ._runmap import _in_textbox

    fields: list[bool] = []          # per open field: past its separate yet
    for r in p.iter(qn("w:r")):
        if _in_textbox(r, p) or _in_ignorable(r, p):
            continue
        chars = r.findall(_FLD_CHAR)
        if not chars:
            if all(fields):
                yield r
            continue
        for fc in chars:
            kind = fc.get(_FLD_TYPE)
            if kind == "begin":
                fields.append(False)
            elif kind == "separate" and fields:
                fields[-1] = True
            elif kind == "end" and fields:
                fields.pop()
        yield r


def _in_removed(el: etree._Element, stop: etree._Element) -> bool:
    """Inside a tracked deletion or the old place of a tracked move, below stop."""
    parent = el.getparent()
    while parent is not None and parent is not stop:
        if parent.tag == _DEL or (parent.tag == _MOVE_FROM and not ignored_move_from(parent)):
            return True
        parent = parent.getparent()
    return False


_DEL, _MOVE_FROM, _MOVE_TO = qn("w:del"), qn("w:moveFrom"), qn("w:moveTo")


def ignored_move_from(el: etree._Element) -> bool:
    """A w:moveFrom inside a w:moveTo, which Word ignores: it counts one
    revision (the move-to), shows the text, keeps it on Accept All and drops
    it on Reject All (measured in Word). A round trip through another editor
    writes this shape for text added and then removed. Such text is
    moved-in text, never text moved away."""
    return el.tag == _MOVE_FROM and any(a.tag == _MOVE_TO for a in el.iterancestors())


def _style_id(p: etree._Element) -> str | None:
    pstyle = p.find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
    return pstyle.get(qn("w:val")) if pstyle is not None else None


def default_paragraph_style(pkg: DocxPackage) -> str:
    """The document's default paragraph style id (the style Word applies to
    paragraphs with no explicit pStyle) — the w:default paragraph style in
    styles.xml, 'Normal' when none is marked."""
    if pkg.has_part("word/styles.xml"):
        for style in pkg.root("word/styles.xml").findall(qn("w:style")):
            if (
                style.get(qn("w:default")) in ("1", "true")
                and style.get(qn("w:type")) == "paragraph"
            ):
                sid = style.get(qn("w:styleId"))
                if sid:
                    return sid
    return "Normal"


def _outline_level_detected(
    p: etree._Element, style_outline: dict[str, int]
) -> tuple[int | None, str | None]:
    """(heading level 1-9 | None, how it was detected).

    Detection order mirrors Word's effective-value resolution:
    1. direct w:outlineLvl in the paragraph's own pPr ("outline_level") —
       OOXML val 0-8 maps to level 1-9; val 9 is the EXPLICIT body-text
       value and OVERRIDES any style-supplied level (returns None);
    2. a built-in Heading style ("heading_style");
    3. w:outlineLvl carried by the paragraph's style or inherited through
       its basedOn chain ("outline_level") — the academic-template pattern
       (e.g. Normal-styled/Normal-based paragraphs with outlineLvl
       overrides), which Word's own navigation pane honors.
    """
    lvl = p.find(f"{qn('w:pPr')}/{qn('w:outlineLvl')}")
    if lvl is not None:
        snippet = paragraph_text(p)[:40]
        val = _outline_val(lvl, f"The paragraph starting {snippet!r}")
        if 0 <= val <= 8:
            return val + 1, "outline_level"
        return None, None  # val 9 = explicit body text
    sid = _style_id(p)
    if sid:
        headings = getattr(style_outline, "headings", _HEADING_STYLES)
        if sid in headings:
            return headings[sid], "heading_style"
        if sid in style_outline:
            return style_outline[sid], "outline_level"
    return None, None


def _outline_level(p: etree._Element, style_outline: dict[str, int]) -> int | None:
    """Heading level 1-9, from direct outlineLvl, style name, or style's outlineLvl."""
    return _outline_level_detected(p, style_outline)[0]


def _style_outline_map(pkg: DocxPackage) -> dict[str, int]:
    """styleId -> heading level (1-9), from styles.xml outlineLvl definitions,
    resolved through each style's basedOn chain (a style whose ancestor
    carries outlineLvl inherits it, exactly as Word resolves the effective
    value). outlineLvl val 9 (explicit body text) yields no entry."""
    if not pkg.has_part("word/styles.xml"):
        return _StyleOutline()
    direct: dict[str, int] = {}
    based_on: dict[str, str] = {}
    for style in pkg.root("word/styles.xml").findall(qn("w:style")):
        if style.get(qn("w:type")) not in (None, "paragraph"):
            continue
        sid = style.get(qn("w:styleId"))
        if not sid:
            continue
        lvl = style.find(f"{qn('w:pPr')}/{qn('w:outlineLvl')}")
        if lvl is not None:
            direct[sid] = _outline_val(lvl, f"The style {sid!r} in word/styles.xml")
        base = style.find(qn("w:basedOn"))
        if base is not None and base.get(qn("w:val")):
            based_on[sid] = base.get(qn("w:val"))
    out: dict[str, int] = {}
    for sid in set(direct) | set(based_on):
        cur: str | None = sid
        seen: set[str] = set()
        while cur is not None and cur not in seen:
            seen.add(cur)
            if cur in direct:
                if 0 <= direct[cur] <= 8:
                    out[sid] = direct[cur] + 1
                break  # val 9 = explicit body text: stops inheritance too
            cur = based_on.get(cur)
    from .styleident import heading_ids

    res = _StyleOutline(out)
    res.headings = heading_ids(pkg)
    return res


def body_items(pkg: DocxPackage) -> list[tuple[str, int, etree._Element]]:
    """Document-order list of ('paragraph'|'table', type-scoped index, element)
    for the blocks that are direct children of the body. A table's index is
    its place among ALL the tables Word shows, so it skips the numbers of
    tables inside block-level content controls (wrapped_tables lists those)."""
    items: list[tuple[str, int, etree._Element]] = []
    p_idx = t_idx = 0
    w_p, w_tbl = qn("w:p"), qn("w:tbl")
    from . import _flow

    for child in pkg.body():
        # Word's own paragraphs and tables only: an element of a namespace
        # the document declares ignorable (x:p, x:tbl) is not one, and
        # counting it shifted every paragraph number after it.
        if child.tag == w_p:
            items.append(("paragraph", p_idx, child))
            p_idx += 1
        elif child.tag == w_tbl:
            items.append(("table", t_idx, child))
            t_idx += 1
        else:
            # Tables count in document order, those Word shows inside a
            # block-level content control, custom XML markup or a compatibility
            # branch among them (Word's Tables collection numbers them so).
            # They are not listed here, only counted: wrapped_tables has them.
            content = _flow.inner(child)
            if content is not None:
                t_idx += sum(1 for _t in _flow.blocks(content, (w_tbl,)))
    return items


def flow_items(pkg: DocxPackage) -> list[tuple[str, int | None, etree._Element, str | None]]:
    """Every block Word shows in the body, in document order: (kind, index,
    element, wrapper). Body-level paragraphs and tables carry the index
    body_items gives them (the number edits address); a paragraph inside a
    block-level content control, custom XML markup or the branch of an
    mc:AlternateContent a current reader shows carries None, a table there
    carries its number among all the tables (wrapped_tables), and wrapper
    names what holds it ("content_control", "custom_xml" or
    "alternate_content"; see ops/_flow.py)."""
    from . import _flow

    items: list[tuple[str, int | None, etree._Element, str | None]] = []
    p_idx = t_idx = 0
    for el, wrapper in _flow.blocks(pkg.body()):
        kind = "paragraph" if el.tag == _P else "table"
        if wrapper is not None:
            if kind == "table":
                items.append((kind, t_idx, el, _flow.KIND[wrapper.tag]))
                t_idx += 1
            else:
                items.append((kind, None, el, _flow.KIND[wrapper.tag]))
        elif kind == "paragraph":
            items.append((kind, p_idx, el, None))
            p_idx += 1
        else:
            items.append((kind, t_idx, el, None))
            t_idx += 1
    return items


_P = qn("w:p")


# ---------------------------------------------------------------- top-level API


def embedded_fonts(pkg: DocxPackage) -> list[str]:
    """Fonts whose data is embedded in the package (fontTable entries with
    an embedRegular/Bold/Italic/BoldItalic relationship)."""
    if not pkg.has_part("word/fontTable.xml"):
        return []
    out = []
    for font in pkg.root("word/fontTable.xml").findall(qn("w:font")):
        if any(font.find(qn(f"w:{tag}")) is not None for tag in
               ("embedRegular", "embedBold", "embedItalic", "embedBoldItalic")):
            out.append(font.get(qn("w:name")) or "")
    return out


def get_document_info(pkg: DocxPackage) -> dict:
    paragraphs = 0
    for kind, _, _ in body_items(pkg):
        if kind == "paragraph":
            paragraphs += 1
    # every table Word shows, those inside a block-level content control too
    tables = sum(1 for kind, _, _, _ in flow_items(pkg) if kind == "table")
    root = pkg.root()
    info = {
        "path": str(pkg.path),
        "paragraphs": paragraphs,
        "tables": tables,
        # a tracked page-setup change keeps the old setup as a w:sectPr
        # inside w:sectPrChange; that one is not a section. The last section
        # is there whether or not the body ends with its w:sectPr (Word
        # counts one section in a bare package).
        "sections": sum(1 for s in root.iter(qn("w:sectPr"))
                        if s.getparent().tag == qn("w:pPr")) + 1,
        "footnotes": len(list_footnotes(pkg)),
        "endnotes": len(list_endnotes(pkg)),
        "comments": len(get_comments(pkg)),
        "revisions": revision_summary(pkg)["total"],
        "images": len(root.findall(f".//{qn('a:blip')}")),
        "parts": [pkg.own_name(n) for n in pkg.part_names()],
    }
    # the counts above are the body's; pictures and tables in the
    # headers, footers and notes are counted beside them (a letterhead's
    # logo used to report images: 0).
    from .stories import story_parts

    hf = story_parts(pkg, notes=False)
    notes = [p for p in story_parts(pkg) if p not in hf]
    for prefix, parts in (("header_footer", hf), ("note", notes)):
        n_img = sum(len(pkg.root(p).findall(f".//{qn('a:blip')}")) for p in parts)
        n_tbl = sum(len(pkg.root(p).findall(f".//{qn('w:tbl')}")) for p in parts)
        if n_img:
            info[f"{prefix}_images"] = n_img
        if n_tbl:
            info[f"{prefix}_tables"] = n_tbl
    # Word's font-embedding switch, and the fonts already embedded.
    info["track_revisions"] = False
    if pkg.has_part("word/settings.xml"):
        from .docsettings import on_off

        settings = pkg.root("word/settings.xml")
        # Word's Track Changes switch (the live route reports it too).
        info["track_revisions"] = on_off(settings, "trackRevisions")
        if on_off(settings, "embedTrueTypeFonts"):
            info["embed_fonts"] = True
            info["embed_fonts_subset"] = on_off(settings, "saveSubsetFonts")
    embedded = embedded_fonts(pkg)
    if embedded:
        info["embedded_fonts"] = embedded
    # what kind of Word file the package is, and a warning when its
    # name says otherwise (Word refuses such a file).
    from ..core import doctype as _doctype

    info.update(_doctype.file_type_report(
        {n: pkg.raw_part(n) for n in ("[Content_Types].xml", "_rels/.rels")
         if pkg.has_part(n)}, pkg.path))
    if pkg.has_part("docProps/core.xml"):
        core = pkg.root("docProps/core.xml")
        for tag, key in (
            ("{http://purl.org/dc/elements/1.1/}title", "title"),
            ("{http://purl.org/dc/elements/1.1/}creator", "author"),
            (
                "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}lastModifiedBy",
                "last_modified_by",
            ),
        ):
            el = core.find(tag)
            if el is not None and el.text:
                info[key] = el.text
    # content Word imports when it opens the file (altChunk): where each is.
    from .altchunks import NOTE as _ALT_NOTE, find_alt_chunks

    chunks = find_alt_chunks(pkg)
    if chunks:
        info["alt_chunks"] = chunks
        info["alt_chunks_note"] = _ALT_NOTE
    return info


def _toggle_on(rpr: etree._Element | None, tag: str) -> bool:
    if rpr is None:
        return False
    el = rpr.find(qn(tag))
    if el is None:
        return False
    return el.get(qn("w:val"), "1") not in ("0", "false", "none")


_CAPTION_LEAD = re.compile(
    r"^(table|figure|fig\.|chart|exhibit|map|plate|appendix table)\s+"
    r"[\dIVXivx]+[.:)]?\s+\S",
    re.I,
)


def _style_props(pkg: DocxPackage, style_id: str | None, which: str) -> dict:
    """Merged pPr or rPr of a style's basedOn chain (ancestors first)."""
    if not style_id or not pkg.has_part("word/styles.xml"):
        return {}
    defs: dict[str, etree._Element] = {}
    based: dict[str, str] = {}
    for s in pkg.root("word/styles.xml").findall(qn("w:style")):
        sid = s.get(qn("w:styleId"))
        if not sid:
            continue
        defs[sid] = s
        b = s.find(qn("w:basedOn"))
        if b is not None and b.get(qn("w:val")):
            based[sid] = b.get(qn("w:val"))
    chain: list[str] = []
    cur: str | None = style_id
    seen: set[str] = set()
    while cur and cur in defs and cur not in seen:
        seen.add(cur)
        chain.append(cur)
        cur = based.get(cur)
    out: dict[str, etree._Element] = {}
    for sid in reversed(chain):
        holder = defs[sid].find(qn(f"w:{which}"))
        if holder is None:
            continue
        for child in holder:
            out[etree.QName(child).localname] = child
    return out


def _formatted_heading_level(
    p: etree._Element, pkg: DocxPackage | None = None
) -> tuple[int, str] | None:
    """Heuristic heading level and confidence for a direct-formatted
    paragraph (the academic-template pattern: Normal style plus bold or
    centered runs). Centered bold is level 1 (high), bold level 2
    (medium), italic-only level 3 (medium), centered-only level 1 (low).
    Bold and centering are resolved through the paragraph's STYLE chain as
    well as its direct formatting, and numbered captions ("Table 3. ...")
    are not headings."""
    ppr = p.find(qn("w:pPr"))
    if ppr is not None and ppr.find(qn("w:numPr")) is not None:
        return None  # list item, not a heading
    text = paragraph_text(p).strip()
    if not text or len(text) > 120 or len(text.split()) > 15:
        return None
    if text[-1] in ".,;:":
        # sentence-final punctuation, or a colon lead-in ("Dr. Smith said
        # the following:"), which is body prose
        return None
    if _CAPTION_LEAD.match(text):
        return None  # a numbered caption, not a heading
    runs = [
        r for r in p.iter(qn("w:r"))
        if run_text(r).strip()
    ]
    if not runs:
        return None
    style_id = None
    if ppr is not None:
        ps = ppr.find(qn("w:pStyle"))
        if ps is not None:
            style_id = ps.get(qn("w:val"))
    style_rpr = _style_props(pkg, style_id, "rPr") if pkg is not None else {}
    style_ppr = _style_props(pkg, style_id, "pPr") if pkg is not None else {}

    def toggled(tag: str) -> bool:
        el = style_rpr.get(tag[2:])
        return el is not None and el.get(qn("w:val"), "1") not in (
            "0", "false", "none"
        )

    all_bold = all(
        _toggle_on(r.find(qn("w:rPr")), "w:b") or toggled("w:b")
        for r in runs
    )
    all_italic = all(
        _toggle_on(r.find(qn("w:rPr")), "w:i") or toggled("w:i")
        for r in runs
    )
    centered = False
    jc = ppr.find(qn("w:jc")) if ppr is not None else None
    if jc is None:
        jc = style_ppr.get("jc")
    if jc is not None:
        centered = jc.get(qn("w:val")) == "center"
    if all_bold:
        return (1, "high") if centered else (2, "medium")
    if all_italic:
        return 3, "medium"
    if centered and len(text.split()) <= 12:
        return 1, "low"
    return None


def get_outline(
    pkg: DocxPackage, *, detect_formatted: bool = False
) -> list[dict]:
    """Headings in document order. Detects BOTH heading systems: built-in
    Heading styles AND w:outlineLvl overrides (direct pPr or inherited
    through the style's basedOn chain — the pattern academic templates use
    on Normal-styled paragraphs, which Word's navigation pane honors).
    detected_via per entry: "heading_style" | "outline_level" |
    "formatting_heuristic" (with detect_formatted=True, short bold,
    italic or centered direct-formatted paragraphs join the outline).
    Heuristic entries are CANDIDATES: they carry a confidence (high for
    centered bold, medium for bold or italic, low for centered only) and
    their level is inferred from that formatting, not declared by the
    document."""
    style_outline = _style_outline_map(pkg)
    out = []
    for kind, idx, el in body_items(pkg):
        if kind != "paragraph":
            continue
        level, via = _outline_level_detected(el, style_outline)
        confidence = None
        if level is None and detect_formatted:
            guess = _formatted_heading_level(el, pkg)
            if guess is not None:
                level, confidence = guess
                via = "formatting_heuristic"
        if level is not None:
            text = paragraph_text(el).strip()
            if text:
                entry = {
                    "paragraph_index": idx,
                    "level": level,
                    "text": text,
                    "detected_via": via,
                }
                if confidence is not None:
                    entry["confidence"] = confidence
                out.append(entry)
    return out


def get_outline_report(
    pkg: DocxPackage, *, detect_formatted: bool = False
) -> list | dict:
    """get_outline for the tool surface: same flat list when headings are
    found; when nothing is detected, a dict with an honest note plus flat
    structure counts instead of a bare empty list."""
    out = get_outline(pkg, detect_formatted=detect_formatted)
    from .altchunks import NOTE as _ALT_NOTE, find_alt_chunks

    chunks = find_alt_chunks(pkg)
    if out:
        # Imported content (altChunk) may hold headings Word shows: listed as
        # labeled extras (index and level None), as get_text lists them.
        if chunks:
            out = out + [{"paragraph_index": None, "level": None, "source": "alt_chunk", **c,
                          "note": _ALT_NOTE} for c in chunks]
        return out
    n_paras = n_tables = n_words = 0
    for kind, _idx, el in body_items(pkg):
        if kind == "paragraph":
            n_paras += 1
            n_words += len(paragraph_text(el).split())
        else:
            n_tables += 1
    return {
        "headings": [],
        "note": (
            "0 headings detected via Heading styles or outlineLvl; the "
            "document may use direct formatting (bold/centered Normal "
            "paragraphs) for structure"
            + (
                ""
                if detect_formatted
                else ". Re-run with detect_formatted=true for a heuristic "
                "scan, or use set_paragraph_format's outline_level to tag "
                "the headings durably"
            )
        ),
        "structure": {
            "paragraphs": n_paras,
            "tables": n_tables,
            "approx_words": n_words,
        },
        **({"alt_chunks": chunks, "alt_chunks_note": _ALT_NOTE} if chunks else {}),
    }


def _textbox_entries(pkg: DocxPackage) -> list[dict]:
    """Per-box read entries via ops/textboxes.py, the one sanctioned reader.
    NEVER re-include w:txbxContent in the body walk instead: Word stores each
    modern box twice (mc:Choice + mc:Fallback) and the body walk would smear
    the text into the host paragraph doubled (the v1.5 doubled-text bug)."""
    from .textboxes import _enumerate_boxes

    out = []
    for i, b in enumerate(_enumerate_boxes(pkg)):
        paras = [paragraph_text(p) for p in b["element"].findall(qn("w:p"))]
        out.append(
            {
                "box_index": i,
                "part": b["part"],
                "shape_name": b["shape_name"],
                "anchor_paragraph_index": b["anchor_paragraph_index"],
                "text": "\n".join(paras),
            }
        )
    return out


def get_paragraphs(
    pkg: DocxPackage,
    start: int = 0,
    end: int | None = None,
    *,
    contains: str | None = None,
    include_sdt: bool = True,
    include_textboxes: bool = False,
) -> list[dict]:
    if start < 0:
        from ..core.errors import WordMcpError

        raise WordMcpError("start must be >= 0")
    style_outline = _style_outline_map(pkg)
    default_style = default_paragraph_style(pkg)
    out = []
    # A paragraph inside a block-level content control (a table of contents,
    # a caption list, a bibliography), custom XML markup or a compatibility
    # branch is not body-addressable (index None) but must be READABLE, in
    # its place. Only listed on a whole-document read: a slice request is
    # about body indices, and the live layer behaves the same way.
    whole = start == 0 and end is None
    for kind, idx, el, wrapper in flow_items(pkg):
        if kind != "paragraph":
            continue
        if idx is None:
            if not (include_sdt and whole):
                continue
            text = paragraph_text(el)
            if (contains is not None and contains not in text) or not text.strip():
                continue
            entry = {"index": None, "text": text}
            if wrapper == "content_control":
                entry["in_sdt"] = True
            entry["inside"] = wrapper
            entry["style"] = _style_id(el) or default_style
            out.append(entry)
            continue
        if idx < start or (end is not None and idx >= end):
            continue
        text = paragraph_text(el)
        if contains is not None and contains not in text:
            continue
        entry = {"index": idx, "text": text}
        # Always report the EFFECTIVE style: an absent pStyle means the
        # document's default paragraph style (usually Normal), and omitting
        # it made "explicitly Normal" and "no style info" indistinguishable.
        entry["style"] = _style_id(el) or default_style
        lvl = _outline_level(el, style_outline)
        if lvl is not None:
            entry["heading_level"] = lvl
        out.append(entry)
    # Text-box content: clearly-labeled ADDITIONAL entries (source "textbox",
    # index None) read via ops/textboxes.py. Body paragraph indices are
    # unaffected by this flag; box_index is the address for set_textbox_text.
    if include_textboxes:
        for box in _textbox_entries(pkg):
            text = box["text"]
            if not text.strip():
                continue
            if contains is not None and contains not in text:
                continue
            out.append(
                {
                    "index": None,
                    "source": "textbox",
                    "box_index": box["box_index"],
                    "part": box["part"],
                    "shape_name": box["shape_name"],
                    "anchor_paragraph_index": box["anchor_paragraph_index"],
                    "text": text,
                }
            )
    # altChunks: labeled ADDITIONAL entries (source "alt_chunk",
    # index None, no text) saying where Word imports content this server
    # does not read. A whole-document read lists every one; a slice lists
    # the body chunks that sit before one of its paragraphs.
    from .altchunks import NOTE as _ALT_NOTE, find_alt_chunks

    whole = start == 0 and end is None
    for chunk in find_alt_chunks(pkg):
        if not whole:
            if chunk["where"] != "body":
                continue
            at = chunk.get("before_paragraph")
            if at is None:
                after = chunk.get("after_paragraph")
                at = 0 if after is None else after + 1
            if at < start or (end is not None and at >= end):
                continue
        out.append({"index": None, "source": "alt_chunk", "text": "", **chunk,
                    "note": _ALT_NOTE})
    return out


# -------------------------------------------------------------------- tables


def _cell_info(tc: etree._Element, where: str | None = None) -> dict:
    tcpr = tc.find(qn("w:tcPr"))
    if where is None:
        row = tc.getparent()
        where = table_place(row.getparent() if row is not None else None)
    span = grid_span(tcpr, where)
    vmerge = None
    if tcpr is not None:
        vm = tcpr.find(qn("w:vMerge"))
        if vm is not None:
            vmerge = vm.get(qn("w:val"), "continue")
    from ._flow import cell_paragraphs

    text = "\n".join(paragraph_text(p) for p in cell_paragraphs(tc))
    return {"text": text, "grid_span": span, "vmerge": vmerge}


def wrapped_tables(pkg: DocxPackage) -> list[tuple[int, etree._Element, str]]:
    """(table number, element, wrapper) for each table Word shows inside a
    block-level content control, custom XML markup or the branch of an
    alternate-content block a current reader shows; the number is the one
    body_items counts around it."""
    return [(idx, el, wrapper) for kind, idx, el, wrapper in flow_items(pkg)
            if kind == "table" and wrapper is not None]


def table_element(pkg: DocxPackage, table_index: int) -> etree._Element | None:
    """The table with this number among all the tables Word shows, or None."""
    for kind, idx, el in body_items(pkg):
        if kind == "table" and idx == table_index:
            return el
    for idx, el, _wrapper in wrapped_tables(pkg):
        if idx == table_index:
            return el
    return None


def get_table(pkg: DocxPackage, table_index: int) -> dict:
    el = table_element(pkg, table_index)
    if el is not None:
        return _table_dict(el, table_index)
    from ..core.errors import TargetNotFound

    raise TargetNotFound(f"no table with index {table_index}")


def _table_dict(tbl: etree._Element, index: int) -> dict:
    where = table_place(tbl)
    grid = [
        twips(gc.get(qn("w:w")), where)
        for gc in tbl.findall(f"{qn('w:tblGrid')}/{qn('w:gridCol')}")
    ]
    from ._flow import cells, rows as table_rows

    # rows and cells inside a content control (a repeating section) in
    # their place, as Word shows them
    rows = [[_cell_info(tc, where) for tc in cells(tr)] for tr in table_rows(tbl)]
    has_merges = any(
        c["grid_span"] > 1 or c["vmerge"] is not None for row in rows for c in row
    )
    return {
        "index": index,
        "rows": len(rows),
        "grid_columns": len(grid),
        "grid_widths_twips": grid,
        "has_merges": has_merges,
        "cells": rows,
    }


def compact_table(d: dict) -> dict:
    """The wire shape for a table read.

    A cell is {text, grid_span, vmerge}. On a table with no merges every
    cell carries grid_span 1 and vmerge None, which the payload already
    states once in has_merges, so a 20x6 read spent about 2,200 of its
    2,900 tokens repeating the two defaults 120 times. When has_merges is
    false the rows collapse to lists of plain strings and no fact is lost;
    when it is true every cell keeps the full object. has_merges is always
    present and says which shape came back.

    Internal callers (stats, journalcount, reviewcycle, the table ops) go
    on using _table_dict directly and never see this.
    """
    if d.get("has_merges"):
        return d
    return {**d, "cells": [[c["text"] for c in row] for row in d["cells"]]}


def list_tables(pkg: DocxPackage) -> list[dict]:
    out = []
    # every table Word shows, in document order; one inside a block-level
    # content control, custom XML markup or a compatibility branch says what
    # holds it
    for kind, idx, el, wrapper in flow_items(pkg):
        if kind != "table":
            continue
        d = _table_dict(el, idx)
        preview = [c["text"][:40] for c in d["cells"][0]] if d["cells"] else []
        entry = {
            "index": idx,
            "rows": d["rows"],
            "grid_columns": d["grid_columns"],
            "has_merges": d["has_merges"],
            "header_preview": preview,
        }
        if wrapper is not None:
            entry["inside"] = wrapper
        out.append(entry)
    return out


# ------------------------------------------------------------- notes (read)

_SEPARATOR_TYPES = {"separator", "continuationSeparator", "continuationNotice"}


def _list_notes(pkg: DocxPackage, part: str, tag: str, ref_tag: str) -> list[dict]:
    if not pkg.has_part(part):
        return []
    # Reference order in the body, for position info.
    ref_order = [
        ref.get(qn("w:id"))
        for ref in pkg.root().iter(qn(ref_tag))
        if ref.get(qn("w:id")) is not None
    ]
    out = []
    for note in pkg.root(part).findall(qn(tag)):
        ntype = note.get(qn("w:type"))
        if ntype in _SEPARATOR_TYPES:
            continue
        nid = note.get(qn("w:id"))
        text = "\n".join(
            paragraph_text(p) for p in note.iter(qn("w:p"))
        ).strip()
        pos = ref_order.index(nid) + 1 if nid in ref_order else None
        out.append({"id": nid, "position": pos, "text": text})
    out.sort(key=lambda n: (n["position"] is None, n["position"]))
    return out


def list_footnotes(pkg: DocxPackage) -> list[dict]:
    return _list_notes(
        pkg, "word/footnotes.xml", "w:footnote", "w:footnoteReference"
    )


def list_endnotes(pkg: DocxPackage) -> list[dict]:
    return _list_notes(pkg, "word/endnotes.xml", "w:endnote", "w:endnoteReference")


# ------------------------------------------------------------ comments (read)


def get_comments(pkg: DocxPackage, *, author: str | None = None) -> list[dict]:
    if not pkg.has_part("word/comments.xml"):
        return []
    # Anchored text: map comment id -> text between commentRangeStart/End.
    anchors, deleted_anchors = _comment_anchors(pkg)
    # Threading + resolved state from commentsExtended (matched via paraId of
    # the comment's last paragraph).
    para_meta = _comments_extended(pkg)

    out = []
    for c in pkg.root("word/comments.xml").findall(qn("w:comment")):
        cid = c.get(qn("w:id"))
        entry = {
            "id": cid,
            "author": c.get(qn("w:author"), ""),
            "initials": c.get(qn("w:initials"), ""),
            "date": c.get(qn("w:date"), ""),
            "text": "\n".join(paragraph_text(p) for p in c.findall(qn("w:p"))).strip(),
            "anchored_text": anchors.get(cid, ""),
        }
        # Anchor range fully inside a pending tracked deletion: report the
        # deleted text plus an honest flag instead of a bare empty string.
        if not entry["anchored_text"] and deleted_anchors.get(cid):
            entry["anchored_text"] = deleted_anchors[cid]
            entry["anchor_deleted"] = True
        paras = c.findall(qn("w:p"))
        last_para_id = paras[-1].get(qn("w14:paraId")) if paras else None
        meta = para_meta.get(last_para_id, {})
        entry["resolved"] = meta.get("done", False)
        if meta.get("parent_para_id") is not None:
            entry["reply_to_para_id"] = meta["parent_para_id"]
        entry["para_id"] = last_para_id
        out.append(entry)

    # Convert reply_to_para_id -> reply_to comment id.
    by_para = {e["para_id"]: e["id"] for e in out if e["para_id"]}
    for e in out:
        parent = e.pop("reply_to_para_id", None)
        e["reply_to"] = by_para.get(parent)
        e.pop("para_id", None)
    if author is not None:
        from ..core.authorship import matches

        out = [e for e in out if matches(e["author"], author)]
    return out


def _comment_anchors(
    pkg: DocxPackage,
) -> tuple[dict[str, str], dict[str, str]]:
    """(comment id -> visible text spanned by its commentRangeStart/End,
    comment id -> tracked-DELETED text in that span). The second map lets
    get_comments report an anchor that survives only inside a pending
    tracked deletion instead of returning an empty string."""
    anchors: dict[str, list[str]] = {}
    deleted: dict[str, list[str]] = {}
    open_ids: set[str] = set()
    root = pkg.root()
    for el in root.iter():
        tag = etree.QName(el).localname
        if tag == "commentRangeStart":
            open_ids.add(el.get(qn("w:id")))
            anchors.setdefault(el.get(qn("w:id")), [])
        elif tag == "commentRangeEnd":
            open_ids.discard(el.get(qn("w:id")))
        elif tag == "r" and open_ids:
            text = run_text(el)
            if text:
                for cid in open_ids:
                    anchors[cid].append(text)
            else:
                del_text = run_text(el, include_deleted=True)
                if del_text:
                    for cid in open_ids:
                        deleted.setdefault(cid, []).append(del_text)
    return (
        {cid: "".join(parts) for cid, parts in anchors.items()},
        {cid: "".join(parts) for cid, parts in deleted.items()},
    )


def _comments_extended(pkg: DocxPackage) -> dict[str, dict]:
    """paraId -> {done, parent_para_id} from commentsExtended.xml."""
    part = "word/commentsExtended.xml"
    if not pkg.has_part(part):
        return {}
    w15 = NSMAP["w15"]
    out: dict[str, dict] = {}
    for ex in pkg.root(part).findall(f"{{{w15}}}commentEx"):
        pid = ex.get(f"{{{w15}}}paraId")
        out[pid] = {
            "done": ex.get(f"{{{w15}}}done") == "1",
            "parent_para_id": ex.get(f"{{{w15}}}paraIdParent"),
        }
    return out


# ------------------------------------------------------------ revisions (read)

_REVISION_TAGS = {
    "ins": "insertion",
    "del": "deletion",
    "rPrChange": "format_change_run",
    "pPrChange": "format_change_paragraph",
    "tblPrChange": "format_change_table",
    "sectPrChange": "format_change_section",
    "moveFrom": "move_from",
    "moveTo": "move_to",
    "cellIns": "cell_insertion",
    "cellDel": "cell_deletion",
    # Word tracks these too, and Accept/Reject All resolves them; listing
    # them keeps every count equal to Word's.
    "trPrChange": "format_change_row",
    "tcPrChange": "format_change_cell",
    "tblPrExChange": "format_change_table_exceptions",
    "tblGridChange": "format_change_table_grid",
    "cellMerge": "cell_merge",
    "numberingChange": "numbering_change",
}


def get_tracked_changes(pkg: DocxPackage, *, author: str | None = None) -> list[dict]:
    from ..core.authorship import matches
    from .stories import story_parts

    out = []
    # headers and footers hold tracked changes too; reading only the
    # body and the notes left them out of every count and report.
    parts = ["word/document.xml", *story_parts(pkg)]
    # the help promised a paragraph location;
    # body entries now carry the paragraph index (a table cell says so).
    # The body elements stay referenced while their id()s are looked up.
    _keepalive = [(el, idx) for kind, idx, el in body_items(pkg) if kind == "paragraph"]
    body_idx = {id(el): idx for el, idx in _keepalive}
    for part in parts:
        for el in pkg.root(part).iter():
            local = etree.QName(el).localname
            if local not in _REVISION_TAGS or ignored_move_from(el):
                continue
            rev_author = el.get(qn("w:author"), "")
            if author is not None and not matches(rev_author, author):
                continue
            if local in ("ins", "moveTo"):
                text = "".join(run_text(r) for r in el.iter(qn("w:r")))
            elif local in ("del", "moveFrom"):
                text = "".join(
                    run_text(r, include_deleted=True) for r in el.iter(qn("w:r"))
                )
            else:
                text = ""
            out.append(
                {
                    "type": _REVISION_TAGS[local],
                    "author": rev_author,
                    "date": el.get(qn("w:date"), ""),
                    "text": text,
                    "part": part,
                    **_revision_place(el, part, body_idx),
                }
            )
    del _keepalive
    return out


def _revision_place(el, part: str, body_idx: dict) -> dict:
    if part != "word/document.xml":
        return {}
    node = el
    while node is not None and node.tag != qn("w:p"):
        node = node.getparent()
    if node is None:
        return {}
    idx = body_idx.get(id(node))
    if idx is not None:
        return {"paragraph": idx}
    return {"location": "table cell"} if any(a.tag == qn("w:tc") for a in node.iterancestors()) else {}


def revision_summary(pkg: DocxPackage) -> dict:
    revs = get_tracked_changes(pkg)
    by_author: dict[str, int] = {}
    by_type: dict[str, int] = {}
    for r in revs:
        by_author[r["author"]] = by_author.get(r["author"], 0) + 1
        by_type[r["type"]] = by_type.get(r["type"], 0) + 1
    return {"total": len(revs), "by_author": by_author, "by_type": by_type}


# --------------------------------------------------------------- styles (read)


def _pt(twips: str | None, per_pt: int = 20) -> float | int | None:
    """Twips (or half-points etc.) -> points, integers kept integral."""
    if twips is None:
        return None
    v = int(twips) / per_pt
    return int(v) if v == int(v) else v


def _on_off(el: etree._Element | None) -> bool | None:
    """OOXML on/off element: absent -> None, val absent -> True, else by val."""
    if el is None:
        return None
    val = el.get(qn("w:val"))
    if val is None:
        return True
    return val not in ("0", "false", "none")


_JC_TO_ALIGNMENT = {
    "left": "left", "start": "left", "center": "center",
    "right": "right", "end": "right", "both": "justify",
}


def _style_paragraph_formatting(ppr: etree._Element | None) -> dict:
    """A style's EXPLICIT paragraph formatting, in the exact shape
    define_style's paragraph_formatting parameter accepts (inherited values
    are not synthesized — based_on carries the chain). Line spacing with an
    exact/atLeast rule has no define_style representation and is omitted."""
    if ppr is None:
        return {}
    fmt: dict = {}
    jc = ppr.find(qn("w:jc"))
    if jc is not None:
        alignment = _JC_TO_ALIGNMENT.get(jc.get(qn("w:val")))
        if alignment:
            fmt["alignment"] = alignment
    sp = ppr.find(qn("w:spacing"))
    if sp is not None:
        before = _pt(sp.get(qn("w:before")))
        if before is not None:
            fmt["space_before_pt"] = before
        after = _pt(sp.get(qn("w:after")))
        if after is not None:
            fmt["space_after_pt"] = after
        line = sp.get(qn("w:line"))
        if line is not None and sp.get(qn("w:lineRule"), "auto") == "auto":
            fmt["line_spacing"] = _pt(line, 240)
    ind = ppr.find(qn("w:ind"))
    if ind is not None:
        left = _pt(ind.get(qn("w:left")) or ind.get(qn("w:start")))
        if left is not None:
            fmt["indent_left_pt"] = left
        right = _pt(ind.get(qn("w:right")) or ind.get(qn("w:end")))
        if right is not None:
            fmt["indent_right_pt"] = right
        first = _pt(ind.get(qn("w:firstLine")))
        hanging = _pt(ind.get(qn("w:hanging")))
        if hanging is not None:
            fmt["first_line_indent_pt"] = -hanging
        elif first is not None:
            fmt["first_line_indent_pt"] = first
    for key, tag in (
        ("keep_with_next", "w:keepNext"),
        ("keep_lines_together", "w:keepLines"),
        ("page_break_before", "w:pageBreakBefore"),
        ("widow_control", "w:widowControl"),
    ):
        v = _on_off(ppr.find(qn(tag)))
        if v is not None:
            fmt[key] = v
    return fmt


def theme_fonts(pkg: DocxPackage) -> dict[str, str]:
    """{"major": typeface, "minor": typeface} (Latin) from the theme part,
    for resolving w:asciiTheme / w:hAnsiTheme to the font Word shows."""
    out: dict[str, str] = {}
    part = "word/theme/theme1.xml"
    rels = pkg.find_part("word/_rels/document.xml.rels")
    if rels is not None:
        for rel in pkg.root(rels):
            if (rel.get("Type") or "").endswith("/theme") and rel.get("Target"):
                part = pkg.target_part("word/document.xml", rel.get("Target"))
    if part is None or not pkg.has_part(part):
        return out
    a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    root = pkg.root(part)
    for kind in ("major", "minor"):
        latin = root.find(f".//{{{a}}}{kind}Font/{{{a}}}latin")
        if latin is not None and latin.get("typeface"):
            out[kind] = latin.get("typeface")
    return out


def _style_character_formatting(rpr: etree._Element | None,
                                themes: dict[str, str] | None = None) -> dict:
    """A style's run formatting, in the exact shape define_style's
    character_formatting parameter accepts. font is the font Word shows: a
    theme font attribute wins over a named one there, so it is
    resolved through the theme when one is set; theme colours keep their
    stored value."""
    if rpr is None:
        return {}
    fmt: dict = {}
    for key, tag in (
        ("bold", "w:b"), ("italic", "w:i"), ("strike", "w:strike"),
        ("small_caps", "w:smallCaps"), ("all_caps", "w:caps"),
        ("hidden", "w:vanish"), ("double_strike", "w:dstrike"),
    ):
        v = _on_off(rpr.find(qn(tag)))
        if v is not None:
            fmt[key] = v
    u = rpr.find(qn("w:u"))
    if u is not None:
        fmt["underline"] = u.get(qn("w:val")) != "none"
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is not None:
        name = rfonts.get(qn("w:ascii"))
        theme = rfonts.get(qn("w:asciiTheme"))
        if theme:
            resolved = (themes or {}).get("major" if theme.startswith("major") else "minor")
            if resolved:
                fmt["font"] = resolved
        elif name:
            fmt["font"] = name
    sz = rpr.find(qn("w:sz"))
    if sz is not None and sz.get(qn("w:val")):
        fmt["size_pt"] = _pt(sz.get(qn("w:val")), 2)
    color = rpr.find(qn("w:color"))
    if color is not None:
        val = color.get(qn("w:val"))
        if val and val.lower() != "auto":
            fmt["color"] = val.upper()
    highlight = rpr.find(qn("w:highlight"))
    if highlight is not None and highlight.get(qn("w:val")):
        fmt["highlight"] = highlight.get(qn("w:val"))
    va = rpr.find(qn("w:vertAlign"))
    if va is not None:
        if va.get(qn("w:val")) == "superscript":
            fmt["superscript"] = True
        elif va.get(qn("w:val")) == "subscript":
            fmt["subscript"] = True
    csp = rpr.find(qn("w:spacing"))
    if csp is not None and csp.get(qn("w:val")):
        fmt["char_spacing_pt"] = _pt(csp.get(qn("w:val")))
    kern = rpr.find(qn("w:kern"))
    if kern is not None and kern.get(qn("w:val")):
        fmt["kerning_pt"] = _pt(kern.get(qn("w:val")), 2)
    pos = rpr.find(qn("w:position"))
    if pos is not None and pos.get(qn("w:val")):
        fmt["position_pt"] = _pt(pos.get(qn("w:val")), 2)
    lang = rpr.find(qn("w:lang"))
    if lang is not None:
        if lang.get(qn("w:val")):
            fmt["language"] = lang.get(qn("w:val"))
        if lang.get(qn("w:eastAsia")):
            fmt["east_asian_language"] = lang.get(qn("w:eastAsia"))
    return fmt


def list_styles(pkg: DocxPackage) -> list[dict]:
    if not pkg.has_part("word/styles.xml"):
        return []
    out = []
    themes = theme_fonts(pkg)
    for style in pkg.root("word/styles.xml").findall(qn("w:style")):
        name_el = style.find(qn("w:name"))
        based_el = style.find(qn("w:basedOn"))
        entry = {
            "id": style.get(qn("w:styleId")),
            "type": style.get(qn("w:type")),
            "name": name_el.get(qn("w:val")) if name_el is not None else None,
            # "" (not None) for a style with no parent: define_style reads
            # None as "leave alone / Normal on create" and "" as "no parent",
            # so the read-one-define-one round trip stays faithful.
            "based_on": based_el.get(qn("w:val")) if based_el is not None else "",
        }
        pf = _style_paragraph_formatting(style.find(qn("w:pPr")))
        if pf:
            entry["paragraph_formatting"] = pf
        cf = _style_character_formatting(style.find(qn("w:rPr")), themes)
        if cf:
            entry["character_formatting"] = cf
        out.append(entry)
    return out


def find_text(
    pkg: DocxPackage,
    query: str,
    *,
    regex: bool = False,
    context_chars: int = 60,
    include_textboxes: bool = False,
) -> list[dict]:
    from . import _regex
    from ..core.errors import WordMcpError

    if not query:
        raise WordMcpError("query must be non-empty")
    if regex and _regex.finditer(query, ""):
        raise WordMcpError(
            f"regex {query!r} can match the empty string and would match at "
            "every position; anchor the pattern"
        )
    matches = []
    pattern = _regex.compile_user_pattern(query) if regex else None

    def _hit(location: dict, src: str, start: int, end: int) -> dict:
        """One match entry. `match` is emitted for regex queries only: a
        literal query's every hit is the query itself, so echoing it back
        on each hit spent ~1,900 tokens on a 288-hit search telling the
        caller a string it had just sent. Regex hits genuinely differ, so
        there the field stays."""
        entry = dict(location)
        if pattern is not None:
            entry["match"] = src[start:end]
        entry["context"] = src[
            max(0, start - context_chars) : end + context_chars
        ]
        return entry

    for kind, idx, el, wrapper in flow_items(pkg):
        if kind == "paragraph":
            text = paragraph_text(el)
            spans = (
                [(m.start(), m.end()) for m in _regex.finditer(query, text)]
                if pattern
                else _literal_spans(text, query)
            )
            where = {"paragraph_index": idx}
            if wrapper is not None:
                # shown by Word, not addressable by index: a search
                # selector reaches it
                where["inside"] = wrapper
            for start, end in spans:
                matches.append(_hit(where, text, start, end))
        else:
            from ._flow import cell_paragraphs, cells, rows as table_rows

            for r_i, tr in enumerate(table_rows(el)):
                for c_i, tc in enumerate(cells(tr)):
                    cell_text = "\n".join(
                        paragraph_text(p) for p in cell_paragraphs(tc)
                    )
                    spans = (
                        [
                            (m.start(), m.end())
                            for m in _regex.finditer(query, cell_text)
                        ]
                        if pattern
                        else _literal_spans(cell_text, query)
                    )
                    for start, end in spans:
                        matches.append(
                            _hit(
                                {
                                    "table_index": idx,
                                    "row": r_i,
                                    "cell": c_i,
                                    **({"inside": wrapper} if wrapper else {}),
                                },
                                cell_text, start, end,
                            )
                        )
    # Text-box content: clearly-labeled ADDITIONAL matches (source "textbox")
    # read via ops/textboxes.py — never by re-including w:txbxContent in the
    # body walk (that doubled box text in v1.5). Body/table match entries and
    # their paragraph indices are unaffected by the flag.
    if include_textboxes:
        for box in _textbox_entries(pkg):
            box_text = box["text"]
            spans = (
                [(m.start(), m.end()) for m in _regex.finditer(query, box_text)]
                if pattern
                else _literal_spans(box_text, query)
            )
            for start, end in spans:
                matches.append(
                    _hit(
                        {
                            "source": "textbox",
                            "box_index": box["box_index"],
                            "part": box["part"],
                            "shape_name": box["shape_name"],
                            "anchor_paragraph_index": box[
                                "anchor_paragraph_index"
                            ],
                        },
                        box_text, start, end,
                    )
                )
    return matches


def _literal_spans(text: str, query: str) -> list[tuple[int, int]]:
    spans = []
    start = 0
    while True:
        pos = text.find(query, start)
        if pos < 0:
            break
        spans.append((pos, pos + len(query)))
        start = pos + 1
    return spans
