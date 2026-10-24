"""Structural operations: moving whole heading sections, document properties,
style definition, character styles, image alt text."""

from __future__ import annotations

import copy
import datetime

from lxml import etree

from ..core import authorship as _authorship
from ..core.errors import AmbiguousTarget, TargetNotFound, WordMcpError
from ..core.package import DocxPackage, qn
from .read import _outline_level, _style_outline_map, body_items, paragraph_text


# ------------------------------------------------------------- section moving


def _find_heading(pkg: DocxPackage, heading_text: str) -> tuple[int, int]:
    """(body child position, level) of the heading paragraph matching text."""
    style_outline = _style_outline_map(pkg)
    matches = []
    body = pkg.body()
    for pos, child in enumerate(body):
        if etree.QName(child).localname != "p":
            continue
        level = _outline_level(child, style_outline)
        if level is None:
            continue
        if paragraph_text(child).strip() == heading_text.strip():
            matches.append((pos, level))
    if not matches:
        raise TargetNotFound(f"no heading with text {heading_text!r}")
    if len(matches) > 1:
        raise AmbiguousTarget(
            f"{len(matches)} headings match {heading_text!r}; make it unique"
        )
    return matches[0]


def _section_block(pkg: DocxPackage, heading_text: str) -> list[etree._Element]:
    """The heading element plus every following body child until the next
    heading of the same or higher level."""
    style_outline = _style_outline_map(pkg)
    body = pkg.body()
    children = list(body)
    start, level = _find_heading(pkg, heading_text)
    block = [children[start]]
    for child in children[start + 1 :]:
        local = etree.QName(child).localname
        if local == "sectPr":
            break
        if local == "p":
            child_level = _outline_level(child, style_outline)
            if child_level is not None and child_level <= level:
                break
        block.append(child)
    return block


def _check_block_movable(block: list[etree._Element]) -> None:
    depth = 0
    for el in block:
        if etree.QName(el).localname == "p" and el.find(
            f"{qn('w:pPr')}/{qn('w:sectPr')}"
        ) is not None:
            raise WordMcpError(
                "the section contains a section break; moving it would "
                "restructure page layout; move content without the break"
            )
        for fc in el.iter(qn("w:fldChar")):
            t = fc.get(qn("w:fldCharType"))
            if t == "begin":
                depth += 1
            elif t == "end":
                depth -= 1
    if depth != 0:
        raise WordMcpError(
            "a field (TOC/PAGEREF/...) crosses the section boundary; "
            "moving would corrupt it"
        )


def move_section(
    pkg: DocxPackage,
    heading_text: str,
    *,
    before_heading: str | None = None,
    after_heading: str | None = None,
    at_end: bool = False,
) -> dict:
    """Move a heading and its ENTIRE section (everything until the next
    heading of the same or higher level, tables included) to a new location."""
    specified = sum(
        [before_heading is not None, after_heading is not None, bool(at_end)]
    )
    if specified != 1:
        raise WordMcpError(
            "specify exactly one of before_heading, after_heading, at_end"
        )
    block = _section_block(pkg, heading_text)
    _check_block_movable(block)
    block_set = {id(el) for el in block}
    body = pkg.body()

    if at_end:
        sectpr = body.find(qn("w:sectPr"))
        for el in block:
            if sectpr is not None:
                sectpr.addprevious(el)
            else:
                body.append(el)
    else:
        if before_heading is not None:
            anchor_el = body[ _find_heading(pkg, before_heading)[0] ]
            if id(anchor_el) in block_set:
                raise WordMcpError("destination lies inside the moved section")
            for el in block:
                anchor_el.addprevious(el)
        else:
            dest_block = _section_block(pkg, after_heading)
            if any(id(el) in block_set for el in dest_block):
                raise WordMcpError("destination lies inside the moved section")
            anchor_el = dest_block[-1]
            for el in reversed(block):
                anchor_el.addnext(el)
    pkg.mark_dirty()
    return {
        "moved": heading_text,
        "elements": len(block),
        "to": before_heading or after_heading or "end",
    }


def list_section_blocks(pkg: DocxPackage) -> list[dict]:
    """Headings with the size of each one's section block (for move planning).

    One pass over the body: each heading's block runs to the next heading of
    the same or a higher level, or to the body's own section properties, as
    _section_block reads it. (Finding each heading again by its text, block
    by block, took seconds on a long document.)"""
    from .read import get_outline

    outline = get_outline(pkg)
    style_outline = _style_outline_map(pkg)
    children = list(pkg.body())
    found: dict[str, list[tuple[int, int]]] = {}
    ends: dict[int, int] = {}
    open_blocks: list[tuple[int, int]] = []          # (position, level), levels rising
    for pos, child in enumerate(children):
        local = etree.QName(child).localname
        if local == "sectPr":
            for start, _level in open_blocks:
                ends[start] = pos
            open_blocks = []
            continue
        if local != "p":
            continue
        level = _outline_level(child, style_outline)
        if level is None:
            continue
        found.setdefault(paragraph_text(child).strip(), []).append((pos, level))
        while open_blocks and open_blocks[-1][1] >= level:
            ends[open_blocks.pop()[0]] = pos
        open_blocks.append((pos, level))
    for start, _level in open_blocks:
        ends[start] = len(children)
    out = []
    for h in outline:
        hits = found.get(h["text"].strip(), [])
        if not hits:
            raise TargetNotFound(f"no heading with text {h['text']!r}")
        if len(hits) > 1:
            out.append(
                {
                    "heading": h["text"],
                    "level": h["level"],
                    "elements": None,
                    "note": "duplicate heading text; not addressable by name",
                }
            )
            continue
        start = hits[0][0]
        out.append({"heading": h["text"], "level": h["level"], "elements": ends[start] - start})
    return out


# ------------------------------------------------------- heading level change


def _heading_inventory(pkg: DocxPackage) -> list[dict]:
    """All heading paragraphs in body order: index, level, element, text."""
    style_outline = _style_outline_map(pkg)
    out = []
    for kind, idx, el in body_items(pkg):
        if kind != "paragraph":
            continue
        level = _outline_level(el, style_outline)
        if level is not None:
            out.append(
                {
                    "paragraph_index": idx,
                    "level": level,
                    "el": el,
                    "text": paragraph_text(el).strip(),
                }
            )
    return out


def _refuse_unstylable(pkg: DocxPackage, h: dict) -> None:
    """Refuse headings whose level does not come from a built-in Heading
    style: a direct outlineLvl override, or a custom style's outlineLvl.
    Rewriting those safely needs an outlineLvl-aware writer."""
    from .read import _HEADING_STYLES, _style_id, _style_outline_map

    el = h["el"]
    label = f"paragraph {h['paragraph_index']} ({h['text'][:50]!r})"
    if el.find(f"{qn('w:pPr')}/{qn('w:outlineLvl')}") is not None:
        raise WordMcpError(
            f"{label} takes its heading level from a direct outlineLvl "
            "override on the paragraph, not a Heading style. "
            "change_heading_level only rewrites Heading-style paragraphs "
            "for now (outlineLvl-aware handling is a separate workstream); "
            "nothing was changed"
        )
    sid = _style_id(el)
    if sid in getattr(_style_outline_map(pkg), "headings", _HEADING_STYLES):
        return  # a built-in Heading style, by name
    if sid and sid in _style_outline_map(pkg):
        raise WordMcpError(
            f"{label} takes its heading level from custom style {sid!r} "
            "(outlineLvl on the style). Changing the paragraph's style would "
            "silently drop that template's formatting; restyle it to a "
            "built-in Heading style first, or edit the style itself. "
            "Nothing was changed"
        )
    raise WordMcpError(
        f"{label} is not a Heading-style paragraph "
        f"(style: {sid!r}); nothing was changed"
    )


def change_heading_level(
    pkg: DocxPackage,
    *,
    delta: int,
    heading_text: str | None = None,
    paragraph_index: int | None = None,
    subtree: bool = False,
) -> dict:
    """Promote (delta < 0) or demote (delta > 0) a heading. subtree=True also
    shifts every subordinate heading under it (until the next heading of the
    same or higher level) by the same delta. Refuses if any affected heading
    would land outside levels 1-9, naming the blocker; only built-in
    Heading-style paragraphs are handled (outlineLvl-based headings are
    detected and refused)."""
    if not isinstance(delta, int) or delta == 0:
        raise WordMcpError("delta must be a non-zero integer (e.g. -1 or 1)")
    if (heading_text is None) == (paragraph_index is None):
        raise WordMcpError(
            "give exactly one of heading_text or paragraph_index"
        )

    headings = _heading_inventory(pkg)
    if heading_text is not None:
        matches = [
            h for h in headings if h["text"] == heading_text.strip()
        ]
        if not matches:
            raise TargetNotFound(f"no heading with text {heading_text!r}")
        if len(matches) > 1:
            raise AmbiguousTarget(
                f"{len(matches)} headings match {heading_text!r} (paragraph "
                f"indices {[h['paragraph_index'] for h in matches]}); "
                "target one by paragraph_index instead"
            )
        target = matches[0]
    else:
        target = next(
            (h for h in headings if h["paragraph_index"] == paragraph_index),
            None,
        )
        if target is None:
            more = len(headings) - 30
            raise TargetNotFound(
                f"paragraph {paragraph_index} is not a heading (heading "
                f"indices: {[h['paragraph_index'] for h in headings][:30]}"
                + (f" and {more} more; get_outline lists every one" if more > 0 else "") + ")"
            )

    affected = [target]
    if subtree:
        pos = headings.index(target)
        for h in headings[pos + 1 :]:
            if h["level"] <= target["level"]:
                break
            affected.append(h)

    # Validate EVERYTHING before changing anything.
    for h in affected:
        _refuse_unstylable(pkg, h)
        new_level = h["level"] + delta
        if not 1 <= new_level <= 9:
            direction = "above level 1" if new_level < 1 else "below level 9"
            raise WordMcpError(
                f"delta {delta:+d} would push paragraph "
                f"{h['paragraph_index']} ({h['text'][:50]!r}, level "
                f"{h['level']}) {direction}; nothing was changed"
            )

    from .text import ensure_heading_style

    changed = []
    for h in affected:
        new_level = h["level"] + delta
        style_id = ensure_heading_style(pkg, new_level)
        ppr = h["el"].find(qn("w:pPr"))
        if ppr is None:
            ppr = etree.Element(qn("w:pPr"))
            h["el"].insert(0, ppr)
        pstyle = ppr.find(qn("w:pStyle"))
        if pstyle is None:
            pstyle = etree.Element(qn("w:pStyle"))
            ppr.insert(0, pstyle)
        pstyle.set(qn("w:val"), style_id)
        changed.append(
            {
                "paragraph_index": h["paragraph_index"],
                "text": h["text"][:80],
                "from_level": h["level"],
                "to_level": new_level,
            }
        )
    pkg.mark_dirty()
    return {"changed": changed, "delta": delta, "subtree": subtree}


# -------------------------------------------------------- document properties

_DC = "http://purl.org/dc/elements/1.1/"
_CP = (
    "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
)
_DCTERMS = "http://purl.org/dc/terms/"
_XSI = "http://www.w3.org/2001/XMLSchema-instance"


def set_document_properties(
    pkg: DocxPackage,
    *,
    title: str | None = None,
    author: str | None = None,
    subject: str | None = None,
    keywords: str | None = None,
    category: str | None = None,
    comments: str | None = None,
) -> dict:
    """Set core document properties (File > Info metadata). An `author` that is
    an email address is never written: the name that would sign stands in
    (core/authorship.py) and the result says so in one sentence, author_note."""
    note = None
    if _authorship.is_email(author):
        author = _authorship.for_file(None)
        note = _authorship.email_note(author)
    part = "docProps/core.xml"
    if not pkg.has_part(part):
        root = etree.Element(
            f"{{{_CP}}}coreProperties",
            nsmap={
                "cp": _CP, "dc": _DC, "dcterms": _DCTERMS, "xsi": _XSI,
            },
        )
        pkg.set_raw_part(
            part,
            etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            ),
        )
    root = pkg.root(part)

    def set_el(ns: str, local: str, value: str | None, w3cdtf: bool = False):
        if value is None:
            return None
        el = root.find(f"{{{ns}}}{local}")
        if el is None:
            el = etree.SubElement(root, f"{{{ns}}}{local}")
        el.text = value
        if w3cdtf:
            el.set(f"{{{_XSI}}}type", "dcterms:W3CDTF")
        return local

    changed = [
        x
        for x in (
            set_el(_DC, "title", title),
            set_el(_DC, "creator", author),
            set_el(_DC, "subject", subject),
            set_el(_CP, "keywords", keywords),
            set_el(_CP, "category", category),
            set_el(_DC, "description", comments),
            set_el(
                _DCTERMS,
                "modified",
                datetime.datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ"),
                w3cdtf=True,
            ),
        )
        if x
    ]
    pkg.mark_dirty(part)
    out = {"properties_set": changed}
    if note:
        out["author_note"] = note
    return out


# ------------------------------------------------------------- style creation


# CT_Style child sequence (abridged to the children this tool and Word
# commonly write), used to keep merged children in schema order.
_STYLE_CHILD_ORDER = [
    "name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden",
    "uiPriority", "semiHidden", "unhideWhenUsed", "qFormat", "locked",
    "personal", "personalCompose", "personalReply", "rsid", "pPr", "rPr",
    "tblPr", "trPr", "tcPr", "tblStylePr",
]


def _style_child(s: etree._Element, local: str) -> etree._Element:
    """Get or create a style child in CT_Style order."""
    existing = s.find(qn(f"w:{local}"))
    if existing is not None:
        return existing
    el = etree.Element(qn(f"w:{local}"))
    rank = _STYLE_CHILD_ORDER.index(local)
    for child in s:
        cname = etree.QName(child).localname
        if cname in _STYLE_CHILD_ORDER and _STYLE_CHILD_ORDER.index(cname) > rank:
            child.addprevious(el)
            return el
    s.append(el)
    return el


# Elements whose attributes are independent settings with their own tool
# keys (rFonts script slots, spacing before/after/line, ind left/right/
# firstLine), merged attribute-wise so a call addressing one does not wipe
# the others. Everything else replaces its counterpart element.
_ATTRWISE_MERGE = {"rFonts", "spacing", "ind", "lang"}


def _merge_props(
    existing: etree._Element,
    new: etree._Element,
    order: list,
    drop: dict[str, set[str]] | None = None,
) -> None:
    """Merge a freshly built pPr/rPr into an existing one: a property the
    call addressed replaces its counterpart, everything else survives.
    drop names attributes the call addressed by REMOVING them (w:hanging
    when a first-line indent is set: an explicit zero still counts as
    specified and suppresses firstLine, ECMA-376 17.3.1.12)."""
    for child in list(new):
        local = etree.QName(child).localname
        cur = existing.find(child.tag)
        if cur is None:
            rank = order.index(local) if local in order else len(order)
            placed = False
            for sib in existing:
                sname = etree.QName(sib).localname
                if sname in order and order.index(sname) > rank:
                    sib.addprevious(child)
                    placed = True
                    break
            if not placed:
                existing.append(child)
            cur = child
        elif local in _ATTRWISE_MERGE:
            for k, v in child.attrib.items():
                cur.set(k, v)
            if local == "rFonts":
                # a named font replaces the theme font in that slot.
                from .text import drop_theme_fonts

                drop_theme_fonts(cur)
        else:
            existing.replace(cur, child)
            cur = child
        for attr in (drop or {}).get(local, ()):
            cur.attrib.pop(qn(f"w:{attr}"), None)


def define_style(
    pkg: DocxPackage,
    *,
    style_id: str,
    name: str | None = None,
    style_type: str = "paragraph",
    based_on: str | None = None,
    next_style: str | None = None,
    character_formatting: dict | None = None,
    paragraph_formatting: dict | None = None,
) -> dict:
    """Create a custom style, or update an existing one in place.
    character_formatting takes the format_text keys; paragraph_formatting
    takes alignment / spacing / indent keys from set_paragraph_format.
    On an existing style, attributes and children the call does not address
    (w:default, rsid, uiPriority, unaddressed formatting) are kept.

    based_on: omitted (None) means "Normal" when CREATING and "leave the
    existing parent alone" when updating; "" clears the parent (
    a non-None default silently re-parented every
    update call that did not mention it)."""
    import re

    if style_type not in ("paragraph", "character"):
        raise WordMcpError("style_type must be paragraph or character")
    if not re.fullmatch(r"[A-Za-z][A-Za-z0-9_\-]{0,49}", style_id):
        raise WordMcpError("style_id: letters/digits/_/-, starting with a letter")
    if style_type == "character" and paragraph_formatting:
        raise WordMcpError("character styles cannot carry paragraph formatting")
    if paragraph_formatting or character_formatting:
        # A number of points sent as text is read ("14pt"), never repeated;
        # what is no number of points refuses in plain words.
        from .text import check_char_points, coerce_point_texts, validate_paragraph_numeric

        if paragraph_formatting:
            paragraph_formatting = coerce_point_texts(paragraph_formatting)
            validate_paragraph_numeric(paragraph_formatting)
        if character_formatting:
            character_formatting = check_char_points(
                coerce_point_texts(character_formatting))

    root = pkg.root("word/styles.xml")
    existing = None
    for s in root.findall(qn("w:style")):
        if s.get(qn("w:styleId")) == style_id:
            existing = s
            break

    result: dict = {"style_defined": style_id, "type": style_type}
    before = None
    if existing is not None:
        old_type = existing.get(qn("w:type"))
        if old_type and old_type != style_type:
            raise WordMcpError(
                f"style {style_id!r} already exists as a {old_type} style; a "
                "style's type cannot be changed in place (content referencing "
                "it would break). Use a different style_id."
            )
        s = existing
        before = etree.tostring(existing)
    else:
        if not name:
            raise WordMcpError(
                f"there is no style {style_id!r} yet, so this creates one and needs a "
                "name (the name Word shows); to change an existing style, give its "
                "style_id (get_styles lists them)")
        s = etree.SubElement(root, qn("w:style"))
        s.set(qn("w:type"), style_type)
        s.set(qn("w:styleId"), style_id)
    # updating a style no longer needs its name.
    if name:
        _style_child(s, "name").set(qn("w:val"), name)
    if based_on is None and existing is None:
        from .styleident import style_id as _builtin_id

        parent = _builtin_id(pkg, "normal")  # the document's own Normal
    else:
        parent = based_on
    if parent == style_id:
        # A style cannot be based on itself (redefining Normal with the old
        # "Normal" default used to write exactly that).
        result["based_on_self_skipped"] = True
    elif parent:
        _style_child(s, "basedOn").set(qn("w:val"), parent)
    elif parent == "":
        bo = s.find(qn("w:basedOn"))
        if bo is not None:
            s.remove(bo)
    if next_style and style_type == "paragraph":
        _style_child(s, "next").set(qn("w:val"), next_style)
    if existing is None:
        # Adding qFormat to an EXISTING style promotes a deliberately
        # non-quick style into Word's gallery.
        _style_child(s, "qFormat")

    if paragraph_formatting:
        from .text import _PARA_FMT_KEYS, _check_keys

        allowed = _PARA_FMT_KEYS - {"borders", "shading", "tab_stops"}
        _check_keys(paragraph_formatting, allowed, "paragraph-formatting")
        ppr = etree.Element(qn("w:pPr"))
        pf = paragraph_formatting
        # CT_PPr child order: keepNext/keepLines/pageBreakBefore/widowControl
        # come before spacing/ind/jc, so write the toggles first.
        for key, tag in (
            ("keep_with_next", "w:keepNext"),
            ("keep_lines_together", "w:keepLines"),
            ("page_break_before", "w:pageBreakBefore"),
            ("widow_control", "w:widowControl"),
        ):
            if key in pf:
                el = etree.SubElement(ppr, qn(tag))
                if not pf[key]:
                    el.set(qn("w:val"), "0")
        if "alignment" in pf:
            from .text import _ALIGN

            etree.SubElement(ppr, qn("w:jc")).set(qn("w:val"), _ALIGN[pf["alignment"]])
        if any(k in pf for k in ("space_before_pt", "space_after_pt", "line_spacing")):
            sp = etree.SubElement(ppr, qn("w:spacing"))
            if "space_before_pt" in pf:
                sp.set(qn("w:before"), str(int(pf["space_before_pt"] * 20)))
            if "space_after_pt" in pf:
                sp.set(qn("w:after"), str(int(pf["space_after_pt"] * 20)))
            if "line_spacing" in pf:
                sp.set(qn("w:line"), str(int(pf["line_spacing"] * 240)))
                sp.set(qn("w:lineRule"), "auto")
        drop: dict[str, set[str]] = {}
        if any(k in pf for k in ("indent_left_pt", "indent_right_pt", "first_line_indent_pt")):
            ind = etree.SubElement(ppr, qn("w:ind"))
            if "indent_left_pt" in pf:
                ind.set(qn("w:left"), str(int(pf["indent_left_pt"] * 20)))
            if "indent_right_pt" in pf:
                ind.set(qn("w:right"), str(int(pf["indent_right_pt"] * 20)))
            if "first_line_indent_pt" in pf:
                v = pf["first_line_indent_pt"]
                # hanging suppresses firstLine even at "0" (ECMA-376
                # 17.3.1.12), so the counterpart is REMOVED, never zeroed.
                if v >= 0:
                    ind.set(qn("w:firstLine"), str(int(v * 20)))
                    drop["ind"] = {"hanging"}
                else:
                    ind.set(qn("w:hanging"), str(int(-v * 20)))
                    drop["ind"] = {"firstLine"}
        from .text import _PPR_ORDER

        _merge_props(_style_child(s, "pPr"), ppr, _PPR_ORDER, drop)

    if character_formatting:
        from .text import _RPR_ORDER, _make_rpr

        # explicit_off: a style must STATE that a toggle is off, or the
        # existing definition (and the parent style) keeps it on -- "turn
        # bold off" was a silent no-op.
        _merge_props(
            _style_child(s, "rPr"),
            _make_rpr(character_formatting, explicit_off=True),
            _RPR_ORDER,
        )

    for holder in ("pPr", "rPr"):
        el = s.find(qn(f"w:{holder}"))
        if el is not None and len(el) == 0:
            s.remove(el)
    if before is not None:
        changed = etree.tostring(s) != before
        result["replaced"] = changed
        if not changed:
            result["unchanged"] = True
    else:
        result["replaced"] = False
    applied = _applied_formatting(character_formatting, paragraph_formatting)
    if applied:
        result["applied"] = applied
    pkg.mark_dirty("word/styles.xml")
    return result


def _applied_formatting(*parts: dict | None) -> dict:
    """The formatting a style call set, as stored: what the model sees is
    what is in the file. A size sent as 28 reads back as size_pt 28, so a
    model that meant half-points (14 pt) sees the difference. Word keeps font
    sizes in half-points; a quarter point is cut to the half point below, as
    the write does."""
    out: dict = {}
    for part in parts:
        for key, value in (part or {}).items():
            if key == "size_pt" and isinstance(value, (int, float)):
                value = int(value * 2) / 2
                value = int(value) if float(value).is_integer() else value
            out[key] = copy.deepcopy(value)
    return out


def apply_character_style(
    pkg: DocxPackage,
    *,
    find: str,
    style: str,
    occurrence: int = 1,
) -> dict:
    """Apply a character style to a text range (style must exist; create with
    define_style)."""
    from . import _runmap
    from .read import list_styles

    char_styles = {
        s["id"] for s in list_styles(pkg) if s["type"] == "character"
    }
    if style not in char_styles:
        raise TargetNotFound(
            f"no character style {style!r}; define_style first "
            f"(existing: {sorted(char_styles)[:15]})"
        )
    import re

    seen = 0
    for p in pkg.root().iter(qn("w:p")):
        text, _ = _runmap.build_map(p)
        for m in re.finditer(re.escape(find), text):
            seen += 1
            if seen == occurrence:
                runs = _runmap.split_for_range(p, m.start(), m.end())
                for run in runs:
                    rpr = run.find(qn("w:rPr"))
                    if rpr is None:
                        rpr = etree.Element(qn("w:rPr"))
                        run.insert(0, rpr)
                    rs = rpr.find(qn("w:rStyle"))
                    if rs is None:
                        rs = etree.Element(qn("w:rStyle"))
                        rpr.insert(0, rs)
                    rs.set(qn("w:val"), style)
                pkg.mark_dirty()
                return {"styled": find, "style": style}
    raise TargetNotFound(f"occurrence {occurrence} of {find!r} not found")


# --------------------------------------------------------------- image alt text

_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"


def set_image_alt_text(
    pkg: DocxPackage,
    image_index: int,
    *,
    description: str,
    title: str | None = None,
) -> dict:
    """Accessibility alt text for an image (by list_images index)."""
    _A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    blips = list(pkg.root().iter(f"{{{_A}}}blip"))
    if not 0 <= image_index < len(blips):
        raise TargetNotFound(
            f"image index {image_index} out of range ({len(blips)} images)"
        )
    container = blips[image_index].getparent()
    while container is not None and not container.tag.endswith("}inline") and not container.tag.endswith("}anchor"):
        container = container.getparent()
    if container is None:
        raise WordMcpError("image has no drawing container")
    docpr = container.find(f"{{{_WP}}}docPr")
    if docpr is None:
        raise WordMcpError("image has no docPr element")
    docpr.set("descr", description)
    if title:
        docpr.set("title", title)
    pkg.mark_dirty()
    # this used to return the image INDEX under a name that reads as
    # a count, so image 0 (often the floating one) answered "alt_text_set: 0".
    return {"alt_text_set": True, "image_id": image_index}
