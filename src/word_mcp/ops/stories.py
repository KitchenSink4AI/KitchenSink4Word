"""Headers and footers as places to put content.

A location object may name a header or footer part instead of the body:

    {"header": {"section": 0, "ref_type": "default"}}            end of it
    {"footer": {"ref_type": "first"}, "position": "start"}         top of it
    {"header": {}, "paragraph": 1, "position": "before"}          inside it

``section`` (default 0) is the 0-based section, ``ref_type`` (default
"default") is default | first | even, the same names set_header_footer
takes. With no other selector the content goes at the end of the part
(``position: "start"`` puts it at the top); with one (paragraph, search,
bookmark, anchor, after_heading, outline) that selector is resolved INSIDE
the part, exactly as it is resolved in the body.

insert_paragraphs, insert_image and create_table take these locations. The
part is created (and referenced from the section, with the first-page or
even-page switch turned on) when the section has none of that type yet.

StoryPackage is how the body engines act on a header: it presents the part
through the DocxPackage interface they already use (body(), root(),
mark_dirty(), the document's relationship part), so each engine runs
unchanged and its relationships (an image's) land in the header's own
relationship part.
"""

from __future__ import annotations

import re

from lxml import etree

from ..core.errors import TargetNotFound, WordMcpError
from ..core.package import DocxPackage, part_rels_name, qn

KINDS = ("header", "footer")
REF_TYPES = ("default", "first", "even")
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_DOC = "word/document.xml"
_DOC_RELS = "word/_rels/document.xml.rels"
_HF_RE = re.compile(r"word/(header|footer)\d+\.xml")

#: The ops whose location may name a header or footer.
STORY_OPS = ("insert_paragraphs", "insert_image", "create_table")


def rels_name(part: str) -> str:
    return part_rels_name(part)


class StoryPackage:
    """One header/footer part seen as a document body (see module doc)."""

    def __init__(self, base: DocxPackage, part: str):
        self.base = base
        self.part = part
        self.rels_part = rels_name(part)

    # The names the body engines use, mapped onto this part. A header with
    # no relationship part gets an empty one the moment a writer asks for
    # it (an image's relationship lands there); readers never create it.
    def _map(self, name: str, *, create: bool = False) -> str:
        if name == _DOC:
            return self.part
        if name == _DOC_RELS:
            if create and not self.base.has_part(self.rels_part):
                self.base.set_raw_part(
                    self.rels_part,
                    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    b'<Relationships xmlns="http://schemas.openxmlformats.org/'
                    b'package/2006/relationships"/>',
                )
            return self.rels_part
        return name

    @property
    def path(self):
        return self.base.path

    def tree(self, name: str = _DOC):
        return self.base.tree(self._map(name, create=True))

    def root(self, name: str = _DOC):
        return self.base.root(self._map(name, create=True))

    def body(self):
        return self.base.root(self.part)

    def mark_dirty(self, name: str = _DOC) -> None:
        self.base.mark_dirty(self._map(name))

    def has_part(self, name: str) -> bool:
        return self.base.has_part(self._map(name))

    def raw_part(self, name: str) -> bytes:
        return self.base.raw_part(self._map(name))

    def set_raw_part(self, name: str, data: bytes) -> None:
        self.base.set_raw_part(self._map(name), data)

    def part_names(self) -> list[str]:
        return self.base.part_names()

    # Relationship targets resolve from the part whose relationships they
    # are: this story's own when the engine names the document's.
    def find_part(self, name):
        return self.base.find_part(self._map(name))

    def target_part(self, source_part, target):
        return self.base.target_part(self._map(source_part), target)

    def rels_target_part(self, rels_name, target):
        return self.base.rels_target_part(self._map(rels_name), target)

    def rel_parts(self, source_part):
        return self.base.rel_parts(self._map(source_part))

    def rel_part(self, source_part, rid):
        return self.base.rel_part(self._map(source_part), rid)

    def rel_name(self, source_part, rid):
        return self.base.rel_name(self._map(source_part), rid)

    def __getattr__(self, name):
        return getattr(self.base, name)


def base_of(pkg) -> DocxPackage:
    """The real package behind a StoryPackage (or the package itself)."""
    return getattr(pkg, "base", pkg)


# ------------------------------------------------------------- the location


def split_location(location):
    """(kind, spec, rest): kind is 'header' | 'footer' when the location
    names one (rest is the location without that key), else (None, None,
    location) unchanged."""
    if not isinstance(location, dict):
        return None, None, location
    present = [k for k in KINDS if k in location]
    if not present:
        return None, None, location
    if len(present) > 1:
        raise WordMcpError("a location names a header or a footer, not both")
    kind = present[0]
    spec = location[kind]
    if not isinstance(spec, dict):
        raise WordMcpError(
            f'{kind} takes an object like {{"{kind}": {{"section": 0, '
            f'"ref_type": "default"}}}} (both keys optional; ref_type is '
            f"one of {list(REF_TYPES)})"
        )
    unknown = sorted(set(spec) - {"section", "ref_type"})
    if unknown:
        raise WordMcpError(
            f"{kind} got unknown key(s) {unknown}; it takes section (0-based) "
            f"and ref_type ({' | '.join(REF_TYPES)})"
        )
    section = spec.get("section", 0)
    if isinstance(section, bool) or not isinstance(section, int) or section < 0:
        raise WordMcpError(f"{kind} section is a 0-based integer, got {section!r}")
    ref_type = spec.get("ref_type", "default")
    if ref_type not in REF_TYPES:
        raise WordMcpError(
            f"{kind} ref_type must be one of {list(REF_TYPES)}, got {ref_type!r}"
        )
    rest = {k: v for k, v in location.items() if k != kind}
    return kind, {"section": section, "ref_type": ref_type}, rest


def find_part(pkg: DocxPackage, kind: str, section: int, ref_type: str) -> str | None:
    """The part a section's header/footer reference of ref_type names."""
    from .furniture import _HDR_FTR, _sect_prs

    sects = _sect_prs(pkg)
    if not 0 <= section < len(sects):
        raise TargetNotFound(
            f"section {section} out of range (the document has {len(sects)} "
            f"section(s), 0-{len(sects) - 1})"
        )
    sp = sects[section]
    ref = next(
        (r for r in sp.findall(qn(_HDR_FTR[kind]["ref"]))
         if r.get(qn("w:type"), "default") == ref_type),
        None,
    )
    if ref is None:
        return None
    return pkg.rel_part(_DOC, ref.get(f"{{{_R_NS}}}id"))


def open_story(pkg: DocxPackage, kind: str, spec: dict) -> tuple[StoryPackage, dict]:
    """The header/footer part a location names. When the section has no
    part of that type yet, one is created that starts as a copy of what
    that page showed (its inherited header, or the default one the first or
    even pages showed before their switch was on), and every other page
    keeps what it showed. Returns (story, info) where info is
    what the result reports, including the sections that show the part."""
    from .furniture import _flip_type_switches, _sect_prs

    section, ref_type = spec["section"], spec["ref_type"]
    part = find_part(pkg, kind, section, ref_type)
    info: dict = {"section": section, "ref_type": ref_type}
    if part is not None and pkg.has_part(part):
        split = split_if_shared(pkg, section, kind, ref_type, part)
        if split:
            part = split["part"]
            info["split_from"] = split["split_from"]
            info["other_sections_unchanged"] = split["other_sections_unchanged"]
    else:
        before = snapshot(pkg)
        started_from = before[(section, kind, ref_type)]
        rid, part = copy_part(pkg, kind, started_from, fill_empty=False)
        add_reference(pkg, section, kind, ref_type, rid)
        _flip_type_switches(pkg, _sect_prs(pkg)[section], ref_type)
        kept = keep_pages(pkg, before, target=(section, kind, ref_type), target_part=part,
                          origin={part: started_from})
        info["created"] = True
        info["copied_from"] = started_from
        if kept:
            info["also_created"] = kept
    info["part"] = part
    info["shown_in_sections"] = shown_in(pkg, part)
    return StoryPackage(pkg, part), {kind: info}


def part_style(story: StoryPackage, kind: str) -> str | None:
    """Word's own style for header/footer paragraphs, when the document
    defines it (new paragraphs typed in a header carry it). Found by name
    (German Word calls it "Kopfzeile")."""
    from .styleident import identity

    return identity(story.base).id_of("header" if kind == "header" else "footer")


def finish(story: StoryPackage, kind: str) -> None:
    """A header/footer must hold at least one paragraph and end with one
    (Word refuses a part that ends with a table)."""
    root = story.body()
    blocks = [c for c in root if etree.QName(c).localname in ("p", "tbl", "sdt")]
    if not blocks or etree.QName(blocks[-1]).localname != "p":
        p = etree.SubElement(root, qn("w:p"))
        style = part_style(story, kind)
        if style:
            ppr = etree.SubElement(p, qn("w:pPr"))
            etree.SubElement(ppr, qn("w:pStyle")).set(qn("w:val"), style)
    story.mark_dirty()


def is_empty(story: StoryPackage) -> bool:
    return not any(etree.QName(c).localname in ("p", "tbl", "sdt") for c in story.body())


# ------------------------------------------------------------------ readers


def story_parts(pkg: DocxPackage, *, notes: bool = True) -> list[str]:
    """Every part that holds document content outside the body: headers and
    footers (in part-name order), then footnotes and endnotes."""
    def key(n):
        m = re.fullmatch(r"word/(header|footer)(\d+)\.xml", n)
        return (m.group(1), int(m.group(2)))

    out = sorted((n for n in pkg.part_names() if _HF_RE.fullmatch(n)), key=key)
    if notes:
        out += [n for n in ("word/footnotes.xml", "word/endnotes.xml") if pkg.has_part(n)]
    return out


def references(pkg: DocxPackage) -> dict[str, list[dict]]:
    """part -> [{section, ref_type}] for every header/footer reference."""
    from .furniture import _sect_prs

    rid_part = pkg.rel_parts(_DOC)
    out: dict[str, list[dict]] = {}
    for i, sp in enumerate(_sect_prs(pkg)):
        for tag in ("w:headerReference", "w:footerReference"):
            for ref in sp.findall(qn(tag)):
                part = rid_part.get(ref.get(f"{{{_R_NS}}}id"))
                if part:
                    out.setdefault(part, []).append(
                        {"section": i, "ref_type": ref.get(qn("w:type"), "default")})
    return out


def describe_part(pkg: DocxPackage, part: str) -> dict:
    """What a header/footer part holds beyond its text: its pictures (the
    same entries list_elements gives for body images, minus the index) and
    its tables (rows, columns)."""
    from .media import list_images

    out: dict = {}
    images = list_images(StoryPackage(pkg, part))
    if images:
        out["images"] = [{k: v for k, v in im.items() if k != "index"} for im in images]
    tables = []
    for tbl in pkg.root(part).iter(qn("w:tbl")):
        rows = tbl.findall(qn("w:tr"))
        cols = max((len(r.findall(qn("w:tc"))) for r in rows), default=0)
        tables.append({"rows": len(rows), "columns": cols})
    if tables:
        out["tables"] = tables
    return out


# ------------------------------------------------- what each page shows
#
# Word decides what a page shows from three things,
# and a new header/footer part used to change all three without looking:
#   * a section without its own reference of a type shows the nearest
#     earlier section's part of that type (Word's "Link to Previous");
#   * the first page of a section with titlePg shows the "first" parts,
#     every other page the "default" ones;
#   * with evenAndOddHeaders (one switch for the whole document) even pages
#     show the "even" parts.
# Creating a part for an inheriting section, or turning a switch on, used to
# leave pages with an EMPTY header or footer (the letterhead's first page
# lost its brand header and footer line; one even-footer insert blanked the
# header on every even page). The rule now: every page keeps what it
# showed, except the place being edited and the sections that were linked
# to it (they follow it, as in Word); a new part starts as a copy of what
# its page showed; and the result says which sections show it.

SLOTS = ("default", "first", "even")


def _rid_parts(pkg: DocxPackage) -> dict[str, str]:
    return pkg.rel_parts(_DOC)


def _on(el) -> bool:
    return el is not None and el.get(qn("w:val"), "true").lower() not in ("0", "false", "off")


def own_refs(pkg: DocxPackage) -> list[dict]:
    """Per section, {(kind, ref_type): part} for its own references."""
    from .furniture import _HDR_FTR, _sect_prs

    rid_part = _rid_parts(pkg)
    out = []
    for sp in _sect_prs(pkg):
        refs = {}
        for kind in KINDS:
            for ref in sp.findall(qn(_HDR_FTR[kind]["ref"])):
                part = rid_part.get(ref.get(f"{{{_R_NS}}}id"))
                if part:
                    refs[(kind, ref.get(qn("w:type"), "default"))] = part
        out.append(refs)
    return out


def _even_and_odd(pkg: DocxPackage) -> bool:
    if not pkg.has_part("word/settings.xml"):
        return False
    return _on(pkg.root("word/settings.xml").find(qn("w:evenAndOddHeaders")))


def snapshot(pkg: DocxPackage) -> dict:
    """(section, kind, slot) -> the part that slot shows now, or None. The
    slots are a section's first page, its even pages and its other pages."""
    from .furniture import _sect_prs

    refs = own_refs(pkg)
    title = [_on(sp.find(qn("w:titlePg"))) for sp in _sect_prs(pkg)]
    even = _even_and_odd(pkg)

    def resolve(section, kind, ref_type):
        for s in range(section, -1, -1):
            if (kind, ref_type) in refs[s]:
                return refs[s][(kind, ref_type)]
        return None

    out = {}
    for s in range(len(refs)):
        for kind in KINDS:
            out[(s, kind, "default")] = resolve(s, kind, "default")
            out[(s, kind, "first")] = resolve(s, kind, "first" if title[s] else "default")
            out[(s, kind, "even")] = resolve(s, kind, "even" if even else "default")
    return out


def shown_in(pkg: DocxPackage, part: str) -> list[int]:
    """The sections where some page shows this part."""
    return sorted({s for (s, _k, _slot), p in snapshot(pkg).items() if p == part})


def _slot_type(pkg: DocxPackage, section: int, slot: str) -> str:
    from .furniture import _sect_prs

    if slot == "first":
        return "first" if _on(_sect_prs(pkg)[section].find(qn("w:titlePg"))) else "default"
    if slot == "even":
        return "even" if _even_and_odd(pkg) else "default"
    return "default"


def copy_part(pkg: DocxPackage, kind: str, src: str | None, *,
              fill_empty: bool = True) -> tuple[str, str]:
    """A new header/footer part that starts as a copy of `src` (with its
    relationships, so a copied logo still finds its picture), or empty when
    there is nothing to copy (with one empty paragraph unless the caller
    writes into it). Returns (relationship id, part name). Drawing
    ids are renumbered and paragraph ids and bookmarks dropped, so the copy
    collides with nothing."""
    import copy as _copy

    from .furniture import _create_part

    rid = _create_part(pkg, kind, [])
    part = _rid_parts(pkg)[rid]
    if src and pkg.has_part(src):
        root = _copy.deepcopy(pkg.root(src))
        w14 = "http://schemas.microsoft.com/office/word/2010/wordml"
        for el in root.iter():
            for attr in (f"{{{w14}}}paraId", f"{{{w14}}}textId"):
                if attr in el.attrib:
                    del el.attrib[attr]
        for bm in list(root.iter(qn("w:bookmarkStart"), qn("w:bookmarkEnd"))):
            bm.getparent().remove(bm)
        pkg.set_raw_part(part, etree.tostring(root, xml_declaration=True,
                                              encoding="UTF-8", standalone=True))
        if pkg.has_part(rels_name(src)):
            pkg.set_raw_part(rels_name(part), pkg.raw_part(rels_name(src)))
        wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        doc_prs = list(pkg.root(part).iter(f"{{{wp}}}docPr"))
        if doc_prs:
            from .media import _next_docpr_id

            for el in doc_prs:
                el.set("id", "0")
            pkg.mark_dirty(part)
            for el in doc_prs:
                el.set("id", str(_next_docpr_id(pkg)))
    elif fill_empty:
        root = pkg.root(part)
        if not len(root):
            p = etree.SubElement(root, qn("w:p"))
            from .styleident import identity

            style = identity(pkg).id_of("header" if kind == "header" else "footer")
            if style is not None:
                ppr = etree.SubElement(p, qn("w:pPr"))
                etree.SubElement(ppr, qn("w:pStyle")).set(qn("w:val"), style)
            pkg.mark_dirty(part)
    return rid, part


def add_reference(pkg: DocxPackage, section: int, kind: str, ref_type: str, rid: str) -> None:
    from .furniture import _HDR_FTR, _sect_prs

    sp = _sect_prs(pkg)[section]
    for old in [r for r in sp.findall(qn(_HDR_FTR[kind]["ref"]))
                if r.get(qn("w:type"), "default") == ref_type]:
        sp.remove(old)
    ref = etree.Element(qn(_HDR_FTR[kind]["ref"]))
    ref.set(qn("w:type"), ref_type)
    ref.set(f"{{{_R_NS}}}id", rid)
    sp.insert(0, ref)  # references lead the sectPr (schema order)
    pkg.mark_dirty()


def keep_pages(pkg: DocxPackage, before: dict, *, target: tuple, target_part: str,
               origin: dict | None = None) -> list[dict]:
    """After an edit to `target` (section, kind, slot) that now shows
    `target_part`, give every OTHER page back what it showed in `before`.
    A section that showed the same as the target before and now follows it
    stays linked (Word's Link to Previous). Returns the parts created."""
    origin = dict(origin or {})
    target_before = before.get(target)
    created = []
    sections = 1 + max((s for s, _k, _slot in before), default=-1)
    for s in range(sections):
        for kind in KINDS:
            for slot in SLOTS:
                key = (s, kind, slot)
                if key == target:
                    continue
                after = snapshot(pkg)[key]
                was = before[key]
                if after == was or origin.get(after, after) == was:
                    continue
                if after == target_part and was == target_before:
                    continue  # linked to the edited part before, and still
                ref_type = _slot_type(pkg, s, slot)
                if (kind, ref_type) in own_refs(pkg)[s]:
                    continue  # its own part; nothing inherited to restore
                rid, part = copy_part(pkg, kind, was)
                add_reference(pkg, s, kind, ref_type, rid)
                origin[part] = was
                created.append({"kind": kind, "section": s, "ref_type": ref_type,
                                "part": part, "copied_from": was})
    return created


def split_if_shared(pkg: DocxPackage, section: int, kind: str, ref_type: str,
                    part: str) -> dict | None:
    """When another section's OWN reference also names this part (older
    section breaks copied the references), give this section its own copy,
    so an edit meant for it does not change the others. Returns what was
    done, or None."""
    others = [r for r in references(pkg).get(part, [])
              if (r["section"], r["ref_type"]) != (section, ref_type)]
    if not others:
        return None
    rid, new = copy_part(pkg, kind, part)
    add_reference(pkg, section, kind, ref_type, rid)
    return {"part": new, "split_from": part,
            "other_sections_unchanged": sorted({r["section"] for r in others})}
