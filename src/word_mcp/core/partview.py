"""A package seen under Word's usual part names (the canonical view).

OPC finds the main document part through the package's officeDocument
relationship, and the parts around it (styles, numbering, settings, notes,
comments, the theme, headers and footers, the document properties) through
relationships of their kinds. Nearly every file keeps them at the names Word
writes (word/document.xml, word/styles.xml, ...), and the product names them
that way throughout. A file that keeps them elsewhere is legal and Word opens
it: a main part at word/document2.xml, at Word/Document.xml or at
content/main.xml; styles at word/styles2.xml; a header in a sub-folder.

DocxPackage shows such a package under the usual names. Each of those parts
(with its relationship part) takes its usual name in the view; a part that
already holds one of those names but is not related as such (a stale
word/document.xml beside the real main part) is set aside under a reserved
folder; and the relationship parts and the content types are rewritten in
the view so every target still names the same part. A save maps it all
back: every part keeps its own name, a relationship part or the content
types an edit did not change is written byte for byte as it was, and one it
changed has each target mapped back. Parts an edit adds keep the usual
names, which is legal OPC. A conventional package (the main part at
word/document.xml, its parts at their usual names) gets no view and takes
exactly the old path.
"""

from __future__ import annotations

import posixpath
import re
from urllib.parse import quote

from lxml import etree

from . import xmlsafe
from .errors import WordMcpError
from .package import part_key, part_rels_name, rels_source, resolve_target

MAIN = "word/document.xml"
CONTENT_TYPES = "[Content_Types].xml"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
#: where a part that holds a usual name without being that part waits in the view
ASIDE = "_ks4w_aside/"

#: relationship kind (its Type's last segment) -> the usual name of the part
#: the main document relates that way
BY_KIND = {
    "styles": "word/styles.xml",
    "stylesWithEffects": "word/stylesWithEffects.xml",
    "numbering": "word/numbering.xml",
    "settings": "word/settings.xml",
    "webSettings": "word/webSettings.xml",
    "fontTable": "word/fontTable.xml",
    "footnotes": "word/footnotes.xml",
    "endnotes": "word/endnotes.xml",
    "comments": "word/comments.xml",
    "commentsExtended": "word/commentsExtended.xml",
    "commentsIds": "word/commentsIds.xml",
    "commentsExtensible": "word/commentsExtensible.xml",
    "people": "word/people.xml",
    "theme": "word/theme/theme1.xml",
    "glossaryDocument": "word/glossary/document.xml",
}
#: the package's own relationship kinds -> usual names
PACKAGE_KINDS = {
    "core-properties": "docProps/core.xml",
    "extended-properties": "docProps/app.xml",
    "custom-properties": "docProps/custom.xml",
}
_HEADER_FOOTER = re.compile(r"word/(header|footer)\d+\.xml")
#: the main part content types of the four Word kinds
WORD_MAIN_TYPES = frozenset({
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
    "application/vnd.ms-word.document.macroEnabled.main+xml",
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
})
#: characters a Target written here keeps as they are ("%" too: a name
#: that already holds an escape is not escaped twice)
_SAFE_IN_TARGET = "/%!$&'()*+,;=:@-._~"


def _parse(data: bytes | None):
    if not data:
        return None
    try:
        return xmlsafe.fromstring(data)
    except etree.XMLSyntaxError:
        return None


def _serialize(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _relationships(root):
    """(kind, Target, element) for each internal relationship."""
    for rel in root:
        if not isinstance(rel.tag, str) or etree.QName(rel).localname != "Relationship":
            continue
        if (rel.get("TargetMode") or "").lower() == "external":
            continue
        yield (rel.get("Type") or "").rsplit("/", 1)[-1], rel.get("Target"), rel


def _overrides(root):
    return [o for o in root if isinstance(o.tag, str) and etree.QName(o).localname == "Override"]


def content_type(types_root, part: str) -> str | None:
    """A part's content type from [Content_Types].xml: its Override (names
    compared ignoring case and escapes), else the Default for its extension."""
    if types_root is None:
        return None
    key = part_key(part)
    for o in _overrides(types_root):
        if part_key(o.get("PartName") or "") == key:
            return o.get("ContentType")
    leaf = part.rpartition("/")[2]
    ext = leaf.rpartition(".")[2].lower() if "." in leaf else ""
    for d in types_root:
        if (isinstance(d.tag, str) and etree.QName(d).localname == "Default"
                and (d.get("Extension") or "").lower() == ext):
            return d.get("ContentType")
    return None


def _href(source: str, part: str) -> str:
    """A relative Target naming `part` from the relationships of `source`."""
    folder = source.rpartition("/")[0]
    rel = posixpath.relpath("/" + part, "/" + folder) if folder else part
    return quote(rel, safe=_SAFE_IN_TARGET)


def plan(raw: dict[str, bytes]) -> tuple[str | None, dict[str, str]]:
    """(the main part's own name, {own name: view name}) for a package; the
    map is empty for a conventional package. The main part is None when the
    package has none a Word document can have (no officeDocument
    relationship naming a part, no Word main content type, no
    word/document.xml)."""
    keys: dict[str, str] = {}
    for name in raw:
        if not name.endswith("/"):
            keys.setdefault(part_key(name), name)

    def actual(name: str | None) -> str | None:
        return keys.get(part_key(name)) if name else None

    def rels_of(source: str):
        rels = actual(part_rels_name(source))
        return _parse(raw[rels]) if rels is not None else None

    package_rels = rels_of("")
    main = None
    if package_rels is not None:
        for kind, target, _rel in _relationships(package_rels):
            if kind == "officeDocument":
                main = actual(resolve_target("", target))
                if main is not None:
                    break
    types = None
    if main != MAIN:  # the content types are read only for a main part elsewhere
        types = _parse(raw.get(keys.get(part_key(CONTENT_TYPES), CONTENT_TYPES)))
    if main is None and types is not None:
        main = next((actual(o.get("PartName")) for o in _overrides(types)
                     if o.get("ContentType") in WORD_MAIN_TYPES and actual(o.get("PartName"))),
                    None)
    if main is None:
        main = actual(MAIN)
    if main is None:
        return None, {}
    if main != MAIN and content_type(types, main) not in WORD_MAIN_TYPES:
        return None, {}  # some other kind of package (a workbook named .docx)

    want: dict[str, str] = {}
    if main != MAIN:
        want[main] = MAIN
    claimed = {MAIN}
    headers_footers: list[tuple[str, str]] = []
    main_rels = rels_of(main)
    for kind, target, _rel in (_relationships(main_rels) if main_rels is not None else ()):
        part = actual(resolve_target(main, target))
        if part is None or part in want or part == main:
            continue
        usual = BY_KIND.get(kind)
        if usual is not None:
            if usual not in claimed:  # the first relationship of a kind names it
                claimed.add(usual)
                if part != usual:
                    want[part] = usual
        elif kind in ("header", "footer") and not _HEADER_FOOTER.fullmatch(part):
            headers_footers.append((kind, part))
    for kind, target, _rel in (_relationships(package_rels) if package_rels is not None else ()):
        usual = PACKAGE_KINDS.get(kind)
        part = actual(resolve_target("", target))
        if usual and part and part not in want and usual not in claimed:
            claimed.add(usual)
            if part != usual:
                want[part] = usual
    # a header or footer at another name takes the first free usual name
    moving = {part for _kind, part in headers_footers}
    taken = {part_key(n) for n in keys.values() if n not in want and n not in moving}
    taken |= {part_key(v) for v in want.values()}
    for kind, part in sorted(set(headers_footers), key=lambda kp: kp[1]):
        if part in want:
            continue
        n = 1
        while part_key(f"word/{kind}{n}.xml") in taken:
            n += 1
        want[part] = f"word/{kind}{n}.xml"
        taken.add(part_key(want[part]))
    if not want:
        return main, {}
    # Each moved part's relationship part follows it, and a part in the way
    # of a usual name is set aside (with its own relationship part).
    while True:
        grew = False
        for own, view in list(want.items()):
            rels = actual(part_rels_name(own))
            if rels is not None and rels not in want:
                want[rels] = part_rels_name(view)
                grew = True
        used = {part_key(v) for v in want.values()}
        for name in keys.values():
            if name not in want and part_key(name) in used:
                want[name] = ASIDE + name
                grew = True
        if not grew:
            return main, want


class PartView:
    """The names a package's parts carry in the view, and the way back."""

    def __init__(self, main: str, want: dict[str, str]):
        self.main = main
        self.to_view = dict(want)
        self.to_own = {view: own for own, view in want.items()}
        #: view name -> (bytes in the view, bytes in the file) for every
        #: relationship part and the content types, as loaded or last saved
        self.loaded: dict[str, tuple[bytes, bytes]] = {}

    # ------------------------------------------------------------ the view

    def own_name(self, view: str) -> str:
        """The name a part in the view has in the file. A relationship part
        an edit adds for a renamed part follows that part's own name."""
        if view in self.to_own:
            return self.to_own[view]
        source = rels_source(view)
        if source is not None and source in self.to_own:
            return part_rels_name(self.to_own[source])
        return view

    def view_parts(self, raw: dict[str, bytes], order: list[str]):
        """(raw, order) re-keyed to view names, relationship parts and the
        content types rewritten so every target names the same part."""
        keys: dict[str, str] = {}
        for name in raw:
            keys.setdefault(part_key(name), name)
        out: dict[str, bytes] = {}
        out_order: list[str] = []
        for own in order:
            view = self.to_view.get(own, own)
            data = raw[own]
            if own == CONTENT_TYPES:
                shown = self._types_to_view(data, keys)
                self.loaded[view] = (shown, data)
                data = shown
            elif rels_source(own) is not None:
                shown = self._rels_to_view(own, view, data, keys)
                self.loaded[view] = (shown, data)
                data = shown
            out[view] = data
            out_order.append(view)
        return out, out_order

    def _rels_to_view(self, own: str, view: str, data: bytes, keys: dict) -> bytes:
        root = _parse(data)
        if root is None:
            return data
        source_own, source_view = rels_source(own), rels_source(view)
        changed = False
        for _kind, target, rel in _relationships(root):
            name = resolve_target(source_own, target)
            if not name:
                continue
            part = keys.get(part_key(name))
            named = self.to_view.get(part, part) if part is not None else name
            if part_key(resolve_target(source_view, target)) != part_key(named):
                rel.set("Target", "/" + named)
                changed = True
        return _serialize(root) if changed else data

    def _types_to_view(self, data: bytes, keys: dict) -> bytes:
        root = _parse(data)
        if root is None:
            return data
        changed = False
        for o in _overrides(root):
            part = keys.get(part_key(o.get("PartName") or ""))
            if part in self.to_view:
                o.set("PartName", "/" + self.to_view[part])
                changed = True
        return _serialize(root) if changed else data

    # ----------------------------------------------------------- the save

    def file_parts(self, parts: dict[str, bytes]) -> dict[str, bytes]:
        """The parts a save writes, under their own names: `parts` (view
        name -> bytes, in package order) mapped back."""
        view_keys = {part_key(n): n for n in parts}
        out: dict[str, bytes] = {}
        seen: dict[str, str] = {}
        for view, data in parts.items():
            own = self.own_name(view)
            if view == CONTENT_TYPES:
                data = self._types_back(data, view_keys)
            elif rels_source(view) is not None:
                data = self._rels_back(view, own, data, view_keys)
            key = part_key(own)
            if key in seen:
                raise WordMcpError(
                    f"Not saved: the change would write two parts named {own} (once as "
                    f"{seen[key]}, once as {view}), which Word cannot open. The document "
                    "is unchanged.")
            seen[key] = view
            out[own] = data
        return out

    def _rels_back(self, view: str, own: str, data: bytes, view_keys: dict) -> bytes:
        loaded = self.loaded.get(view)
        if loaded is not None and loaded[0] == data:
            return loaded[1]
        root = _parse(data)
        if root is None:
            return data
        source_view, source_own = rels_source(view), rels_source(own)
        before: dict[str, tuple[str, str]] = {}
        old = _parse(loaded[1]) if loaded is not None else None
        if old is not None:
            for _kind, target, rel in _relationships(old):
                before[rel.get("Id")] = (target, part_key(resolve_target(source_own, target)))
        changed = False
        for _kind, target, rel in _relationships(root):
            name = resolve_target(source_view, target)
            if not name:
                continue
            part = self.own_name(view_keys.get(part_key(name), name))
            was = before.get(rel.get("Id"))
            if was is not None and was[1] == part_key(part):
                new = was[0]  # the target as the file spelled it
            elif (part_key(resolve_target(source_own, target)) == part_key(part)
                  and not target.startswith("/")):
                continue
            else:
                # a new relationship, or one that moved: relative, as Word writes it
                new = _href(source_own, part)
            if new != target:
                rel.set("Target", new)
                changed = True
        return _serialize(root) if changed else data

    def _types_back(self, data: bytes, view_keys: dict) -> bytes:
        loaded = self.loaded.get(CONTENT_TYPES)
        if loaded is not None and loaded[0] == data:
            return loaded[1]
        root = _parse(data)
        if root is None:
            return data
        before: dict[str, str] = {}
        old = _parse(loaded[1]) if loaded is not None else None
        if old is not None:
            for o in _overrides(old):
                before.setdefault(part_key(o.get("PartName") or ""), o.get("PartName"))
        changed = False
        for o in _overrides(root):
            name = (o.get("PartName") or "").lstrip("/")
            own = self.own_name(view_keys.get(part_key(name), name))
            new = before.get(part_key(own)) or "/" + quote(own, safe=_SAFE_IN_TARGET)
            if new != o.get("PartName"):
                o.set("PartName", new)
                changed = True
        return _serialize(root) if changed else data

    def saved(self, parts: dict[str, bytes], written: dict[str, bytes]) -> None:
        """After an in-place save: what was written is the new baseline."""
        for view, data in parts.items():
            own = self.own_name(view)
            if own != view and view not in self.to_own:
                self.to_own[view], self.to_view[own] = own, view
            if view == CONTENT_TYPES or rels_source(view) is not None:
                self.loaded[view] = (data, written[own])
        for view in [v for v in self.loaded if v not in parts]:
            del self.loaded[view]


def attach(pkg) -> PartView | None:
    """Give a just-loaded DocxPackage its view (re-keying its parts), or
    None when it needs none (conventional) or has no main part."""
    main, want = plan(pkg._raw)
    if main is None or not want:
        return None
    view = PartView(main, want)
    pkg._raw, pkg._order = view.view_parts(pkg._raw, pkg._order)
    return view
