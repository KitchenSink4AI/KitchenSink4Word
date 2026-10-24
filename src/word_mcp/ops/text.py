"""Text and formatting edit operations.

All mutating functions call pkg.mark_dirty() on the parts they touch and return
a summary dict. Nothing here writes to disk; the caller decides when to save.
"""

from __future__ import annotations

import copy
import re

from lxml import etree

from ..core import authorship as _authorship
from ..core.errors import (GuardTripped, AmbiguousTarget, TargetNotFound, UnsupportedStructure,
                           WordMcpError)
from ..core.package import DocxPackage, qn
from . import _regex, _runmap
from .read import body_items, paragraph_text

# ------------------------------------------------------------ search & replace

_TEXT_PARTS = {
    "body": ["word/document.xml"],
    "footnotes": ["word/footnotes.xml", "word/endnotes.xml"],
}


def _replace_parts(pkg: DocxPackage, scope: str) -> list[str]:
    parts: list[str] = []
    if scope in ("body", "all"):
        parts.append("word/document.xml")
    if scope in ("footnotes", "all"):
        parts += [
            p
            for p in ("word/footnotes.xml", "word/endnotes.xml")
            if pkg.has_part(p)
        ]
    if scope in ("headers", "all"):
        parts += [
            p
            for p in pkg.part_names()
            if re.fullmatch(r"word/(header|footer)\d+\.xml", p)
        ]
    if not parts:
        raise WordMcpError(f"unknown scope: {scope!r}")
    return parts


def search_and_replace(
    pkg: DocxPackage,
    replacements: list[dict],
    *,
    scope: str = "body",
    max_replacements: int | None = None,
    track: bool = False,
    author: str | None = None,
) -> dict:
    """Batch replace. Each item: {find, replace, regex?: bool}.

    Matching is per paragraph (a match cannot span paragraphs). Replacement
    inherits the formatting of the first character it replaces. Later pairs see
    the results of earlier pairs.

    max_replacements is a blast-radius guard: if the total match count would
    exceed it, NOTHING is replaced and the error reports the count. Use it
    with broad regexes (.*-class patterns can rewrite the whole document).
    """
    author, _initials, author_source = _authorship.signer(author)  # the user default
    counts = {item["find"]: 0 for item in replacements}
    marked: list[dict] = []  # the words each tracked replacement marked
    places = _paragraph_places(pkg) if track else _Places()

    # Zero-width-only regex pre-scan: a pattern that MATCHES but only at
    # zero width (pure lookarounds like (?<=foo)) used to fall through to
    # "0 replaced" with no explanation, since zero-length matches are
    # always skipped. Refuse loudly before touching anything, consistent
    # with the empty-regex preview refusal.
    if any(item.get("regex") for item in replacements):
        zw_raw: dict[int, int] = {}
        zw_eff: dict[int, int] = {}
        for part in _replace_parts(pkg, scope):
            for p in pkg.root(part).iter(qn("w:p")):
                if _runmap._in_textbox(p, pkg.root(part)):
                    continue
                text, segments = _runmap.build_map(p)
                hidden = _runmap.hidden_spans(p, segments)
                for i, item in enumerate(replacements):
                    if not item.get("regex"):
                        continue
                    for m in _regex.finditer(item["find"], text):
                        if hidden and _runmap.touches(hidden, m.start(), m.end()):
                            continue
                        zw_raw[i] = zw_raw.get(i, 0) + 1
                        if m.start() != m.end():
                            zw_eff[i] = zw_eff.get(i, 0) + 1
        offenders = [
            replacements[i]["find"]
            for i in zw_raw
            if not zw_eff.get(i)
        ]
        if offenders:
            raise WordMcpError(
                f"regex pattern(s) {offenders} matched only zero-width "
                "positions (lookarounds such as (?<=x) match a position, "
                "not text), and zero-length matches are always skipped. "
                "Nothing was changed; include the text to be replaced in "
                "the pattern (e.g. (?<=x)y instead of a bare lookbehind)."
            )

    if max_replacements is not None:
        projected = 0
        for part in _replace_parts(pkg, scope):
            for p in pkg.root(part).iter(qn("w:p")):
                if _runmap._in_textbox(p, pkg.root(part)):
                    continue
                text, segments = _runmap.build_map(p)
                hidden = _runmap.hidden_spans(p, segments)
                for item in replacements:
                    projected += len(_matches_word_sees(
                        text, hidden, item["find"], item["replace"], bool(item.get("regex"))))
        if projected > max_replacements:
            raise GuardTripped(
                f"would make {projected} replacements, over the "
                f"max_replacements guard of {max_replacements}; nothing was "
                "changed. Narrow the pattern or raise the limit"
            )
    for part in _replace_parts(pkg, scope):
        dirty = False
        for p in pkg.root(part).iter(qn("w:p")):
            # Paragraphs nested inside text boxes are a separate story that
            # every read tool (and preview_replace) excludes — editing them
            # here made preview and reality diverge. Box content is edited
            # only via set_textbox_text.
            if _runmap._in_textbox(p, pkg.root(part)):
                continue
            for item in replacements:
                find, repl = item["find"], item["replace"]
                use_regex = bool(item.get("regex"))
                # One snapshot per (paragraph, pair): find every non-overlapping
                # match, then apply right-to-left so earlier offsets stay valid
                # and replacement text is never re-matched (a replacement that
                # contains its own find string must not loop).
                text, segments = _runmap.build_map(p)
                if not use_regex and not find:
                    continue
                matches = _matches_word_sees(text, _runmap.hidden_spans(p, segments), find, repl,
                                             use_regex)
                here: list[dict] = []
                for start, end, actual in reversed(matches):
                    if track:
                        from . import _tracked

                        try:
                            words = _tracked.tracked_replace_range(
                                p,
                                start,
                                end,
                                actual,
                                author=author,
                                rev_id=_tracked.next_rev_id(pkg.root(part)),
                                date=_tracked.now_iso(),
                            )
                        except _tracked.TrackedEditRefused as exc:
                            _name_the_paragraph(pkg, part, p, exc)
                            raise
                        if words:
                            words["place"] = places.get(p) or _part_place(part)
                            here.append(words)
                    else:
                        _runmap.replace_range(p, segments, start, end, actual)
                    counts[find] += 1
                    dirty = True
                marked.extend(reversed(here))
        if dirty:
            pkg.mark_dirty(part)
    result = {"replaced": counts, "total": sum(counts.values())}
    if track:
        result["tracked_as"] = author
        result["author_source"] = author_source
        result.update(tracked_summary(marked))
    return result


def _matches_word_sees(text: str, hidden: list, find: str, repl: str, use_regex: bool) -> list:
    """Non-overlapping (start, end, replacement) for one pair in one
    paragraph's text, leaving out matches in text Word does not show (the
    stored result of a field nested in another field's code): Word's Find
    and Replace do not see it."""
    if use_regex:
        found = [(m.start(), m.end(), m.expand(repl)) for m in _regex.finditer(find, text)
                 if m.start() != m.end()]
    else:
        found, pos = [], 0
        while find:
            pos = text.find(find, pos)
            if pos < 0:
                break
            found.append((pos, pos + len(find), repl))
            pos += len(find)
    if hidden:
        found = [m for m in found if not _runmap.touches(hidden, m[0], m[1])]
    return found


def _name_the_paragraph(pkg: DocxPackage, part: str, p, exc) -> None:
    """Say which paragraph a refused tracked edit is in: its body index
    (or its part, outside the body) in the message and the details."""
    exc.details["part"] = part
    where = "the paragraph"
    if part == "word/document.xml":
        idx = next((i for kind, i, el in body_items(pkg)
                    if kind == "paragraph" and el is p), None)
        if idx is not None:
            exc.details["paragraph_index"] = idx
            where = f"paragraph {idx}"
    exc.args = (str(exc).replace("of the paragraph text", f"of {where}'s text"),)


#: How many marked changes a tracked replace lists in its result.
TRACKED_LISTED = 20

def _part_place(part: str) -> str:
    """How a result names a paragraph outside the body's top level."""
    m = re.fullmatch(r"word/(footnotes|endnotes|header|footer)\d*\.xml", part)
    kind = m.group(1) if m else ""
    return {"footnotes": "a footnote", "endnotes": "an endnote", "header": "a header",
            "footer": "a footer"}.get(kind, "a paragraph")


class _Places:
    """How a result names a paragraph: "paragraph N" for a body paragraph (the
    number get_text shows), "a cell of table N" for one in a table. Holds
    the elements themselves: lxml makes a new Python object for an element
    whose old one was dropped, so an id() alone does not identify it."""

    def __init__(self, pkg: DocxPackage | None = None):
        self._by_id: dict[int, tuple[etree._Element, str]] = {}
        if pkg is None:
            return
        for kind, idx, el in body_items(pkg):
            if kind == "paragraph":
                self._by_id[id(el)] = (el, f"paragraph {idx}")
            else:
                for p in el.iter(qn("w:p")):
                    self._by_id[id(p)] = (p, f"a cell of table {idx}")

    def get(self, p: etree._Element) -> str | None:
        hit = self._by_id.get(id(p))
        return hit[1] if hit is not None and hit[0] is p else None


def _paragraph_places(pkg: DocxPackage) -> _Places:
    return _Places(pkg)


def _change_where(m: dict) -> str | None:
    """Where a marked change sits, in words: its paragraph and the words
    just before it."""
    place = m.get("place")
    if place is None or "at" not in m:
        return m.get("where")
    if not m["at"]:
        return f"at the start of {place}"
    before = (m.get("before") or "").replace(chr(10), " ").replace(chr(9), " ")
    if m["at"] > len(before):
        # Cut short: start at a whole word.
        before = "..." + (before.split(" ", 1)[1] if " " in before[:-1] else before)
    return f'{place}, right after "{before}"'


def tracked_summary(marked: list[dict]) -> dict:
    """The words a tracked replace marked, for its result: where each change
    sits (its paragraph and the words just before it), and its deleted and
    inserted words (the unchanged words around them stayed plain), the
    first TRACKED_LISTED of them."""
    def short(text: str) -> str:
        return text if len(text) <= 120 else text[:120] + "..."

    def entry(m: dict) -> dict:
        out = {"deleted": short(m["deleted"]), "inserted": short(m["inserted"])}
        where = _change_where(m)
        if where:
            out = {"where": where, **out}
        if m.get("in_place"):
            out["in_place"] = True
        return out

    out: dict = {"tracked_changes": [entry(m) for m in marked[:TRACKED_LISTED]]}
    if len(marked) > TRACKED_LISTED:
        out["tracked_changes_not_shown"] = len(marked) - TRACKED_LISTED
    return out


# ------------------------------------------------------------ paragraph CRUD


def _materialize_implicit_paragraph(pkg: DocxPackage) -> etree._Element | None:
    """A body with no direct w:p children (python-docx fresh documents hold
    only the trailing sectPr) still DISPLAYS one empty paragraph in Word.
    Materialize that paragraph so index 0 addresses what the user sees.
    Returns the new element, or None when the body already has paragraphs."""
    body = pkg.body()
    if body.find(qn("w:p")) is not None:
        return None
    p = etree.Element(qn("w:p"))
    sectpr = body.find(qn("w:sectPr"))
    if sectpr is not None:
        sectpr.addprevious(p)
    else:
        body.append(p)
    return p


def _body_paragraph(pkg: DocxPackage, index: int) -> etree._Element:
    paras = [el for kind, idx, el in body_items(pkg) if kind == "paragraph"]
    if not paras and index == 0:
        # Empty-body document: index 0 is the implicit paragraph Word shows.
        made = _materialize_implicit_paragraph(pkg)
        if made is not None:
            return made
    if 0 <= index < len(paras):
        return paras[index]
    raise TargetNotFound(
        f"no body paragraph with index {index}; the document has "
        f"{len(paras)} body paragraph(s)"
        + (f" (valid indices 0-{len(paras) - 1})" if paras else "")
    )


def _resolve_anchor(pkg: DocxPackage, anchor_text: str) -> etree._Element:
    """Unique body paragraph whose PLAIN text contains anchor_text. Matching
    is against visible text, never the XML representation — write '&', '<',
    '>' as the literal characters, not as XML entities."""
    matches = [
        el
        for kind, _, el in body_items(pkg)
        if kind == "paragraph" and anchor_text in paragraph_text(el)
    ]
    if not matches:
        msg = f"anchor text not found: {anchor_text!r}"
        if re.search(r"&amp;|&lt;|&gt;", anchor_text):
            msg += (
                ". Note: anchors match the paragraph's PLAIN text, not its "
                "XML; write XML entities as the literal character "
                "('&' not '&amp;', '<' not '&lt;', '>' not '&gt;')"
            )
        raise TargetNotFound(msg)
    if len(matches) > 1:
        raise AmbiguousTarget(
            f"anchor text appears in {len(matches)} paragraphs; "
            "use a longer, unique anchor or a paragraph index"
        )
    return matches[0]


# XML 1.0-forbidden control characters plus DEL (0x7F). C0 controls make
# lxml refuse anyway; DEL is XML-legal but Word strips it silently on open,
# so accepting it would be a silent data change.
_CTRL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def _check_storable_text(text: str, what: str = "text") -> None:
    m = _CTRL_CHARS_RE.search(text)
    if m:
        raise WordMcpError(
            f"{what} contains control character 0x{ord(m.group(0)):02X}, "
            "which Word cannot store (C0 controls and DEL 0x7F are "
            "refused; use \\n for line breaks and \\t for tabs)"
        )


#: The theme attribute that overrides each named-font slot.
THEME_FONT_ATTRS = {"ascii": "asciiTheme", "hAnsi": "hAnsiTheme",
                    "eastAsia": "eastAsiaTheme", "cs": "cstheme"}


def drop_theme_fonts(rfonts: etree._Element) -> None:
    """Remove each theme-font attribute whose slot now names a font: Word
    reads w:asciiTheme before w:ascii, so leaving it makes the new font a
    no-op."""
    for slot, theme in THEME_FONT_ATTRS.items():
        if rfonts.get(qn(f"w:{slot}")) is not None:
            rfonts.attrib.pop(qn(f"w:{theme}"), None)


def starts_right_to_left(text: str) -> bool:
    """True when the first strongly directional character of text belongs to
    a right-to-left script (Arabic, Hebrew, Syriac, Thaana, N'Ko...)."""
    import unicodedata

    for ch in text:
        kind = unicodedata.bidirectional(ch)
        if kind in ("R", "AL"):
            return True
        if kind == "L":
            return False
    return False


def _make_paragraph(
    text: str, *, style: str | None = None, formatting: dict | None = None
) -> etree._Element:
    _check_storable_text(text, "paragraph text")
    p = etree.Element(qn("w:p"))
    rtl = starts_right_to_left(text)
    if style or formatting or rtl:
        ppr = etree.SubElement(p, qn("w:pPr"))
        if style:
            etree.SubElement(ppr, qn("w:pStyle")).set(qn("w:val"), style)
        if rtl:
            # Arabic and Hebrew paragraphs were
            # written left-to-right, so the final full stop showed on the
            # wrong side. A paragraph whose text starts in a right-to-left
            # script is now a right-to-left paragraph (Unicode's rule: the
            # first strong character decides).
            etree.SubElement(ppr, qn("w:bidi"))
    run = etree.SubElement(p, qn("w:r"))
    if formatting:
        run.append(_make_rpr(formatting))
    if rtl:
        rpr = run.find(qn("w:rPr"))
        if rpr is None:
            rpr = etree.SubElement(run, qn("w:rPr"))
        etree.SubElement(rpr, qn("w:rtl"))
    for i, line in enumerate(text.split("\n")):
        if i:
            etree.SubElement(run, qn("w:br"))
        if line:
            t = etree.SubElement(run, qn("w:t"))
            t.text = line
            _runmap._preserve_space(t)
    return p


def _paragraph_format_clone(
    p: etree._Element,
) -> tuple[etree._Element | None, etree._Element | None]:
    """Clonable formatting of a body paragraph for inherit_format /
    copy_format_from: (deep copy of its direct pPr minus numPr/sectPr/
    outlineLvl, deep copy of its terminal run's rPr). w:outlineLvl is
    STRUCTURAL, not visual: cloning it from a heading anchor silently made
    new body paragraphs show up in the outline and TOC, so it is excluded;
    set it deliberately with
    set_paragraph_format's outline_level. Revision markers (w:ins/w:del/
    w:rPrChange/w:pPrChange) are never cloned — copying the anchor's tracked
    state onto brand-new paragraphs would mark them inserted/deleted by
    someone else. Either element may be None when the paragraph carries no
    direct formatting at that level."""
    ppr = p.find(qn("w:pPr"))
    ppr_clone = copy.deepcopy(ppr) if ppr is not None else None
    if ppr_clone is not None:
        for tag in ("w:numPr", "w:sectPr", "w:pPrChange", "w:outlineLvl"):
            for node in ppr_clone.findall(qn(tag)):
                ppr_clone.remove(node)
        mark_rpr = ppr_clone.find(qn("w:rPr"))
        if mark_rpr is not None:
            for tag in ("w:ins", "w:del", "w:moveFrom", "w:moveTo",
                        "w:rPrChange"):
                for node in mark_rpr.findall(qn(tag)):
                    mark_rpr.remove(node)
            if len(mark_rpr) == 0:
                ppr_clone.remove(mark_rpr)
        if len(ppr_clone) == 0:
            ppr_clone = None
    # Terminal run = the LAST visible run (tracked-deleted and text-box runs
    # excluded), so a reference entry inherits the font its neighbor ends in.
    last_run = None
    for r in p.iter(qn("w:r")):
        if _runmap._in_deleted(r) or _runmap._in_textbox(r, p):
            continue
        last_run = r
    rpr = last_run.find(qn("w:rPr")) if last_run is not None else None
    if rpr is None and ppr is not None:
        # Runless (empty) paragraph: the paragraph-mark rPr is the only
        # record of its character formatting.
        rpr = ppr.find(qn("w:rPr"))
    rpr_clone = copy.deepcopy(rpr) if rpr is not None else None
    if rpr_clone is not None:
        for tag in ("w:ins", "w:del", "w:rPrChange"):
            for node in rpr_clone.findall(qn(tag)):
                rpr_clone.remove(node)
        if len(rpr_clone) == 0:
            rpr_clone = None
    return ppr_clone, rpr_clone


def insert_paragraphs(
    pkg: DocxPackage,
    paragraphs: list[dict],
    *,
    after_index: int | None = None,
    before_index: int | None = None,
    after_anchor: str | None = None,
    at_end: bool = False,
    inherit_format: bool = False,
    copy_format_from: int | None = None,
    track: bool = False,
    author: str | None = None,
) -> dict:
    """Insert paragraphs. Each item: {text, style?, formatting?,
    paragraph_format?}. With track, content and paragraph marks are
    recorded as insertions by `author`.

    inherit_format=True clones the ANCHOR paragraph's direct formatting (its
    pPr minus numPr/sectPr, plus its terminal run's rPr) onto every inserted
    paragraph, so e.g. a new reference entry picks up its neighbors' hanging
    indent, spacing, and font in one call. The anchor is the paragraph named
    by after_index/after_anchor; with before_index or at_end use
    copy_format_from=<body paragraph index> instead (same clone, explicit
    source; mutually exclusive with inherit_format). Explicit per-item
    style/formatting values still win over the clone.

    paragraph_format is the per-item pPr overlay, taking the same keys as
    set_paragraph_format (alignment, spacing, indents, keep_with_next,
    outline_level and the rest), applied AFTER the clone so it wins. It
    exists because a clone is all-or-nothing and one paragraph in a batch
    usually differs from its neighbors in one respect: a field
    test needed a centered heading and left-aligned body inserted together,
    which took a whole lxml pass because `formatting` reaches runs only and
    jc lives on the paragraph."""
    author, _initials, author_source = _authorship.signer(author)  # the user default
    specified = sum(
        x is not None for x in (after_index, before_index, after_anchor)
    ) + bool(at_end)
    if specified != 1:
        raise WordMcpError(
            "specify exactly one of after_index, before_index, after_anchor, at_end"
        )
    if inherit_format and copy_format_from is not None:
        raise WordMcpError(
            "inherit_format and copy_format_from are mutually exclusive; "
            "pass one (both name a paragraph to clone formatting from)"
        )
    fmt_source = None
    fmt_source_index: int | None = None
    if copy_format_from is not None:
        fmt_source = _body_paragraph(pkg, copy_format_from)
        fmt_source_index = copy_format_from
    elif inherit_format:
        if after_index is not None:
            fmt_source = _body_paragraph(pkg, after_index)
            fmt_source_index = after_index
        elif after_anchor is not None:
            fmt_source = _resolve_anchor(pkg, after_anchor)
            for kind, idx, el in body_items(pkg):
                if kind == "paragraph" and el is fmt_source:
                    fmt_source_index = idx
                    break
        else:
            raise WordMcpError(
                "inherit_format clones the after_index/after_anchor anchor "
                "paragraph; with before_index or at_end use "
                "copy_format_from=<body paragraph index> instead"
            )
    # A number of points sent as text ("12pt") is read, as set_paragraph_format
    # reads it; the caller's own dicts are left as they were.
    paragraphs = [
        {**item, "paragraph_format": coerce_point_texts(item["paragraph_format"])}
        if isinstance(item, dict) and isinstance(item.get("paragraph_format"), dict)
        else item
        for item in paragraphs
    ]
    for item in paragraphs:
        # Validate every item BEFORE any element is built: a batch that
        # refuses halfway would leave the caller guessing which half landed.
        # isinstance guard only: a non-dict item fails where it always did,
        # at _make_paragraph, rather than acquiring a new failure mode here.
        if isinstance(item, dict) \
                and item.get("paragraph_format") is not None:
            if not isinstance(item["paragraph_format"], dict):
                raise WordMcpError(
                    "paragraph_format takes an object of paragraph-format "
                    "keys, the same ones set_paragraph_format takes"
                )
            validate_paragraph_format(item["paragraph_format"])
    # every item's style goes through the one resolver (a display
    # name works; an unknown name refuses before anything is built).
    resolved = {}
    for item in paragraphs:
        if isinstance(item, dict) and item.get("style") and item["style"] not in resolved:
            resolved[item["style"]] = resolve_style(pkg, item["style"])
    new_els = [
        _make_paragraph(
            item["text"],
            style=resolved.get(item.get("style")) or item.get("style"),
            formatting=item.get("formatting"),
        )
        for item in paragraphs
    ]
    if fmt_source is not None:
        ppr_clone, rpr_clone = _paragraph_format_clone(fmt_source)
        for item, el in zip(paragraphs, new_els):
            if ppr_clone is not None:
                new_ppr = copy.deepcopy(ppr_clone)
                if item.get("style"):
                    # Explicit per-item style wins over the cloned pStyle.
                    ps = new_ppr.find(qn("w:pStyle"))
                    if ps is None:
                        ps = etree.Element(qn("w:pStyle"))
                        new_ppr.insert(0, ps)  # pStyle leads pPr (schema)
                    ps.set(qn("w:val"), item["style"])
                old_ppr = el.find(qn("w:pPr"))
                if old_ppr is not None:
                    el.remove(old_ppr)
                el.insert(0, new_ppr)
            if rpr_clone is not None:
                for run in el.findall(qn("w:r")):
                    new_rpr = copy.deepcopy(rpr_clone)
                    if item.get("formatting"):
                        # Explicit per-item keys overlay the cloned rPr.
                        _apply_fmt(new_rpr, item["formatting"])
                    old_rpr = run.find(qn("w:rPr"))
                    if old_rpr is not None:
                        run.remove(old_rpr)
                    run.insert(0, new_rpr)
    # After the clone, so an explicit per-item key wins over an inherited
    # one, exactly as style/formatting already do.
    applied_formats = 0
    for item, el in zip(paragraphs, new_els):
        fmt = item.get("paragraph_format") if isinstance(item, dict) else None
        if fmt:
            apply_paragraph_format(el, fmt)
            applied_formats += 1
    body = pkg.body()
    if at_end:
        # Before the trailing sectPr if present.
        sectpr = body.find(qn("w:sectPr"))
        for el in new_els:
            if sectpr is not None:
                sectpr.addprevious(el)
            else:
                body.append(el)
    elif after_anchor is not None:
        ref = _resolve_anchor(pkg, after_anchor)
        for el in reversed(new_els):
            ref.addnext(el)
    elif after_index is not None:
        ref = _body_paragraph(pkg, after_index)
        for el in reversed(new_els):
            ref.addnext(el)
    else:
        ref = _body_paragraph(pkg, before_index)
        for el in new_els:
            ref.addprevious(el)
    if track:
        from . import _tracked

        root = pkg.root()
        date = _tracked.now_iso()
        for el in new_els:
            rid = _tracked.next_rev_id(root)
            _tracked.wrap_paragraph_content_inserted(
                el, author=author, rev_id=rid, date=date
            )
            _tracked.mark_paragraph_mark(
                el, "ins", author=author, rev_id=rid + 1, date=date
            )
    pkg.mark_dirty()
    result = {"inserted": len(new_els)}
    if fmt_source is not None:
        result["format_cloned_from"] = fmt_source_index
    if applied_formats:
        result["paragraph_formats_applied"] = applied_formats
    if track:
        result["tracked_as"] = author
        result["author_source"] = author_source
    return result


def _expect_guard(el, index: int, expect: str | None) -> None:
    """Validate-at-execution for an index-addressed destructive call: the
    paragraph must still carry the text the caller expected there, or
    nothing happens. See com/live_ops._expect_guard for the race this
    closes."""
    if expect is None:
        return
    from .read import paragraph_text

    current = paragraph_text(el)
    if expect not in current:
        raise GuardTripped(
            f"delete_paragraphs: paragraph {index} does not contain the "
            f"expected text {expect[:80]!r}; its current text begins: "
            f"{current[:120]!r}. Paragraph indices shift after "
            "insert/delete operations, including ones made by another "
            "agent or by the user in Word; re-read with get_text and "
            "retry. Nothing was changed."
        )


def delete_paragraphs(
    pkg: DocxPackage,
    start: int,
    end: int | None = None,
    *,
    track: bool = False,
    author: str | None = None,
    expect_start: str | None = None,
    expect_end: str | None = None,
) -> dict:
    """Delete body paragraphs [start, end] inclusive (end defaults to start).
    With track, nothing is removed — content and paragraph marks are recorded
    as deletions by `author`, pending accept/reject.

    expect_start / expect_end: the paragraphs actually at those indices must
    still contain the given text, or the deletion refuses with nothing
    removed. Indices go stale whenever anything inserts or deletes above
    them, which on a shared document means another agent's edit landing
    between the read that produced the index and this call (concurrency
    matrix H4). The guard is opt-in on both routes so the file route and the
    live route behave identically."""
    author, _initials, author_source = _authorship.signer(author)  # the user default
    end = start if end is None else end
    if end < start:
        raise WordMcpError("end must be >= start")
    # Empty-body document (fresh create_document): index 0 addresses the
    # implicit paragraph Word displays, so materialize it before ranging.
    _materialize_implicit_paragraph(pkg)
    targets = [
        el
        for kind, idx, el in body_items(pkg)
        if kind == "paragraph" and start <= idx <= end
    ]
    if len(targets) != end - start + 1:
        raise TargetNotFound(
            f"paragraph range {start}-{end} exceeds document "
            f"({len(targets)} of {end - start + 1} found)"
        )
    _expect_guard(targets[0], start, expect_start)
    _expect_guard(targets[-1], end, expect_end)
    if track:
        from . import _tracked

        root = pkg.root()
        date = _tracked.now_iso()
        for el in targets:
            if el.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None:
                raise WordMcpError(
                    "a paragraph in the range carries a section break; "
                    "tracked deletion of section paragraphs is not supported"
                )
            rid = _tracked.next_rev_id(root)
            n = _tracked.wrap_paragraph_content_deleted(
                el, author=author, rev_id=rid, date=date
            )
            _tracked.mark_paragraph_mark(
                el, "del", author=author, rev_id=rid + n, date=date
            )
        pkg.mark_dirty()
        return {"deleted_tracked": len(targets), "tracked_as": author,
                "author_source": author_source}

    body = pkg.body()
    remaining = sum(1 for k, _, _ in body_items(pkg) if k == "paragraph")
    # Word semantics: a document always keeps at least one paragraph. When
    # the range covers every paragraph, delete them and leave one fresh empty
    # paragraph behind (what Ctrl+A + Delete does in Word).
    deletes_all = remaining - len(targets) < 1
    # Field-balance guard: deleting a range that cuts through a complex field
    # (unbalanced w:fldChar begin/end) corrupts the document.
    depth = 0
    for el in targets:
        for fc in el.iter(qn("w:fldChar")):
            t = fc.get(qn("w:fldCharType"))
            if t == "begin":
                depth += 1
            elif t == "end":
                depth -= 1
    if depth != 0:
        raise WordMcpError(
            "the paragraph range cuts through a field (TOC, PAGEREF, SEQ...); "
            "deleting it would corrupt the document; widen the range to cover "
            "the whole field or use delete_element type='reference_list' for TOCs"
        )
    for el in targets:
        # A paragraph carrying the section's sectPr must not vanish silently.
        if el.find(f"{qn('w:pPr')}/{qn('w:sectPr')}") is not None:
            raise WordMcpError(
                f"paragraph {start + targets.index(el)} carries a section break; "
                "delete_paragraphs refuses it; remove the section first"
            )
        body.remove(el)
    if deletes_all:
        _materialize_implicit_paragraph(pkg)
    pkg.mark_dirty()
    from .notes import purge_orphans

    purged = purge_orphans(pkg)["purged"]
    result = {"deleted": len(targets)}
    if deletes_all:
        result["note"] = (
            "the range covered every body paragraph; one empty paragraph "
            "was left behind (a document always keeps at least one)"
        )
    if purged:
        result["note_definitions_purged"] = purged
    return result


def _take_out_text(p: etree._Element) -> None:
    """Remove a paragraph's runs, links and tracked insertions: the text
    replace_paragraph_text replaces."""
    for r in p.findall(qn("w:r")):
        p.remove(r)
    for wrapper in p.findall(qn("w:hyperlink")) + p.findall(qn("w:ins")):
        p.remove(wrapper)


#: paragraph children that hold no text of their own
_INERT = frozenset(qn(t) for t in (
    "w:pPr", "w:bookmarkStart", "w:bookmarkEnd", "w:commentRangeStart", "w:commentRangeEnd", "w:proofErr",
    "w:permStart", "w:permEnd", "w:moveFromRangeStart", "w:moveFromRangeEnd", "w:moveToRangeStart",
    "w:moveToRangeEnd", "w:customXmlInsRangeStart", "w:customXmlInsRangeEnd", "w:customXmlDelRangeStart",
    "w:customXmlDelRangeEnd", "w:customXmlMoveFromRangeStart", "w:customXmlMoveFromRangeEnd",
    "w:customXmlMoveToRangeStart", "w:customXmlMoveToRangeEnd"))
#: what replace_paragraph_text takes out and replaces
_REWRITTEN = frozenset(qn(t) for t in ("w:r", "w:hyperlink", "w:ins"))
_MATH_T = "{http://schemas.openxmlformats.org/officeDocument/2006/math}t"
_TEXT_TAGS = (qn("w:t"), qn("w:delText"), qn("w:instrText"), qn("w:delInstrText"), _MATH_T)
#: what a paragraph child holds, for the refusal; the tracked ones are named apart
_KEPT_KINDS = {"fldSimple": "a field", "smartTag": "a smart tag", "customXml": "custom XML markup",
               "oMath": "an equation", "oMathPara": "an equation",
               "del": "text deleted with Track Changes on", "moveFrom": "text moved away with Track Changes on",
               "moveTo": "text moved in with Track Changes on"}
_TRACKED_KINDS = ("del", "moveFrom", "moveTo")


def _holds_text(el: etree._Element) -> bool:
    return any(t.text for t in el.iter(*_TEXT_TAGS))


def control_refusal(index: int, name: str | None, shown: str | None) -> str:
    """The refusal of set_paragraph_text for a paragraph that holds a content
    control, on a closed file and on a document open in Word alike."""
    what = f"the content control {name!r}" if name else "a content control"
    if shown:
        what += f" (showing {shown!r})"
    return (f"paragraph {index} holds {what}. set_paragraph_text does not change a content control, and "
            "rewriting the paragraph would leave or lose the control's text. Nothing was changed. Change the "
            "control with word_media set_content_control or set_form_fields, which also write the value it is "
            "bound to, and the words beside it with search_and_replace.")


def _kept_content_refusal(p: etree._Element, index: int) -> str | None:
    """The refusal for a paragraph holding something set_paragraph_text would
    leave beside the new text or lose: a content control anywhere in it (one
    inside a text box or a tracked insertion too, and an empty one), a text
    box its runs carry, or any other element holding text the swap does not
    rewrite (a simple field, tracked deleted or moved text, a smart tag,
    custom XML, an equation). None when the swap replaces everything."""
    from ..core import boundstore

    for child in p:
        if not isinstance(child.tag, str) or child.tag in _INERT:
            continue
        sdt = child if child.tag == qn("w:sdt") else next(child.iter(qn("w:sdt")), None)
        if sdt is not None:
            pr = sdt.find(qn("w:sdtPr"))
            name = next((el.get(qn("w:val")) for el in ((pr.find(qn("w:alias")), pr.find(qn("w:tag")))
                         if pr is not None else ()) if el is not None and el.get(qn("w:val"))), None)
            return control_refusal(index, name, boundstore.shown_text(sdt))
        if child.tag in _REWRITTEN:
            box = next(child.iter(qn("w:txbxContent")), None)
            if box is not None and _holds_text(box):
                return (f"paragraph {index} carries a text box, which rewriting the paragraph would delete "
                        "with its text. Nothing was changed. Change the paragraph's words with "
                        "search_and_replace.")
            continue
        if not _holds_text(child):
            continue
        local = etree.QName(child).localname
        kind = _KEPT_KINDS.get(local, "other content")
        if local in _TRACKED_KINDS:
            return (f"paragraph {index} holds {kind}, which rewriting the paragraph would leave behind as a "
                    "tracked change. Nothing was changed. Accept or reject the paragraph's tracked changes "
                    "first (word_review resolve_revisions), or change its words with search_and_replace.")
        return (f"paragraph {index} holds {kind}, which set_paragraph_text does not replace, so its text "
                "would stay beside the new text. Nothing was changed. Change the paragraph's words with "
                "search_and_replace.")
    return None


_FLDCHAR, _FLDCHAR_TYPE, _TXBX_CONTENT, _PARA = (qn("w:fldChar"), qn("w:fldCharType"), qn("w:txbxContent"),
                                                 qn("w:p"))


def spanning_field_refusal(body: etree._Element, p: etree._Element, index: int) -> str | None:
    """The refusal of set_paragraph_text for a paragraph that is part of a
    field whose result runs over more than one paragraph (a table of
    contents, of figures or of authorities, an index, or any field whose
    result holds paragraph breaks): the paragraph with its begin, the one
    with its end, or one between them. Rewriting it cuts the field: Word
    then shows the field's code as text, and on a document open in Word
    the whole field went, with the paragraphs it held. A field that begins
    and ends in one paragraph is replaced with the rest of it, as before; a
    begin with no end, or an end with no begin, spans nothing. Text-box
    paragraphs are a story of their own and left out. The same check runs
    on a closed file and, on Word's XML of it, on a document open in Word."""
    paras = [el for el in body.iter(_PARA)
             if not any(a.tag == _TXBX_CONTENT for a in el.iterancestors())]
    order = {el: n for n, el in enumerate(paras)}
    target = order.get(p)
    if target is None:
        return None
    open_at: list[int] = []
    for fc in body.iter(_FLDCHAR):
        at = order.get(next(fc.iterancestors(_PARA), None))
        if at is None:
            continue  # in a text box: a story of its own
        kind = fc.get(_FLDCHAR_TYPE)
        if kind == "begin":
            open_at.append(at)
        elif kind == "end" and open_at:
            first = open_at.pop()
            if first != at and first <= target <= at:
                return (f"paragraph {index} is part of a field whose result runs over more than one "
                        "paragraph, such as a table of contents, of figures or of authorities, or an "
                        "index. Rewriting the paragraph would cut the field, and Word would then show "
                        "the field's code as text or drop the paragraphs around it. Nothing was "
                        "changed. To change what the field shows, change what it is made from (the "
                        "headings or captions it lists) and update the field in Word, or on the closed "
                        "file with word_app com_refresh_fields.")
        if at > target and not open_at:
            break
    return None


def replace_paragraph_text(
    pkg: DocxPackage, index: int, new_text: str, *, expect: str | None = None
) -> dict:
    """Swap a paragraph's entire text, keeping its style and first run's format.

    expect guards against stale indices (indices shift after insert/delete
    operations): when given, the paragraph's CURRENT text must contain it or
    the call refuses with nothing changed. The old text is always returned
    as replaced_text so callers can verify the right paragraph was hit."""
    p = _body_paragraph(pkg, index)
    from .read import paragraph_text

    current = paragraph_text(p)
    if expect is not None and expect not in current:
        raise GuardTripped(
            f"paragraph {index} does not contain the expected text "
            f"{expect[:80]!r}; its current text begins: {current[:120]!r}. "
            "Paragraph indices shift after insert/delete operations - "
            "re-read with get_text, or use search_and_replace for "
            "text-anchored replacement. Nothing was changed."
        )
    # The swap takes out the runs, links and tracked insertions; anything else
    # that holds text would stay beside the new text or go with no word, so
    # the call refuses before it changes anything.
    refusal = _kept_content_refusal(p, index) or spanning_field_refusal(pkg.body(), p, index)
    if refusal:
        raise UnsupportedStructure(refusal)
    first_rpr = None
    first_run = p.find(qn("w:r"))
    if first_run is not None:
        rpr = first_run.find(qn("w:rPr"))
        if rpr is not None:
            first_rpr = copy.deepcopy(rpr)
    _take_out_text(p)
    run = etree.SubElement(p, qn("w:r"))
    if first_rpr is not None:
        run.append(first_rpr)
    t = etree.SubElement(run, qn("w:t"))
    t.text = new_text
    _runmap._preserve_space(t)
    pkg.mark_dirty()
    from .notes import purge_orphans

    purged = purge_orphans(pkg)["purged"]
    result = {"replaced_paragraph": index, "replaced_text": current}
    if purged:
        result["note_definitions_purged"] = purged
    return result


def add_heading(
    pkg: DocxPackage,
    text: str,
    level: int = 1,
    *,
    after_index: int | None = None,
    after_anchor: str | None = None,
    at_end: bool = False,
) -> dict:
    if not 1 <= level <= 9:
        raise WordMcpError("heading level must be 1-9")
    style_id = ensure_heading_style(pkg, level)
    return insert_paragraphs(
        pkg,
        [{"text": text, "style": style_id}],
        after_index=after_index,
        after_anchor=after_anchor,
        at_end=at_end,
    )


def add_page_break(pkg: DocxPackage, *, after_index: int) -> dict:
    p = _body_paragraph(pkg, after_index)
    new_p = etree.Element(qn("w:p"))
    run = etree.SubElement(new_p, qn("w:r"))
    etree.SubElement(run, qn("w:br")).set(qn("w:type"), "page")
    p.addnext(new_p)
    pkg.mark_dirty()
    return {"page_break_after": after_index}


# ---------------------------------------------------------------- formatting

_TOGGLES = {"bold": "w:b", "italic": "w:i", "underline": "w:u", "strike": "w:strike"}

_CHAR_FMT_KEYS = set(_TOGGLES) | {
    "font", "size_pt", "color", "highlight", "superscript", "subscript",
    "small_caps", "all_caps", "hidden", "double_strike", "char_spacing_pt",
    "kerning_pt", "position_pt", "language", "east_asian_language",
}

_PARA_FMT_KEYS = {
    "alignment", "space_before_pt", "space_after_pt", "line_spacing",
    "indent_left_pt", "indent_right_pt", "first_line_indent_pt",
    "keep_with_next", "keep_lines_together", "page_break_before",
    "widow_control", "shading", "borders", "tab_stops", "outline_level",
}

# CT_PPr child sequence (python-docx _tag_seq, abridged to what we write).
_PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]

# CT_RPr child sequence (the schema order Word writes and strict OOXML
# validators enforce).
_RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath",
]


def _ppr_get_or_add(ppr, local: str):
    existing = ppr.find(qn(f"w:{local}"))
    if existing is not None:
        return existing
    el = etree.Element(qn(f"w:{local}"))
    my_rank = _PPR_ORDER.index(local)
    for child in ppr:
        name = etree.QName(child).localname
        if name in _PPR_ORDER and _PPR_ORDER.index(name) > my_rank:
            child.addprevious(el)
            return el
    ppr.append(el)
    return el


def _rpr_get_or_add(rpr, local: str):
    """Get an rPr child, or create it in CT_RPr schema position. Appending
    new children produced rPr elements that Word tolerates but a strict
    OOXML validator rejects."""
    existing = rpr.find(qn(f"w:{local}"))
    if existing is not None:
        return existing
    el = etree.Element(qn(f"w:{local}"))
    my_rank = _RPR_ORDER.index(local) if local in _RPR_ORDER else len(_RPR_ORDER)
    for child in rpr:
        name = etree.QName(child).localname
        if name in _RPR_ORDER and _RPR_ORDER.index(name) > my_rank:
            child.addprevious(el)
            return el
    rpr.append(el)
    return el


def _sort_rpr(rpr) -> None:
    """Put an existing rPr's children back into schema order. Skipped when
    a child is not in the table (extension elements have no defined slot
    here and reordering around them is riskier than leaving them be)."""
    children = list(rpr)
    names = [etree.QName(c).localname for c in children]
    if any(n not in _RPR_ORDER for n in names):
        return
    ranks = [_RPR_ORDER.index(n) for n in names]
    if ranks == sorted(ranks):
        return
    for child in sorted(children, key=lambda c: _RPR_ORDER.index(etree.QName(c).localname)):
        rpr.append(child)


def _check_keys(fmt: dict, allowed: set, what: str) -> None:
    unknown = set(fmt) - allowed
    if unknown:
        raise WordMcpError(
            f"unknown {what} key(s) {sorted(unknown)}; "
            f"allowed: {sorted(allowed)}"
        )


#: Formatting keys whose value is a number of points. A value sent as text
#: used to be repeated, not read: `"14" * 2` is "1414", so size_pt "14" wrote
#: a 707 pt font, and "14pt" answered int() of '14pt14pt'.
POINT_KEYS = ("size_pt", "char_spacing_pt", "kerning_pt", "position_pt",
              "space_before_pt", "space_after_pt", "indent_left_pt",
              "indent_right_pt", "first_line_indent_pt")

_POINTS_TEXT = re.compile(r"\s*([+-]?\d+(?:\.\d+)?)\s*(?:pt)?\s*", re.IGNORECASE)


def _plain_number(x: float):
    """28.0 reads as 28; 11.5 stays 11.5."""
    return int(x) if float(x).is_integer() else float(x)


#: Word's own limits, in points. A page, a margin, an indent, a tab stop or
#: a column is at most 22 inches (1584 pt); a font size is 1 to 1638 pt.
PAGE_PT_MAX = 1584
SIZE_PT_MIN, SIZE_PT_MAX = 1, 1638


def _shown(value) -> str:
    """The value as the caller sent it, cut short if it is long."""
    text = repr(value)
    return text if len(text) <= 40 else text[:37] + "..."


def as_points(key: str, value, low: float | None = None, high: float | None = None):
    """A number of points from a number, or from text that is one with an
    optional "pt" unit ("14", "14pt", " 14.5 PT "). Anything else refuses in
    plain words, naming the key; so does a number outside low..high when
    the bounds are given."""
    points = None
    if isinstance(value, str):
        m = _POINTS_TEXT.fullmatch(value)
        if m:
            points = _plain_number(float(m.group(1)))
    elif isinstance(value, (int, float)) and not isinstance(value, bool):
        if value == value and value not in (float("inf"), float("-inf")):
            points = value
    if points is None:
        raise WordMcpError(
            f"{key} must be a number of points (for example 12 or 11.5), got {_shown(value)}")
    if low is not None and high is not None and not low <= points <= high:
        raise WordMcpError(
            f"{key} must be from {low:g} to {high:g} points (Word's limits), got {_shown(value)}")
    return points


def coerce_point_texts(fmt: dict) -> dict:
    """A copy of a formatting dict with every points value that arrived as
    text ("14pt") turned into its number. A value that is not a number of
    points is left as it is, for the key's own check to refuse."""
    out = dict(fmt)
    for key in POINT_KEYS:
        v = out.get(key)
        if isinstance(v, str) and _POINTS_TEXT.fullmatch(v):
            out[key] = as_points(key, v)
    return out


#: The character-formatting keys that are points, with Word's limits.
CHAR_POINT_LIMITS = {
    "size_pt": (SIZE_PT_MIN, SIZE_PT_MAX),
    "char_spacing_pt": (-PAGE_PT_MAX, PAGE_PT_MAX),
    "kerning_pt": (0, SIZE_PT_MAX),
    "position_pt": (-PAGE_PT_MAX, PAGE_PT_MAX),
}


def check_char_points(fmt: dict) -> dict:
    """The character-formatting dict with its points keys as numbers (text
    such as "14pt" read; anything that is no number of points, or is
    outside Word's limits, refused). The file route (_apply_fmt) and the
    live route share it."""
    if not any(k in fmt for k in CHAR_POINT_LIMITS):
        return fmt
    out = dict(fmt)
    for key, (low, high) in CHAR_POINT_LIMITS.items():
        if key in out:
            out[key] = as_points(key, out[key], low, high)
    return out


def _make_rpr(fmt: dict, *, explicit_off: bool = False) -> etree._Element:
    rpr = etree.Element(qn("w:rPr"))
    _apply_fmt(rpr, fmt, explicit_off=explicit_off)
    return rpr


def _apply_fmt(
    rpr: etree._Element, fmt: dict, *, explicit_off: bool = False
) -> None:
    """Apply formatting keys to an rPr. Children are created in CT_RPr
    schema order, and an rPr that is already out of order is sorted on the
    way in: Word tolerates any order, strict OOXML
    validators and other consumers do not.

    explicit_off writes the off form of a toggle (w:val="0", w:u val="none")
    instead of removing the element. Direct run formatting removes, so the
    run falls back to its style; a STYLE definition must state the off, or
    it inherits the property from its parent and the call is a silent no-op."""
    _check_keys(fmt, _CHAR_FMT_KEYS, "character-formatting")
    fmt = check_char_points(fmt)
    _sort_rpr(rpr)
    for key, tag in _TOGGLES.items():
        if key in fmt:
            el = rpr.find(qn(tag))
            if fmt[key]:
                if el is None:
                    el = _rpr_get_or_add(rpr, tag[2:])
                if key == "underline":
                    el.set(qn("w:val"), "single")
                else:
                    el.attrib.pop(qn("w:val"), None)
            elif explicit_off:
                if el is None:
                    el = _rpr_get_or_add(rpr, tag[2:])
                el.set(qn("w:val"), "none" if key == "underline" else "0")
            elif el is not None:
                rpr.remove(el)
    if "font" in fmt:
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = _rpr_get_or_add(rpr, "rFonts")
        for attr in ("w:ascii", "w:hAnsi", "w:cs"):
            rfonts.set(qn(attr), fmt["font"])
        # a theme font attribute beside a named font wins in Word, so a
        # heading styled from the theme kept rendering in the theme font.
        drop_theme_fonts(rfonts)
    if "size_pt" in fmt:
        for tag in ("w:sz", "w:szCs"):
            el = rpr.find(qn(tag))
            if el is None:
                el = _rpr_get_or_add(rpr, tag[2:])
            el.set(qn("w:val"), str(int(fmt["size_pt"] * 2)))
    if "color" in fmt:
        el = rpr.find(qn("w:color"))
        if el is None:
            el = _rpr_get_or_add(rpr, "color")
        from ..core.colors import hex6

        el.set(qn("w:val"), hex6(fmt["color"], allow_auto=True))
        # The same class: a theme colour beside the value wins in Word.
        for attr in ("w:themeColor", "w:themeTint", "w:themeShade"):
            el.attrib.pop(qn(attr), None)
    if "highlight" in fmt:
        el = rpr.find(qn("w:highlight"))
        if el is None:
            el = _rpr_get_or_add(rpr, "highlight")
        el.set(qn("w:val"), fmt["highlight"])
    for key, tag in (
        ("small_caps", "w:smallCaps"),
        ("all_caps", "w:caps"),
        ("hidden", "w:vanish"),
        ("double_strike", "w:dstrike"),
    ):
        if key in fmt:
            el = rpr.find(qn(tag))
            if fmt[key]:
                if el is None:
                    el = _rpr_get_or_add(rpr, tag[2:])
                el.attrib.pop(qn("w:val"), None)
            elif explicit_off:
                if el is None:
                    el = _rpr_get_or_add(rpr, tag[2:])
                el.set(qn("w:val"), "0")
            elif el is not None:
                rpr.remove(el)
    if "char_spacing_pt" in fmt:
        el = rpr.find(qn("w:spacing"))
        if el is None:
            el = _rpr_get_or_add(rpr, "spacing")
        el.set(qn("w:val"), str(int(fmt["char_spacing_pt"] * 20)))
    if "kerning_pt" in fmt:
        el = rpr.find(qn("w:kern"))
        if el is None:
            el = _rpr_get_or_add(rpr, "kern")
        el.set(qn("w:val"), str(int(fmt["kerning_pt"] * 2)))
    if "position_pt" in fmt:
        el = rpr.find(qn("w:position"))
        if el is None:
            el = _rpr_get_or_add(rpr, "position")
        el.set(qn("w:val"), str(int(fmt["position_pt"] * 2)))
    if "language" in fmt or "east_asian_language" in fmt:
        el = rpr.find(qn("w:lang"))
        if el is None:
            el = _rpr_get_or_add(rpr, "lang")
        if fmt.get("language"):
            el.set(qn("w:val"), fmt["language"])
        if fmt.get("east_asian_language"):
            el.set(qn("w:eastAsia"), fmt["east_asian_language"])
    if "superscript" in fmt or "subscript" in fmt:
        if fmt.get("superscript") and fmt.get("subscript"):
            raise WordMcpError(
                "superscript and subscript are mutually exclusive; pass one"
            )
        el = rpr.find(qn("w:vertAlign"))
        if el is None:
            el = _rpr_get_or_add(rpr, "vertAlign")
        el.set(
            qn("w:val"),
            "superscript" if fmt.get("superscript") else "subscript",
        )


def text_matches(pkg: DocxPackage, find: str) -> list[tuple]:
    """Every match of find in document order, body and table cells alike:
    [(paragraph element, body index or None, start, end)]. The one matcher
    behind the find-addressed ops, so their counts agree."""
    _keepalive = [(el, idx) for kind, idx, el in body_items(pkg) if kind == "paragraph"]
    body_idx = {id(el): idx for el, idx in _keepalive}
    out = []
    for p in pkg.root().iter(qn("w:p")):
        text, _ = _runmap.build_map(p)
        for m in re.finditer(re.escape(find), text):
            out.append((p, body_idx.get(id(p)), m.start(), m.end()))
    del _keepalive
    return out


def require_unique(pkg: DocxPackage, find: str, occurrence, *, what: str = "find") -> int:
    """The occurrence to act on. Given, it is used as is. Omitted, the
    text must match exactly once: several matches refuse AMBIGUOUS_LOCATION
    listing every candidate (the rule the server instructions state), where
    the op used to act on the first one silently."""
    if occurrence is not None:
        return occurrence
    matches = text_matches(pkg, find)
    if len(matches) > 1:
        raise ambiguous_text(find, matches, what=what)
    return 1


def match_entry(n: int, p, idx, start: int, end: int) -> dict:
    """One match as the ambiguity refusal and the results list it: its
    occurrence number, where it is, and the words around it."""
    text, _ = _runmap.build_map(p)
    lo, hi = max(0, start - 30), min(len(text), end + 30)
    entry = {"occurrence": n, "context": ("..." if lo else "") + text[lo:hi]
             + ("..." if hi < len(text) else "")}
    if idx is not None:
        entry["paragraph"] = idx
    else:
        entry["location"] = "table cell"
    return entry


def ambiguous_text(find: str, matches: list[tuple], *, what: str = "find"):
    from ..core.errors import AmbiguousTarget

    listed = [match_entry(n, p, idx, start, end)
              for n, (p, idx, start, end) in enumerate(matches[:25], start=1)]
    # the model answered this refusal by picking an
    # occurrence itself and told the user nothing; it now says to ask.
    exc = AmbiguousTarget(
        f"{what} {find!r} matches {len(matches)} places; pass occurrence "
        "(1-based, document order) to pick one"
        + (", or occurrence='all'" if what == "find" else "")
        + ". If the user's words do not say which one, ask the user before "
        "choosing; the places are listed in error.matches"
    )
    exc.matches = listed
    return exc


def format_text(
    pkg: DocxPackage,
    *,
    paragraph_index: int | None = None,
    find: str | None = None,
    occurrence: int | str | None = 1,
    formatting: dict,
) -> dict:
    """Character-range formatting. Target either (paragraph_index + find) to
    format a substring, paragraph_index alone to format the whole paragraph,
    or find alone (searches the whole body; `occurrence` picks which match,
    'all' takes every match, and None refuses an ambiguous find)."""
    if find is None and paragraph_index is None:
        raise WordMcpError("need paragraph_index, find, or both")
    if occurrence is None or occurrence == "all":
        if find is None:
            occurrence = 1
        else:
            if paragraph_index is not None:
                p = _body_paragraph(pkg, paragraph_index)
                text, _ = _runmap.build_map(p)
                spans = [(p, paragraph_index, m.start(), m.end())
                         for m in re.finditer(re.escape(find), text)]
            else:
                spans = text_matches(pkg, find)
            if occurrence is None and len(spans) > 1:
                raise ambiguous_text(find, spans)
            if occurrence == "all" and spans:
                _check_keys(formatting, _CHAR_FMT_KEYS, "character-formatting")
                done = []
                for p, idx, start, end in spans:
                    for run in _runmap.split_for_range(p, start, end):
                        rpr = run.find(qn("w:rPr"))
                        if rpr is None:
                            rpr = etree.Element(qn("w:rPr"))
                            run.insert(0, rpr)
                        _apply_fmt(rpr, formatting)
                    loc = {"start": start, "end": end}
                    if idx is not None:
                        loc["paragraph"] = idx
                    else:
                        loc["location"] = "table cell"
                    done.append(loc)
                pkg.mark_dirty()
                return {"formatted": done, "count": len(done)}
            occurrence = 1

    if paragraph_index is not None:
        candidates: list[tuple[etree._Element, int | None]] = [
            (_body_paragraph(pkg, paragraph_index), paragraph_index)
        ]
    else:
        # Document order, INCLUDING paragraphs inside table cells (and any
        # other nested containers in document.xml). The body elements MUST
        # stay referenced while their id()s are looked up: lxml proxies are
        # ephemeral, and without the keepalive a recycled proxy address maps
        # a body paragraph to the wrong index (or to "table cell").
        _keepalive = [
            (el, idx) for kind, idx, el in body_items(pkg) if kind == "paragraph"
        ]
        body_idx = {id(el): idx for el, idx in _keepalive}
        candidates = [
            (p, body_idx.get(id(p))) for p in pkg.root().iter(qn("w:p"))
        ]
        del _keepalive

    seen = 0
    for p, idx in candidates:
        text, _ = _runmap.build_map(p)
        if find is None:
            spans = [(0, len(text))] if text else []
        else:
            spans = [
                (m.start(), m.end())
                for m in re.finditer(re.escape(find), text)
            ]
        for span in spans:
            seen += 1
            if seen == occurrence:
                runs = _runmap.split_for_range(p, span[0], span[1])
                for run in runs:
                    rpr = run.find(qn("w:rPr"))
                    if rpr is None:
                        rpr = etree.Element(qn("w:rPr"))
                        run.insert(0, rpr)
                    _apply_fmt(rpr, formatting)
                pkg.mark_dirty()
                loc: dict = {"start": span[0], "end": span[1]}
                if idx is not None:
                    loc["paragraph"] = idx
                else:
                    loc["location"] = "table cell"
                # say WHICH text changed, not only
                # an index, and list the matches left as they were.
                loc["where"] = f"body paragraph {idx}" if idx is not None else "a table cell"
                loc["paragraph_text"] = _snippet(text)
                out = {"formatted": loc}
                if find is not None and paragraph_index is None:
                    others = [match_entry(n, mp, midx, ms, me)
                              for n, (mp, midx, ms, me) in enumerate(_all_matches(candidates, find), start=1)
                              if n != occurrence]
                    if others:
                        out["other_matches_unchanged"] = others[:25]
                        out["note"] = (f"{find!r} also appears in {len(others)} other place(s), "
                                       "left unchanged (listed); tell the user if they may have meant one of them")
                return out
    raise TargetNotFound(
        f"occurrence {occurrence} of {find!r} not found"
        + (
            f" in paragraph {paragraph_index}"
            if paragraph_index is not None
            else " anywhere in the document (body and table cells searched)"
        )
    )


def _snippet(text: str, limit: int = 80) -> str:
    return text if len(text) <= limit else text[:limit - 3] + "..."


def _all_matches(candidates, find: str) -> list[tuple]:
    out = []
    for p, idx in candidates:
        text, _ = _runmap.build_map(p)
        out += [(p, idx, m.start(), m.end()) for m in re.finditer(re.escape(find), text)]
    return out


def format_paragraphs(
    pkg: DocxPackage,
    indices: list[int],
    formatting: dict,
    *,
    include_paragraph_mark: bool = True,
) -> dict:
    """Apply character formatting to WHOLE paragraphs addressed by index,
    paragraph mark included. This is the no-unique-find-string route:
    de-italicising headings whose text also occurs in running prose."""
    _check_keys(formatting, _CHAR_FMT_KEYS, "character-formatting")
    done: list[int] = []
    runs_touched = 0
    for index in indices:
        p = _body_paragraph(pkg, index)
        ppr = p.find(qn("w:pPr"))
        for r in p.iter(qn("w:r")):
            if r.getparent() is ppr:
                continue  # the paragraph-mark holder is not a run
            if _runmap._in_textbox(r, p):
                continue  # text boxes are a separate story
            rpr = r.find(qn("w:rPr"))
            if rpr is None:
                rpr = etree.Element(qn("w:rPr"))
                r.insert(0, rpr)
            _apply_fmt(rpr, formatting)
            runs_touched += 1
        if include_paragraph_mark:
            if ppr is None:
                ppr = etree.Element(qn("w:pPr"))
                p.insert(0, ppr)
            _apply_fmt(_ppr_get_or_add(ppr, "rPr"), formatting)
        done.append(index)
    pkg.mark_dirty()
    return {"formatted_paragraphs": done, "runs_formatted": runs_touched}


_ALIGN = {"left": "left", "center": "center", "right": "right", "justify": "both"}

# Numeric bounds mirroring Word's own UI limits (Word caps spacing and
# indents at 1584pt / 22in and line-spacing multiples at 132). Out-of-range
# values used to ride through into undefined rendering:
# negative indents, 99999pt spacing.
_PT_MAX = 1584.0
_LINE_SPACING_MIN, _LINE_SPACING_MAX = 0.06, 132.0


def _num_ok(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


_TAB_KEYS = ("position_pt", "alignment", "leader")


def tab_stop_positions(stops) -> list:
    """Each tab stop's position as a number of points, checked: a list of
    {position_pt, alignment?, leader?}, the position a number of points
    (text such as "72pt" is read) within Word's -1584 to 1584."""
    if not isinstance(stops, list):
        raise WordMcpError(
            "tab_stops takes a list of {position_pt, alignment?, leader?} objects")
    out = []
    for i, stop in enumerate(stops):
        if not isinstance(stop, dict) or "position_pt" not in stop:
            raise WordMcpError(
                f"tab_stops[{i}] needs position_pt (a number of points); each "
                "stop is {position_pt, alignment?, leader?}")
        unknown = sorted(set(stop) - set(_TAB_KEYS))
        if unknown:
            raise WordMcpError(
                f"tab_stops[{i}] has unknown key(s) {unknown}; a stop takes "
                "position_pt, alignment and leader")
        out.append(as_points(f"tab_stops[{i}].position_pt", stop["position_pt"],
                             -PAGE_PT_MAX, PAGE_PT_MAX))
    return out


def validate_paragraph_numeric(formatting: dict) -> None:
    """Range-check the numeric paragraph-formatting keys; raises with the
    valid bounds named. Shared by the file and live paths."""
    if "tab_stops" in formatting:
        tab_stop_positions(formatting["tab_stops"])
    for key in ("space_before_pt", "space_after_pt"):
        if key in formatting:
            v = formatting[key]
            if not _num_ok(v) or not 0 <= v <= _PT_MAX:
                raise WordMcpError(
                    f"{key} must be a number from 0 to {_PT_MAX:.0f}pt "
                    f"(Word's maximum), got {v!r}"
                )
    if "line_spacing" in formatting:
        v = formatting["line_spacing"]
        if not _num_ok(v) or not (
            _LINE_SPACING_MIN <= v <= _LINE_SPACING_MAX
        ):
            raise WordMcpError(
                "line_spacing is a multiple of single spacing (1 = single, "
                f"2 = double) from {_LINE_SPACING_MIN} to "
                f"{_LINE_SPACING_MAX:.0f} (Word's maximum), got {v!r}"
            )
    for key in ("indent_left_pt", "indent_right_pt"):
        if key in formatting:
            v = formatting[key]
            if not _num_ok(v) or not 0 <= v <= _PT_MAX:
                raise WordMcpError(
                    f"{key} must be a number from 0 to {_PT_MAX:.0f}pt; "
                    f"got {v!r} (negative indents are refused; for a "
                    "hanging indent use a negative first_line_indent_pt)"
                )
    if "first_line_indent_pt" in formatting:
        v = formatting["first_line_indent_pt"]
        if not _num_ok(v) or not -_PT_MAX <= v <= _PT_MAX:
            raise WordMcpError(
                f"first_line_indent_pt must be a number from "
                f"-{_PT_MAX:.0f} to {_PT_MAX:.0f}pt (negative = hanging "
                f"indent), got {v!r}"
            )


def validate_paragraph_format(formatting: dict) -> None:
    """Reject an unknown or out-of-range paragraph-formatting key.

    Split out of set_paragraph_format so insert_paragraphs can take the
    SAME vocabulary per item and refuse it the same way; two copies of a
    key list is how a tool ends up accepting a key that does nothing."""
    _check_keys(formatting, _PARA_FMT_KEYS, "paragraph-formatting")
    validate_paragraph_numeric(formatting)
    if "outline_level" in formatting:
        lvl = formatting["outline_level"]
        if lvl is not None and (
            isinstance(lvl, bool) or not isinstance(lvl, int)
            or not 0 <= lvl <= 8
        ):
            raise WordMcpError(
                "outline_level must be an integer 0-8 (0 = top level, as in "
                "Heading 1) or null to remove the direct outlineLvl override"
            )


def apply_paragraph_format(p: etree._Element, formatting: dict) -> None:
    """Write one paragraph's direct pPr from the formatting dict.

    Element-level, so it serves both the batch tool (by index) and
    insert_paragraphs (on an element that is not in the body yet).
    Callers validate first; see validate_paragraph_format."""
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = etree.Element(qn("w:pPr"))
        p.insert(0, ppr)
    if "alignment" in formatting:
        val = _ALIGN.get(formatting["alignment"])
        if val is None:
            raise WordMcpError(f"alignment must be one of {list(_ALIGN)}")
        _ppr_get_or_add(ppr, "jc").set(qn("w:val"), val)
    for key, tag in (
        ("keep_lines_together", "keepLines"),
        ("page_break_before", "pageBreakBefore"),
    ):
        if key in formatting:
            el = ppr.find(qn(f"w:{tag}"))
            if formatting[key] and el is None:
                _ppr_get_or_add(ppr, tag)
            elif not formatting[key] and el is not None:
                ppr.remove(el)
    if "widow_control" in formatting:
        el = _ppr_get_or_add(ppr, "widowControl")
        el.set(qn("w:val"), "1" if formatting["widow_control"] else "0")
    if "outline_level" in formatting:
        lvl = formatting["outline_level"]
        if lvl is None:
            existing = ppr.find(qn("w:outlineLvl"))
            if existing is not None:
                ppr.remove(existing)
        else:
            _ppr_get_or_add(ppr, "outlineLvl").set(qn("w:val"), str(lvl))
    if "shading" in formatting:
        shd = _ppr_get_or_add(ppr, "shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        from ..core.colors import hex6

        shd.set(qn("w:fill"), hex6(formatting["shading"], what="shading"))
    if "borders" in formatting:
        spec = formatting["borders"]
        sides = (
            ["top", "bottom", "left", "right"]
            if spec in (True, "all")
            else list(spec)
        )
        bad = set(sides) - {"top", "bottom", "left", "right", "between", "bar"}
        if bad:
            raise WordMcpError(f"unknown border side(s): {sorted(bad)}")
        pbdr = _ppr_get_or_add(ppr, "pBdr")
        for child in list(pbdr):
            pbdr.remove(child)
        for side in ("top", "left", "bottom", "right", "between", "bar"):
            if side in sides:
                b = etree.SubElement(pbdr, qn(f"w:{side}"))
                b.set(qn("w:val"), "single")
                b.set(qn("w:sz"), "4")
                b.set(qn("w:space"), "4")
                b.set(qn("w:color"), "auto")
    if "tab_stops" in formatting:
        tabs = _ppr_get_or_add(ppr, "tabs")
        for child in list(tabs):
            tabs.remove(child)
        leaders = {"none", "dot", "hyphen", "underscore", "middleDot"}
        aligns = {"left", "center", "right", "decimal", "bar"}
        positions = tab_stop_positions(formatting["tab_stops"])
        for stop, position in zip(formatting["tab_stops"], positions):
            align = stop.get("alignment", "left")
            leader = stop.get("leader", "none")
            if align not in aligns:
                raise WordMcpError(f"tab alignment must be one of {sorted(aligns)}")
            if leader not in leaders:
                raise WordMcpError(f"tab leader must be one of {sorted(leaders)}")
            t = etree.SubElement(tabs, qn("w:tab"))
            t.set(qn("w:val"), align)
            if leader != "none":
                t.set(qn("w:leader"), leader)
            t.set(qn("w:pos"), str(int(position * 20)))
    if any(
        k in formatting
        for k in ("space_before_pt", "space_after_pt", "line_spacing")
    ):
        spacing = _ppr_get_or_add(ppr, "spacing")
        if "space_before_pt" in formatting:
            spacing.set(
                qn("w:before"), str(int(formatting["space_before_pt"] * 20))
            )
        if "space_after_pt" in formatting:
            spacing.set(
                qn("w:after"), str(int(formatting["space_after_pt"] * 20))
            )
        if "line_spacing" in formatting:
            spacing.set(
                qn("w:line"), str(int(formatting["line_spacing"] * 240))
            )
            spacing.set(qn("w:lineRule"), "auto")
    if any(
        k in formatting
        for k in ("indent_left_pt", "indent_right_pt", "first_line_indent_pt")
    ):
        ind = _ppr_get_or_add(ppr, "ind")
        if "indent_left_pt" in formatting:
            ind.set(qn("w:left"), str(int(formatting["indent_left_pt"] * 20)))
        if "indent_right_pt" in formatting:
            ind.set(qn("w:right"), str(int(formatting["indent_right_pt"] * 20)))
        if "first_line_indent_pt" in formatting:
            val = formatting["first_line_indent_pt"]
            # firstLine and hanging are the two halves of one setting and
            # hanging wins when both are present, so writing one must
            # clear the other or a pre-existing hanging indent survives a
            # first_line_indent_pt of 0.
            if val >= 0:
                ind.set(qn("w:firstLine"), str(int(val * 20)))
                ind.attrib.pop(qn("w:hanging"), None)
            else:
                ind.set(qn("w:hanging"), str(int(-val * 20)))
                ind.attrib.pop(qn("w:firstLine"), None)
    if "keep_with_next" in formatting:
        kn = ppr.find(qn("w:keepNext"))
        if formatting["keep_with_next"] and kn is None:
            etree.SubElement(ppr, qn("w:keepNext"))
        elif not formatting["keep_with_next"] and kn is not None:
            ppr.remove(kn)


def set_paragraph_format(
    pkg: DocxPackage, indices: list[int], formatting: dict
) -> dict:
    """Paragraph-level formatting for a batch of paragraphs. Keys: alignment,
    space_before_pt, space_after_pt, line_spacing, indent_left_pt,
    indent_right_pt, first_line_indent_pt, keep_with_next, outline_level.

    outline_level (0-8, or None to REMOVE the direct override) writes
    w:outlineLvl WITHOUT touching the paragraph's style or visual
    formatting. This is how academic templates express heading hierarchy on
    Normal-styled paragraphs with direct formatting — Word's navigation pane
    and TOC field harvesting (the \\o switch) honor outlineLvl, so setting it
    here is what puts such headings into the outline and the TOC, where
    apply_style('Heading N') would wreck the template's look. 0 is the top
    level (Heading 1 equivalent); body text simply has no outlineLvl."""
    validate_paragraph_format(formatting)
    for index in indices:
        apply_paragraph_format(_body_paragraph(pkg, index), formatting)
    pkg.mark_dirty()
    return {"formatted_paragraphs": indices}


_HEADING_SIZES_PT = {1: 16, 2: 14, 3: 13, 4: 12, 5: 12, 6: 12, 7: 12, 8: 12, 9: 12}


def ensure_heading_style(pkg: DocxPackage, level: int) -> str:
    """Return the styleId for heading `level`, creating the definition if the
    document lacks it. Word renders a pStyle reference to an undefined style as
    Normal text, so inserting headings without this is a silent failure."""
    from .read import list_styles
    from .styleident import identity, style_id

    # The document's own Heading style first, by name (a localized
    # file calls it "berschrift1" or "1").
    own = identity(pkg).id_of(f"heading{level}")
    if own is not None:
        return own
    styles = list_styles(pkg)
    for s in styles:
        if s["id"] == f"Heading{level}" or (s["name"] or "").lower() == f"heading {level}":
            return s["id"]
    normal = style_id(pkg, "normal")
    root = pkg.root("word/styles.xml")
    style = etree.SubElement(root, qn("w:style"))
    style.set(qn("w:type"), "paragraph")
    style.set(qn("w:styleId"), f"Heading{level}")
    etree.SubElement(style, qn("w:name")).set(qn("w:val"), f"heading {level}")
    etree.SubElement(style, qn("w:basedOn")).set(qn("w:val"), normal)
    etree.SubElement(style, qn("w:next")).set(qn("w:val"), normal)
    ppr = etree.SubElement(style, qn("w:pPr"))
    etree.SubElement(ppr, qn("w:keepNext"))
    spacing = etree.SubElement(ppr, qn("w:spacing"))
    spacing.set(qn("w:before"), "240")
    spacing.set(qn("w:after"), "60")
    etree.SubElement(ppr, qn("w:outlineLvl")).set(qn("w:val"), str(level - 1))
    rpr = etree.SubElement(style, qn("w:rPr"))
    etree.SubElement(rpr, qn("w:b"))
    sz = str(_HEADING_SIZES_PT[level] * 2)
    etree.SubElement(rpr, qn("w:sz")).set(qn("w:val"), sz)
    etree.SubElement(rpr, qn("w:szCs")).set(qn("w:val"), sz)
    pkg.mark_dirty("word/styles.xml")
    return f"Heading{level}"


_CASE_TRANSFORMS = ("upper", "lower", "title", "sentence")


def change_case(
    pkg: DocxPackage,
    transform: str,
    *,
    indices: list[int] | None = None,
    find: str | None = None,
) -> dict:
    """Change text case: upper | lower | title | sentence. Target: paragraph
    indices, or every occurrence of `find` (case-insensitive), or both."""
    if transform not in _CASE_TRANSFORMS:
        raise WordMcpError(f"transform must be one of {_CASE_TRANSFORMS}")
    if indices is None and find is None:
        raise WordMcpError("give indices and/or find")

    def apply_str(s: str, state: dict) -> str:
        if transform == "upper":
            return s.upper()
        if transform == "lower":
            return s.lower()
        if transform == "title":
            # \w is unicode-aware: handles straße, émigré, Greek; scripts
            # without case (Korean, CJK) pass through unchanged.
            return re.sub(
                r"\w+(?:'\w+)?",
                lambda m: m.group(0)[0].upper() + m.group(0)[1:].lower(),
                s,
            )
        out = []
        for ch in s:
            if state["cap_next"] and ch.isalpha():
                out.append(ch.upper())
                state["cap_next"] = False
            else:
                out.append(ch.lower() if ch.isalpha() else ch)
            if ch in ".!?":
                state["cap_next"] = True
        return "".join(out)

    changed = 0
    targets = []
    if indices is not None:
        for i in indices:
            targets.append(_body_paragraph(pkg, i))
    for p in targets or [
        el for kind, _, el in body_items(pkg) if kind == "paragraph"
    ]:
        if targets:
            in_scope = True
        else:
            text, _ = _runmap.build_map(p)
            in_scope = find is not None and find.lower() in text.lower()
        if not in_scope:
            continue
        state = {"cap_next": True}
        for r in p.iter(qn("w:r")):
            if _runmap._in_deleted(r):
                continue
            for t in r.findall(qn("w:t")):
                if find is not None and indices is None:
                    t.text = re.sub(
                        re.escape(find),
                        lambda m: apply_str(m.group(0), {"cap_next": True}),
                        t.text or "",
                        flags=re.I,
                    )
                else:
                    t.text = apply_str(t.text or "", state)
        changed += 1
    if changed:
        pkg.mark_dirty()
    return {"transform": transform, "paragraphs_changed": changed}


def resolve_style(pkg: DocxPackage, style: str, *, kind: str = "paragraph",
                  create_heading: bool = True) -> str:
    """The ONE style resolver for every op that takes a style. A style
    id ("Heading2") or display name ("Heading 2", which Word and the live
    route show), case-insensitive; Heading 1-9 are created when the document
    lacks them. An unknown name refuses NOT_FOUND with the nearest names,
    where it used to be written as a dangling reference that Word renders
    as Normal."""
    import difflib

    from .read import list_styles

    if not isinstance(style, str) or not style.strip():
        raise WordMcpError("style must be a style id or name")
    styles = [s for s in list_styles(pkg)
              if s["id"] and (s["type"] in (None, kind))]
    by_id = {s["id"]: s["id"] for s in styles}
    if style in by_id:
        return style
    for s in styles:
        if s["name"] == style:
            return s["id"]
    folded = style.strip().lower()
    for s in styles:
        if s["id"].lower() == folded or (s["name"] or "").lower() == folded:
            return s["id"]
    m = re.fullmatch(r"heading\s?([1-9])", folded)
    if m and kind == "paragraph" and create_heading:
        return ensure_heading_style(pkg, int(m.group(1)))
    names = sorted({n for s in styles for n in (s["id"], s["name"]) if n})
    near = difflib.get_close_matches(style, names, n=3, cutoff=0.6)
    raise TargetNotFound(
        f"{kind} style {style!r} is not defined in this document"
        + (f"; did you mean {near}?" if near else "")
        + f" Available {kind} styles: {sorted(by_id)[:30]}"
        + (f" and {len(by_id) - 30} more (get_styles lists every one)" if len(by_id) > 30 else "")
    )


def apply_style(pkg: DocxPackage, indices: list[int], style: str) -> dict:
    """Apply a paragraph style by id or name to a batch of paragraphs.
    Heading1-9 are auto-created if the document does not define them."""
    style_id = resolve_style(pkg, style)
    styled = []
    for index in indices:
        p = _body_paragraph(pkg, index)
        ppr = p.find(qn("w:pPr"))
        if ppr is None:
            ppr = etree.Element(qn("w:pPr"))
            p.insert(0, ppr)
        pstyle = ppr.find(qn("w:pStyle"))
        was = pstyle.get(qn("w:val")) if pstyle is not None else None
        if pstyle is None:
            pstyle = etree.Element(qn("w:pStyle"))
            ppr.insert(0, pstyle)
        pstyle.set(qn("w:val"), style_id)
        text, _ = _runmap.build_map(p)
        # a bare index hid that paragraph 4 was the
        # "Results" heading, not the quote the model meant.
        styled.append({"index": index, "text": _snippet(text), "was": was or "Normal"})
    pkg.mark_dirty()
    return {"styled_paragraphs": indices, "style_id": style_id, "styled": styled}
