"""Helpers for WRITING edits as tracked changes (w:ins / w:del).

Rules (research topic 6): revision wrappers hold complete w:r elements, never
nest inside a run; deleted text uses w:delText; every revision element carries
a unique w:id plus author and date. The accept/reject engine in revisions.py
is the round-trip proof for everything produced here.

A tracked replace records an edit the way Word records one made with Track
Changes on (measured against Word itself):

- only the words that change are marked; the words the old and new text
  share at either end stay plain text (_worddiff.changed_middle), so a pure
  append is one insertion and a pure cut is one deletion;
- text inside an insertion by the SAME author is changed in place: Word
  removes one's own inserted text outright instead of marking it deleted,
  and new words join that insertion;
- text inside ANOTHER author's insertion is marked deleted inside that
  insertion, and the new words go in an insertion of their own beside it,
  splitting the other insertion when the change sits in its middle (an
  insertion is never nested inside another);
- a change may cross revision, hyperlink and field boundaries: each piece is
  marked where it sits, so no run moves out of its wrapper;
- new words that replace the end of a content control (or its whole value)
  go inside the control, beside the words they replace, as Word puts them;
- text that is part of a tracked move is refused, with the offsets, the
  author and the kind of revision in the refusal.

Every replace ends with a check of its own result: the paragraph must show
exactly the new text, and rejecting every revision must give back exactly
what it gave before. A result that fails either is never saved.
"""

from __future__ import annotations

import copy
import datetime
import itertools
from typing import Iterator

from lxml import etree

from ..core.errors import UnsupportedStructure, WordMcpError
from ..core.package import qn
from . import _runmap, _worddiff

_INS, _DEL = qn("w:ins"), qn("w:del")
_MOVE_TO, _MOVE_FROM = qn("w:moveTo"), qn("w:moveFrom")
_REVISION = {_INS, _DEL, _MOVE_TO, _MOVE_FROM}
_R, _T, _RPR, _AUTHOR = qn("w:r"), qn("w:t"), qn("w:rPr"), qn("w:author")
_SDT_CONTENT = qn("w:sdtContent")

#: Elements whose w:id shares the revision id space.
_ID_TAGS = (
    "w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:rPrChange", "w:pPrChange",
    "w:sectPrChange", "w:tblPrChange", "w:tblPrExChange", "w:tblGridChange",
    "w:trPrChange", "w:tcPrChange", "w:numberingChange", "w:cellIns",
    "w:cellDel", "w:cellMerge", "w:moveFromRangeStart", "w:moveToRangeStart",
)

#: Run children that carry no content and are dropped when a run is split
#: (as _runmap.split_for_range drops them).
_IGNORABLE = {"lastRenderedPageBreak", "proofErr"}


class TrackedEditRefused(UnsupportedStructure):
    """A tracked edit that meets text it cannot change safely. Carries the
    paragraph offsets of the change and the author and kind of the revision
    in the way."""

    def __init__(self, message: str, *, hint: str, details: dict) -> None:
        super().__init__(message)
        self.hint = hint
        self.details = details


def now_iso() -> str:
    return datetime.datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")


def next_rev_id(root: etree._Element) -> int:
    """One more than the highest id any revision-like element uses (one
    walk of the tree)."""
    top = 0
    for el in root.iter(*[qn(tag) for tag in _ID_TAGS]):
        try:
            top = max(top, int(el.get(qn("w:id"), "0")))
        except ValueError:
            continue
    return top + 1


def _local(el: etree._Element) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _same_parent(runs: list[etree._Element]) -> etree._Element:
    parents = {id(r.getparent()): r.getparent() for r in runs}
    if len(parents) != 1:
        raise UnsupportedStructure(
            "the text range crosses a hyperlink or revision boundary; "
            "tracked editing cannot wrap it; narrow the range"
        )
    return next(iter(parents.values()))


def _wrapper(tag: str, *, author: str, rev_id: int, date: str) -> etree._Element:
    el = etree.Element(qn(tag))
    el.set(qn("w:id"), str(rev_id))
    el.set(_AUTHOR, author)
    el.set(qn("w:date"), date)
    return el


def wrap_runs_deleted(
    runs: list[etree._Element], *, author: str, rev_id: int, date: str
) -> etree._Element:
    """Wrap whole runs in one w:del, converting their text to w:delText."""
    _same_parent(runs)
    del_el = _wrapper("w:del", author=author, rev_id=rev_id, date=date)
    runs[0].addprevious(del_el)
    for r in runs:
        del_el.append(r)  # moves the element
        for t in r.findall(qn("w:t")):
            t.tag = qn("w:delText")
        for it in r.findall(qn("w:instrText")):
            it.tag = qn("w:delInstrText")
    return del_el


def _run_props(source: etree._Element | None) -> etree._Element | None:
    """A copy of a run's w:rPr for new text, without the source's own
    formatting-change record (that revision belongs to the source run)."""
    if source is None:
        return None
    rpr = source.find(_RPR)
    if rpr is None:
        return None
    rpr = copy.deepcopy(rpr)
    for change in rpr.findall(qn("w:rPrChange")):
        rpr.remove(change)
    return rpr


def _text_run(text: str, rpr: etree._Element | None) -> etree._Element:
    run = etree.Element(_R)
    if rpr is not None:
        run.append(copy.deepcopy(rpr))
    for i, line in enumerate(text.split("\n")):
        if i:
            etree.SubElement(run, qn("w:br"))
        if line:
            t = etree.SubElement(run, _T)
            t.text = line
            _runmap._preserve_space(t)
    return run


def make_ins(
    *,
    text: str,
    author: str,
    rev_id: int,
    date: str,
    rpr_source: etree._Element | None = None,
) -> etree._Element:
    """w:ins containing one run with `text`, formatting cloned from rpr_source."""
    ins = _wrapper("w:ins", author=author, rev_id=rev_id, date=date)
    ins.append(_text_run(text, _run_props(rpr_source)))
    return ins


def mark_paragraph_mark(
    p: etree._Element, kind: str, *, author: str, rev_id: int, date: str
) -> None:
    """Mark the paragraph MARK inserted/deleted (w:pPr/w:rPr/w:ins|w:del)."""
    ppr = p.find(qn("w:pPr"))
    if ppr is None:
        ppr = etree.Element(qn("w:pPr"))
        p.insert(0, ppr)
    rpr = ppr.find(qn("w:rPr"))
    if rpr is None:
        rpr = etree.SubElement(ppr, qn("w:rPr"))
    marker = etree.SubElement(rpr, qn(f"w:{kind}"))
    marker.set(qn("w:id"), str(rev_id))
    marker.set(qn("w:author"), author)
    marker.set(qn("w:date"), date)


# ------------------------------------------------------------ revision context


def revision_of(el: etree._Element, stop: etree._Element) -> etree._Element | None:
    """The nearest revision wrapper (w:ins, w:del, w:moveFrom, w:moveTo)
    above el and below stop, or None for plain text."""
    node = el.getparent()
    while node is not None and node is not stop:
        if node.tag in _REVISION:
            return node
        node = node.getparent()
    return None


def _own(wrapper: etree._Element | None, author: str) -> bool:
    return wrapper is not None and wrapper.tag == _INS and wrapper.get(_AUTHOR) == author


def _contains(ancestor: etree._Element, el: etree._Element | None) -> bool:
    node = el
    while node is not None:
        if node is ancestor:
            return True
        node = node.getparent()
    return False


def _has_runs(el: etree._Element) -> bool:
    return el.tag == _R or next(el.iter(_R), None) is not None


def _content_after(node: etree._Element) -> bool:
    return any(_has_runs(s) for s in node.itersiblings())


def _content_before(node: etree._Element) -> bool:
    return any(_has_runs(s) for s in node.itersiblings(preceding=True))


def _climb_after(node, p, right, stop=None):
    """The outermost element ending where `node` ends: climb out of the
    containers node is the last content of, as long as the next text
    (`right`) is not inside them. Never climbs to p, or past stop, and never
    out of a content control's content: words that replace the end of a
    control stay in the control, where Word puts them."""
    while True:
        parent = node.getparent()
        if parent is None or parent is p or parent is stop or parent.tag == _SDT_CONTENT:
            return node
        if _content_after(node) or (right is not None and _contains(parent, right)):
            return node
        node = parent


def _climb_before(node, p, stop=None):
    """The mirror of _climb_after, for a point at the start of the text."""
    while True:
        parent = node.getparent()
        if parent is None or parent is p or parent is stop or parent.tag == _SDT_CONTENT:
            return node
        if _content_before(node):
            return node
        node = parent


def _visible_span(segments, wrapper) -> tuple[int, int]:
    inside = [s for s in segments if _contains(wrapper, s.run)]
    if not inside:
        return 0, 0
    return inside[0].start, inside[-1].end


def _kind(wrapper: etree._Element) -> str:
    return {"ins": "insertion", "moveTo": "move", "del": "deletion",
            "moveFrom": "move"}.get(_local(wrapper), _local(wrapper))


def _refusal(segments, wrapper, a: int, b: int, why: str) -> TrackedEditRefused:
    w_start, w_end = _visible_span(segments, wrapper)
    who = wrapper.get(_AUTHOR) or "an unnamed author"
    kind = _kind(wrapper)
    where = f"characters {a}-{b}" if b > a else f"character {a}"
    return TrackedEditRefused(
        f"the words that change ({where} of the paragraph text, counted from "
        f"0) meet a tracked {kind} by {who} (characters {w_start}-{w_end}): "
        f"{why} Nothing was changed.",
        hint=(f"accept or reject that {kind} first (word_review "
              f"resolve_revisions with author {who!r}), or change find so "
              f"the words that change stay outside characters "
              f"{w_start}-{w_end}"),
        details={"change": {"start": a, "end": b},
                 "conflict": {"kind": kind, "author": who,
                              "start": w_start, "end": w_end}},
    )


# ------------------------------------------------------------ run surgery


def _explode(run: etree._Element, ids: Iterator[int]) -> list[etree._Element]:
    """A run holding several content children (a tab and its text, say:
    Word writes such runs) becomes one run per child, each with a copy of
    the run's properties. It renders the same; it lets a change start or
    end between the children."""
    content = [c for c in run if isinstance(c.tag, str) and c.tag != _RPR]
    keep = [c for c in content if _local(c) not in _IGNORABLE]
    if len(keep) <= 1:
        return [run]
    rpr = run.find(_RPR)
    pieces = []
    for i, child in enumerate(keep):
        piece = etree.Element(_R, attrib=dict(run.attrib))
        if rpr is not None:
            props = copy.deepcopy(rpr)
            if i:
                for change in props.iter(qn("w:rPrChange")):
                    change.set(qn("w:id"), str(next(ids)))
            piece.append(props)
        piece.append(child)
        pieces.append(piece)
    for piece in pieces:
        run.addprevious(piece)
    run.getparent().remove(run)
    return pieces


def _explode_touching(p: etree._Element, lo: int, hi: int, ids) -> None:
    """Explode every run holding a visible character in [lo, hi)."""
    _, segments = _runmap.build_map(p)
    seen: set[int] = set()
    for seg in segments:
        if seg.start < hi and seg.end > lo and id(seg.run) not in seen:
            seen.add(id(seg.run))
            _explode(seg.run, ids)


def _split_at(p: etree._Element, x: int) -> None:
    """Cut the run straddling visible position x so a run ends at x."""
    _, segments = _runmap.build_map(p)
    for seg in segments:
        if seg.start < x < seg.end and not seg.atomic:
            _runmap.split_for_range(p, seg.start, x)
            return


def _neighbours(p: etree._Element, x: int):
    """The runs holding the characters just before and just after x."""
    _, segments = _runmap.build_map(p)
    left = next((s.run for s in reversed(segments) if s.start < x), None)
    right = next((s.run for s in segments if s.end > x), None)
    return left, right


def _renumber_copied_changes(p: etree._Element, ids) -> None:
    """A run split in two carries its formatting-change record twice; the
    second copy gets an id of its own (revision ids are unique)."""
    seen: set[str] = set()
    for change in p.iter(qn("w:rPrChange")):
        rid = change.get(qn("w:id"))
        if rid in seen:
            change.set(qn("w:id"), str(next(ids)))
        elif rid is not None:
            seen.add(rid)


def _drop_if_empty(node: etree._Element, last: etree._Element) -> None:
    """After a run was removed from `node`: unwrap node and its ancestors up
    to `last` while they hold no run any more (their markers stay where
    they were)."""
    while node is not None:
        parent = node.getparent()
        if node.tag == _R or _has_runs(node) or parent is None:
            return
        for child in list(node):
            node.addprevious(child)
        parent.remove(node)
        if node is last:
            return
        node = parent


def place_run(
    p: etree._Element,
    run: etree._Element,
    *,
    left: etree._Element | None,
    right: etree._Element | None,
    author: str,
    ids,
    date: str,
    climb: bool = True,
    segments=None,
    change: tuple[int, int] = (0, 0),
) -> bool:
    """Put a new run between the runs `left` and `right` as a tracked
    insertion. Next to an insertion by the same author it joins that insertion
    (returns True); strictly inside another author's insertion that
    insertion is split around the new one. climb=False keeps the run beside
    `left` in left's own container (a picture stays inside its link).
    segments and change (the visible span being replaced) only word a
    refusal."""
    if left is not None and _own(revision_of(left, p), author):
        own = revision_of(left, p)
        anchor = _climb_after(left, p, right, stop=own) if climb else left
        anchor.addnext(run)
        return True
    if left is None and right is not None and _own(revision_of(right, p), author):
        own = revision_of(right, p)
        anchor = _climb_before(right, p, stop=own) if climb else right
        anchor.addprevious(run)
        return True
    ins = _wrapper("w:ins", author=author, rev_id=next(ids), date=date)
    ins.append(run)
    if left is not None:
        anchor = _climb_after(left, p, right) if climb else left
        parent = anchor.getparent()
        if parent is not p and parent.tag == _INS:
            # Strictly inside another author's insertion: split it.
            rest = etree.Element(_INS, attrib=dict(parent.attrib))
            rest.set(qn("w:id"), str(next(ids)))
            for sib in list(anchor.itersiblings()):
                rest.append(sib)
            parent.addnext(rest)
            parent.addnext(ins)
            return False
        if parent is not p and revision_of(anchor, p) is not None:
            wrapper = revision_of(anchor, p)
            raise _refusal(segments or [], wrapper, *change,
                           "the new words would land inside it, and a "
                           "tracked insertion cannot sit inside another.")
        anchor.addnext(ins)
        return False
    if right is None:
        p.append(ins)
        return False
    anchor = _climb_before(right, p) if climb else right
    if anchor.getparent() is not p and revision_of(anchor, p) is not None:
        raise _refusal(segments or [], revision_of(anchor, p), *change,
                       "the new words would land inside it, and a tracked "
                       "insertion cannot sit inside another.")
    anchor.addprevious(ins)
    return False


def delete_runs(
    p: etree._Element, runs: list[etree._Element], *, author: str, ids, date: str
) -> None:
    """Record whole runs as deleted, each where it sits: runs the same author
    inserted are removed outright (as Word does), every other run is
    wrapped in w:del in its own container (inside another author's
    insertion when it is part of one). Adjacent runs share one w:del."""
    groups: list[list[etree._Element]] = []
    for r in runs:
        wrapper = revision_of(r, p)
        if _own(wrapper, author):
            parent = r.getparent()
            parent.remove(r)
            _drop_if_empty(parent, wrapper)
            continue
        if groups and groups[-1][-1].getnext() is r:
            groups[-1].append(r)
        else:
            groups.append([r])
    for group in groups:
        wrap_runs_deleted(group, author=author, rev_id=next(ids), date=date)


# ------------------------------------------------------------ the replace


def reject_view(p: etree._Element) -> str:
    """The paragraph's text with every revision rejected: inserted and
    moved-in text left out, deleted and moved-away text put back."""
    parts: list[str] = []
    for r in p.iter(_R):
        if _runmap._in_textbox(r, p):
            continue
        node, inserted = r.getparent(), False
        while node is not None and node is not p:
            if node.tag in (_INS, _MOVE_TO):
                inserted = True
                break
            node = node.getparent()
        if inserted:
            continue
        for c in r:
            name = _local(c)
            if name in ("t", "delText"):
                parts.append(c.text or "")
            elif name == "tab":
                parts.append("\t")
            elif name in ("br", "cr"):
                parts.append("\n")
            elif name == "noBreakHyphen":
                parts.append("-")
            elif name == "drawing":
                blip = next(c.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"), None)
                rid = blip.get(
                    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"
                ) if blip is not None else None
                parts.append(f"\x00picture:{rid}\x00")
    return "".join(parts)


def tracked_replace_range(
    p: etree._Element,
    start: int,
    end: int,
    replacement: str,
    *,
    author: str,
    rev_id: int,
    date: str,
) -> dict:
    """Replace visible characters [start, end) of p with `replacement` as a
    tracked change, marking only the words that change (see the module
    docstring for how existing revisions are treated). Returns
    {"deleted", "inserted", "in_place"} for the words marked, or {} when
    the replacement equals the text it replaces. The result also gives
    "at", where the change starts in the paragraph's text, and "before",
    up to 40 characters just before it, so a caller can say where it went."""
    # A Windows line end is one line break, as on every other write.
    replacement = replacement.replace("\r\n", "\n").replace("\r", "\n")
    text, segments = _runmap.build_map(p)
    offset, old_words, new_words = _worddiff.changed_middle(text[start:end], replacement)
    if not old_words and not new_words:
        return {}
    a = start + offset
    b = a + len(old_words)
    ids = itertools.count(rev_id)

    # Refuse first, before anything moves: text that is part of a move.
    touched = [s for s in segments if s.start < b and s.end > a]
    if not old_words:
        left = next((s for s in reversed(segments) if s.start < a), None)
        right = next((s for s in segments if s.end > a), None)
        if left is not None and right is not None:
            lw, rw = revision_of(left.run, p), revision_of(right.run, p)
            if lw is not None and lw is rw:
                touched = [left]
    for seg in touched:
        wrapper = revision_of(seg.run, p)
        if wrapper is not None and wrapper.tag != _INS:
            raise _refusal(segments, wrapper, a, b,
                           "tracked editing cannot change moved text.")

    expected = text[:a] + new_words + text[b:]
    rejected_before = reject_view(p)
    if old_words:
        first = next(s for s in segments if s.end > a)
        rpr = _run_props(first.run)
    else:
        near = next((s for s in reversed(segments) if s.start < a), None) or \
            next((s for s in segments if s.end > a), None)
        rpr = _run_props(near.run if near is not None else None)

    in_place = False
    if new_words:
        _explode_touching(p, max(b - 1, 0), b + 1, ids)
        _split_at(p, b)
        left, right = _neighbours(p, b)
        in_place = place_run(p, _text_run(new_words, rpr), left=left, right=right,
                             author=author, ids=ids, date=date, segments=segments,
                             change=(a, b))
    if old_words:
        _explode_touching(p, a, b, ids)
        delete_runs(p, _runmap.split_for_range(p, a, b), author=author, ids=ids, date=date)
    _renumber_copied_changes(p, ids)

    shown, _ = _runmap.build_map(p)
    if shown != expected or reject_view(p) != rejected_before:
        raise WordMcpError(
            "the tracked change did not come out as planned, so nothing was "
            "saved; this paragraph's markup is unusual: make this edit in "
            "Word, or narrow the find")
    return {"deleted": old_words, "inserted": new_words, "in_place": in_place,
            "at": a, "before": text[max(0, a - 40):a]}


def wrap_paragraph_content_deleted(
    p: etree._Element, *, author: str, rev_id: int, date: str
) -> int:
    """Wrap ALL of a paragraph's runs in w:del (grouped by parent so hyperlink
    contents wrap inside their wrapper). Groups also break at any
    intervening non-run sibling (commentRangeStart/End, bookmarkStart/End),
    so those markers KEEP their positions relative to the runs they anchor:
    hoisting runs past a comment range used to leave the range empty and
    the comment anchor silently orphaned.
    Returns revision elements created."""
    created = 0
    groups: list[list[etree._Element]] = []
    current: list[etree._Element] = []
    current_parent = None
    for r in list(p.iter(qn("w:r"))):
        parent = r.getparent()
        if etree.QName(parent).localname in ("del", "moveFrom"):
            continue  # already deleted
        if current and (
            parent is not current_parent
            or r.getprevious() is not current[-1]
        ):
            groups.append(current)
            current = []
        current_parent = parent
        current.append(r)
    if current:
        groups.append(current)
    for group in groups:
        wrap_runs_deleted(
            group, author=author, rev_id=rev_id + created, date=date
        )
        created += 1
    return created


def wrap_paragraph_content_inserted(
    p: etree._Element, *, author: str, rev_id: int, date: str
) -> None:
    """Wrap all of a (new) paragraph's runs in one w:ins."""
    runs = [r for r in p.findall(qn("w:r"))]
    if not runs:
        return
    ins = etree.Element(qn("w:ins"))
    ins.set(qn("w:id"), str(rev_id))
    ins.set(qn("w:author"), author)
    ins.set(qn("w:date"), date)
    runs[0].addprevious(ins)
    for r in runs:
        ins.append(r)
