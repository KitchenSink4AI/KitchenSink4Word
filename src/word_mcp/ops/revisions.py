"""Accept/reject tracked changes, whole-document or per-author.

Matrix per Eric White's canonical algorithm (see research/20260827, topic 6).
Visible-text invariants used by the tests:
- accept all -> visible text unchanged (insertions shown, deletions hidden).
- reject all -> original text (deletions restored, insertions dropped).
"""

from __future__ import annotations

import copy

from lxml import etree

from ..core.package import DocxPackage, qn


_PRCHANGE = {
    "rPrChange",
    "pPrChange",
    "tblPrChange",
    "tblGridChange",
    "tblPrExChange",
    "trPrChange",
    "tcPrChange",
    "sectPrChange",
    "numberingChange",
}


def _author_matches(el: etree._Element, author: str | None) -> bool:
    from ..core.authorship import matches

    return matches(el.get(qn("w:author"), ""), author)


def _unwrap(el: etree._Element) -> None:
    parent = el.getparent()
    for child in list(el):
        el.addprevious(child)
    parent.remove(el)


def _restore_deleted(el: etree._Element) -> None:
    """delText -> t, delInstrText -> instrText, rsidDel -> rsidR."""
    for dt in list(el.iter(qn("w:delText"))):
        dt.tag = qn("w:t")
    for di in list(el.iter(qn("w:delInstrText"))):
        di.tag = qn("w:instrText")
    for r in el.iter(qn("w:r")):
        rsid = r.attrib.pop(qn("w:rsidDel"), None)
        if rsid is not None:
            r.set(qn("w:rsidR"), rsid)


def _is_para_mark_revision(el: etree._Element) -> bool:
    """Empty w:ins/w:del inside w:pPr/w:rPr revises the paragraph mark."""
    parent = el.getparent()
    if parent is None or etree.QName(parent).localname != "rPr":
        return False
    gp = parent.getparent()
    return gp is not None and etree.QName(gp).localname == "pPr"


def _containing_paragraph(el: etree._Element) -> etree._Element | None:
    node = el
    while node is not None and etree.QName(node).localname != "p":
        node = node.getparent()
    return node


#: elements between two paragraphs that mark a place and hold no content
_MARKERS = frozenset({
    "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr",
    "permStart", "permEnd", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart",
    "moveToRangeEnd", "customXmlInsRangeStart", "customXmlInsRangeEnd",
    "customXmlDelRangeStart", "customXmlDelRangeEnd", "customXmlMoveFromRangeStart",
    "customXmlMoveFromRangeEnd", "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
})


def _merge_forward(p: etree._Element, *, take_following_ppr: bool, pending: list | None = None) -> bool:
    """Merge the FOLLOWING sibling paragraph into `p`. Returns False when no
    following paragraph exists."""
    nxt = p.getnext()
    while nxt is not None and etree.QName(nxt).localname != "p":
        local = etree.QName(nxt).localname if isinstance(nxt.tag, str) else ""
        if local == "sectPr":
            return False                      # the end of the body: nothing follows
        if isinstance(nxt.tag, str) and local not in _MARKERS:
            # a block that is not a paragraph (an alternate block, a table, a
            # control) stands between: the next paragraph in the document is
            # inside it, and nothing may be pulled across it. The paragraph
            # stays for now; once this pass has resolved its runs, one that
            # is left empty goes (_drop_emptied).
            if pending is not None:
                pending.append(p)
            return False
        nxt = nxt.getnext()
    if nxt is None:
        return False
    if take_following_ppr:
        own = p.find(qn("w:pPr"))
        if own is not None:
            p.remove(own)
        their = nxt.find(qn("w:pPr"))
        if their is not None:
            p.insert(0, copy.deepcopy(their))
    for child in list(nxt):
        if etree.QName(child).localname != "pPr":
            p.append(child)
    nxt.getparent().remove(nxt)
    return True


def _drop_emptied(pending: list) -> None:
    """Paragraphs whose mark was resolved but could not join the next paragraph
    (a block that is not a paragraph follows) and that hold nothing now."""
    for p in pending:
        if p.getparent() is None:
            continue
        if not any(isinstance(c.tag, str) and etree.QName(c).localname not in (_MARKERS | {"pPr"}) for c in p):
            p.getparent().remove(p)


def _process_part(
    root: etree._Element, *, accept: bool, author: str | None, skip=()
) -> int:
    """One pass over a story part; returns the number of revisions resolved.
    Revisions inside an element of ``skip`` are left as they are."""
    count = 0
    pending: list = []

    def kept(el: etree._Element) -> bool:
        return bool(skip) and any(a in skip for a in el.iterancestors())

    def mine(el: etree._Element) -> bool:
        return _author_matches(el, author) and not kept(el)

    # --- paragraph-mark revisions (before run-level, they change structure)
    # (a moved paragraph's mark is a move-to / move-from revision: it resolves
    # like the inserted / deleted mark it is)
    for tag in ("w:ins", "w:del", "w:moveTo", "w:moveFrom"):
        for el in list(root.iter(qn(tag))):
            if not _is_para_mark_revision(el) or not mine(el):
                continue
            p = _containing_paragraph(el)
            if p is None or p.getparent() is None:
                # Its paragraph was joined into the one before it earlier in
                # this pass; the mark came along in the copied paragraph
                # properties and is resolved on the next pass.
                continue
            local = etree.QName(el).localname
            rpr = el.getparent()
            if local in ("ins", "moveTo"):
                if accept:
                    rpr.remove(el)  # split stands
                else:
                    rpr.remove(el)
                    # Un-split: the paragraph joins the next one, whose mark
                    # survives with its properties, as in Word. When that
                    # mark is an insertion too, it comes along and the next
                    # pass joins on, so a run of inserted paragraphs goes
                    # away whole.
                    _merge_forward(p, take_following_ppr=True, pending=pending)
            else:  # del
                if accept:
                    rpr.remove(el)
                    if not _merge_forward(p, take_following_ppr=True, pending=pending):
                        pass  # last paragraph: mark removal is enough
                else:
                    rpr.remove(el)
            count += 1

    # --- table row revisions
    for tr in list(root.iter(qn("w:tr"))):
        trpr = tr.find(qn("w:trPr"))
        if trpr is None:
            continue
        ins = trpr.find(qn("w:ins"))
        if ins is not None and mine(ins):
            if accept:
                trpr.remove(ins)
            else:
                tr.getparent().remove(tr)
            count += 1
            continue
        dele = trpr.find(qn("w:del"))
        if dele is not None and mine(dele):
            if accept:
                tr.getparent().remove(tr)
            else:
                trpr.remove(dele)
                _restore_deleted(tr)
                for mark_del in list(tr.iter(qn("w:del"))):
                    if _is_para_mark_revision(mark_del):
                        mark_del.getparent().remove(mark_del)
            count += 1

    # --- run-content ins/del/moveFrom/moveTo (deepest first so nesting works)
    from .read import ignored_move_from

    revs = [
        el
        for el in root.iter(qn("w:ins"), qn("w:del"), qn("w:moveFrom"), qn("w:moveTo"))
        if not _is_para_mark_revision(el)
        and etree.QName(el.getparent()).localname not in ("trPr", "rPr")
        # a move-from inside a move-to is not a revision of its own to Word:
        # its words are the move-to's moved-in text
        and not ignored_move_from(el)
    ]
    for el in sorted(revs, key=lambda e: -len(list(e.iterancestors()))):
        if not mine(el):
            continue
        local = etree.QName(el).localname
        if local in ("ins", "moveTo"):
            if accept:
                if local == "moveTo":
                    for inner in list(el.iter(qn("w:moveFrom"))):
                        _unwrap(inner)   # Word keeps these words with the move
                _unwrap(el)
            else:
                el.getparent().remove(el)
        else:  # del / moveFrom
            if accept:
                el.getparent().remove(el)
            else:
                _restore_deleted(el)
                _unwrap(el)
        count += 1

    _drop_emptied(pending)

    # --- move range markers (dropped whenever we touch moves; author-scoped)
    for tag in (
        "w:moveFromRangeStart",
        "w:moveFromRangeEnd",
        "w:moveToRangeStart",
        "w:moveToRangeEnd",
    ):
        for el in list(root.iter(qn(tag))):
            if (_author_matches(el, author) or el.get(qn("w:author")) is None) and not kept(el):
                el.getparent().remove(el)

    # --- property changes
    for el in list(root.iter()):
        local = etree.QName(el).localname
        if local not in _PRCHANGE or not mine(el):
            continue
        parent = el.getparent()
        if accept or local == "numberingChange":
            parent.remove(el)
        else:
            stored = next(iter(el), None)
            parent.remove(el)
            if stored is not None:
                for child in list(parent):
                    parent.remove(child)
                for child in list(stored):
                    parent.append(child)
        count += 1

    # --- cell revisions (Compare output)
    for tc in list(root.iter(qn("w:tc"))):
        tcpr = tc.find(qn("w:tcPr"))
        if tcpr is None:
            continue
        ci = tcpr.find(qn("w:cellIns"))
        if ci is not None and mine(ci):
            if accept:
                tcpr.remove(ci)
            else:
                tc.getparent().remove(tc)
            count += 1
            continue
        cd = tcpr.find(qn("w:cellDel"))
        if cd is not None and mine(cd):
            if accept:
                prev = tc.getprevious()
                tc.getparent().remove(tc)
                if prev is not None and etree.QName(prev).localname == "tc":
                    ptcpr = prev.find(qn("w:tcPr"))
                    if ptcpr is None:
                        ptcpr = etree.Element(qn("w:tcPr"))
                        prev.insert(0, ptcpr)
                    gs = ptcpr.find(qn("w:gridSpan"))
                    from .read import grid_span, table_place

                    row = prev.getparent()
                    cur = grid_span(ptcpr, table_place(row.getparent() if row is not None else None))
                    if gs is None:
                        gs = etree.SubElement(ptcpr, qn("w:gridSpan"))
                    gs.set(qn("w:val"), str(cur + 1))
            else:
                tcpr.remove(cd)
            count += 1
        cm = tcpr.find(qn("w:cellMerge"))
        if cm is not None and mine(cm):
            if accept:
                val = cm.get(qn("w:vMerge"), "")
                vm = tcpr.find(qn("w:vMerge"))
                if vm is None:
                    vm = etree.SubElement(tcpr, qn("w:vMerge"))
                vm.set(
                    qn("w:val"), "restart" if val == "rest" else "continue"
                )
            tcpr.remove(cm)
            count += 1

    return count


_CHANGE_TAGS = tuple(qn(t) for t in ("w:ins", "w:del", "w:moveFrom", "w:moveTo"))


def _resolve(root: etree._Element, *, accept: bool, author: str | None, skip=()) -> int:
    count = 0
    # Iterate to stability: nested revisions can expose new ones.
    for _ in range(20):
        n = _process_part(root, accept=accept, author=author, skip=skip)
        count += n
        if n == 0:
            break
    return count


def _attached(el: etree._Element, root: etree._Element) -> bool:
    """Whether el is still in root's tree. A removed element stays in its
    lxml document, so its getroottree() still names the old root."""
    return el is root or any(a is root for a in el.iterancestors())


def _marked_controls(root: etree._Element, kind: str, author: str | None) -> dict:
    """The content controls (and custom XML elements) whose start or end
    Word marked as a tracked change of `kind` ("Ins", "Del", "MoveFrom" or
    "MoveTo") by `author`, each with its markers: a
    w:customXml<kind>RangeStart/End pair with one marker just outside the
    element and the other just inside it, as Word writes them when Track
    Changes is on while a control is inserted, deleted or moved."""
    ends = {m.get(qn("w:id")): m for m in root.iter(qn(f"w:customXml{kind}RangeEnd"))}
    found: dict = {}
    for start in root.iter(qn(f"w:customXml{kind}RangeStart")):
        end = ends.get(start.get(qn("w:id")))
        if end is None or not _author_matches(start, author):
            continue
        for inner, outer in ((end, start), (start, end)):
            holder = inner.getparent()
            el = holder.getparent() if holder is not None and holder.tag == qn("w:sdtContent") else holder
            if el is not None and el.tag in (qn("w:sdt"), qn("w:customXml")) \
                    and outer.getparent() is el.getparent():
                found.setdefault(el, []).extend((start, end))
                break
    return found


def _unwrap_control(el: etree._Element) -> None:
    """Take a content control (or custom XML element) out of the document,
    keeping what it holds in its place."""
    holder = el.find(qn("w:sdtContent")) if el.tag == qn("w:sdt") else el
    for child in list(holder) if holder is not None else []:
        if child.tag not in (qn("w:sdtPr"), qn("w:sdtEndPr"), qn("w:customXmlPr")):
            el.addprevious(child)
    el.getparent().remove(el)


def _resolve_control_marks(root: etree._Element, *, accept: bool, author: str | None,
                           skip=()) -> int:
    """Word's tracked insertion, deletion or move of a content control marks
    the control's own start and end (w:customXml<kind>RangeStart/End).
    Rejecting an insertion (or a move's destination) and accepting a
    deletion (or a move's source) take the control out, as Word does,
    keeping what it holds, whose own tracked changes are then resolved as
    usual; the other way round the control stays. Either way its markers
    go. Returns the number of controls resolved."""
    gone = ("Del", "MoveFrom") if accept else ("Ins", "MoveTo")
    count = 0
    for kind in ("Ins", "Del", "MoveFrom", "MoveTo"):
        for el, marks in _marked_controls(root, kind, author).items():
            if el in skip or any(a in skip for a in el.iterancestors()) or not _attached(el, root):
                continue
            for mark in marks:
                if mark.getparent() is not None:
                    mark.getparent().remove(mark)
            if kind in gone:
                _unwrap_control(el)
            count += 1
    return count


def _removed_by_reject(sdt: etree._Element, root: etree._Element, author: str | None,
                       inserted: set) -> bool:
    """Whether rejecting `author`'s changes takes this control out of the
    document: it, or a control holding it, was itself inserted with Track
    Changes on (`inserted`, Word's markers), or it lies in inserted or
    moved-in content, an inserted table row or an inserted cell."""
    for el in (sdt, *sdt.iterancestors()):
        if el is root:
            break
        if el in inserted:
            return True
        if el.tag in (qn("w:ins"), qn("w:moveTo")) and _author_matches(el, author):
            return True
        mark = (el.find(f"{qn('w:trPr')}/{qn('w:ins')}") if el.tag == qn("w:tr")
                else el.find(f"{qn('w:tcPr')}/{qn('w:cellIns')}") if el.tag == qn("w:tc") else None)
        if mark is not None and _author_matches(mark, author):
            return True
    return False


def _bound_rejects(pkg: DocxPackage, root: etree._Element, author: str | None):
    """For each content control bound to the document's data whose shown
    value a reject changes: what Word's Reject All writes back into the
    data, from the text the reject restores (Word writes a control's new
    value into its data as it tracks an edit there, so rejecting the text
    alone would leave the data, and Word would refill the control with the
    rejected value on open). Only a rejected change TO an existing control's
    value is put back: a control the reject takes out (someone inserted
    it, or the content holding it, with Track Changes on) leaves the data
    exactly as it is, as in Word, where its rejected text would otherwise
    write an empty value over the document's Title, Subject or Author.
    Returns ({control: (data, sync)}, [controls whose value cannot be put
    back here])."""
    from ..core import boundstore

    plans: dict = {}
    left: list = []
    inserted = {**_marked_controls(root, "Ins", author), **_marked_controls(root, "MoveTo", author)}
    for sdt in list(boundstore.bound_controls(root)):
        content = sdt.find(qn("w:sdtContent"))
        if content is None or next(content.iter(*_CHANGE_TAGS), None) is None:
            continue
        if _removed_by_reject(sdt, root, author, inserted):
            continue
        restored = copy.deepcopy(sdt)
        _resolve(restored, accept=False, author=author)
        text = boundstore.shown_text(restored)
        if text == boundstore.shown_text(sdt):
            continue
        current = boundstore.value(pkg, sdt)
        if current is None:
            continue                     # a binding Word cannot follow: it shows the text
        plan = boundstore.data_for(sdt, text, current)
        if plan is None:
            left.append((sdt, text))
        else:
            plans[sdt] = plan
    return plans, left


def _left_note(sdt: etree._Element, text: str, part: str, place: dict) -> dict:
    from ..core import boundstore

    pr = sdt.find(qn("w:sdtPr"))
    name = next((el.get(qn("w:val")) for el in (pr.find(qn("w:alias")), pr.find(qn("w:tag")))
                 if el is not None and el.get(qn("w:val"))), None)
    kind = {"dropdown": "drop-down list", "checkbox": "check box", "picture": "picture control",
            "date": "date picker"}.get(boundstore.control_kind(sdt), "content control")
    where = (f" in paragraph {place['paragraph']}" if "paragraph" in place
             else f" in a {place['location']}" if "location" in place
             else "" if part == "word/document.xml" else f" in {part}")
    label = f"the {kind} {name!r}" if name else f"a {kind}"
    return {"control": name, "kind": kind, "part": part, **place,
            "note": (f"The tracked change in {label}{where} was left in place: it is bound to the "
                     f"document's data, and this server cannot tell what Word would store there "
                     f"for {text!r}, so reject it in Word.")}


def _apply(pkg: DocxPackage, *, accept: bool, author: str | None) -> dict:
    from ..core import boundstore
    from .read import _revision_place, body_items
    from .stories import story_parts

    total = 0
    left_notes: list[dict] = []
    # the headers and footers too (accept-all left their tracked
    # changes in place while reporting the document resolved).
    for part in ["word/document.xml", *story_parts(pkg)]:
        if not pkg.has_part(part):
            continue
        root = pkg.root(part)
        plans, left = ({}, []) if accept else _bound_rejects(pkg, root, author)
        if left:
            keep = [(el, idx) for kind, idx, el in body_items(pkg) if kind == "paragraph"] \
                if part == "word/document.xml" else []
            body_idx = {id(el): idx for el, idx in keep}
            left_notes += [_left_note(sdt, text, part, _revision_place(sdt, part, body_idx))
                           for sdt, text in left]
        skip = frozenset(sdt for sdt, _t in left)
        # first, so the paragraphs of a control taken out (a rejected cover
        # page, an accepted deleted control) sit beside the body's own when
        # their paragraph marks are resolved
        marked = _resolve_control_marks(root, accept=accept, author=author, skip=skip)
        part_count = _resolve(root, accept=accept, author=author, skip=skip)
        for sdt, (data, sync) in plans.items():
            if not _attached(sdt, root):
                continue                 # the reject removed the control itself
            sync(sdt)
            boundstore.set_value(pkg, sdt, data)
        if part_count or plans or marked:
            pkg.mark_dirty(part)
        total += part_count
    result = {
        "action": "accepted" if accept else "rejected",
        "author": author or "ALL",
        "revisions_resolved": total,
    }
    if left_notes:
        result["left_tracked"] = left_notes
        result["note"] = " ".join(n["note"] for n in left_notes)
    if total and accept:
        # Accepted deletions may have removed footnote/endnote references.
        from .notes import purge_orphans

        purged = purge_orphans(pkg)["purged"]
        if purged:
            result["note_definitions_purged"] = purged
    return result


def accept_revisions(pkg: DocxPackage, *, author: str | None = None) -> dict:
    return _apply(pkg, accept=True, author=author)


def reject_revisions(pkg: DocxPackage, *, author: str | None = None) -> dict:
    return _apply(pkg, accept=False, author=author)
