"""Re-track edits made with Track Changes off.

A publisher asks for every change since the submitted manuscript as a
tracked change, and the author edited with Track Changes off. This module
compares the document with that earlier version (the baseline) and marks,
in place, what changed, the way Word marks an edit made with Track Changes
on:

- words the baseline does not have are wrapped in an insertion (w:ins);
- words only the baseline has are put back where they were, marked deleted
  (w:del), with the baseline's formatting;
- a paragraph break the author added is marked inserted, one the author
  removed is put back marked deleted, and a paragraph added or removed
  whole is marked so.

Existing tracked changes are left exactly as they are: no existing w:ins,
w:del, w:moveFrom or w:moveTo is moved, merged, split or renumbered, and
text already inside a revision is never marked again. A baseline revision
that was accepted or rejected since is not an edit; it is counted, not
marked.

What cannot be marked faithfully refuses the whole call before anything
changes (with skip_untrackable, those parts are left as they are and
listed): a picture, note, equation or other object removed (or added,
other than a picture or symbol), words inside a tracked deletion that the
baseline does not have, a change that would sit inside an earlier
revision, a table whose rows or cells changed, a header or footer that
changed. A field (citation, cross-reference, page number) whose result or
code differs is listed and left alone, since Word writes field results
itself; a field added or removed whole is marked like text. Formatting is
not tracked here, and paragraphs whose formatting differs are listed.

How it compares: the body, each table cell, and each footnote and endnote
are lists of paragraphs. Paragraphs equal in both versions are skipped;
each short run of differing paragraphs is compared as one text, paragraph
breaks included, word by word (the tokenizer tracked replaces and
structured_diff use, _worddiff), so a split or joined paragraph shows as
one paragraph break marked. A long run is first paired paragraph by
paragraph (comparing it as one text costs time that grows with the square
of its length), and so is a run holding something that cannot be marked,
so that it holds back only its own paragraph. Words compare with their
revision label: plain text matches plain text, deleted text deleted text,
inserted text inserted text, so new tracked text is never taken for the
baseline's; only where that leaves words struck with tracking unmatched
are plain and deleted text compared alike.

Before anything is saved, every block is checked: accepting all changes
gives back the current text exactly, rejecting all gives back the
baseline's text (fields aside), and the existing revisions are the same
elements with the same ids, authors, dates and text. A block that fails
stops the call and nothing is saved.
"""

from __future__ import annotations

import copy
import difflib
import hashlib
import itertools
from collections import Counter
from dataclasses import dataclass, field

from lxml import etree

from ..core.errors import UnsupportedStructure, WordMcpError
from . import _runmap, _tracked, _worddiff

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_V = "urn:schemas-microsoft-com:vml"
_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _w(local: str) -> str:
    return f"{{{_W}}}{local}"


_P, _R, _PPR, _RPR, _T, _DT = _w("p"), _w("r"), _w("pPr"), _w("rPr"), _w("t"), _w("delText")
_INSTR, _DINSTR = _w("instrText"), _w("delInstrText")
_INS, _DEL, _MOVE_TO, _MOVE_FROM = _w("ins"), _w("del"), _w("moveTo"), _w("moveFrom")
_TBL, _TR, _TC, _SDT, _SDTC = _w("tbl"), _w("tr"), _w("tc"), _w("sdt"), _w("sdtContent")
_HLINK, _FLD_SIMPLE, _FLD_CHAR = _w("hyperlink"), _w("fldSimple"), _w("fldChar")
_SECT, _PSTYLE, _NUMPR, _RSTYLE = _w("sectPr"), _w("pStyle"), _w("numPr"), _w("rStyle")
_PPR_CHANGE, _RPR_CHANGE = _w("pPrChange"), _w("rPrChange")
_AUTHOR, _ID, _DATE = _w("author"), _w("id"), _w("date")
_MATH = (f"{{{_M}}}oMath", f"{{{_M}}}oMathPara")

_REVISION = {_INS, _DEL, _MOVE_TO, _MOVE_FROM}
_INSERTING = {_INS, _MOVE_TO}
#: Inline containers whose runs can be marked where they sit (a w:ins may
#: sit inside each of them, never around them).
_INLINE = {_HLINK, _w("smartTag"), _w("customXml"), _w("bdo"), _w("dir")}
#: Run children that are characters of the text, and how each reads.
_ATOMIC = {_w("tab"): "\t", _w("cr"): "\n", _w("noBreakHyphen"): "\u2011",
           _w("softHyphen"): "\u00ad", _w("ptab"): "\t"}
#: Run children with no content.
_QUIET = {_RPR, _w("lastRenderedPageBreak"), _w("commentReference"),
          _w("annotationRef"), _w("footnoteRef"), _w("endnoteRef"),
          _w("separator"), _w("continuationSeparator")}
#: Objects whose run can be wrapped in an insertion as it is.
_WRAPPABLE = {"picture", "symbol"}
_TEXTLIKE = {_T, _DT, _INSTR, _DINSTR}

TEXT, ATOMIC, OBJECT, FIELD, CODE, MARK = "text", "atomic", "object", "field", "code", "mark"
#: How a paragraph break reads in a change list.
PILCROW = "\u00b6"
#: How many changes, and how many unmarked ones, a result lists.
LISTED = 20


class _Atom:
    """One character of a paragraph's full text (deleted text included):
    what it shows (ch), what the comparison sees (key), its revision label
    (P plain, I inside an insertion, D inside a deletion only), the field
    it belongs to, and where it lives in the XML."""

    __slots__ = ("ch", "key", "kind", "label", "field", "run", "el", "off", "what",
                 "ok", "link")

    def __init__(self, ch, key, kind, label, run, el, *, off=0, what="", field=None,
                 ok=True, link=False):
        self.ch, self.key, self.kind, self.label = ch, key, kind, label
        self.run, self.el, self.off, self.what = run, el, off, what
        self.field, self.ok, self.link = field, ok, link


class RetrackRefused(UnsupportedStructure):
    """Edits that cannot be marked faithfully; nothing was changed. Carries
    the hint and the list of what could not be marked."""

    def __init__(self, message: str, *, hint: str, details: dict) -> None:
        super().__init__(message)
        self.hint = hint
        self.details = details


# ------------------------------------------------------------- reading


class _Reader:
    """Reads one side's paragraphs into atoms, in document order, carrying
    the field state across paragraphs (a field may span several)."""

    def __init__(self, pkg, part: str):
        self.pkg = pkg
        self.part = part
        self.stack: list[list] = []          # [field id, mode] per open field
        self.fid = itertools.count(1)
        self.field_size: dict[int, int] = {}  # field id -> atoms it holds
        self.atoms: dict[int, tuple] = {}     # id(p) -> (p, atoms)
        self.start_stack: dict[int, tuple] = {}  # id(p) -> (p, field state at start)
        self._rels: dict[str, str] | None = None
        self._hash: dict[str, str] = {}

    def _target_hash(self, rid: str | None) -> str:
        """The bytes of a related part, hashed, so the same picture compares
        equal in both files whatever its relationship id."""
        if not rid:
            return ""
        if self._rels is None:
            self._rels = {}
            folder, _, name = self.part.rpartition("/")
            rels = f"{folder}/_rels/{name}.rels"
            if self.pkg.has_part(rels):
                for rel in self.pkg.root(rels):
                    self._rels[rel.get("Id")] = rel.get("Target") or ""
        target = self._rels.get(rid, "")
        if target not in self._hash:
            name = self.pkg.target_part(self.part, target)
            data = self.pkg.raw_part(name) if name is not None else target.encode("utf-8")
            self._hash[target] = hashlib.sha1(data).hexdigest()[:12]
        return self._hash[target]

    def _object_key(self, el) -> str:
        parts = [etree.QName(el).localname]
        for ref in el.iter(f"{{{_A}}}blip", f"{{{_V}}}imagedata", f"{{{_C}}}chart"):
            for attr in (f"{{{_RNS}}}embed", f"{{{_RNS}}}link", f"{{{_RNS}}}id"):
                if ref.get(attr):
                    parts.append(self._target_hash(ref.get(attr)))
        for ext in el.iter(f"{{{_WP}}}extent"):
            parts.append(f"{ext.get('cx')}x{ext.get('cy')}")
        parts.append("".join(t.text or "" for t in el.iter(_T)))
        return "\ue020" + hashlib.sha1("|".join(parts).encode("utf-8")).hexdigest()[:16]

    def paragraph(self, p, *, stack=None) -> list[_Atom]:
        """The atoms of p, its mark last. stack: the field state at p's start
        (a re-read after an edit passes the state recorded the first time)."""
        if stack is not None:
            self.stack = [list(s) for s in stack]
        self.start_stack[id(p)] = (p, tuple(tuple(s) for s in self.stack))
        atoms: list[_Atom] = []
        self._walk(p, atoms, "P", True, False)
        atoms.append(_mark_atom(p))
        self.atoms[id(p)] = (p, atoms)
        return atoms

    def atoms_of(self, p) -> list[_Atom]:
        return self.atoms[id(p)][1]

    def stack_at(self, p) -> tuple:
        return self.start_stack[id(p)][1]

    def _field(self) -> int | None:
        return self.stack[0][0] if self.stack else None

    def _add(self, atoms, atom: _Atom) -> None:
        if atom.field is not None:
            self.field_size[atom.field] = self.field_size.get(atom.field, 0) + 1
        atoms.append(atom)

    def _walk(self, node, atoms, label, ok, link) -> None:
        for child in node:
            tag = child.tag
            if not isinstance(tag, str) or tag == _PPR:
                continue
            if tag == _R:
                self._run(child, atoms, label, ok, link)
            elif tag in _INSERTING:
                self._walk(child, atoms, "I", ok, link)
            elif tag in (_DEL, _MOVE_FROM):
                self._walk(child, atoms, "I" if label == "I" else "D", ok, link)
            elif tag in _INLINE:
                self._walk(child, atoms, label, ok, link or tag == _HLINK)
            elif tag == _SDT:
                content = child.find(_SDTC)
                if content is not None:
                    self._walk(content, atoms, label, ok, link)
            elif tag == _FLD_SIMPLE:
                fid = next(self.fid)
                self.stack.append([fid, "simple"])
                self._add(atoms, _Atom("", "\ue010s" + (child.get(_w("instr")) or ""), FIELD,
                                       label, child, child, field=fid, what="field", ok=False))
                self._walk(child, atoms, label, False, link)
                self._add(atoms, _Atom("", "\ue012s", FIELD, label, child, child, field=fid,
                                       what="field", ok=False))
                self.stack.pop()
            elif tag in _MATH:
                text = "".join(t.text or "" for t in child.iter(f"{{{_M}}}t"))
                self._add(atoms, _Atom(
                    "\ufffc", "\ue040" + hashlib.sha1(text.encode("utf-8")).hexdigest()[:12],
                    OBJECT, label, child, child, what="equation", field=self._field(),
                    ok=False))
            elif next(child.iter(_R), None) is not None:
                # A container this module does not know: its text counts, and
                # a change there is not marked.
                self._walk(child, atoms, label, False, link)

    def _run(self, r, atoms, label, ok, link) -> None:
        for child in r:
            tag = child.tag
            if not isinstance(tag, str) or tag in _QUIET:
                continue
            fid = self._field()
            mode = self.stack[-1][1] if self.stack else None
            common = {"field": fid, "ok": ok, "link": link}
            if tag in (_T, _DT):
                kind = CODE if mode == "code" else TEXT
                text = (child.text or "").translate({10: " ", 13: " "})
                for i, ch in enumerate(text):
                    self._add(atoms, _Atom(ch if kind == TEXT else "", ch, kind, label, r,
                                           child, off=i, **common))
            elif tag in (_INSTR, _DINSTR):
                for i, ch in enumerate(child.text or ""):
                    self._add(atoms, _Atom("", ch, CODE, label, r, child, off=i, **common))
            elif tag == _FLD_CHAR:
                kind = child.get(_w("fldCharType"))
                if kind == "begin":
                    self.stack.append([next(self.fid), "code"])
                    common["field"] = self._field()
                    self._add(atoms, _Atom("", "\ue010", FIELD, label, r, child, what="field",
                                           **common))
                elif kind == "separate":
                    if self.stack:
                        self.stack[-1][1] = "result"
                    self._add(atoms, _Atom("", "\ue011", FIELD, label, r, child, what="field",
                                           **common))
                else:
                    self._add(atoms, _Atom("", "\ue012", FIELD, label, r, child, what="field",
                                           **common))
                    if self.stack:
                        self.stack.pop()
            elif tag in _ATOMIC:
                ch = _ATOMIC[tag]
                self._add(atoms, _Atom(ch, ch, ATOMIC, label, r, child, **common))
            elif tag == _w("br"):
                kind = child.get(_w("type"))
                key = {"page": "\ue060", "column": "\ue061"}.get(kind, "\n")
                self._add(atoms, _Atom("\n", key, ATOMIC, label, r, child,
                                       what="page break" if kind == "page" else "", **common))
            elif tag == _w("sym"):
                key = "\ue050" + (child.get(_w("font")) or "") + (child.get(_w("char")) or "")
                self._add(atoms, _Atom("\ufffc", key, ATOMIC, label, r, child, what="symbol",
                                       **common))
            elif tag in (_w("footnoteReference"), _w("endnoteReference")):
                what = "footnote" if tag == _w("footnoteReference") else "endnote"
                self._add(atoms, _Atom("\ufffc", "\ue030" + what, OBJECT, label, r, child,
                                       what=what, **common))
            elif tag in (_w("drawing"), _w("pict"), _w("object"),
                         f"{{{_MC}}}AlternateContent"):
                self._add(atoms, _Atom("\ufffc", self._object_key(child), OBJECT, label, r,
                                       child, what="picture", **common))
            else:
                name = etree.QName(child).localname
                self._add(atoms, _Atom("\ufffc", "\ue0f0" + name, OBJECT, label, r, child,
                                       what=name, **common))


def _mark_label(p) -> str:
    rpr = p.find(f"{_PPR}/{_RPR}")
    if rpr is not None:
        if rpr.find(_INS) is not None or rpr.find(_MOVE_TO) is not None:
            return "I"
        if rpr.find(_DEL) is not None or rpr.find(_MOVE_FROM) is not None:
            return "D"
    return "P"


def _mark_atom(p) -> _Atom:
    ppr = p.find(_PPR)
    style, sect = "", False
    if ppr is not None:
        ps = ppr.find(_PSTYLE)
        style = (ps.get(_w("val")) or "") if ps is not None else ""
        sect = ppr.find(_SECT) is not None
    return _Atom(PILCROW, PILCROW + style + ("\u00a7" if sect else ""), MARK, _mark_label(p),
                 None, p, what="section break" if sect else "")


def _shown(atoms) -> str:
    """How atoms read in a change list: a paragraph break as the pilcrow, an
    object by name, field codes left out."""
    out = []
    for a in atoms:
        if a.kind == MARK:
            out.append(PILCROW)
        elif a.ch == "\ufffc":
            out.append(f"[{a.what}]")
        elif a.kind in (TEXT, ATOMIC):
            out.append(a.ch)
    return "".join(out)


# ------------------------------------------------------------- items


@dataclass
class _Item:
    kind: str              # "p", "tbl" or "other" (a block content control)
    el: etree._Element
    key: tuple
    rows: list = field(default_factory=list)   # a table's rows of cells of items


def _read_items(reader: _Reader, container) -> list[_Item]:
    items = []
    for child in container:
        tag = child.tag
        if tag == _P:
            atoms = reader.paragraph(child)
            items.append(_Item("p", child, ("p",) + tuple(a.key for a in atoms)))
        elif tag == _TBL:
            rows = [[_read_items(reader, tc) for tc in tr.findall(_TC)]
                    for tr in child.findall(_TR)]
            text = "".join(t.text or "" for t in child.iter(_T, _DT))
            shape = tuple(tuple(tuple(i.key for i in cell) for cell in row) for row in rows)
            items.append(_Item("tbl", child, ("tbl", shape, text), rows))
        elif isinstance(tag, str) and next(child.iter(_P), None) is not None:
            for p in child.iter(_P):
                reader.paragraph(p)
            text = "".join(t.text or "" for t in child.iter(_T, _DT))
            items.append(_Item("other", child, ("other", text)))
    return items


# ------------------------------------------------------------- the diff


def _tokens(atoms: list[_Atom], *, by_label: bool = False,
            exact: bool = False) -> list[tuple[tuple, int, int]]:
    """(key, start, end) over atoms: words through the shared tokenizer for
    runs of text of one kind, label class and field; every other atom is a
    token of its own. Text inside an insertion only matches text inside
    one. Plain text and deleted text share a class, so a word whose end was
    struck with tracking still matches the baseline's word; by_label also
    ends a run of text wherever the label changes (the finer second look at
    a changed stretch), and exact makes the label part of the key, so plain
    text only matches plain text and deleted text only deleted text."""
    out = []
    i, n = 0, len(atoms)
    while i < n:
        a = atoms[i]
        cls = "I" if a.label == "I" else "N"
        if a.kind in (TEXT, CODE):
            j = i
            while (j < n and atoms[j].kind == a.kind and atoms[j].field == a.field
                   and ("I" if atoms[j].label == "I" else "N") == cls
                   and (not by_label or atoms[j].label == a.label)):
                j += 1
            pos = i
            for tok in _worddiff.tokens("".join(x.key for x in atoms[i:j])):
                out.append(((a.label if exact else cls, a.kind, tok), pos, pos + len(tok)))
                pos += len(tok)
            i = j
        else:
            out.append(((a.label if exact else cls, a.kind, a.key), i, i + 1))
            i += 1
    return out


def _opcodes(b_atoms: list[_Atom], c_atoms: list[_Atom]) -> list[tuple[int, int, int, int]]:
    """Non-equal stretches as atom ranges (i1, i2, j1, j2), word by word.

    First with exact labels: plain text matches plain, deleted text deleted,
    inserted text inserted, and text is split into words wherever the label
    changes, so another author's deletion always finds its twin and words
    typed against it never fuse with it. A stretch that then leaves deleted
    words of the current file unmatched is looked at again by class (plain
    and deleted alike, words whole across labels): the author may have
    struck the baseline's own words, or part of a word, with tracking on."""
    out = []
    for i1, i2, j1, j2 in _word_ops(b_atoms, c_atoms, by_label=True, exact=True):
        old, new = b_atoms[i1:i2], c_atoms[j1:j2]
        unmatched = sum(1 for a in new if a.label == "D")
        if unmatched:
            looser = _word_ops(old, new, by_label=False, exact=False)
            if _new_deleted(new, looser) < unmatched:
                if not looser:
                    out.append((i1, i2, j1, j2))   # the same words, labels aside
                for s1, s2, t1, t2 in looser:
                    out.append((i1 + s1, i1 + s2, j1 + t1, j1 + t2))
                continue
        out.append((i1, i2, j1, j2))
    return out


def _new_deleted(new: list[_Atom], ops) -> int:
    """How many deleted atoms of the current side the ops leave unmatched."""
    return sum(1 for _, _, t1, t2 in ops for a in new[t1:t2] if a.label == "D")


def _word_ops(b_atoms: list[_Atom], c_atoms: list[_Atom], *, by_label: bool,
              exact: bool = False) -> list[tuple[int, int, int, int]]:
    """Non-equal stretches over word tokens. Changes separated only by plain
    spaces read as one change (as _worddiff.word_opcodes does), never
    across a field."""
    bt = _tokens(b_atoms, by_label=by_label, exact=exact)
    ct = _tokens(c_atoms, by_label=by_label, exact=exact)
    sm = difflib.SequenceMatcher(None, [t[0] for t in bt], [t[0] for t in ct],
                                 autojunk=False)
    ops = [list(o) for o in sm.get_opcodes()]

    def plain_space(tok, atoms):
        key, s, e = tok
        return (key[1] == TEXT and key[2].isspace()
                and all(a.label == "P" and a.field is None for a in atoms[s:e]))

    def has_field(o):
        return any(a.field is not None for t in bt[o[1]:o[2]] for a in b_atoms[t[1]:t[2]]) \
            or any(a.field is not None for t in ct[o[3]:o[4]] for a in c_atoms[t[1]:t[2]])

    merged: list[list] = []
    k = 0
    while k < len(ops):
        cur = ops[k]
        k += 1
        if cur[0] == "equal":
            merged.append(cur)
            continue
        cur = cur[:]
        while k < len(ops):
            nxt = ops[k]
            if nxt[0] != "equal":
                cur[2], cur[4] = nxt[2], nxt[4]
                k += 1
            elif (k + 1 < len(ops) and ops[k + 1][0] != "equal"
                  and all(plain_space(t, b_atoms) for t in bt[nxt[1]:nxt[2]])
                  and all(plain_space(t, c_atoms) for t in ct[nxt[3]:nxt[4]])
                  and not has_field(cur) and not has_field(ops[k + 1])):
                cur[2], cur[4] = ops[k + 1][2], ops[k + 1][4]
                k += 2
            else:
                break
        merged.append(cur)

    def b_at(ti):
        return bt[ti][1] if ti < len(bt) else len(b_atoms)

    def c_at(ti):
        return ct[ti][1] if ti < len(ct) else len(c_atoms)

    return [(b_at(i1), b_at(i2), c_at(j1), c_at(j2))
            for tag, i1, i2, j1, j2 in merged if tag != "equal"]


# ------------------------------------------------------------- planning


@dataclass
class _Change:
    """One marked change, for the result."""
    deleted: str
    inserted: str
    para: etree._Element | None = None    # the paragraph it starts in
    before: str = ""                      # the words just before it
    at: int = 0                           # where it starts in that paragraph


@dataclass
class _Problem:
    kind: str
    why: str
    para: etree._Element | None = None
    deleted: str = ""
    inserted: str = ""
    blocking: bool = True


@dataclass
class _Plan:
    """What one change does to the current file."""
    j1: int
    j2: int
    x: int                         # where the baseline's words go back
    wrap: list                     # C atom ranges [(s, e)] to mark inserted
    marks_in: list                 # C mark atom indices to mark inserted
    material: list                 # baseline atoms to put back, marks included
    change: _Change


@dataclass
class _Block:
    """A run of differing paragraphs, on both sides."""
    part: str
    container: etree._Element
    b_paras: list
    c_paras: list
    prev: etree._Element | None           # the current element before the block
    nxt: etree._Element | None            # the current element after it
    at_end: bool                          # the block ends its container
    br: _Reader
    cr: _Reader
    stack: tuple = ()                     # current field state at the block start
    b_atoms: list = field(default_factory=list)
    c_atoms: list = field(default_factory=list)
    plans: list = field(default_factory=list)
    problems: list = field(default_factory=list)
    resolved: int = 0
    base_resolved: bool = False           # a baseline revision here is gone now
    applied: bool = False
    live: list | None = None              # its paragraphs while it is applied

    @property
    def trackable(self) -> bool:
        return not any(p.blocking for p in self.problems)


class _Session:
    """One re-track: both sides read, the blocks found and planned."""

    def __init__(self, base_pkg, cur_pkg, *, author: str, date: str):
        self.base, self.cur = base_pkg, cur_pkg
        self.author, self.date = author, date
        self.blocks: list[_Block] = []
        self.problems: list[_Problem] = []       # outside any block
        self.formatting: list[etree._Element] = []
        self.styles = _ids(cur_pkg, "word/styles.xml", _w("style"), _w("styleId"))
        self.num_ids = _ids(cur_pkg, "word/numbering.xml", _w("num"), _w("numId"))

    def compare(self, part: str, b_container, c_container, br: _Reader, cr: _Reader) -> None:
        b_items = _read_items(br, b_container)
        c_items = _read_items(cr, c_container)
        self._compare_items(part, b_items, c_items, c_container, br, cr)

    def _compare_items(self, part, b_items, c_items, container, br, cr) -> None:
        sm = difflib.SequenceMatcher(None, [i.key for i in b_items], [i.key for i in c_items],
                                     autojunk=False)
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                for bi, ci in zip(b_items[i1:i2], c_items[j1:j2]):
                    if bi.kind == "p" and _formatting(bi.el) != _formatting(ci.el):
                        self.formatting.append(ci.el)
                continue
            at_end = i2 == len(b_items) and j2 == len(c_items)
            if at_end and (i1 == i2 or j1 == j2):
                # A paragraph added or removed at the very end: the last
                # paragraph mark of a story cannot be marked, so the block
                # takes in the paragraph before it, whose mark is marked
                # instead (as Word does).
                if i1 > 0 and j1 > 0 and b_items[i1 - 1].kind == "p" \
                        and c_items[j1 - 1].kind == "p":
                    i1, j1 = i1 - 1, j1 - 1
                else:
                    self.problems.append(_Problem(
                        "paragraph", "paragraphs were added or removed at the very end, after "
                        "a table; mark that in Word",
                        para=c_items[-1].el if c_items else None))
                    continue
            self._compare_segments(part, b_items[i1:i2], c_items[j1:j2], container,
                                   c_items[j1 - 1].el if j1 > 0 else None,
                                   c_items[j2].el if j2 < len(c_items) else None,
                                   at_end, br, cr)

    def _compare_segments(self, part, b_items, c_items, container, prev, nxt, at_end,
                          br, cr) -> None:
        """A non-equal stretch: paragraphs compare as one text; tables pair
        in order and compare cell by cell."""
        def pattern(items):
            return [i.kind for i in items if i.kind != "p"]

        if pattern(b_items) != pattern(c_items) or "other" in pattern(c_items):
            other = "other" in pattern(b_items) + pattern(c_items)
            kind = "content control" if other else "table"
            first = next((i.el for i in c_items if i.kind == "p"), None)
            self.problems.append(_Problem(
                kind, f"a {kind} was added, removed or changed beside it; mark that in "
                "Word", para=first if first is not None else prev))
            return

        def segments(items):
            out, cur = [], []
            for it in items:
                if it.kind == "p":
                    cur.append(it)
                else:
                    out.extend([cur, it])
                    cur = []
            out.append(cur)
            return out

        bs, cs = segments(b_items), segments(c_items)
        for k, (bseg, cseg) in enumerate(zip(bs, cs)):
            if isinstance(bseg, _Item):
                self._compare_tables(part, bseg, cseg, br, cr)
                continue
            if not bseg and not cseg:
                continue
            last = k == len(bs) - 1
            seg_prev = prev if k == 0 else cs[k - 1].el
            seg_next = nxt if last else cs[k + 1].el
            if len(bseg) == len(cseg) > 1 and all(
                    _alike(bi.key, ci.key) for bi, ci in zip(bseg, cseg)):
                # Paragraph for paragraph: one block each, so a change that
                # cannot be marked holds back only its own paragraph.
                for n, (bi, ci) in enumerate(zip(bseg, cseg)):
                    self._block(part, container, [bi.el], [ci.el],
                                seg_prev if n == 0 else cseg[n - 1].el,
                                seg_next if n == len(cseg) - 1 else cseg[n + 1].el,
                                at_end and last and n == len(cseg) - 1, br, cr)
                continue
            self._block(part, container, [i.el for i in bseg], [i.el for i in cseg],
                        seg_prev, seg_next, at_end and last, br, cr)

    def _block(self, part, container, b_paras, c_paras, prev, nxt, at_end, br, cr,
               *, divide=True) -> None:
        if divide and b_paras and c_paras and max(len(b_paras), len(c_paras)) > _LONG:
            # A long run of changed paragraphs: compared as one text it costs
            # time that grows with the square of its length, so it is paired
            # paragraph by paragraph first.
            if self._divided(part, container, b_paras, c_paras, prev, nxt, at_end, br, cr):
                return
        block = _Block(part, container, b_paras, c_paras, prev, nxt, at_end, br, cr)
        first = c_paras[0] if c_paras else (nxt if nxt is not None and nxt.tag == _P else None)
        if first is not None and id(first) in cr.start_stack:
            block.stack = cr.stack_at(first)
        _plan_block(self, block)
        if divide and not block.trackable and len(b_paras) + len(c_paras) > 2:
            # Something here cannot be marked: compare paragraph by paragraph
            # instead, so it holds back only its own part.
            if self._divided(part, container, b_paras, c_paras, prev, nxt, at_end, br, cr):
                return
        self.blocks.append(block)

    def _divided(self, part, container, b_paras, c_paras, prev, nxt, at_end, br, cr) -> bool:
        groups = _subdivide(b_paras, c_paras, br, cr)
        if at_end and len(groups) > 1 and not (groups[-1][0] and groups[-1][1]):
            # The story's last paragraph mark is never marked alone: the
            # last group keeps the paragraphs of the one before it.
            (b1, c1), (b2, c2) = groups[-2], groups[-1]
            groups[-2:] = [(b1 + b2, c1 + c2)]
        if len(groups) < 2:
            return False
        for n, (bg, cg) in enumerate(groups):
            before = next((g[1][-1] for g in reversed(groups[:n]) if g[1]), prev)
            after = next((g[1][0] for g in groups[n + 1:] if g[1]), nxt)
            self._block(part, container, bg, cg, before, after,
                        at_end and n == len(groups) - 1, br, cr,
                        divide=max(len(bg), len(cg)) > _LONG)
        return True

    def _compare_tables(self, part, bt: _Item, ct: _Item, br, cr) -> None:
        if bt.key == ct.key:
            return
        same_shape = (len(bt.rows) == len(ct.rows)
                      and all(len(a) == len(b) for a, b in zip(bt.rows, ct.rows)))
        cells_same = same_shape and all(
            tuple(i.key for i in bc) == tuple(i.key for i in cc)
            for b_row, c_row in zip(bt.rows, ct.rows) for bc, cc in zip(b_row, c_row))
        if not same_shape or cells_same:
            # Rows or cells added, removed, merged or split, or content this
            # module cannot see (rows inside a content control).
            self.problems.append(_Problem(
                "table", "the table's rows or cells changed; mark that in Word",
                para=next(ct.el.iter(_P), None)))
            return
        for b_row, c_row, c_tr in zip(bt.rows, ct.rows, ct.el.findall(_TR)):
            for b_cell, c_cell, c_tc in zip(b_row, c_row, c_tr.findall(_TC)):
                self._compare_items(part, b_cell, c_cell, c_tc, br, cr)


#: A run of changed paragraphs longer than this is paired paragraph by
#: paragraph before any comparison as one text.
_LONG = 4
#: How far ahead pairing looks for a baseline paragraph alike enough.
_LOOK_AHEAD = 8


def _subdivide(b_paras: list, c_paras: list, br: _Reader, cr: _Reader) -> list[tuple]:
    """A stretch of differing paragraphs as smaller groups in document order:
    each current paragraph paired with the most alike baseline paragraph
    still free after the last pair, and the paragraphs left over as whole
    paragraphs added or removed."""
    def key(reader, p):
        return ("p",) + tuple(a.key for a in reader.atoms_of(p))

    pairs, start = [], 0
    for cj, c in enumerate(c_paras):
        best, best_ratio = None, 0.5
        for bi in range(start, min(len(b_paras), start + _LOOK_AHEAD)):
            sm = difflib.SequenceMatcher(None, "".join(key(br, b_paras[bi])[1:]),
                                         "".join(key(cr, c)[1:]), autojunk=False)
            ratio = sm.ratio() if sm.quick_ratio() >= best_ratio else 0.0
            if ratio >= best_ratio:
                best, best_ratio = bi, ratio
        if best is not None:
            pairs.append((best, cj))
            start = best + 1
    groups, bi, cj = [], 0, 0
    for pb, pc in pairs + [(len(b_paras), len(c_paras))]:
        if bi < pb:
            groups.append((b_paras[bi:pb], []))
        if cj < pc:
            groups.append(([], c_paras[cj:pc]))
        if pb < len(b_paras) and pc < len(c_paras):
            groups.append(([b_paras[pb]], [c_paras[pc]]))
        bi, cj = pb + 1, pc + 1
    return groups


def _alike(b_key: tuple, c_key: tuple) -> bool:
    """Two paragraphs are one paragraph edited: at least half alike."""
    sm = difflib.SequenceMatcher(None, "".join(b_key[1:]), "".join(c_key[1:]),
                                 autojunk=False)
    return sm.real_quick_ratio() >= 0.5 and sm.quick_ratio() >= 0.5 and sm.ratio() >= 0.5


def _ids(pkg, part: str, tag: str, attr: str) -> set[str]:
    if not pkg.has_part(part):
        return set()
    return {el.get(attr) for el in pkg.root(part).iter(tag) if el.get(attr)}


def _formatting(p) -> tuple:
    """A paragraph's formatting with revision bookkeeping left out: its
    properties and each run's properties, in order."""
    def clean(el):
        if el is None:
            return b""
        el = copy.deepcopy(el)
        for tag in (_RPR_CHANGE, _PPR_CHANGE, _INS, _DEL, _MOVE_TO, _MOVE_FROM):
            for x in list(el.iter(tag)):
                x.getparent().remove(x)
        for x in el.iter():
            for k in list(x.attrib):
                if "rsid" in k:
                    del x.attrib[k]
        return etree.tostring(el, method="c14n")
    runs = [clean(r.find(_RPR)) for r in p.iter(_R)]
    collapsed = tuple(r for k, r in enumerate(runs) if k == 0 or r != runs[k - 1])
    return clean(p.find(_PPR)), collapsed


# ------------------------------------------------------------- one block


def _block_atoms(reader: _Reader, paras: list, *, drop_final: bool) -> list[_Atom]:
    atoms = []
    for p in paras:
        atoms.extend(reader.atoms_of(p))
    if drop_final and atoms and atoms[-1].kind == MARK:
        atoms.pop()
    return atoms


def _complete(span: list[_Atom], reader: _Reader) -> bool:
    """Every field met in the span lies wholly inside it."""
    seen: dict[int, int] = {}
    for a in span:
        if a.field is not None:
            seen[a.field] = seen.get(a.field, 0) + 1
    return all(reader.field_size.get(f, 0) == n for f, n in seen.items())


def _locate(block: _Block, paras: list, x: int):
    """(paragraph, offset in its atoms) for block atom index x over the given
    paragraphs (an index past a paragraph's mark is the next one's start)."""
    pos = 0
    for p in paras:
        n = len(block.cr.atoms_of(p))
        if x < pos + n:
            return p, x - pos
        pos += n
    if paras:
        last = paras[-1]
        return last, x - (pos - len(block.cr.atoms_of(last)))
    return None, 0


def _lost_revisions(b_paras: list, c_paras: list) -> bool:
    """Whether a revision the baseline paragraphs hold (by kind, author,
    date and text) is gone from the current ones: accepted or rejected
    since, so rejecting everything cannot give the baseline's text."""
    have = Counter(r[0:1] + r[2:] for p in c_paras for r in _revision_record(p))
    for p in b_paras:
        for r in _revision_record(p):
            key = r[0:1] + r[2:]
            if not have[key]:
                return True
            have[key] -= 1
    return False


def _rev_identity(atom: _Atom) -> tuple | None:
    """The tracked change an atom sits in, as (kind, author, date): what
    stays the same when Word saves the file again (ids are renumbered)."""
    node = atom.run if atom.run is not None else atom.el
    while node is not None:
        if node.tag in _REVISION:
            return etree.QName(node).localname, node.get(_AUTHOR), node.get(_DATE)
        node = node.getparent()
    return None


def _inside_revision(old: list[_Atom], new: list[_Atom], block: _Block) -> str | None:
    """Why a stretch that differs only in already-tracked text is an edit
    made with Track Changes off inside an existing tracked change (None when
    it is tracked work: a baseline change accepted or rejected, a new one
    made since). Such an edit cannot be marked: Word's Reject All would not
    give back the baseline.
    - words of one tracked change replaced by words of the same change;
    - any words added to or removed from a tracked move that both versions
      hold (rejecting a move puts its moved text back as it now reads)."""
    def ids(atoms):
        return {_rev_identity(a) for a in atoms if a.label != "P" and a.kind != MARK} - {None}

    old_ids, new_ids = ids(old), ids(new)
    if old_ids & new_ids:
        return ("words inside an earlier tracked change were changed with Track Changes "
                "off; mark that in Word")
    moves = {i for i in old_ids | new_ids if i[0] in ("moveFrom", "moveTo")}
    if moves and moves & ids(block.b_atoms) & ids(block.c_atoms):
        return ("words inside an earlier tracked move were changed with Track Changes off; "
                "mark that in Word")
    return None


def _plan_block(s: _Session, block: _Block) -> None:
    br, cr = block.br, block.cr
    block.base_resolved = _lost_revisions(block.b_paras, block.c_paras)
    block.b_atoms = b_atoms = _block_atoms(br, block.b_paras, drop_final=block.at_end)
    block.c_atoms = c_atoms = _block_atoms(cr, block.c_paras, drop_final=block.at_end)
    if not block.c_paras:
        _plan_removed_paragraphs(block)
        return
    reported: set = set()
    for i1, i2, j1, j2 in _opcodes(b_atoms, c_atoms):
        old, new = b_atoms[i1:i2], c_atoms[j1:j2]
        para, at, before = _context(block, j1)
        if [a.key for a in old] == [a.key for a in new]:
            block.resolved += 1          # a baseline revision accepted or rejected
            continue
        if any(a.field is not None for a in old + new) \
                and not (_complete(old, br) and _complete(new, cr)):
            fields = {("c", a.field) for a in new if a.field is not None} | {
                ("b", a.field) for a in old if a.field is not None}
            if not fields <= reported:   # one item per field, however many stretches
                reported |= fields
                block.problems.append(_Problem(
                    "field", "a field's result or code differs (Word writes field results "
                    "itself); left as it is", para=para, deleted=_shown(old),
                    inserted=_shown(new), blocking=False))
            continue
        problems = _op_problems(old, new)
        if problems:
            for kind, why in problems:
                block.problems.append(_Problem(kind, why, para=para, deleted=_shown(old),
                                               inserted=_shown(new)))
            continue
        inside = _inside_revision(old, new, block)
        if inside:
            block.problems.append(_Problem("inside_revision", inside, para=para,
                                           deleted=_shown(old), inserted=_shown(new)))
            continue
        material = [a for a in old if a.label == "P"]
        if len(material) != len(old):
            block.resolved += 1
        wrap, marks_in = [], []
        k = j1
        while k < j2:
            a = c_atoms[k]
            if a.label != "P":
                k += 1
            elif a.kind == MARK:
                marks_in.append(k)
                k += 1
            else:
                e = k
                while e < j2 and c_atoms[e].label == "P" and c_atoms[e].kind != MARK:
                    e += 1
                wrap.append((k, e))
                k = e
        if not material and not wrap and not marks_in:
            continue                     # only already-tracked text differs
        x = j1
        if material:
            top = any(a.kind == MARK for a in material)
            link = any(a.link for a in material)

            def fits(cand):
                spot = _spot(block, block.c_paras, c_atoms, cand, top_level=top, link=link)
                return spot is not None and (spot[0] != "end" or material[-1].kind == MARK)

            x = next((cand for cand in range(j1, j2 + 1) if fits(cand)), None)
            if x is None:
                block.problems.append(_Problem(
                    "position", "the removed words would go back inside an earlier tracked "
                    "change or a field; mark that in Word", para=para,
                    deleted=_shown(old), inserted=_shown(new)))
                continue
        shown_new = [c_atoms[i] for i in range(j1, j2)
                     if c_atoms[i].label == "P" and (c_atoms[i].kind != MARK or i in marks_in)]
        change = _Change(_shown(material), _shown(shown_new), para, before, at)
        block.plans.append(_Plan(j1, j2, x, wrap, marks_in, material, change))


def _plan_removed_paragraphs(block: _Block) -> None:
    """Paragraphs only the baseline has: put back whole, marked deleted."""
    material = []
    for p in block.b_paras:
        atoms = block.br.atoms_of(p)
        body = [a for a in atoms if a.kind != MARK]
        mark = atoms[-1]
        plain = [a for a in body if a.label == "P"]
        if mark.label != "P":
            if plain:
                block.problems.append(_Problem(
                    "paragraph", "a removed paragraph's break was itself a tracked change; "
                    "mark that in Word", para=block.nxt if block.nxt is not None and
                    block.nxt.tag == _P else block.prev, deleted=_shown(body)))
            else:
                block.resolved += 1
            continue
        if len(plain) != len(body):
            block.resolved += 1
        problems = _op_problems(atoms, [])
        if problems or not _complete(plain, block.br):
            for kind, why in problems or [("field", "a removed paragraph holds part of a "
                                           "field that runs on; mark that in Word")]:
                block.problems.append(_Problem(kind, why, para=block.prev if block.prev is
                                               not None and block.prev.tag == _P else
                                               block.nxt, deleted=_shown(body)))
            continue
        material.extend(plain + [mark])
    if material:
        anchor = block.nxt if block.nxt is not None and block.nxt.tag == _P else block.prev
        change = _Change(_shown(material), "", anchor, "", 0)
        block.plans.append(_Plan(0, 0, 0, [], [], material, change))


def _op_problems(old: list[_Atom], new: list[_Atom]) -> list[tuple[str, str]]:
    out = []
    for a in old:
        if a.label != "P":
            continue
        if a.kind == OBJECT:
            out.append((a.what, f"a {a.what} was removed; mark that in Word"))
        elif not a.ok:
            out.append(("container", "the removed words sat in content this tool does not "
                        "mark; mark that in Word"))
        elif a.kind == MARK and a.what == "section break":
            out.append(("section break", "a section break was removed; mark that in Word"))
    for a in new:
        if a.label == "D":
            out.append(("deletion", "words deleted with Track Changes on that the baseline "
                        "does not have; mark that in Word"))
        elif a.label != "P":
            continue
        elif a.kind == OBJECT and a.what not in _WRAPPABLE:
            out.append((a.what, f"a {a.what} was added; mark that in Word"))
        elif not a.ok:
            out.append(("container", "the new words sit in content this tool does not "
                        "mark; mark that in Word"))
        elif a.kind == MARK and a.what == "section break":
            out.append(("section break", "a section break was added; mark that in Word"))
    return list(dict.fromkeys(out))


def _context(block: _Block, x: int):
    """(paragraph, offset in its shown text, up to 40 shown characters
    before) for block atom index x of the current side, as read at planning."""
    para, local = _locate(block, block.c_paras, x)
    if para is None:
        return block.prev, 0, ""
    atoms = block.cr.atoms_of(para)[:local]
    text = "".join(a.ch for a in atoms if a.label != "D" and a.kind in (TEXT, ATOMIC))
    return para, len(text), text[-40:]


# ------------------------------------------------------------- placement


def _content(el) -> bool:
    return isinstance(el.tag, str) and (el.tag == _R or el.tag in _MATH
                                        or next(el.iter(_R), None) is not None)


def _climb(node, p, *, after: bool, top_level: bool, link: bool):
    """The element to put new material after (or before) so that it sits at
    the edge of node's containers: out of a revision whose last (first)
    content node is, out of an inline container unless the material belongs
    in a link. None when the spot is strictly inside a revision, a field, a
    content control or an unknown container, or inside any container when a
    paragraph break must go there."""
    while node.getparent() is not p:
        parent = node.getparent()
        if parent is None:
            return None
        sibs = node.itersiblings() if after else node.itersiblings(preceding=True)
        edge = not any(_content(sib) for sib in sibs)
        if parent.tag in _REVISION:
            if not edge:
                return None
            node = parent
        elif parent.tag in _INLINE:
            if not edge:
                return None if top_level else node
            if top_level or not (link and parent.tag == _HLINK):
                node = parent
            else:
                return node
        elif parent.tag == _SDTC and edge:
            node = parent.getparent()
        else:
            return None
    return node


def _spot(block: _Block, paras: list, c_atoms: list[_Atom], x: int, *, top_level: bool,
          link: bool):
    """Where material put back at block index x goes: ("after", el),
    ("before", el) or ("start", p), el a child of p or of an inline
    container; None when x is no place for it."""
    para, local = _locate(block, paras, x)
    if para is None:
        return None
    body = [a for a in block.cr.atoms_of(para) if a.kind != MARK]
    if local > len(body):
        # Past the block's last paragraph break: whole paragraphs go after
        # that paragraph (the caller checks the material ends in a break).
        return ("end", para)
    left = body[local - 1] if 0 < local <= len(body) else None
    right = body[local] if local < len(body) else None
    if left is not None and right is not None and left.field is not None \
            and left.field == right.field:
        return None                      # inside a field
    if left is not None and right is not None and left.run is right.run:
        # The middle of one run: fine when the run is plain text sitting in
        # the paragraph or an inline container (the run is cut there first).
        node = left.run
        chain = []
        parent = node.getparent()
        while parent is not None and parent is not para:
            chain.append(parent.tag)
            parent = parent.getparent()
        if parent is None or any(tag not in _INLINE | {_SDTC, _SDT} for tag in chain):
            return None
        if top_level and chain:
            return None
        return ("after", node)
    if left is not None:
        got = _climb(left.run if left.run is not None else left.el, para, after=True,
                     top_level=top_level, link=link)
        return ("after", got) if got is not None else None
    if right is not None:
        got = _climb(right.run if right.run is not None else right.el, para, after=False,
                     top_level=top_level, link=link)
        return ("before", got) if got is not None else None
    return ("start", para)


# ------------------------------------------------------------- XML surgery


def _preserve(t) -> None:
    text = t.text or ""
    if text != text.strip() or not text:
        t.set(_XML_SPACE, "preserve")
    elif t.get(_XML_SPACE) == "preserve" and any(c in text for c in "\t\n\r"):
        pass  # kept control characters: without preserve Word shows each as a space
    else:
        t.attrib.pop(_XML_SPACE, None)


def _split_run(run, child, off: int, ids) -> bool:
    """Cut run so that a run ends right before offset off of child (a text
    element) or right before child (off 0). The part before becomes a new
    run with a copy of the properties; a copied formatting change gets an id
    of its own. False when there is nothing before the cut."""
    kids = [c for c in run if c.tag != _RPR]
    i = kids.index(child)
    split_text = off > 0 and child.tag in _TEXTLIKE and off < len(child.text or "")
    if i == 0 and not split_text:
        return False
    left = etree.Element(_R, attrib=dict(run.attrib))
    rpr = run.find(_RPR)
    if rpr is not None:
        props = copy.deepcopy(rpr)
        for change in props.iter(_RPR_CHANGE):
            change.set(_ID, str(next(ids)))
        left.append(props)
    for c in kids[:i]:
        left.append(c)
    if split_text:
        head = etree.SubElement(left, child.tag, attrib=dict(child.attrib))
        head.text = child.text[:off]
        child.text = child.text[off:]
        _preserve(head)
        _preserve(child)
    run.addprevious(left)
    return True


def _cut(atoms: list[_Atom], x: int, ids) -> bool:
    """Make a run boundary between atoms x-1 and x; True when a run was cut
    (the atoms are then stale)."""
    if x <= 0 or x >= len(atoms):
        return False
    a, b = atoms[x - 1], atoms[x]
    if a.run is None or b.run is None or a.run is not b.run or a.run.tag != _R:
        return False
    return _split_run(a.run, b.el, b.off if a.el is b.el else 0, ids)


def _clean_rpr(rpr, styles: set[str]):
    if rpr is None:
        return None
    rpr = copy.deepcopy(rpr)
    for tag in (_RPR_CHANGE, _INS, _DEL, _MOVE_TO, _MOVE_FROM):
        for x in list(rpr.iter(tag)):
            x.getparent().remove(x)
    rs = rpr.find(_RSTYLE)
    if rs is not None and rs.get(_w("val")) not in styles:
        rpr.remove(rs)
    return rpr


def _clean_ppr(p, s: _Session):
    """The baseline paragraph's properties, fit for the current file: no
    revision bookkeeping, no section break, no style or list the current
    file lacks."""
    ppr = p.find(_PPR)
    ppr = copy.deepcopy(ppr) if ppr is not None else etree.Element(_PPR)
    for tag in (_PPR_CHANGE, _SECT):
        for x in list(ppr.findall(tag)):
            ppr.remove(x)
    rpr = ppr.find(_RPR)
    if rpr is not None:
        for tag in (_RPR_CHANGE, _INS, _DEL, _MOVE_TO, _MOVE_FROM):
            for x in list(rpr.iter(tag)):
                x.getparent().remove(x)
    ps = ppr.find(_PSTYLE)
    if ps is not None and ps.get(_w("val")) not in s.styles:
        ppr.remove(ps)
    num = ppr.find(_NUMPR)
    if num is not None:
        nid = num.find(_w("numId"))
        if nid is None or nid.get(_w("val")) not in s.num_ids:
            ppr.remove(num)
    return ppr


def _mark(ppr, kind: str, s: _Session, ids) -> None:
    """Mark a paragraph's mark inserted or deleted: the w:ins or w:del goes
    first in the mark's run properties, which sit before any section break
    or properties change (schema order)."""
    rpr = ppr.find(_RPR)
    if rpr is None:
        rpr = etree.Element(_RPR)
        later = next((c for c in ppr if c.tag in (_SECT, _PPR_CHANGE)), None)
        if later is not None:
            later.addprevious(rpr)
        else:
            ppr.append(rpr)
    rpr.insert(0, _tracked._wrapper(f"w:{kind}", author=s.author, rev_id=next(ids),
                                    date=s.date))


def _ppr_of(p):
    ppr = p.find(_PPR)
    if ppr is None:
        ppr = etree.Element(_PPR)
        p.insert(0, ppr)
    return ppr


def _deleted_runs(atoms: list[_Atom], s: _Session) -> list:
    """New runs holding the baseline's atoms as deleted text: one run per
    baseline run, with its properties; text as w:delText, field codes as
    w:delInstrText, tabs, breaks, symbols and field characters copied."""
    runs = []
    src = None
    run = None
    last_el = None
    for a in atoms:
        if run is None or a.run is not src:
            src = a.run
            run = etree.Element(_R)
            rpr = _clean_rpr(src.find(_RPR) if src is not None and src.tag == _R else None,
                             s.styles)
            if rpr is not None:
                run.append(rpr)
            runs.append(run)
            last_el = None
        if a.kind in (TEXT, CODE):
            tag = _DT if a.kind == TEXT else _DINSTR
            if last_el is not None and last_el.tag == tag and last_el.get("_src") == str(id(a.el)):
                last_el.text += a.key
            else:
                last_el = etree.SubElement(run, tag)
                last_el.text = a.key
                last_el.set("_src", str(id(a.el)))
        else:
            run.append(copy.deepcopy(a.el))
            last_el = None
    for r in runs:
        for el in r.iter(_DT, _DINSTR):
            el.attrib.pop("_src", None)
            _preserve(el)
    return runs


def _insert_at(anchor, el) -> tuple:
    kind, node = anchor
    if kind == "after":
        node.addnext(el)
    elif kind == "before":
        node.addprevious(el)
    else:
        ppr = node.find(_PPR)
        node.insert(1 if ppr is not None and node[0] is ppr else 0, el)
    return ("after", el)


# ------------------------------------------------------------- applying


def _current(block: _Block) -> tuple[list, list]:
    """The block's paragraphs as they stand (its own list: the paragraphs it
    started with and those it has made since), re-read, and its atoms."""
    if block.live is None:
        block.live = list(block.c_paras)
    paras = list(block.live)
    cr = block.cr
    cr.stack = [list(x) for x in block.stack]
    atoms = []
    for p in paras:
        atoms.extend(cr.paragraph(p))
    if block.at_end and atoms and atoms[-1].kind == MARK:
        atoms.pop()
    return paras, atoms


def _apply_block(s: _Session, block: _Block, ids) -> None:
    if not block.c_paras:
        _apply_removed_paragraphs(s, block, ids)
    else:
        for plan in sorted(block.plans, key=lambda pl: pl.j1, reverse=True):
            _apply_plan(s, block, plan, ids)
    block.applied = True


def _apply_plan(s: _Session, block: _Block, plan: _Plan, ids) -> None:
    # 1. The current file's new words, marked inserted where they sit.
    for start, end in reversed(plan.wrap):
        for cut in sorted({start, end} | ({plan.x} if start < plan.x < end else set()),
                          reverse=True):
            _, atoms = _current(block)
            _cut(atoms, cut, ids)
        _, atoms = _current(block)
        groups: list[list] = []
        for k in range(start, end):
            a = atoms[k]
            node = a.run if a.run is not None else a.el
            if groups and groups[-1][-1] is node:
                continue
            if not groups or k == plan.x or groups[-1][-1].getnext() is not node:
                groups.append([node])
            else:
                groups[-1].append(node)
        for group in groups:
            ins = _tracked._wrapper("w:ins", author=s.author, rev_id=next(ids), date=s.date)
            group[0].addprevious(ins)
            for node in group:
                ins.append(node)
    # 2. New paragraph breaks.
    _, atoms = _current(block)
    for k in plan.marks_in:
        _mark(_ppr_of(atoms[k].el), "ins", s, ids)
    # 3. The baseline's words and breaks, put back marked deleted.
    if not plan.material:
        return
    paras, atoms = _current(block)
    if _cut(atoms, plan.x, ids):
        paras, atoms = _current(block)
    top = any(a.kind == MARK for a in plan.material)
    link = any(a.link for a in plan.material)
    anchor = _spot(block, paras, atoms, plan.x, top_level=top, link=link)
    if anchor is None:
        raise UnsupportedStructure("re-tracking lost its place in a paragraph, so nothing was saved; "
                                   "mark these changes in Word")
    para, _ = _locate(block, paras, plan.x)
    if anchor[0] == "end":
        # Whole paragraphs the baseline had after this one.
        new = _deleted_paragraphs(plan.material, s, ids)
        for el in reversed(new):
            para.addnext(el)
        at = block.live.index(para) + 1
        block.live[at:at] = new
        plan.change.para, plan.change.at, plan.change.before = new[0], 0, ""
        return
    chunk: list[_Atom] = []
    for a in plan.material:
        if a.kind != MARK:
            chunk.append(a)
            continue
        if chunk:
            anchor = _put_deleted(anchor, chunk, s, ids)
            chunk = []
        # The paragraph break the baseline had here: everything before the
        # spot becomes a paragraph of its own, ending in that break, marked
        # deleted, with the baseline paragraph's properties.
        kind, node = anchor
        kids = [c for c in para if c.tag != _PPR]
        cut = kids.index(node) + 1 if kind == "after" else (
            kids.index(node) if kind == "before" else 0)
        first = etree.Element(_P)
        ppr = _clean_ppr(a.el, s)
        _mark(ppr, "del", s, ids)
        first.append(ppr)
        for c in kids[:cut]:
            first.append(c)
        para.addprevious(first)
        block.live.insert(block.live.index(para), first)
        if plan.change.para is para:
            # The words just before the change are in the new paragraph now.
            plan.change.para = first
        anchor = ("start", para)
    if chunk:
        _put_deleted(anchor, chunk, s, ids)


def _put_deleted(anchor, atoms: list[_Atom], s: _Session, ids) -> tuple:
    dele = _tracked._wrapper("w:del", author=s.author, rev_id=next(ids), date=s.date)
    for run in _deleted_runs(atoms, s):
        dele.append(run)
    return _insert_at(anchor, dele)


def _deleted_paragraphs(material: list[_Atom], s: _Session, ids) -> list:
    """Whole paragraphs from baseline atoms that end in paragraph breaks:
    each break closes a paragraph with that baseline paragraph's properties,
    its mark and its text marked deleted."""
    out, chunk = [], []
    for a in material:
        if a.kind != MARK:
            chunk.append(a)
            continue
        el = etree.Element(_P)
        ppr = _clean_ppr(a.el, s)
        _mark(ppr, "del", s, ids)
        el.append(ppr)
        if chunk:
            dele = _tracked._wrapper("w:del", author=s.author, rev_id=next(ids), date=s.date)
            for run in _deleted_runs(chunk, s):
                dele.append(run)
            el.append(dele)
        out.append(el)
        chunk = []
    if chunk:
        raise WordMcpError("re-tracking found words with no paragraph to go back into, so "
                           "nothing was saved; mark these changes in Word")
    return out


def _apply_removed_paragraphs(s: _Session, block: _Block, ids) -> None:
    """Paragraphs only the baseline has, put back whole and marked deleted,
    between the current paragraphs around them."""
    plan = block.plans[0] if block.plans else None
    if plan is None:
        return
    new_paras = _deleted_paragraphs(plan.material, s, ids)
    if block.nxt is not None:
        for el in new_paras:
            block.nxt.addprevious(el)
    elif block.prev is not None:
        for el in reversed(new_paras):
            block.prev.addnext(el)
    else:
        raise WordMcpError("re-tracking found nowhere to put a removed paragraph, so nothing "
                           "was saved; mark it in Word")
    block.live = list(new_paras)
    plan.change.para = new_paras[0] if new_paras else plan.change.para


# ------------------------------------------------------------- checks


def _views(atoms: list[_Atom]) -> tuple[list, list]:
    """(accept view, reject view) of atoms as keys: accepting keeps all but
    deleted text; rejecting keeps all but inserted text. A field counts as
    one item; a paragraph break compares by itself, whatever its style."""
    def view(keep):
        out, last_field = [], None
        for a in atoms:
            if not keep(a):
                continue
            if a.field is not None:
                if a.field != last_field:
                    out.append(("field",))
                last_field = a.field
                continue
            last_field = None
            out.append(PILCROW if a.kind == MARK else a.key)
        return out
    return view(lambda a: a.label != "D"), view(lambda a: a.label != "I")


def _check_block(block: _Block) -> str | None:
    """None when the block came out as planned, else what went wrong."""
    _, now = _current(block)
    acc_now, rej_now = _views(now)
    acc_was, _ = _views(block.c_atoms)
    _, rej_base = _views(block.b_atoms)
    if acc_now != acc_was:
        return "accepting the changes would not give back the current text"
    if not block.base_resolved and rej_now != rej_base:
        return "rejecting the changes would not give back the baseline's text"
    return None


def _revision_record(root) -> list[tuple]:
    """Every existing revision (insertions, deletions, moves, paragraph
    mark and property changes), as (tag, id, author, date, text), sorted."""
    tags = [_INS, _DEL, _MOVE_TO, _MOVE_FROM, _PPR_CHANGE, _w("sectPrChange"),
            _w("tblPrChange"), _w("trPrChange"), _w("tcPrChange")]
    out = []
    for el in root.iter(*tags):
        text = "".join(t.text or "" for t in el.iter(_T, _DT))
        out.append((etree.QName(el).localname, el.get(_ID), el.get(_AUTHOR),
                    el.get(_DATE), text))
    return sorted(out, key=lambda r: tuple(str(x) for x in r))


def _accepted_texts(root) -> list[str]:
    """Every paragraph's text once all revisions are accepted (the
    product's own resolver), on a copy."""
    from .revisions import _process_part

    work = copy.deepcopy(root)
    for _ in range(20):
        if not _process_part(work, accept=True, author=None):
            break
    return [_runmap.build_map(p)[0] for p in work.iter(_P)]


# ------------------------------------------------------------- the op


def _referenced_notes(pkg, kind: str) -> list[str]:
    tag = _w(f"{kind}Reference")
    seen, out = set(), []
    for ref in pkg.body().iter(tag):
        nid = ref.get(_ID)
        if nid is not None and nid not in seen:
            seen.add(nid)
            out.append(nid)
    return out


def _note(pkg, kind: str, nid: str):
    part = f"word/{kind}s.xml"
    if not pkg.has_part(part):
        return None
    for note in pkg.root(part).iter(_w(kind)):
        if note.get(_ID) == nid:
            return note
    return None


def _story_texts(pkg) -> list[tuple]:
    """Headers and footers as sorted texts, to tell whether one changed."""
    from .stories import story_parts

    out = []
    for part in story_parts(pkg, notes=False):
        out.append(tuple(_runmap.build_map(p)[0] for p in pkg.root(part).iter(_P)))
    return sorted(out)


def _place_of(s: _Session, para, body_places) -> str:
    """How a result names the paragraph a change is in."""
    if para is None:
        return "the document"
    node = para
    while node is not None:
        hit = s.note_places.get(id(node))
        if hit is not None and hit[0] is node:
            return hit[1]
        node = node.getparent()
    return body_places.get(para) or "a paragraph"


def _change_dict(s: _Session, change: _Change, body_places) -> dict:
    from .text import _change_where

    where = _change_where({"place": _place_of(s, change.para, body_places),
                           "at": change.at, "before": change.before})
    return {"where": where, "deleted": change.deleted, "inserted": change.inserted}


def _problem_dict(s: _Session, problem: _Problem, body_places) -> dict:
    out = {"where": _place_of(s, problem.para, body_places), "kind": problem.kind,
           "why": problem.why}
    if problem.deleted:
        out["deleted"] = problem.deleted
    if problem.inserted:
        out["inserted"] = problem.inserted
    return out


def _listed(items: list[dict], key: str) -> dict:
    out = {key: items[:LISTED]}
    if len(items) > LISTED:
        out[f"{key}_not_shown"] = len(items) - LISTED
    return out


def retrack(cur_pkg, base_pkg, *, author: str, preview: bool,
            skip_untrackable: bool) -> dict:
    """Mark the current file's edits since the baseline as tracked changes
    (see the module docstring), in memory: the caller saves. preview plans
    and reports and changes nothing. Raises RetrackRefused, changing
    nothing, when something cannot be marked and skip_untrackable is off."""
    from .text import _Places

    s = _Session(base_pkg, cur_pkg, author=author, date=_tracked.now_iso())
    s.note_places = {}
    parts = ["word/document.xml"]
    s.compare("word/document.xml", base_pkg.body(), cur_pkg.body(),
              _Reader(base_pkg, "word/document.xml"), _Reader(cur_pkg, "word/document.xml"))
    for kind in ("footnote", "endnote"):
        b_ids, c_ids = _referenced_notes(base_pkg, kind), _referenced_notes(cur_pkg, kind)
        if not b_ids and not c_ids:
            continue
        if len(b_ids) != len(c_ids):
            s.problems.append(_Problem(
                kind, f"a {kind} was added or removed, so the {kind}s were not compared; "
                "mark that in Word"))
            continue
        part = f"word/{kind}s.xml"
        br, cr = _Reader(base_pkg, part), _Reader(cur_pkg, part)
        for number, (bid, cid) in enumerate(zip(b_ids, c_ids), start=1):
            b_note, c_note = _note(base_pkg, kind, bid), _note(cur_pkg, kind, cid)
            if b_note is None or c_note is None:
                continue
            s.note_places[id(c_note)] = (c_note, f"{kind} {number}")
            s.compare(part, b_note, c_note, br, cr)
        parts.append(part)
    if _story_texts(base_pkg) != _story_texts(cur_pkg):
        s.problems.append(_Problem(
            "header or footer", "a header or footer changed; this tool marks the body, its "
            "tables and the notes, so mark that in Word"))

    problems = s.problems + [p for b in s.blocks for p in b.problems]
    blocking = [p for p in problems if p.blocking]
    if blocking and not skip_untrackable:
        places = _Places(cur_pkg)
        listed = [_problem_dict(s, p, places) for p in blocking]
        kinds = list(dict.fromkeys(p.kind for p in blocking))
        raise RetrackRefused(
            f"{len(blocking)} change(s) since the baseline cannot be marked as tracked "
            f"changes ({', '.join(kinds)}), so nothing was changed",
            hint=("Mark those in Word with Track Changes on, or call again with "
                  "skip_untrackable=true to mark everything else and leave those as they "
                  "are; details.not_markable lists each one and where it is."),
            details={"not_markable": listed[:LISTED], "count": len(blocking)})

    roots = {part: cur_pkg.root(part) for part in parts if cur_pkg.has_part(part)}
    records = {part: _revision_record(root) for part, root in roots.items()}
    first_id = max(_tracked.next_rev_id(r) for r in roots.values())
    ids = itertools.count(first_id)
    work = [b for b in s.blocks if b.trackable and b.plans]
    if not preview and work:
        accepted = {part: _accepted_texts(root) for part, root in roots.items()}
        for block in work:
            _apply_block(s, block, ids)
        for block in work:
            trouble = _check_block(block)
            if trouble is not None:
                raise WordMcpError(
                    f"re-tracking did not come out as planned ({trouble}), so nothing was "
                    "saved; mark these changes in Word, or compare the two files with "
                    "word_app com_multi_document")
        mine = {str(i) for i in range(first_id, next(ids))}
        for part, root in roots.items():
            now = [r for r in _revision_record(root) if r[1] not in mine]
            if now != records[part] or _accepted_texts(root) != accepted[part]:
                raise WordMcpError(
                    "re-tracking would have changed an existing tracked change or the "
                    "current text, so nothing was saved; mark these changes in Word")
        for part in {b.part for b in work}:
            cur_pkg.mark_dirty(part)

    places = _Places(cur_pkg)
    changes = [p.change for b in work for p in b.plans]
    order = {id(el): k for k, el in enumerate(
        el for root in roots.values() for el in root.iter(_P))}
    changes.sort(key=lambda c: (order.get(id(c.para), 1 << 30), c.at))
    fields = [p for p in problems if not p.blocking]
    result: dict = {}
    if preview:
        result["preview"] = True
    result["marked"] = {"changes": len(changes),
                        "paragraphs": len({id(c.para) for c in changes})}
    result.update(_listed([_change_dict(s, c, places) for c in changes], "changes"))
    if blocking:
        result.update(_listed([_problem_dict(s, p, places) for p in blocking], "not_marked"))
    if fields:
        result.update(_listed([_problem_dict(s, p, places) for p in fields],
                              "fields_left_alone"))
    if s.formatting:
        result["formatting_not_tracked"] = {
            "count": len(s.formatting),
            "paragraphs": [_place_of(s, p, places) for p in s.formatting[:LISTED]]}
    # The baseline's own tracked changes that are gone from the current file
    # (accepted or rejected since): reported, never marked.
    remaining = Counter(r[0:1] + r[2:] for rec in records.values() for r in rec)
    resolved = 0
    for part in parts:
        if base_pkg.has_part(part):
            for r in _revision_record(base_pkg.root(part)):
                key = r[0:1] + r[2:]
                if remaining[key]:
                    remaining[key] -= 1
                else:
                    resolved += 1
    if resolved:
        result["baseline_revisions_resolved"] = resolved
    result["existing_revisions_kept"] = sum(len(r) for r in records.values())
    result["summary"] = _summary(result, author, preview, len(blocking), len(fields))
    return result


def _plural(n: int, one: str, many: str) -> str:
    return f"{n} {one if n == 1 else many}"


def _summary(result: dict, author: str, preview: bool, skipped: int, fields: int) -> str:
    n = result["marked"]["changes"]
    m = result["marked"]["paragraphs"]
    if n:
        verb = "Would mark" if preview else "Marked"
        text = (f"{verb} {_plural(n, 'change', 'changes')} in "
                f"{_plural(m, 'paragraph', 'paragraphs')} as tracked changes, signed "
                f"{author}.")
    elif skipped:
        text = "Would mark nothing." if preview else "Marked nothing."
    else:
        text = ("Found no untracked edits to mark: apart from tracked changes, the document "
                "matches the baseline.")
    if skipped:
        text += (f" {_plural(skipped, 'change', 'changes')} could not be marked and "
                 f"{'was' if skipped == 1 else 'were'} left as before (not_marked says "
                 "where).")
    if fields:
        text += (f" {_plural(fields, 'field difference', 'field differences')} (citations, "
                 "cross-references and the like) left as Word wrote them.")
    if "formatting_not_tracked" in result:
        text += " Formatting changes are not tracked; formatting_not_tracked lists them."
    if preview:
        text += " Nothing was changed (preview)."
    return text
