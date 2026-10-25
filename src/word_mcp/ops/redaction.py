"""Redaction: TRUE removal of matched text from a .docx package.

Unlike a black highlight or hidden-text formatting (which leave the text in
the XML for anyone to extract), redact_text REPLACES the matched characters
in the underlying XML with the replacement string. Matching is runmap-safe:
a secret Word has fragmented across several runs (formatting boundaries,
revision-save ids) is still found and removed as one match.

THE PROMISE. A redaction reports success only when a re-scan of the SAVED
file finds no target anywhere this module reads, in any capitalization
(server.redact_text re-reads the persisted file under the same write lock).
Anything left, for whatever reason, makes the call REDACTION_INCOMPLETE with
the true saved or unchanged state (finish()).

ONE MATCHER. _Target produces every span: the scrub, the replacement
precheck and the verifier all use it, on ORIGINAL text offsets. Literal
case-insensitive matching folds a copy of the text but keeps a map from each
folded character back to the original one, so a splice never lands on a
folded offset (Unicode folding changes lengths: ss for a sharp s).

The case rule (CASE_RULE, language-neutral): full Unicode case folding, with
the dotted and dotless i (U+0130, U+0131) folded to i, so I, i, the dotted
capital I and the dotless i all match one another, and the sharp s matches
ss and the capital sharp s. No other normalization: a letter written as a
base letter plus a combining mark does not match its precomposed form.

Literal targets:
- ignore_case unset (the default) or false removes exact case only; true
  removes every capitalization. The verifier ALWAYS runs case-insensitively,
  so a remaining variant makes the call incomplete under every setting
  (ignore_case controls what is removed, never what may be called clean).
- whole_word unset: a would-be match inside a longer Unicode word token
  ("Mark" in "Marketing") refuses the call before any change, so the caller
  says which is meant; true removes standalone words only (the embedded ones
  remain and are reported); false removes substrings. Word characters are
  the regex module's Unicode \\w (letters, marks, digits, connector
  punctuation, joiners), not linguistic segmentation.
Regex targets keep their own case and boundaries: never broadened, never
wrapped.

Scrubbed (location classes):
- body text including tables, headers and footers, footnotes and endnotes,
  comments (runmap-safe)
- complex-field instruction text (fragments joined per field) and simple
  field instructions, never a bookmark name or citation tag inside them
- tracked-change deleted text (fragments joined per deleted stretch)
- document properties (docProps core/app/custom)
- hyperlink tooltips and hyperlink URL targets in .rels parts
- image alt text and title (docPr / cNvPr descr and title)
- content control alias (the title Word shows)
- VML textpath string (WordArt and text watermarks)
- equation text (m:t, fragments joined per equation)
- classic chart text: a:t runs and string-cache / literal c:v values (never
  a number cache, never a c:f range formula)
- customXml bibliography sources (every value except Tag, SourceType, Guid,
  LCID and RefOrder)
Structural ids, relationship targets other than hyperlinks, formulas and
schema tokens are never rewritten.

Detected and reported, never changed (fail closed):
- bookmark names and the references to them (renaming would break them)
- content control tags, bound content controls and their customXml data
  (Word refills a bound control from its data)
- chartEx (newer) charts
- the chart's embedded workbook: every XML and .rels entry inside it is
  scanned (located through the chart's own relationship); a match, or a
  workbook that cannot be read, makes the result incomplete
- text only Reject All would show (unchanged text plus deleted text, the
  insertions left out, across tracked paragraph marks too): resolve the
  tracked changes first
- XML comments and processing instructions in parts this run does not
  rewrite (a rewritten Word part is saved without any; a matching one in a
  scrubbed customXml part is removed), text between elements (mixed
  content), free-form customXml
- link addresses and field codes read percent-decoded ('+' as a space): a
  hyperlink target is scrubbed on its decoded form and the replacement
  written percent-encoded; anything else decoded only fails closed
- part names (zip entry names), never renamed

Never examined, listed under not_examined: pixels in images and scans,
embedded objects other than chart workbooks, VBA, thumbnails, fonts, and
binary entries inside a chart workbook.

Atomicity: all targets are validated, and the replacement checked, before
anything is touched; nothing in this module writes to disk. The caller saves
via DocxPackage.save, which is atomic and validated.
"""

from __future__ import annotations

import functools
import io
import re
import zipfile
from urllib.parse import quote as _url_quote

import regex as _uregex
from lxml import etree

from ..core import xmlsafe
from ..core.errors import SurfaceRefusal, WordMcpError
from ..core.package import DocxPackage, part_rels_name, qn
from . import _regex, _runmap

CLEAN_MEANS = (
    "clean means no target is left in any capitalization in any text or XML part, or in any "
    "chart workbook, and nothing that should be read could not be. Bookmark names, content "
    "control tags, bound content controls, chartEx charts and chart workbooks are checked "
    "here but never changed by redact_text. Image pixels, scans and other embedded objects "
    "are never examined (not_examined lists them).")

CASE_RULE = (
    "Literal targets match exact case unless ignore_case is true. The check "
    "after saving always ignores case, using full Unicode case folding with "
    "every i form (I, i, dotted capital I, dotless i) treated as one letter "
    "and the sharp s matching ss. Regex targets keep their own case rules.")

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_V_NS = "urn:schemas-microsoft-com:vml"
_C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_CX_NS = "http://schemas.microsoft.com/office/drawing/2014/chartex"
_B_NS = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
_SML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

#: What may ride in a result: residual entries kept, characters of a found
#: string, examples per target in the whole_word refusal.
RESIDUAL_CAP = 40
FOUND_CHARS = 80
EXAMPLE_CAP = 5
#: The remaining-by-class summary keeps this many classes.
CLASS_CAP = 12

# ------------------------------------------------------------- the matcher

_TURKIC_I = str.maketrans({"İ": "i", "ı": "i"})
_WORD_CHAR = _uregex.compile(r"\w")


@functools.lru_cache(maxsize=4096)
def _is_word_char(ch: str) -> bool:
    return bool(_WORD_CHAR.match(ch))


def _fold(text: str) -> tuple[str, list[int] | None]:
    """(folded text, map from each folded character to the original index
    it came from; None when the fold kept every length)."""
    if text.isascii():
        return text.lower(), None
    quick = text.translate(_TURKIC_I).casefold()
    if len(quick) == len(text):
        return quick, None  # every character folded to exactly one
    out: list[str] = []
    src: list[int] = []
    for i, ch in enumerate(text):
        f = ch.translate(_TURKIC_I).casefold()
        out.append(f)
        src.extend([i] * len(f))
    return "".join(out), src


def _embedded(text: str, s: int, e: int) -> bool:
    """Whether text[s:e] continues a longer word on either side: a word
    character at the edge of the match next to a word character outside."""
    return bool(
        (s > 0 and _is_word_char(text[s]) and _is_word_char(text[s - 1]))
        or (e < len(text) and _is_word_char(text[e - 1]) and _is_word_char(text[e])))


def _token(text: str, s: int, e: int) -> str:
    """The whole word token a match sits in (for the whole_word refusal)."""
    a, b = s, e
    while a > 0 and _is_word_char(text[a - 1]) and s - a < 40:
        a -= 1
    while b < len(text) and _is_word_char(text[b]) and b - e < 40:
        b += 1
    return text[a:b]


def _found_text(text: str, s: int, e: int, kind: str) -> str:
    """What the answer shows for a hit: the matched text, or for a match
    inside a longer word the whole word (Marketing, not Mark), so the user
    can be told which words are involved."""
    return _token(text, s, e) if kind == "inside_word" else text[s:e]


class _Target:
    """One validated target: its spans for removal (the requested mode) and
    its safety hits (every capitalization, every substring), both on the
    original text's offsets."""

    __slots__ = ("index", "find", "regex", "ignore_case", "whole_word", "_folded",
                 "_compiled")

    def __init__(self, index: int, find: str, use_regex: bool,
                 ignore_case: bool | None, whole_word: bool | None):
        self.index = index
        self.find = find
        self.regex = use_regex
        self.ignore_case = ignore_case
        self.whole_word = whole_word
        self._folded = None if use_regex else _fold(find)[0]
        self._compiled = _regex.compile_user_pattern(find) if use_regex else None

    def _regex_spans(self, text: str, refuse_empty: bool) -> list[tuple[int, int]]:
        if not text:
            return []
        try:
            found = list(self._compiled.finditer(text, timeout=_regex.TIMEOUT_S))
        except TimeoutError as exc:
            raise WordMcpError(
                f"regex {self.find!r} exceeded {_regex.TIMEOUT_S:.0f}s: catastrophic "
                "backtracking is likely (nested quantifiers such as (a+)+). Nothing was "
                "changed; simplify the pattern.") from exc
        out = []
        for m in found:
            if m.start() == m.end():
                if refuse_empty:
                    raise WordMcpError(
                        f"regex {self.find!r} matched an empty string in the document (a "
                        "lookaround or an optional pattern can match between characters), "
                        "so it would redact nothing there. Nothing was changed. Make the "
                        "pattern match at least one character.")
                continue
            out.append((m.start(), m.end()))
        return out

    def _exact_spans(self, text: str) -> list[tuple[int, int]]:
        out, pos, n = [], 0, len(self.find)
        while True:
            pos = text.find(self.find, pos)
            if pos < 0:
                return out
            out.append((pos, pos + n))
            pos += n

    def _folded_spans(self, text: str) -> list[tuple[int, int]]:
        if not text:
            return []
        folded, src = _fold(text)
        f = self._folded
        if f not in folded:
            return []
        out: list[tuple[int, int]] = []
        pos = 0
        while True:
            k = folded.find(f, pos)
            if k < 0:
                break
            end = k + len(f)
            span = (k, end) if src is None else (src[k], src[end - 1] + 1)
            if out and span[0] < out[-1][1]:
                # two folded hits inside one expanded character: one span
                span = (out[-1][0], max(out[-1][1], span[1]))
                out[-1] = span
            else:
                out.append(span)
            pos = end
        return out

    def removal(self, text: str) -> list[tuple[int, int, bool]]:
        """(start, end, inside_a_longer_word) of every span the requested
        mode removes."""
        if self.regex:
            return [(s, e, False) for s, e in self._regex_spans(text, True)]
        if not text:
            return []
        spans = self._folded_spans(text) if self.ignore_case else self._exact_spans(text)
        out = []
        for s, e in spans:
            inside = _embedded(text, s, e)
            if inside and self.whole_word is True:
                continue
            out.append((s, e, inside))
        return out

    def hits(self, text: str) -> list[tuple[int, int, str]]:
        """The safety pass: (start, end, kind) of every occurrence in any
        capitalization, inside words too. kind: requested (the requested
        mode would remove it), other_case, inside_word."""
        if self.regex:
            return [(s, e, "requested") for s, e in self._regex_spans(text, False)]
        out = []
        for s, e in self._folded_spans(text):
            if not (self.ignore_case is True or text[s:e] == self.find):
                kind = "other_case"
            elif self.whole_word is True and _embedded(text, s, e):
                kind = "inside_word"
            else:
                kind = "requested"
            out.append((s, e, kind))
        return out


# ------------------------------------------------------- encoded addresses

_PCT_ESCAPE = re.compile(r"%([0-9A-Fa-f]{2})")


def _url_view(raw: str, plus: str) -> tuple[str, list[tuple[int, int, bool]]]:
    """A link address as a reader sees it: percent escapes decoded (UTF-8,
    else the byte on its own), and '+' read as a space after the first '?'
    or '#' (plus='query'), everywhere (plus='all') or nowhere (plus='none').

    Returns (decoded text, units): units[i] is (raw start, raw end, safe) for
    decoded character i, so a span found in the decoded text maps back to
    whole escapes in the raw address. safe is False for a byte that is not
    valid UTF-8 (decoded on its own): a match touching one is never
    rewritten, so the check after saving reports it (fail closed)."""
    out: list[str] = []
    units: list[tuple[int, int, bool]] = []
    query = min((k for k in (raw.find("?"), raw.find("#")) if k >= 0), default=len(raw))
    i, n = 0, len(raw)
    while i < n:
        m = _PCT_ESCAPE.match(raw, i)
        if m:
            # collect the run of escapes, then decode it sequence by sequence
            run: list[tuple[int, int]] = []  # (byte, raw start)
            j = i
            while True:
                mm = _PCT_ESCAPE.match(raw, j)
                if not mm:
                    break
                run.append((int(mm.group(1), 16), j))
                j = mm.end()
            k = 0
            while k < len(run):
                lead = run[k][0]
                size = (1 if lead < 0x80 else 2 if 0xC2 <= lead <= 0xDF
                        else 3 if 0xE0 <= lead <= 0xEF else 4 if 0xF0 <= lead <= 0xF4 else 0)
                ch = None
                if size and k + size <= len(run):
                    try:
                        ch = bytes(b for b, _s in run[k:k + size]).decode("utf-8")
                    except UnicodeDecodeError:
                        ch = None
                if ch is not None and len(ch) == 1:
                    start = run[k][1]
                    end = run[k + size][1] if k + size < len(run) else j
                    out.append(ch)
                    units.append((start, end, True))
                    k += size
                else:
                    start = run[k][1]
                    out.append(chr(lead))
                    units.append((start, start + 3, False))
                    k += 1
            i = j
            continue
        ch = raw[i]
        if ch == "+" and (plus == "all" or (plus == "query" and i > query)):
            ch = " "
        out.append(ch)
        units.append((i, i + 1, True))
        i += 1
    return "".join(out), units


def _encoded_hits(t: "_Target", raw: str) -> list[tuple[int, int, str, str]]:
    """Matches of target t that only the decoded address shows: (raw start,
    raw end, kind, decoded text), in either reading of '+'. A match whose raw
    text already reads the same is left to the plain scan."""
    if "%" not in raw and "+" not in raw:
        return []
    seen: dict[tuple[int, int], tuple[str, str]] = {}
    for plus in ("none", "all"):
        text, units = _url_view(raw, plus)
        if text == raw:
            continue
        for s, e, kind in t.hits(text):
            a, b = units[s][0], units[e - 1][1]
            if raw[a:b] == text[s:e]:
                continue  # the plain scan counts it
            seen.setdefault((a, b), (kind, text[s:e]))
    return [(a, b, kind, found) for (a, b), (kind, found) in sorted(seen.items())]


# ---------------------------------------------------------------- validation

_TARGET_KEYS = ("find", "regex", "ignore_case", "whole_word")


def _flag(value, name: str, where: str) -> bool | None:
    if value is None:
        return None
    if not isinstance(value, bool):
        raise WordMcpError(
            f"{where}: {name} must be true or false (a JSON boolean), not {value!r}. "
            "Nothing was changed.")
    return value


def _validate_targets(targets, *, ignore_case=None, whole_word=None) -> list[_Target]:
    """Normalize and validate every target BEFORE any mutation (atomicity).

    Refuses empty literals and regexes that can match the empty string
    (mirrors the find_text guard: a zero-width match would 'redact' at every
    position and rewrite the whole document into replacement strings).
    ignore_case and whole_word (call-wide, or per literal target) must be
    real booleans.
    """
    if not targets or not isinstance(targets, list):
        raise WordMcpError("give at least one target: {find, regex?}")
    call_ic = _flag(ignore_case, "ignore_case", "the call")
    call_ww = _flag(whole_word, "whole_word", "the call")
    norm: list[_Target] = []
    for i, t in enumerate(targets):
        if not isinstance(t, dict) or "find" not in t:
            raise WordMcpError(
                f"target {i} must be a dict with a 'find' key "
                "(optional 'regex': true)"
            )
        unknown = set(t) - set(_TARGET_KEYS)
        if unknown:
            raise WordMcpError(
                f"target {i} has unknown key(s) {sorted(unknown)}; "
                "allowed: " + ", ".join(_TARGET_KEYS)
            )
        find = t["find"]
        if not isinstance(find, str):
            raise WordMcpError(f"target {i}: 'find' must be a string")
        use_regex = bool(_flag(t.get("regex"), "regex", f"target {i}"))
        t_ic = _flag(t.get("ignore_case"), "ignore_case", f"target {i}")
        t_ww = _flag(t.get("whole_word"), "whole_word", f"target {i}")
        if use_regex:
            if t_ic is not None or t_ww is not None:
                raise WordMcpError(
                    f"target {i} is a regex, which keeps its own case and boundaries: write "
                    "(?i) for any case and \\b for word edges instead of ignore_case or "
                    "whole_word. Nothing was changed.")
            if _regex.finditer(find, ""):
                raise WordMcpError(
                    f"regex {find!r} can match the empty string and would "
                    "match at every position; anchor the pattern; nothing "
                    "was changed"
                )
            norm.append(_Target(i, find, True, None, None))
            continue
        if not find:
            raise WordMcpError(
                f"target {i}: empty literal find string refused; nothing "
                "was changed"
            )
        norm.append(_Target(i, find, False, call_ic if t_ic is None else t_ic,
                            call_ww if t_ww is None else t_ww))
    return norm


def _check_replacement(targets: list[_Target], replacement: str) -> None:
    """R5: a replacement any target matches (in any capitalization) would
    leave the target in the file. Refused before any change."""
    for t in targets:
        if t.hits(replacement):
            raise SurfaceRefusal(
                "BAD_PARAMS",
                f"the replacement {replacement!r} contains {t.find!r} (a target, in some "
                "capitalization), so the redacted file would still hold it. Nothing was "
                "changed. Tell the user their replacement was refused because it still "
                "contains the text being removed, and ask what to use instead. A replacement "
                "that matches no target, such as [REDACTED] or an empty string, is accepted.",
                hint=("Do not retry with another replacement, and do not use search_and_replace "
                      "to keep the text in the file. Tell the user their replacement was "
                      "refused because it still contains the text being removed, and ask what "
                      "to use instead."))


# ------------------------------------------------------------- part routing

_HEADER_FOOTER_RE = re.compile(r"word/(header|footer)\d+\.xml")
_CUSTOM_ITEM_RE = re.compile(r"customxml/item\d+\.xml")


def _all_story_parts(pkg: DocxPackage) -> dict[str, list[str]]:
    """Every story part present, grouped by scope keyword."""
    return {
        "body": ["word/document.xml"],
        "headers": [
            p for p in pkg.part_names() if _HEADER_FOOTER_RE.fullmatch(p)
        ],
        "footnotes": [
            p
            for p in ("word/footnotes.xml", "word/endnotes.xml")
            if pkg.has_part(p)
        ],
    }


def _scoped_parts(pkg: DocxPackage, scope: str) -> tuple[list[str], list[str]]:
    """(parts in scope, story parts EXCLUDED by scope). Unknown scope refused."""
    groups = _all_story_parts(pkg)
    if scope == "all":
        keys = ["body", "headers", "footnotes"]
    elif scope in groups:
        keys = [scope]
    else:
        raise WordMcpError(
            f"unknown scope: {scope!r}; use body | headers | footnotes | all"
        )
    in_scope = [p for k in keys for p in groups[k]]
    excluded = [p for k in groups for p in groups[k] if p not in in_scope]
    return in_scope, excluded


def _story_class(part: str) -> str:
    if part == "word/document.xml":
        return "body"
    if part == "word/footnotes.xml":
        return "footnotes"
    if part == "word/endnotes.xml":
        return "endnotes"
    if part == "word/comments.xml":
        return "comments"
    return "headers_footers"


#: The residual class of visible text in each story part.
_STORY_LABEL = {
    "body": "body text", "footnotes": "footnotes", "endnotes": "endnotes",
    "comments": "comments", "headers_footers": "headers and footers",
}


def _is_story_part(name: str) -> bool:
    return (name in ("word/document.xml", "word/footnotes.xml", "word/endnotes.xml",
                     "word/comments.xml") or bool(_HEADER_FOOTER_RE.fullmatch(name)))


def _ns(el) -> str | None:
    return etree.QName(el).namespace if isinstance(el.tag, str) else None


def _local(el) -> str:
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def _chart_kind(pkg: DocxPackage, name: str) -> str | None:
    """'chart' (classic), 'chartex' or None for a part under word/charts/."""
    if not name.lower().startswith("word/charts/") or not name.lower().endswith(".xml"):
        return None
    try:
        ns = _ns(pkg.root(name))
    except Exception:
        return None
    return {_C_NS: "chart", _CX_NS: "chartex"}.get(ns)


def _related_charts(pkg: DocxPackage, parts: list[str]) -> list[str]:
    """Classic chart parts the given story parts relate to (by relationship,
    never by file name)."""
    out: list[str] = []
    for part in parts:
        for target in pkg.rel_parts(part).values():
            if target not in out and _chart_kind(pkg, target) == "chart":
                out.append(target)
    return out


def _chart_workbooks(pkg: DocxPackage) -> list[tuple[str, str, str]]:
    """(chart part, workbook part, relationship kind) for every embedded
    package or OLE object a chart part's own relationships name."""
    out: list[tuple[str, str, str]] = []
    for name in pkg.part_names():
        if _chart_kind(pkg, name) is None:
            continue
        rels = pkg.find_part(part_rels_name(name))
        if rels is None:
            continue
        try:
            rel_root = pkg.root(rels)
        except Exception:
            continue
        for rel in rel_root:
            if not isinstance(rel.tag, str):
                continue
            kind = (rel.get("Type") or "").rsplit("/", 1)[-1]
            if kind not in ("package", "oleObject"):
                continue
            if (rel.get("TargetMode") or "").lower() == "external":
                continue
            target = pkg.target_part(name, rel.get("Target"))
            if target is not None:
                out.append((name, target, kind))
    return out


# ------------------------------------------------------------ field mapping


def _field_result_runs(root: etree._Element) -> set[int]:
    """ids of w:r elements sitting inside a complex field's CACHED RESULT
    (between a fldChar 'separate' and its 'end'). iter() is document order:
    a run is yielded before its own fldChar child, so the runs holding the
    begin/separate markers are correctly excluded and the runs holding the
    cached text are included.

    Returns (id_set, keepalive): lxml proxies are EPHEMERAL; without the
    keepalive list their ids get recycled by later proxies and body counts
    misattribute to field_results."""
    result: set[int] = set()
    keepalive: list = []
    state: list[str] = []  # one entry per open (possibly nested) field
    for el in root.iter():
        tag = etree.QName(el).localname if isinstance(el.tag, str) else ""
        if tag == "fldChar":
            t = el.get(qn("w:fldCharType"))
            if t == "begin":
                state.append("instr")
            elif t == "separate":
                if state:
                    state[-1] = "result"
            elif t == "end":
                if state:
                    state.pop()
        elif tag == "r" and state and state[-1] == "result":
            result.add(id(el))
            keepalive.append(el)
    return result, keepalive


def _instr_groups(root: etree._Element) -> list[list[etree._Element]]:
    """Each complex field's instruction nodes (instrText, delInstrText) in
    order, one list per field: a field code Word split over several runs is
    matched as one string."""
    groups: list[list] = []
    stack: list[list] = []
    instr = (qn("w:instrText"), qn("w:delInstrText"))
    for el in root.iter():
        if el.tag == qn("w:fldChar"):
            t = el.get(qn("w:fldCharType"))
            if t == "begin":
                stack.append([])
            elif t == "separate":
                if stack:
                    groups.append(stack[-1])
                    stack[-1] = None  # result part: no more instruction nodes
            elif t == "end":
                if stack:
                    top = stack.pop()
                    if top is not None:
                        groups.append(top)
        elif el.tag in instr:
            if stack and stack[-1] is not None:
                stack[-1].append(el)
            else:
                groups.append([el])  # a field code outside a field: on its own
    return [g for g in groups if g]


def _deleted_groups(root: etree._Element) -> list[list[etree._Element]]:
    """Deleted text (w:delText) per paragraph, in stretches: deleted
    fragments with no visible text between them are matched as one string."""
    groups: list[list] = []
    t_tag, d_tag = qn("w:t"), qn("w:delText")
    for p in root.iter(qn("w:p")):
        current: list = []
        for el in _own_nodes(p):
            if el.tag == d_tag:
                current.append(el)
            elif el.tag == t_tag and el.text:
                if current:
                    groups.append(current)
                current = []
        if current:
            groups.append(current)
    return groups


def _bookmark_names(pkg: DocxPackage) -> set[str]:
    names: set[str] = set()
    for part in pkg.part_names():
        if not _is_story_part(part):
            continue
        try:
            root = pkg.root(part)
        except Exception:
            continue
        for bm in root.iter(qn("w:bookmarkStart")):
            if bm.get(qn("w:name")):
                names.add(bm.get(qn("w:name")).lower())
    return names


_INSTR_TOKEN = re.compile(r'[^\s"\\]+')


def _protected_spans(instr: str, bookmarks: set[str]) -> list[tuple[int, int]]:
    """Spans in a field code that name something other text points at: a
    bookmark name (REF, PAGEREF, NOTEREF, HYPERLINK \\l, a bare bookmark
    field) or the source tag after CITATION. Rewriting them would break the
    reference, so the scrub leaves them and the verifier reports them."""
    out: list[tuple[int, int]] = []
    previous = ""
    for m in _INSTR_TOKEN.finditer(instr):
        word = m.group()
        if word.lower() in bookmarks or previous.upper() == "CITATION":
            out.append((m.start(), m.end()))
        previous = word
    return out


def _bound_ids(root: etree._Element) -> tuple[set[int], list]:
    """ids of every element inside a content control bound to stored data
    (w:dataBinding), plus a keepalive list (see _field_result_runs)."""
    from ..core import boundstore

    ids: set[int] = set()
    keep: list = []
    for sdt in boundstore.bound_controls(root):
        content = sdt.find(qn("w:sdtContent"))
        if content is None:
            continue
        for el in content.iter():
            ids.add(id(el))
            keep.append(el)
    return ids, keep


def _bound_store_parts(pkg: DocxPackage) -> set[str]:
    from ..core import boundstore

    out: set[str] = set()
    for part in pkg.part_names():
        if not _is_story_part(part):
            continue
        try:
            root = pkg.root(part)
        except Exception:
            continue
        for sdt in boundstore.bound_controls(root):
            try:
                name = boundstore.store_part(pkg, boundstore.binding(sdt)[0])
            except Exception:
                name = None
            if name:
                out.add(name)
    return out


# ------------------------------------------- XML comments and instructions


def _has_markup(raw: bytes) -> bool:
    """Whether a part's bytes may hold an XML comment or a processing
    instruction (a part not in UTF-8 is always parsed to find out)."""
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff") or b"\x00" in raw[:4]:
        return True
    if b"<!--" in raw:
        return True
    return raw.count(b"<?") > (1 if raw.lstrip()[:5] == b"<?xml" else 0)


def _markup_nodes(pkg: DocxPackage, name: str) -> list:
    """Every XML comment and processing instruction in a part's bytes,
    top-level ones included. Word's own parts are parsed without them
    (core.package.tree), so they are read from the bytes here; a part this
    run rewrites loses them on save. Raises when the bytes do not parse."""
    raw = pkg.raw_part(name)
    if not _has_markup(raw):
        return []
    root = xmlsafe.fromstring(raw, doc=pkg.path.name, part=name, remove_blank_text=False,
                              strip_cdata=False, remove_comments=False, remove_pis=False)
    return [*reversed(list(root.itersiblings(preceding=True))),
            *root.iter(etree.Comment, etree.ProcessingInstruction),
            *root.itersiblings()]


def _markup_text(node) -> str:
    if node.tag is etree.ProcessingInstruction:
        return f"{node.target} {node.text or ''}"
    return node.text or ""


def _markup_class(node) -> str:
    return ("XML processing instructions" if node.tag is etree.ProcessingInstruction
            else "XML comments")


def _remove_keep_tail(node) -> None:
    parent = node.getparent()
    if node.tail:
        prev = node.getprevious()
        if prev is not None:
            prev.tail = (prev.tail or "") + node.tail
        else:
            parent.text = (parent.text or "") + node.tail
    parent.remove(node)


def _drop_markup_matches(pkg: DocxPackage, part: str, sc: "_Scrub") -> bool:
    """Remove the XML comments and processing instructions that match a
    target from a part this run scrubs. A Word part is rewritten without any
    (core.package.tree drops them), so it only has to be marked for saving;
    in a customXml part the matching nodes are removed one by one, and a
    top-level one stays (the check after saving reports it). True when the
    part has to be saved."""
    if part.lower().startswith("customxml/"):
        root = pkg.root(part)
        hit = False
        for node in list(root.iter(etree.Comment, etree.ProcessingInstruction)):
            if node.getparent() is not None and sc.matches(_markup_text(node)):
                _remove_keep_tail(node)
                sc.bump("xml_comments")
                hit = True
        return hit
    try:
        nodes = _markup_nodes(pkg, part)
    except Exception:  # noqa: BLE001 - unreadable: the check reports it
        return False
    n = sum(1 for node in nodes if sc.matches(_markup_text(node)))
    if not n:
        return False
    pkg.root(part)  # parsed (without comments), so the save rewrites it
    sc.bump("xml_comments", n)
    return True


# ------------------------------------------------------------ text containers


def _is_container(el) -> bool:
    """A paragraph (WordprocessingML or DrawingML) or a spreadsheet string
    item: text inside one is matched as one string."""
    if not isinstance(el.tag, str):
        return False
    q = etree.QName(el)
    if q.localname == "p":
        return q.namespace in (_W_NS, _A_NS)
    return q.localname in ("si", "is") and q.namespace == _SML_NS


def _own_nodes(container) -> list:
    """Descendants of a container in document order, without nested
    containers or text boxes (each is its own story)."""
    out: list = []
    stack = list(reversed(container))
    while stack:
        el = stack.pop()
        if not isinstance(el.tag, str):
            continue
        if _is_container(el) or _local(el) == "txbxContent":
            continue
        out.append(el)
        stack.extend(reversed(el))
    return out


# ----------------------------------------------------------- scrubbing passes


class _Scrub:
    """Applies the requested-mode spans of every target. Counts per class;
    whole_word-unset matches inside longer words are collected for the
    refusal; matches left on purpose (bound controls, bookmark names in
    field codes) are counted under kept."""

    def __init__(self, targets: list[_Target], replacement: str):
        self.targets = targets
        self.replacement = replacement
        self.counts: dict[str, int] = {}
        self.kept: dict[str, int] = {}
        self.inside_words: dict[int, dict[str, int]] = {}

    def bump(self, cls: str, n: int = 1) -> None:
        self.counts[cls] = self.counts.get(cls, 0) + n

    def _note(self, t: _Target, text: str, s: int, e: int, inside: bool) -> None:
        if inside and t.whole_word is None:
            words = self.inside_words.setdefault(t.index, {})
            tok = _token(text, s, e)
            words[tok] = words.get(tok, 0) + 1

    def matches(self, value: str) -> bool:
        """Whether the requested mode would remove anything from value (a
        node removed whole, such as an XML comment)."""
        found = False
        for t in self.targets:
            for s, e, inside in t.removal(value):
                self._note(t, value, s, e, inside)
                found = True
        return found

    def string(self, value: str, cls: str, keep=None) -> str | None:
        """value with every match replaced, or None when nothing matched.
        keep(text, start, end) True leaves that match (counted as kept)."""
        if not value:
            return None
        changed = False
        for t in self.targets:
            for s, e, inside in reversed(t.removal(value)):
                if keep is not None and keep(value, s, e):
                    self.kept[cls] = self.kept.get(cls, 0) + 1
                    continue
                self._note(t, value, s, e, inside)
                value = value[:s] + self.replacement + value[e:]
                self.bump(cls)
                changed = True
        return value if changed else None

    def encoded_address(self, raw: str, cls: str) -> str | None:
        """A link address with every match of its DECODED form removed
        (percent escapes, and '+' as a space after '?' or '#'): the match's
        escapes are cut from the raw address and the replacement is written
        percent-encoded, so the rest of the address keeps its own bytes.
        A match touching an escape that is not valid UTF-8 is left (the
        check after saving reports it). None when nothing changed."""
        if "%" not in raw and "+" not in raw:
            return None
        changed = False
        encoded = _url_quote(self.replacement, safe="")
        for t in self.targets:
            text, units = _url_view(raw, "query")
            if text == raw:
                continue
            for s, e, inside in reversed(t.removal(text)):
                if not all(units[k][2] for k in range(s, e)):
                    continue
                self._note(t, text, s, e, inside)
                raw = raw[:units[s][0]] + encoded + raw[units[e - 1][1]:]
                self.bump(cls)
                changed = True
        return raw if changed else None

    def nodes(self, nodes: list, cls: str, keep=None) -> bool:
        """Match the nodes' text as one string, splice by original offsets:
        the replacement lands in the first node a match touches, the rest
        of the match is cut from the others."""
        nodes = [n for n in nodes if n.text]
        if not nodes:
            return False
        changed = False
        for t in self.targets:
            texts = [n.text for n in nodes]
            joined = "".join(texts)
            bounds, pos = [], 0
            for x in texts:
                bounds.append((pos, pos + len(x)))
                pos += len(x)
            touched = False
            # right to left: a splice never moves an offset still to come
            for s, e, inside in reversed(t.removal(joined)):
                if keep is not None and keep(joined, s, e):
                    self.kept[cls] = self.kept.get(cls, 0) + 1
                    continue
                self._note(t, joined, s, e, inside)
                first = True
                for k, (a, b) in enumerate(bounds):
                    if b <= s or a >= e:
                        continue
                    lo, hi = max(s - a, 0), min(e, b) - a
                    cur = texts[k]
                    texts[k] = cur[:lo] + (self.replacement if first else "") + cur[hi:]
                    first = False
                self.bump(cls)
                touched = True
            if touched:
                for n, x in zip(nodes, texts):
                    if n.text != x:
                        n.text = x
                        if _ns(n) in (_W_NS, _M_NS):
                            _runmap._preserve_space(n)
                changed = True
        return changed

    def paragraph(self, p, part_class: str, field_result_runs: set[int],
                  bound: set[int]) -> bool:
        """Runmap-safe removal in one paragraph's visible text. One runmap
        snapshot per (paragraph, target); matches applied right-to-left so
        earlier offsets stay valid (mirrors search_and_replace)."""
        changed = False
        for t in self.targets:
            text, segments = _runmap.build_map(p)
            for s, e, inside in reversed(t.removal(text)):
                affected = [g for g in segments if g.start < e and g.end > s]
                if any(id(g.run) in bound for g in affected):
                    self.kept["bound_content_controls"] = (
                        self.kept.get("bound_content_controls", 0) + 1)
                    continue
                self._note(t, text, s, e, inside)
                in_result = any(id(g.run) in field_result_runs for g in affected)
                _runmap.replace_range(p, segments, s, e, self.replacement)
                self.bump("field_results" if in_result else part_class)
                changed = True
        return changed


def _scrub_story_part(pkg: DocxPackage, part: str, sc: _Scrub,
                      bookmarks: set[str]) -> None:
    """Every scrub class held in one story part."""
    root = pkg.root(part)
    part_class = _story_class(part)
    field_result_runs, _fr_keepalive = _field_result_runs(root)
    bound, _bound_keepalive = _bound_ids(root)
    dirty = _drop_markup_matches(pkg, part, sc)

    def keep_refs(text: str, s: int, e: int) -> bool:
        return _runmap.touches(_protected_spans(text, bookmarks), s, e)

    for p in root.iter(qn("w:p")):
        if sc.paragraph(p, part_class, field_result_runs, bound):
            dirty = True

    for group in _instr_groups(root):
        if any(id(n) in bound for n in group):
            continue
        if sc.nodes(group, "field_instructions", keep=keep_refs):
            dirty = True
    for fs in root.iter(qn("w:fldSimple")):
        new = sc.string(fs.get(qn("w:instr")) or "", "field_instructions", keep=keep_refs)
        if new is not None:
            fs.set(qn("w:instr"), new)
            dirty = True

    for group in _deleted_groups(root):
        if any(id(n) in bound for n in group):
            continue
        if sc.nodes(group, "tracked_deletions"):
            dirty = True

    for om in root.iter(f"{{{_M_NS}}}oMath"):
        nodes = [t for t in om.iter(f"{{{_M_NS}}}t") if id(t) not in bound]
        if sc.nodes(nodes, "equations"):
            dirty = True

    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        name = _local(el)
        if name == "hyperlink" and el.tag == qn("w:hyperlink"):
            attrs = ((qn("w:tooltip"), "hyperlink_tooltips"),)
        elif name in ("docPr", "cNvPr"):
            attrs = (("descr", "image_alt_text"), ("title", "image_alt_text"))
        elif el.tag == qn("w:alias"):
            attrs = ((qn("w:val"), "content_control_aliases"),)
        elif el.tag == f"{{{_V_NS}}}textpath":
            attrs = (("string", "watermark_text"),)
        else:
            continue
        for attr, cls in attrs:
            new = sc.string(el.get(attr) or "", cls)
            if new is not None:
                el.set(attr, new)
                dirty = True

    if dirty:
        pkg.mark_dirty(part)


_DOCPROPS_PARTS = ("docProps/core.xml", "docProps/app.xml", "docProps/custom.xml")


def _scrub_doc_properties(pkg: DocxPackage, sc: _Scrub) -> None:
    """Scrub every text value in the docProps parts: title, subject,
    keywords, description (core.xml) plus the app.xml fields Word derives
    from content (TitlesOfParts caches heading text) and custom properties."""
    for part in _DOCPROPS_PARTS:
        if not pkg.has_part(part):
            continue
        dirty = _drop_markup_matches(pkg, part, sc)
        for el in pkg.root(part).iter():
            if isinstance(el.tag, str) and el.text:
                new = sc.string(el.text, "doc_properties")
                if new is not None:
                    el.text = new
                    dirty = True
        if dirty:
            pkg.mark_dirty(part)


def _scrub_hyperlink_rels(pkg: DocxPackage, sc: _Scrub) -> None:
    """Scrub hyperlink URL targets in every .rels part. A URL whose matched
    portion is removed stops resolving; in a redaction that is the point.
    A target left empty becomes about:blank so the XML stays valid."""
    for part in pkg.part_names():
        if not part.endswith(".rels"):
            continue
        dirty = _drop_markup_matches(pkg, part, sc)
        for rel in pkg.root(part).findall(f"{{{_REL_NS}}}Relationship"):
            if not (rel.get("Type") or "").endswith("/hyperlink"):
                continue
            raw = rel.get("Target") or ""
            new = sc.string(raw, "hyperlink_urls")
            value = raw if new is None else new
            decoded = sc.encoded_address(value, "hyperlink_urls")
            if decoded is not None:
                value, new = decoded, decoded
            if new is not None:
                rel.set("Target", value if value else "about:blank")
                dirty = True
        if dirty:
            pkg.mark_dirty(part)


#: Bibliography values that are keys or schema tokens, never prose.
_BIB_KEEP = frozenset({"Tag", "SourceType", "Guid", "LCID", "RefOrder"})


def _scrub_bibliography(pkg: DocxPackage, sc: _Scrub) -> None:
    """Scrub the values of Word's citation sources (customXml b:Sources)."""
    for part in pkg.part_names():
        if not _CUSTOM_ITEM_RE.fullmatch(part.lower()):
            continue
        try:
            root = pkg.root(part)
        except Exception:
            continue
        if _ns(root) != _B_NS or _local(root) != "Sources":
            continue
        dirty = _drop_markup_matches(pkg, part, sc)
        for el in root.iter():
            if (not isinstance(el.tag, str) or len(el) or not el.text
                    or _ns(el) != _B_NS or _local(el) in _BIB_KEEP):
                continue
            new = sc.string(el.text, "citation_sources")
            if new is not None:
                el.text = new
                dirty = True
        if dirty:
            pkg.mark_dirty(part)


def _in_number_cache(el) -> bool:
    for anc in el.iterancestors():
        if _ns(anc) == _C_NS and _local(anc) in ("numCache", "numLit", "numRef"):
            return True
    return False


def _scrub_chart(pkg: DocxPackage, part: str, sc: _Scrub) -> None:
    """Classic chart text: DrawingML runs (titles, labels) per paragraph and
    the string values of caches and literals. Number caches and c:f range
    formulas are never touched."""
    root = pkg.root(part)
    dirty = _drop_markup_matches(pkg, part, sc)
    for a_p in root.iter(f"{{{_A_NS}}}p"):
        if sc.nodes([t for t in a_p.iter(f"{{{_A_NS}}}t")], "charts"):
            dirty = True
    for v in root.iter(f"{{{_C_NS}}}v"):
        if not v.text or _in_number_cache(v):
            continue
        new = sc.string(v.text, "charts")
        if new is not None:
            v.text = new
            dirty = True
    if dirty:
        pkg.mark_dirty(part)


# ------------------------------------------------------------- verification

#: Residual classes of matches only a tracked change shows (_scan_paragraph).
_REJECT_CLASS = "tracked change (Reject All would restore it)"
_JOINED_CLASS = "tracked change (paragraphs joined by a deleted paragraph mark)"

#: Residual classes the scrub never changes on purpose, with the next step.
_CLASS_STEPS: dict[str, str] = {
    "bookmark names": (
        "Bookmark names: renaming one here would break the links and cross-references "
        "that use it. Delete it with word_edit delete_element type='bookmark' (its "
        "cross-references stop working) or rename it in Word."),
    "content control tags": (
        "Content control tags: programs find a control by its tag, so it is never "
        "rewritten. Change it in Word or delete the control with word_edit delete_element "
        "type='content_control'."),
    "bound content controls": (
        "Bound content controls: Word refills them from their stored data, so they are "
        "never edited as text. Set the control with word_media set_content_control, which "
        "writes the stored data too."),
    "chartEx charts": (
        "Newer (chartEx) charts are not edited here. Delete the chart with word_edit "
        "delete_element type='chart' and id set to the chart's list_elements index (an "
        "integer, such as 0, not a string), or change it in Word."),
    "embedded chart workbook": (
        "A chart's workbook still holds the text, or could not be read. Replace the chart's "
        "data with word_media set_chart_data, which rewrites the chart and its workbook "
        "together, or delete the chart with word_edit delete_element type='chart' and id set "
        "to the chart's list_elements index (an integer, such as 0, not a string)."),
    "unsupported": (
        "Some matches sit in places this tool does not change (details.residual names each "
        "part). Edit them in Word or remove the element that holds them."),
    "fragments": (
        "Some matches are split over pieces this tool cleans one by one, such as tracked "
        "changes. Resolve the tracked changes first (word_review resolve_revisions), then "
        "ask the user before running redact_text again."),
    "tracked changes": (
        "Tracked changes: Reject All (or the paragraphs a tracked paragraph mark joins) would "
        "show a match again, and it cannot be removed cleanly while the changes are pending. "
        "Resolve the tracked changes first (word_review resolve_revisions, accept or reject), "
        "then redact again."),
    "encoded link addresses": (
        "Link addresses: a match is written percent-encoded (such as %20 for a space) where "
        "it could not be rewritten safely. Remove the link with word_edit delete_element "
        "type='hyperlink' (its text stays), or edit the address in Word."),
    "part names": (
        "Part names: a file stored inside the document is named with the text, and parts are "
        "never renamed here. Remove the element that uses it (an image: word_edit "
        "delete_element type='image'), or open and save the document in Word, which renames "
        "the images and media it stores."),
}

#: residual class -> the step group above that explains it.
_CLASS_GROUP: dict[str, str] = {
    "bookmark names": "bookmark names",
    "bookmark references": "bookmark names",
    "content control tags": "content control tags",
    "bound content controls": "bound content controls",
    "bound content control data": "bound content controls",
    "chartEx charts": "chartEx charts",
    "embedded chart workbook": "embedded chart workbook",
    "chart data references": "embedded chart workbook",
    "chart numbers": "embedded chart workbook",
    "chart parts": "embedded chart workbook",
    "custom XML data": "unsupported",
    "relationship targets": "unsupported",
    "object names": "unsupported",
    "other XML attributes": "unsupported",
    "other XML text": "unsupported",
    "XML comments": "unsupported",
    "XML processing instructions": "unsupported",
    "XML text between elements": "unsupported",
    _REJECT_CLASS: "tracked changes",
    _JOINED_CLASS: "tracked changes",
    "encoded link addresses": "encoded link addresses",
    "part names": "part names",
}


def _attr_class(el, attr: str, kind: str) -> str:
    """The residual class of an attribute value."""
    name, local_attr = _local(el), etree.QName(attr).localname
    if kind == "rels":
        if _local(el) == "Relationship" and (el.get("Type") or "").endswith("/hyperlink"):
            return "hyperlink URLs"
        return "relationship targets"
    if kind in _KIND_CLASS:
        return _KIND_CLASS[kind]
    if kind == "chart":
        return "chart parts"
    if name in ("docPr", "cNvPr"):
        return "image alt text" if local_attr in ("descr", "title") else "object names"
    if el.tag == qn("w:alias"):
        return "content control aliases"
    if el.tag == qn("w:tag"):
        return "content control tags"
    if el.tag == qn("w:bookmarkStart") and local_attr == "name":
        return "bookmark names"
    if el.tag == qn("w:hyperlink"):
        return "bookmark references" if local_attr == "anchor" else "hyperlink tooltips"
    if el.tag == f"{{{_V_NS}}}textpath":
        return "watermark text"
    if el.tag == qn("w:fldSimple") and local_attr == "instr":
        return "field codes"
    return "other XML attributes"


#: Part kinds whose every finding has one class.
_KIND_CLASS = {
    "docprops": "document properties",
    "bib": "citation sources",
    "bound": "bound content control data",
    "customxml": "custom XML data",
    "chartex": "chartEx charts",
    "chartaux": "chart parts",
    "workbook": "embedded chart workbook",
}


class _Scan:
    """Every remaining occurrence of every target, counted by class, part,
    place, target, kind and the text found."""

    def __init__(self, targets: list[_Target]):
        self.targets = targets
        self.entries: dict[tuple, int] = {}
        self.parts_scanned = 0
        self.workbooks_scanned: list[str] = []
        self.nested_binary: list[str] = []

    def add(self, cls: str, part: str, where: str, t: _Target, kind: str, found: str,
            n: int = 1) -> None:
        key = (cls, part, where, t.find, kind, found[:FOUND_CHARS])
        self.entries[key] = self.entries.get(key, 0) + n

    def unscanned(self, cls: str, part: str, why: str) -> None:
        key = (cls, part, why, "*", "unscanned", "")
        self.entries[key] = self.entries.get(key, 0) + 1

    def text(self, text: str, cls: str, part: str, where: str) -> None:
        if not text:
            return
        for t in self.targets:
            for s, e, kind in t.hits(text):
                self.add(cls, part, where, t, kind, _found_text(text, s, e, kind))

    def encoded(self, raw: str, part: str, where: str) -> None:
        """Matches only the decoded form of a link address shows (percent
        escapes, '+' as a space): class encoded link addresses."""
        for t in self.targets:
            for _a, _b, kind, found in _encoded_hits(t, raw):
                self.add("encoded link addresses", part, where + " (decoded)", t, kind, found)

    def kinds(self, text: str) -> dict[tuple[int, str], int]:
        out: dict[tuple[int, str], int] = {}
        if text:
            for t in self.targets:
                for _s, _e, kind in t.hits(text):
                    out[(t.index, kind)] = out.get((t.index, kind), 0) + 1
        return out

    # -------------------------------------------------------- results

    def residual(self) -> list[dict]:
        rows = [
            {"class": c, "part": p, "where": w, "pattern": pat, "kind": k,
             **({"found": f} if f else {}), "count": n}
            for (c, p, w, pat, k, f), n in self.entries.items()
        ]
        rows.sort(key=lambda r: (r["class"], r["part"], -r["count"]))
        return rows

    def total(self) -> int:
        return sum(self.entries.values())

    def by_class(self) -> dict[str, int]:
        out: dict[str, int] = {}
        for (c, _p, _w, _pat, k, _f), n in self.entries.items():
            label = {"other_case": "other capitalizations",
                     "inside_word": "inside longer words"}.get(k, c)
            out[label] = out.get(label, 0) + n
        return out

    def by_kind(self) -> dict[str, int]:
        out: dict[str, int] = {}
        for (_c, _p, _w, _pat, k, _f), n in self.entries.items():
            out[k] = out.get(k, 0) + n
        return out

    def found_by_kind(self, kind: str) -> dict[str, int]:
        out: dict[str, int] = {}
        for (_c, _p, _w, _pat, k, f), n in self.entries.items():
            if k == kind:
                out[f] = out.get(f, 0) + n
        return out


def _part_kind(pkg: DocxPackage, name: str, root, bound_stores: set[str]) -> str:
    low = name.lower()
    if _is_story_part(name):
        return "story"
    if low.startswith("docprops/"):
        return "docprops"
    if low.endswith(".rels"):
        return "rels"
    if low.startswith("customxml/"):
        if _ns(root) == _B_NS:
            return "bib"
        if name in bound_stores:
            return "bound"
        return "customxml"
    if low.startswith("word/charts/"):
        return {_C_NS: "chart", _CX_NS: "chartex"}.get(_ns(root), "chartaux")
    return "other"


_RUN_CHARS = {"tab": "\t", "cr": "\n", "noBreakHyphen": "-"}


def _inserted(el, stop) -> bool:
    """Inside a tracked insertion (or a move's destination) below `stop`."""
    for anc in el.iterancestors():
        if anc is stop:
            return False
        if anc.tag in (qn("w:ins"), qn("w:moveTo")):
            return True
    return False


def _rejected_view(p) -> tuple[str, list[int]]:
    """One paragraph's text as Reject All leaves it: unchanged text plus
    deleted text, insertions left out, with the run map's characters (tab,
    break, no-break hyphen). Also a stretch number per character: it changes
    where unchanged text meets deleted text, and where an insertion is left
    out, so a match inside one stretch is one the current view or a deleted
    stretch already shows, and a match across stretches is one only Reject
    All shows."""
    from .read import _in_ignorable

    chars: list[str] = []
    stretch: list[int] = []
    current, last = 0, None
    for r in p.iter(qn("w:r")):
        if _runmap._in_textbox(r, p) or _in_ignorable(r, p):
            continue
        texts = []
        for child in r:
            if not isinstance(child.tag, str):
                continue
            name = etree.QName(child).localname
            if name in ("t", "delText"):
                texts.append((child.text or "").translate({10: " ", 13: " "}))
            elif name == "br":
                if child.get(qn("w:type")) not in ("page", "column"):
                    texts.append("\n")
            elif name in _RUN_CHARS:
                texts.append(_RUN_CHARS[name])
        text = "".join(texts)
        if not text:
            continue
        if _inserted(r, p):
            last = None  # left out: whatever follows is a new stretch
            continue
        status = "deleted" if _runmap._in_deleted(r) else "unchanged"
        if status != last:
            current += 1
            last = status
        chars.append(text)
        stretch.extend([current] * len(text))
    return "".join(chars), stretch


def _mark_change(p) -> str | None:
    """'ins' when the paragraph mark is a tracked insertion (Reject All
    joins the paragraph to the next), 'del' when it is a tracked deletion
    (the current view joins them), else None."""
    ppr = p.find(qn("w:pPr"))
    rpr = ppr.find(qn("w:rPr")) if ppr is not None else None
    if rpr is None:
        return None
    if rpr.find(qn("w:ins")) is not None or rpr.find(qn("w:moveTo")) is not None:
        return "ins"
    if rpr.find(qn("w:del")) is not None or rpr.find(qn("w:moveFrom")) is not None:
        return "del"
    return None


def _scan_paragraph(scan: _Scan, p, part: str, story_label: str, bound: set[int],
                    bookmarks: set[str]) -> None:
    """One w:p: visible text (runmap), deleted stretches, field codes and
    equations each as one string, then everything together, so a match
    spread over node kinds is still reported (a false alarm is preferred
    over a false all-clear)."""
    text, segments = _runmap.build_map(p)
    counted: dict[tuple[int, str], int] = {}

    def tally(t, kind):
        counted[(t.index, kind)] = counted.get((t.index, kind), 0) + 1

    for t in scan.targets:
        for s, e, kind in t.hits(text):
            runs = [g.run for g in segments if g.start < e and g.end > s]
            cls = ("bound content controls" if any(id(r) in bound for r in runs)
                   else story_label)
            scan.add(cls, part, "paragraph text", t, kind, _found_text(text, s, e, kind))
            tally(t, kind)
    nodes = _own_nodes(p)
    groups: dict[str, list[list]] = {"deleted": [], "field": [], "math": []}
    tags = {qn("w:delText"): "deleted", qn("w:instrText"): "field",
            qn("w:delInstrText"): "field", f"{{{_M_NS}}}t": "math"}
    last = None
    for el in nodes:
        g = tags.get(el.tag)
        if g is None:
            if el.tag == qn("w:t") and el.text:
                last = None
            continue
        if g != last or not groups[g]:
            groups[g].append([])
        groups[g][-1].append(el)
        last = g
    labels = {"deleted": "tracked deletions", "field": "field codes", "math": "equations"}
    for g, lists in groups.items():
        for group in lists:
            joined = "".join(n.text or "" for n in group)
            protected = _protected_spans(joined, bookmarks) if g == "field" else []
            if g == "field":
                scan.encoded(joined, part, "field codes")
            for t in scan.targets:
                for s, e, kind in t.hits(joined):
                    if any(id(n) in bound for n in group):
                        cls = "bound content controls"
                    elif protected and _runmap.touches(protected, s, e):
                        cls = "bookmark references"
                    else:
                        cls = labels[g]
                    scan.add(cls, part, labels[g], t, kind, _found_text(joined, s, e, kind))
                    tally(t, kind)
    # The text as Reject All leaves it: a match that spans what the current
    # view and the deleted stretches each see only in part.
    rejected, stretch = _rejected_view(p)
    for t in scan.targets:
        for s, e, kind in t.hits(rejected):
            if stretch[s] != stretch[e - 1]:
                scan.add(_REJECT_CLASS, part, "paragraph text after Reject All", t, kind,
                         _found_text(rejected, s, e, kind))
                tally(t, kind)
    # A tracked paragraph mark joins this paragraph to the next one: an
    # inserted mark after Reject All, a deleted mark in the current view.
    nxt = p.getnext()
    mark = _mark_change(p)
    if mark and nxt is not None and nxt.tag == qn("w:p"):
        if mark == "ins":
            a, b, cls = rejected, _rejected_view(nxt)[0], _REJECT_CLASS
        else:
            a, b, cls = text, _runmap.build_map(nxt)[0], _JOINED_CLASS
        joined = a + b
        for t in scan.targets:
            for s, e, kind in t.hits(joined):
                if s < len(a) < e:
                    scan.add(cls, part, "text across a tracked paragraph mark", t, kind,
                             _found_text(joined, s, e, kind))
    everything = "".join(el.text for el in nodes if el.text)
    for (index, kind), n in scan.kinds(everything).items():
        extra = n - counted.get((index, kind), 0)
        if extra > 0:
            scan.add("text across node kinds", part,
                     "paragraph text joined across node kinds", scan.targets[index], kind,
                     "", extra)


def _scan_root(scan: _Scan, root, part: str, kind: str, bound: set[int],
               bookmarks: set[str]) -> None:
    story_label = _STORY_LABEL[_story_class(part)] if kind == "story" else None
    stack = [(root, False)]
    while stack:
        el, inside = stack.pop()
        if el.tail:
            # text after an element (mixed content): never scrubbed
            scan.text(el.tail, "XML text between elements", part,
                      f"text after <{_local(el) or 'a comment'}>")
        if not isinstance(el.tag, str):
            if el.tag in (etree.Comment, etree.ProcessingInstruction):
                scan.text(_markup_text(el), _markup_class(el), part, "XML markup")
            continue
        for attr, value in el.attrib.items():
            if value:
                cls = _attr_class(el, attr, kind)
                where = f"attribute {etree.QName(attr).localname} on <{_local(el)}>"
                scan.text(value, cls, part, where)
                if ((kind == "rels" and attr == "Target")
                        or (el.tag == qn("w:fldSimple") and attr == qn("w:instr"))):
                    scan.encoded(value, part, where)
        container = _is_container(el)
        if container:
            if el.tag == qn("w:p"):
                _scan_paragraph(scan, el, part, story_label or "other XML text", bound,
                                bookmarks)
            else:
                joined = "".join(n.text for n in _own_nodes(el) if n.text)
                scan.text(joined, _text_class(el, kind), part, f"text of <{_local(el)}>")
        elif not inside and el.text:
            scan.text(el.text, _text_class(el, kind), part, f"text of <{_local(el)}>")
        child_inside = inside or container
        stack.extend((c, child_inside) for c in reversed(el))


def _text_class(el, kind: str) -> str:
    if kind in _KIND_CLASS:
        return _KIND_CLASS[kind]
    if kind == "chart":
        if _local(el) == "f":
            return "chart data references"
        if _local(el) == "v" and _in_number_cache(el):
            return "chart numbers"
        return "chart text"
    return "other XML text"


#: Bounds on a nested workbook: past any of them it is reported unscanned.
_WB_MAX_ENTRIES = 5000
_WB_MAX_ENTRY_BYTES = 64 * 1024 * 1024
_WB_MAX_TOTAL_BYTES = 256 * 1024 * 1024


def _scan_workbook(scan: _Scan, pkg: DocxPackage, chart: str, part: str, rel_kind: str) -> None:
    """Every XML and .rels entry of a chart's embedded workbook: text,
    attributes, shared and inline strings joined per item. An entry or a
    workbook that cannot be read is reported, never trusted."""
    cls = "embedded chart workbook"
    shown = pkg.own_name(part)
    data = pkg.raw_part(part)
    if rel_kind != "package":
        scan.unscanned(cls, shown, "an older binary (OLE) chart workbook, which cannot be "
                       "read")
        return
    if data[:4] == b"\xd0\xcf\x11\xe0":
        scan.unscanned(cls, shown, "an encrypted workbook, which cannot be read")
        return
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
        infos = zf.infolist()
    except (zipfile.BadZipFile, OSError, ValueError, RuntimeError):
        scan.unscanned(cls, shown, "a damaged workbook that could not be opened")
        return
    if (len(infos) > _WB_MAX_ENTRIES
            or sum(i.file_size for i in infos) > _WB_MAX_TOTAL_BYTES):
        scan.unscanned(cls, shown, "a workbook too large to scan")
        return
    scan.workbooks_scanned.append(shown)
    for info in infos:
        if info.is_dir():
            continue
        entry = f"{shown}!{info.filename}"
        _scan_name(scan, entry)
        if not info.filename.lower().endswith((".xml", ".rels", ".vml")):
            scan.nested_binary.append(entry)
            continue
        if info.flag_bits & 0x1 or info.file_size > _WB_MAX_ENTRY_BYTES:
            scan.unscanned(cls, entry, "an entry that cannot be read (encrypted or too large)")
            continue
        try:
            root = xmlsafe.fromstring(zf.read(info), doc=pkg.path.name, part=entry,
                                      remove_comments=False, remove_pis=False)
        except Exception:
            scan.unscanned(cls, entry, "an entry that is not well-formed XML")
            continue
        _scan_root(scan, root, entry, "workbook", set(), set())
        for node in (*root.itersiblings(preceding=True), *root.itersiblings()):
            scan.text(_markup_text(node), _markup_class(node), entry, "XML markup")


def _scan_name(scan: _Scan, name: str) -> None:
    """A part's name (anyone who unzips the file reads it), as stored and
    with its percent escapes decoded. Never renamed: class part names."""
    scan.text(name, "part names", name, "part name")
    for t in scan.targets:
        for _a, _b, kind, found in _encoded_hits(t, name):
            scan.add("part names", name, "part name (decoded)", t, kind, found)


def _scan_package(pkg: DocxPackage, targets: list[_Target]) -> _Scan:
    """Re-scan every XML part and every chart's embedded workbook for the
    targets in every capitalization."""
    scan = _Scan(targets)
    bookmarks = _bookmark_names(pkg)
    bound_stores = _bound_store_parts(pkg)
    dirty = getattr(pkg, "_dirty", set())
    for name in pkg.part_names():
        shown = pkg.own_name(name)
        _scan_name(scan, shown)
        if not name.lower().endswith((".xml", ".rels")):
            continue
        try:
            root = pkg.root(name)
        except Exception:
            scan.unscanned("other XML text", shown, "part could not be parsed for scanning")
            continue
        scan.parts_scanned += 1
        kind = _part_kind(pkg, name, root, bound_stores)
        bound, _keep = _bound_ids(root) if kind == "story" else (set(), None)
        _scan_root(scan, root, shown, kind, bound, bookmarks)
        if name.lower().startswith("customxml/"):
            # kept in the parsed tree; only the top-level ones are outside root
            markup = [*root.itersiblings(preceding=True), *root.itersiblings()]
        elif name in dirty:
            markup = []  # rewritten from a tree without any
        else:
            try:
                markup = _markup_nodes(pkg, name)
            except Exception:
                markup = []
                scan.unscanned("XML comments", shown, "comments could not be read")
        for node in markup:
            scan.text(_markup_text(node), _markup_class(node), shown, "XML markup")
    done: set[str] = set()
    for chart, part, rel_kind in _chart_workbooks(pkg):
        if part in done:
            continue  # two charts sharing one workbook: scanned once
        done.add(part)
        _scan_workbook(scan, pkg, chart, part, rel_kind)
    return scan


# ------------------------------------------------------- honesty accounting

_BINARY_REASON = ("binary content; pixels/objects are never examined or OCRed; text "
                  "rendered inside is NOT redacted")
_BINARY_CLASSES = (
    ("word/media/", "embedded images/media", _BINARY_REASON),
    ("word/embeddings/", "OLE/embedded objects",
     "files of other programs embedded in the document (a workbook that is not a chart's "
     "data, an OLE object) are not opened or examined; text inside them is NOT redacted"),
    ("word/vbaProject", "VBA macro project", _BINARY_REASON),
    ("docProps/thumbnail", "document thumbnail", _BINARY_REASON),
    ("word/fonts/", "embedded fonts", _BINARY_REASON),
)


def _not_examined(pkg: DocxPackage, excluded_parts: list[str],
                  scan: _Scan | None = None) -> list[dict]:
    """Location classes this run did NOT examine, listed so the caller
    cannot mistake text redaction for full-content redaction. A chart
    workbook that was scanned is not listed; binary entries inside it are."""
    out: list[dict] = []
    covered: set[str] = set()
    workbooks = {part for _c, part, _k in _chart_workbooks(pkg)}
    covered.update(workbooks)
    # Content Word imports when it opens the file (altChunk) is text the user
    # sees, not "binary": its own class, never folded into "other binary".
    from .altchunks import find_alt_chunks

    chunk_parts = list(dict.fromkeys(
        c["chunk_part"] for c in find_alt_chunks(pkg) if c["chunk_part"]))
    if chunk_parts:
        covered.update(chunk_parts)
        out.append(
            {
                "class": "imported content (altChunk)",
                "parts": len(chunk_parts),
                "names": chunk_parts[:20],
                "reason": (
                    "text Word imports and shows when it opens the file; "
                    "not examined, so the document cannot be confirmed clean"
                ),
            }
        )
    for prefix, label, reason in _BINARY_CLASSES:
        parts = [n for n in pkg.part_names() if n.startswith(prefix) and n not in covered]
        if parts:
            covered.update(parts)
            out.append({"class": label, "parts": len(parts), "reason": reason})
    other_binary = [
        n
        for n in pkg.part_names()
        if not n.endswith((".xml", ".rels")) and n not in covered
    ]
    if other_binary:
        out.append(
            {
                "class": "other binary parts",
                "parts": len(other_binary),
                "names": other_binary[:20],
                "reason": "binary content, not examined",
            }
        )
    if scan is not None and scan.nested_binary:
        out.append(
            {
                "class": "binary entries inside chart workbooks",
                "parts": len(scan.nested_binary),
                "names": scan.nested_binary[:20],
                "reason": "binary content inside a scanned workbook, not examined",
            }
        )
    if excluded_parts:
        out.append(
            {
                "class": "story parts excluded by scope",
                "names": excluded_parts,
                "reason": (
                    "outside the requested scope; verification still scans "
                    "them, so a match there makes the result incomplete"
                ),
            }
        )
    return out


_SCRUBBED_CLASSES = (
    "document properties (docProps core/app/custom)",
    "hyperlink display text, tooltips and URL targets",
    "field instruction text and cached field results (bookmark names and citation "
    "tags inside them are kept)",
    "tracked-change deleted text",
    "image alt text and title",
    "content control titles (alias)",
    "watermark and WordArt text (VML textpath)",
    "equation text",
    "classic chart text and string caches",
    "citation sources (customXml bibliography)",
)


# ------------------------------------------------------------------- public


def redact_text(
    pkg: DocxPackage,
    targets: list[dict],
    *,
    replacement: str = "[REDACTED]",
    scope: str = "all",
    ignore_case: bool | None = None,
    whole_word: bool | None = None,
    verify: bool = True,
) -> dict:
    """Permanently remove every match of every target from the document.

    Each target: {find, regex?, ignore_case?, whole_word?}. Literal matching
    by default, exact case; regex targets run through the guarded engine
    (timeout, zero-width refusal). scope limits the STORY parts (body |
    headers | footnotes | all); comments, document properties, hyperlink URL
    targets, citation sources and the charts of the parts in scope are
    scrubbed with them, because leaving a secret in metadata while
    'redacting' the body would be a false promise.

    The replacement inherits the formatting of the first character it
    replaces. Matches cannot span paragraphs (same contract as
    search_and_replace).

    verify=True scans the package in memory afterwards and reports
    verified_clean. server.redact_text passes verify=False and verifies the
    SAVED file instead (verify_saved, finish), which is what the promise
    rests on.
    """
    parsed = _validate_targets(targets, ignore_case=ignore_case, whole_word=whole_word)
    if not isinstance(replacement, str):
        raise WordMcpError("replacement must be a string (may be empty)")
    _check_replacement(parsed, replacement)
    # Imported content (altChunk) it cannot see: refuse before any change
    # rather than report the document clean while that text remains.
    from .altchunks import refuse_if_present

    refuse_if_present(pkg, "redact_text")
    story_parts, excluded = _scoped_parts(pkg, scope)

    sc = _Scrub(parsed, replacement)
    bookmarks = _bookmark_names(pkg)
    scrub_parts = list(story_parts)
    if pkg.has_part("word/comments.xml"):
        scrub_parts.append("word/comments.xml")
    for part in scrub_parts:
        _scrub_story_part(pkg, part, sc, bookmarks)
    _scrub_doc_properties(pkg, sc)
    _scrub_hyperlink_rels(pkg, sc)
    _scrub_bibliography(pkg, sc)
    for chart in _related_charts(pkg, scrub_parts):
        _scrub_chart(pkg, chart, sc)

    if sc.inside_words:
        # whole_word unset and a would-be match sits inside a longer word:
        # the caller has to say which is meant. Raised before the save, so
        # the file is unchanged.
        parts = []
        for t in parsed:
            words = sc.inside_words.get(t.index)
            if not words:
                continue
            top = sorted(words.items(), key=lambda kv: -kv[1])[:EXAMPLE_CAP]
            listed = ", ".join(f"{w} ({n})" for w, n in top)
            more = len(words) - len(top)
            parts.append(f"{t.find!r} inside {listed}" + (f" and {more} more" if more else ""))
        raise SurfaceRefusal(
            "BAD_PARAMS",
            "Nothing was changed. A target also appears inside longer words: "
            + "; ".join(parts) + ". Say which is meant: whole_word:true removes it only "
            "as a whole word, whole_word:false removes it inside other words too.",
            hint=("Ask the user which they mean, naming the longer words; do not choose "
                  "whole_word yourself. Then send the same call with whole_word:true or "
                  "whole_word:false."),
            details={"inside_words": {t.find: dict(sorted(
                sc.inside_words[t.index].items(), key=lambda kv: -kv[1])[:EXAMPLE_CAP])
                for t in parsed if t.index in sc.inside_words}})

    scrubbed_classes = [
        "body text incl. tables" if "word/document.xml" in story_parts else None,
        "headers/footers" if any(_HEADER_FOOTER_RE.fullmatch(p) for p in story_parts) else None,
        "footnotes/endnotes" if any(p.startswith("word/footnotes") or p.startswith("word/endnotes") for p in story_parts) else None,
        "comments" if "word/comments.xml" in scrub_parts else None,
        *_SCRUBBED_CLASSES,
    ]
    result = {
        "redacted": sc.counts,
        "total": sum(sc.counts.values()),
        "replacement": replacement,
        "scope": scope,
        "scrubbed_location_classes": [c for c in scrubbed_classes if c],
        "case_rule": CASE_RULE,
        "note": (
            "text redaction only; content stored as pixels (scanned pages, "
            "screenshots, charts rendered as images) is never examined, and only "
            "the targets given were searched (not initials or other forms of a "
            "name). Tell the user to check anything sensitive before sharing it."
        ),
        "_targets": parsed,
        "_excluded": excluded,
    }
    if sc.kept:
        result["kept"] = sc.kept
    if verify:
        scan = _scan_package(pkg, parsed)
        result["not_examined"] = _not_examined(pkg, excluded, scan)
        result["verified_clean"] = not scan.entries
        result["parts_scanned"] = scan.parts_scanned
        if scan.entries:
            result["residual"] = scan.residual()
        result.pop("_targets")
        result.pop("_excluded")
    return result


def verify_saved(file_path: str, result: dict) -> dict:
    """The re-scan of the PERSISTED file (server.redact_text runs it under
    the same write lock, right after the save). Never raises: a file that
    cannot be re-read is reported unverified, which fails closed."""
    targets = result.get("_targets") or []
    try:
        disk = DocxPackage(file_path)
        scan = _scan_package(disk, targets)
        return {"scan": scan,
                "not_examined": _not_examined(disk, result.get("_excluded") or [], scan)}
    except Exception as exc:  # noqa: BLE001 (fail closed, never lose the commit)
        scan = _Scan(targets)
        scan.unscanned("other XML text", "the saved file",
                       f"the saved file could not be re-read to verify it ({type(exc).__name__})")
        return {"scan": scan, "not_examined": []}


def _plural(n: int, word: str) -> str:
    many = word + ("es" if word.endswith(("ch", "sh", "s", "x")) else "s")
    return f"{n} {word if n == 1 else many}"


def _found_list(found: dict[str, int], cap: int = 4) -> str:
    top = sorted(found.items(), key=lambda kv: -kv[1])[:cap]
    text = ", ".join(f"{f!r} {n}" for f, n in top if f)
    more = len(found) - len(top)
    return text + (f" and {more} more" if more else "")


def finish(result: dict, verified: dict | None, file_path: str | None = None) -> dict:
    """The answer, from the save outcome (_edit's saved / unchanged /
    snapshot) and the re-scan of the saved file. Clean: the success dict.
    Anything left: an ok:false REDACTION_INCOMPLETE dict whose bounded
    error fields (file_state, saved, snapshot, removed_total, remaining)
    survive the output cap; the residual detail rides in error.details,
    capped with an omitted count."""
    targets: list[_Target] = result.pop("_targets", []) or []
    result.pop("_excluded", None)
    if verified is None:
        scan = _Scan(targets)
        scan.unscanned("other XML text", "the saved file", "the saved file was not re-checked")
        verified = {"scan": scan, "not_examined": []}
    scan: _Scan = verified["scan"]
    result["not_examined"] = verified["not_examined"]
    result["parts_scanned"] = scan.parts_scanned
    if scan.workbooks_scanned:
        result["workbooks_scanned"] = len(scan.workbooks_scanned)
    verified_from = ("the file on disk, re-read (nothing was saved)" if result.get("unchanged")
                     else "the saved file, re-read after the save")
    if not scan.entries:
        result["verified_clean"] = True
        result["verified_from"] = verified_from
        return result

    changed = "saved" in result and not result.get("unchanged")
    removed = int(result.get("total") or 0)
    snapshot = result.get("snapshot") if changed else None
    snapshot_path = None
    if snapshot and file_path:
        from pathlib import Path

        from . import backups as _backups

        found = _backups._auto_snapshot_path(Path(file_path).resolve(), snapshot)
        snapshot_path = str(found) if found else None
    kinds = scan.by_kind()
    classes = scan.by_class()
    remaining_total = scan.total()
    top = sorted(classes.items(), key=lambda kv: -kv[1])
    remaining = dict(top[:CLASS_CAP])
    if len(top) > CLASS_CAP:
        remaining["other classes"] = sum(n for _c, n in top[CLASS_CAP:])

    file_state = ("FILE CHANGED; DO NOT AUTOMATICALLY RETRY OR RESTORE" if changed
                  else "FILE UNCHANGED")
    explicit_case = any(t.ignore_case is False for t in targets)
    explicit_word = any(t.whole_word is True for t in targets)
    only_expected = set(kinds) <= {"other_case", "inside_word"} and (
        ("other_case" not in kinds or explicit_case)
        and ("inside_word" not in kinds or explicit_word))

    lines = [f"NOT CLEAN: this document still contains {_plural(remaining_total, 'match')} of "
             "the text being redacted. Tell the user it is not safe to share yet.",
             file_state + "."]
    if changed:
        undo = (f" The version from before is snapshot {snapshot!r}." if snapshot else "")
        if only_expected:
            lines.append(f"Removed {_plural(removed, 'match')} as requested and saved the "
                         f"file; that removal is complete.{undo}")
        else:
            lines.append(f"The redaction is not complete. Removed {_plural(removed, 'match')} "
                         f"and saved the file.{undo}")
    else:
        lines.append("Nothing was removed and nothing was saved." if not removed else
                     "Nothing was saved.")
    summary = ", ".join(f"{c} {n}" for c, n in remaining.items())
    lines.append(f"Re-checked in the saved file, {_plural(remaining_total, 'match')} "
                 f"{'remains' if remaining_total == 1 else 'remain'}: "
                 f"{summary}.")
    other = scan.found_by_kind("other_case")
    if other:
        if explicit_case:
            lines.append(f"Other capitalizations ({_found_list(other)}) were kept because "
                         "ignore_case is false; that is expected if they are not the target.")
        else:
            lines.append(f"Other capitalizations ({_found_list(other)}) were not removed, "
                         "because the default removes exact case only.")
    inside = scan.found_by_kind("inside_word")
    if inside:
        lines.append(f"Matches inside longer words ({_found_list(inside)}) were kept because "
                     "whole_word is true; that is expected if they are not the target.")
    if kinds.get("unscanned"):
        lines.append(f"{_plural(kinds['unscanned'], 'place')} could not be read, so the file "
                     "cannot be confirmed clean.")
    message = " ".join(lines)

    steps = ["Stop and tell the user exactly what remains and where, then ask what to do. "
             "Change nothing more in this document until the user answers: no redact_text, "
             "no other editing tool, no restore. A later success from another tool does not "
             "make the document clean; only ok:true from redact_text, or a clean validate "
             "checks=['redaction'] result, means clean."]
    if other and not explicit_case:
        steps.append("Other capitalizations: ask whether they are the same text. "
                     "ignore_case:true removes every capitalization; ignore_case:false keeps "
                     "them, and the answer still lists them.")
    elif other:
        steps.append("ignore_case:true would remove the other capitalizations too.")
    if inside:
        steps.append("Name the longer words when you tell the user; whole_word:false would "
                     "remove the matches inside them too.")
    groups: list[str] = []
    for (c, _p, _w, _pat, k, _f) in scan.entries:
        if k in ("other_case", "inside_word"):
            continue
        g = _CLASS_GROUP.get(c, "fragments")
        if g not in groups:
            groups.append(g)
    steps.extend(_CLASS_STEPS[g] for g in groups)
    hint = " ".join(steps)

    residual = scan.residual()
    details: dict = {
        "residual": residual[:RESIDUAL_CAP],
        "redacted": result.get("redacted", {}),
        "verified_clean": False,
        "verified_from": verified_from,
        "case_rule": CASE_RULE,
        "scrubbed_location_classes": result.get("scrubbed_location_classes", []),
        "not_examined": result.get("not_examined", []),
    }
    if len(residual) > RESIDUAL_CAP:
        details["residual_omitted"] = len(residual) - RESIDUAL_CAP
    if result.get("kept"):
        details["kept"] = result["kept"]
    error: dict = {
        "code": "REDACTION_INCOMPLETE",
        "message": message,
        "hint": hint,
        "file_state": file_state,
        "saved": result.get("saved") if changed else None,
        "snapshot": snapshot,
        "removed_total": removed if changed else 0,
        "remaining_total": remaining_total,
        "remaining": remaining,
        "remaining_by_kind": kinds,
        "details": details,
    }
    if snapshot_path:
        error["snapshot_path"] = snapshot_path
    for key in ("backup_warning", "save_warning"):
        if result.get(key):
            error[key] = result[key]
    out: dict = {"ok": False, "error": error}
    if file_path:
        out["file"] = file_path
    return out


def verify_redaction(pkg: DocxPackage, targets: list[dict], *,
                     ignore_case: bool | None = None,
                     whole_word: bool | None = None) -> dict:
    """Standalone re-scan: do any of the target patterns still appear
    anywhere in the package's XML, or in a chart's embedded workbook, in any
    capitalization? The same matcher and scan redact_text's own check uses.
    Read-only.

    clean=True means no XML text or attribute matched in any capitalization
    or inside any word, every chart workbook was read, and no imported
    content is unexamined; binary parts (images, OLE objects) are listed
    under not_examined, never silently trusted. by_kind separates matches
    the requested mode would remove (requested) from other capitalizations
    (other_case) and matches inside longer words when whole_word is true
    (inside_word)."""
    parsed = _validate_targets(targets, ignore_case=ignore_case, whole_word=whole_word)
    scan = _scan_package(pkg, parsed)
    not_examined = _not_examined(pkg, [], scan)
    # Imported content (altChunk) was not examined: never "clean" while it is
    # there.
    unread = any(e["class"] == "imported content (altChunk)" for e in not_examined)
    residual = scan.residual()
    out = {
        "clean": not scan.entries and not unread,
        "residual": residual[:RESIDUAL_CAP * 2],
        "remaining_total": scan.total(),
        "remaining": scan.by_class(),
        "by_kind": scan.by_kind(),
        "patterns_checked": len(parsed),
        "parts_scanned": scan.parts_scanned,
        "workbooks_scanned": len(scan.workbooks_scanned),
        "case_rule": CASE_RULE,
        "clean_means": CLEAN_MEANS,
        "not_examined": not_examined,
    }
    if len(residual) > RESIDUAL_CAP * 2:
        out["residual_omitted"] = len(residual) - RESIDUAL_CAP * 2
    return out
