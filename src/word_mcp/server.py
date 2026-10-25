"""kitchensink4word v2: the consolidated FastMCP surface.

The Great Consolidation: the 189-tool v1.6 surface rebuilt
as the consolidated v2 set. The ops/, com/, and core/ engine is unchanged;
this module is thin dispatch plus the v2 grammar:

- Positional tools take the location object, resolved through
  core.locate (ambiguity is a loud refusal carrying every match).
- The response envelope applies AT THE MCP BOUNDARY: the registered tool
  dispatcher (surface/dispatch.py) runs the module-level function,
  converting typed exceptions into structured {ok: false, error: {...}}
  refusals with isError=true, and adds the success fields (ok, file).
  In-process callers (the test suite convention: srv.tool(...)) get the
  raw function: v1-shaped returns, typed exceptions raise through.
- FAMILY SURFACE: the module-level functions are
  OPS, not MCP tools. `_op` records each in word_mcp.registry and leaves the
  function untouched; create_server() builds the fixed ten-tool list from
  the registry (word_mcp.surface) and every call goes through the one
  dispatcher. There are no packs and no runtime tool-list changes.

Contract for every mutating tool (v1.6 rule carried forward):
- Before each mutation the current content rotates into stable backup
  slots (prev/anchor) inside .ks4w-backups/ next to the file, unless
  backup=False (manage_backups lists/restores/purges them).
- Mutations of one file are serialized; saves are atomic and validated.
- A file open in Word is edited live by dual-mode tools (live='auto');
  tools with no live route refuse until it is closed.
- Word COM calls within one server process are serialized. Live calls
  and passwordless save or close also use a machine-local cross-process
  lock; a concurrent caller receives APP_BUSY before touching Word and
  nothing is queued.
"""

from __future__ import annotations

import platform as _platform
import sys as _sys
from typing import Any, Literal, NoReturn

from . import __version__
from . import license_policy as _license_policy
from . import registry as _registry
from . import runtime as _runtime
from .core import authorship as _authorship
from .core import deadline as _deadline
from .core.errors import (
    TargetNotFound,
    UnsupportedStructure,
    WordMcpError,
)
from .core import sandbox as _sandbox
from .core import update_check as _upd
from .core import star_nudge as _star_nudge
from .core.locate import is_range_spec, resolve_location, resolve_range
from .core.package import DocxPackage, qn
from .core.schemas import (Author, AuthorFilter, CompareAuthor, ControlValue, FormValues, Live, Points,
                           PropertyAuthor)
from .ops import (
    batch as _batch,
    bibliography as _bib,
    citecheck as _cc,
    comments as _cm,
    fields as _fl,
    furniture as _fu,
    lists as _ls,
    media as _md,
    notes as _nt,
    protection as _pr,
    read as _rd,
    structure as _sx,
    template as _tp,
    revisions as _rv,
    stats as _st,
    tables as _tb,
    text as _tx,
    toc as _tc,
    accessibility as _ac,
    chapterheaders as _ch,
    cleanup as _cu,
    compliance as _cp,
    definedterms as _dt,
    diagnostics as _dg,
    forms as _fm,
    frontmatter as _fma,
    integrity as _ig,
    mailmerge as _mm,
    redaction as _rx,
    reffields as _rf,
    anonymize as _an,
    assembly as _asm,
    backups as _bk,
    charts as _charts,
    citesystem as _cs,
    dataio as _dio,
    workflows as _wf,
    equations as _eq,
    journalcount as _jc,
    preview as _pv,
    reviewcycle as _rc,
    styleconvert as _sc2,
    stories as _stories,
    stylefind as _sf,
    textboxes as _tbx,
    view as _view,
    zoterolib as _zl,
)

# The injected policy, checked at import (edition split): a core imported
# without one raises PolicySetupError HERE, before a single op registers.
_license_policy.active()


# ------------------------------------------------------- op registration


def _op(fn):
    """Register a module-level function as an op of the family surface.

    The function itself is returned untouched, so in-process callers (the
    test suite's srv.<name>(...) convention) keep v1-shaped returns and
    typed exceptions. The registry records the op's tool (surface/groups.py),
    its generated strict args model, and its read-only and destructive
    classification (core/readonly.py, core/tool_annotations.py); an
    unclassified op raises HERE, at import, before any list is built."""
    from .surface.groups import group_of

    _registry.register(fn, group_of=group_of)
    return fn


# ------------------------------------------------------------ edit plumbing


def _edit(file_path: str, fn, *, backup: bool = True, snapshot_op: str | None = None,
          after_save=None) -> dict:
    from .core.safesave import write_lock

    # Serialize the full read-modify-validate-save cycle per file: concurrent
    # mutations of one document otherwise race (stale response metadata, lost
    # updates). Covers threads in this process AND other server processes.
    with write_lock(file_path):
        pkg = DocxPackage(file_path)
        result = fn(pkg)
        saved = pkg.save(do_backup=backup, snapshot=snapshot_op)
        if after_save is not None:
            # still under the lock: a check of the file as saved (redact_text)
            after_save(pkg, result)
    if pkg.last_save_skipped:
        # nothing changed, so nothing was written or rotated.
        result["unchanged"] = True
        return result
    result["saved"] = str(saved)
    if pkg.last_backup_warning:
        result["backup_warning"] = pkg.last_backup_warning
    if getattr(pkg, "last_identity_warnings", None):
        # A drive without Windows' replace kept less than the file had.
        result["save_warning"] = " ".join(pkg.last_identity_warnings)
    if pkg.last_snapshot:
        result["snapshot"] = pkg.last_snapshot
    if pkg.last_conform:
        # the file now opens as the kind its name says.
        result.update(pkg.last_conform)
    return result


def _with_author_source(result: dict, source: str) -> dict:
    """A comment's result names where its signing name came from, beside the
    author (see core/authorship.py)."""
    if isinstance(result, dict) and "author" in result:
        result["author_source"] = source
    return result


def _route_live(live: str, file_call, live_call, *, backup: bool | None = None) -> dict:
    """live='auto': file-based first, live layer when the doc is open in Word.
    'force': straight to the live layer. 'off': locked = refuse.

    backup: pass the tool's own backup argument when it has one. The live
    route never writes the file, so it never takes a backup; the tools
    nevertheless accepted backup=True and said nothing, and a caller who
    passed it and got live: true had no way to learn no restore point
    existed (concurrency matrix L1). A silent no-op is not something this
    family ships, so a live result now reports backup: false and, when one
    was asked for, why."""
    from .core.errors import DocumentLocked

    if live not in ("auto", "force", "off"):
        raise ValueError(f"live must be auto|force|off, got {live!r}")
    if _live_closed():
        # Launch-setting rule: forbidding word_app at
        # launch closes EVERY route to the user's running Word, not only the
        # word_app ops. The op works on the closed file, or refuses.
        if live == "force":
            raise _live_closed_refusal()
        try:
            return file_call()
        except DocumentLocked:
            raise _live_closed_refusal() from None
    if live == "force":
        return _note_no_backup(live_call(), backup)
    try:
        return file_call()
    except DocumentLocked as locked:
        if live == "off":
            raise
        from .core.errors import DocumentNotOpenInWord, WordNotRunning

        try:
            return _note_no_backup(live_call(), backup)
        except (WordNotRunning, DocumentNotOpenInWord, PermissionError) as why:
            # Word refused the attach because it is
            # showing a dialog. That is Word being busy, not another program
            # holding the file.
            busy = _word_busy_instead(why)
            if busy is not None:
                raise busy from None
            # the lock is not Word's. A sync, backup
            # or antivirus tool holding the file used to get "Word is not
            # running" (reads) and an internal error (writes: the live route
            # could not even read the file, which Word always lets others do).
            raise _locked_by_another_program(locked, why) from None


def _word_busy_instead(why):
    """WordBusy (APP_BUSY) when the live route failed because the running
    Word would not answer (a modal dialog, Backstage or a running command),
    else None. The evidence: the failure's cause is Word refusing a call
    (a busy HRESULT, or the late-bound AttributeError pywin32 raises for a
    refused call, matrix H3), or Word is running with a dialog open."""
    from .com import live as _live
    from .core.errors import WordNotRunning

    cause = why.__cause__ or why.__context__
    refused = cause is not None and (
        isinstance(cause, AttributeError) or bool(_live._hresults(cause) & _live.BUSY_HRESULTS))
    if not refused and isinstance(why, WordNotRunning) and getattr(why, "running", False):
        refused = bool(_live.pending_dialog_titles())
    if not refused:
        return None
    return _live._busy_error(
        "Word is running but did not answer: it is showing a dialog, the File menu, or "
        "running a command. Close it in Word, then retry. Nothing was changed.")


def _locked_by_another_program(locked, why) -> Exception:
    from pathlib import Path as _P

    from .core.errors import DocumentLocked, WordNotRunning

    name = _P(locked.path).name if getattr(locked, "path", None) else "the file"
    if isinstance(why, WordNotRunning):
        word = ("Word is running but could not be reached" if getattr(why, "running", False)
                else "Word is not running")
    elif isinstance(why, PermissionError):
        word = "it cannot even be read, which Word always allows"
    else:
        word = "Word does not have it open"
    return DocumentLocked(
        f"{name} is locked by another program ({word}); a sync, backup or "
        "antivirus tool may be holding it. Nothing was changed. Retry once that "
        "program has let go of the file.", path=getattr(locked, "path", None))


def _live_closed() -> bool:
    """True when this server's launch settings forbid word_app: then no op
    may reach the user's running Word through a live route."""
    p = _runtime.plan()
    return "word_app" in p.forbidden_tools


def _live_closed_refusal():
    from .core.errors import SurfaceRefusal
    from .surface import copy as _copy

    return SurfaceRefusal(
        "NOT_AVAILABLE",
        "this document is open in Word, and this server's launch settings "
        "(KS4W_FORBID=word_app) turn off every route to the running Word; "
        "close the document in Word and retry, so the op works on the file",
        details={"decided_by": _copy.SETTINGS_OWNER, "setting": "KS4W_FORBID"},
    )


_LIVE_BACKUP_NOTE = (
    "live route: the document is open in Word and was edited in place, so "
    "no file backup was taken (backups belong to the file route, which "
    "needs the document closed). For a restore point, save and close the "
    "document, then use manage_backups action='snapshot'."
)


def _note_no_backup(result: dict, backup: bool | None) -> dict:
    if backup is None or not isinstance(result, dict):
        return result
    result["backup"] = False
    if backup:
        result["backup_skipped"] = _LIVE_BACKUP_NOTE
    return result


# ------------------------------------------------------- location adapters


def _last_paragraph_index(pkg: DocxPackage) -> int:
    n = len(pkg.body().findall(qn("w:p")))
    if n == 0:
        raise TargetNotFound("document has no paragraphs")
    return n - 1


def _loc_insert_args(pkg: DocxPackage, location) -> tuple[int | None, bool]:
    """location object -> (after_index, at_end) for v1-shaped inserter ops
    (the document-end convention: location omitted = document
    end; a resolved position 'end' also lands at the end)."""
    if location is None:
        return None, True
    r = resolve_location(pkg, location)
    if r.position == "end":
        return None, True
    if r.position == "after":
        return r.paragraph_index, False
    if r.position == "before":
        if r.paragraph_index == 0:
            raise WordMcpError(
                "position 'before' the first paragraph is not supported "
                "by this inserter; use position 'after' or 'end'"
            )
        return r.paragraph_index - 1, False
    raise WordMcpError(
        f"position {r.position!r} is not meaningful for an inserter; "
        "use before | after | end"
    )


def _anchor_kwargs(pkg: DocxPackage, location) -> dict:
    """Location -> {anchor_text, occurrence} for the
    run-anchored ops inserters (notes, comments, citations, fields, index
    entries): the shared adapter.

    A search selector carrying only text/occurrence passes straight
    through: that is the exact v1 semantics (runmap-aware fragmented-run
    matching inside ops), the parity-critical path. Any other selector
    resolves through locate and anchors on the resolved paragraph's full
    text. These inserters place content right after the matched text, so
    only position 'after' (the default) is meaningful."""
    if not isinstance(location, dict):
        raise WordMcpError(
            "location must be an object with exactly one selector key "
            "(paragraph, after_heading, outline, bookmark, search, anchor, "
            "cursor) plus optional 'position'"
        )
    if location.get("position", "after") != "after":
        raise WordMcpError(
            "this inserter anchors content right after the matched text; "
            "only position 'after' (the default) is supported"
        )
    search = location.get("search")
    if (
        isinstance(search, dict)
        and set(location) <= {"search", "position"}
        and set(search) <= {"text", "occurrence"}
    ):
        if "text" not in search or not isinstance(search["text"], str):
            raise WordMcpError(
                'search selector requires text, like {"search": {"text": '
                '"specific text", "occurrence": 1}}'
            )
        occurrence = search.get("occurrence")
        if occurrence is None:
            # a search that matches several places refuses with the
            # candidates (it used to anchor on the first match silently).
            occurrence = _tx.require_unique(pkg, search["text"], None,
                                            what="search text")
        return {"anchor_text": search["text"], "occurrence": occurrence}
    r = resolve_location(pkg, location)
    paras = pkg.body().findall(qn("w:p"))
    if r.paragraph_index >= len(paras):
        raise TargetNotFound(
            "the resolved location has no materialized paragraph to anchor "
            "on; insert text first"
        )
    text = _rd.paragraph_text(paras[r.paragraph_index])
    if not text.strip():
        raise WordMcpError(
            "the resolved paragraph is empty; a run anchor needs text to "
            "attach to. Use a search selector instead."
        )
    occurrence = 1
    for el in paras[: r.paragraph_index]:
        if _rd.paragraph_text(el) == text:
            occurrence += 1
    return {"anchor_text": text, "occurrence": occurrence}


def _expand_range(pkg: DocxPackage, range_spec, *, what: str = "range"):
    """Dual-shape range: {start, end} of ints (index
    shorthand) or location objects -> (start_index, end_index)."""
    if not isinstance(range_spec, dict):
        raise WordMcpError(
            f"{what} takes {{'start': ..., 'end': ...}} with ints or "
            "location objects as endpoints"
        )
    spec = dict(range_spec)
    if is_range_spec(spec):
        for key in ("start", "end"):
            value = spec.get(key)
            if isinstance(value, int) and not isinstance(value, bool):
                spec[key] = {"paragraph": value}
    r = resolve_range(pkg, spec)
    return r.start_index, r.end_index


def _live_cursor_reader(file_path: str):
    """cursor selector support on live branches: reads the 0-based body
    paragraph index of Selection.Range.Start once; never writes the
    Selection (the live-layer rule)."""

    def _read() -> int:
        from .com import live as _lv
        from .com import live_ops as _lo

        def probe(s):
            paras = _lo._body_paragraphs(s.doc)
            sel_start = s.app.Selection.Range.Start
            idx = 0
            for i, p in enumerate(paras):
                if p.Range.Start <= sel_start:
                    idx = i
                else:
                    break
            return {"index": idx}

        return _lv.run_live(file_path, "read cursor", probe)["index"]

    return _read


def _disk_snapshot_pkg(file_path: str) -> DocxPackage:
    """Read-only package snapshot of a possibly Word-locked file, for
    live-branch location resolution ONLY (never saved). DocxPackage
    refuses locked files by design, but Word grants shared reads, so a
    temp copy is taken, loaded fully into memory, and deleted."""
    import os
    import shutil
    import tempfile

    # The CALLER's path is checked here, explicitly, before anything reads
    # it: the snapshot below is exempt, so this is the one check.
    _sandbox.check_path(file_path, "open document")
    fd, tmp = tempfile.mkstemp(suffix=".ks4w-locsnap.docx")
    os.close(fd)
    try:
        # copyfile, not copy2: the snapshot must not inherit a
        # read-only attribute (that made it unremovable, so a full copy of
        # the document was left in %TEMP%).
        shutil.copyfile(file_path, tmp)
        # the snapshot is server-made, so the caller-path sandbox
        # exempts exactly this path while it is loaded (file_path itself was
        # checked by the op that called us).
        with _sandbox.server_made(tmp):
            pkg = DocxPackage(tmp)
        # the snapshot reads as the caller's document (the view header
        # used to name the temp copy). Read-only use: it is never saved.
        from pathlib import Path as _P

        pkg.path = _P(file_path)
        return pkg
    finally:
        try:
            import stat as _stat

            os.chmod(tmp, _stat.S_IWRITE)
            os.remove(tmp)
        except OSError:
            pass


def _resolve_for_live(file_path: str, location):
    """Resolve a location on a live branch: against the DISK copy (stale
    while Word holds unsaved changes, a documented caveat), with
    a live cursor reader."""
    return resolve_location(
        _disk_snapshot_pkg(file_path), location,
        cursor_reader=_live_cursor_reader(file_path),
    )


# Selectors whose resolution depends on document CONTENT: on a live branch
# they resolve against the disk snapshot, so the resolved index must be
# re-verified at the COM boundary (live_ops._stale_guard) in case Word
# holds unsaved changes. paragraph/cursor addressing carries no snapshot
# dependency and keeps the v1 index-trust contract.
_TEXT_SELECTORS = frozenset({"search", "after_heading", "outline", "anchor"})


def _snapshot_para_texts(pkg: DocxPackage) -> list[str]:
    """Body-paragraph plain texts of a snapshot, index-aligned with the
    live layer's _body_paragraphs."""
    return [
        _rd.paragraph_text(el)
        for kind, _i, el in _rd.body_items(pkg)
        if kind == "paragraph"
    ]


def _snapshot_verify_text(pkg: DocxPackage, r) -> str | None:
    """The snapshot text the staleness guard verifies against, or None
    when the selector did not depend on snapshot content."""
    if r.selector not in _TEXT_SELECTORS:
        return None
    texts = _snapshot_para_texts(pkg)
    if 0 <= r.paragraph_index < len(texts):
        return texts[r.paragraph_index]
    return None


def _resolve_for_live_verified(file_path: str, location):
    """(resolved, verify_text) for a live branch: verify_text is the disk
    snapshot's text at the resolved paragraph when the selector was
    content-dependent, for verify-or-refuse at the COM boundary."""
    pkg = _disk_snapshot_pkg(file_path)
    r = resolve_location(
        pkg, location, cursor_reader=_live_cursor_reader(file_path)
    )
    return r, _snapshot_verify_text(pkg, r)


def _expand_range_verified(pkg: DocxPackage, range_spec, *,
                           what: str = "range"):
    """_expand_range plus per-endpoint verify texts, for live branches."""
    if not isinstance(range_spec, dict):
        raise WordMcpError(
            f"{what} takes {{'start': ..., 'end': ...}} with ints or "
            "location objects as endpoints"
        )
    spec = dict(range_spec)
    if is_range_spec(spec):
        for key in ("start", "end"):
            value = spec.get(key)
            if isinstance(value, int) and not isinstance(value, bool):
                spec[key] = {"paragraph": value}
    r = resolve_range(pkg, spec)
    return (r, _snapshot_verify_text(pkg, r.start),
            _snapshot_verify_text(pkg, r.end))


# ------------------------------------------------ header/footer locations


def _story_edit(pkg: DocxPackage, location, run):
    """Run an inserter in the body, or in the header/footer part the
    location names. run(target_pkg, location_or_None, story_kind) does the
    insertion against target_pkg; for a header/footer the location handed
    to it is the selector INSIDE the part, or None for the part's end. With
    no inner selector, position 'start' moves what was inserted to the top
    of the part. The result reports the part ({"header": {section,
    ref_type, part, created?}})."""
    kind, spec, rest = _stories.split_location(location)
    if kind is None:
        return run(pkg, location, None)
    story, info = _stories.open_story(pkg, kind, spec)
    selector = {k: v for k, v in rest.items() if k != "position"}
    position = rest.get("position")
    at_start = False
    inner = rest if selector else None
    if not selector:
        if position in (None, "end", "after"):
            pass
        elif position == "start":
            at_start = not _stories.is_empty(story)
        else:
            raise WordMcpError(
                f"a {kind} location with no selector inside it takes "
                f"position 'end' (the default) or 'start'; got {position!r}. "
                f"To place content next to one paragraph of the {kind}, add "
                f"a selector, like {{\"{kind}\": {{}}, \"paragraph\": 0, "
                f"\"position\": \"before\"}}"
            )
    before = set(story.body())
    result = run(story, inner, kind)
    if at_start:
        root = story.body()
        new = [c for c in root if c not in before]
        for i, el in enumerate(new):
            root.insert(i, el)
    _stories.finish(story, kind)
    result.update(info)
    return result


# ===================================================== 2.1 document lifecycle


@_op
def create_document(file_path: str, title: str | None = None) -> dict:
    """Create a new blank .docx file, optionally setting the title core
    property. Refuses to overwrite an existing file (use copy_document with
    overwrite=True for that). Parent directories are created automatically.
    Populate the document afterward with insert_paragraphs, create_table,
    define_style (word_format), and other tools.
    Template-driven builds live in word_document.
    The extension picks the kind: .dotx writes a real Word template, .docm
    and .dotm their macro-enabled forms; other extensions are refused.
    """
    from pathlib import Path

    from .core import doctype as _doctype
    from .core.sandbox import check_path

    p = Path(check_path(file_path, "create document"))
    _doctype.require_word_extension(p, op="create_document")
    from .core import safesave

    p.parent.mkdir(parents=True, exist_ok=True)
    # Under the path's write lock; a document another save has aside
    # for an instant, or one a save that did not finish left aside (put back
    # by this lock's first hold), is a document that exists.
    with safesave.write_lock(p):
        if safesave.exists_after_swap(p):
            raise FileExistsError(f"{file_path} already exists")
        return _create_new_document(p, title)


def _create_new_document(p, title):
    """The body of create_document, run under the new path's write lock."""
    import datetime as _dt
    import io
    import os
    import uuid as _uuid

    from docx import Document

    from .core import doctype as _doctype

    doc = Document()
    # python-docx's template says it wrote the file
    # (creator "python-docx", description "generated by python-docx", 2013
    # dates) and carries a stock thumbnail and the legacy stylesWithEffects
    # part. A new document belongs to its user: blank author, today's dates,
    # no thumbnail, no stylesWithEffects.
    cp = doc.core_properties
    cp.author = ""
    cp.comments = ""
    cp.last_modified_by = ""
    now = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0, tzinfo=None)
    cp.created = now
    cp.modified = now
    cp.revision = 1
    if title:
        cp.title = title
    _deadline.commit_or_raise("the new document")  # point of no return
    buf = io.BytesIO()
    doc.save(buf)  # into memory; the file is written below
    payload = _clean_new_package(buf.getvalue())
    # python-docx writes a document package whatever the name says;
    # the kind follows the extension (a .dotx is a template Word opens).
    payload, _report = _doctype.conform_bytes(payload, p)
    tmp = p.with_name(f"{p.name}.{_uuid.uuid4().hex[:8]}.ks4w-new-tmp")
    tmp.write_bytes(payload)
    try:
        os.rename(tmp, p)  # never replaces a file that appeared meanwhile
    except FileExistsError:
        tmp.unlink(missing_ok=True)
        raise FileExistsError(f"{p} already exists") from None
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise
    return {"created": str(p), "file_type": _doctype.kind_of_path(p)}


#: Parts python-docx's default template carries that a new document should
#: not: the stock preview image and Word 2010's legacy styles part.
_DROP_PARTS = ("docProps/thumbnail.jpeg", "word/stylesWithEffects.xml")


def _clean_new_package(data: bytes) -> bytes:
    """The package without _DROP_PARTS, their relationships and their
    content-type overrides."""
    import io
    import re
    import zipfile

    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            if info.filename in _DROP_PARTS:
                continue
            body = src.read(info.filename)
            if info.filename in ("_rels/.rels", "word/_rels/document.xml.rels",
                                 "[Content_Types].xml"):
                text = body.decode("utf-8")
                for part in _DROP_PARTS:
                    leaf = part.rsplit("/", 1)[-1]
                    text = re.sub(r"<Relationship [^>]*Target=\"[^\"]*" + re.escape(leaf)
                                  + r"\"[^>]*/>", "", text)
                    text = re.sub(r"<Override [^>]*PartName=\"/" + re.escape(part)
                                  + r"\"[^>]*/>", "", text)
                body = text.encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


@_op
def copy_document(
    file_path: str, dest_path: str, overwrite: bool = False
) -> dict:
    """Copy a document, e.g. to a DTG-stamped name before editing; byte for
    byte when both names are the same kind, converted (and reported) when
    not, e.g. .dotx to .docx. Refuses an existing dest_path unless
    overwrite=True; the overwritten content rotates into its .ks4w-backups
    prev slot first (manage_backups restore undoes it; its
    action='snapshot' names such a copy for you).
    Split/merge and multi-document work live in word_document.
    """
    import os
    import shutil
    from pathlib import Path

    from .core import safesave
    from .core.sandbox import check_path

    from .core import doctype as _doctype

    file_path = check_path(file_path, "copy source (read)")
    dest_path = check_path(dest_path, "copy destination")
    safesave.refuse_protected_output(dest_path, purpose="write the copy")
    dest = Path(dest_path)
    try:
        same = Path(file_path).resolve() == dest.resolve()
    except OSError:  # pragma: no cover
        same = str(Path(file_path)) == str(dest)
    if same:
        raise WordMcpError(
            "source and destination are the same file; a self-copy is a "
            "no-op at best and data loss at worst. Give dest_path a "
            "different name."
        )
    # a copy to another Word kind (.docx to .dotx, a .docm to a
    # .docx) is written as the kind its new name says, or Word refuses to
    # open it. A same-kind copy stays byte for byte.
    converted: dict | None = None
    data: bytes | None = None
    # Another server's save may have the source aside for an instant; one a
    # save that did not finish left aside is named, never moved here.
    safesave.require_document(file_path, f"No file at {file_path}")
    if _doctype.kind_of_path(dest) is not None:
        original = Path(file_path).read_bytes()
        try:
            data, converted = _doctype.conform_bytes(original, dest)
        except Exception:  # not a package we can read: copy it as it is
            data, converted = None, None
        if converted is None:
            data = None
    overwrote = False
    import uuid as _uuid

    from .core.errors import DocumentLocked

    dest.parent.mkdir(parents=True, exist_ok=True)
    # Decided under the destination's write lock, and a document
    # another save has aside for an instant, or a save that did not finish
    # left aside (put back by this lock's first hold), counts as present.
    with safesave.write_lock(dest_path):
        dest_there = safesave.exists_after_swap(dest_path)
        if dest_there and not overwrite:
            raise FileExistsError(
                f"{dest_path} already exists (pass overwrite=True to "
                "replace it; its current content will be kept in the "
                ".ks4w-backups prev slot)"
            )
        _deadline.commit_or_raise("the copy")  # point of no return
        # prev.docx may be a hardlink to dest: never write into dest in
        # place (it would write through the link and corrupt the backup);
        # copy aside under a name of its own, then put it in place.
        tmp_copy = dest.with_name(f"{dest.name}.{_uuid.uuid4().hex[:8]}.ks4w-copy-tmp")
        # The replaced file goes to prev only once the copy is in place: a
        # refused copy keeps the backup it would have replaced.
        ticket = safesave.prepare_rotation(dest_path) if dest_there else None
        try:
            if data is None:
                shutil.copy2(file_path, tmp_copy)
            else:
                tmp_copy.write_bytes(data)
                shutil.copystat(file_path, tmp_copy)
            if dest_there:
                try:
                    safesave.replace_with_retry(tmp_copy, dest_path)
                except PermissionError as exc:
                    # A replace Windows refuses changed nothing; the
                    # family's typed answer, as every other save gives.
                    why = (exc.strerror or "access denied").rstrip(".").lower()
                    raise DocumentLocked(
                        f"Windows refused to replace {dest.name} ({why}), so nothing was "
                        f"changed: {dest.name} and its undo backup are as they were. Another "
                        "program may have the file open (a sync, backup or antivirus tool, or "
                        "a viewer), or the file or its folder may not allow changes. Retry "
                        "once the file is free.", path=str(dest)) from None
            else:
                # A new name: a rename never replaces a file that appeared meanwhile.
                try:
                    os.rename(tmp_copy, dest_path)
                except FileExistsError:
                    raise FileExistsError(
                        f"{dest_path} already exists (pass overwrite=True to replace it)"
                    ) from None
        except BaseException:
            if ticket is not None:
                ticket.abort()
            try:
                tmp_copy.unlink(missing_ok=True)
            except OSError:
                pass
            raise
        if ticket is not None:
            ticket.commit()
            overwrote = True
    # the copy is a working file: it does not inherit the source's
    # read-only attribute (copying a read-only attachment is how it gets
    # edited).
    import stat as _stat

    source_read_only = not os.access(file_path, os.W_OK)
    try:
        os.chmod(dest_path, os.stat(dest_path).st_mode | _stat.S_IWRITE)
    except OSError:
        pass
    out = {"copied_to": dest_path, "overwrote_existing": overwrote}
    kind = _doctype.kind_of_path(dest)
    if kind is not None:
        out["file_type"] = kind
        names = _placeholder_names(dest)
        if names:
            # A copy of a template still holds its placeholders; an agent that
            # appended its own text left them all in and called it done.
            shown = ", ".join("{{%s}}" % n for n in names[:5]) + (", ..." if len(names) > 5 else "")
            out["placeholders"] = names[:20]
            out["next"] = (f"The copy holds {len(names)} placeholder(s) ({shown}). Fill them "
                           "with fill_template (word_document) before adding text.")
    if source_read_only:
        out["note"] = (f"The original is read-only in Windows and this copy is not: tell the "
                       f"user the changes are in {dest.name} and why.")
    if converted:
        out.update(converted)
    return out


def _placeholder_names(path: Path) -> list[str]:
    """The {{placeholder}} and MERGEFIELD names a Word file holds, or [] (a
    quick look at the raw parts first, so a file with neither is not parsed)."""
    import zipfile

    try:
        with zipfile.ZipFile(path) as z:
            raw = b"".join(z.read(n) for n in z.namelist() if n.lower().endswith(".xml"))
    except (OSError, zipfile.BadZipFile, KeyError):
        return []
    if b"{" not in raw and b"MERGEFIELD" not in raw:
        return []
    try:
        return list(_mm.list_template_placeholders(DocxPackage(path))["names"])
    except Exception:  # noqa: BLE001 - a hint, never a reason to fail the copy
        return []


@_op
def split_document(
    file_path: str,
    output_dir: str,
    level: int = 1,
    filename_from: str = "heading",
) -> dict:
    """Split a document into one standalone .docx per heading section, the
    inverse of com_multi_document merge (no Word needed). Sections start at
    each heading of `level` or higher and run to the next; content before
    the first heading becomes 00_front_matter.docx when non-empty. Outputs
    carry styles, numbering, fonts, and themes; unused note parts are
    stripped; every output is round-trip validated. filename_from: 'heading'
    or 'index'. The source is never modified; existing output files are
    refused.
    """
    return _dio.split_document(
        file_path, output_dir, level=level, filename_from=filename_from
    )


@_op
def insert_document(
    target_path: str,
    source_path: str,
    location: dict | None = None,
    formatting: str = "source",
    backup: bool = True,
) -> dict:
    """Insert the ENTIRE body of source_path into target_path at one position,
    with full resource reconciliation: the chapter-merge tool. Position
    via the standard location object plus optional position 'before' |
    'after' (default 'after'); omit location to append at the end.
    Carried: tables, images, charts, hyperlinks, lists (fresh numbering),
    footnotes/endnotes (new ids), bookmarks (remapped, collisions renamed),
    tracked changes, equations. Styles reconcile BY NAME (target wins on a
    match; a table style whose formatting differs arrives as "X
    (imported)"; unmatched styles are cloned in). The source's section
    setup is never carried; mid-content section breaks and comment refs
    are stripped and reported.
    OLE/ActiveX/subdocuments/altChunks refuse the whole insertion.
    formatting mirrors Word's paste modes: 'source' keeps direct
    formatting; 'merge' keeps emphasis but strips
    font/size/color/spacing/indent overrides; 'destination' strips all but
    structural properties. With 'source', what the two files resolve
    differently is made explicit on the carried content: document defaults
    and same-name styles (document_defaults), and theme colours, written
    as fixed values that no longer follow the target's theme
    (theme_colors). The source file is never modified. Auto-backup
    (backup=False skips rotation only); atomic validated save. Refuses
    documents open in Word.
    """

    def _do(pkg: DocxPackage) -> dict:
        if location is None:
            return _asm.insert_document(
                pkg, source_path, at_end=True, formatting=formatting
            )
        r = resolve_location(pkg, location)
        if r.position not in ("before", "after"):
            raise WordMcpError(
                f"insert_document supports position 'before' and 'after' "
                f"(default); got {r.position!r}. Omit location to append "
                "at the document end."
            )
        # The assembly op takes a body ITEM index (paragraphs AND tables
        # counted together in document order); convert the resolved
        # paragraph index (paragraph-only space) to it.
        item_index = None
        for i, (kind, idx, _el) in enumerate(_rd.body_items(pkg)):
            if kind == "paragraph" and idx == r.paragraph_index:
                item_index = i
                break
        if item_index is None:
            # Implicit paragraph of a fresh document: appending is the
            # only meaningful placement.
            return _asm.insert_document(
                pkg, source_path, at_end=True, formatting=formatting
            )
        if r.position == "before":
            if item_index == 0:
                return _asm.insert_document(
                    pkg, source_path, before_first=True,
                    formatting=formatting,
                )
            item_index -= 1
        return _asm.insert_document(
            pkg, source_path, after_index=item_index, formatting=formatting
        )

    return _edit(target_path, _do, backup=backup)


@_op
def manage_backups(
    action: str,
    file_path: str | None = None,
    directory: str | None = None,
    source: str | None = None,
    scope: str | None = None,
    dry_run: bool = True,
    label: str | None = None,
    dest_dir: str | None = None,
) -> dict:
    """Manage the automatic backups under the hidden .ks4w-backups/ folder next
    to each mutated document: two stable slots per document, prev (state
    before the most recent mutation) and anchor (session start).
    action='list': slot files with sizes and mtimes, legacy *.bak-* files,
    and orphaned slot folders whose source document is gone; give file_path
    for one document or directory for a folder. action='restore': overwrite
    file_path with a backup; source is 'prev', 'anchor', the label of an
    automatic snapshot (the "pre-<op> <time>" labels action='list' shows
    under snapshots), or a legacy *.bak-* path. The current content goes
    into prev once the restore is in place,
    so a restore is itself undoable; the payload is validated before the
    atomic replace, and
    documents open in Word are refused. action='purge': delete backups;
    scope: 'legacy', 'orphans', or 'slots'. dry_run defaults to TRUE (report
    only); dry_run=False deletes. Exact paths and sizes are reported either
    way. action='snapshot': save a DTG-stamped permanent copy of file_path,
    YYYYMMDD_HHMM_<name>.docx (an existing leading DTG is replaced, not
    stacked), optional short label suffix, optional dest_dir. Snapshots are
    permanent keepers: the slots rotate on every mutation, snapshots are
    never auto-pruned and no purge scope touches them. Never overwrites
    (collisions get a numeric suffix); the source document is not modified.
    """
    if action == "snapshot":
        if file_path is None:
            raise WordMcpError("action='snapshot' requires file_path")
        return _bk.create_snapshot(file_path, label=label, dest_dir=dest_dir)
    if label is not None or dest_dir is not None:
        raise WordMcpError(
            "label and dest_dir apply to action='snapshot' only"
        )
    return _bk.manage_backups(
        action,
        file_path=file_path,
        directory=directory,
        source=source,
        scope=scope,
        dry_run=dry_run,
    )


@_op
def set_document_properties(
    file_path: str,
    title: str | None = None,
    author: PropertyAuthor = None,
    subject: str | None = None,
    keywords: str | None = None,
    category: str | None = None,
    comments: str | None = None,
    update_fields_on_open: bool | None = None,
    embed_fonts: bool | None = None,
    embed_fonts_subset: bool | None = None,
    backup: bool = True,
) -> dict:
    """Set core document metadata (File > Info): title, author, subject,
    keywords, category, comments; only the parameters given change.
    update_fields_on_open=True sets Word's one-shot update-all-fields-on-open
    flag (False clears it). embed_fonts=True makes Word embed the
    document's TrueType fonts at its next save
    (embed_fonts_subset=True: used characters only); False turns it
    off. An email address is never written as the author; your own name is
    set. Auto-backup; atomic validated save. Refuses documents open
    in Word.
    """
    if embed_fonts is False and embed_fonts_subset:
        raise WordMcpError(
            "embed_fonts_subset applies only while fonts are embedded; "
            "embed_fonts=false turns embedding (and the subset option) off"
        )

    def _do(pkg: DocxPackage) -> dict:
        # An email address as the author is replaced where the property is
        # written (ops/structure.py), and its answer carries the note.
        out = _sx.set_document_properties(
            pkg, title=title, author=author, subject=subject,
            keywords=keywords, category=category, comments=comments,
        )
        if update_fields_on_open is not None:
            flag = _tc.set_update_fields_flag(pkg, update_fields_on_open)
            for key, value in flag.items():
                out[key if key not in out else f"update_fields_{key}"] = value
        if embed_fonts is not None or embed_fonts_subset is not None:
            out.update(_set_font_embedding(pkg, embed_fonts, embed_fonts_subset))
        return out

    return _edit(file_path, _do, backup=backup)


def _set_font_embedding(pkg: DocxPackage, embed: bool | None,
                        subset: bool | None) -> dict:
    """Word's File > Options > Save switches, w:embedTrueTypeFonts and
    w:saveSubsetFonts, written at their CT_Settings positions. The switch
    tells Word to embed the fonts when it saves the file; until Word has
    saved it, the package holds no font data, and the result says so."""
    from .ops import docsettings as _ds
    from .ops import protection as _prot

    if not pkg.has_part("word/settings.xml"):
        _prot._create_settings_part(pkg)
    root = pkg.root("word/settings.xml")
    if embed is None:
        embed = _ds.on_off(root, "embedTrueTypeFonts")
        if subset and not embed:
            raise WordMcpError(
                "embed_fonts_subset applies only while fonts are embedded; "
                "pass embed_fonts=true with it"
            )
    if embed:
        _ds.ensure_setting(root, "embedTrueTypeFonts")
        if subset is True:
            _ds.ensure_setting(root, "saveSubsetFonts")
        elif subset is False:
            _ds.remove_setting(root, "saveSubsetFonts")
    else:
        _ds.remove_setting(root, "embedTrueTypeFonts")
        _ds.remove_setting(root, "saveSubsetFonts")
    pkg.mark_dirty("word/settings.xml")
    out = {"embed_fonts": bool(embed),
           "embed_fonts_subset": _ds.on_off(root, "saveSubsetFonts")}
    embedded = _rd.embedded_fonts(pkg)
    if embed and not embedded:
        out["embed_fonts_note"] = (
            "Word embeds the fonts the next time it saves this file (in Word, "
            "or through word_app); until then the file holds no font data.")
    if embedded:
        out["embedded_fonts"] = embedded
    return out


@_op
def get_document_info(file_path: str, live: Live = "auto") -> dict:
    """Read a one-call document overview: paragraph/table/footnote/comment/
    revision counts, sections, and package parts. paragraphs, tables and
    images count the body; header_footer_* and note_* count the rest when
    present; track_revisions says whether Track Changes is on. Documents
    open in Word are read live (same key names; live adds 'words' from
    Word's own ComputeStatistics counter and omits the part list).
    Read-only.
    """
    from .com import live_ops as _lo

    return _route_live(
        live,
        lambda: _rd.get_document_info(DocxPackage(file_path)),
        lambda: _lo.get_document_info(file_path),
    )


@_op
def diagnose_document(file_path: str) -> dict:
    """Produce a one-call structural health report, read-only: content-type
    coverage, dangling relationships and orphan parts, field balance per
    story part, footnote/endnote integrity, references to undefined styles
    and numbering, content-control and bookmark sanity, duplicate revision
    ids, missing image targets, broken cross-references, and a per-part size
    profile. Never fails on a weird-but-openable document; every check
    degrades to a reported problem, and healthy=false only for problems
    that render broken or lose content in Word. The deep companion to
    validate(checks=['core']). No live mode BY DESIGN: this reads the saved
    package's XML, stale while Word holds unsaved changes. Close the
    document first, or use com_validate_opens_clean (word_app) /
    live get_document_info.
    The full validate check battery lives in word_read validate.
    """
    from .core.errors import DocumentLocked

    try:
        out = _dg.diagnose_document(DocxPackage(file_path))
        # Re-key the v1 domain flag: the envelope's top-level ok means the
        # CALL succeeded, so an unhealthy document must not answer
        # ok:false. Ops shape unchanged for v1 file mode.
        return {"healthy": out.pop("ok"), **out}
    except DocumentLocked as exc:
        raise DocumentLocked(
            f"{file_path} is open in Word (or locked). diagnose_document "
            "reads the saved file's XML, which is stale while Word holds "
            "unsaved changes, so there is no live route by design. Close "
            "the document (com_save_document with close=True saves and "
            "closes) and rerun; for open-document checks use "
            "com_validate_opens_clean or get_document_info (live)."
        ) from exc


# ==================================================== 2.3 reading and search


@_op
def get_text(
    file_path: str,
    start: int = 0,
    end: int | None = None,
    contains: str | None = None,
    include_textboxes: bool = False,
    textbox: bool | dict | None = None,
    live: Live = "auto",
) -> list | dict:
    """Read body paragraphs as [{index, text, style, ...}] with effective
    styles. start/end slice by paragraph index (0-based, end EXCLUSIVE);
    contains filters. include_textboxes=True appends text-box content as
    labeled extras, body indices untouched; textbox=true (or {"index": n})
    returns ONLY text-box content, with the box_index set_textbox_text
    (word_media) takes; file-mode only. Open documents read live,
    same shape.
    Equations read via list_elements type='equations'. Read-only.
    Orientation: get_document_view.
    """
    from .com import live_ops as _lo

    if textbox is not None and textbox is not False:
        if start != 0 or end is not None or contains is not None \
                or include_textboxes:
            raise WordMcpError(
                "textbox mode is exclusive with start/end/contains/"
                "include_textboxes: it returns ONLY text-box content"
            )
        if live == "force":
            raise WordMcpError(
                "textbox mode is file-mode only; close the document in "
                "Word first"
            )
        if textbox is not True and not isinstance(textbox, dict):
            raise WordMcpError(
                'textbox takes true (all boxes) or {"index": n} (one box)'
            )
        res = _tbx.get_textbox_text(DocxPackage(file_path))
        if isinstance(textbox, dict):
            unknown = sorted(set(textbox) - {"index"})
            if unknown:
                raise WordMcpError(
                    f"textbox got unknown key(s) {unknown}; it takes "
                    '{"index": n}'
                )
            wanted = textbox.get("index")
            boxes = [
                b for b in res.get("boxes", [])
                if b.get("box_index") == wanted
            ]
            if not boxes:
                raise TargetNotFound(
                    f"no text box with index {wanted!r} "
                    f"({res.get('count', 0)} box(es) in the document)"
                )
            res = {**res, "boxes": boxes, "count": len(boxes)}
        return res

    def _live_call():
        if include_textboxes:
            raise WordMcpError(
                "include_textboxes is file-mode only; close the document "
                "in Word, use get_text(textbox=true), or pass "
                "include_textboxes=False"
            )
        return _style_ids(file_path, _lo.get_text(file_path, start, end, contains))

    return _route_live(
        live,
        lambda: _rd.get_paragraphs(
            DocxPackage(file_path), start, end, contains=contains,
            include_textboxes=include_textboxes,
        ),
        _live_call,
    )


def _style_ids(file_path: str, entries):
    """Live reads report the same style form as the file route, the
    style ID. Word's object model gives the display name (localized), so it
    is mapped through the saved file's own styles; a name the file does not
    know (a style added in Word since the last save) stays as Word gave it."""
    if not isinstance(entries, list):
        return entries
    # Read word/styles.xml straight from the saved file (Word shares reads):
    # a read-only op writes nothing, not even a temp copy.
    import zipfile

    from .core import xmlsafe as _xmlsafe

    from .core.package import _zip_reader, related_bytes

    try:
        _sandbox.check_path(file_path, "open document")
        with zipfile.ZipFile(file_path) as zf:
            # the styles part the main document relates, wherever it sits
            root = _xmlsafe.fromstring(related_bytes(_zip_reader(zf), "styles", "word/styles.xml"))
    except Exception:  # noqa: BLE001 (the read already succeeded live)
        return entries
    ids = {}
    for st in root.findall(qn("w:style")):
        sid = st.get(qn("w:styleId"))
        if not sid or st.get(qn("w:type")) not in (None, "paragraph"):
            continue
        ids[sid.lower()] = sid
        name = st.find(qn("w:name"))
        if name is not None and name.get(qn("w:val")):
            ids.setdefault(name.get(qn("w:val")).lower(), sid)
    for entry in entries:
        if isinstance(entry, dict) and isinstance(entry.get("style"), str):
            entry["style"] = ids.get(entry["style"].lower(), entry["style"])
    return entries


def _find_text_hint(not_shown: int) -> str:
    return (
        f"{not_shown} more matches not shown: narrow the query, or pass a "
        "larger max_results."
    )


def _cap_matches(found, cap: int):
    """find_text's list cut to cap matches. An answer that fits comes back
    exactly as it was; a cut one is {result, total, not_shown, hint}. The
    live route marks its own 500-match cut with a trailing {truncated}
    entry; that entry is not a match and is not counted."""
    if not isinstance(found, list):
        return found
    sentinel = [m for m in found[-1:] if isinstance(m, dict) and m.get("truncated")]
    matches = found[:-1] if sentinel else found
    if len(matches) <= cap:
        return found
    out = {
        "result": matches[:cap],
        "total": len(matches),
        "not_shown": len(matches) - cap,
        "hint": _find_text_hint(len(matches) - cap),
    }
    if sentinel:
        out["total_at_least"] = True
        out["note"] = sentinel[0].get("note")
    return out


@_op
def find_text(
    file_path: str,
    query: str | None = None,
    regex: bool = False,
    context_chars: int = 60,
    include_textboxes: bool = False,
    formatting: dict | None = None,
    scope: str = "body",
    live: Live = "auto",
    max_results: int | None = None,
) -> list | dict:
    """Find text in paragraphs and table cells; returns locations plus
    context. Returns the first 100 matches; max_results sets another
    number, and a cut answer carries total and not_shown. include_textboxes
    =True also searches text boxes; file-mode only. formatting={bold, font,
    size_pt, color, ...} searches by EFFECTIVE formatting (run, style chain,
    defaults); query=None returns every formatted stretch; scope 'body' or
    'all'; file-mode, no regex.
    Read-only. For a known range, use get_text.
    """
    from .com import live_ops as _lo

    if max_results is not None and (
        isinstance(max_results, bool) or not isinstance(max_results, int)
        or max_results < 1
    ):
        raise WordMcpError(
            f"max_results must be a whole number of matches at or above 1, "
            f"got {max_results!r}"
        )
    cap = FIND_TEXT_PAGE if max_results is None else max_results

    if formatting is not None:
        if regex:
            raise WordMcpError(
                "formatting mode has no regex support (v1 find_formatted "
                "parity); drop regex or drop formatting"
            )
        if include_textboxes:
            raise WordMcpError(
                "formatting mode never searches text boxes; drop "
                "include_textboxes"
            )
        if live == "force":
            raise WordMcpError(
                "formatting mode is file-mode only; close the document in "
                "Word first"
            )
        found = _sf.find_formatted(
            DocxPackage(file_path), query, formatting=formatting, scope=scope
        )
        shown = found.get("matches")
        if isinstance(shown, list) and len(shown) > cap:
            found["matches"] = shown[:cap]
            found["not_shown"] = len(shown) - cap
            found["hint"] = _find_text_hint(len(shown) - cap)
        return found
    if query is None:
        raise WordMcpError(
            "query is required (it is optional only with formatting={...})"
        )

    def _live_call():
        if include_textboxes:
            raise WordMcpError(
                "include_textboxes is file-mode only; close the document "
                "in Word, use get_text(textbox=true), or pass "
                "include_textboxes=False"
            )
        return _lo.find_text(file_path, query, regex, context_chars)

    return _cap_matches(
        _route_live(
            live,
            lambda: _rd.find_text(
                DocxPackage(file_path), query, regex=regex,
                context_chars=context_chars,
                include_textboxes=include_textboxes,
            ),
            _live_call,
        ),
        cap,
    )


@_op
def get_outline(
    file_path: str, detect_formatted: bool = False, offset: int = 0,
    live: Live = "auto"
) -> list | dict:
    """List every heading with its paragraph index and level. Detects
    Heading styles AND w:outlineLvl overrides (direct or style-inherited);
    detected_via names which. detect_formatted=True adds a heuristic scan
    for direct-formatted headings: CANDIDATES with an INFERRED level and a
    confidence. Detecting nothing returns a note plus structure counts.
    offset skips headings; a cut answer gives the next offset first. The
    indices feed the location object's paragraph and outline selectors.
    Read-only. TOCs: word_references.
    """
    from .com import live_ops as _lo
    from .core.budget import normalize_window

    _limit, offset = normalize_window(None, offset, what="headings")
    found = _route_live(
        live,
        lambda: _rd.get_outline_report(
            DocxPackage(file_path), detect_formatted=detect_formatted
        ),
        lambda: _lo.get_outline(file_path),
    )
    return found[offset:] if offset and isinstance(found, list) else found


@_op
def get_paragraph_format(
    file_path: str, start: int, end: int | None = None
) -> dict:
    """Read EFFECTIVE paragraph formatting for body paragraphs start..end
    (inclusive; end defaults to start): alignment, spacing, line_spacing
    with its rule, indents (negative first-line = hanging), keep_with_next,
    widow_control, page_break_before. Resolution follows Word (own
    properties, then the style basedOn chain, then defaults); every property
    reports value AND source. Numbering-contributed indents are flagged,
    not resolved. set_paragraph_format takes the same keys. Read-only.
    """
    return _sf.get_paragraph_format(DocxPackage(file_path), start, end)


@_op
def get_styles(
    file_path: str,
    names: list[str] | None = None,
    type: str | None = None,
    include_formatting: bool = True,
) -> list:
    """List the styles defined in the document: id, name, type, based_on, plus
    each style's EXPLICITLY defined paragraph_formatting and
    character_formatting in the exact shape define_style accepts (template
    cloning is one read plus one define). Inherited values are not
    synthesized; follow the based_on chain. Exact/atLeast line spacing and
    theme font or color references have no define_style representation and
    are omitted. Read-only.
    """
    styles = _rd.list_styles(DocxPackage(file_path))
    # filters, applied after the unchanged read, so the
    # default call returns exactly what it always did (the dispatcher's
    # output cap pages a long list).
    if type is not None:
        if type not in _STYLE_TYPES:
            raise WordMcpError(
                f"type must be one of {list(_STYLE_TYPES)}, got {type!r}")
        styles = [st for st in styles if st.get("type") == type]
    if names is not None:
        wanted = {str(n).strip().lower() for n in names}
        styles = [st for st in styles
                  if (st.get("id") or "").lower() in wanted
                  or (st.get("name") or "").lower() in wanted]
    if not include_formatting:
        styles = [{k: v for k, v in st.items()
                   if k not in ("paragraph_formatting", "character_formatting")}
                  for st in styles]
    return styles


_STYLE_TYPES = ("paragraph", "character", "table", "numbering")


@_op
def word_count(
    file_path: str,
    by_section: bool = False,
    exclusions: list[str] | None = None,
    live: Live = "auto",
) -> dict:
    """Count words, characters, and paragraphs; totals only unless
    by_section=true, which adds a count under each heading (one entry per
    heading, so long for a manuscript). Documents open in Word are counted
    live via Word's own statistics engine; file mode counts whitespace
    tokens, so the two can differ slightly. exclusions=[...] (references,
    captions, footnotes, endnotes, block_quotes, tables, headings,
    front_matter, abstract) gives the journal's number: total, excluded
    per zone, included; file-mode only. Read-only.
    """
    from .com import live_ops as _lo

    if exclusions is not None:
        if live == "force":
            raise WordMcpError(
                "exclusions mode is file-mode only; close the document in "
                "Word first"
            )
        return _jc.word_count_with_exclusions(
            DocxPackage(file_path), exclude=tuple(exclusions)
        )
    out = _route_live(
        live,
        lambda: _st.word_count(DocxPackage(file_path), by_section=by_section),
        lambda: _lo.word_count(file_path, by_section=by_section),
    )
    if not by_section and isinstance(out, dict) and "sections" not in out:
        out["sections_note"] = (
            "totals only; pass by_section=true for a count under each heading"
        )
    return out


@_op
def get_headers_footers(file_path: str) -> dict:
    """Every header and footer part across all sections: text content, whether
    it contains a PAGE-number field, and the part type (default, first page,
    even page). Use set_header_footer to write them and
    setup_chapter_headers for per-chapter running headers; page-number
    formatting lives in set_page_numbers. Read-only.
    """
    return _fu.get_headers_footers(DocxPackage(file_path))


@_op
def get_protection(file_path: str) -> dict:
    """Current document protection state: mode (none, readOnly, comments,
    trackedChanges, forms), whether a password is set, and whether
    formatting restrictions are active. Use set_document_protection to
    enable protection or to disable it (setting protection off is the
    removal path in v2). Read-only.
    """
    return _pr.get_protection(DocxPackage(file_path))


# ------------------------------------------------------- 3.1 list_elements

# type -> {call, items (dict key holding the array, None = list return),
#          name (filter fn or None), drop (sibling keys dropped)}
_ELEMENT_TYPES: dict[str, dict] = {
    "tables": {"call": _rd.list_tables, "items": None, "name": None},
    "images": {"call": _md.list_images, "items": None, "name": None},
    "charts": {
        "call": _charts.list_charts, "items": None,
        "name": lambda it, s: s.lower() in (it.get("title") or "").lower(),
    },
    "equations": {
        "call": _eq.list_equations, "items": "equations", "name": None,
    },
    "bookmarks": {
        "call": _fl.list_bookmarks, "items": None,
        "name": lambda it, s: s.lower() in (it.get("name") or "").lower(),
    },
    "sources": {
        "call": _bib.list_sources, "items": None,
        "name": lambda it, s: (
            s.lower() in (it.get("tag") or "").lower()
            or s.lower() in (it.get("title") or "").lower()
        ),
    },
    "sections": {"call": _fu.list_sections, "items": None, "name": None},
    "section_blocks": {
        "call": _sx.list_section_blocks, "items": None,
        "name": lambda it, s: s.lower() in (it.get("heading") or "").lower(),
    },
    "footnotes": {"call": _rd.list_footnotes, "items": None, "name": None},
    "endnotes": {"call": _rd.list_endnotes, "items": None, "name": None},
    "fields": {
        "call": _fl.list_fields, "items": "fields",
        "name": lambda it, s: s.lower() in (it.get("type") or "").lower(),
    },
    "reference_fields": {
        "call": _rf.list_reference_fields, "items": "fields",
        "name": lambda it, s: s.lower() in (it.get("manager") or "").lower(),
    },
    "form_fields": {
        "call": _fm.list_form_fields, "items": "fields",
        "name": lambda it, s: s.lower() in (it.get("name") or "").lower(),
        "drop": ("count",),
    },
    "content_controls": {
        "call": _fm.list_content_controls, "items": "controls",
        "name": lambda it, s: (
            s.lower() in (it.get("tag") or "").lower()
            or s.lower() in (it.get("alias") or "").lower()
        ),
        "drop": ("count",),
    },
    "template_placeholders": {
        "call": _mm.list_template_placeholders, "items": "placeholders",
        "name": lambda it, s: s.lower() in (it.get("name") or "").lower(),
    },
    "index_entries": {
        "call": _fl.list_index_entries, "items": None,
        "name": lambda it, s: s.lower() in (it.get("entry") or "").lower(),
    },
    "lists": {"call": _ls.get_lists, "items": None, "name": None},
    "toc": {"call": _tc.read_toc, "items": "tocs", "name": None},
}


@_op
def list_elements(file_path: str, type: str, filter: dict | None = None) -> dict:
    """Enumerate any collection in one call. type: tables |
    images | charts | equations | bookmarks | sources | sections |
    section_blocks | footnotes | endnotes | fields | reference_fields |
    form_fields | content_controls | template_placeholders | index_entries |
    lists | toc. Returns {type, count, items}; the ids or indices
    returned are the handles the matching set_/delete_/manage_ tools
    take (list then act). Highlights per type: tables reports
    dimensions and the table_index other table tools take; images reports
    display size and the media target; charts reports series; equations
    reads math content; bookmarks excludes internal TOC bookmarks; fields
    covers complex and simple fields with cached results;
    reference_fields inventories Zotero, EndNote, and Mendeley fields and
    flags broken pairs; form_fields and content_controls cover legacy fields
    and SDTs; template_placeholders lists {{name}} and MERGEFIELD keys for
    fill_template and mail_merge (word_document); lists groups list
    paragraphs by numbering instance; toc returns TOC-family fields with
    cached entries (refresh via com_refresh_fields, word_app, then
    re-read). filter={"range": {start, end},
    "name": "substring"} applies where meaningful; inapplicable filters
    refuse loudly. Read-only, file mode; close documents open in Word
    first.
    To locate a string, find_text.
    """
    spec = _ELEMENT_TYPES.get(type)
    if spec is None:
        raise WordMcpError(
            f"unknown type {type!r}; one of: "
            + " | ".join(_ELEMENT_TYPES)
        )
    name_sub: str | None = None
    if filter is not None:
        if not isinstance(filter, dict):
            raise WordMcpError(
                'filter takes {"range": {"start": n, "end": n}, '
                '"name": "substring"}'
            )
        unknown = sorted(set(filter) - {"range", "name"})
        if unknown:
            raise WordMcpError(
                f"unknown filter key(s) {unknown}; filter takes 'range' "
                "and/or 'name'"
            )
        if "range" in filter:
            raise WordMcpError(
                "the range filter is RESERVED in v2.0.0: the enumeration "
                "item shapes carry no consistent paragraph attribution "
                "yet, so no type supports it. Filter client-side for now."
            )
        if "name" in filter:
            if spec["name"] is None:
                supported = sorted(
                    t for t, s in _ELEMENT_TYPES.items()
                    if s["name"] is not None
                )
                raise WordMcpError(
                    f"type {type!r} does not support the name filter; "
                    f"types that do: {supported}"
                )
            name_sub = str(filter["name"])
    raw = spec["call"](DocxPackage(file_path))
    siblings: dict = {}
    if isinstance(raw, dict):
        items = raw.get(spec["items"]) or []
        drop = set(spec.get("drop", ())) | {spec["items"]}
        siblings = {k: v for k, v in raw.items() if k not in drop}
    else:
        items = raw
    if name_sub is not None:
        items = [it for it in items if spec["name"](it, name_sub)]
    return {"type": type, "count": len(items), "items": items, **siblings}


# ------------------------------------------------ 2.12 validation & workflow


def _notes_ok(notes_report: dict) -> bool:
    """validate_notes carries per-kind ok flags (footnotes/endnotes), not a
    top-level one; both must hold."""
    return bool(
        notes_report["footnotes"]["ok"] and notes_report["endnotes"]["ok"]
    )


def _check_core(pkg: DocxPackage, _opts: dict) -> dict:
    """Field markers are counted and balanced in every part that holds
    content (body, headers, footers, footnotes, endnotes, comments), each
    part on its own: a field cannot span parts, so a broken PAGE field in a
    footer is unbalanced there whatever the body holds."""
    notes_report = _nt.validate_notes(pkg)
    parts = ["word/document.xml", *_stories.story_parts(pkg)]
    if pkg.has_part("word/comments.xml"):
        parts.append("word/comments.xml")
    begins = ends = simple = 0
    by_part: dict[str, dict] = {}
    balanced = True
    for part in parts:
        b = e = 0
        for fc in pkg.root(part).iter(qn("w:fldChar")):
            t = fc.get(qn("w:fldCharType"))
            if t == "begin":
                b += 1
            elif t == "end":
                e += 1
        s = sum(1 for _ in pkg.root(part).iter(qn("w:fldSimple")))
        begins, ends, simple = begins + b, ends + e, simple + s
        balanced = balanced and b == e
        if b or e or s:
            by_part[part] = {"begins": b, "ends": e, "simple": s}
    # a paragraph, run or table style the document does not define
    # renders as the default style in Word; core fails on it.
    defined = set()
    if pkg.has_part("word/styles.xml"):
        defined = {s.get(qn("w:styleId"))
                   for s in pkg.root("word/styles.xml").findall(qn("w:style"))}
    dangling: dict[str, list[str]] = {}
    for part in parts:
        for tag in ("w:pStyle", "w:rStyle", "w:tblStyle"):
            for el in pkg.root(part).iter(qn(tag)):
                val = el.get(qn("w:val"))
                if val and val not in defined:
                    dangling.setdefault(val, [])
                    if part not in dangling[val]:
                        dangling[val].append(part)
    # well-formed XML Word nevertheless refuses to open (core.wordrefuses):
    # "package opens" means Word opens it.
    from .core import wordrefuses as _wr

    refused = [{"part": pkg.own_name(part), **found} for part in parts
               for found in _wr.findings(pkg.root(part))]
    return {
        "package_ok": not refused,
        "word_would_refuse": refused,
        "notes": notes_report,
        "undefined_styles": dangling,
        "fields_balanced": balanced,
        "field_begins": begins,
        "field_ends": ends,
        "simple_fields": simple,
        "fields_by_part": by_part,
    }


def _opts_keys(check: str, opts: dict, allowed: set) -> None:
    unknown = sorted(set(opts) - allowed)
    if unknown:
        raise WordMcpError(
            f"options.{check} got unknown key(s) {unknown}; it takes "
            f"{sorted(allowed)}"
        )


def _check_forms(pkg, opts):
    _opts_keys("forms", opts, {"required"})
    return _fm.validate_form_completeness(pkg, required=opts.get("required"))


def _check_defined_terms(pkg, opts):
    _opts_keys("defined_terms", opts, {"definition_patterns"})
    return _dt.check_defined_terms(
        pkg, definition_patterns=opts.get("definition_patterns")
    )


def _check_brand(pkg, opts):
    if not opts:
        raise WordMcpError(
            "checks=['brand'] requires options.brand: the rules dict "
            '(e.g. {"fonts": {"allowed": [...]}, '
            '"colors": {"allowed_hex": [...]}})'
        )
    return _cp.check_brand_compliance(pkg, opts)


def _check_template(pkg, opts):
    if not opts:
        raise WordMcpError(
            "checks=['template'] requires options.template: the rules "
            "dict (page/fonts/line_spacing/headings/page_numbering/"
            "required_headings_in_order keys, the v1 "
            "check_template_compliance ruleset)"
        )
    return _cp.check_template_compliance(pkg, opts)


def _check_image_resolution(pkg, opts):
    _opts_keys("image_resolution", opts, {"min_dpi"})
    return _ac.check_image_resolution(
        pkg, min_dpi=opts.get("min_dpi", 300)
    )


def _check_redaction(pkg, opts):
    targets = opts.get("targets")
    if not targets:
        raise WordMcpError(
            "checks=['redaction'] requires options.redaction.targets: "
            "[{find | pattern...}] to re-scan for"
        )
    _opts_keys("redaction", opts, {"targets", "ignore_case", "whole_word"})
    return _rx.verify_redaction(pkg, targets, ignore_case=opts.get("ignore_case"),
                                whole_word=opts.get("whole_word"))


def _dt_passed(f: dict) -> bool:
    return not (
        f.get("defined_never_used")
        or f.get("used_never_defined")
        or f.get("defined_multiple_times")
        or f.get("first_use_before_definition")
    )


# check -> (runner(pkg, opts) -> findings, passed(findings) -> bool)
_VALIDATE_CHECKS: dict[str, tuple] = {
    "core": (_check_core,
             lambda f: bool(f["fields_balanced"]) and _notes_ok(f["notes"])
             and not f["undefined_styles"] and not f["word_would_refuse"]),
    "captions": (lambda pkg, o: _ig.validate_captions(pkg),
                 lambda f: bool(f["ok"])),
    "chapter_headers": (lambda pkg, o: _ch.validate_chapter_headers(pkg),
                        lambda f: bool(f["ok"])),
    "cross_references": (lambda pkg, o: _ig.validate_cross_references(pkg),
                         lambda f: not f["broken"]),
    "notes": (lambda pkg, o: _nt.validate_notes(pkg), _notes_ok),
    "forms": (_check_forms, lambda f: bool(f["complete"])),
    # An unresolved author means the citation was never checked, so it
    # cannot pass the gate.
    "citation_parity": (lambda pkg, o: _cc.check_citation_parity(pkg),
                        lambda f: not f["missing_references"]
                        and not f["missing_references_unparsed"]),
    "defined_terms": (_check_defined_terms, _dt_passed),
    "brand": (_check_brand, lambda f: bool(f["compliant"])),
    "template": (_check_template, lambda f: bool(f["compliant"])),
    "reference_fields": (
        lambda pkg, o: _rf.check_reference_field_integrity(pkg),
        lambda f: bool(f["ok"]),
    ),
    "image_resolution": (_check_image_resolution,
                         lambda f: bool(f["pass"])),
    "accessibility": (lambda pkg, o: _ac.audit_accessibility(pkg),
                      lambda f: bool(f["summary"]["pass"])),
    "redaction": (_check_redaction, lambda f: bool(f["clean"])),
}


@_op
def validate(
    file_path: str,
    checks: list[str] | None = None,
    options: dict | None = None,
) -> dict:
    """Run read-only correctness checks and return one report. checks (default
    ['core']): core (package opens, notes consistent, field markers
    balanced), captions (tables and images with SEQ captions, mixed
    numbering conventions), chapter_headers (STYLEREF coverage per section),
    cross_references (broken REF/PAGEREF targets, unreferenced bookmarks,
    unverified plain-text references), notes (footnote/endnote integrity and
    orphans), forms (unfilled or missing fields; options.forms.required),
    citation_parity (APA in-text vs reference list, both directions,
    heuristic), defined_terms (legal defined-terms audit, heuristic;
    options.defined_terms.definition_patterns), brand (options.brand ruleset
    with fonts and colors), template (options.template ruleset: margins,
    fonts, spacing, heading order, page numbering), reference_fields
    (Zotero/EndNote/Mendeley/Word field integrity), image_resolution (effective
    print DPI; options.image_resolution.min_dpi, default 300), accessibility
    (headings, alt text, table headers, contrast, title, link text),
    redaction (options.redaction.targets; clean as redact_text's help defines).
    Returns {passed, results: {check: {passed, findings}}}, each check's
    v1 findings shape kept; passed=false means findings, not a failed
    call. Read-only, always: repairs live in
    fix_accessibility, manage_note, and redact_text. Reads the saved file;
    close documents open in Word first.
    """
    wanted: list[str] = []
    for check in (checks if checks is not None else ["core"]):
        if check not in _VALIDATE_CHECKS:
            raise WordMcpError(
                f"unknown check {check!r}; checks: "
                + " | ".join(_VALIDATE_CHECKS)
            )
        if check not in wanted:
            wanted.append(check)
    if not wanted:
        raise WordMcpError("checks must name at least one check")
    opts = options or {}
    if not isinstance(opts, dict):
        raise WordMcpError("options is a dict namespaced per check")
    stray = sorted(set(opts) - set(wanted))
    if stray:
        raise WordMcpError(
            f"options given for check(s) not in this call: {stray}; add "
            "them to checks or drop the options"
        )
    pkg = DocxPackage(file_path)
    results: dict[str, dict] = {}
    for check in wanted:
        run, passed = _VALIDATE_CHECKS[check]
        findings = run(pkg, opts.get(check) or {})
        results[check] = {"passed": bool(passed(findings)),
                          "findings": findings}
    # "passed", not "ok": the envelope's top-level ok means THE CALL
    # SUCCEEDED; a check battery that ran fine but found problems is a
    # successful call (a domain ok:false rode out looking
    # like a failed call with no error object).
    return {
        "passed": all(r["passed"] for r in results.values()),
        "results": results,
    }


@_op
def fix_accessibility(
    file_path: str,
    alt_text_placeholders: bool = False,
    heading_skips: bool = False,
    heading_strategy: str = "promote",
    table_headers: bool = False,
    doc_title: bool = False,
    dry_run: bool = False,
    backup: bool = True,
) -> dict:
    """Repair validate(checks=['accessibility']) findings, one opted-in
    category at a time; all default OFF, none enabled refuses.
    alt_text_placeholders marks images with a labeled placeholder, never an
    invented description; heading_skips repairs skipped levels, refusing
    risky patterns; table_headers flags safe first rows; doc_title fills an
    EMPTY title. dry_run=True only reports. Auto-backup: prev/anchor slots
    in .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    if dry_run:
        return _ac.fix_accessibility(
            DocxPackage(file_path),
            alt_text_placeholders=alt_text_placeholders,
            heading_skips=heading_skips,
            heading_strategy=heading_strategy,
            table_headers=table_headers,
            doc_title=doc_title,
            dry_run=True,
        )
    return _edit(
        file_path,
        lambda pkg: _ac.fix_accessibility(
            pkg,
            alt_text_placeholders=alt_text_placeholders,
            heading_skips=heading_skips,
            heading_strategy=heading_strategy,
            table_headers=table_headers,
            doc_title=doc_title,
            dry_run=False,
        ),
        backup=backup,
    )


@_op
def prepare_for_submission(
    file_path: str,
    accept_revisions: bool = True,
    remove_comments: bool = True,
    scrub_metadata: bool = True,
    keep_title: bool = True,
    backup: bool = True,
) -> dict:
    """Prepare a manuscript for submission in one call: accept all tracked
    changes (every author), delete all comments including the
    comments-family parts, and scrub identifying metadata (author,
    last-modified-by, company; title kept unless keep_title=False). Content
    is never removed: footnotes, fields, and citations all stay; protected
    documents are refused rather than half-cleaned. Auto-backup: prev/anchor
    slots in .ks4w-backups (backup=False skips rotation only); atomic
    validated save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _cu.prepare_for_submission(
            pkg,
            accept_revisions=accept_revisions,
            remove_comments=remove_comments,
            scrub_metadata=scrub_metadata,
            keep_title=keep_title,
        ),
        backup=backup, snapshot_op="prepare_for_submission",
    )


@_op
def assemble_front_matter(
    file_path: str, spec: dict, backup: bool = True
) -> dict:
    """Assemble front matter in one call: the sequence is inserted at the
    START, page breaks separate the pages, one section break lets
    numbering switch (front lowerRoman, body decimal from 1). spec.sections
    kinds: title_page, blank_or_copyright, abstract, toc, list_of_figures,
    list_of_tables; spec.page_numbering overrides. Refuses existing front
    matter unless spec.force is true. Auto-backup:
    prev/anchor slots in .ks4w-backups (backup=False skips rotation only);
    atomic validated save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _fma.assemble_front_matter(pkg, spec),
        backup=backup,
    )


@_op
def get_workflows(task: str | None = None) -> dict:
    """Recommended tool sequences for common multi-step tasks, with a one-line
    why per step. Call with no task to list the available tasks
    ('process-feedback', 'prepare-submission', 'format-citations',
    'build-from-template', 'heavy-editing', 'live-editing', 'comment-partner',
    'migrate-from-v1', 'migrate-from-v2', 'bulk-edit', 'merge-chapters',
    'build-lists-without-heading-styles', 'merge-reference-lists');
    call with task='<name>' for that task's step-by-step sequence and notes.
    Pure guidance: reads nothing, changes nothing.
    """
    out = _wf.get_workflows(task)
    # The cached update line, added when a
    # newer stable release exists. Reads no network and never raises.
    notice = _upd.update_notice()
    if notice and isinstance(out, dict):
        out = {**out, "update": notice}
    return out


# --------------------------------------------------------- the environment
# get_server_info is the family's support-bundle call: the one place a user
# can be asked "paste what this returns" without being asked to redact
# anything first. Every helper below is therefore built to report SHAPE,
# never content: which capability is present, how many roots are allowed,
# which mode decided the surface. No file path, no document name, no
# environment-variable value that could carry a path, no user name.


_WORD_PROGID = "Word.Application"


def _word_registration() -> tuple[str, str]:
    """Is Word.Application registered on this machine?

    Returns (state, detail). state is one of:

      "registered"  the ProgID resolves to a class id, and that class id
                    carries a COM server entry
      "absent"      the machine holds no usable Word.Application
                    registration
      "probe_error" the probe could not answer, so nothing is known

    Registry reads only, through winreg: no COM is initialised, no Word
    is started, no document is opened. Both the 64-bit and the 32-bit
    registry views are consulted, since an Office of either bitness can
    be the registered one.

    The three states are held apart on purpose. An earlier version of
    this probe called a pythoncom attribute that does not exist and let
    one broad handler report the resulting AttributeError as "no Word
    here", which told users with a working Word that they had none. A
    probe that cannot answer must say so.

    A "registered" answer is a registry fact and nothing more. It does
    not promise that a live automation session will start; com_word_status
    is what answers that.
    """
    try:
        import winreg
    except Exception as exc:  # pragma: no cover - winreg ships with Windows
        return "probe_error", type(exc).__name__

    views = [0]
    for name in ("KEY_WOW64_64KEY", "KEY_WOW64_32KEY"):
        flag = getattr(winreg, name, 0)
        if flag and flag not in views:
            views.append(flag)

    clsid = None
    progid_missing = False
    for view in views:
        try:
            with winreg.OpenKey(
                winreg.HKEY_CLASSES_ROOT,
                _WORD_PROGID + r"\CLSID",
                0,
                winreg.KEY_READ | view,
            ) as key:
                value = winreg.QueryValueEx(key, "")[0]
        except FileNotFoundError:
            progid_missing = True
            continue
        except OSError as exc:
            return "probe_error", type(exc).__name__
        except Exception as exc:
            return "probe_error", type(exc).__name__
        if value:
            clsid = value
            break
    if clsid is None:
        if progid_missing:
            return "absent", "no Word.Application entry in either registry view"
        return "probe_error", "the Word.Application entry named no class id"

    # A class id with no server entry is a leftover, not an installation.
    server_missing = False
    for view in views:
        for server_key in ("LocalServer32", "InprocServer32"):
            try:
                with winreg.OpenKey(
                    winreg.HKEY_CLASSES_ROOT,
                    "CLSID\\" + str(clsid) + "\\" + server_key,
                    0,
                    winreg.KEY_READ | view,
                ):
                    return "registered", "class id and COM server entry both present"
            except FileNotFoundError:
                server_missing = True
                continue
            except OSError as exc:
                return "probe_error", type(exc).__name__
            except Exception as exc:
                return "probe_error", type(exc).__name__
    if server_missing:
        return "absent", "the registered class id carries no COM server entry"
    return "probe_error", "the COM server entry could not be read"


def _word_environment() -> dict:
    """Can the Word application tier (the com_/live_ tools) run here?

    Import and registry lookups only. Nothing starts Word, nothing
    attaches to a running Word, and no open-document path is read: that
    is com_word_status' job, and it is the reason this call stays free
    of both COM traffic and anything a user would have to redact.
    """
    if _sys.platform != "win32":
        return {
            "application": "unavailable (not Windows)",
            "pywin32": "unavailable (not Windows)",
            "com_tools": "unavailable",
            "note": (
                "the com_ and live_ tools need Windows with Word "
                "installed; every file-based tool works here"
            ),
        }
    out: dict = {}
    try:
        import pythoncom  # noqa: F401  (presence is the whole test)
    except Exception:
        return {
            "application": "unknown",
            "pywin32": "not installed",
            "com_tools": "unavailable",
            "note": "pywin32 is not installed; the com_ and live_ tools need it",
        }
    out["pywin32"] = "installed"
    state, detail = _word_registration()
    out["registration_probe"] = "registry"
    if state == "registered":
        out["application"] = "installed"
        out["com_tools"] = "available"
        out["note"] = (
            "Word.Application is registered here, which is a registry "
            "fact rather than a live test; com_word_status is what "
            "proves a session starts"
        )
    elif state == "absent":
        out["application"] = "not registered"
        out["com_tools"] = "unavailable"
        out["note"] = (
            "no Word.Application registration found on this machine "
            "(" + detail + ")"
        )
    else:
        out["application"] = "unknown"
        out["com_tools"] = "unknown"
        out["note"] = (
            "the registration probe could not complete (" + detail + "), "
            "so this says nothing either way about whether Word is "
            "installed; the com_ and live_ tools may still work"
        )
    return out


def _update_check_status() -> dict:
    """The update report, without its cache path.

    The on-demand check: it may ask PyPI, at most once every seven days,
    with a two-second timeout (the weekly background check, started after a
    tool call, shares the same cache). Nothing runs at startup, and a check
    that fails or is switched off reports that fact rather than going
    quiet. state is one of: disabled, update_available, current, unknown.
    Never raises.
    """
    try:
        return _upd.status()
    except Exception:
        return {"state": "unknown", "note": _upd.NOTE_UNKNOWN}


def _surface_facts() -> dict:
    """The fixed surface this server lists: tool and op counts, read-only
    mode, and what the launch settings removed."""
    from .surface import copy as _copy

    plan = _runtime.plan()
    settings = plan.settings
    return {
        "tools": len(plan.tools),
        "ops": plan.op_count(),
        "read_only": settings.read_only,
        "forbidden": sorted(set(plan.forbidden_tools) | set(plan.forbidden_ops)),
        "decided_by": _copy.SETTINGS_OWNER,
        "legacy_settings_ignored": list(settings.legacy_set),
        # what the tool list costs a client to load, by
        # Word's own counter (compact JSON of each listed tool / 4, the
        # method of scripts/measure_surface.py and the 2.2.1 figure).
        "approx_active_tokens": _approx_active_tokens(plan),
    }


def _approx_active_tokens(plan) -> int:
    import json as _json

    total = 0
    for tp in plan.tools.values():
        tool = {"name": tp.name, "title": tp.title, "description": tp.description,
                "inputSchema": tp.input_schema, "annotations": tp.annotations}
        total += round(len(_json.dumps(tool, ensure_ascii=False, separators=(",", ":"))) / 4)
    return total


def _installed_build() -> dict:
    """Which bundle this server came out of, read from the environment
    stamp the installer wrote. Three nulls on a Community install."""
    try:
        return _upd.installed_build()
    except Exception:
        return {"bundle_version": None, "release_id": None, "channel": None}



def _os_line() -> str:
    """The operating system, for get_server_info, WITHOUT asking WMI.

    platform.platform() on Windows reaches platform._wmi_query (Python 3.12+:
    win32_ver and the machine lookup), and on this machine one such query sat
    in _wmi.exec_query for 11 minutes. uname is cached only on success, so
    every retry repeated the stuck query. On Windows the line is built from
    sys.getwindowsversion() and the process environment, which answer
    instantly; elsewhere platform.platform() uses os.uname and is kept."""
    if _sys.platform == "win32":
        v = _sys.getwindowsversion()
        import os as _os

        arch = _os.environ.get("PROCESSOR_ARCHITEW6432") or _os.environ.get(
            "PROCESSOR_ARCHITECTURE") or "unknown"
        return f"Windows-{v.major}.{v.minor}.{v.build}-{arch}"
    return _platform.platform()

@_op
def get_server_info(include_licensee: bool = False) -> dict:
    """Report build, edition, license status, tool surface,
    Word availability, sandbox shape, host and update state. No document is
    needed; no Word instance starts. Business receipts are verified offline.
    Default output omits licensee identity and local paths. Set
    include_licensee=true only to explicitly disclose the licensed company.
    Community update checks run at most once a week and can be disabled.
    """
    _pol = _license_policy.active()
    out = {
        "name": _pol.product_id,
        "product": "KitchenSink4Word",
        "package": _pol.product_id,
        "edition": _pol.edition_id,
        "licensing": _pol.describe_license(redacted=not include_licensee),
        "homepage": "https://community.kitchensink4.ai/word/",
        "family": ["kitchensink4xl", "kitchensink4ppt", "kitchensink4web"],
        "version": _pol.distribution_version,
        "channel": getattr(_pol, "channel", None),
        "release_date": getattr(_pol, "release_date", None),
        "chain_version": getattr(_pol, "chain_version", None),
        "trust_list_version": getattr(_pol, "trust_list_version", None),
        "root_key_ids": getattr(_pol, "root_key_ids", []),
        "core_version": __version__,
        "surface": _surface_facts(),
        "word": _word_environment(),
        "sandbox": {
            "active": _sandbox.active(),
            "allowed_roots": _sandbox.root_count(),
        },
        "os": _os_line(),
        "python": _sys.version.split()[0],
        "update_check": _update_check_status(),
    }
    build = _installed_build()
    out["bundle_version"] = build["bundle_version"]
    out["release_id"] = build["release_id"]
    out["channel"] = out["channel"] or build["channel"]
    notice = _upd.update_notice()
    if notice:
        out["update"] = notice
    return out


# ============================================ 2.4 text and paragraph writing


def _outline_based_headings(pkg: DocxPackage) -> bool:
    """The outline-based-template rule: the document has headings and EVERY one is
    outlineLvl-based (no Heading styles in play)."""
    heads = _rd.get_outline(pkg)
    return bool(heads) and all(
        h.get("detected_via") == "outline_level" for h in heads
    )


def _quoted(text: str, *, end: bool, limit: int = 40) -> str:
    """A paragraph's last (end=True) or first words, for a result to quote."""
    text = " ".join(text.split())
    if len(text) <= limit:
        return text
    if end:
        part = text[-limit:]
        if text[-limit - 1] != " " and " " in part:
            part = part.split(" ", 1)[1]  # start at a whole word
        return "..." + part.lstrip()
    part = text[:limit]
    if text[limit] != " " and " " in part:
        part = part.rsplit(" ", 1)[0]  # end at a whole word
    return part.rstrip() + "..."


def _inserted_where(n: int, *, after: int | None, before: int | None,
                    first_at_end: int | None, texts: list[str] | None = None,
                    resolved=None) -> dict:
    """Where insert_paragraphs put its paragraphs, in words a model can
    repeat to the user, plus a note when a search location matched words in
    the middle of a paragraph: the new paragraph goes after (or before) that
    whole paragraph, never beside the matched words. texts are the body
    paragraph texts before the insert, for quoting the neighbour."""
    word = "paragraph" if n == 1 else "paragraphs"

    def span(first: int) -> str:
        return str(first) if n == 1 else f"{first}-{first + n - 1}"

    def text_of(i: int) -> str:
        return texts[i] if texts is not None and 0 <= i < len(texts) else ""

    if after is not None:
        where = f"new {word} {span(after + 1)}, after paragraph {after}"
        if text_of(after).strip():
            where += f' (which ends "{_quoted(text_of(after), end=True)}")'
    elif before is not None:
        if text_of(before).strip():
            where = (f'new {word} {span(before)}, before the paragraph that starts '
                     f'"{_quoted(text_of(before), end=False)}" (now paragraph {before + n})')
        else:
            where = (f"new {word} {span(before)}, before what was paragraph {before} "
                     f"(now paragraph {before + n})")
    else:
        where = f"new {word} {span(first_at_end)}, at the end of the document"
    out = {"where": where}
    r = resolved
    if r is None or getattr(r, "selector", None) != "search" or r.char_start is None:
        return out
    text = text_of(r.paragraph_index)
    if after is not None and text[r.char_end:].strip():
        out["note"] = (
            f"the search text is in the middle of paragraph {after}, so the new {word} "
            f"went after that whole paragraph, not right after the search text. To add "
            "words right after it inside the same paragraph, use search_and_replace.")
    elif before is not None and text[:r.char_start].strip():
        out["note"] = (
            f"the search text is in the middle of paragraph {before}, so the new {word} "
            f"went before that whole paragraph, not right before the search text. To add "
            "words right before it inside the same paragraph, use search_and_replace.")
    return out


@_op
def insert_paragraphs(
    file_path: str,
    paragraphs: list[dict],
    location: dict | None = None,
    inherit_format: bool = False,
    copy_format_from: int | None = None,
    track: bool | None = None,
    author: Author = None,
    backup: bool = True,
    live: Live = "auto",
) -> dict:
    """Insert paragraphs (items {text, style?, formatting?, heading_level?,
    paragraph_format?}) at a location object (omitted = document end).
    Each item is a new paragraph (search_and_replace adds words inside
    one). heading_level 1-9 makes it a heading. paragraph_format takes set_paragraph_format keys; it and
    inherit_format/copy_format_from (clone neighbor formatting) are file
    mode only. track records insertions by author. Open documents edit
    live; a stale text-selector target refuses: save in Word, retry.
    """
    from .com import live_ops as _lo

    # an item key this op does not know (a misspelled "formating")
    # used to be ignored on both routes, so nothing was applied and the call
    # answered ok. It refuses, naming the nearest key.
    import difflib

    item_keys = ("text", "style", "formatting", "heading_level", "paragraph_format")
    for pos, item in enumerate(paragraphs):
        if not isinstance(item, dict):
            continue
        for key in sorted(set(item) - set(item_keys)):
            near = difflib.get_close_matches(key, item_keys, n=1, cutoff=0.6)
            raise WordMcpError(
                f"paragraphs[{pos}] has an unknown key {key!r}"
                + (f"; did you mean {near[0]!r}?" if near else "")
                + f" Each item takes {', '.join(item_keys)}.")
        if isinstance(item.get("formatting"), dict):
            _tx._check_keys(item["formatting"], _tx._CHAR_FMT_KEYS, "character-formatting")
    heading_items: list[tuple[int, int]] = []
    cleaned: list = []
    for pos, item in enumerate(paragraphs):
        if isinstance(item, dict) and "heading_level" in item:
            level = item["heading_level"]
            if "style" in item:
                raise WordMcpError(
                    "heading_level and style on the same item are "
                    "mutually exclusive: heading_level PICKS the style"
                )
            if isinstance(level, bool) or not isinstance(level, int) \
                    or not 1 <= level <= 9:
                raise WordMcpError("heading_level must be an int 1-9")
            heading_items.append((pos, level))
            cleaned.append(
                {k: v for k, v in item.items() if k != "heading_level"}
            )
        else:
            cleaned.append(item)

    resolved_at: list = []  # the resolved location, for the result's where

    def _positioning(pkg_or_none, resolver, loc=None):
        after_index = before_index = None
        at_end = False
        if loc is None:
            at_end = True
        else:
            r = resolver(loc)
            resolved_at[:] = [r]
            if r.position == "end":
                at_end = True
            elif r.position == "after":
                after_index = r.paragraph_index
            elif r.position in ("before", "start"):
                before_index = r.paragraph_index
            else:
                raise WordMcpError(
                    "position 'replace' is not an insertion; use "
                    "set_paragraph_text"
                )
        return after_index, before_index, at_end

    def _file_call() -> dict:
        def _insert(pkg, loc, story_kind) -> dict:
            after_index, before_index, at_end = _positioning(
                pkg, lambda _l: resolve_location(pkg, loc), loc
            )
            items = list(cleaned)
            if story_kind is not None:
                # header/footer paragraphs carry Word's Header/Footer
                # style unless the item names one (or is a heading).
                hf_style = _stories.part_style(pkg, story_kind)
                headed = {p for p, _l in heading_items}
                if hf_style:
                    items = [
                        {**it, "style": hf_style}
                        if isinstance(it, dict) and "style" not in it
                        and pos not in headed else it
                        for pos, it in enumerate(items)
                    ]
            outline_mode = bool(heading_items) and _outline_based_headings(pkg)
            if heading_items and not outline_mode:
                for pos, level in heading_items:
                    item = dict(items[pos])
                    item["style"] = _tx.ensure_heading_style(pkg, level)
                    items[pos] = item
            paras_before = len(pkg.body().findall(qn("w:p")))
            at_end_of_body = loc is None and story_kind is None
            texts_before = (_snapshot_para_texts(pkg)
                            if story_kind is None and not at_end_of_body else None)
            res = _tx.insert_paragraphs(
                pkg, items,
                after_index=after_index, before_index=before_index,
                at_end=at_end, inherit_format=inherit_format,
                copy_format_from=copy_format_from, track=track,
                author=author,
            )
            if heading_items and outline_mode:
                if at_end:
                    first = paras_before
                elif after_index is not None:
                    first = after_index + 1
                else:
                    first = before_index
                for pos, level in heading_items:
                    _tx.set_paragraph_format(
                        pkg, [first + pos], {"outline_level": level - 1}
                    )
                res["outline_levels_set"] = len(heading_items)
            if at_end_of_body:
                # No location: say where the text went (an agent that sent
                # none believed it had filled a template's placeholders).
                res["where"] = (f"added at the end, after paragraph {paras_before - 1}"
                                if paras_before else "added to the empty document")
            elif story_kind is None:
                # Every insert says where its paragraphs went, quoting the
                # neighbour, so the answer to the user can be exact.
                res.update(_inserted_where(
                    len(items), after=after_index, before=before_index,
                    first_at_end=len(texts_before or []), texts=texts_before,
                    resolved=resolved_at[0] if resolved_at else None))
            return res

        return _edit(file_path, lambda pkg: _story_edit(pkg, location, _insert),
                     backup=backup)

    def _live_call() -> dict:
        if _stories.split_location(location)[0] is not None:
            raise WordMcpError(
                "header and footer locations are file mode only and this "
                "document is open in Word: save and close it "
                "(word_app com_save_document with close=true), then retry"
            )
        if inherit_format or copy_format_from is not None:
            raise WordMcpError(
                "inherit_format/copy_format_from are file-mode features and "
                "this document is open in Word: close it in Word and retry, "
                "or insert without format cloning"
            )
        if any(item.get("paragraph_format") for item in cleaned
               if isinstance(item, dict)):
            # A silent no-op is not something this family ships: the live
            # insertion path writes text and a style, and has no route to a
            # per-item pPr.
            raise WordMcpError(
                "per-item paragraph_format is a file-mode feature and this "
                "document is open in Word: close it in Word and retry, or "
                "insert first and follow with set_paragraph_format, which "
                "has a live route"
            )
        verify = None
        if location is None:
            after_index, before_index, at_end = None, None, True
        else:
            r, verify = _resolve_for_live_verified(file_path, location)
            after_index, before_index, at_end = _positioning(
                None, lambda loc: r, location
            )
        items = list(cleaned)
        if heading_items:
            # live headings: built-in Heading styles by numeric constant
            # (locale-safe), or direct outline levels on outline-based
            # documents, matching the file path's mode detection
            outline_mode = _outline_based_headings(
                _disk_snapshot_pkg(file_path)
            )
            key = "outline_heading" if outline_mode else "heading_level"
            for pos, level in heading_items:
                item = dict(items[pos])
                item[key] = level
                items[pos] = item
        res = _lo.insert_paragraphs(
            file_path, items,
            after_index=after_index, before_index=before_index,
            at_end=at_end, track=track, author=_authorship.for_live(author),
            verify_text=verify,
        )
        if location is None and isinstance(res, dict):
            res.setdefault("where", "added at the end of the document")
        elif isinstance(res, dict) and "where" not in res and not at_end:
            # Which paragraph, and a warning about a mid-paragraph search
            # hit. The quote comes from the text the live edit verified the
            # target against (text selectors only); a paragraph number
            # quotes nothing, since Word may hold unsaved text.
            texts = None
            if verify is not None:
                texts = [""] * (r.paragraph_index + 1)
                texts[r.paragraph_index] = verify
            res.update(_inserted_where(len(items), after=after_index, before=before_index,
                                       first_at_end=None, texts=texts, resolved=r))
        return res

    return _route_live(live, _file_call, _live_call, backup=backup)


@_op
def delete_paragraphs(
    file_path: str,
    start: int | None = None,
    end: int | None = None,
    range: dict | None = None,
    track: bool | None = None,
    author: Author = None,
    expect_start: str | None = None,
    expect_end: str | None = None,
    backup: bool = True,
    live: Live = "auto",
) -> dict:
    """Delete body paragraphs by 0-based inclusive index (start, end; end
    defaults to start) or by range={start, end} location objects. Refuses
    ranges cutting a field or a section break; deleting every paragraph
    leaves one empty one behind. track records tracked deletions.
    expect_start/expect_end delete nothing unless that index still holds
    the given text. Auto-backup in file mode (backup=False skips
    rotation). Open documents edit live (serialized), unsaved until
    saved. For batches, use apply_edits.
    """
    from .com import live_ops as _lo

    if (start is None) == (range is None):
        raise WordMcpError(
            "give exactly one addressing form: start (with optional end) "
            "or range={start, end}"
        )
    if range is not None and end is not None:
        raise WordMcpError("end goes with start, not with range")

    def _file_call() -> dict:
        def _do(pkg: DocxPackage) -> dict:
            if range is not None:
                s, e = _expand_range(pkg, range)
            else:
                s, e = start, end
            return _tx.delete_paragraphs(pkg, s, e, track=track,
                                         author=author,
                                         expect_start=expect_start,
                                         expect_end=expect_end)

        return _edit(file_path, _do, backup=backup)

    def _live_call() -> dict:
        vs = ve = None
        if range is not None:
            rr, vs, ve = _expand_range_verified(
                _disk_snapshot_pkg(file_path), range
            )
            s, e = rr.start_index, rr.end_index
        else:
            s, e = start, end
        return _lo.delete_paragraphs(file_path, s, e, track=track,
                                     author=_authorship.for_live(author),
                                     verify_start_text=vs,
                                     verify_end_text=ve,
                                     expect_start=expect_start,
                                     expect_end=expect_end)

    return _route_live(live, _file_call, _live_call, backup=backup)


@_op
def set_paragraph_text(
    file_path: str,
    location: dict,
    new_text: str,
    expect: str | None = None,
    backup: bool = True,
    live: Live = "auto",
) -> dict:
    """Replace one paragraph's full text, keeping style and base formatting;
    address it with a location object ({paragraph: N}, {search: ...},
    {outline: ...}). Indices shift after edits, so pass expect (a substring
    the target must contain) to refuse instead of hitting the wrong
    paragraph; verify the returned replaced_text. Auto-backup in file
    mode (backup=False skips rotation); atomic validated save. Edits go
    live on open documents (serialized); tracked-revision paragraphs
    refuse live. For batches, use apply_edits.
    """
    from .com import live_ops as _lo

    def _file_call() -> dict:
        def _do(pkg: DocxPackage) -> dict:
            idx = resolve_location(pkg, location).paragraph_index
            return _tx.replace_paragraph_text(pkg, idx, new_text,
                                              expect=expect)

        return _edit(file_path, _do, backup=backup)

    def _live_call() -> dict:
        r, verify = _resolve_for_live_verified(file_path, location)
        return _lo.replace_paragraph_text(file_path, r.paragraph_index,
                                          new_text, expect=expect,
                                          verify_text=verify)

    return _route_live(live, _file_call, _live_call, backup=backup)


@_op
def search_and_replace(
    file_path: str,
    replacements: list[dict],
    scope: str = "body",
    preview: bool = False,
    find_formatting: dict | None = None,
    max_replacements: int | None = None,
    track: bool | None = None,
    author: Author = None,
    backup: bool = True,
    live: Live = "auto",
) -> dict:
    """Batch find/replace, safe across Word's fragmented runs. Each item:
    {find, replace, regex?}; scope: body | footnotes | headers | all.
    preview=true dry-runs the same engine without touching the file:
    per-item counts, each match with paragraph index and before/after
    context, the grand total, and the refusals a real run would hit; rerun
    with max_replacements set to the previewed total so drift aborts.
    find_formatting={bold, italic, font,
    size_pt, color, highlight, style, ...} restricts replacement to text
    carrying that effective formatting (file mode only, no regex; an item
    without find replaces each entire matching stretch, keeping its
    formatting). max_replacements aborts, changing nothing, when total
    matches would exceed it. track records each replacement as a tracked
    change by author, marking only the changed words; tracked_changes
    says where each change is. To add words inside a paragraph, find the
    words just before the spot and replace them with the same words plus
    the new ones. set_paragraph_text rewrites a whole paragraph. Live
    edits are one Ctrl+Z step, unsaved until the user saves; the live
    result adds live:true and skip counters, and literal finds beyond
    Word's ~255-char limit work. Auto-backup in file mode (backup=False
    skips rotation); atomic validated save. Tracked replaces never
    re-match their own markup. For anchor-scoped edits, use apply_edits.
    """
    from .com import live_ops as _lo

    if preview:
        if find_formatting is not None:
            raise WordMcpError(
                "preview has no formatting criteria yet (the preview "
                "engine mirrors the plain replace path); run "
                "find_text(formatting=...) to scout instead"
            )
        return _pv.preview_replace(
            DocxPackage(file_path), replacements, scope=scope
        )
    if find_formatting is not None:
        if any(
            isinstance(item, dict) and item.get("regex")
            for item in replacements
        ):
            raise WordMcpError(
                "regex is not supported with find_formatting "
                "(v1 replace_formatted parity)"
            )
        if live == "force":
            raise WordMcpError(
                "find_formatting mode is file-mode only; close the "
                "document in Word first"
            )

        def _do(pkg: DocxPackage) -> dict:
            replaced: dict[str, int] = {}
            total = 0
            for i, item in enumerate(replacements):
                if not isinstance(item, dict) or "replace" not in item:
                    raise WordMcpError(
                        "each replacements item needs 'replace' (and "
                        "'find' unless replacing whole formatted stretches)"
                    )
                r = _sf.replace_formatted(
                    pkg,
                    formatting=find_formatting,
                    replace=item["replace"],
                    find=item.get("find"),
                    scope=scope,
                    max_replacements=max_replacements,
                    track=bool(track),
                    author=author,
                )
                item_total = r.get("total", 0)
                total += item_total
                key = item.get("find") or f"(formatted stretch {i})"
                replaced[key] = item_total
            out = {
                "replaced": replaced,
                "total": total,
                "find_formatting": find_formatting,
            }
            if track:
                out["tracked_as"] = _authorship.for_file(author)
                out["author_source"] = _authorship.source_of(author)
            return out

        return _edit(file_path, _do, backup=backup)
    return _route_live(
        live,
        lambda: _edit(
            file_path,
            lambda pkg: _tx.search_and_replace(
                pkg,
                replacements,
                scope=scope,
                max_replacements=max_replacements,
                track=track,
                author=author,
            ),
            backup=backup,
        ),
        lambda: _lo.search_and_replace(
            file_path, replacements, scope, max_replacements, track,
            _authorship.for_live(author)
        ),
        backup=backup,
    )


@_op
def get_document_view(
    file_path: str,
    scope: dict | None = None,
    detail: str = "text",
    include: dict | None = None,
    stamp_anchors: bool = False,
) -> dict:
    """Read the document as an anchored markdown projection, the low-token
    alternative to get_text for orientation and bulk editing. One block
    per paragraph, prefixed [hex] with a stable anchor id (from
    w14:paraId, which survives edits elsewhere in the document); headings
    carry # prefixes, tables render as pipe tables under [t:hex] with
    cells addressed t:hex:rNcN (1-based). Anchors work in every location
    object ({"anchor": "hex"}) and in apply_edits ops. scope:
    {"outline": "3.2"} for one heading's section, or {"paragraphs":
    {"start": N, "end": M}} (end exclusive); omit for the whole document.
    detail: "structure" (headings and counts only), "text" (default),
    "full" (adds {++ins++}/{--del--} revision markers and [cN] comment
    refs with an author legend). include: {"tables": false} to skip
    tables, {"notes": "inline"} to append footnote/endnote text.
    Documents without paraIds get VOLATILE anchors (flagged in the
    header) that change with any edit; word_edit stamp_anchors writes real
    paraIds so anchors become durable. This read never modifies the file.
    SIZE GUARD: over about 30,000 tokens a whole-document view returns
    the outline only (too_large: true) with section sizes; past 300
    headings, the top level and the count cut. Scope to read
    the text. A document open in Word is read from its last saved state.
    To locate a string, use find_text; to enumerate collections, use
    list_elements.
    """
    from .core.errors import DocumentLocked

    if stamp_anchors:
        probe = None
        try:
            probe = DocxPackage(file_path)
        except DocumentLocked:
            raise WordMcpError(
                "stamp_anchors is a mutation and needs the file closed in "
                "Word; close it and retry, or view without stamping"
            ) from None
        needs = any(
            p.get(qn("w14:paraId")) is None
            for p in probe.root().iter(qn("w:p"))
        )
        del probe
        if needs:
            def _do(pkg: DocxPackage) -> dict:
                res = _view.stamp_anchors(pkg)
                out = _view.get_document_view(
                    pkg, scope=scope, detail=detail, include=include
                )
                out["stamped"] = res["stamped"]
                return out

            return _edit(file_path, _do)
        # everything already stamped: fall through to the pure read
    try:
        return _view.get_document_view(
            DocxPackage(file_path), scope=scope, detail=detail,
            include=include,
        )
    except DocumentLocked:
        out = _view.get_document_view(
            _disk_snapshot_pkg(file_path), scope=scope, detail=detail,
            include=include,
        )
        out["live"] = True
        import sys as _sys

        bridge = _sys.modules.get("word_mcp.com.bridge")
        holder = bridge._server_holder(file_path) if bridge is not None else None
        if holder:
            out.pop("live", None)
            out["note"] = (f"the file is held by {holder}; this view reflects the last "
                           "SAVED state")
        else:
            out["note"] = (
                "document open in Word: this view reflects the last SAVED "
                "state; unsaved changes are not shown"
            )
        return out


@_op
def apply_edits(
    file_path: str,
    edits: list[dict],
    atomic: bool = True,
    backup: bool = True,
    live: Live = "auto",
) -> dict:
    """Apply a batch of anchor-addressed edits in one call: one lock,
    backup, and validated save. Anchors come from get_document_view.
    Ops (each edit has "op"): replace {anchor, find, text, occurrence?}
    (omitted = every match); set_text {anchor, text};
    insert {location, markdown} (headings, paragraphs, lists and pipe
    tables become real structures); delete {anchor or anchors};
    move {anchor or anchors, location, allow_cross_section?} (verbatim,
    file mode only; refuses a paragraph holding a section break, and a
    landing in another section unless allowed); set_style
    {anchor, style}; format {anchor, formatting, find?, occurrence?} (no
    find = whole paragraph, mark included; find alone = every match);
    set_paragraph_format {anchor,
    format};
    set_cell {anchor: "t:hex:rNcN", text}. The whole batch validates BEFORE
    anything mutates, against BATCH-START text; one stale anchor refuses it
    all (STALE_ANCHOR lists the failed ops). changed carries per-op results
    and fresh anchors. Ops run in order; keep deletes last. File mode
    applies edits directly (auto-backup, atomic validated save) and makes
    no tracked changes: for tracked edits use search_and_replace,
    insert_paragraphs or delete_paragraphs with track=true. On a document
    open in Word the batch is ONE undo step, rolled back on failure, and
    Word records it as tracked changes when Track Changes is on; markdown lists/tables and move are file mode only.
    """
    if atomic is not True:
        raise WordMcpError(
            "only atomic=true is supported: the whole batch applies in "
            "one save or nothing does. Split into separate apply_edits "
            "calls for independent failure domains."
        )

    def _file_call() -> dict:
        return _edit(
            file_path,
            lambda pkg: _batch.apply_edits(pkg, edits, atomic=atomic),
            backup=backup,
        )

    def _live_call() -> dict:
        from .com import live_batch as _lb

        snap = _disk_snapshot_pkg(file_path)
        plans = _batch.validate_edits(snap, edits)
        snap_texts = _snapshot_para_texts(snap)
        return _lb.apply_edits_live(
            file_path, edits, plans, len(snap_texts), snap_texts
        )

    return _route_live(live, _file_call, _live_call, backup=backup)


@_op
def format_text(
    file_path: str,
    formatting: dict | None = None,
    case: str | None = None,
    range: dict | None = None,
    find: str | None = None,
    occurrence: int | Literal["all"] | None = None,
    backup: bool = True,
    live: Live = "auto",
) -> dict:
    """Apply character formatting or change case. formatting: bold, italic,
    underline, strike, font, size_pt, color, highlight and more (a wrong
    key lists all). case: upper|lower|title|sentence. Target:
    range={start,end}, find or both; one of formatting or case per call.
    find formats that SUBSTRING (the run splits at it); several matches
    refuse unless occurrence is a number or 'all'. A range without find
    takes whole paragraphs, mark included. Auto-backup; atomic save.
    Formatting is live-capable; case is file mode only.
    """
    from .com import live_ops as _lo

    if (formatting is None) == (case is None):
        raise WordMcpError(
            "give exactly one of formatting or case (make two calls for "
            "both)"
        )
    if range is None and find is None:
        raise WordMcpError("give a target: range={start, end}, find, or both")
    if formatting is not None and not formatting:
        # an empty formatting split the run, wrote the
        # file and rotated a backup, reporting 'formatted'.
        raise WordMcpError(
            "formatting is empty, so there is nothing to change; name at least one "
            "key (bold, italic, underline, font, size_pt, color, ...). Nothing was changed.")

    if case is not None:
        if occurrence is not None:
            raise WordMcpError(
                "occurrence applies to formatting mode only; case mode "
                "changes every occurrence of find"
            )
        if live == "force":
            raise WordMcpError(
                "case mode is file-mode only; close the document in Word "
                "first"
            )

        def _do(pkg: DocxPackage) -> dict:
            import builtins

            indices = None
            if range is not None:
                s, e = _expand_range(pkg, range)
                indices = list(builtins.range(s, e + 1))
            return _tx.change_case(pkg, case, indices=indices, find=find)

        return _edit(file_path, _do, backup=backup)

    occ = occurrence  # None refuses an ambiguous find; 'all' takes every match

    def _single_index(resolver) -> int | None:
        if range is None:
            return None
        s, e = resolver()
        if s != e:
            raise WordMcpError(
                "a multi-paragraph range formats whole paragraphs, so it "
                "cannot be combined with find; drop find, or make one call "
                "per paragraph"
                if find is not None
                else "multi-paragraph formatting is file-mode only; close "
                "the document in Word, or make one call per paragraph"
            )
        return s

    def _file_call() -> dict:
        import builtins

        def _do(pkg: DocxPackage) -> dict:
            if range is not None and find is None:
                # whole paragraphs by index, paragraph mark included
                s, e = _expand_range(pkg, range)
                return _tx.format_paragraphs(
                    pkg, list(builtins.range(s, e + 1)), formatting
                )
            idx = _single_index(lambda: _expand_range(pkg, range))
            return _tx.format_text(
                pkg, paragraph_index=idx, find=find, occurrence=occ,
                formatting=formatting,
            )

        return _edit(file_path, _do, backup=backup)

    def _live_call() -> dict:
        idx = None
        verify = None
        if range is not None:
            rr, verify, _ve = _expand_range_verified(
                _disk_snapshot_pkg(file_path), range
            )
            if rr.start_index != rr.end_index:
                raise WordMcpError(
                    "multi-paragraph formatting is file-mode only; close "
                    "the document in Word, or make one call per paragraph"
                )
            idx = rr.start_index
        if find is not None and occ in (None, "all"):
            # The ambiguity rule and 'all' judged on the saved state, the
            # way live text locations resolve (each occurrence is then
            # re-found by Word itself).
            snap = _disk_snapshot_pkg(file_path)
            if idx is None:
                n = len(_tx.text_matches(snap, find))
            else:
                n = _rd.paragraph_text(_tx._body_paragraph(snap, idx)).count(find)
            if occ is None:
                if n > 1:
                    raise _tx.ambiguous_text(find, _tx.text_matches(snap, find))
                occ_list = [1]
            else:
                occ_list = list(range(n, 0, -1)) or [1]
            result = None
            for o in occ_list:
                result = _lo.format_text(
                    file_path, formatting, paragraph_index=idx, find=find,
                    occurrence=o, verify_text=verify,
                )
            if occ == "all" and isinstance(result, dict):
                result["count"] = len(occ_list)
            return result
        return _lo.format_text(
            file_path, formatting, paragraph_index=idx, find=find,
            occurrence=occ if occ is not None else 1, verify_text=verify,
        )

    return _route_live(live, _file_call, _live_call, backup=backup)


@_op
def set_paragraph_format(
    file_path: str, indices: list[int] | None = None,
    formatting: dict | None = None, start: int | None = None,
    end: int | None = None, backup: bool = True, live: Live = "auto",
) -> dict:
    """Set paragraph formatting on a batch: indices (0-based list) OR
    start/end (inclusive range), exactly one form. Keys: alignment,
    space_before_pt, space_after_pt, line_spacing, indent_left_pt,
    indent_right_pt, first_line_indent_pt, keep_with_next, outline_level.
    outline_level (0-8; null removes) never changes the look; it is off
    by one from heading_level 1-9. Auto-backup; atomic validated save.
    Open documents edited live (serialized; shading/borders/tab_stops
    refused live). For batches, use apply_edits.
    """
    from .com import live_ops as _lo

    if formatting is None:
        raise WordMcpError("formatting is required")
    if (indices is None) == (start is None):
        raise WordMcpError(
            "give exactly one addressing form: indices=[...] or start "
            "(with optional end)"
        )
    if indices is not None and end is not None:
        raise WordMcpError("end goes with start, not with indices")
    if indices is None:
        e = start if end is None else end
        if (
            isinstance(start, bool) or not isinstance(start, int)
            or isinstance(e, bool) or not isinstance(e, int) or e < start
        ):
            raise WordMcpError(
                "start/end must be integers with end >= start "
                f"(got start={start!r}, end={end!r})"
            )
        indices = list(range(start, e + 1))
    _tx.validate_paragraph_numeric(formatting)
    idx = indices
    return _route_live(
        live,
        lambda: _edit(
            file_path,
            lambda pkg: _tx.set_paragraph_format(pkg, idx, formatting),
            backup=backup,
        ),
        lambda: _lo.set_paragraph_format(file_path, idx, formatting),
    )


@_op
def apply_style(
    file_path: str,
    style: str,
    range: dict | None = None,
    target: dict | None = None,
    backup: bool = True,
) -> dict:
    """Apply a named style. range={start,end} (locations or bare indices)
    applies a paragraph style to those paragraphs, changing their full look
    (Heading1-9 auto-created); target={search:{text, occurrence?}} applies
    a character style to the matched text instead. For an outline level without visual change use
    set_paragraph_format. Auto-backup (backup=False skips rotation);
    atomic validated save. Refuses documents open in Word. For batches,
    use apply_edits.
    Defining new named styles lives in word_format.
    """
    if (range is None) == (target is None):
        raise WordMcpError(
            "give exactly one of range (paragraph style) or target "
            "(character style on matched text)"
        )
    if range is not None:
        def _do(pkg: DocxPackage) -> dict:
            s, e = _expand_range(pkg, range)
            import builtins
            return _tx.apply_style(pkg, list(builtins.range(s, e + 1)), style)

        return _edit(file_path, _do, backup=backup)
    if not isinstance(target, dict) or set(target) != {"search"}:
        raise WordMcpError(
            'target takes {"search": {"text": ..., "occurrence"?: n}}'
        )
    search = target["search"]
    if not isinstance(search, dict) or "text" not in search:
        raise WordMcpError(
            'target.search requires text, like {"search": {"text": "bold '
            'me", "occurrence": 1}}'
        )
    unknown = sorted(set(search) - {"text", "occurrence"})
    if unknown:
        raise WordMcpError(
            f"target.search got unknown key(s) {unknown}; it takes text "
            "plus optional occurrence"
        )
    return _edit(
        file_path,
        lambda pkg: _sx.apply_character_style(
            pkg, find=search["text"], style=style,
            occurrence=search.get("occurrence", 1),
        ),
        backup=backup,
    )


@_op
def define_style(
    file_path: str,
    style_id: str,
    name: str | None = None,
    style_type: str = "paragraph",
    based_on: str | None = None,
    next_style: str | None = None,
    character_formatting: dict | None = None,
    paragraph_formatting: dict | None = None,
    backup: bool = True,
) -> dict:
    """Create a custom style (paragraph or character; name required), or
    update one in place (name optional): addressed properties are replaced,
    the rest (w:default, rsid, other formatting) kept. based_on omitted means
    "Normal" on create and "leave the parent alone" on update; "" clears
    it. character_formatting takes the
    format_text keys, paragraph_formatting the set_paragraph_format keys;
    get_styles returns this shape, so cloning is one read plus one
    define. Auto-backup; atomic validated save.
    """
    return _edit(
        file_path,
        lambda pkg: _sx.define_style(
            pkg, style_id=style_id, name=name, style_type=style_type,
            based_on=based_on, next_style=next_style,
            character_formatting=character_formatting,
            paragraph_formatting=paragraph_formatting,
        ),
        backup=backup,
    )


# ================================================================ 2.8 tables


@_op
def create_table(
    file_path: str,
    data: list[list[str]],
    location: dict | None = None,
    header_row: bool = True,
    width_pt: Points | None = None,
    backup: bool = True,
) -> dict:
    """Create a table from 2D string data with single-line borders and a bold
    repeating header row (header_row=False for none). location is the
    standard location object; omit it to append at the end; position
    'after' only. Shading, column widths and repeat-header on an EXISTING
    table: format_cells and set_table_properties (word_structure). From a
    CSV or JSON file: import_table (word_structure). Auto-backup:
    prev/anchor slots in .ks4w-backups (backup=False skips rotation
    only); atomic save. Refuses documents open in Word.
    """

    def _insert(pkg, location, _story_kind) -> dict:
        if location is None:
            return _tb.create_table(
                pkg, data, at_end=True, header_row=header_row,
                width_pt=width_pt,
            )
        loc = resolve_location(pkg, location)
        if loc.position == "end":
            return _tb.create_table(
                pkg, data, at_end=True, header_row=header_row,
                width_pt=width_pt,
            )
        if loc.position != "after":
            raise WordMcpError(
                "create_table supports position 'after' (default) or "
                f"'end'; got {loc.position!r}. Address the paragraph the "
                "table should follow."
            )
        return _tb.create_table(
            pkg, data, after_index=loc.paragraph_index,
            header_row=header_row, width_pt=width_pt,
        )

    return _edit(file_path, lambda pkg: _story_edit(pkg, location, _insert),
                 backup=backup)


@_op
def delete_table(file_path: str, table_index: int, backup: bool = True) -> dict:
    """Delete a whole table and its contents. table_index is the 0-based
    position among tables in document order, as reported by
    list_elements(type='tables') or get_document_view; nested tables are
    removed with their host table. To clear cell values while keeping the
    grid, use set_cells instead. Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    return _edit(
        file_path, lambda pkg: _tb.delete_table(pkg, table_index),
        backup=backup,
    )


@_op
def get_table(
    file_path: str,
    table_index: int,
    nested: dict | None = None,
) -> dict:
    """Read one table in full: every cell's text, the merge map, and
    column widths. table_index is 0-based among tables in
    document order. has_merges=false returns rows of strings;
    has_merges=true returns {text, grid_span, vmerge} cells. For a nested
    table pass nested={row, cell, index} addressing the host cell (index
    picks among several, default 0). Write with set_cells; shade with
    format_cells; widths and repeat-header set_table_properties; reshape
    with modify_table_structure (word_structure). Read-only.
    """
    pkg = DocxPackage(file_path)
    if nested is None:
        return _rd.compact_table(_rd.get_table(pkg, table_index))
    unknown = sorted(set(nested) - {"row", "cell", "index"})
    if unknown:
        raise WordMcpError(
            f"nested got unknown key(s) {unknown}; it takes row, cell, and "
            "optional index"
        )
    for key in ("row", "cell"):
        if key not in nested:
            raise WordMcpError(f"nested requires {key!r} (the host cell)")
    return _rd.compact_table(
        _tb.get_nested_table(
            pkg, table_index,
            row=nested["row"], cell=nested["cell"],
            nested_index=nested.get("index", 0),
        )
    )


_MTS_ACTIONS = ("insert", "delete", "merge", "unmerge", "split")


@_op
def modify_table_structure(
    file_path: str,
    table_index: int,
    action: str,
    target: str | None = None,
    at: int | None = None,
    count: int = 1,
    copy_format_from: int | None = None,
    width_pt: Points | None = None,
    start: int | None = None,
    end: int | None = None,
    columns: list[int] | None = None,
    range: dict | None = None,
    row: int | None = None,
    cell: int | None = None,
    at_row: int | None = None,
    backup: bool = True,
) -> dict:
    """All grid-shape changes to one table, discriminated by action.
    action='insert' with target='rows'|'columns': insert count rows or
    grid columns before position at (at = current count appends); rows
    copy structure from copy_format_from, columns take width_pt; rows
    inserted inside a vertical merge JOIN it (vMerge continue) so the
    chain below stays intact. action='delete' with target='rows'
    (start..end inclusive; vertical merges re-rooted, not broken) or
    target='columns' (columns=[0-based grid indices]; merged cells
    shrink). action='merge': merge the rectangle range={start_row,
    end_row, start_col, end_col} (grid coordinates, inclusive). Merged
    cells' text CONCATENATES into the top-left cell (newline-joined, as
    Word does); duplicates need a set_cells cleanup. A merge overlapping
    an existing vertical merge absorbs it and can extend past the
    request; the result reports requested and actual ranges.
    action='unmerge': split the merged cell at row/cell back into single
    cells; LOSSY for text (content stays in the first cell, released
    cells come back empty). action='split': split the table into two at
    at_row. Each action reads only its own parameters; extras are
    refused. table_index is 0-based among tables. Cell values:
    set_cells; persistent attributes: set_table_properties. Auto-backup:
    prev/anchor slots in .ks4w-backups; atomic validated save. Refuses
    documents open in Word.
    """
    if action not in _MTS_ACTIONS:
        raise WordMcpError(
            f"action must be one of {list(_MTS_ACTIONS)}, got {action!r}"
        )
    given = {
        "target": target, "at": at,
        "copy_format_from": copy_format_from, "width_pt": width_pt,
        "start": start, "end": end, "columns": columns, "range": range,
        "row": row, "cell": cell, "at_row": at_row,
    }
    if count != 1:
        given["count"] = count
    branch_params = {
        ("insert", "rows"): {"target", "at", "count", "copy_format_from"},
        ("insert", "columns"): {"target", "at", "count", "width_pt"},
        ("delete", "rows"): {"target", "start", "end"},
        ("delete", "columns"): {"target", "columns"},
        ("merge", None): {"range"},
        ("unmerge", None): {"row", "cell"},
        ("split", None): {"at_row"},
    }
    if action in ("insert", "delete"):
        if target not in ("rows", "columns"):
            raise WordMcpError(
                f"action={action!r} requires target='rows' or "
                "target='columns'"
            )
        key = (action, target)
    else:
        if target is not None:
            raise WordMcpError(
                f"target does not apply to action={action!r}"
            )
        key = (action, None)
    allowed = branch_params[key]
    foreign = sorted(
        name for name, value in given.items()
        if value is not None and name not in allowed
    )
    if foreign:
        raise WordMcpError(
            f"parameter(s) {foreign} do not belong to action={action!r}"
            + (f" target={target!r}" if target else "")
            + "; each action reads only its own parameters"
        )
    if action == "insert" and (
        isinstance(count, bool) or not isinstance(count, int) or count < 1
    ):
        # count=0 / count=-3 previously rode through to a
        # silent zero-row no-op reported as success.
        raise WordMcpError(f"count must be an integer >= 1, got {count!r}")
    if key == ("insert", "rows"):
        if at is None:
            raise WordMcpError("insert rows requires at (position)")
        return _edit(
            file_path,
            lambda pkg: _tb.insert_rows(
                pkg, table_index, at=at, count=count,
                copy_format_from=copy_format_from,
            ),
            backup=backup,
        )
    if key == ("insert", "columns"):
        if at is None:
            raise WordMcpError("insert columns requires at (position)")
        return _edit(
            file_path,
            lambda pkg: _tb.insert_columns(
                pkg, table_index, at=at, count=count, width_pt=width_pt
            ),
            backup=backup,
        )
    if key == ("delete", "rows"):
        if start is None:
            raise WordMcpError("delete rows requires start (first row)")
        return _edit(
            file_path,
            lambda pkg: _tb.delete_rows(pkg, table_index, start, end),
            backup=backup,
        )
    if key == ("delete", "columns"):
        if columns is None:
            raise WordMcpError(
                "delete columns requires columns=[0-based grid indices]"
            )
        return _edit(
            file_path,
            lambda pkg: _tb.delete_columns(pkg, table_index, columns),
            backup=backup,
        )
    if action == "merge":
        if range is None:
            raise WordMcpError(
                "merge requires range={start_row, end_row, start_col, "
                "end_col} (grid coordinates, inclusive)"
            )
        unknown = sorted(
            set(range) - {"start_row", "end_row", "start_col", "end_col"}
        )
        if unknown:
            raise WordMcpError(
                f"merge range got unknown key(s) {unknown}; it takes "
                "start_row, end_row, start_col, end_col"
            )
        for k in ("start_row", "end_row", "start_col", "end_col"):
            if k not in range:
                raise WordMcpError(f"merge range requires {k!r}")
        rng = range
        return _edit(
            file_path,
            lambda pkg: _tb.merge_cells(
                pkg, table_index,
                start_row=rng["start_row"], end_row=rng["end_row"],
                start_col=rng["start_col"], end_col=rng["end_col"],
            ),
            backup=backup,
        )
    if action == "unmerge":
        if row is None or cell is None:
            raise WordMcpError(
                "unmerge requires row and cell (the merged cell's host "
                "coordinates)"
            )
        return _edit(
            file_path,
            lambda pkg: _tb.unmerge_cells(pkg, table_index, row=row,
                                          cell=cell),
            backup=backup,
        )
    # split
    if at_row is None:
        raise WordMcpError(
            "split requires at_row (the first row of the new table)"
        )
    return _edit(
        file_path,
        lambda pkg: _tb.split_table(pkg, table_index, at_row=at_row),
        backup=backup,
    )


@_op
def set_table_properties(
    file_path: str,
    table_index: int,
    style: str | None = None,
    banded_rows: bool = True,
    first_row_header: bool = True,
    column_widths: list[Points] | None = None,
    header_row_repeat: bool | int | None = None,
    backup: bool = True,
) -> dict:
    """Set table-wide attributes; pass any combination. style names a table
    style (TableGrid bordered, PlainTable, BandedTable banded shading;
    banded_rows and first_row_header tune it; missing definitions are
    injected). column_widths sets every grid column width in points, one
    value per column. header_row_repeat repeats the first N rows as the
    header on every page (true=1, false=off). Auto-backup: prev/anchor
    slots in .ks4w-backups (backup=False skips rotation only); atomic
    validated save. Refuses documents open in Word.
    """
    if style is None and column_widths is None and header_row_repeat is None:
        raise WordMcpError(
            "nothing to set; pass style, column_widths, and/or "
            "header_row_repeat"
        )

    def _do(pkg: DocxPackage) -> dict:
        out: dict = {}
        if style is not None:
            out.update(_tb.apply_table_style(
                pkg, table_index, style,
                banded_rows=banded_rows, first_row_header=first_row_header,
            ))
        if column_widths is not None:
            out.update(_tb.set_column_widths(pkg, table_index, column_widths))
        if header_row_repeat is not None:
            # bool checks BEFORE int: bool subclasses int in Python.
            if header_row_repeat is False:
                out.update(_tb.set_header_row_repeat(pkg, table_index,
                                                     on=False))
            else:
                n = 1 if header_row_repeat is True else int(header_row_repeat)
                out.update(_tb.set_header_row_repeat(pkg, table_index,
                                                     rows=n, on=True))
        return out

    return _edit(file_path, _do, backup=backup)


@_op
def set_cells(
    file_path: str,
    table_index: int,
    edits: list[dict] | None = None,
    block: dict | None = None,
    nested: dict | None = None,
    track: bool | None = None,
    author: Author = None,
    backup: bool = True,
    live: Live = "auto",
) -> dict:
    """Write many table cells in one call. Modes: edits=[{row, cell, text}]
    for scattered cells, or block={origin:{row, cell}, values:[[...]]} for
    a 2D block. nested={row, cell, index} targets a nested table in that
    host cell (edits mode only). track records changes by author. Cell
    TEXT only: shading, bold and alignment are format_cells, widths and
    repeat-header set_table_properties (word_structure). Live (plain
    edits only) refuses vertical merges; file mode is merge-aware.
    Auto-backup; atomic save. Batches: apply_edits.
    """
    if (edits is None) == (block is None):
        raise WordMcpError(
            "give exactly one input mode: edits=[{row, cell, text}] or "
            "block={origin, values}"
        )
    if edits is not None:
        # the same cell-address check on the file and live routes.
        _tb.check_cell_targets(edits, "edits", required=("row", "cell", "text"))
    if nested is not None and block is not None:
        raise WordMcpError("nested tables take scatter edits, not block")
    if nested is not None and track:
        raise WordMcpError(
            "tracked changes are not recorded inside nested tables"
        )
    if block is not None and track:
        raise WordMcpError("track applies to scattered edits only")
    if live == "force" and (block is not None or nested is not None):
        raise WordMcpError(
            "only scattered edits on a body-level table route live; block "
            "and nested modes are file-only"
        )
    if block is not None:
        unknown = sorted(set(block) - {"origin", "values"})
        if unknown:
            raise WordMcpError(
                f"block got unknown key(s) {unknown}; it takes origin and "
                "values"
            )
        origin = block.get("origin")
        if not isinstance(origin, dict) or not {"row", "cell"} <= set(origin):
            raise WordMcpError(
                'block.origin takes {"row": r, "cell": c}'
            )
        if "values" not in block:
            raise WordMcpError("block requires values=[[...]]")
        return _edit(
            file_path,
            lambda pkg: _tb.set_cells_grid(
                pkg, table_index,
                origin_row=origin["row"], origin_cell=origin["cell"],
                data=block["values"],
            ),
            backup=backup,
        )
    if nested is not None:
        unknown = sorted(set(nested) - {"row", "cell", "index"})
        if unknown:
            raise WordMcpError(
                f"nested got unknown key(s) {unknown}; it takes row, cell, "
                "and optional index"
            )
        for key in ("row", "cell"):
            if key not in nested:
                raise WordMcpError(f"nested requires {key!r} (the host cell)")
        return _edit(
            file_path,
            lambda pkg: _tb.set_nested_cells(
                pkg, table_index, row=nested["row"], cell=nested["cell"],
                edits=edits, nested_index=nested.get("index", 0),
            ),
            backup=backup,
        )
    from .com import live_ops as _lo

    return _route_live(
        live,
        lambda: _edit(
            file_path,
            lambda pkg: _tb.set_cells(
                pkg, table_index, edits, track=track, author=author
            ),
            backup=backup,
        ),
        lambda: _lo.set_cells(
            file_path, table_index, edits, track=track,
            author=_authorship.for_live(author)
        ),
        backup=backup,
    )


@_op
def format_cells(
    file_path: str,
    table_index: int,
    targets: list[dict],
    formatting: dict,
    backup: bool = True,
) -> dict:
    """Format table cells in bulk. targets=[{row, cell?}], where {row} alone
    selects the whole row and row is a 0-based index or "header" (the
    repeating header rows, else row 0); formatting applies shading, bold,
    italic, color (text), alignment, valign and padding_pt to each cell.
    table_index is 0-based among tables. Cell values are
    set_cells; table style is set_table_properties. Auto-backup:
    prev/anchor slots in .ks4w-backups (backup=False skips rotation
    only); atomic save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _tb.format_cells(pkg, table_index, targets, formatting),
        backup=backup,
    )


@_op
def sort_table(
    file_path: str,
    table_index: int,
    column: int,
    numeric: bool = False,
    descending: bool = False,
    has_header: bool = True,
    backup: bool = True,
) -> dict:
    """Sort a table's data rows by one column (CELL index, 0-based). numeric
    compares values as numbers instead of text, descending reverses the
    order, has_header keeps the first row in place. Refused when vertical
    merges make rows interdependent; unmerge first with
    modify_table_structure. Auto-backup: prev/anchor slots in .ks4w-backups
    (backup=False skips rotation only); atomic validated save. Refuses
    documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _tb.sort_table(
            pkg, table_index, column=column, numeric=numeric,
            descending=descending, has_header=has_header,
        ),
        backup=backup,
    )


@_op
def export_table(
    file_path: str,
    table_index: int,
    format: str = "csv",
    output_path: str | None = None,
    include_merges: bool = True,
) -> dict:
    """Export one body-level table to CSV or JSON as a rows x grid-columns
    matrix. Merged cells keep their value in the anchor (top-left) position
    with empty strings under the covered span; include_merges reports the
    merge topology as {row, col, rowspan, colspan}. Nested tables are
    flattened into the host cell's text and flagged. output_path=None
    returns the data inline; an existing output file is refused. The
    document itself is never modified.
    """
    return _dio.export_table(
        DocxPackage(file_path),
        table_index,
        format=format,
        output_path=output_path,
        include_merges=include_merges,
    )


@_op
def import_table(
    file_path: str,
    data: list | str,
    table_index: int | None = None,
    at_end: bool = False,
    after_text: str | None = None,
    has_header: bool = True,
    backup: bool = True,
) -> dict:
    """Fill a table from data: a .csv path, a .json path (export_table's form
    or a bare row list), or an inline list of lists. Without table_index a
    NEW table is created (at_end or after_text, default end; has_header
    bolds and repeats the first row). With table_index the existing table's
    cells are OVERWRITTEN in place: data must exactly match rows x
    grid-columns, refused otherwise. Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _dio.import_table(
            pkg,
            data,
            table_index=table_index,
            at_end=at_end,
            after_anchor=after_text,
            has_header=has_header,
        ),
        backup=backup,
    )


@_op
def copy_table(
    target_path: str,
    source_path: str,
    table_index: int,
    after_index: int | None = None,
    after_text: str | None = None,
    at_end: bool = False,
    backup: bool = True,
) -> dict:
    """Copy ONE table from source_path into target_path, with
    insert_document's resource reconciliation (styles matched by name;
    numbering, images, notes, bookmarks reconciled). table_index is the
    SOURCE table's number in get_table (0-based). Position, one of:
    after_index (a body ITEM index counting paragraphs AND tables),
    after_text (full paragraph text), or at_end. The source is not modified.
    Auto-backup in .ks4w-backups (backup=False skips rotation only); atomic
    validated save. Refuses documents open in Word.
    """
    return _edit(
        target_path,
        lambda pkg: _asm.copy_table(
            pkg,
            source_path,
            table_index,
            after_index=after_index,
            after_anchor=after_text,
            at_end=at_end,
        ),
        backup=backup,
    )


# ================================================= 2.9 footnotes and endnotes


@_op
def manage_note(
    file_path: str,
    action: str,
    note_type: str = "footnote",
    text: str | None = None,
    location: dict | None = None,
    note_id: str | int | None = None,
    position: int | None = None,
    backup: bool = True,
) -> dict:
    """Footnote and endnote lifecycle in one tool. action='insert' creates a
    note: note_type ('footnote' or 'endnote'), text, and a location object
    placing the reference mark (a search selector anchors after the matched
    text; other selectors anchor on the resolved paragraph); all note
    infrastructure (parts, styles, superscript) is created if the document
    has none. action='edit' rewrites a note's text: note_type, text, and
    exactly one of note_id or position (1-based display order).
    action='delete' removes the definition AND the body reference mark,
    always both: note_type plus note_id or position.
    action='cleanup_orphans' purges note definitions no body reference
    points to, both types at once (for documents that arrived with orphans;
    this server's own deletes clean up automatically). Use
    list_elements(type='footnotes' or 'endnotes') for ids and text,
    validate(checks=['notes']) for integrity, convert_notes to switch
    kinds. Auto-backup: prev/anchor slots in .ks4w-backups (backup=False
    skips rotation only); atomic validated save. Refuses documents open in
    Word.
    """
    actions = ("insert", "edit", "delete", "cleanup_orphans")
    if action not in actions:
        raise WordMcpError(f"action must be one of {list(actions)}")
    if isinstance(note_id, int) and not isinstance(note_id, bool):
        # insert answers the id as a number; edit and delete take it
        # back as it was given.
        note_id = str(note_id)
    if action != "cleanup_orphans" and note_type not in ("footnote",
                                                         "endnote"):
        raise WordMcpError("note_type must be 'footnote' or 'endnote'")
    if action == "insert":
        if text is None:
            raise WordMcpError("action='insert' requires text (the note)")
        if location is None:
            raise WordMcpError(
                "action='insert' requires a location object placing the "
                "reference mark"
            )
        if note_id is not None or position is not None:
            raise WordMcpError(
                "note_id/position address existing notes; they do not "
                "apply to insert"
            )
        return _edit(
            file_path,
            lambda pkg: _nt.add_note(
                pkg, note_type, note_text=text,
                **_anchor_kwargs(pkg, location),
            ),
            backup=backup,
        )
    if location is not None:
        raise WordMcpError(
            f"location applies to action='insert' only, not {action!r}"
        )
    if action in ("edit", "delete") and (
        note_id is not None and position is not None
    ):
        # Both given rode through and note_id silently
        # won, mis-targeting when they disagree. Exactly one, as promised.
        raise WordMcpError(
            f"action={action!r} takes exactly ONE of note_id or position, "
            "got both"
        )
    if action == "edit":
        if text is None:
            raise WordMcpError(
                "action='edit' requires text (the replacement)"
            )
        return _edit(
            file_path,
            lambda pkg: _nt.edit_note(
                pkg, note_type, note_id=note_id, position=position,
                new_text=text,
            ),
            backup=backup,
        )
    if action == "delete":
        if text is not None:
            raise WordMcpError("text does not apply to action='delete'")
        return _edit(
            file_path,
            lambda pkg: _nt.delete_note(
                pkg, note_type, note_id=note_id, position=position
            ),
            backup=backup,
        )
    return _edit(file_path, lambda pkg: _nt.purge_orphans(pkg), backup=backup)


@_op
def convert_notes(
    file_path: str,
    direction: str,
    note_id: str | None = None,
    position: int | None = None,
    backup: bool = True,
) -> dict:
    """Convert footnotes to endnotes or back. direction: footnotes_to_endnotes
    | endnotes_to_footnotes; give note_id or position for ONE note, neither
    for ALL. Word renumbers automatically. Auto-backup: prev/anchor slots
    in .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _nt.convert_notes(
            pkg, direction, note_id=note_id, position=position
        ),
        backup=backup,
    )


# ====================================== 2.10 references and generated lists


@_op
def manage_source(
    file_path: str,
    action: str,
    tag: str,
    source_type: str | None = None,
    title: str | None = None,
    year: str | None = None,
    authors: list | None = None,
    editors: list | None = None,
    journal_name: str | None = None,
    book_title: str | None = None,
    publisher: str | None = None,
    city: str | None = None,
    pages: str | None = None,
    volume: str | None = None,
    issue: str | None = None,
    edition: str | None = None,
    institution: str | None = None,
    url: str | None = None,
    internet_site_title: str | None = None,
    style: str = "APA",
    extra_fields: dict | None = None,
    force: bool = False,
    backup: bool = True,
) -> dict:
    """Word-native bibliography source lifecycle. action='add' stores a
    source: tag (unique citation key), source_type ('JournalArticle',
    'Book', 'BookSection', 'Report', 'InternetSite', ...), title, and
    optional year, authors/editors ([{last, first, middle?}] or
    [{corporate}]), journal_name, book_title, publisher, city, pages,
    volume, issue, edition, institution, url, internet_site_title, style,
    extra_fields. action='delete' removes a source by tag; refused while
    cited unless force=True. Cite stored sources with insert_citation and
    render the list with insert_reference_list(type='bibliography');
    enumerate them with list_elements(type='sources'). Run
    detect_citation_system first on unfamiliar documents: mixing
    Word-native and Zotero/Mendeley/EndNote citations creates a
    bibliography no single manager maintains. Auto-backup: prev/anchor
    slots in .ks4w-backups (backup=False skips rotation only); atomic
    validated save. Refuses documents open in Word.
    """
    if action == "add":
        if source_type is None or title is None:
            raise WordMcpError(
                "action='add' requires source_type and title"
            )
        return _edit(
            file_path,
            lambda pkg: _bib.add_source(
                pkg, tag=tag, source_type=source_type, title=title,
                year=year, authors=authors, editors=editors,
                journal_name=journal_name, book_title=book_title,
                publisher=publisher, city=city, pages=pages, volume=volume,
                issue=issue, edition=edition, institution=institution,
                url=url, internet_site_title=internet_site_title,
                style=style, extra_fields=extra_fields,
            ),
            backup=backup,
        )
    if action == "delete":
        return _edit(
            file_path,
            lambda pkg: _bib.delete_source(pkg, tag, force=force),
            backup=backup,
        )
    raise WordMcpError("action must be 'add' or 'delete'")


@_op
def insert_citation(
    file_path: str,
    tag: str,
    location: dict,
    pages: str | None = None,
    suppress_author: bool = False,
    suppress_year: bool = False,
    prefix: str | None = None,
    suffix: str | None = None,
    backup: bool = True,
) -> dict:
    """Insert a CITATION field for a stored source (tag from manage_source or
    list_elements(type='sources')) at a location object position; it
    renders in the document citation style on field update, with a
    placeholder until then. pages, prefix/suffix, and the suppress flags
    shape the rendered cite. Run detect_citation_system before citing in an
    unfamiliar document. Auto-backup: prev/anchor slots in .ks4w-backups
    (backup=False skips rotation only); atomic validated save. Refuses
    documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _bib.insert_citation(
            pkg, tag=tag, pages=pages, suppress_author=suppress_author,
            suppress_year=suppress_year, prefix=prefix, suffix=suffix,
            **_anchor_kwargs(pkg, location),
        ),
        backup=backup,
    )


@_op
def set_bibliography_style(file_path: str, style: str, backup: bool = True) -> dict:
    """Set the style Word-native CITATION and BIBLIOGRAPHY fields render in:
    APA | Chicago | MLA | IEEE | Turabian | Harvard - Anglia | GB7714 |
    GOST - Name Sort | GOST - Title Sort | ISO 690 - First Element and Date
    | ISO 690 - Numerical Reference | SIST02. Affects Word-native fields
    only: manager citations restyle in their manager; plain-text citations
    take convert_citation_style. Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    return _edit(
        file_path, lambda pkg: _bib.set_bibliography_style(pkg, style),
        backup=backup,
    )


_REFLIST_TYPES = (
    "bibliography", "toc", "figure_list", "table_list", "equation_list",
    "index", "glossary",
)
_REFLIST_DEFAULT_TITLES = {
    "bibliography": "Bibliography",
    "toc": "Table of Contents",
    "figure_list": None,
    "table_list": None,
    "equation_list": None,
    "index": "Index",
    "glossary": "Glossary",
}
_REFLIST_OPTION_KEYS = {
    "bibliography": set(),
    "toc": {"levels"},
    "figure_list": set(),
    "table_list": set(),
    "equation_list": set(),
    "index": {"columns", "letter_headings"},
    "glossary": {"heading_level", "definition_patterns"},
}
_CAPTION_LABELS = {
    "figure_list": "Figure", "table_list": "Table",
    "equation_list": "Equation",
}


@_op
def insert_reference_list(
    file_path: str,
    type: str,
    title: str | None = "__default__",
    location: dict | None = None,
    options: dict | None = None,
    update_on_open: bool = True,
    backup: bool = True,
) -> dict:
    """Insert any generated reference list in one tool. type: 'bibliography'
    (Word renders the styled reference list from the manage_source store),
    'toc' (options {levels: '1-3'}), 'figure_list' | 'table_list' |
    'equation_list' (built from insert_caption SEQ entries), 'index'
    (compiles mark_index_entry XE entries; options {columns,
    letter_headings}), or 'glossary' (harvested from defined terms; options
    {heading_level, definition_patterns}). title overrides each type's
    default heading. The location object places the list; omit it for the
    type's default spot (bibliography, index, and glossary at the body end;
    toc and caption lists at the document start). Field-based lists fill in
    their entries and page numbers when Word updates fields: automatically
    on next open (update_on_open) or immediately via com_refresh_fields.
    Delete any generated list with delete_element(type='reference_list').
    Auto-backup: prev/anchor slots in .ks4w-backups (backup=False skips
    rotation only); atomic validated save. Refuses documents open in Word.
    """
    if type not in _REFLIST_TYPES:
        raise WordMcpError(
            f"unknown type {type!r}; one of: " + " | ".join(_REFLIST_TYPES)
        )
    opts = options or {}
    allowed = _REFLIST_OPTION_KEYS[type]
    unknown = sorted(set(opts) - allowed)
    if unknown:
        raise WordMcpError(
            f"unknown option key(s) {unknown} for type {type!r}; it takes "
            f"{sorted(allowed) if allowed else 'no options'}"
        )
    heading = _REFLIST_DEFAULT_TITLES[type] if title == "__default__" \
        else title

    def _do(pkg: DocxPackage) -> dict:
        after_index: int | None = None
        at_end = False
        at_start = False
        if location is not None:
            r = resolve_location(pkg, location)
            if r.position == "end":
                at_end_types = ("bibliography", "index", "glossary")
                if type in at_end_types:
                    at_end = True
                # toc/caption lists: fall through with after_index at the
                # last paragraph.
                else:
                    after_index = _last_paragraph_index(pkg)
            elif r.position == "after":
                after_index = r.paragraph_index
            elif r.position in ("before", "start"):
                if r.paragraph_index == 0:
                    if type in ("toc", *_CAPTION_LABELS):
                        at_start = True
                    else:
                        raise WordMcpError(
                            f"type {type!r} has no document-start form; "
                            "use position 'after' or omit location for "
                            "the default placement"
                        )
                else:
                    after_index = r.paragraph_index - 1
            else:
                raise WordMcpError(
                    "position 'replace' is not meaningful for a generated "
                    "list"
                )
        else:
            if type in ("bibliography", "index", "glossary"):
                at_end = True
        if type == "bibliography":
            return _bib.insert_bibliography(
                pkg, title=heading, after_index=after_index, at_end=at_end,
                update_on_open=update_on_open,
            )
        if type == "toc":
            return _tc.insert_toc(
                pkg, levels=opts.get("levels", "1-3"), title=heading,
                after_index=after_index, at_start=at_start,
                update_on_open=update_on_open,
            )
        if type in _CAPTION_LABELS:
            return _tc.insert_caption_list(
                pkg, label=_CAPTION_LABELS[type], title=heading,
                after_index=after_index, at_start=at_start,
                update_on_open=update_on_open,
            )
        if type == "index":
            return _fl.insert_index(
                pkg, title=heading, columns=opts.get("columns", 2),
                letter_headings=opts.get("letter_headings", True),
                after_index=after_index, at_end=at_end,
                update_on_open=update_on_open,
            )
        # glossary (no update_on_open: literal paragraphs, not a field)
        return _dt.insert_glossary(
            pkg, heading=heading if heading is not None else "Glossary",
            heading_level=opts.get("heading_level", 1),
            after_index=after_index, at_end=at_end,
            definition_patterns=opts.get("definition_patterns"),
        )

    return _edit(file_path, _do, backup=backup)


@_op
def insert_cross_reference(
    file_path: str,
    to_bookmark: str,
    location: dict,
    kind: str = "page",
    backup: bool = True,
) -> dict:
    """Insert a cross-reference field pointing at a bookmark (create targets
    with insert_bookmark). kind: 'page' inserts the target's page number,
    'text' the bookmarked text; Word computes the value on field update,
    and validate(checks=['cross_references']) audits for broken targets.
    The location object places the field (a search selector puts it right
    after the matched text). Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """

    def _do(pkg: DocxPackage) -> dict:
        kw = _anchor_kwargs(pkg, location)
        return _fl.add_cross_reference(
            pkg, after_anchor=kw["anchor_text"],
            occurrence=kw["occurrence"], to_bookmark=to_bookmark, kind=kind,
        )

    return _edit(file_path, _do, backup=backup)


@_op
def insert_field(
    file_path: str,
    field_code: str,
    location: dict,
    placeholder: str = "",
    backup: bool = True,
) -> dict:
    """Insert a Word field at a location object position. field_code examples:
    'DATE', 'FILENAME', 'NUMPAGES', 'PAGE', 'SEQ Exhibit \\* Arabic'. Codes
    are validated against an allowlist of known-safe fields; anything that
    links out or executes is refused, naming the allowlist. The field is
    written dirty so Word computes the result on the next refresh;
    placeholder shows until then. Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """

    def _do(pkg: DocxPackage) -> dict:
        kw = _anchor_kwargs(pkg, location)
        return _fl.insert_field(
            pkg, field_code=field_code, after_anchor=kw["anchor_text"],
            occurrence=kw["occurrence"], placeholder=placeholder,
        )

    return _edit(file_path, _do, backup=backup)


@_op
def mark_index_entry(
    file_path: str,
    entry: str,
    location: dict,
    subentry: str | None = None,
    bold_page: bool = False,
    italic_page: bool = False,
    see: str | None = None,
    backup: bool = True,
) -> dict:
    """Mark a spot for the index: an invisible XE field written at the
    location object position (a search selector marks where the matched
    text sits). entry and optional subentry name the index line;
    bold_page/italic_page style the page number; see='other entry' writes a
    cross-reference instead of a page number. Compile the finished index
    with insert_reference_list(type='index'). Auto-backup: prev/anchor
    slots in .ks4w-backups (backup=False skips rotation only); atomic
    validated save. Refuses documents open in Word.
    """

    def _do(pkg: DocxPackage) -> dict:
        kw = _anchor_kwargs(pkg, location)
        return _fl.mark_index_entry(
            pkg, anchor_text=kw["anchor_text"], entry=entry,
            subentry=subentry, occurrence=kw["occurrence"],
            bold_page=bold_page, italic_page=italic_page, see=see,
        )

    return _edit(file_path, _do, backup=backup)


@_op
def parse_references(file_path: str, style_hint: str | None = None) -> dict:
    """Parse the manuscript's reference list (References / Bibliography /
    Works Cited heading) and in-text citations into a structured model:
    read-only stage 1 of style conversion. Heuristic parsing: every entry
    gets parse_confidence (full/partial/failed); failed entries return
    verbatim and are never converted. Also reports in-text citations with
    positions, whether the document uses citation FIELDS (text conversion
    refuses to touch those), and the detected system. style_hint tightens
    parsing. Read-only.
    """
    return _sc2.parse_references(DocxPackage(file_path), style_hint=style_hint)


@_op
def convert_citation_style(
    file_path: str,
    target_style: str,
    source_style: str = "auto",
    dry_run: bool = False,
    backup: bool = True,
) -> dict:
    """Heuristic: review the flagged-items list in the result rather
    than trusting silently. Convert a manuscript's PLAIN-TEXT citations and
    reference list to a target publication style: apa7,
    chicago17-author-date, chicago17-notes, mla9, harvard, ieee, vancouver,
    asa. Heuristic text conversion, not a citation processor: only
    fully-parsed reference entries and unambiguously-resolved citations are
    converted; everything else is left verbatim and flagged for human
    review. Supports author-date to numbered ([n] or Vancouver
    superscripts, numbered by first appearance) and back, author-date to
    Chicago notes (each citation becomes a REAL footnote), and notes to
    author-date (only recognizably pure citation footnotes are harvested;
    mixed ones are flagged and left alone). Narrative citations keep the
    author's name; reference-list italics, ordering, heading, and hanging
    indents are handled. Documents using Word-native or
    Zotero/Mendeley/EndNote citation FIELDS are routed away
    (set_bibliography_style, or restyle in the manager); fields are never
    rewritten as text. dry_run=True returns the complete change plan and
    leaves the file byte-identical; parse_references is the read-only stage
    1. Any error during a real run leaves the original untouched.
    Auto-backup: prev/anchor slots in .ks4w-backups (backup=False skips
    rotation only); atomic validated save. Refuses documents open in Word.
    """
    if dry_run:
        return _sc2.convert_citation_style(
            DocxPackage(file_path), target_style,
            source_style=source_style, dry_run=True,
        )
    return _edit(
        file_path,
        lambda pkg: _sc2.convert_citation_style(
            pkg, target_style, source_style=source_style, dry_run=False
        ),
        backup=backup,
    )


@_op
def detect_citation_system(file_path: str) -> dict:
    """Which citation system(s) the document uses: Word native (CITATION
    fields + sources store), Zotero (ADDIN ZOTERO_ITEM), Mendeley (ADDIN
    CSL_CITATION), EndNote (ADDIN EN.CITE), or plain typed text only.
    Counts per system across body, footnotes, and endnotes, plus a
    split_brain flag when more than one managed system is present (a
    split-brain bibliography: each manager only maintains its own fields).
    Run this BEFORE any citation work on an unfamiliar document.
    """
    return _cs.detect_citation_system(DocxPackage(file_path))


@_op
def search_zotero_library(
    query: str, db_path: str | None = None, limit: int = 20
) -> dict:
    """Search the user's LOCAL Zotero library (read-only; the database is
    never modified). Every query word must match the title, a creator's
    last name, the year, or the publication name. Returns each match's
    Zotero item key (the handle insert_zotero_citation takes) plus type,
    title, creators, year, and publication. The database defaults to
    <home>/Zotero/zotero.sqlite; pass db_path for a nonstandard data
    directory. Reads a point-in-time snapshot, so last-moment edits in a
    running Zotero may not appear yet.
    """
    return _zl.search_zotero_library(query, db_path=db_path, limit=limit)


@_op
def insert_zotero_citation(
    file_path: str,
    item_keys: list[str],
    location: dict,
    page: str | None = None,
    prefix: str | None = None,
    suffix: str | None = None,
    db_path: str | None = None,
    backup: bool = True,
) -> dict:
    """Insert a REAL Zotero citation field (ADDIN ZOTERO_ITEM CSL_CITATION)
    at a location object position; Zotero recognizes and refreshes it.
    item_keys come from search_zotero_library; page is the locator;
    prefix/suffix attach to single-item citations only. The visible text is
    a plain (Author, Year) placeholder until Refresh runs in Zotero's Word
    plugin; the database is only read. Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _zl.insert_zotero_citation(
            pkg, item_keys, page=page, prefix=prefix, suffix=suffix,
            db_path=db_path, **_anchor_kwargs(pkg, location),
        ),
        backup=backup,
    )


# ============================== 2.11 comments, tracked changes, and review


@_op
def get_comments(
    file_path: str, author: AuthorFilter = None, live: Live = "auto"
) -> list | dict:
    """Comments with authors, anchored text, threading, and resolved state,
    optionally filtered by author. An anchor sitting inside a pending
    tracked deletion reports the deleted text with anchor_deleted=true.
    Documents open in Word are read live (same entry shape; live ids are
    the comment's position, not the XML id). Manage threads with
    manage_comment; comment_report builds the reviewer matrix. Read-only.
    """
    from .com import live_ops as _lo

    return _route_live(
        live,
        lambda: _rd.get_comments(DocxPackage(file_path), author=author),
        lambda: _lo.get_comments(file_path, author=author),
    )


@_op
def manage_comment(
    file_path: str,
    action: str,
    text: str | None = None,
    author: Author = None,
    comment_id: str | None = None,
    location: dict | None = None,
    done: bool = True,
    backup: bool = True,
) -> dict:
    """Comment lifecycle in one tool. action='add' places a new comment:
    text, author (leave it out to sign with the user's own Office name, or
    pass author="assistant" to sign as "AI Assistant via KS4Word", which the
    KS4W_AUTHOR launch setting makes the default; any other author signs as
    given, and an email address is never written, the default signs
    instead), and a location
    object choosing the anchored range (a
    search selector comments the matched text; other selectors anchor on
    the resolved paragraph); threaded-comment infrastructure is created as
    needed. action='reply' threads a reply under an existing comment:
    comment_id (from get_comments), text, author. action='resolve' marks a
    thread resolved, or reopens it with done=False. action='delete' removes
    a comment, its replies, and all body markers. Every action except add
    addresses by comment_id. Read threads with get_comments; comment_report
    builds the full reviewer matrix. Comment ids are not durable: they
    can change when Word saves the document, so read them again with
    get_comments before replying to, resolving or deleting a comment
    after Word has saved the file.
    Auto-backup: prev/anchor slots in .ks4w-backups (backup=False skips
    rotation only); atomic validated save. Refuses documents open in Word.
    """
    actions = ("add", "reply", "resolve", "delete")
    if action not in actions:
        raise WordMcpError(f"action must be one of {list(actions)}")
    # a named author signs as given (an email address never does); otherwise
    # the default identity (the user's own name and Office initials, or the
    # assistant label).
    signer, own_initials, author_source = _authorship.signer(author)
    initials = None if author_source == _authorship.EXPLICIT else own_initials
    if action == "add":
        if text is None:
            raise WordMcpError("action='add' requires text")
        if location is None:
            raise WordMcpError(
                "action='add' requires a location object choosing the "
                "anchored range"
            )
        return _with_author_source(_edit(
            file_path,
            lambda pkg: _cm.add_comment(
                pkg, text=text, author=signer, initials=initials,
                **_anchor_kwargs(pkg, location),
            ),
            backup=backup,
        ), author_source)
    if location is not None:
        raise WordMcpError(
            f"location applies to action='add' only, not {action!r}"
        )
    if comment_id is None:
        raise WordMcpError(
            f"action={action!r} requires comment_id (from get_comments)"
        )
    if action == "reply":
        if text is None:
            raise WordMcpError("action='reply' requires text")
        return _with_author_source(_edit(
            file_path,
            lambda pkg: _cm.reply_to_comment(
                pkg, comment_id=comment_id, text=text, author=signer,
                initials=initials,
            ),
            backup=backup,
        ), author_source)
    if action == "resolve":
        return _edit(
            file_path,
            lambda pkg: _cm.resolve_comment(pkg, comment_id=comment_id,
                                            done=done),
            backup=backup,
        )
    return _edit(
        file_path,
        lambda pkg: _cm.delete_comment(pkg, comment_id=comment_id),
        backup=backup,
    )


@_op
def comment_report(files: list[str], include_resolved: bool = True) -> dict:
    """The full reviewer matrix: every comment thread with author, date,
    anchored text, replies nested under parents, resolved flag, and a
    locator (paragraph index plus heading path); summary gives per-author,
    open/resolved, and per-section counts. files is an array: one file
    reports that document (include_resolved=False drops resolved threads);
    several files merge the matrix across copies of one draft, keyed by
    (author, anchored text), with per-file provenance and collision
    detection. Read-only on every file.
    """
    if not isinstance(files, list) or not files:
        raise WordMcpError("files takes a non-empty list of .docx paths")
    if len(files) == 1:
        return _rc.comment_report(
            DocxPackage(files[0]), include_resolved=include_resolved
        )
    if include_resolved is False:
        raise WordMcpError(
            "include_resolved applies to single-file reports; the "
            "multi-file merge always includes resolved threads"
        )
    return _rc.comment_report_multi(files)


#: How many tracked changes get_tracked_changes returns when limit is left
#: out. 50 entries are about 8,000 characters; the whole list of a
#: manuscript with hundreds of revisions was past a client's own output cap.
TRACKED_CHANGES_PAGE = 50

#: How many matches find_text returns when max_results is left out.
FIND_TEXT_PAGE = 100


@_op
def get_tracked_changes(
    file_path: str,
    author: AuthorFilter = None,
    limit: int | None = None,
    offset: int = 0,
) -> list | dict:
    """The tracked changes: type (insertion, deletion, move, format change),
    author, date, the affected text, and paragraph location. Filter by
    author to see one reviewer's edits. Returns the first 50; limit sets
    another page size and offset skips changes. A list that did not all fit
    comes back with total, not_shown and next_offset (the offset that
    continues it). To count or summarize without listing every change, use
    get_revision_report. Use resolve_revisions to accept or reject.
    Read-only.
    """
    from .core.budget import normalize_window

    limit, offset = normalize_window(limit, offset, what="tracked changes")
    found = _rd.get_tracked_changes(DocxPackage(file_path), author=author)
    size = TRACKED_CHANGES_PAGE if limit is None else limit
    page = found[offset:offset + size]
    not_shown = max(0, len(found) - offset - len(page))
    if not offset and not not_shown:
        return page  # all of it: the shape every earlier version returned
    out: dict = {
        "result": page,
        "total": len(found),
        "offset": offset,
        "not_shown": not_shown,
        "next_offset": offset + len(page) if not_shown else None,
    }
    if not_shown:
        out["hint"] = (
            f"{not_shown} more tracked changes not shown: pass offset="
            f"{offset + len(page)} for the next page, or a larger limit. "
            "For counts by author and type without the list, use "
            "get_revision_report."
        )
    return out


@_op
def set_track_changes(file_path: str, enabled: bool, backup: bool = True) -> dict:
    """Turn Track Changes on or off in a closed document. The switch is
    saved in the file, so Word records later edits as tracked changes, and
    so do this server's edits that take track (unless a call passes
    track=false). Returns the earlier state as was; the same state again
    writes nothing. For a document open in Word use word_app
    live_set_track_changes. Refused on a document protected for tracked
    changes or read only. Auto-backup; atomic validated save.
    """
    from .core.errors import DocumentLocked
    from .ops import docsettings as _ds

    try:
        return _edit(file_path, lambda pkg: _ds.set_track_revisions(pkg, enabled),
                     backup=backup)
    except DocumentLocked as exc:
        exc.hint = ("close the file in Word and retry, or switch Track Changes in the "
                    "open document with word_app live_set_track_changes and save it "
                    "with com_save_document")
        raise


@_op
def retrack_changes(
    file_path: str,
    baseline: str,
    author: Author = None,
    preview: bool = False,
    skip_untrackable: bool = False,
    backup: bool = True,
) -> dict:
    """Mark what changed since an earlier copy (baseline: the file as
    submitted, or a manage_backups snapshot) as tracked changes, in place,
    when the edits were made with Track Changes off. Words, paragraph breaks
    and whole paragraphs are marked as Word would; existing tracked changes
    stay as they are. A change that cannot be marked refuses the call,
    changing nothing, unless skip_untrackable. preview=true reports and
    saves nothing. Closed files only; auto-backup.
    """
    import os

    from .core import safesave as _safesave
    from .core.errors import DocumentLocked
    from .ops import retrack as _rt

    if os.path.normcase(os.path.abspath(baseline)) == os.path.normcase(
            os.path.abspath(file_path)):
        raise WordMcpError(
            "baseline is the document itself; give the earlier copy, such as the file as it "
            "was submitted or a snapshot from word_document manage_backups")
    # Read like every other document: the allowed folders first, then another
    # save's swap instant waited out, and a baseline that a save which did
    # not finish left aside is named, never moved.
    _sandbox.check_path(baseline, "open document")
    _safesave.require_document(baseline, f"no baseline file at {baseline}")
    # Read-only, through a copy, so a baseline open in Word can still be read.
    base = _disk_snapshot_pkg(baseline)
    name, _initials, source = _authorship.signer(author)

    def _run(pkg: DocxPackage) -> dict:
        out = _rt.retrack(pkg, base, author=name, preview=preview,
                          skip_untrackable=skip_untrackable)
        return {"baseline": str(baseline), **out, "tracked_as": name,
                "author_source": source}

    try:
        if preview:
            return _run(DocxPackage(file_path))
        return _edit(file_path, _run, backup=backup)
    except DocumentLocked as exc:
        exc.hint = ("save and close the document in Word (word_app com_save_document with "
                    "close=true), then retry: re-tracking works on the closed file")
        raise


@_op
def resolve_revisions(
    file_path: str,
    action: str,
    author: AuthorFilter = None,
    backup: bool = True,
) -> dict:
    """Resolve tracked changes in bulk. action='accept' applies them;
    action='reject' restores the original text, and a content control bound
    to the document's data or properties gets its earlier value there too,
    as in Word. author=None resolves every change; naming an author resolves
    only that reviewer's. The result reports how many were processed and
    names any left tracked. Review first with get_tracked_changes.
    Auto-backup: prev/anchor slots in .ks4w-backups (backup=False skips
    rotation only); atomic validated save. Refuses documents open in Word.
    """
    if action == "accept":
        return _edit(
            file_path, lambda pkg: _rv.accept_revisions(pkg, author=author),
            backup=backup, snapshot_op="resolve_revisions",
        )
    if action == "reject":
        return _edit(
            file_path, lambda pkg: _rv.reject_revisions(pkg, author=author),
            backup=backup, snapshot_op="resolve_revisions",
        )
    raise WordMcpError("action must be 'accept' or 'reject'")


@_op
def get_revision_report(file_path: str, mode: str = "summary") -> dict:
    """Aggregate views over tracked changes. mode='summary' counts revisions
    by author and type: the quick health check. mode='analytics' adds
    per-author insertion/deletion counts, words added and removed, move and
    format-change counts, the date range of each author's edits, a
    per-section (heading-path) breakdown of where changes concentrate, and
    the 10 heaviest body paragraphs by revision churn; footnote and endnote
    revisions count under their own buckets. Use get_tracked_changes for
    the change-by-change list. Read-only.
    """
    if mode == "summary":
        return _rd.revision_summary(DocxPackage(file_path))
    if mode == "analytics":
        return _rc.revision_analytics(DocxPackage(file_path))
    raise WordMcpError("mode must be 'summary' or 'analytics'")


@_op
def structured_diff(old_path: str, new_path: str, detail_cap: int = 200) -> dict:
    """Diff two saved drafts agent-readably, computed without Word:
    unchanged/modified/inserted/deleted paragraphs with indices in both
    documents, moved paragraphs, each modified paragraph's changed words,
    per-section change summary, table changes, footnote/endnote count
    deltas, and heading structure changes. NOT a redline: use
    com_multi_document(action='compare') for a Word-rendered
    tracked-changes comparison. Per-change detail caps at detail_cap
    entries on huge diffs (counts stay complete). Read-only on both files.
    """
    return _rc.structured_diff(old_path, new_path, detail_cap=detail_cap)


@_op
def redact_text(
    file_path: str,
    targets: list[dict],
    replacement: str = "[REDACTED]",
    scope: str = "all",
    ignore_case: bool | None = None,
    whole_word: bool | None = None,
    backup: bool = True,
) -> dict:
    """Permanently remove matched text, then re-read the saved file.
    ok:true means no target in any capitalization remains in any text or XML
    this tool reads, chart workbooks included. Anything left answers
    REDACTION_INCOMPLETE: error.file_state says whether the file changed,
    error.remaining what is left; tell the user and change nothing more until
    they answer (no retry, restore or edit). Literal targets remove exact case
    by default; ignore_case:true removes every capitalization (Unicode
    fold). A literal inside a longer word (Mark in Marketing) refuses until
    the user says whether whole_word is true or false; never choose it
    yourself. Regex targets keep their own case and boundaries. Removes text in
    the body, headers, footers, notes, comments, properties, hyperlinks,
    fields, tracked deletions, alt text, control titles, watermarks,
    equations, chart text and citation sources. Reports but never changes
    bookmark names, control tags and bound data, chartEx charts and chart
    workbooks. Never examines images, scans or other embedded objects. A
    replacement that matches a target is refused: ask the user; never bypass
    it with search_and_replace. Not guaranteed: tell the user to check
    anything sensitive before sharing. For blind review use
    anonymize_for_review. Auto-backup; atomic validated save; refuses
    documents open in Word.
    """
    verified: dict = {}

    def check_saved(pkg, result):
        verified["v"] = _rx.verify_saved(file_path, result)

    result = _edit(
        file_path,
        lambda pkg: _rx.redact_text(
            pkg, targets, replacement=replacement, scope=scope,
            ignore_case=ignore_case, whole_word=whole_word, verify=False,
        ),
        backup=backup, snapshot_op="redact_text", after_save=check_saved,
    )
    return _rx.finish(result, verified.get("v"), file_path)


@_op
def anonymize_for_review(
    file_path: str,
    author_names: list[str],
    replacement: str = "Author",
    mapping_path: str | None = None,
    backup: bool = True,
) -> dict:
    """Heuristic: anonymize a manuscript for blind review, reversibly: masks the
    named authors' self-citations and reference entries, scrubs identifying
    metadata, and FLAGS identifying prose without editing it. Then searches
    the saved file for the names: names_remaining and remaining_mentions say
    where one is left; tell the user. Not guaranteed: check before
    submitting; to remove a name for good use redact_text. Writes a private
    reversal mapping JSON (deanonymize_document). Auto-backup; refuses
    documents open in Word.
    """
    found: dict = {}

    def search_saved(pkg, result):
        found["v"] = _an.rescan_saved(file_path, author_names)

    result = _edit(
        file_path,
        lambda pkg: _an.anonymize_for_review(
            pkg, author_names, replacement=replacement,
            mapping_path=mapping_path,
        ),
        backup=backup, snapshot_op="anonymize_for_review", after_save=search_saved,
    )
    return _an.add_rescan(result, found.get("v"))


@_op
def deanonymize_document(
    file_path: str, mapping_path: str | None = None, backup: bool = True
) -> dict:
    """Reverse anonymize_for_review using its mapping file (default
    <name>.anonymization.json beside the document). Every recorded change
    is verified to still sit where the mapping says before anything is
    restored; if the document drifted, NOTHING is restored and the refusal
    lists every mismatch. The mapping file stays on disk to delete once the
    restore is confirmed. Auto-backup: prev/anchor slots in .ks4w-backups
    (backup=False skips rotation only); atomic validated save. Refuses
    documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _an.deanonymize(pkg, mapping_path=mapping_path),
        backup=backup,
    )


# ============================================ 2.5 structure, breaks, sections

_SECTION_BREAKS = {
    "section_next": "nextPage",
    "section_continuous": "continuous",
    "section_even": "evenPage",
    "section_odd": "oddPage",
}


@_op
def insert_break(
    file_path: str,
    type: str = "page",
    location: dict | None = None,
    backup: bool = True,
) -> dict:
    """Insert a break after the located paragraph. type: page starts a new
    page; section_next / section_continuous / section_even / section_odd
    start a new SECTION (own headers, margins, numbering; see
    set_section_properties, word_structure). location picks the paragraph
    (omit for document end). Auto-backup: prev/anchor slots in .ks4w-backups
    (backup=False skips rotation only); atomic validated save. Refuses
    documents open in Word.
    """
    if type != "page" and type not in _SECTION_BREAKS:
        raise WordMcpError(
            f"type must be one of: page | "
            + " | ".join(_SECTION_BREAKS) + f"; got {type!r}"
        )

    def _do(pkg: DocxPackage) -> dict:
        after_index, at_end = _loc_insert_args(pkg, location)
        if at_end:
            after_index = _last_paragraph_index(pkg)
        if type == "page":
            return _tx.add_page_break(pkg, after_index=after_index)
        return _fu.add_section_break(
            pkg, after_index=after_index, break_type=_SECTION_BREAKS[type]
        )

    return _edit(file_path, _do, backup=backup)


@_op
def change_heading_level(
    file_path: str,
    delta: int,
    heading_text: str | None = None,
    paragraph_index: int | None = None,
    subtree: bool = False,
    backup: bool = True,
) -> dict:
    """Promote (delta=-1) or demote (delta=1) a heading, addressed by exact
    heading_text or paragraph_index. subtree=True shifts every subordinate
    heading by the same delta, keeping the branch's shape. Refuses,
    changing nothing, when a level would leave 1-9 or comes from an
    outlineLvl override (use set_paragraph_format's outline_level).
    Auto-backup: prev/anchor slots in .ks4w-backups (backup=False skips
    rotation only); atomic validated save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _sx.change_heading_level(
            pkg, delta=delta, heading_text=heading_text,
            paragraph_index=paragraph_index, subtree=subtree,
        ),
        backup=backup,
    )


@_op
def move_section(
    file_path: str,
    heading_text: str,
    before_heading: str | None = None,
    after_heading: str | None = None,
    at_end: bool = False,
    backup: bool = True,
) -> dict:
    """Move a heading and its ENTIRE section (content and tables until the
    next same-or-higher heading) before or after another heading, or to the
    end. Sections are addressed by exact heading text; only headings match,
    so body prose repeating the words does not collide. Refuses moves that
    would cut fields or section breaks. Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _sx.move_section(
            pkg, heading_text, before_heading=before_heading,
            after_heading=after_heading, at_end=at_end,
        ),
        backup=backup,
    )


@_op
def set_section_properties(
    file_path: str,
    section: int = 0,
    orientation: str | None = None,
    page_width_pt: Points | None = None,
    page_height_pt: Points | None = None,
    margins_pt: dict | None = None,
    columns: dict | None = None,
    line_numbering: dict | str | None = None,
    backup: bool = True,
) -> dict:
    """Set one section's page size, orientation, margins, multi-column layout
    (columns: {count, space_pt, separator, widths_pt}), and manuscript line
    numbering (line_numbering: {count_by, start, restart, distance_pt};
    "none" removes it). Every response carries the section's full state;
    call with no change parameters to read current values. Auto-backup:
    prev/anchor slots in .ks4w-backups (backup=False skips rotation only);
    atomic validated save. Refuses documents open in Word.
    """
    if columns is not None:
        unknown = sorted(
            set(columns) - {"count", "space_pt", "separator", "widths_pt"}
        )
        if unknown:
            raise WordMcpError(
                f"columns got unknown key(s) {unknown}; it takes count, "
                "space_pt, separator, widths_pt"
            )
    if isinstance(line_numbering, str) and line_numbering != "none":
        raise WordMcpError(
            'line_numbering takes {count_by, start, restart, distance_pt} '
            'or "none" (removes)'
        )
    if isinstance(line_numbering, dict):
        unknown = sorted(
            set(line_numbering)
            - {"count_by", "start", "restart", "distance_pt"}
        )
        if unknown:
            raise WordMcpError(
                f"line_numbering got unknown key(s) {unknown}; it takes "
                "count_by, start, restart, distance_pt"
            )

    def _do(pkg: DocxPackage) -> dict:
        if columns is not None:
            _fu.set_columns(pkg, section=section, **columns)
        if line_numbering == "none":
            _fu.set_line_numbering(pkg, section=section, remove=True)
        elif isinstance(line_numbering, dict):
            _fu.set_line_numbering(pkg, section=section, **line_numbering)
        result = _fu.set_section_properties(
            pkg, section=section, orientation=orientation,
            page_width_pt=page_width_pt, page_height_pt=page_height_pt,
            margins_pt=margins_pt,
        )
        result["columns_set"] = columns is not None
        result["line_numbering_set"] = line_numbering is not None
        return result

    return _edit(file_path, _do, backup=backup)


#: list number formats are snake_case on the surface;
#: Word's own numFmt names (lowerLetter, ...) are accepted too.
_NUMFMT_NAMES = ("decimal", "decimalZero", "lowerLetter", "upperLetter", "lowerRoman",
                 "upperRoman", "ordinal", "bullet", "none")


def _word_numfmt(levels):
    """levels with each format given as Word's numFmt name."""
    if not isinstance(levels, list):
        return levels
    by_key = {n.lower(): n for n in _NUMFMT_NAMES}
    out = []
    for lv in levels:
        if isinstance(lv, dict) and isinstance(lv.get("format"), str):
            key = lv["format"].replace("_", "").replace("-", "").lower()
            if key in by_key:
                lv = {**lv, "format": by_key[key]}
        out.append(lv)
    return out


@_op
def insert_list(
    file_path: str,
    items: list,
    kind: str = "bullet",
    location: dict | None = None,
    continue_from: int | None = None,
    start_at: int | None = None,
    levels: list | None = None,
    backup: bool = True,
) -> dict:
    """Insert a bulleted or numbered list with real bullet/number glyphs
    (numbering.xml as needed). items: strings or {text, level}
    dicts (level 0-8 nests); kind: bullet | number. A call makes its own
    list, so numbering restarts at 1; continue_from (a num_id from
    list_elements) carries on an existing one and start_at restarts the new
    one at N. levels sets per-level formats: [{level, format, text, start,
    suffix, align, indent_pt, hanging_pt, font}], format one of decimal |
    lower_letter | upper_letter | lower_roman | upper_roman | bullet | none,
    text a label like '%1.%2.'.
    location picks the insertion point (omit for document end).
    Auto-backup to .ks4w-backups; atomic validated save. Refuses documents
    open in Word.
    """

    def _do(pkg: DocxPackage) -> dict:
        after_index, at_end = _loc_insert_args(pkg, location)
        return _ls.add_list(
            pkg, items, kind=kind, after_index=after_index, at_end=at_end,
            continue_from=continue_from, start_at=start_at, levels=_word_numfmt(levels),
        )

    return _edit(file_path, _do, backup=backup)


@_op
def set_list_numbering(
    file_path: str,
    num_id: int,
    restart_at: int | None = None,
    level: int = 0,
    continue_from: int | None = None,
    levels: list | None = None,
    force: bool = False,
    backup: bool = True,
) -> dict:
    """Change how one existing list numbers itself (num_id from
    list_elements(type='lists')). restart_at makes the list start at N by
    writing a startOverride on that level of this instance only, leaving
    every other list alone. continue_from folds this list into another
    instance so the two count as one run, and refuses when the two look
    different unless force. levels rewrites the per-level formats
    (insert_list documents the shape), first cloning the definition when
    other lists share it, so a per-list change stays per-list. Returns the
    resulting definition. Auto-backup: prev/anchor slots in .ks4w-backups
    (backup=False skips rotation only); atomic validated save. Refuses
    documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _ls.set_numbering(
            pkg, num_id, restart_at=restart_at, level=level,
            continue_from=continue_from, levels=_word_numfmt(levels), force=force,
        ),
        backup=backup,
    )


@_op
def set_textbox_text(
    file_path: str, box_index: int, text: str, backup: bool = True
) -> dict:
    """Replace the text of one text box (box_index from
    get_text(textbox=true)). Keeps the first paragraph's style and first
    run's formatting; '\\n' splits into multiple paragraphs; the
    mc:Fallback compatibility copy is rewritten to match. Boxes holding
    non-text content (nested tables, images) are refused rather than
    flattened. Auto-backup: prev/anchor slots in .ks4w-backups
    (backup=False skips rotation only); atomic validated save. Refuses
    documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _tbx.set_textbox_text(pkg, box_index, text),
        backup=backup,
    )


# ======================================== 2.6 headers, footers, page numbers


@_op
def set_header_footer(
    file_path: str,
    part: str,
    text: str,
    section: int = 0,
    ref_type: str = "default",
    alignment: str = "center",
    include_page_number: bool = False,
    replace_content: bool = False,
    backup: bool = True,
) -> dict:
    """Set a section's header or footer text, replacing the whole part.
    part: header | footer; ref_type: default | first | even (a different
    first page is ref_type='first', no section break). include_page_number
    appends a PAGE field. A part holding pictures, tables or fields is
    refused, naming them; replace_content=True DELETES them. To add instead,
    insert_paragraphs, insert_image and create_table take a header/footer
    location; page numbers alone: set_page_numbers. Auto-backup; atomic save.
    Refuses documents open in Word.
    """
    if part not in ("header", "footer"):
        raise WordMcpError(f"part must be 'header' or 'footer', got {part!r}")
    return _edit(
        file_path,
        lambda pkg: _fu.set_header_footer(
            pkg, part, text, section=section, ref_type=ref_type,
            alignment=alignment, include_page_number=include_page_number,
            replace_content=replace_content,
        ),
        backup=backup,
    )


@_op
def set_page_numbers(
    file_path: str,
    section: int = 0,
    position: str | None = None,
    alignment: str = "center",
    prefix: str = "",
    x_of_y: bool = False,
    format: dict | None = None,
    backup: bool = True,
) -> dict:
    """One tool owns page numbering. position: header | footer inserts a PAGE
    field (x_of_y renders 'Page N of M', prefix prepends text); format:
    {number_format, start_at} sets the per-section numbering format
    (lowerRoman front matter, decimal restarting at 1 for the body). Give
    either or both. Auto-backup: prev/anchor slots in .ks4w-backups
    (backup=False skips rotation only); atomic validated save. Refuses
    documents open in Word.
    """
    if position is None and format is None:
        raise WordMcpError(
            "give position to insert page numbers, format to set their "
            "format, or both"
        )
    fmt = format or {}
    unknown = sorted(set(fmt) - {"number_format", "start_at"})
    if unknown:
        raise WordMcpError(
            f"format got unknown key(s) {unknown}; it takes number_format "
            "and start_at"
        )
    if position is None and fmt and "number_format" not in fmt:
        raise WordMcpError(
            "start_at alone is ambiguous; give number_format or position "
            "too"
        )

    def _do(pkg: DocxPackage) -> dict:
        out: dict = {}
        if position is not None:
            out.update(_fu.add_page_numbers(
                pkg, section=section, position=position,
                alignment=alignment, prefix=prefix,
                start_at=fmt.get("start_at"), x_of_y=x_of_y,
            ))
        if fmt.get("number_format") is not None:
            out.update(_fu.set_page_number_format(
                pkg, section=section, number_format=fmt["number_format"],
                start_at=fmt.get("start_at"),
            ))
        return out

    return _edit(file_path, _do, backup=backup)


@_op
def setup_chapter_headers(
    file_path: str,
    level: int = 1,
    include_number: bool = False,
    alignment: str = "right",
    first_page_blank: bool = True,
    scope: str | list = "auto",
    backup: bool = True,
) -> dict:
    """Put the current chapter title in the running header via a STYLEREF
    field on the Heading style of `level`: Word's standard mechanism,
    evaluated per page, no per-chapter section breaks needed.
    include_number adds the heading number; scope 'auto' targets every
    section with such headings; first_page_blank sets titlePg. Watermarks
    survive; other header content is replaced. Auto-backup: prev/anchor
    slots in .ks4w-backups (backup=False skips rotation only); atomic
    validated save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _ch.setup_chapter_headers(
            pkg, level=level, include_number=include_number,
            alignment=alignment, first_page_blank=first_page_blank,
            scope=scope,
        ),
        backup=backup,
    )


# ===================== 2.7 images, charts, equations, and inline objects


@_op
def insert_image(
    file_path: str,
    image_path: str,
    location: dict | None = None,
    width_pt: Points | None = None,
    alignment: str = "center",
    wrap: str | None = None,
    position: dict | None = None,
    z_order: int | None = None,
    allow_overlap: bool = True,
    distance_pt: dict | None = None,
    wrap_text: str | None = None,
    backup: bool = True,
) -> dict:
    """Insert an image (PNG/JPEG/GIF/BMP/TIFF) at the located position (omit
    location for document end); aspect ratio kept, width defaults to the
    native size capped at 6.5in. Without wrap the image is INLINE in its own
    paragraph, aligned by alignment. With wrap it FLOATS, anchored to the
    located paragraph and adding no paragraph of its own: wrap is square |
    tight | through | top_and_bottom | behind | in_front; wrap_text is the
    side text flows down (both_sides | left | right | largest); position is
    {horizontal, vertical}, each taking relative_to (page | margin | column
    | character | paragraph | line | *_margin) plus align or offset_pt;
    z_order stacks; distance_pt is the gap per side. Addressable via
    list_elements(type='images'). Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """

    def _insert(pkg, location, _story_kind) -> dict:
        after_index, at_end = _loc_insert_args(pkg, location)
        out = _md.add_image(
            pkg, image_path, after_index=after_index, at_end=at_end,
            width_pt=width_pt, alignment=alignment, wrap=wrap,
            position=position, z_order=z_order, allow_overlap=allow_overlap,
            distance_pt=distance_pt, wrap_text=wrap_text,
        )
        # the id insert_caption and set_image take. A
        # model given none sent the relationship id ("rId9") every time.
        if _story_kind is None and str(out.get("image_added", "")).startswith("word/"):
            target = out["image_added"][len("word/"):]
            ids = [e["index"] for e in _md.list_images(pkg) if e.get("target") == target]
            if ids:
                out["image_id"] = ids[-1]
        return out

    return _edit(file_path, lambda pkg: _story_edit(pkg, location, _insert),
                 backup=backup)


@_op
def set_image(
    file_path: str,
    image_id: int,
    source: str | None = None,
    width_pt: Points | None = None,
    alt_text: str | None = None,
    alt_title: str | None = None,
    wrap: str | None = None,
    position: dict | None = None,
    z_order: int | None = None,
    allow_overlap: bool | None = None,
    distance_pt: dict | None = None,
    wrap_text: str | None = None,
    force: bool = False,
    track: bool | None = None,
    author: Author = None,
    keep_width: bool | None = None,
    backup: bool = True,
) -> dict:
    """Set properties on one image (image_id from
    list_elements(type='images')): source swaps the image file keeping
    placement and display size (same file type as the original); width_pt
    resizes with aspect ratio kept, inline or floating; alt_text (plus
    optional alt_title) sets accessibility alt text. wrap moves the image
    between the text flow and the page: 'inline' returns it to the flow,
    square | tight | through | top_and_bottom | behind | in_front float it,
    and position, z_order, wrap_text, allow_overlap, and distance_pt (see
    insert_image) adjust a floating one. Anything not named is left as it
    was. A hand-edited wrap outline refuses unless force. Parameters are
    complementary. track with source records the swap as a tracked change
    by author (left out, the user's own name; author="assistant" signs as
    "AI Assistant via KS4Word"): the old picture is marked deleted and the new one, of any
    image type, inserted beside it with the old width and its own
    proportions (keep_width=false: its own size; width_pt: that width);
    the other arguments then apply to the new picture, whose image_id the
    result gives. Word tracks no size, alt text or wrap change, so without
    source those apply directly. Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    placement = any(
        v is not None for v in
        (wrap, position, z_order, allow_overlap, distance_pt, wrap_text)
    )
    if source is None and width_pt is None and alt_text is None and (
        not placement
    ):
        raise WordMcpError(
            "give source, width_pt, alt_text, and/or a placement "
            "(wrap, position, z_order, wrap_text, allow_overlap, "
            "distance_pt); nothing to set"
        )
    if alt_title is not None and alt_text is None:
        raise WordMcpError("alt_title goes with alt_text")
    swap = bool(track) and source is not None
    if keep_width is not None and not swap:
        raise WordMcpError(
            "keep_width sizes the new picture of a tracked swap; pass it with "
            "track=true and source, or leave it out")

    def _do(pkg: DocxPackage) -> dict:
        changed: dict = {}
        target = image_id
        if swap:
            name, _initials, name_source = _authorship.signer(author)
            changed.update(_md.replace_image_tracked(
                pkg, image_id, source, author=name,
                keep_width=True if keep_width is None else keep_width,
                width_pt=width_pt))
            changed["tracked_as"] = name
            changed["author_source"] = name_source
            target = changed["image_id"]
        else:
            if source is not None:
                changed.update(_md.replace_image(pkg, image_id, source))
            if width_pt is not None:
                changed.update(_md.resize_image(pkg, image_id, width_pt=width_pt))
        if alt_text is not None:
            changed.update(_sx.set_image_alt_text(
                pkg, target, description=alt_text, title=alt_title
            ))
            changed.pop("alt_text_kept", None)
        if placement:
            changed.update(_md.set_image_placement(
                pkg, target, wrap=wrap, position=position,
                z_order=z_order, allow_overlap=allow_overlap,
                distance_pt=distance_pt, wrap_text=wrap_text, force=force,
            ))
        if track and not swap:
            changed["not_tracked"] = (
                "Word records no tracked change for a picture's size, alt text "
                "or wrap, so these were applied directly; a swap with source "
                "is what track records")
        return changed

    return _edit(file_path, _do, backup=backup)


@_op
def export_images(
    file_path: str, output_dir: str, prefix: str | None = None
) -> dict:
    """Export every image in the document to files in output_dir, named by
    list_elements(type='images') index plus the original extension
    (image0.png, ...; prefix replaces 'image'). Media referenced only from
    headers/footers/notes gets the next indices with the referencing part
    reported. Each entry reports the output file, native pixel dimensions,
    and where the image appears. Collisions with existing files are refused
    before anything is written. Read-only against the document.
    """
    return _dio.extract_images(DocxPackage(file_path), output_dir,
                               prefix=prefix)


@_op
def insert_chart(
    file_path: str,
    chart_type: str,
    data: list | dict | str,
    title: str | None = None,
    width_pt: Points | None = None,
    height_pt: Points | None = None,
    location: dict | None = None,
    alignment: str = "center",
    legend: bool = True,
    colors: list | None = None,
    backup: bool = True,
) -> dict:
    """Insert a native, theme-following Word chart from data. chart_type: bar
    | column | line | pie | scatter. data: rows (first row series names,
    first column categories), a {categories, series} dict (scatter: x/y per
    series), or a .csv/.json path. Renders everywhere and Edit Data works
    in Word. colors: one hex per series; other chart types and ragged data
    refused. Auto-backup: prev/anchor slots in .ks4w-backups (backup=False
    skips rotation only); atomic validated save. Refuses documents open in
    Word.
    """

    def _do(pkg: DocxPackage) -> dict:
        after_index, at_end = _loc_insert_args(pkg, location)
        return _charts.add_chart(
            pkg, chart_type, data, title=title, width_pt=width_pt,
            height_pt=height_pt, after_index=after_index, at_end=at_end,
            alignment=alignment, legend=legend, colors=colors,
        )

    return _edit(file_path, _do, backup=backup)


@_op
def set_chart_data(
    file_path: str,
    chart_id: int,
    data: list | dict | str,
    series_names: list | None = None,
    backup: bool = True,
) -> dict:
    """Replace a bar/column/line/pie/scatter chart's data in place (chart_id
    from list_elements(type='charts')): caches, range formulas, and the
    embedded workbook are rewritten together, formatting preserved. data
    takes insert_chart's shapes and must keep the series COUNT (point count
    may change); series_names renames. Chartex/modern, combo, 3D, and
    series-count changes are refused. Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _charts.update_chart_data(
            pkg, chart_id, data, series_names=series_names
        ),
        backup=backup,
    )


@_op
def insert_equation(
    file_path: str,
    latex: str,
    display: bool = True,
    location: dict | None = None,
    at_text: str | None = None,
    occurrence: int | None = None,
    backup: bool = True,
) -> dict:
    """Insert a LaTeX equation as NATIVE, editable Word math. display=True: a
    block equation at the located position; display=False: inline right
    after at_text. Covers fractions, roots, sums/integrals, matrices,
    cases, align*, Greek, \\text{}. Unconvertible LaTeX refuses, document
    unmodified; read equations with list_elements(type='equations'), never
    get_text. Auto-backup: prev/anchor slots in .ks4w-backups (backup=False
    skips rotation only); atomic validated save. Refuses documents open in
    Word.
    """
    _eq.check_latex_length(latex)  # before the lock, the backup and any parsing
    if display:
        def _do(pkg: DocxPackage) -> dict:
            after_index, at_end = _loc_insert_args(pkg, location)
            return _eq.add_equation(
                pkg, latex, display=True, after_index=after_index,
                at_end=at_end,
            )

        return _eq.note_split_part(latex, _edit(file_path, _do, backup=backup))
    if at_text is None:
        raise WordMcpError(
            "display=False (inline) requires at_text: the equation "
            "lands right after it within that paragraph"
        )
    return _eq.note_split_part(latex, _edit(
        file_path,
        lambda pkg: _eq.add_equation(
            pkg, latex, display=False, anchor_text=at_text,
            occurrence=_tx.require_unique(pkg, at_text, occurrence, what="at_text"),
        ),
        backup=backup,
    ))


@_op
def insert_bookmark(
    file_path: str, name: str, at_text: str, occurrence: int | None = None,
    backup: bool = True,
) -> dict:
    """Bookmark a text range by name: the target insert_cross_reference
    points at, a stable {"bookmark": name} address for every
    location-taking tool, and the anchor internal hyperlinks jump to.
    Names: letters, digits, underscore, starting with a letter, max 40
    chars; duplicates refused. Remove later with
    delete_element(type='bookmark'). Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _fl.add_bookmark(
            pkg, name, anchor_text=at_text,
            occurrence=_tx.require_unique(pkg, at_text, occurrence, what="at_text"),
        ),
        backup=backup,
    )


@_op
def insert_hyperlink(
    file_path: str, at_text: str, url: str, occurrence: int | None = None,
    allow_local_file: bool = False,
    backup: bool = True,
) -> dict:
    """Turn existing text (the occurrence-th match of at_text) into an
    external hyperlink styled with the Hyperlink character style; text
    already inside a link is refused. url: http, https or mailto; a file on
    a disk or share needs allow_local_file=true; programs and scripts are
    refused. To remove a link but keep its text, use
    delete_element(type='hyperlink'). Auto-backup; atomic validated save.
    Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _fl.add_hyperlink(
            pkg, anchor_text=at_text, url=url,
            occurrence=_tx.require_unique(pkg, at_text, occurrence, what="at_text"),
            allow_local_file=allow_local_file,
        ),
        backup=backup,
    )


@_op
def insert_caption(
    file_path: str,
    text: str,
    table_index: int | None = None,
    after_text: str | None = None,
    image_id: int | None = None,
    label: str = "Table",
    above: bool | None = None,
    backup: bool = True,
) -> dict:
    """Insert a numbered caption (SEQ field), 'Table N: text', above a table
    or below an image (image_id from list_elements; above flips either), or
    after the paragraph holding after_text. label: Table | Figure | Equation; Word
    recomputes the numbers on field update, and insert_reference_list can
    build a List of Tables/Figures from these entries. Auto-backup:
    prev/anchor slots in .ks4w-backups (backup=False skips rotation only);
    atomic validated save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _fl.add_caption(
            pkg, table_index=table_index, after_anchor=after_text,
            image_index=image_id,
            label=label, text=text, above=above,
        ),
        backup=backup,
    )


_DELETE_TYPES = (
    "equation", "image", "chart", "bookmark", "hyperlink", "caption",
    "reference_list", "content_control",
)


def _int_id(type_name: str, id) -> int:
    if isinstance(id, bool) or not isinstance(id, int):
        raise WordMcpError(
            f"type {type_name!r} takes an int id: its "
            "list_elements index"
        )
    return id


@_op
def delete_element(
    file_path: str,
    type: str,
    id: int | str | None = None,
    location: dict | None = None,
    backup: bool = True,
) -> dict:
    """Delete one document element that has no lifecycle tool of its own.
    type: equation | image | chart | bookmark | hyperlink | caption |
    reference_list | content_control. Address equations, images, charts by
    their list_elements index; reference_list (TOC, List of
    Tables/Figures, index) by its read order; bookmarks by name (markers
    go, the text stays; Word-internal underscore names refused); hyperlinks
    by target url in `id` and/or a location search on the link text (the
    link is unwrapped, display text kept, the relationship dropped once
    unshared; several matches without occurrence refuse loudly listing
    every candidate); captions by location (Caption-styled paragraphs
    only); content controls by tag or index (the whole control including
    content; locked controls refused). Deleting an image or chart also
    removes its media, chart, and embedded-workbook parts once nothing else
    references them. Objects with lifecycle tools stay there: notes in
    manage_note (word_references), comments in manage_comment
    (word_review), sources in manage_source (word_references), tables in
    delete_table, paragraphs in delete_paragraphs. Auto-backup:
    prev/anchor slots in .ks4w-backups (backup=False skips rotation only);
    atomic validated save. Refuses documents open in Word.
    """
    if type not in _DELETE_TYPES:
        raise WordMcpError(
            f"unknown type {type!r}; one of: " + " | ".join(_DELETE_TYPES)
        )
    if type in ("equation", "image", "chart", "reference_list", "bookmark",
                "content_control") and location is not None:
        raise WordMcpError(
            f"type {type!r} is id-addressed; location applies to "
            "hyperlink and caption only"
        )
    if type == "equation":
        idx = _int_id(type, id)
        return _edit(file_path, lambda pkg: _eq.delete_equation(pkg, idx),
                     backup=backup)
    if type == "image":
        idx = _int_id(type, id)
        return _edit(file_path, lambda pkg: _md.delete_image(pkg, idx),
                     backup=backup)
    if type == "chart":
        idx = _int_id(type, id)
        return _edit(file_path, lambda pkg: _charts.delete_chart(pkg, idx),
                     backup=backup)
    if type == "reference_list":
        idx = _int_id(type, id)
        return _edit(file_path, lambda pkg: _tc.delete_toc(pkg, which=idx),
                     backup=backup)
    if type == "bookmark":
        if not isinstance(id, str) or not id:
            raise WordMcpError("type 'bookmark' takes id: the bookmark name")
        return _edit(file_path, lambda pkg: _fl.delete_bookmark(pkg, id),
                     backup=backup)
    if type == "hyperlink":
        if id is None and location is None:
            raise WordMcpError(
                "type 'hyperlink' takes id (the target url) and/or "
                "location ({'search': {'text': ..., 'occurrence'?: n}} on "
                "the link text)"
            )
        if id is not None and not isinstance(id, str):
            raise WordMcpError(
                "type 'hyperlink' takes a string id: the target url "
                "(internal anchors as '#name')"
            )
        anchor_text = None
        occurrence = None
        if location is not None:
            search = location.get("search") if isinstance(location, dict) \
                else None
            if not isinstance(search, dict) or "text" not in search:
                raise WordMcpError(
                    "hyperlink location takes the search selector: "
                    "{'search': {'text': ..., 'occurrence'?: n}}"
                )
            anchor_text = search["text"]
            occurrence = search.get("occurrence")
        return _edit(
            file_path,
            lambda pkg: _fl.delete_hyperlink(
                pkg, anchor_text=anchor_text, url=id, occurrence=occurrence
            ),
            backup=backup,
        )
    if type == "caption":
        if location is None:
            raise WordMcpError(
                "type 'caption' is addressed by location (a Caption-styled "
                "paragraph)"
            )
        if id is not None:
            raise WordMcpError("type 'caption' has no id scheme; use location")

        def _do(pkg: DocxPackage) -> dict:
            r = resolve_location(pkg, location)
            paras = pkg.body().findall(qn("w:p"))
            if r.paragraph_index >= len(paras):
                raise TargetNotFound(
                    f"paragraph {r.paragraph_index} does not exist"
                )
            p = paras[r.paragraph_index]
            pstyle = p.find(qn("w:pPr") + "/" + qn("w:pStyle"))
            from .ops.styleident import is_builtin as _is_builtin

            if pstyle is None or not _is_builtin(pkg, pstyle.get(qn("w:val")), "caption"):
                raise WordMcpError(
                    f"paragraph {r.paragraph_index} is not Caption-styled; "
                    "refusing to delete it as a caption (use "
                    "delete_paragraphs for prose)"
                )
            text = _rd.paragraph_text(p)
            p.getparent().remove(p)
            pkg.mark_dirty()
            return {"deleted_caption": r.paragraph_index, "text": text}

        return _edit(file_path, _do, backup=backup)
    # content_control
    if id is None:
        raise WordMcpError(
            "type 'content_control' takes id: a tag (string) or a "
            "list_elements(type='content_controls') index (int)"
        )
    if isinstance(id, str):
        kw = {"tag": id}
    else:
        kw = {"index": _int_id(type, id)}
    return _edit(
        file_path,
        lambda pkg: _fm.delete_content_control(pkg, **kw),
        backup=backup,
    )


# ============================= 2.13 templates, forms, and content controls


@_op
def apply_template(
    file_path: str,
    reference_path: str,
    include_page_geometry: bool = True,
    backup: bool = True,
) -> dict:
    """Restyle this document to match a reference document: styles, theme,
    fonts, layout settings, optionally page geometry. This is also the
    import-styles-from-another-document tool: style definitions are
    remapped by name, unmatched styles preserved, content untouched.
    Page geometry is the reference's first section; a warning names mixed
    setups and any orientation change.
    Auto-backup: prev/anchor slots in .ks4w-backups (backup=False skips
    rotation only); atomic validated save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _tp.apply_template(
            pkg, reference_path, include_page_geometry=include_page_geometry
        ),
        backup=backup,
    )


@_op
def fill_template(
    file_path: str,
    data: dict,
    missing: str = "error",
    backup: bool = True,
) -> dict:
    """Fill a template IN PLACE: replace every {{name}} with data[name] (safe
    across fragmented runs, first run's formatting kept) and set
    MERGEFIELDs as plain text. In a value \\n is a line break; a blank line
    starts a new paragraph when the placeholder fills its paragraph.
    missing: 'error' refuses a missing key; 'skip' leaves markers; 'empty'
    fills blank. Names: list_elements(type='template_placeholders'); filled
    COPIES: mail_merge. Auto-backup; atomic validated save. Refuses
    documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _mm.fill_template(pkg, data, missing=missing),
        backup=backup,
    )


@_op
def mail_merge(
    template_path: str,
    data_rows: list[dict] | str,
    output_dir: str,
    filename_pattern: str = "{row_index}.docx",
    missing: str = "error",
) -> dict:
    """Mail merge: one filled .docx per data row, saved into output_dir.
    data_rows: a list of dicts, or a path to a .csv (header = placeholder
    names) or .json (array of objects). filename_pattern supports
    {row_index} (1-based) and any {column}. Refuses BEFORE writing anything
    on existing-file collisions, duplicate output names, or
    (missing='error') rows lacking values the template needs. The template
    file is never modified.
    """
    return _mm.mail_merge(
        template_path, data_rows, output_dir,
        filename_pattern=filename_pattern, missing=missing,
    )


@_op
def set_form_fields(
    file_path: str,
    values: FormValues,
    missing: str = "error",
    backup: bool = True,
) -> dict:
    """Set form-field values by name (legacy fields) or tag/alias (content
    controls): text fields take strings, checkboxes booleans, dropdowns
    only their options. Duplicate names refused unless bound to one value.
    A control bound to the document's data or properties gets the value
    there too (bound_data_updated). missing='error' refuses, changing
    nothing, when a key matches no field; 'skip' reports them. Fields:
    list_elements(type='form_fields'). Auto-backup; atomic validated save.
    Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _fm.fill_form_fields(pkg, values, missing=missing),
        backup=backup,
    )


@_op
def insert_content_control(
    file_path: str,
    tag: str,
    after_text: str,
    alias: str | None = None,
    text: str = "",
    occurrence: int | None = None,
    backup: bool = True,
) -> dict:
    """Insert a new PLAIN-TEXT content control (inline SDT) right after
    after_text text (occurrence picks the match), with a unique tag
    (refused if it exists) and optional alias and initial text. Plain text
    is the one control type built safely; checkbox, dropdown, date,
    picture, and repeating controls are refused. Fill it later via
    set_form_fields or set_content_control by tag. Auto-backup: prev/anchor
    slots in .ks4w-backups (backup=False skips rotation only); atomic
    validated save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _fm.insert_content_control(
            pkg, tag=tag, after_anchor=after_text, alias=alias, text=text,
            occurrence=_tx.require_unique(pkg, after_text, occurrence,
                                          what="after_text"),
        ),
        backup=backup,
    )


@_op
def set_content_control(
    file_path: str,
    value: ControlValue,
    tag: str | None = None,
    index: int | None = None,
    backup: bool = True,
) -> dict:
    """Set one content control's value, addressed by tag or by
    list_elements(type='content_controls') index (exactly one). Text,
    rich-text, combo, and date controls take a string; checkboxes a
    boolean; dropdowns one of their options. A control bound to the
    document's data or properties gets the value there too, as do controls
    bound with it. Locked, gallery, repeating section, citation, picture
    and group controls refuse. Auto-backup in .ks4w-backups; atomic
    validated save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _fm.set_content_control_value(
            pkg, value, tag=tag, index=index
        ),
        backup=backup,
    )


@_op
def apply_manuscript_format(
    file_path: str,
    style: str,
    running_head: str | None = None,
    author_last_name: str | None = None,
    backup: bool = True,
) -> dict:
    """Apply a style's manuscript conventions where publicly
    well-defined: apa7 (= apa7-student), apa7-professional (adds the
    running head), mla9 (surname + page header), chicago17 (= turabian).
    All hang-indent a found reference list. Contested choices and a header
    holding a field are NOT applied, itemized in not_applied;
    IEEE/Vancouver/ASA/Harvard are journal-specific and refused.
    Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    return _edit(
        file_path,
        lambda pkg: _sc2.apply_manuscript_format(
            pkg, style, running_head=running_head,
            author_last_name=author_last_name,
        ),
        backup=backup,
    )


# ================================== 2.14 protection and watermarks


@_op
def set_document_protection(
    file_path: str,
    protection: str = "tracked_changes",
    password: str | None = None,
    restrict_formatting: bool = False,
    backup: bool = True,
) -> dict:
    """Restrict editing, or lift the restriction. protection: read_only |
    comments | tracked_changes | forms | none (removal, the set-to-none
    idiom). tracked_changes forces every recipient edit to be tracked (the
    send-for-review mode). Password hashing is Word-compatible SHA-512,
    NOT encryption (com_save_document's password encrypts); read state with
    get_protection. Auto-backup: prev/anchor slots in .ks4w-backups
    (backup=False skips rotation only); atomic validated save. Refuses
    documents open in Word.
    """
    if protection == "none":
        if restrict_formatting:
            raise WordMcpError(
                "protection='none' removes protection; drop restrict_formatting"
            )
        # password is the restriction's own password, needed to lift a
        # restriction that was set with one.
        return _edit(
            file_path, lambda pkg: _pr.remove_document_protection(pkg, password),
            backup=backup, snapshot_op="set_document_protection",
        )
    # values are snake_case; Word's own names
    # (readOnly, trackedChanges) are accepted too and mean the same.
    mode = _pr.MODE_FROM_VALUE.get(protection, protection)
    if mode not in _pr.MODE_FROM_VALUE.values():
        raise WordMcpError(
            "protection must be one of read_only | comments | tracked_changes | "
            f"forms | none, got {protection!r}")
    return _edit(
        file_path,
        lambda pkg: _pr.set_document_protection(
            pkg, edit=mode, password=password,
            restrict_formatting=restrict_formatting,
        ),
        backup=backup, snapshot_op="set_document_protection",
    )


@_op
def set_watermark(
    file_path: str,
    watermark: dict | str,
    backup: bool = True,
) -> dict:
    """Set or remove the page watermark. watermark: {text, color, opacity,
    diagonal} draws a text watermark behind the text on every page (all
    header parts; compatible with Word's own Remove Watermark command);
    "none" removes existing watermark shapes from every header. Setting a
    new watermark replaces the old one. Auto-backup: prev/anchor slots in
    .ks4w-backups (backup=False skips rotation only); atomic validated
    save. Refuses documents open in Word.
    """
    if watermark == "none":
        return _edit(file_path, lambda pkg: _fu.remove_watermark(pkg),
                     backup=backup)
    if isinstance(watermark, dict) and "image" in watermark:
        raise UnsupportedStructure(
            "image watermarks are not supported in v2.0 (no ops builder "
            "exists); the dict form is text-only"
        )
    if isinstance(watermark, dict) and "text" in watermark:
        unknown = sorted(
            set(watermark) - {"text", "color", "opacity", "diagonal"}
        )
        if unknown:
            raise WordMcpError(
                f"watermark got unknown key(s) {unknown}; it takes text, "
                "color, opacity, diagonal"
            )
        return _edit(
            file_path,
            lambda pkg: _fu.add_watermark(
                pkg, watermark["text"],
                color=watermark.get("color", "silver"),
                opacity=watermark.get("opacity", 0.5),
                diagonal=watermark.get("diagonal", True),
            ),
            backup=backup,
        )
    raise WordMcpError('watermark takes {"text": ...} or "none"')


# ================================================= 2.15 COM tier (Word app)


@_op
def com_word_status() -> dict:
    """Check Word's state: interactive_state (ready | busy | blocked |
    serving | not_running), open documents with dirty/autosave flags,
    com_serialization (which operation holds the server's COM lock; back
    off while held), and pending_dialogs from the OS window layer, seen
    even while COM is blocked: blocked=true means a modal dialog needs a
    HUMAN to dismiss it. Use before live editing and saves. Read-only.
    """
    from .com import bridge, dialogs, live

    if _live_closed():
        # with word_app forbidden at launch this read
        # still attached to the user's running Word and listed every open
        # document's path. It now reports this server's own state only.
        from .com import serial as _serial
        from .surface import copy as _copy

        return {
            "word_running": None,
            "probed": False,
            "reason": "this server's launch settings (KS4W_FORBID=word_app) turn off "
                      "every route to the running Word, so it was not looked at",
            "decided_by": _copy.SETTINGS_OWNER,
            "com_serialization": _serial.lock_snapshot(),
        }
    out = bridge.word_status()
    status = live.interactive_status()
    out["interactive_state"] = status["interactive_state"]
    if status["open_documents"]:
        out["open_documents"] = status["open_documents"]
    if status.get("protected_view_documents"):
        out["protected_view_documents"] = status["protected_view_documents"]
    if status.get("com_serialization"):
        out["com_serialization"] = status["com_serialization"]
    # the cross-process live lock, so "wait until no COM
    # operation" cannot look satisfied while another server holds Word.
    out["live_lock"] = status.get("live_lock")
    pending = dialogs.pending_dialogs()
    if pending:
        out["pending_dialogs"] = pending
        out["blocked"] = True
        ours = {p for pids in list(bridge._INVISIBLE_PIDS.values()) for p in pids}
        mine = [d for d in pending if d.get("pid") in ours]
        if mine:
            # the dialog is in this server's own hidden Word.
            op = (out.get("com_serialization") or {}).get("current_op", {}).get(
                "name") or "a Word operation"
            out["dialog_owner"] = "this server's hidden Word"
            out["dialog_hint"] = (
                f"the dialog is in the hidden Word this server started for {op}, so no one "
                "can see it to answer it. The operation is cancelled when its timeout runs "
                "out, which closes that Word; restarting the server also clears it. Do not "
                "retry COM operations until then."
            )
        else:
            out["dialog_hint"] = (
                "a modal dialog is open in Word and blocks COM until a human "
                "dismisses it; do not retry COM operations while it is up"
            )
    return out


@_op
def com_refresh_fields(file_path: str) -> dict:
    """Update every field in every story (body, headers, footers, notes: TOC
    page numbers, PAGEREF, SEQ, cross-references) via an invisible Word,
    reporting counts per story. Use after inserting a TOC or caption
    list, or after any edit that shifts pages. PAGE and NUMPAGES in headers
    and footers keep their cached values; Word recomputes them at layout.
    Saved in place; Word records its own user name as last editor, and
    last_modified_by_changed {from, to} says when it changed. Requires Word.
    """
    from .com import bridge

    return bridge.refresh_fields(file_path)


@_op
def com_export_pdf(file_path: str, pdf_path: str | None = None, overwrite: bool = False) -> dict:
    """Export the document to PDF via an invisible Word instance with full
    fidelity (fields resolved, footnotes, TOC, headers/footers, images).
    pdf_path defaults to the source filename with .pdf extension in the
    same directory. A PDF already at that path is refused (CONFLICT) and
    left as it is, unless overwrite=True, which replaces it; the replaced
    PDF is not kept. The source .docx is never modified. Requires Word
    installed.
    """
    from .com import bridge

    return bridge.export_pdf(file_path, pdf_path, overwrite=overwrite)


@_op
def com_import_pdf(pdf_path: str, output_path: str | None = None) -> dict:
    """Convert a PDF to .docx via Word's built-in PDF reflow, in a dedicated
    invisible Word instance. Output defaults next to the PDF with a .docx
    extension; an existing output file is refused; the produced .docx is
    validated by a full package round-trip. Text-based PDFs convert well,
    complex layouts may reflow imperfectly, and scanned image PDFs yield
    little or no text (Word does not OCR; a near-zero word count triggers
    an explicit warning). Requires Word installed.
    """
    from .com import convert

    return convert.import_pdf(pdf_path, output_path)


@_op
def com_multi_document(
    action: str,
    files: list[str],
    output_path: str | None = None,
    author: CompareAuthor = None,
    section_break_between: bool = True,
    timeout: float = 90,
) -> dict:
    """Word-native multi-document operations through an invisible instance.
    action=compare diffs two versions of a draft (files=[original,
    revised]): a NEW document where every difference is a tracked change,
    plus a revision summary; author names the change author (default: the
    user's own name; author="assistant" labels them "AI Assistant via
    KS4Word"); output defaults to <revised>_COMPARE.docx. action=combine
    merges two reviewers' tracked changes into one unified redline
    (files=[original, revised]), both sets of revisions keeping their
    original attributions; author labels only differences no reviewer had
    tracked (default: the user's own name); output defaults beside the
    original. action=merge concatenates two or
    more whole documents in order into ONE new file; each file keeps its own
    page setup, headers, footers and page numbering, and where two files
    define a style of the same name the first file's wins.
    section_break_between=true starts every file on a new page; false lets
    each start as its own first section says (chapters from split_document
    come back with their original page flow); output_path is required. To insert a
    document INTO another at a chosen position use insert_document; for one
    table, copy_table. Input files are never modified; the result is a
    new file written to disk. Requires Word installed; documents need not
    be open.
    """
    from .com import bridge

    if not isinstance(files, list) or not files:
        raise WordMcpError("files takes a non-empty list of .docx paths")
    if action in ("compare", "combine"):
        if len(files) != 2:
            raise WordMcpError(
                f"{action} takes files=[original, revised] (exactly two)"
            )
        if section_break_between is not True:
            raise WordMcpError("section_break_between applies to merge only")
        # One identity: the name every other edit signs with, unless the call
        # names another (or the reserved "assistant"). An email address never
        # labels anything.
        note = None
        if _authorship.is_email(author):
            note = _authorship.email_note(_authorship.signer(None)[0])
        label, _initials, source = _authorship.signer(author)
        if action == "compare":
            out = bridge.compare_documents(
                files[0], files[1], output_path, author=label, timeout=timeout
            )
        else:
            out = bridge.combine_documents(
                files[0], files[1], output_path, author=label, timeout=timeout
            )
        if isinstance(out, dict):
            if action == "compare" or out.pop("author_confirmed", False):
                out["tracked_as"] = label
                out["author_source"] = source
            else:
                # combine: Word chose the names; never claim one it did not use
                out["author_note"] = (
                    f"Word did not confirm {label!r} as the author of the changes no reviewer "
                    "had tracked; revision_authors lists the names Word used. Tell the user "
                    "which names the combined file shows.")
            if note:
                out["author_note"] = (out.get("author_note", "") + " " + note).strip()
        return out
    if action == "merge":
        if len(files) < 2:
            raise WordMcpError("merge takes two or more files")
        if author is not None:
            raise WordMcpError("author applies to compare and combine only")
        if output_path is None:
            raise WordMcpError("merge requires output_path")
        return bridge.merge_documents(
            files, output_path, section_break_between=section_break_between,
            timeout=timeout,
        )
    raise WordMcpError("action must be compare | combine | merge")


@_op
def com_save_document(
    file_path: str,
    save: bool = True,
    close: bool = False,
    password: str | None = None,
    output_path: str | None = None,
) -> dict:
    """Save, close, or encrypt a document through Word. Default: tells the
    user's running Word to save the open document so file tools read the
    current state (Option C: live edits stay unsaved until requested here
    or by the user). close=True also closes it, releasing the lock
    (save=False discards unsaved changes). password saves a
    VERIFIED AES-encrypted copy via an invisible instance (output_path saves it
    elsewhere). Serialized, alert-suppressed, retried; no save
    dialog can block Word. Requires Word installed.
    """
    from .com import bridge

    if password is not None:
        if close or not save:
            raise WordMcpError(
                "password mode saves an encrypted copy via an invisible "
                "instance; it does not combine with close or save=False"
            )
        return bridge.save_with_password(file_path, output_path,
                                         password=password)
    if output_path is not None:
        raise WordMcpError("output_path applies to password mode only")
    if close:
        return bridge.close_open_document(file_path, save=save)
    if not save:
        raise WordMcpError(
            "nothing to do: save=False without close and without password"
        )
    return bridge.save_open_document(file_path)


@_op
def com_proofing_errors(
    file_path: str, limit: int = 100, timeout: float = 60
) -> dict:
    """Word's own spelling and grammar error lists with surrounding context:
    each error, its type (spelling or grammar), the sentence containing
    it, and suggested corrections; a review aid before submission. Opens
    an invisible instance; the source file is untouched but must be
    CLOSED in Word (open documents refuse: same-name dialog risk).
    Requires Word installed. Read-only.
    """
    from .com import bridge

    return bridge.proofing_errors(file_path, limit=limit, timeout=timeout)


@_op
def com_readability_statistics(file_path: str, timeout: float = 60) -> dict:
    """Word's own readability statistics via COM: Flesch Reading Ease,
    Flesch-Kincaid Grade Level, word, sentence, and paragraph counts,
    and averages. Opens an invisible instance and modifies nothing; the
    file must be CLOSED in Word (open documents refuse). Requires Word
    installed. Read-only.
    """
    from .com import bridge

    return bridge.readability_statistics(file_path, timeout=timeout)


# ------------------------------------------------------- the update ops
# The per-product half of core/update_flow.py (the family module): two
# thin ops in word_app, a tool that is already not read-only, so the
# client's own permission prompt for it is the human check. Both refuse on
# Business, and the surface plan leaves them off the Business tool list.


def _update_op(fn, *args):
    from .core import update_flow
    from .core.errors import SurfaceRefusal

    try:
        return fn(*args)
    except update_flow.UpdateRefused as exc:
        raise SurfaceRefusal(exc.code, exc.message, hint=exc.hint) from None


@_op
def update_now() -> dict:
    """Install the newer version the update notice named; call only when the user asks or
    agrees. Takes no arguments and acts only on the newer stable version
    the server's own check found. Where the app can show a dialog, the
    user confirms there first; a Claude Desktop install opens Desktop's own
    install window. The install runs in the background: the answer comes
    within about 30 seconds, or says it is still running and the next
    answer reports the outcome, with what to do to start using it.
    """
    from .core import update_flow

    return _update_op(update_flow.update_now)


@_op
def update_notices(action: Literal["on", "off", "status"]) -> dict:
    """Turn update notices on or off, or show their status (action). The
    setting is kept in the server's state folder, so it survives updates
    and applies to every app that starts this server. off stops the
    notices and keeps the weekly check; status also reports the last
    notice and the newer version, if one is known.
    """
    from .core import update_flow

    return _update_op(update_flow.update_notices, action)


@_op
def com_validate_opens_clean(file_path: str, timeout: float = 60) -> dict:
    """Run the definitive corruption check: open the file in an invisible
    Word instance and report clean or fail, with Word's own error where
    one is raised; the Word verdict when XML checks pass but Word still
    complains. A document already OPEN in Word is checked via the open
    copy (no same-name dialog) and the result says so. Requires Word
    installed; modifies nothing. Read-only.
    """
    from .com import bridge

    return bridge.validate_opens_clean(file_path, timeout=timeout)


# ============================================ 2.15 live tier (visible Word)


@_op
def live_insert_at_cursor(
    file_path: str, text: str, newline: bool = False
) -> dict:
    """Insert text at the user's cursor position in the open document (main
    body text only; headers, footers, and footnotes not supported). The
    cursor position is read once and never moved; the user's selection is
    untouched. newline=True ends the insertion with a paragraph break. Use
    insert_paragraphs for location-addressed insertion instead. Requires
    the document open in a visible Word; the edit is one undo step,
    serialized, unsaved until the user saves (Option C).
    """
    from .com import live_ops as _lo

    return _lo.insert_at_cursor(file_path, text, newline=newline)


@_op
def live_scroll_to(
    file_path: str,
    find: str | None = None,
    paragraph_index: int | None = None,
) -> dict:
    """Scroll the user's Word window to show a location without selecting
    anything or moving their cursor (useful after a live edit, to show the
    user what changed). Target by find text (first match, at most 255
    chars) or 0-based body paragraph_index; exactly one is required. The
    document must be open in a visible Word instance. Read-only, nothing is
    modified.
    """
    from .com import live_ops as _lo

    return _lo.scroll_to(file_path, find=find, paragraph_index=paragraph_index)


@_op
def live_set_track_changes(file_path: str, enabled: bool) -> dict:
    """Turn track changes on or off on the open document. This is a
    persistent state change (the document remembers the setting), unlike
    the track flag on edit tools like search_and_replace, which
    auto-restores after the call. Returns the previous state so you can
    restore it later. The document must be open in a visible Word instance;
    the setting change stays unsaved until the user saves or
    com_save_document is called (Option C save semantics). For a closed
    file use word_review set_track_changes.
    """
    from .com import live_ops as _lo

    return _lo.set_track_changes(file_path, enabled)


@_op
def live_repair() -> dict:
    """Recovery tool for the live layer: if a crashed live edit left the
    user's Word frozen (ScreenUpdating off), alerts suppressed, or an undo
    record still recording, a fresh attach fixes all three and reports
    exactly what it repaired. Safe to run anytime, including when nothing
    is wrong; touches no document content and saves nothing; refuses at
    once while another Word operation runs. Requires Word running with a
    visible instance.
    """
    from .com import live

    return live.live_repair()


# ------------------------------------------------------------- the server


def instructions_for(policy) -> str:
    """Product instructions with the licensing components around them: the
    adapter's introduction first, its licensing instructions last."""
    from .surface import copy as _copy

    text = policy.initialization_text()
    return "\n\n".join([text["introduction"], _copy.INSTRUCTIONS, text["instructions"]])


def create_server(settings=None):
    """Build the server. Raises PolicySetupError or SettingsError; never
    returns a half-configured server. The tool list is computed once here
    and never changes during the session."""
    from fastmcp import FastMCP

    from .settings import Settings
    from .surface import plan as _surface_plan
    from .surface.tools import make_tool

    policy = _license_policy.active()
    settings = Settings.from_env() if settings is None else settings
    plan = _surface_plan.build(settings)  # validates KS4W_FORBID names
    _runtime.set_plan(plan)
    mcp = FastMCP(name=policy.product_id, instructions=instructions_for(policy),
                  version=policy.distribution_version)
    for tool_plan in plan.tools.values():
        mcp.add_tool(make_tool(tool_plan, plan))
    _license_policy.register_additional_tools(mcp)
    _fixed_list(mcp)
    _hidden_tools_refuse_in_envelope(mcp, plan)
    return mcp


def _hidden_tools_refuse_in_envelope(mcp, plan) -> None:
    """A tool the launch settings took off the list (KS4W_READ_ONLY,
    KS4W_FORBID) answers a call by name with the NOT_AVAILABLE envelope
    naming the setting, the same as a forbidden op, instead of the
    library's bare "Unknown tool" text."""
    from . import envelope as _envelope
    from .core.errors import SurfaceRefusal
    from .surface import copy as _copy
    from .surface.groups import GROUPS

    hidden = {name for name in GROUPS if name not in plan.tools}
    if not hidden:
        return
    original = mcp.call_tool

    async def call_tool(key, arguments=None, *args, **kwargs):
        if key in hidden:
            why = ("changes files and this server runs read-only"
                   if plan.settings.read_only and key not in plan.forbidden_tools
                   else "is turned off by this server's launch settings")
            payload = _envelope.refusal(SurfaceRefusal(
                "NOT_AVAILABLE", f"{key} {why}",
                details={"tool": key, "decided_by": _copy.SETTINGS_OWNER}))
            return _envelope.tool_result(payload, is_error=True)
        return await original(key, arguments, *args, **kwargs)

    mcp.call_tool = call_tool


def _fixed_list(mcp) -> None:
    """Advertise no list-changed notifications: the tool list is fixed for
    the session. fastmcp 3.4.7 hard-codes tools_changed=True on its
    stdio path; this pins every notification option off
    (tests/unit/test_family_stdio.py checks the capability on the wire)."""
    from mcp.server.lowlevel.server import NotificationOptions

    low = mcp._mcp_server  # noqa: SLF001 (pinned fastmcp; covered by the wire test)
    original = low.create_initialization_options

    def fixed(notification_options=None, **kwargs):
        return original(notification_options=NotificationOptions(), **kwargs)

    low.create_initialization_options = fixed


def _legacy_notices(settings) -> None:
    """Old default settings are accepted and ignored, with one line on
    stderr naming them (never their values)."""
    from .surface import copy as _copy

    if settings.legacy_set:
        _sys.stderr.write(
            "[kitchensink4word] "
            + _copy.LEGACY_SETTING_NOTICE.replace("{names}", ", ".join(settings.legacy_set))
            + "\n")



#: The most one log record may put on stderr.
LOG_LINE_CHARS = 300

#: How many log lines may wait for stderr before new ones are dropped.
LOG_QUEUE_LINES = 256


class _NonBlockingStderr:
    """A logging handler that never makes the server wait on stderr (the same class as the Excel editor's,
    so the family
    stays alike).

    Each record is one short line, but a client that pipes stderr and
    never reads it still fills the 4 KB Windows pipe buffer after about 36
    unknown requests before initialize, and the next write then blocked the
    server's only loop: no answer, not even to initialize (reproduced on
    an earlier build with 120 requests: 36 answers, then silence). Lines now go
    through a bounded queue to a daemon writer thread. The server's loop
    only ever enqueues; when the queue is full the line is dropped and
    counted (`dropped`). A stuck writer holds nothing but its own daemon
    thread, so it cannot hold up the exit either."""

    def __init__(self, stream=None, maxsize: int = LOG_QUEUE_LINES):
        import logging
        import queue
        import threading

        class _Handler(logging.Handler):
            def emit(inner, record: logging.LogRecord) -> None:
                try:
                    line = inner.format(record) + "\n"
                except Exception:  # noqa: BLE001 (logging must never raise)
                    return
                try:
                    self.queue.put_nowait(line)
                except queue.Full:
                    self.dropped += 1

            def handleError(inner, record) -> None:  # noqa: N802 (logging API)
                # The default prints a traceback to stderr: the very write
                # this handler exists to avoid.
                self.dropped += 1

        self.queue: "queue.Queue[str]" = queue.Queue(maxsize)
        self.dropped = 0
        self.stream = stream
        # the writer writes raw bytes to a
        # DUPLICATE of fd 2, never through the buffered sys.stderr. A writer
        # blocked on a full pipe then holds no Python-level lock, so the
        # interpreter's shutdown flush of sys.stderr cannot wait on it (it
        # used to end in "Fatal Python error: _enter_buffered_busy" and a
        # process that never exited after stdin closed).
        self.fd: int | None = None
        if stream is None:
            import os as _os

            try:
                self.fd = _os.dup(_sys.stderr.fileno())
            except (AttributeError, OSError, ValueError):
                self.fd = None
        self.handler = _Handler()
        self.thread = threading.Thread(target=self._drain, daemon=True,
                                       name="ks4w-stderr-writer")
        self.thread.start()

    def _drain(self) -> None:
        import os as _os

        while True:
            line = self.queue.get()
            try:
                if self.fd is not None:
                    data = line.encode("utf-8", "replace")
                    while data:
                        data = data[_os.write(self.fd, data):]
                else:
                    stream = self.stream if self.stream is not None else _sys.stderr
                    stream.write(line)
                    stream.flush()
            except Exception:  # noqa: BLE001 (a closed stderr is not the server's fault)
                pass
            finally:
                self.queue.task_done()

    def flush(self, bound: float = 1.0) -> bool:
        """Wait up to `bound` seconds for every queued line to be WRITTEN
        (an empty queue is not enough, the line the writer has just
        taken may still be on its way, and the process exiting then lost
        it). True when everything arrived; False when stderr is not being
        read, and the caller goes on anyway."""
        import time as _time

        end = _time.monotonic() + bound
        while self.queue.unfinished_tasks and _time.monotonic() < end:
            _time.sleep(0.01)
        return not self.queue.unfinished_tasks


#: The installed writer, for the exit flush and the tests.
_STDERR_WRITER: _NonBlockingStderr | None = None


def _bound_stderr_logging() -> _NonBlockingStderr:
    """One short line on stderr per log record, never a traceback,
    and never a wait on stderr (_NonBlockingStderr).

    The mcp library logs a request that fails validation through the root
    logger (logging.warning), which configures a default handler on first
    use. For one unknown method before initialize that was a 6,136-byte
    pydantic dump. A client that pipes stderr and never reads it (a 4 KB
    pipe buffer on Windows) blocks the server on that write, and the server
    then answers nothing: the "goes silent" failure. Every record reaching the
    root logger, and fastmcp's own logger, is now one line, clipped, with no
    exception text, handed to a writer thread that may fall behind or stall
    without stopping the server."""
    import logging

    global _STDERR_WRITER

    class _OneLine(logging.Formatter):
        def format(self, record: logging.LogRecord) -> str:
            try:
                text = record.getMessage()
            except Exception:  # noqa: BLE001 (a bad format string is still one line)
                text = str(record.msg)
            lines = text.strip().splitlines() or [""]
            line = f"{record.levelname}:{record.name}:{lines[0]}"
            if len(lines) > 1:
                line += f" (+{len(lines) - 1} lines not shown)"
            if len(line) > LOG_LINE_CHARS:
                line = line[:LOG_LINE_CHARS - 3] + "..."
            return line

    if _STDERR_WRITER is None:
        import atexit

        _STDERR_WRITER = _NonBlockingStderr()
        # whatever way the process ends (a normal return, an
        # uncaught exception, SystemExit), the lines still queued get one
        # bounded second to reach a stderr that is being read.
        atexit.register(_flush_stderr_at_exit)
    writer = _STDERR_WRITER
    writer.handler.setFormatter(_OneLine())
    # The root logger (the mcp library's request warnings) and fastmcp's own
    # logger (its rich handlers write to stderr directly, and it does not
    # propagate) both go through the one non-blocking writer.
    for logger in (logging.getLogger(), logging.getLogger("fastmcp")):
        for handler in list(logger.handlers):
            if handler is not writer.handler:
                logger.removeHandler(handler)
        if writer.handler not in logger.handlers:
            logger.addHandler(writer.handler)
    _route_python_hooks_to_logging()
    return writer


def _route_python_hooks_to_logging() -> None:
    """An exception Python reports on its
    own (an unraisable one in a __del__, or one escaping a thread) went to
    sys.stderr directly, bypassing the queue; from the event loop's thread
    that write could block the loop on a full pipe. Both now go through
    logging, one line each."""
    import logging
    import threading

    log = logging.getLogger("kitchensink4word")

    def unraisable(hook_args) -> None:
        log.warning("unraisable exception in %r: %s: %s", hook_args.object,
                    type(hook_args.exc_value).__name__, hook_args.exc_value)

    def thread_exception(hook_args) -> None:
        name = hook_args.thread.name if hook_args.thread is not None else "?"
        log.warning("exception in thread %s: %s: %s", name,
                    getattr(hook_args.exc_type, "__name__", hook_args.exc_type),
                    hook_args.exc_value)

    def uncaught(exc_type, exc_value, tb) -> None:
        # Python's own hook writes the whole traceback straight to
        # sys.stderr; with the pipe full and unread that write never ends
        # and neither does the process. One line instead, through the
        # queue: the traceback's last line and where it was raised.
        where = ""
        while tb is not None and tb.tb_next is not None:
            tb = tb.tb_next
        if tb is not None:
            code = tb.tb_frame.f_code
            where = f" ({code.co_filename.replace(chr(92), '/').rsplit('/', 1)[-1]} line {tb.tb_lineno})"
        log.error("the server stopped: %s: %s%s",
                  getattr(exc_type, "__name__", exc_type), exc_value, where)

    _sys.unraisablehook = unraisable
    threading.excepthook = thread_exception
    _sys.excepthook = uncaught


def _flush_stderr_at_exit() -> None:
    """atexit: the queued lines get up to a second to be written;
    a stderr nobody reads costs that second and the process still exits.
    Lines dropped because stderr fell behind are counted once, last
    (the count was kept and never told)."""
    if _STDERR_WRITER is not None:
        _STDERR_WRITER.flush(1.0)
        if _STDERR_WRITER.dropped:
            try:
                _STDERR_WRITER.queue.put_nowait(
                    f"WARNING:kitchensink4word:{_STDERR_WRITER.dropped} log line(s) were "
                    "not written because stderr was not being read fast enough\n")
            except Exception:  # noqa: BLE001 (full queue: nobody is reading)
                return
            _STDERR_WRITER.flush(0.5)


def main() -> None:
    from .settings import Settings, SettingsError

    try:
        settings = Settings.from_env()
        mcp = create_server(settings)
    except _license_policy.PolicySetupError as exc:
        _refuse_to_start(str(exc))
    except SettingsError as exc:
        said = str(exc).rstrip()
        if said and said[-1] not in ".!?":
            said += "."  # "...of this server The server..."
        _refuse_to_start(f"[kitchensink4word] {said} The server did not start.")
    _legacy_notices(settings)
    _recover_interrupted_saves(settings)
    # No update check here: startup starts no thread and asks PyPI nothing.
    # The weekly check starts in the background after a tool call
    # (core/update_check.maybe_refresh_in_background).
    # The one-time star nudge, last, after startup has already succeeded.
    _star_nudge.announce_once()
    _bound_stderr_logging()
    # FastMCP's banner performs a separate PyPI version check; keep startup
    # offline in both editions.
    try:
        mcp.run(transport="stdio", show_banner=False)
    finally:
        _drain_com_workers()
        _stop_update_child()
        if _STDERR_WRITER is not None:
            # Give queued log lines a moment to reach a stderr that is being
            # read; a stderr nobody reads costs this one bounded second.
            _STDERR_WRITER.flush(1.0)


def _recover_interrupted_saves(settings) -> None:
    """Put back documents that a save which did not finish left aside (the
    saves-in-progress journal, core/safesave.py), once, on a thread of its
    own so a share that does not answer never holds the start. A read-only
    server moves nothing: its reads say where such a document is."""
    from .core import safesave

    safesave.RECOVERY_ALLOWED = not getattr(settings, "read_only", False)
    if not safesave.RECOVERY_ALLOWED:
        return
    import threading as _threading

    def run() -> None:
        try:
            restored = safesave.recover_interrupted_saves()
        except Exception:  # noqa: BLE001 - recovery never stops a server
            return
        import contextlib as _contextlib

        for doc in restored:
            with _contextlib.suppress(Exception):
                _sys.stderr.write(
                    f"[kitchensink4word] put {doc} back from where a save that did not "
                    "finish had left it." + chr(10))

    _threading.Thread(target=run, name="ks4w-recover-saves", daemon=True).start()


def _refuse_to_start(line: str) -> NoReturn:
    """The user must SEE why the server did not start (the retired
    setting to remove). The line goes straight to stderr, before any
    queued writer exists, and is flushed before the exit, not left to the
    interpreter's shutdown."""
    if _STDERR_WRITER is not None:
        _STDERR_WRITER.flush(1.0)
    try:
        _sys.stderr.write(line + "\n")
        _sys.stderr.flush()
    except Exception:  # noqa: BLE001 (no stderr: the exit code still says it)
        pass
    raise SystemExit(2)


def _stop_update_child() -> None:
    """An update child still running when the client goes away is killed."""
    flow = _sys.modules.get("word_mcp.core.update_flow")
    if flow is not None:
        flow.shutdown()


def _drain_com_workers() -> None:
    """Calls run on daemon threads, so when the
    client goes away the process would exit at once and kill a COM worker
    that is still inside the private Word, orphaning a hidden WINWORD.EXE
    that holds the caller's document. Before exiting, wait (bounded) for
    those workers to close their documents and quit Word. Only when a COM
    call ran in this process is the bridge loaded at all."""
    bridge = _sys.modules.get("word_mcp.com.bridge")
    if bridge is not None:
        bridge._drain_on_exit()


if __name__ == "__main__":
    main()
