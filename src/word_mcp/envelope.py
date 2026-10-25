"""The response envelope: every tool answer leaves the server through here.

Family surface, adapted from the PDF editor's envelope.py
while keeping Word's own refusal shape and vocabulary:

1. EMITTED ONCE, COMPACT. A success or a refusal is serialized one time, as
   compact JSON, and sent as the single text content block. No
   structuredContent copy rides beside it and no tool declares an
   outputSchema. (The released server sent an indented text copy plus a
   structuredContent copy: every answer was paid for twice.)
2. THE SHAPE IS WORD'S. Refusals stay {ok: false, error: {code, message,
   hint, ...}} with the closed code list below; `matches` (locate
   ambiguity), `detail` and `details` ride along when present.
3. INTERNAL_ERROR IS THE FALLBACK. An exception outside CODE_MAP is ours,
   never the caller's: it becomes INTERNAL_ERROR with its library text
   scrubbed of local folders and clipped, instead of escaping as a raw
   FastMCP tool error.

The pack signpost (pack_hint, DisabledToolSignpost, RefusalResult) is gone
with the packs. A refusal whose raise site declares `hint_tools` now
carries `details.see_ops`: each named op with the tool that holds it (data,
not prose).
"""

from __future__ import annotations

import errno as _errno
import json as _json
import os
import re
from typing import Any
from xml.etree.ElementTree import ParseError as _XmlParseError

from lxml import etree as _lxml_etree

from .core import errors as _err
from .core.safesave import MutationLockTimeout
from .core.sandbox import SandboxViolation

# Order matters: specific classes before their WordMcpError base.
CODE_MAP: tuple[tuple[type[BaseException], str], ...] = (
    (_err.GuardTripped, "GUARD_TRIPPED"),
    (_err.AmbiguousTarget, "AMBIGUOUS_LOCATION"),
    (_err.StaleAnchor, "STALE_ANCHOR"),
    (_err.RangeOutOfBounds, "RANGE_OUT_OF_BOUNDS"),
    (_err.TargetNotFound, "NOT_FOUND"),
    (_err.DocumentNotFound, "NOT_FOUND"),
    (MutationLockTimeout, "DOCUMENT_LOCKED"),
    (_err.DocumentLocked, "DOCUMENT_LOCKED"),
    (_err.DocumentCorrupt, "UNSUPPORTED_CONTENT"),
    (_err.DocumentProtected, "UNSUPPORTED_CONTENT"),
    (_err.CrashRecorded, "UNSUPPORTED_CONTENT"),
    (_err.UnsupportedStructure, "UNSUPPORTED_CONTENT"),
    (_err.ValidationFailed, "VALIDATION_FAILED"),
    (_err.ProtectedViewRefused, "PROTECTED_VIEW"),
    (_err.WordNotRunning, "APP_NOT_RUNNING"),
    (_err.DocumentNotOpenInWord, "APP_NOT_RUNNING"),
    (_err.LiveLockTimeout, "APP_BUSY"),
    (_err.WordBusy, "APP_BUSY"),
    (_err.WordBlocked, "APP_BLOCKED"),
    (_err.WordDisconnected, "CONFLICT"),
    (_err.SaveInterrupted, "CONFLICT"),
    (_err.ReadOnlyFile, "PROTECTED"),
    (_err.WouldRemoveContent, "CONFLICT"),
    (SandboxViolation, "BAD_PARAMS"),
    (_err.WordMcpError, "BAD_PARAMS"),
    (FileExistsError, "CONFLICT"),
    (FileNotFoundError, "NOT_FOUND"),
    (ValueError, "BAD_PARAMS"),
    (TypeError, "BAD_PARAMS"),
    # Deliberate widening: parser
    # and recursion errors from hostile XML input must refuse in-envelope.
    (_XmlParseError, "BAD_PARAMS"),
    (_lxml_etree.LxmlError, "BAD_PARAMS"),
    (AttributeError, "BAD_PARAMS"),
    (RecursionError, "UNSUPPORTED_CONTENT"),
    (OverflowError, "BAD_PARAMS"),
    (KeyError, "BAD_PARAMS"),
    (IndexError, "BAD_PARAMS"),
)
CATCHABLE = tuple(t for t, _ in CODE_MAP)

#: The closed code vocabulary. NOT_AVAILABLE, TIMEOUT, INTERNAL_ERROR and
#: LIMIT_EXCEEDED are the family surface's additions; REDACTION_INCOMPLETE
#: is 3.0.1's.
CLOSED_CODES = frozenset({
    "AMBIGUOUS_LOCATION", "NOT_FOUND", "DOCUMENT_LOCKED", "APP_NOT_RUNNING",
    "APP_BUSY", "APP_BLOCKED", "PROTECTED_VIEW", "VALIDATION_FAILED",
    "STALE_ANCHOR", "RANGE_OUT_OF_BOUNDS", "UNSUPPORTED_CONTENT",
    "CONFLICT", "BAD_PARAMS",
    "NOT_AVAILABLE", "TIMEOUT", "INTERNAL_ERROR", "LIMIT_EXCEEDED",
    "PROTECTED", "GUARD_TRIPPED",
    # redact_text: the saved file still holds a target (ops/redaction.finish).
    # The one code whose refusal may follow a save: error.file_state says so.
    "REDACTION_INCOMPLETE",
})

#: The shipped hints (the released server's English; the only addition
#: is the tool name in front of each op a hint mentions, word_read or word_app,
#: since on the family surface an op is called through its tool).
_SHIPPED_HINTS: dict[str, str] = {
    "AMBIGUOUS_LOCATION": (
        "several targets matched; use the unambiguous address from the "
        "candidates in the message"
    ),
    "NOT_FOUND": (
        "re-run word_read get_document_view or get_outline to see current "
        "content, indices, and anchors"
    ),
    "STALE_ANCHOR": (
        "the document changed since the view was taken; re-run "
        "word_read get_document_view and resend with fresh anchors. If you "
        "made live edits on an open document, word_app com_save_document first "
        "(anchors resolve from the last SAVED state)"
    ),
    "RANGE_OUT_OF_BOUNDS": (
        "the range exceeds the document; the message names the valid "
        "bounds"
    ),
    "DOCUMENT_LOCKED": (
        "close the file in Word (or wait out the other process) and "
        "retry; dual-mode tools accept live='auto' to edit the open copy "
        "instead"
    ),
    "VALIDATION_FAILED": (
        "the original file was NOT modified; the message says what the "
        "produced package failed"
    ),
    "APP_NOT_RUNNING": "this operation needs Word installed and reachable",
    "APP_BUSY": (
        "Word is unavailable for this operation. Follow the error "
        "message's instructions, then retry only after the stated "
        "condition is resolved."
    ),
    "APP_BLOCKED": "Word is not answering; wait or restart it",
    "PROTECTED_VIEW": "click Enable Editing in Word first",
    "REDACTION_INCOMPLETE": (
        "The redaction left text in the file, so it is not confirmed clean. error.file_state "
        "says whether the file was changed and saved; error.remaining says what is left. Tell "
        "the user, and do not retry or restore a backup without asking."),
}


from .surface.copy import NEW_HINTS as _NEW_HINTS  # noqa: E402

#: One recovery per code, total over CLOSED_CODES (a test holds it).
#: surface/copy.py wins: a hint there for any code, shipped or
#: new, replaces the shipped line.
HINTS: dict[str, str] = {**_SHIPPED_HINTS, **_NEW_HINTS}


def _hints() -> dict[str, str]:
    return HINTS

#: How much library text may ride inside an INTERNAL_ERROR.
DETAIL_CHARS = 200


def classify(exc: BaseException) -> str:
    for etype, code in CODE_MAP:
        if isinstance(exc, etype):
            return code
    if isinstance(exc, TimeoutError):
        return "TIMEOUT"
    return "INTERNAL_ERROR"


def _declared_code(exc: BaseException) -> str | None:
    """A refusal code the raise site declared, but only if it is one of ours
    (a string outside CLOSED_CODES is a code clients cannot handle)."""
    code = getattr(exc, "code", None)
    return code if isinstance(code, str) and code in CLOSED_CODES else None


_WIN_PATH = re.compile(r"[A-Za-z]:[\\/][^\s'\"<>|]*")
_POSIX_HOME = re.compile(r"/(?:home|Users)/[^\s'\"<>|]*")


def scrub(text: Any, limit: int = DETAIL_CHARS) -> str:
    """Bound and de-identify library text: local folder paths go, the text
    is clipped."""
    s = str(text)
    s = _WIN_PATH.sub("<path>", s)
    s = _POSIX_HOME.sub("<path>", s)
    for var in ("USERPROFILE", "HOME", "LOCALAPPDATA", "APPDATA", "TEMP", "TMP"):
        value = os.environ.get(var)
        if value and len(value) > 3:
            s = s.replace(value, "<path>")
    if len(s) > limit:
        s = s[:limit].rstrip() + "..."
    return s


def _see_ops(names) -> list[dict[str, str]]:
    from .surface.groups import OP_GROUP
    return [{"op": n, "tool": OP_GROUP[n]} for n in names if n in OP_GROUP]


#: OSError numbers that mean "this path string is not a valid name here":
#: EINVAL and ENAMETOOLONG, and Windows' ERROR_INVALID_NAME (123),
#: ERROR_BAD_PATHNAME (161) and ERROR_FILENAME_EXCED_RANGE (206).
_BAD_PATH_ERRNOS = frozenset({_errno.EINVAL, _errno.ENAMETOOLONG})
_BAD_PATH_WINERRORS = frozenset({123, 161, 206})

#: NOT_FOUND for a path that does not exist.
MISSING_FILE_HINT = ("No file exists at that path. Check the path; it must be the absolute "
                     "path of an existing file.")

#: The refusal for a path string the operating system rejects.
BAD_PATH_HINT = ("Give an absolute path whose file and folder names contain none of "
                 "< > : \" | ? * and no control characters.")


def _path_syntax_refusal(exc: BaseException):
    """A caller's path that the operating system refused as a name is the
    caller's argument, not a server failure: it used to fall through
    CODE_MAP to INTERNAL_ERROR, "The arguments are not the cause". Only the
    exact OSError class with a name-syntax errno; PermissionError and the
    other subclasses keep their own handling."""
    if type(exc) is not OSError or not isinstance(exc.filename, str):
        return None
    if (getattr(exc, "winerror", None) not in _BAD_PATH_WINERRORS
            and exc.errno not in _BAD_PATH_ERRNOS):
        return None
    name = exc.filename
    return _err.SurfaceRefusal(
        "BAD_PARAMS", f"{name} is not a valid file name on this system ({exc.strerror or exc})",
        hint=BAD_PATH_HINT)


def _folder_refusal(exc: BaseException):
    """A folder where a file belongs is the caller's argument, not a server
    failure: Windows answers opening a folder as a file
    with "Permission denied", which fell through to INTERNAL_ERROR. The
    dispatcher refuses the named file arguments before an op runs; this
    catches any other path an op opens."""
    if not isinstance(exc, (PermissionError, IsADirectoryError)):
        return None
    name = getattr(exc, "filename", None)
    if not isinstance(name, str) or not name:
        return None
    try:
        if not os.path.isdir(name):
            return None
    except (OSError, ValueError):
        return None
    from .core import folders as _folders

    return _err.SurfaceRefusal(
        "BAD_PARAMS", f"{name} is a folder, not a file. Nothing was changed.",
        hint=_folders.folder_hint(name))


def refusal(exc: BaseException) -> dict:
    """Build the {ok: false, error: {code, message, hint, ...}} payload."""
    exc = _path_syntax_refusal(exc) or _folder_refusal(exc) or exc
    code = _declared_code(exc) or classify(exc)
    if code == "INTERNAL_ERROR" and _declared_code(exc) is None:
        message = (f"something inside the server failed while running this call "
                   f"({type(exc).__name__}: {scrub(str(exc) or type(exc).__name__)}). "
                   "The arguments are not the cause.")
    else:
        message = getattr(exc, "message", None) if _declared_code(exc) else None
        message = message or str(exc)
        if isinstance(exc, LookupError) and len(message) < 40:
            message = (
                f"internal lookup failed on {message}: a nested parameter "
                "probably has the wrong shape (list where a dict belongs, or "
                "vice versa)"
            )
    hint = getattr(exc, "hint", None)
    if (not isinstance(hint, str) or not hint) and isinstance(
            exc, (_err.DocumentNotFound, FileNotFoundError)):
        # re-reading a file that is not there cannot help.
        hint = MISSING_FILE_HINT
    if not isinstance(hint, str) or not hint:
        hint = _hints().get(code, "")
        if code == "BAD_PARAMS" and _declared_code(exc) is None:
            # an engine's own refusal of a value says
            # exactly what is wrong; the generic "did not fit this op" line
            # beside it contradicted messages like a tripped safety check. A
            # generic hint is worse than none, so it is left out.
            hint = ""
    error: dict[str, Any] = {"code": code, "message": message}
    if hint:
        error["hint"] = hint
    matches = getattr(exc, "matches", None)
    if matches:
        error["matches"] = matches
    detail = getattr(exc, "detail", None)
    if detail:
        error["detail"] = detail
    details = getattr(exc, "details", None)
    details = dict(details) if isinstance(details, dict) else {}
    see = _see_ops(getattr(exc, "hint_tools", None) or [])
    if see:
        details["see_ops"] = see
    if details:
        error["details"] = details
    return {"ok": False, "error": error}


def dumps(payload: Any) -> str:
    """The one serializer. Compact, UTF-8 as-is, surrogates replaced."""
    return _json.dumps(_sanitize(payload), ensure_ascii=False, separators=(",", ":"),
                       default=str)


def _sanitize(value: Any) -> Any:
    if isinstance(value, str):
        try:
            value.encode("utf-8")
            return value
        except UnicodeEncodeError:
            return value.encode("utf-8", "replace").decode("utf-8")
    if isinstance(value, dict):
        return {_sanitize(k): _sanitize(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [_sanitize(v) for v in value]
    return value


def tool_result(payload: dict[str, Any], *, is_error: bool = False):
    """Put a payload on the wire ONCE: one compact text block, no structured
    copy, isError set for refusals."""
    from fastmcp.tools.tool import ToolResult
    from mcp.types import TextContent

    return ToolResult(content=[TextContent(type="text", text=dumps(payload))],
                      is_error=is_error)
