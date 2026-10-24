"""Exception types for word-mcp. Every tool call maps these to actionable messages."""


class WordMcpError(Exception):
    """Base class; message text is user-facing."""


class DocumentNotFound(WordMcpError):
    pass


class DocumentLocked(WordMcpError):
    """File is open in Word (or another process holds a lock). `path` names
    the file when the raiser knows it."""

    def __init__(self, message: str = "", *, path: str | None = None):
        super().__init__(message)
        self.path = path


class DocumentCorrupt(WordMcpError):
    """File is not a valid .docx package."""


class SaveInterrupted(WordMcpError):
    """A save could not finish and could not put the document back: its old
    file is beside it under the name the message gives."""


class DocumentProtected(WordMcpError):
    """File is encrypted/password-protected."""


class CrashRecorded(WordMcpError):
    """Word has a crash record for the file: the last time
    a Word opened it, that Word stopped, so Word now asks before opening it
    again, a question the server's hidden Word cannot answer. Refused before
    Word starts. Maps to UNSUPPORTED_CONTENT, like the other files a hidden
    Word must not be handed."""


class ReadOnlyFile(WordMcpError):
    """The file carries Windows' read-only attribute (often a saved
    email attachment). Reads work; a save in place refuses, nothing
    changed. Maps to the closed code PROTECTED."""


class TargetNotFound(WordMcpError):
    """Anchor text, paragraph, table, or note the tool was told to act on does not exist."""


class GuardTripped(TargetNotFound):
    """A safety check the caller passed (expect, expect_start, expect_end,
    max_replacements) did not hold; nothing was changed. Maps to the closed
    code GUARD_TRIPPED. A TargetNotFound subclass
    so in-process callers that caught the old type still do."""


class WouldRemoveContent(WordMcpError):
    """The call would delete content it was not asked to delete (a header's
    picture or table when only its text was being set).
    Nothing was changed; the message names what would go and the argument
    that allows it. Maps to the closed code CONFLICT."""

    def __init__(self, message: str = "", *, details: dict | None = None) -> None:
        super().__init__(message)
        self.details = details or {}


class AmbiguousTarget(WordMcpError):
    """More than one match for the given anchor; caller must disambiguate."""


class UnsupportedStructure(WordMcpError):
    """Merge topology or XML shape we refuse to guess about (conservative mode)."""


class MissingPart(UnsupportedStructure, KeyError):
    """A part the operation needs is not in the document: the document's
    content, not the call (UNSUPPORTED_CONTENT). A KeyError too, so code that
    already treats a missing part as absent keeps doing so."""

    def __str__(self) -> str:
        return str(self.args[0]) if self.args else ""


class RangeOutOfBounds(WordMcpError):
    """A {start, end} range is inverted or exceeds the document bounds.

    Raised by the v2 locate resolver (core/locate.py) and the
    view/batch layer; maps to the closed code RANGE_OUT_OF_BOUNDS."""


class StaleAnchor(WordMcpError):
    """A get_document_view anchor no longer resolves; the document changed
    since the view was taken.

    Raised by the view/batch layer; maps to the closed code
    STALE_ANCHOR."""


class ValidationFailed(WordMcpError):
    """Post-edit validation caught a problem; the original file was NOT modified."""


class WordNotRunning(WordMcpError):
    """No attachable interactive Word instance (live tools need one)."""


class DocumentNotOpenInWord(WordMcpError):
    """Live tool targeted a document that is not open in the running Word."""


class ProtectedViewRefused(WordMcpError):
    """Document is in Protected View; the user must click Enable Editing."""


class WordBusy(WordMcpError):
    """Word rejected the call (dialog, Backstage, or a running command)."""


class CallNotStarted(WordBusy):
    """A live call or a passwordless save/close was refused BEFORE its body
    ran, because a COM lock it needs was already held. Nothing was queued,
    so nothing from the call can run later (M1, 2.2.1 release review).
    Maps to APP_BUSY through WordBusy."""


class WordBlocked(WordMcpError):
    def __init__(self, message: str = "", *, details: dict | None = None) -> None:
        super().__init__(message)
        self.details = details or {}

    """Word is not answering at all (long synchronous operation in progress)."""


class WordDisconnected(WordMcpError):
    """Word or the document closed mid-call; the edit may be partially applied."""


class LiveLockTimeout(WordMcpError):
    """Another server process held the cross-process live-session lock past
    the wait window; the live call was refused and nothing was changed."""


class SurfaceRefusal(WordMcpError):
    """A refusal the family surface raises itself: it
    carries a declared code from the closed vocabulary, optional structured
    details and an optional hint. NOT_AVAILABLE (launch settings), NOT_FOUND
    (no such op), BAD_PARAMS (shape, strict args, wrong tool), TIMEOUT (the
    call's deadline), LIMIT_EXCEEDED (the output cap) and INTERNAL_ERROR."""

    def __init__(self, code: str, message: str, *, details: dict | None = None,
                 hint: str | None = None) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.details = details or {}
        self.hint = hint
