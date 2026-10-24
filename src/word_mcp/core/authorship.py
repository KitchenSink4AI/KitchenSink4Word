"""Who the tracked changes and comments this server writes are signed by.

The user's choice, with the user's own name as the default:

- The author value "assistant" (any case, spaces around it ignored) is
  reserved: a call that passes it signs ASSISTANT_LABEL, as the setting
  below does, whatever the setting is, and the answer's author_source says
  the call asked for it (explicit_assistant). It applies to a signature
  (a tracked change, a comment or its reply, a re-tracked change, compare's
  change label); an author that only filters, or that sets a document
  property, is matched or written as given.
- Any other `author` argument wins, unless it is an email address. An
  email address is never written into a document: such a call signs as if
  it named no author, and the answer says so in one sentence (email_note;
  surface/dispatch.py adds it to the answer).
- Otherwise the launch setting KS4W_AUTHOR decides. `user` (the default)
  signs with the name the user's own Word signs with, the Office user name
  under HKCU\\Software\\Microsoft\\Office\\Common\\UserInfo (with its
  initials for comments). `assistant` signs ASSISTANT_LABEL.
- With no Office user name set, the Windows sign-in name stands in; without
  that either, FALLBACK_NAME.
- A value that is an email address is never used as a name (some managed
  Office installs set the user name to the sign-in address): the next place
  in that order stands in for it, so a shared document never carries it.

The live route (a document open in Word) never changes Word's user name:
Word signs those edits with its own user, which already is
the user default, so `for_live` hands the live route no name unless the
caller or the setting asked for one; the result then says who Word signed
as.
"""

from __future__ import annotations

import os
import sys

#: The label the assistant setting signs with, and its initials.
ASSISTANT_LABEL = "AI Assistant via KS4Word"
ASSISTANT_INITIALS = "AI"

#: What the help of an op that signs says about `author`: one sentence, the
#: same wherever it appears (the op lines, the tool description, word_help).
HOW_TO_SIGN = ("Leave author out to sign with the user's own name, or pass "
               f'author="assistant" to sign as "{ASSISTANT_LABEL}".')

#: The name used when neither Office nor Windows names the user.
FALLBACK_NAME = "Author"

#: KS4W_AUTHOR's values.
USER, ASSISTANT = "user", "assistant"
MODES = (USER, ASSISTANT)

#: Where a signing name came from, reported as author_source beside
#: tracked_as and a comment's author, so a caller can tell the user whose name
#: signed and why.
EXPLICIT = "explicit"                # the call named an author
EXPLICIT_ASSISTANT = "explicit_assistant"  # the call asked for the label: author="assistant"
SETTING = "setting"                  # KS4W_AUTHOR=assistant chose the label
OFFICE_USERNAME = "office_username"  # the name the user's own Word signs with
WINDOWS_SIGNIN = "windows_signin"    # the Windows sign-in name stood in
FALLBACK = "fallback"                # neither named the user
SOURCES = (EXPLICIT, EXPLICIT_ASSISTANT, SETTING, OFFICE_USERNAME, WINDOWS_SIGNIN, FALLBACK)

_USER_INFO = r"Software\Microsoft\Office\Common\UserInfo"


def _a_name(value: str | None) -> str | None:
    """``value`` when it can sign: not empty and not an email address (one
    would publish the user's address in every document they share)."""
    value = (value or "").strip()
    if not value or "@" in value:
        return None
    return value


def matches(signed: str, author: str | None) -> bool:
    """Whether a name something was signed with is one an author FILTER asks
    for (get_comments, get_tracked_changes, resolve_revisions). No filter
    matches everyone. The reserved value finds what the assistant signed: the
    label the writes sign with, and the word itself, which earlier versions
    wrote as given. Any other name matches exactly as given."""
    if author is None:
        return True
    if asks_for_assistant(author):
        return signed == ASSISTANT_LABEL or asks_for_assistant(signed)
    return signed == author


def asks_for_assistant(author: object) -> bool:
    """True for the reserved author value: "assistant", in any case, with
    spaces around it ignored. Nothing else is: "assistants", "the
    assistant" and "AI Assistant" are ordinary names."""
    return isinstance(author, str) and author.strip().casefold() == ASSISTANT


def is_email(author: object) -> bool:
    """True when a caller's `author` is an email address ("@" anywhere, the
    rule _a_name applies to the default chain). One is never written into a
    document as an author."""
    return isinstance(author, str) and "@" in author


def _named(author: str | None) -> str | None:
    """The caller's `author` when it may sign: an email address never does,
    so the default chain signs instead."""
    return None if is_email(author) else author


def email_note(name: str) -> str:
    """The one sentence an answer carries when the call's author was an email
    address and `name` was used in its place."""
    return (f'Used "{name}" as the author instead of the email address given, '
            "because an email address is never written into a document.")


def _office_value(name: str) -> str | None:
    if sys.platform != "win32":
        return None
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _USER_INFO) as key:
            value, vtype = winreg.QueryValueEx(key, name)
    except OSError:
        return None
    if vtype not in (1, 2) or not isinstance(value, str):  # REG_SZ, REG_EXPAND_SZ
        return None
    value = value.strip()
    return value or None


def _user_identity() -> tuple[str, str | None, str]:
    """(name, initials or None, source): the name the user's own Word signs
    with, and which of the three places it was read from."""
    name = _a_name(_office_value("UserName"))
    if name:
        return name, _a_name(_office_value("UserInitials")), OFFICE_USERNAME
    for var in ("USERNAME", "USER", "LOGNAME"):
        value = _a_name(os.environ.get(var))
        if value:
            return value, None, WINDOWS_SIGNIN
    return FALLBACK_NAME, None, FALLBACK


def user_identity() -> tuple[str, str | None]:
    """(name, initials or None): the name the user's own Word signs with."""
    name, initials, _source = _user_identity()
    return name, initials


def mode() -> str:
    """The KS4W_AUTHOR value this server started with ('user' by default)."""
    from .. import runtime

    try:
        return runtime.plan().settings.author_mode
    except Exception:  # noqa: BLE001 - no plan, no setting: the default
        return USER


def default_identity() -> tuple[str, str | None]:
    """(name, initials or None) for a write whose caller named no author."""
    name, initials, _source = signer(None)
    return name, initials


def signer(author: str | None) -> tuple[str, str | None, str]:
    """(name, initials or None, source) a write signs with: the assistant
    label when the call asks for it (author="assistant"), else the call's own
    author (never an email address), else the launch setting's label, else
    the user's own name."""
    if asks_for_assistant(author):
        return ASSISTANT_LABEL, ASSISTANT_INITIALS, EXPLICIT_ASSISTANT
    author = _named(author)
    if author:
        return author, None, EXPLICIT
    if mode() == ASSISTANT:
        return ASSISTANT_LABEL, ASSISTANT_INITIALS, SETTING
    return _user_identity()


def source_of(author: str | None) -> str:
    """Where the name a write with this `author` argument signs with comes
    from (one of SOURCES)."""
    return signer(author)[2]


def for_file(author: str | None) -> str:
    """The author a file-mode write signs with."""
    return signer(author)[0]


def for_live(author: str | None) -> str | None:
    """The author a live write REQUESTS. None means "Word's own user", the
    user default, which Word applies without being asked. The reserved
    value "assistant" asks for the assistant label. An email address is
    never requested: the call then asks as if it named no author."""
    if asks_for_assistant(author):
        return ASSISTANT_LABEL
    author = _named(author)
    if author:
        return author
    return ASSISTANT_LABEL if mode() == ASSISTANT else None
