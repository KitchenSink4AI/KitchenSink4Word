"""Launch settings, read ONCE when the server starts and never changed after.

This is how IT and power users narrow the product now that packs are gone
(the same design as the PDF editor's settings). Environment
variables in the launch configuration; no tool, argument or elicitation
changes any of them, and a value this module cannot parse stops the server
at start with one readable line rather than being guessed at.

    KS4W_READ_ONLY          1/true/yes/on or 0/false/no/off (default off).
                            On: only read-only tools are listed.
    KS4W_FORBID             comma list of tool or op names removed from the
                            tool list and from help; calls to them refuse
                            NOT_AVAILABLE. An unknown name refuses to start.
    KS4W_MAX_OUTPUT_CHARS   per-call output ceiling in characters
                            (core/budget.py; default 80,000).
    KS4W_CALL_TIMEOUT_S     wall-clock bound per call, in seconds (default 300).
    KS4W_MAX_CALL_TIMEOUT_S ceiling for ops that declare a longer bound of
                            their own (registry.LONG_OPS); default 900.
    KS4W_AUTHOR             who tracked changes and comments are signed by
                            when a call names no author (core/authorship.py):
                            user (default, the user's own Office name) or
                            assistant ("AI Assistant via KS4Word").

KS4W_ALLOWED_ROOTS keeps its meaning and its reader (core/sandbox.py).

LEGACY: KS4W_MODE, KS4W_PACK_POLICY,
KS4W_ALL_TOOLS and KS4W_LOCK_TOOLS belonged to the pack system. All four are
classified together (trimmed, case-insensitive), and one refusal refuses the
start even when the others are accepted.
- Old DEFAULTS are accepted and ignored: KS4W_MODE lite, full or everything;
  KS4W_PACK_POLICY auto; KS4W_ALL_TOOLS any valid boolean;
  KS4W_LOCK_TOOLS a false boolean. A blank value is accepted and not listed.
  The ignored names get one stderr line (copy slot LEGACY_SETTING_NOTICE) and
  show in the status output; no value is ever echoed.
- Anything that LIMITED the tools fails closed: KS4W_MODE with any other
  value (a list of packs, an alias, an unknown), KS4W_PACK_POLICY locked or
  unknown, KS4W_LOCK_TOOLS true or unknown, KS4W_ALL_TOOLS unknown. The
  server stops at start with one stderr line naming the variable and its
  3.0 replacement (KS4W_READ_ONLY / KS4W_FORBID) (copy slot
  RETIRED_LOCK_REFUSAL). Starting the full surface, COM included, under a
  setting someone chose to restrict it would be a fail-open.
"""

from __future__ import annotations

import os
from dataclasses import dataclass
from typing import Mapping

ENV_READ_ONLY = "KS4W_READ_ONLY"
ENV_FORBID = "KS4W_FORBID"
ENV_MAX_OUTPUT = "KS4W_MAX_OUTPUT_CHARS"
ENV_CALL_TIMEOUT = "KS4W_CALL_TIMEOUT_S"
ENV_MAX_CALL_TIMEOUT = "KS4W_MAX_CALL_TIMEOUT_S"
ENV_AUTHOR = "KS4W_AUTHOR"

LEGACY_SETTINGS = ("KS4W_MODE", "KS4W_PACK_POLICY", "KS4W_ALL_TOOLS", "KS4W_LOCK_TOOLS")
#: The old value of each retired setting that is only a default: accepted and
#: ignored. None means "any valid boolean" (see _classify_legacy).
_LEGACY_DEFAULT_VALUES = {
    "KS4W_MODE": ("lite", "full", "everything"),
    "KS4W_PACK_POLICY": ("auto",),
}
_BOOLEANS_TRUE = ("1", "true", "on", "yes")
_BOOLEANS_FALSE = ("0", "false", "off", "no")

DEFAULT_CALL_TIMEOUT_S = 300.0
MIN_CALL_TIMEOUT_S = 1.0
MAX_CALL_TIMEOUT_S = 3600.0
DEFAULT_MAX_OP_TIMEOUT_S = 900.0

_TRUE = {"1", "true", "yes", "on"}
_FALSE = {"", "0", "false", "no", "off"}


class SettingsError(ValueError):
    """A launch setting could not be parsed. The server does not start."""


@dataclass(frozen=True)
class Settings:
    read_only: bool = False
    forbid: tuple[str, ...] = ()
    max_output_chars: int = 80_000
    call_timeout_s: float = DEFAULT_CALL_TIMEOUT_S
    max_call_timeout_s: float = DEFAULT_MAX_OP_TIMEOUT_S
    legacy_set: tuple[str, ...] = ()
    author_mode: str = "user"

    def timeout_for(self, op_timeout_s: float | None, requested_s: float | None = None) -> float:
        """The wall-clock bound of one call: the server default, raised to the
        op's own longer bound (capped at max_call_timeout_s), and never below
        a COM timeout the caller passed plus a margin for Word to start."""
        bound = self.call_timeout_s
        if op_timeout_s is not None:
            bound = max(bound, min(float(op_timeout_s), self.max_call_timeout_s))
        if requested_s is not None and requested_s > 0:
            bound = max(bound, min(float(requested_s) + 60.0, self.max_call_timeout_s))
        return bound

    @classmethod
    def from_env(cls, env: Mapping[str, str] | None = None) -> "Settings":
        env = os.environ if env is None else env
        raw_ro = (env.get(ENV_READ_ONLY) or "").strip().lower()
        if raw_ro in _TRUE:
            read_only = True
        elif raw_ro in _FALSE:
            read_only = False
        else:
            raise SettingsError(
                f"{ENV_READ_ONLY}={env.get(ENV_READ_ONLY)!r} is not understood; use 1 or 0")
        forbid = tuple(sorted({n.strip() for n in (env.get(ENV_FORBID) or "").split(",")
                               if n.strip()}))
        from .core.budget import parse_max_chars
        try:
            max_chars = parse_max_chars(env.get(ENV_MAX_OUTPUT))
        except ValueError as exc:
            raise SettingsError(str(exc)) from None
        timeout = _seconds(env, ENV_CALL_TIMEOUT, DEFAULT_CALL_TIMEOUT_S)
        from .core import authorship as _authorship
        author_mode = (env.get(ENV_AUTHOR) or "").strip().lower() or _authorship.USER
        if author_mode not in _authorship.MODES:
            raise SettingsError(
                f"{ENV_AUTHOR}={env.get(ENV_AUTHOR)!r} is not understood; use user (sign with "
                "the user's own name, the default) or assistant (sign as "
                f"{_authorship.ASSISTANT_LABEL!r})")
        max_timeout = _seconds(env, ENV_MAX_CALL_TIMEOUT, DEFAULT_MAX_OP_TIMEOUT_S)
        legacy = _classify_legacy(env)
        return cls(read_only=read_only, forbid=forbid, max_output_chars=max_chars,
                   call_timeout_s=timeout, max_call_timeout_s=max_timeout,
                   legacy_set=legacy, author_mode=author_mode)


def _classify_legacy(env: Mapping[str, str]) -> tuple[str, ...]:
    """Classify every retired setting together. Returns the names of the
    non-blank ones that are old defaults (accepted and ignored); raises
    SettingsError, naming the first refused variable, when any one of them
    limited the tools or is not understood."""
    ignored: list[str] = []
    for name in LEGACY_SETTINGS:
        raw = (env.get(name) or "").strip().lower()
        if not raw:
            continue
        if name in _LEGACY_DEFAULT_VALUES:
            ok = raw in _LEGACY_DEFAULT_VALUES[name]
        elif name == "KS4W_ALL_TOOLS":
            ok = raw in _BOOLEANS_TRUE or raw in _BOOLEANS_FALSE
        else:  # KS4W_LOCK_TOOLS: only a switched-off lock is an old default
            ok = raw in _BOOLEANS_FALSE
        if not ok:
            from .surface import copy as _copy

            raise SettingsError(_copy.RETIRED_LOCK_REFUSAL.replace("{name}", name))
        ignored.append(name)
    return tuple(ignored)


def _seconds(env: Mapping[str, str], name: str, default: float) -> float:
    raw = (env.get(name) or "").strip()
    if not raw:
        return default
    try:
        value = float(raw)
    except ValueError:
        raise SettingsError(f"{name}={raw!r} is not a number of seconds") from None
    if not (MIN_CALL_TIMEOUT_S <= value <= MAX_CALL_TIMEOUT_S):
        raise SettingsError(f"{name}={raw} is outside {MIN_CALL_TIMEOUT_S:g} to "
                            f"{MAX_CALL_TIMEOUT_S:g} seconds")
    return value
