"""The ported refusal envelope and discoverability signpost.

envelope.py is standalone (never imports server.py), so these tests prove
the machinery without the server.
"""

from __future__ import annotations

import asyncio
import json

import pytest

from word_mcp import envelope
from word_mcp.core import errors as err
from word_mcp.core.safesave import MutationLockTimeout
from word_mcp.core.sandbox import SandboxViolation


def test_all_mapped_codes_are_closed_vocabulary():
    for _etype, code in envelope.CODE_MAP:
        assert code in envelope.CLOSED_CODES, (
            f"{code} is outside the closed vocabulary"
        )


def test_every_closed_code_has_a_hint_or_is_deliberate():
    """Hints exist for every code an exception can map to today;
    STALE_ANCHOR and RANGE_OUT_OF_BOUNDS hints are there for the
    raisers in the resolver and view layers; BAD_PARAMS and CONFLICT carry their message."""
    # FAMILY SURFACE: the table is now total, no deliberate gaps.
    for code in envelope.CLOSED_CODES:
        assert envelope.HINTS.get(code), f"{code} has no hint"


@pytest.mark.parametrize("exc,code", [
    (err.AmbiguousTarget("two matches"), "AMBIGUOUS_LOCATION"),
    (err.TargetNotFound("no such paragraph"), "NOT_FOUND"),
    (err.DocumentNotFound("missing.docx"), "NOT_FOUND"),
    (MutationLockTimeout("locked"), "DOCUMENT_LOCKED"),
    (err.DocumentLocked("open in Word"), "DOCUMENT_LOCKED"),
    (err.DocumentCorrupt("bad zip"), "UNSUPPORTED_CONTENT"),
    (err.ValidationFailed("package invalid"), "VALIDATION_FAILED"),
    (err.ProtectedViewRefused("protected"), "PROTECTED_VIEW"),
    (err.WordNotRunning("no instance"), "APP_NOT_RUNNING"),
    (err.WordBusy("dialog open"), "APP_BUSY"),
    (err.WordBlocked("hung"), "APP_BLOCKED"),
    (err.WordDisconnected("closed mid-call"), "CONFLICT"),
    (SandboxViolation("outside root"), "BAD_PARAMS"),
    (err.WordMcpError("generic"), "BAD_PARAMS"),
    (FileExistsError("exists"), "CONFLICT"),
    (FileNotFoundError("gone"), "NOT_FOUND"),
    (ValueError("bad"), "BAD_PARAMS"),
    (RecursionError("deep"), "UNSUPPORTED_CONTENT"),
])
def test_classification(exc, code):
    out = envelope.refusal(exc)
    assert out["ok"] is False
    assert out["error"]["code"] == code
    assert out["error"]["code"] in envelope.CLOSED_CODES


def test_explicit_code_attribute_wins():
    exc = err.WordMcpError("surface locked")
    exc.code = "CONFLICT"
    assert envelope.refusal(exc)["error"]["code"] == "CONFLICT"


def test_short_lookup_error_message_is_named():
    out = envelope.refusal(KeyError(0))
    assert out["error"]["code"] == "BAD_PARAMS"
    assert "internal lookup failed" in out["error"]["message"]


def test_detail_rides_along():
    exc = err.AmbiguousTarget("3 matches for 'Introduction'")
    exc.detail = {"candidates": [4, 17, 92]}
    out = envelope.refusal(exc)
    assert out["error"]["detail"] == {"candidates": [4, 17, 92]}


def test_tool_result_is_one_compact_block_with_iserror():
    """FAMILY SURFACE: replaces the RefusalResult contract. A refusal
    goes on the wire once, compact, with isError=true and no structured
    copy; in-process callers get the raw function's exception instead."""
    import json
    payload = envelope.refusal(err.TargetNotFound("paragraph 99 does not exist"))
    mcp_result = envelope.tool_result(payload, is_error=True)
    assert mcp_result.is_error is True
    assert mcp_result.structured_content is None
    text = mcp_result.content[0].text
    assert json.loads(text)["error"]["code"] == "NOT_FOUND"
    assert text == json.dumps(json.loads(text), ensure_ascii=False, separators=(",", ":"))


def test_hint_tools_name_the_tool_that_holds_each_op():
    """Replaces the pack signpost: a raise site that names ops gets, as
    data, the tool each one lives on (no enable_tools, no packs)."""
    exc = err.WordMcpError("op 'delete_table' is not an apply_edits op")
    exc.hint_tools = ["delete_table", "not_an_op"]
    out = envelope.refusal(exc)
    assert out["error"]["details"]["see_ops"] == [{"op": "delete_table",
                                                  "tool": "word_structure"}]
    assert "enable_tools" not in json.dumps(out)


def test_no_em_dashes_in_envelope_strings():
    for code, hint in envelope.HINTS.items():
        assert "—" not in hint, f"hint for {code} has an em dash"
