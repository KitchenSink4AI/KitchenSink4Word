"""The WORD TESTS banner counts every skipped Word test, whatever the reason:
a test marked live or hidden_word that skipped
for a missing module or a Trust Center setting is a Word test that did not
run, and a test the no-Word guard stopped without a mark is named."""

from __future__ import annotations

import os
import sys
import types

import pytest


def _conftest():
    want = os.path.join("tests", "conftest.py")
    for mod in list(sys.modules.values()):
        if (getattr(mod, "__file__", None) or "").endswith(want):
            return mod
    pytest.fail("tests/conftest.py is not loaded")


def _report(reason: str, *marks: str):
    return types.SimpleNamespace(
        longrepr=("tests/unit/test_x.py", 3, f"Skipped: {reason}"),
        keywords={m: 1 for m in ("test_x", *marks)}, nodeid="tests/unit/test_x.py::test_x")


def test_a_marked_word_test_skipped_for_a_missing_module_is_counted():
    c = _conftest()
    assert c._word_skip(_report("could not import 'fitz'", "hidden_word")) == (
        "could not import 'fitz'")
    assert c._word_skip(_report("Trust Center refuses VBA access", "live")).startswith(
        "Trust Center")


def test_the_guard_skip_is_counted_and_an_unmarked_one_is_named():
    c = _conftest()
    guard = "would start or attach to Microsoft Word (DispatchEx); set KS4W_ALLOW_WORD=1"
    assert c._word_skip(_report(guard, "hidden_word")) == "not allowed to start Word"
    assert c._word_skip(_report(guard)).startswith("UNMARKED")


def test_a_skip_that_has_nothing_to_do_with_word_is_not_counted():
    c = _conftest()
    assert c._word_skip(_report("public_copy release gate: set KS4W_RELEASE_GATE=1")) is None
