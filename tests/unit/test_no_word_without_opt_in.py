"""The suite never starts or attaches to Microsoft Word unless the run opts
in with KS4W_ALLOW_WORD=1 (tests/conftest.py). A crashed run once
left a hidden Word behind because `-m "not live"` still collected
the hidden_word tests."""

import os

import pytest

win32com_client = pytest.importorskip("win32com.client")

pytestmark = pytest.mark.skipif(os.environ.get("KS4W_ALLOW_WORD") == "1",
                                reason="this run opted in to starting Word")


@pytest.mark.parametrize("name", ["Dispatch", "DispatchEx", "GetActiveObject"])
def test_naming_word_skips_instead_of_starting_it(name):
    call = getattr(win32com_client, name)
    with pytest.raises(pytest.skip.Exception, match="KS4W_ALLOW_WORD=1"):
        call("Word.Application")


def test_the_version_specific_progid_is_guarded_too():
    with pytest.raises(pytest.skip.Exception):
        win32com_client.DispatchEx("Word.Application.16")


def test_other_progids_pass_through_to_the_real_call():
    # Scripting.Dictionary ships with Windows and starts no Office process.
    d = win32com_client.Dispatch("Scripting.Dictionary")
    d.Add("k", "v")
    assert d.Count == 1
