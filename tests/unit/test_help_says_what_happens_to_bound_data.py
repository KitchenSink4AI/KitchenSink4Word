"""The help of the ops that change a bound content control says what happens
to its data.

set_form_fields and set_content_control write a bound control's value into
the document's data or property, and resolve_revisions' reject puts a bound
control's earlier value back there; the help of all three said nothing about
bound data (resolve_revisions said only that a reject restores the text)."""

from __future__ import annotations

import family_harness as fh


def _help(op):
    payload, is_error, _raw = fh.start().call("word_help", {"op": op})
    assert not is_error, payload
    return " ".join(str(payload).split())


def test_the_setters_say_they_write_the_bound_data():
    for op in ("set_form_fields", "set_content_control"):
        text = _help(op)
        assert "bound to the document's data or properties" in text, op


def test_resolve_revisions_says_a_reject_puts_the_bound_value_back():
    text = _help("resolve_revisions")
    assert "earlier value" in text and "bound" in text
