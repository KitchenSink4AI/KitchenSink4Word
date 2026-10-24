"""A formatting change or a tracked replacement of a word inside a run whose
text holds tab, line feed or carriage return characters (written as character
references by some generators) leaves every untouched piece of that text with
xml:space="preserve". Word shows such a character in w:t as a space unless the
attribute is there, and splitting the run used to make fresh w:t elements
without it when no whitespace sat at the cut.

Made-up documents only."""

from __future__ import annotations

import zipfile

import pytest
from lxml import etree

import corpus_shapes as cs
import family_harness as fh

W_NS = cs.W
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
RAW = "A&#9;BmarkC&#10;D&#13;E"


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, err


def _held(path):
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    return [(t.get(SPACE), t.text) for t in root.iter("{%s}t" % W_NS)
            if t.text and any(c in t.text for c in "\t\n\r")]


def _text(path):
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    return "".join(t.text or "" for t in root.iter("{%s}t" % W_NS))


@pytest.mark.parametrize("raw", [RAW, "A&#9;BmarkC", "markC&#10;D&#13;E", "x&#9;y mark z&#9;w"])
def test_a_formatting_split_keeps_preserve_on_every_piece(tmp_path, raw):
    f = str(cs.build(tmp_path / "fmt.docx", cs.p(raw)))
    out, err = call("word_format", "format_text", file_path=f, find="mark",
                    formatting={"bold": True})
    assert not err, out
    held = _held(f)
    assert held and all(attr == "preserve" for attr, _ in held), held
    assert "mark" in _text(f)


@pytest.mark.parametrize("raw", [RAW, "A&#9;BmarkC", "markC&#10;D&#13;E", "x&#9;y mark z&#9;w"])
def test_a_tracked_replace_keeps_preserve_on_every_piece(tmp_path, raw):
    f = str(cs.build(tmp_path / "trk.docx", cs.p(raw)))
    out, err = call("word_edit", "search_and_replace", file_path=f,
                    replacements=[{"find": "mark", "replace": "TOKEN"}], track=True)
    assert not err, out
    held = _held(f)
    assert held and all(attr == "preserve" for attr, _ in held), held


def test_a_run_without_the_attribute_does_not_gain_it_on_pieces_with_no_controls(tmp_path):
    body = '<w:p><w:r><w:t>plain mark here</w:t></w:r></w:p>'
    f = str(cs.build(tmp_path / "plain.docx", body))
    out, err = call("word_format", "format_text", file_path=f, find="mark",
                    formatting={"bold": True})
    assert not err, out
    with zipfile.ZipFile(f) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    pieces = {t.text: t.get(SPACE) for t in root.iter("{%s}t" % W_NS)}
    assert pieces["mark"] is None


def test_the_retracking_split_keeps_preserve_on_a_piece_with_kept_controls():
    from word_mcp.ops import retrack

    t = etree.Element("{%s}t" % W_NS)
    t.text = "A\tB"
    t.set(SPACE, "preserve")
    retrack._preserve(t)
    assert t.get(SPACE) == "preserve"
    t2 = etree.Element("{%s}t" % W_NS)
    t2.text = "plain"
    t2.set(SPACE, "preserve")
    retrack._preserve(t2)
    assert t2.get(SPACE) is None
