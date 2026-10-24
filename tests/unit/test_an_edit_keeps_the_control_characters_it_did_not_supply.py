"""An edit that rewrites a run keeps the tab, line feed and carriage return
characters the document already holds inside w:t, as written. Only text the
call itself supplies is turned into w:tab and w:br.

Word shows a literal control character in w:t as a space. Some generators
write them as character references (&#9; &#10; &#13;). A replace of a
neighbouring word used to turn each of them into a tab or a line break, so
the paragraph read differently after a no-op edit.

Made-up documents only."""

from __future__ import annotations

import zipfile

from lxml import etree

import corpus_shapes as cs
import family_harness as fh

W_NS = cs.W


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, err


def _doc(path):
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read("word/document.xml"))


def _tags(root, name):
    return sum(1 for _ in root.iter("{%s}%s" % (W_NS, name)))


def _t_texts(root):
    return ["".join(t.text or "" for t in p.iter("{%s}t" % W_NS))
            for p in root.iter("{%s}p" % W_NS)]


REFS = '<w:p><w:r><w:t xml:space="preserve">alpha&#9;beta&#10;gamma&#13;delta marker word</w:t></w:r></w:p>'


def test_a_no_op_replace_next_to_character_references_changes_nothing_else(tmp_path):
    f = str(cs.build(tmp_path / "refs.docx", REFS))
    out, err = call("word_edit", "search_and_replace", file_path=f,
                    replacements=[{"find": "marker", "replace": "marker"}], track=False)
    assert not err, out
    root = _doc(f)
    assert _tags(root, "tab") == 0 and _tags(root, "br") == 0
    assert _t_texts(root)[0] == "alpha\tbeta\ngamma\rdelta marker word"


def test_text_the_call_supplies_is_still_converted_beside_the_ones_it_kept(tmp_path):
    f = str(cs.build(tmp_path / "refs2.docx", REFS))
    out, err = call("word_edit", "search_and_replace", file_path=f,
                    replacements=[{"find": "marker", "replace": "one\ttwo"}], track=False)
    assert not err, out
    root = _doc(f)
    assert _tags(root, "tab") == 1 and _tags(root, "br") == 0
    assert _t_texts(root)[0] == "alpha\tbeta\ngamma\rdelta onetwo word"


def test_a_part_with_literal_characters_still_converts_supplied_text(tmp_path):
    body = ('<w:p><w:r><w:t xml:space="preserve">A\nB</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>swap HERE now</w:t></w:r></w:p>')
    f = str(cs.build(tmp_path / "lit.docx", body))
    out, err = call("word_edit", "search_and_replace", file_path=f,
                    replacements=[{"find": "HERE", "replace": "x\ny"}], track=False)
    assert not err, out
    root = _doc(f)
    assert _tags(root, "br") == 1
    assert _t_texts(root)[0] == "A\nB"


def test_a_tracked_replace_and_a_formatting_split_keep_them_too(tmp_path):
    f = str(cs.build(tmp_path / "refs3.docx", REFS))
    out, err = call("word_edit", "search_and_replace", file_path=f,
                    replacements=[{"find": "marker", "replace": "token"}], track=True)
    assert not err, out
    root = _doc(f)
    assert _tags(root, "tab") == 0 and _tags(root, "br") == 0
    assert _t_texts(root)[0].startswith("alpha\tbeta\ngamma\rdelta ")


def _space_attr(root):
    key = "{http://www.w3.org/XML/1998/namespace}space"
    return [(t.get(key), t.text) for t in root.iter("{%s}t" % W_NS)
            if t.text and any(c in t.text for c in "\t\n\r")]


def test_a_run_that_kept_its_characters_keeps_its_preserve_attribute(tmp_path):
    # Word reads a tab or line feed inside w:t as a tab or a space by xml:space="preserve":
    # losing the attribute changes how Word shows the kept characters (found by Word itself).
    for tag, replace in (("noop", "marker"), ("supplied", "one\ttwo")):
        f = str(cs.build(tmp_path / ("keep_%s.docx" % tag), REFS))
        out, err = call("word_edit", "search_and_replace", file_path=f,
                        replacements=[{"find": "marker", "replace": replace}], track=False)
        assert not err, out
        held = _space_attr(_doc(f))
        assert held and all(attr == "preserve" for attr, _ in held), (tag, held)
