"""Run-level mc:AlternateContent and mc:Ignorable elements read as Word shows them.

A run can hold an mc:AlternateContent whose Choice or Fallback carries the
text itself (w:t). Word shows the first Choice whose Requires it understands,
else the Fallback. Block-level alternate content read right; the run-level
form read as nothing. An element of a namespace the document lists in
mc:Ignorable is skipped, with everything inside it; get_text and the view
read the run inside it as text.

Made-up documents only."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read, stats, view

MC = cs.MC


def _t(text):
    return '<w:t xml:space="preserve">%s</w:t>' % text


def _ac(*branches):
    return ('<w:r><mc:AlternateContent xmlns:mc="%s">%s</mc:AlternateContent></w:r>' % (MC, "".join(branches)))


def _choice(requires, text, ns=""):
    return '<mc:Choice xmlns:mc="%s" Requires="%s" %s>%s</mc:Choice>' % (MC, requires, ns, _t(text))


FALLBACK = '<mc:Fallback xmlns:mc="%s">%%s</mc:Fallback>' % MC
UNKNOWN_NS = 'xmlns:zz="urn:example:made-up-feature"'
KNOWN_NS = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'

BODY = (
    # an understood Choice is shown, the Fallback is not
    '<w:p><w:r>' + _t("Known: ") + '</w:r>' + _ac(_choice("w14", "CHOICE-SHOWN", KNOWN_NS), FALLBACK % _t("FALLBACK-HIDDEN")) + '</w:p>'
    # an unknown Requires: the Fallback is shown
    '<w:p><w:r>' + _t("Unknown: ") + '</w:r>' + _ac(_choice("zz", "CHOICE-HIDDEN", UNKNOWN_NS), FALLBACK % _t("FALLBACK-SHOWN")) + '</w:p>'
    # an element of an ignorable namespace holding a run: skipped
    '<w:p xmlns:mc="%s" mc:Ignorable="x98" xmlns:x98="urn:example:x98"><w:r>' % MC + _t("Before; ") + '</w:r><x98:made>'
    '<w:r>' + _t("IGNORED-TEXT") + '</w:r></x98:made><w:r>' + _t("after.") + '</w:r></w:p>'
)



def _pkg(tmp_path):
    return DocxPackage(cs.build(tmp_path / "mc.docx", BODY))


def test_get_text_reads_the_branch_word_shows(tmp_path):
    texts = [p["text"] for p in read.get_paragraphs(_pkg(tmp_path))]
    assert texts[0] == "Known: CHOICE-SHOWN"
    assert texts[1] == "Unknown: FALLBACK-SHOWN"


def test_the_view_and_find_text_read_the_same_branch(tmp_path):
    pkg = _pkg(tmp_path)
    text = view.get_document_view(pkg)["view"]
    assert "Known: CHOICE-SHOWN" in text and "Unknown: FALLBACK-SHOWN" in text
    assert "HIDDEN" not in text
    assert len(read.find_text(pkg, "FALLBACK-SHOWN")) == 1
    assert read.find_text(pkg, "FALLBACK-HIDDEN") == []


def test_the_word_count_counts_the_branch_word_shows(tmp_path):
    words = stats.word_count(_pkg(tmp_path))["totals"]["words"]
    assert words == 2 + 2 + 2


def test_an_ignorable_element_is_skipped_everywhere(tmp_path):
    pkg = _pkg(tmp_path)
    assert read.get_paragraphs(pkg)[2]["text"] == "Before; after."
    assert "IGNORED" not in view.get_document_view(pkg)["view"]
    assert read.find_text(pkg, "IGNORED-TEXT") == []


def test_a_replace_does_not_touch_an_ignorable_element_and_edits_around_it(tmp_path):
    from word_mcp import server as srv

    path = cs.build(tmp_path / "mc2.docx", BODY)
    gone = srv.search_and_replace(str(path), [{"find": "IGNORED-TEXT", "replace": "X"}], backup=False)
    assert gone["total"] == 0
    done = srv.search_and_replace(str(path), [{"find": "after", "replace": "later"}], backup=False)
    assert done["total"] == 1
    assert read.get_paragraphs(DocxPackage(path))[2]["text"] == "Before; later."
    assert "IGNORED-TEXT" in part(path)


def part(path):
    return cs.part(path)
