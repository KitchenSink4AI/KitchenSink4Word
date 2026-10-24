"""The result of a field nested inside another field's code is not read as text.

A field can sit inside another field's instructions, such as a REF inside an
IF: { IF { REF Budget } > 1000 "Over plan" "Under plan" }. The inner field's
stored result belongs to the outer field's code, and Word shows only the outer
result ("Status: Over plan"). get_text glued the inner result onto it
("Status: 48,250 unitsOver plan"), and the word count counted it. A field nested in
another field's RESULT (a page number inside a link, as a table of contents
writes it) is shown, as before. search_and_replace and its preview counted and
changed the inner result too, where Word's Find and Replace do not see it; they
now leave it alone (the run map that redaction uses still reaches it).

Made-up documents only."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read, stats


def _r(inner):
    return "<w:r>%s</w:r>" % inner


def _fc(kind):
    return _r('<w:fldChar w:fldCharType="%s"/>' % kind)


def _code(text):
    return _r('<w:instrText xml:space="preserve">%s</w:instrText>' % text)


def _t(text):
    return _r('<w:t xml:space="preserve">%s</w:t>' % text)


BOOKMARK = '<w:p><w:bookmarkStart w:id="90" w:name="Budget"/>%s<w:bookmarkEnd w:id="90"/></w:p>' % _t("48,250 units")
NESTED_IN_CODE = ("<w:p>" + _t("Status: ") + _fc("begin") + _code(" IF ") + _fc("begin") + _code(" REF Budget ")
                  + _fc("separate") + _t("48,250 units") + _fc("end") + _code(' > 1000 "Over plan" "Under plan" ')
                  + _fc("separate") + _t("Over plan") + _fc("end") + "</w:p>")
NESTED_IN_RESULT = ("<w:p>" + _t("See ") + _fc("begin") + _code(' HYPERLINK \\l "Budget" ') + _fc("separate")
                    + _t("the budget on page ") + _fc("begin") + _code(" PAGEREF Budget ") + _fc("separate")
                    + _t("7") + _fc("end") + _fc("end") + _t(".") + "</w:p>")
PLAIN_FIELD = "<w:p>" + _t("Total: ") + _fc("begin") + _code(" REF Budget ") + _fc("separate") + _t("48,250 units") \
    + _fc("end") + "</w:p>"


def _doc(tmp_path):
    return cs.build(tmp_path / "fields.docx", BOOKMARK + NESTED_IN_CODE + NESTED_IN_RESULT + PLAIN_FIELD)


def test_get_text_shows_what_word_shows(tmp_path):
    path = _doc(tmp_path)
    texts = [p["text"] for p in read.get_paragraphs(DocxPackage(path))]
    assert texts == ["48,250 units", "Status: Over plan", "See the budget on page 7.", "Total: 48,250 units"]


def test_the_word_count_leaves_the_nested_result_out(tmp_path):
    path = _doc(tmp_path)
    assert stats.word_count(DocxPackage(path))["totals"]["words"] == 2 + 3 + 6 + 3


def test_find_text_does_not_find_text_word_does_not_show(tmp_path):
    path = _doc(tmp_path)
    hits = srv.find_text(str(path), "48,250")
    found = hits["matches"] if isinstance(hits, dict) else hits
    assert sorted(h["paragraph_index"] for h in found) == [0, 3]


def test_a_replace_and_its_preview_leave_the_nested_result_alone(tmp_path):
    path = _doc(tmp_path)
    pv = srv.search_and_replace(str(path), [{"find": "48,250", "replace": "52,000"}], preview=True)
    assert pv["total"] == 2 and [m["paragraph_index"] for m in pv["matches"]] == [0, 3]
    assert not any("unitsOver" in m["before"] + m["after"] for m in pv["matches"])
    out = srv.search_and_replace(str(path), [{"find": "48,250", "replace": "52,000"}], backup=False)
    assert out["total"] == 2
    texts = [p["text"] for p in read.get_paragraphs(DocxPackage(path))]
    assert texts == ["52,000 units", "Status: Over plan", "See the budget on page 7.", "Total: 52,000 units"]
    assert "48,250 units" in cs.part(path)        # the IF's code keeps its stored inner result


def test_a_tracked_replace_leaves_the_nested_result_alone(tmp_path):
    path = _doc(tmp_path)
    out = srv.search_and_replace(str(path), [{"find": "48,250", "replace": "52,000"}], track=True,
                                 author="Sample Proofreader", backup=False)
    assert out["total"] == 2
    assert [p["text"] for p in read.get_paragraphs(DocxPackage(path))][1] == "Status: Over plan"
