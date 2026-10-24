"""get_document_view reads a field nested in another field's code as get_text does.

A field can sit inside another field's instructions, such as a QUOTE inside
an IF condition. The inner field's stored result belongs to the outer code,
and Word shows only the outer result. get_text left it out; the orientation
view glued it on ("Total: 5yes", and five fields deep the result five times).
A field nested in another field's RESULT is shown, as before.

Made-up document only."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read, view


def _r(inner):
    return "<w:r>%s</w:r>" % inner


def _fc(kind):
    return _r('<w:fldChar w:fldCharType="%s"/>' % kind)


def _code(text):
    return _r('<w:instrText xml:space="preserve">%s</w:instrText>' % text)


def _t(text):
    return _r('<w:t xml:space="preserve">%s</w:t>' % text)


NESTED_IN_CODE = ("<w:p>" + _t("Total: ") + _fc("begin") + _code(" IF ") + _fc("begin") + _code(" QUOTE 5 ")
                  + _fc("separate") + _t("5") + _fc("end") + _code(' = 5 "yes" "no" ')
                  + _fc("separate") + _t("yes") + _fc("end") + "</w:p>")
FIVE_DEEP = ("<w:p>" + _t("Deep: ") + "".join(_fc("begin") + _code(" IF ") for _ in range(4))
             + _fc("begin") + _code(" QUOTE x ") + _fc("separate") + _t("deep") + _fc("end")
             + "".join(_code(" = 1 ") + _fc("separate") + _t("") + _fc("end") for _ in range(4))
             + "</w:p>")
NESTED_IN_RESULT = ("<w:p>" + _t("See ") + _fc("begin") + _code(' HYPERLINK "Budget" ') + _fc("separate")
                    + _t("page ") + _fc("begin") + _code(" PAGEREF Budget ") + _fc("separate")
                    + _t("7") + _fc("end") + _fc("end") + _t(".") + "</w:p>")
IN_A_CONTROL = ('<w:sdt><w:sdtPr><w:id w:val="71"/></w:sdtPr><w:sdtContent>'
                + NESTED_IN_CODE.replace("Total: ", "Control total: ") + "</w:sdtContent></w:sdt>")


def _doc(tmp_path, body):
    return DocxPackage(cs.build(tmp_path / "nested.docx", body))


def test_the_view_shows_the_outer_result_only(tmp_path):
    pkg = _doc(tmp_path, NESTED_IN_CODE + NESTED_IN_RESULT)
    text = view.get_document_view(pkg)["view"]
    assert "Total: yes" in text and "5yes" not in text
    assert "See page 7." in text
    assert [p["text"] for p in read.get_paragraphs(pkg)] == ["Total: yes", "See page 7."]


def test_the_view_shows_a_deep_result_once(tmp_path):
    pkg = _doc(tmp_path, FIVE_DEEP)
    text = read.get_paragraphs(pkg)[0]["text"]
    assert text == "Deep: "
    assert "deep" not in view.get_document_view(pkg)["view"]


def test_a_control_paragraph_in_the_view_matches_get_text(tmp_path):
    pkg = _doc(tmp_path, IN_A_CONTROL)
    text = view.get_document_view(pkg)["view"]
    assert "[control] Control total: yes" in text
