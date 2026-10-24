"""The health checks call a file unhealthy when Word refuses to open it, and no
change may make such a file.

Each shape was measured in Word on a made-up file: a comment reference
inside a plain-text, date, drop-down or combo-box content control or a
data-bound one, and a field inside a plain-text control, fail to open with and without repair ("The file
appears to be corrupted"). The XML is well-formed, so diagnose_document said
healthy and validate passed. Shapes Word opens clean stay healthy: the
comment's range marks alone inside the control, any marks inside a
rich-text control that is not bound, a bookmark or a tracked change inside a
plain-text control.

Made-up documents only."""

from __future__ import annotations

import pytest
from lxml import etree

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.errors import ValidationFailed
from word_mcp.core.package import DocxPackage, qn
from word_mcp.ops import diagnostics

COMMENTS = (cs.DECL + '<w:comments xmlns:w="%s"><w:comment w:id="0" w:author="Sample Proofreader" '
            'w:initials="SR" w:date="2026-01-05T10:00:00Z"><w:p><w:r><w:annotationRef/></w:r><w:r>'
            '<w:t>Sample comment.</w:t></w:r></w:p></w:comment></w:comments>' % cs.W)
WITH_COMMENTS = dict(extra={"word/comments.xml": COMMENTS}, rels=[("rIdK", "comments", "comments.xml")],
                     ct=[("/word/comments.xml",
                          "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml")])
CRS, CRE = '<w:commentRangeStart w:id="0"/>', '<w:commentRangeEnd w:id="0"/>'
REF = '<w:r><w:commentReference w:id="0"/></w:r>'
RUN = '<w:r><w:t>Marlow Crates Limited</w:t></w:r>'
FIELD = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE '
         '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r>'
         '<w:r><w:fldChar w:fldCharType="end"/></w:r>')


def _doc(tmp_path, inner, *, plain=True, bound=False, outer_before="", outer_after="", kind=""):
    body = cs.control_body(plain=plain, bound=bound, inner=inner)
    if kind:
        body = body.replace("</w:sdtPr>", kind + "</w:sdtPr>", 1)
    if outer_before or outer_after:
        body = body.replace("<w:sdt>", outer_before + "<w:sdt>", 1).replace("</w:sdt>", "</w:sdt>" + outer_after, 1)
    kw = dict(WITH_COMMENTS)
    if bound:
        kw = {"extra": {**WITH_COMMENTS["extra"], **cs.STORE_PARTS["extra"]},
              "rels": WITH_COMMENTS["rels"] + cs.STORE_PARTS["rels"],
              "ct": WITH_COMMENTS["ct"] + cs.STORE_PARTS["ct"]}
    return cs.build(tmp_path / "shape.docx", body, **kw)


REFUSED = {
    "reference_inside_plain_text": dict(inner=RUN + REF, outer_before=CRS, outer_after=CRE),
    "marks_inside_plain_text_bound": dict(inner=CRS + RUN + CRE + REF, bound=True),
    "marks_inside_rich_text_bound": dict(inner=CRS + RUN + CRE + REF, plain=False, bound=True),
    "field_inside_plain_text": dict(inner=FIELD),
    "simple_field_inside_plain_text": dict(inner='<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'),
    "marks_inside_date": dict(inner=CRS + RUN + CRE + REF, plain=False, kind=(
        '<w:date w:fullDate="2026-01-05T00:00:00Z"><w:dateFormat w:val="M/d/yyyy"/></w:date>')),
    "marks_inside_drop_down": dict(inner=CRS + RUN + CRE + REF, plain=False, kind=(
        '<w:dropDownList><w:listItem w:displayText="Marlow Crates Limited" w:value="M"/></w:dropDownList>')),
    "marks_inside_combo_box": dict(inner=CRS + RUN + CRE + REF, plain=False, kind=(
        '<w:comboBox><w:listItem w:displayText="Marlow Crates Limited" w:value="M"/></w:comboBox>')),
}
OPENS = {
    "range_inside_reference_outside": dict(inner=CRS + RUN + CRE, outer_after=REF),
    "marks_inside_rich_text": dict(inner=CRS + RUN + CRE + REF, plain=False),
    "marks_around_the_control": dict(inner=RUN, outer_before=CRS, outer_after=CRE + REF),
    "bookmark_inside_plain_text": dict(inner='<w:bookmarkStart w:id="5" w:name="Probe"/>' + RUN
                                       + '<w:bookmarkEnd w:id="5"/>'),
}


@pytest.mark.parametrize("name", sorted(REFUSED))
def test_a_shape_word_refuses_is_unhealthy_and_fails_validate(tmp_path, name):
    path = _doc(tmp_path, **REFUSED[name])
    report = diagnostics.diagnose_document(DocxPackage(path))
    assert report["ok"] is False
    assert [p["category"] for p in report["problems"] if p["severity"] == "error"] == ["word_refuses"]
    core = srv.validate(str(path))["results"]["core"]
    assert core["passed"] is False and core["findings"]["word_would_refuse"]


@pytest.mark.parametrize("name", sorted(OPENS))
def test_a_shape_word_opens_stays_healthy(tmp_path, name):
    path = _doc(tmp_path, **OPENS[name])
    report = diagnostics.diagnose_document(DocxPackage(path))
    assert not [p for p in report["problems"] if p["category"] == "word_refuses"]
    assert srv.validate(str(path))["results"]["core"]["findings"]["word_would_refuse"] == []


def test_no_change_may_add_such_a_shape(tmp_path):
    path = _doc(tmp_path, **OPENS["range_inside_reference_outside"])
    before = path.read_bytes()
    pkg = DocxPackage(path)
    content = pkg.root().find(f".//{qn('w:sdtContent')}")
    ref_run = etree.SubElement(content, qn("w:r"))
    etree.SubElement(ref_run, qn("w:commentReference")).set(qn("w:id"), "0")
    pkg.mark_dirty()
    with pytest.raises(ValidationFailed, match="Word refuses to open"):
        pkg.save(do_backup=False)
    assert path.read_bytes() == before


def test_a_file_that_already_has_one_can_still_be_edited_elsewhere(tmp_path):
    path = _doc(tmp_path, **REFUSED["field_inside_plain_text"])
    pkg = DocxPackage(path)
    last = pkg.body().findall(qn("w:p"))[-1]
    last.find(f".//{qn('w:t')}").text = "Closing line, edited."
    pkg.mark_dirty()
    pkg.save(do_backup=False)
    assert "Closing line, edited." in cs.part(path)
