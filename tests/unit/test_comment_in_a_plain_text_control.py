"""A comment on text inside a plain-text or bound content control anchors on the
whole control, as Word does.

The comment marks went inside the control's content. Word refuses a file
whose comment reference sits inside a plain-text control, or inside any
control bound to the document's data ("The file appears to be corrupted"),
and the health check still said healthy. Measured in Word on made-up files:
a reference inside such a control fails to open with and without repair;
marks around the whole control open clean; and Word's own Comments.Add on a
word inside a plain-text control anchors on the whole control. A rich-text
control that is not bound keeps the comment on the word itself.

Made-up documents only."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import comments, read


def _add(tmp_path, *, plain, bound):
    path = cs.control_doc(tmp_path / "control.docx", plain=plain, bound=bound)
    pkg = DocxPackage(path)
    out = comments.add_comment(pkg, anchor_text="Marlow", text="Sample comment.", author="Sample Proofreader")
    pkg.save()
    return path, out


def _marks_inside_control(path) -> int:
    xml = cs.part(path)
    content = xml[xml.index("<w:sdtContent>"):xml.index("</w:sdtContent>")]
    return content.count("commentRange") + content.count("commentReference")


@pytest.mark.parametrize("plain,bound", [(True, False), (True, True), (False, True)],
                         ids=["plain_text", "plain_text_bound", "rich_text_bound"])
def test_the_comment_anchors_on_the_whole_control(tmp_path, plain, bound):
    path, out = _add(tmp_path, plain=plain, bound=bound)
    assert _marks_inside_control(path) == 0
    xml = cs.part(path)
    assert xml.index("<w:commentRangeStart") < xml.index("<w:sdt>") < xml.index("</w:sdt>") \
        < xml.index("<w:commentRangeEnd") < xml.index("<w:commentReference")
    assert out["anchored_on"] == "the whole content control 'Client'"
    got = read.get_comments(DocxPackage(path))
    assert [c["text"] for c in got] == ["Sample comment."]


def test_a_rich_text_control_keeps_the_comment_on_the_word(tmp_path):
    path, out = _add(tmp_path, plain=False, bound=False)
    assert _marks_inside_control(path) == 3
    assert "anchored_on" not in out


def test_a_date_control_takes_the_comment_on_the_whole_control(tmp_path):
    """Word refuses comment marks inside a date, drop-down or combo-box
    control too (measured)."""
    body = cs.control_body(plain=False, bound=False).replace(
        "</w:sdtPr>", '<w:date w:fullDate="2026-01-05T00:00:00Z"><w:dateFormat w:val="M/d/yyyy"/></w:date></w:sdtPr>', 1)
    path = cs.build(tmp_path / "date.docx", body)
    pkg = DocxPackage(path)
    out = comments.add_comment(pkg, anchor_text="Marlow", text="Sample comment.", author="Sample Proofreader")
    pkg.save()
    assert _marks_inside_control(path) == 0
    assert out["anchored_on"] == "the whole content control 'Client'"
