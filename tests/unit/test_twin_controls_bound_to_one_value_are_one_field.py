"""set_form_fields sets a value shown by two controls bound to it, instead of refusing them as two fields.

A cover page's Author control and a body line's Author control are both bound
to the document's Author, so they always show the same value: Word fills both
from the one property. set_form_fields refused {"Author": ...} on such a
document as ambiguous ("give the fields unique names/tags") although both
controls are one value, and renaming a cover page's control is not what anyone
asked for. Now it writes the value once: the property and both controls show
it, as Word shows them. Two controls that share a name but show different
values still refuse, as before. Made-up documents only."""

from __future__ import annotations

import re
import zipfile

import pytest

from word_mcp import server as srv
from word_mcp.core.errors import WordMcpError
from test_reject_of_an_inserted_bound_control_keeps_its_values import _r, control, report


def _twins(path):
    """The made-up report, with a second Author control (as a cover page's) on a closing line."""
    return report(path, after="<w:p>%s%s</w:p>" % (_r("Signed: "), control("creator", _r("Sample Author"), 499)))


def _authors(path):
    with zipfile.ZipFile(path) as z:
        doc = z.read("word/document.xml").decode("utf8")
        core = z.read("docProps/core.xml").decode("utf8")
    shown = re.findall(r'<w:alias w:val="Author"/>.*?<w:sdtContent>(.*?)</w:sdtContent>', doc, re.S)
    texts = ["".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", s)) for s in shown]
    return texts, re.search(r"<dc:creator>([^<]*)</dc:creator>", core).group(1)


def test_two_controls_bound_to_the_author_are_set_together(tmp_path):
    path = _twins(tmp_path / "twins.docx")
    assert _authors(path) == (["Sample Author", "Sample Author"], "Sample Author")
    out = srv.set_form_fields(str(path), {"Author": "Casey Quill"}, backup=False)
    assert out.get("ok", True) and "Author" in out["filled"], out
    assert _authors(path) == (["Casey Quill", "Casey Quill"], "Casey Quill")


def test_two_controls_with_one_name_and_different_values_still_refuse(tmp_path):
    body = ('<w:p><w:sdt><w:sdtPr><w:alias w:val="Depot"/><w:id w:val="1"/><w:text/></w:sdtPr><w:sdtContent>%s'
            "</w:sdtContent></w:sdt></w:p><w:p><w:sdt><w:sdtPr><w:alias w:val=\"Depot\"/><w:id w:val=\"2\"/><w:text/>"
            "</w:sdtPr><w:sdtContent>%s</w:sdtContent></w:sdt></w:p>" % (_r("North Quay"), _r("South Quay")))
    import corpus_shapes as cs

    path = cs.build(tmp_path / "two.docx", body)
    before = path.read_bytes()
    with pytest.raises(WordMcpError) as err:
        srv.set_form_fields(str(path), {"Depot": "East Quay"}, backup=False)
    assert "2 form fields match" in str(err.value)
    assert path.read_bytes() == before
