"""A content control bound to a document property keeps an edit, or refuses it.

Word's cover pages and Insert > Quick Parts > Document Property bind a control
to a document property: the core properties (Title, Subject, Author...) and the
extended ones (Company, Manager), which Word keeps in docProps/core.xml and
docProps/app.xml rather than in a custom XML part. Word fills such a control
from the property each time it opens the file. set_content_control and
replaces inside these controls answered ok while the property kept the old
value, so Word showed the old title or company again with no tracked change
left (measured in Word on made-up files), and rejecting Word's own tracked
Title edit left the rejected title in the property.

Now the setters write the property (Word adds a property element the part
lacks, and so does this), other edits refuse with what Word would show, a
reject puts the property back, and every control bound to the same property
shows the new value at once, as in Word (a cover page's Title and a header's).

Made-up documents only."""

from __future__ import annotations

import re
import zipfile

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.errors import WordMcpError
from word_mcp.core.package import DocxPackage
from word_mcp.ops import forms, read

CORE_ID = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"
APP_ID = "{6668398D-A668-4E3E-A5EB-62B293D839F1}"
DC = "http://purl.org/dc/elements/1.1/"
CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
EP = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
CORE_MAP = "xmlns:ns0='%s' xmlns:ns1='%s'" % (DC, CP)


def _core(title="Quarterly Crate Review", subject="<dc:subject>Crate counts</dc:subject>"):
    return (cs.DECL + '<cp:coreProperties xmlns:cp="%s" xmlns:dc="%s" xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>%s</dc:title>%s'
            "<dc:creator>Sample Author</dc:creator></cp:coreProperties>" % (CP, DC, title, subject))


APP = cs.DECL + '<Properties xmlns="%s"><Company>Fenwick Yard Traders</Company></Properties>' % EP


def _control(alias, store, mapping, xpath, content, cid):
    return ('<w:sdt><w:sdtPr><w:alias w:val="%s"/><w:tag w:val=""/><w:id w:val="%d"/><w:dataBinding '
            'w:prefixMappings="%s" w:xpath="%s" w:storeItemID="%s"/><w:text/></w:sdtPr><w:sdtContent>%s'
            "</w:sdtContent></w:sdt>" % (alias, cid, mapping, xpath, store, content))


def _r(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


def title(content=None, cid=401):
    return _control("Title", CORE_ID, CORE_MAP, "/ns1:coreProperties[1]/ns0:title[1]",
                    content or _r("Quarterly Crate Review"), cid)


def subject(cid=402):
    return _control("Subject", CORE_ID, CORE_MAP, "/ns1:coreProperties[1]/ns0:subject[1]", _r("Crate counts"), cid)


def company(cid=403):
    return _control("Company", APP_ID, "xmlns:ns0='%s'" % EP, "/ns0:Properties[1]/ns0:Company[1]",
                    _r("Fenwick Yard Traders"), cid)


def _doc(path, *, body_title=None, header_title=None, core=None):
    """A made-up report: a Title control, a Subject and a Company control, and a Title in the header."""
    body = ("<w:p>%s</w:p><w:p>%s%s</w:p><w:p>%s%s</w:p>%s"
            % (body_title or title(), _r("About: "), subject(), _r("Prepared for "), company(),
               cs.p("The crate count rose in the third month.")))
    body += ('<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>'
             "</w:sectPr>")
    header = (cs.DECL + '<w:hdr xmlns:w="%s"><w:p>%s%s</w:p></w:hdr>'
              % (cs.W, _r("Report: "), header_title or title(cid=404)))
    path = cs.build(path, body, sect=False,
                    extra={"word/header1.xml": header, "docProps/core.xml": core or _core(), "docProps/app.xml": APP},
                    rels=[("rIdH", "header", "header1.xml")],
                    ct=[("/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
                        ("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
                        ("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml")])
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["_rels/.rels"] = (cs.DECL + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/officeDocument" '
                            'Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/'
                            'package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                            '<Relationship Id="rId3" Type="%s/extended-properties" Target="docProps/app.xml"/>'
                            "</Relationships>" % (cs.PKG_REL, cs.R, cs.R)).encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    return path


def _prop(path, tag):
    part = "docProps/app.xml" if tag == "Company" else "docProps/core.xml"
    m = re.search(r"<(?:\w+:)?%s>([^<]*)</(?:\w+:)?%s>" % (tag, tag), cs.part(path, part))
    return m.group(1) if m else None


def test_set_content_control_writes_the_title_property(tmp_path):
    path = _doc(tmp_path / "t.docx")
    out = srv.set_content_control(str(path), "Annual Crate Review", index=0, backup=False)
    assert out.get("bound_data_updated") is True
    assert _prop(path, "title") == "Annual Crate Review"
    # the header's Title shows it too, as Word shows it in every control bound to the Title
    assert "Annual Crate Review" in cs.part(path, "word/header1.xml")
    assert "Quarterly" not in cs.part(path, "word/header1.xml")


def test_set_content_control_writes_the_company_property(tmp_path):
    path = _doc(tmp_path / "c.docx")
    srv.set_content_control(str(path), "Harbour Freight", index=2, backup=False)
    assert _prop(path, "Company") == "Harbour Freight"


def test_set_form_fields_writes_the_property(tmp_path):
    path = _doc(tmp_path / "f.docx")
    out = srv.set_form_fields(str(path), {"Subject": "Pallet counts"}, backup=False)
    assert out["bound_data_updated"] == ["Subject"]
    assert _prop(path, "subject") == "Pallet counts"


def test_a_property_the_part_lacks_is_added(tmp_path):
    path = _doc(tmp_path / "n.docx", core=_core(subject=""))
    srv.set_content_control(str(path), "Pallet counts", index=1, backup=False)
    assert _prop(path, "subject") == "Pallet counts"


@pytest.mark.parametrize("find,new,track", [("Quarterly", "Annual", False), ("Quarterly", "Annual", True),
                                            ("Fenwick", "Harbour", False)])
def test_a_replace_inside_a_property_control_refuses_and_says_what_word_shows(tmp_path, find, new, track):
    path = _doc(tmp_path / "r.docx")
    before = path.read_bytes()
    with pytest.raises(WordMcpError) as err:
        srv.search_and_replace(str(path), [{"find": find, "replace": new}], track=track,
                               author="Sample Proofreader", backup=False)
    msg = str(err.value)
    prop, shown = ("Title", "Quarterly Crate Review") if find == "Quarterly" else ("Company", "Fenwick Yard Traders")
    assert "bound to the document's %s property" % prop in msg
    assert "Word would show %r" % shown in msg and "set_content_control" in msg
    assert path.read_bytes() == before


@pytest.mark.parametrize("start,alias", [(0, "Title"), (1, "Subject"), ("client", "Client")])
def test_a_tracked_delete_of_a_bound_controls_paragraph_refuses_with_a_next_step_that_fits(tmp_path, start, alias):
    """Word refills a bound control from its value when it opens a file in which only the control's text
    is tracked as deleted, so a tracked delete of its paragraph refuses. The way on fits a deletion: delete
    the paragraph without tracking (the control goes with it and the value stays, as in Word), or with
    Track Changes on in Word, which marks the control itself as deleted."""
    if start == "client":
        path, start = cs.control_doc(tmp_path / "c.docx", plain=True, bound=True), 0
    else:
        path = _doc(tmp_path / "d.docx")
    before = path.read_bytes()
    with pytest.raises(WordMcpError) as err:
        srv.delete_paragraphs(str(path), start=start, end=start, track=True, author="Sample Proofreader",
                              backup=False)
    msg = str(err.value)
    assert path.read_bytes() == before
    assert "track=false" in msg and "Track Changes on in Word" in msg, msg
    assert "set_content_control" not in msg, msg
    srv.delete_paragraphs(str(path), start=start, end=start, track=False, backup=False)
    assert alias not in [c["alias"] for c in forms.list_content_controls(DocxPackage(path))["controls"]]


def test_a_replace_beside_the_controls_still_works(tmp_path):
    path = _doc(tmp_path / "b.docx")
    srv.search_and_replace(str(path), [{"find": "third month", "replace": "fourth month"}], backup=False)
    assert read.get_paragraphs(DocxPackage(path))[3]["text"] == "The crate count rose in the fourth month."


def test_reject_of_words_tracked_title_edit_puts_the_title_back(tmp_path):
    # Word's own shape: the edit tracked in the body's Title AND in the header's, the property new
    ins = '<w:ins w:id="%d" w:author="Sample Editor" w:date="2026-01-05T10:00:00Z">%s</w:ins>'
    dele = ('<w:del w:id="%d" w:author="Sample Editor" w:date="2026-01-05T10:00:00Z"><w:r>'
            '<w:delText xml:space="preserve">Quarterly Crate Review</w:delText></w:r></w:del>')
    tracked = ins % (1, _r("Annual Crate Review")) + dele % 2
    path = _doc(tmp_path / "rj.docx", body_title=title(tracked), header_title=title(dele % 3 + ins % (4, _r(
        "Annual Crate Review")), cid=404), core=_core(title="Annual Crate Review"))
    out = srv.resolve_revisions(str(path), "reject", backup=False)
    assert out["revisions_resolved"] == 4
    assert _prop(path, "title") == "Quarterly Crate Review"
    assert [c["value"] for c in forms.list_content_controls(DocxPackage(path))["controls"]][0] == "Quarterly Crate Review"
    assert "Annual" not in cs.part(path, "word/header1.xml")
