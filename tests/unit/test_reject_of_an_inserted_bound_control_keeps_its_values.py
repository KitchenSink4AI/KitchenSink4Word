"""Rejecting the tracked insertion of a bound content control keeps
the values the control shows.

Someone with Track Changes on can insert a content control bound to the
document's values: Word's cover pages bind their Title, Subtitle, Author and
Abstract controls to the document's Title, Subject and Author properties and
to the cover page's Abstract, and Insert > Quick Parts > Document Property
adds a single Title control. Word marks such a control's start and end as
inserted (w:customXmlInsRangeStart/End) or, on a cover page, inserts the text
boxes that hold the controls inside an inserted run. Word's own Reject All
takes the inserted controls out and leaves every value as it was.

The reject used to plan a data write for every bound control whose text the
reject changed, so an inserted control, whose rejected text is empty, wrote
an empty value: the document's Title, Subject, Author and Abstract were
blanked, and every control still showing them (the title line, the header's
running title) showed nothing when Word opened the file. Only a rejected
change TO an existing control's value puts a value back; a rejected
insertion of a control leaves the values exactly as they are.

The shapes below are Word's own (its XML from a cover page and a Title
control inserted with Track Changes on, rebuilt here with made-up values).

Made-up documents only."""

from __future__ import annotations

import re
import zipfile

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.package import DocxPackage
from word_mcp.ops import forms

CORE_ID = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"
COVER_ID = "{55AF091B-3C7A-41E3-B477-F2FDAA23CFDA}"
DC = "http://purl.org/dc/elements/1.1/"
CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
CPP = "http://schemas.microsoft.com/office/2006/coverPageProps"
CORE_MAP = "xmlns:ns0='%s' xmlns:ns1='%s'" % (DC, CP)
COVER_MAP = "xmlns:ns0='%s'" % CPP
WHO = 'w:author="Sample Editor" w:date="2026-01-05T10:00:00Z"'
OTHER = 'w:author="Second Editor" w:date="2026-01-06T10:00:00Z"'

VALUES = {"title": "Quarterly Crate Review", "subject": "Crate counts by depot", "creator": "Sample Author",
          "Abstract": "A made-up summary of crate counts."}
CORE = (cs.DECL + '<cp:coreProperties xmlns:cp="%s" xmlns:dc="%s" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>%s</dc:title><dc:subject>%s</dc:subject>'
        "<dc:creator>%s</dc:creator></cp:coreProperties>" % (CP, DC, VALUES["title"], VALUES["subject"],
                                                              VALUES["creator"]))
COVER = (cs.DECL + '<CoverPageProperties xmlns="%s"><PublishDate>2031-03-14</PublishDate><Abstract>%s</Abstract>'
         "<CompanyAddress/><CompanyPhone/><CompanyFax/><CompanyEmail/></CoverPageProperties>" % (CPP, VALUES["Abstract"]))
COVER_PROPS = (cs.DECL.replace('standalone="yes"', 'standalone="no"') + '<ds:datastoreItem ds:itemID="%s" '
               'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs>'
               '<ds:schemaRef ds:uri="%s"/></ds:schemaRefs></ds:datastoreItem>' % (COVER_ID, CPP))

BIND = {"title": (CORE_ID, CORE_MAP, "/ns1:coreProperties[1]/ns0:title[1]"),
        "subject": (CORE_ID, CORE_MAP, "/ns1:coreProperties[1]/ns0:subject[1]"),
        "creator": (CORE_ID, CORE_MAP, "/ns1:coreProperties[1]/ns0:creator[1]"),
        "Abstract": (COVER_ID, COVER_MAP, "/ns0:CoverPageProperties[1]/ns0:Abstract[1]")}
ALIAS = {"title": "Title", "subject": "Subject", "creator": "Author", "Abstract": "Abstract"}


def _r(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


def _pr(key, cid):
    store, mapping, xpath = BIND[key]
    return ('<w:sdtPr><w:alias w:val="%s"/><w:id w:val="%d"/><w:dataBinding w:prefixMappings="%s" w:xpath="%s" '
            'w:storeItemID="%s"/><w:text/></w:sdtPr>' % (ALIAS[key], cid, mapping, xpath, store))


def control(key, content, cid):
    """A run-level control bound to one of the document's values."""
    return "<w:sdt>%s<w:sdtContent>%s</w:sdtContent></w:sdt>" % (_pr(key, cid), content)


def inserted_control(key, cid, first_id, who=WHO):
    """Word's tracked insertion of a run-level bound control (Quick Parts > Document Property): its start
    and end marked as inserted, its text inserted."""
    a, b, c = first_id, first_id + 1, first_id + 2
    return ('<w:customXmlInsRangeStart w:id="%d" %s/><w:sdt>%s<w:sdtContent><w:customXmlInsRangeEnd w:id="%d"/>'
            '<w:ins w:id="%d" %s>%s</w:ins><w:customXmlInsRangeStart w:id="%d" %s/></w:sdtContent></w:sdt>'
            '<w:customXmlInsRangeEnd w:id="%d"/>' % (a, who, _pr(key, cid), a, b, who, _r(VALUES[key]), c, who, c))


def cover_page(who=WHO):
    """Word's tracked insertion of a cover page: a block-level control from the Cover Pages gallery, its
    start and end marked as inserted, holding one inserted paragraph whose inserted run carries the text
    boxes with the Title, Subtitle (Subject), Author and Abstract controls, their text inserted too."""
    ins = lambda i, inner: '<w:ins w:id="%d" %s>%s</w:ins>' % (i, who, inner)  # noqa: E731
    box = lambda inner: ('<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="position:absolute;'  # noqa: E731
                         'width:400pt;height:90pt"><v:textbox><w:txbxContent>%s</w:txbxContent></v:textbox>'
                         "</v:shape></w:pict>" % inner)
    block = lambda key, cid, i: ("<w:sdt>%s<w:sdtContent><w:p>%s</w:p></w:sdtContent></w:sdt>"  # noqa: E731
                                 % (_pr(key, cid), ins(i, _r(VALUES[key]))))
    boxes = (box(block("creator", 911, 21) + block("Abstract", 912, 22))
             + box("<w:p>%s</w:p>" % control("title", ins(23, _r(VALUES["title"])), 913) + block("subject", 914, 24)))
    return ('<w:customXmlInsRangeStart w:id="11" %s/><w:sdt><w:sdtPr><w:id w:val="910"/><w:docPartObj>'
            '<w:docPartGallery w:val="Cover Pages"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>'
            '<w:customXmlInsRangeEnd w:id="11"/><w:p><w:pPr><w:rPr><w:ins w:id="12" %s/></w:rPr></w:pPr>%s</w:p>'
            '<w:customXmlInsRangeStart w:id="13" %s/></w:sdtContent></w:sdt><w:customXmlInsRangeEnd w:id="13"/>'
            % (who, who, ins(14, "<w:r>%s</w:r>" % box(boxes)), who))


def report(path, *, before="", last_para_extra="", after=""):
    """A made-up report whose first lines show the document's Title, Subject, Author and Abstract in bound
    controls, with the Title in the header too."""
    body = (before
            + "<w:p>%s</w:p>" % control("title", _r(VALUES["title"]), 401)
            + "<w:p>%s%s</w:p>" % (_r("Subject: "), control("subject", _r(VALUES["subject"]), 402))
            + "<w:p>%s%s</w:p>" % (_r("Prepared by "), control("creator", _r(VALUES["creator"]), 403))
            + "<w:p>%s</w:p>" % control("Abstract", _r(VALUES["Abstract"]), 404)
            + "<w:p>%s%s</w:p>" % (_r("The crate count rose in the third month."), last_para_extra)
            + after
            + '<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>'
              "</w:sectPr>")
    header = (cs.DECL + '<w:hdr xmlns:w="%s"><w:p>%s%s</w:p></w:hdr>'
              % (cs.W, _r("Running title: "), control("title", _r(VALUES["title"]), 405)))
    path = cs.build(path, body, sect=False,
                    extra={"word/header1.xml": header, "docProps/core.xml": CORE, "customXml/item1.xml": COVER,
                           "customXml/itemProps1.xml": COVER_PROPS, "customXml/_rels/item1.xml.rels": cs.STORE_RELS},
                    rels=[("rIdH", "header", "header1.xml"), ("rIdC", "customXml", "../customXml/item1.xml")],
                    ct=[("/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"),
                        ("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
                        ("/customXml/itemProps1.xml",
                         "application/vnd.openxmlformats-officedocument.customXmlProperties+xml")])
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["_rels/.rels"] = (cs.DECL + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/officeDocument" '
                            'Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/'
                            'package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                            "</Relationships>" % (cs.PKG_REL, cs.R)).encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    return path


def values(path):
    core = cs.part(path, "docProps/core.xml")
    got = {k: (re.search(r"<dc:%s>([^<]*)</dc:%s>" % (k, k), core) or [None, None])[1]
           for k in ("title", "subject", "creator")}
    got["Abstract"] = (re.search(r"<Abstract>([^<]*)</Abstract>", cs.part(path, "customXml/item1.xml")) or [None, None])[1]
    return got


def shown(path):
    """(alias, text shown) of every content control in the body."""
    rows = forms.list_content_controls(DocxPackage(path))["controls"]
    return [(c.get("alias"), c.get("value")) for c in rows]


SHAPES = {
    "title_control": dict(last_para_extra='<w:ins w:id="30" %s>%s</w:ins>' % (WHO, _r(" Title: "))
                          + inserted_control("title", 420, 31)),
    "cover_page": dict(before=cover_page()),
}


@pytest.mark.parametrize("author", [None, "Sample Editor"])
@pytest.mark.parametrize("shape", sorted(SHAPES))
def test_rejecting_an_inserted_bound_control_keeps_the_documents_values(tmp_path, shape, author):
    path = report(tmp_path / ("%s.docx" % shape), **SHAPES[shape])
    assert values(path) == VALUES
    out = srv.resolve_revisions(str(path), "reject", author=author, backup=False)
    assert out["revisions_resolved"] >= 1 and "left_tracked" not in out
    assert values(path) == VALUES, "Word's own Reject All keeps every value the document had"
    # the controls that were there before the insertion still show the values
    kept = [(a, t) for a, t in shown(path) if t]
    for key in ("title", "subject", "creator", "Abstract"):
        assert (ALIAS[key], VALUES[key]) in kept
    assert "Running title: " + VALUES["title"] in re.sub(r"<[^>]+>", "", cs.part(path, "word/header1.xml"))


def test_rejecting_a_bound_control_in_an_inserted_table_row_keeps_its_value(tmp_path):
    row = ('<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>'
           "<w:tr><w:tc><w:p>%s</w:p></w:tc></w:tr>"
           '<w:tr><w:trPr><w:ins w:id="40" %s/></w:trPr><w:tc><w:p>%s</w:p></w:tc></w:tr></w:tbl>'
           % (_r("Depot"), WHO, control("title", '<w:ins w:id="41" %s>%s</w:ins>' % (WHO, _r(VALUES["title"])), 430)))
    path = report(tmp_path / "row.docx", after=row)
    srv.resolve_revisions(str(path), "reject", backup=False)
    assert values(path) == VALUES
    assert "<w:trPr><w:ins" not in cs.part(path)


def test_rejecting_another_authors_change_keeps_a_control_inserted_by_someone_else(tmp_path):
    """Rejecting only Second Editor's changes leaves Sample Editor's inserted Title control where it is,
    showing the title: no value is written."""
    shape = dict(last_para_extra='<w:ins w:id="50" %s>%s</w:ins>' % (OTHER, _r(" (draft)"))
                 + inserted_control("title", 440, 51))
    path = report(tmp_path / "other.docx", **shape)
    srv.resolve_revisions(str(path), "reject", author="Second Editor", backup=False)
    assert values(path) == VALUES
    assert "(draft)" not in cs.part(path)
    # Sample Editor's inserted control is still there, still tracked as theirs
    assert shown(path).count(("Title", VALUES["title"])) == 2
    assert cs.part(path).count('<w:customXmlInsRangeStart w:id="5') == 2


def test_a_rejected_edit_to_an_existing_title_control_still_puts_the_title_back(tmp_path):
    """The other side of the rule: a tracked edit TO the existing Title control, which Word writes
    into the Title property as it goes, is rejected with the property put back (3.0.0rc9)."""
    edit = ('<w:del w:id="60" %s><w:r><w:delText>Quarterly</w:delText></w:r></w:del>'
            '<w:ins w:id="61" %s>%s</w:ins>%s' % (WHO, WHO, _r("Annual"), _r(" Crate Review")))
    path = report(tmp_path / "edit.docx")
    doc = cs.part(path).replace(control("title", _r(VALUES["title"]), 401), control("title", edit, 401))
    core = CORE.replace(VALUES["title"], "Annual Crate Review")
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["word/document.xml"] = doc.encode("utf-8")
    parts["docProps/core.xml"] = core.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    assert values(path)["title"] == "Annual Crate Review"
    srv.resolve_revisions(str(path), "reject", backup=False)
    assert values(path) == VALUES
