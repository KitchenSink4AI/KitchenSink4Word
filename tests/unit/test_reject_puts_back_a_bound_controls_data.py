"""Rejecting a tracked change inside a content control bound to the document's
data puts back the data too, as Word's own Reject All does.

When Word tracks an edit inside a bound control (a date, a drop-down list, a
check box, a plain or combo text control, a cover page's Publish Date), it
writes the new value into the data as it goes, and its Reject All writes the
restored text's value back: the date read in the control's format, the list
item's value, the box's state, the text itself. A reject that restored the
text alone left the new value in the data, so Word refilled the control with
the rejected value when it opened the file; the save check then refused the
reject, and with it the reject of every other change in the document.

The shapes below are Word's own (its XML, rebuilt here with made-up values);
every expected value is what Word's Reject All left in the same shape, saved
and reopened in Word: the text, the data, and the control's own copy of the
value (w:fullDate, w:lastValue, w14:checked). A date Word cannot read (names
in another language) is kept as its text with no stored date, as Word keeps
it, and a two-digit year is read as Word reads it (1930 to 2029).

Made-up documents only."""

from __future__ import annotations

import re

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.package import DocxPackage
from word_mcp.ops import forms, read

STORE_ID = "{7D3E1A20-6B4C-4D5E-8F9A-0B1C2D3E4F5A}"
NSX = "urn:sample:crateorder"
INS = '<w:ins w:id="%d" w:author="Sample Editor" w:date="2026-01-05T10:00:00Z">%s</w:ins>'
DEL = '<w:del w:id="%d" w:author="Sample Editor" w:date="2026-01-05T10:00:00Z">%s</w:del>'
BOX = '<w:rPr><w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/></w:rPr>'


def _r(text, rpr=""):
    return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (rpr, text)


def _dr(text, rpr=""):
    return '<w:r>%s<w:delText xml:space="preserve">%s</w:delText></w:r>' % (rpr, text)


def _bind(field):
    return ('<w:dataBinding w:prefixMappings="xmlns:ns0=\'%s\'" w:xpath="/ns0:order[1]/ns0:%s[1]" '
            'w:storeItemID="%s"/>' % (NSX, field, STORE_ID))


def _date(full, fmt, lid, mapped="dateTime"):
    return ('<w:date%s><w:dateFormat w:val="%s"/><w:lid w:val="%s"/>%s<w:calendar w:val="gregorian"/></w:date>'
            % (' w:fullDate="%s"' % full if full else "", fmt, lid,
               '<w:storeMappedDataAs w:val="%s"/>' % mapped if mapped else ""))


def _control(field, kind_xml, content, cid):
    return ('<w:sdt><w:sdtPr><w:alias w:val="%s"/><w:tag w:val="%s"/><w:id w:val="%d"/>%s%s</w:sdtPr>'
            "<w:sdtContent>%s</w:sdtContent></w:sdt>" % (field.capitalize(), field, cid, _bind(field), kind_xml,
                                                         content))


def _doc(path, controls, data, *, extra_paras="", header=None):
    """controls: [(label, control xml)], one paragraph each; data: {field: value} for the data
    part; header: the inner XML of a header paragraph (the section then refers to it)."""
    store = cs.DECL + '<ns0:order xmlns:ns0="%s">%s</ns0:order>' % (
        NSX, "".join("<ns0:%s>%s</ns0:%s>" % (k, v, k) for k, v in data.items()))
    props = (cs.DECL.replace('standalone="yes"', 'standalone="no"') + '<ds:datastoreItem ds:itemID="%s" '
             'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/>'
             "</ds:datastoreItem>" % STORE_ID)
    body = "".join("<w:p>%s%s</w:p>" % (_r(label), ctl) for label, ctl in controls) + extra_paras
    extra = {"customXml/item1.xml": store, "customXml/itemProps1.xml": props,
             "customXml/_rels/item1.xml.rels": cs.STORE_RELS}
    rels = [("rIdC", "customXml", "../customXml/item1.xml")]
    ct = [("/customXml/itemProps1.xml", "application/vnd.openxmlformats-officedocument.customXmlProperties+xml")]
    if header is not None:
        extra["word/header1.xml"] = (cs.DECL + '<w:hdr xmlns:w="%s" xmlns:w14="http://schemas.microsoft.com/'
                                     'office/word/2010/wordml"><w:p>%s</w:p></w:hdr>' % (cs.W, header))
        rels.append(("rIdH", "header", "header1.xml"))
        ct.append(("/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"))
        body += ('<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/>'
                 '<w:pgSz w:w="12240" w:h="15840"/></w:sectPr>')
    return cs.build(path, body, extra=extra, rels=rels, ct=ct, sect=header is None)


def _data(path):
    return dict(re.findall(r"<ns0:(\w+)>([^<]*)</ns0:\1>", cs.part(path, "customXml/item1.xml")))


def _controls(path):
    return {c["tag"]: c for c in forms.list_content_controls(DocxPackage(path))["controls"]}


def _sdt_pr(path, field):
    doc = cs.part(path)
    m = re.search(r'<w:sdtPr>(?:(?!</w:sdtPr>).)*w:val="%s"(?:(?!</w:sdtPr>).)*</w:sdtPr>' % field, doc, re.S)
    return m.group(0)


# Word's own shapes after it tracked an edit (new value in the data and in the control's own copy),
# and what its Reject All left: (kind xml now, content now, data now, text after, data after, sdtPr check after)
CASES = {
    "date": (_date("2032-05-21T00:00:00Z", "dd/MM/yyyy", "en-GB"),
             INS % (1, _r("21/05/2032")) + DEL % (2, _dr("14/03/2031")), "2032-05-21T00:00:00",
             "14/03/2031", "2031-03-14T00:00:00", 'w:fullDate="2031-03-14T00:00:00Z"'),
    "date_mapped_as_date": (_date("2032-05-21T00:00:00Z", "dd/MM/yyyy", "en-GB", "date"),
                            INS % (1, _r("21/05/2032")) + DEL % (2, _dr("14/03/2031")), "2032-05-21",
                            "14/03/2031", "2031-03-14", 'w:fullDate="2031-03-14T00:00:00Z"'),
    "date_mapped_as_text": (_date("2032-05-21T00:00:00Z", "dd/MM/yyyy", "en-GB", "text"),
                            INS % (1, _r("21/05/2032")) + DEL % (2, _dr("14/03/2031")), "21/05/2032",
                            "14/03/2031", "14/03/2031", 'w:fullDate="2031-03-14T00:00:00Z"'),
    "date_mapping_not_given": (_date("2032-05-21T00:00:00Z", "dd/MM/yyyy", "en-GB", None),
                               INS % (1, _r("21/05/2032")) + DEL % (2, _dr("14/03/2031")), "2032-05-21T00:00:00",
                               "14/03/2031", "2031-03-14T00:00:00", 'w:fullDate="2031-03-14T00:00:00Z"'),
    "date_month_names": (_date("2032-05-21T00:00:00Z", "d MMMM yyyy", "en-GB"),
                         INS % (1, _r("21 May 2032")) + DEL % (2, _dr("14 March 2031")), "2032-05-21T00:00:00",
                         "14 March 2031", "2031-03-14T00:00:00", 'w:fullDate="2031-03-14T00:00:00Z"'),
    "date_weekday_names": (_date("2032-05-21T00:00:00Z", "dddd, MMMM d, yyyy", "en-US"),
                           INS % (1, _r("Friday, May 21, 2032")) + DEL % (2, _dr("Friday, March 14, 2031")),
                           "2032-05-21T00:00:00", "Friday, March 14, 2031", "2031-03-14T00:00:00",
                           'w:fullDate="2031-03-14T00:00:00Z"'),
    "date_two_digit_year": (_date("1932-05-21T00:00:00Z", "d-MMM-yy", "en-US"),
                            INS % (1, _r("21-May-32")) + DEL % (2, _dr("14-Mar-31")), "1932-05-21T00:00:00",
                            "14-Mar-31", "1931-03-14T00:00:00", 'w:fullDate="1931-03-14T00:00:00Z"'),
    "date_names_in_german": (_date(None, "d. MMMM yyyy", "de-DE"),
                             INS % (1, _r("21. Mai 2032")) + DEL % (2, _dr("14. März 2031")), "21. Mai 2032",
                             "14. März 2031", "14. März 2031", None),
    "dropdown": ('<w:dropDownList w:lastValue="S"><w:listItem w:displayText="Small" w:value="S"/>'
                 '<w:listItem w:displayText="Medium" w:value="M"/><w:listItem w:displayText="Large" w:value="L"/>'
                 "</w:dropDownList>", DEL % (1, _dr("Large")) + INS % (2, _r("Small")), "S",
                 "Large", "L", 'w:lastValue="L"'),
    "checkbox": ('<w14:checkbox><w14:checked w14:val="1"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/>'
                 '<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>',
                 INS % (1, _r("☒", BOX)) + DEL % (2, _dr("☐", BOX)), "true",
                 "☐", "false", 'w14:checked w14:val="0"'),
    "checkbox_own_glyphs": ('<w14:checkbox><w14:checked w14:val="1"/><w14:checkedState w14:val="2713" '
                            'w14:font="Segoe UI Symbol"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/>'
                            "</w14:checkbox>", INS % (1, _r("✓")) + DEL % (2, _dr("☐", BOX)), "true",
                            "☐", "false", 'w14:checked w14:val="0"'),
    "plain": ("<w:text/>", INS % (1, _r("Harbour Freight")) + DEL % (2, _dr("Marlow Crates Limited")),
              "Harbour Freight", "Marlow Crates Limited", "Marlow Crates Limited", None),
    "plain_one_word": ("<w:text/>", _r("Marlow Crates ") + DEL % (1, _dr("Limited")) + INS % (2, _r("Holdings")),
                       "Marlow Crates Holdings", "Marlow Crates Limited", "Marlow Crates Limited", None),
    "combo": ('<w:comboBox w:lastValue="Two day"><w:listItem w:displayText="Express" w:value="Express"/>'
              '<w:listItem w:displayText="Two day" w:value="Two day"/></w:comboBox>',
              INS % (1, _r("Two day")) + DEL % (2, _dr("Express")), "Two day",
              "Express", "Express", 'w:lastValue="Express"'),
}


@pytest.mark.parametrize("case", sorted(CASES))
def test_reject_puts_back_the_text_and_the_data_as_word_does(tmp_path, case):
    kind_xml, content, now, text, data, pr_after = CASES[case]
    path = _doc(tmp_path / f"{case}.docx", [("Field: ", _control("field", kind_xml, content, 301))],
                {"field": now}, extra_paras=cs.p("Pallets leave from the north dock."))
    out = srv.resolve_revisions(str(path), "reject", backup=False)
    assert out["revisions_resolved"] == 2 and "left_tracked" not in out
    assert _data(path)["field"] == data
    shown = _controls(path)["field"]["value"]
    # list_elements reports a check box's value as its checked state
    assert shown == (False if case.startswith("checkbox") else text)
    if case.startswith("checkbox"):
        assert text in read.get_paragraphs(DocxPackage(path))[0]["text"]
    if pr_after:
        assert pr_after in _sdt_pr(path, "field")
    elif case == "date_names_in_german":
        assert "w:fullDate" not in _sdt_pr(path, "field")
    assert read.get_tracked_changes(DocxPackage(path)) == []


def test_accept_keeps_the_new_value_in_text_and_data(tmp_path):
    kind_xml, content, now, *_ = CASES["date"]
    path = _doc(tmp_path / "a.docx", [("Due: ", _control("due", kind_xml, content, 302))], {"due": now})
    srv.resolve_revisions(str(path), "accept", backup=False)
    assert _data(path)["due"] == "2032-05-21T00:00:00"
    assert _controls(path)["due"]["value"] == "21/05/2032"


def test_one_bound_change_no_longer_blocks_the_others(tmp_path):
    kind_xml, content, now, *_ = CASES["date"]
    para = ('<w:p><w:r><w:t xml:space="preserve">Pallets leave from the </w:t></w:r>%s%s'
            '<w:r><w:t xml:space="preserve"> dock.</w:t></w:r></w:p>'
            % (DEL % (7, _dr("north")), INS % (8, _r("south"))))
    path = _doc(tmp_path / "m.docx", [("Due: ", _control("due", kind_xml, content, 303))], {"due": now},
                extra_paras=para)
    out = srv.resolve_revisions(str(path), "reject", backup=False)
    assert out["revisions_resolved"] == 4
    assert _data(path)["due"] == "2031-03-14T00:00:00"
    texts = [p["text"] for p in read.get_paragraphs(DocxPackage(path))]
    assert texts == ["Due: 14/03/2031", "Pallets leave from the north dock."]


def test_reject_by_one_author_puts_back_only_their_change(tmp_path):
    kind_xml, content, now, *_ = CASES["dropdown"]
    other = ('<w:p><w:r><w:t xml:space="preserve">Ships from the </w:t></w:r>'
             '<w:del w:id="7" w:author="Sample Proofreader" w:date="2026-01-06T10:00:00Z">%s</w:del>'
             '<w:ins w:id="8" w:author="Sample Proofreader" w:date="2026-01-06T10:00:00Z">%s</w:ins></w:p>'
             % (_dr("north"), _r("south")))
    path = _doc(tmp_path / "by.docx", [("Size: ", _control("size", kind_xml, content, 304))], {"size": now},
                extra_paras=other)
    srv.resolve_revisions(str(path), "reject", author="Sample Proofreader", backup=False)
    assert _data(path)["size"] == "S" and _controls(path)["size"]["value"] == "Small"
    srv.resolve_revisions(str(path), "reject", author="Sample Editor", backup=False)
    assert _data(path)["size"] == "L" and _controls(path)["size"]["value"] == "Large"
    assert read.get_tracked_changes(DocxPackage(path)) == []


def test_a_bound_control_in_a_header_is_put_back_too(tmp_path):
    kind_xml, content, now, *_ = CASES["plain"]
    path = _doc(tmp_path / "h.docx", [], {"client": now}, extra_paras=cs.p("Body line."),
                header=_r("Client: ") + _control("client", kind_xml, content, 305))
    out = srv.resolve_revisions(str(path), "reject", backup=False)
    assert out["revisions_resolved"] == 2
    assert _data(path)["client"] == "Marlow Crates Limited"
    assert "Marlow Crates Limited" in cs.part(path, "word/header1.xml")


def test_a_change_whose_value_cannot_be_told_is_left_and_said_so(tmp_path):
    # made-up: the list text the reject would restore is no item of the list
    kind_xml = ('<w:dropDownList w:lastValue="S"><w:listItem w:displayText="Small" w:value="S"/>'
                '<w:listItem w:displayText="Large" w:value="L"/></w:dropDownList>')
    content = DEL % (1, _dr("Huge")) + INS % (2, _r("Small"))
    para = ('<w:p><w:r><w:t xml:space="preserve">Pallets leave from the </w:t></w:r>%s%s</w:p>'
            % (DEL % (7, _dr("north")), INS % (8, _r("south"))))
    path = _doc(tmp_path / "left.docx", [("Size: ", _control("size", kind_xml, content, 306))], {"size": "S"},
                extra_paras=para)
    out = srv.resolve_revisions(str(path), "reject", backup=False)
    assert out["revisions_resolved"] == 2
    [left] = out["left_tracked"]
    assert left["control"] == "Size" and left["paragraph"] == 0
    assert out["note"].count(".") == 1 and "'Size'" in out["note"] and "paragraph 0" in out["note"]
    assert _data(path)["size"] == "S"
    assert [r["type"] for r in read.get_tracked_changes(DocxPackage(path))] == ["deletion", "insertion"]
    assert read.get_paragraphs(DocxPackage(path))[1]["text"] == "Pallets leave from the north"
