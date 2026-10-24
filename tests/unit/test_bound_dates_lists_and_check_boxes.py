"""An edit inside a bound date, drop-down or check box control is refused with
the reason, and the form setters write the control's data.

Word fills a control bound to the document's data (a custom XML part) from
that data each time it opens the file. A replace inside a bound date picker or
drop-down list answered ok while the data kept the old value (measured in Word
on made-up files): untracked, Word showed the old value again; tracked, Word
put the old value back beside the new words. The save check that already
refused such changes in bound text controls now covers dates, drop-down lists
and check boxes, comparing the text with what Word shows from the data (a date
in the control's own format, the list item the data names, the box the data
ticks). set_form_fields now writes the data as set_content_control does, so
the setters stay the way to change a bound control.

Made-up documents only."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.errors import WordMcpError
from word_mcp.core.package import DocxPackage
from word_mcp.ops import forms, read

STORE_ID = "{5B2E7A10-3C4D-4E6F-9A8B-1C2D3E4F5A6B}"
STORE = (cs.DECL + '<order xmlns="urn:sample:order"><client>Marlow Crates Limited</client>'
         '<due>2031-03-14T00:00:00</due><size>L</size><paid>false</paid></order>')
PROPS = (cs.DECL.replace('standalone="yes"', 'standalone="no"') + '<ds:datastoreItem ds:itemID="%s" '
         'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/>'
         '</ds:datastoreItem>' % STORE_ID)
PARTS = dict(
    extra={"customXml/item1.xml": STORE, "customXml/itemProps1.xml": PROPS,
           "customXml/_rels/item1.xml.rels": cs.STORE_RELS},
    rels=[("rIdC", "customXml", "../customXml/item1.xml")],
    ct=[("/customXml/itemProps1.xml", "application/vnd.openxmlformats-officedocument.customXmlProperties+xml")])


def _bind(field):
    return ('<w:dataBinding w:prefixMappings="xmlns:ns0=\'urn:sample:order\'" '
            'w:xpath="/ns0:order[1]/ns0:%s[1]" w:storeItemID="%s"/>' % (field, STORE_ID))


DATE = ('<w:tag w:val="due"/><w:id w:val="1301"/>' + _bind("due") + '<w:date w:fullDate="2031-03-14T00:00:00Z">'
        '<w:dateFormat w:val="dd/MM/yyyy"/><w:lid w:val="en-GB"/><w:storeMappedDataAs w:val="dateTime"/>'
        '<w:calendar w:val="gregorian"/></w:date>', "14/03/2031")
DROP = ('<w:tag w:val="size"/><w:id w:val="1302"/>' + _bind("size") + '<w:dropDownList><w:listItem '
        'w:displayText="Small" w:value="S"/><w:listItem w:displayText="Large" w:value="L"/></w:dropDownList>', "Large")
CHECK = ('<w:tag w:val="paid"/><w:id w:val="1303"/>' + _bind("paid") + '<w14:checkbox><w14:checked w14:val="0"/>'
         '<w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" '
         'w14:font="MS Gothic"/></w14:checkbox>', "☐")
PLAIN = ('<w:tag w:val="client"/><w:id w:val="1304"/>' + _bind("client") + "<w:text/>", "Marlow Crates Limited")
KINDS = {"date": DATE, "dropdown": DROP, "checkbox": CHECK, "plain": PLAIN}


def _doc(tmp_path, kind, *, content=None):
    pr, text = KINDS[kind]
    inner = content or '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text
    body = ('<w:p><w:r><w:t xml:space="preserve">Order for </w:t></w:r><w:sdt><w:sdtPr>%s</w:sdtPr>'
            '<w:sdtContent>%s</w:sdtContent></w:sdt><w:r><w:t xml:space="preserve"> this week.</w:t></w:r></w:p>'
            % (pr, inner)) + cs.p("Closing line.")
    return cs.build(tmp_path / f"{kind}.docx", body, **PARTS)


def _data(path):
    return cs.part(path, "customXml/item1.xml")


@pytest.mark.parametrize("track", [False, True], ids=["untracked", "tracked"])
@pytest.mark.parametrize("kind,find,new", [("date", "2031", "2032"), ("dropdown", "Large", "Small"),
                                          ("checkbox", "☐", "☒")])
def test_a_replace_inside_a_bound_date_list_or_box_is_refused(tmp_path, kind, find, new, track):
    path = _doc(tmp_path, kind)
    before = path.read_bytes()
    with pytest.raises(WordMcpError, match="bound to the document's data") as err:
        srv.search_and_replace(str(path), [{"find": find, "replace": new}], track=track,
                               author="Sample Proofreader", backup=False)
    assert "set_content_control" in str(err.value)
    assert path.read_bytes() == before


def test_the_refusal_says_what_word_would_show(tmp_path):
    path = _doc(tmp_path, "date")
    with pytest.raises(WordMcpError, match="'14/03/2031'"):
        srv.search_and_replace(str(path), [{"find": "2031", "replace": "2032"}], backup=False)


@pytest.mark.parametrize("fmt,lid,shown,said", [
    ("d MMMM yyyy", "en-GB", "14 March 2031", "Word would show '14 March 2031' from it"),
    ("dddd, MMMM d, yyyy", "en-US", "Friday, March 14, 2031", "Word would show 'Friday, March 14, 2031' from it"),
    ("d. MMMM yyyy", "de-DE", "14. März 2031", "Word would show the date 2031-03-14 from it"),
])
def test_a_month_name_dates_refusal_says_what_word_shows(tmp_path, fmt, lid, shown, said):
    # Word writes month and day names in the control's language; English ones are written
    # here as Word writes them, and for another language the refusal names the date itself
    pr = DATE[0].replace('w:val="dd/MM/yyyy"', 'w:val="%s"' % fmt).replace('w:val="en-GB"', 'w:val="%s"' % lid)
    KINDS["named_date"] = (pr, shown)
    try:
        path = _doc(tmp_path, "named_date")
        with pytest.raises(WordMcpError) as err:
            srv.search_and_replace(str(path), [{"find": "2031", "replace": "2032"}], backup=False)
    finally:
        del KINDS["named_date"]
    assert said in str(err.value) and "2031-03-14T00:00:00" not in str(err.value)


def test_a_replace_outside_a_bound_date_still_works(tmp_path):
    path = _doc(tmp_path, "date")
    srv.search_and_replace(str(path), [{"find": "this week", "replace": "next week"}], track=True,
                           author="Sample Proofreader", backup=False)
    assert "next week." in read.get_paragraphs(DocxPackage(path))[0]["text"]
    assert "<due>2031-03-14T00:00:00</due>" in _data(path)


@pytest.mark.parametrize("kind,value,stored", [
    ("date", "02/04/2032", "<due>2032-04-02T00:00:00Z</due>"),
    ("dropdown", "Small", "<size>S</size>"),
    ("checkbox", True, "<paid>true</paid>"),
    ("plain", "Harbour Freight", "<client>Harbour Freight</client>"),
])
def test_set_form_fields_writes_the_bound_data(tmp_path, kind, value, stored):
    path = _doc(tmp_path, kind)
    tag = KINDS[kind][0].split('"')[1]
    out = srv.set_form_fields(str(path), {tag: value}, backup=False)
    assert out["bound_data_updated"] == [tag]
    assert stored in _data(path)


@pytest.mark.parametrize("kind,value,stored", [
    ("date", "2032-04-02", "<due>2032-04-02T00:00:00Z</due>"),
    ("dropdown", "Small", "<size>S</size>"),
    ("checkbox", True, "<paid>true</paid>"),
])
def test_set_content_control_still_writes_the_bound_data(tmp_path, kind, value, stored):
    path = _doc(tmp_path, kind)
    tag = KINDS[kind][0].split('"')[1]
    out = srv.set_content_control(str(path), value, tag=tag, backup=False)
    assert out.get("bound_data_updated") is True
    assert stored in _data(path)


def test_rejecting_a_change_that_gives_back_the_datas_value_is_not_refused(tmp_path):
    # the shape an earlier version wrote: the old year deleted inside the control
    content = ('<w:r><w:t xml:space="preserve">14/03/</w:t></w:r><w:del w:id="9" %s><w:r><w:delText>2031'
               '</w:delText></w:r></w:del>' % cs.D)
    path = _doc(tmp_path, "date", content=content)
    srv.resolve_revisions(str(path), "reject", backup=False)
    assert [c["value"] for c in forms.list_content_controls(DocxPackage(path))["controls"]] == ["14/03/2031"]
