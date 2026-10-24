"""A source list whose item lost its relationships part is still found.

A LibreOffice round trip keeps customXml/item1.xml (the b:Sources list) and
its properties part but drops customXml/_rels/item1.xml.rels. Word still
lists the sources; list_elements sources found none, and adding a source
would have started a second list.

Made-up document only."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import bibliography

BIB = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<b:Sources xmlns:b="http://schemas.openxmlformats.org/'
       'officeDocument/2006/bibliography" xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" '
       'SelectedStyle="APASixthEditionOfficeOnline.xsl" StyleName="APA" Version="6"><b:Source><b:Tag>Sam21</b:Tag>'
       '<b:SourceType>Book</b:SourceType><b:Guid>{11111111-2222-3333-4444-555555555555}</b:Guid><b:Author><b:Author>'
       '<b:NameList><b:Person><b:Last>Example</b:Last><b:First>Alex</b:First></b:Person></b:NameList></b:Author>'
       '</b:Author><b:Title>A Made-Up Handbook</b:Title><b:Year>2021</b:Year><b:Publisher>Sample Press</b:Publisher>'
       '</b:Source></b:Sources>')
PROPS = ('<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="{AAAAAAAA-BBBB-CCCC-'
         'DDDD-EEEEEEEEEEEE}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs>'
         '<ds:schemaRef ds:uri="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"/></ds:schemaRefs>'
         '</ds:datastoreItem>')


def test_the_source_list_is_found_without_the_item_relationships(tmp_path):
    path = cs.build(tmp_path / "sources.docx", cs.p("A document whose source list survived another editor."),
                    extra={"customXml/item1.xml": BIB, "customXml/itemProps1.xml": PROPS},
                    rels=[("rIdC", "customXml", "../customXml/item1.xml")],
                    ct=[("/customXml/itemProps1.xml",
                         "application/vnd.openxmlformats-officedocument.customXmlProperties+xml")])
    assert bibliography._find_store(DocxPackage(path)) == "customXml/item1.xml"
