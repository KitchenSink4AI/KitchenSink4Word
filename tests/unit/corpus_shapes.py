"""Small made-up documents in shapes that were once misread.

Each builder writes a minimal .docx from text invented here (no real document
is copied): the body XML is given, the package around it is the smallest one
Word opens (content types, the main part, styles and settings unless left
out, and any extra parts with their relationships).
"""

from __future__ import annotations

import zipfile
from pathlib import Path

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WS = "http://purl.oclc.org/ooxml/wordprocessingml/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RS = "http://purl.oclc.org/ooxml/officeDocument/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
REL = R
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
CT_MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
#: author and date for made-up tracked changes
D = 'w:author="Sample Editor" w:date="2026-01-05T10:00:00Z"'
SECT = ('<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" '
        'w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>')
STYLES = (
    '<w:styles xmlns:w="%s"><w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1">'
    '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/>'
    '</w:pPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/>'
    '<w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style></w:styles>')


def p(text: str) -> str:
    return '<w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>' % text


def build(path: Path | str, body: str, *, ns: str = W, rns: str = R, settings: str | None = "",
          extra: dict | None = None, rels: list | None = None, ct: list | None = None,
          with_rels: bool = True, with_styles: bool = True, sect: bool = True) -> Path:
    """extra: {part: xml}; rels: [(Id, type suffix or full type, Target)];
    ct: [(PartName, ContentType)] overrides added to the content types."""
    path = Path(path)
    rel_base = REL if rns == R else "http://purl.oclc.org/ooxml/officeDocument/relationships"
    doc = (DECL + '<w:document xmlns:w="%s" xmlns:r="%s" xmlns:mc="%s" '
           'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14">'
           '<w:body>%s%s</w:body></w:document>' % (ns, rns, MC, body, SECT if sect else ""))
    parts = {"word/document.xml": doc}
    over = [("/word/document.xml", CT_MAIN)]
    rl = list(rels or [])
    if with_styles:
        parts["word/styles.xml"] = STYLES % ns
        over.append(("/word/styles.xml",
                     "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"))
        rl.append(("rIdS", rel_base + "/styles", "styles.xml"))
    if settings is not None:
        parts["word/settings.xml"] = '<w:settings xmlns:w="%s">%s</w:settings>' % (ns, settings)
        over.append(("/word/settings.xml",
                     "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"))
        rl.append(("rIdT", rel_base + "/settings", "settings.xml"))
    parts.update(extra or {})
    over += list(ct or [])
    types = (DECL + '<Types xmlns="%s"><Default Extension="rels" ContentType="application/'
             'vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" '
             'ContentType="application/xml"/>%s</Types>'
             % (CT_NS, "".join('<Override PartName="%s" ContentType="%s"/>' % o for o in over)))
    root_rels = (DECL + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/officeDocument" '
                 'Target="word/document.xml"/></Relationships>' % (PKG_REL, rel_base))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", types)
        z.writestr("_rels/.rels", root_rels)
        for name, xml in parts.items():
            z.writestr(name, xml)
        if with_rels and rl:
            z.writestr("word/_rels/document.xml.rels", DECL + '<Relationships xmlns="%s">%s</Relationships>' % (
                PKG_REL, "".join('<Relationship Id="%s" Type="%s" Target="%s"/>'
                                 % (i, t if "/" in t else REL + "/" + t, g) for i, t, g in rl)))
    return path


def part(path: Path | str, name: str = "word/document.xml") -> str:
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode("utf-8")


# ------------------------------------------------------------------ shapes

#: a sentence moved from paragraph 0 to the end of paragraph 1, tracked
MOVE_BODY = (
    '<w:p><w:moveFromRangeStart w:id="1" %s w:name="move1"/><w:moveFrom w:id="2" %s><w:r>'
    '<w:t xml:space="preserve">Moved sentence about the alpha crate. </w:t></w:r></w:moveFrom>'
    '<w:moveFromRangeEnd w:id="1"/><w:r><w:t xml:space="preserve">Staying sentence bravo.</w:t></w:r></w:p>'
    '<w:p><w:r><w:t xml:space="preserve">Second paragraph charlie. </w:t></w:r>'
    '<w:moveToRangeStart w:id="3" %s w:name="move1"/><w:moveTo w:id="4" %s><w:r>'
    '<w:t xml:space="preserve">Moved sentence about the alpha crate.</w:t></w:r></w:moveTo>'
    '<w:moveToRangeEnd w:id="3"/></w:p>') % (D, D, D, D)

#: a content control around "Marlow Crates Limited", optionally plain-text and bound
STORE_ID = "{0A1B2C3D-4E5F-4A6B-8C7D-9E0F1A2B3C4D}"
STORE = (DECL + '<order xmlns="urn:sample:order"><client>Marlow Crates Limited</client></order>')
STORE_PROPS = (DECL.replace('standalone="yes"', 'standalone="no"') + '<ds:datastoreItem ds:itemID="%s" '
               'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">'
               '<ds:schemaRefs/></ds:datastoreItem>' % STORE_ID)
STORE_RELS = (DECL + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="http://schemas.'
              'openxmlformats.org/officeDocument/2006/relationships/customXmlProps" '
              'Target="itemProps1.xml"/></Relationships>' % PKG_REL)
BINDING = ('<w:dataBinding w:prefixMappings="xmlns:ns0=\'urn:sample:order\'" '
           'w:xpath="/ns0:order[1]/ns0:client[1]" w:storeItemID="%s"/>' % STORE_ID)
STORE_PARTS = dict(
    extra={"customXml/item1.xml": STORE, "customXml/itemProps1.xml": STORE_PROPS,
           "customXml/_rels/item1.xml.rels": STORE_RELS},
    rels=[("rIdC", "customXml", "../customXml/item1.xml")],
    ct=[("/customXml/itemProps1.xml",
         "application/vnd.openxmlformats-officedocument.customXmlProperties+xml")])


def control_body(*, plain: bool, bound: bool, inner: str = '<w:r><w:t>Marlow Crates Limited</w:t></w:r>') -> str:
    pr = '<w:sdtPr><w:alias w:val="Client"/><w:id w:val="1101"/>%s%s</w:sdtPr>' % (
        BINDING if bound else "", "<w:text/>" if plain else "")
    return ('<w:p><w:r><w:t xml:space="preserve">Client: </w:t></w:r><w:sdt>%s<w:sdtContent>%s'
            '</w:sdtContent></w:sdt><w:r><w:t xml:space="preserve"> ordered more pallets.</w:t></w:r></w:p>'
            % (pr, inner)) + p("Closing line.")


def control_doc(path: Path | str, *, plain: bool, bound: bool, **kw) -> Path:
    return build(path, control_body(plain=plain, bound=bound, **kw), **(STORE_PARTS if bound else {}))
