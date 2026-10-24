"""set_header_footer keeps the watermark and replaces the old text even when the
old text sits in the same run as the watermark, or in the same hyperlink,
content control or custom XML wrapper.

It used to keep a whole run or wrapper when any descendant was a watermark, so
OLD text beside the watermark survived and the call answered ok with both the
old and the new text in the part.

Made-up documents only."""

from __future__ import annotations

import zipfile

import pytest

import corpus_shapes as cs
import family_harness as fh

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
      'xmlns:w10="urn:schemas-microsoft-com:office:word"')
SHAPE = ('<w:pict><v:shape id="PowerPlusWaterMarkObject7" style="position:absolute;width:300pt;height:100pt" '
         'fillcolor="silver"><v:textpath string="DRAFT"/></v:shape></w:pict>')
OLD = '<w:r><w:t>OLD-TEXT</w:t></w:r>'
SHAPES = {
    "same_run": '<w:p><w:r><w:t>OLD-TEXT</w:t>%s</w:r></w:p>' % SHAPE,
    "run_with_text_after": '<w:p><w:r><w:t>OLD-TEXT</w:t>%s<w:t>MORE-OLD</w:t></w:r></w:p>' % SHAPE,
    "hyperlink": '<w:p><w:hyperlink w:anchor="local">%s<w:r>%s</w:r></w:hyperlink></w:p>' % (OLD, SHAPE),
    "hyperlink_same_run": '<w:p><w:hyperlink w:anchor="local"><w:r><w:t>OLD-TEXT</w:t>%s</w:r></w:hyperlink></w:p>' % SHAPE,
    "sdt": '<w:p><w:sdt><w:sdtPr/><w:sdtContent>%s<w:r>%s</w:r></w:sdtContent></w:sdt></w:p>' % (OLD, SHAPE),
    "sdt_same_run": '<w:p><w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>OLD-TEXT</w:t>%s</w:r></w:sdtContent></w:sdt></w:p>' % SHAPE,
    "custom_xml": ('<w:p><w:customXml w:uri="urn:synthetic" w:element="e">%s<w:r>%s</w:r></w:customXml></w:p>'
                   % (OLD, SHAPE)),
    "block_sdt": ('<w:sdt><w:sdtPr/><w:sdtContent><w:p>%s</w:p><w:p><w:r>%s</w:r></w:p></w:sdtContent></w:sdt>'
                  % (OLD, SHAPE)),
}


def _doc(tmp_path, kind, inner):
    ref = "headerReference" if kind == "header" else "footerReference"
    sect = ('<w:sectPr><w:%s w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>' % ref)
    root = "hdr" if kind == "header" else "ftr"
    part = "%s1.xml" % kind
    xml = '<w:%s %s>%s</w:%s>' % (root, NS, inner, root)
    ct = [("/word/" + part, "application/vnd.openxmlformats-officedocument.wordprocessingml.%s+xml" % kind)]
    return str(cs.build(tmp_path / "wm.docx", cs.p("Body text.") + sect, sect=False,
                        extra={"word/" + part: xml}, rels=[("rIdH", kind, part)], ct=ct)), "word/" + part


def _part(path, name):
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode()


@pytest.mark.parametrize("kind", ["header", "footer"])
@pytest.mark.parametrize("shape", sorted(SHAPES))
def test_only_the_watermark_stays_beside_the_new_text(tmp_path, kind, shape):
    f, name = _doc(tmp_path, kind, SHAPES[shape])
    payload, err, _ = fh.start().call("word_structure", {"op": "set_header_footer", "args": {
        "file_path": f, "part": kind, "text": "NEW-TEXT", "section": 0, "ref_type": "default"}})
    assert not err, payload
    xml = _part(f, name)
    assert "OLD-TEXT" not in xml and "MORE-OLD" not in xml, xml
    assert "NEW-TEXT" in xml
    assert "PowerPlusWaterMarkObject7" in xml
    assert payload.get("watermark_kept") is True
    assert "replaced" in payload.get("note", ""), payload


def test_a_field_in_the_same_run_as_the_watermark_is_still_named_not_dropped(tmp_path):
    field = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DATE </w:instrText></w:r>'
             '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>today</w:t></w:r>'
             '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
    inner = '<w:p><w:hyperlink w:anchor="local">%s<w:r><w:t>OLD-TEXT</w:t>%s</w:r></w:hyperlink></w:p>' % (field, SHAPE)
    f, name = _doc(tmp_path, "header", inner)
    args = {"file_path": f, "part": "header", "text": "NEW-TEXT", "section": 0, "ref_type": "default"}
    payload, err, _ = fh.start().call("word_structure", {"op": "set_header_footer", "args": args})
    assert err and "field" in str(payload).lower(), payload
    assert "OLD-TEXT" in _part(f, name)
    payload, err, _ = fh.start().call("word_structure", {"op": "set_header_footer",
                                                          "args": dict(args, replace_content=True)})
    assert not err, payload
    xml = _part(f, name)
    assert "OLD-TEXT" not in xml and "NEW-TEXT" in xml and "PowerPlusWaterMarkObject7" in xml


def test_chapter_headers_replace_the_old_text_in_the_watermarks_run_and_say_so(tmp_path):
    from word_mcp.core.package import DocxPackage
    from word_mcp.ops import chapterheaders as ch

    f, name = _doc(tmp_path, "header", SHAPES["same_run"])
    pkg = DocxPackage(f)
    result = ch.setup_chapter_headers(pkg, level=1, scope=[0])
    pkg.save()
    xml = _part(f, name)
    assert "OLD-TEXT" not in xml, xml
    assert "STYLEREF" in xml and "PowerPlusWaterMarkObject7" in xml
    assert result["replaced_existing_header_content_in"], result
