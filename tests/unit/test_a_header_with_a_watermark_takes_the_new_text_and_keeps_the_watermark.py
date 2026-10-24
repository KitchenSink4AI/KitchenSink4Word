"""set_header_footer on a header whose first paragraph holds both the old text
and Word's watermark shape (how Word itself stores a watermarked header)
replaces the old text, keeps the watermark and says so. It used to keep the
whole paragraph, append the new text as a second paragraph and answer ok with
the old text still there.

Made-up documents only."""

from __future__ import annotations

import zipfile

import corpus_shapes as cs
import family_harness as fh


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, err


HDR_NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
          'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
          'xmlns:w10="urn:schemas-microsoft-com:office:word"')
PICT = ('<w:r><w:pict><v:shape id="PowerPlusWaterMarkObject1" style="position:absolute;width:300pt;height:100pt" '
        'fillcolor="silver"><v:textpath string="DRAFT"/></v:shape></w:pict></w:r>')
SECT = '<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'
CT = [("/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml")]


def _doc(tmp_path, header_paragraphs):
    hdr = '<w:hdr %s>%s</w:hdr>' % (HDR_NS, header_paragraphs)
    return str(cs.build(tmp_path / "wm.docx", cs.p("Body text.") + SECT, sect=False,
                        extra={"word/header1.xml": hdr}, rels=[("rIdH", "header", "header1.xml")], ct=CT))


def _header(path):
    with zipfile.ZipFile(path) as z:
        return z.read("word/header1.xml").decode()


def test_the_old_text_beside_a_watermark_is_replaced_and_the_watermark_stays(tmp_path):
    f = _doc(tmp_path, '<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:t>Old header text</w:t></w:r>%s</w:p>' % PICT)
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header", text="New header text",
                    section=0, ref_type="default")
    assert not err, out
    xml = _header(f)
    assert "Old header text" not in xml
    assert "New header text" in xml
    assert "PowerPlusWaterMarkObject1" in xml
    assert "watermark" in " ".join(str(v) for v in out.values()).lower(), out


def test_other_content_in_the_watermark_paragraph_is_named_not_dropped(tmp_path):
    field = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DATE </w:instrText></w:r>'
             '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>today</w:t></w:r>'
             '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
    f = _doc(tmp_path, '<w:p><w:r><w:t>Old header text</w:t></w:r>%s%s</w:p>' % (field, PICT))
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header", text="New header text",
                    section=0, ref_type="default")
    assert err, out
    assert "field" in str(out).lower(), out
    assert "Old header text" in _header(f)          # nothing changed
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header", text="New header text",
                    section=0, ref_type="default", replace_content=True)
    assert not err, out
    xml = _header(f)
    assert "Old header text" not in xml and "New header text" in xml and "PowerPlusWaterMarkObject1" in xml
