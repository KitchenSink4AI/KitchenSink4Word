"""set_paragraph_text replaces a paragraph's whole text, or refuses.

It took out the paragraph's runs, links and tracked insertions and wrote the
new text, but anything else stayed, or went without a word. A cover page's
Title line is a Title control, so asking for a new title left the control
showing the old one and added the new text after it ("Quarterly Crate
ReviewAnnual Crate Review"), and the answer said the old text had been
replaced (a made-up report). Text in a simple field, tracked deleted or moved
text, a smart tag, custom XML or an equation stayed beside the new text, and
a text box the paragraph's runs carried was deleted with its text. On a
document open in Word, the paragraph's content controls were deleted with
their text, so a bound Title control went and the Title kept its old value.

Now the op refuses, with nothing changed, whenever the paragraph holds a
content control (empty or not, also one inside a text box) or text it does
not rewrite, says what it holds and names the op that changes it: a content
control with set_content_control or set_form_fields (which write the value it
is bound to as well), tracked text after resolve_revisions, other text with
search_and_replace. Runs, links and tracked insertions are still replaced.

Made-up documents only."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.com import live_ops
from word_mcp.core.errors import WordMcpError
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read
from test_reject_of_an_inserted_bound_control_keeps_its_values import VALUES, _r, report

MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _paragraphs(path):
    return [p["text"] for p in read.get_paragraphs(DocxPackage(path))]


def _refused(path, index, new_text):
    before = path.read_bytes()
    with pytest.raises(WordMcpError) as err:
        srv.set_paragraph_text(str(path), {"paragraph": index}, new_text, backup=False)
    assert path.read_bytes() == before, "a refusal changes nothing"
    return str(err.value)


def test_a_title_control_line_refuses_and_names_the_control_setters(tmp_path):
    msg = _refused(report(tmp_path / "title.docx"), 0, "Annual Crate Review")
    assert "content control 'Title'" in msg and "Quarterly Crate Review" in msg, msg
    assert "set_content_control" in msg and "set_form_fields" in msg, msg


def test_a_line_with_a_control_beside_words_refuses(tmp_path):
    path = report(tmp_path / "subject.docx")
    msg = _refused(path, 1, "About: pallets")
    assert "content control 'Subject'" in msg and "search_and_replace" in msg, msg
    assert _paragraphs(path)[1] == "Subject: " + VALUES["subject"]


def test_an_empty_unbound_control_refuses_too(tmp_path):
    body = ('<w:p>%s<w:sdt><w:sdtPr><w:alias w:val="Depot"/><w:id w:val="7"/><w:text/></w:sdtPr>'
            "<w:sdtContent><w:r><w:t></w:t></w:r></w:sdtContent></w:sdt></w:p>" % _r("Depot: ") + cs.p("Closing line."))
    msg = _refused(cs.build(tmp_path / "empty.docx", body), 0, "Depot: north")
    assert "content control 'Depot'" in msg, msg


def _box(inner):
    return ('<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="width:200pt;height:60pt">'
            "<v:textbox><w:txbxContent>%s</w:txbxContent></v:textbox></v:shape></w:pict></w:r>" % inner)


@pytest.mark.parametrize("inner,what", [
    ('<w:fldSimple w:instr=" PAGE "><w:r><w:t>4</w:t></w:r></w:fldSimple>', "field"),
    ('<w:smartTag w:uri="urn:sample" w:element="place"><w:r><w:t>North Quay</w:t></w:r></w:smartTag>', "smart tag"),
    ('<w:customXml w:uri="urn:sample" w:element="depot"><w:r><w:t>North Quay</w:t></w:r></w:customXml>',
     "custom XML"),
    ('<m:oMath xmlns:m="%s"><m:r><m:t>x+1</m:t></m:r></m:oMath>' % MATH, "equation"),
    (_box("<w:p>%s</w:p>" % _r("Pallets wait at the gate.")), "text box"),
])
def test_text_the_op_does_not_rewrite_refuses(tmp_path, inner, what):
    path = cs.build(tmp_path / "kept.docx", "<w:p>%s%s</w:p>" % (_r("Page "), inner) + cs.p("Closing line."))
    msg = _refused(path, 0, "Page five")
    assert what in msg and "search_and_replace" in msg, msg


def test_a_control_inside_a_text_box_refuses(tmp_path):
    ctl = ('<w:p><w:sdt><w:sdtPr><w:alias w:val="Depot"/><w:id w:val="8"/><w:text/></w:sdtPr><w:sdtContent>%s'
           "</w:sdtContent></w:sdt></w:p>" % _r("North Quay"))
    path = cs.build(tmp_path / "boxctl.docx", "<w:p>%s%s</w:p>" % (_r("Cover "), _box(ctl)) + cs.p("Closing line."))
    assert "content control 'Depot'" in _refused(path, 0, "Cover")


@pytest.mark.parametrize("inner", [
    '<w:del w:id="6" %s><w:r><w:delText>Old words. </w:delText></w:r></w:del>' % cs.D,
    '<w:moveFrom w:id="7" %s><w:r><w:t>Moved words. </w:t></w:r></w:moveFrom>' % cs.D,
    '<w:moveTo w:id="8" %s><w:r><w:t>Moved words. </w:t></w:r></w:moveTo>' % cs.D,
])
def test_tracked_deleted_or_moved_text_refuses_and_names_resolve_revisions(tmp_path, inner):
    path = cs.build(tmp_path / "tracked.docx", "<w:p>%s%s</w:p>" % (inner, _r("The crate count rose.")) + cs.p("End."))
    msg = _refused(path, 0, "The pallet count fell.")
    assert "Track Changes" in msg and "resolve_revisions" in msg, msg


@pytest.mark.parametrize("inner", [
    _r("The crate count rose."),
    '<w:hyperlink w:anchor="top">%s</w:hyperlink>%s' % (_r("The crate"), _r(" count rose.")),
    '<w:ins w:id="5" %s>%s</w:ins>%s' % (cs.D, _r("The crate"), _r(" count rose.")),
    '<w:bookmarkStart w:id="1" w:name="here"/>%s<w:bookmarkEnd w:id="1"/>' % _r("The crate count rose."),
])
def test_runs_links_and_tracked_insertions_are_still_replaced(tmp_path, inner):
    path = cs.build(tmp_path / "plain.docx", "<w:p>%s</w:p>" % inner + cs.p("Closing line."))
    out = srv.set_paragraph_text(str(path), {"paragraph": 0}, "The pallet count fell.", backup=False)
    assert out["replaced_text"] == "The crate count rose."
    assert _paragraphs(path)[0] == "The pallet count fell."


def test_a_control_line_is_set_with_set_content_control(tmp_path):
    """The way the refusal names works: the Title control and the Title property both change."""
    path = report(tmp_path / "set.docx")
    _refused(path, 0, "Annual Crate Review")
    srv.set_content_control(str(path), "Annual Crate Review", index=0, backup=False)
    assert _paragraphs(path)[0] == "Annual Crate Review"
    assert "<dc:title>Annual Crate Review</dc:title>" in cs.part(path, "docProps/core.xml")


# ------------------------------------------------- a document open in Word (the live route)

class _Obj:
    def __init__(self, **kw):
        self.__dict__.update(kw)


class _Control:
    def __init__(self, start, end):
        self.Range = _Obj(Start=start, End=end, Text="Quarterly Crate Review")
        self.Title, self.Tag, self.deleted = "Title", "", False

    def Delete(self, contents=False):
        self.deleted = True


class _LiveRange:
    def __init__(self, start, end, controls):
        self.Start, self.End, self.Text = start, end, "Quarterly Crate Review"
        self.Revisions = _Obj(Count=0)
        self.ContentControls = controls
        self.Fields = []


def test_on_a_document_open_in_word_a_control_line_refuses_and_keeps_the_control(monkeypatch):
    control = _Control(0, 22)
    rng = _LiveRange(0, 22, [control])
    paragraph = _Obj(Range=_Obj(Start=0, End=23))
    doc = _Obj(Range=lambda start, end: rng, TrackRevisions=False)
    written = []
    monkeypatch.setattr(live_ops, "_body_paragraphs", lambda d: [paragraph])
    monkeypatch.setattr(live_ops, "_stale_guard", lambda *a, **k: None)
    monkeypatch.setattr(live_ops, "_assign_text", lambda r, text: written.append(text))
    body = live_ops.replace_paragraph_text_body(0, "Annual Crate Review")
    with pytest.raises(WordMcpError) as err:
        body(_Obj(doc=doc))
    msg = str(err.value)
    assert "content control 'Title'" in msg and "set_content_control" in msg and "set_form_fields" in msg, msg
    assert not control.deleted and not written, "nothing in the open document changes"
