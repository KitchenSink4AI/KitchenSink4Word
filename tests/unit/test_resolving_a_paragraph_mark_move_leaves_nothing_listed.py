"""Accept and reject on tracked paragraph-mark moves (w:rPr/w:moveFrom and
w:rPr/w:moveTo inside w:pPr) resolve them the way Word's Accept All and Reject
All do. The call used to resolve the moved runs, answer "2 resolved", leave
both paragraph-mark revisions listed and, on accept, leave an empty paragraph.

Made-up documents only."""

from __future__ import annotations

import zipfile

from lxml import etree

import corpus_shapes as cs
import family_harness as fh

D = cs.D
W = cs.W

MOVE = ('<w:p><w:pPr><w:rPr><w:moveFrom w:id="3" %s/></w:rPr></w:pPr><w:moveFromRangeStart w:id="1" %s w:name="mv"/>'
        '<w:moveFrom w:id="2" %s><w:r><w:t>Moved paragraph text.</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="1"/></w:p>'
        '<w:p><w:r><w:t>Middle paragraph.</w:t></w:r></w:p>'
        '<w:p><w:pPr><w:rPr><w:moveTo w:id="6" %s/></w:rPr></w:pPr><w:moveToRangeStart w:id="4" %s w:name="mv"/>'
        '<w:moveTo w:id="5" %s><w:r><w:t>Moved paragraph text.</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="4"/></w:p>'
        '<w:p><w:r><w:t>Last paragraph.</w:t></w:r></w:p>') % ((D,) * 6)


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, err


def _paragraphs(path):
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
    return ["".join(t.text or "" for t in p.iter("{%s}t" % W)) for p in root.iter("{%s}p" % W)]


def _resolve(tmp_path, action):
    f = str(cs.build(tmp_path / ("mv_%s.docx" % action), MOVE))
    out, err = call("word_review", "resolve_revisions", file_path=f, action=action)
    assert not err, out
    listed, err = call("word_read", "get_tracked_changes", file_path=f)
    assert not err, listed
    return f, out, listed


def test_accepting_a_paragraph_mark_move_leaves_nothing_listed_and_no_empty_paragraph(tmp_path):
    f, out, listed = _resolve(tmp_path, "accept")
    assert listed["result"] == [], listed
    assert _paragraphs(f) == ["Middle paragraph.", "Moved paragraph text.", "Last paragraph."]
    assert out["revisions_resolved"] == 4, out        # two marks and two runs


def test_rejecting_a_paragraph_mark_move_leaves_nothing_listed_and_keeps_the_breaks(tmp_path):
    f, out, listed = _resolve(tmp_path, "reject")
    assert listed["result"] == [], listed
    assert _paragraphs(f) == ["Moved paragraph text.", "Middle paragraph.", "Last paragraph."]
    assert out["revisions_resolved"] == 4, out


ALT = ('<mc:AlternateContent><mc:Choice Requires="w14"><w:p><w:r><w:t>Choice paragraph.</w:t></w:r></w:p></mc:Choice>'
       '<mc:Fallback><w:p><w:r><w:t>Fallback paragraph.</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent>'
       '<w:p><w:r><w:t>Paragraph after the alternate block.</w:t></w:r></w:p>')


def test_a_paragraph_mark_next_to_an_alternate_block_does_not_pull_a_later_paragraph_over_it(tmp_path):
    """Rejecting the moved-in mark joins the paragraph with the one that follows
    it in the document, which here is inside the alternate block. The emptied
    paragraph goes; the paragraph after the block keeps its place."""
    body = (MOVE.split('<w:p><w:r><w:t>Last paragraph.</w:t></w:r></w:p>')[0] + ALT)
    f = str(cs.build(tmp_path / "mv_alt.docx", body))
    out, err = call("word_review", "resolve_revisions", file_path=f, action="reject")
    assert not err, out
    listed, err = call("word_read", "get_tracked_changes", file_path=f)
    assert listed["result"] == [], listed
    texts = [b["text"] for b in call("word_read", "get_text", file_path=f)[0]["result"]]
    assert texts == ["Moved paragraph text.", "Middle paragraph.", "Choice paragraph.", "Paragraph after the alternate block."], texts
