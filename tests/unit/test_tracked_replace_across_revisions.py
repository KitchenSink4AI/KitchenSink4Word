"""A tracked replace whose change crosses existing revisions, links, fields
and Word's mixed runs.

Each piece of the change is marked where it sits: words inside another
author's insertion are marked deleted inside that insertion, plain words in
a plain deletion, and the new words go in one insertion outside both. No run
moves out of its link, field or revision. Text that is part of a tracked
move is refused with the offsets, the author and the kind of revision, and
the file is left as it was.
"""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest

import family_harness as fh
import tracked_docs as td
from word_mcp import server as srv
from word_mcp.core.errors import UnsupportedStructure

ME = "Pat Lee"
OTHER = "Kim Park"
DATE = 'w:date="2026-10-01T10:00:00Z"'


@pytest.fixture(scope="module")
def h():
    return fh.start()


def _replace(f, find, replace):
    return srv.search_and_replace(f, [{"find": find, "replace": replace}],
                                  track=True, author=ME)


def _sha(path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def test_a_change_across_another_authors_insertion_and_plain_text(tmp_path):
    f = td.make(tmp_path / "a.docx",
                td.ins("health", OTHER) + td.run(". The Pilot Model holds."))
    _replace(f, "health. The", "wellbeing; the")
    assert td.marks(f) == [("ins", OTHER, "", "p"), ("del", ME, "health", "ins"),
                           ("del", ME, ". The", "p"), ("ins", ME, "wellbeing; the", "p")]
    assert td.shown(f) == "wellbeing; the Pilot Model holds."
    assert td.accepted(f) == "wellbeing; the Pilot Model holds."
    assert td.rejected(f) == ". The Pilot Model holds."           # every change rejected
    assert td.rejected(f, author=ME) == "health. The Pilot Model holds."  # only mine
    td.healthy(f)


def test_the_unchanged_words_may_sit_in_a_revision(tmp_path):
    f = td.make(tmp_path / "u.docx",
                td.ins("health", OTHER) + td.run(". The Pilot Model addresses this gap."))
    _replace(f, "health. The Pilot Model addresses this gap",
             "health. The Pilot Model closes this gap")
    assert td.marks(f) == [("ins", OTHER, "health", "p"), ("del", ME, "addresses", "p"),
                           ("ins", ME, "closes", "p")]
    td.healthy(f)


def test_a_change_across_a_link_boundary(tmp_path):
    f = td.make(tmp_path / "l.docx",
                td.run("See the ") + '<w:hyperlink w:anchor="_Toc1">'
                + td.run("Pilot Model") + "</w:hyperlink>" + td.run(" review here."))
    _replace(f, "Pilot Model review", "Pilot Framework audit")
    assert td.marks(f) == [("del", ME, "Model", "hyperlink"), ("del", ME, " review", "p"),
                           ("ins", ME, "Framework audit", "p")]
    link = td.paragraph(f).find(f"{{{td.W}}}hyperlink")
    assert "".join(link.itertext()) == "Pilot Model"  # the link keeps its own words
    assert td.accepted(f) == "See the Pilot Framework audit here."
    assert td.rejected(f) == "See the Pilot Model review here."
    td.healthy(f)


def test_an_existing_deletion_inside_the_change_stays_in_place(tmp_path):
    f = td.make(tmp_path / "d.docx",
                td.run("alpha ")
                + f'<w:del w:id="7" w:author="{OTHER}" {DATE}><w:r>'
                  '<w:delText xml:space="preserve">gamma </w:delText></w:r></w:del>'
                + td.run("beta delta."))
    _replace(f, "alpha beta", "one two")
    assert td.marks(f) == [("del", ME, "alpha ", "p"), ("del", OTHER, "gamma ", "p"),
                           ("del", ME, "beta", "p"), ("ins", ME, "one two", "p")]
    assert td.rejected(f) == "alpha gamma beta delta."
    assert td.accepted(f) == "one two delta."
    td.healthy(f)


def test_a_change_across_a_field_result_keeps_the_field_whole(tmp_path):
    fld = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
           '<w:r><w:instrText xml:space="preserve"> REF _Ref1 \\h </w:instrText></w:r>'
           '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
           + td.run("Table 1") + '<w:r><w:fldChar w:fldCharType="end"/></w:r>')
    f = td.make(tmp_path / "f.docx", td.run("See ") + fld + td.run(" below."))
    _replace(f, "1 below", "2 above")
    p = td.paragraph(f)
    kids = [c for c in p if c.tag != f"{{{td.W}}}pPr"]
    end_at = next(i for i, c in enumerate(kids)
                  if c.find(f".//{{{td.W}}}fldChar[@{{{td.W}}}fldCharType='end']") is not None)
    deleted_below = next(i for i, c in enumerate(kids)
                         if c.tag == f"{{{td.W}}}del" and "below" in "".join(c.itertext()))
    assert deleted_below > end_at, "a deleted word moved into the field result"
    assert td.accepted(f) == "See Table 2 above."
    assert td.rejected(f) == "See Table 1 below."
    td.healthy(f)


def test_a_run_holding_a_tab_and_text_can_be_changed(tmp_path):
    f = td.make(tmp_path / "t.docx",
                '<w:r><w:tab/><w:t xml:space="preserve">Results hold here.</w:t></w:r>')
    _replace(f, "Results hold", "Results stand")
    assert td.marks(f) == [("del", ME, "hold", "p"), ("ins", ME, "stand", "p")]
    assert td.shown(f) == "\tResults stand here."
    assert td.rejected(f) == "\tResults hold here."
    td.healthy(f)


def _moved(tmp_path) -> str:
    move_from = (f'<w:moveFromRangeStart w:id="11" w:name="move1" w:author="{OTHER}" {DATE}/>'
                 f'<w:moveFrom w:id="12" w:author="{OTHER}" {DATE}>'
                 + td.run("moved words") + '</w:moveFrom><w:moveFromRangeEnd w:id="11"/>')
    move_to = (f'<w:moveToRangeStart w:id="13" w:name="move1" w:author="{OTHER}" {DATE}/>'
               f'<w:moveTo w:id="14" w:author="{OTHER}" {DATE}>'
               + td.run("moved words") + '</w:moveTo><w:moveToRangeEnd w:id="13"/>')
    return td.make(tmp_path / "m.docx", td.run("Origin ") + move_from,
                   td.run("Keep ") + move_to + td.run(" here."))


def test_a_change_inside_moved_text_is_refused_and_says_where(tmp_path):
    f = _moved(tmp_path)
    before = _sha(f)
    with pytest.raises(UnsupportedStructure) as exc:
        _replace(f, "moved words here", "shifted words here")
    text = str(exc.value)
    assert "move" in text and OTHER in text and "characters 5-16" in text
    assert "paragraph 1" in text
    assert exc.value.details["conflict"] == {"kind": "move", "author": OTHER,
                                             "start": 5, "end": 16}
    assert exc.value.details["change"] == {"start": 5, "end": 10}
    assert _sha(f) == before


def test_the_refusal_reaches_the_caller_with_its_hint(h, tmp_path):
    f = _moved(tmp_path)
    payload, is_error, _ = h.call("word_edit", {"op": "search_and_replace", "args": {
        "file_path": f, "replacements": [{"find": "moved words here",
                                          "replace": "shifted words here"}],
        "track": True, "author": ME}})
    assert is_error
    err = payload["error"]
    assert err["code"] == "UNSUPPORTED_CONTENT"
    assert "resolve_revisions" in err["hint"] and "5-16" in err["hint"]
    assert err["details"]["conflict"]["kind"] == "move"
    assert err["details"]["paragraph_index"] == 1


def test_new_words_inside_a_link_inside_another_authors_insertion_are_refused(tmp_path):
    f = td.make(tmp_path / "n.docx",
                td.run("See ") + f'<w:ins w:id="21" w:author="{OTHER}" {DATE}>'
                '<w:hyperlink w:anchor="_Toc1">' + td.run("Pilot Model page")
                + "</w:hyperlink></w:ins>" + td.run(" now."))
    before = _sha(f)
    with pytest.raises(UnsupportedStructure) as exc:
        _replace(f, "Pilot Model page", "Pilot Framework page")
    assert exc.value.details["change"] == {"start": 10, "end": 15}
    assert exc.value.details["conflict"]["kind"] == "insertion"
    assert "cannot sit inside another" in str(exc.value)
    assert _sha(f) == before
