"""retrack_changes: edits made with Track Changes off, marked as tracked
changes against an earlier copy, in place, with existing revisions kept.

The typical case: a publisher wants every change since the submitted
manuscript tracked, and the author edited with Track Changes off. Accepting
every change must give the current text; rejecting every change must give
the baseline's; the revisions already in the file must come out as they
went in.
"""

from __future__ import annotations

import hashlib
import shutil
import struct
import zlib
from pathlib import Path

import pytest

import family_harness as fh
import tracked_docs as td
from word_mcp import server as srv
from word_mcp.core.errors import DocumentNotFound, WordMcpError
from word_mcp.core.package import DocxPackage, qn
from word_mcp.ops import _runmap
from word_mcp.ops.retrack import RetrackRefused

ME = "Pat Lee"
OTHER = "Kim Park"
R = td.run


def _texts(path) -> list[str]:
    return [_runmap.build_map(p)[0] for p in DocxPackage(str(path)).body().iter(qn("w:p"))]


def _resolved(path, action: str) -> list[str]:
    copy = Path(str(path) + f".{action}.docx")
    shutil.copyfile(path, copy)
    srv.resolve_revisions(str(copy), action, backup=False)
    return _texts(copy)


def _pair(tmp_path, base: list[str], cur: list[str]) -> tuple[str, str]:
    b = td.make(tmp_path / "submitted.docx", *base)
    c = td.make(tmp_path / "revised.docx", *cur)
    return b, c


def _sha(path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _round_trip(b, c, *, base_reject=None):
    """Accept all = the current text before the call; reject all = the
    baseline's reject view."""
    return _resolved(c, "accept"), _resolved(c, "reject"), base_reject or _resolved(b, "reject")


@pytest.fixture
def check():
    def run(b, c, **kw):
        accepted_before = _resolved(c, "accept")
        out = srv.retrack_changes(c, b, author=ME, backup=False, **kw)
        assert _resolved(c, "accept") == accepted_before
        assert _resolved(c, "reject") == _resolved(b, "reject")
        td.healthy(c)
        return out
    return run


def test_a_changed_word_is_one_deletion_and_one_insertion(tmp_path, check):
    b, c = _pair(tmp_path, [R("The model predicts the outcome.")],
                 [R("The model forecasts the outcome.")])
    out = check(b, c)
    assert td.marks(c) == [("del", ME, "predicts", "p"), ("ins", ME, "forecasts", "p")]
    assert out["changes"] == [{"where": 'paragraph 0, right after "The model "',
                               "deleted": "predicts", "inserted": "forecasts"}]
    assert out["marked"] == {"changes": 1, "paragraphs": 1}
    assert out["tracked_as"] == ME and out["author_source"] == "explicit"
    assert out["summary"].startswith("Marked 1 change in 1 paragraph as tracked changes, "
                                     "signed Pat Lee.")


def test_a_sentence_added_inside_a_paragraph_is_one_insertion(tmp_path, check):
    b, c = _pair(tmp_path, [R("The sample is small, a limit addressed later. Future work.")],
                 [R("The sample is small, a limit addressed later. The model applies to every "
                    "case. Future work.")])
    check(b, c)
    assert td.marks(c) == [("ins", ME, "The model applies to every case. ", "p")]


def test_a_cut_is_one_deletion_with_the_baselines_formatting(tmp_path, check):
    b, c = _pair(tmp_path, [R("We thank ") + R("the editor and ", "<w:rPr><w:i/></w:rPr>")
                            + R("the funders.")],
                 [R("We thank the funders.")])
    check(b, c)
    dele = DocxPackage(c).body().find(f".//{qn('w:del')}")
    assert dele is not None and dele.find(f".//{qn('w:i')}") is not None


def test_whole_paragraphs_added_and_removed(tmp_path, check):
    b, c = _pair(tmp_path, [R("Intro."), R("Old point."), R("Close.")],
                 [R("Intro."), R("New point one."), R("New point two."), R("Close.")])
    check(b, c)
    assert _texts(c)[:3] == ["Intro.", "", "New point one."] or "Old point." not in _texts(c)


@pytest.mark.parametrize("base,cur", [
    (["A", "B"], ["A", "B", "Added at the end."]),
    (["A", "B", "Removed at the end."], ["A", "B"]),
    (["A", "Removed in the middle.", "B"], ["A", "B"]),
    (["A", "B"], ["A", "Added in the middle.", "B"]),
    (["First half. Second half."], ["First half.", "Second half."]),
    (["First half.", "Second half."], ["First half. Second half."]),
    (["Only paragraph."], ["Lead-in.", "Only paragraph."]),
], ids=["add-last", "remove-last", "remove-middle", "add-middle", "split", "merge", "add-first"])
def test_paragraph_breaks(tmp_path, check, base, cur):
    b, c = _pair(tmp_path, [R(t) for t in base], [R(t) for t in cur])
    check(b, c)
    assert _resolved(c, "reject") == base
    assert _resolved(c, "accept") == cur


def test_existing_revisions_stay_exactly_as_they_were(tmp_path, check):
    b = td.make(tmp_path / "submitted.docx",
                R("The ") + td.ins("big ", OTHER, 901) + R("cat sat on the mat."))
    c = td.make(tmp_path / "revised.docx",
                R("The ") + td.ins("big ", OTHER, 901) + R("dog sat on the mat."))
    before = [el for el in DocxPackage(c).body().iter(qn("w:ins"))]
    record = [(e.get(qn("w:id")), e.get(qn("w:author")), e.get(qn("w:date"))) for e in before]
    out = check(b, c)
    after = [e for e in DocxPackage(c).body().iter(qn("w:ins"))
             if e.get(qn("w:author")) == OTHER]
    assert [(e.get(qn("w:id")), e.get(qn("w:author")), e.get(qn("w:date")))
            for e in after] == record
    assert td.marks(c) == [("ins", OTHER, "big ", "p"), ("del", ME, "cat", "p"),
                           ("ins", ME, "dog", "p")]
    assert out["existing_revisions_kept"] == 1


def test_the_authors_own_later_tracked_changes_are_kept_and_not_marked_again(tmp_path, check):
    # Edited with Track Changes off ("cat" -> "dog"), then on (deleted "on the mat").
    b = td.make(tmp_path / "submitted.docx", R("The cat sat on the mat."))
    c = td.make(tmp_path / "revised.docx",
                R("The dog sat")
                + f'<w:del w:id="950" w:author="{ME}" w:date="2026-10-02T10:00:00Z">'
                  '<w:r><w:delText xml:space="preserve"> on the mat</w:delText></w:r></w:del>'
                + R("."))
    out = check(b, c)
    assert out["marked"]["changes"] == 1
    assert [m for m in td.marks(c) if m[0] == "ins"] == [("ins", ME, "dog", "p")]


def test_a_baseline_revision_accepted_since_is_not_an_edit(tmp_path):
    b = td.make(tmp_path / "submitted.docx", R("The ") + td.ins("big ", OTHER) + R("cat."))
    c = td.make(tmp_path / "revised.docx", R("The big cat."))
    before = _sha(c)
    out = srv.retrack_changes(c, b, author=ME, backup=False)
    assert out["marked"]["changes"] == 0
    assert out["baseline_revisions_resolved"] == 1
    assert out.get("unchanged") is True and _sha(c) == before


def test_nothing_to_mark_writes_nothing(tmp_path):
    b, c = _pair(tmp_path, [R("Same text.")], [R("Same text.")])
    before = _sha(c)
    out = srv.retrack_changes(c, b, author=ME)
    assert out["marked"] == {"changes": 0, "paragraphs": 0}
    assert out["unchanged"] is True and _sha(c) == before
    assert out["summary"].startswith("Found no untracked edits to mark")


def test_a_second_run_finds_nothing_more(tmp_path):
    b, c = _pair(tmp_path, [R("Alpha beta gamma."), R("Delta.")],
                 [R("Alpha gamma epsilon."), R("New."), R("Delta.")])
    first = srv.retrack_changes(c, b, author=ME, backup=False)
    assert first["marked"]["changes"] >= 2
    again = srv.retrack_changes(c, b, author=ME, backup=False)
    assert again["marked"]["changes"] == 0 and again.get("unchanged") is True


def test_preview_lists_the_changes_and_saves_nothing(tmp_path):
    b, c = _pair(tmp_path, [R("The model predicts.")], [R("The model forecasts.")])
    before = _sha(c)
    out = srv.retrack_changes(c, b, author=ME, preview=True)
    assert out["preview"] is True and out["marked"]["changes"] == 1
    assert out["changes"][0]["inserted"] == "forecasts"
    assert out["summary"].startswith("Would mark 1 change") and "preview" in out["summary"]
    assert _sha(c) == before and "saved" not in out


def _png(path: Path) -> str:
    raw = b"\x00\xff\x00\x00"

    def chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF))
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return str(path)


def test_a_removed_picture_refuses_and_changes_nothing(tmp_path):
    b, c = _pair(tmp_path, [R("Figure one."), R("The text was edited.")],
                 [R("Figure one."), R("The text was revised.")])
    srv.insert_image(b, _png(tmp_path / "fig.png"), location={"paragraph": 0}, backup=False)
    before = _sha(c)
    with pytest.raises(RetrackRefused) as info:
        srv.retrack_changes(c, b, author=ME)
    assert _sha(c) == before
    assert info.value.details["count"] == 1
    item = info.value.details["not_markable"][0]
    assert item["kind"] == "picture" and "removed" in item["why"]
    assert "skip_untrackable" in info.value.hint


def test_skip_untrackable_marks_the_rest_and_lists_what_it_left(tmp_path):
    b, c = _pair(tmp_path, [R("Figure one."), R("The text was edited.")],
                 [R("Figure one."), R("The text was revised.")])
    srv.insert_image(b, _png(tmp_path / "fig.png"), location={"paragraph": 0}, backup=False)
    out = srv.retrack_changes(c, b, author=ME, skip_untrackable=True, backup=False)
    assert out["marked"]["changes"] == 1
    assert out["not_marked"][0]["kind"] == "picture"
    assert "could not be marked" in out["summary"]
    assert td.marks(c, 1) == [("del", ME, "edited", "p"), ("ins", ME, "revised", "p")]
    td.healthy(c)


def test_an_added_picture_is_marked_inserted(tmp_path, check):
    b, c = _pair(tmp_path, [R("Figure one.")], [R("Figure one.")])
    srv.insert_image(c, _png(tmp_path / "fig.png"), location={"paragraph": 0}, backup=False)
    out = check(b, c)
    assert out["marked"]["changes"] >= 1
    pkg = DocxPackage(c)
    drawing = next(pkg.body().iter(qn("w:drawing")))
    node = drawing.getparent()
    while node is not None and node.tag != qn("w:ins"):
        node = node.getparent()
    assert node is not None and node.get(qn("w:author")) == ME


FIELD = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
         '<w:r><w:instrText xml:space="preserve"> CITATION Roe26 </w:instrText></w:r>'
         '<w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}'
         '<w:r><w:fldChar w:fldCharType="end"/></w:r>')


def test_a_changed_field_result_is_left_alone_and_listed(tmp_path):
    b = td.make(tmp_path / "submitted.docx",
                R("As shown ") + FIELD.format(result=R("(Roe 2026)")) + R(", the data hold."))
    c = td.make(tmp_path / "revised.docx",
                R("As argued ") + FIELD.format(result=R("(Roe et al. 2026)")) + R(", the data hold."))
    out = srv.retrack_changes(c, b, author=ME, backup=False)
    assert out["marked"]["changes"] == 1
    assert out["changes"][0]["inserted"] == "argued"
    assert out["fields_left_alone"][0]["kind"] == "field"
    assert "field difference" in out["summary"]
    td.healthy(c)


def test_a_field_added_whole_is_marked_like_text(tmp_path, check):
    b = td.make(tmp_path / "submitted.docx", R("As shown, the data hold."))
    c = td.make(tmp_path / "revised.docx",
                R("As shown ") + FIELD.format(result=R("(Roe 2026)")) + R(", the data hold."))
    out = check(b, c)
    assert "fields_left_alone" not in out
    pkg = DocxPackage(c)
    for fld in pkg.body().iter(qn("w:fldChar")):
        node = fld.getparent().getparent()
        assert node.tag == qn("w:ins"), "every field character is inside the insertion"


def test_a_table_cell_edit_is_marked_in_the_cell(tmp_path, check):
    b, c = _pair(tmp_path, [R("Table follows.")], [R("Table follows.")])
    srv.create_table(b, [["Group", "Cases"], ["A", "8,427"]], backup=False)
    srv.create_table(c, [["Group", "Cases"], ["A", "8,445"]], backup=False)
    out = check(b, c)
    assert out["changes"] == [{"where": "at the start of a cell of table 0",
                               "deleted": "8,427", "inserted": "8,445"}]


def test_a_table_row_added_is_refused(tmp_path):
    b, c = _pair(tmp_path, [R("Table follows.")], [R("Table follows.")])
    srv.create_table(b, [["Group", "Cases"], ["A", "1"]], backup=False)
    srv.create_table(c, [["Group", "Cases"], ["A", "1"], ["B", "2"]], backup=False)
    with pytest.raises(RetrackRefused) as info:
        srv.retrack_changes(c, b, author=ME)
    assert info.value.details["not_markable"][0]["kind"] == "table"


def test_a_footnote_edit_is_marked_in_the_footnote(tmp_path, check):
    b, c = _pair(tmp_path, [R("Claim one.")], [R("Claim one.")])
    srv.manage_note(b, "insert", text="Source checked in 2025.",
                    location={"search": {"text": "Claim one"}}, backup=False)
    srv.manage_note(c, "insert", text="Source checked in 2026.",
                    location={"search": {"text": "Claim one"}}, backup=False)
    out = check(b, c)
    assert out["changes"][0]["where"].startswith("footnote 1")
    assert out["changes"][0]["inserted"] == "2026"
    notes = DocxPackage(c).root("word/footnotes.xml")
    assert next(notes.iter(qn("w:ins"))).get(qn("w:author")) == ME


def test_words_deleted_with_tracking_that_the_baseline_lacks_are_refused(tmp_path):
    b = td.make(tmp_path / "submitted.docx", R("The cat sat."))
    c = td.make(tmp_path / "revised.docx",
                R("The cat ")
                + f'<w:del w:id="950" w:author="{ME}" w:date="2026-10-02T10:00:00Z">'
                  '<w:r><w:delText xml:space="preserve">quietly </w:delText></w:r></w:del>'
                + R("sat."))
    with pytest.raises(RetrackRefused) as info:
        srv.retrack_changes(c, b, author=ME)
    assert info.value.details["not_markable"][0]["kind"] == "deletion"


def test_formatting_changes_are_listed_not_tracked(tmp_path):
    b, c = _pair(tmp_path, [R("Plain words."), R("Same.")],
                 [R("Plain words.", "<w:rPr><w:b/></w:rPr>"), R("Same.")])
    out = srv.retrack_changes(c, b, author=ME, backup=False)
    assert out["marked"]["changes"] == 0
    assert out["formatting_not_tracked"] == {"count": 1, "paragraphs": ["paragraph 0"]}


def test_the_baseline_must_be_another_file(tmp_path):
    f = td.make(tmp_path / "one.docx", R("Text."))
    with pytest.raises(WordMcpError, match="baseline is the document itself"):
        srv.retrack_changes(f, f, author=ME)
    with pytest.raises(DocumentNotFound):
        srv.retrack_changes(f, str(tmp_path / "missing.docx"), author=ME)


def test_revision_ids_are_unique_after_many_changes(tmp_path, check):
    b, c = _pair(tmp_path, [R("one two three four five six."), R("seven eight."), R("nine.")],
                 [R("one 2 three 4 five 6."), R("seven."), R("ten."), R("nine and more.")])
    check(b, c)
    ids = td.revision_ids(c)
    assert len(ids) == len(set(ids))


def test_the_surface_lists_the_op_with_its_example(tmp_path):
    h = fh.start()
    tools = {t.name: t for t in h.list_tools()}
    review = tools["word_review"].description + str(tools["word_review"].inputSchema)
    assert "retrack_changes(baseline" in review
    b, c = _pair(tmp_path, [R("Old words.")], [R("New words.")])
    payload, is_error, _ = h.call("word_review", {"op": "retrack_changes", "args": {
        "file_path": c, "baseline": b, "author": ME, "backup": False}})
    assert not is_error, payload
    assert payload["marked"]["changes"] == 1
    payload, is_error, _ = h.call("word_help", {"op": "retrack_changes"})
    assert not is_error and "baseline" in str(payload)


def test_a_refusal_reaches_the_caller_with_its_list(tmp_path):
    b, c = _pair(tmp_path, [R("Text.")], [R("Text.")])
    srv.create_table(b, [["a"]], backup=False)
    srv.create_table(c, [["a"], ["b"]], backup=False)
    h = fh.start()
    payload, is_error, _ = h.call("word_review", {"op": "retrack_changes", "args": {
        "file_path": c, "baseline": b, "author": ME}})
    assert is_error
    text = str(payload)
    assert "UNSUPPORTED_CONTENT" in text and "not_markable" in text and "skip_untrackable" in text
