"""Reads that list things stop at a cap and say what they left out
(get_tracked_changes, find_text, word_count, the guarded outline of
get_document_view), and the help text says so. A soak run on a 1,280
paragraph manuscript found a list read with no cap that overflowed the
client. Synthetic documents built here; the file tier only, no Word.
"""

from __future__ import annotations

import pytest

import family_harness as fh
import tracked_docs as td
from word_mcp import registry
from word_mcp import server as srv


@pytest.fixture(scope="module")
def h():
    return fh.start()


def _call(h, tool, op, **args):
    payload, is_error, _ = h.call(tool, {"op": op, "args": args})
    return payload, is_error


def _revised(tmp_path, n):
    """A document of n paragraphs, each holding one tracked insertion."""
    return td.make(
        tmp_path / "rev.docx",
        *[td.run(f"Line {i} ") + td.ins(f"added{i}", "Dana Reyes", 1000 + i)
          for i in range(n)])


def _heading(text):
    return '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>' + td.run(text)


def _heading2(text):
    return '<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>' + td.run(text)


def _doc(op):
    return " ".join((registry.REGISTRY[op].handler.__doc__ or "").split())


# ------------------------------------------------------ get_tracked_changes


def test_tracked_changes_that_fit_come_back_as_the_plain_list(tmp_path):
    f = _revised(tmp_path, srv.TRACKED_CHANGES_PAGE)
    found = srv.get_tracked_changes(f)
    assert isinstance(found, list) and len(found) == srv.TRACKED_CHANGES_PAGE


def test_tracked_changes_default_cap_counts_the_rest_and_points_to_the_report(h, tmp_path):
    f = _revised(tmp_path, 120)
    out, err = _call(h, "word_read", "get_tracked_changes", file_path=f)
    assert not err, out
    assert len(out["result"]) == srv.TRACKED_CHANGES_PAGE == 50
    assert out["total"] == 120
    assert out["not_shown"] == 70
    assert out["next_offset"] == 50
    assert "get_revision_report" in out["hint"] and "offset=50" in out["hint"]
    # the entries keep every field they always had
    assert set(out["result"][0]) >= {"type", "author", "date", "text", "part"}


def test_tracked_changes_limit_and_offset_page_through_all_of_them(h, tmp_path):
    f = _revised(tmp_path, 25)
    seen, offset = [], 0
    while True:
        out, err = _call(h, "word_read", "get_tracked_changes", file_path=f,
                         limit=10, offset=offset)
        assert not err, out
        seen += [r["text"] for r in out["result"]]
        if not out["not_shown"]:
            assert out["next_offset"] is None
            break
        offset = out["next_offset"]
    assert seen == [f"added{i}" for i in range(25)]


def test_tracked_changes_refuse_a_bad_window(tmp_path):
    f = _revised(tmp_path, 3)
    for bad in ({"limit": 0}, {"limit": -2}, {"offset": -1}):
        with pytest.raises(Exception) as exc:
            srv.get_tracked_changes(f, **bad)
        assert "whole number" in str(exc.value)


# ---------------------------------------------------------------- find_text


def _lines(tmp_path, n):
    return td.make(tmp_path / "many.docx",
                   *[td.run(f"The word needle appears in line {i}.") for i in range(n)])


def test_find_text_that_fits_comes_back_as_the_plain_list(tmp_path):
    f = _lines(tmp_path, srv.FIND_TEXT_PAGE)
    found = srv.find_text(f, "needle")
    assert isinstance(found, list) and len(found) == 100


def test_find_text_default_cap_says_what_it_left_out(h, tmp_path):
    f = _lines(tmp_path, 256)
    out, err = _call(h, "word_read", "find_text", file_path=f, query="needle")
    assert not err, out
    assert len(out["result"]) == 100
    assert out["total"] == 256 and out["not_shown"] == 156
    assert "max_results" in out["hint"]
    assert out["result"][0]["paragraph_index"] == 0


def test_find_text_max_results_sets_the_cap(h, tmp_path):
    f = _lines(tmp_path, 30)
    out, err = _call(h, "word_read", "find_text", file_path=f, query="needle",
                     max_results=5)
    assert not err and len(out["result"]) == 5 and out["not_shown"] == 25, out
    out, err = _call(h, "word_read", "find_text", file_path=f, query="needle",
                     max_results=500)
    assert not err and len(out["result"]) == 30 and "not_shown" not in out, out


def test_find_text_refuses_a_bad_max_results(tmp_path):
    f = _lines(tmp_path, 3)
    with pytest.raises(Exception) as exc:
        srv.find_text(f, "needle", max_results=0)
    assert "max_results" in str(exc.value)


def test_find_text_by_formatting_is_capped_too(tmp_path):
    bold = "<w:rPr><w:b/></w:rPr>"
    f = td.make(tmp_path / "b.docx", *[td.run(f"Bold {i}", bold) for i in range(8)])
    out = srv.find_text(f, None, formatting={"bold": True}, max_results=3)
    assert len(out["matches"]) == 3 and out["not_shown"] == 5 and out["total"] == 8
    assert "max_results" in out["hint"]


def test_find_text_cap_leaves_the_live_route_sentinel_out_of_the_count():
    found = [{"paragraph_index": i, "context": "x"} for i in range(6)]
    found.append({"truncated": True, "note": "500-match cap reached; narrow the query"})
    out = srv._cap_matches(found, 4)
    assert len(out["result"]) == 4 and out["not_shown"] == 2
    assert out["total_at_least"] is True and "500" in out["note"]
    assert srv._cap_matches(found, 10) is found


# --------------------------------------------------------------- word_count


def _outlined(tmp_path, headings=3):
    paras = [td.run("Title words here")]
    for i in range(headings):
        paras += [_heading(f"Part {i}"), td.run("Some body text for this part.")]
    return td.make(tmp_path / "wc.docx", *paras)


def test_word_count_with_no_arguments_is_totals_only(h, tmp_path):
    f = _outlined(tmp_path)
    out, err = _call(h, "word_read", "word_count", file_path=f)
    assert not err, out
    assert "sections" not in out
    assert out["totals"]["words"] > 0
    assert "by_section" in out["sections_note"]


def test_word_count_by_section_is_opt_in(h, tmp_path):
    f = _outlined(tmp_path)
    out, err = _call(h, "word_read", "word_count", file_path=f, by_section=True)
    assert not err, out
    assert [s["heading"] for s in out["sections"]] == ["Part 0", "Part 1", "Part 2"]
    assert "sections_note" not in out


def test_word_count_help_matches_the_default():
    doc = _doc("word_count")
    assert "totals only unless by_section=true" in doc


# --------------------------------------------- the guarded view's outline


def _long_manuscript(tmp_path, chapters, subsections):
    paras = []
    for c in range(chapters):
        paras.append(_heading(f"Chapter {c}"))
        for s in range(subsections):
            paras.append(_heading2(f"Section {c}.{s}"))
            paras.append(td.run("Filler sentence for the guarded view. " * 12))
    return td.make(tmp_path / "ms.docx", *paras)


def test_guarded_outline_keeps_every_heading_when_there_are_few(tmp_path, monkeypatch):
    from word_mcp.ops import view
    monkeypatch.setattr(view, "VIEW_GUARD_TOKENS", 100)
    f = _long_manuscript(tmp_path, 3, 4)
    out = srv.get_document_view(f)
    assert out["too_large"] and out["blocks"] == 15
    assert "outline_collapsed" not in out


def test_guarded_outline_collapses_to_level_one_past_the_threshold(tmp_path, monkeypatch):
    from word_mcp.ops import view
    monkeypatch.setattr(view, "VIEW_GUARD_TOKENS", 100)
    monkeypatch.setattr(view, "OUTLINE_COLLAPSE_HEADINGS", 20)
    f = _long_manuscript(tmp_path, 6, 5)  # 36 headings
    out = srv.get_document_view(f)
    assert out["too_large"] and out["detail"] == "outline"
    assert out["blocks"] == 6
    assert out["outline_collapsed"] == {"level": 1, "shown": 6, "headings_left_out": 30}
    assert "36 headings" in out["view"] and "30 lower-level" in out["view"]
    assert "Chapter 5" in out["view"] and "Section 0.0" not in out["view"]
    assert "tokens)" in out["view"]
    # the path it names still scopes to a chapter's whole section
    section = srv.get_document_view(f, scope={"outline": "2"})
    assert "Section 1.4" in section["view"] and "Section 0.0" not in section["view"]


# ---------------------------------------------------------------- help text


def test_view_help_does_not_call_stamping_a_mutation_of_the_read():
    doc = _doc("get_document_view")
    assert "ONE mutation" not in doc
    assert "word_edit stamp_anchors" in doc
    assert "never modifies" in doc


def test_view_help_documents_the_size_guard():
    doc = _doc("get_document_view")
    assert "SIZE GUARD" in doc and "30,000 tokens" in doc
    assert "outline only" in doc and "too_large" in doc
    assert "300 headings" in doc


def test_manage_backups_help_names_restore_by_snapshot_label():
    doc = _doc("manage_backups")
    assert "label of an automatic snapshot" in doc
    assert "pre-<op>" in doc


def test_comment_help_says_ids_are_not_durable():
    doc = _doc("manage_comment")
    assert "Comment ids are not durable" in doc and "get_comments" in doc


def test_apply_edits_help_says_file_mode_makes_no_tracked_changes():
    doc = _doc("apply_edits")
    assert "makes no tracked changes" in doc
    assert "search_and_replace" in doc and "track=true" in doc


def test_the_cap_arguments_are_in_the_op_help(h):
    for op, args in (("get_tracked_changes", ("limit", "offset")),
                     ("find_text", ("max_results",)),
                     ("word_count", ("by_section",))):
        out, err, _ = h.call("word_help", {"op": op})
        assert not err, out
        text = str(out)
        for a in args:
            assert a in text, (op, a)
