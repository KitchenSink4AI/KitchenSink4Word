"""A tracked replace marks only the words that change.

The words the old and new text share at either end stay plain text: a pure
append is one insertion, a pure cut is one deletion, and a changed word in
the middle is one deletion beside one insertion. Rejecting every revision
gives back exactly the original text, and accepting them gives exactly the
replacement.
"""

from __future__ import annotations

import pytest

import family_harness as fh
import tracked_docs as td
from word_mcp import server as srv

ME = "Pat Lee"


@pytest.fixture(scope="module")
def h():
    return fh.start()


def _replace(f, find, replace, **kw):
    return srv.search_and_replace(f, [{"find": find, "replace": replace, **kw}],
                                  track=True, author=ME)


def test_a_pure_append_is_one_insertion(tmp_path):
    f = td.make(tmp_path / "a.docx", td.run("We note a limit addressed later. Next."))
    _replace(f, "a limit addressed later.",
             "a limit addressed later. The model applies to all cases.")
    assert td.marks(f) == [("ins", ME, " The model applies to all cases.", "p")]
    new = "We note a limit addressed later. The model applies to all cases. Next."
    assert td.shown(f) == new
    assert td.accepted(f) == new
    assert td.rejected(f) == "We note a limit addressed later. Next."
    td.healthy(f)


def test_a_pure_cut_is_one_deletion(tmp_path):
    f = td.make(tmp_path / "c.docx", td.run("See the very quick fox."))
    _replace(f, "the very quick fox", "the quick fox")
    assert td.marks(f) == [("del", ME, "very ", "p")]
    assert td.accepted(f) == "See the quick fox."
    assert td.rejected(f) == "See the very quick fox."
    td.healthy(f)


def test_only_the_changed_word_is_marked(tmp_path):
    f = td.make(tmp_path / "w.docx", td.run("The Pilot Model addresses this gap."))
    _replace(f, "Model addresses this gap", "Model closes this gap")
    assert td.marks(f) == [("del", ME, "addresses", "p"), ("ins", ME, "closes", "p")]
    assert td.accepted(f) == "The Pilot Model closes this gap."
    assert td.rejected(f) == "The Pilot Model addresses this gap."
    td.healthy(f)


def test_a_word_inside_a_number_or_word_is_never_split(tmp_path):
    f = td.make(tmp_path / "n.docx", td.run("Word Count: 8,427 words."))
    _replace(f, "Word Count: 8,427", "Word Count: 8,445")
    assert td.marks(f) == [("del", ME, "8,427", "p"), ("ins", ME, "8,445", "p")]
    td.healthy(f)


def test_reject_all_gives_back_the_original_with_no_doubled_punctuation(tmp_path):
    original = "We study public health. The Pilot Model addresses this gap."
    f = td.make(tmp_path / "r.docx", td.run(original))
    # An untracked edit, reverted untracked, then made again tracked: the
    # anchor text around the change ("health." included) stays plain.
    srv.search_and_replace(f, [{"find": "addresses this gap", "replace": "closes this gap"}],
                           track=False)
    srv.search_and_replace(f, [{"find": "closes this gap", "replace": "addresses this gap"}],
                           track=False)
    _replace(f, "health. The Pilot Model addresses this gap.",
             "health. The Pilot Model closes this gap.")
    assert td.marks(f) == [("del", ME, "addresses", "p"), ("ins", ME, "closes", "p")]
    assert td.rejected(f) == original
    assert ".." not in td.rejected(f)
    assert td.accepted(f) == "We study public health. The Pilot Model closes this gap."
    td.healthy(f)


def test_changed_punctuation_is_marked_and_reject_restores_it(tmp_path):
    original = "about public health. The Pilot Model addresses this gap."
    f = td.make(tmp_path / "p.docx", td.run(original))
    _replace(f, "health. The Pilot", "health; the Pilot")
    assert td.marks(f) == [("del", ME, ". The", "p"), ("ins", ME, "; the", "p")]
    assert td.rejected(f) == original
    assert td.accepted(f) == "about public health; the Pilot Model addresses this gap."
    td.healthy(f)


def test_formatting_and_the_revisions_around_the_match_are_kept(tmp_path):
    f = td.make(
        tmp_path / "k.docx",
        td.run("Plain ") + td.run("addresses", "<w:rPr><w:i/></w:rPr>") + td.run(" this ")
        + '<w:del w:id="5" w:author="Sam Ortiz" w:date="2026-10-01T10:00:00Z">'
          '<w:r><w:delText xml:space="preserve">old </w:delText></w:r></w:del>'
        + td.run("gap."))
    _replace(f, "addresses this", "closes this")
    assert td.marks(f) == [("del", ME, "addresses", "p"), ("ins", ME, "closes", "p"),
                           ("del", "Sam Ortiz", "old ", "p")]
    p = td.paragraph(f)
    new_run = p.find(f"{{{td.W}}}ins/{{{td.W}}}r")
    assert new_run.find(f"{{{td.W}}}rPr/{{{td.W}}}i") is not None  # stays italic
    assert td.accepted(f) == "Plain closes this gap."
    assert td.rejected(f) == "Plain addresses this old gap."
    td.healthy(f)


def test_a_regex_replacement_marks_only_the_change(tmp_path):
    f = td.make(tmp_path / "x.docx", td.run("We interviewed 42 participants in Marrowby."))
    _replace(f, r"(\d+) participants", r"\1 respondents", regex=True)
    assert td.marks(f) == [("del", ME, "participants", "p"), ("ins", ME, "respondents", "p")]
    assert td.accepted(f) == "We interviewed 42 respondents in Marrowby."
    td.healthy(f)


def test_a_formatted_replace_marks_only_the_change(tmp_path):
    f = td.make(tmp_path / "b.docx",
                td.run("The ") + td.run("Pilot Model", "<w:rPr><w:b/></w:rPr>") + td.run(" holds."))
    srv.search_and_replace(f, [{"find": "Pilot Model", "replace": "Pilot Framework"}],
                           find_formatting={"bold": True}, track=True, author=ME)
    assert td.marks(f) == [("del", ME, "Model", "p"), ("ins", ME, "Framework", "p")]
    new_run = td.paragraph(f).find(f"{{{td.W}}}ins/{{{td.W}}}r")
    assert new_run.find(f"{{{td.W}}}rPr/{{{td.W}}}b") is not None
    assert td.accepted(f) == "The Pilot Framework holds."
    td.healthy(f)


def test_the_result_lists_the_words_it_marked(h, tmp_path):
    f = td.make(tmp_path / "s.docx", td.run("The Pilot Model addresses this gap."))
    payload, is_error, _ = h.call("word_edit", {"op": "search_and_replace", "args": {
        "file_path": f, "replacements": [{"find": "addresses this gap",
                                          "replace": "closes this gap"}],
        "track": True, "author": ME}})
    assert not is_error, payload
    assert payload["tracked_changes"] == [{"where": 'paragraph 0, right after "The Pilot Model "',
                                           "deleted": "addresses", "inserted": "closes"}]
    assert payload["total"] == 1


def test_windows_line_ends_in_the_replacement_make_one_line_break(tmp_path):
    f = td.make(tmp_path / "crlf.docx", td.run("Results hold. Next."))
    _replace(f, "Results hold.", "Results hold.\r\nNew line.")
    assert td.shown(f) == "Results hold.\nNew line. Next."
    assert td.rejected(f) == "Results hold. Next."
    td.healthy(f)
