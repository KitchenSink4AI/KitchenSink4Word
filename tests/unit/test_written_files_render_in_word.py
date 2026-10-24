"""Files the server writes open clean in a private hidden Word
(com_validate_opens_clean), and Word renders what the package says. Nothing
here touches a user's Word."""

from __future__ import annotations

import pytest

import family_harness as fh
import hidden_word as hw
from word_mcp import server as srv

from test_header_footer_content import letterhead, make_png
from test_header_footer_other_pages import _two_sections

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")]


@pytest.fixture
def no_word_left(monkeypatch):
    yield from hw.server_words_checked(monkeypatch)


def _opens_clean(h, path: str) -> dict:
    out, err, _ = h.call("word_app", {"op": "com_validate_opens_clean",
                                      "args": {"file_path": path}})
    assert not err, out
    return out


def _call(h, tool, op, **args):
    out, err, _ = h.call(tool, {"op": op, "args": args})
    assert not err, out
    return out


@pytest.mark.timeout(600)
def test_m1_copied_and_kept_headers_open_clean(tmp_path, no_word_left):
    h = fh.start()
    lh, _logo = letterhead(tmp_path)
    _call(h, "word_media", "insert_image", file_path=lh, image_path=make_png(tmp_path / "m.png"),
          location={"header": {"ref_type": "first"}}, width_pt=30, wrap="square")
    even = _two_sections(tmp_path / "even.docx", second_header="HEADER B")
    _call(h, "word_edit", "insert_paragraphs", file_path=even,
          location={"footer": {"ref_type": "even"}}, paragraphs=[{"text": "EVEN"}])
    inherit = _two_sections(tmp_path / "inherit.docx")
    _call(h, "word_structure", "create_table", file_path=inherit, data=[["L", "R"]],
          header_row=False, location={"footer": {"section": 1}})
    t06 = str(tmp_path / "t06.docx")
    srv.create_document(t06)
    srv.insert_paragraphs(t06, [{"text": t} for t in ("Cover", "x", "Body", "y")])
    _call(h, "word_edit", "insert_break", file_path=t06, type="section_next",
          location={"paragraph": 1})
    _call(h, "word_structure", "set_header_footer", file_path=t06, part="header", text="Cover")
    _call(h, "word_structure", "set_header_footer", file_path=t06, part="header", text="Body",
          section=1)
    with hw.guard(tmp_path):
        for f in (lh, even, inherit, t06):
            out = _opens_clean(h, f)
            assert out.get("opens_clean") is True, (f, out)


@pytest.mark.timeout(900)
@pytest.mark.parametrize("section_break_between", [True, False])
def test_m2_split_then_merge_gives_the_same_pages_and_numbers(tmp_path, no_word_left,
                                                             section_break_between):
    """The round trip of a long manuscript, on
    a synthetic thesis (roman front matter at 1.5 in, decimal body at 1 in,
    chapters starting a new page four different ways). Word's own layout:
    the same page count, and every chapter heading on the same page showing
    the same page number."""
    from test_split_merge_roundtrip import thesis

    h = fh.start()
    f = thesis(tmp_path / "thesis.docx")
    parts = _call(h, "word_document", "split_document", file_path=f,
                  output_dir=str(tmp_path / "parts"), level=1)
    files = [x["file"] for x in parts["files"]]
    out = str(tmp_path / "merged.docx")
    merged = _call(h, "word_app", "com_multi_document", action="merge", files=files,
                   output_path=out, section_break_between=section_break_between, timeout=300)
    original, back = hw.heading_census([f, out])
    assert back["pages"] == original["pages"], (original, back)
    assert back["headings"] == original["headings"], (original, back)
    assert merged["sections"] == len(files), merged  # one section per part here
    assert not list(tmp_path.glob(".ks4w-merge-*")), "the merge's working copies were left"
