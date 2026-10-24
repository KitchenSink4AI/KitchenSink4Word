"""Adding to a header or footer, or setting one, must not change what any
OTHER page shows.

Word decides what a page shows from the section's own references, the ones
it inherits from earlier sections (Link to Previous), the first-page switch
(per section) and the even-page switch (whole document). A new part used to
start empty and the switches flipped with nothing behind them: an
inheriting section lost its header, page 1 of the letterhead lost its brand
header and footer line, and one even-footer insert blanked the header on
every even page. These tests cover those cases and the rest of the rule: a
section break (setting section 1's header rewrote section 0's) and the
louder replace_content (the logo was deleted and called done)."""

from __future__ import annotations

from pathlib import Path

import docx
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_BREAK
from docx.shared import Pt

import family_harness as fh
from word_mcp.core.package import DocxPackage
from word_mcp.ops import stories

from test_header_footer_content import letterhead, make_png


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, err


def _two_sections(path: Path, *, second_header: str | None = None) -> str:
    d = docx.Document()
    d.sections[0].header.paragraphs[0].text = "HEADER A"
    d.sections[0].footer.paragraphs[0].text = "FOOTER A"
    for i in range(3):
        d.add_paragraph(f"Section 0 page {i + 1}")
        d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    s1 = d.add_section(WD_SECTION.NEW_PAGE)
    if second_header:
        s1.header.is_linked_to_previous = False
        s1.header.paragraphs[0].text = second_header
    for i in range(3):
        d.add_paragraph(f"Section 1 page {i + 1}")
    d.save(path)
    return str(path)


def _text(pkg: DocxPackage, part: str | None) -> str:
    if part is None:
        return ""
    from word_mcp.core.package import qn
    return "".join(t.text or "" for t in pkg.root(part).iter(qn("w:t")))


def shown(path: str) -> dict:
    """(section, kind, slot) -> the text that slot shows."""
    pkg = DocxPackage(path)
    return {k: _text(pkg, part) for k, part in stories.snapshot(pkg).items()}


def test_every_other_page_keeps_what_it_showed_and_the_result_says_where_the_part_shows(tmp_path):
    f = _two_sections(tmp_path / "a.docx")
    before = shown(f)
    out, err = call("word_edit", "insert_paragraphs", file_path=f,
                    location={"header": {"section": 1}}, paragraphs=[{"text": "ADDED"}])
    assert not err, out
    info = out["header"]
    assert info["created"] is True and info["copied_from"] == "word/header1.xml", info
    assert info["shown_in_sections"] == [1], info
    after = shown(f)
    for key, text in before.items():
        if key[0] == 1 and key[1] == "header":
            assert after[key] == "HEADER AADDED", (key, after[key])
        else:
            assert after[key] == text, (key, text, after[key])


def test_an_even_footer_keeps_a_later_sections_own_header_on_its_even_pages(tmp_path):
    f = _two_sections(tmp_path / "b.docx", second_header="HEADER B")
    out, err = call("word_edit", "insert_paragraphs", file_path=f,
                    location={"footer": {"ref_type": "even"}}, paragraphs=[{"text": "EVEN"}])
    assert not err, out
    after = shown(f)
    assert after[(0, "header", "even")] == "HEADER A"
    assert after[(1, "header", "even")] == "HEADER B", after  # not section 0's
    assert after[(0, "footer", "even")] == "FOOTER AEVEN"
    assert after[(1, "footer", "even")] == "FOOTER AEVEN"  # linked before, still linked
    assert {c["kind"] for c in out["footer"]["also_created"]} == {"header"}, out


def test_set_header_footer_first_page_keeps_page_ones_footer(tmp_path):
    f = _two_sections(tmp_path / "c.docx")
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header",
                    text="Cover", ref_type="first")
    assert not err, out
    after = shown(f)
    assert after[(0, "header", "first")] == "Cover"
    assert after[(0, "footer", "first")] == "FOOTER A", after
    assert after[(0, "header", "default")] == "HEADER A"


def test_a_section_break_then_two_headers_gives_each_section_its_own(tmp_path):
    """Insert a section break, set section 0's header, then
    section 1's. The break used to copy the header references, so both
    sections named one part and the second call rewrote the cover's."""
    f = str(tmp_path / "t06.docx")
    d = docx.Document()
    d.sections[0].header.paragraphs[0].text = "OLD"
    for t in ("Cover", "x", "y", "Body starts", "z"):
        d.add_paragraph(t)
    d.save(f)
    out, err = call("word_edit", "insert_break", file_path=f, type="section_next",
                    location={"paragraph": 2})
    assert not err, out
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header",
                    text="DRAFT - Cover", section=0)
    assert not err, out
    assert out["shown_in_sections"] == [0, 1] and "section(s) 1" in out["warning"], out
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header",
                    text="Project Atlas", section=1)
    assert not err, out
    assert out["shown_in_sections"] == [1] and "warning" not in out, out
    after = shown(f)
    assert after[(0, "header", "default")] == "DRAFT - Cover"
    assert after[(1, "header", "default")] == "Project Atlas"


def test_a_part_two_sections_both_name_is_split_before_one_is_set(tmp_path):
    """Files written by the old section break still name one part from two
    sections; setting one section's header gives it its own copy first."""
    f = _two_sections(tmp_path / "shared.docx")
    pkg = DocxPackage(f)
    from word_mcp.ops.furniture import _sect_prs
    import copy
    sp0, sp1 = _sect_prs(pkg)
    for ref in sp0:
        if ref.tag.endswith("headerReference"):
            sp1.insert(0, copy.deepcopy(ref))
    pkg.mark_dirty()
    pkg.save(do_backup=False)
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header",
                    text="Only section 1", section=1)
    assert not err, out
    assert out["split_from"] == "word/header1.xml" and out["other_sections_unchanged"] == [0], out
    after = shown(f)
    assert after[(0, "header", "default")] == "HEADER A"
    assert after[(1, "header", "default")] == "Only section 1"


def test_replace_content_reads_as_destructive_and_the_deletion_is_loud(tmp_path):
    f, _logo = letterhead(tmp_path)
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header", text="x")
    assert err and out["error"]["code"] == "CONFLICT", out
    msg = out["error"]["message"]
    assert msg.index("search_and_replace with scope='headers'") < msg.index("replace_content=true DELETES")
    assert "1 picture (a logo or shape) and 1 table" in msg, msg
    assert "only if the user asked" in msg
    out, err = call("word_structure", "set_header_footer", file_path=f, part="header", text="x",
                    replace_content=True)
    assert not err, out
    assert out["warning"].startswith("Deleted the header's 1 picture (a logo or shape) and 1 table"), out
    assert "Tell the user" in out["warning"]


def test_a_copied_header_keeps_its_picture_with_a_fresh_drawing_id(tmp_path):
    f, _logo = letterhead(tmp_path)
    out, err = call("word_edit", "insert_paragraphs", file_path=f,
                    location={"header": {"ref_type": "first"}}, paragraphs=[{"text": "Page one"}])
    assert not err, out
    hf, err = call("word_read", "get_headers_footers", file_path=f)
    by_part = {h["part"]: h for h in hf["headers"]}
    first = by_part[out["header"]["part"]]
    assert len(first.get("images", [])) == 1 and first["tables"][0]["columns"] == 2, first
    ids = []
    pkg = DocxPackage(f)
    for part in ["word/document.xml", *stories.story_parts(pkg)]:
        ids += [el.get("id") for el in pkg.root(part).iter(
            "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr")]
    assert len(ids) == len(set(ids)), ids


def _first_page_letterhead(path: Path, logo: str) -> str:
    """A made-up letterhead: page 1 has its own header (a logo and a name)
    and its own footer line; the later pages show a plain header."""
    d = docx.Document()
    s = d.sections[0]
    s.different_first_page_header_footer = True
    first = s.first_page_header.paragraphs[0]
    first.add_run().add_picture(logo, width=Pt(120))
    first.add_run(" Larkspur Studio Ltd")
    s.first_page_footer.paragraphs[0].text = "Larkspur Studio Ltd, Port Wren"
    s.header.paragraphs[0].text = "Larkspur Studio Ltd"
    for i in range(3):
        d.add_paragraph(f"Letter page {i + 1}")
        d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    d.save(path)
    return str(path)


def test_a_letterhead_keeps_its_first_page_header_and_footer(tmp_path):
    f = Path(_first_page_letterhead(tmp_path / "lh.docx", make_png(tmp_path / "logo.png")))
    before = shown(str(f))
    assert before[(0, "header", "first")] and before[(0, "footer", "first")], before
    mark = make_png(tmp_path / "mark.png")
    out, err = call("word_media", "insert_image", file_path=str(f), image_path=mark,
                    location={"header": "first"}, width_pt=40, wrap="square")
    assert not err, out
    after = shown(str(f))
    assert after[(0, "header", "first")].startswith(before[(0, "header", "first")]), after
    assert after[(0, "footer", "first")] == before[(0, "footer", "first")], (before, after)
    hf, _ = call("word_read", "get_headers_footers", file_path=str(f))
    first = next(h for h in hf["headers"] if h["part"] == out["header"]["part"])
    assert len(first["images"]) == 2, first  # the logo and the new mark
