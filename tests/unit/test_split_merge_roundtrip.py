"""Split a document, merge the parts back, and it must be the same document.

A long manuscript once came back several pages longer, with blank pages,
the roman front matter lost, no page number on the body and the body in
the front matter's 1.5 in margin. These tests pin each piece of the fix in file
mode, and test_written_files_render_in_word.py runs a synthetic round trip in
Word.

split_document now writes each part so it starts, ends and numbers the way
its text did in the source: a part that begins in the middle of a source
section continues that section's page numbers and starts on a new page
only when the source did (the page break that did it moves into the
section start), and no part ends in an empty section."""

from __future__ import annotations

import zipfile
from pathlib import Path

import docx
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_BREAK
from docx.shared import Inches
from lxml import etree

import family_harness as fh

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    assert not err, payload
    return payload


def thesis(path: Path) -> str:
    """Front matter in its own roman section (1.5 in margin) holding an
    'Abstract' heading, then a body section (1 in, decimal from 1) with four
    chapters that start a new page four different ways: after the section
    break, with a page break at the start of the heading, after a paragraph
    holding only a page break, and by page-break-before on the heading."""
    d = docx.Document()
    d.sections[0].left_margin = Inches(1.5)
    d.add_paragraph("Title page")
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    d.add_heading("Abstract", level=1)
    d.add_paragraph("Abstract text. " * 40)
    body = d.add_section(WD_SECTION.NEW_PAGE)
    body.left_margin = Inches(1)
    d.add_heading("Chapter 1", level=1)
    for _ in range(6):
        d.add_paragraph("Chapter one text. " * 60)
    h2 = d.add_heading("", level=1)
    h2.add_run().add_break(WD_BREAK.PAGE)
    h2.add_run("Chapter 2")
    for _ in range(5):
        d.add_paragraph("Chapter two text. " * 60)
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    d.add_heading("Chapter 3", level=1)
    for _ in range(5):
        d.add_paragraph("Chapter three text. " * 60)
    h4 = d.add_heading("Chapter 4", level=1)
    h4.paragraph_format.page_break_before = True
    for _ in range(4):
        d.add_paragraph("Chapter four text. " * 60)
    d.save(path)
    f = str(path)
    call("word_structure", "set_page_numbers", file_path=f, section=0, position="footer",
         format={"number_format": "lowerRoman", "start_at": 1})
    call("word_structure", "set_page_numbers", file_path=f, section=1, position="footer",
         format={"number_format": "decimal", "start_at": 1})
    return f


def sect_props(path: str) -> list[dict]:
    with zipfile.ZipFile(path) as z:
        body = etree.fromstring(z.read("word/document.xml")).find(W + "body")
    sps = [p.find(f"{W}pPr/{W}sectPr") for p in body.findall(W + "p")
           if p.find(f"{W}pPr/{W}sectPr") is not None] + [body.find(W + "sectPr")]
    out = []
    for sp in sps:
        pg = sp.find(W + "pgNumType")
        t = sp.find(W + "type")
        out.append({"start": pg.get(W + "start") if pg is not None else None,
                    "fmt": pg.get(W + "fmt") if pg is not None else None,
                    "type": t.get(W + "val") if t is not None else None,
                    "left": sp.find(W + "pgMar").get(W + "left")})
    return out


def paragraphs(path: str) -> list[etree._Element]:
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read("word/document.xml")).find(W + "body").findall(W + "p")


def page_breaks(p) -> int:
    return sum(1 for br in p.iter(W + "br") if br.get(W + "type") == "page")


def split(tmp_path) -> tuple[str, list[str], dict]:
    f = thesis(tmp_path / "thesis.docx")
    out = call("word_document", "split_document", file_path=f, output_dir=str(tmp_path / "parts"),
               level=1)
    files = [x["file"] for x in out["files"]]
    return f, files, out


def test_parts_that_continue_a_section_continue_its_numbers_and_start_as_the_source_did(tmp_path):
    _f, files, out = split(tmp_path)
    names = [Path(x).name for x in files]
    assert names[:2] == ["00_front_matter.docx", "01_Abstract.docx"], names
    by = {Path(x).stem: sect_props(x) for x in files}
    # the Abstract continues the roman front-matter section, on a new page
    assert by["01_Abstract"] == [{"start": None, "fmt": "lowerRoman", "type": "nextPage",
                                  "left": "2160"}], by["01_Abstract"]
    # Chapter 1 starts the body section: kept exactly (decimal from 1)
    assert by["02_Chapter 1"][0]["start"] == "1" and by["02_Chapter 1"][0]["left"] == "1440"
    # Chapters 2-4 continue the body section on a new page, whichever way
    # the source started that page
    for stem in ("03_Chapter 2", "04_Chapter 3", "05_Chapter 4"):
        assert by[stem] == [{"start": None, "fmt": "decimal", "type": "nextPage",
                             "left": "1440"}], (stem, by[stem])
    assert [x.get("continues_page_numbers") for x in out["files"]] == \
        [None, True, None, True, True, True]


def test_no_part_keeps_a_page_break_that_moved_into_its_section_start(tmp_path):
    _f, files, _ = split(tmp_path)
    by = {Path(x).stem: paragraphs(x) for x in files}
    assert page_breaks(by["03_Chapter 2"][0]) == 0  # was at the start of its heading
    assert all(page_breaks(p) == 0 for p in by["03_Chapter 2"][-1:])  # Chapter 3's break left
    assert page_breaks(by["00_front_matter"][-1]) == 0  # the Abstract's page break
    # text is all still there
    text = "".join(t.text or "" for p in by["03_Chapter 2"] for t in p.iter(W + "t"))
    assert text.startswith("Chapter 2") and text.count("Chapter two text.") == 300


def test_no_part_ends_in_an_empty_section(tmp_path):
    _f, files, _ = split(tmp_path)
    for f in files:
        ps = paragraphs(f)
        assert ps[-1].find(f"{W}pPr/{W}sectPr") is None, f  # the last section has content
