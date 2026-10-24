"""A paragraph number means the same paragraph on a closed file and on a document open in Word.

The file layer numbers a paragraph when it is a direct child of the document
body (ops/read.py body_items): a paragraph inside a block content control has
no number, and a paragraph of a field result has one. On a document open in
Word the live route guessed from Word's object model instead. It skipped
every table of contents or of figures as if a gallery control held it, but
Word writes a Table of Figures, and a table of contents inserted as a field,
as a bare field, which the file layer numbers. Word also hides a gallery's
control (a cover page, a bibliography) and misses a block control's first and
last paragraphs, so the live route numbered paragraphs the file layer does
not. An edit by paragraph number then changed a different paragraph and
answered ok.

Now the open document is numbered from Word's own XML of it, paragraph for
paragraph as the file layer numbers it, and an edit by number refuses when
that numbering cannot be proven to match the saved file (custom XML markup
Word drops when it opens a file, so its paragraphs gain numbers).

Every document is made up and built by Word itself, in a private hidden Word
of this test's own (hidden_word.HiddenWord); nothing touches a user's Word."""

from __future__ import annotations

import os
import re
import shutil
import types

import pytest

import corpus_shapes as cs
from word_mcp.com import callargs
import hidden_word as hw
from word_mcp.com import live_ops
from word_mcp.core.errors import WordMcpError
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")]

NEW = "A fresh made-up line."
WD_NORMAL, WD_H1, WD_TITLE = -1, -2, -63
MADE_UP = {"Author": "Robin Example", "Company": "Made-up Crates Ltd", "Title": "Made-up crate report",
           "Subject": "Made-up crates", "Keywords": "made-up", "Comments": "A made-up abstract about crates."}
REPORT = [("Made-up crate report", WD_TITLE), ("Intro line for the made-up report.", None),
          ("Packing", WD_H1), ("Packing text about made-up crates.", None),
          ("Loading", WD_H1), ("Loading text about made-up pallets.", None),
          ("Closing", WD_H1), ("Closing text for the made-up report.", None)]


@pytest.fixture(scope="module")
def word():
    w = hw.HiddenWord()
    try:
        d = w.app.Documents.Add()
        w._pin_pid(d)  # close() ends only this instance's own process
        d.Close(0)
        yield w
    finally:
        w.close()


def _new(app):
    """A new document whose properties are made up before anything is inserted (a cover page shows them)."""
    d = app.Documents.Add()
    for k, v in MADE_UP.items():
        try:
            d.BuiltInDocumentProperties(k).Value = v
        except Exception:
            pass
    return d


def _put(d, lines):
    d.Content.Text = "\r".join(t for t, _s in lines)
    for i, (_t, style) in enumerate(lines, 1):
        d.Paragraphs(i).Style = d.Styles(style if style is not None else WD_NORMAL)


def _empty_before(d, n):
    d.Paragraphs(n).Range.InsertParagraphBefore()
    p = d.Paragraphs(n)
    p.Style = d.Styles(WD_NORMAL)
    return d.Range(p.Range.Start, p.Range.Start)


def _building_block(app, type_index, name):
    app.Templates.LoadBuildingBlocks()
    for t in app.Templates:
        try:
            bbt = t.BuildingBlockTypes.Item(type_index)
        except Exception:
            continue
        for ci in range(1, bbt.Categories.Count + 1):
            cat = bbt.Categories.Item(ci)
            for ei in range(1, cat.BuildingBlocks.Count + 1):
                bb = cat.BuildingBlocks.Item(ei)
                if bb.Name == name:
                    return bb
    pytest.skip(f"Word's building block {name!r} is not installed here")


def _tof(app, d):
    d.Content.Text = "Made-up crate report\rList of figures follows.\rClosing words."
    for i in range(1, 4):
        d.Content.InsertParagraphAfter()
        r = d.Paragraphs(d.Paragraphs.Count).Range
        r.Text = "Made-up crate photo %d" % i
        r.InsertCaption(Label="Figure", Title=": made-up crate picture %d" % i, Position=1)
    d.TablesOfFigures.Add(Range=_empty_before(d, 3), Caption="Figure")
    d.TablesOfFigures(1).Update()


def _toc_field(app, d):
    _put(d, REPORT)
    d.TablesOfContents.Add(Range=_empty_before(d, 2), UseHeadingStyles=True, UpperHeadingLevel=1,
                           LowerHeadingLevel=3)
    d.TablesOfContents(1).Update()


def _toc_gallery(app, d):
    _put(d, REPORT)
    _building_block(app, 14, "Automatic Table 1").Insert(_empty_before(d, 2), True)
    d.TablesOfContents(1).Update()


def _cover(app, d):
    _put(d, REPORT)
    _building_block(app, 2, "Austin").Insert(d.Range(0, 0), True)


def _block_control(app, d):
    _put(d, REPORT)
    d.ContentControls.Add(0, d.Range(d.Paragraphs(4).Range.Start, d.Paragraphs(6).Range.End)).Title = "Block"


def _whole_line_control(app, d):
    _put(d, REPORT)
    p = d.Paragraphs(2).Range
    d.ContentControls.Add(1, d.Range(p.Start, p.End - 1)).Title = "Whole line"


def _text_box_and_note(app, d):
    _put(d, REPORT)
    s = d.Shapes.AddTextbox(1, 300, 200, 160, 80, d.Paragraphs(4).Range)
    s.TextFrame.TextRange.Text = "Box line one\rBox line two"
    p = d.Paragraphs(6).Range
    d.Footnotes.Add(Range=d.Range(p.End - 1, p.End - 1), Text="A made-up note.")


def _authorities(app, d):
    _put(d, [("Made-up brief", WD_TITLE), ("Authorities follow.", None),
             ("The court in Crate Co v. Example Pallets held the point.", None),
             ("Later, Crate Co v. Example Pallets was followed.", None), ("Closing words.", None)])
    for n in (3, 4):
        f = d.Paragraphs(n).Range.Duplicate
        f.Find.Execute(FindText="Crate Co v. Example Pallets")
        d.TablesOfAuthorities.MarkCitation(Range=f, ShortCitation="Crate Co v. Example Pallets",
                                           LongCitation="Crate Co v. Example Pallets, 1 Made-up 2 (2030)", Category=1)
    d.TablesOfAuthorities.Add(Range=_empty_before(d, 3), Category=0)
    d.TablesOfAuthorities(1).Update()


def _index(app, d):
    _put(d, [("Made-up handbook", WD_TITLE), ("Crates are stacked here.", None), ("Pallets are loaded there.", None),
             ("Index", WD_H1), ("Closing words.", None)])
    for n, word in ((2, "Crates"), (3, "Pallets")):
        f = d.Paragraphs(n).Range.Duplicate
        f.Find.Execute(FindText=word)
        d.Indexes.MarkEntry(Range=f, Entry=word)
    d.Indexes.Add(Range=_empty_before(d, 5))
    d.Indexes(1).Update()


def _source(tag, last, first, title):
    return ('<b:Source xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"><b:Tag>%s'
            "</b:Tag><b:SourceType>Book</b:SourceType><b:Author><b:Author><b:NameList><b:Person><b:Last>%s"
            "</b:Last><b:First>%s</b:First></b:Person></b:NameList></b:Author></b:Author><b:Title>%s</b:Title>"
            "<b:Year>2030</b:Year><b:City>Exampletown</b:City><b:Publisher>Made-up Press</b:Publisher></b:Source>"
            % (tag, last, first, title))


def _bibliography(app, d):
    _put(d, [("Made-up paper", WD_TITLE), ("Crates were counted.", None), ("Pallets were weighed.", None),
             ("Closing words.", None)])
    d.Bibliography.Sources.Add(_source("Exa30", "Example", "Robin", "Made-up Crate Handling"))
    p = d.Paragraphs(2).Range
    d.Fields.Add(d.Range(p.End - 2, p.End - 2), -1, r"CITATION Exa30 \l 1033 ", False)
    last = d.Paragraphs(d.Paragraphs.Count).Range
    d.Range(last.End - 1, last.End - 1).InsertParagraphAfter()
    end = d.Paragraphs(d.Paragraphs.Count).Range
    _building_block(app, 34, "Bibliography").Insert(d.Range(end.Start, end.Start), True)
    for f in d.Fields:
        f.Update()


SHAPES = {"table_of_figures": _tof, "toc_field": _toc_field, "toc_gallery": _toc_gallery, "cover_page": _cover,
          "block_control": _block_control, "whole_line_control": _whole_line_control,
          "text_box_and_note": _text_box_and_note, "authorities": _authorities, "index": _index,
          "bibliography": _bibliography}


@pytest.fixture(scope="module")
def made(word, tmp_path_factory):
    """Each shape, built and saved by Word itself (personal information removed)."""
    folder = tmp_path_factory.mktemp("word_made")
    out = {}
    for name, build in SHAPES.items():
        path = str(folder / (name + ".docx"))
        d = _new(word.app)
        try:
            build(word.app, d)
            d.RemovePersonalInformation = True
            callargs.call(d.SaveAs2, "Document.SaveAs2", FileName=path, FileFormat=16, AddToRecentFiles=False)
            out[name] = path
        except pytest.skip.Exception:
            out[name] = None
        finally:
            d.Close(0)
    return out


def _alnum(s):
    """Letters and digits only: the two routes write a note mark, a tab or a field's code differently (Word's
    text of a paragraph holds the code of a field that shows nothing, such as an index entry)."""
    s = re.sub("\x13[^\x13\x14\x15]*\x15", "", s)  # a field that shows nothing: its code
    s = re.sub("\x13[^\x13\x14\x15]*\x14", "", s)  # a field's code before its result
    return "".join(ch for ch in re.sub(r"\[(?:fn|en):\d+\]", "", s) if ch.isalnum())


def _file_texts(path):
    return [read.paragraph_text(el) for k, _i, el in read.body_items(DocxPackage(path)) if k == "paragraph"]


def _copy(path, tmp_path, name):
    dst = os.path.join(str(tmp_path), name)
    shutil.copyfile(path, dst)
    return dst


@pytest.mark.timeout(300)
@pytest.mark.parametrize("shape", sorted(SHAPES))
def test_the_open_document_numbers_its_paragraphs_as_the_file_does(word, made, shape, tmp_path):
    if made[shape] is None:
        pytest.skip("this Word has no such building block")
    path = _copy(made[shape], tmp_path, shape + ".docx")
    file_texts = _file_texts(path)
    d = callargs.call(word.app.Documents.Open, "Documents.Open", FileName=path, ReadOnly=True, Visible=False, AddToRecentFiles=False)
    try:
        live = [live_ops._para_text(p) for p in live_ops._body_paragraphs(d)]
    finally:
        d.Close(0)
    assert [_alnum(t) for t in live] == [_alnum(t) for t in file_texts], (
        "paragraph numbers differ between the open document and the file:\nlive %r\nfile %r" % (live, file_texts))


@pytest.mark.timeout(300)
@pytest.mark.parametrize("shape,target", [
    ("table_of_figures", "Made-up crate photo 2"),
    ("toc_field", "Loading text about made-up pallets."),
    ("cover_page", "Packing text about made-up crates."),
    ("block_control", "Closing text for the made-up report."),
    ("whole_line_control", "Packing text about made-up crates."),
    ("authorities", "Closing words."),
    ("index", "Closing words."),
])
def test_an_edit_by_number_changes_the_paragraph_the_file_numbers(word, made, shape, target, tmp_path):
    if made[shape] is None:
        pytest.skip("this Word has no such building block")
    path = _copy(made[shape], tmp_path, shape + ".docx")
    index = _file_texts(path).index(target)
    d = callargs.call(word.app.Documents.Open, "Documents.Open", FileName=path, ReadOnly=False, Visible=False, AddToRecentFiles=False)
    try:
        before = [p.Range.Text.rstrip("\r") for p in d.Paragraphs]
        out = live_ops.replace_paragraph_text_body(index, NEW)(types.SimpleNamespace(doc=d, path=path))
        after = [p.Range.Text.rstrip("\r") for p in d.Paragraphs]
    finally:
        d.Close(0)
    assert out["replaced_text"] == target, "paragraph %d on the open document was %r, not the file's %r" % (
        index, out["replaced_text"], target)
    assert target not in after and NEW in after
    changed = [b for b, a in zip(before, after) if b != a]
    assert changed == [target], "other paragraphs changed: %r" % changed


def _custom_xml_doc(path):
    """Paragraph 1 of the file sits inside block custom XML markup, which Word drops when it opens the file."""
    body = (cs.p("First made-up line.")
            + '<w:customXml w:uri="urn:sample:order" w:element="note">' + cs.p("Line in custom markup.")
            + "</w:customXml>" + cs.p("Second made-up line.") + cs.p("Third made-up line."))
    return str(cs.build(path, body))


@pytest.mark.timeout(300)
def test_an_edit_by_number_refuses_when_word_numbers_the_saved_file_differently(word, tmp_path):
    path = _custom_xml_doc(tmp_path / "custom_markup.docx")
    texts = _file_texts(path)
    assert texts == ["First made-up line.", "Second made-up line.", "Third made-up line."]
    index = texts.index("Second made-up line.")
    d = callargs.call(word.app.Documents.Open, "Documents.Open", FileName=path, ReadOnly=False, Visible=False, AddToRecentFiles=False)
    try:
        before = [p.Range.Text.rstrip("\r") for p in d.Paragraphs]
        try:
            out = live_ops.replace_paragraph_text_body(index, NEW)(types.SimpleNamespace(doc=d, path=path))
            err = None
        except WordMcpError as e:
            out, err = None, e
        after = [p.Range.Text.rstrip("\r") for p in d.Paragraphs]
    finally:
        d.Close(0)
    if out is not None:  # an edit may go ahead only on the file's own paragraph
        assert out["replaced_text"] == "Second made-up line.", out
    else:
        assert after == before, "a refusal changes nothing"
        assert "save" in str(err).lower() and "nothing was changed" in str(err).lower(), str(err)


def _field_link_doc(path):
    """A line whose link is a HYPERLINK field in the file: Word holds it as a link element once it opens the
    file, so the two readings write the line differently."""
    link = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> HYPERLINK '
            '"https://www.example.com/hours" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            '<w:r><w:t>opening hours</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')
    body = (cs.p("First made-up line.") + '<w:p><w:r><w:t xml:space="preserve">Hours: </w:t></w:r>%s</w:p>' % link
            + cs.p("Last made-up line."))
    return str(cs.build(path, body))


@pytest.mark.timeout(300)
def test_a_saved_line_whose_link_word_writes_the_other_way_still_takes_an_edit(word, tmp_path):
    path = _field_link_doc(tmp_path / "field_link.docx")
    d = callargs.call(word.app.Documents.Open, "Documents.Open", FileName=path, ReadOnly=False, Visible=False, AddToRecentFiles=False)
    try:
        assert d.Saved
        out = live_ops.replace_paragraph_text_body(1, NEW)(types.SimpleNamespace(doc=d, path=path))
        after = [p.Range.Text.rstrip("\r") for p in d.Paragraphs]
    finally:
        d.Close(0)
    assert out["replaced_text"].startswith("Hours: "), out
    assert after == ["First made-up line.", NEW, "Last made-up line."], after
