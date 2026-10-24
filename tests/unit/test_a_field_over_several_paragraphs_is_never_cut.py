"""set_paragraph_text refuses a paragraph that is part of a field running over several paragraphs.

A field's result can run over several paragraphs: a table of contents, of
figures or of authorities, an index, or any field whose result holds
paragraph breaks. Rewriting one of its paragraphs cut the field. On a closed
file, rewriting the paragraph that holds the field's end took the end out, and
Word then showed the field's code as text (" QUOTE ..." before the first
line). On a document open in Word, rewriting the field's first paragraph
deleted the whole field, so the paragraphs after it went too and the answer
was ok; rewriting its last paragraph deleted them all and then failed with an
unhandled error, leaving the open document changed.

Now both routes refuse any paragraph of such a field, first, middle or last,
with nothing changed, and say how to change what the field shows. A field
that begins and ends inside one paragraph is still replaced with the rest of
the paragraph, as before. Made-up documents: built in code for the closed
file, and by Word itself in a private hidden Word of this test's own for the
open document (nothing touches a user's Word)."""

from __future__ import annotations

import os
import shutil
import types
import zipfile

import pytest

import corpus_shapes as cs
import hidden_word as hw
from word_mcp.com import callargs
from word_mcp import server as srv
from word_mcp.com import live_ops
from word_mcp.core.errors import WordMcpError

NEW = "A fresh made-up line."


def _r(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


def _fc(kind):
    return '<w:r><w:fldChar w:fldCharType="%s"/></w:r>' % kind


def _code(code):
    return '<w:r><w:instrText xml:space="preserve"> %s </w:instrText></w:r>' % code


SPAN = (cs.p("Intro line.")
        + "<w:p>%s%s%s%s</w:p>" % (_fc("begin"), _code('QUOTE "Alpha"'), _fc("separate"), _r("Alpha line"))
        + "<w:p>%s</w:p>" % _r("Beta line")
        + "<w:p>%s%s</w:p>" % (_r("Gamma line"), _fc("end"))
        + cs.p("Closing line."))

INSIDE = (cs.p("Intro line.")
          + "<w:p>%s%s%s%s%s%s</w:p>" % (_r("Today is "), _fc("begin"), _code("DATE"), _fc("separate"),
                                          _r("a made-up day"), _fc("end"))
          + cs.p("Closing line."))


def _texts(path):
    from word_mcp.core.package import DocxPackage
    from word_mcp.ops import read

    return [read.paragraph_text(el) for k, _i, el in read.body_items(DocxPackage(str(path))) if k == "paragraph"]


@pytest.mark.parametrize("index", [1, 2, 3])
def test_a_paragraph_of_a_field_over_several_paragraphs_refuses_on_the_closed_file(tmp_path, index):
    path = cs.build(tmp_path / "span.docx", SPAN)
    before = path.read_bytes()
    with pytest.raises(WordMcpError) as err:
        srv.set_paragraph_text(str(path), {"paragraph": index}, NEW, backup=False, live="off")
    msg = str(err.value)
    assert path.read_bytes() == before, "a refusal changes nothing"
    assert "field" in msg and "more than one paragraph" in msg and "Nothing was changed" in msg, msg


@pytest.mark.parametrize("index,old", [(0, "Intro line."), (4, "Closing line.")])
def test_the_paragraphs_around_it_are_still_replaced(tmp_path, index, old):
    path = cs.build(tmp_path / "span.docx", SPAN)
    out = srv.set_paragraph_text(str(path), {"paragraph": index}, NEW, backup=False, live="off")
    assert out["replaced_text"] == old
    texts = _texts(path)
    assert texts[index] == NEW and "Beta line" in texts
    with zipfile.ZipFile(path) as z:
        x = z.read("word/document.xml").decode("utf8")
    assert x.count('w:fldCharType="begin"') == x.count('w:fldCharType="end"') == 1


def test_a_field_inside_one_paragraph_is_still_replaced_with_it(tmp_path):
    path = cs.build(tmp_path / "inside.docx", INSIDE)
    out = srv.set_paragraph_text(str(path), {"paragraph": 1}, NEW, backup=False, live="off")
    assert out["replaced_text"] == "Today is a made-up day"
    assert _texts(path)[1] == NEW


# ------------------------------------------------------- a document open in Word (the live route)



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


@pytest.fixture(scope="module")
def word_span(word, tmp_path_factory):
    """Word's own document: a QUOTE field whose result Word holds as three paragraphs."""
    path = str(tmp_path_factory.mktemp("word_span") / "span.docx")
    d = word.app.Documents.Add()
    try:
        d.Content.Text = "Intro line.\rX\rClosing line."
        p = d.Paragraphs(2).Range
        f = d.Fields.Add(d.Range(p.Start, p.End - 1), -1, 'QUOTE "Alpha"', False)
        f.Result.Text = "Alpha line\rBeta line\rGamma line"
        d.RemovePersonalInformation = True
        callargs.call(d.SaveAs2, "Document.SaveAs2", FileName=path, FileFormat=16, AddToRecentFiles=False)
    finally:
        d.Close(0)
    assert _texts(path) == ["Intro line.", "Alpha line", "Beta line", "Gamma line", "Closing line."]
    return path


def _live(word, path, index):
    d = callargs.call(word.app.Documents.Open, "Documents.Open", FileName=path, ReadOnly=False, Visible=False, AddToRecentFiles=False)
    try:
        before = [p.Range.Text for p in d.Paragraphs]
        try:
            out = live_ops.replace_paragraph_text_body(index, NEW)(types.SimpleNamespace(doc=d, path=path))
            err = None
        except Exception as e:  # noqa: BLE001 - an unhandled error is the failure being tested
            out, err = None, e
        after = [p.Range.Text for p in d.Paragraphs]
        return out, err, before, after
    finally:
        d.Close(0)


@pytest.mark.timeout(300)
@pytest.mark.parametrize("index", [1, 2, 3])
@pytest.mark.hidden_word
@pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")
def test_on_a_document_open_in_word_each_paragraph_of_the_field_refuses(word, word_span, tmp_path, index):
    path = os.path.join(str(tmp_path), "live.docx")
    shutil.copyfile(word_span, path)
    out, err, before, after = _live(word, path, index)
    assert isinstance(err, WordMcpError), "expected a plain refusal, got %r (answer %r)" % (err, out)
    assert "more than one paragraph" in str(err) and "Nothing was changed" in str(err), str(err)
    assert after == before, "the open document changed: %r -> %r" % (before, after)


@pytest.mark.timeout(300)
@pytest.mark.hidden_word
@pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")
def test_on_a_document_open_in_word_the_closing_line_is_still_replaced(word, word_span, tmp_path):
    path = os.path.join(str(tmp_path), "live.docx")
    shutil.copyfile(word_span, path)
    out, err, before, after = _live(word, path, 4)
    assert err is None and out["replaced_text"] == "Closing line.", (err, out)
    assert [t for t in after if t.startswith(("Alpha", "Beta", "Gamma"))] == ["Alpha line\r", "Beta line\r",
                                                                              "Gamma line\r"]
