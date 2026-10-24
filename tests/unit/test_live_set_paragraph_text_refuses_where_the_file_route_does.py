"""On a document open in Word, set_paragraph_text refuses exactly where it refuses on the closed file.

The closed-file route refuses a paragraph that holds something a rewrite
would leave beside the new text or lose: a content control (one inside a text
box too), a text box, a simple field, an equation, a smart tag, custom XML, or
text deleted or moved with Track Changes on. On a document open in Word the
live route checked only for controls in the paragraph's own text, so a
paragraph that anchors a text box was rewritten and the text box deleted with
its text and any control in it, and an equation was replaced, each with an ok
answer.

Now the live route runs the closed route's own check on Word's XML of the open
paragraph, so both routes give the same answer, in the same words, and a
refusal changes nothing in Word. Plain paragraphs are still replaced on both.

Every document is made up and built by Word itself, in a private hidden Word
of this test's own (hidden_word.HiddenWord); nothing touches a user's Word."""

from __future__ import annotations

import os
import shutil
import types

import pytest

import hidden_word as hw
from word_mcp.com import callargs
from word_mcp import server as srv
from word_mcp.com import live_ops
from word_mcp.core.errors import WordMcpError
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")]

NEW = "A fresh made-up line."
WD_NORMAL = -1
LINES = ["Made-up crate report", "Intro line for the made-up report.", "Packing text about made-up crates.",
         "Loading text about made-up pallets.", "Closing text for the made-up report."]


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
    d = app.Documents.Add()
    for k, v in {"Author": "Robin Example", "Company": "Made-up Crates Ltd"}.items():
        try:
            d.BuiltInDocumentProperties(k).Value = v
        except Exception:
            pass
    d.Content.Text = "\r".join(LINES)
    for i in range(1, len(LINES) + 1):
        d.Paragraphs(i).Style = d.Styles(WD_NORMAL)
    return d


def _text_box(app, d):
    s = d.Shapes.AddTextbox(1, 300, 200, 160, 80, d.Paragraphs(3).Range)
    s.TextFrame.TextRange.Text = "Box line one\rBox line two"


def _text_box_with_control(app, d):
    s = d.Shapes.AddTextbox(1, 300, 200, 160, 80, d.Paragraphs(3).Range)
    s.TextFrame.TextRange.Text = "Box line one\rBox line two"
    r = s.TextFrame.TextRange.Paragraphs(1).Range.Duplicate
    r.MoveEnd(1, -1)  # leave the paragraph mark out
    r.ContentControls.Add(1).Title = "Box control"


def _equation(app, d):
    p = d.Paragraphs(3).Range
    r = d.Range(p.Start, p.End - 1)
    r.Text = "a+b=c"
    r = d.Range(p.Start, p.Start + 5)
    r.OMaths.Add(r)
    d.Paragraphs(3).Range.OMaths(1).BuildUp()


def _plain(app, d):
    pass


SHAPES = {"text_box": _text_box, "text_box_with_control": _text_box_with_control, "equation": _equation,
          "plain": _plain}


@pytest.fixture(scope="module")
def made(word, tmp_path_factory):
    folder = tmp_path_factory.mktemp("word_made_spt")
    out = {}
    for name, build in SHAPES.items():
        path = str(folder / (name + ".docx"))
        d = _new(word.app)
        try:
            build(word.app, d)
            d.RemovePersonalInformation = True
            callargs.call(d.SaveAs2, "Document.SaveAs2", FileName=path, FileFormat=16, AddToRecentFiles=False)
        finally:
            d.Close(0)
        out[name] = path
    return out


def _copy(path, tmp_path, name):
    dst = os.path.join(str(tmp_path), name)
    shutil.copyfile(path, dst)
    return dst


def _closed(path):
    before = open(path, "rb").read()
    try:
        out = srv.set_paragraph_text(path, {"paragraph": 2}, NEW, backup=False, live="off")
        return out, None
    except WordMcpError as e:
        assert open(path, "rb").read() == before, "a refusal changes nothing"
        return None, str(e)


def _live(word, path):
    d = callargs.call(word.app.Documents.Open, "Documents.Open", FileName=path, ReadOnly=False, Visible=False, AddToRecentFiles=False)
    try:
        shapes0, controls0 = d.Shapes.Count, sum(1 for _ in _all_controls(d))
        texts0 = [p.Range.Text for p in d.Paragraphs]
        try:
            out = live_ops.replace_paragraph_text_body(2, NEW)(types.SimpleNamespace(doc=d, path=path))
            err = None
        except WordMcpError as e:
            out, err = None, str(e)
        state = {"shapes": (shapes0, d.Shapes.Count), "controls": (controls0, sum(1 for _ in _all_controls(d))),
                 "texts_same": texts0 == [p.Range.Text for p in d.Paragraphs]}
        return out, err, state
    finally:
        d.Close(0)


def _all_controls(d):
    """Content controls in every story, text boxes included."""
    for story in d.StoryRanges:
        s = story
        while s is not None:
            for cc in s.ContentControls:
                yield cc
            try:
                s = s.NextStoryRange
            except Exception:
                break


@pytest.mark.timeout(300)
@pytest.mark.parametrize("shape,refused", [("text_box", "text box"), ("text_box_with_control", "content control"),
                                           ("equation", "equation"), ("plain", None)])
def test_the_open_document_answers_as_the_closed_file_does(word, made, shape, refused, tmp_path):
    closed_out, closed_err = _closed(_copy(made[shape], tmp_path, "closed.docx"))
    live_out, live_err, state = _live(word, _copy(made[shape], tmp_path, "live.docx"))
    if refused is None:
        assert closed_err is None and live_err is None, (closed_err, live_err)
        assert closed_out["replaced_text"] == live_out["replaced_text"] == LINES[2]
        return
    assert closed_err and refused in closed_err, closed_err
    assert live_err == closed_err, "the routes answer differently:\nlive   %r\nclosed %r" % (live_err, closed_err)
    assert live_out is None
    assert state["shapes"][0] == state["shapes"][1], "the text box was deleted: %r" % (state,)
    assert state["controls"][0] == state["controls"][1], "a content control was deleted: %r" % (state,)
    assert state["texts_same"], "the open document changed"
