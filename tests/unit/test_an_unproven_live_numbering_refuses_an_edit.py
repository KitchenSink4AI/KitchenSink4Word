"""An edit by paragraph number on a document open in Word refuses when the numbering is not proven.

The live route numbers an open document's paragraphs from Word's own XML of
it, which lines up with Word's paragraphs one for one. When Word gives no XML,
or the XML does not line up, the numbers are only a guess from Word's object
model, which misses some content controls and counts some fields wrongly
(made-up documents in test_live_paragraph_numbers_match_the_file.py). An edit
by number then refuses with nothing changed, instead of changing whichever
paragraph the guess names, and says how to go on. Reads still answer.

No Word here: a made-up stand-in for an open document that gives no XML."""

from __future__ import annotations

import types

import pytest

from word_mcp.com import live_ops
from word_mcp.core.errors import WordMcpError


class _Range:
    def __init__(self, start, end, text):
        self.Start, self.End, self.Text = start, end, text
        self.Revisions = types.SimpleNamespace(Count=0)
        self.ContentControls = []
        self.Fields = []
        self.ParentContentControl = None

    def Information(self, _what):
        return False


class _Paragraph:
    def __init__(self, start, text):
        self.Range = _Range(start, start + len(text) + 1, text + "\r")


class _Paragraphs(list):
    @property
    def Count(self):
        return len(self)

    def __call__(self, k):
        return self[k - 1]


class _NoXmlDoc:
    """An open document Word gives no XML of (both ways of asking fail)."""

    Saved = False
    TrackRevisions = False

    def __init__(self, texts):
        ps, pos = [], 0
        for t in texts:
            ps.append(_Paragraph(pos, t))
            pos += len(t) + 1
        self.Paragraphs = _Paragraphs(ps)
        self.Content = types.SimpleNamespace(WordOpenXML=None)

    @property
    def WordOpenXML(self):
        raise RuntimeError("Word gave no XML")

    def Range(self, start, end):
        return _Range(start, end, "Second made-up line.")


TEXTS = ["First made-up line.", "Second made-up line.", "Third made-up line."]


def test_reads_still_answer_but_the_numbering_is_marked_unproven():
    paras = live_ops._body_paragraphs(_NoXmlDoc(TEXTS))
    assert len(paras) == 3
    assert paras.proven is False and "no XML" in paras.why


def test_an_edit_by_number_refuses_and_changes_nothing(monkeypatch):
    written = []
    monkeypatch.setattr(live_ops, "_assign_text", lambda rng, text: written.append(text))
    body = live_ops.replace_paragraph_text_body(1, "A fresh made-up line.")
    with pytest.raises(WordMcpError) as err:
        body(types.SimpleNamespace(doc=_NoXmlDoc(TEXTS), path=None))
    msg = str(err.value)
    assert not written, "nothing in the open document changes"
    assert "Nothing was changed" in msg and "search_and_replace" in msg, msg


@pytest.mark.parametrize("make", [
    lambda: live_ops.delete_paragraphs_body(1),
    lambda: live_ops.insert_paragraphs_body([{"text": "A new made-up line."}], after_index=1),
    lambda: live_ops.format_text_body({"bold": True}, paragraph_index=1),
    lambda: live_ops.set_paragraph_format_body([1], {"alignment": "center"}),
])
def test_every_edit_by_number_refuses_the_same_way(monkeypatch, make):
    monkeypatch.setattr(live_ops, "_assign_text", lambda rng, text: pytest.fail("wrote " + text))
    monkeypatch.setattr(live_ops, "insert_text_chunked", lambda rng, text: pytest.fail("inserted " + text))
    monkeypatch.setattr(live_ops, "_track_guard", lambda *a, **k: False)
    monkeypatch.setattr(live_ops, "_apply_char_formatting", lambda *a, **k: pytest.fail("formatted"))
    with pytest.raises(WordMcpError) as err:
        make()(types.SimpleNamespace(doc=_NoXmlDoc(TEXTS), path=None))
    assert "cannot be matched" in str(err.value), str(err.value)
