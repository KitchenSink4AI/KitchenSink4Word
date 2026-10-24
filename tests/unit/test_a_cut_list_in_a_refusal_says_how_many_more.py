"""A refusal that lists the document's styles says when the list is cut.

An unknown style name is refused with the style IDs the document has, but the
list stopped at 30 with no word that more exist, so on a document with more
styles the refusal read as if those were all of them. It now says how many
more there are and where to see every one (get_styles); the same for the
set_style step of apply_edits.

Made-up documents only."""

from __future__ import annotations

import zipfile

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.errors import WordMcpError


def _styles(n):
    own = "".join('<w:style w:type="paragraph" w:styleId="Sample%02d"><w:name w:val="Sample %02d"/>'
                  '<w:basedOn w:val="Normal"/></w:style>' % (i, i) for i in range(1, n + 1))
    return ('<w:styles xmlns:w="%s"><w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
            '<w:name w:val="Normal"/></w:style>%s</w:styles>' % (cs.W, own))


def _doc(tmp_path, n):
    path = cs.build(tmp_path / ("styles%d.docx" % n), cs.p("A made-up line.") + cs.p("Another made-up line."))
    with zipfile.ZipFile(path) as z:
        parts = {name: z.read(name) for name in z.namelist()}
    parts["word/styles.xml"] = (cs.DECL + _styles(n)).encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def test_apply_style_says_how_many_styles_the_list_leaves_out(tmp_path):
    path = _doc(tmp_path, 40)
    with pytest.raises(WordMcpError) as err:
        srv.apply_style(str(path), "Missing Look", range={"start": 0, "end": 0}, backup=False)
    msg = str(err.value)
    assert "and 11 more" in msg and "get_styles" in msg      # 41 styles: Normal and 40 made-up


def test_a_short_list_is_given_whole(tmp_path):
    path = _doc(tmp_path, 5)
    with pytest.raises(WordMcpError) as err:
        srv.apply_style(str(path), "Missing Look", range={"start": 0, "end": 0}, backup=False)
    assert "more" not in str(err.value).split("Available", 1)[1]


def test_apply_edits_set_style_says_so_too(tmp_path):
    import re

    path = _doc(tmp_path, 40)
    view = srv.get_document_view(str(path))
    anchor = re.search(r"\[([0-9a-f]+)\] A made-up line", view["view"]).group(1)
    with pytest.raises(WordMcpError) as err:
        srv.apply_edits(str(path), [{"op": "set_style", "anchor": anchor, "style": "Missing Look"}], backup=False)
    assert "and 11 more" in str(err.value)
