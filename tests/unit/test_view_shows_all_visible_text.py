"""get_document_view shows the text Word shows.

The view is the recommended low-token orientation read, and it dropped
visible text: words inside a bidirectional embedding or override (w:dir,
w:bdo), the base text of a ruby (phonetic guide), and every paragraph of a
block-level content control other than a table of contents (a form section,
a bibliography), which appeared with no stub at all.

Made-up document only."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import view

BODY = (
    '<w:p><w:r><w:t xml:space="preserve">Start </w:t></w:r><w:dir w:val="rtl"><w:r>'
    '<w:t xml:space="preserve">embedded words</w:t></w:r></w:dir><w:r><w:t xml:space="preserve"> then </w:t>'
    '</w:r><w:bdo w:val="rtl"><w:r><w:t xml:space="preserve">override words</w:t></w:r></w:bdo></w:p>'
    '<w:p><w:r><w:t xml:space="preserve">Ruby: </w:t></w:r><w:r><w:ruby><w:rubyPr><w:rubyAlign '
    'w:val="distributeSpace"/><w:hps w:val="10"/><w:hpsRaise w:val="18"/><w:hpsBaseText w:val="21"/>'
    '<w:lid w:val="ja-JP"/></w:rubyPr><w:rt><w:r><w:t>みなと</w:t></w:r></w:rt><w:rubyBase><w:r>'
    '<w:t>港</w:t></w:r></w:rubyBase></w:ruby></w:r><w:r><w:t xml:space="preserve"> base text.</w:t></w:r></w:p>'
    '<w:sdt><w:sdtPr><w:id w:val="70"/></w:sdtPr><w:sdtContent>'
    + cs.p("Paragraph inside a block content control.")
    + '</w:sdtContent></w:sdt>' + cs.p("Closing paragraph."))


def _view(tmp_path, **kw):
    return view.get_document_view(DocxPackage(cs.build(tmp_path / "view.docx", BODY)), **kw)["view"]


def test_bidirectional_runs_are_shown(tmp_path):
    text = _view(tmp_path)
    assert "Start embedded words then override words" in text


def test_ruby_base_text_is_shown(tmp_path):
    assert "Ruby: 港 base text." in _view(tmp_path)


def test_a_content_control_paragraph_is_shown_in_its_place(tmp_path):
    lines = _view(tmp_path).splitlines()
    i = next(n for n, line in enumerate(lines) if "Paragraph inside a block content control." in line)
    assert "base text." in lines[i - 1] and "Closing paragraph." in lines[i + 1]
    assert lines[i].startswith("[control] ")
