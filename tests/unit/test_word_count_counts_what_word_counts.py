"""File-mode word_count counts what Word counts.

The help says file mode and Word "can differ slightly"; on the corpus they
differed by half. Three causes:
- text inside block-level content controls (a table of contents, a
  bibliography, a form section) was not counted;
- heading text was left out of the totals, with nothing saying so;
- text marked with an East Asian language, which Word counts one word per
  CJK character, had no total comparable with Word's.

Made-up document: a heading of 3 words, a body paragraph of 6, a paragraph
of 6 in a block control; CJK text marked and not marked as Japanese."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import stats

SDT = '<w:sdt><w:sdtPr><w:id w:val="72"/></w:sdtPr><w:sdtContent>%s</w:sdtContent></w:sdt>'


def _count(tmp_path, body):
    return stats.word_count(DocxPackage(cs.build(tmp_path / "count.docx", body)))


def test_heading_and_content_control_words_are_counted(tmp_path):
    body = ('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Heading words here</w:t></w:r></w:p>'
            + cs.p("Plain body text has six words.") + SDT % cs.p("Six words inside a block control."))
    out = _count(tmp_path, body)
    assert out["totals"]["words"] == 3 + 6 + 6
    # a section still counts the words under its heading, not the heading
    assert out["sections"][0]["words"] == 12


def test_cjk_text_marked_east_asian_counts_each_character_as_word_does(tmp_path):
    """Measured in Word: "Mixed 第3四半期の出荷数 text." is 3 words unmarked (or
    marked only in the document defaults) and 11 when its run carries
    w:lang w:eastAsia="ja-JP" (each CJK character a word)."""
    text = "Mixed 第3四半期の出荷数 text."
    plain = _count(tmp_path, cs.p(text))["totals"]
    assert plain["words"] == 3 and "words_like_word" not in plain
    marked = _count(tmp_path, '<w:p><w:r><w:rPr><w:lang w:val="en-US" w:eastAsia="ja-JP"/></w:rPr>'
                              '<w:t xml:space="preserve">%s</w:t></w:r></w:p>' % text)["totals"]
    assert marked["words"] == 3
    assert marked["words_like_word"] == 11
