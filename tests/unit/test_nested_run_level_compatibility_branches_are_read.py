"""An mc:AlternateContent inside the branch of another one, in a run, reads
through the branch Word shows at every level. Only the first level was
opened, so a nested Choice or Fallback read as nothing ("Start  End").

Made-up documents only."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read, stats, view

MC = cs.MC
KNOWN = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
UNKNOWN = 'xmlns:q="urn:synthetic:unknown"'


def _t(text):
    return '<w:t xml:space="preserve">%s</w:t>' % text


def _alt(*branches):
    return '<mc:AlternateContent xmlns:mc="%s">%s</mc:AlternateContent>' % (MC, "".join(branches))


def _choice(requires, ns, inner):
    return '<mc:Choice xmlns:mc="%s" Requires="%s" %s>%s</mc:Choice>' % (MC, requires, ns, inner)


def _fallback(inner):
    return '<mc:Fallback xmlns:mc="%s">%s</mc:Fallback>' % (MC, inner)


def _para(inner):
    return '<w:p><w:r>%s</w:r><w:r>%s</w:r><w:r>%s</w:r></w:p>' % (_t("Start "), inner, _t(" End"))


BODY = (
    # nested in a Fallback: the inner Fallback shows
    _para(_alt(_choice("q", UNKNOWN, _t("HIDDEN-1")),
                _fallback(_alt(_choice("q", UNKNOWN, _t("HIDDEN-2")), _fallback(_t("INNER-SHOWN"))))))
    # nested in an understood Choice: the inner understood Choice shows
    + _para(_alt(_choice("w14", KNOWN, _alt(_choice("w14", KNOWN, _t("INNER-KNOWN")), _fallback(_t("INNER-FB")))),
                 _fallback(_t("OUTER-FB"))))
    # text beside a nested block in the same branch keeps its order; three levels deep
    + _para(_alt(_choice("w14", KNOWN, _t("a-") + _alt(_choice("w14", KNOWN,
                                                              _t("b-") + _alt(_choice("w14", KNOWN, _t("c-")),
                                                                              _fallback(_t("C-FB"))) + _t("-d")),
                                                       _fallback(_t("B-FB"))) + _t("-e")),
                 _fallback(_t("A-FB"))))
)

WANT = ["Start INNER-SHOWN End", "Start INNER-KNOWN End", "Start a-b-c--d-e End"]


def _pkg(tmp_path):
    return DocxPackage(cs.build(tmp_path / "nested.docx", BODY))


def test_get_text_reads_the_innermost_shown_branch(tmp_path):
    assert [p["text"] for p in read.get_paragraphs(_pkg(tmp_path))] == WANT


def test_the_view_and_find_text_read_it_the_same_way(tmp_path):
    pkg = _pkg(tmp_path)
    shown = view.get_document_view(pkg)["view"]
    for want in WANT:
        assert want in shown
    assert "HIDDEN" not in shown and "-FB" not in shown
    assert len(read.find_text(pkg, "INNER-KNOWN")) == 1
    assert read.find_text(pkg, "INNER-FB") == []


def test_the_word_count_counts_the_nested_text(tmp_path):
    assert stats.word_count(_pkg(tmp_path))["totals"]["words"] == 3 + 3 + 3
