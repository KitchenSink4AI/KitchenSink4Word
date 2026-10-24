"""Rejecting tracked paragraph insertions leaves the paragraphs as they were.

A paragraph whose mark is a tracked insertion joins the paragraph after it
when the insertion is rejected, and the joined paragraph keeps that next
paragraph's mark, so its formatting too (Word keeps the surviving mark's
properties). Two inserted paragraphs in a row used to leave an empty
paragraph behind: the first rejection joined the second paragraph into the
first and dropped the second paragraph's own inserted mark with it.
"""

from __future__ import annotations

import shutil
from pathlib import Path

import tracked_docs as td
from word_mcp import server as srv
from word_mcp.core.package import DocxPackage, qn


def _texts(path) -> list[str]:
    return [p["text"] for p in srv.get_text(str(path), live="off")]


def _styles(path) -> list[str | None]:
    out = []
    for p in DocxPackage(str(path)).body().findall(qn("w:p")):
        ps = p.find(f"{qn('w:pPr')}/{qn('w:pStyle')}")
        out.append(ps.get(qn("w:val")) if ps is not None else None)
    return out


def _resolved(path, action: str) -> Path:
    copy = Path(str(path) + f".{action}.docx")
    shutil.copyfile(path, copy)
    srv.resolve_revisions(str(copy), action, backup=False)
    return copy


def test_two_inserted_paragraphs_in_a_row_reject_cleanly(tmp_path):
    f = td.make(tmp_path / "two.docx", td.run("A"), td.run("B"))
    srv.insert_paragraphs(f, [{"text": "N1"}, {"text": "N2"}], location={"paragraph": 0},
                          track=True, author="Pat Lee", backup=False)
    assert _texts(f) == ["A", "N1", "N2", "B"]
    assert _texts(_resolved(f, "reject")) == ["A", "B"]
    assert _texts(_resolved(f, "accept")) == ["A", "N1", "N2", "B"]


def test_three_inserted_paragraphs_reject_cleanly_and_are_counted_once(tmp_path):
    f = td.make(tmp_path / "three.docx", td.run("A"), td.run("B"))
    srv.insert_paragraphs(f, [{"text": "N1"}, {"text": "N2"}, {"text": "N3"}],
                          location={"paragraph": 0}, track=True, author="Pat Lee", backup=False)
    copy = Path(str(f) + ".r.docx")
    shutil.copyfile(f, copy)
    out = srv.resolve_revisions(str(copy), "reject", backup=False)
    assert _texts(copy) == ["A", "B"]
    # three content insertions and three paragraph marks
    assert out["revisions_resolved"] == 6


def test_the_paragraph_after_a_rejected_heading_keeps_its_own_style(tmp_path):
    f = td.make(tmp_path / "h.docx", td.run("Intro"), td.run("Body text."))
    srv.insert_paragraphs(f, [{"text": "New heading", "heading_level": 1}],
                          location={"paragraph": 0}, track=True, author="Pat Lee", backup=False)
    before = _styles(f)
    assert before[1] is not None and before[2] is None
    rejected = _resolved(f, "reject")
    assert _texts(rejected) == ["Intro", "Body text."]
    assert _styles(rejected) == [None, None]
