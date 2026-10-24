"""A move-from mark inside a move-to mark is read and resolved as Word does.

A round trip through another editor writes text that was added and then
removed as a w:moveFrom inside a w:moveTo, with no move range markers. Word
ignores the inner mark: it counts one revision (the move-to), shows the
text, keeps it on Accept All and drops it on Reject All (measured in Word on
made-up files). The product read the inner mark as text moved away: get_text
left the words out, the change list had two entries, and Accept All deleted
the words Word keeps. A move-from inside an insertion and a proper move with
its range markers stay as they were, and as Word resolves them.

Made-up documents only."""

from __future__ import annotations

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read

A = 'w:author="Sample Editor" w:date="2026-01-05T10:00:00Z"'
B = 'w:author="Sample Reviser" w:date="2026-01-06T10:00:00Z"'


def t(text):
    return '<w:r><w:t xml:space="preserve">%s</w:t></w:r>' % text


MOVE_TO_MOVE_FROM = ('<w:p>%s<w:moveTo w:id="31" %s><w:moveFrom w:id="32" %s>%s</w:moveFrom></w:moveTo>%s</w:p>'
                     % (t("Unchanged middle. "), B, A, t("Added then removed. "), t("End.")))
PLAIN_MOVE_TO = '<w:p>%s<w:moveTo w:id="37" %s>%s</w:moveTo>%s</w:p>' % (
    t("Second line. "), B, t("Arrived and kept. "), t("End two."))
INS_MOVE_FROM = ('<w:p>%s<w:ins w:id="11" %s><w:moveFrom w:id="12" %s>%s</w:moveFrom></w:ins>%s</w:p>'
                 % (t("Unchanged middle. "), A, B, t("Added then removed. "), t("End.")))


def _texts(path):
    return [e["text"] for e in read.get_paragraphs(DocxPackage(path)) if e["index"] is not None]


def test_the_words_read_as_moved_in(tmp_path):
    path = cs.build(tmp_path / "m.docx", MOVE_TO_MOVE_FROM + PLAIN_MOVE_TO)
    assert _texts(path) == ["Unchanged middle. Added then removed. End.", "Second line. Arrived and kept. End two."]
    changes = read.get_tracked_changes(DocxPackage(path))
    assert [c["type"] for c in changes] == ["move_to", "move_to"]


def test_accept_all_keeps_the_words_and_reject_all_drops_them(tmp_path):
    path = cs.build(tmp_path / "m.docx", MOVE_TO_MOVE_FROM + PLAIN_MOVE_TO)
    rejected = tmp_path / "rejected.docx"
    rejected.write_bytes(path.read_bytes())
    srv.resolve_revisions(str(path), "accept", backup=False)
    assert _texts(path) == ["Unchanged middle. Added then removed. End.", "Second line. Arrived and kept. End two."]
    xml = cs.part(path)
    assert "<w:moveFrom" not in xml and "<w:moveTo" not in xml
    srv.resolve_revisions(str(rejected), "reject", backup=False)
    assert _texts(rejected) == ["Unchanged middle. End.", "Second line. End two."]


def test_accepting_the_move_to_authors_changes_keeps_the_words(tmp_path):
    path = cs.build(tmp_path / "m.docx", MOVE_TO_MOVE_FROM)
    srv.resolve_revisions(str(path), "accept", author="Sample Reviser", backup=False)
    assert _texts(path) == ["Unchanged middle. Added then removed. End."]
    assert "<w:moveFrom" not in cs.part(path)


def test_a_move_from_inside_an_insertion_is_still_text_taken_out(tmp_path):
    path = cs.build(tmp_path / "i.docx", INS_MOVE_FROM)
    assert _texts(path) == ["Unchanged middle. End."]
    rejected = tmp_path / "rejected.docx"
    rejected.write_bytes(path.read_bytes())
    srv.resolve_revisions(str(path), "accept", backup=False)
    assert _texts(path) == ["Unchanged middle. End."]
    srv.resolve_revisions(str(rejected), "reject", backup=False)
    assert _texts(rejected) == ["Unchanged middle. End."]
