"""retrack_changes never passes over an edit inside an existing tracked change.

A word changed with Track Changes off inside text that was already a
tracked move (or another person's tracked insertion) was taken for "only
already-tracked text differs": the call answered that the document matched
the baseline, marked nothing, and Word's Reject All of the result no longer
gave the baseline's text. The help promises that a change which cannot be
marked refuses the call; this one now does, and skip_untrackable lists it.

Made-up documents: the baseline moves "Moved sentence about the alpha
crate." from paragraph 0 to paragraph 1; the current copy has "delta" for
"alpha" inside the moved text, typed with tracking off."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import retrack

MOVED_TO = '<w:moveTo w:id="4" %s><w:r><w:t xml:space="preserve">Moved sentence about the alpha crate.' % cs.D


def _pair(tmp_path, base_body, edited_body):
    base = cs.build(tmp_path / "base.docx", base_body)
    cur = cs.build(tmp_path / "current.docx", edited_body)
    return DocxPackage(cur), DocxPackage(base)


def test_a_word_changed_inside_a_tracked_move_refuses(tmp_path):
    cur, base = _pair(tmp_path, cs.MOVE_BODY, cs.MOVE_BODY.replace(MOVED_TO, MOVED_TO.replace("alpha", "delta")))
    with pytest.raises(retrack.RetrackRefused) as info:
        retrack.retrack(cur, base, author="Sample Proofreader", preview=False, skip_untrackable=False)
    listed = info.value.details["not_markable"]
    assert [(i["kind"], i.get("deleted"), i.get("inserted")) for i in listed] == [
        ("inside_revision", "alpha", "delta")]


def test_skip_untrackable_lists_it_and_leaves_the_move_as_it_is(tmp_path):
    edited = cs.MOVE_BODY.replace(MOVED_TO, MOVED_TO.replace("alpha", "delta"))
    cur, base = _pair(tmp_path, cs.MOVE_BODY, edited)
    out = retrack.retrack(cur, base, author="Sample Proofreader", preview=True, skip_untrackable=True)
    assert [i["kind"] for i in out["not_marked"]] == ["inside_revision"]
    assert out["marked"]["changes"] == 0
    assert "matches the baseline" not in out["summary"]


def test_a_word_changed_inside_another_persons_insertion_refuses(tmp_path):
    ins = ('<w:p><w:r><w:t xml:space="preserve">Opening words. </w:t></w:r><w:ins w:id="9" %s><w:r>'
           '<w:t>Inserted clause about the orange pallet.</w:t></w:r></w:ins></w:p>' % cs.D) + cs.p("Closing words.")
    cur, base = _pair(tmp_path, ins, ins.replace("orange", "purple"))
    with pytest.raises(retrack.RetrackRefused) as info:
        retrack.retrack(cur, base, author="Sample Proofreader", preview=True, skip_untrackable=False)
    assert [i["kind"] for i in info.value.details["not_markable"]] == ["inside_revision"]


def test_a_rejected_insertion_and_a_new_tracked_one_are_still_not_edits(tmp_path):
    """A baseline insertion rejected since, and a new tracked insertion made
    later (its own date), is tracked work, not an untracked edit."""
    old = ('<w:p><w:r><w:t xml:space="preserve">Opening words. </w:t></w:r><w:ins w:id="9" %s><w:r>'
           '<w:t>Old clause.</w:t></w:r></w:ins></w:p>' % cs.D) + cs.p("Closing words.")
    new = ('<w:p><w:r><w:t xml:space="preserve">Opening words. </w:t></w:r><w:ins w:id="12" '
           'w:author="Sample Editor" w:date="2026-02-07T09:30:00Z"><w:r><w:t>New clause.</w:t></w:r></w:ins>'
           '</w:p>') + cs.p("Closing words.")
    cur, base = _pair(tmp_path, old, new)
    out = retrack.retrack(cur, base, author="Sample Proofreader", preview=True, skip_untrackable=False)
    assert out["marked"]["changes"] == 0
    assert "not_marked" not in out
