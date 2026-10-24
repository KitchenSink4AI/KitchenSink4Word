"""An author filter finds what the assistant signed: author="assistant".

A call that passes author="assistant" signs "AI Assistant via KS4Word". The
ops that take an author only to FIND people's work (get_comments, on the file
and the live route, get_tracked_changes and resolve_revisions) matched the
word "assistant" literally, so after signing as the assistant, "accept the
assistant's changes" resolved nothing and the answer said 0 processed. The
reserved value (any case, spaces around it ignored) now finds what was signed
with the label, and what an earlier version signed with the word itself; any
other name is matched exactly as given. File tier, no Word (the live route's
filter runs on a stand-in for Word's comments).
"""
from __future__ import annotations

import contextlib
import datetime

import pytest

import tracked_docs as td
from word_mcp import registry
from word_mcp import server as srv
from word_mcp.com import live_ops
from word_mcp.core import authorship
from word_mcp.surface import help as help_mod

LABEL = "AI Assistant via KS4Word"
ASKED = ["assistant", "Assistant", " ASSISTANT ", "\tassistant\n"]


def _three_signers(tmp_path):
    return td.make(tmp_path / "f.docx",
                   td.run("One ") + td.ins("two", LABEL, 901) + td.run(" three ")
                   + td.ins("four", "assistant", 902) + td.run(" five ")
                   + td.ins("six", "Dana Reyes", 903))


@pytest.mark.parametrize("asked", ASKED)
def test_get_tracked_changes_finds_what_the_assistant_signed(tmp_path, asked):
    f = _three_signers(tmp_path)
    found = srv.get_tracked_changes(f, author=asked)
    assert sorted(r["author"] for r in found) == sorted([LABEL, "assistant"]), found


def test_any_other_name_is_matched_exactly(tmp_path):
    f = _three_signers(tmp_path)
    assert [r["author"] for r in srv.get_tracked_changes(f, author=LABEL)] == [LABEL]
    assert [r["author"] for r in srv.get_tracked_changes(f, author="Dana Reyes")] == ["Dana Reyes"]
    assert srv.get_tracked_changes(f, author="assistants") == []
    assert srv.get_tracked_changes(f, author="AI Assistant") == []


@pytest.mark.parametrize("action", ["accept", "reject"])
def test_resolve_revisions_resolves_what_the_assistant_signed(tmp_path, action):
    f = _three_signers(tmp_path)
    out = srv.resolve_revisions(f, action, author="assistant", backup=False)
    assert out["revisions_resolved"] == 2, out
    assert [r["author"] for r in srv.get_tracked_changes(f)] == ["Dana Reyes"]


def test_get_comments_finds_what_the_assistant_signed(tmp_path):
    f = str(tmp_path / "c.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "The motion closes the review."}], live="off")
    for author in ("assistant", "Dana Reyes"):
        srv.manage_comment(f, "add", text=f"Note by {author}.", author=author,
                           location={"paragraph": 0})
    found = srv.get_comments(f, author=" Assistant ", live="off")
    assert [c["author"] for c in found] == [LABEL], found
    assert [c["author"] for c in srv.get_comments(f, author="Dana Reyes", live="off")] == ["Dana Reyes"]


class _Comment:
    def __init__(self, i, author):
        self.Index, self.Author, self.Initial = i, author, "X"
        self.Date = datetime.datetime(2026, 5, 4)
        self.Range = self.Scope = type("R", (), {"Text": f"text {i}"})()
        self.Done, self.Ancestor = False, None


class _Comments:
    def __init__(self, authors):
        self._items = [_Comment(i + 1, a) for i, a in enumerate(authors)]
        self.Count = len(self._items)

    def __call__(self, i):
        return self._items[i - 1]


def test_the_live_route_filters_the_same_way(monkeypatch):
    doc = type("Doc", (), {"Comments": _Comments([LABEL, "assistant", "Dana Reyes"])})()

    @contextlib.contextmanager
    def session(path, tool, mutating):
        yield type("S", (), {"doc": doc})()

    monkeypatch.setattr(live_ops, "live_session", session)
    found = live_ops.get_comments("C:/made/up.docx", author="assistant")
    assert sorted(c["author"] for c in found) == sorted([LABEL, "assistant"]), found
    assert [c["author"] for c in live_ops.get_comments("C:/made/up.docx", author="Dana Reyes")] \
        == ["Dana Reyes"]


@pytest.mark.parametrize("given,signed,hit", [
    (None, "anyone", True), ("assistant", LABEL, True), (" Assistant ", "assistant", True),
    ("assistant", "Assistant", True), ("assistant", "Dana Reyes", False),
    (LABEL, LABEL, True), (LABEL, "assistant", False), ("Dana Reyes", "dana reyes", False)])
def test_the_one_rule_every_filter_uses(given, signed, hit):
    assert authorship.matches(signed, given) is hit


@pytest.mark.parametrize("op", ["get_comments", "get_tracked_changes", "resolve_revisions"])
def test_the_filters_say_what_assistant_finds(op):
    spec = registry.public_ops()[op]
    described = help_mod.args_schema(spec)["properties"]["author"].get("description", "")
    assert 'author="assistant"' in described and LABEL in described, (op, described)
    assert "to sign as" not in described, (op, described)
