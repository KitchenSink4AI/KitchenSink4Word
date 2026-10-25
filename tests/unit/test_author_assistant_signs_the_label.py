"""A call can sign as the assistant: author="assistant".

The launch setting KS4W_AUTHOR=assistant is the administrator's choice, and a
user in conversation cannot reach it. Asked to sign a change "as the AI
assistant", an assistant made up a name of its own. The author value
"assistant" (any case, spaces around it ignored) is therefore reserved: on
every op that signs a tracked change or a comment it signs exactly
"AI Assistant via KS4Word", the label the setting uses, whatever the setting
is, and the answer's author_source says the call asked for it
(explicit_assistant). Every other name is used as given, except an email
address, which is never written. An author that sets a document property is
not a signature and keeps the word as given; an author that only filters
(get_comments, get_tracked_changes, resolve_revisions) finds what the label
signed (test_author_filters_find_the_assistant.py).
"""
from __future__ import annotations

import re
import struct
import zipfile
import zlib

import pytest

import family_harness as fh
import tracked_docs as td
from word_mcp import registry, runtime
from word_mcp import server as srv
from word_mcp.core import authorship
from word_mcp.settings import Settings
from word_mcp.surface import help as help_mod
from word_mcp.surface import plan as surface_plan

LABEL = "AI Assistant via KS4Word"
HOW = ('Leave author out to sign with the user\'s own name, or pass author="assistant" '
       f'to sign as "{LABEL}".')
EMAIL = "casey.nguyen@example.com"
ASKED = ["assistant", "Assistant", " ASSISTANT ", "aSsIsTaNt", "\tassistant\n"]


@pytest.fixture(autouse=True)
def no_started_plan():
    runtime.reset()
    yield
    runtime.reset()


@pytest.fixture
def office(monkeypatch):
    """The Office user name and initials this test sets."""
    values = {"UserName": "Dana Reyes", "UserInitials": "DR"}
    monkeypatch.setattr(authorship, "_office_value", lambda name: values.get(name))
    return values


def _doc(tmp_path, name="a.docx") -> str:
    f = str(tmp_path / name)
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "The hearing is on 15 October 2026."},
                              {"text": "The motion closes the review."}])
    return f


def _revision_authors(path: str) -> set[str]:
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    return set(re.findall(r'<w:(?:ins|del)\b[^>]*w:author="([^"]*)"', xml))


def _comment_signers(path: str) -> list[tuple[str, str]]:
    from lxml import etree

    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/comments.xml"))
    return [(c.get(w + "author"), c.get(w + "initials")) for c in root.iter(w + "comment")]


def _png(path, rgb=(200, 30, 30)) -> str:
    raw = b"".join(b"\x00" + bytes(rgb) * 8 for _ in range(4))

    def chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF))

    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 8, 4, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return str(path)


# ---------------------------------------------------------------- the rule itself


@pytest.mark.parametrize("asked", ASKED)
def test_the_reserved_value_is_assistant_in_any_case_with_spaces_ignored(asked):
    assert authorship.asks_for_assistant(asked)
    assert authorship.signer(asked) == (LABEL, "AI", "explicit_assistant")
    assert authorship.for_file(asked) == LABEL
    assert authorship.source_of(asked) == "explicit_assistant"
    assert authorship.for_live(asked) == LABEL


@pytest.mark.parametrize("given", ["assistants", "AI Assistant", "the assistant", "Counsel",
                                   "Assistant Manager", "assist", "", None, 5, ["assistant"]])
def test_nothing_else_is_the_reserved_value(given):
    assert not authorship.asks_for_assistant(given)


def test_the_label_is_the_one_the_launch_setting_signs():
    assert authorship.ASSISTANT_LABEL == LABEL
    assert "explicit_assistant" in authorship.SOURCES


# ------------------------------------------------------------- every op that signs


@pytest.mark.parametrize("asked", ASKED)
def test_the_text_ops_sign_the_label(tmp_path, office, asked):
    f = _doc(tmp_path)
    out = {
        "insert": srv.insert_paragraphs(f, [{"text": "Added."}], track=True, author=asked),
        "replace": srv.search_and_replace(f, [{"find": "hearing", "replace": "session"}],
                                          track=True, author=asked),
        "delete": srv.delete_paragraphs(f, start=1, track=True, author=asked),
    }
    assert _revision_authors(f) == {LABEL}
    for key, answer in out.items():
        assert answer["tracked_as"] == LABEL, (key, answer)
        assert answer["author_source"] == "explicit_assistant", (key, answer)
        assert "author_note" not in answer, (key, answer)


def test_a_formatted_replace_signs_the_label(tmp_path, office):
    f = _doc(tmp_path)
    srv.format_text(f, find="hearing", formatting={"bold": True})
    out = srv.search_and_replace(f, [{"replace": "session"}], find_formatting={"bold": True},
                                 track=True, author="assistant")
    assert _revision_authors(f) == {LABEL}
    assert out["tracked_as"] == LABEL and out["author_source"] == "explicit_assistant", out


def test_table_cells_sign_the_label_and_the_answer_says_who(tmp_path, office):
    t = str(tmp_path / "t.docx")
    srv.create_document(t)
    srv.create_table(t, data=[["a", "b"], ["c", "d"]])
    out = srv.set_cells(t, table_index=0, edits=[{"row": 0, "cell": 0, "text": "A"}],
                        track=True, author="Assistant")
    assert _revision_authors(t) == {LABEL}
    assert out["tracked_as"] == LABEL and out["author_source"] == "explicit_assistant", out
    plain = srv.set_cells(t, table_index=0, edits=[{"row": 1, "cell": 1, "text": "D"}],
                          author="assistant")
    assert "tracked_as" not in plain and "author_source" not in plain, plain


def test_comments_and_replies_sign_the_label_with_the_assistant_initials(tmp_path, office):
    f = _doc(tmp_path)
    added = srv.manage_comment(f, "add", text="Check the date.", author=" Assistant ",
                               location={"search": {"text": "October"}})
    assert added["author"] == LABEL and added["author_source"] == "explicit_assistant", added
    reply = srv.manage_comment(f, "reply", text="Done.", comment_id=added["comment_id"],
                               author="ASSISTANT")
    assert reply["author"] == LABEL and reply["author_source"] == "explicit_assistant", reply
    assert _comment_signers(f) == [(LABEL, "AI"), (LABEL, "AI")]


def test_retrack_signs_the_label(tmp_path, office):
    base = td.make(tmp_path / "base.docx", td.run("The hearing is on Monday."))
    cur = td.make(tmp_path / "cur.docx", td.run("The session is on Monday."))
    out = srv.retrack_changes(cur, base, author="assistant", backup=False)
    assert _revision_authors(cur) == {LABEL}
    assert out["tracked_as"] == LABEL and out["author_source"] == "explicit_assistant", out


def test_a_tracked_picture_swap_signs_the_label(tmp_path, office):
    pic = td.make(tmp_path / "pic.docx", td.run("Figure 1."))
    srv.insert_image(pic, _png(tmp_path / "old.png"), width_pt=72)
    out = srv.set_image(pic, image_id=0, source=_png(tmp_path / "new.png", (30, 30, 200)),
                        track=True, author="Assistant")
    assert _revision_authors(pic) == {LABEL}
    assert out["tracked_as"] == LABEL and out["author_source"] == "explicit_assistant", out


def test_compare_labels_its_changes_with_the_label(tmp_path, office, monkeypatch):
    from word_mcp.com import bridge

    seen = {}

    def compare(original, revised, output_path, *, author, timeout):
        seen["author"] = author
        return {"output": str(tmp_path / "out_COMPARE.docx")}

    monkeypatch.setattr(bridge, "compare_documents", compare)
    a, b = _doc(tmp_path, "a.docx"), _doc(tmp_path, "b.docx")
    out = srv.com_multi_document("compare", [a, b], author="assistant")
    assert seen["author"] == LABEL
    assert out["tracked_as"] == LABEL and out["author_source"] == "explicit_assistant", out
    plain = srv.com_multi_document("compare", [a, b])
    assert seen["author"] == "Dana Reyes"  # the user's own name, as every other edit signs
    assert plain["tracked_as"] == "Dana Reyes" and plain["author_source"] == "office_username", plain
    named = srv.com_multi_document("compare", [a, b], author="Assistant Manager")
    assert seen["author"] == "Assistant Manager" and named["author_source"] == "explicit", named


# ------------------------------------------------------ whatever the launch setting is


@pytest.mark.parametrize("mode", ["user", "assistant"])
def test_the_call_signs_the_label_whatever_the_launch_setting_is(tmp_path, office, mode):
    f = _doc(tmp_path)
    h = fh.start(Settings(author_mode=mode))
    payload, err, _ = h.call("word_edit", {"op": "search_and_replace", "args": {
        "file_path": f, "replacements": [{"find": "hearing", "replace": "session"}],
        "track": True, "author": "assistant"}})
    assert not err, payload
    assert payload["tracked_as"] == LABEL
    assert payload["author_source"] == "explicit_assistant"  # the call asked; not "setting"
    assert "author_note" not in payload, payload
    payload, err, _ = h.call("word_review", {"op": "manage_comment", "args": {
        "file_path": f, "action": "add", "text": "Check.", "author": "assistant",
        "location": {"search": {"text": "October"}}}})
    assert not err, payload
    assert payload["author"] == LABEL and payload["author_source"] == "explicit_assistant", payload
    assert _revision_authors(f) == {LABEL}
    assert _comment_signers(f) == [(LABEL, "AI")]


def test_the_live_route_asks_for_the_label():
    assert authorship.for_live("assistant") == LABEL
    assert authorship.for_live("  Assistant\n") == LABEL
    assert authorship.for_live("assistants") == "assistants"
    assert authorship.for_live(None) is None


def test_on_a_document_open_in_word_the_answer_says_word_signed_with_its_own_user():
    """The server never changes Word's user name, so a live write cannot sign as the label:
    the label is asked for, and the answer says who Word recorded."""
    from word_mcp.com import live_ops

    class Rev:
        def __init__(self, author):
            self.Author = author

    class Session:
        _track_eff = True
        _rev_authors_before = {}

        class doc:  # noqa: N801 (a stand-in for Word's Document)
            Revisions = [Rev("Word User")]

    out = live_ops._tracked_result(Session(), True, authorship.for_live("assistant"), {})
    assert out["author_requested"] == LABEL and out["tracked_as"] == "Word User", out
    assert out["author_source"] == "office_username" and "author_note" in out, out


# --------------------------------------------------------- everything else is unchanged


@pytest.mark.parametrize("given", ["assistants", "AI Assistant", "the assistant", "Counsel",
                                   "Assistant Manager", "assist"])
def test_every_other_name_is_used_as_given(tmp_path, office, given):
    f = _doc(tmp_path)
    out = srv.search_and_replace(f, [{"find": "hearing", "replace": "session"}], track=True,
                                 author=given)
    assert _revision_authors(f) == {given}
    assert out["tracked_as"] == given and out["author_source"] == "explicit", out
    note = srv.manage_comment(f, "add", text="Check.", author=given,
                              location={"search": {"text": "October"}})
    assert note["author"] == given and note["author_source"] == "explicit", note


def test_an_empty_author_still_signs_with_the_users_name(tmp_path, office):
    f = _doc(tmp_path)
    out = srv.search_and_replace(f, [{"find": "hearing", "replace": "session"}], track=True,
                                 author="")
    assert _revision_authors(f) == {"Dana Reyes"}
    assert out["author_source"] == "office_username", out


def test_an_email_address_still_gets_the_users_name_not_the_label(tmp_path, office):
    f = _doc(tmp_path)
    h = fh.start()
    payload, err, _ = h.call("word_edit", {"op": "search_and_replace", "args": {
        "file_path": f, "replacements": [{"find": "hearing", "replace": "session"}],
        "track": True, "author": EMAIL}})
    assert not err, payload
    assert payload["tracked_as"] == "Dana Reyes" and payload["author_source"] == "office_username"
    assert payload["author_note"] == authorship.email_note("Dana Reyes"), payload
    assert _revision_authors(f) == {"Dana Reyes"}


def test_the_document_author_property_keeps_the_word_as_given(tmp_path, office):
    f = _doc(tmp_path)
    out = srv.set_document_properties(f, author="assistant")
    assert "author_note" not in out, out
    with zipfile.ZipFile(f) as z:
        core = z.read("docProps/core.xml").decode("utf-8")
    assert ">assistant<" in core and LABEL not in core


# --------------------------------------------------------- what the help and lines say


SIGNING_OPS = ("insert_paragraphs", "delete_paragraphs", "search_and_replace", "set_cells",
               "manage_comment", "retrack_changes", "set_image")


def _line(op: str) -> str:
    return surface_plan.op_text(registry.public_ops()[op])


def test_the_comment_and_retrack_op_lines_say_how_to_sign_as_the_assistant():
    for op in ("manage_comment", "retrack_changes"):
        line = _line(op)
        assert HOW in line, (op, line)
        assert len(line) <= 200, (op, len(line))


def test_the_text_tool_says_it_for_the_three_ops_whose_lines_are_long():
    built = surface_plan.build(Settings())
    for op in ("insert_paragraphs", "delete_paragraphs", "search_and_replace"):
        assert built.op_tool[op] == "word_edit"
    tools = {t.name: t for t in fh.start().list_tools()}
    edit = tools["word_edit"].description
    assert HOW in edit and len(edit) <= 2048, len(edit)


@pytest.mark.parametrize("op", SIGNING_OPS)
def test_word_help_says_it_for_every_op_that_signs(op):
    h = fh.start()
    payload, err, _ = h.call("word_help", {"op": op})
    assert not err, payload
    described = payload["args_schema"]["properties"]["author"].get("description", "")
    assert HOW in described, (op, described)


def test_word_help_says_how_compare_labels_its_changes():
    payload, err, _ = fh.start().call("word_help", {"op": "com_multi_document"})
    assert not err, payload
    described = payload["args_schema"]["properties"]["author"].get("description", "")
    assert 'author="assistant"' in described and LABEL in described, described


@pytest.mark.parametrize("op", ["get_comments", "get_tracked_changes", "resolve_revisions"])
def test_the_filters_do_not_advertise_the_signing_sentence(op):
    spec = registry.public_ops()[op]
    described = help_mod.args_schema(spec)["properties"]["author"].get("description", "")
    assert HOW not in described, (op, described)


def test_the_longer_help_names_the_value_where_the_budget_allows():
    for fn in (srv.manage_comment, srv.set_image, srv.com_multi_document):
        doc = " ".join((fn.__doc__ or "").split())
        assert 'author="assistant"' in doc and LABEL in doc, fn.__name__


def test_the_comment_partner_recipe_names_the_reserved_value_not_a_made_up_name():
    steps = srv.get_workflows("comment-partner")["steps"]
    edit = next(s for s in steps if s["op"] == "search_and_replace")["why"]
    assert "author='assistant'" in edit and LABEL in edit, edit
    assert "AI name" not in str(steps)


def test_the_public_copy_says_a_call_can_sign_as_the_assistant():
    import pathlib

    root = pathlib.Path(__file__).resolve().parents[2]
    for name in ("README.md", "CHANGELOG.md", "docs/llms.txt"):
        text = (root / name).read_text(encoding="utf-8")
        assert 'author="assistant"' in text, name
        assert LABEL in text, name
    changelog = (root / "CHANGELOG.md").read_text(encoding="utf-8")
    assert "explicit_assistant" in changelog
