"""Who the server's tracked changes and comments are signed by is the user's
choice, and the default is the user's own name.

- With no author in the call, a file-mode write signs with the user's own
  Office user name (and its initials on a comment), the name the user's
  Word signs with. It used to sign a fixed assistant name.
- The launch setting KS4W_AUTHOR=assistant signs "AI Assistant via KS4Word".
- An email address never signs: one in the Office user name or the sign-in
  name is passed over for the next source.
- A call's own author wins, except an email address: that never signs, the
  default does, and the answer says so in one sentence.
- On a document open in Word, Word signs with its own user, as before; the
  result says who.

The registry read is replaced in these tests, so they never depend on (or
reveal) the name of whoever runs the suite, except the one stdio test, which
compares the launched server's choice with this process's own reading."""

from __future__ import annotations

import inspect
import re
import zipfile

import pytest

import family_harness as fh
from word_mcp import server as srv
from word_mcp.core import authorship
from word_mcp.settings import Settings, SettingsError

LABEL = "AI Assistant via KS4Word"


@pytest.fixture(autouse=True)
def no_started_plan():
    """Building a server records its plan for in-process callers; each test
    here starts from, and leaves, no started server (default settings)."""
    from word_mcp import runtime

    runtime.reset()
    yield
    runtime.reset()


@pytest.fixture
def office_user(monkeypatch):
    """The Office user name and initials the registry would give."""
    values = {"UserName": "Jane Q. Reviewer", "UserInitials": "JQR"}
    monkeypatch.setattr(authorship, "_office_value", lambda name: values.get(name))
    return values


def _doc(tmp_path, name="a.docx") -> str:
    f = str(tmp_path / name)
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "The hearing is on 15 October 2026."},
                              {"text": "The brief closes the review."}])
    return f


def _authors(path: str) -> set[str]:
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    return set(re.findall(r'<w:(?:ins|del)\b[^>]*w:author="([^"]*)"', xml))


def _comment_signers(path: str) -> list[tuple[str, str]]:
    from lxml import etree

    w = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/comments.xml"))
    return [(c.get(w + "author"), c.get(w + "initials")) for c in root.iter(w + "comment")]


def _write_everything(f: str, **author) -> dict:
    """Every op that signs a tracked change or a comment, once."""
    out = {}
    out["insert"] = srv.insert_paragraphs(f, [{"text": "Added."}], track=True, **author)
    out["replace"] = srv.search_and_replace(f, [{"find": "hearing", "replace": "session"}],
                                            track=True, **author)
    out["delete"] = srv.delete_paragraphs(f, start=1, track=True, **author)
    out["comment"] = srv.manage_comment(f, "add", text="Check the date.",
                                        location={"search": {"text": "October"}}, **author)
    return out


def test_with_no_author_every_write_signs_with_the_users_own_name(tmp_path, office_user):
    f = _doc(tmp_path)
    out = _write_everything(f)
    assert _authors(f) == {"Jane Q. Reviewer"}
    assert out["replace"]["tracked_as"] == "Jane Q. Reviewer"
    signers = _comment_signers(f)
    assert signers == [("Jane Q. Reviewer", "JQR")], signers
    reply = srv.manage_comment(f, "reply", text="Done.", comment_id=out["comment"]["comment_id"])
    assert not reply.get("error")
    assert _comment_signers(f)[-1] == ("Jane Q. Reviewer", "JQR")


def test_table_cells_sign_with_the_users_own_name(tmp_path, office_user):
    f = str(tmp_path / "t.docx")
    srv.create_document(f)
    srv.create_table(f, data=[["a", "b"], ["c", "d"]])
    srv.set_cells(f, table_index=0, edits=[{"row": 0, "cell": 0, "text": "A"}], track=True)
    assert _authors(f) == {"Jane Q. Reviewer"}


def test_the_assistant_setting_signs_the_assistant_label(tmp_path, office_user):
    f = _doc(tmp_path)
    h = fh.start(Settings(author_mode="assistant"))
    for tool, op, args in (
        ("word_edit", "insert_paragraphs", {"paragraphs": [{"text": "Added."}], "track": True}),
        ("word_edit", "search_and_replace",
         {"replacements": [{"find": "hearing", "replace": "session"}], "track": True}),
        ("word_review", "manage_comment",
         {"action": "add", "text": "Check.", "location": {"search": {"text": "October"}}}),
    ):
        payload, err, _ = h.call(tool, {"op": op, "args": {"file_path": f, **args}})
        assert not err, payload
    assert _authors(f) == {LABEL}
    assert _comment_signers(f) == [(LABEL, "AI")]


@pytest.mark.parametrize("mode", ["user", "assistant"])
def test_a_named_author_always_wins(tmp_path, office_user, mode):
    f = _doc(tmp_path)
    h = fh.start(Settings(author_mode=mode))
    payload, err, _ = h.call("word_edit", {"op": "search_and_replace", "args": {
        "file_path": f, "replacements": [{"find": "hearing", "replace": "session"}],
        "track": True, "author": "Counsel"}})
    assert not err and payload["tracked_as"] == "Counsel", payload
    payload, err, _ = h.call("word_review", {"op": "manage_comment", "args": {
        "file_path": f, "action": "add", "text": "Check.", "author": "Counsel",
        "location": {"search": {"text": "October"}}}})
    assert not err, payload
    assert _authors(f) == {"Counsel"}
    assert _comment_signers(f) == [("Counsel", "C")]


def test_without_an_office_name_the_windows_name_stands_in(monkeypatch):
    monkeypatch.setattr(authorship, "_office_value", lambda name: None)
    monkeypatch.setenv("USERNAME", "jdoe")
    assert authorship.user_identity() == ("jdoe", None)
    for var in ("USERNAME", "USER", "LOGNAME"):
        monkeypatch.delenv(var, raising=False)
    assert authorship.user_identity() == (authorship.FALLBACK_NAME, None)


def test_the_assistant_label_reads_the_same_everywhere():
    """The opt-in label is exactly "AI Assistant via KS4Word", in the code, in the
    help an assistant reads, and in the README, the changelog and llms.txt."""
    import pathlib

    from word_mcp import settings as settings_mod

    assert authorship.ASSISTANT_LABEL == LABEL
    assert LABEL in (srv.manage_comment.__doc__ or "")
    assert LABEL in (settings_mod.__doc__ or "")
    root = pathlib.Path(__file__).resolve().parents[2]
    for name in ("README.md", "CHANGELOG.md", "docs/llms.txt"):
        text = (root / name).read_text(encoding="utf-8")
        assert LABEL in text, name
        assert "AI Assistant (KS4Word)" not in text, name


def test_an_email_address_never_signs(monkeypatch):
    values = {"UserName": "jane.reviewer@example.com", "UserInitials": "JR"}
    monkeypatch.setattr(authorship, "_office_value", lambda name: values.get(name))
    for var in ("USERNAME", "USER", "LOGNAME"):
        monkeypatch.delenv(var, raising=False)
    monkeypatch.setenv("USERNAME", "jdoe")
    assert authorship.user_identity() == ("jdoe", None)
    assert authorship.signer(None) == ("jdoe", None, authorship.WINDOWS_SIGNIN)
    monkeypatch.setenv("USERNAME", "jdoe@example.org")
    assert authorship.user_identity() == (authorship.FALLBACK_NAME, None)
    values["UserName"] = "Jane Reviewer"
    assert authorship.user_identity() == ("Jane Reviewer", "JR")


def test_the_live_route_asks_for_no_name_by_default():
    """On a document open in Word, Word signs with its own user (the user
    default) and the server never changes that name; only a named author or
    the assistant setting is passed on, and the result explains the
    difference."""
    assert authorship.for_live(None) is None
    assert authorship.for_live("Counsel") == "Counsel"
    from word_mcp import runtime
    from word_mcp.surface import plan as surface_plan

    with runtime.calling(surface_plan.build(Settings(author_mode="assistant"))):
        assert authorship.for_live(None) == LABEL
        assert authorship.for_file(None) == LABEL


def test_a_live_result_with_no_author_reports_who_word_signed_as():
    from word_mcp.com import live_ops

    class Rev:
        def __init__(self, author):
            self.Author = author

    class Session:
        _track_eff = True
        _rev_authors_before = {}

        class doc:  # noqa: N801 (a stand-in for Word's Document)
            Revisions = [Rev("Word User"), Rev("Word User")]

    out = live_ops._tracked_result(Session(), True, None, {})
    assert out["tracked_as"] == "Word User" and "author_note" not in out
    asked = live_ops._tracked_result(Session(), True, LABEL, {})
    assert asked["tracked_as"] == "Word User" and asked["author_requested"] == LABEL
    assert "author_note" in asked


def test_the_setting_is_read_at_launch_and_a_wrong_value_stops_the_start():
    assert Settings.from_env({}).author_mode == "user"
    assert Settings.from_env({"KS4W_AUTHOR": " Assistant "}).author_mode == "assistant"
    with pytest.raises(SettingsError, match="KS4W_AUTHOR"):
        Settings.from_env({"KS4W_AUTHOR": "Claude"})


def test_over_stdio_the_launch_setting_signs_and_the_default_is_the_users_name(tmp_path):
    a, b = _doc(tmp_path, "a.docx"), _doc(tmp_path, "b.docx")
    edit = {"paragraphs": [{"text": "Added."}], "track": True}
    run = fh.stdio_session([("word_edit", {"op": "insert_paragraphs",
                                           "args": {"file_path": a, **edit}})],
                           env={"KS4W_AUTHOR": "assistant"})
    assert not run["results"][0]["is_error"], run["results"][0]
    assert _authors(a) == {LABEL}
    run = fh.stdio_session([("word_edit", {"op": "insert_paragraphs",
                                           "args": {"file_path": b, **edit}})])
    assert not run["results"][0]["is_error"], run["results"][0]
    assert _authors(b) == {authorship.user_identity()[0]}
    code, err = fh.stdio_start_only(env={"KS4W_AUTHOR": "robot"})
    assert code != 0 and "KS4W_AUTHOR" in err and "did not start" in err, (code, err)


def test_no_op_defaults_to_a_named_assistant_any_more():
    """The old file-mode default was a fixed assistant name; every signing op
    now takes None and resolves the default when it writes. The one named
    default left is compare's change label, which signs differences between
    two files, not edits."""
    from word_mcp.com import live_ops
    from word_mcp.ops import comments, stylefind, tables, text

    named = []
    for mod in (srv, live_ops, comments, stylefind, tables, text):
        for name, fn in inspect.getmembers(mod, inspect.isfunction):
            if getattr(fn, "__module__", None) != mod.__name__:
                continue
            p = inspect.signature(fn).parameters.get("author")
            if p is not None and p.default not in (inspect.Parameter.empty, None):
                named.append((name, p.default))
    assert named == [("com_multi_document", "Compare")], named


# ------------------------------------------------- an email address as the call's author

EMAIL = "jane.reviewer@example.com"


def _all_xml(path: str) -> str:
    with zipfile.ZipFile(path) as z:
        return "".join(z.read(n).decode("utf-8", "replace") for n in z.namelist()
                       if n.endswith((".xml", ".rels")))


def _png(path, rgb=(200, 30, 30)) -> str:
    import struct
    import zlib

    raw = b"".join(b"\x00" + bytes(rgb) * 8 for _ in range(4))

    def chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF))

    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 8, 4, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return str(path)


def _one_sentence(note: str, name: str) -> bool:
    plain = note.replace(name, "NAME")
    return (plain.endswith(".") and "\n" not in plain
            and len(re.split(r"(?<=[.!?])\s+(?=[A-Z])", plain)) == 1)


def test_an_email_address_named_by_the_call_never_signs(tmp_path, office_user):
    """A call's author that is an email address is never written into the
    document: every write signs exactly as with no author named, comment
    initials included."""
    assert authorship.is_email(EMAIL) and not authorship.is_email("Counsel")
    assert authorship.signer(EMAIL) == authorship.signer(None)
    assert authorship.for_file(EMAIL) == "Jane Q. Reviewer"
    assert authorship.source_of(EMAIL) == authorship.OFFICE_USERNAME
    f = _doc(tmp_path)
    out = _write_everything(f, author=EMAIL)
    assert _authors(f) == {"Jane Q. Reviewer"}
    assert out["replace"]["tracked_as"] == "Jane Q. Reviewer"
    assert out["replace"]["author_source"] == authorship.OFFICE_USERNAME
    srv.manage_comment(f, "reply", text="Done.", comment_id=out["comment"]["comment_id"],
                       author=EMAIL)
    assert _comment_signers(f) == [("Jane Q. Reviewer", "JQR")] * 2
    t = str(tmp_path / "t.docx")
    srv.create_document(t)
    srv.create_table(t, data=[["a", "b"], ["c", "d"]])
    srv.set_cells(t, table_index=0, edits=[{"row": 0, "cell": 0, "text": "A"}], track=True,
                  author=EMAIL)
    assert _authors(t) == {"Jane Q. Reviewer"}
    for path in (f, t):
        assert EMAIL not in _all_xml(path), path


def test_retrack_a_picture_swap_and_the_author_property_never_take_an_email(tmp_path,
                                                                              office_user):
    import tracked_docs as td

    b = td.make(tmp_path / "base.docx", td.run("The hearing is on Monday."))
    c = td.make(tmp_path / "cur.docx", td.run("The session is on Monday."))
    out = srv.retrack_changes(c, b, author=EMAIL, backup=False)
    assert out["tracked_as"] == "Jane Q. Reviewer", out
    assert _authors(c) == {"Jane Q. Reviewer"}
    pic = td.make(tmp_path / "pic.docx", td.run("Figure 1."))
    srv.insert_image(pic, _png(tmp_path / "old.png"), width_pt=72)
    swap = srv.set_image(pic, image_id=0, source=_png(tmp_path / "new.png", (30, 30, 200)),
                         track=True, author=EMAIL)
    assert swap["tracked_as"] == "Jane Q. Reviewer", swap
    assert _authors(pic) == {"Jane Q. Reviewer"}
    p = _doc(tmp_path, "props.docx")
    srv.set_document_properties(p, title="Notes", author=EMAIL)
    with zipfile.ZipFile(p) as z:
        assert "Jane Q. Reviewer" in z.read("docProps/core.xml").decode("utf-8")
    for path in (c, pic, p):
        assert EMAIL not in _all_xml(path), path


def test_compare_never_labels_its_changes_with_an_email(tmp_path, office_user, monkeypatch):
    """Compare's revisions take the default name instead of an email address;
    with no author named they keep compare's own label."""
    from word_mcp.com import bridge

    seen = {}

    def compare(original, revised, output_path, *, author, timeout):
        seen["author"] = author
        return {"output": str(tmp_path / "out_COMPARE.docx")}

    monkeypatch.setattr(bridge, "compare_documents", compare)
    a, b = _doc(tmp_path, "a.docx"), _doc(tmp_path, "b.docx")
    out = srv.com_multi_document("compare", [a, b], author=EMAIL)
    assert seen["author"] == "Jane Q. Reviewer"
    # and the answer says, in one sentence, who signed instead
    assert out["author_note"] == authorship.email_note("Jane Q. Reviewer")
    plain = srv.com_multi_document("compare", [a, b])
    assert seen["author"] == "Compare" and "author_note" not in plain


def test_the_live_route_never_asks_for_an_email_address():
    from word_mcp import runtime
    from word_mcp.surface import plan as surface_plan

    assert authorship.for_live(EMAIL) is None
    with runtime.calling(surface_plan.build(Settings(author_mode="assistant"))):
        assert authorship.for_live(EMAIL) == LABEL
        assert authorship.for_file(EMAIL) == LABEL


@pytest.mark.parametrize("mode", ["user", "assistant"])
def test_the_answer_says_in_one_sentence_who_signed_instead(tmp_path, office_user, mode):
    name = "Jane Q. Reviewer" if mode == "user" else LABEL
    f = _doc(tmp_path)
    h = fh.start(Settings(author_mode=mode))
    payload, err, _ = h.call("word_edit", {"op": "search_and_replace", "args": {
        "file_path": f, "replacements": [{"find": "hearing", "replace": "session"}],
        "track": True, "author": EMAIL}})
    assert not err and payload["tracked_as"] == name, payload
    note = payload["author_note"]
    assert note == authorship.email_note(name) and _one_sentence(note, name), note
    assert name in note and "email address" in note and EMAIL not in note
    payload, err, _ = h.call("word_review", {"op": "manage_comment", "args": {
        "file_path": f, "action": "add", "text": "Check.", "author": EMAIL,
        "location": {"search": {"text": "October"}}}})
    assert not err and payload["author"] == name, payload
    assert payload["author_note"] == authorship.email_note(name)
    payload, err, _ = h.call("word_document", {"op": "set_document_properties", "args": {
        "file_path": f, "author": EMAIL}})
    assert not err and payload["author_note"] == authorship.email_note(name), payload
    payload, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": f, "paragraphs": [{"text": "Untracked."}], "author": EMAIL}})
    assert not err and "author_note" not in payload, payload
    payload, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": f, "paragraphs": [{"text": "Named."}], "track": True, "author": "Counsel"}})
    assert not err and "author_note" not in payload, payload
    assert EMAIL not in _all_xml(f)
