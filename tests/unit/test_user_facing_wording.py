"""What a model tells the user depends on what the product says, so the words
are tested: the header op line, the style size echo, the folder hints, the
refusals only the person can clear, the equation cap, Word's crash question,
author_source and the read-only copy name. Each test names the item it
covers."""

from __future__ import annotations

import pytest

import family_harness as fh
from word_mcp import registry
from word_mcp import server as srv
from word_mcp.surface import plan as plan_mod


@pytest.fixture
def doc(tmp_path) -> str:
    f = str(tmp_path / "doc.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Alpha paragraph."}, {"text": "Beta paragraph."}])
    return f


def _listing(harness, tool: str) -> str:
    """The text a model reads for one tool: description plus the op
    parameter's continuation of the op list."""
    t = next(t for t in harness.list_tools() if t.name == tool)
    return t.description + "\n" + (t.inputSchema["properties"]["op"].get("description") or "")


# ------------------------------------------------- item 1: the header op line

def test_item1_set_header_footer_op_line_says_first_is_a_different_first_page():
    line = plan_mod._op_line(registry.REGISTRY["set_header_footer"])
    assert "ref_type 'first'" in line, line
    assert "different first page" in line, line
    assert "no section break" in line, line


def test_item1_the_line_reaches_the_tool_list():
    text = _listing(fh.start(), "word_structure")
    assert plan_mod._op_line(registry.REGISTRY["set_header_footer"]) in text.splitlines()


# ----------------------------------------- item 2: define_style size, in points

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _call(tool: str, op: str, **args):
    payload, is_error, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, is_error


def _style_sz(path: str, style_id: str) -> str | None:
    import zipfile

    from lxml import etree
    root = etree.fromstring(zipfile.ZipFile(path).read("word/styles.xml"))
    for s in root.findall(f"{{{W_NS}}}style"):
        if s.get(f"{{{W_NS}}}styleId") == style_id:
            sz = s.find(f"{{{W_NS}}}rPr/{{{W_NS}}}sz")
            return None if sz is None else sz.get(f"{{{W_NS}}}val")
    return None


def test_item2_define_style_echoes_the_effective_size(doc):
    """`size: 28` is 28 pt. A model that meant half-points told the user 14 pt,
    because nothing in the result said what was applied."""
    out, err = _call("word_format", "define_style", file_path=doc, style_id="Heading2",
                     name="heading 2", character_formatting={"size": 28, "bold": True})
    assert not err, out
    assert out["applied"] == {"size_pt": 28, "bold": True}, out
    assert _style_sz(doc, "Heading2") == "56"          # half-points on disk


def test_item2_a_size_with_its_unit_is_read_as_points(doc):
    """A size sent as "14pt" used to come back as int() of '14pt14pt'."""
    out, err = _call("word_format", "define_style", file_path=doc, style_id="Heading2",
                     name="heading 2", character_formatting={"size": "14pt"})
    assert not err, out
    assert out["applied"]["size_pt"] == 14, out
    assert _style_sz(doc, "Heading2") == "28"
    assert "normalized_from" in out


@pytest.mark.parametrize("sent", ["14", " 14 pt ", "14PT"])
def test_item2_a_numeric_string_is_the_number_not_a_repeated_string(doc, sent):
    """"14" * 2 is "1414": the old code wrote a 707 pt style, silently."""
    out, err = _call("word_format", "define_style", file_path=doc, style_id="Heading2",
                     name="heading 2", character_formatting={"size_pt": sent})
    assert not err, out
    assert _style_sz(doc, "Heading2") == "28", out


@pytest.mark.parametrize("bad", ["big", "12px", "", True, [12]])
def test_item2_a_size_that_is_no_number_of_points_is_refused_in_plain_words(doc, bad):
    out, err = _call("word_format", "define_style", file_path=doc, style_id="Heading2",
                     name="heading 2", character_formatting={"size_pt": bad})
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    msg = out["error"]["message"]
    assert "size_pt" in msg and "number of points" in msg, msg
    assert "invalid literal" not in msg and "repeat" not in msg, msg


def test_item2_paragraph_numbers_in_a_style_are_checked_too(doc):
    out, err = _call("word_format", "define_style", file_path=doc, style_id="Heading2",
                     name="heading 2", paragraph_formatting={"space_before_pt": "6pt"})
    assert not err, out
    assert out["applied"]["space_before_pt"] == 6, out
    out, err = _call("word_format", "define_style", file_path=doc, style_id="Heading3",
                     name="heading 3", paragraph_formatting={"space_before_pt": "lots"})
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    assert "space_before_pt" in out["error"]["message"]


def test_item2_format_text_reads_a_size_with_its_unit_as_points(doc):
    out, err = _call("word_format", "format_text", file_path=doc, find="Alpha",
                     formatting={"size_pt": "14pt"})
    assert not err, out
    import zipfile
    xml = zipfile.ZipFile(doc).read("word/document.xml").decode("utf-8")
    assert 'w:sz w:val="28"' in xml, xml[:2000]


# ------------------------------- item 3: a folder given for a file, X.docx for X

def _folder_with(tmp_path, name: str, files: list[str]):
    folder = tmp_path / name
    folder.mkdir()
    for f in files:
        (folder / f).write_bytes(b"not a real document")
    return folder


def test_item3_the_folder_refusal_lists_the_word_files_inside_it(tmp_path):
    folder = _folder_with(tmp_path, "q3_reports", ["q3_summary.docx", "q3_detail.docx",
                                                    "notes.txt", "~$q3_summary.docx"])
    out, err = _call("word_read", "get_text", file_path=str(folder))
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    hint = out["error"]["hint"]
    assert "cannot list a folder" in hint, hint
    assert "q3_summary.docx" in hint and "q3_detail.docx" in hint, hint
    assert "notes.txt" not in hint and "~$" not in hint, hint
    assert "Nothing was changed" in out["error"]["message"]


def test_item3_at_most_five_names_and_the_count_of_the_rest(tmp_path):
    folder = _folder_with(tmp_path, "many", [f"f{i}.docx" for i in range(1, 8)])
    out, err = _call("word_read", "get_text", file_path=str(folder))
    hint = out["error"]["hint"]
    assert [f"f{i}.docx" in hint for i in range(1, 8)] == [True] * 5 + [False] * 2, hint
    assert "2 more" in hint, hint


def test_item3_a_folder_with_no_word_files_says_so(tmp_path):
    folder = _folder_with(tmp_path, "empty", ["readme.txt"])
    out, err = _call("word_read", "get_text", file_path=str(folder))
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    hint = out["error"]["hint"]
    assert "cannot list a folder" in hint and "no Word files" in hint, hint


def test_item3_the_engine_and_the_envelope_name_the_files_too(tmp_path):
    from word_mcp import envelope
    from word_mcp.core.errors import SurfaceRefusal
    from word_mcp.core.package import DocxPackage

    folder = _folder_with(tmp_path, "inner.docx", ["a.docx"])
    with pytest.raises(SurfaceRefusal) as caught:
        DocxPackage(folder)
    assert "a.docx" in caught.value.hint, caught.value.hint
    payload = envelope.refusal(PermissionError(13, "Permission denied", str(folder)))
    assert "a.docx" in payload["error"]["hint"], payload


def test_item3_no_listing_outside_the_sandbox(tmp_path, monkeypatch):
    from word_mcp.core import folders

    allowed = tmp_path / "allowed"
    allowed.mkdir()
    outside = _folder_with(tmp_path, "outside", ["secret.docx"])
    monkeypatch.setenv("KS4W_ALLOWED_ROOTS", str(allowed))
    assert folders.folder_hint(str(outside)).count("secret.docx") == 0


def test_item3_not_found_for_x_docx_names_the_folder_x(tmp_path):
    _folder_with(tmp_path, "q3_reports", ["q3_summary.docx"])
    missing = str(tmp_path / "q3_reports.docx")
    out, err = _call("word_read", "get_text", file_path=missing)
    assert err and out["error"]["code"] == "NOT_FOUND", out
    msg = out["error"]["message"]
    assert "folder named q3_reports" in msg and "q3_summary.docx" in msg, msg
    assert missing in msg, msg
    assert "cannot list a folder" in out["error"]["hint"], out


def test_item3_not_found_without_a_folder_of_that_name_is_unchanged(tmp_path):
    from word_mcp import envelope

    out, err = _call("word_read", "get_text", file_path=str(tmp_path / "nothing.docx"))
    assert err and out["error"]["code"] == "NOT_FOUND", out
    assert "folder" not in out["error"]["message"], out
    assert out["error"]["hint"] == envelope.MISSING_FILE_HINT, out


def test_item3_a_new_file_beside_a_folder_of_the_same_stem_is_still_created(tmp_path):
    _folder_with(tmp_path, "report", ["old.docx"])
    out, err = _call("word_document", "create_document", file_path=str(tmp_path / "report.docx"))
    assert not err, out


# ----------------- items 4 and 6: refusals that only the person can clear

import sys  # noqa: E402
from types import SimpleNamespace  # noqa: E402

from test_prompting_files_refused import _encrypted, _with_write_protection  # noqa: E402
from test_crash_record_handling import _disabled_record, office, windows_only  # noqa: E402,F401
from test_crash_record_handling import _plain as _plain_doc, no_word  # noqa: E402,F401
from word_mcp.com import bridge  # noqa: E402
from word_mcp.core.errors import DocumentProtected, ReadOnlyFile  # noqa: E402


def _needs_the_person(msg: str) -> None:
    """The close of a refusal that no tool clears. It used to say "and retry",
    and a model retried four times, wrote a script it could not run, or
    rebuilt the document and copied it over the original."""
    assert "No tool clears this." in msg, msg
    assert "Do not retry" in msg and "copy or rebuild the file" in msg, msg
    assert "and retry" not in msg and "then retry" not in msg, msg


@pytest.mark.parametrize("kind,attrs", [
    ("password_to_modify",
     'w:hash="AAAA" w:salt="BBBB" w:cryptSpinCount="100000" w:algorithmName="SHA-512"'),
    ("read_only_recommended", 'w:recommended="1"')])
def test_item4_a_write_protected_file_refusal_says_no_tool_clears_it(tmp_path, no_word, kind, attrs):
    _plain_doc(tmp_path / "plain.docx")
    f = _with_write_protection(tmp_path, attrs, f"{kind}.docx")
    with pytest.raises(DocumentProtected) as exc:
        bridge.refresh_fields(str(f))
    msg = str(exc.value)
    _needs_the_person(msg)
    assert "General Options" in msg and "file-mode tools work on it" in msg, msg


def test_item4_a_password_to_open_refusal_says_no_tool_clears_it(tmp_path, no_word):
    f = _encrypted(tmp_path)
    with pytest.raises(DocumentProtected) as exc:
        bridge.validate_opens_clean(str(f))
    msg = str(exc.value)
    _needs_the_person(msg)
    assert "Encrypt with Password" in msg, msg


def test_item4_a_legacy_doc_refusal_is_left_alone(tmp_path):
    """A legacy .doc has a remedy a tool can follow (save it as .docx in
    Word is the user's, but nothing here says to retry or to copy round it)."""
    from word_mcp.core.package import _ole_refusal
    msg = str(_ole_refusal(tmp_path / "old.doc"))
    assert "No tool clears this." not in msg, msg


def test_item4_an_opened_read_only_refusal_says_no_tool_clears_it():
    with pytest.raises(DocumentProtected) as exc:
        bridge._refuse_if_opened_read_only(SimpleNamespace(ReadOnly=True), r"C:\docs\terms.docx")
    msg = str(exc.value)
    _needs_the_person(msg)
    assert "General Options" in msg and "nothing was saved" in msg, msg


def test_item4_a_read_only_open_document_refusal_says_no_tool_clears_it():
    with pytest.raises(ReadOnlyFile) as exc:
        bridge._refuse_if_user_doc_read_only(SimpleNamespace(ReadOnly=True), r"C:\docs\terms.docx")
    msg = str(exc.value)
    _needs_the_person(msg)
    assert "Save As" in msg and "nothing was saved" in msg, msg


def test_item4_a_read_only_save_failure_says_no_tool_clears_it():
    class ReadOnlyError(Exception):
        hresult = -2146823133

    def save():
        raise ReadOnlyError("read-only")

    with pytest.raises(ReadOnlyFile) as exc:
        bridge._retry_word_call(save, read_only_path=r"C:\docs\terms.docx")
    msg = str(exc.value)
    _needs_the_person(msg)
    assert "terms.docx" in msg and "nothing was saved" in msg, msg


@windows_only
def test_item4_and_6_the_crash_refusal_quotes_words_question_and_says_no_tool_clears_it(
        office, tmp_path, no_word):
    f = _plain_doc(tmp_path / "contract.docx")
    office.plant("DisabledItems", "R1", _disabled_record(str(f)))
    from word_mcp.core.errors import CrashRecorded
    with pytest.raises(CrashRecorded) as exc:
        bridge.validate_opens_clean(str(f))
    msg = str(exc.value)
    _needs_the_person(msg)
    # Word's own question, so a model stops inventing a "recover the document" step.
    assert ("\"The last time you opened 'contract.docx', it caused a serious error. "
            "Do you still want to open it?\"") in msg, msg
    assert "answer Yes; that clears Word's record" in msg, msg
    assert "recover" not in msg, msg
    assert "file-mode tools work on it as it is" in msg, msg


# ------------------------------------------- item 5: the equation cap, and how to split

def test_item5_the_equation_refusal_names_the_servers_cap_and_how_to_split(doc):
    out, err = _call("word_media", "insert_equation", file_path=doc, latex="x+" * 11_000)
    assert err and out["error"]["code"] == "LIMIT_EXCEEDED", out
    msg, hint = out["error"]["message"], out["error"]["hint"]
    assert "22,000 characters" in msg and "20,000" in msg, msg
    assert "This server" in msg, msg                    # whose limit it is: not Word's
    assert "not changed" in msg, msg
    assert "+" in hint and "=" in hint, hint            # where to split
    assert "instead of repeating the left side" in hint, hint
    assert "tell the user it was split" in hint, hint
    assert out["error"]["details"]["max_latex_chars"] == 20_000, out


# --------------------------------------- item 7: where the signing name came from

from word_mcp.core import authorship  # noqa: E402
from word_mcp.settings import Settings  # noqa: E402


@pytest.fixture
def no_started_plan():
    from word_mcp import runtime
    runtime.reset()
    yield
    runtime.reset()


@pytest.fixture
def office_name(monkeypatch, no_started_plan):
    values = {"UserName": "Jane Q. Reviewer", "UserInitials": "JQR"}
    monkeypatch.setattr(authorship, "_office_value", lambda name: values.get(name))
    return values


def _two_paragraphs(tmp_path) -> str:
    f = str(tmp_path / "a.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "The hearing is on 15 October 2026."},
                              {"text": "The brief closes the review."}])
    return f


def _tracked_calls(f: str, harness, **author):
    """insert, replace, delete and comment, once each, through the surface."""
    def call(tool, op, **args):
        payload, err, _ = harness.call(tool, {"op": op, "args": {"file_path": f, **args, **author}})
        assert not err, payload
        return payload

    return {
        "insert": call("word_edit", "insert_paragraphs", paragraphs=[{"text": "Added."}], track=True),
        "replace": call("word_edit", "search_and_replace",
                        replacements=[{"find": "hearing", "replace": "session"}], track=True),
        "delete": call("word_edit", "delete_paragraphs", start=1, track=True),
        "comment": call("word_review", "manage_comment", action="add", text="Check.",
                        location={"search": {"text": "October"}}),
    }


def test_item7_the_office_user_name_is_the_source_by_default(tmp_path, office_name):
    f = _two_paragraphs(tmp_path)
    out = _tracked_calls(f, fh.start())
    for key in ("insert", "replace", "delete"):
        assert out[key]["tracked_as"] == "Jane Q. Reviewer", out[key]
        assert out[key]["author_source"] == "office_username", out[key]
    assert out["comment"]["author"] == "Jane Q. Reviewer"
    assert out["comment"]["author_source"] == "office_username", out["comment"]
    payload, err, _ = fh.start().call("word_review", {"op": "manage_comment", "args": {
        "file_path": f, "action": "reply", "text": "Done.",
        "comment_id": out["comment"]["comment_id"]}})
    assert not err and payload["author_source"] == "office_username", payload


def test_item7_a_formatted_replace_names_its_source_too(tmp_path, office_name):
    f = _two_paragraphs(tmp_path)
    srv.format_text(f, find="hearing", formatting={"bold": True})
    payload, err, _ = fh.start().call("word_edit", {"op": "search_and_replace", "args": {
        "file_path": f, "replacements": [{"replace": "session"}],
        "find_formatting": {"bold": True}, "track": True}})
    assert not err, payload
    assert payload["tracked_as"] == "Jane Q. Reviewer", payload
    assert payload["author_source"] == "office_username", payload


def test_item7_the_windows_sign_in_stands_in_without_an_office_name(tmp_path, monkeypatch,
                                                                    no_started_plan):
    monkeypatch.setattr(authorship, "_office_value", lambda name: None)
    monkeypatch.setenv("USERNAME", "jdoe")
    out = _tracked_calls(_two_paragraphs(tmp_path), fh.start())
    assert out["insert"]["tracked_as"] == "jdoe"
    assert out["insert"]["author_source"] == "windows_signin", out["insert"]
    assert out["comment"]["author_source"] == "windows_signin", out["comment"]


def test_item7_the_fallback_name_says_so(tmp_path, monkeypatch, no_started_plan):
    monkeypatch.setattr(authorship, "_office_value", lambda name: None)
    for var in ("USERNAME", "USER", "LOGNAME"):
        monkeypatch.delenv(var, raising=False)
    out = _tracked_calls(_two_paragraphs(tmp_path), fh.start())
    assert out["insert"]["tracked_as"] == authorship.FALLBACK_NAME
    assert out["insert"]["author_source"] == "fallback", out["insert"]


@pytest.mark.parametrize("mode", ["user", "assistant"])
def test_item7_a_named_author_is_explicit(tmp_path, office_name, mode):
    out = _tracked_calls(_two_paragraphs(tmp_path), fh.start(Settings(author_mode=mode)),
                         author="Counsel")
    for key in ("insert", "replace", "delete"):
        assert out[key]["tracked_as"] == "Counsel" and out[key]["author_source"] == "explicit"
    assert out["comment"]["author_source"] == "explicit", out["comment"]


def test_item7_the_launch_setting_is_the_source_when_it_chooses_the_label(tmp_path, office_name):
    out = _tracked_calls(_two_paragraphs(tmp_path), fh.start(Settings(author_mode="assistant")))
    assert out["insert"]["tracked_as"] == authorship.ASSISTANT_LABEL
    assert out["insert"]["author_source"] == "setting", out["insert"]
    assert out["comment"]["author_source"] == "setting", out["comment"]


def test_item7_a_write_that_tracks_nothing_has_no_source(tmp_path, office_name):
    payload, err, _ = fh.start().call("word_edit", {"op": "search_and_replace", "args": {
        "file_path": _two_paragraphs(tmp_path),
        "replacements": [{"find": "hearing", "replace": "session"}]}})
    assert not err and "tracked_as" not in payload and "author_source" not in payload, payload


def test_item7_the_live_result_says_whose_name_word_signed(no_started_plan):
    from word_mcp.com import live_ops

    class Rev:
        def __init__(self, author):
            self.Author = author

    def session(*names):
        class S:
            _track_eff = True
            _rev_authors_before = {}

            class doc:  # noqa: N801 (a stand-in for Word's Document)
                Revisions = [Rev(n) for n in names]
        return S()

    # No author asked for: Word signs with its own (Office) user name.
    assert live_ops._tracked_result(session("Word User"), True, None, {})[
        "author_source"] == "office_username"
    # A name asked for that Word did not record: Word's own user name stands.
    asked = live_ops._tracked_result(session("Word User"), True, "Counsel", {})
    assert asked["tracked_as"] == "Word User" and asked["author_source"] == "office_username"
    # Word recorded the name asked for.
    same = live_ops._tracked_result(session("Counsel"), True, "Counsel", {})
    assert same["tracked_as"] == "Counsel" and same["author_source"] == "explicit"


# ------------------------------------ item 8: the read-only file refusal names a copy

def test_item8_the_protected_refusal_proposes_a_copy_name_and_the_duty_to_say_so(tmp_path):
    import os
    import stat

    f = tmp_path / "Supplier Agreement.docx"
    srv.create_document(str(f))
    srv.insert_paragraphs(str(f), [{"text": "From the email."}])
    os.chmod(f, stat.S_IREAD)
    try:
        before = f.read_bytes()
        out, err = _call("word_edit", "insert_paragraphs", file_path=str(f),
                         paragraphs=[{"text": "x"}])
        assert err and out["error"]["code"] == "PROTECTED", out
        msg = out["error"]["message"]
        assert 'Copy it with copy_document to "Supplier Agreement - copy.docx"' in msg, msg
        assert "edit the copy" in msg, msg
        # The duty to tell the user, as the sentence to pass on: the copy's
        # name and why.
        assert ('tell the user: "The change is in Supplier Agreement - copy.docx, because '
                'Supplier Agreement.docx is read-only."') in msg, msg
        assert f.read_bytes() == before
        # The name it proposes is one the copy can really take, and then edits.
        copy = str(tmp_path / "Supplier Agreement - copy.docx")
        out, err = _call("word_document", "copy_document", file_path=str(f), dest_path=copy)
        assert not err, out
        out, err = _call("word_edit", "insert_paragraphs", file_path=copy,
                         paragraphs=[{"text": "x"}])
        assert not err, out
    finally:
        os.chmod(f, stat.S_IWRITE | stat.S_IREAD)


def test_item8_the_general_protected_hint_carries_the_same_duty():
    from word_mcp.surface import copy
    hint = copy.NEW_HINTS["PROTECTED"]
    assert "tell the user the copy's name and why" in hint, hint
