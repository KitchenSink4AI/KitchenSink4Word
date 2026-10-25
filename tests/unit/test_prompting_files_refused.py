"""A file Word would stop and ask about must never reach the server's hidden
Word.

An encrypted .docx made the invisible Word show a VISIBLE "Password" dialog
on the user's desktop (DisplayAlerts does not suppress it). Every hidden-Word
route refuses, before Word starts, a file that is encrypted (password to
open); and the one place that opens files passes a dummy password, so a file
that slips past makes Word raise instead of asking.

Measured on a private desktop with files Word made: a password
to modify or "read-only recommended" refuses only where it must. Routes that
only read the file open it with no dialog. Routes that save the opened file
in place (com_refresh_fields, and a merge's first file, which the merged
document starts as a copy of) refuse both, because Word opens such a file
read-only and the save stops at its Save As dialog. Routes that open for
editing without saving in place (proofing, the encrypted copy) refuse a
password to modify, which Word will not open for editing. None of these tests starts Word:
`_word` is replaced by a guard that fails the test if a route reaches it."""

from __future__ import annotations

import ast
import contextlib
import inspect
import zipfile
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp import server as srv
from word_mcp.com import bridge, convert
from word_mcp.core.errors import DocumentProtected

OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


class WordWouldStart(AssertionError):
    pass


@pytest.fixture
def no_word(monkeypatch):
    @contextlib.contextmanager
    def guard(*_a, **_k):
        raise WordWouldStart("a hidden Word was about to start")
        yield  # pragma: no cover
    monkeypatch.setattr(bridge, "_word", guard)
    monkeypatch.setattr(convert, "_word", guard)
    monkeypatch.setattr(bridge, "_open_in_running_word", lambda p: False, raising=False)


def _plain(tmp_path, name="plain.docx") -> Path:
    f = tmp_path / name
    srv.create_document(str(f))
    srv.insert_paragraphs(str(f), [{"text": "Body text."}])
    return f


def _encrypted(tmp_path) -> Path:
    f = tmp_path / "locked.docx"
    f.write_bytes(OLE + b"\x00" * 504)  # the container magic is what Word reacts to
    return f


def _with_write_protection(tmp_path, attrs: str, name: str) -> Path:
    src = _plain(tmp_path, "wp_src.docx")
    out = tmp_path / name
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/settings.xml":
                data = data.replace(b"<w:zoom", f"<w:writeProtection {attrs}/><w:zoom".encode(), 1)
                assert b"writeProtection" in data
            zout.writestr(item, data)
    return out


ROUTES = {
    "validate_opens_clean": lambda f, o: bridge.validate_opens_clean(str(f)),
    "export_pdf": lambda f, o: bridge.export_pdf(str(f), str(o / "x.pdf")),
    "refresh_fields": lambda f, o: bridge.refresh_fields(str(f)),
    "readability_statistics": lambda f, o: bridge.readability_statistics(str(f)),
    "proofing_errors": lambda f, o: bridge.proofing_errors(str(f)),
    "compare_documents": lambda f, o: bridge.compare_documents(str(o / "plain.docx"), str(f), str(o / "c.docx")),
    "combine_documents": lambda f, o: bridge.combine_documents(str(f), str(o / "plain.docx"), str(o / "k.docx")),
    "merge_documents": lambda f, o: bridge.merge_documents([str(o / "plain.docx"), str(f)], str(o / "m.docx")),
    "save_with_password": lambda f, o: bridge.save_with_password(str(f), str(o / "p.docx"), password="x"),
}


#: where each write protection is still refused, per route.
#: Every route not listed for a kind lets that file through to Word.
WRITE_PROTECTION_REFUSED = {
    "password_to_modify": {"refresh_fields", "merge_documents_first", "proofing_errors",
                           "save_with_password"},
    "read_only_recommended": {"refresh_fields", "merge_documents_first"},
}
ROUTES_WITH_MERGE_FIRST = {
    **ROUTES,
    "merge_documents_first": lambda f, o: bridge.merge_documents([str(f), str(o / "plain.docx")],
                                                                 str(o / "m.docx")),
}


@pytest.mark.parametrize("kind", ["password_to_modify", "read_only_recommended"])
@pytest.mark.parametrize("route", sorted(ROUTES_WITH_MERGE_FIRST))
def test_a_write_protected_file_is_refused_only_where_word_would_stop(route, kind, tmp_path,
                                                                     no_word):
    _plain(tmp_path)
    attrs = ('w:hash="AAAA" w:salt="BBBB" w:cryptSpinCount="100000" w:algorithmName="SHA-512"'
             if kind == "password_to_modify" else 'w:recommended="1"')
    f = _with_write_protection(tmp_path, attrs, f"{kind}.docx")
    if route in WRITE_PROTECTION_REFUSED[kind]:
        with pytest.raises(DocumentProtected) as exc:
            ROUTES_WITH_MERGE_FIRST[route](f, tmp_path)
        msg = str(exc.value)
        assert ("password to modify" in msg) == (kind == "password_to_modify"), msg
        assert "General Options" in msg, msg
    else:
        with pytest.raises(WordWouldStart):  # through the checks, to Word itself
            ROUTES_WITH_MERGE_FIRST[route](f, tmp_path)
    assert not (tmp_path / "m.docx").exists()  # a refused merge wrote nothing


@pytest.mark.parametrize("route", sorted(ROUTES))
def test_an_encrypted_file_is_refused_before_word_starts_on_every_route(route, tmp_path, no_word):
    _plain(tmp_path)
    with pytest.raises(DocumentProtected, match="password to open"):
        ROUTES[route](_encrypted(tmp_path), tmp_path)


def test_every_route_that_starts_word_checks_its_files_first():
    """Source guard: in bridge.py, every function that starts Word calls
    _refuse_unopenable BEFORE its `with _word()`. A new route that forgets
    it fails here."""
    tree = ast.parse(inspect.getsource(bridge))
    missing = []
    for fn in tree.body:
        if not isinstance(fn, ast.FunctionDef) or fn.name in ("_word",):
            continue
        word_lines = [n.lineno for n in ast.walk(fn) if isinstance(n, ast.Call)
                      and getattr(n.func, "id", None) == "_word"]
        if not word_lines:
            continue
        checks = [n.lineno for n in ast.walk(fn) if isinstance(n, ast.Call)
                  and getattr(n.func, "id", None) == "_refuse_unopenable"]
        if not checks or min(checks) > min(word_lines):
            missing.append(fn.name)
    assert missing == [], missing


def test_word_is_given_a_password_so_it_raises_instead_of_asking():
    from word_mcp.com import callargs
    calls = []
    monkey = callargs.call

    class App:
        class Documents:
            @staticmethod
            def Open(*a):  # noqa: N802 (Word's name)
                calls.append(a)

    try:
        callargs.call = lambda fn, name, **kw: (calls.append(kw), object())[1]
        bridge._open(App(), Path(__file__), read_only=True)
    finally:
        callargs.call = monkey
    kw = calls[0]
    for key in ("PasswordDocument", "PasswordTemplate", "WritePasswordDocument",
                "WritePasswordTemplate"):
        assert kw.get(key) == bridge._NO_PASSWORD, (key, kw)
    sig = callargs.SIGNATURES["Documents.Open"]
    assert all(k in sig for k in kw)


def test_an_encrypted_pdf_is_refused_before_word_starts(tmp_path, no_word):
    # The shape of an encrypted PDF's end: its trailer names /Encrypt.
    pdf = tmp_path / "secret.pdf"
    nl = b"\n"
    pdf.write_bytes(b"%PDF-1.7" + nl + b"1 0 obj << /Type /Catalog >> endobj" + nl
                    + b"trailer" + nl + b"<< /Root 1 0 R /Encrypt 5 0 R /Size 6 >>" + nl
                    + b"%%EOF" + nl)
    with pytest.raises(DocumentProtected, match="password-protected PDF"):
        convert.import_pdf(str(pdf), str(tmp_path / "out.docx"))


def test_the_surface_answers_protected_and_starts_no_word(tmp_path, no_word):
    f = _encrypted(tmp_path)
    h = fh.start()
    payload, is_error, _ = h.call("word_app", {"op": "com_validate_opens_clean",
                                               "args": {"file_path": str(f)}})
    assert is_error, payload
    # the same answer file mode gives for the same file
    file_mode, _, _ = h.call("word_read", {"op": "get_document_info", "args": {"file_path": str(f)}})
    assert payload["error"]["code"] == file_mode["error"]["code"], (payload, file_mode)
    assert "password to open" in payload["error"]["message"]
