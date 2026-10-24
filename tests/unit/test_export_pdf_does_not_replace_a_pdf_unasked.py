"""com_export_pdf never replaces a PDF that is already at the output path unless asked.

The op used to write over a PDF that was already there without a word. It now refuses, names
the file and the argument that allows it (`overwrite: true`), and touches nothing; with
`overwrite: true` it replaces the PDF as before. Word's own step is played by a stand-in, so
the refusal is proved to happen before Word starts.
"""
from __future__ import annotations

import pytest

from word_mcp import server as srv
from word_mcp.com import bridge

OLD = b"%PDF-1.7\n% the earlier export\n"
NEW = b"%PDF-1.7\n% the new export\n"


@pytest.fixture
def word_calls(monkeypatch):
    calls: list[str] = []

    def word_exports(src, staged, out, timeout=None):
        calls.append(str(out))
        staged.write_bytes(NEW)
        return {}

    monkeypatch.setattr(bridge, "_export_pdf_in_word", word_exports)
    return calls


def _doc(tmp_path):
    p = tmp_path / "Report.docx"
    srv.create_document(str(p), title="R")
    srv.insert_paragraphs(str(p), [{"text": "Body."}], live="off")
    return p


def test_an_existing_pdf_is_refused_and_left_alone(tmp_path, word_calls):
    p = _doc(tmp_path)
    pdf = tmp_path / "Out.pdf"
    pdf.write_bytes(OLD)
    with pytest.raises(FileExistsError) as why:
        bridge.export_pdf(str(p), str(pdf))
    assert "Out.pdf" in str(why.value) and "overwrite" in str(why.value), why.value
    assert pdf.read_bytes() == OLD
    assert word_calls == [], "Word was started for an export that was refused"


def test_the_default_name_next_to_the_document_is_checked_too(tmp_path, word_calls):
    p = _doc(tmp_path)
    pdf = tmp_path / "Report.pdf"
    pdf.write_bytes(OLD)
    with pytest.raises(FileExistsError):
        bridge.export_pdf(str(p))
    assert pdf.read_bytes() == OLD and word_calls == []


def test_overwrite_true_replaces_the_pdf(tmp_path, word_calls):
    p = _doc(tmp_path)
    pdf = tmp_path / "Out.pdf"
    pdf.write_bytes(OLD)
    out = bridge.export_pdf(str(p), str(pdf), overwrite=True)
    assert pdf.read_bytes() == NEW and out["pdf"] == str(pdf)
    assert word_calls == [str(pdf)]


def test_a_new_name_needs_no_flag(tmp_path, word_calls):
    p = _doc(tmp_path)
    pdf = tmp_path / "Fresh.pdf"
    out = bridge.export_pdf(str(p), str(pdf))
    assert pdf.read_bytes() == NEW and out["pdf"] == str(pdf)


def test_the_server_op_takes_the_argument_and_the_surface_refuses_as_a_conflict(tmp_path, word_calls):
    import family_harness as fh

    p = _doc(tmp_path)
    pdf = tmp_path / "Out.pdf"
    pdf.write_bytes(OLD)
    payload, is_error, _ = fh.start().call(
        "word_app", {"op": "com_export_pdf", "args": {"file_path": str(p), "pdf_path": str(pdf)}})
    assert is_error, payload
    assert "overwrite" in str(payload), payload
    assert pdf.read_bytes() == OLD
    payload, is_error, _ = fh.start().call(
        "word_app", {"op": "com_export_pdf",
                     "args": {"file_path": str(p), "pdf_path": str(pdf), "overwrite": True}})
    assert not is_error, payload
    assert pdf.read_bytes() == NEW


def test_the_operation_help_names_the_argument():
    import inspect

    sig = inspect.signature(srv.com_export_pdf)
    assert "overwrite" in sig.parameters and sig.parameters["overwrite"].default is False
    assert "overwrite" in (srv.com_export_pdf.__doc__ or "")
    assert "Read-only" not in (srv.com_export_pdf.__doc__ or "")
