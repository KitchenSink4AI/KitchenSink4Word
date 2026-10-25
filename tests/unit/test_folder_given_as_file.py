"""A FOLDER given where a file belongs answered DOCUMENT_LOCKED ("open in Word
or locked by another process") on most ops and INTERNAL_ERROR ("the
arguments are not the cause") on the rest. Every file argument naming a
folder now refuses BAD_PARAMS before the op runs; the engine and the
envelope say the same for any other path."""

from __future__ import annotations

import contextlib
import shutil
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp import registry
from word_mcp import server as srv
from word_mcp.com import bridge, convert
from word_mcp.surface import dispatch
from word_mcp.surface import examples as ex


@pytest.fixture
def doc(tmp_path) -> str:
    f = str(tmp_path / "doc.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Alpha paragraph."}, {"text": "Beta paragraph."}])
    return f


# ------------------------------------------------------- a folder for a file

@pytest.fixture
def no_word(monkeypatch):
    @contextlib.contextmanager
    def guard(*_a, **_k):
        raise AssertionError("a hidden Word was about to start")
        yield  # pragma: no cover
    monkeypatch.setattr(bridge, "_word", guard)
    monkeypatch.setattr(convert, "_word", guard)


def _fill(value, folder: str, tmp_path: Path, doc: str, n: list):
    if isinstance(value, str):
        if value in ("{doc}", "{form}"):
            return folder
        if value == "{other}":
            n[0] += 1
            other = tmp_path / f"other{n[0]}.docx"
            shutil.copy(doc, other)
            return str(other)
        if value in ("{out}", "{out_pdf}", "{out_csv}", "{out_json}"):
            n[0] += 1
            return str(tmp_path / f"out{n[0]}{dict(out='.docx', out_pdf='.pdf', out_csv='.csv', out_json='.json')[value[1:-1]]}")
        if value == "{dir}":
            n[0] += 1
            d = tmp_path / f"dir{n[0]}"
            d.mkdir()
            return str(d)
        if value in ("{png}", "{csv}", "{absent_pdf}", "{zdb}"):
            return str(tmp_path / ("x" + {"{png}": ".png", "{csv}": ".csv", "{absent_pdf}": ".pdf",
                                          "{zdb}": ".sqlite"}[value]))
        return value
    if isinstance(value, list):
        return [_fill(v, folder, tmp_path, doc, n) for v in value]
    if isinstance(value, dict):
        return {k: _fill(v, folder, tmp_path, doc, n) for k, v in value.items()}
    return value


def test_a_folder_given_for_a_file_refuses_bad_params_on_every_op(tmp_path, doc, no_word):
    folder = tmp_path / "looks.docx"  # a folder named like a document
    folder.mkdir()
    h = fh.start()
    n = [0]
    checked, wrong = 0, []
    for name, spec in sorted(registry.public_ops().items()):
        args = _fill(ex.EXAMPLES.get(name, {}), str(folder), tmp_path, doc, n)
        if name not in ex.NO_FILE:
            args["file_path"] = str(folder)
        named = [k for k, v in args.items()
                 if (k in dispatch.FILE_ARGS and v == str(folder))
                 or (k in dispatch.FILE_LIST_ARGS and isinstance(v, list) and str(folder) in v)]
        if not named:
            continue
        checked += 1
        payload, err, _ = h.call(spec.group, {"op": name, "args": args})
        error = payload.get("error") if isinstance(payload, dict) else None
        if not (err and error and error["code"] == "BAD_PARAMS" and "folder" in error["message"]):
            wrong.append((name, payload))
    assert checked > 90, checked
    assert wrong == [], wrong[:5]
    assert list(folder.iterdir()) == []  # nothing was written into it


def test_a_folder_in_any_other_path_refuses_bad_params(tmp_path, doc, no_word):
    folder = tmp_path / "table_data.csv"  # passes the extension check
    folder.mkdir()
    payload, err, _ = fh.start().call("word_structure", {"op": "import_table", "args": {
        "file_path": doc, "data": str(folder)}})
    assert err and payload["error"]["code"] == "BAD_PARAMS", payload
    assert "folder" in payload["error"]["message"]


def test_the_engine_names_a_folder_too(tmp_path):
    folder = tmp_path / "f.docx"
    folder.mkdir()
    from word_mcp.core.errors import SurfaceRefusal
    from word_mcp.core.package import DocxPackage

    with pytest.raises(SurfaceRefusal, match="is a folder"):
        DocxPackage(folder)


def test_a_path_outside_the_sandbox_is_left_to_the_sandbox(tmp_path, monkeypatch, no_word):
    """The folder check says nothing about a path the sandbox forbids: the
    op's own sandbox refusal answers, as before."""
    allowed = tmp_path / "allowed"
    allowed.mkdir()
    outside = tmp_path / "outside.docx"
    outside.mkdir()
    monkeypatch.setenv("KS4W_ALLOWED_ROOTS", str(allowed))  # read per call
    payload, err, _ = fh.start().call("word_read", {"op": "get_text", "args": {
        "file_path": str(outside)}})
    assert err and "folder" not in payload["error"]["message"], payload
