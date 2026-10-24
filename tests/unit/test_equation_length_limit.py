"""insert_equation took time quadratic in the LaTeX length (40,000 characters:
24 s; 200,000: past the client's limit), with the server busy throughout.
The quadratic step was lxml moving the converted equation out of its parse
wrapper; it is now copied. LaTeX longer than 20,000 characters refuses
LIMIT_EXCEEDED before any work."""

from __future__ import annotations

import hashlib
import time
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp import server as srv
from word_mcp.ops import equations


def _sha(p) -> str:
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


@pytest.fixture
def doc(tmp_path) -> str:
    f = str(tmp_path / "doc.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Alpha paragraph."}, {"text": "Beta paragraph."}])
    return f


# ------------------------------------------------------------------ equations

def test_an_equation_past_the_limit_refuses_before_any_work(doc, tmp_path):
    before = _sha(doc)
    slots = tmp_path / ".ks4w-backups"

    def listing():
        return sorted((str(p), _sha(p)) for p in slots.rglob("*") if p.is_file())             if slots.exists() else []

    kept = listing()
    h = fh.start()
    t0 = time.monotonic()
    payload, err, _ = h.call("word_media", {"op": "insert_equation", "args": {
        "file_path": doc, "latex": "x+" * 100_000}})
    assert err and payload["error"]["code"] == "LIMIT_EXCEEDED", payload
    assert "20,000" in payload["error"]["message"]
    assert time.monotonic() - t0 < 5
    assert _sha(doc) == before
    assert listing() == kept, "a refused call rotated a backup"


def test_an_equation_at_the_limit_is_inserted_in_linear_time(doc):
    latex = "x+" * (equations.MAX_LATEX_CHARS // 2)
    assert len(latex) == equations.MAX_LATEX_CHARS
    t0 = time.monotonic()
    out = srv.insert_equation(doc, latex=latex, backup=False)
    took = time.monotonic() - t0
    assert out and srv.list_elements(doc, type="equations")
    # The quadratic version took about 6 s at this length on the machine
    # that measured it (13 s at 32,000); the linear one about 1 s.
    assert took < 6, took


def test_the_converted_equation_keeps_its_namespace(doc):
    srv.insert_equation(doc, latex=r"\frac{a}{b} + \sqrt{x}", backup=False)
    import zipfile

    xml = zipfile.ZipFile(doc).read("word/document.xml").decode("utf-8")
    assert "<m:oMath" in xml and "officeDocument/2006/math" in xml
