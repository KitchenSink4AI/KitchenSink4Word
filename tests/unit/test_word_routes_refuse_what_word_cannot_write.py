"""The hidden-Word routes refuse, before Word starts, what their copy could
not replace or Word could not save (file level: Word is never started, and
a test fails loudly if a route tries).

- A file with Windows' Read-only attribute: Word now works on a copy, which
  could not replace it; the refusal is the file tier's (PROTECTED, the
  reason first). It used to surface only after Word had run.
- A working copy whose full path would pass Word's 255 characters.
- A package that is not a zip (a binary .doc) has no links to rewrite.
"""

from __future__ import annotations

import os
import stat
import sys
from pathlib import Path

import pytest

from word_mcp import server as srv
from word_mcp.com import bridge
from word_mcp.core import linkbase
from word_mcp.core.errors import WordMcpError

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="Windows attributes and paths")


@pytest.fixture
def no_word(monkeypatch):
    def refuse(*_a, **_k):
        raise AssertionError("a route started Word for a call it should have refused")

    monkeypatch.setattr(bridge, "_word", refuse)


def _doc(path: Path) -> Path:
    srv.create_document(str(path))
    srv.insert_paragraphs(str(path), [{"text": "Body."}], backup=False)
    return path


def _read_only(path: Path):
    os.chmod(path, stat.S_IREAD)


def _writable(path: Path):
    os.chmod(path, stat.S_IREAD | stat.S_IWRITE)


def test_a_refresh_of_a_read_only_document_is_refused_before_word_starts(tmp_path, no_word):
    doc = _doc(tmp_path / "attachment.docx")
    before = doc.read_bytes()
    _read_only(doc)
    try:
        with pytest.raises(WordMcpError) as err:
            bridge.refresh_fields(str(doc))
    finally:
        _writable(doc)
    msg = str(err.value)
    assert type(err.value).__name__ == "ReadOnlyFile", msg
    assert msg.startswith("Not saved: attachment.docx is read-only in Windows"), msg
    assert '"attachment - copy.docx"' in msg, msg
    assert doc.read_bytes() == before
    assert not [n for n in os.listdir(tmp_path) if n.startswith((".ks4w-w-", "~$"))]


def test_an_output_over_a_read_only_file_is_refused_before_word_starts(tmp_path, no_word):
    a, b = _doc(tmp_path / "a.docx"), _doc(tmp_path / "b.docx")
    out = _doc(tmp_path / "merged.docx")
    before = out.read_bytes()
    _read_only(out)
    try:
        with pytest.raises(WordMcpError) as err:
            bridge.merge_documents([str(a), str(b)], str(out))
    finally:
        _writable(out)
    msg = str(err.value)
    assert type(err.value).__name__ == "ReadOnlyFile", msg
    assert "merged.docx is read-only in Windows" in msg and "Choose another output_path" in msg, msg
    assert out.read_bytes() == before


def test_a_working_copy_past_words_path_limit_is_refused_before_word_starts(
        tmp_path, no_word, monkeypatch):
    doc = _doc(tmp_path / "doc.docx")
    # Word's limit is 255 characters (measured); here it is set just above
    # this document's own path, which the working copy beside it passes.
    limit = len(str(doc)) + 5
    monkeypatch.setattr(bridge, "_WORD_PATH_MAX", limit)
    before = doc.read_bytes()
    with pytest.raises(WordMcpError) as err:
        bridge.refresh_fields(str(doc))
    msg = str(err.value)
    assert f"longer than {limit} characters" in msg and "Nothing was changed" in msg, msg
    assert "beside doc.docx" in msg, msg
    assert doc.read_bytes() == before


def test_a_package_that_is_not_a_zip_keeps_its_bytes(tmp_path):
    payload = b"\xd0\xcf\x11\xe0" + b"\x00" * 60  # an OLE file, as a .doc is
    assert linkbase.rebase(payload, tmp_path / "a", tmp_path / "b") == (payload, 0)
