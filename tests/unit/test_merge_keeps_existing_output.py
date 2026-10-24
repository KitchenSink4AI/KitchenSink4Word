"""A merge refusal or failure must not replace an existing output.

The merge used to write its first source over the output before the
read-only backstop ran, so a refusal left the existing output replaced
while the message said "nothing was saved". The merge now builds in a work
folder and moves the result onto the output by one atomic replace only after
Word's save and the tidy pass succeed. These tests drive a failure after
staging has begun (the hidden Word raising) and assert the pre-existing
output is byte-for-byte unchanged and no work folder is left behind. No real
Word: _word is replaced by a context manager that raises."""

from __future__ import annotations

import contextlib
import hashlib
from pathlib import Path

import pytest

from word_mcp import server as srv
from word_mcp.com import bridge
from word_mcp.core.errors import DocumentProtected


def _plain(path: Path, text: str) -> Path:
    srv.create_document(str(path))
    srv.insert_paragraphs(str(path), [{"text": text}])
    return path


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _merge_dirs(parent: Path) -> list[Path]:
    return [p for p in parent.iterdir() if p.is_dir() and p.name.startswith(".ks4w-merge-")]


@pytest.fixture
def word_fails_after_staging(monkeypatch):
    """_word raises on enter, standing in for any failure once the merge has
    started staging (a read-only document, a Word error)."""
    @contextlib.contextmanager
    def boom():
        raise DocumentProtected("the merge's first file opened read-only (simulated)")
        yield  # pragma: no cover
    monkeypatch.setattr(bridge, "_word", boom)


def test_an_existing_output_is_untouched_when_the_merge_fails(tmp_path, word_fails_after_staging):
    a = _plain(tmp_path / "a.docx", "Alpha.")
    b = _plain(tmp_path / "b.docx", "Beta.")
    out = _plain(tmp_path / "merged.docx", "The important existing output.")
    before = _sha(out)
    with pytest.raises(DocumentProtected):
        bridge.merge_documents([str(a), str(b)], str(out))
    assert _sha(out) == before, "the existing output was replaced despite the refusal"
    assert _merge_dirs(tmp_path) == [], "a .ks4w-merge-* work folder was left behind"


def test_a_new_output_is_not_created_when_the_merge_fails(tmp_path, word_fails_after_staging):
    a = _plain(tmp_path / "a.docx", "Alpha.")
    b = _plain(tmp_path / "b.docx", "Beta.")
    out = tmp_path / "new_merged.docx"
    with pytest.raises(DocumentProtected):
        bridge.merge_documents([str(a), str(b)], str(out))
    assert not out.exists(), "a partial output was created on failure"
    assert _merge_dirs(tmp_path) == []
