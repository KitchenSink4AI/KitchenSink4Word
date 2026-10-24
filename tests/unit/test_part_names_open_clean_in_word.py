"""Word itself judges the files the part-name tests make and edit.

Each made-up document (test_relationship_targets_resolve's respelled
targets, test_main_part_by_relationship's relocated parts) is opened by a
PRIVATE hidden Word through com_validate_opens_clean before and after an
edit to its headers and body, and a hidden Word of the test's own then reads
each section's header: the edit is in the header the section already had,
and no section gained a second one. Nothing attaches to a user's Word
(hidden_word.guard); the test ends only the hidden Words it or the server
started, by PID.
"""

from __future__ import annotations

import pytest
from lxml import etree

import family_harness as fh
import hidden_word as hw
from part_layouts import build_conventional, names, read
from test_main_part_by_relationship import LAYOUTS, layout_of
from test_relationship_targets_resolve import VARIANTS, variant_doc
from word_mcp import server as srv

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")]

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


@pytest.fixture
def no_word_left(monkeypatch):
    yield from hw.server_words_checked(monkeypatch)


def _opens_clean(h, path) -> dict:
    out, err, _ = h.call("word_app", {"op": "com_validate_opens_clean",
                                      "args": {"file_path": str(path)}})
    assert not err, out
    return out


def _main_name(path) -> str:
    for rel in etree.fromstring(read(path, "_rels/.rels")):
        if (rel.get("Type") or "").endswith("/officeDocument"):
            target = rel.get("Target").lstrip("/")
            return next(n for n in names(path) if n.lower() == target.lower())
    raise AssertionError("no officeDocument relationship")


def _references(path) -> list[list[tuple[str, str]]]:
    body = etree.fromstring(read(path, _main_name(path))).find(f"{{{W}}}body")
    return [sorted((etree.QName(r).localname, r.get(f"{{{W}}}type", "default"))
                   for r in sp if etree.QName(r).localname in ("headerReference", "footerReference"))
            for sp in body.iter(f"{{{W}}}sectPr")]


@pytest.mark.timeout(1200)
def test_edited_part_name_documents_open_clean_with_one_header_per_section(tmp_path, no_word_left):
    base = tmp_path / "base"
    base.mkdir()
    conventional = build_conventional(base)
    (tmp_path / "targets").mkdir()
    (tmp_path / "layouts").mkdir()
    # Word itself refuses a ZIP entry name with a space (measured), so the
    # escaped variant is judged with its percent-escaped targets only.
    files = [variant_doc(conventional, tmp_path / "targets", v, space_entry=False)
             for v in VARIANTS]
    files += [layout_of(conventional, tmp_path / "layouts", layout) for layout in sorted(LAYOUTS)]
    h = fh.start()
    word = None
    with hw.guard(tmp_path):
        try:
            for f in files:
                verdict = _opens_clean(h, f)
                assert verdict["opens_clean"] is True, (f.name, "input", verdict)
                headers_before = {n for n in names(f) if "header" in n.rsplit("/", 1)[-1].lower()}
                srv.set_header_footer(str(f), "header", "Gamma header line", section=1)
                out, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
                    "file_path": str(f), "paragraphs": [{"text": "Delta line in the header"}],
                    "location": {"header": {"section": 0}}}})
                assert not err, out
                srv.insert_paragraphs(str(f), [{"text": "Quince notes added later."}])
                assert {n for n in names(f) if "header" in n.rsplit("/", 1)[-1].lower()} \
                    == headers_before, f.name
                # a first-page header starts as a copy of what the first page
                # showed, picture and its relationship included
                out, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
                    "file_path": str(f), "paragraphs": [{"text": "First page head"}],
                    "location": {"header": {"section": 0, "ref_type": "first"}}}})
                assert not err, out
                for refs in _references(f):
                    assert len(refs) == len(set(refs)), (f.name, refs)
                verdict = _opens_clean(h, f)
                assert verdict["opens_clean"] is True, (f.name, "after the edit", verdict)
            word = hw.HiddenWord()
            for f in files:
                doc = word.app.Documents.Open(str(f), False, True)  # read-only
                word.docs[str(f)] = doc
                assert doc.Sections.Count == 2, f.name
                first = doc.Sections(1).Headers(1).Range.Text
                second = doc.Sections(2).Headers(1).Range.Text
                assert "Alpha header line" in first and "Delta line in the header" in first, (
                    f.name, first)
                assert "Gamma header line" in second and "Beta" not in second, (f.name, second)
                first_page = doc.Sections(1).Headers(2).Range.Text
                assert "First page head" in first_page and "Alpha header line" in first_page, (
                    f.name, first_page)
                doc.Close(0)
                del word.docs[str(f)]
        finally:
            if word is not None:
                assert not word.close(), "a hidden Word of this test had to be ended"
