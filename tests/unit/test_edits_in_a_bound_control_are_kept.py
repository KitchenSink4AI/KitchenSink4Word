"""An edit to a content control bound to the document's data is kept, or
refused with the reason; it is never silently undone.

Word fills a bound control from its data (a custom XML part) every time it
opens the file. A replace inside the control, tracked or not, reported
success, but the data kept the old value, so Word showed the old text and no
revision (measured in Word on made-up files). set_content_control_value now
writes the data as well, and any other change to a bound control's text
that the data does not hold is refused with the reason, nothing saved.

Made-up documents only."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.errors import WordMcpError
from word_mcp.core.package import DocxPackage
from word_mcp.ops import forms, read


def _bound(tmp_path, *, plain=True):
    return cs.control_doc(tmp_path / "bound.docx", plain=plain, bound=True)


def test_set_content_control_value_writes_the_bound_data(tmp_path):
    path = _bound(tmp_path)
    pkg = DocxPackage(path)
    forms.set_content_control_value(pkg, "Harbour Crates Limited", index=0)
    pkg.save(do_backup=False)
    assert "<client>Harbour Crates Limited</client>" in cs.part(path, "customXml/item1.xml")
    assert "Harbour Crates Limited" in read.get_paragraphs(DocxPackage(path))[0]["text"]


@pytest.mark.parametrize("track", [True, False], ids=["tracked", "untracked"])
def test_a_replace_inside_a_bound_control_refuses_and_saves_nothing(tmp_path, track):
    path = _bound(tmp_path)
    before = path.read_bytes()
    with pytest.raises(WordMcpError, match="bound to the document's data"):
        srv.search_and_replace(str(path), [{"find": "Marlow", "replace": "Harbour"}], track=track,
                               author="Sample Proofreader", backup=False)
    assert path.read_bytes() == before


def test_a_replace_outside_the_bound_control_still_works(tmp_path):
    path = _bound(tmp_path)
    srv.search_and_replace(str(path), [{"find": "pallets", "replace": "crates"}], backup=False)
    assert "ordered more crates." in read.get_paragraphs(DocxPackage(path))[0]["text"]


def test_a_replace_in_a_control_that_is_not_bound_still_works(tmp_path):
    path = cs.control_doc(tmp_path / "unbound.docx", plain=True, bound=False)
    srv.search_and_replace(str(path), [{"find": "Marlow", "replace": "Harbour"}], backup=False)
    assert "Harbour Crates Limited" in read.get_paragraphs(DocxPackage(path))[0]["text"]
