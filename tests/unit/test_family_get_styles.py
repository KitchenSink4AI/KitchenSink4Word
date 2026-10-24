"""get_styles gains names / type / include_formatting
filters and is paged under the output cap. The default call returns exactly
what it returned before (in-process), and on the wire a long list is cut
with a page block instead of flooding the context."""

from __future__ import annotations

import pytest

import family_harness as fh
from word_mcp import server as srv
from word_mcp.settings import Settings


@pytest.fixture
def doc(tmp_path):
    p = tmp_path / "styles.docx"
    srv.create_document(str(p), title="Styles")
    return str(p)


def test_default_call_is_unchanged(doc):
    from word_mcp.core.package import DocxPackage
    from word_mcp.ops import read as rd
    assert srv.get_styles(doc) == rd.list_styles(DocxPackage(doc))


def test_names_match_ids_and_display_names_case_insensitively(doc):
    got = srv.get_styles(doc, names=["heading1", "Normal"])
    assert {s["id"] for s in got} == {"Heading1", "Normal"}
    by_name = srv.get_styles(doc, names=["heading 1"])
    assert [s["id"] for s in by_name] == ["Heading1"]


def test_type_filter(doc):
    got = srv.get_styles(doc, type="character")
    assert got and all(s["type"] == "character" for s in got)
    with pytest.raises(Exception):
        srv.get_styles(doc, type="bogus")


def test_include_formatting_false_drops_the_formatting(doc):
    got = srv.get_styles(doc, include_formatting=False)
    assert got and all("paragraph_formatting" not in s and "character_formatting" not in s
                       for s in got)


def test_on_the_wire_a_long_list_is_paged(doc):
    h = fh.start(Settings(max_output_chars=3000))
    out, err, res = h.call("word_read", {"op": "get_styles", "args": {"file_path": doc}})
    assert not err and len(res.content[0].text) <= 3000
    assert out["page"]["truncated"] is True and out["page"]["field"] == "result"
    assert out["page"]["omitted"] > 0
