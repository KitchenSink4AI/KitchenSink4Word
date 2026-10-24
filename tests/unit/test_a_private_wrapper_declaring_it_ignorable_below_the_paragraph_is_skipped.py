"""An element of a namespace that an mc:Ignorable attribute lists is skipped by
every reader, wherever that attribute sits above it: on the root, on the
paragraph, or on the element itself or a wrapper below the paragraph. Only the
root and the paragraph were looked at, so a private wrapper declaring the
attribute locally leaked its hidden text into get_text, find_text and the
edit map while the view left it out.

Made-up documents only."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp.core.package import DocxPackage
from word_mcp.ops import _runmap, read, view

MC = cs.MC

LOCAL = ('<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r>'
         '<x:box xmlns:x="urn:synthetic:private" xmlns:mc="%s" mc:Ignorable="x">'
         '<w:r><w:t>SECRET</w:t></w:r></x:box><w:r><w:t>after</w:t></w:r></w:p>' % MC)
# the attribute on an outer wrapper reaches a deeper private element, under a different prefix
OUTER = ('<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r>'
         '<y:outer xmlns:y="urn:synthetic:outer" xmlns:mc="%s" mc:Ignorable="y">'
         '<z:inner xmlns:z="urn:synthetic:inner"><w:r><w:t>SECRET</w:t></w:r></z:inner></y:outer>'
         '<w:r><w:t>after</w:t></w:r></w:p>' % MC)
# the attribute lists a prefix of its own namespace for a sibling, not for this element: shown
NOT_LISTED = ('<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r>'
              '<x:box xmlns:x="urn:synthetic:private" xmlns:k="urn:synthetic:other" xmlns:mc="%s" mc:Ignorable="k">'
              '<w:r><w:t xml:space="preserve">SHOWN </w:t></w:r></x:box><w:r><w:t>after</w:t></w:r></w:p>' % MC)
# the attribute on the paragraph still works
ON_PARAGRAPH = ('<w:p xmlns:mc="%s" mc:Ignorable="x" xmlns:x="urn:synthetic:private">'
                '<w:r><w:t xml:space="preserve">Before </w:t></w:r><x:box><w:r><w:t>SECRET</w:t></w:r></x:box>'
                '<w:r><w:t>after</w:t></w:r></w:p>' % MC)


def _pkg(tmp_path, body):
    return DocxPackage(cs.build(tmp_path / "ign.docx", body))


@pytest.mark.parametrize("body", [LOCAL, OUTER, ON_PARAGRAPH], ids=["local", "outer", "paragraph"])
def test_every_reader_skips_it_the_same_way(tmp_path, body):
    pkg = _pkg(tmp_path, body)
    assert read.get_paragraphs(pkg)[0]["text"] == "Before after"
    assert read.find_text(pkg, "SECRET") == []
    assert "SECRET" not in view.get_document_view(pkg)["view"]
    para = [el for kind, _i, el in read.body_items(pkg) if kind == "paragraph"][0]
    assert _runmap.build_map(para)[0] == "Before after"


def test_a_private_element_not_listed_is_still_shown(tmp_path):
    pkg = _pkg(tmp_path, NOT_LISTED)
    assert read.get_paragraphs(pkg)[0]["text"] == "Before SHOWN after"


def test_a_replace_around_the_hidden_text_leaves_it_alone(tmp_path):
    from word_mcp import server as srv

    path = cs.build(tmp_path / "ign2.docx", LOCAL)
    gone = srv.search_and_replace(str(path), [{"find": "SECRET", "replace": "X"}], backup=False)
    assert gone["total"] == 0
    done = srv.search_and_replace(str(path), [{"find": "after", "replace": "later"}], backup=False)
    assert done["total"] == 1
    assert "SECRET" in cs.part(path)
