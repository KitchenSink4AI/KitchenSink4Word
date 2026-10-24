"""A search location that finds its text only inside a block-level content
control says so, and names what reaches that text.

A location addresses the body's own paragraphs by their index; a paragraph
inside a block-level content control has no index (get_text lists it with
in_sdt), so a {"search": ...} location cannot point at it. The refusal said
only "search text not found", although get_text shows the text. It now says
where the text is and what reaches it: search_and_replace edits it, and
set_content_control sets the whole control.

Made-up documents only."""

from __future__ import annotations

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.errors import WordMcpError

BLOCK = ('<w:sdt><w:sdtPr><w:alias w:val="Notes"/><w:tag w:val="notes"/><w:id w:val="1501"/></w:sdtPr>'
         "<w:sdtContent>%s%s</w:sdtContent></w:sdt>"
         % (cs.p("Pallets leave from the north dock."), cs.p("Crates wait at the south gate.")))


def test_the_refusal_says_the_text_is_inside_a_block_level_control(tmp_path):
    path = cs.build(tmp_path / "block.docx", cs.p("Opening line.") + BLOCK + cs.p("Closing line."))
    with pytest.raises(WordMcpError) as err:
        srv.insert_paragraphs(str(path), location={"search": {"text": "north dock"}},
                              paragraphs=[{"text": "A made-up new line."}], backup=False)
    msg = str(err.value)
    assert "inside the block-level content control 'Notes'" in msg
    assert "search_and_replace" in msg and "set_content_control" in msg


def test_text_found_nowhere_is_still_plainly_not_found(tmp_path):
    path = cs.build(tmp_path / "plain.docx", cs.p("Opening line.") + BLOCK)
    with pytest.raises(WordMcpError) as err:
        srv.insert_paragraphs(str(path), location={"search": {"text": "west yard"}},
                              paragraphs=[{"text": "A made-up new line."}], backup=False)
    assert "search text not found" in str(err.value) and "content control" not in str(err.value)
