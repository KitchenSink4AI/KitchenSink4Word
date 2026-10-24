"""A long answer says its total and how to page within its first 2,000 characters.

Claude Code saves an answer that long to a file and shows the model only its
first 2,000 characters. get_outline on a made-up 1,200-heading document came
back cut at 860 headings with an honest page block (total 1200), but the block
was the last key of a 79,000-character answer, so the model never saw it and
told the user the document had 600 headings. A long answer now leads with ok,
file, its page block (or the count of a bare list result), then its other
short values, then its lists; and get_outline takes an offset, so a cut outline
says where its next page starts. Short answers are unchanged.

Made-up documents only."""

from __future__ import annotations

import json

import corpus_shapes as cs
import family_harness as fh

PREVIEW = 2_000


def _heading(i: int) -> str:
    style = "Heading1" if i % 2 else "Heading2"
    return ('<w:p><w:pPr><w:pStyle w:val="%s"/></w:pPr><w:r><w:t xml:space="preserve">%d. Made-up heading</w:t>'
            "</w:r></w:p>" % (style, i))


def _long_outline(path, n=1200):
    return cs.build(path, "".join(_heading(i) + cs.p("Body line %d." % i) for i in range(1, n + 1)))


def _call(h, op, **args):
    payload, is_error, raw = h.call("word_read", {"op": op, "args": args})
    assert not is_error, payload
    return payload, raw.content[0].text


def test_a_cut_outline_says_its_total_and_next_offset_first(tmp_path):
    path = _long_outline(tmp_path / "long.docx")
    h = fh.start()
    payload, text = _call(h, "get_outline", file_path=str(path))
    assert len(text) > PREVIEW
    head = text[:PREVIEW]
    page = payload["page"]
    assert page["total"] == 1200 and page["truncated"] is True and 0 < page["returned"] < 1200
    assert '"total":1200' in head and '"truncated":true' in head
    assert '"next_offset":%d' % page["returned"] in head
    assert list(payload)[:3] == ["ok", "file", "page"]


def test_paging_with_offset_reaches_the_last_heading(tmp_path):
    path = _long_outline(tmp_path / "long.docx")
    h = fh.start()
    seen, offset = [], 0
    while True:
        payload, _text = _call(h, "get_outline", file_path=str(path), offset=offset)
        seen += payload["result"]
        page = payload.get("page") or {}
        if not page.get("next_offset"):
            break
        offset = page["next_offset"]
    assert len(seen) == 1200
    assert [s["text"] for s in seen[:2]] == ["1. Made-up heading", "2. Made-up heading"]
    assert seen[-1]["text"] == "1200. Made-up heading"
    # the last page came back whole and says what it holds
    assert page["total"] == 1200 and page["truncated"] is False and page["offset"] == offset


def test_a_long_whole_list_answer_starts_with_its_count(tmp_path):
    path = cs.build(tmp_path / "paras.docx", "".join(cs.p("Made-up line number %d of the list." % i)
                                                    for i in range(150)))
    h = fh.start()
    payload, text = _call(h, "get_text", file_path=str(path))
    assert len(text) > PREVIEW and "page" not in payload
    assert list(payload)[:3] == ["ok", "file", "count"] and payload["count"] == 150 == len(payload["result"])


def test_a_short_answer_is_unchanged(tmp_path):
    path = _long_outline(tmp_path / "short.docx", n=3)
    h = fh.start()
    payload, text = _call(h, "get_outline", file_path=str(path))
    assert len(text) < PREVIEW
    assert list(payload) == ["ok", "file", "result"] and len(payload["result"]) == 3
    assert json.loads(text) == payload
