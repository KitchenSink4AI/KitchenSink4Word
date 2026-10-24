"""Product changes that make results honest for weaker models, one test each,
every call through the family surface the way a client makes it.

Runs with a weaker model found six results that were wrong and told to the
user as done; each came where the server handed a choice back with too little
to go on. The changes: say which text changed (not only an index), list the
matches left alone, say to ask the user when the words do not pick one, give
image lists the id other ops take, and accept the spellings the model reached
for."""

from __future__ import annotations

import zipfile
from pathlib import Path

import docx
import pytest
from lxml import etree

import family_harness as fh
from word_mcp import server as srv
from word_mcp.settings import Settings

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def call(tool, op, h=None, **args):
    payload, err, _ = (h or fh.start()).call(tool, {"op": op, "args": args})
    return payload, err


def ok(tool, op, **args):
    payload, err = call(tool, op, **args)
    assert not err, payload
    return payload


def doc(tmp_path, texts, name="d.docx") -> str:
    f = str(tmp_path / name)
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": t} for t in texts])
    return f


def body_xml(f: str):
    with zipfile.ZipFile(f) as z:
        return etree.fromstring(z.read("word/document.xml"))


# ------------------------------------------------------------ small fixes


@pytest.fixture
def restore_plan():
    from word_mcp import runtime
    saved = runtime._plan
    yield
    runtime._plan = saved


def test_m3_forbidding_word_app_stops_the_status_read_attaching_to_word(monkeypatch, restore_plan):
    from word_mcp.com import bridge, live

    def boom(*a, **k):
        raise AssertionError("com_word_status reached the running Word")
    monkeypatch.setattr(bridge, "word_status", boom)
    monkeypatch.setattr(live, "interactive_status", boom)
    h = fh.start(Settings(forbid=("word_app",)))
    out, err = call("word_read", "com_word_status", h=h)
    assert not err, out
    assert out["probed"] is False and "KS4W_FORBID=word_app" in out["reason"], out
    assert "open_documents" not in out


def test_m6_an_empty_formatting_changes_nothing(tmp_path):
    f = doc(tmp_path, ["Alpha beta"])
    before = Path(f).read_bytes()
    out, err = call("word_format", "format_text", file_path=f, find="beta", formatting={})
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    assert "formatting is empty" in out["error"]["message"]
    assert Path(f).read_bytes() == before


def test_w16_a_chart_without_a_description_fails_the_accessibility_audit(tmp_path):
    f = doc(tmp_path, ["Intro"])
    ok("word_media", "insert_chart", file_path=f, chart_type="bar",
       data={"categories": ["a", "b"], "series": [{"name": "s", "values": [1, 2]}]})
    out = ok("word_read", "validate", file_path=f, checks=["accessibility"])
    text = str(out)
    assert "chart_index" in text and "View Alt Text" in text, out


def test_w20_tracked_changes_say_which_paragraph(tmp_path):
    f = doc(tmp_path, ["First line", "Second has old words"])
    ok("word_edit", "search_and_replace", file_path=f,
       replacements=[{"find": "old", "replace": "new"}], track=True)
    revs = ok("word_review", "get_tracked_changes", file_path=f)
    items = revs if isinstance(revs, list) else revs.get("result", revs.get("changes", []))
    assert items and all(r.get("paragraph") == 1 for r in items), revs


def test_w40_apa_headings_take_the_text_look_and_the_page_number_sits_right(tmp_path):
    f = str(tmp_path / "apa.docx")
    d = docx.Document()
    d.add_heading("Method", level=1)
    d.add_paragraph("Body text.")
    d.core_properties.title = "A Study"
    d.save(f)
    out = ok("word_format", "apply_manuscript_format", file_path=f, style="apa7-professional",
             running_head="A STUDY")
    with zipfile.ZipFile(f) as z:
        styles = etree.fromstring(z.read("word/styles.xml"))
        h1 = next(s for s in styles.findall(W + "style") if s.get(W + "styleId") == "Heading1")
        rpr = h1.find(W + "rPr")
        assert rpr is None or not any(rpr.find(W + t) is not None
                                      for t in ("rFonts", "color", "sz")), etree.tostring(h1)
        hdr = next(n for n in z.namelist() if n.startswith("word/header"))
        tabs = etree.fromstring(z.read(hdr)).iter(W + "tab")
        stops = [(t.get(W + "val"), t.get(W + "pos")) for t in tabs if t.get(W + "pos")]
    assert ("clear", "4680") in stops and ("right", "9360") in stops, stops
    assert any("text's own font" in a for a in out["applied"]), out


def test_w40_a_footer_page_number_left_in_place_is_said(tmp_path):
    f = doc(tmp_path, ["Body"])
    ok("word_structure", "set_page_numbers", file_path=f, position="footer")
    out = ok("word_format", "apply_manuscript_format", file_path=f, style="apa7-student")
    assert any("footer was left in place" in n for n in out["not_applied"]), out


def test_w41_arabic_and_hebrew_paragraphs_are_right_to_left(tmp_path):
    f = doc(tmp_path, ["مرحبا بالعالم.", "שלום עולם.", "Hello world."])
    ps = body_xml(f).find(W + "body").findall(W + "p")
    rtl = [p.find(f"{W}pPr/{W}bidi") is not None for p in ps[-3:]]
    assert rtl == [True, True, False], rtl
    assert ps[-3].find(f"{W}r/{W}rPr/{W}rtl") is not None


def test_nit_template_windows_line_ends_make_paragraphs(tmp_path):
    f = doc(tmp_path, ["{{body}}"])
    ok("word_document", "fill_template", file_path=f, data={"body": "P1\r\n\r\nP2"})
    texts = ["".join(t.text or "" for t in p.iter(W + "t"))
             for p in body_xml(f).find(W + "body").findall(W + "p")]
    assert "P1" in texts and "P2" in texts, texts


def test_nit_a_settings_refusal_reads_as_sentences():
    code, err = fh.stdio_start_only({"KS4W_FORBID": "no_such_op"})
    assert code == 2
    assert ". The server did not start." in err, err


def test_nit_dropped_log_lines_are_counted_at_exit(monkeypatch):
    lines = []

    class _Sink:
        def write(self, s):
            lines.append(s)

        def flush(self):
            pass
    w = srv._NonBlockingStderr(stream=_Sink(), maxsize=8)
    w.dropped = 7
    monkeypatch.setattr(srv, "_STDERR_WRITER", w)
    srv._flush_stderr_at_exit()
    assert any("7 log line(s) were not written" in s for s in lines), lines


# --------------------------------------------- changes found on real documents


def test_ambiguous_refusal_says_to_ask_and_a_pick_lists_the_others(tmp_path):
    f = doc(tmp_path, ["Personnel costs rose.", "Other"])
    srv.create_table(f, [["Personnel", "Budget"], ["a", "b"]])
    out, err = call("word_format", "format_text", file_path=f, find="Personnel",
                    formatting={"bold": True})
    assert err and "ask the user" in out["error"]["message"], out
    out = ok("word_format", "format_text", file_path=f, find="Personnel",
             formatting={"bold": True}, occurrence=2)
    fmt = out["formatted"]
    assert fmt["where"] == "a table cell" and fmt["paragraph_text"] == "Personnel", out
    [other] = out["other_matches_unchanged"]
    assert other["occurrence"] == 1 and other["paragraph"] == 0, other
    assert "tell the user" in out["note"]


def test_apply_style_says_which_paragraphs_by_text(tmp_path):
    f = doc(tmp_path, ["Intro", "Results", "Quote text"])
    out = ok("word_format", "apply_style", file_path=f, style="Quote", range=1)
    assert out["normalized_from"] == {"args": {"range": 1}}, out
    [styled] = out["styled"]
    assert styled == {"index": 1, "text": "Results", "was": "Normal"}, out
    out = ok("word_format", "apply_style", file_path=f, style="Quote", range=[2])
    assert out["styled"][0]["text"] == "Quote text"


def test_format_cells_takes_a_text_colour(tmp_path):
    f = doc(tmp_path, ["x"])
    srv.create_table(f, [["Personnel", "Budget"], ["a", "b"]])
    ok("word_structure", "format_cells", file_path=f, table_index=0,
       targets=[{"row": 0, "cell": 0}], formatting={"text_color": "white"})
    tc = body_xml(f).find(f"{W}body/{W}tbl/{W}tr/{W}tc")
    colors = {c.get(W + "val") for c in tc.iter(W + "color")}
    assert colors == {"FFFFFF"}, colors


def test_image_lists_and_inserts_give_the_id_caption_takes(tmp_path):
    from test_header_footer_content import make_png
    f = doc(tmp_path, ["Figure goes here"])
    out = ok("word_media", "insert_image", file_path=f, image_path=make_png(tmp_path / "p.png"))
    assert out["image_id"] == 0, out
    listed = ok("word_read", "list_elements", file_path=f, type="images")
    assert listed["items"][0]["image_id"] == 0, listed
    ok("word_media", "insert_caption", file_path=f, image_id=out["image_id"], text="A picture")


def test_define_style_updates_without_a_name_and_takes_size(tmp_path):
    f = doc(tmp_path, ["x"])
    ok("word_format", "define_style", file_path=f, style_id="Note", name="Note Text",
       character_formatting={"size_pt": 10})
    out = ok("word_format", "define_style", file_path=f, style_id="Note",
             character_formatting={"font_size_pt": 11})
    assert "normalized_from" in out, out
    with zipfile.ZipFile(f) as z:
        styles = etree.fromstring(z.read("word/styles.xml"))
    note = next(s for s in styles.findall(W + "style") if s.get(W + "styleId") == "Note")
    assert note.find(f"{W}name").get(W + "val") == "Note Text"
    assert note.find(f"{W}rPr/{W}sz").get(W + "val") == "22"
    out, err = call("word_format", "define_style", file_path=f, style_id="Brand")
    assert err and "needs a name" in out["error"]["message"], out


def test_insert_break_takes_section(tmp_path):
    f = doc(tmp_path, ["Cover", "Body"])
    out = ok("word_edit", "insert_break", file_path=f, type="section", location={"paragraph": 0})
    assert out["normalized_from"] == {"args": {"type": "section"}}, out
