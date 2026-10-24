"""Checks that only Word itself can judge: every file written
here is opened by a PRIVATE hidden Word through com_validate_opens_clean.
Nothing attaches to a user's Word (hidden_word.guard confines the ROT and
GetActiveObject to the test's own folder). Each test ends, by PID and
creation time, only the hidden Words the server under test started, and
fails if one was left."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from lxml import etree

import family_harness as fh
import hidden_word as hw
from word_mcp import server as srv

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")]

MAIN = {
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    ".dotx": "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
    ".docm": "application/vnd.ms-word.document.macroEnabled.main+xml",
    ".dotm": "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
}


def main_type(path) -> str | None:
    with zipfile.ZipFile(path) as z:
        ct = etree.fromstring(z.read("[Content_Types].xml"))
    for el in ct:
        if el.get("PartName") == "/word/document.xml":
            return el.get("ContentType")
    return None


@pytest.fixture
def no_word_left(monkeypatch):
    """Every hidden Word the server starts must be gone after the test
    (hidden_word.server_words_checked: a bounded wait, never a foreign Word)."""
    yield from hw.server_words_checked(monkeypatch)


def _opens_clean(h, path: str) -> dict:
    out, err, _ = h.call("word_app", {"op": "com_validate_opens_clean",
                                      "args": {"file_path": path}})
    assert not err, out
    return out


# --------------------------------------------------------------------- document kind


@pytest.mark.timeout(400)
def test_959_created_templates_and_macro_files_open_clean_in_word(tmp_path, no_word_left):
    h = fh.start()
    with hw.guard(tmp_path):
        for ext in (".dotx", ".docm", ".dotm"):
            f = str(tmp_path / f"new{ext}")
            out, err, _ = h.call("word_document", {"op": "create_document",
                                                   "args": {"file_path": f}})
            assert not err, out
            verdict = _opens_clean(h, f)
            assert verdict["opens_clean"] is True, (ext, verdict)


@pytest.mark.timeout(400)
def test_959_a_letterhead_template_built_through_the_server_opens_clean(tmp_path, no_word_left):
    """A .dotx built through the server (page setup, styles,
    footer text, placeholder body), then a copy and a mail merge from it."""
    tpl = str(tmp_path / "letterhead.dotx")
    srv.create_document(tpl)
    srv.insert_paragraphs(tpl, [{"text": "Dear {{name}},"}, {"text": "Body text."}])
    srv.set_header_footer(tpl, "footer", "KitchenSink4AI", include_page_number=True)
    h = fh.start()
    with hw.guard(tmp_path):
        assert _opens_clean(h, tpl)["opens_clean"] is True
        copy = str(tmp_path / "copy.docx")
        out, err, _ = h.call("word_document", {"op": "copy_document",
                                               "args": {"file_path": tpl, "dest_path": copy}})
        assert not err, out
        assert _opens_clean(h, copy)["opens_clean"] is True
        out, err, _ = h.call("word_document", {"op": "mail_merge", "args": {
            "template_path": tpl, "data_rows": [{"name": "Ann"}],
            "output_dir": str(tmp_path / "merged")}})
        assert not err, out
        assert _opens_clean(h, out["outputs"][0])["opens_clean"] is True


@pytest.mark.timeout(500)
def test_959_word_saves_a_comparison_as_the_kind_its_name_says(tmp_path, no_word_left):
    a, b = str(tmp_path / "a.docx"), str(tmp_path / "b.docx")
    for p, text in ((a, "The hearing is in October."), (b, "The hearing is in November.")):
        srv.create_document(p)
        srv.insert_paragraphs(p, [{"text": text}])
    out_path = str(tmp_path / "redline.dotx")
    h = fh.start()
    with hw.guard(tmp_path):
        out, err, _ = h.call("word_app", {"op": "com_multi_document", "args": {
            "action": "compare", "files": [a, b], "output_path": out_path}})
        assert not err, out
        assert main_type(out_path) == MAIN[".dotx"]
        assert _opens_clean(h, out_path)["opens_clean"] is True


# --------------------------------------------------------------------- headers and footers


@pytest.mark.timeout(400)
def test_960_a_header_with_a_logo_table_and_text_opens_clean(tmp_path, no_word_left):
    """The letterhead built entirely through the server: a floating logo, a
    two-cell table and contact lines in the header, a first-page footer with
    a page number, and a picture in the body (drawing ids unique)."""
    import test_header_footer_content as th
    f, logo = th.letterhead(tmp_path)
    h = fh.start()
    out, err, _ = h.call("word_media", {"op": "insert_image", "args": {
        "file_path": f, "image_path": logo, "location": {"header": {}, "position": "start"},
        "wrap": "square", "position": {"horizontal": {"relative_to": "margin", "align": "left"},
                                       "vertical": {"relative_to": "paragraph", "offset_pt": 0}}}})
    assert not err, out
    out, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": f, "paragraphs": [{"text": "First page footer"}],
        "location": {"footer": {"ref_type": "first"}}}})
    assert not err, out
    out, err, _ = h.call("word_media", {"op": "insert_image", "args": {
        "file_path": f, "image_path": logo}})
    assert not err, out
    with hw.guard(tmp_path):
        verdict = _opens_clean(h, f)
    assert verdict["opens_clean"] is True, verdict


# --------------------------------------------------------------------- font embedding


@pytest.mark.timeout(300)
def test_961_word_reads_the_embed_fonts_switches_we_write(tmp_path):
    """Word itself (a private hidden instance of the test's own) reports the
    switches as set: Document.EmbedTrueTypeFonts and SaveSubsetFonts."""
    f = str(tmp_path / "brand.dotx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Brand template"}])
    srv.set_document_properties(f, embed_fonts=True, embed_fonts_subset=True)
    word = hw.HiddenWord()
    try:
        doc = word.open(f)
        assert bool(doc.EmbedTrueTypeFonts) is True
        assert bool(doc.SaveSubsetFonts) is True
    finally:
        survivors = word.close()
    assert not survivors


# --------------------------------------------------------- line breaks in text


@pytest.mark.timeout(300)
def test_w02_word_shows_a_filled_address_on_separate_lines(tmp_path):
    """A real letter: a multi-line address filled into a template.
    Word's own reading of the paragraph holds manual line breaks (chr 11),
    and the body block became two paragraphs."""
    f = str(tmp_path / "letter.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "{{address}}"}, {"text": "{{body}}"}])
    srv.fill_template(f, {"address": "Acme Ltd\n12 Main St\nPort Wren",
                          "body": "One.\n\nTwo."})
    word = hw.HiddenWord()
    try:
        doc = word.open(f)
        first = doc.Paragraphs(1).Range.Text
        texts = [doc.Paragraphs(i).Range.Text for i in range(1, doc.Paragraphs.Count + 1)]
    finally:
        survivors = word.close()
    assert not survivors
    assert first == "Acme Ltd\x0b12 Main St\x0bPort Wren\r", repr(first)
    assert "One.\r" in texts and "Two.\r" in texts, texts


# ----------------------------------------------------------------- theme fonts


@pytest.mark.timeout(300)
def test_w33_word_renders_the_heading_in_the_font_define_style_set(tmp_path):
    """A real memo: Heading 1 restyled to Georgia 20. Word itself
    reports the heading paragraph in Georgia (it rendered Calibri before)."""
    f = str(tmp_path / "memo.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Quarterly memo", "heading_level": 1},
                              {"text": "Body."}])
    srv.define_style(f, "Heading1", "heading 1",
                     character_formatting={"font": "Georgia", "size_pt": 20})
    word = hw.HiddenWord()
    try:
        doc = word.open(f)
        rng = doc.Paragraphs(1).Range
        name, size = str(rng.Font.Name), float(rng.Font.Size)
    finally:
        survivors = word.close()
    assert not survivors
    assert (name, size) == ("Georgia", 20.0), (name, size)


# ------------------------------------------------------------ watermark colour


@pytest.mark.timeout(300)
def test_w34_word_paints_the_watermark_in_the_colour_asked(tmp_path):
    """From a real document: a bare-hex watermark colour. Word reads the shape's fill
    as silver (it painted white before)."""
    f = str(tmp_path / "wm.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Body."}])
    srv.set_watermark(f, {"text": "DRAFT", "color": "C0C0C0"})
    word = hw.HiddenWord()
    try:
        doc = word.open(f)
        shapes = doc.Sections(1).Headers(1).Shapes
        rgb = int(shapes(1).Fill.ForeColor.RGB) if shapes.Count else None
    finally:
        survivors = word.close()
    assert not survivors
    assert rgb == 0xC0C0C0, hex(rgb or 0)


# ----------------------------------------------- live writes and Track Changes


@pytest.mark.timeout(600)
def test_w07_live_writes_follow_the_open_documents_track_changes(tmp_path):
    """From a real document: Track Changes switched on in the open document, then
    live insert_paragraphs, search_and_replace and delete_paragraphs without
    a track argument. Word itself counts a new revision after each; with
    track=false the write is untracked; the user's Office name is never
    changed."""
    root = tmp_path / "w07"
    root.mkdir()
    doc = hw.make_doc(root / "live.docx", ["Title line", "Alpha paragraph.", "Beta paragraph.",
                                           "Gamma paragraph."])
    word = hw.HiddenWord()
    try:
        d = word.open(doc)
        d.TrackRevisions = True
        name_before = word.app.UserName
        h = fh.start()
        results = []
        with hw.guard(root):
            for tool, op, args in (
                ("word_edit", "insert_paragraphs", {"paragraphs": [{"text": "Added."}]}),
                ("word_edit", "search_and_replace", {"replacements": [
                    {"find": "Alpha", "replace": "Omega"}]}),
                ("word_edit", "delete_paragraphs", {"start": 3, "end": 3}),
            ):
                before = int(d.Revisions.Count)
                out, err, _ = h.call(tool, {"op": op, "args": {
                    "file_path": doc, "live": "force", **args}})
                assert not err, (op, out)
                delta = int(d.Revisions.Count) - before
                if op == "delete_paragraphs":
                    # Word may fold a deletion into a neighbouring revision;
                    # a TRACKED deletion leaves the text in the document.
                    delta = 1 if "Gamma paragraph." in str(d.Content.Text) else 0
                results.append((op, delta, out))
                assert word.app.UserName == name_before
            before = int(d.Revisions.Count)
            out, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
                "file_path": doc, "live": "force", "track": False,
                "paragraphs": [{"text": "Untracked."}]}})
            assert not err, out
            untracked_delta = int(d.Revisions.Count) - before
        assert bool(d.TrackRevisions) is True  # restored after the untracked write
    finally:
        assert word.close() == set()
    for op, delta, out in results:
        assert delta > 0, (op, out)
        assert out.get("tracked") is True and out.get("track_from_document_setting") is True, out
        # Word may fold a deletion into a neighbour, so no new author shows
        assert out.get("author_effective") or op == "delete_paragraphs", out
    assert untracked_delta == 0


# ---------------------------------------------- a formatted replace is tracked


def test_w15_a_formatted_replace_records_a_tracked_change(tmp_path):
    """File route (no Word needed, kept here beside): search_and_replace
    with find_formatting and track=true writes w:del + w:ins."""
    f = str(tmp_path / "fmt.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Bold words and plain words."}])
    srv.format_text(f, find="Bold words", formatting={"bold": True})
    out, err, _ = fh.start().call("word_edit", {"op": "search_and_replace", "args": {
        "file_path": f, "replacements": [{"find": "words", "replace": "terms"}],
        "find_formatting": {"bold": True}, "track": True, "author": "Reviewer"}})
    assert not err and out["total"] == 1 and out["tracked_as"] == "Reviewer", out
    with zipfile.ZipFile(f) as z:
        xml = z.read("word/document.xml").decode()
    assert "<w:del " in xml and "<w:ins " in xml and 'w:author="Reviewer"' in xml


# -------------------------------------- a merge keeps the chapters' formatting


@pytest.mark.timeout(600)
def test_w32_a_com_merge_keeps_the_chapters_fonts_and_front_matter_numbering(tmp_path,
                                                                           no_word_left):
    """From a real document: split chapters merged back through Word. Every paragraph
    keeps the chapters' Times New Roman 12 (it became Calibri 11) and the
    first file's roman page numbering survives."""
    chapters = []
    for i, text in enumerate(("Front matter", "Chapter one text.", "Chapter two text.")):
        f = str(tmp_path / f"{i:02d}.docx")
        srv.create_document(f)
        srv.define_style(f, "Normal", "Normal",
                         character_formatting={"font": "Times New Roman", "size_pt": 12})
        srv.insert_paragraphs(f, [{"text": text}, {"text": "More text."}])
        chapters.append(f)
    srv.set_page_numbers(chapters[0], position="footer",
                         format={"number_format": "lowerRoman"})
    out = str(tmp_path / "merged.docx")
    h = fh.start()
    with hw.guard(tmp_path):
        res, err, _ = h.call("word_app", {"op": "com_multi_document", "args": {
            "action": "merge", "files": chapters, "output_path": out}})
        assert not err, res
    word = hw.HiddenWord()
    try:
        doc = word.open(out)
        fonts = set()
        for i in range(1, doc.Paragraphs.Count + 1):
            rng = doc.Paragraphs(i).Range
            if str(rng.Text).strip():
                fonts.add((str(rng.Font.Name), float(rng.Font.Size)))
        roman = int(doc.Sections(1).Footers(1).PageNumbers.NumberStyle)
    finally:
        assert word.close() == set()
    assert fonts == {("Times New Roman", 12.0)}, fonts
    assert roman == 2, roman  # wdPageNumberStyleLowercaseRoman


# --------------------------------------------------------------------- live insert keeps item formatting


@pytest.mark.timeout(600)
def test_919_a_live_insert_keeps_each_items_formatting(tmp_path):
    root = tmp_path / "w919"
    root.mkdir()
    doc = hw.make_doc(root / "live.docx", ["Title line", "Alpha paragraph."])
    word = hw.HiddenWord()
    try:
        d = word.open(doc)
        h = fh.start()
        with hw.guard(root):
            out, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
                "file_path": doc, "live": "force", "paragraphs": [
                    {"text": "Loud line", "formatting": {"bold": True, "color": "FF0000",
                                                         "size_pt": 20}}]}})
            assert not err, out
            last = d.Paragraphs(d.Paragraphs.Count).Range
            got = (str(last.Text).strip(), bool(last.Font.Bold), float(last.Font.Size),
                   int(last.Font.Color))
            out, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
                "file_path": doc, "live": "force", "paragraphs": [
                    {"text": "x", "formating": {"bold": True}}]}})
    finally:
        assert word.close() == set()
    assert got == ("Loud line", True, 20.0, 0x0000FF), got  # Word stores BGR
    assert err and out["error"]["code"] == "BAD_PARAMS" and "formatting" in out["error"]["message"]

