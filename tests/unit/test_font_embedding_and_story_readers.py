"""Font embedding (the switch Word keeps in its Save options) and readers that
were blind to headers, footers and notes, plus related items that need no
Word. Every call goes through the family surface the way a client makes it."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path

import pytest
from lxml import etree

import family_harness as fh
from word_mcp import server as srv

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def call(tool, op, **args):
    payload, err, _ = fh.start().call(tool, {"op": op, "args": args})
    return payload, err


def part_xml(path, name) -> etree._Element:
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read(name))


def settings_names(path) -> list[str]:
    return [etree.QName(c).localname for c in part_xml(path, "word/settings.xml")]


# --------------------------------------------------------------------- font embedding


def test_961_embed_fonts_switch_is_written_in_schema_order_and_read_back(tmp_path):
    f = str(tmp_path / "brand.dotx")
    srv.create_document(f)
    out, err = call("word_document", "set_document_properties", file_path=f,
                    embed_fonts=True, embed_fonts_subset=True)
    assert not err, out
    assert out["embed_fonts"] is True and out["embed_fonts_subset"] is True, out
    assert "embed_fonts_note" in out, out  # nothing is embedded until Word saves
    names = settings_names(f)
    assert "embedTrueTypeFonts" in names and "saveSubsetFonts" in names
    assert names.index("embedTrueTypeFonts") < names.index("saveSubsetFonts")
    for later in ("defaultTabStop", "characterSpacingControl", "compat", "rsids"):
        if later in names:
            assert names.index("saveSubsetFonts") < names.index(later), names
    info, err = call("word_read", "get_document_info", file_path=f)
    assert info["embed_fonts"] is True and info["embed_fonts_subset"] is True, info
    assert info["file_type"] == "template"


def test_961_embed_fonts_off_removes_both_switches(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.set_document_properties(f, embed_fonts=True, embed_fonts_subset=True)
    out, err = call("word_document", "set_document_properties", file_path=f, embed_fonts=False)
    assert not err and out["embed_fonts"] is False, out
    names = settings_names(f)
    assert "embedTrueTypeFonts" not in names and "saveSubsetFonts" not in names
    info, _ = call("word_read", "get_document_info", file_path=f)
    assert "embed_fonts" not in info


def test_961_subset_without_embedding_is_refused(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    before = Path(f).read_bytes()
    out, err = call("word_document", "set_document_properties", file_path=f,
                    embed_fonts_subset=True)
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    out, err = call("word_document", "set_document_properties", file_path=f,
                    embed_fonts=False, embed_fonts_subset=True)
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    assert Path(f).read_bytes() == before


# --------------------------------------------------------------------- headers, footers and notes


def _hf_doc(tmp_path) -> str:
    """The issue's letterhead shape: a table and a picture in the header,
    a PAGE field in the footer, plain body text."""
    import test_header_footer_content as th
    f = str(tmp_path / "lh.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Body text."}])
    logo = th.make_png(tmp_path / "logo.png")
    srv.create_table(f, [["", "Contact"]], location={"header": {}}, header_row=False)
    srv.insert_image(f, logo, location={"header": {}}, width_pt=90)
    srv.set_header_footer(f, "footer", "Brand", include_page_number=True)
    return f


def test_962_document_info_counts_header_and_footer_content(tmp_path):
    f = _hf_doc(tmp_path)
    info, err = call("word_read", "get_document_info", file_path=f)
    assert not err, info
    assert info["images"] == 0 and info["tables"] == 0  # the body's, unchanged
    assert info["header_footer_images"] == 1 and info["header_footer_tables"] == 1, info


def test_962_validate_core_counts_and_balances_fields_in_every_part(tmp_path):
    f = _hf_doc(tmp_path)
    out, err = call("word_read", "validate", file_path=f)
    assert not err, out
    core = out["results"]["core"]["findings"]
    assert core["simple_fields"] >= 1, core
    assert any(p.startswith("word/footer") for p in core["fields_by_part"]), core
    # a broken complex field in the footer is caught (the body is fine)
    with zipfile.ZipFile(f) as z:
        parts = {i.filename: z.read(i.filename) for i in z.infolist()}
    footer = next(n for n in parts if n.startswith("word/footer"))
    parts[footer] = parts[footer].replace(
        b"</w:p></w:ftr>",
        b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        b'<w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r></w:p></w:ftr>')
    with zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    out, err = call("word_read", "validate", file_path=f)
    core = out["results"]["core"]["findings"]
    assert core["fields_balanced"] is False and out["passed"] is False, core
    assert core["fields_by_part"][footer]["begins"] == 1, core


def test_962_tracked_changes_in_a_header_are_read_and_resolved(tmp_path):
    f = str(tmp_path / "t.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Body."}])
    out, err = call("word_edit", "insert_paragraphs", file_path=f,
                    paragraphs=[{"text": "Draft header"}], location={"header": {}},
                    track=True, author="Reviewer")
    assert not err, out
    revs, err = call("word_read", "get_tracked_changes", file_path=f)
    assert not err, revs
    blob = json.dumps(revs)
    assert "word/header" in blob and "Reviewer" in blob, blob[:800]
    out, err = call("word_review", "resolve_revisions", file_path=f, action="accept")
    assert not err and out["revisions_resolved"] >= 1, out
    revs, err = call("word_read", "get_tracked_changes", file_path=f)
    assert "word/header" not in json.dumps(revs), revs


def test_962_accessibility_and_resolution_checks_see_a_header_picture(tmp_path):
    f = _hf_doc(tmp_path)
    out, err = call("word_read", "validate", file_path=f,
                    checks=["accessibility", "image_resolution"])
    assert not err, out
    alt = out["results"]["accessibility"]["findings"]["findings"]["images_missing_alt_text"]
    assert any((a.get("location") or {}).get("part", "").startswith("word/header") for a in alt), alt
    res = out["results"]["image_resolution"]["findings"]["images"]
    assert any(str(r.get("part", "")).startswith("word/header") for r in res), res


# ------------------------------------------------------------------- citations


def _cited_report(tmp_path) -> str:
    """A real cited report's shape built through the server: Word-native sources
    and citations, a bibliography, and a TOC in a content control."""
    f = str(tmp_path / "q3.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [
        {"text": "Summary", "heading_level": 1},
        {"text": "Revenue grew as Gartner forecast and churn fell."},
        {"text": "References", "heading_level": 1},
    ])
    for tag, last in (("Gartner2026", "Gartner"), ("Kim2025", "Kim")):
        out, err = call("word_references", "manage_source", file_path=f, action="add", tag=tag,
                        source_type="Report", title="A title", year=tag[-4:],
                        authors=[{"last": last, "first": "A"}])
        assert not err, out
    for tag, word in (("Gartner2026", "forecast"), ("Kim2025", "fell")):
        out, err = call("word_references", "insert_citation", file_path=f, tag=tag,
                        location={"search": {"text": word}})
        assert not err, out
    out, err = call("word_references", "insert_reference_list", file_path=f,
                    type="bibliography", location={"after_heading": {"text": "References"}})
    assert not err, out
    out, err = call("word_references", "insert_reference_list", file_path=f, type="toc")
    assert not err, out
    return f


def test_w05_citation_parity_does_not_crash_on_a_document_with_a_toc(tmp_path):
    f = _cited_report(tmp_path)
    out, err = call("word_read", "validate", file_path=f, checks=["citation_parity"])
    assert not err, out
    assert "parity_ok" in out["results"]["citation_parity"]["findings"], out


def test_w06_reference_fields_counts_word_native_citations(tmp_path):
    f = _cited_report(tmp_path)
    detect, err = call("word_read", "detect_citation_system", file_path=f)
    assert not err, detect
    wn = detect["systems"]["word_native"]
    out, err = call("word_read", "validate", file_path=f, checks=["reference_fields"])
    assert not err, out
    rf = out["results"]["reference_fields"]["findings"]
    assert rf["citations"] == wn["citations"] == 2, (rf, wn)
    assert rf["bibliographies"] == wn["bibliographies"] == 1, (rf, wn)
    assert rf["by_manager"] == {"word_native": 3}, rf
    listed, err = call("word_read", "list_elements", file_path=f, type="reference_fields")
    assert not err and listed["count"] == 3, listed


# --------------------------------------------------------- line breaks in text


def literal_controls_in_t(path) -> list[str]:
    """Every w:t text that still holds a line break, return or tab."""
    bad = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith("word/") and n.endswith(".xml"):
                for t in etree.fromstring(z.read(n)).iter(f"{{{W_NS}}}t"):
                    if any(c in (t.text or "") for c in "\r\n\t"):
                        bad.append(t.text)
    return bad


def count_tags(path, part, tag) -> int:
    return sum(1 for _ in part_xml(path, part).iter(f"{{{W_NS}}}{tag}"))


def test_w02_fill_template_writes_line_breaks_and_paragraphs(tmp_path):
    f = str(tmp_path / "letter.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "{{address}}"}, {"text": "Dear {{name}},"},
                              {"text": "{{body}}", "style": "Quote"}, {"text": "Regards"}])
    out, err = call("word_document", "fill_template", file_path=f, data={
        "address": "Acme Ltd\n12 Main St\nPort Wren", "name": "Ann",
        "body": "First paragraph.\n\nSecond paragraph,\nwith a line break."})
    assert not err, out
    assert literal_controls_in_t(f) == []
    texts = [p["text"] for p in srv.get_text(f)]
    assert texts == ["Acme Ltd\n12 Main St\nPort Wren", "Dear Ann,", "First paragraph.",
                     "Second paragraph,\nwith a line break.", "Regards"], texts
    styles = [p.get("style") for p in srv.get_text(f)]
    assert styles[2] == styles[3] == "Quote", styles
    assert count_tags(f, "word/document.xml", "br") == 3


def test_w02_mail_merge_rows_keep_their_line_breaks(tmp_path):
    tpl = str(tmp_path / "t.docx")
    srv.create_document(tpl)
    srv.insert_paragraphs(tpl, [{"text": "{{address}}"}])
    out, err = call("word_document", "mail_merge", template_path=tpl,
                    data_rows=[{"address": "A\nB"}], output_dir=str(tmp_path / "out"))
    assert not err, out
    [o] = out["outputs"]
    assert literal_controls_in_t(o) == [] and count_tags(o, "word/document.xml", "br") == 1


def test_w02_set_paragraph_text_search_and_replace_and_cells_use_the_same_rule(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "old"}, {"text": "swap HERE now"}])
    srv.create_table(f, [["h1", "h2"], ["a", "b"]])
    out, err = call("word_edit", "set_paragraph_text", file_path=f,
                    location={"paragraph": 0}, new_text="new\nlines\tand tab")
    assert not err, out
    out, err = call("word_edit", "search_and_replace", file_path=f,
                    replacements=[{"find": "HERE", "replace": "x\ny"}])
    assert not err, out
    out, err = call("word_structure", "set_cells", file_path=f, table_index=0,
                    edits=[{"row": 1, "cell": 0, "text": "p\nq"}])
    assert not err, out
    assert literal_controls_in_t(f) == []
    texts = [p["text"] for p in srv.get_text(f)]
    assert texts[0] == "new\nlines\tand tab" and texts[1] == "swap x\ny now", texts
    assert count_tags(f, "word/document.xml", "tab") >= 1


def test_w02_a_file_that_already_holds_literal_breaks_reads_as_word_shows_it(tmp_path):
    """Another program's file with a literal newline inside w:t: Word shows
    a space, so get_text does too; an edit elsewhere leaves it untouched."""
    f = str(tmp_path / "legacy.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "AB"}, {"text": "other"}])
    with zipfile.ZipFile(f) as z:
        parts = {i.filename: z.read(i.filename) for i in z.infolist()}
    parts["word/document.xml"] = parts["word/document.xml"].replace(
        b">AB</w:t>", b' xml:space="preserve">A\nB</w:t>')
    with zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    assert [p["text"] for p in srv.get_text(f)][0] == "A B"
    out, err = call("word_edit", "set_paragraph_text", file_path=f,
                    location={"paragraph": 1}, new_text="changed")
    assert not err, out
    assert literal_controls_in_t(f) == ["A\nB"]


# ----------------------------------------------------- theme fonts and colours


def _style_rpr(path, style_id):
    for s in part_xml(path, "word/styles.xml").findall(f"{{{W_NS}}}style"):
        if s.get(f"{{{W_NS}}}styleId") == style_id:
            return s.find(f"{{{W_NS}}}rPr")
    return None


def test_w33_define_style_font_replaces_the_theme_font(tmp_path):
    f = str(tmp_path / "memo.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Heading", "heading_level": 1}])
    out, err = call("word_format", "define_style", file_path=f, style_id="Heading1",
                    name="heading 1",
                    character_formatting={"font": "Georgia", "size_pt": 20, "color": "112233"})
    assert not err, out
    rpr = _style_rpr(f, "Heading1")
    rfonts = rpr.find(f"{{{W_NS}}}rFonts")
    attrs = {k.split("}")[1]: v for k, v in rfonts.attrib.items()}
    assert attrs.get("ascii") == "Georgia" and attrs.get("hAnsi") == "Georgia", attrs
    assert not {"asciiTheme", "hAnsiTheme", "cstheme"} & set(attrs), attrs
    color = {k.split("}")[1]: v for k, v in rpr.find(f"{{{W_NS}}}color").attrib.items()}
    assert color == {"val": "112233"}, color
    styles, err = call("word_read", "get_styles", file_path=f)
    h1 = next(s for s in styles["result"] if s["id"] == "Heading1")
    assert h1["character_formatting"]["font"] == "Georgia", h1


def test_w33_get_styles_reports_the_theme_font_word_shows(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    styles, err = call("word_read", "get_styles", file_path=f)
    assert not err, styles
    items = styles["result"]
    h1 = next(s for s in items if s["id"] == "Heading1")
    # python-docx's Heading 1 names only theme fonts: the reader resolves them
    from word_mcp.core.package import DocxPackage
    from word_mcp.ops.read import theme_fonts
    major = theme_fonts(DocxPackage(f))["major"]
    assert h1["character_formatting"]["font"] == major, h1


def test_w33_format_text_on_a_theme_font_run_takes_effect(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Themed words"}])
    with zipfile.ZipFile(f) as z:
        parts = {i.filename: z.read(i.filename) for i in z.infolist()}
    parts["word/document.xml"] = parts["word/document.xml"].replace(
        b"<w:r>", b'<w:r><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/>'
        b'</w:rPr>', 1)
    with zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    out, err = call("word_format", "format_text", file_path=f, find="Themed",
                    formatting={"font": "Georgia"})
    assert not err, out
    for rf in part_xml(f, "word/document.xml").iter(f"{{{W_NS}}}rFonts"):
        if rf.get(f"{{{W_NS}}}ascii") == "Georgia":
            assert rf.get(f"{{{W_NS}}}asciiTheme") is None


# ------------------------------------------------------------- one colour rule


def _watermark_fill(path) -> list[str]:
    with zipfile.ZipFile(path) as z:
        blobs = [z.read(n).decode("utf-8") for n in z.namelist()
                 if n.startswith("word/header")]
    import re
    return [m for b in blobs for m in re.findall(r'fillcolor="([^"]*)"', b)]


@pytest.mark.parametrize("color,want", [("C0C0C0", "#C0C0C0"), ("#c0c0c0", "#C0C0C0"),
                                        ("silver", "#C0C0C0")])
def test_w34_watermark_colour_is_written_as_vml_needs_it(tmp_path, color, want):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    out, err = call("word_document", "set_watermark", file_path=f,
                    watermark={"text": "DRAFT & <SECRET>", "color": color})
    assert not err, out
    assert _watermark_fill(f) == [want]
    part_xml(f, next(n for n in zipfile.ZipFile(f).namelist() if n.startswith("word/header")))


def test_w34_text_and_shading_colours_take_the_same_spellings(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Red words"}])
    out, err = call("word_format", "format_text", file_path=f, find="Red",
                    formatting={"color": "#ff0000"})
    assert not err, out
    vals = [c.get(f"{{{W_NS}}}val") for c in part_xml(f, "word/document.xml").iter(f"{{{W_NS}}}color")]
    assert vals == ["FF0000"], vals
    out, err = call("word_document", "set_watermark", file_path=f,
                    watermark={"text": "X", "color": "not-a-colour"})
    assert err and out["error"]["code"] == "BAD_PARAMS" and "hex colour" in out["error"]["message"]


# ------------------------------------------------------------- ambiguous finds


def _budget(tmp_path) -> str:
    """From a real document: the phrase in body text and again in a table cell."""
    f = str(tmp_path / "budget.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Total spend rose."}])
    srv.create_table(f, [["Item", "Cost"], ["Total spend", "9"]], header_row=False)
    return f


def _bold_runs(path) -> list[str]:
    out = []
    for r in part_xml(path, "word/document.xml").iter(f"{{{W_NS}}}r"):
        rpr = r.find(f"{{{W_NS}}}rPr")
        if rpr is not None and rpr.find(f"{{{W_NS}}}b") is not None:
            out.append("".join(t.text or "" for t in r.iter(f"{{{W_NS}}}t")))
    return out


def test_w03_format_text_refuses_a_find_that_matches_twice(tmp_path):
    f = _budget(tmp_path)
    before = Path(f).read_bytes()
    out, err = call("word_format", "format_text", file_path=f, find="Total spend",
                    formatting={"italic": True})
    assert err and out["error"]["code"] == "AMBIGUOUS_LOCATION", out
    matches = out["error"].get("matches") or []
    assert len(matches) == 2 and {"paragraph", "location"} & set(matches[1]), matches
    assert Path(f).read_bytes() == before
    out, err = call("word_format", "format_text", file_path=f, find="Total spend",
                    occurrence=2, formatting={"bold": True})
    assert not err and _bold_runs(f) == ["Total spend"], (out, _bold_runs(f))
    out, err = call("word_format", "format_text", file_path=f, find="Total spend",
                    occurrence="all", formatting={"bold": True})
    assert not err and out["count"] == 2, out


def test_w03_at_text_ops_refuse_an_ambiguous_anchor(tmp_path):
    f = _budget(tmp_path)
    for tool, op, args in (
        ("word_references", "insert_bookmark", {"name": "bm", "at_text": "Total spend"}),
        ("word_media", "insert_hyperlink", {"at_text": "Total spend", "url": "https://a.example"}),
        ("word_media", "insert_content_control", {"tag": "t1", "after_text": "Total spend"}),
        ("word_references", "manage_note", {"action": "insert", "text": "n",
                                            "location": {"search": {"text": "Total spend"}}}),
    ):
        out, err = call(tool, op, file_path=f, **args)
        assert err and out["error"]["code"] == "AMBIGUOUS_LOCATION", (op, out)
    out, err = call("word_references", "insert_bookmark", file_path=f, name="bm",
                    at_text="Total spend", occurrence=1)
    assert not err, out


def test_w11_apply_edits_format_without_occurrence_takes_every_match(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "cat and cat and cat"}])
    view = srv.get_document_view(f, stamp_anchors=True)
    anchor = next(a for a in (view.get("anchors") or {}).values()) if isinstance(view.get("anchors"), dict) else None
    if anchor is None:
        import re
        anchor = re.search(r"\[([0-9a-f]{4,})\]", json.dumps(view)).group(1)
    out, err = call("word_edit", "apply_edits", file_path=f, edits=[
        {"op": "format", "anchor": anchor, "find": "cat", "formatting": {"bold": True}}])
    assert not err, out
    assert _bold_runs(f) == ["cat", "cat", "cat"], _bold_runs(f)


# ------------------------------------ read-only files and legacy .doc remedies


def _locsnaps() -> set[str]:
    import glob
    import tempfile
    return set(glob.glob(str(Path(tempfile.gettempdir()) / "*.ks4w-locsnap.docx")))


@pytest.fixture
def readonly_doc(tmp_path):
    import os
    import stat
    f = tmp_path / "attachment.docx"
    srv.create_document(str(f))
    srv.insert_paragraphs(str(f), [{"text": "From the email."}])
    os.chmod(f, stat.S_IREAD)
    yield str(f)
    os.chmod(f, stat.S_IWRITE | stat.S_IREAD)


def test_w38_every_read_works_on_a_read_only_file(readonly_doc):
    before = _locsnaps()
    for tool, op, args in (("word_read", "get_text", {}), ("word_read", "get_document_info", {}),
                           ("word_read", "list_elements", {"type": "tables"}),
                           ("word_read", "get_document_view", {}),
                           ("word_read", "find_text", {"query": "email"})):
        out, err = call(tool, op, file_path=readonly_doc, **args)
        assert not err, (op, out)
    assert _locsnaps() == before  # no copy of the document left in TEMP


def test_w38_a_write_to_a_read_only_file_refuses_with_the_reason(readonly_doc, tmp_path):
    before = Path(readonly_doc).read_bytes()
    out, err = call("word_edit", "insert_paragraphs", file_path=readonly_doc,
                    paragraphs=[{"text": "x"}])
    assert err and out["error"]["code"] == "PROTECTED", out
    assert "read-only" in out["error"]["message"], out
    assert Path(readonly_doc).read_bytes() == before
    copy = str(tmp_path / "editable.docx")
    out, err = call("word_document", "copy_document", file_path=readonly_doc, dest_path=copy)
    assert not err, out
    out, err = call("word_edit", "insert_paragraphs", file_path=copy, paragraphs=[{"text": "x"}])
    assert not err, out


def test_w43_a_legacy_doc_gets_the_right_remedy(tmp_path):
    f = tmp_path / "old.doc"
    f.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 512)
    out, err = call("word_read", "get_text", file_path=str(f))
    assert err and "Save As" in out["error"]["message"] and "password" not in out["error"]["message"]


# ---------------------------------------------------------- one style resolver


def _pstyles(path) -> list[str | None]:
    out = []
    for p in part_xml(path, "word/document.xml").iter(f"{{{W_NS}}}p"):
        ps = p.find(f"{{{W_NS}}}pPr/{{{W_NS}}}pStyle")
        out.append(ps.get(f"{{{W_NS}}}val") if ps is not None else None)
    return out


def test_w39_insert_paragraphs_resolves_display_names(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    out, err = call("word_edit", "insert_paragraphs", file_path=f, paragraphs=[
        {"text": "A", "style": "Heading 2"}, {"text": "B", "style": "heading 2"},
        {"text": "C", "style": "Title"}, {"text": "D", "style": "quote"}])
    assert not err, out
    assert _pstyles(f)[-4:] == ["Heading2", "Heading2", "Title", "Quote"], _pstyles(f)
    outline, err = call("word_read", "get_outline", file_path=f)
    assert "A" in json.dumps(outline)


def test_w39_an_unknown_style_is_refused_with_near_names(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    before = Path(f).read_bytes()
    out, err = call("word_edit", "insert_paragraphs", file_path=f,
                    paragraphs=[{"text": "A", "style": "Qoute"}])
    assert err and out["error"]["code"] == "NOT_FOUND", out
    assert "Quote" in out["error"]["message"], out
    assert Path(f).read_bytes() == before


def test_w39_validate_fails_on_a_dangling_style_reference(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "A"}])
    with zipfile.ZipFile(f) as z:
        parts = {i.filename: z.read(i.filename) for i in z.infolist()}
    parts["word/document.xml"] = parts["word/document.xml"].replace(
        b"<w:r>", b'<w:pPr><w:pStyle w:val="NoSuchStyle"/></w:pPr><w:r>', 1)
    with zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    out, err = call("word_read", "validate", file_path=f)
    assert not err, out
    core = out["results"]["core"]
    assert core["passed"] is False and "NoSuchStyle" in core["findings"]["undefined_styles"], core


# -------------------------------------------------------------- cell addresses


def _shaded(path) -> list[tuple[int, int]]:
    tbl = part_xml(path, "word/document.xml").find(f".//{{{W_NS}}}tbl")
    out = []
    for r, tr in enumerate(tbl.findall(f"{{{W_NS}}}tr")):
        for c, tc in enumerate(tr.findall(f"{{{W_NS}}}tc")):
            if tc.find(f"{{{W_NS}}}tcPr/{{{W_NS}}}shd") is not None:
                out.append((r, c))
    return out


def test_w04_col_is_accepted_as_cell_and_echoed(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.create_table(f, [["a", "b", "c"], ["d", "e", "f"]], header_row=False)
    out, err = call("word_structure", "format_cells", file_path=f, table_index=0,
                    targets=[{"row": 1, "col": 2}], formatting={"shading": "D9D9D9"})
    assert not err, out
    assert _shaded(f) == [(1, 2)], _shaded(f)  # one cell, not the whole row
    assert "targets" in (out.get("normalized_from") or {}).get("args", {}), out


def test_w04_w19_unknown_keys_and_list_cells_refuse_naming_the_shape(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.create_table(f, [["a", "b", "c"], ["d", "e", "f"]], header_row=False)
    before = Path(f).read_bytes()
    for targets in ([{"row": 1, "colum": 2}], [{"row": 1, "cell": [1, 2]}]):
        out, err = call("word_structure", "format_cells", file_path=f, table_index=0,
                        targets=targets, formatting={"bold": True})
        assert err and out["error"]["code"] == "BAD_PARAMS", out
        assert '"row": 0, "cell": 1' in out["error"]["message"] or "integer" in out["error"]["message"], out
    out, err = call("word_structure", "set_cells", file_path=f, table_index=0,
                    edits=[{"row": 0, "column_index": 1, "text": "x"}])
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    assert Path(f).read_bytes() == before


# ---------------------------------------------------------- smaller behaviours


def test_w09_a_no_change_call_writes_nothing_and_rotates_no_backup(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Body"}])
    srv.insert_paragraphs(f, [{"text": "Second"}])  # prev slot = before this edit
    prev = Path(tmp_path / ".ks4w-backups")
    slots = {str(p): p.read_bytes() for p in prev.rglob("*.docx") if p.is_file()}
    before = Path(f).read_bytes()
    out, err = call("word_structure", "set_section_properties", file_path=f, section=0)
    assert not err and out.get("unchanged") is True and "state" in out, out
    out, err = call("word_edit", "search_and_replace", file_path=f,
                    replacements=[{"find": "no such text", "replace": "x"}])
    assert not err, out
    assert Path(f).read_bytes() == before
    assert {str(p): p.read_bytes() for p in prev.rglob("*.docx") if p.is_file()} == slots


def test_w10_set_image_reports_alt_text_set_for_a_floating_image(tmp_path):
    import test_header_footer_content as th
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Body"}])
    logo = th.make_png(tmp_path / "logo.png")
    srv.insert_image(f, logo, wrap="square", location={"paragraph": 0})
    out, err = call("word_media", "set_image", file_path=f, image_id=0, alt_text="Logo")
    assert not err and out.get("alt_text_set") is True and out.get("image_id") == 0, out


def test_w35_split_chapters_keep_their_headers_and_footers(tmp_path):
    f = str(tmp_path / "book.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "One", "heading_level": 1}, {"text": "a"},
                              {"text": "Two", "heading_level": 1}, {"text": "b"}])
    # The merged-chapters shape: section 0 owns the footer, the last section inherits it
    # (no reference of its own), which is what Word writes by default.
    srv.insert_break(f, type="section_next", location={"paragraph": 1})
    srv.set_header_footer(f, "footer", "Book", include_page_number=True, section=0)
    out, err = call("word_document", "split_document", file_path=f,
                    output_dir=str(tmp_path / "parts"))
    assert not err, out
    for part in sorted((tmp_path / "parts").glob("*.docx")):
        hf, err = call("word_read", "get_headers_footers", file_path=str(part))
        live = [x for x in hf["footers"] if not x.get("orphan")]
        assert live and live[0]["has_page_number_field"], (part.name, hf)
        body = part_xml(str(part), "word/document.xml").find(f"{{{W_NS}}}body")
        final = body.find(f"{{{W_NS}}}sectPr")
        assert final.find(f"{{{W_NS}}}footerReference") is not None, part.name


def test_w36_chapter_headers_keep_the_first_page_footer_number(tmp_path):
    f = str(tmp_path / "book.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "One", "heading_level": 1}, {"text": "a"}])
    srv.set_header_footer(f, "footer", "", include_page_number=True)
    out, err = call("word_structure", "setup_chapter_headers", file_path=f)
    assert not err, out
    hf, _ = call("word_read", "get_headers_footers", file_path=f)
    first = [x for x in hf["footers"]
             if any(s["ref_type"] == "first" for s in x["sections"])]
    assert first and first[0]["has_page_number_field"], hf


def test_w37_a_password_restriction_needs_its_password(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.set_document_protection(f, protection="read_only", password="s3cret")
    before = Path(f).read_bytes()
    out, err = call("word_document", "set_document_protection", file_path=f, protection="none")
    assert err and out["error"]["code"] == "PROTECTED" and "password" in out["error"]["message"], out
    out, err = call("word_document", "set_document_protection", file_path=f, protection="none",
                    password="wrong")
    assert err and out["error"]["code"] == "PROTECTED", out
    assert Path(f).read_bytes() == before
    out, err = call("word_document", "set_document_protection", file_path=f, protection="none",
                    password="s3cret")
    assert not err and out["protection_removed"] is True, out


def test_w37_an_empty_content_control_shows_a_prompt_until_filled(tmp_path):
    f = str(tmp_path / "form.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Name: "}])
    out, err = call("word_media", "insert_content_control", file_path=f, tag="name",
                    after_text="Name:")
    assert not err, out
    xml = part_xml(f, "word/document.xml")
    sdt = xml.find(f".//{{{W_NS}}}sdt")
    assert sdt.find(f"{{{W_NS}}}sdtPr/{{{W_NS}}}showingPlcHdr") is not None
    out, err = call("word_media", "set_content_control", file_path=f, tag="name", value="Ann")
    assert not err, out
    sdt = part_xml(f, "word/document.xml").find(f".//{{{W_NS}}}sdt")
    assert sdt.find(f"{{{W_NS}}}sdtPr/{{{W_NS}}}showingPlcHdr") is None
    colors = [c.get(f"{{{W_NS}}}val") for c in sdt.iter(f"{{{W_NS}}}color")]
    assert "808080" not in colors, colors


@pytest.mark.parametrize("url,ok", [
    ("https://example.com/a", True), ("mailto:a@example.com", True),
    ("file:///C:/Windows/System32/calc.exe", False), ("C:\\tools\\run.bat", False),
    ("javascript:alert(1)", False), ("file:///C:/docs/report.pdf", False),
])
def test_w44_one_link_policy(tmp_path, url, ok):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Click here"}])
    out, err = call("word_media", "insert_hyperlink", file_path=f, at_text="Click", url=url)
    assert (not err) == ok, out


def test_w44_a_local_document_link_needs_the_switch(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Click here"}])
    out, err = call("word_media", "insert_hyperlink", file_path=f, at_text="Click",
                    url="file:///C:/docs/report.pdf", allow_local_file=True)
    assert not err, out


def test_w45_a_note_id_from_insert_is_accepted_by_edit(tmp_path):
    f = str(tmp_path / "d.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "A sentence."}])
    out, err = call("word_references", "manage_note", file_path=f, action="insert",
                    text="A note.", location={"search": {"text": "sentence"}})
    assert not err, out
    nid = out.get("id", out.get("note_id"))
    out, err = call("word_references", "manage_note", file_path=f, action="edit",
                    note_id=nid, text="Edited.")
    assert not err, out
