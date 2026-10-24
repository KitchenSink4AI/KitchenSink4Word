"""Ops that write a built-in style use the document's own, on files saved by Word in another language.

Localized Word keeps the canonical English name of a built-in style in w:name
("caption", "List Paragraph", "toc 1", "annotation reference", "footnote
text") and derives its ID from the localized display name: German Word
writes "Beschriftung" for the caption style, "Listenabsatz" for List
Paragraph, "Verzeichnis1" for toc 1; French Word "Lgende", "TM1",
"Lienhypertexte". The writers looked for the English IDs ("Caption",
"ListParagraph", "TOC1", "Hyperlink", "CommentReference", "FootnoteText"),
did not find them, added a second style of the same name and pointed the new
text at it, and based every new style on "Normal", which such a file does not
define. Each writer now finds the style by its name first, uses the
document's own ID, creates nothing when the document has it, and bases a style
it must create on the document's own Normal.

The style tables are built in code from those patterns; every word in the
documents is made up.
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

from word_mcp import server as srv
from word_mcp.core.package import DocxPackage
from word_mcp.ops import toc

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

#: language -> built-in key -> the style ID Word in that language writes
IDS = {
    "german": {
        "normal": "Standard", "heading1": "berschrift1", "default_paragraph_font":
        "Absatz-Standardschriftart", "caption": "Beschriftung", "hyperlink": "Link",
        "list_paragraph": "Listenabsatz", "toc_heading": "Inhaltsverzeichnisberschrift",
        "toc1": "Verzeichnis1", "toc2": "Verzeichnis2", "toc3": "Verzeichnis3",
        "comment_reference": "Kommentarzeichen", "footnote_text": "Funotentext",
        "footnote_reference": "Funotenzeichen", "endnote_text": "Endnotentext",
        "endnote_reference": "Endnotenzeichen", "index1": "Stichwort1", "index2": "Stichwort2",
        "index_heading": "Stichwortberschrift", "bibliography": "Literaturverzeichnis",
        "table_of_figures": "Abbildungsverzeichnis"},
    "french": {
        "normal": "Normal", "heading1": "Titre1", "default_paragraph_font": "Policepardfaut",
        "caption": "Lgende", "hyperlink": "Lienhypertexte", "list_paragraph": "Paragraphedeliste",
        "toc_heading": "En-ttedetabledesmatires", "toc1": "TM1", "toc2": "TM2", "toc3": "TM3",
        "comment_reference": "Marquedecommentaire", "footnote_text": "Notedebasdepage",
        "footnote_reference": "Appelnotedebasdep", "endnote_text": "Notedefin",
        "endnote_reference": "Appeldenotedefin", "index1": "Index10", "index2": "Index20",
        "index_heading": "Titreindex", "bibliography": "Bibliographie",
        "table_of_figures": "Tabledesillustrations"},
}
#: built-in key -> the canonical English w:name every language version writes
NAMES = {
    "normal": "Normal", "heading1": "heading 1", "default_paragraph_font": "Default Paragraph Font",
    "caption": "caption", "hyperlink": "Hyperlink", "list_paragraph": "List Paragraph",
    "toc_heading": "TOC Heading", "toc1": "toc 1", "toc2": "toc 2", "toc3": "toc 3",
    "comment_reference": "annotation reference", "footnote_text": "footnote text",
    "footnote_reference": "footnote reference", "endnote_text": "endnote text",
    "endnote_reference": "endnote reference", "index1": "index 1", "index2": "index 2",
    "index_heading": "index heading", "bibliography": "Bibliography",
    "table_of_figures": "table of figures"}
CHARACTER = {"default_paragraph_font", "hyperlink", "comment_reference", "footnote_reference",
             "endnote_reference"}
LANGS = sorted(IDS)


def _styles(ids: dict[str, str], leave_out=()) -> str:
    out = []
    for key, sid in ids.items():
        if key in leave_out:
            continue
        kind = "character" if key in CHARACTER else "paragraph"
        default = ' w:default="1"' if key in ("normal", "default_paragraph_font") else ""
        name = NAMES[key]
        based = "" if key in ("normal", "default_paragraph_font") else (
            f'<w:basedOn w:val="{ids["default_paragraph_font" if kind == "character" else "normal"]}"/>')
        out.append(f'<w:style w:type="{kind}"{default} w:styleId="{sid}">'
                   f'<w:name w:val="{name}"/>{based}</w:style>')
    return f'{DECL}<w:styles xmlns:w="{W}">{"".join(out)}</w:styles>'


def _p(text, style=None):
    ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    return f"<w:p>{ppr}<w:r><w:t xml:space=\"preserve\">{text}</w:t></w:r></w:p>"


def make_doc(path: Path, lang: str, *, leave_out=(), body: str | None = None) -> str:
    ids = IDS[lang]
    body = body or (_p("Made-up chapter", ids["heading1"]) + _p("Made-up body with a link word.")
                    + _p("Made-up figure line.") + _p("Made-up closing line."))
    parts = {
        "[Content_Types].xml": (
            f'{DECL}<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.'
            'openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType='
            '"application/xml"/><Override PartName="/word/document.xml" ContentType="application/'
            'vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override '
            'PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-'
            'officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.'
            'settings+xml"/></Types>'),
        "_rels/.rels": (f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" '
                        f'Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>'),
        "word/_rels/document.xml.rels": (
            f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" '
            f'Type="{R}/styles" Target="styles.xml"/><Relationship Id="rId2" '
            f'Type="{R}/settings" Target="settings.xml"/></Relationships>'),
        "word/document.xml": (f'{DECL}<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}'
                              "<w:sectPr/></w:body></w:document>"),
        "word/styles.xml": _styles(ids, leave_out),
        "word/settings.xml": f'{DECL}<w:settings xmlns:w="{W}"/>',
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return str(path)


def _part(f, name) -> str:
    with zipfile.ZipFile(f) as z:
        return z.read(name).decode("utf-8")


def _named(f, name) -> list[str]:
    """IDs of the styles whose w:name is ``name`` (case and spaces ignored)."""
    xml = _part(f, "word/styles.xml")
    want = re.sub(r"\s+", "", name).casefold()
    return [sid for sid, n in re.findall(
        r'<w:style\b[^>]*w:styleId="([^"]*)"[^>]*>\s*<w:name w:val="([^"]*)"', xml)
        if re.sub(r"\s+", "", n).casefold() == want]


def _based_on(f, sid) -> str | None:
    xml = _part(f, "word/styles.xml")
    m = re.search(rf'<w:style\b[^>]*w:styleId="{re.escape(sid)}".*?</w:style>', xml, re.S)
    b = re.search(r'<w:basedOn w:val="([^"]*)"', m.group(0)) if m else None
    return b.group(1) if b else None


def _one(f, key, lang):
    """The document's own style for ``key`` is still the only one of its name."""
    assert _named(f, NAMES[key]) == [IDS[lang][key]], (
        key, _named(f, NAMES[key]))


@pytest.mark.parametrize("lang", LANGS)
def test_a_caption_uses_the_documents_caption_style(lang, tmp_path):
    f = make_doc(tmp_path / f"cap_{lang}.docx", lang)
    srv.insert_caption(f, "Made-up result", after_text="Made-up figure line.", label="Figure")
    assert f'<w:pStyle w:val="{IDS[lang]["caption"]}"/>' in _part(f, "word/document.xml")
    _one(f, "caption", lang)
    out = srv.delete_element(f, "caption", location={"search": {"text": "Made-up result"}})
    assert out.get("deleted_caption") is not None, out


@pytest.mark.parametrize("lang", LANGS)
def test_a_hyperlink_uses_the_documents_hyperlink_style(lang, tmp_path):
    f = make_doc(tmp_path / f"link_{lang}.docx", lang)
    srv.insert_hyperlink(f, "link word", "https://example.com/made-up")
    assert f'<w:rStyle w:val="{IDS[lang]["hyperlink"]}"/>' in _part(f, "word/document.xml")
    _one(f, "hyperlink", lang)
    srv.delete_element(f, "hyperlink", location={"search": {"text": "link word"}})
    assert IDS[lang]["hyperlink"] not in _part(f, "word/document.xml"), "the link's style stayed"


@pytest.mark.parametrize("lang", LANGS)
def test_a_list_uses_the_documents_list_paragraph_style(lang, tmp_path):
    f = make_doc(tmp_path / f"list_{lang}.docx", lang)
    srv.insert_list(f, ["Made-up first", "Made-up second"])
    assert f'<w:pStyle w:val="{IDS[lang]["list_paragraph"]}"/>' in _part(f, "word/document.xml")
    _one(f, "list_paragraph", lang)


@pytest.mark.parametrize("lang", LANGS)
def test_a_table_of_contents_uses_the_documents_toc_styles(lang, tmp_path):
    f = make_doc(tmp_path / f"toc_{lang}.docx", lang)
    srv.insert_reference_list(f, "toc", title="Made-up contents")
    assert f'<w:pStyle w:val="{IDS[lang]["toc_heading"]}"/>' in _part(f, "word/document.xml")
    for key in ("toc_heading", "toc1", "toc2", "toc3"):
        _one(f, key, lang)


@pytest.mark.parametrize("lang", LANGS)
def test_cached_toc_entries_in_the_documents_own_styles_are_read(lang, tmp_path):
    ids = IDS[lang]
    field = ('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space='
             '"preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar '
             'w:fldCharType="separate"/></w:r></w:p>')
    end = '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    body = (field + _p("Made-up chapter\t1", ids["toc1"]) + _p("Made-up section\t2", ids["toc2"])
            + end + _p("Made-up chapter", ids["heading1"]))
    f = make_doc(tmp_path / f"cached_{lang}.docx", lang, body=body)
    entries = toc.read_toc(DocxPackage(f))["cached_entries"]
    assert [e["style"] for e in entries] == [ids["toc1"], ids["toc2"]], entries


@pytest.mark.parametrize("lang", LANGS)
def test_a_comment_uses_the_documents_annotation_reference_style(lang, tmp_path):
    f = make_doc(tmp_path / f"cmt_{lang}.docx", lang)
    srv.manage_comment(f, "add", text="Made-up note.", author="Pat Example",
                       location={"paragraph": 1})
    assert f'<w:rStyle w:val="{IDS[lang]["comment_reference"]}"/>' in _part(f, "word/comments.xml")
    _one(f, "comment_reference", lang)


@pytest.mark.parametrize("lang", LANGS)
@pytest.mark.parametrize("kind", ["footnote", "endnote"])
def test_a_note_uses_the_documents_note_styles(lang, kind, tmp_path):
    f = make_doc(tmp_path / f"{kind}_{lang}.docx", lang)
    srv.manage_note(f, "insert", note_type=kind, text="Made-up source.",
                    location={"search": {"text": "figure line"}})
    notes = _part(f, f"word/{kind}s.xml")
    assert f'<w:pStyle w:val="{IDS[lang][f"{kind}_text"]}"/>' in notes
    assert f'<w:rStyle w:val="{IDS[lang][f"{kind}_reference"]}"/>' in notes
    assert f'<w:rStyle w:val="{IDS[lang][f"{kind}_reference"]}"/>' in _part(f, "word/document.xml")
    _one(f, f"{kind}_text", lang)
    _one(f, f"{kind}_reference", lang)


@pytest.mark.parametrize("lang", LANGS)
def test_converting_notes_moves_them_to_the_documents_own_styles(lang, tmp_path):
    f = make_doc(tmp_path / f"conv_{lang}.docx", lang)
    srv.manage_note(f, "insert", note_type="footnote", text="Made-up source.",
                    location={"search": {"text": "figure line"}})
    srv.convert_notes(f, "footnotes_to_endnotes")
    notes = _part(f, "word/endnotes.xml")
    assert f'<w:pStyle w:val="{IDS[lang]["endnote_text"]}"/>' in notes, notes
    assert f'<w:rStyle w:val="{IDS[lang]["endnote_reference"]}"/>' in notes, notes
    assert f'<w:rStyle w:val="{IDS[lang]["endnote_reference"]}"/>' in _part(f, "word/document.xml")
    _one(f, "endnote_text", lang)


def _with_entries(f):
    srv.mark_index_entry(f, "Made-up term", location={"search": {"text": "figure line"}})
    srv.manage_source(f, "add", tag="Made01", source_type="Book", title="A Made-up Book",
                      year="2020", authors=[{"last": "Example", "first": "Pat"}])


@pytest.mark.parametrize("lang", LANGS)
def test_an_index_and_a_bibliography_add_no_second_style(lang, tmp_path):
    f = make_doc(tmp_path / f"ix_{lang}.docx", lang)
    _with_entries(f)
    srv.insert_reference_list(f, "index")
    srv.insert_reference_list(f, "bibliography")
    for key in ("index1", "index2", "index_heading", "bibliography"):
        _one(f, key, lang)
    assert f'<w:pStyle w:val="{IDS[lang]["bibliography"]}"/>' in _part(f, "word/document.xml")


MADE = {
    "caption": lambda f: srv.insert_caption(f, "Made-up result", after_text="Made-up figure line."),
    "list_paragraph": lambda f: srv.insert_list(f, ["Made-up item"]),
    "toc1": lambda f: srv.insert_reference_list(f, "toc", title="Made-up contents"),
    "footnote_text": lambda f: srv.manage_note(f, "insert", note_type="footnote", text="Made-up.",
                                               location={"search": {"text": "figure line"}}),
    "bibliography": lambda f: (_with_entries(f), srv.insert_reference_list(f, "bibliography")),
}


@pytest.mark.parametrize("lang", LANGS)
@pytest.mark.parametrize("key", sorted(MADE))
def test_a_style_the_document_lacks_is_made_once_and_based_on_its_own_normal(lang, key, tmp_path):
    f = make_doc(tmp_path / f"new_{key}_{lang}.docx", lang, leave_out=(key,))
    MADE[key](f)
    made = _named(f, NAMES[key])
    assert len(made) == 1, made
    assert _based_on(f, made[0]) == IDS[lang]["normal"], (made, _based_on(f, made[0]))
    if key != "toc1":  # a TOC's entries are written by Word when it updates the field
        assert f'w:val="{made[0]}"' in _part(f, "word/document.xml") + (
            _part(f, "word/footnotes.xml") if key == "footnote_text" else "")


@pytest.mark.parametrize("lang", LANGS)
def test_a_new_style_is_based_on_the_documents_own_normal(lang, tmp_path):
    f = make_doc(tmp_path / f"def_{lang}.docx", lang)
    srv.define_style(f, "MadeUpBody", name="Made-up body", style_type="paragraph")
    assert _based_on(f, "MadeUpBody") == IDS[lang]["normal"]


def test_a_manuscript_format_sets_the_documents_own_normal_size(tmp_path):
    f = make_doc(tmp_path / "ms_german.docx", "german")
    srv.apply_manuscript_format(f, "chicago17")
    assert _named(f, "Normal") == ["Standard"], _named(f, "Normal")
    xml = _part(f, "word/styles.xml")
    std = re.search(r'<w:style\b[^>]*w:styleId="Standard".*?</w:style>', xml, re.S).group(0)
    assert '<w:sz w:val="24"/>' in std, std
