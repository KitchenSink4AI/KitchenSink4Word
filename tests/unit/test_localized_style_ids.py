"""Files saved by Word in another language: localized style IDs,
canonical English names.

Localized Word keeps the canonical English name in w:name ("heading 1",
"Normal", "header") and derives the style ID from the localized display
name: German "berschrift1", "Standard", "Kopfzeile"; French "Titre1"; East
Asian Word "a" for Normal and the bare digits "1" to "9" for the headings.
Heading detection, outline addressing and the header/footer style lookup
matched the literal IDs ("Heading1", "Header") and missed all of them.

The style tables below are built in code from those documented patterns.
The KOREAN / EAST ASIAN pattern is UNCONFIRMED against a real Korean Word;
the product reads w:name, so the IDs themselves are not what it relies on.
Every document is made up."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp.core import locate
from word_mcp.core.errors import DocumentCorrupt
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

#: language -> built-in key -> style ID that Word in that language writes
IDS = {
    "german": {"normal": "Standard", "heading1": "berschrift1", "heading2": "berschrift2",
               "header": "Kopfzeile", "footer": "Fuzeile"},
    "french": {"normal": "Normal", "heading1": "Titre1", "heading2": "Titre2",
               "header": "En-tte", "footer": "Pieddepage"},
    # UNCONFIRMED against real Korean Word (see the module docstring).
    "korean_unconfirmed": {"normal": "a", "heading1": "1", "heading2": "2",
                           "header": "a3", "footer": "a4"},
}
NAMES = {"normal": "Normal", "heading1": "heading 1", "heading2": "heading 2",
         "header": "header", "footer": "footer"}


def _styles(ids: dict[str, str], *, outline_on_styles: bool = False) -> str:
    out = []
    for key, sid in ids.items():
        default = ' w:default="1"' if key == "normal" else ""
        based = "" if key == "normal" else f'<w:basedOn w:val="{ids["normal"]}"/>'
        ppr = ""
        if outline_on_styles and key.startswith("heading"):
            ppr = f'<w:pPr><w:outlineLvl w:val="{int(key[-1]) - 1}"/></w:pPr>'
        out.append(f'<w:style w:type="paragraph"{default} w:styleId="{sid}">'
                   f'<w:name w:val="{NAMES[key]}"/>{based}{ppr}</w:style>')
    return f'{DECL}<w:styles xmlns:w="{W}">{"".join(out)}</w:styles>'


def _p(text: str, style: str | None = None, ppr_extra: str = "") -> str:
    ppr = ""
    if style or ppr_extra:
        ppr = "<w:pPr>" + (f'<w:pStyle w:val="{style}"/>' if style else "") + ppr_extra + "</w:pPr>"
    return f"<w:p>{ppr}<w:r><w:t>{text}</w:t></w:r></w:p>"


def make_doc(path: Path, lang: str, *, styles: str | None = None, body: str | None = None) -> Path:
    ids = IDS[lang]
    body = body or (_p("Made-up chapter", ids["heading1"]) + _p("Made-up body one.")
                    + _p("Made-up section", ids["heading2"]) + _p("Made-up body two."))
    parts = {
        "[Content_Types].xml": (
            f'{DECL}<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.'
            'openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType='
            '"application/xml"/><Override PartName="/word/document.xml" ContentType="application/'
            'vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override '
            'PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-'
            'officedocument.wordprocessingml.styles+xml"/></Types>'),
        "_rels/.rels": (f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" '
                        f'Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>'),
        "word/_rels/document.xml.rels": (
            f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" '
            f'Type="{R}/styles" Target="styles.xml"/></Relationships>'),
        "word/document.xml": (f'{DECL}<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}'
                              "<w:sectPr/></w:body></w:document>"),
        "word/styles.xml": styles or _styles(ids),
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


LANGS = sorted(IDS)


@pytest.mark.parametrize("lang", LANGS)
def test_headings_are_found_by_name(lang, tmp_path):
    """No outlineLvl anywhere: only the built-in name says these are headings."""
    pkg = DocxPackage(make_doc(tmp_path / f"{lang}.docx", lang))
    out = read.get_outline_report(pkg)
    assert isinstance(out, list), out
    assert [(h["paragraph_index"], h["level"], h["detected_via"]) for h in out] == [
        (0, 1, "heading_style"), (2, 2, "heading_style")]
    levels = [p.get("heading_level") for p in read.get_paragraphs(pkg)]
    assert levels == [1, None, 2, None]


@pytest.mark.parametrize("lang", LANGS)
def test_outline_addressing_reaches_localized_headings(lang, tmp_path):
    f = make_doc(tmp_path / f"addr_{lang}.docx", lang)
    entries = locate._outline_entries(DocxPackage(f))
    assert [(e["paragraph_index"], e["path"]) for e in entries] == [(0, "1"), (2, "1.1")]
    payload, is_error, _ = fh.start().call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": str(f), "location": {"after_heading": {"text": "Made-up section"}},
        "paragraphs": [{"text": "Inserted made-up line."}]}})
    assert not is_error, payload
    texts = [p["text"] for p in read.get_paragraphs(DocxPackage(f))]
    assert texts.index("Inserted made-up line.") == 3, texts


@pytest.mark.parametrize("lang", LANGS)
def test_a_new_header_uses_the_documents_own_header_style(lang, tmp_path):
    f = make_doc(tmp_path / f"hdr_{lang}.docx", lang)
    payload, is_error, _ = fh.start().call("word_structure", {"op": "set_header_footer", "args": {
        "file_path": str(f), "part": "header", "text": "Made-up running head"}})
    assert not is_error, payload
    with zipfile.ZipFile(f) as z:
        header = next(n for n in z.namelist() if n.startswith("word/header"))
        xml = z.read(header).decode()
        styles = z.read("word/styles.xml").decode()
    assert f'w:pStyle w:val="{IDS[lang]["header"]}"' in xml, xml
    assert 'w:styleId="Header"' not in styles  # no second header style


@pytest.mark.parametrize("lang", LANGS)
def test_ensure_heading_style_returns_the_documents_own(lang, tmp_path):
    from word_mcp.ops.text import ensure_heading_style

    pkg = DocxPackage(make_doc(tmp_path / f"ens_{lang}.docx", lang))
    assert ensure_heading_style(pkg, 2) == IDS[lang]["heading2"]
    ids = {s.get(f"{{{W}}}styleId") for s in pkg.root("word/styles.xml")}
    assert "Heading2" not in ids


def test_a_style_named_like_a_heading_only_by_its_id_is_not_one(tmp_path):
    """Word identifies built-ins by name: a custom style whose ID happens to
    be "Heading1" but whose name is something else is not a heading."""
    ids = dict(IDS["german"], heading1="Heading1")
    styles = _styles(ids).replace('w:name w:val="heading 1"', 'w:name w:val="Made-up Banner"')
    body = _p("Made-up banner", "Heading1") + _p("Made-up body.")
    f = make_doc(tmp_path / "banner.docx", "german", styles=styles, body=body)
    out = read.get_outline_report(DocxPackage(f))
    assert isinstance(out, dict) and out["headings"] == []


def test_an_undefined_canonical_heading_id_still_counts(tmp_path):
    """A reference to "Heading1" with no definition reads as before."""
    body = _p("Made-up undefined heading", "Heading1") + _p("Made-up body.")
    f = make_doc(tmp_path / "undef.docx", "german", body=body)
    out = read.get_outline_report(DocxPackage(f))
    assert [(h["paragraph_index"], h["level"]) for h in out] == [(0, 1)]


# ---------------------------------------- malformed outline levels

@pytest.mark.parametrize("value", ["banana", "", None, "1.5"])
@pytest.mark.parametrize("where", ["paragraph", "style"])
def test_a_malformed_outline_level_is_refused_plainly(value, where, tmp_path):
    attr = "" if value is None else f' w:val="{value}"'
    lvl = f"<w:outlineLvl{attr}/>"
    if where == "paragraph":
        body = _p("Made-up odd heading", None, lvl) + _p("Made-up body.")
        f = make_doc(tmp_path / "bad.docx", "german", body=body)
    else:
        styles = _styles(IDS["german"]).replace(
            '<w:name w:val="heading 2"/>', f'<w:name w:val="Made-up Odd"/><w:pPr>{lvl}</w:pPr>')
        f = make_doc(tmp_path / "bad.docx", "german", styles=styles)
    with pytest.raises(DocumentCorrupt, match="outline level"):
        read.get_outline_report(DocxPackage(f))
    payload, is_error, _ = fh.start().call("word_read", {"op": "get_outline", "args": {
        "file_path": str(f), "live": "off"}})
    assert is_error and payload["error"]["code"] == "UNSUPPORTED_CONTENT", payload


@pytest.mark.parametrize("value", ["0", " 1 ", "+2", "9", "-1"])
def test_well_formed_outline_levels_read_as_before(value, tmp_path):
    body = _p("Made-up level heading", None, f'<w:outlineLvl w:val="{value}"/>')
    f = make_doc(tmp_path / "ok.docx", "german", body=body)
    out = read.get_outline_report(DocxPackage(f))
    n = int(value)
    if 0 <= n <= 8:
        assert [(h["paragraph_index"], h["level"]) for h in out] == [(0, n + 1)]
    else:
        assert isinstance(out, dict) and out["headings"] == []
