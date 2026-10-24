"""Every XML part is read with one hardened parser, and a part that declares
a DTD is refused plainly and fast.

A Word package's XML never carries a document type declaration (the Open
Packaging Conventions forbid one). A DTD is how a part expands text without
limit ("billion laughs", quadratic blowup) or reads another file (an
external entity). The parser loaded none of that, but it EXPANDED internal
entities (lxml's default), and every part read with it: the refusal must
come before any parsing, with a sentence, never an engine error or a hang.

The write-protection pre-check (the only thing between a password-to-modify
file and Word's password dialog) looked for the ASCII bytes
"writeProtection" before parsing settings, so the same settings saved in
UTF-16 read as unprotected. No encoding may bypass
it.

Every document here is made up in code."""

from __future__ import annotations

import ast
import time
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from word_mcp.core import xmlsafe
from word_mcp.core.errors import DocumentCorrupt, ValidationFailed
from word_mcp.core.package import DocxPackage, write_protection
from word_mcp.ops import read

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
S_W = "http://purl.oclc.org/ooxml/wordprocessingml/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

SRC = Path(__file__).resolve().parents[2] / "src" / "word_mcp"


def _doc_xml(body: str = "<w:p><w:r><w:t>Made-up body text.</w:t></w:r></w:p>") -> str:
    return f'{DECL}<w:document xmlns:w="{W}"><w:body>{body}<w:sectPr/></w:body></w:document>'


def _settings_xml(inner: str = "") -> str:
    return (f'{DECL}<w:settings xmlns:w="{W}"><w:zoom w:percent="100"/>{inner}'
            '<w:defaultTabStop w:val="720"/></w:settings>')


def make_docx(path: Path, *, parts: dict[str, bytes | str] | None = None) -> Path:
    """A minimal transitional package: document, settings, one customXml
    item. `parts` replaces or adds parts by name."""
    base: dict[str, bytes | str] = {
        "[Content_Types].xml": (
            f'{DECL}<Types xmlns="{CT}"><Default Extension="rels" ContentType='
            '"application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" '
            'ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType='
            '"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '</Types>'),
        "_rels/.rels": (
            f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" '
            f'Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>'),
        "word/document.xml": _doc_xml(),
        "word/_rels/document.xml.rels": (
            f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" '
            f'Type="{REL}/settings" Target="settings.xml"/><Relationship Id="rId2" '
            f'Type="{REL}/customXml" Target="../customXml/item1.xml"/></Relationships>'),
        "word/settings.xml": _settings_xml(),
        "customXml/item1.xml": f'{DECL}<made-up-data><entry>Sample value</entry></made-up-data>',
    }
    base.update(parts or {})
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in base.items():
            z.writestr(name, data.encode("utf-8") if isinstance(data, str) else data)
    return path


# ------------------------------------------------------------- the attacks

def _laughs() -> str:
    ents = '<!ENTITY a "made up made up ">' + "".join(
        f'<!ENTITY {chr(98 + i)} "{("&" + chr(97 + i) + ";") * 10}">' for i in range(9))
    return f"<!DOCTYPE w:document [{ents}]>"


def billion_laughs() -> str:
    return DECL + _laughs() + _doc_xml("<w:p><w:r><w:t>&j;</w:t></w:r></w:p>").split("?>", 1)[1]


def quadratic_blowup() -> str:
    big = "Q" * 40000
    return (DECL + f'<!DOCTYPE w:document [<!ENTITY q "{big}">]>'
            + _doc_xml("<w:p><w:r><w:t>" + "&q;" * 40000 + "</w:t></w:r></w:p>").split("?>", 1)[1])


def external_entity(target: Path) -> str:
    url = target.resolve().as_uri()
    return (DECL + f'<!DOCTYPE w:document [<!ENTITY x SYSTEM "{url}">]>'
            + _doc_xml("<w:p><w:r><w:t>&x;</w:t></w:r></w:p>").split("?>", 1)[1])


def parameter_entity(target: Path) -> str:
    url = target.resolve().as_uri()
    return (DECL + f'<!DOCTYPE w:document [<!ENTITY % p SYSTEM "{url}"> %p;]>'
            + _doc_xml().split("?>", 1)[1])


def small_internal_entity() -> str:
    return (DECL + '<!DOCTYPE w:document [<!ENTITY s "made-up words">]>'
            + _doc_xml("<w:p><w:r><w:t>&s;</w:t></w:r></w:p>").split("?>", 1)[1])


@pytest.fixture
def marker_file(tmp_path):
    """A made-up local file an external entity points at; it must never be read."""
    f = tmp_path / "made_up_target.txt"
    f.write_text("MADE-UP-MARKER-7f3a", encoding="utf-8")
    return f


ATTACKS = {
    "billion_laughs": lambda m: billion_laughs(),
    "quadratic_blowup": lambda m: quadratic_blowup(),
    "external_entity": external_entity,
    "parameter_entity": parameter_entity,
    "small_internal_entity": lambda m: small_internal_entity(),
}


@pytest.mark.parametrize("part", ["word/document.xml", "customXml/item1.xml",
                                  "word/settings.xml", "word/_rels/document.xml.rels"])
@pytest.mark.parametrize("attack", sorted(ATTACKS))
def test_a_part_that_declares_a_dtd_is_refused_at_open_fast_and_plainly(
        attack, part, tmp_path, marker_file):
    xml = ATTACKS[attack](marker_file)
    f = make_docx(tmp_path / "attack.docx", parts={part: xml})
    t0 = time.perf_counter()
    with pytest.raises(DocumentCorrupt) as err:
        DocxPackage(f)
    assert time.perf_counter() - t0 < 2.0
    msg = str(err.value)
    assert "document type declaration" in msg and part in msg and "Nothing was changed" in msg
    assert "MADE-UP-MARKER" not in msg


@pytest.mark.parametrize("attack", sorted(ATTACKS))
def test_the_read_surface_refuses_with_unsupported_content(attack, tmp_path, marker_file):
    import family_harness as fh

    f = make_docx(tmp_path / "attack.docx", parts={"word/document.xml": ATTACKS[attack](marker_file)})
    t0 = time.perf_counter()
    payload, is_error, _ = fh.start().call(
        "word_read", {"op": "get_text", "args": {"file_path": str(f), "live": "off"}})
    assert time.perf_counter() - t0 < 10.0
    assert is_error and payload["error"]["code"] == "UNSUPPORTED_CONTENT", payload
    assert "document type declaration" in payload["error"]["message"]
    assert "MADE-UP-MARKER" not in str(payload)


@pytest.mark.parametrize("enc", ["utf-16-le", "utf-16-be"])
def test_a_utf16_part_that_declares_a_dtd_is_refused(enc, tmp_path):
    bom = b"\xff\xfe" if enc == "utf-16-le" else b"\xfe\xff"
    xml = small_internal_entity().replace('encoding="UTF-8"', 'encoding="UTF-16"')
    f = make_docx(tmp_path / "u16.docx", parts={"word/document.xml": bom + xml.encode(enc)})
    with pytest.raises(DocumentCorrupt, match="document type declaration"):
        DocxPackage(f)


def test_a_declaration_after_a_long_prolog_is_still_refused_at_open(tmp_path):
    pad = "<!-- " + "made-up padding " * 20000 + "--><?ks4 made-up?>"
    xml = small_internal_entity().replace("<!DOCTYPE", pad + "<!DOCTYPE", 1)
    f = make_docx(tmp_path / "pad.docx", parts={"customXml/item1.xml": xml})
    with pytest.raises(DocumentCorrupt, match="document type declaration"):
        DocxPackage(f)


def test_the_word_doctype_in_a_prolog_comment_is_not_a_declaration(tmp_path):
    xml = _doc_xml().replace("?>", "?><!-- made-up: <!DOCTYPE is only text here -->", 1)
    pkg = DocxPackage(make_docx(tmp_path / "pc.docx", parts={"word/document.xml": xml}))
    assert [p["text"] for p in read.get_paragraphs(pkg)] == ["Made-up body text."]


def test_the_word_doctype_inside_a_comment_is_not_a_declaration(tmp_path):
    body = "<!-- made-up note: <!DOCTYPE is not declared here -->"
    xml = _doc_xml().replace("<w:body>", "<w:body>" + body)
    pkg = DocxPackage(make_docx(tmp_path / "c.docx", parts={"word/document.xml": xml}))
    assert [p["text"] for p in read.get_paragraphs(pkg)] == ["Made-up body text."]


def test_a_part_added_after_open_is_parsed_hardened(tmp_path, marker_file):
    pkg = DocxPackage(make_docx(tmp_path / "late.docx"))
    pkg.set_raw_part("customXml/item2.xml", external_entity(marker_file).encode())
    with pytest.raises(DocumentCorrupt, match="document type declaration"):
        pkg.tree("customXml/item2.xml")


def test_a_saved_part_that_declares_a_dtd_fails_validation(tmp_path):
    pkg = DocxPackage(make_docx(tmp_path / "out.docx"))
    pkg.set_raw_part("customXml/item1.xml", small_internal_entity().encode())
    with pytest.raises(ValidationFailed, match="document type declaration"):
        pkg.save(tmp_path / "out2.docx")
    assert not (tmp_path / "out2.docx").exists()


# ------------------------------------------------------------- the parser

def test_the_parser_never_expands_or_loads(marker_file):
    p = xmlsafe.parser()
    for opt in ("resolve_entities", "no_network", "load_dtd", "dtd_validation",
                "attribute_defaults"):
        with pytest.raises(ValueError):
            xmlsafe.parser(**{opt: True})
    calls = []

    class Spy(etree.Resolver):
        def resolve(self, url, pubid, context):
            calls.append(url)

    p.resolvers.add(Spy())
    for xml in (external_entity(marker_file), parameter_entity(marker_file)):
        # Below the refusal: the raw parser itself reads nothing.
        root = etree.fromstring(xml.encode(), parser=p)
        assert "MADE-UP-MARKER" not in "".join(root.itertext())
    assert calls == []


def test_fromstring_refuses_every_attack_in_memory(marker_file):
    for make in ATTACKS.values():
        with pytest.raises(DocumentCorrupt, match="document type declaration"):
            xmlsafe.fromstring(make(marker_file).encode(), doc="made-up.docx", part="x.xml")


#: The XML entry points of lxml and the standard library. Outside the
#: hardened module every parse goes through it.
_RAW_CALLS = {("etree", "fromstring"), ("etree", "XML"), ("etree", "parse"),
              ("etree", "iterparse"), ("etree", "XMLParser"), ("etree", "XMLPullParser"),
              ("_et", "fromstring"), ("_et", "XML"), ("_et", "parse"), ("_et", "XMLParser"),
              ("_lxml_etree", "fromstring"), ("ElementTree", "fromstring"),
              ("minidom", "parseString"), ("minidom", "parse"), ("sax", "parse"),
              ("sax", "parseString"), ("objectify", "fromstring")}


def test_no_module_parses_xml_outside_the_hardened_parser():
    roots = [SRC, SRC.parents[1] / "scripts"]
    offenders = []
    for root in roots:
        for py in sorted(root.rglob("*.py")):
            if py.name == "xmlsafe.py":
                continue
            tree = ast.parse(py.read_text(encoding="utf-8"))
            for node in ast.walk(tree):
                if (isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute)
                        and isinstance(node.func.value, ast.Name)
                        and (node.func.value.id, node.func.attr) in _RAW_CALLS):
                    offenders.append(f"{py.relative_to(root.parent)}:{node.lineno} "
                                     f"{node.func.value.id}.{node.func.attr}")
                if isinstance(node, (ast.Import, ast.ImportFrom)):
                    names = [a.name for a in node.names]
                    mod = getattr(node, "module", None) or ""
                    if "xml.dom.minidom" in names or mod.startswith(("xml.dom", "xml.sax")) and \
                            any(n in ("parse", "parseString", "make_parser") for n in names):
                        offenders.append(f"{py.relative_to(root.parent)}:{node.lineno} {mod}")
    assert offenders == []


# ------------------------------------------------------ encoding variants

PASSWORD = ('<w:writeProtection w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" '
            'w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" '
            'w:hash="TWFkZS11cCBoYXNoIGZvciBhIHRlc3Q=" w:salt="TWFkZS11cCBzYWx0"/>')
RECOMMENDED = '<w:writeProtection w:recommended="1"/>'


def _encode(xml: str, variant: str) -> bytes:
    if variant == "utf-8":
        return xml.encode("utf-8")
    if variant == "utf-8-bom":
        return b"\xef\xbb\xbf" + xml.encode("utf-8")
    u16 = xml.replace('encoding="UTF-8"', 'encoding="UTF-16"')
    if variant == "utf-16-le-bom":
        return b"\xff\xfe" + u16.encode("utf-16-le")
    if variant == "utf-16-be-bom":
        return b"\xfe\xff" + u16.encode("utf-16-be")
    if variant == "utf-16-le-nobom":
        return u16.encode("utf-16-le")
    raise AssertionError(variant)


VARIANTS = ["utf-8", "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom", "utf-16-le-nobom"]


@pytest.mark.parametrize("variant", VARIANTS)
@pytest.mark.parametrize("protection,expected", [
    (PASSWORD, {"password_to_modify": True, "read_only_recommended": False}),
    (RECOMMENDED, {"password_to_modify": False, "read_only_recommended": True}),
], ids=["password", "recommended"])
def test_write_protection_is_read_in_every_encoding(variant, protection, expected, tmp_path):
    f = make_docx(tmp_path / "wp.docx",
                  parts={"word/settings.xml": _encode(_settings_xml(protection), variant)})
    assert write_protection(f) == expected


@pytest.mark.parametrize("variant", VARIANTS)
def test_strict_write_protection_is_read_in_every_encoding(variant, tmp_path):
    xml = _settings_xml(RECOMMENDED).replace(W, S_W)
    f = make_docx(tmp_path / "wps.docx", parts={"word/settings.xml": _encode(xml, variant)})
    assert write_protection(f) == {"password_to_modify": False, "read_only_recommended": True}


@pytest.mark.parametrize("variant", VARIANTS)
def test_unprotected_settings_read_as_none_in_every_encoding(variant, tmp_path):
    f = make_docx(tmp_path / "plain.docx",
                  parts={"word/settings.xml": _encode(_settings_xml(), variant)})
    assert write_protection(f) is None


def test_settings_that_do_not_parse_still_report_their_protection(tmp_path):
    """A settings part that is not well-formed (Word would offer a repair) but
    names a write protection is reported as protected, never as clean."""
    broken = _settings_xml(PASSWORD).replace("<w:defaultTabStop", "<w:defaultTabStop <")
    f = make_docx(tmp_path / "broken.docx",
                  parts={"word/settings.xml": _encode(broken, "utf-16-le-bom")})
    assert write_protection(f) == {"password_to_modify": True, "read_only_recommended": False}


def test_settings_that_declare_a_dtd_are_refused_by_the_pre_check(tmp_path):
    xml = DECL + '<!DOCTYPE w:settings [<!ENTITY r "1">]>' + _settings_xml(
        '<w:writeProtection w:recommended="&r;"/>').split("?>", 1)[1]
    f = tmp_path / "dtd_settings.docx"
    make_docx(f, parts={"word/settings.xml": xml})
    with pytest.raises(DocumentCorrupt, match="document type declaration"):
        write_protection(f)


@pytest.mark.parametrize("variant", VARIANTS)
def test_the_editing_routes_refuse_a_utf16_password_file_before_word(variant, tmp_path):
    from word_mcp.com import bridge
    from word_mcp.core.errors import DocumentProtected

    f = make_docx(tmp_path / "route.docx",
                  parts={"word/settings.xml": _encode(_settings_xml(PASSWORD), variant)})
    with pytest.raises(DocumentProtected, match="password to modify"):
        bridge._refuse_write_protected(f)


@pytest.mark.parametrize("variant", VARIANTS)
def test_document_protection_is_read_in_every_encoding(variant, tmp_path):
    from word_mcp.core import protection_gate

    xml = _settings_xml('<w:documentProtection w:edit="readOnly" w:enforcement="1"/>')
    f = make_docx(tmp_path / "dp.docx", parts={"word/settings.xml": _encode(xml, variant)})
    assert protection_gate.read_file_state(f)[0] == "readOnly"


def test_document_protection_with_a_dtd_is_refused_not_read_as_unprotected(tmp_path):
    from word_mcp.core import protection_gate

    xml = DECL + '<!DOCTYPE w:settings [<!ENTITY m "readOnly">]>' + _settings_xml(
        '<w:documentProtection w:edit="&m;" w:enforcement="1"/>').split("?>", 1)[1]
    f = make_docx(tmp_path / "dpdtd.docx", parts={"word/settings.xml": xml})
    with pytest.raises(DocumentCorrupt, match="document type declaration"):
        protection_gate.read_file_state(f)


# ------------------------------------ XML comments and instructions

def _with_nodes(kind: str) -> str:
    node = "<!-- made-up producer note -->" if kind == "comment" else "<?ks4 made-up?>"
    return _doc_xml(f"<w:p><w:r><w:t>First made-up line.</w:t></w:r></w:p>{node}"
                    f"<w:p><w:r><w:t>Second</w:t>{node}<w:t> line.</w:t></w:r></w:p>")


@pytest.mark.parametrize("kind", ["comment", "pi"])
def test_comments_and_instructions_read_like_their_absence(kind, tmp_path):
    """Between body paragraphs and between run children, an XML comment or a
    processing instruction reads exactly as the document without it (the
    traversal raised on these nodes)."""
    pkg = DocxPackage(make_docx(tmp_path / f"{kind}.docx",
                                parts={"word/document.xml": _with_nodes(kind)}))
    assert [p["text"] for p in read.get_paragraphs(pkg)] == [
        "First made-up line.", "Second line."]
    assert read.get_document_info(pkg)["paragraphs"] == 2


@pytest.mark.parametrize("kind", ["comment", "pi"])
def test_an_edit_saves_a_document_that_held_them(kind, tmp_path):
    import family_harness as fh

    f = make_docx(tmp_path / f"edit_{kind}.docx", parts={"word/document.xml": _with_nodes(kind)})
    payload, is_error, _ = fh.start().call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": str(f), "location": {"paragraph": 0},
        "paragraphs": [{"text": "Inserted made-up line."}]}})
    assert not is_error, payload
    assert [p["text"] for p in read.get_paragraphs(DocxPackage(f))] == [
        "First made-up line.", "Inserted made-up line.", "Second line."]


def test_custom_xml_data_parts_keep_their_comments_and_instructions(tmp_path):
    xml = (DECL + "<?mso-contentType ?><made-up-data><!-- kept note -->"
           "<entry>Sample value</entry></made-up-data>")
    pkg = DocxPackage(make_docx(tmp_path / "cx.docx", parts={"customXml/item1.xml": xml}))
    out = etree.tostring(pkg.tree("customXml/item1.xml"))
    assert b"mso-contentType" in out and b"kept note" in out


@pytest.mark.parametrize("attack", ["billion_laughs", "small_internal_entity"])
def test_a_flat_xml_package_that_declares_a_dtd_is_refused_by_the_pre_check(attack, tmp_path):
    """The pre-check reads a flat XML package ("Word XML Document") with the
    hardened streaming parser; a DTD there is refused, not read as clean."""
    ents = _laughs() if attack == "billion_laughs" else \
        '<!DOCTYPE pkg:package [<!ENTITY s "made up">]>'
    body = "&j;" if attack == "billion_laughs" else "&s;"
    f = tmp_path / "flat.xml"
    f.write_text(
        DECL + ents.replace("w:document", "pkg:package")
        + '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
        f'<pkg:part pkg:name="/word/settings.xml"><pkg:xmlData><w:settings xmlns:w="{W}">'
        f'<w:writeProtection w:recommended="1"/><w:zoom w:val="{body}"/></w:settings>'
        "</pkg:xmlData></pkg:part></pkg:package>", encoding="utf-8")
    with pytest.raises(DocumentCorrupt, match="document type declaration"):
        write_protection(f)
