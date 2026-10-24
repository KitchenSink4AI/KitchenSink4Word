"""The document's Author property never takes an email address.

An `author` that contains "@", sent to set_document_properties or to any other
path that writes the core property (dc:creator), is never written. The next
name in the usual order is written instead: the assistant label with
KS4W_AUTHOR=assistant, else the Office user name, else the Windows sign-in
name, else "Author". The answer says so in one sentence (author_note) and the
help of the argument says it too. The property is not a signature, so
author="assistant" is written as given, and the server never writes
cp:lastModifiedBy, so no address reaches that element either.
"""
from __future__ import annotations

import re
import zipfile

import pytest

import family_harness as fh
from word_mcp import registry, runtime
from word_mcp import server as srv
from word_mcp.core import authorship
from word_mcp.core.package import DocxPackage
from word_mcp.ops import batch as batch_ops
from word_mcp.ops import structure as structure_ops
from word_mcp.settings import Settings
from word_mcp.surface import help as help_mod

LABEL = "AI Assistant via KS4Word"
EMAIL = "casey.nguyen@example.com"


@pytest.fixture(autouse=True)
def no_started_plan():
    runtime.reset()
    yield
    runtime.reset()


@pytest.fixture
def office(monkeypatch):
    values = {"UserName": "Dana Reyes", "UserInitials": "DR"}
    monkeypatch.setattr(authorship, "_office_value", lambda name: values.get(name))
    return values


def _doc(tmp_path, name="a.docx") -> str:
    f = str(tmp_path / name)
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Body text."}])
    return f


def _core(path: str) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read("docProps/core.xml").decode("utf-8")


def _creator(path: str) -> str | None:
    m = re.search(r"<dc:creator>([^<]*)</dc:creator>", _core(path))
    return m.group(1) if m else None


def _one_sentence(note: str, name: str) -> bool:
    plain = note.replace(name, "NAME")
    return (plain.endswith(".") and "\n" not in plain
            and len(re.split(r"(?<=[.!?])\s+(?=[A-Z])", plain)) == 1)


# ------------------------------------------------------------------ the op itself


def test_an_email_address_sent_as_the_author_property_is_never_written(tmp_path, office):
    f = _doc(tmp_path)
    out = srv.set_document_properties(f, title="Notes", author=EMAIL)
    assert _creator(f) == "Dana Reyes"
    assert "@" not in _core(f) and EMAIL not in _core(f)
    assert out["author_note"] == authorship.email_note("Dana Reyes"), out
    assert _one_sentence(out["author_note"], "Dana Reyes") and EMAIL not in out["author_note"]


@pytest.mark.parametrize("mode,name", [("user", "Dana Reyes"), ("assistant", LABEL)])
def test_through_the_tool_the_next_name_is_written_and_the_answer_says_so(tmp_path, office,
                                                                          mode, name):
    f = _doc(tmp_path)
    payload, err, _ = fh.start(Settings(author_mode=mode)).call("word_document", {
        "op": "set_document_properties", "args": {"file_path": f, "author": EMAIL}})
    assert not err, payload
    assert _creator(f) == name
    assert payload["author_note"] == authorship.email_note(name), payload
    assert EMAIL not in str(payload) and "@" not in _core(f)


def test_an_office_name_that_is_an_address_is_passed_over(tmp_path, monkeypatch):
    values = {"UserName": "dana.reyes@example.org", "UserInitials": "DR"}
    monkeypatch.setattr(authorship, "_office_value", lambda name: values.get(name))
    monkeypatch.setenv("USERNAME", "dreyes")
    f = _doc(tmp_path)
    out = srv.set_document_properties(f, author=EMAIL)
    assert _creator(f) == "dreyes" and "@" not in _core(f)
    assert out["author_note"] == authorship.email_note("dreyes"), out


def test_without_any_name_the_fallback_is_written(tmp_path, monkeypatch):
    monkeypatch.setattr(authorship, "_office_value", lambda name: None)
    for var in ("USERNAME", "USER", "LOGNAME"):
        monkeypatch.delenv(var, raising=False)
    f = _doc(tmp_path)
    out = srv.set_document_properties(f, author=EMAIL)
    assert _creator(f) == authorship.FALLBACK_NAME
    assert out["author_note"] == authorship.email_note(authorship.FALLBACK_NAME), out


# --------------------------------------------------- every path that writes the property


def test_the_function_that_writes_the_property_replaces_the_address_itself(tmp_path, office):
    f = _doc(tmp_path)
    pkg = DocxPackage(f)
    out = structure_ops.set_document_properties(pkg, author=EMAIL)
    pkg.save(do_backup=False)
    assert _creator(f) == "Dana Reyes" and "@" not in _core(f)
    assert out["author_note"] == authorship.email_note("Dana Reyes"), out
    assert out["properties_set"].count("creator") == 1


def test_the_batch_engine_replaces_the_address_too(tmp_path, office):
    f = _doc(tmp_path)
    res = batch_ops.batch_apply([f], [{"tool": "set_document_properties",
                                       "params": {"title": "Notes", "author": EMAIL}}],
                                backup=False)
    assert res["saved"] == [f], res
    assert _creator(f) == "Dana Reyes" and "@" not in _core(f)
    done = res["files"][0]["operations"][0]["result"]
    assert done["author_note"] == authorship.email_note("Dana Reyes"), done


# --------------------------------------------------------------- what stays as given


def test_a_name_is_written_as_given_with_no_note(tmp_path, office):
    f = _doc(tmp_path)
    out = srv.set_document_properties(f, author="Counsel")
    assert _creator(f) == "Counsel" and "author_note" not in out, out


def test_an_empty_author_clears_the_property_with_no_note(tmp_path, office):
    f = _doc(tmp_path)
    srv.set_document_properties(f, author="Counsel")
    out = srv.set_document_properties(f, author="")
    assert _creator(f) in ("", None) and "author_note" not in out, out


def test_only_the_author_is_special_the_other_properties_keep_an_address(tmp_path, office):
    f = _doc(tmp_path)
    out = srv.set_document_properties(f, title="Write to sales@example.com",
                                      comments="Questions: help@example.com")
    core = _core(f)
    assert "Write to sales@example.com" in core and "Questions: help@example.com" in core
    assert "author_note" not in out, out


def test_the_assistant_word_is_written_as_given_because_the_property_is_no_signature(
        tmp_path, office):
    f = _doc(tmp_path)
    out = srv.set_document_properties(f, author="assistant")
    assert _creator(f) == "assistant" and "author_note" not in out, out
    assert LABEL not in _core(f)


def test_the_server_never_writes_last_modified_by(tmp_path, office):
    """No op writes cp:lastModifiedBy, so no address can reach it through one:
    it stays exactly as the document had it, before and after a property
    call that sends an address."""
    from lxml import etree

    cp = "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}lastModifiedBy"

    def last_modified_by(path):
        with zipfile.ZipFile(path) as z:
            root = etree.fromstring(z.read("docProps/core.xml"))
        return [(el.text or "") for el in root.iter(cp)]

    f = _doc(tmp_path)
    before = last_modified_by(f)
    srv.set_document_properties(f, title="Notes", author=EMAIL)
    srv.insert_paragraphs(f, [{"text": "More."}], track=True, author=EMAIL)
    after = last_modified_by(f)
    assert after == before
    assert "@" not in "".join(after)


# ------------------------------------------ a content control bound to the Author property

CORE_ID = "{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"
_DC = "http://purl.org/dc/elements/1.1/"
_CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
_CORE_MAP = "xmlns:ns0='%s' xmlns:ns1='%s'" % (_DC, _CP)


def _bound(alias, xpath, text, cid):
    return ('<w:sdt><w:sdtPr><w:alias w:val="%s"/><w:tag w:val="%s"/><w:id w:val="%d"/><w:dataBinding '
            'w:prefixMappings="%s" w:xpath="%s" w:storeItemID="%s"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>%s'
            "</w:t></w:r></w:sdtContent></w:sdt>" % (alias, alias.lower().replace(" ", "_"), cid, _CORE_MAP, xpath,
                                                       CORE_ID, text))


def _cover_block(tmp_path, name="cover.docx") -> str:
    """A made-up cover block: Author, Last Modified By and Subject controls bound to the core
    properties (as Word's cover pages and Quick Parts > Document Property bind them), and a plain
    text control with no binding."""
    import corpus_shapes as cs

    body = ("<w:p><w:r><w:t xml:space=\"preserve\">Prepared by </w:t></w:r>%s</w:p>"
            "<w:p><w:r><w:t xml:space=\"preserve\">Last edited by </w:t></w:r>%s</w:p>"
            "<w:p><w:r><w:t xml:space=\"preserve\">About: </w:t></w:r>%s</w:p>"
            '<w:p><w:r><w:t xml:space="preserve">Contact: </w:t></w:r><w:sdt><w:sdtPr><w:alias w:val="Contact"/>'
            '<w:tag w:val="contact"/><w:id w:val="504"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>the depot desk'
            "</w:t></w:r></w:sdtContent></w:sdt></w:p>"
            % (_bound("Author", "/ns1:coreProperties[1]/ns0:creator[1]", "Sample Author", 501),
               _bound("Last Modified By", "/ns1:coreProperties[1]/ns1:lastModifiedBy[1]", "Sample Editor", 502),
               _bound("Subject", "/ns1:coreProperties[1]/ns0:subject[1]", "Crate counts", 503)))
    core = (cs.DECL + '<cp:coreProperties xmlns:cp="%s" xmlns:dc="%s"><dc:subject>Crate counts</dc:subject>'
            "<dc:creator>Sample Author</dc:creator><cp:lastModifiedBy>Sample Editor</cp:lastModifiedBy>"
            "</cp:coreProperties>" % (_CP, _DC))
    path = cs.build(tmp_path / name, body, extra={"docProps/core.xml": core},
                    ct=[("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml")])
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["_rels/.rels"] = (cs.DECL + '<Relationships xmlns="%s"><Relationship Id="rId1" Type="%s/officeDocument" '
                            'Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/'
                            'package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                            "</Relationships>" % (cs.PKG_REL, cs.R)).encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    return str(path)


def _shown(path: str) -> dict:
    from word_mcp.ops import forms

    return {c["alias"]: c["value"] for c in forms.list_content_controls(DocxPackage(path))["controls"]}


def _last_modified_by(path: str) -> str | None:
    m = re.search(r"<cp:lastModifiedBy>([^<]*)</cp:lastModifiedBy>", _core(path))
    return m.group(1) if m else None


def _index(path: str, alias: str) -> int:
    from word_mcp.ops import forms

    return next(c["index"] for c in forms.list_content_controls(DocxPackage(path))["controls"]
                if c["alias"] == alias)


@pytest.mark.parametrize("alias,prop", [("Author", _creator), ("Last Modified By", _last_modified_by)])
@pytest.mark.parametrize("route", ["set_content_control", "set_form_fields"])
def test_an_email_set_in_a_control_bound_to_the_author_is_never_written(tmp_path, office, route, alias,
                                                                        prop):
    """A cover page's Author control (and a control bound to Last Modified By) writes the document
    property it shows: an address set there is replaced by the name that would sign, exactly as
    set_document_properties replaces it, and the answer says so."""
    f = _cover_block(tmp_path)
    if route == "set_content_control":
        out = srv.set_content_control(f, EMAIL, index=_index(f, alias), backup=False)
    else:
        out = srv.set_form_fields(f, {alias: EMAIL}, backup=False)
    assert prop(f) == "Dana Reyes" and _shown(f)[alias] == "Dana Reyes"
    with zipfile.ZipFile(f) as z:
        assert not any("@" in z.read(n).decode("utf-8", "replace") for n in z.namelist() if n.endswith(".xml"))
    assert out["author_note"] == authorship.email_note("Dana Reyes"), out
    assert EMAIL not in str(out)


@pytest.mark.parametrize("mode,name", [("user", "Dana Reyes"), ("assistant", LABEL)])
def test_through_the_tool_the_author_control_takes_the_next_name_and_says_so(tmp_path, office, mode, name):
    f = _cover_block(tmp_path)
    payload, err, _ = fh.start(Settings(author_mode=mode)).call("word_media", {
        "op": "set_form_fields", "args": {"file_path": f, "values": {"Author": EMAIL}}})
    assert not err, payload
    assert _creator(f) == name and _shown(f)["Author"] == name
    assert payload["author_note"] == authorship.email_note(name), payload
    assert EMAIL not in str(payload) and "@" not in _core(f)


def test_a_name_set_in_the_author_control_is_written_as_given_with_no_note(tmp_path, office):
    f = _cover_block(tmp_path)
    out = srv.set_content_control(f, "Robin Vale", index=_index(f, "Author"), backup=False)
    assert _creator(f) == "Robin Vale" and _shown(f)["Author"] == "Robin Vale"
    assert "author_note" not in out, out


def test_an_address_in_a_control_bound_to_another_property_or_none_is_kept(tmp_path, office):
    """Only the author properties are special: a Subject or an unbound text control keeps an
    address as given."""
    f = _cover_block(tmp_path)
    out = srv.set_form_fields(f, {"Subject": "Write to sales@example.com", "Contact": "desk@example.com"},
                              backup=False)
    assert "author_note" not in out, out
    shown = _shown(f)
    assert shown["Subject"] == "Write to sales@example.com" and shown["Contact"] == "desk@example.com"
    assert "<dc:subject>Write to sales@example.com</dc:subject>" in _core(f)
    assert _creator(f) == "Sample Author"


# ----------------------------------------------------------------------- the help


def test_word_help_says_an_address_is_never_written_as_the_document_author():
    payload, err, _ = fh.start().call("word_help", {"op": "set_document_properties"})
    assert not err, payload
    described = payload["args_schema"]["properties"]["author"].get("description", "")
    assert "email address is never written" in described, described
    assert "author_note" in described, described
    doc = " ".join((srv.set_document_properties.__doc__ or "").split())
    assert "email address is never written" in doc, doc


@pytest.mark.parametrize("op,arg", [("set_content_control", "value"), ("set_form_fields", "values")])
def test_word_help_says_an_author_control_never_takes_an_address(op, arg):
    payload, err, _ = fh.start().call("word_help", {"op": op})
    assert not err, payload
    described = payload["args_schema"]["properties"][arg].get("description", "")
    assert "email address is never written" in described and "author_note" in described, described


def test_the_property_help_does_not_offer_the_signing_sentence():
    spec = registry.public_ops()["set_document_properties"]
    described = help_mod.args_schema(spec)["properties"]["author"].get("description", "")
    assert LABEL not in described and "Leave author out" not in described, described
