"""A Strict OOXML or flat XML file with a password to modify must never reach an
editing open in the server's hidden Word.

For a transitional .docx with a password to modify, the dummy write
password the server passes makes Word raise. For a Strict OOXML file or a
flat XML file (Word XML Document) Word does not take it, and asks for the
password in its "Password" dialog instead, which DisplayAlerts does not
suppress. The write-protection pre-check read only a transitional
word/settings.xml, so those files went straight to Word on the routes that
open for editing (com_refresh_fields, com_proofing_errors, the encrypted
copy, a merge's first file).

Measured on a private desktop (Word-made samples): opening such a
file READ-ONLY shows no dialog, but Document.WriteReserved is then False
for every file, so Word cannot be asked; the file itself is read instead:
the settings part found through the package's relationships, in either
WordprocessingML namespace, inside a zip or a flat XML package. Word 2003
XML (the older single-file format) carries no write protection when Word
16 saves it, so there is nothing to read there.

The unit tests build the packages with exactly the markup Word writes and
never start Word. The last test makes the files with Word itself and runs
the three routes in a real hidden Word on a private desktop, where a dialog
fails the test instead of reaching anyone's screen."""

from __future__ import annotations

import contextlib
import json
import sys
import textwrap
import zipfile
from pathlib import Path

import pytest

import hidden_word as hw
from word_mcp.com import bridge, convert
from word_mcp.core.errors import DocumentProtected
from word_mcp.core.package import write_protection

T_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
S_W = "http://purl.oclc.org/ooxml/wordprocessingml/main"
T_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
S_REL = "http://purl.oclc.org/ooxml/officeDocument/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

#: What Word 16 writes (measured on Word-made samples).
STRICT_PASSWORD = ('<w:writeProtection w:spinCount="100000" w:hashValue="m34vXZw1TN9JQduiV2k/jY0y'
                   'ILF9GspuGrg9K7kr8991R8gFZLWVnejog6Ko7kK7kXIjRyu8co9PdO4FO2yR4Q==" w:saltValue='
                   '"x6s7Ic2SCICm+IM59ifXsQ==" w:algorithmName="SHA-512"/>')
LEGACY_PASSWORD = ('<w:writeProtection w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" '
                   'w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" '
                   'w:hash="wkDRWk8xAGZEq6X9WSB2J/18Q8+5mdIw2kfCae7qhvNPSliuFrOEMJiJZMI1rs/w3gPqUVO3dp'
                   'S9f1IONg+fbA==" w:salt="oiRR5rECof9mb5teC1CHlw=="/>')
RECOMMENDED = '<w:writeProtection w:recommended="1"/>'


def _settings(ns: str, protection: str) -> str:
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:settings xmlns:w="{ns}"><w:zoom w:percent="100"/>{protection}'
            f'<w:defaultTabStop w:val="720"/></w:settings>')


def _document(ns: str) -> str:
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="{ns}">'
            f'<w:body><w:p><w:r><w:t>Body text.</w:t></w:r></w:p><w:sectPr/></w:body></w:document>')


def _rels(*rels) -> str:
    body = "".join(f'<Relationship Id="rId{i}" Type="{t}" Target="{target}"/>'
                   for i, (t, target) in enumerate(rels, start=1))
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{PKG_REL}">{body}</Relationships>')


def strict_docx(path: Path, protection: str, *, settings_name: str = "settings.xml") -> Path:
    """A Strict OOXML package, as Word saves "Strict Open XML Document"."""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.'
            'openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType='
            '"application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" '
            'ContentType="application/xml"/></Types>'))
        z.writestr("_rels/.rels", _rels((f"{S_REL}/officeDocument", "word/document.xml")))
        z.writestr("word/document.xml", _document(S_W))
        z.writestr("word/_rels/document.xml.rels", _rels((f"{S_REL}/settings", settings_name)))
        z.writestr(f"word/{settings_name}", _settings(S_W, protection))
    return path


def flat_xml(path: Path, protection: str) -> Path:
    """A flat XML package, as Word saves "Word XML Document" (*.xml)."""
    def part(name, xml):
        body = xml.split("?>", 1)[1]
        return (f'<pkg:part pkg:name="{name}" pkg:contentType="application/xml">'
                f'<pkg:xmlData>{body}</pkg:xmlData></pkg:part>')
    path.write_text(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<?mso-application progid="Word.Document"?>'
        '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
        + part("/_rels/.rels", _rels((f"{T_REL}/officeDocument", "word/document.xml")))
        + part("/word/_rels/document.xml.rels", _rels((f"{T_REL}/settings", "settings.xml")))
        + part("/word/document.xml", _document(T_W))
        + part("/word/settings.xml", _settings(T_W, protection))
        + "</pkg:package>", encoding="utf-8")
    return path


# ------------------------------------------------------------ the pre-check reads them

@pytest.mark.parametrize("make", [strict_docx, flat_xml], ids=["strict", "flat_xml"])
def test_a_password_to_modify_is_read_in_strict_and_flat_xml(make, tmp_path):
    protection = STRICT_PASSWORD if make is strict_docx else LEGACY_PASSWORD
    f = make(tmp_path / ("x.docx" if make is strict_docx else "x.xml"), protection)
    assert write_protection(f) == {"password_to_modify": True, "read_only_recommended": False}


@pytest.mark.parametrize("make", [strict_docx, flat_xml], ids=["strict", "flat_xml"])
def test_read_only_recommended_is_read_in_strict_and_flat_xml(make, tmp_path):
    f = make(tmp_path / ("x.docx" if make is strict_docx else "x.xml"), RECOMMENDED)
    assert write_protection(f) == {"password_to_modify": False, "read_only_recommended": True}


@pytest.mark.parametrize("make", [strict_docx, flat_xml], ids=["strict", "flat_xml"])
def test_no_protection_reads_as_none(make, tmp_path):
    f = make(tmp_path / ("x.docx" if make is strict_docx else "x.xml"), "")
    assert write_protection(f) is None


def test_the_settings_part_is_found_through_the_relationships(tmp_path):
    """Word finds the settings part by relationship, not by name; so does the
    pre-check (a package whose settings part has another name)."""
    f = strict_docx(tmp_path / "renamed.docx", STRICT_PASSWORD, settings_name="opts.xml")
    assert write_protection(f) == {"password_to_modify": True, "read_only_recommended": False}


def test_other_files_read_as_none(tmp_path):
    rtf = tmp_path / "x.rtf"
    rtf.write_bytes(b"{\\rtf1\\ansi Body text.}")
    junk = tmp_path / "x.xml"
    junk.write_bytes(b"<?xml version='1.0'?><notword><w:writeProtection/></notword")  # broken
    assert write_protection(rtf) is None
    assert write_protection(junk) is None
    assert write_protection(tmp_path / "missing.docx") is None


# ------------------------------------------- every editing route refuses before Word

class WordWouldStart(AssertionError):
    pass


@pytest.fixture
def no_word(monkeypatch):
    @contextlib.contextmanager
    def guard():
        raise WordWouldStart("a hidden Word was about to start")
        yield  # pragma: no cover
    monkeypatch.setattr(bridge, "_word", guard)
    monkeypatch.setattr(convert, "_word", guard)
    monkeypatch.setattr(bridge, "_open_in_running_word", lambda p: False, raising=False)


EDITING_ROUTES = {
    "refresh_fields": lambda f, o: bridge.refresh_fields(str(f)),
    "proofing_errors": lambda f, o: bridge.proofing_errors(str(f)),
    "save_with_password": lambda f, o: bridge.save_with_password(str(f), str(o / "p.docx"),
                                                                 password="x"),
    "merge_first": lambda f, o: bridge.merge_documents([str(f), str(f)], str(o / "m.docx")),
}


@pytest.mark.parametrize("make", [strict_docx, flat_xml], ids=["strict", "flat_xml"])
@pytest.mark.parametrize("route", sorted(EDITING_ROUTES))
def test_a_strict_or_flat_xml_password_to_modify_is_refused_before_word(route, make, tmp_path,
                                                                        no_word):
    protection = STRICT_PASSWORD if make is strict_docx else LEGACY_PASSWORD
    f = make(tmp_path / ("x.docx" if make is strict_docx else "x.xml"), protection)
    before = f.read_bytes()
    with pytest.raises(DocumentProtected) as exc:
        EDITING_ROUTES[route](f, tmp_path)
    assert "password to modify" in str(exc.value), exc.value
    assert f.read_bytes() == before
    assert not (tmp_path / "m.docx").exists() and not (tmp_path / "p.docx").exists()


# ------------------------------------------------------ the real thing, in Word

CHILD = textwrap.dedent(r"""
    import hashlib, json, os, sys, threading, time
    tree, d, out = sys.argv[1:4]
    sys.path[:0] = [os.path.join(tree, "src"), os.path.join(tree, "tests"),
                    os.path.join(tree, "tests", "unit")]
    import conftest  # the Community policy, as the suite installs it
    import family_harness as fh, hidden_word as hw, private_desktop as pd
    from word_mcp.com import bridge
    started = {}
    real = bridge._acquisition_token
    def rec(b, a):
        c = real(b, a)
        for pid in (c or {}):
            started[pid] = bridge._creation_time(pid)
        return c
    bridge._acquisition_token = rec
    # The inputs, made by Word itself: SaveAs2(FileName, FileFormat, LockComments,
    # Password, AddToRecentFiles, WritePassword). 24 = Strict, 19 = flat XML.
    maker = hw.HiddenWord()
    files = []
    for route in ("refresh", "proofing", "encrypt"):
        for name, fmt in ((f"strict_{route}.docx", 24), (f"flat_{route}.xml", 19)):
            doc = maker.app.Documents.Add()
            doc.Content.Text = "A file with a password to modify."
            doc.SaveAs2(os.path.join(d, name), fmt, False, "", False, "modify-pw")
            doc.Close(0)
            files.append((route, name))
    maker.close()
    dialogs, stop = [], threading.Event()
    def watch():
        while not stop.is_set():
            for r in pd.windows():
                if r["visible"] and r["class"] in ("NUIDialog", "#32770", "bosa_sdm_msword"):
                    if [r["class"], r["title"]] not in dialogs:
                        dialogs.append([r["class"], r["title"]])
            time.sleep(0.1)
    threading.Thread(target=watch, daemon=True).start()
    sha = lambda p: hashlib.sha256(open(p, "rb").read()).hexdigest()
    ops = {"refresh": ("com_refresh_fields", {}),
           "proofing": ("com_proofing_errors", {"timeout": 20}),
           "encrypt": ("com_save_document", {"password": "pw-1"})}
    calls = []
    h = fh.start()
    for route, name in files:
        f = os.path.join(d, name)
        op, extra = ops[route]
        if route == "encrypt":
            extra = {**extra, "output_path": f + ".enc.docx"}
        before = sha(f)
        t0 = time.monotonic()
        with hw.guard(d):
            p, err, _ = h.call("word_app", {"op": op, "args": {"file_path": f, **extra}})
        calls.append({"name": name, "op": op, "secs": round(time.monotonic() - t0, 1),
                      "is_error": err, "payload": p, "unchanged": sha(f) == before})
    stop.set()
    end = time.monotonic() + 20
    alive = lambda: [q for q, c in started.items() if c and bridge._creation_time(q) == c]
    while alive() and time.monotonic() < end:
        time.sleep(0.25)
    left = alive()
    for q in left:
        bridge._end_owned_word_at_exit({q: started[q]})
    json.dump({"calls": calls, "dialogs": dialogs, "word_left": left, "started": list(started)},
              open(out, "w"), default=str)
""")


@pytest.mark.hidden_word
@pytest.mark.timeout(300)
@pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")
def test_word_made_strict_and_flat_xml_files_never_show_the_password_dialog(tmp_path):
    import private_desktop as pd

    if not pd.available():
        pytest.skip("needs a Windows desktop of its own")
    child, out = tmp_path / "child.py", tmp_path / "out.json"
    child.write_text(CHILD, encoding="utf-8")
    tree = str(Path(__file__).resolve().parents[2])
    code, timed_out = pd.run([sys.executable, "-X", "utf8", str(child), tree, str(tmp_path),
                              str(out)], str(tmp_path / "child.log"), timeout=280)
    assert out.exists(), (code, timed_out,
                          (tmp_path / "child.log").read_text("utf-8", "replace")[-3000:])
    res = json.loads(out.read_text(encoding="utf-8"))
    assert res["dialogs"] == [], res["dialogs"]
    assert len(res["calls"]) == 6, res
    for call in res["calls"]:
        assert call["is_error"], call
        assert call["payload"]["error"]["code"] == "UNSUPPORTED_CONTENT", call
        assert "password to modify" in call["payload"]["error"]["message"], call
        assert call["secs"] < 15, call  # refused before Word, not after a timeout
        assert call["unchanged"], call
    assert res["started"] == [], res  # no hidden Word was started for any of them
    assert res["word_left"] == [], res
