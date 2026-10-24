"""set_track_changes: Word's Track Changes switch for a closed document.

It writes or removes w:trackRevisions in word/settings.xml at the place the
schema puts it, reports the state it found, and from then on the document's
own setting makes edits that take track record tracked changes. It is a
write like any other: a read-only server does not list it, and a read-only
file or a document protected for tracked changes refuses it.
"""

from __future__ import annotations

import hashlib
import os
import stat
import zipfile
from pathlib import Path

import pytest

import family_harness as fh
import tracked_docs as td
from word_mcp import server as srv
from word_mcp.core.package import DocxPackage, qn
from word_mcp.settings import Settings

ME = "Pat Lee"


@pytest.fixture(scope="module")
def h():
    return fh.start()


def _sha(path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def _settings_children(path) -> list[str]:
    root = DocxPackage(str(path)).root("word/settings.xml")
    return [c.tag.split("}")[1] for c in root if isinstance(c.tag, str)]


def _call(h, tool, op, **args):
    payload, is_error, _ = h.call(tool, {"op": op, "args": args})
    return payload, is_error


def test_track_changes_turns_on_in_a_closed_file_at_its_schema_place(h, tmp_path):
    f = td.make(tmp_path / "on.docx", td.run("The Pilot Model addresses this gap."))
    assert "trackRevisions" not in _settings_children(f)
    out, err = _call(h, "word_review", "set_track_changes", file_path=f, enabled=True)
    assert not err, out
    assert (out["track_changes"], out["was"]) == (True, False)
    kids = _settings_children(f)
    assert "trackRevisions" in kids
    if "defaultTabStop" in kids:
        assert kids.index("trackRevisions") < kids.index("defaultTabStop")
    if "zoom" in kids:
        assert kids.index("zoom") < kids.index("trackRevisions")
    info, _ = _call(h, "word_read", "get_document_info", file_path=f)
    assert info["track_revisions"] is True
    # The document's own setting now makes an edit that takes track tracked.
    out, err = _call(h, "word_edit", "search_and_replace", file_path=f, author=ME,
                     replacements=[{"find": "addresses", "replace": "closes"}])
    assert not err, out
    assert out["track_from_document_setting"] is True
    assert td.marks(f) == [("del", ME, "addresses", "p"), ("ins", ME, "closes", "p")]
    td.healthy(f)


def test_track_changes_turns_off_and_says_it_was_on(tmp_path):
    f = td.make(tmp_path / "off.docx", td.run("Text."))
    srv.set_track_changes(f, enabled=True)
    out = srv.set_track_changes(f, enabled=False)
    assert (out["track_changes"], out["was"]) == (False, True)
    assert "trackRevisions" not in _settings_children(f)
    assert srv.get_document_info(f)["track_revisions"] is False


def test_a_switch_written_off_is_turned_on(tmp_path):
    f = td.make(tmp_path / "val.docx", td.run("Text."))
    pkg = DocxPackage(f)
    from word_mcp.ops import docsettings
    docsettings.ensure_setting(pkg.root("word/settings.xml"), "trackRevisions", "false")
    pkg.mark_dirty("word/settings.xml")
    pkg.save(do_backup=False)
    out = srv.set_track_changes(f, enabled=True)
    assert out["was"] is False
    el = DocxPackage(f).root("word/settings.xml").find(qn("w:trackRevisions"))
    assert el is not None and el.get(qn("w:val")) is None


def test_the_same_state_again_writes_nothing(tmp_path):
    f = td.make(tmp_path / "same.docx", td.run("Text."))
    srv.set_track_changes(f, enabled=True)
    before = _sha(f)
    out = srv.set_track_changes(f, enabled=True)
    assert out["was"] is True and out.get("unchanged") is True
    assert _sha(f) == before


def test_a_file_without_settings_gets_them(tmp_path):
    f = td.make(tmp_path / "bare.docx", td.run("Text."))
    src = Path(f)
    bare = tmp_path / "bare2.docx"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(bare, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/settings.xml":
                continue
            if item.filename == "[Content_Types].xml":
                data = data.replace(b'<Override PartName="/word/settings.xml" '
                                    b'ContentType="application/vnd.openxmlformats-'
                                    b'officedocument.wordprocessingml.settings+xml"/>', b"")
            if item.filename == "word/_rels/document.xml.rels":
                import re
                data = re.sub(rb'<Relationship [^>]*Target="settings.xml"[^>]*/>', b"", data)
            zout.writestr(item, data)
    assert "word/settings.xml" not in zipfile.ZipFile(bare).namelist()
    out = srv.set_track_changes(str(bare), enabled=True)
    assert out["track_changes"] is True
    assert "trackRevisions" in _settings_children(bare)
    td.healthy(bare)


def test_a_read_only_server_does_not_offer_it(tmp_path):
    ro = fh.start(Settings(read_only=True))
    tools = {t.name: t for t in ro.list_tools()}
    assert "set_track_changes" not in tools["word_read"].description
    assert "word_review" not in tools
    f = td.make(tmp_path / "ro.docx", td.run("Text."))
    out, err = _call(ro, "word_review", "set_track_changes", file_path=f, enabled=True)
    assert err and out["error"]["code"] in ("NOT_AVAILABLE", "NOT_FOUND")


def test_a_read_only_file_refuses_and_stays_as_it_was(h, tmp_path):
    f = td.make(tmp_path / "attr.docx", td.run("Text."))
    before = _sha(f)
    os.chmod(f, stat.S_IREAD)
    try:
        out, err = _call(h, "word_review", "set_track_changes", file_path=f, enabled=True)
        assert err and out["error"]["code"] == "PROTECTED", out
        assert _sha(f) == before
    finally:
        os.chmod(f, stat.S_IREAD | stat.S_IWRITE)


def test_a_document_protected_for_tracked_changes_refuses(h, tmp_path):
    f = td.make(tmp_path / "prot.docx", td.run("Text."))
    out, err = _call(h, "word_document", "set_document_protection", file_path=f,
                     protection="tracked_changes")
    assert not err, out
    before = _sha(f)
    out, err = _call(h, "word_review", "set_track_changes", file_path=f, enabled=False)
    assert err and out["error"]["code"] == "PROTECTED", out
    assert _sha(f) == before


def test_word_help_explains_it(h):
    payload, is_error, _ = h.call("word_help", {"op": "set_track_changes"})
    assert not is_error, payload
    assert payload["tool"] == "word_review" and payload["writes"] is True
    assert payload["example"]["args"]["enabled"] is True
    assert "closed" in payload["summary"] and "live_set_track_changes" in payload["detail"]
