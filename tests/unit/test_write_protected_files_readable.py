"""A password to modify or "read-only recommended" no longer blocks the routes
that only read a file.

Measured on a private desktop with files Word made (every route, both
kinds, .docx and .dotx): Word opens them with no dialog wherever the route
only reads. Saving one in place is different: Word opens a read-only-
recommended file read-only without asking, and the save then stops at its
Save As dialog, so com_refresh_fields and a merge's first file still refuse,
and a document Word opened read-only all the same (a protection the
pre-check cannot read, as in a Strict OOXML file) is refused before the
save. This test repeats the essentials in a real Word, on a private desktop,
so a dialog fails it instead of reaching anyone's screen. The
pre-check reads Strict and flat XML files too, so the backstop is exercised
with a file that carries the read-only attribute."""

from __future__ import annotations

import json
import sys
import textwrap
from pathlib import Path

import pytest

import hidden_word as hw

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
    # Password, AddToRecentFiles, WritePassword, ReadOnlyRecommended).
    import pythoncom, win32com.client
    pythoncom.CoInitialize()
    maker = hw.HiddenWord()
    for name, fmt, wpw, ror in (("ror.docx", 16, "", True), ("wpw.docx", 16, "pw123", False),
                                ("strict_ror.docx", 24, "", True)):
        doc = maker.app.Documents.Add()
        doc.Content.Text = "The hearing is on 15 October 2026."
        doc.SaveAs2(os.path.join(d, name), fmt, False, "", False, wpw, ror)
        doc.Close(0)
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
    calls = {}
    h = fh.start()
    def call(label, op, args):
        with hw.guard(d):
            p, err, _ = h.call("word_app", {"op": op, "args": args})
        calls[label] = {"is_error": err, "payload": p}
    for name in ("ror.docx", "wpw.docx"):
        f = os.path.join(d, name)
        call(name + " export_pdf", "com_export_pdf", {"file_path": f, "pdf_path": f + ".pdf"})
        calls[name + " export_pdf"]["pdf"] = os.path.exists(f + ".pdf")
        call(name + " validate", "com_validate_opens_clean", {"file_path": f, "timeout": 60})
    # A file Word opens read-only for a reason no pre-check reads (here the
    # read-only attribute) reaches the backstop, which refuses before any save.
    import stat
    maker2 = hw.HiddenWord()
    doc = maker2.app.Documents.Add()
    doc.Content.Text = "The hearing is on 15 October 2026."
    doc.SaveAs2(os.path.join(d, "attr_ro.docx"), 16)
    doc.Close(0)
    maker2.close()
    os.chmod(os.path.join(d, "attr_ro.docx"), stat.S_IREAD)
    before = {n: sha(os.path.join(d, n)) for n in ("ror.docx", "strict_ror.docx", "attr_ro.docx")}
    call("ror.docx refresh_fields", "com_refresh_fields", {"file_path": os.path.join(d, "ror.docx")})
    call("strict_ror.docx refresh_fields", "com_refresh_fields",
         {"file_path": os.path.join(d, "strict_ror.docx")})
    call("attr_ro.docx refresh_fields", "com_refresh_fields",
         {"file_path": os.path.join(d, "attr_ro.docx")})
    unchanged = {n: sha(os.path.join(d, n)) == before[n] for n in before}
    os.chmod(os.path.join(d, "attr_ro.docx"), stat.S_IREAD | stat.S_IWRITE)
    stop.set()
    end = time.monotonic() + 20
    alive = lambda: [q for q, c in started.items() if c and bridge._creation_time(q) == c]
    while alive() and time.monotonic() < end:
        time.sleep(0.25)
    left = alive()
    for q in left:
        bridge._end_owned_word_at_exit({q: started[q]})
    json.dump({"calls": calls, "dialogs": dialogs, "unchanged": unchanged, "word_left": left},
              open(out, "w"), default=str)
""")


@pytest.mark.hidden_word
@pytest.mark.timeout(300)
@pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")
def test_write_protected_files_read_without_a_dialog_and_never_reach_save_as(tmp_path):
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
    calls = res["calls"]
    assert res["dialogs"] == [], res["dialogs"]
    for name in ("ror.docx", "wpw.docx"):
        exp = calls[f"{name} export_pdf"]
        assert not exp["is_error"] and exp["pdf"], exp
        val = calls[f"{name} validate"]
        assert not val["is_error"] and val["payload"]["opens_clean"] is True, val
    refused = calls["ror.docx refresh_fields"]
    assert refused["is_error"] and refused["payload"]["error"]["code"] == "UNSUPPORTED_CONTENT"
    assert "read-only recommended" in refused["payload"]["error"]["message"]
    strict = calls["strict_ror.docx refresh_fields"]
    # the pre-check reads a Strict file's protection too, so
    # it is refused before Word starts.
    assert strict["is_error"] and "read-only recommended" in \
        strict["payload"]["error"]["message"], strict
    attr = calls["attr_ro.docx refresh_fields"]
    # Windows' Read-only attribute: refused before Word starts (Word works on
    # a copy, which could not replace the file), with the file tier's reason.
    assert attr["is_error"] and attr["payload"]["error"]["code"] == "PROTECTED", attr
    assert "attr_ro.docx is read-only in Windows" in attr["payload"]["error"]["message"], attr
    assert res["unchanged"] == {"ror.docx": True, "strict_ror.docx": True,
                                "attr_ro.docx": True}, res["unchanged"]
    assert res["word_left"] == [], res
