"""The hidden Word the server starts must not run a document's macros.

A DispatchEx Word runs with AutomationSecurity = msoAutomationSecurityLow by
default, under which Word runs a document's AutoOpen / Document_Open macros
without asking, and the server opens whatever file it is handed. _word() now
sets AutomationSecurity = msoAutomationSecurityForceDisable (3) before any
open, so all macros in programmatically opened documents are disabled.

The first test proves the control is set on the instance the server starts.
The second proves the behaviour with a real macro-enabled document when this
machine's Trust Center allows writing a VBA project (it is skipped, not
failed, when it does not: the control is still proven by the first test).
Both run in a child on a private desktop."""

from __future__ import annotations

import json
import sys
import textwrap
from pathlib import Path

import pytest

import hidden_word as hw

CHILD = textwrap.dedent(r"""
    import json, os, sys, threading, time
    tree, d, out = sys.argv[1:4]
    sys.path[:0] = [os.path.join(tree, "src"), os.path.join(tree, "tests"),
                    os.path.join(tree, "tests", "unit")]
    import conftest  # the Community policy, as the suite installs it
    import family_harness as fh, hidden_word as hw, private_desktop as pd
    from word_mcp.com import bridge
    res = {}
    # 1. the control: the instance the server starts force-disables macros
    with bridge._word() as app:
        res["automation_security"] = int(app.AutomationSecurity)
    # 2. behaviour: a macro-enabled doc whose Document_Open writes a sentinel.
    sentinel = os.path.join(d, "MACRO_RAN.txt")
    docm = os.path.join(d, "macro.docm")
    res["sentinel_before"] = os.path.exists(sentinel)
    import pythoncom, win32com.client
    maker = hw.HiddenWord()
    vbom_ok = True
    try:
        doc = maker.app.Documents.Add()
        doc.Content.Text = "A macro-enabled document."
        doc.SaveAs2(docm, 13)  # wdFormatXMLDocumentMacroEnabled
        try:
            comp = doc.VBProject.VBComponents("ThisDocument")
            code = ('Private Sub Document_Open()\n'
                    '  Dim f As Integer\n  f = FreeFile\n'
                    '  Open "%s" For Output As #f\n  Print #f, "ran"\n  Close #f\n'
                    'End Sub') % sentinel.replace("\\", "\\\\")
            comp.CodeModule.AddFromString(code)
            doc.Save()
        except Exception as exc:
            vbom_ok = False
            res["vbom_error"] = str(exc)
        doc.Close(0)
    finally:
        maker.close()
    res["vbom_ok"] = vbom_ok
    started = {}
    real = bridge._acquisition_token
    def rec(b, a):
        c = real(b, a)
        for pid in (c or {}):
            started[pid] = bridge._creation_time(pid)
        return c
    bridge._acquisition_token = rec
    dialogs, stop = [], threading.Event()
    def watch():
        while not stop.is_set():
            for r in pd.windows():
                if r["visible"] and r["class"] in ("NUIDialog", "#32770", "bosa_sdm_msword"):
                    if [r["class"], r["title"]] not in dialogs:
                        dialogs.append([r["class"], r["title"]])
            time.sleep(0.1)
    threading.Thread(target=watch, daemon=True).start()
    if vbom_ok:
        with hw.guard(d):
            p, err, _ = fh.start().call("word_app", {"op": "com_export_pdf",
                                                     "args": {"file_path": docm,
                                                              "pdf_path": docm + ".pdf"}})
        time.sleep(1.0)  # a macro that was going to run would have by now
        res["export_error"] = err
        res["sentinel_after"] = os.path.exists(sentinel)
    stop.set()
    end = time.monotonic() + 20
    alive = lambda: [q for q, c in started.items() if c and bridge._creation_time(q) == c]
    while alive() and time.monotonic() < end:
        time.sleep(0.25)
    for q in alive():
        bridge._end_owned_word_at_exit({q: started[q]})
    res["dialogs"] = dialogs
    json.dump(res, open(out, "w"), default=str)
""")


@pytest.mark.hidden_word
@pytest.mark.timeout(240)
@pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")
def test_the_hidden_word_force_disables_macros_and_auto_open_does_not_run(tmp_path):
    import private_desktop as pd

    if not pd.available():
        pytest.skip("needs a Windows desktop of its own")
    child, out = tmp_path / "child.py", tmp_path / "out.json"
    child.write_text(CHILD, encoding="utf-8")
    tree = str(Path(__file__).resolve().parents[2])
    code, timed_out = pd.run([sys.executable, "-X", "utf8", str(child), tree, str(tmp_path),
                              str(out)], str(tmp_path / "child.log"), timeout=220)
    assert out.exists(), (code, timed_out,
                          (tmp_path / "child.log").read_text("utf-8", "replace")[-3000:])
    res = json.loads(out.read_text(encoding="utf-8"))
    # The control is always proven: the instance force-disables macros (3).
    assert res["automation_security"] == 3, res
    assert res["dialogs"] == [], res
    if not res.get("vbom_ok"):
        pytest.skip(f"Trust Center blocks writing a VBA project here; control proven by the "
                    f"AutomationSecurity assertion ({res.get('vbom_error')})")
    # With a real macro: it did not run and no macro dialog appeared.
    assert res["sentinel_before"] is False
    assert res["sentinel_after"] is False, res
    assert res["export_error"] is False, res
