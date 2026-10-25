"""Every route that has the server's hidden Word write a file the user named
holds that file's write lock for the whole operation, backs an existing
file up first, and keeps what belongs to the file rather than to its bytes:
the Mark of the Web, an explicit ACL and the creation time.

The defects: com_refresh_fields opened the document in Word and saved it in
place without the write lock the file-tier edits take, so an edit by
another server that read the file before Word opened it and saved after
Word did wiped out the refresh while both calls answered ok; and Word's own
save gave the document new file metadata. The merge, compare, combine and
encrypted-copy routes overwrote an existing output with no backup and with
the folder's ACL, and the encrypted-copy route deleted an existing output
when Word failed to encrypt.

Everything that starts Word runs in a child process on a private desktop
(tests/unit/private_desktop.py), so a dialog fails the test instead of
reaching anyone's screen.
"""

from __future__ import annotations

import json
import sys
import textwrap
from pathlib import Path

import pytest

import hidden_word as hw

CHILD = textwrap.dedent(r"""
    import hashlib, json, os, subprocess, sys, threading, time, zipfile, re
    tree, d, out = sys.argv[1:4]
    sys.path[:0] = [os.path.join(tree, "src"), os.path.join(tree, "tests"),
                    os.path.join(tree, "tests", "unit")]
    import conftest  # the Community policy, as the suite installs it
    import family_harness as fh, hidden_word as hw, private_desktop as pd
    import file_identity as fid
    from word_mcp import server as srv
    from word_mcp.com import bridge
    from word_mcp.core import safesave

    started = {}
    real_token = bridge._acquisition_token
    def rec(b, a):
        c = real_token(b, a)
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
    h = fh.start()
    res = {}

    def call(op, args):
        with hw.guard(d):
            p, err, _ = h.call("word_app", {"op": op, "args": args})
        return {"is_error": err, "payload": p}

    def text(p):
        with zipfile.ZipFile(p) as z:
            x = z.read("word/document.xml").decode("utf8")
        return "".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", x))

    def make(name, words, field=True):
        p = os.path.join(d, name)
        srv.create_document(p)
        srv.insert_paragraphs(p, [{"text": w} for w in words], backup=False)
        if field:
            srv.insert_field(p, "SEQ Exhibit \\* Arabic", {"search": {"text": words[0]}},
                             placeholder="99", backup=False)
        return p

    def prev_slot(p):
        slot = safesave.slot_dir(p) / "prev.docx"
        return slot.read_bytes() if slot.exists() else None

    B_HOLD = os.path.join(d, "b_hold.py")
    B_EDIT = os.path.join(d, "b_edit.py")
    flags = os.path.join(d, "flags")
    os.makedirs(flags, exist_ok=True)

    # a file-tier writer holds the lock, having read the file; the
    # refresh starts meanwhile. It must wait, and both changes must land.
    s1 = make("s1.docx", ["Exhibit", "Base."])
    rf, go = os.path.join(flags, "s1_read"), os.path.join(flags, "s1_go")
    b = subprocess.Popen([sys.executable, "-X", "utf8", B_HOLD, tree, s1, rf, go],
                         stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                         text=True)
    end = time.monotonic() + 60
    while not os.path.exists(rf) and time.monotonic() < end:
        time.sleep(0.05)
    a_out = {}
    def run_a():
        a_out["r"] = call("com_refresh_fields", {"file_path": s1})
        a_out["t"] = time.monotonic()
    ta = threading.Thread(target=run_a)
    ta.start()
    end = time.monotonic() + 7
    while ta.is_alive() and time.monotonic() < end:
        time.sleep(0.05)
    go_t = time.monotonic()
    open(go, "w").close()
    ta.join(240)
    bo, be = b.communicate(timeout=120)
    res["s1"] = {"a": a_out.get("r"), "a_waited_for_b": a_out.get("t", 0) > go_t,
                 "b_out": bo[-300:], "b_err": be[-1500:], "text": text(s1)}

    # a file-tier edit arrives while Word has the file open for the
    # refresh. It must wait for the refresh and then apply on top.
    s2 = make("s2.docx", ["Exhibit", "Base."])
    has_it, b_started = os.path.join(flags, "s2_has"), os.path.join(flags, "s2_bstart")
    real_update = bridge._update_every_story
    first = {"done": False}
    def hooked(doc):
        if not first["done"]:
            first["done"] = True
            open(has_it, "w").close()
            end2 = time.monotonic() + 30
            while not os.path.exists(b_started) and time.monotonic() < end2:
                time.sleep(0.05)
            time.sleep(2.0)  # B is now trying to edit
        return real_update(doc)
    bridge._update_every_story = hooked
    a2 = {}
    tb = threading.Thread(target=lambda: a2.setdefault("r", call("com_refresh_fields", {"file_path": s2})))
    tb.start()
    end = time.monotonic() + 120
    while not os.path.exists(has_it) and time.monotonic() < end:
        time.sleep(0.05)
    b2 = subprocess.run([sys.executable, "-X", "utf8", B_EDIT, tree, s2, b_started],
                        stdin=subprocess.DEVNULL, capture_output=True, text=True, timeout=180)
    tb.join(240)
    bridge._update_every_story = real_update
    try:
        b2_res = json.loads(b2.stdout.strip().splitlines()[-1])
    except Exception:
        b2_res = {"raw": b2.stdout[-500:], "err": b2.stderr[-1500:]}
    res["s2"] = {"a": a2.get("r"), "b": b2_res, "text": text(s2)}

    # the refresh keeps the document's Mark of the Web, explicit ACL,
    # creation time and other streams, and backs it up first.
    s3 = make("s3.docx", ["Exhibit", "Base."])
    before3 = fid.mark(s3)
    bytes3 = open(s3, "rb").read()
    r3 = call("com_refresh_fields", {"file_path": s3})
    res["s3"] = {"r": r3, "identity_kept": fid.snapshot(s3) == before3,
                 "after": {k: str(v) for k, v in fid.snapshot(s3).items()},
                 "before": {k: str(v) for k, v in before3.items()},
                 "backed_up": prev_slot(s3) == bytes3, "text": text(s3)}

    # S4-S8: outputs written over an existing file the user owns.
    a = make("a.docx", ["Alpha text one.", "Alpha text two."], field=False)
    bdoc = make("b.docx", ["Alpha text one.", "Beta text two."], field=False)
    def over(label, name, op, args, check):
        target = os.path.join(d, name)
        if name.endswith(".pdf"):
            with open(target, "wb") as fh_:
                fh_.write(b"%PDF-1.4 old")
        else:
            make(name, ["Old output."], field=False)
        before = fid.mark(target)
        old = open(target, "rb").read()
        r = call(op, args(target))
        after = fid.snapshot(target)
        res[label] = {"r": r, "identity_kept": after == before,
                      "after": {k: str(v) for k, v in after.items()},
                      "before": {k: str(v) for k, v in before.items()},
                      "backed_up": None if name.endswith(".pdf") else prev_slot(target) == old,
                      "content_ok": check(target)}
    over("s4_merge", "out_merge.docx", "com_multi_document",
         lambda t: {"action": "merge", "files": [a, bdoc], "output_path": t},
         lambda t: "Beta text two." in text(t))
    over("s5_compare", "out_compare.docx", "com_multi_document",
         lambda t: {"action": "compare", "files": [a, bdoc], "output_path": t},
         lambda t: "Old output." not in text(t))
    over("s6_combine", "out_combine.docx", "com_multi_document",
         lambda t: {"action": "combine", "files": [a, bdoc], "output_path": t},
         lambda t: "Old output." not in text(t))
    over("s7_password", "out_locked.docx", "com_save_document",
         lambda t: {"file_path": a, "password": "pw-test", "output_path": t},
         lambda t: open(t, "rb").read(4) == bytes.fromhex("d0cf11e0"))
    over("s8_pdf", "out.pdf", "com_export_pdf",
         lambda t: {"file_path": a, "pdf_path": t, "overwrite": True},
         lambda t: open(t, "rb").read(5) == b"%PDF-" and os.path.getsize(t) > 200)

    stop.set()
    end = time.monotonic() + 20
    alive = lambda: [q for q, c in started.items() if c and bridge._creation_time(q) == c]
    while alive() and time.monotonic() < end:
        time.sleep(0.25)
    left = alive()
    for q in left:
        bridge._end_owned_word_at_exit({q: started[q]})
    res["dialogs"] = dialogs
    res["word_left"] = left
    json.dump(res, open(out, "w"), default=str, indent=1)
""")


#: Another server that has read the document under its write lock and saves
#: only when told to.
B_HOLD = """
import os, sys, time
tree, path, read_flag, go_flag = sys.argv[1:5]
sys.path[:0] = [os.path.join(tree, "src"), os.path.join(tree, "tests"),
                os.path.join(tree, "tests", "unit")]
import conftest
from word_mcp.core import safesave
from word_mcp.core.package import DocxPackage
from word_mcp.ops import text as tx
with safesave.write_lock(path):
    pkg = DocxPackage(path)
    open(read_flag, "w").close()
    end = time.monotonic() + 90
    while not os.path.exists(go_flag) and time.monotonic() < end:
        time.sleep(0.05)
    tx.insert_paragraphs(pkg, [{"text": "From B."}], at_end=True)
    pkg.save(do_backup=False)
print("B-SAVED", flush=True)
"""

#: Another server making an ordinary file-tier edit.
B_EDIT = """
import json, os, sys
tree, path, started_flag = sys.argv[1:4]
sys.path[:0] = [os.path.join(tree, "src"), os.path.join(tree, "tests"),
                os.path.join(tree, "tests", "unit")]
import conftest
import family_harness as fh
h = fh.start()
open(started_flag, "w").close()  # the edit starts now
p, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "args": {
    "file_path": path, "backup": False, "paragraphs": [{"text": "During Word."}]}})
print(json.dumps({"is_error": err, "payload": p}, default=str), flush=True)
"""


@pytest.fixture(scope="module")
def outcome(tmp_path_factory):
    import private_desktop as pd

    if not hw.word_available():
        pytest.skip("needs Word installed")
    if not pd.available():
        pytest.skip("needs a Windows desktop of its own")
    d = tmp_path_factory.mktemp("comwrites")
    child, out = d / "child.py", d / "out.json"
    child.write_text(CHILD, encoding="utf-8")
    (d / "b_hold.py").write_text(B_HOLD, encoding="utf-8")
    (d / "b_edit.py").write_text(B_EDIT, encoding="utf-8")
    tree = str(Path(__file__).resolve().parents[2])
    code, timed_out = pd.run([sys.executable, "-X", "utf8", str(child), tree, str(d), str(out)],
                             str(d / "child.log"), timeout=900)
    assert out.exists(), (code, timed_out, (d / "child.log").read_text("utf-8", "replace")[-4000:])
    return json.loads(out.read_text(encoding="utf-8"))


pytestmark = [pytest.mark.hidden_word, pytest.mark.timeout(960)]


def test_no_dialog_and_no_word_left(outcome):
    assert outcome["dialogs"] == [], outcome["dialogs"]
    assert outcome["word_left"] == [], outcome["word_left"]


def test_a_refresh_waits_for_a_writer_holding_the_lock_and_both_changes_land(outcome):
    s1 = outcome["s1"]
    assert s1["a"] and not s1["a"]["is_error"], s1
    assert s1["a_waited_for_b"], "the refresh ran while another writer held the lock"
    assert "From B." in s1["text"], s1
    assert "Exhibit 1" in s1["text"] and "99" not in s1["text"], s1["text"]


def test_an_edit_during_the_refresh_waits_and_applies_on_top(outcome):
    """The other server's edit waits for the refresh and lands as a file
    edit. It must not reach into this server's hidden Word: before the
    lock it attached there as a live edit (and reset that Word's alerts)."""
    s2 = outcome["s2"]
    assert s2["a"] and not s2["a"]["is_error"], s2
    assert not s2["b"].get("is_error", True), s2["b"]
    assert not s2["b"]["payload"].get("live"), "the edit went into the hidden Word"
    assert s2["b"]["payload"].get("saved"), s2["b"]
    assert "During Word." in s2["text"], s2
    assert "Exhibit 1" in s2["text"] and "99" not in s2["text"], s2["text"]


def test_a_refresh_keeps_the_file_identity_and_backs_up_first(outcome):
    s3 = outcome["s3"]
    assert not s3["r"]["is_error"], s3["r"]
    assert s3["identity_kept"], (s3["before"], s3["after"])
    assert s3["backed_up"], "no backup of the document as it was"
    assert "Exhibit 1" in s3["text"], s3["text"]


@pytest.mark.parametrize("label", ["s4_merge", "s5_compare", "s6_combine", "s7_password", "s8_pdf"])
def test_an_output_over_an_existing_file_keeps_its_identity_and_a_backup(outcome, label):
    o = outcome[label]
    assert not o["r"]["is_error"], o["r"]
    assert o["content_ok"], o
    assert o["identity_kept"], (o["before"], o["after"])
    if o["backed_up"] is not None:
        assert o["backed_up"], "the existing output was replaced with no backup"
