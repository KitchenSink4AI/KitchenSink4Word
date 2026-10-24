"""The hidden-Word routes keep a document's relative links as they are.

Word's Save As writes every relative hyperlink as an absolute file:/// path,
even into the same folder, while a document saved in place keeps them as
stored (measured). The field refresh and the encrypted copy had Word save
the document AS a private copy, so "Source.docx" came back as
"file:///C:/.../Source.docx": the links still opened on this computer but
broke once the folder moved or was shared. Word now works on a byte copy
beside the file and saves that copy in place.

Each route runs on a document with relative hyperlinks (same folder,
subfolder, parent), a linked picture, an INCLUDETEXT field naming a file
beside it and an attached template, all in one folder; its output must
carry the very same relationship targets and field codes. Word's own Save
in place is the control. Two outputs written into ANOTHER folder (the
merge and the encrypted copy) must keep each relative link pointing at the
same file. Everything that starts Word runs in a child process on a private
desktop (tests/unit/private_desktop.py).
"""

from __future__ import annotations

import json
import os
import sys
import textwrap
from pathlib import Path

import pytest

import hidden_word as hw

CHILD = textwrap.dedent(r"""
    import html, json, os, re, shutil, struct, sys, threading, time, zipfile, zlib
    tree, d, out = sys.argv[1:4]
    sys.path[:0] = [os.path.join(tree, "src"), os.path.join(tree, "tests"),
                    os.path.join(tree, "tests", "unit")]
    import conftest  # the Community policy, as the suite installs it
    import family_harness as fh, hidden_word as hw, private_desktop as pd
    from word_mcp import server as srv
    from word_mcp.com import bridge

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

    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    base = os.path.join(d, "folder")
    links = os.path.join(base, "links")
    other = os.path.join(base, "other")
    for p in (os.path.join(links, "sub"), other):
        os.makedirs(p, exist_ok=True)
    srv.create_document(os.path.join(links, "Source.docx"))
    srv.insert_paragraphs(os.path.join(links, "Source.docx"), [{"text": "Included."}], backup=False)
    srv.create_document(os.path.join(links, "sub", "Source2.docx"))
    srv.create_document(os.path.join(base, "Up.docx"))

    def png():
        def chunk(t, data):
            return (struct.pack(">I", len(data)) + t + data
                    + struct.pack(">I", zlib.crc32(t + data) & 0xFFFFFFFF))
        return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
                + chunk(b"IDAT", zlib.compress(b"\x00\xff\x00\x00")) + chunk(b"IEND", b""))
    with open(os.path.join(links, "pic.png"), "wb") as f:
        f.write(png())

    LINKS = (
        '<w:p><w:hyperlink r:id="rIdKsL1" w:history="1"><w:r><w:t>Same folder</w:t></w:r></w:hyperlink></w:p>'
        '<w:p><w:hyperlink r:id="rIdKsL2" w:history="1"><w:r><w:t>Subfolder</w:t></w:r></w:hyperlink></w:p>'
        '<w:p><w:hyperlink r:id="rIdKsL3" w:history="1"><w:r><w:t>Parent</w:t></w:r></w:hyperlink></w:p>'
        '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/'
        'wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="91440" cy="91440"/>'
        '<wp:docPr id="901" name="Linked 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/'
        'drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr>'
        '<pic:cNvPr id="901" name="pic.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>'
        '<a:blip r:link="rIdKsP1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm>'
        '<a:off x="0" y="0"/><a:ext cx="91440" cy="91440"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
        '</a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')
    INCLUDE = (
        '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">'
        ' INCLUDETEXT "Source.docx" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:t>Included before.</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
    TEMPLATE = "file:///" + os.path.join(links, "Template.dotx")

    def add_rels(parts, part, rels):
        folder, name = part.rsplit("/", 1)
        rels_name = f"{folder}/_rels/{name}.rels"
        x = parts.get(rels_name, (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns='
            b'"http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')).decode()
        add = "".join(f'<Relationship Id="{i}" Type="{R}/{t}" Target="{tg}" TargetMode="External"/>'
                      for i, t, tg in rels)
        parts[rels_name] = x.replace("</Relationships>", add + "</Relationships>").encode()

    def make(name, words, include=True, folder=links):
        p = os.path.join(folder, name)
        srv.create_document(p)
        srv.insert_paragraphs(p, [{"text": w} for w in words], backup=False)
        with zipfile.ZipFile(p) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        x = parts["word/document.xml"].decode()
        i = x.rindex("<w:sectPr")
        parts["word/document.xml"] = (x[:i] + LINKS + (INCLUDE if include else "") + x[i:]).encode()
        add_rels(parts, "word/document.xml", [("rIdKsL1", "hyperlink", "Source.docx"),
                                              ("rIdKsL2", "hyperlink", "sub/Source2.docx"),
                                              ("rIdKsL3", "hyperlink", "../Up.docx"),
                                              ("rIdKsP1", "image", "pic.png")])
        s = parts["word/settings.xml"].decode()
        m = re.search(r"<w:(defaultTabStop|characterSpacingControl|compat)\b", s)
        s = s[:m.start()] + '<w:attachedTemplate r:id="rIdKsT1"/>' + s[m.start():]
        head = s[:s.index(">", s.index("<w:settings"))]
        if "xmlns:r=" not in head:
            s = s.replace("<w:settings ", f'<w:settings xmlns:r="{R}" ', 1)
        parts["word/settings.xml"] = s.encode()
        add_rels(parts, "word/settings.xml", [("rIdKsT1", "attachedTemplate", TEMPLATE)])
        tmp = p + ".tmp"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for n, b in parts.items():
                z.writestr(n, b)
        os.replace(tmp, p)
        return p

    def targets(p):
        found = []
        with zipfile.ZipFile(p) as z:
            for n in z.namelist():
                if n.endswith(".rels"):
                    for rel in re.findall(r"<Relationship\b[^>]*>", z.read(n).decode("utf8", "replace")):
                        if 'TargetMode="External"' in rel:
                            t = re.search(r'Type="([^"]*)"', rel).group(1).rsplit("/", 1)[-1]
                            found.append([t, html.unescape(re.search(r'Target="([^"]*)"', rel).group(1))])
        return sorted(found)

    def codes(p):
        with zipfile.ZipFile(p) as z:
            x = z.read("word/document.xml").decode("utf8")
        found = re.findall(r"<w:instrText[^>]*>([^<]*)</w:instrText>", x)
        return sorted(html.unescape(c) for c in found if "INCLUDE" in c)

    def in_word(fn):
        # The server's own hidden Word, on a worker thread as its jobs run.
        box = {}
        def run():
            try:
                with bridge._word() as app:
                    box["r"] = fn(app)
            except Exception as exc:
                box["r"] = {"error": repr(exc)[:300]}
        t = threading.Thread(target=run)
        t.start()
        t.join(180)
        return box.get("r", {"error": "no answer in 180 s"})

    def read_in_word(p, password=None):
        def fn(app):
            doc = app.Documents.Open(p, False, True, False, password or "ks4-no-pw", "", False, "", "", 0)
            try:
                return {"hyperlinks": [str(doc.Hyperlinks(i).Address)
                                       for i in range(1, doc.Hyperlinks.Count + 1)],
                        "encrypted": bool(open(p, "rb").read(4) == bytes.fromhex("d0cf11e0"))}
            finally:
                doc.Close(0)
        return in_word(fn)

    def save_in_place(p):
        def fn(app):
            doc = app.Documents.Open(p, False, False, False, "ks4-no-pw", "", False, "", "", 0)
            try:
                doc.Saved = False
                doc.Save()
            finally:
                doc.Close(0)
            return {"saved": True}
        return in_word(fn)

    h = fh.start()
    def call(op, args):
        with hw.guard(d):
            p, err, _ = h.call("word_app", {"op": op, "args": args})
        return {"is_error": err, "payload": p}

    res = {"links": links, "other": other}
    proto = make("proto.docx", ["Alpha text one.", "Alpha text two."])
    proto_plain = make("proto_plain.docx", ["Alpha text one."], include=False)
    rev = make("rev.docx", ["Alpha text one.", "Beta text two."])
    res["proto"] = {"targets": targets(proto), "codes": codes(proto)}
    res["proto_plain"] = {"targets": targets(proto_plain)}
    res["proto_word"] = read_in_word(proto)

    def copy(name, src=proto):
        p = os.path.join(links, name)
        shutil.copyfile(src, p)
        return p

    # The control: Word's own Save in place.
    c = copy("control.docx")
    res["control"] = {"r": save_in_place(c), "targets": targets(c), "codes": codes(c)}
    # The field refresh (no INCLUDETEXT: updating one makes Word ask first).
    r = copy("refresh.docx", proto_plain)
    res["refresh"] = {"r": call("com_refresh_fields", {"file_path": r}), "targets": targets(r)}
    # Merge, compare and combine into the same folder.
    for label, action, files in (("merge", "merge", [copy("m1.docx"), copy("m2.docx")]),
                                 ("compare", "compare", [copy("k1.docx"), rev]),
                                 ("combine", "combine", [copy("b1.docx"), rev])):
        o = os.path.join(links, f"out_{label}.docx")
        res[label] = {"r": call("com_multi_document", {"action": action, "files": files,
                                                       "output_path": o})}
        if os.path.exists(o):
            res[label].update(targets=targets(o), codes=codes(o))
    # The encrypted copy, same folder.
    o = os.path.join(links, "out_locked.docx")
    res["password"] = {"r": call("com_save_document", {"file_path": copy("p1.docx"),
                                                       "password": "pw-test", "output_path": o})}
    if os.path.exists(o):
        res["password"]["word"] = read_in_word(o, "pw-test")
    # Into ANOTHER folder: each relative link must still name the same file.
    o = os.path.join(other, "out_locked.docx")
    res["password_other"] = {"r": call("com_save_document", {"file_path": copy("p2.docx"),
                                                             "password": "pw-test", "output_path": o})}
    if os.path.exists(o):
        res["password_other"]["word"] = read_in_word(o, "pw-test")
    # A read-only-recommended source: Word opens it read-only, so its copy
    # takes Save As (links absolute), and it must still be encrypted, with
    # no dialog.
    ror = copy("ror.docx")
    with zipfile.ZipFile(ror) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    st = parts["word/settings.xml"].decode()
    head_end = st.index(">", st.index("<w:settings")) + 1
    parts["word/settings.xml"] = (st[:head_end] + '<w:writeProtection w:recommended="1"/>'
                                  + st[head_end:]).encode()
    with zipfile.ZipFile(ror + ".tmp", "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in parts.items():
            z.writestr(n, b)
    os.replace(ror + ".tmp", ror)
    o = os.path.join(links, "out_ror_locked.docx")
    res["password_ror"] = {"r": call("com_save_document", {"file_path": ror, "password": "pw-test",
                                                           "output_path": o})}
    res["password_ror"]["encrypted"] = bool(os.path.exists(o) and open(o, "rb").read(4)
                                            == bytes.fromhex("d0cf11e0"))
    o = os.path.join(other, "out_merge.docx")
    res["merge_other"] = {"r": call("com_multi_document", {
        "action": "merge", "files": [copy("mx1.docx"), copy("mx2.docx")], "output_path": o})}
    if os.path.exists(o):
        res["merge_other"]["targets"] = targets(o)
    res["leftovers"] = sorted(n for n in os.listdir(links) + os.listdir(other)
                              if n.startswith((".ks4w", "~$")) and n != ".ks4w-backups")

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


@pytest.fixture(scope="module")
def outcome(tmp_path_factory):
    import private_desktop as pd

    if not hw.word_available():
        pytest.skip("needs Word installed")
    if not pd.available():
        pytest.skip("needs a Windows desktop of its own")
    d = tmp_path_factory.mktemp("relinks")
    child, out = d / "child.py", d / "out.json"
    child.write_text(CHILD, encoding="utf-8")
    tree = str(Path(__file__).resolve().parents[2])
    code, timed_out = pd.run([sys.executable, "-X", "utf8", str(child), tree, str(d), str(out)],
                             str(d / "child.log"), timeout=900)
    assert out.exists(), (code, timed_out, (d / "child.log").read_text("utf-8", "replace")[-4000:])
    return json.loads(out.read_text(encoding="utf-8"))


pytestmark = [pytest.mark.hidden_word, pytest.mark.timeout(960)]


def _ok(entry):
    assert entry["r"] and not entry["r"]["is_error"], entry["r"]


def _same_file(from_dir, target, base_dir, original):
    return (os.path.normcase(os.path.normpath(os.path.join(from_dir, target)))
            == os.path.normcase(os.path.normpath(os.path.join(base_dir, original))))


def test_no_dialog_no_word_and_no_working_copy_left(outcome):
    assert outcome["dialogs"] == [], outcome["dialogs"]
    assert outcome["word_left"] == [], outcome["word_left"]
    assert outcome["leftovers"] == [], outcome["leftovers"]


def test_words_own_save_in_place_keeps_every_link(outcome):
    """The control: what a document saved in place carries."""
    c = outcome["control"]
    assert c["r"] == {"saved": True}, c["r"]
    assert c["targets"] == outcome["proto"]["targets"]
    assert c["codes"] == outcome["proto"]["codes"]


def test_a_field_refresh_keeps_every_link(outcome):
    r = outcome["refresh"]
    _ok(r)
    assert r["targets"] == outcome["proto_plain"]["targets"], (
        "the refresh rewrote relative links", r["targets"])


@pytest.mark.parametrize("label", ["merge", "compare", "combine"])
def test_an_output_in_the_same_folder_keeps_every_link(outcome, label):
    o = outcome[label]
    _ok(o)
    # The same targets; a merge carries both files' links, and Word keeps
    # one relationship for two pictures linked to the same file.
    assert {tuple(t) for t in o["targets"]} == {tuple(t) for t in outcome["proto"]["targets"]}, (
        label, o["targets"])
    assert set(o["codes"]) == set(outcome["proto"]["codes"]), o["codes"]


def test_an_encrypted_copy_in_the_same_folder_keeps_every_link(outcome):
    o = outcome["password"]
    _ok(o)
    assert o["word"].get("encrypted") is True, o["word"]
    assert o["word"]["hyperlinks"] == outcome["proto_word"]["hyperlinks"], (
        "the encrypted copy rewrote relative links", o["word"])


def test_an_encrypted_copy_in_another_folder_points_at_the_same_files(outcome):
    o = outcome["password_other"]
    _ok(o)
    assert o["word"].get("encrypted") is True, o["word"]
    got = o["word"]["hyperlinks"]
    want = outcome["proto_word"]["hyperlinks"]
    assert len(got) == len(want), got
    for g, w in zip(got, want):
        assert _same_file(outcome["other"], g, outcome["links"], w), (g, w)
        assert not g.lower().startswith(("file:", "c:")), ("made absolute", g)


def test_a_merge_into_another_folder_points_at_the_same_files(outcome):
    o = outcome["merge_other"]
    _ok(o)
    proto = {t for k, t in outcome["proto"]["targets"] if k in ("hyperlink", "image")}
    got = {t for k, t in o["targets"] if k in ("hyperlink", "image")}
    assert len(got) == len(proto), got
    for t in got:
        assert any(_same_file(outcome["other"], t, outcome["links"], p) for p in proto), t


def test_an_encrypted_copy_of_a_read_only_recommended_file_still_works(outcome):
    """Word opens such a file read-only, where only Save As writes: the
    encrypted copy takes that route instead of stopping at a dialog."""
    o = outcome["password_ror"]
    _ok(o)
    assert o["encrypted"] is True, o
