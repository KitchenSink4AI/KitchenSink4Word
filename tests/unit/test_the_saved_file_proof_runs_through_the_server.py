"""An edit on a document open in Word is proven against its saved file through the server itself.

Word changes some files when it opens them: it drops custom XML markup, so the paragraphs inside it gain
numbers, and it brings in an imported part (altChunk) as paragraphs of its own. On such a document, saved
and unchanged in Word, Word's paragraph N is not the file's paragraph N. An edit addressed by number, or by
a text selector resolved on the saved file, must then refuse with nothing changed (STALE_ANCHOR) or change
the file's paragraph; it must never change Word's paragraph N and answer ok.

The proof (com/live_ops.py, _saved_file_guard) reads the saved file's path from the live session. The tests
of the live tool bodies hand them a session that carries a path, but the server's own session class carried
none, so through the server the proof never ran and the edit landed on Word's paragraph N. These tests call
the server's tools (the in-process client of family_harness), so the server's own live session is the one
used, on documents Word itself made and saved, with the markup or the imported part then added to the saved
file the way other programs write them. Every edit by position is covered: set_paragraph_text (by number and
by search), set_paragraph_format, insert_paragraphs, delete_paragraphs, format_text, and apply_edits'
set_text and set_style. On the document Word does not change, and before the changed part, each one still
goes ahead on the right paragraph.

Every document is made up and built in a private hidden Word of this test's own (hidden_word.HiddenWord);
the server's lookups are confined to each test's folder (hidden_word.guard), so nothing touches a user's
Word."""

from __future__ import annotations

import copy
import os
import re
import shutil
import zipfile

import pytest
from lxml import etree

import family_harness as fh
from word_mcp.com import callargs
import hidden_word as hw
from word_mcp.core.package import DocxPackage
from word_mcp.ops import read

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(not hw.word_available(), reason="needs Word installed"),
              pytest.mark.timeout(600)]

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
AFCHUNK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk"
WD_TITLE, WD_NORMAL, WD_ALERTS_NONE, WD_CENTER = -63, -1, 0, 1

LINES = ["Made-up bakery order", "Intro line for the made-up order.", "Order line about made-up loaves.",
         "Middle line about made-up rolls.", "Closing line for the made-up order."]
CHANGED = LINES[2]  # inside custom XML markup, or replaced by the imported part
IMPORTED = "Imported made-up line."
MIDDLE = LINES[3]
NEW = "A fresh made-up line."
MADE_UP = {"Author": "Robin Example", "Company": "Made-up Bakery Ltd", "Title": "Made-up bakery order",
           "Subject": "Made-up loaves", "Keywords": "made-up", "Comments": "A made-up order."}
CHANGED_SHAPES = ("custom_xml", "imported_chunk")
#: the shapes the refusal's remedy (save in Word, retry) must clear: the two above and the two where Word
#: also numbers the open document differently from its file, but the file holds no custom XML or imported part
REMEDY_SHAPES = CHANGED_SHAPES + ("alternate_content", "repeating_section")
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
CX_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"
STORE = "{7B2E4C10-8D3A-4F59-A6C1-5E9D0B7A1234}"
DATA_NS = "urn:madeup:bakeryorder"


# ------------------------------------------------------------------ documents


def _word_made(app, path):
    """A document Word itself writes: made-up properties set before anything is typed, personal
    information removed."""
    d = app.Documents.Add()
    try:
        for k, v in MADE_UP.items():
            try:
                d.BuiltInDocumentProperties(k).Value = v
            except Exception:  # noqa: BLE001
                pass
        d.Content.Text = "\r".join(LINES)
        d.Paragraphs(1).Style = d.Styles(WD_TITLE)
        for i in range(2, len(LINES) + 1):
            d.Paragraphs(i).Style = d.Styles(WD_NORMAL)
        d.RemovePersonalInformation = True
        callargs.call(d.SaveAs2, "Document.SaveAs2", FileName=str(path), FileFormat=16, AddToRecentFiles=False)
    finally:
        d.Close(0)
    return str(path)


def _xml(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _rewrite(src, dst, change, parts=None, rels=None, types=None):
    """A copy of the saved file with the line CHANGED rewritten by `change(body, w:p)`."""
    def doc(data):
        root = etree.fromstring(data)
        body = root.find("{%s}body" % W)
        hits = [p for p in body.findall("{%s}p" % W)
                if "".join(t.text or "" for t in p.iter("{%s}t" % W)) == CHANGED]
        assert len(hits) == 1
        change(body, hits[0])
        return _xml(root)

    with zipfile.ZipFile(src) as zin:
        items = [(i.filename, zin.read(i.filename)) for i in zin.infolist()]
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items:
            if name == "word/document.xml":
                data = doc(data)
            elif name == "word/_rels/document.xml.rels" and rels:
                data = rels(data)
            elif name == "[Content_Types].xml" and types:
                data = types(data)
            zout.writestr(name, data)
        for name, data in (parts or {}).items():
            zout.writestr(name, data)
    return str(dst)


def _with_custom_xml(src, dst):
    def change(body, p):
        cx = etree.Element("{%s}customXml" % W)
        cx.set("{%s}uri" % W, "urn:example:bakery")
        cx.set("{%s}element" % W, "order")
        p.addprevious(cx)
        cx.append(p)
    return _rewrite(src, dst, change)


def _with_imported_chunk(src, dst):
    def change(body, p):
        ac = etree.Element("{%s}altChunk" % W)
        ac.set("{%s}id" % R, "rIdChunk1")
        p.addprevious(ac)
        body.remove(p)

    def rels(data):
        root = etree.fromstring(data)
        rel = etree.SubElement(root, "{%s}Relationship" % PR)
        rel.set("Id", "rIdChunk1")
        rel.set("Type", AFCHUNK)
        rel.set("Target", "chunk1.htm")
        return _xml(root)

    def types(data):
        root = etree.fromstring(data)
        d = etree.Element("{%s}Default" % CT)
        d.set("Extension", "htm")
        d.set("ContentType", "application/xhtml+xml")
        root.insert(0, d)
        return _xml(root)

    html = ("<html><body><p>%s</p></body></html>" % IMPORTED).encode("utf-8")
    return _rewrite(src, dst, change, parts={"word/chunk1.htm": html}, rels=rels, types=types)


def _with_alternate_content(src, dst):
    """The line CHANGED written as block alternate content (a Choice and a Fallback paragraph)."""
    def change(body, p):
        ac = etree.Element("{%s}AlternateContent" % MC)
        choice = etree.SubElement(ac, "{%s}Choice" % MC)
        choice.set("Requires", "w14")
        fallback = etree.SubElement(ac, "{%s}Fallback" % MC)
        choice.append(copy.deepcopy(p))
        fb = copy.deepcopy(p)
        for t in fb.iter("{%s}t" % W):
            t.text = "Fallback made-up loaves."
        fallback.append(fb)
        p.addprevious(ac)
        body.remove(p)

    return _rewrite(src, dst, change)


def _with_bound_repeating_section(src, dst):
    """The line CHANGED inside a repeating section (w15) bound to a made-up custom XML part, with no item
    around the paragraph: Word reads the control and writes the paragraph back as an ordinary one."""
    def change(body, p):
        sdt = etree.fromstring(
            '<w:sdt xmlns:w="%s" xmlns:w15="%s"><w:sdtPr><w:alias w:val="Items"/><w:tag w:val="items"/>'
            "<w:id w:val='4101'/><w15:dataBinding w:prefixMappings=\"xmlns:ns0='%s'\" "
            'w:xpath="/ns0:order[1]/ns0:items[1]/ns0:item" w:storeItemID="%s"/><w15:repeatingSection/></w:sdtPr>'
            '<w:sdtContent/></w:sdt>' % (W, W15, DATA_NS, STORE))
        sdt.find("{%s}sdtContent" % W).append(copy.deepcopy(p))
        p.addprevious(sdt)
        body.remove(p)

    def rels(data):
        root = etree.fromstring(data)
        rel = etree.SubElement(root, "{%s}Relationship" % PR)
        rel.set("Id", "rIdCx1")
        rel.set("Type", CX_REL)
        rel.set("Target", "../customXml/item1.xml")
        return _xml(root)

    def types(data):
        root = etree.fromstring(data)
        o = etree.SubElement(root, "{%s}Override" % CT)
        o.set("PartName", "/customXml/itemProps1.xml")
        o.set("ContentType", "application/vnd.openxmlformats-officedocument.customXmlProperties+xml")
        return _xml(root)

    item = ('<?xml version="1.0" encoding="UTF-8" standalone="no"?><ns0:order xmlns:ns0="%s"><ns0:items>'
            '<ns0:item><ns0:name>Rye loaf</ns0:name></ns0:item></ns0:items></ns0:order>' % DATA_NS).encode("utf-8")
    props = ('<?xml version="1.0" encoding="UTF-8" standalone="no"?><ds:datastoreItem ds:itemID="%s" '
             'xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/>'
             '</ds:datastoreItem>' % STORE).encode("utf-8")
    item_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="%s">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
                 'customXmlProps" Target="itemProps1.xml"/></Relationships>' % PR).encode("utf-8")
    return _rewrite(src, dst, change, parts={"customXml/item1.xml": item, "customXml/itemProps1.xml": props,
                                             "customXml/_rels/item1.xml.rels": item_rels},
                    rels=rels, types=types)


def _file_texts(path):
    return [read.paragraph_text(el) for k, _i, el in read.body_items(DocxPackage(str(path))) if k == "paragraph"]


@pytest.fixture(scope="module")
def word():
    w = hw.HiddenWord()
    try:
        d = w.app.Documents.Add()
        w._pin_pid(d)  # close() ends only this instance's own process
        d.Close(0)
        yield w
    finally:
        w.close()


@pytest.fixture(scope="module")
def made(word, tmp_path_factory):
    folder = tmp_path_factory.mktemp("word_made")
    plain = _word_made(word.app, folder / "plain.docx")
    docs = {"plain": plain, "custom_xml": _with_custom_xml(plain, folder / "custom_xml.docx"),
            "imported_chunk": _with_imported_chunk(plain, folder / "imported_chunk.docx"),
            "alternate_content": _with_alternate_content(plain, folder / "alternate_content.docx"),
            "repeating_section": _with_bound_repeating_section(plain, folder / "repeating_section.docx")}
    assert _file_texts(docs["plain"]) == LINES
    for shape in REMEDY_SHAPES:  # the file numbers neither the markup's line nor the imported part
        assert _file_texts(docs[shape]) == [LINES[0], LINES[1], MIDDLE, LINES[4]], shape
    return docs


@pytest.fixture(scope="module")
def server():
    return fh.start()


def _open(word, path):
    """Open a file in this test's hidden Word, saved and unchanged. A live session that finds Word's alerts
    suppressed restores them (alerts_recovered), and with alerts on, Word shows a notice when it opens a
    file with custom XML markup, so each open suppresses them again, as the Word was started."""
    word.app.DisplayAlerts = WD_ALERTS_NONE
    return callargs.call(word.app.Documents.Open, "Documents.Open", FileName=str(path), ReadOnly=False, Visible=False, AddToRecentFiles=False)


def _state(d):
    paras = list(d.Paragraphs)
    texts = [p.Range.Text.rstrip("\r") for p in paras]
    return {"texts": texts,
            "centred": [t for t, p in zip(texts, paras) if int(p.Alignment) == WD_CENTER],
            "bold": [t for t, p in zip(texts, paras) if int(p.Range.Font.Bold) != 0],
            "styles": [str(p.Style.NameLocal) for p in paras],
            "saved": bool(d.Saved)}


# --------------------------------------------------------------- the edits


def _anchor(server, path, text):
    out, err, _ = server.call("word_read", {"op": "get_document_view", "args": {"file_path": path}})
    assert not err, out
    m = re.search(r"\[([0-9a-f]+)\] " + re.escape(text), out["view"])
    assert m, out["view"][:600]
    return m.group(1)


def _gained(before, after, key):
    """The lines that took on a format, and every line that had it keeps it."""
    assert set(before[key]) <= set(after[key]), (key, before[key], after[key])
    return [t for t in after[key] if t not in before[key]]


#: each edit by position: (tool, op, args for paragraph n and the anchor of MIDDLE, and whether the
#: change landed on MIDDLE alone, judged from Word's own state before and after)
EDITS = {
    "set_paragraph_text_by_number": (
        "word_edit", "set_paragraph_text",
        lambda n, a: {"location": {"paragraph": n}, "new_text": NEW},
        lambda b, x: x["texts"] == [NEW if t == MIDDLE else t for t in b["texts"]]),
    "set_paragraph_text_by_search": (
        "word_edit", "set_paragraph_text",
        lambda n, a: {"location": {"search": {"text": MIDDLE}}, "new_text": NEW},
        lambda b, x: x["texts"] == [NEW if t == MIDDLE else t for t in b["texts"]]),
    "set_paragraph_format": (
        "word_format", "set_paragraph_format",
        lambda n, a: {"indices": [n], "formatting": {"alignment": "center"}},
        lambda b, x: _gained(b, x, "centred") == [MIDDLE] and x["texts"] == b["texts"]),
    "insert_paragraphs": (
        "word_edit", "insert_paragraphs",
        lambda n, a: {"location": {"paragraph": n}, "paragraphs": [{"text": NEW}]},
        lambda b, x: x["texts"] == [y for t in b["texts"] for y in ([t, NEW] if t == MIDDLE else [t])]),
    "delete_paragraphs": (
        "word_edit", "delete_paragraphs",
        lambda n, a: {"start": n, "end": n},
        lambda b, x: x["texts"] == [t for t in b["texts"] if t != MIDDLE]),
    "format_text": (
        "word_format", "format_text",
        lambda n, a: {"range": {"start": n, "end": n}, "formatting": {"bold": True}},
        lambda b, x: _gained(b, x, "bold") == [MIDDLE] and x["texts"] == b["texts"]),
    "apply_edits_set_text": (
        "word_edit", "apply_edits",
        lambda n, a: {"edits": [{"op": "set_text", "anchor": a, "text": NEW}]},
        lambda b, x: x["texts"] == [NEW if t == MIDDLE else t for t in b["texts"]]),
    "apply_edits_set_style": (
        "word_edit", "apply_edits",
        lambda n, a: {"edits": [{"op": "set_style", "anchor": a, "style": "Heading 1"}]},
        lambda b, x: x["texts"] == b["texts"] and [
            t for t, s0, s1 in zip(b["texts"], b["styles"], x["styles"]) if s0 != s1] == [MIDDLE]),
}


def _edit(word, server, made, shape, name, tmp_path):
    """One edit by position through the server on a fresh copy of the document, open in this test's Word,
    aimed at the FILE's paragraph that reads MIDDLE; Word's own state before and after."""
    tool, op, args, _landed = EDITS[name]
    path = str(tmp_path / f"{shape}.docx")
    shutil.copyfile(made[shape], path)
    n = _file_texts(path).index(MIDDLE)
    anchor = _anchor(server, path, MIDDLE)
    d = _open(word, path)
    try:
        before = _state(d)
        assert before["saved"], "Word marked the document changed when it opened it"
        with hw.guard(tmp_path):
            out, err, _ = server.call(tool, {"op": op, "args": {"file_path": path, "live": "force",
                                                                **args(n, anchor)}})
        after = _state(d)
    finally:
        d.Close(0)
    return n, out, err, before, after


@pytest.mark.parametrize("name", sorted(EDITS))
def test_an_edit_on_a_document_word_does_not_change_goes_ahead(word, server, made, name, tmp_path):
    n, out, err, before, after = _edit(word, server, made, "plain", name, tmp_path)
    assert not err, out
    assert out.get("live") is True, out
    assert EDITS[name][3](before, after), (name, n, out, before, after)


@pytest.mark.parametrize("shape", CHANGED_SHAPES)
@pytest.mark.parametrize("name", sorted(EDITS))
def test_an_edit_where_word_numbers_the_saved_file_differently_never_lands_on_words_paragraph(
        word, server, made, shape, name, tmp_path):
    n, out, err, before, after = _edit(word, server, made, shape, name, tmp_path)
    # Word's paragraph n is the changed line; the file's paragraph n is MIDDLE
    assert before["texts"][n] == (CHANGED if shape == "custom_xml" else IMPORTED), before["texts"]
    if err:
        assert out["error"]["code"] == "STALE_ANCHOR", out
        assert "nothing was changed" in out["error"]["message"].lower(), out
        assert after == before, "a refusal changes nothing in Word"
    else:
        assert EDITS[name][3](before, after), (
            "%s answered ok and changed Word's paragraph %d, not the file's paragraph %d (%r): %r -> %r"
            % (name, n, n, MIDDLE, before, after))


@pytest.mark.parametrize("shape", CHANGED_SHAPES)
def test_an_edit_before_the_changed_part_goes_ahead(word, server, made, shape, tmp_path):
    path = str(tmp_path / f"{shape}.docx")
    shutil.copyfile(made[shape], path)
    d = _open(word, path)
    try:
        before = _state(d)
        with hw.guard(tmp_path):
            out, err, _ = server.call("word_edit", {"op": "set_paragraph_text", "args": {
                "file_path": path, "location": {"paragraph": 1}, "new_text": NEW, "live": "force"}})
        after = _state(d)
    finally:
        d.Close(0)
    assert not err and out["replaced_text"] == LINES[1], out
    assert after["texts"] == [NEW if t == LINES[1] else t for t in before["texts"]], after


def test_the_servers_live_session_carries_the_file_word_opened(word, made, tmp_path):
    from word_mcp.com import live

    path = str(tmp_path / "plain.docx")
    shutil.copyfile(made["plain"], path)
    d = _open(word, path)
    try:
        with hw.guard(tmp_path):
            seen = live.run_live(path, "session path", lambda s: {"cls": type(s).__name__,
                                                                  "path": getattr(s, "path", None)},
                                 mutating=False)
        full = str(d.FullName)
    finally:
        d.Close(0)
    assert seen["cls"] == "LiveSession", seen
    assert seen["path"] and os.path.normcase(seen["path"]) == os.path.normcase(full), (seen, full)


def _retry_target(shape, path, how):
    """The location a user retries with after saving: the new paragraph number, or the line's words."""
    if how == "words":
        return {"search": {"text": MIDDLE}}
    return {"paragraph": _file_texts(path).index(MIDDLE)}


@pytest.mark.parametrize("how", ("number", "words"))
@pytest.mark.parametrize("shape", REMEDY_SHAPES)
def test_the_refusals_remedy_works_on_a_document_nobody_changed(word, server, made, shape, how, tmp_path):
    """The refusal says to save the document in Word, read the numbers again and retry. A document Word
    thinks nobody changed is not written back by a plain Save, so the file kept what Word numbers differently
    (custom XML markup, an imported part, block alternate content, a repeating section) and the retry refused
    again for ever. The save through the server now writes the file whenever Word numbers the open document
    differently from its file, so the retry, by the new number or by the line's words, lands on the line meant."""
    path = str(tmp_path / f"{shape}.docx")
    shutil.copyfile(made[shape], path)
    n = _file_texts(path).index(MIDDLE)
    d = _open(word, path)
    try:
        assert _state(d)["saved"], "Word marked the document changed when it opened it"
        with hw.guard(tmp_path):
            out, err, _ = server.call("word_edit", {"op": "set_paragraph_text", "args": {
                "file_path": path, "location": {"paragraph": n}, "new_text": NEW, "live": "force"}})
            assert err and out["error"]["code"] == "STALE_ANCHOR", out
            assert "by its words, not by the old number" in out["error"]["message"], out
            # the route that needs no save comes first, and a save (which keeps what Word changed on
            # opening the file) waits for the user's agreement: a weaker model saved unasked
            assert "find it in the open document by its words" in out["error"]["message"], out
            assert "change it with search_and_replace" in out["error"]["message"], out
            assert "so save only if the user agrees" in out["error"]["message"], out
            out, err, _ = server.call("word_app", {"op": "com_save_document", "args": {"file_path": path}})
            assert not err, out
        peek = str(tmp_path / "peek.docx")  # the file is locked while it is open: read a copy
        shutil.copyfile(path, peek)
        written = _file_texts(peek)
        assert written == list(_state(d)["texts"]), ("the save left the file numbered differently from Word",
                                                      written, _state(d)["texts"])
        with hw.guard(tmp_path):
            out, err, _ = server.call("word_edit", {"op": "set_paragraph_text", "args": {
                "file_path": path, "location": _retry_target(shape, peek, how), "new_text": NEW,
                "live": "force"}})
        after = _state(d)
    finally:
        d.Close(0)
    assert not err and out["replaced_text"] == MIDDLE, out
    assert NEW in after["texts"] and MIDDLE not in after["texts"], after


def test_a_save_of_an_unchanged_document_whose_numbering_matches_writes_nothing(word, server, made, tmp_path):
    """The forced write is only for a document Word numbers differently from its file: a plain one is saved
    as before, and Word writes nothing, so the file is byte for byte what it was."""
    path = str(tmp_path / "plain.docx")
    shutil.copyfile(made["plain"], path)
    before = open(path, "rb").read()
    d = _open(word, path)
    try:
        assert _state(d)["saved"]
        with hw.guard(tmp_path):
            out, err, _ = server.call("word_app", {"op": "com_save_document", "args": {"file_path": path}})
        assert not err, out
        peek = str(tmp_path / "peek.docx")
        shutil.copyfile(path, peek)
    finally:
        d.Close(0)
    assert open(peek, "rb").read() == before, "a save of a document nobody changed rewrote its file"


@pytest.mark.parametrize("how", ("number", "words"))
@pytest.mark.parametrize("shape", REMEDY_SHAPES)
def test_the_refusal_names_the_saved_files_paragraph_and_where_word_has_it(word, server, made, shape, how,
                                                                          tmp_path):
    """While the document is open, the open document's reads give Word's numbers, and a read of the saved
    file refuses (live='off' on an open document), so the refusal is the only place a caller can learn what
    the saved file's number names. It says the saved file's paragraph by its words, Word's number for it, and
    what Word's paragraph of that number reads, so a number taken from the saved file is never mistaken for
    Word's paragraph of the same number."""
    path = str(tmp_path / f"{shape}.docx")
    shutil.copyfile(made[shape], path)
    n = _file_texts(path).index(MIDDLE)
    location = {"paragraph": n} if how == "number" else {"search": {"text": MIDDLE}}
    d = _open(word, path)
    try:
        before = _state(d)
        with hw.guard(tmp_path):
            out, err, _ = server.call("word_edit", {"op": "set_paragraph_text", "args": {
                "file_path": path, "location": location, "new_text": NEW, "live": "force"}})
        after = _state(d)
    finally:
        d.Close(0)
    assert err and out["error"]["code"] == "STALE_ANCHOR", out
    msg = out["error"]["message"]
    assert after == before, "a refusal changes nothing in Word"
    assert 'paragraph %d of the saved file reads "%s"' % (n, MIDDLE) in msg, msg
    assert "which Word numbers %d in the open document" % before["texts"].index(MIDDLE) in msg, msg
    assert 'Word\'s paragraph %d reads "%s"' % (n, before["texts"][n]) in msg, msg
    assert "by its words, not by the old number" in msg, msg


@pytest.mark.parametrize("shape", ("custom_xml", "alternate_content", "repeating_section"))
def test_a_search_for_the_line_word_renumbered_says_it_is_the_saved_file_that_gives_it_no_number(
        word, server, made, shape, tmp_path):
    """On the open document the live get_text lists that line WITH a number (Word wrote it as an ordinary
    paragraph), so the refusal must not say get_text lists it without one: it is the saved file that does."""
    path = str(tmp_path / f"{shape}.docx")
    shutil.copyfile(made[shape], path)
    d = _open(word, path)
    try:
        before = _state(d)
        with hw.guard(tmp_path):
            live_read, err, _ = server.call("word_read", {"op": "get_text", "args": {"file_path": path}})
            assert not err, live_read
            out, err, _ = server.call("word_edit", {"op": "set_paragraph_text", "args": {
                "file_path": path, "location": {"search": {"text": CHANGED}}, "new_text": NEW, "live": "force"}})
        after = _state(d)
    finally:
        d.Close(0)
    rows = live_read if isinstance(live_read, list) else live_read.get("result")
    assert [r["index"] for r in rows if r["text"] == CHANGED] == [2], rows
    assert err and out["error"]["code"] == "NOT_FOUND", out
    msg = out["error"]["message"]
    assert after == before, "a refusal changes nothing in Word"
    assert "no index in the saved file" in msg, msg
    assert "search_and_replace" in msg, msg
