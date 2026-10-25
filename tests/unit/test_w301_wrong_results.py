"""Word 3.0.1: results that were wrong while the call said it succeeded.

W1 sort_table descending, W2 apply_template page geometry, W3 one-row
vertical merges, W4 spacing after an inserted field, W5 captions that hold a
bookmark, W6 apply_manuscript_format on a header with a field, C1 the
signing name of combine, compare and refresh (round 2: the shared Office
identity is never written), C3 the validate
description. Every document is built here in code from invented text.
"""
from __future__ import annotations

import sys
import types
import zipfile
from contextlib import contextmanager
from pathlib import Path

import pytest
from docx import Document
from docx.enum.section import WD_ORIENT
from lxml import etree

from word_mcp import runtime
from word_mcp import server as srv
from word_mcp.com import bridge, callargs
from word_mcp.core import authorship
from word_mcp.core.errors import UnsupportedStructure, WordMcpError
from word_mcp.core.package import DocxPackage, qn
from word_mcp.ops import fields as fl
from word_mcp.ops import furniture, integrity, read, styleconvert as sc, tables as tb
from word_mcp.ops import template as tp
from word_mcp.surface import copy as surface_copy

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


@pytest.fixture(autouse=True)
def no_started_plan():
    runtime.reset()
    yield
    runtime.reset()


def _save(doc, path):
    doc.save(str(path))
    return path


def _table_doc(path, rows, merges=()):
    doc = Document()
    doc.add_paragraph("Intro.")
    _save(doc, path)
    pkg = DocxPackage(path)
    tb.create_table(pkg, rows, at_end=True)
    for rng in merges:
        tb.merge_cells(pkg, 0, **rng)
    pkg.save(do_backup=False)
    return path


def _col(path, col=0, table=0):
    g = read.get_table(DocxPackage(path), table)
    return [row[col]["text"] for row in g["cells"]]


# --------------------------------------------------------------------- W1


ROWS_W1 = [["Item", "Count"], ["a", "10"], ["b", ""], ["c", "n/a"], ["d", "5"], ["e", "30"]]


def test_descending_numeric_keeps_non_numeric_cells_last(tmp_path):
    f = _table_doc(tmp_path / "w1.docx", ROWS_W1)
    pkg = DocxPackage(f)
    out = tb.sort_table(pkg, 0, column=1, numeric=True, descending=True)
    pkg.save(do_backup=False)
    assert _col(f, 1) == ["Count", "30", "10", "5", "", "n/a"]
    assert out["non_numeric_cells_sorted_last"] == 2


def test_ascending_numeric_is_unchanged(tmp_path):
    f = _table_doc(tmp_path / "w1a.docx", ROWS_W1)
    pkg = DocxPackage(f)
    tb.sort_table(pkg, 0, column=1, numeric=True)
    pkg.save(do_backup=False)
    assert _col(f, 1) == ["Count", "5", "10", "30", "", "n/a"]


def test_descending_text_sort_reverses_all_rows(tmp_path):
    f = _table_doc(tmp_path / "w1t.docx", ROWS_W1)
    pkg = DocxPackage(f)
    tb.sort_table(pkg, 0, column=0, descending=True)
    pkg.save(do_backup=False)
    assert _col(f, 0) == ["Item", "e", "d", "c", "b", "a"]


# --------------------------------------------------------------------- W3


ROWS_W3 = [["H1", "H2"], ["top", "1"], ["x", "2"], ["y", "3"], ["z", "4"]]
MERGE_TOP = {"start_row": 1, "end_row": 2, "start_col": 0, "end_col": 0}


def _vmerges(path):
    root = DocxPackage(path).root()
    return [(vm.get(qn("w:val")) or "continue") for vm in root.iter(qn("w:vMerge"))]


def test_deleting_the_top_row_of_a_vertical_merge_leaves_no_merge(tmp_path):
    f = _table_doc(tmp_path / "w3.docx", ROWS_W3, merges=[MERGE_TOP])
    assert sorted(_vmerges(f)) == ["continue", "restart"]
    pkg = DocxPackage(f)
    tb.delete_rows(pkg, 0, 1)
    pkg.save(do_backup=False)
    assert _vmerges(f) == []
    pkg = DocxPackage(f)
    tb.sort_table(pkg, 0, column=1, numeric=True, descending=True)  # no refusal
    pkg.save(do_backup=False)
    assert _col(f, 1) == ["H2", "4", "3", "2"]


def test_a_merge_of_three_rows_losing_one_still_merges_two(tmp_path):
    f = _table_doc(tmp_path / "w3b.docx", ROWS_W3,
                   merges=[{"start_row": 1, "end_row": 3, "start_col": 0, "end_col": 0}])
    pkg = DocxPackage(f)
    tb.delete_rows(pkg, 0, 1)
    pkg.save(do_backup=False)
    assert sorted(_vmerges(f)) == ["continue", "restart"]


def test_sort_refuses_a_real_merge_but_ignores_a_one_row_leftover(tmp_path):
    f = _table_doc(tmp_path / "w3c.docx", ROWS_W3, merges=[MERGE_TOP])
    pkg = DocxPackage(f)
    with pytest.raises(UnsupportedStructure):
        tb.sort_table(pkg, 0, column=1, numeric=True)
    # a restart nothing continues, as the 3.0.0 delete left behind
    g = _table_doc(tmp_path / "w3d.docx", ROWS_W3)
    pkg = DocxPackage(g)
    tc = pkg.root().findall(f".//{qn('w:tbl')}//{qn('w:tr')}")[2].findall(qn("w:tc"))[0]
    tcpr = tc.find(qn("w:tcPr"))
    if tcpr is None:
        tcpr = etree.Element(qn("w:tcPr"))
        tc.insert(0, tcpr)
    etree.SubElement(tcpr, qn("w:vMerge")).set(qn("w:val"), "restart")
    tb.sort_table(pkg, 0, column=1, numeric=True, descending=True)
    pkg.save(do_backup=False)
    assert _col(g, 1)[1] == "4"


def test_deleting_a_column_keeps_the_merge_in_the_column_that_stays(tmp_path):
    f = _table_doc(tmp_path / "w3e.docx", ROWS_W3, merges=[MERGE_TOP])
    pkg = DocxPackage(f)
    tb.delete_columns(pkg, 0, [1])
    pkg.save(do_backup=False)
    assert sorted(_vmerges(f)) == ["continue", "restart"]


# --------------------------------------------------------------------- W2


def _sections_doc(path, shapes):
    """shapes: 'portrait' | 'landscape', one section each."""
    doc = Document()
    doc.add_paragraph("Body.")
    first = True
    for shape in shapes:
        sec = doc.sections[0] if first else doc.add_section()
        first = False
        w, h = sec.page_width, sec.page_height
        if shape == "landscape":
            sec.orientation = WD_ORIENT.LANDSCAPE
            sec.page_width, sec.page_height = max(w, h), min(w, h)
        else:
            sec.orientation = WD_ORIENT.PORTRAIT
            sec.page_width, sec.page_height = min(w, h), max(w, h)
    return _save(doc, path)


def _orient(path):
    out = []
    for sp in furniture._sect_prs(DocxPackage(path)):
        sz = sp.find(qn("w:pgSz"))
        out.append("landscape" if int(sz.get(qn("w:w"))) > int(sz.get(qn("w:h"))) else "portrait")
    return out


def test_a_mixed_reference_does_not_turn_the_document_landscape(tmp_path):
    ref = _sections_doc(tmp_path / "ref.docx", ["portrait", "landscape"])
    tgt = _sections_doc(tmp_path / "tgt.docx", ["portrait"])
    pkg = DocxPackage(tgt)
    out = tp.apply_template(pkg, str(ref))
    pkg.save(do_backup=False)
    assert _orient(tgt) == ["portrait"]
    assert out["page_geometry_copied"] is True
    assert len(out["warnings"]) == 1
    assert "2 sections" in out["warnings"][0] and "section 0" in out["warnings"][0]


def test_a_uniform_reference_gives_no_warning(tmp_path):
    ref = _sections_doc(tmp_path / "ref1.docx", ["portrait"])
    tgt = _sections_doc(tmp_path / "tgt1.docx", ["portrait"])
    out = tp.apply_template(DocxPackage(tgt), str(ref))
    assert "warnings" not in out


def test_a_change_of_orientation_is_reported_and_leaves_no_stale_orient(tmp_path):
    ref = _sections_doc(tmp_path / "ref2.docx", ["portrait"])
    tgt = _sections_doc(tmp_path / "tgt2.docx", ["landscape"])
    pkg = DocxPackage(tgt)
    out = tp.apply_template(pkg, str(ref))
    pkg.save(do_backup=False)
    assert _orient(tgt) == ["portrait"]
    assert any("changed orientation to portrait" in w for w in out["warnings"])
    sz = DocxPackage(tgt).root().find(f".//{qn('w:sectPr')}/{qn('w:pgSz')}")
    assert sz.get(qn("w:orient")) in (None, "portrait")


# --------------------------------------------------------------------- W4


def _runs_text(p):
    """One entry per run: its text, or <begin>/<separate>/<end>, or [code]."""
    out = []
    for r in p.findall(qn("w:r")):
        fc = r.find(qn("w:fldChar"))
        it = r.find(qn("w:instrText"))
        if fc is not None:
            out.append("<" + fc.get(qn("w:fldCharType")) + ">")
        elif it is not None:
            out.append("[" + (it.text or "").strip() + "]")
        else:
            out.append("".join(t.text or "" for t in r.iter(qn("w:t"))))
    return out


def _para_doc(path, text):
    doc = Document()
    doc.add_paragraph(text)
    doc.add_paragraph("Target words.")
    return _save(doc, path)


def test_a_cross_reference_before_a_word_gets_a_space(tmp_path):
    f = _para_doc(tmp_path / "w4.docx", "Discussion refers back to the table.")
    pkg = DocxPackage(f)
    fl.add_bookmark(pkg, "tbl_one", anchor_text="Target")
    fl.add_cross_reference(pkg, after_anchor="refers back to ", to_bookmark="tbl_one", kind="text")
    pkg.save(do_backup=False)
    parts = _runs_text(DocxPackage(f).root().findall(f".//{qn('w:p')}")[0])
    end = parts.index("<end>")
    assert parts[end + 1] == " " and parts[end + 2] == "the table."


@pytest.mark.parametrize("text", ["See also.", "See also more", "See also"])
def test_no_extra_space_before_punctuation_a_space_or_the_end(tmp_path, text):
    f = _para_doc(tmp_path / "w4p.docx", text)
    pkg = DocxPackage(f)
    fl.add_bookmark(pkg, "tbl_one", anchor_text="Target")
    fl.add_cross_reference(pkg, after_anchor="See also", to_bookmark="tbl_one")
    parts = _runs_text(pkg.root().findall(f".//{qn('w:p')}")[0])
    after = parts[parts.index("<end>") + 1:]
    # what followed the field before is all that follows it now
    assert after == {"See also.": ["."], "See also more": [" more"], "See also": []}[text]


def test_insert_field_gets_the_same_spacing(tmp_path):
    f = _para_doc(tmp_path / "w4f.docx", "Page is shown here.")
    pkg = DocxPackage(f)
    fl.insert_field(pkg, field_code="PAGE", after_anchor="Page is ", placeholder="1")
    parts = _runs_text(pkg.root().findall(f".//{qn('w:p')}")[0])
    end = parts.index("<end>")
    assert parts[end + 1] == " " and parts[end + 2] == "shown here."
    pkg2 = DocxPackage(_para_doc(tmp_path / "w4g.docx", "Pagehere"))
    fl.insert_field(pkg2, field_code="PAGE", after_anchor="Page", placeholder="1")
    parts2 = _runs_text(pkg2.root().findall(f".//{qn('w:p')}")[0])
    assert parts2[:3] == ["Pag", "e", " "]
    assert parts2[-2:] == [" ", "here"]


# --------------------------------------------------------------------- W5


def _caption_doc(path, kind):
    """A table whose caption holds a bookmark, the SEQ number written as a
    simple field (the way Word saves it) or as a complex one."""
    doc = Document()
    doc.add_paragraph("Before.")
    cap = doc.add_paragraph()
    xml = (
        f'<w:p xmlns:w="{W_NS}"><w:pPr><w:pStyle w:val="Caption"/></w:pPr>'
        '<w:bookmarkStart w:id="0" w:name="tbl_example"/>'
        '<w:r><w:t xml:space="preserve">Table </w:t></w:r>'
    )
    if kind == "simple":
        xml += ('<w:fldSimple w:instr=" SEQ Table \\* ARABIC "><w:r><w:t>2</w:t></w:r>'
                '<w:bookmarkEnd w:id="0"/></w:fldSimple>')
    else:
        xml += ('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> SEQ Table \\* ARABIC </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r><w:bookmarkEnd w:id="0"/>')
    xml += '<w:r><w:t>: Invented caption</w:t></w:r></w:p>'
    cap._p.getparent().replace(cap._p, etree.fromstring(xml))
    doc.add_table(rows=2, cols=2)
    return _save(doc, path)


@pytest.mark.parametrize("kind", ["simple", "complex"])
def test_a_caption_with_a_bookmark_is_a_caption(tmp_path, kind):
    f = _caption_doc(tmp_path / f"w5{kind}.docx", kind)
    out = integrity.validate_captions(DocxPackage(f))
    assert out["missing"] == [] and out["ok"] is True, out
    assert [(c["label"], c["number"]) for c in out["captions"]] == [("Table", "2")]


def test_a_table_with_no_caption_is_still_reported(tmp_path):
    doc = Document()
    doc.add_paragraph("Before.")
    doc.add_table(rows=2, cols=2)
    doc.add_paragraph("After.")
    f = _save(doc, tmp_path / "w5n.docx")
    out = integrity.validate_captions(DocxPackage(f))
    assert out["missing"] == [{"kind": "table", "table_index": 0}]


# --------------------------------------------------------------------- W6


def _header_with_styleref(path):
    doc = Document()
    for i in range(3):
        doc.add_paragraph(f"Body paragraph {i} with invented words.")
    hp = doc.sections[0].header.paragraphs[0]
    hp._p.append(etree.fromstring(
        f'<w:fldSimple xmlns:w="{W_NS}" w:instr=" STYLEREF &quot;Heading 1&quot; ">'
        '<w:r><w:t>Chapter</w:t></w:r></w:fldSimple>'))
    return _save(doc, path)


@pytest.mark.parametrize("style", ["apa7", "apa7-professional", "mla9"])
def test_a_header_with_a_field_is_left_and_listed(tmp_path, style):
    f = _header_with_styleref(tmp_path / f"w6{style}.docx")
    pkg = DocxPackage(f)
    out = sc.apply_manuscript_format(pkg, style, running_head="Short Title",
                                     author_last_name="Example")
    assert any("1-inch margins" in a for a in out["applied"])
    assert any("double spacing" in a for a in out["applied"])
    skipped = [n for n in out["not_applied"] if "left as it is" in n]
    assert len(skipped) == 1, out["not_applied"]
    assert "replace_content=true" in skipped[0] and "set_header_footer" in skipped[0]
    hdr = [n for n in pkg.part_names() if n.startswith("word/header")]
    assert any(pkg.root(n).find(f".//{qn('w:fldSimple')}") is not None for n in hdr)


def test_a_plain_header_is_still_written(tmp_path):
    doc = Document()
    doc.add_paragraph("Body paragraph with invented words.")
    f = _save(doc, tmp_path / "w6ok.docx")
    out = sc.apply_manuscript_format(DocxPackage(f), "apa7")
    assert not any("left as it is" in n for n in out["not_applied"])
    assert any("page number top right" in a for a in out["applied"])


# --------------------------------------------------------------------- C3


def test_c3_the_validate_description_names_the_real_check():
    line = surface_copy.OP_LINES["validate"]
    assert "citation_parity" in line and "citations and more" not in line


# --------------------------------------------------------------------- C1


@pytest.fixture
def ada(monkeypatch):
    """The user's Office identity: invented names."""
    values = {"UserName": "Ada Example", "UserInitials": "AE"}
    monkeypatch.setattr(authorship, "_office_value", lambda name: values.get(name))
    return values


class FakeWord:
    """The parts of Word's Application that the identity wiring touches."""

    def __init__(self, user="Word Own Name", initials="WO", refuse_set=False):
        self.AutomationSecurity = 3
        self.Visible = True
        self.DisplayAlerts = -1
        self.sets = []
        self._user, self._initials, self._refuse = user, initials, refuse_set

    @property
    def UserName(self):
        return self._user

    @UserName.setter
    def UserName(self, v):
        if self._refuse:
            raise OSError("refused")
        self.sets.append(("UserName", v))
        self._user = v

    @property
    def UserInitials(self):
        return self._initials

    @UserInitials.setter
    def UserInitials(self, v):
        self.sets.append(("UserInitials", v))
        self._initials = v

    @property
    def Documents(self):
        return []

    def Quit(self, *a):
        pass


def _run_word_block(monkeypatch, app, during=None):
    fake_com = types.ModuleType("pythoncom")
    fake_com.CoInitialize = lambda: None
    fake_com.CoUninitialize = lambda: None
    client = types.ModuleType("win32com.client")
    client.DispatchEx = lambda progid: app
    parent = types.ModuleType("win32com")
    parent.client = client
    monkeypatch.setitem(sys.modules, "pythoncom", fake_com)
    monkeypatch.setitem(sys.modules, "win32com", parent)
    monkeypatch.setitem(sys.modules, "win32com.client", client)
    monkeypatch.setattr(bridge, "_winword_pids", lambda: set())
    with bridge._word() as got:
        if during:
            during(got)


def test_c1_the_hidden_word_never_sets_the_shared_office_identity(monkeypatch, ada):
    """Round 2 (D4): Application.UserName and UserInitials are the user's
    SHARED Office identity in the registry; a server ended mid-call could
    not put them back, so the hidden Word keeps its own name."""
    app = FakeWord()
    seen = {}
    _run_word_block(monkeypatch, app,
                    during=lambda a: seen.update(name=a.UserName, ini=a.UserInitials))
    assert app.sets == []
    assert seen == {"name": "Word Own Name", "ini": "WO"}


def test_c1_no_source_line_writes_the_office_identity():
    """Static proof for D4: no assignment to, and no setattr of, UserName or
    UserInitials anywhere in the package."""
    import ast

    import word_mcp

    banned = {"UserName", "UserInitials"}
    found = []
    for path in Path(word_mcp.__file__).parent.rglob("*.py"):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            targets = []
            if isinstance(node, ast.Assign):
                targets = node.targets
            elif isinstance(node, (ast.AugAssign, ast.AnnAssign)):
                targets = [node.target]
            for t in targets:
                if isinstance(t, ast.Attribute) and t.attr in banned:
                    found.append(f"{path.name}:{node.lineno}")
            if (isinstance(node, ast.Call) and isinstance(node.func, ast.Name)
                    and node.func.id == "setattr" and len(node.args) >= 2):
                arg = node.args[1]
                if isinstance(arg, ast.Constant) and arg.value in banned:
                    found.append(f"{path.name}:{node.lineno}")
                elif not isinstance(arg, ast.Constant) and any(
                        b in ast.unparse(node.args[0]) + ast.unparse(arg) for b in banned):
                    found.append(f"{path.name}:{node.lineno}")
    assert found == [], found


def _patch_bridge_multi(monkeypatch):
    seen = {}

    def compare(original, revised, output_path, *, author, timeout):
        seen["compare"] = author
        return {"comparison": "x"}

    def combine(original, revised, output_path, *, author, timeout):
        seen["combine"] = author
        return {"combined": "x", "author_confirmed": seen.get("confirmed", True),
                "revision_authors": [author]}

    monkeypatch.setattr(bridge, "compare_documents", compare)
    monkeypatch.setattr(bridge, "combine_documents", combine)
    return seen


@pytest.mark.parametrize("action", ["compare", "combine"])
def test_c1_compare_and_combine_default_to_the_one_resolved_name(monkeypatch, ada, action):
    seen = _patch_bridge_multi(monkeypatch)
    out = srv.com_multi_document(action, ["a.docx", "b.docx"])
    assert seen[action] == "Ada Example"
    assert out["tracked_as"] == "Ada Example"
    assert out["author_source"] == "office_username"


def test_c1_combine_takes_an_author_and_the_assistant_label(monkeypatch, ada):
    seen = _patch_bridge_multi(monkeypatch)
    out = srv.com_multi_document("combine", ["a.docx", "b.docx"], author="Jane Other")
    assert seen["combine"] == "Jane Other" and out["tracked_as"] == "Jane Other"
    assert out["author_source"] == "explicit"
    out = srv.com_multi_document("combine", ["a.docx", "b.docx"], author="assistant")
    assert seen["combine"] == authorship.ASSISTANT_LABEL
    assert out["author_source"] == "explicit_assistant"


@pytest.mark.parametrize("action", ["compare", "combine"])
def test_c1_an_email_address_is_never_the_author(monkeypatch, ada, action):
    seen = _patch_bridge_multi(monkeypatch)
    out = srv.com_multi_document(action, ["a.docx", "b.docx"], author="jane.other@example.com")
    assert seen[action] == "Ada Example"
    assert "email address" in out["author_note"]
    assert "jane.other@example.com" not in str(out)


def test_c1_merge_still_takes_no_author(monkeypatch, ada):
    with pytest.raises(WordMcpError, match="compare and combine only"):
        srv.com_multi_document("merge", ["a.docx", "b.docx"], "out.docx", author="Jane Other")


def test_c1_combine_never_claims_an_author_word_did_not_confirm(monkeypatch, ada):
    """Round 2 (D5): without proof in the output, no tracked_as; the answer
    says which names Word used."""
    seen = _patch_bridge_multi(monkeypatch)
    seen["confirmed"] = False
    out = srv.com_multi_document("combine", ["a.docx", "b.docx"])
    assert "tracked_as" not in out and "author_confirmed" not in out
    assert "revision_authors" in out["author_note"]


def _signed_copy(src, dest, author):
    """dest: src with one tracked insertion signed `author` (what Word's
    combine writes for a difference no reviewer tracked)."""
    Path(dest).write_bytes(Path(src).read_bytes())
    pkg = DocxPackage(str(dest))
    p = pkg.root().find(qn("w:body")).find(qn("w:p"))
    ins = etree.SubElement(p, qn("w:ins"))
    ins.set(qn("w:id"), "90")
    ins.set(qn("w:author"), author)
    ins.set(qn("w:date"), "2026-01-01T00:00:00Z")
    pkg.mark_dirty()
    pkg.save(do_backup=False)


def _two_docs(tmp_path):
    orig, rev = tmp_path / "orig.docx", tmp_path / "rev.docx"
    for f in (orig, rev):
        srv.create_document(str(f))
        srv.insert_paragraphs(str(f), [{"text": "A plain paragraph."}], backup=False)
    return orig, rev


def test_c1_combine_merges_a_copy_that_records_the_author_as_last_editor(
        monkeypatch, tmp_path):
    """Word signs the untracked differences with the revised file's last
    editor and ignores RevisedAuthor, so Word merges a private copy whose
    lastModifiedBy is the author; the user's file is never changed, and the
    output's authors decide author_confirmed."""
    orig, rev = _two_docs(tmp_path)
    rev_bytes = rev.read_bytes()
    merged = {}

    def fake_combine(o, r, staged, out, author, timeout=None):
        merged["revised"] = r
        merged["last_editor"] = bridge._last_modified_by(r)
        _signed_copy(o, staged, merged["last_editor"])
        return {"output": str(out)}

    monkeypatch.setattr(bridge, "_combine_in_word", fake_combine)
    monkeypatch.setattr(bridge, "_refuse_unopenable", lambda *p: None)
    out = bridge.combine_documents(str(orig), str(rev), str(tmp_path / "o.docx"),
                                   author="Ada Example")
    assert merged["revised"] != rev and merged["last_editor"] == "Ada Example"
    assert not Path(merged["revised"]).exists()  # the private copy is gone
    assert rev.read_bytes() == rev_bytes
    assert out["revision_authors"] == ["Ada Example"] and out["author_confirmed"] is True


def test_c1_combine_reports_an_author_word_chose_itself(monkeypatch, tmp_path):
    orig, rev = _two_docs(tmp_path)

    def fake_combine(o, r, staged, out, author, timeout=None):
        _signed_copy(o, staged, "Other Author")
        return {"output": str(out)}

    monkeypatch.setattr(bridge, "_combine_in_word", fake_combine)
    monkeypatch.setattr(bridge, "_refuse_unopenable", lambda *p: None)
    out = bridge.combine_documents(str(orig), str(rev), str(tmp_path / "o.docx"),
                                   author="Ada Example")
    assert out["revision_authors"] == ["Other Author"] and out["author_confirmed"] is False


def test_c1_combine_still_passes_revised_author_and_opens_word_plainly(monkeypatch, tmp_path):
    app = FakeWord()
    opened = []
    calls = {}

    @contextmanager
    def fake_word(*args):
        opened.append(args)
        yield app

    closed = types.SimpleNamespace(Close=lambda *x: None)

    def merge(*a):
        calls["args"] = a
        return closed

    app.MergeDocuments = merge
    monkeypatch.setattr(bridge, "_word", fake_word)
    monkeypatch.setattr(bridge, "_open", lambda *a, **k: closed)
    monkeypatch.setattr(bridge, "_refuse_unopenable", lambda *p: None)
    monkeypatch.setattr(bridge, "_save_as_word", lambda d, p: None)
    monkeypatch.setattr(bridge._deadline, "commit_or_raise", lambda what: None)
    bridge._combine_in_word.__wrapped__(
        tmp_path / "a.docx", tmp_path / "b.docx", tmp_path / "s.docx", tmp_path / "o.docx",
        "Ada Example")
    names = callargs.SIGNATURES["Application.MergeDocuments"]
    assert calls["args"][names.index("RevisedAuthor")] == "Ada Example"
    assert opened == [()] and app.sets == []


def _core_only(path, by):
    with zipfile.ZipFile(path, "w") as z:
        z.writestr(
            "docProps/core.xml",
            '<?xml version="1.0"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/'
            'package/2006/metadata/core-properties"><cp:lastModifiedBy>' + by +
            "</cp:lastModifiedBy></cp:coreProperties>")
    return path


def test_c1_a_changed_last_editor_is_reported(tmp_path):
    was = bridge._last_modified_by(_core_only(tmp_path / "a.docx", "Jane Other"))
    now = bridge._last_modified_by(_core_only(tmp_path / "b.docx", "Ada Example"))
    assert (was, now) == ("Jane Other", "Ada Example")
    out: dict = {}
    bridge._report_last_modified_by(out, was, now)
    assert out == {"last_modified_by_changed": {"from": "Jane Other", "to": "Ada Example"}}
    out = {}
    bridge._report_last_modified_by(out, now, now)
    assert out == {}
    assert bridge._last_modified_by(tmp_path / "missing.docx") is None
