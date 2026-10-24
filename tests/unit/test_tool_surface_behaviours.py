"""Tool-surface behaviours, each driven through the tools the way a client
calls them (the in-process family surface): document protection and its
backstops, a worked example for every op, lenient input handling, snake_case
values, guards and the like. Each test asserts the behaviour's "done when".
Hidden-Word items live in test_hidden_word_compare_and_create.py.
"""

from __future__ import annotations

import hashlib
import json
import zipfile
from pathlib import Path

import pytest

import family_harness as fh
from word_mcp import server as srv


@pytest.fixture(scope="module")
def h():
    return fh.start()


def _call(h, tool, op, **args):
    payload, is_error, _ = h.call(tool, {"op": op, "args": args})
    return payload, is_error


def _doc(path: Path, paragraphs=None) -> str:
    srv.create_document(str(path))
    srv.insert_paragraphs(str(path), [{"text": t} for t in (paragraphs or [
        "Findings", "The hearing is on 12 March 2026 in Port Wren.",
        "A second paragraph for edits.", "A closing paragraph."])])
    return str(path)


def _hdoc(path: Path, heading: str, body: list[str]) -> str:
    srv.create_document(str(path))
    srv.insert_paragraphs(str(path), [{"text": "Title"}, {"text": heading, "style": "Heading1"},
                                      *[{"text": t} for t in body]])
    return str(path)


def _sha(path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


# =========================================================================
# Write ops ignore document protection
# =========================================================================

def test_b1_tracked_changes_protection_forces_track_on_search_and_replace(h, tmp_path):
    f = _doc(tmp_path / "p.docx")
    out, err = _call(h, "word_document", "set_document_protection", file_path=f,
                     protection="trackedChanges", password="test123")
    assert not err, out
    out, err = _call(h, "word_edit", "search_and_replace", file_path=f,
                     replacements=[{"find": "12 March 2026", "replace": "19 March 2026"}])
    assert not err, out
    tracked, err = _call(h, "word_read", "get_tracked_changes", file_path=f)
    assert not err, tracked
    assert tracked["result"], "the edit landed untracked on a trackedChanges-protected document"


def test_b1_read_only_protection_refuses_insert_paragraphs(h, tmp_path):
    f = _doc(tmp_path / "p.docx")
    _call(h, "word_document", "set_document_protection", file_path=f, protection="readOnly")
    before = _sha(f)
    out, err = _call(h, "word_edit", "insert_paragraphs", file_path=f,
                     paragraphs=[{"text": "sneaked in"}])
    assert err and out["error"]["code"] == "PROTECTED", out
    assert _sha(f) == before


def test_b1_tracked_changes_protection_refuses_ops_that_cannot_track(h, tmp_path):
    f = _doc(tmp_path / "p.docx")
    _call(h, "word_document", "set_document_protection", file_path=f,
          protection="trackedChanges")
    before = _sha(f)
    out, err = _call(h, "word_edit", "apply_edits", file_path=f, edits=[
        {"op": "insert", "location": {"search": {"text": "A closing"}}, "markdown": "x"}])
    assert err and out["error"]["code"] == "PROTECTED", out
    out, err = _call(h, "word_format", "apply_style", file_path=f, style="Heading1",
                     target={"paragraph": 0})
    assert err and out["error"]["code"] == "PROTECTED", out
    assert _sha(f) == before


def test_b1_comments_protection_permits_only_manage_comment(h, tmp_path):
    f = _doc(tmp_path / "p.docx")
    _call(h, "word_document", "set_document_protection", file_path=f, protection="comments")
    out, err = _call(h, "word_review", "manage_comment", file_path=f, action="add", text="ok",
                     location={"search": {"text": "A closing"}})
    assert not err, out
    before = _sha(f)
    out, err = _call(h, "word_edit", "set_paragraph_text", file_path=f,
                     location={"paragraph": 0}, new_text="Changed")
    assert err and out["error"]["code"] == "PROTECTED", out
    assert _sha(f) == before


def test_b1_forms_protection_permits_only_form_ops(h, tmp_path):
    f = _doc(tmp_path / "p.docx")
    srv.insert_content_control(f, "cc1", "A closing")
    _call(h, "word_document", "set_document_protection", file_path=f, protection="forms")
    out, err = _call(h, "word_media", "set_content_control", file_path=f, tag="cc1", value="v")
    assert not err, out
    before = _sha(f)
    out, err = _call(h, "word_edit", "insert_paragraphs", file_path=f,
                     paragraphs=[{"text": "x"}])
    assert err and out["error"]["code"] == "PROTECTED", out
    assert _sha(f) == before


def test_b1_set_document_protection_stays_callable_to_lift_it(h, tmp_path):
    f = _doc(tmp_path / "p.docx")
    _call(h, "word_document", "set_document_protection", file_path=f, protection="readOnly")
    out, err = _call(h, "word_document", "set_document_protection", file_path=f,
                     protection="none")
    assert not err, out
    out, err = _call(h, "word_edit", "insert_paragraphs", file_path=f,
                     paragraphs=[{"text": "now allowed"}])
    assert not err, out


def test_b1_no_write_op_changes_a_read_only_document_silently(h, tmp_path):
    """Done when: no protected document can be changed silently by ANY op.
    Every write op's own help example, run on a read-only document:
    either PROTECTED, or the document's bytes are unchanged."""
    import shutil
    import test_family_op_sweep as sw
    from word_mcp import registry
    from word_mcp.surface import examples as ex

    base = tmp_path / "base.docx"
    sw._fixture(base)
    _call(h, "word_document", "set_document_protection", file_path=str(base),
          protection="readOnly")
    png = tmp_path / "img.png"
    png.write_bytes(sw.PNG_1PX)
    csv = tmp_path / "rows.csv"
    csv.write_text("h1,h2\nx,y\n", encoding="utf-8")
    changed = []
    for name, spec in sorted(registry.public_ops().items()):
        if not spec.writes or name.startswith(("com_", "live_")):
            continue  # Word's own ops: Word enforces protection itself
        if name in ("set_document_protection", "manage_backups"):
            continue  # always callable on purpose: lift protection, restore a backup
        d = tmp_path / name
        d.mkdir()
        m = {k: str(d / v) for k, v in ex.EXAMPLE_FILES.items()}
        for k in ("doc", "other", "form"):
            shutil.copyfile(base, m[k])
        m.update(png=str(png), csv=str(csv))
        (d / "output-folder").mkdir()
        args = ex.example_args(name, m)
        target = Path(args.get("target_path") or args.get("file_path") or m["doc"])
        before = _sha(target) if target.exists() else None
        out, err = _call(h, spec.group, name, **args)
        if err and out["error"]["code"] == "PROTECTED":
            continue
        if before is not None and target.exists() and _sha(target) != before:
            changed.append(f"{name}: {json.dumps(out)[:200]}")
    assert changed == [], "\n".join(changed)


def test_b1_backstop_refuses_a_dispatched_save_the_preflight_did_not_clear(tmp_path):
    """The shared write path (DocxPackage.save) refuses an in-place save of a
    protected document during a dispatched call unless the preflight cleared
    that path: a route the preflight does not know about cannot slip through."""
    from word_mcp.core import errors, protection_gate
    from word_mcp.core.package import DocxPackage

    f = _doc(tmp_path / "p.docx")
    srv.set_document_protection(f, protection="readOnly")
    with protection_gate.dispatched_call():
        pkg = DocxPackage(f)
        pkg.root().find(".//{*}body").append(
            pkg.root().makeelement("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p"))
        pkg.mark_dirty()
        with pytest.raises(errors.SurfaceRefusal) as ei:
            pkg.save()
        assert ei.value.code == "PROTECTED"


def test_b1_section6_document_tracking_setting_turns_tracking_on(h, tmp_path):
    """A document whose
    own settings ask for tracking (w:trackRevisions) gets tracked edits unless
    the caller says track=false."""
    f = _doc(tmp_path / "t.docx")
    from word_mcp.core.package import DocxPackage, qn
    pkg = DocxPackage(f)
    settings = pkg.root("word/settings.xml")
    settings.insert(0, settings.makeelement(qn("w:trackRevisions")))
    pkg.mark_dirty("word/settings.xml")
    pkg.save(do_backup=False)
    out, err = _call(h, "word_edit", "search_and_replace", file_path=f,
                     replacements=[{"find": "Port Wren", "replace": "Eastmarch"}])
    assert not err, out
    tracked, _ = _call(h, "word_read", "get_tracked_changes", file_path=f)
    assert tracked["result"], "document asked for tracking; the edit was not tracked"
    out, err = _call(h, "word_edit", "search_and_replace", file_path=f, track=False,
                     replacements=[{"find": "second", "replace": "2nd"}])
    assert not err, out


# =========================================================================
# Real help examples
# =========================================================================

def test_e1_every_op_has_a_real_example_and_help_serves_it(h):
    from word_mcp import registry
    from word_mcp.surface import examples as ex
    assert set(ex.EXAMPLES) == set(registry.public_ops())
    for op in ("modify_table_structure", "redact_text", "apply_edits"):
        out, err, _ = h.call("word_help", {"op": op})
        assert not err, out
        assert out["example"]["args"] == ex.example_args(op), op
    out, _, _ = h.call("word_help", {"op": "modify_table_structure"})
    assert out["example"]["args"]["action"] in ("insert", "delete", "merge", "unmerge", "split")
    out, _, _ = h.call("word_help", {"op": "redact_text"})
    assert out["example"]["args"]["targets"] and out["example"]["args"]["targets"][0]["find"]
    out, _, _ = h.call("word_help", {"op": "apply_edits"})
    assert out["example"]["args"]["edits"], "apply_edits example has no edits"


# =========================================================================
# Accept the near-misses
# =========================================================================

def test_e2_near_misses_are_accepted_and_echoed(h, tmp_path):
    f = _doc(tmp_path / "n.docx")
    srv.create_table(f, [["a", "b"], ["c", "d"]])
    cases = [
        ("word_structure", "insert_list", {"items": ["x", "y"], "kind": "numbered"}, "kind"),
        ("word_structure", "insert_list", {"items": ["x"], "kind": "Bulleted"}, "kind"),
        ("word_edit", "set_paragraph_text", {"location": {"search": "A closing"},
                                             "new_text": "Closing."}, "location"),
        ("word_edit", "redact_text", {"targets": ["Port Wren"]}, "targets"),
        ("word_document", "set_watermark", {"watermark": "DRAFT"}, "watermark"),
        ("word_edit", "insert_break", {"type": "section_next_page"}, "type"),
        ("word_structure", "modify_table_structure", {"table_index": 0, "action": "insert_rows",
                                                      "at": 0}, "action"),
        ("word_document", "set_document_protection", {"protection": "Tracked_Changes"},
         "protection"),
        ("word_document", "set_document_protection", {"protection": "none"}, None),
        ("word_document", "set_document_protection", {"protection": "readOnly"}, "protection"),
        ("word_document", "set_document_protection", {"protection": "NONE"}, "protection"),
        ("word_read", "get_document_view", {"detail": "FULL"}, "detail"),
    ]
    for tool, op, args, field in cases:
        out, err = _call(h, tool, op, file_path=f, **args)
        assert not err, (op, args, out)
        if field:
            assert field in out.get("normalized_from", {}).get("args", {}), (op, out)


def test_e2_strict_on_meaning_unknown_values_still_refuse(h, tmp_path):
    f = _doc(tmp_path / "n.docx")
    out, err = _call(h, "word_structure", "insert_list", file_path=f, items=["x"],
                     kind="roman")
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    out, err = _call(h, "word_edit", "insert_paragraphs", file_path=f,
                     paragraphs=[{"text": "x"}], zz_unknown=1)
    assert err and out["error"]["code"] == "BAD_PARAMS", out


def test_s3_snake_case_protection_and_renamed_text_arguments(h, tmp_path):
    f = _doc(tmp_path / "s.docx")
    out, err = _call(h, "word_document", "set_document_protection", file_path=f,
                     protection="tracked_changes")
    assert not err and out["protection"] == "tracked_changes", out
    got, _ = _call(h, "word_read", "get_protection", file_path=f)
    assert got["edit"] == "tracked_changes", got
    _call(h, "word_document", "set_document_protection", file_path=f, protection="none")
    out, err = _call(h, "word_references", "insert_bookmark", file_path=f, name="bm",
                     at_text="Port Wren")
    assert not err, out
    out, err = _call(h, "word_media", "insert_hyperlink", file_path=f, anchor_text="hearing",
                     url="https://example.com")
    assert not err and out["normalized_from"]["args"]["anchor_text"] == "hearing", out
    from word_mcp import registry
    for name, spec in registry.public_ops().items():
        assert not {"anchor_text", "after_anchor"} & set(spec.args.model_fields), name
    out, err = _call(h, "word_structure", "insert_list", file_path=f, items=["a"],
                     kind="number", levels=[{"level": 0, "format": "lower_roman"}])
    assert not err, out


# =========================================================================
# Distinct error codes and specific hints
# =========================================================================

def test_e3_guards_answer_guard_tripped_everywhere(h, tmp_path):
    f = _doc(tmp_path / "g.docx")
    before = _sha(f)
    out, err = _call(h, "word_edit", "set_paragraph_text", file_path=f,
                     location={"paragraph": 1}, new_text="x", expect="no such words")
    assert err and out["error"]["code"] == "GUARD_TRIPPED", out
    out, err = _call(h, "word_edit", "delete_paragraphs", file_path=f, start=1, end=2,
                     expect_start="no such words")
    assert err and out["error"]["code"] == "GUARD_TRIPPED", out
    out, err = _call(h, "word_edit", "search_and_replace", file_path=f, max_replacements=1,
                     replacements=[{"find": "paragraph", "replace": "para"}])
    assert err and out["error"]["code"] == "GUARD_TRIPPED", out
    assert "did not fit this op" not in json.dumps(out)
    assert _sha(f) == before


def test_e3_engine_refusals_carry_no_generic_hint(h, tmp_path):
    f = _doc(tmp_path / "g.docx")
    out, err = _call(h, "word_structure", "insert_list", file_path=f, items=["x"], kind="roman")
    assert err and "did not fit this op" not in out["error"].get("hint", ""), out


# =========================================================================
# One usage clause in the one-liners that cost calls
# =========================================================================

def test_e4_usage_clauses_and_beta_label_are_in_the_op_lines():
    from word_mcp import registry
    from word_mcp.surface.plan import op_text
    ops = registry.public_ops()
    assert "targets: [{find, regex?}]" in op_text(ops["redact_text"])
    assert 'detail="full" shows revisions and comments' in op_text(ops["get_document_view"])
    assert "expect" in op_text(ops["set_paragraph_text"])
    assert "PAGE and NUMPAGES keep their cached values" in op_text(ops["com_refresh_fields"])
    assert op_text(ops["anonymize_for_review"]).startswith("Heuristic:")


# =========================================================================
# The clumsiness levers
# =========================================================================

def test_c1_op_names_route_exactly_and_are_echoed(h, tmp_path):
    f = _doc(tmp_path / "c.docx")
    for sent in ("InsertParagraphs", "insertParagraphs", "INSERT_PARAGRAPHS", "insert-paragraphs"):
        out, err, _ = h.call("word_edit", {"op": sent, "args": {
            "file_path": f, "paragraphs": [{"text": "x"}]}})
        assert not err, (sent, out)
        assert out["normalized_from"]["op"] == sent, out


def test_c1_no_two_names_fold_to_the_same_key():
    from word_mcp import registry
    from word_mcp.surface import normalize
    normalize.op_keys(registry.public_ops())  # raises on a collision
    released = json.loads((Path(__file__).resolve().parents[2] / "migration" /
                           "released_tools_2.2.1.json").read_text("utf-8"))["tools"]
    ops = registry.public_ops()
    for old in released:
        if old in ("enable_tools", "disable_tools"):
            continue
        assert normalize.route_op(old, ops) is not None, old


def test_c1_fuzzier_names_never_route(h, tmp_path):
    f = _doc(tmp_path / "c.docx")
    before = _sha(f)
    out, err, _ = h.call("word_edit", {"op": "insert_paragraph", "args": {
        "file_path": f, "paragraphs": [{"text": "x"}]}})
    assert err and out["error"]["code"] == "NOT_FOUND", out
    assert _sha(f) == before


def test_c2_flat_args_and_file_synonyms(h, tmp_path):
    f = _doc(tmp_path / "c.docx")
    out, err, _ = h.call("word_edit", {"op": "insert_paragraphs", "file_path": f,
                                       "paragraphs": [{"text": "flat"}]})
    assert not err and set(out["normalized_from"]["flat_args"]) == {"file_path", "paragraphs"}
    out, err, _ = h.call("word_read", {"op": "get_text", "args": {"path": f}})
    assert not err and out["normalized_from"]["args"]["path"] == f, out
    out, err, _ = h.call("word_read", {"op": "get_text", "file": f})
    assert not err, out
    out, err, _ = h.call("word_read", {"op": "get_text", "file_path": f, "bogus": 1})
    assert err and out["error"]["code"] == "BAD_PARAMS", out


def test_c3_did_you_mean_suggests_never_runs_and_never_offers_destruction(h, tmp_path):
    f = _doc(tmp_path / "c.docx")
    before = _sha(f)
    out, err, _ = h.call("word_edit", {"op": "insert_paragraph", "args": {"file_path": f}})
    assert err and out["error"]["code"] == "NOT_FOUND"
    near = out["error"]["details"]["did_you_mean"]
    assert 1 <= len(near) <= 3 and near[0]["op"] == "insert_paragraphs", near
    assert all({"op", "tool", "purpose"} <= set(n) for n in near)
    out, err, _ = h.call("word_edit", {"op": "remove_paragraph", "args": {"file_path": f}})
    names = [n["op"] for n in out["error"]["details"].get("did_you_mean", [])]
    assert not [n for n in names if any(v in n for v in ("delete", "redact", "anonymiz"))], names
    out, err, _ = h.call("word_help", {"op": "get_txt"})
    assert err and out["error"]["details"]["did_you_mean"][0]["op"] == "get_text", out
    assert _sha(f) == before


def test_c4_instructions_carry_one_worked_call_under_the_cap():
    from word_mcp import server as s
    text = s.instructions_for(s._license_policy.active())
    assert len(text) <= 2048, len(text)
    start = text.index("Example: word_edit ") + len("Example: word_edit ")
    call = json.loads(text[start:text.index("}}.", start) + 2])
    from word_mcp import registry
    spec = registry.public_ops()[call["op"]]
    spec.args.model_validate(call["args"])


def test_c5_each_tool_lists_its_most_used_ops_first():
    from word_mcp.surface import groups
    assert groups.GROUPS["word_read"][:3] == ("get_text", "get_document_view", "find_text")
    assert groups.GROUPS["word_edit"][0] == "insert_paragraphs"
    assert groups.GROUPS["word_app"][0] == "com_save_document"


# =========================================================================
# anonymize_for_review leaves author names
# =========================================================================

def _package_text(path) -> str:
    with zipfile.ZipFile(path) as zf:
        return "\n".join(zf.read(n).decode("utf-8", "replace") for n in zf.namelist()
                         if n.endswith((".xml", ".rels")))


def _reviewed(tmp_path) -> str:
    f = _doc(tmp_path / "r.docx")
    srv.set_document_properties(f, author="Rowan Vale")
    for find, rep in (("12 March", "19 March"), ("Port Wren", "Eastmarch"),
                      ("second", "2nd"), ("closing", "final")):
        srv.search_and_replace(f, [{"find": find, "replace": rep}], track=True,
                               author="Claude (Reviewer)")
    srv.manage_comment(f, "add", text="Check this date.", author="Claude (Reviewer)",
                       location={"search": {"text": "hearing"}})
    return f


def test_b3_anonymize_removes_revision_and_comment_authors_and_restores_them(h, tmp_path):
    f = _reviewed(tmp_path)
    report, _ = _call(h, "word_read", "get_revision_report", file_path=f)
    assert "Claude (Reviewer)" in json.dumps(report)
    mapping = str(tmp_path / "map.json")
    out, err = _call(h, "word_review", "anonymize_for_review", file_path=f,
                     author_names=["Claude (Reviewer)", "Rowan Vale"], mapping_path=mapping)
    assert not err, out
    assert out["changed"]["revision_authors"] >= 4 and out["changed"]["comment_authors"] == 1
    text = _package_text(f)
    for name in ("Claude (Reviewer)", "Rowan Vale"):
        assert name not in text, f"{name} still in the package"
    comments, _ = _call(h, "word_read", "get_comments", file_path=f)
    assert comments["result"][0]["author"] != "Claude (Reviewer)"
    assert comments["result"][0]["initials"] not in ("C(", "CR")
    out, err = _call(h, "word_review", "deanonymize_document", file_path=f,
                     mapping_path=mapping)
    assert not err, out
    report2, _ = _call(h, "word_read", "get_revision_report", file_path=f)
    assert report2 == {**report2, **{k: v for k, v in report.items() if k != "file"}}
    comments, _ = _call(h, "word_read", "get_comments", file_path=f)
    assert comments["result"][0]["author"] == "Claude (Reviewer)"


# =========================================================================
# Comment initials derived incorrectly
# =========================================================================

def test_b8_initials_come_from_letters_only(h, tmp_path):
    f = _doc(tmp_path / "i.docx")
    out, err = _call(h, "word_review", "manage_comment", file_path=f, action="add", text="hi",
                     author="Claude (Reviewer)", location={"search": {"text": "hearing"}})
    assert not err, out
    comments, _ = _call(h, "word_read", "get_comments", file_path=f)
    assert comments["result"][0]["initials"] == "CR", comments


# =========================================================================
# Created documents carry author "python-docx" and a stock thumbnail
# =========================================================================

def test_b4_a_new_document_has_no_library_author_thumbnail_or_legacy_part(h, tmp_path):
    f = str(tmp_path / "new.docx")
    out, err = _call(h, "word_document", "create_document", file_path=f)
    assert not err, out
    with zipfile.ZipFile(f) as zf:
        names = zf.namelist()
        core = zf.read("docProps/core.xml").decode("utf-8")
        rels = zf.read("_rels/.rels").decode("utf-8") + zf.read(
            "word/_rels/document.xml.rels").decode("utf-8")
        types = zf.read("[Content_Types].xml").decode("utf-8")
    assert "docProps/thumbnail.jpeg" not in names
    assert "word/stylesWithEffects.xml" not in names
    assert "python-docx" not in core and "python-docx" not in rels
    assert "thumbnail" not in rels and "stylesWithEffects" not in rels + types
    info, _ = _call(h, "word_read", "get_document_info", file_path=f)
    assert "python-docx" not in json.dumps(info)


# =========================================================================
# Citations and cross-references attach to the previous word
# =========================================================================

def test_b5_citation_and_cross_reference_get_a_leading_space(h, tmp_path):
    f = _doc(tmp_path / "c.docx", ["There are 4,200 volunteers in Eastmarch.",
                                   "Cost adjustments through 2026.", "(already spaced"])
    _call(h, "word_references", "manage_source", file_path=f, action="add", tag="Fenwick2024",
          source_type="Book", title="T", year="2024", authors=[{"last": "Fenwick", "first": "M"}])
    out, err = _call(h, "word_references", "insert_citation", file_path=f, tag="Fenwick2024",
                     location={"search": {"text": "4,200 volunteers"}})
    assert not err, out
    _call(h, "word_references", "insert_bookmark", file_path=f, name="bm1", at_text="Eastmarch")
    out, err = _call(h, "word_references", "insert_cross_reference", file_path=f,
                     to_bookmark="bm1", location={"search": {"text": "adjustments"}})
    assert not err, out
    out, err = _call(h, "word_references", "insert_citation", file_path=f, tag="Fenwick2024",
                     location={"search": {"text": "(already"}})
    texts = [p["text"] for p in _call(h, "word_read", "get_text", file_path=f)[0]["result"]]
    assert "volunteers (Fenwick, 2024) in Eastmarch." in texts[0], texts
    assert "adjustments # through" in texts[1], texts
    assert texts[2].startswith("(already (Fenwick, 2024)") or "( " not in texts[2], texts


# =========================================================================
# Object ops do not stamp paraIds
# =========================================================================

def test_b6_every_insert_op_leaves_no_volatile_anchor(h, tmp_path):
    import test_family_op_sweep as sw
    f = str(tmp_path / "n.docx")
    _call(h, "word_document", "create_document", file_path=f)
    _call(h, "word_edit", "insert_paragraphs", file_path=f, paragraphs=[
        {"text": "Methods", "style": "Heading1"}, {"text": "Beta paragraph for edits."},
        {"text": "Gamma closing paragraph."}])
    png = tmp_path / "i.png"
    png.write_bytes(sw.PNG_1PX)
    steps = [
        ("word_media", "insert_image", {"image_path": str(png)}),
        ("word_media", "insert_chart", {"chart_type": "bar", "data": {
            "categories": ["a"], "series": [{"name": "s", "values": [1]}]}}),
        ("word_media", "insert_equation", {"latex": "x^2"}),
        ("word_structure", "create_table", {"data": [["a", "b"]]}),
        ("word_references", "insert_caption", {"text": "A table.", "table_index": 0}),
        ("word_references", "manage_source", {"action": "add", "tag": "S1",
                                              "source_type": "Book", "title": "T",
                                              "year": "2024",
                                              "authors": [{"last": "Doe", "first": "J"}]}),
        ("word_references", "insert_reference_list", {"type": "bibliography"}),
        ("word_references", "insert_reference_list", {"type": "toc"}),
        ("word_edit", "insert_break", {"type": "section_next"}),
        ("word_edit", "insert_break", {"type": "page"}),
        ("word_structure", "insert_list", {"items": ["one", "two"]}),
        ("word_edit", "apply_edits", {"edits": [{"op": "insert", "location": {
            "search": {"text": "Gamma"}}, "markdown": "Added."}]}),
    ]
    for tool, op, args in steps:
        out, err = _call(h, tool, op, file_path=f, **args)
        assert not err, (op, out)
    view, _ = _call(h, "word_read", "get_document_view", file_path=f)
    assert view["anchor_mode"] == "paraId" and not view.get("volatile_anchors"), view
    from word_mcp.core.package import DocxPackage, qn
    pkg = DocxPackage(f)
    ids = [p.get(qn("w14:paraId")) for p in pkg.root().iter(qn("w:p"))]
    assert all(ids) and len(set(ids)) == len(ids)
    assert all(p.get(qn("w14:textId")) for p in pkg.root().iter(qn("w:p")))


def test_b6_a_never_stamped_document_is_left_as_it_was(tmp_path):
    """Stamping is for documents already in paraId mode; a foreign document
    without paraIds keeps its paragraphs untouched (stamp_anchors is the
    opt-in there)."""
    import docx
    f = tmp_path / "foreign.docx"
    d = docx.Document()
    d.add_paragraph("one")
    d.save(str(f))
    srv.insert_paragraphs(str(f), [{"text": "two"}])
    from word_mcp.core.package import DocxPackage, qn
    pkg = DocxPackage(str(f))
    assert not any(p.get(qn("w14:paraId")) for p in pkg.root().iter(qn("w:p")))


# =========================================================================
# Stale and leaking strings
# =========================================================================

def test_b7_no_engine_string_names_a_tool_that_does_not_exist(tmp_path):
    """Every string constant (docstrings aside) is scanned for the v1 tool
    names that have no 3.0 op. Allowed: batch.py's internal dispatch keys,
    an internal assertion, and explicit 'v1 <name>' history notes."""
    import ast
    import re
    from word_mcp import registry
    root = Path(srv.__file__).parent
    v1 = json.loads((Path(__file__).resolve().parents[2] / "migration" /
                     "v1_to_v2.json").read_text("utf-8"))
    old = {n for n in v1.get("tools", v1) if n not in registry.public_ops()}
    old |= {"enable_tools", "disable_tools"}
    hits = []
    for path in sorted(root.rglob("*.py")):
        rel = path.relative_to(root).as_posix()
        if rel in ("ops/batch.py", "ops/preview.py", "surface/normalize.py"):
            continue
        tree = ast.parse(path.read_text("utf-8"))
        docs = {id(n.body[0].value) for n in ast.walk(tree)
                if isinstance(n, (ast.Module, ast.FunctionDef, ast.ClassDef, ast.AsyncFunctionDef))
                and n.body and isinstance(n.body[0], ast.Expr)
                and isinstance(n.body[0].value, ast.Constant)}
        for node in ast.walk(tree):
            if isinstance(node, ast.Constant) and isinstance(node.value, str) \
                    and id(node) not in docs:
                for name in old:
                    if rel == "ops/workflows.py" and name in ("enable_tools", "disable_tools"):
                        continue  # the migrate-from-v2 recipe says they are gone
                    for m in re.finditer(r"\b" + re.escape(name) + r"\b", node.value):
                        if not node.value[max(0, m.start() - 3):m.start()].endswith("v1 "):
                            hits.append(f"{rel}:{node.lineno} {name}")
    assert hits == [], hits


def test_b7_accessibility_fix_names_the_3_0_op(h, tmp_path):
    import test_family_op_sweep as sw
    f = _doc(tmp_path / "a.docx")
    png = tmp_path / "i.png"
    png.write_bytes(sw.PNG_1PX)
    _call(h, "word_media", "insert_image", file_path=f, image_path=str(png))
    out, err = _call(h, "word_read", "validate", file_path=f, checks=["accessibility"])
    assert not err, out
    text = json.dumps(out)
    assert "set_image_alt_text" not in text and "set_image" in text


def test_b7_recipes_promise_nothing_and_migrate_from_v2_covers_every_released_tool(h):
    out, err = _call(h, "word_read", "get_workflows", task="comment-partner")
    assert not err and "v2.1" not in json.dumps(out), out
    out, err = _call(h, "word_read", "get_workflows", task="migrate-from-v2")
    assert not err, out
    released = json.loads((Path(__file__).resolve().parents[2] / "migration" /
                           "released_tools_2.2.1.json").read_text("utf-8"))["tools"]
    olds = {row["old"] for row in out["map"]}
    assert set(released) <= olds, sorted(set(released) - olds)
    from word_mcp.surface import groups
    for row in out["map"]:
        if row["op"] is not None:
            assert row["op"] in groups.GROUPS[row["tool"]], row
    by_old = {row["old"]: row for row in out["map"]}
    assert by_old["insert_bookmark"]["changed"]["anchor_text"] == "at_text"


def test_b7_messages_name_the_right_argument_and_recovery(h, tmp_path):
    f = _doc(tmp_path / "m.docx")
    out, err = _call(h, "word_document", "set_document_protection", file_path=f,
                     protection="locked")
    assert err and "protection must be one of" in out["error"]["message"], out
    out, err = _call(h, "word_review", "manage_comment", file_path=f, action="delete",
                     comment_id="99")
    if err and out["error"]["code"] == "NOT_FOUND":
        assert "get_comments" in out["error"]["hint"], out
    missing = str(tmp_path / "absent.docx")
    out, err = _call(h, "word_read", "get_outline", file_path=missing)
    assert err and out["error"]["code"] == "NOT_FOUND"
    assert "get_outline" not in out["error"]["hint"] and "path" in out["error"]["hint"], out


def test_b7_locked_view_header_names_the_real_file(tmp_path):
    f = _doc(tmp_path / "real-name.docx")
    pkg = srv._disk_snapshot_pkg(f)
    from word_mcp.ops import view
    out = view.get_document_view(pkg)
    assert "real-name.docx" in out["view"].splitlines()[0]
    assert "locsnap" not in out["view"]


# =========================================================================
# Refusal classes seen with weaker models
# =========================================================================

def test_wrong_tool_runs_when_the_tool_promises_no_less(h, tmp_path):
    f = _doc(tmp_path / "w.docx")
    out, err, _ = h.call("word_app", {"op": "com_word_status", "args": {}})
    assert not err and out["normalized_from"]["tool"] == "word_app", out
    out, err, _ = h.call("word_structure", {"op": "insert_break", "args": {
        "file_path": f, "type": "page"}})
    assert not err and out["normalized_from"]["tool"] == "word_structure", out
    before = _sha(f)
    out, err, _ = h.call("word_read", {"op": "insert_paragraphs", "args": {
        "file_path": f, "paragraphs": [{"text": "x"}]}})
    assert err and out["error"]["code"] == "BAD_PARAMS", out
    assert out["error"]["details"]["tool"] == "word_edit"
    assert _sha(f) == before


def test_toc_spellings_and_formatting_keys(h, tmp_path):
    f = str(tmp_path / "t.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Title"}, {"text": "Methods", "style": "Heading1"},
                              {"text": "Body text."}])
    out, err = _call(h, "word_references", "insert_reference_list", file_path=f, type="TOC",
                     heading_levels="1-2", location={"paragraph": 0})
    assert not err, out
    out, err = _call(h, "word_format", "format_text", file_path=f, find="Body",
                     formatting={"fontSize": 14, "Bold": True})
    assert not err and out["normalized_from"]["args"]["formatting"] == {
        "fontSize": 14, "Bold": True}, out


def test_paragraph_position_is_explained_where_it_is_read():
    from word_mcp.surface import copy
    assert "AFTER paragraph 2" in copy.LOCATION_HELP
    assert "goes after paragraph N" in copy.WORD_PARAGRAPH_NUMBERING
    assert '"location": {"paragraph": 0}' in copy.INSTRUCTIONS


def test_a_caption_can_target_an_image(h, tmp_path):
    import test_family_op_sweep as sw
    f = _doc(tmp_path / "f.docx", ["Intro.", "After the figure."])
    png = tmp_path / "i.png"
    png.write_bytes(sw.PNG_1PX)
    _call(h, "word_media", "insert_image", file_path=f, image_path=str(png),
          location={"paragraph": 0})
    out, err = _call(h, "word_references", "insert_caption", file_path=f, image_id=0,
                     label="Figure", text="The picture.")
    assert not err, out
    from word_mcp.core.package import DocxPackage, qn
    pkg = DocxPackage(f)
    paras = list(pkg.body().iter(qn("w:p")))
    img = next(i for i, p in enumerate(paras) if p.find(".//" + qn("w:drawing")) is not None)
    cap_text = "".join(t.text or "" for t in paras[img + 1].iter(qn("w:t")))
    assert cap_text.startswith("Figure") and "The picture." in cap_text, cap_text


# =========================================================================
# Stray empty paragraph after create_table
# =========================================================================

def test_b9_no_empty_paragraph_between_a_table_and_the_next_text(h, tmp_path):
    f = _doc(tmp_path / "t.docx", ["Findings", "Body after the table."])
    out, err = _call(h, "word_structure", "create_table", file_path=f, data=[["a", "b"]],
                     location={"search": {"text": "Findings"}})
    assert not err, out
    texts = [p["text"] for p in _call(h, "word_read", "get_text", file_path=f)[0]["result"]]
    assert texts == ["Findings", "Body after the table."], texts
    out, err = _call(h, "word_structure", "create_table", file_path=f, data=[["c", "d"]])
    from word_mcp.core.package import DocxPackage, qn
    body = DocxPackage(f).body()
    kinds = [c.tag.rsplit("}", 1)[-1] for c in body]
    assert kinds[-2:] == ["p", "sectPr"], kinds  # a table at the end keeps its paragraph


# =========================================================================
# structured_diff misaligns around non-text paragraphs
# =========================================================================

def test_b10_an_inserted_image_is_one_insertion_and_the_body_is_unchanged(h, tmp_path):
    import shutil
    import test_family_op_sweep as sw
    old = _hdoc(tmp_path / "old.docx", "Findings", ["The body text under findings.",
                                                     "Another paragraph."])
    new = str(tmp_path / "new.docx")
    shutil.copyfile(old, new)
    png = tmp_path / "i.png"
    png.write_bytes(sw.PNG_1PX)
    _call(h, "word_media", "insert_image", file_path=new, image_path=str(png),
          location={"after_heading": {"text": "Findings"}})
    out, err = _call(h, "word_read", "structured_diff", old_path=old, new_path=new)
    assert not err, out
    assert out["modified"] == [] and out["deleted"] == [], out
    assert len(out["inserted"]) == 1 and out["inserted"][0]["text"].startswith("[image"), out


# =========================================================================
# Say when the view hides things
# =========================================================================

def test_e5_view_names_what_it_hides_and_shows_objects_links_and_toc(h, tmp_path):
    import test_family_op_sweep as sw
    f = _hdoc(tmp_path / "v.docx", "Methods", ["body text here"])
    srv.insert_reference_list(f, "toc", location={"paragraph": 0})
    png = tmp_path / "i.png"
    png.write_bytes(sw.PNG_1PX)
    srv.insert_image(f, str(png))
    srv.insert_chart(f, "bar", {"categories": ["a"], "series": [{"name": "s", "values": [1]}]})
    srv.insert_equation(f, "S=D+C")
    srv.insert_hyperlink(f, "body", "https://example.com")
    srv.search_and_replace(f, [{"find": "text", "replace": "words"}], track=True)
    srv.manage_comment(f, "add", text="c", location={"search": {"text": "here"}})
    view = _call(h, "word_read", "get_document_view", file_path=f)[0]["view"]
    assert 'Not shown: 2 revisions, 1 comment (use detail="full").' in view, view
    for want in ("[TOC]", "[image", "[chart: bar]", "[equation: S=D+C]",
                 "[body](https://example.com)"):
        assert want in view, (want, view)
    full = _call(h, "word_read", "get_document_view", file_path=f, detail="full")[0]["view"]
    assert "[TOC]" in full and "Not shown" not in full and "[c0]" in full


def test_e5_comment_marker_inside_a_tracked_insertion(h, tmp_path):
    f = _doc(tmp_path / "c.docx", ["Alpha beta gamma."])
    srv.search_and_replace(f, [{"find": "beta", "replace": "delta"}], track=True)
    srv.manage_comment(f, "add", text="why", location={"search": {"text": "delta"}})
    full = _call(h, "word_read", "get_document_view", file_path=f, detail="full")[0]["view"]
    assert "[c0]" in full, full


# =========================================================================
# Automatic snapshot before destructive ops
# =========================================================================

@pytest.mark.parametrize("tool,op,args", [
    ("word_edit", "redact_text", {"targets": [{"find": "Port Wren"}]}),
    ("word_review", "resolve_revisions", {"action": "accept"}),
    ("word_review", "prepare_for_submission", {}),
    # a call that changes nothing writes nothing, so the
    # name must be one the fixture holds (its tracked change is signed
    # "Reviewer"; with no author a write signs with the user's
    # own name, so the fixture names its author).
    ("word_review", "anonymize_for_review", {"author_names": ["Reviewer"]}),
    ("word_document", "set_document_protection", {"protection": "comments"}),
])
def test_b11_destructive_ops_name_a_snapshot_that_restores_after_later_edits(
        h, tmp_path, tool, op, args):
    f = _doc(tmp_path / "d.docx")
    srv.search_and_replace(f, [{"find": "second", "replace": "2nd"}], track=True,
                           author="Reviewer")
    before = _call(h, "word_read", "get_text", file_path=f)[0]["result"]
    if op == "anonymize_for_review":
        args = {**args, "mapping_path": str(tmp_path / "m.json")}
    out, err = _call(h, tool, op, file_path=f, **args)
    assert not err, out
    label = out.get("snapshot")
    assert label and label.startswith(f"pre-{op} "), out
    if op == "set_document_protection":
        _call(h, "word_document", "set_document_protection", file_path=f, protection="none")
    for i in range(3):
        o, e = _call(h, "word_edit", "insert_paragraphs", file_path=f,
                     paragraphs=[{"text": f"later edit {i}"}])
        assert not e, o
    listed, _ = _call(h, "word_document", "manage_backups", action="list", file_path=f)
    assert label in [s["label"] for s in listed["snapshots"]], listed
    out, err = _call(h, "word_document", "manage_backups", action="restore", file_path=f,
                     source=label)
    assert not err, out
    after = _call(h, "word_read", "get_text", file_path=f)[0]["result"]
    assert after == before


# =========================================================================
# Size guard on unscoped views
# =========================================================================

def test_e6_an_oversized_unscoped_view_returns_the_outline_with_sizes(h, tmp_path):
    from word_mcp.ops import view
    f = str(tmp_path / "big.docx")
    srv.create_document(f)
    para = "This sentence is here to make a long document for the size guard. " * 3
    body = []
    for chapter in range(1, 5):
        body.append({"text": f"Chapter {chapter}", "style": "Heading1"})
        body += [{"text": para} for _ in range(int(view.VIEW_GUARD_TOKENS * 4 / len(para) / 3))]
    srv.insert_paragraphs(f, body)
    out, err = _call(h, "word_read", "get_document_view", file_path=f)
    assert not err and out.get("too_large") is True, str(out)[:300]
    assert out["approx_tokens"] > view.VIEW_GUARD_TOKENS
    assert "Chapter 3" in out["view"] and "tokens)" in out["view"]
    assert len(out["view"]) < 4000
    out, err = _call(h, "word_read", "get_document_view", file_path=f,
                     scope={"outline": "2"})
    assert not err and not out.get("too_large") and "Chapter 2" in out["view"]


# =========================================================================
# Report the token bill in get_server_info
# =========================================================================

def test_e7_server_info_reports_the_token_bill_within_2_percent_of_the_wire():
    import importlib.util
    spec = importlib.util.spec_from_file_location(
        "measure_surface", Path(__file__).resolve().parents[2] / "scripts" / "measure_surface.py")
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    wire = m.measure()["approx_tokens"]
    reported = srv.get_server_info()["surface"]["approx_active_tokens"]
    assert abs(reported - wire) <= 0.02 * wire, (reported, wire)


def test_b10_image_plus_an_edit_beside_it_pairs_the_body_by_similarity(h, tmp_path):
    """The reported symptom: with the body paragraph also edited, the old
    positional pairing matched the body to the new (empty) image paragraph,
    "modified" to an empty string, and reported the body text as inserted."""
    import shutil
    import test_family_op_sweep as sw
    old = _hdoc(tmp_path / "old.docx", "Findings", ["The body text under findings."])
    new = str(tmp_path / "new.docx")
    shutil.copyfile(old, new)
    png = tmp_path / "i.png"
    png.write_bytes(sw.PNG_1PX)
    _call(h, "word_media", "insert_image", file_path=new, image_path=str(png),
          location={"after_heading": {"text": "Findings"}})
    srv.search_and_replace(new, [{"find": "under findings", "replace": "under the findings"}])
    out, err = _call(h, "word_read", "structured_diff", old_path=old, new_path=new)
    assert not err, out
    assert len(out["modified"]) == 1 and "under the findings" in out["modified"][0]["new_text"]
    assert [i["text"][:6] for i in out["inserted"]] == ["[image"], out
    assert out["deleted"] == [], out
