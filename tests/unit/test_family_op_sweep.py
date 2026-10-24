"""The op sweep: EVERY registered op, once, through its tool,
over the real stdio server, on a canary fixture.

1. Each op either succeeds or refuses with an allowed STATE code. BAD_PARAMS
   or INTERNAL_ERROR from the sweep's own arguments fails the test ("the
   sweep cannot exercise this op; give it an example"). MUST_SUCCEED ops
   must not refuse at all.
2. No canary token appears in any refusal's hint or code, or on stderr.
   Whether canary text appears in a SUCCESS payload is recorded per op (the
   baseline map, printed for the report), never asserted: these
   products have no untrusted-content envelope (waived).
3. Output guard: every op that writes a new output file refuses when the
   output is the source document itself or one of its backup slots, and the
   source is byte-identical afterwards.
4. No user Word is ever reached: the whole sweep runs under the hidden-Word
   guard (hidden_word.guard), so the live_ ops can only see documents under
   the sweep's own folder (none is open, so they refuse APP_NOT_RUNNING, an
   allowed state), and the com_ ops start their own private hidden Word.

Each op runs on its own fresh copy of the fixture, so no op's edit changes
what the next one sees.
"""

from __future__ import annotations

import base64
import hashlib
import json
import os
import shutil
import sys
from pathlib import Path

import pytest

import family_harness as fh
import hidden_word as hw
from word_mcp import registry
from word_mcp import server as srv
from word_mcp.surface import groups

CANARY = "CANARYZX7"

#: Refusals that describe the document's or the machine's STATE, not the
#: sweep's arguments.
READER_OK_REFUSALS = frozenset({"NOT_FOUND", "APP_NOT_RUNNING", "APP_BUSY",
                                "UNSUPPORTED_CONTENT", "RANGE_OUT_OF_BOUNDS"})
WRITER_OK_REFUSALS = READER_OK_REFUSALS | frozenset({
    "CONFLICT", "DOCUMENT_LOCKED", "VALIDATION_FAILED", "AMBIGUOUS_LOCATION",
    "PROTECTED_VIEW", "APP_BLOCKED"})

#: Per-op BAD_PARAMS refusals the sweep would accept as state. EMPTY, and
#: pinned empty (tests/unit/test_family_surface_regressions.py): the four ops
#: that used to be listed here (the Zotero pair, set_form_fields and
#: deanonymize_document) are swept to SUCCESS with in-repo fixtures (a
#: synthetic Zotero database, a form-field document, a mapping written by
#: anonymize_for_review), see PREPARE and FIXTURE_MUST_SUCCEED below.
STATE_REFUSALS_BY_OP: dict[str, str] = {}

MUST_SUCCEED = frozenset({"create_document", "get_document_view", "get_server_info",
                          "get_workflows", "get_document_info", "get_text"})

PNG_1PX = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")

#: op -> args: the product's own word_help examples.
#: The sweep runs exactly these, so an example that stops working fails
#: here. "{doc}" is the op's own copy of the fixture, "{other}" a second copy,
#: "{out}" a fresh output path, "{dir}" a fresh folder, "{png}" an image,
#: "{csv}" a CSV, "{absent_pdf}" a PDF made by nobody.
from word_mcp.surface import examples as _examples  # noqa: E402

SWEEP_ARGS: dict[str, dict] = _examples.EXAMPLES
NO_FILE = _examples.NO_FILE


#: Ops whose success needs state the fixture does not carry, made before the
#: session on that op's own copy: deanonymize_document reverses a real
#: anonymize_for_review, whose mapping lands at {out_json}.
PREPARE = {
    "deanonymize_document": lambda m: srv.anonymize_for_review(
        m["doc"], ["Sweep Author"], mapping_path=m["out_json"]),
}

#: Ops that must SUCCEED in the sweep because PREPARE or an in-repo fixture
#: gives them what they read: no refusal of any code is accepted.
FIXTURE_MUST_SUCCEED = frozenset({"search_zotero_library", "insert_zotero_citation",
                                  "set_form_fields", "deanonymize_document"})


def _form_fixture(path: Path) -> None:
    """The sweep fixture plus legacy and modern form fields (the business
    bundle's fixture, test_business_bundle._FORM_XML)."""
    import test_business_bundle as tb
    from word_mcp.core.package import DocxPackage
    _fixture(path)
    pkg = DocxPackage(str(path))
    tb._append_body_xml(pkg, tb._FORM_XML)
    pkg.save(do_backup=False)


#: writers of NEW files and the argument that names the output.
OUTPUT_ARGS = {"copy_document": "dest_path", "export_table": "output_path",
               "com_export_pdf": "pdf_path", "com_import_pdf": "output_path",
               "com_multi_document": "output_path", "com_save_document": "output_path"}


def _fixture(path: Path) -> None:
    srv.create_document(str(path), title=f"Sweep {CANARY}")
    srv.insert_paragraphs(str(path), [
        {"text": f"Title {CANARY}"},
        {"text": "Methods", "style": "Heading1"},
        {"text": f"Alpha {CANARY} paragraph."},
        {"text": "Beta paragraph for edits."},
        {"text": "Gamma closing paragraph."},
    ])
    srv.create_table(str(path), [["h1", f"h2 {CANARY}"], ["b", "a"], ["a", "b"]])
    srv.set_header_footer(str(path), "header", f"Header {CANARY}")
    srv.manage_comment(str(path), "add", text=f"Comment {CANARY}",
                       location={"search": {"text": "Gamma"}})
    srv.manage_note(str(path), "insert", text=f"Note {CANARY}",
                    location={"search": {"text": "Gamma"}})
    srv.insert_bookmark(str(path), "sweep_bm", "Gamma")
    srv.set_document_properties(str(path), title=f"Props {CANARY}", author="Sweep Author")
    srv.manage_source(str(path), "add", "SweepFix2026", source_type="Book", title="Fixture Book",
                      year="2026", authors=[{"last": "Roe", "first": "Ann"}])
    srv.insert_content_control(str(path), "sweep_cc", "Gamma")


def _sub(value, m: dict):
    return _examples.substitute(value, m)


@pytest.mark.hidden_word
@pytest.mark.skipif(not hw.word_available(), reason="COM ops need Word installed")
# 113 ops over one stdio session, eight of which start a private Word each:
# about a minute standalone, several on a loaded machine.
@pytest.mark.timeout(1800)
def test_every_op_once_through_its_tool(tmp_path):
    assert set(SWEEP_ARGS) == set(registry.public_ops()), (
        "the sweep cannot exercise these ops; give them an example: "
        f"{sorted(set(registry.public_ops()) - set(SWEEP_ARGS))}")
    base = tmp_path / "base.docx"
    _fixture(base)
    png = tmp_path / "img.png"
    png.write_bytes(PNG_1PX)
    csv = tmp_path / "rows.csv"
    csv.write_text("h1,h2\nx,y\n", encoding="utf-8")
    import test_zotero_stylefind as tz
    zdb = tz._make_zotero_db(str(tmp_path / "zotero.sqlite"))
    form_base = tmp_path / "form_base.docx"
    _form_fixture(form_base)
    calls, maps = [], {}
    for op in registry.public_ops():
        d = tmp_path / op
        d.mkdir()
        doc, other, form = d / "doc.docx", d / "other.docx", d / "form.docx"
        shutil.copyfile(base, doc)
        shutil.copyfile(base, other)
        shutil.copyfile(form_base, form)
        m = {"doc": str(doc), "other": str(other), "out": str(d / "out.docx"),
             "out_csv": str(d / "out.csv"), "out_pdf": str(d / "out.pdf"),
             "out_json": str(d / "map.json"), "dir": str(d / "outdir"), "png": str(png),
             "csv": str(csv), "absent": str(d / "absent.sqlite"),
             "absent_pdf": str(d / "absent.pdf"), "zdb": str(zdb), "form": str(form)}
        (d / "outdir").mkdir()
        if op in PREPARE:
            PREPARE[op](m)
        args = _sub(SWEEP_ARGS[op], m)
        if op not in NO_FILE and "file_path" not in args:
            args["file_path"] = str(doc)
        maps[op] = m
        calls.append((registry.REGISTRY[op].group, {"op": op, "args": args}))
    with hw.guard(tmp_path):
        res = fh.stdio_session(calls, timeout=1800,
                               env={"KS4W_TEST_ROT_ROOT": str(tmp_path)})
    bad, canary_in_success = [], {}
    for (tool, call), r in zip(calls, res["results"]):
        op = call["op"]
        body = json.loads(r["text"])
        spec = registry.REGISTRY[op]
        if r["is_error"]:
            err = body.get("error", {})
            code = err.get("code")
            ok = WRITER_OK_REFUSALS if spec.writes else READER_OK_REFUSALS
            frag = STATE_REFUSALS_BY_OP.get(op)
            if frag and code == "BAD_PARAMS" and frag in err.get("message", ""):
                pass
            elif op in MUST_SUCCEED or op in FIXTURE_MUST_SUCCEED or code not in ok:
                bad.append(f"{op}: {code}: {err.get('message', '')[:160]}")
            assert CANARY not in (err.get("hint") or "") and CANARY not in (code or ""), op
        else:
            canary_in_success[op] = CANARY in r["text"]
    assert CANARY not in res["stderr"], "a canary reached stderr"
    print("\nDG10_BASELINE " + json.dumps(canary_in_success, sort_keys=True))
    assert bad == [], "\n".join(bad)


#: The guard's own words (core/safesave.refuse_protected_output). Each output-guard
#: case asserts the GUARD refused, not merely that something did:
#: the arguments below would otherwise pass every other check and
#: reach Word or the disk, so with the guard removed each case goes red.
GUARD_SOURCE = "the output is the source document itself"
GUARD_BACKUP = "inside a backup folder"

#: Minimal bytes that pass import_pdf's %PDF- magic check.
FAKE_PDF = b"%PDF-1.4\n%%EOF\n"


@pytest.mark.parametrize("op", sorted(OUTPUT_ARGS))
def test_dg12_outputs_never_overwrite_the_source_or_its_backups(op, tmp_path, monkeypatch):
    """Every new-file writer, given the source itself or a backup slot as its
    output, is refused BY THE OUTPUT GUARD before Word is started or the disk
    is touched, and the source stays byte-identical. com_import_pdf's source
    is the PDF, so for it the .docx is not a source: that case is refused by
    the existing-output check; copy_document refuses its own source with its
    self-copy message (test_merge_regressions). For those two the backup
    slots are the guard's cases."""
    from word_mcp.com import bridge, convert
    from word_mcp.core import safesave

    def no_word(*a, **k):
        raise AssertionError("Word was reached: the output guard did not fire")
    monkeypatch.setattr(bridge, "_word", no_word)
    monkeypatch.setattr(convert, "_word", no_word)
    doc = tmp_path / "src.docx"
    _fixture(doc)
    srv.insert_paragraphs(str(doc), [{"text": "one more edit, so a prev slot exists"}])
    other = tmp_path / "other.docx"
    _fixture(other)
    pdf = tmp_path / "in.pdf"
    pdf.write_bytes(FAKE_PDF)
    slots = sorted(p for p in safesave.slot_dir(str(doc)).glob("*.docx"))
    assert slots, "the fixture should have backup slots"
    h = fh.start()
    before = hashlib.sha256(doc.read_bytes()).hexdigest()
    for target in [doc, *slots]:
        args = {OUTPUT_ARGS[op]: str(target)}
        if op == "export_table":
            args.update(file_path=str(doc), table_index=0)
        elif op == "com_import_pdf":
            args["pdf_path"] = str(pdf)
        elif op == "com_multi_document":
            args.update(action="compare", files=[str(doc), str(other)])
        elif op == "com_save_document":
            args.update(file_path=str(doc), password="pw")
        else:
            args["file_path"] = str(doc)
        out, err, _ = h.call(registry.REGISTRY[op].group, {"op": op, "args": args})
        assert err, (op, target, out)
        message = out["error"]["message"]
        if target != doc:
            want = GUARD_BACKUP
        elif op == "com_import_pdf":
            want = "output already exists"
        elif op == "copy_document":
            want = "same file"  # its own self-copy refusal, pinned by the field-test fixes
        else:
            want = GUARD_SOURCE
        assert want in message, (op, target.name, message)
        assert hashlib.sha256(doc.read_bytes()).hexdigest() == before, (op, target)
