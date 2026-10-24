"""The release gate runs, a refused owner-test build leaves
nothing, and the hint a caller receives over stdio is the one the
hint table holds, copy.py first.
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest
import yaml

import family_harness as fh
from word_mcp import envelope
from word_mcp import server as srv
from word_mcp.surface import copy as copy_mod

ROOT = Path(__file__).resolve().parents[2]
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


# ------------------------------------ the release gate in the publish workflow


def _publish_jobs() -> dict:
    return yaml.safe_load((ROOT / ".github/workflows/publish.yml").read_text("utf-8"))["jobs"]


def _needs(job: dict) -> set[str]:
    needs = job.get("needs") or []
    return {needs} if isinstance(needs, str) else set(needs)


def _upstream(jobs: dict, name: str) -> set[str]:
    seen, todo = set(), [name]
    while todo:
        for dep in _needs(jobs[todo.pop()]):
            if dep not in seen:
                seen.add(dep)
                todo.append(dep)
    return seen


def test_no_release_reaches_pypi_without_the_public_copy_gate():
    """publish (the PyPI upload) depends, through build, on a job that runs
    the public_copy tests with KS4W_RELEASE_GATE=1 and fails when any of
    them fails, is skipped, or none ran."""
    jobs = _publish_jobs()
    gates = []
    for name, job in jobs.items():
        for step in job.get("steps", []):
            env = step.get("env") or {}
            run = step.get("run") or ""
            if str(env.get("KS4W_RELEASE_GATE")) == "1" and "-m public_copy" in run:
                gates.append((name, run))
    assert gates, "no publish.yml job runs the public_copy tests with KS4W_RELEASE_GATE=1"
    gate_jobs = {name for name, _ in gates}
    # One job per distribution: EVERY job that calls the PyPI publish action must
    # have the gate upstream of it.
    publishers = [n for n, j in jobs.items() if any(
        str(s.get("uses", "")).startswith("pypa/gh-action-pypi-publish")
        for s in j.get("steps", []))]
    assert publishers, "publish.yml has no PyPI publishing job"
    for name in publishers:
        assert gate_jobs & _upstream(jobs, name), (
            f"the PyPI publish job {name} does not depend on the public_copy gate job")
    for _name, run in gates:
        assert "skipped" in run and "tests == 0" in run, (
            "the gate must fail closed: on a skip and on zero tests as well as on a failure")


def test_the_gate_command_runs_the_public_copy_tests_instead_of_skipping_them(tmp_path):
    """With KS4W_RELEASE_GATE=1 the public_copy tests are collected and RUN
    (whatever their outcome today); without it they are skipped. A gate that
    silently skips would pass the fail-closed check only by luck."""
    xml = tmp_path / "gate.xml"
    env = {**os.environ, "KS4W_RELEASE_GATE": "1", "PYTHONDONTWRITEBYTECODE": "1"}
    subprocess.run([sys.executable, "-X", "utf8", "-m", "pytest", "tests/unit", "-q",
                    "-p", "no:cacheprovider", "-p", "no:randomly", "-m", "public_copy",
                    f"--junitxml={xml}"], cwd=ROOT, env=env, capture_output=True,
                   stdin=subprocess.DEVNULL, creationflags=NO_WINDOW, timeout=600)
    suite = ET.parse(xml).getroot()
    suite = suite if suite.tag == "testsuite" else suite.find("testsuite")
    assert int(suite.get("tests")) >= 4
    assert int(suite.get("skipped")) == 0


# -------------------------------------------- a refused build leaves no output


def _tracked_tree(dest: Path) -> None:
    """The worktree's tracked files (their current content) under dest."""
    names = subprocess.run(["git", "ls-files", "-z"], cwd=ROOT, capture_output=True,
                           check=True, creationflags=NO_WINDOW).stdout.decode().split("\0")
    for name in filter(None, names):
        src = ROOT / name
        if src.is_file():
            target = dest / name
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, target)


@pytest.mark.timeout(900)
def test_a_refused_owner_test_build_removes_what_it_wrote(tmp_path):
    """A test against the real copy.py needs an unfilled slot there,
    so it skips once the copy is filled. This one unfills a slot in a copy of
    the tree, builds with --owner-test, and requires the refusal AND an
    output folder with nothing left in it."""
    tree = tmp_path / "tree"
    _tracked_tree(tree)
    cp = tree / "src" / "word_mcp" / "surface" / "copy.py"
    text = cp.read_text("utf-8")
    anchor = "def slots_in(text: str) -> bool:"
    assert anchor in text
    cp.write_text(text.replace(anchor, 'UNFILLED_FOR_TEST = _slot("a fact")\n\n\n' + anchor),
                  "utf-8")
    out = tmp_path / "out"
    res = subprocess.run(
        [sys.executable, "-X", "utf8", str(tree / "scripts" / "build_editions.py"),
         "--edition", "community", "--output", str(out), "--release-date", "2026-10-01",
         "--owner-test"],
        capture_output=True, text=True, stdin=subprocess.DEVNULL, cwd=tree,
        creationflags=NO_WINDOW, timeout=850)
    said = res.stderr + res.stdout
    assert res.returncode != 0 and "owner-test ship gate refused" in said, said[-2000:]
    assert "1 unfilled copy slot" in said, said[-2000:]
    left = sorted(p.name for p in out.rglob("*")) if out.exists() else []
    assert left == [], f"a refused build left files behind: {left}"


# ------------------------------------------------------ every hint on the wire


def test_every_hint_a_caller_can_receive_is_the_tables_over_stdio(tmp_path):
    """One stdio session reaching each code the server can be driven to
    without Word; the hint on the wire is exactly the table's (copy.py
    first), or the raise site's own for the two refusals that set their own hint."""
    doc = tmp_path / "h.docx"
    srv.create_document(str(doc))
    srv.insert_paragraphs(str(doc), [{"text": "Twice here."}, {"text": "Twice here."}])
    junk = tmp_path / "junk.docx"
    junk.write_bytes(b"this is not a zip")
    d = str(doc)
    cases = [
        # a missing file gets its own hint, not "re-run get_outline".
        ("NOT_FOUND", envelope.MISSING_FILE_HINT, ("word_read", {"op": "get_text",
                                           "args": {"file_path": str(tmp_path / "no.docx")}})),
        ("NOT_FOUND", copy_mod.UNKNOWN_OP_HINT, ("word_read", {"op": "no_such_op", "args": {}})),
        ("AMBIGUOUS_LOCATION", None, ("word_edit", {"op": "set_paragraph_text", "args": {
            "file_path": d, "location": {"search": {"text": "Twice here."}},
            "new_text": "x"}})),
        ("STALE_ANCHOR", None, ("word_edit", {"op": "set_paragraph_text", "args": {
            "file_path": d, "location": {"anchor": "beef"}, "new_text": "x"}})),
        ("RANGE_OUT_OF_BOUNDS", None, ("word_edit", {"op": "delete_paragraphs", "args": {
            "file_path": d, "range": {"start": {"paragraph": 1}, "end": {"paragraph": 0}}}})),
        ("CONFLICT", None, ("word_document", {"op": "create_document",
                                              "args": {"file_path": d}})),
        ("UNSUPPORTED_CONTENT", None, ("word_read", {"op": "get_text",
                                                     "args": {"file_path": str(junk)}})),
        ("BAD_PARAMS", None, ("word_read", {"op": "get_text", "args": {"file_path": d,
                                                                       "nope": 1}})),
    ]
    if os.name == "nt":
        cases.append(("BAD_PARAMS", envelope.BAD_PATH_HINT, ("word_document", {
            "op": "create_document", "args": {"file_path": str(tmp_path / 'bad"<>.docx')}})))
    res = fh.stdio_session([c for _, _, c in cases])
    for (code, hint, _call), r in zip(cases, res["results"]):
        err = json.loads(r["text"]).get("error") or {}
        assert r["is_error"], (code, r["text"][:300])
        assert err.get("code") == code, (code, r["text"][:300])
        assert err.get("hint") == (hint or envelope.HINTS[code]), (code, err.get("hint"))
    # NOT_AVAILABLE, from a forbidding launch setting
    res = fh.stdio_session([("word_read", {"op": "get_text", "args": {"file_path": d}})],
                           env={"KS4W_FORBID": "get_text"})
    err = json.loads(res["results"][0]["text"])["error"]
    assert err["code"] == "NOT_AVAILABLE" and err["hint"] == envelope.HINTS["NOT_AVAILABLE"]


def test_the_shipped_hints_name_each_op_with_its_tool():
    """The two shipped hints that name ops now say which tool holds them."""
    assert "word_read get_document_view" in envelope.HINTS["NOT_FOUND"]
    assert "word_read get_document_view" in envelope.HINTS["STALE_ANCHOR"]
    assert "word_app com_save_document" in envelope.HINTS["STALE_ANCHOR"]
