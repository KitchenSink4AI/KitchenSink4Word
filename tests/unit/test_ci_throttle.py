"""The CI throttle (the org's Actions minutes ran out): tests.yml runs ONE
windows leg and ONE ubuntu leg on the newest Python
for every push and pull request. The full matrix (every supported Python on
both operating systems) runs only when asked for by hand (workflow_dispatch
with full: true) or for a release-candidate tag, never on a plain push. No
macOS legs. A top-level concurrency block cancels a superseded run.
"""

from __future__ import annotations

import re
import tomllib
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[2]
WF = ROOT / ".github" / "workflows"


def _load(name: str) -> dict:
    data = yaml.safe_load((WF / name).read_text("utf-8"))
    # PyYAML reads the bare key `on` as True
    if True in data and "on" not in data:
        data["on"] = data.pop(True)
    return data


def _supported() -> list[str]:
    meta = tomllib.loads((ROOT / "pyproject.toml").read_text("utf-8"))
    return sorted((c.rsplit(":: ", 1)[1] for c in meta["project"]["classifiers"]
                   if re.fullmatch(r"Programming Language :: Python :: 3\.\d+", c)),
                  key=lambda v: tuple(map(int, v.split("."))))


def _lists(expr: str) -> list[list[str]]:
    return [yaml.safe_load(m) for m in re.findall(r"'(\[[^\]]*\])'", expr)]


def test_tests_workflow_runs_two_legs_by_default_and_the_full_matrix_only_on_request():
    wf = _load("tests.yml")
    assert wf.get("concurrency") == {"group": "${{ github.workflow }}-${{ github.ref }}",
                                     "cancel-in-progress": True}
    on = wf["on"]
    assert on["workflow_dispatch"]["inputs"]["full"]["type"] == "boolean"
    assert on["workflow_dispatch"]["inputs"]["full"].get("default") is False
    matrix = wf["jobs"]["test"]["strategy"]["matrix"]
    assert sorted(matrix["os"]) == ["ubuntu-latest", "windows-latest"]
    expr = matrix["python"]
    assert isinstance(expr, str) and expr.startswith("${{") and "fromJSON" in expr
    full, interim = _lists(expr)
    supported = _supported()
    assert full == supported and len(full) == 3
    assert interim == [supported[-1]], "the default legs run the newest Python only"
    # the full list is chosen only by the dispatch input or a release-candidate tag
    cond = expr.split("&& '[")[0]
    assert "inputs.full" in cond and "refs/tags/" in cond and "rc" in cond
    assert "push" not in cond.replace("github.event_name == 'push' &&", "")
    tags = on.get("push", {}).get("tags", [])
    assert tags and all("rc" in t for t in tags), "only release-candidate tags start the full run"


def test_no_workflow_has_a_macos_leg():
    for path in sorted(WF.glob("*.yml")):
        code = [ln.split("#", 1)[0] for ln in path.read_text("utf-8").splitlines()]
        assert "macos" not in " ".join(code).lower(), path.name
