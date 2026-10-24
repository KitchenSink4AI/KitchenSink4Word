"""The shared Community license adapter is published from its own repository,
KitchenSink4AI/kitchensink4-license-community. This repository carries a copy
in-tree for its build and tests, never uploads it, and builds only against the
exact published wheel, pinned in scripts/adapter_source.py. All data here is
made up; nothing reaches the network.
"""

from __future__ import annotations

import hashlib
import importlib.util
import json
import sys
import tomllib
from pathlib import Path

import pytest
import yaml

ROOT = Path(__file__).resolve().parents[2]
WORKFLOWS = ROOT / ".github" / "workflows"
PUBLISH_ACTION = "pypa/gh-action-pypi-publish@"
LICENSE_REPOSITORY = "KitchenSink4AI/kitchensink4-license-community"


def _load(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


@pytest.fixture()
def adapter_source():
    return _load("adapter_source_under_test", ROOT / "scripts" / "adapter_source.py")


@pytest.fixture()
def release_verify():
    return _load("release_verify_under_test", ROOT / "scripts" / "release_verify.py")


def _workflow(name: str) -> dict:
    return yaml.safe_load((WORKFLOWS / name).read_text("utf-8"))


def _triggers(wf: dict) -> dict:
    # YAML 1.1 reads the bare key `on` as True.
    return wf.get("on", wf.get(True))


def _publishing_jobs(jobs: dict) -> dict:
    return {n: j for n, j in jobs.items()
            if any(str(s.get("uses", "")).startswith(PUBLISH_ACTION) for s in j.get("steps", []))}


# ------------------------------------------------------------ the digest and the source pin


def test_the_recorded_digest_is_the_digest_of_the_in_tree_adapter(adapter_source):
    # Any change to the adapter's bytes must move COMMUNITY_DIGEST in the same edit,
    # and with it the pins in the Excel and PowerPoint resolvers.
    assert adapter_source.tree_digest(adapter_source.IN_TREE.parent) == adapter_source.COMMUNITY_DIGEST


def test_the_adapter_source_is_its_own_repository(adapter_source):
    assert adapter_source.PUBLIC_ADAPTER_REPOSITORY == LICENSE_REPOSITORY


def test_check_tree_accepts_an_identical_copy_and_refuses_one_changed_byte(adapter_source, tmp_path):
    copy = tmp_path / adapter_source.COMMUNITY_POLICY_DIST
    for rel, data in adapter_source._files(adapter_source.IN_TREE).items():
        (copy / rel).parent.mkdir(parents=True, exist_ok=True)
        (copy / rel).write_bytes(data)
    adapter_source.check_tree(copy)
    victim = next(p for p in sorted(copy.rglob("*.py")))
    victim.write_bytes(victim.read_bytes() + b"\n# made-up change\n")
    with pytest.raises(adapter_source.AdapterSourceError, match="differs"):
        adapter_source.check_tree(copy)


def test_the_package_author_is_kitchensink4ai():
    for rel in ("packages/kitchensink4-license-community/pyproject.toml",
                "packages/kitchensink4word-community/pyproject.toml"):
        project = tomllib.loads((ROOT / rel).read_text("utf-8"))["project"]
        assert project["authors"] == [{"name": "KitchenSink4AI", "email": "support@kitchensink4.ai"}], rel


# ------------------------------------------------------------ the empty pins refuse


def test_unset_pins_refuse(adapter_source, monkeypatch):
    monkeypatch.setattr(adapter_source, "PUBLIC_ADAPTER_COMMIT", "")
    monkeypatch.setattr(adapter_source, "COMMUNITY_WHEEL_FILENAME", "")
    monkeypatch.setattr(adapter_source, "COMMUNITY_WHEEL_SHA256", "")
    with pytest.raises(adapter_source.AdapterSourceError):
        adapter_source.public_pin()
    with pytest.raises(adapter_source.AdapterSourceError):
        adapter_source.pinned_wheel()
    assert adapter_source.main(["--fetch-wheel", "unused"]) == 1


def test_fetch_takes_only_the_pinned_bytes(adapter_source, monkeypatch, tmp_path):
    payload = b"made-up wheel bytes"
    good = hashlib.sha256(payload).hexdigest()
    name = "kitchensink4_license_community-9.9.9-py3-none-any.whl"
    url = "https://files.pythonhosted.org/packages/xx/" + name
    monkeypatch.setattr(adapter_source, "COMMUNITY_WHEEL_FILENAME", name)
    monkeypatch.setattr(adapter_source, "COMMUNITY_WHEEL_SHA256", good)

    def fake_get(served: bytes, listed_sha: str, listed_url: str = url):
        def get(u):
            if u.endswith("/json"):
                return json.dumps({"urls": [{"filename": name, "url": listed_url,
                                             "digests": {"sha256": listed_sha}}]}).encode()
            return served
        return get

    out = adapter_source.fetch_pinned_wheel(tmp_path / "ok", get=fake_get(payload, good))
    assert out.read_bytes() == payload
    with pytest.raises(adapter_source.AdapterSourceError):
        adapter_source.fetch_pinned_wheel(tmp_path / "a", get=fake_get(b"other bytes", good))
    with pytest.raises(adapter_source.AdapterSourceError):
        adapter_source.fetch_pinned_wheel(tmp_path / "b", get=fake_get(payload, "0" * 64))
    with pytest.raises(adapter_source.AdapterSourceError):
        adapter_source.fetch_pinned_wheel(tmp_path / "c",
                                          get=fake_get(payload, good, "http://example.invalid/" + name))


# ------------------------------------------------------------ the workflows


def test_no_workflow_here_publishes_the_adapter():
    assert not (WORKFLOWS / "publish-license.yml").exists()
    for path in sorted(WORKFLOWS.glob("*.yml")):
        jobs = yaml.safe_load(path.read_text("utf-8")).get("jobs", {})
        for name, job in _publishing_jobs(jobs).items():
            assert job.get("environment") == "pypi", f"{path.name}:{name}"
            step = next(s for s in job["steps"] if str(s.get("uses", "")).startswith(PUBLISH_ACTION))
            assert "license" not in str(step.get("with", {}).get("packages-dir", "")), f"{path.name}:{name}"


def test_the_editor_workflow_requires_the_published_adapter():
    wf = _workflow("publish.yml")
    assert set(_triggers(wf)) == {"release"}
    runs = "\n".join(s.get("run", "") for j in wf["jobs"].values() for s in j.get("steps", []))
    assert "--license-mode require" in runs
    assert "--license-mode publish" not in runs
    assert "scripts/adapter_source.py --fetch-wheel pypi-dist/license" in runs
    assert "pypi-license" not in (WORKFLOWS / "publish.yml").read_text("utf-8")


def test_the_release_gate_checks_the_in_tree_adapter_against_the_pinned_source():
    gate = _workflow("publish.yml")["jobs"]["release-gate"]["steps"]
    names = [s.get("name", "") for s in gate]
    assert "Community license adapter pin" in names
    checkout = next(s for s in gate if s.get("with", {}).get("path") == "_adapter_source")
    assert checkout["with"]["ref"] == "${{ steps.adapter-pin.outputs.commit }}"
    check = next(s for s in gate if s.get("name") == "The in-tree adapter equals the pinned public source")
    assert "--check-tree" in check["run"] and "rev-parse HEAD" in check["run"]


def test_the_license_lane_is_a_product_of_release_verify(release_verify):
    assert release_verify.kinds_for("license") == ("license",)
    assert release_verify.kinds_for("word") == ("license", "app")
