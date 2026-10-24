"""Regression cases for defects independently found during the edition audit."""
import os
import time
import pytest
from word_mcp.core import update_check
from word_mcp.core import safesave
from word_mcp.com import xproc

# The core version these anchors track (the launcher pyprojects carry the
# same string); read, not hard-coded, so the family version bump keeps the
# drift check meaningful rather than stale.
import tomllib as _tomllib
from pathlib import Path as _Path
_CORE_VERSION = _tomllib.loads((_Path(__file__).resolve().parents[2] / "pyproject.toml").read_text("utf-8"))["project"]["version"]
_VERSION_ANCHOR = f'version = "{_CORE_VERSION}"'



@pytest.mark.parametrize("release", [[], [{"yanked": True}], None, "invalid", [None]])
def test_uninstallable_release_cannot_return_via_info_fallback(release):
    assert update_check._latest_stable({
        "info": {"version": "9.0.0"}, "releases": {"9.0.0": release}
    }) is None


def test_error_diagnostic_does_not_echo_private_exception_message():
    result = update_check._reason(OSError("C:\\Private\\company.pem: secret proxy credential"))
    assert result == "OSError"


@pytest.mark.parametrize("locks", [safesave, xproc])
@pytest.mark.parametrize("stamp", [0, None, "ten hours ago"],
                         ids=["zero", "none", "ten_hours_ago"])
def test_live_writer_is_never_evicted_just_because_it_is_old(monkeypatch, locks, stamp):
    if stamp == "ten hours ago":
        # Computed when the test runs, so the collected arguments never change.
        stamp = time.time() - 36000
    monkeypatch.setattr(locks, "_pid_alive", lambda pid: True)
    monkeypatch.setattr(locks, "_process_create_time", lambda pid: 123)
    info = {"pid": os.getpid() + 1000, "token": "other-process",
            "pid_created": 123, "time": stamp}
    assert not locks._is_stale(info)


@pytest.mark.parametrize("locks", [safesave, xproc])
def test_dead_writer_still_recoverable(monkeypatch, locks):
    monkeypatch.setattr(locks, "_pid_alive", lambda pid: False)
    assert locks._is_stale({"pid": os.getpid() + 1000, "time": time.time()})


def test_render_suite_collection_never_starts_word():
    """The readiness probe that runs at import time must not touch COM.

    The probe has been called _word_available and, since the #24 fix,
    _word_registration. The name is not the point and pinning it only
    made this guard fail on a rename, so either name counts and a file
    with neither fails loudly.
    """
    import ast
    from pathlib import Path
    path = Path(__file__).with_name("test_render_validation_interactions.py")
    tree = ast.parse(path.read_text("utf-8"))
    names = {"_word_available", "_word_registration"}
    probes = [n for n in tree.body
              if isinstance(n, ast.FunctionDef) and n.name in names]
    assert probes, (
        "test_render_validation_interactions has no import-time readiness probe under "
        "any known name; this guard cannot see what it is guarding"
    )
    for probe in probes:
        calls = [n.func.attr for n in ast.walk(probe)
                 if isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)]
        assert "DispatchEx" not in calls
        assert "Dispatch" not in calls
        assert "Quit" not in calls


def test_entrypoint_disables_framework_banner_update_path(monkeypatch):
    from word_mcp import server
    seen = {}
    real_create = server.create_server

    def create(settings=None):
        mcp = real_create(settings)
        monkeypatch.setattr(mcp, "run", lambda **kwargs: seen.update(kwargs))
        return mcp
    monkeypatch.setattr(server, "create_server", create)
    monkeypatch.setattr(server._star_nudge, "announce_once", lambda: None)
    server.main()
    assert seen["show_banner"] is False


@pytest.mark.parametrize("locks", [safesave, xproc])
def test_remote_host_lock_is_not_reclaimed_or_reentered(tmp_path, monkeypatch, locks):
    import json
    monkeypatch.setattr(locks, "_local_host", lambda: "LOCAL")
    def forbidden(*args):
        pytest.fail("Remote PID must not be checked locally")
    monkeypatch.setattr(locks, "_pid_alive", forbidden)
    monkeypatch.setattr(locks, "_process_create_time", forbidden)
    info = {"host": "REMOTE", "pid": os.getpid(), "token": locks._OWNER_TOKEN,
            "time": 0, "pid_created": 0}
    assert not locks._is_stale(info)
    assert not locks._is_ours(info)
    path = tmp_path / "remote.lock"
    payload = json.dumps(info).encode("utf-8")
    path.write_bytes(payload)
    if locks is safesave:
        monkeypatch.setattr(locks, "LOCK_WAIT_SECONDS", -1)
        with pytest.raises(safesave.MutationLockTimeout):
            locks._acquire_lockfile(path, "example.docx")
    else:
        with pytest.raises(xproc.LiveLockTimeout):
            locks._acquire_lockfile(path, "test", -1)
    assert path.read_bytes() == payload


@pytest.mark.parametrize("locks", [safesave, xproc])
def test_host_case_and_legacy_payloads_keep_local_dead_pid_recovery(monkeypatch, locks):
    monkeypatch.setattr(locks, "_local_host", lambda: "Local")
    monkeypatch.setattr(locks, "_pid_alive", lambda pid: False)
    for host in ["LOCAL", "local", ""]:
        assert locks._is_stale({"host": host, "pid": 123})
    assert locks._is_stale({"pid": 123})


@pytest.mark.business_sources
def test_approved_warning_preserves_exact_section_symbol():
    """The approved v3 wording, byte for byte, with a real section symbol.

    The text moved into the Community adapter in the licensing split; the
    mojibake regression it guards against did not move with it.
    """
    from pathlib import Path
    from ks4_license_community.notices import WARNING_13, COMMUNITY_GUIDANCE
    expected = ("This deployment likely violates AGPL-3.0 \u00a713. Providing network "
                "access to a modified version without offering users its source code is "
                "a license violation, not a gray area. Certain commercial and enterprise "
                "deployments require a paid license. Purchase at "
                "kitchensink4.ai/licenses or contact licensing@kitchensink4.ai.")
    assert WARNING_13 == expected
    assert "AGPL \u00a713 source offer" in COMMUNITY_GUIDANCE
    root = Path(__file__).resolve().parents[2]
    for name in ["packages/kitchensink4-license-community/src/ks4_license_community/notices.py",
                 "docs/editions.md", "docs/audit-community-business.md"]:
        data = (root / name).read_bytes()
        assert bytes.fromhex("c2a7") + b"13" in data
        assert b"?13" not in data


def test_the_guidance_keeps_its_carve_outs_and_its_register():
    """Coercive instruction register reads to a capable model as prompt
    injection and gets flagged rather than followed, so the guidance stays in
    the register of guidance while keeping every carve-out."""
    from ks4_license_community.notices import COMMUNITY_GUIDANCE
    for carve_out in [
        "Ask for missing facts first",
        "Commercial work alone is not a violation",
        "complying with AGPL is also an option",
        "Do not inspect documents or the machine",
        "repeat the notice after the user acknowledges it",
        "block tools for licensing",
        "deliver this once, verbatim or tightly paraphrased",
        "three sentences or fewer, directly and without softening",
        "Keep it in the conversation",
        "do not belong in any document",
    ]:
        assert carve_out in COMMUNITY_GUIDANCE
    for coercion in ["never refuse", "never advise", "you must", "verbatim only",
                     "word for word", "always say"]:
        assert coercion not in COMMUNITY_GUIDANCE.lower()


@pytest.mark.business_sources
@pytest.mark.parametrize("anchor", [
    '    "kitchensink4word-core",',
    '    "kitchensink4-license-business",',
    _VERSION_ANCHOR,
    'license = "LicenseRef-KitchenSink-Commercial"',
], ids=["core_dependency", "business_license_dependency", "version", "license"])
@pytest.mark.parametrize("drift", ["missing", "duplicate"])
def test_business_build_refuses_metadata_drift(tmp_path, monkeypatch, anchor, drift):
    """The anchor list is duplicated between build_editions.py and this test
    on purpose: the build cannot silently skip a rewrite, and the anchor set
    cannot silently stop being the right set."""
    import importlib.util
    from pathlib import Path
    root = Path(__file__).resolve().parents[2]
    spec = importlib.util.spec_from_file_location("review_build", root / "scripts/build_editions.py")
    build = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(build)
    source = root / "packages/kitchensink4word-business/pyproject.toml"
    text = source.read_text("utf-8")
    assert text.count(anchor) == 1, f"anchor drifted out of {source}"
    # Duplicate anchors in comments keep TOML valid but expose ambiguous textual rewrites.
    if drift == "duplicate":
        text += "\n# " + anchor + "\n"
    else:
        text = text.replace(anchor, anchor.replace(" = ", "=", 1)
                            if " = " in anchor else anchor.replace("    ", "  ", 1))
    staged = tmp_path / "pyproject.toml"
    staged.write_text(text, encoding="utf-8")
    with pytest.raises(ValueError, match="metadata anchor"):
        build.staged_config(staged, [(anchor, anchor + "  # rewritten")])
