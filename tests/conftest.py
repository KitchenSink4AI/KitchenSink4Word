"""The test suite runs only on synthetic documents built by code.

tests/make_corpus.py generates the corpus fresh for every test session, into
a new folder of the session's own that is removed when the run ends, and the
tests find it through KS4W_TEST_CORPUS. No test reads a document from
tests/corpus/ or from any other folder that existed before the run: a file
placed there is never used. EXPECTED below lists the generated documents and
the features the tests rely on; every word, name and number in them is made
up.
"""

import os
import sys
from pathlib import Path

import pytest

PACKAGES = Path(__file__).resolve().parents[1] / "packages"

# The server's per-user folders (the word-mcp folder under LOCALAPPDATA): the
# saves-in-progress journal (core/safesave.py) and the state folder that holds
# the update cache and the one-time star line (core/update_check.py). Every
# save and every server start the suite makes uses folders of this run's own,
# never those of whoever runs the suite. Set before any test runs, inherited
# by every child process, passed on by family_harness to every server it
# starts, and removed when the run ends. A test that needs another location
# sets its own.
if not os.environ.get("KS4W_SAVE_JOURNAL_DIR"):
    import atexit as _atexit
    import shutil as _shutil
    import tempfile as _tempfile

    _SUITE_STATE = _tempfile.mkdtemp(prefix="ks4w-test-state-")
    os.environ["KS4W_SAVE_JOURNAL_DIR"] = os.path.join(_SUITE_STATE, "saves-in-progress")
    os.environ.setdefault("KS4W_UPDATE_CACHE_DIR", os.path.join(_SUITE_STATE, "state"))
    _atexit.register(_shutil.rmtree, _SUITE_STATE, True)

# The weekly update check starts in the background after any tool call on the
# surface; the suite never asks PyPI. Tests of the check switch it on
# themselves (and patch the fetch).
os.environ.setdefault("KS4W_UPDATE_CHECK", "off")

# The core does not choose an edition and does not run without a policy, so
# the suite plays the part a launcher plays in a real installation: it injects
# one explicitly, before any test module imports word_mcp.server. Community is
# what a source checkout exercises by default; the Business tests build and
# inject their own policy per test. The path entries let the suite run from a
# bare checkout without installing the four edition distributions first.
# EDITIONS. KS4_ADAPTER_EDITION=community is the public checkout: it carries the
# Community edition only (no Business adapter, Business launcher or business/
# tree). The modules and tests listed below exercise Business code (or, for a
# few tests, the commercial notice or an internal audit the public tree does
# not carry; each entry says which). They run wherever those sources exist
# (private staging and every Business build) and are not collected or are
# deselected on the Community path; the session header names them. tests/unit/test_business_only_manifest.py
# keeps the lists exact: every test module that imports Business code at top
# level is listed, and nothing else is.
EDITION = (os.environ.get("KS4_ADAPTER_EDITION") or "").strip().lower() or "all"
if EDITION not in ("all", "community"):
    raise RuntimeError(f"KS4_ADAPTER_EDITION={EDITION!r}: expected all or community")
BUSINESS_ONLY_MODULES = (
    "unit/test_beta_label.py",
    "unit/test_chain_verification.py",
    "unit/test_editions.py",
    "unit/test_product_neutrality.py",
    "unit/test_receipt_compat.py",
    "unit/test_update_business.py",
)
BUSINESS_ONLY_TESTS = {
    "tests/unit/test_license_seam.py::test_setup_error_is_not_a_receipt_error":
        "Business adapter or launcher code",
    "tests/unit/test_license_seam.py::test_business_package_imports_no_community_module":
        "Business adapter source; on the Community path it would pass vacuously over a directory that does not exist",
    "tests/unit/test_license_seam.py::test_business_package_does_not_depend_on_the_editing_core":
        "Business adapter source; on the Community path it would pass vacuously over a directory that does not exist",
    "tests/unit/test_license_seam.py::test_business_package_imports_cleanly_without_community_installed":
        "Business adapter or launcher code",
    "tests/unit/test_license_seam.py::test_additional_tool_registration_is_optional_and_neither_policy_uses_it":
        "Business adapter or launcher code",
    "tests/unit/test_license_seam.py::test_both_shipped_policies_satisfy_the_tightened_validator":
        "Business adapter or launcher code",
    "tests/unit/test_license_seam.py::test_only_the_business_policy_declares_an_update_backend":
        "Business adapter or launcher code",
    "tests/unit/test_build_scan_gate.py::test_the_allowlist_lets_the_commercial_notice_keep_its_agpl_sentences":
        "the commercial notice business/COMMERCIAL_LICENSE_NOTICE.md (not in the public tree)",
    "tests/unit/test_build_scan_gate.py::test_business_build_refuses_metadata_drift":
        "Business adapter or launcher code",
    "tests/unit/test_build_scan_gate.py::test_a_real_business_build_ships_a_commercially_labelled_core":
        "Business adapter or launcher code",
    "tests/unit/test_build_scan_gate.py::test_a_poisoned_core_label_fails_the_real_business_build":
        "Business adapter or launcher code",
    "tests/unit/test_build_scan_gate.py::test_the_required_notices_survive_the_commercial_relabelling":
        "Business adapter or launcher code",
    "tests/unit/test_build_scan_gate.py::test_a_real_business_build_passes_the_gate_and_ships_no_community_module":
        "Business adapter or launcher code",
    "tests/unit/test_build_scan_gate.py::test_a_poisoned_build_input_fails_the_real_build":
        "Business adapter or launcher code",
    "tests/unit/test_edition_regressions.py::test_approved_warning_preserves_exact_section_symbol":
        "the internal audit docs/audit-community-business.md (not in the public tree)",
    "tests/unit/test_edition_regressions.py::test_business_build_refuses_metadata_drift":
        "Business adapter or launcher code",
    "tests/unit/test_v2_migration_docs.py::test_parity_table_matches_server_routing":
        "the internal docs/internal/live_parity_v2.md (not in the public tree)",
    "tests/unit/test_dependency_ledger.py::test_ledger_exists":
        "DEPENDENCY_LEDGER.md, an internal record the snapshot filter never ships; the ledger checks run in private staging",
    "tests/unit/test_dependency_ledger.py::test_every_required_dependency_is_in_the_ledger":
        "DEPENDENCY_LEDGER.md, an internal record the snapshot filter never ships; the ledger checks run in private staging",
    "tests/unit/test_dependency_ledger.py::test_every_optional_dependency_is_in_the_ledger":
        "DEPENDENCY_LEDGER.md, an internal record the snapshot filter never ships; the ledger checks run in private staging",
    "tests/unit/test_dependency_ledger.py::test_no_copyleft_in_the_required_install":
        "DEPENDENCY_LEDGER.md, an internal record the snapshot filter never ships; the ledger checks run in private staging",
    "tests/unit/test_dependency_ledger.py::test_required_licenses_are_recognizably_permissive":
        "DEPENDENCY_LEDGER.md, an internal record the snapshot filter never ships; the ledger checks run in private staging",
    "tests/unit/test_dependency_ledger.py::test_the_ledger_records_the_font_attribution":
        "DEPENDENCY_LEDGER.md, an internal record the snapshot filter never ships; the ledger checks run in private staging",
}
collect_ignore = list(BUSINESS_ONLY_MODULES) if EDITION == "community" else []


def pytest_report_header(config):
    if EDITION != "community":
        return ["edition: all (Community and Business tests)"]
    return [f"edition: Community only. Not run here (Business code, run in private staging): "
            f"{len(BUSINESS_ONLY_MODULES)} modules {list(BUSINESS_ONLY_MODULES)}, "
            f"{len(BUSINESS_ONLY_TESTS)} tests {list(BUSINESS_ONLY_TESTS)}"]


def _deselect_business_only(config, items):
    if EDITION != "community" or not BUSINESS_ONLY_TESTS:
        return
    keep, drop = [], []
    for item in items:
        # an entry names one parametrized case exactly, or every case of a test
        hit = item.nodeid in BUSINESS_ONLY_TESTS or item.nodeid.split("[", 1)[0] in BUSINESS_ONLY_TESTS
        (drop if hit else keep).append(item)
    if drop:
        config.hook.pytest_deselected(items=drop)
        items[:] = keep


for _pkg in (("kitchensink4-license-community", "kitchensink4word-community")
             if EDITION == "community" else
             ("kitchensink4-license-community", "kitchensink4-license-business",
              "kitchensink4word-community", "kitchensink4word-business")):
    _src = str(PACKAGES / _pkg / "src")
    if _src not in sys.path:
        sys.path.insert(0, _src)

#: The Business edition's own sources: its licence package, its launcher, its
#: commercial notice and its signing script. The development tree carries them;
#: the published Community source tree does not, so the tests that need them
#: skip there with this reason (marker business_sources, or a skip in the
#: fixture that needs them).
BUSINESS_SOURCES = all((PACKAGES.parent / rel).exists() for rel in (
    "packages/kitchensink4-license-business/pyproject.toml",
    "packages/kitchensink4word-business/pyproject.toml",
    "business/COMMERCIAL_LICENSE_NOTICE.md",
    "scripts/sign_business_license.py"))
NO_BUSINESS = "the Business edition is not in this copy of the source tree"

#: Test modules about nothing but the Business licence. Without the Business
#: sources they are not collected at all: a module that skips while it is
#: being collected counts as a skipped test, and the release gate in
#: .github/workflows/publish.yml fails on any skipped test.
BUSINESS_ONLY_MODULES = frozenset({"test_chain_verification.py", "test_receipt_compat.py"})


#: Test modules about nothing but the Windows COM layer. Off Windows they are
#: not collected at all, for the same reason as the Business-only modules.
WINDOWS_ONLY_MODULES = frozenset({"test_no_word_without_opt_in.py"})


def pytest_ignore_collect(collection_path, config):
    if not BUSINESS_SOURCES and collection_path.name in BUSINESS_ONLY_MODULES:
        return True
    if os.name != "nt" and collection_path.name in WINDOWS_ONLY_MODULES:
        return True
    return None

from ks4_license_community.policy import CommunityPolicy as _CommunityPolicy  # noqa: E402
from ks4_license_community.policy import ProductConfig as _CommunityConfig  # noqa: E402
from word_mcp import __version__ as _core_version  # noqa: E402
from word_mcp import license_policy as _license_policy  # noqa: E402

# Product identity comes from the launcher in a real installation; here the
# suite plays that part, naming the product explicitly rather than relying on
# a default the adapters deliberately no longer have.
_license_policy.install(_CommunityPolicy(
    _CommunityConfig(product_id="kitchensink4word", display_name="KitchenSink4Word"),
    _core_version))

# generated name -> the features the tests rely on
EXPECTED = {
    "report_tables.docx": "ordinary prose document with a couple of tables",
    "report_plain.docx": "ordinary prose document",
    "long_report.docx": "long document with headings, sections, and a Word-style TOC",
    "many_tables.docx": "document with many tables",
    "with_images.docx": "document containing images",
    "report_second.docx": "any second prose document",
    "many_footnotes.docx": "document with many footnotes (tests expect 171)",
    "tracked_changes.docx": "document with tracked changes (tests expect 126) and comments",
    "threaded_comments.docx": "document with threaded comments",
}


def pytest_configure(config):
    """Generate this session's synthetic corpus (see tests/make_corpus.py)
    into a new folder of the session's own, before any test module is
    imported. A value of KS4W_TEST_CORPUS set outside the run is replaced:
    the suite never reads documents it did not just generate."""
    # NO NETWORK IN TESTS. get_server_info runs the on-demand update check,
    # so the suite turns it off for every test by default; the update tests
    # switch it back on for themselves and mock the fetch. setdefault, so a
    # developer who exports the variable still wins.
    os.environ.setdefault("KS4W_UPDATE_CHECK", "off")
    import atexit
    import shutil
    import tempfile

    import make_corpus  # lives beside this file

    assert set(EXPECTED) == set(make_corpus.GENERATORS), "EXPECTED and the generators disagree"
    corpus = Path(tempfile.mkdtemp(prefix="ks4w-corpus-"))
    atexit.register(shutil.rmtree, corpus, True)
    os.environ[make_corpus.ENV_VAR] = str(corpus)
    try:
        made = make_corpus.generate_all(corpus)
    except Exception as exc:  # the corpus tests skip, with this reason
        _CORPUS_ERROR.append(f"{type(exc).__name__}: {exc}")
        return
    print(f"conftest: generated {len(made)} synthetic corpus file(s)")


_CORPUS_ERROR: list[str] = []


def pytest_collection_modifyitems(config, items):
    _deselect_business_only(config, items)
    # Tests that need Microsoft Word run only when the run opts in (see the
    # no-real-Word guard at the end of this file).
    if os.environ.get(_ALLOW_WORD_ENV) != "1":
        skip_word = pytest.mark.skip(reason=f"needs Microsoft Word: set {_ALLOW_WORD_ENV}=1")
        for item in items:
            if item.get_closest_marker("live") or item.get_closest_marker("hidden_word"):
                item.add_marker(skip_word)
    # Release gates on public copy (README, llms.txt, site) run only when the
    # release ship gate asks for them.
    if os.environ.get("KS4W_RELEASE_GATE") != "1":
        skip_copy = pytest.mark.skip(reason="public_copy release gate: set KS4W_RELEASE_GATE=1")
        for item in items:
            if item.get_closest_marker("public_copy"):
                item.add_marker(skip_copy)
    if not BUSINESS_SOURCES:
        skip_business = pytest.mark.skip(reason=NO_BUSINESS)
        for item in items:
            if item.get_closest_marker("business_sources"):
                item.add_marker(skip_business)
    corpus = Path(os.environ.get("KS4W_TEST_CORPUS", ""))
    present = {p.name for p in corpus.glob("*.docx")} if corpus.parts else set()
    missing = set(EXPECTED) - present
    if not missing and not _CORPUS_ERROR:
        return
    skip = pytest.mark.skip(
        reason=(
            f"synthetic corpus incomplete (missing: {sorted(missing)}; "
            f"{'; '.join(_CORPUS_ERROR) or 'no error recorded'}): "
            "run python tests/make_corpus.py for details."
        )
    )
    uses_corpus: dict[str, bool] = {}
    for item in items:
        fname = str(item.fspath)
        if fname not in uses_corpus:
            uses_corpus[fname] = "corpus" in Path(fname).read_text(
                encoding="utf-8", errors="ignore"
            )
        # Only corpus-dependent tests are skipped; corpus-free tests still run.
        if uses_corpus[fname]:
            item.add_marker(skip)


# ------------------------------------------------- the Office user identity
#
# Word signs tracked changes and comments with the Office user name, kept
# per Windows user in the registry and shared by every Office app. A test
# must never change it: an older build set it for a live call and could not
# put it back when the process was ended, and the machine's user then
# signed documents with a test's name. Every test reads it before and after;
# one that changed it is failed, and the value is put back first.

#: KS4W_TEST_IDENTITY_KEY points the guard at a scratch key, for the test
#: that checks the guard itself.
_OFFICE_IDENTITY_KEY = os.environ.get("KS4W_TEST_IDENTITY_KEY",
                                      r"Software\Microsoft\Office\Common\UserInfo")
_OFFICE_IDENTITY_VALUES = ("UserName", "UserInitials")


def _office_identity():
    if sys.platform != "win32":
        return None
    import winreg

    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _OFFICE_IDENTITY_KEY)
    except OSError:
        return {}
    out = {}
    with key:
        for name in _OFFICE_IDENTITY_VALUES:
            try:
                out[name] = winreg.QueryValueEx(key, name)
            except OSError:
                out[name] = None
    return out


def _put_back_office_identity(before: dict) -> None:
    import winreg

    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, _OFFICE_IDENTITY_KEY) as key:
        for name, value in before.items():
            if value is None:
                try:
                    winreg.DeleteValue(key, name)
                except OSError:
                    pass
            else:
                winreg.SetValueEx(key, name, 0, value[1], value[0])


@pytest.fixture(autouse=True)
def _office_identity_unchanged():
    before = _office_identity()
    yield
    if before is None:
        return
    after = _office_identity()
    if after != before:
        changed = sorted(n for n in _OFFICE_IDENTITY_VALUES if after.get(n) != before.get(n))
        _put_back_office_identity(before)
        where = "HKCU\\" + _OFFICE_IDENTITY_KEY
        pytest.fail(f"this test changed the Office user identity ({', '.join(changed)} under "
                    f"{where}); it has been put back", pytrace=False)


# ------------------------------------------------- no real Word unless asked
#
# Tests that need Microsoft Word are marked live or hidden_word, but a run
# that forgets to deselect them (pytest -m "not live" still collects the
# hidden_word ones) used to start a real Word on the machine running the
# suite, and a crashed run left that Word behind. So no test starts or
# attaches to Word unless the run opts in with KS4W_ALLOW_WORD=1: every
# win32com entry point is guarded for the session, and a call that names Word
# skips its test with the reason. The server's own COM code goes through the
# same entry points (it imports win32com.client where it calls it), so it is
# covered too. A test that installs its own fake replaces the guard for its
# duration and gets it back afterwards.

_ALLOW_WORD_ENV = "KS4W_ALLOW_WORD"


def _names_word(progid) -> bool:
    return isinstance(progid, str) and progid.strip().lower().startswith("word.")


@pytest.fixture(autouse=True, scope="session")
def _no_real_word_unless_allowed():
    if os.environ.get(_ALLOW_WORD_ENV) == "1":
        yield
        return
    try:
        import win32com.client as client
    except ImportError:  # no pywin32: nothing can start Word anyway
        yield
        return
    patch = pytest.MonkeyPatch()
    targets = [(client, "Dispatch"), (client, "DispatchEx"), (client, "GetActiveObject")]
    gencache = getattr(client, "gencache", None)
    if gencache is not None:
        targets.append((gencache, "EnsureDispatch"))
    for owner, name in targets:
        real = getattr(owner, name, None)
        if real is None:
            continue

        def guarded(progid, *args, _real=real, _name=name, **kwargs):
            if _names_word(progid):
                pytest.skip(f"would start or attach to Microsoft Word ({_name}); "
                            f"set {_ALLOW_WORD_ENV}=1 to run the tests that need Word")
            return _real(progid, *args, **kwargs)

        patch.setattr(owner, name, guarded)
    yield
    patch.undo()


def _word_skip(report) -> str | None:
    """Why a skipped test that needs Word did not run, or None for a skip
    that has nothing to do with Word. A test needs Word when it is marked
    live or hidden_word, or when the guard above stopped it."""
    longrepr = getattr(report, "longrepr", "")
    text = (str(longrepr[2]) if isinstance(longrepr, tuple) and len(longrepr) == 3
            else str(longrepr))
    marked = bool({"live", "hidden_word"} & set(getattr(report, "keywords", {}) or {}))
    if _ALLOW_WORD_ENV in text:
        return "not allowed to start Word" if marked else "UNMARKED test needs Word"
    if not marked:
        return None
    reason = text.split("Skipped: ", 1)[-1].strip()
    return reason[:120] or "skipped"


def pytest_terminal_summary(terminalreporter, exitstatus, config):
    """Say loudly when tests that need Word did not run, so a green run is
    never read as proof of the Word-dependent features (release gate Q:
    the release needs one run with KS4W_ALLOW_WORD=1 and zero of these).
    Every skip of a Word test counts, whatever its reason (a missing module,
    a Trust Center setting), and a test the guard stopped that carries no
    live or hidden_word mark is named, so it can be marked."""
    reasons: dict[str, int] = {}
    unmarked: list[str] = []
    for r in terminalreporter.stats.get("skipped", []):
        why = _word_skip(r)
        if why is None:
            continue
        reasons[why] = reasons.get(why, 0) + 1
        if why.startswith("UNMARKED"):
            unmarked.append(r.nodeid)
    total = sum(reasons.values())
    detail = "; ".join(f"{n} {why}" for why, n in sorted(reasons.items(), key=lambda kv: -kv[1]))
    if os.environ.get(_ALLOW_WORD_ENV) == "1":
        terminalreporter.write_line(
            f"WORD TESTS: ran with {_ALLOW_WORD_ENV}=1; {total} Word test(s) skipped "
            "(a release run needs 0)" + (f": {detail}" if detail else "") + ".",
            bold=True, red=bool(total), green=not total)
    elif total:
        terminalreporter.write_line(
            f"WORD TESTS SKIPPED: {total} test(s) that need Microsoft Word did not run "
            f"({_ALLOW_WORD_ENV} not set). This run does NOT prove the Word-dependent features.",
            bold=True, yellow=True)
    for nodeid in unmarked[:20]:
        terminalreporter.write_line(
            f"WORD TEST WITHOUT A MARK: {nodeid} (mark it live or hidden_word)",
            bold=True, red=True)
