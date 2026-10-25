"""THE PRE-SHIP GREP GATE: a check that reads the artifact.

Every publishing defect an audit found was catchable by one
grep, and not one of them was caught, because what got checked was the
report about the file rather than the file. An order was given, an agent
reported compliance, and nobody opened the manifest. This is the check that
opens it.

Five patterns, all of them things that mean "somebody was still working
here" and none of them things a stranger should ever read:

- ``COPY PENDING`` and ``FACTS TO CONVEY``, the build's own instructions to
  a future writer. Six of these shipped on a sibling's install screen.
- ``PLACEHOLDER``, the marker this product was printing at users out of its
  update-check strings until the copy fill replaced them.
- The em dash, banned across every public surface in every language.
- A ``user_config`` entry typed anything but ``boolean``. The install screen
  is checkboxes; a free-text box is a typo waiting to break somebody's
  install, and the manifest schema has no enum type that would make one
  safe. ``EXEMPT_TYPED_FIELDS`` names the one field approved as an
  exception, and naming it here is what keeps the exception from spreading.
- An absolute ``C:\\Users\\`` path, which is a build that only runs on the
  machine that built it.

SCOPE. Everything in ``ENFORCED`` is clean of all five as of the commit
that adds this file, so the gate is green the day it lands and every hit
after that is a regression. ``docs/index.html`` joined that list
after four landing pages shipped figures their own READMEs
contradicted; the published-figure guard at the bottom of this file
covers the same class from the other direction. The ``src/`` trees are
deliberately NOT in scope: the em dashes in their refusal strings are an
author decision, not a gate decision. This is the KS4Web gate (``tests/unit/
test_ship_gate.py`` there), ported so the
family is checked by one rule rather than by one product's discipline.
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[2]

#: Text surfaces scanned. Every one is clean at the commit that adds this
#: gate. A surface a stranger reads belongs here; add it rather than
#: trusting that nobody edits it.
ENFORCED = (
    "bundle/manifest.json",
    "README.md",
    "docs/llms.txt",
    "docs/QUICKSTART.md",
    "docs/index.html",
)

#: (needle, what it means) for the plain-text patterns. Written as literals
#: rather than a regex so the failure message can quote the needle back.
FORBIDDEN_TEXT = (
    ("COPY PENDING", "a copy marker aimed at a future writer"),
    ("FACTS TO CONVEY", "build instructions, not product copy"),
    ("PLACEHOLDER", "an unfilled string"),
    ("\u2014", "an em dash, banned on every public surface"),
)

#: The absolute-path pattern, in both the spellings a JSON file can hold it.
HOME_PATHS = ("C:\\Users\\", "C:\\\\Users\\\\")

#: The typed install-screen fields approved as exceptions, with the
#: type each is allowed to be. Empty for every product but KS4XL, whose
#: folder picker was allowed by name because a directory chooser is a
#: picker rather than a free-text box.
EXEMPT_TYPED_FIELDS: dict[str, str] = {}


def _read(rel: str) -> str:
    return (ROOT / rel).read_text(encoding="utf-8")


def _sources() -> dict[str, str]:
    return {rel: _read(rel) for rel in ENFORCED}


@pytest.mark.parametrize("needle,why", FORBIDDEN_TEXT)
def test_no_working_state_reaches_a_shipping_surface(needle, why):
    for where, text in _sources().items():
        assert needle not in text, (
            f"{where} carries {needle!r}: {why}. This is a pattern "
            f"found on a sibling's release candidate; fix "
            f"the surface, do not loosen the gate.")


def test_no_absolute_home_path_reaches_a_shipping_surface():
    """A hardcoded user directory means the artifact runs on exactly one
    machine. A sibling's first release candidate launched
    ``C:\\Users\\...\\venv\\Scripts\\...exe`` and could not have installed
    for anybody else."""
    for where, text in _sources().items():
        for pattern in HOME_PATHS:
            assert pattern not in text, (
                f"{where} hardcodes {pattern!r}. The bundle has to launch on "
                f"a machine nobody here owns.")


def test_every_install_screen_field_is_a_checkbox():
    """No typed field on the install screen except the ones allowed by
    name. The rule is stated as a scan rather than as a parity assertion,
    so it holds for the manifest a human installs from."""
    for where in ENFORCED:
        if not where.endswith(".json"):
            continue
        config = json.loads(_read(where)).get("user_config", {})
        typed = sorted(
            key for key, entry in config.items()
            if entry.get("type") != "boolean"
            and entry.get("type") != EXEMPT_TYPED_FIELDS.get(key))
        assert not typed, (
            f"{where} ships typed install-screen fields {typed}. The install "
            f"screen is checkboxes; a value a user has to spell correctly "
            f"belongs in a launch file, not on this screen. An exception is "
            f"added to EXEMPT_TYPED_FIELDS by an explicit decision, never by a "
            f"change that found the gate inconvenient.")


def test_every_enforced_surface_is_still_a_real_file():
    """A row pointing at a renamed file would quietly turn into no gate at
    all, which is how a total scope stops being total."""
    for rel in ENFORCED:
        assert (ROOT / rel).is_file(), rel


#: Surfaces cut from a measured source. docs/index.html is a redirect stub
#: to the community site and carries no figures. Every figure below is
#: published on both, so a change that restamps one and forgets another turns this
#: red. Stale landing pages once lived in exactly that gap: the
#: README said one number and docs/index.html said another, and nothing
#: checked either against the other.
FIGURE_SURFACES = (
    "README.md",
    "docs/llms.txt",
)

#: (figure, what it measures, the script that produces it). Values are the
#: measurement at the commit that adds this guard. Change one only together
#: with a re-run of the named script.
#:
#: A fourth element names the surfaces that carry the figure when it is not
#: all three: the product page shows the surface figures but not the test
#: count.
PUBLISHED_FIGURES = (
    ('231', 'distinct operations counting each action', 'scripts/count_operations.py'),
    ('115', 'operations in 10 tools', 'scripts/measure_surface.py'),
    ('9,186', 'tokens for the whole tool list', 'scripts/measure_surface.py'),
    ('4,525', 'tests a clone of the public repository collects', 'pytest --collect-only on the release snapshot', ("README.md", "docs/llms.txt")),
)

#: (string, what it used to mean). Absent from every FIGURE_SURFACES file at
#: this commit. A hit means a surface went backwards.
SUPERSEDED_FIGURES = (
    ('9,189', 'the tool-list figure of the 3.0.1 merged wording round, before the final head'),
    ('9.189', 'the same figure with a german or spanish separator'),
    ('9 189', 'the same figure with a french separator'),
    ('9,170', 'the tool-list figure of the first 3.0.1 wording round, before the search_and_replace pointer gained its refusal sentence'),
    ('9.170', 'the same figure with a german or spanish separator'),
    ('9 170', 'the same figure with a french separator'),
    ('9,122', 'the tool-list figure of the first merged 3.0.1 head, before the redaction wording changed'),
    ('9.122', 'the same figure with a german or spanish separator'),
    ('9 122', 'the same figure with a french separator'),
    ('9,112', 'an interim 3.0.1 tool-list figure with the output caps only'),
    ('9.112', 'the same figure with a german or spanish separator'),
    ('9 112', 'the same figure with a french separator'),
    ('9,090', 'an interim 3.0.1 tool-list figure with the redaction fix only'),
    ('9.090', 'the same figure with a german or spanish separator'),
    ('9 090', 'the same figure with a french separator'),
    ('1,324', 'the pre-2.1.0 test count'),
    ('1,839', 'the test count before the gate gained its figure guard'),
    ('1.324', 'the same count with a german or spanish separator'),
    ('1 324', 'the same count with a french separator'),
    ('219 document ops', 'the pre-consolidation operation count'),
    ('1,842', 'the 2.1.0 test count, before the 2.1.1 serverInfo guards'),
    ('8,000', 'the lite figure from the description-plus-schema estimator'),
    ('8.000', 'the same figure with a german or spanish separator'),
    ('8 000', 'the same figure with a french separator'),
    ('27,800', 'the full-surface figure from the same old estimator'),
    ('27.800', 'the same figure with a german or spanish separator'),
    ('27 800', 'the same figure with a french separator'),
    ('34,400', 'the v1.6 figure, which has no measurement on the new yardstick'),
    ('34.400', 'the same figure with a german or spanish separator'),
    ('34 400', 'the same figure with a french separator'),
    ('1.842', 'the same count with a german or spanish separator'),
    ('1 842', 'the same count with a french separator'),
    ('1,846', 'the 2.1.x test count'),
    ('1.846', 'the same count with a german or spanish separator'),
    ('1 846', 'the same count with a french separator'),
    ('221 operations', 'the 2.1.x operation count, before the move op'),
    ('221 document operations', 'the same count on the README and the meta description'),
    ('221 across 110', 'the same count in the v1.6 comparison'),
    ('9,900', 'the 2.2.0 lite figure, before the typed live parameter'),
    ('9.900', 'the same figure with a german or spanish separator'),
    ('9 900', 'the same figure with a french separator'),
    ('35,200', 'the 2.2.0 full-surface figure, before the typed live parameter'),
    ('35.200', 'the same figure with a german or spanish separator'),
    ('35 200', 'the same figure with a french separator'),
    ('35,600', 'the pre-release 2.2.1 full-surface figure, before four com-live descriptions were narrowed'),
    ('35.600', 'the same figure with a german or spanish separator'),
    ('35 600', 'the same figure with a french separator'),
    ('8,695', 'the 3.0.0rc2 tool-list figure, before set_header_footer gained its first-page sentence'),
    ('8,712', 'the 3.0.0rc4 tool-list figure, before set_track_changes and the tracked picture swap'),
    ('8.712', 'the same figure with a german or spanish separator'),
    ('8 712', 'the same figure with a french separator'),
    ('111 operations', 'the 3.0.0rc4 operation count, before set_track_changes'),
    ('227 counting', 'the 3.0.0rc4 count by action, before set_track_changes'),
    ('9,082', 'the 3.0.0 tool-list figure, before the list reads gained their caps'),
    ('9.082', 'the same figure with a german or spanish separator'),
    ('9 082', 'the same figure with a french separator'),
    ('8,984', 'the 3.0.0rc6 tool-list figure, before author="assistant" reached the op lines'),
    ('9,025', 'the 3.0.0 tool-list figure before update_now and update_notices'),
    ('9.025', 'the same figure with a german or spanish separator'),
    ('9 025', 'the same figure with a french separator'),
    ('113 operations', 'the 3.0.0 operation count before update_now and update_notices'),
    ('8.984', 'the same figure with a german or spanish separator'),
    ('8 984', 'the same figure with a french separator'),
    ('8,796', 'the tool-list figure before retrack_changes and the placement op lines'),
    ('8.796', 'the same figure with a german or spanish separator'),
    ('8 796', 'the same figure with a french separator'),
    ('112 operations', 'the operation count before retrack_changes'),
    ('228 counting', 'the count by action before retrack_changes'),
    ('8.695', 'the same figure with a german or spanish separator'),
    ('8 695', 'the same figure with a french separator'),
    ('3,341', 'the 3.0.0rc4 test count, before the save-journal and user-Word checks'),
    ('3,370', 'the 3.0.0rc5 test count, before the tracked-change work and the email rule'),
    ('3,526', 'the 3.0.0rc6 test count, before the 3.0.0rc7 fixes and their tests'),
    ('4,046', 'the 3.0.0rc7 count of the development tree, Business-only tests included'),
    ('4,000', 'the 3.0.0rc8 test count, before the 3.0.0rc9 fixes and their tests'),
    ('4,045', 'the 3.0.0rc9 test count, before the 3.0.0rc10 fixes and their tests'),
    ('4,089', 'the 3.0.0rc10 test count, before the 3.0.0rc11 fixes and their tests'),
    ('4,130', 'the 3.0.0rc11 test count, before the 3.0.0rc12 fixes and their tests'),
    ('4,157', 'the 3.0.0rc12 test count before the save fix and its tests'),
    ('4,159', 'the 3.0.0rc12 test count, before the 3.0.0rc13 numbering save fix and its tests'),
    ('4,166', 'the 3.0.0rc13 test count, before the 3.0.0rc14 refusal wording and its tests'),
    ('4,177', 'the 3.0.0rc14 test count, before the 3.0.0rc15 read and edit fixes and their tests'),
    ('4,207', 'the 3.0.0rc15 test count, before the 3.0.0rc16 export refusal and release-document tests'),
    ('4,218', 'the 3.0.0rc16 test count, before the 3.0.0rc17 table-number, watermark and read fixes and their tests'),
    ('9,023', 'the tool-list token count before the 3.0.0rc16 export description'),
    ('4,277', 'the 3.0.0 test count before the update-notice work and its tests'),
    ('4,339', 'the test count before the dialog-step version test'),
    ('4,522', 'the 3.0.1 test count before the anonymize re-scan named the parts it could not search'),
    ('4,481', 'the 3.0.1 test count before the second redaction round, the Word skip banner and the anonymize re-scan tests'),
    ('4,340', 'the test count before the old-launch-settings tests'),
    ('3,336', 'an earlier 3.0.0rc4 test count, before the read-only refusals'),
    ('3.336', 'the same count with a german or spanish separator'),
    ('3 336', 'the same count with a french separator'),
    ('3,318', 'the earlier 3.0.0rc4 test count, before the restore and link checks'),
    ('3.318', 'the same count with a german or spanish separator'),
    ('3 318', 'the same count with a french separator'),
    ('3,083', 'the 3.0.0rc3 test count'),
    ('3.083', 'the same count with a german or spanish separator'),
    ('3 083', 'the same count with a french separator'),
    ('2,982', 'the previous 3.0.0 candidate test count'),
    ('2.982', 'the same count with a german or spanish separator'),
    ('2 982', 'the same count with a french separator'),
    ('2,068', 'the 2.2.0 test count, before the 2.2.1 field-test fixes'),
    ('2.068', 'the same count with a german or spanish separator'),
    ('2 068', 'the same count with a french separator'),
    ('2,174', 'the bf54af4 candidate count, before the M1 repair tests'),
    ('2.174', 'the same count with a german or spanish separator'),
    ('2 174', 'the same count with a french separator'),
    ('2,189', 'the 2.2.1 test count'),
    ('2.189', 'the same count with a german or spanish separator'),
    ('2 189', 'the same count with a french separator'),
    ('222 document operations', 'the 2.x operation count, on the README and the meta description'),
    ('222 operations', 'the 2.x operation count'),
    ('222 across 110', 'the 2.x operation count in the v1.6 comparison'),
    ('110 tools', 'the 2.x flat tool count, a surface that no longer exists'),
    ('10,200', 'the 2.x lite-start figure, a tier that no longer exists'),
    ('10.200', 'the same figure with a german or spanish separator'),
    ('10 200', 'the same figure with a french separator'),
    ('35,500', 'the 2.x full-surface figure, with every pack on'),
    ('35.500', 'the same figure with a german or spanish separator'),
    ('35 500', 'the same figure with a french separator'),
)


def test_every_published_figure_reads_the_same_on_every_surface():
    """A figure published on three surfaces has to be the same figure on all
    three. Checking presence rather than equality keeps the guard honest
    about locale number formatting, which differs by design.

    Looped rather than parametrized on purpose: this repo's collected test
    count is one of the figures below, so a parametrized table would move
    the number it is guarding every time somebody added a row to it."""
    missing = []
    for figure, what, source, *only in PUBLISHED_FIGURES:
        for rel in (only[0] if only else FIGURE_SURFACES):
            if figure not in _read(rel):
                missing.append(f"{rel} does not carry {figure!r} ({what}, "
                               f"measured by {source})")
    assert not missing, (
        "\n".join(missing) + "\nEither a surface was missed by a restamp or "
        "the figure moved and this table was not updated. Re-run the script "
        "that produces it; do not guess the number.")


def test_no_superseded_figure_survives_on_a_published_surface():
    """The regression guard for the defect this file was widened over."""
    found = []
    for stale, what in SUPERSEDED_FIGURES:
        for rel in FIGURE_SURFACES:
            if stale in _read(rel):
                found.append(f"{rel} still carries {stale!r}, {what}")
    assert not found, (
        "\n".join(found) + "\nRestamp from the measuring script rather than "
        "deleting the row.")


def test_every_figure_surface_is_still_a_real_file():
    for rel in FIGURE_SURFACES:
        assert (ROOT / rel).is_file(), rel
