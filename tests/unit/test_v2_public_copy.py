"""Public-copy guards. Stale marketing numbers shipped twice in
launch week (llms.txt claiming the wrong version, the site claiming a
retired tool count). These tests make the failure mode mechanical: the
published operation/tool/token figures must match what the measurement
scripts produce, no retired figure may survive in any public file, and no
public file may carry an em dash in any language.

Public files guarded: README.md, docs/index.html (a redirect stub to the
community site, so it carries no figures), docs/llms.txt. The figures are
pinned in README.md and docs/llms.txt (FIGURE_FILES).
Em-dash sweep also covers docs/MIGRATION_V2.md.
"""

from __future__ import annotations

import functools
import json
import re
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[2]
PUBLIC = [
    ROOT / "README.md",
    ROOT / "docs" / "index.html",
    ROOT / "docs" / "llms.txt",
]
#: The files that carry the published figures. docs/index.html is a redirect
#: stub and carries none.
FIGURE_FILES = [
    ROOT / "README.md",
    ROOT / "docs" / "llms.txt",
]
EM_DASH_FILES = PUBLIC + [ROOT / "docs" / "MIGRATION_V2.md"]


@functools.cache
def _run(script: str) -> str:
    out = subprocess.run(
        [sys.executable, "-X", "utf8", str(ROOT / "scripts" / script)],
        capture_output=True, text=True, encoding="utf-8", cwd=ROOT,
    )
    assert out.returncode == 0, f"{script} failed: {out.stderr}"
    return out.stdout


def _measured():
    """Authoritative figures, straight from the scripts. FAMILY SURFACE:
    measure_surface.py reads the fixed tool list over real stdio."""
    surf = json.loads(_run_json("measure_surface.py"))
    ops = _run("count_operations.py")
    n_ops = int(re.search(r"TOTAL DISTINCT OPERATIONS:\s+(\d+)", ops).group(1))
    return surf, n_ops


@functools.cache
def _run_json(script: str) -> str:
    out = subprocess.run(
        [sys.executable, "-X", "utf8", str(ROOT / "scripts" / script), "--json"],
        capture_output=True, text=True, encoding="utf-8", cwd=ROOT,
    )
    assert out.returncode == 0, f"{script} failed: {out.stderr}"
    return out.stdout.strip().splitlines()[-1]


#: RELEASE GATE. These checks compare the public copy (README, llms.txt,
#: docs/index.html) with what the measuring scripts report for the fixed
#: ten-tool surface. They run in release mode (KS4W_RELEASE_GATE=1, which
#: the release ship gate sets) and are deselected otherwise.
public_copy = pytest.mark.public_copy


@public_copy
def test_published_numbers_match_scripts():
    """Every headline number in the public copy is the script's number."""
    surf, n_ops = _measured()
    assert (surf["tools"], surf["ops"], n_ops) == (10, 115, 231), (
        f"scripts now report tools={surf['tools']} ops={surf['ops']} "
        f"operations={n_ops}; update the public copy AND this test together."
    )
    tokens = surf["approx_tokens"]
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    llms = (ROOT / "docs" / "llms.txt").read_text(encoding="utf-8")
    for name, text in (("README", readme), ("llms.txt", llms)):
        assert str(n_ops) in text, f"{name} is missing the operations count"
        assert str(surf["ops"]) in text, f"{name} is missing the op count"
        assert (f"{tokens / 1000:.1f}k" in text or f"{tokens:,}" in text), (
            f"{name} is missing the measured surface token figure {tokens}"
        )


# Retired figures that must never reappear as current claims. Each entry is
# a compiled pattern; a match in any public file fails the guard.
_STALE = [
    (r"\b107\b", "retired tool count 107"),
    (r"\b182\b", "retired operations count 182 (undercounted delegate "
                 "dispatch; corrected to 187 later)"),
    (r"\b187\b", "retired operations count 187 (missed dispatch carried "
                 "inside caller-supplied dicts, and credited only one "
                 "operation to sibling v1.6 capabilities that landed on the "
                 "same v2 tool; remeasured at 219)"),
    (r"27[,.   ]?000", "retired token bill 27,000"),
    (r"~?27k\b", "retired token bill 27k"),
    (r"2\.5\s*[-–to ]{1,4}3\s*x", "retired get_text 2.5-3x claim"),
    (r"\b2\.5x\b", "retired 2.5x claim"),
    (r"\b946\b", "retired test count 946"),
    (r"\b910\b", "retired test count 910"),
    (r"\b852\b", "retired test count 852"),
    (r"\b4,400\b", "retired stress-call count 4,400"),
    (r"\b4\.400\b", "retired stress-call count 4.400"),
    (r"144\s*token", "retired per-tool average 144 tokens"),
    (r"\b20 tools\b", "retired lite estimate 20 tools"),
    # A token figure: 4,000 after a tilde or before the word for tokens, in
    # any case and in the languages docs/index.html carried it in (German
    # "rund 4.000 Token", Japanese "約 4,000 トークン", Korean "약 4,000 토큰").
    # The bare number was also the 3.0.0rc8 test count (README, llms.txt),
    # which says nothing about the token bill.
    (r"(?i)~\s?4,000\b|\b4,000[-\s]?(?:tokens?\b|トークン|토큰)", "retired lite token estimate 4,000"),
    (r"(?i)~\s?4\.000\b|\b4\.000[-\s]?(?:tokens?\b|トークン|토큰)", "retired lite token estimate 4.000"),
    # Superseded by a later re-measure: delete_paragraphs
    # gained expect_start/expect_end, which grew the published schema.
    (r"\b7[,.   ]?600\b", "retired lite token bill 7,600"),
    (r"~?7\.6k\b", "retired lite token bill 7.6k"),
    (r"\b26[,.   ]?600\b", "retired full token bill 26,600"),
    (r"~?26\.6k\b", "retired full token bill 26.6k"),
    # A feature cycle moved the surface three times, for
    # get_server_info, floating images, and list numbering. Every headline
    # figure it retired is listed here, so a stale one cannot come back.
    (r"\b219\b", "retired operations count 219"),
    (r"\b220\b", "retired operations count 220"),
    (r"7[.,]\s?7k", "retired lite token bill 7.7k"),
    (r"7[,.\s]700", "retired lite token bill 7,700"),
    (r"7[.,]\s?9k", "retired lite token bill 7.9k"),
    (r"7[,.\s]900", "retired lite token bill 7,900"),
    (r"26[.,]\s?[79]k", "retired full token bill 26.7k / 26.9k"),
    (r"27[.,]\s?4k", "retired full token bill 27.4k"),
    # Superseded by later field-test fixes: the live parameter
    # gained a three-value enum on fourteen tools.
    (r"(?<![\d.])9[.,]\s?9k", "retired lite token bill 9.9k"),
    (r"(?<![\d.,])9[,.\s]900\b", "retired lite token bill 9,900"),
    (r"35[.,]\s?2k", "retired full token bill 35.2k"),
    (r"35[,.\s]200\b", "retired full token bill 35,200"),
    # Superseded on the 2.2.1 release branch: four com-live descriptions
    # dropped their "aborts after timeout" clause, which stopped being true
    # once nothing force-ends Word.
    (r"35[.,]\s?6k", "retired full token bill 35.6k"),
    (r"35[,.\s]600\b", "retired full token bill 35,600"),
    # Superseded by the 3.0 surface: ten fixed tools, no lite core and no
    # packs. These are the 2.x headline figures.
    (r"\b222\b", "retired 2.x operations count 222"),
    (r"10[,. \u00a0\u202f]200\b", "retired 2.x lite token bill 10,200"),
    (r"~?10\.2k\b", "retired 2.x lite token bill 10.2k"),
    (r"35[,. \u00a0\u202f]500\b", "retired 2.x full token bill 35,500"),
    (r"~?35\.5k\b", "retired 2.x full token bill 35.5k"),
    (r"\b29[- ]tools?\b", "retired 2.x lite core size 29 tools"),
    # Superseded in 3.0.0rc9: get_outline took an offset.
    (r"(?<![\d.,])9[,.   ]?021\b", "retired token bill 9,021"),
]


#: Lines that carry a PER-PACK bill rather than a headline figure. The stale
#: list above retires lite and full bills, and a per-pack bill is free to land
#: on a number a headline once used: academic measures ~7.6k on the older
#: estimator, which is also the lite bill this repo retired in September. Pack
#: rows have their own guard (test_readme_pack_table_matches_measurement reads
#: them straight off packs.pack_cost), so dropping them here loses no coverage.
_PACK_BILL_LINE = re.compile(
    r"^\|\s*\*{0,2}(lite|references|review|academic|assembly|media-forms|"
    r"com-live|protection-io|Full surface)\b|^- Pack costs, from"
)


def _without_pack_bills(text: str) -> str:
    return "\n".join(
        line for line in text.splitlines() if not _PACK_BILL_LINE.match(line)
    )


def test_no_stale_figures_in_public_copy():
    for path in PUBLIC:
        text = _without_pack_bills(path.read_text(encoding="utf-8"))
        for pat, why in _STALE:
            m = re.search(pat, text)
            assert m is None, (
                f"{path.name}: {why} still present near "
                f"{text[max(0, m.start()-25):m.start()+25]!r}"
            )


def test_the_retired_token_figure_is_caught_in_every_language():
    """The roadmap line docs/index.html once carried, in each of its languages,
    trips the guard; the published test count does not."""
    retired = [
        "a lite core of about 20 tools (roughly 4,000 tokens) and capability packs",
        "un núcleo ligero de unas 20 herramientas (unos 4.000 tokens)",
        "会话从约 20 件工具的精简内核(约 4,000 token)启动",
        "mit einem Lite-Kern von etwa 20 Werkzeugen (rund 4.000 Token)",
        "セッションは約 20 ツールのライトコア(約 4,000 トークン)で始まり",
        "세션은 약 20개 도구의 라이트 코어(약 4,000 토큰)로 시작하고",
        "a lite core of ~4,000",
    ]
    token_rules = [pat for pat, why in _STALE if "4,000" in why or "4.000" in why]
    for line in retired:
        assert any(re.search(pat, line) for pat in token_rules), line
    for line in ("The suite has 4,000 tests. 96 of them drive a real Word window",
                 "Test evidence for v3.0.0rc8: 4,000 tests, including adversarial cases"):
        assert not any(re.search(pat, line) for pat, _why in _STALE), line


#: A bare 189, not the tail of a larger number: the 2.2.1 test count is
#: 2,189 (2.189 / 2 189 in the locales), which says nothing about v1.6.
_BARE_189 = re.compile(r"(?<!\d[,.   ])(?<!\d)189(?!\d)")


def test_189_only_as_v1_history():
    """189 was the v1.6 tool count. It may appear only where a line names
    v1.6/v1.x/migration context, never as a current claim."""
    for path in PUBLIC:
        for i, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
            if not _BARE_189.search(line):
                continue
            low = line.lower()
            assert ("v1.6" in low or "v1.x" in low or "migrat" in low), (
                f"{path.name}:{i}: bare 189 not qualified as v1 history: "
                f"{line.strip()[:90]!r}"
            )


_SRC_TOOLS_CLAIM = re.compile(r"\b(\d+)\+?\s+(?:v1(?:\.6|\.x)?\s+)?tools\b")


def test_src_tool_counts_are_measured_figures():
    """The server's own source is public copy too: get_workflows serves
    ops/workflows.py prose straight to the agent. Every tool-count claim
    under src/ must be a number something measures: the fixed surface's
    tools or ops, the engine functions, or the shipped migration map's v1
    entry count."""
    surf, _ = _measured()
    v1_tools = len(
        json.loads(
            (ROOT / "migration" / "v1_to_v2.json").read_text(encoding="utf-8")
        )["tools"]
    )
    allowed = {surf["tools"], surf["ops"], surf["ops"] - 1, v1_tools}
    for py in sorted((ROOT / "src").rglob("*.py")):
        lines = py.read_text(encoding="utf-8").splitlines()
        for i, line in enumerate(lines, 1):
            for m in _SRC_TOOLS_CLAIM.finditer(line):
                claimed = int(m.group(1))
                assert claimed in allowed, (
                    f"{py.relative_to(ROOT)}:{i} claims {claimed} tools; "
                    f"measured figures are {sorted(allowed)}. Line: "
                    f"{line.strip()[:90]!r}"
                )


@public_copy
def test_readme_surface_table_matches_measurement():
    """Every tool of the fixed surface has a README row carrying the op
    count and token figure measure_surface.py reports."""
    surf, _ = _measured()
    lines = (ROOT / "README.md").read_text(encoding="utf-8").splitlines()
    for row in surf["rows"]:
        cands = [ln for ln in lines if ln.startswith(f"| `{row['tool']}` ")
                 or ln.startswith(f"| {row['tool']} ")]
        assert cands, f"README surface table has no row for {row['tool']!r}"
        assert f" {row['ops']} " in cands[0], (row, cands[0])


@public_copy
def test_token_headlines_match_measurement():
    """The fixed-surface token figure appears in every public file."""
    surf, _ = _measured()
    n = surf["approx_tokens"]
    comma = f"{n:,}"
    variants = [f"{n / 1000:.1f}k", comma] + [comma.replace(",", s)
                                             for s in (".", " ", " ", " ")]
    for path in FIGURE_FILES:
        text = path.read_text(encoding="utf-8")
        assert any(v in text for v in variants), (path.name, variants)


def test_no_em_dashes_in_any_public_file():
    for path in EM_DASH_FILES:
        text = path.read_text(encoding="utf-8")
        assert "—" not in text, f"{path.name} contains an em dash"


def test_mcp_name_marker_survives():
    first = (ROOT / "README.md").read_text(encoding="utf-8").splitlines()[0]
    assert first == (
        "<!-- mcp-name: io.github.KitchenSink4AI/kitchensink4word -->"
    ), "README line 1 mcp-name marker was lost in the rewrite"


def test_non_affiliation_disclaimer_present():
    for path in (ROOT / "README.md", ROOT / "docs" / "llms.txt"):
        text = path.read_text(encoding="utf-8")
        # Two wordings are in use: "Not affiliated with or endorsed by
        # Microsoft" (page, llms.txt) and "Not affiliated with, endorsed by,
        # or sponsored by Microsoft" (README, NOTICE).
        assert re.search(
            r"Not affiliated with,? (?:or )?endorsed by(?:, or sponsored by)?"
            r" Microsoft", text), (
            f"{path.name} is missing the non-affiliation disclaimer"
        )


# Version stamps nothing checked before 2.2.1. test_update_check pins the
# package __init__ to pyproject; every other place the number lives was
# bumped by hand at each release with nothing to catch a miss: the registry
# entry (twice), the bundle manifest and its uvx pin, and the two llms.txt
# lines an agent reads first. Ported from KitchenSink4XL 1.2.5.


def _pyproject_version() -> str:
    import tomllib

    return tomllib.loads(
        (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    )["project"]["version"]


def test_version_is_consistent_across_manifests():
    """pyproject, server.json (entry and package), and the bundle manifest
    (version and uvx pin) name one version. A stale uvx pin installs the
    previous release from a bundle labelled with the new one."""
    version = _pyproject_version()
    server_json = json.loads(
        (ROOT / "server.json").read_text(encoding="utf-8"))
    manifest = json.loads(
        (ROOT / "bundle" / "manifest.json").read_text(encoding="utf-8"))
    found = {
        "server.json version": server_json["version"],
        "server.json packages[0].version": server_json["packages"][0]["version"],
        "bundle/manifest.json version": manifest["version"],
        "bundle/manifest.json uvx pin": manifest["server"]["mcp_config"]["args"],
    }
    expected = {
        "server.json version": version,
        "server.json packages[0].version": version,
        "bundle/manifest.json version": version,
        "bundle/manifest.json uvx pin": [f"kitchensink4word=={version}"],
    }
    wrong = {k: v for k, v in found.items() if v != expected[k]}
    assert not wrong, (
        f"these stamps do not match pyproject version {version}: {wrong}")


@public_copy
def test_llms_txt_version_lines_match_the_package_version():
    """The Release line and the test-evidence line both name the version
    being shipped, and each appears exactly once."""
    version = _pyproject_version()
    lines = (ROOT / "docs" / "llms.txt").read_text(
        encoding="utf-8").splitlines()
    release = [ln for ln in lines if ln.startswith("Release:")]
    assert release == [f"Release: v{version}"], (
        f"docs/llms.txt Release line(s) {release!r} do not match pyproject "
        f"version {version}")
    evidence = [m.group(1) for ln in lines
                for m in [re.match(r"- Test evidence for v(\S+?):", ln)] if m]
    assert evidence == [version], (
        f"docs/llms.txt test-evidence line names {evidence!r}, not pyproject "
        f"version {version}")


#: Every release link in the public copy is versionless: the latest release
#: page, or the latest release's bundle. A link pinned to a tag
#: (releases/download/vX.Y.Z/... or releases/tag/...) would keep serving that
#: release after the next one ships. (The product page that once carried the
#: download panel is now a redirect stub; README.md carries the link.)
_RELEASE_LINK = re.compile(
    r"https://github\.com/KitchenSink4AI/KitchenSink4Word/releases/"
    r"[A-Za-z0-9_./-]*")


def test_release_links_track_the_latest_release():
    links = []
    for path in FIGURE_FILES:
        links += [(path.name, ln) for ln in _RELEASE_LINK.findall(
            path.read_text(encoding="utf-8"))]
    assert links, "README.md carries no release link"
    pinned = sorted({(n, ln) for n, ln in links
                     if not re.fullmatch(r".*/releases/latest(/download/[A-Za-z0-9_.-]+)?", ln)})
    assert not pinned, f"release links pinned to a tag or version: {pinned}"
