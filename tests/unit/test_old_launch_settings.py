"""Old launch settings from earlier versions no longer stop an upgrade.

A user who upgrades keeps the launch configuration the old bundle wrote:
KS4W_MODE=lite, and the bundle defaults KS4W_ALL_TOOLS=false and
KS4W_LOCK_TOOLS=false. The four retired settings are classified together
(trimmed, case-insensitive):

- OLD DEFAULTS are accepted and ignored, listed in one stderr line and in the
  status output: MODE lite / full / everything; PACK_POLICY auto; ALL_TOOLS a
  valid boolean; LOCK_TOOLS a false boolean. A blank value is accepted and
  not listed.
- ANYTHING THAT LIMITED THE TOOLS (or is not understood) refuses the start:
  MODE any other value, PACK_POLICY locked or unknown, LOCK_TOOLS true or
  unknown, ALL_TOOLS unknown. One refusal refuses the start even when the
  other settings are accepted.

Present-day settings (READ_ONLY, FORBID) keep their exact enforcement next to
an accepted old MODE. No value is ever echoed.
"""

from __future__ import annotations

import json
import subprocess

import pytest

import family_harness as fh
from word_mcp import server
from word_mcp.settings import LEGACY_SETTINGS, Settings, SettingsError
from word_mcp.surface import copy, plan

MODE, POLICY, ALL, LOCK = LEGACY_SETTINGS

ACCEPTED = [
    (MODE, "lite"), (MODE, "full"), (MODE, "everything"),
    (MODE, "LITE"), (MODE, "  Full  "), (MODE, "Everything"),
    (POLICY, "auto"), (POLICY, "AUTO"), (POLICY, " Auto "),
    *[(ALL, v) for v in ("1", "true", "on", "yes", "0", "false", "off", "no",
                         "FALSE", " True ", "Off")],
    *[(LOCK, v) for v in ("0", "false", "off", "no", "False", " NO ")],
]
BLANK = [(n, v) for n in LEGACY_SETTINGS for v in ("", "   ")]
REFUSED = [
    (MODE, "references,review"), (MODE, "references"), (MODE, "lite,review"),
    (MODE, "garbage"), (MODE, "locked"), (MODE, "all"),
    (POLICY, "locked"), (POLICY, "LOCKED"), (POLICY, "strict"),
    (ALL, "perhaps"), (ALL, "2"), (ALL, "lite"),
    (LOCK, "1"), (LOCK, "true"), (LOCK, "on"), (LOCK, "yes"), (LOCK, " TRUE "),
    (LOCK, "maybe"),
]


def _build(env):
    return plan.build(Settings.from_env(env))


# --------------------------------------------------------- the classification


def test_no_env_means_nothing_ignored():
    s = Settings.from_env({})
    assert s.legacy_set == ()
    p = plan.build(s)
    assert p.op_count() == 115 and len(p.tools) == 10


@pytest.mark.parametrize("name,value", ACCEPTED)
def test_an_old_default_is_accepted_ignored_and_recorded(name, value):
    s = Settings.from_env({name: value})
    assert s.legacy_set == (name,)
    p = plan.build(s)
    assert p.op_count() == 115 and len(p.tools) == 10


@pytest.mark.parametrize("name,value", BLANK)
def test_a_blank_value_is_accepted_and_not_listed(name, value):
    assert Settings.from_env({name: value}).legacy_set == ()


def test_the_old_bundle_defaults_together_with_mode_lite():
    env = {MODE: "lite", ALL: "false", LOCK: "false"}
    assert Settings.from_env(env).legacy_set == (MODE, ALL, LOCK)
    env = {MODE: "lite", POLICY: "auto", ALL: "false", LOCK: "false"}
    assert Settings.from_env(env).legacy_set == (MODE, POLICY, ALL, LOCK)


@pytest.mark.parametrize("name,value", REFUSED)
def test_a_value_that_limited_the_tools_refuses_alone(name, value):
    with pytest.raises(SettingsError) as exc:
        Settings.from_env({name: value})
    said = str(exc.value)
    assert said == copy.RETIRED_LOCK_REFUSAL.replace("{name}", name)
    assert said.count(name) == 2
    assert "KS4W_READ_ONLY=1" in said and "KS4W_FORBID=" in said


@pytest.mark.parametrize("name,value", REFUSED)
def test_a_refused_value_still_refuses_next_to_mode_lite(name, value):
    env = {MODE: "lite", name: value}
    with pytest.raises(SettingsError) as exc:
        Settings.from_env(env)
    assert name in str(exc.value)
    # and next to every other accepted old default
    env = {MODE: "lite", POLICY: "auto", ALL: "false", LOCK: "false", name: value}
    with pytest.raises(SettingsError) as exc:
        Settings.from_env(env)
    assert name in str(exc.value)


def test_a_refused_value_is_never_echoed():
    for name, value in ((MODE, "secretpack,review"), (POLICY, "hushhush"),
                        (ALL, "zzqqx"), (LOCK, "sneaky")):
        with pytest.raises(SettingsError) as exc:
            Settings.from_env({name: value})
        assert value not in str(exc.value)


def test_present_day_settings_still_refuse_next_to_an_old_default():
    for env in ({MODE: "lite", "KS4W_READ_ONLY": "maybe"},
                {MODE: "lite", "KS4W_MAX_OUTPUT_CHARS": "abc"},
                {MODE: "lite", "KS4W_AUTHOR": "nobody"}):
        with pytest.raises(SettingsError):
            Settings.from_env(env)
    with pytest.raises(SettingsError):
        fh.start(Settings.from_env({MODE: "lite", "KS4W_FORBID": "no_such_op"}))


# ------------------------------------------- present-day restrictions still hold


def test_read_only_still_hides_the_writing_tools_next_to_mode_lite():
    h = fh.start(Settings.from_env({MODE: "lite", "KS4W_READ_ONLY": "1"}))
    assert [t.name for t in h.list_tools()] == ["word_read", "word_help"]
    out, err, _ = h.call("word_read", {"op": "insert_paragraphs"})
    assert err and out["error"]["code"] == "NOT_AVAILABLE"
    info, _, _ = h.call("word_read", {"op": "get_server_info"})
    assert info["surface"]["read_only"] is True
    assert info["surface"]["legacy_settings_ignored"] == [MODE]


def test_forbid_still_removes_ops_next_to_mode_lite():
    h = fh.start(Settings.from_env({MODE: "lite", ALL: "false", LOCK: "false",
                                    "KS4W_FORBID": "word_count,word_media"}))
    tools = {t.name: t for t in h.list_tools()}
    assert "word_media" not in tools
    assert "word_count" not in tools["word_read"].inputSchema["properties"]["op"]["enum"]
    out, err, _ = h.call("word_read", {"op": "word_count", "args": {"file_path": "x.docx"}})
    assert err and out["error"]["code"] == "NOT_AVAILABLE"
    info, _, _ = h.call("word_read", {"op": "get_server_info"})
    assert info["surface"]["forbidden"] == ["word_count", "word_media"]
    assert info["surface"]["legacy_settings_ignored"] == [MODE, ALL, LOCK]


def test_status_lists_the_ignored_names_only():
    h = fh.start(Settings.from_env({MODE: " Lite ", POLICY: "auto"}))
    info, _, res = h.call("word_read", {"op": "get_server_info"})
    assert info["surface"]["legacy_settings_ignored"] == [MODE, POLICY]
    assert info["surface"]["tools"] == 10 and info["surface"]["ops"] == 115
    assert "lite" not in res.content[0].text.lower().replace("legacy_settings_ignored", "")


# ------------------------------------------------------------- the notice


def test_one_notice_line_and_nothing_on_stdout(capsys):
    s = Settings.from_env({MODE: "Everything", POLICY: "auto", ALL: "false", LOCK: "false"})
    server._legacy_notices(s)
    cap = capsys.readouterr()
    assert cap.out == ""
    assert cap.err.count("\n") == 1
    line = cap.err.strip()
    assert line.startswith("[kitchensink4word] Ignored old settings: ")
    assert f"{MODE}, {POLICY}, {ALL}, {LOCK}." in line
    assert "KS4W_READ_ONLY=1" in line and "KS4W_FORBID=<tool or op names>" in line
    assert "Remove these settings to stop this notice." in line
    assert "everything" not in line.lower().replace("every tool", "")
    assert "{" not in line.replace("<tool or op names>", "")


def test_no_ignored_setting_no_notice(capsys):
    server._legacy_notices(Settings.from_env({MODE: "", ALL: " "}))
    cap = capsys.readouterr()
    assert cap.out == "" and cap.err == ""


# ------------------------------------------------------ a real stdio start


def _run_start_only(env):
    res = subprocess.run(fh.launch_cmd(), stdin=subprocess.DEVNULL, capture_output=True,
                         env=fh._env(env), timeout=60,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    return res.returncode, res.stdout.decode("utf-8", "replace"), \
        res.stderr.decode("utf-8", "replace")


def test_a_real_start_with_mode_lite_lists_the_full_surface():
    env = {MODE: "lite", ALL: "false", LOCK: "false"}
    res = fh.stdio_session([("word_read", {"op": "get_server_info"})], env=env)
    assert len(res["tools"]) == 10
    assert [t["name"] for t in res["tools"]] == [
        "word_read", "word_edit", "word_format", "word_structure", "word_media",
        "word_review", "word_references", "word_document", "word_app", "word_help"]
    info = json.loads(res["results"][0]["text"])
    assert info["surface"]["ops"] == 115
    assert info["surface"]["legacy_settings_ignored"] == [MODE, ALL, LOCK]
    notice = [ln for ln in res["stderr"].splitlines() if "Ignored old settings" in ln]
    assert len(notice) == 1, res["stderr"]
    assert f"{MODE}, {ALL}, {LOCK}." in notice[0]


def test_a_real_start_writes_nothing_to_stdout_before_the_handshake():
    code, out, err = _run_start_only({MODE: "lite"})
    assert out == "", out
    assert err.count("Ignored old settings") == 1, err
    assert MODE in err


def test_a_real_start_with_a_refused_value_stops_with_one_line_and_clean_stdout():
    code, out, err = _run_start_only({MODE: "lite", LOCK: "true"})
    assert code == 2 and out == ""
    assert err.strip().count("\n") == 0
    assert LOCK in err and "Ignored old settings" not in err
