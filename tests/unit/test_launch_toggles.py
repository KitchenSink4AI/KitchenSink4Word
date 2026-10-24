"""The .mcpb launch toggles are gone (family surface).

Released 2.x bundles carried two Claude Desktop tick boxes, "Load every
tool at startup" (KS4W_ALL_TOOLS) and "Lock the tool set"
(KS4W_LOCK_TOOLS), plus the power-user pins KS4W_MODE and
KS4W_PACK_POLICY. Every operation is now listed from the first message, so
none of the four does anything. What this file pins:

1. THE BUNDLE no longer offers either tick box or maps either variable.
2. AN OLD DEFAULT NEVER STOPS THE SERVER. Saved configurations and released
   bundles set them (MODE=lite, PACK_POLICY=auto, ALL_TOOLS and LOCK_TOOLS
   false, an empty string); each is accepted, recorded, and reported with
   ONE stderr line per start (copy slot LEGACY_SETTING_NOTICE). The fixed
   surface is unchanged by them. A value that limited the tools still stops
   the start (the full matrix is in test_old_launch_settings.py).
3. The new launch settings (KS4W_READ_ONLY, KS4W_FORBID) are the only ones
   that narrow the surface; they are tested in test_family_surface.py and,
   over real stdio, in test_family_stdio.py.
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from word_mcp import server
from word_mcp.settings import LEGACY_SETTINGS, Settings
from word_mcp.surface import copy, plan

MANIFEST = Path(__file__).resolve().parents[2] / "bundle" / "manifest.json"


def test_the_bundle_offers_no_tool_loading_tick_boxes():
    m = json.loads(MANIFEST.read_text("utf-8"))
    assert "all_tools" not in m.get("user_config", {})
    assert "lock_tools" not in m.get("user_config", {})
    env = m["server"]["mcp_config"].get("env", {})
    for name in LEGACY_SETTINGS:
        assert name not in env, name
    assert "user_config.all_tools" not in json.dumps(m)
    assert "user_config.lock_tools" not in json.dumps(m)


_OLD_DEFAULTS = {"KS4W_MODE": ["lite", "full", "everything"], "KS4W_PACK_POLICY": ["auto"],
                 "KS4W_ALL_TOOLS": ["true", "false", "1", "0"],
                 "KS4W_LOCK_TOOLS": ["false", "0"]}


@pytest.mark.parametrize("name", LEGACY_SETTINGS)
def test_an_old_default_starts_with_the_full_surface(name):
    for value in [*_OLD_DEFAULTS[name], ""]:
        s = Settings.from_env({name: value})
        assert s.legacy_set == ((name,) if value.strip() else ())
        p = plan.build(s)
        assert p.op_count() == 115 and len(p.tools) == 10


def test_all_the_ignored_names_get_one_stderr_line(capsys):
    env = {"KS4W_MODE": "lite", "KS4W_ALL_TOOLS": "true", "KS4W_LOCK_TOOLS": "false"}
    s = Settings.from_env(env)
    server._legacy_notices(s)
    err = capsys.readouterr().err
    assert err.count("\n") == 1, err
    for name in env:
        assert err.count(name) == 1, (name, err)
    assert "{names}" not in err and copy.LEGACY_SETTING_NOTICE.split("{names}")[0] in err


def test_no_legacy_setting_no_notice(capsys):
    server._legacy_notices(Settings.from_env({}))
    assert capsys.readouterr().err == ""
