"""Every test is checked for changing the Office user identity (the
registry values Word signs tracked changes and comments with). A test that
changes it fails, and the value is put back first. Checked here against a
scratch registry key, never the real one."""

from __future__ import annotations

import os
import subprocess
import sys
import uuid
from pathlib import Path

import pytest

pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="the Office identity is a Windows registry value")

TESTS = Path(__file__).resolve().parents[1]

INNER = """
import sys
sys.path.insert(0, {tests!r})
import winreg
import conftest as _c
from conftest import _office_identity_unchanged  # noqa: F401  (the autouse guard)


def test_renames_the_office_user():
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, _c._OFFICE_IDENTITY_KEY) as key:
        winreg.SetValueEx(key, "UserName", 0, winreg.REG_SZ, "Someone Else")


def test_leaves_it_alone():
    pass
"""


def test_a_test_that_renames_the_office_user_fails_and_the_name_is_put_back(tmp_path):
    import winreg

    scratch = rf"Software\KS4WTestIdentity-{uuid.uuid4().hex}"
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, scratch) as key:
        winreg.SetValueEx(key, "UserName", 0, winreg.REG_SZ, "The Owner")
        winreg.SetValueEx(key, "UserInitials", 0, winreg.REG_SZ, "TO")
    try:
        inner = tmp_path / "test_inner_identity.py"
        inner.write_text(INNER.format(tests=str(TESTS)), encoding="utf-8")
        env = dict(os.environ, KS4W_TEST_IDENTITY_KEY=scratch)
        proc = subprocess.run(
            [sys.executable, "-X", "utf8", "-m", "pytest", "-q", "-p", "no:cacheprovider",
             "--rootdir", str(tmp_path), str(inner)],
            capture_output=True, text=True, env=env, cwd=str(tmp_path), timeout=300,
            stdin=subprocess.DEVNULL, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        out = proc.stdout + proc.stderr
        assert proc.returncode != 0, out
        assert "changed the Office user identity (UserName" in out, out
        assert "1 error" in out, out  # the renaming test fails at its teardown
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, scratch) as key:
            assert winreg.QueryValueEx(key, "UserName")[0] == "The Owner"
            assert winreg.QueryValueEx(key, "UserInitials")[0] == "TO"
    finally:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, scratch)
