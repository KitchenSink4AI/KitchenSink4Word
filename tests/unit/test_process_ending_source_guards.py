"""The source guards that keep process-ending calls out of ordinary ops.

The two source guards in test_com_lifecycle.py pin "only
bridge._end_owned_word_at_exit can end a process, and only server.main's
exit drain reaches it". Each mutant below adds a route the guards are meant
to forbid to an ordinary op module; the guards must go red on every one."""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[2]

MUTANTS = {
    "os_kill": "import os, signal; os.kill(1234567, signal.SIGTERM)",
    "taskkill_concatenated": 'import subprocess; subprocess.run(["task" + "kill", "/PID", "1"])',
    "terminateprocess_getattr": (
        'import ctypes; getattr(ctypes.windll.kernel32, "Terminate" + "Process")(0, 1)'),
    "end_owned_direct": "from word_mcp.com import bridge as b; b._end_owned_word_at_exit({})",
    "drain_aliased": "from word_mcp.com.bridge import _drain_on_exit as d; d(0)",
}


@pytest.mark.timeout(300)
@pytest.mark.parametrize("name", sorted(MUTANTS))
def test_r3_the_process_ending_guards_catch_each_forbidden_route(name, tmp_path):
    src = tmp_path / "src"
    shutil.copytree(ROOT / "src" / "word_mcp", src / "word_mcp",
                    ignore=shutil.ignore_patterns("__pycache__"))
    target = src / "word_mcp" / "ops" / "backups.py"
    target.write_text(target.read_text("utf-8") + f"\n\ndef _mutant():\n    {MUTANTS[name]}\n",
                      encoding="utf-8")
    env = dict(os.environ, PYTHONPATH=os.pathsep.join([str(src), os.environ.get("PYTHONPATH", "")]))
    res = subprocess.run(
        [sys.executable, "-X", "utf8", "-m", "pytest", "-q", "-p", "no:cacheprovider",
         "-p", "no:randomly", str(ROOT / "tests" / "unit" / "test_com_lifecycle.py"),
         "-k", "end_a_process or only_exit_path"],
        capture_output=True, text=True, cwd=ROOT, env=env, stdin=subprocess.DEVNULL,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    assert "failed" in res.stdout, f"the guards did not catch {name}: {res.stdout[-300:]}"
