"""A merge in a folder where users may write but not change permissions
finishes or refuses at once, and never leaves Word blocked.

In such a folder (OWNER RIGHTS: Modify) Windows refuses a new folder with owner-only permissions.
The merge's work folder used to come from tempfile.mkdtemp, which asks for exactly that, takes
the refusal for a name clash and tries again up to 2,147,483,647 times: the merge never ended,
held the COM lock, and every later Word call answered WordBusy until the server restarted.

Expected: the merge works there (its work folder takes the folder's own permissions, as every
other file the server writes does) or refuses at once in plain words, and the next Word call is
not blocked. The test runs its Word work in a child on a private desktop of its own."""
from __future__ import annotations

import json
import os
import sys

import pytest
from pathlib import Path

import hidden_word as hw
import private_desktop as privdesk

HERE = os.path.dirname(os.path.abspath(__file__))
TREE = str(Path(__file__).resolve().parents[2])  # the repository

privdesk.DESKTOP = f"ks4w-own-{os.getpid()}"

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(sys.platform != "win32", reason="Word on Windows"),
              pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")]


@pytest.mark.timeout(400)
def test_a_merge_in_an_owner_rights_folder_ends_and_frees_word(tmp_path):
    out = tmp_path / "result.json"
    log = tmp_path / "child.txt"
    _code, timed_out = privdesk.run([sys.executable, "-X", "utf8", os.path.join(HERE, "permissions_folder_child.py"), TREE,
                                     str(tmp_path / "w"), str(out)], str(log), 300)
    assert not timed_out and out.exists(), log.read_text("utf8", "replace")[-2000:]
    res = json.loads(out.read_text("utf8"))
    assert "error" not in res, res["error"]
    merge = res["merge"]
    plain_refusal = not merge["ok"] and "WordBlocked" not in merge.get("error", "")
    assert (merge["ok"] and merge["output_exists"]) or plain_refusal, f"the merge never finished: {res}"
    assert res["next_com_call"]["ok"], f"the next Word call was blocked by the stuck merge: {res}"
