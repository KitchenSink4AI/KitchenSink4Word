"""An edit one server answers ok is in the file, even while another server's
hidden Word holds that file.

While server A's hidden Word has document X open read-only (com_validate_opens_clean,
com_export_pdf), server B's insert_paragraphs on X with live='auto' finds the file locked and
takes the live route. It used to find X through the Running Object Table in A's HIDDEN Word,
edit it there and answer ok, and A then closed its copy unsaved: the edit was in no file.

Expected: the live layer works only on a document a person can see (a visible Word or one under
the user's control, and the document's own window visible), so B refuses in plain words or its
edit lands in the file. Each test runs its Word work in a child on a private desktop of its own."""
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


@pytest.mark.timeout(600)
@pytest.mark.parametrize("op", ["validate", "export"])
def test_an_edit_answered_ok_is_in_the_file(tmp_path, op):
    out = tmp_path / "result.json"
    log = tmp_path / "child.txt"
    _code, timed_out = privdesk.run([sys.executable, "-X", "utf8", os.path.join(HERE, "hidden_copy_child.py"), TREE,
                                     str(tmp_path / "w"), str(out), op], str(log), 420)
    assert not timed_out and out.exists(), log.read_text("utf8", "replace")[-2000:]
    res = json.loads(out.read_text("utf8"))
    assert "error" not in res, res["error"]
    assert res.get("a_opened"), res
    answered_ok = not res.get("b_is_error") and (res.get("b_answer") or {}).get("ok", True)
    assert not (answered_ok and not res["edit_in_file"]), (
        "server B answered ok, but its edit went into server A's hidden read-only copy and is in no file: "
        + json.dumps(res["b_answer"])[:600])
