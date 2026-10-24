"""The tracked changes this server writes, judged by Word itself.

Each document is built through the server (a tracked replace that marks only
the changed words, one across another author's insertion, one inside the
author's own insertion, a new word splitting another author's insertion, the
Track Changes switch, and a tracked picture swap). A PRIVATE hidden Word
opens it, and Word's own Accept All and Reject All must give exactly the
text the server's own resolver gives; the switch must read as set, and the
picture swap must leave one picture of the right size either way. The
server's com_validate_opens_clean must call each file clean. Nothing
attaches to a user's Word (hidden_word.guard), and only Words started here
are ended, by PID and creation time.
"""

from __future__ import annotations

import shutil
import struct
import zlib
from pathlib import Path

import pytest

import family_harness as fh
import hidden_word as hw
import tracked_docs as td
from word_mcp import server as srv

pytestmark = [pytest.mark.hidden_word,
              pytest.mark.skipif(not hw.word_available(), reason="needs Word installed")]

ME, OTHER = "Pat Lee", "Kim Park"


@pytest.fixture
def no_word_left(monkeypatch):
    yield from hw.server_words_checked(monkeypatch)


def _png(path: Path, w: int, h: int, rgb) -> str:
    raw = b"".join(b"\x00" + bytes(rgb) * w for _ in range(h))

    def chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF))
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return str(path)


def _text_cases(tmp_path) -> list[tuple[str, str, str]]:
    """(file, text Word must show after Accept All, after Reject All)."""
    cases = []

    def case(name, paragraph, find, replace):
        f = td.make(tmp_path / f"{name}.docx", paragraph)
        srv.search_and_replace(f, [{"find": find, "replace": replace}], track=True, author=ME)
        cases.append((f, td.accepted(f), td.rejected(f)))

    case("append", td.run("We note a limit addressed later. Next."),
         "a limit addressed later.", "a limit addressed later. The model applies.")
    case("cross", td.ins("health", OTHER) + td.run(". The Pilot Model holds."),
         "health. The", "wellbeing; the")
    case("own", td.run("Lead: ") + td.ins("Word Count: 8427", ME) + td.run(" end."),
         "Word Count: 8427", "Word Count: 8445")
    case("split", td.run("Lead: ") + td.ins("Word Count: 8427", OTHER) + td.run(" end."),
         "Word Count", "Word total Count")
    return cases


def _resolved_in_word(word, path: str, how: str) -> tuple[str, int, list]:
    copy = Path(path + f".{how}.docx")
    shutil.copyfile(path, copy)
    doc = word.open(str(copy))
    if how == "accept":
        doc.Revisions.AcceptAll()
    else:
        doc.Revisions.RejectAll()
    text = doc.Paragraphs(1).Range.Text.rstrip("\r")
    sizes = [[round(float(s.Width)), round(float(s.Height))] for s in doc.InlineShapes]
    return text, int(doc.Revisions.Count), sizes


@pytest.mark.timeout(600)
def test_word_resolves_the_tracked_changes_exactly_as_the_server_does(tmp_path, no_word_left):
    cases = _text_cases(tmp_path)
    switch = td.make(tmp_path / "switch.docx", td.run("Track Changes switch."))
    srv.set_track_changes(switch, enabled=True)
    pic = td.make(tmp_path / "picture.docx", td.run("Figure 1."))
    srv.insert_image(pic, _png(tmp_path / "old.png", 40, 20, (200, 30, 30)), width_pt=144)
    srv.set_image(pic, image_id=0, source=_png(tmp_path / "new.png", 20, 40, (30, 30, 200)),
                  track=True, author=ME)

    h = fh.start()
    with hw.guard(tmp_path):
        for f in [c[0] for c in cases] + [switch, pic]:
            out, err, _ = h.call("word_app", {"op": "com_validate_opens_clean",
                                              "args": {"file_path": f}})
            assert not err and out["opens_clean"] is True, (f, out)
        word = hw.HiddenWord()
        try:
            for f, accepted, rejected in cases:
                assert _resolved_in_word(word, f, "accept")[:2] == (accepted, 0), f
                assert _resolved_in_word(word, f, "reject")[:2] == (rejected, 0), f
            assert bool(word.open(switch).TrackRevisions) is True
            assert _resolved_in_word(word, pic, "accept")[2] == [[144, 288]]
            assert _resolved_in_word(word, pic, "reject")[2] == [[144, 72]]
        finally:
            word.close()
