"""anonymize_for_review searches the whole saved file for the names it
anonymized and says where one is still found.

The op stays a reversible review aid: its behaviour and its ok value are
unchanged. Only the report is added, from the same scanner redact_text uses
for its own check after the save. Every document is synthetic; the names are
invented.
"""

from __future__ import annotations

import hashlib
import zipfile
from pathlib import Path

import test_redaction_verified_clean as T
import word_mcp.server as srv
from word_mcp.ops import anonymize as an

REV = 'w:author="Quinn Example" w:date="2026-01-01T00:00:00Z"'
HINT = "to remove a name for good, use redact_text"


def _md5(path) -> str:
    return hashlib.md5(Path(path).read_bytes()).hexdigest()


def _manuscript(tmp_path, *, header=None, comment=None, deletion=None, name="ms.docx") -> str:
    f = T.new_doc(tmp_path, name, ["Opening paragraph about legitimacy.",
                                   "Harper (1999) shows that legitimacy matters."])
    if header:
        srv.set_header_footer(f, part="header", text=header, backup=False)
    if comment:
        srv.manage_comment(f, action="add", text=comment, author="Quinn Example",
                           location={"search": {"text": "Opening paragraph"}}, backup=False)
    if deletion:
        T.inject(f, f'<w:p><w:del w:id="91" {REV}><w:r><w:delText xml:space="preserve">'
                    f'{deletion}</w:delText></w:r></w:del><w:r><w:t>kept text.</w:t></w:r></w:p>')
    return f


def _run(f, tmp_path, names=("Lena Harper",)):
    out = srv.anonymize_for_review(f, list(names), mapping_path=str(tmp_path / "map.json"))
    assert out.get("ok", True) is not False, out
    return out


def _rows(out) -> dict:
    return {(r["name"], r["location"]): r["count"] for r in out["remaining_mentions"]}


def test_a_name_left_in_a_header_a_comment_and_a_tracked_deletion_is_listed(tmp_path):
    f = _manuscript(tmp_path, header="Running head: Harper manuscript",
                    comment="Ask Harper about this.", deletion="Written by Harper. ")
    out = _run(f, tmp_path)
    rows = _rows(out)
    assert rows[("Harper", "header")] == 1
    assert rows[("Harper", "comment")] == 1
    assert rows[("Harper", "tracked change")] == 1
    # the narrative citation in the body was masked; nothing else is left there
    assert ("Harper", "body text") not in rows
    assert out["names_remaining"] == 3
    # the first key is the plain statement, with the count and the hint
    assert list(out)[0] == "summary"
    assert out["summary"].startswith("Not every mention was replaced: 3 mentions")
    assert HINT in out["summary"]
    # the op's own answer is unchanged
    assert out["changed"]["self_citations"] == 1
    assert out["mapping_path"].endswith("map.json")


def test_a_clean_output_reports_zero_and_no_summary_line(tmp_path):
    f = _manuscript(tmp_path)
    out = _run(f, tmp_path)
    assert out["names_remaining"] == 0
    assert out["remaining_mentions"] == []
    assert "summary" not in out
    assert out["changed"]["self_citations"] == 1


def test_the_original_file_is_untouched_by_the_report(tmp_path):
    from pathlib import Path as _P

    from word_mcp.ops import backups as _backups

    f = _manuscript(tmp_path, header="Harper header")
    original = _md5(f)
    out = _run(f, tmp_path)
    saved = _md5(f)
    assert saved != original  # the op anonymized the file in place, as before
    # the report is read only: scanning the saved file again changes no byte
    again = an.rescan_saved(f, ["Lena Harper"])
    assert _md5(f) == saved
    assert again["names_remaining"] == out["names_remaining"] == 1
    # the file as it was before the op is held, byte for byte, in the snapshot
    snap = _backups._auto_snapshot_path(_P(f).resolve(), out["snapshot"])
    assert snap is not None and _md5(snap) == original


def test_the_op_still_masks_and_writes_the_mapping_when_names_remain(tmp_path):
    f = _manuscript(tmp_path, comment="Harper wrote this.")
    out = _run(f, tmp_path)
    assert out["names_remaining"] == 1
    assert (tmp_path / "map.json").exists()
    assert "Author (1999)" in T.all_xml_text(f)


def test_a_full_name_and_its_surname_are_one_mention(tmp_path):
    f = _manuscript(tmp_path, header="Lena Harper, Example University")
    out = _run(f, tmp_path)
    assert out["names_remaining"] == 1
    assert _rows(out) == {("Lena Harper", "header"): 1}


def test_case_is_ignored_and_only_whole_words_count(tmp_path):
    f = _manuscript(tmp_path, header="HARPER and harper and Harperton")
    out = _run(f, tmp_path)
    assert out["names_remaining"] == 2
    assert _rows(out) == {("Harper", "header"): 2}


def test_a_footer_and_the_metadata_are_named_by_place(tmp_path):
    f = _manuscript(tmp_path, header=None)
    srv.set_header_footer(f, part="footer", text="Page of Harper", backup=False)
    T.inject(f, "<w:p><w:r><w:t>Plain closing.</w:t></w:r></w:p>")
    srv.set_document_properties(f, title="Notes by Harper", backup=False)
    out = _run(f, tmp_path)
    rows = _rows(out)
    assert rows[("Harper", "footer")] == 1
    assert rows[("Harper", "metadata")] == 1


def test_the_list_is_bounded_and_the_rest_counted(tmp_path):
    names = [f"Zed{chr(97 + i)}" for i in range(an.REMAINING_ROWS + 3)]
    f = _manuscript(tmp_path, header=" ".join(names))
    out = _run(f, tmp_path, names=names)
    assert len(out["remaining_mentions"]) == an.REMAINING_ROWS
    assert out["remaining_mentions_omitted"] == 3
    assert out["names_remaining"] == len(names)


def test_a_file_that_cannot_be_re_read_is_reported_not_checked(tmp_path):
    out = an.add_rescan({"changed": {}}, an.rescan_saved(str(tmp_path / "missing.docx"),
                                                         ["Lena Harper"]))
    assert out["names_remaining"] is None
    assert out["summary"].startswith("The saved file could not be re-read")
    assert HINT in out["summary"]


def _embed(f, name="word/embeddings/Microsoft_Excel_Worksheet1.xlsx", data=b"PK\x03\x04 Harper"):
    with zipfile.ZipFile(f, "a") as z:
        z.writestr(name, data)


def test_a_file_embedded_from_another_program_is_named_as_not_searched(tmp_path):
    f = _manuscript(tmp_path)
    _embed(f)
    out = _run(f, tmp_path)
    assert out["names_remaining"] == 0
    assert [d["class"] for d in out["not_searched"]] == ["OLE/embedded objects"]
    line = next(iter(out))
    assert line == "summary", out
    assert "No author name was found in the parts searched" in out["summary"]
    assert "a name may remain there" in out["summary"] and HINT in out["summary"]


def test_a_place_that_could_not_be_read_is_never_reported_as_a_clean_zero():
    out = an.add_rescan({"ok": True}, {"names_remaining": 0, "remaining_mentions": [],
                                       "checked": True, "unread_places": 1})
    assert list(out)[0] == "summary"
    assert "1 place in the saved file could not be read" in out["summary"]
    assert out["ok"] is True and out["unread_places"] == 1


def test_mentions_and_unsearched_parts_are_both_said():
    out = an.add_rescan({"ok": True}, {"names_remaining": 2, "remaining_mentions": [],
                                       "checked": True, "unread_places": 3})
    assert out["summary"].startswith("Not every mention was replaced: 2 mentions")
    assert "also, 3 places in the saved file could not be read" in out["summary"]
    assert out["summary"].endswith(HINT + ".")
