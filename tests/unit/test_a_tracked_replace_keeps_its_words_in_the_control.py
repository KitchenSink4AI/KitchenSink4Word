"""A tracked replace that ends a content control keeps the new words inside it.

When the words that change end a content control (or are its whole value),
the tracked insertion was written after the control while the deletion sat
inside it. After Accept All the control lacked the new words ("Marlow Crates "),
and a whole-value replace left the control empty, showing its placeholder.
Word itself, replacing the same words with Track Changes on, puts the
insertion inside the control, and Accept All leaves the new value there
(measured in Word on made-up files, for plain-text, rich-text and combo-box
controls, in the middle, at the end and at the start of a paragraph).

Made-up documents only."""

from __future__ import annotations

import re

import pytest

import corpus_shapes as cs
from word_mcp import server as srv
from word_mcp.core.package import DocxPackage
from word_mcp.ops import forms, read

KINDS = {
    "plain": ('<w:tag w:val="client"/><w:id w:val="1201"/><w:text/>', "Marlow Crates Limited"),
    "rich": ('<w:tag w:val="notes"/><w:id w:val="1202"/>', "Pallets leave from the north dock"),
    "combo": ('<w:tag w:val="ship"/><w:id w:val="1203"/><w:comboBox><w:listItem w:displayText="Express" '
              'w:value="E"/><w:listItem w:displayText="Standard" w:value="T"/></w:comboBox>', "Express"),
}


def _doc(tmp_path, kind, where):
    pr, text = KINDS[kind]
    control = ('<w:sdt><w:sdtPr>%s</w:sdtPr><w:sdtContent><w:r><w:t xml:space="preserve">%s</w:t></w:r>'
               '</w:sdtContent></w:sdt>' % (pr, text))
    before = '<w:r><w:t xml:space="preserve">Order for </w:t></w:r>'
    after = '<w:r><w:t xml:space="preserve"> this week.</w:t></w:r>'
    inner = {"middle": before + control + after, "end": before + control,
             "start": control + after}[where]
    return cs.build(tmp_path / f"{kind}_{where}.docx", "<w:p>%s</w:p>" % inner + cs.p("Closing line."))


def _control_value(path):
    return [c["value"] for c in forms.list_content_controls(DocxPackage(path))["controls"]]


CASES = [
    ("plain", "middle", "Limited", "Holdings", "Marlow Crates Holdings"),
    ("plain", "middle", "Marlow Crates Limited", "Harbour Freight", "Harbour Freight"),
    ("rich", "middle", "dock", "quay", "Pallets leave from the north quay"),
    ("combo", "middle", "Express", "Courier", "Courier"),
    ("plain", "end", "Limited", "Holdings", "Marlow Crates Holdings"),
    ("plain", "end", "Marlow Crates Limited", "Harbour Freight", "Harbour Freight"),
    ("plain", "start", "Marlow Crates Limited", "Harbour Freight", "Harbour Freight"),
    ("plain", "middle", "Marlow", "Harbour", "Harbour Crates Limited"),
]


@pytest.mark.parametrize("kind,where,find,new,want", CASES,
                         ids=["-".join(c[:2]) + "-" + c[3].split()[0].lower() for c in CASES])
def test_the_new_words_stay_inside_the_control(tmp_path, kind, where, find, new, want):
    path = _doc(tmp_path, kind, where)
    original = _control_value(path)
    out = srv.search_and_replace(str(path), [{"find": find, "replace": new}], track=True,
                                 author="Sample Proofreader", backup=False)
    assert out["replaced"] == {find: 1}
    xml = cs.part(path)
    control = re.search(r"<w:sdt>.*?</w:sdt>", xml, re.S).group(0)
    assert "<w:ins " in control, "the tracked insertion was written outside the control"
    assert xml.count("<w:ins ") == control.count("<w:ins "), "an insertion sits outside the control"
    accepted = tmp_path / "accepted.docx"
    accepted.write_bytes(path.read_bytes())
    srv.resolve_revisions(str(accepted), "accept", backup=False)
    assert _control_value(accepted) == [want]
    srv.resolve_revisions(str(path), "reject", backup=False)
    assert _control_value(path) == original


def test_an_untracked_replace_at_the_end_of_a_control_is_unchanged(tmp_path):
    path = _doc(tmp_path, "plain", "middle")
    srv.search_and_replace(str(path), [{"find": "Limited", "replace": "Holdings"}], track=False, backup=False)
    assert _control_value(path) == ["Marlow Crates Holdings"]
    assert "Order for Marlow Crates Holdings this week." in read.get_paragraphs(DocxPackage(path))[0]["text"]
