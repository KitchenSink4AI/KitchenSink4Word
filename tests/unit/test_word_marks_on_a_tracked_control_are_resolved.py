"""Accepting Word's tracked insertion or deletion of a content control
resolves the control as Word does.

With Track Changes on, Word marks a control that is inserted or deleted at
its own start and end (w:customXmlInsRangeStart/End, w:customXmlDelRangeStart/End)
besides tracking the text inside it. Word's own Accept All keeps an inserted
control and takes a deleted one out; either way the marks go. The accept
used to leave the marks, so Word still showed one or two tracked changes
after Accept All, and it left a deleted control in place, empty: a control
bound to the document's data was then refilled by Word from that data when
the file opened, so the deleted text came back, glued to the
next line (measured in Word on made-up files). Rejecting resolves the marks
the other way round (3.0.0rc10, with the reject of an inserted control).

The shapes are Word's own (its XML for a deleted paragraph holding a
Subject control, a deleted span through a bound control and an inserted
Title control, rebuilt with made-up values).

Made-up documents only."""

from __future__ import annotations

import re

import pytest

import corpus_shapes as cs
from test_reject_of_an_inserted_bound_control_keeps_its_values import (
    ALIAS, VALUES, WHO, _pr, _r, control, inserted_control, report, shown, values)
from word_mcp import server as srv

MARKS = re.compile(r"<w:customXml(?:Ins|Del|MoveFrom|MoveTo)Range(?:Start|End)\b")


def _dr(text):
    return '<w:r><w:delText xml:space="preserve">%s</w:delText></w:r>' % text


def deleted_control(key, cid, first_id, who=WHO):
    """Word's tracked deletion of a run-level bound control: its start and end marked as deleted, its
    text deleted."""
    a, b, c = first_id, first_id + 1, first_id + 2
    return ('<w:customXmlDelRangeStart w:id="%d" %s/><w:sdt>%s<w:sdtContent><w:customXmlDelRangeEnd w:id="%d"/>'
            '<w:del w:id="%d" %s>%s</w:del><w:customXmlDelRangeStart w:id="%d" %s/></w:sdtContent></w:sdt>'
            '<w:customXmlDelRangeEnd w:id="%d"/>' % (a, who, _pr(key, cid), a, b, who, _dr(VALUES[key]), c, who, c))


def subject_paragraph_deleted(path, who=WHO):
    """Word's tracked deletion of the whole "Subject: ..." line: its mark, its label and its control."""
    path = report(path)
    line = "<w:p>%s%s</w:p>" % (_r("Subject: "), control("subject", _r(VALUES["subject"]), 402))
    gone = ('<w:p><w:pPr><w:rPr><w:del w:id="70" %s/></w:rPr></w:pPr><w:del w:id="71" %s>%s</w:del>%s</w:p>'
            % (who, who, _dr("Subject: "), deleted_control("subject", 402, 72, who)))
    return _swap(path, line, gone)


def _swap(path, old, new):
    import zipfile

    doc = cs.part(path)
    assert doc.count(old) == 1
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["word/document.xml"] = doc.replace(old, new).encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in parts.items():
            z.writestr(n, d)
    return path


def lines(path):
    """The text of each paragraph of the body, in order."""
    from lxml import etree

    body = etree.fromstring(cs.part(path).encode("utf-8")).find("{%s}body" % cs.W)
    return ["".join(t.text or "" for t in p.iter("{%s}t" % cs.W)) for p in body.iter("{%s}p" % cs.W)]


@pytest.mark.parametrize("author", [None, "Sample Editor"])
def test_accepting_a_deleted_paragraph_takes_its_bound_control_out(tmp_path, author):
    path = subject_paragraph_deleted(tmp_path / "subj.docx")
    srv.resolve_revisions(str(path), "accept", author=author, backup=False)
    assert not MARKS.search(cs.part(path)), "Word's Accept All leaves no mark of the deleted control"
    assert ("Subject", VALUES["subject"]) not in shown(path) and "Subject" not in [a for a, _t in shown(path)]
    assert lines(path)[:3] == [VALUES["title"], "Prepared by " + VALUES["creator"], VALUES["Abstract"]]
    assert values(path) == VALUES                     # Word keeps the property


def test_accepting_a_deleted_span_through_a_bound_control_leaves_no_empty_control(tmp_path):
    path = report(tmp_path / "span.docx")
    line = "<w:p>%s%s</w:p>" % (_r("Prepared by "), control("creator", _r(VALUES["creator"]), 403))
    gone = "<w:p>%s%s</w:p>" % ('<w:del w:id="80" %s>%s</w:del>' % (WHO, _dr("Prepared by ")),
                                deleted_control("creator", 403, 81))
    _swap(path, line, gone)
    srv.resolve_revisions(str(path), "accept", backup=False)
    assert not MARKS.search(cs.part(path))
    assert "Author" not in [a for a, _t in shown(path)]
    assert lines(path)[2] == ""                       # the line is empty, as in Word


def test_accepting_an_inserted_control_keeps_it_and_drops_the_marks(tmp_path):
    path = report(tmp_path / "ins.docx", last_para_extra=inserted_control("title", 420, 31))
    srv.resolve_revisions(str(path), "accept", backup=False)
    assert not MARKS.search(cs.part(path))
    assert shown(path).count(("Title", VALUES["title"])) == 2
    assert values(path) == VALUES


def test_rejecting_a_deleted_paragraph_keeps_its_control_and_drops_the_marks(tmp_path):
    path = subject_paragraph_deleted(tmp_path / "subj.docx")
    srv.resolve_revisions(str(path), "reject", backup=False)
    assert not MARKS.search(cs.part(path))
    assert ("Subject", VALUES["subject"]) in shown(path)
    assert lines(path)[1] == "Subject: " + VALUES["subject"]
    assert values(path) == VALUES


def test_accepting_another_authors_changes_leaves_the_first_authors_marks(tmp_path):
    path = subject_paragraph_deleted(tmp_path / "subj.docx")
    srv.resolve_revisions(str(path), "accept", author="Second Editor", backup=False)
    assert len(MARKS.findall(cs.part(path))) == 4
    assert ALIAS["subject"] in [a for a, _t in shown(path)]
