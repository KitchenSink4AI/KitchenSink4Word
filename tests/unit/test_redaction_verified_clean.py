"""Word 3.0.1 redaction: ok:true means the SAVED file was re-checked clean.

A redaction report (S1): redact_text answered ok:true while matches remained,
in other capitalizations and in places outside its scrub list. Every
document here is synthetic and built in code; the names ("Falcon Ridge",
"PRJ-4471", "Marlow Crates") are invented.

What these tests hold:
- the result: REDACTION_INCOMPLETE with the true saved or unchanged state,
  the real snapshot label, counts, and bounded fields that survive the
  output cap (finish, server.redact_text);
- the case rule: exact by default, an always-on case-insensitive check, and
  variants failing the call under every setting; one matcher on original
  offsets (dotless i, sharp s);
- whole_word: unset refuses an ambiguous literal, true and false decide;
- the scrub classes, and the fail-closed classes with their next step;
- the nested chart workbook scan;
- R5 (a replacement that matches a target);
- the owner's 22-location gauntlet, rebuilt synthetically, both passes.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest
from lxml import etree

import corpus_shapes as cs
import family_harness as fh
import word_mcp.server as srv
from part_layouts import make_png
from word_mcp import envelope
from word_mcp.core.package import DocxPackage, qn
from word_mcp.ops import redaction as rx

W = cs.W
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
V_NS = "urn:schemas-microsoft-com:vml"
WRAP = ('<w:body xmlns:w="%s" xmlns:m="%s" xmlns:v="%s" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '%%s</w:body>' % (W, M_NS, V_NS))
PHRASE, CODE = "Falcon Ridge", "PRJ-4471"
INCOMPLETE = "REDACTION_INCOMPLETE"
EM_DASH = chr(0x2014)
CHANGED = "FILE CHANGED; DO NOT AUTOMATICALLY RETRY OR RESTORE"
NOT_CLEAN_OPEN = ("NOT CLEAN: this document still contains {n} of the text being redacted. "
                  "Tell the user it is not safe to share yet.")


# ------------------------------------------------------------------ helpers


def new_doc(folder: Path, name: str = "doc.docx", paragraphs=()) -> str:
    path = str(folder / name)
    srv.create_document(path)
    if paragraphs:
        srv.insert_paragraphs(path, [{"text": t} for t in paragraphs], backup=False)
    return path


def inject(path: str, xml: str, part: str = "word/document.xml") -> None:
    """Append raw paragraph XML at the end of the body (before sectPr)."""
    pkg = DocxPackage(path)
    root = pkg.root(part)
    body = root.find(qn("w:body")) if part == "word/document.xml" else root
    holder = etree.fromstring(WRAP % xml)
    sect = body.find(qn("w:sectPr"))
    for el in list(holder):
        if sect is not None:
            sect.addprevious(el)
        else:
            body.append(el)
    pkg.mark_dirty(part)
    pkg.save(do_backup=False)


def runs(*pieces) -> str:
    """One paragraph from (text, rPr xml) pieces: a run each."""
    out = []
    for text, rpr in pieces:
        out.append('<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>'
                   % ("<w:rPr>%s</w:rPr>" % rpr if rpr else "", text))
    return "<w:p>%s</w:p>" % "".join(out)


def all_xml_text(path: str) -> str:
    """Every XML part's bytes, decoded, joined: what anyone unzipping the
    file could read."""
    out = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.endswith((".xml", ".rels")):
                out.append(z.read(n).decode("utf-8", "replace"))
    return "\n".join(out)


def workbook_text(path: str) -> str:
    out = []
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith("word/embeddings/") and n.endswith(".xlsx"):
                with zipfile.ZipFile(io.BytesIO(z.read(n))) as wb:
                    for e in wb.namelist():
                        if e.endswith((".xml", ".rels")):
                            out.append(wb.read(e).decode("utf-8", "replace"))
    return "\n".join(out)


def call(op: str, args: dict, tool: str = "word_edit", settings=None):
    payload, is_error, _ = fh.start(settings).call(tool, {"op": op, "args": args})
    return payload, is_error


def err(out: dict) -> dict:
    assert out.get("ok") is False, out
    return out["error"]


# --------------------------------------------------------- the matcher alone


def _t(find, ignore_case=None, whole_word=None, regex=False):
    return rx._validate_targets([{"find": find, "regex": regex}], ignore_case=ignore_case,
                                whole_word=whole_word)[0]


def test_case_fold_keeps_original_offsets_with_the_sharp_s():
    text = "Ort: Straße 5, STRASSE 6, strasse 7, STRAẞE 8."
    t = _t("Strasse", ignore_case=True)
    spans = [(s, e) for s, e, _ in t.removal(text)]
    assert [text[s:e] for s, e in spans] == ["Straße", "STRASSE", "strasse", "STRAẞE"]
    # and the other way: a target written with the sharp s finds ss
    t2 = _t("Straße", ignore_case=True)
    assert [text[s:e] for s, e, _ in t2.removal(text)] == [
        "Straße", "STRASSE", "strasse", "STRAẞE"]


def test_every_i_form_is_one_letter_under_the_case_rule():
    text = "PISA, pısa, Pİsa, pisa."
    for find in ("Pisa", "PISA", "pısa", "Pİsa"):
        t = _t(find, ignore_case=True)
        assert [text[s:e] for s, e, _ in t.removal(text)] == ["PISA", "pısa", "Pİsa", "pisa"], find


def test_exact_case_is_the_default_and_the_safety_pass_sees_variants():
    t = _t("Will")
    text = "Will said he will go. WILL agreed."
    assert [text[s:e] for s, e, _ in t.removal(text)] == ["Will"]
    kinds = [(text[s:e], k) for s, e, k in t.hits(text)]
    assert kinds == [("Will", "requested"), ("will", "other_case"), ("WILL", "other_case")]


def test_word_boundaries_are_unicode_word_characters():
    cases = [
        ("Mark", "Marketing", True),
        ("Mark", "Mark.", False),
        ("東京", "東京都", True),         # CJK letters are word characters
        ("東京", "東京。", False),        # ideographic full stop is not
        ("Cafe", "Café", True),    # a combining mark continues the word
        ("PRJ-4471", "PRJ-44710", True),
        ("PRJ-4471", "XPRJ-4471", True),
        ("PRJ-4471", "PRJ-4471_v2", True),  # underscore joins identifiers
        ("PRJ-4471", "(PRJ-4471)", False),
        ("-4471", "PRJ-4471", False),     # a target edge that is not a word character
    ]
    for find, text, inside in cases:
        hits = _t(find).removal(text)
        assert hits and hits[0][2] is inside, (find, text, hits)


def test_flags_must_be_real_booleans():
    for bad in ({"find": "x", "ignore_case": "true"}, {"find": "x", "whole_word": 1},
                {"find": "x", "regex": "yes"}):
        with pytest.raises(Exception, match="true or false"):
            rx._validate_targets([bad])
    with pytest.raises(Exception, match="true or false"):
        rx._validate_targets([{"find": "x"}], ignore_case="false")
    # a regex keeps its own case and boundaries
    with pytest.raises(Exception, match=r"\(\?i\)"):
        rx._validate_targets([{"find": "x+", "regex": True, "ignore_case": True}])


# -------------------------------------------------- results through the tool


def test_no_match_leaves_the_file_unchanged_and_clean(tmp_path):
    f = new_doc(tmp_path, paragraphs=["Nothing secret here."])
    before = Path(f).read_bytes()
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert "ok" not in out or out["ok"] is True, out
    assert out["unchanged"] is True and out["total"] == 0 and out["verified_clean"] is True
    assert out["verified_from"] == "the file on disk, re-read (nothing was saved)"
    assert Path(f).read_bytes() == before


def test_will_versus_will_default_explicit_false_and_ignore_case(tmp_path):
    text = ["Will signed the lease.", "We will review it and will reply.", "WILL is on file."]
    f = new_doc(tmp_path, "will.docx", text)
    out = srv.redact_text(f, [{"find": "Will"}])
    e = err(out)
    assert e["code"] == INCOMPLETE and e["file_state"] == CHANGED
    assert e["message"].startswith(NOT_CLEAN_OPEN.format(n="3 matches"))
    assert (CHANGED + ".") in e["message"]
    assert e["removed_total"] == 1 and e["remaining_by_kind"] == {"other_case": 3}
    assert "default removes exact case only" in e["message"]
    assert "ignore_case:true" in e["hint"] and "ask" in e["hint"].lower()
    body = srv.get_text(f, live="off")
    joined = " ".join(p["text"] for p in body)
    assert "[REDACTED] signed" in joined and "will review" in joined and "WILL is" in joined

    f2 = new_doc(tmp_path, "will2.docx", text)
    e2 = err(srv.redact_text(f2, [{"find": "Will"}], ignore_case=False))
    assert e2["code"] == INCOMPLETE
    assert "as requested" in e2["message"] and "expected if they are not the target" in e2[
        "message"]
    assert "not complete" not in e2["message"]

    f3 = new_doc(tmp_path, "will3.docx", text)
    ok = srv.redact_text(f3, [{"find": "Will"}], ignore_case=True)
    assert ok.get("ok", True) is True and ok["verified_clean"] is True, ok
    assert ok["total"] == 4


def test_explicit_false_with_variants_is_incomplete_never_ok(tmp_path):
    f = new_doc(tmp_path, paragraphs=[f"{PHRASE} and {PHRASE.upper()} and {PHRASE.lower()}."])
    e = err(srv.redact_text(f, [{"find": PHRASE, "ignore_case": False}]))
    assert e["remaining_by_kind"] == {"other_case": 2}
    assert e["remaining"] == {"other capitalizations": 2}
    assert "FALCON RIDGE" in e["message"] and "falcon ridge" in e["message"]


def test_dotless_i_and_sharp_s_in_a_document(tmp_path):
    f = new_doc(tmp_path, paragraphs=["Office in PISA and pısa and Pİsa.",
                                      "Address Straße 5 and STRASSE 6."])
    e = err(srv.redact_text(f, [{"find": "Pisa"}, {"find": "Strasse"}]))
    assert e["remaining_by_kind"] == {"other_case": 5}, e
    g = new_doc(tmp_path, "g.docx", ["Office in PISA and pısa and Pİsa.",
                                      "Address Straße 5 and STRASSE 6."])
    ok = srv.redact_text(g, [{"find": "Pisa"}, {"find": "Strasse"}], ignore_case=True)
    assert ok.get("ok", True) is True and ok["total"] == 5, ok
    text = all_xml_text(g)
    for gone in ("PISA", "pısa", "Pİsa", "Straße", "STRASSE"):
        assert gone not in text


def test_empty_replacement_is_allowed(tmp_path):
    f = new_doc(tmp_path, paragraphs=[f"Code {CODE} here."])
    ok = srv.redact_text(f, [{"find": CODE}], replacement="")
    assert ok.get("ok", True) is True and ok["verified_clean"] is True, ok
    assert "Code  here." in " ".join(p["text"] for p in srv.get_text(f, live="off"))


@pytest.mark.parametrize("replacement", [f"{CODE} (removed)", "[prj-4471]", "x PRJ-4471"])
def test_a_replacement_that_matches_a_target_is_refused_up_front(tmp_path, replacement):
    f = new_doc(tmp_path, paragraphs=[f"Code {CODE} here."])
    before = Path(f).read_bytes()
    out, is_error = call("redact_text", {"file_path": f, "targets": [{"find": CODE}],
                                         "replacement": replacement})
    assert is_error and out["error"]["code"] == "BAD_PARAMS", out
    assert "Nothing was changed" in out["error"]["message"]
    assert ("Tell the user their replacement was refused because it still contains the "
            "text being removed, and ask what to use instead") in out["error"]["message"]
    assert Path(f).read_bytes() == before


def test_a_context_dependent_regex_is_caught_by_the_saved_file_check(tmp_path):
    # "Q(?=7)" never matches the replacement "Q" alone, so the precheck
    # passes; after the splice "Q" sits before "7" again.
    f = new_doc(tmp_path, paragraphs=["Grid Q7 is closed."])
    e = err(srv.redact_text(f, [{"find": "Q(?=7)", "regex": True}], replacement="Q"))
    assert e["code"] == INCOMPLETE and e["file_state"] == CHANGED
    assert e["remaining_by_kind"] == {"requested": 1}


def test_a_zero_width_match_at_runtime_is_refused(tmp_path):
    f = new_doc(tmp_path, paragraphs=["box xa"])
    before = Path(f).read_bytes()
    out, is_error = call("redact_text", {"file_path": f, "targets": [
        {"find": "(?<=x)", "regex": True}]})
    assert is_error and "empty string" in out["error"]["message"], out
    assert Path(f).read_bytes() == before


# ---------------------------------------------------------------- whole_word


def test_mark_inside_marketing_refuses_when_whole_word_is_unset(tmp_path):
    f = new_doc(tmp_path, paragraphs=["Mark leads Marketing.", "Marketing thanks Mark."])
    before = Path(f).read_bytes()
    out, is_error = call("redact_text", {"file_path": f, "targets": [{"find": "Mark"}]})
    assert is_error and out["error"]["code"] == "BAD_PARAMS", out
    msg = out["error"]["message"]
    assert msg.startswith("Nothing was changed") and "Marketing (2)" in msg
    assert "whole_word:true" in msg and "whole_word:false" in msg
    hint = out["error"]["hint"]
    assert "Ask the user which they mean, naming the longer words" in hint
    assert "do not choose whole_word yourself" in hint
    assert out["error"]["details"]["inside_words"] == {"Mark": {"Marketing": 2}}
    assert Path(f).read_bytes() == before


def test_whole_word_true_removes_the_word_and_reports_the_rest(tmp_path):
    f = new_doc(tmp_path, paragraphs=["Mark leads Marketing.", "Marketing thanks Mark."])
    e = err(srv.redact_text(f, [{"find": "Mark"}], whole_word=True))
    assert e["file_state"] == CHANGED and e["removed_total"] == 2
    assert e["remaining_by_kind"] == {"inside_word": 2}
    assert "whole_word is true" in e["message"] and "as requested" in e["message"]
    text = " ".join(p["text"] for p in srv.get_text(f, live="off"))
    assert text.count("Marketing") == 2 and "[REDACTED] leads" in text


def test_whole_word_false_removes_inside_words_too(tmp_path):
    f = new_doc(tmp_path, paragraphs=["Mark leads Marketing."])
    ok = srv.redact_text(f, [{"find": "Mark"}], whole_word=False)
    assert ok.get("ok", True) is True and ok["verified_clean"] is True, ok
    assert "[REDACTED]eting" in " ".join(p["text"] for p in srv.get_text(f, live="off"))


@pytest.mark.parametrize("find,text,standalone", [
    ("東京", "東京都に行く。東京。", "東京。"),
    ("Cafe", "Café Noir and Cafe Noir.", "Cafe Noir."),
    (CODE, f"{CODE}0 and {CODE}_v2 and ({CODE}).", f"({CODE})"),
])
def test_unicode_boundaries_cjk_combining_marks_and_identifiers(tmp_path, find, text,
                                                                 standalone):
    f = new_doc(tmp_path, paragraphs=[text])
    out, is_error = call("redact_text", {"file_path": f, "targets": [{"find": find}]})
    assert is_error and out["error"]["code"] == "BAD_PARAMS", out
    e = err(srv.redact_text(f, [{"find": find, "whole_word": True}]))
    assert e["removed_total"] == 1 and set(e["remaining_by_kind"]) == {"inside_word"}
    para = srv.get_text(f, live="off")
    assert standalone.replace(find, "[REDACTED]") in " ".join(p["text"] for p in para)


def test_a_match_split_over_runs_is_judged_on_the_joined_text(tmp_path):
    # "Mark" + "eting" in two runs is one word: built from the run map, never per run
    f = new_doc(tmp_path)
    inject(f, runs(("Mark", "<w:b/>"), ("eting plan.", "")))
    out, is_error = call("redact_text", {"file_path": f, "targets": [{"find": "Mark"}]})
    assert is_error and out["error"]["details"]["inside_words"] == {"Mark": {"Marketing": 1}}


# ------------------------------------------------- scrub and fail-closed classes


def test_split_field_instructions_are_scrubbed_as_one_string(tmp_path):
    f = new_doc(tmp_path)
    inject(f, '<w:p><w:r><w:t xml:space="preserve">Entry </w:t></w:r>'
              '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
              '<w:r><w:instrText xml:space="preserve"> XE "Falcon </w:instrText></w:r>'
              '<w:r><w:instrText xml:space="preserve">Ri</w:instrText></w:r>'
              '<w:r><w:instrText xml:space="preserve">dge" </w:instrText></w:r>'
              '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
    ok = srv.redact_text(f, [{"find": PHRASE}])
    assert ok.get("ok", True) is True, ok
    assert ok["redacted"] == {"field_instructions": 1}
    assert PHRASE not in all_xml_text(f)


def test_two_bookmarks_fail_closed_and_keep_their_references(tmp_path):
    f = new_doc(tmp_path, paragraphs=["North section text.", "South section text.",
                                      "See page."])
    srv.insert_bookmark(f, name="Falcon_Ridge_North", at_text="North section", backup=False)
    srv.insert_bookmark(f, name="Falcon_Ridge_South", at_text="South section", backup=False)
    # a split REF field to each bookmark
    for name in ("Falcon_Ridge_North", "Falcon_Ridge_South"):
        inject(f, '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                  '<w:r><w:instrText xml:space="preserve"> REF Falcon_</w:instrText></w:r>'
                  '<w:r><w:instrText xml:space="preserve">%s \\h </w:instrText></w:r>'
                  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                  '<w:r><w:t>see above</w:t></w:r>'
                  '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' % name[len("Falcon_"):])
    target = [{"find": r"(?i)falcon[\s_-]*ridge", "regex": True}]
    e = err(srv.redact_text(f, target))
    assert e["file_state"] == "FILE UNCHANGED" and e["saved"] is None and e["snapshot"] is None
    assert e["remaining"] == {"bookmark names": 2, "bookmark references": 2}, e
    assert "delete_element type='bookmark'" in e["hint"]
    pkg = DocxPackage(f)
    names = sorted(b.get(qn("w:name")) for b in pkg.root().iter(qn("w:bookmarkStart")))
    assert names == ["Falcon_Ridge_North", "Falcon_Ridge_South"]  # unique, untouched
    instr = "".join(t.text for t in pkg.root().iter(qn("w:instrText")))
    assert instr.count("REF Falcon_Ridge_") == 2


def test_a_bound_content_control_fails_closed_and_the_rest_is_saved(tmp_path):
    f = str(cs.control_doc(tmp_path / "bound.docx", plain=True, bound=True))
    inject(f, cs.p("Marlow Crates also wrote."))
    e = err(srv.redact_text(f, [{"find": "Marlow Crates"}]))
    assert e["file_state"] == CHANGED and e["removed_total"] == 1
    assert e["remaining"] == {"bound content controls": 1, "bound content control data": 1}
    assert "set_content_control" in e["hint"]
    # the control and its data still agree, so Word has nothing to refill
    with zipfile.ZipFile(f) as z:
        assert "Marlow Crates Limited" in z.read("customXml/item1.xml").decode()
        assert "Marlow Crates Limited" in z.read("word/document.xml").decode()
    # once the control is set (which writes its data too), the file comes clean
    srv.set_content_control(f, value="Client withheld", index=0)
    ok = srv.redact_text(f, [{"find": "Marlow Crates"}])
    assert ok.get("ok", True) is True and ok["verified_clean"] is True, ok


def _chart_doc(folder: Path, name="chart.docx") -> str:
    f = new_doc(folder, name, [f"Output for {PHRASE}."])
    srv.insert_chart(f, "bar", {"categories": [PHRASE, "Other site"],
                                "series": [{"name": CODE, "values": [3, 4]}]},
                     title=f"{PHRASE} output", backup=False)
    return f


def test_chart_cache_and_workbook_are_one_unit(tmp_path):
    f = _chart_doc(tmp_path)
    assert PHRASE in workbook_text(f)
    e = err(srv.redact_text(f, [{"find": PHRASE}, {"find": CODE}]))
    assert e["details"]["redacted"].get("charts", 0) >= 3, e   # title, category, series name
    assert set(e["remaining"]) == {"embedded chart workbook"}, e
    assert "set_chart_data" in e["hint"]
    with zipfile.ZipFile(f) as z:
        chart = next(n for n in z.namelist() if n.startswith("word/charts/chart")
                     and n.endswith(".xml"))
        assert PHRASE not in z.read(chart).decode() and CODE not in z.read(chart).decode()
    assert PHRASE in workbook_text(f)   # the workbook is reported, never half-edited
    # rewriting the chart's data rewrites the workbook too: then it is clean
    srv.set_chart_data(f, 0, {"categories": ["Site A", "Site B"],
                              "series": [{"name": "Series 1", "values": [3, 4]}]})
    ok = srv.redact_text(f, [{"find": PHRASE}, {"find": CODE}])
    assert ok.get("ok", True) is True and ok["verified_clean"] is True, ok
    assert ok["workbooks_scanned"] == 1
    assert not any(e["class"] == "OLE/embedded objects" for e in ok["not_examined"])


def _swap_part(path: str, name: str, data: bytes) -> None:
    src = Path(path).read_bytes()
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(src)) as zin, zipfile.ZipFile(out, "w",
                                                                    zipfile.ZIP_DEFLATED) as z:
        for info in zin.infolist():
            z.writestr(info, data if info.filename == name else zin.read(info.filename))
    Path(path).write_bytes(out.getvalue())


def test_a_corrupt_nested_workbook_is_never_called_clean(tmp_path):
    f = _chart_doc(tmp_path, "corrupt.docx")
    with zipfile.ZipFile(f) as z:
        wb = next(n for n in z.namelist() if n.startswith("word/embeddings/"))
    _swap_part(f, wb, b"PK\x03\x04 not really a workbook")
    # a target that is nowhere in the file: still not clean, nothing saved
    before = Path(f).read_bytes()
    e = err(srv.redact_text(f, [{"find": "Unrelated phrase"}]))
    assert e["file_state"] == "FILE UNCHANGED" and e["removed_total"] == 0
    assert e["remaining_by_kind"] == {"unscanned": 1}
    assert "could not be read" in e["message"]
    assert Path(f).read_bytes() == before
    check = rx.verify_redaction(DocxPackage(f), [{"find": "Unrelated phrase"}])
    assert check["clean"] is False and check["by_kind"] == {"unscanned": 1}


def test_a_chartex_part_fails_closed(tmp_path):
    f = new_doc(tmp_path, paragraphs=["Intro."])
    pkg = DocxPackage(f)
    cx = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" '
          'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cx:chart>'
          '<cx:title><cx:tx><cx:txData><cx:v>Falcon Ridge waterfall</cx:v></cx:txData></cx:tx>'
          '</cx:title></cx:chart></cx:chartSpace>').encode()
    pkg.set_raw_part("word/charts/chartEx1.xml", cx)
    rels = pkg.root("word/_rels/document.xml.rels")
    etree.SubElement(rels, "{http://schemas.openxmlformats.org/package/2006/relationships}"
                     "Relationship", Id="rIdCx1", Target="charts/chartEx1.xml",
                     Type="http://schemas.microsoft.com/office/2014/relationships/chartEx")
    pkg.mark_dirty("word/_rels/document.xml.rels")
    pkg.save(do_backup=False)
    e = err(srv.redact_text(f, [{"find": PHRASE}]))
    assert e["remaining"] == {"chartEx charts": 1} and e["file_state"] == "FILE UNCHANGED"
    assert "chartEx" in e["hint"]
    with zipfile.ZipFile(f) as z:
        assert z.read("word/charts/chartEx1.xml") == cx


def test_scope_body_leaves_the_header_and_says_so(tmp_path):
    f = new_doc(tmp_path, paragraphs=[f"Body {CODE}."])
    srv.set_header_footer(f, part="header", text=f"Header {CODE}", backup=False)
    e = err(srv.redact_text(f, [{"find": CODE}], scope="body"))
    assert e["remaining"] == {"headers and footers": 1}
    assert e["removed_total"] == 1


# ---------------------------------------------------- the owner's gauntlet


def build_gauntlet(folder: Path) -> str:
    """The phrase and the code planted in the 22 places of the owner's
    round-2 report, all synthetic."""
    f = new_doc(folder, "gauntlet.docx")
    srv.insert_paragraphs(f, [
        {"text": f"{PHRASE} overview", "style": "Heading1"},                       # heading
        {"text": f"The {PHRASE} site files code {CODE} today."},                    # body
        {"text": f"Shouted {PHRASE.upper()} and quiet {PHRASE.lower()}."},          # case variants
        {"text": "See the portal for details."},
        {"text": "Index entry here."},
        {"text": "A placeholder sentence."},
        {"text": "Legacy note to drop later."},
        {"text": "Footnote anchor. Endnote anchor. Comment anchor. Control anchor:"},
    ], backup=False)
    # split runs: bold/italic, and underline/color mid-word
    inject(f, runs(("Fal", "<w:b/>"), ("con Ri", "<w:i/>"), ("dge split.", "")))
    inject(f, runs(("PRJ-4", "<w:u w:val=\"single\"/>"), ("471 split.", "<w:color w:val=\"FF0000\"/>")))
    srv.create_table(f, [["Site", "Code"], [PHRASE, CODE]], backup=False)            # table cell
    srv.set_header_footer(f, part="header", text=f"{PHRASE} header", backup=False)  # header
    srv.set_header_footer(f, part="footer", text=f"{CODE} footer", backup=False)    # footer
    srv.manage_note(f, action="insert", note_type="footnote", text=f"Footnote on {PHRASE}.",
                    location={"search": {"text": "Footnote anchor"}}, backup=False)
    srv.manage_note(f, action="insert", note_type="endnote", text=f"Endnote on {CODE}.",
                    location={"search": {"text": "Endnote anchor"}}, backup=False)
    srv.manage_comment(f, action="add", text=f"Comment about {PHRASE}",
                       location={"search": {"text": "Comment anchor"}}, backup=False)
    srv.insert_paragraphs(f, [{"text": f"{PHRASE} portal link"}], backup=False)
    srv.insert_hyperlink(f, f"{PHRASE} portal", f"https://example.com/p?project={CODE}",
                         backup=False)                                                # link text + URL
    srv.insert_bookmark(f, name="Falcon_Ridge", at_text="See the portal", backup=False)  # bookmark
    srv.insert_image(f, make_png(folder / "map.png"), width_pt=40, backup=False)
    pkg = DocxPackage(f)                                                              # alt text + title
    for el in pkg.root().iter():
        if isinstance(el.tag, str) and etree.QName(el).localname in ("docPr", "cNvPr"):
            el.set("descr", f"Map of {PHRASE}")
            el.set("title", f"{PHRASE} map")
    pkg.mark_dirty()
    pkg.save(do_backup=False)
    srv.insert_content_control(f, tag="falcon-ridge-tag", after_text="Control anchor:",
                               alias=f"{PHRASE} field", text=PHRASE, backup=False)    # control
    srv.mark_index_entry(f, entry=PHRASE, location={"search": {"text": "Index entry"}},
                         backup=False)                                                # XE field
    srv.insert_caption(f, text=f"{PHRASE} layout", image_id=0, label="Figure",
                       backup=False)                                                  # caption
    # a TOC with a cached result, as after com_refresh_fields
    inject(f, '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
              '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>'
              '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
              '<w:r><w:t xml:space="preserve">%s overview 1</w:t></w:r>'
              '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' % PHRASE)
    srv.manage_source(f, action="add", tag="Fal24", source_type="Book",
                      title=f"{PHRASE} Report", year="2024",
                      authors=[{"last": "Quill", "first": "Ada"}],
                      publisher=f"{CODE} Press", backup=False)                       # citation source
    srv.set_document_properties(f, title=f"{PHRASE} plan", subject=f"About {CODE}",
                                keywords=f"{PHRASE}, {CODE}", category=PHRASE,
                                comments=f"Notes on {PHRASE}", backup=False)          # properties
    srv.set_watermark(f, {"text": PHRASE.upper()}, backup=False)                     # watermark
    srv.search_and_replace(f, [{"find": "placeholder", "replace": PHRASE}], track=True,
                           author="Sample Editor", backup=False)                      # tracked insertion
    srv.search_and_replace(f, [{"find": "Legacy note", "replace": f"{CODE} legacy note"}],
                           backup=False)
    srv.search_and_replace(f, [{"find": f"{CODE} legacy note", "replace": "Note"}],
                           track=True, author="Sample Editor", backup=False)          # tracked deletion
    inject(f, '<w:p><m:oMathPara><m:oMath><m:r><m:t>Falcon </m:t></m:r><m:r><m:t>Ridge'
              '</m:t></m:r></m:oMath></m:oMathPara></w:p>')                           # equation
    srv.insert_chart(f, "bar", {"categories": [PHRASE, "Other"],
                                "series": [{"name": CODE, "values": [5, 6]}]},
                     title=f"{PHRASE} output", backup=False)                          # chart + workbook
    return f


def test_gauntlet_is_planted_everywhere(tmp_path):
    f = build_gauntlet(tmp_path)
    text = all_xml_text(f)
    for needle in (PHRASE, CODE, PHRASE.upper(), PHRASE.lower(), "Falcon_Ridge",
                   "falcon-ridge-tag", f'descr="Map of {PHRASE}"', "<m:t>Falcon </m:t>",
                   "w:delText"):
        assert needle in text, needle
    assert PHRASE in workbook_text(f)


def test_gauntlet_pass_1_literal_targets(tmp_path):
    """The agent-style call. 3.0.0 answered ok:true here. Now every safe
    class is scrubbed and the answer is REDACTION_INCOMPLETE naming the
    other capitalizations (body and watermark) and the chart workbook."""
    f = build_gauntlet(tmp_path)
    e = err(srv.redact_text(f, [{"find": PHRASE}, {"find": CODE}]))
    assert e["code"] == INCOMPLETE and e["file_state"] == CHANGED
    assert e["saved"] and e["snapshot"].startswith("pre-redact_text ")
    assert Path(e["snapshot_path"]).is_file()
    assert set(e["remaining"]) == {"other capitalizations", "embedded chart workbook"}, e
    residual = e["details"]["residual"]
    variants = {(r["class"], r["found"]) for r in residual if r["kind"] == "other_case"}
    assert ("watermark text", PHRASE.upper()) in variants
    assert ("body text", PHRASE.upper()) in variants and ("body text", PHRASE.lower()) in variants
    red = e["details"]["redacted"]
    for cls in ("body", "headers_footers", "footnotes", "endnotes", "comments",
                "doc_properties", "hyperlink_urls", "field_instructions", "field_results",
                "tracked_deletions", "image_alt_text", "content_control_aliases",
                "equations", "charts", "citation_sources"):
        assert red.get(cls, 0) >= 1, (cls, red)
    # exact-case text is gone from every XML part except where it is reported
    text = all_xml_text(f)
    assert PHRASE not in text and CODE not in text, [
        r for r in residual if r["kind"] == "requested"]
    # the post-save check and the envelope agree after reopening the saved file
    check = rx.verify_redaction(DocxPackage(f), [{"find": PHRASE}, {"find": CODE}])
    assert check["clean"] is False
    assert check["remaining_total"] == e["remaining_total"]
    assert check["remaining"] == e["remaining"]
    res, is_error = call("validate", {"file_path": f, "checks": ["redaction"], "options": {
        "redaction": {"targets": [{"find": PHRASE}, {"find": CODE}]}}}, tool="word_read")
    assert not is_error and res["results"]["redaction"]["passed"] is False
    assert res["results"]["redaction"]["findings"]["remaining_total"] == e["remaining_total"]


def test_gauntlet_pass_2_case_insensitive_regex(tmp_path):
    """The owner's second pass. Every scrub class is removed; what remains
    is exactly the fail-closed set: the bookmark name, the content control
    tag and the chart workbook."""
    f = build_gauntlet(tmp_path)
    targets = [{"find": r"(?i)falcon[\s_-]*ridge", "regex": True}, {"find": CODE}]
    e = err(srv.redact_text(f, targets))
    assert e["file_state"] == CHANGED
    assert set(e["remaining"]) == {"bookmark names", "content control tags",
                                   "embedded chart workbook"}, e
    hint = e["hint"]
    assert hint.startswith("Stop and tell the user exactly what remains and where, then ask "
                           "what to do. Change nothing more in this document until the user "
                           "answers: no redact_text, no other editing tool, no restore.")
    assert "only ok:true from redact_text, or a clean validate checks=['redaction'] result, means clean" in hint
    assert "delete_element type='bookmark'" in hint and "content_control" in hint
    assert "set_chart_data" in hint
    text = all_xml_text(f).lower()
    for gone in ("<m:t>falcon", 'string="falcon ridge"', "falcon ridge"):
        assert gone not in text, gone


def test_gauntlet_without_the_fail_closed_classes_comes_out_clean(tmp_path):
    """Control: with the bookmark, the tag and the chart removed (the steps
    the hints name), ignore_case:true gives ok:true, and the file holds the
    phrase nowhere."""
    f = build_gauntlet(tmp_path)
    srv.delete_element(f, "bookmark", id="Falcon_Ridge", backup=False)
    srv.delete_element(f, "content_control", id="falcon-ridge-tag", backup=False)
    srv.delete_element(f, "chart", id=0, backup=False)
    ok = srv.redact_text(f, [{"find": PHRASE}, {"find": CODE}], ignore_case=True)
    assert ok.get("ok", True) is True and ok["verified_clean"] is True, ok
    text = all_xml_text(f).lower()
    assert PHRASE.lower() not in text and CODE.lower() not in text
    assert rx.verify_redaction(DocxPackage(f), [{"find": PHRASE}, {"find": CODE}])["clean"]


def test_incomplete_survives_a_tight_output_cap(tmp_path):
    from word_mcp.settings import Settings

    f = build_gauntlet(tmp_path)
    out, is_error = call("redact_text", {"file_path": f, "targets": [
        {"find": PHRASE}, {"find": CODE}]}, settings=Settings(max_output_chars=1500))
    assert is_error, out
    e = out["error"]
    assert e["code"] == INCOMPLETE and e["file_state"] == CHANGED
    assert e["message"].startswith("NOT CLEAN: this document still contains ")
    assert CHANGED in e["message"]
    assert e["details"] == {"omitted": "details exceeded the output limit"}
    assert e["saved"] and e["snapshot"] and e["removed_total"] > 0
    assert e["remaining"] and e["remaining_total"] > 0


def test_the_new_code_is_in_the_closed_vocabulary_with_a_hint():
    assert INCOMPLETE in envelope.CLOSED_CODES
    hint = envelope.HINTS[INCOMPLETE]
    assert "file_state" in hint and "do not retry or restore" in hint


def test_help_states_the_contract(tmp_path):
    import inspect

    doc = inspect.getdoc(srv.redact_text)
    for needle in ("ok:true means", "REDACTION_INCOMPLETE", "ignore_case:true",
                   "whole_word", "Never examines", "bookmark names", "chartEx",
                   "chart workbooks", "replacement that matches a target"):
        assert needle in doc, needle
    assert EM_DASH not in doc
    check = inspect.getdoc(srv.validate)
    assert "clean as redact_text's help defines" in check
    # the check's own findings carry the rule and the contract
    found = rx.verify_redaction(DocxPackage(_plain(tmp_path)), [{"find": "x"}])
    assert found["case_rule"] == rx.CASE_RULE and "never examined" in found["clean_means"]
    for text in (rx.CASE_RULE, rx.CLEAN_MEANS, envelope.HINTS[INCOMPLETE]):
        assert EM_DASH not in text


def _plain(folder: Path) -> str:
    return new_doc(folder, "plain.docx", ["Plain text."])


def test_search_and_replace_points_removal_of_sensitive_text_to_redact_text():
    from word_mcp.surface import copy as surface_copy

    line = surface_copy.OP_LINE_SUFFIX["search_and_replace"]
    assert ("Not for removing sensitive text: to remove a name or code everywhere before "
            "sharing a document, use redact_text, which also cleans charts, properties and "
            "hidden places and confirms the result.") in line
    assert ("If redact_text refuses a replacement, ask the user what to use instead of "
            "replacing here.") in line
