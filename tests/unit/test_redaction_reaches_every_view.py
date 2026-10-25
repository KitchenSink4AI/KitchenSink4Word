"""Redaction never reports clean while a target survives in a view of the
file the run map does not read.

- The text Reject All would bring back (unchanged text plus deleted
  text, the insertions left out), and paragraphs a tracked paragraph mark
  joins.
- XML comments, processing instructions and text between elements, in
  every part.
- Link addresses read percent-decoded, '+' as a space in a query.
- Part names.
- The answer's wording.

Every document is synthetic and built here; the names are invented.
"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import test_redaction_verified_clean as T
import word_mcp.server as srv
from part_layouts import make_png
from word_mcp.core.package import DocxPackage
from word_mcp.ops import redaction as rx

PHRASE = "Heron Bluff"
INCOMPLETE = "REDACTION_INCOMPLETE"
REJECT = "tracked change (Reject All would restore it)"
JOINED = "tracked change (paragraphs joined by a deleted paragraph mark)"
REV = 'w:author="Quinn Example" w:date="2026-01-01T00:00:00Z"'
HLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"


def _doc(tmp_path, xml: str = "", name: str = "d.docx") -> str:
    f = T.new_doc(tmp_path, name, ["Opening paragraph."])
    if xml:
        T.inject(f, xml)
    return f


def _rewrite(path: str, edit) -> None:
    """Rewrite the package's entries through edit(files) (a dict of name ->
    bytes), keeping every other byte."""
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    edit(files)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in files.items():
            z.writestr(n, b)


def _edit_part(path: str, part: str, fn) -> None:
    def go(files):
        files[part] = fn(files[part].decode("utf-8")).encode("utf-8")
    _rewrite(path, go)


def _add_rel(path: str, rel: str, rels: str = "word/_rels/document.xml.rels") -> None:
    _edit_part(path, rels, lambda s: s.replace("</Relationships>", rel + "</Relationships>"))


def _bytes_hold(path: str, text: str) -> bool:
    with zipfile.ZipFile(path) as z:
        return any(text in n for n in z.namelist()) or any(
            text in z.read(n).decode("utf-8", "replace") for n in z.namelist()
            if n.endswith((".xml", ".rels")))


def _residual_classes(out: dict) -> dict:
    err = T.err(out)
    assert err["code"] == INCOMPLETE, err
    return err["remaining"]


# --------------------------------------------------------- Reject All


def test_d1_a_target_split_by_an_insertion_is_reported_for_reject_all(tmp_path):
    # repro: "Gamma Heron" + inserted " Hawk" + " Bluff four."
    f = _doc(tmp_path, '<w:p><w:r><w:t xml:space="preserve">Gamma Heron</w:t></w:r>'
                       f'<w:ins w:id="35" {REV}><w:r><w:t xml:space="preserve"> Hawk</w:t></w:r>'
                       '</w:ins><w:r><w:t xml:space="preserve"> Bluff four.</w:t></w:r></w:p>')
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {REJECT: 1}
    err = out["error"]
    assert err["file_state"] == "FILE UNCHANGED"
    assert "resolve_revisions" in err["hint"] and "redact again" in err["hint"]


def test_d1_a_deletion_then_an_insertion_is_reported_for_reject_all(tmp_path):
    # repro: deleted "Heron " + inserted "Hawk " + "Bluff three."
    f = _doc(tmp_path, f'<w:p><w:del w:id="33" {REV}><w:r><w:delText xml:space="preserve">'
                       'Heron </w:delText></w:r></w:del>'
                       f'<w:ins w:id="34" {REV}><w:r><w:t xml:space="preserve">Hawk </w:t>'
                       '</w:r></w:ins><w:r><w:t>Bluff three.</w:t></w:r></w:p>')
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {REJECT: 1}
    # validate checks=['redaction'] reads with the same rule
    check = rx.verify_redaction(DocxPackage(f), [{"find": PHRASE}])
    assert check["clean"] is False and check["remaining"] == {REJECT: 1}


def test_d1_a_match_counted_once_when_it_spans_a_deletion(tmp_path):
    # "Fal" + deleted "con Bluff": one match, under the Reject All class
    f = _doc(tmp_path, '<w:p><w:r><w:t xml:space="preserve">Alpha Her</w:t></w:r>'
                       f'<w:del w:id="31" {REV}><w:r><w:delText xml:space="preserve">on Bluff'
                       '</w:delText></w:r></w:del><w:r><w:t xml:space="preserve"> omega.</w:t>'
                       '</w:r></w:p>')
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {REJECT: 1}
    assert out["error"]["remaining_total"] == 1


def test_d1_an_inserted_paragraph_mark_joins_the_paragraphs_after_reject_all(tmp_path):
    f = _doc(tmp_path, f'<w:p><w:pPr><w:rPr><w:ins w:id="40" {REV}/></w:rPr></w:pPr>'
                       '<w:r><w:t xml:space="preserve">Notes on Heron </w:t></w:r></w:p>'
                       '<w:p><w:r><w:t>Bluff follow.</w:t></w:r></w:p>')
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {REJECT: 1}


def test_d1_a_deleted_paragraph_mark_joins_the_paragraphs_in_the_current_view(tmp_path):
    f = _doc(tmp_path, f'<w:p><w:pPr><w:rPr><w:del w:id="41" {REV}/></w:rPr></w:pPr>'
                       '<w:r><w:t xml:space="preserve">Notes on Heron </w:t></w:r></w:p>'
                       '<w:p><w:r><w:t>Bluff follow.</w:t></w:r></w:p>')
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {JOINED: 1}


def test_d1_a_match_the_scrub_removes_leaves_reject_all_clean(tmp_path):
    # "Beta Heron " + inserted "Bl" + "uff two.": scrubbed in the current view,
    # and the Reject All view holds no match afterwards either
    f = _doc(tmp_path, '<w:p><w:r><w:t xml:space="preserve">Beta Heron </w:t></w:r>'
                       f'<w:ins w:id="32" {REV}><w:r><w:t>Bl</w:t></w:r></w:ins>'
                       '<w:r><w:t>uff two.</w:t></w:r></w:p>')
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert out.get("ok", True) is True and out["verified_clean"] is True, out
    pkg = DocxPackage(f)
    for p in pkg.root().iter("{%s}p" % T.W):
        assert PHRASE not in rx._rejected_view(p)[0]


def test_d1_text_wholly_inside_one_stretch_is_counted_once(tmp_path):
    # a plain match next to an insertion: the current view reports it, the
    # Reject All pass does not count it again
    f = _doc(tmp_path, '<w:p><w:r><w:t xml:space="preserve">Heron Bluff </w:t></w:r>'
                       f'<w:ins w:id="36" {REV}><w:r><w:t>added</w:t></w:r></w:ins></w:p>')
    check = rx.verify_redaction(DocxPackage(f), [{"find": PHRASE}])
    assert check["remaining_total"] == 1 and REJECT not in check["remaining"], check


# --------------------------------------------------------- XML markup


def test_d2_a_comment_in_a_part_the_redaction_rewrites_is_removed(tmp_path):
    f = _doc(tmp_path)
    _edit_part(f, "word/document.xml",
               lambda s: s.replace("<w:body>", "<w:body><!-- Heron Bluff note -->", 1))
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert out.get("ok", True) is True and out["verified_clean"] is True, out
    assert out["redacted"] == {"xml_comments": 1}
    assert not _bytes_hold(f, PHRASE)


def test_d2_a_comment_in_a_part_it_does_not_rewrite_fails_closed(tmp_path):
    f = _doc(tmp_path)
    _edit_part(f, "word/settings.xml", lambda s: s.replace("?>", "?><!-- Heron Bluff -->", 1))
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {"XML comments": 1}


def test_d2_a_processing_instruction_fails_closed(tmp_path):
    f = _doc(tmp_path)
    _edit_part(f, "word/settings.xml", lambda s: s.replace("?>", "?><?heron Heron Bluff?>", 1))
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {"XML processing instructions": 1}


def test_d2_text_between_elements_in_custom_xml_fails_closed(tmp_path):
    f = _doc(tmp_path)

    def go(files):
        files["customXml/item7.xml"] = (b'<?xml version="1.0" encoding="UTF-8"?>'
                                        b"<data><x/>Heron Bluff<y>z</y></data>")
    _rewrite(f, go)
    _add_rel(f, f'<Relationship Id="rIdX7" Type="{CUSTOM}" Target="../customXml/item7.xml"/>')
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {"XML text between elements": 1}


def test_d2_a_comment_inside_a_bibliography_part_is_removed(tmp_path):
    f = _doc(tmp_path)
    bib = ('<?xml version="1.0" encoding="UTF-8"?><b:Sources xmlns:b="'
           'http://schemas.openxmlformats.org/officeDocument/2006/bibliography">'
           '<!-- from Heron Bluff --><b:Source><b:Tag>Ex01</b:Tag><b:Title>Plain title'
           '</b:Title></b:Source></b:Sources>')

    def go(files):
        files["customXml/item3.xml"] = bib.encode()
    _rewrite(f, go)
    _add_rel(f, f'<Relationship Id="rIdX3" Type="{CUSTOM}" Target="../customXml/item3.xml"/>')
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert out.get("ok", True) is True and out["verified_clean"] is True, out
    assert not _bytes_hold(f, PHRASE)


def test_d2_a_comment_inside_a_chart_workbook_is_reported():
    data = io.BytesIO()
    with zipfile.ZipFile(data, "w") as z:
        z.writestr("xl/sharedStrings.xml", '<?xml version="1.0"?><!-- Heron Bluff -->'
                   '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>')
    scan = rx._Scan(rx._validate_targets([{"find": PHRASE}]))

    class _Pkg:
        path = Path("synthetic.docx")

        def own_name(self, n):
            return n

        def raw_part(self, n):
            return data.getvalue()

    rx._scan_workbook(scan, _Pkg(), "word/charts/chart1.xml", "word/embeddings/b.xlsx",
                      "package")
    assert scan.by_class() == {"XML comments": 1}


# ----------------------------------------------------- link addresses


def _link_doc(tmp_path, target: str) -> str:
    f = _doc(tmp_path, '<w:p><w:hyperlink r:id="rIdH9"><w:r><w:t>link one</w:t></w:r>'
                       '</w:hyperlink></w:p>')
    _add_rel(f, f'<Relationship Id="rIdH9" Type="{HLINK}" Target="{target}" '
                'TargetMode="External"/>')
    return f


def _rel_target(path: str) -> str:
    pkg = DocxPackage(path)
    for rel in pkg.root("word/_rels/document.xml.rels"):
        if rel.get("Id") == "rIdH9":
            return rel.get("Target")
    raise AssertionError("no link")


def test_d3_percent_encoded_and_plus_encoded_link_targets_are_scrubbed(tmp_path):
    # repro, with the names changed
    f = _link_doc(tmp_path, "https://example.com/Heron%20Bluff/page#Heron+Bluff")
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert out.get("ok", True) is True and out["verified_clean"] is True, out
    assert out["redacted"] == {"hyperlink_urls": 2}
    assert _rel_target(f) == "https://example.com/%5BREDACTED%5D/page#%5BREDACTED%5D"


def test_d3_a_regex_reaches_the_decoded_address_too(tmp_path):
    f = _link_doc(tmp_path, "https://example.com/Heron%20Bluff/page?q=heron+bluff")
    out = srv.redact_text(f, [{"find": r"(?i)heron[\s_+-]*bluff", "regex": True}])
    assert out.get("ok", True) is True and out["verified_clean"] is True, out
    assert "%20" not in _rel_target(f) and "heron" not in _rel_target(f).lower()


def test_d3_a_utf8_escape_is_matched_and_the_rest_of_the_address_kept(tmp_path):
    f = _link_doc(tmp_path, "https://example.com/a%2Fb/Caf%C3%A9%20Bleu?x=1")
    out = srv.redact_text(f, [{"find": "Café Bleu"}])
    assert out.get("ok", True) is True and out["verified_clean"] is True, out
    assert _rel_target(f) == "https://example.com/a%2Fb/%5BREDACTED%5D?x=1"


def test_d3_a_plus_in_the_path_is_reported_not_rewritten(tmp_path):
    # in a path '+' is a plus: never rewritten, but it fails closed
    f = _link_doc(tmp_path, "https://example.com/Heron+Bluff/page")
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {"encoded link addresses": 1}
    assert _rel_target(f) == "https://example.com/Heron+Bluff/page"


def test_d3_a_byte_that_is_not_utf8_fails_closed(tmp_path):
    # %E9 alone is Latin-1 for é: read so the match is seen, never rewritten
    f = _link_doc(tmp_path, "https://example.com/Caf%E9%20Bleu")
    out = srv.redact_text(f, [{"find": "Café Bleu"}])
    assert _residual_classes(out) == {"encoded link addresses": 1}
    assert _rel_target(f) == "https://example.com/Caf%E9%20Bleu"


def test_d3_an_encoded_hyperlink_field_code_fails_closed(tmp_path):
    f = _doc(tmp_path, '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText '
                       'xml:space="preserve"> HYPERLINK "https://example.com/Heron%20Bluff" '
                       '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                       '<w:r><w:t>the site</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/>'
                       '</w:r></w:p>')
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {"encoded link addresses": 1}


def test_d3_url_view_maps_each_character_to_whole_escapes():
    text, units = rx._url_view("a%20b%C3%A9+c?d+e", "query")
    assert text == "a bé+c?d e"
    assert units[1] == (1, 4, True) and units[3] == (5, 11, True)
    assert rx._url_view("x+y", "all")[0] == "x y"
    assert rx._url_view("%FF", "none") == ("\xff", [(0, 3, False)])


# --------------------------------------------------------- part names


def test_d8_a_part_named_with_the_target_fails_closed(tmp_path):
    f = _doc(tmp_path)
    png = tmp_path / "x.png"
    make_png(png)

    def go(files):
        files["word/media/Heron Bluff.png"] = png.read_bytes()
    _rewrite(f, go)
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {"part names": 1}
    assert "renamed" in out["error"]["hint"]


def test_d8_a_percent_encoded_part_name_fails_closed(tmp_path):
    f = _doc(tmp_path)
    png = tmp_path / "x.png"
    make_png(png)

    def go(files):
        files["word/media/Heron%20Bluff.png"] = png.read_bytes()
    _rewrite(f, go)
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert _residual_classes(out) == {"part names": 1}


# ------------------------------------------------------------ wording


def test_d9_one_remaining_match_reads_remains(tmp_path):
    f = _doc(tmp_path)
    _edit_part(f, "word/settings.xml", lambda s: s.replace("?>", "?><!-- Heron Bluff -->", 1))
    msg = T.err(srv.redact_text(f, [{"find": PHRASE}]))["message"]
    assert "1 match remains:" in msg and "1 match remain:" not in msg


def test_d9_an_unchanged_file_never_claims_a_save(tmp_path):
    f = _doc(tmp_path)
    out = srv.redact_text(f, [{"find": PHRASE}])
    assert out["unchanged"] is True
    assert out["verified_from"] == "the file on disk, re-read (nothing was saved)"
    _edit_part(f, "word/settings.xml", lambda s: s.replace("?>", "?><!-- Heron Bluff -->", 1))
    err = T.err(srv.redact_text(f, [{"find": PHRASE}]))
    assert err["details"]["verified_from"] == "the file on disk, re-read (nothing was saved)"


def test_d9_the_chart_hints_say_the_id_is_the_list_elements_integer():
    for group in ("chartEx charts", "embedded chart workbook"):
        step = rx._CLASS_STEPS[group]
        assert "list_elements index" in step and "integer" in step, group


def test_d9_an_embedded_object_is_not_called_pixels(tmp_path):
    f = _doc(tmp_path)

    def go(files):
        files["word/embeddings/Book9.xlsx"] = b"PK\x05\x06" + b"\x00" * 18
    _rewrite(f, go)
    out = srv.redact_text(f, [{"find": "absent words"}])
    entry = next(e for e in out["not_examined"] if e["class"] == "OLE/embedded objects")
    assert "pixels" not in entry["reason"] and "not opened" in entry["reason"]


def test_every_new_residual_class_has_its_own_next_step():
    for cls in (REJECT, JOINED, "encoded link addresses", "part names", "XML comments",
                "XML processing instructions", "XML text between elements"):
        assert cls in rx._CLASS_GROUP, cls
        assert rx._CLASS_GROUP[cls] in rx._CLASS_STEPS, cls
