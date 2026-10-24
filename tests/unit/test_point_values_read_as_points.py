"""Every argument that is a number of points and is multiplied into Word's
units (twips x20, half-points x2, EMU x12700) reads text such as "72" or
"72pt" as points and refuses true, false and numbers outside Word's limits.

The defect: format_cells padding_pt, tab stop position_pt and the section
margins took a value sent as text and multiplied the TEXT, so "72" was
repeated twenty times and saved as a 40-digit twips value with ok true, and
"72pt" refused with the repeated string in the message. The same keys took
true as 1 point, and an absurd number such as 1e30 was saved as a 32-digit
value. File mode only; starts no Word.
"""

from __future__ import annotations

import re
import shutil
import struct
import zipfile
import zlib

import pytest

import family_harness as fh

#: A number of twelve digits or more in an attribute or element: no point
#: value Word accepts comes near it (22 inches is 20,116,800 EMU).
BIG = re.compile(r'="-?\d{12,}"|>-?\d{12,}<')


def _png(path, w=80, h=40):
    def chunk(tag, data):
        c = tag + data
        return struct.pack(">I", len(data)) + c + struct.pack(">I", zlib.crc32(c) & 0xFFFFFFFF)
    raw = b"".join(b"\x00" + bytes((200, 30, 30)) * w for _ in range(h))
    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return path


@pytest.fixture(scope="module")
def harness():
    return fh.start()


@pytest.fixture(scope="module")
def base(tmp_path_factory, harness):
    d = tmp_path_factory.mktemp("points")
    img = _png(d / "img.png")
    p = d / "base.docx"
    harness.call("word_document", {"op": "create_document", "args": {"file_path": str(p)}})
    harness.call("word_edit", {"op": "insert_paragraphs", "args": {
        "file_path": str(p), "backup": False, "paragraphs": [{"text": "Alpha."}, {"text": "Beta."}]}})
    harness.call("word_structure", {"op": "create_table", "args": {
        "file_path": str(p), "data": [["a", "b"], ["c", "d"]], "backup": False}})
    res, _err, _ = harness.call("word_media", {"op": "insert_image", "args": {
        "file_path": str(p), "image_path": str(img), "backup": False}})
    return p, img, res["image_id"]


@pytest.fixture()
def doc(tmp_path, base):
    p, img, image_id = base
    q = tmp_path / "doc.docx"
    shutil.copy(p, q)
    return q, img, image_id


def _parts(p) -> dict:
    with zipfile.ZipFile(p) as z:
        return {n: re.sub(r"<w:panose1 [^>]*/>", "", z.read(n).decode("utf8", "replace"))
                for n in z.namelist() if n.endswith(".xml")}


def _newest_abstract(xml: str) -> str:
    blocks = re.findall(r'(<w:abstractNum w:abstractNumId="(\d+)".*?</w:abstractNum>)', xml, re.S)
    return max(blocks, key=lambda b: int(b[1]))[0] if blocks else ""


# (id, tool, op, args(value, image_path, image_id), part, regex for the written value,
#  which match (0 first, -1 last), the value "72" must write)
CASES = [
    ("padding", "word_structure", "format_cells",
     lambda v, i, n: {"table_index": 0, "targets": [{"row": 0, "cell": 0}], "formatting": {"padding_pt": v}},
     "word/document.xml", r'<w:tcMar><w:top w:w="([^"]+)"', 0, "1440"),
    ("tab-set", "word_format", "set_paragraph_format",
     lambda v, i, n: {"indices": [0], "formatting": {"tab_stops": [{"position_pt": v}]}},
     "word/document.xml", r'<w:tab w:val="left" w:pos="([^"]+)"', 0, "1440"),
    ("tab-insert", "word_edit", "insert_paragraphs",
     lambda v, i, n: {"paragraphs": [{"text": "T", "paragraph_format": {"tab_stops": [{"position_pt": v}]}}]},
     "word/document.xml", r'<w:tab w:val="left" w:pos="([^"]+)"', 0, "1440"),
    ("margin", "word_structure", "set_section_properties",
     lambda v, i, n: {"margins_pt": {"header": v}}, "word/document.xml", r'<w:pgMar [^>]*w:header="([^"]+)"', 0, "1440"),
    ("page-width", "word_structure", "set_section_properties",
     lambda v, i, n: {"page_width_pt": v}, "word/document.xml", r'<w:pgSz [^>]*w:w="([^"]+)"', 0, "1440"),
    ("column-space", "word_structure", "set_section_properties",
     lambda v, i, n: {"columns": {"count": 2, "space_pt": v}}, "word/document.xml",
     r'<w:cols [^>]*w:space="([^"]+)"', 0, "1440"),
    ("column-width", "word_structure", "set_section_properties",
     lambda v, i, n: {"columns": {"count": 2, "space_pt": 18, "widths_pt": [v, 200]}}, "word/document.xml",
     r'<w:col w:w="([^"]+)"', 0, "1440"),
    ("line-number-distance", "word_structure", "set_section_properties",
     lambda v, i, n: {"line_numbering": {"count_by": 1, "distance_pt": v}}, "word/document.xml",
     r'<w:lnNumType [^>]*w:distance="([^"]+)"', 0, "1440"),
    ("list-indent", "word_structure", "insert_list",
     lambda v, i, n: {"items": ["x"], "levels": [{"level": 0, "indent_pt": v}]}, "numbering",
     r'<w:ind w:left="([^"]+)"', 0, "1440"),
    ("list-hanging", "word_structure", "insert_list",
     lambda v, i, n: {"items": ["x"], "levels": [{"level": 0, "hanging_pt": v}]}, "numbering",
     r'<w:ind [^>]*w:hanging="([^"]+)"', 0, "1440"),
    ("image-offset", "word_media", "insert_image",
     lambda v, i, n: {"image_path": i, "wrap": "square",
                      "position": {"horizontal": {"relative_to": "page", "offset_pt": v},
                                   "vertical": {"relative_to": "page", "offset_pt": 10}}},
     "word/document.xml", r'<wp:positionH relativeFrom="page"><wp:posOffset>([^<]+)<', 0, "914400"),
    ("image-distance", "word_media", "insert_image",
     lambda v, i, n: {"image_path": i, "wrap": "square", "distance_pt": {"top": v}},
     "word/document.xml", r'<wp:anchor [^>]*distT="([^"]+)"', 0, "914400"),
    ("image-width", "word_media", "insert_image",
     lambda v, i, n: {"image_path": i, "width_pt": v}, "word/document.xml", r'<wp:extent cx="([^"]+)"', -1, "914400"),
    ("image-resize", "word_media", "set_image",
     lambda v, i, n: {"image_id": n, "width_pt": v}, "word/document.xml", r'<wp:extent cx="([^"]+)"', 0, "914400"),
    ("chart-width", "word_media", "insert_chart",
     lambda v, i, n: {"chart_type": "column", "data": [["", "S"], ["A", 1]], "width_pt": v},
     "word/document.xml", r'<wp:extent cx="([^"]+)"', -1, "914400"),
    ("table-width", "word_structure", "create_table",
     lambda v, i, n: {"data": [["x"]], "width_pt": v}, "word/document.xml", r'<w:tblW w:w="([^"]+)"', -1, "1440"),
    ("column-widths", "word_structure", "set_table_properties",
     lambda v, i, n: {"table_index": 0, "column_widths": [v, 100]}, "word/document.xml",
     r'<w:gridCol w:w="([^"]+)"', 0, "1440"),
    ("insert-column", "word_structure", "modify_table_structure",
     lambda v, i, n: {"table_index": 0, "action": "insert", "target": "columns", "at": 0, "width_pt": v},
     "word/document.xml", r'<w:gridCol w:w="([^"]+)"', 0, "1440"),
    ("char-spacing", "word_format", "format_text",
     lambda v, i, n: {"find": "Alpha", "formatting": {"char_spacing_pt": v}}, "word/document.xml",
     r'<w:spacing w:val="([^"]+)"', 0, "1440"),
    ("kerning", "word_format", "format_text",
     lambda v, i, n: {"find": "Alpha", "formatting": {"kerning_pt": v}}, "word/document.xml",
     r'<w:kern w:val="([^"]+)"', 0, "144"),
    ("raise", "word_format", "format_text",
     lambda v, i, n: {"find": "Alpha", "formatting": {"position_pt": v}}, "word/document.xml",
     r'<w:position w:val="([^"]+)"', 0, "144"),
    ("space-insert", "word_edit", "insert_paragraphs",
     lambda v, i, n: {"paragraphs": [{"text": "S", "paragraph_format": {"space_before_pt": v}}]},
     "word/document.xml", r'<w:spacing w:before="([^"]+)"', 0, "1440"),
]
IDS = [c[0] for c in CASES]


def _call(harness, doc, case, value):
    _id, tool, op, build, *_ = case
    p, img, image_id = doc
    args = dict(build(value, str(img), image_id), file_path=str(p), backup=False)
    return harness.call(tool, {"op": op, "args": args})


def _written(p, case):
    *_, part, look, which, _expected = case
    xml = _parts(p)
    body = _newest_abstract(xml.get("word/numbering.xml", "")) if part == "numbering" else xml.get(part, "")
    found = re.findall(look, body, re.S)
    return found[which] if found else None


@pytest.mark.parametrize("case", CASES, ids=IDS)
@pytest.mark.parametrize("value", ["72", "72pt", " 72 PT "])
def test_points_sent_as_text_are_read_as_points(harness, doc, case, value):
    payload, is_err, _ = _call(harness, doc, case, value)
    assert not is_err and payload.get("ok", True), payload
    xml = _parts(doc[0])
    assert not any(BIG.search(x) for x in xml.values()), "a value was repeated, not read"
    assert _written(doc[0], case) == case[-1]
    assert "72pt72pt" not in str(payload)


@pytest.mark.parametrize("case", CASES, ids=IDS)
@pytest.mark.parametrize("value", [True, False, 1e30, "big", [72]])
def test_no_number_of_points_refuses_and_changes_nothing(harness, doc, case, value):
    before = doc[0].read_bytes()
    payload, is_err, _ = _call(harness, doc, case, value)
    assert is_err, payload
    assert payload["error"]["code"] == "BAD_PARAMS", payload
    assert doc[0].read_bytes() == before
    text = str(payload)
    assert any(w in text for w in ("number of points", "from ", "positive", "valid number")), text


def test_refusals_name_the_key_and_word_limits(harness, doc):
    payload, is_err, _ = harness.call("word_structure", {"op": "format_cells", "args": {
        "file_path": str(doc[0]), "table_index": 0, "targets": [{"row": 0}],
        "formatting": {"padding_pt": 5000}, "backup": False}})
    assert is_err
    assert payload["error"]["message"] == (
        "padding_pt must be from 0 to 1584 points (Word's limits), got 5000")
    payload, is_err, _ = harness.call("word_format", {"op": "set_paragraph_format", "args": {
        "file_path": str(doc[0]), "indices": [0], "backup": False,
        "formatting": {"tab_stops": [{"position_pt": 72}, {"position_pt": "two inches"}]}}})
    assert is_err
    assert payload["error"]["message"] == (
        "tab_stops[1].position_pt must be a number of points (for example 12 or 11.5), "
        "got 'two inches'")


def test_a_tab_stop_must_be_an_object_with_a_position(harness, doc):
    for stops, words in (
        ({"position_pt": 72}, "takes a list"),
        ([72], "tab_stops[0] needs position_pt"),
        ([{"pos": 72}], "tab_stops[0] needs position_pt"),
        ([{"position_pt": 72, "align": "left"}], "unknown key(s) ['align']"),
    ):
        payload, is_err, _ = harness.call("word_format", {"op": "set_paragraph_format", "args": {
            "file_path": str(doc[0]), "indices": [0], "backup": False,
            "formatting": {"tab_stops": stops}}})
        assert is_err and words in payload["error"]["message"], payload
        assert payload["error"]["code"] == "BAD_PARAMS"


def test_negative_top_margin_and_tab_stop_are_kept(harness, doc):
    """Word takes a negative top or bottom margin (the margin is then kept
    exactly) and a negative tab stop; both stay allowed."""
    payload, is_err, _ = harness.call("word_structure", {"op": "set_section_properties", "args": {
        "file_path": str(doc[0]), "margins_pt": {"top": -36, "bottom": "-36pt"}, "backup": False}})
    assert not is_err, payload
    xml = _parts(doc[0])["word/document.xml"]
    assert re.search(r'<w:pgMar [^>]*w:top="-720"', xml) and re.search(r'w:bottom="-720"', xml)
    payload, is_err, _ = harness.call("word_structure", {"op": "set_section_properties", "args": {
        "file_path": str(doc[0]), "margins_pt": {"left": -36}, "backup": False}})
    assert is_err and "margins_pt.left must be from 0 to 1584" in payload["error"]["message"]
