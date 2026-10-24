"""Edits change what they name and nothing that merely shares its markup.

- A picture replaced by index changed every picture that shared its media
  part (one relationship used twice, or two relationships to one part): the
  bytes were overwritten in place. A shared part is now left as it is and the
  named picture gets a part of its own.
- A dropdown value that is one item's display text and another item's value
  chose whichever came first, so reordering the list changed the meaning;
  such a value is now refused with both candidates, and the control's
  lastValue names the item chosen.
- A date control parsed the first ten characters of any text as an ISO date
  and kept its old stored date when that failed, so its stored date and the
  text it showed could disagree. A date in ISO form or in the control's own
  format is stored; any other text clears the stored date and the answer says
  so.
- Carrying a document in with insert_document renamed a bookmark that
  collided with the target's, but retargeted only REF fields whose whole
  instruction sat in one run and was written in upper case; a split
  instruction, a lower-case one and a simple field still named the target's
  bookmark of that name, so they showed the target's text. All are
  retargeted now.
- set_form_fields wrote into a content control whose content is locked,
  which set_content_control (one control) refuses; both refuse it now.

Every document is made up and built in code. File tier, no Word.
"""
from __future__ import annotations

import re
import struct
import zipfile
import zlib
from pathlib import Path

import pytest

from word_mcp import server as srv
from word_mcp.core.errors import AmbiguousTarget, WordMcpError

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def _png(path: Path, rgb) -> str:
    raw = b"".join(b"\x00" + bytes(rgb) * 8 for _ in range(4))

    def chunk(kind, data):
        return (struct.pack(">I", len(data)) + kind + data
                + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF))

    path.write_bytes(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 8, 4, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return str(path)


def _rewrite(f, name, fn):
    with zipfile.ZipFile(f) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts[name] = fn(parts[name].decode("utf-8")).encode("utf-8")
    with zipfile.ZipFile(f, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)


def _parts(f):
    with zipfile.ZipFile(f) as z:
        return {n: z.read(n) for n in z.namelist()}


# ------------------------------------------------------------- shared pictures


def _two_pictures(tmp_path, how):
    f = str(tmp_path / f"pics_{how}.docx")
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Made-up figure page."}], live="off")
    red = _png(tmp_path / "red.png", (200, 30, 30))
    srv.insert_image(f, red)
    srv.insert_image(f, red)
    doc = _parts(f)["word/document.xml"].decode("utf-8")
    first, second = re.findall(r'r:embed="([^"]+)"', doc)[:2]
    if how == "one_relationship":
        _rewrite(f, "word/document.xml", lambda x: x.replace(f'r:embed="{second}"', f'r:embed="{first}"'))
    else:  # two relationships, one part
        rels = _parts(f)["word/_rels/document.xml.rels"].decode("utf-8")
        target = re.search(rf'Id="{first}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="{first}"', rels)
        tgt = target.group(1) or target.group(2)
        _rewrite(f, "word/_rels/document.xml.rels",
                 lambda x: re.sub(rf'(<Relationship\b[^>]*Id="{second}"[^>]*Target=")[^"]+(")',
                                  rf"\g<1>{tgt}\g<2>", x)
                 if re.search(rf'Id="{second}"[^>]*Target=', x) else
                 re.sub(rf'(<Relationship\b[^>]*Target=")[^"]+("[^>]*Id="{second}")',
                        rf"\g<1>{tgt}\g<2>", x))
    return f, red


def _picture_bytes(f):
    """The bytes each body picture shows, in document order."""
    parts = _parts(f)
    doc = parts["word/document.xml"].decode("utf-8")
    rels = parts["word/_rels/document.xml.rels"].decode("utf-8")
    out = []
    for rid in re.findall(r'r:embed="([^"]+)"', doc):
        m = re.search(rf'<Relationship\b[^>]*Id="{rid}"[^>]*>', rels)
        target = re.search(r'Target="([^"]+)"', m.group(0)).group(1)
        out.append(parts["word/" + target.lstrip("/").removeprefix("word/")])
    return out


@pytest.mark.parametrize("how", ["one_relationship", "two_relationships"])
def test_replacing_one_picture_leaves_a_picture_that_shared_its_part(tmp_path, how):
    f, red = _two_pictures(tmp_path, how)
    before = _picture_bytes(f)
    assert before[0] == before[1]
    blue = _png(tmp_path / "blue.png", (30, 30, 200))
    out = srv.set_image(f, 1, source=blue)
    after = _picture_bytes(f)
    assert after[0] == before[0], "the other picture changed with it"
    assert after[1] == Path(blue).read_bytes()
    assert out.get("shared_part_kept"), out


def test_a_picture_with_its_own_part_is_replaced_in_place(tmp_path):
    f = str(tmp_path / "own.docx")
    srv.create_document(f)
    red = _png(tmp_path / "red.png", (200, 30, 30))
    srv.insert_image(f, red)
    media_before = sorted(n for n in _parts(f) if n.startswith("word/media/"))
    blue = _png(tmp_path / "blue.png", (30, 30, 200))
    out = srv.set_image(f, 0, source=blue)
    assert sorted(n for n in _parts(f) if n.startswith("word/media/")) == media_before
    assert _picture_bytes(f) == [Path(blue).read_bytes()]
    assert "shared_part_kept" not in out


# ------------------------------------------------------------------- dropdowns


def _form_doc(tmp_path, sdt_pr: str, shown: str = "Choose", name="form.docx"):
    body = (f'<w:p><w:r><w:t>Made-up form.</w:t></w:r></w:p>'
            f'<w:p><w:sdt><w:sdtPr><w:tag w:val="pick"/>{sdt_pr}</w:sdtPr><w:sdtContent>'
            f'<w:r><w:t>{shown}</w:t></w:r></w:sdtContent></w:sdt></w:p>')
    parts = {
        "[Content_Types].xml": (
            f'{DECL}<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.'
            'openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType='
            '"application/xml"/><Override PartName="/word/document.xml" ContentType="application/'
            'vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
        "_rels/.rels": (f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" '
                        f'Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>'),
        "word/document.xml": (f'{DECL}<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}'
                              "<w:sectPr/></w:body></w:document>"),
    }
    p = tmp_path / name
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)
    return str(p)


def _items(*pairs):
    return "".join(f'<w:listItem w:displayText="{d}" w:value="{v}"/>' for d, v in pairs)


SETTERS = {
    "bulk": lambda f, v: srv.set_form_fields(f, {"pick": v}),
    "one": lambda f, v: srv.set_content_control(f, v, tag="pick"),
}


@pytest.mark.parametrize("route", sorted(SETTERS))
def test_a_value_that_is_one_items_text_and_anothers_value_is_refused(tmp_path, route):
    f = _form_doc(tmp_path, f'<w:dropDownList>{_items(("Harbour", "A"), ("A", "B"))}</w:dropDownList>')
    with pytest.raises(AmbiguousTarget) as caught:
        SETTERS[route](f, "A")
    assert "Harbour" in str(caught.value) and "nothing was changed" in str(caught.value).lower()


@pytest.mark.parametrize("route", sorted(SETTERS))
@pytest.mark.parametrize("given,shown,last", [("Harbour", "Harbour", "A"), ("B", "A", "B")])
def test_a_clear_choice_is_written_and_named_in_last_value(tmp_path, route, given, shown, last):
    f = _form_doc(tmp_path, f'<w:dropDownList>{_items(("Harbour", "A"), ("A", "B"))}</w:dropDownList>')
    SETTERS[route](f, given)
    doc = _parts(f)["word/document.xml"].decode("utf-8")
    assert f"<w:t>{shown}</w:t>" in doc
    assert f'w:lastValue="{last}"' in doc, doc


@pytest.mark.parametrize("route", sorted(SETTERS))
def test_two_items_with_one_text_are_refused_by_text_and_chosen_by_value(tmp_path, route):
    f = _form_doc(tmp_path, f'<w:dropDownList>{_items(("Same", "1"), ("Same", "2"))}</w:dropDownList>')
    with pytest.raises(AmbiguousTarget):
        SETTERS[route](f, "Same")
    SETTERS[route](f, "2")
    assert 'w:lastValue="2"' in _parts(f)["word/document.xml"].decode("utf-8")


# ----------------------------------------------------------------------- dates


DATE = ('<w:date w:fullDate="2026-05-04T00:00:00Z"><w:dateFormat w:val="dd/MM/yyyy"/>'
        '<w:lid w:val="en-GB"/></w:date>')


def _full_date(f):
    m = re.search(r'w:fullDate="([^"]*)"', _parts(f)["word/document.xml"].decode("utf-8"))
    return m.group(1) if m else None


@pytest.mark.parametrize("route", sorted(SETTERS))
@pytest.mark.parametrize("given,stored", [
    ("2031-02-11", "2031-02-11T00:00:00Z"),       # ISO
    ("11/02/2031", "2031-02-11T00:00:00Z"),       # the control's own format
    ("2031-02-11 trailing", None),                # not a date: the stored date is cleared
    ("next Tuesday", None),
    ("", None),
])
def test_a_date_controls_stored_date_never_contradicts_its_text(tmp_path, route, given, stored):
    f = _form_doc(tmp_path, DATE, shown="04/05/2026")
    out = SETTERS[route](f, given)
    assert _full_date(f) == stored, (given, _full_date(f))
    if stored is None and given:
        assert "date" in str(out.get("notes", out.get("note", ""))).lower(), out


# ------------------------------------------------------------- carried targets


def _bookmark(name, text, bid):
    return (f'<w:p><w:bookmarkStart w:id="{bid}" w:name="{name}"/><w:r><w:t>{text}</w:t></w:r>'
            f'<w:bookmarkEnd w:id="{bid}"/></w:p>')


def _complex(*instr_pieces):
    runs = "".join(f'<w:r><w:instrText xml:space="preserve">{p}</w:instrText></w:r>'
                   for p in instr_pieces)
    return (f'<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>{runs}<w:r><w:fldChar '
            'w:fldCharType="separate"/></w:r><w:r><w:t>SOURCE-UMBER</w:t></w:r><w:r><w:fldChar '
            'w:fldCharType="end"/></w:r></w:p>')


def _simple(instr):
    return (f'<w:p><w:fldSimple w:instr="{instr}"><w:r><w:t>SOURCE-UMBER</w:t></w:r>'
            "</w:fldSimple></w:p>")


def _write(path, body):
    parts = {
        "[Content_Types].xml": (
            f'{DECL}<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.'
            'openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType='
            '"application/xml"/><Override PartName="/word/document.xml" ContentType="application/'
            'vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
        "_rels/.rels": (f'{DECL}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" '
                        f'Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>'),
        "word/document.xml": (f'{DECL}<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}'
                              "<w:sectPr/></w:body></w:document>"),
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)
    return str(path)


def test_every_carried_reference_follows_its_renamed_bookmark(tmp_path):
    target = _write(tmp_path / "target.docx", _bookmark("Shared", "TARGET-TURQUOISE", 1))
    source = _write(tmp_path / "source.docx", _bookmark("Shared", "SOURCE-UMBER", 1)
                    + _complex(" REF Shared \\h ")
                    + _complex(" RE", "F Shared ")
                    + _complex(" REF Sha", "red ")
                    + _complex(" ref Shared ")
                    + _complex(" PAGEREF Shared \\h ")
                    + _simple(" REF Shared "))
    srv.insert_document(target, source)
    doc = _parts(target)["word/document.xml"].decode("utf-8")
    new = re.findall(r'w:name="(Shared_ins\d+)"', doc)
    assert new, doc
    joined = re.sub(r"\s+", " ", "".join(re.findall(r"<w:instrText[^>]*>([^<]*)</w:instrText>", doc)))
    simple = re.findall(r'w:instr="([^"]*)"', doc)
    assert not re.search(r"(?i)\b(REF|PAGEREF)\s+Shared\b", joined), joined
    assert simple and all(new[0] in s for s in simple), simple
    assert len(re.findall(rf"(?i)\b(?:REF|PAGEREF)\s+{new[0]}\b", joined)) == 5, joined


# ------------------------------------------------------------ a locked control


def test_a_locked_control_is_refused_by_the_bulk_fill_too(tmp_path):
    f = _form_doc(tmp_path, '<w:lock w:val="contentLocked"/><w:text/>', shown="Kept")
    before = _parts(f)["word/document.xml"]
    for route in ("bulk", "one"):
        with pytest.raises(WordMcpError) as caught:
            SETTERS[route](f, "Changed")
        assert "locked" in str(caught.value), (route, str(caught.value))
    assert _parts(f)["word/document.xml"] == before
