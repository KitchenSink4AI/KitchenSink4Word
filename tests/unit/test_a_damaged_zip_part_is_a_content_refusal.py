"""A part the zip reader cannot decompress is refused as damaged content, never
as an internal error.

Three shapes answered INTERNAL_ERROR ("something inside the server failed")
on every read: a part whose deflate stream is invalid, a part flagged as
encrypted, and a part stored with the Deflate64 method this server cannot
read. A CRC mismatch already answered UNSUPPORTED_CONTENT naming the entry;
these now do the same, naming the part. Word refuses all three files.

Made-up document only."""

from __future__ import annotations

import struct
import zipfile

import pytest

import corpus_shapes as cs
from word_mcp.core.errors import DocumentCorrupt
from word_mcp.core.package import DocxPackage

PART = "word/styles.xml"


def _entries(data: bytearray, part: str):
    """(local header offset, central directory offset) of one entry."""
    name = part.encode()
    locs, cens = [], []
    pos = 0
    while True:
        i = data.find(b"PK\x03\x04", pos)
        if i < 0:
            break
        nlen = struct.unpack_from("<H", data, i + 26)[0]
        if bytes(data[i + 30:i + 30 + nlen]) == name:
            locs.append(i)
        pos = i + 4
    pos = 0
    while True:
        i = data.find(b"PK\x01\x02", pos)
        if i < 0:
            break
        nlen = struct.unpack_from("<H", data, i + 28)[0]
        if bytes(data[i + 46:i + 46 + nlen]) == name:
            cens.append(i)
        pos = i + 4
    assert locs and cens
    return locs[0], cens[0]


def _damage(tmp_path, how: str):
    good = cs.build(tmp_path / "good.docx", cs.p("Made-up paragraph."))
    # re-write deflated so the styles part has a compressed stream to damage
    plain = tmp_path / "deflated.docx"
    with zipfile.ZipFile(good) as src, zipfile.ZipFile(plain, "w", zipfile.ZIP_DEFLATED) as dst:
        for it in src.infolist():
            dst.writestr(it.filename, src.read(it.filename))
    data = bytearray(plain.read_bytes())
    loc, cen = _entries(data, PART)
    if how == "deflate":
        nlen, xlen = struct.unpack_from("<HH", data, loc + 26)
        data[loc + 30 + nlen + xlen] = 0x07          # BFINAL=1, BTYPE=11 (invalid)
    elif how == "encrypted":
        for off in (loc + 6, cen + 8):
            flag = struct.unpack_from("<H", data, off)[0]
            struct.pack_into("<H", data, off, flag | 1)
    elif how == "deflate64":
        for off in (loc + 8, cen + 10):
            struct.pack_into("<H", data, off, 9)
    out = tmp_path / f"{how}.docx"
    out.write_bytes(bytes(data))
    return out


@pytest.mark.parametrize("how", ["deflate", "encrypted", "deflate64"])
def test_a_part_the_zip_reader_cannot_read_is_refused_as_damaged(tmp_path, how):
    bad = _damage(tmp_path, how)
    with pytest.raises(DocumentCorrupt, match=PART):
        DocxPackage(bad)
