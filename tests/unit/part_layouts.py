"""Made-up Word packages whose parts sit at unusual but legal names.

The product first writes a conventional document (so it is one Word opens);
its parts are then renamed at the ZIP level, with every relationship target
and content-type override rewritten to keep naming the same parts. The text,
names and pictures are all invented here.
"""

from __future__ import annotations

import posixpath
import struct
import zipfile
import zlib
from pathlib import Path

from lxml import etree

from word_mcp import server as srv

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"


def make_png(path: Path, w=8, h=4, rgb=(30, 60, 200)) -> str:
    def chunk(tag, data):
        c = tag + data
        return struct.pack(">I", len(data)) + c + struct.pack(">I", zlib.crc32(c) & 0xFFFFFFFF)
    raw = b"".join(b"\x00" + bytes(rgb) * w for _ in range(h))
    path.write_bytes(b"\x89PNG\r\n\x1a\n"
                     + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))
    return str(path)


def build_conventional(folder: Path, name: str = "plain.docx") -> Path:
    """Two sections, two headers, a footer, a footnote, a comment, a picture
    in the first header and one in the body, and a bar chart."""
    f = str(folder / name)
    srv.create_document(f)
    srv.insert_paragraphs(f, [{"text": "Orchard notes for the first section."},
                              {"text": "Harbour notes for the second section."}])
    srv.insert_break(f, "section_next", location={"paragraph": 0})
    for section, kind, text in ((0, "header", "Alpha header line"),
                                (0, "footer", "Alpha footer line"),
                                (1, "header", "Beta header line")):
        srv.set_header_footer(f, kind, text, section=section)
    srv.insert_image(f, make_png(folder / "seal.png"), location={"header": {"section": 0}},
                     width_pt=30)
    srv.insert_image(f, make_png(folder / "dot.png", rgb=(200, 10, 10)), width_pt=40)
    srv.insert_chart(f, "bar", [["", "Plums"], ["North", 3], ["South", 5]])
    srv.manage_note(f, "insert", "footnote", text="A made-up note.",
                    location={"search": {"text": "Orchard notes"}})
    srv.manage_comment(f, "add", text="A made-up remark.", author="Robin Example",
                       location={"search": {"text": "Harbour notes"}})
    return Path(f)


def rels_name(part: str) -> str:
    folder, _, leaf = part.rpartition("/")
    return f"{folder}/_rels/{leaf}.rels" if folder else f"_rels/{leaf}.rels"


def source_of(rels: str) -> str:
    folder, _, leaf = rels.rpartition("/")
    head = folder.rpartition("/")[0]
    leaf = leaf[: -len(".rels")]
    return f"{head}/{leaf}" if head else leaf


def named(source: str, target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target).lstrip("/")
    folder = source.rpartition("/")[0]
    return posixpath.normpath(posixpath.join(folder, target)).lstrip("/")


def relocate(src: Path, dst: Path, moves: dict[str, str], *, retarget=True,
             extra: dict[str, bytes] | None = None) -> Path:
    """dst: src with the parts in `moves` renamed (each relationship part
    follows its source part), every relationship target and content-type
    override rewritten to name the same parts. retarget=False keeps the
    targets of the moved parts' own relationships as written (equal ignoring
    case, for a case-only move). `extra` adds parts no relationship names."""
    def move(name: str) -> str:
        return moves.get(name, name)

    with zipfile.ZipFile(src) as zin:
        entries = [(i.filename, zin.read(i.filename)) for i in zin.infolist()]
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries:
            new = name
            if name.endswith(".rels"):
                source = source_of(name)
                new = rels_name(move(source)) if source else name
                if retarget or not source:
                    root = etree.fromstring(data)
                    for rel in root:
                        if rel.get("TargetMode") == "External":
                            continue
                        target = move(named(source, rel.get("Target")))
                        folder = move(source).rpartition("/")[0]
                        rel.set("Target", posixpath.relpath(target, folder) if folder else target)
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                                          standalone=True)
            elif name == "[Content_Types].xml":
                root = etree.fromstring(data)
                for o in root.findall(f"{{{CT_NS}}}Override"):
                    o.set("PartName", "/" + move(o.get("PartName").lstrip("/")))
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            else:
                new = move(name)
            zout.writestr(new, data)
        for name, data in (extra or {}).items():
            zout.writestr(name, data)
    return dst


def names(path) -> set[str]:
    with zipfile.ZipFile(path) as z:
        return set(z.namelist())


def read(path, name) -> bytes:
    with zipfile.ZipFile(path) as z:
        return z.read(name)
