"""Embed TrueType fonts in a .docx, so the file looks the same on a machine
that does not have them (Word: File > Options > Save > Embed fonts).

Word stores embedded fonts as obfuscated ``.odttf`` parts (ECMA-376 Part 1,
17.8.1): the first 32 bytes of the font are XOR-ed with a key derived from a
GUID that is written next to the reference in ``word/fontTable.xml``.

Respect font licences: :func:`embed_fonts` refuses fonts whose OS/2
``fsType`` says "restricted licence embedding" unless ``force=True``. Open
fonts under the SIL Open Font License (for Hebrew e.g. Noto Sans Hebrew,
Assistant, Heebo, Frank Ruhl Libre, David Libre) may be embedded.
"""
from __future__ import annotations

import re
import shutil
import uuid
import zipfile
from dataclasses import dataclass
from pathlib import Path

from lxml import etree

from ._order import R_NS, SETTINGS_ORDER, W_NS, insert_in_order
from ._parts import SAFE_XML_PARSER

_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_FONT_REL = R_NS + "/font"
_FONT_TABLE_REL = R_NS + "/fontTable"
_FONT_TABLE_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"
_ODTTF_CT = "application/vnd.openxmlformats-officedocument.obfuscatedFont"
_KEY_NAMESPACE = uuid.uuid5(uuid.NAMESPACE_URL, "https://pypi.org/project/hebrew-docx/fonts")
_FONT_CHILD_ORDER = tuple("{%s}%s" % (W_NS, n) for n in (
    "altName", "panose1", "charset", "family", "notTrueType", "pitch", "sig",
    "embedRegular", "embedBold", "embedItalic", "embedBoldItalic"))
_EMBED_TAGS = {(False, False): "embedRegular", (True, False): "embedBold",
               (False, True): "embedItalic", (True, True): "embedBoldItalic"}


def _w(tag: str) -> str:
    return "{%s}%s" % (W_NS, tag)


@dataclass(frozen=True)
class FontFace:
    """One font file to embed: the family name used in the document and the
    face it provides."""

    family: str
    path: Path | str
    bold: bool = False
    italic: bool = False


def _tables(data: bytes) -> dict[bytes, tuple[int, int]]:
    if len(data) < 12:
        raise ValueError("not a font file (too short)")
    count = int.from_bytes(data[4:6], "big")
    out = {}
    for i in range(count):
        rec = data[12 + 16 * i: 28 + 16 * i]
        if len(rec) == 16:
            out[rec[:4]] = (int.from_bytes(rec[8:12], "big"), int.from_bytes(rec[12:16], "big"))
    return out


def _font_kind(data: bytes) -> str:
    head = data[:4]
    if head in (b"\x00\x01\x00\x00", b"true"):
        return "truetype"
    if head == b"OTTO":
        return "cff"
    if head == b"ttcf":
        return "collection"
    return "unknown"


def _fs_type(data: bytes) -> int | None:
    os2 = _tables(data).get(b"OS/2")
    if os2 is None:
        return None
    off = os2[0]
    return int.from_bytes(data[off + 8: off + 10], "big")


def embedding_allowed(path: Path | str) -> bool:
    """False if the font's OS/2 ``fsType`` forbids embedding (restricted
    licence, or bitmap-only embedding); True otherwise."""
    fs = _fs_type(Path(path).read_bytes())
    if fs is None:
        return True
    if fs & 0x0200:                     # bitmap embedding only
        return False
    return (fs & 0x000F) != 0x0002      # restricted licence embedding


def font_signature(path: Path | str) -> dict[str, str] | None:
    """Unicode and code-page ranges from the OS/2 table, as the ``w:sig``
    attributes Word uses to know which scripts (e.g. Hebrew) a font covers."""
    data = Path(path).read_bytes()
    os2 = _tables(data).get(b"OS/2")
    if os2 is None or os2[1] < 86:
        return None
    off = os2[0]
    usb = [data[off + 42 + 4 * j: off + 46 + 4 * j].hex().upper() for j in range(4)]
    csb = [data[off + 78 + 4 * j: off + 82 + 4 * j].hex().upper() for j in range(2)]
    return {"usb0": usb[0], "usb1": usb[1], "usb2": usb[2], "usb3": usb[3],
            "csb0": csb[0], "csb1": csb[1]}


def font_key(family: str, bold: bool = False, italic: bool = False) -> str:
    """A stable ``{GUID}`` key for one face (same input, same key)."""
    return "{%s}" % str(uuid.uuid5(_KEY_NAMESPACE, "%s|%d|%d" % (family, bold, italic))).upper()


def obfuscate_font(data: bytes, key: str) -> bytes:
    """Obfuscate (or de-obfuscate: the operation is its own inverse) font
    bytes with a ``{GUID}`` key, per ECMA-376 Part 1, 17.8.1: the first 32
    bytes are XOR-ed with the GUID's 16 bytes read from its end."""
    hexs = key.strip("{}").replace("-", "")
    if not re.fullmatch(r"[0-9A-Fa-f]{32}", hexs):
        raise ValueError("key must be a GUID like {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}")
    k = [int(hexs[i:i + 2], 16) for i in range(30, -1, -2)]
    head = bytes(b ^ k[i % 16] for i, b in enumerate(data[:32]))
    return head + data[32:]


def _load_xml(zin: zipfile.ZipFile, name: str, default: str) -> etree._Element:
    try:
        return etree.fromstring(zin.read(name), SAFE_XML_PARSER)
    except KeyError:
        return etree.fromstring(default.encode("utf-8"))


def _rels_target(rels: etree._Element, reltype: str) -> str | None:
    for rel in rels.findall("{%s}Relationship" % _PKG_REL_NS):
        if rel.get("Type") == reltype:
            return rel.get("Target")
    return None


def _new_rid(rels: etree._Element) -> str:
    used = {rel.get("Id") for rel in rels}
    n = 1
    while "rIdFont%d" % n in used:
        n += 1
    return "rIdFont%d" % n


def _ensure_font_table(zin, parts) -> str:
    """Make sure the document relates to a font table; return its part name."""
    rels = parts.setdefault("word/_rels/document.xml.rels", _load_xml(
        zin, "word/_rels/document.xml.rels", '<Relationships xmlns="%s"/>' % _PKG_REL_NS))
    target = _rels_target(rels, _FONT_TABLE_REL)
    if target is None:
        target = "fontTable.xml"
        etree.SubElement(rels, "{%s}Relationship" % _PKG_REL_NS, Id=_new_rid(rels),
                         Type=_FONT_TABLE_REL, Target=target)
        types = parts["[Content_Types].xml"]
        etree.SubElement(types, "{%s}Override" % _CT_NS, PartName="/word/" + target,
                         ContentType=_FONT_TABLE_CT)
    return "word/" + target.lstrip("/").removeprefix("word/")


def _drop_relationship(rels: etree._Element, rid: str | None, table_name: str) -> set[str]:
    """Remove relationship ``rid``; return the part it pointed to (to drop)."""
    for rel in rels.findall("{%s}Relationship" % _PKG_REL_NS):
        if rid and rel.get("Id") == rid:
            rels.remove(rel)
            base = Path(table_name).parent.as_posix()
            return {"%s/%s" % (base, rel.get("Target", "").lstrip("/"))}
    return set()


def _font_entry(table: etree._Element, family: str) -> etree._Element:
    for font in table.findall(_w("font")):
        if font.get(_w("name")) == family:
            return font
    font = etree.SubElement(table, _w("font"))
    font.set(_w("name"), family)
    for tag, val in (("charset", "00"), ("family", "auto"), ("pitch", "variable")):
        insert_in_order(font, etree.Element(_w(tag), {_w("val"): val}), _FONT_CHILD_ORDER)
    return font


def _check_face(face: FontFace, data: bytes, force: bool) -> None:
    kind = _font_kind(data)
    if kind != "truetype" and not force:
        raise ValueError("%s: only single TrueType (.ttf) fonts can be embedded (found %s)"
                         % (face.path, kind))
    if not force and not embedding_allowed(face.path):
        raise PermissionError("%s: the font's licence (OS/2 fsType) does not allow embedding"
                              % face.path)


def embed_fonts(docx_path: Path | str, fonts: list[FontFace], out_path: Path | str | None = None,
                *, force: bool = False) -> list[str]:
    """Embed ``fonts`` into the .docx at ``docx_path``.

    Writes ``out_path`` (default: in place). Each face becomes an obfuscated
    ``word/fonts/fontN.odttf`` part referenced from ``word/fontTable.xml``,
    and ``w:embedTrueTypeFonts`` is switched on in the settings. A face that
    is already embedded for the same family is replaced. Returns the names of
    the font parts written.

    ``force=True`` skips the licence (``fsType``) and file-type checks; you
    are then responsible for the right to embed the font.
    """
    src = Path(docx_path)
    dst = Path(out_path) if out_path else src
    faces = [(f, Path(f.path).read_bytes()) for f in fonts]
    for face, data in faces:
        _check_face(face, data, force)
    with zipfile.ZipFile(src) as zin:
        names = set(zin.namelist())
        parts = {"[Content_Types].xml": etree.fromstring(zin.read("[Content_Types].xml"), SAFE_XML_PARSER),
                 "word/settings.xml": _load_xml(zin, "word/settings.xml",
                                                '<w:settings xmlns:w="%s"/>' % W_NS)}
        table_name = _ensure_font_table(zin, parts)
        table = parts.setdefault(table_name, _load_xml(
            zin, table_name, '<w:fonts xmlns:w="%s" xmlns:r="%s"/>' % (W_NS, R_NS)))
        rels_name = "word/_rels/%s.rels" % Path(table_name).name
        rels = parts.setdefault(rels_name, _load_xml(
            zin, rels_name, '<Relationships xmlns="%s"/>' % _PKG_REL_NS))
        new_files: dict[str, bytes] = {}
        dropped: set[str] = set()
        n = 1
        for face, data in faces:
            while "word/fonts/font%d.odttf" % n in names | set(new_files):
                n += 1
            part_name = "word/fonts/font%d.odttf" % n
            key = font_key(face.family, face.bold, face.italic)
            new_files[part_name] = obfuscate_font(data, key)
            rid = _new_rid(rels)
            etree.SubElement(rels, "{%s}Relationship" % _PKG_REL_NS, Id=rid, Type=_FONT_REL,
                             Target="fonts/font%d.odttf" % n)
            entry = _font_entry(table, face.family)
            tag = _EMBED_TAGS[(face.bold, face.italic)]
            for old in entry.findall(_w(tag)):
                dropped |= _drop_relationship(rels, old.get("{%s}id" % R_NS), table_name)
                entry.remove(old)
            sig = font_signature(face.path)
            if sig and entry.find(_w("sig")) is None:
                insert_in_order(entry, etree.Element(
                    _w("sig"), {_w(k): v for k, v in sig.items()}), _FONT_CHILD_ORDER)
            embed = etree.Element(_w(tag), {"{%s}id" % R_NS: rid, _w("fontKey"): key})
            insert_in_order(entry, embed, _FONT_CHILD_ORDER)
        types = parts["[Content_Types].xml"]
        if not any(d.get("Extension", "").lower() == "odttf"
                   for d in types.findall("{%s}Default" % _CT_NS)):
            etree.SubElement(types, "{%s}Default" % _CT_NS, Extension="odttf", ContentType=_ODTTF_CT)
        settings = parts["word/settings.xml"]
        if settings.find(_w("embedTrueTypeFonts")) is None:
            insert_in_order(settings, etree.Element(_w("embedTrueTypeFonts")), SETTINGS_ORDER)
        tmp = dst.with_name(dst.name + ".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in parts or item.filename in new_files \
                        or item.filename in dropped:
                    continue
                zout.writestr(item, zin.read(item.filename))
            for name, root in parts.items():
                zout.writestr(name, etree.tostring(root, xml_declaration=True,
                                                   encoding="UTF-8", standalone=True))
            for name, data in new_files.items():
                zout.writestr(name, data)
    shutil.move(str(tmp), str(dst))
    return sorted(new_files)
