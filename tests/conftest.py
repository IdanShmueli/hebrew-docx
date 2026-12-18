import struct
import zipfile

import pytest
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"w": W, "r": R}


def w(tag):
    return "{%s}%s" % (W, tag)


def read_part(path, name):
    """Parsed XML of one part of a saved .docx."""
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read(name))


def part_names(path):
    with zipfile.ZipFile(path) as z:
        return set(z.namelist())


def run_texts(el):
    """[(text, rtl value or None)] for every w:r under el that has text."""
    out = []
    for r in el.iter(w("r")):
        text = "".join(t.text or "" for t in r.iter(w("t")))
        if not text:
            continue
        rtl = r.find("w:rPr/w:rtl", NS)
        value = None if rtl is None else (rtl.get(w("val")) or "1")
        out.append((text, value))
    return out


def make_font(path, fs_type=0, sfnt=b"\x00\x01\x00\x00"):
    """A minimal sfnt file with only an OS/2 table: enough for embedding
    tests (licence bits, Hebrew unicode / code-page ranges), not for drawing."""
    os2 = bytearray(96)
    struct.pack_into(">H", os2, 0, 4)                 # version
    struct.pack_into(">H", os2, 8, fs_type)           # fsType
    struct.pack_into(">I", os2, 42, 0x00000800)       # ulUnicodeRange1: bit 11 = Hebrew
    struct.pack_into(">I", os2, 78, 0x00000020)       # ulCodePageRange1: bit 5 = 1255 Hebrew
    header = sfnt + struct.pack(">HHHH", 1, 16, 0, 0)
    record = b"OS/2" + struct.pack(">III", 0, 12 + 16, len(os2))
    path.write_bytes(header + record + bytes(os2))
    return path


@pytest.fixture
def font_file(tmp_path):
    return make_font(tmp_path / "TestSans-Regular.ttf")
