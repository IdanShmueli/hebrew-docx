import zipfile
from pathlib import Path

import pytest
from docx import Document

from hebrew_docx import (
    FontFace,
    RtlDocument,
    check_docx,
    embed_fonts,
    embedding_allowed,
    font_key,
    font_signature,
    obfuscate_font,
)
from hebrew_docx.cli import main as cli_main

from .conftest import NS, R, make_font, part_names, read_part, w

KEY = "{00010203-0405-0607-0809-0A0B0C0D0E0F}"


def test_obfuscation_follows_the_spec_vector():
    # ECMA-376 17.8.1: XOR the first 32 bytes with the key bytes read from the
    # end of the GUID string: 0F 0E ... 00, twice.
    out = obfuscate_font(bytes(40), KEY)
    expected = bytes(range(15, -1, -1)) * 2
    assert out[:32] == expected
    assert out[32:] == bytes(8)


def test_obfuscation_is_its_own_inverse():
    data = bytes(range(256)) * 2
    assert obfuscate_font(obfuscate_font(data, KEY), KEY) == data


def test_bad_key_is_refused():
    with pytest.raises(ValueError):
        obfuscate_font(b"x" * 40, "{not-a-guid}")


def test_font_key_is_stable_and_per_face():
    assert font_key("Sans") == font_key("Sans")
    assert font_key("Sans") != font_key("Sans", bold=True)
    assert font_key("Sans").startswith("{") and len(font_key("Sans")) == 38


def test_licence_bits(tmp_path):
    assert embedding_allowed(make_font(tmp_path / "a.ttf", fs_type=0x0000))
    assert embedding_allowed(make_font(tmp_path / "b.ttf", fs_type=0x0008))
    assert not embedding_allowed(make_font(tmp_path / "c.ttf", fs_type=0x0002))
    assert not embedding_allowed(make_font(tmp_path / "d.ttf", fs_type=0x0200))


def test_signature_reads_hebrew_ranges(font_file):
    sig = font_signature(font_file)
    assert sig["usb0"] == "00000800" and sig["csb0"] == "00000020"


def _sample(tmp_path):
    doc = RtlDocument()
    doc.paragraph("טקסט בגופן מוטמע")
    out = tmp_path / "fonts.docx"
    doc.save(out)
    return out


def test_embed_fonts_writes_obfuscated_parts(tmp_path, font_file):
    out = _sample(tmp_path)
    bold = make_font(tmp_path / "TestSans-Bold.ttf")
    written = embed_fonts(out, [FontFace("Test Sans", font_file),
                                FontFace("Test Sans", bold, bold=True)])
    assert written == ["word/fonts/font1.odttf", "word/fonts/font2.odttf"]
    table = read_part(out, "word/fontTable.xml")
    entry = table.find("w:font[@w:name='Test Sans']", NS)
    regular = entry.find("w:embedRegular", NS)
    assert entry.find("w:embedBold", NS) is not None
    assert entry.find("w:sig", NS).get(w("usb0")) == "00000800"
    key = regular.get(w("fontKey"))
    rid = regular.get("{%s}id" % R)
    rels = read_part(out, "word/_rels/fontTable.xml.rels")
    target = next(r.get("Target") for r in rels if r.get("Id") == rid)
    with zipfile.ZipFile(out) as z:
        stored = z.read("word/" + target)
    assert stored == obfuscate_font(Path(font_file).read_bytes(), key)
    assert stored != Path(font_file).read_bytes()
    types = read_part(out, "[Content_Types].xml")
    assert any(d.get("Extension") == "odttf" for d in types)
    settings = read_part(out, "word/settings.xml")
    names = [c.tag.split("}")[1] for c in settings]
    assert "embedTrueTypeFonts" in names
    assert names.index("embedTrueTypeFonts") < names.index("defaultTabStop")
    # still a valid document for python-docx and for the checker
    Document(str(out))
    assert check_docx(out).ok


def test_embedding_again_replaces_the_face(tmp_path, font_file):
    out = _sample(tmp_path)
    embed_fonts(out, [FontFace("Test Sans", font_file)])
    embed_fonts(out, [FontFace("Test Sans", font_file)])
    fonts = sorted(n for n in part_names(out) if n.startswith("word/fonts/"))
    assert len(fonts) == 1
    entry = read_part(out, "word/fontTable.xml").find("w:font[@w:name='Test Sans']", NS)
    assert len(entry.findall("w:embedRegular", NS)) == 1


def test_restricted_font_is_refused_unless_forced(tmp_path):
    out = _sample(tmp_path)
    locked = make_font(tmp_path / "Locked.ttf", fs_type=0x0002)
    with pytest.raises(PermissionError):
        embed_fonts(out, [FontFace("Locked", locked)])
    assert "word/fonts/font1.odttf" not in part_names(out)
    embed_fonts(out, [FontFace("Locked", locked)], force=True)
    assert "word/fonts/font1.odttf" in part_names(out)


def test_collections_and_cff_are_refused(tmp_path):
    out = _sample(tmp_path)
    for name, head in (("c.ttc", b"ttcf"), ("o.otf", b"OTTO")):
        with pytest.raises(ValueError):
            embed_fonts(out, [FontFace("X", make_font(tmp_path / name, sfnt=head))])


def test_embed_to_a_new_file_keeps_the_source(tmp_path, font_file):
    src = _sample(tmp_path)
    dst = tmp_path / "copy.docx"
    embed_fonts(src, [FontFace("Test Sans", font_file)], dst)
    assert "word/fonts/font1.odttf" in part_names(dst)
    assert "word/fonts/font1.odttf" not in part_names(src)


def test_cli_embed_fonts(tmp_path, font_file, capsys):
    out = _sample(tmp_path)
    assert cli_main(["embed-fonts", str(out), "--font", "Test Sans=%s" % font_file]) == 0
    assert "font1.odttf" in capsys.readouterr().out


SYSTEM_HEBREW_FONT = Path("/usr/share/fonts/truetype/noto/NotoSansHebrew-Regular.ttf")


@pytest.mark.skipif(not SYSTEM_HEBREW_FONT.exists(), reason="Noto Sans Hebrew not installed")
def test_real_open_font(tmp_path):
    assert embedding_allowed(SYSTEM_HEBREW_FONT)
    sig = font_signature(SYSTEM_HEBREW_FONT)
    assert int(sig["usb0"], 16) & 0x800          # declares Hebrew coverage
    out = _sample(tmp_path)
    embed_fonts(out, [FontFace("Noto Sans Hebrew", SYSTEM_HEBREW_FONT)])
    assert check_docx(out).ok
