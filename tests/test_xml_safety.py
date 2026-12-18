"""Parts of an input .docx are parsed without expanding entities (no XXE).

lxml < 5 resolved external entities by default and the dependency floor is lxml 4.9, so each
test first makes lxml's default parser resolve them: the package must not rely on lxml's
defaults."""
import re
import zipfile

import pytest
from lxml import etree

from hebrew_docx import FontFace, RtlDocument, embed_fonts
from hebrew_docx.bake import _measuring_copy

from .conftest import make_font

SECRET = "SECRET-FROM-A-LOCAL-FILE"


@pytest.fixture
def entity_resolving_default():
    etree.set_default_parser(etree.XMLParser(resolve_entities=True))
    yield
    etree.set_default_parser()


def _with_external_entity(data, uri):
    """Declare an external entity that points at a local file and use it as the root's text."""
    start = data.index(b"?>") + 2 if data.startswith(b"<?xml") else 0
    root = data.index(b"<", start)
    name = re.match(rb"<([\w:.-]+)", data[root:]).group(1)
    tag_end = data.index(b">", root) + 1
    doctype = b'<!DOCTYPE %s [<!ENTITY xxe SYSTEM "%s">]>' % (name, uri.encode())
    return data[:root] + doctype + data[root:tag_end] + b"&xxe;" + data[tag_end:]


def _hostile_docx(tmp_path, parts):
    secret = tmp_path / "secret.txt"
    secret.write_text(SECRET, encoding="utf-8")
    plain = tmp_path / "plain.docx"
    doc = RtlDocument()
    doc.paragraph("טקסט")
    doc.save(plain)
    out = tmp_path / "hostile.docx"
    with zipfile.ZipFile(plain) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in parts:
                data = _with_external_entity(data, secret.as_uri())
            zout.writestr(item, data)
    return out


def _part(path, name):
    with zipfile.ZipFile(path) as z:
        return z.read(name)


def test_the_hostile_fixture_does_expand_with_a_resolving_parser(tmp_path, entity_resolving_default):
    # guard: without the package's own parser, the entity in the fixture really is expanded
    src = _hostile_docx(tmp_path, {"word/settings.xml"})
    root = etree.fromstring(_part(src, "word/settings.xml"))
    assert SECRET in etree.tostring(root, encoding="unicode")


def test_embed_fonts_does_not_expand_external_entities(tmp_path, entity_resolving_default):
    src = _hostile_docx(tmp_path, {"[Content_Types].xml", "word/settings.xml"})
    out = tmp_path / "embedded.docx"
    embed_fonts(src, [FontFace("Test Sans", make_font(tmp_path / "TestSans-Regular.ttf"))], out)
    for name in ("[Content_Types].xml", "word/settings.xml"):
        assert SECRET.encode() not in _part(out, name)


def test_measuring_copy_does_not_expand_external_entities(tmp_path, entity_resolving_default):
    src = _hostile_docx(tmp_path, {"word/document.xml"})
    out = tmp_path / "measure.docx"
    _measuring_copy(src, out)
    assert SECRET.encode() not in _part(out, "word/document.xml")
