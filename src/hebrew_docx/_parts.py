"""Access to the XML parts of a python-docx Document that python-docx itself
does not expose (footnotes, endnotes) or only creates on demand (headers)."""
from __future__ import annotations

import re
from collections.abc import Iterator

from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.part import PartFactory, XmlPart
from lxml import etree

# python-docx loads parts it has no class for as opaque blobs. Load footnotes
# and endnotes as XML so they can be read and edited after Document(path).
PartFactory.part_type_for.setdefault(CT.WML_FOOTNOTES, XmlPart)
PartFactory.part_type_for.setdefault(CT.WML_ENDNOTES, XmlPart)

_STORY = re.compile(r"^/word/(header|footer|footnotes|endnotes)\d*\.xml$")

# For parts read straight from an input .docx zip: never expand entities (no XXE, whatever
# lxml version: lxml < 5 resolved external entities by default), never touch the network.
# huge_tree stays off, so lxml's size limits apply.
SAFE_XML_PARSER = etree.XMLParser(resolve_entities=False, no_network=True)


def story_parts(doc) -> Iterator[XmlPart]:
    """Header, footer, footnote and endnote parts that exist in ``doc``."""
    for part in doc.part.package.iter_parts():
        if _STORY.match(str(part.partname)) and isinstance(part, XmlPart):
            yield part


def story_roots(doc) -> Iterator[etree._Element]:
    """The main document element followed by every other story's root."""
    yield doc.element
    for part in story_parts(doc):
        yield part.element


def part_by_name(doc, partname: str):
    for part in doc.part.package.iter_parts():
        if str(part.partname) == partname:
            return part
    return None
