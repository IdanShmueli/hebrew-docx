"""Real Word footnotes that read right to left.

python-docx has no footnote API. This module creates ``word/footnotes.xml``
with right-to-left separator paragraphs, the ``footnote text`` and
``footnote reference`` styles, the ``w:footnotePr`` settings entry, and
appends footnotes whose text is split into direction runs.

For the separator line to start on the right edge, the section must be
right-to-left too (``w:bidi`` in ``w:sectPr``); :func:`ensure_footnotes_part`
does that by default.
"""
from __future__ import annotations

from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import XmlPart
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.text.paragraph import Paragraph

from ._order import SETTINGS_ORDER, insert_in_order
from ._parts import part_by_name  # noqa: F401  (also registers the footnotes part class)
from .rtl import add_rtl_text, check_alignment, format_rpr, set_section_rtl

FOOTNOTE_TEXT_STYLE = "FootnoteText"
FOOTNOTE_REF_STYLE = "FootnoteReference"

_SEPARATOR = (
    '<w:footnote w:type="%(kind)s" w:id="%(id)d"><w:p><w:pPr><w:bidi/>'
    '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
    '<w:r><w:%(kind)s/></w:r></w:p></w:footnote>'
)


def _footnotes_rel_part(doc):
    for rel in doc.part.rels.values():
        if rel.reltype == RT.FOOTNOTES and not rel.is_external:
            return rel.target_part
    return None


def _add_styles(doc, *, font, size, line_spacing, align) -> None:
    styles = doc.styles.element
    have = {s.get(qn("w:styleId")) for s in styles.findall(qn("w:style"))}
    if FOOTNOTE_TEXT_STYLE not in have:
        rpr = OxmlElement("w:rPr")
        format_rpr(rpr, font=font, size=size, rtl=True)
        styles.append(parse_xml(
            '<w:style %s w:type="paragraph" w:styleId="%s"><w:name w:val="footnote text"/>'
            '<w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/>'
            '<w:pPr><w:widowControl/><w:bidi/><w:spacing w:before="0" w:after="0" w:line="%d" '
            'w:lineRule="auto"/><w:ind w:firstLine="0"/><w:jc w:val="%s"/></w:pPr>%s</w:style>'
            % (nsdecls("w"), FOOTNOTE_TEXT_STYLE, round(line_spacing * 240),
               check_alignment(align), rpr.xml)))
    if FOOTNOTE_REF_STYLE not in have:
        styles.append(parse_xml(
            '<w:style %s w:type="character" w:styleId="%s"><w:name w:val="footnote reference"/>'
            '<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val="superscript"/>'
            '</w:rPr></w:style>' % (nsdecls("w"), FOOTNOTE_REF_STYLE)))


def ensure_footnotes_part(doc, *, font: str | None = None, size: float | None = 10,
                          line_spacing: float = 1.0, align: str = "both",
                          rtl_sections: bool = True) -> XmlPart:
    """Return the footnotes part of ``doc``, creating it if needed.

    On creation: right-to-left separator and continuation-separator notes,
    ``footnote text`` style (``font``, ``size`` in points, ``line_spacing``,
    ``align``) and ``footnote reference`` style (superscript), and
    ``w:footnotePr`` in the settings. Styles that already exist are kept.
    ``rtl_sections=True`` also marks every section right-to-left, which puts
    the separator line on the right.
    """
    part = _footnotes_rel_part(doc)
    if part is None:
        xml = ('<w:footnotes %s>' % nsdecls("w", "r")
               + _SEPARATOR % dict(kind="separator", id=-1)
               + _SEPARATOR % dict(kind="continuationSeparator", id=0)
               + "</w:footnotes>")
        part = XmlPart(PackURI("/word/footnotes.xml"), CT.WML_FOOTNOTES,
                       parse_xml(xml), doc.part.package)
        doc.part.relate_to(part, RT.FOOTNOTES)
        settings = doc.settings.element
        if settings.find(qn("w:footnotePr")) is None:
            insert_in_order(settings, parse_xml(
                '<w:footnotePr %s><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>'
                % nsdecls("w")), SETTINGS_ORDER)
    elif not isinstance(part, XmlPart):
        raise TypeError("the footnotes part was loaded as raw bytes; import hebrew_docx "
                        "before opening the document with docx.Document()")
    _add_styles(doc, font=font, size=size, line_spacing=line_spacing, align=align)
    if rtl_sections:
        for section in doc.sections:
            set_section_rtl(section)
    return part


def _next_id(part: XmlPart) -> int:
    ids = [int(fn.get(qn("w:id"))) for fn in part.element.findall(qn("w:footnote"))]
    return max([0] + ids) + 1


def _reference_run(tag: str, fid: int | None = None):
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    rstyle = OxmlElement("w:rStyle")
    rstyle.set(qn("w:val"), FOOTNOTE_REF_STYLE)
    rpr.append(rstyle)
    rpr.append(OxmlElement("w:rtl"))
    r.append(rpr)
    ref = OxmlElement(tag)
    if fid is not None:
        ref.set(qn("w:id"), str(fid))
    r.append(ref)
    return r


def add_footnote(paragraph, text: str = "", **fmt) -> Paragraph:
    """Append a footnote reference to ``paragraph`` and create the footnote.

    ``text`` is split into direction runs; extra keywords are run formatting
    (see :func:`hebrew_docx.format_rpr`). Returns the footnote's paragraph as a
    python-docx ``Paragraph``, so more runs can be added to it, e.g. with
    :func:`hebrew_docx.add_rtl_text`. (Pictures and hyperlinks inside a
    footnote are not supported through this object.)

    The footnotes part is created on first use with default settings; call
    :func:`ensure_footnotes_part` first to choose its font and size.
    """
    doc_part = paragraph.part
    doc = doc_part.document
    part = ensure_footnotes_part(doc) if _footnotes_rel_part(doc) is None else _footnotes_rel_part(doc)
    fid = _next_id(part)
    paragraph._p.append(_reference_run("w:footnoteReference", fid))
    note = parse_xml(
        '<w:footnote %s w:id="%d"><w:p><w:pPr><w:pStyle w:val="%s"/><w:bidi/></w:pPr></w:p>'
        '</w:footnote>' % (nsdecls("w"), fid, FOOTNOTE_TEXT_STYLE))
    p_el = note.find(qn("w:p"))
    p_el.append(_reference_run("w:footnoteRef"))
    part.element.append(note)
    note_paragraph = Paragraph(p_el, paragraph._parent)
    if text:
        add_rtl_text(note_paragraph, " " + text, **fmt)
    return note_paragraph


def footnote_ids(doc) -> list[int]:
    """Ids of the real footnotes in ``doc`` (separators excluded)."""
    part = _footnotes_rel_part(doc)
    if part is None or not isinstance(part, XmlPart):
        return []
    return [int(fn.get(qn("w:id"))) for fn in part.element.findall(qn("w:footnote"))
            if fn.get(qn("w:type")) in (None, "normal")]
