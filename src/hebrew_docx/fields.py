"""Word fields: page numbers and a right-to-left table of contents."""
from __future__ import annotations

import re

from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

from ._order import SETTINGS_ORDER, XML_SPACE, get_or_add
from .rtl import add_rtl_text, format_paragraph, format_rpr

_PLACEHOLDER = re.compile(r"\{(PAGE|NUMPAGES|SECTIONPAGES)\}")


def _control_run(paragraph, fmt):
    run = paragraph.add_run()
    format_rpr(run._r.get_or_add_rPr(), rtl=True, **fmt)
    return run._r


def add_field(paragraph, instruction: str, placeholder: str = "", *,
              dirty: bool = False, **fmt) -> None:
    """Append a complete Word field (begin, instruction, separate, cached
    result, end) to ``paragraph``.

    ``placeholder`` is the cached result shown until the field is updated.
    ``dirty=True`` asks Word to update this field when the file opens.
    Other keywords are run formatting (see :func:`hebrew_docx.format_rpr`).
    """
    fmt.pop("rtl", None)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    if dirty:
        begin.set(qn("w:dirty"), "true")
    _control_run(paragraph, fmt).append(begin)
    instr = OxmlElement("w:instrText")
    instr.set(XML_SPACE, "preserve")
    instr.text = " %s " % instruction.strip()
    _control_run(paragraph, fmt).append(instr)
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    _control_run(paragraph, fmt).append(sep)
    if placeholder:
        add_rtl_text(paragraph, placeholder, **fmt)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    _control_run(paragraph, fmt).append(end)


def add_page_numbers(doc, template: str = "{PAGE}", *, where: str = "footer",
                     align: str = "center", skip_first_page: bool = False,
                     section_index: int = 0, **fmt):
    """Put a page-number line in the header or footer of a section.

    ``template`` mixes text and the placeholders ``{PAGE}``, ``{NUMPAGES}``
    and ``{SECTIONPAGES}``, e.g. ``"עמוד {PAGE} מתוך {NUMPAGES}"``. The
    paragraph is right-to-left, so the line reads correctly in Hebrew.
    ``skip_first_page=True`` leaves the first page (a cover) without it.
    Returns the python-docx ``Paragraph``.
    """
    if where not in ("header", "footer"):
        raise ValueError("where must be 'header' or 'footer'")
    section = doc.sections[section_index]
    if skip_first_page:
        section.different_first_page_header_footer = True
    story = section.header if where == "header" else section.footer
    story.is_linked_to_previous = False
    paragraph = story.paragraphs[0]
    format_paragraph(paragraph, align=align, before=0, after=0)
    pos = 0
    for m in _PLACEHOLDER.finditer(template):
        if m.start() > pos:
            add_rtl_text(paragraph, template[pos:m.start()], **fmt)
        add_field(paragraph, m.group(1), "1", **fmt)
        pos = m.end()
    if pos < len(template):
        add_rtl_text(paragraph, template[pos:], **fmt)
    return paragraph


_TOC_STYLE = (
    '<w:style %(ns)s w:type="paragraph" w:styleId="TOC%(n)d">'
    '<w:name w:val="toc %(n)d"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
    '<w:uiPriority w:val="39"/><w:unhideWhenUsed/>'
    '<w:pPr><w:widowControl/><w:bidi/>'
    '<w:spacing w:before="0" w:after="%(after)d" w:line="240" w:lineRule="auto"/>'
    '<w:ind w:start="%(ind)d" w:left="%(ind)d" w:firstLine="0"/><w:jc w:val="start"/></w:pPr>'
    '<w:rPr>%(fonts)s%(bold)s%(size)s<w:rtl/></w:rPr></w:style>'
)


def install_toc_styles(doc, *, levels: int = 3, font: str | None = None,
                       size: float | None = None, indent_cm: float = 0.5,
                       bold_first_level: bool = True, replace: bool = False) -> None:
    """Add right-to-left ``toc 1`` ... ``toc N`` paragraph styles.

    Word formats table-of-contents entries with these styles; its built-in
    versions are left-to-right. (Word may still rebuild entries left-to-right
    when it updates a TOC itself; :func:`hebrew_docx.bake_toc` fills the TOC
    without Word.) Existing TOC styles are kept unless ``replace``.
    """
    styles = doc.styles.element
    existing = {s.get(qn("w:styleId")): s for s in styles.findall(qn("w:style"))}
    fonts = ('<w:rFonts w:ascii="%s" w:hAnsi="%s" w:eastAsia="%s" w:cs="%s"/>' % ((font,) * 4)
             if font else "")
    size_xml = ('<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % ((round(size * 2),) * 2)
                if size else "")
    for n in range(1, levels + 1):
        sid = "TOC%d" % n
        if sid in existing:
            if not replace:
                continue
            styles.remove(existing[sid])
        bold = "<w:b/><w:bCs/>" if (n == 1 and bold_first_level) else ""
        styles.append(parse_xml(_TOC_STYLE % dict(
            ns=nsdecls("w"), n=n, after=60 if n == 1 else 20,
            ind=int(round((n - 1) * indent_cm * 1440 / 2.54)),
            fonts=fonts, bold=bold, size=size_xml)))


def set_update_fields(doc, on: bool = True) -> None:
    """Ask Word to update all fields (TOC, page counts) when the file opens.

    Word then shows a prompt about updating fields. Turn it off once the TOC
    has been filled (see :func:`hebrew_docx.bake_toc`).
    """
    el = get_or_add(doc.settings.element, "w:updateFields", SETTINGS_ORDER)
    el.set(qn("w:val"), "true" if on else "false")


def add_toc(doc, *, levels: str = "1-3", title: str | None = "תוכן עניינים",
            placeholder: str = "תוכן העניינים יתעדכן בפתיחת המסמך (F9).",
            title_size: float | None = None, font: str | None = None,
            update_on_open: bool = True):
    """Append a table of contents field (with an optional title paragraph).

    The title is a plain bold paragraph, never a heading style, or the table
    of contents would list itself. ``levels`` is the heading range, e.g.
    ``"1-2"``. The entries are filled by Word on open (``update_on_open``) or
    by :func:`hebrew_docx.bake_toc` without Word. Returns the paragraph that
    holds the field.
    """
    if not re.fullmatch(r"\s*\d\s*-\s*\d\s*", levels):
        raise ValueError("levels must look like '1-3'")
    max_level = int(levels.split("-")[1])
    install_toc_styles(doc, levels=max_level, font=font)
    if title:
        tp = doc.add_paragraph()
        format_paragraph(tp, align="start", before=0, after=8, keep_next=True)
        add_rtl_text(tp, title, bold=True, size=title_size, font=font)
    fp = doc.add_paragraph()
    format_paragraph(fp, before=0, after=0)
    add_field(fp, 'TOC \\o "%s" \\h \\z \\u' % levels.replace(" ", ""), placeholder,
              dirty=update_on_open, font=font)
    if update_on_open:
        set_update_fields(doc, True)
    return fp
