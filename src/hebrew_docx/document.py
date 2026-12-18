"""A small builder for right-to-left Word documents on top of python-docx."""
from __future__ import annotations

import datetime as _dt
import re
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Cm, Twips

from ._order import PPR_ORDER, RPR_ORDER, TBLPR_ORDER, TRPR_ORDER, fix_element_order, get_or_add
from ._parts import story_roots
from .fields import add_page_numbers, add_toc, set_update_fields
from .footnotes import add_footnote, ensure_footnotes_part
from .lists import new_list, set_list_item
from .rtl import (
    add_rtl_text,
    check_alignment,
    format_paragraph,
    format_rpr,
    set_document_rtl,
    set_table_rtl,
    stamp_direction,
)

_PAGE_SIZES = {"A4": (11906, 16838), "Letter": (12240, 15840)}  # twips
_CM_TO_TWIPS = 1440 / 2.54


@dataclass(frozen=True)
class Preset:
    """Page and text settings for :class:`RtlDocument`.

    Sizes in points, ``line_spacing`` as a multiple, lengths in centimetres,
    ``margins_cm`` as (top, right, bottom, left). ``heading_sizes`` are for
    heading levels 1, 2, 3, ... ``align`` is a body alignment from
    :data:`hebrew_docx.ALIGNMENTS`.
    """

    font: str = "Arial"
    size: float = 11
    line_spacing: float = 1.15
    space_after: float = 6
    align: str = "start"
    first_line_indent_cm: float = 0
    page: str = "A4"
    margins_cm: tuple[float, float, float, float] = (2.0, 2.0, 2.0, 2.0)
    title_size: float = 18
    heading_sizes: tuple[float, ...] = (14, 12, 11)
    heading_color: str = "000000"
    footnote_size: float = 9
    footnote_line_spacing: float = 1.0
    table_size: float | None = None
    lang: str = "he-IL"

    def __post_init__(self):
        check_alignment(self.align)
        if self.page not in _PAGE_SIZES:
            raise ValueError("page must be one of %s" % list(_PAGE_SIZES))


#: Neutral defaults: Arial 11 pt, 1.15 lines, A4, 2 cm margins.
DEFAULT = Preset()

#: A common academic layout: David 12 pt, 1.5 lines, justified, 2.5 cm
#: margins, 10 pt single-spaced footnotes. (David ships with Windows and
#: Office; on other systems embed an open font, see :func:`embed_fonts`.)
ACADEMIC = Preset(font="David", size=12, line_spacing=1.5, space_after=0, align="both",
                  margins_cm=(2.5, 2.5, 2.5, 2.5), title_size=16, heading_sizes=(14, 12, 12),
                  footnote_size=10)

# Inline markup: [[fn:footnote text]], **bold**, *italic* (no space inside the stars).
_TOKENS = re.compile(r"(\[\[fn:.+?\]\]|\*\*.+?\*\*|\*(?=\S)[^*\n]+?(?<=\S)\*)")


class RtlDocument:
    """A python-docx ``Document`` set up for right-to-left text.

    Example::

        doc = RtlDocument(ACADEMIC)
        doc.heading("מבוא")
        doc.paragraph("טקסט עם **הדגשה** והערת שוליים[[fn:מקור, עמ' 12.]]")
        doc.save("out.docx")

    The underlying python-docx object is :attr:`document`; everything this
    class does not cover can be done there directly.
    """

    def __init__(self, preset: Preset = DEFAULT, *, title: str = "", author: str = ""):
        self.preset = preset
        self.document = Document()
        self._numbered_list: int | None = None
        self._bullet_list: int | None = None
        self._has_toc = False
        self._setup_page()
        set_document_rtl(self.document, font=preset.font, size=preset.size, lang=preset.lang)
        self._setup_normal()
        self._setup_headings()
        self._setup_metadata(title, author)

    # -- setup ---------------------------------------------------------------------
    def _setup_page(self) -> None:
        p = self.preset
        sec = self.document.sections[0]
        width, height = _PAGE_SIZES[p.page]
        sec.page_width, sec.page_height = Twips(width), Twips(height)
        top, right, bottom, left = p.margins_cm
        sec.top_margin, sec.right_margin = Cm(top), Cm(right)
        sec.bottom_margin, sec.left_margin = Cm(bottom), Cm(left)
        sec.header_distance = sec.footer_distance = Cm(1.25)

    def _setup_normal(self) -> None:
        p = self.preset
        normal = self.document.styles["Normal"].element
        ppr = normal.get_or_add_pPr()
        get_or_add(ppr, "w:widowControl", PPR_ORDER)
        sp = get_or_add(ppr, "w:spacing", PPR_ORDER)
        sp.set(qn("w:before"), "0")
        sp.set(qn("w:after"), str(round(p.space_after * 20)))
        sp.set(qn("w:line"), str(round(p.line_spacing * 240)))
        sp.set(qn("w:lineRule"), "auto")
        if p.first_line_indent_cm:
            get_or_add(ppr, "w:ind", PPR_ORDER).set(
                qn("w:firstLine"), str(round(p.first_line_indent_cm * _CM_TO_TWIPS)))
        get_or_add(ppr, "w:jc", PPR_ORDER).set(qn("w:val"), p.align)

    def _setup_headings(self) -> None:
        p = self.preset
        for level, size in enumerate(p.heading_sizes, start=1):
            style = self.document.styles["Heading %d" % level].element
            rpr = style.get_or_add_rPr()
            color = get_or_add(rpr, "w:color", RPR_ORDER)
            for attr in list(color.attrib):        # drop theme colour references
                del color.attrib[attr]
            format_rpr(rpr, font=p.font, size=size, bold=True, color=p.heading_color, rtl=True)
            ppr = style.get_or_add_pPr()
            for tag in ("w:keepNext", "w:keepLines", "w:bidi"):
                get_or_add(ppr, tag, PPR_ORDER)
            sp = get_or_add(ppr, "w:spacing", PPR_ORDER)
            for attr in list(sp.attrib):
                del sp.attrib[attr]
            sp.set(qn("w:before"), str(round(max(6.0, size) * 20)))
            sp.set(qn("w:after"), str(round(6 * 20)))
            get_or_add(ppr, "w:ind", PPR_ORDER).set(qn("w:firstLine"), "0")
            get_or_add(ppr, "w:jc", PPR_ORDER).set(qn("w:val"), "start")
            get_or_add(ppr, "w:outlineLvl", PPR_ORDER).set(qn("w:val"), str(level - 1))

    def _setup_metadata(self, title: str, author: str) -> None:
        cp = self.document.core_properties
        now = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0)
        cp.title = title
        cp.author = author
        cp.last_modified_by = author
        cp.comments = ""            # the python-docx template says "generated by python-docx"
        cp.created = now
        cp.modified = now
        cp.revision = 1
        cp.language = self.preset.lang

    # -- inline text ---------------------------------------------------------------
    def _fill(self, paragraph, text: str, *, markup: bool, allow_footnotes: bool = True, **fmt) -> None:
        if not markup:
            add_rtl_text(paragraph, text, **fmt)
            return
        for tok in _TOKENS.split(text):
            if not tok:
                continue
            if tok.startswith("[[fn:") and tok.endswith("]]") and allow_footnotes:
                self._footnote(paragraph, tok[5:-2])
            elif tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
                add_rtl_text(paragraph, tok[2:-2], **{**fmt, "bold": True})
            elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2 and not tok.startswith("**"):
                add_rtl_text(paragraph, tok[1:-1], **{**fmt, "italic": True})
            else:
                add_rtl_text(paragraph, tok, **fmt)

    def _footnote(self, paragraph, text: str) -> None:
        self._ensure_footnotes()
        note = add_footnote(paragraph)
        add_rtl_text(note, " ")
        self._fill(note, text, markup=True, allow_footnotes=False)

    def _ensure_footnotes(self):
        p = self.preset
        return ensure_footnotes_part(self.document, font=p.font, size=p.footnote_size,
                                     line_spacing=p.footnote_line_spacing,
                                     align="both" if p.align == "both" else "start")

    # -- blocks --------------------------------------------------------------------
    def title(self, text: str, *, markup: bool = True):
        """A centred, bold, large title line (not a heading: it stays out of the TOC)."""
        para = self.document.add_paragraph()
        format_paragraph(para, align="center", before=0, after=12, keep_next=True)
        self._first_line_zero(para)
        self._fill(para, text, markup=markup, bold=True, size=self.preset.title_size)
        return para

    def heading(self, text: str, level: int = 1, *, page_break: bool = False, markup: bool = True):
        """A real Word heading (``Heading 1`` ... ``Heading N``): it shows in
        the navigation pane and in a table of contents."""
        if not 1 <= level <= len(self.preset.heading_sizes):
            raise ValueError("level must be 1..%d" % len(self.preset.heading_sizes))
        para = self.document.add_paragraph(style="Heading %d" % level)
        format_paragraph(para, page_break_before=page_break)
        self._fill(para, text, markup=markup)
        return para

    def paragraph(self, text: str = "", *, align: str | None = None, bold: bool | None = None,
                  italic: bool | None = None, size: float | None = None,
                  keep_with_next: bool = False, markup: bool = True):
        """A body paragraph. With ``markup`` (default) the text may hold
        ``**bold**``, ``*italic*`` and ``[[fn:footnote text]]``."""
        para = self.document.add_paragraph()
        format_paragraph(para, align=align, keep_next=keep_with_next)
        self._fill(para, text, markup=markup, bold=bold, italic=italic, size=size)
        return para

    def quote(self, text: str, *, indent_cm: float = 1.0, markup: bool = True):
        """An indented, single-spaced block (a quoted passage), indented
        equally on both sides so it looks the same in every application."""
        para = self.document.add_paragraph()
        format_paragraph(para, line_spacing=1.0, after=self.preset.space_after or 6)
        twips = str(round(indent_cm * _CM_TO_TWIPS))
        ind = get_or_add(para._p.get_or_add_pPr(), "w:ind", PPR_ORDER)
        for side in ("w:left", "w:right"):
            ind.set(qn(side), twips)
        ind.set(qn("w:firstLine"), "0")
        self._fill(para, text, markup=markup)
        return para

    def bullet(self, text: str, level: int = 0, *, markup: bool = True):
        """A bulleted list item (a real Word list)."""
        if self._bullet_list is None:
            self._bullet_list = new_list(self.document, "bullet", font=self.preset.font)
        return self._list_item(text, self._bullet_list, level, markup)

    def numbered(self, text: str, level: int = 0, *, restart: bool = False, markup: bool = True):
        """A numbered list item. ``restart=True`` starts a new list at 1."""
        if restart or self._numbered_list is None:
            self._numbered_list = new_list(self.document, "decimal", font=self.preset.font)
        return self._list_item(text, self._numbered_list, level, markup)

    def _list_item(self, text, num_id, level, markup):
        para = self.document.add_paragraph()
        format_paragraph(para, keep_lines=True)
        set_list_item(para, num_id, level)
        self._first_line_zero(para)
        self._fill(para, text, markup=markup)
        return para

    def table(self, header: list[str], rows: list[list[str]], *, widths_cm: list[float] | None = None,
              size: float | None = None, markup: bool = True):
        """A grid table that reads right to left (first column on the right).

        The header row repeats on every page and no row is split across
        pages. ``widths_cm`` sets column widths (first = rightmost column);
        by default the text width is shared equally.
        """
        ncols = len(header)
        if any(len(r) > ncols for r in rows):
            raise ValueError("a row has more cells than the header")
        size = size or self.preset.table_size or max(self.preset.size - 1, 8)
        table = self.document.add_table(rows=len(rows) + 1, cols=ncols)
        table.style = self.document.styles["Table Grid"]
        widths = self._column_widths(ncols, widths_cm)
        self._fix_table_layout(table, widths)
        for r_i, values in enumerate([header] + rows):
            tr = table.rows[r_i]._tr
            get_or_add(tr.get_or_add_trPr(), "w:cantSplit", TRPR_ORDER)
            if r_i == 0:
                get_or_add(tr.get_or_add_trPr(), "w:tblHeader", TRPR_ORDER)
            for c_i in range(ncols):
                cell = table.rows[r_i].cells[c_i]
                cell.width = Twips(widths[c_i])
                para = cell.paragraphs[0]
                format_paragraph(para, align="start", before=1, after=1, line_spacing=1.0)
                self._first_line_zero(para)
                value = values[c_i] if c_i < len(values) else ""
                self._fill(para, str(value), markup=markup, size=size, bold=True if r_i == 0 else None)
        set_table_rtl(table)
        spacer = self.document.add_paragraph()
        format_paragraph(spacer, after=self.preset.space_after or 6)
        return table

    def _column_widths(self, ncols: int, widths_cm) -> list[int]:
        sec = self.document.sections[0]
        usable = int(sec.page_width.twips - sec.left_margin.twips - sec.right_margin.twips)
        if widths_cm is None:
            return [usable // ncols] * ncols
        if len(widths_cm) != ncols:
            raise ValueError("widths_cm needs one width per column")
        return [round(w * _CM_TO_TWIPS) for w in widths_cm]

    @staticmethod
    def _fix_table_layout(table, widths: list[int]) -> None:
        # python-docx writes an equal-width grid; LibreOffice lays a table out
        # from the grid, Word from the cells. Write both the same.
        tbl = table._tbl
        for col, width in zip(tbl.tblGrid.findall(qn("w:gridCol")), widths):
            col.set(qn("w:w"), str(width))
        tblw = get_or_add(tbl.tblPr, "w:tblW", TBLPR_ORDER)
        tblw.set(qn("w:w"), str(sum(widths)))
        tblw.set(qn("w:type"), "dxa")
        get_or_add(tbl.tblPr, "w:tblLayout", TBLPR_ORDER).set(qn("w:type"), "fixed")

    @staticmethod
    def _first_line_zero(para) -> None:
        get_or_add(para._p.get_or_add_pPr(), "w:ind", PPR_ORDER).set(qn("w:firstLine"), "0")

    def toc(self, title: str | None = "תוכן עניינים", *, levels: str = "1-3",
            page_break_after: bool = True):
        """A table of contents. Word fills it when the file is opened; or call
        :meth:`save` with ``bake=True`` to fill it now with LibreOffice."""
        para = add_toc(self.document, levels=levels, title=title, font=self.preset.font)
        self._has_toc = True
        if page_break_after:
            self.page_break()
        return para

    def page_numbers(self, template: str = "עמוד {PAGE} מתוך {NUMPAGES}", *,
                     where: str = "footer", align: str = "center", skip_first_page: bool = False):
        """Page numbers in the footer (or header); see :func:`add_page_numbers`."""
        return add_page_numbers(self.document, template, where=where, align=align,
                                skip_first_page=skip_first_page, font=self.preset.font,
                                size=max(self.preset.size - 1, 8))

    def page_break(self) -> None:
        """Start a new page."""
        para = self.document.add_paragraph()
        format_paragraph(para, before=0, after=0)
        para.add_run().add_break(WD_BREAK.PAGE)

    def footnote(self, paragraph, text: str, *, markup: bool = True):
        """Add a footnote at the end of ``paragraph`` (a paragraph this object
        returned). Returns the footnote's paragraph."""
        self._ensure_footnotes()
        note = add_footnote(paragraph)
        add_rtl_text(note, " ")
        self._fill(note, text, markup=markup, allow_footnotes=False)
        return note

    # -- output --------------------------------------------------------------------
    def save(self, path: str | Path, *, bake: bool = False, stamp: bool = True) -> int | None:
        """Write the .docx file.

        ``stamp`` writes explicit direction on every run (see
        :func:`stamp_direction`). ``bake=True`` fills the table of contents
        with page numbers through LibreOffice (:func:`bake_toc`) and returns
        the page count; otherwise returns ``None``.
        """
        path = Path(path)
        doc = self.document
        doc.core_properties.modified = _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0)
        if stamp:
            stamp_direction(doc)
        if self._has_toc:
            set_update_fields(doc, not bake)
        fix_element_order(story_roots(doc))
        doc.save(str(path))
        if bake and self._has_toc:
            from .bake import bake_toc
            return bake_toc(path)
        return None
