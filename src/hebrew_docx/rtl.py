"""Right-to-left properties for runs, paragraphs, tables, sections and the
document defaults.

Units used throughout this package: font sizes and paragraph spacing in
points, line spacing as a multiple of single spacing, indents in centimetres.
"""
from __future__ import annotations

from docx.oxml.ns import qn

from ._order import (
    PPR_ORDER,
    RPR_ORDER,
    SECTPR_ORDER,
    TBLPR_ORDER,
    get_or_add,
)
from ._parts import story_roots
from ._styles import StyleResolver
from .bidi import bidi_segments, has_latin, has_rtl

#: ``w:jc`` values that mean the same thing in every renderer for a bidi
#: paragraph. ``left`` / ``right`` are refused: Word reads them logically on a
#: right-to-left paragraph (``left`` = start = the visual right), LibreOffice
#: and others may read them physically, so they flip between applications.
ALIGNMENTS = frozenset({"start", "end", "center", "both", "distribute"})

_FONT_SLOTS = ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs")
_THEME_ATTRS = ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme")
_CM_TO_TWIPS = 1440 / 2.54


def check_alignment(align: str) -> str:
    """Return ``align`` if it is a safe bidi alignment, else raise ValueError."""
    if align not in ALIGNMENTS:
        raise ValueError(
            "alignment %r is not allowed; use one of %s. 'left'/'right' mean "
            "different sides in different applications on a right-to-left "
            "paragraph: use 'start' (the right edge in RTL) or 'end'."
            % (align, ", ".join(sorted(ALIGNMENTS))))
    return align


def _set_toggle(rpr, tag: str, value: bool | None) -> None:
    if value is None:
        return
    el = get_or_add(rpr, tag, RPR_ORDER)
    if value:
        el.attrib.pop(qn("w:val"), None)
    else:
        el.set(qn("w:val"), "0")


def set_fonts(rpr, font: str) -> None:
    """Point all four font slots of an ``w:rPr`` at ``font`` and drop theme
    font references, which would otherwise win in some renderers."""
    rf = get_or_add(rpr, "w:rFonts", RPR_ORDER)
    for attr in _THEME_ATTRS:
        rf.attrib.pop(qn(attr), None)
    for slot in _FONT_SLOTS:
        rf.set(qn(slot), font)


def format_rpr(rpr, *, font: str | None = None, size: float | None = None,
               bold: bool | None = None, italic: bool | None = None,
               underline: bool | None = None, color: str | None = None,
               rtl: bool | None = None, lang: str | None = None) -> None:
    """Write run properties into an ``w:rPr`` element in schema order.

    Bold, italic and size are written twice, for Latin (``w:b``, ``w:sz`` ...)
    and complex script (``w:bCs``, ``w:szCs`` ...): Word formats Hebrew and
    Arabic with the complex-script half only. ``None`` leaves a property as it
    is. ``rtl=False`` writes an explicit ``w:rtl w:val="0"``.
    """
    if font:
        set_fonts(rpr, font)
    for tag in ("w:b", "w:bCs"):
        _set_toggle(rpr, tag, bold)
    for tag in ("w:i", "w:iCs"):
        _set_toggle(rpr, tag, italic)
    if color:
        get_or_add(rpr, "w:color", RPR_ORDER).set(qn("w:val"), color)
    if size is not None:
        half_points = str(int(round(size * 2)))
        for tag in ("w:sz", "w:szCs"):
            get_or_add(rpr, tag, RPR_ORDER).set(qn("w:val"), half_points)
    if underline is not None:
        get_or_add(rpr, "w:u", RPR_ORDER).set(qn("w:val"), "single" if underline else "none")
    _set_toggle(rpr, "w:rtl", rtl)
    if lang:
        get_or_add(rpr, "w:lang", RPR_ORDER).set(qn("w:bidi"), lang)


def format_run(run, **fmt) -> None:
    """Apply :func:`format_rpr` keywords to a python-docx ``Run``."""
    format_rpr(run._r.get_or_add_rPr(), **fmt)


def add_rtl_text(paragraph, text: str, *, base: str = "R", **fmt) -> list:
    """Append ``text`` to ``paragraph`` as one run per direction segment.

    Right-to-left segments get ``w:rtl``; left-to-right segments get an
    explicit ``w:rtl w:val="0"``. Other keywords go to :func:`format_rpr`.
    Returns the new python-docx ``Run`` objects.
    """
    fmt.pop("rtl", None)
    runs = []
    for is_rtl, chunk in bidi_segments(text, base=base):
        run = paragraph.add_run(chunk)
        format_run(run, rtl=is_rtl, **fmt)
        runs.append(run)
    return runs


def format_paragraph(paragraph, *, rtl: bool = True, align: str | None = None,
                     before: float | None = None, after: float | None = None,
                     line_spacing: float | None = None, first_line_indent: float | None = None,
                     keep_next: bool = False, keep_lines: bool = False,
                     page_break_before: bool = False, style: str | None = None) -> None:
    """Set paragraph properties in schema order.

    ``before`` / ``after`` in points, ``line_spacing`` as a multiple (1.5 =
    one and a half lines), ``first_line_indent`` in centimetres, ``align``
    from :data:`ALIGNMENTS`. ``rtl=True`` writes ``w:bidi``; ``rtl=False``
    writes ``w:bidi w:val="0"`` (a left-to-right paragraph in an RTL document).
    """
    if style:
        paragraph.style = style
    ppr = paragraph._p.get_or_add_pPr()
    if keep_next:
        get_or_add(ppr, "w:keepNext", PPR_ORDER)
    if keep_lines:
        get_or_add(ppr, "w:keepLines", PPR_ORDER)
    if page_break_before:
        get_or_add(ppr, "w:pageBreakBefore", PPR_ORDER)
    bidi = get_or_add(ppr, "w:bidi", PPR_ORDER)
    if rtl:
        bidi.attrib.pop(qn("w:val"), None)
    else:
        bidi.set(qn("w:val"), "0")
    if before is not None or after is not None or line_spacing is not None:
        sp = get_or_add(ppr, "w:spacing", PPR_ORDER)
        if before is not None:
            sp.set(qn("w:before"), str(int(round(before * 20))))
        if after is not None:
            sp.set(qn("w:after"), str(int(round(after * 20))))
        if line_spacing is not None:
            sp.set(qn("w:line"), str(int(round(line_spacing * 240))))
            sp.set(qn("w:lineRule"), "auto")
    if first_line_indent is not None:
        ind = get_or_add(ppr, "w:ind", PPR_ORDER)
        ind.set(qn("w:firstLine"), str(int(round(first_line_indent * _CM_TO_TWIPS))))
    if align:
        get_or_add(ppr, "w:jc", PPR_ORDER).set(qn("w:val"), check_alignment(align))


def set_table_rtl(table) -> None:
    """Make a python-docx ``Table`` read right to left: first column on the
    right (``w:bidiVisual``) and every cell paragraph RTL."""
    get_or_add(table._tbl.tblPr, "w:bidiVisual", TBLPR_ORDER)
    for p in table._tbl.iter(qn("w:p")):
        ppr = p.get_or_add_pPr()
        get_or_add(ppr, "w:bidi", PPR_ORDER).attrib.pop(qn("w:val"), None)


def set_section_rtl(section) -> None:
    """Right-to-left section (``w:bidi`` in ``w:sectPr``): page columns and
    the footnote separator line start on the right."""
    get_or_add(section._sectPr, "w:bidi", SECTPR_ORDER)


def set_document_rtl(doc, *, font: str | None = None, size: float | None = None,
                     lang: str = "he-IL") -> None:
    """Make right-to-left the default of the whole document.

    Writes the document defaults (``w:docDefaults``: ``w:bidi``, ``w:rtl``,
    the complex-script language ``lang`` and, if given, ``font`` / ``size``),
    the Normal style and every section. Paragraphs that Word generates itself
    (a table of contents above all) take their direction from these defaults,
    not from the paragraphs around them.
    """
    styles = doc.styles.element
    dd = styles.find(qn("w:docDefaults"))
    if dd is None:
        dd = styles.makeelement(qn("w:docDefaults"), {})
        styles.insert(0, dd)
    rpd = dd.find(qn("w:rPrDefault"))
    if rpd is None:
        rpd = dd.makeelement(qn("w:rPrDefault"), {})
        dd.insert(0, rpd)
    rpr = rpd.find(qn("w:rPr"))
    if rpr is None:
        rpr = rpd.makeelement(qn("w:rPr"), {})
        rpd.append(rpr)
    format_rpr(rpr, font=font, size=size, rtl=True, lang=lang)
    ppd = dd.find(qn("w:pPrDefault"))
    if ppd is None:
        ppd = dd.makeelement(qn("w:pPrDefault"), {})
        dd.append(ppd)
    ppr = ppd.find(qn("w:pPr"))
    if ppr is None:
        ppr = ppd.makeelement(qn("w:pPr"), {})
        ppd.append(ppr)
    get_or_add(ppr, "w:widowControl", PPR_ORDER)
    get_or_add(ppr, "w:bidi", PPR_ORDER).attrib.pop(qn("w:val"), None)

    normal = doc.styles["Normal"].element
    get_or_add(normal.get_or_add_pPr(), "w:bidi", PPR_ORDER).attrib.pop(qn("w:val"), None)
    format_rpr(normal.get_or_add_rPr(), font=font, size=size, rtl=True)
    for section in doc.sections:
        set_section_rtl(section)


def stamp_direction(doc) -> tuple[int, int]:
    """Write ``w:rtl`` explicitly on every text run and on the paragraph mark
    of every right-to-left paragraph, in all stories (body, tables, headers,
    footers, footnotes).

    Inherited-only direction renders correctly but edits badly: Word can treat
    a Hebrew run that only inherits ``w:rtl`` as Latin text and switch the
    keyboard language while the user types in it. Rules: a run with a
    right-to-left letter gets ``w:rtl``; a run with Latin letters and no RTL
    letter gets ``w:rtl w:val="0"``; a run of digits / punctuation only keeps
    an explicit value it already has, else follows its paragraph.

    Returns ``(runs stamped, paragraph marks stamped)``.
    """
    resolver = StyleResolver(doc.styles.element)
    n_runs = n_marks = 0
    for root in story_roots(doc):
        for p in root.iter(qn("w:p")):
            p_rtl = resolver.paragraph_bidi(p)
            if p_rtl:
                ppr = p.get_or_add_pPr()
                mark = get_or_add(get_or_add(ppr, "w:rPr", PPR_ORDER), "w:rtl", RPR_ORDER)
                mark.attrib.pop(qn("w:val"), None)
                n_marks += 1
            for r in p.iter(qn("w:r")):
                text = "".join(t.text or "" for t in r.iter(qn("w:t")))
                if not text:
                    continue
                rpr = r.get_or_add_rPr()
                if has_rtl(text):
                    value = True
                elif has_latin(text) or any(c.isalpha() for c in text):
                    value = False
                elif rpr.find(qn("w:rtl")) is not None:
                    continue
                else:
                    value = p_rtl
                _set_toggle(rpr, "w:rtl", value)
                n_runs += 1
    return n_runs, n_marks
