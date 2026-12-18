"""Effective direction of paragraphs and runs: direct formatting, then the
style chain, then the document defaults.

Word drops direct ``w:bidi`` / ``w:rtl`` that merely repeat the inherited value
when it re-saves a file, so "is the attribute on this element" is the wrong
question. These helpers answer "what will Word use".
"""
from __future__ import annotations

from docx.oxml.ns import qn
from lxml import etree

_OFF = ("0", "false", "off")


def is_on(el: etree._Element | None) -> bool:
    """An OOXML toggle element is ON unless it carries ``w:val`` 0/false/off."""
    return el is not None and (el.get(qn("w:val")) or "1").lower() not in _OFF


class StyleResolver:
    """Resolve inherited paragraph / run properties from ``word/styles.xml``."""

    def __init__(self, styles_root: etree._Element | None):
        self._styles: dict[str, etree._Element] = {}
        self._default_para: str | None = None
        self._dd_ppr = self._dd_rpr = None
        if styles_root is None:
            return
        dd = styles_root.find(qn("w:docDefaults"))
        if dd is not None:
            self._dd_ppr = dd.find("%s/%s" % (qn("w:pPrDefault"), qn("w:pPr")))
            self._dd_rpr = dd.find("%s/%s" % (qn("w:rPrDefault"), qn("w:rPr")))
        for st in styles_root.findall(qn("w:style")):
            sid = st.get(qn("w:styleId"))
            self._styles[sid] = st
            if st.get(qn("w:type")) == "paragraph" and is_on_attr(st.get(qn("w:default"))):
                self._default_para = sid

    def _chain(self, sid: str | None):
        seen = set()
        while sid and sid in self._styles and sid not in seen:
            seen.add(sid)
            st = self._styles[sid]
            yield st
            based = st.find(qn("w:basedOn"))
            sid = based.get(qn("w:val")) if based is not None else None

    def _from_chain(self, sid, container: str, tag: str):
        for st in self._chain(sid):
            box = st.find(qn(container))
            if box is not None and box.find(qn(tag)) is not None:
                return box.find(qn(tag))
        return None

    def paragraph_style_id(self, p_el: etree._Element) -> str | None:
        ps = p_el.find("%s/%s" % (qn("w:pPr"), qn("w:pStyle")))
        return ps.get(qn("w:val")) if ps is not None else self._default_para

    def style_name(self, sid: str | None) -> str:
        st = self._styles.get(sid or "")
        name = st.find(qn("w:name")) if st is not None else None
        return (name.get(qn("w:val")) or "") if name is not None else ""

    def paragraph_bidi(self, p_el: etree._Element) -> bool:
        """True if the paragraph's base direction is right-to-left."""
        own = p_el.find("%s/%s" % (qn("w:pPr"), qn("w:bidi")))
        if own is not None:
            return is_on(own)
        found = self._from_chain(self.paragraph_style_id(p_el), "w:pPr", "w:bidi")
        if found is not None:
            return is_on(found)
        return self._dd_ppr is not None and is_on(self._dd_ppr.find(qn("w:bidi")))

    def run_rtl(self, r_el: etree._Element, p_el: etree._Element | None) -> bool:
        """True if the run is marked complex-script right-to-left (``w:rtl``)."""
        rpr = r_el.find(qn("w:rPr"))
        own = rpr.find(qn("w:rtl")) if rpr is not None else None
        if own is not None:
            return is_on(own)
        rstyle = rpr.find(qn("w:rStyle")) if rpr is not None else None
        if rstyle is not None:
            found = self._from_chain(rstyle.get(qn("w:val")), "w:rPr", "w:rtl")
            if found is not None:
                return is_on(found)
        if p_el is not None:
            found = self._from_chain(self.paragraph_style_id(p_el), "w:rPr", "w:rtl")
            if found is not None:
                return is_on(found)
        return self._dd_rpr is not None and is_on(self._dd_rpr.find(qn("w:rtl")))

    def outline_level(self, p_el: etree._Element) -> int | None:
        """Heading level 1-9 of a paragraph (from ``w:outlineLvl`` on the
        paragraph or its style chain), or ``None`` for body text."""
        own = p_el.find("%s/%s" % (qn("w:pPr"), qn("w:outlineLvl")))
        if own is None:
            own = self._from_chain(self.paragraph_style_id(p_el), "w:pPr", "w:outlineLvl")
        if own is None:
            return None
        try:
            value = int(own.get(qn("w:val")))
        except (TypeError, ValueError):
            return None
        return value + 1 if 0 <= value <= 8 else None

    def default_cs_font(self) -> str | None:
        """The complex-script font a run falls back to (default paragraph
        style chain, else document defaults); ``None`` if only a theme font."""
        found = self._from_chain(self._default_para, "w:rPr", "w:rFonts")
        for rf in (found, self._dd_rpr.find(qn("w:rFonts")) if self._dd_rpr is not None else None):
            if rf is not None and rf.get(qn("w:cs")):
                return rf.get(qn("w:cs"))
        return None


def is_on_attr(value: str | None) -> bool:
    return value is not None and value.lower() not in _OFF
