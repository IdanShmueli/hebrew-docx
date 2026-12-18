"""Real Word lists (bullets and 1-2-3 numbering) for right-to-left paragraphs.

Each call to :func:`new_list` returns a fresh ``w:num`` that restarts at 1,
so two numbered lists in one document do not continue each other.
"""
from __future__ import annotations

from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

from ._order import NUMPR_ORDER, PPR_ORDER, get_or_add

_LEVELS = 3
_BULLETS = ("•", "◦", "▪")


def _numbering(doc):
    return doc.part.numbering_part.element


def _abstract_xml(aid: int, kind: str, font: str | None) -> str:
    fonts = ('<w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s" w:cs="%s"/></w:rPr>' % ((font,) * 3)
             if font else "")
    levels = []
    for i in range(_LEVELS):
        if kind == "decimal":
            fmt, text = "decimal", "%%%d." % (i + 1)
        else:
            fmt, text = "bullet", _BULLETS[i]
        # In a bidi paragraph Word reads w:left / lvlJc "left" as the start
        # side (the visual right), so these are the usual Word list values.
        levels.append(
            '<w:lvl w:ilvl="%d"><w:start w:val="1"/><w:numFmt w:val="%s"/>'
            '<w:lvlText w:val="%s"/><w:lvlJc w:val="left"/>'
            '<w:pPr><w:ind w:left="%d" w:hanging="360"/></w:pPr>%s</w:lvl>'
            % (i, fmt, text, 720 + i * 360, fonts))
    return ('<w:abstractNum %s w:abstractNumId="%d"><w:multiLevelType w:val="hybridMultilevel"/>'
            '%s</w:abstractNum>' % (nsdecls("w"), aid, "".join(levels)))


def _ensure_abstract(doc, kind: str, font: str | None) -> int:
    numbering = _numbering(doc)
    cache = getattr(doc, "_hebrew_docx_abstract", None)
    if cache is None:
        cache = {}
        doc._hebrew_docx_abstract = cache
    if kind in cache:
        return cache[kind]
    ids = [int(a.get(qn("w:abstractNumId"))) for a in numbering.findall(qn("w:abstractNum"))]
    aid = max([0] + ids) + 1
    el = parse_xml(_abstract_xml(aid, kind, font))
    # schema order: numPicBullet*, abstractNum*, num*, numIdMacAtCleanup?
    anchor = next((c for c in numbering if c.tag in (qn("w:num"), qn("w:numIdMacAtCleanup"))), None)
    if anchor is None:
        numbering.append(el)
    else:
        anchor.addprevious(el)
    cache[kind] = aid
    return aid


def new_list(doc, kind: str = "bullet", *, font: str | None = None) -> int:
    """Create a list that starts at 1 and return its ``numId``.

    ``kind`` is ``"bullet"`` or ``"decimal"``. Pass the id to
    :func:`set_list_item` for every paragraph of the list.
    """
    if kind not in ("bullet", "decimal"):
        raise ValueError("kind must be 'bullet' or 'decimal'")
    aid = _ensure_abstract(doc, kind, font)
    numbering = _numbering(doc)
    ids = [int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))]
    nid = max([0] + ids) + 1
    el = parse_xml(
        '<w:num %s w:numId="%d"><w:abstractNumId w:val="%d"/>'
        '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>'
        % (nsdecls("w"), nid, aid))
    tail = numbering.find(qn("w:numIdMacAtCleanup"))
    if tail is None:
        numbering.append(el)
    else:
        tail.addprevious(el)
    return nid


def set_list_item(paragraph, num_id: int, level: int = 0) -> None:
    """Make ``paragraph`` an item of list ``num_id`` at ``level`` (0-2)."""
    if not 0 <= level < _LEVELS:
        raise ValueError("level must be 0..%d" % (_LEVELS - 1))
    ppr = paragraph._p.get_or_add_pPr()
    numpr = get_or_add(ppr, "w:numPr", PPR_ORDER)
    get_or_add(numpr, "w:ilvl", NUMPR_ORDER).set(qn("w:val"), str(level))
    get_or_add(numpr, "w:numId", NUMPR_ORDER).set(qn("w:val"), str(num_id))
