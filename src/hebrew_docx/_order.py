"""Schema-ordered insertion of OOXML property elements.

WordprocessingML property containers (``w:pPr``, ``w:rPr``, ``w:tblPr`` ...) are
``xsd:sequence`` types: their children must appear in a fixed order. python-docx
and hand-written ``append()`` calls easily put a child in the wrong slot, and
Microsoft Word then reports the file as corrupt and offers to "repair" it.
Every property write in this package goes through :func:`get_or_add` /
:func:`insert_in_order` so the child lands in its schema slot.
"""
from __future__ import annotations

from collections.abc import Iterable, Sequence

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def _order(names: str) -> tuple[str, ...]:
    return tuple(qn("w:" + n) for n in names.split())


PPR_ORDER = _order(
    "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr "
    "suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap "
    "overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd "
    "snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc "
    "textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr "
    "sectPr pPrChange"
)
RPR_ORDER = _order(
    "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss "
    "imprint noProof snapToGrid vanish webHidden color spacing w kern position sz "
    "szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang "
    "eastAsianLayout specVanish oMath"
)
TBLPR_ORDER = _order(
    "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize "
    "tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook "
    "tblCaption tblDescription"
)
TCPR_ORDER = _order(
    "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection "
    "tcFitText vAlign hideMark"
)
TRPR_ORDER = _order(
    "cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight "
    "tblHeader tblCellSpacing jc hidden"
)
SECTPR_ORDER = _order(
    "headerReference footerReference footnotePr endnotePr type pgSz pgMar "
    "paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote "
    "titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange"
)
NUMPR_ORDER = _order("ilvl numId numberingChange ins")
PBDR_ORDER = _order("top left bottom right between bar")
STYLE_ORDER = _order(
    "name aliases basedOn next link autoRedefine hidden uiPriority semiHidden "
    "unhideWhenUsed qFormat locked personal personalCompose personalReply rsid "
    "pPr rPr tblPr trPr tcPr tblStylePr"
)
SETTINGS_ORDER = _order(
    "writeProtection view zoom removePersonalInformation removeDateAndTime "
    "doNotDisplayPageBoundaries displayBackgroundShape printPostScriptOverText "
    "printFractionalCharacterWidth printFormsData embedTrueTypeFonts "
    "embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins "
    "alignBordersAndEdges bordersDoNotSurroundHeader bordersDoNotSurroundFooter "
    "gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle "
    "proofState formsDesign attachedTemplate linkStyles stylePaneFormatFilter "
    "stylePaneSortMethod documentType mailMerge revisionView trackRevisions "
    "doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride "
    "styleLockTheme styleLockQFSet defaultTabStop autoHyphenation "
    "consecutiveHyphenLimit hyphenationZone doNotHyphenateCaps showEnvelope "
    "summaryLength clickAndTypeStyle defaultTableStyle evenAndOddHeaders "
    "bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets "
    "drawingGridHorizontalSpacing drawingGridVerticalSpacing "
    "displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery "
    "doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin "
    "drawingGridVerticalOrigin doNotShadeFormData noPunctuationKerning "
    "characterSpacingControl printTwoOnOne strictFirstAndLastChars "
    "noLineBreaksAfter noLineBreaksBefore savePreviewPicture "
    "doNotValidateAgainstSchema saveInvalidXml ignoreMixedContent "
    "alwaysShowPlaceholderText doNotDemarcateInvalidXml saveXmlDataOnly "
    "useXSLTWhenSaving saveThroughXslt showXMLTags alwaysMergeEmptyNamespace "
    "updateFields hdrShapeDefaults footnotePr endnotePr compat docVars rsids "
    "mathPr attachedSchema themeFontLang clrSchemeMapping "
    "doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions "
    "readModeInkLockDown smartTagType schemaLibrary shapeDefaults "
    "doNotEmbedSmartTags decimalSymbol listSeparator"
)

#: container tag -> child order, used by :func:`fix_element_order`
ORDERS: dict[str, tuple[str, ...]] = {
    qn("w:pPr"): PPR_ORDER,
    qn("w:rPr"): RPR_ORDER,
    qn("w:tblPr"): TBLPR_ORDER,
    qn("w:tcPr"): TCPR_ORDER,
    qn("w:trPr"): TRPR_ORDER,
    qn("w:sectPr"): SECTPR_ORDER,
    qn("w:numPr"): NUMPR_ORDER,
    qn("w:pBdr"): PBDR_ORDER,
}


def insert_in_order(parent: etree._Element, el: etree._Element,
                    order: Sequence[str]) -> etree._Element:
    """Insert ``el`` into ``parent`` at its schema position and return it.

    ``order`` is a sequence of Clark-notation tags (see the ``*_ORDER``
    constants). A tag not listed in ``order`` is appended at the end.
    """
    if el.tag not in order:
        parent.append(el)
        return el
    idx = order.index(el.tag)
    for child in parent:
        if child.tag in order and order.index(child.tag) > idx:
            child.addprevious(el)
            return el
    parent.append(el)
    return el


def get_or_add(parent: etree._Element, tag: str, order: Sequence[str]) -> etree._Element:
    """Return the child ``tag`` (prefixed, e.g. ``"w:bidi"``) of ``parent``,
    creating it in its schema slot if it does not exist yet."""
    el = parent.find(qn(tag))
    if el is None:
        el = insert_in_order(parent, OxmlElement(tag), order)
    return el


def remove_children(parent: etree._Element, *tags: str) -> None:
    """Remove every child of ``parent`` with one of the prefixed ``tags``."""
    for tag in tags:
        for el in parent.findall(qn(tag)):
            parent.remove(el)


def _sort_children(el: etree._Element, order: Sequence[str]) -> bool:
    rank = {tag: i for i, tag in enumerate(order)}
    kids = list(el)
    ordered = sorted(kids, key=lambda k: rank.get(k.tag, len(rank)))
    if ordered == kids:
        return False
    for k in kids:
        el.remove(k)
    el.extend(ordered)
    return True


def fix_element_order(roots: Iterable[etree._Element]) -> int:
    """Stable-sort the children of every known property container under
    ``roots`` into schema order. Returns the number of containers changed.

    Use it as a safety net after editing XML by hand. Unknown children keep
    their relative order and move to the end of their container.
    """
    changed = 0
    for root in roots:
        for tag, order in ORDERS.items():
            for el in root.iter(tag):
                changed += _sort_children(el, order)
    return changed


def out_of_order(root: etree._Element) -> list[str]:
    """List the property containers under ``root`` whose known children are
    not in schema order (a cause of Word's "repair" prompt)."""
    bad = []
    for tag, order in ORDERS.items():
        rank = {t: i for i, t in enumerate(order)}
        for el in root.iter(tag):
            seen = [rank[c.tag] for c in el if c.tag in rank]
            if seen != sorted(seen):
                bad.append(etree.QName(el).localname)
    return bad
