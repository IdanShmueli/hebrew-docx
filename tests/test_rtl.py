import pytest
from docx import Document
from docx.oxml import OxmlElement
from lxml import etree

from hebrew_docx import (
    add_rtl_text,
    fix_element_order,
    format_paragraph,
    get_or_add,
    insert_in_order,
    set_document_rtl,
    set_section_rtl,
    set_table_rtl,
    stamp_direction,
)
from hebrew_docx._order import PPR_ORDER, RPR_ORDER, out_of_order

from .conftest import NS, read_part, run_texts, w


def _tags(el):
    return [etree.QName(c).localname for c in el]


def test_insert_in_order_puts_children_in_schema_slots():
    ppr = OxmlElement("w:pPr")
    for tag in ("w:jc", "w:spacing", "w:bidi", "w:keepNext", "w:pStyle"):
        insert_in_order(ppr, OxmlElement(tag), PPR_ORDER)
    assert _tags(ppr) == ["pStyle", "keepNext", "bidi", "spacing", "jc"]


def test_get_or_add_is_idempotent_and_ordered():
    rpr = OxmlElement("w:rPr")
    get_or_add(rpr, "w:rtl", RPR_ORDER)
    get_or_add(rpr, "w:szCs", RPR_ORDER)
    get_or_add(rpr, "w:b", RPR_ORDER)
    first = get_or_add(rpr, "w:rtl", RPR_ORDER)
    assert first is get_or_add(rpr, "w:rtl", RPR_ORDER)
    assert _tags(rpr) == ["b", "szCs", "rtl"]


def test_fix_element_order_sorts_hand_written_xml():
    ppr = OxmlElement("w:pPr")
    for tag in ("w:jc", "w:bidi", "w:pStyle"):
        ppr.append(OxmlElement(tag))
    root = OxmlElement("w:p")
    root.append(ppr)
    assert out_of_order(root) == ["pPr"]
    assert fix_element_order([root]) == 1
    assert _tags(ppr) == ["pStyle", "bidi", "jc"]
    assert out_of_order(root) == []


def test_add_rtl_text_splits_runs_by_direction(tmp_path):
    doc = Document()
    p = doc.add_paragraph()
    format_paragraph(p, align="both")
    add_rtl_text(p, "לפי the Supreme Court (2020) נקבע", bold=True, size=12, font="Arial")
    out = tmp_path / "runs.docx"
    doc.save(out)
    body = read_part(out, "word/document.xml")
    para = body.find(".//w:body/w:p", NS)
    assert para.find("w:pPr/w:bidi", NS) is not None
    assert para.find("w:pPr/w:jc", NS).get(w("val")) == "both"
    assert run_texts(para) == [("לפי ", "1"), ("the Supreme Court (2020)", "0"), (" נקבע", "1")]
    rpr = para.find("w:r/w:rPr", NS)
    # bold and size are written for Latin and for complex script (Hebrew uses bCs / szCs)
    assert _tags(rpr) == ["rFonts", "b", "bCs", "sz", "szCs", "rtl"]
    assert rpr.find("w:szCs", NS).get(w("val")) == "24"
    assert rpr.find("w:rFonts", NS).get(w("cs")) == "Arial"


def test_left_and_right_alignment_are_refused():
    p = Document().add_paragraph()
    for bad in ("left", "right"):
        with pytest.raises(ValueError, match="start"):
            format_paragraph(p, align=bad)


def test_format_paragraph_units():
    p = Document().add_paragraph()
    format_paragraph(p, before=6, after=3, line_spacing=1.5, first_line_indent=1.0,
                     keep_next=True, page_break_before=True)
    ppr = p._p.pPr
    assert _tags(ppr) == ["keepNext", "pageBreakBefore", "bidi", "spacing", "ind"]
    sp = ppr.find("w:spacing", NS)
    assert (sp.get(w("before")), sp.get(w("after")), sp.get(w("line"))) == ("120", "60", "360")
    assert ppr.find("w:ind", NS).get(w("firstLine")) == "567"


def test_ltr_paragraph_in_rtl_document():
    p = Document().add_paragraph()
    format_paragraph(p, rtl=False)
    assert p._p.pPr.find("w:bidi", NS).get(w("val")) == "0"


def test_set_document_rtl_writes_defaults(tmp_path):
    doc = Document()
    set_document_rtl(doc, font="David", size=12)
    out = tmp_path / "defaults.docx"
    doc.save(out)
    styles = read_part(out, "word/styles.xml")
    rpr = styles.find("w:docDefaults/w:rPrDefault/w:rPr", NS)
    fonts = rpr.find("w:rFonts", NS)
    assert fonts.get(w("cs")) == "David" and fonts.get(w("ascii")) == "David"
    assert fonts.get(w("cstheme")) is None          # theme reference removed
    assert rpr.find("w:rtl", NS) is not None
    assert rpr.find("w:lang", NS).get(w("bidi")) == "he-IL"   # template said ar-SA
    assert rpr.find("w:szCs", NS).get(w("val")) == "24"
    assert styles.find("w:docDefaults/w:pPrDefault/w:pPr/w:bidi", NS) is not None
    normal = styles.find("w:style[@w:styleId='Normal']", NS)
    assert normal.find("w:pPr/w:bidi", NS) is not None
    sect = read_part(out, "word/document.xml").find(".//w:sectPr", NS)
    assert sect.find("w:bidi", NS) is not None
    assert out_of_order(sect) == []


def test_set_table_rtl(tmp_path):
    doc = Document()
    table = doc.add_table(rows=2, cols=3)
    table.cell(0, 0).text = "ראשון"
    set_table_rtl(table)
    out = tmp_path / "table.docx"
    doc.save(out)
    tbl = read_part(out, "word/document.xml").find(".//w:tbl", NS)
    assert tbl.find("w:tblPr/w:bidiVisual", NS) is not None
    assert all(p.find("w:pPr/w:bidi", NS) is not None for p in tbl.iter(w("p")))
    assert out_of_order(tbl) == []


def test_section_rtl_is_ordered_before_docgrid():
    doc = Document()
    set_section_rtl(doc.sections[0])
    tags = _tags(doc.sections[0]._sectPr)
    assert tags.index("bidi") < tags.index("docGrid")


def test_stamp_direction_makes_direction_explicit(tmp_path):
    doc = Document()
    set_document_rtl(doc)
    p = doc.add_paragraph()
    p.add_run("שלום")          # inherits w:rtl only
    p.add_run("hello")
    p.add_run(" 12 ")
    runs, marks = stamp_direction(doc)
    assert (runs, marks) == (3, 1)
    out = tmp_path / "stamp.docx"
    doc.save(out)
    para = read_part(out, "word/document.xml").find(".//w:body/w:p", NS)
    assert run_texts(para) == [("שלום", "1"), ("hello", "0"), (" 12 ", "1")]
    assert para.find("w:pPr/w:rPr/w:rtl", NS) is not None
