from docx import Document
from lxml import etree

from hebrew_docx import (
    add_footnote,
    add_rtl_text,
    ensure_footnotes_part,
    footnote_ids,
    format_paragraph,
    set_document_rtl,
)
from hebrew_docx._order import out_of_order

from .conftest import NS, R, part_names, read_part, run_texts, w

FOOTNOTE_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"


def _doc_with_notes(tmp_path):
    doc = Document()
    set_document_rtl(doc)
    ensure_footnotes_part(doc, font="David", size=10)
    p = doc.add_paragraph()
    format_paragraph(p)
    add_rtl_text(p, "המשפט הראשון")
    add_footnote(p, "ראו Section 4(a) של החוק, עמ' 12.")
    add_rtl_text(p, " והמשפט השני")
    note = add_footnote(p, "הערה שנייה")
    add_rtl_text(note, " עם המשך", bold=True)
    out = tmp_path / "notes.docx"
    doc.save(out)
    return out


def test_footnotes_part_is_created_and_registered(tmp_path):
    out = _doc_with_notes(tmp_path)
    assert "word/footnotes.xml" in part_names(out)
    types = read_part(out, "[Content_Types].xml")
    assert any(o.get("PartName") == "/word/footnotes.xml" and o.get("ContentType") == FOOTNOTE_CT
               for o in types)
    rels = read_part(out, "word/_rels/document.xml.rels")
    assert any(r.get("Type") == R + "/footnotes" and r.get("Target") == "footnotes.xml" for r in rels)
    settings = read_part(out, "word/settings.xml")
    names = [etree.QName(c).localname for c in settings]
    assert "footnotePr" in names
    # schema order: footnotePr sits before compat
    assert names.index("footnotePr") < names.index("compat")


def test_references_match_footnotes(tmp_path):
    out = _doc_with_notes(tmp_path)
    body = read_part(out, "word/document.xml")
    refs = [r.get(w("id")) for r in body.iter(w("footnoteReference"))]
    notes = read_part(out, "word/footnotes.xml")
    ids = [f.get(w("id")) for f in notes.findall("w:footnote", NS)]
    assert refs == ["1", "2"]
    assert ids == ["-1", "0", "1", "2"]
    ref_run = next(body.iter(w("footnoteReference"))).getparent()
    assert ref_run.find("w:rPr/w:rStyle", NS).get(w("val")) == "FootnoteReference"
    assert ref_run.find("w:rPr/w:rtl", NS) is not None


def test_footnote_text_is_rtl_and_split(tmp_path):
    out = _doc_with_notes(tmp_path)
    notes = read_part(out, "word/footnotes.xml")
    first = notes.find("w:footnote[@w:id='1']", NS)
    p = first.find("w:p", NS)
    assert p.find("w:pPr/w:pStyle", NS).get(w("val")) == "FootnoteText"
    assert p.find("w:pPr/w:bidi", NS) is not None
    assert p.find("w:r/w:footnoteRef", NS) is not None
    assert run_texts(p) == [(" ראו ", "1"), ("Section 4(a)", "0"), (" של החוק, עמ' 12.", "1")]
    second = notes.find("w:footnote[@w:id='2']/w:p", NS)
    assert run_texts(second)[-1] == (" עם המשך", "1")
    assert out_of_order(notes) == []


def test_separators_and_section_are_rtl(tmp_path):
    out = _doc_with_notes(tmp_path)
    notes = read_part(out, "word/footnotes.xml")
    for kind in ("separator", "continuationSeparator"):
        sep = notes.find("w:footnote[@w:type='%s']" % kind, NS)
        assert sep.find("w:p/w:pPr/w:bidi", NS) is not None
        assert sep.find("w:p/w:r/w:%s" % kind, NS) is not None
    sect = read_part(out, "word/document.xml").find(".//w:sectPr", NS)
    assert sect.find("w:bidi", NS) is not None


def test_footnote_styles(tmp_path):
    out = _doc_with_notes(tmp_path)
    styles = read_part(out, "word/styles.xml")
    text = styles.find("w:style[@w:styleId='FootnoteText']", NS)
    assert text.find("w:pPr/w:bidi", NS) is not None
    assert text.find("w:rPr/w:szCs", NS).get(w("val")) == "20"
    assert text.find("w:rPr/w:rFonts", NS).get(w("cs")) == "David"
    ref = styles.find("w:style[@w:styleId='FootnoteReference']", NS)
    assert ref.find("w:rPr/w:vertAlign", NS).get(w("val")) == "superscript"


def test_reopened_document_continues_numbering(tmp_path):
    out = _doc_with_notes(tmp_path)
    doc = Document(str(out))
    assert footnote_ids(doc) == [1, 2]
    add_footnote(doc.add_paragraph(), "שלישית")
    again = tmp_path / "again.docx"
    doc.save(again)
    notes = read_part(again, "word/footnotes.xml")
    assert [f.get(w("id")) for f in notes.findall("w:footnote", NS)] == ["-1", "0", "1", "2", "3"]
    settings = read_part(again, "word/settings.xml")
    assert len(settings.findall("w:footnotePr", NS)) == 1


def test_add_footnote_creates_part_on_first_use(tmp_path):
    doc = Document()
    add_footnote(doc.add_paragraph("x"), "y")
    out = tmp_path / "lazy.docx"
    doc.save(out)
    assert "word/footnotes.xml" in part_names(out)
