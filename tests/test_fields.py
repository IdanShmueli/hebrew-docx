from docx import Document

from hebrew_docx import add_page_numbers, add_toc, set_document_rtl

from .conftest import NS, read_part, run_texts, w


def _footer(out):
    rels = read_part(out, "word/_rels/document.xml.rels")
    target = next(r.get("Target") for r in rels if r.get("Type").endswith("/footer"))
    return read_part(out, "word/" + target)


def test_page_number_template(tmp_path):
    doc = Document()
    set_document_rtl(doc)
    add_page_numbers(doc, "עמוד {PAGE} מתוך {NUMPAGES}", size=9)
    out = tmp_path / "pages.docx"
    doc.save(out)
    footer = _footer(out)
    p = footer.find("w:p", NS)
    assert p.find("w:pPr/w:bidi", NS) is not None
    assert p.find("w:pPr/w:jc", NS).get(w("val")) == "center"
    instr = [t.text.strip() for t in footer.iter(w("instrText"))]
    assert instr == ["PAGE", "NUMPAGES"]
    kinds = [f.get(w("fldCharType")) for f in footer.iter(w("fldChar"))]
    assert kinds == ["begin", "separate", "end"] * 2
    texts = run_texts(p)
    assert texts[0] == ("עמוד ", "1")
    assert (" מתוך ", "1") in texts


def test_page_numbers_skip_first_page(tmp_path):
    doc = Document()
    add_page_numbers(doc, "{PAGE}", where="header", skip_first_page=True)
    out = tmp_path / "skip.docx"
    doc.save(out)
    sect = read_part(out, "word/document.xml").find(".//w:sectPr", NS)
    assert sect.find("w:titlePg", NS) is not None


def test_toc_field_and_rtl_styles(tmp_path):
    doc = Document()
    set_document_rtl(doc)
    add_toc(doc, levels="1-2", title="תוכן עניינים", font="Arial")
    out = tmp_path / "toc.docx"
    doc.save(out)
    body = read_part(out, "word/document.xml")
    instr = [t.text for t in body.iter(w("instrText"))]
    assert instr == [' TOC \\o "1-2" \\h \\z \\u ']
    begin = next(f for f in body.iter(w("fldChar")) if f.get(w("fldCharType")) == "begin")
    assert begin.get(w("dirty")) == "true"
    title = body.find("w:body/w:p", NS)
    assert title.find("w:pPr/w:pStyle", NS) is None          # not a heading: not listed in itself
    assert run_texts(title) == [("תוכן עניינים", "1")]
    settings = read_part(out, "word/settings.xml")
    assert settings.find("w:updateFields", NS).get(w("val")) == "true"
    styles = read_part(out, "word/styles.xml")
    for n in (1, 2):
        st = styles.find("w:style[@w:styleId='TOC%d']" % n, NS)
        assert st.find("w:pPr/w:bidi", NS) is not None
        assert st.find("w:rPr/w:rtl", NS) is not None
        assert st.find("w:rPr/w:rFonts", NS).get(w("cs")) == "Arial"
    assert styles.find("w:style[@w:styleId='TOC3']", NS) is None


def test_toc_levels_are_validated():
    import pytest
    with pytest.raises(ValueError):
        add_toc(Document(), levels="all")
