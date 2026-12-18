import pytest

from hebrew_docx import ACADEMIC, DEFAULT, Preset, RtlDocument, check_docx
from hebrew_docx._order import out_of_order

from .conftest import NS, read_part, run_texts, w


@pytest.fixture
def academic_docx(tmp_path):
    doc = RtlDocument(ACADEMIC, title="מסמך לדוגמה")
    doc.title("כותרת המסמך")
    doc.toc()
    doc.page_numbers()
    doc.heading("מבוא")
    doc.paragraph("פסקה עם **הדגשה**, *הטיה* והערה[[fn:מקור לדוגמה, **עמ' 3**.]] בסופה.")
    doc.heading("פרק משנה", level=2)
    doc.bullet("פריט ראשון")
    doc.bullet("פריט משנה", level=1)
    doc.numbered("שלב 1")
    doc.numbered("שלב 2")
    doc.numbered("שוב מ-1", restart=True)
    doc.quote("ציטוט מוזח משני הצדדים.")
    doc.table(["עמודה א", "עמודה ב"], [["תא 1", "Cell 2"], ["תא 3"]], widths_cm=[4, 12])
    out = tmp_path / "academic.docx"
    assert doc.save(out) is None
    return out


def test_preset_page_and_normal_style(academic_docx):
    styles = read_part(academic_docx, "word/styles.xml")
    dd = styles.find("w:docDefaults/w:rPrDefault/w:rPr", NS)
    assert dd.find("w:rFonts", NS).get(w("cs")) == "David"
    assert dd.find("w:szCs", NS).get(w("val")) == "24"
    normal = styles.find("w:style[@w:styleId='Normal']", NS)
    sp = normal.find("w:pPr/w:spacing", NS)
    assert sp.get(w("line")) == "360"               # 1.5 lines
    assert normal.find("w:pPr/w:jc", NS).get(w("val")) == "both"
    sect = read_part(academic_docx, "word/document.xml").find(".//w:sectPr", NS)
    assert sect.find("w:pgSz", NS).get(w("w")) == "11906"      # A4
    assert sect.find("w:pgMar", NS).get(w("top")) == "1417"   # 2.5 cm
    assert sect.find("w:bidi", NS) is not None


def test_headings_have_outline_levels(academic_docx):
    styles = read_part(academic_docx, "word/styles.xml")
    for level in (1, 2, 3):
        st = styles.find("w:style[@w:styleId='Heading%d']" % level, NS)
        assert st.find("w:pPr/w:outlineLvl", NS).get(w("val")) == str(level - 1)
        assert st.find("w:pPr/w:bidi", NS) is not None
        color = st.find("w:rPr/w:color", NS)
        assert color.get(w("themeColor")) is None
    assert out_of_order(styles) == []


def test_markup_bold_italic_and_footnote(academic_docx):
    body = read_part(academic_docx, "word/document.xml")
    para = next(p for p in body.iter(w("p")) if "פסקה עם" in "".join(p.itertext()))
    runs = [r for r in para.iter(w("r")) if r.find("w:t", NS) is not None]
    bold = [r for r in runs if r.find("w:rPr/w:bCs", NS) is not None]
    italic = [r for r in runs if r.find("w:rPr/w:iCs", NS) is not None]
    assert ["".join(r.itertext()) for r in bold] == ["הדגשה"]
    assert ["".join(r.itertext()) for r in italic] == ["הטיה"]
    assert para.find(".//w:footnoteReference", NS) is not None
    assert "**" not in "".join(para.itertext())
    notes = read_part(academic_docx, "word/footnotes.xml")
    note = notes.find("w:footnote[@w:id='1']/w:p", NS)
    note_bold = [r for r in note.iter(w("r")) if r.find("w:rPr/w:bCs", NS) is not None]
    assert ["".join(r.itertext()) for r in note_bold] == ["עמ' 3"]


def test_lists_restart(academic_docx):
    body = read_part(academic_docx, "word/document.xml")
    num_ids = [p.find("w:pPr/w:numPr/w:numId", NS).get(w("val")) for p in body.iter(w("p"))
               if p.find("w:pPr/w:numPr", NS) is not None]
    assert len(num_ids) == 5
    bullets, first, restarted = num_ids[0], num_ids[2], num_ids[4]
    assert num_ids[1] == bullets and num_ids[3] == first and restarted != first
    numbering = read_part(academic_docx, "word/numbering.xml")
    nums = {n.get(w("numId")) for n in numbering.findall("w:num", NS)}
    assert {bullets, first, restarted} <= nums


def test_table_reads_right_to_left(academic_docx):
    tbl = read_part(academic_docx, "word/document.xml").find(".//w:tbl", NS)
    assert tbl.find("w:tblPr/w:bidiVisual", NS) is not None
    rows = tbl.findall("w:tr", NS)
    assert rows[0].find("w:trPr/w:tblHeader", NS) is not None
    assert all(r.find("w:trPr/w:cantSplit", NS) is not None for r in rows)
    grid = [c.get(w("w")) for c in tbl.findall("w:tblGrid/w:gridCol", NS)]
    assert grid == ["2268", "6803"]                  # 4 cm, 12 cm: grid matches the cells
    cell = rows[1].findall("w:tc", NS)[1]
    assert run_texts(cell) == [("Cell 2", "0")]
    assert out_of_order(tbl) == []


def test_quote_is_indented_on_both_sides(academic_docx):
    body = read_part(academic_docx, "word/document.xml")
    para = next(p for p in body.iter(w("p")) if "ציטוט" in "".join(p.itertext()))
    ind = para.find("w:pPr/w:ind", NS)
    assert ind.get(w("left")) == ind.get(w("right")) == "567"


def test_whole_document_passes_the_checker(academic_docx):
    report = check_docx(academic_docx, strict=True)
    assert report.ok, str(report)
    assert report.codes() <= {"toc-empty"}


def test_metadata_is_neutral(academic_docx):
    core = read_part(academic_docx, "docProps/core.xml")
    text = "".join(core.itertext())
    assert "python-docx" not in text
    assert "מסמך לדוגמה" in text


def test_presets_validate():
    assert DEFAULT.font == "Arial" and ACADEMIC.line_spacing == 1.5
    with pytest.raises(ValueError):
        Preset(align="right")
    with pytest.raises(ValueError):
        Preset(page="B5")


def test_markup_can_be_turned_off(tmp_path):
    doc = RtlDocument()
    doc.paragraph("2 * 3 * 4 ו-**כוכביות**", markup=False)
    doc.paragraph("2 * 3 * 4 נשאר כמו שהוא")
    out = tmp_path / "plain.docx"
    doc.save(out)
    text = "".join(read_part(out, "word/document.xml").itertext())
    assert "**כוכביות**" in text and "2 * 3 * 4 נשאר" in text


def test_heading_level_out_of_range():
    with pytest.raises(ValueError):
        RtlDocument().heading("x", level=9)
