from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from hebrew_docx import RtlDocument, check_docx
from hebrew_docx.cli import main as cli_main


def _save(doc, tmp_path, name="x.docx"):
    out = tmp_path / name
    doc.save(out)
    return out


def test_plain_python_docx_hebrew_fails(tmp_path):
    doc = Document()
    doc.add_paragraph("שלום (עולם).")
    table = doc.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "תא"
    report = check_docx(_save(doc, tmp_path))
    assert not report.ok
    assert {"paragraph-ltr", "run-ltr", "table-ltr"} <= report.codes()


def test_builder_output_passes(tmp_path):
    doc = RtlDocument()
    doc.heading("כותרת")
    doc.paragraph("טקסט עם English words ומספר 12.")
    report = check_docx(_save(doc, tmp_path), strict=True)
    assert report.ok, str(report)
    assert report.issues == []


def test_latin_inside_rtl_run_is_flagged(tmp_path):
    doc = RtlDocument()
    para = doc.paragraph("")
    run = para.add_run("שלום hello")
    run._r.get_or_add_rPr().append(OxmlElement("w:rtl"))
    report = check_docx(_save(doc, tmp_path, "latin.docx"))
    assert "latin-in-rtl-run" in report.codes()


def test_inherited_rtl_is_a_warning_or_strict_error(tmp_path):
    doc = RtlDocument()
    doc.paragraph("").add_run("שלום")      # a raw python-docx run: w:rtl only inherited
    out = tmp_path / "inherit.docx"
    doc.save(out, stamp=False)
    lenient, strict = check_docx(out), check_docx(out, strict=True)
    assert "implicit-rtl" in lenient.codes() and lenient.ok
    assert "implicit-rtl" in strict.codes() and not strict.ok


def test_schema_order_problem_is_found(tmp_path):
    doc = RtlDocument()
    para = doc.paragraph("שלום")
    ppr = para._p.get_or_add_pPr()
    ppr.append(OxmlElement("w:keepNext"))      # appended after w:bidi: wrong slot
    out = tmp_path / "order.docx"
    doc.document.save(out)                      # bypass save(), which repairs the order
    assert "schema-order" in check_docx(out).codes()


def test_dangling_footnote_reference(tmp_path):
    doc = RtlDocument()
    para = doc.paragraph("שלום")
    run = para.add_run()
    ref = OxmlElement("w:footnoteReference")
    ref.set(qn("w:id"), "7")
    run._r.append(ref)
    report = check_docx(_save(doc, tmp_path, "dangling.docx"))
    assert "footnote-missing" in report.codes()


def test_cli_exit_codes(tmp_path, capsys):
    good = RtlDocument()
    good.paragraph("טוב")
    good_path = tmp_path / "good.docx"
    good.save(good_path)
    bad = Document()
    bad.add_paragraph("רע")
    bad_path = _save(bad, tmp_path, "bad.docx")
    assert cli_main(["check", str(good_path)]) == 0
    assert cli_main(["check", str(good_path), str(bad_path)]) == 1
    out = capsys.readouterr().out
    assert "good.docx: OK" in out and "bad.docx: FAIL" in out
