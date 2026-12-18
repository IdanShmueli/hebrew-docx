"""Tests that lay documents out with LibreOffice. Skipped when it (or pypdf)
is not installed."""
import pytest

from hebrew_docx import RtlDocument, bake_toc, check_docx, find_soffice, render_pdf
from hebrew_docx.cli import main as cli_main

from .conftest import NS, read_part, w

pypdf = pytest.importorskip("pypdf")
pytestmark = pytest.mark.skipif(find_soffice() is None, reason="LibreOffice (soffice) not installed")

CHAPTERS = ["פרק ראשון: מבוא", "פרק שני: Background", "פרק שלישי: סיכום"]


def _book(path, bake=True):
    doc = RtlDocument()
    doc.title("ספר לדוגמה")
    doc.toc(levels="1-2")
    doc.page_numbers()
    for i, name in enumerate(CHAPTERS):
        doc.heading(name, page_break=i > 0)
        doc.paragraph("טקסט הפרק עם הערה[[fn:הערת שוליים בפרק %d.]]" % (i + 1))
        if i == 0:
            doc.heading("סעיף משנה", level=2)
            doc.paragraph("עוד טקסט.")
        if i == 1:
            doc.table(["שם", "Value"], [["שורה %d" % n, str(n)] for n in range(5)])
    return doc.save(path, bake=bake)


def _entries(path):
    body = read_part(path, "word/document.xml")
    out = []
    for p in body.iter(w("p")):
        style = p.find("w:pPr/w:pStyle", NS)
        if style is None or not style.get(w("val")).startswith("TOC"):
            continue
        link = p.find("w:hyperlink", NS)
        runs = link.findall("w:r", NS)
        sep = next(i for i, r in enumerate(runs)
                   if r.find("w:fldChar", NS) is not None
                   and r.find("w:fldChar", NS).get(w("fldCharType")) == "separate")
        page = runs[sep + 1].find("w:t", NS).text
        text = "".join(t.text for r in runs[:sep] for t in r.findall("w:t", NS)).strip()
        out.append((style.get(w("val")), text, link.get(w("anchor")), page))
    return body, out


def test_bake_fills_toc_with_page_numbers(tmp_path):
    out = tmp_path / "book.docx"
    pages = _book(out)
    assert pages == 4
    body, entries = _entries(out)
    assert [(s, t, p) for s, t, _, p in entries] == [
        ("TOC1", CHAPTERS[0], "2"),
        ("TOC2", "סעיף משנה", "2"),
        ("TOC1", CHAPTERS[1], "3"),
        ("TOC1", CHAPTERS[2], "4"),
    ]
    bookmarks = {b.get(w("name")) for b in body.iter(w("bookmarkStart"))}
    assert {anchor for _, _, anchor, _ in entries} <= bookmarks
    settings = read_part(out, "word/settings.xml")
    assert settings.find("w:updateFields", NS).get(w("val")) == "false"
    assert all(f.get(w("dirty")) is None for f in body.iter(w("fldChar")))
    report = check_docx(out, strict=True)
    assert report.ok and "toc-empty" not in report.codes(), str(report)


def test_toc_entry_text_is_split_by_direction(tmp_path):
    out = tmp_path / "book.docx"
    _book(out)
    body = read_part(out, "word/document.xml")
    link = next(p for p in body.iter(w("hyperlink")) if "Background" in "".join(p.itertext()))
    latin = [r for r in link.findall("w:r", NS) if "Background" in "".join(r.itertext())][0]
    assert latin.find("w:rPr/w:rtl", NS).get(w("val")) == "0"


def test_baking_twice_does_not_duplicate_entries(tmp_path):
    out = tmp_path / "book.docx"
    _book(out)
    _, first = _entries(out)
    assert bake_toc(out) == 4
    _, second = _entries(out)
    assert second == first


def test_bake_an_unbaked_file_later(tmp_path):
    out = tmp_path / "book.docx"
    assert _book(out, bake=False) is None
    _, entries = _entries(out)
    assert entries == []
    assert bake_toc(out) == 4
    _, entries = _entries(out)
    assert [p for *_, p in entries] == ["2", "2", "3", "4"]


def test_render_pdf_lays_out_footnotes(tmp_path):
    doc = RtlDocument()
    doc.paragraph("טקסט[[fn:Footnote marker text.]]")
    src = tmp_path / "notes.docx"
    doc.save(src)
    pdf = render_pdf(src, tmp_path)
    reader = pypdf.PdfReader(str(pdf))
    assert len(reader.pages) == 1
    assert "Footnote marker text" in reader.pages[0].extract_text()


def test_cli_bake(tmp_path, capsys):
    out = tmp_path / "book.docx"
    _book(out, bake=False)
    assert cli_main(["bake", str(out)]) == 0
    assert "4 pages" in capsys.readouterr().out
