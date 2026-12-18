"""Build a sample Hebrew document: headings, mixed Hebrew/English text,
footnotes, a list, a table, page numbers and a table of contents.

    python examples/build_sample.py [out.docx]

If LibreOffice is installed (and pypdf), the table of contents is filled with
page numbers; otherwise Word fills it when the file is opened.
"""
import sys
from pathlib import Path

from hebrew_docx import ACADEMIC, RtlDocument, check_docx, find_soffice


def build(path: Path) -> None:
    doc = RtlDocument(ACADEMIC, title="מסמך לדוגמה")
    doc.title("מסמך לדוגמה: כתיבה מימין לשמאל")
    doc.paragraph("טיוטה לצורך הדגמה בלבד", align="center", italic=True)
    doc.toc(levels="1-2")
    doc.page_numbers("עמוד {PAGE} מתוך {NUMPAGES}")

    doc.heading("מבוא")
    doc.paragraph(
        "מסמך זה נבנה בקוד. כל משפט בו מעורבב: עברית, English words, מספרים כמו 2026 "
        "וסוגריים (כמו אלה). לפי Section 4(a) של התקן, כל ריצת טקסט מקבלת כיוון משלה."
        "[[fn:הערת שוליים אמיתית של Word, עם קו מפריד שמתחיל מימין.]]")
    doc.paragraph("פסקה שנייה עם **הדגשה**, *הטיה* והערה נוספת.[[fn:ראו גם RFC 3986, סעיף 2.1.]]")

    doc.heading("רשימות וטבלה", level=1, page_break=True)
    doc.heading("רשימה ממוספרת", level=2)
    doc.numbered("שלב ראשון: לכתוב את הטקסט.")
    doc.numbered("שלב שני: לשמור את הקובץ.")
    doc.numbered("שלב שלישי: לבדוק אותו עם hebrew-docx check.")
    doc.heading("טבלה", level=2)
    doc.table(["נושא", "Value", "הערה"],
              [["גודל גופן", "12 pt", "גוף הטקסט"],
               ["ריווח שורות", "1.5", "כמקובל בעבודות"],
               ["שוליים", "2.5 cm", "מכל הצדדים"]],
              widths_cm=[5, 3, 8])

    doc.heading("ציטוט", level=1, page_break=True)
    doc.quote("קטע מצוטט מוזח משני הצדדים, ברווח שורה בודד, כדי להבדיל אותו מגוף הטקסט.")
    doc.paragraph("סוף המסמך.")

    pages = doc.save(path, bake=find_soffice() is not None)
    print("wrote %s%s" % (path, " (%d pages, TOC filled)" % pages if pages else ""))
    print(check_docx(path))


if __name__ == "__main__":
    build(Path(sys.argv[1] if len(sys.argv) > 1 else "sample.docx"))
