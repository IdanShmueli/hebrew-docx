# hebrew-docx

Right-to-left Word (`.docx`) files from Python that open correctly: Hebrew (and Arabic or Persian)
text with English words, numbers and brackets in the right places, real footnotes that read right to
left, a table of contents with page numbers filled in without Microsoft Word, embedded fonts, and a
checker that finds the usual RTL defects.

It is a small layer on top of [python-docx](https://github.com/python-openxml/python-docx): you can
use the high-level `RtlDocument` builder, or call the helpers on any python-docx `Document`.

[עברית למטה](#בעברית)

## The problems it solves

### 1. Punctuation, brackets and numbers land in the wrong place

python-docx writes a paragraph as one run, with no direction:

```xml
<w:p><w:r><w:t>לפי Section 4(a) של החוק (2020).</w:t></w:r></w:p>
```

The paragraph is laid out left to right: it is left-aligned, the full stop ends up on the wrong side,
and the Hebrew and English phrases come out in the wrong order. Marking the paragraph `w:bidi` is not
enough for Word either: how it places punctuation, brackets and digits also depends on each run's
`w:rtl` flag. `hebrew-docx` splits the text into direction runs with a Unicode-bidi approximation
(rules W7, N0, N1/N2 of UAX #9) and marks each one:

```xml
<w:p><w:pPr><w:bidi/></w:pPr>
  <w:r><w:rPr><w:rtl/></w:rPr><w:t>לפי </w:t></w:r>
  <w:r><w:rPr><w:rtl w:val="0"/></w:rPr><w:t>Section 4(a)</w:t></w:r>
  <w:r><w:rPr><w:rtl/></w:rPr><w:t> של החוק (2020).</w:t></w:r>
</w:p>
```

```python
>>> from hebrew_docx import bidi_segments
>>> bidi_segments("לפי Section 4(a) של החוק (2020).")
[(True, 'לפי '), (False, 'Section 4(a)'), (True, ' של החוק (2020).')]
```

Note the bracket pair: `4(a)` keeps both brackets in the English run, `(2020)` keeps them in the
Hebrew run.

### 2. python-docx has no footnotes

`add_footnote()` creates `word/footnotes.xml`, the footnote styles and settings, and real Word
footnotes. The separator paragraphs and the section are marked right to left, so the separator line
starts on the right and the footnote text is laid out right to left.

### 3. The table of contents is empty until Word updates it

A TOC field written from Python stays empty (or shows a placeholder) until someone presses F9 in Word.
`bake_toc()` lays the file out with LibreOffice, reads each heading's page from the PDF bookmarks, and
writes the entries the way Word does (hyperlinked `toc N` paragraphs with `PAGEREF` fields), repeating
until the numbers settle. It also turns off Word's "update fields on open", because a TOC that Word
rebuilds itself can come back left-to-right; the `toc 1..N` styles written here are right-to-left in any
case.

### 4. "Word found unreadable content" / repair prompts

OOXML property elements (`w:pPr`, `w:rPr`, `w:tblPr`, `w:sectPr`, ...) are ordered sequences.
Appending a child in the wrong slot makes Word offer to repair the file. Every write in this package
goes through `get_or_add()` / `insert_in_order()`, and `fix_element_order()` repairs hand-made XML.

### 5. The font is missing on the reader's machine

`embed_fonts()` embeds TrueType fonts as obfuscated `.odttf` parts (ECMA-376 17.8.1), like Word's
"Embed fonts in the file" option. It reads the font's licence bits (OS/2 `fsType`) and refuses fonts
that may not be embedded.

### 6. Is the file right?

`check_docx()` (or `hebrew-docx check file.docx`) resolves direction the way Word does (direct
formatting, style chain, document defaults) and reports RTL text in LTR paragraphs or runs, tables
without `w:bidiVisual`, empty or page-less TOCs, dangling footnote references, and property elements
out of schema order.

## Install

```bash
pip install "hebrew-docx @ git+https://github.com/IdanShmueli/hebrew-docx"         # python-docx + lxml
pip install "hebrew-docx[bake] @ git+https://github.com/IdanShmueli/hebrew-docx"    # + pypdf, for bake_toc()
```

The package is not on PyPI yet; a PyPI release is planned. Until then, install it from GitHub as above.

Filling the TOC without Word also needs [LibreOffice](https://www.libreoffice.org/) 7.4 or newer
(the version that accepts PDF export options on the command line; the tests ran with 26.8), with
`soffice` on `PATH` or `$SOFFICE` set. Everything else works without it.

## Quick start

```python
from hebrew_docx import ACADEMIC, RtlDocument

doc = RtlDocument(ACADEMIC, title="עבודה לדוגמה")       # David 12 pt, 1.5 lines, justified
doc.title("כותרת העבודה")
doc.toc(levels="1-2")
doc.page_numbers("עמוד {PAGE} מתוך {NUMPAGES}")

doc.heading("מבוא")
doc.paragraph("טקסט עם **הדגשה**, *הטיה*, English words ו-(סוגריים)."
              "[[fn:הערת שוליים, עמ' 12.]]")
doc.bullet("פריט ברשימה")
doc.numbered("שלב ראשון")
doc.table(["עמודה", "Column"], [["תא", "cell"]], widths_cm=[6, 10])

doc.save("paper.docx", bake=True)   # bake=True fills the TOC through LibreOffice
```

Inline markup in `paragraph()`, `heading()`, `bullet()`, `table()` cells and footnotes:
`**bold**`, `*italic*` and `[[fn:footnote text]]`. Pass `markup=False` for literal text.

`examples/build_sample.py` builds a complete sample document.

## Using the helpers with plain python-docx

```python
from docx import Document
from hebrew_docx import (add_footnote, add_rtl_text, format_paragraph, set_document_rtl,
                         set_table_rtl, stamp_direction)

doc = Document()
set_document_rtl(doc, font="Arial", size=11)      # defaults, Normal style, sections
p = doc.add_paragraph()
format_paragraph(p, align="both", after=6, line_spacing=1.15)
add_rtl_text(p, "טקסט עם English בתוכו.", bold=False)
add_footnote(p, "הערה עם מספר 3 ו-Section 2.")
stamp_direction(doc)                              # explicit w:rtl on every run
doc.save("plain.docx")
```

## API

| Function / class | What it does |
|---|---|
| `RtlDocument(preset)` | Builder: `title`, `heading`, `paragraph`, `quote`, `bullet`, `numbered`, `table`, `toc`, `page_numbers`, `page_break`, `footnote`, `save(path, bake=False)`; `.document` is the python-docx object |
| `Preset`, `DEFAULT`, `ACADEMIC` | Font, sizes, spacing, alignment, margins, page size. `DEFAULT` = Arial 11; `ACADEMIC` = David 12, 1.5 lines, justified, 2.5 cm margins |
| `bidi_segments(text, base="R")` | Split text into `(is_rtl, chunk)` direction runs |
| `add_rtl_text(paragraph, text, **fmt)` | Append text as direction runs |
| `format_rpr`, `format_run` | Run properties: font (all four slots), size and bold/italic for Latin and complex script, colour, `w:rtl` |
| `format_paragraph(paragraph, ...)` | `w:bidi`, alignment (`start`/`end`/`center`/`both`), spacing, first-line indent, keep-with-next, page break |
| `set_document_rtl(doc, font, size, lang)` | Document defaults, Normal style and sections right to left; complex-script language (`he-IL` by default) |
| `set_table_rtl(table)`, `set_section_rtl(section)` | `w:bidiVisual` + RTL cells; RTL section |
| `stamp_direction(doc)` | Explicit `w:rtl` on every run and RTL paragraph mark, in every story |
| `ensure_footnotes_part(doc, ...)`, `add_footnote(paragraph, text)` | Footnotes part, styles, settings; one footnote (returns its paragraph) |
| `add_page_numbers(doc, "עמוד {PAGE} מתוך {NUMPAGES}")` | Page-number line in the footer or header |
| `add_toc(doc, levels="1-3")`, `install_toc_styles(doc)` | TOC field + RTL `toc N` styles |
| `add_field(paragraph, instruction)` | Any Word field |
| `new_list(doc, kind)`, `set_list_item(paragraph, num_id, level)` | Real Word lists that restart at 1 |
| `bake_toc(path)`, `render_pdf(path, out_dir)`, `find_soffice()` | Fill the TOC with LibreOffice; DOCX to PDF |
| `embed_fonts(path, [FontFace(...)])`, `embedding_allowed(path)` | Embed TrueType fonts; licence check |
| `check_docx(path, strict=False)` | Checker; returns a `Report` (`.ok`, `.issues`, `.codes()`) |
| `get_or_add`, `insert_in_order`, `fix_element_order` | Schema-ordered XML editing |

Units: font sizes and spacing in points, line spacing as a multiple, lengths in centimetres.

### Alignment on right-to-left paragraphs

Only `start`, `end`, `center`, `both` and `distribute` are accepted. On a right-to-left paragraph Word
reads `left`/`right` logically (left = start = the visual right) while other applications may read them
physically, so the same file would align differently. `start` is the right edge in RTL.

## Command line

```bash
hebrew-docx check report.docx [more.docx ...] [--strict]   # exit 1 on errors
hebrew-docx bake report.docx                               # fill the TOC (LibreOffice)
hebrew-docx embed-fonts report.docx --font "Noto Sans Hebrew=NotoSansHebrew-Regular.ttf" \
                                    --font "Noto Sans Hebrew:bold=NotoSansHebrew-Bold.ttf"
```

## Limits

- The bidi splitter approximates the Unicode Bidirectional Algorithm (no explicit embeddings or
  isolates, ASCII bracket pairs only). Text that needs a direction mark (LRM/RLM) still needs one.
- `bake_toc` uses LibreOffice's layout. It paginates close to Word, not identically: in a long document
  a TOC page number can differ by one from what Word would print. Headings are found by outline level
  (Word's `Heading N` styles) in the main body, not inside tables.
- Footnote paragraphs are returned as python-docx `Paragraph` objects for adding runs; pictures and
  hyperlinks inside footnotes are not supported.
- `embed_fonts` embeds whole single TrueType files (`.ttf`), not collections (`.ttc`) or CFF-based
  `.otf`. Embedding is only as legal as the font's licence; open fonts (SIL OFL) are fine.
- The test suite checks the generated XML and LibreOffice's layout; it does not run Microsoft Word.
- Fonts are referenced by name. David and Arial ship with Windows and Office; on other systems use an
  installed font or embed an open one (Noto Sans Hebrew, Assistant, Heebo, Frank Ruhl Libre, David Libre).

## Development

```bash
pip install -e ".[test]"
pytest                     # LibreOffice tests are skipped when soffice is not installed
```

## בעברית

ספרייה קטנה מעל python-docx שמייצרת קובצי Word בעברית שנפתחים נכון:

- **כיוון טקסט:** כל פסקה מסומנת מימין לשמאל, וכל קטע טקסט מקבל כיוון משלו, כך שמילים באנגלית,
  מספרים, סוגריים ונקודה בסוף המשפט נשארים במקום.
- **הערות שוליים אמיתיות של Word** (ל-python-docx אין בכלל), עם קו מפריד שמתחיל מימין.
- **תוכן עניינים עם מספרי עמודים** בלי Word ובלי F9, דרך LibreOffice.
- **הטמעת גופנים** בקובץ, עם בדיקת רישיון הגופן.
- **בודק:** `hebrew-docx check file.docx` מוצא פסקאות וטבלאות בכיוון הלא נכון, תוכן עניינים ריק,
  הערות שוליים חסרות ורכיבי XML בסדר שגורם ל-Word להציע "תיקון".

```python
from hebrew_docx import ACADEMIC, RtlDocument

doc = RtlDocument(ACADEMIC)                 # דוד 12, רווח שורה וחצי, מיושר לשני הצדדים
doc.heading("מבוא")
doc.paragraph("טקסט עם **הדגשה** והערה[[fn:מקור, עמ' 3.]]")
doc.save("עבודה.docx")
```

## License

MIT, see [LICENSE](LICENSE).
