"""Fill a table of contents with real page numbers, without Microsoft Word.

A TOC field written by python-docx is empty until Word updates it (F9, or a
prompt on open), and Word may rebuild it left-to-right. :func:`bake_toc`
instead writes the entries the way Word writes them: one ``toc N`` paragraph
per heading, a hyperlink to a ``_Toc`` bookmark on the heading, and a
``PAGEREF`` field whose cached result is the page number. The page numbers come
from a LibreOffice layout of the file (PDF export with heading bookmarks),
repeated until they stop moving, because the filled TOC itself can push
headings to later pages.

Needs LibreOffice (``soffice``) and ``pypdf`` (``pip install hebrew-docx[bake]``).
Limit: LibreOffice paginates close to Word but not identically; in a long
document a page number can be off by one from what Word would print.
"""
from __future__ import annotations

import copy
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from ._order import PPR_ORDER, RPR_ORDER, SETTINGS_ORDER, XML_SPACE, get_or_add
from ._parts import SAFE_XML_PARSER
from ._styles import StyleResolver
from .bidi import bidi_segments

_PDF_FILTER = 'pdf:writer_pdf_Export:{"ExportBookmarks":{"type":"boolean","value":"true"}}'
_SOFFICE_PATHS = (
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
)
_DIRECTION_MARKS = dict.fromkeys(map(ord, "\u200e\u200f\u202a\u202b\u202c\u202d\u202e"))


class LibreOfficeNotFound(RuntimeError):
    """Raised when no LibreOffice executable can be found."""


def find_soffice() -> str | None:
    """Path of the LibreOffice executable, or ``None``.

    Looks at ``$SOFFICE``, then ``soffice`` / ``libreoffice`` on ``PATH``,
    then the default install folders on macOS and Windows.
    """
    env = os.environ.get("SOFFICE")
    if env and Path(env).exists():
        return env
    for name in ("soffice", "libreoffice"):
        exe = shutil.which(name)
        if exe:
            return exe
    return next((p for p in _SOFFICE_PATHS if Path(p).exists()), None)


def render_pdf(docx_path: str | Path, out_dir: str | Path, *, soffice: str | None = None,
               timeout: int = 300) -> Path:
    """Convert a .docx to PDF with headless LibreOffice, with one PDF bookmark
    per heading. A private LibreOffice profile is used, so an office window
    that is already open does not block the conversion. Returns the PDF path."""
    exe = soffice or find_soffice()
    if not exe:
        raise LibreOfficeNotFound("LibreOffice (soffice) was not found; install it or set $SOFFICE")
    docx_path, out_dir = Path(docx_path).resolve(), Path(out_dir).resolve()
    profile = tempfile.mkdtemp(prefix="hebrew-docx-lo-")
    try:
        res = subprocess.run(
            [exe, "-env:UserInstallation=" + Path(profile).as_uri(), "--headless", "--norestore",
             "--convert-to", _PDF_FILTER, "--outdir", str(out_dir), str(docx_path)],
            capture_output=True, timeout=timeout, check=False)
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    pdf = out_dir / (docx_path.stem + ".pdf")
    if not pdf.exists():
        raise RuntimeError("LibreOffice wrote no PDF (exit %s): %s"
                           % (res.returncode, res.stderr.decode("utf-8", "replace")[-400:]))
    return pdf


# -- layout measurement ------------------------------------------------------------

def _header_break_rows(root: etree._Element) -> int:
    """Word may end a page right after a table's repeated header row;
    LibreOffice never does and moves the table on. A ~zero-height row after
    the header rows gives LibreOffice the same break point (measuring copy
    only, never the delivered file)."""
    added = 0
    for tbl in root.iter(qn("w:tbl")):
        rows = tbl.findall(qn("w:tr"))
        heads = 0
        for tr in rows:
            if tr.find("%s/%s" % (qn("w:trPr"), qn("w:tblHeader"))) is None:
                break
            heads += 1
        if not heads or heads == len(rows):
            continue
        last = rows[heads - 1]
        tr = etree.SubElement(tbl, qn("w:tr"))
        trpr = etree.SubElement(tr, qn("w:trPr"))
        etree.SubElement(trpr, qn("w:cantSplit"))
        height = etree.SubElement(trpr, qn("w:trHeight"))
        height.set(qn("w:val"), "1")
        height.set(qn("w:hRule"), "exact")
        for tc in last.findall(qn("w:tc")):
            new = etree.SubElement(tr, qn("w:tc"))
            tcpr = etree.SubElement(new, qn("w:tcPr"))
            for tag in ("w:tcW", "w:gridSpan"):
                el = tc.find("%s/%s" % (qn("w:tcPr"), qn(tag)))
                if el is not None:
                    tcpr.append(copy.deepcopy(el))
            borders = etree.SubElement(tcpr, qn("w:tcBorders"))
            for side in ("top", "bottom"):
                etree.SubElement(borders, qn("w:" + side)).set(qn("w:val"), "nil")
            p = etree.SubElement(new, qn("w:p"))
            ppr = etree.SubElement(p, qn("w:pPr"))
            sp = etree.SubElement(ppr, qn("w:spacing"))
            for k, v in (("before", "0"), ("after", "0"), ("line", "20"), ("lineRule", "exact")):
                sp.set(qn("w:" + k), v)
            etree.SubElement(etree.SubElement(ppr, qn("w:rPr")), qn("w:sz")).set(qn("w:val"), "2")
        last.addnext(tr)
        added += 1
    return added


def _measuring_copy(src: Path, dst: Path) -> None:
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                root = etree.fromstring(data, SAFE_XML_PARSER)
                _header_break_rows(root)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)


def _pdf_layout(pdf_path: Path, want_text: bool):
    try:
        from pypdf import PdfReader
    except ImportError as exc:  # pragma: no cover - depends on the environment
        raise ImportError("bake_toc needs pypdf: pip install 'hebrew-docx[bake]'") from exc
    reader = PdfReader(str(pdf_path))
    outline = []

    def walk(items):
        for item in items:
            if isinstance(item, list):
                walk(item)
            else:
                try:
                    page = reader.get_destination_page_number(item) + 1
                except Exception:  # noqa: BLE001 - a broken outline item is skipped
                    continue
                outline.append((str(item.title or ""), page))

    walk(reader.outline)
    texts = [(pg.extract_text() or "") for pg in reader.pages] if want_text else []
    return len(reader.pages), outline, texts


# -- TOC construction --------------------------------------------------------------

def _norm(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").translate(_DIRECTION_MARKS)).strip()


def _paragraph_text(p_el) -> str:
    return "".join(t.text or "" for t in p_el.iter(qn("w:t")))


def _fld_types(run) -> list[str]:
    return [fc.get(qn("w:fldCharType")) for fc in run.iter(qn("w:fldChar"))]


def _find_toc_paragraph(body):
    for p in body.iter(qn("w:p")):
        for it in p.iter(qn("w:instrText")):
            if (it.text or "").strip().startswith("TOC "):
                return p, it.text
    return None, None


def _top_child(p, el):
    while el.getparent() is not p:
        el = el.getparent()
    return el


def _runs_from(p):
    while p is not None:
        if p.tag == qn("w:p"):
            for r in p.iter(qn("w:r")):
                yield p, r
        p = p.getnext()


def _reset_toc(field_p) -> None:
    """Remove the current TOC result (placeholder text or earlier entries) so
    the field paragraph holds only begin, instruction, separate and end."""
    depth, sep, end = 0, None, None
    for p, r in _runs_from(field_p):
        for kind in _fld_types(r):
            if kind == "begin":
                depth += 1
            elif kind == "separate" and depth == 1 and sep is None:
                sep = r
            elif kind == "end":
                depth -= 1
                if depth == 0:
                    end = (p, r)
        if end:
            break
    if sep is None or end is None:
        raise ValueError("the TOC field is incomplete (no separate/end mark)")
    end_p, end_r = end
    sep_top = _top_child(field_p, sep)
    if end_p is field_p:
        end_top = _top_child(field_p, end_r)
        node = sep_top.getnext()
        while node is not None and node is not end_top:
            nxt = node.getnext()
            field_p.remove(node)
            node = nxt
        return
    for node in list(sep_top.itersiblings()):
        field_p.remove(node)
    node = field_p.getnext()
    while node is not None and node is not end_p:
        nxt = node.getnext()
        node.getparent().remove(node)
        node = nxt
    end_top = _top_child(end_p, end_r)
    for node in list(end_top.itersiblings(preceding=True)):
        if node.tag != qn("w:pPr"):
            end_p.remove(node)
    old_ppr, tail_ppr = field_p.find(qn("w:pPr")), end_p.find(qn("w:pPr"))
    if old_ppr is not None:
        field_p.remove(old_ppr)
    if tail_ppr is not None:
        field_p.insert(0, copy.deepcopy(tail_ppr))
    for node in [end_top] + list(end_top.itersiblings()):
        field_p.append(node)
    end_p.getparent().remove(end_p)


def _bookmark_headings(doc, max_level: int, resolver: StyleResolver):
    """A ``_Toc`` bookmark on every top-level heading up to ``max_level``
    (reused if one is there). Returns [(level, text, bookmark name), ...]."""
    body = doc.element.body
    ids = [int(b.get(qn("w:id"))) for b in body.iter(qn("w:bookmarkStart"))
           if (b.get(qn("w:id")) or "").lstrip("-").isdigit()]
    next_id = max([0] + ids) + 1
    heads = []
    for p in body.findall(qn("w:p")):
        level = resolver.outline_level(p)
        text = _norm(_paragraph_text(p))
        if not level or level > max_level or not text:
            continue
        existing = next((b.get(qn("w:name")) for b in p.findall(qn("w:bookmarkStart"))
                         if (b.get(qn("w:name")) or "").startswith("_Toc")), None)
        if existing:
            heads.append((level, text, existing))
            continue
        name = "_Toc%09d" % (100000000 + next_id)
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), str(next_id))
        start.set(qn("w:name"), name)
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), str(next_id))
        ppr = p.find(qn("w:pPr"))
        if ppr is not None:
            ppr.addnext(start)
        else:
            p.insert(0, start)
        p.append(end)
        next_id += 1
        heads.append((level, text, name))
    return heads


def _run(text=None, *, tab=False, fld=None, instr=None, rtl=None):
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    get_or_add(rpr, "w:noProof", RPR_ORDER)
    if rtl is not None:
        el = get_or_add(rpr, "w:rtl", RPR_ORDER)
        if not rtl:
            el.set(qn("w:val"), "0")
    r.append(rpr)
    if tab:
        r.append(OxmlElement("w:tab"))
    if fld:
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), fld)
        r.append(fc)
    if instr:
        it = OxmlElement("w:instrText")
        it.set(XML_SPACE, "preserve")
        it.text = instr
        r.append(it)
    if text is not None:
        t = OxmlElement("w:t")
        t.set(XML_SPACE, "preserve")
        t.text = text
        r.append(t)
    return r


def _toc_entry(p_el, level: int, text: str, bookmark: str, page, tab_pos: int) -> None:
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p_el.insert(0, ppr)
    get_or_add(ppr, "w:pStyle", PPR_ORDER).set(qn("w:val"), "TOC%d" % level)
    tabs = get_or_add(ppr, "w:tabs", PPR_ORDER)
    for old in list(tabs):
        tabs.remove(old)
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:leader"), "dot")
    tab.set(qn("w:pos"), str(tab_pos))
    tabs.append(tab)
    get_or_add(ppr, "w:bidi", PPR_ORDER)
    link = OxmlElement("w:hyperlink")
    link.set(qn("w:anchor"), bookmark)
    link.set(qn("w:history"), "1")
    for is_rtl, chunk in bidi_segments(text):
        link.append(_run(chunk, rtl=is_rtl))
    link.append(_run(tab=True))
    link.append(_run(fld="begin"))
    link.append(_run(instr=" PAGEREF %s \\h " % bookmark))
    link.append(_run(fld="separate"))
    link.append(_run(str(page)))
    link.append(_run(fld="end"))
    p_el.append(link)


def _build_toc(field_p, heads, tab_pos: int) -> None:
    end_run = None
    for r in field_p.findall(qn("w:r")):
        if "end" in _fld_types(r):
            end_run = r
    if end_run is None:
        raise ValueError("the TOC field has no end mark")
    field_p.remove(end_run)
    tail = OxmlElement("w:p")
    old_ppr = field_p.find(qn("w:pPr"))
    if old_ppr is not None:
        tail.append(copy.deepcopy(old_ppr))
        field_p.remove(old_ppr)
    tail.append(end_run)
    level, text, bm = heads[0]
    _toc_entry(field_p, level, text, bm, 0, tab_pos)
    prev = field_p
    for level, text, bm in heads[1:]:
        entry = OxmlElement("w:p")
        _toc_entry(entry, level, text, bm, 0, tab_pos)
        prev.addnext(entry)
        prev = entry
    prev.addnext(tail)


def _heading_pages(heads, outline, page_texts) -> list[int]:
    """Page of every heading: the PDF outline first (in order), then a text
    search from the previous heading's page; a miss repeats that page."""
    pages, j, last = [], 0, 1
    squashed = [re.sub(r"\s+", "", t) for t in page_texts]
    for _level, text, _bm in heads:
        page = None
        for k in range(j, len(outline)):
            if _norm(outline[k][0]) == text:
                page, j = outline[k][1], k + 1
                break
        if page is None:
            needle = re.sub(r"\s+", "", text)
            for k in range(last - 1, len(squashed)):
                if needle and (needle in squashed[k] or needle[::-1] in squashed[k]):
                    page = k + 1
                    break
        page = page or last
        pages.append(page)
        last = page
    return pages


def _set_pages(path: Path, heads, pages) -> bool:
    doc = Document(str(path))
    want = {bm: str(pg) for (_l, _t, bm), pg in zip(heads, pages)}
    changed = False
    for link in doc.element.body.iter(qn("w:hyperlink")):
        bm = link.get(qn("w:anchor"))
        if bm not in want:
            continue
        after_sep = False
        for r in link.findall(qn("w:r")):
            if "separate" in _fld_types(r):
                after_sep = True
                continue
            t = r.find(qn("w:t"))
            if after_sep and t is not None:
                if t.text != want[bm]:
                    t.text = want[bm]
                    changed = True
                break
    if changed:
        doc.save(str(path))
    return changed


def sync_table_grids(doc) -> int:
    """Copy cell widths (``w:tcW``) into each table's column grid.

    python-docx writes an equal-width grid and puts real widths on the cells.
    Word rebuilds the grid from the cells; LibreOffice lays a fixed table out
    from the grid, so without this columns (and page breaks) differ.
    Returns the number of tables changed.
    """
    changed = 0
    for tbl in doc.element.body.iter(qn("w:tbl")):
        grid = tbl.find(qn("w:tblGrid"))
        if grid is None:
            continue
        cols = grid.findall(qn("w:gridCol"))
        for tr in tbl.findall(qn("w:tr")):
            widths = []
            for tc in tr.findall(qn("w:tc")):
                pr = tc.find(qn("w:tcPr"))
                span = pr.find(qn("w:gridSpan")) if pr is not None else None
                w = pr.find(qn("w:tcW")) if pr is not None else None
                if (span is not None and span.get(qn("w:val"), "1") != "1") or w is None \
                        or w.get(qn("w:type")) != "dxa":
                    widths = None
                    break
                widths.append(w.get(qn("w:w")))
            if widths and len(widths) == len(cols):
                if [c.get(qn("w:w")) for c in cols] != widths:
                    for col, width in zip(cols, widths):
                        col.set(qn("w:w"), width)
                    changed += 1
                break
    return changed


def _toc_max_level(instr: str) -> int:
    m = re.search(r'\\o\s+"\s*\d+\s*-\s*(\d+)\s*"', instr or "")
    return int(m.group(1)) if m else 3


def _text_width(doc) -> int:
    sec = doc.sections[0]
    return int(sec.page_width.twips - sec.left_margin.twips - sec.right_margin.twips)


def bake_toc(path: str | Path, *, soffice: str | None = None, passes: int = 3,
             timeout: int = 300) -> int:
    """Fill the table of contents of the .docx at ``path`` in place.

    Builds the TOC entries (levels from the field's ``\\o "1-N"`` switch),
    lays the document out with LibreOffice up to ``passes`` times until the
    page numbers settle, writes them, and turns Word's "update fields on open"
    off so Word shows the baked TOC as it is. Returns the page count of the
    final layout. A document without a TOC field is only measured.
    """
    path = Path(path)
    doc = Document(str(path))
    sync_table_grids(doc)
    get_or_add(doc.settings.element, "w:updateFields", SETTINGS_ORDER).set(qn("w:val"), "false")
    field_p, instr = _find_toc_paragraph(doc.element.body)
    heads = []
    if field_p is not None:
        for fc in field_p.iter(qn("w:fldChar")):
            fc.attrib.pop(qn("w:dirty"), None)
        _reset_toc(field_p)
        heads = _bookmark_headings(doc, _toc_max_level(instr), StyleResolver(doc.styles.element))
        if heads:
            _build_toc(field_p, heads, _text_width(doc))
    doc.save(str(path))

    work = Path(tempfile.mkdtemp(prefix="hebrew-docx-bake-"))
    try:
        total = 0
        for _ in range(max(1, passes)):
            measure = work / path.name
            _measuring_copy(path, measure)
            pdf = render_pdf(measure, work, soffice=soffice, timeout=timeout)
            total, outline, texts = _pdf_layout(pdf, want_text=bool(heads))
            pdf.unlink()
            if not heads or not _set_pages(path, heads, _heading_pages(heads, outline, texts)):
                break
        return total
    finally:
        shutil.rmtree(work, ignore_errors=True)
