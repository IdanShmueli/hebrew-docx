"""Check a .docx for the usual right-to-left defects.

Direction is judged the way Word resolves it (direct formatting, then the
style chain, then the document defaults), not by whether an attribute is
physically present, because Word deletes direct properties that repeat the
inherited value when it re-saves a file.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn

from ._order import out_of_order
from ._parts import story_parts, story_roots
from ._styles import StyleResolver
from .bidi import has_latin, has_rtl

ERROR, WARNING = "error", "warning"


@dataclass
class Issue:
    """One finding: ``code`` (stable id), ``severity``, message, examples."""

    code: str
    severity: str
    message: str
    samples: list[str] = field(default_factory=list)

    def __str__(self) -> str:
        head = "[%s] %s: %s" % (self.severity.upper(), self.code, self.message)
        return "\n".join([head] + ["    %r" % s for s in self.samples[:3]])


@dataclass
class Report:
    """The result of :func:`check_docx`."""

    path: str
    issues: list[Issue] = field(default_factory=list)
    stats: dict[str, int] = field(default_factory=dict)

    @property
    def ok(self) -> bool:
        """True if there is no error (warnings allowed)."""
        return not any(i.severity == ERROR for i in self.issues)

    def codes(self) -> set[str]:
        return {i.code for i in self.issues}

    def add(self, code: str, severity: str, message: str, samples=None) -> None:
        self.issues.append(Issue(code, severity, message, list(samples or [])))

    def __str__(self) -> str:
        lines = ["%s: %s" % (self.path, "OK" if self.ok else "FAIL")]
        lines += ["  %s=%d" % kv for kv in sorted(self.stats.items())]
        lines += ["  " + str(i).replace("\n", "\n  ") for i in self.issues]
        return "\n".join(lines)


def _text(el) -> str:
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def _check_direction(doc, resolver: StyleResolver, report: Report, strict: bool) -> None:
    ltr_paras, heb_ltr, latin_rtl, implicit = [], [], [], []
    n_p = n_r = 0
    for root in story_roots(doc):
        for p in root.iter(qn("w:p")):
            n_p += 1
            p_text = _text(p)
            p_rtl = resolver.paragraph_bidi(p)
            if has_rtl(p_text) and not p_rtl:
                ltr_paras.append(p_text[:60])
            for r in p.iter(qn("w:r")):
                text = _text(r)
                if not text:
                    continue
                n_r += 1
                r_rtl = resolver.run_rtl(r, p)
                if has_rtl(text) and not r_rtl:
                    heb_ltr.append(text[:60])
                if has_latin(text) and r_rtl:
                    latin_rtl.append(text[:60])
                rpr = r.find(qn("w:rPr"))
                if has_rtl(text) and (rpr is None or rpr.find(qn("w:rtl")) is None):
                    implicit.append(text[:60])
    report.stats.update(paragraphs=n_p, runs=n_r)
    if ltr_paras:
        report.add("paragraph-ltr", ERROR, "%d paragraphs with right-to-left text are "
                   "left-to-right (no w:bidi)" % len(ltr_paras), ltr_paras)
    if heb_ltr:
        report.add("run-ltr", ERROR, "%d runs with right-to-left text lack w:rtl "
                   "(punctuation and brackets will be misplaced)" % len(heb_ltr), heb_ltr)
    if latin_rtl:
        report.add("latin-in-rtl-run", WARNING, "%d runs mix Latin words into a w:rtl run "
                   "(split them with bidi_segments)" % len(latin_rtl), latin_rtl)
    if implicit:
        report.add("implicit-rtl", ERROR if strict else WARNING,
                   "%d right-to-left runs only inherit w:rtl (Word may switch the keyboard "
                   "language while editing them; see stamp_direction)" % len(implicit), implicit)


def _check_tables(doc, report: Report) -> None:
    bad = []
    tables = list(doc.element.body.iter(qn("w:tbl")))
    for tbl in tables:
        ppr = tbl.find(qn("w:tblPr"))
        if has_rtl(_text(tbl)) and (ppr is None or ppr.find(qn("w:bidiVisual")) is None):
            bad.append(_text(tbl)[:60])
    report.stats["tables"] = len(tables)
    if bad:
        report.add("table-ltr", ERROR, "%d tables with right-to-left text lack w:bidiVisual "
                   "(first column shows on the left)" % len(bad), bad)


def _check_toc(doc, report: Report) -> None:
    body = doc.element.body
    has_field = any((it.text or "").strip().startswith("TOC ") for it in body.iter(qn("w:instrText")))
    if not has_field:
        return
    resolver = StyleResolver(doc.styles.element)
    entries = [p for p in body.iter(qn("w:p"))
               if resolver.style_name(resolver.paragraph_style_id(p)).lower().startswith("toc ")]
    numbered = [p for p in entries if re.search(r"\d", _text(p))]
    report.stats["toc_entries"] = len(entries)
    if not entries:
        report.add("toc-empty", WARNING, "the table of contents is an empty field (Word fills "
                   "it on open; bake_toc fills it now)")
    elif len(numbered) < len(entries):
        report.add("toc-no-pages", ERROR, "%d of %d TOC entries have no page number"
                   % (len(entries) - len(numbered), len(entries)))


def _footnotes_root(doc):
    for rel in doc.part.rels.values():
        if rel.reltype == RT.FOOTNOTES and not rel.is_external:
            part = rel.target_part
            return getattr(part, "element", None)
    return None


def _check_footnotes(doc, resolver: StyleResolver, report: Report) -> None:
    refs = [int(r.get(qn("w:id"))) for r in doc.element.body.iter(qn("w:footnoteReference"))]
    report.stats["footnotes"] = len(refs)
    if not refs:
        return
    root = _footnotes_root(doc)
    have = set() if root is None else {int(f.get(qn("w:id"))) for f in root.findall(qn("w:footnote"))}
    missing = [str(i) for i in refs if i not in have]
    if missing:
        report.add("footnote-missing", ERROR, "%d footnote references point to no footnote"
                   % len(missing), missing)
    if root is not None:
        sep_ltr = [f.get(qn("w:type")) for f in root.findall(qn("w:footnote"))
                   if f.get(qn("w:type")) in ("separator", "continuationSeparator")
                   and not all(resolver.paragraph_bidi(p) for p in f.iter(qn("w:p")))]
        if sep_ltr:
            report.add("footnote-separator-ltr", WARNING, "the footnote separator paragraph is "
                       "left-to-right (the line starts on the left)", sep_ltr)
    sections = list(doc.element.body.iter(qn("w:sectPr")))
    if any(s.find(qn("w:bidi")) is None for s in sections):
        report.add("section-ltr", WARNING, "a section is not right-to-left (w:bidi in w:sectPr); "
                   "its footnote separator line starts on the left")


def _check_order(doc, report: Report) -> None:
    bad = []
    for root in story_roots(doc):
        bad += out_of_order(root)
    bad += out_of_order(doc.styles.element)
    if bad:
        report.add("schema-order", ERROR, "%d property elements have children out of schema "
                   "order (Word offers to repair the file); see fix_element_order" % len(bad),
                   sorted(set(bad)))


def _check_fonts(resolver: StyleResolver, report: Report) -> None:
    if resolver.default_cs_font() is None:
        report.add("cs-font-theme", WARNING, "the default complex-script font comes from the "
                   "theme (set one with set_document_rtl(font=...))")


def check_docx(path: str | Path, *, strict: bool = False) -> Report:
    """Check the .docx at ``path`` and return a :class:`Report`.

    Errors: RTL text in LTR paragraphs or runs, RTL tables without
    ``w:bidiVisual``, TOC entries without page numbers, dangling footnote
    references, property children out of schema order. Warnings: Latin words
    inside RTL runs, RTL runs that only inherit ``w:rtl`` (an error with
    ``strict``), an empty TOC field, LTR sections or separators with
    footnotes, a theme-only complex-script font.
    """
    doc = Document(str(path))
    report = Report(str(path))
    resolver = StyleResolver(doc.styles.element)
    _check_direction(doc, resolver, report, strict)
    _check_tables(doc, report)
    _check_toc(doc, report)
    _check_footnotes(doc, resolver, report)
    _check_order(doc, report)
    _check_fonts(resolver, report)
    report.stats["stories"] = 1 + sum(1 for _ in story_parts(doc))
    return report
