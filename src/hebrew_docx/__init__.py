"""hebrew-docx: right-to-left (Hebrew, Arabic, Persian) Word documents with python-docx.

Direction-correct runs, RTL paragraphs / tables / sections, real footnotes,
a table of contents filled without Word, embedded fonts and a checker.
"""
from ._order import fix_element_order, get_or_add, insert_in_order
from ._parts import story_parts
from .bake import LibreOfficeNotFound, bake_toc, find_soffice, render_pdf, sync_table_grids
from .bidi import bidi_segments, has_latin, has_rtl
from .document import ACADEMIC, DEFAULT, Preset, RtlDocument
from .fields import add_field, add_page_numbers, add_toc, install_toc_styles, set_update_fields
from .fonts import FontFace, embed_fonts, embedding_allowed, font_key, font_signature, obfuscate_font
from .footnotes import add_footnote, ensure_footnotes_part, footnote_ids
from .lists import new_list, set_list_item
from .rtl import (
    ALIGNMENTS,
    add_rtl_text,
    check_alignment,
    format_paragraph,
    format_rpr,
    format_run,
    set_document_rtl,
    set_section_rtl,
    set_table_rtl,
    stamp_direction,
)
from .verify import Issue, Report, check_docx

__version__ = "0.1.0"

__all__ = [
    "ACADEMIC", "ALIGNMENTS", "DEFAULT", "FontFace", "Issue", "LibreOfficeNotFound", "Preset",
    "Report", "RtlDocument", "add_field", "add_footnote", "add_page_numbers", "add_rtl_text",
    "add_toc", "bake_toc", "bidi_segments", "check_alignment", "check_docx", "embed_fonts",
    "embedding_allowed", "ensure_footnotes_part", "find_soffice", "fix_element_order",
    "font_key", "font_signature", "footnote_ids", "format_paragraph", "format_rpr", "format_run",
    "get_or_add", "has_latin", "has_rtl", "insert_in_order", "install_toc_styles", "new_list",
    "obfuscate_font", "render_pdf", "set_document_rtl", "set_list_item", "set_section_rtl",
    "set_table_rtl", "set_update_fields", "stamp_direction", "story_parts", "sync_table_grids",
    "__version__",
]
