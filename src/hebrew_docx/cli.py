"""Command line: ``hebrew-docx check | bake | embed-fonts``."""
from __future__ import annotations

import argparse
import sys

from .fonts import FontFace, embed_fonts
from .verify import check_docx

_STYLES = {"": (False, False), "regular": (False, False), "bold": (True, False),
           "italic": (False, True), "bolditalic": (True, True)}


def _parse_font(spec: str) -> FontFace:
    """``FAMILY[:bold|italic|bolditalic]=PATH``"""
    name, sep, path = spec.partition("=")
    if not sep or not path:
        raise argparse.ArgumentTypeError("expected FAMILY[:STYLE]=PATH, got %r" % spec)
    family, _, style = name.partition(":")
    if style.lower() not in _STYLES:
        raise argparse.ArgumentTypeError("style must be bold, italic or bolditalic")
    bold, italic = _STYLES[style.lower()]
    return FontFace(family.strip(), path.strip(), bold=bold, italic=italic)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="hebrew-docx",
                                     description="Right-to-left Word (.docx) tools.")
    sub = parser.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("check", help="check .docx files for right-to-left defects")
    c.add_argument("files", nargs="+")
    c.add_argument("--strict", action="store_true",
                   help="treat inherited-only w:rtl as an error")
    b = sub.add_parser("bake", help="fill the table of contents with page numbers (LibreOffice)")
    b.add_argument("file")
    e = sub.add_parser("embed-fonts", help="embed TrueType fonts in a .docx")
    e.add_argument("file")
    e.add_argument("--font", action="append", required=True, type=_parse_font,
                   metavar="FAMILY[:STYLE]=PATH", help="repeat for every face")
    e.add_argument("-o", "--output")
    e.add_argument("--force", action="store_true", help="skip the licence check")
    args = parser.parse_args(argv)

    if args.cmd == "check":
        failed = 0
        for path in args.files:
            report = check_docx(path, strict=args.strict)
            print(report)
            failed += not report.ok
        return 1 if failed else 0
    if args.cmd == "bake":
        from .bake import bake_toc
        pages = bake_toc(args.file)
        print("%s: table of contents filled, %d pages" % (args.file, pages))
        return 0
    written = embed_fonts(args.file, args.font, args.output, force=args.force)
    print("embedded: " + ", ".join(written))
    return 0


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
