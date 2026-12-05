"""Run the ReportLab and PDF-to-Word conversions directly from a script."""

import argparse
from pathlib import Path

from documents import docx_to_pdf, pdf_to_docx


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    directions = parser.add_subparsers(dest="direction", required=True)
    pdf = directions.add_parser("docx-to-pdf", help="render a Word document with ReportLab")
    docx = directions.add_parser("pdf-to-docx", help="rebuild editable text or embed page images")
    for direction in (pdf, docx):
        direction.add_argument("source", type=Path)
        direction.add_argument("destination", type=Path)
    pdf.add_argument("--author", help="PDF author name (defaults to the local username)")
    docx.add_argument("--page-images", action="store_true", help="embed a rendered image of each PDF page")
    args = parser.parse_args()
    if args.source.resolve() == args.destination.resolve():
        parser.error("choose a different destination from the source")
    if args.destination.exists():
        parser.error("the destination already exists")
    if args.direction == "docx-to-pdf":
        docx_to_pdf(args.source, args.destination, author=args.author)
    else:
        print(pdf_to_docx(args.source, args.destination, args.page_images))


if __name__ == "__main__":
    main()
