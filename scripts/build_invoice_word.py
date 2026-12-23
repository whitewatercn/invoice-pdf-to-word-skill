#!/usr/bin/env python3
"""Arrange single-page invoice PDFs four-up on portrait A4 pages in a DOCX."""

from __future__ import annotations

import argparse
from io import BytesIO
import math
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True, help="Directory containing invoice PDFs")
    parser.add_argument("--output", type=Path, required=True, help="Destination .docx path")
    parser.add_argument("--keep-work", type=Path, help="Keep rendered intermediates in this directory")
    return parser.parse_args()


def run_quiet(command: list[str]) -> None:
    subprocess.run(command, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)


def render_pdf(pdf: Path, target_stem: Path) -> Path:
    """Use macOS Quartz first because it handles some Chinese invoice fonts Poppler misses."""
    target = target_stem.with_suffix(".jpg")
    if shutil.which("sips"):
        run_quiet([
            "sips", "-Z", "2200", "-s", "format", "jpeg", "-s", "formatOptions", "100",
            str(pdf), "--out", str(target),
        ])
        return target

    if shutil.which("pdftoppm"):
        target = target_stem.with_suffix(".png")
        run_quiet(["pdftoppm", "-f", "1", "-singlefile", "-r", "220", "-png", str(pdf), str(target_stem)])
        return target

    raise RuntimeError("Neither sips (macOS) nor pdftoppm is available to render PDFs")


def build_docx(images: list[Path], output: Path) -> None:
    """Keep each invoice individually selectable in a fixed 2 by 2 grid."""
    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin = section.right_margin = Mm(5)
    section.top_margin, section.bottom_margin = Mm(6.5), Mm(4)

    normal = doc.styles["Normal"]
    normal.font.size = Pt(1)
    normal.paragraph_format.space_before = normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1

    for start in range(0, len(images), 4):
        if start:
            doc.add_page_break()
        table = doc.add_table(rows=2, cols=2)
        table.autofit = False
        table._tbl.tblPr.append(parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:insideH w:val="dashed" w:sz="4" w:color="BBBBBB"/>'
            '<w:insideV w:val="dashed" w:sz="4" w:color="BBBBBB"/>'
            '</w:tblBorders>'
        ))
        for row in table.rows:
            row.height = Mm(142)
            row.height_rule = WD_ROW_HEIGHT.EXACTLY
        for index, path in enumerate(images[start:start + 4]):
            cell = table.cell(*divmod(index, 2))
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            paragraph = cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            source = str(path)
            with Image.open(path) as image:
                if image.width > image.height:
                    # Bake the clockwise rotation into the image for Word and WPS.
                    image = image.transpose(Image.Transpose.ROTATE_270)
                    source = BytesIO()
                    image.save(source, format="PNG")
                    source.seek(0)
                scale = min(94 / image.width, 136 / image.height)
                width, height = Mm(image.width * scale), Mm(image.height * scale)
            paragraph.add_run().add_picture(source, width=width, height=height)

    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output)


def main() -> int:
    args = parse_args()
    if not args.source.is_dir():
        raise SystemExit(f"Source directory does not exist: {args.source}")
    if args.output.suffix.lower() != ".docx":
        raise SystemExit("Output must end in .docx")

    pdfs = sorted(args.source.glob("*.pdf"), key=lambda path: path.name.casefold())
    if not pdfs:
        raise SystemExit(f"No PDF files found in: {args.source}")

    temp_context = tempfile.TemporaryDirectory(prefix="invoice-word-") if not args.keep_work else None
    work = args.keep_work or Path(temp_context.name)
    work.mkdir(parents=True, exist_ok=True)
    try:
        rendered = [render_pdf(pdf, work / f"invoice-{i:04d}") for i, pdf in enumerate(pdfs, 1)]
        build_docx(rendered, args.output)
    finally:
        if temp_context:
            temp_context.cleanup()

    print(f"Created {args.output} from {len(pdfs)} PDFs in {math.ceil(len(pdfs) / 4)} pages")
    return 0


if __name__ == "__main__":
    sys.exit(main())

