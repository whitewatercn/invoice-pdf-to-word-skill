#!/usr/bin/env python3
"""Arrange single-page invoice PDFs two-up on A4 pages in a DOCX."""

from __future__ import annotations

import argparse
import math
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Mm, Pt


DPI = 180
PAGE_W = round(210 / 25.4 * DPI)
PAGE_H = round(297 / 25.4 * DPI)
SAFE_MARGIN = round(7 / 25.4 * DPI)
CUT_HALF_GAP = round(4 / 25.4 * DPI)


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


def paste_contained(canvas: Image.Image, source: Path, box: tuple[int, int, int, int]) -> None:
    left, top, right, bottom = box
    max_w, max_h = right - left, bottom - top
    with Image.open(source) as opened:
        image = opened.convert("RGB")
        scale = min(max_w / image.width, max_h / image.height)
        size = (round(image.width * scale), round(image.height * scale))
        resized = image.resize(size, Image.Resampling.LANCZOS)
    x = left + (max_w - size[0]) // 2
    y = top + (max_h - size[1]) // 2
    canvas.paste(resized, (x, y))


def make_sheet(top: Path, bottom: Path | None, output: Path) -> None:
    canvas = Image.new("RGB", (PAGE_W, PAGE_H), "white")
    mid = PAGE_H // 2
    paste_contained(canvas, top, (SAFE_MARGIN, SAFE_MARGIN, PAGE_W - SAFE_MARGIN, mid - CUT_HALF_GAP))
    if bottom:
        paste_contained(canvas, bottom, (SAFE_MARGIN, mid + CUT_HALF_GAP, PAGE_W - SAFE_MARGIN, PAGE_H - SAFE_MARGIN))

    draw = ImageDraw.Draw(canvas)
    dash = round(5 / 25.4 * DPI)
    gap = round(3 / 25.4 * DPI)
    x = SAFE_MARGIN
    while x < PAGE_W - SAFE_MARGIN:
        draw.line((x, mid, min(x + dash, PAGE_W - SAFE_MARGIN), mid), fill=(150, 150, 150), width=2)
        x += dash + gap
    canvas.save(output, quality=95)


def build_docx(sheets: list[Path], output: Path) -> None:
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.top_margin = section.bottom_margin = Mm(3)
    section.left_margin = section.right_margin = Mm(3)
    section.header_distance = section.footer_distance = Mm(0)

    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = "Calibri", Pt(1)
    normal.paragraph_format.space_before = normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1

    for index, sheet in enumerate(sheets):
        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        paragraph.paragraph_format.space_before = paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = 1
        paragraph.add_run().add_picture(str(sheet), width=Mm(204), height=Mm(289))
        if index < len(sheets) - 1:
            doc.add_page_break()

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
        sheets: list[Path] = []
        for index in range(0, len(rendered), 2):
            sheet = work / f"sheet-{index // 2 + 1:04d}.jpg"
            make_sheet(rendered[index], rendered[index + 1] if index + 1 < len(rendered) else None, sheet)
            sheets.append(sheet)
        build_docx(sheets, args.output)
    finally:
        if temp_context:
            temp_context.cleanup()

    print(f"Created {args.output} from {len(pdfs)} PDFs in {math.ceil(len(pdfs) / 2)} pages")
    return 0


if __name__ == "__main__":
    sys.exit(main())

