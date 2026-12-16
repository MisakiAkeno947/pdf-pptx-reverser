# -*- coding: utf-8 -*-
"""Build a small, fully synthetic public regression pack for the quality tools.

No source deck, company material or network service is involved. Running:
    python tests/fixture_factory.py --out tests/_public_fixture
writes three editable-good/scanned fixture pairs into the chosen directory.
The automated test uses the same builder inside a temporary directory.
"""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
import tempfile
from pathlib import Path

import pymupdf
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent.parent
COMPAT = ROOT / "skill" / "scripts" / "compat_audit.py"

SLIDE_16X9 = (
    ["Quarterly Update", "Revenue grew steadily", "Milestone"],
    [
        "Regional Results", "Region", "Revenue", "Q1", "Q2",
        "North", "10", "12", "South", "8", "9", "Total", "18", "21",
    ],
    ["Product Photo", "Independent picture below"],
    ["Next Steps", "Review the final deck", "Confirm owners", "Approve"],
)
SLIDE_4X3 = (["Legacy Aspect", "Editable text on a 4:3 page", "OK"],)


def _make_image(path: Path, width: int, height: int, label: str) -> None:
    image = Image.new("RGB", (width, height), "#F2F6FA")
    draw = ImageDraw.Draw(image)
    draw.rounded_rectangle(
        [width * 0.06, height * 0.10, width * 0.94, height * 0.90],
        radius=max(8, height // 14),
        fill="#235B85",
    )
    font = ImageFont.load_default(size=max(18, height // 10))
    draw.text((width * 0.13, height * 0.40), label, fill="#FFFFFF", font=font)
    image.save(path)


def _write_pdf(path: Path, width: float, height: float, pages_lines) -> None:
    doc = pymupdf.open()
    for lines in pages_lines:
        page = doc.new_page(width=width, height=height)
        y = 48.0
        for line in lines:
            page.insert_text((36.0, y), line, fontsize=16, fontname="helv",
                             color=(0.12, 0.21, 0.30))
            y += 24.0
    doc.save(str(path))
    doc.close()


def _clean_compat(path: Path) -> None:
    """Remove non-2007 package metadata left by python-pptx's default template."""
    raw = path.with_name(path.stem + "_raw.pptx")
    if raw.exists():
        raw.unlink()
    path.replace(raw)
    result = subprocess.run(
        [sys.executable, "-X", "utf8", str(COMPAT), str(raw), "--fix", str(path)],
        stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8",
    )
    if result.returncode != 0 or not path.is_file():
        raise RuntimeError("compat_audit --fix failed: " + (result.stdout + result.stderr)[-1200:])
    raw.unlink()


def _add_text(slide, text: str, left: float, top: float, width: float, height: float,
              size: float, bold: bool = False):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    box.text_frame.word_wrap = True
    box.text_frame.text = text
    for paragraph in box.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.name = "Microsoft YaHei"
            run.font.size = Pt(size)
            run.font.bold = bold
    return box


def _add_shape(slide, shape_type, text: str, left: float, top: float, width: float, height: float):
    shape = slide.shapes.add_shape(
        shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor(0x2C, 0x6F, 0x9F)
    shape.line.color.rgb = RGBColor(0x20, 0x4C, 0x70)
    shape.text_frame.text = text
    for paragraph in shape.text_frame.paragraphs:
        paragraph.alignment = PP_ALIGN.CENTER
        for run in paragraph.runs:
            run.font.name = "Microsoft YaHei"
            run.font.size = Pt(14)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    return shape


def _new_presentation(width_in: float, height_in: float):
    prs = Presentation()
    prs.slide_width = Inches(width_in)
    prs.slide_height = Inches(height_in)
    return prs


def make_editable_16x9(pdf_path: Path, pptx_path: Path, work_dir: Path) -> None:
    _write_pdf(pdf_path, 960, 540, SLIDE_16X9)
    image_path = work_dir / "public_example_picture.png"
    _make_image(image_path, 480, 270, "PUBLIC IMAGE")

    prs = _new_presentation(13.333, 7.5)

    # 1. Text + a native rounded shape + an independent picture.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(slide, SLIDE_16X9[0][0], 0.6, 0.35, 8.0, 0.65, 26, True)
    _add_text(slide, SLIDE_16X9[0][1], 0.6, 1.15, 7.0, 0.55, 16)
    _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, SLIDE_16X9[0][2], 8.8, 0.42, 3.2, 0.9)
    slide.shapes.add_picture(str(image_path), Inches(8.3), Inches(1.7), width=Inches(3.8))

    # 2. A real native table with vertical and horizontal merged cells.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(slide, SLIDE_16X9[1][0], 0.6, 0.35, 8.0, 0.65, 24, True)
    rows, columns = 5, 3
    table_shape = slide.shapes.add_table(
        rows, columns, Inches(0.6), Inches(1.25), Inches(10.5), Inches(4.5))
    table = table_shape.table
    table.cell(0, 0).merge(table.cell(1, 0))
    table.cell(0, 1).merge(table.cell(0, 2))
    data = [
        ["Region", "Revenue", ""],
        ["", "Q1", "Q2"],
        ["North", "10", "12"],
        ["South", "8", "9"],
        ["Total", "18", "21"],
    ]
    for r in range(rows):
        for c in range(columns):
            if r == 0 and c == 2:
                continue
            if r == 1 and c == 0:
                continue
            table.cell(r, c).text = data[r][c]
    for r in range(rows):
        for c in range(columns):
            for paragraph in table.cell(r, c).text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.name = "Microsoft YaHei"
                    run.font.size = Pt(13)

    # 3. A picture with a caption as separate native text.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(slide, SLIDE_16X9[2][0], 0.6, 0.35, 8.0, 0.65, 24, True)
    slide.shapes.add_picture(str(image_path), Inches(0.6), Inches(1.3), width=Inches(5.2))
    _add_text(slide, SLIDE_16X9[2][1], 0.6, 4.55, 7.0, 0.6, 16)

    # 4. Text and a native chevron shape.
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(slide, SLIDE_16X9[3][0], 0.6, 0.35, 8.0, 0.65, 24, True)
    _add_text(slide, "\n".join(SLIDE_16X9[3][1:3]), 0.6, 1.25, 7.0, 1.3, 18)
    _add_shape(slide, MSO_SHAPE.CHEVRON, SLIDE_16X9[3][3], 8.4, 1.35, 3.4, 1.1)

    _save_clean(prs, pptx_path)


def make_editable_4x3(pdf_path: Path, pptx_path: Path, work_dir: Path) -> None:
    _write_pdf(pdf_path, 720, 540, SLIDE_4X3)
    prs = _new_presentation(10.0, 7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(slide, SLIDE_4X3[0][0], 0.6, 0.4, 8.0, 0.7, 26, True)
    _add_text(slide, SLIDE_4X3[0][1], 0.6, 1.4, 8.5, 0.8, 18)
    _add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, SLIDE_4X3[0][2], 7.6, 2.6, 1.8, 1.0)
    _save_clean(prs, pptx_path)


def make_scanned(pdf_path: Path, pptx_path: Path, work_dir: Path) -> None:
    image_path = work_dir / "public_scan_image.png"
    _make_image(image_path, 1200, 675, "SCANNED MEMO")
    doc = pymupdf.open()
    page = doc.new_page(width=960, height=540)
    page.insert_image(page.rect, filename=str(image_path))
    doc.save(str(pdf_path))
    doc.close()
    prs = _new_presentation(13.333, 7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(
        str(image_path), 0, 0, width=prs.slide_width, height=prs.slide_height)
    _save_clean(prs, pptx_path)


def _save_clean(prs, path: Path) -> None:
    prs.save(str(path))
    _clean_compat(path)


def build_pack(out_dir: Path) -> dict:
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    files = {}
    with tempfile.TemporaryDirectory(prefix="pdfpptx-public-fixture-") as td:
        work_dir = Path(td)
        for name, builder in (
            ("editable_16x9", make_editable_16x9),
            ("editable_4x3", make_editable_4x3),
            ("scanned", make_scanned),
        ):
            pdf_path = out_dir / (name + ".pdf")
            pptx_path = out_dir / (name + ".pptx")
            builder(pdf_path, pptx_path, work_dir)
            files[name] = {"pdf": str(pdf_path), "pptx": str(pptx_path)}
    manifest = {
        "schema": 1,
        "generated_by": "tests/fixture_factory.py",
        "note": "Fully synthetic public regression fixtures; no company/private data.",
        "files": files,
    }
    (out_dir / "fixture_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return manifest


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", required=True, help="directory to write the fixture pack")
    args = parser.parse_args()
    manifest = build_pack(Path(args.out))
    print(json.dumps(manifest, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
