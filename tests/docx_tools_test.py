# -*- coding: utf-8 -*-
"""v0.3.0 PDF→DOCX converter tests: synthetic only, no Office/network required.

Run: python tests/docx_tools_test.py
"""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path

from docx import Document
from lxml import etree

import pymupdf
from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "skill" / "scripts"
CONVERTER = SCRIPTS / "pdf_to_docx.py"
GATE = SCRIPTS / "quality_gate.py"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def run(args, expected):
    result = subprocess.run(
        [sys.executable, "-X", "utf8", *map(str, args)],
        cwd=str(ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    if result.returncode != expected:
        raise AssertionError(
            "exit %s != %s for %s\nSTDOUT:\n%s\nSTDERR:\n%s" % (
                result.returncode, expected, " ".join(map(str, args)),
                result.stdout[-2500:], result.stderr[-1200:]))
    return result


def make_fixtures(work: Path):
    img_path = work / "photo.png"
    image = Image.new("RGB", (320, 140), "#DCE9F5")
    draw = ImageDraw.Draw(image)
    draw.rectangle([8, 8, 312, 132], outline="#245A87", width=4)
    draw.text((40, 55), "PUBLIC PHOTO", fill="#123A5E")
    image.save(img_path)

    pdf = work / "simple_doc.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((60, 84), "季度经营简报", fontsize=24, fontname="china-s")
    page.insert_text((60, 124), "本季度业务保持稳定增长。", fontsize=12, fontname="china-s")
    page.insert_text((60, 148), "Second line of English body text.", fontsize=12, fontname="helv")
    page.insert_image(pymupdf.Rect(60, 170, 360, 303), filename=str(img_path))
    x0, y0 = 60, 330
    widths = [150, 110, 110]
    heights = [28, 28, 28, 28]
    rows = [["区域", "一季度", "二季度"], ["华东", "120", "135"], ["华北", "98", "104"], ["合计", "218", "239"]]
    total_w, total_h = sum(widths), sum(heights)
    for r in range(len(heights) + 1):
        yy = y0 + sum(heights[:r])
        page.draw_line((x0, yy), (x0 + total_w, yy), color=(0.3, 0.3, 0.3), width=1)
    for c in range(len(widths) + 1):
        xx = x0 + sum(widths[:c])
        page.draw_line((xx, y0), (xx, y0 + total_h), color=(0.3, 0.3, 0.3), width=1)
    for r, row in enumerate(rows):
        yy = y0 + sum(heights[:r]) + 19
        xx = x0
        for c, value in enumerate(row):
            font = "china-s" if any(ord(ch) > 127 for ch in value) else "helv"
            page.insert_text((xx + 6, yy), value, fontsize=11, fontname=font)
            xx += widths[c]
    page.insert_text((60, 560), "注：以上为合成演示数据。", fontsize=11, fontname="china-s")
    page2 = doc.new_page(width=595, height=842)
    page2.insert_text((60, 84), "附录：名词说明", fontsize=20, fontname="china-s")
    page2.insert_text((60, 124), "PDF 是可移植文档格式；DOCX 是 Word 文档格式。", fontsize=12, fontname="china-s")
    doc.save(pdf)
    doc.close()

    scan_pdf = work / "scanned_only.pdf"
    scan = pymupdf.open()
    sp = scan.new_page(width=595, height=842)
    sp.insert_image(sp.rect, filename=str(img_path))
    scan.save(scan_pdf)
    scan.close()
    return pdf, scan_pdf


def main():
    with tempfile.TemporaryDirectory(prefix="pdfdocx-test-") as td:
        work = Path(td)
        pdf, scan_pdf = make_fixtures(work)
        out = work / "result.docx"
        report_path = work / "word_report.json"
        run([CONVERTER, pdf, out, "--report", report_path], 0)
        report = json.loads(report_path.read_text(encoding="utf-8"))
        assert report["totals"] == {"pages": 2, "tables": 1, "images": 1}, report["totals"]
        assert report["warnings"] == []
        print("PASS conversion exit 0 and totals")

        doc = Document(str(out))
        assert len(doc.tables) == 1
        table = doc.tables[0]
        values = [[cell.text for cell in row.cells] for row in table.rows]
        assert values == [
            ["区域", "一季度", "二季度"],
            ["华东", "120", "135"],
            ["华北", "98", "104"],
            ["合计", "218", "239"],
        ], values
        assert len(doc.inline_shapes) == 1
        assert len(list(doc.element.body.iter(W + "drawing"))) == 1
        text = "\n".join(p.text for p in doc.paragraphs)
        assert "季度经营简报" in text and "DOCX 是 Word 文档格式" in text
        page_breaks = len(list(doc.element.body.iter(W + "br")))
        assert page_breaks >= 1
        print("PASS native table, picture, text and page break")

        # Unified audit PASS with all six evidence files
        evidence = work / "evidence"
        gate_result = run([GATE, "audit", "--pdf", pdf, "--docx", out,
                           "--out-dir", evidence], 0)
        gate = json.loads((evidence / "quality_report.json").read_text(encoding="utf-8"))
        assert gate["scope"] == "pdf_and_docx" and gate["status"] == "PASS"
        assert gate["text"]["missing_total"] == 0 and gate["text"]["extra_total"] == 0
        assert gate["deck"]["pages"] == 2 and gate["deck"]["tables"] == 1
        assert gate["deck"]["pictures"] == 1
        for name in ("quality_report.json", "quality_report.txt", "preflight.json",
                     "docx_audit.json", "docx_text_audit.json"):
            assert (evidence / name).is_file(), name
        print("PASS unified DOCX audit")

        # Missing source characters detected
        bad = work / "bad_text.docx"
        bad_doc = Document(str(out))
        for p in bad_doc.paragraphs:
            if "DOCX 是 Word 文档格式" in p.text:
                p.text = p.text.replace("DOCX 是 Word 文档格式。", "")
        bad_doc.save(str(bad))
        bad_result = run([GATE, "audit", "--pdf", pdf, "--docx", bad,
                          "--out-dir", work / "bad_ev"], 1)
        bad_report = json.loads((work / "bad_ev" / "quality_report.json").read_text(encoding="utf-8"))
        assert bad_report["status"] == "FAIL"
        assert any(i["code"] == "docx_text_mismatch" for i in bad_report["issues"])
        print("PASS missing DOCX text detection")

        # Scan-only PDF: converter refuses with exit 2, no output created
        scan_out = work / "scan.docx"
        scan_result = run([CONVERTER, scan_pdf, scan_out], 2)
        assert "没有可提取文本层" in scan_result.stderr
        assert not scan_out.exists()
        print("PASS scan-only refusal")

        # Page selection and page limit
        subset = work / "subset.docx"
        run([CONVERTER, pdf, subset, "--pages", "1"], 0)
        assert len(Document(str(subset)).tables) == 1
        limited = work / "too_many.docx"
        limit_result = run([CONVERTER, pdf, limited, "--max-pages", "1"], 2)
        assert "超过上限" in limit_result.stderr and not limited.exists()
        print("PASS page selection and max-pages guard")

        # Existing output must not be overwritten
        before = out.read_bytes()
        overwrite = run([CONVERTER, pdf, out], 2)
        assert "拒绝覆盖" in overwrite.stderr
        assert out.read_bytes() == before
        print("PASS overwrite refusal")

        # Corrupt PDF gives a clear error, exit 2
        broken = work / "broken.pdf"
        broken.write_bytes(b"not a pdf")
        broken_result = run([CONVERTER, broken, work / "broken.docx"], 2)
        assert "无法打开 PDF" in broken_result.stderr
        print("PASS corrupt PDF diagnostic")

        print("DOCX TOOLS TEST PASS")


if __name__ == "__main__":
    main()
