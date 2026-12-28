# -*- coding: utf-8 -*-
"""v0.3.0 optional OCR branch tests: RapidOCR 3.10.1 + bundled tiny models.

Skipped cleanly when the optional OCR extra is not installed; default
preflight/audit/PPTX/DOCX tests do not import this branch.
"""
from __future__ import annotations

import importlib.util
import json
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = ROOT / "skill" / "scripts"
sys.path.insert(0, str(SCRIPTS))


def run(args, expected):
    result = subprocess.run(
        [sys.executable, "-X", "utf8", *map(str, args)],
        cwd=str(ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    if result.returncode != expected:
        raise AssertionError(
            "exit %s != %s for %s\nSTDOUT:\n%s\nSTDERR:\n%s" % (
                result.returncode, expected, " ".join(map(str, args)),
                result.stdout[-2500:], result.stderr[-1500:]))
    return result


def make_scan_fixture(work: Path, chinese: bool = False):
    from PIL import Image, ImageDraw, ImageFont
    import pymupdf

    img = Image.new("RGB", (1240, 900), "white")
    draw = ImageDraw.Draw(img)
    if chinese:
        candidates = [r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simsun.ttc"]
        font = next((ImageFont.truetype(p, 44) for p in candidates if Path(p).is_file()), None)
        if font is None:
            return None, None
        lines = ["2026年度项目复盘报告", "本季度完成了核心模块的交付与联调。", "下一阶段将推进质量验收能力建设。"]
    else:
        font = ImageFont.load_default(size=44)
        lines = ["2026 Annual Project Review", "Core modules delivered and tested.", "Next phase: quality verification."]
    y = 100
    for line in lines:
        draw.text((100, y), line, font=font, fill="black")
        y += 130
    img_path = work / "scan.png"
    img.save(img_path)
    pdf_path = work / "scan.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    page.insert_image(page.rect, filename=str(img_path))
    doc.save(str(pdf_path))
    doc.close()
    return pdf_path, lines


def main():
    if not importlib.util.find_spec("rapidocr"):
        print("SKIP OCR TOOLS TEST: optional rapidocr extra not installed")
        return 0
    from ocr_tiny import model_status, runtime_status
    models = model_status()
    assert models["ok"], models
    assert runtime_status()["installed"] is True
    with tempfile.TemporaryDirectory(prefix="pdfrev-ocr-test-") as td:
        work = Path(td)
        pdf, expected_lines = make_scan_fixture(work, chinese=False)
        print("PASS bundled tiny models verified")

        # Default preflight still fails for scan-only PDFs; OCR is opt-in only.
        default = run([SCRIPTS / "quality_gate.py", "preflight", "--pdf", pdf], 1)
        assert "no_text_layer" in default.stdout
        ocr = run([SCRIPTS / "quality_gate.py", "preflight", "--pdf", pdf,
                   "--ocr", "--out-dir", work / "preflight_ocr"], 0)
        report = json.loads((work / "preflight_ocr" / "preflight_report.json").read_text(encoding="utf-8"))
        assert report["status"] == "PASS_WITH_WARNINGS"
        assert report["ocr_requested"] is True
        assert report["ocr"]["pages"] == [1]
        assert report["ocr"]["engine"]["local_only"] is True
        assert any(i["code"] == "ocr_draft_used" for i in report["issues"])
        assert "ocr_text.txt" in report["evidence_files"]
        assert (work / "preflight_ocr" / "ocr_report.json").is_file()
        assert "Annual Project Review" in (work / "preflight_ocr" / "ocr_text.txt").read_text(encoding="utf-8")
        print("PASS explicit preflight --ocr and draft evidence")

        # Default DOCX conversion still refuses scans; explicit --ocr-draft emits draft paragraphs.
        refused = run([SCRIPTS / "pdf_to_docx.py", pdf, work / "refused.docx"], 2)
        assert "没有可提取文本层" in refused.stderr
        assert not (work / "refused.docx").exists()
        docx_path = work / "ocr_draft.docx"
        conv = run([SCRIPTS / "pdf_to_docx.py", pdf, docx_path, "--ocr-draft",
                    "--report", work / "word_report.json"], 0)
        word = json.loads((work / "word_report.json").read_text(encoding="utf-8"))
        assert word["ocr_draft"] is True
        assert word["text_sources"]["1"] == "ocr:rapidocr_tiny"
        assert word["pages"][0]["ocr_lines"] >= 3
        assert word["status"] == "PASS_WITH_WARNINGS"
        from docx import Document
        doc = Document(str(docx_path))
        text = "\n".join(p.text for p in doc.paragraphs)
        assert "Annual Project Review" in text
        assert len(doc.tables) == 0  # raster page: no faked native tables
        print("PASS OCR draft DOCX with explicit source marker")

        # Unified DOCX audit: default fails; --ocr compares against OCR draft and says so.
        default_audit = run([SCRIPTS / "quality_gate.py", "audit", "--pdf", pdf,
                             "--docx", docx_path], 1)
        assert "no_text_layer" in default_audit.stdout
        run([SCRIPTS / "quality_gate.py", "audit", "--pdf", pdf, "--docx", docx_path,
             "--ocr", "--out-dir", work / "audit_ocr"], 0)
        audit = json.loads((work / "audit_ocr" / "quality_report.json").read_text(encoding="utf-8"))
        assert audit["status"] == "PASS_WITH_WARNINGS"
        assert audit["ocr_draft_pages"] == [1]
        assert audit["text"]["missing_total"] == 0 and audit["text"]["extra_total"] == 0
        assert any(c["id"] == "ocr_source" for c in audit["checks"])
        text_audit = json.loads((work / "audit_ocr" / "docx_text_audit.json").read_text(encoding="utf-8"))
        assert text_audit["pages"]["page1"]["reference_text_source"] == "ocr:rapidocr_tiny"
        assert "不证明 OCR 识别无错" in text_audit["notice"]
        assert (work / "audit_ocr" / "ocr_report.json").is_file()
        print("PASS explicit audit --ocr marks OCR-derived reference")

        # PPTX audit --ocr is explicitly unsupported (never silently claims OCR).
        from pptx import Presentation
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6])
        pptx_path = work / "plain.pptx"
        prs.save(str(pptx_path))
        bad = run([SCRIPTS / "quality_gate.py", "audit", "--pptx", pptx_path, "--ocr"], 2)
        assert "暂不支持" in bad.stderr
        print("PASS explicit OCR feature guard")

        # Chinese scan draft, local-only check when a CJK font is present.
        cn_pdf, cn_lines = make_scan_fixture(work, chinese=True)
        if cn_pdf is not None:
            run([SCRIPTS / "ocr_tiny.py", cn_pdf, "--json", "--out-dir", work / "cn_ocr"], 0)
            cn = json.loads((work / "cn_ocr" / "ocr_report.json").read_text(encoding="utf-8"))
            cn_text = cn["pages"][0]["text"]
            assert "项目" in cn_text or "报告" in cn_text
            print("PASS Chinese scan OCR draft")
        else:
            print("SKIP Chinese font scan check (no CJK font available)")
        print("OCR TOOLS TEST PASS")


if __name__ == "__main__":
    main()
