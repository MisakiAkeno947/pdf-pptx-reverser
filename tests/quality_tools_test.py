# -*- coding: utf-8 -*-
"""v0.1.1 regression tests: no PowerPoint, no network, fully synthetic fixtures."""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent))
from fixture_factory import _clean_compat, build_pack

ROOT = Path(__file__).resolve().parent.parent
GATE = ROOT / "skill" / "scripts" / "quality_gate.py"
sys.path.insert(0, str(ROOT / "skill" / "scripts"))
import quality_gate as qg
def invoke(args, expected):
    command = [sys.executable, "-X", "utf8", str(GATE), *map(str, args)]
    result = subprocess.run(
        command, cwd=str(ROOT), stdout=subprocess.PIPE, stderr=subprocess.PIPE,
        text=True, encoding="utf-8", errors="replace",
    )
    if result.returncode != expected:
        raise AssertionError(
            "exit %s != %s for %s\nSTDOUT:\n%s\nSTDERR:\n%s" % (
                result.returncode, expected, " ".join(map(str, args)),
                result.stdout[-3000:], result.stderr[-1500:])
        )
    return result


def json_call(args, expected):
    result = invoke([*args, "--json"], expected)
    try:
        return json.loads(result.stdout)
    except json.JSONDecodeError as exc:
        raise AssertionError("stdout is not pure JSON:\n" + result.stdout[-3000:]) from exc


def issue_codes(report):
    return {item["code"] for item in report.get("issues", [])}


def find_shape_with_text(prs, text):
    for slide in prs.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.text_frame.text == text:
                return shape
    raise AssertionError("shape text not found: " + text)


def main():
    with tempfile.TemporaryDirectory(prefix="pdfpptx-quality-test-") as td:
        work = Path(td)
        pack = build_pack(work / "pack")
        pdf16 = Path(pack["files"]["editable_16x9"]["pdf"])
        pptx16 = Path(pack["files"]["editable_16x9"]["pptx"])
        pdf43 = Path(pack["files"]["editable_4x3"]["pdf"])
        pptx43 = Path(pack["files"]["editable_4x3"]["pptx"])
        scan_pdf = Path(pack["files"]["scanned"]["pdf"])
        scan_pptx = Path(pack["files"]["scanned"]["pptx"])

        # 1. doctor is machine-readable and does not require heavy failure paths.
        doctor = json_call(["doctor"], 0)
        assert doctor["overall"] in ("OK", "OK_WITH_WARNINGS")
        ids = {check["id"] for check in doctor["checks"]}
        for required in ("python", "dependency:pymupdf", "dependency:python-pptx",
                         "exporter:ppt-master-comfyui", "renderer:powerpoint-com"):
            assert required in ids, required
        many_pages = {
            "status": "FAIL", "scope": "pdf_and_pptx", "tool_version": "test",
            "checks": [], "issues": [
                {"severity": "fail", "code": "no_text_layer", "page": page,
                 "message": "page %d has no text layer" % page}
                for page in (1, 2, 3, 4, 5, 6)
            ],
        }
        grouped_text = qg.format_audit_human(many_pages)
        assert "（第 1-6 页）" in grouped_text
        assert "共 6 条" in grouped_text
        print("PASS doctor")

        # 2. Editable-good fixtures pass full static audit and leave evidence.
        for label, pdf, pptx, expected_slides, expected_tables, expected_size in (
            ("16x9", pdf16, pptx16, 4, 1, None),
            ("4x3", pdf43, pptx43, 1, 0, (10.0, 7.5)),
        ):
            evidence = work / "evidence" / label
            report = json_call(
                ["audit", "--pdf", pdf, "--pptx", pptx, "--out-dir", evidence], 0)
            assert report["status"] == "PASS", (label, report["status"], report["issues"])
            assert report["scope"] == "pdf_and_pptx"
            assert report["text"]["missing_total"] == 0
            assert report["text"]["extra_total"] == 0
            assert report["text"]["failed_pages"] == []
            assert report["preflight"]["no_text_pages"] == []
            assert report["deck"]["slides"] == expected_slides
            assert report["deck"]["tables"] == expected_tables
            assert report["deck"]["notes_parts"] == []
            assert report["deck"]["placeholders"] == []
            assert report["deck"]["gradient_text_runs"] == 0
            assert report["compatibility"]["baseline_2007_clean"] is True
            if expected_size:
                assert abs(report["deck"]["size_in"][0] - expected_size[0]) < 0.01
                assert abs(report["deck"]["size_in"][1] - expected_size[1]) < 0.01
            for name in ("quality_report.json", "quality_report.txt", "preflight.json",
                         "text_audit.json", "deck_audit.json", "compat_audit.json"):
                assert (evidence / name).is_file(), (label, name)
        print("PASS editable 16:9 and 4:3 audits")

        # Reusing --out-dir must not leave evidence from a previous run behind.
        reused = work / "evidence" / "reused"
        json_call(
            ["audit", "--pdf", pdf16, "--pptx", pptx16, "--out-dir", reused], 0)
        assert (reused / "text_audit.json").is_file()
        assert (reused / "preflight.json").is_file()
        (reused / "user_note.txt").write_text("keep me", encoding="utf-8")
        structure_only = json_call(
            ["audit", "--pptx", pptx16, "--out-dir", reused], 0)
        assert structure_only["scope"] == "pptx_only"
        assert not (reused / "text_audit.json").exists()
        assert not (reused / "preflight.json").exists()
        assert (reused / "user_note.txt").read_text(encoding="utf-8") == "keep me"
        json_call(["preflight", "--pdf", pdf16, "--out-dir", reused], 0)
        assert not (reused / "quality_report.json").exists()
        assert (reused / "preflight_report.json").is_file()
        assert (reused / "user_note.txt").is_file()
        print("PASS evidence-dir reuse cleanup")

        # 3. Scanned pages are called out; explicit override downgrades only that gate.
        pre = json_call(["preflight", "--pdf", scan_pdf], 1)
        assert pre["status"] == "FAIL" and pre["no_text_pages"] == [1]
        assert "no_text_layer" in issue_codes(pre)
        accepted = json_call(
            ["preflight", "--pdf", scan_pdf, "--allow-empty-text-pages"], 0)
        assert accepted["status"] == "PASS_WITH_WARNINGS"
        assert accepted["no_text_pages"] == [1]
        scan_audit = json_call(["audit", "--pdf", scan_pdf, "--pptx", scan_pptx], 1)
        assert scan_audit["status"] == "FAIL"
        assert "no_text_layer" in issue_codes(scan_audit)
        accepted_audit = json_call(
            ["audit", "--pdf", scan_pdf, "--pptx", scan_pptx,
             "--allow-empty-text-pages"], 0)
        assert accepted_audit["status"] == "PASS_WITH_WARNINGS"
        assert "no_text_layer" in issue_codes(accepted_audit)
        assert "large_picture_no_text" in issue_codes(accepted_audit)
        mismatch = json_call(["audit", "--pdf", pdf43, "--pptx", pptx16], 1)
        assert "page_count_mismatch" in issue_codes(mismatch)
        bad_range = invoke(
            ["preflight", "--pdf", pdf16, "--pages", "99", "--json"], 2)
        assert "超出范围" in bad_range.stderr
        broken_pdf = work / "broken.pdf"
        broken_pdf.write_bytes(b"this is not a PDF")
        broken = invoke(["preflight", "--pdf", broken_pdf, "--json"], 2)
        assert "无法打开 PDF" in broken.stderr
        print("PASS scan preflight")

        # 4. Removing source text is caught by the unified text-coverage check.
        bad_text = work / "bad_missing_text.pptx"
        shutil.copyfile(pptx16, bad_text)
        prs = Presentation(str(bad_text))
        shape = find_shape_with_text(prs, "Revenue grew steadily")
        shape.text_frame.text = "Revenue grew"
        prs.save(str(bad_text))
        _clean_compat(bad_text)
        bad_report = json_call(["audit", "--pdf", pdf16, "--pptx", bad_text], 1)
        assert bad_report["status"] == "FAIL"
        assert "text_missing" in issue_codes(bad_report)
        assert any(item.get("page") == 1 for item in bad_report["issues"]
                   if item["code"] == "text_missing")
        print("PASS missing-text detection")

        # 5. A lingering native-table placeholder is a hard failure.
        bad_placeholder = work / "bad_placeholder.pptx"
        shutil.copyfile(pptx16, bad_placeholder)
        prs = Presentation(str(bad_placeholder))
        leftover = prs.slides[0].shapes.add_textbox(
            Inches(0.1), Inches(0.1), Inches(0.5), Inches(0.3))
        leftover.name = "p1-native-table-slot"
        prs.save(str(bad_placeholder))
        _clean_compat(bad_placeholder)
        placeholder_report = json_call(["audit", "--pptx", bad_placeholder], 1)
        assert placeholder_report["scope"] == "pptx_only"
        assert "table_placeholder" in issue_codes(placeholder_report)
        print("PASS placeholder detection")

        # 6. Added notes must fail the object gate even without a PDF.
        bad_notes = work / "bad_notes.pptx"
        shutil.copyfile(pptx16, bad_notes)
        prs = Presentation(str(bad_notes))
        prs.slides[0].notes_slide.notes_text_frame.text = "internal review note"
        prs.save(str(bad_notes))
        _clean_compat(bad_notes)
        notes_report = json_call(["audit", "--pptx", bad_notes], 1)
        assert "notes_present" in issue_codes(notes_report)
        print("PASS notes detection")

        # 7. Raw python-pptx metadata triggers the 2007 baseline failure.
        raw = work / "raw_compat.pptx"
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(0.6))
        box.text_frame.text = "Compat probe"
        prs.save(str(raw))
        compat_report = json_call(["audit", "--pptx", raw], 1)
        assert "compat_2007_baseline" in issue_codes(compat_report)
        print("PASS compatibility failure detection")

        # 8. Missing companion exporter is reported before import, with a clear path.
        env = os.environ.copy()
        env["PPT_MASTER_SKILL_DIR"] = str(work / "missing-ppt-master-comfyui")
        missing = subprocess.run(
            [sys.executable, "-X", "utf8",
             str(ROOT / "skill" / "scripts" / "export_pptx_local.py"), "--help"],
            cwd=str(ROOT), env=env, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, encoding="utf-8", errors="replace",
        )
        assert missing.returncode == 1
        assert "exporter is not available" in missing.stderr
        assert "missing-ppt-master-comfyui" in missing.stderr
        print("PASS missing-exporter diagnostic")

        print("QUALITY TOOLS TEST PASS")


if __name__ == "__main__":
    main()
