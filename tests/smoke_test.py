# -*- coding: utf-8 -*-
"""End-to-end smoke test for the reusable helpers (stdlib + python-pptx + pymupdf).

Run: python tests/smoke_test.py
It builds a tiny synthetic one-page PDF and PPTX in a temp directory and
exercises: pdf_probe -> audit_text -> native_tables insert/verify ->
table_height_check -> manifest make/verify.
"""
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

import pymupdf as fitz
from pptx import Presentation
from pptx.util import Inches

HERE = Path(__file__).resolve().parent
REPO = HERE.parent
SC = REPO / "skill" / "scripts"
PY = sys.executable


def run(*args, expect=0):
    print("+", " ".join(str(a) for a in args))
    p = subprocess.run([PY, "-X", "utf8", *map(str, args)], capture_output=True, text=True, encoding="utf-8")
    if p.stdout: print(p.stdout[-1200:])
    if p.stderr: print(p.stderr[-1200:])
    if p.returncode != expect:
        raise SystemExit("subprocess failed (%d), expected %d" % (p.returncode, expect))
    return p


def main():
    with tempfile.TemporaryDirectory(prefix="pdfpptx-smoke-") as td:
        t = Path(td)
        # 1. synthetic PDF
        pdf = t / "in.pdf"
        doc = fitz.open(); page = doc.new_page(width=960, height=540)
        page.insert_text((50, 100), "Editable title", fontsize=24, fontname="helv")
        page.insert_text((50, 140), "Hello 2026", fontsize=12, fontname="helv")
        doc.save(pdf); doc.close()
        # 2. pdf_probe
        out = t / "ana"
        run(SC / "pdf_probe.py", pdf, 1, 1, out)
        assert (out / "page01.png").is_file() and "Editable title" in (out / "page01.txt").read_text(encoding="utf-8")
        # 3. PPTX with exactly the same normalized text
        pptx = t / "same.pptx"
        prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
        s = prs.slides.add_slide(prs.slide_layouts[6])
        tb = s.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(8), Inches(1))
        tb.text_frame.text = "Editable title Hello 2026"
        prs.save(pptx)
        run(SC / "audit_text.py", pdf, pptx, 1, 1, "--out", t / "audit.json")
        # 4. native table helper: raw with placeholder
        raw = t / "raw.pptx"; final = t / "final.pptx"; payload = t / "payload.json"
        prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
        s = prs.slides.add_slide(prs.slide_layouts[6])
        ph = s.shapes.add_shape(1, Inches(50 / 72), Inches(200 / 72), Inches(300 / 72), Inches(100 / 72))
        ph.name = "p1-native-table-slot"
        prs.save(raw)
        STYLE = {"fill": "#5B9BD5", "font": "Microsoft YaHei", "ea": "Microsoft YaHei", "size": 12.0,
                 "bold": True, "color": "#FFFFFF", "align": "center", "margins": [0.8, 0.8, 0.1, 0.1]}
        payload.write_text(json.dumps({"tables": [{
            "page": 1, "name": "p1_demo", "bbox_pt": [50, 200, 350, 300],
            "column_widths_pt": [150, 150], "row_heights_pt": [50, 50],
            "header_rows": 1, "merges": [], "cells": [["A", "B"], ["1", "2"]],
            "style": {"header": STYLE, "body": dict(STYLE, fill="#EAEFF7", color="#000000", bold=False)}
        }]}, ensure_ascii=False), encoding="utf-8")
        run(SC / "native_tables.py", "insert", raw, payload, final)
        run(SC / "native_tables.py", "verify", final, payload, "--out", t / "verify.json", "--forbid-placeholders")
        # 5. COM-style metrics parser
        metrics = t / "metrics.txt"
        metrics.write_text("slides=1\ntable p1_demo top=200 height=100 left=50 width=300\nrows=2 cols=2\nheights=50,50\n", encoding="utf-8")
        run(SC / "table_height_check.py", metrics, payload, "--out", t / "heights.json")
        # 5b. python-pptx default template carries p14 creationId metadata: audit
        # flags it (expected exit 1), --fix removes only affected extLst, then clean.
        run(SC / "compat_audit.py", final, "--out", t / "compat_audit_before.json", expect=1)
        cleaned = t / "final_clean.pptx"
        run(SC / "compat_audit.py", final, "--fix", cleaned, "--out", t / "compat_audit_fixed.json")
        run(SC / "compat_audit.py", cleaned)
        assert json.loads((t / "heights.json").read_text(encoding="utf-8"))["all_ok"] is True
        # 6. manifest make/verify
        pack = t / "pack"; pack.mkdir()
        (pack / "a.txt").write_text("alpha", encoding="utf-8")
        (pack / "b.bin").write_bytes(b"123456")
        run(SC / "manifest.py", "make", pack, "--out", "manifest_sha256.txt")
        run(SC / "manifest.py", "verify", pack, "manifest_sha256.txt")
        print("SMOKE TEST PASS")


if __name__ == "__main__":
    main()
