#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Compare PDF page text against DOCX text split by explicit page breaks.

Text is NFKC-normalized with whitespace removed and compared as a character
multiset per page, matching the existing audit_text.py policy.

Usage:
  python audit_docx_text.py <pdf> <docx> [--pages 1-3,5] [--out report.json]
"""
from __future__ import annotations

import argparse
import collections
import json
import sys
import unicodedata
from pathlib import Path

try:
    import pymupdf
except ImportError as exc:  # pragma: no cover
    raise SystemExit("缺少 pymupdf；请先运行 quality_gate.py doctor 并安装 requirements.txt") from exc

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))
from audit_docx import audit_docx
from quality_gate import parse_page_spec  # shared page-spec validation


def norm(text: str) -> str:
    return "".join(ch for ch in unicodedata.normalize("NFKC", text) if not ch.isspace())


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="PDF 与 DOCX 逐页文字覆盖审计")
    parser.add_argument("pdf")
    parser.add_argument("docx")
    parser.add_argument("--pages", help="1-based，如 1-3,5；默认全部 PDF 页")
    parser.add_argument("--out", help="逐页审计 JSON 输出路径")
    parser.add_argument("--ocr-draft", action="store_true",
                        help="可选：无原生文本页改用本地 RapidOCR tiny 草稿比对（不是原生文本层，须人工核对）")
    args = parser.parse_args(argv)
    pdf_path = Path(args.pdf).resolve()
    docx_path = Path(args.docx).resolve()
    if not pdf_path.is_file():
        print("ERROR: 找不到 PDF：%s" % pdf_path, file=sys.stderr)
        return 2
    if not docx_path.is_file():
        print("ERROR: 找不到 DOCX：%s" % docx_path, file=sys.stderr)
        return 2
    try:
        doc = pymupdf.open(str(pdf_path))
    except Exception as exc:
        print("ERROR: 无法打开 PDF：%s" % exc, file=sys.stderr)
        return 2
    try:
        try:
            meta = audit_docx(docx_path)
        except Exception as exc:
            print("ERROR: 无法审计 DOCX：%s" % exc, file=sys.stderr)
            return 1
        docx_pages = [norm(part) for part in meta["per_page_text"]]
        if len(docx_pages) < len(doc):
            print("ERROR: DOCX 分页数(%d) 少于 PDF 页数(%d)；转换可能缺少页分隔。"
                  % (len(docx_pages), len(doc)), file=sys.stderr)
            return 1
        explicit_docx_pages = meta.get("page_breaks", 0) + 1
        if explicit_docx_pages != len(doc):
            print("ERROR: DOCX 显式分页数(%d) 与 PDF 页数(%d)不一致；逐页文字比对无法可靠对齐。"
                  % (explicit_docx_pages, len(doc)), file=sys.stderr)
            return 1
        try:
            pages = parse_page_spec(args.pages, len(doc))
        except Exception as exc:
            print("ERROR: %s" % exc, file=sys.stderr)
            return 2
        ocr_draft_pages = []
        ocr_engine = None
        if args.ocr_draft and len(docx_pages) == len(doc):
            from ocr_tiny import OCRUnavailable, _engine, _page_text_lines
            import numpy as np
            try:
                ocr_engine = _engine()
            except OCRUnavailable as exc:
                print("ERROR: --ocr-draft 不可用：%s" % exc, file=sys.stderr)
                return 2
        out = {}
        errors = []
        missing_total = extra_total = 0
        for page_no in pages:
            page = doc[page_no - 1]
            src_raw = page.get_text("text")
            src_mode = "pdf_text_layer"
            if not norm(src_raw) and args.ocr_draft:
                try:
                    pix = page.get_pixmap(dpi=180, alpha=False)
                    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)[:,:,:3][:,:,::-1]
                    txts, _, _ = _page_text_lines(ocr_engine(arr))
                    src_raw = "\n".join(txts)
                    src_mode = "ocr:rapidocr_tiny"
                    ocr_draft_pages.append(page_no)
                except Exception as exc:
                    print("ERROR: 第 %d 页 OCR 草稿审计失败：%s" % (page_no, exc), file=sys.stderr)
                    return 2
            src = norm(src_raw)
            dst = docx_pages[page_no - 1] if page_no - 1 < len(docx_pages) else ""
            cs, ct = collections.Counter(src), collections.Counter(dst)
            missing, extra = cs - ct, ct - cs
            m_total, e_total = sum(missing.values()), sum(extra.values())
            missing_total += m_total
            extra_total += e_total
            out["page%d" % page_no] = {
                "pdf_chars": len(src), "docx_chars": len(dst),
                "reference_text_source": src_mode,
                "missing_chars": dict(missing), "extra_chars": dict(extra),
            }
            print("page%d ref=%d(%s) docx=%d missing=%d extra=%d" % (
                page_no, len(src), src_mode, len(dst), m_total, e_total))
            if missing or extra:
                print("  missing", dict(missing), "extra", dict(extra))
                errors.append(page_no)
        if args.out:
            path = Path(args.out).resolve()
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(json.dumps({
                "pages": out, "pages_checked": pages, "failed_pages": errors,
                "missing_total": missing_total, "extra_total": extra_total,
                "ocr_draft_pages": ocr_draft_pages,
                "notice": ("含 OCR 草稿基准页：只证明 DOCX 与 OCR 草稿转录一致，不证明 OCR 识别无错；须人工核对。" if ocr_draft_pages else "基准为 PDF 原生文本层。"),
            }, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print("error_pages", errors)
        return 1 if errors else 0
    finally:
        doc.close()


if __name__ == "__main__":
    raise SystemExit(main())
