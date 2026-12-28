#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Unified static audit for the PDF → DOCX route (called via quality_gate.py)."""
from __future__ import annotations

import json
import tempfile
from pathlib import Path


def command_audit_docx(args) -> int:
    from quality_gate import (
        GateError, SCHEMA_VERSION, has_status, preflight_pdf, prepare_evidence_dir,
        run_helper, sha256_file, utc_now, tool_version,
    )

    docx_path = Path(args.docx).resolve()
    if not docx_path.is_file():
        raise GateError("找不到 DOCX：%s" % args.docx)
    pdf_path = None
    if args.pdf:
        pdf_path = Path(args.pdf).resolve()
        if not pdf_path.is_file():
            raise GateError("找不到 PDF：%s" % args.pdf)
    elif args.pages:
        raise GateError("--pages 只能和 --pdf 一起使用")

    try:
        import pymupdf
    except ImportError as exc:
        raise GateError("缺少 pymupdf；请先运行 doctor 并安装 requirements.txt") from exc

    checks, issues, subreports = [], [], {}

    def add_check(check_id, label, status, detail):
        checks.append({"id": check_id, "label": label, "status": status, "detail": detail})

    def add_issue(severity, code, message, page=None):
        item = {"severity": severity, "code": code, "message": message}
        if page is not None:
            item["page"] = page
        issues.append(item)

    # --- DOCX structure audit ---
    with tempfile.TemporaryDirectory(prefix="pdfdocx-gate-") as td:
        audit_file = Path(td) / "audit.json"
        result = run_helper("audit_docx.py", [docx_path, "--out", audit_file])
        if result["returncode"] != 0 or not audit_file.is_file():
            raise GateError("无法审计 DOCX：%s" % (result["stderr"][-600:] or "audit_docx.py 失败"))
        docx = json.loads(audit_file.read_text(encoding="utf-8"))
    subreports["docx_audit"] = docx
    docx_pages = len(docx["per_page_text"])
    add_check(
        "docx_structure", "DOCX 结构审计", "pass",
        "分页 %d；段落 %d；原生表 %d；图片 %d；合并标记 %d"
        % (docx_pages, docx["nonempty_paragraphs"], docx["tables"],
           docx["pictures"], docx["merged_cell_markers"]),
    )
    if docx["has_merged_tables"]:
        add_issue("warn", "docx_merged_table",
                  "DOCX 中存在合并表格标记；简单 DOCX 路线不承诺复杂合并表格，请人工核对。")

    threshold = max(0, args.low_text_threshold)
    pdf_pages = pages = preflight = text_summary = None
    if pdf_path:
        try:
            with pymupdf.open(str(pdf_path)) as doc:
                pdf_pages = len(doc)
        except Exception as exc:
            raise GateError("无法打开 PDF（文件可能损坏或不是 PDF）：%s" % exc) from exc
        from quality_gate import parse_page_spec
        pages = parse_page_spec(args.pages, pdf_pages)
        if pdf_pages == docx_pages:
            add_check("page_count", "PDF/DOCX 页数", "pass",
                      "PDF %d 页 = DOCX %d 页" % (pdf_pages, docx_pages))
        else:
            add_check("page_count", "PDF/DOCX 页数", "fail",
                      "PDF %d 页 ≠ DOCX %d 页；逐页文本比对未运行" % (pdf_pages, docx_pages))
            add_issue("fail", "page_count_mismatch",
                      "PDF 有 %d 页，DOCX 有 %d 页；页数不一致，逐页文本比对未运行。"
                      % (pdf_pages, docx_pages))
        preflight = preflight_pdf(pdf_path, pages, threshold, args.allow_empty_text_pages)
        ocr_requested = bool(getattr(args, "ocr", False))
        if ocr_requested:
            from quality_gate import OCRUnavailableError, apply_ocr_to_preflight
            try:
                ocr_report = apply_ocr_to_preflight(pdf_path, pages, preflight)
            except OCRUnavailableError as exc:
                raise GateError("--ocr 分支不可用：%s" % exc) from exc
            if ocr_report is not None:
                subreports["ocr_report"] = ocr_report
                add_issue("warn", "ocr_draft_basis",
                          "本次 DOCX 文字覆盖的基准含 OCR 草稿页 %s：只证明 DOCX 与 OCR 结果转录一致，不证明 OCR 识别无错，须人工核对。"
                          % ocr_report["selected_pages"])
                add_check("ocr_source", "OCR 草稿来源", "warn",
                          "RapidOCR PP-OCRv6 tiny（本地）；草稿页 %s；不是 PDF 原生文本层。" % ocr_report["selected_pages"])
        subreports["preflight"] = preflight
        issues.extend(preflight["issues"])
        pf_status = "fail" if preflight["status"] == "fail" else (
            "warn" if has_status(preflight["issues"], "warn") else "pass")
        add_check("pdf_text_layer", "PDF 文本层/扫描件预检", pf_status,
                  "无文本页 %s；低文本页 %s（阈值 %d）" % (
                      preflight["no_text_pages"] or "无",
                      preflight["low_text_pages"] or "无", threshold))
        if pdf_pages != docx_pages:
            add_check("text_coverage", "PDF→DOCX 文字覆盖", "skip",
                      "页数不一致，未运行逐页文本比对")
        else:
            empty_pages = set(preflight["no_text_pages"]) & set(pages)
            if ocr_requested:
                # With explicit --ocr, no-text pages are compared against the
                # RapidOCR tiny draft (marked as OCR-sourced, not native text).
                pages_to_check = list(pages)
            else:
                pages_to_check = [p for p in pages if p not in empty_pages]
            if not pages_to_check:
                add_check("text_coverage", "PDF→DOCX 文字覆盖", "skip",
                          "所选页均没有可提取文本层，未做字符比对")
                text_summary = {"pages_checked": [], "missing_total": 0, "extra_total": 0,
                                "failed_pages": [], "pages_skipped_no_text": sorted(empty_pages)}
            else:
                with tempfile.TemporaryDirectory(prefix="pdfdocx-gate-") as td:
                    text_file = Path(td) / "text.json"
                    page_spec = ",".join(map(str, pages_to_check))
                    text_args = [pdf_path, docx_path, "--pages", page_spec, "--out", text_file]
                    if ocr_requested:
                        text_args.append("--ocr-draft")
                    result = run_helper("audit_docx_text.py", text_args)
                    if result["returncode"] not in (0, 1) or not text_file.is_file():
                        add_check("text_coverage", "PDF→DOCX 文字覆盖", "fail",
                                  "audit_docx_text.py 失败（exit %s）" % result["returncode"])
                        add_issue("fail", "docx_text_mismatch",
                                  "DOCX 文字审计脚本失败：%s" % (result["stderr"][-500:] or "无输出"))
                        subreports["docx_text_audit"] = {"error": result["stderr"][-500:]}
                    else:
                        audit = json.loads(text_file.read_text(encoding="utf-8"))
                        subreports["docx_text_audit"] = audit
                        missing_total = int(audit.get("missing_total", 0))
                        extra_total = int(audit.get("extra_total", 0))
                        failed = audit.get("failed_pages", [])
                        for page_key, record in audit.get("pages", {}).items():
                            miss = sum(record.get("missing_chars", {}).values())
                            ext = sum(record.get("extra_chars", {}).values())
                            page_no = int(page_key.replace("page", ""))
                            if miss:
                                add_issue("fail", "docx_text_mismatch",
                                          "DOCX 少了 %d 个字符。" % miss, page=page_no)
                            if ext:
                                add_issue("fail", "docx_text_mismatch",
                                          "DOCX 多了 %d 个字符。" % ext, page=page_no)
                        text_ok = not failed and missing_total == 0 and extra_total == 0
                        add_check("text_coverage", "PDF→DOCX 文字覆盖",
                                  "pass" if text_ok else "fail",
                                  "missing=%d / extra=%d（%d 页）"
                                  % (missing_total, extra_total, len(pages_to_check)))
                        text_summary = {
                            "pages_checked": pages_to_check,
                            "pages_skipped_no_text": sorted(empty_pages),
                            "missing_total": missing_total, "extra_total": extra_total,
                            "failed_pages": failed,
                            "ocr_draft_pages": audit.get("ocr_draft_pages", []),
                            "notice": audit.get("notice"),
                        }
    else:
        add_check("page_count", "PDF/DOCX 页数", "skip", "未提供 --pdf，跳过页数比对")
        add_check("pdf_text_layer", "PDF 文本层/扫描件预检", "skip", "未提供 --pdf，跳过扫描页预检")
        add_check("text_coverage", "PDF→DOCX 文字覆盖", "skip", "未提供 --pdf，未做字符比对")

    if any(issue["severity"] == "fail" for issue in issues):
        status, exit_code = "FAIL", 1
    elif any(issue["severity"] == "warn" for issue in issues):
        status, exit_code = "PASS_WITH_WARNINGS", 0
    else:
        status, exit_code = "PASS", 0

    ocr_draft_pages = (text_summary or {}).get("ocr_draft_pages", []) if pdf_path else []
    docx_summary = {
        "format": "DOCX", "pages": docx_pages,
        "tables": docx["tables"], "pictures": docx["pictures"],
        "nonempty_paragraphs": docx["nonempty_paragraphs"],
        "merged_cell_markers": docx["merged_cell_markers"],
        "page_breaks": docx["page_breaks"],
    }
    report = {
        "schema": SCHEMA_VERSION, "command": "audit", "tool": "quality_gate",
        "tool_version": tool_version(), "generated_at": utc_now(),
        "scope": "pdf_and_docx" if pdf_path else "docx_only",
        "status": status, "exit_code": exit_code,
        "inputs": {
            "docx": {"path": str(docx_path), "bytes": docx_path.stat().st_size,
                     "sha256": sha256_file(docx_path), "pages": docx_pages},
            "pdf": ({
                "path": str(pdf_path), "bytes": pdf_path.stat().st_size,
                "sha256": sha256_file(pdf_path), "pages": pdf_pages,
                "pages_checked": pages,
            } if pdf_path else None),
        },
        "preflight": ({
            "pages_checked": preflight["pages_checked"],
            "no_text_pages": preflight["no_text_pages"],
            "low_text_pages": preflight["low_text_pages"],
            "page_text_chars": preflight["page_text_chars"],
            "low_text_threshold": threshold,
            "allow_empty_text_pages": args.allow_empty_text_pages,
        } if preflight else None),
        "text": text_summary,
        "deck": docx_summary,
        "compatibility": {"docx_structure": docx_summary},
        "ocr_draft_pages": ocr_draft_pages,
        "checks": checks, "issues": issues,
        "not_covered": [
            "Word 实际打开与逐页渲染",
            "复杂版式/分页/标题样式与字体替换目视核对",
            "复杂合并表格转换",
            "Word 实际打开与目视核对 OCR 草稿的识别正确性；OCR 仅证明 DOCX 与草稿转录一致",
        ],
    }
    if args.out_dir:
        out_dir = prepare_evidence_dir(args.out_dir)
        evidence_files = ["quality_report.json", "quality_report.txt"]
        for key, filename in (
            ("preflight", "preflight.json"), ("docx_audit", "docx_audit.json"),
            ("docx_text_audit", "docx_text_audit.json"),
            ("ocr_report", "ocr_report.json"),
        ):
            if key in subreports:
                (out_dir / filename).write_text(
                    json.dumps(subreports[key], ensure_ascii=False, indent=2) + "\n",
                    encoding="utf-8")
                evidence_files.append(filename)
        report["evidence_dir"] = str(out_dir)
        report["evidence_files"] = evidence_files
        human = format_docx_audit_human(report)
        (out_dir / "quality_report.json").write_text(
            json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        (out_dir / "quality_report.txt").write_text(human + "\n", encoding="utf-8")
    else:
        human = format_docx_audit_human(report)
    print(json.dumps(report, ensure_ascii=False, indent=2) if args.json else human)
    return exit_code


def format_docx_audit_human(report: dict) -> str:
    scope = report.get("scope", "")
    scope_cn = "PDF + DOCX" if scope == "pdf_and_docx" else "仅 DOCX（未比对 PDF 文本）"
    lines = [
        "PDF→DOCX（Word）静态质量检查  |  结果：%s" % report["status"],
        "范围：%s · 工具版本 %s" % (scope_cn, report.get("tool_version", "unknown")),
    ]
    for check in report.get("checks", []):
        lines.append("[%s] %s: %s" % (
            check["status"].upper(), check["label"], check["detail"]))
    if report.get("issues"):
        lines.append("问题 / 提醒：")
        for issue in report["issues"]:
            page = ("（第 %s 页）" % issue["page"]) if "page" in issue else ""
            lines.append("  - [%s] %s%s: %s" % (
                issue["severity"].upper(), issue["code"], page, issue["message"]))
    else:
        lines.append("问题 / 提醒：无")
    lines.append("未覆盖：Word 实际打开与逐页渲染、复杂版式/分页/字体目视核对" +
                 ("；本次含 OCR 草稿页，只证明转录一致，不证明识别无错。" if report.get("ocr_draft_pages") else "。"))
    if report.get("evidence_dir"):
        lines.append("证据目录：%s" % report["evidence_dir"])
    return "\n".join(lines)
