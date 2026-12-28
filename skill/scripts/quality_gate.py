#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""v0.3.0 quality tools: environment doctor, scan preflight, static audit, optional OCR draft.

This entry point orchestrates the existing helpers; it does not replace the
full delivery gates (PowerPoint rendering, COM row heights, visual review,
or old-page regression).
"""
from __future__ import annotations

import argparse
import datetime
import hashlib
import importlib
import importlib.metadata
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPTS_DIR.parent.parent
REPO_ROOT_STR = str(REPO_ROOT)
if REPO_ROOT_STR not in sys.path:
    sys.path.insert(0, REPO_ROOT_STR)
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

MIN_PYTHON = (3, 12)
LOW_TEXT_DEFAULT = 10
FULL_PAGE_PICTURE_PCT = 95.0
SCHEMA_VERSION = 1

NOT_COVERED = [
    "PowerPoint / Word 实际打开与逐页渲染",
    "原生表 COM 行高/框体实测",
    "目视版式保真与字体缺失检查",
    "旧页回归（需要 baseline 与旧渲染图）",
    ".ppt 往返实机验证",
]

QUALITY_GATE_EVIDENCE_FILES = (
    "quality_report.json", "quality_report.txt",
    "preflight_report.json", "preflight_report.txt",
    "preflight.json", "text_audit.json", "deck_audit.json", "compat_audit.json",
    "docx_audit.json", "docx_text_audit.json",
)

REQ_IMPORTS = {
    "pymupdf": "pymupdf",
    "pillow": "PIL",
    "python-pptx": "pptx",
    "python-docx": "docx",
    "lxml": "lxml",
    "numpy": "numpy",
}

OPTIONAL_OCR_IMPORTS = {
    "rapidocr": "rapidocr",
    "onnxruntime": "onnxruntime",
}

ISSUE_LABELS = {
    "no_text_layer": "没有可提取文本层，需要 OCR 或显式接受纯图片页",
    "low_text_layer": "文本字符很少，请人工核对是否有未识别文字",
    "text_missing": "文字比 PDF 少，存在缺失字符",
    "text_extra": "文字比 PDF 多，存在多余字符",
    "text_audit_error": "文本审计脚本执行失败",
    "object_audit_error": "对象审计脚本执行失败",
    "compat_audit_error": "兼容性审计脚本执行失败",
    "page_count_mismatch": "PDF 与 PPTX/DOCX 页数不一致",
    "docx_text_mismatch": "DOCX 文字与 PDF 不一致",
    "notes_present": "存在备注，交付要求 notes=0",
    "table_placeholder": "仍有原生表占位 shape",
    "gradient_text_run": "存在渐变文字，需人工核对实际渲染与兼容性",
    "large_picture_no_text": "大面积图片且无原生文字/表格，请核对是否整页截图",
    "compat_2007_baseline": "OOXML 2007 静态基线未通过，可先用 --fix 生成清理版并重验",
}


class GateError(Exception):
    """A usage or prerequisite problem (exit code 2)."""


def utc_now() -> str:
    return datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds")


def tool_version() -> str:
    try:
        return json.loads((REPO_ROOT / "package.json").read_text(encoding="utf-8"))["version"]
    except Exception:
        return "unknown"


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def write_json(path: Path, data) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def prepare_evidence_dir(path: str) -> Path:
    """Create a dedicated run directory, removing only this tool's old artifacts."""
    out_dir = Path(path).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    for name in QUALITY_GATE_EVIDENCE_FILES:
        old = out_dir / name
        if old.is_file():
            old.unlink()
    return out_dir


def read_pinned_requirements() -> dict:
    """Return {normalized distribution name: pinned version} from requirements.txt."""
    pins = {}
    try:
        lines = (REPO_ROOT / "requirements.txt").read_text(encoding="utf-8").splitlines()
    except OSError:
        return pins
    for line in lines:
        clean = line.split("#", 1)[0].strip()
        if not clean:
            continue
        match = re.match(r"^([A-Za-z0-9_.-]+)(?:\[[^\]]+\])?==([^\s;]+)", clean)
        if match:
            pins[match.group(1).lower()] = match.group(2)
    return pins


def has_status(issues, severity: str) -> bool:
    return any(item.get("severity") == severity for item in issues)


def compact_page_list(pages: list[int]) -> str:
    """[1,2,3,5,6] -> '1-3,5-6' for a compact human summary."""
    if not pages:
        return ""
    values = sorted(set(pages))
    ranges = []
    start = previous = values[0]
    for page in values[1:]:
        if page == previous + 1:
            previous = page
            continue
        ranges.append(str(start) if start == previous else "%d-%d" % (start, previous))
        start = previous = page
    ranges.append(str(start) if start == previous else "%d-%d" % (start, previous))
    return ",".join(ranges)


def format_issue_lines(issues: list[dict], limit: int = 24) -> list[str]:
    """Group repeated page issues for the human summary; JSON keeps every issue."""
    if not issues:
        return ["问题 / 提醒：无"]
    grouped = {}
    for issue in issues:
        key = (issue.get("severity", "fail"), issue.get("code", "issue"))
        group = grouped.setdefault(key, {"pages": [], "messages": []})
        if issue.get("page") is not None:
            group["pages"].append(issue["page"])
        group["messages"].append(issue.get("message", ""))
    lines = ["问题 / 提醒："]
    for index, ((severity, code), group) in enumerate(grouped.items()):
        if index >= limit:
            lines.append("  - 还有 %d 组问题，详见 JSON 报告。" % (len(grouped) - limit))
            break
        pages = compact_page_list(group["pages"])
        page_text = ("（第 %s 页）" % pages) if pages else ""
        if len(group["messages"]) == 1:
            detail = group["messages"][0]
        else:
            detail = "%s（共 %d 条，详见 JSON）" % (
                ISSUE_LABELS.get(code, group["messages"][0]), len(group["messages"]))
        lines.append("  - [%s] %s%s: %s" % (
            severity.upper(), code, page_text, detail))
    return lines


def run_helper(script: str, args: list) -> dict:
    command = [sys.executable, "-X", "utf8", str(SCRIPTS_DIR / script), *map(str, args)]
    completed = subprocess.run(
        command,
        cwd=str(REPO_ROOT),
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    return {
        "command": command,
        "returncode": completed.returncode,
        "stdout": completed.stdout,
        "stderr": completed.stderr.strip(),
    }


# ---------------------------------------------------------------------------
# doctor


def powerpoint_com_registered() -> bool | None:
    if os.name != "nt":
        return None
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application"):
            return True
    except OSError:
        return False


def find_libreoffice() -> str | None:
    for name in ("soffice", "soffice.com", "soffice.exe"):
        found = shutil.which(name)
        if found:
            return found
    return None


def build_doctor_report() -> dict:
    checks = []

    def add(check_id, label, status, message):
        checks.append({
            "id": check_id,
            "label": label,
            "status": status,
            "message": message,
        })

    pyver = sys.version_info[:3]
    pyver_text = platform.python_version()
    if pyver >= MIN_PYTHON:
        add("python", "Python", "pass", "%s（要求 ≥ %s）" % (
            pyver_text, ".".join(map(str, MIN_PYTHON))))
    else:
        add("python", "Python", "fail", "%s 过旧；锁定依赖要求 ≥ %s" % (
            pyver_text, ".".join(map(str, MIN_PYTHON))))

    pins = read_pinned_requirements()
    if pins:
        add("requirements-file", "requirements.txt", "pass",
            "发现 %d 个精确锁定版本" % len(pins))
    else:
        add("requirements-file", "requirements.txt", "warn",
            "未发现精确锁定版本；建议从仓库 requirements.txt 安装")

    for dist_name, import_name in REQ_IMPORTS.items():
        check_id = "dependency:" + dist_name
        label = dist_name
        try:
            importlib.import_module(import_name)
            try:
                installed = importlib.metadata.version(dist_name)
            except importlib.metadata.PackageNotFoundError:
                installed = "未知版本"
        except Exception as exc:
            add(check_id, label, "fail", "导入失败：%s: %s" % (type(exc).__name__, exc))
            continue
        pinned = pins.get(dist_name)
        if pinned and installed != pinned:
            add(check_id, label, "warn",
                "已安装 %s；requirements.txt 锁定 %s" % (installed, pinned))
        elif pinned:
            add(check_id, label, "pass", "%s（与锁定版本一致）" % installed)
        else:
            add(check_id, label, "pass", installed)

    required_scripts = [
        "quality_gate.py", "pdf_probe.py", "audit_text.py", "audit_deck.py",
        "compat_audit.py", "native_tables.py", "export_pptx_local.py",
        "render_powerpoint_slides.ps1", "pdf_to_docx.py", "audit_docx.py",
        "audit_docx_text.py", "ocr_tiny.py",
    ]
    missing_scripts = [name for name in required_scripts if not (SCRIPTS_DIR / name).is_file()]
    if missing_scripts:
        add("bundle", "质检脚本", "fail", "缺少：" + ", ".join(missing_scripts))
    else:
        add("bundle", "质检脚本", "pass", "核心 helper 均在 skill/scripts/")

    # OCR is an explicit, optional branch: missing deps never fail the base install.
    try:
        from ocr_tiny import RAPIDOCR_VERSION, model_status, runtime_status
        ocr_runtime = runtime_status()
        ocr_models = model_status()
    except Exception as exc:
        ocr_runtime = {"installed": False, "version": None, "error": str(exc)}
        ocr_models = {"ok": False, "missing_or_bad": [str(exc)], "files": []}
        RAPIDOCR_VERSION = "3.10.1"
    if not (SCRIPTS_DIR.parent / "models" / "rapidocr_tiny" / "PP-OCRv6_det_tiny.onnx").is_file():
        ocr_models = {"ok": False, "missing_or_bad": ["PP-OCRv6_det_tiny.onnx"], "files": []}
    ocr_missing = []
    for dist_name, import_name in OPTIONAL_OCR_IMPORTS.items():
        try:
            importlib.import_module(import_name)
        except Exception:
            ocr_missing.append(dist_name)
    if not ocr_runtime.get("installed"):
        add("ocr:rapidocr", "OCR（可选）", "warn",
            "未安装 RapidOCR（%s）；默认 preflight/audit/转换不依赖 OCR，只有 --ocr 需要。"
            % (ocr_runtime.get("error") or "rapidocr 不可用"))
    elif ocr_runtime.get("version") != RAPIDOCR_VERSION:
        add("ocr:rapidocr", "OCR（可选）", "warn",
            "已装 RapidOCR %s，本版按 %s 验证；只有 --ocr 需要。"
            % (ocr_runtime.get("version") or "未知", RAPIDOCR_VERSION))
    elif ocr_missing:
        add("ocr:rapidocr", "OCR（可选）", "warn",
            "RapidOCR 已装但缺少可选运行时：%s；只有 --ocr 需要。" % ", ".join(ocr_missing))
    elif not ocr_models.get("ok"):
        add("ocr:rapidocr", "OCR（可选）", "warn",
            "RapidOCR 已装但随包 tiny 模型缺失或校验失败：%s；请从仓库获取 skill/models/rapidocr_tiny/。"
            % ", ".join(ocr_models.get("missing_or_bad") or []))
    else:
        add("ocr:rapidocr", "OCR（可选，tiny）", "pass",
            "RapidOCR %s + 本地 PP-OCRv6 tiny 两模型，显式 --ocr 才用；默认路径不加载。"
            % ocr_runtime.get("version"))

    try:
        from skill_env import TESTED_PPT_MASTER_VERSION, ppt_master_status

        exporter = ppt_master_status()
    except Exception as exc:
        exporter = {
            "available": False, "configured_dir": "", "version": None,
            "tested_version": "6.10.0", "missing": [str(exc)],
        }
        TESTED_PPT_MASTER_VERSION = "6.10.0"
    if not exporter["available"]:
        add("exporter:ppt-master-comfyui", "SVG 导出器", "warn",
            "未找到完整 skill（%s）；需要导出 SVG 时安装并启用 ppt-master-comfyui，"
            "或设置 PPT_MASTER_SKILL_DIR" % exporter["configured_dir"])
    elif exporter["version"] == TESTED_PPT_MASTER_VERSION:
        add("exporter:ppt-master-comfyui", "SVG 导出器", "pass",
            "已找到 ppt-master-comfyui；版本 %s；%s" % (
                exporter["version"], exporter["configured_dir"]))
    else:
        add("exporter:ppt-master-comfyui", "SVG 导出器", "warn",
            "找到 %s；版本 %s（本版验证于 %s）。使用前重跑 SVG gate 与 PowerPoint 验收" % (
                exporter["configured_dir"], exporter["version"] or "未知",
                TESTED_PPT_MASTER_VERSION))

    com_ok = powerpoint_com_registered()
    if com_ok is True:
        add("renderer:powerpoint-com", "PowerPoint COM", "pass",
            "可见 PowerPoint.Application ProgID；本次未启动 PowerPoint（高保真渲染仍需实机验收）")
    elif com_ok is False:
        add("renderer:powerpoint-com", "PowerPoint COM", "warn",
            "未发现 PowerPoint.Application ProgID；只能在有 PowerPoint 的 Windows 环境做高保真渲染")
    else:
        add("renderer:powerpoint-com", "PowerPoint COM", "warn",
            "当前系统不是 Windows，无法使用 PowerPoint COM 高保真验收")

    lo = find_libreoffice()
    if lo:
        add("renderer:libreoffice", "LibreOffice", "pass",
            "找到 %s（仅诊断；quality_gate 不把它当作验收等级）" % lo)
    else:
        add("renderer:libreoffice", "LibreOffice", "warn",
            "未找到 soffice；没有 PowerPoint 时也缺少备用查看/渲染工具")

    if any(c["status"] == "fail" for c in checks):
        overall = "FAIL"
    elif any(c["status"] == "warn" for c in checks):
        overall = "OK_WITH_WARNINGS"
    else:
        overall = "OK"
    exit_code = 1 if overall == "FAIL" else 0
    return {
        "schema": SCHEMA_VERSION,
        "command": "doctor",
        "tool": "quality_gate",
        "tool_version": tool_version(),
        "generated_at": utc_now(),
        "platform": {
            "system": platform.system(), "release": platform.release(),
            "python": platform.python_version(), "executable": sys.executable,
        },
        "overall": overall,
        "exit_code": exit_code,
        "checks": checks,
    }


def format_doctor(report: dict) -> str:
    lines = [
        "PDF逆转器 质量工具环境体检  |  结果：%s" % report["overall"],
        "平台：%s %s · Python %s" % (
            report["platform"]["system"], report["platform"]["release"],
            report["platform"]["python"]),
    ]
    for check in report["checks"]:
        lines.append("[%s] %s: %s" % (
            check["status"].upper(), check["label"], check["message"]))
    lines.append("说明：doctor 只做轻量诊断，不启动 PowerPoint；"
                 "它不能替代实际渲染、COM 行高与目视验收。")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# scan preflight / shared page helpers


def parse_page_spec(spec: str | None, total_pages: int) -> list[int]:
    if total_pages < 1:
        raise GateError("PDF 没有页面")
    if spec is None or not spec.strip():
        return list(range(1, total_pages + 1))
    pages = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        match = re.fullmatch(r"(\d+)(?:\s*-\s*(\d+))?", part)
        if not match:
            raise GateError("无效页码表达式：%r（示例：1-3,5）" % part)
        start = int(match.group(1))
        end = int(match.group(2) or start)
        if start > end:
            raise GateError("页码范围起点大于终点：%s" % part)
        if start < 1 or end > total_pages:
            raise GateError("页码 %s 超出范围 1..%d" % (part, total_pages))
        pages.update(range(start, end + 1))
    if not pages:
        raise GateError("页码为空")
    return sorted(pages)


def contiguous_runs(pages: list[int]) -> list[tuple[int, int]]:
    if not pages:
        return []
    runs = []
    start = previous = pages[0]
    for page in pages[1:]:
        if page == previous + 1:
            previous = page
            continue
        runs.append((start, previous))
        start = previous = page
    runs.append((start, previous))
    return runs


def pdf_page_count(pdf_path: Path) -> int:
    try:
        import pymupdf
    except ImportError as exc:
        raise GateError("缺少 pymupdf；请先运行 doctor 并安装 requirements.txt") from exc
    try:
        with pymupdf.open(str(pdf_path)) as document:
            return len(document)
    except Exception as exc:
        raise GateError("无法打开 PDF（文件可能损坏或不是 PDF）：%s（%s）" % (
            pdf_path, str(exc)[:300])) from exc


def preflight_pdf(pdf_path: Path, pages: list[int], low_text_threshold: int,
                  allow_empty_text_pages: bool) -> dict:
    try:
        import pymupdf
    except ImportError as exc:
        raise GateError("缺少 pymupdf；请先运行 doctor 并安装 requirements.txt") from exc

    try:
        document = pymupdf.open(str(pdf_path))
    except Exception as exc:
        raise GateError("无法打开 PDF：%s" % exc) from exc
    rows = []
    try:
        total_pages = len(document)
        for page_no in pages:
            page = document[page_no - 1]
            text = page.get_text("text")
            text_chars = len("".join(text.split()))
            if text_chars == 0:
                state = "no_text"
            elif text_chars < low_text_threshold:
                state = "low_text"
            else:
                state = "ok"
            rows.append({
                "page": page_no,
                "text_chars": text_chars,
                "images": len(page.get_images(full=True)),
                "width_pt": round(page.rect.width, 2),
                "height_pt": round(page.rect.height, 2),
                "state": state,
            })
    finally:
        document.close()

    no_text_pages = [row["page"] for row in rows if row["state"] == "no_text"]
    low_text_pages = [row["page"] for row in rows if row["state"] == "low_text"]
    issues = []
    for row in rows:
        if row["state"] == "no_text":
            if allow_empty_text_pages:
                issues.append({
                    "severity": "warn", "code": "no_text_layer", "page": row["page"],
                    "message": "第 %d 页没有可提取文本层；已显式接受，文本覆盖不会比对这一页。"
                               % row["page"],
                })
            else:
                issues.append({
                    "severity": "fail", "code": "no_text_layer", "page": row["page"],
                    "message": "第 %d 页没有可提取文本层（可能是扫描页）。先做 OCR；"
                               "若确认是纯图片页，显式加 --allow-empty-text-pages。"
                               % row["page"],
                })
        elif row["state"] == "low_text":
            issues.append({
                "severity": "warn", "code": "low_text_layer", "page": row["page"],
                "message": "第 %d 页只有 %d 个文本字符（提醒阈值 %d）；请人工确认是否有未识别的文字。"
                           % (row["page"], row["text_chars"], low_text_threshold),
            })
    status = "fail" if any(issue["severity"] == "fail" for issue in issues) else "pass"
    return {
        "total_pages": total_pages,
        "pages_checked": pages,
        "no_text_pages": no_text_pages,
        "low_text_pages": low_text_pages,
        "low_text_threshold": low_text_threshold,
        "allow_empty_text_pages": allow_empty_text_pages,
        "page_text_chars": {str(row["page"]): row["text_chars"] for row in rows},
        "pages": rows,
        "status": status,
        "issues": issues,
    }


def format_preflight(report: dict) -> str:
    lines = [
        "PDF 文本层 / 扫描件预检  |  结果：%s" % report["status"].upper(),
        "总页数：%d；已检查：%s" % (
            report["total_pages"], ",".join(map(str, report["pages_checked"]))),
        "无可提取文本层：%s" % (
            ",".join(map(str, report["no_text_pages"])) or "无"),
        "低文本提醒（<%d 字符）：%s" % (
            report["low_text_threshold"],
            ",".join(map(str, report["low_text_pages"])) or "无"),
    ]
    if report["issues"]:
        lines.extend(format_issue_lines(report["issues"]))
    else:
        lines.append("问题/提醒：无")
    lines.append("说明：这里检查 PDF 原生文本层；默认不调用 OCR、不修改文件。"
                 if not report.get("ocr_requested")
                 else "说明：已按显式 --ocr 对无文本页生成 RapidOCR tiny 草稿；草稿不是原生文本层，请人工核对。")
    return "\n".join(lines)


class OCRUnavailableError(RuntimeError):
    pass


def apply_ocr_to_preflight(pdf_path: Path, pages: list[int], preflight: dict) -> dict | None:
    """Explicitly shared OCR draft for pages with no native text layer.

    Importing and running RapidOCR happens only inside this opt-in branch.
    """
    from ocr_tiny import OCRUnavailable, ocr_pdf
    no_text = set(preflight["no_text_pages"])
    if not no_text:
        preflight["ocr"] = {"requested": True, "pages": [], "status": "SKIP",
                            "note": "所选页面都有 PDF 原生文本层，未调用 OCR。"}
        return None
    try:
        ocr_report = ocr_pdf(pdf_path, pages=sorted(no_text))
    except OCRUnavailable as exc:
        raise OCRUnavailableError(str(exc)) from exc
    ocr_by_page = {p["page"]: p for p in ocr_report["pages"]}
    for row in preflight["pages"]:
        if row["page"] in no_text:
            row["ocr_text_chars"] = len("".join(ocr_by_page[row["page"]]["text"].split()))
    preflight["ocr"] = {
        "requested": True, "status": ocr_report["status"],
        "pages": sorted(no_text), "engine": ocr_report["engine"],
        "source_notice": ocr_report["source_notice"],
    }
    kept = []
    for issue in preflight["issues"]:
        if (issue.get("code") == "no_text_layer" and issue.get("page") in no_text
                and issue.get("severity") == "fail"):
            kept.append({
                "severity": "warn", "code": "ocr_draft_used", "page": issue["page"],
                "message": "第 %d 页无 PDF 原生文本层；已按 --ocr 生成 RapidOCR tiny 草稿（不是原生文本层，不能冒充原文，请人工核对）。"
                           % issue["page"],
            })
        else:
            kept.append(issue)
    preflight["issues"] = kept
    preflight["status"] = "fail" if any(i["severity"] == "fail" for i in kept) else "pass"
    return ocr_report


def command_preflight(args) -> int:
    pdf_path = Path(args.pdf).resolve()
    if not pdf_path.is_file():
        raise GateError("找不到 PDF：%s" % args.pdf)
    total_pages = pdf_page_count(pdf_path)
    pages = parse_page_spec(args.pages, total_pages)
    threshold = max(0, args.low_text_threshold)
    preflight = preflight_pdf(pdf_path, pages, threshold, args.allow_empty_text_pages)
    ocr_requested = bool(getattr(args, "ocr", False))
    ocr_report = None
    if ocr_requested:
        try:
            ocr_report = apply_ocr_to_preflight(pdf_path, pages, preflight)
        except OCRUnavailableError as exc:
            raise GateError("--ocr 分支不可用：%s" % exc) from exc
    issues = preflight["issues"]
    if any(issue["severity"] == "fail" for issue in issues):
        status, exit_code = "FAIL", 1
    elif any(issue["severity"] == "warn" for issue in issues):
        status, exit_code = "PASS_WITH_WARNINGS", 0
    else:
        status, exit_code = "PASS", 0
    report = {
        "schema": SCHEMA_VERSION, "command": "preflight",
        "tool": "quality_gate", "tool_version": tool_version(),
        "generated_at": utc_now(), "scope": "pdf_preflight",
        "input": {
            "pdf": str(pdf_path), "bytes": pdf_path.stat().st_size,
            "sha256": sha256_file(pdf_path),
        },
        "total_pages": preflight["total_pages"],
        "pages_checked": preflight["pages_checked"],
        "no_text_pages": preflight["no_text_pages"],
        "low_text_pages": preflight["low_text_pages"],
        "low_text_threshold": threshold,
        "allow_empty_text_pages": args.allow_empty_text_pages,
        "page_text_chars": preflight["page_text_chars"],
        "pages": preflight["pages"],
        "issues": issues,
        "status": status,
        "exit_code": exit_code,
        "ocr_requested": ocr_requested,
    }
    if preflight.get("ocr"):
        report["ocr"] = preflight["ocr"]
    human = format_preflight(report)
    if args.out_dir:
        out_dir = prepare_evidence_dir(args.out_dir)
        write_json(out_dir / "preflight_report.json", report)
        (out_dir / "preflight_report.txt").write_text(human + "\n", encoding="utf-8")
        if ocr_report is not None:
            write_json(out_dir / "ocr_report.json", ocr_report)
            (out_dir / "ocr_text.txt").write_text(
                "\n\n".join("=== 第 %d 页（OCR 草稿）===\n%s" % (p["page"], p["text"])
                            for p in ocr_report["pages"]) + "\n", encoding="utf-8")
        report["evidence_dir"] = str(out_dir)
        report["evidence_files"] = ["preflight_report.json", "preflight_report.txt"]
        if ocr_report is not None:
            report["evidence_files"] += ["ocr_report.json", "ocr_text.txt"]
        write_json(out_dir / "preflight_report.json", report)
        human = format_preflight(report) + "\n证据目录：" + str(out_dir)
        (out_dir / "preflight_report.txt").write_text(human + "\n", encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2) if args.json else human)
    return exit_code


# ---------------------------------------------------------------------------
# unified static audit


def command_audit(args) -> int:
    if args.docx:
        from audit_docx_gate import command_audit_docx
        return command_audit_docx(args)
    pptx_path = Path(args.pptx).resolve()
    if not pptx_path.is_file():
        raise GateError("找不到 PPTX：%s" % args.pptx)
    if args.pdf:
        pdf_path = Path(args.pdf).resolve()
        if not pdf_path.is_file():
            raise GateError("找不到 PDF：%s" % args.pdf)
    else:
        pdf_path = None
        if args.pages:
            raise GateError("--pages 只能和 --pdf 一起使用")

    try:
        from pptx import Presentation
    except ImportError as exc:
        raise GateError("缺少核心依赖；请先运行 doctor 并安装 requirements.txt") from exc

    try:
        presentation = Presentation(str(pptx_path))
    except Exception as exc:
        raise GateError("无法打开 PPTX：%s" % exc) from exc
    pptx_slides = len(presentation.slides)
    slide_size_in = [
        round(presentation.slide_width / 914400, 3),
        round(presentation.slide_height / 914400, 3),
    ]
    del presentation

    if getattr(args, "ocr", False):
        raise GateError("audit --ocr 暂不支持：OCR 目前通过 preflight --ocr 或 DOCX --ocr 草稿路线使用；请不要声称已做 OCR 文本核对。")

    checks = []
    issues = []
    subreports = {}

    def add_check(check_id, label, status, detail):
        checks.append({"id": check_id, "label": label, "status": status, "detail": detail})

    def add_issue(severity, code, message, page=None):
        item = {"severity": severity, "code": code, "message": message}
        if page is not None:
            item["page"] = page
        issues.append(item)

    add_check("input", "输入与 SHA-256", "pass",
              "PPTX %d slides；PDF %s" % (
                  pptx_slides, "已提供" if pdf_path else "未提供（只做结构检查）"))

    threshold = max(0, args.low_text_threshold)
    pages = None
    pdf_pages = None
    preflight = None
    page_count_ok = False
    if pdf_path:
        pdf_pages = pdf_page_count(pdf_path)
        pages = parse_page_spec(args.pages, pdf_pages)
        if pdf_pages == pptx_slides:
            page_count_ok = True
            add_check("page_count", "PDF/PPTX 页数", "pass",
                      "PDF %d 页 = PPTX %d 页" % (pdf_pages, pptx_slides))
        else:
            add_check("page_count", "PDF/PPTX 页数", "fail",
                      "PDF %d 页 ≠ PPTX %d 页；后续文本比对未运行" % (pdf_pages, pptx_slides))
            add_issue("fail", "page_count_mismatch",
                      "PDF 有 %d 页，PPTX 有 %d 页；页数不一致，文本比对未运行。"
                      % (pdf_pages, pptx_slides))
        preflight = preflight_pdf(pdf_path, pages, threshold, args.allow_empty_text_pages)
        subreports["preflight"] = preflight
        issues.extend(preflight["issues"])
        pf_status = "fail" if preflight["status"] == "fail" else (
            "warn" if has_status(preflight["issues"], "warn") else "pass")
        add_check("pdf_text_layer", "PDF 文本层/扫描件预检", pf_status,
                  "无文本页 %s；低文本页 %s（阈值 %d）" % (
                      preflight["no_text_pages"] or "无",
                      preflight["low_text_pages"] or "无", threshold))
    else:
        add_check("page_count", "PDF/PPTX 页数", "skip",
                  "未提供 --pdf，跳过页数比对")
        add_check("pdf_text_layer", "PDF 文本层/扫描件预检", "skip",
                  "未提供 --pdf，跳过扫描页预检")

    # --- text coverage ---
    text_summary = None
    if pdf_path:
        if not page_count_ok:
            add_check("text_coverage", "PDF→PPTX 文字覆盖", "skip",
                      "页数不一致，未运行文本比对")
        else:
            empty_pages = set(preflight["no_text_pages"]) & set(pages)
            pages_to_check = [p for p in pages if p not in empty_pages]
            if not pages_to_check:
                add_check("text_coverage", "PDF→PPTX 文字覆盖", "skip",
                          "所选页均没有可提取文本层，未做字符比对")
                text_summary = {
                    "pages_checked": [], "pages_skipped_no_text": sorted(empty_pages),
                    "missing_total": 0, "extra_total": 0, "failed_pages": [],
                }
            else:
                merged = {}
                tool_errors = []
                failed_pages = []
                missing_total = extra_total = 0
                with tempfile.TemporaryDirectory(prefix="pdfpptx-gate-") as td:
                    for start, end in contiguous_runs(pages_to_check):
                        out_file = Path(td) / ("text_%d_%d.json" % (start, end))
                        result = run_helper(
                            "audit_text.py",
                            [pdf_path, pptx_path, start, end, "--out", out_file],
                        )
                        if result["returncode"] not in (0, 1) or not out_file.is_file():
                            tool_errors.append({
                                "pages": [start, end], "returncode": result["returncode"],
                                "stderr": result["stderr"][-500:],
                            })
                            continue
                        data = json.loads(out_file.read_text(encoding="utf-8"))
                        for page_no in range(start, end + 1):
                            if page_no in pages_to_check and ("page%d" % page_no) in data:
                                merged["page%d" % page_no] = data["page%d" % page_no]
                for page_no in pages_to_check:
                    record = merged.get("page%d" % page_no)
                    if record is None:
                        continue
                    missing = sum(record["missing_chars"].values())
                    extra = sum(record["extra_chars"].values())
                    missing_total += missing
                    extra_total += extra
                    if missing or extra:
                        failed_pages.append({"page": page_no, "missing": missing, "extra": extra})
                        if missing:
                            add_issue("fail", "text_missing",
                                      "第 %d 页少了 %d 个字符（NFKC + 忽略空白后多重集比较）。"
                                      % (page_no, missing), page=page_no)
                        if extra:
                            add_issue("fail", "text_extra",
                                      "第 %d 页多了 %d 个字符（NFKC + 忽略空白后多重集比较）。"
                                      % (page_no, extra), page=page_no)
                for err in tool_errors:
                    add_issue("fail", "text_audit_error",
                              "文本审计脚本在页 %s 失败（exit %s）：%s"
                              % (err["pages"], err["returncode"], err["stderr"]))
                covered = [p for p in pages_to_check if ("page%d" % p) in merged]
                if tool_errors or len(covered) != len(pages_to_check):
                    status = "fail"
                    detail = ("文本脚本失败；已得到 %d/%d 页结果"
                              % (len(covered), len(pages_to_check)))
                elif failed_pages:
                    status = "fail"
                    detail = "missing=%d / extra=%d（%d 页）" % (
                        missing_total, extra_total, len(pages_to_check))
                else:
                    status = "pass"
                    detail = "missing=0 / extra=0（%d 页）" % len(pages_to_check)
                add_check("text_coverage", "PDF→PPTX 文字覆盖", status, detail)
                subreports["text_audit"] = merged
                text_summary = {
                    "pages_checked": pages_to_check,
                    "pages_skipped_no_text": sorted(empty_pages),
                    "missing_total": missing_total,
                    "extra_total": extra_total,
                    "failed_pages": failed_pages,
                    "tool_errors": tool_errors,
                }
    else:
        add_check("text_coverage", "PDF→PPTX 文字覆盖", "skip",
                  "未提供 --pdf，未做字符比对")

    # --- deck/object audit ---
    with tempfile.TemporaryDirectory(prefix="pdfpptx-gate-") as td:
        deck_file = Path(td) / "deck_audit.json"
        result = run_helper("audit_deck.py", [pptx_path, deck_file])
        if result["returncode"] != 0 or not deck_file.is_file():
            add_check("object_audit", "PPTX 对象审计", "fail",
                      "audit_deck.py 失败（exit %s）" % result["returncode"])
            add_issue("fail", "object_audit_error",
                      "对象审计脚本失败：%s" % (result["stderr"][-500:] or "无输出"))
            deck_summary = None
        else:
            deck = json.loads(deck_file.read_text(encoding="utf-8"))
            subreports["deck_audit"] = deck
            object_failures = 0
            for part in deck.get("notes_parts", []):
                object_failures += 1
                add_issue("fail", "notes_present",
                          "发现备注部件 %s；交付要求 notes=0。" % part)
            placeholders = deck.get("placeholders", [])
            for item in placeholders:
                page = item[0] if isinstance(item, list) and item else None
                name = item[1] if isinstance(item, list) and len(item) > 1 else str(item)
                object_failures += 1
                add_issue("fail", "table_placeholder",
                          "仍有原生表占位 shape：%s。" % name, page=page)
            gradient_runs = deck.get("gradient_text_runs", [])
            if gradient_runs:
                add_issue("warn", "gradient_text_run",
                          "发现 %d 个渐变文字 run；请人工核对实际渲染与兼容性（原验收清单只要求报告此项）。"
                          % len(gradient_runs))
            large_picture_slides = []
            for slide in deck.get("per_slide", []):
                if (slide.get("pictures", 0) > 0
                        and slide.get("max_picture_area_pct", 0) >= FULL_PAGE_PICTURE_PCT
                        and slide.get("textboxes", 0) == 0
                        and slide.get("tables", 0) == 0):
                    large_picture_slides.append(slide["slide"])
            if large_picture_slides:
                add_issue("warn", "large_picture_no_text",
                          "幻灯片 %s 有大面积图片且无原生文字/表格；人工确认是否为整页截图替代品。"
                          % large_picture_slides)
            obj_status = "fail" if object_failures else (
                "warn" if (large_picture_slides or gradient_runs) else "pass")
            totals = deck.get("totals", {})
            add_check("object_audit", "PPTX 对象审计", obj_status,
                      "slides=%d tables=%d notes_parts=%d placeholders=%d gradient_text_runs=%d"
                      % (deck.get("slides", 0), totals.get("tables", 0),
                         len(deck.get("notes_parts", [])), len(placeholders), len(gradient_runs)))
            deck_summary = {
                "slides": deck.get("slides"),
                "size_in": deck.get("size_in"),
                "tables": totals.get("tables", 0),
                "textboxes": totals.get("textboxes", 0),
                "pictures": totals.get("pictures", 0),
                "other_shapes": totals.get("other_shapes", 0),
                "notes_parts": deck.get("notes_parts", []),
                "placeholders": placeholders,
                "gradient_text_runs": len(gradient_runs),
                "max_picture_area_pct": deck.get("max_picture_area_pct"),
                "large_picture_slides_no_text": large_picture_slides,
            }

    # --- OOXML 2007 namespace baseline ---
    with tempfile.TemporaryDirectory(prefix="pdfpptx-gate-") as td:
        compat_file = Path(td) / "compat_audit.json"
        result = run_helper("compat_audit.py", [pptx_path, "--out", compat_file])
        if result["returncode"] not in (0, 1) or not compat_file.is_file():
            add_check("compatibility", "兼容性基线", "fail",
                      "compat_audit.py 失败（exit %s）" % result["returncode"])
            add_issue("fail", "compat_audit_error",
                      "兼容性审计脚本失败：%s" % (result["stderr"][-500:] or "无输出"))
            compat_summary = None
        else:
            compat = json.loads(compat_file.read_text(encoding="utf-8"))
            subreports["compat_audit"] = compat
            clean = compat.get("baseline_2007_clean") is True
            non_baseline = compat.get("non_baseline_namespaces", [])
            non_baseline_count = sum(int(item.get("count", 0)) for item in non_baseline)
            if not clean:
                uris = ", ".join(item.get("uri", "?") for item in non_baseline[:4])
                add_issue("fail", "compat_2007_baseline",
                          "OOXML 2007 静态基线未通过：非基线命名空间元素 %d 个%s；"
                          "XML 问题 %d 项，关系问题 %d 项。可先用 compat_audit.py --fix 生成清理版并重验。"
                          % (non_baseline_count,
                             ("（" + uris + "）") if uris else "",
                             len(compat.get("bad_xml", [])),
                             len(compat.get("broken_relationships", []))))
            add_check("compatibility", "兼容性基线", "pass" if clean else "fail",
                      "baseline_2007_clean=%s；non_baseline_elements=%d" % (
                          str(clean).lower(), non_baseline_count))
            compat_summary = {
                "baseline_2007_clean": clean,
                "non_baseline_count": non_baseline_count,
                "non_baseline_uris": [item.get("uri") for item in non_baseline[:8]],
                "bad_xml": len(compat.get("bad_xml", [])),
                "broken_relationships": len(compat.get("broken_relationships", [])),
                "zip_testzip": compat.get("zip_testzip"),
            }

    if any(issue["severity"] == "fail" for issue in issues):
        status, exit_code = "FAIL", 1
    elif any(issue["severity"] == "warn" for issue in issues):
        status, exit_code = "PASS_WITH_WARNINGS", 0
    else:
        status, exit_code = "PASS", 0

    report = {
        "schema": SCHEMA_VERSION,
        "command": "audit",
        "tool": "quality_gate",
        "tool_version": tool_version(),
        "generated_at": utc_now(),
        "scope": "pdf_and_pptx" if pdf_path else "pptx_only",
        "status": status,
        "exit_code": exit_code,
        "inputs": {
            "pptx": {
                "path": str(pptx_path), "bytes": pptx_path.stat().st_size,
                "sha256": sha256_file(pptx_path), "slides": pptx_slides,
                "size_in": slide_size_in,
            },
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
        "deck": deck_summary,
        "compatibility": compat_summary,
        "checks": checks,
        "issues": issues,
        "not_covered": NOT_COVERED,
    }

    if args.out_dir:
        out_dir = prepare_evidence_dir(args.out_dir)
        evidence_files = ["quality_report.json", "quality_report.txt"]
        for key, filename in (
            ("preflight", "preflight.json"), ("text_audit", "text_audit.json"),
            ("deck_audit", "deck_audit.json"), ("compat_audit", "compat_audit.json"),
        ):
            if key in subreports:
                write_json(out_dir / filename, subreports[key])
                evidence_files.append(filename)
        report["evidence_dir"] = str(out_dir)
        report["evidence_files"] = evidence_files
        human = format_audit_human(report)
        write_json(out_dir / "quality_report.json", report)
        (out_dir / "quality_report.txt").write_text(human + "\n", encoding="utf-8")
    else:
        human = format_audit_human(report)

    print(json.dumps(report, ensure_ascii=False, indent=2) if args.json else human)
    return exit_code


def format_audit_human(report: dict) -> str:
    version = report.get("tool_version", "unknown")
    scope = report.get("scope", "")
    scope_cn = "PDF + PPTX" if scope == "pdf_and_pptx" else "仅 PPTX（未比对 PDF 文本）"
    lines = [
        "PDF→PPTX 静态质量检查  |  结果：%s" % report["status"],
        "范围：%s · 工具版本 %s" % (scope_cn, version),
    ]
    for check in report.get("checks", []):
        lines.append("[%s] %s: %s" % (
            check["status"].upper(), check["label"], check["detail"]))
    lines.extend(format_issue_lines(report.get("issues", [])))
    lines.append("未覆盖：PowerPoint 实渲染、COM 表行高、目视保真、旧页回归、.ppt 往返。")
    if report.get("evidence_dir"):
        lines.append("证据目录：%s" % report["evidence_dir"])
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="PDF逆转器质量工具：环境体检、扫描页预检、统一静态审计（PPTX / DOCX）。"
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    doctor = subparsers.add_parser("doctor", help="检查 Python/依赖/可选导出器与渲染器")
    doctor.add_argument("--json", action="store_true", help="输出机器可读 JSON")
    doctor.set_defaults(func=command_doctor)

    preflight = subparsers.add_parser("preflight", help="只查 PDF 文本层/疑似扫描页，不调用 OCR")
    preflight.add_argument("--pdf", required=True)
    preflight.add_argument("--pages", help="1-based，例如 1-5,7；省略表示全部页")
    preflight.add_argument("--low-text-threshold", type=int, default=LOW_TEXT_DEFAULT,
                           help="低于此字符数给出提醒（默认 10，0 关闭）")
    preflight.add_argument("--allow-empty-text-pages", action="store_true",
                           help="显式接受无文本层页面，将其从失败降为提醒并跳过其文本比对")
    preflight.add_argument("--ocr", action="store_true",
                           help="可选 OCR 分支：仅对无文本层页面用本地 RapidOCR tiny 生成草稿（非原生文本层；默认关闭）")
    preflight.add_argument("--json", action="store_true")
    preflight.add_argument("--out-dir", help="保存 JSON/TXT 证据的目录")
    preflight.set_defaults(func=command_preflight)

    audit = subparsers.add_parser("audit", help="合并预检、文字召回、对象与兼容性静态检查")
    target = audit.add_mutually_exclusive_group(required=True)
    target.add_argument("--pptx", help="要审计的 PPTX（PDF→PPTX 路线）")
    target.add_argument("--docx", help="要审计的 DOCX/Word（PDF→DOCX 路线）")
    audit.add_argument("--pdf", help="提供 PDF 时做页数/扫描预检与文本覆盖比对；省略则只检查结构")
    audit.add_argument("--pages", help="PDF/目标文件页段（1-based，如 1-5,7）；省略表示全部目标页")
    audit.add_argument("--low-text-threshold", type=int, default=LOW_TEXT_DEFAULT)
    audit.add_argument("--allow-empty-text-pages", action="store_true",
                       help="显式接受无文本层页面，不因缺少文本层本身判失败")
    audit.add_argument("--ocr", action="store_true",
                       help="仅 DOCX 路线支持可选 OCR 草稿（与 --docx 同用）；PPTX 路线暂不支持")
    audit.add_argument("--json", action="store_true")
    audit.add_argument("--out-dir", help="写出汇总与子报告 JSON/TXT 的证据目录")
    audit.set_defaults(func=command_audit)
    return parser


def command_doctor(args) -> int:
    report = build_doctor_report()
    print(json.dumps(report, ensure_ascii=False, indent=2) if args.json else format_doctor(report))
    return report["exit_code"]


def main(argv=None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return args.func(args)
    except GateError as exc:
        print("ERROR: %s" % exc, file=sys.stderr)
        return 2
    except Exception as exc:
        print("ERROR: %s: %s" % (type(exc).__name__, exc), file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("已中断。", file=sys.stderr)
        return 130


if __name__ == "__main__":
    raise SystemExit(main())
