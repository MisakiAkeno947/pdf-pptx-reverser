#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Optional local OCR branch: RapidOCR 3.10.1 + bundled PP-OCRv6 tiny models.

This is strictly opt-in. Normal preflight/audit/conversion paths never import
this module. OCR output is a *draft text source* (reported as `ocr:`), never
passed off as the PDF's native text layer.

Usage:
  python ocr_tiny.py <input.pdf> [--pages 1-3,5] [--dpi 180] [--out-dir DIR]
                     [--json] [--text-only]
"""
from __future__ import annotations

import argparse
import datetime
import hashlib
import json
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_DIR = SCRIPT_DIR.parent
MODELS_DIR = SKILL_DIR / "models" / "rapidocr_tiny"
DET_MODEL = MODELS_DIR / "PP-OCRv6_det_tiny.onnx"
REC_MODEL = MODELS_DIR / "PP-OCRv6_rec_tiny.onnx"
EXPECTED_MODEL_SHA256 = {
    "PP-OCRv6_det_tiny.onnx": "F42C0FBD294D95EAC1A550E131B277DAC97462C8025FA4B6C3CEC1B7894BD3D5",
    "PP-OCRv6_rec_tiny.onnx": "E16E242DE5937AD92609223F19BC2AFF3727EE40B095F996907C24749BAD251B",
}
RAPIDOCR_VERSION = "3.10.1"
DEFAULT_DPI = 180
DEFAULT_MAX_PAGES = 30
OCR_SOURCE_PREFIX = "ocr:"


class OCRUnavailable(RuntimeError):
    """RapidOCR or tiny models are missing / unusable (user-facing)."""


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def model_status() -> dict:
    rows = []
    missing = []
    for path in (DET_MODEL, REC_MODEL):
        exists = path.is_file()
        sha = _sha256(path) if exists else None
        expected = EXPECTED_MODEL_SHA256.get(path.name)
        ok = exists and sha == expected
        rows.append({
            "path": str(path), "exists": exists, "bytes": path.stat().st_size if exists else None,
            "sha256": sha, "expected_sha256": expected, "ok": ok,
        })
        if not ok:
            missing.append(path.name)
    return {"models_dir": str(MODELS_DIR), "ok": not missing, "missing_or_bad": missing, "files": rows}


def runtime_status() -> dict:
    try:
        import rapidocr
    except Exception as exc:
        return {"installed": False, "version": None, "error": "%s: %s" % (type(exc).__name__, exc)}
    try:
        from importlib.metadata import version
        installed = version("rapidocr")
    except Exception:
        installed = getattr(rapidocr, "__version__", None)
    return {"installed": True, "version": installed, "error": None,
            "expected_version": RAPIDOCR_VERSION}


def _engine():
    models = model_status()
    if not models["ok"]:
        raise OCRUnavailable(
            "RapidOCR tiny 模型缺失或校验失败：%s；应为 skill/models/rapidocr_tiny/ 下的两个 ONNX（约 6 MB）。"
            % ", ".join(models["missing_or_bad"])
        )
    runtime = runtime_status()
    if not runtime["installed"]:
        raise OCRUnavailable("未安装 RapidOCR 可选依赖（rapidocr==3.10.1 与 onnxruntime）；"
                             "请安装可选 OCR 依赖后再用 --ocr。%(error)s" % runtime)
    from rapidocr import RapidOCR

    params = {
        "Det.model_path": str(DET_MODEL),
        "Rec.model_path": str(REC_MODEL),
        "Global.use_cls": False,          # no classification model in tiny bundle
        "Global.log_level": "warning",
        "EngineConfig.onnxruntime.intra_op_num_threads": 2,
    }
    try:
        return RapidOCR(params=params)
    except Exception as exc:
        raise OCRUnavailable("RapidOCR 初始化失败：%s: %s" % (type(exc).__name__, exc)) from exc


def _page_text_lines(result) -> tuple[list[str], list[float], list[list]]:
    def as_list(value):
        return [] if value is None else [item.tolist() if hasattr(item, "tolist") else item for item in value]

    txts = as_list(getattr(result, "txts", None))
    scores = as_list(getattr(result, "scores", None))
    boxes_list = as_list(getattr(result, "boxes", None))
    return ([str(t) for t in txts], [float(s) for s in scores], boxes_list)


def ocr_pdf(pdf_path: Path, pages: list[int] | None = None, dpi: int = DEFAULT_DPI,
            max_pages: int = DEFAULT_MAX_PAGES) -> dict:
    try:
        import numpy as np
        import pymupdf
    except ImportError as exc:
        raise OCRUnavailable("OCR 需要 pymupdf 与 numpy；请先按 requirements.txt 安装。") from exc
    pdf_path = Path(pdf_path).resolve()
    if not pdf_path.is_file():
        raise OCRUnavailable("找不到 PDF：%s" % pdf_path)
    if not (72 <= dpi <= 300):
        raise OCRUnavailable("--dpi 需在 72..300 之间；建议 180。")
    try:
        doc = pymupdf.open(str(pdf_path))
    except Exception as exc:
        raise OCRUnavailable("无法打开 PDF：%s" % exc) from exc
    try:
        total_pages = len(doc)
        selected = pages if pages is not None else list(range(1, total_pages + 1))
        selected = sorted(set(selected))
        if not selected:
            raise OCRUnavailable("没有选择任何页面")
        for p in selected:
            if p < 1 or p > total_pages:
                raise OCRUnavailable("页码 %d 超出范围 1..%d" % (p, total_pages))
        if max_pages and len(selected) > max_pages:
            raise OCRUnavailable("OCR 小样最多 %d 页；本次选择 %d 页，请用 --pages 缩小范围。" % (max_pages, len(selected)))

        engine = _engine()
        warnings = []
        pages_out = []
        for page_no in selected:
            page = doc[page_no - 1]
            native = page.get_text("text")
            native_chars = len("".join(native.split()))
            if native_chars:
                warnings.append("第 %d 页已有 PDF 原生文本层（%d 字符）；OCR 仅作显式请求的草稿，不替代原生文本。" % (page_no, native_chars))
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            # RGB array -> BGR for OpenCV-style RapidOCR input
            arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)[:, :, :3][:, :, ::-1]
            try:
                result = engine(arr)
            except Exception as exc:
                raise OCRUnavailable("RapidOCR 识别第 %d 页失败：%s: %s" % (page_no, type(exc).__name__, exc)) from exc
            txts, scores, boxes = _page_text_lines(result)
            lines = []
            for index, text in enumerate(txts):
                score = scores[index] if index < len(scores) else None
                box = boxes[index] if index < len(boxes) else None
                lines.append({"text": text, "score": round(score, 6) if score is not None else None,
                              "box": box, "order": index})
            low = [ln for ln in lines if ln["score"] is not None and ln["score"] < 0.6]
            if low:
                warnings.append("第 %d 页有 %d 行 OCR 置信度低于 0.6，请人工核对。" % (page_no, len(low)))
            pages_out.append({
                "page": page_no, "native_text_chars": native_chars,
                "text_source": OCR_SOURCE_PREFIX + "rapidocr_tiny",
                "lines": lines,
                "text": "\n".join(ln["text"] for ln in lines),
                "line_count": len(lines),
                "mean_score": round(sum(scores) / len(scores), 5) if scores else None,
                "low_confidence_lines": len(low),
            })
        return {
            "schema": 1, "tool": "ocr_tiny", "tool_version": _tool_version(),
            "generated_at": datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds"),
            "input": {"pdf": str(pdf_path), "bytes": pdf_path.stat().st_size,
                      "sha256": _sha256(pdf_path), "pages": total_pages},
            "selected_pages": selected, "dpi": dpi, "max_pages": max_pages,
            "engine": {"name": "RapidOCR", "version": runtime_status().get("version"),
                       "models": "PP-OCRv6 tiny (det + rec, no cls)",
                       "local_only": True, "network_calls": False,
                       "model_dir": str(MODELS_DIR)},
            "source_notice": "OCR 结果是识别草稿，不是 PDF 原生文本层；不得冒充原文或宣称零识别错误。请人工核对。",
            "pages": pages_out, "warnings": warnings,
            "status": "PASS_WITH_WARNINGS" if warnings else "PASS",
        }
    finally:
        doc.close()


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="可选本地 OCR：RapidOCR + PP-OCRv6 tiny（草稿文本，非原生层）")
    parser.add_argument("pdf")
    parser.add_argument("--pages", help="1-based，如 1-3,5；默认全部页（但最多 30 页）")
    parser.add_argument("--dpi", type=int, default=DEFAULT_DPI)
    parser.add_argument("--out-dir", help="写出 ocr_report.json / ocr_report.txt / ocr_text.txt 的目录")
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--text-only", action="store_true", help="只打印识别文字")
    args = parser.parse_args(argv)
    try:
        from quality_gate import parse_page_spec
        pages = None
        if args.pages:
            pages = parse_page_spec(args.pages, 10 ** 9)
        report = ocr_pdf(Path(args.pdf), pages=pages, dpi=args.dpi)
        text = "\n\n".join("=== 第 %d 页（OCR 草稿）===\n%s" % (p["page"], p["text"]) for p in report["pages"])
        if args.out_dir:
            out = Path(args.out_dir).resolve()
            out.mkdir(parents=True, exist_ok=True)
            (out / "ocr_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            (out / "ocr_text.txt").write_text(text + "\n", encoding="utf-8")
            summary = ["OCR 草稿（RapidOCR tiny） | %s" % report["status"],
                       "来源：%s，%d 页，DPI %d" % (report["input"]["pdf"], len(report["pages"]), report["dpi"]),
                       "注意：OCR 结果为识别草稿，不是 PDF 原生文本层。"]
            for p in report["pages"]:
                summary.append("第 %d 页：%d 行，平均置信度 %s，低置信度 %d 行" % (
                    p["page"], p["line_count"], p["mean_score"], p["low_confidence_lines"]))
            for w in report["warnings"]:
                summary.append("警告：" + w)
            (out / "ocr_report.txt").write_text("\n".join(summary) + "\n", encoding="utf-8")
        if args.text_only:
            print(text)
        elif args.json:
            print(json.dumps(report, ensure_ascii=False, indent=2))
        else:
            print(text)
            for w in report["warnings"]:
                print("WARN: " + w, file=sys.stderr)
        return 0
    except OCRUnavailable as exc:
        print("ERROR: %s" % exc, file=sys.stderr)
        return 2
    except Exception as exc:
        print("ERROR: %s: %s" % (type(exc).__name__, exc), file=sys.stderr)
        return 2


def _tool_version() -> str:
    try:
        return json.loads((SKILL_DIR.parent / "package.json").read_text(encoding="utf-8"))["version"]
    except Exception:
        return "unknown"


if __name__ == "__main__":
    raise SystemExit(main())
