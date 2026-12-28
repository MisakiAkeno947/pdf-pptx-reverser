#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Limited PDF → editable DOCX converter (v0.3.0).

Scope: simple, text-layer PDF documents. Paragraph text, ruled grid tables and
images become native Word objects. This is a stream-flow converter: it keeps
content and table structure, not pixel-perfect page layout.

Usage:
  python pdf_to_docx.py <input.pdf> <output.docx> [--pages 1-3,5]
                         [--max-pages N] [--report report.json]
"""
from __future__ import annotations

import argparse
import datetime
import hashlib
import io
import json
import re
import sys
import tempfile
from pathlib import Path

try:
    import pymupdf
except ImportError as exc:  # pragma: no cover
    raise SystemExit("缺少 pymupdf；请先运行 quality_gate.py doctor 并安装 requirements.txt") from exc

try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
except ImportError as exc:  # pragma: no cover
    raise SystemExit("缺少 python-docx；请先运行 quality_gate.py doctor 并按 requirements.txt 安装") from exc


TOOL_VERSION = "0.3.0"
MAX_PAGES_DEFAULT = 30
FULL_PAGE_IMAGE_AREA_PCT = 80.0


class ConversionError(Exception):
    """User-facing conversion problem (exit code 2)."""


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def parse_pages(spec: str | None, total: int) -> list[int]:
    if total < 1:
        raise ConversionError("PDF 没有页面")
    if not spec or not spec.strip():
        return list(range(1, total + 1))
    pages: set[int] = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        m = re.fullmatch(r"(\d+)(?:\s*-\s*(\d+))?", part)
        if not m:
            raise ConversionError("无效页码表达式：%r（示例：1-3,5）" % part)
        first = int(m.group(1))
        last = int(m.group(2) or first)
        if first > last:
            raise ConversionError("页码范围起点大于终点：%s" % part)
        if first < 1 or last > total:
            raise ConversionError("页码 %s 超出范围 1..%d" % (part, total))
        pages.update(range(first, last + 1))
    if not pages:
        raise ConversionError("页码为空")
    return sorted(pages)


def norm(text: str) -> str:
    return "".join(ch for ch in text if not ch.isspace())


def _set_east_asian_font(run, name: str = "SimSun") -> None:
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), name)


def _set_cell_borders(cell, color: str = "808080", size: int = 4) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcPr.append(borders)
    for edge in ("top", "left", "bottom", "right"):
        el = borders.find(qn("w:" + edge))
        if el is None:
            el = OxmlElement("w:" + edge)
            borders.append(el)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)


def _find_tables(page):
    # PyMuPDF 2.2 layout gating can insert phantom hairline columns into
    # ordinary ruled tables; use_layout=False returns the actual grid.
    try:
        return page.find_tables(use_layout=False)
    except TypeError:  # older PyMuPDF releases
        return page.find_tables()


def _table_spec(table) -> dict:
    """Extract a simple grid table; merged/complex tables return complex=True."""
    raw = []
    for row in table.rows:
        raw.append([None if c is None else tuple(round(v, 2) for v in c) for c in row.cells])
    if not raw or not raw[0]:
        return {"complex": True, "reason": "空表"}
    n_cols = len(raw[0])
    if any(len(row) != n_cols for row in raw):
        return {"complex": True, "reason": "表格列数不一致"}
    if any(cell is None for row in raw for cell in row):
        return {"complex": True, "reason": "含合并单元格"}
    flat = [cell for row in raw for cell in row]
    if len(set(flat)) != len(flat):
        return {"complex": True, "reason": "单元格跨行合并"}
    lines = []
    for r in range(len(raw)):
        row_lines = []
        for c in range(n_cols):
            rect = pymupdf.Rect(raw[r][c])
            row_lines.append(table.page.get_text("text", clip=rect).strip())
        lines.append(row_lines)
    if not any(text for row in lines for text in row):
        return {"complex": True, "reason": "未提取到表格文字"}
    # Column widths from the top row's cell edges.
    edges = [round(v, 2) for v in raw[0][0][0:1]]  # left edge of first cell
    for c in range(n_cols):
        edges.append(raw[0][c][2])
    widths = []
    for i in range(min(len(edges) - 1, n_cols)):
        widths.append(max(1.0, edges[i + 1] - edges[i]))
    total = sum(widths) or 1.0
    return {
        "complex": False, "rows": len(raw), "cols": n_cols, "lines": lines,
        "col_widths_ratio": [w / total for w in widths],
    }


def _add_table(doc, spec: dict, usable_width_pt: float) -> None:
    n_rows, n_cols = spec["rows"], spec["cols"]
    tbl = doc.add_table(rows=n_rows, cols=n_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    for r in range(n_rows):
        for c in range(n_cols):
            cell = tbl.cell(r, c)
            cell.width = Pt(spec["col_widths_ratio"][c] * usable_width_pt)
            _set_cell_borders(cell)
            value = spec["lines"][r][c]
            lines = value.split("\n") if value else [""]
            first_paragraph = cell.paragraphs[0]
            for idx, line in enumerate(lines):
                paragraph = first_paragraph if idx == 0 else cell.add_paragraph()
                paragraph.paragraph_format.space_after = Pt(0)
                paragraph.paragraph_format.space_before = Pt(0)
                run = paragraph.add_run(line)
                run.font.name = "Calibri"
                run.font.size = Pt(10)
                _set_east_asian_font(run)
                if r == 0:
                    run.font.bold = True


def _add_text_block(doc, block: dict) -> None:
    lines = []
    for line in block.get("lines", []):
        spans = line.get("spans", [])
        if not spans:
            continue
        text = "".join(span.get("text", "") for span in spans)
        lines.append((text, spans[0]))
    if not lines:
        return
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_after = Pt(4)
    paragraph.paragraph_format.line_spacing = 1.12
    for index, (text, first) in enumerate(lines):
        if index:
            paragraph.add_run().add_break()
        run = paragraph.add_run(text)
        run.font.name = "Calibri"
        size = float(first.get("size", 11.0))
        run.font.size = Pt(size if 6.0 <= size <= 64.0 else 11.0)
        _set_east_asian_font(run)
        flags = int(first.get("flags", 0))
        if flags & 16:
            run.font.bold = True
        if flags & 2:
            run.font.italic = True
        color = first.get("color")
        if isinstance(color, int) and color >= 0:
            run.font.color.rgb = RGBColor((color >> 16) & 0xFF, (color >> 8) & 0xFF, color & 0xFF)


def convert_pdf_to_docx(pdf_path: Path, docx_path: Path, pages: list[int] | None = None,
                        max_pages: int = MAX_PAGES_DEFAULT, ocr_draft: bool = False) -> dict:
    pdf_path = Path(pdf_path).resolve()
    docx_path = Path(docx_path).resolve()
    if not pdf_path.is_file():
        raise ConversionError("找不到 PDF：%s" % pdf_path)
    if docx_path.exists():
        raise ConversionError("输出文件已存在，拒绝覆盖：%s" % docx_path)
    if docx_path.suffix.lower() != ".docx":
        raise ConversionError("输出文件必须以 .docx 结尾：%s" % docx_path)
    try:
        source = pymupdf.open(str(pdf_path))
    except Exception as exc:
        raise ConversionError("无法打开 PDF（文件可能损坏或不是 PDF）：%s" % exc) from exc

    try:
        total_pages = len(source)
        if pages is not None:
            pages = sorted(set(pages))
        selected = pages if pages is not None else list(range(1, total_pages + 1))
        if not selected:
            raise ConversionError("没有选择任何页面")
        if max_pages and len(selected) > max_pages:
            raise ConversionError(
                "本工具只适合简单文档：选择了 %d 页，超过上限 %d 页；请先做小样或用 --pages / --max-pages 调整。"
                % (len(selected), max_pages)
            )
        for p in selected:
            if p < 1 or p > total_pages:
                raise ConversionError("页码 %d 超出范围 1..%d" % (p, total_pages))

        word_doc = Document()
        section = word_doc.sections[0]
        first_rect = source[selected[0] - 1].rect
        section.page_width = Pt(first_rect.width)
        section.page_height = Pt(first_rect.height)
        section.left_margin = Pt(36)
        section.right_margin = Pt(36)
        section.top_margin = Pt(36)
        section.bottom_margin = Pt(36)
        usable_width_pt = max(120.0, first_rect.width - 72.0)

        warnings: list[str] = []
        ocr_engine = None
        if ocr_draft:
            try:
                from ocr_tiny import OCRUnavailable, _engine
                ocr_engine = _engine()
            except OCRUnavailable as exc:
                raise ConversionError("--ocr-draft 不可用：%s" % exc) from exc
            warnings.append("已按显式 --ocr-draft 模式运行：无文本层页面使用本地 RapidOCR PP-OCRv6 tiny 草稿；"
                            "这不是 PDF 原生文本层，也不是原生 Word 表格，必须人工在 Word 中核对后再使用。")
        report_pages = []
        total_tables = total_images = 0

        for page_index, page_no in enumerate(selected):
            page = source[page_no - 1]
            page_text = page.get_text("text")
            if not norm(page_text):
                if not ocr_draft:
                    raise ConversionError(
                        "第 %d 页没有可提取文本层（扫描页或纯图片页）。默认不做 OCR；"
                        "如确需草稿并接受人工核对，请显式加 --ocr-draft（本地 RapidOCR tiny，非原生文本层）。"
                        % page_no
                    )

            table_items = []
            ocr_items = []
            if ocr_draft and not norm(page_text):
                try:
                    import numpy as np
                    pix = page.get_pixmap(dpi=180, alpha=False)
                    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
                        pix.height, pix.width, pix.n)[:, :, :3][:, :, ::-1]
                    result = ocr_engine(arr)
                    def _as_list(value):
                        if value is None:
                            return []
                        return [item.tolist() if hasattr(item, "tolist") else item for item in value]

                    for index, (text, score, box) in enumerate(zip(
                            _as_list(getattr(result, "txts", None)),
                            _as_list(getattr(result, "scores", None)),
                            _as_list(getattr(result, "boxes", None)))):
                        box_values = box.tolist() if hasattr(box, "tolist") else box
                        top = min(p[1] for p in box_values) if box_values else index * 20
                        left = min(p[0] for p in box_values) if box_values else 0
                        ocr_items.append((top, left, "ocr", {
                            "text": str(text), "score": float(score) if score is not None else None,
                        }))
                        if score is not None and float(score) < 0.6:
                            warnings.append("第 %d 页 OCR 第 %d 行置信度 %.2f 较低，请人工核对。" % (
                                page_no, index + 1, float(score)))
                    warnings.append("第 %d 页无原生文本层：使用了 RapidOCR tiny OCR 草稿（%d 行），须人工核对。" % (
                        page_no, len(ocr_items)))
                except Exception as exc:
                    raise ConversionError("第 %d 页 OCR 草稿失败：%s: %s" % (
                        page_no, type(exc).__name__, exc)) from exc
            try:
                # OCR'd pages are raster text; do not pretend geometric table
                # extraction produced a native Word table.
                table_source = [] if ocr_items else _find_tables(page).tables
                for table in table_source:
                    spec = _table_spec(table)
                    if not spec.get("complex") and spec.get("rows", 0) >= 2 and spec.get("cols", 0) >= 1:
                        table_items.append((pymupdf.Rect(table.bbox), spec))
                    elif spec.get("complex") and spec.get("reason") in ("含合并单元格", "单元格跨行合并"):
                        warnings.append(
                            "第 %d 页有一张%s的表格，属于复杂表格，未转为原生 Word 表；其文字保留在正文中，请人工核对。" % (
                                page_no, spec["reason"])
                        )
                    elif spec.get("rows", 0) >= 2 and spec.get("cols", 0) >= 1:
                        warnings.append(
                            "第 %d 页有一张表格未能可靠识别（%s），已按正文文字保留，请人工核对。" % (
                                page_no, spec.get("reason", "未知原因"))
                        )
            except Exception as exc:
                warnings.append("第 %d 页表格检测失败，表格可能已按文字输出：%s" % (page_no, exc))
            table_rects = [rect for rect, _ in table_items]
            # Complex/reported tables are left in the body text (with a warning)
            # so their characters are not lost; simple extracted tables are
            # excluded from the text stream to avoid duplication.

            image_items = []
            # On an OCR-draft raster page the embedded images are the scanned
            # page components (often one full-page scan); never duplicate the
            # full-page bitmap alongside the text draft.
            for info in ([] if ocr_items else page.get_image_info(xrefs=True)):
                bbox = info.get("bbox")
                xref = info.get("xref")
                if bbox is None or not xref:
                    continue
                rect = pymupdf.Rect(bbox)
                if rect.width <= 1 or rect.height <= 1:
                    continue
                try:
                    raw = source.extract_image(xref)
                except Exception:
                    raw = None
                if not raw or not raw.get("image"):
                    warnings.append("第 %d 页有图片无法提取（xref %s）" % (page_no, xref))
                    continue
                area_pct = (rect.width * rect.height) / (page.rect.width * page.rect.height) * 100.0
                if area_pct >= FULL_PAGE_IMAGE_AREA_PCT:
                    warnings.append(
                        "第 %d 页有接近整页的图片（面积约 %.0f%%），仍作为独立图片嵌入；请检查是否属于复杂版面。"
                        % (page_no, area_pct)
                    )
                image_items.append((rect, raw["image"]))

            def in_any_table(bbox) -> bool:
                rect = pymupdf.Rect(bbox)
                cx, cy = (rect.x0 + rect.x1) / 2.0, (rect.y0 + rect.y1) / 2.0
                return any(tr.x0 - 1 <= cx <= tr.x1 + 1 and tr.y0 - 1 <= cy <= tr.y1 + 1 for tr in table_rects)

            text_blocks = []
            for block in page.get_text("dict").get("blocks", []):
                if block.get("type") != 0:
                    continue
                bbox = block.get("bbox", (0, 0, 0, 0))
                if in_any_table(bbox):
                    continue
                # Complex/unreliably detected tables are not in table_rects,
                # so their text naturally falls through to the body stream;
                # the warning above tells the user to check it manually.
                if not any(block.get("lines", [])):
                    continue
                text_blocks.append((pymupdf.Rect(block.get("bbox", (0, 0, 0, 0))), block))

            items = []
            for rect, block in text_blocks:
                items.append((rect.y0, rect.x0, "text", block))
            for rect, spec in table_items:
                items.append((rect.y0, rect.x0, "table", spec))
            for rect, image_bytes in image_items:
                items.append((rect.y0, rect.x0, "image", (rect, image_bytes)))
            items.sort(key=lambda item: (round(item[0], 1), round(item[1], 1)))
            if ocr_items:
                # Cluster OCR lines into visual rows (slightly rotated boxes can
                # differ by a few pixels in y), then order left-to-right.
                ocr_items.sort(key=lambda item: (item[0], item[1]))
                rows = []
                for top, left, _, payload in ocr_items:
                    if rows and abs(top - rows[-1][0]) <= 12.0:
                        rows[-1][1].append((left, payload))
                    else:
                        rows.append([top, [(left, payload)]])
                for row_top, row_cells in rows:
                    for left, payload in sorted(row_cells, key=lambda cell: cell[0]):
                        items.append((row_top, left, "ocr", payload))

            if page_index:
                word_doc.add_page_break()
            page_img_count = 0
            page_table_count = 0
            page_ocr_lines = 0
            for _, _, kind, payload in items:
                if kind == "text":
                    _add_text_block(word_doc, payload)
                elif kind == "ocr":
                    paragraph = word_doc.add_paragraph()
                    paragraph.paragraph_format.space_after = Pt(2)
                    run = paragraph.add_run(payload["text"])
                    run.font.name = "Calibri"
                    run.font.size = Pt(11)
                    _set_east_asian_font(run)
                    page_ocr_lines += 1
                elif kind == "table":
                    _add_table(word_doc, payload, usable_width_pt)
                    word_doc.add_paragraph()
                    page_table_count += 1
                    total_tables += 1
                elif kind == "image":
                    rect, image_bytes = payload
                    width_pt = min(usable_width_pt, max(24.0, rect.width))
                    try:
                        word_doc.add_picture(io.BytesIO(image_bytes), width=Pt(width_pt))
                        page_img_count += 1
                        total_images += 1
                    except Exception as exc:
                        warnings.append("第 %d 页图片嵌入失败：%s" % (page_no, exc))

            report_pages.append({
                "page": page_no,
                "text_source": ("ocr:rapidocr_tiny" if ocr_items else "pdf_text_layer"),
                "text_chars": len(norm(page_text)) if norm(page_text) else sum(
                    len(norm(i[3]["text"])) for i in ocr_items),
                "tables": page_table_count, "images": page_img_count,
                "ocr_lines": page_ocr_lines,
            })

        temp_handle = tempfile.NamedTemporaryFile(
            prefix=".pdf-docx-", suffix=".docx", dir=str(docx_path.parent), delete=False)
        temp_path = Path(temp_handle.name)
        temp_handle.close()
        try:
            word_doc.save(str(temp_path))
            temp_path.replace(docx_path)
        finally:
            if temp_path.exists():
                temp_path.unlink()

        return {
            "schema": 1, "tool": "pdf_to_docx", "tool_version": TOOL_VERSION,
            "generated_at": datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds"),
            "source": {"pdf": str(pdf_path), "bytes": pdf_path.stat().st_size,
                       "sha256": sha256_file(pdf_path), "pages": total_pages},
            "output": {"docx": str(docx_path), "bytes": docx_path.stat().st_size,
                       "sha256": sha256_file(docx_path)},
            "selected_pages": selected, "max_pages": max_pages,
            "totals": {"pages": len(selected), "tables": total_tables, "images": total_images},
            "warnings": warnings, "pages": report_pages,
            "scope": [
                "仅适用于带文本层的简单 PDF 文档的流式重排；复杂版式不适用",
                "扫描页默认拒绝；仅显式 --ocr-draft 时用本地 RapidOCR tiny 生成 OCR 文字草稿（非原生层），须人工核对",
                "复杂图表/公式/多栏版面、复杂合并表格不支持",
                "保留文字、图片和检测到的表格为原生 Word 对象，不保证像素级版式一致",
            ],
            "ocr_draft": bool(ocr_draft),
            "text_sources": {str(p["page"]): p["text_source"] for p in report_pages},
            "status": "PASS_WITH_WARNINGS" if warnings else "PASS",
        }
    finally:
        source.close()


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="简单 PDF → 可编辑 DOCX（v0.3.0）")
    parser.add_argument("pdf")
    parser.add_argument("docx")
    parser.add_argument("--pages", help="1-based，如 1-3,5；默认全部页")
    parser.add_argument("--max-pages", type=int, default=MAX_PAGES_DEFAULT,
                        help="最多转换页数（默认 %d）" % MAX_PAGES_DEFAULT)
    parser.add_argument("--report", help="写出转换报告 JSON 的路径")
    parser.add_argument("--ocr-draft", action="store_true",
                        help="显式可选 OCR 草稿：无文本层页面用本地 RapidOCR tiny 输出 Ocr 段落（非原生文本层/非原生表，须人工核对）")
    args = parser.parse_args(argv)
    try:
        pages = None
        if args.pages:
            pages = parse_pages(args.pages, 10 ** 9)
        report = convert_pdf_to_docx(Path(args.pdf), Path(args.docx), pages=pages,
                                     max_pages=args.max_pages, ocr_draft=args.ocr_draft)
        text = json.dumps(report, ensure_ascii=False, indent=2)
        if args.report:
            report_path = Path(args.report).resolve()
            report_path.parent.mkdir(parents=True, exist_ok=True)
            report_path.write_text(text + "\n", encoding="utf-8")
        print(text)
        return 0
    except ConversionError as exc:
        print("ERROR: %s" % exc, file=sys.stderr)
        return 2
    except Exception as exc:
        print("ERROR: %s: %s" % (type(exc).__name__, exc), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
