#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Structural audit of a DOCX (v0.3.0): native text/tables/pictures counts.

Usage:
  python audit_docx.py <file.docx> [--out report.json]

This checks ZIP/XML integrity and structural DOCX properties. It does not
render Word or replace a visual review.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import sys
import zipfile
from pathlib import Path

from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def norm(text: str) -> str:
    return "".join(ch for ch in text if not ch.isspace())


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest().upper()


def audit_docx(path: Path) -> dict:
    path = Path(path).resolve()
    with zipfile.ZipFile(path) as archive:
        bad = archive.testzip()
        if bad is not None:
            raise ValueError("DOCX ZIP 损坏：%s" % bad)
        if "word/document.xml" not in archive.namelist():
            raise ValueError("不是有效的 Word 文档：缺少 word/document.xml")
        root = etree.fromstring(archive.read("word/document.xml"))
    body = root.find(W + "body")
    if body is None:
        raise ValueError("word/document.xml 缺少 w:body")
    paragraphs = body.findall(".//" + W + "p")
    tables = body.findall(".//" + W + "tbl")
    table_rows = sum(len(t.findall(W + "tr")) for t in tables)
    table_cells = sum(len(t.findall(W + "tr/" + W + "tc")) for t in tables)
    merged_cells = (
        sum(1 for _ in body.iter(W + "gridSpan"))
        + sum(1 for _ in body.iter(W + "vMerge"))
        + sum(1 for _ in body.iter(W + "hMerge"))
    )
    pictures = len(list(body.iter(W + "drawing")))
    page_breaks = sum(
        1 for br in body.iter(W + "br")
        if br.get(W + "type") == "page"
    )
    text_chars = len(norm("".join(t.text or "" for t in body.iter(W + "t"))))

    # Split text at explicit page breaks for per-page text comparison.
    chunks = []
    current = []
    for elem in body.iter():
        if elem.tag == W + "t":
            current.append(elem.text or "")
        elif elem.tag == W + "br" and elem.get(W + "type") == "page":
            chunks.append("".join(current))
            current = []
    chunks.append("".join(current))
    nonempty_paragraphs = sum(1 for p in paragraphs if any((t.text or "") for t in p.iter(W + "t")))
    return {
        "docx": str(path),
        "bytes": path.stat().st_size,
        "sha256": _sha256(path),
        "paragraphs": len(paragraphs),
        "nonempty_paragraphs": nonempty_paragraphs,
        "tables": len(tables),
        "table_rows": table_rows,
        "table_cells": table_cells,
        "merged_cell_markers": merged_cells,
        "has_merged_tables": merged_cells > 0,
        "pictures": pictures,
        "page_breaks": page_breaks,
        "text_chars": text_chars,
        "per_page_text": chunks,
        "status": "PASS",
    }


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="DOCX 结构审计")
    parser.add_argument("docx")
    parser.add_argument("--out")
    args = parser.parse_args(argv)
    try:
        report = audit_docx(Path(args.docx))
    except Exception as exc:
        print("ERROR: 无法审计 DOCX：%s" % exc, file=sys.stderr)
        return 1
    text = json.dumps(report, ensure_ascii=False, indent=2)
    if args.out:
        path = Path(args.out).resolve()
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text + "\n", encoding="utf-8")
    print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
