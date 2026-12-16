# -*- coding: utf-8 -*-
"""NFKC/whitespace-insensitive character-multiset audit: source PDF vs final PPTX.

Usage: python audit_text.py <pdf> <pptx> <start> <end> [--out json]
Exit 0 only if every page has missing=0 and extra=0.
"""
import argparse
import collections
import json
import sys
import unicodedata
import zipfile

import pymupdf as fitz
from lxml import etree

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def norm(text):
    return "".join(ch for ch in unicodedata.normalize("NFKC", text) if not ch.isspace())


def slide_text(z, n):
    root = etree.fromstring(z.read("ppt/slides/slide%d.xml" % n))
    return "".join(el.text or "" for el in root.iter(A + "t"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf"); ap.add_argument("pptx")
    ap.add_argument("start", type=int); ap.add_argument("end", type=int)
    ap.add_argument("--out")
    args = ap.parse_args()
    doc = fitz.open(args.pdf)
    z = zipfile.ZipFile(args.pptx)
    out = {}
    errors = []
    for p in range(args.start, args.end + 1):
        src = norm(doc[p - 1].get_text("text"))
        dst = norm(slide_text(z, p))
        cs, ct = collections.Counter(src), collections.Counter(dst)
        missing, extra = cs - ct, ct - cs
        out["page%d" % p] = {"pdf_chars": len(src), "pptx_chars": len(dst),
                             "missing_chars": dict(missing), "extra_chars": dict(extra)}
        print("page%d pdf=%d pptx=%d missing=%d extra=%d" % (
            p, len(src), len(dst), sum(missing.values()), sum(extra.values())))
        if missing or extra:
            print("  missing", dict(missing), "extra", dict(extra))
            errors.append(p)
    if args.out:
        open(args.out, "w", encoding="utf-8").write(json.dumps(out, ensure_ascii=False, indent=2) + "\n")
    print("error_pages", errors)
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
