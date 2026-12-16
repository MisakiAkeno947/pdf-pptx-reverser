# -*- coding: utf-8 -*-
"""Pixel metrics between two directories of slideNN.png (e.g. before/after a legacy round trip).

Usage: python image_diff.py <dirA> <dirB> --pages 1-50 [--out metrics.tsv]
Reports per-page MAE (0-255) and pct of pixels with max channel diff > 20.
Metrics are auxiliary; always inspect the actual PowerPoint renders.
"""
import argparse, os, sys
import numpy as np
from PIL import Image


def parse_pages(text):
    out = []
    for part in text.split(","):
        part = part.strip()
        if "-" in part:
            a, b = part.split("-", 1); out.extend(range(int(a), int(b) + 1))
        elif part: out.append(int(part))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("dirA"); ap.add_argument("dirB")
    ap.add_argument("--pages", default="1-50"); ap.add_argument("--out")
    args = ap.parse_args()
    pages = parse_pages(args.pages)
    rows = []; maes = []; pcts = []
    for p in pages:
        a = Image.open(os.path.join(args.dirA, "slide%02d.png" % p)).convert("RGB")
        b = Image.open(os.path.join(args.dirB, "slide%02d.png" % p)).convert("RGB")
        if a.size != b.size: b = b.resize(a.size)
        aa = np.asarray(a).astype(np.int16); bb = np.asarray(b).astype(np.int16)
        d = np.abs(aa - bb)
        mae = float(d.mean()); pct = float((d.max(axis=2) > 20).mean() * 100.0)
        rows.append((p, mae, pct)); maes.append(mae); pcts.append(pct)
    lines = ["page\tMAE_0_255\tpct_maxdiff_gt20"] + ["%d\t%.3f\t%.2f%%" % r for r in rows]
    lines.append("MEAN\t%.3f\t%.2f%%" % (sum(maes) / len(maes), sum(pcts) / len(pcts)))
    text = "\n".join(lines) + "\n"
    if args.out:
        open(args.out, "w", encoding="utf-8").write(text)
    print(text)


if __name__ == "__main__":
    main()
