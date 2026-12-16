# -*- coding: utf-8 -*-
"""Compare SHA-256 of old PowerPoint-rendered slide PNGs before and after appending pages.

Usage: python compare_renders.py --old-dir old_renders --new-dir new_renders --pages 1-40 --out report.txt
"""
import argparse
import hashlib
import os
import sys


def parse_pages(text):
    out = []
    for part in text.split(","):
        part = part.strip()
        if "-" in part:
            a, b = part.split("-", 1); out.extend(range(int(a), int(b) + 1))
        elif part:
            out.append(int(part))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--old-dir", required=True); ap.add_argument("--new-dir", required=True)
    ap.add_argument("--pages", default="1-40"); ap.add_argument("--out", required=True)
    args = ap.parse_args()
    pages = parse_pages(args.pages)
    lines = ["# old-page PowerPoint render SHA-256 compare",
             "# baseline dir: " + args.old_dir, "# final dir: " + args.new_dir]
    same = 0; diffs = []
    for p in pages:
        n = "slide%02d.png" % p
        old = os.path.join(args.old_dir, n); new = os.path.join(args.new_dir, n)
        if not (os.path.isfile(old) and os.path.isfile(new)):
            lines.append("%s missing (%s | %s)" % (n, os.path.isfile(old), os.path.isfile(new)))
            diffs.append(n); continue
        h1 = hashlib.sha256(open(old, "rb").read()).hexdigest().upper()
        h2 = hashlib.sha256(open(new, "rb").read()).hexdigest().upper()
        eq = h1 == h2; same += eq
        lines.append("%s %s %s" % (n, h1, "SAME" if eq else "DIFF"))
        if not eq: diffs.append(n)
    lines.append("identical=%d/%d changed=%s" % (same, len(pages), ",".join(diffs)))
    open(args.out, "w", encoding="utf-8").write("\n".join(lines) + "\n")
    print("identical", same, "/", len(pages), "diff", diffs)
    sys.exit(1 if diffs else 0)


if __name__ == "__main__":
    main()
