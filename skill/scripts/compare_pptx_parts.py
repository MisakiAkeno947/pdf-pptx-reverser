# -*- coding: utf-8 -*-
"""Compare the ZIP parts of two PPTX files and enforce old-slide immutability.

Usage: python compare_pptx_parts.py --old baseline.pptx --new final.pptx --out diff.txt
Only five package-level parts may differ when pages are appended:
  [Content_Types].xml, docProps/app.xml, docProps/core.xml,
  ppt/presentation.xml, ppt/_rels/presentation.xml.rels
Any changed old slide XML or old asset is reported and makes the command exit 1.
"""
import argparse
import hashlib
import os
import sys
import zipfile

EXPECTED = {"[Content_Types].xml", "docProps/app.xml", "docProps/core.xml",
            "ppt/presentation.xml", "ppt/_rels/presentation.xml.rels"}


def sha(z, name):
    return hashlib.sha256(z.read(name)).hexdigest().upper()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--old", required=True); ap.add_argument("--new", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    zo = zipfile.ZipFile(args.old)
    zn = zipfile.ZipFile(args.new)
    oldnames = set(zo.namelist()); newnames = set(zn.namelist())
    same, diff, missing = [], [], []
    for n in sorted(oldnames):
        if n not in newnames:
            missing.append(n); continue
        (same if sha(zo, n) == sha(zn, n) else diff).append(n)
    added = sorted(newnames - oldnames)
    old_slides_changed = [n for n in diff if n.startswith("ppt/slides/slide")
                          and n.endswith(".xml")]
    unexpected = sorted(set(diff) - EXPECTED)
    lines = ["# ZIP part comparison",
             "baseline_pptx=%s" % args.old, "final_pptx=%s" % args.new,
             "baseline_zip_entries=%d" % len(oldnames), "final_zip_entries=%d" % len(newnames),
             "identical=%d" % len(same), "changed=%d" % len(diff),
             "missing=%d" % len(missing), "added=%d" % len(added),
             "", "## CHANGED (pre-existing)"] + diff
    lines += ["", "## MISSING"] + missing
    lines += ["", "## ADDED"] + added
    lines += ["", "## IDENTICAL"] + same
    open(args.out, "w", encoding="utf-8").write("\n".join(lines) + "\n")
    print("old", len(oldnames), "new", len(newnames), "identical", len(same),
          "changed", len(diff), "missing", len(missing), "added", len(added))
    print("CHANGED:\n" + "\n".join(diff))
    print("changed_is_expected_5", set(diff) == EXPECTED)
    print("old_slides_changed", old_slides_changed)
    print("unexpected_changed", unexpected[:20], len(unexpected))
    print("zip testzip new", zn.testzip())
    if missing or unexpected or old_slides_changed or zn.testzip() is not None:
        sys.exit(1)


if __name__ == "__main__":
    main()
