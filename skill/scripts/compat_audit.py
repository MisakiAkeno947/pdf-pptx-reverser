# -*- coding: utf-8 -*-
"""Baseline OOXML compatibility audit (PowerPoint 2007-safe namespaces).

Usage:
  python compat_audit.py final.pptx [--out report.json] [--fix clean.pptx]

The audit is a structural baseline check for the ECMA-376 1st edition (Office
2007) vocabulary. It flags any element namespace outside the 2006/standard
set (for example PowerPoint 2010 p14 extensions), reports XML problems,
internal relationship targets that do not resolve, and counts slides/tables.

--fix writes a new PPTX with extension lists that contain non-baseline
namespaces removed (presentationPr image-edit metadata etc.). Nothing else is
changed. Always re-open the result in PowerPoint afterwards.

This is not a substitute for testing on every historical Office build: it is
the highest static compatibility baseline available without those builds.
"""
import argparse
import collections
import json
import os
import re
import sys
import zipfile
from lxml import etree

BASELINE = {
    "http://schemas.openxmlformats.org/drawingml/2006/main",
    "http://schemas.openxmlformats.org/presentationml/2006/main",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://schemas.openxmlformats.org/package/2006/relationships",
    "http://schemas.openxmlformats.org/package/2006/content-types",
    "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
    "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "http://purl.org/dc/elements/1.1/",
    "http://purl.org/dc/terms/",
    "http://purl.org/dc/dcmitype/",
    "http://www.w3.org/2001/XMLSchema-instance",
    "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "http://www.w3.org/XML/1998/namespace",
}


def analyze(path):
    z = zipfile.ZipFile(path)
    bad = z.testzip()
    ns = collections.Counter(); files = collections.defaultdict(set); local = collections.Counter()
    prsts = collections.Counter(); bad_xml = []
    nslides = 0; ntables = 0; ntext = 0
    for n in z.namelist():
        if n.endswith(".xml"):
            try:
                root = etree.fromstring(z.read(n))
            except Exception as e:
                bad_xml.append([n, str(e)]); continue
            local[root.tag.split("}")[-1] if "}" in root.tag else root.tag] += 1
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", n): nslides += 1
            for el in root.iter():
                q = etree.QName(el); u = q.namespace or ""
                ns[u] += 1; files[u].add(n)
                ln = q.localname
                if ln == "prstGeom":
                    prsts[el.get("prst")] += 1
                if ln == "t": ntext += 1
            ntables += len(root.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}tbl"))
    non = []
    for u, c in ns.items():
        if u not in BASELINE:
            non.append({"uri": u, "count": c, "files": sorted(files[u])[:20]})
    # internal relationship targets resolve?
    broken = []
    names = set(z.namelist())
    for n in z.namelist():
        if not n.endswith(".rels"): continue
        root = etree.fromstring(z.read(n))
        # part directory = parent of _rels of the source part
        base = os.path.dirname(os.path.dirname(n))
        for rel in root:
            if rel.get("TargetMode") == "External": continue
            t = rel.get("Target", "")
            if t.startswith("/"): target = t.lstrip("/")
            else: target = os.path.normpath(os.path.join(base, t)).replace("\\", "/")
            if target.startswith("../"): target = target[3:]
            if target not in names:
                broken.append([n, rel.get("Id"), t, target])
    return {"pptx": os.path.abspath(path), "zip_testzip": bad, "slides": nslides,
            "tables": ntables, "text_runs": ntext,
            "namespaces": {k: v for k, v in ns.items()},
            "non_baseline_namespaces": non, "prstGeom": dict(prsts),
            "bad_xml": bad_xml, "broken_relationships": broken,
            "baseline_2007_clean": (not non and not bad_xml and not broken and bad is None)}


def fix(in_pptx, out_path):
    z = zipfile.ZipFile(in_pptx); out = zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED)
    changed = []
    for info in z.infolist():
        data = z.read(info.filename)
        if info.filename.endswith(".xml"):
            try:
                root = etree.fromstring(data)
                removed = 0
                for el in list(root.iter()):
                    q = etree.QName(el)
                    if q.localname == "extLst":
                        has_nonbaseline = any((etree.QName(d).namespace or "") not in BASELINE for d in el.iter())
                        if has_nonbaseline:
                            parent = el.getparent()
                            if parent is not None:
                                parent.remove(el); removed += 1
                if removed:
                    changed.append({"part": info.filename, "removed_extLst": removed})
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            except Exception:
                pass
        out.writestr(info, data)
    out.close()
    return changed


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx"); ap.add_argument("--out"); ap.add_argument("--fix")
    args = ap.parse_args()
    rep = analyze(args.pptx)
    print("slides", rep["slides"], "tables", rep["tables"], "text_runs", rep["text_runs"])
    print("baseline_2007_clean", rep["baseline_2007_clean"])
    for x in rep["non_baseline_namespaces"]:
        print("NON-BASELINE", x["count"], x["uri"], x["files"][:3])
    if rep["bad_xml"]: print("BAD XML", rep["bad_xml"][:3])
    if rep["broken_relationships"]: print("BROKEN RELS", rep["broken_relationships"][:3])
    if args.out:
        open(args.out, "w", encoding="utf-8").write(json.dumps(rep, ensure_ascii=False, indent=2) + "\n")
    rc = 0 if rep["baseline_2007_clean"] else 1
    if args.fix:
        changed = fix(args.pptx, args.fix)
        print("FIXED ->", os.path.abspath(args.fix), changed)
        rep2 = analyze(args.fix)
        rep2["fix_changes"] = changed
        if args.out:
            open(args.out, "w", encoding="utf-8").write(json.dumps({"original": rep, "fixed": rep2}, ensure_ascii=False, indent=2) + "\n")
        print("fixed baseline_2007_clean", rep2["baseline_2007_clean"],
              "slides", rep2["slides"], "tables", rep2["tables"])
        rc = 0 if rep2["baseline_2007_clean"] else 1
    sys.exit(rc)


if __name__ == "__main__":
    main()
