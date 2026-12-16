# -*- coding: utf-8 -*-
"""Extract PDF image xrefs as independent assets, with smask compositing and optional crop.

Spec JSON:
{
  "out_dir": "images",
  "items": [
    {"xref": 485, "out": "p41_photo_duzishan_sulfur", "pages": "41",
     "description": "site photo"},
    {"xref": 503, "out": "p43_cert_01", "crop": [0, 0, 508, 1134],
     "description": "certificate (visible area above footer only)"},
    {"xref": 181, "match_existing": ["p21_logo_sinopec.jpg"]}
  ]
}
Usage: python pdf_image_extract.py <pdf> <spec.json> [--out-dir DIR] [--manifest out.json]

- With smask the main image + soft mask are composited into an RGBA PNG.
- crop is in ORIGINAL IMAGE PIXELS and is applied after compositing.
- match_existing compares the raw extracted xref bytes' SHA-256 with existing
  files and writes only verification rows (not useful for smask assets).
- The manifest records original dimensions, saved dimensions, crop and SHA-256.
"""
import argparse
import hashlib
import io
import json
import os
import sys

import pymupdf as fitz
from PIL import Image


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf"); ap.add_argument("spec")
    ap.add_argument("--out-dir"); ap.add_argument("--manifest")
    args = ap.parse_args()
    spec = json.load(open(args.spec, encoding="utf-8"))
    items = spec.get("items", spec if isinstance(spec, list) else [])
    out_dir = args.out_dir or spec.get("out_dir") or "images"
    os.makedirs(out_dir, exist_ok=True)
    manifest_path = args.manifest or os.path.splitext(args.spec)[0] + "_manifest.json"
    doc = fitz.open(args.pdf)
    manifest = []
    reuse = []
    for item in items:
        xref = int(item["xref"])
        info = doc.extract_image(xref)
        smask = info.get("smask", 0) or 0
        ext = info.get("ext", "png")
        if "match_existing" in item:
            raw_hash = hashlib.sha256(info["image"]).hexdigest()
            for fn in item["match_existing"]:
                path = fn if os.path.isabs(fn) else os.path.join(out_dir, fn)
                cur = hashlib.sha256(open(path, "rb").read()).hexdigest()
                reuse.append({"xref": xref, "file": fn, "raw_sha256": raw_hash,
                              "existing_sha256": cur, "identical": cur == raw_hash})
                print("reuse", xref, fn, cur == raw_hash)
            continue
        if smask:
            base = Image.open(io.BytesIO(info["image"])).convert("RGBA")
            mi = doc.extract_image(smask)
            mask = Image.open(io.BytesIO(mi["image"])).convert("L")
            if mask.size != base.size:
                mask = mask.resize(base.size)
            base.putalpha(mask)
            im = base
            fn = item["out"] if "." in os.path.basename(item["out"]) else item["out"] + ".png"
        else:
            im = Image.open(io.BytesIO(info["image"]))
            fn = item["out"] if "." in os.path.basename(item["out"]) else item["out"] + (".jpg" if ext in ("jpeg", "jpg") else "." + ext)
        if item.get("crop"):
            im = im.crop(tuple(item["crop"]))
            if fn.lower().endswith((".jpg", ".jpeg")):
                fn = os.path.splitext(fn)[0] + ".png"
        path = os.path.join(out_dir, os.path.basename(fn))
        if item.get("crop") or smask:
            im.save(path)  # RGBA needs PNG; a crop re-encodes safely
        else:
            open(path, "wb").write(info["image"])
        b = open(path, "rb").read()
        manifest.append({"xref": xref, "smask": smask, "file": os.path.basename(fn),
                         "pages": item.get("pages"), "description": item.get("description"),
                         "width": info["width"], "height": info["height"],
                         "saved_width": im.width, "saved_height": im.height,
                         "crop_px": item.get("crop"), "bytes": len(b),
                         "sha256": hashlib.sha256(b).hexdigest()})
        print("saved", os.path.basename(fn), im.width, im.height, "orig", info["width"], info["height"])
    out = {"images": manifest, "reused": reuse}
    open(manifest_path, "w", encoding="utf-8").write(json.dumps(out, ensure_ascii=False, indent=2) + "\n")
    print("wrote manifest:", manifest_path, "new", len(manifest), "reused", len(reuse))


if __name__ == "__main__":
    main()
