# -*- coding: utf-8 -*-
"""SHA-256 manifest + ZIP verifier.

  python manifest.py make <root> [--out manifest_sha256.txt]
  python manifest.py verify <root> <manifest> [--zip handoff.zip]

' make' excludes the manifest itself, __pycache__ and .pptx-build-* directories.
Line format: <SHA256> <bytes> <relative/posix/path>.
'verify' checks every file, and with --zip checks testzip, that all listed files
are in the ZIP, and that the only unlisted ZIP entry is the manifest itself.
"""
import argparse
import hashlib
import pathlib
import os
import sys
import zipfile


def make(root, out):
    root = pathlib.Path(root).resolve()
    outpath = (root / out).resolve() if not os.path.isabs(out) else pathlib.Path(out).resolve()
    files = []
    for p in root.rglob("*"):
        if not p.is_file(): continue
        rel = p.relative_to(root).as_posix()
        if p.resolve() == outpath: continue
        if any(part == "__pycache__" or part.startswith(".pptx-build-") for part in p.parts):
            continue
        files.append((rel, p))
    files.sort(key=lambda x: x[0].lower())
    lines = ["# SHA-256 manifest - PDF to editable PPTX handoff (generic generator)",
             "# files=%d" % len(files)]
    for rel, p in files:
        h = hashlib.sha256(p.read_bytes()).hexdigest().upper()
        lines.append("%s %12d  %s" % (h, p.stat().st_size, rel))
    outpath.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print("wrote", outpath, "files", len(files))


def verify(root, manifest, zip_path):
    root = pathlib.Path(root).resolve()
    lines = (root / manifest).read_text(encoding="utf-8").splitlines()
    bad = []; n = 0; names = set()
    for ln in lines:
        if not ln or ln.startswith("#"): continue
        h, size, rel = ln.split(None, 2); rel = rel.strip(); names.add(rel); n += 1
        p = root / rel
        if not p.is_file(): bad.append((rel, "missing")); continue
        if hashlib.sha256(p.read_bytes()).hexdigest().upper() != h: bad.append((rel, "hash"))
        if p.stat().st_size != int(size): bad.append((rel, "size"))
    print("manifest_checked", n, "bad", len(bad)); print(bad[:20])
    ok = not bad
    if zip_path:
        z = zipfile.ZipFile(zip_path)
        print("zip testzip:", z.testzip())
        ns = set(z.namelist())
        missing = sorted(names - ns)
        extra = sorted(ns - names - {manifest})
        print("manifest files missing in zip", missing[:10], len(missing))
        print("zip includes manifest:", manifest in ns)
        print("zip entries", len(ns), "unlisted(other than manifest):", extra[:20], len(extra))
        if z.testzip() is not None or missing or extra or manifest not in ns:
            ok = False
    print("verify exit", 0 if ok else 1)
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    m = sub.add_parser("make"); m.add_argument("root"); m.add_argument("--out", default="manifest_sha256.txt")
    v = sub.add_parser("verify"); v.add_argument("root"); v.add_argument("manifest"); v.add_argument("--zip")
    a = ap.parse_args()
    if a.cmd == "make": make(a.root, a.out)
    else: verify(a.root, a.manifest, a.zip)
