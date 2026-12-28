# -*- coding: utf-8 -*-
"""Static self-check for the pdf-reverser bundle (no network, no Office).

Run: python <repo>/skill/scripts/selfcheck.py
"""
import json
import pathlib
import py_compile
import re
import sys
import xml.etree.ElementTree as ET

HERE = pathlib.Path(__file__).resolve().parent
SKILL = HERE.parent
REPO = SKILL.parent


def fail(msg):
    print("FAIL:", msg)
    raise SystemExit(1)


def main():
    ok = True
    print("skill dir:", SKILL)
    print("repo dir:", REPO)
    # SKILL.md frontmatter
    raw = (SKILL / "SKILL.md").read_text(encoding="utf-8")
    m = re.match(r"^---\r?\n([\s\S]*?)\r?\n---", raw)
    if not m: fail("SKILL.md has no frontmatter")
    fm = m.group(1)
    name = re.search(r"^name:\s*(.+)$", fm, re.M).group(1).strip()
    if name != "pdf-reverser": fail("skill name is not pdf-reverser")
    if not re.search(r"^description:\s*\S", fm, re.M): fail("description missing")
    print("skill name:", name)
    # package.json
    pkg = json.loads((REPO / "package.json").read_text(encoding="utf-8"))
    if pkg.get("dsh", {}).get("bundle", {}).get("patch") != "./cordis.patch.yml": fail("dsh.bundle.patch missing")
    if "dsh" not in pkg.get("engines", {}): fail("engines.dsh missing")
    for key in ("index.js", "cordis.patch.yml", "locale/zh.json", "locale/en.json", "icon.svg", "README.md", "LICENSE"):
        if not (REPO / key).is_file(): fail("missing " + key)
    for loc in ("zh", "en"):
        meta = json.loads((REPO / "locale" / (loc + ".json")).read_text(encoding="utf-8"))
        if not meta.get("meta", {}).get("title"): fail("locale meta.title missing: " + loc)
        if loc == "zh" and meta.get("meta", {}).get("title") != "PDF逆转器":
            fail("zh locale meta.title is not PDF逆转器")
        if loc == "en" and meta.get("meta", {}).get("title") != "PDF reverser":
            fail("en locale meta.title is not PDF reverser")
        if not meta.get("meta", {}).get("description"): fail("locale meta.description missing: " + loc)
    ET.parse(REPO / "icon.svg")
    print("package/locale/icon: OK")
    # Python syntax
    for p in sorted((SKILL / "scripts").glob("*.py")):
        py_compile.compile(str(p), doraise=True)
    print("python syntax: OK")
    # runtime dependencies
    for mod in ("pymupdf", "PIL", "pptx", "docx", "lxml", "numpy"):
        try:
            m2 = __import__(mod)
            print("module", mod, getattr(m2, "__version__", "present"))
        except Exception as e:
            ok = False; print("MISSING python module:", mod, e)
    # required references
    for rel in ("references/WORKFLOW.md", "references/NATIVE-TABLES.md", "references/PITFALLS.md", "references/COMPATIBILITY.md",
                "templates/PAGE_ROUTES_TEMPLATE.md", "templates/RESULT_REPORT_TEMPLATE.md",
                "templates/PILOT_REPORT_TEMPLATE.md"):
        if not (SKILL / rel).is_file(): fail("missing " + rel)
    for script in ("compat_audit.py", "roundtrip_check.py", "image_diff.py", "save_legacy_ppt.ps1",
                   "quality_gate.py", "skill_env.py", "pdf_to_docx.py", "audit_docx.py",
                   "audit_docx_text.py", "ocr_tiny.py"):
        if not (HERE / script).is_file(): fail("missing " + script)
    for model in ("PP-OCRv6_det_tiny.onnx", "PP-OCRv6_rec_tiny.onnx"):
        model_path = SKILL / "models" / "rapidocr_tiny" / model
        if not model_path.is_file(): fail("missing OCR tiny model: " + model)
    if not (REPO / "requirements-ocr.txt").is_file(): fail("missing optional OCR requirements")
    req_lines = [line.split("#", 1)[0].strip() for line in
                 (REPO / "requirements.txt").read_text(encoding="utf-8").splitlines()]
    pinned = [line for line in req_lines if "==" in line and not line.startswith("-")]
    if len(pinned) < 6: fail("requirements.txt is not fully pinned")
    print("pinned requirements: OK (%d)" % len(pinned))
    print("references/templates: OK")
    print("SELFCHECK", "PASS" if ok else "FAIL")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
