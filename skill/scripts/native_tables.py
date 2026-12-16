# -*- coding: utf-8 -*-
"""Insert or verify native PowerPoint tables from a JSON table payload.

Payload schema (one entry is enough for a pilot):
{
  "tables": [{
    "page": 47, "name": "p47_international_projects",
    "bbox_pt": [left, top, right, bottom],
    "column_widths_pt": [...], "row_heights_pt": [...],
    "header_rows": 1,
    "merges": [{"row":0,"col":1,"row_span":1,"col_span":2}],
    "cells": [["..."]],
    "style": {
      "header": {STYLE}, "first_column": {STYLE},
      "columns": {"1": {STYLE}}, "body": {STYLE}
    }
  }]
}
STYLE = {"fill":"#5B9BD5","font":"Microsoft YaHei","ea":"Microsoft YaHei",
         "size":12.0,"bold":true,"color":"#FFFFFF","align":"center",
         "margins":[0.8,0.8,0.1,0.1],"line_spacing":1.0}

The slot in the raw PPTX is a shape named pNN-native-table-slot.
Requires python-pptx. Verify checks text, merges, fill, fonts, size, bold,
colour, alignment and geometry; PowerPoint COM row-height measurement is a
separate mandatory acceptance step (inspect_ppt_table_rows.ps1 +
table_height_check.py).
"""
import argparse
import json
import os
import re
import sys

from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement

DEFAULT_STYLE = {
    "fill": "#EAEFF7", "font": "Microsoft YaHei", "ea": "Microsoft YaHei",
    "size": 12.0, "bold": False, "color": "#000000", "align": "center",
    "margins": [0.5, 0.5, 0.1, 0.1], "line_spacing": 1.0,
}


def rgb(hexstr):
    return RGBColor.from_string(str(hexstr).lstrip("#").upper())


def set_run_font(run, name, size_pt, bold, color, ea=None):
    f = run.font
    f.name = name
    f.size = Pt(size_pt)
    f.bold = bool(bold)
    f.color.rgb = rgb(color)
    rPr = run._r.get_or_add_rPr()
    for old in list(rPr.findall(qn("a:ea"))):
        rPr.remove(old)
    ea_el = OxmlElement("a:ea")
    ea_el.set("typeface", ea or name)
    latin = rPr.find(qn("a:latin"))
    if latin is not None:
        latin.addnext(ea_el)
    else:
        rPr.append(ea_el)


def set_borders(cell, color="FFFFFF", width_pt=1.0):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for old in list(tcPr.findall(qn(tag))):
            tcPr.remove(old)
    w = str(int(Pt(width_pt)))
    for tag in ("a:lnB", "a:lnT", "a:lnR", "a:lnL"):
        ln = OxmlElement(tag)
        ln.set("w", w)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        sf = OxmlElement("a:solidFill")
        c = OxmlElement("a:srgbClr")
        c.set("val", color.lstrip("#").upper())
        sf.append(c)
        ln.append(sf)
        tcPr.insert(0, ln)


def _align(value):
    key = ("LEFT" if value == "left" else "RIGHT" if value == "right"
           else "JUSTIFY" if value == "justify" else "CENTER")
    return getattr(PP_ALIGN, key)


def _anchor(value):
    return {"top": MSO_ANCHOR.TOP, "bottom": MSO_ANCHOR.BOTTOM}.get(value, MSO_ANCHOR.MIDDLE)


def _style_for(spec, r, c):
    style = spec.get("style", {})
    if r < int(spec.get("header_rows", 0)) and "header" in style:
        return style["header"]
    if c == 0 and "first_column" in style:
        return style["first_column"]
    columns = style.get("columns", {})
    if str(c) in columns:
        return columns[str(c)]
    return style.get("body", style.get("default", DEFAULT_STYLE))


def set_cell_text(cell, text, st):
    tf = cell.text_frame
    tf.clear()
    tf.word_wrap = True
    cell.vertical_anchor = _anchor(st.get("valign", "middle"))
    margins = st.get("margins", [0.5, 0.5, 0.1, 0.1])
    cell.margin_left = Pt(margins[0])
    cell.margin_right = Pt(margins[1])
    cell.margin_top = Pt(margins[2])
    cell.margin_bottom = Pt(margins[3])
    name = st.get("font", "Microsoft YaHei")
    size_pt = float(st.get("size", 12.0))
    bold = bool(st.get("bold", False))
    color = st.get("color", "#000000")
    ea = st.get("ea", name)
    lines = text.split("\n") if text != "" else [""]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = _align(st.get("align", "center"))
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        p.line_spacing = float(st.get("line_spacing", 1.0))
        r = p.add_run()
        r.text = line
        set_run_font(r, name, size_pt, bold, color, ea=ea)
        if line == "":
            # PowerPoint otherwise applies the 18pt end-of-paragraph default
            # and grows an empty row. A 9.96pt run plus explicit end style fixes it.
            end = p._p.find(qn("a:endParaRPr"))
            if end is None:
                end = OxmlElement("a:endParaRPr")
                p._p.append(end)
            end.set("lang", "zh-CN")
            end.set("sz", str(int(round(size_pt * 100))))
            end.set("b", "1" if bold else "0")
            for child in list(end):
                end.remove(child)
            sf = OxmlElement("a:solidFill")
            sc = OxmlElement("a:srgbClr")
            sc.set("val", color.lstrip("#").upper())
            sf.append(sc)
            end.append(sf)
            lat = OxmlElement("a:latin")
            lat.set("typeface", name)
            end.append(lat)
            ea_el = OxmlElement("a:ea")
            ea_el.set("typeface", ea or name)
            end.append(ea_el)


def insert_table(slide, spec):
    rows = len(spec["cells"])
    cols = len(spec["cells"][0])
    left, top, right, bottom = spec["bbox_pt"]
    width = right - left
    height = bottom - top
    gf = slide.shapes.add_table(rows, cols,
        Emu(int(round(left * 12700))), Emu(int(round(top * 12700))),
        Emu(int(round(width * 12700))), Emu(int(round(height * 12700))))
    gf.name = spec["name"]
    table = gf.table
    table.first_row = False
    table.horz_banding = False
    table.vert_banding = False
    table.last_row = False
    table.first_col = False
    table.last_col = False
    tblPr = table._tbl.tblPr
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = OxmlElement("a:tableStyleId")
        tblPr.append(sid)
    sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    for c, w in enumerate(spec["column_widths_pt"]):
        table.columns[c].width = Pt(w)
    for r, h in enumerate(spec["row_heights_pt"]):
        table.rows[r].height = Pt(h)
    border = spec.get("border", {"color": "#FFFFFF", "width_pt": 1.0})
    for r in range(rows):
        for c in range(cols):
            cell = table.cell(r, c)
            st = _style_for(spec, r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(st.get("fill", "#EAEFF7"))
            set_borders(cell, border.get("color", "#FFFFFF"), border.get("width_pt", 1.0))
            set_cell_text(cell, "", st)
    for m in spec.get("merges", []):
        r, c, rs, cs = m["row"], m["col"], m["row_span"], m["col_span"]
        table.cell(r, c).merge(table.cell(r + rs - 1, c + cs - 1))
    covered = set()
    for m in spec.get("merges", []):
        for rr in range(m["row"], m["row"] + m["row_span"]):
            for cc in range(m["col"], m["col"] + m["col_span"]):
                if (rr, cc) != (m["row"], m["col"]):
                    covered.add((rr, cc))
    for r in range(rows):
        for c in range(cols):
            if (r, c) in covered:
                continue
            set_cell_text(table.cell(r, c), spec["cells"][r][c], _style_for(spec, r, c))
    return gf


def insert(in_pptx, payload_path, out_pptx):
    payload = json.load(open(payload_path, encoding="utf-8"))
    by_page = {int(t["page"]): t for t in payload["tables"]}
    prs = Presentation(in_pptx)
    inserted = []
    skipped = []
    for si, slide in enumerate(prs.slides, 1):
        slots = [sh for sh in list(slide.shapes) if re.fullmatch(r"p\d+-native-table-slot", sh.name or "")]
        for sh in slots:
            page = int(re.match(r"p(\d+)-", sh.name).group(1))
            if page not in by_page:
                skipped.append((si, page, sh.name))
                continue
            spec = by_page[page]
            insert_table(slide, spec)
            el = sh._element
            el.getparent().remove(el)
            inserted.append((si, page, spec["name"]))
    if not inserted and not skipped:
        raise SystemExit("no native-table placeholders found")
    if skipped:
        print("WARNING: placeholders without payload were left in place:", skipped[:20])
    prs.save(out_pptx)
    for si, page, name in inserted:
        print("inserted slide=%d page=%d table=%s" % (si, page, name))
    print("saved", os.path.abspath(out_pptx), "bytes", os.path.getsize(out_pptx))


def norm_text(s):
    s = (s or "").replace("\r", "\n").replace("\x0b", "\n")
    return "\n".join(line.strip() for line in s.split("\n"))


def verify(pptx, payload_path, out_path=None, forbid_placeholders=False):
    payload = json.load(open(payload_path, encoding="utf-8"))
    prs = Presentation(pptx)
    found = {}
    placeholders = []
    for si, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if (sh.name or "").endswith("-native-table-slot"):
                placeholders.append((si, sh.name))
            if getattr(sh, "has_table", False) and sh.has_table:
                found[sh.name] = (si, sh)
    results = []
    errors = []
    for spec in payload["tables"]:
        name = spec["name"]
        if name not in found:
            errors.append("missing native table: " + name)
            continue
        slide_no, sh = found[name]
        table = sh.table
        nrows = len(spec["cells"])
        ncols = len(spec["cells"][0])
        if len(table.rows) != nrows or len(table.columns) != ncols:
            errors.append("%s dimension mismatch: got %dx%d expected %dx%d" % (
                name, len(table.rows), len(table.columns), nrows, ncols))
        # geometry
        for got, exp, label in ((sh.left / 12700, spec["bbox_pt"][0], "left"),
                                (sh.top / 12700, spec["bbox_pt"][1], "top"),
                                (sh.width / 12700, spec["bbox_pt"][2] - spec["bbox_pt"][0], "width"),
                                (sh.height / 12700, spec["bbox_pt"][3] - spec["bbox_pt"][1], "height")):
            if abs(got - exp) > 0.06:
                errors.append("%s shape %s %.2f != %.2f" % (name, label, got, exp))
        for ci, w in enumerate(spec["column_widths_pt"]):
            if abs(table.columns[ci].width / 12700 - w) > 0.06:
                errors.append("%s column %d width mismatch" % (name, ci))
        for ri, h in enumerate(spec["row_heights_pt"]):
            if abs(table.rows[ri].height / 12700 - h) > 0.06:
                errors.append("%s row %d height mismatch" % (name, ri))
        merges = {(m["row"], m["col"]): (m["row_span"], m["col_span"]) for m in spec.get("merges", [])}
        covered = set()
        for (r, c), (rs, cs) in merges.items():
            for rr in range(r, r + rs):
                for cc in range(c, c + cs):
                    if (rr, cc) != (r, c):
                        covered.add((rr, cc))
        ok_cells = 0
        for r in range(nrows):
            for c in range(ncols):
                cell = table.cell(r, c)
                exp = norm_text(spec["cells"][r][c])
                got = norm_text(cell.text)
                if (r, c) in merges:
                    rs, cs = merges[(r, c)]
                    if not cell.is_merge_origin or cell.span_height != rs or cell.span_width != cs:
                        errors.append("%s cell(%d,%d) merge origin/span wrong" % (name, r, c))
                elif (r, c) in covered:
                    if not cell.is_spanned:
                        errors.append("%s cell(%d,%d) should be spanned" % (name, r, c))
                    if got != "":
                        errors.append("%s covered cell(%d,%d) not blank: %r" % (name, r, c, got))
                    continue
                if got != exp:
                    errors.append("%s cell(%d,%d) text mismatch: got=%r expected=%r" % (name, r, c, got, exp))
                else:
                    ok_cells += 1
                if exp != "":
                    st = _style_for(spec, r, c)
                    try:
                        fill = str(cell.fill.fore_color.rgb).upper()
                        if fill != st.get("fill", "#EAEFF7").lstrip("#").upper():
                            errors.append("%s cell(%d,%d) fill mismatch: %s vs %s" % (name, r, c, fill, st.get("fill")))
                    except Exception as e:
                        errors.append("%s cell(%d,%d) fill unreadable: %s" % (name, r, c, e))
                    p = cell.text_frame.paragraphs[0]
                    if not p.runs:
                        errors.append("%s cell(%d,%d) has no text run" % (name, r, c))
                    else:
                        run = p.runs[0]
                        if (run.font.name or "") != st.get("font", "Microsoft YaHei"):
                            errors.append("%s cell(%d,%d) font mismatch: %s vs %s" % (
                                name, r, c, run.font.name, st.get("font")))
                        rPr = run._r.find(qn("a:rPr"))
                        ea_el = rPr.find(qn("a:ea")) if rPr is not None else None
                        ea_name = ea_el.get("typeface") if ea_el is not None else ""
                        if (ea_name or "") != st.get("ea", st.get("font", "Microsoft YaHei")):
                            errors.append("%s cell(%d,%d) east-asian font mismatch: %s" % (name, r, c, ea_name))
                        try:
                            size = run.font.size.pt
                            if abs(size - float(st.get("size", 12.0))) > 0.03:
                                errors.append("%s cell(%d,%d) size mismatch: %s vs %s" % (name, r, c, size, st.get("size")))
                        except Exception as e:
                            errors.append("%s cell(%d,%d) size unreadable: %s" % (name, r, c, e))
                        if bool(run.font.bold) != bool(st.get("bold", False)):
                            errors.append("%s cell(%d,%d) bold mismatch: %s vs %s" % (
                                name, r, c, run.font.bold, st.get("bold")))
                        try:
                            col = str(run.font.color.rgb).upper()
                            if col != st.get("color", "#000000").lstrip("#").upper():
                                errors.append("%s cell(%d,%d) font color mismatch: %s vs %s" % (
                                    name, r, c, col, st.get("color")))
                        except Exception as e:
                            errors.append("%s cell(%d,%d) font color unreadable: %s" % (name, r, c, e))
                        if p.alignment is not None and p.alignment != _align(st.get("align", "center")):
                            errors.append("%s cell(%d,%d) alignment mismatch: %s vs %s" % (
                                name, r, c, p.alignment, st.get("align", "center")))
        results.append({"name": name, "slide": slide_no, "rows": len(table.rows),
                        "columns": len(table.columns), "merges": len(merges),
                        "cells_text_verified": ok_cells,
                        "shape_left_pt": round(sh.left / 12700, 2), "shape_top_pt": round(sh.top / 12700, 2),
                        "shape_width_pt": round(sh.width / 12700, 2), "shape_height_pt": round(sh.height / 12700, 2)})
    if forbid_placeholders and placeholders:
        errors.append("placeholder shapes remain: %r" % (placeholders,))
    summary = {"pptx": os.path.abspath(pptx), "slides": len(prs.slides), "tables_found": len(found),
               "tables_verified": results, "remaining_placeholders": placeholders, "errors": errors}
    text = json.dumps(summary, ensure_ascii=False, indent=2)
    if out_path:
        open(out_path, "w", encoding="utf-8").write(text + "\n")
    print(text)
    if errors:
        raise SystemExit(1)


def main():
    ap = argparse.ArgumentParser(description="Insert or verify native PowerPoint tables from a JSON payload")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p1 = sub.add_parser("insert")
    p1.add_argument("in_pptx"); p1.add_argument("payload"); p1.add_argument("out_pptx")
    p2 = sub.add_parser("verify")
    p2.add_argument("pptx"); p2.add_argument("payload")
    p2.add_argument("--out"); p2.add_argument("--forbid-placeholders", action="store_true")
    args = ap.parse_args()
    if args.cmd == "insert":
        insert(args.in_pptx, args.payload, args.out_pptx)
    else:
        verify(args.pptx, args.payload, args.out, args.forbid_placeholders)


if __name__ == "__main__":
    main()
