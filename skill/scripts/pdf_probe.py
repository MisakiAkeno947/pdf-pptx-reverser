# -*- coding: utf-8 -*-
"""Render and inventory a 1-based PDF page range.
Usage: python analyze_pdf_pages.py <pdf> <start> <end> <outdir>
Outputs pageNN.png (160 dpi) and pageNN.txt per page."""
import sys, os, json, collections
import pymupdf as fitz
def main():
    if len(sys.argv) != 5:
        raise SystemExit("usage: analyze_pdf_pages.py <pdf> <start> <end> <outdir>")
    pdf, start, end, out = sys.argv[1], int(sys.argv[2]), int(sys.argv[3]), sys.argv[4]
    os.makedirs(out, exist_ok=True)
    doc = fitz.open(pdf)
    for pno in range(start, end + 1):
        page = doc[pno - 1]
        page.get_pixmap(dpi=160, alpha=False).save(os.path.join(out, "page%02d.png" % pno))
        lines = []
        lines.append("PAGE %d rect=%s chars=%d images=%d drawings=%d" % (pno, tuple(round(v,2) for v in page.rect), len(page.get_text().strip()), len(page.get_images(full=True)), len(page.get_drawings())))
        lines.append("=== BLOCKS ===")
        d = page.get_text("dict")
        for bi, b in enumerate(d["blocks"]):
            if b["type"] == 0:
                lines.append("TEXTBLOCK %d bbox=%s" % (bi, tuple(round(v,2) for v in b["bbox"])))
                for li, line in enumerate(b["lines"]):
                    parts = []
                    for s in line["spans"]:
                        parts.append(json.dumps({"font": s["font"], "size": round(s["size"],2), "color": "#%06x" % s["color"], "origin": [round(v,2) for v in s["origin"]], "bbox": [round(v,2) for v in s["bbox"]], "text": s["text"]}, ensure_ascii=False))
                    lines.append("  LINE %d %s" % (li, " | ".join(parts)))
            else:
                lines.append("IMAGEBLOCK %d bbox=%s size=%sx%s" % (bi, tuple(round(v,2) for v in b["bbox"]), b.get("width"), b.get("height")))
        lines.append("=== IMAGES ===")
        for im in page.get_images(full=True):
            try: rects = [tuple(round(v,2) for v in r) for r in page.get_image_rects(im[0])]
            except Exception as e: rects = ["ERR %s" % e]
            lines.append(json.dumps({"xref": im[0], "smask": im[1], "w": im[2], "h": im[3], "cs": im[5], "rects": rects}, ensure_ascii=False))
        lines.append("=== DRAWINGS SUMMARY ===")
        c = collections.Counter()
        for p in page.get_drawings():
            fill = tuple(round(x,3) for x in p["fill"]) if p.get("fill") else None
            color = tuple(round(x,3) for x in p["color"]) if p.get("color") else None
            c[(p["type"], fill, color, round(p.get("width") or 0, 2), round(p.get("fill_opacity") or 0, 3))] += 1
        for k, v in c.most_common(): lines.append("%d x %s" % (v, k))
        lines.append("--- notable drawings (non-white) ---")
        for i, p in enumerate(page.get_drawings()):
            fill = tuple(round(x,3) for x in p["fill"]) if p.get("fill") else None
            if fill == (1.0,1.0,1.0): continue
            r = p["rect"]
            lines.append(json.dumps({"i": i, "type": p["type"], "fill": fill, "color": p.get("color"), "fill_opacity": p.get("fill_opacity"), "width": p.get("width"), "rect": tuple(round(v,2) for v in r), "nitems": len(p["items"])}, ensure_ascii=False))
        open(os.path.join(out, "page%02d.txt" % pno), "w", encoding="utf-8").write("\n".join(lines))
        print("page %d: chars=%d images=%d drawings=%d" % (pno, len(page.get_text().strip()), len(page.get_images(full=True)), len(page.get_drawings())))
if __name__ == "__main__":
    main()
