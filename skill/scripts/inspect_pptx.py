# -*- coding: utf-8 -*-
"""Recursively inspect native PPTX objects and text; usage: python inspect_pptx.py <pptx> [out.txt]"""
import sys, os, glob, collections
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
def main():
    if len(sys.argv) < 2:
        raise SystemExit("usage: inspect_pptx.py <pptx> [out.txt]")
    path = os.path.abspath(sys.argv[1])
    prs = Presentation(path)
    lines = []
    lines.append("PPTX %s bytes=%d slides=%d size_in=%.3f x %.3f" % (path, os.path.getsize(path), len(prs.slides), prs.slide_width/914400, prs.slide_height/914400))
    def walk(shapes, acc, depth=0):
        for sh in shapes:
            acc["types"][str(sh.shape_type)] += 1
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                acc["groups"].append(sh.name)
                walk(sh.shapes, acc, depth+1)
            elif sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                acc["pictures"].append((sh.name, sh.image.size, sh.image.content_type))
            elif sh.has_text_frame and sh.text_frame.text.strip():
                acc["texts"].append(sh.text_frame.text.replace("\x0b", " / "))
                if sh.shape_type == MSO_SHAPE_TYPE.TEXT_BOX:
                    acc["textboxes"] += 1
            else:
                acc["shapes"].append(sh.name)
    for i, slide in enumerate(prs.slides, 1):
        acc = {"types": collections.Counter(), "groups": [], "pictures": [], "textboxes": 0, "texts": [], "shapes": []}
        walk(slide.shapes, acc)
        lines.append("")
        lines.append("=== SLIDE %d ===" % i)
        lines.append("native objects: " + str(dict(acc["types"])))
        lines.append("textboxes=%d nonempty_text_frames=%d groups=%d pictures=%d other_shapes=%d" % (acc["textboxes"], len(acc["texts"]), len(acc["groups"]), len(acc["pictures"]), len(acc["shapes"])))
        lines.append("groups: " + ", ".join(acc["groups"]))
        for p in acc["pictures"]:
            lines.append("PIC %s %s %s" % p)
        for j, t in enumerate(acc["texts"], 1):
            s = t.replace("\n", " / ")
            if len(s) > 260: s = s[:257] + "..."
            lines.append("T%02d: %s" % (j, s))
    out = "\n".join(lines) + "\n"
    if len(sys.argv) >= 3:
        open(os.path.abspath(sys.argv[2]), "w", encoding="utf-8").write(out)
    sys.stdout.reconfigure(encoding="utf-8")
    print(out)
if __name__ == "__main__":
    main()
