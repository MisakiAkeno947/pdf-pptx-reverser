# -*- coding: utf-8 -*-
"""Compare a PPTX with a PowerPoint-saved round-trip PPTX (after .ppt or re-save).

Usage: python roundtrip_check.py original.pptx roundtrip.pptx [--out report.json]

Checks slide count, per-slide text (exact concatenation of a:t), table count,
and slide dimensions. Whitespace is not normalized: PowerPoint round trips are
expected to preserve the text. Exit 0 only when all match.
"""
import argparse, collections, json, sys, zipfile
from lxml import etree
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def load(path):
    z = zipfile.ZipFile(path)
    slides = sorted([n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
                    key=lambda n: int(n.rsplit("slide",1)[1].split(".")[0]))
    texts=[]; tables=[]
    for n in slides:
        root = etree.fromstring(z.read(n))
        texts.append("".join(e.text or "" for e in root.iter(A+"t")))
        tables.append(len(list(root.iter(A+"tbl"))))
    pres = etree.fromstring(z.read("ppt/presentation.xml"))
    sz = pres.find(P+"sldSz")
    return {"slides":len(slides), "texts":texts, "tables":tables,
            "sldSz": (sz.get("cx"), sz.get("cy")) if sz is not None else None}


def main():
    ap=argparse.ArgumentParser(); ap.add_argument("original"); ap.add_argument("roundtrip"); ap.add_argument("--out")
    args=ap.parse_args()
    a=load(args.original); b=load(args.roundtrip)
    text_diff=[i+1 for i,(x,y) in enumerate(zip(a["texts"],b["texts"])) if collections.Counter(x)!=collections.Counter(y)]
    exact_diff=[i+1 for i,(x,y) in enumerate(zip(a["texts"],b["texts"])) if x!=y]
    res={"original":args.original,"roundtrip":args.roundtrip,
         "slides_original":a["slides"],"slides_roundtrip":b["slides"],
         "slide_size_equal":a["sldSz"]==b["sldSz"],"slide_size":a["sldSz"],
         "tables_original":sum(a["tables"]),"tables_roundtrip":sum(b["tables"]),
         "table_count_per_slide_equal":a["tables"]==b["tables"],
         "text_chars_original":sum(len(x) for x in a["texts"]),
         "text_chars_roundtrip":sum(len(x) for x in b["texts"]),
         "text_multiset_diff_pages":text_diff,"text_exact_diff_pages":exact_diff}
    ok=(a["slides"]==b["slides"] and a["sldSz"]==b["sldSz"] and a["tables"]==b["tables"] and not text_diff)
    res["ok"]=ok
    if args.out: open(args.out,"w",encoding="utf-8").write(json.dumps(res,ensure_ascii=False,indent=2)+"\n")
    print(json.dumps(res,ensure_ascii=False,indent=2))
    sys.exit(0 if ok else 1)

if __name__=="__main__": main()
