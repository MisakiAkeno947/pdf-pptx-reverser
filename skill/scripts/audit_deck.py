# -*- coding: utf-8 -*-
import os, sys, json, zipfile, hashlib, collections
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
pptx_path=sys.argv[1]; out_path=sys.argv[2]
prs=Presentation(pptx_path)
slide_w=prs.slide_width; slide_h=prs.slide_height
def walk(shapes, acc, depth=0):
    for sh in shapes:
        t=str(sh.shape_type); acc["types"][t]+=1; acc["total"]+=1
        if sh.shape_type==MSO_SHAPE_TYPE.GROUP:
            acc["groups"]+=1; walk(sh.shapes,acc,depth+1)
        elif sh.shape_type==MSO_SHAPE_TYPE.PICTURE:
            acc["pictures"]+=1
            area=(sh.width*sh.height)/(slide_w*slide_h)
            acc["max_picture_area_pct"]=max(acc["max_picture_area_pct"],area*100.0)
        elif getattr(sh,"has_table",False) and sh.has_table:
            acc["tables"]+=1; acc["table_names"].append(sh.name)
        elif getattr(sh,"has_text_frame",False) and sh.has_text_frame and sh.text_frame.text.strip():
            acc["textboxes"]+=1
            if sh.shape_type!=MSO_SHAPE_TYPE.TEXT_BOX: acc["non_textbox_text"]+=1
        else:
            acc["other_shapes"]+=1
slides=[]; totals=collections.Counter(); max_area=0.0
for i,slide in enumerate(prs.slides,1):
    acc={"types":collections.Counter(),"total":0,"groups":0,"pictures":0,"textboxes":0,"tables":0,"table_names":[],"other_shapes":0,"max_picture_area_pct":0.0,"non_textbox_text":0}
    walk(slide.shapes,acc)
    max_area=max(max_area,acc["max_picture_area_pct"])
    slides.append({"slide":i,"total":acc["total"],"textboxes":acc["textboxes"],"pictures":acc["pictures"],"other_shapes":acc["other_shapes"],"groups":acc["groups"],"tables":acc["tables"],"table_names":acc["table_names"],"max_picture_area_pct":round(acc["max_picture_area_pct"],2)})
    for k in ("total","textboxes","pictures","other_shapes","groups","tables"): totals[k]+=acc[k]
with zipfile.ZipFile(pptx_path) as z: names=z.namelist()
notes=[n for n in names if n.startswith("ppt/notesSlides/notesSlide") and n.endswith(".xml")]
gradient_runs=[]
def iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type==MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(sh.shapes)
for i,slide in enumerate(prs.slides,1):
    for sh in iter_shapes(slide.shapes):
        if getattr(sh,"has_text_frame",False) and sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    rPr=r._r.find("{http://schemas.openxmlformats.org/drawingml/2006/main}rPr")
                    if rPr is not None and rPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}gradFill") is not None:
                        gradient_runs.append({"slide":i,"shape":sh.name,"text":r.text})
placeholders=[]
for i,slide in enumerate(prs.slides,1):
    for sh in slide.shapes:
        if (sh.name or "").endswith("-native-table-slot"): placeholders.append((i,sh.name))
out={"pptx":os.path.abspath(pptx_path),"bytes":os.path.getsize(pptx_path),"sha256":hashlib.sha256(open(pptx_path,"rb").read()).hexdigest().upper(),"slides":len(prs.slides),"size_in":[round(slide_w/914400,3),round(slide_h/914400,3)],"totals":dict(totals),"max_picture_area_pct":round(max_area,2),"notes_parts":notes,"placeholders":placeholders,"gradient_text_runs":gradient_runs,"per_slide":slides}
open(out_path,"w",encoding="utf-8").write(json.dumps(out,ensure_ascii=False,indent=2)+"\n")
print(json.dumps(out,ensure_ascii=False,indent=2))
