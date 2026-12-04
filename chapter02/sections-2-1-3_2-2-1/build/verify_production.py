"""Audit the authored surface, chart scales and actual PowerPoint export."""
import argparse
import csv
import json
import re
import subprocess
from pathlib import Path
from zipfile import ZipFile

from PIL import Image
from lxml import etree
from pptx import Presentation

from build_production import MEDIA_KEYS, ROOT, manuscript, quotations
from powerpoint import FONT, verify_geometry


def compact(text):
    return re.sub(r"[\s｜／→]+","",text)


def sig(elem):
    root=etree.fromstring(etree.tostring(elem))
    for tag in root.xpath(".//*[local-name()='tags']"):
        tag.getparent().remove(tag)
    for node in root.iter():
        for attr in node.attrib:
            if attr.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"):
                node.set(attr,"relationship")
    return etree.tostring(root,method="c14n",exclusive=True)


def font(frame,body):
    for para in frame.paragraphs:
        for run in para.runs:
            if not run.text:
                continue
            assert run.font.name==FONT and run.font.size.pt>=11
            assert run._r.xpath("./a:rPr/a:ea/@typeface")==[FONT]
            if body:
                assert para._p.xpath("./a:pPr/@algn")==["just"]
                assert para._p.xpath("./a:pPr/a:lnSpc/a:spcPct/@val")==["150000"]
                assert run.font.size.pt>=18


def audit_geometry(rows):
    for row in rows:
        sid,name,role,x,y,w,h,*_=row
        if role.startswith("template") or role=="title":
            continue
        assert 68-.01<=x<=x+w<=892+.01 and 76-.01<=y<=y+h<=460+.01,name
    # Full grid rules are intentionally behind the editable bars.
    verify_geometry([r for r in rows if r[2]!="chart-grid"])


def check_bars(slide,by_id):
    if slide.name not in {"S213-006","S213-007"}:
        return
    bars=[r for r in by_id.values() if r[0]==slide.name and r[2]=="chart-bar"]
    if slide.name=="S213-006":
        expect=[228*x/60 for x in (53,48.1,44.2,43.6)]
        actual=[r[5] for r in bars]
    else:
        expect=[99*x/60 for x in (53,37)] + [99*x/50 for x in (39.23,30.83)]
        actual=[r[6] for r in bars]
    assert len(actual)==len(expect) and all(abs(a-b)<.002 for a,b in zip(actual,expect))


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template",type=Path,required=True)
    parser.add_argument("--out",type=Path,required=True)
    args=parser.parse_args()
    out=args.out
    specs,links=manuscript()
    doc=Presentation(out/"sections-2-1-3_2-2-1.pptx")
    original=Presentation(args.template).slides[2]
    with (ROOT/"layout_manifest.csv").open(encoding="utf-8") as f:
        rows=[tuple(float(v) if k in "x y w h".split() else v for k,v in r.items()) for r in csv.DictReader(f)]
    by_id={r[1]:r for r in rows}
    audit_geometry(rows)
    assert len(doc.slides)==len(specs)==21 and (doc.slide_width,doc.slide_height)==(12192000,6858000)
    quote_count=0
    assets=[]
    for slide,s in zip(doc.slides,specs):
        assert slide.name==s["id"] and slide.shapes[5].text==s["title"] and slide.shapes[4].text==s["section"]
        assert sig(slide.slide_layout._element)==sig(original.slide_layout._element)
        assert sig(slide.slide_layout.slide_master._element)==sig(original.slide_layout.slide_master._element)
        notes=slide.notes_slide.notes_text_frame.text
        assert s["notes"] in notes and all(url in notes for k in s["sources"] for url in links[k])
        surface=[]
        for i,shape in enumerate(slide.shapes):
            if i<9:
                if i not in (4,5):
                    assert sig(shape._element)==sig(original.shapes[i]._element)
                    if hasattr(shape,"image"):
                        assert shape.image.blob==original.shapes[i].image.blob
                continue
            row=by_id[shape.name]
            for color in shape._element.xpath(".//a:srgbClr/@val"):
                r,g,b=bytes.fromhex(color)
                assert g<=max(r,b),color
            if row[9]:
                aid=row[9]
                assets.append(aid)
                rx,ry,rw,rh=map(float,re.search(rf"{aid} \(([\d.,]+)\)",s["screen"])[1].split(","))
                assert row[3:7]==(rx,ry,rw,rh)
                if aid.startswith("VIDEO"):
                    assert abs(rw/rh-16/9)<.0001
            if shape.has_text_frame:
                surface.append(shape.text)
                font(shape.text_frame,row[2]=="body")
            if shape.has_table:
                cols=len(shape.table.columns)
                for ri in range(len(shape.table.rows)):
                    for ci in range(cols):
                        cell=shape.table.cell(ri,ci)
                        surface.append(cell.text)
                        font(cell.text_frame,ri>0 and s["index"]!=20)
        screen=compact("".join(surface))
        for quote in quotations(s["screen"]):
            assert compact(quote) in screen,(s["index"],quote)
            quote_count+=1
        if s["index"]==6:
            assert all(compact(x) in screen for x in ("53.0%（96/181）","48.1%（87/181）","44.2%（80/181）","43.6%（79/181）"))
        if s["index"]==7:
            assert all(x in screen for x in ("53.0","37.0","39.23","30.83"))
        if s["index"]==20:
            assert all(x in notes for x in ("85.34/86.08/83.35/85.74/87.81","1.42/1.11/0.92/1.19/1.23","0.76/0.67/0.83/0.77/0.91"))
        assert "0.10mm" not in screen
        check_bars(slide,by_id)
        with Image.open(out/"png"/f'{s["index"]:02d}_{s["id"]}.png') as im:
            assert im.size==(1440,810)
            im.verify()
    assert len(assets)==14 and set(assets)==set(MEDIA_KEYS)
    with ZipFile(out/"sections-2-1-3_2-2-1.pptx") as z:
        for name in z.namelist():
            if name.startswith("ppt/slides/_rels"):
                assert not re.search(rb"/(?:audio|video|media)\"",z.read(name))
    pdf=out/"sections-2-1-3_2-2-1.pdf"
    assert re.search(rb"(?m)^Pages:[ \t]+21\r?$",subprocess.check_output(["pdfinfo",str(pdf)]))
    pages=subprocess.check_output(["pdftotext","-enc","UTF-8",str(pdf),"-"]).decode().split("\f")
    assert all(compact(s["title"]) in compact(page) for s,page in zip(specs,pages))
    audit=json.loads((out/"powerpoint_audit.json").read_text(encoding="utf-8"))
    assert not audit["overflow"] and audit["table_size_checks"]==3
    print(f"21 pages, {quote_count} authored quoted blocks, {len(rows)} objects, "
          f"{audit['text_regions']} text bounds, 14 media slots, 3 rendered tables.")


if __name__=="__main__":
    main()
