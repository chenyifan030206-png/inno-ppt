"""Verify on-slide V2 content, engineering graphics, assets and render parity."""
import argparse
import csv
import json
import re
import subprocess
from collections import defaultdict
from pathlib import Path

from PIL import Image
from pptx import Presentation

from build_design_samples import sentences
from build_review_deck import audit_structure, notes_for
from engineering import POINTS, QUESTIONS, max_pair, project_xy
from layout_review import REGISTRY, REQUIREMENTS, requirement_rows, review_specs
from layout_v2 import source_links
from verify_design_samples import combined, footprint
from verify_skeleton import audit_package


def validate_checklist(slide,spec):
    grid=next(sh.table for sh in slide.shapes if sh.has_table)
    assert [grid.cell(0,i).text for i in range(5)]==["ID 与名称","验收判据（教学暂定）","层级","验证方法","来源"]
    rows=[tuple(grid.cell(r,c).text for c in range(5)) for r in range(1,5)]
    required=spec["id"]=="S22-020"
    expected=[(f"{rid} {REQUIREMENTS[rid]}",criterion,level,check,source)
              for rid,criterion,level,check,source in requirement_rows(spec)
              if (level=="必须")==required]
    assert rows==expected
    assert REGISTRY in combined(slide)


def validate_diagrams(lookup,records):
    dialog=lookup["S22-017"]
    directions=[r[1] for r in records["S22-017"] if r[2]=="direction"]
    assert len(directions)==6
    for name in directions:
        shape=next(x for x in dialog.shapes if x.name==name)
        assert shape._element.xpath(".//a:tailEnd/@type")==["triangle"]
    assert all(q in combined(dialog) for _,q,_,_ in QUESTIONS)
    scatter=lookup["S22-012"]
    point_rows=[r for r in records["S22-012"] if r[2]=="plot-marker"]
    axes=[r for r in records["S22-012"] if r[2]=="plot-overlay"]
    farthest=next(sh for sh in scatter.shapes if sh.name==axes[-1][1])
    i,j,_=max_pair(POINTS)
    origin=(91,345)
    scale=113/.75
    expected=[v for index in (i,j) for v in project_xy(POINTS[index],origin,scale)]
    actual=[getattr(farthest,k)/12700 for k in ("begin_x","begin_y","end_x","end_y")]
    assert all(abs(a-b)<.002 for a,b in zip(actual,expected)),(actual,expected)
    assert len(point_rows)==10


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template",type=Path,required=True)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--manifest",type=Path,required=True)
    args=parser.parse_args()
    out=args.out
    path=out/"section-2-2-review-24.pptx"
    deck=Presentation(path)
    source=Presentation(args.template).slides[2]
    specs=review_specs()
    with args.manifest.open(encoding="utf-8",newline="") as f:
        manifest=list(csv.DictReader(f))
    records=defaultdict(list)
    rows=[]
    for r in manifest:
        row=tuple(float(v) if k in {"x","y","w","h"} else v for k,v in r.items())
        records[r["slide_id"]].append(row)
        rows.append(row)
    audit_structure(deck,source,specs,rows)
    lookup={s.name:s for s in deck.slides}
    links=source_links()
    for s in specs:
        sid=s["id"]
        slide=lookup[sid]
        surface=combined(slide)
        clauses=sentences(s["body"])
        if sid=="S22-023":
            clauses=clauses[:2]+["<0.005 mm","NSE3 重复定位精度","最多 90%","换装准备时间降幅",
                                  "厂商公开声明","单件装夹时间","托盘或夹具换装时间","机床停机时间"]
        for clause in clauses:
            assert clause.strip() in surface,(sid,clause)
        assert slide.notes_slide.notes_text_frame.text==notes_for(s,links)
        if sid in ("S22-020","S22-024"):
            validate_checklist(slide,s)
        with Image.open(out/"png"/f'{s["page"]:02d}_{sid}.png') as im:
            assert im.size==(1440,810)
            im.verify()
    validate_diagrams(lookup,records)
    audit=json.loads((out/"powerpoint_audit.json").read_text(encoding="utf-8"))
    assert not audit["overflow"]
    assert len(list((out/"png").glob("*.png")))==24
    pdf=out/"section-2-2-review-24.pdf"
    info=subprocess.check_output(["pdfinfo",str(pdf)])
    assert re.search(rb"(?m)^Pages:[ \t]+24\r?$",info)
    printed=subprocess.check_output(["pdftotext","-enc","UTF-8",str(pdf),"-"]).decode("utf-8").split("\f")
    for page,s in zip(printed,specs):
        assert re.sub(r"\s+","",s["title"]) in re.sub(r"\s+","",page),s["id"]
    print("slides",len(deck.slides),"layouts",len(rows),"PPTX package parts",audit_package(path),
          "native tables",sum(sh.has_table for sl in deck.slides for sh in sl.shapes),
          "text regions",audit["text_regions"],"assets",sum(bool(r[9]) for r in rows))
    with (out/"layout_metrics.csv").open("w",encoding="utf-8",newline="") as f:
        writer=csv.writer(f)
        writer.writerow(("page","slide_id","footprint_pct","max_empty_band_pt","media_body_pct","media_slide_pct"))
        for s in specs:
            sid=s["id"]
            region=[r for r in manifest if r["slide_id"]==sid and not r["role"].startswith("template")
                    and r["role"]!="title"]
            f,g=footprint(region)
            area=sum(float(r["w"])*float(r["h"]) for r in region if r["asset_id"])
            writer.writerow((s["page"],sid,f,g,round(100*area/(824*384),1),round(100*area/(960*540),1)))


if __name__=="__main__":
    main()
