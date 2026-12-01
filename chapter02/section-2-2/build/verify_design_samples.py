"""Check reviewed copy and calculate design-sample layout metrics."""
import argparse
import csv
import json
import re
import subprocess
from collections import defaultdict
from pathlib import Path

from pptx import Presentation

from build_design_samples import PAGES, sentences
from layout_v2 import load_specs, source_links


def combined(slide):
    parts = []
    for shape in list(slide.shapes)[9:]:
        if shape.has_text_frame:
            parts.append(shape.text)
        if shape.has_table:
            parts.extend(c.text for c in shape.table.iter_cells())
    return "\n".join(parts)


def intervals(series):
    end = 0
    total = 0
    for start, stop in sorted(series):
        total += max(0, stop - max(end, start))
        end = max(end, stop)
    return total


def footprint(rows):
    rectangles = [(float(r["x"]), float(r["y"]), float(r["w"]), float(r["h"]))
                  for r in rows if float(r["w"]) > 0 and float(r["h"]) > 0]
    stops = sorted({t for _,y,_,h in rectangles for t in (y,y+h)} | {76,460})
    area = largest = empty = 0
    for y,next_y in zip(stops,stops[1:]):
        occupied = intervals((x,x+w) for x,top,w,h in rectangles if top < next_y and top+h > y)
        if occupied:
            empty=0
            area+=occupied*(next_y-y)
        else:
            empty+=next_y-y
            largest=max(largest,empty)
    return round(100*area/(824*384),1),round(largest,1)


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--manifest",type=Path,required=True)
    args=parser.parse_args()
    out=args.out
    specs={s["order"]:s for s in load_specs()}
    deck=Presentation(out/"design-samples-v3.pptx")
    lookup={slide.name:slide for slide in deck.slides}
    matches={}
    urls = source_links()
    for n in PAGES:
        s=specs[n]
        for variant in "AB":
            sid=f"{s['id']}-{variant}"
            slide=lookup[sid]
            page=combined(slide)
            notes=slide.notes_slide.notes_text_frame.text
            for key in s["source"].split():
                assert all(url in notes for url in urls.get(key,[])),sid
            if n==12:
                clauses=sentences(s["body"])
                essential=[*clauses[:2], "<0.005 mm", "NSE3 重复定位精度", "最多 90%",
                           "换装准备时间降幅", "托盘或夹具快换",
                           "单件装夹时间","托盘或夹具换装时间","机床停机时间"]
            else:
                essential=sentences(s["body"])
            assert all(clause in page for clause in essential),sid
            if n==4:
                assert s["fields"]["完整表达"] in page,sid
            if n==7:
                assert s["fields"]["结论"] in page,sid
                for phrase in ("保持工件位置","规定载荷下","位移不超过允许值",
                               "手动压板","机械快夹","动力夹紧"):
                    assert phrase in page,(sid,phrase)
            if n==13:
                assert "0.10 mm" in page and "10 次" in page
                assert "同一特征二维坐标的测量系统" in page
            if n==18:
                for phrase in ("是","否","必须满足","应该满足","可以增强或暂缓","硬约束"):
                    assert phrase in page,(sid,phrase)
            if n==20:
                if variant=="B":
                    page+="\n"+combined(lookup["S22-024-B"])
                rows=re.findall(r"(?m)^R0[1-8]$",page)
                assert sorted(rows)==[f"R{i:02}" for i in range(1,9)]
                for row in s["rows"][1:]:
                    assert "\n".join(row) in page,(sid,row[0])
                for phrase in ("清理时间与可达性","E6","C1 预算","C2 包络及接口",
                               "C3 材料与工艺","C4 安全与适用规定"):
                    assert phrase in page,(sid,phrase)
            matches[sid]=len(essential)
    with args.manifest.open(encoding="utf-8",newline="") as file:
        rows=list(csv.DictReader(file))
    by_slide=defaultdict(list)
    for row in rows:
        if not row["role"].startswith("template") and row["role"]!="title":
            by_slide[row["slide_id"]].append(row)
    audit=json.loads((out/"powerpoint_audit.json").read_text(encoding="utf-8"))
    assert not audit["overflow"]
    assert len(lookup)==len(by_slide)==13 and len(list((out/"png").glob("*.png")))==13
    assert len(list((out/"comparison").glob("*.png")))==6
    info=subprocess.check_output(["pdfinfo",str(out/"design-samples-v3.pdf")])
    assert re.search(rb"(?m)^Pages:[ \t]+13\r?$",info)
    print(f"PowerPoint {audit['text_regions']} text regions. {len(rows)} records. Full-copy checks: {matches}")
    print("Slide,footprint_pct,largest_full_width_gap_pt,media_bbox_pct")
    for slide in deck.slides:
        region=by_slide[slide.name]
        f,g=footprint(region)
        media=sum(float(r["w"])*float(r["h"]) for r in region if r["asset_id"])/(824*384)*100
        print(f"{slide.name},{f},{g},{media:.1f}")


if __name__=="__main__":
    main()
