"""Rebuild the local 24-slide framework and optionally refresh its repository maps."""
import argparse
import csv
from pathlib import Path

from pptx import Presentation

from build_design_samples import nominal_geometry
from build_skeleton import FIELDS, Page, contact_sheet, copy_body_slide, normalize_theme, render
from layout_review import REGISTRY, REQUIREMENTS, draw, requirement_rows, review_specs
from layout_v2 import SECTION, source_links
from verify_skeleton import audit_package, check_color, check_font, template_signature


def notes_for(s,links):
    lines=[s["id"], "来源 " + s["source"]]
    lines.extend(url for k in s["source"].split() for url in links.get(k,()))
    if s["id"] in ("S22-020","S22-024"):
        lines.extend((s["fields"]["来源字典"],"E6 为维护便利（案例假设）。"))
    if s["id"] == "S22-016":
        lines.append("MoSCoW 还含第四类：本次不做。")
    if s["id"]=="S22-023":
        lines.extend(("视频来源 https://www.youtube.com/watch?v=UnqjEyEq6b0",
                      "正式媒体待审批，后续保留全屏及授权静态替代方式。"))
    if s["id"]=="S22-002":
        lines.append("视频来源 https://www.youtube.com/watch?v=cn05fX55pqc")
    return "\n".join(lines)


def write_planning(specs):
    with (SECTION/"slide_map.csv").open("w",encoding="utf-8",newline="") as f:
        writer=csv.writer(f)
        writer.writerow(("order","slide_id","title","section","type","layout","source","asset_ids"))
        for s in specs:
            writer.writerow([*(s[k] for k in ("page","id","title","section","type","layout","source")),
                             " ".join(a[0] for a in s["assets"])])
    story=["# 2.2 完整框架故事板\n", "采用 P04 A、P07 B、P12 A、P13 A、P18 A、P20 B。P21 新增 S22-024。\n"]
    for s in specs:
        detail="、".join(f"{aid}（{ratio}）" for aid,_,ratio in s["assets"]) or "原生内容"
        story.append(f'## P{s["page"]:02d} · {s["id"]} · {s["title"]}\n\n{s["body"]}\n\n'
                     f'版式：{s["layout"]}。素材：{detail}。来源：{s["source"]}。\n')
        if s["id"] in ("S22-020","S22-024"):
            required=s["id"]=="S22-020"
            for rid,criterion,level,check,source in requirement_rows(s):
                if (level=="必须")==required:
                    story.append(f"- {rid} {REQUIREMENTS[rid]}；{criterion}；{level}；{check}；{source}")
            story.append(f"\n{REGISTRY}\n")
    (SECTION/"storyboard.md").write_text("\n".join(story),encoding="utf-8")


def audit_structure(prs,source,specs,rows):
    assert len(prs.slides)==24
    records={r[1]:r for r in rows}
    for slide,s in zip(prs.slides,specs):
        assert slide.name==s["id"]
        assert template_signature(slide.slide_layout._element)==template_signature(source.slide_layout._element)
        assert template_signature(slide.slide_layout.slide_master._element)==template_signature(source.slide_layout.slide_master._element)
        for i,shape in enumerate(slide.shapes):
            if i<9 and i not in (4,5):
                assert template_signature(shape._element)==template_signature(source.shapes[i]._element)
                if hasattr(shape,"image"):
                    assert shape.image.blob==source.shapes[i].image.blob
            if i<9:
                continue
            record=records[shape.name]
            for color in shape._element.xpath(".//a:srgbClr/@val"):
                check_color(color)
            if shape.has_text_frame:
                check_font(shape.text_frame,record[2]=="body")
                if record[2]=="body":
                    assert all(run.font.size.pt>=18 for pp in shape.text_frame.paragraphs for run in pp.runs if run.text)
            if shape.has_table:
                for row in range(len(shape.table.rows)):
                    for col in range(len(shape.table.columns)):
                        cell=shape.table.cell(row,col)
                        body=row>0 and col>0 and (len(shape.table.columns)!=5 or col in (1,3))
                        check_font(cell.text_frame,body)
    expected={a[0]:(s["id"],a[2]) for s in specs for a in s["assets"]}
    slots=[r for r in rows if r[9]]
    assert len(slots)==len(expected)==11
    for row in slots:
        sid,ratio=expected[row[9]]
        a,b=map(int,ratio.split(":"))
        assert row[0]==sid and abs(row[5]/row[6]-a/b)<.0001,row


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template",type=Path,required=True)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--manifest",type=Path,required=True)
    parser.add_argument("--write-planning",action="store_true")
    args=parser.parse_args()
    out=args.out.resolve()
    out.mkdir(parents=True,exist_ok=True)
    prs=Presentation(args.template)
    source=prs.slides[2]
    assert (prs.slide_width,prs.slide_height)==(12192000,6858000)
    originals=len(prs.slides)
    specs=review_specs()
    rows=[]
    links=source_links()
    for s in specs:
        slide=copy_body_slide(prs,source)
        p=Page(slide,s,rows)
        p.header(s["section"])
        draw(p,s)
        slide.notes_slide.notes_text_frame.text=notes_for(s,links)
    for _ in range(originals):
        item=prs.slides._sldIdLst[0]
        prs.part.drop_rel(item.rId)
        prs.slides._sldIdLst.remove(item)
    normalize_theme(prs)
    nominal_geometry(rows)
    audit_structure(prs,source,specs,rows)
    pptx=out/"section-2-2-review-24.pptx"
    prs.save(pptx)
    audit_package(pptx)
    with args.manifest.open("w",newline="",encoding="utf-8") as f:
        writer=csv.writer(f)
        writer.writerow(FIELDS)
        writer.writerows(rows)
    render(pptx,out/"section-2-2-review-24.pdf",out/"png",rows,out/"powerpoint_audit.json",
           check_rendered_tables=True)
    contact_sheet([out/"png"/f'{s["page"]:02d}_{s["id"]}.png' for s in specs],out/"contact_sheet.png")
    if args.write_planning:
        write_planning(specs)


if __name__=="__main__":
    main()
