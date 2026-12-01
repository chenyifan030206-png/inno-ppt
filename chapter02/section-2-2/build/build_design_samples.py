"""Build the 13 local review slides for six V3 A/B layout decisions."""
import argparse
import csv

import math
import re

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Pt

from build_skeleton import (BLUE, FIELDS, FONT, NAVY, PALE, RULE, Page,
                            contact_sheet, copy_body_slide, normalize_theme, render, rgb,
                            verify_geometry)
from layout_v2 import asset, caption, load_specs, source_links, table
from verify_skeleton import audit_package, check_color, check_font, template_signature

PAGES = (4, 7, 12, 13, 18, 20)
COOL = "D8E2F0"


def sentences(text):
    return re.findall(r"[^。]+。?", text)


def rail(p, x, y, w, fill=COOL):
    p.block(x, y, w, 1, fill, "rule")


def connect(p, x1, y1, x2, y2, role="native-connector", color=RULE, width=1.4):
    line = p.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(Pt, (x1, y1, x2, y2)))
    line.line.color.rgb = rgb(color)
    line.line.width = Pt(width)
    p.record(line, role, f"{width} pt #{color}")


def tagged(p, index, label, x, y, width):
    p.label(index, x, y, 30, 33, 19)
    p.box(label, x+34, y, width-34, 33, "label", 19, color=NAVY, bold=True)


def five_elements(p, s, variant):
    opening, *defs = sentences(s["body"])
    examples = ["机床操作人员", "批量加工同类件", "重复装夹", "重新找正耗时", "缩短装夹时间并保持定位一致性"]
    names = ("使用主体", "使用场景", "任务目标", "现有问题", "预期结果")
    if variant == "A":
        p.box(opening,68,77,824,45,size=19)
        rail(p,68,132,824,BLUE)
        for i,(name,definition,example) in enumerate(zip(names,defs,examples),1):
            y=137+(i-1)*46
            tagged(p,f"{i:02}",name,68,y,161)
            p.box(definition,232,y,385,38,size=18)
            p.box(example,633,y,259,38,size=18)
            rail(p,68,y+41,824)
        p.box(s["fields"]["完整表达"],68,384,824,65,size=19,fill=PALE)
    else:
        p.box(opening,68,79,256,111,size=20)
        rail(p,68,211,256,BLUE)
        p.label("完整需求示例",68,223,256,33,21)
        p.box(s["fields"]["完整表达"],68,258,256,190,size=19)
        for i,(name,definition,example) in enumerate(zip(names,defs,examples),1):
            y=80+(i-1)*75
            tagged(p,f"{i:02}",name,350,y,165)
            p.box(definition,520,y,372,31,size=18)
            p.box(example,384,y+33,508,32,size=18)
            rail(p,350,y+70,542)


def functions(p,s,variant):
    definitions = sentences(s["body"])
    examples = ("保持工件位置", "规定载荷下工件位移不超过允许值", "手动压板、机械快夹或动力夹紧等候选结构")
    names = ("功能", "性能", "实现方式")
    if variant == "A":
        for i,(name,definition) in enumerate(zip(names,definitions)):
            x=68+i*278
            p.label(name,x,76,268,27,18)
            p.box(definition,x,104,268,94,size=18).text_frame.vertical_anchor=MSO_ANCHOR.TOP
        asset(p,s["assets"][0],186,198,588)
        p.box("保持工件位置。规定载荷下位移不超过允许值。候选结构为手动压板、机械快夹或动力夹紧。",68,395,824,31,size=18)
        p.box(s["fields"]["结论"],68,427,824,31,size=18)
    else:
        asset(p,s["assets"][0],68,76,600)
        p.label("相同功能的三种实现",687,92,205,66,21)
        p.box("手动压板、机械快夹、动力夹紧",687,161,205,90,size=18)
        for i,(name,definition,example) in enumerate(zip(names,definitions,examples)):
            x=68+i*278
            rail(p,x,278,264,BLUE)
            p.label(name,x,282,264,26,18)
            p.box(definition,x,309,264,94,size=18).text_frame.vertical_anchor=MSO_ANCHOR.TOP
        p.box("实例：保持工件位置。规定载荷下，位移不超过允许值。",68,403,824,28,size=18)
        p.box(s["fields"]["结论"],68,432,824,28,size=18)


def industrial_case(p,s,variant):
    one,two,_,_ = sentences(re.sub(r"(?<=\d)\.(?=\d)","·",s["body"]))

    mechanism=one+two
    scope="上述系统性能与应用效果由厂商公布，适用于托盘或夹具快换。"
    if variant=="A":
        asset(p,s["assets"][0],68,77,240)
        asset(p,s["assets"][1],68,264,240)
        p.box(mechanism,328,77,564,107,size=19)
        for i,(val,desc) in enumerate((("<0.005 mm","NSE3 重复定位精度"),("最多 90%","换装准备时间降幅"))):
            x=328+i*282
            rail(p,x,194,262,BLUE)
            p.label(val,x,202,262,45,28)
            p.label(desc,x,251,262,26,18)
        p.box(scope,328,281,564,69,size=18)
        caption(p,"厂商公开数据 · SCHUNK VERO-S",328,351,564,24)
        xstart=68
        y=408
    else:
        p.box(mechanism,68,77,393,142,size=19)
        tiles=((s["assets"][0],487,231),(s["assets"][1],729,163))
        for item,x,w in tiles: asset(p,item,x,80,w)
        caption(p,"厂商公开资料 · SCHUNK VERO-S",487,258,405,22)
        for i,(val,desc) in enumerate((("<0.005 mm","NSE3 重复定位精度"),("最多 90%","换装准备时间降幅"))):
            y=230+i*51
            p.label(val,68,y,163,42,24)
            p.label(desc,234,y,240,42,18)
        p.box(scope,487,290,405,82,size=18)
        xstart=68
        y=396
    for i,(label,description) in enumerate((("单件装夹时间","工件装入夹具"),("托盘或夹具换装时间","夹具装入机床"),("机床停机时间","有效生产中断"))):
        x=xstart+i*278
        rail(p,x,y-8,259,BLUE)
        p.label(label,x,y,259,22,18)
        p.box(description,x,y+22,259,30,size=18)


def formula(p,x,y,w):
    box=p.box("",x,y,w,36,"formula",20)
    ptext=box.text_frame.paragraphs[0]
    for value,baseline in (("D",0),("max",-25000),(" = max",0),("i < j",-25000),
                           (" √[(x",0),("i",-25000),(" − x",0),("j",-25000),(")",0),("2",30000),
                           (" + (y",0),("i",-25000),(" − y",0),("j",-25000),(")",0),("2",30000),("]",0)):
        r=ptext.add_run()
        r.text=value
        r.font.name=FONT
        r.font.size=Pt(20 if baseline==0 else 15)
        r.font.color.rgb=rgb(NAVY)
        rp=r._r.get_or_add_rPr()
        from pptx.oxml.xmlchemy import OxmlElement
        ea=OxmlElement("a:ea")
        ea.set("typeface",FONT)
        rp.append(ea)
        if baseline: rp.set("baseline", str(baseline))


def scatter(p,x,y,w,h):
    connect(p,x+13,y+h-16,x+w-15,y+h-16,"plot-overlay")
    connect(p,x+13,y+8,x+13,y+h-16,"plot-overlay")
    p.label("X",x+w-14,y+h-36,14,18,13)
    p.label("Y",x,y-9,15,20,13)
    points=((.34,.31),(.43,.45),(.5,.49),(.48,.42),(.61,.62),(.53,.60),
            (.66,.56),(.44,.55),(.57,.48),(.63,.45))
    rendered=[(x+13+u*(w-42),y+h-16-v*(h-26)) for u,v in points]
    i,j=max(((i,j) for j in range(10) for i in range(j)),key=lambda pair:math.dist(rendered[pair[0]],rendered[pair[1]]))
    connect(p,*rendered[i],*rendered[j],"plot-overlay","B36529")
    for left,top in rendered: p.block(left-2.5,top-2.5,5,5,BLUE,"plot-marker")
    p.label("×",x+26,y+h-43,16,20,16)
    caption(p,"× 名义位置   ■ 重装点位   橙线 最大两两距离（示意）",x,y+h+2,w+45,20)


def measurement(p,s,variant):
    first,second=sentences(s["body"])
    if variant=="A":
        p.box(first,68,77,824,63,size=19)
        p.box(second,68,143,824,69,size=19)
        scatter(p,78,222,360,139)
        asset(p,s["assets"][0],580,215,222)
        formula(p,68,390,422)
        p.box("教学判据：10 次，Dmax ≤0.10 mm。",494,382,398,30,size=18)
        p.box("转角、垂向误差与定位准确性另行评价。",494,416,398,44,size=18)
        caption(p,"采用可获取同一特征二维坐标的测量系统。",68,427,422)
    else:
        p.box(first,68,77,369,110,size=18)
        p.box(second,68,188,369,127,size=18)
        formula(p,68,317,374)
        p.box("教学判据：10 次，Dmax ≤0.10 mm。该指标不评价转角、垂向误差及相对于名义位置的准确性。",68,356,386,97,size=18)
        asset(p,s["assets"][0],525,76,231)
        scatter(p,500,269,351,127)
        caption(p,"采用可获取同一特征二维坐标的测量系统。",500,429,392)


def priorities(p,s,variant):
    options=("强制门槛？","缺失使交付不可接受？","损失明显且有替代？")
    terminal=("必须满足","必须满足","应该满足")
    if variant=="A":
        p.box(s["body"],68,76,824,118,size=19)
        for i,(ask,answer) in enumerate(zip(options,terminal)):
            y=208+i*68
            p.label(ask,105,y,341,35,19,PALE)
            connect(p,446,y+17,600,y+17)
            p.label("是",498,y-13,40,23,16)
            p.label(answer,609,y,210,35,20)
            if i<2:
                connect(p,168,y+35,168,y+68)
                p.label("否",181,y+38,39,24,16)
            else:
                connect(p,168,y+35,168,431)
                p.label("否",181,y+38,37,21,16)
        p.label("可以增强或暂缓",105,431,309,29,19)
        p.box("硬约束须独立满足。",609,431,281,29,size=18)
    else:
        p.box(s["body"],68,77,328,321,size=18)
        p.box("硬约束须独立满足。",68,408,328,42,size=18)
        for i,(ask,answer) in enumerate(zip(options,terminal)):
            x=415+i*160
            p.label(str(i+1).zfill(2),x,94,110,39,22)
            p.box(ask,x,141,149,70,"label",18,PALE,NAVY,True)
            connect(p,x+72,211,x+72,275)
            p.label("是",x+80,230,37,23,16)
            p.label(answer,x,279,149,39,19)
            if i<2:
                connect(p,x+149,174,x+160,174)
                p.label("否",x+135,112,24,20,14)
            else:
                connect(p,x+137,211,x+137,345)
                p.label("否",x+101,328,28,24,16)
                p.label("可以增强或暂缓",x-35,356,184,52,19)


def requirements(p,s,variant,part):
    rows=[*s["rows"][1:],["R08","规定工况下清理时间与可达性满足要求","应该","计时 / 检查","E6"]]
    head=["ID","验收判据（教学暂定）","层级","验证","来源"]
    registry="约束台账：C1 预算、C2 包络及接口、C3 材料与工艺、C4 安全与适用规定。"
    if variant=="A":
        p.box(s["body"],68,76,824,67,size=18)
        table(p,[head,*rows],145,29,(58,456,58,197,55))
        p.box(registry,68,408,824,46,size=18)
    else:
        indices=(0,1,4,5) if part==1 else (2,3,6,7)
        label="必须项与安全门槛" if part==1 else "效率、记录与维护"
        if part==1: p.box(s["body"],68,78,824,65,size=19)
        else: p.box("改进项的优先级基于案例工况、受影响的任务和现有替代方式。",68,78,824,65,size=19)
        p.label(label,68,151,824,35,22)
        table(p,[head,*[rows[i] for i in indices]],197,38,(58,456,58,197,55))
        p.box(registry,68,400,824,54,size=18)
    shape=next(x for x in p.slide.shapes if x.has_table)
    if variant=="B":
        manifest=list(p.manifest[-2])
        assert manifest[2]=="table"
        manifest[8]=manifest[8].replace("18 pt","20 pt")
        p.manifest[-2]=tuple(manifest)
    for j in range(len(head)):
        cell=shape.table.cell(0,j)
        cell.fill.fore_color.rgb=rgb("DCE8FA")
        for run in cell.text_frame.paragraphs[0].runs: run.font.color.rgb=rgb(NAVY)
    if variant=="B":
        for i in range(len(shape.table.rows)):
            for j in range(len(head)):
                for run in shape.table.cell(i,j).text_frame.paragraphs[0].runs:
                    run.font.size=Pt(20)


def draw(p,s,variant,part):
    fn={4:five_elements,7:functions,12:industrial_case,13:measurement,18:priorities}
    if s["order"]==20: requirements(p,s,variant,part)
    else: fn[s["order"]](p,s,variant)


def nominal_geometry(rows):
    # Connector spans in plots can intentionally meet point markers. Check their bounds.
    for r in rows:
        if r[2]=="plot-overlay":
            _,eid,_,x,y,w,h,*_=r
            assert 68<=x<=x+w<=892 and 76<=y<=y+h<=460, eid
    verify_geometry([r for r in rows if r[2]!="plot-overlay"])


def compare(out,baseline,variants):
    folder=out/"comparison"
    folder.mkdir(exist_ok=True)
    font=ImageFont.truetype("C:/Windows/Fonts/msyh.ttc",25)
    for n in PAGES:
        loc=[i for i,v in enumerate(variants,1) if v[0]==n]
        imgs=[next(baseline.glob(f"{n:02}_*.png"))]
        imgs.extend(next((out/"png").glob(f"{i:02}_*.png")) for i in loc)
        canvas=Image.new("RGB",(960*len(imgs),579),"white")
        labels=["V2 基线","V3 方案 A","V3 方案 B","V3 方案 B · 补页"]
        for i,(img,label) in enumerate(zip(imgs,labels)):
            with Image.open(img) as picture:
                canvas.paste(picture.resize((960,540),Image.Resampling.LANCZOS),(960*i,39))
            ImageDraw.Draw(canvas).text((960*i+20,2),label,font=font,fill="#0E2841")
        canvas.save(folder/f"P{n:02}-comparison.png")


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template",type=Path,required=True)
    parser.add_argument("--baseline-png",type=Path,required=True)
    parser.add_argument("--out",type=Path,required=True)
    parser.add_argument("--manifest",type=Path,required=True)
    args=parser.parse_args()
    out=args.out.resolve()
    out.mkdir(parents=True,exist_ok=True)
    ref=Presentation(args.template)
    source=ref.slides[2]
    specs={s["order"]:s for s in load_specs()}
    variants=[]
    rows=[]
    targets=[]
    for n in PAGES:
        s=specs[n]
        for variant,part in (("A",1),("B",1),*( (("B",2),) if n==20 else ())):
            sid="S22-024" if part==2 else s["id"]
            effective={**s,"id":f"{sid}-{variant}"}
            if part==2: effective["title"]="工程需求清单（续）"
            slide=copy_body_slide(ref,source)
            p=Page(slide,effective,rows)
            p.header(s["section"])
            draw(p,s,variant,part)
            assets={a[0]:a[2] for a in s["assets"]}
            records=[r for r in rows if r[0]==effective["id"]]
            assert {r[9] for r in records if r[9]}==set(assets),effective["id"]
            for r in records:
                if r[9]:
                    a,b=map(int,assets[r[9]].split(":"))
                    assert abs(r[5]/r[6]-a/b)<.0001,r
            urls=source_links()
            links="\n".join(u for k in s["source"].split() for u in urls.get(k,[]))
            notes=f"{sid}\n{s['source']}\n{links}"
            if n == 20:
                notes += "\n" + s["fields"]["来源字典"] + "\nE6 为维护便利（案例假设）。"
            slide.notes_slide.notes_text_frame.text=notes
            variants.append((n,variant,part))
            targets.append(effective["id"])
    for _ in range(3):
        item=ref.slides._sldIdLst[0]
        ref.part.drop_rel(item.rId)
        ref.slides._sldIdLst.remove(item)
    normalize_theme(ref)
    nominal_geometry(rows)
    pptx=out/"design-samples-v3.pptx"
    ref.save(pptx)
    assert len(ref.slides)==13
    audit_package(pptx)
    for slide in ref.slides:
        assert template_signature(slide.slide_layout._element)==template_signature(source.slide_layout._element)
        assert template_signature(slide.slide_layout.slide_master._element)==template_signature(source.slide_layout.slide_master._element)
        for i,shape in enumerate(slide.shapes):
            if i<9 and i not in (4,5):
                assert template_signature(shape._element)==template_signature(source.shapes[i]._element)
                if hasattr(shape,"image"): assert shape.image.blob==source.shapes[i].image.blob
            record=next((r for r in rows if r[1]==shape.name),None)
            if record:
                for color in shape._element.xpath(".//a:srgbClr/@val"): check_color(color)
                if shape.has_text_frame: check_font(shape.text_frame,record[2]=="body")
                if shape.has_table:
                    for row in range(len(shape.table.rows)):
                        for col in range(len(shape.table.columns)):
                            check_font(shape.table.cell(row,col).text_frame,row>0 and col in (1,3))
    with args.manifest.open("w",newline="",encoding="utf-8") as file:
        writer=csv.writer(file)
        writer.writerow(FIELDS)
        writer.writerows(rows)
    png=out/"png"
    render(pptx,out/"design-samples-v3.pdf",png,rows,out/"powerpoint_audit.json")
    paths=[png/f"{i:02}_{sid}.png" for i,sid in enumerate(targets,1)]
    contact_sheet(paths,out/"contact_sheet.png")
    compare(out,args.baseline_png,variants)
    for path in paths:
        with Image.open(path) as im:
            assert im.size==(1440,810)
            im.verify()
    print(f"PowerPoint: {len(paths)} PNG, {len(rows)} layout records, "
          f"{sum(bool(r[9]) for r in rows)} asset boxes.")


if __name__=="__main__":
    main()
