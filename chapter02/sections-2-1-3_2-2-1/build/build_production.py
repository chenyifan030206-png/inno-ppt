"""Author-positioned, editable 21-slide production deck; no asset retrieval."""
import argparse
import csv
import re
from pathlib import Path

from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from powerpoint import (BLUE, NAVY, FONT, FIELDS, Page, contact_sheet, copy_body_slide,
                         format_text, normalize_theme, render, rgb)

ROOT=Path(__file__).resolve().parents[1]
SCRIPT=ROOT/"PRODUCTION_SCRIPT_V2.md"
INK, LIGHT, RULE, ORANGE, GRAY = "202730","EDF3FC","D8E2F0","B36529","8097B4"
SOURCE_KEYS=("6","1","1","17","2","2","2","3","123","6","1","1","2","3","3","347","5","5","5","5","12345")
MEDIA_KEYS={"IMG-A02-01":("1","Case 5 p.21 上图"),"VIDEO-A04-01":("7","Schmalz"),
            "IMG-A04-01":("1","Case 5 p.21 下图"),"AI-A05-01":("","教学情境示意"),
            "IMG-A08-01":("3","第 5 节完整对照"),"IMG-B04-01":("3","第 3 节完整对照"),
            "IMG-B04-02":("3","第 4 节完整对照"),"VIDEO-B06-01":("7","MTTS"),
            "IMG-B06-01":("4","750:630，完整部件编号"),"IMG-B07-01":("5","图 1"),
            "IMG-B08-01":("5","图 2"),"IMG-B09-01":("5","图 16"),
            "IMG-B10-01":("5","图 15a/b"),"IMG-B10-02":("5","图 17")}
MEDIA_LINKS={
    "VIDEO-A04-01":"https://www.youtube.com/watch?v=ALxWkwx-1Rw",
    "VIDEO-B06-01":"https://www.youtube.com/watch?v=BZ5fAOLPlTg",
    "IMG-A08-01":"https://s3files.core77.com/blog/images/691097_81_69172_VuwYgfs2N.jpg",
    "IMG-B04-01":"https://s3files.core77.com/blog/images/691093_81_69172_sxcw9X8p3.jpg",
    "IMG-B04-02":"https://s3files.core77.com/blog/images/691092_81_69172_vtO3aiZj9.jpg",
    "IMG-B06-01":"https://www.mtts-asia.com/wp-content/uploads/2014/11/firefly-750x630.jpg",
}


def manuscript():
    text=SCRIPT.read_text(encoding="utf-8")
    chapter=text.split("## 3. 数据")[0]
    pages=[]
    for m in re.finditer(r"^### P(\d+) / (\S+?)｜([^\n]+)\n(.*?)(?=^### P|\Z)",chapter,re.M|re.S):
        order,sid,title,section=m.groups()
        if "备注：" in section:
            screen,notes=section.split("备注：",1)
        elif "备注：" not in section and int(order)==3:
            screen,notes=section,"禁止共用柱图或换算为未经确认的人均搬运量。"
        index=int(order)
        pages.append(dict(index=index,id=sid,title=title.strip(),screen=screen,notes=notes.strip(),
                          section="2.1.3" if index<=9 else "2.2.1",sources=SOURCE_KEYS[index-1]))
    links={}
    for line in text.split("## 3. 数据")[1].split("## 4. Codex")[0].splitlines():
        if m:=re.match(r"(?:来源)?S([1-7]) ",line):
            links[m[1]]=re.findall(r"https?://[^\s，；。）」]+",line)
    assert len(pages)==21 and len(links)==7
    return pages,links


def quotations(line):
    return re.findall(r"「([^」]+)」",line)


def find(s,prefix):
    return next(line for line in s["screen"].splitlines() if line.startswith(prefix))


def one(s,prefix):
    return quotations(find(s,prefix))[0]


def box(p,text,r,size,role="body",color=INK,bold=False,fill=None):
    return p.box(text,*r,role,size,fill,color,bold)


def label(p,text,r,size=20,color=BLUE):
    return box(p,text,r,size,"label",color,True)


def media(p,aid,r):
    return p.box(aid,*r,"asset",16,LIGHT,GRAY,asset=aid,
                 notes=MEDIA_KEYS[aid][1]+"；未来素材等比完整显示")


def rule(p,x,y,w,color=RULE):
    p.block(x,y,w,1,color,"rule")


def source(p,s,x=68,w=824):
    text=one(s,"- 来源(") if s["index"]!=3 else "HSE, Moving food and drink (2000), Case 5, p.21"
    box(p,text,(x,438,w,18),11,"source",INK)


def chart(p,lines,r,maximum,ticks,*,horizontal=False):
    x,y,w,h=r
    title,categories,values,labels=lines
    label(p,title,(x,y,w,30),20)
    if horizontal:
        left=x+61
        span=228
        for tick in ticks:
            xx=left+span*tick/maximum
            p.block(xx,y+45,0.6,181,RULE,"chart-grid")
            box(p,str(tick)+"%",(xx-9,y+230,37,21),16,"label")
        for i,(name,val,shown) in enumerate(zip(categories,values,labels)):
            yy=y+52+40*i
            box(p,name,(x,yy-3,59,28),16,"label")
            width=span*val/maximum
            p.block(left,yy,width,22,BLUE,"chart-bar")
            box(p,shown,(left+width+6,yy-3,140,28),16,"label")
        return
    left=x+54
    baseline=y+144
    span=99
    for tick in ticks:
        yy=baseline-span*tick/maximum
        p.block(left,yy,w-68,.6,RULE,"chart-grid")
        box(p,str(tick),(x,yy-9,47,19),16,"label")
    for i,(name,val,shown) in enumerate(zip(categories,values,labels)):
        xx=left+68+i*142
        height=span*val/maximum
        p.block(xx,baseline-height,70,height,GRAY if i==0 else BLUE,"chart-bar")
        box(p,shown,(xx+6,baseline-height-22,82,21),16,"label")
        box(p,name,(xx-7,baseline+5,89,24),16,"label")


def matrix(p,values,r,widths,heights,size=18,highlight=False):
    shape=p.slide.shapes.add_table(len(values),len(widths),*map(Pt,r))
    t=shape.table
    t.first_row=t.horz_banding=False
    for c,w in zip(t.columns,widths): c.width=Pt(w)
    for i,(items,h) in enumerate(zip(values,heights)):
        t.rows[i].height=Pt(h)
        for j,value in enumerate(items):
            c=t.cell(i,j)
            c.fill.solid()
            c.fill.fore_color.rgb=rgb(LIGHT if i==0 or i%2==0 else "FFFFFF")
            alignment=PP_ALIGN.JUSTIFY if i and (not highlight) else PP_ALIGN.LEFT
            color=BLUE if i and highlight and j==2 else INK
            format_text(c.text_frame,value,size,alignment,color,i==0 or color==BLUE)
            c.margin_left=c.margin_right=Pt(4)
            c.margin_top=c.margin_bottom=Pt(0)
            c.vertical_anchor=MSO_ANCHOR.MIDDLE
    return p.record(shape,"table",f"{FONT} {size} pt",notes=f"列宽 {widths}；行高 {heights}")


def draw(p,s):
    n=s["index"]
    def txt(prefix,r,size,role="body",fill=None):
        return box(p,one(s,prefix),r,size,role,fill=fill)
    def qs(prefix):
        return quotations(find(s,prefix))
    if n==1:
        txt("- 正文",(68,76,824,104),20)
        values=qs("- 四列")
        for i,(head,body) in enumerate(zip(values[:4],values[4:])):
            x=68+210*i
            label(p,head,(x,185,194,36))
            rule(p,x,224,194,BLUE)
            box(p,body,(x,233,194,124),18)
        txt("- 收束",(68,383,824,48),19)
    elif n==2:
        media(p,"IMG-A02-01",(68,78,244,310))
        txt("- 左原始",(68,392,244,32),12,"caption")
        txt("- 右正文",(334,78,558,170),19)
        for i,word in enumerate(qs("- 右流程")):
            x=334+143*i
            label(p,word,(x,258,129,56),18,INK)
            rule(p,x,317,129,ORANGE if i<2 else BLUE)
        txt("- 结语",(334,350,558,76),19)
    elif n==3:
        txt("- 引入",(68,76,824,65),19)
        values=qs("- 双区")
        for i in range(2):
            x=68+i*422
            color=BLUE if i==0 else ORANGE
            rule(p,x,155,402,color)
            label(p,values[3*i],(x,162,402,33),20)
            label(p,values[3*i+1],(x,202,402,50),32,color)
            box(p,values[3*i+2],(x,255,402,58),18)
        first,second=one(s,"- 底部").split("单袋",1)
        box(p,first,(68,330,824,65),19)
        box(p,"单袋"+second,(68,395,824,32),19)
    elif n==4:
        media(p,"VIDEO-A04-01",(68,78,390,219.375))
        txt("- 左主",(68,300,390,23),12,"caption")
        media(p,"IMG-A04-01",(68,328,93,112))
        txt("- 左次",(172,328,286,92),18)
        txt("- 右正文",(480,78,412,110),19)
        label(p,one(s,"- 右小标题"),(480,201,412,26),21)
        for i,part in enumerate(qs("- 右三行")):
            box(p,part,(480,235+i*50,412,50),18)
    elif n==5:
        txt("- 正文",(68,76,824,99),19)
        values=qs("- 左原生")
        for i,item in enumerate(values[:4]):
            y=179+54*i
            stage,count=item.split(" ")
            label(p,stage,(68,y,172,41),18,INK)
            label(p,count,(245,y,94,41),26)
            rule(p,68,y+41,267)
            if i<3:
                label(p,"↓",(345,y+31,24,27),18)
                label(p,values[4+i],(369,y+29,79,27),16,INK)
        media(p,"AI-A05-01",(470,177,310,232.5))
        txt("- 右教学",(470,412,422,18),12,"caption")
        txt("- 收束",(68,398,380,34),18)
    elif n==6:
        txt("- 左正文",(68,76,388,137),19)
        label(p,one(s,"- 左小标题"),(68,222,388,28))
        for i,item in enumerate(("每年1–2次","每季度1–2次","每月1–2次","每周1–2次","几乎每天")):
            y=252+i*28
            label(p,str(i+1),(68,y,27,28),18)
            box(p,item,(100,y,356,28),18,"label")
        chart(p,(one(s,"- 右原生"),("总体","颈部","肩部","腰部"),(53,48.1,44.2,43.6),
                 ("53.0%（96/181）","48.1%（87/181）","44.2%（80/181）","43.6%（79/181）")),
              (482,79,410,305),60,(0,20,40,60),horizontal=True)
        txt("- 收束",(68,400,824,32),18)
    elif n==7:
        txt("- 正文",(68,76,824,86),19)
        before,after,title=qs("- 左图")
        chart(p,(title,(before,after),(53,37),("53.0","37.0")),(68,178,402,175),60,(0,20,40,60))
        before,after,title=qs("- 右图")
        chart(p,(title,(before,after),(39.23,30.83),("39.23","30.83")),(490,178,402,175),50,(0,10,20,30,40,50))
        txt("- 结语",(68,367,824,63),18)
    elif n==8:
        media(p,"IMG-A08-01",(68,78,456,257))
        txt("- 左真实",(68,340,456,44),12,"caption")
        txt("- 右正文",(548,78,344,238),19)
        txt("- 右结论",(548,332,344,96),18)
    elif n==9:
        txt("- 引入",(68,76,824,55),19)
        rows=[quotations(find(s,"- 三行"))]
        rows.extend(quotations(find(s,"  行"+key))[0].split("｜") for key in "ABC")
        matrix(p,rows,(68,143,824,235),(112,178,175,182,177),(36,67,66,66))
        txt("- 收束",(68,394,824,37),19)
    elif n==10:
        txt("- 正文",(68,76,824,104),20)
        for i,item in enumerate(qs("- 五步")):
            x=68+168*i
            number,words=item.split(" ",1)
            title,desc=words.split("／")
            label(p,number,(x,180,152,28),22)
            label(p,title,(x,211,152,29),20,INK)
            box(p,desc,(x,244,152,34),18)
        txt("- 示例",(68,298,824,126),19)
    elif n==11:
        txt("- 上方",(68,76,824,46),19)
        for i,item in enumerate(qs("- 五行")):
            y=132+i*38
            head,body=item.split("｜")
            label(p,f"{i+1:02}  {head}",(68,y,155,37),20)
            box(p,body,(223,y,669,37),18)
            rule(p,68,y+37,824)
        txt("- 底部",(68,338,824,87),19,fill=LIGHT)
    elif n==12:
        values=qs("- 左需求")
        for i in range(3):
            y=76+i*77
            head,body,test=values[i*3:i*3+3]
            label(p,head,(68,y,113,40),19)
            box(p,body,(184,y,394,48),18)
            box(p,test,(184,y+48,394,28),18)
            if i<2: rule(p,68,y+76,510)
        title,num,equation,remark=qs("- 右计算")
        label(p,title,(600,76,292,29),20)
        label(p,num,(600,109,292,39),28)
        label(p,equation,(600,151,292,39),26)
        box(p,remark,(600,194,292,112),18)
        txt("- 底部",(68,322,824,105),19)
    elif n==13:
        txt("- 引入",(68,76,824,68),19)
        values=qs("- 三列")
        for i in range(3):
            x=68+280*i
            label(p,values[2*i],(x,157,264,36))
            rule(p,x,198,264,BLUE)
            box(p,values[2*i+1],(x,202,264,132),18)
        txt("- 底部",(68,350,824,78),19)
    elif n==14:
        txt("- 上方",(68,76,824,65),19)
        for prefix,aid,x,w in (("- 左图","IMG-B04-01",68,400),("- 右图","IMG-B04-02",488,404)):
            media(p,aid,(x,145,w,155))
            head,body=qs(prefix)
            label(p,head,(x,307,w,25))
            box(p,body,(x,337,w,90),18)
    elif n==15:
        txt("- 上方",(68,76,824,51),19)
        matrix(p,[row.split("｜") for row in qs("- 原生")],(68,139,824,231),(190,324,310),(36,65,65,65))
        txt("- 底部",(68,382,824,46),18)
    elif n==16:
        media(p,"VIDEO-B06-01",(68,78,386,217.125))
        txt("- 主视频",(68,299,386,21),12,"caption")
        media(p,"IMG-B06-01",(68,327,128,107.52))
        txt("- 产品图",(210,330,244,91),18)
        txt("- 右正文",(478,78,414,135),19)
        num,desc=qs("- 右大数")
        label(p,num,(478,224,414,48),28)
        box(p,desc,(478,277,414,27),18,"label")
        txt("- 右说明",(478,312,414,116),18)
    elif n==17:
        media(p,"IMG-B07-01",(68,78,428,280))
        txt("- 左主图",(68,362,428,29),12,"caption")
        txt("- 右正文",(520,78,372,153),19)
        for i,item in enumerate(qs("- 右四项")):
            head,val=re.fullmatch(r"(.+?) ?((?:约?\d|≤).+)",item).groups()
            y=245+i*39
            box(p,head,(520,y,207,38),18,"label")
            label(p,val,(733,y,159,38),24)
        txt("- 底部",(68,400,428,30),18)
    elif n==18:
        txt("- 引入",(68,76,824,65),19)
        media(p,"IMG-B08-01",(68,151,390,251))
        txt("- 左真实",(68,405,390,22),12,"caption")
        for i,item in enumerate(qs("- 右三组")):
            head,detail=item.split(" → ")
            y=151+i*85
            label(p,head,(482,y,410,27),19)
            box(p,detail,(482,y+29,410,53),18)
            if i<2: rule(p,482,y+83,410,BLUE)
    elif n==19:
        txt("- 引入",(68,76,824,68),19)
        media(p,"IMG-B09-01",(68,155,405,177))
        txt("- 左图",(68,337,405,26),12,"caption")
        txt("- 左原生",(68,369,405,59),18)
        for i,item in enumerate(qs("- 右三行")):
            pair,detail=item.split("｜")
            head,val=pair.rsplit(" ",1)
            y=155+i*88
            label(p,head,(500,y,204,38),20)
            label(p,val,(717,y,175,38),26)
            box(p,detail,(500,y+40,392,45),18)
    elif n==20:
        txt("- 上方",(68,76,824,67),19)
        media(p,"IMG-B10-01",(68,151,390,132))
        txt("- 左图 IMG-B10-01",(68,285,390,18),12,"caption")
        media(p,"IMG-B10-02",(68,311,390,106))
        txt("- 左图 IMG-B10-02",(68,418,390,15),12,"caption")
        matrix(p,[row.split("｜") for row in qs("- 右原生")],(480,151,412,176),(172,120,120),(34,48,47,47),18,True)
        txt("- 右结语",(480,340,412,94),18)
    elif n==21:
        txt("- 引入",(68,76,824,65),19)
        for i,item in enumerate(qs("- 四条")):
            head,detail=item.split(" → ")
            y=153+i*52
            label(p,head,(68,y,235,49))
            box(p,detail,(312,y,580,49),18)
            rule(p,68,y+50,824)
        txt("- 收束",(68,371,824,65),19)
    source(p,s,480,412) if n==4 else source(p,s,478,414) if n==16 else source(p,s)


def write_csv(path,header,rows):
    with path.open("w",encoding="utf-8",newline="") as f:
        writer=csv.writer(f)
        writer.writerow(header)
        writer.writerows(rows)


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template",type=Path,required=True)
    parser.add_argument("--out",type=Path,required=True)
    args=parser.parse_args()
    out=args.out.resolve()
    out.mkdir(parents=True,exist_ok=True)
    specs,links=manuscript()
    prs=Presentation(args.template)
    assert (prs.slide_width,prs.slide_height)==(12192000,6858000)
    count=len(prs.slides)
    source_slide=prs.slides[2]
    rows=[]
    for s in specs:
        slide=copy_body_slide(prs,source_slide)
        page=Page(slide,s,rows)
        page.header(s["section"])
        draw(page,s)
        notes=[s["notes"]]
        for k in s["sources"]:
            notes.extend(links[k])
        slide.notes_slide.notes_text_frame.text="\n".join(notes)
    for _ in range(count):
        item=prs.slides._sldIdLst[0]
        prs.part.drop_rel(item.rId)
        prs.slides._sldIdLst.remove(item)
    normalize_theme(prs)
    pptx=out/"sections-2-1-3_2-2-1.pptx"
    prs.save(pptx)
    write_csv(ROOT/"layout_manifest.csv",FIELDS,rows)
    assets=[r for r in rows if r[9]]
    assert len(assets)==14 and {a[9] for a in assets}==set(MEDIA_KEYS)
    write_csv(ROOT/"asset_requests.csv",
              ("slide_id","asset_id","x_pt","y_pt","w_pt","h_pt","slot_ratio","source","source_url","use","status"),
              [(r[0],r[9],*r[3:7],f"{r[5]}:{r[6]}",MEDIA_KEYS[r[9]][0],
                MEDIA_LINKS.get(r[9],next(iter(links.get(MEDIA_KEYS[r[9]][0],[])),"")),
                MEDIA_KEYS[r[9]][1],"PLACEHOLDER") for r in assets])
    write_csv(ROOT/"slide_map.csv",("page","slide_id","section","title","source_ids","asset_ids"),
              [(s["index"],s["id"],s["section"],s["title"]," ".join(s["sources"]),
                " ".join(a[9] for a in assets if a[0]==s["id"])) for s in specs])
    render(pptx,out/"sections-2-1-3_2-2-1.pdf",out/"png",rows,out/"powerpoint_audit.json",
           check_rendered_tables=True)
    contact_sheet([out/"png"/f'{s["index"]:02d}_{s["id"]}.png' for s in specs],out/"contact_sheet.png")


if __name__=="__main__":
    main()
