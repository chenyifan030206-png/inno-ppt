"""Apply the pinned author manuscript to the existing media V4 PowerPoint."""
import argparse
import re
import subprocess
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree

from PIL import Image
from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Pt

from build_media_v3 import DECK, rectangle
from build_production import ROOT, write_csv
from powerpoint import BLUE, contact_sheet, format_text, render
from prepare_media_v3 import digest
from verify_production import compact, sig

BASE = "dc15ce39a412f325835914a6b2ac8c37b38b801e5e0744dcd539f2c30154b84e"
FONT = "HarmonyOS Sans SC Black"
HSE = "HSE, Moving food and drink, 2nd ed., 2014, Case 5, p.19."
# In manuscript quote order. A tuple splits one quote across adjacent editable fields.
MAP = [
 [10,11,13,14,16,17,19,20,22,23],
 [12,13,15,17,19,11,21],
 [10,12,13,14,16,17,18,19,20],
 [11,13,14,15,16,17,18],
 [10,(11,12),(16,17),(21,22),(26,27),15,20,25,31,30],
 [10,11,22,43],
 [10,11,26,45],
 [12,13,11],
 [10],
 [10,(11,12),(14,15),(17,18),(20,21),(23,24),13,16,19,22,25,26],
 [10,(11,12),(14,15),(17,18),(20,21),(23,24),26],
 list(range(10,13))+list(range(14,17))+list(range(18,26)),
 [],
 [10,12,13,15,16],
 [10],
 [11,13,14,15,16,17],
 [12,(13,14),(15,16),(17,18),(19,20),11,21],
 [10,12,(13,14),(16,17),(19,20)],
 [10,12,13,(14,15,16),(17,18,19),(20,21,22)],
 [10,12,14],
 [10,(11,12),(14,15),(17,18),(20,21),23],
]
SOURCES = {
 1:"课程大纲2.1.3",2:HSE,3:HSE,4:HSE+"；Schmalz视频",
 5:"Jin et al., BMC Public Health, 2025, 25:824, Fig.1 / Methods.",
 6:"Jin et al., 2025, Methods, Table 4.",7:"Jin et al., 2025, Table 3–4（n=181）。",
 8:"Johansen, Core77, 2017, §5.",10:"课程大纲2.2.1；NASA SEH §4.",
 11:"HSE 2014 Case 5；本页为案例教学归纳。",12:"HSE 2014 Case 5；节拍为教学计算。",
 13:"Johansen, 2017；MTTS Firefly官网。",14:"Johansen, Core77, 2017, §3–4。",
 15:"Johansen, 2017；根据案例整理。",16:"Johansen, 2017；MTTS Firefly官网。",
 17:"郇晓龙等，《农业机械学报》2025，56(7):374–383，§1.1/4.2，图1。",
 18:"郇晓龙等，2025，§1.1，图2。",19:"郇晓龙等，2025，§4.2，图16、表5。",
 20:"郇晓龙等，2025，§4.2，图15/17，表4/5。",21:"课程大纲2.2.1–2.2.3；本节案例归纳。",
}
# Overrides in slide pt for longer copy and label-to-image alignment.
RECTS = {
 1:{10:(68,76,824,112),23:(68,374,824,52)},
 2:{12:(334,76,558,180),21:(334,342,558,85)},
 3:{19:(68,318,824,65),20:(68,386,824,42)},
 4:{13:(173,328,285,116),16:(480,235,412,52),17:(480,289,412,54),18:(480,345,412,72)},
 5:{10:(68,76,824,100),31:(68,390,387,45)},
 6:{10:(68,76,388,165),11:(68,241,388,28),43:(68,375,824,63)},
 8:{10:(68,78,456,182.4),11:(68,264,226,34),12:(548,76,344,169),13:(548,248,344,182)},
 9:{10:(68,76,824,66),11:(68,148,824,228),12:(68,380,824,55)},
 10:{10:(68,76,824,104),26:(68,306,824,121)},
 11:{10:(68,76,824,65)},
 12:{23:(600,151,292,39),24:(600,193,292,116)},
 14:{13:(68,337,400,98),16:(488,337,404,98)},
 15:{10:(68,76,824,63),12:(68,383,824,50)},
 16:{14:(478,78,414,141),17:(478,307,414,127)},
 17:{11:(68,360,428,29),12:(520,76,372,195),15:(520,315,207,40),16:(733,315,159,40),
     13:(520,274,207,40),14:(733,274,159,40),17:(520,356,207,37),18:(733,356,159,37),
     19:(520,394,207,35),20:(733,394,159,35),21:(68,394,428,37)},
 18:{10:(68,76,824,72),14:(482,179,410,62),16:(482,245,410,27),17:(482,273,410,64),
     15:(482,242,410,1),18:(482,336,410,1),19:(482,340,410,27),20:(482,368,410,64)},
 19:{12:(68,311,405,29),13:(68,348,405,80),16:(500,194,392,49),19:(500,282,392,49),22:(500,370,392,61)},
 20:{16:(480,333,412,100)},
}


def manuscript():
    source = (ROOT/"TEACHING_REWRITE_V4.md").read_text("utf-8")
    pattern = r"^### P(\d+) (\S+)｜([^\n]+)\n(.*?)(?=^### P|^## 四)"
    return [(int(i), sid, title.strip(), re.findall(r"「([^」]+)」", body), body)
            for i,sid,title,body in re.findall(pattern,source,re.M|re.S)]


def put(frame, content):
    para = frame.paragraphs[0]
    run = para.runs[0]
    parts=content.split("\n")
    run.text = parts[0]
    for child in list(para._p):
        if child is not run._r and child.tag.endswith(("}r","}br")):
            child.getparent().remove(child)
    for extra in list(frame.paragraphs)[1:]:
        extra._p.getparent().remove(extra._p)
    previous=para._p
    for part in parts[1:]:
        clone=deepcopy(para._p)
        clone.xpath("./a:r/a:t")[0].text=part
        previous.addnext(clone)
        previous=clone


def move(shape, coords):
    shape.left,shape.top,shape.width,shape.height = map(Pt,coords)


def append_box(slide, text, box, size, role="body"):
    shape = slide.shapes.add_textbox(*map(Pt,box))
    shape.name = f"{slide.name}-rewrite-{shape.shape_id}"
    format_text(shape.text_frame,text,size,PP_ALIGN.JUSTIFY if role=="body" else PP_ALIGN.LEFT,
                BLUE if role=="label" else "202730", role=="label")
    return shape


def headers(slide, template, chapter, title):
    section,heading = slide.shapes[4],slide.shapes[5]
    for shape, source, value in ((section,template.shapes[4],chapter),(heading,template.shapes[5],title)):
        old = shape._element.txBody
        old.getparent().replace(old,deepcopy(source._element.txBody))
        put(shape.text_frame,value)
        shape.text_frame.auto_size = MSO_AUTO_SIZE.NONE
        shape.text_frame.word_wrap = False
    for i,w in ((0,65),(1,82)):
        slide.shapes[i].width=Pt(w)
    section.left,section.width=Pt(7),Pt(51)
    section.text_frame.margin_left=Pt(2)
    section.text_frame.margin_right=Pt(1)
    para=section.text_frame.paragraphs[0]
    run=para.runs[0]
    original=deepcopy(para._p.xpath("./a:endParaRPr")[0])
    original.tag=run._r.get_or_add_rPr().tag
    for tag in ("latin","ea","cs"):
        original.xpath(f"./a:{tag}")[0].set("typeface",FONT)
    run._r.replace(run._r.rPr,original)
    heading.left,heading.width=Pt(82),Pt(720)


def values(page, q, key):
    if page in (5,10):
        return q.split(" ",1)
    if page==17:
        m=re.search(r"\s*(约150 cm|120–130 cm|70–80 cm|≤15°)$",q)
        return q[:m.start()].rstrip(),m[1]
    bits=q.split("｜")
    if page==19:
        return (*bits[0].split(" ",1),bits[1])
    return bits


def update_table(shape, data, widths=None, heights=None):
    tab=shape.table
    if widths:
        for col,width in zip(tab.columns,widths):
            col.width=Pt(width)
    if heights:
        for row,height in zip(tab.rows,heights):
            row.height=Pt(height)
    for r,row in enumerate(data):
        for c,txt in enumerate(row):
            put(tab.cell(r,c).text_frame,txt)


def rewrite(slide, spec, firefly, firefly_notes):
    p,sid,title,q,body=spec
    shapes={int(m[1]):a for a in slide.shapes if (m:=re.fullmatch(re.escape(sid)+r"-(\d+)",a.name))}
    for i,target in enumerate(MAP[p-1]):
        if isinstance(target,int):
            put(shapes[target].text_frame,q[i])
        else:
            fields=values(p,q[i],target)
            assert len(fields)==len(target)
            for key,txt in zip(target,fields):
                put(shapes[key].text_frame,txt)
    for k,coords in RECTS.get(p,{}).items():
        move(shapes[k],coords)
    if p==1:
        for x in (13,16,19,22):
            shapes[x].top=Pt(228)
            shapes[x].height=Pt(103)
            shapes[x].text_frame.vertical_anchor=MSO_ANCHOR.TOP
    elif p==2:
        for a in slide.shapes:
            if "-v3-arrow-" in a.name:
                a.left-=Pt(7)
    elif p==5:
        group=shapes[29]
        label=next(a for a in group.shapes if a.has_text_frame and a.text=="作业高度与可达范围")
        put(label.text_frame,q[10])
    elif p==6:
        for k in range(12,22):
            move(shapes[k],(68 if k%2==0 else 100,269+21*((k-12)//2),27 if k%2==0 else 356,21))
        put(shapes[43].text_frame,q[3].replace("。调查","。\n调查"))
    elif p==8:
        append_box(slide,q[3],(298,264,226,34),12,"caption")
        append_box(slide,q[4],(68,316,456,81),18)
    elif p==9:
        data=[q[1:6],*(line.split("｜") for line in q[6:9])]
        for row,col,mark in ((1,2,"；"),(1,4,"；"),(2,4,"；"),(3,4,"，")):
            data[row][col]=data[row][col].replace(mark,mark+"\n",1)
        update_table(shapes[11],data,
                     (120,142,194,172,196),(36,64,64,64))
        put(shapes[12].text_frame,q[9])
    elif p==10:
        for k in (12,15,18,21,24):
            shapes[k].top=Pt(209)
            shapes[k].height=Pt(49)
        for k in (13,16,19,22,25):
            shapes[k].top=Pt(262)
    elif p==11:
        for k in range(11,26):
            shapes[k].top+=Pt(10)
    elif p==13:
        for a in list(slide.shapes)[9:]:
            a._element.getparent().remove(a._element)
        a=slide.shapes.add_picture(BytesIO(firefly),*map(Pt,(68,84,332,278.88)))
        a.name=sid+"-Firefly";a._element.xpath(".//p:cNvPr")[0].set("descr","IMG-B06-01")
        for k,coords,size,role in (
            (0,(68,366,332,26),12,"caption"),(1,(426,82,466,128),19,"body"),
            (2,(426,218,466,30),20,"label"),(3,(426,255,466,44),18,"label"),
            (4,(426,302,466,44),18,"label"),(5,(426,349,466,44),18,"label"),
            (6,(68,402,824,31),18,"body")):
            append_box(slide,q[k],coords,size,role)
        append_box(slide,SOURCES[p],(68,438,824,18),11,"caption")
    elif p==15:
        update_table(shapes[11],[q[1:4],*(line.split("｜") for line in q[4:7])])
        put(shapes[12].text_frame,q[7])
    elif p==14:
        for k in (13,16):
            shapes[k].text_frame.vertical_anchor=MSO_ANCHOR.TOP
    elif p==20:
        for k,t in enumerate(q[3:6]):
            put(shapes[15].table.cell(0,k).text_frame,t)
        put(shapes[16].text_frame,q[6])
    if p in SOURCES and p!=13:
        src=max(shapes)
        put(shapes[src].text_frame,SOURCES[p])
    frame=slide.notes_slide.notes_text_frame
    old=frame.text
    notes=re.search(r"^备注：(.*)$",body,re.M)
    keep=re.findall(r"https?://[^\s]+",firefly_notes if p==13 else old)
    paragraphs=[notes[1]] if notes else []
    if p==3: paragraphs.append("两数不同统计口径，不计算倍数。")
    if p==5: paragraphs.append("原创可编辑教学示意，非原研究现场。")
    if p==18: paragraphs.append("部件编号图例见原论文印刷第376页图2。")
    if p==20:
        for line in old.splitlines():
            if "85.34" in line: paragraphs.append(line)
    if p in (4,16):
        paragraphs.extend(line for line in old.splitlines() if line.startswith("放映时"))
    frame.text="\n".join(dict.fromkeys(paragraphs+keep))


def verify(deck, baseline, specs, out):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    assert len(deck.slides)==len(specs)==21
    count=0
    for slide,prev,(i,sid,title,quotes,_) in zip(deck.slides,baseline.slides,specs):
        assert slide.name==sid and slide.shapes[5].text==title
        assert sig(slide.slide_layout._element)==sig(prev.slide_layout._element)
        assert sig(slide.slide_layout.slide_master._element)==sig(prev.slide_layout.slide_master._element)
        texts=[]
        for shape in slide.shapes:
            if shape.has_text_frame:
                texts.append(shape.text)
            if shape.has_table:
                texts.extend(c.text for row in shape.table.rows for c in row.cells)
            if shape.shape_type==MSO_SHAPE_TYPE.GROUP:
                texts.extend(s.text for s in shape.shapes if s.has_text_frame)
        assert not re.search(r"\bE-[ABC]\b|课程条件性推导", "\n".join(texts))
        splitters=MAP[i-1]
        for j,quote in enumerate(quotes):
            if i==5 and j==11: continue  # optional platform label
            pieces=quote.split("｜")
            if j<len(splitters) and isinstance(splitters[j],tuple):
                pieces=values(i,quote,splitters[j])
            for value in pieces:
                assert any(compact(value) in compact(t) for t in texts),(i,value)
            count+=1
        oldmedia=[(s.name,s.shape_type) for s in prev.shapes if s.shape_type in (MSO_SHAPE_TYPE.MEDIA,MSO_SHAPE_TYPE.PICTURE)]
        for name,kind in oldmedia:
            a=next(s for s in slide.shapes if s.name==name)
            b=next(s for s in prev.shapes if s.name==name)
            assert a.shape_type==kind
            assert a.image.blob==b.image.blob if kind==MSO_SHAPE_TYPE.PICTURE else sig(a._element)==sig(b._element)
        if i in (4,16):
            assert sig(slide._element.xpath("./p:timing")[0])==sig(prev._element.xpath("./p:timing")[0])
        with Image.open(out/"png"/f"{i:02}_{sid}.png") as im:
            assert im.size==(1440,810)
    print(f"21 pages, {count} authored quoted blocks, 11 original images + 1 reuse, 2 unchanged embedded videos")


def check_pdf_headers(out, specs):
    pdf = out/f"{DECK}.pdf"
    raw = subprocess.check_output(["pdftohtml","-xml","-i","-zoom","1","-stdout",str(pdf)])
    doc = ElementTree.fromstring(raw)
    fonts = {}
    rows = []
    for page, (i,sid,title,*_) in zip(doc.findall("page"),specs,strict=True):
        fonts.update((f.attrib["id"],f.attrib) for f in page.findall("fontspec"))
        headings = [t for t in page.findall("text") if int(t.attrib["top"]) < 54]
        chapter = "2.1.3" if i<=9 else "2.2.1"
        num = next(t for t in headings if "".join(t.itertext())==chapter)
        title_parts = sorted((t for t in headings if t is not num and int(t.attrib["left"])>=80),
                             key=lambda t:int(t.attrib["left"]))
        assert compact("".join("".join(t.itertext()) for t in title_parts))==compact(title)
        nf=fonts[num.attrib["font"]]
        title_fonts=[fonts[t.attrib["font"]] for t in title_parts]
        assert nf["size"]=="16" and "HarmonyOS_Sans_SC_Black" in nf["family"],(i,nf)
        assert all(hf["size"]=="28" and "MicrosoftYaHei" in hf["family"] for hf in title_fonts),(i,title_fonts)
        assert int(num.attrib["left"])+int(num.attrib["width"]) < int(title_parts[0].attrib["left"])
        assert max(int(t.attrib["left"])+int(t.attrib["width"]) for t in title_parts) < 827
        rows.append((i,sid,chapter,nf["family"],nf["size"],title_fonts[0]["family"],"28"))
    write_csv(out/"header_audit.csv",("page","slide_id","chapter","pdf_font","pdf_pt","title_font","title_pt"),rows)


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--base",type=Path,required=True)
    ap.add_argument("--template",type=Path,required=True)
    ap.add_argument("--out",type=Path,required=True)
    args=ap.parse_args()
    assert digest(args.base)==BASE and args.out.name=="language-v4"
    args.out.mkdir(exist_ok=True,parents=True)
    baseline=Presentation(args.base)
    deck=Presentation(args.base)
    original=Presentation(args.template).slides[2]
    specs=manuscript()
    firefly=next(a.image.blob for a in deck.slides[15].shapes if a.name=="S221-006-12")
    firefly_notes=deck.slides[15].notes_slide.notes_text_frame.text
    geom=[]
    edits=[]
    for slide,spec,prev in zip(deck.slides,specs,baseline.slides):
        p,sid,title,*_=spec
        assert slide.name==sid
        headers(slide,original,"2.1.3" if p<=9 else "2.2.1",title)
        rewrite(slide,spec,firefly,firefly_notes)
        for j,shape in enumerate(slide.shapes):
            role={4:"template-section",5:"title"}.get(j,"template-fixed") if j<9 else (
                "table" if shape.has_table else "text" if shape.has_text_frame and shape.text else "visual")
            geom.append((sid,shape.name,role,*rectangle(shape)))
            prior=next((a for a in prev.shapes if a.name==shape.name),None)
            if prior is None or rectangle(prior)!=rectangle(shape):
                edits.append((p,sid,shape.name,rectangle(prior) if prior is not None else "",rectangle(shape)))
    write_csv(args.out/"layout_manifest.csv",("slide_id","element_id","role","x","y","w","h"),geom)
    write_csv(args.out/"layout_adjustments.csv",("page","slide_id","element_id","before_xywh_pt","after_xywh_pt"),edits)
    base=args.out.resolve()
    path=base/f"{DECK}.pptx"
    deck.save(path)
    render(path,base/f"{DECK}.pdf",base/"png",geom,base/"powerpoint_audit.json",check_rendered_tables=True)
    contact_sheet([base/"png"/f"{i:02}_{sid}.png" for i,sid,*_ in specs],base/"contact_sheet.png")
    verify(Presentation(path),baseline,specs,base)
    check_pdf_headers(base,specs)


if __name__=="__main__":
    main()
