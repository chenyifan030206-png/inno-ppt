"""Approved visual direction for the full, editable 24-page review deck."""
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

from build_design_samples import connect, measurement, rail, sentences, tagged
from build_skeleton import BLUE, FONT, MUTED, NAVY, PALE, RULE, WHITE, format_text, rgb
from engineering import QUESTIONS
from layout_v2 import asset, caption, load_specs, split_labels

WIDTH=824
LEFT=68
RIGHT=892
LIGHT_BLUE="DCE8FA"
AMBER="B36529"
REQUIREMENTS={
    "R01":"风险减小", "R02":"位置一致", "R03":"装夹时间", "R04":"操作记录",
    "R05":"保持夹紧", "R06":"状态确认", "R07":"循环故障", "R08":"清洁维护",
}
REGISTRY="约束台账：C1 预算、C2 包络及接口、C3 材料与工艺、C4 安全与适用规定。"
CONTINUATION="结合案例工况和可用的替代方式，确定效率、记录、运行稳定性及清洁维护的改善要求。"


def review_specs():
    specs=load_specs()
    main=specs[19]
    main["title"]="工程需求清单（1/2）"
    main["layout"]="必须项原生矩阵与约束台账"
    extra={**main,"id":"S22-024","title":"工程需求清单（2/2）","layout":"改善项原生矩阵与约束台账",
           "body":CONTINUATION}
    specs.insert(20,extra)
    forms=("图文导入","案例证据双区","三段转译对照","术语／内涵／实例索引","轻表格",
           "正反案例与核查","主图与三类解释","三路输入输出图","功能树和外部工序",
           "指标矩阵","计时轴与目标条带","主视频与厂商数据","双图区与公式",
           "循环阵列与风险减小","方法—证据—例项","尺寸图与约束","纵向层级",
           "带方向的决策树","按层级分组",main["layout"],extra["layout"],
           "指标因果路径","搬运车双态案例","阶段输出与任务")
    for i,(spec,layout) in enumerate(zip(specs,forms),1):
        spec["page"]=i
        spec["layout"]=layout
    return specs


def text(p,copy,x,y,w,h,size=19,top=False):
    shape=p.box(copy,x,y,w,h,size=size)
    if top:
        shape.text_frame.vertical_anchor=MSO_ANCHOR.TOP
    return shape


def full(p,copy,y,h,size=19):
    return text(p,copy,LEFT,y,WIDTH,h,size)


def lead(p,s,height=89,size=19):
    return full(p,s["body"],76,height,size)


def arrow(p,x1,y1,x2,y2):
    connect(p,x1,y1,x2,y2,"direction",BLUE)
    line=p.slide.shapes[-1]._element.spPr.get_or_add_ln()
    tail=OxmlElement("a:tailEnd")
    tail.set("type","triangle")
    line.append(tail)


def strip(p,items,y,width=824,x=68):
    step=width/len(items)
    for i,(heading,detail) in enumerate(items):
        left=x+i*step
        rail(p,left,y,step-17,BLUE)
        p.label(heading,left,y+6,step-17,26,18)
        text(p,detail,left,y+36,step-17,31,18)


def matrix(p,rows,y,widths,heights,size=18):
    if isinstance(heights,int):
        heights=[heights]*len(rows)
    shape=p.slide.shapes.add_table(len(rows),len(widths),Pt(LEFT),Pt(y),Pt(sum(widths)),Pt(sum(heights)))
    grid=shape.table
    grid.first_row=grid.horz_banding=False
    for col,w in zip(grid.columns,widths):
        col.width=Pt(w)
    for ri,(values,h) in enumerate(zip(rows,heights)):
        grid.rows[ri].height=Pt(h)
        for ci,value in enumerate(values):
            cell=grid.cell(ri,ci)
            caption_col=ci==0 or (len(widths)==5 and ci in (2,4))
            align=PP_ALIGN.LEFT if ri==0 or caption_col else PP_ALIGN.JUSTIFY
            cell.fill.solid()
            cell.fill.fore_color.rgb=rgb(LIGHT_BLUE if ri==0 else WHITE if ri%2 else PALE)
            format_text(cell.text_frame,value,size,align,NAVY,ri==0 or ci==0)
            cell.text_frame.paragraphs[0].line_spacing=1.5
            cell.margin_left=cell.margin_right=Pt(7)
            cell.margin_top=cell.margin_bottom=Pt(0)
            cell.vertical_anchor=MSO_ANCHOR.MIDDLE
    p.record(shape,"table",f"{FONT} {size} pt / 1.5",notes=f"列宽 {widths} pt；行高 {heights} pt")


def intro(p,s):
    text(p,s["body"],68,76,324,264,19)
    asset(p,s["assets"][0],412,79,480)
    caption(p,"来源：SCHUNK VERO-S 产品资料",412,440,480,19)
    for i,label in enumerate(("需求表达","功能分解与性能量化","约束与优先级"),1):
        y=342+(i-1)*37
        rail(p,68,y,318)
        tagged(p,f"{i:02}",label,68,y+2,318)


def scene(p,s):
    asset(p,s["assets"][0],68,77,262)
    asset(p,s["assets"][1],68,283,226)
    caption(p,"来源：Jergens、Haas Automation",68,417,266)
    clauses=sentences(s["body"])
    for head,clause,y,h in zip(("操作情境","时间与质量影响","需求证据"),clauses,(79,158,252),(47,62,96)):
        p.label(head,357,y,535,26,18)
        text(p,clause,357,y+27,535,h,18)
    text(p,"记录发生场景、操作过程、时间与质量影响、现有替代方式。观察场景为教学设定。",357,381,535,70,18)


def translation(p,s):
    labels=("用户语言","用户需求","工程需求")
    examples=("“装夹太慢”（示例）","减少重复换件中的辅助操作时间",
              "规定工件与工况下，单次装夹时间不超过目标上限。")
    for i,(title,definition,example) in enumerate(zip(labels,sentences(s["body"]),examples),1):
        y=85+103*(i-1)
        tagged(p,f"{i:02}",title,68,y+10,177)
        text(p,definition,251,y,352,92,18)
        text(p,example,623,y,269,92,18)
        rail(p,68,y+95,824)
    full(p,s["fields"]["结论"],391,64,18)


def five_elements(p,s):
    opening,*definitions=sentences(s["body"])
    full(p,opening,76,35)
    for x,w,label in ((68,156,"需求要素"),(231,387,"基本内涵"),(633,259,"工程实例")):
        p.label(label,x,113,w,26,18)
    rail(p,68,141,824,BLUE)
    names=("使用主体","使用场景","任务目标","现有问题","预期结果")
    for i,(title,definition,example) in enumerate(zip(names,definitions,split_labels(s["fields"]["五要素"])),1):
        y=145+43*(i-1)
        tagged(p,f"{i:02}",title,68,y,157)
        text(p,definition,231,y,390,39,18)
        text(p,example,633,y,259,39,18)
        rail(p,68,y+40,824)
    p.label("完整需求表述",68,366,824,25,17)
    p.box(s["fields"]["完整表达"],68,394,824,64,size=19,fill=PALE)


def compare_expression(p,s):
    lead(p,s,108)
    for x,w,head,color in ((68,284,"含糊表述",RULE),(380,512,"可检验表述",BLUE)):
        rail(p,x,191,w,color)
        p.label(head,x,198,w,36,21)
    text(p,"“尽量快速完成装夹”",68,244,284,61,20)
    text(p,s["fields"]["对照"].split("规范表达：")[1],380,240,512,113)
    rail(p,68,363,824)
    p.label("表达核查",68,370,824,27,18)
    full(p,"明确对象和工况，使用可测指标，说明阈值依据，并为实现方式保留选择空间。",400,55,18)


def three_implementations(p,s):
    asset(p,s["assets"][0],68,76,600)
    for i,name in enumerate(("手动压板","机械快夹","动力夹紧")):
        x=68+i*200
        p.label(name,x+7,278,186,30,18)
        p.slide.shapes[-1].text_frame.paragraphs[0].alignment=PP_ALIGN.CENTER
    p.label("共同任务",689,87,203,32,21)
    text(p,"保持工件位置。",689,126,203,49)
    p.label("性能要求",689,186,203,34,21)
    text(p,"规定载荷下，工件位移不超过允许值。",689,223,203,67,18)
    for i,(name,definition) in enumerate(zip(("功能","性能","实现方式"),sentences(s["body"]))):
        x=68+i*278
        rail(p,x,309,265,BLUE)
        p.label(name,x,312,265,24,18)
        text(p,definition,x,338,265,94,18,top=True)
    full(p,s["fields"]["结论"],433,27,18)


def boundary(p,s):
    clauses=sentences(s["body"])
    full(p,clauses[0]+clauses[1],76,105)
    for i,l in enumerate(("物料 · 待装工件","能量 · 操作或驱动","信息 · 装夹指令")):
        y=211+46*i
        p.label(l,68,y,245,33,19)
        arrow(p,314,y+17,365,y+17)
    p.box("夹具系统\n定位、夹紧、释放",373,208,214,137,"label",22,PALE,NAVY,True)
    arrow(p,587,276,620,276)
    text(p,"装夹后输出已定位并夹紧的工件及状态信息。卸件时输出已释放的工件。",630,208,262,137,18)
    full(p,clauses[2]+clauses[3],354,68,18)
    p.label("边界条件 · 机床基准、加工载荷、空间及环境",68,426,824,30,18)


def function_tree(p,s):
    clauses=sentences(s["body"])
    full(p,clauses[0],76,46)
    p.label("总功能 · 建立并保持加工所需工件状态，支持卸件",68,126,824,35,20)
    connect(p,80,161,80,381)
    labels=("定位工件","保持夹紧","释放工件","辅助 · 确认就绪与清洁维护")
    for i,(label,definition) in enumerate(zip(labels,clauses[1:])):
        y=166+i*56
        connect(p,80,y+21,102,y+21)
        p.label(label,113,y,276,44,18)
        text(p,definition,400,y,492,49,18)
        rail(p,112,y+51,780)
    p.label("工作顺序",68,397,105,38,18)
    for i,label in enumerate(("定位","夹紧","状态确认","加工（外部）","释放")):
        x=178+i*144
        p.label(label,x,397,113,38,18)
        if i<4:
            arrow(p,x+111,416,x+137,416)


def timing(p,s):
    lead(p,s,116)
    p.label("起点 · 开始把待装工件放入夹具",68,196,389,34,19)
    p.label("终点 · 完成夹紧并确认就绪",535,196,357,34,19)
    arrow(p,68,235,892,235)
    for i,(name,val,col) in enumerate((("假设基线",180,RULE),("教学目标",120,BLUE))):
        y=260+i*51
        p.label(name,68,y,112,31,18)
        p.block(186,y+7,val*2.25,17,col,"data-bar")
        p.label(f"{val} s",605,y,113,31,20)
    p.label("33.3%",739,267,153,50,33)
    caption(p,"相对假设基线的目标降幅",739,328,153,24)
    full(p,"验收示例：同一工况下连续 10 次均 ≤120 s。180 s 与 120 s 均按 10 次最大值比较。",384,64)


def video_case(p,s):
    one,two,*_=sentences(s["body"])
    asset(p,s["assets"][1],68,77,386)
    aid,_,ratio=s["assets"][0]
    p.box(f"机内应用\n{aid}\n{ratio}",68,298,124,93,"asset",12,PALE,MUTED,
          asset=aid,notes="4:3；厂商实物次图；完整显示")
    caption(p,"来源：SCHUNK VERO-S 官方资料",204,315,248)
    text(p,"观察定位接口与托盘换装。",204,341,248,43,18)
    text(p,one+two,476,77,416,142,19)
    for i,(value,label) in enumerate((("<0.005 mm","NSE3 重复定位精度"),("最多 90%","换装准备时间降幅"))):
        y=225+i*57
        rail(p,476,y,416)
        p.label(value,476,y+3,167,41,25)
        p.label(label,647,y+3,245,41,18)
    text(p,"两项均为厂商公开声明，适用于托盘或夹具快换。单件装夹使用独立的计时口径。",476,328,416,64,18)
    strip(p,(("单件装夹时间","工件装入夹具"),("托盘或夹具换装时间","夹具装入机床"),
             ("机床停机时间","有效生产中断")),393)


def reliability(p,s):
    p.label("循环故障观察",68,76,414,27,19)
    p.label("机械风险减小",522,76,370,27,19)
    text(p,s["body"],68,105,432,167,18)
    text(p,s["fields"]["安全"].replace("；","。"),522,105,370,187,18)
    p.label("观察故障比例 = 故障循环数 / 总观察循环数",68,276,413,32,18)
    for i in range(100):
        p.block(68+(i%20)*17,313+(i//20)*12,12,8,AMBER if i==0 else RULE,"cycle-cell")
    caption(p,"教学观察 · 100 次中 1 次故障",68,373,413,20)
    text(p,"R07 暂定 100 次循环内一般故障至多 1 次。安全相关故障按 R01、R05、R06 单独处理。",
         68,394,413,65,18)
    asset(p,s["assets"][0],553,294,218)


def verification(p,s):
    lead(p,s,75)
    for x,w,head in ((68,130,"方法"),(207,332,"证据取得方式"),(552,340,"夹具实例")):
        p.label(head,x,154,w,27,18)
    for i,(head,method,example) in enumerate(s["rows"]):
        y=188+49*i
        rail(p,68,y,824,BLUE if i==0 else LIGHT_BLUE)
        tagged(p,f"{i+1:02}",head,68,y+3,127)
        text(p,method,207,y+3,332,43,18)
        text(p,example,552,y+3,340,43,18)
    full(p,s["fields"]["结论"].replace("；","。"),391,63,18)


def constraints(p,s):
    lead(p,s,126)
    asset(p,s["assets"][0],559,204,333)
    for i,(name,detail) in enumerate(zip(("成本","空间","材料","工艺","安全","法规"),split_labels(s["fields"]["案例六项"]))):
        y=211+i*40
        p.label(name,68,y,96,33,19)
        text(p,detail,168,y,347,33,18)
        rail(p,68,y+36,447)


def levels(p,s):
    intro,*defs=sentences(s["body"])
    full(p,intro,76,38)
    entries=(("必须满足","安全夹紧及规定的定位一致性"),("应该满足","降低装夹时间和清理负担"),
             ("可以增强","自动操作记录，可由人工记录替代"))
    for i,((title,example),definition) in enumerate(zip(entries,defs)):
        y=123+i*109
        rail(p,68,y,824,BLUE if i==0 else LIGHT_BLUE)
        p.label(title,68,y+10,154,42,22)
        text(p,definition,235,y+3,657,65,19)
        caption(p,"夹具例项",235,y+69,81,26)
        text(p,example,320,y+69,572,31,18)


def decision(p,s):
    lead(p,s,115)
    for i,(_,ask,yes,_) in enumerate(QUESTIONS):
        y=204+i*70
        p.label(ask,98,y,430,36,19,PALE)
        arrow(p,528,y+18,662,y+18)
        p.label("是",573,y-12,35,23,16)
        p.label(yes,675,y,217,36,21)
        stop=y+70 if i<2 else 427
        arrow(p,151,y+36,151,stop)
        p.label("否",165,y+40,36,22,16)
    p.label("可以增强或暂缓",98,428,330,30,19)
    text(p,"硬约束须独立满足。",675,428,217,30,18)


def grouping(p,s):
    lead(p,s,77)
    data=(("必须满足",(("R01","人员与设备安全"),("R02","超限可能影响加工质量"),
                      ("R05","防止加工中工件移动"),("R06","进入加工前确认就绪"))),
          ("应该满足",(("R03","现有生产节拍仍可接受"),("R07","改善运行稳定性"),("R08","减少清理负担"))),
          ("可以增强",(("R04","人工记录可以替代"),)))
    for i,(head,items) in enumerate(data):
        x=68+i*278
        rail(p,x,161,264,BLUE if i==0 else LIGHT_BLUE)
        p.label(head,x,165,264,35,22)
        for j,(rid,reason) in enumerate(items):
            y=206+j*51
            p.label(f"{rid} {REQUIREMENTS[rid]}",x,y,264,23,18)
            text(p,reason,x,y+23,264,28,18)
    full(p,"分级适用于上述案例。安全相关故障由 R01、R05、R06 单独验收。",414,43,18)


def requirement_rows(spec):
    return [*spec["rows"][1:],["R08","规定工况下清理时间与可达性满足要求","应该","计时 / 检查","E6"]]


def checklist(p,s):
    main=s["id"]=="S22-020"
    lead(p,s,67)
    p.label("必须项与安全门槛" if main else "效率、记录、运行与维护",68,145,824,29,20)
    allowed={"R01","R02","R05","R06"} if main else {"R03","R04","R07","R08"}
    rows=[[f"{rid} {REQUIREMENTS[rid]}",*rest] for rid,*rest in requirement_rows(s) if rid in allowed]
    matrix(p,[["ID 与名称","验收判据（教学暂定）","层级","验证方法","来源"],*rows],
           176,(145,370,59,195,55),(36,44,53,70,44) if main else (36,47,42,47,48),20)
    full(p,REGISTRY,430 if main else 411,30 if main else 36,18)


def tradeoff(p,s):
    lead(p,s,144)
    pairs=(("R03 装夹提速","找正及确认时间可能缩短","R02 位置一致／R06 状态确认"),
           ("提高夹具刚度","增加材料或支承结构","质量及制造成本可能上升"),
           ("扩大适用范围","增加调节或更换接口","机构复杂程度可能上升"))
    for i,(a,b,c) in enumerate(pairs):
        y=227+i*52
        p.label(a,68,y,217,40,18)
        arrow(p,286,y+20,324,y+20)
        text(p,b,333,y,251,40,18)
        arrow(p,587,y+20,621,y+20)
        text(p,c,630,y,262,40,18)
    full(p,"共用边界：定位验收、就绪判据与适用安全要求。方案设计可改变上述潜在关系。",396,59,18)


def cart(p,s):
    asset(p,s["assets"][0],68,77,209)
    asset(p,s["assets"][1],68,244,209)
    caption(p,"来源：Magliner MTA2-L 型号资料",68,405,233,23)
    text(p,s["body"],313,77,579,197,19).text_frame.margin_right=Pt(9)
    p.label("应用任务 · 转运与空车收纳",319,277,573,36,20)
    text(p,s["fields"]["实践任务"].replace("；","。"),319,318,573,131,19)


def recap(p,s):
    *clauses,output=sentences(s["body"])
    headings=("需求证据与转译","功能分解","性能量化","约束与层级")
    for i,(head,clause) in enumerate(zip(headings,clauses),1):
        y=78+(i-1)*62
        tagged(p,f"{i:02}",head,68,y,247)
        text(p,clause,323,y,569,54,18)
        rail(p,68,y+57,824)
    p.label("05  工程需求清单",68,327,824,32,21)
    full(p,output,361,50,18)
    p.label("第三章 · 识别功能冲突，形成可比较的概念方案",68,421,824,35,19)


def draw(p,s):
    if s["id"]=="S22-024":
        checklist(p,s)
        return
    n=s["order"]
    if n==5:
        lead(p,s,64)
        matrix(p,s["rows"],145,(222,210,392),41)
        full(p,s["fields"]["底部"],399,54,18)
    elif n==10:
        lead(p,s,70)
        matrix(p,s["rows"],151,(147,241,119,317),36)
        full(p,"状态识别判据随工况定义。循环故障比例用于观察运行稳定性。",410,43,18)
    elif n==13:
        measurement(p,s,"A")
    else:
        cases={1:intro,2:scene,3:translation,4:five_elements,6:compare_expression,7:three_implementations,
               8:boundary,9:function_tree,11:timing,12:video_case,14:reliability,15:verification,
               16:constraints,17:levels,18:decision,19:grouping,20:checklist,21:tradeoff,22:cart,23:recap}
        cases[n](p,s)
