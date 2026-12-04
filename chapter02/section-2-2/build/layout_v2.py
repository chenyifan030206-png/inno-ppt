"""Read the reviewed manuscript and lay out its 23 stable slides."""
import csv
import re
from pathlib import Path

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from build_skeleton import BLUE, GOLD, MUTED, NAVY, PALE, RULE, WHITE, format_text, rgb

SECTION = Path(__file__).resolve().parents[1]
ORANGE = "C85D24"
TYPES = (
    "导入", "案例", "概念", "方法", "矩阵", "方法", "概念", "原理", "原理",
    "矩阵", "定量", "视频案例", "定量", "定量与安全", "矩阵", "概念",
    "概念", "方法", "矩阵", "矩阵", "原理", "案例", "小结",
)
LAYOUTS = (
    "左导语、右应用图、下阶段带", "场景图与视频、右文与观察字段", "定义与三栏对照",
    "定义、五要素节点、完整实例", "转译矩阵", "定义、对照与核查条",
    "三层对照与三联图", "物料/能量/信息黑箱", "左功能树、右原理",
    "功能指标原生表", "计时轴与对比条", "厂商案例双占位与边界索引",
    "测量公式、XY散点和测量插图", "故障阵列与风险场景",
    "验证四法原生表", "正文、六维与接口图", "分层表与示例",
    "三级分支决策与解释", "并列分级矩阵", "验收矩阵、依据和约束台账",
    "三组因果路径与共用边界", "折叠/展开双图与案例任务", "五阶段与输出",
)
SOURCES = (
    "S1 S2 S3 S5", "S3 S4 V3", "S1 S2", "S1 S2", "S1 S3", "S1 H",
    "S1 S3", "S1 S3", "S1 S3", "S1 S3 S8", "S3 H", "S5 V3", "S3 H",
    "S6 S7 H", "S8 S9", "S3 S4 S6 S7", "S10 H", "S10 S6", "S1 S10 H",
    "S1 S8 H", "S1 S3 H", "S11", "S1 S2",
)
ASSETS = {
    1: (("IMG-S22-001-01", "VERO-S 夹具应用", "4:3"),),
    2: (("IMG-S22-002-01", "Jergens 虎钳与快换板", "4:3"),
        ("VIDEO-S22-002-01", "Haas 虎钳找正", "16:9")),
    7: (("AI-S22-007-01", "同一工件的三种夹紧方式", "3:1"),),
    12: (("IMG-S22-023-01", "SCHUNK 机内应用", "4:3"),
         ("VIDEO-S22-023-01", "VERO-S 托盘快换", "16:9")),
    13: (("AI-S22-012-01", "基准与重复测量情境", "4:3"),),
    14: (("AI-S22-013-01", "夹具机械危险区示意", "4:3"),),
    16: (("IMG-S22-015-01", "Jergens 安装接口尺寸图", "4:3"),),
    22: (("IMG-S22-021-01", "MTA2-L 折叠状态", "4:3"),
         ("IMG-S22-021-02", "MTA2-L 展开状态", "4:3")),
}
DENSITY = (42,148,7,219,165,169,137,186,152,67,185,130,141,6,113,135,52,106,169,
           122,55,6,149,9,135,169,9,89,88,149,56,84,50,6,50,85,63,111,57,48,105,
           17,36,0,30,0,93,63,158,144,76,83,10,115,39,12,71,58,58,58,48,35,11,11,
           17,11,32,25,26,45,28,43,124,82,13,87,16,89,18,149,16,90,11,171,15,12,99,63,50)


def load_specs():
    text = (SECTION / "CONTENT_REVIEW_V2.md").read_text(encoding="utf-8")
    pages = re.finditer(r"^### P(\d+) / (S22-\d{3}) ([^\n]+)\n(.*?)(?=^### P|\Z)",
                        text.split("## 4. 来源")[0], flags=re.M | re.S)
    result = []
    for page in pages:
        order, sid, title, content = page.groups()
        n = int(order)
        section = "2.2" if n == 1 else "2.2.1" if n <= 6 else "2.2.2" if n <= 15 else "2.2.3"
        fields = dict(line.split("：", 1) for line in content.splitlines()
                      if "：" in line and not line.startswith("布局："))
        if n == 20:
            key = next(key for key in fields if key.startswith("来源字典"))
            fields["来源字典"] = fields.pop(key)
        body = fields["正文"].replace("；", "。")
        if n == 12:
            body = body.replace("。这属于厂商给出的系统性能与应用效果，并非所有工件的完整装夹时间。",
                                "。上述系统性能与应用效果为厂商公开资料，适用边界为托盘或夹具快换。")
        if n == 22:
            body = body.replace("平台有24/32/40英寸三种长度。以上为该型号公开规格，不是新设计的目标值。",
                                "车体在三种平台位置的总长为24/32/40英寸。以上为该型号的公开规格。")
        cols = content.split("表：", 1)[1].splitlines() if "表：" in content else []
        rows = [line.split("｜") for line in cols if "｜" in line and
                not line.startswith(("底部：", "结论：", "布局：", "来源字典"))]
        result.append(dict(order=n, id=sid, title=title.strip(), section=section,
                           type=TYPES[n-1], layout=LAYOUTS[n-1], source=SOURCES[n-1],
                           body=body, fields=fields, rows=rows, assets=ASSETS.get(n, ())))
    assert [s["order"] for s in result] == list(range(1, 24))
    assert len({s["id"] for s in result}) == 23 and result[11]["id"] == "S22-023"
    return result


def table(p, values, y, height, widths, x=68):
    rows, cols = len(values), len(widths)
    assert all(len(row) == cols for row in values), values
    shape = p.slide.shapes.add_table(rows, cols, Pt(x), Pt(y), Pt(sum(widths)), Pt(rows*height))
    native = shape.table
    native.first_row = native.horz_banding = False
    for column, width in zip(native.columns, widths):
        column.width = Pt(width)
    for i, row in enumerate(values):
        native.rows[i].height = Pt(height)
        for j, value in enumerate(row):
            cell = native.cell(i, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(NAVY if i == 0 else WHITE if i % 2 else PALE)
            align = PP_ALIGN.LEFT if i == 0 or j == 0 or (cols == 5 and j in (2, 4)) else PP_ALIGN.JUSTIFY
            format_text(cell.text_frame, value, 18, align, WHITE if i == 0 else NAVY, i == 0)
            cell.text_frame.paragraphs[0].line_spacing = 1.5
            cell.margin_left = cell.margin_right = Pt(7)
            cell.margin_top = cell.margin_bottom = Pt(0)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    p.record(shape, "table", "微软雅黑 18 pt / 1.5", notes="列宽 pt " + "/".join(map(str,widths)))


def asset(p, item, x, y, w):
    aid, subject, ratio = item
    a, b = map(int, ratio.split(":"))
    p.box(f"{subject}\n{aid}  {ratio}", x, y, w, w*b/a, "asset", 14, PALE, MUTED,
          asset=aid, notes=f"{ratio}；完整显示；ASSETS_V2 / MEDIA_PROMPTS_V3")


def band(p, y, labels, x=68, w=824, h=45, gap=12, size=18):
    width = (w - gap*(len(labels)-1))/len(labels)
    for i, label in enumerate(labels):
        p.label(label, x+i*(width+gap), y, width, h, size, PALE)


def flow(p, labels, y, x=68, w=824, size=18):
    width = (w - 34*(len(labels)-1))/len(labels)
    band(p, y, labels, x, w, 45, 34, size)
    for i in range(len(labels)-1):
        p.arrow(x+i*(width+34)+width+3, y+1)


def split_labels(text):
    return text.rstrip("。").split("｜")


def body(p, s, y, h, x=68, w=824, size=20):
    shape = p.box(s["body"], x, y, w, h, size=size)
    if s["order"] in (3, 22):
        shape.text_frame.margin_right = Pt(9)


def footer(p, text, y=392, h=60):
    p.box(text, 68, y, 824, h, size=18)


def caption(p, text, x, y, w, h=23):
    p.box(text, x, y, w, h, "label", 13, color=MUTED)


def split_matrix(row):
    return [item.split("｜") for item in row.rstrip("。").split("；")]


def draw(p, s):
    n, f, a = s["order"], s["fields"], s["assets"]
    if n == 1:
        body(p,s,89,292,68,430,21)
        asset(p,a[0],529,105,363)
        caption(p,"来源：SCHUNK VERO-S 产品资料",529,378,363)
        flow(p,["表达需求","分解功能并量化","判断优先级"],401)
    elif n == 2:
        asset(p,a[0],68,77,224)
        asset(p,a[1],68,253,224)
        caption(p,"来源：Jergens、Haas Automation",68,389,250)
        body(p,s,88,198,326,566)
        p.box("案例观察框架包括发生场景、操作过程、时间与质量影响、现有替代方式。观察场景为教学设定。",
              326,298,566,97,size=18)
    elif n == 3:
        body(p,s,79,112)
        table(p,[["用户语言（示例）","用户需求","工程需求"],
                 ["“装夹太慢”","减少重复换件中的辅助操作时间","规定工件与工况下，单次装夹时间不超过目标上限"]],
              207,78,(190,290,344))
        footer(p,f["结论"],386,63)
    elif n == 4:
        body(p,s,80,117)
        flow(p,["主体","场景","任务","问题","结果"],215)
        for i, item in enumerate(split_labels(f["五要素"].replace("同类工件批量加工","批量加工同类件"))):
            p.box(item,68+i*171.6,269,137.6,71,size=18)
        footer(p,f["完整表达"],356,91)
    elif n == 5:
        body(p,s,77,70)
        table(p,s["rows"],152,41,(215,210,399))
        footer(p,f["底部"],407,46)
    elif n == 6:
        body(p,s,79,117)
        p.label("模糊表达",68,207,279,45,20,PALE)
        p.label("规范表达",375,207,517,45,20,PALE)
        p.box("“尽量快速完成装夹”",68,263,290,84,size=20)
        p.box(f["对照"].split("规范表达：")[1],375,259,517,94,size=19)
        footer(p,f["检查项"].replace("是否明确？","明确。").replace("是否可测？","可测。")
               .replace("是否有依据？","有依据。").replace("是否不必要地限定实现方案？","保留实现方案选择空间。"),376,70)
    elif n == 7:
        body(p,s,77,104)
        table(p,[["层次","夹具实例"],["功能","保持工件位置"],["性能","规定载荷下工件位移不超过允许值"],
                 ["实现方式","手动压板、机械快夹或动力夹紧等候选结构"]],186,31,(177,647))
        asset(p,a[0],68,322,360)
        p.box(f["结论"],461,330,431,100,size=19)
    elif n == 8:
        body(p,s,77,129)
        for i,line in enumerate(["物料：待装工件","能量：操作或驱动","信息：操作指令"]):
            p.label(line,68,222+41*i,230,35,18)
            p.arrow(302,218+41*i)
        p.box("夹具系统\n定位、夹紧、释放",335,221,244,121,"label",21,PALE,BLUE,True)
        p.arrow(584,257)
        p.box("装夹：已定位并夹紧的工件、状态信息。\n卸件：已释放的工件。",623,222,269,120,size=18)
        footer(p,"边界条件：机床基准、加工载荷、空间及环境。",373,62)
    elif n == 9:
        body(p,s,80,247,483,409,19)
        p.label("总功能：建立并保持加工所需\n工件状态，支持卸件",68,88,373,70,19,PALE)
        p.block(252,158,2,22,RULE,"tree-connector")
        p.block(158,180,192,2,RULE,"tree-connector")
        for x, title, actions in ((68,"主工作子功能",["定位工件","保持夹紧","释放工件"]),
                                  (263,"辅助功能",["确认就绪","清洁维护"])):
            p.block(x+90,182,2,19,RULE,"tree-connector")
            p.label(title,x,201,178,38,18,PALE)
            p.block(x+12,239,2,102,RULE,"tree-connector")
            for j, action in enumerate(actions):
                p.block(x+14,250+j*33,17,2,RULE,"tree-connector")
                p.box(action,x+36,239+j*33,140,31,size=18)
        flow(p,["定位","夹紧","确认状态","加工（外部）","释放"],387,size=17)
    elif n == 10:
        body(p,s,78,77)
        values = s["rows"]
        table(p,values,159,35,(151,263,105,305))
        footer(p,"状态识别判据随工况定义。循环故障比例用于观察运行稳定性。",410,40)
    elif n == 11:
        body(p,s,77,124)
        flow(p,["开始把待装工件放入夹具","完成夹紧并确认就绪"],204)
        for i,(label,value,color) in enumerate((("10 次最大值 · 假设基线",180,RULE),
                                                ("10 次最大值 · 教学目标",120,BLUE))):
            y=269+i*55
            p.label(label,68,y,250,35,18)
            p.block(324,y+10,2*value,17,color,"comparison-bar")
            p.label(f"{value} s",696,y,110,35,19)
        footer(p,"验收示例：连续 10 次均 ≤120 s。相对假设基线的目标降幅为 33.3%。",382,64)
    elif n == 12:
        body(p,s,78,235,68,505,19)
        asset(p,a[0],630,79,230)
        asset(p,a[1],630,264,230)
        caption(p,"厂商公开资料：SCHUNK",68,313,505)
        for i,(label,desc) in enumerate((("单件装夹时间","工件装入夹具"),("托盘或夹具换装时间","夹具装入机床"),
                                          ("机床停机时间","有效生产中断"))):
            y=348+i*34
            p.label(label,68,y,222,31,18)
            p.box(desc,303,y,272,31,size=18)
    elif n == 13:
        body(p,s,77,120)
        p.label("Dₘₐₓ = maxᵢ﹤ⱼ √[(xᵢ − xⱼ)² + (yᵢ − yⱼ)²]",68,197,530,40,23)
        p.block(84,378,277,2,RULE,"axis")
        p.block(84,266,2,112,RULE,"axis")
        p.label("X",370,359,33,23,16)
        p.label("Y",67,240,30,23,16)
        for x,y in ((123,339),(148,311),(172,325),(201,292),(219,312),(245,321),
                    (263,298),(281,314),(300,283),(322,269)):
            p.box("",x,y,8,8,"marker",16,BLUE)
        caption(p,"平面测点示意（10 个点位，未赋实测坐标）",68,385,510)
        asset(p,a[0],620,204,254)
        footer(p,"教学判据 Dₘₐₓ ≤0.10 mm（10 次）。该指标不评价转角、垂向误差和相对名义位置的准确性。",412,44)
    elif n == 14:
        body(p,s,77,165,68,432,18)
        p.box(f["安全"].replace("；","。"),523,78,369,179,size=18)
        p.label("观察故障比例 = 故障循环数 / 总观察循环数",68,244,453,35,17)
        for i in range(100):
            p.block(68+(i%20)*15,284+(i//20)*15,11,11,ORANGE if i==0 else RULE,"cycle-cell")
        caption(p,"教学观察：100 次中 1 次故障",68,358,432,20)
        p.box("R07 暂定 100 次循环内一般故障至多 1 次。安全相关故障按 R01、R05、R06 单独处理。",
              68,379,468,77,size=18)
        asset(p,a[0],630,264,224)
    elif n == 15:
        body(p,s,77,80)
        table(p,[["方法","实施方式","夹具实例"],*s["rows"]],160,43,(111,329,384))
        footer(p,f["结论"].replace("；","。"),389,65)
    elif n == 16:
        body(p,s,77,130)
        for i,(title, desc) in enumerate(zip(["成本","空间","材料","工艺","安全","法规"],split_labels(f["案例六项"]))):
            y=221+i*35
            p.label(title,68,y,99,31,19)
            p.box(desc,180,y,360,31,size=18)
        asset(p,a[0],561,213,320)
    elif n == 17:
        body(p,s,77,141)
        table(p,[["需求层级","判断依据","夹具例项"],
                 ["必须满足","缺失即不可接受","安全夹紧、规定定位一致性"],
                 ["应该满足","影响明显且存在替代方式","降低装夹时间和清理负担"],
                 ["可以增强","有附加价值，可按资源安排","自动操作记录，人工记录可替代"]],
              228,50,(155,315,354))
    elif n == 18:
        body(p,s,77,136)
        p.label("依次核查",68,223,425,29,19)
        p.label("符合时",543,223,155,29,19)
        p.label("否则",731,223,161,29,19)
        steps = [
            ("① 有强制门槛", "必须满足", "进入 ②"),
            ("② 缺失会使交付不可接受", "必须满足", "进入 ③"),
            ("③ 损失明显且有替代方式", "应该满足", "增强或暂缓"),
        ]
        for i,(test,yes,no) in enumerate(steps):
            y=257+i*45
            p.box(test,68,y,425,37,size=19)
            p.arrow(502,y-3,30)
            p.label(yes,543,y,154,37,18,PALE)
            p.label(no,731,y,161,37,18)
        footer(p,"安全、适用法规和任务边界属于交付门槛，须独立检查。",401,48)
    elif n == 19:
        body(p,s,77,76)
        rows=split_matrix(f["表"])
        rows[6]=["R07 故障观察","应该","改善稳定性，安全另核"]
        rows.append(["R08 清洁维护","应该","减少清理负担"])
        for i in range(2):
            table(p,[["需求","层级","分级理由"],*rows[i*4:i*4+4]],164,49,(140,59,198),68+i*427)
        footer(p,"分级适用于上述假设工况。工况、可替代方式或交付目标改变时，应重新判断。",419,36)
    elif n == 20:
        body(p,s,76,67,size=18)
        rows=s["rows"]
        rows[0]=["ID","验收判据（教学暂定）","层级","验证","来源"]
        rows.append(["R08","规定工况下清理时间与可达性满足要求","应该","计时 / 检查","E6"])
        table(p,rows,145,29,(58,456,58,197,55))
        p.box("约束台账：C1 预算、C2 包络及接口、C3 材料与工艺、C4 安全与适用规定。",
              68,408,824,46,size=18)
    elif n == 21:
        body(p,s,77,145)
        pairs = [
            ("R03 缩短装夹时间", "找正或确认时间缩短，影响 R02 位置一致性和 R06 就绪确认"),
            ("提高夹具刚度", "增加材料或支承结构，可能提高质量及制造成本"),
            ("扩大适用范围", "新增调节或更换接口，可能增加机构复杂程度"),
        ]
        for i,(change,effect) in enumerate(pairs):
            y=225+i*56
            p.label(change,68,y,238,49,18)
            p.arrow(310,y+2,31)
            p.box(effect,354,y,538,49,size=18)
        footer(p,"共用边界：R02 定位验收、R06 就绪判据及适用安全要求。方案设计可改变上述关系。",399,53)
    elif n == 22:
        asset(p,a[0],68,79,222)
        asset(p,a[1],68,257,222)
        caption(p,"来源：Magliner MTA2-L 型号资料",68,426,254)
        body(p,s,80,222,313,579,19)
        p.label("应用任务",313,305,579,35,20)
        p.box(f["实践任务"].replace("；","。"),323,343,569,112,size=19)
    elif n == 23:
        body(p,s,78,151)
        flow(p,["需求证据","五要素描述","功能与指标","约束和层级","需求清单"],244,size=17)
        for i,line in enumerate(["场景与影响","任务与结果","功能树和验证","可行与交付边界","判据和依据"]):
            p.box(line,68+i*171.6,302,137.6,63,size=18)
        footer(p,"下一阶段：识别功能冲突并形成可比较的概念方案。",384,63)


def source_links():
    text=(SECTION/"CONTENT_REVIEW_V2.md").read_text(encoding="utf-8")
    links={}
    for line in text.splitlines():
        if re.match(r"^S\d+ ",line):
            links[line.split()[0]]=re.findall(r"https?://[^\s）]+",line)
    links["S11"].append("https://www.magliner.com/online-catalog/2024/2024-Magline-Catalog.pdf#page=12")
    links["V3"]=["https://github.com/chenyifan030206-png/inno-ppt/blob/main/chapter02/section-2-2/MEDIA_PROMPTS_V3.md"]
    return links


def planning(specs):
    with (SECTION/"slide_map.csv").open("w",encoding="utf-8",newline="") as file:
        writer=csv.writer(file)
        writer.writerow(["order","slide_id","title","section","type","layout","source","asset_ids"])
        for s in specs:
            writer.writerow([*(s[k] for k in ("order","id","title","section","type","layout","source")),
                             " ".join(a[0] for a in s["assets"])])
    parts=["# 2.2 V2 逐页故事板\n",
           "完整正文以 CONTENT_REVIEW_V2.md 为基准。下表说明页面节奏与素材位置。布局清单给出坐标。\n"]
    for s in specs:
        assets="、".join(f"{aid}（{ratio}）" for aid,_,ratio in s["assets"]) or "原生编辑对象"
        parts.append(f'## P{s["order"]:02} · {s["id"]} · {s["title"]}\n\n{s["body"]}\n\n'
                     f'- 表达与版式：{s["layout"]}\n- 占位或图形：{assets}\n- 来源：{s["source"]}\n')
    (SECTION/"storyboard.md").write_text("\n".join(parts),encoding="utf-8")
