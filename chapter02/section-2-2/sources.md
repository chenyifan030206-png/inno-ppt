# 2.2 V2 来源与指标边界

课程边界来自本地新版大纲第 1–2 页。旧课件 89 页统计与 16 页讲解样本见《CONTENT_REVIEW_V2.md》。视觉采用原始模板2第 3 页。网页引用完整 URL 按页写入备注。

|编号|来源|适用范围|
|---|---|---|
|S1|[NASA SEH §4](https://www.nasa.gov/reference/4-0-system-design-processes/)|技术需求及追溯、逻辑分解|
|S2|[MIT Sloan Eppinger 教材页面](https://mitmgmtfaculty.mit.edu/eppinger/books/)|客户需求及产品规格的教材框架|
|S3|[Carr Lane 夹具布置](https://www.carrlane.com/engineering-resources/technical-information/power-workholding/design-information/machining-operations-fixture-layout)|定位、夹紧、载荷和工作路径|
|S4|[Jergens 快换板](https://www.jergensinc.com/en/product/quick-change-ball-lock-fixture-plate-kit)|实物和安装接口。图框保留完整图及尺寸标注|
|S5|[SCHUNK VERO-S 官方页](https://schunk.com/us/en/products/current-highlights/vero-s)|2026-12-01 核对：NSE3 快换重复定位精度 <0.005 mm，换装准备时间最多减少 90%，均为厂商声明。不能换算为单件工件装夹时长|
|S6|[ISO 12100:2010](https://www.iso.org/standard/12100)|机械风险评估与减小的框架。具体适用性由项目判定|
|S7|[GB/T 15706 标准检索](https://std.samr.gov.cn/search/stdPage?q=GB%2FT15706)|机械安全设计通则。未引用未经核对的标准条款|
|S8|[NASA §5.3 Product Verification](https://www.nasa.gov/reference/5-3-product-verification/)|试验、检查、分析、演示|
|S9|[NASA §5.4 Product Validation](https://www.nasa.gov/reference/5-4-product-validation/)|预期使用场景下的适用性|
|S10|[Agile Business Consortium MoSCoW](https://www.agilebusiness.org/resource/what-is-moscow-prioritization/)|课程展示前三类。第四类保留在备注|
|S11|[Magliner 型号表](https://www.magliner.com/collapsible-pt) / [厂商目录印刷页 10](https://www.magliner.com/online-catalog/2024/2024-Magline-Catalog.pdf#page=12)|2026-12-01 复核 MTA2-L 650 lb、折叠 29×16×8½ in、三档车体总长 24/32/40 in。按 25.4 mm/in 四舍五入为 737×406×216 mm，650 lb 约 295 kg。原图册直链本轮返回 403，使用同厂商目录的型号表交叉确认|
|V3|[仓库素材补充计划](MEDIA_PROMPTS_V3.md)|P02 与 P12 用新版主选视频 ID。P13 补充与 P12 备用为替换选项，保持已有主占位；未播放、未裁切|
|H|教学工况|所有 E1–E6、H1、阈值和分级为案例设定。R02、R03、R07 的样本数按正文与清单核对；无真实测样|

素材比例与位置见布局清单。P07、P13、P14 保留计划的 AI 教学插图占位。P16 选择真实尺寸图占位，因此可选 AI-S22-015-01 作为替换项。P09 采用原生功能树。P02 的 Jergens 图用 4:3 容器完整显示约 1.13:1 原件。两张 Magliner 图分别以 4:3 容器预留，后续等比铺放，保留折叠与展开的完整轮廓。

## 教学需求的出处与闭环

|ID|来源与层级|量测或核验|
|---|---|---|
|R01|H1 危险识别，必须|风险评估及措施验证。风险接受条件由项目确认|
|R02|E2 位置一致，必须|10 次重装取平面位置最大两两距离，暂定 ≤0.10 mm。准确性、转角和垂向误差另评|
|R03|E1 装夹效率，应该|计时 10 次，每次 ≤120 s。假设基线与目标同为 10 次最大值，目标降幅 (180−120)/180=33.3%|
|R04|E4 记录便利，增强|演示按工件标识检索记录|
|R05|E3 夹紧稳定，必须|加载试验及分析，工况与位移限值由项目确认|
|R06|E3 状态识别，必须|演示及异常工况试验，核验加工前就绪判据|
|R07|E5 运行稳定，应该|观察 100 次，一般功能故障暂定 ≤1 次。观察比例不外推长期失效率，安全项独立核验|
|R08|E6 维护便利，应该|规定清理工况下核查时间与可达性，计时及检查。限值由项目确认|

约束台账 C1 预算、C2 包络及接口、C3 材料与工艺、C4 安全与适用规定，均为设计输入类别。

## 24 页框架索引与证据边界

- P12（S22-023）保留 S5 厂商网页和 [VERO-S 主选视频](https://www.youtube.com/watch?v=UnqjEyEq6b0)。视频框 386 × 217.125 pt、实物次图 124 × 93 pt。厂商小于 0.005 mm 与最多 90% 适用于快换系统，单件装夹与停机量另列。放映全屏和授权静态备份待正式媒体阶段验证。
- P13（S22-012）十点为原生教学示意，名义点独立。橙线依据相同单位的数据空间计算，图中无实测值。教学验收仍为 10 次、最大两两距离 ≤0.10 mm。同一特征的二维坐标应由具备相应能力的测量系统取得。
- P20（S22-020）收录 R01/R02/R05/R06，P21（S22-024）收录 R03/R04/R07/R08。两页重复列头和 C1–C4，出处仍为 H1/E1–E6，验证原理用 S1/S8。P23（S22-021）仍用 S11 具体型号资料，项目素材 ID 按稳定页编号。
- ASSETS_V2.md 与 MEDIA_PROMPTS_V3.md 保留选型和历史页码，最新物理页码及占位坐标以 slide_map.csv 和 layout_manifest.csv 为准。媒体使用权、清晰度、播放与裁切待后续验收。
