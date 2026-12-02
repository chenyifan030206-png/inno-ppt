# 21页作者稿审核与正式素材准备执行单 V3
审核基线 PR #3 exact head 625686c896bca8db0c326ddb4498d5fe0abe2faa；作者原脚本 6c90fa292434d9f62b5ccef13491a6986488fc2e。2026-12-02。
审核结论：CONTENT_STRUCTURE_PASS，VISUAL_PENDING。实际核查PR元数据、build_production.py、verify_production.py、qa_production.md、layout_adjustments.csv、slide_map.csv、asset_requests.csv、sources.md、STATE.md。21页（9+12）、稳定ID、4案例、14媒体框均保留；作者正文原则冻结。没有取得21页实际PDF/PPTX/PNG，未独立运行本地PowerPoint，不能声称视觉关口A完全通过。用户要求审核后推进，当前可开展素材准备、登记和非破坏性本地预检；正式替换须待用户确认实际PDF或明确授权进入媒体整合。禁止合并PR、覆盖production-v2或改动PR #2。无需再做样板/安装skill/自行研究内容。

## 1. 作者本轮唯一正文微调
P05 S213-005 样本流程的“排除76人”改为“未纳入76人”，并在相邻可读注释（或若框宽不容纳，在该页备注）补明“不符合纳入条件43人，拒绝参加33人”。原论文Fig.1显示400初始评估→324基线→235六个月→181十二个月，节点不变。其余正文保持原作者稿。P02四流程节点间添加三支短细原生箭头（节点间14pt空间内，避免穿过标签/强调线），仅视觉表达工作顺序。P12公式保留90 s/袋，若需要补单位，在现有备注明确(3600 s/h)/(40 袋/h)，不是设备实测。P07保留不画可选SD的现有方案。
来源复核：Jin https://link.springer.com/article/10.1186/s12889-025-21798-1 （Fig.1、Methods/Results）；Johansen https://www.core77.com/posts/69172/Design-Experience-That-Matters-Equipping-A-Local-Social-Enterprise-to-Communicate-Ideas-Using-Prototypes （第3–5节及88人、7医院）；MTTS https://www.mtts-asia.com/firefly-phototherapy/ （66×38×49.5cm及单键双光源）；郇晓龙等 https://nyjxxb.ijournals.cn/jcsam/article/pdf/20250734 （本轮实际复核PDF第2、3、8、9页：图1/2/15/16/17与表4/5确认）。原论文绿色照片及原图的绿色标识是证据，不改变颜色；本轮新增设计元素仍禁绿色。若用户要求连真实图中天然绿亦禁止，由作者决定替代方式，不由Codex擅自修改照片。
 
## 2. 固定素材和准备责任
用户下载有权使用的真实原始图、合法视频或链接；ChatGPT负责AI-A05-01图的设计（本轮生成工具不可用，尚未生成实际图，用户可按既定prompt准备；不声称已交付）。Codex只负责接收本地文件、核对编号/尺寸/内容、裁切原PDF的指定图件、放置与技术验收。不得自动找类似图替代，不得用AI伪造研究现场，不得下载绕过平台限制，不得提交第三方媒体至公开仓库。
统一路径 assets_local/sections-2-1-3_2-2-1/，原始文件单独 originals/，成品素材按下列ID命名；保留原文件，PNG/JPG原始分辨率，不进行AI超分或篡改研究图。真实图片11框，视频2框，AI1框，共14框。
|页/稳定ID|素材ID|指定原图/视频|框尺寸pt|来源与制作|
|---|---|---|---|---|
|P02 S213-002|IMG-A02-01|HSE Case5 p21上图 人工搬运|244×310|HSE_case5.pdf 初版第21页|
|P04 S213-004|IMG-A04-01|HSE Case5 p21下图 真空助力|93×112|同PDF|
|P04|VIDEO-A04-01|Schmalz 同类袋搬运|390×219.375|https://www.youtube.com/watch?v=ALxWkwx-1Rw 非HSE原企业现场|
|P05 S213-005|AI-A05-01|轨道车辆装配教学示意|310×232.5|原作者prompt，明确非研究现场|
|P08 S213-008|IMG-A08-01|Core77第5节试放前后对照|456×257|https://s3files.core77.com/blog/images/691097_81_69172_VuwYgfs2N.jpg|
|P14 S221-004|IMG-B04-01|Core77第3节模拟取放对照|400×155|https://s3files.core77.com/blog/images/691093_81_69172_sxcw9X8p3.jpg|
|P14|IMG-B04-02|Core77第4节控制面板对照|404×155|https://s3files.core77.com/blog/images/691092_81_69172_vtO3aiZj9.jpg|
|P16 S221-006|IMG-B06-01|MTTS整机图含编号|128×107.52|https://www.mtts-asia.com/wp-content/uploads/2014/11/firefly-750x630.jpg|
|P16|VIDEO-B06-01|MTTS官方产品演示|386×217.125|https://www.youtube.com/watch?v=BZ5fAOLPlTg|
|P17 S221-007|IMG-B07-01|茶机论文图1，带茶园尺寸|428×280|TEA_2025.pdf第2页/印刷375|
|P18 S221-008|IMG-B08-01|图2 仿形采收机结构|390×251|第3页/376|
|P19 S221-009|IMG-B09-01|图16 样品统计a/b/c|405×177|第8页/381|
|P20 S221-010|IMG-B10-01|图15a/b 田间作业及采收样本|390×132|第8页/381|
|P20|IMG-B10-02|图17 连接件阻挡鲜叶及放大区|390×106|第9页/382|

HSE官方入口 https://www.hse.gov.uk/PUBNS/books/hsg196.htm ；初版镜像 https://manuals.plus/m/5d6d7f9ea28ab47f6fdcaad3b8021b979f680b2cd322c2494e127c4d5a72e63b.pdf#page=21 这次访问失败，之前已核对第21页上下照片；若无法取得，标记MISSING，不伪造。Core77三张图直链本轮访问失败，但原网页图注与链接再次核实；从原网页第3、4、5节保存完整组合图，遵守授权。视频链接本轮直接打开失败；MTTS官网有官方演示入口，用户播放核对实际内容。未核实剪辑时间，不填虚假时间；无离线许可则授权封面+可点击官方链接，不声称内嵌播放。采茶机PDF本轮已成功读取4个相关页面截图，严格按图号裁取。茶机PDF可优先直接从官方期刊下载：https://nyjxxb.ijournals.cn/jcsam/article/pdf/20250734 。
 
## 3. 正式素材替换后的局部精修合同
保留本轮原稿及现有媒体框坐标；等比例fit contain，记录实际显示框（避免图片撑满后变形）。P02/P04的真实照片仅裁去页边与正文，不改变照片内容；P04视频与HSE次图须明确区分来源。P05 AI图保持白/浅灰背景、真实工业结构、图注非原研究现场。P08及P14组合对照完整保留，不单取最终产品；优先看得清前后差异，不能拉伸。P16产品小图保留编号，视频可全屏/打开链接；不新增医学操作说明。P17图1保留尺寸标注与原色；P18图2保留部件编号和必要图例（完整图例可备注或可点击原论文，不将整页PDF缩到难辨）；P19图16保留a/b/c及对应标签，P20图15两子图与图17局部放大完整显示；如果原图在既定框中阅读困难，先记录实际缩放和截图，由作者确定是否做局部重布局，不自行删图。
P06保留同一0–60%水平柱坐标；P07两个图各独立纵轴，原生可编辑；P09、P15轻矩阵实际投影复查；P20三项判据及实测均值不能混入照片图注。正式媒体进入后如出现留白不足/图注拥挤，仅微调间距，记录原/新坐标，正文保持。禁止使用主题绿强调通过状态。
 
## 4. 执行与交付
先做asset_ready.csv：asset_id、slide_id、原文件、相对路径、source_url、publisher、许可状态、原始像素/分辨率、实际裁切页码/框、SHA256、视频实际片段时间/播放方式、状态 READY/MISSING/PERMISSION_PENDING/LINK_ONLY、备注。缺项不耽误其他素材准备。可本地做授权素材非破坏性试放/单页预检；正式整合待关口A视觉确认或用户明确授权。所有正式素材和预览保留本地，不把用户原模板、第三方图/视频、含隐私内容公开提交。
在原Draft PR #3继续，创建独立 media-v3 输出目录，保留production-v2。接收批准后按本执行单替换素材、执行两处局部调整，渲染实际21页PPTX/PDF/PNG。QA包括172段作者引文的修订版对账、母版/字体/行距、14素材与来源、实际显示框、图表与原生表格、可编辑性、视频播放/全屏/超链接及离线可用性、无意覆盖/裁切、权限。若只有部分素材，真实记录 MEDIA_PREP_REQUIRED 或 MEDIA_PARTIAL，不能宣布完成。全部整合后进入 REVIEW_B_REQUIRED，提交exact SHA、本地PPTX/PDF/PNG、接触表、素材清单、QA、坐标调整和实际遗留项。等待用户与ChatGPT独立目视审核，不合并。
