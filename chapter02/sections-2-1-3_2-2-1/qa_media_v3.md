# V3 素材与 PowerPoint 验收

状态 **MEDIA_PARTIAL**。审核基线为 625686c896bca8db0c326ddb4498d5fe0abe2faa。按 [MEDIA_EXECUTION_V3.md](MEDIA_EXECUTION_V3.md) 执行。用户已授权整合获得确认许可的素材。其后指定了本地素材目录，未逐项确认使用或离线嵌入许可。发布 2 个官方链接，已完成 7 项 PDF 原图裁切或候选裁切。实体媒体均保留在本地。

## 14 项清点

|项目|数量|实物和处理结果|
|---|---:|---|
|READY|0|尚无可按指定来源和许可正式嵌入的媒体|
|LINK_ONLY|2|Schmalz 和 MTTS 官方在线视频。两段本地 MP4 位于 resource 的上一级目录|
|PERMISSION_PENDING|9|resource 中 3 张 Core77 完整对照、1 张 MTTS 编号整机图、采茶机论文的 5 张裁图|
|MISSING|3|HSE 指定初版 2 框和 AI-A05-01。其中 2 个 HSE 二版候选已裁切|

- 指定的 HSE 初版第 21 页未找到。本地 HSG196 为 2014 二版，二版第 21 页是 Case 7，Case 5 在第 19 页。分别裁切第 19 页人工搬运、真空助力照片供复核。二版报告标注 Crown copyright，HSE 的开放许可排除第三方照片。须确认照片可复用，并由作者同意改用二版及相应更正引用，或提供指定初版与授权。
- 三张命名不明的轨道车辆图经目视为实景照片。AI-A05-01 要求的轨道车辆装配 AI 教学示意图尚未找到。
- 原始素材的分辨率、文件及派生件 SHA-256、PDF 页码及左上原点裁框见 [asset_ready.csv](asset_ready.csv)。原件复制至本地 originals/。Core77 三张均为 880×352，保持配对。MTTS 为 750×630，保留四个编号。
- 采茶机论文裁切 PDF 第 2、3、8、9 页的图 1、2、15、16、17。已在本地逐图检查图 1 的三种尺寸、图 2 的 1–14 号标线、图 15 的 a/b、图 16 的 a/b/c 及图 17 的局部放大。图 2 完整编号图例可按源注查原论文印刷第 376 页。Poppler 按原图嵌入分辨率渲染 PDF 区域，保持颜色。没有做 AI 超分。
- 采茶机论文印刷第 376 页正文第（5）条将漏采率写为 ≤2.0%、漏集率写为 ≤1.5%，与印刷第 382 页表5一致。P19/P20 仍以作者稿和表5为准。P20 原生表格的三项要求与 85.66%、1.17%、0.79% 均值均和表5一致，五组明细留在原备注。

HSE 许可参考 [HSE copyright](https://www.hse.gov.uk/help/copyright.htm)。媒体定位以执行单及指定链接为准。

## PowerPoint 16.0

- 实际导出 21 页可编辑 PPTX、21 页 PDF、21 张 1440×810 PNG 和总览。P02、P04、P05、P16 看整页渲染。其余 17 页与 V2 对应 PNG 像素完全一致。21 页标题、顺序及稳定 ID 一致。
- 172 段引文对照已核验的 V2。比较了原版与新版的对象 XML。冻结正文、图注、出处、图表和数据保持一致。唯一正文变化是 P05 的“未纳入76人”。相邻 97 pt 标签框用于完整显示该行，原因明细按执行单写入原页备注，四个样本数不变。
- P02 增加 3 支 10×6 pt 的原生箭头，均落在 14 pt 间隙。P04、P16 增加联网播放指示文字与点击动作，各框坐标原样保留。原始、更新和实际显示坐标分别见 [media_adjustments.csv](media_adjustments.csv)、[media_layout_manifest.csv](media_layout_manifest.csv) 和 [media_display.csv](media_display.csv)。
- 494 个版式对象，14 个指定素材框，291 处 PowerPoint 文字边界，3 张原生表格实际外框。母版、模板样式及基线正文的微软雅黑、东亚字体、两端对齐和 1.5 倍行距保持一致。未发现文本溢出、非预期重叠或越界。设计未新增绿色。
- PowerPoint COM 打开 V3 并读回两处放映点击地址，PDF 两处 URI 注释均一致。官方 YouTube oEmbed 对两地址均返回 HTTP 200，标题和发布者与本地文件元数据一致。本地两段 H.264/AAC 文件全长解码无错，分别为 1280×720／1:58.68 和 1920×1080／5:16.33。未指定播放起止片段。在线播放器画面、声音、全屏及实际课堂网络未实测。当前演示链接依赖联网，离线嵌入及离线播放待视频许可后验收。
- 未进行待授权图件的正式试放，投影下的实图清晰度及图文对应留待后续验收。production-v2 原始 PPTX SHA-256 为 579b6a848385ed2b440cef708fb3fefd96715a601ed2690eedf81f0188bdea26；本轮结束再次核对一致。

## 本地路径

在仓库根目录下：

- output_local/sections-2-1-3_2-2-1/media-v3/sections-2-1-3_2-2-1.pptx
- output_local/sections-2-1-3_2-2-1/media-v3/sections-2-1-3_2-2-1.pdf
- output_local/sections-2-1-3_2-2-1/media-v3/png/
- output_local/sections-2-1-3_2-2-1/media-v3/contact_sheet.png
- assets_local/sections-2-1-3_2-2-1/asset_ready.csv
- assets_local/sections-2-1-3_2-2-1/preflight/figures_checked.png

内部技术自检。全套媒体准备、整合和实测通过后才进入 REVIEW_B_REQUIRED。
