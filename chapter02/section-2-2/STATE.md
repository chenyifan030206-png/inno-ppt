# 2.2 执行状态

状态 **REVIEW_A_REQUIRED**，24 页完整框架待内容与版式双审。本轮授权范围为样板必修项、24 页全量重排与本地渲染验收。当前工作分支为 `codex/section-2-2-skeleton`，当前 main 基线 `ac07d7435e82ec2242539c4e6a35614eae107b25`。审核以 Draft PR 当前 head 的完整 SHA 为准。

## 输入与版本

|本地输入|读入结果|SHA-256|
|---|---|---|
|产品创新实践与设计ppt大纲-新(1).pdf|5 页。确认 2.1、2.2、3.1、3.2 的边界|BE348C45E2FA74ACE8BB14F0E4F3F53A78AE91B7053F691132EA0A51054D31C2|
|模板2(1).pptx|3 页。渲染全部页面，复用第 3 页|F013ACAF917132323C4EE832974DA095385FC681A7B96CED2F9582B75D238A10|
|第二章  创新思维.pdf|89 页。提取文本，重点核对和渲染第 6、10、54–59 页|46FA42A8C0CB9C03A791D2C3955173C85BC09300999ED0EEA62B9187B65833A4|

三份输入位于本次克隆目录的上一级。首次执行前无 STATE 或相关 PR 审核意见。任务入口为 [Issue #1](https://github.com/chenyifan030206-png/inno-ppt/issues/1)。

## V2 已完成工作

- 原 REVIEW_A 结论为 REVISE，依据主分支《CONTENT_REVIEW_V2.md》《ASSETS_V2.md》与《MEDIA_PROMPTS_V3.md》继续在 PR #2 的原工作分支修订。
- 22 个旧 ID 保留。S22-023 插在 S22-011 后，总计 23 页。S22-020 继续位于 S22-019 前。
- 全部逐页正文上屏。表格、计时边界、功能树、坐标点、循环阵列与条件分支采用原生对象。R01–R08 的分级、验收、方法和来源汇总于正文和来源文件。
- 采用 V3 两个主选视频 ID。P16 选真实接口图，保留可选 AI 图的替代方案。P09 用原生功能树。官方媒体仍为占位。
- 新成果位于忽略目录 output_local/section-2-2/v2/，原首轮预览仍在其上级。新 PPTX、PDF、逐页 PNG 和接触表均为本地审阅用。
## 重建与检查

在仓库根目录执行。环境为 Windows、Python 3.13、python-pptx 1.0.2、lxml 5.3、Pillow 12、pywin32、PowerPoint 16.0、Poppler。模板位于其他位置时替换路径。

```powershell
$env:PYTHONUTF8 = '1'
python chapter02/section-2-2/build/build_skeleton.py --template '../模板2(1).pptx' --out output_local/section-2-2/v2 --manifest chapter02/section-2-2/layout_manifest.csv
python chapter02/section-2-2/build/verify_skeleton.py --template '../模板2(1).pptx' --out output_local/section-2-2/v2 --manifest chapter02/section-2-2/layout_manifest.csv
```

## V2 关口 A（历史）

请 ChatGPT 查看故事板和本地 PDF/PNG，逐页核查教学逻辑、措辞和视觉层次。请用户确认 23 页节奏、两案例、装夹假设、层级示例以及视觉方向。两项审核须记录日期、审核者、意见、PASS/REVISE 与同一 exact head SHA，再决定是否推进。未完成双审前暂停。

## V3 样板复审（历史）

- 主分支任务书提交 `ac07d7435e82ec2242539c4e6a35614eae107b25` 已并入 PR #2 的工作分支。V2 设计审阅基线为 `1713b51c8b86df5990e474612edcb1f797a234aa`。
- 查阅 5 个开源仓库，登记固定提交、许可、执行边界和安装结果。原先进制造最终版实际打开并渲染 9 张代表页。项目技能在 `.agents/skills/inno-teaching-slides/`。
- 仅重构 P04、P07、P12、P13、P18、P20，每页两个候选。样板共 13 页，包含 P20 B 的候选补页 S22-024。V2 的 23 页和交付文件保留在原位。本地样板、PDF、逐页 PNG、六张 V2/V3 对比图及参考页接触表在 `output_local/section-2-2/v3/`。
- 本轮实际核对 338 条布局记录、252 处文字边界和 8 个占位框。参考实测、A/B 技术与视觉结果见 `reference_style_audit.md`、`design_samples_v3.md` 和 `qa_design_samples_v3.md`。
- 进入 **DESIGN_SAMPLE_REVIEW_REQUIRED**。由 ChatGPT 与用户基于当前 Draft PR exact head 审核构图选择及是否批准 S22-024。本轮停止在样板，审核前不开始 23/24 页全量排版或正式素材整合。

在仓库根目录重建 V3。V2 PNG 作为只读基线，无需覆盖或重新导出。

```powershell
$env:PYTHONUTF8 = '1'
python chapter02/section-2-2/build/build_design_samples.py --template '../模板2(1).pptx' --baseline-png output_local/section-2-2/v2/png --out output_local/section-2-2/v3 --manifest chapter02/section-2-2/layout_manifest_v3.csv
python chapter02/section-2-2/build/verify_design_samples.py --out output_local/section-2-2/v3 --manifest chapter02/section-2-2/layout_manifest_v3.csv
```

## 24 页框架复审

- 以 1f09452186cce321ab39e80ea3cf366477c0794e 为本轮基线，完整读取 [ChatGPT 审核](https://github.com/chenyifan030206-png/inno-ppt/pull/2#issuecomment-7314247133)。用户明确采用 P04 A、P07 B、P12 A、P13 A、P18 A、P20 B，并批准分页。此前是样板方向意见，本次整套仍待双审。
- 物理 P20 为 S22-020 必须项，P21 为新增稳定 ID S22-024 改善项。其他稳定 ID 保留，原 P21–23 顺延一位。复用 inno-teaching-slides 与先进制造技术最终版实测资料。
- 本地新输出放在 output_local/section-2-2/review-24/。V2 与 V3 样板仍在原位置。仓库中的 slide_map.csv、layout_manifest.csv 和 storyboard.md 指向本版，历史版本由对应 Git 提交检索。
- P13 从数据坐标计算距离后等尺度映射。P18 的四个路径结果有单元测试。PowerPoint 实际表格坐标一并复验，细节见 qa_review_24.md。11 个媒体仍为占位。
- 审核以本 Draft PR 当前 exact head 为准。请核对内容、真实预览及放映可读性，正式媒体整合须经双审和用户明确批准。

在仓库根目录执行。

~~~powershell
$env:PYTHONUTF8 = '1'
python -m unittest discover -s chapter02/section-2-2/build -p test_engineering.py -v
python chapter02/section-2-2/build/build_review_deck.py --template '../模板2(1).pptx' --out output_local/section-2-2/review-24 --manifest chapter02/section-2-2/layout_manifest.csv --write-planning
python chapter02/section-2-2/build/verify_review_deck.py --template '../模板2(1).pptx' --out output_local/section-2-2/review-24 --manifest chapter02/section-2-2/layout_manifest.csv
~~~
