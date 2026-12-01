# 2.2 执行状态

状态 **REVIEW_A_REQUIRED**，关口 A 待审。仅执行 S1/S2。当前工作分支为 `codex/section-2-2-skeleton`，基线 `7d75b8b90068821e4b2bfe71378cfabdf4c78083`。审核以 Draft PR 当前 head 的完整 SHA 为准。

## 输入与版本

|本地输入|读入结果|SHA-256|
|---|---|---|
|产品创新实践与设计ppt大纲-新(1).pdf|5 页。确认 2.1、2.2、3.1、3.2 的边界|BE348C45E2FA74ACE8BB14F0E4F3F53A78AE91B7053F691132EA0A51054D31C2|
|模板2(1).pptx|3 页。渲染全部页面，复用第 3 页|F013ACAF917132323C4EE832974DA095385FC681A7B96CED2F9582B75D238A10|
|第二章  创新思维.pdf|89 页。提取文本，重点核对和渲染第 6、10、54–59 页|46FA42A8C0CB9C03A791D2C3955173C85BC09300999ED0EEA62B9187B65833A4|

三份输入位于本次克隆目录的上一级。首次执行前无 STATE 或相关 PR 审核意见。任务入口为 [Issue #1](https://github.com/chenyifan030206-png/inno-ppt/issues/1)。

## 已完成

- S1 建立教学逻辑、22 页稳定 ID、故事板、页映射和来源记录。S22-020 在 S22-019 前展示。
- S2 使用模板2第 3 页构建可编辑骨架，产出布局清单及 PowerPoint 渲染。五个占位留待后续审批。
- 骨架、PDF、PNG 及接触表位于仓库内部忽略目录 `output_local/section-2-2/`。本目录仅提交文本与代码。

## 重建与检查

在仓库根目录执行。环境为 Windows、Python 3.13、python-pptx 1.0.2、lxml 5.3、Pillow 12、pywin32、PowerPoint 16.0、Poppler。模板位于其他位置时替换路径。

```powershell
$env:PYTHONUTF8 = '1'
python chapter02/section-2-2/build/build_skeleton.py --template '../模板2(1).pptx' --out output_local/section-2-2 --manifest chapter02/section-2-2/layout_manifest.csv
python chapter02/section-2-2/build/verify_skeleton.py --template '../模板2(1).pptx' --out output_local/section-2-2 --manifest chapter02/section-2-2/layout_manifest.csv
```

## 关口 A

请 ChatGPT 查看故事板和本地 PDF/PNG，逐页核查教学逻辑、措辞和视觉层次。请用户确认 22 页节奏、两案例、装夹假设、层级示例以及视觉方向。两项审核须记录日期、审核者、意见、PASS/REVISE 与同一 exact head SHA，再决定是否推进。未完成双审前暂停。
