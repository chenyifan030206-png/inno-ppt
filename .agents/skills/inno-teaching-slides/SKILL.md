---
name: inno-teaching-slides
description: 为本仓库《产品创新设计与实践》课程制作、重排或审核可编辑 PowerPoint。适用于模板2上包含完整教材正文、媒体占位和工程图表的页面，以及设计样板的发布前检查。
---

用户指令优先，其次是 AGENTS.md、PLANS.md、当前模板、已确认课程参考和开源建议。先读本节任务、STATE 与当前审核 SHA。只编辑授权页。保留已审核版本及样板。样板关口停在 DESIGN_SAMPLE_REVIEW_REQUIRED。获准全套重排后，提交真实渲染并停在 REVIEW_A_REQUIRED。

- 由当前稳定 slide_id 读取完整正文和来源。移动段落或按完整句拆块，保留论证及判据。对照已审工件复核。
- 从真实模板2第 3 页复制，保留母版和固定标识。应用 [内容区设计](references/design_system.md)。
- 按内容选 [教学版式](references/layout_patterns.md)。主要信息是证据、比较、方法路径或验收标准，逐页安排读序。
- 用现有 python-pptx 和本地 PowerPoint 实现可编辑图文。保持媒体 ID、比例和授权状态。按 [视觉验收](references/visual_qa.md) 留存记录。
