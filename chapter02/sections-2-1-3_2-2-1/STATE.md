# 2.1.3 与 2.2.1 执行状态

**REVIEW_A_REQUIRED**。本轮制作依据为 6c90fa292434d9f62b5ccef13491a6986488fc2e 版 [PRODUCTION_SCRIPT_V2.md](PRODUCTION_SCRIPT_V2.md)。制作分支 codex/chapter02-case-evidence-requirements 从该 main 提交建立。上一份 24 页课件及其 Draft PR #2 仍在原处。

- 2.1.3 九页，2.2.1 十二页。保留作者物理页序和稳定 ID，S221-012 位于 P13。
- 本地交付 output_local/sections-2-1-3_2-2-1/production-v2/，包括可编辑 PPTX、审阅 PDF、逐页 PNG 与缩略总览。
- 本轮只制作框架，14 个媒体框都保留占位。公开分支提交代码、清单及 QA。实际审阅请绑定新 Draft PR 的 exact head。
- 未登记 BLOCKED_CONTENT。等待 ChatGPT 和用户双审，媒体准备或整合按后续授权进行。

## 重建

在仓库根目录运行。输入为上一级目录的真实模板2，SHA-256 F013ACAF917132323C4EE832974DA095385FC681A7B96CED2F9582B75D238A10。环境为 Python 3.13、python-pptx、Pillow、lxml、pywin32、PowerPoint 16.0 与 Poppler。读取既有项目技能，复用上一轮原生模板复制、主题处理、PowerPoint 渲染及实际表框核验逻辑。新分支只保留本轮所需的公共技术代码，构建不依赖旧分支检出。

~~~powershell
$env:PYTHONUTF8 = '1'
python chapter02/sections-2-1-3_2-2-1/build/build_production.py --template '../模板2(1).pptx' --out output_local/sections-2-1-3_2-2-1/production-v2
python chapter02/sections-2-1-3_2-2-1/build/verify_production.py --template '../模板2(1).pptx' --out output_local/sections-2-1-3_2-2-1/production-v2
~~~
