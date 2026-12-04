# V3 开源技能审计

2026-12-01。五仓克隆到本地忽略目录 output_local/skill_review。核对 remote、HEAD、许可证和 Git 链接/子模块索引。审查了以下与任务有关的指令入口、版式规范、代码入口和依赖，未对大型仓库每一行做安全认证。

| 仓库 / 固定提交 | 许可证与入口 | 审查发现 | 结果与本轮采用 |
|---|---|---|---|
| [hugohe3/ppt-master](https://github.com/hugohe3/ppt-master/tree/5860bbe22076339160a73f200a0ea02b382fe6ef) | MIT，skills/ppt-master/SKILL.md，workflows/edit-native-pptx.md，requirements.txt | 核对归因守卫、原生导出入口与依赖。含可选网络取材、图像 API、旁白、Flask 与单独许可的 PyMuPDF。技能必经工作流与本项目的原生模板保留构建重复 | 完整本地只读克隆。采用局部文字强调、数据与证据邻接、可编辑形状原则。未执行脚本或安装依赖 |
| [zarazhangrui/frontend-slides](https://github.com/zarazhangrui/frontend-slides/tree/9906a34d640d2111f724544cbc50f7f130569ae1) | MIT，SKILL.md、STYLE_PRESETS.md、plugins/frontend-slides/skills/frontend-slides | 检查 extract-pptx.py、导出与部署入口、deck-stage.js。提取器只读输入并按固定文件名写指定目录，导出可拉取 Playwright 浏览器，部署可上传整个目录。后两项为可选 | 完整技能子目录和 MIT 许可证复制到本地 .agents/skills/frontend-slides/，通过 Git 本地排除。仅用一页自建合成 PPTX 执行提取，JSON 标题与页数核验通过。借鉴同页先试多个构图；PPTX 仍由本项目原生构建 |
| [op7418/guizang-ppt-skill](https://github.com/op7418/guizang-ppt-skill/tree/93d21bf4a73a851907a6eb00acbf30618236667a) | AGPL-3.0，SKILL.md、references/layouts-swiss.md、swiss-layout-lock.md、checklist.md | 检查 Node 验证器、模板外链及更新入口。模板可调用外部 CDN，有 WebGL 运行时代码，Swiss 版式有固定风格锁 | 只读研读。采用对齐线与空白检查。第三方代码、字体和主题留在克隆目录 |
| [openai/skills](https://github.com/openai/skills/tree/49f948faa9258a0c61caceaf225e179651397431) | 按技能授权。该提交的 skills/.system/skill-installer 为 Apache-2.0 | 跟踪目录未发现 slides 或 presentation 技能入口。阅读系统 installer、归档提取、Git 回退与目标路径处理。实际演示文稿技能来自桌面应用已配置的 presentations 包 | 系统技能已有，未重复安装。按当前 Codex CLI 0.171.0-alpha.13.2 的仓库级 .agents/skills 位置登记本地技能。未在新会话中验证自动加载 |
| [siril9/presentation-skill](https://github.com/siril9/presentation-skill/tree/efd899c5ddf866af2ce0001c4c9340af775d4d55) | MIT，SKILL.md、DESIGN.md、package.json、锁文件 | 查看 runtime_doctor、原生 PptxGenJS、QA 和图像脚本入口。运行时需 Node/pptxgenjs、jszip 等，另有图像及外部取材路径 | 只读。采用由页面功能决定构图、实际渲染后复查、源稿与产物分开。未装包或执行脚本 |

安装仅在本地项目级目录落盘。第三方文件未进入 PR，未部署或发起课件上传。
