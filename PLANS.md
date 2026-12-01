# PLANS.md — 长期执行计划（活文档）

当前目标：完成《产品创新设计与实践》2.2 需求转译与优先级判断，再复用工作流开展其他章节。以阶段交付、双审、SHA 固定和停止条件管理长任务。不能把本计划理解为一轮自动完成全部阶段的授权。

参考 OpenAI 官方工作法：
- https://developers.openai.com/cookbook/articles/codex_exec_plans
- https://developers.openai.com/cookbook/examples/codex/iterating-development-workflows-with-codex
- https://developers.openai.com/blog/run-long-horizon-tasks-with-codex

## 阶段与验收关口
|阶段|执行责任|交付|验收/停止|
|---|---|---|---|
|S0 初始化|ChatGPT|AGENTS、PLANS、BRIEF|初始化完成；用户启动 S1/S2|
|S1 教学逻辑|Codex 初稿、ChatGPT 与用户审核|logic_chain.md、storyboard.md、sources.md、slide_map.csv|先完成逻辑链，再制作框架；S1 的逻辑尚属草案，S2 仅低保真试排；关口 A 一起审核|
|S2 低保真框架|Codex|可编辑 skeleton.pptx（本地）、逐页预览（获准公开才上传）、layout_manifest.csv、生成脚本、qa_skeleton.md、STATE.md|仅关键文字、占位框、简单矢量图；不做素材生产、正文扩写或最终美化；到 REVIEW_A_REQUIRED 即停止|
|A 逻辑与版式双审|ChatGPT、用户|逐页审核意见、修订对照、冻结版 slide_id 与 SHA|需 ChatGPT 审核通过且用户明确批准；否则同一 PR 小步修改并重审|
|S3 内容深化与素材任务|ChatGPT（内容/证据）、Codex（布局可行性）|content_final.md、asset_requests.csv、sources.md|根据已冻结布局逐页扩写；标明真实照片、AI 插图、矢量图、视频及其必要性；素材清单先审核|
|S4 素材准备|ChatGPT 选来源/生成 AI 示意，用户下载真实图/视频|本地素材、manifest、授权状态与替代项|按 asset_id 验收，未齐的标 BLOCKED_ASSETS；不能自动伪造素材|
|S5 整合与精修|Codex|可编辑完整 PPTX、预览 PDF/PNG、构建脚本、qa_final.md|只替换指定占位，必要改动记变更；逐页视觉、格式、引用和媒体测试；到 REVIEW_B_REQUIRED 停止|
|B 完整课件双审|ChatGPT、用户|内容/图像准确性/布局/播放问题清单及复核记录|通过且用户最终批准；不自行合并|
|S6 交付与复用|Codex，经用户授权|正式文件、版本清单、经验和规则增量|明确授权才 merge/tag；其他章节另开任务|

## 执行细节
- 每轮启动前读取 AGENTS、PLANS、BRIEF、STATE 和最新审查意见；确定 exact base SHA。工作分支建议 codex/section-2-2-skeleton（首轮）；后续按阶段建分支或在未合并 PR 继续小步修订。首轮 PR 为 Draft，不合并、不自动推进。
- 文本工件是审阅事实来源。每页唯一稳定 ID（S22-001 等），页面重排不复用 ID，新增 ID 并维护映射。每页记录教学问题、承上启下、关键上屏文字、案例/证据、布局、素材占位类型/坐标/比例。先做内容覆盖检查，再做骨架。
- 不依赖对话记忆；在 chapter02/section-2-2/STATE.md 持续记录阶段、已完成、待完成、阻塞、决定及原因、输入 SHA256（如可得）、exact head SHA（使用 PR head；避免在文件中写入自身提交 SHA 循环）、下次入口、构建命令/环境、输出位置、测试实际结果。
- 缺输入时报告 BLOCKED_INPUT；缺素材时 BLOCKED_ASSETS；首轮没有模板时仍完成逻辑、逐页结构和布局规格，不生成冒牌模板。能做的工作继续，但如有阻塞不能宣称已通过验收。
- 每个验收提交提供：PR URL、exact head SHA、改动摘要、输出位置、逐页缩略图/预览（本地或合法可公开）、已跑测试、问题和后续需要用户做什么。
- 审核意见格式：阶段/slide_id/严重程度（阻断或建议）/现象/原因/修改方案/复核结果。修复必须保留已批准内容，避免无关全局重排。用户最终决定；ChatGPT 由用户在聊天中提供 PR 链接/预览后实际读取和审查，不能宣称自动持续监听。
- 关口批准记录：reviewed_head_sha、reviewer、日期、决定 PASS/REVISE、意见链接；用户明确批准与 ChatGPT 审核均有记录，才能开始下一阶段。批准后的实质修改重新审核。无需机械追求页数或复杂动画。
- 本仓库公开，默认不提交原版模板、旧课件、第三方图片/视频、未经批准的渲染输出；本地资源与清单分离；不上传密钥、隐私及未经许可的素材。若需完整私有协作，由用户先改私有或明确授予发布许可。

## 进度（初始化）
- [x] S0：建立长期协作规范与阶段定义。
- [ ] S1：2.2 逻辑链与逐页教学故事板。
- [ ] S2：2.2 低保真框架。
- [ ] A：ChatGPT 与用户审核。
- [ ] S3/S4：内容深化、AI/真实素材准备。
- [ ] S5/B/S6：整合、双审、授权交付。

## 建议目录
AGENTS.md / PLANS.md
chapter02/section-2-2/BRIEF.md（初始任务）
chapter02/section-2-2/STATE.md（执行者维护）
chapter02/section-2-2/logic_chain.md / storyboard.md / slide_map.csv / layout_manifest.csv
chapter02/section-2-2/sources.md / asset_requests.csv / reviews/
chapter02/section-2-2/build/（可复用脚本）
chapter02/section-2-2/qa_skeleton.md / qa_final.md
input/、assets_local/、output_local/（本地，默认不提交）
