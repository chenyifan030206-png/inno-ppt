# 2.1.3 与 2.2.1 执行状态

**MEDIA_PARTIAL**。延续 [Draft PR #3](https://github.com/chenyifan030206-png/inno-ppt/pull/3)。V2 审核基线为 625686c896bca8db0c326ddb4498d5fe0abe2faa。本轮依据为 ac91b3aacc7b7a747380e16d68799db714d95285 版 [MEDIA_EXECUTION_V3.md](MEDIA_EXECUTION_V3.md)。V2 框架、原 24 页课件和 Draft PR #2 保留。

- V3 仍为 21 页（9+12）及四个原案例。P02 补 3 个原生箭头，P05 微调未纳入样本的用词并补备注。
- 用户批准整合已确认许可的素材。两处视频已配置官方链接。9 个已具备指定图件的框等待使用许可，2 个 HSE 初版图框等待原件或作者批准改用二版及复用许可，1 个 AI 示意图框等待原件。
- 本地输出为 output_local/sections-2-1-3_2-2-1/media-v3/，保留独立的 production-v2/。本地素材位置为 assets_local/sections-2-1-3_2-2-1/。公开 PR 提交代码、文本清单和 [QA](qa_media_v3.md)。
- 尚未进入 REVIEW_B_REQUIRED。继续时先读 [素材状态](asset_ready.csv)，补缺件和许可，再逐项试放并执行真实播放及版式验收。PR 保持 Draft。

## 重建当前审阅版

在仓库根目录运行。依赖本地 Python、python-pptx、Pillow、imageio-ffmpeg、pywin32、Poppler 和 PowerPoint 16.0。production-v2 基线可按 [V2 QA](qa_production.md) 的输入和原构建脚本单独重建。V3 从已验证的本地 V2 PPTX 副本制作。

~~~powershell
$env:PYTHONUTF8 = '1'
python chapter02/sections-2-1-3_2-2-1/build/prepare_media_v3.py --resource '../resource'
python chapter02/sections-2-1-3_2-2-1/build/build_media_v3.py --baseline output_local/sections-2-1-3_2-2-1/production-v2/sections-2-1-3_2-2-1.pptx --out output_local/sections-2-1-3_2-2-1/media-v3
~~~

如需核验新的授权，准备本地 CSV，列为 asset_id,permission，并写明授权依据。HSE 版次更换须同时处理来源引用。内嵌视频还需在 PowerPoint 验收播放、全屏和离线行为。
