# 2.1.3 与 2.2.1 执行状态

**REVIEW_B_REQUIRED**。按作者稿 def6bf6d804b1693651d50b8e53bbeb0fc619cec 完成 21 页作者修订，保留既有 14 个素材 ID 和全部媒体，P13 增加 1 个 Firefly 产品图复用实例。继续原 [Draft PR #3](https://github.com/chenyifan030206-png/inno-ppt/pull/3)。本地历史 media-v4 工作及媒体权限记录见 [V4 QA](qa_media_v4.md)。本轮最终结果及限制见 [作者修订 QA](qa_teaching_rewrite_v4.md)。

本地交付在 output_local/sections-2-1-3_2-2-1/language-v4/。production-v2、media-v3 和 media-v4 保留。等待用户与 ChatGPT 审阅实际 PDF。

## 重建

需要原模板、media-v4 基线、已安装的 HarmonyOS Sans SC Black、微软雅黑、PowerPoint 16.0、Python、python-pptx、pywin32、Pillow 和 Poppler。在仓库根目录运行：

~~~powershell
$env:PYTHONUTF8 = '1'
$output = 'output_local/sections-2-1-3_2-2-1'
python chapter02/sections-2-1-3_2-2-1/build/build_teaching_rewrite.py --base "$output/media-v4/sections-2-1-3_2-2-1.pptx" --template '../模板2(1).pptx' --out "$output/language-v4"
~~~
