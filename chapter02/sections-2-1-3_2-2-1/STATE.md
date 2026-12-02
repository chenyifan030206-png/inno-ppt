# 2.1.3 与 2.2.1 执行状态

**REVIEW_B_REQUIRED**。本地校内课堂版已构建并完成技术验收，等待用户及 ChatGPT 审阅。继续沿用 [Draft PR #3](https://github.com/chenyifan030206-png/inno-ppt/pull/3)。本轮基线为 857149e9fb67ae1028b81efdf8b27b4a12716ef5，执行 [作者最终素材处置决定](https://github.com/chenyifan030206-png/inno-ppt/pull/3#issuecomment-7348221108)。

- 21 页、稳定 ID、四个案例、正文及数据保持冻结。HSE 采用 2014 年二版第 19 页 Case 5。11 张图件和 2 段内嵌 MP4 按用户确认的校内范围登记为 CLASSROOM_ONLY。P05 为 1 组原生可编辑示意图。
- P04 点击封面，P16 在放映中按 Alt+P。两段本地放映均验证全屏及播放结束返回原页。P04 原片为静音，P16 实际检测到音频输出。原图及正文保留为静态讲解备份。
- media-v4 输出路径、检查证据、清单、引用和版式记录见 [V4 QA](qa_media_v4.md)。production-v2、media-v3、Draft PR #2 保留。校内版二进制及全部素材均仅在本地。

## 重建与验收

在仓库根目录运行，使用已审本地 V3 输入和已准备的素材。所需环境为 Python、python-pptx、pypdf、Pillow、imageio-ffmpeg、Poppler、pywin32 和桌面 PowerPoint 16.0。实际播放脚本另需 pycaw 与可交互的 Windows 放映环境。

~~~powershell
$env:PYTHONUTF8 = '1'
$assets = 'assets_local/sections-2-1-3_2-2-1'
$output = 'output_local/sections-2-1-3_2-2-1'
python chapter02/sections-2-1-3_2-2-1/build/build_media_v4.py --baseline "$output/media-v3/sections-2-1-3_2-2-1.pptx" --out "$output/media-v4" --permissions "$assets/classroom-use-v4.csv"
$env:PYTHONPATH = (Resolve-Path "$assets/preflight/qa_runtime").Path
python chapter02/sections-2-1-3_2-2-1/build/test_media_playback_v4.py --out "$output/media-v4"
~~~

本地权限记录列为 asset_id,status,use_basis,rightsholder_license。CLASSROOM_ONLY 的使用依据为用户确认的校内课堂范围。READY 要求明示权利方许可；独立的公开发行字段维持未授权。
