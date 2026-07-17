# PROJECT_SPEC_LOCK

本文件是当前 dev 分支的功能式样冻结标准。以后所有 Codex 改修必须先读本文件，再读 `AGENT.md`、`CHANGELOG.md` 和相关测试。

## 验收标准

### 1. 线上图片入口
- 输入允许普通图片链接、Rakuten 商品页、Instagram `/p/`、Instagram `/reel/`、以及混合多链接。
- Instagram `/p/` 必须先归一化为无 query 主帖 URL，例如 `/p/DaPwMwNkxFk/`；`img_index` 只能作为展开提示，不得限制只取该 index。
- Instagram carousel/sidecar 必须展开全部媒体，图片和视频都要入库、显示和处理；入口名为“线上图片”也不得过滤 video。
- 图片候选优先取 `display_resources` 最大尺寸，不得优先 thumbnail。
- 单项下载或处理失败不得阻断同组其他项。
- 去重只去真正重复：优先 `media_id`，其次规范化 URL，再用下载内容 hash；不得误删不同 index 的媒体。
- 图片处理必须保持原比例或完整入框，不得拉伸变形。

### 2. 水印
- 线上图片水印必须固定位置，不随机。
- 当前固定位置：使用 `draw_fixed_selfie_watermark()`；文字旋转 `25` 度，绘制两处：
  - 左上：`x = 图片宽 * 0.12`，`y = 图片高 * 0.18`
  - 右下：`x = 图片宽 - 水印宽 - 图片宽 * 0.12`，`y = 图片高 - 水印高 - 图片高 * 0.18`
  - 两处都受 `IMAGE_WATERMARK_EXTRA_SAFE_MARGIN` 保护。
- 露营/户外分类默认不加水印，只输出原素材和无水印处理版。
- 线上视频水印使用 ffmpeg `drawtext`，按视频比例安全边距定位，不能和图片水印规则混淆。
- 自拍图使用固定倾斜水印和自拍图尺寸规则；改自拍视频/自拍图不得影响线上图片规则。

### 3. 多文件命名与展示
- 同一链接展开多个媒体时，任务名/历史展示名必须使用 `商品名_编号_总数`。
- 编号从 `01` 开始；示例：`三丽鸥娃娃_02_04`。
- 总数按本次成功展开并入库的媒体数；图片和视频混合时使用同一组总数。
- 单文件保持现有商品名，不强制追加组编号。
- 文件名、任务名、历史展示名必须尽量一致；底层成品文件仍可保留现有日期、时间、水印后缀和比例后缀。

### 4. 文案 copy_text
- `copy_text` 不能固定同一套模板。
- 有 AI Key 时优先 AI 生成小红书文案。
- 无 AI Key 时使用本地随机模板，并按商品、露营/户外、三丽鸥/可爱小物等类别分组。
- 同一任务重新生成允许变化，不能连续固定完全相同。
- 复制按钮必须复制完整标题、正文和话题。

### 5. DB-only
- Excel 已停用。运行流程不得读取、写入、创建、检查、备份或恢复 `.xlsx`。
- 运行模块不得 import `openpyxl` 参与流程。
- 网页新增任务、队列处理、历史、搜索、OCR、音频文字、图片、视频全部走 SQLite。
- 旧 Excel 函数如仍被引用，必须 no-op 并记录 `Excel module disabled (DB only mode)`。

### 6. Instagram
- 优先使用 dev 目录 `ig_cookies.txt` 或 `IG_COOKIE_FILE` 指向的 cookie 文件。
- cookie 文件存在时，yt-dlp 必须使用 `--cookies <file>`，不得再尝试浏览器 cookie。
- 无 cookie 或 cookie 不可用时，页面只显示短提示：请把导出的 Instagram cookies 放到 dev 目录 `ig_cookies.txt`，或关闭 Chrome/Edge 后重试，或更新 yt-dlp。
- yt-dlp 原始错误只写后台日志，不得整段塞进页面。
- reel 下载成功后必须把本地视频路径写入 DB 输出，供音频识别查找。

### 7. 音频文字
- 视频成功后可抽取音频并进行 ASR。
- ASR 支持 `ja`、`en`、`ko`、`auto`；原文保存到 `audio_text_original`。
- 中文翻译保存简体中文到 `audio_text_zh`。
- 音乐、歌词、纯音乐、无有效人声不得乱保存正文，必须标记 `music_only` 或 `no_speech`。
- 历史页必须支持预览、复制、下载原文/中文/对照 TXT、以及仅基于原文重新翻译。

### 8. 启动与端口
- dev 服务使用 `8013`。
- 正式服务使用 `8000`，普通 dev 改修不得触碰正式 `8000`。
- `restart_web_dev_8013_py314.bat` 只能重启 `0.0.0.0:8013`，不得杀 `8000`。
- restart 脚本必须设置 `chcp 65001` 和 `PYTHONIOENCODING=utf-8`，启动后验证 `/health`。

## 回归保护

- 修改线上媒体、Instagram、DB-only、命名、水印、copy_text、音频文字或启动脚本时，必须新增或更新对应 unittest。
- `py -3.14 -W error::SyntaxWarning -m py_compile ...` 必须通过。
- `py -3.14 -m unittest test_receipts_mvp.py` 必须通过。
