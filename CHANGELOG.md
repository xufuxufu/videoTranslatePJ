# CHANGELOG

## 2026-06-28 复制文案与通知清理修复

- 修复 iPhone Safari/PWA “复制文案”因异步链路丢失用户手势导致的失败：按钮预置文案文本，点击后立即执行 clipboard，失败降级 textarea + execCommand。
- 文案预览详情页新增“复制文案”按钮，复用同一复制函数，失败提示改为中文“复制失败，请长按手动复制”。
- 历史卡片商品名由固定两行高度改为一行/两行自适应，超长仍两行省略，铅笔按钮保持 16~18px 并跟随可见文字。
- 点击铃铛查看通知后直接清空已读/未读通知，未读归零；支持 Badging API 时清理桌面角标，不支持时静默降级。

## 2026-06-28 改名、文案复制与 PWA 通知修复

- 修复商品改名后可能影响更多版本可见路径的问题：只改文件路径 value，不改 `output_json` 版本 key，保持按钮名称/顺序/数量不变。
- 批量改名改为所有选中任务都修改，并保留 `01_04`、`02_04` 等编号后缀。
- 历史卡片商品名固定两行显示，铅笔按钮固定在右下角，标签仍显示在商品名上方。
- 新增历史页“复制文案/重新生成文案”：文案缓存到 DB，20+ 简体中文模板随机选择，标签最多 5 个。
- 新增 PWA manifest/service worker 与 Badging API 能力检测；不支持时自动降级为网页红点和浏览器通知。
- 调整首页右上角铃铛为小图标按钮，退出登录增加确认。

## 2026-06-28 清晰度、分队列、标签、历史改名与通知

- 新增 `AGENT.md`，固化项目路径、Windows 中文环境、省 token 输出、禁止大重构、图片/视频处理、UI/标签/历史页规则。
- 优化图片/视频清晰度：JPEG 默认质量提升到 96，自拍限容不再降到 95 以下；视频默认 CRF 调到 23，预降采样改为短边大于 1080 才触发，避免 720P/1080P 被提前压糊。
- 新增图片/视频分队列：`image_queue` 默认并发 2，`video_queue` 默认并发 1，图片任务不再等待视频队列完成。
- 首页四个入口新增多选标签，任务 DB 增加 `tags` 字段；历史页新增标签筛选，任务卡片商品名上方显示标签。
- 已完成任务支持单个/批量修改商品名，并同步重命名任务引用文件，冲突自动加后缀。
- 新增任务成功/失败通知表与前端轮询红点，预留浏览器 Notification API。
- 上传文件页改为“自拍图/自拍视频”单选按钮，按类型切换 `accept="image/*"` / `accept="video/*"`。

## 2026-06-23 Instagram carousel API fallback

- 当 yt-dlp 已识别 carousel 数量但图片 entry 为 `null` 或缺少图片URL时，使用 `IG_COOKIE_FILE` 请求 Instagram GraphQL，并回退到 `/api/v1/media/{media_id}/info/`。
- API解析兼容 `xdt_shortcode_media`、`shortcode_media`、sidecar、`carousel_media`、`image_versions2`、`display_url` 与视频字段；按原始索引合并 API 图片和 yt-dlp 视频，不使用视频封面冒充图片。
- 新增 API endpoint/status/response keys、图片/视频数量、合并数量与逐项来源日志。

## 2026-06-23 Instagram cookie 文件 / 原始调试导出

- 新增 `IG_COOKIE_FILE` 优先支持；有效时 yt-dlp 使用 `--cookies` 且不再读取 Edge/Chrome cookies 数据库，无效路径会输出明确告警与 `using_cookie_file=false`。
- Instagram 下载失败、媒体数少于预期或只返回视频时，写出 `debug/ig/{shortcode}_ytdlp.json`、`{shortcode}_page.html`、`{shortcode}_media_candidates.json`，并在日志显示完整路径和 cookies.txt 建议。
- HTML fallback 仅在媒体更多时替换候选，避免空 fallback 覆盖 yt-dlp 已取得的媒体。

## 2026-06-23 Instagram 真实诊断 / 水印安全留白

- 真实诊断确认无 cookies 的 yt-dlp 仅返回2个视频，Edge/Chrome cookies 数据库被占用，Instagram HTML/API 为错误页且不含6张图片数据。
- 修复 yt-dlp `ext=mp4` 被误分类为图片；Web 提取会自动尝试配置文件、Edge/Chrome cookies，并始终执行 HTML fallback 后选择更完整结果。
- 图片/视频水印绘制文本增加全角空格，同时增加16px硬安全边距；不影响无水印、字幕和输出尺寸。

## 2026-06-22 Instagram carousel / CDN 直链

- Instagram `/p/`、`/reel/`、`/reels/`、`/tv/` 分享链接统一移除 `img_index` 和全部分享 query，carousel 始终从主帖解析。
- yt-dlp JSON 与页面内嵌 sidecar 数据改为递归提取全部图片/视频 URL，不再按固定张数或当前 `img_index` 截断。
- Instagram CDN 图片/视频直链改为保留完整 query 直接下载；403/404 返回明确的直链过期提示。
- 修复 carousel 图片仅因 path 相同而被误判重复：优先按 `media_id`，无 ID 时按完整 URL（含 query）去重。
- 增加逐媒体 index、类型、来源字段、入队/跳过原因、重复来源及最终提取/下载统计日志。

## 2026-06-20 手机上传入口与首页高度

- 确认自拍图入口固定使用 `accept="image/*"`，自拍视频切换为 `accept="video/*"`，不使用 `capture` 或混合 accept。
- 新增仅作用于移动端首页的紧凑样式，压缩状态卡、前三个入口模块及页面间距，桌面布局保持不变。

## 2026-06-20 HANDS / KIDDY LAND 小票金额优先级

- 小票解析优先把 `合計` 及 OCR 近似词识别为总额，并与实际支付额分开处理。
- 商品券、PARCO券、优惠和积分字段不再覆盖总额；HANDS 与 KIDDY LAND 券后支付金额可独立保存。
- 不新增 DB 字段，解析结果的 `total_amount` 兼容写入现有 `subtotal_amount`。

## 2026-06-20 日本小票 OCR 预处理

- 新增 `receipt_preprocess_image()`：灰度化、票据主体裁剪、小角度校正、放大、去噪、自适应二值化和对比度增强，并保存 debug 预处理图。
- OCR 改为仅识别预处理图，依次测试 `psm 6/4/11`，按文本长度、金额、日期、JAN 和关键词评分选择最佳文本。
- `receipts` 兼容新增 `preprocessed_image_path`，人工修正页同时显示原图、预处理图、OCR 原文和解析字段。
- 增加日本小票日期时间、KIDDY LAND/HANDS、13位 JAN、数量/单价/税率、支付、小票号和积分解析规则。

## 2026-06-19 批量图片命名 / OCR 实装验证

- 一次上传多张图片时，任务商品名和上传文件名统一为 `商品名_01_04`格式；单张图片保持原逻辑，视频不加编号。
- Tesseract 自动检测 PATH 及常见 Windows 安装路径，OCR 固定使用 `jpn+eng --oem 3 --psm 6`。
- 小票 MVP 当前仅接受图片，暂不接受 PDF。

## 2026-06-19 原链接 / 小票管理 MVP

- 线上图片/视频历史卡片和预览详情增加“查看原链接”；自拍类不显示，任务表兼容新增 `source_url TEXT`。
- 新增小票图片/PDF上传、可选 Tesseract OCR、字段/商品解析、人工修正、原文件查看及商品/店铺/日期搜索。
- 新增 `receipts` 和 `receipt_items` 表；OCR 引擎缺失时仍保存文件并允许人工录入。
- 新增 `test_receipts_mvp.py` 覆盖表结构、OCR解析、原链接规则、小票搜索与编辑页。

## 2026-06-18 视频压缩优化

- 视频处理默认参数调整为 `preset=veryfast`、`crf=28`，保留 `movflags +faststart` 和现有音频参数。
- 视频滤镜前置 1080P 降采样：高度大于 1080 时先缩到 1080，高度不超过 1080 时保持原分辨率进入后续比例处理。
- 增加视频日志：原始分辨率、预处理分辨率、最终输出规格、是否触发 1080P 降采样。

## 2026-06-16 自拍图尺寸与文件大小

- 自拍图原图比例处理版改为宽度最多 1080、不放大小图，并在最终尺寸后加水印。
- 自拍图处理版 JPEG 从 quality 92 起递减压缩，目标不超过 3MB，最低 quality 78。
- 真原图、线上图片、视频、DB/Excel、快捷指令和删除/回收站逻辑未修改。

## 2026-06-16 自拍图水印微调

- 自拍图 chibakanna 固定字号从 75 缩小 25% 至 56。
- 自拍图招财猫字号保持 60，优先使用 Bold 字体渲染；仍为纯白、不透明、无描边、无阴影。

## 2026-06-16 历史批量删除

- 历史页底部黑色悬浮条增加“删除选中”按钮，复用现有软删除和回收站移动逻辑。
- 新增 `POST /delete_tasks` 批量接口，处理中任务跳过并在完成提示中计数。
- 单个任务“删除这个任务”、保存到相册、DB/Excel结构和回收站规则未修改。

## 2026-06-16 自拍图固定水印

- 自拍图 chibakanna/招财猫水印改为最终输出后固定添加：左上和右下、25°、纯白不透明、无描边、无阴影。
- 自拍图招财猫固定字号 60，chibakanna 固定字号 75；不再随图片尺寸、背景、随机位置变化。
- 线上图片与视频水印逻辑未修改。

## 2026-06-15 历史编号 / 图片水印柔化

- 历史卡片在识别商品名覆盖输入商品名时，仍保留多图任务末尾的 `01_05` 编号。
- 图片水印根据落点附近亮度和粉色倾向选择灰棕或奶白半透明配色，并降低描边、阴影强度。
- 图片字号、视频水印、DB/Excel字段及图片输出规格未修改。

## 2026-06-15 Instagram 多图商品名

- 多图任务标题改为“商品名 01_05”，编号固定显示在卡片末尾。
- 商品名优先使用粘贴标题，其次使用 Instagram caption 首行，最后回退为 `Instagram_短码`。
- 历史搜索沿用现有商品名字段，无 DB 或 Excel 字段变更。

## 2026-06-15 图片水印 / Instagram 五图修复

- 图片水印字号改为按图片短边的 4.5% 动态计算，限制为 34 至 72；描边和阴影偏移同步按字号缩放。
- Instagram embed 优先解析轮播节点 `display_url`，兼容 `fbcdn.net` 和多层转义 URL，并按图片路径去重。
- Instagram 提取失败时不再把分享链接的 `img_index` 误当作轮播总数。
- 底部导航的回收站入口改为“🗑️ 回收站”。

## 2026-06-15 回收站 / Instagram / 线上图片规格

- 新增 `/trash` 页面，可查看回收站记录和 `delete_manifest.json`。
- 新增单条永久清理及“清理7天前回收站”，只允许删除回收站直属安全目录，不删除 DB 记录或 Excel 历史。
- Instagram URL 自动移除 `igsh`、`igshid` 和 UTM 跟踪参数。
- Instagram 图片帖优先尝试 yt-dlp；无视频条目时从官方 embed 页面提取 carousel 图片并按 CDN 路径去重。
- Instagram CDN 图片直链改为直接下载，避免 yt-dlp 把长查询参数写入 Windows 临时文件名导致处理失败。
- Instagram Reel 日志区分受众限制、浏览器 Cookie 数据库无法复制、登录/限流等原因。
- Instagram Reel 保留 yt-dlp 的实际错误文本并汇总各次尝试，最终提示可明确显示受众限制或 Cookie 数据库占用。
- 线上图片与自拍图一致输出原图、三种处理版的“原图比例 + 1比1”；旧图片路径列继续指向 1比1。
- 已是正方形的图片生成 1比1 时直接缩放，不添加模糊边框。
- Rakuten 多图实验增加 `ENABLE_RAKUTEN_MULTI_IMAGE=False`，默认关闭；启用后过滤广告/排名/评论等图片并最多保留12张。
- 修复 Instagram embed 回退解析缺少 `requests` 导入、导致静默返回 0 张图片的问题。
- 未修改快捷指令、上传 accept、视频比例、DB 结构或 Excel 旧字段。

## 2026-06-15 任务软删除

- 历史任务卡片“更多版本”增加红色“删除这个任务”按钮，并执行两次确认。
- 新增 `POST /delete_task/{task_id}` 和 `soft_delete_task()`；数据库记录改为“已删除”，不执行物理 DELETE。
- 仅移动任务 `source`、`output_json`、`thumbnail_path` 明确记录且位于允许目录内的普通文件。
- 文件移动到 `kuakeBackup\3.程序文件\网页版\回收站\YYYYMMDD_HHMMSS_任务ID\`，并生成 `delete_manifest.json`。
- 其他未删除任务仍引用的共享文件不会移动；越界、不存在、重复或移动失败的路径会记录并跳过。
- 历史和普通任务查询默认排除“已删除”；Excel 历史行、DB/Excel 结构、快捷指令及处理核心未修改。

## 2026-06-15 自拍图双规格

- 自拍图的 chibakanna、招财猫、无水印处理版分别输出“原图比例”和“1比1”。
- “原图比例”保留输入长宽比例，只执行调色、可选去水印和文字水印；“1比1”使用模糊背景完整入框。
- 真原图继续单独 copy，不加水印、不调色、不改变比例。
- Excel/历史增加 6 个兼容路径列；SQLite DB 不增加字段，新增路径继续写入现有 `output_json`。
- 历史“更多版本”和批量保存规格可区分图片原图比例、1比1及真原图。
- 线上图片仍使用原有单一 1比1 逻辑；视频、上传 accept、自动刷新与快捷指令传输逻辑未修改。

## 2026-06-15

- Web 上传页保留“自拍图 / 自拍视频”下拉框，并默认选择“自拍图”。
- 自拍图使用 `accept="image/*"`，自拍视频使用 `accept="video/*"`；两种模式均保留多选。
- 切换上传类型时自动清空已选文件，并提示“上传类型已切换，请重新选择文件”。
- 后端增加分类与文件扩展名匹配校验，错误返回上传页 alert，不进入 JSON 错误页。

## 2026-06-14

- Web：首页和上传/链接表单不再跟随后台队列自动刷新；自动刷新仅保留在“处理中”页面。
- Web：提交前补充任务类型、文件、链接校验；提交后立即禁用按钮并显示“上传中，请勿关闭页面...”。
- Web：表单校验失败改为页面内提示/重定向提示，避免进入 FastAPI JSON 错误页。
- 自拍图：保留原图比例版本；1:1 处理版改为模糊背景完整入框，不再中心裁切人物或商品。
- 线上图片：新增 gallery/carousel、OpenGraph、JSON-LD、页面商品图列表提取与 URL 去重；多图页面提交时展开为多个图片任务。
- 兼容性：未修改 SQLite DB 结构、Excel 字段、历史搜索、批量下载或 iPhone 快捷指令逻辑。
# 2026-07-03

- 新增 `PROJECT_SPEC_LOCK.md`，冻结线上图片、Instagram、固定水印、多文件命名、copy_text、DB-only、音频文字与启动端口验收标准。
- `AGENT.md` 增加改修前必须先读 `PROJECT_SPEC_LOCK.md` 的规则。
- 修复线上图片 IG carousel 展开后的任务名编号格式为 `商品名_02_04`。
- 修复线上图片水印走固定位置，不再使用随机 smart watermark；露营/户外无水印规则不变。
- 增加回归测试覆盖 mixed media carousel、`img_index` 不限单项、固定水印、DB-only、cookie 文件优先和 dev restart bat。

# 2026-07-02

- 切换运行流程为 SQLite DB-only：网页新增任务、队列处理、历史、搜索、OCR、音频文字、图片/视频结果都直接写 DB，不再通过 Excel 桥接。
- 停用运行路径中的 Excel 模板创建、读取、写入、自动恢复、备份、轮询和历史导入；旧函数保留为 no-op，并统一记录 `Excel module disabled (DB only mode)`。
- 新增 `backup_excel_disabled_20260702.py`，保存停用前 Excel/openpyxl 相关实现快照，便于后续恢复参考。
- 网页 worker 改为内存 worksheet 适配器直接调用核心图片/视频处理逻辑，处理结果从内存行直接回填 SQLite。
- 测试改为覆盖 DB-only 模式：旧 Excel API 不触碰 xlsx、运行模块不导入 openpyxl、网页 worker 不依赖历史 Excel。
