# -*- coding: utf-8 -*-
"""
media_web_app_db_v8_5_easy_mobile.py

数据库网页版 v6 完整版 iPhone快捷指令
- TAB 页面：首页提交 / 处理中 / 历史搜索
- 支持批量链接、批量上传
- 支持历史 Excel 一键导入到 SQLite
- 支持商品名/编号/分类/状态搜索
- 支持单个下载、批量打包下载
- 支持更多按钮展开单个文件
- 不显示复杂本地路径，路径只保存在数据库里
- 兼容现有处理程序：media_auto_processor_v7_history_split_cn.py

数据库自动生成：
kuakeBackup\\3.程序文件\\网页版\\media_tasks.db
"""

import os
import re
import sys
import json
import time
import uuid
import shutil
import sqlite3
import zipfile
import subprocess
import threading
import hashlib
import secrets
import requests
import tempfile
import logging
from html import unescape
from datetime import datetime
from typing import List
from urllib.parse import urlparse, quote, unquote, urlsplit, urlunsplit


# ===== relative path helper v2 =====
from pathlib import Path
PROJECT_ROOT = Path(__file__).resolve().parent
PORTABLE_ROOT = PROJECT_ROOT.parent.parent
KUAK_BACKUP_DIR = PORTABLE_ROOT / "kuakeBackup"
SYNC_OUTPUT_DIR = str(KUAK_BACKUP_DIR)

def resolve_portable_path(value):
    if value is None:
        return value
    s = str(value).strip().strip('"')
    if not s:
        return s

    s2 = s.replace("\\", "/")
    low = s2.lower()

    if low == "kuakebackup":
        return str(KUAK_BACKUP_DIR)

    if low.startswith("kuakebackup/"):
        tail = s2.split("/", 1)[1]
        return str(KUAK_BACKUP_DIR / Path(tail))

    return s

def physical_path(value):
    return os.path.abspath(resolve_portable_path(value))

def path_exists(value):
    try:
        return bool(value) and os.path.exists(physical_path(value))
    except Exception:
        return False

def basename_of_path(value):
    try:
        return os.path.basename(physical_path(value))
    except Exception:
        return os.path.basename(str(value or ''))

# ===== end relative path helper v2 =====


from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Query, Request, Response
from fastapi.responses import HTMLResponse, FileResponse, RedirectResponse, JSONResponse, PlainTextResponse
from openpyxl import load_workbook, Workbook
from media_auto_processor_v7_history_split_cn import extract_image_urls_from_page

# =========================
# 路径配置
# =========================
SYNC_OUTPUT_DIR = str(KUAK_BACKUP_DIR)
PROGRAM_DIR = os.path.join(SYNC_OUTPUT_DIR, "3.程序文件")
UPLOAD_IMAGE_DIR = os.path.join(PROGRAM_DIR, "上传图片")
UPLOAD_VIDEO_DIR = os.path.join(PROGRAM_DIR, "上传视频")

TASK_EXCEL = os.path.join(SYNC_OUTPUT_DIR, "视频图片任务模板_v1.xlsx")
HISTORY_EXCEL = os.path.join(SYNC_OUTPUT_DIR, "视频图片任务历史_v1.xlsx")

PROCESSOR_SCRIPT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "media_auto_processor_v7_history_split_cn.py")

SHEET_NAME = "任务队列"
HISTORY_SHEET_NAME = "历史记录"

WEB_DATA_DIR = os.path.join(PROGRAM_DIR, "网页版")
ZIP_DIR = os.path.join(WEB_DATA_DIR, "打包下载")
THUMB_DIR = os.path.join(WEB_DATA_DIR, "缩略图")
RECYCLE_DIR = os.path.join(WEB_DATA_DIR, "回收站")
RECEIPT_DIR = os.path.join(WEB_DATA_DIR, "小票")
DB_PATH = os.path.join(WEB_DATA_DIR, "media_tasks.db")
PROCESS_TIMEOUT_SECONDS = 600  # 单个处理程序最多运行10分钟，超时后当前任务失败并继续下一个
IMAGE_BATCH_LIMIT = 8          # 图片批量处理：一次最多写入8条图片任务到Excel
ENABLE_RAKUTEN_MULTI_IMAGE = False
RAKUTEN_MULTI_IMAGE_LIMIT = 12

DEFAULT_CATEGORIES = ["自动识别", "线上视频", "线上图片", "自拍图", "自拍视频", "露营视频"]
# =========================
# 登录配置
# =========================
WEB_USERNAME = os.getenv("MEDIA_WEB_USER", "admin")
WEB_PASSWORD = os.getenv("MEDIA_WEB_PASSWORD", "yyl5201314")
WEB_SECRET = os.getenv("MEDIA_WEB_SECRET", "media_web_secret_change_me")
LOGIN_COOKIE_NAME = "media_web_login"
LOGIN_COOKIE_DAYS = 7

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
VIDEO_EXTS = {".mp4", ".mov", ".m4v", ".avi", ".mkv", ".webm"}
RECEIPT_EXTS = set(IMAGE_EXTS)

os.makedirs(UPLOAD_IMAGE_DIR, exist_ok=True)
os.makedirs(UPLOAD_VIDEO_DIR, exist_ok=True)
os.makedirs(ZIP_DIR, exist_ok=True)
os.makedirs(THUMB_DIR, exist_ok=True)
os.makedirs(RECEIPT_DIR, exist_ok=True)

app = FastAPI(title="图片视频自动处理数据库版")

@app.middleware("http")
async def auth_middleware(request: Request, call_next):
    path = request.url.path

    # iPhone 快捷指令的“获取 URL 内容”不会带 Safari 登录 Cookie。
    # 所以清单 txt 和实际媒体文件接口必须放行，否则快捷指令拿到的是登录页 HTML。
    public_exact = {"/login", "/health"}
    public_prefixes = (
        "/shortcut_list/",
        "/ios_save",
    )
    if path in public_exact or any(path.startswith(p) for p in public_prefixes):
        return await call_next(request)

    if not is_logged_in(request):
        return RedirectResponse("/login", status_code=303)
    return await call_next(request)


_lock = threading.Lock()
_worker_running = False
_last_run = {"status": "空闲", "time": "", "message": ""}

TASK_HEADERS = [
    "日期", "任务分类", "图片/视频分量", "原视频链接", "图片链接", "本地图片路径",
    "商品名", "是否去除已有水印", "是否重新处理", "crf", "preset", "备注", "处理状态",
]

HISTORY_PATH_KEYS = [
    "成品视频路径（原视频）", "成品视频路径（无水印）", "成品视频路径（chibakanna）", "成品视频路径（招财猫）",
    "成品图片路径（原图）", "成品图片路径（无水印）", "成品图片路径（chibakanna）", "成品图片路径（招财猫）",
    "文案路径",
]

def is_history_output_path_key(key):
    """识别历史Excel里的所有输出文件列。
    兼容旧列：成品视频路径（招财猫）
    兼容新列：成品视频路径（招财猫_9比16）、成品视频路径（招财猫_3比4）等。
    """
    k = str(key or "").strip()
    if not k:
        return False
    if k in HISTORY_PATH_KEYS:
        return True
    if "路径" in k and ("成品视频" in k or "成品图片" in k or "文案" in k):
        return True
    return False

# =========================
# 通用
# =========================
def now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def today_cn():
    now = datetime.now()
    return f"{now.year}年{now.month}月{now.day}日"

def safe_filename(name: str, default="file") -> str:
    name = str(name or "").strip()
    for ch in '\\/:*?"<>|':
        name = name.replace(ch, "_")
    name = re.sub(r"\s+", "_", name)
    return name.strip("._ ") or default

def h(s):
    return str(s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")

def make_login_token():
    raw = f"{WEB_USERNAME}:{WEB_PASSWORD}:{WEB_SECRET}"
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()

def is_logged_in(request: Request):
    return secrets.compare_digest(request.cookies.get(LOGIN_COOKIE_NAME, ""), make_login_token())

def login_page(error=""):
    err = f'<p class="warn">{h(error)}</p>' if error else ""
    return f"""
<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>登录</title>
<style>
body{{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei","Meiryo",sans-serif;background:#f7f7f7;margin:0;color:#222}}
.box{{max-width:420px;margin:10vh auto;background:#fff;border-radius:18px;padding:22px;box-shadow:0 2px 16px rgba(0,0,0,.08)}}
h1{{font-size:22px;margin:0 0 16px}}
label{{display:block;font-weight:600;margin:12px 0 6px}}
input{{width:100%;box-sizing:border-box;padding:12px;border:1px solid #ddd;border-radius:10px;font-size:16px}}
button{{width:100%;border:0;background:#111;color:#fff;padding:12px;border-radius:10px;margin-top:16px;font-size:16px}}
.small{{color:#666;font-size:13px;line-height:1.6}}
.warn{{background:#fff7ed;border:1px solid #fed7aa;padding:10px;border-radius:10px;color:#9a3412}}

.ios-tips{{background:#f0f9ff;border:1px solid #bae6fd;color:#075985;padding:10px;border-radius:12px;margin:12px 0;text-align:left;font-size:13px;line-height:1.6}}

.guide-list{{line-height:1.9;padding-left:22px}}
.guide-list li{{margin:6px 0}}

/* ===== v7.4 layout fix ===== */
html,body{{max-width:100%;overflow-x:hidden;}}
body.modal-open{{overflow:hidden!important;touch-action:none;}}
*{{box-sizing:border-box;}}
.container{{width:100%;max-width:1120px;overflow-x:hidden;}}
.topbar{{position:relative;z-index:5;}}
.easy-status{{overflow-x:hidden!important;flex-wrap:wrap;gap:6px!important;}}
.easy-status span{{font-size:12px!important;padding:5px 8px!important;}}
.progress-card{{padding:10px 12px!important;}}
.progress-card .small{{font-size:12px!important;line-height:1.45!important;}}
.easy-grid{{gap:10px!important;}}
.easy-card{{padding:13px!important;border-radius:18px!important;}}
.easy-card h2{{font-size:19px!important;margin-bottom:5px!important;}}
.easy-card p{{font-size:15px!important;line-height:1.45!important;margin:4px 0 8px!important;}}
.easy-tip{{font-size:13px!important;line-height:1.45!important;padding:8px!important;}}
.easy-big-btn{{font-size:16px!important;padding:12px 14px!important;margin-top:8px!important;}}
.history-toolbar{{overflow:hidden;}}
.history-filter-row{{display:grid!important;grid-template-columns:repeat(4,minmax(0,1fr))!important;gap:7px!important;}}
.history-chip{{text-align:center;padding:8px 4px!important;font-size:14px!important;}}
.history-summary{{align-items:center!important;}}
.primary-actions{{grid-template-columns:1fr 1fr!important;gap:8px!important;}}
.primary-actions button{{font-size:15px!important;padding:11px 8px!important;border-radius:14px!important;}}
.select-row{{display:grid!important;grid-template-columns:auto 1fr!important;gap:8px!important;align-items:center!important;}}
.select-btn{{font-size:14px!important;padding:9px 12px!important;white-space:nowrap!important;}}
.task-list{{width:100%;max-width:100%;overflow:hidden;}}
.task-list.grid-view{{grid-template-columns:repeat(2,minmax(0,1fr))!important;gap:10px!important;}}
.task-card{{min-width:0!important;overflow:hidden!important;}}
.task-list.grid-view .task-card{{min-width:0!important;}}
.task-select{{top:8px!important;left:8px!important;background:rgba(255,255,255,.95)!important;}}
.task-title{{font-size:16px!important;line-height:1.35!important;font-weight:900!important;word-break:break-word!important;overflow-wrap:anywhere!important;}}
.task-list.grid-view .task-title{{font-size:14px!important;line-height:1.35!important;min-height:38px!important;display:-webkit-box!important;-webkit-line-clamp:2!important;-webkit-box-orient:vertical!important;overflow:hidden!important;}}
.task-meta{{font-size:12px!important;line-height:1.45!important;}}
.task-list.grid-view .task-meta{{min-height:54px!important;}}
.thumb-wrap{{position:relative!important;margin-left:0!important;}}
.task-list.list-view .thumb-wrap{{width:100px!important;min-width:100px!important;}}
.task-list.list-view .thumb{{width:100px!important;height:100px!important;}}
.task-list.grid-view .thumb-wrap{{width:100%!important;min-width:0!important;margin:0 0 7px 0!important;}}
.task-list.grid-view .thumb{{width:100%!important;height:128px!important;object-fit:contain!important;background:#fff!important;border:1px solid #eee!important;}}
.card-actions{{grid-template-columns:repeat(3,minmax(0,1fr))!important;gap:5px!important;}}
.card-actions .btn,.card-actions button{{font-size:12px!important;padding:7px 2px!important;border-radius:9px!important;white-space:nowrap!important;min-width:0!important;}}
.more-mini summary{{font-size:13px!important;padding-top:6px!important;}}
.modal-mask{{width:100vw!important;height:100vh!important;overflow:hidden!important;overscroll-behavior:contain!important;touch-action:none!important;}}
.modal-box{{width:100vw!important;max-width:640px!important;max-height:86vh!important;overflow-y:auto!important;box-sizing:border-box!important;padding:18px 18px calc(18px + env(safe-area-inset-bottom))!important;}}
.version-grid{{grid-template-columns:1fr!important;gap:8px!important;}}
.version-grid label{{min-width:0!important;width:100%!important;font-size:16px!important;line-height:1.3!important;padding:12px!important;}}
.bottom-nav{{position:fixed!important;left:0!important;right:0!important;bottom:0!important;width:100vw!important;max-width:100vw!important;box-sizing:border-box!important;overflow:hidden!important;}}
@media(max-width:640px){{
  .container{{padding:8px 10px 94px!important;}}
  .topbar{{margin:4px 0 8px!important;}}
  .topbar h1{{font-size:19px!important;line-height:1.2!important;}}
  .logout-link{{font-size:13px!important;padding:5px 8px!important;white-space:nowrap!important;}}
  .card{{padding:11px!important;margin:8px 0!important;}}
  .history-search{{gap:6px!important;}}
  .history-search button{{min-width:70px!important;padding-left:10px!important;padding-right:10px!important;}}
  .history-summary .small{{font-size:12px!important;}}
  .view-switch a{{font-size:12px!important;padding:6px 8px!important;}}
  .task-list.list-view .task-card{{display:grid!important;grid-template-columns:104px minmax(0,1fr)!important;gap:10px!important;padding:10px 0!important;}}
  .task-list.grid-view .task-card{{padding:8px!important;border-radius:14px!important;}}
  .task-list.grid-view .thumb{{height:120px!important;}}
  .task-list.grid-view .card-actions{{grid-template-columns:1fr!important;gap:5px!important;}}
  .task-list.grid-view .card-actions .btn,.task-list.grid-view .card-actions button{{font-size:12px!important;padding:7px 4px!important;}}
  .modal-box{{border-radius:22px 22px 0 0!important;}}
}}
/* ===== end v7.4 layout fix ===== */


/* ===== v8.4 checkbox + floating bar robust fixes ===== */
.task-select{{
  background:transparent!important;
  border-radius:0!important;
  padding:0!important;
  box-shadow:none!important;
  line-height:1!important;
}}
.task-check{{
  appearance:none!important;
  -webkit-appearance:none!important;
  width:24px!important;
  height:24px!important;
  border:2px solid #9ca3af!important;
  border-radius:4px!important;
  background:#fff!important;
  display:block!important;
  margin:0!important;
  position:relative!important;
}}
.task-check:checked{{
  background:#0b84ff!important;
  border-color:#0b84ff!important;
}}
.task-check:checked::after{{
  content:"";
  position:absolute;
  left:6px;
  top:2px;
  width:7px;
  height:13px;
  border:solid #fff;
  border-width:0 3px 3px 0;
  transform:rotate(45deg);
}}
.float-save-bar.show{{display:flex!important;}}
body.modal-open .float-save-bar{{display:none!important;}}
@media(max-width:640px){{
  .task-select{{top:7px!important;left:7px!important;}}
  .float-save-bar{{bottom:calc(82px + env(safe-area-inset-bottom))!important;}}
}}
/* ===== end v8.4 ===== */

</style>
</head>
<body>
<div class="box">
<h1>素材处理系统登录</h1>
{err}
<form action="/login" method="post">
<label>用户名</label>
<input name="username" autocomplete="username" placeholder="admin">
<label>密码</label>
<input name="password" type="password" autocomplete="current-password">
<button type="submit">登录</button>
</form>
<p class="small">默认账号：admin / 123456。建议修改密码。</p>
</div>
</body>
</html>
"""

def is_url(s):
    s = str(s or "").strip().lower()
    return s.startswith("http://") or s.startswith("https://")

def guess_kind_from_url_or_file(text: str):
    lower = str(text or "").lower()
    ext = os.path.splitext(urlparse(lower).path)[1].lower()
    if ext in IMAGE_EXTS:
        return "图片"
    if ext in VIDEO_EXTS:
        return "视频"
    if any(x in lower for x in ["instagram.com/reel", "tiktok.com", "youtube.com", "youtu.be"]):
        return "视频"
    if any(x in lower for x in ["rakuten", "plazastyle", "amazon", "item.", "/shop/"]):
        return "图片"
    return "视频"

def normalize_category(category: str, media_kind: str, source: str = ""):
    c = str(category or "").strip()
    if not c or c == "自动识别":
        if media_kind == "图片":
            return "线上图片" if is_url(source) else "自拍图"
        return "线上视频" if is_url(source) else "自拍视频"
    return c



def require_non_empty(value, message):
    if not str(value or "").strip():
        raise HTTPException(status_code=400, detail=message)
    return str(value or "").strip()

URL_RE = re.compile(r"https?://[^\s\]\)）＞>]+", re.I)

def split_share_blocks(text_value: str):
    """把整段分享文案解析成任务块。
    支持：
    1) 一行一个URL；
    2) 乐天/Yahoo/PLAZA/Lemon8/Instagram 等分享文案；
    3) 多个商品之间用空行分隔；
    4) 没有空行时，按URL自动切分。
    返回：[{url, title}]
    """
    raw = str(text_value or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not raw:
        return []

    # 先按空行分段；如果只有一段但有多个URL，再按URL切。
    blocks = [b.strip() for b in re.split(r"\n\s*\n+", raw) if b.strip()]
    if len(blocks) == 1 and len(URL_RE.findall(raw)) > 1:
        blocks = []
        matches = list(URL_RE.finditer(raw))
        for idx, m in enumerate(matches):
            start = 0 if idx == 0 else matches[idx - 1].end()
            end = matches[idx + 1].start() if idx + 1 < len(matches) else len(raw)
            # 当前URL前后的相关文字一起拿到本块里。
            part = raw[start:end].strip()
            if m.group(0) not in part:
                part = m.group(0)
            blocks.append(part)

    items = []
    for block in blocks:
        urls = URL_RE.findall(block)
        if not urls:
            continue
        url = urls[0].strip()
        title_part = block.replace(url, " ")
        # 去掉分享平台常见噪音，保留商品标题。
        lines = []
        for line in title_part.split("\n"):
            s = line.strip()
            if not s:
                continue
            if s.startswith("[") and "Rakuten" in s:
                continue
            if s.startswith("#") or s.lower().startswith("#rakuten"):
                continue
            if s in ["[楽天] #Rakutenichiba", "[楽天]", "#Rakutenichiba"]:
                continue
            lines.append(s)
        title = " ".join(lines).strip()
        title = re.sub(r"\s+", " ", title)
        items.append({"url": url, "title": title})
    return items


def _is_instagram_page_host(host):
    value = str(host or "").split(":", 1)[0].lower().strip(".")
    return value == "instagram.com" or value.endswith(".instagram.com")


def is_direct_media_url(url: str):
    try:
        parsed = urlsplit(str(url or "").strip())
    except Exception:
        return False
    path = unquote(parsed.path or "").lower()
    return bool(re.search(r"\.(?:jpe?g|png|webp|mp4|mov)(?:$|/)", path))


def is_instagram_post_url(url: str):
    try:
        parts = urlsplit(str(url or "").strip())
    except Exception:
        return False
    return _is_instagram_page_host(parts.netloc) and bool(re.match(r"^/p/[^/?#]+/?$", parts.path, flags=re.I))

_INSTAGRAM_TITLE_CACHE = {}
_INSTAGRAM_MEDIA_KIND_CACHE = {}
IG_DEBUG_DIR = PROJECT_ROOT / "debug" / "ig"
IG_INCOMPLETE_HINT = "Instagram 未返回完整carousel图片，建议配置IG_COOKIE_FILE cookies.txt后重试。"
IG_HIDDEN_IMAGE_HINT = "Instagram已返回carousel结构但隐藏图片URL，需更新API fallback或手动下载图片。"
INSTAGRAM_WEB_APP_ID = "936619743392459"
INSTAGRAM_GRAPHQL_QUERY_HASH = "2b0673e0dc4580674a88d426fe00ea90"

def instagram_shortcode_title(url: str):
    match = re.search(r"instagram\.com/p/([^/?#]+)", str(url or ""), flags=re.I)
    return f"Instagram_{match.group(1)}" if match else "Instagram_图片"

def instagram_caption_title(value: str):
    caption = str(value or "").strip()
    for _ in range(3):
        if "\\u" not in caption and "\\n" not in caption:
            break
        try:
            decoded = json.loads(f'"{caption}"')
        except Exception:
            break
        if decoded == caption:
            break
        caption = decoded
    if not caption:
        return ""
    first_line = next((line.strip() for line in caption.splitlines() if line.strip()), "")
    return re.sub(r"\s+", " ", first_line).strip()[:80]


def normalize_instagram_url(url: str):
    """把 Instagram 帖子/视频分享链接归一化为不带 query 的主链接。"""
    value = str(url or "").strip()
    if not value:
        return value
    try:
        parts = urlsplit(value)
        if not _is_instagram_page_host(parts.netloc):
            return value
        match = re.match(r"^/(p|reel|reels|tv)/([^/?#]+)", parts.path, flags=re.I)
        if not match:
            return urlunsplit((parts.scheme or "https", parts.netloc, parts.path, "", ""))
        kind, shortcode = match.groups()
        return f"https://www.instagram.com/{kind.lower()}/{shortcode}/"
    except Exception:
        return value


def strip_instagram_img_index(url: str):
    return normalize_instagram_url(url)

def clean_instagram_tracking_url(url: str):
    return normalize_instagram_url(url)


def _clean_instagram_media_url(value):
    return unescape(str(value or "")).replace("\\/", "/").replace("\\u0026", "&").strip()


def _instagram_media_dedup_key(url, media_id=""):
    if str(media_id or "").strip():
        return ("media_id", str(media_id).strip())
    return ("full_url", _clean_instagram_media_url(url))


def _nested_first(value, *path):
    current = value
    for key in path:
        if isinstance(key, int):
            if not isinstance(current, list) or len(current) <= key:
                return ""
            current = current[key]
        elif not isinstance(current, dict):
            return ""
        else:
            current = current.get(key)
    return current


def _instagram_media_nodes(data):
    groups = []

    def walk(value):
        if isinstance(value, dict):
            sidecar = value.get("edge_sidecar_to_children")
            if isinstance(sidecar, dict) and isinstance(sidecar.get("edges"), list):
                groups.append((100, "sidecar", [edge.get("node", edge) if isinstance(edge, dict) else edge for edge in sidecar["edges"]]))
            for key, source, priority in (("entries", "yt-dlp entry", 90), ("carousel_media", "sidecar", 80), ("children", "sidecar", 70)):
                children = value.get(key)
                if isinstance(children, list) and children:
                    groups.append((priority, source, children))
            for child in value.values():
                if isinstance(child, (dict, list)):
                    walk(child)
        elif isinstance(value, list):
            for child in value:
                walk(child)

    walk(data)
    if groups:
        _, source, nodes = max(groups, key=lambda group: (group[0], len(group[2])))
        return source, nodes
    return "json", [data] if isinstance(data, dict) else []


def extract_instagram_media_items_from_data(data, log_items=True):
    """按 carousel 原始顺序建立媒体下载队列，并保留逐项调试信息。"""
    group_source, nodes = _instagram_media_nodes(data)
    queued = []
    seen = {}
    reasons = {}
    extracted_count = 0

    for index, raw_node in enumerate(nodes, 1):
        node = raw_node if isinstance(raw_node, dict) else {}
        typename = str(node.get("__typename") or node.get("media_type") or node.get("type") or node.get("ext") or "").lower()
        normalized_ext = "." + str(node.get("ext") or "").lower().lstrip(".")
        node_url_path = urlsplit(_clean_instagram_media_url(node.get("url"))).path.lower()
        video_versions = node.get("video_versions") if isinstance(node.get("video_versions"), list) else []
        is_video = (
            "video" in typename or str(node.get("media_type")) == "2" or bool(node.get("video_url"))
            or bool(video_versions) or normalized_ext in VIDEO_EXTS or any(node_url_path.endswith(ext) for ext in VIDEO_EXTS)
            or str(node.get("vcodec") or "none").lower() not in {"", "none"}
        )
        media_type = "video" if is_video else "image"
        candidates = []
        if is_video:
            candidates = [
                ("video_url", node.get("video_url")),
                ("video_versions[0].url", _nested_first(node, "video_versions", 0, "url")),
                ("yt-dlp entry.url", node.get("url") if group_source == "yt-dlp entry" else ""),
                ("yt-dlp requested_formats[0].url", _nested_first(node, "requested_formats", 0, "url") if group_source == "yt-dlp entry" else ""),
                ("yt-dlp formats[0].url", next((fmt.get("url") for fmt in node.get("formats", []) if isinstance(fmt, dict) and str(fmt.get("vcodec") or "none").lower() not in {"", "none"}), "") if group_source == "yt-dlp entry" and isinstance(node.get("formats"), list) else ""),
            ]
        else:
            candidates = [
                ("display_url", node.get("display_url")),
                ("shortcode_media.display_url", _nested_first(node, "shortcode_media", "display_url")),
                ("image_versions2.candidates[0].url", _nested_first(node, "image_versions2", "candidates", 0, "url")),
                ("thumbnail_src", node.get("thumbnail_src")),
                ("yt-dlp entry.url", node.get("url") if group_source == "yt-dlp entry" else ""),
                ("yt-dlp entry.thumbnail", node.get("thumbnail") if group_source == "yt-dlp entry" else ""),
            ]

        source_field = ""
        candidate = ""
        for field, value in candidates:
            cleaned = _clean_instagram_media_url(value)
            if cleaned.startswith(("http://", "https://")):
                source_field, candidate = field, cleaned
                break
        media_id = node.get("id") or node.get("pk") or node.get("media_id") or ""
        skip_reason = ""
        duplicate_of = ""
        queued_flag = False
        if not candidate:
            skip_reason = "missing_video_url" if is_video else "missing_image_url"
        else:
            extracted_count += 1
            dedup_key = _instagram_media_dedup_key(candidate, media_id)
            if dedup_key in seen:
                duplicate_of = seen[dedup_key]
                skip_reason = "duplicate"
            else:
                seen[dedup_key] = index
                queued_flag = True
                queued.append({
                    "index": index, "media_type": media_type, "source_field": source_field,
                    "url": candidate, "media_id": str(media_id or ""),
                })
        if skip_reason:
            reasons[skip_reason] = reasons.get(skip_reason, 0) + 1
        if log_items:
            logging.info(
                "Instagram carousel item index=%s media_type=%s source_field=%s url=%s queued=%s skip_reason=%s duplicate_of=%s",
                index, media_type, source_field or group_source, candidate[:80], queued_flag, skip_reason, duplicate_of,
            )

    if log_items:
        logging.info(
            "Instagram carousel expected_media_count=%s extracted_media_count=%s queued_media_count=%s downloaded_media_count=0 skipped_media_count=%s skipped_reasons=%s",
            len(nodes), extracted_count, len(queued), len(nodes) - len(queued), reasons,
        )
    return queued


def extract_instagram_media_urls_from_data(data):
    items = extract_instagram_media_items_from_data(data)
    for item in items:
        _INSTAGRAM_MEDIA_KIND_CACHE[item["url"]] = "视频" if item["media_type"] == "video" else "图片"
    return [item["url"] for item in items]


def _instagram_json_objects_from_html(decoded):
    objects = []
    stripped = decoded.strip()
    if stripped.startswith(("{", "[")):
        try:
            objects.append(json.loads(stripped))
        except Exception:
            pass
    for match in re.finditer(r'<script[^>]+type=["\']application/json["\'][^>]*>(.*?)</script>', decoded, flags=re.I | re.S):
        try:
            objects.append(json.loads(unescape(match.group(1))))
        except Exception:
            continue
    return objects


def extract_instagram_media_urls_from_html(html):
    """优先解析 HTML 内 sidecar JSON；最后才按字段正则兜底。"""
    decoded = str(html or "")
    for _ in range(3):
        decoded = decoded.replace("\\/", "/").replace('\\"', '"').replace("\\u0026", "&")
    best_items = []
    for data in _instagram_json_objects_from_html(decoded):
        items = extract_instagram_media_items_from_data(data, log_items=False)
        if len(items) > len(best_items):
            best_items = items
    if best_items:
        for item in best_items:
            _INSTAGRAM_MEDIA_KIND_CACHE[item["url"]] = "视频" if item["media_type"] == "video" else "图片"
            logging.info(
                "Instagram carousel item index=%s media_type=%s source_field=%s url=%s queued=True skip_reason= duplicate_of=",
                item["index"], item["media_type"], item["source_field"], item["url"][:80],
            )
        logging.info(
            "Instagram carousel expected_media_count=%s extracted_media_count=%s queued_media_count=%s downloaded_media_count=0 skipped_media_count=0 skipped_reasons={}",
            len(best_items), len(best_items), len(best_items),
        )
        return [item["url"] for item in best_items]

    candidates = []
    for match in re.finditer(r'"(display_url|thumbnail_src|video_url)"\s*:\s*"([^"]+)"', decoded, flags=re.I):
        candidates.append((match.group(1), match.group(2)))
    for match in re.finditer(r'<meta[^>]+(?:property|name)=["\'](og:image|og:video|twitter:image)["\'][^>]+content=["\']([^"\']+)', decoded, flags=re.I):
        candidates.append((match.group(1), match.group(2)))
    found = []
    seen = {}
    for index, (source_field, value) in enumerate(candidates, 1):
        candidate = _clean_instagram_media_url(value)
        key = _instagram_media_dedup_key(candidate)
        duplicate_of = seen.get(key, "")
        queued = candidate.startswith(("http://", "https://")) and not duplicate_of
        if queued:
            seen[key] = index
            found.append(candidate)
            _INSTAGRAM_MEDIA_KIND_CACHE[candidate] = "视频" if "video" in source_field.lower() else "图片"
        logging.info(
            "Instagram carousel item index=%s media_type=%s source_field=%s url=%s queued=%s skip_reason=%s duplicate_of=%s",
            index, "video" if "video" in source_field.lower() else "image", source_field,
            candidate[:80], queued, "duplicate" if duplicate_of else ("invalid_url" if not queued else ""), duplicate_of,
        )
    logging.info(
        "Instagram carousel expected_media_count=unknown extracted_media_count=%s queued_media_count=%s downloaded_media_count=0 skipped_media_count=%s skipped_reasons=%s",
        len(candidates), len(found), len(candidates) - len(found), {},
    )
    return found


def _instagram_shortcode(url):
    match = re.search(r"instagram\.com/(?:p|reel|reels|tv)/([^/?#]+)", str(url or ""), flags=re.I)
    return re.sub(r"[^A-Za-z0-9_-]+", "_", match.group(1) if match else "unknown")


def _instagram_expected_count_from_url(url):
    match = re.search(r"(?:[?&])img_index=(\d+)", str(url or ""), flags=re.I)
    return int(match.group(1)) if match else None


def _instagram_cookie_config():
    configured = "IG_COOKIE_FILE" in os.environ
    cookie_file = str(os.getenv("IG_COOKIE_FILE") or "").strip()
    usable = bool(cookie_file and os.path.isfile(cookie_file))
    logging.info("Instagram using_cookie_file=%s", str(usable).lower())
    if configured and not usable:
        detail = cookie_file or "<empty>"
        logging.warning("Instagram IG_COOKIE_FILE不存在或不是文件：%s；将不读取Edge/Chrome cookies数据库。", detail)
    return configured, cookie_file, usable


def build_instagram_ytdlp_commands(base_cmd, base_url):
    configured, cookie_file, usable = _instagram_cookie_config()
    if usable:
        return [(list(base_cmd) + ["--cookies", cookie_file, base_url], f"file:{cookie_file}")]
    if configured:
        return [(list(base_cmd) + [base_url], "none")]

    commands = []
    preferred_browser = str(os.getenv("YT_DLP_COOKIES_FROM_BROWSER") or "").strip()
    if preferred_browser:
        commands.append((list(base_cmd) + ["--cookies-from-browser", preferred_browser, base_url], f"browser:{preferred_browser}"))
    for browser in ("edge", "chrome"):
        mode = f"browser:{browser}"
        if not any(existing_mode == mode for _, existing_mode in commands):
            commands.append((list(base_cmd) + ["--cookies-from-browser", browser, base_url], mode))
    commands.append((list(base_cmd) + [base_url], "none"))
    return commands


def _save_instagram_debug(shortcode, raw_ytdlp, raw_html, candidates):
    debug_dir = Path(IG_DEBUG_DIR)
    debug_dir.mkdir(parents=True, exist_ok=True)
    paths = {
        "ytdlp": debug_dir / f"{shortcode}_ytdlp.json",
        "html": debug_dir / f"{shortcode}_page.html",
        "candidates": debug_dir / f"{shortcode}_media_candidates.json",
    }
    ytdlp_text = str(raw_ytdlp or "").strip()
    try:
        ytdlp_text = json.dumps(json.loads(ytdlp_text), ensure_ascii=False, indent=2)
    except Exception:
        ytdlp_text = json.dumps({"raw_output": ytdlp_text}, ensure_ascii=False, indent=2)
    paths["ytdlp"].write_text(ytdlp_text + "\n", encoding="utf-8")
    paths["html"].write_text(str(raw_html or ""), encoding="utf-8")
    paths["candidates"].write_text(json.dumps(candidates, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    rendered = {key: str(path.resolve()) for key, path in paths.items()}
    logging.warning("Instagram debug files ytdlp=%s html=%s media_candidates=%s", rendered["ytdlp"], rendered["html"], rendered["candidates"])
    return rendered


def _read_instagram_cookie_file(cookie_file):
    cookies = {}
    try:
        with open(cookie_file, "r", encoding="utf-8", errors="ignore") as stream:
            for raw_line in stream:
                line = raw_line.strip()
                if line.startswith("#HttpOnly_"):
                    line = line[len("#HttpOnly_"):]
                elif not line or line.startswith("#"):
                    continue
                parts = line.split("\t")
                if len(parts) >= 7:
                    name, value = parts[5].strip(), parts[6].strip()
                    if name:
                        cookies[name] = value
    except Exception as exc:
        logging.warning("Instagram cookie file read failed path=%s error=%s", cookie_file, exc)
    return cookies


def _instagram_shortcode_to_media_id(shortcode):
    alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_"
    value = 0
    try:
        for char in str(shortcode or ""):
            value = value * 64 + alphabet.index(char)
        return str(value) if value else ""
    except ValueError:
        return ""


def _instagram_doc_ids_from_html(page_html):
    configured = str(os.getenv("IG_GRAPHQL_DOC_ID") or "").strip()
    found = [configured] if configured.isdigit() else []
    text = str(page_html or "")
    patterns = (
        r'PolarisPostActionLoadPostQueryQuery.{0,1200}?["\'](?:id|doc_id)["\']\s*:\s*["\'](\d{8,})',
        r'["\']doc_id["\']\s*:\s*["\'](\d{8,})["\'].{0,500}?["\']shortcode["\']',
    )
    for pattern in patterns:
        for match in re.findall(pattern, text, flags=re.I | re.S):
            if match not in found:
                found.append(match)
            if len(found) >= 3:
                return found
    return found


def _instagram_api_headers(shortcode, cookies):
    cookie_header = "; ".join(f"{name}={value}" for name, value in cookies.items())
    return {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/126 Safari/537.36",
        "Referer": f"https://www.instagram.com/p/{shortcode}/",
        "X-IG-App-ID": INSTAGRAM_WEB_APP_ID,
        "X-CSRFToken": cookies.get("csrftoken", ""),
        "Cookie": cookie_header,
        "Accept": "application/json, text/plain, */*",
    }


def fetch_instagram_api_media(shortcode, cookie_file, page_html=""):
    cookies = _read_instagram_cookie_file(cookie_file)
    headers = _instagram_api_headers(shortcode, cookies)
    variables = json.dumps({"shortcode": shortcode, "child_comment_count": 0, "fetch_comment_count": 0, "parent_comment_count": 0, "has_threaded_comments": False}, separators=(",", ":"))
    graphql_endpoint = "https://www.instagram.com/graphql/query/"
    attempts = []
    for doc_id in _instagram_doc_ids_from_html(page_html):
        attempts.append((graphql_endpoint, {"doc_id": doc_id, "variables": variables}))
    attempts.append((graphql_endpoint, {"query_hash": INSTAGRAM_GRAPHQL_QUERY_HASH, "variables": variables}))
    media_id = _instagram_shortcode_to_media_id(shortcode)
    if media_id:
        attempts.append((f"https://www.instagram.com/api/v1/media/{media_id}/info/", None))

    best_items = []
    for endpoint, params in attempts:
        try:
            response = requests.get(endpoint, params=params, headers=headers, timeout=30)
            try:
                payload = response.json()
            except Exception:
                payload = {}
            response_keys = sorted(payload.keys()) if isinstance(payload, dict) else []
            items = extract_instagram_media_items_from_data(payload, log_items=False)
            image_count = sum(item.get("media_type") == "image" for item in items)
            video_count = sum(item.get("media_type") == "video" for item in items)
            logging.info(
                "Instagram api_endpoint=%s api_status_code=%s api_response_keys=%s api_extracted_count=%s api_image_count=%s api_video_count=%s",
                endpoint, response.status_code, response_keys, len(items), image_count, video_count,
            )
            if len(items) > len(best_items):
                best_items = items
        except Exception as exc:
            logging.warning("Instagram api_endpoint=%s api_status_code=error api_response_keys=[] api_extracted_count=0 api_image_count=0 api_video_count=0 error=%s", endpoint, exc)
    return best_items


def merge_instagram_media_items(ytdlp_items, api_items):
    ytdlp_videos = {int(item.get("index") or 0): item for item in ytdlp_items if item.get("media_type") == "video"}
    merged = []
    used_ytdlp_indexes = set()
    for api_item in sorted(api_items, key=lambda item: int(item.get("index") or 0)):
        index = int(api_item.get("index") or len(merged) + 1)
        if api_item.get("media_type") == "video" and index in ytdlp_videos:
            item = dict(ytdlp_videos[index])
            used_ytdlp_indexes.add(index)
        else:
            item = dict(api_item)
            item["source_field"] = item.get("source_field") or "Instagram API"
        item["index"] = index
        merged.append(item)
    for index, item in sorted(ytdlp_videos.items()):
        if index not in used_ytdlp_indexes and not any(int(value.get("index") or 0) == index for value in merged):
            merged.append(dict(item))

    deduped = []
    seen = set()
    for item in sorted(merged, key=lambda value: int(value.get("index") or 0)):
        key = _instagram_media_dedup_key(item.get("url"), item.get("media_id"))
        if key in seen:
            continue
        seen.add(key)
        deduped.append(item)
    logging.info("Instagram merged_media_count=%s", len(deduped))
    for item in deduped:
        logging.info(
            "Instagram merged item index=%s type=%s source=%s media_id=%s",
            item.get("index"), item.get("media_type"), item.get("source_field"), item.get("media_id"),
        )
    return deduped


def probe_instagram_sidecar_count(url: str):
    """Try to read the real number of images in an Instagram carousel.

    This uses yt-dlp when available on the user's PC. If Instagram blocks metadata
    or yt-dlp is unavailable, return None and the caller will use a safe fallback.
    """
    base_url = strip_instagram_img_index(url)
    configured, cookie_file, usable = _instagram_cookie_config()
    candidates = []
    for prefix in (["yt-dlp"], [sys.executable, "-m", "yt_dlp"]):
        cmd = prefix + ["--skip-download", "--dump-single-json", "--no-warnings"]
        if usable:
            cmd += ["--cookies", cookie_file]
        candidates.append(cmd + [base_url])

    for cmd in candidates:
        try:
            proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="ignore", timeout=35)
            if proc.returncode != 0 or not (proc.stdout or "").strip():
                continue
            data = json.loads(proc.stdout)
            entries = data.get("entries")
            if isinstance(entries, list) and entries:
                # For a carousel, yt-dlp normally returns each image/video as one entry.
                count = len([e for e in entries if e])
                if count > 1:
                    return count
            # Some extractors expose gallery metadata in different fields.
            for key in ("playlist_count", "n_entries", "count"):
                val = data.get(key)
                if isinstance(val, int) and val > 1:
                    return val
        except Exception:
            continue

    # 图片帖在部分 yt-dlp 版本会返回“There is no video”；再用 yt-dlp
    # 实际下载尝试统计图片文件，并按内容哈希去重。
    import tempfile
    with tempfile.TemporaryDirectory() as tmp:
        browsers = [""] if configured else ["", "edge", "chrome"]
        for browser in browsers:
            cmd = [
                sys.executable, "-m", "yt_dlp",
                "--skip-unavailable-fragments", "--no-abort-on-unavailable-fragment",
                "-o", os.path.join(tmp, "%(playlist_index)03d_%(id)s.%(ext)s"),
            ]
            if usable:
                cmd += ["--cookies", cookie_file]
            elif browser:
                cmd += ["--cookies-from-browser", browser]
            cmd.append(base_url)
            try:
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=45)
            except Exception:
                continue
            hashes = set()
            for root, _, files in os.walk(tmp):
                for name in files:
                    path = os.path.join(root, name)
                    if os.path.splitext(name)[1].lower() not in IMAGE_EXTS or not os.path.isfile(path):
                        continue
                    with open(path, "rb") as f:
                        hashes.add(hashlib.sha256(f.read()).hexdigest())
            if hashes:
                return len(hashes)
    return None

def extract_instagram_image_urls(url: str, expected_media_count=None):
    """yt-dlp 优先；失败后从主页面/embed 内嵌 JSON 提取全部 carousel 媒体。"""
    original_url = str(url or "").strip()
    base_url = normalize_instagram_url(original_url)
    user_agent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/126 Safari/537.36"
    base_cmd = [
        sys.executable, "-m", "yt_dlp", "--skip-download", "--dump-single-json", "--no-warnings",
        "--yes-playlist", "--retries", "3", "--fragment-retries", "3", "--user-agent", user_agent,
    ]
    commands = build_instagram_ytdlp_commands(base_cmd, base_url)

    try:
        version_proc = subprocess.run([sys.executable, "-m", "yt_dlp", "--version"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=10)
        yt_dlp_version = (version_proc.stdout or version_proc.stderr or "unknown").strip()
    except Exception as exc:
        yt_dlp_version = f"unknown ({exc})"
    errors = []
    best_items = []
    best_source = ""
    expected_media_count = expected_media_count or _instagram_expected_count_from_url(original_url)
    raw_ytdlp = ""
    raw_html = ""
    raw_entries_count = 0
    raw_null_entries = 0
    all_candidates = {"yt_dlp": [], "html_fallback": [], "api_fallback": [], "selected": []}
    logging.info("Instagram original_url=%s normalized_url=%s yt_dlp_version=%s", original_url, base_url, yt_dlp_version)

    for cmd, cookie_mode in commands:
        try:
            logging.info("Instagram yt-dlp cookies=%s", cookie_mode)
            proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="ignore", timeout=40)
            stdout_text = (proc.stdout or "").strip()
            try:
                data = json.loads(stdout_text) if stdout_text not in {"", "null"} else {}
            except Exception:
                data = {}
            entries = data.get("entries") if isinstance(data, dict) else None
            entries_count = len(entries) if isinstance(entries, list) else 0
            null_entries = sum(entry is None for entry in entries) if isinstance(entries, list) else 0
            if isinstance(data, dict):
                title = instagram_caption_title(data.get("description") or data.get("title"))
                if title:
                    _INSTAGRAM_TITLE_CACHE[base_url] = title
            media_items = extract_instagram_media_items_from_data(data, log_items=False)
            if not raw_ytdlp or len(media_items) > len(all_candidates["yt_dlp"]):
                raw_ytdlp = proc.stdout or ""
                all_candidates["yt_dlp"] = media_items
            if entries_count > raw_entries_count:
                raw_entries_count = entries_count
                raw_null_entries = null_entries
            logging.info(
                "Instagram yt-dlp_success=%s cookies=%s entries_count=%s extracted_media_count=%s error_detail=%s",
                proc.returncode == 0, cookie_mode, entries_count, len(media_items), (proc.stderr or "").strip(),
            )
            if len(media_items) > len(best_items):
                best_items = media_items
                best_source = f"yt-dlp:{cookie_mode}"
                if entries_count:
                    expected_media_count = max(expected_media_count or 0, entries_count)
            detail = (proc.stderr or "").strip() or f"yt-dlp returncode={proc.returncode}"
            if proc.returncode != 0 or not media_items:
                errors.append(f"cookies={cookie_mode}: {detail}")
        except Exception as exc:
            errors.append(f"cookies={cookie_mode}: {exc}")
            logging.warning("Instagram yt-dlp_success=False cookies=%s entries_count=0 extracted_media_count=0 error_detail=%s", cookie_mode, exc)

    fallback_best = []
    for page_url in (base_url, base_url.rstrip("/") + "/embed/captioned/"):
        try:
            res = requests.get(page_url, headers={"User-Agent": user_agent, "Accept-Language": "ja,en-US;q=0.9,en;q=0.8", "Referer": "https://www.instagram.com/"}, timeout=30)
            if not raw_html or page_url == base_url:
                raw_html = res.text
            res.raise_for_status()
            caption_match = re.search(
                r'"edge_media_to_caption"\s*:\s*\{"edges"\s*:\s*\[\{"node"\s*:\s*\{"text"\s*:\s*"((?:\\.|[^"])*)"',
                res.text, flags=re.I | re.S,
            )
            if caption_match:
                try:
                    caption = json.loads(f'"{caption_match.group(1)}"')
                except Exception:
                    caption = caption_match.group(1)
                title = instagram_caption_title(caption)
                if title:
                    _INSTAGRAM_TITLE_CACHE[base_url] = title
            found = extract_instagram_media_urls_from_html(res.text)
            logging.info("Instagram HTML_fallback_executed=True page=%s status=%s extracted_media_count=%s", page_url, res.status_code, len(found))
            if len(found) > len(fallback_best):
                fallback_best = found
                all_candidates["html_fallback"] = found
            if not found:
                errors.append(f"{page_url}: no display_url/thumbnail_src/video_url/sidecar media")
        except Exception as exc:
            errors.append(f"{page_url}: {exc}")
            logging.warning("Instagram HTML_fallback_executed=True page=%s extracted_media_count=0 error_detail=%s", page_url, exc)

    # yt-dlp 一旦返回媒体就作为权威结果；HTML 只在 yt-dlp 完全无结果时兜底。
    if fallback_best and not best_items:
        best_items = [
            {"index": index, "media_type": "video" if _INSTAGRAM_MEDIA_KIND_CACHE.get(media_url) == "视频" else "image", "source_field": "HTML fallback", "url": media_url, "media_id": ""}
            for index, media_url in enumerate(fallback_best, 1)
        ]
        best_source = "HTML fallback"
        expected_media_count = max(expected_media_count or 0, len(best_items))

    api_needed = bool(
        raw_entries_count >= 1
        and (raw_null_entries > 0 or len(best_items) < raw_entries_count or not any(item.get("media_type") == "image" for item in best_items))
    )
    logging.info("Instagram api_fallback_enabled=%s", str(api_needed).lower())
    if api_needed:
        _, api_cookie_file, api_cookie_usable = _instagram_cookie_config()
        api_items = fetch_instagram_api_media(_instagram_shortcode(base_url), api_cookie_file, raw_html) if api_cookie_usable else []
        all_candidates["api_fallback"] = api_items
        if api_items:
            best_items = merge_instagram_media_items(best_items, api_items)
            best_source = "yt-dlp+Instagram API"
            expected_media_count = max(expected_media_count or 0, raw_entries_count, len(api_items))
        elif raw_entries_count > len(best_items):
            logging.warning(IG_HIDDEN_IMAGE_HINT)

    if best_items:
        cookie_errors = [error for error in errors if "cookies=browser:" in error or "cookies=file:" in error]
        if best_source == "yt-dlp:none" and cookie_errors:
            logging.warning("Instagram cookies不可用，yt-dlp无登录结果可能不完整：%s", " | ".join(cookie_errors))
        for index, item in enumerate(best_items, 1):
            media_url = item["url"]
            _INSTAGRAM_MEDIA_KIND_CACHE[media_url] = "视频" if item["media_type"] == "video" else "图片"
            logging.info(
                "Instagram final item index=%s media_type=%s source=%s url=%s queued=True skipped=False downloaded=False skipped_reason= duplicate_of=",
                index, item["media_type"], item.get("source_field") or best_source, media_url[:80],
            )
        all_candidates["selected"] = best_items
        only_videos = all(item.get("media_type") == "video" for item in best_items)
        incomplete = bool((expected_media_count and len(best_items) < expected_media_count) or only_videos)
        if incomplete:
            debug_paths = _save_instagram_debug(_instagram_shortcode(base_url), raw_ytdlp, raw_html, all_candidates)
            logging.warning("%s debug_paths=%s", IG_INCOMPLETE_HINT, json.dumps(debug_paths, ensure_ascii=False))
        logging.info(
            "Instagram normalized_url=%s expected_media_count=%s extracted_media_count=%s queued_media_count=%s downloaded_media_count=0 skipped_media_count=0 source=%s skipped_reasons={} error_detail=%s",
            base_url, expected_media_count if expected_media_count is not None else "unknown", len(best_items), len(best_items), best_source, " | ".join(errors),
        )
        return [item["url"] for item in best_items]

    logging.error(
        "Instagram original_url=%s normalized_url=%s detected_media_count=0 downloaded_media_count=0 yt_dlp_version=%s error_detail=%s",
        original_url, base_url, yt_dlp_version, " | ".join(errors),
    )
    debug_paths = _save_instagram_debug(_instagram_shortcode(base_url), raw_ytdlp, raw_html, all_candidates)
    logging.error("%s debug_paths=%s", IG_INCOMPLETE_HINT, json.dumps(debug_paths, ensure_ascii=False))
    return []


def expand_instagram_image_items(items, category: str):
    """Instagram multi-image post compatibility.

    Correct behavior: ignore img_index as a count. Instead, try to detect the
    real carousel length with yt-dlp, then create img_index=1..real_count tasks.
    If detection fails, fall back to the provided img_index so existing behavior
    is preserved and no unrelated features are changed.
    """
    out = []
    seen_posts = set()
    cat = str(category or "")
    expected_by_post = {}
    for source_item in items or []:
        source_url = str(source_item.get("url") or "").strip()
        if is_instagram_post_url(source_url):
            post_url = normalize_instagram_url(source_url)
            hint = _instagram_expected_count_from_url(source_url)
            if hint:
                expected_by_post[post_url] = max(expected_by_post.get(post_url, 0), hint)
    for item in items or []:
        url = str(item.get("url") or "").strip()
        title = str(item.get("title") or "").strip()
        if cat == "线上图片" and is_instagram_post_url(url):
            base_url = normalize_instagram_url(url)
            if base_url in seen_posts:
                continue
            seen_posts.add(base_url)
            image_urls = extract_instagram_image_urls(base_url, expected_media_count=expected_by_post.get(base_url))
            base_title = title or _INSTAGRAM_TITLE_CACHE.get(base_url) or instagram_shortcode_title(base_url)
            if image_urls:
                total = len(image_urls)
                for i, image_url in enumerate(image_urls, 1):
                    out.append({
                        "url": image_url,
                        "title": f"{base_title} {i:02d}_{total:02d}",
                        "source_url": item.get("source_url") or base_url,
                        "media_kind": _INSTAGRAM_MEDIA_KIND_CACHE.get(image_url) or guess_kind_from_url_or_file(image_url),
                    })
                continue
            item = dict(item)
            item["url"] = base_url
        out.append(item)
    return out


def expand_online_page_image_items(items, category: str):
    """Rakuten 多图实验；默认关闭，避免普通商品页误展开几十个任务。"""
    if str(category or "").strip() != "线上图片":
        return items
    out = []
    for item in items or []:
        url = str(item.get("url") or "").strip()
        title = str(item.get("title") or "").strip()
        if (
            not ENABLE_RAKUTEN_MULTI_IMAGE
            or "rakuten" not in url.lower()
            or not url
            or is_instagram_post_url(url)
            or os.path.splitext(urlparse(url).path)[1].lower() in IMAGE_EXTS
        ):
            out.append(item)
            continue
        try:
            image_urls = extract_image_urls_from_page(url, limit=60)
        except Exception:
            image_urls = []
        blocked = ("banner", "logo", "ranking", "rank", "review", "coupon", "recommend")
        image_urls = [u for u in image_urls if not any(word in u.lower() for word in blocked)]
        image_urls = image_urls[:RAKUTEN_MULTI_IMAGE_LIMIT]
        if len(image_urls) <= 1:
            out.append(item)
            continue
        total = len(image_urls)
        for index, image_url in enumerate(image_urls, 1):
            out.append({
                "url": image_url,
                "title": f"{title} {index:02d}/{total:02d}".strip(),
                "source_url": item.get("source_url") or url,
            })
    return out


def get_waiting_image_tasks(limit=IMAGE_BATCH_LIMIT):
    """一次取多个等待中的图片任务。视频不合并，避免 FFmpeg 多开。"""
    with db_connect() as conn:
        rows = conn.execute(
            "SELECT * FROM tasks WHERE status='等待中' AND media_kind='图片' ORDER BY id ASC LIMIT ?",
            (int(limit),)
        ).fetchall()
        return [dict(r) for r in rows]

def db_connect():
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.row_factory = sqlite3.Row
    return conn

# =========================
# DB
# =========================
def init_db():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    with db_connect() as conn:
        conn.execute("""
        CREATE TABLE IF NOT EXISTS tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            batch_id TEXT,
            category TEXT,
            media_kind TEXT,
            source_type TEXT,
            source TEXT,
            source_url TEXT,
            product_name_input TEXT,
            product_name_detected TEXT,
            status TEXT,
            error TEXT,
            created_at TEXT,
            started_at TEXT,
            finished_at TEXT,
            crf TEXT,
            preset TEXT,
            note TEXT,
            history_seq TEXT,
            history_task_id TEXT,
            import_key TEXT,
            output_json TEXT,
            thumbnail_path TEXT
        )
        """)

        # 兼容旧库：缺列自动补。
        # 注意：SQLite 不允许 ALTER TABLE ADD COLUMN xxx UNIQUE，
        # 所以 import_key 先普通补 TEXT，再单独建索引。
        cols = {r["name"] for r in conn.execute("PRAGMA table_info(tasks)").fetchall()}
        missing_cols = {
            "batch_id": "TEXT",
            "category": "TEXT",
            "media_kind": "TEXT",
            "source_type": "TEXT",
            "source": "TEXT",
            "source_url": "TEXT",
            "product_name_input": "TEXT",
            "product_name_detected": "TEXT",
            "status": "TEXT",
            "error": "TEXT",
            "created_at": "TEXT",
            "started_at": "TEXT",
            "finished_at": "TEXT",
            "crf": "TEXT",
            "preset": "TEXT",
            "note": "TEXT",
            "history_seq": "TEXT",
            "history_task_id": "TEXT",
            "import_key": "TEXT",
            "output_json": "TEXT",
            "thumbnail_path": "TEXT",
        }
        for col, typ in missing_cols.items():
            if col not in cols:
                try:
                    conn.execute(f"ALTER TABLE tasks ADD COLUMN {col} {typ}")
                except sqlite3.OperationalError:
                    pass

        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_status ON tasks(status)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_created ON tasks(created_at)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_product ON tasks(product_name_detected, product_name_input)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_import_key ON tasks(import_key)")
        conn.execute("""
        CREATE TABLE IF NOT EXISTS receipts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            file_path TEXT,
            preprocessed_image_path TEXT,
            uploaded_at TEXT,
            purchased_at TEXT,
            store_name TEXT,
            store_branch TEXT,
            cashier_name TEXT,
            receipt_number TEXT,
            payment_method TEXT,
            subtotal_amount REAL,
            tax_amount REAL,
            tax_free_amount REAL,
            discount_amount REAL,
            points_used REAL,
            points_earned REAL,
            points_balance REAL,
            paid_amount REAL,
            change_amount REAL,
            raw_ocr_text TEXT,
            created_at TEXT,
            updated_at TEXT
        )
        """)
        conn.execute("""
        CREATE TABLE IF NOT EXISTS receipt_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            receipt_id INTEGER NOT NULL,
            barcode TEXT,
            product_name_ja TEXT,
            product_name_cn TEXT,
            quantity REAL,
            unit_price REAL,
            total_price REAL,
            tax_rate REAL,
            is_tax_free INTEGER DEFAULT 0,
            category TEXT,
            created_at TEXT,
            FOREIGN KEY(receipt_id) REFERENCES receipts(id)
        )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_receipts_dates ON receipts(purchased_at, uploaded_at)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_receipts_store ON receipts(store_name, store_branch)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_receipt_items_receipt ON receipt_items(receipt_id)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_receipt_items_product ON receipt_items(product_name_ja, product_name_cn)")
        receipt_cols = {r["name"] for r in conn.execute("PRAGMA table_info(receipts)").fetchall()}
        if "preprocessed_image_path" not in receipt_cols:
            conn.execute("ALTER TABLE receipts ADD COLUMN preprocessed_image_path TEXT")
        conn.commit()

def create_task(category, media_kind, source_type, source, product_name="", crf="", preset="", note="", batch_id=None, source_url=""):
    init_db()
    batch_id = batch_id or uuid.uuid4().hex[:10]
    category = normalize_category(category, media_kind, source)
    with db_connect() as conn:
        cur = conn.execute("""
        INSERT INTO tasks
        (batch_id, category, media_kind, source_type, source, source_url, product_name_input, product_name_detected,
         status, error, created_at, started_at, finished_at, crf, preset, note, history_seq, history_task_id, import_key, output_json, thumbnail_path)
        VALUES (?, ?, ?, ?, ?, ?, ?, '', '等待中', '', ?, '', '', ?, ?, ?, '', '', NULL, '{}', '')
        """, (batch_id, category, media_kind, source_type, source, source_url or (source if is_url(source) else ""), product_name, now_str(), crf, preset, note))
        conn.commit()
        return cur.lastrowid

def update_task(task_id, **kwargs):
    if not kwargs:
        return
    keys = list(kwargs.keys())
    values = [kwargs[k] for k in keys]
    sql = "UPDATE tasks SET " + ", ".join([f"{k}=?" for k in keys]) + " WHERE id=?"
    with db_connect() as conn:
        conn.execute(sql, values + [task_id])
        conn.commit()

def _normalized_file_path(value):
    try:
        return os.path.normcase(os.path.realpath(os.path.abspath(physical_path(value))))
    except Exception:
        return ""

def _path_is_within(path, root):
    try:
        return os.path.commonpath([path, root]) == root
    except (ValueError, OSError):
        return False

def _task_file_candidates(task):
    candidates = []
    source = str(task.get("source") or "").strip()
    if source and not is_url(source):
        candidates.append(("source", source))
    try:
        outputs = json.loads(task.get("output_json") or "{}")
    except Exception:
        outputs = {}
    if isinstance(outputs, dict):
        for key, value in outputs.items():
            if value:
                candidates.append((f"output_json:{key}", str(value)))
    thumbnail = str(task.get("thumbnail_path") or "").strip()
    if thumbnail:
        candidates.append(("thumbnail_path", thumbnail))
    return candidates

def _paths_used_by_other_tasks(task_id):
    used = set()
    conn = db_connect()
    try:
        rows = conn.execute(
            "SELECT source, source_type, output_json, thumbnail_path FROM tasks WHERE id<>? AND status<>'已删除'",
            (int(task_id),),
        ).fetchall()
    finally:
        conn.close()
    for row in rows:
        task = dict(row)
        for _, value in _task_file_candidates(task):
            normalized = _normalized_file_path(value)
            if normalized:
                used.add(normalized)
    return used

def soft_delete_task(task_id):
    """把任务明确记录的文件移入回收站，并将 DB 记录标记为已删除。"""
    init_db()
    conn = db_connect()
    try:
        row = conn.execute("SELECT * FROM tasks WHERE id=?", (int(task_id),)).fetchone()
    finally:
        conn.close()
    if not row:
        return {"ok": False, "error": "任务不存在"}

    task = dict(row)
    if str(task.get("status") or "") == "已删除":
        return {"ok": False, "error": "任务已经删除"}
    if str(task.get("status") or "") == "处理中":
        return {"ok": False, "error": "任务正在处理中，请处理完成后再删除"}

    deleted_at = datetime.now()
    folder_name = f"{deleted_at.strftime('%Y%m%d_%H%M%S')}_任务{int(task_id)}"
    recycle_task_dir = os.path.join(RECYCLE_DIR, folder_name)
    suffix = 1
    while os.path.exists(recycle_task_dir):
        recycle_task_dir = os.path.join(RECYCLE_DIR, f"{folder_name}_{suffix}")
        suffix += 1
    files_dir = os.path.join(recycle_task_dir, "files")
    try:
        os.makedirs(files_dir, exist_ok=True)
    except Exception as exc:
        return {"ok": False, "error": f"无法创建回收站目录：{exc}"}

    allowed_roots = {
        _normalized_file_path(SYNC_OUTPUT_DIR),
        _normalized_file_path(os.path.join(PROJECT_ROOT, "media_project")),
        _normalized_file_path(WEB_DATA_DIR),
        _normalized_file_path(THUMB_DIR),
        _normalized_file_path(ZIP_DIR),
    }
    allowed_roots.discard("")
    recycle_root = _normalized_file_path(RECYCLE_DIR)
    shared_paths = _paths_used_by_other_tasks(task_id)
    seen = set()
    moved = []
    skipped = []
    errors = []

    for field, value in _task_file_candidates(task):
        try:
            actual_path = os.path.abspath(physical_path(value)) if value else ""
        except Exception:
            actual_path = ""
        normalized = _normalized_file_path(value)
        item = {"field": field, "original": str(value)}
        if not normalized or normalized in seen:
            item["reason"] = "重复或无效路径"
            skipped.append(item)
            continue
        seen.add(normalized)
        if recycle_root and _path_is_within(normalized, recycle_root):
            item["reason"] = "路径已在回收站"
            skipped.append(item)
            continue
        if not any(_path_is_within(normalized, root) for root in allowed_roots):
            item["reason"] = "路径不在允许目录"
            skipped.append(item)
            continue
        if normalized in shared_paths:
            item["reason"] = "仍被其他任务引用"
            skipped.append(item)
            continue
        if actual_path and os.path.islink(actual_path):
            item["reason"] = "符号链接不允许移动"
            skipped.append(item)
            continue
        try:
            is_file = bool(actual_path) and os.path.isfile(actual_path)
        except (OSError, ValueError):
            is_file = False
        if not is_file:
            item["reason"] = "文件不存在或不是普通文件"
            skipped.append(item)
            continue

        basename = safe_filename(os.path.basename(actual_path), default=f"task_{task_id}")
        destination = os.path.join(files_dir, f"{len(moved) + 1:03d}_{basename}")
        try:
            shutil.move(actual_path, destination)
            item["recycled"] = destination
            moved.append(item)
        except Exception as exc:
            item["error"] = str(exc)
            errors.append(item)

    manifest = {
        "task_id": int(task_id),
        "batch_id": task.get("batch_id") or "",
        "product_name": task.get("product_name_detected") or task.get("product_name_input") or "",
        "deleted_at": deleted_at.strftime("%Y-%m-%d %H:%M:%S"),
        "recycle_dir": recycle_task_dir,
        "moved": moved,
        "skipped": skipped,
        "errors": errors,
    }
    manifest_path = os.path.join(recycle_task_dir, "delete_manifest.json")
    try:
        with open(manifest_path, "w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=2)
    except Exception as exc:
        errors.append({"field": "delete_manifest.json", "error": str(exc)})

    summary = (
        f"删除时间：{manifest['deleted_at']} | 回收站：{recycle_task_dir} | "
        f"移动文件：{len(moved)} | 跳过文件：{len(skipped)} | 失败文件：{len(errors)}"
    )
    old_note = str(task.get("note") or "").strip()
    update_task(
        task_id,
        status="已删除",
        error=("删除文件失败：" + "; ".join(x.get("error", "") for x in errors))[:3000] if errors else "",
        note=(old_note + " | " if old_note else "") + summary,
        finished_at=now_str(),
    )
    return {
        "ok": True,
        "task_id": int(task_id),
        "recycle_dir": recycle_task_dir,
        "moved": len(moved),
        "skipped": len(skipped),
        "failed": len(errors),
    }

def _safe_trash_entry(entry_name):
    name = os.path.basename(str(entry_name or "").strip())
    if not re.fullmatch(r"\d{8}_\d{6}_任务\d+(?:_\d+)?", name):
        return ""
    root = _normalized_file_path(RECYCLE_DIR)
    target = _normalized_file_path(os.path.join(RECYCLE_DIR, name))
    if not root or not target or os.path.dirname(target) != root:
        return ""
    return target

def list_trash_entries():
    os.makedirs(RECYCLE_DIR, exist_ok=True)
    entries = []
    for name in sorted(os.listdir(RECYCLE_DIR), reverse=True):
        path = _safe_trash_entry(name)
        if not path or not os.path.isdir(path) or os.path.islink(path):
            continue
        manifest_path = os.path.join(path, "delete_manifest.json")
        manifest = {}
        try:
            with open(manifest_path, "r", encoding="utf-8") as f:
                manifest = json.load(f)
        except Exception:
            pass
        entries.append({
            "name": name,
            "path": path,
            "manifest": manifest,
            "mtime": datetime.fromtimestamp(os.path.getmtime(path)),
        })
    return entries

def permanently_delete_trash_entry(entry_name):
    path = _safe_trash_entry(entry_name)
    if not path or not os.path.isdir(path) or os.path.islink(path):
        return False, "回收站记录不存在或路径不安全"
    shutil.rmtree(path)
    return True, "已永久清理回收站记录"

def cleanup_old_trash(days=7):
    cutoff = datetime.now().timestamp() - max(1, int(days)) * 86400
    removed = 0
    failed = []
    for entry in list_trash_entries():
        if entry["mtime"].timestamp() >= cutoff:
            continue
        try:
            shutil.rmtree(entry["path"])
            removed += 1
        except Exception as exc:
            failed.append(f"{entry['name']}: {exc}")
    return removed, failed

def get_next_waiting_task():
    with db_connect() as conn:
        row = conn.execute("SELECT * FROM tasks WHERE status='等待中' ORDER BY id ASC LIMIT 1").fetchone()
        return dict(row) if row else None

def query_tasks(q="", status="", category="", limit=80, only_active=False):
    init_db()
    where = ["COALESCE(status,'')<>'已删除'"]
    args = []
    if only_active:
        where.append("status IN ('等待中','处理中','失败')")
    if q:
        like = f"%{q}%"
        where.append("(product_name_input LIKE ? OR product_name_detected LIKE ? OR source LIKE ? OR history_seq LIKE ? OR history_task_id LIKE ? OR note LIKE ?)")
        args += [like, like, like, like, like, like]
    if status:
        where.append("status=?")
        args.append(status)
    if category:
        where.append("category=?")
        args.append(category)
    sql = "SELECT * FROM tasks"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY id DESC LIMIT ?"
    args.append(int(limit))
    with db_connect() as conn:
        return [dict(r) for r in conn.execute(sql, args).fetchall()]

def task_counts():
    init_db()
    with db_connect() as conn:
        rows = conn.execute("SELECT status, COUNT(*) c FROM tasks GROUP BY status").fetchall()
        d = {r["status"]: r["c"] for r in rows}
    return {s: d.get(s, 0) for s in ["等待中", "处理中", "已完成", "失败"]}

# =========================
# Excel桥接
# =========================
def get_header_map(ws):
    return {str(ws.cell(row=1, column=c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(row=1, column=c).value}

def ensure_task_excel():
    os.makedirs(os.path.dirname(TASK_EXCEL), exist_ok=True)
    if os.path.exists(TASK_EXCEL):
        wb = load_workbook(TASK_EXCEL)
        try:
            ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
            ws.title = SHEET_NAME
            hm = get_header_map(ws)
            for hh in TASK_HEADERS:
                if hh not in hm:
                    ws.cell(row=1, column=ws.max_column + 1, value=hh)
            wb.save(TASK_EXCEL)
        finally:
            wb.close()
        return
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    for i, hh in enumerate(TASK_HEADERS, start=1):
        ws.cell(row=1, column=i, value=hh)
    wb.save(TASK_EXCEL)
    wb.close()

def clear_task_excel_and_write_one(task):
    ensure_task_excel()
    wb = load_workbook(TASK_EXCEL)
    try:
        ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
        hm = get_header_map(ws)
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        source = task["source"]
        source_type = task["source_type"]
        media_kind = task["media_kind"]
        data = {
            "日期": today_cn(),
            "任务分类": task["category"],
            "图片/视频分量": media_kind,
            "原视频链接": source if (source_type == "url" and media_kind == "视频") else "",
            "图片链接": source if (source_type == "url" and media_kind == "图片") else "",
            "本地图片路径": source if source_type == "file" else "",
            "商品名": task.get("product_name_input") or "",
            "是否去除已有水印": "",
            "是否重新处理": "",
            "crf": task.get("crf") or "",
            "preset": task.get("preset") or "",
            "备注": f"DB任务ID:{task['id']} {task.get('note') or ''}".strip(),
            "处理状态": "未处理",
        }
        for k, v in data.items():
            if k in hm:
                ws.cell(row=2, column=hm[k], value=v)
        wb.save(TASK_EXCEL)
    finally:
        wb.close()


def clear_task_excel_and_write_many(tasks):
    """把多个图片任务一次写入 Excel，让核心处理程序一次性处理，减少反复启动时间。"""
    ensure_task_excel()
    wb = load_workbook(TASK_EXCEL)
    try:
        ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
        hm = get_header_map(ws)
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)

        for row_index, task in enumerate(tasks, start=2):
            source = task["source"]
            source_type = task["source_type"]
            media_kind = task["media_kind"]
            data = {
                "日期": today_cn(),
                "任务分类": task["category"],
                "图片/视频分量": media_kind,
                "原视频链接": source if (source_type == "url" and media_kind == "视频") else "",
                "图片链接": source if (source_type == "url" and media_kind == "图片") else "",
                "本地图片路径": source if source_type == "file" else "",
                "商品名": task.get("product_name_input") or "",
                "是否去除已有水印": "",
                "是否重新处理": "",
                "crf": task.get("crf") or "",
                "preset": task.get("preset") or "",
                "备注": f"DB任务ID:{task['id']} {task.get('note') or ''}".strip(),
                "处理状态": "未处理",
            }
            for k, v in data.items():
                if k in hm:
                    ws.cell(row=row_index, column=hm[k], value=v)
        wb.save(TASK_EXCEL)
    finally:
        wb.close()

def safe_load_workbook_retry(path, read_only=True, data_only=True, retries=10, delay=0.45):
    last = None
    for _ in range(retries):
        try:
            return load_workbook(path, read_only=read_only, data_only=data_only)
        except (zipfile.BadZipFile, PermissionError, OSError) as e:
            last = e
            time.sleep(delay)
    raise last

def read_history_all():
    if not os.path.exists(HISTORY_EXCEL):
        return []
    wb = safe_load_workbook_retry(HISTORY_EXCEL, read_only=True, data_only=True)
    try:
        ws = wb[HISTORY_SHEET_NAME] if HISTORY_SHEET_NAME in wb.sheetnames else wb.active
        it = ws.iter_rows(values_only=True)
        try:
            headers = [str(x or "").strip() for x in next(it)]
        except StopIteration:
            return []
        rows = []
        for row in it:
            item = {headers[i]: row[i] for i in range(min(len(headers), len(row))) if headers[i]}
            if any(item.values()):
                rows.append(item)
        return rows
    finally:
        wb.close()

def collect_outputs_from_history(row):
    outputs = {}
    # 以前只收固定几列，导致 9:16 / 3:4 等新规格视频没有进入数据库。
    # 现在扫描历史Excel里所有“成品图片/成品视频/文案”的路径列。
    for k, p in (row or {}).items():
        if not is_history_output_path_key(k):
            continue
        if p and isinstance(p, str) and path_exists(p):
            outputs[str(k)] = p
    return outputs

def refresh_task_outputs_from_history(task):
    """保存前兜底刷新输出路径。
    老任务如果 output_json 里没有 9:16/3:4，但历史Excel里有，可以在保存时自动补上。
    """
    try:
        current = json.loads(task.get("output_json") or "{}")
    except Exception:
        current = {}
    marker = f"DB任务ID:{task.get('id')}"
    seq = str(task.get("history_seq") or "").strip()
    hist_task_id = str(task.get("history_task_id") or "").strip()
    found = None
    try:
        rows = read_history_all()
    except Exception:
        rows = []
    for row in reversed(rows):
        if marker and marker in str(row.get("备注") or ""):
            found = row
            break
        if hist_task_id and hist_task_id == str(row.get("task_id") or "").strip():
            found = row
            break
        if seq and seq == str(row.get("seq") or "").strip():
            found = row
            break
    if not found:
        return current
    latest = collect_outputs_from_history(found)
    merged = dict(current)
    changed = False
    for k, v in latest.items():
        if k not in merged or not path_exists(merged.get(k)):
            merged[k] = v
            changed = True
    if changed:
        try:
            thumb_path = task.get("thumbnail_path") or ""
            if not thumb_path or not path_exists(thumb_path):
                thumb_path = make_task_thumbnail(task.get("id"), merged)
            update_task(task.get("id"), output_json=json.dumps(merged, ensure_ascii=False), thumbnail_path=thumb_path or task.get("thumbnail_path") or "")
        except Exception:
            pass
    return merged

def choose_preview_source(outputs: dict):
    """从输出文件里选择一个可用于缩略图的源文件。"""
    prefer = [
        "成品图片路径（无水印）", "成品图片路径（chibakanna）", "成品图片路径（招财猫）", "成品图片路径（原图）",
        "成品视频路径（无水印）", "成品视频路径（chibakanna）", "成品视频路径（招财猫）", "成品视频路径（原视频）",
    ]
    for k in prefer:
        p = outputs.get(k)
        if p and path_exists(p):
            return p
    for p in outputs.values():
        if p and path_exists(p):
            return p
    return ""

def is_image_file(path):
    return os.path.splitext(str(path or "").lower())[1] in IMAGE_EXTS

def is_video_file(path):
    return os.path.splitext(str(path or "").lower())[1] in VIDEO_EXTS

def run_cmd_quiet(cmd):
    return subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="ignore")

def make_image_thumbnail(src, out_path, size=360):
    from PIL import Image, ImageOps
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    with Image.open(src) as img:
        img = ImageOps.exif_transpose(img).convert("RGB")
        img.thumbnail((size, size), Image.Resampling.LANCZOS)
        canvas = Image.new("RGB", (size, size), (248, 248, 248))
        x = (size - img.width) // 2
        y = (size - img.height) // 2
        canvas.paste(img, (x, y))
        canvas.save(out_path, format="JPEG", quality=82, optimize=True)
    return out_path

def ffprobe_duration(path):
    try:
        proc = run_cmd_quiet(["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "default=nk=1:nw=1", path])
        return max(0.0, float((proc.stdout or "0").strip() or 0))
    except Exception:
        return 0.0

def frame_score(image_path):
    """简单打分：避开黑屏/纯色/模糊，优先清晰和信息量高的帧。"""
    try:
        from PIL import Image, ImageStat, ImageFilter
        with Image.open(image_path) as img:
            img = img.convert("RGB").resize((180, 180))
            stat = ImageStat.Stat(img)
            brightness = sum(stat.mean) / 3
            color_var = sum(stat.var) / 3
            gray = img.convert("L")
            edges = gray.filter(ImageFilter.FIND_EDGES)
            edge_mean = ImageStat.Stat(edges).mean[0]
            # 过暗/过亮扣分，颜色变化和边缘多加分
            score = color_var * 0.03 + edge_mean * 2.0 - abs(brightness - 135) * 0.45
            return score
    except Exception:
        return -999999

def make_video_thumbnail(src, out_path, task_id="", size=360):
    """抽取 5 个候选帧，自动选清晰、非黑屏的一张做网页缩略图。"""
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    duration = ffprobe_duration(src)
    if duration <= 0:
        points = [1.0]
    elif duration < 5:
        points = [max(0.2, duration * 0.45)]
    else:
        ratios = [0.12, 0.25, 0.42, 0.60, 0.78]
        points = [min(max(0.5, duration * r), max(0.5, duration - 0.5)) for r in ratios]
    tmp_dir = os.path.join(THUMB_DIR, "_tmp")
    os.makedirs(tmp_dir, exist_ok=True)
    candidates = []
    for idx, sec in enumerate(points):
        fp = os.path.join(tmp_dir, f"frame_{task_id or uuid.uuid4().hex}_{idx}.jpg")
        cmd = ["ffmpeg", "-y", "-ss", str(round(sec, 2)), "-i", src, "-frames:v", "1", "-q:v", "3", fp]
        proc = run_cmd_quiet(cmd)
        if os.path.exists(fp) and os.path.getsize(fp) > 0:
            candidates.append(fp)
    if not candidates:
        return ""
    best = max(candidates, key=frame_score)
    make_image_thumbnail(best, out_path, size=size)
    for fp in candidates:
        try:
            os.remove(fp)
        except Exception:
            pass
    return out_path

def make_task_thumbnail(task_id, outputs):
    src = choose_preview_source(outputs)
    if not src:
        return ""
    real_src = physical_path(src)
    out_path = os.path.join(THUMB_DIR, f"task_{task_id}.jpg")
    try:
        if is_image_file(real_src):
            return make_image_thumbnail(real_src, out_path)
        if is_video_file(real_src):
            return make_video_thumbnail(real_src, out_path, task_id=str(task_id))
    except Exception as e:
        print(f"缩略图生成失败 task={task_id}: {e}")
    return ""

def find_latest_history_for_db_task(task_id, before_count=0):
    rows = read_history_all()
    new_rows = rows[before_count:] if before_count and len(rows) >= before_count else rows
    marker = f"DB任务ID:{task_id}"
    for row in reversed(new_rows):
        if marker in str(row.get("备注") or ""):
            return row
    return new_rows[-1] if new_rows else (rows[-1] if rows else None)

# =========================
# 导入历史Excel
# =========================
def make_import_key(row):
    task_id = str(row.get("task_id") or "").strip()
    seq = str(row.get("seq") or "").strip()
    if task_id or seq:
        return f"hist|{task_id}|{seq}"
    product = str(row.get("识别商品名") or row.get("商品名") or "").strip()
    source = str(row.get("原视频链接") or row.get("图片链接") or row.get("本地图片路径") or row.get("原视频路径") or row.get("原图片路径") or "").strip()
    t = str(row.get("最后处理时间") or row.get("Excel录入时间") or "").strip()
    return f"hist|{product}|{source}|{t}"

def infer_media_kind_from_history(row):
    if row.get("成品视频路径（原视频）") or row.get("原视频路径"):
        return "视频"
    if row.get("成品图片路径（原图）") or row.get("原图片路径"):
        return "图片"
    return str(row.get("图片/视频分量") or "").strip() or "视频"

def import_history_excel():
    init_db()
    rows = read_history_all()
    added = 0
    skipped = 0
    with db_connect() as conn:
        for row in rows:
            key = make_import_key(row)
            exists = conn.execute("SELECT id FROM tasks WHERE import_key=?", (key,)).fetchone()
            if exists:
                skipped += 1
                continue
            outputs = collect_outputs_from_history(row)
            thumb_path = make_task_thumbnail(f"hist_{added+1}", outputs) if outputs else ""
            product = str(row.get("识别商品名") or row.get("商品名") or row.get("标题") or "").strip()
            category = str(row.get("任务分类") or row.get("输出大分类") or "").strip() or "历史导入"
            media_kind = infer_media_kind_from_history(row)
            source = str(row.get("原视频链接") or row.get("图片链接") or row.get("本地图片路径") or row.get("原视频路径") or row.get("原图片路径") or "").strip()
            status = str(row.get("处理状态") or "").strip() or "已完成"
            if status not in ["已完成", "失败"]:
                status = "已完成" if outputs else status
            conn.execute("""
            INSERT INTO tasks
            (batch_id, category, media_kind, source_type, source, product_name_input, product_name_detected,
             status, error, created_at, started_at, finished_at, crf, preset, note, history_seq, history_task_id,
             import_key, output_json, thumbnail_path)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?, '', '', ?, ?, ?, ?, ?, ?)
            """, (
                "历史导入",
                category,
                media_kind,
                "history",
                source,
                str(row.get("商品名") or ""),
                product,
                status,
                str(row.get("失败原因") or ""),
                str(row.get("Excel录入时间") or row.get("日期") or now_str()),
                str(row.get("最后处理时间") or ""),
                "从历史Excel导入",
                str(row.get("seq") or ""),
                str(row.get("task_id") or ""),
                key,
                json.dumps(outputs, ensure_ascii=False),
                thumb_path,
            ))
            added += 1
        conn.commit()
    return added, skipped

# =========================
# Worker
# =========================
def run_processor_for_task(task):
    before_count = len(read_history_all()) if os.path.exists(HISTORY_EXCEL) else 0
    clear_task_excel_and_write_one(task)
    if not os.path.exists(PROCESSOR_SCRIPT):
        raise FileNotFoundError(f"找不到处理程序：{PROCESSOR_SCRIPT}")
    env = os.environ.copy()
    env["MEDIA_WEB_MODE"] = "1"

    try:
        proc = subprocess.run(
            [sys.executable, PROCESSOR_SCRIPT],
            cwd=os.path.dirname(PROCESSOR_SCRIPT),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            env=env,
            timeout=PROCESS_TIMEOUT_SECONDS,
        )
    except subprocess.TimeoutExpired as e:
        out = (e.stdout or "") if isinstance(e.stdout, str) else ""
        err = (e.stderr or "") if isinstance(e.stderr, str) else ""
        log_tail = (out[-2000:] + "\n" + err[-2000:]).strip()
        raise RuntimeError(f"处理超过10分钟，已自动跳过。{log_tail}")

    log_tail = ((proc.stdout or "")[-4000:] + "\n" + (proc.stderr or "")[-4000:]).strip()
    if proc.returncode != 0:
        raise RuntimeError(log_tail or "处理程序返回失败")
    hist = find_latest_history_for_db_task(task["id"], before_count=before_count)
    if not hist:
        raise RuntimeError("处理完成，但没有在历史Excel中找到结果。")
    outputs = collect_outputs_from_history(hist)
    product = hist.get("识别商品名") or hist.get("商品名") or task.get("product_name_input") or ""
    thumb_path = make_task_thumbnail(task["id"], outputs)
    update_task(
        task["id"],
        status="已完成",
        error="",
        finished_at=now_str(),
        product_name_detected=product,
        history_seq=str(hist.get("seq") or ""),
        history_task_id=str(hist.get("task_id") or ""),
        output_json=json.dumps(outputs, ensure_ascii=False),
        thumbnail_path=thumb_path,
    )


def run_processor_for_tasks_batch(tasks):
    """批量图片任务：一次写 Excel、一次启动处理程序，再按 DB任务ID 回填每条任务。"""
    if not tasks:
        return 0
    before_count = len(read_history_all()) if os.path.exists(HISTORY_EXCEL) else 0
    clear_task_excel_and_write_many(tasks)
    if not os.path.exists(PROCESSOR_SCRIPT):
        raise FileNotFoundError(f"找不到处理程序：{PROCESSOR_SCRIPT}")

    env = os.environ.copy()
    env["MEDIA_WEB_MODE"] = "1"
    try:
        proc = subprocess.run(
            [sys.executable, PROCESSOR_SCRIPT],
            cwd=os.path.dirname(PROCESSOR_SCRIPT),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            env=env,
            timeout=PROCESS_TIMEOUT_SECONDS,
        )
    except subprocess.TimeoutExpired as e:
        out = (e.stdout or "") if isinstance(e.stdout, str) else ""
        err = (e.stderr or "") if isinstance(e.stderr, str) else ""
        log_tail = (out[-2000:] + "\n" + err[-2000:]).strip()
        raise RuntimeError(f"批量图片处理超过10分钟，已自动跳过这一批。{log_tail}")

    log_tail = ((proc.stdout or "")[-4000:] + "\n" + (proc.stderr or "")[-4000:]).strip()
    if proc.returncode != 0:
        raise RuntimeError(log_tail or "处理程序返回失败")

    rows = read_history_all()
    new_rows = rows[before_count:] if before_count and len(rows) >= before_count else rows
    done = 0
    for task in tasks:
        marker = f"DB任务ID:{task['id']}"
        hist = None
        for row in reversed(new_rows):
            if marker in str(row.get("备注") or ""):
                hist = row
                break
        if not hist:
            update_task(task["id"], status="失败", error="批量处理完成，但历史Excel没有找到本任务结果", finished_at=now_str())
            continue
        outputs = collect_outputs_from_history(hist)
        product = hist.get("识别商品名") or hist.get("商品名") or task.get("product_name_input") or ""
        thumb_path = make_task_thumbnail(task["id"], outputs)
        status = str(hist.get("处理状态") or "已完成")
        if status == "失败":
            update_task(
                task["id"], status="失败", error=str(hist.get("失败原因") or "处理失败")[-3000:],
                finished_at=now_str(), product_name_detected=product,
                history_seq=str(hist.get("seq") or ""), history_task_id=str(hist.get("task_id") or ""),
                output_json=json.dumps(outputs, ensure_ascii=False), thumbnail_path=thumb_path,
            )
        else:
            update_task(
                task["id"], status="已完成", error="", finished_at=now_str(),
                product_name_detected=product, history_seq=str(hist.get("seq") or ""),
                history_task_id=str(hist.get("task_id") or ""),
                output_json=json.dumps(outputs, ensure_ascii=False), thumbnail_path=thumb_path,
            )
            done += 1
    return done


def worker_loop():
    global _worker_running, _last_run
    with _lock:
        if _worker_running:
            return False, "后台正在处理。"
        _worker_running = True
        _last_run = {"status": "运行中", "time": now_str(), "message": "队列处理中"}

    def run():
        global _worker_running, _last_run
        processed = 0
        try:
            while True:
                task = get_next_waiting_task()
                if not task:
                    _last_run = {"status": "完成", "time": now_str(), "message": f"队列处理完成。本轮处理 {processed} 个任务。"}
                    break

                # 图片合并处理：一次写多行 Excel，一次启动核心程序。
                if task.get("media_kind") == "图片":
                    image_tasks = get_waiting_image_tasks(limit=IMAGE_BATCH_LIMIT)
                    if not image_tasks:
                        image_tasks = [task]
                    ids = [t["id"] for t in image_tasks]
                    for t in image_tasks:
                        update_task(t["id"], status="处理中", started_at=now_str(), error="")
                    _last_run = {"status": "运行中", "time": now_str(), "message": f"正在批量处理图片 {len(image_tasks)} 个：{ids}"}
                    try:
                        done = run_processor_for_tasks_batch(image_tasks)
                        processed += done
                    except Exception as e:
                        for t in image_tasks:
                            update_task(t["id"], status="失败", error=str(e)[-3000:], finished_at=now_str())
                        _last_run = {"status": "失败", "time": now_str(), "message": f"批量图片任务失败：{str(e)[-2000:]}"}
                    continue

                # 视频单个处理，避免 FFmpeg 多开卡死。
                update_task(task["id"], status="处理中", started_at=now_str(), error="")
                _last_run = {"status": "运行中", "time": now_str(), "message": f"正在处理 #{task['id']}：{task['category']} {task['source']}"}
                try:
                    run_processor_for_task(task)
                    processed += 1
                except Exception as e:
                    update_task(task["id"], status="失败", error=str(e)[-3000:], finished_at=now_str())
                    _last_run = {"status": "失败", "time": now_str(), "message": f"任务 #{task['id']} 失败：{str(e)[-2000:]}"}
                    continue
        finally:
            _worker_running = False

    threading.Thread(target=run, daemon=True).start()
    return True, "队列已启动。"

# =========================
# 文件/打包
# =========================
def save_upload(upload: UploadFile, numbered_name=""):
    original = safe_filename(upload.filename or f"upload_{uuid.uuid4().hex}")
    ext = os.path.splitext(original)[1].lower()
    if ext in IMAGE_EXTS:
        target_dir = UPLOAD_IMAGE_DIR
        media_kind = "图片"
    elif ext in VIDEO_EXTS:
        target_dir = UPLOAD_VIDEO_DIR
        media_kind = "视频"
    else:
        raise HTTPException(status_code=400, detail=f"不支持的文件类型：{ext}")
    os.makedirs(target_dir, exist_ok=True)
    if numbered_name and media_kind == "图片":
        name = safe_filename(numbered_name, "图片") + ext
        if os.path.exists(os.path.join(target_dir, name)):
            name = f"{safe_filename(numbered_name, '图片')}_{uuid.uuid4().hex[:6]}{ext}"
    else:
        name = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}_{original}"
    target = os.path.join(target_dir, name)
    with open(target, "wb") as f:
        shutil.copyfileobj(upload.file, f)
    return target, media_kind

def build_batch_image_names(files, product_name=""):
    total = len(files or [])
    if total <= 1:
        return [str(product_name or "").strip()] * total
    names = []
    for index, upload in enumerate(files, 1):
        original = safe_filename(upload.filename or "")
        ext = os.path.splitext(original)[1].lower()
        if ext not in IMAGE_EXTS:
            names.append(str(product_name or "").strip())
            continue
        base = str(product_name or "").strip() or os.path.splitext(original)[0] or "图片"
        names.append(f"{base}_{index:02d}_{total:02d}")
    return names

def save_receipt_upload(upload: UploadFile):
    original = safe_filename(upload.filename or f"receipt_{uuid.uuid4().hex}")
    ext = os.path.splitext(original)[1].lower()
    if ext not in RECEIPT_EXTS:
        raise HTTPException(status_code=400, detail="小票当前只支持图片")
    os.makedirs(RECEIPT_DIR, exist_ok=True)
    name = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}_{original}"
    target = os.path.join(RECEIPT_DIR, name)
    with open(target, "wb") as f:
        shutil.copyfileobj(upload.file, f)
    return target

def find_tesseract_executable():
    candidates = [
        shutil.which("tesseract"),
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.join(os.getenv("LOCALAPPDATA") or "", "Programs", "Tesseract-OCR", "tesseract.exe"),
    ]
    return next((x for x in candidates if x and os.path.isfile(x)), "")

def receipt_preprocess_image(input_path, output_path=""):
    from PIL import Image, ImageEnhance, ImageFilter, ImageOps
    import numpy as np

    image = ImageOps.exif_transpose(Image.open(input_path)).convert("RGB")
    original_w, original_h = image.size
    detect = image.copy()
    detect.thumbnail((1200, 1600), Image.Resampling.LANCZOS)
    rgb = np.asarray(detect, dtype=np.int16)
    gray_arr = (rgb[:, :, 0] * 299 + rgb[:, :, 1] * 587 + rgb[:, :, 2] * 114) // 1000
    saturation = rgb.max(axis=2) - rgb.min(axis=2)
    bright_limit = max(145, int(np.percentile(gray_arr, 55)))
    paper_mask = ((gray_arr >= bright_limit) & (saturation <= 58)).astype("uint8") * 255
    mask = Image.fromarray(paper_mask, mode="L").filter(ImageFilter.MedianFilter(5))
    mask = mask.filter(ImageFilter.MaxFilter(31)).filter(ImageFilter.MinFilter(21))
    bbox = mask.getbbox()
    if bbox:
        x1, y1, x2, y2 = bbox
        area_ratio = ((x2 - x1) * (y2 - y1)) / max(1, detect.width * detect.height)
        if area_ratio >= 0.18:
            sx, sy = original_w / detect.width, original_h / detect.height
            margin_x = int((x2 - x1) * sx * 0.025)
            margin_y = int((y2 - y1) * sy * 0.018)
            crop_box = (
                max(0, int(x1 * sx) - margin_x), max(0, int(y1 * sy) - margin_y),
                min(original_w, int(x2 * sx) + margin_x), min(original_h, int(y2 * sy) + margin_y),
            )
            image = image.crop(crop_box)

    deskew_sample = ImageOps.grayscale(image)
    deskew_sample.thumbnail((900, 1400), Image.Resampling.LANCZOS)
    scores = []
    for angle in range(-7, 8):
        rotated = deskew_sample.rotate(angle, resample=Image.Resampling.BILINEAR, expand=False, fillcolor=255)
        dark = np.asarray(rotated) < 175
        projection = dark.sum(axis=1).astype(float)
        scores.append((float(np.var(projection)), angle))
    scores.sort(reverse=True)
    best_score, best_angle = scores[0]
    zero_score = next(score for score, angle in scores if angle == 0)
    if best_angle and best_score > zero_score * 1.04:
        image = image.rotate(best_angle, resample=Image.Resampling.BICUBIC, expand=True, fillcolor="white")
    else:
        best_angle = 0

    scale = min(2.5, 3200 / max(1, image.width), 10000 / max(1, image.height))
    scale = max(1.0, scale)
    if scale > 1.01:
        image = image.resize((int(round(image.width * scale)), int(round(image.height * scale))), Image.Resampling.LANCZOS)
    gray = ImageOps.grayscale(image)
    gray = ImageOps.autocontrast(gray, cutoff=1)
    gray = gray.filter(ImageFilter.MedianFilter(3))
    gray = ImageEnhance.Contrast(gray).enhance(1.55)
    arr = np.asarray(gray, dtype=np.int16)
    local_mean = np.asarray(gray.filter(ImageFilter.BoxBlur(18)), dtype=np.int16)
    binary = np.where((arr < local_mean - 9) | (arr < 75), 0, 255).astype("uint8")
    processed = Image.fromarray(binary, mode="L")
    if not output_path:
        output_path = os.path.splitext(input_path)[0] + "_ocr_preprocessed.png"
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    processed.save(output_path, format="PNG", optimize=True)
    return output_path

def score_receipt_ocr_text(text):
    value = str(text or "")
    compact_len = len(re.sub(r"\s+", "", value))
    lines = [x.strip() for x in value.splitlines() if x.strip()]
    short_noise = sum(1 for x in lines if len(x) <= 2)
    amount_hits = len(re.findall(r"(?:[¥￥\\]\s*)?[\d,]{3,}", value))
    date_hits = len(re.findall(r"20\d{2}(?:年|[/.\-])\d{1,2}(?:月|[/.\-])\d{1,2}", value))
    jan_hits = len(re.findall(r"(?<!\d)\d{13}(?!\d)", value))
    keyword_hits = sum(1 for word in ["合計", "小計", "税", "現金", "クレカ", "ポイント", "JAN", "No"] if word.lower() in value.lower())
    return compact_len + amount_hits * 24 + date_hits * 60 + jan_hits * 80 + keyword_hits * 18 - short_noise * 8 - max(0, len(lines) - 120) * 2

def run_tesseract_image(image_path):
    exe = find_tesseract_executable()
    if not exe:
        return ""
    results = []
    for psm in [6, 4, 11]:
        cmd = [exe, image_path, "stdout", "-l", "jpn+eng", "--oem", "3", "--psm", str(psm)]
        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="ignore", timeout=180)
        text = (proc.stdout or "").strip() if proc.returncode == 0 else ""
        results.append((score_receipt_ocr_text(text), psm, text))
    results.sort(reverse=True, key=lambda item: item[0])
    if results:
        logging.info("小票OCR策略得分：%s，选择 psm=%s", [(p, s) for s, p, _ in results], results[0][1])
        return results[0][2]
    return ""

def extract_receipt_ocr(file_path, preprocessed_image_path=""):
    ext = os.path.splitext(file_path)[1].lower()
    if ext in IMAGE_EXTS:
        processed = receipt_preprocess_image(file_path, preprocessed_image_path)
        return run_tesseract_image(processed)
    if ext == ".pdf" and shutil.which("pdftoppm") and find_tesseract_executable():
        texts = []
        with tempfile.TemporaryDirectory(prefix="receipt_pdf_") as tmp:
            prefix = os.path.join(tmp, "page")
            proc = subprocess.run(["pdftoppm", "-png", "-r", "220", file_path, prefix], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=180)
            if proc.returncode == 0:
                for page in sorted(Path(tmp).glob("page-*.png")):
                    text = run_tesseract_image(str(page))
                    if text:
                        texts.append(text)
        return "\n\n".join(texts)
    return ""

def receipt_number(value):
    s = str(value or "").replace(",", "").replace("¥", "").replace("￥", "").replace("\\", "").strip()
    match = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(match.group(0)) if match else None

def parse_receipt_ocr(text):
    raw = str(text or "")
    lines = [re.sub(r"\s+", " ", x).strip() for x in raw.splitlines() if x.strip()]
    meta = {k: None for k in [
        "purchased_at", "store_name", "store_branch", "cashier_name", "receipt_number", "payment_method",
        "subtotal_amount", "tax_amount", "tax_free_amount", "discount_amount", "points_used", "points_earned",
        "points_balance", "paid_amount", "change_amount", "total_amount",
    ]}
    known_store = re.search(r"(KIDDY\s*LAND|[I1]?DDY\s*LAND|HANDS|HAN[DP]S|キデイランド|キディランド|ハンズ)", raw, flags=re.I)
    if known_store:
        store = known_store.group(1)
        if re.search(r"DDY\s*LAND", store, flags=re.I):
            store = "KIDDY LAND"
        elif re.search(r"HAN[DP]S", store, flags=re.I):
            store = "HANDS"
        meta["store_name"] = store
    else:
        meta["store_name"] = lines[0][:120] if lines else None
    date_match = re.search(r"(20\d{2})\s*(?:年|[\-/\.])\s*(\d{1,2})\s*(?:月|[\-/\.])\s*(\d{1,2})(?:\s*日)?(?:\s*[(（][^)）]{1,4}[)）])?(?:\s+(\d{1,2})[:：](\d{2})(?::(\d{2}))?)?", raw)
    if date_match:
        y, m, d, hh, mm, ss = date_match.groups()
        ss = re.sub(r"\D", "", ss or "")
        meta["purchased_at"] = f"{int(y):04d}-{int(m):02d}-{int(d):02d} {int(hh or 0):02d}:{int(mm or 0):02d}" + (f":{int(ss):02d}" if ss else "")
    field_patterns = {
        "cashier_name": r"(?:担当|レジ担当|店員|キャッシャー)[:：\s]*([^\n]+)",
        "receipt_number": r"(?:(?:レシート|伝票|取引|POS)(?:\s*No\.?)?|No\.?)[\s:#：]*([A-Za-z0-9\-]+)",
        "store_branch": r"([^\n]{1,40}(?:店|支店))",
    }
    for key, pattern in field_patterns.items():
        match = re.search(pattern, raw, flags=re.I)
        if match:
            meta[key] = match.group(1).strip()[:120]
    for payment_label in ("クレカ", "電子決済", "クレジット", "カード", "現金", "PayPay", "LINE Pay", "IC", "電子マネー", "商品券", "楽天ポイント", "ポイント"):
        if re.search(re.escape(payment_label), raw, flags=re.I):
            meta["payment_method"] = payment_label
            break

    def line_amount(line):
        currency = re.findall(r"[¥￥\\]\s*(-?[\d,]+(?:\.\d+)?)", line)
        if currency:
            return receipt_number(currency[-1])
        values = re.findall(r"-?[\d,]+(?:\.\d+)?", line)
        return receipt_number(values[-1]) if values else None

    amount_labels = {
        "tax_amount": ["消費税", "内税", "税額"],
        "tax_free_amount": ["免税", "Tax Free"], "discount_amount": ["値引", "割引"],
        "points_used": ["ポイント利用"], "points_earned": ["付与ポイント", "獲得ポイント"],
        "points_balance": ["ポイント残高", "利用可能ポイント"],
        "change_amount": ["お釣", "釣銭"],
    }
    total_values = []
    subtotal_values = []
    paid_values = []
    gift_values = []
    price_discount_values = []
    total_exclusions = ("お支払", "支払い", "払い計", "ポイント", "商品券", "券計", "クーポン", "値引", "割引", "おつり", "お釣", "釣銭", "対象額", "小計")
    for line in lines:
        compact_line = re.sub(r"\s+", "", line)
        amount = line_amount(line)
        if amount is None:
            continue

        is_total = bool(re.search(r"(?:合計|合言十|合言計)", compact_line, flags=re.I))
        if is_total and not any(label.lower() in compact_line.lower() for label in total_exclusions):
            if amount >= 0:
                total_values.append(amount)
        if "小計" in compact_line and not any(label in compact_line for label in ("%", "税額")) and amount >= 0:
            subtotal_values.append(amount)

        is_gift = any(label.lower() in compact_line.lower() for label in ("その他PARCO券", "PARCO券", "商品券", "クーポン"))
        is_price_discount = any(label in compact_line for label in ("値引", "割引"))
        is_payment = any(label.lower() in compact_line.lower() for label in ("お支払", "支払い計", "払い計", "クレカ", "電子決済", "現金", "PayPay"))
        if is_gift and not is_payment and amount > 0:
            gift_values.append(amount)
        elif is_price_discount and amount > 0:
            price_discount_values.append(amount)
        if is_payment and not any(label.lower() in compact_line.lower() for label in ("おつり", "お釣", "釣銭", "ポイント支払い")) and amount >= 0:
            paid_values.append(amount)

        for key, labels in amount_labels.items():
            if any(label.lower() in compact_line.lower() for label in labels):
                meta[key] = amount

    total_amount = total_values[-1] if total_values else (subtotal_values[-1] if subtotal_values else None)
    meta["total_amount"] = total_amount
    # Keep the existing DB field as the persisted receipt total; no schema change.
    meta["subtotal_amount"] = total_amount
    if gift_values:
        meta["discount_amount"] = sum(gift_values)
    elif price_discount_values:
        meta["discount_amount"] = sum(price_discount_values)
    if paid_values:
        meta["paid_amount"] = paid_values[-1]
    elif total_amount is not None:
        meta["paid_amount"] = max(0, total_amount - (meta["discount_amount"] or 0))

    excluded = tuple(label for labels in amount_labels.values() for label in labels) + total_exclusions + ("合計", "合言十", "合言計")
    items = []
    consumed = set()
    for index, line in enumerate(lines):
        jan_match = re.search(r"(?<!\d)(\d{13})(?!\d)", line)
        if not jan_match:
            continue
        name = ""
        detail_lines = []
        for next_index in range(index + 1, min(len(lines), index + 5)):
            candidate = lines[next_index]
            if re.search(r"(?<!\d)\d{13}(?!\d)", candidate):
                break
            if name and any(label.lower() in candidate.lower() for label in excluded):
                break
            detail_lines.append(candidate)
            if not name and not any(label.lower() in candidate.lower() for label in excluded) and not re.fullmatch(r"[¥￥\\\d,.%x×個コ単\s]+", candidate, flags=re.I):
                name = candidate
                consumed.add(next_index)
        joined = " ".join(detail_lines)
        qty_match = re.search(r"(?:[x×]\s*(\d+(?:\.\d+)?)\s*(?:個|コ)?|(\d+(?:\.\d+)?)\s*(?:個|コ)|^(\d+(?:\.\d+)?)\s*[x×])", joined, flags=re.I)
        quantity = next((float(x) for x in qty_match.groups() if x), 1.0) if qty_match else 1.0
        unit_match = re.search(r"単\s*[¥￥\\]?\s*([\d,]+)", joined)
        amounts = re.findall(r"[¥￥\\]\s*([\d,]+)|(?<!\d)([\d,]{3,})(?!\d)", joined)
        amount_values = [receipt_number(a or b) for a, b in amounts if (a or b)]
        total_price = amount_values[-1] if amount_values else None
        tax_match = re.search(r"(8|10)\s*%", joined)
        items.append({
            "barcode": jan_match.group(1), "product_name_ja": name, "product_name_cn": "", "quantity": quantity,
            "unit_price": receipt_number(unit_match.group(1)) if unit_match else ((total_price / quantity) if total_price is not None and quantity else None),
            "total_price": total_price, "tax_rate": float(tax_match.group(1)) if tax_match else None,
            "is_tax_free": 1 if "免税" in joined else 0, "category": "",
        })
        consumed.add(index)

    for line_index, line in enumerate(lines):
        if line_index in consumed:
            continue
        if any(label.lower() in line.lower() for label in excluded):
            continue
        detailed = re.match(r"(.{2,80}?)\s+(\d+(?:\.\d+)?)\s*[x×]\s*[¥￥]?([\d,]+(?:\.\d+)?)\s+[¥￥]?([\d,]+(?:\.\d+)?)$", line, flags=re.I)
        if detailed:
            name, qty, unit, total = detailed.groups()
        else:
            match = re.match(r"(.{2,80}?)\s+[¥￥]?([\d,]+(?:\.\d+)?)$", line, flags=re.I)
            if not match:
                continue
            name, total = match.groups()
            qty, unit = "1", None
        if re.fullmatch(r"[\d\-/:. ]+", name):
            continue
        quantity = float(qty or 1)
        total_price = receipt_number(total)
        tax_match = re.search(r"(8|10)\s*%", line)
        items.append({
            "barcode": "", "product_name_ja": name.strip(), "product_name_cn": "", "quantity": quantity,
            "unit_price": receipt_number(unit) if unit is not None else ((total_price / quantity) if total_price is not None and quantity else None),
            "total_price": total_price, "tax_rate": float(tax_match.group(1)) if tax_match else None, "is_tax_free": 1 if "免税" in line else 0,
            "category": "",
        })
    return meta, items

def get_receipt(receipt_id):
    init_db()
    with db_connect() as conn:
        row = conn.execute("SELECT * FROM receipts WHERE id=?", (int(receipt_id),)).fetchone()
        items = conn.execute("SELECT * FROM receipt_items WHERE receipt_id=? ORDER BY id", (int(receipt_id),)).fetchall()
    return (dict(row) if row else None), [dict(x) for x in items]

def get_output_paths_for_task(task):
    try:
        outputs = json.loads(task.get("output_json") or "{}")
    except Exception:
        outputs = {}
    return {k: v for k, v in outputs.items() if v and path_exists(v)}

def make_zip_for_tasks(task_ids: List[int], mode="all"):
    os.makedirs(ZIP_DIR, exist_ok=True)
    with db_connect() as conn:
        tasks = []
        for tid in task_ids:
            row = conn.execute("SELECT * FROM tasks WHERE id=?", (tid,)).fetchone()
            if row:
                tasks.append(dict(row))
    if not tasks:
        raise HTTPException(status_code=404, detail="没有可打包任务")
    zip_name = f"批量下载_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}.zip"
    zip_path = os.path.join(ZIP_DIR, zip_name)
    def include_key(k):
        if mode == "all": return True
        if mode == "no_watermark": return "无水印" in k
        if mode == "chibakanna": return "chibakanna" in k or "文案" in k
        if mode == "zhaocaimao": return "招财猫" in k or "文案" in k
        if mode == "original": return "原视频" in k or "原图" in k
        if mode == "copy": return "文案" in k
        return True
    added = 0
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for task in tasks:
            product = task.get("product_name_detected") or task.get("product_name_input") or f"任务{task['id']}"
            folder = safe_filename(f"{task['id']}_{product}", f"任务{task['id']}")
            for k, p in get_output_paths_for_task(task).items():
                if not include_key(k): continue
                arc = os.path.join(folder, safe_filename(k, "文件") + "_" + os.path.basename(physical_path(p)))
                z.write(physical_path(p), arcname=arc)
                added += 1
    if added == 0:
        try: os.remove(zip_path)
        except Exception: pass
        raise HTTPException(status_code=404, detail="没有符合条件的可打包文件")
    return zip_path

# =========================
# UI
# =========================
def nav(active):
    items = [("home", "提交任务", "/"), ("queue", "处理中", "/queue"), ("history", "历史搜索", "/history"), ("trash", "回收站", "/trash")]
    return '<div class="tabs">' + ''.join(
        f'<a class="tab {"active" if active==key else ""}" href="{url}">{label}</a>' for key,label,url in items
    ) + '</div>'

def html_layout(body, active="home", page_class=""):
    auto_refresh = '<meta http-equiv="refresh" content="8">' if (_worker_running and active == 'queue') else ''
    active_home = 'active' if active == 'home' else ''
    active_queue = 'active' if active == 'queue' else ''
    active_history = 'active' if active == 'history' else ''
    active_trash = 'active' if active == 'trash' else ''
    return f"""
<!doctype html>
<html lang="zh-CN"><head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">{auto_refresh}
<title>图片视频自动处理</title>
<style>
body{{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei","Meiryo",sans-serif;background:#f7f7f7;margin:0;color:#222}}
.container{{max-width:1120px;margin:0 auto;padding:14px 14px 96px}}
.topbar{{display:flex;align-items:center;justify-content:space-between;gap:12px;margin:8px 0 10px}}
.topbar h1{{font-size:22px;margin:0;font-weight:900}}
.logout-link{{color:#666;text-decoration:none;font-size:14px;padding:6px 8px;border-radius:999px;background:#fff}}
.card{{background:#fff;border-radius:18px;padding:16px;margin:12px 0;box-shadow:0 2px 12px rgba(0,0,0,.06)}}
h2{{font-size:18px;margin:0 0 10px}}
label{{display:block;font-weight:800;margin:12px 0 6px}}
input,select,textarea{{width:100%;box-sizing:border-box;padding:12px;border:1px solid #ddd;border-radius:12px;font-size:15px;background:#fff}}
textarea{{min-height:130px}}
button,.btn{{display:inline-block;border:0;background:#111;color:#fff;padding:10px 14px;border-radius:12px;text-decoration:none;cursor:pointer;margin:6px 4px 0 0;font-size:14px;line-height:1.2}}
button:disabled{{background:#999!important;cursor:not-allowed;opacity:.72}}
.submit-progress{{display:none;margin-top:10px;padding:10px 12px;border-radius:12px;background:#fff7ed;color:#9a3412;font-weight:900}}
.submit-progress.show{{display:block}}
.btn2{{background:#666}} .btn3{{background:#0f766e}} .btn4{{background:#b45309}}
.btn-danger{{background:#b91c1c!important;color:#fff!important}}
.small{{color:#666;font-size:13px;line-height:1.5}}
.status{{padding:5px 9px;border-radius:999px;background:#f0f0f0;display:inline-block;font-size:12px}}
.need-rerun{{background:#fff7ed!important;color:#9a3412!important;border:1px solid #fed7aa!important}}
.warn{{background:#fff7ed;border:1px solid #fed7aa;padding:10px;border-radius:12px;color:#9a3412}}
.ok{{background:#ecfdf5;border:1px solid #a7f3d0;padding:10px;border-radius:12px;color:#065f46}}
.tabs{{display:flex;gap:8px;margin:10px 0 14px;position:sticky;top:0;background:#f7f7f7;padding:8px 0;z-index:10}}
.tab{{padding:10px 14px;border-radius:999px;background:#fff;color:#333;text-decoration:none;box-shadow:0 1px 6px rgba(0,0,0,.05);font-weight:800}}
.tab.active{{background:#111;color:#fff}}

/* 首页 */
.easy-status{{display:flex;gap:8px;overflow-x:auto;white-space:nowrap;padding:6px 0 2px}}
.easy-status span{{display:inline-block;padding:7px 10px;border-radius:999px;background:#f3f4f6;font-size:13px;font-weight:900}}
.progress-card{{padding:12px 14px}}
.progress-bar{{height:9px;background:#eee;border-radius:999px;overflow:hidden;margin:8px 0}}
.progress-fill{{height:100%;background:#111;border-radius:999px;width:var(--p,0%)}}
.easy-grid{{display:grid;gap:16px}}
.easy-card{{border:2px solid #eee;border-radius:22px;padding:18px;background:#fff;box-shadow:0 2px 14px rgba(0,0,0,.06);box-sizing:border-box;overflow:hidden}}
.easy-card h2{{font-size:22px;margin:0 0 8px}}
.easy-card p{{margin:6px 0 12px;color:#555;line-height:1.55}}
.easy-card.image{{border-color:#f9a8d4;background:#fff7fb}}
.easy-card.video{{border-color:#93c5fd;background:#f0f7ff}}
.easy-card.upload{{border-color:#86efac;background:#f0fdf4}}
.easy-card.camp{{border-color:#fbbf24;background:#fffbeb}}
.easy-big-btn{{width:100%;box-sizing:border-box;font-size:18px!important;font-weight:900!important;padding:15px 18px!important;border-radius:16px!important;margin-top:10px!important}}
.easy-tip{{font-size:13px;color:#666;background:rgba(255,255,255,.72);border-radius:12px;padding:10px;line-height:1.6}}
.easy-form-title{{font-size:22px;font-weight:900;margin-bottom:8px}}

/* 底部导航：固定 + 更清晰 */
.bottom-nav{{position:fixed;left:0;right:0;bottom:0;background:#fff;border-top:3px solid #111;display:flex;z-index:1000;padding:8px 10px calc(8px + env(safe-area-inset-bottom));box-shadow:0 -6px 22px rgba(0,0,0,.18);gap:8px}}
.bottom-nav a{{flex:1;text-align:center;text-decoration:none;color:#111;padding:10px 4px;font-size:14px;font-weight:900;border-radius:16px;background:#eef1f4;line-height:1.2;border:1px solid #e5e7eb}}
.bottom-nav a.active{{color:#fff;background:#111;border-color:#111}}
.easy-bottom-space{{height:82px}}

/* 历史页 */
.history-toolbar{{position:sticky;top:0;z-index:25;background:#fff;border:1px solid #eee;border-radius:18px;padding:12px;margin:10px 0;box-shadow:0 3px 14px rgba(0,0,0,.08)}}
.history-search{{display:flex;gap:8px;align-items:center;margin:8px 0}}
.history-search input{{flex:1;min-width:0}}
.history-search button{{width:auto;margin:0;min-width:76px}}
.history-filter-row{{display:flex;gap:8px;flex-wrap:wrap;margin:8px 0}}
.history-chip{{display:inline-block;white-space:nowrap;padding:9px 15px;border-radius:999px;background:#f3f4f6;color:#111;text-decoration:none;font-size:14px;font-weight:900;border:1px solid transparent}}
.history-chip.active{{background:#111;color:#fff;border-color:#111}}
.history-summary{{display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;margin-top:6px}}
.view-switch{{display:flex;gap:6px}}
.view-switch a{{font-size:12px;padding:6px 9px;border-radius:999px;background:#f3f4f6;color:#111;text-decoration:none;font-weight:900}}
.view-switch a.active{{background:#111;color:#fff}}
.primary-actions{{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:10px}}
.primary-actions button{{margin:0;width:100%;font-weight:900;padding:12px 10px}}
.save-main{{background:#0f766e!important}}
.rerun-main{{background:#b45309!important}}
.select-row{{display:flex;align-items:center;justify-content:space-between;gap:10px;margin-bottom:10px}}
.select-btn{{background:#f3f4f6;color:#111;border:1px solid #e5e7eb;margin:0;width:auto;font-weight:900}}
.task-list.grid-view{{display:grid;grid-template-columns:1fr 1fr;gap:12px}}
.task-list.list-view{{display:block}}
.task-card{{position:relative;display:flex;gap:12px;align-items:flex-start;background:#fff;border-top:1px solid #eee;padding:12px 0}}
.task-list.grid-view .task-card{{display:block;border:1px solid #eee;border-radius:16px;padding:10px;box-shadow:0 1px 8px rgba(0,0,0,.04)}}
.task-select{{position:absolute;top:10px;left:10px;z-index:3;background:#fff;border-radius:8px;padding:2px;box-shadow:0 1px 5px rgba(0,0,0,.12)}}
.task-check{{width:22px!important;height:22px!important;transform:none;margin:0}}
.thumb-wrap{{width:96px;min-width:96px;margin-left:28px}}
.task-list.grid-view .thumb-wrap{{width:100%;margin-left:0;margin-bottom:8px}}
.thumb{{width:96px;height:96px;object-fit:cover;border-radius:14px;background:#eee;display:block}}
.task-list.grid-view .thumb{{width:100%;height:150px}}
.thumb-empty{{display:flex;align-items:center;justify-content:center;color:#999;font-size:13px}}
.task-main{{flex:1;min-width:0}}
.task-title{{margin:0 0 5px;font-weight:900;line-height:1.35;font-size:16px}}
.task-meta{{font-size:12px;color:#666;line-height:1.55}}
.card-actions{{display:grid;grid-template-columns:1fr 1fr 1fr;gap:6px;margin-top:8px}}
.card-actions .btn,.card-actions button{{font-size:12px!important;padding:8px 6px!important;margin:0!important;width:100%;border-radius:10px!important;box-sizing:border-box}}
.card-actions .btn3{{background:#0f766e}}
.more-mini summary{{font-size:13px;color:#0f766e;font-weight:900;list-style:none;padding:8px 0 0}}
.more-mini summary::-webkit-details-marker{{display:none}}
.more-links{{display:grid;grid-template-columns:1fr 1fr;gap:6px;margin-top:6px}}
.more-links .btn{{font-size:12px!important;padding:7px 5px!important;margin:0!important;width:100%;box-sizing:border-box}}
.page-row{{display:flex;gap:8px;align-items:center;justify-content:center;margin:14px 0}}
.page-row a,.page-row span{{padding:9px 12px;border-radius:999px;background:#fff;text-decoration:none;color:#222;font-weight:900}}
.page-row .current{{background:#111;color:#fff}}
.zip-details{{margin-top:10px;border-top:1px solid #eee;padding-top:8px}}
.zip-details summary{{font-weight:900;color:#666;cursor:pointer}}
.zip-actions{{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:8px}}
.zip-actions button{{margin:0;width:100%;font-size:13px}}

/* 保存版本弹层 */
.modal-mask{{display:none;position:fixed;z-index:2000;left:0;right:0;top:0;bottom:0;background:rgba(0,0,0,.45);align-items:flex-end;justify-content:center}}
.modal-mask.show{{display:flex}}
.modal-box{{background:#fff;width:100%;max-width:520px;border-radius:22px 22px 0 0;padding:18px;box-shadow:0 -8px 30px rgba(0,0,0,.22)}}
.modal-box h3{{margin:0 0 8px;font-size:20px}}
.version-grid{{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin:12px 0}}
.version-grid label{{display:flex;align-items:center;gap:8px;margin:0;padding:12px;border:1px solid #e5e7eb;border-radius:14px;background:#f8fafc;font-weight:900}}
.version-grid input{{width:auto}}
.modal-actions{{display:grid;grid-template-columns:1fr 1fr;gap:8px}}
.modal-actions button{{margin:0;width:100%}}

.preview-wrap{{width:100%;text-align:center}}
.preview-media{{max-width:100%;max-height:78vh;border-radius:14px;background:#000}}
.copy-box{{background:#fafafa;border:1px solid #eee;border-radius:12px;padding:14px;text-align:left;white-space:pre-wrap;max-height:none;font-size:15px;line-height:1.7}}

@media(min-width:760px){{
  .easy-grid{{grid-template-columns:1fr 1fr;gap:16px;max-width:980px}}
  .easy-card{{margin:0;min-height:250px}}
  .easy-card.camp{{max-width:980px}}
  .bottom-nav{{display:none}}
  .easy-bottom-space{{display:none}}
  .container{{padding-bottom:24px}}
}}
@media(max-width:640px){{
  .tabs{{display:none}}
  .container{{padding:10px 10px 96px}}
  .topbar h1{{font-size:20px}}
  .card{{padding:13px;border-radius:16px;margin:10px 0}}
  input,select,textarea{{font-size:16px;padding:11px}}
  button,.btn{{width:100%;box-sizing:border-box;text-align:center;margin:6px 0 0 0}}
  .easy-card{{padding:16px;border-radius:20px}}
  .easy-card h2{{font-size:21px}}
  .easy-status span{{font-size:12px;padding:6px 9px}}
  .history-toolbar{{top:0;border-radius:16px;padding:10px}}
  .history-search input{{font-size:16px}}
  .primary-actions{{grid-template-columns:1fr 1fr}}
  .task-list.grid-view{{grid-template-columns:1fr 1fr;gap:10px}}
  .task-list.grid-view .thumb{{height:132px}}
  .task-list.grid-view .task-title{{font-size:14px}}
  .task-list.grid-view .task-meta{{font-size:11px}}
  .task-list.grid-view .card-actions{{grid-template-columns:1fr;gap:5px}}
  .task-list.list-view .thumb-wrap{{width:90px;min-width:90px}}
  .task-list.list-view .thumb{{width:90px;height:90px}}
  .small{{font-size:12px}}
  .preview-media{{max-height:72vh;border-radius:12px}}
}}


/* ===== v7.3 mobile polish overrides ===== */
html,body{{overflow-x:hidden;max-width:100%;}}
*{{box-sizing:border-box;}}
.container{{width:100%;box-sizing:border-box;overflow-x:hidden;}}
.topbar{{position:relative;z-index:5;margin:4px 0 8px;}}
.topbar h1{{font-size:20px;line-height:1.2;}}
.logout-link{{font-size:13px;padding:7px 10px;white-space:nowrap;}}
.progress-card{{padding:10px 12px!important;}}
.easy-status{{gap:6px;overflow:visible;white-space:normal;flex-wrap:wrap;}}
.easy-status span{{font-size:12px;padding:6px 9px;}}
.progress-card .small{{font-size:12px;line-height:1.35;margin:5px 0 0;}}
.easy-grid{{gap:12px;}}
.easy-card{{padding:14px!important;border-radius:18px!important;}}
.easy-card h2{{font-size:20px!important;margin-bottom:5px!important;}}
.easy-card p{{font-size:15px;line-height:1.45;margin:4px 0 8px!important;}}
.easy-tip{{font-size:12px!important;line-height:1.45!important;padding:8px!important;margin:6px 0 8px!important;}}
.easy-big-btn{{font-size:16px!important;padding:12px 14px!important;border-radius:14px!important;margin-top:6px!important;}}
.bottom-nav{{box-sizing:border-box;width:100%;max-width:100%;left:0;right:0;bottom:0;position:fixed!important;padding:7px 8px calc(7px + env(safe-area-inset-bottom))!important;gap:6px!important;}}
.bottom-nav a{{min-width:0;font-size:13px!important;padding:8px 2px!important;border-radius:14px!important;}}
.easy-bottom-space{{height:78px!important;}}
.history-toolbar{{position:sticky;top:0;box-sizing:border-box;width:100%;max-width:100%;overflow:hidden;}}
.history-search{{display:grid!important;grid-template-columns:minmax(0,1fr) 78px;gap:8px;}}
.history-search input{{min-width:0;}}
.history-search button{{width:78px!important;min-width:78px!important;padding-left:0!important;padding-right:0!important;}}
.history-filter-row{{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:7px;}}
.history-chip{{text-align:center;padding:8px 5px;font-size:13px;}}
.history-summary{{display:grid;grid-template-columns:1fr auto;align-items:center;}}
.view-switch a{{font-size:12px;padding:7px 11px;}}
.primary-actions{{grid-template-columns:1fr 1fr;gap:8px;}}
.primary-actions button{{font-size:14px!important;padding:11px 8px!important;border-radius:13px!important;}}
.select-row{{display:grid;grid-template-columns:auto 1fr;align-items:center;gap:10px;margin:0 0 8px;}}
.select-btn{{width:auto!important;padding:9px 12px!important;border-radius:12px!important;}}
.task-list{{width:100%;max-width:100%;overflow:hidden;}}
.task-list.grid-view{{grid-template-columns:repeat(2,minmax(0,1fr))!important;gap:10px!important;}}
.task-card{{min-width:0;max-width:100%;overflow:hidden;}}
.task-list.grid-view .task-card{{min-width:0;overflow:hidden;}}
.thumb-wrap{{position:relative;margin-left:0!important;width:96px;min-width:96px;}}
.task-list.list-view .thumb-wrap{{width:96px!important;min-width:96px!important;}}
.task-list.grid-view .thumb-wrap{{width:100%!important;min-width:0!important;margin-bottom:8px!important;}}
.thumb{{object-fit:contain!important;background:#fff!important;border:1px solid #eee;}}
.task-list.grid-view .thumb{{height:118px!important;width:100%!important;}}
.task-select{{position:absolute!important;top:4px!important;left:4px!important;z-index:4;background:rgba(255,255,255,.92)!important;border-radius:7px!important;padding:2px!important;box-shadow:0 1px 5px rgba(0,0,0,.16)!important;}}
.task-check{{width:22px!important;height:22px!important;}}
.task-main{{min-width:0;}}
.task-title{{font-size:16px;word-break:break-word;overflow-wrap:anywhere;}}
.task-list.grid-view .task-title{{font-size:13px!important;line-height:1.35;display:-webkit-box;-webkit-line-clamp:3;-webkit-box-orient:vertical;overflow:hidden;}}
.task-meta{{word-break:break-word;}}
.card-actions{{gap:6px!important;}}
.task-list.grid-view .card-actions{{grid-template-columns:repeat(3,minmax(0,1fr))!important;gap:5px!important;}}
.card-actions .btn,.card-actions button{{font-size:12px!important;padding:8px 3px!important;border-radius:9px!important;min-width:0;white-space:nowrap;}}
.more-mini summary{{font-size:13px!important;padding-top:6px!important;}}
@media(max-width:640px){{
  .container{{padding:8px 10px 92px!important;}}
  .card{{padding:12px!important;margin:9px 0!important;border-radius:16px!important;}}
  .history-toolbar{{padding:10px!important;}}
  .history-filter-row{{grid-template-columns:repeat(4,minmax(0,1fr));}}
  .task-list.list-view .task-card{{display:grid!important;grid-template-columns:96px minmax(0,1fr);gap:10px;padding:10px 0;}}
  .task-list.list-view .thumb-wrap{{grid-column:1;grid-row:1 / span 2;}}
  .task-list.list-view .task-main{{grid-column:2;min-width:0;}}
  .task-list.list-view .thumb{{width:96px!important;height:96px!important;}}
  .task-list.grid-view .thumb{{height:112px!important;}}
  .task-list.grid-view .card-actions{{grid-template-columns:1fr!important;}}
  .task-list.grid-view .card-actions .btn,.task-list.grid-view .card-actions button{{padding:7px 4px!important;}}
}}
/* ===== end v7.3 mobile polish overrides ===== */



/* ===== v7.5 final mobile UX overrides ===== */
html, body{{max-width:100%!important;overflow-x:hidden!important;}}
*{{box-sizing:border-box;}}
.container{{max-width:1120px;width:100%;overflow-x:hidden;padding-bottom:96px;}}
.topbar{{display:flex;align-items:center;justify-content:space-between;gap:10px;margin:4px 0 8px;}}
.topbar h1{{font-size:20px;line-height:1.2;margin:0;}}
.logout-link{{white-space:nowrap;font-size:13px;padding:7px 11px;border-radius:999px;background:#fff;color:#666;text-decoration:none;box-shadow:0 1px 6px rgba(0,0,0,.05);}}
.progress-card{{padding:10px 12px!important;}}
.easy-status{{display:flex;flex-wrap:wrap;gap:6px!important;overflow:visible!important;white-space:normal!important;padding:3px 0!important;}}
.easy-status span{{font-size:12px!important;padding:5px 8px!important;border-radius:999px!important;}}
.progress-card .small{{font-size:12px!important;line-height:1.35!important;margin:5px 0 0!important;}}
.easy-grid{{gap:10px!important;}}
.easy-card{{padding:13px!important;border-radius:18px!important;}}
.easy-card h2{{font-size:19px!important;margin:0 0 5px!important;line-height:1.25!important;}}
.easy-card p{{font-size:15px!important;line-height:1.4!important;margin:4px 0 7px!important;}}
.easy-tip{{font-size:12px!important;line-height:1.45!important;padding:8px!important;margin:5px 0 8px!important;}}
.easy-big-btn{{font-size:16px!important;padding:12px 14px!important;margin-top:6px!important;border-radius:14px!important;}}
.bottom-nav{{position:fixed!important;left:0!important;right:0!important;bottom:0!important;width:100%!important;max-width:100%!important;z-index:1200!important;background:#fff!important;border-top:3px solid #111!important;box-shadow:0 -6px 22px rgba(0,0,0,.18)!important;padding:7px 8px calc(7px + env(safe-area-inset-bottom))!important;display:flex!important;gap:6px!important;overflow:hidden!important;}}
.bottom-nav a{{flex:1;min-width:0;text-align:center;text-decoration:none;color:#111;font-size:13px!important;font-weight:900;border-radius:14px;background:#eef1f4;padding:8px 2px!important;line-height:1.2;border:1px solid #e5e7eb;}}
.bottom-nav a.active{{color:#fff!important;background:#111!important;border-color:#111!important;}}
.easy-bottom-space{{height:78px!important;}}
.history-toolbar{{position:sticky!important;top:0!important;z-index:30!important;background:#fff!important;border-radius:18px!important;overflow:hidden!important;padding:12px!important;}}
.history-search{{display:grid!important;grid-template-columns:minmax(0,1fr) 78px!important;gap:8px!important;align-items:center!important;}}
.history-search input{{min-width:0!important;font-size:16px!important;}}
.history-search button{{width:78px!important;min-width:78px!important;padding-left:0!important;padding-right:0!important;margin:0!important;}}
.history-filter-row{{display:grid!important;grid-template-columns:repeat(4,minmax(0,1fr))!important;gap:7px!important;}}
.history-chip{{text-align:center!important;padding:8px 4px!important;font-size:14px!important;}}
.history-summary{{display:grid!important;grid-template-columns:1fr auto!important;align-items:center!important;gap:6px!important;}}
.history-summary .small{{font-size:12px!important;line-height:1.4!important;}}
.view-switch{{display:flex!important;gap:6px!important;}}
.view-switch a{{font-size:12px!important;padding:7px 10px!important;border-radius:999px!important;}}
.primary-actions{{display:grid!important;grid-template-columns:1fr 1fr!important;gap:8px!important;}}
.primary-actions button{{font-size:15px!important;padding:11px 8px!important;border-radius:14px!important;margin:0!important;}}
.select-row{{display:grid!important;grid-template-columns:auto 1fr!important;gap:8px!important;align-items:center!important;margin:0 0 8px!important;}}
.select-btn{{font-size:14px!important;padding:9px 12px!important;border-radius:12px!important;white-space:nowrap!important;width:auto!important;}}
.task-list{{width:100%!important;max-width:100%!important;overflow:hidden!important;}}
.task-list.grid-view{{display:grid!important;grid-template-columns:repeat(2,minmax(0,1fr))!important;gap:10px!important;align-items:stretch!important;}}
.task-card{{min-width:0!important;max-width:100%!important;overflow:hidden!important;}}
.task-list.list-view .task-card{{display:grid!important;grid-template-columns:100px minmax(0,1fr)!important;gap:10px!important;padding:10px 0!important;border-top:1px solid #eee!important;align-items:start!important;}}
.task-list.grid-view .task-card{{display:flex!important;flex-direction:column!important;border:1px solid #eee!important;border-radius:16px!important;padding:8px!important;box-shadow:0 1px 8px rgba(0,0,0,.04)!important;min-height:0!important;}}
.thumb-wrap{{position:relative!important;margin-left:0!important;overflow:hidden!important;border-radius:14px!important;background:#fff!important;}}
.task-list.list-view .thumb-wrap{{width:100px!important;min-width:100px!important;height:100px!important;grid-column:1!important;grid-row:1 / span 2!important;}}
.task-list.grid-view .thumb-wrap{{width:100%!important;height:124px!important;min-width:0!important;margin:0 0 7px!important;}}
.thumb{{object-fit:contain!important;background:#fff!important;border:1px solid #eee!important;border-radius:14px!important;display:block!important;}}
.task-list.list-view .thumb{{width:100px!important;height:100px!important;}}
.task-list.grid-view .thumb{{width:100%!important;height:124px!important;}}
.task-select{{position:absolute!important;top:8px!important;left:8px!important;z-index:4!important;background:rgba(255,255,255,.95)!important;border-radius:8px!important;padding:2px!important;box-shadow:0 1px 5px rgba(0,0,0,.18)!important;line-height:1!important;}}
.task-check{{width:22px!important;height:22px!important;margin:0!important;display:block!important;}}
.task-main{{min-width:0!important;width:100%!important;}}
.task-title{{font-size:16px!important;line-height:1.35!important;font-weight:900!important;word-break:break-word!important;overflow-wrap:anywhere!important;margin:0 0 5px!important;}}
.task-list.grid-view .task-title{{font-size:14px!important;line-height:1.35!important;height:38px!important;min-height:38px!important;max-height:38px!important;display:-webkit-box!important;-webkit-line-clamp:2!important;-webkit-box-orient:vertical!important;overflow:hidden!important;text-overflow:ellipsis!important;margin-bottom:5px!important;}}
.task-meta{{font-size:12px!important;color:#666!important;line-height:1.45!important;word-break:break-word!important;}}
.task-list.grid-view .task-meta{{min-height:48px!important;max-height:48px!important;overflow:hidden!important;}}
.card-actions{{display:grid!important;grid-template-columns:repeat(3,minmax(0,1fr))!important;gap:5px!important;margin-top:8px!important;}}
.task-list.grid-view .card-actions{{grid-template-columns:1fr!important;gap:5px!important;margin-top:auto!important;}}
.card-actions .btn,.card-actions button{{font-size:12px!important;padding:7px 4px!important;border-radius:9px!important;white-space:nowrap!important;min-width:0!important;width:100%!important;margin:0!important;}}
.task-list.grid-view .more-mini{{display:none!important;}}
.more-mini summary{{font-size:13px!important;padding-top:6px!important;}}
.more-links{{grid-template-columns:1fr 1fr!important;gap:6px!important;}}
/* full-width bottom drawer */
body.modal-open, html.modal-open{{overflow:hidden!important;touch-action:none!important;overscroll-behavior:none!important;}}
body.modal-open .bottom-nav{{display:none!important;}}
.modal-mask{{position:fixed!important;inset:0!important;width:100%!important;height:100dvh!important;z-index:5000!important;background:rgba(0,0,0,.48)!important;display:none!important;align-items:flex-end!important;justify-content:center!important;overflow:hidden!important;touch-action:none!important;overscroll-behavior:contain!important;}}
.modal-mask.show{{display:flex!important;}}
.modal-box{{width:100%!important;max-width:100%!important;max-height:88dvh!important;overflow-y:auto!important;overflow-x:hidden!important;background:#fff!important;border-radius:24px 24px 0 0!important;padding:18px 18px calc(18px + env(safe-area-inset-bottom))!important;box-shadow:0 -8px 30px rgba(0,0,0,.24)!important;box-sizing:border-box!important;}}
.modal-box h3{{font-size:20px!important;margin:0 0 8px!important;}}
.version-grid{{display:grid!important;grid-template-columns:1fr!important;gap:8px!important;margin:12px 0!important;width:100%!important;}}
.version-grid label{{width:100%!important;min-width:0!important;display:flex!important;align-items:center!important;gap:10px!important;margin:0!important;padding:13px 14px!important;border-radius:14px!important;font-size:16px!important;line-height:1.3!important;font-weight:900!important;background:#f8fafc!important;border:1px solid #e5e7eb!important;white-space:normal!important;overflow-wrap:anywhere!important;}}
.version-grid input{{width:20px!important;height:20px!important;min-width:20px!important;}}
.modal-actions{{display:grid!important;grid-template-columns:1fr 1fr!important;gap:8px!important;}}
.modal-actions button{{width:100%!important;margin:0!important;}}
@media(min-width:760px){{
  .easy-grid{{grid-template-columns:1fr 1fr!important;max-width:980px!important;}}
  .easy-card{{min-height:0!important;}}
  .bottom-nav{{display:none!important;}}
  .easy-bottom-space{{display:none!important;}}
  .modal-box{{max-width:520px!important;border-radius:24px!important;margin-bottom:24px!important;}}
}}
@media(max-width:640px){{
  .container{{padding:8px 10px 96px!important;}}
  .topbar h1{{font-size:19px!important;}}
  .card{{padding:11px!important;margin:8px 0!important;border-radius:16px!important;}}
  .history-toolbar{{padding:10px!important;border-radius:16px!important;}}
  .task-list.list-view .task-card{{grid-template-columns:100px minmax(0,1fr)!important;}}
  .task-list.grid-view .thumb-wrap,.task-list.grid-view .thumb{{height:120px!important;}}
}}
/* ===== end v7.5 final mobile UX overrides ===== */



/* ===== v7.6 save drawer + compact history fixes ===== */
.modal-mask{{align-items:flex-end!important;justify-content:center!important;touch-action:none!important;}}
.modal-mask.show{{display:flex!important;}}
.modal-box{{width:100%!important;max-width:560px!important;max-height:82dvh!important;overflow-y:auto!important;-webkit-overflow-scrolling:touch!important;border-radius:22px 22px 0 0!important;padding:16px 18px calc(16px + env(safe-area-inset-bottom))!important;margin:0!important;}}
.modal-box h3{{font-size:20px!important;line-height:1.25!important;margin:0 0 6px!important;}}
.modal-box .small{{font-size:13px!important;line-height:1.45!important;margin:5px 0!important;}}
.version-grid{{display:grid!important;grid-template-columns:1fr!important;gap:8px!important;margin:10px 0 12px!important;}}
.version-grid label{{min-height:48px!important;padding:10px 12px!important;border-radius:14px!important;font-size:16px!important;line-height:1.25!important;display:flex!important;align-items:center!important;gap:10px!important;}}
.version-grid input{{width:22px!important;height:22px!important;flex:0 0 auto!important;}}
.version-grid label.hidden-version{{display:none!important;}}
.modal-actions{{position:sticky!important;bottom:0!important;background:#fff!important;padding-top:8px!important;display:grid!important;grid-template-columns:1fr 1fr!important;gap:8px!important;}}
body.modal-open,html.modal-open{{overflow:hidden!important;touch-action:none!important;}}
.primary-actions{{grid-template-columns:1fr!important;}}
.rerun-main{{display:none!important;}}
.card-actions{{grid-template-columns:repeat(2,minmax(0,1fr))!important;}}
.card-actions.only-one{{grid-template-columns:1fr!important;}}
.task-list.grid-view .card-actions{{grid-template-columns:1fr!important;}}
.task-list.grid-view .task-meta{{min-height:42px!important;max-height:42px!important;}}
.task-list.grid-view .task-title{{-webkit-line-clamp:2!important;height:38px!important;min-height:38px!important;}}
@media(max-width:640px){{.modal-box{{max-height:80dvh!important;padding:14px 16px calc(14px + env(safe-area-inset-bottom))!important}}.version-grid label{{font-size:16px!important;min-height:46px!important}}.history-toolbar{{padding:10px!important}}.primary-actions button{{padding:11px 8px!important}}}}
/* ===== end v7.6 ===== */



/* ===== v7.7 compact meta + checkbox polish ===== */
html,body{{max-width:100%;overflow-x:hidden!important;}}
.task-card{{gap:8px!important;}}
.thumb-wrap{{position:relative!important;margin-left:0!important;}}
.task-select{{position:absolute!important;top:6px!important;left:6px!important;z-index:5!important;background:rgba(255,255,255,.92)!important;border-radius:7px!important;padding:1px!important;box-shadow:0 1px 5px rgba(0,0,0,.14)!important;}}
.task-check{{width:20px!important;height:20px!important;display:block!important;}}
.task-main{{min-width:0!important;}}
.task-title{{margin-bottom:4px!important;}}
.task-title{{display:flex!important;align-items:flex-start!important;gap:6px!important;}}
.task-title-name{{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}}
.task-title-index{{flex:0 0 auto;white-space:nowrap;}}
.task-meta{{display:flex!important;align-items:center!important;flex-wrap:wrap!important;gap:4px 6px!important;font-size:12px!important;line-height:1.35!important;color:#666!important;margin:2px 0 0!important;}}
.task-meta .status{{margin-right:0!important;}}
.task-cat{{white-space:nowrap!important;color:#666!important;}}
.task-date{{white-space:nowrap!important;color:#666!important;}}
.card-actions{{margin-top:6px!important;}}
.more-mini summary{{padding-top:5px!important;}}
.task-list.list-view .thumb-wrap{{width:88px!important;min-width:88px!important;}}
.task-list.list-view .thumb{{width:88px!important;height:88px!important;}}
.task-list.list-view .task-card{{padding:10px 0!important;}}
.task-list.grid-view .task-card{{padding:8px!important;}}
.task-list.grid-view .thumb-wrap{{margin-bottom:6px!important;}}
.task-list.grid-view .thumb{{height:124px!important;}}
.task-list.grid-view .task-title{{height:38px!important;min-height:38px!important;max-height:38px!important;font-size:13px!important;line-height:1.35!important;-webkit-line-clamp:2!important;}}
.task-list.grid-view .task-meta{{height:42px!important;min-height:42px!important;max-height:42px!important;overflow:hidden!important;display:flex!important;align-content:flex-start!important;}}
.task-list.grid-view .card-actions{{gap:4px!important;margin-top:5px!important;}}
.task-list.grid-view .card-actions .btn,.task-list.grid-view .card-actions button{{padding:7px 4px!important;font-size:12px!important;}}
@media(max-width:640px){{
  .task-list.list-view .task-card{{gap:8px!important;}}
  .task-list.list-view .thumb-wrap{{width:86px!important;min-width:86px!important;}}
  .task-list.list-view .thumb{{width:86px!important;height:86px!important;}}
  .task-title{{font-size:15px!important;line-height:1.3!important;}}
  .task-meta{{font-size:12px!important;gap:3px 5px!important;}}
  .task-list.grid-view .thumb{{height:118px!important;}}
}}
/* ===== end v7.7 ===== */


/* ===== v7.9 fixes: processing priority + centered empty thumb ===== */
.thumb-empty{{
  display:flex!important;
  align-items:center!important;
  justify-content:center!important;
  text-align:center!important;
  color:#999!important;
  font-size:14px!important;
  font-weight:700!important;
  line-height:1.2!important;
  width:100%!important;
  height:100%!important;
  min-height:86px!important;
  box-sizing:border-box!important;
}}
.task-list.list-view .thumb-empty{{width:88px!important;height:88px!important;min-height:88px!important;}}
.task-list.grid-view .thumb-empty{{width:100%!important;height:118px!important;min-height:118px!important;}}
.status.need-rerun{{background:#fff7ed!important;color:#9a3412!important;border:1px solid #fed7aa!important;}}

/* ===== v8.3 floating selected bar ===== */
.float-save-bar{{position:fixed!important;left:10px!important;right:10px!important;bottom:calc(78px + env(safe-area-inset-bottom))!important;z-index:1300!important;background:#111!important;color:#fff!important;border-radius:18px!important;padding:10px 12px!important;display:none!important;align-items:center!important;justify-content:space-between!important;gap:10px!important;box-shadow:0 8px 28px rgba(0,0,0,.28)!important;}}
.float-save-bar.show{{display:flex!important;}}
.float-save-text{{font-size:14px!important;font-weight:900!important;line-height:1.25!important;}}
.float-save-bar button{{width:auto!important;margin:0!important;background:#0f766e!important;color:#fff!important;border-radius:13px!important;padding:10px 14px!important;font-size:14px!important;font-weight:900!important;white-space:nowrap!important;}}
.float-save-bar .delete-selected-btn{{background:#dc2626!important;}}
@media(min-width:760px){{.float-save-bar{{left:50%!important;right:auto!important;transform:translateX(-50%)!important;width:min(520px, calc(100% - 32px))!important;bottom:24px!important;}}}}
/* ===== end v8.3 ===== */

/* ===== mobile home height compression ===== */
@media(max-width:768px){{
  body.page-home-dashboard .container{{padding:5px 7px 92px!important;}}
  body.page-home-dashboard .topbar{{margin:1px 0 4px!important;}}
  body.page-home-dashboard .topbar h1{{font-size:17px!important;line-height:1.15!important;}}
  body.page-home-dashboard .logout-link{{font-size:12px!important;padding:4px 7px!important;}}
  body.page-home-dashboard .home-status-card{{padding:6px 8px!important;margin:4px 0 6px!important;}}
  body.page-home-dashboard .home-status-card .easy-status{{gap:4px!important;padding:1px 0!important;}}
  body.page-home-dashboard .home-status-card .easy-status span{{font-size:11px!important;padding:3px 6px!important;}}
  body.page-home-dashboard .home-status-card .small{{font-size:11px!important;line-height:1.2!important;margin:3px 0 0!important;}}
  body.page-home-dashboard .home-easy-grid{{grid-template-columns:1fr!important;gap:5px!important;}}
  body.page-home-dashboard .home-easy-grid .easy-card{{padding:8px 9px!important;border-radius:14px!important;}}
  body.page-home-dashboard .home-easy-grid .easy-card h2{{font-size:17px!important;line-height:1.15!important;margin:0 0 2px!important;}}
  body.page-home-dashboard .home-easy-grid .easy-card p{{font-size:12px!important;line-height:1.25!important;margin:2px 0 4px!important;}}
  body.page-home-dashboard .home-easy-grid .easy-tip{{font-size:11px!important;line-height:1.25!important;padding:5px 6px!important;margin:3px 0 4px!important;border-radius:9px!important;}}
  body.page-home-dashboard .home-easy-grid .easy-big-btn{{font-size:14px!important;line-height:1.2!important;padding:8px 10px!important;margin-top:2px!important;border-radius:11px!important;}}
}}
/* ===== end mobile home height compression ===== */
</style>
<script>
function isIOS(){{return /iPhone|iPad|iPod/i.test(navigator.userAgent);}}
function allCurrentTaskBoxes(){{
  return Array.from(document.querySelectorAll('.task-check'));
}}
function checkedTaskBoxes(){{
  return allCurrentTaskBoxes().filter(b => b.checked);
}}
const SELECT_STORE_KEY = 'media_selected_task_ids_v8_7';
function readSelectedStore(){{
  try{{ return new Set(JSON.parse(localStorage.getItem(SELECT_STORE_KEY) || '[]').map(String)); }}catch(e){{ return new Set(); }}
}}
function writeSelectedStore(set){{
  try{{ localStorage.setItem(SELECT_STORE_KEY, JSON.stringify(Array.from(set))); }}catch(e){{}}
}}
function clearSelectedHistory(){{
  try{{ localStorage.removeItem(SELECT_STORE_KEY); }}catch(e){{}}
  allCurrentTaskBoxes().forEach(b => {{ b.checked = false; }});
  updateSelectedCount();
}}
function syncStoreFromBoxes(){{
  const set = readSelectedStore();
  allCurrentTaskBoxes().forEach(b => {{
    if(b.checked) set.add(String(b.value));
    else set.delete(String(b.value));
  }});
  writeSelectedStore(set);
  return set;
}}
function restoreSelectedBoxes(){{
  const set = readSelectedStore();
  allCurrentTaskBoxes().forEach(b => {{ b.checked = set.has(String(b.value)); }});
}}
function checkedTaskIds(){{
  syncStoreFromBoxes();
  return checkedTaskBoxes().map(b => String(b.value));
}}
function updateSelectedCount(){{
  const boxes = checkedTaskBoxes();
  const n = boxes.length;
  const imageCount = boxes.filter(b => (b.dataset.mediaKind || '') === '图片').length;
  const videoCount = boxes.filter(b => (b.dataset.mediaKind || '') === '视频').length;
  const el=document.getElementById('selected_count');
  if(el) el.textContent=n;
  const hint=document.getElementById('selected_hint');
  if(hint) hint.textContent = n > 0 ? ('已勾选 ' + n + ' 个素材') : '勾选后点“保存选中到相册”';
  const bar=document.getElementById('float_save_bar');
  const text=document.getElementById('float_save_text');
  if(bar) bar.classList.toggle('show', n > 0);
  if(text){{
    if(imageCount>0 && videoCount>0) text.textContent='已选 '+imageCount+' 个图 + '+videoCount+' 视频';
    else if(imageCount>0) text.textContent='已选 '+imageCount+' 个图';
    else if(videoCount>0) text.textContent='已选 '+videoCount+' 视频';
    else text.textContent='已选 0 个素材';
  }}
}}
function togglePageSelect(){{
  const boxes=allCurrentTaskBoxes();
  if(!boxes.length) return;
  const allChecked=boxes.every(b=>b.checked);
  boxes.forEach(b=>{{ b.checked=!allChecked; }});
  syncStoreFromBoxes();
  updateSelectedCount();
}}
function setZipMode(mode){{clearSelectedHistory();document.getElementById('zip_mode').value=mode;document.getElementById('zip_form').submit();}}
async function saveUrlsViaShortcutList(urls){{
  try{{
    if(!Array.isArray(urls)) urls=[urls];
    urls=urls.filter(u=>u&&String(u).trim());
    if(!urls.length){{alert('没有可保存的图片/视频');return;}}
    const fullUrls=urls.map(u=>new URL(String(u).trim(), window.location.origin).href);
    const res=await fetch('/shortcut_save_list',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{urls:fullUrls}})}});
    const data=await res.json();
    if(!data.ok){{alert(data.error||'生成保存清单失败');return;}}
    const listUrl=new URL(data.list_url, window.location.origin).href;
    const shortcutUrl='shortcuts://run-shortcut?name='+encodeURIComponent('保存素材到相册')+'&input=text&text='+encodeURIComponent(listUrl);
    clearSelectedHistory();
    window.location.href=shortcutUrl;
  }}catch(e){{alert('保存到相册启动失败：'+e);}}
}}
function openManyForAndroid(urls){{urls.forEach((u,idx)=>setTimeout(()=>{{window.open(u,'_blank');}},idx*450));}}

async function saveDirectUrlToAlbum(url){{
  try{{
    if(!url){{alert('没有可保存的文件');return;}}
    const fullUrl = new URL(String(url).trim(), window.location.origin).href;
    if(isIOS()){{
      // 不走前端异步生成，直接交给后端生成清单并 302 打开快捷指令。
      // 这样最接近老版本，并避免 iPhone 把参数丢掉。
      clearSelectedHistory();
      window.location.href = '/shortcut_from_url?url=' + encodeURIComponent(fullUrl);
    }}else{{
      clearSelectedHistory();
      window.open(fullUrl, '_blank');
    }}
  }}catch(e){{alert('保存启动失败：'+e);}}
}}
async function batchSmartSave(mode){{
  let ids=checkedTaskIds();
  if(!ids.length){{alert('请先勾选要保存的任务');return;}}
  if(isIOS()){{
    closeSaveModal();
    // iPhone 直接跳后端，由后端创建清单并重定向到快捷指令。
    // 不在前端 fetch，避免 Safari/快捷指令丢失 input=text 参数。
    clearSelectedHistory();
    window.location.href = '/shortcut_from_tasks?mode=' + encodeURIComponent(mode) + '&ids=' + encodeURIComponent(ids.join(','));
    return;
  }}
  const res=await fetch('/api/save_urls?mode='+encodeURIComponent(mode)+'&ids='+encodeURIComponent(ids.join(',')));
  const data=await res.json();
  if(!data.urls||!data.urls.length){{alert('没有找到可保存的文件。请确认任务已完成，并选择了正确版本。');return;}}
  closeSaveModal();
  clearSelectedHistory();
  openManyForAndroid(data.urls);
}}
let __saveModalScrollY=0;
function __lockPageForModal(){{
  __saveModalScrollY = window.scrollY || document.documentElement.scrollTop || 0;
  document.documentElement.classList.add('modal-open');
  document.body.classList.add('modal-open');
  document.body.style.position='fixed';
  document.body.style.top='-' + __saveModalScrollY + 'px';
  document.body.style.left='0';
  document.body.style.right='0';
  document.body.style.width='100%';
}}
function __unlockPageForModal(){{
  document.documentElement.classList.remove('modal-open');
  document.body.classList.remove('modal-open');
  document.body.style.position='';
  document.body.style.top='';
  document.body.style.left='';
  document.body.style.right='';
  document.body.style.width='';
  window.scrollTo(0, __saveModalScrollY || 0);
}}
function openSaveModal(){{
  const boxes = checkedTaskBoxes();
  if(!boxes.length){{alert('请先勾选要保存的任务');return;}}
  const imageCount = boxes.filter(b => (b.dataset.mediaKind || '') === '图片').length;
  const videoCount = boxes.filter(b => (b.dataset.mediaKind || '') === '视频').length;
  if(imageCount > 0 && videoCount > 0){{
    alert('你当前选了 '+imageCount+' 个图片、'+videoCount+' 个视频。\\n为了防止误操作，请一次只选择图片，或者一次只选择视频。');
    return;
  }}
  const wantImage = imageCount > 0;
  const selectedInfo=document.getElementById('modal_selected_count');
  if(selectedInfo) selectedInfo.textContent = wantImage ? ('将保存你勾选的 '+imageCount+' 个图片。') : ('将保存你勾选的 '+videoCount+' 个视频。');
  document.querySelectorAll('.opt-image').forEach(el => el.classList.toggle('hidden-version', !wantImage));
  document.querySelectorAll('.opt-video').forEach(el => el.classList.toggle('hidden-version', wantImage));
  const firstVisible = Array.from(document.querySelectorAll('input[name="save_version"]')).find(r => !r.closest('label').classList.contains('hidden-version'));
  if(firstVisible) firstVisible.checked = true;
  __lockPageForModal();
  document.getElementById('save_modal').classList.add('show');
}}
function closeSaveModal(){{
  const m=document.getElementById('save_modal');
  if(m) m.classList.remove('show');
  __unlockPageForModal();
}}
document.addEventListener('touchmove', function(e){{
  const m=document.getElementById('save_modal');
  if(m && m.classList.contains('show') && e.target===m){{ e.preventDefault(); }}
}}, {{passive:false}});
function confirmSaveVersion(){{
  const checked=document.querySelector('input[name="save_version"]:checked');
  if(!checked){{alert('请选择保存版本');return;}}
  batchSmartSave(checked.value);
}}
function saveOneTask(id){{
  allCurrentTaskBoxes().forEach(b=>{{ b.checked=(String(b.value)===String(id)); }});
  syncStoreFromBoxes();
  updateSelectedCount();
  openSaveModal();
}}
async function rerunIds(ids){{
  if(!ids || !ids.length){{alert('请先勾选要重新执行的任务');return;}}
  if(!confirm('确认重新执行选中的 '+ids.length+' 个任务吗？')) return;
  const res=await fetch('/rerun_tasks',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{ids:ids}})}});
  const data=await res.json();
  if(!data.ok){{alert(data.error||'重新执行失败');return;}}
  alert('已加入等待队列：'+data.count+' 个');
  location.reload();
}}
function rerunSelected(){{rerunIds(checkedTaskIds());}}
function rerunOne(id){{rerunIds([id]);}}
async function deleteTask(id){{
  if(!confirm('确认删除这个任务及相关文件？文件会移动到回收站。')) return;
  if(!confirm('再次确认：删除后历史页面将不显示该任务。继续吗？')) return;
  try{{
    const res = await fetch('/delete_task/' + encodeURIComponent(id), {{method:'POST'}});
    const data = await res.json();
    if(!data.ok){{alert(data.error || '删除失败');return;}}
    const message = '已移动到回收站。移动 ' + data.moved + ' 个文件，跳过 ' + data.skipped + ' 个文件。';
    window.location.href = '/history?message=' + encodeURIComponent(message);
  }}catch(e){{
    alert('删除失败：' + e);
  }}
}}
async function deleteSelectedTasks(){{
  const ids=checkedTaskIds();
  if(!ids.length){{alert('请先勾选要删除的任务');return;}}
  if(!confirm('确认删除选中的 '+ids.length+' 个任务吗？文件会移动到回收站。')) return;
  if(!confirm('再次确认删除？删除后历史页将不显示，可在回收站查看。')) return;
  try{{
    const res=await fetch('/delete_tasks',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{ids:ids}})}});
    const data=await res.json();
    if(!data.ok){{alert(data.error||'批量删除失败');return;}}
    clearSelectedHistory();
    let message='已删除 '+data.deleted+' 个任务，文件已移动到回收站';
    if(data.skipped) message += '，跳过 '+data.skipped+' 个';
    if(data.failed) message += '，失败 '+data.failed+' 个';
    window.location.href='/history?message='+encodeURIComponent(message);
  }}catch(e){{
    alert('批量删除失败：'+e);
  }}
}}
document.addEventListener('input', function(e){{if(e.target && e.target.classList && e.target.classList.contains('task-check')) updateSelectedCount();}});
document.addEventListener('change', function(e){{if(e.target && e.target.classList && e.target.classList.contains('task-check')) updateSelectedCount();}});
document.addEventListener('click', function(e){{if(e.target && e.target.classList && e.target.classList.contains('task-check')) setTimeout(updateSelectedCount, 0);}});
document.addEventListener('DOMContentLoaded', function(){{
  restoreSelectedBoxes();
  updateSelectedCount();
  setTimeout(function(){{restoreSelectedBoxes(); updateSelectedCount();}}, 300);
  const uploadCategory = document.querySelector('#easy_upload_form select[name="category"]');
  if(uploadCategory) syncUploadFileInput(uploadCategory, false);
}});

function validateEasyText(form, msg){{
  const ta = form.querySelector('textarea[name="links"]');
  if(!ta || !ta.value.trim()){{
    alert('请粘贴链接');
    if(ta) ta.focus();
    return false;
  }}
  return lockEasySubmit(form);
}}
function validateEasyUpload(form){{
  const cat = form.querySelector('select[name="category"]');
  const files = form.querySelector('input[type="file"]');
  if(!cat || !cat.value){{ alert('请选择任务类型'); if(cat) cat.focus(); return false; }}
  if(!files || !files.files || files.files.length === 0){{ alert('请选择文件'); return false; }}
  return lockEasySubmit(form);
}}
function syncUploadFileInput(categorySelect, notify){{
  const form = categorySelect ? categorySelect.closest('form') : null;
  const files = form ? form.querySelector('input[type="file"]') : null;
  const label = form ? form.querySelector('#upload_file_label') : null;
  const hint = form ? form.querySelector('#upload_type_hint') : null;
  if(!files) return;
  const isVideo = categorySelect.value === '自拍视频';
  files.accept = isVideo ? 'video/*' : 'image/*';
  if(label) label.textContent = isVideo ? '请选择视频，可多选' : '请选择照片，可多选';
  files.value = '';
  if(hint){{
    hint.textContent = notify ? '上传类型已切换，请重新选择文件' : '';
    hint.style.display = notify ? 'block' : 'none';
  }}
}}
function lockEasySubmit(form){{
  if(!form || form.dataset.submitting === '1') return false;
  form.dataset.submitting = '1';
  const button = form.querySelector('button[type="submit"]');
  if(button){{
    button.disabled = true;
    button.textContent = '上传中，请勿关闭页面...';
  }}
  let progress = form.querySelector('.submit-progress');
  if(!progress){{
    progress = document.createElement('div');
    progress.className = 'submit-progress';
    form.appendChild(progress);
  }}
  progress.textContent = '上传中，请勿关闭页面...';
  progress.classList.add('show');
  return true;
}}

</script>
</head><body class="page-{h(page_class or active)}"><div class="container"><div class="topbar"><h1>图片视频自动处理</h1><a class="logout-link" href="/logout">退出登录</a></div>{nav(active)}{body}<div class="bottom-nav">
  <a class="{active_home}" href="/">🏠<br>首页</a>
  <a class="{active_queue}" href="/queue">🔄<br>处理中</a>
  <a class="{active_history}" href="/history">🕘<br>历史</a>
  <a class="{active_trash}" href="/trash">🗑️<br>回收站</a>
</div><div class="easy-bottom-space"></div></div></body></html>
"""


def output_label(k):
    return str(k or "").replace("成品","").replace("路径","").replace("（","").replace("）","").replace("_","")

def preferred_preview_path(outputs: dict):
    prefer = [
        "成品视频路径（无水印）",
        "成品图片路径（无水印_1比1）",
        "成品图片路径（无水印）",
        "成品视频路径（chibakanna）",
        "成品图片路径（chibakanna_1比1）",
        "成品图片路径（chibakanna）",
        "成品视频路径（招财猫）",
        "成品图片路径（招财猫_1比1）",
        "成品图片路径（招财猫）",
        "成品视频路径（原视频）",
        "成品图片路径（原图）",
    ]
    for k in prefer:
        p = outputs.get(k)
        if p and path_exists(p):
            return p
    for k, p in outputs.items():
        if "文案" not in k and p and path_exists(p):
            return p
    return ""

def is_previewable(path):
    ext = os.path.splitext(str(path or "").lower())[1]
    return ext in IMAGE_EXTS or ext in VIDEO_EXTS or ext == ".txt"

def task_display_product_name(task):
    detected = str(task.get("product_name_detected") or "").strip()
    entered = str(task.get("product_name_input") or "").strip()
    suffix_match = re.search(r"(\d{2}_\d{2})$", entered)
    product = detected or entered or "未命名"
    if suffix_match and not re.search(r"\d{2}_\d{2}$", product):
        product = f"{product} {suffix_match.group(1)}"
    return product

def task_original_url(task):
    category = str(task.get("category") or "")
    source_type = str(task.get("source_type") or "")
    if category in {"自拍图", "自拍视频"} or source_type == "file":
        return ""
    for key in ["source_url", "original_url", "url", "source"]:
        value = str(task.get(key) or "").strip()
        if value.lower().startswith(("http://", "https://")):
            return value
    return ""

def render_task_item(task, checkbox=True):
    outputs = get_output_paths_for_task(task)
    thumb = task.get("thumbnail_path") or ""
    has_outputs = bool(outputs)
    status_val = str(task.get("status") or "")
    need_rerun = (status_val == "失败") or (status_val == "已完成" and not has_outputs)
    if thumb and path_exists(thumb):
        thumb_html = f'<img class="thumb" src="/thumbnail/{task["id"]}" loading="lazy">'
    else:
        thumb_html = '<div class="thumb thumb-empty">无图</div>'

    product = task_display_product_name(task)
    product_match = re.match(r"^(.*?)(\d{2}_\d{2})$", str(product).strip())
    if product_match:
        product_html = (
            f'<span class="task-title-name">{h(product_match.group(1).rstrip())}</span>'
            f'<span class="task-title-index">{h(product_match.group(2))}</span>'
        )
    else:
        product_html = f'<span class="task-title-name">{h(product)}</span>'
    media_kind = task.get("media_kind") or ""
    cb = f'<span class="task-select"><input class="task-check" type="checkbox" name="task_ids" value="{task["id"]}" data-media-kind="{h(media_kind)}" onchange="updateSelectedCount()" onclick="setTimeout(updateSelectedCount,0)"></span>' if checkbox else ""

    preview_path = preferred_preview_path(outputs)
    preview_btn = f'<a class="btn btn3" href="/preview?path={h(preview_path)}&task_id={task["id"]}">预览</a>' if preview_path else ''
    original_url = task_original_url(task)
    source_btn = f'<a class="btn btn4" href="{h(original_url)}" target="_blank" rel="noopener">查看原链接</a>' if original_url else ''
    save_btn = f'<button type="button" onclick="saveOneTask({task["id"]})">保存</button>' if has_outputs else ''
    rerun_btn = f'<button type="button" class="btn4" onclick="rerunOne({task["id"]})">重跑</button>' if need_rerun else ''
    action_html = preview_btn + source_btn + save_btn + rerun_btn
    action_class = "card-actions"
    if action_html.count("</") <= 1:
        action_class += " only-one"

    more_links = ""
    seen_more_paths = set()
    output_items = list(outputs.items())
    output_items.sort(key=lambda item: ("_" not in str(item[0]), str(item[0])))
    for k, p in output_items:
        real_p = physical_path(p)
        path_key = os.path.normcase(os.path.abspath(real_p)) if real_p else ""
        if path_key and path_key in seen_more_paths:
            continue
        if path_key:
            seen_more_paths.add(path_key)
        label = output_label(k)
        if is_previewable(p):
            more_links += f'<a class="btn btn3" href="/preview?path={h(p)}&task_id={task["id"]}">{h(label)}</a>'
        if is_image_file(real_p) or is_video_file(real_p):
            ios_u = '/ios_save?path=' + quote(real_p, safe='')
            more_links += f'<button type="button" class="btn btn2" onclick="saveDirectUrlToAlbum(\'{h(ios_u)}\')">保存</button>'
        else:
            more_links += f'<a class="btn btn2" onclick="clearSelectedHistory()" href="/download?path={h(p)}">下载</a>'
    more_links += f'<button type="button" class="btn btn-danger" onclick="deleteTask({task["id"]})">删除这个任务</button>'

    date_short = str(task.get("created_at") or "")
    if len(date_short) >= 16:
        date_short = date_short[5:16]
    status_label = '需要重跑' if need_rerun else h(status_val)
    status_class = 'status need-rerun' if need_rerun else 'status'
    return f"""
    <div class="task-card">
      <div class="thumb-wrap">{cb}{thumb_html}</div>
      <div class="task-main">
        <div class="task-title">{product_html}</div>
        <div class="task-meta"><span class="{status_class}">{status_label}</span><span class="task-cat">{h(task.get('category'))}</span><span class="task-date">{h(date_short)}</span></div>
        <div class="{action_class}">{action_html}</div>
        <details class="more-mini"><summary>更多版本</summary><div class="more-links">{more_links or '<span class="small">暂无输出文件</span>'}</div></details>
      </div>
    </div>
    """


# =========================
# Routes
# =========================

# ============================================================
# iPhone 批量保存：生成 URL 清单 txt，快捷指令读取后逐个保存
# ============================================================
SHORTCUT_LIST_DIR = os.path.join(WEB_DATA_DIR, "shortcut_lists")
os.makedirs(SHORTCUT_LIST_DIR, exist_ok=True)

def _shortcut_clean_urls(urls):
    out = []
    seen = set()
    for u in urls or []:
        u = str(u or "").strip()
        if not u:
            continue
        if "/ios_save" not in u and "/download" not in u and "/inline" not in u:
            continue
        if u not in seen:
            seen.add(u)
            out.append(u)
    return out

@app.post("/shortcut_save_list")
def shortcut_save_list(payload: dict):
    urls = _shortcut_clean_urls(payload.get("urls", []))
    if not urls:
        return JSONResponse({"ok": False, "error": "没有可保存的文件URL"}, status_code=400)
    token = uuid.uuid4().hex
    txt_path = os.path.join(SHORTCUT_LIST_DIR, token + ".txt")
    with open(txt_path, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(urls))
    return {"ok": True, "count": len(urls), "list_url": f"/shortcut_list/{token}.txt"}

@app.get("/shortcut_list/{token}.txt", response_class=PlainTextResponse)
def shortcut_list_file(token: str):
    token = re.sub(r"[^a-fA-F0-9]", "", str(token or ""))
    if not token:
        raise HTTPException(status_code=404, detail="清单不存在")
    txt_path = os.path.join(SHORTCUT_LIST_DIR, token + ".txt")
    if not os.path.exists(txt_path):
        raise HTTPException(status_code=404, detail="清单不存在")
    with open(txt_path, "r", encoding="utf-8") as f:
        content = f.read()
    return PlainTextResponse(content, media_type="text/plain; charset=utf-8")


def _write_shortcut_url_list(urls):
    """写入快捷指令清单，返回 /shortcut_list/xxx.txt。"""
    urls = _shortcut_clean_urls(urls)
    if not urls:
        return ""
    token = uuid.uuid4().hex
    txt_path = os.path.join(SHORTCUT_LIST_DIR, token + ".txt")
    with open(txt_path, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(urls))
    return f"/shortcut_list/{token}.txt"

def _shortcut_redirect_response(request: Request, urls):
    """创建清单并跳转到 iPhone 快捷指令。
    旧快捷指令需要收到：一个 txt 清单 URL。
    """
    list_url = _write_shortcut_url_list(urls)
    if not list_url:
        return HTMLResponse(
            html_layout('<div class="card"><h2>没有找到可保存的文件</h2><p class="small">请确认任务已完成，并选择了正确版本。</p><a class="btn btn2" href="javascript:history.back()">返回</a></div>', "history"),
            status_code=404
        )
    full_list_url = str(request.url_for("shortcut_list_file", token=os.path.basename(list_url).replace(".txt", "")))
    shortcut_url = (
        "shortcuts://run-shortcut?"
        "name=" + quote("保存素材到相册", safe="") +
        "&input=text&text=" + quote(full_list_url, safe="")
    )
    return RedirectResponse(shortcut_url, status_code=303)

@app.get("/shortcut_from_tasks")
def shortcut_from_tasks(request: Request, ids: str = "", mode: str = "image_zhaocaimao"):
    task_ids = []
    for x in str(ids or "").split(","):
        try:
            task_ids.append(int(x))
        except Exception:
            pass
    urls = _collect_save_urls_for_task_ids(request, task_ids, mode)
    return _shortcut_redirect_response(request, urls)

@app.get("/shortcut_from_url")
def shortcut_from_url(request: Request, url: str = ""):
    url = str(url or "").strip()
    if url.startswith("/"):
        url = str(request.base_url).rstrip("/") + url
    elif url and not is_url(url):
        url = str(request.base_url).rstrip("/") + "/" + url.lstrip("/")
    return _shortcut_redirect_response(request, [url])

@app.get("/ios_shortcut", response_class=HTMLResponse)
def ios_shortcut_guide():
    body = """
<div class="card">
  <h2>iPhone 批量保存快捷指令</h2>
  <div class="ios-tips"><b>快捷指令名称必须完全一致：</b><br>保存素材到相册</div>
  <ol class="guide-list">
    <li>新建快捷指令，名称改成：<b>保存素材到相册</b></li>
    <li>动作1：<b>获取 URL 内容</b>，URL 选择：<b>快捷指令输入</b></li>
    <li>动作2：<b>分割文本</b>，文本选择：<b>URL 内容</b>，分隔符：<b>新行</b></li>
    <li>动作3：<b>重复每一项</b>，重复对象：<b>分割文本</b></li>
    <li>在重复里面：<b>获取 URL 内容</b>，URL 选择：<b>重复项目</b></li>
    <li>在重复里面：<b>保存到相簿/照片</b>，内容选择：<b>URL 内容</b>，相簿选择：最近项目</li>
  </ol>
  <p class="small">以后在历史页勾选多个任务，点击保存版本，系统会自动打开快捷指令批量保存到相册。</p>
  <a class="btn btn2" href="javascript:history.back()">返回</a>
</div>
"""
    return HTMLResponse(html_layout(body, "history"))

@app.get("/login", response_class=HTMLResponse)
def login_get(request: Request):
    if is_logged_in(request):
        return RedirectResponse("/", status_code=303)
    return HTMLResponse(login_page())

@app.post("/login")
def login_post(username: str = Form(""), password: str = Form("")):
    if username == WEB_USERNAME and password == WEB_PASSWORD:
        resp = RedirectResponse("/", status_code=303)
        resp.set_cookie(
            LOGIN_COOKIE_NAME,
            make_login_token(),
            max_age=LOGIN_COOKIE_DAYS * 24 * 3600,
            httponly=True,
            samesite="lax",
        )
        return resp
    return HTMLResponse(login_page("用户名或密码不正确"), status_code=401)

@app.get("/logout")
def logout():
    resp = RedirectResponse("/login", status_code=303)
    resp.delete_cookie(LOGIN_COOKIE_NAME)
    return resp

@app.get("/health")
def health():
    return {"ok": True}

@app.on_event("startup")
def startup():
    init_db()

@app.get("/", response_class=HTMLResponse)
def home():
    counts = task_counts()
    recent = query_tasks(limit=4)
    recent_html = "".join(render_task_item(t, checkbox=False) for t in recent) or '<p class="small">暂无任务。</p>'
    body = f"""
<div class="card home-status-card">
  <div class="easy-status">
    <span>等待中 {counts['等待中']}</span>
    <span>处理中 {counts['处理中']}</span>
    <span>已完成 {counts['已完成']}</span>
    <span>失败 {counts['失败']}</span>
  </div>
  <p class="small"><b>{h(_last_run.get('status'))}</b> {h(_last_run.get('time'))}　{h(_last_run.get('message') or '')}</p>
</div>

<div class="easy-grid home-easy-grid">
  <div class="easy-card image">
    <h2>📷 商品图片</h2>
    <p>乐天、Yahoo、PLAZA、Lemon8、Instagram图片帖、图片直链。</p>
    <div class="easy-tip">可以直接粘贴整段分享文案；Instagram 多图链接会尽量自动识别真实张数，并一次处理全部图片。</div>
    <a class="btn easy-big-btn" href="/easy/image">开始处理图片</a>
  </div>
  <div class="easy-card video">
    <h2>🎬 线上视频</h2>
    <p>Instagram Reel、TikTok、YouTube 等视频链接。</p>
    <div class="easy-tip">粘贴一个或多个视频链接，一行一个即可。</div>
    <a class="btn easy-big-btn" href="/easy/video">开始处理视频</a>
  </div>
  <div class="easy-card upload">
    <h2>📁 上传文件</h2>
    <p>上传手机里的自拍图或自拍视频，可一次选择多个文件。</p>
    <div class="easy-tip">上传前只需要选择：自拍图 / 自拍视频。</div>
    <a class="btn easy-big-btn" href="/easy/upload">上传文件</a>
  </div>
</div>

<div class="easy-card camp" style="margin-top:14px;">
  <h2>🏕️ 露营视频</h2>
  <p>适合线上链接下载的露营/户外视频。按“露营视频”分类处理。</p>
  <a class="btn easy-big-btn" href="/easy/camp">处理露营视频</a>
</div>

<div class="card">
  <h2>🧾 发票 / 小票管理</h2>
  <p class="small">上传图片或 PDF，自动 OCR 后可人工修正并搜索商品、日期和店铺。</p>
  <a class="btn btn4" href="/receipts">打开小票管理</a>
</div>

<div class="card">
  <h2>最近任务</h2>
  {recent_html}
</div>
"""
    return HTMLResponse(html_layout(body, "home", "home-dashboard"))



@app.get("/easy/image", response_class=HTMLResponse)
def easy_image(error: str = ""):
    alert_script = f"<script>alert({json.dumps(error, ensure_ascii=False)});</script>" if error else ""
    body = f"""
<div class="card easy-form-card image">
  <h2>📷 商品图片</h2>
  <p class="small">乐天、Yahoo、PLAZA、Lemon8、Instagram图片帖、图片直链都可以。IG 多图会尽量自动识别真实张数并展开。</p>
  <form action="/submit_links" method="post" onsubmit="return validateEasyText(this, '请先粘贴商品分享文案或图片链接');">
    <input type="hidden" name="category" value="线上图片">
    <input type="hidden" name="crf" value="">
    <input type="hidden" name="preset" value="">
    <label>商品分享文案 / 图片链接</label>
    <textarea name="links" placeholder="可以直接粘贴整段分享文案，例如：&#10;商品标题&#10;[楽天] #Rakutenichiba&#10;https://item.rakuten.co.jp/xxxx"></textarea>
    <label>商品名，可不填</label>
    <input name="product_name" placeholder="不填时会尽量从分享文案里自动提取">
    <button type="submit">开始处理图片</button>
  </form>
  <a class="btn btn2" href="/">返回首页</a>
</div>
{alert_script}
"""
    return HTMLResponse(html_layout(body, "home"))

@app.get("/easy/video", response_class=HTMLResponse)
def easy_video(error: str = ""):
    alert_script = f"<script>alert({json.dumps(error, ensure_ascii=False)});</script>" if error else ""
    body = f"""
<div class="card easy-form-card video">
  <h2>🎬 线上视频</h2>
  <p class="small">适合 Instagram Reel、TikTok、YouTube 等视频链接。</p>
  <form action="/submit_links" method="post" onsubmit="return validateEasyText(this, '请先粘贴视频链接');">
    <input type="hidden" name="category" value="线上视频">
    <input type="hidden" name="crf" value="">
    <input type="hidden" name="preset" value="">
    <label>视频链接</label>
    <textarea name="links" placeholder="一个或多个视频链接，一行一个：&#10;https://www.instagram.com/reel/xxxx/&#10;https://www.tiktok.com/..."></textarea>
    <label>商品名，可不填</label>
    <input name="product_name" placeholder="不填自动识别">
    <button type="submit">开始处理视频</button>
  </form>
  <a class="btn btn2" href="/">返回首页</a>
</div>
{alert_script}
"""
    return HTMLResponse(html_layout(body, "home"))

@app.get("/easy/camp", response_class=HTMLResponse)
def easy_camp(error: str = ""):
    alert_script = f"<script>alert({json.dumps(error, ensure_ascii=False)});</script>" if error else ""
    body = f"""
<div class="card easy-form-card camp">
  <h2>🏕️ 露营视频</h2>
  <p class="small">适合线上链接下载的露营/户外视频。会按“露营视频”分类处理。</p>
  <form action="/submit_links" method="post" onsubmit="return validateEasyText(this, '请先粘贴露营视频链接');">
    <input type="hidden" name="category" value="露营视频">
    <input type="hidden" name="crf" value="">
    <input type="hidden" name="preset" value="">
    <label>露营视频链接</label>
    <textarea name="links" placeholder="一个或多个链接，一行一个"></textarea>
    <label>名称，可不填</label>
    <input name="product_name" placeholder="不填自动识别">
    <button type="submit">开始处理露营视频</button>
  </form>
  <a class="btn btn2" href="/">返回首页</a>
</div>
{alert_script}
"""
    return HTMLResponse(html_layout(body, "home"))

@app.get("/easy/upload", response_class=HTMLResponse)
def easy_upload(error: str = ""):
    alert_script = f"<script>alert({json.dumps(error, ensure_ascii=False)});</script>" if error else ""
    body = f"""
<div class="card easy-form-card upload">
  <h2>📁 上传文件</h2>
  <p class="small">上传手机里的自拍图或自拍视频，可一次选择多个文件。</p>
  <form id="easy_upload_form" action="/upload" method="post" enctype="multipart/form-data" onsubmit="return validateEasyUpload(this);">
    <label>上传类型</label>
    <select name="category" onchange="syncUploadFileInput(this, true)">
      <option value="自拍图" selected>自拍图</option>
      <option value="自拍视频">自拍视频</option>
    </select>
    <label id="upload_file_label">请选择照片，可多选</label>
    <input type="file" name="files" accept="image/*" multiple>
    <p id="upload_type_hint" class="small" style="display:none;color:#9a3412;font-weight:800;"></p>
    <label>商品名，可不填</label>
    <input name="product_name" placeholder="同一批同一商品时可填写">
    <button type="submit">上传并处理</button>
  </form>
  <a class="btn btn2" href="/">返回首页</a>
</div>
{alert_script}
"""
    return HTMLResponse(html_layout(body, "home"))

@app.get("/queue", response_class=HTMLResponse)
def queue():
    counts = task_counts()
    active = query_tasks(only_active=True, limit=120)
    active_html = "".join(render_task_item(t, checkbox=False) for t in active) or '<p class="small">暂无等待/处理中/失败任务。</p>'
    body = f"""
<div class="card">
  <div class="grid4">
    <div class="ok">等待中：{counts['等待中']}</div><div class="ok">处理中：{counts['处理中']}</div>
    <div class="ok">已完成：{counts['已完成']}</div><div class="warn">失败：{counts['失败']}</div>
  </div>
  <p><span class="status">{h(_last_run.get("status"))}</span> {h(_last_run.get("time"))}</p>
  <pre class="small">{h(_last_run.get("message") or "")}</pre>
  <a class="btn btn2" href="/run">启动/继续处理队列</a>
  <a class="btn btn4" href="/reset_processing">卡住时恢复队列</a>
  <a class="btn btn2" href="/queue">刷新</a>
  <a class="btn btn4" href="/import_history">导入历史Excel</a><a class="btn btn2" href="/regen_thumbnails">补生成缩略图</a>
</div>
<div class="card"><h2>处理中 / 等待中 / 失败</h2>{active_html}</div>
"""
    return HTMLResponse(html_layout(body, "queue"))


def query_tasks_count(q="", status="", category="", media_kind="", today_only=False):
    init_db()
    where = ["COALESCE(status,'')<>'已删除'"]
    args = []
    if q:
        like = f"%{q}%"
        where.append("(product_name_input LIKE ? OR product_name_detected LIKE ? OR source LIKE ? OR history_seq LIKE ? OR history_task_id LIKE ? OR note LIKE ?)")
        args += [like, like, like, like, like, like]
    if status:
        where.append("status=?")
        args.append(status)
    if category:
        where.append("category=?")
        args.append(category)
    if media_kind:
        where.append("media_kind=?")
        args.append(media_kind)
    if today_only:
        where.append("created_at LIKE ?")
        args.append(datetime.now().strftime("%Y-%m-%d") + "%")
    sql = "SELECT COUNT(*) c FROM tasks"
    if where:
        sql += " WHERE " + " AND ".join(where)
    with db_connect() as conn:
        row = conn.execute(sql, args).fetchone()
        return int(row["c"] if row else 0)

def query_tasks_page(q="", status="", category="", media_kind="", today_only=False, limit=20, offset=0):
    init_db()
    where = ["COALESCE(status,'')<>'已删除'"]
    args = []
    if q:
        like = f"%{q}%"
        where.append("(product_name_input LIKE ? OR product_name_detected LIKE ? OR source LIKE ? OR history_seq LIKE ? OR history_task_id LIKE ? OR note LIKE ?)")
        args += [like, like, like, like, like, like]
    if status:
        where.append("status=?")
        args.append(status)
    if category:
        where.append("category=?")
        args.append(category)
    if media_kind:
        where.append("media_kind=?")
        args.append(media_kind)
    if today_only:
        where.append("created_at LIKE ?")
        args.append(datetime.now().strftime("%Y-%m-%d") + "%")
    sql = "SELECT * FROM tasks"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY id DESC LIMIT ? OFFSET ?"
    args += [int(limit), int(offset)]
    with db_connect() as conn:
        return [dict(r) for r in conn.execute(sql, args).fetchall()]

@app.get("/history", response_class=HTMLResponse)
def history(q: str = "", status: str = "", category: str = "", media_kind: str = "", today: int = 0, view: str = "list", page: int = 1, message: str = ""):
    page_size = 20
    today_only = bool(int(today or 0))
    view = view if view in ["list", "grid"] else "list"
    page = max(1, int(page or 1))
    total = query_tasks_count(q=q, status=status, category=category, media_kind=media_kind, today_only=today_only)
    total_pages = max(1, (total + page_size - 1) // page_size)
    if page > total_pages:
        page = total_pages
    offset = (page - 1) * page_size
    rows = query_tasks_page(q=q, status=status, category=category, media_kind=media_kind, today_only=today_only, limit=page_size, offset=offset)
    task_html = "".join(render_task_item(t, checkbox=True) for t in rows) or '<p class="small">暂无结果。</p>'

    def build_url(**kwargs):
        params = {"q": q, "status": status, "category": category, "media_kind": media_kind, "today": 1 if today_only else 0, "view": view, "page": page}
        params.update(kwargs)
        arr = []
        for k, v in params.items():
            if v:
                arr.append(k + "=" + quote(str(v)))
        return "/history" + (("?" + "&".join(arr)) if arr else "")

    def chip(label, key, value):
        if key == "today":
            active = today_only
            target = 0 if today_only else 1
            href = build_url(today=target, page=1)
        elif key == "media_kind":
            active = (media_kind or "") == value
            target = "" if active else value
            href = build_url(media_kind=target, page=1)
        else:
            active = False
            href = build_url(page=1)
        return f'<a class="history-chip {"active" if active else ""}" href="{href}">{label}</a>'

    prev_link = build_url(page=page-1) if page > 1 else ""
    next_link = build_url(page=page+1) if page < total_pages else ""
    page_html = '<div class="page-row">'
    page_html += f'<a href="{prev_link}">上一页</a>' if prev_link else '<span>上一页</span>'
    page_html += f'<span class="current">{page} / {total_pages}</span>'
    page_html += f'<a href="{next_link}">下一页</a>' if next_link else '<span>下一页</span>'
    page_html += '</div>'

    list_link = build_url(view="list", page=1)
    grid_link = build_url(view="grid", page=1)
    body = f"""
{f'<div class="ok">{h(message)}</div>' if message else ''}
<div class="history-toolbar">
  <h2 style="margin-bottom:6px;">历史</h2>
  <form method="get" action="/history">
    <div class="history-search">
      <input name="q" value="{h(q)}" placeholder="搜索商品名 / 编号 / 链接">
      <input type="hidden" name="media_kind" value="{h(media_kind)}">
      <input type="hidden" name="today" value="{1 if today_only else 0}">
      <input type="hidden" name="view" value="{h(view)}">
      <button type="submit">搜索</button>
    </div>
  </form>
  <div class="history-filter-row">
    {chip("当天", "today", "")}
    {chip("图片", "media_kind", "图片")}
    {chip("视频", "media_kind", "视频")}
    <a class="history-chip" href="/history">全部</a>
  </div>
  <div class="history-summary">
    <div class="small">共 {total} 条，每页 {page_size} 条。已选 <b id="selected_count">0</b> 个。</div>
    <div class="view-switch">
      <a class="{'active' if view=='list' else ''}" href="{list_link}">一列</a>
      <a class="{'active' if view=='grid' else ''}" href="{grid_link}">两列</a>
    </div>
  </div>
  <div class="primary-actions">
    <button type="button" class="save-main" onclick="openSaveModal()">保存选中到相册</button>
  </div>
</div>

<div id="float_save_bar" class="float-save-bar">
  <div id="float_save_text" class="float-save-text">已选 0 个素材</div>
  <button type="button" onclick="openSaveModal()">保存到相册</button>
  <button type="button" class="delete-selected-btn" onclick="deleteSelectedTasks()">删除选中</button>
</div>

<form id="zip_form" action="/zip_selected" method="post">
  <input type="hidden" id="zip_mode" name="mode" value="all">
  <div class="card">
    <div class="select-row">
      <button type="button" class="select-btn" onclick="togglePageSelect()">全选/取消本页</button>
      <span id="selected_hint" class="small">勾选后点“保存选中到相册”</span>
    </div>
    <div class="task-list {view}-view">
      {task_html}
    </div>
    {page_html}
    <details class="zip-details">
      <summary>其他功能：ZIP打包下载</summary>
      <div class="zip-actions">
        <button type="button" onclick="setZipMode('all')">打包全部</button>
        <button type="button" onclick="setZipMode('no_watermark')">打包无水印</button>
        <button type="button" onclick="setZipMode('chibakanna')">打包chibakanna</button>
        <button type="button" onclick="setZipMode('zhaocaimao')">打包招财猫</button>
        <button type="button" onclick="setZipMode('copy')">只打包文案</button>
      </div>
    </details>
  </div>
</form>

<div id="save_modal" class="modal-mask" onclick="if(event.target===this) closeSaveModal()">
  <div class="modal-box" onclick="event.stopPropagation()">
    <h3>保存哪个版本？</h3>
    <p id="modal_selected_count" class="small">将保存你勾选的任务。</p>
    <p class="small">iPhone 会自动打开快捷指令保存到相册；安卓会依次下载。</p>
    <div class="version-grid">
      <label class="opt-image"><input type="radio" name="save_version" value="image_zhaocaimao_1比1" checked> 图片招财猫 1比1</label>
      <label class="opt-image"><input type="radio" name="save_version" value="image_zhaocaimao_原图比例"> 图片招财猫 原图比例</label>
      <label class="opt-image"><input type="radio" name="save_version" value="image_chibakanna_1比1"> 图片 chibakanna 1比1</label>
      <label class="opt-image"><input type="radio" name="save_version" value="image_chibakanna_原图比例"> 图片 chibakanna 原图比例</label>
      <label class="opt-image"><input type="radio" name="save_version" value="image_no_watermark_1比1"> 图片无水印 1比1</label>
      <label class="opt-image"><input type="radio" name="save_version" value="image_no_watermark_原图比例"> 图片无水印 原图比例</label>
      <label class="opt-image"><input type="radio" name="save_version" value="image_original"> 图片原图</label>
      <label class="opt-video"><input type="radio" name="save_version" value="zhaocaimao_9比16"> 视频招财猫 9:16</label>
      <label class="opt-video"><input type="radio" name="save_version" value="zhaocaimao_3比4"> 视频招财猫 3:4</label>
      <label class="opt-video"><input type="radio" name="save_version" value="chibakanna_9比16"> 视频 chibakanna 9:16</label>
      <label class="opt-video"><input type="radio" name="save_version" value="chibakanna_3比4"> 视频 chibakanna 3:4</label>
      <label class="opt-video"><input type="radio" name="save_version" value="no_watermark_9比16"> 视频无水印 9:16</label>
      <label class="opt-video"><input type="radio" name="save_version" value="no_watermark_3比4"> 视频无水印 3:4</label>
    </div>
    <div class="modal-actions">
      <button type="button" class="btn2" onclick="closeSaveModal()">取消</button>
      <button type="button" class="save-main" onclick="confirmSaveVersion()">确定保存</button>
    </div>
  </div>
</div>
"""
    return HTMLResponse(html_layout(body, "history"))

@app.get("/receipts", response_class=HTMLResponse)
def receipts_page(q: str = "", purchased_date: str = "", uploaded_date: str = "", message: str = ""):
    init_db()
    where = []
    args = []
    if q:
        like = f"%{q}%"
        where.append("(r.store_name LIKE ? OR r.store_branch LIKE ? OR EXISTS (SELECT 1 FROM receipt_items i WHERE i.receipt_id=r.id AND (i.product_name_ja LIKE ? OR i.product_name_cn LIKE ?)))")
        args += [like, like, like, like]
    if purchased_date:
        where.append("r.purchased_at LIKE ?")
        args.append(purchased_date + "%")
    if uploaded_date:
        where.append("r.uploaded_at LIKE ?")
        args.append(uploaded_date + "%")
    sql = "SELECT r.*, (SELECT COUNT(*) FROM receipt_items i WHERE i.receipt_id=r.id) item_count FROM receipts r"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY r.id DESC LIMIT 200"
    with db_connect() as conn:
        rows = [dict(x) for x in conn.execute(sql, args).fetchall()]
    cards = []
    for row in rows:
        cards.append(f"""
<div class="card">
  <h2>{h(row.get('store_name') or '未识别店铺')}</h2>
  <p class="small">购物：{h(row.get('purchased_at') or '未识别')}　上传：{h(row.get('uploaded_at') or '')}　商品 {int(row.get('item_count') or 0)} 件</p>
  <p class="small">付款：{h(row.get('payment_method') or '')}　合计：{h(row.get('paid_amount') if row.get('paid_amount') is not None else '')}</p>
  <a class="btn btn3" href="/receipts/{row['id']}/edit">查看 / 修正</a>
  <a class="btn btn2" href="/receipts/{row['id']}/file" target="_blank">查看原文件</a>
</div>""")
    ocr_hint = "已检测到 Tesseract OCR。" if find_tesseract_executable() else "未检测到 Tesseract：文件仍会保存，请在编辑页人工录入。"
    body = f"""
{f'<div class="ok">{h(message)}</div>' if message else ''}
<div class="card">
  <h2>🧾 上传小票</h2>
  <p class="small">{h(ocr_hint)}</p>
  <form action="/receipts/upload" method="post" enctype="multipart/form-data">
    <input type="file" name="file" accept="image/*,.pdf,application/pdf" required>
    <button type="submit">上传并识别</button>
  </form>
</div>
<div class="card">
  <h2>搜索小票</h2>
  <form method="get" action="/receipts">
    <label>商品名 / 店名</label><input name="q" value="{h(q)}">
    <label>购物日期</label><input type="date" name="purchased_date" value="{h(purchased_date)}">
    <label>上传日期</label><input type="date" name="uploaded_date" value="{h(uploaded_date)}">
    <button type="submit">搜索</button><a class="btn btn2" href="/receipts">清除</a>
  </form>
</div>
{''.join(cards) if cards else '<div class="card"><p class="small">暂无小票记录。</p></div>'}
<a class="btn btn2" href="/">返回首页</a>
"""
    return HTMLResponse(html_layout(body, "receipts"))

@app.post("/receipts/upload")
def receipt_upload(file: UploadFile = File(...)):
    file_path = save_receipt_upload(file)
    preprocessed_image_path = os.path.splitext(file_path)[0] + "_ocr_preprocessed.png"
    raw_text = extract_receipt_ocr(file_path, preprocessed_image_path)
    meta, items = parse_receipt_ocr(raw_text)
    if not meta.get("purchased_at"):
        filename_date = re.search(r"(20\d{2})(\d{2})(\d{2})", os.path.basename(file_path))
        time_match = re.search(r"(?<!\d)(\d{1,2})[:：](\d{2})(?::(\d{2}))?", raw_text)
        if filename_date:
            y, m, d = filename_date.groups()
            if time_match:
                hh, mm, ss = time_match.groups()
                meta["purchased_at"] = f"{y}-{m}-{d} {int(hh):02d}:{int(mm):02d}" + (f":{int(ss):02d}" if ss else "")
            else:
                meta["purchased_at"] = f"{y}-{m}-{d}"
    stamp = now_str()
    fields = [
        "purchased_at", "store_name", "store_branch", "cashier_name", "receipt_number", "payment_method",
        "subtotal_amount", "tax_amount", "tax_free_amount", "discount_amount", "points_used", "points_earned",
        "points_balance", "paid_amount", "change_amount",
    ]
    with db_connect() as conn:
        values = [meta.get(x) for x in fields]
        cur = conn.execute(
            f"INSERT INTO receipts (file_path, preprocessed_image_path, uploaded_at, {', '.join(fields)}, raw_ocr_text, created_at, updated_at) VALUES ({', '.join(['?'] * (len(fields) + 6))})",
            [file_path, preprocessed_image_path, stamp] + values + [raw_text, stamp, stamp],
        )
        receipt_id = cur.lastrowid
        for item in items:
            conn.execute("""
                INSERT INTO receipt_items
                (receipt_id, barcode, product_name_ja, product_name_cn, quantity, unit_price, total_price, tax_rate, is_tax_free, category, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (receipt_id, item.get("barcode"), item.get("product_name_ja"), item.get("product_name_cn"), item.get("quantity"), item.get("unit_price"), item.get("total_price"), item.get("tax_rate"), int(item.get("is_tax_free") or 0), item.get("category"), stamp))
        conn.commit()
    message = "上传完成，请检查并修正识别结果。" if raw_text else "文件已保存；当前无可用OCR，请人工录入。"
    return RedirectResponse(f"/receipts/{receipt_id}/edit?message={quote(message)}", status_code=303)

def receipt_input(label, name, value="", input_type="text"):
    return f'<label>{h(label)}</label><input type="{h(input_type)}" name="{h(name)}" value="{h(value if value is not None else "")}">'

@app.get("/receipts/{receipt_id}/edit", response_class=HTMLResponse)
def receipt_edit_page(receipt_id: int, message: str = ""):
    receipt, items = get_receipt(receipt_id)
    if not receipt:
        raise HTTPException(status_code=404, detail="小票不存在")
    rows = []
    display_items = items + [{} for _ in range(max(3, 8 - len(items)))]
    for index, item in enumerate(display_items):
        rows.append(f"""
<div class="card">
  <b>商品 {index + 1}</b>
  <input name="item_{index}_product_name_ja" placeholder="日文商品名" value="{h(item.get('product_name_ja') or '')}">
  <input name="item_{index}_product_name_cn" placeholder="中文商品名" value="{h(item.get('product_name_cn') or '')}">
  <input name="item_{index}_barcode" placeholder="条码" value="{h(item.get('barcode') or '')}">
  <input name="item_{index}_quantity" type="number" step="0.01" placeholder="数量" value="{h(item.get('quantity') if item.get('quantity') is not None else '')}">
  <input name="item_{index}_unit_price" type="number" step="0.01" placeholder="单价" value="{h(item.get('unit_price') if item.get('unit_price') is not None else '')}">
  <input name="item_{index}_total_price" type="number" step="0.01" placeholder="合计" value="{h(item.get('total_price') if item.get('total_price') is not None else '')}">
  <input name="item_{index}_tax_rate" type="number" step="0.01" placeholder="税率" value="{h(item.get('tax_rate') if item.get('tax_rate') is not None else '')}">
  <label><input name="item_{index}_is_tax_free" type="checkbox" value="1" {'checked' if item.get('is_tax_free') else ''} style="width:auto">免税</label>
  <input name="item_{index}_category" placeholder="分类" value="{h(item.get('category') or '')}">
</div>""")
    fields_html = "".join([
        receipt_input("店名", "store_name", receipt.get("store_name")), receipt_input("分店", "store_branch", receipt.get("store_branch")),
        receipt_input("购物时间", "purchased_at", receipt.get("purchased_at")), receipt_input("店员", "cashier_name", receipt.get("cashier_name")),
        receipt_input("小票番号", "receipt_number", receipt.get("receipt_number")), receipt_input("支付方式", "payment_method", receipt.get("payment_method")),
    ])
    amount_fields = [("小计", "subtotal_amount"), ("税额", "tax_amount"), ("免税金额", "tax_free_amount"), ("折扣", "discount_amount"), ("使用积分", "points_used"), ("获得积分", "points_earned"), ("积分余额", "points_balance"), ("付款金额", "paid_amount"), ("找零", "change_amount")]
    fields_html += "".join(receipt_input(label, name, receipt.get(name), "number") for label, name in amount_fields)
    original_preview = f'<img src="/receipts/{receipt_id}/preview/original" style="max-width:100%;max-height:520px;border-radius:12px">'
    processed_preview = f'<img src="/receipts/{receipt_id}/preview/preprocessed" style="max-width:100%;max-height:520px;border-radius:12px">' if receipt.get("preprocessed_image_path") else '<p class="small">无预处理图。</p>'
    body = f"""
{f'<div class="ok">{h(message)}</div>' if message else ''}
<div class="card"><h2>编辑小票 #{receipt_id}</h2><a class="btn btn2" href="/receipts/{receipt_id}/file" target="_blank">查看原文件</a></div>
<form method="post" action="/receipts/{receipt_id}/edit">
<div class="card"><h2>原图</h2>{original_preview}<h2 style="margin-top:16px">预处理图</h2>{processed_preview}</div>
<div class="card">{fields_html}<label>OCR 原文</label><textarea name="raw_ocr_text">{h(receipt.get('raw_ocr_text') or '')}</textarea></div>
<input type="hidden" name="item_count" value="{len(display_items)}">
{''.join(rows)}
<button type="submit">保存修正</button><a class="btn btn2" href="/receipts">返回列表</a>
</form>"""
    return HTMLResponse(html_layout(body, "receipts"))

@app.post("/receipts/{receipt_id}/edit")
async def receipt_edit_save(receipt_id: int, request: Request):
    receipt, _ = get_receipt(receipt_id)
    if not receipt:
        raise HTTPException(status_code=404, detail="小票不存在")
    form = await request.form()
    text_fields = ["purchased_at", "store_name", "store_branch", "cashier_name", "receipt_number", "payment_method", "raw_ocr_text"]
    number_fields = ["subtotal_amount", "tax_amount", "tax_free_amount", "discount_amount", "points_used", "points_earned", "points_balance", "paid_amount", "change_amount"]
    values = [str(form.get(x) or "").strip() for x in text_fields] + [receipt_number(form.get(x)) for x in number_fields] + [now_str(), receipt_id]
    set_sql = ", ".join([f"{x}=?" for x in text_fields + number_fields] + ["updated_at=?"])
    with db_connect() as conn:
        conn.execute(f"UPDATE receipts SET {set_sql} WHERE id=?", values)
        conn.execute("DELETE FROM receipt_items WHERE receipt_id=?", (receipt_id,))
        item_count = min(100, max(0, int(form.get("item_count") or 0)))
        for index in range(item_count):
            name_ja = str(form.get(f"item_{index}_product_name_ja") or "").strip()
            name_cn = str(form.get(f"item_{index}_product_name_cn") or "").strip()
            barcode = str(form.get(f"item_{index}_barcode") or "").strip()
            if not (name_ja or name_cn or barcode):
                continue
            conn.execute("""
                INSERT INTO receipt_items
                (receipt_id, barcode, product_name_ja, product_name_cn, quantity, unit_price, total_price, tax_rate, is_tax_free, category, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (receipt_id, barcode, name_ja, name_cn, receipt_number(form.get(f"item_{index}_quantity")), receipt_number(form.get(f"item_{index}_unit_price")), receipt_number(form.get(f"item_{index}_total_price")), receipt_number(form.get(f"item_{index}_tax_rate")), 1 if form.get(f"item_{index}_is_tax_free") else 0, str(form.get(f"item_{index}_category") or "").strip(), now_str()))
        conn.commit()
    return RedirectResponse(f"/receipts/{receipt_id}/edit?message={quote('已保存修正')}", status_code=303)

@app.get("/receipts/{receipt_id}/file")
def receipt_file(receipt_id: int):
    receipt, _ = get_receipt(receipt_id)
    if not receipt or not path_exists(receipt.get("file_path")):
        raise HTTPException(status_code=404, detail="小票文件不存在")
    path = physical_path(receipt["file_path"])
    return FileResponse(path, filename=os.path.basename(path))

@app.get("/receipts/{receipt_id}/preview/{kind}")
def receipt_preview_file(receipt_id: int, kind: str):
    receipt, _ = get_receipt(receipt_id)
    key = "preprocessed_image_path" if kind == "preprocessed" else "file_path"
    if not receipt or not path_exists(receipt.get(key)):
        raise HTTPException(status_code=404, detail="小票图片不存在")
    return FileResponse(physical_path(receipt[key]), media_type="image/png" if kind == "preprocessed" else None)

@app.post("/delete_task/{task_id}")
def delete_task(task_id: int):
    result = soft_delete_task(task_id)
    return JSONResponse(result, status_code=200 if result.get("ok") else 400)

@app.post("/delete_tasks")
def delete_tasks(payload: dict):
    ids = payload.get("ids") if isinstance(payload, dict) else []
    if not isinstance(ids, list) or not ids:
        return JSONResponse({"ok": False, "error": "没有选择任务"}, status_code=400)
    deleted = 0
    skipped = 0
    failed = 0
    details = []
    for raw_id in ids:
        try:
            task_id = int(raw_id)
        except Exception:
            failed += 1
            details.append({"id": raw_id, "ok": False, "error": "任务ID无效"})
            continue
        result = soft_delete_task(task_id)
        error = str(result.get("error") or "")
        if result.get("ok"):
            deleted += 1
        elif "处理中" in error:
            skipped += 1
        else:
            failed += 1
        details.append({"id": task_id, **result})
    return JSONResponse({
        "ok": True,
        "deleted": deleted,
        "skipped": skipped,
        "failed": failed,
        "details": details,
    })

@app.get("/trash", response_class=HTMLResponse)
def trash(message: str = ""):
    cards = []
    for entry in list_trash_entries():
        manifest = entry["manifest"]
        moved = manifest.get("moved") if isinstance(manifest.get("moved"), list) else []
        skipped = manifest.get("skipped") if isinstance(manifest.get("skipped"), list) else []
        errors = manifest.get("errors") if isinstance(manifest.get("errors"), list) else []
        manifest_text = json.dumps(manifest, ensure_ascii=False, indent=2) if manifest else "manifest 不存在或无法读取"
        cards.append(f"""
<div class="card">
  <h2>{h(entry['name'])}</h2>
  <p class="small">任务ID：{h(manifest.get('task_id', ''))}　商品：{h(manifest.get('product_name', ''))}</p>
  <p class="small">删除时间：{h(manifest.get('deleted_at', entry['mtime'].strftime('%Y-%m-%d %H:%M:%S')))}　移动 {len(moved)}　跳过 {len(skipped)}　失败 {len(errors)}</p>
  <details><summary>查看 manifest</summary><pre class="copy-box">{h(manifest_text)}</pre></details>
  <form action="/trash/permanent/{quote(entry['name'])}" method="post" onsubmit="return confirm('永久清理后无法恢复。确认继续吗？') && confirm('再次确认：永久删除这个回收站目录？');">
    <button type="submit" class="btn-danger">永久清理</button>
  </form>
</div>
""")
    body = f"""
{f'<div class="ok">{h(message)}</div>' if message else ''}
<div class="card">
  <h2>回收站</h2>
  <p class="small">这里只清理回收站文件夹，不删除数据库记录或 Excel 历史。</p>
  <form action="/trash/cleanup_old" method="post" onsubmit="return confirm('确认永久清理7天前的回收站记录？') && confirm('再次确认：清理后无法恢复。继续吗？');">
    <button type="submit" class="btn-danger">清理7天前回收站</button>
  </form>
</div>
{''.join(cards) if cards else '<div class="card"><p class="small">回收站为空。</p></div>'}
"""
    return HTMLResponse(html_layout(body, "trash"))

@app.post("/trash/permanent/{entry_name}")
def trash_permanent(entry_name: str):
    try:
        ok, message = permanently_delete_trash_entry(entry_name)
    except Exception as exc:
        ok, message = False, f"永久清理失败：{exc}"
    return RedirectResponse("/trash?message=" + quote(message), status_code=303)

@app.post("/trash/cleanup_old")
def trash_cleanup_old():
    removed, failed = cleanup_old_trash(7)
    message = f"已清理 {removed} 条7天前记录"
    if failed:
        message += f"，失败 {len(failed)} 条"
    return RedirectResponse("/trash?message=" + quote(message), status_code=303)

@app.post("/submit_links")
def submit_links(category: str = Form(""), links: str = Form(""), product_name: str = Form(""), crf: str = Form(""), preset: str = Form("")):
    category = str(category or "").strip()
    if not category or category == "自动识别":
        return RedirectResponse("/easy/image?error=" + quote("请选择任务类型"), status_code=303)
    if not str(links or "").strip():
        target = "/easy/video" if category == "线上视频" else "/easy/camp" if category == "露营视频" else "/easy/image"
        return RedirectResponse(target + "?error=" + quote("请粘贴链接"), status_code=303)

    items = split_share_blocks(links)
    # 兼容旧用法：一行一个纯链接。
    if not items:
        raw_links = [x.strip() for x in str(links or "").splitlines() if x.strip() and is_url(x.strip())]
        items = [{"url": x, "title": ""} for x in raw_links]
    if not items:
        return RedirectResponse("/easy/image?error=" + quote("没有识别到有效URL，请确认内容里包含 http 或 https 链接"), status_code=303)

    for item in items:
        original_url = str(item.get("url") or "").strip()
        item["source_url"] = item.get("source_url") or original_url
        item["url"] = clean_instagram_tracking_url(original_url)
    items = expand_instagram_image_items(items, category)
    items = expand_online_page_image_items(items, category)

    batch_id = uuid.uuid4().hex[:10]
    for item in items:
        link = item["url"]
        title = product_name or item.get("title") or ""
        if category in ["线上图片"]:
            kind = item.get("media_kind") or "图片"
        elif category in ["线上视频", "露营视频"]:
            kind = "视频"
        else:
            kind = guess_kind_from_url_or_file(link)
        task_category = "线上视频" if category == "线上图片" and kind == "视频" else category
        create_task(task_category, kind, "url", link, product_name=title, crf=crf, preset=preset, note="网页分享文案/链接", batch_id=batch_id, source_url=item.get("source_url") or link)
    worker_loop()
    return RedirectResponse("/", status_code=303)

@app.post("/upload")
def upload_files(category: str = Form(""), product_name: str = Form(""), files: List[UploadFile] = File(default=[])):
    category = str(category or "").strip()
    if category not in ["自拍图", "自拍视频"]:
        return RedirectResponse("/easy/upload?error=" + quote("请选择任务类型"), status_code=303)
    if not files:
        return RedirectResponse("/easy/upload?error=" + quote("请选择文件"), status_code=303)
    for upload in files:
        ext = os.path.splitext(safe_filename(upload.filename or ""))[1].lower()
        if ext not in IMAGE_EXTS | VIDEO_EXTS:
            return RedirectResponse("/easy/upload?error=" + quote(f"不支持的文件类型：{ext}"), status_code=303)
        if category == "自拍图" and ext not in IMAGE_EXTS:
            return RedirectResponse("/easy/upload?error=" + quote("自拍图只允许选择照片"), status_code=303)
        if category == "自拍视频" and ext not in VIDEO_EXTS:
            return RedirectResponse("/easy/upload?error=" + quote("自拍视频只允许选择视频"), status_code=303)
    batch_id = uuid.uuid4().hex[:10]
    batch_names = build_batch_image_names(files, product_name)
    for index, f in enumerate(files):
        numbered_name = batch_names[index]
        path, media_kind = save_upload(f, numbered_name=numbered_name if len(files) > 1 else "")
        # 用户选择优先，避免自动识别误判。
        if category == "自拍图":
            media_kind = "图片"
        elif category == "自拍视频":
            media_kind = "视频"
        create_task(category, media_kind, "file", path, product_name=numbered_name, note="网页批量上传", batch_id=batch_id)
    worker_loop()
    return RedirectResponse("/", status_code=303)

@app.get("/run")
def run_queue():
    worker_loop()
    return RedirectResponse("/queue", status_code=303)

@app.get("/import_history")
def import_history():
    added, skipped = import_history_excel()
    global _last_run
    _last_run = {"status": "导入完成", "time": now_str(), "message": f"历史Excel导入完成：新增 {added} 条，跳过 {skipped} 条。"}
    return RedirectResponse("/history", status_code=303)

@app.get("/thumbnail/{task_id}")
def thumbnail(task_id: int):
    with db_connect() as conn:
        row = conn.execute("SELECT thumbnail_path FROM tasks WHERE id=?", (task_id,)).fetchone()
    if not row or not row["thumbnail_path"] or not path_exists(row["thumbnail_path"]):
        raise HTTPException(status_code=404, detail="缩略图不存在")
    return FileResponse(physical_path(row["thumbnail_path"]), media_type="image/jpeg")

@app.get("/preview", response_class=HTMLResponse)
def preview(request: Request, path: str, task_id: int = 0):
    path = physical_path(path)
    allowed_roots = [os.path.abspath(SYNC_OUTPUT_DIR), os.path.abspath(os.path.dirname(PROCESSOR_SCRIPT))]
    if not any(os.path.commonpath([path, root]) == root for root in allowed_roots if os.path.exists(root)):
        raise HTTPException(status_code=403, detail="不允许预览该路径")
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="文件不存在")

    ext = os.path.splitext(path.lower())[1]
    title = os.path.basename(path)
    tips = "手机端：图片可长按保存；视频可点 iPhone一键保存，或用分享/更多菜单保存到相册。"
    inline_url = str(request.url_for("inline_file")) + f"?path={quote(path, safe='')}"
    iphone_shortcut = (
        "shortcuts://run-shortcut?"
        "name=保存素材到相册"
        f"&input=text&text={quote(inline_url, safe='')}"
    )
    original_url = ""
    if task_id:
        with db_connect() as conn:
            row = conn.execute("SELECT * FROM tasks WHERE id=?", (int(task_id),)).fetchone()
        if row:
            original_url = task_original_url(dict(row))
    if ext in IMAGE_EXTS:
        media = f'<img class="preview-media" src="/inline?path={h(path)}">'
    elif ext in VIDEO_EXTS:
        media = f'<video class="preview-media" src="/inline?path={h(path)}" controls playsinline preload="metadata"></video>'
    elif ext == ".txt":
        try:
            with open(path, "r", encoding="utf-8") as f:
                txt = f.read()
        except Exception:
            txt = ""
        media = f'<pre class="copy-box">{h(txt)}</pre>'
        tips = "文案可长按选择复制，或点击下载保存。"
    else:
        media = '<p class="warn">该文件类型不支持网页预览，请下载。</p>'

    body = f"""
<div class="card">
  <h2>{h(title)}</h2>
  <p class="small">{h(tips)}</p>
  <div class="preview-wrap">{media}</div>
  <div class="ios-tips">
    <b>iPhone保存提示：</b><br>
    第一次请先创建快捷指令：<b>保存素材到相册</b>。<br>
    以后点「iPhone一键保存」即可自动保存到相册。<br>
    如果快捷指令失败，可点「iPhone打开独立页」或「保存到文件App/下载」。
  </div>
  <a class="btn btn3" href="{iphone_shortcut}">iPhone一键保存</a>
  {f'<a class="btn btn4" href="{h(original_url)}" target="_blank" rel="noopener">查看原链接</a>' if original_url else ''}
  <a class="btn btn3" href="{inline_url}" target="_blank">iPhone打开独立页</a>
  <a class="btn btn2" href="/download?path={h(path)}">保存到文件App/下载</a>
  <a class="btn btn2" href="/ios_shortcut">快捷指令设置</a>
  <a class="btn btn2" href="javascript:history.back()">返回</a>
</div>
"""
    return HTMLResponse(html_layout(body, "history"))

@app.get("/inline")
def inline_file(path: str):
    path = physical_path(path)
    allowed_roots = [os.path.abspath(SYNC_OUTPUT_DIR), os.path.abspath(os.path.dirname(PROCESSOR_SCRIPT))]
    if not any(os.path.commonpath([path, root]) == root for root in allowed_roots if os.path.exists(root)):
        raise HTTPException(status_code=403, detail="不允许访问该路径")
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="文件不存在")
    ext = os.path.splitext(path.lower())[1]
    media_type = None
    if ext in [".jpg", ".jpeg"]:
        media_type = "image/jpeg"
    elif ext == ".png":
        media_type = "image/png"
    elif ext == ".webp":
        media_type = "image/webp"
    elif ext == ".mp4":
        media_type = "video/mp4"
    elif ext in [".mov", ".m4v"]:
        media_type = "video/quicktime"
    elif ext == ".txt":
        media_type = "text/plain; charset=utf-8"
    return FileResponse(path, media_type=media_type)

@app.get("/raw")
def raw_file(path: str):
    path = physical_path(path)
    allowed_roots = [os.path.abspath(SYNC_OUTPUT_DIR), os.path.abspath(os.path.dirname(PROCESSOR_SCRIPT))]
    if not any(os.path.commonpath([path, root]) == root for root in allowed_roots if os.path.exists(root)):
        raise HTTPException(status_code=403, detail="不允许访问该路径")
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="文件不存在")
    return FileResponse(path, filename=os.path.basename(path))

@app.get("/download")
def download(path: str):
    path = physical_path(path)
    allowed_roots = [os.path.abspath(SYNC_OUTPUT_DIR), os.path.abspath(os.path.dirname(PROCESSOR_SCRIPT))]
    if not any(os.path.commonpath([path, root]) == root for root in allowed_roots if os.path.exists(root)):
        raise HTTPException(status_code=403, detail="不允许下载该路径")
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="文件不存在")
    return FileResponse(path, filename=os.path.basename(path))

@app.get("/zip_one/{task_id}")
def zip_one(task_id: int, mode: str = "all"):
    zip_path = make_zip_for_tasks([task_id], mode=mode)
    return FileResponse(zip_path, filename=os.path.basename(zip_path))

@app.post("/zip_selected")
def zip_selected(task_ids: List[int] = Form([]), mode: str = Form("all")):
    if not task_ids:
        raise HTTPException(status_code=400, detail="请先勾选任务")
    zip_path = make_zip_for_tasks(task_ids, mode=mode)
    return FileResponse(zip_path, filename=os.path.basename(zip_path))

@app.get("/regen_thumbnails")
def regen_thumbnails():
    tasks = query_tasks(status="已完成", limit=500)
    made = 0
    for t in tasks:
        if t.get("thumbnail_path") and os.path.exists(t.get("thumbnail_path")):
            continue
        outputs = get_output_paths_for_task(t)
        thumb = make_task_thumbnail(t["id"], outputs)
        if thumb:
            update_task(t["id"], thumbnail_path=thumb)
            made += 1
    global _last_run
    _last_run = {"status": "缩略图完成", "time": now_str(), "message": f"已补生成缩略图 {made} 个。"}
    return RedirectResponse("/history", status_code=303)


@app.get("/ios_save")
def ios_save_file(path: str):
    path = physical_path(path)
    allowed_roots = [os.path.abspath(SYNC_OUTPUT_DIR), os.path.abspath(os.path.dirname(PROCESSOR_SCRIPT))]
    if not any(os.path.commonpath([path, root]) == root for root in allowed_roots if os.path.exists(root)):
        raise HTTPException(status_code=403, detail="不允许访问该路径")
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="文件不存在")
    ext = os.path.splitext(path.lower())[1]
    media_type = None
    if ext in [".jpg", ".jpeg"]:
        media_type = "image/jpeg"
    elif ext == ".png":
        media_type = "image/png"
    elif ext == ".webp":
        media_type = "image/webp"
    elif ext == ".mp4":
        media_type = "video/mp4"
    elif ext in [".mov", ".m4v"]:
        media_type = "video/quicktime"
    return FileResponse(path, media_type=media_type, filename=os.path.basename(path))

def _norm_key_for_match(value):
    s = str(value or "").lower()
    s = s.replace("：", ":").replace("９", "9").replace("３", "3").replace("４", "4").replace("１６", "16")
    s = s.replace("9:16", "9比16").replace("3:4", "3比4")
    s = s.replace("9_16", "9比16").replace("3_4", "3比4")
    s = s.replace("9-16", "9比16").replace("3-4", "3比4")
    s = s.replace(" ", "").replace("　", "")
    return s

def _save_mode_match(key, mode):
    k = str(key or "")
    k_norm = k.replace(" ", "").replace(":", "比")
    m = str(mode or "")

    def has_any(*words):
        return all(w in k_norm for w in words)

    if m == "image_zhaocaimao":
        return "成品图片" in k_norm and "招财猫" in k_norm
    if m == "image_zhaocaimao_原图比例":
        return "成品图片" in k_norm and "招财猫" in k_norm and "原图比例" in k_norm
    if m == "image_zhaocaimao_1比1":
        return "成品图片" in k_norm and "招财猫" in k_norm and "1比1" in k_norm
    if m == "image_chibakanna":
        return "成品图片" in k_norm and "chibakanna" in k_norm
    if m == "image_chibakanna_原图比例":
        return "成品图片" in k_norm and "chibakanna" in k_norm and "原图比例" in k_norm
    if m == "image_chibakanna_1比1":
        return "成品图片" in k_norm and "chibakanna" in k_norm and "1比1" in k_norm
    if m == "image_no_watermark":
        return "成品图片" in k_norm and "无水印" in k_norm
    if m == "image_no_watermark_原图比例":
        return "成品图片" in k_norm and "无水印" in k_norm and "原图比例" in k_norm
    if m == "image_no_watermark_1比1":
        return "成品图片" in k_norm and "无水印" in k_norm and "1比1" in k_norm
    if m == "image_original":
        return "成品图片" in k_norm and "原图" in k_norm and "原图比例" not in k_norm

    # 视频比例版本：兼容 招财猫_9比16 / 招财猫9:16 / 招财猫 9比16 等字段名
    if m == "zhaocaimao_9比16":
        return "成品视频" in k_norm and "招财猫" in k_norm and ("9比16" in k_norm or "9_16" in k_norm or "916" in k_norm)
    if m == "zhaocaimao_3比4":
        return "成品视频" in k_norm and "招财猫" in k_norm and ("3比4" in k_norm or "3_4" in k_norm or "34" in k_norm)
    if m == "chibakanna_9比16":
        return "成品视频" in k_norm and "chibakanna" in k_norm and ("9比16" in k_norm or "9_16" in k_norm or "916" in k_norm)
    if m == "chibakanna_3比4":
        return "成品视频" in k_norm and "chibakanna" in k_norm and ("3比4" in k_norm or "3_4" in k_norm or "34" in k_norm)
    if m == "no_watermark_9比16":
        return "成品视频" in k_norm and "无水印" in k_norm and ("9比16" in k_norm or "9_16" in k_norm or "916" in k_norm)
    if m == "no_watermark_3比4":
        return "成品视频" in k_norm and "无水印" in k_norm and ("3比4" in k_norm or "3_4" in k_norm or "34" in k_norm)

    if m == "zhaocaimao":
        return "成品视频" in k_norm and "招财猫" in k_norm
    if m == "chibakanna":
        return "成品视频" in k_norm and "chibakanna" in k_norm
    if m == "no_watermark":
        return "成品视频" in k_norm and "无水印" in k_norm
    if m == "original":
        return "原视频" in k_norm or "原图" in k_norm
    return True

@app.post("/rerun_tasks")
def rerun_tasks(payload: dict):
    ids = []
    for x in payload.get("ids", []):
        try:
            ids.append(int(x))
        except Exception:
            pass
    if not ids:
        return JSONResponse({"ok": False, "error": "请先选择任务"}, status_code=400)
    with db_connect() as conn:
        for tid in ids:
            conn.execute("""
            UPDATE tasks
            SET status='等待中', error='', started_at='', finished_at='', output_json='{}', thumbnail_path=''
            WHERE id=?
            """, (tid,))
        conn.commit()
    worker_loop()
    return JSONResponse({"ok": True, "count": len(ids)})


def _collect_save_urls_for_task_ids(request: Request, task_ids, mode: str):
    urls = []
    seen = set()
    with db_connect() as conn:
        for tid in task_ids:
            row = conn.execute("SELECT * FROM tasks WHERE id=?", (tid,)).fetchone()
            if not row:
                continue
            task = dict(row)
            outputs = refresh_task_outputs_from_history(task)
            if not outputs:
                outputs = get_output_paths_for_task(task)
            chosen = []
            for k, pth in outputs.items():
                real = physical_path(pth)
                if _save_mode_match(k, mode) and pth and path_exists(pth) and (is_image_file(real) or is_video_file(real)):
                    chosen.append((k, pth))
            if chosen:
                _, pth = chosen[0]
                real = physical_path(pth)
                if real not in seen:
                    urls.append(str(request.url_for("ios_save_file")) + f"?path={quote(real, safe='')}")
                    seen.add(real)
    return urls

@app.post("/api/create_shortcut_list")
def api_create_shortcut_list(request: Request, payload: dict):
    task_ids = []
    for x in payload.get("ids", []):
        try:
            task_ids.append(int(x))
        except Exception:
            pass
    mode = str(payload.get("mode") or "image_zhaocaimao")
    if not task_ids:
        return JSONResponse({"ok": False, "error": "请先勾选要保存的任务"}, status_code=400)
    urls = _collect_save_urls_for_task_ids(request, task_ids, mode)
    if not urls:
        return JSONResponse({"ok": False, "error": "没有找到可保存的文件。请确认任务已完成，并选择了正确版本。", "requested": len(task_ids), "found": 0, "urls": []}, status_code=404)
    token = uuid.uuid4().hex
    txt_path = os.path.join(SHORTCUT_LIST_DIR, token + ".txt")
    with open(txt_path, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(urls))
    list_url = str(request.url_for("shortcut_list_file", token=token))
    return JSONResponse({"ok": True, "requested": len(task_ids), "found": len(urls), "urls": urls, "list_url": list_url, "message": f"选中 {len(task_ids)} 个任务，找到 {len(urls)} 个可保存文件"})

@app.get("/api/save_urls")
def api_save_urls(request: Request, ids: str = "", mode: str = "image_zhaocaimao"):
    task_ids = []
    for x in str(ids or "").split(','):
        try:
            task_ids.append(int(x))
        except Exception:
            pass
    urls = _collect_save_urls_for_task_ids(request, task_ids, mode)
    return JSONResponse({"urls": urls, "found": len(urls), "requested": len(task_ids), "message": f"选中 {len(task_ids)} 个任务，找到 {len(urls)} 个可保存文件"})

@app.get("/api/status")
def api_status():
    return JSONResponse({"running": _worker_running, "last_run": _last_run, "counts": task_counts()})

@app.get("/api/tasks")
def api_tasks(q: str = "", status: str = "", category: str = ""):
    return JSONResponse({"counts": task_counts(), "tasks": query_tasks(q=q, status=status, category=category, limit=300)}, default=str)
