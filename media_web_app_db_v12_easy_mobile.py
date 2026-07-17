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
import zlib
import xml.etree.ElementTree as ET
import subprocess
import threading
import hashlib
import secrets
import importlib.util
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

for _stream in (getattr(sys, "stdout", None), getattr(sys, "stderr", None)):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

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

def _media_type_for_path(path):
    ext = os.path.splitext(str(path or "").lower())[1]
    if ext in [".jpg", ".jpeg"]:
        return "image/jpeg"
    if ext == ".png":
        return "image/png"
    if ext == ".webp":
        return "image/webp"
    if ext == ".mp4":
        return "video/mp4"
    if ext in [".mov", ".m4v"]:
        return "video/quicktime"
    if ext == ".txt":
        return "text/plain; charset=utf-8"
    if ext == ".zip":
        return "application/zip"
    return None

def _download_ascii_filename(path, default="download"):
    base = safe_filename(os.path.basename(str(path or "")), default)
    ascii_name = base.encode("ascii", "ignore").decode("ascii").strip(" ._")
    root, ext = os.path.splitext(base)
    if not ascii_name:
        ascii_name = default + ext
    elif "." not in ascii_name and ext:
        ascii_name += ext
    return ascii_name

def compatible_file_response(path, inline=False, filename=None, media_type=None):
    filename = filename or os.path.basename(path)
    disposition = "inline" if inline else "attachment"
    ascii_name = _download_ascii_filename(filename, "media")
    headers = {
        "Accept-Ranges": "bytes",
        "Content-Length": str(os.path.getsize(path)),
        "Content-Disposition": (
            f'{disposition}; filename="{ascii_name}"; '
            f"filename*=UTF-8''{quote(filename, safe='')}"
        ),
        "X-Content-Type-Options": "nosniff",
        "Cache-Control": "private, max-age=3600",
    }
    return FileResponse(
        path,
        media_type=media_type or _media_type_for_path(path),
        filename=filename,
        headers=headers,
    )

# ===== end relative path helper v2 =====


from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Query, Request, Response
from fastapi.responses import HTMLResponse, FileResponse, RedirectResponse, JSONResponse, PlainTextResponse
from PIL import Image, ImageOps, ImageDraw, ImageFont
import media_auto_processor_v7_history_split_cn as processor

HISTORY_EXCEL_REBUILT_MESSAGE = processor.HISTORY_EXCEL_REBUILT_MESSAGE
extract_image_urls_from_page = processor.extract_image_urls_from_page
normalize_extracted_image_url = processor.normalize_extracted_image_url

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
POSTER_DIR = os.path.join(WEB_DATA_DIR, "图片文字翻译海报")
DB_PATH = os.path.join(WEB_DATA_DIR, "media_tasks.db")
PROCESS_TIMEOUT_SECONDS = 600  # 单个处理程序最多运行10分钟，超时后当前任务失败并继续下一个
IMAGE_BATCH_LIMIT = 8          # 图片批量处理：一次最多写入8条图片任务到Excel
IMAGE_WORKER_CONCURRENCY = 2
VIDEO_WORKER_CONCURRENCY = 1
ENABLE_RAKUTEN_MULTI_IMAGE = True
RAKUTEN_MULTI_IMAGE_LIMIT = 12

DEFAULT_CATEGORIES = ["自动识别", "线上视频", "线上图片", "自拍图", "自拍视频", "露营视频", "露营图片", "图片文字翻译海报"]
TAG_OPTIONS = ["#急", "#不急", "#上货", "#千羽", "#招财猫", "#小红书", "#带货用"]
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
EXCEL_DISABLED = True
EXCEL_DISABLED_MESSAGE = "Excel module disabled (DB only mode)"
EXCEL_RECOVERABLE_ERRORS = (EOFError, zipfile.BadZipFile, zlib.error, OSError, ValueError, ET.ParseError, KeyError)

os.makedirs(UPLOAD_IMAGE_DIR, exist_ok=True)
os.makedirs(UPLOAD_VIDEO_DIR, exist_ok=True)
os.makedirs(ZIP_DIR, exist_ok=True)
os.makedirs(THUMB_DIR, exist_ok=True)
os.makedirs(RECEIPT_DIR, exist_ok=True)
os.makedirs(POSTER_DIR, exist_ok=True)

app = FastAPI(title="图片视频自动处理数据库版")

@app.middleware("http")
async def auth_middleware(request: Request, call_next):
    path = request.url.path

    # iPhone 快捷指令的“获取 URL 内容”不会带 Safari 登录 Cookie。
    # 所以清单 txt 和实际媒体文件接口必须放行，否则快捷指令拿到的是登录页 HTML。
    public_exact = {"/login", "/health", "/manifest.json", "/sw.js"}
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
_image_lock = threading.Lock()
_video_lock = threading.Lock()
_image_worker_running = 0
_video_worker_running = 0
image_queue = []
video_queue = []
_background_worker_lock = threading.Lock()
_background_worker_running = 0
BACKGROUND_WORKER_CONCURRENCY = 1
_last_run = {"status": "空闲", "time": "", "message": ""}

TASK_STATE_LABELS = {
    "pending": "待处理",
    "running": "处理中",
    "done": "已完成",
    "failed": "失败",
    "done_degraded": "已降级完成",
}

STATUS_TO_STATE = {
    "等待中": "pending",
    "处理中": "running",
    "已完成": "done",
    "失败": "failed",
    "已降级完成": "done_degraded",
}

STATE_TO_STATUS = {
    "pending": "等待中",
    "running": "处理中",
    "done": "已完成",
    "failed": "失败",
    "done_degraded": "已降级完成",
}

TASK_HEADERS = [
    "日期", "任务分类", "图片/视频分量", "原视频链接", "图片链接", "本地图片路径",
    "商品名", "是否去除已有水印", "是否重新处理", "crf", "preset", "备注", "处理状态",
]


class MemoryCell:
    def __init__(self, value=None):
        self.value = value


class MemoryWorksheet:
    """Minimal worksheet adapter for processor.process_row without touching Excel."""

    def __init__(self, headers):
        self._cells = {}
        self.max_row = 2
        self.max_column = len(headers)
        for col, header in enumerate(headers, start=1):
            self.cell(1, col, header)

    def cell(self, row, column, value=None):
        key = (int(row), int(column))
        if key not in self._cells:
            self._cells[key] = MemoryCell()
        if value is not None:
            self._cells[key].value = value
            self.max_row = max(self.max_row, int(row))
            self.max_column = max(self.max_column, int(column))
        return self._cells[key]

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
    if k in {"原视频路径", "原图片路径"}:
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

def normalize_tags(tags):
    if tags is None:
        raw = []
    elif isinstance(tags, str):
        raw = re.split(r"[\s,，]+", tags)
    else:
        try:
            raw = list(tags)
        except TypeError:
            raw = []
    out = []
    for tag in raw:
        value = str(tag or "").strip()
        if not value:
            continue
        if not value.startswith("#"):
            value = "#" + value
        if value in TAG_OPTIONS and value not in out:
            out.append(value)
    return out

def tags_to_db(tags):
    return json.dumps(normalize_tags(tags), ensure_ascii=False)

def tags_from_db(value):
    if not value:
        return []
    try:
        data = json.loads(value)
        return normalize_tags(data)
    except Exception:
        return normalize_tags(value)

def render_tag_picker(selected=None, name="tags", compact=False):
    selected_set = set(normalize_tags(selected))
    cls = "tag-picker compact" if compact else "tag-picker"
    items = []
    for tag in TAG_OPTIONS:
        checked = " checked" if tag in selected_set else ""
        items.append(f'<label><input type="checkbox" name="{h(name)}" value="{h(tag)}"{checked}> <span>{h(tag)}</span></label>')
    return f'<div class="{cls}">' + "".join(items) + "</div>"

def render_sale_fields():
    return """
    <div class="sale-fields">
      <label>发售状态</label>
      <div class="tag-picker">
        <label><input type="radio" name="sale_status" value="released" checked onchange="syncSaleFields(this.form)"> <span>已发售</span></label>
        <label><input type="radio" name="sale_status" value="pre_sale" onchange="syncSaleFields(this.form)"> <span>待发售</span></label>
      </div>
      <div class="release-date-row">
        <label>预计发售日期</label>
        <input type="date" name="release_date">
      </div>
    </div>
    """

def render_task_tags(task):
    tags = tags_from_db(task.get("tags") if isinstance(task, dict) else "")
    if not tags:
        return ""
    return '<div class="task-tags">' + "  ".join(f'<span>{h(tag)}</span>' for tag in tags) + "</div>"

COPY_TEMPLATES = [
    "这个{product}真的有点戳我，拿到手比图片还可爱，日常拍照也很出片～",
    "最近被{product}可爱到，软乎乎的氛围感很足，放在桌上心情都会变好。",
    "{product}属于一眼心动的小东西，细节不夸张但很耐看，送人自留都合适。",
    "今天分享一个治愈系小可爱：{product}。颜色和造型都很日杂，随手拍都好看。",
    "{product}这类小物真的很适合凑一套，精致又不占地方，收藏党很难不爱。",
    "被{product}拿捏了，可爱但不幼稚，放包上/桌面上都很有存在感。",
    "如果你也喜欢可爱小物，{product}可以看看，实物氛围比想象中更温柔。",
    "{product}到手有惊喜，包装和细节都蛮加分的，是那种越看越喜欢的小物。",
    "这款{product}很适合日常搭配，拍照有亮点，又不会显得太夸张。",
    "今日份快乐来自{product}，小小一个但存在感很强，治愈感直接拉满。",
    "{product}真的很适合喜欢日系杂货的姐妹，颜色舒服，细节也可爱。",
    "看到{product}就觉得很有春夏感，轻轻松松就能把照片拍得很甜。",
    "这次的{product}我愿意给高分，实物质感在线，拿来当小礼物也很讨喜。",
    "{product}是那种不用费力就很好看的小物，日常使用也会有一点小确幸。",
    "分享一个最近很喜欢的{product}，可爱值在线，细节也没有敷衍。",
    "{product}太适合做随身小挂件/桌面小摆件了，每次看到都觉得心情变好。",
    "喜欢可爱风的可以关注一下{product}，不是很浮夸，但足够有记忆点。",
    "{product}这波真的很会，颜色、造型、氛围都刚刚好，拍照很容易出片。",
    "入手{product}之后发现还挺百搭的，小小一个就能让日常多点可爱感。",
    "今天的宝藏小物是{product}，治愈、可爱、好拍，属于看见就想收藏的类型。",
    "{product}给人的感觉很轻松，日常晒图不刻意，却能一下子抓住视线。",
    "这款{product}适合喜欢软萌氛围的人，细节甜甜的，但整体很干净。",
]

COPY_TEMPLATES_CAMP = [
    "{product}很适合放进露营清单里，实用感在线，拍出来也有户外氛围。",
    "这次看到{product}有点心动，露营、野餐、车载场景都能用得上。",
    "{product}属于户外里很加分的小物，功能不复杂，但细节挺贴心。",
    "如果最近在整理露营装备，{product}可以关注一下，轻便又不占位置。",
    "{product}的户外感很自然，不用刻意摆拍，放进营地画面就很好看。",
    "分享一个适合周末出门的{product}，实用和颜值都没有掉线。",
    "{product}对露营新手也友好，带出去不会增加太多负担。",
    "这类{product}就是用过才知道方便，收纳、布置、拍照都能派上用场。",
]

COPY_TEMPLATES_PRODUCT = [
    "{product}这款看起来很适合日常使用，重点是细节干净，质感不廉价。",
    "今天整理到{product}，属于实用度和颜值都比较稳的类型。",
    "{product}不是那种只适合拍照的东西，实际使用场景也挺明确。",
    "如果你在找同类产品，{product}可以列入备选，整体完成度不错。",
    "{product}的卖点比较直观，适合想要省心入手的人。",
    "这款{product}第一眼不夸张，但越看越顺眼，日常搭配也轻松。",
    "分享一个近期看到的{product}，风格干净，实用性也比较强。",
    "{product}适合送人也适合自留，包装和细节都比较讨喜。",
]

COPY_TEMPLATES_CUTE = COPY_TEMPLATES

TRAD_TO_SIMP = str.maketrans({
    "這": "这", "個": "个", "們": "们", "讓": "让", "會": "会", "愛": "爱", "開": "开", "關": "关",
    "點": "点", "實": "实", "質": "质", "圖": "图", "種": "种", "風": "风", "寶": "宝", "貝": "贝",
    "麗": "丽", "氣": "气", "適": "适", "興": "兴", "覺": "觉", "歡": "欢", "買": "买", "賣": "卖",
    "與": "与", "後": "后", "還": "还", "滿": "满", "輕": "轻", "鬆": "松", "雜": "杂", "號": "号",
    "臺": "台", "檔": "档", "裝": "装", "選": "选", "優": "优", "髮": "发", "貓": "猫", "療": "疗", "體": "体",
})

def to_simplified_cn(text):
    value = str(text or "").translate(TRAD_TO_SIMP)
    return value.replace(",", "，").replace(".", "。").replace("!", "！").replace("?", "？")

def smart_copy_tags(product, source_text=""):
    combined = f"{product} {source_text}".lower()
    pool = []
    def add(*items):
        for item in items:
            tag = item if str(item).startswith("#") else "#" + str(item)
            if tag not in pool:
                pool.append(tag)
    if any(x in combined for x in ["三丽鸥", "sanrio", "hello", "kitty", "库洛米", "美乐蒂"]):
        add("三丽鸥", "日本新品", "治愈系", "HelloKitty", "限定")
    if any(x in combined for x in ["宝可梦", "pokemon", "皮卡丘"]):
        add("宝可梦", "日本限定", "动漫周边", "可爱好物", "收藏")
    if any(x in combined for x in ["扭蛋", "盲盒", "挂件", "钥匙扣"]):
        add("扭蛋", "可爱挂件", "日本扭蛋", "收藏分享", "少女心")
    if any(x in combined for x in ["护手霜", "香氛", "护理"]):
        add("护手霜", "香氛好物", "手部护理", "随身好物", "精致生活")
    if any(x in combined for x in ["露营", "户外", "camp"]):
        add("露营好物", "户外装备", "露营生活", "小红书露营", "实用好物")
    add("小红书好物", "日系杂货", "可爱好物", "治愈系", "日本新品", "少女心")
    seed = int(hashlib.md5(str(product or "").encode("utf-8")).hexdigest()[:4], 16)
    first = pool[:3]
    rest = pool[3:]
    if rest:
        randomish = rest[seed % len(rest):] + rest[:seed % len(rest)]
    else:
        randomish = []
    out = []
    for tag in first + randomish:
        if tag not in out:
            out.append(tag)
        if len(out) >= 5:
            break
    return " ".join(out)


def copy_template_group(category="", product="", source_text=""):
    combined = f"{category} {product} {source_text}".lower()
    if any(x in combined for x in ["露营", "户外", "camp", "outdoor"]):
        return "camp", COPY_TEMPLATES_CAMP, "户外也太会了吧"
    if any(x in combined for x in ["美妆", "护肤", "香氛", "护手霜", "面膜", "口红", "个护", "cosme", "beauty"]):
        return "beauty", COPY_TEMPLATES_PRODUCT, f"{product or '这个护理好物'}值得看看"
    if any(x in combined for x in ["三丽鸥", "sanrio", "hello kitty", "kitty", "库洛米", "美乐蒂"]):
        return "sanrio", COPY_TEMPLATES_CUTE, f"{product or '这个角色小物'}很适合收藏"
    if any(x in combined for x in ["可爱", "萌", "挂件", "盲盒", "扭蛋", "杂货", "小物"]):
        return "cute", COPY_TEMPLATES_CUTE, f"{product or '这个小物'}也太可爱了吧"
    return "product", COPY_TEMPLATES_PRODUCT, f"{product or '这个好物'}值得看看"

COPY_TEXT_PARTS = {
    "product": {
        "titles": ["{product}日常用刚刚好", "{product}这个细节挺稳", "实用派可以看看{product}", "{product}属于耐看型"],
        "bodies": COPY_TEMPLATES_PRODUCT,
        "tags": ["#实用好物", "#日系好物", "#生活好物", "#小红书好物", "#日本新品", "#自用分享"],
    },
    "camp": {
        "titles": ["{product}放进露营清单", "{product}户外感在线", "周末出门想带上{product}", "{product}让营地更顺手"],
        "bodies": COPY_TEMPLATES_CAMP,
        "tags": ["#露营好物", "#户外装备", "#露营生活", "#实用好物", "#周末露营", "#户外日常"],
    },
    "cute": {
        "titles": ["{product}这个小物有点心动", "{product}治愈感在线", "今天的宝藏杂货是{product}", "{product}适合日常收藏"],
        "bodies": COPY_TEMPLATES_CUTE,
        "tags": ["#日系杂货", "#可爱好物", "#治愈系", "#少女心", "#日本新品", "#收藏分享"],
    },
    "beauty": {
        "titles": ["{product}随身护理很方便", "{product}精致感在线", "日常护理可以看看{product}", "{product}适合放进包里"],
        "bodies": [
            "{product}属于日常会用得上的护理小物，包装干净，随身带也不占地方。",
            "这款{product}的使用场景很明确，通勤、旅行、办公室都能派上用场。",
            "{product}给人的感觉比较清爽，不是夸张路线，适合想要精致一点的日常。",
            "如果最近在补个护小物，{product}可以看看，细节和实用度都比较稳。",
        ],
        "tags": ["#美妆个护", "#护肤好物", "#随身好物", "#精致生活", "#日本好物", "#日常护理"],
    },
    "sanrio": {
        "titles": ["{product}角色粉可以看看", "{product}收藏感很足", "{product}这次细节挺可", "{product}摆着也很治愈"],
        "bodies": [
            "{product}比较适合角色粉收藏，造型有记忆点，日常拍照也自然。",
            "这次{product}的配色和细节都挺完整，不只是单纯卖角色名。",
            "喜欢三丽鸥/角色小物的话，{product}可以留意，摆桌面或挂包都合适。",
            "{product}属于看久了也不腻的角色周边，小小一个就有存在感。",
        ],
        "tags": ["#三丽鸥", "#角色周边", "#日本新品", "#收藏分享", "#治愈系", "#可爱好物"],
    },
}

def frequent_copy_texts(limit=20):
    try:
        init_db()
        with db_connect() as conn:
            rows = conn.execute("""
                SELECT copy_text, COUNT(*) c FROM tasks
                WHERE COALESCE(copy_text,'')<>''
                GROUP BY copy_text
                ORDER BY c DESC, MAX(id) DESC
                LIMIT ?
            """, (int(limit),)).fetchall()
        return {str(r["copy_text"] or "") for r in rows if int(r["c"] or 0) >= 1}
    except Exception as exc:
        logging.warning("读取高频 copy_text 失败：%s", exc)
        return set()

def generate_copy_text(task, product="", source_text="", previous_index=None):
    product = str(product or "这个好物").strip()
    group, _templates, _default_title = copy_template_group(task.get("category") if isinstance(task, dict) else "", product, source_text)
    parts = COPY_TEXT_PARTS.get(group) or COPY_TEXT_PARTS["product"]
    frequent = frequent_copy_texts()
    seed_base = f"{group}|{product}|{source_text}|{previous_index}|{time.time_ns()}"
    for attempt in range(12):
        seed = int(hashlib.md5(f"{seed_base}|{attempt}".encode("utf-8")).hexdigest()[:10], 16)
        title = parts["titles"][seed % len(parts["titles"])].format(product=product)
        body = parts["bodies"][(seed // 7) % len(parts["bodies"])].format(product=product)
        tags_pool = list(parts["tags"]) + smart_copy_tags(product, source_text).split()
        tags = []
        start = (seed // 13) % max(1, len(tags_pool))
        for tag in tags_pool[start:] + tags_pool[:start]:
            if tag.startswith("#") and tag not in tags:
                tags.append(tag)
            if len(tags) >= 5:
                break
        text = to_simplified_cn(f"标题：\n{title}\n\n正文：\n{body}\n\n话题：\n{' '.join(tags)}")
        index = seed % 100000
        if text not in frequent and (previous_index is None or index != int(previous_index)):
            return limit_copy_text_tags(text), index
    return limit_copy_text_tags(text), index


def build_local_copy_text(product, source_text="", previous_index=None, category=""):
    return generate_copy_text({"category": category}, product=product, source_text=source_text, previous_index=previous_index)

def limit_copy_text_tags(text, max_tags=5):
    text = to_simplified_cn(text)
    if "话题：" not in text:
        return text
    head, tail = text.rsplit("话题：", 1)
    tags = []
    for token in re.split(r"\s+", tail.strip()):
        if token.startswith("#") and token not in tags:
            tags.append(token)
        if len(tags) >= max_tags:
            break
    if not tags:
        return text
    return head.rstrip() + "\n\n话题：\n" + " ".join(tags)


def ai_generate_copy_text(task, product, source_text=""):
    key = os.getenv("DEEPSEEK_API_KEY", "").strip()
    if not key:
        return ""
    category = str(task.get("category") or "")
    prompt = (
        "请为小红书生成一条自然、不夸张的中文上架文案，包含标题、正文、话题。"
        "要求：根据任务分类、商品名、来源标题/页面文字判断风格；露营户外要偏户外生活，商品类偏实用，可爱小物偏治愈。"
        "不要固定模板，不要虚构具体价格。\n\n"
        f"任务分类：{category}\n商品名：{product}\n来源信息：{source_text[:3000]}"
    )
    payload = {
        "model": "deepseek-chat",
        "messages": [
            {"role": "system", "content": "你是小红书电商文案助手，输出简体中文。"},
            {"role": "user", "content": prompt},
        ],
        "temperature": 0.8,
    }
    headers = {"Authorization": f"Bearer {key}", "Content-Type": "application/json"}
    try:
        res = requests.post("https://api.deepseek.com/v1/chat/completions", headers=headers, json=payload, timeout=35)
        res.raise_for_status()
        text = str(res.json()["choices"][0]["message"]["content"] or "").strip()
        if text:
            return to_simplified_cn(text)
    except Exception as exc:
        logging.warning("AI 文案生成失败，使用本地模板：%s", exc)
    return ""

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


def is_rakuten_item_url(url: str):
    try:
        parts = urlsplit(str(url or "").strip())
    except Exception:
        return False
    host = parts.netloc.lower()
    return host == "item.rakuten.co.jp" or host.endswith(".item.rakuten.co.jp")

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

URL_RE = re.compile(r"https?://[^\s\]\)）＞>\"'「」]+", re.I)


def clean_shared_url(value: str):
    url = str(value or "").strip().strip("。,.，、")
    if not url:
        return ""
    if is_instagram_post_url(url):
        return clean_instagram_tracking_url(url)
    return url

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
        url = clean_shared_url(urls[0])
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
        if url:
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
DEFAULT_IG_COOKIE_FILE = PROJECT_ROOT / "ig_cookies.txt"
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
    parsed = urlsplit(_clean_instagram_media_url(url))
    return ("normalized_url", urlunsplit((parsed.scheme or "https", parsed.netloc.lower(), parsed.path, "", "")))


def _instagram_best_display_resource(node):
    resources = node.get("display_resources") if isinstance(node.get("display_resources"), list) else []
    best = None
    for item in resources:
        if not isinstance(item, dict):
            continue
        url = item.get("src") or item.get("url")
        if not url:
            continue
        width = int(item.get("config_width") or item.get("width") or 0)
        height = int(item.get("config_height") or item.get("height") or 0)
        score = width * height
        if best is None or score > best[0]:
            best = (score, url, width, height)
    return best or (0, "", 0, 0)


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
            best_resource = _instagram_best_display_resource(node)
            candidates = [
                ("display_resources.max", best_resource[1]),
                ("display_url", node.get("display_url")),
                ("shortcode_media.display_url", _nested_first(node, "shortcode_media", "display_url")),
                ("image_versions2.candidates[0].url", _nested_first(node, "image_versions2", "candidates", 0, "url")),
                ("yt-dlp entry.url", node.get("url") if group_source == "yt-dlp entry" else ""),
                ("yt-dlp entry.thumbnail", node.get("thumbnail") if group_source == "yt-dlp entry" else ""),
                ("thumbnail_src", node.get("thumbnail_src")),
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
                    "width": int(best_resource[2]) if not is_video and source_field == "display_resources.max" else int(node.get("width") or node.get("original_width") or 0),
                    "height": int(best_resource[3]) if not is_video and source_field == "display_resources.max" else int(node.get("height") or node.get("original_height") or 0),
                })
        if skip_reason:
            reasons[skip_reason] = reasons.get(skip_reason, 0) + 1
        if log_items:
            logging.info(
                "Instagram carousel item index=%s type=%s source_field=%s size=%sx%s url=%s queued=%s skip_reason=%s duplicate_of=%s",
                index, media_type, source_field or group_source,
                (queued[-1].get("width") if queued_flag else 0), (queued[-1].get("height") if queued_flag else 0),
                candidate[:80], queued_flag, skip_reason, duplicate_of,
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
    cookie_file = str(os.getenv("IG_COOKIE_FILE") or "").strip() or str(DEFAULT_IG_COOKIE_FILE)
    usable = bool(cookie_file and os.path.isfile(cookie_file))
    cookie_mode = "file" if usable else "browser"
    logging.info("Instagram cookie_file_path=%s exists=%s cookie_mode=%s", cookie_file, str(usable).lower(), cookie_mode)
    if configured and not usable:
        detail = cookie_file or "<empty>"
        logging.warning("Instagram IG_COOKIE_FILE不存在或不是文件：%s；将不读取Edge/Chrome cookies数据库。", detail)
    return configured, cookie_file, usable


def build_instagram_ytdlp_commands(base_cmd, base_url):
    configured, cookie_file, usable = _instagram_cookie_config()
    if usable:
        return [(list(base_cmd) + ["--cookies", cookie_file, base_url], f"file:{cookie_file}")]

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


def dedupe_instagram_media_items_by_download_hash(items, page_url=""):
    seen_keys = {}
    seen_hashes = {}
    out = []
    skipped = 0
    downloaded = 0
    headers = {"User-Agent": "Mozilla/5.0", "Referer": page_url or "https://www.instagram.com/"}
    for item in items or []:
        url = item.get("url") or ""
        key = _instagram_media_dedup_key(url, item.get("media_id") or "")
        if key in seen_keys:
            skipped += 1
            logging.info("Instagram carousel duplicate skip index=%s reason=normalized/media_id duplicate_of=%s", item.get("index"), seen_keys[key])
            continue
        seen_keys[key] = item.get("index")
        try:
            res = requests.get(url, headers=headers, timeout=25)
            res.raise_for_status()
            content = res.content or b""
            if content:
                downloaded += 1
                digest = hashlib.sha256(content).hexdigest()
                if digest in seen_hashes:
                    skipped += 1
                    logging.info("Instagram carousel duplicate skip index=%s reason=download_hash duplicate_of=%s", item.get("index"), seen_hashes[digest])
                    continue
                seen_hashes[digest] = item.get("index")
        except Exception as exc:
            logging.warning("Instagram carousel hash probe failed index=%s url=%s error=%s", item.get("index"), url[:80], exc)
        out.append(item)
        logging.info(
            "Instagram carousel selected type=%s index=%s size=%sx%s source=%s url=%s",
            item.get("media_type"), item.get("index"), item.get("width") or 0, item.get("height") or 0, item.get("source_field") or "", url[:120],
        )
    logging.info(
        "Instagram carousel_count=%s downloaded_count=%s skipped_duplicate_count=%s",
        len(items or []), downloaded, skipped,
    )
    return out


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
        "--no-update",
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
    shortcode = _instagram_shortcode(base_url)
    logging.info("Instagram shortcode=%s original_url=%s normalized_url=%s yt_dlp_version=%s", shortcode, original_url, base_url, yt_dlp_version)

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
                "Instagram shortcode=%s normalized_url=%s yt-dlp_success=%s cookies=%s entry_count=%s extracted_media_count=%s error_detail=%s",
                shortcode, base_url, proc.returncode == 0, cookie_mode, entries_count, len(media_items), (proc.stderr or "").strip(),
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
            logging.warning("Instagram shortcode=%s normalized_url=%s yt-dlp_success=False cookies=%s entry_count=0 extracted_media_count=0 error_detail=%s", shortcode, base_url, cookie_mode, exc)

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
        before_dedupe_count = len(best_items)
        best_items = dedupe_instagram_media_items_by_download_hash(best_items, page_url=base_url)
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
            "Instagram shortcode=%s normalized_url=%s carousel_count=%s entry_count=%s downloaded_count=%s failed_count=%s source=%s error_detail=%s",
            shortcode, base_url, expected_media_count if expected_media_count is not None else before_dedupe_count,
            raw_entries_count or before_dedupe_count, len(best_items), max(0, before_dedupe_count - len(best_items)), best_source, " | ".join(errors),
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
        if is_instagram_post_url(url):
            base_url = normalize_instagram_url(url)
            if base_url in seen_posts:
                continue
            seen_posts.add(base_url)
            image_urls = extract_instagram_image_urls(base_url, expected_media_count=expected_by_post.get(base_url))
            base_title = title or _INSTAGRAM_TITLE_CACHE.get(base_url) or instagram_shortcode_title(base_url)
            if image_urls:
                total = len(image_urls)
                image_count = sum(1 for value in image_urls if (_INSTAGRAM_MEDIA_KIND_CACHE.get(value) or guess_kind_from_url_or_file(value)) == "图片")
                video_count = sum(1 for value in image_urls if (_INSTAGRAM_MEDIA_KIND_CACHE.get(value) or guess_kind_from_url_or_file(value)) == "视频")
                logging.info(
                    "Instagram expand source=online_image shortcode=%s normalized_url=%s raw_count=%s image_count=%s video_count=%s downloaded_count=%s skipped_count=0",
                    _instagram_shortcode(base_url), base_url, total, image_count, video_count, total,
                )
                for i, image_url in enumerate(image_urls, 1):
                    media_kind = _INSTAGRAM_MEDIA_KIND_CACHE.get(image_url) or guess_kind_from_url_or_file(image_url)
                    logging.info(
                        "Instagram expand item source=online_image shortcode=%s index=%s type=%s url=%s local_path= error=",
                        _instagram_shortcode(base_url), i, media_kind, image_url,
                    )
                    out.append({
                        "url": image_url,
                        "title": f"{base_title}_{i:02d}_{total:02d}",
                        "source_url": item.get("source_url") or base_url,
                        "media_kind": media_kind,
                    })
                continue
            item = dict(item)
            item["url"] = base_url
        out.append(item)
    return out


def dedupe_image_urls_by_download_hash(image_urls, page_url="", max_items=RAKUTEN_MULTI_IMAGE_LIMIT):
    normalized_seen = set()
    content_seen = set()
    unique = []
    downloaded_count = 0
    duplicate_skipped_count = 0
    raw_count = len(image_urls or [])
    for image_url in image_urls or []:
        normalized_url = normalize_extracted_image_url(image_url)
        logging.info("Rakuten image candidate source=%s normalized_url=%s", image_url, normalized_url)
        if not normalized_url or normalized_url in normalized_seen:
            duplicate_skipped_count += 1
            continue
        normalized_seen.add(normalized_url)
        try:
            response = requests.get(image_url, headers={"User-Agent": "Mozilla/5.0", "Referer": page_url or image_url}, timeout=25)
            response.raise_for_status()
            content = response.content or b""
            if not content:
                continue
            downloaded_count += 1
            digest = hashlib.sha256(content).hexdigest()
            if digest in content_seen:
                duplicate_skipped_count += 1
                logging.info("Rakuten image duplicate_by_hash source=%s normalized_url=%s", image_url, normalized_url)
                continue
            content_seen.add(digest)
            unique.append(image_url)
        except Exception as exc:
            logging.warning("Rakuten image hash dedupe skipped url=%s error=%s", image_url, exc)
            unique.append(image_url)
        if len(unique) >= int(max_items or RAKUTEN_MULTI_IMAGE_LIMIT):
            break
    logging.info(
        "Rakuten image dedupe raw_count=%s normalized_count=%s downloaded_count=%s duplicate_skipped_count=%s",
        raw_count, len(normalized_seen), downloaded_count, duplicate_skipped_count,
    )
    return unique


def expand_online_page_image_items(items, category: str):
    """展开 Rakuten 商品页主图/详情图为多条图片任务。"""
    if str(category or "").strip() != "线上图片":
        return items
    out = []
    for item in items or []:
        url = str(item.get("url") or "").strip()
        title = str(item.get("title") or "").strip()
        if (
            not ENABLE_RAKUTEN_MULTI_IMAGE
            or not is_rakuten_item_url(url)
            or not url
            or is_instagram_post_url(url)
            or os.path.splitext(urlparse(url).path)[1].lower() in IMAGE_EXTS
        ):
            out.append(item)
            continue
        try:
            image_urls = extract_image_urls_from_page(url, limit=60)
        except Exception as exc:
            logging.warning("Rakuten 商品页图片解析失败 url=%s error=%s", url, exc)
            image_urls = []
        blocked = ("banner", "logo", "ranking", "rank", "review", "coupon", "recommend", "button", "tracking", "pixel")
        image_urls = [u for u in image_urls if not any(word in u.lower() for word in blocked)]
        image_urls = dedupe_image_urls_by_download_hash(image_urls, page_url=url, max_items=RAKUTEN_MULTI_IMAGE_LIMIT)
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
            "SELECT * FROM tasks WHERE (task_state='pending' OR status='等待中') AND media_kind='图片' ORDER BY id ASC LIMIT ?",
            (int(limit),)
        ).fetchall()
        return [dict(r) for r in rows]

class ClosingConnection(sqlite3.Connection):
    def __exit__(self, exc_type, exc, tb):
        try:
            return super().__exit__(exc_type, exc, tb)
        finally:
            self.close()

def db_connect():
    conn = sqlite3.connect(DB_PATH, timeout=30, factory=ClosingConnection)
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
            media_type TEXT,
            source_type TEXT,
            source TEXT,
            source_url TEXT,
            product_name_input TEXT,
            product_name_detected TEXT,
            status TEXT,
            task_state TEXT,
            error TEXT,
            created_at TEXT,
            started_at TEXT,
            finished_at TEXT,
            queued_at TEXT,
            error_short TEXT,
            crf TEXT,
            preset TEXT,
            note TEXT,
            history_seq TEXT,
            history_task_id TEXT,
            import_key TEXT,
            output_json TEXT,
            thumbnail_path TEXT,
            tags TEXT,
            sale_status TEXT,
            release_date TEXT,
            history_group_date TEXT,
            copy_text TEXT,
            copy_text_updated_at TEXT,
            copy_template_index INTEGER,
            audio_text_original TEXT,
            audio_text_zh TEXT,
            audio_text_lang TEXT,
            audio_text_status TEXT,
            audio_text_error TEXT,
            audio_text_updated_at TEXT,
            audio_text_source TEXT,
            audio_text_is_music_only INTEGER DEFAULT 0,
            audio_asr_backend TEXT,
            original_resolution TEXT,
            final_resolution TEXT,
            quality_status TEXT,
            quality_note TEXT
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
            "media_type": "TEXT",
            "source_type": "TEXT",
            "source": "TEXT",
            "source_url": "TEXT",
            "product_name_input": "TEXT",
            "product_name_detected": "TEXT",
            "status": "TEXT",
            "task_state": "TEXT",
            "error": "TEXT",
            "created_at": "TEXT",
            "started_at": "TEXT",
            "finished_at": "TEXT",
            "queued_at": "TEXT",
            "error_short": "TEXT",
            "crf": "TEXT",
            "preset": "TEXT",
            "note": "TEXT",
            "history_seq": "TEXT",
            "history_task_id": "TEXT",
            "import_key": "TEXT",
            "output_json": "TEXT",
            "thumbnail_path": "TEXT",
            "tags": "TEXT",
            "sale_status": "TEXT",
            "release_date": "TEXT",
            "history_group_date": "TEXT",
            "copy_text": "TEXT",
            "copy_text_updated_at": "TEXT",
            "copy_template_index": "INTEGER",
            "audio_text_original": "TEXT",
            "audio_text_zh": "TEXT",
            "audio_text_lang": "TEXT",
            "audio_text_status": "TEXT",
            "audio_text_error": "TEXT",
            "audio_text_updated_at": "TEXT",
            "audio_text_source": "TEXT",
            "audio_text_is_music_only": "INTEGER DEFAULT 0",
            "audio_asr_backend": "TEXT",
            "original_resolution": "TEXT",
            "final_resolution": "TEXT",
            "quality_status": "TEXT",
            "quality_note": "TEXT",
        }
        for col, typ in missing_cols.items():
            if col not in cols:
                try:
                    conn.execute(f"ALTER TABLE tasks ADD COLUMN {col} {typ}")
                except sqlite3.OperationalError:
                    pass

        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_status ON tasks(status)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_task_state ON tasks(task_state)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_media_type ON tasks(media_type)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_media_kind ON tasks(media_kind)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_created ON tasks(created_at)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_history_group_date ON tasks(history_group_date)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_sale_status ON tasks(sale_status)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_batch_id ON tasks(batch_id)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_product ON tasks(product_name_detected, product_name_input)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_import_key ON tasks(import_key)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_tags ON tasks(tags)")
        conn.execute("""
        CREATE TABLE IF NOT EXISTS notifications (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            task_id INTEGER,
            created_at TEXT,
            product_name TEXT,
            status TEXT,
            quantity INTEGER DEFAULT 1,
            message TEXT,
            read_at TEXT
        )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_notifications_read ON notifications(read_at, id)")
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
        conn.execute("UPDATE tasks SET media_type=media_kind WHERE COALESCE(media_type,'')='' AND COALESCE(media_kind,'')<>''")
        conn.execute("UPDATE tasks SET task_state='pending' WHERE COALESCE(task_state,'')='' AND status='等待中'")
        conn.execute("UPDATE tasks SET task_state='running' WHERE COALESCE(task_state,'')='' AND status='处理中'")
        conn.execute("UPDATE tasks SET task_state='done' WHERE COALESCE(task_state,'')='' AND status='已完成'")
        conn.execute("UPDATE tasks SET task_state='failed' WHERE COALESCE(task_state,'')='' AND status='失败'")
        conn.execute("UPDATE tasks SET task_state='done_degraded' WHERE COALESCE(task_state,'')='' AND status='已降级完成'")
        conn.commit()

def normalize_sale_status(value):
    if hasattr(value, "default"):
        value = value.default
    return "pre_sale" if str(value or "").strip() == "pre_sale" else "released"

def normalize_release_date(value):
    if hasattr(value, "default"):
        value = value.default
    value = str(value or "").strip()
    if not value:
        return ""
    if not re.match(r"^\d{4}-\d{2}-\d{2}$", value):
        raise ValueError("预计发售日期格式必须是 YYYY-MM-DD")
    datetime.strptime(value, "%Y-%m-%d")
    return value

def task_sale_status(task):
    return normalize_sale_status(task.get("sale_status") if isinstance(task, dict) else "")

def task_history_group_date(task):
    if not isinstance(task, dict):
        return datetime.now().strftime("%Y-%m-%d")
    sale_status = task_sale_status(task)
    release_date = str(task.get("release_date") or "").strip()
    if sale_status == "pre_sale" and release_date:
        return release_date
    group_date = str(task.get("history_group_date") or "").strip()
    if group_date:
        return group_date[:10]
    for key in ["finished_at", "created_at"]:
        value = str(task.get(key) or "").strip()
        if len(value) >= 10:
            return value[:10]
    return datetime.now().strftime("%Y-%m-%d")

def build_history_group_date(sale_status, release_date, created_at):
    sale_status = normalize_sale_status(sale_status)
    release_date = normalize_release_date(release_date)
    if sale_status == "pre_sale":
        if not release_date:
            raise ValueError("待发售必须填写预计发售日期")
        return release_date
    return str(created_at or now_str())[:10]

def validate_sale_form(sale_status, release_date):
    sale_status = normalize_sale_status(sale_status)
    release_date = normalize_release_date(release_date)
    if sale_status == "pre_sale" and not release_date:
        raise ValueError("待发售必须填写预计发售日期")
    return sale_status, release_date

def normalize_task_state(value, fallback_status=""):
    state = str(value or "").strip()
    if state in TASK_STATE_LABELS:
        return state
    return STATUS_TO_STATE.get(str(fallback_status or "").strip(), "pending")

def task_state(task):
    if not isinstance(task, dict):
        return "pending"
    return normalize_task_state(task.get("task_state"), task.get("status"))

def task_state_label(task):
    return TASK_STATE_LABELS.get(task_state(task), str(task.get("status") or "待处理") if isinstance(task, dict) else "待处理")

def task_error_short(text, limit=180):
    value = str(text or "").strip()
    if not value:
        return ""
    value = re.sub(r"\s+", " ", value)
    return value[:limit]

def set_task_state(task_id, state, error="", **extra):
    state = normalize_task_state(state)
    status = STATE_TO_STATUS.get(state, "等待中")
    payload = dict(extra)
    payload["task_state"] = state
    payload["status"] = status
    if error is not None:
        payload["error"] = str(error or "")
        payload["error_short"] = task_error_short(error)
    logging.info(
        "task_state_change task_id=%s state=%s status=%s started_at=%s finished_at=%s error=%s",
        task_id, state, status, payload.get("started_at", ""), payload.get("finished_at", ""), task_error_short(error),
    )
    update_task(task_id, **payload)

def create_task(category, media_kind, source_type, source, product_name="", crf="", preset="", note="", batch_id=None, source_url="", tags=None, sale_status="released", release_date=""):
    init_db()
    batch_id = batch_id or uuid.uuid4().hex[:10]
    category = normalize_category(category, media_kind, source)
    created_at = now_str()
    sale_status, release_date = validate_sale_form(sale_status, release_date)
    history_group_date = build_history_group_date(sale_status, release_date, created_at)
    with db_connect() as conn:
        cur = conn.execute("""
        INSERT INTO tasks
        (batch_id, category, media_kind, media_type, source_type, source, source_url, product_name_input, product_name_detected,
         status, task_state, error, created_at, started_at, finished_at, queued_at, error_short, crf, preset, note, history_seq, history_task_id, import_key, output_json, thumbnail_path, tags,
         sale_status, release_date, history_group_date)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, '', '等待中', 'pending', '', ?, '', '', ?, '', ?, ?, ?, '', '', NULL, '{}', '', ?, ?, ?, ?)
        """, (batch_id, category, media_kind, media_kind, source_type, source, source_url or (source if is_url(source) else ""), product_name, created_at, created_at, crf, preset, note, tags_to_db(tags), sale_status, release_date, history_group_date))
        conn.commit()
        task_id = cur.lastrowid
    logging.info("task_created task_id=%s state=pending status=等待中 queued_at=%s category=%s media_kind=%s", task_id, created_at, category, media_kind)
    try:
        (image_queue if media_kind == "图片" else video_queue).append(task_id)
    except Exception:
        pass
    return task_id

def update_task(task_id, **kwargs):
    if not kwargs:
        return
    keys = list(kwargs.keys())
    values = [kwargs[k] for k in keys]
    sql = "UPDATE tasks SET " + ", ".join([f"{k}=?" for k in keys]) + " WHERE id=?"
    with db_connect() as conn:
        conn.execute(sql, values + [task_id])
        conn.commit()


def get_task_by_id(task_id):
    init_db()
    with db_connect() as conn:
        row = conn.execute("SELECT * FROM tasks WHERE id=?", (int(task_id),)).fetchone()
    return dict(row) if row else None


def create_notification(task, status, quantity=1, error=""):
    try:
        init_db()
        product = task_display_product_name(task) if isinstance(task, dict) else ""
        created = str(task.get("created_at") or "") if isinstance(task, dict) else ""
        message = f"上传时间：{created or now_str()}｜商品名：{product or '未命名'}｜{status}｜数量：{int(quantity or 1)}"
        if error:
            message += f"｜{str(error)[:300]}"
        with db_connect() as conn:
            conn.execute(
                "INSERT INTO notifications (task_id, created_at, product_name, status, quantity, message, read_at) VALUES (?, ?, ?, ?, ?, ?, '')",
                (int(task.get("id") or 0) if isinstance(task, dict) else 0, now_str(), product, status, int(quantity or 1), message),
            )
            conn.commit()
    except Exception as exc:
        logging.warning("写入通知失败：%s", exc)

def notification_summary(limit=20):
    init_db()
    with db_connect() as conn:
        unread = conn.execute("SELECT COUNT(*) c FROM notifications WHERE COALESCE(read_at,'')=''" ).fetchone()
        rows = conn.execute("SELECT * FROM notifications ORDER BY id DESC LIMIT ?", (int(limit),)).fetchall()
    return {"unread": int(unread["c"] if unread else 0), "items": [dict(r) for r in rows]}

def mark_notifications_read():
    init_db()
    with db_connect() as conn:
        conn.execute("DELETE FROM notifications WHERE COALESCE(read_at,'')<>''")
        conn.execute("DELETE FROM notifications WHERE COALESCE(read_at,'')=''")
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

def get_next_waiting_task(media_kind=None):
    with db_connect() as conn:
        if media_kind:
            row = conn.execute("SELECT * FROM tasks WHERE (task_state='pending' OR status='等待中') AND media_kind=? ORDER BY id ASC LIMIT 1", (media_kind,)).fetchone()
        else:
            row = conn.execute("SELECT * FROM tasks WHERE (task_state='pending' OR status='等待中') ORDER BY id ASC LIMIT 1").fetchone()
        return dict(row) if row else None

TASK_LIST_COLUMNS = """
id, batch_id, category, media_kind, media_type, source_type, source, source_url,
product_name_input, product_name_detected, status, task_state, error, error_short,
created_at, started_at, finished_at, queued_at, crf, preset, note, history_seq,
history_task_id, import_key, output_json, thumbnail_path, tags, sale_status,
release_date, history_group_date, copy_text_updated_at, copy_template_index,
audio_text_lang, audio_text_status, audio_text_error, audio_text_updated_at,
audio_text_source, audio_text_is_music_only, audio_asr_backend,
original_resolution, final_resolution, quality_status, quality_note
""".strip()

def _append_tag_filter(where, args, selected_tags):
    tags = normalize_tags(selected_tags)
    if not tags:
        return
    parts = []
    for tag in tags:
        parts.append("tags LIKE ?")
        args.append(f"%{tag}%")
    where.append("(" + " OR ".join(parts) + ")")

def query_tasks(q="", status="", category="", limit=80, only_active=False, selected_tags=None):
    init_db()
    where = ["COALESCE(status,'')<>'已删除'"]
    args = []
    if only_active:
        where.append("(task_state IN ('pending','running','failed','done_degraded') OR status IN ('等待中','处理中','失败','已降级完成'))")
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
    _append_tag_filter(where, args, selected_tags)
    sql = f"SELECT {TASK_LIST_COLUMNS} FROM tasks"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY id DESC LIMIT ?"
    args.append(int(limit))
    with db_connect() as conn:
        return [dict(r) for r in conn.execute(sql, args).fetchall()]

def task_counts():
    init_db()
    with db_connect() as conn:
        rows = conn.execute("SELECT COALESCE(NULLIF(task_state,''), status) AS s, COUNT(*) c FROM tasks WHERE COALESCE(status,'')<>'已删除' GROUP BY s").fetchall()
        d = {}
        for r in rows:
            state = normalize_task_state(r["s"], r["s"])
            d[state] = d.get(state, 0) + int(r["c"] or 0)
    return {
        "等待中": d.get("pending", 0),
        "处理中": d.get("running", 0),
        "已完成": d.get("done", 0),
        "失败": d.get("failed", 0),
        "已降级完成": d.get("done_degraded", 0),
    }

def recover_incomplete_tasks():
    init_db()
    with db_connect() as conn:
        rows = conn.execute("""
            SELECT id FROM tasks
            WHERE COALESCE(status,'')<>'已删除'
              AND (task_state IN ('pending','running') OR status IN ('等待中','处理中'))
        """).fetchall()
        ids = [int(r["id"]) for r in rows]
        conn.execute("""
            UPDATE tasks
            SET task_state='pending', status='等待中', started_at='', finished_at='', error_short=''
            WHERE COALESCE(status,'')<>'已删除'
              AND (task_state IN ('pending','running') OR status IN ('等待中','处理中'))
        """)
        conn.commit()
    if ids:
        logging.info("task_recover_pending task_ids=%s count=%s", ids, len(ids))
    return ids

# =========================
# Excel桥接
# =========================
def log_excel_disabled():
    logging.info(EXCEL_DISABLED_MESSAGE)


def get_header_map(ws):
    return {str(ws.cell(row=1, column=c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(row=1, column=c).value}


def backup_broken_excel_file(path, reason):
    log_excel_disabled()
    return ""
    if not os.path.exists(path):
        return ""
    root, ext = os.path.splitext(path)
    backup_path = f"{root}.broken_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext or '.xlsx'}"
    try:
        shutil.copy2(path, backup_path)
        logging.warning("Excel损坏已备份。path=%s error_type=%s error=%s backup=%s", path, type(reason).__name__, reason, backup_path)
        return backup_path
    except Exception as exc:
        logging.warning("Excel损坏备份失败。path=%s error_type=%s error=%s backup_error=%s", path, type(reason).__name__, reason, exc)
        return ""


def create_task_excel_template():
    log_excel_disabled()
    return
    wb = Workbook()
    try:
        ws = wb.active
        ws.title = SHEET_NAME
        for i, hh in enumerate(TASK_HEADERS, start=1):
            ws.cell(row=1, column=i, value=hh)
        tmp = os.path.join(os.path.dirname(TASK_EXCEL), f".{os.path.basename(TASK_EXCEL)}.{os.getpid()}.tmp")
        wb.save(tmp)
        os.replace(tmp, TASK_EXCEL)
    finally:
        wb.close()


def ensure_task_excel():
    log_excel_disabled()
    return
    os.makedirs(os.path.dirname(TASK_EXCEL), exist_ok=True)
    if os.path.exists(TASK_EXCEL):
        try:
            if os.path.getsize(TASK_EXCEL) < 128:
                backup = backup_broken_excel_file(TASK_EXCEL, "file too small")
                create_task_excel_template()
                logging.warning("Web任务Excel已重建。path=%s backup=%s rebuilt=True", TASK_EXCEL, backup)
                return
            wb = load_workbook(TASK_EXCEL)
        except EXCEL_RECOVERABLE_ERRORS as exc:
            backup = backup_broken_excel_file(TASK_EXCEL, exc)
            create_task_excel_template()
            logging.warning("Web任务Excel已重建。path=%s error_type=%s backup=%s rebuilt=True", TASK_EXCEL, type(exc).__name__, backup)
            return
        try:
            ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
            ws.title = SHEET_NAME
            hm = get_header_map(ws)
            for hh in TASK_HEADERS:
                if hh not in hm:
                    ws.cell(row=1, column=ws.max_column + 1, value=hh)
            tmp = os.path.join(os.path.dirname(TASK_EXCEL), f".{os.path.basename(TASK_EXCEL)}.{os.getpid()}.tmp")
            wb.save(tmp)
            os.replace(tmp, TASK_EXCEL)
        finally:
            wb.close()
        return
    create_task_excel_template()

def clear_task_excel_and_write_one(task):
    log_excel_disabled()
    return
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
    log_excel_disabled()
    return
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
    log_excel_disabled()
    return None
    last = None
    for _ in range(retries):
        try:
            return load_workbook(path, read_only=read_only, data_only=data_only)
        except EXCEL_RECOVERABLE_ERRORS as e:
            last = e
            time.sleep(delay)
    raise last

def read_history_all():
    log_excel_disabled()
    return []
    if not os.path.exists(HISTORY_EXCEL):
        return []
    try:
        wb = safe_load_workbook_retry(HISTORY_EXCEL, read_only=True, data_only=True)
    except EXCEL_RECOVERABLE_ERRORS as exc:
        logging.warning("历史 Excel 读取失败，暂不阻断队列：%s", exc)
        return []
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


def history_count_safe():
    log_excel_disabled()
    return 0
    try:
        return len(read_history_all()) if os.path.exists(HISTORY_EXCEL) else 0
    except Exception as exc:
        logging.warning("历史 Excel 计数失败，暂按 0 处理：%s", exc)
        return 0


def friendly_processor_error(text):
    value = str(text or "").strip()
    if HISTORY_EXCEL_REBUILT_MESSAGE in value:
        return HISTORY_EXCEL_REBUILT_MESSAGE
    if "Traceback (most recent call last)" in value:
        if "rakuten" in value.lower() or "item.rakuten.co.jp" in value.lower():
            return "乐天商品页图片解析失败，请确认链接可访问后重试。"
        return value.splitlines()[-1][:300] if value.splitlines() else "处理失败，请查看日志。"
    return value[:3000]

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


def _readable_video_path(path):
    real = physical_path(path)
    return bool(real and os.path.isfile(real) and os.access(real, os.R_OK) and is_video_file(real))


def latest_video_in_task_dirs(task, outputs):
    roots = []
    for path in list((outputs or {}).values()) + [task.get("source"), task.get("source_url")]:
        if not path:
            continue
        real = physical_path(path)
        if os.path.isfile(real):
            roots.append(os.path.dirname(real))
        elif os.path.isdir(real):
            roots.append(real)
    marker_values = [
        str(task.get("history_task_id") or "").strip(),
        str(task.get("id") or "").strip(),
        str(task.get("product_name_detected") or task.get("product_name_input") or "").strip(),
    ]
    candidates = []
    seen_roots = set()
    for root in roots:
        root = os.path.abspath(root)
        if root in seen_roots or not os.path.isdir(root):
            continue
        seen_roots.add(root)
        try:
            for dirpath, _, files in os.walk(root):
                for name in files:
                    path = os.path.join(dirpath, name)
                    if not _readable_video_path(path):
                        continue
                    score = os.path.getmtime(path)
                    lower = path.lower()
                    if any(marker and marker.lower() in lower for marker in marker_values):
                        score += 10_000_000_000
                    candidates.append((score, path))
        except Exception as exc:
            logging.warning("扫描任务输出目录视频失败 root=%s error=%s", root, exc)
    if not candidates:
        return ""
    return max(candidates, key=lambda item: item[0])[1]


def video_path_candidates_for_task(task, outputs):
    candidates = []
    task = task or {}
    outputs = outputs or {}
    ordered_task_keys = [
        "video_path", "original_video_path", "processed_video_path",
        "no_watermark_video_path", "kanna_video_path", "luckycat_video_path",
        "source",
    ]
    for key in ordered_task_keys:
        value = task.get(key)
        if value:
            candidates.append((f"task.{key}", value))
    ordered_output_keys = [
        "video_path", "original_video_path", "processed_video_path",
        "no_watermark_video_path", "kanna_video_path", "luckycat_video_path",
        "原视频路径", "成品视频路径（原视频）", "成品视频路径（无水印）",
        "成品视频路径（chibakanna）", "成品视频路径（招财猫）",
        "成品视频路径（无水印_9比16）", "成品视频路径（无水印_3比4）",
        "成品视频路径（chibakanna_9比16）", "成品视频路径（chibakanna_3比4）",
        "成品视频路径（招财猫_9比16）", "成品视频路径（招财猫_3比4）",
    ]
    for key in ordered_output_keys:
        value = outputs.get(key)
        if value:
            candidates.append((f"outputs.{key}", value))
    for key, value in outputs.items():
        if value and "视频" in str(key):
            candidates.append((f"outputs.{key}", value))
    latest = latest_video_in_task_dirs(task, outputs)
    if latest:
        candidates.append(("latest_task_dir", latest))
    seen = set()
    out = []
    for source, path in candidates:
        real = physical_path(path)
        norm = os.path.normcase(os.path.abspath(real)) if real else ""
        if not norm or norm in seen:
            continue
        seen.add(norm)
        out.append((source, real))
    return out


def preferred_video_output_path(outputs, task=None):
    task = task or {}
    candidates = video_path_candidates_for_task(task, outputs)
    logging.info("音频文字 task_id=%s 候选视频路径=%s", task.get("id") or "", json.dumps(candidates, ensure_ascii=False))
    for source, path in candidates:
        if _readable_video_path(path):
            logging.info("音频文字 task_id=%s 选中视频路径 source=%s path=%s", task.get("id") or "", source, path)
            return path
    logging.warning("音频文字 task_id=%s 没有找到可读视频文件，候选=%s", task.get("id") or "", json.dumps(candidates, ensure_ascii=False))
    return ""


def _ffmpeg_error_is_no_audio(text):
    value = str(text or "").lower()
    return any(x in value for x in ["does not contain any stream", "audio:0kb", "stream specifier", "matches no streams", "no audio", "音频"])


def _old_preferred_video_output_path(outputs):
    prefer = [
        "成品视频路径（无水印）",
        "成品视频路径（chibakanna）",
        "成品视频路径（招财猫）",
        "成品视频路径（原视频）",
    ]
    for key in prefer:
        path = outputs.get(key)
        if path and path_exists(path) and is_video_file(physical_path(path)):
            return physical_path(path)
    for key, path in (outputs or {}).items():
        if "成品视频" in str(key) and path and path_exists(path) and is_video_file(physical_path(path)):
            return physical_path(path)
    for path in (outputs or {}).values():
        if path and path_exists(path) and is_video_file(physical_path(path)):
            return physical_path(path)
    return ""


def extract_audio_with_ffmpeg(video_path, audio_path):
    os.makedirs(os.path.dirname(audio_path), exist_ok=True)
    cmd = [
        "ffmpeg", "-y", "-i", video_path,
        "-vn", "-ac", "1", "-ar", "16000", "-f", "wav", audio_path,
    ]
    try:
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            timeout=180,
        )
    except Exception as exc:
        return False, str(exc)
    err = ((proc.stdout or "")[-1200:] + "\n" + (proc.stderr or "")[-1200:]).strip()
    logging.info("音频文字 ffmpeg_result returncode=%s audio_path=%s detail=%s", proc.returncode, audio_path, err[:500])
    if proc.returncode != 0:
        return False, err or "ffmpeg 音频抽取失败"
    if not os.path.exists(audio_path) or os.path.getsize(audio_path) <= 256:
        return False, err or "视频没有可识别音频"
    return True, ""


ASR_UNAVAILABLE_MESSAGE = "未安装音频识别模块，请安装 faster-whisper 或 whisper。"
ASR_INSTALL_HINT = "py -3.14 -m pip install faster-whisper"

def detect_asr_backend():
    try:
        if importlib.util.find_spec("faster_whisper") is not None:
            return "faster-whisper"
    except Exception:
        logging.exception("ASR backend detect failed: faster-whisper")
    try:
        if importlib.util.find_spec("whisper") is not None:
            return "whisper"
    except Exception:
        logging.exception("ASR backend detect failed: whisper")
    return "unavailable"

def transcribe_audio_local(audio_path):
    backend = detect_asr_backend()
    if backend == "unavailable":
        logging.error("ASR unavailable: faster-whisper and whisper are not installed. install_hint=%s", ASR_INSTALL_HINT)
        raise RuntimeError(f"{ASR_UNAVAILABLE_MESSAGE} 安装提示：{ASR_INSTALL_HINT}")
    faster_error = ""
    try:
        from faster_whisper import WhisperModel
        model_name = os.getenv("FASTER_WHISPER_MODEL", "small").strip() or "small"
        device = os.getenv("FASTER_WHISPER_DEVICE", "auto").strip() or "auto"
        compute_type = os.getenv("FASTER_WHISPER_COMPUTE_TYPE", "auto").strip() or "auto"
        model = WhisperModel(model_name, device=device, compute_type=compute_type)
        language = os.getenv("AUDIO_TEXT_ASR_LANGUAGE", "auto").strip().lower()
        kwargs = {"vad_filter": True}
        if language in {"ja", "en", "ko"}:
            kwargs["language"] = language
        segments, info = model.transcribe(audio_path, **kwargs)
        text = "\n".join(str(seg.text or "").strip() for seg in segments if str(seg.text or "").strip()).strip()
        return {"text": text, "language": getattr(info, "language", "") or "", "source": f"faster-whisper:{model_name}", "backend": "faster-whisper"}
    except Exception as first_exc:
        faster_error = str(first_exc)
        logging.exception("faster-whisper 不可用或识别失败")
    try:
        import whisper
        model_name = os.getenv("WHISPER_MODEL", "small").strip() or "small"
        model = whisper.load_model(model_name)
        language = os.getenv("AUDIO_TEXT_ASR_LANGUAGE", "auto").strip().lower()
        kwargs = {}
        if language in {"ja", "en", "ko"}:
            kwargs["language"] = language
        result = model.transcribe(audio_path, **kwargs)
        return {"text": str(result.get("text") or "").strip(), "language": str(result.get("language") or "").strip(), "source": f"whisper:{model_name}", "backend": "whisper"}
    except Exception as exc:
        logging.exception("openai-whisper 不可用或识别失败")
        if backend == "faster-whisper":
            raise RuntimeError(f"本地 Whisper 不可用或识别失败：faster-whisper={faster_error}; whisper={exc}")
        raise RuntimeError(f"本地 Whisper 不可用或识别失败：{exc}")


def _parse_json_object(text):
    value = str(text or "").strip()
    if value.startswith("```"):
        value = re.sub(r"^```(?:json)?", "", value, flags=re.I).strip()
        value = re.sub(r"```$", "", value).strip()
    start = value.find("{")
    end = value.rfind("}")
    if start >= 0 and end > start:
        value = value[start:end + 1]
    return json.loads(value)


def ai_analyze_audio_text(original, lang=""):
    text = str(original or "").strip()
    if not text:
        return {"status": "no_speech", "zh": "", "content_type": "无有效人声"}
    key = os.getenv("DEEPSEEK_API_KEY", "").strip()
    if not key:
        return {}
    prompt = (
        "请判断这段视频音频识别文本的内容类型，并把商品介绍、旁白说明、使用方法翻译为简体中文。"
        "如果是纯音乐、音乐歌词、无有效人声，不要输出正文。"
        "只返回 JSON：{\"content_type\":\"商品介绍/旁白说明/使用方法/音乐歌词/纯音乐/无有效人声\","
        "\"status\":\"translated/music_only/no_speech\",\"zh\":\"简体中文译文或空\"}。\n\n"
        f"语言：{lang or 'unknown'}\n文本：{text[:6000]}"
    )
    payload = {
        "model": "deepseek-chat",
        "messages": [
            {"role": "system", "content": "你是电商视频音频文案整理助手，只输出 JSON。"},
            {"role": "user", "content": prompt},
        ],
        "temperature": 0.1,
    }
    headers = {"Authorization": f"Bearer {key}", "Content-Type": "application/json"}
    res = requests.post("https://api.deepseek.com/v1/chat/completions", headers=headers, json=payload, timeout=45)
    res.raise_for_status()
    content = res.json()["choices"][0]["message"]["content"]
    return _parse_json_object(content)


def classify_audio_text(original, lang=""):
    text = str(original or "").strip()
    if not text:
        return {"status": "no_speech", "content_type": "无有效人声"}
    lowered = text.lower()
    music_marks = ["歌词", "lyrics", "歌って", "歌う", "ラララ", "lalala", "啦啦啦", "純音楽", "纯音乐"]
    if any(mark in lowered for mark in music_marks) or re.fullmatch(r"[\s♪♫ー〜~ララら啦laLA]+", text):
        return {"status": "music_only", "content_type": "音乐歌词"}
    return {"status": "translated", "content_type": "商品介绍"}


def translate_audio_text(original, lang=""):
    text = str(original or "").strip()
    if not text:
        return ""
    try:
        ai = ai_analyze_audio_text(text, lang)
        status = str(ai.get("status") or "").strip()
        if status in {"music_only", "no_speech"}:
            return ""
        zh = str(ai.get("zh") or "").strip()
        if zh:
            return zh
    except Exception as exc:
        logging.warning("音频文字 AI 翻译失败：%s", exc)
    if lang and lang.lower().startswith("zh"):
        return text
    return text


def analyze_audio_text(original, lang=""):
    text = str(original or "").strip()
    if not text:
        return {"status": "no_speech", "content_type": "无有效人声", "zh": ""}
    try:
        ai = ai_analyze_audio_text(text, lang)
    except Exception as exc:
        logging.warning("音频文字 AI 分类失败：%s", exc)
        ai = {}
    content_type = str(ai.get("content_type") or "").strip()
    status = str(ai.get("status") or "").strip()
    if content_type in {"纯音乐", "音乐歌词", "无有效人声"}:
        status = "no_speech" if content_type == "无有效人声" else "music_only"
    if status not in {"translated", "music_only", "no_speech"}:
        status = classify_audio_text(text, lang).get("status") or "translated"
    if status in {"music_only", "no_speech"}:
        return {"status": status, "content_type": content_type or ("无有效人声" if status == "no_speech" else "音乐歌词"), "zh": ""}
    zh = str(ai.get("zh") or "").strip() or translate_audio_text(text, lang)
    return {"status": "translated", "content_type": content_type or "商品介绍", "zh": zh}


def mark_audio_text_no_body(task_id, status, error="", lang="", source=""):
    backend = detect_asr_backend() if status == "error" and ASR_UNAVAILABLE_MESSAGE in str(error or "") else ""
    update_task(
        task_id,
        audio_text_original="",
        audio_text_zh="",
        audio_text_lang=lang or "",
        audio_text_status=status,
        audio_text_error=str(error or "")[:1000],
        audio_text_updated_at=now_str(),
        audio_text_source=source or "",
        audio_text_is_music_only=1 if status in {"music_only", "no_speech", "no_audio"} else 0,
        audio_asr_backend=backend,
    )


def process_task_audio_text(task, outputs):
    if str(task.get("media_kind") or "") != "视频":
        return {"ok": True, "skipped": True}
    task_id = int(task["id"])
    video_path = preferred_video_output_path(outputs or {}, task=task)
    if not video_path:
        mark_audio_text_no_body(task_id, "error", "没有找到可抽取音频的视频文件")
        return {"ok": False, "status": "error"}
    asr_backend = detect_asr_backend()
    update_task(task_id, audio_text_status="processing", audio_text_error="", audio_text_updated_at=now_str(), audio_text_source=video_path, audio_asr_backend=asr_backend)
    try:
        with tempfile.TemporaryDirectory(prefix="media_audio_text_") as tmp:
            audio_path = os.path.join(tmp, f"task_{task_id}.wav")
            ok, err = extract_audio_with_ffmpeg(video_path, audio_path)
            if not ok:
                status = "no_audio" if _ffmpeg_error_is_no_audio(err) else "error"
                mark_audio_text_no_body(task_id, status, err, source=video_path)
                return {"ok": False, "status": status, "error": err}
            result = transcribe_audio_local(audio_path)
        original = str(result.get("text") or "").strip()
        lang = str(result.get("language") or "").strip()
        logging.info("音频文字 task_id=%s ASR语言=%s source=%s text_len=%s", task_id, lang or "unknown", result.get("source") or "", len(original))
        source = str(result.get("source") or "whisper").strip()
        asr_backend = str(result.get("backend") or source.split(":", 1)[0] or asr_backend).strip()
        analysis = analyze_audio_text(original, lang)
        status = str(analysis.get("status") or "translated")
        if status in {"music_only", "no_speech"}:
            mark_audio_text_no_body(task_id, status, str(analysis.get("content_type") or ""), lang=lang, source=source)
            return {"ok": True, "status": status}
        update_task(
            task_id,
            audio_text_original=original,
            audio_text_zh=str(analysis.get("zh") or "").strip(),
            audio_text_lang=lang,
            audio_text_status="translated",
            audio_text_error="",
            audio_text_updated_at=now_str(),
            audio_text_source=source,
            audio_text_is_music_only=0,
            audio_asr_backend=asr_backend,
        )
        return {"ok": True, "status": "translated"}
    except Exception as exc:
        logging.warning("任务 %s 音频文字处理失败：%s", task_id, exc)
        update_task(
            task_id,
            audio_text_status="error",
            audio_text_error=str(exc)[:1000],
            audio_text_updated_at=now_str(),
            audio_text_source=video_path,
            audio_text_is_music_only=0,
            audio_asr_backend=detect_asr_backend(),
        )
        return {"ok": False, "status": "error", "error": str(exc)}


def retranslate_audio_text(task_id):
    task = get_task_by_id(task_id)
    if not task:
        return {"ok": False, "error": "任务不存在"}
    original = str(task.get("audio_text_original") or "").strip()
    if not original:
        return {"ok": False, "error": "没有可翻译的原文"}
    zh = translate_audio_text(original, str(task.get("audio_text_lang") or ""))
    update_task(
        task_id,
        audio_text_zh=zh,
        audio_text_status="translated",
        audio_text_error="",
        audio_text_updated_at=now_str(),
        audio_text_is_music_only=0,
    )
    return {"ok": True, "zh": zh}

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
    log_excel_disabled()
    return 0, 0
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
def _processor_headers():
    headers = list(processor.get_required_headers())
    for header in TASK_HEADERS:
        if header not in headers:
            headers.append(header)
    return headers


def _apply_expanded_media_items_to_task(task, media_items, source_url, note_prefix):
    if not media_items:
        return task
    first = dict(media_items[0])
    queued = 0
    batch_id = task.get("batch_id") or uuid.uuid4().hex[:10]
    for item in media_items[1:]:
        media_kind = item.get("media_kind") or guess_kind_from_url_or_file(item.get("url"))
        task_category = "线上视频" if media_kind == "视频" else "线上图片"
        create_task(
            task_category,
            media_kind,
            "url",
            item["url"],
            product_name=item.get("title") or task.get("product_name_input") or "",
            crf=task.get("crf") or "",
            preset=task.get("preset") or "",
            note=f"{note_prefix} 展开自任务 {task.get('id')}",
            batch_id=batch_id,
            source_url=source_url,
            tags=tags_from_db(task.get("tags") or ""),
            sale_status=task.get("sale_status") or "released",
            release_date=task.get("release_date") or "",
        )
        queued += 1
        logging.info("online_expand_item parent_task_id=%s index=%s type=%s url=%s", task.get("id"), item.get("title"), media_kind, item.get("url"))
    first_kind = first.get("media_kind") or guess_kind_from_url_or_file(first.get("url"))
    first_category = "线上视频" if first_kind == "视频" else "线上图片"
    update_task(
        task["id"],
        category=first_category,
        media_kind=first_kind,
        media_type=first_kind,
        source=first["url"],
        source_url=source_url,
        product_name_input=first.get("title") or task.get("product_name_input") or "",
        batch_id=batch_id,
    )
    task = dict(task)
    task.update({
        "category": first_category,
        "media_kind": first_kind,
        "media_type": first_kind,
        "source": first["url"],
        "source_url": source_url,
        "product_name_input": first.get("title") or task.get("product_name_input") or "",
        "batch_id": batch_id,
    })
    logging.info("online_expand_complete task_id=%s source_url=%s total=%s queued_extra=%s", task.get("id"), source_url, len(media_items), queued)
    return task

def _maybe_expand_db_only_online_image_task(task):
    """Expand online image page/carousel tasks inside the background worker."""
    if str(task.get("category") or "") != "线上图片":
        return task
    source = str(task.get("source") or "").strip()
    if not is_url(source):
        return task
    source_url = normalize_instagram_url(source) if is_instagram_post_url(source) else source
    items = [{"url": source, "title": task.get("product_name_input") or "", "source_url": source_url}]
    expanded = expand_instagram_image_items(items, "线上图片")
    expanded = expand_online_page_image_items(expanded, "线上图片")
    media_items = [item for item in expanded if str(item.get("url") or "").strip() and item.get("url") != source]
    if not media_items and len(expanded) > 1:
        media_items = [item for item in expanded if str(item.get("url") or "").strip()]
    if len(media_items) <= 1 and (not media_items or media_items[0].get("url") == source):
        return task
    image_count = sum(1 for item in media_items if (item.get("media_kind") or guess_kind_from_url_or_file(item.get("url"))) == "图片")
    video_count = sum(1 for item in media_items if (item.get("media_kind") or guess_kind_from_url_or_file(item.get("url"))) == "视频")
    logging.info(
        "online_expand task_id=%s entry=online_image source_url=%s media_count=%s image_count=%s video_count=%s",
        task.get("id"), source_url, len(media_items), image_count, video_count,
    )
    return _apply_expanded_media_items_to_task(task, media_items, source_url, "DB-only online")


def _task_to_processor_row(task):
    headers = _processor_headers()
    ws = MemoryWorksheet(headers)
    header_map = processor.get_header_map(ws)
    source = task["source"]
    source_type = task["source_type"]
    media_kind = task["media_kind"]
    data = {
        "日期": today_cn(),
        "seq": task.get("id") or "",
        "任务分类": task["category"],
        "图片/视频分量": media_kind,
        "原视频链接": source if (source_type == "url" and media_kind == "视频") else "",
        "图片链接": source if (source_type == "url" and media_kind == "图片") else "",
        "本地图片路径": source if source_type == "file" else "",
        "商品名": task.get("product_name_input") or "",
        "是否去除已有水印": "",
        "是否重新处理": "是",
        "crf": task.get("crf") or "",
        "preset": task.get("preset") or "",
        "备注": f"DB任务ID:{task['id']} {task.get('note') or ''}".strip(),
        "处理状态": "未处理",
        "Excel录入时间": task.get("created_at") or now_str(),
    }
    for key, value in data.items():
        if key in header_map:
            processor.set_cell(ws, 2, header_map, key, value)
    return ws, header_map


def _row_to_history_dict(ws, header_map):
    return {header: processor.get_cell(ws, 2, header_map, header) for header in _processor_headers() if header in header_map}


def _run_processor_for_task_db_only(task):
    processor.setup_dirs()
    task = _maybe_expand_db_only_online_image_task(dict(task))
    ws, header_map = _task_to_processor_row(task)
    seq_counter = int(task.get("id") or 1)
    processor.process_row(ws, 2, header_map, seq_counter)
    row = _row_to_history_dict(ws, header_map)
    outputs = collect_outputs_from_history(row)
    for index, (key, local_path) in enumerate(outputs.items(), 1):
        logging.info(
            "DB-only output task_id=%s source=%s index=%s type=%s url=%s local_path=%s error=",
            task.get("id"),
            "online_image" if task.get("category") == "线上图片" else "online_video" if task.get("category") == "线上视频" else task.get("category"),
            index,
            "视频" if "视频" in key else "图片" if "图片" in key else "文件",
            task.get("source_url") or task.get("source") or "",
            local_path,
        )
    product = row.get("识别商品名") or row.get("商品名") or task.get("product_name_input") or ""
    status = str(row.get("处理状态") or "").strip() or "失败"
    error_text = str(row.get("失败原因") or "").strip()
    thumb_path = make_task_thumbnail(task["id"], outputs)
    update_payload = dict(
        finished_at=now_str(),
        product_name_detected=product,
        history_seq=str(row.get("seq") or task.get("id") or ""),
        history_task_id=str(row.get("task_id") or ""),
        output_json=json.dumps(outputs, ensure_ascii=False),
        thumbnail_path=thumb_path,
        original_resolution=str(row.get("原视频尺寸") or row.get("原图片尺寸") or ""),
        final_resolution=str(row.get("成品视频尺寸") or row.get("成品图片尺寸") or ""),
        quality_status=str(row.get("quality_status") or row.get("清晰度状态") or ""),
        quality_note=str(row.get("quality_note") or row.get("清晰度说明") or ""),
    )
    quality_state = str(update_payload.get("quality_status") or "").strip()
    if status == "已完成" and quality_state == "degraded":
        status = "已降级完成"
    if status == "已完成":
        set_task_state(task["id"], "done", error="", **update_payload)
        if str(task.get("media_kind") or "") == "视频":
            process_task_audio_text(task, outputs)
        done_task = dict(task)
        done_task["product_name_detected"] = product
        create_notification(done_task, "成功", quantity=1)
        return True
    if status == "已降级完成":
        set_task_state(task["id"], "done_degraded", error=error_text, **update_payload)
        done_task = dict(task)
        done_task["product_name_detected"] = product
        create_notification(done_task, "降级完成", quantity=1, error=error_text)
        return True
    set_task_state(task["id"], "failed", error=error_text or "处理失败", **update_payload)
    fail_task = dict(task)
    fail_task["product_name_detected"] = product
    create_notification(fail_task, "失败", quantity=1, error=error_text or "处理失败")
    return False


def run_processor_for_task(task):
    logging.info(EXCEL_DISABLED_MESSAGE)
    return _run_processor_for_task_db_only(task)


def run_processor_for_tasks_batch(tasks):
    """批量任务：DB-only 模式逐条处理，单项失败不阻断后续任务。"""
    if not tasks:
        return 0
    logging.info(EXCEL_DISABLED_MESSAGE)
    done = 0
    for task in tasks:
        try:
            if _run_processor_for_task_db_only(task):
                done += 1
        except Exception as exc:
            logging.exception("DB-only 批量任务失败 task_id=%s", task.get("id"))
            error_text = friendly_processor_error(str(exc))
            set_task_state(task["id"], "failed", error=error_text, finished_at=now_str())
            create_notification(task, "失败", quantity=1, error=error_text)
    return done


def _sync_worker_running():
    global _worker_running
    _worker_running = (_image_worker_running > 0 or _video_worker_running > 0)

def _start_image_worker():
    global _image_worker_running, _last_run
    with _image_lock:
        if _image_worker_running >= IMAGE_WORKER_CONCURRENCY:
            return False
        _image_worker_running += 1
        _sync_worker_running()

    def run():
        global _image_worker_running, _last_run
        processed = 0
        try:
            while True:
                image_tasks = get_waiting_image_tasks(limit=IMAGE_BATCH_LIMIT)
                if not image_tasks:
                    break
                ids = [t["id"] for t in image_tasks]
                for t in image_tasks:
                    update_task(t["id"], status="处理中", started_at=now_str(), error="")
                _last_run = {"status": "运行中", "time": now_str(), "message": f"图片队列处理中 {len(image_tasks)} 个：{ids}"}
                try:
                    processed += run_processor_for_tasks_batch(image_tasks)
                except Exception as e:
                    error_text = friendly_processor_error(e)
                    for t in image_tasks:
                        update_task(t["id"], status="失败", error=error_text, finished_at=now_str())
                        create_notification(t, "失败", quantity=1, error=error_text)
                    _last_run = {"status": "失败", "time": now_str(), "message": f"图片队列失败：{error_text}"}
        finally:
            with _image_lock:
                _image_worker_running = max(0, _image_worker_running - 1)
                _sync_worker_running()
            if not _worker_running:
                _last_run = {"status": "完成", "time": now_str(), "message": f"队列处理完成。图片本轮 {processed} 个。"}

    threading.Thread(target=run, daemon=True, name="image_queue_worker").start()
    return True

def _start_video_worker():
    global _video_worker_running, _last_run
    with _video_lock:
        if _video_worker_running >= VIDEO_WORKER_CONCURRENCY:
            return False
        _video_worker_running += 1
        _sync_worker_running()

    def run():
        global _video_worker_running, _last_run
        processed = 0
        try:
            while True:
                task = get_next_waiting_task(media_kind="视频")
                if not task:
                    break
                update_task(task["id"], status="处理中", started_at=now_str(), error="")
                _last_run = {"status": "运行中", "time": now_str(), "message": f"视频队列处理中 #{task['id']}：{task['category']} {task['source']}"}
                try:
                    run_processor_for_task(task)
                    processed += 1
                except Exception as e:
                    error_text = friendly_processor_error(e)
                    update_task(task["id"], status="失败", error=error_text, finished_at=now_str())
                    create_notification(task, "失败", quantity=1, error=error_text)
                    _last_run = {"status": "失败", "time": now_str(), "message": f"视频任务 #{task['id']} 失败：{error_text}"}
        finally:
            with _video_lock:
                _video_worker_running = max(0, _video_worker_running - 1)
                _sync_worker_running()
            if not _worker_running:
                _last_run = {"status": "完成", "time": now_str(), "message": f"队列处理完成。视频本轮 {processed} 个。"}

    threading.Thread(target=run, daemon=True, name="video_queue_worker").start()
    return True

def _start_background_worker():
    global _background_worker_running, _worker_running, _last_run
    with _background_worker_lock:
        if _background_worker_running >= BACKGROUND_WORKER_CONCURRENCY:
            return False
        _background_worker_running += 1
        _worker_running = True

    def run():
        global _background_worker_running, _worker_running, _image_worker_running, _video_worker_running, _last_run
        processed = 0
        try:
            while True:
                task = get_next_waiting_task()
                if not task:
                    break
                task_id = task["id"]
                started = now_str()
                if str(task.get("media_kind") or "") == "视频":
                    _video_worker_running = 1
                    _image_worker_running = 0
                else:
                    _image_worker_running = 1
                    _video_worker_running = 0
                set_task_state(task_id, "running", error="", started_at=started, finished_at="")
                _last_run = {"status": "运行中", "time": started, "message": f"后台队列处理中 #{task_id}：{task.get('category')} {task.get('source')}"}
                logging.info("task_start task_id=%s state=running started_at=%s", task_id, started)
                try:
                    run_processor_for_task(task)
                    processed += 1
                    finished_task = get_task_by_id(task_id) or {}
                    logging.info(
                        "task_finish task_id=%s state=%s started_at=%s finished_at=%s error=%s",
                        task_id, task_state(finished_task), started, finished_task.get("finished_at") or now_str(), task_error_short(finished_task.get("error")),
                    )
                except Exception as exc:
                    error_text = friendly_processor_error(str(exc))
                    logging.exception("background_task_failed task_id=%s", task_id)
                    set_task_state(task_id, "failed", error=error_text, finished_at=now_str())
                    create_notification(task, "失败", quantity=1, error=error_text)
                    _last_run = {"status": "失败", "time": now_str(), "message": f"任务 #{task_id} 失败：{error_text}"}
        finally:
            with _background_worker_lock:
                _background_worker_running = max(0, _background_worker_running - 1)
                _worker_running = _background_worker_running > 0
                _image_worker_running = 0
                _video_worker_running = 0
            if not _worker_running:
                _last_run = {"status": "完成", "time": now_str(), "message": f"后台队列处理完成。本轮 {processed} 个。"}

    threading.Thread(target=run, daemon=True, name="background_task_worker").start()
    return True

def worker_loop():
    started = _start_background_worker()
    if started:
        return True, "后台队列已启动。"
    return False, "后台队列正在处理。"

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


def save_poster_upload(upload: UploadFile):
    original = safe_filename(upload.filename or f"poster_{uuid.uuid4().hex}")
    ext = os.path.splitext(original)[1].lower()
    if ext not in IMAGE_EXTS:
        raise HTTPException(status_code=400, detail="图片文字翻译海报只支持图片")
    source_dir = os.path.join(POSTER_DIR, "source")
    os.makedirs(source_dir, exist_ok=True)
    name = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}_{original}"
    target = os.path.join(source_dir, name)
    with open(target, "wb") as f:
        shutil.copyfileobj(upload.file, f)
    return target


def create_completed_poster_task(source_path, poster_path, product_name="", translated_text=""):
    init_db()
    batch_id = uuid.uuid4().hex[:10]
    now = now_str()
    product = str(product_name or "").strip() or "图片文字翻译海报"
    outputs = {
        "原图片路径": source_path,
        "成品图片路径（中文海报）": poster_path,
    }
    thumb = ""
    with db_connect() as conn:
        cur = conn.execute("""
        INSERT INTO tasks
        (batch_id, category, media_kind, source_type, source, source_url, product_name_input, product_name_detected,
         status, error, created_at, started_at, finished_at, crf, preset, note, history_seq, history_task_id, import_key,
         output_json, thumbnail_path, tags, copy_text, copy_text_updated_at)
        VALUES (?, '图片文字翻译海报', '图片', 'file', ?, '', ?, ?, '已完成', '', ?, ?, ?, '', '', 'OCR翻译海报', '', '', NULL, ?, '', '', ?, ?)
        """, (batch_id, source_path, product, product, now, now, now, json.dumps(outputs, ensure_ascii=False), translated_text, now))
        task_id = cur.lastrowid
        conn.commit()
    thumb = make_task_thumbnail(task_id, outputs)
    if thumb:
        update_task(task_id, thumbnail_path=thumb)
    return task_id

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


def run_tesseract_image_blocks(image_path):
    exe = find_tesseract_executable()
    if not exe:
        return []
    cmd = [exe, image_path, "stdout", "-l", "jpn+eng", "--oem", "3", "--psm", "11", "tsv"]
    try:
        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="ignore", timeout=180)
    except Exception as exc:
        logging.warning("海报 OCR 调用失败：%s", exc)
        return []
    if proc.returncode != 0:
        logging.warning("海报 OCR 失败：%s", (proc.stderr or "")[-500:])
        return []
    lines = [line.split("\t") for line in (proc.stdout or "").splitlines() if line.strip()]
    if len(lines) <= 1:
        return []
    header = lines[0]
    idx = {name: i for i, name in enumerate(header)}
    blocks = []
    current = None
    current_key = None
    for parts in lines[1:]:
        try:
            text = parts[idx.get("text", -1)].strip()
            conf = float(parts[idx.get("conf", -1)] or -1)
            level = int(parts[idx.get("level", -1)] or 0)
            if not text or conf < 20 or level < 4:
                continue
            left = int(parts[idx["left"]]); top = int(parts[idx["top"]])
            width = int(parts[idx["width"]]); height = int(parts[idx["height"]])
            key = (parts[idx.get("block_num", 0)], parts[idx.get("par_num", 0)], parts[idx.get("line_num", 0)])
        except Exception:
            continue
        if current_key != key:
            if current:
                blocks.append(current)
            current_key = key
            current = {"text": text, "box": [left, top, left + width, top + height], "conf": conf}
        else:
            current["text"] += " " + text
            x1, y1, x2, y2 = current["box"]
            current["box"] = [min(x1, left), min(y1, top), max(x2, left + width), max(y2, top + height)]
            current["conf"] = max(current["conf"], conf)
    if current:
        blocks.append(current)
    return blocks


def translate_poster_text_blocks(blocks):
    texts = [str(block.get("text") or "").strip() for block in blocks if str(block.get("text") or "").strip()]
    if not texts:
        return [], ""
    joined = "\n".join(f"{i + 1}. {text}" for i, text in enumerate(texts))
    key = os.getenv("DEEPSEEK_API_KEY", "").strip()
    translations = []
    if key:
        prompt = (
            "请把图片里的日文/英文自然翻译成适合小红书海报的简体中文。"
            "不要逐字硬翻，保持简短。按原编号逐行输出 JSON 数组字符串，每项只放译文。\n\n"
            + joined[:6000]
        )
        payload = {
            "model": "deepseek-chat",
            "messages": [
                {"role": "system", "content": "你是海报文字本地化助手，只输出 JSON 数组。"},
                {"role": "user", "content": prompt},
            ],
            "temperature": 0.2,
        }
        try:
            res = requests.post("https://api.deepseek.com/v1/chat/completions", headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"}, json=payload, timeout=45)
            res.raise_for_status()
            content = res.json()["choices"][0]["message"]["content"]
            parsed = json.loads(re.sub(r"^```(?:json)?|```$", "", str(content).strip(), flags=re.I).strip())
            if isinstance(parsed, list):
                translations = [str(x or "").strip() for x in parsed]
        except Exception as exc:
            logging.warning("海报 AI 翻译失败，使用原文兜底：%s", exc)
    if len(translations) < len(texts):
        translations = texts
    for block, zh in zip(blocks, translations):
        block["zh"] = to_simplified_cn(zh)
    return blocks, "\n".join(block.get("zh") or "" for block in blocks if block.get("zh"))


def load_poster_font(size):
    candidates = [
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts", "NotoSansCJK-Regular.ttc"),
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\YuGothB.ttc",
        r"C:\Windows\Fonts\meiryob.ttc",
        "arial.ttf",
    ]
    for path in candidates:
        try:
            if os.path.exists(path) or path.endswith(".ttf") or path.endswith(".ttc"):
                return ImageFont.truetype(path, size=size)
        except Exception:
            continue
    return ImageFont.load_default()


def wrap_text_to_width(draw, text, font, max_width):
    chars = list(str(text or ""))
    lines = []
    line = ""
    for ch in chars:
        test = line + ch
        try:
            width = draw.textbbox((0, 0), test, font=font)[2]
        except Exception:
            width = len(test) * 12
        if line and width > max_width:
            lines.append(line)
            line = ch
        else:
            line = test
    if line:
        lines.append(line)
    return lines or [""]


def generate_translated_poster(input_path, output_path, target_size=(1080, 1440)):
    blocks = run_tesseract_image_blocks(input_path)
    blocks, translated_text = translate_poster_text_blocks(blocks)
    with Image.open(input_path) as src:
        src = ImageOps.exif_transpose(src).convert("RGB")
        original_w, original_h = src.size
        src.thumbnail(target_size, Image.Resampling.LANCZOS)
        canvas = Image.new("RGB", target_size, (246, 239, 226))
        x = (target_size[0] - src.width) // 2
        y = (target_size[1] - src.height) // 2
        canvas.paste(src, (x, y))
        overlay = Image.new("RGBA", target_size, (0, 0, 0, 0))
        draw = ImageDraw.Draw(overlay)
        scale = min(target_size[0] / max(1, original_w), target_size[1] / max(1, original_h))
        for block in blocks:
            zh = str(block.get("zh") or "").strip()
            if not zh:
                continue
            bx1, by1, bx2, by2 = block.get("box") or [0, 0, 0, 0]
            rx1 = int(x + bx1 * scale) - 8
            ry1 = int(y + by1 * scale) - 6
            rx2 = int(x + bx2 * scale) + 8
            ry2 = int(y + by2 * scale) + 10
            rx1, ry1 = max(8, rx1), max(8, ry1)
            rx2, ry2 = min(target_size[0] - 8, rx2), min(target_size[1] - 8, ry2)
            font_size = max(24, min(46, int((ry2 - ry1) * 0.62)))
            font = load_poster_font(font_size)
            lines = wrap_text_to_width(draw, zh, font, max(120, rx2 - rx1 - 16))
            line_h = font_size + 8
            box_h = max(ry2 - ry1, line_h * len(lines) + 16)
            ry2 = min(target_size[1] - 8, ry1 + box_h)
            draw.rounded_rectangle([rx1, ry1, rx2, ry2], radius=14, fill=(255, 248, 232, 218), outline=(255, 255, 255, 180), width=2)
            ty = ry1 + 8
            for line in lines:
                draw.text((rx1 + 10, ty), line, font=font, fill=(68, 48, 36, 255))
                ty += line_h
        canvas = Image.alpha_composite(canvas.convert("RGBA"), overlay).convert("RGB")
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        canvas.save(output_path, format="JPEG", quality=95, optimize=True)
    return {"blocks": blocks, "translated_text": translated_text, "output_path": output_path}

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

def _read_copy_text_from_outputs(task):
    outputs = get_output_paths_for_task(task)
    for key, path in outputs.items():
        if "文案" not in str(key):
            continue
        try:
            with open(physical_path(path), "r", encoding="utf-8") as f:
                text = f.read().strip()
            if text:
                return to_simplified_cn(text)
        except Exception:
            continue
    return ""

def get_or_create_task_copy_text(task_id, regenerate=False):
    init_db()
    with db_connect() as conn:
        row = conn.execute("SELECT * FROM tasks WHERE id=?", (int(task_id),)).fetchone()
    if not row:
        return {"ok": False, "error": "任务不存在"}
    task = dict(row)
    if not regenerate and str(task.get("copy_text") or "").strip():
        return {"ok": True, "text": to_simplified_cn(task.get("copy_text")), "cached": True}
    product = task_display_product_name(task)
    source_text = _read_copy_text_from_outputs(task) or str(task.get("source_url") or task.get("source") or "")
    previous = task.get("copy_template_index")
    text = ai_generate_copy_text(task, product, source_text=source_text)
    if text:
        text = limit_copy_text_tags(text)
        index = int(time.time_ns() % 100000)
    else:
        text, index = generate_copy_text(task, product=product, source_text=source_text, previous_index=previous)
        text = limit_copy_text_tags(text)
    with db_connect() as conn:
        conn.execute(
            "UPDATE tasks SET copy_text=?, copy_text_updated_at=?, copy_template_index=? WHERE id=?",
            (text, now_str(), int(index), int(task_id)),
        )
        conn.commit()
    return {"ok": True, "text": text, "cached": False}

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
    used_arcs = set()
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for task in tasks:
            product = task.get("product_name_detected") or task.get("product_name_input") or f"任务{task['id']}"
            folder = safe_filename(f"{task['id']}_{product}", f"任务{task['id']}")
            for k, p in get_output_paths_for_task(task).items():
                if not include_key(k): continue
                real_p = physical_path(p)
                if not os.path.isfile(real_p):
                    continue
                arc_base = safe_filename(k, "文件") + "_" + os.path.basename(real_p)
                arc = os.path.join(folder, arc_base)
                if arc in used_arcs:
                    stem, ext = os.path.splitext(arc_base)
                    for i in range(2, 1000):
                        candidate = os.path.join(folder, f"{stem}_{i}{ext}")
                        if candidate not in used_arcs:
                            arc = candidate
                            break
                used_arcs.add(arc)
                z.write(real_p, arcname=arc)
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
    items = [("home", "提交任务", "/"), ("images", "图片", "/images"), ("videos", "视频", "/videos"), ("history", "历史", "/history")]
    return '<div class="tabs">' + ''.join(
        f'<a class="tab {"active" if active==key else ""}" href="{url}">{label}</a>' for key,label,url in items
    ) + '</div>'

def html_layout(body, active="home", page_class=""):
    auto_refresh = ''
    active_home = 'active' if active == 'home' else ''
    active_queue = 'active' if active == 'queue' else ''
    active_history = 'active' if active == 'history' else ''
    active_trash = 'active' if active == 'trash' else ''
    active_images = 'active' if active == 'images' else ''
    active_videos = 'active' if active == 'videos' else ''
    return f"""
<!doctype html>
<html lang="zh-CN"><head>
<meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">{auto_refresh}
<meta name="apple-mobile-web-app-capable" content="yes"><meta name="apple-mobile-web-app-title" content="素材处理">
<link rel="manifest" href="/manifest.json">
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
.sale-badge{{padding:5px 9px;border-radius:999px;display:inline-block;font-size:12px;font-weight:900;background:#e0f2fe;color:#075985}}
.sale-badge.pre_sale{{background:#fef3c7;color:#92400e}}
.sale-alert{{padding:5px 8px;border-radius:999px;background:#fee2e2;color:#991b1b;font-size:12px;font-weight:900}}
.sale-fields{{border:1px solid #e5e7eb;border-radius:14px;padding:9px 10px;margin:10px 0;background:rgba(255,255,255,.74)}}
.sale-fields .tag-picker{{margin:4px 0}}
.release-date-row{{display:none}}
.sale-fields:has(input[value="pre_sale"]:checked) .release-date-row{{display:block}}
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
.tag-picker,.history-tag-row{{display:flex;gap:6px;flex-wrap:wrap;align-items:center;margin:7px 0}}
.tag-picker label,.history-tag-row a{{display:inline-flex;align-items:center;gap:3px;border:1px solid #e5e7eb;border-radius:999px;background:#fff;padding:4px 7px;margin:0;font-size:12px;font-weight:900;white-space:nowrap;text-decoration:none;color:#111}}
.tag-picker.compact label{{font-size:11px;padding:3px 6px}}
.tag-picker input{{width:auto;margin:0;padding:0}}
.history-tag-row{{flex-wrap:nowrap;overflow-x:auto;padding-bottom:2px}}
.history-tag-row a.active{{background:#111;color:#fff;border-color:#111}}
.task-tags{{font-size:12px;font-weight:900;color:#b45309;margin:0 0 3px;line-height:1.25}}
.task-tags span{{display:inline-block;margin-right:5px}}
.edit-name-btn{{background:#f3f4f6!important;color:#111!important;border:1px solid #e5e7eb!important;border-radius:999px!important;padding:0!important;font-size:17px!important;line-height:22px!important;width:26px!important;height:24px!important;margin:0!important;align-self:end!important;justify-self:end!important;flex:0 0 auto!important}}
.top-actions{{display:flex;align-items:center;gap:10px}}
.notify-button{{position:relative;background:#fff!important;color:#111!important;border:1px solid #e5e7eb!important;border-radius:999px!important;width:34px!important;height:34px!important;padding:0!important;margin:0!important;font-size:17px!important;font-weight:900;cursor:pointer;line-height:34px!important;text-align:center;box-shadow:0 1px 6px rgba(0,0,0,.05)}}
.notify-count{{display:none;position:absolute;right:-5px;top:-6px;background:#dc2626;color:#fff;border-radius:999px;min-width:17px;height:17px;line-height:17px;text-align:center;font-size:11px}}
.notify-count.show{{display:inline-block}}
.rename-actions{{display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:8px}}
.history-summary{{display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;margin-top:6px}}
.date-dir-card{{display:block;text-decoration:none;color:#111}}
.date-dir-card h2{{margin-bottom:4px}}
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
.audio-text-grid{{display:grid;grid-template-columns:1fr 1fr;gap:14px}}
.audio-text-grid h3{{font-size:15px;margin:0 0 8px}}
.audio-copy-box{{min-height:260px;max-height:60vh;overflow:auto}}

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
  .audio-text-grid{{grid-template-columns:1fr}}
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
.task-title{{margin-bottom:4px!important;display:block!important;height:auto!important;min-height:0!important;max-height:calc(2 * 1.35em)!important;overflow:hidden!important;line-height:1.35!important;}}
.task-title-text{{min-width:0!important;display:-webkit-box!important;-webkit-line-clamp:2!important;-webkit-box-orient:vertical!important;overflow:hidden!important;text-overflow:ellipsis!important;line-height:1.35!important;max-height:calc(2 * 1.35em)!important;word-break:break-word!important;overflow-wrap:anywhere!important;}}
.task-title-name{{min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;}}
.task-title-index{{flex:0 0 auto;white-space:nowrap;}}
.task-meta{{display:flex!important;align-items:center!important;flex-wrap:wrap!important;gap:4px 6px!important;font-size:12px!important;line-height:1.35!important;color:#666!important;margin:2px 0 0!important;}}
.task-meta .status{{margin-right:0!important;}}
.task-error{{display:flex!important;gap:6px!important;align-items:center!important;margin-top:5px!important;font-size:12px!important;color:#b91c1c!important;word-break:break-word!important;}}
.task-error span{{flex:1;min-width:0;}}
.task-error button{{width:auto!important;min-width:72px!important;padding:5px 7px!important;font-size:12px!important;}}
.task-cat{{white-space:nowrap!important;color:#666!important;}}
.task-date{{white-space:nowrap!important;color:#666!important;}}
.task-quality{{color:#475569!important;}}
.card-actions{{margin-top:6px!important;}}
.more-mini summary{{padding-top:5px!important;}}
.task-list.list-view .thumb-wrap{{width:88px!important;min-width:88px!important;}}
.task-list.list-view .thumb{{width:88px!important;height:88px!important;}}
.task-list.list-view .task-card{{padding:10px 0!important;}}
.task-list.grid-view .task-card{{padding:8px!important;}}
.task-list.grid-view .thumb-wrap{{margin-bottom:6px!important;}}
.task-list.grid-view .thumb{{height:124px!important;}}
.task-list.grid-view .task-title{{height:auto!important;min-height:0!important;max-height:calc(2 * 1.35em)!important;font-size:13px!important;line-height:1.35!important;}}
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
function showToast(message){{
  let t=document.getElementById('copy_toast');
  if(!t){{
    t=document.createElement('div');
    t.id='copy_toast';
    t.style.cssText='position:fixed;left:50%;bottom:92px;transform:translateX(-50%);background:#111;color:#fff;padding:10px 14px;border-radius:999px;z-index:3000;font-size:14px;font-weight:900;display:none;';
    document.body.appendChild(t);
  }}
  t.textContent=message;
  t.style.display='block';
  setTimeout(()=>{{t.style.display='none';}},1600);
}}
async function writeClipboardText(text){{
  let clipboardError=null;
  if(navigator.clipboard && window.isSecureContext){{
    try{{
      await navigator.clipboard.writeText(text);
      return;
    }}catch(e){{ clipboardError=e; }}
  }}
  const ta=document.createElement('textarea');
  ta.value=text;
  ta.setAttribute('readonly','');
  ta.style.cssText='position:fixed;top:0;left:0;width:1px;height:1px;opacity:0;z-index:-1;';
  document.body.appendChild(ta);
  ta.focus();
  ta.select();
  try{{ ta.setSelectionRange(0, ta.value.length); }}catch(e){{}}
  const ok=document.execCommand('copy');
  document.body.removeChild(ta);
  if(!ok) throw (clipboardError || new Error('copy-failed'));
}}
async function copyPreparedText(text){{
  try{{
    await writeClipboardText(text || '');
    showToast('文案已复制');
    return true;
  }}catch(e){{
    alert('复制失败，请长按手动复制。');
    return false;
  }}
}}
function copyTextFromButton(btn){{
  const text = btn ? (btn.dataset.copyText || '') : '';
  copyPreparedText(text);
}}
async function copyTaskText(id, regenerate){{
  try{{
    const res=await fetch('/api/task_copy_text/'+encodeURIComponent(id)+(regenerate?'?regenerate=1':''));
    const data=await res.json();
    if(!data.ok){{alert(data.error||'生成文案失败');return;}}
    await copyPreparedText(data.text||'');
  }}catch(e){{alert('复制失败，请长按手动复制。');}}
}}
async function editTaskName(id,currentName){{
  const next=prompt('修改商品名', currentName || '');
  if(next===null) return;
  const name=String(next || '').trim();
  if(!name){{alert('商品名不能为空');return;}}
  try{{
    const res=await fetch('/api/rename_task',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{ids:[id], product_name:name}})}});
    const data=await res.json();
    if(!data.ok){{alert(data.error || '修改失败');return;}}
    alert(data.message || '已修改');
    location.reload();
  }}catch(e){{alert('修改失败：'+e);}}
}}
async function renameSelectedTasks(){{
  const ids=checkedTaskIds();
  if(!ids.length){{alert('请先勾选要修改商品名的任务');return;}}
  const name=prompt('批量修改商品名');
  if(name===null) return;
  const product=String(name || '').trim();
  if(!product){{alert('商品名不能为空');return;}}
  try{{
    const res=await fetch('/api/rename_task',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{ids:ids, product_name:product}})}});
    const data=await res.json();
    if(!data.ok){{alert(data.error || '批量修改失败');return;}}
    clearSelectedHistory();
    alert(data.message || '已修改');
    location.reload();
  }}catch(e){{alert('批量修改失败：'+e);}}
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
function syncSaleFields(form){{
  if(!form) return;
  const checked = form.querySelector('input[name="sale_status"]:checked');
  const row = form.querySelector('.release-date-row');
  const dateInput = form.querySelector('input[name="release_date"]');
  const isPreSale = checked && checked.value === 'pre_sale';
  if(row) row.style.display = isPreSale ? 'block' : 'none';
  if(dateInput) dateInput.required = !!isPreSale;
}}
function validateSaleFields(form){{
  const checked = form ? form.querySelector('input[name="sale_status"]:checked') : null;
  const dateInput = form ? form.querySelector('input[name="release_date"]') : null;
  if(checked && checked.value === 'pre_sale' && (!dateInput || !dateInput.value)){{
    alert('待发售必须填写预计发售日期');
    if(dateInput) dateInput.focus();
    return false;
  }}
  return true;
}}
async function editSaleStatus(id,currentStatus,currentDate){{
  const statusInput = prompt('发售状态：输入 1=已发售，2=待发售', currentStatus === 'pre_sale' ? '2' : '1');
  if(statusInput === null) return;
  const status = String(statusInput).trim() === '2' || String(statusInput).trim() === '待发售' ? 'pre_sale' : 'released';
  let releaseDate = currentDate || '';
  if(status === 'pre_sale'){{
    releaseDate = prompt('预计发售日期（YYYY-MM-DD）', releaseDate || '');
    if(releaseDate === null) return;
    releaseDate = String(releaseDate || '').trim();
    if(!releaseDate){{alert('待发售必须填写预计发售日期');return;}}
  }}else{{
    const keepDate = prompt('预计发售日期可空（YYYY-MM-DD）', releaseDate || '');
    if(keepDate === null) return;
    releaseDate = String(keepDate || '').trim();
  }}
  const scopeBatch = confirm('默认建议修改整组。点“确定”修改整组，点“取消”只改此条。');
  try{{
    const res=await fetch('/api/update_sale_status',{{method:'POST',headers:{{'Content-Type':'application/json'}},body:JSON.stringify({{id:id,sale_status:status,release_date:releaseDate,scope:scopeBatch?'batch':'single'}})}});
    const data=await res.json();
    if(!data.ok){{alert(data.error || '修改失败');return;}}
    alert(data.message || '已修改');
    location.reload();
  }}catch(e){{alert('修改失败：'+e);}}
}}
document.addEventListener('input', function(e){{if(e.target && e.target.classList && e.target.classList.contains('task-check')) updateSelectedCount();}});
document.addEventListener('change', function(e){{if(e.target && e.target.classList && e.target.classList.contains('task-check')) updateSelectedCount();}});
document.addEventListener('click', function(e){{if(e.target && e.target.classList && e.target.classList.contains('task-check')) setTimeout(updateSelectedCount, 0);}});
document.addEventListener('DOMContentLoaded', function(){{
  restoreSelectedBoxes();
  updateSelectedCount();
  setTimeout(function(){{restoreSelectedBoxes(); updateSelectedCount();}}, 300);
  const uploadCategory = document.querySelector('#easy_upload_form input[name="category"]:checked') || document.querySelector('#easy_upload_form select[name="category"]');
  if(uploadCategory) syncUploadFileInput(uploadCategory, false);
  if('serviceWorker' in navigator){{try{{navigator.serviceWorker.register('/sw.js');}}catch(e){{}}}}
  pollNotifications();
  setInterval(pollNotifications, 12000);
}});

async function pollNotifications(){{
  try{{
    const res=await fetch('/api/notifications');
    const data=await res.json();
    const badge=document.getElementById('notify_count');
    if(badge){{
      badge.textContent=String(data.unread || 0);
      badge.classList.toggle('show', Number(data.unread || 0)>0);
    }}
    try{{
      if(navigator.setAppBadge){{
        if(Number(data.unread || 0)>0) await navigator.setAppBadge(Number(data.unread || 0));
        else if(navigator.clearAppBadge) await navigator.clearAppBadge();
        else await navigator.setAppBadge(0);
      }}
    }}catch(e){{}}
    if(data.unread && Array.isArray(data.items) && data.items.length){{
      const latest=data.items[0];
      if(window.Notification && Notification.permission==='granted' && !localStorage.getItem('notify_seen_'+latest.id)){{
        localStorage.setItem('notify_seen_'+latest.id,'1');
        new Notification('素材处理通知', {{body: latest.message || ''}});
      }}
    }}
  }}catch(e){{}}
}}
async function openNotifications(){{
  try{{
    if(window.Notification && Notification.permission==='default'){{try{{await Notification.requestPermission();}}catch(e){{}}}}
    const res=await fetch('/api/notifications');
    const data=await res.json();
    const text=(data.items || []).slice(0,8).map(x => (x.message || '')).join('\\n\\n') || '暂无通知';
    alert(text);
    await fetch('/api/notifications/read', {{method:'POST'}});
    try{{ if(navigator.clearAppBadge) await navigator.clearAppBadge(); else if(navigator.setAppBadge) await navigator.setAppBadge(0); }}catch(e){{}}
    pollNotifications();
  }}catch(e){{alert('读取通知失败：'+e);}}
}}

function confirmLogout(){{
  return confirm('是否退出登录？');
}}

function validateEasyText(form, msg){{
  const ta = form.querySelector('textarea[name="links"]');
  if(!ta || !ta.value.trim()){{
    alert('请粘贴链接');
    if(ta) ta.focus();
    return false;
  }}
  if(!validateSaleFields(form)) return false;
  return lockEasySubmit(form);
}}
function validateEasyUpload(form){{
  const cat = form.querySelector('input[name="category"]:checked') || form.querySelector('select[name="category"]');
  const files = form.querySelector('input[type="file"]');
  if(!cat || !cat.value){{ alert('请选择任务类型'); if(cat) cat.focus(); return false; }}
  if(!files || !files.files || files.files.length === 0){{ alert('请选择文件'); return false; }}
  if(!validateSaleFields(form)) return false;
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
</head><body class="page-{h(page_class or active)}"><div class="container"><div class="topbar"><h1>图片视频自动处理</h1><div class="top-actions"><button type="button" class="notify-button" onclick="openNotifications()" aria-label="通知">🔔<span id="notify_count" class="notify-count">0</span></button><a class="logout-link" href="/logout" onclick="return confirmLogout()">退出登录</a></div></div>{nav(active)}{body}<div class="bottom-nav">
  <a class="{active_home}" href="/">🏠<br>首页</a>
  <a class="{active_images}" href="/images">🖼️<br>图片</a>
  <a class="{active_videos}" href="/videos">🎞️<br>视频</a>
  <a class="{active_history}" href="/history">🕘<br>历史</a>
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

def sale_status_label(task):
    return "待发售" if task_sale_status(task) == "pre_sale" else "已发售"

def sale_notice(task):
    if task_sale_status(task) != "pre_sale":
        return ""
    release_date = str(task.get("release_date") or "").strip()
    today = datetime.now().strftime("%Y-%m-%d")
    if release_date == today:
        return "今日发售"
    if release_date and release_date < today:
        return "已过预计日"
    return ""

def render_sale_meta(task):
    release_date = str(task.get("release_date") or "").strip()
    notice = sale_notice(task)
    parts = [f'<span class="sale-badge {task_sale_status(task)}">{sale_status_label(task)}</span>']
    if release_date:
        parts.append(f'<span class="task-date">预计发售 {h(release_date)}</span>')
    if notice:
        parts.append(f'<span class="sale-alert">{h(notice)}</span>')
    return "".join(parts)

def render_quality_meta(task):
    original = str(task.get("original_resolution") or "").strip()
    final = str(task.get("final_resolution") or "").strip()
    quality = str(task.get("quality_status") or "").strip()
    if not any([original, final, quality]):
        return ""
    degraded = "已降级" if quality == "degraded" else "未降级"
    parts = []
    if original:
        parts.append(f"原清晰度 {h(original)}")
    if final:
        parts.append(f"处理后 {h(final)}")
    parts.append(degraded)
    return '<span class="task-quality">' + "｜".join(parts) + "</span>"

def render_task_item(task, checkbox=True):
    outputs = get_output_paths_for_task(task)
    thumb = task.get("thumbnail_path") or ""
    has_outputs = bool(outputs)
    status_val = str(task.get("status") or "")
    state_val = task_state(task)
    complete_like = state_val in {"done", "done_degraded"} or status_val in {"已完成", "已降级完成"}
    need_rerun = (state_val == "failed" or status_val == "失败") or (complete_like and not has_outputs)
    if thumb and path_exists(thumb):
        thumb_html = f'<img class="thumb" src="/thumbnail/{task["id"]}" loading="lazy">'
    else:
        thumb_html = '<div class="thumb thumb-empty">无图</div>'

    product = task_display_product_name(task)
    tags_html = render_task_tags(task)
    edit_btn = ""
    if complete_like:
        edit_btn = f"<button type=\"button\" class=\"edit-name-btn\" onclick='editTaskName({task['id']},{json.dumps(product, ensure_ascii=False)})'>✏️</button>"
    product_html = f'<span class="task-title-text">{h(product)}{edit_btn}</span>'
    media_kind = task.get("media_kind") or ""
    cb = f'<span class="task-select"><input class="task-check" type="checkbox" name="task_ids" value="{task["id"]}" data-media-kind="{h(media_kind)}" onchange="updateSelectedCount()" onclick="setTimeout(updateSelectedCount,0)"></span>' if checkbox else ""

    preview_path = preferred_preview_path(outputs)
    preview_btn = f'<a class="btn btn3" href="/preview?path={h(preview_path)}&task_id={task["id"]}">预览</a>' if preview_path else ''
    original_url = task_original_url(task)
    source_btn = f'<a class="btn btn4" href="{h(original_url)}" target="_blank" rel="noopener">查看原链接</a>' if original_url else ''
    save_btn = f'<button type="button" onclick="saveOneTask({task["id"]})">保存</button>' if has_outputs else ''
    copy_btn = ""
    if complete_like:
        copy_btn = f'<button type="button" class="btn2" onclick="copyTaskText({task["id"]}, false)">复制文案</button>'
    regen_copy_btn = f'<button type="button" class="btn4" onclick="copyTaskText({task["id"]}, true)">重新生成文案</button>' if complete_like else ''
    audio_btn = f'<a class="btn btn3" href="/audio_text/{task["id"]}">音频文字</a>' if complete_like and str(media_kind) == "视频" else ''
    rerun_btn = f'<button type="button" class="btn4" onclick="rerunOne({task["id"]})">重跑</button>' if need_rerun else ''
    sale_btn = f"<button type=\"button\" class=\"btn2\" onclick='editSaleStatus({task['id']},{json.dumps(task_sale_status(task), ensure_ascii=False)},{json.dumps(str(task.get('release_date') or ''), ensure_ascii=False)})'>编辑发售状态</button>"
    action_html = preview_btn + source_btn + save_btn + copy_btn + regen_copy_btn + audio_btn + rerun_btn + sale_btn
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
    error_text = task_error_short(task.get("error_short") or task.get("error") or "")
    error_html = ""
    if state_val == "failed" and error_text:
        error_html = f'<div class="task-error"><span>{h(error_text)}</span><button type="button" class="btn4" data-copy-text="{h(error_text)}" onclick="copyTextFromButton(this)">复制错误</button></div>'
    status_label = '需要重跑' if need_rerun else h(task_state_label(task))
    status_class = 'status need-rerun' if need_rerun else 'status'
    return f"""
    <div class="task-card">
      <div class="thumb-wrap">{cb}{thumb_html}</div>
      <div class="task-main">
        {tags_html}
        <div class="task-title">{product_html}</div>
        <div class="task-meta"><span class="{status_class}">{status_label}</span>{render_sale_meta(task)}{render_quality_meta(task)}<span class="task-cat">{h(task.get('category'))}</span><span class="task-date">{h(date_short)}</span></div>
        {error_html}
        <div class="{action_class}">{action_html}</div>
        <details class="more-mini"><summary>更多版本</summary><div class="more-links">{more_links or '<span class="small">暂无输出文件</span>'}</div></details>
      </div>
    </div>
    """


def _unique_target_path(path):
    if not os.path.exists(path):
        return path
    root, ext = os.path.splitext(path)
    for i in range(1, 1000):
        candidate = f"{root}_{i}{ext}"
        if not os.path.exists(candidate):
            return candidate
    return f"{root}_{uuid.uuid4().hex[:6]}{ext}"

def _product_for_rename(task, requested_name):
    old_display = task_display_product_name(task)
    suffix = re.search(r"(\d{2}_\d{2})$", old_display.strip())
    new_name = str(requested_name or "").strip()
    if suffix and not re.search(r"\d{2}_\d{2}$", new_name):
        return f"{new_name}{suffix.group(1)}"
    return new_name

def _rename_one_file_path(path, old_names, new_name):
    actual = physical_path(path)
    if not actual or not os.path.isfile(actual):
        return path, None
    dirname = os.path.dirname(actual)
    basename = os.path.basename(actual)
    new_token = safe_filename(new_name, "商品")
    old_tokens = [safe_filename(x, "") for x in old_names if str(x or "").strip()]
    old_tokens = [x for x in old_tokens if x]
    new_basename = ""
    for token in old_tokens:
        if token and token in basename:
            new_basename = basename.replace(token, new_token, 1)
            break
    if not new_basename or new_basename == basename:
        return path, None
    target = _unique_target_path(os.path.join(dirname, new_basename))
    shutil.move(actual, target)
    return target, {"old": actual, "new": target}

def _update_history_excel_for_rename(task, new_name, path_map):
    log_excel_disabled()
    return
    if not os.path.exists(HISTORY_EXCEL):
        return
    seq = str(task.get("history_seq") or "").strip()
    hist_task_id = str(task.get("history_task_id") or "").strip()
    marker = f"DB任务ID:{task.get('id')}"
    wb = load_workbook(HISTORY_EXCEL)
    try:
        ws = wb[HISTORY_SHEET_NAME] if HISTORY_SHEET_NAME in wb.sheetnames else wb.active
        hm = get_header_map(ws)
        target_row = None
        for r in range(2, ws.max_row + 1):
            row_seq = str(ws.cell(r, hm.get("seq", 0)).value or "") if hm.get("seq") else ""
            row_tid = str(ws.cell(r, hm.get("task_id", 0)).value or "") if hm.get("task_id") else ""
            row_note = str(ws.cell(r, hm.get("备注", 0)).value or "") if hm.get("备注") else ""
            if (seq and row_seq == seq) or (hist_task_id and row_tid == hist_task_id) or marker in row_note:
                target_row = r
                break
        if not target_row:
            return
        for col_name in ["商品名", "识别商品名"]:
            if col_name in hm:
                ws.cell(target_row, hm[col_name], value=new_name)
        for col_name, col_index in hm.items():
            value = str(ws.cell(target_row, col_index).value or "")
            if value in path_map:
                ws.cell(target_row, col_index, value=path_map[value])
        wb.save(HISTORY_EXCEL)
    finally:
        wb.close()

def rename_completed_task(task_id, requested_name):
    init_db()
    with db_connect() as conn:
        row = conn.execute("SELECT * FROM tasks WHERE id=?", (int(task_id),)).fetchone()
    if not row:
        return {"ok": False, "error": "任务不存在"}
    task = dict(row)
    if str(task.get("status") or "") != "已完成":
        return {"ok": False, "error": "只支持修改已完成任务"}
    new_name = _product_for_rename(task, requested_name)
    if not new_name:
        return {"ok": False, "error": "商品名不能为空"}
    old_names = [
        task_display_product_name(task),
        task.get("product_name_detected") or "",
        task.get("product_name_input") or "",
    ]
    path_map = {}
    renamed = []
    errors = []
    new_output = {}
    try:
        new_source = task.get("source") or ""
        for field, value in _task_file_candidates(task):
            try:
                if str(value) in path_map:
                    new_path, info = path_map[str(value)], None
                else:
                    new_path, info = _rename_one_file_path(value, old_names, new_name)
                if info:
                    renamed.append(info)
                    path_map[str(value)] = new_path
                if field == "source":
                    new_source = new_path
                elif field.startswith("output_json:"):
                    key = field.split(":", 1)[1]
                    new_output[key] = new_path
                elif field == "thumbnail_path":
                    path_map[str(value)] = new_path
            except Exception as exc:
                errors.append(f"{field}: {exc}")
        current_outputs = get_output_paths_for_task(task)
        for key, value in current_outputs.items():
            new_output.setdefault(key, path_map.get(str(value), value))
        new_thumb = path_map.get(str(task.get("thumbnail_path") or ""), task.get("thumbnail_path") or "")
        update_task(
            task["id"],
            product_name_input=new_name,
            product_name_detected=new_name,
            source=new_source,
            output_json=json.dumps(new_output, ensure_ascii=False),
            thumbnail_path=new_thumb,
        )
        _update_history_excel_for_rename(task, new_name, path_map)
    except Exception as exc:
        errors.append(str(exc))
    return {"ok": not errors, "task_id": int(task_id), "product_name": new_name, "renamed": renamed, "errors": errors}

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
    content_bytes = content.encode("utf-8")
    return PlainTextResponse(
        content,
        media_type="text/plain; charset=utf-8",
        headers={
            "Content-Length": str(len(content_bytes)),
            "Accept-Ranges": "bytes",
            "Cache-Control": "no-store",
            "X-Content-Type-Options": "nosniff",
        },
    )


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

@app.get("/manifest.json")
def manifest_json():
    return JSONResponse({
        "name": "图片视频自动处理",
        "short_name": "素材处理",
        "start_url": "/",
        "scope": "/",
        "display": "standalone",
        "background_color": "#f7f7f7",
        "theme_color": "#111111",
        "icons": [],
    })

@app.get("/sw.js")
def service_worker():
    js = """
self.addEventListener('install', event => self.skipWaiting());
self.addEventListener('activate', event => event.waitUntil(self.clients.claim()));
"""
    return Response(content=js.strip(), media_type="application/javascript")

@app.on_event("startup")
def startup():
    init_db()
    recover_incomplete_tasks()
    worker_loop()

@app.get("/", response_class=HTMLResponse)
def home(message: str = ""):
    counts = task_counts()
    recent = query_tasks(limit=4)
    recent_html = "".join(render_task_item(t, checkbox=False) for t in recent) or '<p class="small">暂无任务。</p>'
    message_html = f'<div class="card"><div class="ok">{h(message)}</div><p class="small">后台会继续处理图片/视频/IG/Rakuten/音频文字等任务。</p></div>' if message else ""
    body = f"""
{message_html}
<div class="card home-status-card">
  <div class="easy-status">
    <span>等待中 {counts['等待中']}</span>
    <span>处理中 {counts['处理中']}</span>
    <span>已完成 {counts['已完成']}</span>
    <span>失败 {counts['失败']}</span>
    <span>降级 {counts['已降级完成']}</span>
  </div>
  <p class="small"><b>{h(_last_run.get('status'))}</b> {h(_last_run.get('time'))}　{h(_last_run.get('message') or '')}</p>
</div>

<div class="easy-grid home-easy-grid">
  <div class="easy-card image">
    <h2>📷 商品图片</h2>
    <p>乐天、Yahoo、PLAZA、Lemon8、Instagram图片帖、图片直链。</p>
    <div class="easy-tip">可以直接粘贴整段分享文案；Instagram 多图链接会尽量自动识别真实张数，并一次处理全部图片。</div>
    <p class="small">提交时可选择已发售 / 待发售。</p>
    <a class="btn easy-big-btn" href="/easy/image">开始处理图片</a>
  </div>
  <div class="easy-card video">
    <h2>🎬 线上视频</h2>
    <p>Instagram Reel、TikTok、YouTube 等视频链接。</p>
    <div class="easy-tip">粘贴一个或多个视频链接，一行一个即可。</div>
    <p class="small">提交时可选择已发售 / 待发售。</p>
    <a class="btn easy-big-btn" href="/easy/video">开始处理视频</a>
  </div>
  <div class="easy-card upload">
    <h2>📁 上传文件</h2>
    <p>上传手机里的自拍图或自拍视频，可一次选择多个文件。</p>
    <div class="easy-tip">上传前只需要选择：自拍图 / 自拍视频。</div>
    <p class="small">提交时可选择已发售 / 待发售。</p>
    <a class="btn easy-big-btn" href="/easy/upload">上传文件</a>
  </div>
  <div class="easy-card image">
    <h2>🈶 图片文字翻译海报</h2>
    <p>上传含日文/英文的图片，自动生成中文小红书竖版图。</p>
    <div class="easy-tip">默认输出 1080×1440，复杂背景会用半透明标签承载中文。</div>
    <a class="btn easy-big-btn" href="/easy/poster">生成中文海报</a>
  </div>
</div>

<div class="easy-card camp" style="margin-top:14px;">
  <h2>🏕️ 露营视频</h2>
  <p>适合线上链接下载的露营/户外视频。按“露营视频”分类处理。</p>
  <p class="small">提交时可选择已发售 / 待发售。</p>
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
    <label>标签，可多选</label>
    {render_tag_picker(compact=True)}
    {render_sale_fields()}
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
    <label>标签，可多选</label>
    {render_tag_picker(compact=True)}
    {render_sale_fields()}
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
    <label>标签，可多选</label>
    {render_tag_picker(compact=True)}
    {render_sale_fields()}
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
    <div class="tag-picker">
      <label><input type="radio" name="category" value="自拍图" checked onchange="syncUploadFileInput(this, true)"> <span>自拍图</span></label>
      <label><input type="radio" name="category" value="自拍视频" onchange="syncUploadFileInput(this, true)"> <span>自拍视频</span></label>
    </div>
    <label id="upload_file_label">请选择照片，可多选</label>
    <input type="file" name="files" accept="image/*" multiple>
    <p id="upload_type_hint" class="small" style="display:none;color:#9a3412;font-weight:800;"></p>
    <label>商品名，可不填</label>
    <input name="product_name" placeholder="同一批同一商品时可填写">
    <label>标签，可多选</label>
    {render_tag_picker(compact=True)}
    {render_sale_fields()}
    <button type="submit">上传并处理</button>
  </form>
  <a class="btn btn2" href="/">返回首页</a>
</div>
{alert_script}
"""
    return HTMLResponse(html_layout(body, "home"))


@app.get("/easy/poster", response_class=HTMLResponse)
def easy_poster(error: str = ""):
    alert_script = f"<script>alert({json.dumps(error, ensure_ascii=False)});</script>" if error else ""
    body = f"""
<div class="card easy-form-card image">
  <h2>🈶 图片文字翻译海报</h2>
  <p class="small">上传含日文/英文的图片，自动识别文字并生成中文小红书竖版图。默认尺寸 1080×1440。</p>
  <form action="/poster_translate_upload" method="post" enctype="multipart/form-data">
    <label>选择图片</label>
    <input type="file" name="file" accept="image/*" required>
    <label>商品名 / 备注，可不填</label>
    <input name="product_name" placeholder="例如：日文活动海报">
    <button type="submit">生成中文海报</button>
  </form>
  <a class="btn btn2" href="/">返回首页</a>
</div>
{alert_script}
"""
    return HTMLResponse(html_layout(body, "home"))


@app.get("/queue", response_class=HTMLResponse)
def queue(message: str = ""):
    counts = task_counts()
    active = query_tasks(only_active=True, limit=120)
    active_html = "".join(render_task_item(t, checkbox=False) for t in active) or '<p class="small">暂无等待/处理中/失败任务。</p>'
    body = f"""
{f'<div class="ok">{h(message)}</div>' if message else ''}
<div class="card">
  <div class="grid4">
    <div class="ok">等待中：{counts['等待中']}</div><div class="ok">处理中：{counts['处理中']}</div>
    <div class="ok">已完成：{counts['已完成']}</div><div class="warn">失败：{counts['失败']}</div>
    <div class="ok">降级完成：{counts['已降级完成']}</div>
  </div>
  <p><span class="status">{h(_last_run.get("status"))}</span> {h(_last_run.get("time"))}</p>
  <pre class="small">{h(_last_run.get("message") or "")}</pre>
  <a class="btn btn2" href="/run">启动/继续处理队列</a>
  <a class="btn btn4" href="/reset_processing">卡住时恢复队列</a>
  <a class="btn btn2" href="/queue">刷新</a>
  <a class="btn btn2" href="/regen_thumbnails">补生成缩略图</a>
</div>
<div class="card"><h2>处理中 / 等待中 / 失败</h2>{active_html}</div>
"""
    return HTMLResponse(html_layout(body, "queue"))

@app.get("/images", response_class=HTMLResponse)
def images_page(sale_status: str = "", page: int = 1):
    return render_media_page("图片", "图片", "images", sale_status=sale_status, page=page)

@app.get("/videos", response_class=HTMLResponse)
def videos_page(sale_status: str = "", page: int = 1):
    return render_media_page("视频", "视频", "videos", sale_status=sale_status, page=page)


def query_tasks_count(q="", status="", category="", media_kind="", today_only=False, selected_tags=None, sale_status="", history_date=""):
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
    if sale_status:
        where.append("COALESCE(sale_status,'released')=?")
        args.append(normalize_sale_status(sale_status))
    if history_date:
        where.append("COALESCE(NULLIF(history_group_date,''), substr(COALESCE(NULLIF(finished_at,''), created_at), 1, 10))=?")
        args.append(history_date)
    if today_only:
        where.append("created_at LIKE ?")
        args.append(datetime.now().strftime("%Y-%m-%d") + "%")
    _append_tag_filter(where, args, selected_tags)
    sql = "SELECT COUNT(*) c FROM tasks"
    if where:
        sql += " WHERE " + " AND ".join(where)
    with db_connect() as conn:
        row = conn.execute(sql, args).fetchone()
        return int(row["c"] if row else 0)

def query_tasks_page(q="", status="", category="", media_kind="", today_only=False, selected_tags=None, sale_status="", history_date="", limit=20, offset=0):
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
    if sale_status:
        where.append("COALESCE(sale_status,'released')=?")
        args.append(normalize_sale_status(sale_status))
    if history_date:
        where.append("COALESCE(NULLIF(history_group_date,''), substr(COALESCE(NULLIF(finished_at,''), created_at), 1, 10))=?")
        args.append(history_date)
    if today_only:
        where.append("created_at LIKE ?")
        args.append(datetime.now().strftime("%Y-%m-%d") + "%")
    _append_tag_filter(where, args, selected_tags)
    sql = f"SELECT {TASK_LIST_COLUMNS} FROM tasks"
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY COALESCE(NULLIF(history_group_date,''), substr(COALESCE(NULLIF(finished_at,''), created_at), 1, 10)) DESC, id DESC LIMIT ? OFFSET ?"
    args += [int(limit), int(offset)]
    with db_connect() as conn:
        return [dict(r) for r in conn.execute(sql, args).fetchall()]

def history_date_groups():
    init_db()
    sql = """
    SELECT
      COALESCE(NULLIF(history_group_date,''), substr(COALESCE(NULLIF(finished_at,''), created_at), 1, 10)) AS group_date,
      SUM(CASE WHEN media_kind='图片' THEN 1 ELSE 0 END) AS image_count,
      SUM(CASE WHEN media_kind='视频' THEN 1 ELSE 0 END) AS video_count,
      SUM(CASE WHEN COALESCE(sale_status,'released')='pre_sale' THEN 1 ELSE 0 END) AS pre_sale_count
    FROM tasks
    WHERE COALESCE(status,'')<>'已删除'
    GROUP BY group_date
    ORDER BY group_date DESC
    """
    with db_connect() as conn:
        return [dict(r) for r in conn.execute(sql).fetchall() if r["group_date"]]

def format_history_date_label(date_text):
    try:
        dt = datetime.strptime(str(date_text), "%Y-%m-%d")
        return f"{dt.year}年{dt.month}月{dt.day}日"
    except Exception:
        return str(date_text or "未分组")

def sale_filter_chip(base_url, current, label, value, page=1):
    params = []
    if value:
        params.append("sale_status=" + quote(value))
    if page and page != 1:
        params.append("page=" + quote(str(page)))
    href = base_url + (("?" + "&".join(params)) if params else "")
    active = normalize_sale_status(current) == value if value else not current
    return f'<a class="history-chip {"active" if active else ""}" href="{href}">{label}</a>'

def render_save_modal_html():
    return """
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

def render_selected_action_bar_html():
    return """
<div id="float_save_bar" class="float-save-bar">
  <div id="float_save_text" class="float-save-text">已选 0 个素材</div>
  <button type="button" onclick="openSaveModal()">保存到相册</button>
  <button type="button" class="btn4" onclick="renameSelectedTasks()">改名</button>
  <button type="button" class="delete-selected-btn" onclick="deleteSelectedTasks()">删除选中</button>
</div>
"""

def render_media_page(media_kind, title, active, sale_status="", page=1):
    page_size = 25
    sale_status = normalize_sale_status(sale_status) if sale_status else ""
    page = max(1, int(page or 1))
    total = query_tasks_count(media_kind=media_kind, sale_status=sale_status)
    total_pages = max(1, (total + page_size - 1) // page_size)
    page = min(page, total_pages)
    rows = query_tasks_page(media_kind=media_kind, sale_status=sale_status, limit=page_size, offset=(page - 1) * page_size)
    base_url = "/images" if media_kind == "图片" else "/videos"
    def page_url(target):
        arr = []
        if sale_status:
            arr.append("sale_status=" + quote(sale_status))
        if target:
            arr.append("page=" + quote(str(target)))
        return base_url + (("?" + "&".join(arr)) if arr else "")
    task_html = "".join(render_task_item(t, checkbox=True) for t in rows) or '<p class="small">暂无结果。</p>'
    prev_link = page_url(page - 1) if page > 1 else ""
    next_link = page_url(page + 1) if page < total_pages else ""
    page_html = '<div class="page-row">'
    page_html += f'<a href="{prev_link}">上一页</a>' if prev_link else '<span>上一页</span>'
    page_html += f'<span class="current">{page} / {total_pages}</span>'
    page_html += f'<a href="{next_link}">下一页</a>' if next_link else '<span>下一页</span>'
    page_html += '</div>'
    body = f"""
<div class="history-toolbar">
  <h2 style="margin-bottom:6px;">{h(title)}</h2>
  <div class="history-filter-row">
    {sale_filter_chip(base_url, sale_status, "全部", "")}
    {sale_filter_chip(base_url, sale_status, "已发售", "released")}
    {sale_filter_chip(base_url, sale_status, "待发售", "pre_sale")}
  </div>
  <div class="history-summary"><div class="small">共 {total} 条，每页 {page_size} 条。已选 <b id="selected_count">0</b> 个。</div><a class="btn btn2" href="{h(page_url(page))}">刷新</a></div>
  <div class="primary-actions">
    <button type="button" class="save-main" onclick="openSaveModal()">保存选中到相册</button>
  </div>
</div>
{render_selected_action_bar_html()}
<form id="zip_form" action="/zip_selected" method="post">
  <input type="hidden" id="zip_mode" name="mode" value="all">
  <div class="card">
    <div class="select-row">
      <button type="button" class="select-btn" onclick="togglePageSelect()">全选/取消本页</button>
      <span id="selected_hint" class="small">勾选后点“保存选中到相册”</span>
    </div>
    <div class="task-list list-view">{task_html}</div>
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
{render_save_modal_html()}
"""
    return HTMLResponse(html_layout(body, active))

@app.get("/history", response_class=HTMLResponse)
def history(q: str = "", status: str = "", category: str = "", media_kind: str = "", today: int = 0, tags: List[str] = Query(default=[]), view: str = "list", page: int = 1, message: str = "", date: str = "", sale_status: str = ""):
    selected_tags = normalize_tags(tags)
    if not any([q, status, category, media_kind, today, selected_tags, date, sale_status]):
        groups = history_date_groups()
        cards = []
        for g in groups:
            date_text = str(g.get("group_date") or "")
            cards.append(f"""
<a class="card date-dir-card" href="/history?date={quote(date_text)}">
  <h2>{h(format_history_date_label(date_text))}</h2>
  <p class="small">图片{int(g.get('image_count') or 0)} / 视频{int(g.get('video_count') or 0)} / 待发售{int(g.get('pre_sale_count') or 0)}</p>
</a>
""")
        body = f"""
{f'<div class="ok">{h(message)}</div>' if message else ''}
<div class="history-toolbar">
  <h2 style="margin-bottom:6px;">历史</h2>
  <div class="history-filter-row">
    <a class="history-chip" href="/images">图片页</a>
    <a class="history-chip" href="/videos">视频页</a>
    <a class="history-chip" href="/history?q=">搜索筛选</a>
  </div>
</div>
{''.join(cards) if cards else '<div class="card"><p class="small">暂无历史。</p></div>'}
"""
        return HTMLResponse(html_layout(body, "history"))
    page_size = 1000 if date else 20
    today_only = bool(int(today or 0))
    sale_status = normalize_sale_status(sale_status) if sale_status else ""
    view = view if view in ["list", "grid"] else "list"
    page = max(1, int(page or 1))
    total = query_tasks_count(q=q, status=status, category=category, media_kind=media_kind, today_only=today_only, selected_tags=selected_tags, sale_status=sale_status, history_date=date)
    total_pages = max(1, (total + page_size - 1) // page_size)
    if page > total_pages:
        page = total_pages
    offset = (page - 1) * page_size
    rows = query_tasks_page(q=q, status=status, category=category, media_kind=media_kind, today_only=today_only, selected_tags=selected_tags, sale_status=sale_status, history_date=date, limit=page_size, offset=offset)
    task_html = "".join(render_task_item(t, checkbox=True) for t in rows) or '<p class="small">暂无结果。</p>'

    def build_url(**kwargs):
        params = {"q": q, "status": status, "category": category, "media_kind": media_kind, "today": 1 if today_only else 0, "view": view, "page": page, "date": date, "sale_status": sale_status}
        scalar_kwargs = {k: v for k, v in kwargs.items() if k != "tags"}
        params.update(scalar_kwargs)
        arr = []
        for k, v in params.items():
            if v:
                arr.append(k + "=" + quote(str(v)))
        for tag in kwargs.get("tags", selected_tags):
            if tag:
                arr.append("tags=" + quote(str(tag)))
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
        elif key == "sale_status":
            active = (sale_status or "") == value
            target = "" if active else value
            href = build_url(sale_status=target, page=1)
        else:
            active = False
            href = build_url(page=1)
        return f'<a class="history-chip {"active" if active else ""}" href="{href}">{label}</a>'

    def tag_chip(tag):
        active = tag in selected_tags
        next_tags = [x for x in selected_tags if x != tag] if active else selected_tags + [tag]
        return f'<a class="{"active" if active else ""}" href="{build_url(tags=next_tags, page=1)}">{h(tag)}</a>'

    tag_filter_html = "".join(tag_chip(tag) for tag in TAG_OPTIONS)
    tag_hidden_html = "".join(f'<input type="hidden" name="tags" value="{h(tag)}">' for tag in selected_tags)

    prev_link = build_url(page=page-1) if page > 1 else ""
    next_link = build_url(page=page+1) if page < total_pages else ""
    page_html = '<div class="page-row">'
    page_html += f'<a href="{prev_link}">上一页</a>' if prev_link else '<span>上一页</span>'
    page_html += f'<span class="current">{page} / {total_pages}</span>'
    page_html += f'<a href="{next_link}">下一页</a>' if next_link else '<span>下一页</span>'
    page_html += '</div>'

    list_link = build_url(view="list", page=1)
    grid_link = build_url(view="grid", page=1)
    refresh_link = build_url(page=page)
    body = f"""
{f'<div class="ok">{h(message)}</div>' if message else ''}
<div class="history-toolbar">
  <h2 style="margin-bottom:6px;">{h(format_history_date_label(date)) if date else '历史'}</h2>
  <form method="get" action="/history">
    <div class="history-search">
      <input name="q" value="{h(q)}" placeholder="搜索商品名 / 编号 / 链接">
      <input type="hidden" name="media_kind" value="{h(media_kind)}">
      <input type="hidden" name="date" value="{h(date)}">
      <input type="hidden" name="sale_status" value="{h(sale_status)}">
      <input type="hidden" name="today" value="{1 if today_only else 0}">
      <input type="hidden" name="view" value="{h(view)}">
      {tag_hidden_html}
      <button type="submit">搜索</button>
    </div>
  </form>
  <div class="history-filter-row">
    {chip("当天", "today", "")}
    {chip("图片", "media_kind", "图片")}
    {chip("视频", "media_kind", "视频")}
    {chip("已发售", "sale_status", "released")}
    {chip("待发售", "sale_status", "pre_sale")}
    <a class="history-chip" href="/history">全部</a>
  </div>
  <div class="history-tag-row">{tag_filter_html}</div>
  <div class="history-summary">
    <div class="small">共 {total} 条，每页 {page_size} 条。已选 <b id="selected_count">0</b> 个。</div>
    <div class="view-switch">
      <a href="{refresh_link}">刷新</a>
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
  <button type="button" class="btn4" onclick="renameSelectedTasks()">改名</button>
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


@app.post("/poster_translate_upload")
def poster_translate_upload(file: UploadFile = File(...), product_name: str = Form("")):
    try:
        source_path = save_poster_upload(file)
        out_dir = os.path.join(POSTER_DIR, "output")
        os.makedirs(out_dir, exist_ok=True)
        base = safe_filename(product_name or os.path.splitext(os.path.basename(source_path))[0], "poster")
        poster_path = os.path.join(out_dir, f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}_{base}_中文海报.jpg")
        result = generate_translated_poster(source_path, poster_path, target_size=(1080, 1440))
        task_id = create_completed_poster_task(source_path, poster_path, product_name=product_name, translated_text=result.get("translated_text") or "")
        return RedirectResponse(f"/preview?path={quote(poster_path, safe='')}&task_id={task_id}", status_code=303)
    except Exception as exc:
        logging.exception("图片文字翻译海报生成失败")
        return RedirectResponse("/easy/poster?error=" + quote(f"生成失败：{exc}"), status_code=303)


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
def submit_links(category: str = Form(""), links: str = Form(""), product_name: str = Form(""), crf: str = Form(""), preset: str = Form(""), tags: List[str] = Form(default=[]), sale_status: str = Form("released"), release_date: str = Form("")):
    category = str(category or "").strip()
    target = "/easy/video" if category == "线上视频" else "/easy/camp" if category == "露营视频" else "/easy/image"
    try:
        sale_status, release_date = validate_sale_form(sale_status, release_date)
    except Exception as exc:
        return RedirectResponse(target + "?error=" + quote(str(exc)), status_code=303)
    if not category or category == "自动识别":
        return RedirectResponse("/easy/image?error=" + quote("请选择任务类型"), status_code=303)
    if not str(links or "").strip():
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
        item["url"] = clean_shared_url(original_url)
    batch_id = uuid.uuid4().hex[:10]
    for item in items:
        link = item["url"]
        title = product_name or item.get("title") or ""
        if category in ["线上图片"]:
            kind = item.get("media_kind") or "图片"
        elif category in ["线上视频", "露营视频"]:
            kind = item.get("media_kind") or "视频"
        else:
            kind = guess_kind_from_url_or_file(link)
        task_category = "线上视频" if category == "线上图片" and kind == "视频" else ("露营图片" if category == "露营视频" and kind == "图片" else category)
        create_task(task_category, kind, "url", link, product_name=title, crf=crf, preset=preset, note="网页分享文案/链接", batch_id=batch_id, source_url=item.get("source_url") or link, tags=tags, sale_status=sale_status, release_date=release_date)
    worker_loop()
    return RedirectResponse("/?message=" + quote("任务已加入后台处理，可离开页面"), status_code=303)

@app.post("/upload")
def upload_files(category: str = Form(""), product_name: str = Form(""), tags: List[str] = Form(default=[]), sale_status: str = Form("released"), release_date: str = Form(""), files: List[UploadFile] = File(default=[])):
    category = str(category or "").strip()
    try:
        sale_status, release_date = validate_sale_form(sale_status, release_date)
    except Exception as exc:
        return RedirectResponse("/easy/upload?error=" + quote(str(exc)), status_code=303)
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
        create_task(category, media_kind, "file", path, product_name=numbered_name, note="网页批量上传", batch_id=batch_id, tags=tags, sale_status=sale_status, release_date=release_date)
    worker_loop()
    return RedirectResponse("/?message=" + quote("任务已加入后台处理，可离开页面"), status_code=303)

@app.get("/run")
def run_queue():
    worker_loop()
    return RedirectResponse("/queue", status_code=303)

@app.get("/import_history")
def import_history():
    added, skipped = import_history_excel()
    global _last_run
    _last_run = {"status": "DB-only", "time": now_str(), "message": EXCEL_DISABLED_MESSAGE}
    return RedirectResponse("/history", status_code=303)


def audio_text_parallel(task):
    original = str(task.get("audio_text_original") or "").strip()
    zh = str(task.get("audio_text_zh") or "").strip()
    if not original and not zh:
        return ""
    return f"【原文】\n{original}\n\n【简体中文】\n{zh}".strip()


@app.get("/audio_text/{task_id}", response_class=HTMLResponse)
def audio_text_detail(task_id: int, message: str = ""):
    task = get_task_by_id(task_id)
    if not task:
        raise HTTPException(status_code=404, detail="任务不存在")
    original = str(task.get("audio_text_original") or "").strip()
    zh = str(task.get("audio_text_zh") or "").strip()
    status = str(task.get("audio_text_status") or "未生成").strip()
    lang = str(task.get("audio_text_lang") or "").strip()
    err = str(task.get("audio_text_error") or "").strip()
    updated = str(task.get("audio_text_updated_at") or "").strip()
    asr_backend = str(task.get("audio_asr_backend") or detect_asr_backend()).strip() or "unavailable"
    title = task_display_product_name(task)
    notice = f'<p class="ok">{h(message)}</p>' if message else ""
    err_html = f'<p class="warn">{h(err)}</p>' if err and status in {"error", "music_only", "no_speech"} else ""
    install_html = f'<p class="small">安装提示：<code>{h(ASR_INSTALL_HINT)}</code></p>' if asr_backend == "unavailable" else ""
    retranslate_disabled = "disabled" if not original else ""
    body = f"""
<div class="card">
  <h2>{h(title)}｜音频文字</h2>
  {notice}
  <p class="small">状态：{h(status)}｜语言：{h(lang or "未知")}｜ASR后端：{h(asr_backend)}｜更新时间：{h(updated or "-")}</p>
  {err_html}
  {install_html}
  <div class="audio-text-grid">
    <section>
      <h3>原文</h3>
      <pre class="copy-box audio-copy-box">{h(original or "暂无原文")}</pre>
      <button type="button" class="btn2" data-copy-text="{h(original)}" onclick="copyTextFromButton(this)">复制原文</button>
      <a class="btn btn3" href="/audio_text/{task_id}/download?kind=original">下载原文TXT</a>
    </section>
    <section>
      <h3>简体中文</h3>
      <pre class="copy-box audio-copy-box">{h(zh or "暂无中文翻译")}</pre>
      <button type="button" class="btn2" data-copy-text="{h(zh)}" onclick="copyTextFromButton(this)">复制中文</button>
      <a class="btn btn3" href="/audio_text/{task_id}/download?kind=zh">下载中文TXT</a>
    </section>
  </div>
  <div class="card-actions">
    <a class="btn btn3" href="/audio_text/{task_id}/download?kind=parallel">下载对照TXT</a>
    <form method="post" action="/audio_text/{task_id}/retranslate" style="display:inline">
      <button type="submit" class="btn4" {retranslate_disabled}>重新AI翻译</button>
    </form>
    <a class="btn btn2" href="/history">返回历史</a>
  </div>
</div>
"""
    return HTMLResponse(html_layout(body, "history"))


@app.get("/audio_text/{task_id}/download")
def audio_text_download(task_id: int, kind: str = "parallel"):
    task = get_task_by_id(task_id)
    if not task:
        raise HTTPException(status_code=404, detail="任务不存在")
    if kind == "original":
        content = str(task.get("audio_text_original") or "")
        suffix = "original"
    elif kind == "zh":
        content = str(task.get("audio_text_zh") or "")
        suffix = "zh"
    else:
        content = audio_text_parallel(task)
        suffix = "parallel"
    filename = safe_filename(f"task_{task_id}_audio_text_{suffix}", "audio_text") + ".txt"
    return Response(
        content,
        media_type="text/plain; charset=utf-8",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"},
    )


@app.post("/audio_text/{task_id}/retranslate")
def audio_text_retranslate(task_id: int):
    result = retranslate_audio_text(task_id)
    msg = "已重新翻译中文。" if result.get("ok") else result.get("error", "重新翻译失败")
    return RedirectResponse(f"/audio_text/{task_id}?message={quote(str(msg))}", status_code=303)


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
    copy_text_button = ""
    list_url = "/history"
    if task_id:
        with db_connect() as conn:
            row = conn.execute("SELECT * FROM tasks WHERE id=?", (int(task_id),)).fetchone()
        if row:
            task_row = dict(row)
            original_url = task_original_url(task_row)
            if str(task_row.get("media_kind") or "") == "图片":
                list_url = "/images"
            elif str(task_row.get("media_kind") or "") == "视频":
                list_url = "/videos"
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
        copy_text_button = f'<button type="button" class="btn2" data-copy-text="{h(txt)}" onclick="copyTextFromButton(this)">复制文案</button>'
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
  {copy_text_button}
  {f'<a class="btn btn4" href="{h(original_url)}" target="_blank" rel="noopener">查看原链接</a>' if original_url else ''}
  <a class="btn btn3" href="{inline_url}" target="_blank">iPhone打开独立页</a>
  <a class="btn btn2" href="/download?path={h(path)}">保存到文件App/下载</a>
  <a class="btn btn2" href="javascript:history.back()">返回上一页</a>
  <a class="btn btn3" href="{h(list_url)}">回到列表</a>
  <a class="btn btn2" href="/ios_shortcut">快捷指令设置</a>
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
    return compatible_file_response(path, inline=True)

@app.get("/raw")
def raw_file(path: str):
    path = physical_path(path)
    allowed_roots = [os.path.abspath(SYNC_OUTPUT_DIR), os.path.abspath(os.path.dirname(PROCESSOR_SCRIPT))]
    if not any(os.path.commonpath([path, root]) == root for root in allowed_roots if os.path.exists(root)):
        raise HTTPException(status_code=403, detail="不允许访问该路径")
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="文件不存在")
    return compatible_file_response(path)

@app.get("/download")
def download(path: str):
    path = physical_path(path)
    allowed_roots = [os.path.abspath(SYNC_OUTPUT_DIR), os.path.abspath(os.path.dirname(PROCESSOR_SCRIPT))]
    if not any(os.path.commonpath([path, root]) == root for root in allowed_roots if os.path.exists(root)):
        raise HTTPException(status_code=403, detail="不允许下载该路径")
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="文件不存在")
    return compatible_file_response(path)

@app.get("/zip_one/{task_id}")
def zip_one(task_id: int, mode: str = "all"):
    zip_path = make_zip_for_tasks([task_id], mode=mode)
    return compatible_file_response(zip_path, media_type="application/zip")

@app.post("/zip_selected")
def zip_selected(task_ids: List[int] = Form([]), mode: str = Form("all")):
    if not task_ids:
        raise HTTPException(status_code=400, detail="请先勾选任务")
    zip_path = make_zip_for_tasks(task_ids, mode=mode)
    return compatible_file_response(zip_path, media_type="application/zip")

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
    return compatible_file_response(path)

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
            SET status='等待中', task_state='pending', error='', error_short='', queued_at=?, started_at='', finished_at='', output_json='{}', thumbnail_path=''
            WHERE id=?
            """, (now_str(), tid))
        conn.commit()
    worker_loop()
    return JSONResponse({"ok": True, "count": len(ids)})

@app.get("/reset_processing")
def reset_processing():
    recovered = recover_incomplete_tasks()
    worker_loop()
    return RedirectResponse("/queue?message=" + quote(f"已恢复 {len(recovered)} 个任务"), status_code=303)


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
    return JSONResponse({
        "running": _worker_running,
        "background_workers": _background_worker_running,
        "image_workers": _image_worker_running,
        "video_workers": _video_worker_running,
        "last_run": _last_run,
        "counts": task_counts(),
    })

@app.get("/api/tasks")
def api_tasks(q: str = "", status: str = "", category: str = ""):
    return JSONResponse({"counts": task_counts(), "tasks": query_tasks(q=q, status=status, category=category, limit=300)}, default=str)

@app.get("/api/notifications")
def api_notifications():
    return JSONResponse(notification_summary())

@app.post("/api/notifications/read")
def api_notifications_read():
    mark_notifications_read()
    return JSONResponse({"ok": True})

@app.get("/api/task_copy_text/{task_id}")
def api_task_copy_text(task_id: int, regenerate: int = 0):
    result = get_or_create_task_copy_text(task_id, regenerate=bool(int(regenerate or 0)))
    status_code = 200 if result.get("ok") else 404
    return JSONResponse(result, status_code=status_code)

@app.post("/api/rename_task")
def api_rename_task(payload: dict):
    name = str(payload.get("product_name") or "").strip()
    if not name:
        return JSONResponse({"ok": False, "error": "商品名不能为空"}, status_code=400)
    ids = []
    for x in payload.get("ids", []):
        try:
            ids.append(int(x))
        except Exception:
            pass
    if not ids:
        return JSONResponse({"ok": False, "error": "请先选择任务"}, status_code=400)
    results = [rename_completed_task(tid, name) for tid in ids]
    failed = [r for r in results if not r.get("ok")]
    renamed_files = sum(len(r.get("renamed") or []) for r in results)
    if failed:
        return JSONResponse({
            "ok": False,
            "error": "部分任务修改失败：" + "；".join(str(r.get("error") or r.get("errors") or "") for r in failed[:3]),
            "results": results,
        }, status_code=400)
    return JSONResponse({"ok": True, "count": len(results), "renamed_files": renamed_files, "message": f"已修改 {len(results)} 个任务，重命名文件 {renamed_files} 个", "results": results})

@app.post("/api/update_sale_status")
def api_update_sale_status(payload: dict):
    try:
        task_id = int(payload.get("id"))
    except Exception:
        return JSONResponse({"ok": False, "error": "任务ID无效"}, status_code=400)
    task = get_task_by_id(task_id)
    if not task:
        return JSONResponse({"ok": False, "error": "任务不存在"}, status_code=404)
    try:
        sale_status, release_date = validate_sale_form(payload.get("sale_status"), payload.get("release_date"))
    except Exception as exc:
        return JSONResponse({"ok": False, "error": str(exc)}, status_code=400)
    scope = str(payload.get("scope") or "batch")
    now = now_str()
    target_ids = [task_id]
    if scope == "batch" and task.get("batch_id"):
        with db_connect() as conn:
            target_ids = [int(r["id"]) for r in conn.execute(
                "SELECT id FROM tasks WHERE batch_id=? AND COALESCE(status,'')<>'已删除'",
                (task.get("batch_id"),)
            ).fetchall()]
    with db_connect() as conn:
        for tid in target_ids:
            row = conn.execute("SELECT created_at FROM tasks WHERE id=?", (tid,)).fetchone()
            created_at = row["created_at"] if row else now
            group_date = build_history_group_date(sale_status, release_date, created_at)
            conn.execute(
                "UPDATE tasks SET sale_status=?, release_date=?, history_group_date=? WHERE id=?",
                (sale_status, release_date, group_date, tid)
            )
        conn.commit()
    return JSONResponse({"ok": True, "count": len(target_ids), "message": f"已修改 {len(target_ids)} 条发售状态"})
