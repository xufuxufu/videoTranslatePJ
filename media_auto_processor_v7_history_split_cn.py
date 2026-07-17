# -*- coding: utf-8 -*-
"""
media_auto_processor_v6_custom_category_cn.py

v15 编号扁平目录版
- 保留 v12：Excel 任务队列、图片/视频自动识别、yt-dlp 下载、ffmpeg 视频处理、DeepSeek 文案/商品名、图片监听文件夹、Excel 回写、备份日志
- 新增：
  1) 输出目录全部中文化，方便非技术人员查看
  2) 自动提取/翻译商品名，放入文件名
  3) 图片/视频按「线上/自拍」大分类，再按「1.原图/原视频、2.chibakanna、3.招财猫」分类；目录扁平，不再按日期/商品名建子目录
  4) 图片水印升级：2 个淡水印，字号 26，智能选位置/颜色，位置和角度带随机，降低影响观看
  5) v18 目录逻辑：原图/原视频=真原文件；无水印=处理过但不加文字水印
  6) v19 新增：视频封面主图、视频首图/小红书主图、hashtags 文案、轻微奶油日杂调色
  7) 预留图片去水印开关：默认关闭。仅适合弱化角落小水印，不保证完美
  8) v20 新增：视频商品名优先从标题+文案提取，避免误用发布者/账号名；图片商品名优先网页标题/商品页信息，文件名只兜底
  9) v22 新增：成品目录平铺；封面和文案直接放在对应成品目录；文案+话题合并成一个「文案.txt」；3.程序文件只放上传/已处理/失败，不放日志和Excel备份
 10) v1 稳定版：Excel 增加「任务分类」统一管理 线上图片/自拍图/线上视频/自拍视频；上传文件夹不再直接处理，先自动登记到 Excel，处理完成后再归档，方便管理自拍素材

依赖：
  pip install openpyxl requests pillow numpy
另外需要：
  ffmpeg 加入 PATH
  yt-dlp 加入 PATH

DeepSeek Key：
  Windows PowerShell:
  setx DEEPSEEK_API_KEY "你的key"

使用：
  python media_auto_processor_v7_history_split_cn.py
"""

import os
import re
import json
import time
import shutil
import hashlib
import logging
import subprocess
import zipfile
import zlib
import xml.etree.ElementTree as ET
from html import unescape
from datetime import datetime
from urllib.parse import urlparse, unquote, parse_qs, urljoin, urlsplit, urlunsplit, parse_qsl, urlencode

import requests
import random
import numpy as np
from PIL import Image, ImageOps, ImageDraw, ImageFont, ImageFilter, ImageEnhance


# ============================================================
# 基础配置：主要改这里
# ============================================================
SHEET_NAME = "任务队列"

# ============================================================
# 相对路径 / 可迁移路径配置 v3
# 当前代码文件夹：...\videoTranslatePJ\deep-plus-05-22-V11
# 输出文件夹：    ...\kuakeBackup
# 迁移电脑时，只要保持 videoTranslatePJ 和 kuakeBackup 在同一上级目录下即可。
# ============================================================
from pathlib import Path
import sys

for _stream in (getattr(sys, "stdout", None), getattr(sys, "stderr", None)):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

PROJECT_ROOT = Path(__file__).resolve().parent
PORTABLE_ROOT = PROJECT_ROOT.parent.parent
SYNC_OUTPUT_DIR = str(PORTABLE_ROOT / "kuakeBackup")

WEB_DB_MODE = os.getenv("MEDIA_WEB_MODE", "").strip() == "1"
EXCEL_DISABLED = True
EXCEL_DISABLED_MESSAGE = "Excel module disabled (DB only mode)"

# 本地程序工作目录：日志、备份、临时原始素材留在代码目录里
BASE_DIR = str(PROJECT_ROOT / "media_project")

EXCEL_PATH = os.path.join(SYNC_OUTPUT_DIR, "视频图片任务模板_v1.xlsx")
HISTORY_EXCEL_PATH = os.path.join(SYNC_OUTPUT_DIR, "视频图片任务历史_v1.xlsx")

# 程序中转目录：把上传/已处理/失败统一收到「3.程序文件」里
PROGRAM_DIR = os.path.join(SYNC_OUTPUT_DIR, "3.程序文件")

# 将绝对路径写入 Excel/DB 前转换成从 kuakeBackup 开始的相对路径，方便迁移电脑
OLD_OUTPUT_ROOTS = [
    r"kuakeBackup",
    r"kuakeBackup",
]

def _norm_for_compare(p):
    return str(p).replace("/", "\\").rstrip("\\")

def to_portable_path(value):
    """写入 Excel/DB 用：kuakeBackup\\1.图片 -> kuakeBackup\\1.图片"""
    if value is None:
        return value
    s = str(value)
    if not s:
        return s
    s2 = s.replace("/", "\\")
    for old in OLD_OUTPUT_ROOTS:
        old2 = old.replace("/", "\\").rstrip("\\")
        if s2.lower().startswith(old2.lower() + "\\"):
            return "kuakeBackup" + s2[len(old2):]
        if s2.lower() == old2.lower():
            return "kuakeBackup"
    sync2 = _norm_for_compare(SYNC_OUTPUT_DIR)
    if s2.lower().startswith(sync2.lower() + "\\"):
        return "kuakeBackup" + s2[len(sync2):]
    if s2.lower() == sync2.lower():
        return "kuakeBackup"
    root2 = _norm_for_compare(PORTABLE_ROOT)
    if s2.lower().startswith(root2.lower() + "\\"):
        return s2[len(root2)+1:]
    return s

def resolve_portable_path(value):
    """读取 Excel/DB 用：kuakeBackup\\1.图片 -> 当前电脑的真实绝对路径"""
    if value is None:
        return value
    s = str(value).strip()
    if not s:
        return s
    s2 = s.replace("/", "\\")
    if s2.lower() == "kuakeBackup":
        return str(Path(SYNC_OUTPUT_DIR))
    if s2.lower().startswith("kuakeBackup\\"):
        return str(PORTABLE_ROOT / s2)
    # 兼容迁移前老路径
    for old in OLD_OUTPUT_ROOTS:
        old2 = old.replace("/", "\\").rstrip("\\")
        if s2.lower().startswith(old2.lower() + "\\"):
            return str(Path(SYNC_OUTPUT_DIR) / s2[len(old2)+1:])
        if s2.lower() == old2.lower():
            return str(Path(SYNC_OUTPUT_DIR))
    return s

# 手机/别人上传图片区：建议让别人只往「3.程序文件\上传图片」里放图
IMAGE_WATCH_DIR = os.path.join(PROGRAM_DIR, "上传图片")
IMAGE_ARCHIVE_DIR = os.path.join(PROGRAM_DIR, "已处理图片")
IMAGE_FAILED_DIR = os.path.join(PROGRAM_DIR, "失败图片")

# 自拍视频上传文件夹：可选。如果你以后想让别人直接丢视频文件，可启用监听。
VIDEO_WATCH_DIR = os.path.join(PROGRAM_DIR, "上传视频")
VIDEO_ARCHIVE_DIR = os.path.join(PROGRAM_DIR, "已处理视频")
VIDEO_FAILED_DIR = os.path.join(PROGRAM_DIR, "失败视频")
ENABLE_VIDEO_WATCH_FOLDER = False

# 程序内部目录：不一定给别人看，但也中文化
ORIGINAL_VIDEO_DIR = os.path.join(BASE_DIR, "原始视频缓存")
ORIGINAL_IMAGE_DIR = os.path.join(BASE_DIR, "原始图片缓存")
TEXT_DIR = os.path.join(BASE_DIR, "文案")
INFO_DIR = os.path.join(BASE_DIR, "信息")
LOG_DIR = os.path.join(BASE_DIR, "日志")
BACKUP_DIR = os.path.join(BASE_DIR, "Excel备份")

# 最终输出总目录：别人看这里即可
FINAL_IMAGE_ROOT = os.path.join(SYNC_OUTPUT_DIR, "1.图片")
FINAL_VIDEO_ROOT = os.path.join(SYNC_OUTPUT_DIR, "2.视频")

# 是否持续监控。False = 扫一遍结束；True = 常驻运行
RUN_FOREVER = False
POLL_SECONDS = 10

DEFAULT_CRF = 23
DEFAULT_PRESET = "veryfast"
FFMPEG_THREADS = 2

# 视频输出规格：同时输出 9比16 和 3比4
# 9比16：1080x1920，适合 Reels/TikTok/Shorts
# 3比4：1080x1440，适合小红书竖版主图感视频，裁切更少
VIDEO_RATIOS = [("9比16", 1080, 1920), ("3比4", 1080, 1440)]

# 视频水印配置：和图片水印分开调
VIDEO_WATERMARK_FONT_SIZE = 30
VIDEO_WATERMARK_OPACITY = 0.65
VIDEO_WATERMARK_SHADOW_OPACITY = 0.48
VIDEO_WATERMARK_SHADOW_X = 2
VIDEO_WATERMARK_SHADOW_Y = 2
VIDEO_WATERMARK_EXTRA_SAFE_MARGIN = 16
# 水印默认在底部上方 18% / 28% 两档，避免被平台按钮遮挡
VIDEO_WATERMARK_POSITION_Y_LOW = 0.18
VIDEO_WATERMARK_POSITION_Y_HIGH = 0.28

# 图片输出
IMAGE_OUTPUT_SIZE = 1200
IMAGE_JPEG_QUALITY = 96
IMAGE_SELFIE_RATIOS = ("原图比例", "1比1")
SELFIE_ORIGINAL_RATIO_MAX_WIDTH = 1080
SELFIE_PROCESSED_MAX_BYTES = 3 * 1024 * 1024
IMAGE_WATERMARK_FONT_SIZE = 38

# 图片水印：2 个淡水印，智能选位置/颜色，并带一点随机位置/角度
SMART_IMAGE_WATERMARK = True
IMAGE_WATERMARK_COUNT = 2
IMAGE_WATERMARK_RANDOM = True
IMAGE_WATERMARK_OPACITY_MIN = 150     # 越小越淡，建议 65~90
IMAGE_WATERMARK_OPACITY_MAX = 180    # 越大越明显，建议 100~135
IMAGE_WATERMARK_ANGLE_RANGE = 8      # 随机倾斜角度：-8° ~ +8°
IMAGE_WATERMARK_EDGE_MARGIN_RATIO = 0.045
IMAGE_WATERMARK_EXTRA_SAFE_MARGIN = 16

# 图片水印防盗图位置策略
# True：水印尽量放到画面中间 2/3 区域，降低被裁掉/被盗用概率
IMAGE_WATERMARK_PROTECT_MODE = True
# 第一个水印更偏商品主体区域；第二个水印更偏商品外侧/边缘内侧
IMAGE_WATERMARK_FIRST_ON_PRODUCT = True
# 中间保护区：left, top, right, bottom，占图片比例
IMAGE_WATERMARK_PROTECT_ZONE = (0.18, 0.22, 0.82, 0.78)
# 水印之间最小距离比例，避免两个水印贴太近
IMAGE_WATERMARK_MIN_DISTANCE_RATIO = 0.30
# 中心候选分数奖励，数值越大越偏中间
IMAGE_WATERMARK_CENTER_BONUS = 130
# 外侧候选分数奖励，第二个水印更容易落在商品外/边缘内侧
IMAGE_WATERMARK_OUTER_BONUS = 80


# v19：轻微奶油/日杂调色，只用于“处理图/封面/主图”，真原图不会动
ENABLE_CREAM_COLOR_GRADE = True
CREAM_BRIGHTNESS = 1.035
CREAM_CONTRAST = 0.975
CREAM_COLOR = 1.045
CREAM_SHARPNESS = 1.04

# v7：任务模板/历史记录分离；当前模板精简，已完成/失败自动归档到历史Excel；露营视频保留文案
# v19：封面主图/标签输出
ENABLE_COVER_IMAGE = False
ENABLE_HASHTAGS = True
# 文案只输出到一个账号成品目录，避免原视频/每个水印目录重复出现。
# 可选："chibakanna" / "zhaocaimao" / "no_watermark"
PUBLISH_COPY_TARGET = "chibakanna"
COVER_FOLDER = "5.封面主图"
HASHTAG_FOLDER = "6.文案标签"

# v20：商品名识别策略
# 视频：Excel手填 > 标题+文案由 DeepSeek 专门提取 > 标题/文案兜底；不再优先用发布者名
# 图片：Excel手填 > 商品网页标题/og:title > 文件名兜底。图片视觉识别先不默认开启，避免每张图都花钱/联网。
ENABLE_DEEPSEEK_PRODUCT_EXTRACT = True
ENABLE_IMAGE_AI_PRODUCT_NAME = False  # 预留开关：默认关闭，稳定版不调用视觉AI
PRODUCT_NAME_MAX_LEN = 24
COVER_SIZE = 1200


# 预留去水印：默认关闭。仅适合弱化角落小水印，不保证完美
ENABLE_REMOVE_EXISTING_WATERMARK = False
REMOVE_WATERMARK_POSITION = "bottom_right"  # bottom_right / bottom_left / top_right / top_left
REMOVE_WATERMARK_RATIO = (0.28, 0.12)       # 去除区域宽高占比，过大容易糊



# 字体：项目 fonts/ 优先，其次 Windows 中文字体；缺失时兜底默认字体，不让水印失败。
PROJECT_FONTS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts")
FONT_CANDIDATES = [
    os.path.join(PROJECT_FONTS_DIR, "MPLUSRounded1c-ExtraBold.ttf"),
    os.path.join(PROJECT_FONTS_DIR, "MPLUSRounded1c-Bold.ttf"),
    os.path.join(PROJECT_FONTS_DIR, "cute.ttf"),
    r"C:\Windows\Fonts\msyh.ttc",       # Microsoft YaHei UI/微软雅黑常见集合
    r"C:\Windows\Fonts\msyhbd.ttc",
    r"C:\Windows\Fonts\Deng.ttf",       # DengXian
    r"C:\Windows\Fonts\Dengb.ttf",
    r"C:\Windows\Fonts\simhei.ttf",     # SimHei
    r"C:\Windows\Fonts\simsun.ttc",
    r"C:\Windows\Fonts\YuGothB.ttc",
    r"C:\Windows\Fonts\meiryob.ttc",
    r"C:\Windows\Fonts\meiryo.ttc",
    r"C:\fonts\MPLUSRounded1c-ExtraBold.ttf",
    r"C:\fonts\MPLUSRounded1c-Bold.ttf",
]
FONT_PATH = next((fp for fp in FONT_CANDIDATES if os.path.exists(fp)), r"C:\Windows\Fonts\msyh.ttc")

# Instagram 需要登录时可改成 "chrome" / "edge"
YT_DLP_COOKIES_FROM_BROWSER = ""
AUTO_TRY_BROWSER_COOKIES_FOR_INSTAGRAM = True
AUTO_COOKIE_BROWSERS = ["edge", "chrome"]

DEEPSEEK_API_KEY = os.getenv("DEEPSEEK_API_KEY", "").strip()

# 水印配置：注意这里把 chibakannna 统一纠正为 chibakanna
WATERMARKS = {
    "original": {
        "text": "",
        "folder": "1.原图",
        "video_folder": "1.原视频",
        "suffix": "原图",
        "video_suffix": "原视频",
        "excel_col_video": "成品视频路径（原视频）",
        "excel_col_image": "成品图片路径（原图）",
        "mode": "copy",
    },
    "chibakanna": {
        "text": "@chibakanna",
        "folder": "2.chibakanna",
        "video_folder": "2.chibakanna",
        "suffix": "chibakanna",
        "video_suffix": "chibakanna",
        "excel_col_video": "成品视频路径（chibakanna）",
        "excel_col_image": "成品图片路径（chibakanna）",
        "mode": "watermark",
    },
    "zhaocaimao": {
        "text": "@招财猫",
        "folder": "3.招财猫",
        "video_folder": "3.招财猫",
        "suffix": "招财猫",
        "video_suffix": "招财猫",
        "excel_col_video": "成品视频路径（招财猫）",
        "excel_col_image": "成品图片路径（招财猫）",
        "mode": "watermark",
    },
    "no_watermark": {
        "text": "",
        "folder": "4.无水印",
        "video_folder": "4.无水印",
        "suffix": "无水印",
        "video_suffix": "无水印",
        "excel_col_video": "成品视频路径（无水印）",
        "excel_col_image": "成品图片路径（无水印）",
        "mode": "processed",
    },
}

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
VIDEO_EXTS = {".mp4", ".mov", ".m4v", ".avi", ".mkv", ".webm"}


# ============================================================
# 日志/目录
# ============================================================
def setup_dirs():
    dirs = [
        BASE_DIR, IMAGE_WATCH_DIR, IMAGE_ARCHIVE_DIR, IMAGE_FAILED_DIR,
        VIDEO_WATCH_DIR, VIDEO_ARCHIVE_DIR, VIDEO_FAILED_DIR,
        ORIGINAL_VIDEO_DIR, ORIGINAL_IMAGE_DIR, TEXT_DIR, INFO_DIR, LOG_DIR, BACKUP_DIR,
        FINAL_IMAGE_ROOT, FINAL_VIDEO_ROOT,
    ]
    for d in dirs:
        os.makedirs(d, exist_ok=True)

    # 预创建给老年人看的目录结构
    # 图片固定：线上图 / 自拍图
    for category in ["线上图", "自拍图"]:
        for sub in ["1.原图", "2.chibakanna", "3.招财猫", "4.无水印"]:
            os.makedirs(os.path.join(FINAL_IMAGE_ROOT, category, sub), exist_ok=True)

    # 视频默认：线上视频 / 自拍视频
    for category in ["线上视频", "自拍视频"]:
        for sub in ["1.原视频", "2.chibakanna", "3.招财猫", "4.无水印"]:
            os.makedirs(os.path.join(FINAL_VIDEO_ROOT, category, sub), exist_ok=True)

    # 指定无水印分类：例如 露营视频，只建 1.原视频 / 2.无水印
    for category in NO_WATERMARK_ONLY_VIDEO_CATEGORIES:
        for sub in ["1.原视频", "2.无水印"]:
            os.makedirs(os.path.join(FINAL_VIDEO_ROOT, category, sub), exist_ok=True)
    for category in NO_WATERMARK_ONLY_IMAGE_CATEGORIES:
        for sub in ["1.原图", "2.无水印"]:
            os.makedirs(os.path.join(FINAL_IMAGE_ROOT, category, sub), exist_ok=True)


def setup_logging():
    log_file = os.path.join(LOG_DIR, f"运行日志_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log")
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.FileHandler(log_file, encoding="utf-8"),
            logging.StreamHandler()
        ],
        force=True,
    )


# ============================================================
# 通用工具
# ============================================================
def now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def today_compact():
    return datetime.now().strftime("%Y%m%d")


def date_for_excel():
    now = datetime.now()
    return f"{now.year}年{now.month}月{now.day}日"


def task_date_compact(task_id):
    m = re.search(r"(\d{8})_(\d{6})", str(task_id or ""))
    return m.group(1) if m else today_compact()


def task_time_compact(task_id):
    m = re.search(r"(\d{8})_(\d{6})", str(task_id or ""))
    return m.group(2) if m else datetime.now().strftime("%H%M%S")


def safe_filename(text, max_len=60, default="素材"):
    text = str(text or "").strip()
    text = re.sub(r'[\\/:*?"<>|]', "_", text)
    text = re.sub(r"\s+", "_", text)
    text = text.strip("._ ")
    return text[:max_len] if text else default


def md5_short(text, length=8):
    return hashlib.md5(str(text).encode("utf-8")).hexdigest()[:length]


def is_url(text):
    text = str(text or "").strip().lower()
    return text.startswith("http://") or text.startswith("https://")


def file_size_mb(path):
    if not path or not os.path.exists(path):
        return ""
    return round(os.path.getsize(path) / 1024 / 1024, 2)


def wait_file_stable(path, checks=3, interval=1.0):
    last = -1
    stable = 0
    for _ in range(60):
        if not os.path.exists(path):
            time.sleep(interval)
            continue
        size = os.path.getsize(path)
        if size == last and size > 0:
            stable += 1
            if stable >= checks:
                return True
        else:
            stable = 0
            last = size
        time.sleep(interval)
    return False


def run_cmd(cmd, error_msg="命令执行失败"):
    logging.info("执行命令：%s", " ".join(map(str, cmd)))
    ret = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="ignore")
    if ret.returncode != 0:
        logging.error("STDOUT:\n%s", ret.stdout)
        logging.error("STDERR:\n%s", ret.stderr)
        raise RuntimeError(error_msg)
    return ret.stdout, ret.stderr


def run_cmd_no_capture(cmd, error_msg="命令执行失败"):
    logging.info("执行命令：%s", " ".join(map(str, cmd)))
    ret = subprocess.run(cmd)
    if ret.returncode != 0:
        raise RuntimeError(error_msg)

def run_cmd_with_error_detail(cmd, error_msg="命令执行失败"):
    logging.info("执行命令：%s", " ".join(map(str, cmd)))
    ret = subprocess.run(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="ignore",
    )
    if ret.returncode != 0:
        detail = (ret.stderr or ret.stdout or "").strip()
        raise RuntimeError(f"{error_msg}：{detail[-2000:]}" if detail else error_msg)


def detect_platform(url):
    u = (url or "").lower()
    if "instagram.com" in u:
        return "IG"
    if "tiktok.com" in u:
        return "TikTok"
    if "youtube.com" in u or "youtu.be" in u:
        return "YouTube"
    if "x.com" in u or "twitter.com" in u:
        return "X"
    if "rakuten" in u:
        return "Rakuten"
    if "plazastyle" in u:
        return "PLAZA"
    if "amazon" in u:
        return "Amazon"
    if "mercari" in u:
        return "Mercari"
    return "Unknown"


def guess_media_type(kind_text, main_link, image_link, local_path):
    k = str(kind_text or "").strip().lower()
    if k in ["图片", "image", "img", "photo", "照片", "图"]:
        declared = "image"
    elif k in ["视频", "video", "movie", "影片"]:
        declared = "video"
    else:
        declared = ""

    if local_path:
        ext = os.path.splitext(local_path)[1].lower()
        if ext in IMAGE_EXTS:
            return "image"
        if ext in VIDEO_EXTS:
            return "video"

    if image_link:
        return "image"

    parsed_path = urlparse(main_link or "").path
    ext = os.path.splitext(parsed_path)[1].lower()
    if ext in IMAGE_EXTS:
        return "image"
    if ext in VIDEO_EXTS:
        return "video"

    if declared:
        return declared

    if main_link and any(x in main_link.lower() for x in ["instagram.com", "tiktok.com", "youtube.com", "youtu.be", "x.com", "twitter.com"]):
        return "video"

    return "video"


# Excel 下拉默认选项。以后你也可以直接在 Excel 的「任务分类」里手动输入新的视频分类，
# 例如：露营视频 / 户外视频 / 店铺视频。程序会按这个名字在「2.视频」下面自动建同级文件夹。
TASK_CATEGORY_OPTIONS = ["线上图片", "自拍图", "线上视频", "自拍视频", "露营视频", "露营图片", "图片文字翻译海报"]

# 这些分类只输出：1.原始素材 + 2.无水印，不生成 chibakanna / 招财猫水印版本。
# 以后如果新增类似分类，直接在这里追加，例如 {"露营视频", "户外视频"}。
NO_WATERMARK_ONLY_VIDEO_CATEGORIES = {"露营视频"}
NO_WATERMARK_ONLY_IMAGE_CATEGORIES = {"露营图片"}



def normalize_task_category(value):
    """标准化任务分类。

    内置分类：
      线上图片 / 自拍图 / 线上视频 / 自拍视频

    自定义分类：
      只要 Excel「任务分类」里填写了 xxx视频，就会按视频处理，并在 2.视频/xxx视频 下输出。
      例如：露营视频、户外视频、店铺视频。
    """
    v = str(value or "").strip().replace(" ", "")
    if not v:
        return ""
    mapping = {
        "线上图": "线上图片",
        "在线图片": "线上图片",
        "网络图片": "线上图片",
        "图片线上": "线上图片",
        "自拍图片": "自拍图",
        "本地图片": "自拍图",
        "手机图片": "自拍图",
        "线上视频": "线上视频",
        "在线视频": "线上视频",
        "网络视频": "线上视频",
        "视频线上": "线上视频",
        "自拍录屏": "自拍视频",
        "本地视频": "自拍视频",
        "手机视频": "自拍视频",
        "自拍视频": "自拍视频",
    }
    return mapping.get(v, v)


def media_type_from_task_category(task_category):
    cat = normalize_task_category(task_category)
    if cat in ["线上图片", "自拍图"] or ("图" in cat and "视频" not in cat):
        return "image"
    if cat in ["线上视频", "自拍视频"] or "视频" in cat:
        return "video"
    return ""


def classify_source(media_type, local_path, from_watch_folder=False, task_category=""):
    """输出大分类。

    标准分类：
      图片：线上图 / 自拍图
      视频：线上视频 / 自拍视频

    自定义视频分类：
      Excel「任务分类」里写什么，就在 2.视频 下建什么同级文件夹。
      例如任务分类=露营视频 -> 2.视频/露营视频/
    """
    cat = normalize_task_category(task_category)
    if cat == "线上图片":
        return "线上图"
    if cat == "自拍图":
        return "自拍图"
    if cat == "线上视频":
        return "线上视频"
    if cat == "自拍视频":
        return "自拍视频"

    # 自定义视频分类：只要包含“视频”，就用任务分类本身作为输出大分类。
    if media_type == "video" and cat:
        return cat

    if media_type == "image" and "露营" in cat:
        return "露营图片"
    # 其他自定义图片分类暂不扩展，避免成品图片目录变乱；仍归到线上图/自拍图。
    if media_type == "image":
        return "自拍图" if (from_watch_folder or local_path) else "线上图"
    return "自拍视频" if (from_watch_folder or local_path) else "线上视频"


def build_final_dir(media_type, big_category, sub_folder, task_id=None, product_name=None):
    """v15：输出目录保持扁平，不再按日期/商品名继续建文件夹。
    示例：1.图片/自拍图/2.chibakanna/
    """
    root = FINAL_IMAGE_ROOT if media_type == "image" else FINAL_VIDEO_ROOT
    return os.path.join(root, big_category, sub_folder)


def is_no_watermark_only_video_category(big_category):
    return str(big_category or "").strip() in NO_WATERMARK_ONLY_VIDEO_CATEGORIES


def is_no_watermark_only_image_category(big_category):
    return str(big_category or "").strip() in NO_WATERMARK_ONLY_IMAGE_CATEGORIES


def get_video_output_watermarks(big_category):
    """根据视频分类决定输出哪些版本。

    普通视频：1.原视频 / 2.chibakanna / 3.招财猫 / 4.无水印
    露营视频等指定分类：1.原视频 / 2.无水印
    """
    if is_no_watermark_only_video_category(big_category):
        original = dict(WATERMARKS["original"])
        original["video_folder"] = "1.原视频"
        no_wm = dict(WATERMARKS["no_watermark"])
        no_wm["video_folder"] = "2.无水印"
        no_wm["mode"] = "copy"
        return [("original", original), ("no_watermark", no_wm)]
    return list(WATERMARKS.items())


def get_image_output_watermarks(big_category):
    if is_no_watermark_only_image_category(big_category):
        original = dict(WATERMARKS["original"])
        original["folder"] = "1.原图"
        no_wm = dict(WATERMARKS["no_watermark"])
        no_wm["folder"] = "2.无水印"
        no_wm["mode"] = "copy"
        return [("original", original), ("no_watermark", no_wm)]
    return list(WATERMARKS.items())


def normalize_seq(seq, task_id=None):
    try:
        return f"{int(seq):03d}"
    except Exception:
        return md5_short(task_id or datetime.now().strftime("%Y%m%d_%H%M%S"), 3)


def build_output_filename(product_name, watermark_suffix, task_id, ext, seq=None):
    """v15 文件名：年月日_时分秒_商品名_编号_类型.ext
    示例：20260514_153022_昭和纯喫茶护手霜_001_chibakanna.jpg
    """
    name = safe_filename(product_name, 40, "商品")
    date_part = task_date_compact(task_id)
    time_part = task_time_compact(task_id)
    seq_part = normalize_seq(seq, task_id)
    return f"{date_part}_{time_part}_{name}_{seq_part}_{watermark_suffix}{ext}"


def build_base_filename(product_name, task_id, seq=None):
    """同一个商品的一组文件共用基础名，方便 Windows 排序后自动挨在一起。
    示例：20260514_153022_三丽鸥翻盖手机唇釉盘_001
    """
    name = safe_filename(product_name, 40, "商品")
    date_part = task_date_compact(task_id)
    time_part = task_time_compact(task_id)
    seq_part = normalize_seq(seq, task_id)
    return f"{date_part}_{time_part}_{name}_{seq_part}"


# ============================================================
# Excel 工具
# ============================================================
EXCEL_RECOVERABLE_ERRORS = (
    zipfile.BadZipFile,
    EOFError,
    zlib.error,
    OSError,
    ValueError,
    ET.ParseError,
    KeyError,
)


def _broken_backup_path(path):
    root, ext = os.path.splitext(path)
    ext = ext or ".xlsx"
    return f"{root}.broken_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}"


def _backup_broken_excel(path, reason):
    if not os.path.exists(path):
        return ""
    backup_path = _broken_backup_path(path)
    try:
        shutil.copy2(path, backup_path)
        logging.warning(
            "Excel损坏，已备份。path=%s error_type=%s error=%s backup=%s",
            path, type(reason).__name__, reason, backup_path,
        )
        return backup_path
    except Exception as exc:
        logging.warning("Excel损坏备份失败。path=%s error_type=%s error=%s backup_error=%s", path, type(reason).__name__, reason, exc)
        return ""


def safe_load_workbook(path, **kwargs):
    logging.info(EXCEL_DISABLED_MESSAGE)
    return None


def backup_excel():
    logging.info(EXCEL_DISABLED_MESSAGE)
    return
    if not os.path.exists(EXCEL_PATH):
        return
    os.makedirs(BACKUP_DIR, exist_ok=True)
    backup_name = f"Excel备份_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(EXCEL_PATH)}"
    backup_path = os.path.join(BACKUP_DIR, backup_name)
    try:
        shutil.copy2(EXCEL_PATH, backup_path)
        logging.info("已备份 Excel：%s", backup_path)
    except OSError as exc:
        logging.warning("Excel备份失败但不阻断处理。path=%s error_type=%s error=%s", EXCEL_PATH, type(exc).__name__, exc)


def get_header_map(ws):
    header_map = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(row=1, column=col).value
        if value:
            header_map[str(value).strip()] = col
    return header_map


def ensure_columns(ws, required_headers):
    header_map = get_header_map(ws)
    next_col = ws.max_column + 1
    for header in required_headers:
        if header not in header_map:
            ws.cell(row=1, column=next_col, value=header)
            header_map[header] = next_col
            next_col += 1
    return header_map


def normalize_legacy_headers(ws):
    header_map = get_header_map(ws)
    old_col = header_map.get("原链接")
    new_col = header_map.get("原视频链接")
    if old_col and not new_col:
        ws.cell(row=1, column=old_col, value="原视频链接")
        return get_header_map(ws)
    if old_col and new_col:
        for r in range(2, ws.max_row + 1):
            old_v = ws.cell(row=r, column=old_col).value
            new_v = ws.cell(row=r, column=new_col).value
            if old_v and not new_v:
                ws.cell(row=r, column=new_col, value=old_v)
    return get_header_map(ws)


def style_task_sheet(ws, headers):
    manual_headers = {
        "日期", "任务分类", "图片/视频分量", "原视频链接", "图片链接", "本地图片路径", "商品名",
        "原视频语言", "指定处理时间段", "发布账号", "备注", "是否重新处理", "crf", "preset",
        "是否去除已有水印",
    }
    manual_fill = PatternFill("solid", fgColor="FFF2CC")
    machine_fill = PatternFill("solid", fgColor="D9EAF7")
    header_font = Font(bold=True, color="000000")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col, header in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col)
        c.fill = manual_fill if header in manual_headers else machine_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
        width = 16
        if header in ["原视频链接", "图片链接", "本地图片路径", "备注", "失败原因", "原文案路径", "中文文案路径"]:
            width = 34
        elif "路径" in header:
            width = 34
        elif header in ["商品名", "识别商品名", "标题", "输出大分类", "任务分类"]:
            width = 22
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 36
    ws.freeze_panes = "A2"


def get_cell(ws, row, header_map, header):
    col = header_map.get(header)
    if not col:
        return ""
    value = ws.cell(row=row, column=col).value
    if value is None:
        return ""
    value = str(value).strip()
    if "路径" in str(header):
        return resolve_portable_path(value)
    return value


def set_cell(ws, row, header_map, header, value):
    col = header_map[header]
    if "路径" in str(header):
        value = to_portable_path(value)
    ws.cell(row=row, column=col, value=value)


def next_seq(ws, header_map):
    col = header_map.get("seq")
    if not col:
        return 1
    max_seq = 0
    for r in range(2, ws.max_row + 1):
        value = ws.cell(row=r, column=col).value
        try:
            if value is not None:
                max_seq = max(max_seq, int(value))
        except Exception:
            pass
    return max_seq + 1


# ============================================================
# DeepSeek：商品名 / 文案
# ============================================================
def deepseek_short_name(text):
    if not text:
        return ""
    if not DEEPSEEK_API_KEY:
        logging.warning("未检测到 DEEPSEEK_API_KEY，商品名不翻译：%s", text)
        return text

    url_api = "https://api.deepseek.com/v1/chat/completions"
    data = {
        "model": "deepseek-chat",
        "messages": [
            {"role": "system", "content": "把输入内容提炼/翻译成简短中文商品名，用于文件夹名和文件名。只输出商品名，不要标点，不要解释，最多20个中文字符。"},
            {"role": "user", "content": str(text)},
        ],
        "temperature": 0.2,
    }
    headers = {"Authorization": f"Bearer {DEEPSEEK_API_KEY}", "Content-Type": "application/json"}
    try:
        res = requests.post(url_api, headers=headers, json=data, timeout=30)
        res.raise_for_status()
        return res.json()["choices"][0]["message"]["content"].strip()
    except Exception as e:
        logging.warning("DeepSeek 商品名翻译失败，保留原文：%s", e)
        return text


def clean_product_name_candidate(text, fallback="素材"):
    """清理商品名候选，避免把账号名/平台名/“视频”等写进文件名。"""
    s = str(text or "").strip()
    if not s:
        return fallback
    s = re.sub(r"https?://\S+", " ", s)
    s = re.sub(r"[@#＃].*?(?=\s|$)", " ", s)
    s = re.sub(r"[｜|].*$", "", s).strip()
    s = re.sub(r"(?i)instagram|tiktok|youtube|twitter|xhs|小红书|reels?|shorts?", " ", s)
    s = re.sub(r"(?i)official|公式|官网|官方|channel|チャンネル|投稿|動画|视频|影片|開箱|测评|レビュー|review", " ", s)
    s = re.sub(r"(?i)sugidrug[_\- ]?tw|mimichan", " ", s)
    s = re.sub(r"[\[\]【】()（）『』「」<>《》]", " ", s)
    s = re.sub(r"\s+", " ", s).strip(" _-—・,，.。")
    return s or fallback


def looks_like_account_or_generic_name(text):
    s = str(text or "").strip().lower()
    if not s:
        return True
    bad_words = [
        "视频", "影片", "投稿", "reel", "short", "youtube", "instagram", "tiktok", "twitter", "小红书",
        "official", "公式", "官网", "官方", "channel", "チャンネル", "mimichan", "sugidrug",
    ]
    if any(w in s for w in bad_words):
        return True
    # 账号名常见形态：大量英文/下划线，但几乎没有商品词
    if re.fullmatch(r"[a-z0-9_.\-]{3,30}", s):
        return True
    return False



def contains_japanese_kana(text):
    return bool(re.search(r"[\u3040-\u30ff]", str(text or "")))


def contains_cjk_chinese(text):
    return bool(re.search(r"[\u4e00-\u9fff]", str(text or "")))


def local_jp_product_terms_to_cn(text):
    """无 API 或 API 失败时的常见日文商品词本地中文化兜底。"""
    s = str(text or "")
    replacements = [
        ("サンリオ", "三丽鸥"),
        ("Sanrio", "三丽鸥"),
        ("SANRIO", "三丽鸥"),
        ("ガラケー型", "翻盖手机"),
        ("ガラケー", "翻盖手机"),
        ("リップグロスパレット", "唇釉盘"),
        ("リップグロス", "唇釉"),
        ("リップ", "唇部彩妆"),
        ("グロス", "唇釉"),
        ("パレット", "盘"),
        ("ハンドクリーム", "护手霜"),
        ("クリーム", "霜"),
        ("純喫茶", "纯喫茶"),
        ("昭和", "昭和"),
        ("ポリー ポケット", "波莉口袋"),
        ("ポリーポケット", "波莉口袋"),
        ("Polly Pocket", "波莉口袋"),
        ("POLLY POCKET", "波莉口袋"),
        ("カービィ", "卡比"),
        ("星のカービィ", "星之卡比"),
        ("ガチャ", "扭蛋"),
        ("ガシャポン", "扭蛋"),
        ("キーホルダー", "钥匙扣"),
        ("チャーム", "挂件"),
        ("マスコット", "玩偶挂件"),
        ("コスメ", "彩妆"),
        ("化粧品", "化妆品"),
        ("アイシャドウ", "眼影"),
        ("チーク", "腮红"),
        ("香水", "香水"),
        ("新発売", ""),
        ("発売", ""),
        ("新作", ""),
        ("登場", ""),
    ]
    for a, b in replacements:
        s = s.replace(a, b)
    s = re.sub(r"型", "", s)
    s = re.sub(r"[_\-]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def normalize_product_name_cn(name, fallback="素材", context=""):
    """强制把商品名标准化为简体中文，用于文件名/封面/文案名。"""
    raw = clean_product_name_candidate(name or context or fallback, fallback)
    raw = local_jp_product_terms_to_cn(raw)

    # 如果还含假名/明显英文，且有 DeepSeek，则强制翻译成简体中文商品名。
    need_ai = contains_japanese_kana(raw) or bool(re.search(r"[A-Za-z]", raw))
    if DEEPSEEK_API_KEY and need_ai:
        prompt = (
            f"原商品名：{raw}\n\n参考内容：{str(context or '')[:1000]}\n\n"
            "请把它转换成简短的简体中文商品名，只输出商品名，不要日文、不要英文、不要解释，最多24个中文字符。"
        )
        cn = deepseek_short_name(prompt)
        cn = local_jp_product_terms_to_cn(cn)
        cn = clean_product_name_candidate(cn, fallback)
        if cn and not looks_like_account_or_generic_name(cn):
            raw = cn

    raw = local_jp_product_terms_to_cn(raw)
    raw = clean_product_name_candidate(raw, fallback)
    # 商品名里如果已经包含中文，把分隔符去掉，文件名更像自然中文商品名。
    if contains_cjk_chinese(raw):
        raw = re.sub(r"[\s_・･·]+", "", raw)
    return safe_filename(raw, PRODUCT_NAME_MAX_LEN, fallback)


def deepseek_extract_product_name(title="", desc="", fallback="素材"):
    """专门从标题+文案里提取商品名。比 deepseek_short_name 更适合视频命名。"""
    source = f"标题：\n{title or ''}\n\n文案：\n{desc or ''}".strip()
    if not source:
        return fallback
    if not (DEEPSEEK_API_KEY and ENABLE_DEEPSEEK_PRODUCT_EXTRACT):
        raw_title = clean_product_name_candidate(title or "", "")
        raw_desc = clean_product_name_candidate(desc or "", "")
        raw = raw_title
        if looks_like_account_or_generic_name(raw_title) or len(raw_title) <= 2:
            raw = raw_desc or raw_title
        return normalize_product_name_cn(raw or fallback, fallback, source)

    url_api = "https://api.deepseek.com/v1/chat/completions"
    data = {
        "model": "deepseek-chat",
        "messages": [
            {
                "role": "system",
                "content": (
                    "你是商品名提取助手。请从用户给出的视频标题和文案中，提取最可能的主推商品名。"
                    "要求：1）只输出商品名；2）不要输出作者名、账号名、店铺名、平台名；"
                    "3）不要输出“视频/开箱/测评/推荐/官方”等泛词；4）如果有品牌名+商品名，优先输出品牌名+商品名；"
                    "5）如果有多个商品，只输出最主要的一个；6）输出简体中文，最多24个中文字符；7）不要解释，不要标点。"
                ),
            },
            {"role": "user", "content": source[:6000]},
        ],
        "temperature": 0.1,
    }
    headers = {"Authorization": f"Bearer {DEEPSEEK_API_KEY}", "Content-Type": "application/json"}
    try:
        res = requests.post(url_api, headers=headers, json=data, timeout=35)
        res.raise_for_status()
        name = res.json()["choices"][0]["message"]["content"].strip()
        name = clean_product_name_candidate(name, fallback)
        if looks_like_account_or_generic_name(name):
            # AI 仍然提成账号名时，再用普通标题/文案清理兜底
            name = clean_product_name_candidate(title or desc or fallback, fallback)
        return normalize_product_name_cn(name, fallback, source)
    except Exception as e:
        logging.warning("DeepSeek 商品名提取失败，改用标题/文案兜底：%s", e)
        raw = clean_product_name_candidate(title or desc or fallback, fallback)
        return normalize_product_name_cn(raw, fallback, source)


def build_video_product_name(manual_name, title="", desc="", url="", local_path=""):
    """视频商品名：Excel手填优先，其次从标题+文案提取，并强制中文化；发布者不参与命名。"""
    context = f"标题：{title or ''}\n文案：{desc or ''}\n链接：{url or ''}"
    if manual_name:
        return normalize_product_name_cn(manual_name, "视频", context)
    if title or desc:
        return normalize_product_name_cn(deepseek_extract_product_name(title, desc, "视频"), "视频", context)
    if local_path:
        return build_product_name("", os.path.splitext(os.path.basename(local_path))[0], "视频")
    return build_product_name("", url, "视频")


def deepseek_copywriting(text):
    if not text:
        return ""
    if not DEEPSEEK_API_KEY:
        logging.warning("未检测到 DEEPSEEK_API_KEY，跳过文案翻译")
        return text

    url_api = "https://api.deepseek.com/v1/chat/completions"
    data = {
        "model": "deepseek-chat",
        "messages": [
            {
                "role": "system",
                "content": (
                    "你是小红书文案助手。请先根据商品特性写一个吸睛标题或引导互动标题，"
                    "再把原文翻译/改写成小红书爆款风格中文。如果是繁体字，请转成简体。"
                    "文案自然、有种草感，不要太生硬。"
                ),
            },
            {"role": "user", "content": text},
        ],
        "temperature": 0.8,
    }
    headers = {"Authorization": f"Bearer {DEEPSEEK_API_KEY}", "Content-Type": "application/json"}
    try:
        res = requests.post(url_api, headers=headers, json=data, timeout=45)
        res.raise_for_status()
        return simple_to_simplified(res.json()["choices"][0]["message"]["content"])
    except Exception as e:
        logging.warning("DeepSeek 文案失败，保留原文：%s", e)
        return simple_to_simplified(text)

def simple_to_simplified(text):
    table = str.maketrans({
        "這": "这", "個": "个", "們": "们", "讓": "让", "會": "会", "愛": "爱", "開": "开",
        "點": "点", "實": "实", "質": "质", "圖": "图", "種": "种", "風": "风", "寶": "宝",
        "麗": "丽", "氣": "气", "適": "适", "覺": "觉", "歡": "欢", "買": "买", "貓": "猫",
        "療": "疗", "裝": "装", "選": "选", "優": "优", "雜": "杂", "號": "号", "輕": "轻", "體": "体",
    })
    return str(text or "").translate(table).replace(",", "，").replace(".", "。").replace("!", "！").replace("?", "？")


# ============================================================
# 商品名识别
# ============================================================
def extract_title_from_url(url):
    """从商品页提取标题。优先 og:title / twitter:title，再用 <title>。"""
    if not is_url(url):
        return ""
    try:
        headers = {"User-Agent": "Mozilla/5.0"}
        res = requests.get(url, headers=headers, timeout=15)
        res.raise_for_status()
        html = res.text[:500000]
        patterns = [
            r'<meta[^>]+property=["\']og:title["\'][^>]+content=["\']([^"\']+)["\']',
            r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+property=["\']og:title["\']',
            r'<meta[^>]+name=["\']twitter:title["\'][^>]+content=["\']([^"\']+)["\']',
            r'<title[^>]*>(.*?)</title>',
        ]
        for pat in patterns:
            m = re.search(pat, html, flags=re.I | re.S)
            if m:
                title = re.sub(r"\s+", " ", m.group(1)).strip()
                title = re.sub(r"&amp;", "&", title)
                title = re.sub(r"[｜|].*$", "", title).strip()
                return clean_product_name_candidate(title, "")
    except Exception as e:
        logging.warning("网页标题识别失败：%s", e)
    return ""


def build_product_name(manual_name, auto_source_text, fallback="素材"):
    """通用商品名：主要给图片/兜底用。最终一定尽量中文化。"""
    context = str(auto_source_text or "")
    if manual_name:
        return normalize_product_name_cn(manual_name, fallback, context)
    raw = clean_product_name_candidate(auto_source_text or fallback, fallback)
    # 先本地替换常见日文词，再必要时调用 DeepSeek 中文化。
    return normalize_product_name_cn(raw, fallback, context)


# ============================================================
# 视频信息 / 下载 / 处理
# ============================================================
def ffprobe_info(video_path):
    cmd = ["ffprobe", "-v", "error", "-print_format", "json", "-show_format", "-show_streams", video_path]
    out, _ = run_cmd(cmd, "ffprobe 获取视频信息失败")
    data = json.loads(out)
    video_stream = next((s for s in data.get("streams", []) if s.get("codec_type") == "video"), None)
    width = video_stream.get("width", "") if video_stream else ""
    height = video_stream.get("height", "") if video_stream else ""
    duration = data.get("format", {}).get("duration", "")
    codec = video_stream.get("codec_name", "") if video_stream else ""
    fps = ""
    if video_stream:
        fps_raw = video_stream.get("r_frame_rate", "")
        try:
            a, b = fps_raw.split("/")
            fps = round(float(a) / float(b), 2)
        except Exception:
            fps = fps_raw
    return {
        "size_mb": file_size_mb(video_path),
        "resolution": f"{width}x{height}" if width and height else "",
        "duration": round(float(duration), 2) if duration else "",
        "codec": codec,
        "fps": fps,
    }


def yt_dlp_cookie_browser_candidates():
    """返回 yt-dlp cookies-from-browser 的尝试顺序。
    为空字符串表示不使用 cookies；后面会自动尝试 Edge/Chrome。
    """
    _, _, usable_cookie_file = instagram_cookie_file_args()
    if usable_cookie_file:
        return [""]
    candidates = []
    preferred = str(YT_DLP_COOKIES_FROM_BROWSER or "").strip()
    if preferred and preferred not in candidates:
        candidates.append(preferred)
    if AUTO_TRY_BROWSER_COOKIES_FOR_INSTAGRAM:
        for browser in AUTO_COOKIE_BROWSERS:
            if browser and browser not in candidates:
                candidates.append(browser)
    if "" not in candidates:
        candidates.append("")
    return candidates


def instagram_cookie_file_args():
    configured = "IG_COOKIE_FILE" in os.environ
    default_cookie_file = str(PROJECT_ROOT / "ig_cookies.txt")
    cookie_file = str(os.getenv("IG_COOKIE_FILE") or "").strip() or default_cookie_file
    usable = bool(cookie_file and os.path.isfile(cookie_file))
    cookie_mode = "file" if usable else "browser"
    logging.info("Instagram cookie_file_path=%s exists=%s cookie_mode=%s", cookie_file, str(usable).lower(), cookie_mode)
    if configured and not usable:
        logging.warning("Instagram IG_COOKIE_FILE不存在或不是文件：%s；将不读取Edge/Chrome cookies数据库。", cookie_file or "<empty>")
    return configured, cookie_file, usable


def add_yt_dlp_cookie_args(cmd, cookie_browser, instagram=False):
    if instagram:
        _, cookie_file, usable = instagram_cookie_file_args()
        if usable:
            return cmd[:-1] + ["--cookies", cookie_file, cmd[-1]] if cmd else ["--cookies", cookie_file]
    if cookie_browser:
        return cmd + ["--cookies-from-browser", cookie_browser]
    return cmd


def _is_instagram_page_host(host):
    value = str(host or "").split(":", 1)[0].lower().strip(".")
    return value == "instagram.com" or value.endswith(".instagram.com")


def is_instagram_cdn_url(url):
    host = urlsplit(str(url or "")).netloc.lower()
    return "cdninstagram.com" in host or "fbcdn.net" in host or "scontent-" in host


def is_direct_media_url(url):
    try:
        path = unquote(urlsplit(str(url or "")).path or "").lower()
    except Exception:
        return False
    return bool(re.search(r"\.(?:jpe?g|png|webp|mp4|mov)(?:$|/)", path))


def is_instagram_url(url):
    try:
        return _is_instagram_page_host(urlsplit(str(url or "")).netloc)
    except Exception:
        return False


def normalize_instagram_url(url):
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

def clean_instagram_url(url):
    return normalize_instagram_url(url)

def instagram_error_hint(error):
    text = str(error or "")
    low = text.lower()
    if "empty media response" in low:
        return "Instagram 未返回媒体，可能需要登录/cookie，或帖子不可见。请把导出的 Instagram cookies 放到 dev 目录 ig_cookies.txt。"
    if "failed to decrypt with dpapi" in low or "dpapi" in low:
        return "浏览器 Cookie 无法读取。请把导出的 Instagram cookies 放到 dev 目录 ig_cookies.txt，或完全关闭 Chrome/Edge 后重试。"
    if "could not copy chrome cookie database" in low or "could not copy" in low and "cookie" in low:
        return "浏览器 Cookie 数据库被占用。请把导出的 Instagram cookies 放到 dev 目录 ig_cookies.txt，或完全关闭 Chrome/Edge 后重试。"
    if "isn't available to everyone" in low or "certain audiences" in low:
        return "该内容有受众限制，当前 Cookie 无权访问。请确认浏览器登录账号可以查看。"
    if "login required" in low or "rate limit" in low or "rate-limit" in low:
        return "Instagram 要求登录或触发限流。请把导出的 Instagram cookies 放到 dev 目录 ig_cookies.txt 后重试。"
    if "older than 90 days" in low:
        return "yt-dlp 版本较旧，请更新 yt-dlp；如果仍失败，请把导出的 Instagram cookies 放到 dev 目录 ig_cookies.txt。"
    return "Instagram 可能需要登录、内容已删除或链接不可见。请把导出的 Instagram cookies 放到 dev 目录 ig_cookies.txt，或完全关闭 Chrome/Edge 后重试。"


def fetch_video_metadata(url, task_dir):
    url = clean_instagram_url(url)
    info_template = os.path.join(task_dir, "%(id)s.%(ext)s")
    base_cmd = [sys.executable, "-m", "yt_dlp", "--no-update", "--write-info-json", "--skip-download", "-o", info_template, url]

    last_error = None
    attempt_errors = []
    browsers = yt_dlp_cookie_browser_candidates() if is_instagram_url(url) else [str(YT_DLP_COOKIES_FROM_BROWSER or "").strip()]
    for browser in browsers:
        try:
            cmd = add_yt_dlp_cookie_args(base_cmd, browser, instagram=is_instagram_url(url))
            if browser:
                logging.info("尝试使用浏览器 cookies 获取视频信息：%s", browser)
            if is_instagram_url(url):
                run_cmd_with_error_detail(cmd, "获取视频信息失败")
            else:
                run_cmd_no_capture(cmd, "获取视频信息失败")
            break
        except Exception as e:
            last_error = e
            attempt_errors.append(str(e))
            logging.warning("视频信息获取失败%s：%s", f"（cookies={browser}）" if browser else "", e)
    else:
        all_errors = " | ".join(attempt_errors) or str(last_error or "")
        logging.error("Instagram metadata fetch failed normalized_url=%s error_detail=%s", url, all_errors)
        raise RuntimeError(f"获取视频信息失败。{instagram_error_hint(all_errors)}")

    info_file = ""
    for f in os.listdir(task_dir):
        if f.endswith(".info.json"):
            info_file = os.path.join(task_dir, f)
            break
    if not info_file:
        return {}, ""
    with open(info_file, "r", encoding="utf-8") as f:
        info = json.load(f)
    return info, info_file


def download_video(url, output_path):
    """下载视频。Instagram 普通下载失败时，自动尝试 Edge/Chrome 登录 cookies。"""
    if is_direct_media_url(url):
        return download_direct_media(url, output_path, expected_kind="视频")
    url = clean_instagram_url(url)
    base_cmd = [
        sys.executable, "-m", "yt_dlp",
        "--no-update",
        "-f", "bv*[ext=mp4]+ba[ext=m4a]/b[ext=mp4]/best",
        "--merge-output-format", "mp4",
        "-o", output_path,
        url,
    ]

    last_error = None
    attempt_errors = []
    browsers = yt_dlp_cookie_browser_candidates() if is_instagram_url(url) else [str(YT_DLP_COOKIES_FROM_BROWSER or "").strip()]
    for browser in browsers:
        # 重试前清理半截文件，避免 yt-dlp 续传到坏文件。
        for fp in [output_path, output_path + ".part"]:
            if fp and os.path.exists(fp):
                try:
                    os.remove(fp)
                except Exception:
                    pass
        try:
            cmd = add_yt_dlp_cookie_args(base_cmd, browser, instagram=is_instagram_url(url))
            if browser:
                logging.info("尝试使用浏览器 cookies 下载视频：%s", browser)
            if is_instagram_url(url):
                run_cmd_with_error_detail(cmd, "视频下载失败")
            else:
                run_cmd_no_capture(cmd, "视频下载失败")
            if os.path.exists(output_path) and os.path.getsize(output_path) > 0:
                return
            raise RuntimeError("视频下载后文件不存在或为空")
        except Exception as e:
            last_error = e
            attempt_errors.append(str(e))
            logging.warning("视频下载失败%s：%s", f"（cookies={browser}）" if browser else "", e)

    all_errors = " | ".join(attempt_errors) or str(last_error or "")
    logging.error("Instagram video download failed normalized_url=%s error_detail=%s", url, all_errors)
    raise RuntimeError(
        f"视频下载失败。{instagram_error_hint(all_errors)}"
    )


def copy_local_video(src, output_path):
    if not os.path.exists(src):
        raise FileNotFoundError(f"本地视频不存在：{src}")
    shutil.copy2(src, output_path)


def watermark_draw_text(text):
    value = str(text or "")
    return f"　{value}　" if value else ""


def build_vf_filter(watermark_text, ratio_label="9比16", max_short_side=1080):
    """生成视频滤镜。ratio_label 支持：9比16 / 3比4。"""
    ratio_map = {label: (w, h) for label, w, h in VIDEO_RATIOS}
    target_w, target_h = ratio_map.get(str(ratio_label), ratio_map.get("9比16", (1080, 1920)))
    if int(max_short_side or 1080) <= 720:
        target_w, target_h = (720, 1280) if target_h >= target_w else (1280, 720)
    max_short_side = int(max_short_side or 1080)

    base_filter = (
        f"scale='if(gt(min(iw,ih),{max_short_side}),if(lt(iw,ih),{max_short_side},-2),iw)':'if(gt(min(iw,ih),{max_short_side}),if(lt(iw,ih),-2,{max_short_side}),ih)':flags=lanczos,"
        "crop=trunc(iw*0.98/2)*2:trunc(ih*0.98/2)*2,"
        f"scale={target_w}:{target_h}:force_original_aspect_ratio=increase:flags=lanczos,"
        f"crop={target_w}:{target_h},"
        "drawbox=x=0:y=0:w=iw:h=ih:color=white@0.03:t=fill,"
        "hqdn3d=0.8:0.6:1.2:0.8,"
        "setsar=1,"
        "fps=30"
    )
    if not watermark_text:
        return base_filter

    draw_text = watermark_draw_text(watermark_text)
    safe_text = draw_text.replace("\\", "\\\\").replace(":", "\\:").replace("'", "\\'")
    font_path_ffmpeg = FONT_PATH.replace("\\", "/")
    font_path_ffmpeg = font_path_ffmpeg.replace(":", "\\:", 1)

    y_low = VIDEO_WATERMARK_POSITION_Y_LOW
    y_high = VIDEO_WATERMARK_POSITION_Y_HIGH
    edge = VIDEO_WATERMARK_EXTRA_SAFE_MARGIN
    positions = [
        {"x": str(28 + edge), "y": f"h-(h*{y_low})-{edge}"},
        {"x": "(w-tw)/2", "y": f"h-(h*{y_low})-{edge}"},
        {"x": f"w-tw-{28 + edge}", "y": f"h-(h*{y_low})-{edge}"},
        {"x": str(36 + edge), "y": f"h-(h*{y_high})-{edge}"},
        {"x": f"w-tw-{36 + edge}", "y": f"h-(h*{y_high})-{edge}"},
    ]
    pos = random.choice(positions)
    wm_filter = (
        f"drawtext=fontfile='{font_path_ffmpeg}'"
        f":text='{safe_text}':x={pos['x']}:y={pos['y']}"
        f":fontsize={VIDEO_WATERMARK_FONT_SIZE}"
        f":fontcolor=white@{VIDEO_WATERMARK_OPACITY}"
        f":shadowcolor=black@{VIDEO_WATERMARK_SHADOW_OPACITY}"
        f":shadowx={VIDEO_WATERMARK_SHADOW_X}:shadowy={VIDEO_WATERMARK_SHADOW_Y}:box=0"
    )
    logging.info(
        "视频输出规格：%s %sx%s，水印字号=%s 透明度=%s，位置：x=%s y=%s text=%s",
        ratio_label, target_w, target_h, VIDEO_WATERMARK_FONT_SIZE, VIDEO_WATERMARK_OPACITY,
        pos["x"], pos["y"], watermark_text
    )
    return base_filter + "," + wm_filter


def get_video_resolution(path):
    try:
        cmd = [
            "ffprobe", "-v", "error",
            "-select_streams", "v:0",
            "-show_entries", "stream=width,height",
            "-of", "json",
            path,
        ]
        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="ignore", timeout=30)
        if proc.returncode != 0:
            return None, None
        data = json.loads(proc.stdout or "{}")
        stream = (data.get("streams") or [{}])[0]
        return int(stream.get("width") or 0) or None, int(stream.get("height") or 0) or None
    except Exception:
        return None, None


def process_video(input_video, output_video, watermark_text, crf=DEFAULT_CRF, preset=DEFAULT_PRESET, ratio_label="9比16"):
    in_w, in_h = get_video_resolution(input_video)
    short_side = min([x for x in [in_w, in_h] if x] or [0])
    downsample_1080 = bool(short_side and short_side > 1080)
    pre_w = in_w
    pre_h = in_h
    if downsample_1080 and in_w and in_h:
        if in_w <= in_h:
            pre_w = 1080
            pre_h = int(round(in_h * (1080 / in_w)))
        else:
            pre_h = 1080
            pre_w = int(round(in_w * (1080 / in_h)))
        if pre_w % 2:
            pre_w += 1
        if pre_h % 2:
            pre_h += 1
    ratio_map = {label: (w, h) for label, w, h in VIDEO_RATIOS}
    out_w, out_h = ratio_map.get(str(ratio_label), ratio_map.get("9比16", (1080, 1920)))
    logging.info(
        "视频压缩分辨率：原始=%sx%s 预处理=%sx%s 最终=%sx%s 触发短边1080P降采样=%s crf=%s preset=%s",
        in_w or "未知", in_h or "未知", pre_w or "未知", pre_h or "未知",
        out_w, out_h, "是" if downsample_1080 else "否", crf, preset
    )
    # v15：不剪视频开头，保留前面内容。音频只重置时间戳。
    af_filter = "asetpts=PTS-STARTPTS"

    def make_cmd(attempt):
        vf_filter = build_vf_filter(watermark_text, ratio_label=ratio_label, max_short_side=attempt["max_short_side"])
        cmd = [
            "ffmpeg", "-y",
            "-threads", str(FFMPEG_THREADS),
            "-filter_threads", "1",
            "-filter_complex_threads", "1",
            "-i", input_video,
            "-vf", vf_filter,
            "-af", af_filter,
            "-c:v", "libx264",
            "-preset", str(attempt["preset"]),
            "-crf", str(attempt["crf"]),
            "-profile:v", "high",
            "-level", "4.2",
            "-pix_fmt", "yuv420p",
            "-x264-params", f"threads={FFMPEG_THREADS}:lookahead-threads=1",
            "-c:a", "aac",
            "-b:a", "192k",
            "-ar", "44100",
            "-movflags", "+faststart",
        ]
        if attempt.get("low_memory"):
            cmd[cmd.index("-x264-params") + 1] = "threads=1:lookahead-threads=1:sync-lookahead=0:rc-lookahead=10"
        cmd.append(output_video)
        return cmd

    base_crf = int(crf or DEFAULT_CRF)
    attempts = [
        {"name": "high_quality", "preset": str(preset), "crf": base_crf, "max_short_side": 1080, "timeout": 360, "low_memory": False},
        {"name": "fallback_fast", "preset": "faster", "crf": base_crf + 3, "max_short_side": 1080, "timeout": 360, "low_memory": True},
        {"name": "fallback_720p", "preset": "veryfast", "crf": base_crf + 4, "max_short_side": 720, "timeout": 420, "low_memory": True},
    ]
    last_error = ""
    used_attempt = None
    quality_note = ""
    for attempt in attempts:
        if os.path.exists(output_video):
            try:
                os.remove(output_video)
            except Exception:
                pass
        cmd = make_cmd(attempt)
        start = time.time()
        logging.info(
            "视频编码尝试 name=%s input=%s output=%s preset=%s crf=%s max_short_side=%s timeout=%s watermark=%s",
            attempt["name"], input_video, output_video, attempt["preset"], attempt["crf"], attempt["max_short_side"], attempt["timeout"], bool(watermark_text),
        )
        try:
            proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="ignore", timeout=int(attempt["timeout"]))
            elapsed = time.time() - start
            if proc.returncode == 0 and os.path.exists(output_video) and os.path.getsize(output_video) > 0:
                logging.info("视频编码成功 name=%s elapsed=%.1fs output_size_mb=%.2f", attempt["name"], elapsed, os.path.getsize(output_video) / 1024 / 1024)
                used_attempt = attempt
                break
            last_error = ((proc.stderr or "")[-2000:] or (proc.stdout or "")[-2000:] or f"returncode={proc.returncode}")
            logging.warning("视频编码失败 name=%s elapsed=%.1fs error=%s", attempt["name"], elapsed, last_error)
        except subprocess.TimeoutExpired as exc:
            elapsed = time.time() - start
            last_error = f"timeout after {elapsed:.1f}s"
            logging.warning("视频编码接近/达到超时，自动fallback。name=%s elapsed=%.1fs preset=%s crf=%s", attempt["name"], elapsed, attempt["preset"], attempt["crf"])
            if attempt["name"] == "high_quality":
                quality_note = "高质量处理超过6分钟，已自动降级处理。"
        except Exception as exc:
            elapsed = time.time() - start
            last_error = str(exc)
            logging.warning("视频编码异常 name=%s elapsed=%.1fs error=%s", attempt["name"], elapsed, exc)
    else:
        raise RuntimeError(f"视频生成失败，fallback 仍失败：{last_error}")

    if not os.path.exists(output_video) or os.path.getsize(output_video) == 0:
        raise RuntimeError("视频生成后文件不存在或为空")
    out_w, out_h = get_video_resolution(output_video)
    degraded = bool(used_attempt and used_attempt.get("name") != "high_quality")
    return {
        "original_resolution": f"{in_w}x{in_h}" if in_w and in_h else "",
        "final_resolution": f"{out_w}x{out_h}" if out_w and out_h else "",
        "quality_status": "degraded" if degraded else "normal",
        "quality_note": quality_note or ("已降级处理" if degraded else "未降级"),
    }


# ============================================================
# 图片下载 / 处理
# ============================================================
def filename_from_url(url):
    path = unquote(urlparse(url).path)
    name = os.path.basename(path)
    return safe_filename(os.path.splitext(name)[0], 40, "图片")


def is_direct_image_url(url):
    path = urlparse(url or "").path.lower()
    return is_direct_media_url(url) and any(path.endswith(ext) for ext in IMAGE_EXTS)


def request_headers(url):
    parsed = urlparse(url)
    referer = "https://www.instagram.com/" if is_instagram_cdn_url(url) else (f"{parsed.scheme}://{parsed.netloc}/" if parsed.scheme and parsed.netloc else "https://www.google.com/")
    return {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
        "Referer": referer,
    }


def download_direct_media(url, output_path, expected_kind=""):
    headers = request_headers(url)
    path = urlsplit(str(url or "")).path.lower()
    video_hint = expected_kind == "视频" or any(path.endswith(ext) for ext in VIDEO_EXTS)
    headers["Accept"] = "video/*,*/*;q=0.8" if video_hint else "image/avif,image/webp,image/apng,image/svg+xml,image/*,*/*;q=0.8"
    logging.info("Instagram media download media_type=%s url=%s queued=True", "video" if video_hint else "image", str(url)[:80])
    try:
        with requests.get(url, headers=headers, stream=True, timeout=60) as res:
            if is_instagram_cdn_url(url) and res.status_code in {403, 404}:
                logging.error("Instagram media download failed status=%s url=%s error=CDN直链可能过期", res.status_code, str(url)[:80])
                raise RuntimeError("Instagram CDN直链可能过期，请提供帖子链接或重新复制直链")
            res.raise_for_status()
            ctype = str(res.headers.get("Content-Type") or "").lower()
            if not (ctype.startswith("image/") or ctype.startswith("video/") or is_direct_media_url(url)):
                raise RuntimeError(f"链接不是图片/视频直链，Content-Type={ctype}")
            with open(output_path, "wb") as f:
                for chunk in res.iter_content(chunk_size=1024 * 128):
                    if chunk:
                        f.write(chunk)
    except RuntimeError:
        raise
    except requests.HTTPError as exc:
        status = getattr(exc.response, "status_code", 0)
        logging.error("Instagram media download failed status=%s url=%s error=%s", status, str(url)[:80], exc)
        if is_instagram_cdn_url(url) and status in {403, 404}:
            raise RuntimeError("Instagram CDN直链可能过期，请提供帖子链接或重新复制直链") from exc
        raise
    if not os.path.exists(output_path) or os.path.getsize(output_path) == 0:
        raise RuntimeError("直链下载失败或文件为空")
    logging.info("Instagram media download downloaded_media_count=1 status=success url=%s", str(url)[:80])
    return output_path


def _clean_extracted_image_url(page_url, value):
    value = unescape(str(value or "")).replace("\\/", "/").replace("\\u0026", "&").strip().strip("\"'")
    if not value or value.startswith(("data:", "javascript:")):
        return ""
    return urljoin(page_url, value)


def normalize_extracted_image_url(url):
    cleaned = unescape(str(url or "")).replace("\\/", "/").replace("\\u0026", "&").strip().strip("\"'")
    if not cleaned:
        return ""
    if cleaned.startswith("//"):
        cleaned = "https:" + cleaned
    parsed = urlsplit(cleaned)
    scheme = "https" if parsed.scheme in ("", "http", "https") else parsed.scheme
    drop_keys = {
        "fitin", "width", "height", "w", "h", "resize", "quality", "q", "size",
        "format", "auto", "crop", "imwidth", "imheight", "_ex",
    }
    query_items = []
    for key, value in parse_qsl(parsed.query or "", keep_blank_values=True):
        key_low = key.lower()
        if key_low in drop_keys or re.search(r"(width|height|size|resize|quality|crop|thumb)", key_low):
            continue
        query_items.append((key, value))
    return urlunsplit((scheme, parsed.netloc.lower(), unquote(parsed.path or ""), urlencode(query_items, doseq=True), ""))


def _image_url_dedup_key(url):
    parsed = urlparse(normalize_extracted_image_url(url))
    path = unquote(parsed.path or "").rstrip("/").lower()
    # 商品 CDN 常用 query 控制尺寸；同一路径的缩略图/大图应视为同一张。
    if any(path.endswith(ext) for ext in IMAGE_EXTS):
        return (parsed.netloc.lower(), path)
    return (parsed.netloc.lower(), path, parsed.query)


def extract_instagram_media_urls_from_html(html):
    decoded = str(html or "")
    for _ in range(3):
        decoded = decoded.replace("\\/", "/").replace('\\"', '"').replace("\\u0026", "&")
    candidates = re.findall(r'"(?:display_url|thumbnail_src|video_url)"\s*:\s*"([^"]+)"', decoded, flags=re.I)
    candidates += re.findall(r'<meta[^>]+(?:property|name)=["\'](?:og:image|og:video|twitter:image)["\'][^>]+content=["\']([^"\']+)', decoded, flags=re.I)
    candidates += re.findall(r'https?://[^"\'<>\s]+\.(?:jpe?g|png|webp|mp4|mov)(?:\?[^"\'<>\s]*)?', decoded, flags=re.I)
    found = []
    seen = set()
    for value in candidates:
        candidate = unescape(value).replace("\\/", "/").replace("\\u0026", "&")
        if not is_direct_media_url(candidate):
            continue
        key = candidate
        if key not in seen:
            seen.add(key)
            found.append(candidate)
    return found


def extract_image_urls_from_html(page_url, html, limit=30):
    """提取商品页/gallery/carousel 的图片列表，按页面顺序去重。"""
    source = html or ""
    candidates = []

    def add(value, score=0, source_name="unknown"):
        full = _clean_extracted_image_url(page_url, value)
        if not full:
            return
        low = full.lower()
        if any(x in low for x in [
            "logo", "icon", "sprite", "banner", "tracking", "1x1", "pixel",
            "noimage", "avatar", "favicon", "loading", "button", "btn_", "/btn",
            "review", "coupon", "ranking", "rank", "recommend", "event",
        ]):
            return
        path = unquote(urlparse(full).path or "").lower()
        if not any(path.endswith(ext) for ext in IMAGE_EXTS):
            return
        if score < 45 and ("r10s.jp" in low or "/cabinet/" in path):
            score = 45
        candidates.append((len(candidates), score, full, normalize_extracted_image_url(full), source_name))

    meta_patterns = [
        r'<meta[^>]+property=["\']og:image(?::url)?["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+property=["\']og:image(?::url)?["\']',
        r'<meta[^>]+name=["\']twitter:image(?::src)?["\'][^>]+content=["\']([^"\']+)["\']',
        r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+name=["\']twitter:image(?::src)?["\']',
        r'<link[^>]+rel=["\']image_src["\'][^>]+href=["\']([^"\']+)["\']',
    ]
    for pat in meta_patterns:
        for match in re.finditer(pat, source, flags=re.I | re.S):
            add(match.group(1), 100, "og:image")

    def add_json_images(value, score=95, source_name="json-ld"):
        if isinstance(value, str):
            add(value, score, source_name)
        elif isinstance(value, list):
            for item in value:
                add_json_images(item, score, source_name)
        elif isinstance(value, dict):
            for key in ("url", "contentUrl", "image", "images", "imageUrl", "thumbnail", "thumbnailUrl"):
                if key in value:
                    add_json_images(value.get(key), score, source_name)

    for script_match in re.finditer(
        r'<script[^>]+type=["\']application/ld\+json["\'][^>]*>(.*?)</script>',
        source,
        flags=re.I | re.S,
    ):
        raw_json = unescape(script_match.group(1)).strip()
        try:
            payload = json.loads(raw_json)
        except Exception:
            continue
        add_json_images(payload, 95)

    # JSON-LD、Lemon8、Rakuten 等内嵌状态、gallery/carousel 常见字段。
    structured_patterns = [
        r'"(?:image|imageUrl|image_url|mainImage|main_image|display_url|thumbnail_url)"\s*:\s*"([^"\\]*(?:\\.[^"\\]*)*)"',
        r'"(?:images|imageList|image_list|gallery|carousel)"\s*:\s*\[(.*?)\]',
    ]
    for match in re.finditer(structured_patterns[0], source, flags=re.I | re.S):
        add(match.group(1), 90, "json-field")
    for match in re.finditer(structured_patterns[1], source, flags=re.I | re.S):
        for url_match in re.finditer(r'"((?:https?:)?\\?/\\?/[^"]+|/[^"]+\.(?:jpe?g|png|webp)(?:\?[^"]*)?)"', match.group(1), flags=re.I):
            add(url_match.group(1), 90, "json-array")

    # 保留 img 标签上下文，以识别 product/gallery/carousel 主图，过滤页面装饰图。
    for tag_match in re.finditer(r"<img\b[^>]*>", source, flags=re.I | re.S):
        tag = tag_match.group(0)
        context = (source[max(0, tag_match.start() - 600):min(len(source), tag_match.end() + 600)] + tag).lower()
        score = 20
        if any(x in context for x in [
            "product", "goods", "item", "gallery", "carousel", "main", "rakuten", "yahoo", "plaza",
            "itemdescription", "description", "商品説明", "スマホ商品説明", "sp_itemdescription",
        ]):
            score += 45
        size_match = re.search(r'(?:width|height)=["\']?(\d{2,4})', context)
        if size_match and int(size_match.group(1)) >= 300:
            score += 20
        for attr_match in re.finditer(
            r'(?:src|data-src|data-original|data-lazy-src|data-zoom-image|data-main-image|data-image|data-url|data-img)=["\']([^"\']+)["\']',
            tag,
            flags=re.I,
        ):
            add(attr_match.group(1), score, "img-attr")
        for srcset_match in re.finditer(r'(?:srcset|data-srcset)=["\']([^"\']+)["\']', tag, flags=re.I):
            for part in srcset_match.group(1).split(","):
                add(part.strip().split(" ")[0], score, "srcset")

    # 最后兜底页面中的图片直链；要求 URL 本身带商品图片特征。
    for match in re.finditer(r'(https?://[^"\'<>\s]+\.(?:jpg|jpeg|png|webp)(?:\?[^"\'<>\s]*)?)', source, flags=re.I):
        url = match.group(1)
        low = url.lower()
        score = 45 if any(x in low for x in ["product", "goods", "item", "gallery", "carousel", "cabinet", "rakuten", "yahoo"]) else 10
        add(url, score, "direct-url")

    best_by_key = {}
    for order, score, url, normalized_url, source_name in candidates:
        key = _image_url_dedup_key(url)
        previous = best_by_key.get(key)
        if previous is None or score > previous[1]:
            best_by_key[key] = (order, score, url, normalized_url, source_name)

    selected = [item for item in best_by_key.values() if item[1] >= 40]
    if not selected and best_by_key:
        selected = [max(best_by_key.values(), key=lambda item: item[1])]
    selected.sort(key=lambda item: item[0])
    selected = selected[:max(1, int(limit or 30))]
    logging.info("商品页图片提取 raw_count=%s normalized_count=%s page=%s", len(candidates), len(best_by_key), page_url)
    for index, item in enumerate(selected, 1):
        logging.info("商品页图片候选 index=%s source=%s url=%s normalized_url=%s", index, item[4], item[2], item[3])
    return [item[2] for item in selected]


def extract_image_url_from_html(page_url, html):
    """兼容旧调用：返回图片列表中的第一张。"""
    urls = extract_image_urls_from_html(page_url, html, limit=1)
    return urls[0] if urls else ""


def extract_image_urls_from_page(page_url, limit=30):
    headers = request_headers(page_url)
    res = requests.get(page_url, headers=headers, timeout=30)
    res.raise_for_status()
    return extract_image_urls_from_html(page_url, res.text[:1600000], limit=limit)


def download_direct_image(url, output_path):
    return download_direct_media(url, output_path, expected_kind="图片")


def download_image_from_page(page_url, output_path):
    headers = request_headers(page_url)
    res = requests.get(page_url, headers=headers, timeout=30)
    res.raise_for_status()
    html = res.text[:800000]
    img_url = extract_image_url_from_html(page_url, html)
    if not img_url:
        raise RuntimeError("网页里没有识别到 og:image / twitter:image / JSON-LD image")
    logging.info("网页主图识别成功：%s", img_url)
    download_direct_image(img_url, output_path)


def download_instagram_image_with_ytdlp(url, output_path, task_dir):
    original_url = str(url or "").strip()
    url = normalize_instagram_url(original_url)
    tmp_dir = os.path.join(task_dir, "ig_download")
    os.makedirs(tmp_dir, exist_ok=True)
    try:
        version_proc = subprocess.run([sys.executable, "-m", "yt_dlp", "--version"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, timeout=10)
        yt_dlp_version = (version_proc.stdout or version_proc.stderr or "unknown").strip()
    except Exception as exc:
        yt_dlp_version = f"unknown ({exc})"
    logging.info("Instagram original_url=%s normalized_url=%s yt_dlp_version=%s", original_url, url, yt_dlp_version)

    def clean_tmp():
        for root, _, files in os.walk(tmp_dir):
            for f in files:
                fp = os.path.join(root, f)
                if os.path.isfile(fp):
                    try:
                        os.remove(fp)
                    except Exception:
                        pass

    def collect_images():
        candidates = []
        for root, _, files in os.walk(tmp_dir):
            for f in files:
                ext = os.path.splitext(f)[1].lower()
                fp = os.path.join(root, f)
                if ext in IMAGE_EXTS and os.path.isfile(fp) and os.path.getsize(fp) > 0:
                    candidates.append(fp)
        candidates.sort()
        return candidates

    def make_base_cmd(cookie_browser=""):
        cmd = [
            sys.executable, "-m", "yt_dlp",
            "--no-update",
            "--skip-unavailable-fragments",
            "--no-abort-on-unavailable-fragment",
            "--yes-playlist",
            "--retries", "3",
            "--fragment-retries", "3",
            "--user-agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/126 Safari/537.36",
            "-o", os.path.join(tmp_dir, "source_%(playlist_index)03d_%(id)s.%(ext)s"),
        ]
        configured, cookie_file, usable = instagram_cookie_file_args()
        if usable:
            cmd += ["--cookies", cookie_file]
            logging.info("Instagram yt-dlp cookies=file:%s", cookie_file)
            return cmd
        browser = "" if configured else (cookie_browser or YT_DLP_COOKIES_FROM_BROWSER)
        if browser:
            cmd += ["--cookies-from-browser", browser]
            logging.info("Instagram yt-dlp cookies=browser:%s", browser)
        else:
            logging.info("Instagram yt-dlp cookies=none")
        return cmd

    def try_ytdlp(cookie_browser=""):
        attempts = []
        base = make_base_cmd(cookie_browser)
        attempts.append(base + [url])
        attempts.append(base + ["--write-thumbnail", "--skip-download", "--convert-thumbnails", "jpg", url])

        last = ""
        for i, cmd in enumerate(attempts, 1):
            clean_tmp()
            try:
                run_cmd_no_capture(cmd, f"Instagram 图片下载失败，第 {i} 次尝试失败")
            except Exception as e:
                last = str(e)
                logging.warning("Instagram 第 %s 次下载尝试失败%s：%s", i, f"（cookies={cookie_browser}）" if cookie_browser else "", e)

            candidates = collect_images()
            if candidates:
                chosen = candidates[0]
                shutil.copy2(chosen, output_path)
                logging.info("Instagram detected_media_count=%s downloaded_media_count=%s error_detail= 图片下载成功：%s", len(candidates), len(candidates), chosen)
                return True, ""
        return False, last

    def try_instagram_page_og_image():
        try:
            headers = request_headers(url)
            headers.update({
                "Accept-Language": "ja,en-US;q=0.9,en;q=0.8,zh-CN;q=0.7,zh;q=0.6",
                "Sec-Fetch-Site": "none",
                "Sec-Fetch-Mode": "navigate",
            })
            res = requests.get(url, headers=headers, timeout=30)
            res.raise_for_status()
            html = res.text[:1200000]
            media_urls = extract_instagram_media_urls_from_html(html)
            img_url = next((value for value in media_urls if any(urlsplit(value).path.lower().endswith(ext) for ext in IMAGE_EXTS)), "")
            if not img_url:
                return False, "Instagram 页面里没有识别到 display_url/thumbnail_src/sidecar 图片"
            logging.info("Instagram 网页备用解析成功：detected_media_count=%s downloaded_media_count=1 url=%s", len(media_urls), img_url)
            download_direct_image(img_url, output_path)
            return True, ""
        except Exception as e:
            return False, str(e)

    ok, last_error = try_ytdlp("")
    if ok:
        return

    if "IG_COOKIE_FILE" not in os.environ and AUTO_TRY_BROWSER_COOKIES_FOR_INSTAGRAM and not YT_DLP_COOKIES_FROM_BROWSER:
        for browser in AUTO_COOKIE_BROWSERS:
            logging.info("Instagram 普通下载为 0 items，尝试使用浏览器 cookies：%s", browser)
            ok, err = try_ytdlp(browser)
            if ok:
                return
            last_error = err or last_error

    ok, og_err = try_instagram_page_og_image()
    if ok:
        return

    logging.error(
        "Instagram original_url=%s normalized_url=%s detected_media_count=0 downloaded_media_count=0 yt_dlp_version=%s error_detail=yt-dlp:%s; fallback:%s",
        original_url, url, yt_dlp_version, last_error, og_err,
    )
    raise RuntimeError(
        "Instagram 未返回完整carousel图片，建议配置IG_COOKIE_FILE cookies.txt后重试。"
        " Instagram 没有下载到图片文件。建议：1）更新 yt-dlp：python -m pip install -U yt-dlp；"
        f"2）{instagram_error_hint(last_error)} 3）也可以直接把图片保存到 上传图片 文件夹让程序加水印。"
        f"最后错误：yt-dlp={last_error}; og_image={og_err}"
    )


def download_image(url, output_path, task_dir=None):
    u = (url or "").lower()
    if is_direct_image_url(url):
        return download_direct_image(url, output_path)
    if "instagram.com" in u:
        if not task_dir:
            task_dir = os.path.dirname(output_path)
        return download_instagram_image_with_ytdlp(url, output_path, task_dir)
    return download_image_from_page(url, output_path)


def load_font(size):
    candidates = []
    try:
        candidates.extend(FONT_CANDIDATES)
    except Exception:
        pass
    if FONT_PATH:
        candidates.append(FONT_PATH)
    candidates.extend([
        r"C:\Windows\Fonts\YuGothB.ttc",
        r"C:\Windows\Fonts\meiryob.ttc",
        r"C:\Windows\Fonts\meiryo.ttc",
        "arial.ttf",
    ])

    seen = set()
    for fp in candidates:
        if not fp or fp in seen:
            continue
        seen.add(fp)
        try:
            if os.path.exists(fp) or fp.lower().endswith('.ttf') or fp.lower().endswith('.ttc'):
                return ImageFont.truetype(fp, size=size)
        except Exception:
            continue
    return ImageFont.load_default()


def crop_square_cover(img, size=IMAGE_OUTPUT_SIZE):
    img = ImageOps.exif_transpose(img).convert("RGB")
    w, h = img.size
    side = min(w, h)
    left = (w - side) // 2
    top = (h - side) // 2
    img = img.crop((left, top, left + side, top + side))
    img = img.resize((size, size), Image.Resampling.LANCZOS)
    return img


def fit_square_with_blurred_background(img, size=IMAGE_OUTPUT_SIZE):
    """完整保留主体，用模糊背景补成 1:1，不裁切人物或商品。"""
    img = ImageOps.exif_transpose(img).convert("RGB")
    if img.width == img.height:
        return img.resize((size, size), Image.Resampling.LANCZOS)
    background = ImageOps.fit(img, (size, size), method=Image.Resampling.LANCZOS)
    background = background.filter(ImageFilter.GaussianBlur(max(12, size // 28)))
    background = ImageEnhance.Brightness(background).enhance(0.78)
    foreground = img.copy()
    foreground.thumbnail((int(size * 0.94), int(size * 0.94)), Image.Resampling.LANCZOS)
    left = (size - foreground.width) // 2
    top = (size - foreground.height) // 2
    background.paste(foreground, (left, top))
    return background


def image_info(path):
    with Image.open(path) as img:
        return {
            "size_mb": file_size_mb(path),
            "resolution": f"{img.width}x{img.height}",
            "format": img.format or "",
        }


def remove_existing_watermark_soft(img, position=REMOVE_WATERMARK_POSITION):
    """轻度弱化角落小水印。不是 AI 去水印，复杂背景不保证完美。"""
    img = img.convert("RGB")
    w, h = img.size
    rw = int(w * REMOVE_WATERMARK_RATIO[0])
    rh = int(h * REMOVE_WATERMARK_RATIO[1])
    margin = int(min(w, h) * 0.02)

    if position == "bottom_left":
        box = (margin, h - rh - margin, margin + rw, h - margin)
    elif position == "top_right":
        box = (w - rw - margin, margin, w - margin, margin + rh)
    elif position == "top_left":
        box = (margin, margin, margin + rw, margin + rh)
    else:
        box = (w - rw - margin, h - rh - margin, w - margin, h - margin)

    region = img.crop(box)
    blurred = region.filter(ImageFilter.GaussianBlur(radius=8))
    blended = Image.blend(region, blurred, 0.72)
    img.paste(blended, box)
    return img


def get_text_bbox(text, font):
    dummy = Image.new("RGB", (10, 10), "white")
    draw = ImageDraw.Draw(dummy)
    bbox = draw.textbbox((0, 0), text, font=font)
    return bbox[2] - bbox[0], bbox[3] - bbox[1]


def _region_metrics(arr, x, y, w, h):
    H, W = arr.shape[:2]
    x = max(0, min(int(x), W - 1))
    y = max(0, min(int(y), H - 1))
    x2 = max(x + 1, min(W, int(x + w)))
    y2 = max(y + 1, min(H, int(y + h)))
    region = arr[y:y2, x:x2, :]
    if region.size == 0:
        return 255.0, 999.0, 999.0
    # 亮度
    lum = region[:, :, 0] * 0.299 + region[:, :, 1] * 0.587 + region[:, :, 2] * 0.114
    brightness = float(lum.mean())
    contrast = float(lum.std())
    # 边缘复杂度：越复杂，越容易被背景吃掉
    gy, gx = np.gradient(lum)
    edge = float(np.mean(np.abs(gx) + np.abs(gy)))
    return brightness, contrast, edge


def choose_watermark_style_and_position(img, text, font, forbidden_boxes=None):
    """
    图片水印五宫格防盗版：
    - 把图片横向、纵向都分成 5 份；
    - 优先放在第 2 / 第 4 区域；
    - 避免太正中，避免太边角；
    - 第一个水印和第二个水印尽量分开；
    - 仅影响图片，视频水印逻辑不变。
    """
    forbidden_boxes = forbidden_boxes or []
    tw, th = get_text_bbox(text, font)
    margin = max(24, int(min(img.width, img.height) * IMAGE_WATERMARK_EDGE_MARGIN_RATIO)) + IMAGE_WATERMARK_EXTRA_SAFE_MARGIN

    # 横纵各分 5 份，取第 2 和第 4 区域
    xs = [
        int(img.width * 0.20 - tw * 0.50),
        int(img.width * 0.40 - tw * 0.50),
        int(img.width * 0.60 - tw * 0.50),
        int(img.width * 0.80 - tw * 0.50),
    ]
    ys = [
        int(img.height * 0.20 - th * 0.50),
        int(img.height * 0.40 - th * 0.50),
        int(img.height * 0.60 - th * 0.50),
        int(img.height * 0.80 - th * 0.50),
    ]

    # 重点：2区和4区，不用正中心
    candidates = [
        ("左上2区", xs[0], ys[0]),
        ("右上4区", xs[3], ys[0]),
        ("左中2区", xs[0], ys[1]),
        ("右中4区", xs[3], ys[1]),
        ("左下2区", xs[0], ys[3]),
        ("右下4区", xs[3], ys[3]),

        ("中左2区", xs[1], ys[0]),
        ("中右4区", xs[2], ys[0]),
        ("中左下2区", xs[1], ys[3]),
        ("中右下4区", xs[2], ys[3]),

        # 备用：靠中但不正中
        ("偏左中", xs[1], ys[1]),
        ("偏右中", xs[2], ys[2]),
        ("偏左下", xs[1], ys[2]),
        ("偏右上", xs[2], ys[1]),
    ]

    arr = np.asarray(img.convert("RGB"), dtype=np.float32)
    scored = []

    for name, x, y in candidates:
        x = max(margin, min(int(x), img.width - tw - margin))
        y = max(margin, min(int(y), img.height - th - margin))

        bx = x - margin // 2
        by = y - margin // 2
        bw = tw + margin
        bh = th + margin

        brightness, contrast, edge = _region_metrics(arr, bx, by, bw, bh)

        # 背景越复杂，分越高；分越低越优先
        score = contrast * 0.55 + edge * 1.6 + abs(brightness - 160) * 0.08

        # 不要太正中
        wcx = x + tw / 2
        wcy = y + th / 2
        center_dist = ((wcx - img.width / 2) ** 2 + (wcy - img.height / 2) ** 2) ** 0.5
        if center_dist < min(img.width, img.height) * 0.16:
            score += 180

        # 第二个水印避开第一个
        cur_box = (x, y, x + tw, y + th)
        for fb in forbidden_boxes:
            fx1, fy1, fx2, fy2 = fb
            ix1, iy1 = max(cur_box[0], fx1), max(cur_box[1], fy1)
            ix2, iy2 = min(cur_box[2], fx2), min(cur_box[3], fy2)

            if ix2 > ix1 and iy2 > iy1:
                score += 9999

            fc_x, fc_y = (fx1 + fx2) / 2, (fy1 + fy2) / 2
            dist = ((wcx - fc_x) ** 2 + (wcy - fc_y) ** 2) ** 0.5
            min_dist = min(img.width, img.height) * 0.34
            if dist < min_dist:
                score += (min_dist - dist) * 1.4 + 200

        scored.append((score, name, x, y, brightness, contrast, edge))

    scored.sort(key=lambda t: t[0])
    top = scored[:5] if len(scored) >= 5 else scored

    if IMAGE_WATERMARK_RANDOM and len(top) > 1:
        weights = []
        worst = max(t[0] for t in top) + 1
        for t in top:
            weights.append(max(1.0, worst - t[0]))
        chosen = random.choices(top, weights=weights, k=1)[0]
    else:
        chosen = top[0]

    _, name, x, y, brightness, contrast, edge = chosen

    sample_x = max(0, x - margin // 2)
    sample_y = max(0, y - margin // 2)
    sample_w = min(img.width - sample_x, tw + margin)
    sample_h = min(img.height - sample_y, th + margin)
    sample = arr[sample_y:sample_y + sample_h, sample_x:sample_x + sample_w, :]
    mean_r, mean_g, mean_b = sample.mean(axis=(0, 1)) if sample.size else (brightness, brightness, brightness)
    is_soft_pink = brightness >= 155 and mean_r > mean_g + 10 and mean_r > mean_b + 4

    opacity = random.randint(96, 122)

    if brightness < 142:
        text_color = (245, 238, 224, opacity)
        stroke_color = (86, 76, 68, max(24, int(opacity * 0.28)))
        shadow_color = (30, 26, 24, max(16, int(opacity * 0.18)))
    elif is_soft_pink:
        text_color = (103, 86, 82, max(88, int(opacity * 0.92)))
        stroke_color = (246, 235, 224, max(20, int(opacity * 0.24)))
        shadow_color = (82, 65, 62, max(14, int(opacity * 0.16)))
    else:
        text_color = (88, 82, 76, max(86, int(opacity * 0.90)))
        stroke_color = (245, 238, 226, max(20, int(opacity * 0.24)))
        shadow_color = (70, 61, 56, max(14, int(opacity * 0.16)))

    if IMAGE_WATERMARK_RANDOM:
        jitter = max(4, int(min(img.width, img.height) * 0.018))
        x = max(margin, min(img.width - tw - margin, x + random.randint(-jitter, jitter)))
        y = max(margin, min(img.height - th - margin, y + random.randint(-jitter, jitter)))
        angle = random.randint(-IMAGE_WATERMARK_ANGLE_RANGE, IMAGE_WATERMARK_ANGLE_RANGE)
    else:
        angle = 0

    logging.info(
        "图片水印五等分位置：%s x=%s y=%s brightness=%.1f rgb=(%.1f,%.1f,%.1f) contrast=%.1f edge=%.1f angle=%s opacity=%s",
        name, x, y, brightness, mean_r, mean_g, mean_b, contrast, edge, angle, opacity
    )

    return x, y, text_color, stroke_color, shadow_color, angle


def get_image_watermark_metrics(width, height):
    font_size = max(34, min(72, int(min(width, height) * 0.045)))
    stroke_width = max(2, int(font_size * 0.08))
    shadow_offset = max(1, int(font_size * 0.05))
    return font_size, stroke_width, shadow_offset


def _draw_text_with_soft_outline(
    draw, xy, text, font, fill, stroke_fill, shadow_fill, stroke_width, shadow_offset
):
    x, y = xy
    draw.text((x + shadow_offset, y + shadow_offset), text, font=font, fill=shadow_fill)
    draw.text(
        (x, y),
        text,
        font=font,
        fill=fill,
        stroke_width=stroke_width,
        stroke_fill=stroke_fill,
    )


def draw_smart_watermark(img, text):
    if not text:
        return img

    img = img.convert("RGBA")
    draw_text = watermark_draw_text(text)
    font_size, stroke_width, shadow_offset = get_image_watermark_metrics(img.width, img.height)
    font = load_font(font_size)
    tw, th = get_text_bbox(draw_text, font)
    count = max(1, int(IMAGE_WATERMARK_COUNT))

    wm_layer = Image.new("RGBA", img.size, (255, 255, 255, 0))
    forbidden_boxes = []

    for i in range(count):
        if SMART_IMAGE_WATERMARK:
            x, y, text_color, stroke_color, shadow_color, angle = choose_watermark_style_and_position(
                img.convert("RGB"), draw_text, font, forbidden_boxes=forbidden_boxes
            )
        else:
            x = (img.width - tw) // 2
            y = int(img.height * (0.78 if i == 0 else 0.38)) - th // 2
            text_color = (255, 255, 255, 95)
            stroke_color = (40, 40, 40, 58)
            shadow_color = (0, 0, 0, 35)
            angle = 0

        # 第二个水印再淡一点，避免影响观看。
        if i >= 1:
            text_color = (*text_color[:3], max(45, int(text_color[3] * 0.82)))
            stroke_color = (*stroke_color[:3], max(28, int(stroke_color[3] * 0.78)))
            shadow_color = (*shadow_color[:3], max(18, int(shadow_color[3] * 0.72)))

        if angle == 0:
            d = ImageDraw.Draw(wm_layer)
            _draw_text_with_soft_outline(
                d, (x, y), draw_text, font, text_color, stroke_color, shadow_color,
                stroke_width, shadow_offset
            )
            forbidden_boxes.append((x - 40, y - 40, x + tw + 40, y + th + 40))
        else:
            pad = max(24, stroke_width + shadow_offset + 8)
            tmp = Image.new("RGBA", (tw + pad * 2, th + pad * 2), (255, 255, 255, 0))
            d = ImageDraw.Draw(tmp)
            _draw_text_with_soft_outline(
                d, (pad, pad), draw_text, font, text_color, stroke_color, shadow_color,
                stroke_width, shadow_offset
            )
            tmp = tmp.rotate(angle, expand=True, resample=Image.Resampling.BICUBIC)
            safe = IMAGE_WATERMARK_EXTRA_SAFE_MARGIN
            px = max(safe, min(img.width - tmp.width - safe, int(x - pad)))
            py = max(safe, min(img.height - tmp.height - safe, int(y - pad)))
            wm_layer.alpha_composite(tmp, (px, py))
            forbidden_boxes.append((px - 40, py - 40, px + tmp.width + 40, py + tmp.height + 40))

    return Image.alpha_composite(img, wm_layer).convert("RGB")


SELFIE_ZHAOCAIMAO_FONT_SIZE = 60
SELFIE_CHIBAKANNA_FONT_SIZE = int(SELFIE_ZHAOCAIMAO_FONT_SIZE * 1.25 * 0.75)
SELFIE_WATERMARK_ANGLE = 25

def get_fixed_selfie_watermark_font_size(text):
    return SELFIE_CHIBAKANNA_FONT_SIZE if "chibakanna" in str(text or "").lower() else SELFIE_ZHAOCAIMAO_FONT_SIZE

def load_fixed_selfie_watermark_font(text, size):
    if "chibakanna" in str(text or "").lower():
        return load_font(size)
    bold_candidates = [
        os.path.join(PROJECT_FONTS_DIR, "MPLUSRounded1c-ExtraBold.ttf"),
        os.path.join(PROJECT_FONTS_DIR, "MPLUSRounded1c-Bold.ttf"),
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\Dengb.ttf",
        r"C:\Windows\Fonts\Deng.ttf",
        r"C:\Windows\Fonts\simhei.ttf",
    ]
    for fp in bold_candidates:
        try:
            if os.path.exists(fp):
                return ImageFont.truetype(fp, size=size)
        except Exception:
            continue
    return load_font(size)

def draw_fixed_selfie_watermark(img, text):
    if not text:
        return img.convert("RGB")

    base = img.convert("RGBA")
    draw_text = watermark_draw_text(text)
    font_size = get_fixed_selfie_watermark_font_size(text)
    font = load_fixed_selfie_watermark_font(text, font_size)
    tw, th = get_text_bbox(draw_text, font)

    pad = max(12, int(font_size * 0.35))
    text_layer = Image.new("RGBA", (tw + pad * 2, th + pad * 2), (255, 255, 255, 0))
    draw = ImageDraw.Draw(text_layer)
    draw.text((pad, pad), draw_text, font=font, fill=(255, 255, 255, 255))
    rotated = text_layer.rotate(SELFIE_WATERMARK_ANGLE, expand=True, resample=Image.Resampling.BICUBIC)

    positions = [
        (int(base.width * 0.12), int(base.height * 0.18)),
        (
            int(base.width - rotated.width - base.width * 0.12),
            int(base.height - rotated.height - base.height * 0.18),
        ),
    ]
    for x, y in positions:
        safe = IMAGE_WATERMARK_EXTRA_SAFE_MARGIN
        x = max(safe, min(base.width - rotated.width - safe, x))
        y = max(safe, min(base.height - rotated.height - safe, y))
        base.alpha_composite(rotated, (x, y))
    return base.convert("RGB")


def apply_cream_color_grade(img):
    """轻微奶油/日杂感：只做小幅度，不做夸张滤镜。"""
    if not ENABLE_CREAM_COLOR_GRADE:
        return img.convert("RGB")
    img = img.convert("RGB")
    img = ImageEnhance.Brightness(img).enhance(CREAM_BRIGHTNESS)
    img = ImageEnhance.Contrast(img).enhance(CREAM_CONTRAST)
    img = ImageEnhance.Color(img).enhance(CREAM_COLOR)
    img = ImageEnhance.Sharpness(img).enhance(CREAM_SHARPNESS)
    overlay = Image.new("RGB", img.size, (255, 246, 226))
    img = Image.blend(img, overlay, 0.035)
    return img


def split_title_lines(text, max_chars=13, max_lines=2):
    text = re.sub(r"\s+", "", str(text or "").strip())
    text = text[:max_chars * max_lines]
    lines = []
    while text and len(lines) < max_lines:
        lines.append(text[:max_chars])
        text = text[max_chars:]
    return lines or ["今日のかわいい発見"]


def make_xiaohongshu_cover(input_image, output_image, product_name, title_text="", watermark_text="@chibakanna"):
    """用图片/视频帧生成一张醒目的小红书封面主图。"""
    with Image.open(input_image) as img:
        base = crop_square_cover(img, COVER_SIZE)
        base = apply_cream_color_grade(base)
        canvas = Image.new("RGB", (COVER_SIZE, COVER_SIZE), (255, 249, 238))
        photo = base.resize((int(COVER_SIZE * 0.88), int(COVER_SIZE * 0.88)), Image.Resampling.LANCZOS)
        px = (COVER_SIZE - photo.width) // 2
        py = int(COVER_SIZE * 0.10)
        canvas.paste(photo, (px, py))
        overlay = Image.new("RGBA", canvas.size, (255, 255, 255, 0))
        d = ImageDraw.Draw(overlay)
        title = product_name or title_text or "今日のかわいい発見"
        title_font = load_font(56)
        sub_font = load_font(28)
        lines = split_title_lines(title, max_chars=12, max_lines=2)
        box_h = 94 + (len(lines)-1)*62
        d.rounded_rectangle((52, 42, COVER_SIZE-52, 42+box_h), radius=34, fill=(255,255,255,212), outline=(255,182,196,135), width=3)
        y = 58
        for line in lines:
            tw, th = get_text_bbox(line, title_font)
            x = (COVER_SIZE - tw) // 2
            for dx,dy in [(-2,0),(2,0),(0,-2),(0,2),(-1,-1),(1,1)]:
                d.text((x+dx,y+dy), line, font=title_font, fill=(255,255,255,230))
            d.text((x,y), line, font=title_font, fill=(218,76,112,235))
            y += 62
        # v22：去掉“自动生成”等底部字样，封面更像普通小红书商品图。
        canvas = Image.alpha_composite(canvas.convert("RGBA"), overlay).convert("RGB")
        if watermark_text:
            old_count = globals().get("IMAGE_WATERMARK_COUNT", 2)
            globals()["IMAGE_WATERMARK_COUNT"] = 1
            try:
                canvas = draw_smart_watermark(canvas, watermark_text)
            finally:
                globals()["IMAGE_WATERMARK_COUNT"] = old_count
        os.makedirs(os.path.dirname(output_image), exist_ok=True)
        canvas.save(output_image, format="JPEG", quality=IMAGE_JPEG_QUALITY, optimize=True, progressive=True)


def extract_video_frame(video_path, output_image, seconds=None):
    """抽取视频中前段偏后的帧，作为封面原料。"""
    try:
        info = ffprobe_info(video_path)
        duration = float(info.get("duration") or 0)
    except Exception:
        duration = 0
    if seconds is None:
        if duration > 12:
            seconds = min(max(duration * 0.18, 2.0), duration - 1)
        elif duration > 3:
            seconds = min(1.5, duration - 0.5)
        else:
            seconds = 0
    os.makedirs(os.path.dirname(output_image), exist_ok=True)
    cmd = ["ffmpeg", "-y", "-ss", str(round(seconds, 2)), "-i", video_path, "-frames:v", "1", "-q:v", "2", output_image]
    run_cmd_no_capture(cmd, "视频封面帧抽取失败")


def fallback_hashtags(product_name, text=""):
    base = ["小红书好物", "日系杂货", "可爱好物", "少女心", "日本购物"]
    combined = f"{product_name} {text}"
    if "护手霜" in combined:
        base = ["护手霜", "手部护理", "可爱包装", "香氛护手霜", "随身好物"] + base
    if "扭蛋" in combined or "盲盒" in combined:
        base = ["扭蛋", "盲盒", "日本扭蛋", "可爱挂件", "收藏分享"] + base
    if "宝可梦" in combined or "Pokemon" in combined:
        base = ["宝可梦", "Pokemon", "日本限定", "动漫周边"] + base
    out = []
    for x in base:
        if x not in out:
            out.append(x)
    return " ".join("#" + x for x in out[:5])


def deepseek_hashtags(product_name, text=""):
    if not ENABLE_HASHTAGS:
        return ""
    if not DEEPSEEK_API_KEY:
        return fallback_hashtags(product_name, text)
    url_api = "https://api.deepseek.com/v1/chat/completions"
    data = {
        "model": "deepseek-chat",
        "messages": [
            {"role": "system", "content": "你是小红书运营助手。根据商品和内容生成最多5个高相关、高流量、小红书风格话题标签。只输出简体中文标签，用空格分隔，每个标签以#开头，不要解释。"},
            {"role": "user", "content": f"商品名：{product_name}\n内容：{str(text)[:1000]}"},
        ],
        "temperature": 0.5,
    }
    headers = {"Authorization": f"Bearer {DEEPSEEK_API_KEY}", "Content-Type": "application/json"}
    try:
        res = requests.post(url_api, headers=headers, json=data, timeout=30)
        res.raise_for_status()
        content = simple_to_simplified(res.json()["choices"][0]["message"]["content"].strip())
        tags = [x if x.startswith("#") else "#" + x for x in re.split(r"\s+", content) if x.strip()]
        return " ".join(tags[:5]) or fallback_hashtags(product_name, text)
    except Exception as e:
        logging.warning("DeepSeek hashtags 生成失败，使用本地兜底：%s", e)
        return fallback_hashtags(product_name, text)


def write_hashtag_file(out_dir, product_name, source_text):
    os.makedirs(out_dir, exist_ok=True)
    hashtags = deepseek_hashtags(product_name, source_text)
    path = os.path.join(out_dir, f"{safe_filename(product_name, 40, '商品')}_hashtags.txt")
    with open(path, "w", encoding="utf-8") as f:
        f.write(hashtags)
    return path


def write_publish_copy_file(out_dir, base_name, product_name, body_text="", source_text=""):
    """给上货人员用的一个文件：标题/正文/话题合并，打开即可全选复制。"""
    os.makedirs(out_dir, exist_ok=True)
    hashtags = deepseek_hashtags(product_name, source_text or body_text or product_name) if ENABLE_HASHTAGS else ""
    title = f"{product_name}也太可爱了吧"
    body = str(body_text or "").strip()
    if not body:
        body = f"这个{product_name}真的很适合日常种草，包装可爱，拍照也很出片。"
    path = os.path.join(out_dir, f"{base_name}_文案.txt")
    with open(path, "w", encoding="utf-8") as f:
        f.write("标题：\n")
        f.write(title.strip() + "\n\n")
        f.write("正文：\n")
        f.write(simple_to_simplified(body).strip() + "\n\n")
        f.write("话题：\n")
        f.write((hashtags or fallback_hashtags(product_name, source_text)).strip() + "\n")
    return path

def save_jpeg_with_size_limit(img, output_image, max_bytes=None):
    os.makedirs(os.path.dirname(output_image), exist_ok=True)
    if not max_bytes:
        img.save(output_image, format="JPEG", quality=IMAGE_JPEG_QUALITY, optimize=True, progressive=True)
        return
    for quality in [IMAGE_JPEG_QUALITY, 95]:
        img.save(output_image, format="JPEG", quality=quality, optimize=True, progressive=True)
        if os.path.getsize(output_image) <= max_bytes:
            return
    logging.warning("自拍图处理版为保证清晰度不再低于95质量，可能仍超过 3MB：%s %.2fMB", output_image, file_size_mb(output_image))


def resize_original_ratio_for_selfie(img, max_width=SELFIE_ORIGINAL_RATIO_MAX_WIDTH):
    img = ImageOps.exif_transpose(img).convert("RGB")
    if img.width <= max_width:
        return img
    new_h = max(1, int(round(img.height * (max_width / img.width))))
    return img.resize((max_width, new_h), Image.Resampling.LANCZOS)


def process_image(
    input_image, output_image, watermark_text, remove_existing_wm=False, variant="1比1",
    selfie_fixed_watermark=False, selfie_original_ratio_resize=False, max_output_bytes=None
):
    with Image.open(input_image) as img:
        if variant == "原图比例":
            if selfie_original_ratio_resize:
                out = resize_original_ratio_for_selfie(img)
            else:
                out = ImageOps.exif_transpose(img).convert("RGB")
        elif variant == "1比1完整入框":
            out = fit_square_with_blurred_background(img, IMAGE_OUTPUT_SIZE)
        else:
            out = crop_square_cover(img, IMAGE_OUTPUT_SIZE)
        out = apply_cream_color_grade(out)
        if remove_existing_wm:
            out = remove_existing_watermark_soft(out)
        if selfie_fixed_watermark:
            out = draw_fixed_selfie_watermark(out, watermark_text)
        else:
            out = draw_smart_watermark(out, watermark_text)
        save_jpeg_with_size_limit(out, output_image, max_bytes=max_output_bytes)
    if not os.path.exists(output_image):
        raise RuntimeError("图片生成后文件不存在")


# ============================================================
# Excel 行处理
# ============================================================
def should_process(status, force_reprocess):
    status = str(status or "").strip()
    force_reprocess = str(force_reprocess or "").strip().lower()
    if force_reprocess in ["yes", "y", "true", "1", "重新处理", "是"]:
        return True
    return (not status) or status in ["未处理", "失败"]


def init_common_row(ws, row, header_map, seq_counter, source_key):
    seq = get_cell(ws, row, header_map, "seq")
    if not seq:
        set_cell(ws, row, header_map, "seq", seq_counter)
        seq_counter += 1
    task_id = get_cell(ws, row, header_map, "task_id")
    if not task_id:
        task_id = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{md5_short(source_key, 6)}"
        set_cell(ws, row, header_map, "task_id", task_id)
    set_cell(ws, row, header_map, "content_hash", md5_short(source_key, 12))
    set_cell(ws, row, header_map, "日期", get_cell(ws, row, header_map, "日期") or date_for_excel())
    set_cell(ws, row, header_map, "处理状态", "处理中")
    set_cell(ws, row, header_map, "失败原因", "")
    set_cell(ws, row, header_map, "Excel录入时间", get_cell(ws, row, header_map, "Excel录入时间") or now_str())
    return task_id, seq_counter


def process_video_row(ws, row, header_map, seq_counter, url=None, local_path="", from_watch_folder=False):
    source_key = local_path or url
    task_id, seq_counter = init_common_row(ws, row, header_map, seq_counter, source_key)
    seq_value = get_cell(ws, row, header_map, "seq")
    set_cell(ws, row, header_map, "实际识别类型", "视频")

    crf = get_cell(ws, row, header_map, "crf") or DEFAULT_CRF
    preset = get_cell(ws, row, header_map, "preset") or DEFAULT_PRESET

    task_original_dir = os.path.join(ORIGINAL_VIDEO_DIR, task_id)
    task_info_dir = os.path.join(INFO_DIR, task_id)
    for d in [task_original_dir, task_info_dir]:
        os.makedirs(d, exist_ok=True)

    title = ""
    desc = ""
    uploader = ""
    video_id = ""

    if local_path:
        set_cell(ws, row, header_map, "出处平台", "Local")
        set_cell(ws, row, header_map, "下载方式", "local-copy")
        title = os.path.splitext(os.path.basename(local_path))[0]
    elif is_direct_media_url(url):
        set_cell(ws, row, header_map, "出处平台", "Instagram CDN" if is_instagram_cdn_url(url) else "Direct URL")
        set_cell(ws, row, header_map, "下载方式", "direct-http")
        title = filename_from_url(url)
    else:
        set_cell(ws, row, header_map, "出处平台", get_cell(ws, row, header_map, "出处平台") or detect_platform(url))
        info, _ = fetch_video_metadata(url, task_info_dir)
        title = info.get("title", "") or ""
        desc = info.get("description", "") or ""
        uploader = info.get("uploader", "") or info.get("channel", "") or ""
        video_id = info.get("id", "") or ""
        set_cell(ws, row, header_map, "下载方式", "yt-dlp")
        if info.get("upload_date"):
            upload_date = info.get("upload_date")
            try:
                upload_date = datetime.strptime(upload_date, "%Y%m%d").strftime("%Y-%m-%d")
            except Exception:
                pass
            set_cell(ws, row, header_map, "原发布时间", upload_date)

    set_cell(ws, row, header_map, "标题", title)
    set_cell(ws, row, header_map, "视频作者", uploader)
    set_cell(ws, row, header_map, "视频平台ID", video_id)

    manual_name = get_cell(ws, row, header_map, "商品名")
    product_name = build_video_product_name(manual_name, title=title, desc=desc, url=url, local_path=local_path)
    set_cell(ws, row, header_map, "识别商品名", product_name)

    task_category = get_cell(ws, row, header_map, "任务分类")
    big_category = classify_source("video", local_path, from_watch_folder, task_category)
    if not task_category and "任务分类" in header_map:
        set_cell(ws, row, header_map, "任务分类", "自拍视频" if big_category == "自拍视频" else "线上视频")
    set_cell(ws, row, header_map, "输出大分类", big_category)

    # 文案只生成一个「发布文案」文件，放在 PUBLISH_COPY_TARGET 指定的成品目录里。
    # 原视频目录不再写原文案/中文文案，避免上货人员看到重复文件。
    desc_cn = deepseek_copywriting(desc or title or product_name)
    if "原文案路径" in header_map:
        set_cell(ws, row, header_map, "原文案路径", "")
    if "中文文案路径" in header_map:
        set_cell(ws, row, header_map, "中文文案路径", "")

    original_video_path = os.path.join(task_original_dir, "source.mp4")
    if local_path:
        copy_local_video(local_path, original_video_path)
    else:
        download_video(url, original_video_path)
    set_cell(ws, row, header_map, "原视频路径", original_video_path)

    original_info = ffprobe_info(original_video_path)
    set_cell(ws, row, header_map, "原视频大小", original_info["size_mb"])
    set_cell(ws, row, header_map, "原视频尺寸", original_info["resolution"])
    set_cell(ws, row, header_map, "原视频时长", original_info["duration"])
    set_cell(ws, row, header_map, "原视频fps", original_info["fps"])
    set_cell(ws, row, header_map, "原视频编码", original_info["codec"])

    final_infos = {}
    quality_results = []
    selected_video_wms = get_video_output_watermarks(big_category)
    for key, wm in selected_video_wms:
        sub_folder = wm["video_folder"]
        out_dir = build_final_dir("video", big_category, sub_folder, task_id, product_name)
        os.makedirs(out_dir, exist_ok=True)

        if wm.get("mode") == "copy":
            # 原视频保留一份真原文件，不额外转码，避免损失清晰度。
            out_name = build_output_filename(product_name, wm["video_suffix"], task_id, ".mp4", seq_value)
            out_path = os.path.join(out_dir, out_name)
            shutil.copy2(original_video_path, out_path)
            final_infos[key] = {"path": out_path, "info": ffprobe_info(out_path)}
            set_cell(ws, row, header_map, wm["excel_col_video"], out_path)
            continue

        # 水印版 / 无水印处理版：同时输出 9比16 和 3比4。
        for ratio_label, _, _ in VIDEO_RATIOS:
            ratio_dir = os.path.join(out_dir, ratio_label)
            os.makedirs(ratio_dir, exist_ok=True)
            suffix = f"{wm['video_suffix']}_{ratio_label}"
            out_name = build_output_filename(product_name, suffix, task_id, ".mp4", seq_value)
            out_path = os.path.join(ratio_dir, out_name)
            quality_result = process_video(original_video_path, out_path, wm["text"], crf=crf, preset=preset, ratio_label=ratio_label)
            if quality_result:
                quality_results.append(quality_result)

            info = ffprobe_info(out_path)
            variant_key = f"{key}_{ratio_label}"
            final_infos[variant_key] = {"path": out_path, "info": info}

            excel_col = f"成品视频路径（{suffix}）"
            if excel_col in header_map:
                set_cell(ws, row, header_map, excel_col, out_path)

            # 兼容旧字段：旧字段默认指向 9比16。
            if ratio_label == "9比16":
                final_infos[key] = {"path": out_path, "info": info}
                set_cell(ws, row, header_map, wm["excel_col_video"], out_path)

    # v22：封面和文案直接放到对应成品目录里，不再单独放 5.封面主图 / 6.文案标签。
    # 老年人上货时，只要打开对应账号文件夹，就能看到 视频 + 封面 + 文案 三个文件挨在一起。
    base_name = build_base_filename(product_name, task_id, seq_value)
    cover_path_for_excel = ""
    copy_path_for_excel = ""
    frame_path = os.path.join(task_info_dir, "cover_frame.jpg")
    if ENABLE_COVER_IMAGE:
        try:
            extract_video_frame(original_video_path, frame_path)
        except Exception as e:
            logging.warning("视频封面帧抽取失败，跳过封面：%s", e)
            frame_path = ""

    # v7：露营视频等无水印分类只输出「原视频 + 无水印」，但仍然要给上货人员生成文案。
    if is_no_watermark_only_video_category(big_category):
        key = "no_watermark"
        wm = WATERMARKS[key]
        out_dir = build_final_dir("video", big_category, "2.无水印", task_id, product_name)
        if ENABLE_HASHTAGS:
            copy_path = write_publish_copy_file(out_dir, base_name, product_name, body_text=desc_cn, source_text=f"{title}\n{desc}")
            copy_path_for_excel = copy_path
    else:
        for key in ["chibakanna", "zhaocaimao", "no_watermark"]:
            wm = WATERMARKS[key]
            out_dir = build_final_dir("video", big_category, wm["video_folder"], task_id, product_name)
            if ENABLE_COVER_IMAGE and frame_path and os.path.exists(frame_path):
                cover_path = os.path.join(out_dir, f"{base_name}_封面.jpg")
                cover_wm = wm["text"] if key != "no_watermark" else ""
                make_xiaohongshu_cover(frame_path, cover_path, product_name, title_text=product_name, watermark_text=cover_wm)
                if key == PUBLISH_COPY_TARGET:
                    cover_path_for_excel = cover_path
            # 文案只放一个地方，默认放 2.chibakanna，避免每个水印目录重复。
            if ENABLE_HASHTAGS and key == PUBLISH_COPY_TARGET:
                copy_path = write_publish_copy_file(out_dir, base_name, product_name, body_text=desc_cn, source_text=f"{title}\n{desc}")
                copy_path_for_excel = copy_path

    if cover_path_for_excel and "视频封面主图路径" in header_map:
        set_cell(ws, row, header_map, "视频封面主图路径", cover_path_for_excel)
    if copy_path_for_excel and "文案路径" in header_map:
        set_cell(ws, row, header_map, "文案路径", copy_path_for_excel)

    base_final = (final_infos.get("no_watermark") or next(iter(final_infos.values())))["info"]
    if "original" in final_infos:
        set_cell(ws, row, header_map, "成品视频大小（原视频）", final_infos["original"]["info"]["size_mb"])
    if "zhaocaimao" in final_infos:
        set_cell(ws, row, header_map, "成品视频大小（招财猫）", final_infos["zhaocaimao"]["info"]["size_mb"])
    if "chibakanna" in final_infos:
        set_cell(ws, row, header_map, "成品视频大小（chibakanna）", final_infos["chibakanna"]["info"]["size_mb"])
    if "no_watermark" in final_infos and "成品视频大小（无水印）" in header_map:
        set_cell(ws, row, header_map, "成品视频大小（无水印）", final_infos["no_watermark"]["info"]["size_mb"])
    set_cell(ws, row, header_map, "成品视频尺寸", base_final["resolution"])
    set_cell(ws, row, header_map, "成品视频时长", base_final["duration"])
    set_cell(ws, row, header_map, "成品视频fps", base_final["fps"])
    set_cell(ws, row, header_map, "成品视频编码", base_final["codec"])
    set_cell(ws, row, header_map, "crf", crf)
    set_cell(ws, row, header_map, "preset", preset)
    degraded = any(str(x.get("quality_status") or "") == "degraded" for x in quality_results)
    quality_note = "；".join(x.get("quality_note") for x in quality_results if x.get("quality_note"))
    set_cell(ws, row, header_map, "quality_status", "degraded" if degraded else "normal")
    set_cell(ws, row, header_map, "quality_note", quality_note or ("已降级处理" if degraded else "未降级"))
    set_cell(ws, row, header_map, "清晰度状态", "已降级" if degraded else "未降级")
    set_cell(ws, row, header_map, "清晰度说明", quality_note or ("已降级处理" if degraded else "未降级"))
    set_cell(ws, row, header_map, "最后处理时间", now_str())
    set_cell(ws, row, header_map, "处理状态", "已降级完成" if degraded else "已完成")
    set_cell(ws, row, header_map, "是否重新处理", "")
    if local_path:
        archived_path = archive_uploaded_source_if_needed(local_path, "video")
        if archived_path and "备注" in header_map:
            old_note = get_cell(ws, row, header_map, "备注")
            set_cell(ws, row, header_map, "备注", (old_note + " | " if old_note else "") + f"上传源已归档：{archived_path}")
    return seq_counter


def process_image_row(ws, row, header_map, seq_counter, source=None, from_watch_folder=False):
    task_id, seq_counter = init_common_row(ws, row, header_map, seq_counter, source)
    seq_value = get_cell(ws, row, header_map, "seq")
    set_cell(ws, row, header_map, "实际识别类型", "图片")

    task_original_dir = os.path.join(ORIGINAL_IMAGE_DIR, task_id)
    os.makedirs(task_original_dir, exist_ok=True)

    manual_name = get_cell(ws, row, header_map, "商品名")
    image_link = get_cell(ws, row, header_map, "图片链接")
    main_link = get_cell(ws, row, header_map, "原视频链接")
    local_path = get_cell(ws, row, header_map, "本地图片路径")

    platform_source = image_link or main_link or local_path
    platform = "Local" if local_path and not is_url(local_path) else detect_platform(platform_source)
    set_cell(ws, row, header_map, "出处平台", get_cell(ws, row, header_map, "出处平台") or platform)

    source_title = ""
    if image_link or main_link:
        page_url = main_link if main_link and os.path.splitext(urlparse(main_link).path)[1].lower() not in IMAGE_EXTS else ""
        source_title = extract_title_from_url(page_url) if page_url else filename_from_url(image_link or main_link)
    if local_path and not source_title:
        source_title = os.path.splitext(os.path.basename(local_path))[0]

    product_name = build_product_name(manual_name, source_title or source, "图片")
    set_cell(ws, row, header_map, "识别商品名", product_name)

    task_category = get_cell(ws, row, header_map, "任务分类")
    big_category = classify_source("image", local_path, from_watch_folder, task_category)
    if not task_category and "任务分类" in header_map:
        set_cell(ws, row, header_map, "任务分类", "自拍图" if big_category == "自拍图" else "线上图片")
    set_cell(ws, row, header_map, "输出大分类", big_category)

    original_image_path = os.path.join(task_original_dir, f"source_{md5_short(source, 6)}.jpg")

    if local_path:
        if not os.path.exists(local_path):
            raise FileNotFoundError(f"本地图片不存在：{local_path}")
        shutil.copy2(local_path, original_image_path)
        set_cell(ws, row, header_map, "下载方式", "local-copy")
    else:
        url = image_link or main_link
        download_image(url, original_image_path, task_original_dir)
        set_cell(ws, row, header_map, "下载方式", "auto-image-download")

    set_cell(ws, row, header_map, "原图片路径", original_image_path)
    origin_info = image_info(original_image_path)
    set_cell(ws, row, header_map, "原图片大小", origin_info["size_mb"])
    set_cell(ws, row, header_map, "原图片尺寸", origin_info["resolution"])
    set_cell(ws, row, header_map, "原图片格式", origin_info["format"])

    remove_flag = get_cell(ws, row, header_map, "是否去除已有水印")
    remove_existing_wm = ENABLE_REMOVE_EXISTING_WATERMARK or remove_flag in ["是", "yes", "YES", "1", "true", "True"]

    final_infos = {}
    selected_image_wms = get_image_output_watermarks(big_category)
    for key, wm in selected_image_wms:
        sub_folder = wm["folder"]
        out_dir = build_final_dir("image", big_category, sub_folder, task_id, product_name)
        os.makedirs(out_dir, exist_ok=True)
        if wm.get("mode") == "copy":
            out_name = build_output_filename(product_name, wm["suffix"], task_id, ".jpg", seq_value)
            out_path = os.path.join(out_dir, out_name)
            shutil.copy2(original_image_path, out_path)
            final_infos[key] = {"path": out_path, "info": image_info(out_path)}
            set_cell(ws, row, header_map, wm["excel_col_image"], out_path)
        elif big_category in ["自拍图", "线上图"]:
            for ratio_label in IMAGE_SELFIE_RATIOS:
                ratio_dir = os.path.join(out_dir, ratio_label)
                os.makedirs(ratio_dir, exist_ok=True)
                suffix = f"{wm['suffix']}_{ratio_label}"
                out_name = build_output_filename(product_name, suffix, task_id, ".jpg", seq_value)
                out_path = os.path.join(ratio_dir, out_name)
                process_image(
                    original_image_path,
                    out_path,
                    wm["text"],
                    remove_existing_wm=remove_existing_wm,
                    variant="原图比例" if ratio_label == "原图比例" else "1比1完整入框",
                    selfie_fixed_watermark=(big_category in ["自拍图", "线上图"]),
                    selfie_original_ratio_resize=(big_category == "自拍图" and ratio_label == "原图比例"),
                    max_output_bytes=SELFIE_PROCESSED_MAX_BYTES if big_category == "自拍图" else None,
                )
                info = image_info(out_path)
                variant_key = f"{key}_{ratio_label}"
                final_infos[variant_key] = {"path": out_path, "info": info}
                excel_col = f"成品图片路径（{suffix}）"
                if excel_col in header_map:
                    set_cell(ws, row, header_map, excel_col, out_path)

                # 兼容旧字段：图片旧字段默认指向 1比1。
                if ratio_label == "1比1":
                    final_infos[key] = {"path": out_path, "info": info}
                    set_cell(ws, row, header_map, wm["excel_col_image"], out_path)
        else:
            out_name = build_output_filename(product_name, wm["suffix"], task_id, ".jpg", seq_value)
            out_path = os.path.join(out_dir, out_name)
            process_image(
                original_image_path,
                out_path,
                wm["text"],
                remove_existing_wm=remove_existing_wm,
                variant="1比1",
            )
            final_infos[key] = {"path": out_path, "info": image_info(out_path)}
            set_cell(ws, row, header_map, wm["excel_col_image"], out_path)

    # v22：封面和文案直接放到对应成品目录里，不再单独放 5.封面主图 / 6.文案标签。
    base_name = build_base_filename(product_name, task_id, seq_value)
    cover_path_for_excel = ""
    copy_path_for_excel = ""
    image_copy_body = deepseek_copywriting(source_title or product_name)
    cover_copy_keys = ["no_watermark"] if is_no_watermark_only_image_category(big_category) else ["chibakanna", "zhaocaimao", "no_watermark"]
    image_wm_map = {key: wm for key, wm in selected_image_wms}
    for key in cover_copy_keys:
        wm = image_wm_map.get(key) or WATERMARKS[key]
        out_dir = build_final_dir("image", big_category, wm["folder"], task_id, product_name)
        if ENABLE_COVER_IMAGE:
            cover_path = os.path.join(out_dir, f"{base_name}_封面.jpg")
            cover_wm = wm["text"] if key != "no_watermark" else ""
            make_xiaohongshu_cover(original_image_path, cover_path, product_name, title_text=product_name, watermark_text=cover_wm)
            if key == PUBLISH_COPY_TARGET:
                cover_path_for_excel = cover_path
        # 文案只放一个地方，默认放 2.chibakanna，避免每个水印目录重复。
        if ENABLE_HASHTAGS and key == PUBLISH_COPY_TARGET:
            copy_path = write_publish_copy_file(out_dir, base_name, product_name, body_text=image_copy_body, source_text=source_title or product_name)
            copy_path_for_excel = copy_path

    if cover_path_for_excel and "图片主图路径" in header_map:
        set_cell(ws, row, header_map, "图片主图路径", cover_path_for_excel)
    if copy_path_for_excel and "文案路径" in header_map:
        set_cell(ws, row, header_map, "文案路径", copy_path_for_excel)

    base_final = final_infos["no_watermark"]["info"]
    set_cell(ws, row, header_map, "成品图片大小（原图）", final_infos["original"]["info"]["size_mb"])
    if "zhaocaimao" in final_infos:
        set_cell(ws, row, header_map, "成品图片大小（招财猫）", final_infos["zhaocaimao"]["info"]["size_mb"])
    if "chibakanna" in final_infos:
        set_cell(ws, row, header_map, "成品图片大小（chibakanna）", final_infos["chibakanna"]["info"]["size_mb"])
    if "成品图片大小（无水印）" in header_map:
        set_cell(ws, row, header_map, "成品图片大小（无水印）", final_infos["no_watermark"]["info"]["size_mb"])
    set_cell(ws, row, header_map, "成品图片尺寸", base_final["resolution"])
    set_cell(ws, row, header_map, "成品图片格式", base_final["format"])
    set_cell(ws, row, header_map, "最后处理时间", now_str())
    set_cell(ws, row, header_map, "处理状态", "已完成")
    set_cell(ws, row, header_map, "是否重新处理", "")
    if local_path:
        archived_path = archive_uploaded_source_if_needed(local_path, "image")
        if archived_path and "备注" in header_map:
            old_note = get_cell(ws, row, header_map, "备注")
            set_cell(ws, row, header_map, "备注", (old_note + " | " if old_note else "") + f"上传源已归档：{archived_path}")
    return seq_counter


def process_row(ws, row, header_map, seq_counter):
    main_link = get_cell(ws, row, header_map, "原视频链接")
    image_link = get_cell(ws, row, header_map, "图片链接")
    local_path = get_cell(ws, row, header_map, "本地图片路径")
    kind = get_cell(ws, row, header_map, "图片/视频分量")
    task_category = get_cell(ws, row, header_map, "任务分类")

    source = image_link or local_path or main_link
    if not source:
        return seq_counter

    status = get_cell(ws, row, header_map, "处理状态")
    force_reprocess = get_cell(ws, row, header_map, "是否重新处理")
    if not should_process(status, force_reprocess):
        logging.info("跳过第 %s 行，状态：%s", row, status)
        return seq_counter

    try:
        media_type = media_type_from_task_category(task_category) or guess_media_type(kind, main_link, image_link, local_path)
        if not kind and "图片/视频分量" in header_map:
            set_cell(ws, row, header_map, "图片/视频分量", "图片" if media_type == "image" else "视频")
        logging.info("开始处理第 %s 行，任务分类：%s，识别类型：%s，source=%s", row, task_category, media_type, source)
        if media_type == "image":
            return process_image_row(ws, row, header_map, seq_counter, source)
        if local_path and os.path.splitext(local_path)[1].lower() in VIDEO_EXTS:
            return process_video_row(ws, row, header_map, seq_counter, local_path=local_path)
        return process_video_row(ws, row, header_map, seq_counter, url=main_link)
    except Exception as e:
        logging.exception("第 %s 行处理失败", row)
        set_cell(ws, row, header_map, "处理状态", "失败")
        set_cell(ws, row, header_map, "失败原因", str(e))
        set_cell(ws, row, header_map, "最后处理时间", now_str())
        return seq_counter




def archive_uploaded_source_if_needed(source_path, media_type):
    """Excel 处理完成后，把 3.程序文件\上传图片/上传视频 里的源文件移到已处理目录。"""
    if not source_path or not os.path.exists(source_path):
        return ""
    try:
        abs_src = os.path.abspath(source_path)
        if media_type == "image":
            watch_root = os.path.abspath(IMAGE_WATCH_DIR)
            archive_root = IMAGE_ARCHIVE_DIR
            label = "图片"
        else:
            watch_root = os.path.abspath(VIDEO_WATCH_DIR)
            archive_root = VIDEO_ARCHIVE_DIR
            label = "视频"
        try:
            common = os.path.commonpath([abs_src, watch_root])
        except Exception:
            common = ""
        if common != watch_root:
            return ""
        os.makedirs(archive_root, exist_ok=True)
        base = os.path.basename(source_path)
        dst = os.path.join(archive_root, f"{today_compact()}_{safe_filename(base, 80, label)}")
        # 避免同名覆盖
        if os.path.exists(dst):
            name, ext = os.path.splitext(dst)
            dst = f"{name}_{datetime.now().strftime('%H%M%S')}{ext}"
        shutil.move(source_path, dst)
        logging.info("上传%s已归档：%s", label, dst)
        return dst
    except Exception as e:
        logging.warning("上传源文件归档失败：%s", e)
        return ""

# ============================================================
# 文件夹监听：上传图片 / 上传视频
# ============================================================

def append_uploads_to_excel():
    logging.info(EXCEL_DISABLED_MESSAGE)
    return 0
    """把上传文件夹中的自拍图/自拍视频先登记到 Excel，避免自拍素材绕过 Excel 管理。"""
    ensure_excel_template()
    wb = load_workbook(EXCEL_PATH)
    if SHEET_NAME not in wb.sheetnames:
        raise RuntimeError(f"Excel 中找不到 Sheet：{SHEET_NAME}")
    ws = wb[SHEET_NAME]
    normalize_legacy_headers(ws)
    header_map = ensure_columns(ws, get_required_headers())
    style_task_sheet(ws, get_required_headers())
    hide_machine_columns(ws, get_task_visible_headers())

    # 已经登记过的本地路径，避免重复添加
    local_col = header_map.get("本地图片路径")
    registered = set()
    if local_col:
        for r in range(2, ws.max_row + 1):
            v = ws.cell(row=r, column=local_col).value
            if v:
                registered.add(os.path.abspath(str(v)))

    def add_one(src, task_category, kind_text):
        abs_src = os.path.abspath(src)
        if abs_src in registered:
            return False
        if not wait_file_stable(src):
            logging.warning("上传文件未稳定，暂不登记：%s", src)
            return False
        r = ws.max_row + 1
        set_cell(ws, r, header_map, "日期", date_for_excel())
        set_cell(ws, r, header_map, "任务分类", task_category)
        set_cell(ws, r, header_map, "图片/视频分量", kind_text)
        set_cell(ws, r, header_map, "本地图片路径", src)
        set_cell(ws, r, header_map, "商品名", "")
        set_cell(ws, r, header_map, "处理状态", "未处理")
        set_cell(ws, r, header_map, "备注", "上传文件夹自动登记")
        set_cell(ws, r, header_map, "Excel录入时间", now_str())
        registered.add(abs_src)
        logging.info("上传文件已登记到 Excel：%s", src)
        return True

    added = 0
    os.makedirs(IMAGE_WATCH_DIR, exist_ok=True)
    for name in os.listdir(IMAGE_WATCH_DIR):
        src = os.path.join(IMAGE_WATCH_DIR, name)
        if os.path.isfile(src) and os.path.splitext(name)[1].lower() in IMAGE_EXTS:
            added += 1 if add_one(src, "自拍图", "图片") else 0

    if ENABLE_VIDEO_WATCH_FOLDER:
        os.makedirs(VIDEO_WATCH_DIR, exist_ok=True)
        for name in os.listdir(VIDEO_WATCH_DIR):
            src = os.path.join(VIDEO_WATCH_DIR, name)
            if os.path.isfile(src) and os.path.splitext(name)[1].lower() in VIDEO_EXTS:
                added += 1 if add_one(src, "自拍视频", "视频") else 0

    if added:
        _atomic_save_workbook(wb, EXCEL_PATH)
        logging.info("本轮新增登记上传文件：%s 个", added)
    # Windows 上 openpyxl 不关闭工作簿时，后面马上重新打开 Excel 可能读不到新登记内容或被锁。
    try:
        wb.close()
    except Exception:
        pass
    return added


def process_watch_image_once():
    for name in os.listdir(IMAGE_WATCH_DIR):
        src = os.path.join(IMAGE_WATCH_DIR, name)
        if not os.path.isfile(src):
            continue
        ext = os.path.splitext(name)[1].lower()
        if ext not in IMAGE_EXTS:
            continue

        logging.info("检测到上传图片：%s", src)
        try:
            if not wait_file_stable(src):
                raise RuntimeError("文件长时间未稳定，可能还在同步")

            task_id = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{md5_short(src, 6)}"
            seq_value = "001"
            product_name = build_product_name("", os.path.splitext(name)[0], "图片")
            task_original_dir = os.path.join(ORIGINAL_IMAGE_DIR, task_id)
            os.makedirs(task_original_dir, exist_ok=True)
            original_image_path = os.path.join(task_original_dir, f"source{ext if ext in IMAGE_EXTS else '.jpg'}")
            shutil.copy2(src, original_image_path)

            big_category = "自拍图"
            for _, wm in WATERMARKS.items():
                out_dir = build_final_dir("image", big_category, wm["folder"], task_id, product_name)
                os.makedirs(out_dir, exist_ok=True)
                if wm.get("mode") == "copy":
                    out_name = build_output_filename(product_name, wm["suffix"], task_id, ".jpg", seq_value)
                    shutil.copy2(original_image_path, os.path.join(out_dir, out_name))
                    continue
                for ratio_label in IMAGE_SELFIE_RATIOS:
                    ratio_dir = os.path.join(out_dir, ratio_label)
                    os.makedirs(ratio_dir, exist_ok=True)
                    suffix = f"{wm['suffix']}_{ratio_label}"
                    out_name = build_output_filename(product_name, suffix, task_id, ".jpg", seq_value)
                    process_image(
                        original_image_path,
                        os.path.join(ratio_dir, out_name),
                        wm["text"],
                        remove_existing_wm=ENABLE_REMOVE_EXISTING_WATERMARK,
                        variant="原图比例" if ratio_label == "原图比例" else "1比1完整入框",
                    )

            base_name = build_base_filename(product_name, task_id, seq_value)
            image_copy_body = deepseek_copywriting(product_name)
            for key in ["chibakanna", "zhaocaimao", "no_watermark"]:
                wm = WATERMARKS[key]
                out_dir = build_final_dir("image", big_category, wm["folder"], task_id, product_name)
                if ENABLE_COVER_IMAGE:
                    cover_wm = wm["text"] if key != "no_watermark" else ""
                    make_xiaohongshu_cover(original_image_path, os.path.join(out_dir, f"{base_name}_封面.jpg"), product_name, title_text=product_name, watermark_text=cover_wm)
                if ENABLE_HASHTAGS and key == PUBLISH_COPY_TARGET:
                    write_publish_copy_file(out_dir, base_name, product_name, body_text=image_copy_body, source_text=product_name)

            archive_path = os.path.join(IMAGE_ARCHIVE_DIR, f"{today_compact()}_{safe_filename(name, 80, '图片')}")
            shutil.move(src, archive_path)
            logging.info("上传图片处理完成，原图已归档：%s", archive_path)
        except Exception as e:
            logging.exception("上传图片处理失败：%s", src)
            failed_path = os.path.join(IMAGE_FAILED_DIR, f"{today_compact()}_{safe_filename(name, 80, '图片')}")
            try:
                shutil.move(src, failed_path)
            except Exception:
                pass


def process_watch_video_once():
    if not ENABLE_VIDEO_WATCH_FOLDER:
        return
    for name in os.listdir(VIDEO_WATCH_DIR):
        src = os.path.join(VIDEO_WATCH_DIR, name)
        if not os.path.isfile(src):
            continue
        ext = os.path.splitext(name)[1].lower()
        if ext not in VIDEO_EXTS:
            continue

        logging.info("检测到上传视频：%s", src)
        try:
            if not wait_file_stable(src):
                raise RuntimeError("文件长时间未稳定，可能还在同步")

            task_id = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{md5_short(src, 6)}"
            seq_value = "001"
            product_name = build_product_name("", os.path.splitext(name)[0], "视频")
            task_original_dir = os.path.join(ORIGINAL_VIDEO_DIR, task_id)
            os.makedirs(task_original_dir, exist_ok=True)
            original_video_path = os.path.join(task_original_dir, "source.mp4")
            shutil.copy2(src, original_video_path)

            big_category = "自拍视频"
            for _, wm in WATERMARKS.items():
                out_dir = build_final_dir("video", big_category, wm["video_folder"], task_id, product_name)
                os.makedirs(out_dir, exist_ok=True)
                out_name = build_output_filename(product_name, wm["video_suffix"], task_id, ".mp4", seq_value)
                out_path = os.path.join(out_dir, out_name)
                shutil.copy2(original_video_path, out_path) if wm.get("mode") == "copy" else process_video(original_video_path, out_path, wm["text"], crf=DEFAULT_CRF, preset=DEFAULT_PRESET)

            base_name = build_base_filename(product_name, task_id, seq_value)
            frame_path = os.path.join(task_original_dir, "cover_frame.jpg")
            if ENABLE_COVER_IMAGE:
                try:
                    extract_video_frame(original_video_path, frame_path)
                except Exception as e:
                    logging.warning("上传视频封面帧抽取失败，跳过封面：%s", e)
                    frame_path = ""
            video_copy_body = deepseek_copywriting(product_name)
            for key in ["chibakanna", "zhaocaimao", "no_watermark"]:
                wm = WATERMARKS[key]
                out_dir = build_final_dir("video", big_category, wm["video_folder"], task_id, product_name)
                if ENABLE_COVER_IMAGE and frame_path and os.path.exists(frame_path):
                    cover_wm = wm["text"] if key != "no_watermark" else ""
                    make_xiaohongshu_cover(frame_path, os.path.join(out_dir, f"{base_name}_封面.jpg"), product_name, title_text=product_name, watermark_text=cover_wm)
                if ENABLE_HASHTAGS and key == PUBLISH_COPY_TARGET:
                    write_publish_copy_file(out_dir, base_name, product_name, body_text=video_copy_body, source_text=product_name)

            archive_path = os.path.join(VIDEO_ARCHIVE_DIR, f"{today_compact()}_{safe_filename(name, 80, '视频')}")
            shutil.move(src, archive_path)
            logging.info("上传视频处理完成，原视频已归档：%s", archive_path)
        except Exception:
            logging.exception("上传视频处理失败：%s", src)
            failed_path = os.path.join(VIDEO_FAILED_DIR, f"{today_compact()}_{safe_filename(name, 80, '视频')}")
            try:
                shutil.move(src, failed_path)
            except Exception:
                pass


# ============================================================
# 主程序 / Excel 模板
# ============================================================
def get_task_visible_headers():
    """当前任务模板里给人工使用的精简列。

    程序运行时会在右侧自动补充隐藏的机器列，用于处理和归档；
    已完成/失败后整行会移动到历史 Excel，当前模板保持干净。
    """
    return [
        "日期", "任务分类", "图片/视频分量",
        "原视频链接", "图片链接", "本地图片路径", "商品名",
        "发布账号", "指定处理时间段", "crf", "preset", "是否去除已有水印",
        "处理状态", "是否重新处理", "备注", "失败原因", "Excel录入时间",
    ]


def get_history_headers():
    """历史 Excel 保留完整列，包含各种输出路径和处理结果。"""
    return get_required_headers()


def should_archive_to_history(status):
    return str(status or "").strip() in ["已完成", "失败"]


HISTORY_EXCEL_REBUILT_MESSAGE = "历史Excel文件损坏，已自动重建模板；原文件已备份。"
HISTORY_EXCEL_RECOVERABLE_ERRORS = EXCEL_RECOVERABLE_ERRORS


def _atomic_save_workbook(wb, target_path):
    logging.info(EXCEL_DISABLED_MESSAGE)
    return
    target_dir = os.path.dirname(target_path) or "."
    os.makedirs(target_dir, exist_ok=True)
    tmp_path = os.path.join(
        target_dir,
        f".{os.path.basename(target_path)}.{os.getpid()}.{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.tmp",
    )
    try:
        wb.save(tmp_path)
        os.replace(tmp_path, target_path)
    finally:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:
            pass


def _backup_broken_history_excel(reason=""):
    logging.info(EXCEL_DISABLED_MESSAGE)
    return ""
    if not os.path.exists(HISTORY_EXCEL_PATH):
        return ""
    broken_path = _broken_backup_path(HISTORY_EXCEL_PATH)
    try:
        os.replace(HISTORY_EXCEL_PATH, broken_path)
    except OSError:
        broken_path = f"{os.path.splitext(HISTORY_EXCEL_PATH)[0]}.broken_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.getpid()}.xlsx"
        shutil.copy2(HISTORY_EXCEL_PATH, broken_path)
        try:
            os.remove(HISTORY_EXCEL_PATH)
        except OSError:
            pass
    logging.warning("%s path=%s error_type=%s backup=%s rebuilt=pending reason=%s", HISTORY_EXCEL_REBUILT_MESSAGE, HISTORY_EXCEL_PATH, type(reason).__name__, broken_path, reason)
    return broken_path


def _create_history_excel_template():
    logging.info(EXCEL_DISABLED_MESSAGE)
    return
    wb = Workbook()
    try:
        ws = wb.active
        ws.title = SHEET_NAME
        headers = get_history_headers()
        for col, header in enumerate(headers, start=1):
            ws.cell(row=1, column=col, value=header)
        style_task_sheet(ws, headers)

        guide = wb.create_sheet("说明")
        rows = [
            ["说明", "内容"],
            ["用途", "这里保存已完成/失败任务的完整历史记录，包含原链接、商品名、输出路径、失败原因等。"],
            ["当前任务", "请只在 视频图片任务模板_v1.xlsx 里追加新任务，不要在历史表里追加。"],
            ["归档规则", "程序处理完成后，会把已完成/失败的整行移到这里，并从当前任务模板删除。"],
        ]
        for r, row_data in enumerate(rows, start=1):
            for c, v in enumerate(row_data, start=1):
                guide.cell(row=r, column=c, value=v)
        guide.column_dimensions["A"].width = 18
        guide.column_dimensions["B"].width = 90
        guide["A1"].fill = PatternFill("solid", fgColor="0F766E")
        guide["B1"].fill = PatternFill("solid", fgColor="0F766E")
        guide["A1"].font = Font(bold=True, color="FFFFFF")
        guide["B1"].font = Font(bold=True, color="FFFFFF")
        _atomic_save_workbook(wb, HISTORY_EXCEL_PATH)
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _create_task_excel_template():
    logging.info(EXCEL_DISABLED_MESSAGE)
    return
    wb = Workbook()
    try:
        ws = wb.active
        ws.title = SHEET_NAME
        visible_headers = get_task_visible_headers()
        runtime_headers = get_required_headers()
        for col, header in enumerate(visible_headers, start=1):
            ws.cell(row=1, column=col, value=header)
        ensure_columns(ws, runtime_headers)
        style_task_sheet(ws, runtime_headers)
        hide_machine_columns(ws, visible_headers)
        dv = DataValidation(type="list", formula1='"线上图片,自拍图,线上视频,自拍视频,露营视频,露营图片,图片文字翻译海报"', allow_blank=True)
        ws.add_data_validation(dv)
        if "任务分类" in get_header_map(ws):
            dv.add(f"{get_column_letter(get_header_map(ws)['任务分类'])}2:{get_column_letter(get_header_map(ws)['任务分类'])}5000")
        _atomic_save_workbook(wb, EXCEL_PATH)
    finally:
        try:
            wb.close()
        except Exception:
            pass
    logging.info("已自动创建 Excel 模板：%s", EXCEL_PATH)


def hide_machine_columns(ws, visible_headers=None):
    """当前任务模板只显示人工要看的列，其余程序列隐藏。"""
    visible = set(visible_headers or get_task_visible_headers())
    header_map = get_header_map(ws)
    for header, col in header_map.items():
        try:
            ws.column_dimensions[get_column_letter(col)].hidden = header not in visible
        except Exception:
            pass


def ensure_history_excel_template():
    logging.info(EXCEL_DISABLED_MESSAGE)
    return ""
    os.makedirs(os.path.dirname(HISTORY_EXCEL_PATH), exist_ok=True)
    headers = get_history_headers()
    if os.path.exists(HISTORY_EXCEL_PATH):
        try:
            if os.path.getsize(HISTORY_EXCEL_PATH) < 128:
                _backup_broken_history_excel("file too small")
                _create_history_excel_template()
                return HISTORY_EXCEL_REBUILT_MESSAGE
        except OSError as exc:
            logging.warning("历史 Excel 状态检查失败，不影响媒体任务：%s", exc)
            return ""
    if os.path.exists(HISTORY_EXCEL_PATH):
        try:
            wb = safe_load_workbook(HISTORY_EXCEL_PATH)
        except HISTORY_EXCEL_RECOVERABLE_ERRORS as exc:
            backup_path = _backup_broken_history_excel(exc)
            _create_history_excel_template()
            logging.warning("历史Excel已重建。path=%s error_type=%s backup=%s rebuilt=True", HISTORY_EXCEL_PATH, type(exc).__name__, backup_path)
            return HISTORY_EXCEL_REBUILT_MESSAGE
        try:
            if SHEET_NAME not in wb.sheetnames:
                ws = wb.create_sheet(SHEET_NAME, 0)
                for col, header in enumerate(headers, start=1):
                    ws.cell(row=1, column=col, value=header)
            ws = wb[SHEET_NAME]
            ensure_columns(ws, headers)
            style_task_sheet(ws, headers)
            _atomic_save_workbook(wb, HISTORY_EXCEL_PATH)
        except HISTORY_EXCEL_RECOVERABLE_ERRORS as exc:
            backup_path = _backup_broken_history_excel(exc)
            _create_history_excel_template()
            logging.warning("历史Excel修复失败后已重建。path=%s error_type=%s backup=%s rebuilt=True", HISTORY_EXCEL_PATH, type(exc).__name__, backup_path)
            return ""
        finally:
            try:
                wb.close()
            except Exception:
                pass
        return ""

    _create_history_excel_template()
    return ""


def append_rows_to_history(row_dicts):
    logging.info(EXCEL_DISABLED_MESSAGE)
    return True
    if not row_dicts:
        return
    notice = ensure_history_excel_template()
    try:
        wb = safe_load_workbook(HISTORY_EXCEL_PATH)
    except HISTORY_EXCEL_RECOVERABLE_ERRORS as exc:
        _backup_broken_history_excel(exc)
        notice = HISTORY_EXCEL_REBUILT_MESSAGE
        try:
            _create_history_excel_template()
            wb = safe_load_workbook(HISTORY_EXCEL_PATH)
        except HISTORY_EXCEL_RECOVERABLE_ERRORS as retry_exc:
            logging.warning("历史 Excel 写入跳过，不影响媒体任务完成：%s", retry_exc)
            return notice
    try:
        ws = wb[SHEET_NAME]
        headers = get_history_headers()
        header_map = ensure_columns(ws, headers)
        style_task_sheet(ws, headers)
        for row_data in row_dicts:
            r = ws.max_row + 1
            for h in headers:
                if h in header_map:
                    set_cell(ws, r, header_map, h, row_data.get(h, ""))
        _atomic_save_workbook(wb, HISTORY_EXCEL_PATH)
        logging.info("已归档到历史 Excel：%s 行 -> %s", len(row_dicts), HISTORY_EXCEL_PATH)
    except PermissionError as exc:
        logging.warning("历史 Excel 被占用或无权限，已跳过归档，不影响媒体任务完成：%s", exc)
        return notice
    except OSError as exc:
        logging.warning("历史 Excel 写入失败，已跳过归档，不影响媒体任务完成：%s", exc)
        return notice
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return notice or True


def get_required_headers():
    return [
        "seq", "task_id", "content_hash", "日期",
        "任务分类", "图片/视频分量", "实际识别类型", "输出大分类",
        "原视频链接", "图片链接", "本地图片路径", "商品名", "识别商品名",
        "出处平台", "原视频语言", "原发布时间", "Excel录入时间", "指定处理时间段", "发布账号", "备注",
        "是否去除已有水印", "处理状态", "是否重新处理", "失败原因",

        "原视频大小", "原视频尺寸", "原视频时长", "原视频fps", "原视频编码", "原视频路径",
        "成品视频路径（原视频）", "成品视频路径（chibakanna）", "成品视频路径（招财猫）", "成品视频路径（无水印）",
        '成品视频路径（chibakanna_9比16）', '成品视频路径（chibakanna_3比4）', '成品视频路径（招财猫_9比16）', '成品视频路径（招财猫_3比4）', '成品视频路径（无水印_9比16）', '成品视频路径（无水印_3比4）',
        "成品视频大小（原视频）", "成品视频大小（chibakanna）", "成品视频大小（招财猫）", "成品视频大小（无水印）",
        "成品视频尺寸", "成品视频时长", "成品视频fps", "成品视频编码",
        "quality_status", "quality_note", "清晰度状态", "清晰度说明",

        "原图片大小", "原图片尺寸", "原图片格式", "原图片路径",
        "成品图片路径（原图）", "成品图片路径（chibakanna）", "成品图片路径（招财猫）", "成品图片路径（无水印）",
        "成品图片路径（chibakanna_原图比例）", "成品图片路径（chibakanna_1比1）",
        "成品图片路径（招财猫_原图比例）", "成品图片路径（招财猫_1比1）",
        "成品图片路径（无水印_原图比例）", "成品图片路径（无水印_1比1）",
        "成品图片大小（原图）", "成品图片大小（chibakanna）", "成品图片大小（招财猫）", "成品图片大小（无水印）",
        "成品图片尺寸", "成品图片格式",

        "原文案路径", "中文文案路径", "文案路径", "视频封面主图路径", "图片主图路径",
        "标题", "视频作者", "视频平台ID", "下载方式", "crf", "preset", "最后处理时间",
    ]


def ensure_excel_template():
    logging.info(EXCEL_DISABLED_MESSAGE)
    return
    os.makedirs(os.path.dirname(EXCEL_PATH), exist_ok=True)
    visible_headers = get_task_visible_headers()
    runtime_headers = get_required_headers()

    if os.path.exists(EXCEL_PATH):
        try:
            if os.path.getsize(EXCEL_PATH) < 128:
                backup_path = _backup_broken_excel(EXCEL_PATH, "file too small")
                _create_task_excel_template()
                logging.warning("当前任务Excel已重建。path=%s backup=%s rebuilt=True", EXCEL_PATH, backup_path)
                return
            wb = safe_load_workbook(EXCEL_PATH)
        except EXCEL_RECOVERABLE_ERRORS as exc:
            backup_path = _backup_broken_excel(EXCEL_PATH, exc)
            _create_task_excel_template()
            logging.warning("当前任务Excel已重建。path=%s error_type=%s backup=%s rebuilt=True", EXCEL_PATH, type(exc).__name__, backup_path)
            return
        try:
            if SHEET_NAME not in wb.sheetnames:
                ws = wb.create_sheet(SHEET_NAME, 0)
                for col, header in enumerate(visible_headers, start=1):
                    ws.cell(row=1, column=col, value=header)
            ws = wb[SHEET_NAME]
            normalize_legacy_headers(ws)
            ensure_columns(ws, visible_headers)
            ensure_columns(ws, runtime_headers)
            style_task_sheet(ws, runtime_headers)
            hide_machine_columns(ws, visible_headers)
            _atomic_save_workbook(wb, EXCEL_PATH)
        except EXCEL_RECOVERABLE_ERRORS as exc:
            backup_path = _backup_broken_excel(EXCEL_PATH, exc)
            _create_task_excel_template()
            logging.warning("当前任务Excel修复失败后已重建。path=%s error_type=%s backup=%s rebuilt=True", EXCEL_PATH, type(exc).__name__, backup_path)
        finally:
            try:
                wb.close()
            except Exception:
                pass
        return

    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    # 模板先放精简列，程序运行时补充隐藏机器列。
    for col, header in enumerate(visible_headers, start=1):
        ws.cell(row=1, column=col, value=header)
    header_map = ensure_columns(ws, runtime_headers)
    style_task_sheet(ws, runtime_headers)
    hide_machine_columns(ws, visible_headers)

    # 下拉项：保留默认选项；以后也可以直接手动输入新的 xxx视频 分类。
    if "任务分类" in header_map:
        col_letter = get_column_letter(header_map["任务分类"])
        dv = DataValidation(type="list", formula1='"线上图片,自拍图,线上视频,自拍视频,露营视频,露营图片,图片文字翻译海报"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{col_letter}2:{col_letter}5000")

    if "图片/视频分量" in header_map:
        col_letter = get_column_letter(header_map["图片/视频分量"])
        dv2 = DataValidation(type="list", formula1='"图片,视频"', allow_blank=True)
        ws.add_data_validation(dv2)
        dv2.add(f"{col_letter}2:{col_letter}5000")

    guide = wb.create_sheet("填写说明")
    guide_rows = [
        ["用途", "怎么填"],
        ["当前任务模板", "这里只放新追加/待处理任务。已完成或失败后，程序会自动移动到 视频图片任务历史_v1.xlsx。"],
        ["线上图片", "任务分类选：线上图片；把商品页/图片链接填到【图片链接】。"],
        ["自拍图", "任务分类选：自拍图；把本地图片路径填到【本地图片路径】，或者直接把图片放到 3.程序文件\\上传图片，程序会自动登记到 Excel。"],
        ["线上视频", "任务分类选：线上视频；把视频链接填到【原视频链接】。"],
        ["自拍视频", "任务分类选：自拍视频；把本地视频路径填到【本地图片路径】，或者打开 ENABLE_VIDEO_WATCH_FOLDER 后放到 3.程序文件\\上传视频。"],
        ["露营视频", "任务分类选：露营视频；输出到 2.视频\\露营视频，只生成 1.原视频 和 2.无水印，并生成文案。"],
        ["自定义视频分类", "可以在【任务分类】直接写新的分类名，例如 户外视频、店铺视频；会在 2.视频 下按这个名字建同级文件夹。"],
        ["商品名", "能手填就手填；不填时程序会从标题/文案/网页信息里自动提取并翻译成中文。"],
        ["处理状态", "空白/未处理/失败 会被处理；已完成/失败处理后会移动到历史 Excel。"],
    ]
    for r, row_data in enumerate(guide_rows, start=1):
        for c, v in enumerate(row_data, start=1):
            guide.cell(row=r, column=c, value=v)
    guide.column_dimensions["A"].width = 18
    guide.column_dimensions["B"].width = 100
    guide["A1"].fill = PatternFill("solid", fgColor="0F766E")
    guide["B1"].fill = PatternFill("solid", fgColor="0F766E")
    guide["A1"].font = Font(bold=True, color="FFFFFF")
    guide["B1"].font = Font(bold=True, color="FFFFFF")
    for row in guide.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    _atomic_save_workbook(wb, EXCEL_PATH)
    try:
        wb.close()
    except Exception:
        pass
    logging.info("已自动创建 Excel 模板：%s", EXCEL_PATH)


def process_excel_once():
    logging.info(EXCEL_DISABLED_MESSAGE)
    return
    ensure_excel_template()
    ensure_history_excel_template()
    backup_excel()
    try:
        wb = safe_load_workbook(EXCEL_PATH)
    except EXCEL_RECOVERABLE_ERRORS as exc:
        backup_path = _backup_broken_excel(EXCEL_PATH, exc)
        _create_task_excel_template()
        logging.warning("当前任务Excel处理前损坏，已重建并跳过本轮。path=%s error_type=%s backup=%s rebuilt=True", EXCEL_PATH, type(exc).__name__, backup_path)
        return
    try:
        if SHEET_NAME not in wb.sheetnames:
            raise RuntimeError(f"Excel 中找不到 Sheet：{SHEET_NAME}")
        ws = wb[SHEET_NAME]
        normalize_legacy_headers(ws)
        header_map = ensure_columns(ws, get_required_headers())
        style_task_sheet(ws, get_required_headers())
        hide_machine_columns(ws, get_task_visible_headers())
        seq_counter = next_seq(ws, header_map)

        pending_rows = []
        for row in range(2, ws.max_row + 1):
            source = get_cell(ws, row, header_map, "图片链接") or get_cell(ws, row, header_map, "本地图片路径") or get_cell(ws, row, header_map, "原视频链接")
            status = get_cell(ws, row, header_map, "处理状态")
            force_reprocess = get_cell(ws, row, header_map, "是否重新处理")
            if source and should_process(status, force_reprocess):
                pending_rows.append(row)
        logging.info("Excel待处理任务：%s 行", len(pending_rows))

        for row in range(2, ws.max_row + 1):
            try:
                seq_counter = process_row(ws, row, header_map, seq_counter)
            except EXCEL_RECOVERABLE_ERRORS as exc:
                logging.warning("Excel第%s行读取/写入异常，已跳过该行继续处理。error_type=%s error=%s", row, type(exc).__name__, exc)
                continue
            _atomic_save_workbook(wb, EXCEL_PATH)

        # v7：已完成/失败移动到历史 Excel，当前任务模板只保留待处理/处理中任务。
        archive_rows = []
        archive_row_numbers = []
        for row in range(ws.max_row, 1, -1):
            status = get_cell(ws, row, header_map, "处理状态")
            if should_archive_to_history(status):
                row_dict = {h: get_cell(ws, row, header_map, h) for h in get_required_headers()}
                archive_rows.append(row_dict)
                archive_row_numbers.append(row)
        archive_rows.reverse()
        if archive_rows:
            archive_result = append_rows_to_history(archive_rows)
            if archive_result is True or archive_result == HISTORY_EXCEL_REBUILT_MESSAGE:
                for row in archive_row_numbers:
                    ws.delete_rows(row, 1)
                logging.info("当前任务模板已清理已完成/失败任务：%s 行", len(archive_rows))
            else:
                logging.warning("历史 Excel 归档未完成，当前任务模板保留已处理行，不影响本次媒体处理。")

        hide_machine_columns(ws, get_task_visible_headers())
        _atomic_save_workbook(wb, EXCEL_PATH)
    finally:
        try:
            wb.close()
        except Exception:
            pass



def migrate_excel_paths_to_relative():
    logging.info(EXCEL_DISABLED_MESSAGE)
    return
    r"""启动时自动把 Excel 中旧 kuakeBackup 路径改成 kuakeBackup\..."""
    try:
        paths = [EXCEL_PATH, HISTORY_EXCEL_PATH]
        for xlsx in paths:
            if not os.path.exists(xlsx):
                continue
            wb = safe_load_workbook(xlsx)
            changed = 0
            try:
                for ws in wb.worksheets:
                    for row in ws.iter_rows():
                        for cell in row:
                            if isinstance(cell.value, str):
                                new_v = to_portable_path(cell.value)
                                if new_v != cell.value:
                                    cell.value = new_v
                                    changed += 1
                if changed:
                    _atomic_save_workbook(wb, xlsx)
                    logging.info("已迁移 Excel 路径为相对路径：%s，修改 %s 个单元格", xlsx, changed)
            finally:
                try:
                    wb.close()
                except Exception:
                    pass
    except Exception as e:
        logging.warning("Excel 相对路径迁移失败，不影响继续运行：%s", e)


def main():
    setup_dirs()
    setup_logging()
    logging.info("====== 图片/视频自动处理程序 v6 自定义分类版 启动 ======")
    logging.info("共享输出目录：%s", SYNC_OUTPUT_DIR)
    logging.info("程序文件目录：%s", PROGRAM_DIR)
    logging.info("图片上传文件夹：%s", IMAGE_WATCH_DIR)
    logging.info("最终图片目录：%s", FINAL_IMAGE_ROOT)
    logging.info("最终视频目录：%s", FINAL_VIDEO_ROOT)
    logging.info(EXCEL_DISABLED_MESSAGE)
    logging.info("DB-only 模式：核心脚本不读取、不写入、不创建 Excel，不启动 Excel 轮询。")
    logging.info("====== 本轮处理结束 ======")
    return


if __name__ == "__main__":
    main()
