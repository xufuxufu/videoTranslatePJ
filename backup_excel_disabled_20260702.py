# Backup of Excel/openpyxl implementation disabled for DB-only mode.
# Generated before disabling runtime Excel flows on 2026-07-02 08:49:37.
# Source files:
# - media_auto_processor_v7_history_split_cn.py
# - media_web_app_db_v12_easy_mobile.py

media_auto_processor_v7_history_split_cn.py-1-# -*- coding: utf-8 -*-
media_auto_processor_v7_history_split_cn.py-2-"""
media_auto_processor_v7_history_split_cn.py-3-media_auto_processor_v6_custom_category_cn.py
media_auto_processor_v7_history_split_cn.py-4-
media_auto_processor_v7_history_split_cn.py-5-v15 编号扁平目录版
media_auto_processor_v7_history_split_cn.py-6-- 保留 v12：Excel 任务队列、图片/视频自动识别、yt-dlp 下载、ffmpeg 视频处理、DeepSeek 文案/商品名、图片监听文件夹、Excel 回写、备份日志
media_auto_processor_v7_history_split_cn.py-7-- 新增：
media_auto_processor_v7_history_split_cn.py-8-  1) 输出目录全部中文化，方便非技术人员查看
media_auto_processor_v7_history_split_cn.py-9-  2) 自动提取/翻译商品名，放入文件名
media_auto_processor_v7_history_split_cn.py-10-  3) 图片/视频按「线上/自拍」大分类，再按「1.原图/原视频、2.chibakanna、3.招财猫」分类；目录扁平，不再按日期/商品名建子目录
media_auto_processor_v7_history_split_cn.py-11-  4) 图片水印升级：2 个淡水印，字号 26，智能选位置/颜色，位置和角度带随机，降低影响观看
media_auto_processor_v7_history_split_cn.py-12-  5) v18 目录逻辑：原图/原视频=真原文件；无水印=处理过但不加文字水印
media_auto_processor_v7_history_split_cn.py-13-  6) v19 新增：视频封面主图、视频首图/小红书主图、hashtags 文案、轻微奶油日杂调色
media_auto_processor_v7_history_split_cn.py-14-  7) 预留图片去水印开关：默认关闭。仅适合弱化角落小水印，不保证完美
media_auto_processor_v7_history_split_cn.py-15-  8) v20 新增：视频商品名优先从标题+文案提取，避免误用发布者/账号名；图片商品名优先网页标题/商品页信息，文件名只兜底
media_auto_processor_v7_history_split_cn.py-16-  9) v22 新增：成品目录平铺；封面和文案直接放在对应成品目录；文案+话题合并成一个「文案.txt」；3.程序文件只放上传/已处理/失败，不放日志和Excel备份
media_auto_processor_v7_history_split_cn.py-17- 10) v1 稳定版：Excel 增加「任务分类」统一管理 线上图片/自拍图/线上视频/自拍视频；上传文件夹不再直接处理，先自动登记到 Excel，处理完成后再归档，方便管理自拍素材
media_auto_processor_v7_history_split_cn.py-18-
media_auto_processor_v7_history_split_cn.py-19-依赖：
media_auto_processor_v7_history_split_cn.py:20:  pip install openpyxl requests pillow numpy
media_auto_processor_v7_history_split_cn.py-21-另外需要：
media_auto_processor_v7_history_split_cn.py-22-  ffmpeg 加入 PATH
media_auto_processor_v7_history_split_cn.py-23-  yt-dlp 加入 PATH
media_auto_processor_v7_history_split_cn.py-24-
media_auto_processor_v7_history_split_cn.py-25-DeepSeek Key：
media_auto_processor_v7_history_split_cn.py-26-  Windows PowerShell:
media_auto_processor_v7_history_split_cn.py-27-  setx DEEPSEEK_API_KEY "你的key"
media_auto_processor_v7_history_split_cn.py-28-
media_auto_processor_v7_history_split_cn.py-29-使用：
media_auto_processor_v7_history_split_cn.py-30-  python media_auto_processor_v7_history_split_cn.py
media_auto_processor_v7_history_split_cn.py-31-"""
media_auto_processor_v7_history_split_cn.py-32-
media_auto_processor_v7_history_split_cn.py-33-import os
media_auto_processor_v7_history_split_cn.py-34-import re
media_auto_processor_v7_history_split_cn.py-35-import json
media_auto_processor_v7_history_split_cn.py-36-import time
media_auto_processor_v7_history_split_cn.py-37-import shutil
media_auto_processor_v7_history_split_cn.py-38-import hashlib
media_auto_processor_v7_history_split_cn.py-39-import logging
media_auto_processor_v7_history_split_cn.py-40-import subprocess
media_auto_processor_v7_history_split_cn.py-41-import zipfile
media_auto_processor_v7_history_split_cn.py-42-import zlib
media_auto_processor_v7_history_split_cn.py-43-import xml.etree.ElementTree as ET
media_auto_processor_v7_history_split_cn.py-44-from html import unescape
media_auto_processor_v7_history_split_cn.py-45-from datetime import datetime
media_auto_processor_v7_history_split_cn.py-46-from urllib.parse import urlparse, unquote, parse_qs, urljoin, urlsplit, urlunsplit, parse_qsl, urlencode
media_auto_processor_v7_history_split_cn.py-47-
media_auto_processor_v7_history_split_cn.py-48-import requests
media_auto_processor_v7_history_split_cn.py-49-import random
media_auto_processor_v7_history_split_cn.py-50-import numpy as np
media_auto_processor_v7_history_split_cn.py:51:from openpyxl import load_workbook, Workbook
media_auto_processor_v7_history_split_cn.py:52:from openpyxl.utils.exceptions import InvalidFileException
media_auto_processor_v7_history_split_cn.py:53:from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
media_auto_processor_v7_history_split_cn.py:54:from openpyxl.utils import get_column_letter
media_auto_processor_v7_history_split_cn.py:55:from openpyxl.worksheet.datavalidation import DataValidation
media_auto_processor_v7_history_split_cn.py-56-from PIL import Image, ImageOps, ImageDraw, ImageFont, ImageFilter, ImageEnhance
media_auto_processor_v7_history_split_cn.py-57-
media_auto_processor_v7_history_split_cn.py-58-
media_auto_processor_v7_history_split_cn.py-59-# ============================================================
media_auto_processor_v7_history_split_cn.py-60-# 基础配置：主要改这里
media_auto_processor_v7_history_split_cn.py-61-# ============================================================
media_auto_processor_v7_history_split_cn.py-62-SHEET_NAME = "任务队列"
media_auto_processor_v7_history_split_cn.py-63-
media_auto_processor_v7_history_split_cn.py-64-# ============================================================
media_auto_processor_v7_history_split_cn.py-65-# 相对路径 / 可迁移路径配置 v3
media_auto_processor_v7_history_split_cn.py-66-# 当前代码文件夹：...\videoTranslatePJ\deep-plus-05-22-V11
media_auto_processor_v7_history_split_cn.py-67-# 输出文件夹：    ...\kuakeBackup
media_auto_processor_v7_history_split_cn.py-68-# 迁移电脑时，只要保持 videoTranslatePJ 和 kuakeBackup 在同一上级目录下即可。
media_auto_processor_v7_history_split_cn.py-69-# ============================================================
media_auto_processor_v7_history_split_cn.py-70-from pathlib import Path
media_auto_processor_v7_history_split_cn.py-71-import sys
media_auto_processor_v7_history_split_cn.py-72-
media_auto_processor_v7_history_split_cn.py-73-for _stream in (getattr(sys, "stdout", None), getattr(sys, "stderr", None)):
media_auto_processor_v7_history_split_cn.py-74-    try:
media_auto_processor_v7_history_split_cn.py-75-        _stream.reconfigure(encoding="utf-8", errors="replace")
media_auto_processor_v7_history_split_cn.py-76-    except Exception:
media_auto_processor_v7_history_split_cn.py-77-        pass
media_auto_processor_v7_history_split_cn.py-78-
media_auto_processor_v7_history_split_cn.py-79-PROJECT_ROOT = Path(__file__).resolve().parent
media_auto_processor_v7_history_split_cn.py-80-PORTABLE_ROOT = PROJECT_ROOT.parent.parent
media_auto_processor_v7_history_split_cn.py-81-SYNC_OUTPUT_DIR = str(PORTABLE_ROOT / "kuakeBackup")
media_auto_processor_v7_history_split_cn.py-82-
media_auto_processor_v7_history_split_cn.py-83-WEB_DB_MODE = os.getenv("MEDIA_WEB_MODE", "").strip() == "1"
media_auto_processor_v7_history_split_cn.py-84-
media_auto_processor_v7_history_split_cn.py-85-# 本地程序工作目录：日志、备份、临时原始素材留在代码目录里
media_auto_processor_v7_history_split_cn.py-86-BASE_DIR = str(PROJECT_ROOT / "media_project")
media_auto_processor_v7_history_split_cn.py-87-
media_auto_processor_v7_history_split_cn.py-88-EXCEL_PATH = os.path.join(SYNC_OUTPUT_DIR, "视频图片任务模板_v1.xlsx")
media_auto_processor_v7_history_split_cn.py-89-HISTORY_EXCEL_PATH = os.path.join(SYNC_OUTPUT_DIR, "视频图片任务历史_v1.xlsx")
media_auto_processor_v7_history_split_cn.py-90-
media_auto_processor_v7_history_split_cn.py-91-# 程序中转目录：把上传/已处理/失败统一收到「3.程序文件」里
media_auto_processor_v7_history_split_cn.py-92-PROGRAM_DIR = os.path.join(SYNC_OUTPUT_DIR, "3.程序文件")
media_auto_processor_v7_history_split_cn.py-93-
media_auto_processor_v7_history_split_cn.py-94-# 将绝对路径写入 Excel/DB 前转换成从 kuakeBackup 开始的相对路径，方便迁移电脑
media_auto_processor_v7_history_split_cn.py-95-OLD_OUTPUT_ROOTS = [
media_auto_processor_v7_history_split_cn.py-96-    r"kuakeBackup",
media_auto_processor_v7_history_split_cn.py-97-    r"kuakeBackup",
media_auto_processor_v7_history_split_cn.py-98-]
media_auto_processor_v7_history_split_cn.py-99-
media_auto_processor_v7_history_split_cn.py-100-def _norm_for_compare(p):
media_auto_processor_v7_history_split_cn.py-101-    return str(p).replace("/", "\\").rstrip("\\")
media_auto_processor_v7_history_split_cn.py-102-
media_auto_processor_v7_history_split_cn.py-103-def to_portable_path(value):
media_auto_processor_v7_history_split_cn.py-104-    """写入 Excel/DB 用：kuakeBackup\\1.图片 -> kuakeBackup\\1.图片"""
media_auto_processor_v7_history_split_cn.py-105-    if value is None:
media_auto_processor_v7_history_split_cn.py-106-        return value
media_auto_processor_v7_history_split_cn.py-107-    s = str(value)
media_auto_processor_v7_history_split_cn.py-108-    if not s:
media_auto_processor_v7_history_split_cn.py-109-        return s
media_auto_processor_v7_history_split_cn.py-110-    s2 = s.replace("/", "\\")
media_auto_processor_v7_history_split_cn.py-111-    for old in OLD_OUTPUT_ROOTS:
media_auto_processor_v7_history_split_cn.py-112-        old2 = old.replace("/", "\\").rstrip("\\")
media_auto_processor_v7_history_split_cn.py-113-        if s2.lower().startswith(old2.lower() + "\\"):
media_auto_processor_v7_history_split_cn.py-114-            return "kuakeBackup" + s2[len(old2):]
media_auto_processor_v7_history_split_cn.py-115-        if s2.lower() == old2.lower():
media_auto_processor_v7_history_split_cn.py-116-            return "kuakeBackup"
media_auto_processor_v7_history_split_cn.py-117-    sync2 = _norm_for_compare(SYNC_OUTPUT_DIR)
media_auto_processor_v7_history_split_cn.py-118-    if s2.lower().startswith(sync2.lower() + "\\"):
media_auto_processor_v7_history_split_cn.py-119-        return "kuakeBackup" + s2[len(sync2):]
media_auto_processor_v7_history_split_cn.py-120-    if s2.lower() == sync2.lower():
media_auto_processor_v7_history_split_cn.py-121-        return "kuakeBackup"
media_auto_processor_v7_history_split_cn.py-122-    root2 = _norm_for_compare(PORTABLE_ROOT)
media_auto_processor_v7_history_split_cn.py-123-    if s2.lower().startswith(root2.lower() + "\\"):
media_auto_processor_v7_history_split_cn.py-124-        return s2[len(root2)+1:]
media_auto_processor_v7_history_split_cn.py-125-    return s
media_auto_processor_v7_history_split_cn.py-126-
media_auto_processor_v7_history_split_cn.py-127-def resolve_portable_path(value):
media_auto_processor_v7_history_split_cn.py-128-    """读取 Excel/DB 用：kuakeBackup\\1.图片 -> 当前电脑的真实绝对路径"""
media_auto_processor_v7_history_split_cn.py-129-    if value is None:
media_auto_processor_v7_history_split_cn.py-130-        return value
media_auto_processor_v7_history_split_cn.py-131-    s = str(value).strip()
media_auto_processor_v7_history_split_cn.py-132-    if not s:
media_auto_processor_v7_history_split_cn.py-133-        return s
media_auto_processor_v7_history_split_cn.py-134-    s2 = s.replace("/", "\\")
media_auto_processor_v7_history_split_cn.py-135-    if s2.lower() == "kuakeBackup":
--
media_auto_processor_v7_history_split_cn.py-652-    return list(WATERMARKS.items())
media_auto_processor_v7_history_split_cn.py-653-
media_auto_processor_v7_history_split_cn.py-654-
media_auto_processor_v7_history_split_cn.py-655-def get_image_output_watermarks(big_category):
media_auto_processor_v7_history_split_cn.py-656-    if is_no_watermark_only_image_category(big_category):
media_auto_processor_v7_history_split_cn.py-657-        original = dict(WATERMARKS["original"])
media_auto_processor_v7_history_split_cn.py-658-        original["folder"] = "1.原图"
media_auto_processor_v7_history_split_cn.py-659-        no_wm = dict(WATERMARKS["no_watermark"])
media_auto_processor_v7_history_split_cn.py-660-        no_wm["folder"] = "2.无水印"
media_auto_processor_v7_history_split_cn.py-661-        no_wm["mode"] = "copy"
media_auto_processor_v7_history_split_cn.py-662-        return [("original", original), ("no_watermark", no_wm)]
media_auto_processor_v7_history_split_cn.py-663-    return list(WATERMARKS.items())
media_auto_processor_v7_history_split_cn.py-664-
media_auto_processor_v7_history_split_cn.py-665-
media_auto_processor_v7_history_split_cn.py-666-def normalize_seq(seq, task_id=None):
media_auto_processor_v7_history_split_cn.py-667-    try:
media_auto_processor_v7_history_split_cn.py-668-        return f"{int(seq):03d}"
media_auto_processor_v7_history_split_cn.py-669-    except Exception:
media_auto_processor_v7_history_split_cn.py-670-        return md5_short(task_id or datetime.now().strftime("%Y%m%d_%H%M%S"), 3)
media_auto_processor_v7_history_split_cn.py-671-
media_auto_processor_v7_history_split_cn.py-672-
media_auto_processor_v7_history_split_cn.py-673-def build_output_filename(product_name, watermark_suffix, task_id, ext, seq=None):
media_auto_processor_v7_history_split_cn.py-674-    """v15 文件名：年月日_时分秒_商品名_编号_类型.ext
media_auto_processor_v7_history_split_cn.py-675-    示例：20260514_153022_昭和纯喫茶护手霜_001_chibakanna.jpg
media_auto_processor_v7_history_split_cn.py-676-    """
media_auto_processor_v7_history_split_cn.py-677-    name = safe_filename(product_name, 40, "商品")
media_auto_processor_v7_history_split_cn.py-678-    date_part = task_date_compact(task_id)
media_auto_processor_v7_history_split_cn.py-679-    time_part = task_time_compact(task_id)
media_auto_processor_v7_history_split_cn.py-680-    seq_part = normalize_seq(seq, task_id)
media_auto_processor_v7_history_split_cn.py-681-    return f"{date_part}_{time_part}_{name}_{seq_part}_{watermark_suffix}{ext}"
media_auto_processor_v7_history_split_cn.py-682-
media_auto_processor_v7_history_split_cn.py-683-
media_auto_processor_v7_history_split_cn.py-684-def build_base_filename(product_name, task_id, seq=None):
media_auto_processor_v7_history_split_cn.py-685-    """同一个商品的一组文件共用基础名，方便 Windows 排序后自动挨在一起。
media_auto_processor_v7_history_split_cn.py-686-    示例：20260514_153022_三丽鸥翻盖手机唇釉盘_001
media_auto_processor_v7_history_split_cn.py-687-    """
media_auto_processor_v7_history_split_cn.py-688-    name = safe_filename(product_name, 40, "商品")
media_auto_processor_v7_history_split_cn.py-689-    date_part = task_date_compact(task_id)
media_auto_processor_v7_history_split_cn.py-690-    time_part = task_time_compact(task_id)
media_auto_processor_v7_history_split_cn.py-691-    seq_part = normalize_seq(seq, task_id)
media_auto_processor_v7_history_split_cn.py-692-    return f"{date_part}_{time_part}_{name}_{seq_part}"
media_auto_processor_v7_history_split_cn.py-693-
media_auto_processor_v7_history_split_cn.py-694-
media_auto_processor_v7_history_split_cn.py-695-# ============================================================
media_auto_processor_v7_history_split_cn.py-696-# Excel 工具
media_auto_processor_v7_history_split_cn.py-697-# ============================================================
media_auto_processor_v7_history_split_cn.py-698-EXCEL_RECOVERABLE_ERRORS = (
media_auto_processor_v7_history_split_cn.py-699-    zipfile.BadZipFile,
media_auto_processor_v7_history_split_cn.py-700-    EOFError,
media_auto_processor_v7_history_split_cn.py-701-    zlib.error,
media_auto_processor_v7_history_split_cn.py-702-    OSError,
media_auto_processor_v7_history_split_cn.py-703-    ValueError,
media_auto_processor_v7_history_split_cn.py-704-    ET.ParseError,
media_auto_processor_v7_history_split_cn.py-705-    InvalidFileException,
media_auto_processor_v7_history_split_cn.py-706-    KeyError,
media_auto_processor_v7_history_split_cn.py-707-)
media_auto_processor_v7_history_split_cn.py-708-
media_auto_processor_v7_history_split_cn.py-709-
media_auto_processor_v7_history_split_cn.py-710-def _broken_backup_path(path):
media_auto_processor_v7_history_split_cn.py-711-    root, ext = os.path.splitext(path)
media_auto_processor_v7_history_split_cn.py-712-    ext = ext or ".xlsx"
media_auto_processor_v7_history_split_cn.py-713-    return f"{root}.broken_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}"
media_auto_processor_v7_history_split_cn.py-714-
media_auto_processor_v7_history_split_cn.py-715-
media_auto_processor_v7_history_split_cn.py-716-def _backup_broken_excel(path, reason):
media_auto_processor_v7_history_split_cn.py-717-    if not os.path.exists(path):
media_auto_processor_v7_history_split_cn.py-718-        return ""
media_auto_processor_v7_history_split_cn.py-719-    backup_path = _broken_backup_path(path)
media_auto_processor_v7_history_split_cn.py-720-    try:
media_auto_processor_v7_history_split_cn.py-721-        shutil.copy2(path, backup_path)
media_auto_processor_v7_history_split_cn.py-722-        logging.warning(
media_auto_processor_v7_history_split_cn.py-723-            "Excel损坏，已备份。path=%s error_type=%s error=%s backup=%s",
media_auto_processor_v7_history_split_cn.py-724-            path, type(reason).__name__, reason, backup_path,
media_auto_processor_v7_history_split_cn.py-725-        )
media_auto_processor_v7_history_split_cn.py-726-        return backup_path
media_auto_processor_v7_history_split_cn.py-727-    except Exception as exc:
media_auto_processor_v7_history_split_cn.py-728-        logging.warning("Excel损坏备份失败。path=%s error_type=%s error=%s backup_error=%s", path, type(reason).__name__, reason, exc)
media_auto_processor_v7_history_split_cn.py-729-        return ""
media_auto_processor_v7_history_split_cn.py-730-
media_auto_processor_v7_history_split_cn.py-731-
media_auto_processor_v7_history_split_cn.py:732:def safe_load_workbook(path, **kwargs):
media_auto_processor_v7_history_split_cn.py-733-    try:
media_auto_processor_v7_history_split_cn.py:734:        return load_workbook(path, **kwargs)
media_auto_processor_v7_history_split_cn.py-735-    except EXCEL_RECOVERABLE_ERRORS:
media_auto_processor_v7_history_split_cn.py-736-        raise
media_auto_processor_v7_history_split_cn.py-737-
media_auto_processor_v7_history_split_cn.py-738-
media_auto_processor_v7_history_split_cn.py:739:def backup_excel():
media_auto_processor_v7_history_split_cn.py-740-    if not os.path.exists(EXCEL_PATH):
media_auto_processor_v7_history_split_cn.py-741-        return
media_auto_processor_v7_history_split_cn.py-742-    os.makedirs(BACKUP_DIR, exist_ok=True)
media_auto_processor_v7_history_split_cn.py-743-    backup_name = f"Excel备份_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.path.basename(EXCEL_PATH)}"
media_auto_processor_v7_history_split_cn.py-744-    backup_path = os.path.join(BACKUP_DIR, backup_name)
media_auto_processor_v7_history_split_cn.py-745-    try:
media_auto_processor_v7_history_split_cn.py-746-        shutil.copy2(EXCEL_PATH, backup_path)
media_auto_processor_v7_history_split_cn.py-747-        logging.info("已备份 Excel：%s", backup_path)
media_auto_processor_v7_history_split_cn.py-748-    except OSError as exc:
media_auto_processor_v7_history_split_cn.py-749-        logging.warning("Excel备份失败但不阻断处理。path=%s error_type=%s error=%s", EXCEL_PATH, type(exc).__name__, exc)
media_auto_processor_v7_history_split_cn.py-750-
media_auto_processor_v7_history_split_cn.py-751-
media_auto_processor_v7_history_split_cn.py-752-def get_header_map(ws):
media_auto_processor_v7_history_split_cn.py-753-    header_map = {}
media_auto_processor_v7_history_split_cn.py-754-    for col in range(1, ws.max_column + 1):
media_auto_processor_v7_history_split_cn.py-755-        value = ws.cell(row=1, column=col).value
media_auto_processor_v7_history_split_cn.py-756-        if value:
media_auto_processor_v7_history_split_cn.py-757-            header_map[str(value).strip()] = col
media_auto_processor_v7_history_split_cn.py-758-    return header_map
media_auto_processor_v7_history_split_cn.py-759-
media_auto_processor_v7_history_split_cn.py-760-
media_auto_processor_v7_history_split_cn.py-761-def ensure_columns(ws, required_headers):
media_auto_processor_v7_history_split_cn.py-762-    header_map = get_header_map(ws)
media_auto_processor_v7_history_split_cn.py-763-    next_col = ws.max_column + 1
media_auto_processor_v7_history_split_cn.py-764-    for header in required_headers:
media_auto_processor_v7_history_split_cn.py-765-        if header not in header_map:
media_auto_processor_v7_history_split_cn.py-766-            ws.cell(row=1, column=next_col, value=header)
media_auto_processor_v7_history_split_cn.py-767-            header_map[header] = next_col
media_auto_processor_v7_history_split_cn.py-768-            next_col += 1
media_auto_processor_v7_history_split_cn.py-769-    return header_map
media_auto_processor_v7_history_split_cn.py-770-
media_auto_processor_v7_history_split_cn.py-771-
media_auto_processor_v7_history_split_cn.py-772-def normalize_legacy_headers(ws):
media_auto_processor_v7_history_split_cn.py-773-    header_map = get_header_map(ws)
media_auto_processor_v7_history_split_cn.py-774-    old_col = header_map.get("原链接")
media_auto_processor_v7_history_split_cn.py-775-    new_col = header_map.get("原视频链接")
media_auto_processor_v7_history_split_cn.py-776-    if old_col and not new_col:
media_auto_processor_v7_history_split_cn.py-777-        ws.cell(row=1, column=old_col, value="原视频链接")
media_auto_processor_v7_history_split_cn.py-778-        return get_header_map(ws)
media_auto_processor_v7_history_split_cn.py-779-    if old_col and new_col:
media_auto_processor_v7_history_split_cn.py-780-        for r in range(2, ws.max_row + 1):
media_auto_processor_v7_history_split_cn.py-781-            old_v = ws.cell(row=r, column=old_col).value
media_auto_processor_v7_history_split_cn.py-782-            new_v = ws.cell(row=r, column=new_col).value
media_auto_processor_v7_history_split_cn.py-783-            if old_v and not new_v:
media_auto_processor_v7_history_split_cn.py-784-                ws.cell(row=r, column=new_col, value=old_v)
media_auto_processor_v7_history_split_cn.py-785-    return get_header_map(ws)
media_auto_processor_v7_history_split_cn.py-786-
media_auto_processor_v7_history_split_cn.py-787-
media_auto_processor_v7_history_split_cn.py-788-def style_task_sheet(ws, headers):
media_auto_processor_v7_history_split_cn.py-789-    manual_headers = {
media_auto_processor_v7_history_split_cn.py-790-        "日期", "任务分类", "图片/视频分量", "原视频链接", "图片链接", "本地图片路径", "商品名",
media_auto_processor_v7_history_split_cn.py-791-        "原视频语言", "指定处理时间段", "发布账号", "备注", "是否重新处理", "crf", "preset",
media_auto_processor_v7_history_split_cn.py-792-        "是否去除已有水印",
media_auto_processor_v7_history_split_cn.py-793-    }
media_auto_processor_v7_history_split_cn.py-794-    manual_fill = PatternFill("solid", fgColor="FFF2CC")
media_auto_processor_v7_history_split_cn.py-795-    machine_fill = PatternFill("solid", fgColor="D9EAF7")
media_auto_processor_v7_history_split_cn.py-796-    header_font = Font(bold=True, color="000000")
media_auto_processor_v7_history_split_cn.py-797-    thin = Side(style="thin", color="D9D9D9")
media_auto_processor_v7_history_split_cn.py-798-    border = Border(left=thin, right=thin, top=thin, bottom=thin)
media_auto_processor_v7_history_split_cn.py-799-    for col, header in enumerate(headers, start=1):
media_auto_processor_v7_history_split_cn.py-800-        c = ws.cell(row=1, column=col)
media_auto_processor_v7_history_split_cn.py-801-        c.fill = manual_fill if header in manual_headers else machine_fill
media_auto_processor_v7_history_split_cn.py-802-        c.font = header_font
media_auto_processor_v7_history_split_cn.py-803-        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
media_auto_processor_v7_history_split_cn.py-804-        c.border = border
media_auto_processor_v7_history_split_cn.py-805-        width = 16
media_auto_processor_v7_history_split_cn.py-806-        if header in ["原视频链接", "图片链接", "本地图片路径", "备注", "失败原因", "原文案路径", "中文文案路径"]:
media_auto_processor_v7_history_split_cn.py-807-            width = 34
media_auto_processor_v7_history_split_cn.py-808-        elif "路径" in header:
media_auto_processor_v7_history_split_cn.py-809-            width = 34
media_auto_processor_v7_history_split_cn.py-810-        elif header in ["商品名", "识别商品名", "标题", "输出大分类", "任务分类"]:
media_auto_processor_v7_history_split_cn.py-811-            width = 22
media_auto_processor_v7_history_split_cn.py-812-        ws.column_dimensions[get_column_letter(col)].width = width
media_auto_processor_v7_history_split_cn.py-813-    ws.row_dimensions[1].height = 36
media_auto_processor_v7_history_split_cn.py-814-    ws.freeze_panes = "A2"
media_auto_processor_v7_history_split_cn.py-815-
media_auto_processor_v7_history_split_cn.py-816-
media_auto_processor_v7_history_split_cn.py-817-def get_cell(ws, row, header_map, header):
media_auto_processor_v7_history_split_cn.py-818-    col = header_map.get(header)
media_auto_processor_v7_history_split_cn.py-819-    if not col:
--
media_auto_processor_v7_history_split_cn.py-2873-            old_note = get_cell(ws, row, header_map, "备注")
media_auto_processor_v7_history_split_cn.py-2874-            set_cell(ws, row, header_map, "备注", (old_note + " | " if old_note else "") + f"上传源已归档：{archived_path}")
media_auto_processor_v7_history_split_cn.py-2875-    return seq_counter
media_auto_processor_v7_history_split_cn.py-2876-
media_auto_processor_v7_history_split_cn.py-2877-
media_auto_processor_v7_history_split_cn.py-2878-def process_row(ws, row, header_map, seq_counter):
media_auto_processor_v7_history_split_cn.py-2879-    main_link = get_cell(ws, row, header_map, "原视频链接")
media_auto_processor_v7_history_split_cn.py-2880-    image_link = get_cell(ws, row, header_map, "图片链接")
media_auto_processor_v7_history_split_cn.py-2881-    local_path = get_cell(ws, row, header_map, "本地图片路径")
media_auto_processor_v7_history_split_cn.py-2882-    kind = get_cell(ws, row, header_map, "图片/视频分量")
media_auto_processor_v7_history_split_cn.py-2883-    task_category = get_cell(ws, row, header_map, "任务分类")
media_auto_processor_v7_history_split_cn.py-2884-
media_auto_processor_v7_history_split_cn.py-2885-    source = image_link or local_path or main_link
media_auto_processor_v7_history_split_cn.py-2886-    if not source:
media_auto_processor_v7_history_split_cn.py-2887-        return seq_counter
media_auto_processor_v7_history_split_cn.py-2888-
media_auto_processor_v7_history_split_cn.py-2889-    status = get_cell(ws, row, header_map, "处理状态")
media_auto_processor_v7_history_split_cn.py-2890-    force_reprocess = get_cell(ws, row, header_map, "是否重新处理")
media_auto_processor_v7_history_split_cn.py-2891-    if not should_process(status, force_reprocess):
media_auto_processor_v7_history_split_cn.py-2892-        logging.info("跳过第 %s 行，状态：%s", row, status)
media_auto_processor_v7_history_split_cn.py-2893-        return seq_counter
media_auto_processor_v7_history_split_cn.py-2894-
media_auto_processor_v7_history_split_cn.py-2895-    try:
media_auto_processor_v7_history_split_cn.py-2896-        media_type = media_type_from_task_category(task_category) or guess_media_type(kind, main_link, image_link, local_path)
media_auto_processor_v7_history_split_cn.py-2897-        if not kind and "图片/视频分量" in header_map:
media_auto_processor_v7_history_split_cn.py-2898-            set_cell(ws, row, header_map, "图片/视频分量", "图片" if media_type == "image" else "视频")
media_auto_processor_v7_history_split_cn.py-2899-        logging.info("开始处理第 %s 行，任务分类：%s，识别类型：%s，source=%s", row, task_category, media_type, source)
media_auto_processor_v7_history_split_cn.py-2900-        if media_type == "image":
media_auto_processor_v7_history_split_cn.py-2901-            return process_image_row(ws, row, header_map, seq_counter, source)
media_auto_processor_v7_history_split_cn.py-2902-        if local_path and os.path.splitext(local_path)[1].lower() in VIDEO_EXTS:
media_auto_processor_v7_history_split_cn.py-2903-            return process_video_row(ws, row, header_map, seq_counter, local_path=local_path)
media_auto_processor_v7_history_split_cn.py-2904-        return process_video_row(ws, row, header_map, seq_counter, url=main_link)
media_auto_processor_v7_history_split_cn.py-2905-    except Exception as e:
media_auto_processor_v7_history_split_cn.py-2906-        logging.exception("第 %s 行处理失败", row)
media_auto_processor_v7_history_split_cn.py-2907-        set_cell(ws, row, header_map, "处理状态", "失败")
media_auto_processor_v7_history_split_cn.py-2908-        set_cell(ws, row, header_map, "失败原因", str(e))
media_auto_processor_v7_history_split_cn.py-2909-        set_cell(ws, row, header_map, "最后处理时间", now_str())
media_auto_processor_v7_history_split_cn.py-2910-        return seq_counter
media_auto_processor_v7_history_split_cn.py-2911-
media_auto_processor_v7_history_split_cn.py-2912-
media_auto_processor_v7_history_split_cn.py-2913-
media_auto_processor_v7_history_split_cn.py-2914-
media_auto_processor_v7_history_split_cn.py-2915-def archive_uploaded_source_if_needed(source_path, media_type):
media_auto_processor_v7_history_split_cn.py-2916-    """Excel 处理完成后，把 3.程序文件\上传图片/上传视频 里的源文件移到已处理目录。"""
media_auto_processor_v7_history_split_cn.py-2917-    if not source_path or not os.path.exists(source_path):
media_auto_processor_v7_history_split_cn.py-2918-        return ""
media_auto_processor_v7_history_split_cn.py-2919-    try:
media_auto_processor_v7_history_split_cn.py-2920-        abs_src = os.path.abspath(source_path)
media_auto_processor_v7_history_split_cn.py-2921-        if media_type == "image":
media_auto_processor_v7_history_split_cn.py-2922-            watch_root = os.path.abspath(IMAGE_WATCH_DIR)
media_auto_processor_v7_history_split_cn.py-2923-            archive_root = IMAGE_ARCHIVE_DIR
media_auto_processor_v7_history_split_cn.py-2924-            label = "图片"
media_auto_processor_v7_history_split_cn.py-2925-        else:
media_auto_processor_v7_history_split_cn.py-2926-            watch_root = os.path.abspath(VIDEO_WATCH_DIR)
media_auto_processor_v7_history_split_cn.py-2927-            archive_root = VIDEO_ARCHIVE_DIR
media_auto_processor_v7_history_split_cn.py-2928-            label = "视频"
media_auto_processor_v7_history_split_cn.py-2929-        try:
media_auto_processor_v7_history_split_cn.py-2930-            common = os.path.commonpath([abs_src, watch_root])
media_auto_processor_v7_history_split_cn.py-2931-        except Exception:
media_auto_processor_v7_history_split_cn.py-2932-            common = ""
media_auto_processor_v7_history_split_cn.py-2933-        if common != watch_root:
media_auto_processor_v7_history_split_cn.py-2934-            return ""
media_auto_processor_v7_history_split_cn.py-2935-        os.makedirs(archive_root, exist_ok=True)
media_auto_processor_v7_history_split_cn.py-2936-        base = os.path.basename(source_path)
media_auto_processor_v7_history_split_cn.py-2937-        dst = os.path.join(archive_root, f"{today_compact()}_{safe_filename(base, 80, label)}")
media_auto_processor_v7_history_split_cn.py-2938-        # 避免同名覆盖
media_auto_processor_v7_history_split_cn.py-2939-        if os.path.exists(dst):
media_auto_processor_v7_history_split_cn.py-2940-            name, ext = os.path.splitext(dst)
media_auto_processor_v7_history_split_cn.py-2941-            dst = f"{name}_{datetime.now().strftime('%H%M%S')}{ext}"
media_auto_processor_v7_history_split_cn.py-2942-        shutil.move(source_path, dst)
media_auto_processor_v7_history_split_cn.py-2943-        logging.info("上传%s已归档：%s", label, dst)
media_auto_processor_v7_history_split_cn.py-2944-        return dst
media_auto_processor_v7_history_split_cn.py-2945-    except Exception as e:
media_auto_processor_v7_history_split_cn.py-2946-        logging.warning("上传源文件归档失败：%s", e)
media_auto_processor_v7_history_split_cn.py-2947-        return ""
media_auto_processor_v7_history_split_cn.py-2948-
media_auto_processor_v7_history_split_cn.py-2949-# ============================================================
media_auto_processor_v7_history_split_cn.py-2950-# 文件夹监听：上传图片 / 上传视频
media_auto_processor_v7_history_split_cn.py-2951-# ============================================================
media_auto_processor_v7_history_split_cn.py-2952-
media_auto_processor_v7_history_split_cn.py:2953:def append_uploads_to_excel():
media_auto_processor_v7_history_split_cn.py-2954-    """把上传文件夹中的自拍图/自拍视频先登记到 Excel，避免自拍素材绕过 Excel 管理。"""
media_auto_processor_v7_history_split_cn.py:2955:    ensure_excel_template()
media_auto_processor_v7_history_split_cn.py:2956:    wb = load_workbook(EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-2957-    if SHEET_NAME not in wb.sheetnames:
media_auto_processor_v7_history_split_cn.py-2958-        raise RuntimeError(f"Excel 中找不到 Sheet：{SHEET_NAME}")
media_auto_processor_v7_history_split_cn.py-2959-    ws = wb[SHEET_NAME]
media_auto_processor_v7_history_split_cn.py-2960-    normalize_legacy_headers(ws)
media_auto_processor_v7_history_split_cn.py-2961-    header_map = ensure_columns(ws, get_required_headers())
media_auto_processor_v7_history_split_cn.py-2962-    style_task_sheet(ws, get_required_headers())
media_auto_processor_v7_history_split_cn.py-2963-    hide_machine_columns(ws, get_task_visible_headers())
media_auto_processor_v7_history_split_cn.py-2964-
media_auto_processor_v7_history_split_cn.py-2965-    # 已经登记过的本地路径，避免重复添加
media_auto_processor_v7_history_split_cn.py-2966-    local_col = header_map.get("本地图片路径")
media_auto_processor_v7_history_split_cn.py-2967-    registered = set()
media_auto_processor_v7_history_split_cn.py-2968-    if local_col:
media_auto_processor_v7_history_split_cn.py-2969-        for r in range(2, ws.max_row + 1):
media_auto_processor_v7_history_split_cn.py-2970-            v = ws.cell(row=r, column=local_col).value
media_auto_processor_v7_history_split_cn.py-2971-            if v:
media_auto_processor_v7_history_split_cn.py-2972-                registered.add(os.path.abspath(str(v)))
media_auto_processor_v7_history_split_cn.py-2973-
media_auto_processor_v7_history_split_cn.py-2974-    def add_one(src, task_category, kind_text):
media_auto_processor_v7_history_split_cn.py-2975-        abs_src = os.path.abspath(src)
media_auto_processor_v7_history_split_cn.py-2976-        if abs_src in registered:
media_auto_processor_v7_history_split_cn.py-2977-            return False
media_auto_processor_v7_history_split_cn.py-2978-        if not wait_file_stable(src):
media_auto_processor_v7_history_split_cn.py-2979-            logging.warning("上传文件未稳定，暂不登记：%s", src)
media_auto_processor_v7_history_split_cn.py-2980-            return False
media_auto_processor_v7_history_split_cn.py-2981-        r = ws.max_row + 1
media_auto_processor_v7_history_split_cn.py-2982-        set_cell(ws, r, header_map, "日期", date_for_excel())
media_auto_processor_v7_history_split_cn.py-2983-        set_cell(ws, r, header_map, "任务分类", task_category)
media_auto_processor_v7_history_split_cn.py-2984-        set_cell(ws, r, header_map, "图片/视频分量", kind_text)
media_auto_processor_v7_history_split_cn.py-2985-        set_cell(ws, r, header_map, "本地图片路径", src)
media_auto_processor_v7_history_split_cn.py-2986-        set_cell(ws, r, header_map, "商品名", "")
media_auto_processor_v7_history_split_cn.py-2987-        set_cell(ws, r, header_map, "处理状态", "未处理")
media_auto_processor_v7_history_split_cn.py-2988-        set_cell(ws, r, header_map, "备注", "上传文件夹自动登记")
media_auto_processor_v7_history_split_cn.py-2989-        set_cell(ws, r, header_map, "Excel录入时间", now_str())
media_auto_processor_v7_history_split_cn.py-2990-        registered.add(abs_src)
media_auto_processor_v7_history_split_cn.py-2991-        logging.info("上传文件已登记到 Excel：%s", src)
media_auto_processor_v7_history_split_cn.py-2992-        return True
media_auto_processor_v7_history_split_cn.py-2993-
media_auto_processor_v7_history_split_cn.py-2994-    added = 0
media_auto_processor_v7_history_split_cn.py-2995-    os.makedirs(IMAGE_WATCH_DIR, exist_ok=True)
media_auto_processor_v7_history_split_cn.py-2996-    for name in os.listdir(IMAGE_WATCH_DIR):
media_auto_processor_v7_history_split_cn.py-2997-        src = os.path.join(IMAGE_WATCH_DIR, name)
media_auto_processor_v7_history_split_cn.py-2998-        if os.path.isfile(src) and os.path.splitext(name)[1].lower() in IMAGE_EXTS:
media_auto_processor_v7_history_split_cn.py-2999-            added += 1 if add_one(src, "自拍图", "图片") else 0
media_auto_processor_v7_history_split_cn.py-3000-
media_auto_processor_v7_history_split_cn.py-3001-    if ENABLE_VIDEO_WATCH_FOLDER:
media_auto_processor_v7_history_split_cn.py-3002-        os.makedirs(VIDEO_WATCH_DIR, exist_ok=True)
media_auto_processor_v7_history_split_cn.py-3003-        for name in os.listdir(VIDEO_WATCH_DIR):
media_auto_processor_v7_history_split_cn.py-3004-            src = os.path.join(VIDEO_WATCH_DIR, name)
media_auto_processor_v7_history_split_cn.py-3005-            if os.path.isfile(src) and os.path.splitext(name)[1].lower() in VIDEO_EXTS:
media_auto_processor_v7_history_split_cn.py-3006-                added += 1 if add_one(src, "自拍视频", "视频") else 0
media_auto_processor_v7_history_split_cn.py-3007-
media_auto_processor_v7_history_split_cn.py-3008-    if added:
media_auto_processor_v7_history_split_cn.py-3009-        _atomic_save_workbook(wb, EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3010-        logging.info("本轮新增登记上传文件：%s 个", added)
media_auto_processor_v7_history_split_cn.py:3011:    # Windows 上 openpyxl 不关闭工作簿时，后面马上重新打开 Excel 可能读不到新登记内容或被锁。
media_auto_processor_v7_history_split_cn.py-3012-    try:
media_auto_processor_v7_history_split_cn.py-3013-        wb.close()
media_auto_processor_v7_history_split_cn.py-3014-    except Exception:
media_auto_processor_v7_history_split_cn.py-3015-        pass
media_auto_processor_v7_history_split_cn.py-3016-    return added
media_auto_processor_v7_history_split_cn.py-3017-
media_auto_processor_v7_history_split_cn.py-3018-
media_auto_processor_v7_history_split_cn.py-3019-def process_watch_image_once():
media_auto_processor_v7_history_split_cn.py-3020-    for name in os.listdir(IMAGE_WATCH_DIR):
media_auto_processor_v7_history_split_cn.py-3021-        src = os.path.join(IMAGE_WATCH_DIR, name)
media_auto_processor_v7_history_split_cn.py-3022-        if not os.path.isfile(src):
media_auto_processor_v7_history_split_cn.py-3023-            continue
media_auto_processor_v7_history_split_cn.py-3024-        ext = os.path.splitext(name)[1].lower()
media_auto_processor_v7_history_split_cn.py-3025-        if ext not in IMAGE_EXTS:
media_auto_processor_v7_history_split_cn.py-3026-            continue
media_auto_processor_v7_history_split_cn.py-3027-
media_auto_processor_v7_history_split_cn.py-3028-        logging.info("检测到上传图片：%s", src)
media_auto_processor_v7_history_split_cn.py-3029-        try:
media_auto_processor_v7_history_split_cn.py-3030-            if not wait_file_stable(src):
media_auto_processor_v7_history_split_cn.py-3031-                raise RuntimeError("文件长时间未稳定，可能还在同步")
media_auto_processor_v7_history_split_cn.py-3032-
media_auto_processor_v7_history_split_cn.py-3033-            task_id = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{md5_short(src, 6)}"
media_auto_processor_v7_history_split_cn.py-3034-            seq_value = "001"
media_auto_processor_v7_history_split_cn.py-3035-            product_name = build_product_name("", os.path.splitext(name)[0], "图片")
media_auto_processor_v7_history_split_cn.py-3036-            task_original_dir = os.path.join(ORIGINAL_IMAGE_DIR, task_id)
media_auto_processor_v7_history_split_cn.py-3037-            os.makedirs(task_original_dir, exist_ok=True)
media_auto_processor_v7_history_split_cn.py-3038-            original_image_path = os.path.join(task_original_dir, f"source{ext if ext in IMAGE_EXTS else '.jpg'}")
media_auto_processor_v7_history_split_cn.py-3039-            shutil.copy2(src, original_image_path)
media_auto_processor_v7_history_split_cn.py-3040-
media_auto_processor_v7_history_split_cn.py-3041-            big_category = "自拍图"
media_auto_processor_v7_history_split_cn.py-3042-            for _, wm in WATERMARKS.items():
media_auto_processor_v7_history_split_cn.py-3043-                out_dir = build_final_dir("image", big_category, wm["folder"], task_id, product_name)
media_auto_processor_v7_history_split_cn.py-3044-                os.makedirs(out_dir, exist_ok=True)
media_auto_processor_v7_history_split_cn.py-3045-                if wm.get("mode") == "copy":
media_auto_processor_v7_history_split_cn.py-3046-                    out_name = build_output_filename(product_name, wm["suffix"], task_id, ".jpg", seq_value)
media_auto_processor_v7_history_split_cn.py-3047-                    shutil.copy2(original_image_path, os.path.join(out_dir, out_name))
media_auto_processor_v7_history_split_cn.py-3048-                    continue
media_auto_processor_v7_history_split_cn.py-3049-                for ratio_label in IMAGE_SELFIE_RATIOS:
media_auto_processor_v7_history_split_cn.py-3050-                    ratio_dir = os.path.join(out_dir, ratio_label)
media_auto_processor_v7_history_split_cn.py-3051-                    os.makedirs(ratio_dir, exist_ok=True)
media_auto_processor_v7_history_split_cn.py-3052-                    suffix = f"{wm['suffix']}_{ratio_label}"
media_auto_processor_v7_history_split_cn.py-3053-                    out_name = build_output_filename(product_name, suffix, task_id, ".jpg", seq_value)
media_auto_processor_v7_history_split_cn.py-3054-                    process_image(
media_auto_processor_v7_history_split_cn.py-3055-                        original_image_path,
media_auto_processor_v7_history_split_cn.py-3056-                        os.path.join(ratio_dir, out_name),
media_auto_processor_v7_history_split_cn.py-3057-                        wm["text"],
media_auto_processor_v7_history_split_cn.py-3058-                        remove_existing_wm=ENABLE_REMOVE_EXISTING_WATERMARK,
media_auto_processor_v7_history_split_cn.py-3059-                        variant="原图比例" if ratio_label == "原图比例" else "1比1完整入框",
media_auto_processor_v7_history_split_cn.py-3060-                    )
media_auto_processor_v7_history_split_cn.py-3061-
media_auto_processor_v7_history_split_cn.py-3062-            base_name = build_base_filename(product_name, task_id, seq_value)
media_auto_processor_v7_history_split_cn.py-3063-            image_copy_body = deepseek_copywriting(product_name)
media_auto_processor_v7_history_split_cn.py-3064-            for key in ["chibakanna", "zhaocaimao", "no_watermark"]:
media_auto_processor_v7_history_split_cn.py-3065-                wm = WATERMARKS[key]
media_auto_processor_v7_history_split_cn.py-3066-                out_dir = build_final_dir("image", big_category, wm["folder"], task_id, product_name)
media_auto_processor_v7_history_split_cn.py-3067-                if ENABLE_COVER_IMAGE:
media_auto_processor_v7_history_split_cn.py-3068-                    cover_wm = wm["text"] if key != "no_watermark" else ""
media_auto_processor_v7_history_split_cn.py-3069-                    make_xiaohongshu_cover(original_image_path, os.path.join(out_dir, f"{base_name}_封面.jpg"), product_name, title_text=product_name, watermark_text=cover_wm)
media_auto_processor_v7_history_split_cn.py-3070-                if ENABLE_HASHTAGS and key == PUBLISH_COPY_TARGET:
media_auto_processor_v7_history_split_cn.py-3071-                    write_publish_copy_file(out_dir, base_name, product_name, body_text=image_copy_body, source_text=product_name)
media_auto_processor_v7_history_split_cn.py-3072-
media_auto_processor_v7_history_split_cn.py-3073-            archive_path = os.path.join(IMAGE_ARCHIVE_DIR, f"{today_compact()}_{safe_filename(name, 80, '图片')}")
media_auto_processor_v7_history_split_cn.py-3074-            shutil.move(src, archive_path)
media_auto_processor_v7_history_split_cn.py-3075-            logging.info("上传图片处理完成，原图已归档：%s", archive_path)
media_auto_processor_v7_history_split_cn.py-3076-        except Exception as e:
media_auto_processor_v7_history_split_cn.py-3077-            logging.exception("上传图片处理失败：%s", src)
media_auto_processor_v7_history_split_cn.py-3078-            failed_path = os.path.join(IMAGE_FAILED_DIR, f"{today_compact()}_{safe_filename(name, 80, '图片')}")
media_auto_processor_v7_history_split_cn.py-3079-            try:
media_auto_processor_v7_history_split_cn.py-3080-                shutil.move(src, failed_path)
media_auto_processor_v7_history_split_cn.py-3081-            except Exception:
media_auto_processor_v7_history_split_cn.py-3082-                pass
media_auto_processor_v7_history_split_cn.py-3083-
media_auto_processor_v7_history_split_cn.py-3084-
media_auto_processor_v7_history_split_cn.py-3085-def process_watch_video_once():
media_auto_processor_v7_history_split_cn.py-3086-    if not ENABLE_VIDEO_WATCH_FOLDER:
media_auto_processor_v7_history_split_cn.py-3087-        return
media_auto_processor_v7_history_split_cn.py-3088-    for name in os.listdir(VIDEO_WATCH_DIR):
media_auto_processor_v7_history_split_cn.py-3089-        src = os.path.join(VIDEO_WATCH_DIR, name)
media_auto_processor_v7_history_split_cn.py-3090-        if not os.path.isfile(src):
media_auto_processor_v7_history_split_cn.py-3091-            continue
--
media_auto_processor_v7_history_split_cn.py-3133-                    write_publish_copy_file(out_dir, base_name, product_name, body_text=video_copy_body, source_text=product_name)
media_auto_processor_v7_history_split_cn.py-3134-
media_auto_processor_v7_history_split_cn.py-3135-            archive_path = os.path.join(VIDEO_ARCHIVE_DIR, f"{today_compact()}_{safe_filename(name, 80, '视频')}")
media_auto_processor_v7_history_split_cn.py-3136-            shutil.move(src, archive_path)
media_auto_processor_v7_history_split_cn.py-3137-            logging.info("上传视频处理完成，原视频已归档：%s", archive_path)
media_auto_processor_v7_history_split_cn.py-3138-        except Exception:
media_auto_processor_v7_history_split_cn.py-3139-            logging.exception("上传视频处理失败：%s", src)
media_auto_processor_v7_history_split_cn.py-3140-            failed_path = os.path.join(VIDEO_FAILED_DIR, f"{today_compact()}_{safe_filename(name, 80, '视频')}")
media_auto_processor_v7_history_split_cn.py-3141-            try:
media_auto_processor_v7_history_split_cn.py-3142-                shutil.move(src, failed_path)
media_auto_processor_v7_history_split_cn.py-3143-            except Exception:
media_auto_processor_v7_history_split_cn.py-3144-                pass
media_auto_processor_v7_history_split_cn.py-3145-
media_auto_processor_v7_history_split_cn.py-3146-
media_auto_processor_v7_history_split_cn.py-3147-# ============================================================
media_auto_processor_v7_history_split_cn.py-3148-# 主程序 / Excel 模板
media_auto_processor_v7_history_split_cn.py-3149-# ============================================================
media_auto_processor_v7_history_split_cn.py-3150-def get_task_visible_headers():
media_auto_processor_v7_history_split_cn.py-3151-    """当前任务模板里给人工使用的精简列。
media_auto_processor_v7_history_split_cn.py-3152-
media_auto_processor_v7_history_split_cn.py-3153-    程序运行时会在右侧自动补充隐藏的机器列，用于处理和归档；
media_auto_processor_v7_history_split_cn.py-3154-    已完成/失败后整行会移动到历史 Excel，当前模板保持干净。
media_auto_processor_v7_history_split_cn.py-3155-    """
media_auto_processor_v7_history_split_cn.py-3156-    return [
media_auto_processor_v7_history_split_cn.py-3157-        "日期", "任务分类", "图片/视频分量",
media_auto_processor_v7_history_split_cn.py-3158-        "原视频链接", "图片链接", "本地图片路径", "商品名",
media_auto_processor_v7_history_split_cn.py-3159-        "发布账号", "指定处理时间段", "crf", "preset", "是否去除已有水印",
media_auto_processor_v7_history_split_cn.py-3160-        "处理状态", "是否重新处理", "备注", "失败原因", "Excel录入时间",
media_auto_processor_v7_history_split_cn.py-3161-    ]
media_auto_processor_v7_history_split_cn.py-3162-
media_auto_processor_v7_history_split_cn.py-3163-
media_auto_processor_v7_history_split_cn.py-3164-def get_history_headers():
media_auto_processor_v7_history_split_cn.py-3165-    """历史 Excel 保留完整列，包含各种输出路径和处理结果。"""
media_auto_processor_v7_history_split_cn.py-3166-    return get_required_headers()
media_auto_processor_v7_history_split_cn.py-3167-
media_auto_processor_v7_history_split_cn.py-3168-
media_auto_processor_v7_history_split_cn.py-3169-def should_archive_to_history(status):
media_auto_processor_v7_history_split_cn.py-3170-    return str(status or "").strip() in ["已完成", "失败"]
media_auto_processor_v7_history_split_cn.py-3171-
media_auto_processor_v7_history_split_cn.py-3172-
media_auto_processor_v7_history_split_cn.py-3173-HISTORY_EXCEL_REBUILT_MESSAGE = "历史Excel文件损坏，已自动重建模板；原文件已备份。"
media_auto_processor_v7_history_split_cn.py-3174-HISTORY_EXCEL_RECOVERABLE_ERRORS = EXCEL_RECOVERABLE_ERRORS
media_auto_processor_v7_history_split_cn.py-3175-
media_auto_processor_v7_history_split_cn.py-3176-
media_auto_processor_v7_history_split_cn.py-3177-def _atomic_save_workbook(wb, target_path):
media_auto_processor_v7_history_split_cn.py-3178-    target_dir = os.path.dirname(target_path) or "."
media_auto_processor_v7_history_split_cn.py-3179-    os.makedirs(target_dir, exist_ok=True)
media_auto_processor_v7_history_split_cn.py-3180-    tmp_path = os.path.join(
media_auto_processor_v7_history_split_cn.py-3181-        target_dir,
media_auto_processor_v7_history_split_cn.py-3182-        f".{os.path.basename(target_path)}.{os.getpid()}.{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.tmp",
media_auto_processor_v7_history_split_cn.py-3183-    )
media_auto_processor_v7_history_split_cn.py-3184-    try:
media_auto_processor_v7_history_split_cn.py-3185-        wb.save(tmp_path)
media_auto_processor_v7_history_split_cn.py-3186-        os.replace(tmp_path, target_path)
media_auto_processor_v7_history_split_cn.py-3187-    finally:
media_auto_processor_v7_history_split_cn.py-3188-        try:
media_auto_processor_v7_history_split_cn.py-3189-            if os.path.exists(tmp_path):
media_auto_processor_v7_history_split_cn.py-3190-                os.remove(tmp_path)
media_auto_processor_v7_history_split_cn.py-3191-        except Exception:
media_auto_processor_v7_history_split_cn.py-3192-            pass
media_auto_processor_v7_history_split_cn.py-3193-
media_auto_processor_v7_history_split_cn.py-3194-
media_auto_processor_v7_history_split_cn.py-3195-def _backup_broken_history_excel(reason=""):
media_auto_processor_v7_history_split_cn.py-3196-    if not os.path.exists(HISTORY_EXCEL_PATH):
media_auto_processor_v7_history_split_cn.py-3197-        return ""
media_auto_processor_v7_history_split_cn.py-3198-    broken_path = _broken_backup_path(HISTORY_EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3199-    try:
media_auto_processor_v7_history_split_cn.py-3200-        os.replace(HISTORY_EXCEL_PATH, broken_path)
media_auto_processor_v7_history_split_cn.py-3201-    except OSError:
media_auto_processor_v7_history_split_cn.py-3202-        broken_path = f"{os.path.splitext(HISTORY_EXCEL_PATH)[0]}.broken_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.getpid()}.xlsx"
media_auto_processor_v7_history_split_cn.py-3203-        shutil.copy2(HISTORY_EXCEL_PATH, broken_path)
media_auto_processor_v7_history_split_cn.py-3204-        try:
media_auto_processor_v7_history_split_cn.py-3205-            os.remove(HISTORY_EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3206-        except OSError:
media_auto_processor_v7_history_split_cn.py-3207-            pass
media_auto_processor_v7_history_split_cn.py-3208-    logging.warning("%s path=%s error_type=%s backup=%s rebuilt=pending reason=%s", HISTORY_EXCEL_REBUILT_MESSAGE, HISTORY_EXCEL_PATH, type(reason).__name__, broken_path, reason)
media_auto_processor_v7_history_split_cn.py-3209-    return broken_path
media_auto_processor_v7_history_split_cn.py-3210-
media_auto_processor_v7_history_split_cn.py-3211-
media_auto_processor_v7_history_split_cn.py-3212-def _create_history_excel_template():
media_auto_processor_v7_history_split_cn.py:3213:    wb = Workbook()
media_auto_processor_v7_history_split_cn.py-3214-    try:
media_auto_processor_v7_history_split_cn.py-3215-        ws = wb.active
media_auto_processor_v7_history_split_cn.py-3216-        ws.title = SHEET_NAME
media_auto_processor_v7_history_split_cn.py-3217-        headers = get_history_headers()
media_auto_processor_v7_history_split_cn.py-3218-        for col, header in enumerate(headers, start=1):
media_auto_processor_v7_history_split_cn.py-3219-            ws.cell(row=1, column=col, value=header)
media_auto_processor_v7_history_split_cn.py-3220-        style_task_sheet(ws, headers)
media_auto_processor_v7_history_split_cn.py-3221-
media_auto_processor_v7_history_split_cn.py-3222-        guide = wb.create_sheet("说明")
media_auto_processor_v7_history_split_cn.py-3223-        rows = [
media_auto_processor_v7_history_split_cn.py-3224-            ["说明", "内容"],
media_auto_processor_v7_history_split_cn.py-3225-            ["用途", "这里保存已完成/失败任务的完整历史记录，包含原链接、商品名、输出路径、失败原因等。"],
media_auto_processor_v7_history_split_cn.py-3226-            ["当前任务", "请只在 视频图片任务模板_v1.xlsx 里追加新任务，不要在历史表里追加。"],
media_auto_processor_v7_history_split_cn.py-3227-            ["归档规则", "程序处理完成后，会把已完成/失败的整行移到这里，并从当前任务模板删除。"],
media_auto_processor_v7_history_split_cn.py-3228-        ]
media_auto_processor_v7_history_split_cn.py-3229-        for r, row_data in enumerate(rows, start=1):
media_auto_processor_v7_history_split_cn.py-3230-            for c, v in enumerate(row_data, start=1):
media_auto_processor_v7_history_split_cn.py-3231-                guide.cell(row=r, column=c, value=v)
media_auto_processor_v7_history_split_cn.py-3232-        guide.column_dimensions["A"].width = 18
media_auto_processor_v7_history_split_cn.py-3233-        guide.column_dimensions["B"].width = 90
media_auto_processor_v7_history_split_cn.py-3234-        guide["A1"].fill = PatternFill("solid", fgColor="0F766E")
media_auto_processor_v7_history_split_cn.py-3235-        guide["B1"].fill = PatternFill("solid", fgColor="0F766E")
media_auto_processor_v7_history_split_cn.py-3236-        guide["A1"].font = Font(bold=True, color="FFFFFF")
media_auto_processor_v7_history_split_cn.py-3237-        guide["B1"].font = Font(bold=True, color="FFFFFF")
media_auto_processor_v7_history_split_cn.py-3238-        _atomic_save_workbook(wb, HISTORY_EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3239-    finally:
media_auto_processor_v7_history_split_cn.py-3240-        try:
media_auto_processor_v7_history_split_cn.py-3241-            wb.close()
media_auto_processor_v7_history_split_cn.py-3242-        except Exception:
media_auto_processor_v7_history_split_cn.py-3243-            pass
media_auto_processor_v7_history_split_cn.py-3244-
media_auto_processor_v7_history_split_cn.py-3245-
media_auto_processor_v7_history_split_cn.py-3246-def _create_task_excel_template():
media_auto_processor_v7_history_split_cn.py:3247:    wb = Workbook()
media_auto_processor_v7_history_split_cn.py-3248-    try:
media_auto_processor_v7_history_split_cn.py-3249-        ws = wb.active
media_auto_processor_v7_history_split_cn.py-3250-        ws.title = SHEET_NAME
media_auto_processor_v7_history_split_cn.py-3251-        visible_headers = get_task_visible_headers()
media_auto_processor_v7_history_split_cn.py-3252-        runtime_headers = get_required_headers()
media_auto_processor_v7_history_split_cn.py-3253-        for col, header in enumerate(visible_headers, start=1):
media_auto_processor_v7_history_split_cn.py-3254-            ws.cell(row=1, column=col, value=header)
media_auto_processor_v7_history_split_cn.py-3255-        ensure_columns(ws, runtime_headers)
media_auto_processor_v7_history_split_cn.py-3256-        style_task_sheet(ws, runtime_headers)
media_auto_processor_v7_history_split_cn.py-3257-        hide_machine_columns(ws, visible_headers)
media_auto_processor_v7_history_split_cn.py-3258-        dv = DataValidation(type="list", formula1='"线上图片,自拍图,线上视频,自拍视频,露营视频,露营图片,图片文字翻译海报"', allow_blank=True)
media_auto_processor_v7_history_split_cn.py-3259-        ws.add_data_validation(dv)
media_auto_processor_v7_history_split_cn.py-3260-        if "任务分类" in get_header_map(ws):
media_auto_processor_v7_history_split_cn.py-3261-            dv.add(f"{get_column_letter(get_header_map(ws)['任务分类'])}2:{get_column_letter(get_header_map(ws)['任务分类'])}5000")
media_auto_processor_v7_history_split_cn.py-3262-        _atomic_save_workbook(wb, EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3263-    finally:
media_auto_processor_v7_history_split_cn.py-3264-        try:
media_auto_processor_v7_history_split_cn.py-3265-            wb.close()
media_auto_processor_v7_history_split_cn.py-3266-        except Exception:
media_auto_processor_v7_history_split_cn.py-3267-            pass
media_auto_processor_v7_history_split_cn.py-3268-    logging.info("已自动创建 Excel 模板：%s", EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3269-
media_auto_processor_v7_history_split_cn.py-3270-
media_auto_processor_v7_history_split_cn.py-3271-def hide_machine_columns(ws, visible_headers=None):
media_auto_processor_v7_history_split_cn.py-3272-    """当前任务模板只显示人工要看的列，其余程序列隐藏。"""
media_auto_processor_v7_history_split_cn.py-3273-    visible = set(visible_headers or get_task_visible_headers())
media_auto_processor_v7_history_split_cn.py-3274-    header_map = get_header_map(ws)
media_auto_processor_v7_history_split_cn.py-3275-    for header, col in header_map.items():
media_auto_processor_v7_history_split_cn.py-3276-        try:
media_auto_processor_v7_history_split_cn.py-3277-            ws.column_dimensions[get_column_letter(col)].hidden = header not in visible
media_auto_processor_v7_history_split_cn.py-3278-        except Exception:
media_auto_processor_v7_history_split_cn.py-3279-            pass
media_auto_processor_v7_history_split_cn.py-3280-
media_auto_processor_v7_history_split_cn.py-3281-
media_auto_processor_v7_history_split_cn.py:3282:def ensure_history_excel_template():
media_auto_processor_v7_history_split_cn.py-3283-    os.makedirs(os.path.dirname(HISTORY_EXCEL_PATH), exist_ok=True)
media_auto_processor_v7_history_split_cn.py-3284-    headers = get_history_headers()
media_auto_processor_v7_history_split_cn.py-3285-    if os.path.exists(HISTORY_EXCEL_PATH):
media_auto_processor_v7_history_split_cn.py-3286-        try:
media_auto_processor_v7_history_split_cn.py-3287-            if os.path.getsize(HISTORY_EXCEL_PATH) < 128:
media_auto_processor_v7_history_split_cn.py-3288-                _backup_broken_history_excel("file too small")
media_auto_processor_v7_history_split_cn.py-3289-                _create_history_excel_template()
media_auto_processor_v7_history_split_cn.py-3290-                return HISTORY_EXCEL_REBUILT_MESSAGE
media_auto_processor_v7_history_split_cn.py-3291-        except OSError as exc:
media_auto_processor_v7_history_split_cn.py-3292-            logging.warning("历史 Excel 状态检查失败，不影响媒体任务：%s", exc)
media_auto_processor_v7_history_split_cn.py-3293-            return ""
media_auto_processor_v7_history_split_cn.py-3294-    if os.path.exists(HISTORY_EXCEL_PATH):
media_auto_processor_v7_history_split_cn.py-3295-        try:
media_auto_processor_v7_history_split_cn.py:3296:            wb = safe_load_workbook(HISTORY_EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3297-        except HISTORY_EXCEL_RECOVERABLE_ERRORS as exc:
media_auto_processor_v7_history_split_cn.py-3298-            backup_path = _backup_broken_history_excel(exc)
media_auto_processor_v7_history_split_cn.py-3299-            _create_history_excel_template()
media_auto_processor_v7_history_split_cn.py-3300-            logging.warning("历史Excel已重建。path=%s error_type=%s backup=%s rebuilt=True", HISTORY_EXCEL_PATH, type(exc).__name__, backup_path)
media_auto_processor_v7_history_split_cn.py-3301-            return HISTORY_EXCEL_REBUILT_MESSAGE
media_auto_processor_v7_history_split_cn.py-3302-        try:
media_auto_processor_v7_history_split_cn.py-3303-            if SHEET_NAME not in wb.sheetnames:
media_auto_processor_v7_history_split_cn.py-3304-                ws = wb.create_sheet(SHEET_NAME, 0)
media_auto_processor_v7_history_split_cn.py-3305-                for col, header in enumerate(headers, start=1):
media_auto_processor_v7_history_split_cn.py-3306-                    ws.cell(row=1, column=col, value=header)
media_auto_processor_v7_history_split_cn.py-3307-            ws = wb[SHEET_NAME]
media_auto_processor_v7_history_split_cn.py-3308-            ensure_columns(ws, headers)
media_auto_processor_v7_history_split_cn.py-3309-            style_task_sheet(ws, headers)
media_auto_processor_v7_history_split_cn.py-3310-            _atomic_save_workbook(wb, HISTORY_EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3311-        except HISTORY_EXCEL_RECOVERABLE_ERRORS as exc:
media_auto_processor_v7_history_split_cn.py-3312-            backup_path = _backup_broken_history_excel(exc)
media_auto_processor_v7_history_split_cn.py-3313-            _create_history_excel_template()
media_auto_processor_v7_history_split_cn.py-3314-            logging.warning("历史Excel修复失败后已重建。path=%s error_type=%s backup=%s rebuilt=True", HISTORY_EXCEL_PATH, type(exc).__name__, backup_path)
media_auto_processor_v7_history_split_cn.py-3315-            return ""
media_auto_processor_v7_history_split_cn.py-3316-        finally:
media_auto_processor_v7_history_split_cn.py-3317-            try:
media_auto_processor_v7_history_split_cn.py-3318-                wb.close()
media_auto_processor_v7_history_split_cn.py-3319-            except Exception:
media_auto_processor_v7_history_split_cn.py-3320-                pass
media_auto_processor_v7_history_split_cn.py-3321-        return ""
media_auto_processor_v7_history_split_cn.py-3322-
media_auto_processor_v7_history_split_cn.py-3323-    _create_history_excel_template()
media_auto_processor_v7_history_split_cn.py-3324-    return ""
media_auto_processor_v7_history_split_cn.py-3325-
media_auto_processor_v7_history_split_cn.py-3326-
media_auto_processor_v7_history_split_cn.py:3327:def append_rows_to_history(row_dicts):
media_auto_processor_v7_history_split_cn.py-3328-    if not row_dicts:
media_auto_processor_v7_history_split_cn.py-3329-        return
media_auto_processor_v7_history_split_cn.py:3330:    notice = ensure_history_excel_template()
media_auto_processor_v7_history_split_cn.py-3331-    try:
media_auto_processor_v7_history_split_cn.py:3332:        wb = safe_load_workbook(HISTORY_EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3333-    except HISTORY_EXCEL_RECOVERABLE_ERRORS as exc:
media_auto_processor_v7_history_split_cn.py-3334-        _backup_broken_history_excel(exc)
media_auto_processor_v7_history_split_cn.py-3335-        notice = HISTORY_EXCEL_REBUILT_MESSAGE
media_auto_processor_v7_history_split_cn.py-3336-        try:
media_auto_processor_v7_history_split_cn.py-3337-            _create_history_excel_template()
media_auto_processor_v7_history_split_cn.py:3338:            wb = safe_load_workbook(HISTORY_EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3339-        except HISTORY_EXCEL_RECOVERABLE_ERRORS as retry_exc:
media_auto_processor_v7_history_split_cn.py-3340-            logging.warning("历史 Excel 写入跳过，不影响媒体任务完成：%s", retry_exc)
media_auto_processor_v7_history_split_cn.py-3341-            return notice
media_auto_processor_v7_history_split_cn.py-3342-    try:
media_auto_processor_v7_history_split_cn.py-3343-        ws = wb[SHEET_NAME]
media_auto_processor_v7_history_split_cn.py-3344-        headers = get_history_headers()
media_auto_processor_v7_history_split_cn.py-3345-        header_map = ensure_columns(ws, headers)
media_auto_processor_v7_history_split_cn.py-3346-        style_task_sheet(ws, headers)
media_auto_processor_v7_history_split_cn.py-3347-        for row_data in row_dicts:
media_auto_processor_v7_history_split_cn.py-3348-            r = ws.max_row + 1
media_auto_processor_v7_history_split_cn.py-3349-            for h in headers:
media_auto_processor_v7_history_split_cn.py-3350-                if h in header_map:
media_auto_processor_v7_history_split_cn.py-3351-                    set_cell(ws, r, header_map, h, row_data.get(h, ""))
media_auto_processor_v7_history_split_cn.py-3352-        _atomic_save_workbook(wb, HISTORY_EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3353-        logging.info("已归档到历史 Excel：%s 行 -> %s", len(row_dicts), HISTORY_EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3354-    except PermissionError as exc:
media_auto_processor_v7_history_split_cn.py-3355-        logging.warning("历史 Excel 被占用或无权限，已跳过归档，不影响媒体任务完成：%s", exc)
media_auto_processor_v7_history_split_cn.py-3356-        return notice
media_auto_processor_v7_history_split_cn.py-3357-    except OSError as exc:
media_auto_processor_v7_history_split_cn.py-3358-        logging.warning("历史 Excel 写入失败，已跳过归档，不影响媒体任务完成：%s", exc)
media_auto_processor_v7_history_split_cn.py-3359-        return notice
media_auto_processor_v7_history_split_cn.py-3360-    finally:
media_auto_processor_v7_history_split_cn.py-3361-        try:
media_auto_processor_v7_history_split_cn.py-3362-            wb.close()
media_auto_processor_v7_history_split_cn.py-3363-        except Exception:
media_auto_processor_v7_history_split_cn.py-3364-            pass
media_auto_processor_v7_history_split_cn.py-3365-    return notice or True
media_auto_processor_v7_history_split_cn.py-3366-
media_auto_processor_v7_history_split_cn.py-3367-
media_auto_processor_v7_history_split_cn.py-3368-def get_required_headers():
media_auto_processor_v7_history_split_cn.py-3369-    return [
media_auto_processor_v7_history_split_cn.py-3370-        "seq", "task_id", "content_hash", "日期",
media_auto_processor_v7_history_split_cn.py-3371-        "任务分类", "图片/视频分量", "实际识别类型", "输出大分类",
media_auto_processor_v7_history_split_cn.py-3372-        "原视频链接", "图片链接", "本地图片路径", "商品名", "识别商品名",
media_auto_processor_v7_history_split_cn.py-3373-        "出处平台", "原视频语言", "原发布时间", "Excel录入时间", "指定处理时间段", "发布账号", "备注",
media_auto_processor_v7_history_split_cn.py-3374-        "是否去除已有水印", "处理状态", "是否重新处理", "失败原因",
media_auto_processor_v7_history_split_cn.py-3375-
media_auto_processor_v7_history_split_cn.py-3376-        "原视频大小", "原视频尺寸", "原视频时长", "原视频fps", "原视频编码", "原视频路径",
media_auto_processor_v7_history_split_cn.py-3377-        "成品视频路径（原视频）", "成品视频路径（chibakanna）", "成品视频路径（招财猫）", "成品视频路径（无水印）",
media_auto_processor_v7_history_split_cn.py-3378-        '成品视频路径（chibakanna_9比16）', '成品视频路径（chibakanna_3比4）', '成品视频路径（招财猫_9比16）', '成品视频路径（招财猫_3比4）', '成品视频路径（无水印_9比16）', '成品视频路径（无水印_3比4）',
media_auto_processor_v7_history_split_cn.py-3379-        "成品视频大小（原视频）", "成品视频大小（chibakanna）", "成品视频大小（招财猫）", "成品视频大小（无水印）",
media_auto_processor_v7_history_split_cn.py-3380-        "成品视频尺寸", "成品视频时长", "成品视频fps", "成品视频编码",
media_auto_processor_v7_history_split_cn.py-3381-
media_auto_processor_v7_history_split_cn.py-3382-        "原图片大小", "原图片尺寸", "原图片格式", "原图片路径",
media_auto_processor_v7_history_split_cn.py-3383-        "成品图片路径（原图）", "成品图片路径（chibakanna）", "成品图片路径（招财猫）", "成品图片路径（无水印）",
media_auto_processor_v7_history_split_cn.py-3384-        "成品图片路径（chibakanna_原图比例）", "成品图片路径（chibakanna_1比1）",
media_auto_processor_v7_history_split_cn.py-3385-        "成品图片路径（招财猫_原图比例）", "成品图片路径（招财猫_1比1）",
media_auto_processor_v7_history_split_cn.py-3386-        "成品图片路径（无水印_原图比例）", "成品图片路径（无水印_1比1）",
media_auto_processor_v7_history_split_cn.py-3387-        "成品图片大小（原图）", "成品图片大小（chibakanna）", "成品图片大小（招财猫）", "成品图片大小（无水印）",
media_auto_processor_v7_history_split_cn.py-3388-        "成品图片尺寸", "成品图片格式",
media_auto_processor_v7_history_split_cn.py-3389-
media_auto_processor_v7_history_split_cn.py-3390-        "原文案路径", "中文文案路径", "文案路径", "视频封面主图路径", "图片主图路径",
media_auto_processor_v7_history_split_cn.py-3391-        "标题", "视频作者", "视频平台ID", "下载方式", "crf", "preset", "最后处理时间",
media_auto_processor_v7_history_split_cn.py-3392-    ]
media_auto_processor_v7_history_split_cn.py-3393-
media_auto_processor_v7_history_split_cn.py-3394-
media_auto_processor_v7_history_split_cn.py:3395:def ensure_excel_template():
media_auto_processor_v7_history_split_cn.py-3396-    os.makedirs(os.path.dirname(EXCEL_PATH), exist_ok=True)
media_auto_processor_v7_history_split_cn.py-3397-    visible_headers = get_task_visible_headers()
media_auto_processor_v7_history_split_cn.py-3398-    runtime_headers = get_required_headers()
media_auto_processor_v7_history_split_cn.py-3399-
media_auto_processor_v7_history_split_cn.py-3400-    if os.path.exists(EXCEL_PATH):
media_auto_processor_v7_history_split_cn.py-3401-        try:
media_auto_processor_v7_history_split_cn.py-3402-            if os.path.getsize(EXCEL_PATH) < 128:
media_auto_processor_v7_history_split_cn.py-3403-                backup_path = _backup_broken_excel(EXCEL_PATH, "file too small")
media_auto_processor_v7_history_split_cn.py-3404-                _create_task_excel_template()
media_auto_processor_v7_history_split_cn.py-3405-                logging.warning("当前任务Excel已重建。path=%s backup=%s rebuilt=True", EXCEL_PATH, backup_path)
media_auto_processor_v7_history_split_cn.py-3406-                return
media_auto_processor_v7_history_split_cn.py:3407:            wb = safe_load_workbook(EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3408-        except EXCEL_RECOVERABLE_ERRORS as exc:
media_auto_processor_v7_history_split_cn.py-3409-            backup_path = _backup_broken_excel(EXCEL_PATH, exc)
media_auto_processor_v7_history_split_cn.py-3410-            _create_task_excel_template()
media_auto_processor_v7_history_split_cn.py-3411-            logging.warning("当前任务Excel已重建。path=%s error_type=%s backup=%s rebuilt=True", EXCEL_PATH, type(exc).__name__, backup_path)
media_auto_processor_v7_history_split_cn.py-3412-            return
media_auto_processor_v7_history_split_cn.py-3413-        try:
media_auto_processor_v7_history_split_cn.py-3414-            if SHEET_NAME not in wb.sheetnames:
media_auto_processor_v7_history_split_cn.py-3415-                ws = wb.create_sheet(SHEET_NAME, 0)
media_auto_processor_v7_history_split_cn.py-3416-                for col, header in enumerate(visible_headers, start=1):
media_auto_processor_v7_history_split_cn.py-3417-                    ws.cell(row=1, column=col, value=header)
media_auto_processor_v7_history_split_cn.py-3418-            ws = wb[SHEET_NAME]
media_auto_processor_v7_history_split_cn.py-3419-            normalize_legacy_headers(ws)
media_auto_processor_v7_history_split_cn.py-3420-            ensure_columns(ws, visible_headers)
media_auto_processor_v7_history_split_cn.py-3421-            ensure_columns(ws, runtime_headers)
media_auto_processor_v7_history_split_cn.py-3422-            style_task_sheet(ws, runtime_headers)
media_auto_processor_v7_history_split_cn.py-3423-            hide_machine_columns(ws, visible_headers)
media_auto_processor_v7_history_split_cn.py-3424-            _atomic_save_workbook(wb, EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3425-        except EXCEL_RECOVERABLE_ERRORS as exc:
media_auto_processor_v7_history_split_cn.py-3426-            backup_path = _backup_broken_excel(EXCEL_PATH, exc)
media_auto_processor_v7_history_split_cn.py-3427-            _create_task_excel_template()
media_auto_processor_v7_history_split_cn.py-3428-            logging.warning("当前任务Excel修复失败后已重建。path=%s error_type=%s backup=%s rebuilt=True", EXCEL_PATH, type(exc).__name__, backup_path)
media_auto_processor_v7_history_split_cn.py-3429-        finally:
media_auto_processor_v7_history_split_cn.py-3430-            try:
media_auto_processor_v7_history_split_cn.py-3431-                wb.close()
media_auto_processor_v7_history_split_cn.py-3432-            except Exception:
media_auto_processor_v7_history_split_cn.py-3433-                pass
media_auto_processor_v7_history_split_cn.py-3434-        return
media_auto_processor_v7_history_split_cn.py-3435-
media_auto_processor_v7_history_split_cn.py:3436:    wb = Workbook()
media_auto_processor_v7_history_split_cn.py-3437-    ws = wb.active
media_auto_processor_v7_history_split_cn.py-3438-    ws.title = SHEET_NAME
media_auto_processor_v7_history_split_cn.py-3439-    # 模板先放精简列，程序运行时补充隐藏机器列。
media_auto_processor_v7_history_split_cn.py-3440-    for col, header in enumerate(visible_headers, start=1):
media_auto_processor_v7_history_split_cn.py-3441-        ws.cell(row=1, column=col, value=header)
media_auto_processor_v7_history_split_cn.py-3442-    header_map = ensure_columns(ws, runtime_headers)
media_auto_processor_v7_history_split_cn.py-3443-    style_task_sheet(ws, runtime_headers)
media_auto_processor_v7_history_split_cn.py-3444-    hide_machine_columns(ws, visible_headers)
media_auto_processor_v7_history_split_cn.py-3445-
media_auto_processor_v7_history_split_cn.py-3446-    # 下拉项：保留默认选项；以后也可以直接手动输入新的 xxx视频 分类。
media_auto_processor_v7_history_split_cn.py-3447-    if "任务分类" in header_map:
media_auto_processor_v7_history_split_cn.py-3448-        col_letter = get_column_letter(header_map["任务分类"])
media_auto_processor_v7_history_split_cn.py-3449-        dv = DataValidation(type="list", formula1='"线上图片,自拍图,线上视频,自拍视频,露营视频,露营图片,图片文字翻译海报"', allow_blank=True)
media_auto_processor_v7_history_split_cn.py-3450-        ws.add_data_validation(dv)
media_auto_processor_v7_history_split_cn.py-3451-        dv.add(f"{col_letter}2:{col_letter}5000")
media_auto_processor_v7_history_split_cn.py-3452-
media_auto_processor_v7_history_split_cn.py-3453-    if "图片/视频分量" in header_map:
media_auto_processor_v7_history_split_cn.py-3454-        col_letter = get_column_letter(header_map["图片/视频分量"])
media_auto_processor_v7_history_split_cn.py-3455-        dv2 = DataValidation(type="list", formula1='"图片,视频"', allow_blank=True)
media_auto_processor_v7_history_split_cn.py-3456-        ws.add_data_validation(dv2)
media_auto_processor_v7_history_split_cn.py-3457-        dv2.add(f"{col_letter}2:{col_letter}5000")
media_auto_processor_v7_history_split_cn.py-3458-
media_auto_processor_v7_history_split_cn.py-3459-    guide = wb.create_sheet("填写说明")
media_auto_processor_v7_history_split_cn.py-3460-    guide_rows = [
media_auto_processor_v7_history_split_cn.py-3461-        ["用途", "怎么填"],
media_auto_processor_v7_history_split_cn.py-3462-        ["当前任务模板", "这里只放新追加/待处理任务。已完成或失败后，程序会自动移动到 视频图片任务历史_v1.xlsx。"],
media_auto_processor_v7_history_split_cn.py-3463-        ["线上图片", "任务分类选：线上图片；把商品页/图片链接填到【图片链接】。"],
media_auto_processor_v7_history_split_cn.py-3464-        ["自拍图", "任务分类选：自拍图；把本地图片路径填到【本地图片路径】，或者直接把图片放到 3.程序文件\\上传图片，程序会自动登记到 Excel。"],
media_auto_processor_v7_history_split_cn.py-3465-        ["线上视频", "任务分类选：线上视频；把视频链接填到【原视频链接】。"],
media_auto_processor_v7_history_split_cn.py-3466-        ["自拍视频", "任务分类选：自拍视频；把本地视频路径填到【本地图片路径】，或者打开 ENABLE_VIDEO_WATCH_FOLDER 后放到 3.程序文件\\上传视频。"],
media_auto_processor_v7_history_split_cn.py-3467-        ["露营视频", "任务分类选：露营视频；输出到 2.视频\\露营视频，只生成 1.原视频 和 2.无水印，并生成文案。"],
media_auto_processor_v7_history_split_cn.py-3468-        ["自定义视频分类", "可以在【任务分类】直接写新的分类名，例如 户外视频、店铺视频；会在 2.视频 下按这个名字建同级文件夹。"],
media_auto_processor_v7_history_split_cn.py-3469-        ["商品名", "能手填就手填；不填时程序会从标题/文案/网页信息里自动提取并翻译成中文。"],
media_auto_processor_v7_history_split_cn.py-3470-        ["处理状态", "空白/未处理/失败 会被处理；已完成/失败处理后会移动到历史 Excel。"],
media_auto_processor_v7_history_split_cn.py-3471-    ]
media_auto_processor_v7_history_split_cn.py-3472-    for r, row_data in enumerate(guide_rows, start=1):
media_auto_processor_v7_history_split_cn.py-3473-        for c, v in enumerate(row_data, start=1):
media_auto_processor_v7_history_split_cn.py-3474-            guide.cell(row=r, column=c, value=v)
media_auto_processor_v7_history_split_cn.py-3475-    guide.column_dimensions["A"].width = 18
media_auto_processor_v7_history_split_cn.py-3476-    guide.column_dimensions["B"].width = 100
media_auto_processor_v7_history_split_cn.py-3477-    guide["A1"].fill = PatternFill("solid", fgColor="0F766E")
media_auto_processor_v7_history_split_cn.py-3478-    guide["B1"].fill = PatternFill("solid", fgColor="0F766E")
media_auto_processor_v7_history_split_cn.py-3479-    guide["A1"].font = Font(bold=True, color="FFFFFF")
media_auto_processor_v7_history_split_cn.py-3480-    guide["B1"].font = Font(bold=True, color="FFFFFF")
media_auto_processor_v7_history_split_cn.py-3481-    for row in guide.iter_rows():
media_auto_processor_v7_history_split_cn.py-3482-        for cell in row:
media_auto_processor_v7_history_split_cn.py-3483-            cell.alignment = Alignment(vertical="center", wrap_text=True)
media_auto_processor_v7_history_split_cn.py-3484-
media_auto_processor_v7_history_split_cn.py-3485-    _atomic_save_workbook(wb, EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3486-    try:
media_auto_processor_v7_history_split_cn.py-3487-        wb.close()
media_auto_processor_v7_history_split_cn.py-3488-    except Exception:
media_auto_processor_v7_history_split_cn.py-3489-        pass
media_auto_processor_v7_history_split_cn.py-3490-    logging.info("已自动创建 Excel 模板：%s", EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3491-
media_auto_processor_v7_history_split_cn.py-3492-
media_auto_processor_v7_history_split_cn.py:3493:def process_excel_once():
media_auto_processor_v7_history_split_cn.py:3494:    ensure_excel_template()
media_auto_processor_v7_history_split_cn.py:3495:    ensure_history_excel_template()
media_auto_processor_v7_history_split_cn.py:3496:    backup_excel()
media_auto_processor_v7_history_split_cn.py-3497-    try:
media_auto_processor_v7_history_split_cn.py:3498:        wb = safe_load_workbook(EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3499-    except EXCEL_RECOVERABLE_ERRORS as exc:
media_auto_processor_v7_history_split_cn.py-3500-        backup_path = _backup_broken_excel(EXCEL_PATH, exc)
media_auto_processor_v7_history_split_cn.py-3501-        _create_task_excel_template()
media_auto_processor_v7_history_split_cn.py-3502-        logging.warning("当前任务Excel处理前损坏，已重建并跳过本轮。path=%s error_type=%s backup=%s rebuilt=True", EXCEL_PATH, type(exc).__name__, backup_path)
media_auto_processor_v7_history_split_cn.py-3503-        return
media_auto_processor_v7_history_split_cn.py-3504-    try:
media_auto_processor_v7_history_split_cn.py-3505-        if SHEET_NAME not in wb.sheetnames:
media_auto_processor_v7_history_split_cn.py-3506-            raise RuntimeError(f"Excel 中找不到 Sheet：{SHEET_NAME}")
media_auto_processor_v7_history_split_cn.py-3507-        ws = wb[SHEET_NAME]
media_auto_processor_v7_history_split_cn.py-3508-        normalize_legacy_headers(ws)
media_auto_processor_v7_history_split_cn.py-3509-        header_map = ensure_columns(ws, get_required_headers())
media_auto_processor_v7_history_split_cn.py-3510-        style_task_sheet(ws, get_required_headers())
media_auto_processor_v7_history_split_cn.py-3511-        hide_machine_columns(ws, get_task_visible_headers())
media_auto_processor_v7_history_split_cn.py-3512-        seq_counter = next_seq(ws, header_map)
media_auto_processor_v7_history_split_cn.py-3513-
media_auto_processor_v7_history_split_cn.py-3514-        pending_rows = []
media_auto_processor_v7_history_split_cn.py-3515-        for row in range(2, ws.max_row + 1):
media_auto_processor_v7_history_split_cn.py-3516-            source = get_cell(ws, row, header_map, "图片链接") or get_cell(ws, row, header_map, "本地图片路径") or get_cell(ws, row, header_map, "原视频链接")
media_auto_processor_v7_history_split_cn.py-3517-            status = get_cell(ws, row, header_map, "处理状态")
media_auto_processor_v7_history_split_cn.py-3518-            force_reprocess = get_cell(ws, row, header_map, "是否重新处理")
media_auto_processor_v7_history_split_cn.py-3519-            if source and should_process(status, force_reprocess):
media_auto_processor_v7_history_split_cn.py-3520-                pending_rows.append(row)
media_auto_processor_v7_history_split_cn.py-3521-        logging.info("Excel待处理任务：%s 行", len(pending_rows))
media_auto_processor_v7_history_split_cn.py-3522-
media_auto_processor_v7_history_split_cn.py-3523-        for row in range(2, ws.max_row + 1):
media_auto_processor_v7_history_split_cn.py-3524-            try:
media_auto_processor_v7_history_split_cn.py-3525-                seq_counter = process_row(ws, row, header_map, seq_counter)
media_auto_processor_v7_history_split_cn.py-3526-            except EXCEL_RECOVERABLE_ERRORS as exc:
media_auto_processor_v7_history_split_cn.py-3527-                logging.warning("Excel第%s行读取/写入异常，已跳过该行继续处理。error_type=%s error=%s", row, type(exc).__name__, exc)
media_auto_processor_v7_history_split_cn.py-3528-                continue
media_auto_processor_v7_history_split_cn.py-3529-            _atomic_save_workbook(wb, EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3530-
media_auto_processor_v7_history_split_cn.py-3531-        # v7：已完成/失败移动到历史 Excel，当前任务模板只保留待处理/处理中任务。
media_auto_processor_v7_history_split_cn.py-3532-        archive_rows = []
media_auto_processor_v7_history_split_cn.py-3533-        archive_row_numbers = []
media_auto_processor_v7_history_split_cn.py-3534-        for row in range(ws.max_row, 1, -1):
media_auto_processor_v7_history_split_cn.py-3535-            status = get_cell(ws, row, header_map, "处理状态")
media_auto_processor_v7_history_split_cn.py-3536-            if should_archive_to_history(status):
media_auto_processor_v7_history_split_cn.py-3537-                row_dict = {h: get_cell(ws, row, header_map, h) for h in get_required_headers()}
media_auto_processor_v7_history_split_cn.py-3538-                archive_rows.append(row_dict)
media_auto_processor_v7_history_split_cn.py-3539-                archive_row_numbers.append(row)
media_auto_processor_v7_history_split_cn.py-3540-        archive_rows.reverse()
media_auto_processor_v7_history_split_cn.py-3541-        if archive_rows:
media_auto_processor_v7_history_split_cn.py:3542:            archive_result = append_rows_to_history(archive_rows)
media_auto_processor_v7_history_split_cn.py-3543-            if archive_result is True or archive_result == HISTORY_EXCEL_REBUILT_MESSAGE:
media_auto_processor_v7_history_split_cn.py-3544-                for row in archive_row_numbers:
media_auto_processor_v7_history_split_cn.py-3545-                    ws.delete_rows(row, 1)
media_auto_processor_v7_history_split_cn.py-3546-                logging.info("当前任务模板已清理已完成/失败任务：%s 行", len(archive_rows))
media_auto_processor_v7_history_split_cn.py-3547-            else:
media_auto_processor_v7_history_split_cn.py-3548-                logging.warning("历史 Excel 归档未完成，当前任务模板保留已处理行，不影响本次媒体处理。")
media_auto_processor_v7_history_split_cn.py-3549-
media_auto_processor_v7_history_split_cn.py-3550-        hide_machine_columns(ws, get_task_visible_headers())
media_auto_processor_v7_history_split_cn.py-3551-        _atomic_save_workbook(wb, EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3552-    finally:
media_auto_processor_v7_history_split_cn.py-3553-        try:
media_auto_processor_v7_history_split_cn.py-3554-            wb.close()
media_auto_processor_v7_history_split_cn.py-3555-        except Exception:
media_auto_processor_v7_history_split_cn.py-3556-            pass
media_auto_processor_v7_history_split_cn.py-3557-
media_auto_processor_v7_history_split_cn.py-3558-
media_auto_processor_v7_history_split_cn.py-3559-
media_auto_processor_v7_history_split_cn.py:3560:def migrate_excel_paths_to_relative():
media_auto_processor_v7_history_split_cn.py-3561-    r"""启动时自动把 Excel 中旧 kuakeBackup 路径改成 kuakeBackup\..."""
media_auto_processor_v7_history_split_cn.py-3562-    try:
media_auto_processor_v7_history_split_cn.py-3563-        paths = [EXCEL_PATH, HISTORY_EXCEL_PATH]
media_auto_processor_v7_history_split_cn.py-3564-        for xlsx in paths:
media_auto_processor_v7_history_split_cn.py-3565-            if not os.path.exists(xlsx):
media_auto_processor_v7_history_split_cn.py-3566-                continue
media_auto_processor_v7_history_split_cn.py:3567:            wb = safe_load_workbook(xlsx)
media_auto_processor_v7_history_split_cn.py-3568-            changed = 0
media_auto_processor_v7_history_split_cn.py-3569-            try:
media_auto_processor_v7_history_split_cn.py-3570-                for ws in wb.worksheets:
media_auto_processor_v7_history_split_cn.py-3571-                    for row in ws.iter_rows():
media_auto_processor_v7_history_split_cn.py-3572-                        for cell in row:
media_auto_processor_v7_history_split_cn.py-3573-                            if isinstance(cell.value, str):
media_auto_processor_v7_history_split_cn.py-3574-                                new_v = to_portable_path(cell.value)
media_auto_processor_v7_history_split_cn.py-3575-                                if new_v != cell.value:
media_auto_processor_v7_history_split_cn.py-3576-                                    cell.value = new_v
media_auto_processor_v7_history_split_cn.py-3577-                                    changed += 1
media_auto_processor_v7_history_split_cn.py-3578-                if changed:
media_auto_processor_v7_history_split_cn.py-3579-                    _atomic_save_workbook(wb, xlsx)
media_auto_processor_v7_history_split_cn.py-3580-                    logging.info("已迁移 Excel 路径为相对路径：%s，修改 %s 个单元格", xlsx, changed)
media_auto_processor_v7_history_split_cn.py-3581-            finally:
media_auto_processor_v7_history_split_cn.py-3582-                try:
media_auto_processor_v7_history_split_cn.py-3583-                    wb.close()
media_auto_processor_v7_history_split_cn.py-3584-                except Exception:
media_auto_processor_v7_history_split_cn.py-3585-                    pass
media_auto_processor_v7_history_split_cn.py-3586-    except Exception as e:
media_auto_processor_v7_history_split_cn.py-3587-        logging.warning("Excel 相对路径迁移失败，不影响继续运行：%s", e)
media_auto_processor_v7_history_split_cn.py-3588-
media_auto_processor_v7_history_split_cn.py-3589-
media_auto_processor_v7_history_split_cn.py-3590-def main():
media_auto_processor_v7_history_split_cn.py-3591-    setup_dirs()
media_auto_processor_v7_history_split_cn.py-3592-    setup_logging()
media_auto_processor_v7_history_split_cn.py-3593-    logging.info("====== 图片/视频自动处理程序 v6 自定义分类版 启动 ======")
media_auto_processor_v7_history_split_cn.py-3594-    logging.info("共享输出目录：%s", SYNC_OUTPUT_DIR)
media_auto_processor_v7_history_split_cn.py-3595-    logging.info("程序文件目录：%s", PROGRAM_DIR)
media_auto_processor_v7_history_split_cn.py-3596-    logging.info("当前任务Excel路径：%s", EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3597-    logging.info("历史Excel路径：%s", HISTORY_EXCEL_PATH)
media_auto_processor_v7_history_split_cn.py-3598-    logging.info("图片上传文件夹：%s", IMAGE_WATCH_DIR)
media_auto_processor_v7_history_split_cn.py-3599-    logging.info("最终图片目录：%s", FINAL_IMAGE_ROOT)
media_auto_processor_v7_history_split_cn.py-3600-    logging.info("最终视频目录：%s", FINAL_VIDEO_ROOT)
media_auto_processor_v7_history_split_cn.py-3601-
media_auto_processor_v7_history_split_cn.py-3602-    while True:
media_auto_processor_v7_history_split_cn.py-3603-        if WEB_DB_MODE:
media_auto_processor_v7_history_split_cn.py-3604-            logging.info("WEB_DB_MODE=1，跳过上传文件夹自动登记，只处理当前Excel任务。")
media_auto_processor_v7_history_split_cn.py-3605-        else:
media_auto_processor_v7_history_split_cn.py:3606:            added_count = append_uploads_to_excel()
media_auto_processor_v7_history_split_cn.py-3607-            if added_count:
media_auto_processor_v7_history_split_cn.py-3608-                time.sleep(0.5)
media_auto_processor_v7_history_split_cn.py-3609-
media_auto_processor_v7_history_split_cn.py-3610-        logging.info("开始处理 Excel 任务队列...")
media_auto_processor_v7_history_split_cn.py:3611:        process_excel_once()
media_auto_processor_v7_history_split_cn.py-3612-        if not RUN_FOREVER:
media_auto_processor_v7_history_split_cn.py-3613-            break
media_auto_processor_v7_history_split_cn.py-3614-        time.sleep(POLL_SECONDS)
media_auto_processor_v7_history_split_cn.py-3615-
media_auto_processor_v7_history_split_cn.py-3616-    logging.info("====== 本轮处理结束 ======")
media_auto_processor_v7_history_split_cn.py-3617-
media_auto_processor_v7_history_split_cn.py-3618-
media_auto_processor_v7_history_split_cn.py-3619-if __name__ == "__main__":
media_auto_processor_v7_history_split_cn.py-3620-    main()
--
media_web_app_db_v12_easy_mobile.py-15-数据库自动生成：
media_web_app_db_v12_easy_mobile.py-16-kuakeBackup\\3.程序文件\\网页版\\media_tasks.db
media_web_app_db_v12_easy_mobile.py-17-"""
media_web_app_db_v12_easy_mobile.py-18-
media_web_app_db_v12_easy_mobile.py-19-import os
media_web_app_db_v12_easy_mobile.py-20-import re
media_web_app_db_v12_easy_mobile.py-21-import sys
media_web_app_db_v12_easy_mobile.py-22-import json
media_web_app_db_v12_easy_mobile.py-23-import time
media_web_app_db_v12_easy_mobile.py-24-import uuid
media_web_app_db_v12_easy_mobile.py-25-import shutil
media_web_app_db_v12_easy_mobile.py-26-import sqlite3
media_web_app_db_v12_easy_mobile.py-27-import zipfile
media_web_app_db_v12_easy_mobile.py-28-import zlib
media_web_app_db_v12_easy_mobile.py-29-import xml.etree.ElementTree as ET
media_web_app_db_v12_easy_mobile.py-30-import subprocess
media_web_app_db_v12_easy_mobile.py-31-import threading
media_web_app_db_v12_easy_mobile.py-32-import hashlib
media_web_app_db_v12_easy_mobile.py-33-import secrets
media_web_app_db_v12_easy_mobile.py-34-import requests
media_web_app_db_v12_easy_mobile.py-35-import tempfile
media_web_app_db_v12_easy_mobile.py-36-import logging
media_web_app_db_v12_easy_mobile.py-37-from html import unescape
media_web_app_db_v12_easy_mobile.py-38-from datetime import datetime
media_web_app_db_v12_easy_mobile.py-39-from typing import List
media_web_app_db_v12_easy_mobile.py-40-from urllib.parse import urlparse, quote, unquote, urlsplit, urlunsplit
media_web_app_db_v12_easy_mobile.py-41-
media_web_app_db_v12_easy_mobile.py-42-
media_web_app_db_v12_easy_mobile.py-43-# ===== relative path helper v2 =====
media_web_app_db_v12_easy_mobile.py-44-from pathlib import Path
media_web_app_db_v12_easy_mobile.py-45-PROJECT_ROOT = Path(__file__).resolve().parent
media_web_app_db_v12_easy_mobile.py-46-PORTABLE_ROOT = PROJECT_ROOT.parent.parent
media_web_app_db_v12_easy_mobile.py-47-KUAK_BACKUP_DIR = PORTABLE_ROOT / "kuakeBackup"
media_web_app_db_v12_easy_mobile.py-48-SYNC_OUTPUT_DIR = str(KUAK_BACKUP_DIR)
media_web_app_db_v12_easy_mobile.py-49-
media_web_app_db_v12_easy_mobile.py-50-for _stream in (getattr(sys, "stdout", None), getattr(sys, "stderr", None)):
media_web_app_db_v12_easy_mobile.py-51-    try:
media_web_app_db_v12_easy_mobile.py-52-        _stream.reconfigure(encoding="utf-8", errors="replace")
media_web_app_db_v12_easy_mobile.py-53-    except Exception:
media_web_app_db_v12_easy_mobile.py-54-        pass
media_web_app_db_v12_easy_mobile.py-55-
media_web_app_db_v12_easy_mobile.py-56-def resolve_portable_path(value):
media_web_app_db_v12_easy_mobile.py-57-    if value is None:
media_web_app_db_v12_easy_mobile.py-58-        return value
media_web_app_db_v12_easy_mobile.py-59-    s = str(value).strip().strip('"')
media_web_app_db_v12_easy_mobile.py-60-    if not s:
media_web_app_db_v12_easy_mobile.py-61-        return s
media_web_app_db_v12_easy_mobile.py-62-
media_web_app_db_v12_easy_mobile.py-63-    s2 = s.replace("\\", "/")
media_web_app_db_v12_easy_mobile.py-64-    low = s2.lower()
media_web_app_db_v12_easy_mobile.py-65-
media_web_app_db_v12_easy_mobile.py-66-    if low == "kuakebackup":
media_web_app_db_v12_easy_mobile.py-67-        return str(KUAK_BACKUP_DIR)
media_web_app_db_v12_easy_mobile.py-68-
media_web_app_db_v12_easy_mobile.py-69-    if low.startswith("kuakebackup/"):
media_web_app_db_v12_easy_mobile.py-70-        tail = s2.split("/", 1)[1]
media_web_app_db_v12_easy_mobile.py-71-        return str(KUAK_BACKUP_DIR / Path(tail))
media_web_app_db_v12_easy_mobile.py-72-
media_web_app_db_v12_easy_mobile.py-73-    return s
media_web_app_db_v12_easy_mobile.py-74-
media_web_app_db_v12_easy_mobile.py-75-def physical_path(value):
media_web_app_db_v12_easy_mobile.py-76-    return os.path.abspath(resolve_portable_path(value))
media_web_app_db_v12_easy_mobile.py-77-
media_web_app_db_v12_easy_mobile.py-78-def path_exists(value):
media_web_app_db_v12_easy_mobile.py-79-    try:
media_web_app_db_v12_easy_mobile.py-80-        return bool(value) and os.path.exists(physical_path(value))
media_web_app_db_v12_easy_mobile.py-81-    except Exception:
media_web_app_db_v12_easy_mobile.py-82-        return False
media_web_app_db_v12_easy_mobile.py-83-
media_web_app_db_v12_easy_mobile.py-84-def basename_of_path(value):
media_web_app_db_v12_easy_mobile.py-85-    try:
media_web_app_db_v12_easy_mobile.py-86-        return os.path.basename(physical_path(value))
media_web_app_db_v12_easy_mobile.py-87-    except Exception:
media_web_app_db_v12_easy_mobile.py-88-        return os.path.basename(str(value or ''))
media_web_app_db_v12_easy_mobile.py-89-
media_web_app_db_v12_easy_mobile.py-90-# ===== end relative path helper v2 =====
media_web_app_db_v12_easy_mobile.py-91-
media_web_app_db_v12_easy_mobile.py-92-
media_web_app_db_v12_easy_mobile.py-93-from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Query, Request, Response
media_web_app_db_v12_easy_mobile.py-94-from fastapi.responses import HTMLResponse, FileResponse, RedirectResponse, JSONResponse, PlainTextResponse
media_web_app_db_v12_easy_mobile.py:95:from openpyxl import load_workbook, Workbook
media_web_app_db_v12_easy_mobile.py:96:from openpyxl.utils.exceptions import InvalidFileException
media_web_app_db_v12_easy_mobile.py-97-from PIL import Image, ImageOps, ImageDraw, ImageFont
media_web_app_db_v12_easy_mobile.py-98-from media_auto_processor_v7_history_split_cn import HISTORY_EXCEL_REBUILT_MESSAGE, extract_image_urls_from_page, normalize_extracted_image_url
media_web_app_db_v12_easy_mobile.py-99-
media_web_app_db_v12_easy_mobile.py-100-# =========================
media_web_app_db_v12_easy_mobile.py-101-# 路径配置
media_web_app_db_v12_easy_mobile.py-102-# =========================
media_web_app_db_v12_easy_mobile.py-103-SYNC_OUTPUT_DIR = str(KUAK_BACKUP_DIR)
media_web_app_db_v12_easy_mobile.py-104-PROGRAM_DIR = os.path.join(SYNC_OUTPUT_DIR, "3.程序文件")
media_web_app_db_v12_easy_mobile.py-105-UPLOAD_IMAGE_DIR = os.path.join(PROGRAM_DIR, "上传图片")
media_web_app_db_v12_easy_mobile.py-106-UPLOAD_VIDEO_DIR = os.path.join(PROGRAM_DIR, "上传视频")
media_web_app_db_v12_easy_mobile.py-107-
media_web_app_db_v12_easy_mobile.py-108-TASK_EXCEL = os.path.join(SYNC_OUTPUT_DIR, "视频图片任务模板_v1.xlsx")
media_web_app_db_v12_easy_mobile.py-109-HISTORY_EXCEL = os.path.join(SYNC_OUTPUT_DIR, "视频图片任务历史_v1.xlsx")
media_web_app_db_v12_easy_mobile.py-110-
media_web_app_db_v12_easy_mobile.py-111-PROCESSOR_SCRIPT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "media_auto_processor_v7_history_split_cn.py")
media_web_app_db_v12_easy_mobile.py-112-
media_web_app_db_v12_easy_mobile.py-113-SHEET_NAME = "任务队列"
media_web_app_db_v12_easy_mobile.py-114-HISTORY_SHEET_NAME = "历史记录"
media_web_app_db_v12_easy_mobile.py-115-
media_web_app_db_v12_easy_mobile.py-116-WEB_DATA_DIR = os.path.join(PROGRAM_DIR, "网页版")
media_web_app_db_v12_easy_mobile.py-117-ZIP_DIR = os.path.join(WEB_DATA_DIR, "打包下载")
media_web_app_db_v12_easy_mobile.py-118-THUMB_DIR = os.path.join(WEB_DATA_DIR, "缩略图")
media_web_app_db_v12_easy_mobile.py-119-RECYCLE_DIR = os.path.join(WEB_DATA_DIR, "回收站")
media_web_app_db_v12_easy_mobile.py-120-RECEIPT_DIR = os.path.join(WEB_DATA_DIR, "小票")
media_web_app_db_v12_easy_mobile.py-121-POSTER_DIR = os.path.join(WEB_DATA_DIR, "图片文字翻译海报")
media_web_app_db_v12_easy_mobile.py-122-DB_PATH = os.path.join(WEB_DATA_DIR, "media_tasks.db")
media_web_app_db_v12_easy_mobile.py-123-PROCESS_TIMEOUT_SECONDS = 600  # 单个处理程序最多运行10分钟，超时后当前任务失败并继续下一个
media_web_app_db_v12_easy_mobile.py-124-IMAGE_BATCH_LIMIT = 8          # 图片批量处理：一次最多写入8条图片任务到Excel
media_web_app_db_v12_easy_mobile.py-125-IMAGE_WORKER_CONCURRENCY = 2
media_web_app_db_v12_easy_mobile.py-126-VIDEO_WORKER_CONCURRENCY = 1
media_web_app_db_v12_easy_mobile.py-127-ENABLE_RAKUTEN_MULTI_IMAGE = True
media_web_app_db_v12_easy_mobile.py-128-RAKUTEN_MULTI_IMAGE_LIMIT = 12
media_web_app_db_v12_easy_mobile.py-129-
media_web_app_db_v12_easy_mobile.py-130-DEFAULT_CATEGORIES = ["自动识别", "线上视频", "线上图片", "自拍图", "自拍视频", "露营视频", "露营图片", "图片文字翻译海报"]
media_web_app_db_v12_easy_mobile.py-131-TAG_OPTIONS = ["#急", "#不急", "#上货", "#千羽", "#招财猫", "#小红书", "#带货用"]
media_web_app_db_v12_easy_mobile.py-132-# =========================
media_web_app_db_v12_easy_mobile.py-133-# 登录配置
media_web_app_db_v12_easy_mobile.py-134-# =========================
media_web_app_db_v12_easy_mobile.py-135-WEB_USERNAME = os.getenv("MEDIA_WEB_USER", "admin")
media_web_app_db_v12_easy_mobile.py-136-WEB_PASSWORD = os.getenv("MEDIA_WEB_PASSWORD", "yyl5201314")
media_web_app_db_v12_easy_mobile.py-137-WEB_SECRET = os.getenv("MEDIA_WEB_SECRET", "media_web_secret_change_me")
media_web_app_db_v12_easy_mobile.py-138-LOGIN_COOKIE_NAME = "media_web_login"
media_web_app_db_v12_easy_mobile.py-139-LOGIN_COOKIE_DAYS = 7
media_web_app_db_v12_easy_mobile.py-140-
media_web_app_db_v12_easy_mobile.py-141-IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}
media_web_app_db_v12_easy_mobile.py-142-VIDEO_EXTS = {".mp4", ".mov", ".m4v", ".avi", ".mkv", ".webm"}
media_web_app_db_v12_easy_mobile.py-143-RECEIPT_EXTS = set(IMAGE_EXTS)
media_web_app_db_v12_easy_mobile.py-144-EXCEL_RECOVERABLE_ERRORS = (EOFError, zipfile.BadZipFile, zlib.error, OSError, ValueError, ET.ParseError, InvalidFileException, KeyError)
media_web_app_db_v12_easy_mobile.py-145-
media_web_app_db_v12_easy_mobile.py-146-os.makedirs(UPLOAD_IMAGE_DIR, exist_ok=True)
media_web_app_db_v12_easy_mobile.py-147-os.makedirs(UPLOAD_VIDEO_DIR, exist_ok=True)
media_web_app_db_v12_easy_mobile.py-148-os.makedirs(ZIP_DIR, exist_ok=True)
media_web_app_db_v12_easy_mobile.py-149-os.makedirs(THUMB_DIR, exist_ok=True)
media_web_app_db_v12_easy_mobile.py-150-os.makedirs(RECEIPT_DIR, exist_ok=True)
media_web_app_db_v12_easy_mobile.py-151-os.makedirs(POSTER_DIR, exist_ok=True)
media_web_app_db_v12_easy_mobile.py-152-
media_web_app_db_v12_easy_mobile.py-153-app = FastAPI(title="图片视频自动处理数据库版")
media_web_app_db_v12_easy_mobile.py-154-
media_web_app_db_v12_easy_mobile.py-155-@app.middleware("http")
media_web_app_db_v12_easy_mobile.py-156-async def auth_middleware(request: Request, call_next):
media_web_app_db_v12_easy_mobile.py-157-    path = request.url.path
media_web_app_db_v12_easy_mobile.py-158-
media_web_app_db_v12_easy_mobile.py-159-    # iPhone 快捷指令的“获取 URL 内容”不会带 Safari 登录 Cookie。
media_web_app_db_v12_easy_mobile.py-160-    # 所以清单 txt 和实际媒体文件接口必须放行，否则快捷指令拿到的是登录页 HTML。
media_web_app_db_v12_easy_mobile.py-161-    public_exact = {"/login", "/health", "/manifest.json", "/sw.js"}
media_web_app_db_v12_easy_mobile.py-162-    public_prefixes = (
media_web_app_db_v12_easy_mobile.py-163-        "/shortcut_list/",
media_web_app_db_v12_easy_mobile.py-164-        "/ios_save",
media_web_app_db_v12_easy_mobile.py-165-    )
media_web_app_db_v12_easy_mobile.py-166-    if path in public_exact or any(path.startswith(p) for p in public_prefixes):
media_web_app_db_v12_easy_mobile.py-167-        return await call_next(request)
media_web_app_db_v12_easy_mobile.py-168-
media_web_app_db_v12_easy_mobile.py-169-    if not is_logged_in(request):
media_web_app_db_v12_easy_mobile.py-170-        return RedirectResponse("/login", status_code=303)
media_web_app_db_v12_easy_mobile.py-171-    return await call_next(request)
media_web_app_db_v12_easy_mobile.py-172-
media_web_app_db_v12_easy_mobile.py-173-
media_web_app_db_v12_easy_mobile.py-174-_lock = threading.Lock()
media_web_app_db_v12_easy_mobile.py-175-_worker_running = False
media_web_app_db_v12_easy_mobile.py-176-_image_lock = threading.Lock()
--
media_web_app_db_v12_easy_mobile.py-2046-            continue
media_web_app_db_v12_easy_mobile.py-2047-        try:
media_web_app_db_v12_easy_mobile.py-2048-            shutil.rmtree(entry["path"])
media_web_app_db_v12_easy_mobile.py-2049-            removed += 1
media_web_app_db_v12_easy_mobile.py-2050-        except Exception as exc:
media_web_app_db_v12_easy_mobile.py-2051-            failed.append(f"{entry['name']}: {exc}")
media_web_app_db_v12_easy_mobile.py-2052-    return removed, failed
media_web_app_db_v12_easy_mobile.py-2053-
media_web_app_db_v12_easy_mobile.py-2054-def get_next_waiting_task(media_kind=None):
media_web_app_db_v12_easy_mobile.py-2055-    with db_connect() as conn:
media_web_app_db_v12_easy_mobile.py-2056-        if media_kind:
media_web_app_db_v12_easy_mobile.py-2057-            row = conn.execute("SELECT * FROM tasks WHERE status='等待中' AND media_kind=? ORDER BY id ASC LIMIT 1", (media_kind,)).fetchone()
media_web_app_db_v12_easy_mobile.py-2058-        else:
media_web_app_db_v12_easy_mobile.py-2059-            row = conn.execute("SELECT * FROM tasks WHERE status='等待中' ORDER BY id ASC LIMIT 1").fetchone()
media_web_app_db_v12_easy_mobile.py-2060-        return dict(row) if row else None
media_web_app_db_v12_easy_mobile.py-2061-
media_web_app_db_v12_easy_mobile.py-2062-def _append_tag_filter(where, args, selected_tags):
media_web_app_db_v12_easy_mobile.py-2063-    tags = normalize_tags(selected_tags)
media_web_app_db_v12_easy_mobile.py-2064-    if not tags:
media_web_app_db_v12_easy_mobile.py-2065-        return
media_web_app_db_v12_easy_mobile.py-2066-    parts = []
media_web_app_db_v12_easy_mobile.py-2067-    for tag in tags:
media_web_app_db_v12_easy_mobile.py-2068-        parts.append("tags LIKE ?")
media_web_app_db_v12_easy_mobile.py-2069-        args.append(f"%{tag}%")
media_web_app_db_v12_easy_mobile.py-2070-    where.append("(" + " OR ".join(parts) + ")")
media_web_app_db_v12_easy_mobile.py-2071-
media_web_app_db_v12_easy_mobile.py-2072-def query_tasks(q="", status="", category="", limit=80, only_active=False, selected_tags=None):
media_web_app_db_v12_easy_mobile.py-2073-    init_db()
media_web_app_db_v12_easy_mobile.py-2074-    where = ["COALESCE(status,'')<>'已删除'"]
media_web_app_db_v12_easy_mobile.py-2075-    args = []
media_web_app_db_v12_easy_mobile.py-2076-    if only_active:
media_web_app_db_v12_easy_mobile.py-2077-        where.append("status IN ('等待中','处理中','失败')")
media_web_app_db_v12_easy_mobile.py-2078-    if q:
media_web_app_db_v12_easy_mobile.py-2079-        like = f"%{q}%"
media_web_app_db_v12_easy_mobile.py-2080-        where.append("(product_name_input LIKE ? OR product_name_detected LIKE ? OR source LIKE ? OR history_seq LIKE ? OR history_task_id LIKE ? OR note LIKE ?)")
media_web_app_db_v12_easy_mobile.py-2081-        args += [like, like, like, like, like, like]
media_web_app_db_v12_easy_mobile.py-2082-    if status:
media_web_app_db_v12_easy_mobile.py-2083-        where.append("status=?")
media_web_app_db_v12_easy_mobile.py-2084-        args.append(status)
media_web_app_db_v12_easy_mobile.py-2085-    if category:
media_web_app_db_v12_easy_mobile.py-2086-        where.append("category=?")
media_web_app_db_v12_easy_mobile.py-2087-        args.append(category)
media_web_app_db_v12_easy_mobile.py-2088-    _append_tag_filter(where, args, selected_tags)
media_web_app_db_v12_easy_mobile.py-2089-    sql = "SELECT * FROM tasks"
media_web_app_db_v12_easy_mobile.py-2090-    if where:
media_web_app_db_v12_easy_mobile.py-2091-        sql += " WHERE " + " AND ".join(where)
media_web_app_db_v12_easy_mobile.py-2092-    sql += " ORDER BY id DESC LIMIT ?"
media_web_app_db_v12_easy_mobile.py-2093-    args.append(int(limit))
media_web_app_db_v12_easy_mobile.py-2094-    with db_connect() as conn:
media_web_app_db_v12_easy_mobile.py-2095-        return [dict(r) for r in conn.execute(sql, args).fetchall()]
media_web_app_db_v12_easy_mobile.py-2096-
media_web_app_db_v12_easy_mobile.py-2097-def task_counts():
media_web_app_db_v12_easy_mobile.py-2098-    init_db()
media_web_app_db_v12_easy_mobile.py-2099-    with db_connect() as conn:
media_web_app_db_v12_easy_mobile.py-2100-        rows = conn.execute("SELECT status, COUNT(*) c FROM tasks GROUP BY status").fetchall()
media_web_app_db_v12_easy_mobile.py-2101-        d = {r["status"]: r["c"] for r in rows}
media_web_app_db_v12_easy_mobile.py-2102-    return {s: d.get(s, 0) for s in ["等待中", "处理中", "已完成", "失败"]}
media_web_app_db_v12_easy_mobile.py-2103-
media_web_app_db_v12_easy_mobile.py-2104-# =========================
media_web_app_db_v12_easy_mobile.py-2105-# Excel桥接
media_web_app_db_v12_easy_mobile.py-2106-# =========================
media_web_app_db_v12_easy_mobile.py-2107-def get_header_map(ws):
media_web_app_db_v12_easy_mobile.py-2108-    return {str(ws.cell(row=1, column=c).value).strip(): c for c in range(1, ws.max_column + 1) if ws.cell(row=1, column=c).value}
media_web_app_db_v12_easy_mobile.py-2109-
media_web_app_db_v12_easy_mobile.py-2110-
media_web_app_db_v12_easy_mobile.py-2111-def backup_broken_excel_file(path, reason):
media_web_app_db_v12_easy_mobile.py-2112-    if not os.path.exists(path):
media_web_app_db_v12_easy_mobile.py-2113-        return ""
media_web_app_db_v12_easy_mobile.py-2114-    root, ext = os.path.splitext(path)
media_web_app_db_v12_easy_mobile.py-2115-    backup_path = f"{root}.broken_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext or '.xlsx'}"
media_web_app_db_v12_easy_mobile.py-2116-    try:
media_web_app_db_v12_easy_mobile.py-2117-        shutil.copy2(path, backup_path)
media_web_app_db_v12_easy_mobile.py-2118-        logging.warning("Excel损坏已备份。path=%s error_type=%s error=%s backup=%s", path, type(reason).__name__, reason, backup_path)
media_web_app_db_v12_easy_mobile.py-2119-        return backup_path
media_web_app_db_v12_easy_mobile.py-2120-    except Exception as exc:
media_web_app_db_v12_easy_mobile.py-2121-        logging.warning("Excel损坏备份失败。path=%s error_type=%s error=%s backup_error=%s", path, type(reason).__name__, reason, exc)
media_web_app_db_v12_easy_mobile.py-2122-        return ""
media_web_app_db_v12_easy_mobile.py-2123-
media_web_app_db_v12_easy_mobile.py-2124-
media_web_app_db_v12_easy_mobile.py-2125-def create_task_excel_template():
media_web_app_db_v12_easy_mobile.py:2126:    wb = Workbook()
media_web_app_db_v12_easy_mobile.py-2127-    try:
media_web_app_db_v12_easy_mobile.py-2128-        ws = wb.active
media_web_app_db_v12_easy_mobile.py-2129-        ws.title = SHEET_NAME
media_web_app_db_v12_easy_mobile.py-2130-        for i, hh in enumerate(TASK_HEADERS, start=1):
media_web_app_db_v12_easy_mobile.py-2131-            ws.cell(row=1, column=i, value=hh)
media_web_app_db_v12_easy_mobile.py-2132-        tmp = os.path.join(os.path.dirname(TASK_EXCEL), f".{os.path.basename(TASK_EXCEL)}.{os.getpid()}.tmp")
media_web_app_db_v12_easy_mobile.py-2133-        wb.save(tmp)
media_web_app_db_v12_easy_mobile.py-2134-        os.replace(tmp, TASK_EXCEL)
media_web_app_db_v12_easy_mobile.py-2135-    finally:
media_web_app_db_v12_easy_mobile.py-2136-        wb.close()
media_web_app_db_v12_easy_mobile.py-2137-
media_web_app_db_v12_easy_mobile.py-2138-
media_web_app_db_v12_easy_mobile.py-2139-def ensure_task_excel():
media_web_app_db_v12_easy_mobile.py-2140-    os.makedirs(os.path.dirname(TASK_EXCEL), exist_ok=True)
media_web_app_db_v12_easy_mobile.py-2141-    if os.path.exists(TASK_EXCEL):
media_web_app_db_v12_easy_mobile.py-2142-        try:
media_web_app_db_v12_easy_mobile.py-2143-            if os.path.getsize(TASK_EXCEL) < 128:
media_web_app_db_v12_easy_mobile.py-2144-                backup = backup_broken_excel_file(TASK_EXCEL, "file too small")
media_web_app_db_v12_easy_mobile.py-2145-                create_task_excel_template()
media_web_app_db_v12_easy_mobile.py-2146-                logging.warning("Web任务Excel已重建。path=%s backup=%s rebuilt=True", TASK_EXCEL, backup)
media_web_app_db_v12_easy_mobile.py-2147-                return
media_web_app_db_v12_easy_mobile.py:2148:            wb = load_workbook(TASK_EXCEL)
media_web_app_db_v12_easy_mobile.py-2149-        except EXCEL_RECOVERABLE_ERRORS as exc:
media_web_app_db_v12_easy_mobile.py-2150-            backup = backup_broken_excel_file(TASK_EXCEL, exc)
media_web_app_db_v12_easy_mobile.py-2151-            create_task_excel_template()
media_web_app_db_v12_easy_mobile.py-2152-            logging.warning("Web任务Excel已重建。path=%s error_type=%s backup=%s rebuilt=True", TASK_EXCEL, type(exc).__name__, backup)
media_web_app_db_v12_easy_mobile.py-2153-            return
media_web_app_db_v12_easy_mobile.py-2154-        try:
media_web_app_db_v12_easy_mobile.py-2155-            ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
media_web_app_db_v12_easy_mobile.py-2156-            ws.title = SHEET_NAME
media_web_app_db_v12_easy_mobile.py-2157-            hm = get_header_map(ws)
media_web_app_db_v12_easy_mobile.py-2158-            for hh in TASK_HEADERS:
media_web_app_db_v12_easy_mobile.py-2159-                if hh not in hm:
media_web_app_db_v12_easy_mobile.py-2160-                    ws.cell(row=1, column=ws.max_column + 1, value=hh)
media_web_app_db_v12_easy_mobile.py-2161-            tmp = os.path.join(os.path.dirname(TASK_EXCEL), f".{os.path.basename(TASK_EXCEL)}.{os.getpid()}.tmp")
media_web_app_db_v12_easy_mobile.py-2162-            wb.save(tmp)
media_web_app_db_v12_easy_mobile.py-2163-            os.replace(tmp, TASK_EXCEL)
media_web_app_db_v12_easy_mobile.py-2164-        finally:
media_web_app_db_v12_easy_mobile.py-2165-            wb.close()
media_web_app_db_v12_easy_mobile.py-2166-        return
media_web_app_db_v12_easy_mobile.py-2167-    create_task_excel_template()
media_web_app_db_v12_easy_mobile.py-2168-
media_web_app_db_v12_easy_mobile.py:2169:def clear_task_excel_and_write_one(task):
media_web_app_db_v12_easy_mobile.py-2170-    ensure_task_excel()
media_web_app_db_v12_easy_mobile.py:2171:    wb = load_workbook(TASK_EXCEL)
media_web_app_db_v12_easy_mobile.py-2172-    try:
media_web_app_db_v12_easy_mobile.py-2173-        ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
media_web_app_db_v12_easy_mobile.py-2174-        hm = get_header_map(ws)
media_web_app_db_v12_easy_mobile.py-2175-        if ws.max_row > 1:
media_web_app_db_v12_easy_mobile.py-2176-            ws.delete_rows(2, ws.max_row - 1)
media_web_app_db_v12_easy_mobile.py-2177-        source = task["source"]
media_web_app_db_v12_easy_mobile.py-2178-        source_type = task["source_type"]
media_web_app_db_v12_easy_mobile.py-2179-        media_kind = task["media_kind"]
media_web_app_db_v12_easy_mobile.py-2180-        data = {
media_web_app_db_v12_easy_mobile.py-2181-            "日期": today_cn(),
media_web_app_db_v12_easy_mobile.py-2182-            "任务分类": task["category"],
media_web_app_db_v12_easy_mobile.py-2183-            "图片/视频分量": media_kind,
media_web_app_db_v12_easy_mobile.py-2184-            "原视频链接": source if (source_type == "url" and media_kind == "视频") else "",
media_web_app_db_v12_easy_mobile.py-2185-            "图片链接": source if (source_type == "url" and media_kind == "图片") else "",
media_web_app_db_v12_easy_mobile.py-2186-            "本地图片路径": source if source_type == "file" else "",
media_web_app_db_v12_easy_mobile.py-2187-            "商品名": task.get("product_name_input") or "",
media_web_app_db_v12_easy_mobile.py-2188-            "是否去除已有水印": "",
media_web_app_db_v12_easy_mobile.py-2189-            "是否重新处理": "",
media_web_app_db_v12_easy_mobile.py-2190-            "crf": task.get("crf") or "",
media_web_app_db_v12_easy_mobile.py-2191-            "preset": task.get("preset") or "",
media_web_app_db_v12_easy_mobile.py-2192-            "备注": f"DB任务ID:{task['id']} {task.get('note') or ''}".strip(),
media_web_app_db_v12_easy_mobile.py-2193-            "处理状态": "未处理",
media_web_app_db_v12_easy_mobile.py-2194-        }
media_web_app_db_v12_easy_mobile.py-2195-        for k, v in data.items():
media_web_app_db_v12_easy_mobile.py-2196-            if k in hm:
media_web_app_db_v12_easy_mobile.py-2197-                ws.cell(row=2, column=hm[k], value=v)
media_web_app_db_v12_easy_mobile.py-2198-        wb.save(TASK_EXCEL)
media_web_app_db_v12_easy_mobile.py-2199-    finally:
media_web_app_db_v12_easy_mobile.py-2200-        wb.close()
media_web_app_db_v12_easy_mobile.py-2201-
media_web_app_db_v12_easy_mobile.py-2202-
media_web_app_db_v12_easy_mobile.py:2203:def clear_task_excel_and_write_many(tasks):
media_web_app_db_v12_easy_mobile.py-2204-    """把多个图片任务一次写入 Excel，让核心处理程序一次性处理，减少反复启动时间。"""
media_web_app_db_v12_easy_mobile.py-2205-    ensure_task_excel()
media_web_app_db_v12_easy_mobile.py:2206:    wb = load_workbook(TASK_EXCEL)
media_web_app_db_v12_easy_mobile.py-2207-    try:
media_web_app_db_v12_easy_mobile.py-2208-        ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
media_web_app_db_v12_easy_mobile.py-2209-        hm = get_header_map(ws)
media_web_app_db_v12_easy_mobile.py-2210-        if ws.max_row > 1:
media_web_app_db_v12_easy_mobile.py-2211-            ws.delete_rows(2, ws.max_row - 1)
media_web_app_db_v12_easy_mobile.py-2212-
media_web_app_db_v12_easy_mobile.py-2213-        for row_index, task in enumerate(tasks, start=2):
media_web_app_db_v12_easy_mobile.py-2214-            source = task["source"]
media_web_app_db_v12_easy_mobile.py-2215-            source_type = task["source_type"]
media_web_app_db_v12_easy_mobile.py-2216-            media_kind = task["media_kind"]
media_web_app_db_v12_easy_mobile.py-2217-            data = {
media_web_app_db_v12_easy_mobile.py-2218-                "日期": today_cn(),
media_web_app_db_v12_easy_mobile.py-2219-                "任务分类": task["category"],
media_web_app_db_v12_easy_mobile.py-2220-                "图片/视频分量": media_kind,
media_web_app_db_v12_easy_mobile.py-2221-                "原视频链接": source if (source_type == "url" and media_kind == "视频") else "",
media_web_app_db_v12_easy_mobile.py-2222-                "图片链接": source if (source_type == "url" and media_kind == "图片") else "",
media_web_app_db_v12_easy_mobile.py-2223-                "本地图片路径": source if source_type == "file" else "",
media_web_app_db_v12_easy_mobile.py-2224-                "商品名": task.get("product_name_input") or "",
media_web_app_db_v12_easy_mobile.py-2225-                "是否去除已有水印": "",
media_web_app_db_v12_easy_mobile.py-2226-                "是否重新处理": "",
media_web_app_db_v12_easy_mobile.py-2227-                "crf": task.get("crf") or "",
media_web_app_db_v12_easy_mobile.py-2228-                "preset": task.get("preset") or "",
media_web_app_db_v12_easy_mobile.py-2229-                "备注": f"DB任务ID:{task['id']} {task.get('note') or ''}".strip(),
media_web_app_db_v12_easy_mobile.py-2230-                "处理状态": "未处理",
media_web_app_db_v12_easy_mobile.py-2231-            }
media_web_app_db_v12_easy_mobile.py-2232-            for k, v in data.items():
media_web_app_db_v12_easy_mobile.py-2233-                if k in hm:
media_web_app_db_v12_easy_mobile.py-2234-                    ws.cell(row=row_index, column=hm[k], value=v)
media_web_app_db_v12_easy_mobile.py-2235-        wb.save(TASK_EXCEL)
media_web_app_db_v12_easy_mobile.py-2236-    finally:
media_web_app_db_v12_easy_mobile.py-2237-        wb.close()
media_web_app_db_v12_easy_mobile.py-2238-
media_web_app_db_v12_easy_mobile.py:2239:def safe_load_workbook_retry(path, read_only=True, data_only=True, retries=10, delay=0.45):
media_web_app_db_v12_easy_mobile.py-2240-    last = None
media_web_app_db_v12_easy_mobile.py-2241-    for _ in range(retries):
media_web_app_db_v12_easy_mobile.py-2242-        try:
media_web_app_db_v12_easy_mobile.py:2243:            return load_workbook(path, read_only=read_only, data_only=data_only)
media_web_app_db_v12_easy_mobile.py-2244-        except EXCEL_RECOVERABLE_ERRORS as e:
media_web_app_db_v12_easy_mobile.py-2245-            last = e
media_web_app_db_v12_easy_mobile.py-2246-            time.sleep(delay)
media_web_app_db_v12_easy_mobile.py-2247-    raise last
media_web_app_db_v12_easy_mobile.py-2248-
media_web_app_db_v12_easy_mobile.py:2249:def read_history_all():
media_web_app_db_v12_easy_mobile.py-2250-    if not os.path.exists(HISTORY_EXCEL):
media_web_app_db_v12_easy_mobile.py-2251-        return []
media_web_app_db_v12_easy_mobile.py-2252-    try:
media_web_app_db_v12_easy_mobile.py:2253:        wb = safe_load_workbook_retry(HISTORY_EXCEL, read_only=True, data_only=True)
media_web_app_db_v12_easy_mobile.py-2254-    except EXCEL_RECOVERABLE_ERRORS as exc:
media_web_app_db_v12_easy_mobile.py-2255-        logging.warning("历史 Excel 读取失败，暂不阻断队列：%s", exc)
media_web_app_db_v12_easy_mobile.py-2256-        return []
media_web_app_db_v12_easy_mobile.py-2257-    try:
media_web_app_db_v12_easy_mobile.py-2258-        ws = wb[HISTORY_SHEET_NAME] if HISTORY_SHEET_NAME in wb.sheetnames else wb.active
media_web_app_db_v12_easy_mobile.py-2259-        it = ws.iter_rows(values_only=True)
media_web_app_db_v12_easy_mobile.py-2260-        try:
media_web_app_db_v12_easy_mobile.py-2261-            headers = [str(x or "").strip() for x in next(it)]
media_web_app_db_v12_easy_mobile.py-2262-        except StopIteration:
media_web_app_db_v12_easy_mobile.py-2263-            return []
media_web_app_db_v12_easy_mobile.py-2264-        rows = []
media_web_app_db_v12_easy_mobile.py-2265-        for row in it:
media_web_app_db_v12_easy_mobile.py-2266-            item = {headers[i]: row[i] for i in range(min(len(headers), len(row))) if headers[i]}
media_web_app_db_v12_easy_mobile.py-2267-            if any(item.values()):
media_web_app_db_v12_easy_mobile.py-2268-                rows.append(item)
media_web_app_db_v12_easy_mobile.py-2269-        return rows
media_web_app_db_v12_easy_mobile.py-2270-    finally:
media_web_app_db_v12_easy_mobile.py-2271-        wb.close()
media_web_app_db_v12_easy_mobile.py-2272-
media_web_app_db_v12_easy_mobile.py-2273-
media_web_app_db_v12_easy_mobile.py-2274-def history_count_safe():
media_web_app_db_v12_easy_mobile.py-2275-    try:
media_web_app_db_v12_easy_mobile.py:2276:        return len(read_history_all()) if os.path.exists(HISTORY_EXCEL) else 0
media_web_app_db_v12_easy_mobile.py-2277-    except Exception as exc:
media_web_app_db_v12_easy_mobile.py-2278-        logging.warning("历史 Excel 计数失败，暂按 0 处理：%s", exc)
media_web_app_db_v12_easy_mobile.py-2279-        return 0
media_web_app_db_v12_easy_mobile.py-2280-
media_web_app_db_v12_easy_mobile.py-2281-
media_web_app_db_v12_easy_mobile.py-2282-def friendly_processor_error(text):
media_web_app_db_v12_easy_mobile.py-2283-    value = str(text or "").strip()
media_web_app_db_v12_easy_mobile.py-2284-    if HISTORY_EXCEL_REBUILT_MESSAGE in value:
media_web_app_db_v12_easy_mobile.py-2285-        return HISTORY_EXCEL_REBUILT_MESSAGE
media_web_app_db_v12_easy_mobile.py-2286-    if "Traceback (most recent call last)" in value:
media_web_app_db_v12_easy_mobile.py-2287-        if "rakuten" in value.lower() or "item.rakuten.co.jp" in value.lower():
media_web_app_db_v12_easy_mobile.py-2288-            return "乐天商品页图片解析失败，请确认链接可访问后重试。"
media_web_app_db_v12_easy_mobile.py-2289-        return value.splitlines()[-1][:300] if value.splitlines() else "处理失败，请查看日志。"
media_web_app_db_v12_easy_mobile.py-2290-    return value[:3000]
media_web_app_db_v12_easy_mobile.py-2291-
media_web_app_db_v12_easy_mobile.py-2292-def collect_outputs_from_history(row):
media_web_app_db_v12_easy_mobile.py-2293-    outputs = {}
media_web_app_db_v12_easy_mobile.py-2294-    # 以前只收固定几列，导致 9:16 / 3:4 等新规格视频没有进入数据库。
media_web_app_db_v12_easy_mobile.py-2295-    # 现在扫描历史Excel里所有“成品图片/成品视频/文案”的路径列。
media_web_app_db_v12_easy_mobile.py-2296-    for k, p in (row or {}).items():
media_web_app_db_v12_easy_mobile.py-2297-        if not is_history_output_path_key(k):
media_web_app_db_v12_easy_mobile.py-2298-            continue
media_web_app_db_v12_easy_mobile.py-2299-        if p and isinstance(p, str) and path_exists(p):
media_web_app_db_v12_easy_mobile.py-2300-                outputs[str(k)] = p
media_web_app_db_v12_easy_mobile.py-2301-    return outputs
media_web_app_db_v12_easy_mobile.py-2302-
media_web_app_db_v12_easy_mobile.py-2303-
media_web_app_db_v12_easy_mobile.py-2304-def _readable_video_path(path):
media_web_app_db_v12_easy_mobile.py-2305-    real = physical_path(path)
media_web_app_db_v12_easy_mobile.py-2306-    return bool(real and os.path.isfile(real) and os.access(real, os.R_OK) and is_video_file(real))
media_web_app_db_v12_easy_mobile.py-2307-
media_web_app_db_v12_easy_mobile.py-2308-
media_web_app_db_v12_easy_mobile.py-2309-def latest_video_in_task_dirs(task, outputs):
media_web_app_db_v12_easy_mobile.py-2310-    roots = []
media_web_app_db_v12_easy_mobile.py-2311-    for path in list((outputs or {}).values()) + [task.get("source"), task.get("source_url")]:
media_web_app_db_v12_easy_mobile.py-2312-        if not path:
media_web_app_db_v12_easy_mobile.py-2313-            continue
media_web_app_db_v12_easy_mobile.py-2314-        real = physical_path(path)
media_web_app_db_v12_easy_mobile.py-2315-        if os.path.isfile(real):
media_web_app_db_v12_easy_mobile.py-2316-            roots.append(os.path.dirname(real))
media_web_app_db_v12_easy_mobile.py-2317-        elif os.path.isdir(real):
media_web_app_db_v12_easy_mobile.py-2318-            roots.append(real)
media_web_app_db_v12_easy_mobile.py-2319-    marker_values = [
media_web_app_db_v12_easy_mobile.py-2320-        str(task.get("history_task_id") or "").strip(),
media_web_app_db_v12_easy_mobile.py-2321-        str(task.get("id") or "").strip(),
media_web_app_db_v12_easy_mobile.py-2322-        str(task.get("product_name_detected") or task.get("product_name_input") or "").strip(),
media_web_app_db_v12_easy_mobile.py-2323-    ]
media_web_app_db_v12_easy_mobile.py-2324-    candidates = []
media_web_app_db_v12_easy_mobile.py-2325-    seen_roots = set()
media_web_app_db_v12_easy_mobile.py-2326-    for root in roots:
media_web_app_db_v12_easy_mobile.py-2327-        root = os.path.abspath(root)
media_web_app_db_v12_easy_mobile.py-2328-        if root in seen_roots or not os.path.isdir(root):
media_web_app_db_v12_easy_mobile.py-2329-            continue
media_web_app_db_v12_easy_mobile.py-2330-        seen_roots.add(root)
media_web_app_db_v12_easy_mobile.py-2331-        try:
media_web_app_db_v12_easy_mobile.py-2332-            for dirpath, _, files in os.walk(root):
media_web_app_db_v12_easy_mobile.py-2333-                for name in files:
media_web_app_db_v12_easy_mobile.py-2334-                    path = os.path.join(dirpath, name)
media_web_app_db_v12_easy_mobile.py-2335-                    if not _readable_video_path(path):
media_web_app_db_v12_easy_mobile.py-2336-                        continue
media_web_app_db_v12_easy_mobile.py-2337-                    score = os.path.getmtime(path)
media_web_app_db_v12_easy_mobile.py-2338-                    lower = path.lower()
media_web_app_db_v12_easy_mobile.py-2339-                    if any(marker and marker.lower() in lower for marker in marker_values):
media_web_app_db_v12_easy_mobile.py-2340-                        score += 10_000_000_000
media_web_app_db_v12_easy_mobile.py-2341-                    candidates.append((score, path))
media_web_app_db_v12_easy_mobile.py-2342-        except Exception as exc:
media_web_app_db_v12_easy_mobile.py-2343-            logging.warning("扫描任务输出目录视频失败 root=%s error=%s", root, exc)
media_web_app_db_v12_easy_mobile.py-2344-    if not candidates:
media_web_app_db_v12_easy_mobile.py-2345-        return ""
media_web_app_db_v12_easy_mobile.py-2346-    return max(candidates, key=lambda item: item[0])[1]
media_web_app_db_v12_easy_mobile.py-2347-
media_web_app_db_v12_easy_mobile.py-2348-
media_web_app_db_v12_easy_mobile.py-2349-def video_path_candidates_for_task(task, outputs):
media_web_app_db_v12_easy_mobile.py-2350-    candidates = []
media_web_app_db_v12_easy_mobile.py-2351-    task = task or {}
media_web_app_db_v12_easy_mobile.py-2352-    outputs = outputs or {}
media_web_app_db_v12_easy_mobile.py-2353-    ordered_task_keys = [
media_web_app_db_v12_easy_mobile.py-2354-        "video_path", "original_video_path", "processed_video_path",
media_web_app_db_v12_easy_mobile.py-2355-        "no_watermark_video_path", "kanna_video_path", "luckycat_video_path",
media_web_app_db_v12_easy_mobile.py-2356-        "source",
--
media_web_app_db_v12_easy_mobile.py-2595-    task_id = int(task["id"])
media_web_app_db_v12_easy_mobile.py-2596-    video_path = preferred_video_output_path(outputs or {}, task=task)
media_web_app_db_v12_easy_mobile.py-2597-    if not video_path:
media_web_app_db_v12_easy_mobile.py-2598-        mark_audio_text_no_body(task_id, "error", "没有找到可抽取音频的视频文件")
media_web_app_db_v12_easy_mobile.py-2599-        return {"ok": False, "status": "error"}
media_web_app_db_v12_easy_mobile.py-2600-    update_task(task_id, audio_text_status="processing", audio_text_error="", audio_text_updated_at=now_str(), audio_text_source=video_path)
media_web_app_db_v12_easy_mobile.py-2601-    try:
media_web_app_db_v12_easy_mobile.py-2602-        with tempfile.TemporaryDirectory(prefix="media_audio_text_") as tmp:
media_web_app_db_v12_easy_mobile.py-2603-            audio_path = os.path.join(tmp, f"task_{task_id}.wav")
media_web_app_db_v12_easy_mobile.py-2604-            ok, err = extract_audio_with_ffmpeg(video_path, audio_path)
media_web_app_db_v12_easy_mobile.py-2605-            if not ok:
media_web_app_db_v12_easy_mobile.py-2606-                status = "no_audio" if _ffmpeg_error_is_no_audio(err) else "error"
media_web_app_db_v12_easy_mobile.py-2607-                mark_audio_text_no_body(task_id, status, err, source=video_path)
media_web_app_db_v12_easy_mobile.py-2608-                return {"ok": False, "status": status, "error": err}
media_web_app_db_v12_easy_mobile.py-2609-            result = transcribe_audio_local(audio_path)
media_web_app_db_v12_easy_mobile.py-2610-        original = str(result.get("text") or "").strip()
media_web_app_db_v12_easy_mobile.py-2611-        lang = str(result.get("language") or "").strip()
media_web_app_db_v12_easy_mobile.py-2612-        logging.info("音频文字 task_id=%s ASR语言=%s source=%s text_len=%s", task_id, lang or "unknown", result.get("source") or "", len(original))
media_web_app_db_v12_easy_mobile.py-2613-        source = str(result.get("source") or "whisper").strip()
media_web_app_db_v12_easy_mobile.py-2614-        analysis = analyze_audio_text(original, lang)
media_web_app_db_v12_easy_mobile.py-2615-        status = str(analysis.get("status") or "translated")
media_web_app_db_v12_easy_mobile.py-2616-        if status in {"music_only", "no_speech"}:
media_web_app_db_v12_easy_mobile.py-2617-            mark_audio_text_no_body(task_id, status, str(analysis.get("content_type") or ""), lang=lang, source=source)
media_web_app_db_v12_easy_mobile.py-2618-            return {"ok": True, "status": status}
media_web_app_db_v12_easy_mobile.py-2619-        update_task(
media_web_app_db_v12_easy_mobile.py-2620-            task_id,
media_web_app_db_v12_easy_mobile.py-2621-            audio_text_original=original,
media_web_app_db_v12_easy_mobile.py-2622-            audio_text_zh=str(analysis.get("zh") or "").strip(),
media_web_app_db_v12_easy_mobile.py-2623-            audio_text_lang=lang,
media_web_app_db_v12_easy_mobile.py-2624-            audio_text_status="translated",
media_web_app_db_v12_easy_mobile.py-2625-            audio_text_error="",
media_web_app_db_v12_easy_mobile.py-2626-            audio_text_updated_at=now_str(),
media_web_app_db_v12_easy_mobile.py-2627-            audio_text_source=source,
media_web_app_db_v12_easy_mobile.py-2628-            audio_text_is_music_only=0,
media_web_app_db_v12_easy_mobile.py-2629-        )
media_web_app_db_v12_easy_mobile.py-2630-        return {"ok": True, "status": "translated"}
media_web_app_db_v12_easy_mobile.py-2631-    except Exception as exc:
media_web_app_db_v12_easy_mobile.py-2632-        logging.warning("任务 %s 音频文字处理失败：%s", task_id, exc)
media_web_app_db_v12_easy_mobile.py-2633-        update_task(
media_web_app_db_v12_easy_mobile.py-2634-            task_id,
media_web_app_db_v12_easy_mobile.py-2635-            audio_text_status="error",
media_web_app_db_v12_easy_mobile.py-2636-            audio_text_error=str(exc)[:1000],
media_web_app_db_v12_easy_mobile.py-2637-            audio_text_updated_at=now_str(),
media_web_app_db_v12_easy_mobile.py-2638-            audio_text_source=video_path,
media_web_app_db_v12_easy_mobile.py-2639-            audio_text_is_music_only=0,
media_web_app_db_v12_easy_mobile.py-2640-        )
media_web_app_db_v12_easy_mobile.py-2641-        return {"ok": False, "status": "error", "error": str(exc)}
media_web_app_db_v12_easy_mobile.py-2642-
media_web_app_db_v12_easy_mobile.py-2643-
media_web_app_db_v12_easy_mobile.py-2644-def retranslate_audio_text(task_id):
media_web_app_db_v12_easy_mobile.py-2645-    task = get_task_by_id(task_id)
media_web_app_db_v12_easy_mobile.py-2646-    if not task:
media_web_app_db_v12_easy_mobile.py-2647-        return {"ok": False, "error": "任务不存在"}
media_web_app_db_v12_easy_mobile.py-2648-    original = str(task.get("audio_text_original") or "").strip()
media_web_app_db_v12_easy_mobile.py-2649-    if not original:
media_web_app_db_v12_easy_mobile.py-2650-        return {"ok": False, "error": "没有可翻译的原文"}
media_web_app_db_v12_easy_mobile.py-2651-    zh = translate_audio_text(original, str(task.get("audio_text_lang") or ""))
media_web_app_db_v12_easy_mobile.py-2652-    update_task(
media_web_app_db_v12_easy_mobile.py-2653-        task_id,
media_web_app_db_v12_easy_mobile.py-2654-        audio_text_zh=zh,
media_web_app_db_v12_easy_mobile.py-2655-        audio_text_status="translated",
media_web_app_db_v12_easy_mobile.py-2656-        audio_text_error="",
media_web_app_db_v12_easy_mobile.py-2657-        audio_text_updated_at=now_str(),
media_web_app_db_v12_easy_mobile.py-2658-        audio_text_is_music_only=0,
media_web_app_db_v12_easy_mobile.py-2659-    )
media_web_app_db_v12_easy_mobile.py-2660-    return {"ok": True, "zh": zh}
media_web_app_db_v12_easy_mobile.py-2661-
media_web_app_db_v12_easy_mobile.py-2662-def refresh_task_outputs_from_history(task):
media_web_app_db_v12_easy_mobile.py-2663-    """保存前兜底刷新输出路径。
media_web_app_db_v12_easy_mobile.py-2664-    老任务如果 output_json 里没有 9:16/3:4，但历史Excel里有，可以在保存时自动补上。
media_web_app_db_v12_easy_mobile.py-2665-    """
media_web_app_db_v12_easy_mobile.py-2666-    try:
media_web_app_db_v12_easy_mobile.py-2667-        current = json.loads(task.get("output_json") or "{}")
media_web_app_db_v12_easy_mobile.py-2668-    except Exception:
media_web_app_db_v12_easy_mobile.py-2669-        current = {}
media_web_app_db_v12_easy_mobile.py-2670-    marker = f"DB任务ID:{task.get('id')}"
media_web_app_db_v12_easy_mobile.py-2671-    seq = str(task.get("history_seq") or "").strip()
media_web_app_db_v12_easy_mobile.py-2672-    hist_task_id = str(task.get("history_task_id") or "").strip()
media_web_app_db_v12_easy_mobile.py-2673-    found = None
media_web_app_db_v12_easy_mobile.py-2674-    try:
media_web_app_db_v12_easy_mobile.py:2675:        rows = read_history_all()
media_web_app_db_v12_easy_mobile.py-2676-    except Exception:
media_web_app_db_v12_easy_mobile.py-2677-        rows = []
media_web_app_db_v12_easy_mobile.py-2678-    for row in reversed(rows):
media_web_app_db_v12_easy_mobile.py-2679-        if marker and marker in str(row.get("备注") or ""):
media_web_app_db_v12_easy_mobile.py-2680-            found = row
media_web_app_db_v12_easy_mobile.py-2681-            break
media_web_app_db_v12_easy_mobile.py-2682-        if hist_task_id and hist_task_id == str(row.get("task_id") or "").strip():
media_web_app_db_v12_easy_mobile.py-2683-            found = row
media_web_app_db_v12_easy_mobile.py-2684-            break
media_web_app_db_v12_easy_mobile.py-2685-        if seq and seq == str(row.get("seq") or "").strip():
media_web_app_db_v12_easy_mobile.py-2686-            found = row
media_web_app_db_v12_easy_mobile.py-2687-            break
media_web_app_db_v12_easy_mobile.py-2688-    if not found:
media_web_app_db_v12_easy_mobile.py-2689-        return current
media_web_app_db_v12_easy_mobile.py-2690-    latest = collect_outputs_from_history(found)
media_web_app_db_v12_easy_mobile.py-2691-    merged = dict(current)
media_web_app_db_v12_easy_mobile.py-2692-    changed = False
media_web_app_db_v12_easy_mobile.py-2693-    for k, v in latest.items():
media_web_app_db_v12_easy_mobile.py-2694-        if k not in merged or not path_exists(merged.get(k)):
media_web_app_db_v12_easy_mobile.py-2695-            merged[k] = v
media_web_app_db_v12_easy_mobile.py-2696-            changed = True
media_web_app_db_v12_easy_mobile.py-2697-    if changed:
media_web_app_db_v12_easy_mobile.py-2698-        try:
media_web_app_db_v12_easy_mobile.py-2699-            thumb_path = task.get("thumbnail_path") or ""
media_web_app_db_v12_easy_mobile.py-2700-            if not thumb_path or not path_exists(thumb_path):
media_web_app_db_v12_easy_mobile.py-2701-                thumb_path = make_task_thumbnail(task.get("id"), merged)
media_web_app_db_v12_easy_mobile.py-2702-            update_task(task.get("id"), output_json=json.dumps(merged, ensure_ascii=False), thumbnail_path=thumb_path or task.get("thumbnail_path") or "")
media_web_app_db_v12_easy_mobile.py-2703-        except Exception:
media_web_app_db_v12_easy_mobile.py-2704-            pass
media_web_app_db_v12_easy_mobile.py-2705-    return merged
media_web_app_db_v12_easy_mobile.py-2706-
media_web_app_db_v12_easy_mobile.py-2707-def choose_preview_source(outputs: dict):
media_web_app_db_v12_easy_mobile.py-2708-    """从输出文件里选择一个可用于缩略图的源文件。"""
media_web_app_db_v12_easy_mobile.py-2709-    prefer = [
media_web_app_db_v12_easy_mobile.py-2710-        "成品图片路径（无水印）", "成品图片路径（chibakanna）", "成品图片路径（招财猫）", "成品图片路径（原图）",
media_web_app_db_v12_easy_mobile.py-2711-        "成品视频路径（无水印）", "成品视频路径（chibakanna）", "成品视频路径（招财猫）", "成品视频路径（原视频）",
media_web_app_db_v12_easy_mobile.py-2712-    ]
media_web_app_db_v12_easy_mobile.py-2713-    for k in prefer:
media_web_app_db_v12_easy_mobile.py-2714-        p = outputs.get(k)
media_web_app_db_v12_easy_mobile.py-2715-        if p and path_exists(p):
media_web_app_db_v12_easy_mobile.py-2716-            return p
media_web_app_db_v12_easy_mobile.py-2717-    for p in outputs.values():
media_web_app_db_v12_easy_mobile.py-2718-        if p and path_exists(p):
media_web_app_db_v12_easy_mobile.py-2719-            return p
media_web_app_db_v12_easy_mobile.py-2720-    return ""
media_web_app_db_v12_easy_mobile.py-2721-
media_web_app_db_v12_easy_mobile.py-2722-def is_image_file(path):
media_web_app_db_v12_easy_mobile.py-2723-    return os.path.splitext(str(path or "").lower())[1] in IMAGE_EXTS
media_web_app_db_v12_easy_mobile.py-2724-
media_web_app_db_v12_easy_mobile.py-2725-def is_video_file(path):
media_web_app_db_v12_easy_mobile.py-2726-    return os.path.splitext(str(path or "").lower())[1] in VIDEO_EXTS
media_web_app_db_v12_easy_mobile.py-2727-
media_web_app_db_v12_easy_mobile.py-2728-def run_cmd_quiet(cmd):
media_web_app_db_v12_easy_mobile.py-2729-    return subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding="utf-8", errors="ignore")
media_web_app_db_v12_easy_mobile.py-2730-
media_web_app_db_v12_easy_mobile.py-2731-def make_image_thumbnail(src, out_path, size=360):
media_web_app_db_v12_easy_mobile.py-2732-    from PIL import Image, ImageOps
media_web_app_db_v12_easy_mobile.py-2733-    os.makedirs(os.path.dirname(out_path), exist_ok=True)
media_web_app_db_v12_easy_mobile.py-2734-    with Image.open(src) as img:
media_web_app_db_v12_easy_mobile.py-2735-        img = ImageOps.exif_transpose(img).convert("RGB")
media_web_app_db_v12_easy_mobile.py-2736-        img.thumbnail((size, size), Image.Resampling.LANCZOS)
media_web_app_db_v12_easy_mobile.py-2737-        canvas = Image.new("RGB", (size, size), (248, 248, 248))
media_web_app_db_v12_easy_mobile.py-2738-        x = (size - img.width) // 2
media_web_app_db_v12_easy_mobile.py-2739-        y = (size - img.height) // 2
media_web_app_db_v12_easy_mobile.py-2740-        canvas.paste(img, (x, y))
media_web_app_db_v12_easy_mobile.py-2741-        canvas.save(out_path, format="JPEG", quality=82, optimize=True)
media_web_app_db_v12_easy_mobile.py-2742-    return out_path
media_web_app_db_v12_easy_mobile.py-2743-
media_web_app_db_v12_easy_mobile.py-2744-def ffprobe_duration(path):
media_web_app_db_v12_easy_mobile.py-2745-    try:
media_web_app_db_v12_easy_mobile.py-2746-        proc = run_cmd_quiet(["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "default=nk=1:nw=1", path])
media_web_app_db_v12_easy_mobile.py-2747-        return max(0.0, float((proc.stdout or "0").strip() or 0))
media_web_app_db_v12_easy_mobile.py-2748-    except Exception:
media_web_app_db_v12_easy_mobile.py-2749-        return 0.0
media_web_app_db_v12_easy_mobile.py-2750-
media_web_app_db_v12_easy_mobile.py-2751-def frame_score(image_path):
media_web_app_db_v12_easy_mobile.py-2752-    """简单打分：避开黑屏/纯色/模糊，优先清晰和信息量高的帧。"""
media_web_app_db_v12_easy_mobile.py-2753-    try:
media_web_app_db_v12_easy_mobile.py-2754-        from PIL import Image, ImageStat, ImageFilter
media_web_app_db_v12_easy_mobile.py-2755-        with Image.open(image_path) as img:
media_web_app_db_v12_easy_mobile.py-2756-            img = img.convert("RGB").resize((180, 180))
media_web_app_db_v12_easy_mobile.py-2757-            stat = ImageStat.Stat(img)
media_web_app_db_v12_easy_mobile.py-2758-            brightness = sum(stat.mean) / 3
media_web_app_db_v12_easy_mobile.py-2759-            color_var = sum(stat.var) / 3
media_web_app_db_v12_easy_mobile.py-2760-            gray = img.convert("L")
media_web_app_db_v12_easy_mobile.py-2761-            edges = gray.filter(ImageFilter.FIND_EDGES)
media_web_app_db_v12_easy_mobile.py-2762-            edge_mean = ImageStat.Stat(edges).mean[0]
media_web_app_db_v12_easy_mobile.py-2763-            # 过暗/过亮扣分，颜色变化和边缘多加分
media_web_app_db_v12_easy_mobile.py-2764-            score = color_var * 0.03 + edge_mean * 2.0 - abs(brightness - 135) * 0.45
media_web_app_db_v12_easy_mobile.py-2765-            return score
media_web_app_db_v12_easy_mobile.py-2766-    except Exception:
media_web_app_db_v12_easy_mobile.py-2767-        return -999999
media_web_app_db_v12_easy_mobile.py-2768-
media_web_app_db_v12_easy_mobile.py-2769-def make_video_thumbnail(src, out_path, task_id="", size=360):
media_web_app_db_v12_easy_mobile.py-2770-    """抽取 5 个候选帧，自动选清晰、非黑屏的一张做网页缩略图。"""
media_web_app_db_v12_easy_mobile.py-2771-    os.makedirs(os.path.dirname(out_path), exist_ok=True)
media_web_app_db_v12_easy_mobile.py-2772-    duration = ffprobe_duration(src)
media_web_app_db_v12_easy_mobile.py-2773-    if duration <= 0:
media_web_app_db_v12_easy_mobile.py-2774-        points = [1.0]
media_web_app_db_v12_easy_mobile.py-2775-    elif duration < 5:
media_web_app_db_v12_easy_mobile.py-2776-        points = [max(0.2, duration * 0.45)]
media_web_app_db_v12_easy_mobile.py-2777-    else:
media_web_app_db_v12_easy_mobile.py-2778-        ratios = [0.12, 0.25, 0.42, 0.60, 0.78]
media_web_app_db_v12_easy_mobile.py-2779-        points = [min(max(0.5, duration * r), max(0.5, duration - 0.5)) for r in ratios]
media_web_app_db_v12_easy_mobile.py-2780-    tmp_dir = os.path.join(THUMB_DIR, "_tmp")
media_web_app_db_v12_easy_mobile.py-2781-    os.makedirs(tmp_dir, exist_ok=True)
media_web_app_db_v12_easy_mobile.py-2782-    candidates = []
media_web_app_db_v12_easy_mobile.py-2783-    for idx, sec in enumerate(points):
media_web_app_db_v12_easy_mobile.py-2784-        fp = os.path.join(tmp_dir, f"frame_{task_id or uuid.uuid4().hex}_{idx}.jpg")
media_web_app_db_v12_easy_mobile.py-2785-        cmd = ["ffmpeg", "-y", "-ss", str(round(sec, 2)), "-i", src, "-frames:v", "1", "-q:v", "3", fp]
media_web_app_db_v12_easy_mobile.py-2786-        proc = run_cmd_quiet(cmd)
media_web_app_db_v12_easy_mobile.py-2787-        if os.path.exists(fp) and os.path.getsize(fp) > 0:
media_web_app_db_v12_easy_mobile.py-2788-            candidates.append(fp)
media_web_app_db_v12_easy_mobile.py-2789-    if not candidates:
media_web_app_db_v12_easy_mobile.py-2790-        return ""
media_web_app_db_v12_easy_mobile.py-2791-    best = max(candidates, key=frame_score)
media_web_app_db_v12_easy_mobile.py-2792-    make_image_thumbnail(best, out_path, size=size)
media_web_app_db_v12_easy_mobile.py-2793-    for fp in candidates:
media_web_app_db_v12_easy_mobile.py-2794-        try:
media_web_app_db_v12_easy_mobile.py-2795-            os.remove(fp)
media_web_app_db_v12_easy_mobile.py-2796-        except Exception:
media_web_app_db_v12_easy_mobile.py-2797-            pass
media_web_app_db_v12_easy_mobile.py-2798-    return out_path
media_web_app_db_v12_easy_mobile.py-2799-
media_web_app_db_v12_easy_mobile.py-2800-def make_task_thumbnail(task_id, outputs):
media_web_app_db_v12_easy_mobile.py-2801-    src = choose_preview_source(outputs)
media_web_app_db_v12_easy_mobile.py-2802-    if not src:
media_web_app_db_v12_easy_mobile.py-2803-        return ""
media_web_app_db_v12_easy_mobile.py-2804-    real_src = physical_path(src)
media_web_app_db_v12_easy_mobile.py-2805-    out_path = os.path.join(THUMB_DIR, f"task_{task_id}.jpg")
media_web_app_db_v12_easy_mobile.py-2806-    try:
media_web_app_db_v12_easy_mobile.py-2807-        if is_image_file(real_src):
media_web_app_db_v12_easy_mobile.py-2808-            return make_image_thumbnail(real_src, out_path)
media_web_app_db_v12_easy_mobile.py-2809-        if is_video_file(real_src):
media_web_app_db_v12_easy_mobile.py-2810-            return make_video_thumbnail(real_src, out_path, task_id=str(task_id))
media_web_app_db_v12_easy_mobile.py-2811-    except Exception as e:
media_web_app_db_v12_easy_mobile.py-2812-        print(f"缩略图生成失败 task={task_id}: {e}")
media_web_app_db_v12_easy_mobile.py-2813-    return ""
media_web_app_db_v12_easy_mobile.py-2814-
media_web_app_db_v12_easy_mobile.py-2815-def find_latest_history_for_db_task(task_id, before_count=0):
media_web_app_db_v12_easy_mobile.py:2816:    rows = read_history_all()
media_web_app_db_v12_easy_mobile.py-2817-    new_rows = rows[before_count:] if before_count and len(rows) >= before_count else rows
media_web_app_db_v12_easy_mobile.py-2818-    marker = f"DB任务ID:{task_id}"
media_web_app_db_v12_easy_mobile.py-2819-    for row in reversed(new_rows):
media_web_app_db_v12_easy_mobile.py-2820-        if marker in str(row.get("备注") or ""):
media_web_app_db_v12_easy_mobile.py-2821-            return row
media_web_app_db_v12_easy_mobile.py-2822-    return new_rows[-1] if new_rows else (rows[-1] if rows else None)
media_web_app_db_v12_easy_mobile.py-2823-
media_web_app_db_v12_easy_mobile.py-2824-# =========================
media_web_app_db_v12_easy_mobile.py-2825-# 导入历史Excel
media_web_app_db_v12_easy_mobile.py-2826-# =========================
media_web_app_db_v12_easy_mobile.py-2827-def make_import_key(row):
media_web_app_db_v12_easy_mobile.py-2828-    task_id = str(row.get("task_id") or "").strip()
media_web_app_db_v12_easy_mobile.py-2829-    seq = str(row.get("seq") or "").strip()
media_web_app_db_v12_easy_mobile.py-2830-    if task_id or seq:
media_web_app_db_v12_easy_mobile.py-2831-        return f"hist|{task_id}|{seq}"
media_web_app_db_v12_easy_mobile.py-2832-    product = str(row.get("识别商品名") or row.get("商品名") or "").strip()
media_web_app_db_v12_easy_mobile.py-2833-    source = str(row.get("原视频链接") or row.get("图片链接") or row.get("本地图片路径") or row.get("原视频路径") or row.get("原图片路径") or "").strip()
media_web_app_db_v12_easy_mobile.py-2834-    t = str(row.get("最后处理时间") or row.get("Excel录入时间") or "").strip()
media_web_app_db_v12_easy_mobile.py-2835-    return f"hist|{product}|{source}|{t}"
media_web_app_db_v12_easy_mobile.py-2836-
media_web_app_db_v12_easy_mobile.py-2837-def infer_media_kind_from_history(row):
media_web_app_db_v12_easy_mobile.py-2838-    if row.get("成品视频路径（原视频）") or row.get("原视频路径"):
media_web_app_db_v12_easy_mobile.py-2839-        return "视频"
media_web_app_db_v12_easy_mobile.py-2840-    if row.get("成品图片路径（原图）") or row.get("原图片路径"):
media_web_app_db_v12_easy_mobile.py-2841-        return "图片"
media_web_app_db_v12_easy_mobile.py-2842-    return str(row.get("图片/视频分量") or "").strip() or "视频"
media_web_app_db_v12_easy_mobile.py-2843-
media_web_app_db_v12_easy_mobile.py:2844:def import_history_excel():
media_web_app_db_v12_easy_mobile.py-2845-    init_db()
media_web_app_db_v12_easy_mobile.py:2846:    rows = read_history_all()
media_web_app_db_v12_easy_mobile.py-2847-    added = 0
media_web_app_db_v12_easy_mobile.py-2848-    skipped = 0
media_web_app_db_v12_easy_mobile.py-2849-    with db_connect() as conn:
media_web_app_db_v12_easy_mobile.py-2850-        for row in rows:
media_web_app_db_v12_easy_mobile.py-2851-            key = make_import_key(row)
media_web_app_db_v12_easy_mobile.py-2852-            exists = conn.execute("SELECT id FROM tasks WHERE import_key=?", (key,)).fetchone()
media_web_app_db_v12_easy_mobile.py-2853-            if exists:
media_web_app_db_v12_easy_mobile.py-2854-                skipped += 1
media_web_app_db_v12_easy_mobile.py-2855-                continue
media_web_app_db_v12_easy_mobile.py-2856-            outputs = collect_outputs_from_history(row)
media_web_app_db_v12_easy_mobile.py-2857-            thumb_path = make_task_thumbnail(f"hist_{added+1}", outputs) if outputs else ""
media_web_app_db_v12_easy_mobile.py-2858-            product = str(row.get("识别商品名") or row.get("商品名") or row.get("标题") or "").strip()
media_web_app_db_v12_easy_mobile.py-2859-            category = str(row.get("任务分类") or row.get("输出大分类") or "").strip() or "历史导入"
media_web_app_db_v12_easy_mobile.py-2860-            media_kind = infer_media_kind_from_history(row)
media_web_app_db_v12_easy_mobile.py-2861-            source = str(row.get("原视频链接") or row.get("图片链接") or row.get("本地图片路径") or row.get("原视频路径") or row.get("原图片路径") or "").strip()
media_web_app_db_v12_easy_mobile.py-2862-            status = str(row.get("处理状态") or "").strip() or "已完成"
media_web_app_db_v12_easy_mobile.py-2863-            if status not in ["已完成", "失败"]:
media_web_app_db_v12_easy_mobile.py-2864-                status = "已完成" if outputs else status
media_web_app_db_v12_easy_mobile.py-2865-            conn.execute("""
media_web_app_db_v12_easy_mobile.py-2866-            INSERT INTO tasks
media_web_app_db_v12_easy_mobile.py-2867-            (batch_id, category, media_kind, source_type, source, product_name_input, product_name_detected,
media_web_app_db_v12_easy_mobile.py-2868-             status, error, created_at, started_at, finished_at, crf, preset, note, history_seq, history_task_id,
media_web_app_db_v12_easy_mobile.py-2869-             import_key, output_json, thumbnail_path)
media_web_app_db_v12_easy_mobile.py-2870-            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?, '', '', ?, ?, ?, ?, ?, ?)
media_web_app_db_v12_easy_mobile.py-2871-            """, (
media_web_app_db_v12_easy_mobile.py-2872-                "历史导入",
media_web_app_db_v12_easy_mobile.py-2873-                category,
media_web_app_db_v12_easy_mobile.py-2874-                media_kind,
media_web_app_db_v12_easy_mobile.py-2875-                "history",
media_web_app_db_v12_easy_mobile.py-2876-                source,
media_web_app_db_v12_easy_mobile.py-2877-                str(row.get("商品名") or ""),
media_web_app_db_v12_easy_mobile.py-2878-                product,
media_web_app_db_v12_easy_mobile.py-2879-                status,
media_web_app_db_v12_easy_mobile.py-2880-                str(row.get("失败原因") or ""),
media_web_app_db_v12_easy_mobile.py-2881-                str(row.get("Excel录入时间") or row.get("日期") or now_str()),
media_web_app_db_v12_easy_mobile.py-2882-                str(row.get("最后处理时间") or ""),
media_web_app_db_v12_easy_mobile.py-2883-                "从历史Excel导入",
media_web_app_db_v12_easy_mobile.py-2884-                str(row.get("seq") or ""),
media_web_app_db_v12_easy_mobile.py-2885-                str(row.get("task_id") or ""),
media_web_app_db_v12_easy_mobile.py-2886-                key,
media_web_app_db_v12_easy_mobile.py-2887-                json.dumps(outputs, ensure_ascii=False),
media_web_app_db_v12_easy_mobile.py-2888-                thumb_path,
media_web_app_db_v12_easy_mobile.py-2889-            ))
media_web_app_db_v12_easy_mobile.py-2890-            added += 1
media_web_app_db_v12_easy_mobile.py-2891-        conn.commit()
media_web_app_db_v12_easy_mobile.py-2892-    return added, skipped
media_web_app_db_v12_easy_mobile.py-2893-
media_web_app_db_v12_easy_mobile.py-2894-# =========================
media_web_app_db_v12_easy_mobile.py-2895-# Worker
media_web_app_db_v12_easy_mobile.py-2896-# =========================
media_web_app_db_v12_easy_mobile.py:2897:def run_processor_for_task(task):
media_web_app_db_v12_easy_mobile.py-2898-    before_count = history_count_safe()
media_web_app_db_v12_easy_mobile.py:2899:    clear_task_excel_and_write_one(task)
media_web_app_db_v12_easy_mobile.py-2900-    if not os.path.exists(PROCESSOR_SCRIPT):
media_web_app_db_v12_easy_mobile.py-2901-        raise FileNotFoundError(f"找不到处理程序：{PROCESSOR_SCRIPT}")
media_web_app_db_v12_easy_mobile.py-2902-    env = os.environ.copy()
media_web_app_db_v12_easy_mobile.py-2903-    env["MEDIA_WEB_MODE"] = "1"
media_web_app_db_v12_easy_mobile.py-2904-
media_web_app_db_v12_easy_mobile.py-2905-    try:
media_web_app_db_v12_easy_mobile.py-2906-        proc = subprocess.run(
media_web_app_db_v12_easy_mobile.py-2907-            [sys.executable, PROCESSOR_SCRIPT],
media_web_app_db_v12_easy_mobile.py-2908-            cwd=os.path.dirname(PROCESSOR_SCRIPT),
media_web_app_db_v12_easy_mobile.py-2909-            capture_output=True,
media_web_app_db_v12_easy_mobile.py-2910-            text=True,
media_web_app_db_v12_easy_mobile.py-2911-            encoding="utf-8",
media_web_app_db_v12_easy_mobile.py-2912-            errors="ignore",
media_web_app_db_v12_easy_mobile.py-2913-            env=env,
media_web_app_db_v12_easy_mobile.py-2914-            timeout=PROCESS_TIMEOUT_SECONDS,
media_web_app_db_v12_easy_mobile.py-2915-        )
media_web_app_db_v12_easy_mobile.py-2916-    except subprocess.TimeoutExpired as e:
media_web_app_db_v12_easy_mobile.py-2917-        out = (e.stdout or "") if isinstance(e.stdout, str) else ""
media_web_app_db_v12_easy_mobile.py-2918-        err = (e.stderr or "") if isinstance(e.stderr, str) else ""
media_web_app_db_v12_easy_mobile.py-2919-        log_tail = (out[-2000:] + "\n" + err[-2000:]).strip()
media_web_app_db_v12_easy_mobile.py-2920-        raise RuntimeError(f"处理超过10分钟，已自动跳过。{log_tail}")
media_web_app_db_v12_easy_mobile.py-2921-
media_web_app_db_v12_easy_mobile.py-2922-    log_tail = ((proc.stdout or "")[-4000:] + "\n" + (proc.stderr or "")[-4000:]).strip()
media_web_app_db_v12_easy_mobile.py-2923-    if proc.returncode != 0:
media_web_app_db_v12_easy_mobile.py-2924-        raise RuntimeError(friendly_processor_error(log_tail or "处理程序返回失败"))
media_web_app_db_v12_easy_mobile.py-2925-    hist = find_latest_history_for_db_task(task["id"], before_count=before_count)
media_web_app_db_v12_easy_mobile.py-2926-    if not hist:
media_web_app_db_v12_easy_mobile.py-2927-        raise RuntimeError("处理完成，但没有在历史Excel中找到结果。")
media_web_app_db_v12_easy_mobile.py-2928-    outputs = collect_outputs_from_history(hist)
media_web_app_db_v12_easy_mobile.py-2929-    product = hist.get("识别商品名") or hist.get("商品名") or task.get("product_name_input") or ""
media_web_app_db_v12_easy_mobile.py-2930-    thumb_path = make_task_thumbnail(task["id"], outputs)
media_web_app_db_v12_easy_mobile.py-2931-    update_task(
media_web_app_db_v12_easy_mobile.py-2932-        task["id"],
media_web_app_db_v12_easy_mobile.py-2933-        status="已完成",
media_web_app_db_v12_easy_mobile.py-2934-        error="",
media_web_app_db_v12_easy_mobile.py-2935-        finished_at=now_str(),
media_web_app_db_v12_easy_mobile.py-2936-        product_name_detected=product,
media_web_app_db_v12_easy_mobile.py-2937-        history_seq=str(hist.get("seq") or ""),
media_web_app_db_v12_easy_mobile.py-2938-        history_task_id=str(hist.get("task_id") or ""),
media_web_app_db_v12_easy_mobile.py-2939-        output_json=json.dumps(outputs, ensure_ascii=False),
media_web_app_db_v12_easy_mobile.py-2940-        thumbnail_path=thumb_path,
media_web_app_db_v12_easy_mobile.py-2941-    )
media_web_app_db_v12_easy_mobile.py-2942-    if str(task.get("media_kind") or "") == "视频":
media_web_app_db_v12_easy_mobile.py-2943-        process_task_audio_text(task, outputs)
media_web_app_db_v12_easy_mobile.py-2944-    done_task = dict(task)
media_web_app_db_v12_easy_mobile.py-2945-    done_task["product_name_detected"] = product
media_web_app_db_v12_easy_mobile.py-2946-    create_notification(done_task, "成功", quantity=1)
media_web_app_db_v12_easy_mobile.py-2947-
media_web_app_db_v12_easy_mobile.py-2948-
media_web_app_db_v12_easy_mobile.py:2949:def run_processor_for_tasks_batch(tasks):
media_web_app_db_v12_easy_mobile.py-2950-    """批量图片任务：一次写 Excel、一次启动处理程序，再按 DB任务ID 回填每条任务。"""
media_web_app_db_v12_easy_mobile.py-2951-    if not tasks:
media_web_app_db_v12_easy_mobile.py-2952-        return 0
media_web_app_db_v12_easy_mobile.py-2953-    before_count = history_count_safe()
media_web_app_db_v12_easy_mobile.py:2954:    clear_task_excel_and_write_many(tasks)
media_web_app_db_v12_easy_mobile.py-2955-    if not os.path.exists(PROCESSOR_SCRIPT):
media_web_app_db_v12_easy_mobile.py-2956-        raise FileNotFoundError(f"找不到处理程序：{PROCESSOR_SCRIPT}")
media_web_app_db_v12_easy_mobile.py-2957-
media_web_app_db_v12_easy_mobile.py-2958-    env = os.environ.copy()
media_web_app_db_v12_easy_mobile.py-2959-    env["MEDIA_WEB_MODE"] = "1"
media_web_app_db_v12_easy_mobile.py-2960-    try:
media_web_app_db_v12_easy_mobile.py-2961-        proc = subprocess.run(
media_web_app_db_v12_easy_mobile.py-2962-            [sys.executable, PROCESSOR_SCRIPT],
media_web_app_db_v12_easy_mobile.py-2963-            cwd=os.path.dirname(PROCESSOR_SCRIPT),
media_web_app_db_v12_easy_mobile.py-2964-            capture_output=True,
media_web_app_db_v12_easy_mobile.py-2965-            text=True,
media_web_app_db_v12_easy_mobile.py-2966-            encoding="utf-8",
media_web_app_db_v12_easy_mobile.py-2967-            errors="ignore",
media_web_app_db_v12_easy_mobile.py-2968-            env=env,
media_web_app_db_v12_easy_mobile.py-2969-            timeout=PROCESS_TIMEOUT_SECONDS,
media_web_app_db_v12_easy_mobile.py-2970-        )
media_web_app_db_v12_easy_mobile.py-2971-    except subprocess.TimeoutExpired as e:
media_web_app_db_v12_easy_mobile.py-2972-        out = (e.stdout or "") if isinstance(e.stdout, str) else ""
media_web_app_db_v12_easy_mobile.py-2973-        err = (e.stderr or "") if isinstance(e.stderr, str) else ""
media_web_app_db_v12_easy_mobile.py-2974-        log_tail = (out[-2000:] + "\n" + err[-2000:]).strip()
media_web_app_db_v12_easy_mobile.py-2975-        raise RuntimeError(f"批量图片处理超过10分钟，已自动跳过这一批。{log_tail}")
media_web_app_db_v12_easy_mobile.py-2976-
media_web_app_db_v12_easy_mobile.py-2977-    log_tail = ((proc.stdout or "")[-4000:] + "\n" + (proc.stderr or "")[-4000:]).strip()
media_web_app_db_v12_easy_mobile.py-2978-    if proc.returncode != 0:
media_web_app_db_v12_easy_mobile.py-2979-        raise RuntimeError(friendly_processor_error(log_tail or "处理程序返回失败"))
media_web_app_db_v12_easy_mobile.py-2980-
media_web_app_db_v12_easy_mobile.py:2981:    rows = read_history_all()
media_web_app_db_v12_easy_mobile.py-2982-    new_rows = rows[before_count:] if before_count and len(rows) >= before_count else rows
media_web_app_db_v12_easy_mobile.py-2983-    done = 0
media_web_app_db_v12_easy_mobile.py-2984-    for task in tasks:
media_web_app_db_v12_easy_mobile.py-2985-        marker = f"DB任务ID:{task['id']}"
media_web_app_db_v12_easy_mobile.py-2986-        hist = None
media_web_app_db_v12_easy_mobile.py-2987-        for row in reversed(new_rows):
media_web_app_db_v12_easy_mobile.py-2988-            if marker in str(row.get("备注") or ""):
media_web_app_db_v12_easy_mobile.py-2989-                hist = row
media_web_app_db_v12_easy_mobile.py-2990-                break
media_web_app_db_v12_easy_mobile.py-2991-        if not hist:
media_web_app_db_v12_easy_mobile.py-2992-            update_task(task["id"], status="失败", error="批量处理完成，但历史Excel没有找到本任务结果", finished_at=now_str())
media_web_app_db_v12_easy_mobile.py-2993-            create_notification(task, "失败", quantity=1, error="批量处理完成，但历史Excel没有找到本任务结果")
media_web_app_db_v12_easy_mobile.py-2994-            continue
media_web_app_db_v12_easy_mobile.py-2995-        outputs = collect_outputs_from_history(hist)
media_web_app_db_v12_easy_mobile.py-2996-        product = hist.get("识别商品名") or hist.get("商品名") or task.get("product_name_input") or ""
media_web_app_db_v12_easy_mobile.py-2997-        thumb_path = make_task_thumbnail(task["id"], outputs)
media_web_app_db_v12_easy_mobile.py-2998-        status = str(hist.get("处理状态") or "已完成")
media_web_app_db_v12_easy_mobile.py-2999-        if status == "失败":
media_web_app_db_v12_easy_mobile.py-3000-            error_text = str(hist.get("失败原因") or "处理失败")[-3000:]
media_web_app_db_v12_easy_mobile.py-3001-            update_task(
media_web_app_db_v12_easy_mobile.py-3002-                task["id"], status="失败", error=error_text,
media_web_app_db_v12_easy_mobile.py-3003-                finished_at=now_str(), product_name_detected=product,
media_web_app_db_v12_easy_mobile.py-3004-                history_seq=str(hist.get("seq") or ""), history_task_id=str(hist.get("task_id") or ""),
media_web_app_db_v12_easy_mobile.py-3005-                output_json=json.dumps(outputs, ensure_ascii=False), thumbnail_path=thumb_path,
media_web_app_db_v12_easy_mobile.py-3006-            )
media_web_app_db_v12_easy_mobile.py-3007-            fail_task = dict(task)
media_web_app_db_v12_easy_mobile.py-3008-            fail_task["product_name_detected"] = product
media_web_app_db_v12_easy_mobile.py-3009-            create_notification(fail_task, "失败", quantity=1, error=error_text)
media_web_app_db_v12_easy_mobile.py-3010-        else:
media_web_app_db_v12_easy_mobile.py-3011-            update_task(
media_web_app_db_v12_easy_mobile.py-3012-                task["id"], status="已完成", error="", finished_at=now_str(),
media_web_app_db_v12_easy_mobile.py-3013-                product_name_detected=product, history_seq=str(hist.get("seq") or ""),
media_web_app_db_v12_easy_mobile.py-3014-                history_task_id=str(hist.get("task_id") or ""),
media_web_app_db_v12_easy_mobile.py-3015-                output_json=json.dumps(outputs, ensure_ascii=False), thumbnail_path=thumb_path,
media_web_app_db_v12_easy_mobile.py-3016-            )
media_web_app_db_v12_easy_mobile.py-3017-            done_task = dict(task)
media_web_app_db_v12_easy_mobile.py-3018-            done_task["product_name_detected"] = product
media_web_app_db_v12_easy_mobile.py-3019-            create_notification(done_task, "成功", quantity=1)
media_web_app_db_v12_easy_mobile.py-3020-            done += 1
media_web_app_db_v12_easy_mobile.py-3021-    return done
media_web_app_db_v12_easy_mobile.py-3022-
media_web_app_db_v12_easy_mobile.py-3023-
media_web_app_db_v12_easy_mobile.py-3024-def _sync_worker_running():
media_web_app_db_v12_easy_mobile.py-3025-    global _worker_running
media_web_app_db_v12_easy_mobile.py-3026-    _worker_running = (_image_worker_running > 0 or _video_worker_running > 0)
media_web_app_db_v12_easy_mobile.py-3027-
media_web_app_db_v12_easy_mobile.py-3028-def _start_image_worker():
media_web_app_db_v12_easy_mobile.py-3029-    global _image_worker_running, _last_run
media_web_app_db_v12_easy_mobile.py-3030-    with _image_lock:
media_web_app_db_v12_easy_mobile.py-3031-        if _image_worker_running >= IMAGE_WORKER_CONCURRENCY:
media_web_app_db_v12_easy_mobile.py-3032-            return False
media_web_app_db_v12_easy_mobile.py-3033-        _image_worker_running += 1
media_web_app_db_v12_easy_mobile.py-3034-        _sync_worker_running()
media_web_app_db_v12_easy_mobile.py-3035-
media_web_app_db_v12_easy_mobile.py-3036-    def run():
media_web_app_db_v12_easy_mobile.py-3037-        global _image_worker_running, _last_run
media_web_app_db_v12_easy_mobile.py-3038-        processed = 0
media_web_app_db_v12_easy_mobile.py-3039-        try:
media_web_app_db_v12_easy_mobile.py-3040-            while True:
media_web_app_db_v12_easy_mobile.py-3041-                image_tasks = get_waiting_image_tasks(limit=IMAGE_BATCH_LIMIT)
media_web_app_db_v12_easy_mobile.py-3042-                if not image_tasks:
media_web_app_db_v12_easy_mobile.py-3043-                    break
media_web_app_db_v12_easy_mobile.py-3044-                ids = [t["id"] for t in image_tasks]
media_web_app_db_v12_easy_mobile.py-3045-                for t in image_tasks:
media_web_app_db_v12_easy_mobile.py-3046-                    update_task(t["id"], status="处理中", started_at=now_str(), error="")
media_web_app_db_v12_easy_mobile.py-3047-                _last_run = {"status": "运行中", "time": now_str(), "message": f"图片队列处理中 {len(image_tasks)} 个：{ids}"}
media_web_app_db_v12_easy_mobile.py-3048-                try:
media_web_app_db_v12_easy_mobile.py:3049:                    processed += run_processor_for_tasks_batch(image_tasks)
media_web_app_db_v12_easy_mobile.py-3050-                except Exception as e:
media_web_app_db_v12_easy_mobile.py-3051-                    error_text = friendly_processor_error(e)
media_web_app_db_v12_easy_mobile.py-3052-                    for t in image_tasks:
media_web_app_db_v12_easy_mobile.py-3053-                        update_task(t["id"], status="失败", error=error_text, finished_at=now_str())
media_web_app_db_v12_easy_mobile.py-3054-                        create_notification(t, "失败", quantity=1, error=error_text)
media_web_app_db_v12_easy_mobile.py-3055-                    _last_run = {"status": "失败", "time": now_str(), "message": f"图片队列失败：{error_text}"}
media_web_app_db_v12_easy_mobile.py-3056-        finally:
media_web_app_db_v12_easy_mobile.py-3057-            with _image_lock:
media_web_app_db_v12_easy_mobile.py-3058-                _image_worker_running = max(0, _image_worker_running - 1)
media_web_app_db_v12_easy_mobile.py-3059-                _sync_worker_running()
media_web_app_db_v12_easy_mobile.py-3060-            if not _worker_running:
media_web_app_db_v12_easy_mobile.py-3061-                _last_run = {"status": "完成", "time": now_str(), "message": f"队列处理完成。图片本轮 {processed} 个。"}
media_web_app_db_v12_easy_mobile.py-3062-
media_web_app_db_v12_easy_mobile.py-3063-    threading.Thread(target=run, daemon=True, name="image_queue_worker").start()
media_web_app_db_v12_easy_mobile.py-3064-    return True
media_web_app_db_v12_easy_mobile.py-3065-
media_web_app_db_v12_easy_mobile.py-3066-def _start_video_worker():
media_web_app_db_v12_easy_mobile.py-3067-    global _video_worker_running, _last_run
media_web_app_db_v12_easy_mobile.py-3068-    with _video_lock:
media_web_app_db_v12_easy_mobile.py-3069-        if _video_worker_running >= VIDEO_WORKER_CONCURRENCY:
media_web_app_db_v12_easy_mobile.py-3070-            return False
media_web_app_db_v12_easy_mobile.py-3071-        _video_worker_running += 1
media_web_app_db_v12_easy_mobile.py-3072-        _sync_worker_running()
media_web_app_db_v12_easy_mobile.py-3073-
media_web_app_db_v12_easy_mobile.py-3074-    def run():
media_web_app_db_v12_easy_mobile.py-3075-        global _video_worker_running, _last_run
media_web_app_db_v12_easy_mobile.py-3076-        processed = 0
media_web_app_db_v12_easy_mobile.py-3077-        try:
media_web_app_db_v12_easy_mobile.py-3078-            while True:
media_web_app_db_v12_easy_mobile.py-3079-                task = get_next_waiting_task(media_kind="视频")
media_web_app_db_v12_easy_mobile.py-3080-                if not task:
media_web_app_db_v12_easy_mobile.py-3081-                    break
media_web_app_db_v12_easy_mobile.py-3082-                update_task(task["id"], status="处理中", started_at=now_str(), error="")
media_web_app_db_v12_easy_mobile.py-3083-                _last_run = {"status": "运行中", "time": now_str(), "message": f"视频队列处理中 #{task['id']}：{task['category']} {task['source']}"}
media_web_app_db_v12_easy_mobile.py-3084-                try:
media_web_app_db_v12_easy_mobile.py:3085:                    run_processor_for_task(task)
media_web_app_db_v12_easy_mobile.py-3086-                    processed += 1
media_web_app_db_v12_easy_mobile.py-3087-                except Exception as e:
media_web_app_db_v12_easy_mobile.py-3088-                    error_text = friendly_processor_error(e)
media_web_app_db_v12_easy_mobile.py-3089-                    update_task(task["id"], status="失败", error=error_text, finished_at=now_str())
media_web_app_db_v12_easy_mobile.py-3090-                    create_notification(task, "失败", quantity=1, error=error_text)
media_web_app_db_v12_easy_mobile.py-3091-                    _last_run = {"status": "失败", "time": now_str(), "message": f"视频任务 #{task['id']} 失败：{error_text}"}
media_web_app_db_v12_easy_mobile.py-3092-        finally:
media_web_app_db_v12_easy_mobile.py-3093-            with _video_lock:
media_web_app_db_v12_easy_mobile.py-3094-                _video_worker_running = max(0, _video_worker_running - 1)
media_web_app_db_v12_easy_mobile.py-3095-                _sync_worker_running()
media_web_app_db_v12_easy_mobile.py-3096-            if not _worker_running:
media_web_app_db_v12_easy_mobile.py-3097-                _last_run = {"status": "完成", "time": now_str(), "message": f"队列处理完成。视频本轮 {processed} 个。"}
media_web_app_db_v12_easy_mobile.py-3098-
media_web_app_db_v12_easy_mobile.py-3099-    threading.Thread(target=run, daemon=True, name="video_queue_worker").start()
media_web_app_db_v12_easy_mobile.py-3100-    return True
media_web_app_db_v12_easy_mobile.py-3101-
media_web_app_db_v12_easy_mobile.py-3102-def worker_loop():
media_web_app_db_v12_easy_mobile.py-3103-    image_started = _start_image_worker()
media_web_app_db_v12_easy_mobile.py-3104-    video_started = _start_video_worker()
media_web_app_db_v12_easy_mobile.py-3105-    if image_started or video_started:
media_web_app_db_v12_easy_mobile.py-3106-        return True, "图片/视频队列已启动。"
media_web_app_db_v12_easy_mobile.py-3107-    return False, "后台队列正在处理。"
media_web_app_db_v12_easy_mobile.py-3108-
media_web_app_db_v12_easy_mobile.py-3109-# =========================
media_web_app_db_v12_easy_mobile.py-3110-# 文件/打包
media_web_app_db_v12_easy_mobile.py-3111-# =========================
media_web_app_db_v12_easy_mobile.py-3112-def save_upload(upload: UploadFile, numbered_name=""):
media_web_app_db_v12_easy_mobile.py-3113-    original = safe_filename(upload.filename or f"upload_{uuid.uuid4().hex}")
media_web_app_db_v12_easy_mobile.py-3114-    ext = os.path.splitext(original)[1].lower()
media_web_app_db_v12_easy_mobile.py-3115-    if ext in IMAGE_EXTS:
media_web_app_db_v12_easy_mobile.py-3116-        target_dir = UPLOAD_IMAGE_DIR
media_web_app_db_v12_easy_mobile.py-3117-        media_kind = "图片"
media_web_app_db_v12_easy_mobile.py-3118-    elif ext in VIDEO_EXTS:
media_web_app_db_v12_easy_mobile.py-3119-        target_dir = UPLOAD_VIDEO_DIR
media_web_app_db_v12_easy_mobile.py-3120-        media_kind = "视频"
media_web_app_db_v12_easy_mobile.py-3121-    else:
media_web_app_db_v12_easy_mobile.py-3122-        raise HTTPException(status_code=400, detail=f"不支持的文件类型：{ext}")
media_web_app_db_v12_easy_mobile.py-3123-    os.makedirs(target_dir, exist_ok=True)
media_web_app_db_v12_easy_mobile.py-3124-    if numbered_name and media_kind == "图片":
media_web_app_db_v12_easy_mobile.py-3125-        name = safe_filename(numbered_name, "图片") + ext
media_web_app_db_v12_easy_mobile.py-3126-        if os.path.exists(os.path.join(target_dir, name)):
media_web_app_db_v12_easy_mobile.py-3127-            name = f"{safe_filename(numbered_name, '图片')}_{uuid.uuid4().hex[:6]}{ext}"
media_web_app_db_v12_easy_mobile.py-3128-    else:
media_web_app_db_v12_easy_mobile.py-3129-        name = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}_{original}"
media_web_app_db_v12_easy_mobile.py-3130-    target = os.path.join(target_dir, name)
media_web_app_db_v12_easy_mobile.py-3131-    with open(target, "wb") as f:
media_web_app_db_v12_easy_mobile.py-3132-        shutil.copyfileobj(upload.file, f)
media_web_app_db_v12_easy_mobile.py-3133-    return target, media_kind
media_web_app_db_v12_easy_mobile.py-3134-
media_web_app_db_v12_easy_mobile.py-3135-def build_batch_image_names(files, product_name=""):
media_web_app_db_v12_easy_mobile.py-3136-    total = len(files or [])
media_web_app_db_v12_easy_mobile.py-3137-    if total <= 1:
media_web_app_db_v12_easy_mobile.py-3138-        return [str(product_name or "").strip()] * total
media_web_app_db_v12_easy_mobile.py-3139-    names = []
media_web_app_db_v12_easy_mobile.py-3140-    for index, upload in enumerate(files, 1):
media_web_app_db_v12_easy_mobile.py-3141-        original = safe_filename(upload.filename or "")
media_web_app_db_v12_easy_mobile.py-3142-        ext = os.path.splitext(original)[1].lower()
media_web_app_db_v12_easy_mobile.py-3143-        if ext not in IMAGE_EXTS:
media_web_app_db_v12_easy_mobile.py-3144-            names.append(str(product_name or "").strip())
media_web_app_db_v12_easy_mobile.py-3145-            continue
media_web_app_db_v12_easy_mobile.py-3146-        base = str(product_name or "").strip() or os.path.splitext(original)[0] or "图片"
media_web_app_db_v12_easy_mobile.py-3147-        names.append(f"{base}_{index:02d}_{total:02d}")
media_web_app_db_v12_easy_mobile.py-3148-    return names
media_web_app_db_v12_easy_mobile.py-3149-
media_web_app_db_v12_easy_mobile.py-3150-def save_receipt_upload(upload: UploadFile):
media_web_app_db_v12_easy_mobile.py-3151-    original = safe_filename(upload.filename or f"receipt_{uuid.uuid4().hex}")
media_web_app_db_v12_easy_mobile.py-3152-    ext = os.path.splitext(original)[1].lower()
media_web_app_db_v12_easy_mobile.py-3153-    if ext not in RECEIPT_EXTS:
media_web_app_db_v12_easy_mobile.py-3154-        raise HTTPException(status_code=400, detail="小票当前只支持图片")
media_web_app_db_v12_easy_mobile.py-3155-    os.makedirs(RECEIPT_DIR, exist_ok=True)
media_web_app_db_v12_easy_mobile.py-3156-    name = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}_{original}"
media_web_app_db_v12_easy_mobile.py-3157-    target = os.path.join(RECEIPT_DIR, name)
media_web_app_db_v12_easy_mobile.py-3158-    with open(target, "wb") as f:
media_web_app_db_v12_easy_mobile.py-3159-        shutil.copyfileobj(upload.file, f)
media_web_app_db_v12_easy_mobile.py-3160-    return target
media_web_app_db_v12_easy_mobile.py-3161-
media_web_app_db_v12_easy_mobile.py-3162-
media_web_app_db_v12_easy_mobile.py-3163-def save_poster_upload(upload: UploadFile):
media_web_app_db_v12_easy_mobile.py-3164-    original = safe_filename(upload.filename or f"poster_{uuid.uuid4().hex}")
media_web_app_db_v12_easy_mobile.py-3165-    ext = os.path.splitext(original)[1].lower()
--
media_web_app_db_v12_easy_mobile.py-4690-        action_class += " only-one"
media_web_app_db_v12_easy_mobile.py-4691-
media_web_app_db_v12_easy_mobile.py-4692-    more_links = ""
media_web_app_db_v12_easy_mobile.py-4693-    seen_more_paths = set()
media_web_app_db_v12_easy_mobile.py-4694-    output_items = list(outputs.items())
media_web_app_db_v12_easy_mobile.py-4695-    output_items.sort(key=lambda item: ("_" not in str(item[0]), str(item[0])))
media_web_app_db_v12_easy_mobile.py-4696-    for k, p in output_items:
media_web_app_db_v12_easy_mobile.py-4697-        real_p = physical_path(p)
media_web_app_db_v12_easy_mobile.py-4698-        path_key = os.path.normcase(os.path.abspath(real_p)) if real_p else ""
media_web_app_db_v12_easy_mobile.py-4699-        if path_key and path_key in seen_more_paths:
media_web_app_db_v12_easy_mobile.py-4700-            continue
media_web_app_db_v12_easy_mobile.py-4701-        if path_key:
media_web_app_db_v12_easy_mobile.py-4702-            seen_more_paths.add(path_key)
media_web_app_db_v12_easy_mobile.py-4703-        label = output_label(k)
media_web_app_db_v12_easy_mobile.py-4704-        if is_previewable(p):
media_web_app_db_v12_easy_mobile.py-4705-            more_links += f'<a class="btn btn3" href="/preview?path={h(p)}&task_id={task["id"]}">{h(label)}</a>'
media_web_app_db_v12_easy_mobile.py-4706-        if is_image_file(real_p) or is_video_file(real_p):
media_web_app_db_v12_easy_mobile.py-4707-            ios_u = '/ios_save?path=' + quote(real_p, safe='')
media_web_app_db_v12_easy_mobile.py-4708-            more_links += f'<button type="button" class="btn btn2" onclick="saveDirectUrlToAlbum(\'{h(ios_u)}\')">保存</button>'
media_web_app_db_v12_easy_mobile.py-4709-        else:
media_web_app_db_v12_easy_mobile.py-4710-            more_links += f'<a class="btn btn2" onclick="clearSelectedHistory()" href="/download?path={h(p)}">下载</a>'
media_web_app_db_v12_easy_mobile.py-4711-    more_links += f'<button type="button" class="btn btn-danger" onclick="deleteTask({task["id"]})">删除这个任务</button>'
media_web_app_db_v12_easy_mobile.py-4712-
media_web_app_db_v12_easy_mobile.py-4713-    date_short = str(task.get("created_at") or "")
media_web_app_db_v12_easy_mobile.py-4714-    if len(date_short) >= 16:
media_web_app_db_v12_easy_mobile.py-4715-        date_short = date_short[5:16]
media_web_app_db_v12_easy_mobile.py-4716-    status_label = '需要重跑' if need_rerun else h(status_val)
media_web_app_db_v12_easy_mobile.py-4717-    status_class = 'status need-rerun' if need_rerun else 'status'
media_web_app_db_v12_easy_mobile.py-4718-    return f"""
media_web_app_db_v12_easy_mobile.py-4719-    <div class="task-card">
media_web_app_db_v12_easy_mobile.py-4720-      <div class="thumb-wrap">{cb}{thumb_html}</div>
media_web_app_db_v12_easy_mobile.py-4721-      <div class="task-main">
media_web_app_db_v12_easy_mobile.py-4722-        {tags_html}
media_web_app_db_v12_easy_mobile.py-4723-        <div class="task-title">{product_html}</div>
media_web_app_db_v12_easy_mobile.py-4724-        <div class="task-meta"><span class="{status_class}">{status_label}</span><span class="task-cat">{h(task.get('category'))}</span><span class="task-date">{h(date_short)}</span></div>
media_web_app_db_v12_easy_mobile.py-4725-        <div class="{action_class}">{action_html}</div>
media_web_app_db_v12_easy_mobile.py-4726-        <details class="more-mini"><summary>更多版本</summary><div class="more-links">{more_links or '<span class="small">暂无输出文件</span>'}</div></details>
media_web_app_db_v12_easy_mobile.py-4727-      </div>
media_web_app_db_v12_easy_mobile.py-4728-    </div>
media_web_app_db_v12_easy_mobile.py-4729-    """
media_web_app_db_v12_easy_mobile.py-4730-
media_web_app_db_v12_easy_mobile.py-4731-
media_web_app_db_v12_easy_mobile.py-4732-def _unique_target_path(path):
media_web_app_db_v12_easy_mobile.py-4733-    if not os.path.exists(path):
media_web_app_db_v12_easy_mobile.py-4734-        return path
media_web_app_db_v12_easy_mobile.py-4735-    root, ext = os.path.splitext(path)
media_web_app_db_v12_easy_mobile.py-4736-    for i in range(1, 1000):
media_web_app_db_v12_easy_mobile.py-4737-        candidate = f"{root}_{i}{ext}"
media_web_app_db_v12_easy_mobile.py-4738-        if not os.path.exists(candidate):
media_web_app_db_v12_easy_mobile.py-4739-            return candidate
media_web_app_db_v12_easy_mobile.py-4740-    return f"{root}_{uuid.uuid4().hex[:6]}{ext}"
media_web_app_db_v12_easy_mobile.py-4741-
media_web_app_db_v12_easy_mobile.py-4742-def _product_for_rename(task, requested_name):
media_web_app_db_v12_easy_mobile.py-4743-    old_display = task_display_product_name(task)
media_web_app_db_v12_easy_mobile.py-4744-    suffix = re.search(r"(\d{2}_\d{2})$", old_display.strip())
media_web_app_db_v12_easy_mobile.py-4745-    new_name = str(requested_name or "").strip()
media_web_app_db_v12_easy_mobile.py-4746-    if suffix and not re.search(r"\d{2}_\d{2}$", new_name):
media_web_app_db_v12_easy_mobile.py-4747-        return f"{new_name}{suffix.group(1)}"
media_web_app_db_v12_easy_mobile.py-4748-    return new_name
media_web_app_db_v12_easy_mobile.py-4749-
media_web_app_db_v12_easy_mobile.py-4750-def _rename_one_file_path(path, old_names, new_name):
media_web_app_db_v12_easy_mobile.py-4751-    actual = physical_path(path)
media_web_app_db_v12_easy_mobile.py-4752-    if not actual or not os.path.isfile(actual):
media_web_app_db_v12_easy_mobile.py-4753-        return path, None
media_web_app_db_v12_easy_mobile.py-4754-    dirname = os.path.dirname(actual)
media_web_app_db_v12_easy_mobile.py-4755-    basename = os.path.basename(actual)
media_web_app_db_v12_easy_mobile.py-4756-    new_token = safe_filename(new_name, "商品")
media_web_app_db_v12_easy_mobile.py-4757-    old_tokens = [safe_filename(x, "") for x in old_names if str(x or "").strip()]
media_web_app_db_v12_easy_mobile.py-4758-    old_tokens = [x for x in old_tokens if x]
media_web_app_db_v12_easy_mobile.py-4759-    new_basename = ""
media_web_app_db_v12_easy_mobile.py-4760-    for token in old_tokens:
media_web_app_db_v12_easy_mobile.py-4761-        if token and token in basename:
media_web_app_db_v12_easy_mobile.py-4762-            new_basename = basename.replace(token, new_token, 1)
media_web_app_db_v12_easy_mobile.py-4763-            break
media_web_app_db_v12_easy_mobile.py-4764-    if not new_basename or new_basename == basename:
media_web_app_db_v12_easy_mobile.py-4765-        return path, None
media_web_app_db_v12_easy_mobile.py-4766-    target = _unique_target_path(os.path.join(dirname, new_basename))
media_web_app_db_v12_easy_mobile.py-4767-    shutil.move(actual, target)
media_web_app_db_v12_easy_mobile.py-4768-    return target, {"old": actual, "new": target}
media_web_app_db_v12_easy_mobile.py-4769-
media_web_app_db_v12_easy_mobile.py:4770:def _update_history_excel_for_rename(task, new_name, path_map):
media_web_app_db_v12_easy_mobile.py-4771-    if not os.path.exists(HISTORY_EXCEL):
media_web_app_db_v12_easy_mobile.py-4772-        return
media_web_app_db_v12_easy_mobile.py-4773-    seq = str(task.get("history_seq") or "").strip()
media_web_app_db_v12_easy_mobile.py-4774-    hist_task_id = str(task.get("history_task_id") or "").strip()
media_web_app_db_v12_easy_mobile.py-4775-    marker = f"DB任务ID:{task.get('id')}"
media_web_app_db_v12_easy_mobile.py:4776:    wb = load_workbook(HISTORY_EXCEL)
media_web_app_db_v12_easy_mobile.py-4777-    try:
media_web_app_db_v12_easy_mobile.py-4778-        ws = wb[HISTORY_SHEET_NAME] if HISTORY_SHEET_NAME in wb.sheetnames else wb.active
media_web_app_db_v12_easy_mobile.py-4779-        hm = get_header_map(ws)
media_web_app_db_v12_easy_mobile.py-4780-        target_row = None
media_web_app_db_v12_easy_mobile.py-4781-        for r in range(2, ws.max_row + 1):
media_web_app_db_v12_easy_mobile.py-4782-            row_seq = str(ws.cell(r, hm.get("seq", 0)).value or "") if hm.get("seq") else ""
media_web_app_db_v12_easy_mobile.py-4783-            row_tid = str(ws.cell(r, hm.get("task_id", 0)).value or "") if hm.get("task_id") else ""
media_web_app_db_v12_easy_mobile.py-4784-            row_note = str(ws.cell(r, hm.get("备注", 0)).value or "") if hm.get("备注") else ""
media_web_app_db_v12_easy_mobile.py-4785-            if (seq and row_seq == seq) or (hist_task_id and row_tid == hist_task_id) or marker in row_note:
media_web_app_db_v12_easy_mobile.py-4786-                target_row = r
media_web_app_db_v12_easy_mobile.py-4787-                break
media_web_app_db_v12_easy_mobile.py-4788-        if not target_row:
media_web_app_db_v12_easy_mobile.py-4789-            return
media_web_app_db_v12_easy_mobile.py-4790-        for col_name in ["商品名", "识别商品名"]:
media_web_app_db_v12_easy_mobile.py-4791-            if col_name in hm:
media_web_app_db_v12_easy_mobile.py-4792-                ws.cell(target_row, hm[col_name], value=new_name)
media_web_app_db_v12_easy_mobile.py-4793-        for col_name, col_index in hm.items():
media_web_app_db_v12_easy_mobile.py-4794-            value = str(ws.cell(target_row, col_index).value or "")
media_web_app_db_v12_easy_mobile.py-4795-            if value in path_map:
media_web_app_db_v12_easy_mobile.py-4796-                ws.cell(target_row, col_index, value=path_map[value])
media_web_app_db_v12_easy_mobile.py-4797-        wb.save(HISTORY_EXCEL)
media_web_app_db_v12_easy_mobile.py-4798-    finally:
media_web_app_db_v12_easy_mobile.py-4799-        wb.close()
media_web_app_db_v12_easy_mobile.py-4800-
media_web_app_db_v12_easy_mobile.py-4801-def rename_completed_task(task_id, requested_name):
media_web_app_db_v12_easy_mobile.py-4802-    init_db()
media_web_app_db_v12_easy_mobile.py-4803-    with db_connect() as conn:
media_web_app_db_v12_easy_mobile.py-4804-        row = conn.execute("SELECT * FROM tasks WHERE id=?", (int(task_id),)).fetchone()
media_web_app_db_v12_easy_mobile.py-4805-    if not row:
media_web_app_db_v12_easy_mobile.py-4806-        return {"ok": False, "error": "任务不存在"}
media_web_app_db_v12_easy_mobile.py-4807-    task = dict(row)
media_web_app_db_v12_easy_mobile.py-4808-    if str(task.get("status") or "") != "已完成":
media_web_app_db_v12_easy_mobile.py-4809-        return {"ok": False, "error": "只支持修改已完成任务"}
media_web_app_db_v12_easy_mobile.py-4810-    new_name = _product_for_rename(task, requested_name)
media_web_app_db_v12_easy_mobile.py-4811-    if not new_name:
media_web_app_db_v12_easy_mobile.py-4812-        return {"ok": False, "error": "商品名不能为空"}
media_web_app_db_v12_easy_mobile.py-4813-    old_names = [
media_web_app_db_v12_easy_mobile.py-4814-        task_display_product_name(task),
media_web_app_db_v12_easy_mobile.py-4815-        task.get("product_name_detected") or "",
media_web_app_db_v12_easy_mobile.py-4816-        task.get("product_name_input") or "",
media_web_app_db_v12_easy_mobile.py-4817-    ]
media_web_app_db_v12_easy_mobile.py-4818-    path_map = {}
media_web_app_db_v12_easy_mobile.py-4819-    renamed = []
media_web_app_db_v12_easy_mobile.py-4820-    errors = []
media_web_app_db_v12_easy_mobile.py-4821-    new_output = {}
media_web_app_db_v12_easy_mobile.py-4822-    try:
media_web_app_db_v12_easy_mobile.py-4823-        new_source = task.get("source") or ""
media_web_app_db_v12_easy_mobile.py-4824-        for field, value in _task_file_candidates(task):
media_web_app_db_v12_easy_mobile.py-4825-            try:
media_web_app_db_v12_easy_mobile.py-4826-                if str(value) in path_map:
media_web_app_db_v12_easy_mobile.py-4827-                    new_path, info = path_map[str(value)], None
media_web_app_db_v12_easy_mobile.py-4828-                else:
media_web_app_db_v12_easy_mobile.py-4829-                    new_path, info = _rename_one_file_path(value, old_names, new_name)
media_web_app_db_v12_easy_mobile.py-4830-                if info:
media_web_app_db_v12_easy_mobile.py-4831-                    renamed.append(info)
media_web_app_db_v12_easy_mobile.py-4832-                    path_map[str(value)] = new_path
media_web_app_db_v12_easy_mobile.py-4833-                if field == "source":
media_web_app_db_v12_easy_mobile.py-4834-                    new_source = new_path
media_web_app_db_v12_easy_mobile.py-4835-                elif field.startswith("output_json:"):
media_web_app_db_v12_easy_mobile.py-4836-                    key = field.split(":", 1)[1]
media_web_app_db_v12_easy_mobile.py-4837-                    new_output[key] = new_path
media_web_app_db_v12_easy_mobile.py-4838-                elif field == "thumbnail_path":
media_web_app_db_v12_easy_mobile.py-4839-                    path_map[str(value)] = new_path
media_web_app_db_v12_easy_mobile.py-4840-            except Exception as exc:
media_web_app_db_v12_easy_mobile.py-4841-                errors.append(f"{field}: {exc}")
media_web_app_db_v12_easy_mobile.py-4842-        current_outputs = get_output_paths_for_task(task)
media_web_app_db_v12_easy_mobile.py-4843-        for key, value in current_outputs.items():
media_web_app_db_v12_easy_mobile.py-4844-            new_output.setdefault(key, path_map.get(str(value), value))
media_web_app_db_v12_easy_mobile.py-4845-        new_thumb = path_map.get(str(task.get("thumbnail_path") or ""), task.get("thumbnail_path") or "")
media_web_app_db_v12_easy_mobile.py-4846-        update_task(
media_web_app_db_v12_easy_mobile.py-4847-            task["id"],
media_web_app_db_v12_easy_mobile.py-4848-            product_name_input=new_name,
media_web_app_db_v12_easy_mobile.py-4849-            product_name_detected=new_name,
media_web_app_db_v12_easy_mobile.py-4850-            source=new_source,
media_web_app_db_v12_easy_mobile.py-4851-            output_json=json.dumps(new_output, ensure_ascii=False),
media_web_app_db_v12_easy_mobile.py-4852-            thumbnail_path=new_thumb,
media_web_app_db_v12_easy_mobile.py-4853-        )
media_web_app_db_v12_easy_mobile.py:4854:        _update_history_excel_for_rename(task, new_name, path_map)
media_web_app_db_v12_easy_mobile.py-4855-    except Exception as exc:
media_web_app_db_v12_easy_mobile.py-4856-        errors.append(str(exc))
media_web_app_db_v12_easy_mobile.py-4857-    return {"ok": not errors, "task_id": int(task_id), "product_name": new_name, "renamed": renamed, "errors": errors}
media_web_app_db_v12_easy_mobile.py-4858-
media_web_app_db_v12_easy_mobile.py-4859-# =========================
media_web_app_db_v12_easy_mobile.py-4860-# Routes
media_web_app_db_v12_easy_mobile.py-4861-# =========================
media_web_app_db_v12_easy_mobile.py-4862-
media_web_app_db_v12_easy_mobile.py-4863-# ============================================================
media_web_app_db_v12_easy_mobile.py-4864-# iPhone 批量保存：生成 URL 清单 txt，快捷指令读取后逐个保存
media_web_app_db_v12_easy_mobile.py-4865-# ============================================================
media_web_app_db_v12_easy_mobile.py-4866-SHORTCUT_LIST_DIR = os.path.join(WEB_DATA_DIR, "shortcut_lists")
media_web_app_db_v12_easy_mobile.py-4867-os.makedirs(SHORTCUT_LIST_DIR, exist_ok=True)
media_web_app_db_v12_easy_mobile.py-4868-
media_web_app_db_v12_easy_mobile.py-4869-def _shortcut_clean_urls(urls):
media_web_app_db_v12_easy_mobile.py-4870-    out = []
media_web_app_db_v12_easy_mobile.py-4871-    seen = set()
media_web_app_db_v12_easy_mobile.py-4872-    for u in urls or []:
media_web_app_db_v12_easy_mobile.py-4873-        u = str(u or "").strip()
media_web_app_db_v12_easy_mobile.py-4874-        if not u:
media_web_app_db_v12_easy_mobile.py-4875-            continue
media_web_app_db_v12_easy_mobile.py-4876-        if "/ios_save" not in u and "/download" not in u and "/inline" not in u:
media_web_app_db_v12_easy_mobile.py-4877-            continue
media_web_app_db_v12_easy_mobile.py-4878-        if u not in seen:
media_web_app_db_v12_easy_mobile.py-4879-            seen.add(u)
media_web_app_db_v12_easy_mobile.py-4880-            out.append(u)
media_web_app_db_v12_easy_mobile.py-4881-    return out
media_web_app_db_v12_easy_mobile.py-4882-
media_web_app_db_v12_easy_mobile.py-4883-@app.post("/shortcut_save_list")
media_web_app_db_v12_easy_mobile.py-4884-def shortcut_save_list(payload: dict):
media_web_app_db_v12_easy_mobile.py-4885-    urls = _shortcut_clean_urls(payload.get("urls", []))
media_web_app_db_v12_easy_mobile.py-4886-    if not urls:
media_web_app_db_v12_easy_mobile.py-4887-        return JSONResponse({"ok": False, "error": "没有可保存的文件URL"}, status_code=400)
media_web_app_db_v12_easy_mobile.py-4888-    token = uuid.uuid4().hex
media_web_app_db_v12_easy_mobile.py-4889-    txt_path = os.path.join(SHORTCUT_LIST_DIR, token + ".txt")
media_web_app_db_v12_easy_mobile.py-4890-    with open(txt_path, "w", encoding="utf-8", newline="\n") as f:
media_web_app_db_v12_easy_mobile.py-4891-        f.write("\n".join(urls))
media_web_app_db_v12_easy_mobile.py-4892-    return {"ok": True, "count": len(urls), "list_url": f"/shortcut_list/{token}.txt"}
media_web_app_db_v12_easy_mobile.py-4893-
media_web_app_db_v12_easy_mobile.py-4894-@app.get("/shortcut_list/{token}.txt", response_class=PlainTextResponse)
media_web_app_db_v12_easy_mobile.py-4895-def shortcut_list_file(token: str):
media_web_app_db_v12_easy_mobile.py-4896-    token = re.sub(r"[^a-fA-F0-9]", "", str(token or ""))
media_web_app_db_v12_easy_mobile.py-4897-    if not token:
media_web_app_db_v12_easy_mobile.py-4898-        raise HTTPException(status_code=404, detail="清单不存在")
media_web_app_db_v12_easy_mobile.py-4899-    txt_path = os.path.join(SHORTCUT_LIST_DIR, token + ".txt")
media_web_app_db_v12_easy_mobile.py-4900-    if not os.path.exists(txt_path):
media_web_app_db_v12_easy_mobile.py-4901-        raise HTTPException(status_code=404, detail="清单不存在")
media_web_app_db_v12_easy_mobile.py-4902-    with open(txt_path, "r", encoding="utf-8") as f:
media_web_app_db_v12_easy_mobile.py-4903-        content = f.read()
media_web_app_db_v12_easy_mobile.py-4904-    return PlainTextResponse(content, media_type="text/plain; charset=utf-8")
media_web_app_db_v12_easy_mobile.py-4905-
media_web_app_db_v12_easy_mobile.py-4906-
media_web_app_db_v12_easy_mobile.py-4907-def _write_shortcut_url_list(urls):
media_web_app_db_v12_easy_mobile.py-4908-    """写入快捷指令清单，返回 /shortcut_list/xxx.txt。"""
media_web_app_db_v12_easy_mobile.py-4909-    urls = _shortcut_clean_urls(urls)
media_web_app_db_v12_easy_mobile.py-4910-    if not urls:
media_web_app_db_v12_easy_mobile.py-4911-        return ""
media_web_app_db_v12_easy_mobile.py-4912-    token = uuid.uuid4().hex
media_web_app_db_v12_easy_mobile.py-4913-    txt_path = os.path.join(SHORTCUT_LIST_DIR, token + ".txt")
media_web_app_db_v12_easy_mobile.py-4914-    with open(txt_path, "w", encoding="utf-8", newline="\n") as f:
media_web_app_db_v12_easy_mobile.py-4915-        f.write("\n".join(urls))
media_web_app_db_v12_easy_mobile.py-4916-    return f"/shortcut_list/{token}.txt"
media_web_app_db_v12_easy_mobile.py-4917-
media_web_app_db_v12_easy_mobile.py-4918-def _shortcut_redirect_response(request: Request, urls):
media_web_app_db_v12_easy_mobile.py-4919-    """创建清单并跳转到 iPhone 快捷指令。
media_web_app_db_v12_easy_mobile.py-4920-    旧快捷指令需要收到：一个 txt 清单 URL。
media_web_app_db_v12_easy_mobile.py-4921-    """
media_web_app_db_v12_easy_mobile.py-4922-    list_url = _write_shortcut_url_list(urls)
media_web_app_db_v12_easy_mobile.py-4923-    if not list_url:
media_web_app_db_v12_easy_mobile.py-4924-        return HTMLResponse(
media_web_app_db_v12_easy_mobile.py-4925-            html_layout('<div class="card"><h2>没有找到可保存的文件</h2><p class="small">请确认任务已完成，并选择了正确版本。</p><a class="btn btn2" href="javascript:history.back()">返回</a></div>', "history"),
media_web_app_db_v12_easy_mobile.py-4926-            status_code=404
media_web_app_db_v12_easy_mobile.py-4927-        )
media_web_app_db_v12_easy_mobile.py-4928-    full_list_url = str(request.url_for("shortcut_list_file", token=os.path.basename(list_url).replace(".txt", "")))
media_web_app_db_v12_easy_mobile.py-4929-    shortcut_url = (
media_web_app_db_v12_easy_mobile.py-4930-        "shortcuts://run-shortcut?"
media_web_app_db_v12_easy_mobile.py-4931-        "name=" + quote("保存素材到相册", safe="") +
media_web_app_db_v12_easy_mobile.py-4932-        "&input=text&text=" + quote(full_list_url, safe="")
media_web_app_db_v12_easy_mobile.py-4933-    )
media_web_app_db_v12_easy_mobile.py-4934-    return RedirectResponse(shortcut_url, status_code=303)
--
media_web_app_db_v12_easy_mobile.py-5736-    message = f"已清理 {removed} 条7天前记录"
media_web_app_db_v12_easy_mobile.py-5737-    if failed:
media_web_app_db_v12_easy_mobile.py-5738-        message += f"，失败 {len(failed)} 条"
media_web_app_db_v12_easy_mobile.py-5739-    return RedirectResponse("/trash?message=" + quote(message), status_code=303)
media_web_app_db_v12_easy_mobile.py-5740-
media_web_app_db_v12_easy_mobile.py-5741-@app.post("/submit_links")
media_web_app_db_v12_easy_mobile.py-5742-def submit_links(category: str = Form(""), links: str = Form(""), product_name: str = Form(""), crf: str = Form(""), preset: str = Form(""), tags: List[str] = Form(default=[])):
media_web_app_db_v12_easy_mobile.py-5743-    category = str(category or "").strip()
media_web_app_db_v12_easy_mobile.py-5744-    if not category or category == "自动识别":
media_web_app_db_v12_easy_mobile.py-5745-        return RedirectResponse("/easy/image?error=" + quote("请选择任务类型"), status_code=303)
media_web_app_db_v12_easy_mobile.py-5746-    if not str(links or "").strip():
media_web_app_db_v12_easy_mobile.py-5747-        target = "/easy/video" if category == "线上视频" else "/easy/camp" if category == "露营视频" else "/easy/image"
media_web_app_db_v12_easy_mobile.py-5748-        return RedirectResponse(target + "?error=" + quote("请粘贴链接"), status_code=303)
media_web_app_db_v12_easy_mobile.py-5749-
media_web_app_db_v12_easy_mobile.py-5750-    items = split_share_blocks(links)
media_web_app_db_v12_easy_mobile.py-5751-    # 兼容旧用法：一行一个纯链接。
media_web_app_db_v12_easy_mobile.py-5752-    if not items:
media_web_app_db_v12_easy_mobile.py-5753-        raw_links = [x.strip() for x in str(links or "").splitlines() if x.strip() and is_url(x.strip())]
media_web_app_db_v12_easy_mobile.py-5754-        items = [{"url": x, "title": ""} for x in raw_links]
media_web_app_db_v12_easy_mobile.py-5755-    if not items:
media_web_app_db_v12_easy_mobile.py-5756-        return RedirectResponse("/easy/image?error=" + quote("没有识别到有效URL，请确认内容里包含 http 或 https 链接"), status_code=303)
media_web_app_db_v12_easy_mobile.py-5757-
media_web_app_db_v12_easy_mobile.py-5758-    for item in items:
media_web_app_db_v12_easy_mobile.py-5759-        original_url = str(item.get("url") or "").strip()
media_web_app_db_v12_easy_mobile.py-5760-        item["source_url"] = item.get("source_url") or original_url
media_web_app_db_v12_easy_mobile.py-5761-        item["url"] = clean_shared_url(original_url)
media_web_app_db_v12_easy_mobile.py-5762-    items = expand_instagram_image_items(items, category)
media_web_app_db_v12_easy_mobile.py-5763-    items = expand_online_page_image_items(items, category)
media_web_app_db_v12_easy_mobile.py-5764-
media_web_app_db_v12_easy_mobile.py-5765-    batch_id = uuid.uuid4().hex[:10]
media_web_app_db_v12_easy_mobile.py-5766-    for item in items:
media_web_app_db_v12_easy_mobile.py-5767-        link = item["url"]
media_web_app_db_v12_easy_mobile.py-5768-        title = product_name or item.get("title") or ""
media_web_app_db_v12_easy_mobile.py-5769-        if category in ["线上图片"]:
media_web_app_db_v12_easy_mobile.py-5770-            kind = item.get("media_kind") or "图片"
media_web_app_db_v12_easy_mobile.py-5771-        elif category in ["线上视频", "露营视频"]:
media_web_app_db_v12_easy_mobile.py-5772-            kind = item.get("media_kind") or "视频"
media_web_app_db_v12_easy_mobile.py-5773-        else:
media_web_app_db_v12_easy_mobile.py-5774-            kind = guess_kind_from_url_or_file(link)
media_web_app_db_v12_easy_mobile.py-5775-        task_category = "线上视频" if category == "线上图片" and kind == "视频" else ("露营图片" if category == "露营视频" and kind == "图片" else category)
media_web_app_db_v12_easy_mobile.py-5776-        create_task(task_category, kind, "url", link, product_name=title, crf=crf, preset=preset, note="网页分享文案/链接", batch_id=batch_id, source_url=item.get("source_url") or link, tags=tags)
media_web_app_db_v12_easy_mobile.py-5777-    worker_loop()
media_web_app_db_v12_easy_mobile.py-5778-    return RedirectResponse("/", status_code=303)
media_web_app_db_v12_easy_mobile.py-5779-
media_web_app_db_v12_easy_mobile.py-5780-@app.post("/upload")
media_web_app_db_v12_easy_mobile.py-5781-def upload_files(category: str = Form(""), product_name: str = Form(""), tags: List[str] = Form(default=[]), files: List[UploadFile] = File(default=[])):
media_web_app_db_v12_easy_mobile.py-5782-    category = str(category or "").strip()
media_web_app_db_v12_easy_mobile.py-5783-    if category not in ["自拍图", "自拍视频"]:
media_web_app_db_v12_easy_mobile.py-5784-        return RedirectResponse("/easy/upload?error=" + quote("请选择任务类型"), status_code=303)
media_web_app_db_v12_easy_mobile.py-5785-    if not files:
media_web_app_db_v12_easy_mobile.py-5786-        return RedirectResponse("/easy/upload?error=" + quote("请选择文件"), status_code=303)
media_web_app_db_v12_easy_mobile.py-5787-    for upload in files:
media_web_app_db_v12_easy_mobile.py-5788-        ext = os.path.splitext(safe_filename(upload.filename or ""))[1].lower()
media_web_app_db_v12_easy_mobile.py-5789-        if ext not in IMAGE_EXTS | VIDEO_EXTS:
media_web_app_db_v12_easy_mobile.py-5790-            return RedirectResponse("/easy/upload?error=" + quote(f"不支持的文件类型：{ext}"), status_code=303)
media_web_app_db_v12_easy_mobile.py-5791-        if category == "自拍图" and ext not in IMAGE_EXTS:
media_web_app_db_v12_easy_mobile.py-5792-            return RedirectResponse("/easy/upload?error=" + quote("自拍图只允许选择照片"), status_code=303)
media_web_app_db_v12_easy_mobile.py-5793-        if category == "自拍视频" and ext not in VIDEO_EXTS:
media_web_app_db_v12_easy_mobile.py-5794-            return RedirectResponse("/easy/upload?error=" + quote("自拍视频只允许选择视频"), status_code=303)
media_web_app_db_v12_easy_mobile.py-5795-    batch_id = uuid.uuid4().hex[:10]
media_web_app_db_v12_easy_mobile.py-5796-    batch_names = build_batch_image_names(files, product_name)
media_web_app_db_v12_easy_mobile.py-5797-    for index, f in enumerate(files):
media_web_app_db_v12_easy_mobile.py-5798-        numbered_name = batch_names[index]
media_web_app_db_v12_easy_mobile.py-5799-        path, media_kind = save_upload(f, numbered_name=numbered_name if len(files) > 1 else "")
media_web_app_db_v12_easy_mobile.py-5800-        # 用户选择优先，避免自动识别误判。
media_web_app_db_v12_easy_mobile.py-5801-        if category == "自拍图":
media_web_app_db_v12_easy_mobile.py-5802-            media_kind = "图片"
media_web_app_db_v12_easy_mobile.py-5803-        elif category == "自拍视频":
media_web_app_db_v12_easy_mobile.py-5804-            media_kind = "视频"
media_web_app_db_v12_easy_mobile.py-5805-        create_task(category, media_kind, "file", path, product_name=numbered_name, note="网页批量上传", batch_id=batch_id, tags=tags)
media_web_app_db_v12_easy_mobile.py-5806-    worker_loop()
media_web_app_db_v12_easy_mobile.py-5807-    return RedirectResponse("/", status_code=303)
media_web_app_db_v12_easy_mobile.py-5808-
media_web_app_db_v12_easy_mobile.py-5809-@app.get("/run")
media_web_app_db_v12_easy_mobile.py-5810-def run_queue():
media_web_app_db_v12_easy_mobile.py-5811-    worker_loop()
media_web_app_db_v12_easy_mobile.py-5812-    return RedirectResponse("/queue", status_code=303)
media_web_app_db_v12_easy_mobile.py-5813-
media_web_app_db_v12_easy_mobile.py-5814-@app.get("/import_history")
media_web_app_db_v12_easy_mobile.py-5815-def import_history():
media_web_app_db_v12_easy_mobile.py:5816:    added, skipped = import_history_excel()
media_web_app_db_v12_easy_mobile.py-5817-    global _last_run
media_web_app_db_v12_easy_mobile.py-5818-    _last_run = {"status": "导入完成", "time": now_str(), "message": f"历史Excel导入完成：新增 {added} 条，跳过 {skipped} 条。"}
media_web_app_db_v12_easy_mobile.py-5819-    return RedirectResponse("/history", status_code=303)
media_web_app_db_v12_easy_mobile.py-5820-
media_web_app_db_v12_easy_mobile.py-5821-
media_web_app_db_v12_easy_mobile.py-5822-def audio_text_parallel(task):
media_web_app_db_v12_easy_mobile.py-5823-    original = str(task.get("audio_text_original") or "").strip()
media_web_app_db_v12_easy_mobile.py-5824-    zh = str(task.get("audio_text_zh") or "").strip()
media_web_app_db_v12_easy_mobile.py-5825-    if not original and not zh:
media_web_app_db_v12_easy_mobile.py-5826-        return ""
media_web_app_db_v12_easy_mobile.py-5827-    return f"【原文】\n{original}\n\n【简体中文】\n{zh}".strip()
media_web_app_db_v12_easy_mobile.py-5828-
media_web_app_db_v12_easy_mobile.py-5829-
media_web_app_db_v12_easy_mobile.py-5830-@app.get("/audio_text/{task_id}", response_class=HTMLResponse)
media_web_app_db_v12_easy_mobile.py-5831-def audio_text_detail(task_id: int, message: str = ""):
media_web_app_db_v12_easy_mobile.py-5832-    task = get_task_by_id(task_id)
media_web_app_db_v12_easy_mobile.py-5833-    if not task:
media_web_app_db_v12_easy_mobile.py-5834-        raise HTTPException(status_code=404, detail="任务不存在")
media_web_app_db_v12_easy_mobile.py-5835-    original = str(task.get("audio_text_original") or "").strip()
media_web_app_db_v12_easy_mobile.py-5836-    zh = str(task.get("audio_text_zh") or "").strip()
media_web_app_db_v12_easy_mobile.py-5837-    status = str(task.get("audio_text_status") or "未生成").strip()
media_web_app_db_v12_easy_mobile.py-5838-    lang = str(task.get("audio_text_lang") or "").strip()
media_web_app_db_v12_easy_mobile.py-5839-    err = str(task.get("audio_text_error") or "").strip()
media_web_app_db_v12_easy_mobile.py-5840-    updated = str(task.get("audio_text_updated_at") or "").strip()
media_web_app_db_v12_easy_mobile.py-5841-    title = task_display_product_name(task)
media_web_app_db_v12_easy_mobile.py-5842-    notice = f'<p class="ok">{h(message)}</p>' if message else ""
media_web_app_db_v12_easy_mobile.py-5843-    err_html = f'<p class="warn">{h(err)}</p>' if err and status in {"error", "music_only", "no_speech"} else ""
media_web_app_db_v12_easy_mobile.py-5844-    retranslate_disabled = "disabled" if not original else ""
media_web_app_db_v12_easy_mobile.py-5845-    body = f"""
media_web_app_db_v12_easy_mobile.py-5846-<div class="card">
media_web_app_db_v12_easy_mobile.py-5847-  <h2>{h(title)}｜音频文字</h2>
media_web_app_db_v12_easy_mobile.py-5848-  {notice}
media_web_app_db_v12_easy_mobile.py-5849-  <p class="small">状态：{h(status)}｜语言：{h(lang or "未知")}｜更新时间：{h(updated or "-")}</p>
media_web_app_db_v12_easy_mobile.py-5850-  {err_html}
media_web_app_db_v12_easy_mobile.py-5851-  <div class="audio-text-grid">
media_web_app_db_v12_easy_mobile.py-5852-    <section>
media_web_app_db_v12_easy_mobile.py-5853-      <h3>原文</h3>
media_web_app_db_v12_easy_mobile.py-5854-      <pre class="copy-box audio-copy-box">{h(original or "暂无原文")}</pre>
media_web_app_db_v12_easy_mobile.py-5855-      <button type="button" class="btn2" data-copy-text="{h(original)}" onclick="copyTextFromButton(this)">复制原文</button>
media_web_app_db_v12_easy_mobile.py-5856-      <a class="btn btn3" href="/audio_text/{task_id}/download?kind=original">下载原文TXT</a>
media_web_app_db_v12_easy_mobile.py-5857-    </section>
media_web_app_db_v12_easy_mobile.py-5858-    <section>
media_web_app_db_v12_easy_mobile.py-5859-      <h3>简体中文</h3>
media_web_app_db_v12_easy_mobile.py-5860-      <pre class="copy-box audio-copy-box">{h(zh or "暂无中文翻译")}</pre>
media_web_app_db_v12_easy_mobile.py-5861-      <button type="button" class="btn2" data-copy-text="{h(zh)}" onclick="copyTextFromButton(this)">复制中文</button>
media_web_app_db_v12_easy_mobile.py-5862-      <a class="btn btn3" href="/audio_text/{task_id}/download?kind=zh">下载中文TXT</a>
media_web_app_db_v12_easy_mobile.py-5863-    </section>
media_web_app_db_v12_easy_mobile.py-5864-  </div>
media_web_app_db_v12_easy_mobile.py-5865-  <div class="card-actions">
media_web_app_db_v12_easy_mobile.py-5866-    <a class="btn btn3" href="/audio_text/{task_id}/download?kind=parallel">下载对照TXT</a>
media_web_app_db_v12_easy_mobile.py-5867-    <form method="post" action="/audio_text/{task_id}/retranslate" style="display:inline">
media_web_app_db_v12_easy_mobile.py-5868-      <button type="submit" class="btn4" {retranslate_disabled}>重新AI翻译</button>
media_web_app_db_v12_easy_mobile.py-5869-    </form>
media_web_app_db_v12_easy_mobile.py-5870-    <a class="btn btn2" href="/history">返回历史</a>
media_web_app_db_v12_easy_mobile.py-5871-  </div>
media_web_app_db_v12_easy_mobile.py-5872-</div>
media_web_app_db_v12_easy_mobile.py-5873-"""
media_web_app_db_v12_easy_mobile.py-5874-    return HTMLResponse(html_layout(body, "history"))
media_web_app_db_v12_easy_mobile.py-5875-
media_web_app_db_v12_easy_mobile.py-5876-
media_web_app_db_v12_easy_mobile.py-5877-@app.get("/audio_text/{task_id}/download")
media_web_app_db_v12_easy_mobile.py-5878-def audio_text_download(task_id: int, kind: str = "parallel"):
media_web_app_db_v12_easy_mobile.py-5879-    task = get_task_by_id(task_id)
media_web_app_db_v12_easy_mobile.py-5880-    if not task:
media_web_app_db_v12_easy_mobile.py-5881-        raise HTTPException(status_code=404, detail="任务不存在")
media_web_app_db_v12_easy_mobile.py-5882-    if kind == "original":
media_web_app_db_v12_easy_mobile.py-5883-        content = str(task.get("audio_text_original") or "")
media_web_app_db_v12_easy_mobile.py-5884-        suffix = "original"
media_web_app_db_v12_easy_mobile.py-5885-    elif kind == "zh":
media_web_app_db_v12_easy_mobile.py-5886-        content = str(task.get("audio_text_zh") or "")
media_web_app_db_v12_easy_mobile.py-5887-        suffix = "zh"
media_web_app_db_v12_easy_mobile.py-5888-    else:
media_web_app_db_v12_easy_mobile.py-5889-        content = audio_text_parallel(task)
media_web_app_db_v12_easy_mobile.py-5890-        suffix = "parallel"
media_web_app_db_v12_easy_mobile.py-5891-    filename = safe_filename(f"task_{task_id}_audio_text_{suffix}", "audio_text") + ".txt"
media_web_app_db_v12_easy_mobile.py-5892-    return Response(
media_web_app_db_v12_easy_mobile.py-5893-        content,
media_web_app_db_v12_easy_mobile.py-5894-        media_type="text/plain; charset=utf-8",
media_web_app_db_v12_easy_mobile.py-5895-        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"},
media_web_app_db_v12_easy_mobile.py-5896-    )
