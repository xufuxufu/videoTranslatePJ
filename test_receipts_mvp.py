# -*- coding: utf-8 -*-
import io
import gc
import json
import os
import shutil
import tempfile
import time
import unittest
import warnings
import zipfile
from urllib.parse import unquote
from unittest.mock import patch

from fastapi import UploadFile
from fastapi.testclient import TestClient
from PIL import Image, ImageDraw, ImageFont

import media_web_app_db_v12_easy_mobile as web
import media_auto_processor_v7_history_split_cn as processor

warnings.simplefilter("ignore", ResourceWarning)


class ReceiptMvpTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="receipt_mvp_test_")
        self.old_processor_paths = {
            "EXCEL_PATH": processor.EXCEL_PATH,
            "HISTORY_EXCEL_PATH": processor.HISTORY_EXCEL_PATH,
            "BACKUP_DIR": processor.BACKUP_DIR,
        }
        processor.EXCEL_PATH = os.path.join(self.tmp, "task.xlsx")
        processor.HISTORY_EXCEL_PATH = os.path.join(self.tmp, "history.xlsx")
        processor.BACKUP_DIR = os.path.join(self.tmp, "backup")
        self.old_web_paths = {
            "TASK_EXCEL": web.TASK_EXCEL,
            "HISTORY_EXCEL": web.HISTORY_EXCEL,
            "SYNC_OUTPUT_DIR": web.SYNC_OUTPUT_DIR,
            "WEB_DATA_DIR": web.WEB_DATA_DIR,
            "ZIP_DIR": web.ZIP_DIR,
            "SHORTCUT_LIST_DIR": web.SHORTCUT_LIST_DIR,
        }
        web.TASK_EXCEL = processor.EXCEL_PATH
        web.HISTORY_EXCEL = processor.HISTORY_EXCEL_PATH
        web.SYNC_OUTPUT_DIR = self.tmp
        web.WEB_DATA_DIR = os.path.join(self.tmp, "web_data")
        web.ZIP_DIR = os.path.join(web.WEB_DATA_DIR, "zip")
        web.SHORTCUT_LIST_DIR = os.path.join(web.WEB_DATA_DIR, "shortcut_lists")
        web.DB_PATH = os.path.join(self.tmp, "tasks.db")
        web.RECEIPT_DIR = os.path.join(self.tmp, "receipts")
        web.UPLOAD_IMAGE_DIR = os.path.join(self.tmp, "upload_images")
        web.UPLOAD_VIDEO_DIR = os.path.join(self.tmp, "upload_videos")
        web._worker_running = False
        web._image_worker_running = 0
        web._video_worker_running = 0
        web._background_worker_running = 0
        web.image_queue.clear()
        web.video_queue.clear()
        os.makedirs(web.RECEIPT_DIR, exist_ok=True)
        os.makedirs(web.ZIP_DIR, exist_ok=True)
        os.makedirs(web.SHORTCUT_LIST_DIR, exist_ok=True)
        web.init_db()

    def tearDown(self):
        for key, value in getattr(self, "old_processor_paths", {}).items():
            setattr(processor, key, value)
        for key, value in getattr(self, "old_web_paths", {}).items():
            setattr(web, key, value)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", ResourceWarning)
            gc.collect()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_schema_and_receipt_parser(self):
        with web.db_connect() as conn:
            task_cols = {x["name"] for x in conn.execute("PRAGMA table_info(tasks)")}
            indexes = {x["name"] for x in conn.execute("SELECT name FROM sqlite_master WHERE type='index'")}
            tables = {x["name"] for x in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        self.assertIn("source_url", task_cols)
        self.assertIn("tags", task_cols)
        self.assertIn("sale_status", task_cols)
        self.assertIn("release_date", task_cols)
        self.assertIn("history_group_date", task_cols)
        self.assertIn("copy_text", task_cols)
        self.assertIn("audio_text_original", task_cols)
        self.assertIn("audio_text_zh", task_cols)
        self.assertIn("audio_text_status", task_cols)
        self.assertIn("audio_text_is_music_only", task_cols)
        self.assertIn("audio_asr_backend", task_cols)
        self.assertIn("original_resolution", task_cols)
        self.assertIn("final_resolution", task_cols)
        self.assertIn("quality_status", task_cols)
        self.assertIn("quality_note", task_cols)
        self.assertIn("media_type", task_cols)
        self.assertIn("idx_tasks_task_state", indexes)
        self.assertIn("idx_tasks_media_type", indexes)
        self.assertIn("idx_tasks_batch_id", indexes)
        self.assertIn("notifications", tables)
        with web.db_connect() as conn:
            receipt_cols = {x["name"] for x in conn.execute("PRAGMA table_info(receipts)")}
        self.assertIn("preprocessed_image_path", receipt_cols)
        self.assertIn("receipts", tables)
        self.assertIn("receipt_items", tables)

        text = """Test Store
2026/06/19 14:20
担当: Yamada
レシート No: A123
Apple 2 x 120 240
小計 240
消費税 24
合計 264
現金 300
お釣 36"""
        meta, items = web.parse_receipt_ocr(text)
        self.assertEqual(meta["purchased_at"], "2026-06-19 14:20")
        self.assertEqual(meta["receipt_number"], "A123")
        self.assertEqual(meta["change_amount"], 36)
        self.assertEqual(items[0]["product_name_ja"], "Apple")

    def test_japanese_receipt_rules(self):
        kiddy = """KIDDY LAND
2026年6月19日 19:42:59
POS No.000261
4901234567890
モンチッチ
単720×9個 ¥6,480
値引 65
合計 \\6,415
商品券釣無 ¥500
クレカ/電子決済 ¥5,915"""
        meta, items = web.parse_receipt_ocr(kiddy)
        self.assertEqual(meta["store_name"].upper().replace(" ", ""), "KIDDYLAND")
        self.assertEqual(meta["purchased_at"], "2026-06-19 19:42:59")
        self.assertEqual(meta["receipt_number"], "000261")
        self.assertEqual(meta["total_amount"], 6415)
        self.assertEqual(meta["subtotal_amount"], 6415)
        self.assertEqual(meta["paid_amount"], 5915)
        self.assertEqual(meta["discount_amount"], 500)
        self.assertIn(meta["payment_method"], ["電子決済", "クレカ"])
        self.assertEqual(items[0]["barcode"], "4901234567890")
        self.assertEqual(items[0]["product_name_ja"], "モンチッチ")
        self.assertEqual(items[0]["quantity"], 9)

        hands = """HANDS
2026/06/19 19:26
No:0002
4901111111111
文具セット
1 x ¥2,000 ¥2,000 10%
4902222222222
収纳ケース
1 x ￥3,940 ￥3,940 10%
合計 ￥5,940
その他PARCO券計 ￥500
お支払い計 ￥5,440
獲得ポイント 59
利用可能ポイント 100
今回ポイント対象額 5,940
楽天ポイント"""
        meta, items = web.parse_receipt_ocr(hands)
        self.assertEqual(meta["store_name"].upper(), "HANDS")
        self.assertEqual(meta["purchased_at"], "2026-06-19 19:26")
        self.assertEqual(meta["total_amount"], 5940)
        self.assertEqual(meta["subtotal_amount"], 5940)
        self.assertEqual(meta["paid_amount"], 5440)
        self.assertEqual(meta["discount_amount"], 500)
        self.assertGreaterEqual(len([x for x in items if x["barcode"]]), 2)
        self.assertIn("ポイント", hands)

        noisy_meta, _ = web.parse_receipt_ocr("HANDS\n合言十 5,940\nその他PARCO券計 ¥500\nお支払い計 ¥5,440")
        self.assertEqual(noisy_meta["total_amount"], 5940)
        self.assertEqual(noisy_meta["paid_amount"], 5440)

    def test_receipt_preprocess_debug_image(self):
        source = os.path.join(self.tmp, "desk_receipt.jpg")
        output = os.path.join(self.tmp, "desk_receipt_preprocessed.png")
        canvas = Image.new("RGB", (1400, 1900), (92, 65, 45))
        receipt = Image.new("RGB", (720, 1500), "white")
        draw = ImageDraw.Draw(receipt)
        font_path = r"C:\Windows\Fonts\arial.ttf"
        font = ImageFont.truetype(font_path, 42) if os.path.exists(font_path) else ImageFont.load_default()
        for index, line in enumerate(["KIDDY LAND", "2026/06/19 19:42", "4901234567890", "ITEM 9 x 720 6480", "TOTAL 6415"]):
            draw.text((45, 80 + index * 180), line, fill="black", font=font)
        receipt = receipt.rotate(4, expand=True, fillcolor="white")
        canvas.paste(receipt, (280, 150))
        canvas.save(source, quality=92)
        result = web.receipt_preprocess_image(source, output)
        self.assertEqual(result, output)
        self.assertTrue(os.path.isfile(output))
        with Image.open(output) as processed:
            self.assertEqual(processed.mode, "L")
            self.assertGreater(processed.width, 1000)

    def test_source_link_and_receipt_pages(self):
        online_id = web.create_task("线上图片", "图片", "url", "https://cdn.example/a.jpg", source_url="https://example/item")
        selfie_id = web.create_task("自拍图", "图片", "file", os.path.join(self.tmp, "selfie.jpg"), source_url="https://should-not-show")
        with web.db_connect() as conn:
            online = dict(conn.execute("SELECT * FROM tasks WHERE id=?", (online_id,)).fetchone())
            selfie = dict(conn.execute("SELECT * FROM tasks WHERE id=?", (selfie_id,)).fetchone())
        self.assertEqual(web.task_original_url(online), "https://example/item")
        self.assertEqual(web.task_original_url(selfie), "")
        self.assertIn("查看原链接", web.render_task_item(online, checkbox=False))
        self.assertNotIn("查看原链接", web.render_task_item(selfie, checkbox=False))

        upload = UploadFile(filename="receipt.jpg", file=io.BytesIO(b"fake-image"))
        saved = web.save_receipt_upload(upload)
        self.assertTrue(os.path.isfile(saved))
        stamp = web.now_str()
        with web.db_connect() as conn:
            cur = conn.execute("INSERT INTO receipts (file_path, uploaded_at, purchased_at, store_name, raw_ocr_text, created_at, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?)", (saved, stamp, "2026-06-19", "Test Store", "Apple 100", stamp, stamp))
            rid = cur.lastrowid
            conn.execute("INSERT INTO receipt_items (receipt_id, product_name_ja, quantity, total_price, created_at) VALUES (?, ?, ?, ?, ?)", (rid, "Apple", 1, 100, stamp))
            conn.commit()
        self.assertIn("Test Store", web.receipts_page(q="Apple").body.decode("utf-8"))
        self.assertIn("编辑小票", web.receipt_edit_page(rid).body.decode("utf-8"))

    def test_mobile_home_and_upload_accepts(self):
        home_html = web.home().body.decode("utf-8")
        upload_html = web.easy_upload().body.decode("utf-8")
        layout_html = web.html_layout("", "home")
        self.assertIn('class="easy-grid home-easy-grid"', home_html)
        self.assertIn('class="card home-status-card"', home_html)
        self.assertIn('class="page-home-dashboard"', home_html)
        self.assertIn("@media(max-width:768px)", layout_html)
        self.assertIn('accept="image/*"', upload_html)
        self.assertIn('type="radio" name="category" value="自拍图" checked', upload_html)
        self.assertIn('type="radio" name="category" value="自拍视频"', upload_html)
        self.assertIn('#急', upload_html)
        self.assertNotIn('accept="image/*,video/*"', upload_html)
        self.assertNotIn("<select name=\"category\"", upload_html)
        self.assertNotIn("capture=", upload_html.lower())
        self.assertIn("files.accept = isVideo ? 'video/*' : 'image/*'", layout_html)
        self.assertIn("notify_count", layout_html)
        self.assertIn("navigator.setAppBadge", layout_html)
        self.assertIn("navigator.clearAppBadge", layout_html)
        self.assertIn("await navigator.setAppBadge(0)", layout_html)
        self.assertIn("复制失败，请长按手动复制。", layout_html)
        self.assertIn("document.execCommand('copy')", layout_html)
        self.assertIn("confirmLogout", layout_html)
        self.assertIn("serviceWorker", layout_html)
        self.assertIn("/manifest.json", layout_html)

    def test_instagram_url_normalization_and_eight_sidecars(self):
        expected = "https://www.instagram.com/p/DZ3nNDHETD-/"
        inputs = [
            "https://www.instagram.com/p/DZ3nNDHETD-/?img_index=4",
            "https://www.instagram.com/p/DZ3nNDHETD-/?img_index=2&igsh=abc&utm_source=share",
            "https://www.instagram.com/p/DZ3nNDHETD-/?img_index=8&share_id=long-value",
        ]
        self.assertEqual([web.normalize_instagram_url(value) for value in inputs], [expected] * 3)
        self.assertEqual([processor.normalize_instagram_url(value) for value in inputs], [expected] * 3)

        image_urls = [f"https://scontent-nrt1-1.cdninstagram.com/shared/media.jpg?token=image-{index}" for index in range(1, 7)]
        video_urls = [f"https://scontent-nrt1-1.cdninstagram.com/shared/media.mp4?token=video-{index}" for index in range(7, 9)]
        urls = image_urls + video_urls
        nodes = [
            {"__typename": "GraphImage", "id": f"image-{index}", "display_url": value}
            for index, value in enumerate(image_urls, 1)
        ] + [
            {"__typename": "GraphVideo", "id": f"video-{index}", "video_url": value, "display_url": f"https://cdn.example/poster-{index}.jpg"}
            for index, value in enumerate(video_urls, 7)
        ]
        sidecar = {"xdt_shortcode_media": {"edge_sidecar_to_children": {"edges": [{"node": node} for node in nodes]}}}
        with self.assertLogs(level="INFO") as carousel_logs:
            media_items = web.extract_instagram_media_items_from_data(sidecar)
        self.assertEqual([item["url"] for item in media_items], urls)
        self.assertEqual([item["index"] for item in media_items], list(range(1, 9)))
        self.assertEqual([item["media_type"] for item in media_items], ["image"] * 6 + ["video"] * 2)
        self.assertIn("queued_media_count=8", "\n".join(carousel_logs.output))
        self.assertEqual(web.extract_instagram_media_urls_from_data(sidecar), urls)
        yt_entry = {"entries": [{"id": "video-entry", "ext": "mp4", "url": video_urls[0]}]}
        self.assertEqual(web.extract_instagram_media_items_from_data(yt_entry)[0]["media_type"], "video")
        self.assertEqual(web.extract_instagram_media_urls_from_html(json.dumps(sidecar)), urls)
        with patch.object(web, "extract_instagram_image_urls", return_value=urls):
            expanded = web.expand_instagram_image_items([{"url": value, "title": "测试商品"} for value in inputs], "线上图片")
        self.assertEqual(len(expanded), 8)
        self.assertEqual([item["url"] for item in expanded], urls)
        self.assertEqual(expanded[1]["title"], "测试商品_02_08")
        self.assertTrue(all(item["source_url"] == expected for item in expanded))

    def test_instagram_cookie_file_and_incomplete_debug_exports(self):
        cookie_file = os.path.join(self.tmp, "cookies.txt")
        with open(cookie_file, "w", encoding="utf-8") as stream:
            stream.write("# Netscape HTTP Cookie File\n")
        base_cmd = ["python", "-m", "yt_dlp", "-J"]
        with patch.dict(os.environ, {"IG_COOKIE_FILE": cookie_file}, clear=False), self.assertLogs(level="INFO") as cookie_logs:
            commands = web.build_instagram_ytdlp_commands(base_cmd, "https://www.instagram.com/p/DZ3nNDHETD-/")
        self.assertEqual(len(commands), 1)
        self.assertIn("--cookies", commands[0][0])
        self.assertIn(cookie_file, commands[0][0])
        self.assertNotIn("--cookies-from-browser", commands[0][0])
        self.assertIn("cookie_file_path=", "\n".join(cookie_logs.output))
        self.assertIn("exists=true", "\n".join(cookie_logs.output))
        self.assertIn("cookie_mode=file", "\n".join(cookie_logs.output))

        default_cookie = os.path.join(self.tmp, "ig_cookies.txt")
        with open(default_cookie, "w", encoding="utf-8") as stream:
            stream.write("# Netscape HTTP Cookie File\n")
        with patch.dict(os.environ, {}, clear=True), patch.object(web, "DEFAULT_IG_COOKIE_FILE", default_cookie):
            default_commands = web.build_instagram_ytdlp_commands(base_cmd, "https://www.instagram.com/p/DZ3nNDHETD-/")
        self.assertIn("--cookies", default_commands[0][0])
        self.assertIn(default_cookie, default_commands[0][0])
        self.assertNotIn("--cookies-from-browser", default_commands[0][0])

        missing_cookie = os.path.join(self.tmp, "missing-cookies.txt")
        with patch.dict(os.environ, {"IG_COOKIE_FILE": missing_cookie}, clear=False), self.assertLogs(level="WARNING") as missing_logs:
            missing_commands = web.build_instagram_ytdlp_commands(base_cmd, "https://www.instagram.com/p/DZ3nNDHETD-/")
        self.assertIn("IG_COOKIE_FILE不存在或不是文件", "\n".join(missing_logs.output))
        self.assertTrue(any("--cookies-from-browser" in command for command, _ in missing_commands))

        videos = [
            {"id": f"video-{index}", "ext": "mp4", "url": f"https://cdn.example/video-{index}.mp4"}
            for index in range(1, 3)
        ]
        raw_json = json.dumps({"entries": videos})

        class FakeProcess:
            def __init__(self, stdout="", stderr="", returncode=0):
                self.stdout = stdout
                self.stderr = stderr
                self.returncode = returncode

        class FakeResponse:
            status_code = 200
            text = "<html><body>no carousel data</body></html>"
            def raise_for_status(self): return None

        def fake_run(command, **kwargs):
            if "--version" in command:
                return FakeProcess(stdout="test-version")
            return FakeProcess(stdout=raw_json)

        debug_dir = os.path.join(self.tmp, "debug", "ig")
        with patch.dict(os.environ, {"IG_COOKIE_FILE": cookie_file}, clear=False), \
                patch.object(web, "IG_DEBUG_DIR", debug_dir), \
                patch.object(web.subprocess, "run", side_effect=fake_run), \
                patch.object(web.requests, "get", return_value=FakeResponse()), \
                self.assertLogs(level="WARNING") as incomplete_logs:
            found = web.extract_instagram_image_urls("https://www.instagram.com/p/DZ3nNDHETD-/?img_index=8")
        self.assertEqual(found, [entry["url"] for entry in videos])
        self.assertIn(web.IG_INCOMPLETE_HINT, "\n".join(incomplete_logs.output))
        for suffix in ("ytdlp.json", "page.html", "media_candidates.json"):
            self.assertTrue(os.path.isfile(os.path.join(debug_dir, f"DZ3nNDHETD-_{suffix}")))

    def test_instagram_api_fallback_merges_six_images_and_two_ytdlp_videos(self):
        cookie_file = os.path.join(self.tmp, "ig-cookies.txt")
        with open(cookie_file, "w", encoding="utf-8") as stream:
            stream.write("# Netscape HTTP Cookie File\n.instagram.com\tTRUE\t/\tTRUE\t0\tcsrftoken\ttest-csrf\n.instagram.com\tTRUE\t/\tTRUE\t0\tsessionid\ttest-session\n")

        image_urls = [f"https://scontent.example/carousel-{index}.jpg?token=image-{index}" for index in (1, 2, 3, 5, 7, 8)]
        ytdlp_video_urls = {
            4: "https://scontent.example/ytdlp-video-4.mp4?token=ytdlp-4",
            6: "https://scontent.example/ytdlp-video-6.mp4?token=ytdlp-6",
        }
        ytdlp_entries = [None, None, None, {"id": "video-4", "ext": "mp4", "url": ytdlp_video_urls[4]}, None, {"id": "video-6", "ext": "mp4", "url": ytdlp_video_urls[6]}, None, None]
        raw_json = json.dumps({"_type": "playlist", "playlist_count": 8, "entries": ytdlp_entries})
        api_nodes = []
        image_iter = iter(image_urls)
        for index in range(1, 9):
            if index in ytdlp_video_urls:
                api_nodes.append({"__typename": "GraphVideo", "id": f"video-{index}", "video_url": f"https://scontent.example/api-video-{index}.mp4", "display_url": f"https://scontent.example/video-thumbnail-{index}.jpg"})
            else:
                api_nodes.append({"__typename": "GraphImage", "id": f"image-{index}", "image_versions2": {"candidates": [{"url": next(image_iter)}]}})
        api_payload = {"data": {"xdt_shortcode_media": {"edge_sidecar_to_children": {"edges": [{"node": node} for node in api_nodes]}}}}

        class FakeProcess:
            def __init__(self, stdout="", stderr="", returncode=0):
                self.stdout, self.stderr, self.returncode = stdout, stderr, returncode

        class FakeResponse:
            def __init__(self, payload=None, text="<html></html>"):
                self.status_code, self._payload, self.text = 200, payload, text
            def raise_for_status(self): return None
            def json(self): return self._payload if self._payload is not None else {}

        api_calls = []
        def fake_run(command, **kwargs):
            return FakeProcess(stdout="test-version") if "--version" in command else FakeProcess(stdout=raw_json, stderr="No video formats found", returncode=1)
        def fake_get(request_url, **kwargs):
            if "/graphql/query/" in request_url or "/api/v1/media/" in request_url:
                api_calls.append((request_url, kwargs))
                return FakeResponse(payload=api_payload)
            return FakeResponse()

        with patch.dict(os.environ, {"IG_COOKIE_FILE": cookie_file}, clear=False), \
                patch.object(web.subprocess, "run", side_effect=fake_run), \
                patch.object(web.requests, "get", side_effect=fake_get):
            merged = web.extract_instagram_image_urls("https://www.instagram.com/p/DZ3nNDHETD-/?img_index=8")

        expected = [image_urls[0], image_urls[1], image_urls[2], ytdlp_video_urls[4], image_urls[3], ytdlp_video_urls[6], image_urls[4], image_urls[5]]
        self.assertEqual(merged, expected)
        self.assertEqual(len(merged), 8)
        self.assertFalse(any("video-thumbnail" in url for url in merged))
        self.assertTrue(api_calls)
        headers = api_calls[0][1]["headers"]
        self.assertEqual(headers["X-IG-App-ID"], "936619743392459")
        self.assertEqual(headers["X-CSRFToken"], "test-csrf")
        self.assertIn("sessionid=test-session", headers["Cookie"])

    def test_instagram_carousel_uses_max_display_resources_and_expands_all(self):
        nodes = [
            {"__typename": "GraphImage", "id": "img1", "display_resources": [
                {"src": "https://cdn.example/small1.jpg", "config_width": 320, "config_height": 320},
                {"src": "https://cdn.example/large1.jpg", "config_width": 1440, "config_height": 1800},
            ]},
            {"__typename": "GraphImage", "id": "img2", "display_resources": [
                {"src": "https://cdn.example/small2.jpg", "config_width": 320, "config_height": 320},
                {"src": "https://cdn.example/large2.jpg", "config_width": 1080, "config_height": 1350},
            ]},
        ]
        sidecar = {"xdt_shortcode_media": {"edge_sidecar_to_children": {"edges": [{"node": node} for node in nodes]}}}
        items = web.extract_instagram_media_items_from_data(sidecar, log_items=False)
        urls = [item["url"] for item in items]
        self.assertEqual(urls, ["https://cdn.example/large1.jpg", "https://cdn.example/large2.jpg"])
        with patch.object(web, "extract_instagram_image_urls", return_value=urls):
            expanded = web.expand_instagram_image_items([{"url": "https://www.instagram.com/p/Cfd2LI-JyFr/", "title": "carousel"}], "线上图片")
        self.assertEqual(len(expanded), 2)
        self.assertEqual(expanded[0]["media_kind"], "图片")
        self.assertEqual(expanded[1]["title"], "carousel_02_02")

    def test_instagram_carousel_hash_dedupe(self):
        class FakeResponse:
            def __init__(self, content):
                self.content = content
            def raise_for_status(self):
                return None
        contents = {
            "https://cdn.example/a.jpg": b"same",
            "https://cdn.example/b.jpg": b"same",
            "https://cdn.example/c.jpg": b"other",
        }
        def fake_get(url, **kwargs):
            return FakeResponse(contents[url])
        items = [
            {"index": 1, "media_type": "image", "url": "https://cdn.example/a.jpg", "media_id": "a"},
            {"index": 2, "media_type": "image", "url": "https://cdn.example/b.jpg", "media_id": "b"},
            {"index": 3, "media_type": "image", "url": "https://cdn.example/c.jpg", "media_id": "c"},
        ]
        with patch.object(web.requests, "get", side_effect=fake_get):
            deduped = web.dedupe_instagram_media_items_by_download_hash(items, page_url="https://www.instagram.com/p/Cfd2LI-JyFr/")
        self.assertEqual([item["url"] for item in deduped], ["https://cdn.example/a.jpg", "https://cdn.example/c.jpg"])

    def test_instagram_cdn_direct_video_preserves_query_and_expiry_error(self):
        url = "https://scontent-nrt1-1.cdninstagram.com/v/t50/media.mp4?token=abcdefghijklmnopqrstuvwxyz&oe=123456"
        output = os.path.join(self.tmp, "direct.mp4")
        calls = []

        class FakeResponse:
            def __init__(self, status):
                self.status_code = status
                self.headers = {"Content-Type": "video/mp4"}
            def __enter__(self): return self
            def __exit__(self, *args): return False
            def raise_for_status(self):
                if self.status_code >= 400:
                    raise RuntimeError(f"HTTP {self.status_code}")
            def iter_content(self, chunk_size): return [b"video-bytes"]

        def fake_get(request_url, **kwargs):
            calls.append((request_url, kwargs))
            return FakeResponse(200)

        self.assertTrue(processor.is_direct_media_url(url))
        self.assertFalse(processor.is_instagram_url(url))
        with patch.object(processor.requests, "get", side_effect=fake_get), patch.object(processor, "run_cmd_no_capture") as ytdlp:
            processor.download_video(url, output)
        self.assertEqual(calls[0][0], url)
        with open(output, "rb") as downloaded:
            self.assertEqual(downloaded.read(), b"video-bytes")
        ytdlp.assert_not_called()

        with patch.object(processor.requests, "get", return_value=FakeResponse(403)):
            with self.assertRaisesRegex(RuntimeError, "CDN直链可能过期"):
                processor.download_direct_media(url, output, expected_kind="视频")

    def test_instagram_video_download_friendly_cookie_errors_and_no_update(self):
        commands = []
        def fake_run_cmd(cmd, error_msg=""):
            commands.append(cmd)
            raise RuntimeError(
                "ERROR: empty media response; Failed to decrypt with DPAPI; "
                "Could not copy Chrome cookie database; yt-dlp is older than 90 days"
            )
        with patch.dict(os.environ, {"IG_COOKIE_FILE": os.path.join(self.tmp, "missing.txt")}, clear=False), \
                patch.object(processor, "AUTO_TRY_BROWSER_COOKIES_FOR_INSTAGRAM", False), \
                patch.object(processor, "run_cmd_with_error_detail", side_effect=fake_run_cmd):
            with self.assertRaises(RuntimeError) as ctx:
                processor.download_video("https://www.instagram.com/reel/DaQEzURh-jO/?igsh=test", os.path.join(self.tmp, "out.mp4"))
        message = str(ctx.exception)
        self.assertIn("视频下载失败", message)
        self.assertIn("Instagram 未返回媒体", message)
        self.assertIn("dev 目录 ig_cookies.txt", message)
        self.assertNotIn("Failed to decrypt with DPAPI", message)
        self.assertTrue(commands)
        self.assertTrue(all("--no-update" in command for command in commands))
        self.assertFalse(any("--cookies-from-browser" in command for command in commands))

    def test_image_and_video_watermark_safe_margin(self):
        self.assertEqual(processor.watermark_draw_text("@chibakanna"), "　@chibakanna　")
        source = Image.new("RGB", (800, 800), (70, 80, 90))
        fixed = processor.draw_fixed_selfie_watermark(source, "@chibakanna")
        smart = processor.draw_smart_watermark(source, "@招财猫")
        untouched = processor.draw_fixed_selfie_watermark(source, "")
        self.assertEqual(fixed.size, source.size)
        self.assertEqual(smart.size, source.size)
        self.assertNotEqual(fixed.tobytes(), source.tobytes())
        self.assertNotEqual(smart.tobytes(), source.tobytes())
        self.assertEqual(untouched.tobytes(), source.tobytes())

        with patch.object(processor.random, "choice", side_effect=lambda values: values[0]):
            video_filter = processor.build_vf_filter("@chibakanna", ratio_label="9比16")
        no_watermark_filter = processor.build_vf_filter("", ratio_label="9比16")
        self.assertIn("　@chibakanna　", video_filter)
        self.assertIn("x=44", video_filter)
        self.assertIn("-16", video_filter)
        self.assertNotIn("drawtext=", no_watermark_filter)

    def test_online_image_uses_fixed_watermark_position(self):
        old_paths = {
            "ORIGINAL_IMAGE_DIR": processor.ORIGINAL_IMAGE_DIR,
            "FINAL_IMAGE_ROOT": processor.FINAL_IMAGE_ROOT,
            "ENABLE_COVER_IMAGE": processor.ENABLE_COVER_IMAGE,
            "ENABLE_HASHTAGS": processor.ENABLE_HASHTAGS,
        }
        processor.ORIGINAL_IMAGE_DIR = os.path.join(self.tmp, "original_images")
        processor.FINAL_IMAGE_ROOT = os.path.join(self.tmp, "final_images")
        processor.ENABLE_COVER_IMAGE = False
        processor.ENABLE_HASHTAGS = False
        headers = processor.get_required_headers()
        ws = web.MemoryWorksheet(headers)
        hm = processor.get_header_map(ws)
        processor.set_cell(ws, 2, hm, "任务分类", "线上图片")
        processor.set_cell(ws, 2, hm, "图片/视频分量", "图片")
        processor.set_cell(ws, 2, hm, "图片链接", "https://cdn.example/a.jpg")
        processor.set_cell(ws, 2, hm, "商品名", "固定水印")
        calls = []
        old_download = processor.download_image
        old_process_image = processor.process_image
        try:
            def fake_download(url, output_path, task_dir=None):
                os.makedirs(os.path.dirname(output_path), exist_ok=True)
                Image.new("RGB", (900, 1200), "white").save(output_path)
            def fake_process_image(*args, **kwargs):
                calls.append(kwargs)
                os.makedirs(os.path.dirname(args[1]), exist_ok=True)
                Image.new("RGB", (800, 800), "white").save(args[1])
            processor.download_image = fake_download
            processor.process_image = fake_process_image
            processor.process_image_row(ws, 2, hm, 1, source="https://cdn.example/a.jpg")
        finally:
            processor.download_image = old_download
            processor.process_image = old_process_image
            for key, value in old_paths.items():
                setattr(processor, key, value)
        self.assertTrue(calls)
        self.assertTrue(all(call.get("selfie_fixed_watermark") is True for call in calls))

    def test_upload_route_saves_ocr_text(self):
        image = Image.new("RGB", (1200, 300), "white")
        draw = ImageDraw.Draw(image)
        font_path = r"C:\Windows\Fonts\arial.ttf"
        font = ImageFont.truetype(font_path, 72) if os.path.exists(font_path) else ImageFont.load_default()
        draw.text((40, 80), "TEST STORE 123", fill="black", font=font)
        content = io.BytesIO()
        image.save(content, format="PNG")
        content.seek(0)
        upload = UploadFile(filename="receipt.png", file=content)
        response = web.receipt_upload(upload)
        self.assertEqual(response.status_code, 303)
        self.assertIn("/receipts/", response.headers["location"])
        with web.db_connect() as conn:
            row = conn.execute("SELECT * FROM receipts ORDER BY id DESC LIMIT 1").fetchone()
        self.assertIsNotNone(row)
        self.assertTrue(os.path.isfile(row["file_path"]))
        self.assertIn("TEST", str(row["raw_ocr_text"] or "").upper())
        self.assertTrue(os.path.isfile(row["preprocessed_image_path"]))

    def test_batch_image_names_and_saved_files(self):
        uploads = [UploadFile(filename=f"photo{i}.jpg", file=io.BytesIO(b"image")) for i in range(1, 5)]
        old_worker = web.worker_loop
        web.worker_loop = lambda: (True, "test")
        try:
            response = web.upload_files(category="自拍图", product_name="测试商品", files=uploads)
        finally:
            web.worker_loop = old_worker
        self.assertEqual(response.status_code, 303)
        self.assertIn("已加入后台处理", unquote(response.headers["location"]))
        with web.db_connect() as conn:
            rows = [dict(x) for x in conn.execute("SELECT * FROM tasks ORDER BY id").fetchall()]
        expected = [f"测试商品_{i:02d}_04" for i in range(1, 5)]
        self.assertEqual([x["product_name_input"] for x in rows], expected)
        self.assertEqual({x["task_state"] for x in rows}, {"pending"})
        self.assertEqual([os.path.splitext(os.path.basename(x["source"]))[0] for x in rows], expected)
        ordinary_uploads = [UploadFile(filename=f"normal{i}.jpg", file=io.BytesIO(b"image")) for i in range(1, 5)]
        self.assertEqual(web.build_batch_image_names(ordinary_uploads, "测试商品"), expected)
        for index, row in enumerate(rows, 1):
            html = web.render_task_item(row, checkbox=False)
            self.assertIn("测试商品_", html)
            self.assertIn(f"{index:02d}_04", html)

        single = UploadFile(filename="single.jpg", file=io.BytesIO(b"image"))
        web.worker_loop = lambda: (True, "test")
        try:
            web.upload_files(category="自拍图", product_name="单张商品", files=[single])
        finally:
            web.worker_loop = old_worker
        with web.db_connect() as conn:
            row = dict(conn.execute("SELECT * FROM tasks ORDER BY id DESC LIMIT 1").fetchone())
        self.assertEqual(row["product_name_input"], "单张商品")

    def test_quality_rules_for_image_and_video_filters(self):
        self.assertGreaterEqual(processor.IMAGE_JPEG_QUALITY, 95)
        self.assertLessEqual(processor.DEFAULT_CRF, 23)
        source = os.path.join(self.tmp, "source.png")
        output = os.path.join(self.tmp, "out.jpg")
        Image.new("RGB", (800, 600), "white").save(source, format="PNG")
        processor.process_image(source, output, "", variant="原图比例", selfie_original_ratio_resize=True)
        with Image.open(output) as img:
            self.assertEqual(img.size, (800, 600))

        captured = []
        def fake_resolution(path):
            return fake_resolution.value
        class FakeProcess:
            def __init__(self, returncode=0, stdout="", stderr=""):
                self.returncode = returncode
                self.stdout = stdout
                self.stderr = stderr
        def fake_subprocess_run(cmd, **kwargs):
            captured.append(cmd)
            if cmd and cmd[0] == "ffmpeg":
                with open(cmd[-1], "wb") as stream:
                    stream.write(b"video")
            return FakeProcess()

        old_resolution = processor.get_video_resolution
        old_run = processor.subprocess.run
        try:
            processor.get_video_resolution = fake_resolution
            processor.subprocess.run = fake_subprocess_run
            fake_resolution.value = (1080, 1920)
            result_1080 = processor.process_video("in1080.mp4", os.path.join(self.tmp, "v1080.mp4"), "", crf=processor.DEFAULT_CRF, ratio_label="9比16")
            filter_1080 = captured[-1][captured[-1].index("-vf") + 1]
            self.assertIn("gt(min(iw,ih),1080)", filter_1080)
            self.assertNotIn("gt(ih,1080)", filter_1080)
            self.assertEqual(result_1080["quality_status"], "normal")

            fake_resolution.value = (1440, 2560)
            result_1440 = processor.process_video("in1440.mp4", os.path.join(self.tmp, "v1440.mp4"), "", crf=processor.DEFAULT_CRF, ratio_label="9比16")
            filter_1440 = captured[-1][captured[-1].index("-vf") + 1]
            self.assertIn("if(lt(iw,ih),1080,-2)", filter_1440)
            self.assertEqual(result_1440["quality_status"], "normal")
        finally:
            processor.get_video_resolution = old_resolution
            processor.subprocess.run = old_run

    def test_video_timeout_fallback_outputs_file(self):
        output = os.path.join(self.tmp, "fallback.mp4")
        calls = []
        class FakeProcess:
            returncode = 0
            stdout = ""
            stderr = ""
        def fake_run(cmd, **kwargs):
            calls.append(cmd)
            if len(calls) == 1:
                raise processor.subprocess.TimeoutExpired(cmd, kwargs.get("timeout") or 1)
            with open(cmd[-1], "wb") as stream:
                stream.write(b"video")
            return FakeProcess()
        with patch.object(processor, "get_video_resolution", return_value=(1920, 1080)), \
             patch.object(processor.subprocess, "run", side_effect=fake_run):
            result = processor.process_video("input.mp4", output, "", crf=processor.DEFAULT_CRF, preset="slow", ratio_label="9比16")
        self.assertTrue(os.path.getsize(output) > 0)
        self.assertGreaterEqual(len(calls), 2)
        self.assertIn("faster", calls[1])
        self.assertEqual(result["quality_status"], "degraded")
        self.assertIn("超过6分钟", result["quality_note"])

    def test_tags_save_display_and_history_filter(self):
        image_id = web.create_task("线上图片", "图片", "url", "https://example.com/a.jpg", product_name="标签商品", tags=["#急", "#上货"])
        video_id = web.create_task("线上视频", "视频", "url", "https://example.com/a.mp4", product_name="无关视频", tags=["#不急"])
        with web.db_connect() as conn:
            image_row = dict(conn.execute("SELECT * FROM tasks WHERE id=?", (image_id,)).fetchone())
            video_row = dict(conn.execute("SELECT * FROM tasks WHERE id=?", (video_id,)).fetchone())
        self.assertEqual(web.tags_from_db(image_row["tags"]), ["#急", "#上货"])
        self.assertIn("#急", web.render_task_item(image_row))
        self.assertIn("#上货", web.render_task_item(image_row))
        self.assertNotIn("#急", web.render_task_item(video_row))
        html = web.history(tags=["#急"]).body.decode("utf-8")
        self.assertIn("标签商品", html)
        self.assertNotIn("无关视频", html)

    def test_history_list_query_omits_large_text_fields_and_date_groups_are_counts(self):
        task_id = web.create_task("线上视频", "视频", "url", "https://example.com/large.mp4", product_name="大文本")
        web.update_task(task_id, status="已完成", task_state="done", audio_text_original="原文" * 1000, audio_text_zh="中文" * 1000, copy_text="文案" * 1000)
        rows = web.query_tasks_page(limit=25)
        self.assertTrue(rows)
        self.assertNotIn("audio_text_original", rows[0])
        self.assertNotIn("audio_text_zh", rows[0])
        self.assertNotIn("copy_text", rows[0])
        groups = web.history_date_groups()
        self.assertTrue(groups)
        self.assertIn("video_count", groups[0])
        self.assertNotIn("copy_text", groups[0])

    def test_sales_tag_save_display_and_history_filter(self):
        task_id = web.create_task("线上图片", "图片", "url", "https://example.com/sales.jpg", product_name="带货商品", tags=["带货用"])
        with web.db_connect() as conn:
            row = dict(conn.execute("SELECT * FROM tasks WHERE id=?", (task_id,)).fetchone())
        self.assertEqual(web.tags_from_db(row["tags"]), ["#带货用"])
        self.assertIn("#带货用", web.render_task_item(row))
        html = web.history(tags=["#带货用"]).body.decode("utf-8")
        self.assertIn("带货商品", html)

    def test_sale_status_defaults_pre_sale_grouping_and_filters(self):
        released_id = web.create_task("线上图片", "图片", "url", "https://example.com/released.jpg", product_name="已发售商品")
        with self.assertRaises(ValueError):
            web.create_task("线上图片", "图片", "url", "https://example.com/missing.jpg", product_name="未填日期", sale_status="pre_sale")
        pre_id = web.create_task("线上视频", "视频", "url", "https://example.com/pre.mp4", product_name="待发售视频", sale_status="pre_sale", release_date="2026-07-10")
        with web.db_connect() as conn:
            released = dict(conn.execute("SELECT * FROM tasks WHERE id=?", (released_id,)).fetchone())
            pre = dict(conn.execute("SELECT * FROM tasks WHERE id=?", (pre_id,)).fetchone())
        self.assertEqual(released["sale_status"], "released")
        self.assertEqual(released["history_group_date"], released["created_at"][:10])
        self.assertEqual(pre["sale_status"], "pre_sale")
        self.assertEqual(pre["release_date"], "2026-07-10")
        self.assertEqual(pre["history_group_date"], "2026-07-10")
        history_html = web.history().body.decode("utf-8")
        self.assertIn("2026年7月10日", history_html)
        self.assertIn("图片0 / 视频1 / 待发售1", history_html)
        date_html = web.history(date="2026-07-10").body.decode("utf-8")
        self.assertIn("待发售视频", date_html)
        self.assertIn("预计发售 2026-07-10", date_html)

    def test_media_pages_kind_25_per_page_and_sale_filter(self):
        for i in range(30):
            web.create_task("线上图片", "图片", "url", f"https://example.com/img{i}.jpg", product_name=f"图片{i:02d}", sale_status="released")
        web.create_task("线上图片", "图片", "url", "https://example.com/pre.jpg", product_name="待发售图片", sale_status="pre_sale", release_date="2026-07-11")
        web.create_task("线上视频", "视频", "url", "https://example.com/video.mp4", product_name="视频任务")
        image_html = web.images_page().body.decode("utf-8")
        self.assertEqual(image_html.count('class="task-card"'), 25)
        self.assertNotIn("视频任务", image_html)
        pre_html = web.images_page(sale_status="pre_sale").body.decode("utf-8")
        self.assertIn("待发售图片", pre_html)
        self.assertNotIn("图片00", pre_html)
        video_html = web.videos_page().body.decode("utf-8")
        self.assertIn("视频任务", video_html)
        self.assertNotIn("待发售图片", video_html)

    def test_edit_sale_status_single_and_batch(self):
        batch = "batch-sale-test"
        first = web.create_task("线上图片", "图片", "url", "https://example.com/a.jpg", product_name="同组A", batch_id=batch)
        second = web.create_task("线上视频", "视频", "url", "https://example.com/b.mp4", product_name="同组B", batch_id=batch)
        web.api_update_sale_status({"id": first, "sale_status": "pre_sale", "release_date": "2026-07-12", "scope": "single"})
        with web.db_connect() as conn:
            rows = [dict(conn.execute("SELECT * FROM tasks WHERE id=?", (tid,)).fetchone()) for tid in [first, second]]
        self.assertEqual(rows[0]["history_group_date"], "2026-07-12")
        self.assertEqual(rows[1]["sale_status"], "released")
        web.api_update_sale_status({"id": first, "sale_status": "pre_sale", "release_date": "2026-07-13", "scope": "batch"})
        with web.db_connect() as conn:
            rows = [dict(conn.execute("SELECT * FROM tasks WHERE id=?", (tid,)).fetchone()) for tid in [first, second]]
        self.assertEqual([r["history_group_date"] for r in rows], ["2026-07-13", "2026-07-13"])

    def test_excel_disabled_functions_do_not_touch_xlsx(self):
        os.makedirs(os.path.dirname(processor.HISTORY_EXCEL_PATH), exist_ok=True)
        os.makedirs(os.path.dirname(processor.EXCEL_PATH), exist_ok=True)
        with open(processor.HISTORY_EXCEL_PATH, "wb") as stream:
            stream.write(os.urandom(256))
        with open(processor.EXCEL_PATH, "wb") as stream:
            stream.write(os.urandom(512))
        history_before = open(processor.HISTORY_EXCEL_PATH, "rb").read()
        task_before = open(processor.EXCEL_PATH, "rb").read()
        self.assertEqual(processor.ensure_history_excel_template(), "")
        processor.ensure_excel_template()
        processor.backup_excel()
        processor.append_uploads_to_excel()
        processor.append_rows_to_history([{"备注": "DB任务ID:1"}])
        processor.process_excel_once()
        self.assertEqual(open(processor.HISTORY_EXCEL_PATH, "rb").read(), history_before)
        self.assertEqual(open(processor.EXCEL_PATH, "rb").read(), task_before)
        self.assertFalse([name for name in os.listdir(os.path.dirname(processor.EXCEL_PATH)) if ".broken_" in name])

    def test_openpyxl_not_imported_by_runtime_modules(self):
        import sys
        self.assertNotIn("openpyxl", sys.modules)
        self.assertFalse(hasattr(processor, "load_workbook"))
        self.assertFalse(hasattr(web, "load_workbook"))

    def test_web_excel_bridge_functions_are_noops(self):
        os.makedirs(os.path.dirname(web.TASK_EXCEL), exist_ok=True)
        with open(web.TASK_EXCEL, "wb") as stream:
            stream.write(b"broken task xlsx")
        before = open(web.TASK_EXCEL, "rb").read()
        web.ensure_task_excel()
        web.clear_task_excel_and_write_one({"id": 1})
        web.clear_task_excel_and_write_many([{"id": 1}])
        self.assertEqual(open(web.TASK_EXCEL, "rb").read(), before)
        self.assertEqual(web.read_history_all(), [])
        self.assertEqual(web.history_count_safe(), 0)

    def test_db_only_worker_updates_task_without_excel(self):
        task_id = web.create_task("线上图片", "图片", "url", "https://example.com/a.jpg", product_name="DB商品")
        task = web.get_task_by_id(task_id)
        old_process_row = processor.process_row
        old_thumb = web.make_task_thumbnail
        def fake_process_row(ws, row, header_map, seq_counter):
            processor.set_cell(ws, row, header_map, "处理状态", "已完成")
            processor.set_cell(ws, row, header_map, "识别商品名", "DB商品识别")
            processor.set_cell(ws, row, header_map, "task_id", "dbonly-task")
            processor.set_cell(ws, row, header_map, "成品图片路径（原图）", "")
            return seq_counter
        try:
            processor.process_row = fake_process_row
            web.make_task_thumbnail = lambda task_id, outputs: ""
            web.run_processor_for_task(task)
        finally:
            processor.process_row = old_process_row
            web.make_task_thumbnail = old_thumb
        done = web.get_task_by_id(task_id)
        self.assertEqual(done["status"], "已完成")
        self.assertEqual(done["task_state"], "done")
        self.assertEqual(done["product_name_detected"], "DB商品识别")
        self.assertEqual(done["history_task_id"], "dbonly-task")

    def test_db_only_worker_marks_degraded_video_done_degraded(self):
        task_id = web.create_task("线上视频", "视频", "url", "https://example.com/a.mp4", product_name="降级视频")
        task = web.get_task_by_id(task_id)
        old_process_row = processor.process_row
        old_thumb = web.make_task_thumbnail
        try:
            def fake_process_row(ws, row, header_map, seq_counter):
                processor.set_cell(ws, row, header_map, "处理状态", "已完成")
                processor.set_cell(ws, row, header_map, "识别商品名", "降级视频")
                processor.set_cell(ws, row, header_map, "原视频尺寸", "3840x2160")
                processor.set_cell(ws, row, header_map, "成品视频尺寸", "1080x1920")
                processor.set_cell(ws, row, header_map, "quality_status", "degraded")
                processor.set_cell(ws, row, header_map, "quality_note", "高质量处理超过6分钟，已自动降级处理。")
                return seq_counter
            processor.process_row = fake_process_row
            web.make_task_thumbnail = lambda task_id, outputs: ""
            web.run_processor_for_task(task)
        finally:
            processor.process_row = old_process_row
            web.make_task_thumbnail = old_thumb
        row = web.get_task_by_id(task_id)
        self.assertEqual(row["task_state"], "done_degraded")
        self.assertEqual(row["quality_status"], "degraded")
        self.assertEqual(row["original_resolution"], "3840x2160")
        self.assertIn("已降级", web.render_task_item(row, checkbox=False))

    def test_db_only_online_image_instagram_post_expands_mixed_media(self):
        original_url = "https://www.instagram.com/p/DaPwMwNkxFk/?img_index=9&igsh=test"
        task_id = web.create_task("线上图片", "图片", "url", original_url, product_name="IG组图", sale_status="pre_sale", release_date="2026-07-10")
        media = [
            {"url": "https://cdn.example/01.jpg", "title": "IG 01_03", "source_url": web.normalize_instagram_url(original_url), "media_kind": "图片"},
            {"url": "https://cdn.example/02.mp4", "title": "IG 02_03", "source_url": web.normalize_instagram_url(original_url), "media_kind": "视频"},
            {"url": "https://cdn.example/03.jpg", "title": "IG 03_03", "source_url": web.normalize_instagram_url(original_url), "media_kind": "图片"},
        ]
        old_expand = web.expand_instagram_image_items
        old_process_row = processor.process_row
        old_thumb = web.make_task_thumbnail
        try:
            web.expand_instagram_image_items = lambda items, category: media
            web.make_task_thumbnail = lambda task_id, outputs: ""
            def fake_process_row(ws, row, header_map, seq_counter):
                processor.set_cell(ws, row, header_map, "处理状态", "已完成")
                processor.set_cell(ws, row, header_map, "识别商品名", "IG组图")
                processor.set_cell(ws, row, header_map, "task_id", "ig-db-only")
                return seq_counter
            processor.process_row = fake_process_row
            web.run_processor_for_task(web.get_task_by_id(task_id))
        finally:
            web.expand_instagram_image_items = old_expand
            processor.process_row = old_process_row
            web.make_task_thumbnail = old_thumb
        with web.db_connect() as conn:
            rows = [dict(row) for row in conn.execute("SELECT * FROM tasks ORDER BY id").fetchall()]
        self.assertEqual(rows[0]["source"], "https://cdn.example/01.jpg")
        self.assertEqual(rows[0]["source_url"], web.normalize_instagram_url(original_url))
        self.assertEqual(rows[1]["media_kind"], "视频")
        self.assertEqual(rows[1]["category"], "线上视频")
        self.assertEqual(rows[1]["sale_status"], "pre_sale")
        self.assertEqual(rows[1]["release_date"], "2026-07-10")
        self.assertEqual(rows[1]["batch_id"], rows[0]["batch_id"])
        self.assertEqual(rows[2]["media_kind"], "图片")

    def test_restart_dev_bat_only_targets_8013(self):
        bat_path = os.path.join(os.path.dirname(__file__), "restart_web_dev_8013_py314.bat")
        with open(bat_path, "r", encoding="utf-8") as stream:
            content = stream.read()
        self.assertIn("chcp 65001", content)
        self.assertIn("PYTHONIOENCODING=utf-8", content)
        self.assertIn("LocalPort 8013", content)
        self.assertIn("--port 8013", content)
        self.assertIn("127.0.0.1:8013/health", content)
        self.assertNotIn("LocalPort 8000", content)
        self.assertNotIn("--port 8000", content)

    def test_rakuten_android_share_text_extracts_item_url(self):
        text = """すてきな商品
[楽天] #Rakutenichiba
https://item.rakuten.co.jp/i-d-collection/turlin/?scid=wi_ich_androidapp_item_share
"""
        items = web.split_share_blocks(text)
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0]["url"], "https://item.rakuten.co.jp/i-d-collection/turlin/?scid=wi_ich_androidapp_item_share")
        self.assertEqual(items[0]["title"], "すてきな商品")

    def test_rakuten_item_page_extracts_multiple_images_and_queues_all(self):
        html = """
<html><head>
<meta property="og:image" content="https://shop.r10s.jp/i-d-collection/cabinet/main.jpg">
<script type="application/ld+json">{"@type":"Product","image":["https://shop.r10s.jp/i-d-collection/cabinet/main.jpg","https://shop.r10s.jp/i-d-collection/cabinet/detail01.jpg"]}</script>
</head><body>
<div class="itemDescription"><img src="//shop.r10s.jp/i-d-collection/cabinet/detail02.jpg"><img src="/com/img/icon.gif"></div>
</body></html>
"""
        urls = processor.extract_image_urls_from_html("https://item.rakuten.co.jp/i-d-collection/turlin/", html, limit=10)
        self.assertEqual(urls, [
            "https://shop.r10s.jp/i-d-collection/cabinet/main.jpg",
            "https://shop.r10s.jp/i-d-collection/cabinet/detail01.jpg",
            "https://shop.r10s.jp/i-d-collection/cabinet/detail02.jpg",
        ])

        old_extract = web.extract_image_urls_from_page
        old_worker = web.worker_loop
        old_get = web.requests.get
        web.extract_image_urls_from_page = lambda url, limit=60: urls
        web.worker_loop = lambda: (True, "test")
        class FakeImageResponse:
            def __init__(self, url):
                self.content = ("image:" + url).encode("utf-8")
            def raise_for_status(self):
                return None
        web.requests.get = lambda url, **kwargs: FakeImageResponse(url)
        try:
            response = web.submit_links(
                category="线上图片",
                links="商品\nhttps://item.rakuten.co.jp/i-d-collection/turlin/?scid=wi_ich_androidapp_item_share",
                product_name="",
                crf="",
                preset="",
                tags=[],
            )
            self.assertEqual(response.status_code, 303)
            with web.db_connect() as conn:
                rows = [dict(x) for x in conn.execute("SELECT * FROM tasks ORDER BY id").fetchall()]
            self.assertEqual(len(rows), 1)
            self.assertIn("item.rakuten.co.jp", rows[0]["source"])
            self.assertEqual(rows[0]["task_state"], "pending")
            web._maybe_expand_db_only_online_image_task(rows[0])
        finally:
            web.extract_image_urls_from_page = old_extract
            web.worker_loop = old_worker
            web.requests.get = old_get
        with web.db_connect() as conn:
            rows = [dict(x) for x in conn.execute("SELECT * FROM tasks ORDER BY id").fetchall()]
        self.assertEqual([row["source"] for row in rows], urls)
        self.assertEqual(len(rows), 3)

    def test_rakuten_url_normalization_dedupes_size_queries(self):
        html = """
<img src="http://shop.r10s.jp/i-d-collection/cabinet/main.jpg?width=200&amp;height=200&_ex=128x128">
<img src="https://shop.r10s.jp/i-d-collection/cabinet/main.jpg?height=900&width=900">
"""
        urls = processor.extract_image_urls_from_html("https://item.rakuten.co.jp/i-d-collection/turlin/", html, limit=10)
        self.assertEqual(len(urls), 1)
        self.assertEqual(processor.normalize_extracted_image_url(urls[0]), "https://shop.r10s.jp/i-d-collection/cabinet/main.jpg")

    def test_rakuten_srcset_data_src_description_extracts(self):
        html = """
<div class="スマホ商品説明">
  <img data-src="//shop.r10s.jp/i-d-collection/cabinet/sp01.jpg?width=300">
  <img data-original="https://shop.r10s.jp/i-d-collection/cabinet/detail01.jpg">
  <img srcset="https://shop.r10s.jp/i-d-collection/cabinet/detail02_1x.jpg 1x, https://shop.r10s.jp/i-d-collection/cabinet/detail02_2x.jpg 2x">
</div>
"""
        urls = processor.extract_image_urls_from_html("https://item.rakuten.co.jp/i-d-collection/turlin/", html, limit=10)
        self.assertIn("https://shop.r10s.jp/i-d-collection/cabinet/sp01.jpg?width=300", urls)
        self.assertIn("https://shop.r10s.jp/i-d-collection/cabinet/detail01.jpg", urls)
        self.assertIn("https://shop.r10s.jp/i-d-collection/cabinet/detail02_2x.jpg", urls)

    def test_rakuten_download_hash_dedupes_same_image(self):
        class FakeImageResponse:
            content = b"same image bytes"
            def raise_for_status(self):
                return None
        with patch.object(web.requests, "get", return_value=FakeImageResponse()):
            urls = web.dedupe_image_urls_by_download_hash([
                "https://shop.r10s.jp/a/main.jpg",
                "https://image.rakuten.co.jp/a/main.jpg?width=800",
            ], page_url="https://item.rakuten.co.jp/a/b/")
        self.assertEqual(urls, ["https://shop.r10s.jp/a/main.jpg"])

    def test_video_no_audio_does_not_crash(self):
        video_path = os.path.join(self.tmp, "video.mp4")
        with open(video_path, "wb") as stream:
            stream.write(b"not real video")
        task_id = web.create_task("线上视频", "视频", "file", video_path, product_name="视频")
        task = web.get_task_by_id(task_id)
        with patch.object(web, "extract_audio_with_ffmpeg", return_value=(False, "no audio")):
            result = web.process_task_audio_text(task, {"成品视频路径（原视频）": video_path})
        self.assertEqual(result["status"], "no_audio")
        row = web.get_task_by_id(task_id)
        self.assertEqual(row["audio_text_status"], "no_audio")
        self.assertFalse(row["audio_text_original"])

    def test_detect_asr_backend_prefers_faster_whisper(self):
        def fake_find_spec(name):
            return object() if name in {"faster_whisper", "whisper"} else None
        with patch.object(web.importlib.util, "find_spec", side_effect=fake_find_spec):
            self.assertEqual(web.detect_asr_backend(), "faster-whisper")

    def test_audio_text_unavailable_asr_is_friendly(self):
        video_path = os.path.join(self.tmp, "asr.mp4")
        with open(video_path, "wb") as stream:
            stream.write(b"video")
        task_id = web.create_task("线上视频", "视频", "file", video_path, product_name="ASR缺失")
        task = web.get_task_by_id(task_id)
        with patch.object(web, "detect_asr_backend", return_value="unavailable"), \
             patch.object(web, "extract_audio_with_ffmpeg", return_value=(True, "")):
            result = web.process_task_audio_text(task, {"成品视频路径（原视频）": video_path})
        row = web.get_task_by_id(task_id)
        self.assertFalse(result["ok"])
        self.assertEqual(row["audio_asr_backend"], "unavailable")
        self.assertIn("未安装音频识别模块", row["audio_text_error"])
        detail = web.audio_text_detail(task_id).body.decode("utf-8")
        self.assertIn("ASR后端：unavailable", detail)
        self.assertIn("py -3.14 -m pip install faster-whisper", detail)

    def test_reel_audio_finds_latest_video_in_output_dir(self):
        out_dir = os.path.join(self.tmp, "outputs", "task1")
        os.makedirs(out_dir, exist_ok=True)
        video_path = os.path.join(out_dir, "latest.mp4")
        with open(video_path, "wb") as stream:
            stream.write(b"video")
        task_id = web.create_task("线上视频", "视频", "url", "https://www.instagram.com/reel/DaK6UAmPkRg/", product_name="韩文视频")
        task = web.get_task_by_id(task_id)
        outputs = {"文案路径": os.path.join(out_dir, "copy.txt")}
        with open(outputs["文案路径"], "w", encoding="utf-8") as stream:
            stream.write("copy")
        self.assertEqual(web.preferred_video_output_path(outputs, task=task), video_path)
        with patch.object(web, "extract_audio_with_ffmpeg", return_value=(True, "")), \
             patch.object(web, "transcribe_audio_local", return_value={"text": "이 제품은 가볍고 사용하기 좋아요.", "language": "ko", "source": "test"}), \
             patch.object(web, "ai_analyze_audio_text", return_value={"status": "translated", "content_type": "商品介绍", "zh": "这款产品轻便好用。"}):
            result = web.process_task_audio_text(task, outputs)
        self.assertEqual(result["status"], "translated")
        row = web.get_task_by_id(task_id)
        self.assertEqual(row["audio_text_lang"], "ko")
        self.assertIn("이 제품", row["audio_text_original"])
        self.assertEqual(row["audio_text_zh"], "这款产品轻便好用。")

    def test_music_or_lyrics_marked_without_body(self):
        video_path = os.path.join(self.tmp, "music.mp4")
        with open(video_path, "wb") as stream:
            stream.write(b"video")
        task_id = web.create_task("线上视频", "视频", "file", video_path, product_name="音乐")
        task = web.get_task_by_id(task_id)
        with patch.object(web, "extract_audio_with_ffmpeg", return_value=(True, "")), \
             patch.object(web, "transcribe_audio_local", return_value={"text": "ラララ ラララ 歌詞", "language": "ja", "source": "test"}), \
             patch.object(web, "ai_analyze_audio_text", return_value={"status": "music_only", "content_type": "音乐歌词", "zh": ""}):
            web.process_task_audio_text(task, {"成品视频路径（原视频）": video_path})
        row = web.get_task_by_id(task_id)
        self.assertEqual(row["audio_text_status"], "music_only")
        self.assertEqual(row["audio_text_is_music_only"], 1)
        self.assertFalse(row["audio_text_original"])
        self.assertFalse(row["audio_text_zh"])

    def test_japanese_product_audio_saves_original_and_chinese(self):
        video_path = os.path.join(self.tmp, "intro.mp4")
        with open(video_path, "wb") as stream:
            stream.write(b"video")
        task_id = web.create_task("线上视频", "视频", "file", video_path, product_name="商品介绍")
        task = web.get_task_by_id(task_id)
        original = "こちらは軽くて使いやすいバッグです。"
        zh = "这是一款轻便好用的包。"
        with patch.object(web, "extract_audio_with_ffmpeg", return_value=(True, "")), \
             patch.object(web, "transcribe_audio_local", return_value={"text": original, "language": "ja", "source": "test"}), \
             patch.object(web, "ai_analyze_audio_text", return_value={"status": "translated", "content_type": "商品介绍", "zh": zh}):
            web.process_task_audio_text(task, {"成品视频路径（原视频）": video_path})
        row = web.get_task_by_id(task_id)
        web.update_task(task_id, status="已完成")
        row = web.get_task_by_id(task_id)
        self.assertEqual(row["audio_text_status"], "translated")
        self.assertEqual(row["audio_text_original"], original)
        self.assertEqual(row["audio_text_zh"], zh)
        self.assertIn("音频文字", web.render_task_item(row))
        self.assertIn(original, web.audio_text_detail(task_id).body.decode("utf-8"))

    def test_retranslate_only_updates_chinese(self):
        task_id = web.create_task("线上视频", "视频", "file", os.path.join(self.tmp, "v.mp4"), product_name="重翻")
        original = "This bag is light and easy to use."
        web.update_task(task_id, audio_text_original=original, audio_text_zh="旧中文", audio_text_lang="en", audio_text_status="translated")
        with patch.object(web, "translate_audio_text", return_value="新的中文"), \
             patch.object(web, "transcribe_audio_local", side_effect=AssertionError("ASR should not run")):
            result = web.retranslate_audio_text(task_id)
        self.assertTrue(result["ok"])
        row = web.get_task_by_id(task_id)
        self.assertEqual(row["audio_text_original"], original)
        self.assertEqual(row["audio_text_zh"], "新的中文")

    def test_background_queue_single_worker_failure_does_not_block_next(self):
        first_id = web.create_task("自拍图", "图片", "file", os.path.join(self.tmp, "first.jpg"), product_name="失败任务")
        second_id = web.create_task("自拍视频", "视频", "file", os.path.join(self.tmp, "second.mp4"), product_name="后续任务")
        running = []
        max_parallel = [0]

        def fake_one(task):
            running.append(task["id"])
            max_parallel[0] = max(max_parallel[0], len(running))
            time.sleep(0.05)
            running.remove(task["id"])
            if task["id"] == first_id:
                raise RuntimeError("boom")
            web.set_task_state(task["id"], "done", error="", finished_at=web.now_str())

        old_one = web.run_processor_for_task
        try:
            web.run_processor_for_task = fake_one
            web.worker_loop()
            deadline = time.time() + 3
            while time.time() < deadline:
                first = web.get_task_by_id(first_id)
                second = web.get_task_by_id(second_id)
                if first["task_state"] == "failed" and second["task_state"] == "done":
                    break
                time.sleep(0.03)
        finally:
            web.run_processor_for_task = old_one
            time.sleep(0.1)
        self.assertEqual(web.get_task_by_id(first_id)["task_state"], "failed")
        self.assertEqual(web.get_task_by_id(second_id)["task_state"], "done")
        self.assertEqual(max_parallel[0], 1)

    def test_recover_incomplete_tasks_resets_running_to_pending(self):
        running_id = web.create_task("自拍图", "图片", "file", os.path.join(self.tmp, "running.jpg"), product_name="重启恢复")
        web.set_task_state(running_id, "running", error="", started_at=web.now_str())
        recovered = web.recover_incomplete_tasks()
        row = web.get_task_by_id(running_id)
        self.assertIn(running_id, recovered)
        self.assertEqual(row["task_state"], "pending")
        self.assertEqual(row["status"], "等待中")
        self.assertEqual(row["started_at"], "")

    def test_rename_completed_task_and_files(self):
        old_name = "旧商品 01_02"
        file_path = os.path.join(self.tmp, "20260628_120000_旧商品_01_02_招财猫_1比1.jpg")
        with open(file_path, "wb") as stream:
            stream.write(b"image")
        task_id = web.create_task("自拍图", "图片", "file", file_path, product_name=old_name, tags=["#千羽"])
        web.update_task(task_id, status="已完成", product_name_detected=old_name, output_json=json.dumps({"成品图片路径（招财猫_1比1）": file_path}, ensure_ascii=False))
        result = web.rename_completed_task(task_id, "新商品")
        self.assertTrue(result["ok"], result)
        self.assertEqual(result["product_name"], "新商品01_02")
        with web.db_connect() as conn:
            row = dict(conn.execute("SELECT * FROM tasks WHERE id=?", (task_id,)).fetchone())
        self.assertIn("新商品01_02", os.path.basename(row["source"]))
        self.assertTrue(os.path.exists(row["source"]))
        self.assertFalse(os.path.exists(file_path))

    def test_batch_rename_preserves_suffix_and_more_versions(self):
        ids = []
        before_keys = []
        for index in range(1, 5):
            old_name = f"面包超人{index:02d}_04"
            img = os.path.join(self.tmp, f"20260628_120000_面包超人{index:02d}_04_招财猫_1比1.jpg")
            vid = os.path.join(self.tmp, f"20260628_120000_面包超人{index:02d}_04_招财猫_原图比例.jpg")
            with open(img, "wb") as stream:
                stream.write(b"image")
            with open(vid, "wb") as stream:
                stream.write(b"image2")
            output = {
                "成品图片路径（招财猫_1比1）": img,
                "成品图片路径（招财猫_原图比例）": vid,
                "文案路径": os.path.join(self.tmp, f"copy_{index}.txt"),
            }
            with open(output["文案路径"], "w", encoding="utf-8") as stream:
                stream.write("标题：测试\n\n正文：测试\n\n话题：#测试")
            task_id = web.create_task("自拍图", "图片", "file", img, product_name=old_name)
            web.update_task(task_id, status="已完成", product_name_detected=old_name, output_json=json.dumps(output, ensure_ascii=False))
            ids.append(task_id)
            before_keys.append(list(output.keys()))

        results = [web.rename_completed_task(tid, "奶油兔") for tid in ids]
        self.assertTrue(all(r["ok"] for r in results), results)
        with web.db_connect() as conn:
            rows = [dict(conn.execute("SELECT * FROM tasks WHERE id=?", (tid,)).fetchone()) for tid in ids]
        self.assertEqual([r["product_name_detected"] for r in rows], [f"奶油兔{i:02d}_04" for i in range(1, 5)])
        for row, keys in zip(rows, before_keys):
            outputs = json.loads(row["output_json"])
            self.assertEqual(list(outputs.keys()), keys)
            html = web.render_task_item(row, checkbox=False)
            self.assertIn("图片招财猫1比1", html)
            self.assertIn("图片招财猫原图比例", html)
            self.assertNotIn("奶油兔招财猫", html)
            self.assertIn("更多版本", html)

    def test_history_title_two_lines_and_pencil_css(self):
        html = web.html_layout("", "history")
        self.assertIn("-webkit-line-clamp:2", html)
        self.assertIn("task-title-text", html)
        self.assertIn("font-size:17px", html)
        self.assertIn("height:auto!important", html)
        self.assertIn("max-height:calc(2 * 1.35em)", html)

    def test_copy_text_cached_simplified_and_limited_tags(self):
        task_id = web.create_task("线上图片", "图片", "url", "https://example.com/a.jpg", product_name="繁體貓")
        web.update_task(task_id, status="已完成", product_name_detected="繁體貓")
        first = web.get_or_create_task_copy_text(task_id)
        second = web.get_or_create_task_copy_text(task_id)
        regen = web.get_or_create_task_copy_text(task_id, regenerate=True)
        self.assertTrue(first["ok"])
        self.assertTrue(second["cached"])
        self.assertEqual(second["text"], first["text"])
        self.assertNotEqual(regen["text"], "")
        self.assertNotIn("這", regen["text"])
        tag_line = regen["text"].split("话题：")[-1]
        tags = [x for x in tag_line.split() if x.startswith("#")]
        self.assertLessEqual(len(tags), 5)
        self.assertIn("复制文案", web.render_task_item(dict(web.db_connect().execute("SELECT * FROM tasks WHERE id=?", (task_id,)).fetchone()), checkbox=False))
        text_path = os.path.join(self.tmp, "文案.txt")
        with open(text_path, "w", encoding="utf-8") as stream:
            stream.write(first["text"])
        old_sync = web.SYNC_OUTPUT_DIR
        try:
            web.SYNC_OUTPUT_DIR = self.tmp
            class FakeRequest:
                def url_for(self, name):
                    return f"http://testserver/{name}"
            detail = web.preview(FakeRequest(), text_path, task_id=task_id).body.decode("utf-8")
        finally:
            web.SYNC_OUTPUT_DIR = old_sync
        self.assertIn("复制文案", detail)
        self.assertIn("copyTextFromButton", detail)

    def test_copy_text_regenerate_varies_five_times(self):
        task_id = web.create_task("露营视频", "视频", "url", "https://example.com/camp.mp4", product_name="露营灯")
        web.update_task(task_id, status="已完成", product_name_detected="露营灯")
        texts = []
        with patch.object(web, "ai_generate_copy_text", return_value=""):
            for _ in range(5):
                texts.append(web.get_or_create_task_copy_text(task_id, regenerate=True)["text"])
        self.assertEqual(len(set(texts)), 5)
        self.assertTrue(any("露营" in text or "户外" in text for text in texts))
        self.assertFalse(any("可爱死了" in text or "太可爱了" in text for text in texts))

    def test_camp_categories_do_not_generate_watermark_variants(self):
        video_wms = processor.get_video_output_watermarks("露营视频")
        image_wms = processor.get_image_output_watermarks("露营图片")
        self.assertEqual([key for key, _ in video_wms], ["original", "no_watermark"])
        self.assertEqual([key for key, _ in image_wms], ["original", "no_watermark"])
        self.assertTrue(all("@chibakanna" not in wm.get("text", "") and "@招财猫" not in wm.get("text", "") for _, wm in video_wms + image_wms))

    def test_poster_translation_generates_1080x1440_history_task(self):
        src = os.path.join(self.tmp, "poster_source.jpg")
        Image.new("RGB", (800, 1000), (230, 220, 200)).save(src)
        out = os.path.join(self.tmp, "poster_out.jpg")
        blocks = [{"text": "SALE", "box": [80, 100, 300, 180], "zh": "限时活动"}]
        with patch.object(web, "run_tesseract_image_blocks", return_value=blocks), \
             patch.object(web, "translate_poster_text_blocks", side_effect=lambda b: (b, "限时活动")):
            result = web.generate_translated_poster(src, out, target_size=(1080, 1440))
        self.assertTrue(os.path.exists(result["output_path"]))
        with Image.open(out) as img:
            self.assertEqual(img.size, (1080, 1440))
        task_id = web.create_completed_poster_task(src, out, product_name="测试海报", translated_text="限时活动")
        row = web.get_task_by_id(task_id)
        self.assertEqual(row["status"], "已完成")
        self.assertEqual(row["category"], "图片文字翻译海报")
        self.assertIn("限时活动", row["copy_text"])

    def _write_media_file(self, name, data=b"media-bytes"):
        path = os.path.join(self.tmp, name)
        if name.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
            Image.new("RGB", (8, 8), (120, 80, 40)).save(path)
        else:
            with open(path, "wb") as stream:
                stream.write(data)
        return path

    def _completed_media_task(self, media_kind, product, outputs):
        first_path = next(iter(outputs.values()))
        task_id = web.create_task("线上图片" if media_kind == "图片" else "线上视频", media_kind, "url", first_path, product_name=product)
        web.update_task(
            task_id,
            status="已完成",
            task_state="done",
            product_name_detected=product,
            output_json=json.dumps(outputs, ensure_ascii=False),
        )
        return task_id

    def test_ios_tailscale_headers_for_single_image_and_video_downloads(self):
        image_path = self._write_media_file("单条图片.jpg")
        video_path = self._write_media_file("single_video.mp4", b"\x00\x00\x00\x18ftypmp42video")
        client = TestClient(web.app)

        image_res = client.get("/ios_save", params={"path": image_path})
        self.assertEqual(image_res.status_code, 200)
        self.assertEqual(image_res.headers["content-type"].split(";")[0], "image/jpeg")
        self.assertEqual(image_res.headers["content-length"], str(os.path.getsize(image_path)))
        self.assertEqual(image_res.headers["accept-ranges"], "bytes")
        self.assertIn("filename*=", image_res.headers["content-disposition"])

        video_res = client.get("/ios_save", params={"path": video_path})
        self.assertEqual(video_res.status_code, 200)
        self.assertEqual(video_res.headers["content-type"].split(";")[0], "video/mp4")
        self.assertEqual(video_res.headers["content-length"], str(os.path.getsize(video_path)))
        self.assertEqual(video_res.headers["accept-ranges"], "bytes")
        self.assertIn("attachment", video_res.headers["content-disposition"])

        list_path = web._write_shortcut_url_list([
            f"http://testserver/ios_save?path={web.quote(image_path, safe='')}",
            f"http://testserver/ios_save?path={web.quote(video_path, safe='')}",
        ])
        list_res = client.get(list_path)
        self.assertEqual(list_res.status_code, 200)
        self.assertEqual(list_res.headers["content-length"], str(len(list_res.content)))
        self.assertEqual(list_res.headers["accept-ranges"], "bytes")

    def test_zip_batch_downloads_images_videos_and_mixed_without_losing_items(self):
        image_a = self._write_media_file("image_a.jpg")
        image_b = self._write_media_file("image_b.jpg")
        video_a = self._write_media_file("video_a.mp4", b"video-a")
        video_b = self._write_media_file("video_b.mp4", b"video-b")
        image_id = self._completed_media_task("图片", "图片批量", {
            "原图": image_a,
            "成品图片_招财猫_1比1": image_b,
        })
        video_id = self._completed_media_task("视频", "视频批量", {
            "原视频": video_a,
            "成品视频_招财猫_9比16": video_b,
        })

        image_zip = web.make_zip_for_tasks([image_id], mode="all")
        with zipfile.ZipFile(image_zip) as archive:
            image_names = archive.namelist()
        self.assertEqual(len(image_names), 2)
        self.assertTrue(all(name.lower().endswith(".jpg") for name in image_names))

        video_zip = web.make_zip_for_tasks([video_id], mode="all")
        with zipfile.ZipFile(video_zip) as archive:
            video_names = archive.namelist()
        self.assertEqual(len(video_names), 2)
        self.assertTrue(all(name.lower().endswith(".mp4") for name in video_names))

        mixed_zip = web.make_zip_for_tasks([image_id, video_id], mode="all")
        with zipfile.ZipFile(mixed_zip) as archive:
            mixed_names = archive.namelist()
        self.assertEqual(len(mixed_names), 4)
        self.assertEqual(len(mixed_names), len(set(mixed_names)))
        self.assertEqual(sum(name.lower().endswith(".jpg") for name in mixed_names), 2)
        self.assertEqual(sum(name.lower().endswith(".mp4") for name in mixed_names), 2)

    def test_image_video_history_pages_have_consistent_actions_and_preview_back_buttons(self):
        image_path = self._write_media_file("page_image.jpg")
        video_path = self._write_media_file("page_video.mp4", b"video")
        image_id = self._completed_media_task("图片", "页面图片", {"成品图片_招财猫_1比1": image_path})
        self._completed_media_task("视频", "页面视频", {"成品视频_招财猫_9比16": video_path})

        image_html = web.render_media_page("图片", "图片", "images").body.decode("utf-8")
        video_html = web.render_media_page("视频", "视频", "videos").body.decode("utf-8")
        history_html = web.history(media_kind="图片", tags=[]).body.decode("utf-8")
        for html in (image_html, video_html, history_html):
            self.assertIn("保存选中到相册", html)
            self.assertIn("renameSelectedTasks()", html)
            self.assertIn("deleteSelectedTasks()", html)
            self.assertIn("ZIP打包下载", html)
            self.assertIn("更多版本", html)

        class FakeRequest:
            def url_for(self, name):
                return f"http://testserver/{name}"
        preview_html = web.preview(FakeRequest(), image_path, task_id=image_id).body.decode("utf-8")
        self.assertIn("返回上一页", preview_html)
        self.assertIn("回到列表", preview_html)
        self.assertIn('href="/images"', preview_html)

    def test_notifications_api_unread_and_read(self):
        task_id = web.create_task("线上图片", "图片", "url", "https://example.com/a.jpg", product_name="通知商品", tags=["#急"])
        with web.db_connect() as conn:
            task = dict(conn.execute("SELECT * FROM tasks WHERE id=?", (task_id,)).fetchone())
        web.create_notification(task, "成功", quantity=3)
        data = web.api_notifications().body.decode("utf-8")
        self.assertIn("通知商品", data)
        self.assertIn('"unread":1', data)
        web.api_notifications_read()
        self.assertIn('"unread":0', web.api_notifications().body.decode("utf-8"))
        self.assertNotIn("通知商品", web.api_notifications().body.decode("utf-8"))

    def test_real_tesseract_ocr(self):
        if not web.find_tesseract_executable():
            self.skipTest("Tesseract not installed")
        path = os.path.join(self.tmp, "ocr.png")
        image = Image.new("RGB", (1200, 300), "white")
        draw = ImageDraw.Draw(image)
        font_path = r"C:\Windows\Fonts\arial.ttf"
        font = ImageFont.truetype(font_path, 72) if os.path.exists(font_path) else ImageFont.load_default()
        draw.text((40, 80), "TEST STORE 123", fill="black", font=font)
        image.save(path)
        text = web.run_tesseract_image(path)
        self.assertIn("TEST", text.upper())


if __name__ == "__main__":
    unittest.main()
