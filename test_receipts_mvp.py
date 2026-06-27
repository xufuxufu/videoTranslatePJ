# -*- coding: utf-8 -*-
import io
import gc
import json
import os
import shutil
import tempfile
import unittest
import warnings
from unittest.mock import patch

from fastapi import UploadFile
from PIL import Image, ImageDraw, ImageFont

import media_web_app_db_v12_easy_mobile as web
import media_auto_processor_v7_history_split_cn as processor

warnings.simplefilter("ignore", ResourceWarning)


class ReceiptMvpTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="receipt_mvp_test_")
        web.DB_PATH = os.path.join(self.tmp, "tasks.db")
        web.RECEIPT_DIR = os.path.join(self.tmp, "receipts")
        web.UPLOAD_IMAGE_DIR = os.path.join(self.tmp, "upload_images")
        web.UPLOAD_VIDEO_DIR = os.path.join(self.tmp, "upload_videos")
        os.makedirs(web.RECEIPT_DIR, exist_ok=True)
        web.init_db()

    def tearDown(self):
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", ResourceWarning)
            gc.collect()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_schema_and_receipt_parser(self):
        with web.db_connect() as conn:
            task_cols = {x["name"] for x in conn.execute("PRAGMA table_info(tasks)")}
            tables = {x["name"] for x in conn.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        self.assertIn("source_url", task_cols)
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
        self.assertNotIn('accept="image/*,video/*"', upload_html)
        self.assertNotIn("capture=", upload_html.lower())
        self.assertIn("files.accept = isVideo ? 'video/*' : 'image/*'", layout_html)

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
        self.assertTrue(all(item["source_url"] == expected for item in expanded))

    def test_instagram_cookie_file_and_incomplete_debug_exports(self):
        cookie_file = os.path.join(self.tmp, "cookies.txt")
        with open(cookie_file, "w", encoding="utf-8") as stream:
            stream.write("# Netscape HTTP Cookie File\n")
        base_cmd = ["python", "-m", "yt_dlp", "-J"]
        with patch.dict(os.environ, {"IG_COOKIE_FILE": cookie_file}, clear=False):
            commands = web.build_instagram_ytdlp_commands(base_cmd, "https://www.instagram.com/p/DZ3nNDHETD-/")
        self.assertEqual(len(commands), 1)
        self.assertIn("--cookies", commands[0][0])
        self.assertIn(cookie_file, commands[0][0])
        self.assertNotIn("--cookies-from-browser", commands[0][0])

        missing_cookie = os.path.join(self.tmp, "missing-cookies.txt")
        with patch.dict(os.environ, {"IG_COOKIE_FILE": missing_cookie}, clear=False), self.assertLogs(level="WARNING") as missing_logs:
            missing_commands = web.build_instagram_ytdlp_commands(base_cmd, "https://www.instagram.com/p/DZ3nNDHETD-/")
        self.assertIn("IG_COOKIE_FILE不存在或不是文件", "\n".join(missing_logs.output))
        self.assertFalse(any("--cookies-from-browser" in command for command, _ in missing_commands))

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
        with web.db_connect() as conn:
            rows = [dict(x) for x in conn.execute("SELECT * FROM tasks ORDER BY id").fetchall()]
        expected = [f"测试商品_{i:02d}_04" for i in range(1, 5)]
        self.assertEqual([x["product_name_input"] for x in rows], expected)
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
