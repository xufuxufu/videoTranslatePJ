# -*- coding: utf-8 -*-
import io
import gc
import os
import shutil
import tempfile
import unittest
import warnings

from fastapi import UploadFile
from PIL import Image, ImageDraw, ImageFont

import media_web_app_db_v12_easy_mobile as web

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
