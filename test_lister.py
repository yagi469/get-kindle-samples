#!/usr/bin/env python3
"""lister.py のユニットテスト。"""

from __future__ import annotations

import csv
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import lister


class TestParseMycdJson(unittest.TestCase):
    def test_devices_and_target_devices_variants(self) -> None:
        raw = {
            "origin": "https://www.amazon.co.jp",
            "devices": [
                {"deviceSerialNumber": "SER1111", "deviceAccountName": "iPhone"},
                {"deviceSerialNumber": "SER2222", "deviceName": "iPad"},
                {"deviceSerialNumber": "SER3333", "deviceAccountName": "Kindle"},
                {"deviceSerialNumber": "SER4444", "deviceAccountName": "Kindle"},
            ],
            "items": [
                {
                    "asin": "B0SAMPLE01",
                    "title": "サンプル1",
                    "authors": ["著者A", "著者B"],
                    "acquiredTime": 1733011200000,
                    "originType": "Sample",
                    "targetDevices": {"SER1111": 1, "SER2222": 0, "SER3333": False},
                    "readStatus": "READ",
                },
                {
                    "asin": "B0SAMPLE02",
                    "title": "サンプル2",
                    "authors": "著者C:著者D",
                    "acquiredDate": "December 5, 2025",
                    "originType": "Sample",
                    "targetDevices": ["SER2222", "SER4444"],
                    "readStatus": "UNREAD",
                },
                {
                    "asin": "B0SAMPLE03",
                    "title": "サンプル3",
                    "authors": [{"name": "著者E"}],
                    "acquiredDate": "2025年12月10日",
                    "originType": "Sample",
                    "targetDevices": {},
                    "deliveredDevices": [{"deviceSerialNumber": "SER1111"}],
                },
                {
                    "asin": "B0SAMPLE04",
                    "title": "サンプル4",
                    "authors": "著者F; 著者G",
                    "acquiredDate": "2025/12/01",
                    "originType": "Sample",
                    "targetDevices": {},
                },
                {
                    "asin": "B0BUY00001",
                    "title": "購入済みの本",
                    "originType": "Purchase",
                    "targetDevices": {"SER1111": 1},
                },
                {
                    "asin": "B0SAMPLE01",
                    "title": "サンプル1",
                    "originType": "Sample",
                    "targetDevices": {"SER2222": 1},
                },
            ],
        }

        samples, all_devices = lister.parse_mycd_json(raw)
        self.assertEqual(len(samples), 4)
        self.assertIn("Kindle (3333)", all_devices)
        self.assertIn("Kindle (4444)", all_devices)

        by_asin = {s.asin: s for s in samples}
        self.assertNotIn("B0BUY00001", by_asin)

        s1 = by_asin["B0SAMPLE01"]
        self.assertTrue(s1.downloaded)
        self.assertEqual(s1.downloaded_devices, ["iPad", "iPhone"])
        self.assertEqual(s1.authors, ["著者A", "著者B"])
        self.assertEqual(s1.read_status, "既読")
        self.assertEqual(s1.amazon_url, "https://www.amazon.co.jp/dp/B0SAMPLE01")

        s2 = by_asin["B0SAMPLE02"]
        self.assertTrue(s2.downloaded)
        self.assertEqual(s2.downloaded_devices, ["Kindle (4444)", "iPad"])
        self.assertEqual(s2.authors, ["著者C", "著者D"])
        self.assertEqual(s2.acquired_date, "2025-12-05")
        self.assertEqual(s2.read_status, "未読")

        s3 = by_asin["B0SAMPLE03"]
        self.assertTrue(s3.downloaded)
        self.assertEqual(s3.downloaded_devices, ["iPhone"])
        self.assertEqual(s3.authors, ["著者E"])
        self.assertEqual(s3.acquired_date, "2025-12-10")

        s4 = by_asin["B0SAMPLE04"]
        self.assertFalse(s4.downloaded)
        self.assertEqual(s4.downloaded_devices, [])
        self.assertEqual(s4.authors, ["著者F", "著者G"])
        self.assertEqual(s4.acquired_date, "2025-12-01")

        self.assertEqual(samples[0].asin, "B0SAMPLE03")
        self.assertEqual(samples[-1].asin, "B0SAMPLE01")

    def test_no_origin_type_keeps_all_items(self) -> None:
        raw = {
            "devices": [],
            "items": [
                {"asin": "B0NOORIG01", "title": "本A"},
                {"asin": "B0NOORIG02", "title": "本B"},
            ],
        }
        samples, _ = lister.parse_mycd_json(raw)
        self.assertEqual(len(samples), 2)

    def test_read_status_unknown_and_kindle_device_priority(self) -> None:
        raw = {
            "origin": "https://www.amazon.co.jp",
            "devices": [
                {
                    "deviceSerialNumber": "SAME0001",
                    "deviceName": "My iPad (Video)",
                    "deviceFamily": "AMAZON_VIDEO",
                },
                {
                    "deviceSerialNumber": "SAME0001",
                    "deviceName": "My iPad (Kindle)",
                    "deviceFamily": "KINDLE_APP",
                },
                {
                    "deviceSerialNumber": "MUSIC0002",
                    "deviceName": "My Phone (Music)",
                    "deviceFamily": "MUSIC_APP",
                },
                {
                    "deviceSerialNumber": "KNULL0003",
                    "deviceName": "User's null",
                    "deviceFamily": "KINDLE_APP",
                },
                {
                    "deviceSerialNumber": "KNULL0003",
                    "deviceName": "User's Kindle Cloud Reader",
                    "deviceFamily": "KINDLE_APP",
                },
            ],
            "items": [
                {
                    "asin": "B0TEST0001",
                    "title": "テストサンプル",
                    "originType": "Sample",
                    "readStatus": "UNKNOWN",
                    "targetDevices": {"SAME0001": 1},
                },
                {
                    "asin": "B0TEST0002",
                    "title": "テストサンプル2",
                    "originType": "Sample",
                    "readStatus": "unknown",
                    "targetDevices": {"KNULL0003": 1},
                },
            ],
        }
        samples, all_devices = lister.parse_mycd_json(raw)
        by_asin = {s.asin: s for s in samples}
        self.assertEqual(by_asin["B0TEST0001"].read_status, "")
        self.assertEqual(by_asin["B0TEST0001"].downloaded_devices, ["My iPad (Kindle)"])
        self.assertEqual(by_asin["B0TEST0002"].downloaded_devices, ["User's Kindle Cloud Reader"])
        self.assertIn("My iPad (Kindle)", all_devices)
        self.assertIn("User's Kindle Cloud Reader", all_devices)
        self.assertNotIn("My Phone (Music)", all_devices)
        self.assertNotIn("My iPad (Video)", all_devices)
        self.assertNotIn("User's null", all_devices)


class TestPointsAndSale(unittest.TestCase):
    def test_merge_and_apply_points_and_sale_boundaries(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            old_file = tmp_path / "kindle_points_1.json"
            new_file = tmp_path / "kindle_points_2.json"
            cache_file = tmp_path / "kindle_points_cache.json"

            old_data = {
                "items": {
                    "B0PT44": {"asin": "B0PT44", "price_yen": 1000, "points": 440, "checked_at": "2026-12-01T00:00:00Z"},
                    "B0PT45": {"asin": "B0PT45", "price_yen": 1000, "points": 10, "checked_at": "2026-12-01T00:00:00Z"},
                }
            }
            new_data = {
                "items": [
                    # 後勝ち上書き: 45%ちょうど -> is_high_point True
                    {"asin": "B0PT45", "price_yen": 1000, "points": 450, "checked_at": "2026-12-25T00:00:00Z"},
                    # 50%還元 + 30% OFF (list_price から discount_rate 自動計算)
                    {"asin": "B0BOTH", "list_price_yen": 2000, "price_yen": 1400, "points": 700, "checked_at": "2026-12-25T00:00:00Z"},
                    # 19% OFF -> is_on_sale False
                    {"asin": "B0SALE19", "list_price_yen": 1000, "price_yen": 810, "points": 8, "checked_at": "2026-12-25T00:00:00Z"},
                    # 20% OFF -> is_on_sale True + sale_label 自動補完
                    {"asin": "B0SALE20", "list_price_yen": 1000, "price_yen": 800, "points": 8, "checked_at": "2026-12-25T00:00:00Z"},
                    # 明示 is_on_sale True (割引率なし)
                    {"asin": "B0EXPLICIT", "price_yen": 990, "points": 10, "is_on_sale": True, "sale_label": "タイムセール", "checked_at": "2026-12-25T00:00:00Z"},
                ]
            }
            old_file.write_text(json.dumps(old_data), encoding="utf-8")
            new_file.write_text(json.dumps(new_data), encoding="utf-8")
            os.utime(old_file, (1000, 1000))
            os.utime(new_file, (2000, 2000))

            merged = lister.load_and_merge_points([old_file, new_file], cache_path=cache_file)
            self.assertTrue(cache_file.is_file())
            self.assertEqual(len(merged), 6)

            samples = [
                lister.KindleSample(asin="B0PT44", title="44%"),
                lister.KindleSample(asin="B0PT45", title="45%"),
                lister.KindleSample(asin="B0BOTH", title="両方"),
                lister.KindleSample(asin="B0SALE19", title="19%OFF"),
                lister.KindleSample(asin="B0SALE20", title="20%OFF"),
                lister.KindleSample(asin="B0EXPLICIT", title="明示セール"),
            ]
            lister.apply_points_to_samples(samples, merged, threshold=45, sale_threshold=20)
            by_asin = {s.asin: s for s in samples}

            self.assertEqual(by_asin["B0PT44"].point_rate, 44)
            self.assertFalse(by_asin["B0PT44"].is_high_point)

            self.assertEqual(by_asin["B0PT45"].point_rate, 45)
            self.assertTrue(by_asin["B0PT45"].is_high_point)
            self.assertEqual(by_asin["B0PT45"].effective_price, 550)

            both = by_asin["B0BOTH"]
            self.assertTrue(both.is_high_point)
            self.assertTrue(both.is_on_sale)
            self.assertEqual(both.discount_rate, 30)
            self.assertEqual(both.sale_label, "30% OFF")
            self.assertEqual(both.point_rate, 50)
            self.assertEqual(both.effective_price, 700)

            self.assertEqual(by_asin["B0SALE19"].discount_rate, 19)
            self.assertFalse(by_asin["B0SALE19"].is_on_sale)

            self.assertEqual(by_asin["B0SALE20"].discount_rate, 20)
            self.assertTrue(by_asin["B0SALE20"].is_on_sale)
            self.assertEqual(by_asin["B0SALE20"].sale_label, "20% OFF")

            self.assertTrue(by_asin["B0EXPLICIT"].is_on_sale)
            self.assertEqual(by_asin["B0EXPLICIT"].sale_label, "タイムセール")

    def test_false_positive_campaign_banner_excluded(self) -> None:
        samples = [
            lister.KindleSample(asin="B0FP01", title="誤検出"),
            lister.KindleSample(asin="B0FP02", title="本当に割引あり"),
        ]
        points_map = {
            "B0FP01": {
                "asin": "B0FP01",
                "is_on_sale": True,
                "sale_label": "期間限定キャンペーン",
                "discount_rate": None,
                "point_rate": 1,
                "points": 15,
            },
            "B0FP02": {
                "asin": "B0FP02",
                "is_on_sale": True,
                "sale_label": "期間限定キャンペーン",
                "discount_rate": 30,
                "point_rate": 1,
                "points": 15,
            },
        }
        lister.apply_points_to_samples(samples, points_map, threshold=45, sale_threshold=20)
        by_asin = {s.asin: s for s in samples}
        self.assertFalse(by_asin["B0FP01"].is_on_sale)
        self.assertEqual(by_asin["B0FP01"].sale_label, "")
        self.assertTrue(by_asin["B0FP02"].is_on_sale)

    def test_kindle_plus_flag_supported(self) -> None:
        samples = [
            lister.KindleSample(asin="B0KP01", title="Kindle+新キー"),
            lister.KindleSample(asin="B0KP02", title="旧KUキー"),
            lister.KindleSample(asin="B0KP03", title="非対象"),
        ]
        points_map = {
            "B0KP01": {"asin": "B0KP01", "is_kindle_plus": True, "point_rate": 1, "points": 10},
            "B0KP02": {"asin": "B0KP02", "is_ku": True, "point_rate": 1, "points": 10},
            "B0KP03": {"asin": "B0KP03", "is_kindle_plus": False, "is_ku": False},
        }
        lister.apply_points_to_samples(samples, points_map)
        by_asin = {s.asin: s for s in samples}
        self.assertTrue(by_asin["B0KP01"].is_ku)
        self.assertTrue(by_asin["B0KP02"].is_ku)
        self.assertFalse(by_asin["B0KP03"].is_ku)


class TestParseKindleForPc(unittest.TestCase):
    def test_xml_and_content_scan(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            xml_path = tmp_path / "KindleSyncMetadataCache.xml"
            content_dir = tmp_path / "My Kindle Content"
            book_dir = content_dir / "B0PC000001_EBSP"
            book_dir.mkdir(parents=True)
            (book_dir / "B0PC000001_EBSP.kfx").write_bytes(b"dummy")

            xml_content = """<?xml version="1.0" encoding="UTF-8"?>
<response>
  <add_update_list>
    <meta_data>
      <ASIN>B0PC000001</ASIN>
      <title>PCサンプル1（DL済）</title>
      <authors><author>著者1</author></authors>
      <purchase_date>2026-10-01T00:00:00+0000</purchase_date>
      <cde_contenttype>EBSP</cde_contenttype>
      <origins><origin><type>Sample</type></origin></origins>
    </meta_data>
    <meta_data>
      <ASIN>B0PC000002</ASIN>
      <title>PCサンプル2（未DL）</title>
      <authors><author>著者2</author></authors>
      <purchase_date>2026-10-05T00:00:00+0000</purchase_date>
      <cde_contenttype>EBSP</cde_contenttype>
    </meta_data>
    <meta_data>
      <ASIN>B0PC000003</ASIN>
      <title>通常購入本</title>
      <cde_contenttype>EBOK</cde_contenttype>
      <origins><origin><type>Purchase</type></origin></origins>
    </meta_data>
  </add_update_list>
</response>
"""
            xml_path.write_text(xml_content, encoding="utf-8")

            samples, devices = lister.parse_kindle_for_pc(
                xml_path=xml_path, content_dir=content_dir
            )
            self.assertEqual(devices, ["Kindle for PC"])
            self.assertEqual(len(samples), 2)
            by_asin = {s.asin: s for s in samples}
            self.assertTrue(by_asin["B0PC000001"].downloaded)
            self.assertEqual(by_asin["B0PC000001"].downloaded_devices, ["Kindle for PC"])
            self.assertFalse(by_asin["B0PC000002"].downloaded)
            self.assertNotIn("B0PC000003", by_asin)


class TestOutputsAndCli(unittest.TestCase):
    def test_write_csv_bom_and_rows(self) -> None:
        samples = [
            lister.KindleSample(
                asin="B0CSV00001",
                title="テスト本",
                authors=["山田 太郎", "鈴木 花子"],
                acquired_date="2026-12-20",
                downloaded=True,
                downloaded_devices=["iPad Air", "iPhone 16 Pro"],
                read_status="既読",
                amazon_url="https://www.amazon.co.jp/dp/B0CSV00001",
                cover_url="https://example.com/cover.jpg",
                list_price_yen=2000,
                price_yen=1400,
                discount_rate=30,
                is_on_sale=True,
                sale_label="期間限定セール (30% OFF)",
                points=700,
                point_rate=50,
                effective_price=700,
                is_high_point=True,
                is_ku=True,
                points_checked_at="2026-12-25T12:00:00Z",
            ),
            lister.KindleSample(
                asin="B0CSV00002",
                title="未DL本",
                authors=["佐藤 次郎"],
                downloaded=False,
                amazon_url="https://www.amazon.co.jp/dp/B0CSV00002",
            ),
        ]
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = Path(tmp) / "out.csv"
            lister.write_csv(samples, csv_path)
            raw_bytes = csv_path.read_bytes()
            self.assertTrue(raw_bytes.startswith(b"\xef\xbb\xbf"))

            with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
                rows = list(csv.reader(f))
            self.assertEqual(rows[0], lister.CSV_HEADERS)
            self.assertEqual(len(rows), 3)
            r1 = dict(zip(rows[0], rows[1]))
            self.assertEqual(r1["タイトル"], "テスト本")
            self.assertEqual(r1["50%還元対象"], "対象")
            self.assertEqual(r1["セール対象"], "対象")
            self.assertEqual(r1["セール内容"], "期間限定セール (30% OFF)")
            self.assertEqual(r1["割引率(%)"], "30")
            self.assertEqual(r1["ポイント還元率(%)"], "50")
            self.assertEqual(r1["獲得ポイント"], "700")
            self.assertEqual(r1["通常価格"], "2000")
            self.assertEqual(r1["Kindle価格"], "1400")
            self.assertEqual(r1["実質価格"], "700")
            self.assertEqual(r1["Kindle+"], "対象")
            self.assertEqual(r1["ダウンロード状況"], "ダウンロード済み")
            self.assertEqual(r1["配信済み端末"], "iPad Air / iPhone 16 Pro")

            r2 = dict(zip(rows[0], rows[2]))
            self.assertEqual(r2["50%還元対象"], "")
            self.assertEqual(r2["セール対象"], "")
            self.assertEqual(r2["ダウンロード状況"], "未ダウンロード")

    def test_write_html_escapes_script_and_inline_js_valid(self) -> None:
        evil_title = '危険なタイトル</script><script>alert(1)</script><!--'
        samples = [
            lister.KindleSample(
                asin="B0XSS00001",
                title=evil_title,
                authors=["テスト著者"],
                downloaded=True,
                downloaded_devices=["iPad"],
                amazon_url="https://www.amazon.co.jp/dp/B0XSS00001",
                is_high_point=True,
                is_on_sale=True,
                sale_label="タイムセール (30% OFF)",
                point_rate=50,
                discount_rate=30,
                list_price_yen=2000,
                price_yen=1400,
                points=700,
                effective_price=700,
                points_checked_at="2026-12-25T12:00:00Z",
            )
        ]
        with tempfile.TemporaryDirectory() as tmp:
            html_path = Path(tmp) / "out.html"
            lister.write_html(samples, html_path, meta={"source": "amazon_mycd"})
            html_text = html_path.read_text(encoding="utf-8")

            self.assertNotIn("</script><script>alert(1)</script>", html_text)
            self.assertIn("\\u003c/script\\u003e", html_text)
            for token in (
                'id="statTotal">1</div>',
                'id="statHighPoint">1</div>',
                'id="statOnSale">1</div>',
                'id="statKu">',
                "📚 Kindle+",
                'value="ku"',
                "pointsBatchSelect",
                "copyPointsJsBtn",
                "deal_score_desc",
                "discount_rate_desc",
                "point_rate_desc",
            ):
                self.assertIn(token, html_text)

            marker = '<script id="kindle-data" type="application/json">'
            start = html_text.index(marker) + len(marker)
            end = html_text.index("</script>", start)
            parsed = json.loads(html_text[start:end])
            self.assertEqual(parsed["samples"][0]["title"], evil_title)

            js_start = html_text.index("<script>", end) + len("<script>")
            js_end = html_text.index("</script>", js_start)
            js_code = html_text[js_start:js_end]
            self.assertIn('rows.join("\\r\\n")', js_code)
            self.assertIn('const bom = "\\uFEFF";', js_code)
            self.assertIn('/[",\\r\\n]/.test(s)', js_code)
            if shutil.which("node"):
                js_path = Path(tmp) / "inline.js"
                js_path.write_text(js_code, encoding="utf-8")
                res = subprocess.run(
                    ["node", "--check", str(js_path)],
                    capture_output=True,
                    text=True,
                )
                self.assertEqual(res.returncode, 0, msg=res.stderr)

    def test_html_unescape_title_and_authors(self) -> None:
        raw = {
            "devices": [],
            "items": [
                {
                    "asin": "B0ENT00001",
                    "title": "情報発信&amp;共有のコツ",
                    "authors": "A &amp; B",
                    "originType": "Sample",
                },
                {
                    "asin": "B0ENT00002",
                    "title": "配列著者テスト",
                    "authors": ["X &amp; Y", {"name": "Z &amp; W"}],
                    "originType": "Sample",
                },
            ],
        }
        samples, _ = lister.parse_mycd_json(raw)
        by_asin = {s.asin: s for s in samples}
        self.assertEqual(by_asin["B0ENT00001"].title, "情報発信&共有のコツ")
        self.assertEqual(by_asin["B0ENT00001"].authors, ["A & B"])
        self.assertEqual(by_asin["B0ENT00002"].authors, ["X & Y", "Z & W"])

    def test_cli_demo_and_deal_filters(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            code = lister.main(["--demo", "--out-dir", tmp])
            self.assertEqual(code, 0)
            csv_path = Path(tmp) / "kindle_samples.csv"
            html_path = Path(tmp) / "kindle_samples.html"
            self.assertTrue(csv_path.is_file())
            self.assertTrue(html_path.is_file())
            self.assertTrue(csv_path.read_bytes().startswith(b"\xef\xbb\xbf"))

            # --only-50-point: DEMO0001, 0003, 0005, 0008 (4件)
            self.assertEqual(lister.main(["--demo", "--only-50-point", "--out-dir", tmp, "--csv-name", "p50.csv"]), 0)
            with (Path(tmp) / "p50.csv").open("r", encoding="utf-8-sig", newline="") as f:
                self.assertEqual(len(list(csv.reader(f))) - 1, 4)

            # --only-sale: DEMO0001, 0002, 0004 (3件)
            self.assertEqual(lister.main(["--demo", "--only-sale", "--out-dir", tmp, "--csv-name", "sale.csv"]), 0)
            with (Path(tmp) / "sale.csv").open("r", encoding="utf-8-sig", newline="") as f:
                self.assertEqual(len(list(csv.reader(f))) - 1, 3)

            # --only-deals: 0001, 0002, 0003, 0004, 0005, 0008 (6件)
            self.assertEqual(lister.main(["--demo", "--only-deals", "--out-dir", tmp, "--csv-name", "deals.csv"]), 0)
            with (Path(tmp) / "deals.csv").open("r", encoding="utf-8-sig", newline="") as f:
                self.assertEqual(len(list(csv.reader(f))) - 1, 6)

            # --only-kindle-plus: DEMO0007, 0010 (2件)
            self.assertEqual(lister.main(["--demo", "--only-kindle-plus", "--out-dir", tmp, "--csv-name", "ku.csv"]), 0)
            with (Path(tmp) / "ku.csv").open("r", encoding="utf-8-sig", newline="") as f:
                self.assertEqual(len(list(csv.reader(f))) - 1, 2)


class TestOwnedBooksMode(unittest.TestCase):
    def test_parse_mycd_books_excludes_samples_and_maps_labels(self) -> None:
        raw = {
            "origin": "https://www.amazon.co.jp",
            "devices": [
                {"deviceSerialNumber": "DEV1", "deviceName": "iPad", "deviceFamily": "KINDLE_APP"},
            ],
            "items": [
                {
                    "asin": "B0B1",
                    "title": "購入本",
                    "authors": ["著者A"],
                    "originType": "Purchase",
                    "readStatus": "READ",
                    "acquiredDate": "2026年12月01日",
                    "targetDevices": {"DEV1": 1},
                },
                {
                    "asin": "B0B2",
                    "title": "貸出本KU",
                    "originType": "KindleUnlimited",
                    "readStatus": "UNREAD",
                    "acquiredDate": "2026年11月01日",
                },
                {
                    "asin": "B0B4",
                    "title": "貸出本Ku実データ形式",
                    "originType": "Ku",
                    "acquiredDate": "2026年10月15日",
                },
                {
                    "asin": "B0B3",
                    "title": "Prime本",
                    "originType": "Prime",
                    "acquiredDate": "2026年10月01日",
                },
                {
                    "asin": "B0S1",
                    "title": "サンプルは除外",
                    "originType": "Sample",
                },
            ],
        }
        books, devices = lister.parse_mycd_json(raw, mode="books")
        self.assertEqual(devices, ["iPad"])
        self.assertEqual([b.asin for b in books], ["B0B1", "B0B2", "B0B4", "B0B3"])
        self.assertEqual(lister._origin_type_label(books[0].origin_type), "購入済み")
        self.assertEqual(lister._origin_type_label(books[1].origin_type), "Kindle+")
        self.assertEqual(lister._origin_type_label(books[2].origin_type), "Kindle+")
        self.assertEqual(lister._origin_type_label(books[3].origin_type), "Prime Reading")
        self.assertEqual(books[0].read_status, "既読")
        self.assertEqual(books[0].source, "amazon_mycd_books")

    def test_parse_kindle_for_pc_books_mode(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            xml_path = tmp_path / "KindleSyncMetadataCache.xml"
            content_dir = tmp_path / "My Kindle Content"
            content_dir.mkdir()
            (content_dir / "B0PC000003.kfx").write_bytes(b"dummy")
            xml_content = """<?xml version="1.0" encoding="UTF-8"?>
<response>
  <add_update_list>
    <meta_data>
      <ASIN>B0PC000001</ASIN>
      <title>サンプル本</title>
      <cde_contenttype>EBSP</cde_contenttype>
      <origins><origin><type>Sample</type></origin></origins>
    </meta_data>
    <meta_data>
      <ASIN>B0PC000003</ASIN>
      <title>購入本</title>
      <cde_contenttype>EBOK</cde_contenttype>
      <origins><origin><type>Purchase</type></origin></origins>
    </meta_data>
  </add_update_list>
</response>
"""
            xml_path.write_text(xml_content, encoding="utf-8")
            books, _ = lister.parse_kindle_for_pc(
                xml_path=xml_path, content_dir=content_dir, mode="books"
            )
            self.assertEqual(len(books), 1)
            self.assertEqual(books[0].asin, "B0PC000003")
            self.assertTrue(books[0].downloaded)
            self.assertEqual(books[0].source, "kindle_for_pc_books")

    def test_cli_books_demo_csv_html_and_only_purchased(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_path = Path(tmp)
            self.assertEqual(lister.main(["--books", "--demo", "--out-dir", tmp]), 0)
            csv_path = tmp_path / "kindle_books.csv"
            html_path = tmp_path / "kindle_books.html"
            self.assertTrue(csv_path.is_file())
            self.assertTrue(html_path.is_file())
            self.assertTrue(csv_path.read_bytes().startswith(b"\xef\xbb\xbf"))

            with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
                rows = list(csv.reader(f))
            self.assertEqual(rows[0], lister.BOOKS_CSV_HEADERS)
            # デモ8件中サンプル1件が除外されて7件
            self.assertEqual(len(rows) - 1, 7)

            html_text = html_path.read_text(encoding="utf-8")
            for token in (
                "Kindle 所有本一覧",
                'id="statTotal">7</div>',
                'id="statPurchased">4</div>',
                'id="statBorrowedKu">2</div>',
                'id="statOtherOrigin">1</div>',
                'id="statRead">4</div>',
                "originSelect",
                "readSelect",
            ):
                self.assertIn(token, html_text)

            marker = '<script id="kindle-books-data" type="application/json">'
            start = html_text.index(marker) + len(marker)
            end = html_text.index("</script>", start)
            parsed = json.loads(html_text[start:end])
            self.assertEqual(len(parsed["books"]), 7)

            js_start = html_text.index("<script>", end) + len("<script>")
            js_end = html_text.index("</script>", js_start)
            js_code = html_text[js_start:js_end]
            self.assertIn('rows.join("\\r\\n")', js_code)
            self.assertIn('const bom = "\\uFEFF";', js_code)
            if shutil.which("node"):
                js_path = tmp_path / "books_inline.js"
                js_path.write_text(js_code, encoding="utf-8")
                res = subprocess.run(
                    ["node", "--check", str(js_path)],
                    capture_output=True,
                    text=True,
                )
                self.assertEqual(res.returncode, 0, msg=res.stderr)

            # --only-purchased: 4件
            self.assertEqual(
                lister.main(["--books", "--demo", "--only-purchased", "--out-dir", tmp, "--csv-name", "purchased.csv"]),
                0,
            )
            with (tmp_path / "purchased.csv").open("r", encoding="utf-8-sig", newline="") as f:
                p_rows = list(csv.reader(f))
            self.assertEqual(len(p_rows) - 1, 4)


if __name__ == "__main__":
    unittest.main()
