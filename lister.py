#!/usr/bin/env python3
"""
kindle_samples/lister.py
========================
Kindle で取得したサンプルを一覧化し、ダウンロード済み／未ダウンロードの区別、
50%ポイント還元対象、セール対象（割引率・参考価格）をパッと判別できる
CSV (Excel対応 UTF-8 BOM) および 検索・フィルタ可能な単一 HTML を生成する CLI ツール。

依存ライブラリ: Python 標準ライブラリのみ
"""

from __future__ import annotations

import argparse
import csv
import glob
import html
import json
import os
import re
import subprocess
import sys
import webbrowser
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
JS_SCRIPT_PATH = SCRIPT_DIR / "extract_kindle_samples.js"
BOOKS_JS_SCRIPT_PATH = SCRIPT_DIR / "extract_kindle_books.js"
POINTS_JS_PATH = SCRIPT_DIR / "fetch_kindle_points.js"
DEFAULT_OUT_DIR = SCRIPT_DIR / "output"
POINTS_CACHE_FILENAME = "kindle_points_cache.json"
DEFAULT_POINT_THRESHOLD = 45
DEFAULT_SALE_THRESHOLD = 20
MYCD_URL = "https://www.amazon.co.jp/hz/mycd/digital-console/contentlist/booksAll/dateDsc/"
AMAZON_HOME_URL = "https://www.amazon.co.jp/"

EBOOK_EXTENSIONS = {".azw", ".azw3", ".azw4", ".kfx", ".mobi", ".prc"}
ASIN_RE = re.compile(r"(?<![A-Z0-9])(B0[A-Z0-9]{8}|[A-Z0-9]{10})(?![A-Z0-9])")

CSV_HEADERS = [
    "タイトル",
    "著者",
    "50%還元対象",
    "セール対象",
    "セール内容",
    "割引率(%)",
    "ポイント還元率(%)",
    "獲得ポイント",
    "通常価格",
    "Kindle価格",
    "実質価格",
    "Kindle+",
    "ダウンロード状況",
    "配信済み端末",
    "取得日",
    "ASIN",
    "Amazon商品ページ",
    "既読状況",
    "確認日時",
    "表紙画像URL",
]

BOOKS_CSV_HEADERS = [
    "タイトル",
    "著者",
    "取得区分",
    "元区分(originType)",
    "既読状況",
    "ダウンロード状況",
    "配信済み端末",
    "取得日",
    "ASIN",
    "Amazon商品ページ",
    "表紙画像URL",
]

ORIGIN_TYPE_LABELS = {
    "purchase": "購入済み",
    "ku": "Kindle+",
    "kindleunlimited": "Kindle+",
    "koll": "Kindle+",
    "prime": "Prime Reading",
    "freetrial": "無料体験",
    "publiclibrarylending": "レンタル・貸出",
    "personallending": "レンタル・貸出",
    "rental": "レンタル",
    "comicsunlimited": "コミック読み放題",
    "comixology": "コミック読み放題",
    "deviceregistration": "端末特典",
    "pottermore": "外部連携",
    "sample": "サンプル",
}


def _origin_type_label(raw: str) -> str:
    s = (raw or "").strip()
    if not s:
        return "不明"
    return ORIGIN_TYPE_LABELS.get(s.lower(), s)


@dataclass
class KindleSample:
    asin: str
    title: str
    authors: list[str] = field(default_factory=list)
    acquired_date: str = ""
    acquired_timestamp: int = 0
    downloaded: bool = False
    downloaded_devices: list[str] = field(default_factory=list)
    read_status: str = ""
    amazon_url: str = ""
    cover_url: str = ""
    origin_type: str = ""
    source: str = ""
    list_price_yen: int | None = None
    price_yen: int | None = None
    discount_rate: int | None = None
    is_on_sale: bool = False
    sale_label: str = ""
    points: int | None = None
    point_rate: int | None = None
    effective_price: int | None = None
    is_high_point: bool = False
    is_ku: bool = False
    points_checked_at: str = ""
    points_status: str = ""


def _safe_json_for_html(data: Any) -> str:
    """<script> タグ内に安全に埋め込める JSON 文字列を返す。"""
    text = json.dumps(data, ensure_ascii=False)
    return (
        text.replace("<", "\\u003c")
        .replace(">", "\\u003e")
        .replace("&", "\\u0026")
        .replace("\u2028", "\\u2028")
        .replace("\u2029", "\\u2029")
    )


def _to_optional_int(value: Any) -> int | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(round(value))
    if isinstance(value, str):
        s = value.strip().replace(",", "")
        if not s:
            return None
        try:
            return int(round(float(s)))
        except ValueError:
            return None
    return None


def _normalize_authors(raw: Any) -> list[str]:
    if raw is None:
        return []
    result: list[str] = []
    if isinstance(raw, list):
        for entry in raw:
            if isinstance(entry, str):
                name = html.unescape(entry.strip())
                if name:
                    result.append(name)
            elif isinstance(entry, dict):
                for key in ("name", "author", "displayName", "authorName"):
                    val = entry.get(key)
                    if isinstance(val, str) and val.strip():
                        result.append(html.unescape(val.strip()))
                        break
    elif isinstance(raw, str):
        text = html.unescape(raw.strip())
        if not text:
            return []
        if ":" in text and "," not in text:
            parts = text.split(":")
        elif ";" in text:
            parts = text.split(";")
        else:
            parts = [text]
        for part in parts:
            name = part.strip()
            if name:
                result.append(name)
    seen: set[str] = set()
    deduped: list[str] = []
    for name in result:
        if name not in seen:
            seen.add(name)
            deduped.append(name)
    return deduped


def _timestamp_to_date_str(ts_ms: int) -> str:
    try:
        dt = datetime.fromtimestamp(ts_ms / 1000.0, tz=timezone.utc).astimezone()
        return dt.strftime("%Y-%m-%d")
    except (OSError, OverflowError, ValueError):
        return ""


def _parse_date(raw_time: Any = None, raw_date: Any = None) -> tuple[str, int]:
    """UNIX ms/sec や各種日付文字列から (YYYY-MM-DD, unix_ms) を返す。"""
    for candidate in (raw_time, raw_date):
        if isinstance(candidate, bool) or candidate is None:
            continue
        if isinstance(candidate, (int, float)):
            if candidate <= 0:
                continue
            ts_ms = int(candidate if candidate > 1_000_000_000_000 else candidate * 1000)
            return _timestamp_to_date_str(ts_ms), ts_ms
        if isinstance(candidate, str) and candidate.strip().isdigit():
            num = int(candidate.strip())
            if num > 0:
                ts_ms = num if num > 1_000_000_000_000 else num * 1000
                return _timestamp_to_date_str(ts_ms), ts_ms

    for candidate in (raw_date, raw_time):
        if not isinstance(candidate, str):
            continue
        s = candidate.strip()
        if not s:
            continue

        m = re.search(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日", s)
        if m:
            y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
            try:
                dt = datetime(y, mo, d, tzinfo=timezone.utc)
                return f"{y:04d}-{mo:02d}-{d:02d}", int(dt.timestamp() * 1000)
            except ValueError:
                pass

        iso_candidate = s.replace("/", "-")
        m_iso = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", iso_candidate)
        if m_iso:
            y, mo, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
            try:
                if "T" in iso_candidate:
                    normalized = iso_candidate.replace("Z", "+00:00")
                    if re.search(r"[+-]\d{4}$", normalized):
                        normalized = normalized[:-2] + ":" + normalized[-2:]
                    dt = datetime.fromisoformat(normalized)
                    if dt.tzinfo is None:
                        dt = dt.replace(tzinfo=timezone.utc)
                    return f"{y:04d}-{mo:02d}-{d:02d}", int(dt.timestamp() * 1000)
                dt = datetime(y, mo, d, tzinfo=timezone.utc)
                return f"{y:04d}-{mo:02d}-{d:02d}", int(dt.timestamp() * 1000)
            except ValueError:
                pass

        for fmt in ("%B %d, %Y", "%b %d, %Y", "%d %B %Y", "%d %b %Y"):
            try:
                dt = datetime.strptime(s, fmt).replace(tzinfo=timezone.utc)
                return dt.strftime("%Y-%m-%d"), int(dt.timestamp() * 1000)
            except ValueError:
                continue

    return "", 0


def _build_device_map(devices: list[dict[str, Any]]) -> tuple[dict[str, str], set[str]]:
    """端末一覧から (serial -> display_name, Kindle端末表示名の集合) を返す。"""
    best_by_serial: dict[str, tuple[int, str, bool]] = {}

    for dev in devices:
        if not isinstance(dev, dict):
            continue
        serial = str(
            dev.get("deviceSerialNumber")
            or dev.get("serialNumber")
            or dev.get("fsn")
            or ""
        ).strip()
        if not serial:
            continue

        family = str(dev.get("deviceFamily") or "").strip().upper()
        is_kindle = (not family) or ("KINDLE" in family)

        display_name = ""
        for key in ("deviceAccountName", "deviceName", "deviceType"):
            val = dev.get(key)
            if isinstance(val, str) and val.strip():
                display_name = val.strip()
                break
        if not display_name:
            display_name = f"端末 ({serial[-4:]})"

        has_null = "null" in display_name.lower()
        score = (10 if is_kindle else 0) + (0 if has_null else 5)

        prev = best_by_serial.get(serial)
        if prev is None or score > prev[0]:
            best_by_serial[serial] = (score, display_name, is_kindle)

    name_counts: dict[str, int] = {}
    for _, display_name, _ in best_by_serial.values():
        name_counts[display_name] = name_counts.get(display_name, 0) + 1

    device_map: dict[str, str] = {}
    kindle_device_names: set[str] = set()
    for serial, (_, display_name, is_kindle) in best_by_serial.items():
        if name_counts.get(display_name, 0) > 1 and len(serial) >= 4:
            resolved = f"{display_name} ({serial[-4:]})"
        else:
            resolved = display_name
        device_map[serial] = resolved
        if is_kindle:
            kindle_device_names.add(resolved)

    return device_map, kindle_device_names


def _extract_device_ids_from_field(raw: Any) -> list[str]:
    if raw is None:
        return []
    found: list[str] = []
    if isinstance(raw, dict):
        for key, val in raw.items():
            if val is None or val is False or val == 0 or val == "0" or val == "":
                continue
            key_str = str(key).strip()
            if key_str:
                found.append(key_str)
    elif isinstance(raw, list):
        for entry in raw:
            if isinstance(entry, str):
                s = entry.strip()
                if s:
                    found.append(s)
            elif isinstance(entry, dict):
                for k in ("deviceSerialNumber", "serialNumber", "deviceName", "deviceAccountName"):
                    v = entry.get(k)
                    if isinstance(v, str) and v.strip():
                        found.append(v.strip())
                        break
    elif isinstance(raw, str) and raw.strip():
        found.append(raw.strip())
    return found


def _normalize_read_status(raw: Any) -> str:
    if not isinstance(raw, str):
        return ""
    s = raw.strip()
    upper = s.upper()
    if upper == "UNKNOWN":
        return ""
    if upper == "READ":
        return "既読"
    if upper == "UNREAD":
        return "未読"
    return s


def parse_mycd_json(
    data: dict[str, Any],
    mode: str = "samples",
) -> tuple[list[KindleSample], list[str]]:
    """Amazon MYCD のエクスポート JSON をパースし、(一覧, 全端末名一覧) を返す。

    mode:
      - "samples": サンプルのみ抽出（従来互換）
      - "books": サンプルを除外し、所有本・貸出本を抽出
    """
    origin = str(data.get("origin") or "https://www.amazon.co.jp").rstrip("/")
    devices_raw = data.get("devices") if isinstance(data.get("devices"), list) else []
    device_map, kindle_device_names = _build_device_map(devices_raw)

    items = data.get("items")
    if not isinstance(items, list):
        nested = data.get("GetContentOwnershipData")
        if isinstance(nested, dict) and isinstance(nested.get("items"), list):
            items = nested["items"]
        else:
            items = []

    has_any_origin_type = any(
        isinstance(it, dict) and bool(it.get("originType") or it.get("origin_type"))
        for it in items
    )

    by_asin: dict[str, KindleSample] = {}
    all_device_names: set[str] = set(kindle_device_names)

    for item in items:
        if not isinstance(item, dict):
            continue

        origin_type = str(item.get("originType") or item.get("origin_type") or "").strip()
        is_sample_origin = "sample" in origin_type.lower()
        if mode == "books":
            if is_sample_origin:
                continue
        else:
            if has_any_origin_type and origin_type and not is_sample_origin:
                continue

        asin = str(item.get("asin") or item.get("ASIN") or "").strip()
        if not asin:
            continue

        title = html.unescape(str(item.get("title") or "").strip()) or f"(タイトル不明: {asin})"
        authors = _normalize_authors(item.get("authors") or item.get("author"))

        acquired_date, acquired_ts = _parse_date(
            raw_time=item.get("acquiredTime") or item.get("purchaseDate"),
            raw_date=item.get("acquiredDate"),
        )

        raw_dev_ids = _extract_device_ids_from_field(item.get("targetDevices"))
        raw_dev_ids.extend(_extract_device_ids_from_field(item.get("deliveredDevices")))

        resolved_devices: list[str] = []
        seen_dev: set[str] = set()
        for dev_id in raw_dev_ids:
            dev_name = device_map.get(dev_id, dev_id)
            if dev_name not in seen_dev:
                seen_dev.add(dev_name)
                resolved_devices.append(dev_name)
                all_device_names.add(dev_name)
        resolved_devices.sort()

        read_status = _normalize_read_status(item.get("readStatus"))
        cover_url = str(item.get("productImage") or item.get("coverUrl") or "").strip()
        amazon_url = f"{origin}/dp/{asin}"

        if asin in by_asin:
            existing = by_asin[asin]
            merged_devs = sorted(set(existing.downloaded_devices) | set(resolved_devices))
            existing.downloaded_devices = merged_devs
            existing.downloaded = len(merged_devs) > 0
            if not existing.authors and authors:
                existing.authors = authors
            if not existing.acquired_date and acquired_date:
                existing.acquired_date = acquired_date
                existing.acquired_timestamp = acquired_ts
            if not existing.cover_url and cover_url:
                existing.cover_url = cover_url
            if not existing.read_status and read_status:
                existing.read_status = read_status
            if existing.title.startswith("(タイトル不明:") and not title.startswith("(タイトル不明:"):
                existing.title = title
        else:
            by_asin[asin] = KindleSample(
                asin=asin,
                title=title,
                authors=authors,
                acquired_date=acquired_date,
                acquired_timestamp=acquired_ts,
                downloaded=len(resolved_devices) > 0,
                downloaded_devices=resolved_devices,
                read_status=read_status,
                amazon_url=amazon_url,
                cover_url=cover_url,
                origin_type=origin_type or ("Purchase" if mode == "books" else "Sample"),
                source="amazon_mycd_books" if mode == "books" else "amazon_mycd",
            )

    samples = sorted(
        by_asin.values(),
        key=lambda s: (-s.acquired_timestamp, s.title.casefold()),
    )
    return samples, sorted(all_device_names)


def _extract_points_items(data: Any) -> dict[str, dict[str, Any]]:
    result: dict[str, dict[str, Any]] = {}
    if not isinstance(data, dict):
        return result

    raw_items = data.get("items")
    if isinstance(raw_items, dict):
        for key, entry in raw_items.items():
            if not isinstance(entry, dict):
                continue
            asin = str(entry.get("asin") or key or "").strip().upper()
            if asin:
                result[asin] = dict(entry, asin=asin)
    elif isinstance(raw_items, list):
        for entry in raw_items:
            if not isinstance(entry, dict):
                continue
            asin = str(entry.get("asin") or "").strip().upper()
            if asin:
                result[asin] = dict(entry, asin=asin)
    else:
        for key, entry in data.items():
            if isinstance(entry, dict) and ASIN_RE.fullmatch(str(key).strip().upper()):
                asin = str(key).strip().upper()
                result[asin] = dict(entry, asin=asin)
    return result


def find_points_json_files(out_dir: Path) -> list[Path]:
    """自動検出された kindle_points*.json を更新日時昇順（古い→新しい）で返す。"""
    cache_resolved = (out_dir / POINTS_CACHE_FILENAME).resolve()
    candidates: list[Path] = []
    search_dirs = [Path.cwd(), SCRIPT_DIR, out_dir, Path.home() / "Downloads"]
    seen_paths: set[Path] = set()

    for base in search_dirs:
        if not base.is_dir():
            continue
        for match in glob.glob(str(base / "kindle_points*.json")):
            p = Path(match)
            if not p.is_file():
                continue
            resolved = p.resolve()
            if resolved == cache_resolved or resolved in seen_paths:
                continue
            seen_paths.add(resolved)
            candidates.append(p)

    candidates.sort(key=lambda p: p.stat().st_mtime)
    return candidates


def load_and_merge_points(
    points_paths: list[Path],
    cache_path: Path | None = None,
) -> dict[str, dict[str, Any]]:
    """キャッシュと指定ポイント JSON 群を読み込み、新しい値で上書きマージする。"""
    merged: dict[str, dict[str, Any]] = {}

    if cache_path is not None and cache_path.is_file():
        try:
            cache_data = json.loads(cache_path.read_text(encoding="utf-8"))
            merged.update(_extract_points_items(cache_data))
        except Exception as exc:
            print(f"警告: ポイントキャッシュ読み込みに失敗しました ({cache_path}): {exc}", file=sys.stderr)

    ordered_paths = [p for p in points_paths if p.is_file()]
    if len(ordered_paths) > 1:
        ordered_paths.sort(key=lambda p: p.stat().st_mtime)

    updated = False
    for path in ordered_paths:
        if cache_path is not None and path.resolve() == cache_path.resolve():
            continue
        try:
            raw = json.loads(path.read_text(encoding="utf-8"))
        except Exception as exc:
            print(f"警告: ポイント JSON 読み込みに失敗しました ({path}): {exc}", file=sys.stderr)
            continue
        items = _extract_points_items(raw)
        if items:
            merged.update(items)
            updated = True

    if updated and cache_path is not None:
        cache_path.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "schema_version": 1,
            "source": "kindle_points_cache",
            "updated_at": datetime.now(timezone.utc).isoformat(),
            "items": merged,
        }
        cache_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    return merged


def apply_points_to_samples(
    samples: list[KindleSample],
    points_map: dict[str, dict[str, Any]],
    threshold: int = DEFAULT_POINT_THRESHOLD,
    sale_threshold: int = DEFAULT_SALE_THRESHOLD,
) -> None:
    """ポイント還元・セールデータをサンプル一覧に反映する。"""
    for s in samples:
        info = points_map.get(s.asin.upper())
        if not info:
            continue

        list_price_yen = _to_optional_int(info.get("list_price_yen"))
        price_yen = _to_optional_int(info.get("price_yen"))
        discount_rate = _to_optional_int(info.get("discount_rate"))
        points = _to_optional_int(info.get("points"))
        point_rate = _to_optional_int(info.get("point_rate"))

        if (
            discount_rate is None
            and list_price_yen is not None
            and price_yen is not None
            and list_price_yen > price_yen
            and list_price_yen > 0
        ):
            discount_rate = int(round(((list_price_yen - price_yen) / list_price_yen) * 100))

        sale_label = str(info.get("sale_label") or "").strip()
        raw_is_on_sale = bool(info.get("is_on_sale"))
        # 旧スクリプトで常時表示バナー「期間限定キャンペーン」を誤検出したデータを除外
        if sale_label == "期間限定キャンペーン" and (
            discount_rate is None or discount_rate < sale_threshold
        ):
            raw_is_on_sale = False
            sale_label = ""

        is_on_sale = raw_is_on_sale or (
            discount_rate is not None and discount_rate >= sale_threshold
        )
        if not sale_label and is_on_sale and discount_rate is not None and discount_rate > 0:
            sale_label = f"{discount_rate}% OFF"

        if point_rate is None and points is not None and price_yen is not None and price_yen > 0:
            point_rate = int(round((points / price_yen) * 100))

        effective_price: int | None = None
        if price_yen is not None and points is not None:
            effective_price = max(price_yen - points, 0)

        s.list_price_yen = list_price_yen
        s.price_yen = price_yen
        s.discount_rate = discount_rate
        s.is_on_sale = is_on_sale
        s.sale_label = sale_label
        s.points = points
        s.point_rate = point_rate
        s.effective_price = effective_price
        s.is_high_point = point_rate is not None and point_rate >= threshold
        s.is_ku = bool(info.get("is_kindle_plus") or info.get("is_ku"))
        s.points_checked_at = str(info.get("checked_at") or "").strip()
        s.points_status = str(info.get("status") or "ok").strip()


def _find_kindle_pc_xml() -> Path | None:
    local_app_data = os.environ.get("LOCALAPPDATA")
    if not local_app_data:
        return None
    candidates: list[Path] = [
        Path(local_app_data) / "Amazon" / "Kindle" / "Cache" / "KindleSyncMetadataCache.xml"
    ]
    pattern = str(
        Path(local_app_data)
        / "Packages"
        / "AMZNKindle.AmazonKindleReadingApp_*"
        / "LocalState"
        / "Classic"
        / "Data"
        / "Cache"
        / "KindleSyncMetadataCache.xml"
    )
    for match in sorted(glob.glob(pattern)):
        candidates.append(Path(match))
    for path in candidates:
        if path.is_file():
            return path
    return None


def _find_kindle_pc_content_dir() -> Path | None:
    candidates: list[Path] = [
        Path.home() / "Documents" / "My Kindle Content",
    ]
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        candidates.append(Path(local_app_data) / "Amazon" / "Kindle" / "My Kindle Content")
    for path in candidates:
        if path.is_dir():
            return path
    return None


def _scan_downloaded_asins(content_dir: Path) -> set[str]:
    downloaded: set[str] = set()
    if not content_dir.is_dir():
        return downloaded
    for _, dirs, files in os.walk(content_dir):
        for dname in dirs:
            if "_EBSP" in dname.upper():
                for m in ASIN_RE.findall(dname.upper()):
                    downloaded.add(m)
        for fname in files:
            ext = Path(fname).suffix.lower()
            if ext in EBOOK_EXTENSIONS or "_EBSP" in fname.upper():
                for m in ASIN_RE.findall(fname.upper()):
                    downloaded.add(m)
    return downloaded


def parse_kindle_for_pc(
    xml_path: Path | None = None,
    content_dir: Path | None = None,
    origin: str = "https://www.amazon.co.jp",
    mode: str = "samples",
) -> tuple[list[KindleSample], list[str]]:
    """Kindle for PC のローカルキャッシュ XML とコンテンツフォルダを解析する。"""
    resolved_xml = xml_path or _find_kindle_pc_xml()
    if resolved_xml is None or not resolved_xml.is_file():
        raise FileNotFoundError(
            "KindleSyncMetadataCache.xml が見つかりません。"
            "Kindle for PC をインストールして同期するか、--xml-path で場所を指定してください。"
        )

    resolved_content = content_dir or _find_kindle_pc_content_dir()
    downloaded_asins = (
        _scan_downloaded_asins(resolved_content) if resolved_content else set()
    )

    tree = ET.parse(resolved_xml)
    root = tree.getroot()

    by_asin: dict[str, KindleSample] = {}
    device_label = "Kindle for PC"

    for meta in root.iter("meta_data"):
        cde_type = (meta.findtext("cde_contenttype") or "").strip().upper()
        origin_types = [
            (el.text or "").strip()
            for el in meta.findall(".//origins/origin/type")
            if (el.text or "").strip()
        ]
        is_sample = cde_type == "EBSP" or any(
            "sample" in ot.lower() for ot in origin_types
        )
        if mode == "books":
            if is_sample:
                continue
        else:
            if not is_sample:
                continue

        asin = (meta.findtext("ASIN") or "").strip().upper()
        if not asin:
            continue

        title = html.unescape((meta.findtext("title") or "").strip()) or f"(タイトル不明: {asin})"
        authors = [
            html.unescape((el.text or "").strip())
            for el in meta.findall("./authors/author")
            if (el.text or "").strip()
        ]
        purchase_date_raw = (meta.findtext("purchase_date") or "").strip()
        pub_date_raw = (meta.findtext("publication_date") or "").strip()
        acquired_date, acquired_ts = _parse_date(raw_date=purchase_date_raw or pub_date_raw)

        is_downloaded = asin in downloaded_asins
        origin_type_val = origin_types[0] if origin_types else ("Purchase" if mode == "books" else "Sample")
        by_asin[asin] = KindleSample(
            asin=asin,
            title=title,
            authors=authors,
            acquired_date=acquired_date,
            acquired_timestamp=acquired_ts,
            downloaded=is_downloaded,
            downloaded_devices=[device_label] if is_downloaded else [],
            read_status="",
            amazon_url=f"{origin.rstrip('/')}/dp/{asin}",
            cover_url="",
            origin_type=origin_type_val,
            source="kindle_for_pc_books" if mode == "books" else "kindle_for_pc",
        )

    samples = sorted(
        by_asin.values(),
        key=lambda s: (-s.acquired_timestamp, s.title.casefold()),
    )
    return samples, [device_label]


def build_demo_data() -> dict[str, Any]:
    """動作確認用のリアルな日本語ダミーデータを返す。"""
    devices = [
        {"deviceSerialNumber": "DEV_IPHONE_16P_0001", "deviceAccountName": "iPhone 16 Pro"},
        {"deviceSerialNumber": "DEV_IPAD_AIR_0002", "deviceAccountName": "iPad Air"},
        {"deviceSerialNumber": "DEV_KINDLE_PW_0003", "deviceAccountName": "Kindle Paperwhite"},
    ]
    items = [
        {
            "asin": "B0DEMO0001",
            "title": "ソフトウェアアーキテクチャの基礎 ―エンジニアリングに基づく体系的アプローチ",
            "authors": ["Mark Richards", "Neal Ford"],
            "acquiredDate": "2026年12月20日",
            "originType": "Sample",
            "targetDevices": {"DEV_IPAD_AIR_0002": 1, "DEV_IPHONE_16P_0001": 1},
            "readStatus": "UNREAD",
        },
        {
            "asin": "B0DEMO0002",
            "title": "世界一流エンジニアの思考法",
            "authors": ["牛尾 剛"],
            "acquiredDate": "2026年12月15日",
            "originType": "Sample",
            "targetDevices": {"DEV_IPHONE_16P_0001": 1},
            "readStatus": "READ",
        },
        {
            "asin": "B0DEMO0003",
            "title": "生成AI時代の設計入門",
            "authors": ["佐藤 健一"],
            "acquiredDate": "2026年12月10日",
            "originType": "Sample",
            "targetDevices": {},
            "readStatus": "UNREAD",
        },
        {
            "asin": "B0DEMO0004",
            "title": "システム設計の面接試験",
            "authors": ["Alex Xu"],
            "acquiredDate": "2026年11月28日",
            "originType": "Sample",
            "targetDevices": {"DEV_IPAD_AIR_0002": 1},
            "readStatus": "UNREAD",
        },
        {
            "asin": "B0DEMO0005",
            "title": "達人プログラマー 第2版",
            "authors": ["David Thomas", "Andrew Hunt"],
            "acquiredDate": "2026年11月18日",
            "originType": "Sample",
            "targetDevices": {"DEV_KINDLE_PW_0003": 1, "DEV_IPAD_AIR_0002": 1},
            "readStatus": "READ",
        },
        {
            "asin": "B0DEMO0006",
            "title": "データ指向アプリケーションデザイン",
            "authors": ["Martin Kleppmann"],
            "acquiredDate": "2026年11月02日",
            "originType": "Sample",
            "targetDevices": {},
            "readStatus": "UNREAD",
        },
        {
            "asin": "B0DEMO0007",
            "title": "イシューからはじめよ 改訂版",
            "authors": ["安宅 和人"],
            "acquiredDate": "2026年10月25日",
            "originType": "Sample",
            "targetDevices": {"DEV_IPHONE_16P_0001": 1},
            "readStatus": "READ",
        },
        {
            "asin": "B0DEMO0008",
            "title": "Python実践レシピ",
            "authors": ["鈴木 たかのり"],
            "acquiredDate": "2026年10月14日",
            "originType": "Sample",
            "targetDevices": {"DEV_IPAD_AIR_0002": 1},
            "readStatus": "UNREAD",
        },
        {
            "asin": "B0DEMO0009",
            "title": "量子コンピュータがわかる本",
            "authors": ["高橋 誠"],
            "acquiredDate": "2026年09月30日",
            "originType": "Sample",
            "targetDevices": {},
            "readStatus": "UNREAD",
        },
        {
            "asin": "B0DEMO0010",
            "title": "LeanとDevOpsの科学",
            "authors": ["Nicole Forsgren", "Jez Humble", "Gene Kim"],
            "acquiredDate": "2026年09月12日",
            "originType": "Sample",
            "targetDevices": {"DEV_KINDLE_PW_0003": 1},
            "readStatus": "UNREAD",
        },
        {
            "asin": "B0DEMO0011",
            "title": "思考の整理学",
            "authors": ["外山 滋比古"],
            "acquiredDate": "2026年08月29日",
            "originType": "Sample",
            "targetDevices": {"DEV_IPHONE_16P_0001": 1, "DEV_KINDLE_PW_0003": 1},
            "readStatus": "READ",
        },
        {
            "asin": "B0DEMO0012",
            "title": "入門 監視 ―モダンなモニタリングのためのデザインパターン",
            "authors": ["Mike Julian"],
            "acquiredDate": "2026年08月05日",
            "originType": "Sample",
            "targetDevices": {},
            "readStatus": "UNREAD",
        },
    ]
    return {
        "schema_version": 1,
        "source": "demo",
        "exported_at": datetime.now(timezone.utc).isoformat(),
        "origin": "https://www.amazon.co.jp",
        "devices": devices,
        "total_count": len(items),
        "items": items,
    }


def build_demo_points() -> dict[str, dict[str, Any]]:
    """デモデータ用のポイント還元＋セールマップを返す。"""
    now = datetime.now(timezone.utc).isoformat()
    return {
        # ダブルお得（30% OFF セール + 50%還元）
        "B0DEMO0001": {
            "asin": "B0DEMO0001", "list_price_yen": 4400, "price_yen": 3080,
            "discount_rate": 30, "is_on_sale": True, "sale_label": "期間限定セール (30% OFF)",
            "points": 1540, "point_rate": 50, "is_ku": False, "checked_at": now, "status": "ok",
        },
        # タイムセール 35% OFF + 30%還元
        "B0DEMO0002": {
            "asin": "B0DEMO0002", "list_price_yen": 1782, "price_yen": 1158,
            "discount_rate": 35, "is_on_sale": True, "sale_label": "タイムセール (35% OFF)",
            "points": 347, "point_rate": 30, "is_ku": False, "checked_at": now, "status": "ok",
        },
        # 49%ポイント還元
        "B0DEMO0003": {
            "asin": "B0DEMO0003", "list_price_yen": None, "price_yen": 2420,
            "discount_rate": None, "is_on_sale": False, "sale_label": "",
            "points": 1186, "point_rate": 49, "is_ku": False, "checked_at": now, "status": "ok",
        },
        # 50% OFF セール（通常ポイント1%）
        "B0DEMO0004": {
            "asin": "B0DEMO0004", "list_price_yen": 3300, "price_yen": 1650,
            "discount_rate": 50, "is_on_sale": True, "sale_label": "日替わりセール (50% OFF)",
            "points": 17, "point_rate": 1, "is_ku": False, "checked_at": now, "status": "ok",
        },
        # 50%ポイント還元
        "B0DEMO0005": {
            "asin": "B0DEMO0005", "list_price_yen": None, "price_yen": 3960,
            "discount_rate": None, "is_on_sale": False, "sale_label": "",
            "points": 1980, "point_rate": 50, "is_ku": False, "checked_at": now, "status": "ok",
        },
        # 20%還元
        "B0DEMO0006": {
            "asin": "B0DEMO0006", "list_price_yen": None, "price_yen": 5060,
            "discount_rate": None, "is_on_sale": False, "sale_label": "",
            "points": 1012, "point_rate": 20, "is_ku": False, "checked_at": now, "status": "ok",
        },
        # KU読み放題
        "B0DEMO0007": {
            "asin": "B0DEMO0007", "list_price_yen": None, "price_yen": 1980,
            "discount_rate": None, "is_on_sale": False, "sale_label": "",
            "points": 20, "point_rate": 1, "is_ku": True, "checked_at": now, "status": "ok",
        },
        # 50%ポイント還元
        "B0DEMO0008": {
            "asin": "B0DEMO0008", "list_price_yen": None, "price_yen": 3520,
            "discount_rate": None, "is_on_sale": False, "sale_label": "",
            "points": 1760, "point_rate": 50, "is_ku": False, "checked_at": now, "status": "ok",
        },
        # KU読み放題 + ポイント0%
        "B0DEMO0010": {
            "asin": "B0DEMO0010", "list_price_yen": None, "price_yen": 2640,
            "discount_rate": None, "is_on_sale": False, "sale_label": "",
            "points": 0, "point_rate": 0, "is_ku": True, "checked_at": now, "status": "ok",
        },
    }


def build_demo_books_data() -> dict[str, Any]:
    """所有本モード動作確認用のダミーデータを返す。"""
    devices = [
        {"deviceSerialNumber": "DEV_IPHONE_16P_0001", "deviceAccountName": "iPhone 16 Pro"},
        {"deviceSerialNumber": "DEV_IPAD_AIR_0002", "deviceAccountName": "iPad Air"},
        {"deviceSerialNumber": "DEV_KINDLE_PW_0003", "deviceAccountName": "Kindle Paperwhite"},
    ]
    items = [
        {
            "asin": "B0BOOK0001",
            "title": "リーダブルコード ―より良いコードを書くためのシンプルで実践的なテクニック",
            "authors": ["Dustin Boswell", "Trevor Foucher"],
            "acquiredDate": "2026年12月20日",
            "originType": "Purchase",
            "targetDevices": {"DEV_IPAD_AIR_0002": 1, "DEV_IPHONE_16P_0001": 1},
            "readStatus": "READ",
        },
        {
            "asin": "B0BOOK0002",
            "title": "イシューからはじめよ 改訂版",
            "authors": ["安宅 和人"],
            "acquiredDate": "2026年12月12日",
            "originType": "Purchase",
            "targetDevices": {"DEV_IPHONE_16P_0001": 1},
            "readStatus": "READ",
        },
        {
            "asin": "B0BOOK0003",
            "title": "反応しない練習",
            "authors": ["草薙 龍瞬"],
            "acquiredDate": "2026年11月30日",
            "originType": "KindleUnlimited",
            "targetDevices": {"DEV_IPAD_AIR_0002": 1},
            "readStatus": "UNREAD",
        },
        {
            "asin": "B0BOOK0004",
            "title": "ゼロ秒思考 頭がよくなる世界一シンプルなトレーニング",
            "authors": ["赤羽 雄二"],
            "acquiredDate": "2026年11月10日",
            "originType": "Prime",
            "targetDevices": {"DEV_KINDLE_PW_0003": 1},
            "readStatus": "UNREAD",
        },
        {
            "asin": "B0BOOK0005",
            "title": "データ指向アプリケーションデザイン",
            "authors": ["Martin Kleppmann"],
            "acquiredDate": "2026年10月18日",
            "originType": "Purchase",
            "targetDevices": {},
            "readStatus": "UNREAD",
        },
        {
            "asin": "B0BOOK0006",
            "title": "地図から読む歴史 (講談社学術文庫)",
            "authors": ["宮崎 正勝"],
            "acquiredDate": "2026年09月25日",
            "originType": "KindleUnlimited",
            "targetDevices": {"DEV_IPHONE_16P_0001": 1},
            "readStatus": "READ",
        },
        {
            "asin": "B0BOOK0007",
            "title": "思考の整理学",
            "authors": ["外山 滋比古"],
            "acquiredDate": "2026年08月14日",
            "originType": "Purchase",
            "targetDevices": {"DEV_KINDLE_PW_0003": 1, "DEV_IPAD_AIR_0002": 1},
            "readStatus": "READ",
        },
        {
            "asin": "B0BOOK0008",
            "title": "サンプルは除外されるべき本",
            "authors": ["テスト"],
            "acquiredDate": "2026年08月01日",
            "originType": "Sample",
            "targetDevices": {},
            "readStatus": "UNREAD",
        },
    ]
    return {
        "schema_version": 1,
        "source": "demo_books",
        "exported_at": datetime.now(timezone.utc).isoformat(),
        "origin": "https://www.amazon.co.jp",
        "devices": devices,
        "total_count": len(items),
        "items": items,
    }


def write_csv(samples: list[KindleSample], path: Path, mode: str = "samples") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        if mode == "books":
            writer.writerow(BOOKS_CSV_HEADERS)
            for s in samples:
                writer.writerow([
                    s.title,
                    " / ".join(s.authors),
                    _origin_type_label(s.origin_type),
                    s.origin_type,
                    s.read_status,
                    "ダウンロード済み" if s.downloaded else "未ダウンロード",
                    " / ".join(s.downloaded_devices),
                    s.acquired_date,
                    s.asin,
                    s.amazon_url,
                    s.cover_url,
                ])
            return
        writer.writerow(CSV_HEADERS)
        for s in samples:
            writer.writerow([
                s.title,
                " / ".join(s.authors),
                "対象" if s.is_high_point else "",
                "対象" if s.is_on_sale else "",
                s.sale_label,
                "" if s.discount_rate is None else s.discount_rate,
                "" if s.point_rate is None else s.point_rate,
                "" if s.points is None else s.points,
                "" if s.list_price_yen is None else s.list_price_yen,
                "" if s.price_yen is None else s.price_yen,
                "" if s.effective_price is None else s.effective_price,
                "対象" if s.is_ku else "",
                "ダウンロード済み" if s.downloaded else "未ダウンロード",
                " / ".join(s.downloaded_devices),
                s.acquired_date,
                s.asin,
                s.amazon_url,
                s.read_status,
                s.points_checked_at,
                s.cover_url,
            ])


def _load_points_js_template() -> str:
    if POINTS_JS_PATH.is_file():
        return POINTS_JS_PATH.read_text(encoding="utf-8")
    return ""


def _build_points_js_with_asins(asins: list[str], max_count: int, concurrency: int = 4) -> str:
    template = _load_points_js_template()
    if not template:
        raise FileNotFoundError(f"ポイント・セール取得 JS が見つかりません: {POINTS_JS_PATH}")
    asins_json = json.dumps(asins, ensure_ascii=False)
    safe_concurrency = max(1, int(concurrency))
    code = template.replace("const TARGET_ASINS = [];", f"const TARGET_ASINS = {asins_json};", 1)
    code = code.replace("const MAX_COUNT = 100;", f"const MAX_COUNT = {max_count};", 1)
    code = code.replace("const CONCURRENCY = 4;", f"const CONCURRENCY = {safe_concurrency};", 1)
    return code


def _render_html(
    samples: list[KindleSample],
    all_devices: list[str],
    meta: dict[str, Any],
) -> str:
    threshold = int(meta.get("point_threshold") or DEFAULT_POINT_THRESHOLD)
    sale_threshold = int(meta.get("sale_threshold") or DEFAULT_SALE_THRESHOLD)
    points_js_template = _load_points_js_template()

    payload = {
        "meta": meta,
        "devices": all_devices,
        "threshold": threshold,
        "saleThreshold": sale_threshold,
        "samples": [
            {
                "asin": s.asin,
                "title": s.title,
                "authors": s.authors,
                "authorsText": " / ".join(s.authors),
                "acquiredDate": s.acquired_date,
                "acquiredTimestamp": s.acquired_timestamp,
                "downloaded": s.downloaded,
                "devices": s.downloaded_devices,
                "devicesText": " / ".join(s.downloaded_devices),
                "readStatus": s.read_status,
                "amazonUrl": s.amazon_url,
                "coverUrl": s.cover_url,
                "originType": s.origin_type,
                "source": s.source,
                "listPriceYen": s.list_price_yen,
                "priceYen": s.price_yen,
                "discountRate": s.discount_rate,
                "isOnSale": s.is_on_sale,
                "saleLabel": s.sale_label,
                "points": s.points,
                "pointRate": s.point_rate,
                "effectivePrice": s.effective_price,
                "isHighPoint": s.is_high_point,
                "isKu": s.is_ku,
                "pointsCheckedAt": s.points_checked_at,
                "pointsStatus": s.points_status,
            }
            for s in samples
        ],
    }
    embedded_json = _safe_json_for_html(payload)
    embedded_points_js = _safe_json_for_html(points_js_template)

    total_count = len(samples)
    high_point_count = sum(1 for s in samples if s.is_high_point)
    sale_count = sum(1 for s in samples if s.is_on_sale)
    ku_count = sum(1 for s in samples if s.is_ku)
    points_checked_count = sum(1 for s in samples if s.points_checked_at)
    points_checked_rate = (
        round((points_checked_count / total_count) * 100) if total_count > 0 else 0
    )
    downloaded_count = sum(1 for s in samples if s.downloaded)
    downloaded_rate = (
        round((downloaded_count / total_count) * 100) if total_count > 0 else 0
    )

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Kindle サンプル一覧（50%ポイント還元・セールチェック対応）</title>
  <style>
    :root {{
      --bg: #f5f7fb;
      --surface: #ffffff;
      --surface-subtle: #f0f3f9;
      --text: #1b2430;
      --text-muted: #5f6c7b;
      --border: #dfe5ef;
      --accent: #ff9900;
      --accent-dark: #c97300;
      --accent-soft: #fff4e0;
      --fire: #d9480f;
      --fire-bg: #fff4ee;
      --fire-border: #fd7e14;
      --sale: #c2255c;
      --sale-bg: #fff0f6;
      --sale-border: #e64980;
      --mid-pt: #364fc7;
      --mid-pt-bg: #edf2ff;
      --ku: #0c8599;
      --ku-bg: #e3fafc;
      --ok: #0d7a52;
      --ok-soft: #e6f6ef;
      --pending: #6b7280;
      --pending-soft: #eef0f4;
      --shadow: 0 1px 3px rgba(16, 24, 40, 0.06), 0 4px 14px rgba(16, 24, 40, 0.04);
      --radius: 14px;
    }}
    * {{ box-sizing: border-box; }}
    html, body {{
      margin: 0;
      padding: 0;
      background: var(--bg);
      color: var(--text);
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Hiragino Kaku Gothic ProN", "Hiragino Sans", "Yu Gothic UI", "Meiryo", sans-serif;
      line-height: 1.5;
    }}
    .container {{
      max-width: 1340px;
      margin: 0 auto;
      padding: 24px 20px 56px;
    }}
    header {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 20px;
    }}
    .title-group h1 {{
      margin: 0;
      font-size: 1.5rem;
      font-weight: 700;
      letter-spacing: -0.02em;
      display: flex;
      align-items: center;
      gap: 10px;
    }}
    .badge-brand {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 34px;
      height: 34px;
      border-radius: 10px;
      background: linear-gradient(135deg, #232f3e, #37475a);
      color: #ff9900;
      font-weight: 800;
      font-size: 1.1rem;
    }}
    .meta-line {{
      margin: 4px 0 0;
      color: var(--text-muted);
      font-size: 0.85rem;
    }}
    .header-actions {{
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
    }}
    .summary-grid {{
      display: grid;
      grid-template-columns: repeat(6, minmax(0, 1fr));
      gap: 12px;
      margin-bottom: 18px;
    }}
    @media (max-width: 1120px) {{
      .summary-grid {{ grid-template-columns: repeat(3, minmax(0, 1fr)); }}
    }}
    @media (max-width: 620px) {{
      .summary-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
    }}
    .summary-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 15px 16px;
      box-shadow: var(--shadow);
      cursor: pointer;
      transition: transform 0.12s ease, border-color 0.12s ease, box-shadow 0.12s ease;
      text-align: left;
      width: 100%;
    }}
    .summary-card:hover {{
      transform: translateY(-1px);
      border-color: #c7d2e2;
    }}
    .summary-card.active {{
      border-color: var(--accent);
      box-shadow: 0 0 0 3px rgba(255, 153, 0, 0.2);
    }}
    .summary-card.fire {{
      background: linear-gradient(180deg, #fff8f3, #ffffff);
      border-color: #ffc8a2;
    }}
    .summary-card.fire .summary-label,
    .summary-card.fire .summary-value {{ color: var(--fire); }}
    .summary-card.fire.active {{
      border-color: var(--fire);
      box-shadow: 0 0 0 3px rgba(217, 72, 15, 0.18);
    }}
    .summary-card.sale {{
      background: linear-gradient(180deg, #fff3f8, #ffffff);
      border-color: #fcc2d7;
    }}
    .summary-card.sale .summary-label,
    .summary-card.sale .summary-value {{ color: var(--sale); }}
    .summary-card.sale.active {{
      border-color: var(--sale);
      box-shadow: 0 0 0 3px rgba(194, 37, 92, 0.18);
    }}
    .summary-card.ku {{
      background: linear-gradient(180deg, #effbfc, #ffffff);
      border-color: #99e9f2;
    }}
    .summary-card.ku .summary-label,
    .summary-card.ku .summary-value {{ color: var(--ku); }}
    .summary-card.ku.active {{
      border-color: var(--ku);
      box-shadow: 0 0 0 3px rgba(12, 133, 153, 0.18);
    }}
    .summary-card.ok .summary-value {{ color: var(--ok); }}
    .summary-label {{
      font-size: 0.78rem;
      color: var(--text-muted);
      font-weight: 700;
    }}
    .summary-value {{
      margin-top: 6px;
      font-size: 1.55rem;
      font-weight: 800;
      letter-spacing: -0.02em;
      color: var(--text);
    }}
    .summary-sub {{
      margin-top: 2px;
      font-size: 0.75rem;
      color: var(--text-muted);
    }}
    .toolbar {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 14px;
      box-shadow: var(--shadow);
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
      margin-bottom: 14px;
    }}
    .search-input {{
      flex: 1 1 220px;
      min-width: 170px;
      padding: 9px 12px;
      border: 1px solid var(--border);
      border-radius: 10px;
      font-size: 0.92rem;
      color: var(--text);
      background: var(--surface-subtle);
      outline: none;
    }}
    .search-input:focus {{
      background: #fff;
      border-color: var(--accent);
      box-shadow: 0 0 0 3px rgba(255, 153, 0, 0.15);
    }}
    .btn-group {{
      display: inline-flex;
      border: 1px solid var(--border);
      border-radius: 10px;
      overflow: hidden;
      background: var(--surface-subtle);
    }}
    .btn-tab {{
      border: 0;
      background: transparent;
      color: var(--text-muted);
      padding: 8px 11px;
      font-size: 0.82rem;
      font-weight: 600;
      cursor: pointer;
      white-space: nowrap;
    }}
    .btn-tab.active {{
      background: #232f3e;
      color: #fff;
    }}
    select.control {{
      padding: 8px 10px;
      border: 1px solid var(--border);
      border-radius: 10px;
      background: var(--surface);
      color: var(--text);
      font-size: 0.83rem;
      cursor: pointer;
    }}
    .btn-export {{
      padding: 8px 13px;
      border: 1px solid #d48200;
      border-radius: 10px;
      background: var(--accent);
      color: #1b2430;
      font-size: 0.82rem;
      font-weight: 700;
      cursor: pointer;
      white-space: nowrap;
    }}
    .btn-export:hover {{ background: #f29100; }}
    .btn-points-js {{
      padding: 9px 14px;
      border: 1px solid #c2410c;
      border-radius: 10px;
      background: linear-gradient(135deg, #ea580c, #d9480f);
      color: #fff;
      font-size: 0.83rem;
      font-weight: 700;
      cursor: pointer;
      white-space: nowrap;
      box-shadow: 0 2px 6px rgba(217, 72, 15, 0.25);
    }}
    .btn-points-js:hover {{ filter: brightness(1.05); }}
    .btn-points-js.copied {{
      background: var(--ok);
      border-color: #096140;
    }}
    .guide-bar {{
      background: #fff8f3;
      border: 1px solid #ffd8b8;
      border-radius: 12px;
      padding: 10px 14px;
      font-size: 0.82rem;
      color: #7c2d12;
      margin-bottom: 14px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }}
    .guide-bar a {{
      color: #c2410c;
      font-weight: 700;
    }}
    .result-info {{
      font-size: 0.85rem;
      color: var(--text-muted);
      margin: 0 0 12px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
    }}
    .grid {{
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(285px, 1fr));
      gap: 14px;
    }}
    .card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      display: flex;
      flex-direction: column;
      overflow: hidden;
      transition: transform 0.12s ease, box-shadow 0.12s ease;
    }}
    .card:hover {{
      transform: translateY(-2px);
      box-shadow: 0 8px 22px rgba(16, 24, 40, 0.08);
    }}
    .card.high-point {{
      border-color: #ffc8a2;
      border-left: 5px solid var(--fire);
      background: linear-gradient(180deg, #fffaf6 0%, #ffffff 58%);
    }}
    .card.on-sale {{
      border-color: #fcc2d7;
      border-left: 5px solid var(--sale);
      background: linear-gradient(180deg, #fff5f9 0%, #ffffff 58%);
    }}
    .card.is-ku {{
      border-color: #99e9f2;
      border-left: 5px solid var(--ku);
      background: linear-gradient(180deg, #f3fcfd 0%, #ffffff 58%);
    }}
    .card-body {{
      padding: 14px;
      display: flex;
      gap: 12px;
      flex: 1;
    }}
    .cover-wrap {{
      flex: 0 0 78px;
      height: 114px;
      border-radius: 8px;
      overflow: hidden;
      background: var(--surface-subtle);
      border: 1px solid var(--border);
      display: flex;
      align-items: center;
      justify-content: center;
    }}
    .cover-wrap img {{
      width: 100%;
      height: 100%;
      object-fit: cover;
      display: block;
    }}
    .cover-placeholder {{
      width: 100%;
      height: 100%;
      display: flex;
      align-items: center;
      justify-content: center;
      background: linear-gradient(155deg, #2b394a, #42546a);
      color: #fff;
      font-size: 0.72rem;
      font-weight: 700;
      text-align: center;
      padding: 6px;
    }}
    .card-info {{
      flex: 1;
      min-width: 0;
      display: flex;
      flex-direction: column;
      gap: 5px;
    }}
    .card-title {{
      margin: 0;
      font-size: 0.93rem;
      font-weight: 700;
      line-height: 1.36;
      display: -webkit-box;
      -webkit-line-clamp: 3;
      -webkit-box-orient: vertical;
      overflow: hidden;
    }}
    .card-title a {{
      color: var(--text);
      text-decoration: none;
    }}
    .card-title a:hover {{
      color: var(--accent-dark);
      text-decoration: underline;
    }}
    .card-author {{
      font-size: 0.79rem;
      color: var(--text-muted);
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }}
    .price-row {{
      font-size: 0.79rem;
      color: var(--text-muted);
      margin-top: 2px;
      line-height: 1.4;
    }}
    .price-row .strike {{
      text-decoration: line-through;
      color: #8c96a4;
      margin-right: 4px;
    }}
    .price-row .eff {{
      color: var(--text);
      font-weight: 800;
      font-size: 0.89rem;
    }}
    .card.high-point .price-row .eff {{ color: var(--fire); }}
    .card.on-sale .price-row .eff {{ color: var(--sale); }}
    .card.is-ku .price-row .eff {{ color: var(--ku); }}
    .badges {{
      display: flex;
      flex-wrap: wrap;
      gap: 5px;
      margin-top: auto;
    }}
    .badge {{
      display: inline-flex;
      align-items: center;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 0.72rem;
      font-weight: 700;
      white-space: nowrap;
    }}
    .badge-fire {{
      background: linear-gradient(135deg, #ea580c, #d9480f);
      color: #fff;
    }}
    .badge-sale {{
      background: linear-gradient(135deg, #e64980, #c2255c);
      color: #fff;
    }}
    .badge-mid-point {{
      background: var(--mid-pt-bg);
      color: var(--mid-pt);
    }}
    .badge-low-point {{
      background: #f1f3f5;
      color: #495057;
    }}
    .badge-ku {{
      background: var(--ku-bg);
      color: var(--ku);
    }}
    .badge-ok {{ background: var(--ok-soft); color: var(--ok); }}
    .badge-pending {{ background: var(--pending-soft); color: var(--pending); }}
    .badge-dev {{ background: #edf2ff; color: #364fc7; font-weight: 600; }}
    .badge-read {{ background: var(--accent-soft); color: var(--accent-dark); }}
    .card-footer {{
      border-top: 1px solid var(--border);
      padding: 9px 14px;
      background: #fafbfd;
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 0.76rem;
      color: var(--text-muted);
      gap: 8px;
    }}
    .card-footer a {{
      color: #1f5ea8;
      text-decoration: none;
      font-weight: 600;
      white-space: nowrap;
    }}
    .card-footer a:hover {{ text-decoration: underline; }}
    .table-wrap {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      overflow-x: auto;
    }}
    table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 0.85rem;
    }}
    th, td {{
      padding: 10px 12px;
      border-bottom: 1px solid var(--border);
      text-align: left;
      vertical-align: middle;
    }}
    th {{
      background: var(--surface-subtle);
      color: var(--text-muted);
      font-size: 0.77rem;
      font-weight: 700;
      white-space: nowrap;
    }}
    tr:last-child td {{ border-bottom: 0; }}
    tr:hover td {{ background: #fafcff; }}
    tr.high-point td {{ background: #fff6f0; }}
    tr.high-point:hover td {{ background: #ffece0; }}
    tr.on-sale td {{ background: #fff3f8; }}
    tr.on-sale:hover td {{ background: #ffe3ee; }}
    tr.is-ku td {{ background: #f2fbfc; }}
    tr.is-ku:hover td {{ background: #e3f7fa; }}
    td a {{
      color: #1f5ea8;
      text-decoration: none;
      font-weight: 600;
    }}
    td a:hover {{ text-decoration: underline; }}
    .empty {{
      background: var(--surface);
      border: 1px dashed var(--border);
      border-radius: var(--radius);
      padding: 48px 20px;
      text-align: center;
      color: var(--text-muted);
    }}
    .modal-backdrop {{
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.52);
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 20px;
      z-index: 999;
    }}
    .modal {{
      background: #fff;
      border-radius: 14px;
      max-width: 720px;
      width: 100%;
      padding: 18px;
      box-shadow: 0 20px 45px rgba(0, 0, 0, 0.25);
    }}
    .modal h3 {{ margin: 0 0 8px; font-size: 1rem; }}
    .modal textarea {{
      width: 100%;
      height: 240px;
      font-family: ui-monospace, SFMono-Regular, Consolas, monospace;
      font-size: 0.78rem;
      padding: 10px;
      border: 1px solid var(--border);
      border-radius: 8px;
    }}
    .modal-actions {{
      margin-top: 10px;
      display: flex;
      justify-content: flex-end;
      gap: 8px;
    }}
    .hidden {{ display: none !important; }}
  </style>
</head>
<body>
  <div class="container">
    <header>
      <div class="title-group">
        <h1><span class="badge-brand">K</span>Kindle サンプル一覧</h1>
        <p class="meta-line" id="metaLine"></p>
      </div>
      <div class="header-actions">
        <select id="pointsBatchSelect" class="control" aria-label="チェック件数">
          <option value="50">未確認 50件 (約15秒)</option>
          <option value="100" selected>未確認 100件 (約30秒)</option>
          <option value="300">未確認 300件 (約90秒)</option>
          <option value="0">全未確認 (残り全件)</option>
          <option value="visible">表示中のみ再確認</option>
        </select>
        <button type="button" id="copyPointsJsBtn" class="btn-points-js">🔥 取得JSをコピー</button>
      </div>
    </header>

    <div class="guide-bar" id="guideBar">
      <span>
        <strong>50%ポイント還元・セールチェック手順（4並列・約30秒/100件）:</strong>
        ① 件数を選んで右上のボタンでコピー →
        ② <a href="{AMAZON_HOME_URL}" target="_blank" rel="noopener noreferrer">Amazon.co.jp</a> の F12 → Console で実行（途中停止保存は <code>stopKindlePoints()</code>）→
        ③ <code>python lister.py --open</code> で反映
      </span>
      <span id="guideStatus"></span>
    </div>

    <section class="summary-grid" aria-label="サマリー">
      <button type="button" class="summary-card active" data-card-mode="all" id="cardAll">
        <div class="summary-label">全サンプル</div>
        <div class="summary-value" id="statTotal">{total_count}</div>
        <div class="summary-sub">フィルタを解除</div>
      </button>
      <button type="button" class="summary-card fire" data-card-mode="high_point" id="cardHighPoint">
        <div class="summary-label">🔥 50%還元対象</div>
        <div class="summary-value" id="statHighPoint">{high_point_count}</div>
        <div class="summary-sub">{threshold}%以上還元</div>
      </button>
      <button type="button" class="summary-card sale" data-card-mode="on_sale" id="cardOnSale">
        <div class="summary-label">🏷️ セール対象</div>
        <div class="summary-value" id="statOnSale">{sale_count}</div>
        <div class="summary-sub">{sale_threshold}%OFF〜 / セール</div>
      </button>
      <button type="button" class="summary-card ku" data-card-mode="ku" id="cardKu">
        <div class="summary-label">📚 Kindle+</div>
        <div class="summary-value" id="statKu">{ku_count}</div>
        <div class="summary-sub">読み放題対象</div>
      </button>
      <button type="button" class="summary-card" data-card-mode="points_checked" id="cardPointsChecked">
        <div class="summary-label">価格／セール確認済み</div>
        <div class="summary-value" id="statPointsChecked">{points_checked_count}</div>
        <div class="summary-sub" id="statPointsCheckedRate">全体の {points_checked_rate}%</div>
      </button>
      <button type="button" class="summary-card ok" data-card-mode="downloaded" id="cardDownloaded">
        <div class="summary-label">ダウンロード済み</div>
        <div class="summary-value" id="statDownloaded">{downloaded_count}</div>
        <div class="summary-sub" id="statDownloadedRate">全体の {downloaded_rate}%</div>
      </button>
    </section>

    <section class="toolbar" aria-label="検索とフィルタ">
      <input type="search" id="searchInput" class="search-input" placeholder="タイトル・著者・ASIN・端末名で検索..." />
      <select id="pointFilterSelect" class="control" aria-label="還元・セールフィルタ">
        <option value="all">還元・セール: すべて</option>
        <option value="deal">🎯 お買い得（50%還元 or セール）</option>
        <option value="high">🔥 50%還元 ({threshold}%〜)</option>
        <option value="sale">🏷️ セール対象 ({sale_threshold}%OFF〜 / セール)</option>
        <option value="ku">📚 Kindle+ 対象</option>
        <option value="mid">✨ 20%〜ポイント還元</option>
        <option value="checked">確認済み</option>
        <option value="unchecked">未確認</option>
      </select>
      <div class="btn-group" role="group" aria-label="ダウンロード状態フィルタ">
        <button type="button" class="btn-tab active" data-status="all">すべて</button>
        <button type="button" class="btn-tab" data-status="downloaded">DL済み</button>
        <button type="button" class="btn-tab" data-status="not_downloaded">未DL</button>
      </div>
      <select id="deviceSelect" class="control" aria-label="端末フィルタ">
        <option value="all">すべての端末</option>
      </select>
      <select id="sortSelect" class="control" aria-label="並び替え">
        <option value="date_desc">取得日: 新しい順</option>
        <option value="date_asc">取得日: 古い順</option>
        <option value="deal_score_desc">総合お得度（割引＋還元）: 高い順</option>
        <option value="discount_rate_desc">割引率: 高い順</option>
        <option value="point_rate_desc">ポイント還元率: 高い順</option>
        <option value="points_desc">獲得ポイント: 多い順</option>
        <option value="effective_asc">実質価格: 安い順</option>
        <option value="title_asc">タイトル: 昇順</option>
        <option value="title_desc">タイトル: 降順</option>
        <option value="author_asc">著者: 昇順</option>
      </select>
      <div class="btn-group" role="group" aria-label="表示切替">
        <button type="button" class="btn-tab active" data-view="grid">カード</button>
        <button type="button" class="btn-tab" data-view="table">表</button>
      </div>
      <button type="button" id="exportCsvBtn" class="btn-export">絞り込み結果をCSV出力</button>
    </section>

    <div class="result-info">
      <span id="resultCount"></span>
      <span id="filterHint"></span>
    </div>

    <div id="gridView" class="grid"></div>
    <div id="tableView" class="table-wrap hidden">
      <table>
        <thead>
          <tr>
            <th>タイトル</th>
            <th>著者</th>
            <th>セール・還元 / 価格</th>
            <th>状態</th>
            <th>配信済み端末</th>
            <th>取得日</th>
            <th>ASIN</th>
          </tr>
        </thead>
        <tbody id="tableBody"></tbody>
      </table>
    </div>
    <div id="emptyState" class="empty hidden">条件に一致するサンプルがありません。</div>
  </div>

  <div id="copyModal" class="modal-backdrop hidden" role="dialog" aria-modal="true" aria-label="ポイント・セール取得JSの手動コピー">
    <div class="modal">
      <h3>ポイント・セール取得 JS（手動コピー用）</h3>
      <p style="margin:0 0 8px;font-size:0.82rem;color:#5f6c7b;">下のテキストを全選択してコピーし、Amazon.co.jp の DevTools Console に貼り付けて実行してください。</p>
      <textarea id="copyModalTextarea" readonly></textarea>
      <div class="modal-actions">
        <button type="button" id="copyModalCloseBtn" class="btn-export">閉じる</button>
      </div>
    </div>
  </div>

  <script id="kindle-data" type="application/json">{embedded_json}</script>
  <script id="points-js-template" type="application/json">{embedded_points_js}</script>
  <script>
    (() => {{
      "use strict";

      const rawText = document.getElementById("kindle-data").textContent || "{{}}";
      const DATA = JSON.parse(rawText);
      const POINTS_JS_TEMPLATE = JSON.parse(
        document.getElementById("points-js-template").textContent || '""'
      );
      const SAMPLES = Array.isArray(DATA.samples) ? DATA.samples : [];
      const DEVICES = Array.isArray(DATA.devices) ? DATA.devices : [];
      const META = DATA.meta || {{}};
      const THRESHOLD = Number(DATA.threshold || {threshold});
      const SALE_THRESHOLD = Number(DATA.saleThreshold || {sale_threshold});

      const state = {{
        query: "",
        status: "all",
        pointFilter: "all",
        device: "all",
        sort: "date_desc",
        view: "grid",
      }};

      const elMetaLine = document.getElementById("metaLine");
      const elStatTotal = document.getElementById("statTotal");
      const elStatHighPoint = document.getElementById("statHighPoint");
      const elStatOnSale = document.getElementById("statOnSale");
      const elStatKu = document.getElementById("statKu");
      const elStatPointsChecked = document.getElementById("statPointsChecked");
      const elStatPointsCheckedRate = document.getElementById("statPointsCheckedRate");
      const elStatDownloaded = document.getElementById("statDownloaded");
      const elStatDownloadedRate = document.getElementById("statDownloadedRate");
      const elSearch = document.getElementById("searchInput");
      const elPointSelect = document.getElementById("pointFilterSelect");
      const elDeviceSelect = document.getElementById("deviceSelect");
      const elSortSelect = document.getElementById("sortSelect");
      const elResultCount = document.getElementById("resultCount");
      const elFilterHint = document.getElementById("filterHint");
      const elGrid = document.getElementById("gridView");
      const elTableWrap = document.getElementById("tableView");
      const elTableBody = document.getElementById("tableBody");
      const elEmpty = document.getElementById("emptyState");
      const elExportBtn = document.getElementById("exportCsvBtn");
      const elPointsBatchSelect = document.getElementById("pointsBatchSelect");
      const elCopyPointsBtn = document.getElementById("copyPointsJsBtn");
      const elGuideStatus = document.getElementById("guideStatus");
      const elCopyModal = document.getElementById("copyModal");
      const elCopyModalTextarea = document.getElementById("copyModalTextarea");
      const elCopyModalCloseBtn = document.getElementById("copyModalCloseBtn");

      const sourceLabelMap = {{
        amazon_mycd: "Amazon MYCD (スマホ / iPad 同期)",
        kindle_for_pc: "Kindle for PC ローカルキャッシュ",
        demo: "デモデータ",
      }};
      const sourceLabel = sourceLabelMap[META.source] || META.source || "不明";
      elMetaLine.textContent = `データ元: ${{sourceLabel}} ／ 生成日時: ${{META.generated_at || ""}} ／ 50%還元: ${{THRESHOLD}}%〜 ／ セール: ${{SALE_THRESHOLD}}%OFF〜`;

      const totalCount = SAMPLES.length;
      const highPointCount = SAMPLES.filter((s) => s.isHighPoint).length;
      const saleCount = SAMPLES.filter((s) => s.isOnSale).length;
      const kuCount = SAMPLES.filter((s) => s.isKu).length;
      const pointsCheckedCount = SAMPLES.filter((s) => Boolean(s.pointsCheckedAt)).length;
      const pointsCheckedRate = totalCount > 0 ? Math.round((pointsCheckedCount / totalCount) * 100) : 0;
      const downloadedCount = SAMPLES.filter((s) => s.downloaded).length;
      const rate = totalCount > 0 ? Math.round((downloadedCount / totalCount) * 100) : 0;

      elStatTotal.textContent = String(totalCount);
      elStatHighPoint.textContent = String(highPointCount);
      elStatOnSale.textContent = String(saleCount);
      elStatKu.textContent = String(kuCount);
      elStatPointsChecked.textContent = String(pointsCheckedCount);
      elStatPointsCheckedRate.textContent = `全体の ${{pointsCheckedRate}}%`;
      elStatDownloaded.textContent = String(downloadedCount);
      elStatDownloadedRate.textContent = `全体の ${{rate}}%`;

      DEVICES.forEach((dev) => {{
        const opt = document.createElement("option");
        opt.value = dev;
        opt.textContent = dev;
        elDeviceSelect.appendChild(opt);
      }});

      function formatYen(value) {{
        if (typeof value !== "number" || !Number.isFinite(value)) return "";
        return `¥${{value.toLocaleString("ja-JP")}}`;
      }}

      function dealScore(s) {{
        const d = typeof s.discountRate === "number" && Number.isFinite(s.discountRate) ? s.discountRate : 0;
        const p = typeof s.pointRate === "number" && Number.isFinite(s.pointRate) ? s.pointRate : 0;
        if (!s.pointsCheckedAt && d === 0 && p === 0 && !s.isOnSale) return -1;
        return d + p + (s.isOnSale && d === 0 ? 15 : 0);
      }}

      function createPlaceholder(title) {{
        const div = document.createElement("div");
        div.className = "cover-placeholder";
        const span = document.createElement("span");
        span.textContent = (title || "Kindle").slice(0, 14);
        div.appendChild(span);
        return div;
      }}

      function getFilteredSamples() {{
        const q = state.query.trim().toLowerCase();
        const filtered = SAMPLES.filter((s) => {{
          if (state.status === "downloaded" && !s.downloaded) return false;
          if (state.status === "not_downloaded" && s.downloaded) return false;
          if (state.pointFilter === "deal" && !(s.isHighPoint || s.isOnSale)) return false;
          if (state.pointFilter === "high" && !s.isHighPoint) return false;
          if (state.pointFilter === "sale" && !s.isOnSale) return false;
          if (state.pointFilter === "ku" && !s.isKu) return false;
          if (state.pointFilter === "mid" && !(typeof s.pointRate === "number" && s.pointRate >= 20)) return false;
          if (state.pointFilter === "checked" && !s.pointsCheckedAt) return false;
          if (state.pointFilter === "unchecked" && Boolean(s.pointsCheckedAt)) return false;
          if (state.device !== "all" && !(s.devices || []).includes(state.device)) return false;
          if (q) {{
            const hay = [
              s.title || "",
              s.authorsText || "",
              s.asin || "",
              s.devicesText || "",
              s.saleLabel || "",
              s.isKu ? "kindle+ キンドルプラス 読み放題" : "",
            ].join(" ").toLowerCase();
            if (!hay.includes(q)) return false;
          }}
          return true;
        }});

        const numOrNullDesc = (val) => (typeof val === "number" && Number.isFinite(val) ? val : -1);
        const numOrNullAsc = (val) => (typeof val === "number" && Number.isFinite(val) ? val : Number.MAX_SAFE_INTEGER);

        filtered.sort((a, b) => {{
          switch (state.sort) {{
            case "date_asc":
              return (a.acquiredTimestamp || 0) - (b.acquiredTimestamp || 0) ||
                (a.title || "").localeCompare(b.title || "", "ja");
            case "deal_score_desc":
              return dealScore(b) - dealScore(a) ||
                numOrNullDesc(b.pointRate) - numOrNullDesc(a.pointRate) ||
                numOrNullDesc(b.discountRate) - numOrNullDesc(a.discountRate) ||
                (b.acquiredTimestamp || 0) - (a.acquiredTimestamp || 0);
            case "discount_rate_desc":
              return numOrNullDesc(b.discountRate) - numOrNullDesc(a.discountRate) ||
                (b.isOnSale ? 1 : 0) - (a.isOnSale ? 1 : 0) ||
                numOrNullDesc(b.pointRate) - numOrNullDesc(a.pointRate) ||
                (b.acquiredTimestamp || 0) - (a.acquiredTimestamp || 0);
            case "point_rate_desc":
              return numOrNullDesc(b.pointRate) - numOrNullDesc(a.pointRate) ||
                numOrNullDesc(b.points) - numOrNullDesc(a.points) ||
                (b.acquiredTimestamp || 0) - (a.acquiredTimestamp || 0);
            case "points_desc":
              return numOrNullDesc(b.points) - numOrNullDesc(a.points) ||
                numOrNullDesc(b.pointRate) - numOrNullDesc(a.pointRate) ||
                (b.acquiredTimestamp || 0) - (a.acquiredTimestamp || 0);
            case "effective_asc":
              return numOrNullAsc(a.effectivePrice) - numOrNullAsc(b.effectivePrice) ||
                numOrNullDesc(b.pointRate) - numOrNullDesc(a.pointRate) ||
                (b.acquiredTimestamp || 0) - (a.acquiredTimestamp || 0);
            case "title_asc":
              return (a.title || "").localeCompare(b.title || "", "ja");
            case "title_desc":
              return (b.title || "").localeCompare(a.title || "", "ja");
            case "author_asc":
              return (a.authorsText || "").localeCompare(b.authorsText || "", "ja") ||
                (a.title || "").localeCompare(b.title || "", "ja");
            case "date_desc":
            default:
              return (b.acquiredTimestamp || 0) - (a.acquiredTimestamp || 0) ||
                (a.title || "").localeCompare(b.title || "", "ja");
          }}
        }});
        return filtered;
      }}

      function makeBadge(text, cls) {{
        const span = document.createElement("span");
        span.className = `badge ${{cls}}`;
        span.textContent = text;
        return span;
      }}

      function makeSaleBadge(s) {{
        if (!s.isOnSale) return null;
        const label = s.saleLabel || (typeof s.discountRate === "number" && s.discountRate > 0 ? `${{s.discountRate}}% OFF` : "セール");
        return makeBadge(`🏷️ ${{label}}`, "badge-sale");
      }}

      function makePointBadge(s) {{
        if (typeof s.pointRate === "number") {{
          const ptText = typeof s.points === "number" ? ` (+${{s.points.toLocaleString("ja-JP")}}pt)` : "";
          if (s.isHighPoint) {{
            return makeBadge(`🔥 ${{s.pointRate}}%還元${{ptText}}`, "badge-fire");
          }}
          if (s.pointRate >= 20) {{
            return makeBadge(`✨ ${{s.pointRate}}%還元${{ptText}}`, "badge-mid-point");
          }}
          if (s.pointRate > 0) {{
            return makeBadge(`${{s.pointRate}}%還元${{ptText}}`, "badge-low-point");
          }}
          return makeBadge("ポイント0%", "badge-low-point");
        }}
        if (s.pointsCheckedAt) {{
          return makeBadge("価格未取得", "badge-low-point");
        }}
        return null;
      }}

      function makePriceLine(s) {{
        if (typeof s.priceYen !== "number") return null;
        const div = document.createElement("div");
        div.className = "price-row";
        const hasListPrice = typeof s.listPriceYen === "number" && s.listPriceYen > s.priceYen;
        if (hasListPrice) {{
          const strike = document.createElement("span");
          strike.className = "strike";
          strike.textContent = formatYen(s.listPriceYen);
          div.appendChild(strike);
          div.appendChild(document.createTextNode("→ "));
        }}
        if (typeof s.effectivePrice === "number" && typeof s.points === "number" && s.points > 0) {{
          div.appendChild(document.createTextNode(`${{formatYen(s.priceYen)}} → 実質 `));
          const eff = document.createElement("span");
          eff.className = "eff";
          eff.textContent = formatYen(s.effectivePrice);
          div.appendChild(eff);
        }} else {{
          const eff = document.createElement("span");
          eff.className = "eff";
          eff.textContent = formatYen(s.priceYen);
          div.appendChild(eff);
        }}
        return div;
      }}

      function itemHighlightClass(s) {{
        if (s.isHighPoint) return "high-point";
        if (s.isOnSale) return "on-sale";
        if (s.isKu) return "is-ku";
        return "";
      }}

      function renderCards(list) {{
        elGrid.innerHTML = "";
        const frag = document.createDocumentFragment();
        list.forEach((s) => {{
          const card = document.createElement("article");
          const hl = itemHighlightClass(s);
          card.className = hl ? `card ${{hl}}` : "card";

          const body = document.createElement("div");
          body.className = "card-body";

          const coverWrap = document.createElement("div");
          coverWrap.className = "cover-wrap";
          if (s.coverUrl) {{
            const img = document.createElement("img");
            img.src = s.coverUrl;
            img.alt = s.title || "";
            img.loading = "lazy";
            img.addEventListener("error", () => {{
              coverWrap.innerHTML = "";
              coverWrap.appendChild(createPlaceholder(s.title));
            }});
            coverWrap.appendChild(img);
          }} else {{
            coverWrap.appendChild(createPlaceholder(s.title));
          }}

          const info = document.createElement("div");
          info.className = "card-info";

          const h2 = document.createElement("h2");
          h2.className = "card-title";
          const titleLink = document.createElement("a");
          titleLink.href = s.amazonUrl || "#";
          titleLink.target = "_blank";
          titleLink.rel = "noopener noreferrer";
          titleLink.textContent = s.title || "";
          h2.appendChild(titleLink);

          const author = document.createElement("div");
          author.className = "card-author";
          author.textContent = s.authorsText || "著者情報なし";

          info.appendChild(h2);
          info.appendChild(author);

          const priceLine = makePriceLine(s);
          if (priceLine) info.appendChild(priceLine);

          const badges = document.createElement("div");
          badges.className = "badges";
          const saleBadge = makeSaleBadge(s);
          if (saleBadge) badges.appendChild(saleBadge);
          const ptBadge = makePointBadge(s);
          if (ptBadge) badges.appendChild(ptBadge);
          if (s.isKu) badges.appendChild(makeBadge("📚 Kindle+", "badge-ku"));
          badges.appendChild(
            makeBadge(
              s.downloaded ? "ダウンロード済み" : "未ダウンロード",
              s.downloaded ? "badge-ok" : "badge-pending"
            )
          );
          if (s.readStatus) {{
            badges.appendChild(makeBadge(s.readStatus, "badge-read"));
          }}
          (s.devices || []).forEach((dev) => {{
            badges.appendChild(makeBadge(dev, "badge-dev"));
          }});

          info.appendChild(badges);
          body.appendChild(coverWrap);
          body.appendChild(info);

          const footer = document.createElement("div");
          footer.className = "card-footer";
          const dateSpan = document.createElement("span");
          dateSpan.textContent = s.acquiredDate ? `取得: ${{s.acquiredDate}}` : `ASIN: ${{s.asin}}`;
          const link = document.createElement("a");
          link.href = s.amazonUrl || "#";
          link.target = "_blank";
          link.rel = "noopener noreferrer";
          link.textContent = "Amazonで見る ↗";
          footer.appendChild(dateSpan);
          footer.appendChild(link);

          card.appendChild(body);
          card.appendChild(footer);
          frag.appendChild(card);
        }});
        elGrid.appendChild(frag);
      }}

      function renderTable(list) {{
        elTableBody.innerHTML = "";
        const frag = document.createDocumentFragment();
        list.forEach((s) => {{
          const tr = document.createElement("tr");
          const hl = itemHighlightClass(s);
          if (hl) tr.className = hl;

          const tdTitle = document.createElement("td");
          const a = document.createElement("a");
          a.href = s.amazonUrl || "#";
          a.target = "_blank";
          a.rel = "noopener noreferrer";
          a.textContent = s.title || "";
          tdTitle.appendChild(a);

          const tdAuthor = document.createElement("td");
          tdAuthor.textContent = s.authorsText || "";

          const tdPoint = document.createElement("td");
          tdPoint.style.whiteSpace = "nowrap";
          const saleBadge = makeSaleBadge(s);
          if (saleBadge) {{
            tdPoint.appendChild(saleBadge);
            tdPoint.appendChild(document.createTextNode(" "));
          }}
          const ptBadge = makePointBadge(s);
          if (ptBadge) tdPoint.appendChild(ptBadge);
          if (s.isKu) {{
            if (saleBadge || ptBadge) tdPoint.appendChild(document.createTextNode(" "));
            tdPoint.appendChild(makeBadge("📚 Kindle+", "badge-ku"));
          }}
          const priceLine = makePriceLine(s);
          if (priceLine) tdPoint.appendChild(priceLine);
          if (!saleBadge && !ptBadge && !s.isKu && !priceLine) {{
            tdPoint.textContent = "未確認";
            tdPoint.style.color = "#8c96a4";
          }}

          const tdStatus = document.createElement("td");
          tdStatus.appendChild(
            makeBadge(
              s.downloaded ? "ダウンロード済み" : "未ダウンロード",
              s.downloaded ? "badge-ok" : "badge-pending"
            )
          );

          const tdDev = document.createElement("td");
          tdDev.textContent = s.devicesText || "";

          const tdDate = document.createElement("td");
          tdDate.style.whiteSpace = "nowrap";
          tdDate.textContent = s.acquiredDate || "";

          const tdAsin = document.createElement("td");
          tdAsin.style.whiteSpace = "nowrap";
          tdAsin.textContent = s.asin || "";

          tr.appendChild(tdTitle);
          tr.appendChild(tdAuthor);
          tr.appendChild(tdPoint);
          tr.appendChild(tdStatus);
          tr.appendChild(tdDev);
          tr.appendChild(tdDate);
          tr.appendChild(tdAsin);
          frag.appendChild(tr);
        }});
        elTableBody.appendChild(frag);
      }}

      function syncControls() {{
        elPointSelect.value = state.pointFilter;
        document.querySelectorAll("[data-status]").forEach((btn) => {{
          btn.classList.toggle("active", btn.getAttribute("data-status") === state.status);
        }});
        document.querySelectorAll("[data-view]").forEach((btn) => {{
          btn.classList.toggle("active", btn.getAttribute("data-view") === state.view);
        }});
        document.querySelectorAll("[data-card-mode]").forEach((card) => {{
          const mode = card.getAttribute("data-card-mode");
          const isActive =
            (mode === "all" && state.status === "all" && state.pointFilter === "all") ||
            (mode === "high_point" && state.pointFilter === "high") ||
            (mode === "on_sale" && state.pointFilter === "sale") ||
            (mode === "ku" && state.pointFilter === "ku") ||
            (mode === "points_checked" && state.pointFilter === "checked") ||
            (mode === "downloaded" && state.status === "downloaded");
          card.classList.toggle("active", isActive);
        }});
      }}

      function render() {{
        syncControls();
        const list = getFilteredSamples();
        elResultCount.textContent = `${{list.length}} 件表示中（全 ${{totalCount}} 件）`;
        const hints = [];
        if (state.pointFilter === "deal") hints.push("お買い得（50%還元 or セール）");
        if (state.pointFilter === "high") hints.push(`50%還元 (${{THRESHOLD}}%〜)`);
        if (state.pointFilter === "sale") hints.push(`セール対象 (${{SALE_THRESHOLD}}%OFF〜)`);
        if (state.pointFilter === "ku") hints.push("Kindle+ 対象");
        if (state.pointFilter === "mid") hints.push("20%〜ポイント還元");
        if (state.pointFilter === "checked") hints.push("確認済み");
        if (state.pointFilter === "unchecked") hints.push("未確認");
        if (state.device !== "all") hints.push(`端末: ${{state.device}}`);
        elFilterHint.textContent = hints.length > 0 ? `絞り込み: ${{hints.join(" / ")}}` : "";

        if (list.length === 0) {{
          elGrid.classList.add("hidden");
          elTableWrap.classList.add("hidden");
          elEmpty.classList.remove("hidden");
          updateCopyPointsBtnLabel();
          return;
        }}
        elEmpty.classList.add("hidden");

        if (state.view === "grid") {{
          elGrid.classList.remove("hidden");
          elTableWrap.classList.add("hidden");
          renderCards(list);
        }} else {{
          elGrid.classList.add("hidden");
          elTableWrap.classList.remove("hidden");
          renderTable(list);
        }}
        updateCopyPointsBtnLabel();
      }}

      function csvEscape(value) {{
        const s = String(value ?? "");
        if (/[",\\r\\n]/.test(s)) {{
          return '"' + s.replace(/"/g, '""') + '"';
        }}
        return s;
      }}

      function exportFilteredCsv() {{
        const list = getFilteredSamples();
        const headers = {json.dumps(CSV_HEADERS, ensure_ascii=False)};
        const rows = [headers.map(csvEscape).join(",")];
        list.forEach((s) => {{
          rows.push([
            s.title || "",
            s.authorsText || "",
            s.isHighPoint ? "対象" : "",
            s.isOnSale ? "対象" : "",
            s.saleLabel || "",
            s.discountRate ?? "",
            s.pointRate ?? "",
            s.points ?? "",
            s.listPriceYen ?? "",
            s.priceYen ?? "",
            s.effectivePrice ?? "",
            s.isKu ? "対象" : "",
            s.downloaded ? "ダウンロード済み" : "未ダウンロード",
            s.devicesText || "",
            s.acquiredDate || "",
            s.asin || "",
            s.amazonUrl || "",
            s.readStatus || "",
            s.pointsCheckedAt || "",
            s.coverUrl || "",
          ].map(csvEscape).join(","));
        }});
        const bom = "\\uFEFF";
        const blob = new Blob([bom + rows.join("\\r\\n")], {{ type: "text/csv;charset=utf-8;" }});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = "kindle_samples_filtered.csv";
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 5000);
      }}

      function resolveCopyTargetPool() {{
        const mode = elPointsBatchSelect.value;
        if (mode === "visible") {{
          const visible = getFilteredSamples();
          return {{
            asins: visible.map((s) => s.asin).filter(Boolean),
            label: "表示中(再確認)",
            maxCount: 0,
          }};
        }}
        const batchSize = Number(mode);
        const unchecked = SAMPLES.filter((s) => !s.pointsCheckedAt);
        const pool = unchecked.length > 0 ? unchecked : SAMPLES;
        const allAsins = pool.map((s) => s.asin).filter(Boolean);
        const asins = batchSize > 0 ? allAsins.slice(0, batchSize) : allAsins;
        return {{
          asins,
          label: unchecked.length > 0 ? "未確認" : "全件(再確認)",
          maxCount: batchSize > 0 ? batchSize : 0,
        }};
      }}

      function updateCopyPointsBtnLabel() {{
        if (elCopyPointsBtn.classList.contains("copied")) return;
        const target = resolveCopyTargetPool();
        elCopyPointsBtn.textContent = `🔥 ${{target.label}} ${{target.asins.length}}件の取得JSをコピー`;
      }}

      async function copyPointsJs() {{
        if (!POINTS_JS_TEMPLATE) {{
          alert("ポイント・セール取得 JS テンプレートが埋め込まれていません。lister.py --copy-points-js を使用してください。");
          return;
        }}
        const target = resolveCopyTargetPool();
        const asins = target.asins;
        if (asins.length === 0) {{
          alert("対象のサンプルがありません。");
          return;
        }}
        const label = target.label;
        const code = POINTS_JS_TEMPLATE
          .replace("const TARGET_ASINS = [];", "const TARGET_ASINS = " + JSON.stringify(asins) + ";")
          .replace("const MAX_COUNT = 100;", "const MAX_COUNT = " + target.maxCount + ";");

        try {{
          await navigator.clipboard.writeText(code);
          elCopyPointsBtn.classList.add("copied");
          elCopyPointsBtn.textContent = `✓ ${{asins.length}}件(${{label}})のJSをコピーしました！`;
          elGuideStatus.textContent = `(${{label}} ${{asins.length}}件をコピー済み — Amazon.co.jp の Console で実行してください)`;
          setTimeout(() => {{
            elCopyPointsBtn.classList.remove("copied");
            updateCopyPointsBtnLabel();
          }}, 4000);
        }} catch (_err) {{
          elCopyModalTextarea.value = code;
          elCopyModal.classList.remove("hidden");
          elCopyModalTextarea.select();
        }}
      }}

      elSearch.addEventListener("input", (e) => {{
        state.query = e.target.value;
        render();
      }});
      elPointSelect.addEventListener("change", (e) => {{
        state.pointFilter = e.target.value;
        render();
      }});
      elDeviceSelect.addEventListener("change", (e) => {{
        state.device = e.target.value;
        render();
      }});
      elSortSelect.addEventListener("change", (e) => {{
        state.sort = e.target.value;
        render();
      }});
      document.querySelectorAll("[data-status]").forEach((btn) => {{
        btn.addEventListener("click", () => {{
          state.status = btn.getAttribute("data-status") || "all";
          render();
        }});
      }});
      document.querySelectorAll("[data-card-mode]").forEach((card) => {{
        card.addEventListener("click", () => {{
          const mode = card.getAttribute("data-card-mode");
          if (mode === "all") {{
            state.status = "all";
            state.pointFilter = "all";
          }} else if (mode === "high_point") {{
            state.pointFilter = "high";
            state.status = "all";
          }} else if (mode === "on_sale") {{
            state.pointFilter = "sale";
            state.status = "all";
          }} else if (mode === "ku") {{
            state.pointFilter = "ku";
            state.status = "all";
          }} else if (mode === "points_checked") {{
            state.pointFilter = "checked";
            state.status = "all";
          }} else if (mode === "downloaded") {{
            state.status = "downloaded";
            state.pointFilter = "all";
          }}
          render();
        }});
      }});
      document.querySelectorAll("[data-view]").forEach((btn) => {{
        btn.addEventListener("click", () => {{
          state.view = btn.getAttribute("data-view") || "grid";
          render();
        }});
      }});
      elExportBtn.addEventListener("click", exportFilteredCsv);
      elPointsBatchSelect.addEventListener("change", updateCopyPointsBtnLabel);
      elCopyPointsBtn.addEventListener("click", copyPointsJs);
      elCopyModalCloseBtn.addEventListener("click", () => {{
        elCopyModal.classList.add("hidden");
      }});
      elCopyModal.addEventListener("click", (e) => {{
        if (e.target === elCopyModal) elCopyModal.classList.add("hidden");
      }});

      render();
    }})();
  </script>
</body>
</html>
"""


def _render_books_html(
    books: list[KindleSample],
    all_devices: list[str],
    meta: dict[str, Any],
) -> str:
    origin_labels = sorted({_origin_type_label(b.origin_type) for b in books})
    payload = {
        "meta": meta,
        "devices": all_devices,
        "origins": origin_labels,
        "books": [
            {
                "asin": b.asin,
                "title": b.title,
                "authors": b.authors,
                "authorsText": " / ".join(b.authors),
                "acquiredDate": b.acquired_date,
                "acquiredTimestamp": b.acquired_timestamp,
                "downloaded": b.downloaded,
                "devices": b.downloaded_devices,
                "devicesText": " / ".join(b.downloaded_devices),
                "readStatus": b.read_status,
                "amazonUrl": b.amazon_url,
                "coverUrl": b.cover_url,
                "originType": b.origin_type,
                "originLabel": _origin_type_label(b.origin_type),
                "source": b.source,
            }
            for b in books
        ],
    }
    embedded_json = _safe_json_for_html(payload)

    total_count = len(books)
    purchased_count = sum(1 for b in books if _origin_type_label(b.origin_type) == "購入済み")
    ku_borrowed_count = sum(1 for b in books if _origin_type_label(b.origin_type) == "Kindle+")
    other_origin_count = total_count - purchased_count - ku_borrowed_count
    read_count = sum(1 for b in books if b.read_status == "既読")
    downloaded_count = sum(1 for b in books if b.downloaded)
    downloaded_rate = round((downloaded_count / total_count) * 100) if total_count > 0 else 0

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Kindle 所有本一覧</title>
  <style>
    :root {{
      --bg: #f5f7fb;
      --surface: #ffffff;
      --surface-subtle: #f0f3f9;
      --text: #1b2430;
      --text-muted: #5f6c7b;
      --border: #dfe5ef;
      --accent: #ff9900;
      --accent-dark: #c97300;
      --accent-soft: #fff4e0;
      --ok: #0d7a52;
      --ok-soft: #e6f6ef;
      --ku: #0c8599;
      --ku-bg: #e3fafc;
      --prime: #1c7ed6;
      --prime-bg: #e7f5ff;
      --pending: #6b7280;
      --pending-soft: #eef0f4;
      --shadow: 0 1px 3px rgba(16, 24, 40, 0.06), 0 4px 14px rgba(16, 24, 40, 0.04);
      --radius: 14px;
    }}
    * {{ box-sizing: border-box; }}
    html, body {{
      margin: 0;
      padding: 0;
      background: var(--bg);
      color: var(--text);
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Hiragino Kaku Gothic ProN", "Hiragino Sans", "Yu Gothic UI", "Meiryo", sans-serif;
      line-height: 1.5;
    }}
    .container {{
      max-width: 1340px;
      margin: 0 auto;
      padding: 24px 20px 56px;
    }}
    header {{
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 20px;
    }}
    .title-group h1 {{
      margin: 0;
      font-size: 1.5rem;
      font-weight: 700;
      letter-spacing: -0.02em;
      display: flex;
      align-items: center;
      gap: 10px;
    }}
    .badge-brand {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 34px;
      height: 34px;
      border-radius: 10px;
      background: linear-gradient(135deg, #232f3e, #37475a);
      color: #ff9900;
      font-weight: 800;
      font-size: 1.1rem;
    }}
    .meta-line {{
      margin: 4px 0 0;
      color: var(--text-muted);
      font-size: 0.85rem;
    }}
    .summary-grid {{
      display: grid;
      grid-template-columns: repeat(6, minmax(0, 1fr));
      gap: 12px;
      margin-bottom: 18px;
    }}
    @media (max-width: 1120px) {{
      .summary-grid {{ grid-template-columns: repeat(3, minmax(0, 1fr)); }}
    }}
    @media (max-width: 620px) {{
      .summary-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
    }}
    .summary-card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 15px 16px;
      box-shadow: var(--shadow);
      cursor: pointer;
      transition: transform 0.12s ease, border-color 0.12s ease, box-shadow 0.12s ease;
      text-align: left;
      width: 100%;
    }}
    .summary-card:hover {{
      transform: translateY(-1px);
      border-color: #c7d2e2;
    }}
    .summary-card.active {{
      border-color: var(--accent);
      box-shadow: 0 0 0 3px rgba(255, 153, 0, 0.2);
    }}
    .summary-card.purchase {{
      background: linear-gradient(180deg, #effaf4, #ffffff);
      border-color: #b2e2cb;
    }}
    .summary-card.purchase .summary-label,
    .summary-card.purchase .summary-value {{ color: var(--ok); }}
    .summary-card.ku {{
      background: linear-gradient(180deg, #effbfc, #ffffff);
      border-color: #99e9f2;
    }}
    .summary-card.ku .summary-label,
    .summary-card.ku .summary-value {{ color: var(--ku); }}
    .summary-card.read .summary-value {{ color: var(--accent-dark); }}
    .summary-label {{
      font-size: 0.78rem;
      color: var(--text-muted);
      font-weight: 700;
    }}
    .summary-value {{
      margin-top: 6px;
      font-size: 1.55rem;
      font-weight: 800;
      letter-spacing: -0.02em;
      color: var(--text);
    }}
    .summary-sub {{
      margin-top: 2px;
      font-size: 0.75rem;
      color: var(--text-muted);
    }}
    .toolbar {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 14px;
      box-shadow: var(--shadow);
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
      margin-bottom: 14px;
    }}
    .search-input {{
      flex: 1 1 220px;
      min-width: 170px;
      padding: 9px 12px;
      border: 1px solid var(--border);
      border-radius: 10px;
      font-size: 0.92rem;
      color: var(--text);
      background: var(--surface-subtle);
      outline: none;
    }}
    .search-input:focus {{
      background: #fff;
      border-color: var(--accent);
      box-shadow: 0 0 0 3px rgba(255, 153, 0, 0.15);
    }}
    .btn-group {{
      display: inline-flex;
      border: 1px solid var(--border);
      border-radius: 10px;
      overflow: hidden;
      background: var(--surface-subtle);
    }}
    .btn-tab {{
      border: 0;
      background: transparent;
      color: var(--text-muted);
      padding: 8px 11px;
      font-size: 0.82rem;
      font-weight: 600;
      cursor: pointer;
      white-space: nowrap;
    }}
    .btn-tab.active {{
      background: #232f3e;
      color: #fff;
    }}
    select.control {{
      padding: 8px 10px;
      border: 1px solid var(--border);
      border-radius: 10px;
      background: var(--surface);
      color: var(--text);
      font-size: 0.83rem;
      cursor: pointer;
    }}
    .btn-export {{
      padding: 8px 13px;
      border: 1px solid #d48200;
      border-radius: 10px;
      background: var(--accent);
      color: #1b2430;
      font-size: 0.82rem;
      font-weight: 700;
      cursor: pointer;
      white-space: nowrap;
    }}
    .btn-export:hover {{ background: #f29100; }}
    .result-info {{
      font-size: 0.85rem;
      color: var(--text-muted);
      margin: 0 0 12px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
    }}
    .grid {{
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(285px, 1fr));
      gap: 14px;
    }}
    .card {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      display: flex;
      flex-direction: column;
      overflow: hidden;
      transition: transform 0.12s ease, box-shadow 0.12s ease;
    }}
    .card:hover {{
      transform: translateY(-2px);
      box-shadow: 0 8px 22px rgba(16, 24, 40, 0.08);
    }}
    .card.origin-ku {{ border-left: 5px solid var(--ku); }}
    .card.origin-prime {{ border-left: 5px solid var(--prime); }}
    .card-body {{
      padding: 14px;
      display: flex;
      gap: 12px;
      flex: 1;
    }}
    .cover-wrap {{
      flex: 0 0 78px;
      height: 114px;
      border-radius: 8px;
      overflow: hidden;
      background: var(--surface-subtle);
      border: 1px solid var(--border);
      display: flex;
      align-items: center;
      justify-content: center;
    }}
    .cover-wrap img {{
      width: 100%;
      height: 100%;
      object-fit: cover;
      display: block;
    }}
    .cover-placeholder {{
      width: 100%;
      height: 100%;
      display: flex;
      align-items: center;
      justify-content: center;
      background: linear-gradient(155deg, #2b394a, #42546a);
      color: #fff;
      font-size: 0.72rem;
      font-weight: 700;
      text-align: center;
      padding: 6px;
    }}
    .card-info {{
      flex: 1;
      min-width: 0;
      display: flex;
      flex-direction: column;
      gap: 5px;
    }}
    .card-title {{
      margin: 0;
      font-size: 0.93rem;
      font-weight: 700;
      line-height: 1.36;
      display: -webkit-box;
      -webkit-line-clamp: 3;
      -webkit-box-orient: vertical;
      overflow: hidden;
    }}
    .card-title a {{
      color: var(--text);
      text-decoration: none;
    }}
    .card-title a:hover {{
      color: var(--accent-dark);
      text-decoration: underline;
    }}
    .card-author {{
      font-size: 0.79rem;
      color: var(--text-muted);
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }}
    .badges {{
      display: flex;
      flex-wrap: wrap;
      gap: 5px;
      margin-top: auto;
    }}
    .badge {{
      display: inline-flex;
      align-items: center;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 0.72rem;
      font-weight: 700;
      white-space: nowrap;
    }}
    .badge-purchase {{ background: var(--ok-soft); color: var(--ok); }}
    .badge-ku {{ background: var(--ku-bg); color: var(--ku); }}
    .badge-prime {{ background: var(--prime-bg); color: var(--prime); }}
    .badge-other {{ background: var(--pending-soft); color: #495057; }}
    .badge-read {{ background: var(--accent-soft); color: var(--accent-dark); }}
    .badge-ok {{ background: var(--ok-soft); color: var(--ok); }}
    .badge-pending {{ background: var(--pending-soft); color: var(--pending); }}
    .badge-dev {{ background: #edf2ff; color: #364fc7; font-weight: 600; }}
    .card-footer {{
      border-top: 1px solid var(--border);
      padding: 9px 14px;
      background: #fafbfd;
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 0.76rem;
      color: var(--text-muted);
      gap: 8px;
    }}
    .card-footer a {{
      color: #1f5ea8;
      text-decoration: none;
      font-weight: 600;
      white-space: nowrap;
    }}
    .card-footer a:hover {{ text-decoration: underline; }}
    .table-wrap {{
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      box-shadow: var(--shadow);
      overflow-x: auto;
    }}
    table {{
      width: 100%;
      border-collapse: collapse;
      font-size: 0.85rem;
    }}
    th, td {{
      padding: 10px 12px;
      border-bottom: 1px solid var(--border);
      text-align: left;
      vertical-align: middle;
    }}
    th {{
      background: var(--surface-subtle);
      color: var(--text-muted);
      font-size: 0.77rem;
      font-weight: 700;
      white-space: nowrap;
    }}
    tr:last-child td {{ border-bottom: 0; }}
    tr:hover td {{ background: #fafcff; }}
    td a {{
      color: #1f5ea8;
      text-decoration: none;
      font-weight: 600;
    }}
    td a:hover {{ text-decoration: underline; }}
    .empty {{
      background: var(--surface);
      border: 1px dashed var(--border);
      border-radius: var(--radius);
      padding: 48px 20px;
      text-align: center;
      color: var(--text-muted);
    }}
    .hidden {{ display: none !important; }}
  </style>
</head>
<body>
  <div class="container">
    <header>
      <div class="title-group">
        <h1><span class="badge-brand">K</span>Kindle 所有本一覧</h1>
        <p class="meta-line" id="metaLine"></p>
      </div>
    </header>

    <section class="summary-grid" aria-label="サマリー">
      <button type="button" class="summary-card active" data-card-mode="all" id="cardAll">
        <div class="summary-label">全所有本</div>
        <div class="summary-value" id="statTotal">{total_count}</div>
        <div class="summary-sub">フィルタを解除</div>
      </button>
      <button type="button" class="summary-card purchase" data-card-mode="purchased" id="cardPurchased">
        <div class="summary-label">購入済み</div>
        <div class="summary-value" id="statPurchased">{purchased_count}</div>
        <div class="summary-sub">クリックで抽出</div>
      </button>
      <button type="button" class="summary-card ku" data-card-mode="ku" id="cardBorrowedKu">
        <div class="summary-label">Kindle+ 貸出中</div>
        <div class="summary-value" id="statBorrowedKu">{ku_borrowed_count}</div>
        <div class="summary-sub">読み放題で借用中</div>
      </button>
      <button type="button" class="summary-card" data-card-mode="other_origin" id="cardOtherOrigin">
        <div class="summary-label">Prime 等その他</div>
        <div class="summary-value" id="statOtherOrigin">{other_origin_count}</div>
        <div class="summary-sub">Prime Reading 等</div>
      </button>
      <button type="button" class="summary-card read" data-card-mode="read" id="cardRead">
        <div class="summary-label">既読</div>
        <div class="summary-value" id="statRead">{read_count}</div>
        <div class="summary-sub">読了マーク付き</div>
      </button>
      <button type="button" class="summary-card" data-card-mode="downloaded" id="cardDownloaded">
        <div class="summary-label">ダウンロード済み</div>
        <div class="summary-value" id="statDownloaded">{downloaded_count}</div>
        <div class="summary-sub" id="statDownloadedRate">全体の {downloaded_rate}%</div>
      </button>
    </section>

    <section class="toolbar" aria-label="検索とフィルタ">
      <input type="search" id="searchInput" class="search-input" placeholder="タイトル・著者・ASIN・区分・端末名で検索..." />
      <select id="originSelect" class="control" aria-label="取得区分フィルタ">
        <option value="all">取得区分: すべて</option>
        <option value="__other__">Prime 等その他</option>
      </select>
      <select id="readSelect" class="control" aria-label="既読フィルタ">
        <option value="all">既読: すべて</option>
        <option value="既読">既読のみ</option>
        <option value="未読">未読のみ</option>
      </select>
      <div class="btn-group" role="group" aria-label="ダウンロード状態フィルタ">
        <button type="button" class="btn-tab active" data-status="all">すべて</button>
        <button type="button" class="btn-tab" data-status="downloaded">DL済み</button>
        <button type="button" class="btn-tab" data-status="not_downloaded">未DL</button>
      </div>
      <select id="deviceSelect" class="control" aria-label="端末フィルタ">
        <option value="all">すべての端末</option>
      </select>
      <select id="sortSelect" class="control" aria-label="並び替え">
        <option value="date_desc">取得日: 新しい順</option>
        <option value="date_asc">取得日: 古い順</option>
        <option value="title_asc">タイトル: 昇順</option>
        <option value="title_desc">タイトル: 降順</option>
        <option value="author_asc">著者: 昇順</option>
        <option value="origin_asc">取得区分順</option>
      </select>
      <div class="btn-group" role="group" aria-label="表示切替">
        <button type="button" class="btn-tab active" data-view="grid">カード</button>
        <button type="button" class="btn-tab" data-view="table">表</button>
      </div>
      <button type="button" id="exportCsvBtn" class="btn-export">絞り込み結果をCSV出力</button>
    </section>

    <div class="result-info">
      <span id="resultCount"></span>
      <span id="filterHint"></span>
    </div>

    <div id="gridView" class="grid"></div>
    <div id="tableView" class="table-wrap hidden">
      <table>
        <thead>
          <tr>
            <th>タイトル</th>
            <th>著者</th>
            <th>取得区分</th>
            <th>既読</th>
            <th>状態</th>
            <th>配信済み端末</th>
            <th>取得日</th>
            <th>ASIN</th>
          </tr>
        </thead>
        <tbody id="tableBody"></tbody>
      </table>
    </div>
    <div id="emptyState" class="empty hidden">条件に一致する書籍がありません。</div>
  </div>

  <script id="kindle-books-data" type="application/json">{embedded_json}</script>
  <script>
    (() => {{
      "use strict";

      const rawText = document.getElementById("kindle-books-data").textContent || "{{}}";
      const DATA = JSON.parse(rawText);
      const BOOKS = Array.isArray(DATA.books) ? DATA.books : [];
      const DEVICES = Array.isArray(DATA.devices) ? DATA.devices : [];
      const ORIGINS = Array.isArray(DATA.origins) ? DATA.origins : [];
      const META = DATA.meta || {{}};

      const state = {{
        query: "",
        origin: "all",
        read: "all",
        status: "all",
        device: "all",
        sort: "date_desc",
        view: "grid",
      }};

      const elMetaLine = document.getElementById("metaLine");
      const elStatTotal = document.getElementById("statTotal");
      const elStatPurchased = document.getElementById("statPurchased");
      const elStatBorrowedKu = document.getElementById("statBorrowedKu");
      const elStatOtherOrigin = document.getElementById("statOtherOrigin");
      const elStatRead = document.getElementById("statRead");
      const elStatDownloaded = document.getElementById("statDownloaded");
      const elStatDownloadedRate = document.getElementById("statDownloadedRate");
      const elSearch = document.getElementById("searchInput");
      const elOriginSelect = document.getElementById("originSelect");
      const elReadSelect = document.getElementById("readSelect");
      const elDeviceSelect = document.getElementById("deviceSelect");
      const elSortSelect = document.getElementById("sortSelect");
      const elResultCount = document.getElementById("resultCount");
      const elFilterHint = document.getElementById("filterHint");
      const elGrid = document.getElementById("gridView");
      const elTableWrap = document.getElementById("tableView");
      const elTableBody = document.getElementById("tableBody");
      const elEmpty = document.getElementById("emptyState");
      const elExportBtn = document.getElementById("exportCsvBtn");

      const sourceLabelMap = {{
        amazon_mycd_books: "Amazon MYCD (スマホ / iPad 同期)",
        kindle_for_pc_books: "Kindle for PC ローカルキャッシュ",
        demo_books: "デモデータ",
      }};
      const sourceLabel = sourceLabelMap[META.source] || META.source || "不明";
      elMetaLine.textContent = `データ元: ${{sourceLabel}} ／ 生成日時: ${{META.generated_at || ""}}`;

      const totalCount = BOOKS.length;
      const purchasedCount = BOOKS.filter((b) => b.originLabel === "購入済み").length;
      const kuCount = BOOKS.filter((b) => b.originLabel === "Kindle+").length;
      const otherCount = totalCount - purchasedCount - kuCount;
      const readCount = BOOKS.filter((b) => b.readStatus === "既読").length;
      const downloadedCount = BOOKS.filter((b) => b.downloaded).length;
      const rate = totalCount > 0 ? Math.round((downloadedCount / totalCount) * 100) : 0;

      elStatTotal.textContent = String(totalCount);
      elStatPurchased.textContent = String(purchasedCount);
      elStatBorrowedKu.textContent = String(kuCount);
      elStatOtherOrigin.textContent = String(otherCount);
      elStatRead.textContent = String(readCount);
      elStatDownloaded.textContent = String(downloadedCount);
      elStatDownloadedRate.textContent = `全体の ${{rate}}%`;

      ORIGINS.forEach((label) => {{
        const opt = document.createElement("option");
        opt.value = label;
        opt.textContent = label;
        elOriginSelect.appendChild(opt);
      }});
      DEVICES.forEach((dev) => {{
        const opt = document.createElement("option");
        opt.value = dev;
        opt.textContent = dev;
        elDeviceSelect.appendChild(opt);
      }});

      function createPlaceholder(title) {{
        const div = document.createElement("div");
        div.className = "cover-placeholder";
        const span = document.createElement("span");
        span.textContent = (title || "Kindle").slice(0, 14);
        div.appendChild(span);
        return div;
      }}

      function makeBadge(text, cls) {{
        const span = document.createElement("span");
        span.className = `badge ${{cls}}`;
        span.textContent = text;
        return span;
      }}

      function originBadgeClass(label) {{
        if (label === "購入済み") return "badge-purchase";
        if (label === "Kindle+") return "badge-ku";
        if (label === "Prime Reading") return "badge-prime";
        return "badge-other";
      }}

      function cardOriginClass(label) {{
        if (label === "Kindle+") return "origin-ku";
        if (label === "Prime Reading") return "origin-prime";
        return "";
      }}

      function getFilteredBooks() {{
        const q = state.query.trim().toLowerCase();
        const filtered = BOOKS.filter((b) => {{
          if (state.origin === "__other__") {{
            if (b.originLabel === "購入済み" || b.originLabel === "Kindle+") return false;
          }} else if (state.origin !== "all" && b.originLabel !== state.origin) {{
            return false;
          }}
          if (state.read !== "all" && b.readStatus !== state.read) return false;
          if (state.status === "downloaded" && !b.downloaded) return false;
          if (state.status === "not_downloaded" && b.downloaded) return false;
          if (state.device !== "all" && !(b.devices || []).includes(state.device)) return false;
          if (q) {{
            const hay = [
              b.title || "",
              b.authorsText || "",
              b.asin || "",
              b.originLabel || "",
              b.devicesText || "",
            ].join(" ").toLowerCase();
            if (!hay.includes(q)) return false;
          }}
          return true;
        }});

        filtered.sort((a, b) => {{
          switch (state.sort) {{
            case "date_asc":
              return (a.acquiredTimestamp || 0) - (b.acquiredTimestamp || 0) ||
                (a.title || "").localeCompare(b.title || "", "ja");
            case "title_asc":
              return (a.title || "").localeCompare(b.title || "", "ja");
            case "title_desc":
              return (b.title || "").localeCompare(a.title || "", "ja");
            case "author_asc":
              return (a.authorsText || "").localeCompare(b.authorsText || "", "ja") ||
                (a.title || "").localeCompare(b.title || "", "ja");
            case "origin_asc":
              return (a.originLabel || "").localeCompare(b.originLabel || "", "ja") ||
                (b.acquiredTimestamp || 0) - (a.acquiredTimestamp || 0);
            case "date_desc":
            default:
              return (b.acquiredTimestamp || 0) - (a.acquiredTimestamp || 0) ||
                (a.title || "").localeCompare(b.title || "", "ja");
          }}
        }});
        return filtered;
      }}

      function renderCards(list) {{
        elGrid.innerHTML = "";
        const frag = document.createDocumentFragment();
        list.forEach((b) => {{
          const card = document.createElement("article");
          const oc = cardOriginClass(b.originLabel);
          card.className = oc ? `card ${{oc}}` : "card";

          const body = document.createElement("div");
          body.className = "card-body";

          const coverWrap = document.createElement("div");
          coverWrap.className = "cover-wrap";
          if (b.coverUrl) {{
            const img = document.createElement("img");
            img.src = b.coverUrl;
            img.alt = b.title || "";
            img.loading = "lazy";
            img.addEventListener("error", () => {{
              coverWrap.innerHTML = "";
              coverWrap.appendChild(createPlaceholder(b.title));
            }});
            coverWrap.appendChild(img);
          }} else {{
            coverWrap.appendChild(createPlaceholder(b.title));
          }}

          const info = document.createElement("div");
          info.className = "card-info";

          const h2 = document.createElement("h2");
          h2.className = "card-title";
          const titleLink = document.createElement("a");
          titleLink.href = b.amazonUrl || "#";
          titleLink.target = "_blank";
          titleLink.rel = "noopener noreferrer";
          titleLink.textContent = b.title || "";
          h2.appendChild(titleLink);

          const author = document.createElement("div");
          author.className = "card-author";
          author.textContent = b.authorsText || "著者情報なし";

          const badges = document.createElement("div");
          badges.className = "badges";
          badges.appendChild(makeBadge(b.originLabel || "不明", originBadgeClass(b.originLabel)));
          if (b.readStatus) {{
            badges.appendChild(makeBadge(b.readStatus, "badge-read"));
          }}
          badges.appendChild(
            makeBadge(
              b.downloaded ? "ダウンロード済み" : "未ダウンロード",
              b.downloaded ? "badge-ok" : "badge-pending"
            )
          );
          (b.devices || []).forEach((dev) => {{
            badges.appendChild(makeBadge(dev, "badge-dev"));
          }});

          info.appendChild(h2);
          info.appendChild(author);
          info.appendChild(badges);
          body.appendChild(coverWrap);
          body.appendChild(info);

          const footer = document.createElement("div");
          footer.className = "card-footer";
          const dateSpan = document.createElement("span");
          dateSpan.textContent = b.acquiredDate ? `取得: ${{b.acquiredDate}}` : `ASIN: ${{b.asin}}`;
          const link = document.createElement("a");
          link.href = b.amazonUrl || "#";
          link.target = "_blank";
          link.rel = "noopener noreferrer";
          link.textContent = "Amazonで見る ↗";
          footer.appendChild(dateSpan);
          footer.appendChild(link);

          card.appendChild(body);
          card.appendChild(footer);
          frag.appendChild(card);
        }});
        elGrid.appendChild(frag);
      }}

      function renderTable(list) {{
        elTableBody.innerHTML = "";
        const frag = document.createDocumentFragment();
        list.forEach((b) => {{
          const tr = document.createElement("tr");

          const tdTitle = document.createElement("td");
          const a = document.createElement("a");
          a.href = b.amazonUrl || "#";
          a.target = "_blank";
          a.rel = "noopener noreferrer";
          a.textContent = b.title || "";
          tdTitle.appendChild(a);

          const tdAuthor = document.createElement("td");
          tdAuthor.textContent = b.authorsText || "";

          const tdOrigin = document.createElement("td");
          tdOrigin.style.whiteSpace = "nowrap";
          tdOrigin.appendChild(makeBadge(b.originLabel || "不明", originBadgeClass(b.originLabel)));

          const tdRead = document.createElement("td");
          tdRead.style.whiteSpace = "nowrap";
          tdRead.textContent = b.readStatus || "";

          const tdStatus = document.createElement("td");
          tdStatus.appendChild(
            makeBadge(
              b.downloaded ? "ダウンロード済み" : "未ダウンロード",
              b.downloaded ? "badge-ok" : "badge-pending"
            )
          );

          const tdDev = document.createElement("td");
          tdDev.textContent = b.devicesText || "";

          const tdDate = document.createElement("td");
          tdDate.style.whiteSpace = "nowrap";
          tdDate.textContent = b.acquiredDate || "";

          const tdAsin = document.createElement("td");
          tdAsin.style.whiteSpace = "nowrap";
          tdAsin.textContent = b.asin || "";

          tr.appendChild(tdTitle);
          tr.appendChild(tdAuthor);
          tr.appendChild(tdOrigin);
          tr.appendChild(tdRead);
          tr.appendChild(tdStatus);
          tr.appendChild(tdDev);
          tr.appendChild(tdDate);
          tr.appendChild(tdAsin);
          frag.appendChild(tr);
        }});
        elTableBody.appendChild(frag);
      }}

      function syncControls() {{
        elOriginSelect.value = state.origin;
        elReadSelect.value = state.read;
        document.querySelectorAll("[data-status]").forEach((btn) => {{
          btn.classList.toggle("active", btn.getAttribute("data-status") === state.status);
        }});
        document.querySelectorAll("[data-view]").forEach((btn) => {{
          btn.classList.toggle("active", btn.getAttribute("data-view") === state.view);
        }});
        document.querySelectorAll("[data-card-mode]").forEach((card) => {{
          const mode = card.getAttribute("data-card-mode");
          const isActive =
            (mode === "all" && state.origin === "all" && state.read === "all" && state.status === "all") ||
            (mode === "purchased" && state.origin === "購入済み") ||
            (mode === "ku" && state.origin === "Kindle+") ||
            (mode === "other_origin" && state.origin === "__other__") ||
            (mode === "read" && state.read === "既読") ||
            (mode === "downloaded" && state.status === "downloaded");
          card.classList.toggle("active", isActive);
        }});
      }}

      function render() {{
        syncControls();
        const list = getFilteredBooks();
        elResultCount.textContent = `${{list.length}} 件表示中（全 ${{totalCount}} 件）`;
        const hints = [];
        if (state.origin === "__other__") hints.push("区分: Prime 等その他");
        else if (state.origin !== "all") hints.push(`区分: ${{state.origin}}`);
        if (state.read !== "all") hints.push(`既読: ${{state.read}}`);
        if (state.device !== "all") hints.push(`端末: ${{state.device}}`);
        elFilterHint.textContent = hints.length > 0 ? `絞り込み: ${{hints.join(" / ")}}` : "";

        if (list.length === 0) {{
          elGrid.classList.add("hidden");
          elTableWrap.classList.add("hidden");
          elEmpty.classList.remove("hidden");
          return;
        }}
        elEmpty.classList.add("hidden");

        if (state.view === "grid") {{
          elGrid.classList.remove("hidden");
          elTableWrap.classList.add("hidden");
          renderCards(list);
        }} else {{
          elGrid.classList.add("hidden");
          elTableWrap.classList.remove("hidden");
          renderTable(list);
        }}
      }}

      function csvEscape(value) {{
        const s = String(value ?? "");
        if (/[",\\r\\n]/.test(s)) {{
          return '"' + s.replace(/"/g, '""') + '"';
        }}
        return s;
      }}

      function exportFilteredCsv() {{
        const list = getFilteredBooks();
        const headers = {json.dumps(BOOKS_CSV_HEADERS, ensure_ascii=False)};
        const rows = [headers.map(csvEscape).join(",")];
        list.forEach((b) => {{
          rows.push([
            b.title || "",
            b.authorsText || "",
            b.originLabel || "",
            b.originType || "",
            b.readStatus || "",
            b.downloaded ? "ダウンロード済み" : "未ダウンロード",
            b.devicesText || "",
            b.acquiredDate || "",
            b.asin || "",
            b.amazonUrl || "",
            b.coverUrl || "",
          ].map(csvEscape).join(","));
        }});
        const bom = "\\uFEFF";
        const blob = new Blob([bom + rows.join("\\r\\n")], {{ type: "text/csv;charset=utf-8;" }});
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = "kindle_books_filtered.csv";
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(() => URL.revokeObjectURL(url), 5000);
      }}

      elSearch.addEventListener("input", (e) => {{
        state.query = e.target.value;
        render();
      }});
      elOriginSelect.addEventListener("change", (e) => {{
        state.origin = e.target.value;
        render();
      }});
      elReadSelect.addEventListener("change", (e) => {{
        state.read = e.target.value;
        render();
      }});
      elDeviceSelect.addEventListener("change", (e) => {{
        state.device = e.target.value;
        render();
      }});
      elSortSelect.addEventListener("change", (e) => {{
        state.sort = e.target.value;
        render();
      }});
      document.querySelectorAll("[data-status]").forEach((btn) => {{
        btn.addEventListener("click", () => {{
          state.status = btn.getAttribute("data-status") || "all";
          render();
        }});
      }});
      document.querySelectorAll("[data-card-mode]").forEach((card) => {{
        card.addEventListener("click", () => {{
          const mode = card.getAttribute("data-card-mode");
          state.origin = "all";
          state.read = "all";
          state.status = "all";
          if (mode === "purchased") state.origin = "購入済み";
          else if (mode === "ku") state.origin = "Kindle+";
          else if (mode === "other_origin") state.origin = "__other__";
          else if (mode === "read") state.read = "既読";
          else if (mode === "downloaded") state.status = "downloaded";
          render();
        }});
      }});
      document.querySelectorAll("[data-view]").forEach((btn) => {{
        btn.addEventListener("click", () => {{
          state.view = btn.getAttribute("data-view") || "grid";
          render();
        }});
      }});
      elExportBtn.addEventListener("click", exportFilteredCsv);

      render();
    }})();
  </script>
</body>
</html>
"""


def write_html(
    samples: list[KindleSample],
    path: Path,
    meta: dict[str, Any] | None = None,
    all_devices: list[str] | None = None,
) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    devices = list(all_devices) if all_devices is not None else sorted(
        {d for s in samples for d in s.downloaded_devices}
    )
    merged_meta = dict(meta or {})
    merged_meta.setdefault(
        "generated_at",
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    )
    if merged_meta.get("mode") == "books":
        html_text = _render_books_html(samples, devices, merged_meta)
    else:
        html_text = _render_html(samples, devices, merged_meta)
    path.write_text(html_text, encoding="utf-8")


def find_latest_raw_json(mode: str = "samples") -> Path | None:
    prefix = "kindle_books_raw" if mode == "books" else "kindle_samples_raw"
    candidates: list[Path] = []
    direct = [
        Path(f"{prefix}.json"),
        SCRIPT_DIR / f"{prefix}.json",
    ]
    for p in direct:
        if p.is_file():
            candidates.append(p)
    downloads_dir = Path.home() / "Downloads"
    if downloads_dir.is_dir():
        for match in glob.glob(str(downloads_dir / f"{prefix}*.json")):
            p = Path(match)
            if p.is_file():
                candidates.append(p)
    if not candidates:
        return None
    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[0]


def _copy_text_to_clipboard(text: str) -> bool:
    if os.name != "nt":
        return False
    import tempfile

    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile("w", encoding="utf-8", suffix=".js", delete=False) as tf:
            tf.write(text)
            tmp_path = Path(tf.name)
        escaped_path = str(tmp_path).replace("'", "''")
        ps_cmd = (
            f"Get-Content -LiteralPath '{escaped_path}' -Raw -Encoding UTF8 "
            "| Set-Clipboard"
        )
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_cmd],
            check=True,
            capture_output=True,
            text=True,
        )
        return True
    except Exception:
        try:
            proc = subprocess.Popen(["clip"], stdin=subprocess.PIPE)
            proc.communicate(input=text.encode("utf-16le"))
            return proc.returncode == 0
        except Exception:
            return False
    finally:
        if tmp_path is not None:
            tmp_path.unlink(missing_ok=True)


def copy_books_js_to_clipboard() -> None:
    if not BOOKS_JS_SCRIPT_PATH.is_file():
        print(f"エラー: JSファイルが見つかりません: {BOOKS_JS_SCRIPT_PATH}", file=sys.stderr)
        sys.exit(1)

    text = BOOKS_JS_SCRIPT_PATH.read_text(encoding="utf-8")
    copied = _copy_text_to_clipboard(text)

    print("=" * 64)
    if copied:
        print("所有本抽出用 JavaScript をクリップボードにコピーしました！")
    else:
        print(f"クリップボードへのコピーに失敗しました。手動で開いてください: {BOOKS_JS_SCRIPT_PATH}")
    print("=" * 64)
    print("【手順（購入済み＋Kindle+／Prime Reading貸出中の全所有本を取得）】")
    print("1. PC ブラウザで Amazon にログインし、以下を開く:")
    print(f"   {MYCD_URL}")
    print("2. F12 キーを押して DevTools →「Console」タブを開く")
    print("3. 貼り付けて Enter（初回に貼り付け警告が出たら allow pasting と入力）")
    print("4. kindle_books_raw.json が自動ダウンロードされる")
    print("5. 次のコマンドを実行して CSV / HTML を生成:")
    print("   python lister.py --books --open")
    print("=" * 64)


def copy_js_to_clipboard() -> None:
    if not JS_SCRIPT_PATH.is_file():
        print(f"エラー: JSファイルが見つかりません: {JS_SCRIPT_PATH}", file=sys.stderr)
        sys.exit(1)

    text = JS_SCRIPT_PATH.read_text(encoding="utf-8")
    copied = _copy_text_to_clipboard(text)

    print("=" * 64)
    if copied:
        print("抽出用 JavaScript をクリップボードにコピーしました！")
    else:
        print(f"クリップボードへのコピーに失敗しました。手動で開いてください: {JS_SCRIPT_PATH}")
    print("=" * 64)
    print("【手順（スマホ / iPad の Kindle ライブラリと同一の内容を取得）】")
    print("1. PC ブラウザで Amazon にログインし、以下を開く:")
    print(f"   {MYCD_URL}")
    print("2. F12 キーを押して DevTools →「Console」タブを開く")
    print("3. 貼り付けて Enter（初回に貼り付け警告が出たら allow pasting と入力）")
    print("4. kindle_samples_raw.json が自動ダウンロードされる")
    print("5. 次のコマンドを実行して CSV / HTML を生成:")
    print("   python lister.py --open")
    print("=" * 64)


def copy_points_js_to_clipboard(
    samples: list[KindleSample],
    limit: int = 100,
    concurrency: int = 4,
) -> None:
    unchecked = [s.asin for s in samples if not s.points_checked_at]
    pool = unchecked if unchecked else [s.asin for s in samples]
    label = "未確認" if unchecked else "全件（再確認）"
    selected = pool[:limit] if limit > 0 else pool
    if not selected:
        print("エラー: 対象のサンプル ASIN が見つかりません。", file=sys.stderr)
        sys.exit(1)

    code = _build_points_js_with_asins(
        selected,
        max_count=0 if limit == 0 else limit,
        concurrency=concurrency,
    )
    copied = _copy_text_to_clipboard(code)

    print("=" * 64)
    if copied:
        print(f"ポイント・セール取得用 JavaScript をコピーしました！（対象: {label} {len(selected)} 件 / {max(1, concurrency)}並列 / 未確認残り {len(unchecked)} 件）")
    else:
        print(f"クリップボードへのコピーに失敗しました。HTML 上のコピーボタンか {POINTS_JS_PATH} を使ってください。")
    print("=" * 64)
    print("【手順（50%ポイント還元・セールチェック）】")
    print(f"1. PC ブラウザで Amazon.co.jp にログインした状態で {AMAZON_HOME_URL} を開く")
    print("2. F12 キー →「Console」タブを開いて貼り付け・Enter（途中停止保存は stopKindlePoints()）")
    print("3. kindle_points.json が自動ダウンロードされる（CAPTCHA検出時は途中保存して安全停止）")
    print("4. 次のコマンドを実行して一覧 HTML / CSV に反映（既存キャッシュに自動マージ）:")
    print("   python lister.py --open")
    print("=" * 64)


def inspect_json(path: Path) -> None:
    data = json.loads(path.read_text(encoding="utf-8"))
    print(f"ファイル: {path}")
    print(f"トップレベルキー: {list(data.keys()) if isinstance(data, dict) else type(data).__name__}")
    if not isinstance(data, dict):
        return
    devices = data.get("devices") if isinstance(data.get("devices"), list) else []
    print(f"登録端末数: {len(devices)}")
    for idx, dev in enumerate(devices[:20]):
        if isinstance(dev, dict):
            name = dev.get("deviceAccountName") or dev.get("deviceName") or dev.get("deviceType") or ""
            serial = dev.get("deviceSerialNumber") or dev.get("serialNumber") or ""
            print(f"  [{idx}] {name} (serial={serial})")
    items = data.get("items") if isinstance(data.get("items"), list) else []
    print(f"アイテム数: {len(items)}")
    if items and isinstance(items[0], dict):
        first = items[0]
        print(f"先頭アイテムのキー: {list(first.keys())}")
        print(f"  asin: {first.get('asin')}")
        print(f"  title: {first.get('title')}")
        print(f"  originType: {first.get('originType')}")
        print(f"  targetDevices: {json.dumps(first.get('targetDevices'), ensure_ascii=False)}")
        print(f"  deliveredDevices: {json.dumps(first.get('deliveredDevices'), ensure_ascii=False)}")


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Kindle サンプルを一覧化し、50%ポイント還元・セール表示付きの CSV / HTML を出力します。"
    )
    parser.add_argument(
        "input",
        nargs="?",
        help="抽出済み JSON ファイルパス（省略時は自動検出）",
    )
    parser.add_argument(
        "--from-pc",
        action="store_true",
        help="Windows 版 Kindle for PC のローカルデータから読み込む",
    )
    parser.add_argument(
        "--xml-path",
        type=Path,
        default=None,
        help="KindleSyncMetadataCache.xml のパスを手動指定",
    )
    parser.add_argument(
        "--content-dir",
        type=Path,
        default=None,
        help="My Kindle Content フォルダのパスを手動指定",
    )
    parser.add_argument(
        "--demo",
        action="store_true",
        help="ダミーデータ（12件・ポイント還元・セール例あり）で CSV / HTML を生成",
    )
    parser.add_argument(
        "--books",
        action="store_true",
        help="所有本モード（購入済み＋Kindle+／Prime Reading貸出中をサンプルと別ファイルで一覧化）",
    )
    parser.add_argument(
        "--copy-js",
        action="store_true",
        help="extract_kindle_samples.js をクリップボードにコピーして手順を表示",
    )
    parser.add_argument(
        "--copy-books-js",
        action="store_true",
        help="extract_kindle_books.js をクリップボードにコピーして手順を表示",
    )
    parser.add_argument(
        "--only-purchased",
        action="store_true",
        help="所有本モードで購入済みのみ出力",
    )
    parser.add_argument(
        "--copy-points-js",
        nargs="?",
        const=100,
        type=int,
        default=None,
        help="未確認サンプルの先頭 N 件（デフォルト: 100, 0 で全未確認分）のポイント・セール取得 JS をコピー",
    )
    parser.add_argument(
        "--concurrency",
        type=int,
        default=4,
        help="ポイント・セール取得 JS の同時並列数（デフォルト: 4）",
    )
    parser.add_argument(
        "--points",
        type=Path,
        nargs="*",
        default=None,
        help="ポイント・セール JSON ファイルパス（省略時は自動検出してキャッシュにマージ）",
    )
    parser.add_argument(
        "--point-threshold",
        type=int,
        default=DEFAULT_POINT_THRESHOLD,
        help=f"50%%還元対象とみなすしきい値 %%（デフォルト: {DEFAULT_POINT_THRESHOLD}）",
    )
    parser.add_argument(
        "--sale-threshold",
        type=int,
        default=DEFAULT_SALE_THRESHOLD,
        help=f"セール対象とみなす割引率しきい値 %%（デフォルト: {DEFAULT_SALE_THRESHOLD}）",
    )
    parser.add_argument(
        "--only-50-point",
        action="store_true",
        help="50%%ポイント還元対象（しきい値以上）のみ出力",
    )
    parser.add_argument(
        "--only-sale",
        action="store_true",
        help="セール対象のみ出力",
    )
    parser.add_argument(
        "--only-deals",
        action="store_true",
        help="50%%ポイント還元対象またはセール対象のみ出力",
    )
    parser.add_argument(
        "--only-kindle-plus",
        "--only-ku",
        dest="only_kindle_plus",
        action="store_true",
        help="Kindle+（旧 Kindle Unlimited）対象のみ出力",
    )
    parser.add_argument(
        "--inspect",
        action="store_true",
        help="入力 JSON の構造を診断表示して終了",
    )
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=DEFAULT_OUT_DIR,
        help=f"出力先ディレクトリ（デフォルト: {DEFAULT_OUT_DIR}）",
    )
    parser.add_argument(
        "--csv-name",
        default=None,
        help="CSV ファイル名（デフォルト: サンプル=kindle_samples.csv / 所有本=kindle_books.csv）",
    )
    parser.add_argument(
        "--html-name",
        default=None,
        help="HTML ファイル名（デフォルト: サンプル=kindle_samples.html / 所有本=kindle_books.html）",
    )
    parser.add_argument(
        "--only-downloaded",
        action="store_true",
        help="ダウンロード済みのサンプルのみ出力",
    )
    parser.add_argument(
        "--open",
        action="store_true",
        help="生成した HTML をブラウザで開く",
    )
    return parser


def _load_samples_from_args(args: argparse.Namespace) -> tuple[list[KindleSample], list[str], dict[str, Any]]:
    mode = "books" if getattr(args, "books", False) else "samples"
    meta: dict[str, Any] = {
        "mode": mode,
        "point_threshold": args.point_threshold,
        "sale_threshold": args.sale_threshold,
    }
    if args.demo:
        if mode == "books":
            raw_data = build_demo_books_data()
            samples, all_devices = parse_mycd_json(raw_data, mode="books")
            meta["source"] = "demo_books"
            return samples, all_devices, meta
        raw_data = build_demo_data()
        samples, all_devices = parse_mycd_json(raw_data, mode="samples")
        meta["source"] = "demo"
        apply_points_to_samples(
            samples,
            build_demo_points(),
            threshold=args.point_threshold,
            sale_threshold=args.sale_threshold,
        )
        return samples, all_devices, meta

    if args.from_pc:
        samples, all_devices = parse_kindle_for_pc(
            xml_path=args.xml_path,
            content_dir=args.content_dir,
            mode=mode,
        )
        meta["source"] = "kindle_for_pc_books" if mode == "books" else "kindle_for_pc"
    else:
        input_path = Path(args.input) if args.input else find_latest_raw_json(mode=mode)
        if input_path is None or not input_path.is_file():
            if mode == "books":
                raise FileNotFoundError(
                    "kindle_books_raw.json が見つかりません。\n"
                    "先に以下を実行して抽出用 JS を取得し、Amazon の「コンテンツと端末の管理」で実行してください:\n"
                    "  python lister.py --copy-books-js\n"
                    "動作確認だけ試す場合:\n"
                    "  python lister.py --books --demo --open"
                )
            raise FileNotFoundError(
                "kindle_samples_raw.json が見つかりません。\n"
                "先に以下を実行して抽出用 JS を取得し、Amazon の「コンテンツと端末の管理」で実行してください:\n"
                "  python lister.py --copy-js\n"
                "動作確認だけ試す場合:\n"
                "  python lister.py --demo --open"
            )
        raw_data = json.loads(input_path.read_text(encoding="utf-8"))
        samples, all_devices = parse_mycd_json(raw_data, mode=mode)
        default_src = "amazon_mycd_books" if mode == "books" else "amazon_mycd"
        meta["source"] = str(raw_data.get("source") or default_src)
        meta["input_file"] = str(input_path)

    if mode == "samples":
        cache_path = args.out_dir / POINTS_CACHE_FILENAME
        points_paths = list(args.points) if args.points is not None else find_points_json_files(args.out_dir)
        points_map = load_and_merge_points(points_paths, cache_path=cache_path)
        if points_map:
            apply_points_to_samples(
                samples,
                points_map,
                threshold=args.point_threshold,
                sale_threshold=args.sale_threshold,
            )

    return samples, all_devices, meta


def main(argv: list[str] | None = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    if args.copy_js:
        copy_js_to_clipboard()
        return 0

    if args.copy_books_js:
        copy_books_js_to_clipboard()
        return 0

    mode = "books" if args.books else "samples"

    if args.inspect:
        target = Path(args.input) if args.input else find_latest_raw_json(mode=mode)
        if target is None or not target.is_file():
            expected = "kindle_books_raw.json" if mode == "books" else "kindle_samples_raw.json"
            print(
                f"エラー: 検査対象の {expected} が見つかりません。",
                file=sys.stderr,
            )
            return 1
        inspect_json(target)
        return 0

    try:
        samples, all_devices, meta = _load_samples_from_args(args)
    except FileNotFoundError as exc:
        print(f"エラー: {exc}", file=sys.stderr)
        return 1

    if args.copy_points_js is not None:
        copy_points_js_to_clipboard(
            samples,
            limit=args.copy_points_js,
            concurrency=args.concurrency,
        )
        return 0

    if args.only_downloaded:
        samples = [s for s in samples if s.downloaded]
    if args.only_purchased:
        samples = [s for s in samples if _origin_type_label(s.origin_type) == "購入済み"]
    if args.only_50_point:
        samples = [s for s in samples if s.is_high_point]
    if args.only_sale:
        samples = [s for s in samples if s.is_on_sale]
    if args.only_deals:
        samples = [s for s in samples if s.is_high_point or s.is_on_sale]
    if args.only_kindle_plus:
        samples = [s for s in samples if s.is_ku]

    csv_name = args.csv_name or ("kindle_books.csv" if mode == "books" else "kindle_samples.csv")
    html_name = args.html_name or ("kindle_books.html" if mode == "books" else "kindle_samples.html")
    csv_path = args.out_dir / csv_name
    html_path = args.out_dir / html_name
    write_csv(samples, csv_path, mode=mode)
    write_html(samples, html_path, meta=meta, all_devices=all_devices)

    downloaded_count = sum(1 for s in samples if s.downloaded)
    if mode == "books":
        purchased_count = sum(1 for s in samples if _origin_type_label(s.origin_type) == "購入済み")
        ku_count = sum(1 for s in samples if _origin_type_label(s.origin_type) == "Kindle+")
        other_count = len(samples) - purchased_count - ku_count
        read_count = sum(1 for s in samples if s.read_status == "既読")
        print(
            f"出力完了: 所有本 全 {len(samples)} 件"
            f"（購入済み: {purchased_count} 件 / Kindle+貸出中: {ku_count} 件"
            f" / その他: {other_count} 件 / 既読: {read_count} 件 / DL済み: {downloaded_count} 件）"
        )
    else:
        high_point_count = sum(1 for s in samples if s.is_high_point)
        sale_count = sum(1 for s in samples if s.is_on_sale)
        ku_count = sum(1 for s in samples if s.is_ku)
        checked_count = sum(1 for s in samples if s.points_checked_at)
        print(
            f"出力完了: 全 {len(samples)} 件"
            f"（🔥50%還元: {high_point_count} 件 / 🏷️セール対象: {sale_count} 件"
            f" / 📚Kindle+: {ku_count} 件 / 確認済み: {checked_count} 件 / DL済み: {downloaded_count} 件）"
        )
    print(f"  CSV : {csv_path.resolve()}")
    print(f"  HTML: {html_path.resolve()}")

    if args.open:
        webbrowser.open(html_path.resolve().as_uri())

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
