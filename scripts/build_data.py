#!/usr/bin/env python3
"""業務王問卷匯出 Excel → 戰情網頁資料 (data/stores.json + photos/*.jpg)

用法：
    python scripts/build_data.py 問卷匯出.xlsx

- 讀取問卷欄位（店家、地址、型態、冰箱排面數…）
- 抽出 Excel 內嵌照片，壓縮成 JPG 放到 photos/
- 地址轉經緯度（OpenStreetMap Nominatim，結果快取在 data/geocode_cache.json，
  找不到門牌時退回路段，再退回行政區中心點）
"""
import hashlib
import io
import json
import math
import os
import re
import sys
import time
import zipfile
from datetime import datetime, timezone, timedelta
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
import requests
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
PHOTOS = ROOT / "photos"
CACHE_FILE = DATA / "geocode_cache.json"
TW = timezone(timedelta(hours=8))

# 照片欄位（0-based column index → 類別）
PHOTO_COLS = {49: "display", 50: "promo", 51: "store", 52: "activity"}
TTL_ITEMS_COLS = range(19, 31)   # 0.6L金牌 … 0.33L台罐
COMP_ITEMS_COLS = range(31, 41)  # 海尼根 … 虎牌冰釀


def norm(s):
    if s is None:
        return ""
    s = str(s).strip()
    # 全形數字/符號 → 半形
    s = s.translate({ord(c): ord(c) - 0xFEE0 for c in "０１２３４５６７８９－（）"})
    return s.replace("臺", "台")


def num(v):
    if v is None or v == "" or v == "-":
        return 0
    try:
        return float(v) if not float(v).is_integer() else int(float(v))
    except (TypeError, ValueError):
        return 0


ADDR_RE = re.compile(r"^(?P<county>..[市縣])(?P<town>.{1,3}?[區鎮鄉市])(?P<rest>.*)$")
CN_NUM = {"1": "一", "2": "二", "3": "三", "4": "四", "5": "五", "6": "六", "7": "七", "8": "八", "9": "九"}


def parse_addr(addr):
    a = norm(addr).replace(" ", "")
    a = re.sub(r"^\d{3,6}", "", a)  # 郵遞區號
    m = ADDR_RE.match(a)
    if not m:
        return None, None, a
    return m["county"], m["town"], m["rest"]


def street_variants(county, town, rest):
    """由精確到粗略的查詢字串。回傳 [(precision, query)]"""
    rest = re.sub(r"(\d+)樓.*$", "", rest)
    rest = re.sub(r"[之\-]\d+號?$", "號", rest)
    out = []
    m = re.match(r"^(.*?[路街道])([\d一二三四五六七八九]段)?(\d+巷)?(\d+弄)?(\d+)號", rest)
    if m:
        road, sec = m.group(1), m.group(2) or ""
        sec_cn = (CN_NUM.get(sec[0], sec[0]) + "段") if sec else ""
        lane = (m.group(3) or "") + (m.group(4) or "")
        no = m.group(5)
        out.append(("door", {"street": f"{no} {road}{sec_cn}{lane}", "city": town, "state": county}))
        out.append(("door", {"street": f"{no} {road}{sec_cn}{lane}", "county": town, "city": county}))
        out.append(("street", f"{road}{sec_cn}, {town}, {county}"))
        if sec_cn:
            out.append(("street", f"{road}, {town}, {county}"))
    else:
        m2 = re.match(r"^(.*?[路街道村里])", rest)
        if m2:
            out.append(("street", f"{m2.group(1)}, {town}, {county}"))
    return out


class Geocoder:
    def __init__(self):
        self.cache = json.loads(CACHE_FILE.read_text("utf-8")) if CACHE_FILE.exists() else {}
        self.session = requests.Session()
        self.session.headers["User-Agent"] = "ttl-channel-warroom/1.0 (internal dashboard)"
        self.last = 0.0
        self.online = True

    def _query(self, q):
        """q: 字串（自由查詢）或 dict（結構化查詢）"""
        if not self.online:
            return None
        wait = 1.1 - (time.time() - self.last)
        if wait > 0:
            time.sleep(wait)
        self.last = time.time()
        try:
            r = self.session.get(
                "https://nominatim.openstreetmap.org/search",
                params={**(q if isinstance(q, dict) else {"q": q}),
                        "format": "json", "limit": 1, "countrycodes": "tw", "accept-language": "zh-TW"},
                timeout=20,
            )
            r.raise_for_status()
            js = r.json()
        except Exception as e:  # 網路不通就全部改用行政區中心
            print("  geocode offline:", e)
            self.online = False
            return None
        return (float(js[0]["lat"]), float(js[0]["lon"])) if js else None

    def locate(self, addr, county, town, rest):
        key = norm(addr)
        hit = self.cache.get(key)
        if hit and hit.get("precision") in ("door", "street", "manual"):
            return hit
        for precision, q in street_variants(county, town, rest):
            ll = self._query(q)
            if ll:
                hit = {"lat": ll[0], "lng": ll[1], "precision": precision,
                       "q": q if isinstance(q, str) else " ".join(q.values())}
                self.cache[key] = hit
                return hit
        if self.online:
            # 查過但找不到：記下來，避免每天重查
            self.cache[key] = {"precision": "town"}
        return {"precision": "town"}

    def save(self):
        CACHE_FILE.write_text(json.dumps(self.cache, ensure_ascii=False, indent=1), "utf-8")


def extract_images(xlsx_path):
    """回傳 {(row0, col0): [media bytes,...]}（row0 為 0-based 工作表列）"""
    z = zipfile.ZipFile(xlsx_path)
    names = z.namelist()
    ns = {
        "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    out = {}
    for d in [n for n in names if re.match(r"xl/drawings/drawing\d+\.xml$", n)]:
        rels_name = d.replace("drawings/", "drawings/_rels/") + ".rels"
        rels = {}
        if rels_name in names:
            for rel in ET.fromstring(z.read(rels_name)):
                rels[rel.get("Id")] = "xl/" + rel.get("Target").replace("../", "")
        root = ET.fromstring(z.read(d))
        for anchor in root:
            frm = anchor.find("xdr:from", ns)
            blip = anchor.find(".//a:blip", ns)
            if frm is None or blip is None:
                continue
            col = int(frm.find("xdr:col", ns).text)
            row = int(frm.find("xdr:row", ns).text)
            target = rels.get(blip.get("{%s}embed" % ns["r"]))
            if target and target in names:
                out.setdefault((row, col), []).append(z.read(target))
    return out


def save_photo(blob):
    h = hashlib.sha1(blob).hexdigest()[:16]
    p = PHOTOS / f"{h}.jpg"
    if not p.exists():
        im = Image.open(io.BytesIO(blob))
        im = im.convert("RGB")
        im.thumbnail((900, 900))
        im.save(p, "JPEG", quality=72, optimize=True, progressive=True)
    return f"photos/{h}.jpg"


def main(xlsx_path):
    DATA.mkdir(parents=True, exist_ok=True)
    PHOTOS.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    h1, h2 = rows[0], rows[1]
    ttl_names = [h2[i] for i in TTL_ITEMS_COLS]
    comp_names = [h2[i] for i in COMP_ITEMS_COLS]
    images = extract_images(xlsx_path)
    geo = Geocoder()

    stores = []
    used_photos = set()
    for ridx, r in enumerate(rows[2:], start=2):
        if not r or not r[5]:
            continue
        raw_name = norm(r[5])
        gm = re.match(r"^\(([A-Z])級\)\s*(.*)$", raw_name)
        grade, name = (gm.group(1), gm.group(2)) if gm else ("", raw_name)
        county, town, rest = parse_addr(r[11])
        loc = geo.locate(r[11], county, town, rest) if county else {"precision": "town"}
        photos = {}
        for col, cat in PHOTO_COLS.items():
            for blob in images.get((ridx, col), []):
                try:
                    path = save_photo(blob)
                except Exception as e:
                    print("  photo error", raw_name, e)
                    continue
                used_photos.add(path)
                photos.setdefault(cat, []).append(path)
        stores.append({
            "id": norm(r[6]) or f"row{ridx}",
            "name": name,
            "grade": grade,
            "address": norm(r[11]),
            "county": county or "",
            "town": town or "",
            "type": norm(r[18]) or norm(r[3]),
            "phone": norm(r[10]),
            "area": norm(r[12]),
            "office": norm(r[15]),
            "sales": norm(r[14]).split("-")[0],
            "visit": norm(r[2]),
            "ttlFacings": num(r[46]),
            # 空白 = 未填（不是 0），前端不列入佔有率計算
            "compFacings": None if r[47] in (None, "") else num(r[47]),
            "ttlGold": num(r[44]),
            "compGold": None if r[45] in (None, "") else num(r[45]),
            "seats": num(r[48]),
            "fridges": [num(r[41]), num(r[42]), num(r[43])],
            "ttlItems": [n for i, n in zip(TTL_ITEMS_COLS, ttl_names) if r[i]],
            "compItems": [n for i, n in zip(COMP_ITEMS_COLS, comp_names) if r[i]],
            "note": norm(r[53]) if len(r) > 53 else "",
            "photos": photos,
            "lat": loc.get("lat"),
            "lng": loc.get("lng"),
            "precision": loc.get("precision", "town"),
        })
    geo.save()

    # 同一店家多次拜訪 → 保留最新一筆
    latest = {}
    for s in stores:
        k = s["id"]
        if k not in latest or s["visit"] >= latest[k]["visit"]:
            latest[k] = s
    stores = list(latest.values())

    # 安全檢查：店家數比現有資料少太多 → 多半是匯出檔格式不對，不覆蓋網頁
    old_file = DATA / "stores.json"
    if old_file.exists() and not os.environ.get("FORCE_UPDATE"):
        old_n = len(json.loads(old_file.read_text("utf-8")).get("stores", []))
        if old_n and len(stores) < old_n * 0.6:
            sys.exit(f"⚠ 新檔只解析出 {len(stores)} 家（現有 {old_n} 家），疑似格式不符，本次不更新網頁")

    # 清掉不再使用的舊照片（若這次匯出檔沒有任何照片，就保留舊照片避免誤刪）
    if not images:
        print("⚠ 匯出檔內沒有照片，保留既有照片")
    for p in (PHOTOS.glob("*.jpg") if images else []):
        if f"photos/{p.name}" not in used_photos:
            p.unlink()

    visits = sorted(s["visit"] for s in stores if s["visit"])
    out = {
        "updated": datetime.now(TW).strftime("%Y-%m-%d %H:%M"),
        "range": [visits[0], visits[-1]] if visits else [],
        "source": Path(xlsx_path).name,
        "stores": stores,
    }
    (DATA / "stores.json").write_text(json.dumps(out, ensure_ascii=False, separators=(",", ":")), "utf-8")
    prec = {}
    for s in stores:
        prec[s["precision"]] = prec.get(s["precision"], 0) + 1
    print(f"stores={len(stores)} photos={len(used_photos)} precision={prec}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    main(sys.argv[1])
