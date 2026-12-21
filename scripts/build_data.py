#!/usr/bin/env python3
"""業務王問卷匯出 Excel → 戰情網頁資料 (data/stores.json + photos/*.jpg)

用法：
    python scripts/build_data.py 問卷匯出.xlsx            # 與現有資料合併（同店以最新一筆為準）
    python scripts/build_data.py 問卷匯出.xlsx --replace  # 整份重建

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
import posixpath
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
REPLACE = "--replace" in sys.argv  # 整份重建（不與現有資料合併）

# 照片欄位（0-based column index → 類別）
PHOTO_KEYS = {"陳列排面": "display", "廣宣佈置": "promo", "店況照": "store", "活動辦理": "activity"}


class Cols:
    """依表頭文字找欄位（不依賴固定欄位位置）"""

    def __init__(self, rows):
        self.hr = next((i for i, r in enumerate(rows[:15]) if any(norm(c) == "店家地址" for c in r if c)), None)
        if self.hr is None:
            raise SystemExit("找不到表頭（含「店家地址」的列），匯出檔格式不符")
        self.main = [norm(c) for c in rows[self.hr]]
        nxt = rows[self.hr + 1] if self.hr + 1 < len(rows) else []
        has_sub = any("總排面數" in norm(c) for c in nxt if c)
        self.sub = [norm(c) for c in nxt] if has_sub else self.main
        self.data_start = self.hr + (2 if has_sub else 1)
        w = max(len(self.main), len(self.sub))
        self.main += [""] * (w - len(self.main))
        self.sub += [""] * (w - len(self.sub))
        # 主表頭為合併儲存格時，往右延伸群組名稱
        self.group, g = [], ""
        for c in self.main:
            g = c or g
            self.group.append(g)

    def find(self, *names, sub=False, start=0, required=True):
        hdr = self.sub if sub else self.main
        for n in names:
            for i in range(start, len(hdr)):
                if hdr[i] == n:
                    return i
        for n in names:
            for i in range(start, len(hdr)):
                if n in hdr[i]:
                    return i
        if required:
            raise SystemExit(f"找不到欄位：{names}")
        return None

    def group_cols(self, group_name):
        return [i for i, g in enumerate(self.group) if group_name in g and self.sub[i]]

    def describe(self):
        print(f"表頭列 {self.hr + 1}，資料從第 {self.data_start + 1} 列開始")
        print("主表頭：", [(i, c) for i, c in enumerate(self.main) if c])
        if self.sub is not self.main:
            print("子表頭：", [(i, c) for i, c in enumerate(self.sub) if c])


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
        m2 = re.match(r"^(..[市縣])(.*)$", a)  # 地址漏寫鄉鎮區 → 先留縣市，行政區之後用地圖查
        return (m2.group(1), None, m2.group(2)) if m2 else (None, None, a)
    return m["county"], m["town"], m["rest"]


def county_towns():
    """{縣市: [鄉鎮區,...]}，取自 geo/towns-10t.json"""
    try:
        t = json.loads((ROOT / "geo" / "towns-10t.json").read_text("utf-8"))
    except Exception:
        return {}
    out = {}
    for g in t["objects"]["towns"]["geometries"]:
        pr = g.get("properties", {})
        out.setdefault(pr.get("COUNTYNAME"), []).append(pr.get("TOWNNAME"))
    return out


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

    def find_town(self, addr, county, towns):
        """地址漏寫鄉鎮區：用整串地址查地圖，從結果判斷所屬行政區"""
        key = "town?" + norm(addr)
        if key in self.cache:
            return self.cache[key]
        hit = {}
        if self.online:
            wait = 1.1 - (time.time() - self.last)
            if wait > 0:
                time.sleep(wait)
            self.last = time.time()
            try:
                r = self.session.get("https://nominatim.openstreetmap.org/search", timeout=20, params={
                    "q": norm(addr), "format": "json", "limit": 1, "countrycodes": "tw",
                    "accept-language": "zh-TW", "addressdetails": 1})
                js = r.json()
                if js:
                    name = js[0].get("display_name", "")
                    town = next((t for t in towns if t and t in name), None)
                    if town:
                        hit = {"town": town, "lat": float(js[0]["lat"]), "lng": float(js[0]["lon"]), "precision": "street"}
            except Exception as e:
                print("  find_town 失敗:", e)
        self.cache[key] = hit
        return hit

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
                t = rel.get("Target")  # 相對（../media/x.jpg）或絕對（/xl/media/x.jpg，openpyxl 寫法）
                rels[rel.get("Id")] = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(d), t))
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


# 縮圖：網頁列表／預覽／照片格子用小圖，點開放大才載原圖（原圖約 80KB，s 約 4KB、t 約 20KB）
THUMBS = {"s": 120, "t": 400}


def ensure_thumbs(rel):
    src = ROOT / rel
    for k, w in THUMBS.items():
        tp = PHOTOS / k / src.name
        if tp.exists() or not src.exists():
            continue
        tp.parent.mkdir(exist_ok=True)
        im = Image.open(src).convert("RGB")
        im.thumbnail((w, w))
        im.save(tp, "JPEG", quality=70, optimize=True, progressive=True)


def main(xlsx_path):
    DATA.mkdir(parents=True, exist_ok=True)
    PHOTOS.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    # 新問卷（「即飲通路」店家樣貌，問卷 116）：每個品項各有排面數與價格 → 交給 build_v2.py
    if any("TTL冰箱陳列品項" in norm(c) for r in rows[:3] for c in r if c):
        import build_v2
        return build_v2.main(xlsx_path)
    C = Cols(rows)
    C.describe()
    ci = {
        "name": C.find("店家"), "code": C.find("店家代碼"), "addr": C.find("店家地址"),
        "phone": C.find("店家電話", required=False), "area": C.find("店家區域", required=False),
        "office": C.find("營業所/課", "營業所", required=False), "sales": C.find("業務員", required=False),
        "visit": C.find("月份", "打卡時間", "回報時間", required=False),
        "type0": C.find("店家型態", required=False),
        "ttlF": C.find("本公司啤酒總排面數", sub=True), "compF": C.find("競品啤酒總排面數", sub=True),
        "ttlG": C.find("本公司黃金格數", sub=True, required=False), "compG": C.find("競品啤酒黃金格數", sub=True, required=False),
        "seats": C.find("店內總座位數", sub=True, required=False),
        "f1": C.find("單門冰箱", sub=True, required=False), "f2": C.find("雙門冰箱", sub=True, required=False),
        "f3": C.find("三門冰箱", sub=True, required=False),
        "note": C.find("其他回報事項", sub=True, required=False),
        "edited": C.find("最後修改時間", required=False), "reported": C.find("回報時間", required=False),
    }
    # 店家型態（細項）在子表頭；沒有就用主表頭那欄
    t_sub = [i for i, c in enumerate(C.sub) if c == "店家型態" and C.sub is not C.main]
    ci["type"] = t_sub[0] if t_sub else ci["type0"]
    ttl_cols = C.group_cols("TTL陳列")
    comp_cols = C.group_cols("競品陳列")
    photo_cols = {}
    for key, cat in PHOTO_KEYS.items():
        i = C.find(key, sub=True, required=False)
        if i is not None:
            photo_cols[i] = cat
    print("欄位對應：", ci, "| 台啤品項", len(ttl_cols), "| 競品品項", len(comp_cols), "| 照片欄", photo_cols)

    images = extract_images(xlsx_path)
    from collections import Counter
    print("照片：", sum(len(v) for v in images.values()), "張；所在欄位", dict(Counter(c for (_, c) in images)))
    geo = Geocoder()
    towns_of = county_towns()
    fix_file = DATA / "address_fix.json"
    addr_fix = {k: v for k, v in json.loads(fix_file.read_text("utf-8")).items() if not k.startswith("_")} if fix_file.exists() else {}

    def g(r, k):
        i = ci.get(k)
        return r[i] if i is not None and i < len(r) else None

    stores = []
    used_photos = set()
    for ridx, r in enumerate(rows[C.data_start:], start=C.data_start):
        if not r or not g(r, "name"):
            continue
        raw_name = norm(g(r, "name"))
        gm = re.match(r"^\(([A-Z])級\)\s*(.*)$", raw_name)
        grade, name = (gm.group(1), gm.group(2)) if gm else ("", raw_name)
        addr = addr_fix.get(norm(g(r, "code"))) or g(r, "addr")  # data/address_fix.json 手動更正的地址優先
        county, town, rest = parse_addr(addr)
        if county and not town:
            loc = geo.find_town(addr, county, towns_of.get(county, []))
            town = loc.get("town")
            if not town:
                county, loc = None, {"precision": "town"}
        else:
            loc = geo.locate(addr, county, town, rest) if county else {"precision": "town"}
        photos = {}
        for col, cat in photo_cols.items():
            for blob in images.get((ridx, col), []):
                try:
                    path = save_photo(blob)
                except Exception as e:
                    print("  photo error", raw_name, e)
                    continue
                used_photos.add(path)
                photos.setdefault(cat, []).append(path)
        cf, cg = g(r, "compF"), g(r, "compG")
        stores.append({
            # 沒有店家代碼時用店名＋地址當識別（不能用列號，每次匯出列號都不同）
            "id": norm(g(r, "code")) or ("n:" + raw_name + "|" + norm(g(r, "addr"))),
            "name": name,
            "grade": grade,
            "address": norm(addr),
            "county": county or "",
            "town": town or "",
            "type": norm(g(r, "type")) or norm(g(r, "type0")),
            "phone": norm(g(r, "phone")),
            "area": norm(g(r, "area")),
            # 匯出檔沒有「營業所/課」時，由店家區域推算（例：台中-大甲 → 大甲營業所）
            "office": norm(g(r, "office")) or (lambda a: a.split("-", 1)[1] + "營業所" if "-" in a else "")(norm(g(r, "area"))),
            "sales": norm(g(r, "sales")).split("-")[0],
            "visit": norm(g(r, "visit"))[:10],
            "_ts": max(norm(g(r, "edited")), norm(g(r, "reported"))),  # 同日多筆時用來判斷哪筆最新
            "ttlFacings": num(g(r, "ttlF")),
            # 空白 = 未填（不是 0），前端不列入佔有率計算
            "compFacings": None if cf in (None, "") else num(cf),
            "ttlGold": num(g(r, "ttlG")),
            "compGold": None if cg in (None, "") else num(cg),
            "seats": num(g(r, "seats")),
            "fridges": [num(g(r, "f1")), num(g(r, "f2")), num(g(r, "f3"))],
            "ttlItems": [C.sub[i] for i in ttl_cols if i < len(r) and r[i]],
            "compItems": [C.sub[i] for i in comp_cols if i < len(r) and r[i]],
            "note": norm(g(r, "note")),
            "photos": photos,
            "lat": loc.get("lat"),
            "lng": loc.get("lng"),
            "precision": loc.get("precision", "town"),
        })
    geo.save()

    # 這次檔案內：同一店家多筆 → 依拜訪先後排好，一筆一筆併入（較早那次的照片會留成「前次照片」）
    by_id, recs = {}, {}
    for s in stores:
        k = s["id"]
        recs.setdefault(k, set()).add(f'{s["visit"]}|{s["_ts"]}')
        by_id.setdefault(k, []).append(s)
    for lst in by_id.values():
        lst.sort(key=lambda x: (x["visit"], x["_ts"]))

    # 與現有資料合併：新檔有的店 → 比較誰比較新（資料與照片整筆換成最新）；新檔沒有的店 → 保留
    old_file = DATA / "stores.json"
    old = json.loads(old_file.read_text("utf-8")) if old_file.exists() and not REPLACE else {}
    merged = {s["id"]: s for s in old.get("stores", [])}
    added = replaced = kept_old = 0
    def visit_dates(st):
        """店家的拜訪日期集合（一天算一次拜訪）；舊版只記次數的佔位（legacyN）以最新拜訪日代替"""
        out = set()
        for r in st.get("recs") or []:
            out.add(st.get("visit", "") if r.startswith("legacy") else r.split("|")[0])
        if not out and st.get("visit"):
            out.add(st["visit"])
        return out

    def prev_from(o, s):
        """s 取代 o 時的「前次照片」：每類照片各自記最近一次「比 s 早的拜訪」拍的照片 {類別: {"d": 日期, "p": [照片]}}"""
        if s["visit"] == o.get("visit", ""):  # 同一天重抓 → 前次照片不變
            return dict(o.get("prev") or {})
        out = {}
        for cat in set(o.get("photos") or {}) | set(o.get("prev") or {}):
            if (o.get("photos") or {}).get(cat):
                out[cat] = {"d": o.get("visit", ""), "p": o["photos"][cat]}
            elif (o.get("prev") or {}).get(cat):
                out[cat] = o["prev"][cat]
        return out

    def merge_one(o, s, dates):
        """s（較新或同一天的問卷）取代現有資料 o：數據與照片換成 s，前次照片另外保留"""
        s = dict(s)
        if o:
            # 這次匯出沒有的欄位（空白）沿用現有資料
            for f in ("office", "sales", "phone", "area"):
                if not s.get(f) and o.get(f):
                    s[f] = o[f]
            if not s.get("address") and o.get("address"):
                for f in ("address", "county", "town", "lat", "lng", "precision"):
                    s[f] = o.get(f)
        s["prev"] = prev_from(o, s) if o else {}
        s["ts"] = s.pop("_ts", s.get("ts", ""))
        s["recs"] = sorted(dates)
        s["visits"] = len(dates)
        return s

    for k, lst in by_id.items():
        o0 = merged.get(k)
        dates = (visit_dates(o0) if o0 else set()) | {r.split("|")[0] for r in recs[k]}
        if o0 is None:
            added += 1
        elif lst[-1]["visit"] >= o0.get("visit", ""):
            replaced += 1
        else:
            kept_old += 1
        for s in lst:
            o = merged.get(k)
            if o is not None and s["visit"] < o.get("visit", ""):
                # 現有資料比較新（例如補抓舊資料）→ 保留現有；這筆較舊的照片若比現有的「前次照片」新就補進去
                o = merged[k] = dict(o)
                pv = dict(o.get("prev") or {})
                for cat, ps in (s.get("photos") or {}).items():
                    if ps and (cat not in pv or pv[cat]["d"] <= s["visit"]):
                        pv[cat] = {"d": s["visit"], "p": ps}
                o["prev"] = pv
                o["recs"] = sorted(dates)
                o["visits"] = len(dates)
                continue
            merged[k] = merge_one(o, s, dates)

    for s in merged.values():  # 舊格式的拜訪紀錄一併轉成日期
        if any("|" in r or r.startswith("legacy") for r in s.get("recs") or []):
            s["recs"] = sorted(visit_dates(s))
            s["visits"] = len(s["recs"])
    # 手動更正的地址也套用到這次沒被拜訪、沿用舊資料的店家
    for k, fixed in addr_fix.items():
        s = merged.get(k)
        if s and s.get("address") != norm(fixed):
            county, town, rest = parse_addr(fixed)
            loc = geo.locate(fixed, county, town, rest) if county and town else {"precision": "town"}
            s.update(address=norm(fixed), county=county or "", town=town or "",
                     lat=loc.get("lat"), lng=loc.get("lng"), precision=loc.get("precision", "town"))
    geo.save()
    stores = list(merged.values())
    print(f"合併：新增 {added} 家、更新 {replaced} 家、保留較新的現有資料 {kept_old} 家；合計 {len(stores)} 家")

    # 安全檢查：店家數比現有資料少太多 → 多半是匯出檔格式不對，不覆蓋網頁
    old_n = len(old.get("stores", []))
    if old_n and len(stores) < old_n * 0.6 and not os.environ.get("FORCE_UPDATE"):
        sys.exit(f"⚠ 只有 {len(stores)} 家（現有 {old_n} 家），疑似格式不符，本次不更新網頁")

    # 清掉沒有任何店家使用的照片
    used = {p for s in stores for ps in s.get("photos", {}).values() for p in ps}
    used |= {p for s in stores for v in (s.get("prev") or {}).values() for p in v["p"]}  # 前次照片也要留
    for p in [*PHOTOS.glob("*.jpg"), *(q for k in THUMBS for q in (PHOTOS / k).glob("*.jpg"))]:
        if f"photos/{p.name}" not in used:
            p.unlink()
    for p in used:
        ensure_thumbs(p)
    used_photos = used

    visits = sorted(s["visit"] for s in stores if s.get("visit"))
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
    main([a for a in sys.argv[1:] if not a.startswith("--")][0])
