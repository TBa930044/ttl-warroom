#!/usr/bin/env python3
"""「即飲通路」店家樣貌問卷（業務王問卷 116，2026-12-14 起）匯出 Excel → data/stores.json（第 2 版格式）＋ photos/

用法（通常由 build_data.py 依表頭自動轉過來）：
    python scripts/build_v2.py 問卷匯出.xlsx

與舊問卷（134）的差別：每個品項各自的排面數與售價、TTL／競品商化物、競品活動（價格／贈品／遊戲／其他）＋活動照片。
- 每家店以最新一次問卷為準；舊的那次照片留成「前次照片」（各類各自記）
- 第一次從舊格式（問卷 134）轉過來時：舊資料另存 data/archive/stores-survey134.json，
  同一家店（店家代碼相同）舊問卷的照片當成「前次照片」
"""
import json
import os
import posixpath
import re
import sys
import zipfile
from collections import Counter
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from build_data import (DATA, PHOTOS, THUMBS, TW, Geocoder, county_towns, ensure_thumbs,  # noqa: E402
                        norm, num, parse_addr, save_photo)

VERSION = 2
SURVEY = "116"

# 品牌（公司）歸類：依品項名稱關鍵字
COMPANIES = [("南聯", ("百威", "雪山", "可樂娜")), ("海尼根", ("海尼根", "虎牌")), ("麒麟", ("麒麟",))]
COMPANY_ORDER = ["台啤", "南聯", "海尼根", "麒麟", "其他"]

# 活動內容裡的品牌關鍵字（長的先比對）→（品項名稱, 公司）
BRAND_WORDS = [
    ("百威黑金", "百威黑金", "南聯"), ("黑金", "百威黑金", "南聯"),
    ("百威金尊", "百威金尊", "南聯"), ("金尊", "百威金尊", "南聯"),
    ("百威", "百威", "南聯"), ("budweiser", "百威", "南聯"), ("bud", "百威", "南聯"),
    ("雪山晶鑽", "雪山晶鑽ZERO", "南聯"), ("晶鑽", "雪山晶鑽ZERO", "南聯"), ("雪山", "雪山", "南聯"),
    ("可樂娜", "可樂娜", "南聯"), ("corona", "可樂娜", "南聯"),
    ("海尼根星銀", "海尼根星銀", "海尼根"), ("星銀", "海尼根星銀", "海尼根"),
    ("海尼根", "海尼根", "海尼根"), ("heineken", "海尼根", "海尼根"),
    ("虎牌冰釀", "虎牌冰釀", "海尼根"), ("冰釀", "虎牌冰釀", "海尼根"), ("虎牌", "虎牌", "海尼根"), ("tiger", "虎牌", "海尼根"),
    ("麒麟bar零糖", "麒麟BAR零糖質", "麒麟"), ("bar零糖", "麒麟BAR零糖質", "麒麟"), ("零糖質", "麒麟BAR零糖質", "麒麟"),
    ("一番搾", "麒麟一番榨", "麒麟"), ("一番榨", "麒麟一番榨", "麒麟"), ("麒麟bar", "麒麟BAR", "麒麟"),
    ("麒麟", "麒麟", "麒麟"), ("kirin", "麒麟", "麒麟"),
    ("朝日", "朝日ASAHI", "其他"), ("asahi", "朝日ASAHI", "其他"),
    ("三寶樂", "三寶樂", "其他"), ("sapporo", "三寶樂", "其他"), ("真露", "真露", "其他"),
]
BRAND_WORDS.sort(key=lambda x: -len(x[0]))

ACT_TYPES = {"價格促銷": "price", "贈品促銷": "gift", "遊戲促銷": "game", "其他活動": "other"}
# 照片欄（子表頭關鍵字 → 類別）
PHOTO_COLS = [("陳列排面", "display"), ("廣宣佈置", "promo"), ("店況照", "store"), ("活動辦理紀錄", "activity"),
              ("活動照片", "compact"), ("其他商化物", "compmerch")]
CN_DIGIT = str.maketrans({"一": "1", "二": "2", "兩": "2", "三": "3", "四": "4", "五": "5", "六": "6", "七": "7", "八": "8", "九": "9"})


def company_of(product, ttl):
    if ttl:
        return "台啤"
    for co, words in COMPANIES:
        if any(w in product for w in words):
            return co
    return "其他"


def checked(v):
    return norm(v).lower() in ("v", "✓", "✔", "1", "true", "是", "有")


def price_of(v):
    p = num(norm(v).replace("$", "").replace("元", ""))
    return p if 0 < p < 2000 else None


def count_in_text(t):
    """「其他」欄自由填寫裡的排面數：「雲泡生啤酒7排面」→7、「真露3」→3、「金牌one 8」→8；看不出來回傳 0"""
    t = norm(t)
    m = re.search(r"(\d+)\s*排", t) or re.search(r"(?<![\d.])(\d{1,2})\s*$", t)
    return int(m.group(1)) if m else 0


def act_brands(text):
    t, out = norm(text).lower(), []
    for w, prod, co in BRAND_WORDS:
        while w in t:
            i = t.index(w)
            out.append((i, prod, co))
            t = t[:i] + "\0" * len(w) + t[i + len(w):]  # 已比對到的字遮掉（「百威黑金」不要再算一次「百威」）
    out.sort()
    seen, res = set(), []
    for _, prod, co in out:
        if prod not in seen:
            seen.add(prod)
            res.append({"p": prod, "co": co})
    return res


def act_key(text):
    t = norm(text).lower().translate(CN_DIGIT)
    return re.sub(r"[\s,，、.。!！~～:：;；/／()\[\]「」-]+", "", t)


def load_act_fix():
    """data/act_fix.json：活動文字更正規則 [{"from": 正規式, "to": 取代文字, "note": 說明}]（業務打錯品牌時用）"""
    f = DATA / "act_fix.json"
    if not f.exists():
        return []
    return [(re.compile(x["from"]), x["to"]) for x in json.loads(f.read_text("utf-8")) if x.get("from")]


def fix_acts(stores, fixes):
    """套用更正規則；原文留在 orig，規則拿掉後下次更新會還原"""
    n = 0
    for s in stores:
        for a in s.get("acts", []):
            src = a.get("orig", a["text"])
            txt = src
            for rx, to in fixes:
                txt = rx.sub(to, txt)
            if txt != src:
                a["orig"] = src
                n += 1
            else:
                a.pop("orig", None)
            a.update(text=txt, brands=act_brands(txt), key=act_key(txt))
    return n


def load_rtype_seed():
    """舊問卷（134）存檔裡的餐廳類型 {店家代碼: 類型}；新問卷還沒回報類型的店先用這個"""
    f = DATA / "archive" / "stores-survey134.json"
    if not f.exists():
        return {}
    return {x["id"]: x["type"] for x in json.loads(f.read_text("utf-8")).get("stores", []) if x.get("type")}


def fill_rtype(stores):
    """沒有餐廳類型的店：用舊問卷存檔補上；回傳（補上幾家, 仍缺幾家）"""
    seed, n = load_rtype_seed(), 0
    for s in stores:
        if not s.get("rtype") and seed.get(s["id"]):
            s["rtype"] = seed[s["id"]]
            n += 1
    return n, sum(1 for s in stores if not s.get("rtype"))


class Sheet:
    """兩列表頭（上：題目／下：子題）→ 依名稱找欄"""

    def __init__(self, rows):
        hr = next((i for i, r in enumerate(rows[:10]) if any(norm(c) == "店家地址" for c in r if c)), None)
        if hr is None:
            raise SystemExit("找不到表頭（含「店家地址」的列）")
        top = [norm(c) for c in rows[hr]]
        sub = [norm(c) for c in rows[hr + 1]] if hr + 1 < len(rows) else []
        w = max(len(top), len(sub))
        top += [""] * (w - len(top))
        sub += [""] * (w - len(sub))
        g = ""
        self.top = []
        for i in range(w):
            g = top[i] or (g if sub[i] else "")
            self.top.append(g)
        self.sub = sub
        self.hr, self.start = hr, hr + 2

    def base(self, name):
        for i, (t, s) in enumerate(zip(self.top, self.sub)):
            if t == name and not s:
                return i
        return None

    def group(self, top_word):
        return [(i, s) for i, (t, s) in enumerate(zip(self.top, self.sub)) if top_word in t and s]


def is_v2(rows):
    return any("TTL冰箱陳列品項" in norm(c) for r in rows[:3] for c in r if c)


def image_index(path):
    """{(row0, col0): [zip 內的圖片檔名,...]}；圖片用到才讀（檔案可能很大）"""
    z = zipfile.ZipFile(path)
    names = set(z.namelist())
    ns = {"xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
          "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    out = {}
    for d in sorted(n for n in names if re.match(r"xl/drawings/drawing\d+\.xml$", n)):
        rels_name = d.replace("drawings/", "drawings/_rels/") + ".rels"
        rels = {}
        if rels_name in names:
            for rel in ET.fromstring(z.read(rels_name)):
                t = rel.get("Target")
                rels[rel.get("Id")] = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(d), t))
        for anchor in ET.fromstring(z.read(d)):
            frm, blip = anchor.find("xdr:from", ns), anchor.find(".//a:blip", ns)
            if frm is None or blip is None:
                continue
            key = (int(frm.find("xdr:row", ns).text), int(frm.find("xdr:col", ns).text))
            target = rels.get(blip.get("{%s}embed" % ns["r"]))
            if target in names:
                out.setdefault(key, []).append(target)
    return z, out


def main(xlsx_path):
    DATA.mkdir(parents=True, exist_ok=True)
    PHOTOS.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.load_workbook(xlsx_path, read_only=True)
    rows = [list(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
    S = Sheet(rows)
    b = {k: S.base(k) for k in ("店家", "店家代碼", "店家電話", "店家地址", "店家區域", "營業所/課", "業務員", "打卡時間", "回報時間", "最後修改時間")}
    if b["店家"] is None or b["店家地址"] is None:
        raise SystemExit("找不到「店家」或「店家地址」欄")

    # 品項目錄：排面數欄與價格欄（子題「品項-排面數」「品項-價格」）
    products, fcols, pcols = {}, {}, {}
    for grp, ttl, kind in (("TTL冰箱陳列品項", True, "f"), ("TTL銷售價格", True, "p"), ("競品冰箱陳列品項", False, "f"), ("競品銷售價格", False, "p")):
        for i, s in S.group(grp):
            m = re.match(r"^(.+)-(排面數|價格)$", s)
            if not m:
                continue
            name = m.group(1)
            products.setdefault(name, {"name": name, "co": company_of(name, ttl), "ttl": ttl})
            (fcols if kind == "f" else pcols)[name] = i
    products["台啤其他品項"] = {"name": "台啤其他品項", "co": "台啤", "ttl": True}
    products["其他品牌"] = {"name": "其他品牌", "co": "其他", "ttl": False}
    one = lambda grp, word: next((i for i, s in S.group(grp) if word in s), None)
    c_other_ttl, c_other_comp = one("TTL冰箱陳列品項", "其他"), one("競品冰箱陳列品項", "其他")
    c_nocomp = one("競品冰箱陳列品項", "無競品")
    fr = [one("店內冰箱數", w) for w in ("單門", "雙門", "三門")]
    c_nofridge = one("店內冰箱數", "無對外")
    g_ttl, g_comp = one("黃金層", "本公司"), one("黃金層", "競品")
    c_seats, c_note = one("店況紀錄", "座位"), one("店況紀錄", "其他回報")
    # 餐廳類型：問卷題目「店家型態」（和基本欄「店家型態」同名，靠子標題分辨；之後改名「餐廳型態」也認得）
    c_rtype = next((i for i, (t, sb) in enumerate(zip(S.top, S.sub)) if "餐廳型態" in t + sb or ("店家型態" in t and sb)), None)
    merch_ttl = [(i, s) for i, s in S.group("TTL商化物") if s != "無"]
    merch_comp = [(i, re.sub(r"\(.*\)", "", s)) for i, s in S.group("競品商化物") if s != "無"]
    acts = [(i, ACT_TYPES[s]) for i, s in S.group("競品活動") if s in ACT_TYPES]
    photo_cols = {}
    for i, s in enumerate(S.sub):
        for word, cat in PHOTO_COLS:
            if s and word in s and i not in photo_cols:
                photo_cols[i] = cat
    print(f"餐廳類型欄：{'有' if c_rtype is not None else '沒有'}")
    print(f"品項 {len(products)}（排面欄 {len(fcols)}、價格欄 {len(pcols)}）｜商化物 TTL {len(merch_ttl)}／競品 {len(merch_comp)}｜活動欄 {len(acts)}｜照片欄 {photo_cols}")

    z, imgs = image_index(xlsx_path)
    print("照片：", sum(len(v) for v in imgs.values()), "張；所在欄位", dict(Counter(c for (_, c) in imgs)))
    geo, towns_of = Geocoder(), county_towns()
    fix_file = DATA / "address_fix.json"
    addr_fix = {k: v for k, v in json.loads(fix_file.read_text("utf-8")).items() if not k.startswith("_")} if fix_file.exists() else {}

    def g(r, i):
        return r[i] if i is not None and i < len(r) else None

    recs = []
    for ridx in range(S.start, len(rows)):
        r = rows[ridx]
        if not r or not g(r, b["店家"]):
            continue
        raw = norm(g(r, b["店家"]))
        gm = re.match(r"^\(([A-Z])級\)\s*(.*)$", raw)
        grade, name = (gm.group(1), gm.group(2)) if gm else ("", raw)
        code = norm(g(r, b["店家代碼"]))
        addr = addr_fix.get(code) or g(r, b["店家地址"])
        county, town, rest = parse_addr(addr)
        if county and not town:
            loc = geo.find_town(addr, county, towns_of.get(county, []))
            town = loc.get("town")
            if not town:
                county, loc = None, {"precision": "town"}
        else:
            loc = geo.locate(addr, county, town, rest) if county else {"precision": "town"}

        facings = {p: num(g(r, i)) for p, i in fcols.items() if num(g(r, i)) > 0}
        ot, oc = norm(g(r, c_other_ttl)), norm(g(r, c_other_comp))
        ot = "" if ot in ("無", "-", "0") else ot
        oc = "" if oc in ("無", "-", "0") else oc
        if count_in_text(ot):
            facings["台啤其他品項"] = count_in_text(ot)
        if count_in_text(oc):
            facings["其他品牌"] = count_in_text(oc)
        prices = {p: price_of(g(r, i)) for p, i in pcols.items() if price_of(g(r, i))}
        a = []
        for i, t in acts:
            txt = norm(g(r, i))
            if txt and txt not in ("v", "V", "無"):
                a.append({"t": t, "text": txt, "brands": act_brands(txt), "key": act_key(txt)})
        photos = {}
        for col, cat in photo_cols.items():
            for target in imgs.get((ridx, col), []):
                try:
                    photos.setdefault(cat, []).append(save_photo(z.read(target)))
                except Exception as e:  # noqa: BLE001
                    print("  照片錯誤", raw, e)
        rep = norm(g(r, b["回報時間"])) or norm(g(r, b["打卡時間"]))
        area = norm(g(r, b["店家區域"]))
        recs.append({
            "id": code or ("n:" + raw + "|" + norm(g(r, b["店家地址"]))),
            "name": name, "grade": grade, "address": norm(addr), "county": county or "", "town": town or "",
            "phone": norm(g(r, b["店家電話"])), "area": area,
            "office": norm(g(r, b["營業所/課"])) or (area.split("-", 1)[1] + "營業所" if "-" in area else ""),
            "sales": norm(g(r, b["業務員"])).split("-")[0],
            "visit": rep[:10], "_ts": max(rep, norm(g(r, b["最後修改時間"]))),
            "facings": facings, "prices": prices, "otherTTL": ot, "otherComp": oc,
            "noComp": checked(g(r, c_nocomp)),
            "fridges": [num(g(r, i)) for i in fr], "noFridge": checked(g(r, c_nofridge)),
            "gold": [num(g(r, g_ttl)), None if norm(g(r, g_comp)) == "" else num(g(r, g_comp))],
            "seats": num(g(r, c_seats)),
            "rtype": "" if norm(g(r, c_rtype)) in ("無", "-") else norm(g(r, c_rtype)),
            "merch": {"ttl": [s for i, s in merch_ttl if checked(g(r, i))], "comp": [s for i, s in merch_comp if checked(g(r, i))]},
            "acts": a, "note": "" if norm(g(r, c_note)) in ("無", "-") else norm(g(r, c_note)),
            "photos": photos, "lat": loc.get("lat"), "lng": loc.get("lng"), "precision": loc.get("precision", "town"),
        })
    geo.save()

    # ---- 與現有資料合併 ----
    old_file = DATA / "stores.json"
    old = json.loads(old_file.read_text("utf-8")) if old_file.exists() else {}
    seed_prev = {}
    if old and old.get("version") != VERSION:
        # 舊問卷（134）格式：另存一份，同店的舊照片當「前次照片」
        (DATA / "archive").mkdir(exist_ok=True)
        (DATA / "archive" / "stores-survey134.json").write_text(json.dumps(old, ensure_ascii=False, separators=(",", ":")), "utf-8")
        for s in old.get("stores", []):
            pv = {cat: {"d": s.get("visit", ""), "p": ps} for cat, ps in (s.get("photos") or {}).items() if ps}
            for cat, v in (s.get("prev") or {}).items():
                pv.setdefault(cat, v)
            if pv:
                seed_prev[s["id"]] = pv
        print(f"從舊問卷格式轉換：舊資料 {len(old.get('stores', []))} 家另存 data/archive/，{len(seed_prev)} 家有舊照片可當前次照片")
        old = {}
    merged = {s["id"]: s for s in old.get("stores", [])}

    def prev_from(o, s):
        if s["visit"] == o.get("visit", ""):
            return dict(o.get("prev") or {})
        out = {}
        for cat in set(o.get("photos") or {}) | set(o.get("prev") or {}):
            if (o.get("photos") or {}).get(cat):
                out[cat] = {"d": o.get("visit", ""), "p": o["photos"][cat]}
            elif (o.get("prev") or {}).get(cat):
                out[cat] = o["prev"][cat]
        return out

    by_id = {}
    for s in recs:
        by_id.setdefault(s["id"], []).append(s)
    added = replaced = 0
    for k, lst in by_id.items():
        lst.sort(key=lambda x: (x["visit"], x["_ts"]))
        o0 = merged.get(k)
        dates = set((o0 or {}).get("recs") or ([o0["visit"]] if o0 else [])) | {x["visit"] for x in lst}
        added += o0 is None
        replaced += o0 is not None
        for s in lst:
            o = merged.get(k)
            if o is not None and s["visit"] < o.get("visit", ""):
                pv = dict(o.get("prev") or {})   # 補抓到較舊的問卷：只補前次照片
                for cat, ps in s["photos"].items():
                    if ps and (cat not in pv or pv[cat]["d"] <= s["visit"]):
                        pv[cat] = {"d": s["visit"], "p": ps}
                o["prev"] = pv
                continue
            s = dict(s)
            if o:
                for f in ("phone", "area", "office", "sales", "rtype"):
                    if not s.get(f) and o.get(f):
                        s[f] = o[f]
            s["prev"] = prev_from(o, s) if o else dict(seed_prev.get(k, {}))
            s["ts"] = s.pop("_ts", "")
            merged[k] = s
        merged[k]["recs"] = sorted(dates)
        merged[k]["visits"] = len(dates)
    for k, fixed in addr_fix.items():   # 手動更正的地址也套用到沿用舊資料的店家
        s = merged.get(k)
        if s and s.get("address") != norm(fixed):
            county, town, rest = parse_addr(fixed)
            loc = geo.locate(fixed, county, town, rest) if county and town else {"precision": "town"}
            s.update(address=norm(fixed), county=county or "", town=town or "", lat=loc.get("lat"), lng=loc.get("lng"), precision=loc.get("precision", "town"))
    geo.save()
    stores = sorted(merged.values(), key=lambda s: s["id"])
    print(f"合併：新增 {added} 家、更新 {replaced} 家；合計 {len(stores)} 家")
    old_n = len(old.get("stores", []))
    if old_n and len(stores) < old_n * 0.6 and not os.environ.get("FORCE_UPDATE"):
        sys.exit(f"⚠ 只有 {len(stores)} 家（現有 {old_n} 家），疑似格式不符，本次不更新網頁")

    # ---- 照片：清掉沒用到的、補縮圖 ----
    used = {p for s in stores for ps in s["photos"].values() for p in ps}
    used |= {p for s in stores for v in (s.get("prev") or {}).values() for p in v["p"]}
    for p in [*PHOTOS.glob("*.jpg"), *(q for k in THUMBS for q in (PHOTOS / k).glob("*.jpg"))]:
        if f"photos/{p.name}" not in used:
            p.unlink()
    for p in used:
        ensure_thumbs(p)

    nrt, nmiss = fill_rtype(stores)
    print(f"餐廳類型：舊問卷補上 {nrt} 家，仍缺 {nmiss} 家")
    nfix = fix_acts(stores, load_act_fix())
    if nfix:
        print(f"活動文字更正 {nfix} 筆（data/act_fix.json）")
    used_products = {p for s in stores for p in list(s["facings"]) + list(s["prices"])}
    visits = sorted(s["visit"] for s in stores if s.get("visit"))
    out = {
        "version": VERSION, "survey": SURVEY,
        "updated": datetime.now(TW).strftime("%Y-%m-%d %H:%M"),
        "range": [visits[0], visits[-1]] if visits else [],
        "source": Path(xlsx_path).name,
        "companies": COMPANY_ORDER,
        "products": [p for p in products.values() if p["name"] in used_products],
        "stores": stores,
    }
    (DATA / "stores.json").write_text(json.dumps(out, ensure_ascii=False, separators=(",", ":")), "utf-8")
    prec = Counter(s["precision"] for s in stores)
    print(f"stores={len(stores)} photos={len(used)} products={len(out['products'])} precision={dict(prec)}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    if sys.argv[1] == "--fill-rtype":   # 只用舊問卷存檔補餐廳類型（不需要 Excel）
        f = DATA / "stores.json"
        d = json.loads(f.read_text("utf-8"))
        print("餐廳類型：補上 %d 家，仍缺 %d 家" % fill_rtype(d["stores"]))
        f.write_text(json.dumps(d, ensure_ascii=False, separators=(",", ":")), "utf-8")
        sys.exit()
    if sys.argv[1] == "--fix-acts":   # 只重套活動更正規則（不需要 Excel）
        f = DATA / "stores.json"
        d = json.loads(f.read_text("utf-8"))
        print("活動文字更正", fix_acts(d["stores"], load_act_fix()), "筆")
        f.write_text(json.dumps(d, ensure_ascii=False, separators=(",", ":")), "utf-8")
        sys.exit(0)
    main([a for a in sys.argv[1:] if not a.startswith("--")][0])
