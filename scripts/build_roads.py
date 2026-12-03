#!/usr/bin/env python3
"""從 OpenStreetMap（Overpass API）抓中彰投的主要道路與鐵路，轉成網頁用的精簡格式。

輸出 geo/roads-<縣市代號>.json：
  {"o": [lng0, lat0], "s": 100000, "n": [道路名稱...],
   "w": [[等級, 名稱索引(-1=無), x0, y0, dx1, dy1, ...], ...]}
  座標 = 原點 + 整數 / s（約 1 公尺精度），第一點為絕對值、之後為差值。
等級：0 國道 1 快速道路/省道 2 主要道路 3 次要道路 4 一般道路 5 鄉間道路 6 巷弄（另存 -minor 檔，放大才載入）8 高鐵 9 台鐵

用法：python scripts/build_roads.py   （需能連到 overpass-api.de，於 GitHub Actions 執行）
"""
import json
import math
import sys
import time
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "geo"
COUNTIES = {"taichung": "臺中市", "changhua": "彰化縣", "nantou": "南投縣"}
ENDPOINTS = ["https://overpass-api.de/api/interpreter",
             "https://overpass.kumi.systems/api/interpreter",
             "https://overpass.private.coffee/api/interpreter"]
CLS = {"motorway": 0, "trunk": 1, "primary": 2, "secondary": 3, "tertiary": 4, "unclassified": 5, "residential": 6, "living_street": 6}
TOL = {0: 8, 1: 7, 2: 6, 3: 6, 4: 5, 5: 6, 6: 4, 8: 10, 9: 8}  # 簡化容許誤差（公尺）
S = 100000


def overpass(q):
    last = None
    for attempt in range(3):
        for url in ENDPOINTS:
            try:
                print(f"  查詢 {url} …", flush=True)
                r = requests.post(url, data={"data": q}, timeout=900,
                                  headers={"User-Agent": "ttl-warroom-roads/1.0"})
                if r.status_code == 200:
                    return r.json()
                last = f"HTTP {r.status_code}: {r.text[:200]}"
            except Exception as e:  # noqa: BLE001
                last = repr(e)
            print("   失敗：", last, flush=True)
            time.sleep(10)
        time.sleep(30 * (attempt + 1))
    sys.exit(f"Overpass 查詢失敗：{last}")


def simplify(pts, tol_m):
    """Douglas–Peucker（以公尺計）"""
    if len(pts) < 3:
        return pts
    lat0 = math.radians(pts[0][1])
    kx, ky = 111320 * math.cos(lat0), 110540
    P = [(x * kx, y * ky) for x, y in pts]
    keep = [False] * len(P)
    keep[0] = keep[-1] = True
    stack = [(0, len(P) - 1)]
    t2 = tol_m * tol_m
    while stack:
        a, b = stack.pop()
        ax, ay = P[a]
        bx, by = P[b]
        dx, dy = bx - ax, by - ay
        L = dx * dx + dy * dy
        best, bi = -1, -1
        for i in range(a + 1, b):
            px, py = P[i]
            if L == 0:
                d = (px - ax) ** 2 + (py - ay) ** 2
            else:
                t = max(0, min(1, ((px - ax) * dx + (py - ay) * dy) / L))
                d = (px - ax - t * dx) ** 2 + (py - ay - t * dy) ** 2
            if d > best:
                best, bi = d, i
        if best > t2:
            keep[bi] = True
            stack += [(a, bi), (bi, b)]
    return [p for p, k in zip(pts, keep) if k]


def merge_lines(lines):
    """同等級、同名稱、端點相接的路段串成一條，減少檔案大小"""
    out = []
    groups = {}
    for cls, name, pts in lines:
        groups.setdefault((cls, name), []).append(pts)
    for (cls, name), segs in groups.items():
        segs = [list(s) for s in segs]
        ends = {}
        for i, s in enumerate(segs):
            ends.setdefault(s[0], []).append(i)
            ends.setdefault(s[-1], []).append(i)
        used = [False] * len(segs)
        for i in range(len(segs)):
            if used[i]:
                continue
            used[i] = True
            line = segs[i][:]
            for forward in (True, False):
                while True:
                    tip = line[-1] if forward else line[0]
                    nxt = next((j for j in ends.get(tip, []) if not used[j]), None)
                    if nxt is None:
                        break
                    used[nxt] = True
                    s = segs[nxt]
                    if forward:
                        line += (s if s[0] == tip else s[::-1])[1:]
                    else:
                        line = (s if s[-1] == tip else s[::-1])[:-1] + line
            out.append((cls, name, line))
    return out


def build(code, county, minor=False):
    sel = """  way(area.a)["highway"~"^(residential|living_street)$"];""" if minor else """  way(area.a)["highway"~"^(motorway|trunk|primary|secondary|tertiary|unclassified)$"];
  way(area.a)["railway"="rail"]["service"!~"."]["usage"!~"industrial|military|tourism"];"""
    q = f"""[out:json][timeout:800];
area["name"="{county}"]["boundary"="administrative"]["admin_level"="4"]->.a;
(
{sel}
);
out tags geom;"""
    print(f"{county}{'（巷弄）' if minor else ''}：", flush=True)
    js = overpass(q)
    lines = []
    for el in js.get("elements", []):
        if el.get("type") != "way" or "geometry" not in el:
            continue
        t = el.get("tags", {})
        if "railway" in t:
            cls = 8 if t.get("highspeed") == "yes" or "高鐵" in t.get("name", "") or "高速鐵路" in t.get("name", "") else 9
        else:
            cls = CLS.get(t.get("highway"))
            if cls is None:
                continue
            # 省道（台X線）雖標 primary 也歸快速道路/省道層
            if cls == 2 and str(t.get("ref", "")).startswith(("台", "臺")):
                cls = 1
        name = t.get("name") or t.get("ref") or ""
        if cls in (8, 9):
            name = ""
        pts = [(round(g["lon"] * S), round(g["lat"] * S)) for g in el["geometry"]]
        if len(pts) >= 2:
            lines.append((cls, name, pts))
    merged = merge_lines(lines)
    names, idx, ways = [], {}, []
    allx = [p[0] for _, _, l in merged for p in l]
    ally = [p[1] for _, _, l in merged for p in l]
    ox, oy = min(allx), min(ally)
    npts = 0
    for cls, name, line in merged:
        sl = simplify([(x / S, y / S) for x, y in line], TOL[cls])
        ints = [(round(x * S) - ox, round(y * S) - oy) for x, y in sl]
        if len(ints) < 2:
            continue
        ni = -1
        if name:
            if name not in idx:
                idx[name] = len(names)
                names.append(name)
            ni = idx[name]
        w = [cls, ni, ints[0][0], ints[0][1]]
        for (x0, y0), (x1, y1) in zip(ints, ints[1:]):
            w += [x1 - x0, y1 - y0]
        ways.append(w)
        npts += len(ints)
    ways.sort(key=lambda w: w[0])
    out = {"o": [ox / S, oy / S], "s": S, "n": names, "w": ways}
    f = OUT / f"roads-{code}{'-minor' if minor else ''}.json"
    f.write_text(json.dumps(out, ensure_ascii=False, separators=(",", ":")), "utf-8")
    from collections import Counter
    print(f"  {len(js.get('elements', []))} 段 → {len(ways)} 條、{npts} 點、{f.stat().st_size / 1024:.0f} KB；"
          f"等級分布 {dict(sorted(Counter(w[0] for w in ways).items()))}", flush=True)


if __name__ == "__main__":
    args = sys.argv[1:]
    minor = "--minor" in args
    only = [a for a in args if not a.startswith("--")] or list(COUNTIES)
    for code in only:
        build(code, COUNTIES[code], minor)
        time.sleep(5)
