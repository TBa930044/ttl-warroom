#!/usr/bin/env python3
"""自動登入業務王，下載問卷 134 的資料，存成 Excel（格式同「我的問卷匯出」外掛的「匯出(含圖)」）。

做法同外掛：網站「匯出」的欄位跟著全公司共用的「調整顯示欄位」變動，所以改成逐頁讀報表網頁
（網頁表格永遠有全部欄位），依表頭名稱挑固定欄位（MY_BASE ＋ 全部題目欄），照片從格子裡的連結下載，
寫成兩列表頭、照片釘在所屬題目格子的 .xlsx，交給 build_data.py。讀網頁失敗時才退回點網站「匯出」。

需要的環境變數（在 GitHub → Settings → Secrets and variables → Actions 設定）：
    UBM_ACCOUNT   帳號
    UBM_PASSWORD  密碼
選用：
    UBM_COMPANY   公司名稱（ttl.unidyna.com 會自動帶入，通常不需要）
    UBM_DATE_FROM 拜訪起始日（預設今天；要補抓多天時再設定）
    UBM_DATE_TO   拜訪迄日（預設今天；補抓過去區間時設定）
    UBM_EXPORT_TEXT 匯出按鈕上的文字（預設自動找「匯出 / Excel / 下載」）
    UBM_MODE      設為 export ＝ 不讀網頁、直接用網站「匯出」（舊做法）

用法：python scripts/fetch_ubm.py 輸出檔.xlsx
"""
import os
import re
import sys
from datetime import datetime, timedelta, timezone
import io
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import quote, urlsplit, parse_qsl, urlencode, urlunsplit

from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout

BASE = "https://ttl.unidyna.com"
TW = timezone(timedelta(hours=8))


def report_url(date_from, date_to):
    daterange = quote(f"{date_from} ~ {date_to}").replace("%20", "+")
    return (f"{BASE}/ubmsys_report_survey/form/134?page=&ch_id=&ch_store_id=&store_area_id="
            f"&dept_id=5&group_id=&user_area_id=&filter=1&user_is_leave=&sort_mode=1"
            f"&daterange={daterange}&survey_name=134&min_visit_time=&max_visit_time=")


XLSX_TYPES = ("spreadsheet", "excel", "octet-stream", "zip")


def describe(el):
    """回傳按鈕的簡短描述（只有文字與屬性，不含報表資料）"""
    return el.evaluate("""e => ({
        tag: e.tagName.toLowerCase(),
        text: (e.innerText || e.value || e.title || '').trim().replace(/\\s+/g, ' ').slice(0, 40),
        href: (e.getAttribute('href') || '').slice(0, 120),
        onclick: (e.getAttribute('onclick') || '').slice(0, 120),
        cls: (e.className || '').toString().slice(0, 60),
        visible: !!(e.offsetWidth || e.offsetHeight || e.getClientRects().length),
    })""")


def save_response(resp, out_path):
    ct = (resp.headers.get("content-type") or "").lower()
    body = resp.body()
    if resp.ok and (any(t in ct for t in XLSX_TYPES) or body[:2] == b"PK"):
        with open(out_path, "wb") as f:
            f.write(body)
        return True
    return False


def try_click(page, el, out_path):
    """點按鈕：接受直接下載、開新分頁下載、或新分頁就是檔案"""
    ctx = page.context
    pages_before = set(ctx.pages)
    try:
        with page.expect_download(timeout=600_000) as dl:
            el.click(timeout=15_000)
        dl.value.save_as(out_path)
        return True
    except PWTimeout:
        pass
    except Exception as e:
        print("   點擊失敗：", type(e).__name__, str(e).splitlines()[0][:120])
        return False
    # 有開新分頁？
    for np in [p for p in ctx.pages if p not in pages_before]:
        try:
            with np.expect_download(timeout=600_000) as dl:
                np.wait_for_load_state()
            dl.value.save_as(out_path)
            return True
        except Exception:
            if np.url.startswith("http") and save_response(page.request.get(np.url), out_path):
                return True
    return False


SKIP_EXPORT = r"無照片|排程|進度|分析|直式|純值"


def search_range(page, date_from, date_to):
    """在「紀錄時間」填入日期區間，按「搜尋」等結果載入"""
    value = f"{date_from} ~ {date_to}"
    inp = page.locator("input[name=daterange]")
    if inp.count() == 0:
        inp = page.locator("xpath=//*[contains(normalize-space(text()),'紀錄時間')]/following::input[1]")
    if inp.count() == 0:
        sys.exit("找不到「紀錄時間」日期欄位")
    info = inp.first.evaluate("""(e, v) => {
        const [a, b] = v.split(' ~ ');
        const log = [];
        e.removeAttribute('readonly');
        e.value = v;
        if (window.jQuery) {
            const $e = jQuery(e), p = $e.data('daterangepicker');
            if (p && typeof p.setStartDate === 'function' && typeof p.setEndDate === 'function') {
                try { p.setStartDate(a); p.setEndDate(b); log.push('daterangepicker'); } catch (err) { log.push('picker err ' + err); }
            } else if (p) {
                log.push('picker keys: ' + Object.keys(p).slice(0, 15).join(','));
            }
            e.value = v;
            try { $e.trigger('change'); } catch (err) {}
        }
        e.dispatchEvent(new Event('input', { bubbles: true }));
        e.dispatchEvent(new Event('change', { bubbles: true }));
        e.value = v;
        return { name: e.name, id: e.id, value: e.value, form: !!e.form, log };
    }""", value)
    print("日期欄位：", info)
    btn = None
    for loc in (page.locator(".btn:visible", has_text=re.compile(r"^\s*搜尋\s*$")),
                page.get_by_role("button", name="搜尋"),
                page.locator("button:visible, a.btn:visible, input[type=submit]:visible").filter(has_text="搜尋")):
        if loc.count():
            btn = loc.last
            break
    if btn is None:
        sys.exit("找不到「搜尋」按鈕")
    try:
        with page.expect_navigation(timeout=120_000):
            btn.click()
    except PWTimeout:
        pass  # 有些頁面用 AJAX 更新，不會換頁
    page.wait_for_load_state("networkidle", timeout=180_000)
    now = page.locator("input[name=daterange]").first.input_value() if page.locator("input[name=daterange]").count() else "?"
    print(f"已搜尋 紀錄時間：{now}（目標 {value}）")
    if now != "?" and now.replace(" ", "") != value.replace(" ", ""):
        print("⚠ 日期欄位和目標不同，請確認業務王的日期格式")


def export_variants(url, page):
    """匯出連結會帶「最後修改時間＝今天」與月份篩選，會漏掉之前的問卷 → 改成和拜訪日期相同的區間"""
    from urllib.parse import urlsplit, parse_qsl, urlencode, urlunsplit
    parts = urlsplit(url)
    q = parse_qsl(parts.query, keep_blank_values=True)
    d = dict(q)
    today = datetime.now(TW).strftime("%Y-%m-%d")
    s_, e_ = d.get("str_date"), d.get("end_date")
    if not (s_ and e_):
        dr = page.locator("input[name=daterange]")
        if dr.count() and "~" in dr.first.input_value():
            s_, e_ = [x.strip() for x in dr.first.input_value().split("~")]

    def build(drop_month):
        out = []
        for k, v in q:
            if k == "str_date_last_edited" and s_:
                v = s_
            elif k == "end_date_last_edited" and e_:
                v = max(e_, today)  # 補抓舊區間時，之後才修改過的問卷也要抓到
            elif k == "str_date" and s_:
                v = s_
            elif k == "end_date" and e_:
                v = e_
            elif drop_month and k.startswith("unicharm_daterange"):
                continue
            out.append((k, v))
        if s_ and "str_date" not in d:
            out += [("str_date", s_), ("end_date", e_)]
        return urlunsplit(parts._replace(query=urlencode(out, safe="[]~")))

    return [("修改時間同拜訪區間、不限月份", build(True)), ("修改時間同拜訪區間", build(False)), ("原始連結", url)]


def valid_export(path):
    """確認是問卷匯出檔（有「店家地址」表頭），並印出資料筆數"""
    try:
        import openpyxl
        ws = openpyxl.load_workbook(path, read_only=True).worksheets[0]
        rows = 0
        hdr = False
        for i, r in enumerate(ws.iter_rows(values_only=True)):
            if i < 15 and any(str(c).strip() == "店家地址" for c in r if c):
                hdr = True
            elif hdr and r and any(r):
                rows += 1
        print(f"   檔案 {os.path.getsize(path):,} bytes，表頭{'有' if hdr else '沒有'}「店家地址」，約 {rows} 列")
        if not hdr:
            # 診斷：問卷可能改版、欄位改名 → 只印出工作表名稱與前幾列的欄位標題（不含資料列內容）
            wb = openpyxl.load_workbook(path, read_only=True)
            for w in wb.worksheets:
                print(f"   工作表「{w.title}」約 {w.max_row} 列 × {w.max_column} 欄")
                for i, r in enumerate(w.iter_rows(values_only=True, max_row=4)):
                    cells = [str(c).strip()[:14] for c in r if c not in (None, "") and not re.search(r"\d{5,}", str(c))]
                    print(f"     第{i + 1}列：", cells[:80])
        return hdr and rows > 0
    except Exception as e:
        print("   無法讀取為 Excel：", type(e).__name__)
        return False


def download_export(page, out_path):
    label = os.environ.get("UBM_EXPORT_TEXT")
    pattern = re.compile(re.escape(label) if label else r"匯出|Excel|EXCEL|excel|下載|export|Export")
    sel = "a, button, input[type=button], input[type=submit], li[onclick], span[onclick], div[onclick]"
    cands = []
    for el in page.locator(sel).all():
        try:
            d = describe(el)
        except Exception:
            continue
        if re.search(SKIP_EXPORT, d["text"]):
            continue  # 無照片 / 排程 / 進度 不是要的那顆
        if pattern.search(d["text"]) or pattern.search(d["href"]) or pattern.search(d["onclick"]):
            cands.append((el, d))
    print(f"找到 {len(cands)} 個匯出候選：")
    for i, (_, d) in enumerate(cands):
        print(f"  [{i}] {d}")
    if not cands:
        names = [t.strip() for t in page.locator("a, button").all_inner_texts() if t.strip()]
        print("頁面上的按鈕/連結文字：", names[:100])
        return False
    # 優先：「我的欄位」的「匯出(含圖)」（欄位已在業務王固定好）→ 文字剛好是「匯出」→ 看得到的 → 其他
    clean = lambda t: t.lstrip("+＋ ").strip().replace("（", "(").replace("）", ")").replace(" ", "")
    mine = [c for c in cands if clean(c[1]["text"]) == "匯出(含圖)"]
    exact = [c for c in cands if clean(c[1]["text"]) == "匯出"]
    cands.sort(key=lambda c: (clean(c[1]["text"]) != "匯出", not c[1]["visible"]))
    if mine:
        cands = mine[:1]
        print("使用「我的欄位 → 匯出(含圖)」")
    elif exact:
        cands = exact[:1]  # 有「匯出」就只用它，不去碰其他下載按鈕
    for i, (el, d) in enumerate(cands):
        print(f"嘗試 [{i}] {d['text'] or d['href']}")
        href = el.get_attribute("href") or ""  # 完整連結（d["href"] 只是截短的顯示用）
        if href and not href.startswith(("#", "javascript")):
            url = href if href.startswith("http") else BASE + (href if href.startswith("/") else "/" + href)
            for name, u in export_variants(url, page):
                print(f"   下載（{name}）：", u)
                try:
                    resp = page.request.get(u, timeout=1_500_000)  # 含照片的大檔可能要產生十幾分鐘
                    if save_response(resp, out_path) and valid_export(out_path):
                        print("   以連結下載成功")
                        return True
                    print("   下載內容不是有效的問卷匯出檔，HTTP", resp.status, resp.headers.get("content-type"))
                except Exception as e:
                    print("   連結下載失敗：", type(e).__name__, str(e).splitlines()[0][:120])
            continue  # 連結型按鈕：點擊也是同一個網址，不再重試
        if not d["visible"]:
            # 可能在下拉選單：先點開它的上層按鈕
            try:
                el.evaluate("""e => { const m = e.closest('.dropdown, .btn-group, .dropup');
                    const t = m && m.querySelector('[data-toggle=dropdown], .dropdown-toggle'); if (t) t.click(); }""")
                page.wait_for_timeout(500)
            except Exception:
                pass
        if try_click(page, el, out_path) and valid_export(out_path):
            print("   點擊下載成功")
            return True
    return False


# ---------- 同外掛「我的欄位 → 匯出(含圖)」：逐頁讀報表網頁 ----------
# 使用者在外掛固定好的基本欄位（2026-12-04 上傳的表頭），題目欄全部帶上
MY_BASE = ["最後編輯人員", "月份", "店家型態", "型態代碼", "店家", "店家代碼", "通路別", "店家電話", "客戶手機",
           "店家地址", "店家區域", "營業處", "業務員", "營業所/課", "打卡時間", "回報時間", "拜訪總時間",
           "最後修改時間"]  # 最後一欄不在外掛表頭裡：戰情室用來判斷問卷改過後以最新為準
NOT_DATA = ["編輯", "PDF 預覽", "開啟照片"]

# 在瀏覽器裡執行（沿用外掛 content.js 的表頭與格子解析）
JS_HEADS = r"""
const clean = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
const heads = t => {
  const g = [];
  [...t.querySelectorAll(':scope > thead > tr')].forEach((tr, r) => {
    g[r] = g[r] || []; let c = 0;
    for (const th of tr.children) {
      while (g[r][c] !== undefined) c++;
      const cs = +th.getAttribute('colspan') || 1, rs = +th.getAttribute('rowspan') || 1, o = { tx: clean(th.textContent) };
      for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) { g[r + i] = g[r + i] || []; g[r + i][c + j] = o; }
      c += cs;
    }
  });
  const n = Math.max(0, ...g.map(x => x.length)), out = [];
  for (let c = 0; c < n; c++) {
    const seen = [];
    for (const row of g) { const o = row[c]; if (o && o.tx !== '' && !seen.includes(o)) seen.push(o); }
    out.push({ name: seen.map(o => o.tx).join('_'), top: seen.length ? seen[0].tx : '', sub: seen.slice(1).map(o => o.tx).join('_') });
  }
  return out;
};
"""

JS_INFO = "() => {" + JS_HEADS + r"""
  const t = document.querySelector('#fixTable');
  if (!t) return null;
  const baseNames = [...document.querySelectorAll('#dynamic_button input[type=checkbox]')].map(i => clean(i.value));
  const ex = [...document.querySelectorAll('a')].map(a => a.getAttribute('href') || '').find(h => /\/horizontal\/1\/1\?/.test(h)) || '';
  const all = [...t.querySelectorAll('tbody tr')];
  const diag = { url: location.pathname + location.search.replace(/daterange=[^&]*/, 'daterange=…').slice(0, 300), anyTr: all.length,
    tds: [...new Set(all.slice(0, 30).map(tr => tr.children.length))].join(','), pag: document.querySelectorAll('.pagination a').length };
  return { H: heads(t), baseNames, diag, ex: ex ? new URL(ex, location.href).href : '' };
}"""

JS_PAGES = "async ([url, want, first, last]) => {" + JS_HEADS + r"""
  const cellText = td => { const c = td.cloneNode(true); c.querySelectorAll('p, img, a, button, script').forEach(e => e.remove()); return clean(c.textContent); };
  const cellPics = td => [...td.querySelectorAll('img')].map(im => { const a = im.closest('a'); return (a && a.getAttribute('href')) || im.getAttribute('data-img') || im.getAttribute('src') || ''; })
    .filter(u => /^https?:/i.test(u)).filter((u, i, arr) => arr.indexOf(u) === i);
  const ps = [];
  for (let p = first; p <= last; p++) ps.push(p);
  const docs = await Promise.all(ps.map(async p => {
    const r = await fetch(url.replace('__PAGE__', p), { credentials: 'include' });
    return new DOMParser().parseFromString(await r.text(), 'text/html');
  }));
  return docs.map(d => {
    const maxp = Math.max(1, ...[...d.querySelectorAll('.pagination a')].map(a => +(((a.getAttribute('href') || '').match(/[?&]page=(\d+)/) || [])[1] || 0)));
    const t = d.querySelector('#fixTable'); if (!t) return { maxp, rows: null, diag: { noTable: true, tables: d.querySelectorAll('table').length, title: clean((d.querySelector('title') || {}).textContent).slice(0, 30), len: d.body ? d.body.innerHTML.length : 0 } };
    const hh = heads(t), idx = want.map(n => hh.findIndex(h => h.name === n));
    const trs = [...t.querySelectorAll(':scope > tbody > tr')].filter(tr => tr.children.length === hh.length);
    const all = [...t.querySelectorAll('tbody tr')];
    const diag = { thead: t.querySelectorAll(':scope > thead > tr').length, nh: hh.length, directTr: t.querySelectorAll(':scope > tbody > tr').length,
      anyTr: all.length, tds: [...new Set(all.slice(0, 30).map(tr => tr.children.length))].join(','), tables: d.querySelectorAll('table').length,
      title: clean((d.querySelector('title') || {}).textContent).slice(0, 30) };
    return { maxp, diag, sig: trs.length ? clean(trs[0].textContent) + '|' + trs.length : '',
      rows: trs.map(tr => ({ v: idx.map(i => i < 0 ? '' : cellText(tr.children[i])), p: idx.map(i => i < 0 ? [] : cellPics(tr.children[i])) })) };
  });
}"""


def list_url(url, page_marker=True):
    """匯出連結／報表網址 → 逐頁讀的網址（page_status=on、page=__PAGE__）"""
    parts = urlsplit(url)
    path = re.sub(r"/horizontal/1(/1)?$", "", parts.path)
    q = [(k, v) for k, v in parse_qsl(parts.query, keep_blank_values=True) if k not in ("page", "page_status")]
    q = [("page_status", "on")] + q + [("page", "__PAGE__")]
    return urlunsplit(parts._replace(path=path, query=urlencode(q, safe="[]~_")))


def read_pages(page, url, want, max_pages=3000):
    rows, prev, nxt, maxp = [], None, 1, 1
    while nxt <= maxp and nxt <= max_pages:
        last = min(maxp, nxt + (0 if nxt == 1 else 7))
        res = page.evaluate(JS_PAGES, [url, want, nxt, last])
        nxt = last + 1
        stop = False
        for r in res:
            maxp = max(maxp, r["maxp"])
            if stop or r["rows"] is None or not r["rows"] or r["sig"] == prev:
                stop = True
                continue
            prev = r["sig"]
            rows += r["rows"]
        if stop:
            break
        if nxt % 40 == 1:
            print(f"   已讀 {nxt - 1}／{maxp} 頁，{len(rows)} 筆", flush=True)
    return rows


def fetch_photo(url):
    import requests
    from PIL import Image
    for attempt in range(3):
        try:
            r = requests.get(url, timeout=60, headers={"User-Agent": "Mozilla/5.0"})
            if r.ok and r.content:
                im = Image.open(io.BytesIO(r.content))
                w, h = im.size
                fmt = im.format or "?"
                ext = "jpg"
                data = r.content
                if w > 800 or fmt != "JPEG":  # 網站照片多為 PNG（每張約 1.3 MB）、WebP 會被 openpyxl 轉成 PNG → 一律轉 JPEG 0.85
                    im = im.convert("RGB")
                    if w > 800:
                        im = im.resize((800, round(h * 800 / w)), Image.LANCZOS)
                    b = io.BytesIO(); im.save(b, "JPEG", quality=85); data = b.getvalue()
                    w, h = im.size
                    ext = "jpg"
                return {"data": data, "w": w, "h": h, "ext": ext, "fmt": fmt, "orig": len(r.content)}
        except Exception:
            pass
    return None


def write_xlsx(out_path, meta, rows, photos):
    """兩列表頭（同網站／外掛），照片以 oneCellAnchor 釘在所屬題目格子"""
    import openpyxl
    from openpyxl.drawing.image import Image as XImage
    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "問卷"
    two = any(m["sub"] for m in meta)
    nh = 2 if two else 1
    bold, center = Font(bold=True), Alignment(horizontal="center", vertical="center")
    for c, m in enumerate(meta, 1):
        ws.cell(1, c, m["top"] if two else m["name"]).font = bold
        if two:
            ws.cell(2, c, m["sub"] or None).font = bold
    if two:
        c = 0
        while c < len(meta):
            if not meta[c]["sub"]:
                ws.merge_cells(start_row=1, start_column=c + 1, end_row=2, end_column=c + 1); c += 1; continue
            e = c
            while e + 1 < len(meta) and meta[e + 1]["sub"] and meta[e + 1]["top"] == meta[c]["top"]:
                e += 1
            if e > c:
                ws.merge_cells(start_row=1, start_column=c + 1, end_row=1, end_column=e + 1)
            c = e + 1
    for row in ws.iter_rows(min_row=1, max_row=nh):
        for cell in row:
            cell.alignment = center
    numre = re.compile(r"^-?(0|[1-9]\d{0,5})(\.\d+)?$")
    for r, row in enumerate(rows):
        for c, v in enumerate(row["v"]):
            if v == "":
                continue
            ws.cell(nh + 1 + r, c + 1, (float(v) if "." in v else int(v)) if numre.match(v) else v)
    EMU, PH, GAP = 9525, 190, 4
    off = {}
    for (r, c), plist in sorted(photos.items()):
        for ph in plist:
            dw = min(320, max(40, round(PH * ph["w"] / ph["h"])))
            dh = round(dw * ph["h"] / ph["w"])
            x = off.get((r, c), GAP)
            off[(r, c)] = x + dw + GAP
            img = XImage(io.BytesIO(ph["data"]))
            img.width, img.height = dw, dh
            img.anchor = OneCellAnchor(_from=AnchorMarker(col=c, colOff=x * EMU, row=nh + r, rowOff=GAP * EMU),
                                       ext=XDRPositiveSize2D(dw * EMU, dh * EMU))
            ws.add_image(img)
        ws.row_dimensions[nh + 1 + r].height = 150
        ws.column_dimensions[get_column_letter(c + 1)].width = max(ws.column_dimensions[get_column_letter(c + 1)].width or 0,
                                                                    (off[(r, c)] + 5) / 7)
    ws.freeze_panes = ws.cell(nh + 1, 1)
    wb.save(out_path)


def fetch_by_pages(page, out_path):
    """回傳 True＝已寫檔、"empty"＝期間內沒有問卷、False＝讀不到網頁（改用網站匯出）"""
    info = page.evaluate(JS_INFO)
    if not info:
        print("報表頁沒有 #fixTable 表格，改用網站匯出")
        return False
    H, base_names = info["H"], [n for n in info["baseNames"] if n not in NOT_DATA]
    names = [h["name"] for h in H]
    # 題目欄＝有子標題的欄（例：題目「店家型態」_「店家型態」＝細項型態，和基本欄「店家型態」同名，外掛會漏掉），
    # 或標題不是基本欄的欄
    q_cols = [h["name"] for h in H if h["sub"] or (h["top"] not in base_names and h["top"] not in NOT_DATA)]
    missing = [n for n in MY_BASE if n not in names]
    want = [n for n in MY_BASE if n in names] + q_cols
    meta = [next(h for h in H if h["name"] == n) for n in want]
    print(f"網頁表格 {len(H)} 欄；取用基本欄 {len(want) - len(q_cols)} 欄＋題目欄 {len(q_cols)} 欄")
    print("目前報表頁：", info.get("diag"))
    if missing:
        print("⚠ 網頁上沒有這些基本欄：", missing)
    if "店家地址" not in want:
        print("網頁表格沒有「店家地址」，改用網站匯出")
        return False

    # 候選網址：目前報表頁、匯出連結（改成修改時間同拜訪區間…）→ 先各讀第 1 頁，選頁數／筆數最多的
    cands = [("報表頁", page.url)]
    if info["ex"]:
        cands += export_variants(info["ex"], page)
    best = None
    for name, u in cands:
        lu = list_url(u)
        try:
            r = page.evaluate(JS_PAGES, [lu, want, 1, 1])[0]
        except Exception as e:
            print(f"   {name}：讀取失敗 {type(e).__name__}")
            continue
        n = len(r["rows"] or [])
        score = (r["maxp"] if n else 0, n)
        print(f"   {name}：第 1 頁 {n} 筆，共約 {r['maxp']} 頁", r.get("diag"))
        if r["rows"] is not None and (best is None or score > best[0]):
            best = (score, name, lu)
    if best is None:
        print("每個網址都讀不到表格，改用網站匯出")
        return False
    print(f"使用「{best[1]}」逐頁讀取")
    rows = read_pages(page, best[2], want)
    print(f"讀到 {len(rows)} 筆問卷")
    if not rows:
        return "empty"

    jobs = [(r, c, u) for r, row in enumerate(rows) for c, us in enumerate(row["p"]) for u in us]
    print(f"下載照片 {len(jobs)} 張…", flush=True)
    with ThreadPoolExecutor(6) as ex:
        got = list(ex.map(lambda j: fetch_photo(j[2]), jobs))
    photos, fail = {}, 0
    for (r, c, _), ph in zip(jobs, got):
        if ph is None:
            fail += 1
        else:
            photos.setdefault((r, c), []).append(ph)
    from collections import Counter
    ok = [g for g in got if g]
    print(f"照片完成 {len(ok)} 張" + (f"，{fail} 張抓不到" if fail else "")
          + f"；格式 {dict(Counter(g['fmt'] for g in ok))}，原檔 {sum(g['orig'] for g in ok) / 1e6:.1f} MB → {sum(len(g['data']) for g in ok) / 1e6:.1f} MB")
    write_xlsx(out_path, meta, rows, photos)
    return True


def login_diag(page, resp):
    """登入頁異常時印出頁面概況（網址、標題、欄位、按鈕、可見文字開頭；不含任何帳密），並存截圖供下載檢查"""
    try:
        print("── 登入頁診斷 ──")
        print("HTTP：", resp.status if resp else "?", "｜網址：", page.url, "｜標題：", page.title())
        info = page.evaluate(r"""() => ({
            inputs: [...document.querySelectorAll('input, select')].map(e => [e.tagName.toLowerCase(), e.type || '', e.id || '', e.name || '',
                !!(e.offsetWidth || e.offsetHeight)]).slice(0, 30),
            buttons: [...document.querySelectorAll('button, a.btn, input[type=submit]')].map(e => (e.innerText || e.value || '').trim().slice(0, 20)).filter(Boolean).slice(0, 20),
            forms: [...document.querySelectorAll('form')].map(f => (f.id || '') + ' ' + (f.getAttribute('action') || '')).slice(0, 10),
            iframes: [...document.querySelectorAll('iframe')].map(f => (f.src || '').slice(0, 80)),
            text: (document.body ? document.body.innerText : '').replace(/\s+/g, ' ').trim().slice(0, 400),
        })""")
        for k, v in info.items():
            print(f"{k}：", v)
        out = os.environ.get("RUNNER_TEMP", ".") + "/login-page.png"
        page.screenshot(path=out, full_page=True)
        print("截圖：", out)
    except Exception as e:
        print("診斷失敗：", type(e).__name__, str(e)[:120])


def main(out_path):
    company, account, pwd = (os.environ.get(k, "") for k in ("UBM_COMPANY", "UBM_ACCOUNT", "UBM_PASSWORD"))
    if not (account and pwd):
        sys.exit("缺少 UBM_ACCOUNT / UBM_PASSWORD（請到 Settings → Secrets and variables → Actions 新增）")
    today = datetime.now(TW).strftime("%Y-%m-%d")
    date_to = os.environ.get("UBM_DATE_TO") or today
    date_from = os.environ.get("UBM_DATE_FROM") or date_to  # 預設只抓今天，與現有資料合併

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(accept_downloads=True, locale="zh-TW")
        page.set_default_timeout(60_000)
        page.on("dialog", lambda d: d.accept())  # 匯出前的 confirm() 視窗自動按確定

        # 1) 登入：網址的 ttl 會自動帶入公司，直接出現帳號密碼欄位
        resp = page.goto(f"{BASE}/ubmsys/login", wait_until="domcontentloaded", timeout=120_000)
        try:
            page.wait_for_selector("#loginForms", state="visible", timeout=45_000)
        except PWTimeout:
            login_diag(page, resp)
            if not company:
                sys.exit("登入頁沒有出現帳號密碼欄位；若需要公司名稱請設定 UBM_COMPANY")
            page.fill("#com_ename", company)
            page.click("text=下一步")
            page.wait_for_selector("#loginForms", state="visible")
        page.fill("#user_account", account)
        page.fill("#user_pwd", pwd)
        try:  # 首頁有時資源載入很久，等到頁面內容出現即可
            with page.expect_navigation(wait_until="domcontentloaded", timeout=120_000):
                page.click("#loginForms >> text=登入")
        except PWTimeout:
            pass
        if "/login" in page.url:
            sys.exit("登入失敗，請確認帳號密碼（或系統要求其他驗證）")
        print("登入成功")

        # 2) 打開問卷報表 → 填「紀錄時間」→ 按「搜尋」
        page.goto(report_url(date_from, date_to), wait_until="domcontentloaded", timeout=180_000)
        try:
            page.wait_for_load_state("networkidle", timeout=120_000)
        except PWTimeout:
            pass
        search_range(page, date_from, date_to)

        # 3) 同外掛「我的欄位 → 匯出(含圖)」逐頁讀網頁；不行才用網站匯出按鈕
        res = False
        if os.environ.get("UBM_MODE", "").lower() != "export":
            try:
                res = fetch_by_pages(page, out_path)
            except Exception as e:
                print("逐頁讀取失敗，改用網站匯出：", type(e).__name__, str(e).splitlines()[0][:160] if str(e) else "")
                res = False
        if res == "empty":
            print(f"{date_from} ~ {date_to} 沒有問卷資料，本次不更新")
            browser.close()
            return
        if res is not True and not download_export(page, out_path):
            sys.exit("所有匯出候選按鈕都試過了，沒有下載到檔案（上方有列出按鈕清單，可設定 UBM_EXPORT_TEXT 指定按鈕文字）")
        browser.close()
    print("已下載", out_path, os.path.getsize(out_path), "bytes")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "ubm_export.xlsx")
