#!/usr/bin/env python3
"""自動登入業務王，下載問卷 134 的 Excel 匯出檔。

需要的環境變數（在 GitHub → Settings → Secrets and variables → Actions 設定）：
    UBM_ACCOUNT   帳號
    UBM_PASSWORD  密碼
選用：
    UBM_COMPANY   公司名稱（ttl.unidyna.com 會自動帶入，通常不需要）
    UBM_DATE_FROM 拜訪起始日（預設今天；要補抓多天時再設定）
    UBM_DATE_TO   拜訪迄日（預設今天；補抓過去區間時設定）
    UBM_EXPORT_TEXT 匯出按鈕上的文字（預設自動找「匯出 / Excel / 下載」）

用法：python scripts/fetch_ubm.py 輸出檔.xlsx
"""
import os
import re
import sys
from datetime import datetime, timedelta, timezone
from urllib.parse import quote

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
        page.goto(f"{BASE}/ubmsys/login")
        try:
            page.wait_for_selector("#loginForms", state="visible", timeout=20_000)
        except PWTimeout:
            if not company:
                sys.exit("登入頁沒有出現帳號密碼欄位；若需要公司名稱請設定 UBM_COMPANY")
            page.fill("#com_ename", company)
            page.click("text=下一步")
            page.wait_for_selector("#loginForms", state="visible")
        page.fill("#user_account", account)
        page.fill("#user_pwd", pwd)
        with page.expect_navigation():
            page.click("#loginForms >> text=登入")
        if "/login" in page.url:
            sys.exit("登入失敗，請確認帳號密碼（或系統要求其他驗證）")
        print("登入成功")

        # 2) 打開問卷報表 → 填「紀錄時間」→ 按「搜尋」
        page.goto(report_url(date_from, date_to))
        page.wait_for_load_state("networkidle")
        search_range(page, date_from, date_to)

        # 3) 找匯出按鈕並下載
        if not download_export(page, out_path):
            sys.exit("所有匯出候選按鈕都試過了，沒有下載到檔案（上方有列出按鈕清單，可設定 UBM_EXPORT_TEXT 指定按鈕文字）")
        browser.close()
    print("已下載", out_path, os.path.getsize(out_path), "bytes")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "ubm_export.xlsx")
