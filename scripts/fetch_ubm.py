#!/usr/bin/env python3
"""自動登入業務王，下載問卷 134 的 Excel 匯出檔。

需要的環境變數（在 GitHub → Settings → Secrets and variables → Actions 設定）：
    UBM_ACCOUNT   帳號
    UBM_PASSWORD  密碼
選用：
    UBM_COMPANY   公司名稱（ttl.unidyna.com 會自動帶入，通常不需要）
    UBM_DATE_FROM 拜訪起始日（預設 2026-11-20），迄日自動為今天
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


SKIP_EXPORT = r"無照片|排程|進度|分析|直式"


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
    # 先試看得到的，再試藏在下拉選單裡的
    # 優先：文字剛好是「匯出」的按鈕 → 看得到的 → 其他
    cands.sort(key=lambda c: (c[1]["text"].lstrip("+＋ ").strip() != "匯出", not c[1]["visible"]))
    for i, (el, d) in enumerate(cands):
        print(f"嘗試 [{i}] {d['text'] or d['href']}")
        href = el.get_attribute("href") or ""  # 完整連結（d["href"] 只是截短的顯示用）
        if href and not href.startswith(("#", "javascript")):
            print("   連結：", href)
            if "daterange" not in href:
                # 匯出連結沒帶日期 → 補上目前搜尋條件
                dr = page.locator("input[name=daterange]")
                if dr.count():
                    from urllib.parse import quote_plus
                    href += ("&" if "?" in href else "?") + "daterange=" + quote_plus(dr.first.input_value())
                    print("   補上日期：", href[-40:])
            url = href if href.startswith("http") else BASE + (href if href.startswith("/") else "/" + href)
            try:
                if save_response(page.request.get(url, timeout=300_000), out_path):
                    print("   以連結直接下載成功")
                    return True
            except Exception as e:
                print("   連結下載失敗：", type(e).__name__)
        if not d["visible"]:
            # 可能在下拉選單：先點開它的上層按鈕
            try:
                el.evaluate("""e => { const m = e.closest('.dropdown, .btn-group, .dropup');
                    const t = m && m.querySelector('[data-toggle=dropdown], .dropdown-toggle'); if (t) t.click(); }""")
                page.wait_for_timeout(500)
            except Exception:
                pass
        if try_click(page, el, out_path):
            print("   點擊下載成功")
            return True
        # 有些系統點了會跳確認視窗
        for txt in ("確定", "確認", "OK", "下載"):
            btn = page.locator(f".modal.in button:has-text('{txt}'), .modal.show button:has-text('{txt}'), .swal2-confirm").first
            if btn.count() and btn.is_visible():
                print(f"   出現確認視窗，按「{txt}」")
                if try_click(page, btn, out_path):
                    return True
    return False


def main(out_path):
    company, account, pwd = (os.environ.get(k, "") for k in ("UBM_COMPANY", "UBM_ACCOUNT", "UBM_PASSWORD"))
    if not (account and pwd):
        sys.exit("缺少 UBM_ACCOUNT / UBM_PASSWORD（請到 Settings → Secrets and variables → Actions 新增）")
    date_from = os.environ.get("UBM_DATE_FROM") or "2026-11-20"
    date_to = datetime.now(TW).strftime("%Y-%m-%d")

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
