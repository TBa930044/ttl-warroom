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

        # 2) 打開問卷報表（日期區間：起始日 ~ 今天）
        page.goto(report_url(date_from, date_to))
        page.wait_for_load_state("networkidle")
        print(f"報表頁：{date_from} ~ {date_to}")

        # 3) 找匯出按鈕並下載
        label = os.environ.get("UBM_EXPORT_TEXT")
        pattern = re.compile(re.escape(label) if label else r"匯出|Excel|EXCEL|下載")
        btn = page.locator("a, button, input[type=button], input[type=submit]").filter(has_text=pattern).first
        if btn.count() == 0:
            labels = page.locator("a, button").all_inner_texts()
            print("找不到匯出按鈕，頁面上的按鈕/連結文字：", [t.strip() for t in labels if t.strip()][:80])
            sys.exit(2)
        try:
            with page.expect_download(timeout=300_000) as dl:
                btn.click()
            dl.value.save_as(out_path)
        except PWTimeout:
            sys.exit("點了匯出但沒有開始下載；可能需要先勾選欄位或匯出改為寄信，請手動確認流程")
        browser.close()
    print("已下載", out_path, os.path.getsize(out_path), "bytes")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "ubm_export.xlsx")
