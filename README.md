# 台啤餐飲通路戰情網頁

網址（開啟 GitHub Pages 後）：`https://tba930044.github.io/ttl-warroom/`

## 功能
- 立體台灣地圖：下拉選單切換 全區（中彰投）／台中區／彰化區／南投區，即時顯示台啤與競品的冰箱排面佔有率
- 點縣市區塊 → 展開成行政區地圖，依門牌位置標出問卷店家；滑鼠移到店家可預覽照片，點擊看完整資料與所有照片
- 滾輪縮放、拖曳平移、雙擊重設視角；點行政區或右側長條可篩選
- 配色主題：經典台啤／金牌啤酒／18天生啤酒／金牌ONE啤酒（會記住上次的選擇）
- 佔有率 = 台啤啤酒總排面數 ÷（台啤 + 競品啤酒總排面數）。競品排面「未填」的問卷不列入計算，畫面上會標註

## 資料更新
**目前做法（2026-12-08 起）：使用者電腦上的 Chrome 外掛「我的問卷匯出」v5 自動上傳。**
2026-12-07 起業務王（Cloudflare）封鎖 GitHub 伺服器連線，GitHub 上的自動抓取無法使用（GitHub 內建排程已移除、cron-job.org 排程已停用）。
1. 外掛在設定時間（預設 08:15、10:15…20:15、21:00）於背景分頁打開問卷報表頁（使用者自己的業務王登入），
   逐頁讀「上次成功那天～今天」的問卷，固定欄位（17 個基本欄＋最後修改時間＋全部題目欄）＋照片（寬 900 JPEG）做成 xlsx
2. 上傳成 Release「inbox」的附件（第一次會自動建立這個 Release），再呼叫 workflow_dispatch（input `asset`＝檔名）
3. `.github/workflows/warroom-update.yml` 下載該附件 → `scripts/build_data.py` 與現有資料**合併**：同一家店以最新一筆問卷（含照片）為準，
   沒被拜訪的店保留；轉成 `data/stores.json`、壓縮照片到 `photos/`、地址轉經緯度（快取在 `data/geocode_cache.json`）→ commit → 刪除附件，GitHub Pages 隨即更新
- 外掛權杖：fine-grained token，只限本 repo，Contents 與 Actions 都 Read and write；只存在使用者電腦的 Chrome
- 外掛設定頁（按外掛圖示）可看每次執行紀錄；失敗時圖示出現紅色「!」

（舊做法，現被 Cloudflare 擋）`scripts/fetch_ubm.py` 由 GitHub 登入業務王逐頁讀報表；仍可手動 Run workflow（填起訖日）試試。

### 首次設定
1. Settings → Pages → Source 選 `Deploy from a branch`，Branch `main` / `(root)`
2. Settings → Secrets and variables → Actions → **Secrets** 新增：`UBM_ACCOUNT`（帳號）、`UBM_PASSWORD`（密碼）
3. （選用）同頁 **Variables** 新增 `UBM_DATE_FROM`（拜訪起始日，預設今天）、`UBM_EXPORT_TEXT`（匯出按鈕文字）
4. Actions → 「戰情網頁資料更新」→ Run workflow 先手動跑一次確認

### 排程（cron-job.org，已停用）
- cron-job.org 排程「戰情室更新」：週一～週五 8、10…22 點 17 分（Asia/Taipei），POST
  `https://api.github.com/repos/TBa930044/ttl-warroom/actions/workflows/warroom-update.yml/dispatches`，body `{"ref":"main"}`
- Header：`Authorization: Bearer <fine-grained token>`（只限本 repo、Actions: Read and write）、`Accept: application/vnd.github+json`
- 成功回 204。token 到期前要在 GitHub 重新產生並換到 cron-job.org

### 手動備案
把業務王匯出的 `.xlsx` 上傳到 `inbox/`（GitHub 網頁 Add file → Upload files），會自動更新網頁並刪除該檔。

### 修正店家位置
- **地址有誤或漏寫鄉鎮區**：在 `data/address_fix.json` 填 `"店家代碼": "正確地址"`，之後每次更新都改用正確地址（業務王那邊改好後可刪掉）。
- **位置不準**：`data/geocode_cache.json` 中把該地址改成 `{"lat": 24.1, "lng": 120.6, "precision": "manual"}`，之後不會再被覆蓋。
