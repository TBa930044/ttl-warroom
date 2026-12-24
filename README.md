# 台啤餐飲通路戰情網頁

網址（開啟 GitHub Pages 後）：`https://tba930044.github.io/ttl-warroom/`

## 功能（2026-12-21 起改用新問卷 116「即飲通路店家樣貌」）
- **頂端即時價格看板**：依縣市分頁（台中區／彰化區／南投區），每個品項顯示「最多店家填的售價」（眾數；一樣多取較低價），
  下方為填該價格的店家數與佔比，滑鼠移上去看完整價格分布。會跟著上方的店家等級篩選
  點一下品項：價格分布視窗固定，點價格展開是哪幾家店，點店名看店家資料與冰箱照片；點視窗外任意處取消
- **左側競品活動**：價格促銷／贈品促銷／遊戲促銷／其他活動 4 個圖示，紅色數字＝目前範圍內有辦該類活動的店家數（0 家不顯示）；
  點圖示列出活動，同品牌、同內容的活動合併成一筆（列出所有店家），附活動照片
- **右側冰箱排面佔有率**：依公司（台啤／南聯／海尼根／麒麟／其他）畫圓餅圖，點公司看各品項排面佔比。
- **餐廳類型佔有率**（右側，競品鋪貨率下方）：每種餐廳類型一條公司排面百分比堆疊橫條，顏色同圓餅。類型取自問卷題目「店家型態」
  （和基本欄同名，靠子標題分辨；改名「餐廳型態」也認得）；最新問卷沒填就沿用上次，再沒有就用舊問卷存檔（`python3 scripts/build_v2.py --fill-rtype`）
  點類型 → 畫面中間跳出該類型的店家名單小視窗，背景是 `img/rtype/*.jpg` 情境圖（AI 生成，1200px 寬），點店名看店家資料；類型→圖檔對應表在 index.html 的 `RT_IMG`，對不到的新類型用 other.jpg
  公司歸屬：南聯＝百威、雪山、可樂娜系列；海尼根＝海尼根、星銀、虎牌系列；麒麟＝BAR、一番搾；其他＝朝日等
- **中間地圖**：切換全區（中彰投）／台中區／彰化區／南投區；點縣市展開行政區，依門牌位置標出店家；
  點店家看完整資料：各品項「排面數・佔比｜售價」、TTL 與競品商化物、競品活動、本次與前次照片
- 滾輪縮放、拖曳平移、雙擊重設視角；點行政區或右側長條可篩選
- 配色主題：經典台啤／金牌啤酒／18天生啤酒／金牌ONE啤酒（會記住上次的選擇）
- 新手導覽：第一次開啟網頁會自動播放 7 步操作導覽；右上角「?」可隨時再看
- 台啤佔有率 = 台啤各品項排面數加總 ÷ 全部品牌排面數加總。完全沒填排面的問卷不列入計算，畫面上會標註
- 舊問卷（134）資料另存於 `data/archive/stores-survey134.json`，不再顯示；兩份問卷都有的店家，舊照片當作「前次」照片

## 資料更新
**目前做法（2026-12-08 起）：使用者電腦上的 Chrome 外掛「我的問卷匯出」自動上傳（v6.1 起抓「即飲通路」店家樣貌，業務王報表編號 280、通路 ch_id=30）。**
2026-12-07 起業務王（Cloudflare）封鎖 GitHub 伺服器連線，GitHub 上的自動抓取無法使用（GitHub 內建排程已移除、cron-job.org 排程已停用）。
1. 外掛在設定時間（預設 12:15、14:15、16:15、18:15、20:15、21:00）於背景分頁打開問卷報表頁（使用者自己的業務王登入；
   報表網址可在外掛設定頁「問卷報表網址」改），
   逐頁讀「上次成功那天～今天」的問卷，固定欄位（17 個基本欄＋最後修改時間＋全部題目欄）＋照片（寬 900 JPEG）做成 xlsx
2. 上傳成 Release「inbox」的附件（第一次會自動建立這個 Release），再呼叫 workflow_dispatch（input `asset`＝檔名）
3. `.github/workflows/warroom-update.yml` 下載該附件 → `scripts/build_data.py`（偵測到新問卷格式時交給 `scripts/build_v2.py`）與現有資料**合併**：同一家店以最新一筆問卷（含照片）為準，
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

### 修正競品活動品牌（業務打錯時）
`data/act_fix.json` 放更正規則（`from` 為正規式、`to` 為取代文字），每次更新都會套用；原文留在該筆活動的 `orig`，規則刪掉後下次更新即還原。
只改規則、不等下次更新：`python3 scripts/build_v2.py --fix-acts`。
目前規則：活動文字裡的「虎牌」「虎牌啤酒」一律改成「虎牌冰釀」（2026-12 虎牌本身沒有活動）。
