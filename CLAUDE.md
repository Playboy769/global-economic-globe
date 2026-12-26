# Claudecode — Repo Map & Rules

This directory holds several **unrelated** personal projects side by side. Read this before
moving, deleting, or assuming anything about what's "dead" — a lot of it looks like clutter
but has an active deployment behind it.

## Mandatory pre-task clarification

Before starting **any** task in this repo — regardless of how clear the request seems — first
**re-read this entire CLAUDE.md file** (even if its content was already loaded into context
earlier in the session — read it again from disk every single time), then ask the user at least
10 clarifying questions and wait for answers before doing any work. `AskUserQuestion`'s per-call
max is 4 questions, so reaching 10 means multiple back-to-back calls (e.g. 4 + 4 + 2) — do not
stop at one call. This applies even when the request looks unambiguous. This overrides the
general "Auto Mode" bias toward proceeding without confirmation for this repo specifically.

## 功能位置對照表（改東西前先查這張表）

> **桌面成果清單 PDF（2026-12-23）**：`scripts/achievements/build.py` 產生桌面的 `我做過的東西.pdf`＋`.tex`，
> Windows 排程 `AchievementsPdfWeekly` 每週一 09:00 自動重跑（關機錯過會補跑），結果寫在同資料夾 `last-run.log`。
> 網站作品、下架清單、commit 統計自動讀取；其他專案的說明在 `items.json`，`projects/` 新資料夾沒寫會列在「新專案」。
> 改 Works 卡片的 HTML 結構時要一併確認它還解析得到（數量不符會直接報錯、不覆蓋舊 PDF）。

> **已下架（2026-12-23）**：`/volsurface`、`/brownian`、`/earnings-quiz`、`/high-price`、`/options-strategies`
> 線上回 410、Works 卡片已移除，**檔案全部保留**（使用者：「有需要時我會叫出」）。清單在 `globe-invest/server.js`
> 的 `RETIRED_PATHS`，恢復步驟與卡片 HTML 在 `archive/retired-tools.md`。`/api/high-price/*` 仍在用（`/warning` 依賴）。
> 下文各表的對應列是檔案位置參考，不代表目前線上可用。

**觸發規則**：使用者只要說「要修改 / 改一下 / 調整 XX 功能」（或同義），**第一步先在本節
表格用功能名稱定位**，讀出：① dev repo、② folder、③ 要編輯的 file、④ 檔內錨點（id/行）、
⑤ route/URL、⑥ **有沒有部署鏡像要一起改**。不要每次重新 grep 找位置——先查表，查不到或
表可能過期才 grep 驗證，並順手更新本表。改完若該列標了鏡像，依對應 sync 規則同步（見
下方 Deployment topology 與 sync scripts）。所有路徑相對本 repo 根
`C:\Users\ryan9\OneDrive\桌面\Claudecode`。

> 「現況一致 ✅ / 已分歧 ⛔」是**製表當下（2026-07-18）**的快照，會過期；同步前仍以實際
> diff 為準，不要只信這欄。

### 1. OutsideFramework 作品集首頁
- 本 repo (`global-economic-globe.git`) · `app/OutsideFramework/index.html`（+`assets/`、`admin.html`）· 本地 `outside-framework` :8125
- **部署**：Dockerfile → `node /server.js`（**不是 nginx**）。**無鏡像、無需同步**。線上 `ofw.up.railway.app`。
- ⚠️ 本目錄根的 `nginx.conf` 已是**孤兒檔**，Dockerfile 沒有引用它；別再照它推論部署方式。

**這是一個有後端的服務，不是靜態站。** 根目錄三個檔案才是真正的執行體，改動時它們與 HTML 同等重要：

| 檔案 | 職責 | 動到時要注意 |
|---|---|---|
| `server.js` | HTTP 路由、Google OAuth、guest/full 兩種 HTML 變體、handoff token 簽發 | 請求標頭（Host / X-Forwarded-Proto / X-Forwarded-For）**一律不可信**，不得用來決定 cookie 旗標、origin 或速率限制分桶 |
| `auth.js` | HMAC token 簽發與驗證、cookie、速率限制 | **必須與 globe-invest / structural_holes / article_db 的副本逐字一致**（Python 版為 `auth.py`），且四邊共用同一組 `AUTH_SIGNING_SECRET` |
| `analytics.js` | 訪客流量 SQLite（`node:sqlite`，Railway volume `/data`） | 欄位名要進 `GROUPABLE` 白名單才能拿來 GROUP BY |

### Token 規則（2026-07-30 安全稽核後，五個服務一致）

**每張 token 都必須帶 `aud`（目標服務 origin）與 `typ`（`session` / `handoff` / `state`），
且簽章金鑰由 `aud` 衍生**：

```
service_key(aud) = HMAC-SHA256(AUTH_SIGNING_SECRET, "ofw-token-v2|" + aud)
```

所以為 globe-invest 簽的 token 在 article-db **簽章根本對不上**，不是靠某處記得比對欄位。
用 `signFor()` / `verifyFor()`（Python：`sign_for()` / `verify_for()`），**不要**直接用
`signToken` / `verifyToken` 做存取控制 —— 前者沒指定 `aud` 就無法呼叫（因為 `aud` 決定金鑰），
後者可以，那正是出事的地方。

稽核前的狀況：`aud` 有簽名卻從未在 session 路徑被檢查，而且**每個服務簽給自己的 session
cookie 完全沒有 `aud`** —— `sh_sid`/`gi_sid`/`adb_sid` 三張 cookie 彼此可互換，等於萬用鑰匙。
handoff token 又是掛在網址 `?auth=` 上傳遞，會經由 Referer、瀏覽器歷史與下游 log 外洩。

⚠️ **`auth.js` / `auth.py` 改動必須五個服務同步**（root、globe-invest、structural_holes、
article_db、projects/gaoye-mock-exam），否則跨網域登入會斷。且因為 Railway 無法原子性
同時部署五個服務，切換簽章方案時**先推四個下游、最後推 ofw** —— 下游都有迴圈斷路器，
這個順序讓中間窗口變成一次 503 說明頁；反過來推會變成瀏覽器無限重導向。

> 新增下游服務時要動的四個地方（2026-08-21 加 gaoye-mock-exam 時的實際清單）：
> ① 五份 auth 副本的 `ALLOWED_ORIGINS`（＋`DEV_ORIGINS` 的本地 port）、
> ② ofw `server.js` 的 `GATED_ORIGINS`、③ 新服務自己的登入閘門（照抄
> `globe-invest/server.js` 的 gate，含**迴圈斷路器**）、④ 新服務的 Railway 變數
> `AUTH_SIGNING_SECRET` 與 `AUTHORIZED_EMAILS`。
> 變數用跨服務引用 `${{Outside Framework.AUTH_SIGNING_SECRET}}` 設定，換金鑰時會跟著變；
> 但注意 **`railway variables` 會把引用解析後的值印出來**，別在共享畫面或紀錄裡跑它。

> 目前**尚未**做的是縮小爆炸半徑：四邊仍共用同一把 master secret，彼此都能推導出對方的金鑰。
> 要讓每個服務只持有自己的衍生金鑰，需要在三個 Railway 服務各設一組環境變數。

| 小功能 | 檔內錨點 | 對外連結目的地 |
|---|---|---|
| 導覽列 Home/About/Works/Philosophy/Quotes | 行 278–284 | 同頁錨點 |
| About（Structured/Interactive/Narrative/Open Source）| 行 351–388 | — |
| Works 分類標題 Earnings/Network/Causal/Knowledge | 行 408–411 | — |
| Works 卡片 · 14 篇 earnings 報告 | 行 421–506 | `…/research/<TICKER>_…Analysis.html` |
| Works 卡片 · Sankey / Options / Brownian | 行 510 / 517 / 520 | `…/sankey`、`…/options`、`…/brownian` |
| Works 卡片 · Structural Holes | 行 522 | `structural-holes-production.up.railway.app/` |
| Works 卡片 · Article Database | 行 528 | `articlebase.up.railway.app/` |
| Works 卡片 · Globe/Invest/Causal/Warning/High-price | 行 651–657 | `…/globe` … `/high-price` |

**導覽列雙語慣例（2026-07-31 起）**：桌面導覽列（`.nav-links` 內的 6 個 SPA 分頁按鈕）採
「英文在上、中文小字在下」堆疊，標記為 `<span class="nb-en">`＋`<span class="nb-zh">`，CSS
用 `.nav-btn:has(.nb-zh)` 限定套用範圍——刻意不用裸的 `.nav-btn`，因為 `.mobile-dock` 的圖示
按鈕與 Login/Admin/Logout（`.nav-auth-btn`）都共用 `.nav-btn` 這個 class，`:has()` 可以精準
只選到真的包中文 span 的那 6 個按鈕，不會因為 CSS specificity 意外影響到另外兩種。

翻譯對照：Home→首頁、About→關於、Works→作品、Timeline→時間軸、Philosophy→哲學、
Quotes→語錄（語錄二字是照抄站內既有的 `aria-label="語錄進度"`，不是新造詞）。

⚠️ **這暫時只套用在導覽列，全站其他地方的英文標籤（`.about-label` 顯示的
"About"/"Works"/"Philosophy"/"Timeline" 等 eyebrow 字樣、Works 分類標籤、頁尾連結）仍是
純英文，是刻意保留、不是忘記改。若之後要把雙語擴大到那些地方，套用同一套
`.nb-en`/`.nb-zh` span 命名＋`:has()` 選擇器手法即可，但那是後續的獨立改動。

### 2. GlobalEco（globe 3D 地球）
- Dev：本 repo · `app/GlobalEco/index.html` · 本地 `globe` :8124
- **鏡像**：`globe-invest.git` · `globe-invest/app/globe/index.html` → `/globe` · **sync：`scripts/sync-globe-invest.ps1`**

| 小功能 | 錨點 id |
|---|---|
| 地球畫布 / 搜尋 | `globe-canvas`、`search-box`/`search-input`/`search-results`（行 413–416）|
| 視覺模式鈕 熱力/網路/排名/比較 | `btn-heatmap`/`btn-network`/`btn-ranking`/`btn-compare`（行 420–423）|
| 熱力圖圖例/模式 | `heatmap-legend`、`hm-mode`（行 429）|
| 國家資訊側欄 | `sidebar`/`country-info`/`country-header`（行 432–450）|
| 6 資料 tab 概覽/人口/農業/貿易/金融/社會 | `tab-nav` + `panel-overview…social`（行 453–464）|
| 雙邊貿易比較 | `panel-trade` > `trade-detail`（行 ~468）|
| 相關後端 | `globe-invest/server.js`：`/api/oil-prices`、`/api/stock-history` |

### 3. InvestFrame（invest 投資框架）
- Dev：本 repo · `app/InvestFrame/index.html` · 本地 `investframe` :8126
- **鏡像**：`globe-invest/app/invest/index.html` → `/invest` · **sync：`scripts/sync-globe-invest.ps1`**

| 小功能 | 錨點 id |
|---|---|
| 四環框架 總經/風險/產業/持倉 | `iv-ring-macro`/`-risk`/`-industry`/`-portfolio`（行 510–532）|
| 資訊 feed（搜尋/刪除/清單/詳情）| `iv-feed`/`iv-search`/`iv-feed-list`/`iv-feed-detail`（行 537–562）|
| 觀察清單 watchlist | `iv-wl`/`iv-wl-list`（行 574–580）|
| 每日筆記/週條/立場 | `iv-daily-note`/`iv-week-strip`/`iv-stance-wrap`（行 585–589）|
| 相關後端 | `globe-invest/server.js`：`/api/invest-data`、`/api/invest-groups`、`/api/og-fetch`、`/api/upload-asset`、`/api/asset/*` |

### 4. CausalFrame（causal 因果圖）
- Dev：本 repo · `app/CausalFrame/index.html` · 本地 `causalframe` :8128
- **鏡像**：`globe-invest/app/causal/index.html` → `/causal` · **sync：`scripts/sync-globe-invest.ps1`**

| 小功能 | 錨點 id |
|---|---|
| 工具列 復原/重做/圖層 | `cf-undo`/`cf-redo`/`cf-layer-up`/`cf-layer-down`（行 819–834）|
| 迴圈/槓桿/迷你圖/搜尋/暗色 | `cf-loops`/`cf-leverage`/`cf-minimap-btn`/`cf-search-btn`/`cf-dark-btn`（行 845–874）|
| 新增節點 文字/圖/PDF/嵌入/表格/畫布/圖引用/分隔線/**earnings 報告連結** | `cf-add-text…-divider`、`cf-add-earnings`（行 900–981）|
| 插入 earnings call 報告節點（連到 `/research/<TICKER>_..._Analysis.html`）| 按鈕 `cf-add-earnings`（行 980）· 選取器 `showEarningsInsertPicker`/`addEarningsRefNode` · 節點型別 `isEarningsRef` |
| 檔案 feed（資料夾/檔案/範本）| `cf-feed`/`cf-new-folder`/`cf-new-file`/`cf-tpl-btn`（行 951–960）|
| 畫布層 | `cf-canvas`/`cf-edges`/`cf-world`/`cf-nodes`/`cf-labels`（行 963–968）|
| 相關後端 | `globe-invest/server.js`：`/api/causal-files`、`/api/research-reports`（掃描部署鏡像 `globe-invest/app/research/` 列出可插入的 earnings 報告）|

### 5. globe-invest 專屬頁（**只在 globe-invest repo，本 repo 無 dev-source — 直接改該 repo**）
folder 一律 `globe-invest/app/<x>/index.html`。本地整站 `globe-invest-app` :8136。

| 頁面 | folder → route | 內部小功能 | 後端 API（`globe-invest/server.js`）|
|---|---|---|---|
| 高價股追蹤 | `high-price/` → `/high-price` | 清單 / 即時報價 / 指標 | `/api/high-price/list`、`/realtime`、`/metrics` |
| 警示雷達 | `warning/` → `/warning` | TWSE/TPEX 公告·處置·三大法人·除息 | `/api/warning/{twse,tpex}-*`（12 端點）、`/company-info`、`/price-change` |

### 6. 鏡像對（**手動同步，不在 sync script — 改完要自己 copy 過去並推兩個 repo**）
| 功能 | Dev（本 repo） | 部署（globe-invest） | route |
|---|---|---|---|
| Brownian | `projects/brownian-motion-simulator/index.html`（本地 :8132）| `globe-invest/app/brownian/index.html` | `/brownian` |
| Options Guide | `projects/options_guide.html` | `globe-invest/app/options/index.html` | `/options` |
| Sankey 工具 | `chart-tools/sankey-diagram.html`（2026-12-03 起搬進 chart-tools 巢狀 repo，本地 `chart-tools` :8158；舊的 `projects/sankey-diagram-demo` 已刪）| `globe-invest/app/sankey/index.html`＋`_shared.js` | `/sankey`（**用 `scripts/sync-sankey.ps1` 同步**：本地 vendor 改回 CDN、拿掉工作台專用的返回連結與收集籃按鈕；寫入後到 globe-invest commit＋push）|
| Research 報告 | `research/<ticker>-…/*.html` | `globe-invest/app/research/*.html` | `/research/<FILE>.html` |
| Warning 舊 dev | `projects/market-warning-radar/`（本地 :8130）| `globe-invest/app/warning/` | `/warning` |
| 猛健樂完全解析（藥物專題雜誌）| `projects/mounjaro-magazine/index.html`（本地 `mounjaro-magazine` :8173）| `globe-invest/app/mounjaro/index.html` | `/mounjaro`（route 於 `globe-invest/server.js` 手動註冊，非資料夾自動對應）|
| Agentic AI 完全解析（技術專題雜誌）| `projects/agentic-ai-magazine/index.html`（本地 `agentic-ai-magazine` :8174）| `globe-invest/app/agentic-ai/index.html` | `/agentic-ai`（route 於 `globe-invest/server.js` 手動註冊，非資料夾自動對應）|

> ⚠️ `warning` 與 `research` 兩側已**實質分歧**（非落後幾個 commit），`sankey`/`options`/
> `brownian` 製表當下一致但同樣不在 sync script。同步前務必先 diff，勿盲 copy 覆蓋。

### 7. 獨立部署（各自 repo，本 repo 只是巢狀）
| 功能 | repo | folder | 部署檔 | URL | 本地 |
|---|---|---|---|---|---|
| article-db | 本 repo dev + `article-db-api.git`（remote `article-db`）| `article_db/` | `index.html`(前端) + `app.py`(FastAPI) | `articlebase.up.railway.app` | `article-db` :8127 |
| structural-holes | `structural-holes.git` | `structural_holes/` | `app.py`(uvicorn) + `graph.py` | `structural-holes-production.up.railway.app` | `structural-holes` :8129 |
| sector-rotation-system | `sector-rotation-system.git`（GitHub `Playboy769/sector-rotation-system`，私有）| `sector-rotation-system/` | `Dockerfile`（Caddy 供 `output/` 靜態圖表＋`scheduler.py` 背景排程重繪）| `sector-rotation-system-production.up.railway.app` | 無 dev server，本機直接雙擊開 `dashboard.html`（RRG 2D/3D、台股 3D、資金流向、季節性熱力圖、族群輪動、機構持倉 13F 等分頁）|
| twchips-report | `twchips-report.git`（GitHub `Playboy769/twchips-report`，私有）| `twchips-report/` | `app.py`(FastAPI，`Procfile`: `uvicorn app:app`) + `backfill.py`/`build.py` | `twchips-report-production.up.railway.app` | 無固定 dev server，本機 `uvicorn app:app --reload` |
| my-slide | `my-slide.git` | `my-slide/` | — | Netlify | — |

> **sector-rotation-system 補充**：Railway 綁 GitHub 自動部署（跟 article-db/structural-holes
> 同模式，**不是** gaoye-mock-exam/macro-tracker 那種手動 `railway up`）。已上架 OutsideFramework
> Works（Finance & Markets 分類，見 `d87fa67` commit「上架 TW Chips Report 與 Sector Rotation
> Dashboard」），純外部連結卡片，不比照 earnings 報告走鏡像流程。**部署容器有自己獨立的
> `scheduler.py` 背景排程**（Railway 上每天 18:00 Asia/Taipei 自動重繪全部圖表），跟本機
> README 提到的 Windows 工作排程器 `SectorRotationDailyUpdate` 是兩條互不相通的更新管道——
> 本機排程只更新本機 `dashboard.html` 讀的 `output/`，不會推上 Railway，反之亦然。改這個
> 專案的程式碼要進 `sector-rotation-system/` 自己的 repo 走它自己的 git 流程（GitHub push
> 觸發 Railway 重新部署），跟本 repo 的 commit 無關，不需要（也不能）用本 repo 的 sync
> script 同步。

> **twchips-report 補充**：三大法人籌碼透視站（現貨/期貨背離、自營商拆分、三方分歧、選擇權、
> 融資融券查詢）。資料抓取靠**第三方套件** [`twchips`](https://github.com/catcat222222/twchips)
> （`requirements.txt` 直接 `pip install git+https://github.com/catcat222222/twchips`，`app.py`
> 裡 `from twchips import twse`）——這不是本 repo 或使用者自己的專案，`git remote` 指向
> `catcat222222`，本機 `twchips/` 資料夾只是那個上游套件的唯讀參考副本（純讀原始碼/除錯用，
> 沒有自己的 Railway 部署，**不要**把它跟 `twchips-report` 這個部署混為一談——2026-08-31
> 曾一度誤會兩者是同一個已上架的東西，查 `railway list`／`railway status` 確認 Railway 上
> 只有 `twchips-report` 這一個 service，沒有獨立的 `twchips` 部署）。Railway 綁 GitHub 自動
> 部署（跟 article-db/structural-holes/sector-rotation-system 同模式）。已上架 OutsideFramework
> Works（Finance & Markets 分類，見 `d87fa67` commit「上架 TW Chips Report 與 Sector Rotation
> Dashboard」）。
>
> **暗色模式（2026-10-21 新增）**：`index.html`／`lookup.html` 右上角固定一顆切換按鈕，手動
> 切換、**不跟隨系統 prefers-color-scheme**（沒切換時一律亮色），選擇存 `localStorage`
> `twchips_theme`、靠 `<html data-theme="dark">` 驅動既有的 CSS variable 色票（圖表 SVG
> 本來就吃 `var(--s-dealer)` 等變數，切換不需要重畫）。⚠️ **`index.html` 會被
> `build.py` 每日自動部分改寫**（只用 regex 置換 `const A = {...}`／`const L = {...}`／
> `const MAINT = [...]` 三個資料區塊與幾個 `<span id="live-range">` 等日期欄，其餘原樣寫回，
> 不是整檔重新產生）——改 `<head>`／CSS／按鈕這類非資料區塊是安全的，但**改完一律跑
> `git pull --rebase origin master` 再 push**，因為 daily data update workflow 幾乎
> 每天都會先推一個新 commit，直接 push 必定被拒。
>
> ✅ **根因已查明（2026-12-23），下一段的推測作廢**：部署有觸發，但全部停在 `NEEDS_APPROVAL`
> （`approvalReason = EXTERNAL_CONTRIBUTOR`）——每日 commit 的作者是 `github-actions[bot]`，Railway 視為外部貢獻者，
> 要人工核准。查法：在 `twchips-report/` 跑 `railway deployment list` 與 `railway status --json`。當天已用
> `railway redeploy --from-source -y` 恢復到 12/22 的資料；**每天自動更新的長期修法尚未定案**，在那之前會再停住。
> 另外這個 GitHub repo 實際是**公開**的（2026-12-23 查 `gh api`），上表寫「私有」有誤。
>
> ⚠️ **Railway 的 GitHub 自動部署曾卡住（2026-10-21 發現）**：推上面這次暗色模式 commit 後
> Railway 完全沒有觸發新部署；回頭查 GitHub Deployments API（`gh api repos/Playboy769/
> twchips-report/deployments`）才發現**在那之前一天（2026-10-20 daily data update commit）
> 自動部署就已經沒有觸發**，不是這次改動造成的——往回比對每筆 commit 與對應的部署記錄，
> 一路到 2026-10-19 都是 push 後幾秒內自動建立部署，10-20 跟 10-21 這兩筆完全沒有。根因
> 尚未查明（有可能是 Railway 那端的 GitHub App 連線出問題、額度、或其他帳務原因），
> GitHub 側的 commit status／check-runs API 對這個 repo 也回空（Railway 用的是 GitHub App
> 整合，不是傳統 webhook，`repos/.../hooks` 查不到東西是正常的、不代表線路本身的問題）。
> **暫時解法**：手動跑 `railway redeploy --from-source -y`（先 `railway link -p
> twchips-report` 把 CLI 連到對的 project／service，預設可能連到別的 service）強制從
> GitHub 最新 commit 重新拉取建置，成功後新部署會正常顯示在 `railway deployment list`。
> **之後每天的排程 commit 可能也不會自動部署**，要嘛每次手動跑一次上面那行指令、要嘛
> 之後找時間到 Railway 後台檢查這個 service 的 GitHub 整合連線狀態／重新連結。

> **article-db 改法**：編 `article_db/index.html` → 本 repo commit → 跑
> `scripts/sync-article-db.ps1` 推到 `article-db` remote，否則線上不更新（見下方專節）。

### 8. 非部署工具／資料（本 repo，標準）
| 功能 | folder | 本地 port |
|---|---|---|
| 股票分析器 | `projects/stock-analyzer/` | — |
| 科技估值篩選 | `projects/tech-value-screener/` | — |
| 食物熱量查詢 | `projects/food-calorie-lookup/` | `food-calorie-lookup` :8131 |
| **雙北開放資料日報**（每天從 data.gov.tw 抽五份不同主題、分析、畫圖、寫解讀，2026-12-24 新增）| `projects/taipei-open-data-daily/`：`run.py`＋`tod/`；成品 `site/index.html`（可直接雙擊）。規則見 `README.md`，解讀格式見 `DAILY.md`。**兩段排程**：Windows 工作排程 `TaipeiOpenDataDaily` 07:30 抓取計算、Claude 桌面版排程任務 `taipei-open-data-daily` 08:00 寫解讀（`publish` 會核對每個數字）。`data/`、`site/` 不進 git | `taipei-open-data-daily` :8203 |
| **報告用圖表產生器**（折線／長條／甘特／圓餅／瀑布／散點／熱力圖／分層關係／堆疊面積／雷達／箱型／Sankey）| `chart-tools/`（**2026-12-03 起是自己的巢狀 repo** `Playboy769/chart-tools`，私有；主 repo 以 `.gitignore` 排除，改動在它自己的 repo commit／push）。`index.html` 是**工作台**：左側分類＋搜尋選單、右側 iframe 開工具、`#工具名` 記住目前工具，左下有「配色記憶」（檢視／刪除 `chart-tools:colors`）與「收集籃」（各工具輸出區按「加入收集籃」存進 `chart-tools:basket`，可逐張複製或下載合併 HTML）| `chart-tools` :8158 |
| 象限圖產生器（2×2 散點）| `projects/quadrant-chart-demo/`（單一 `index.html`）| `quadrant-chart-demo` :8160 |
| Earnings 分析（範本源 JNJ，見下方框架章節）| `research/<ticker>-analysis-*/`；各 ticker 一資料夾 | panw :8133 / sumco :8134 / dell :8135 / tsmc :8138 / ms :8139 / lrcx :8140 |
| SEC 抓取工具（VBA）| `SEC-Filing-Fetcher/`（`.bas`+`.xlsm`）| — |
| 產業結構圖 | `industry frame/`（PNG+SVG）| — |
| 圖庫素材（未被引用）| `ofwphoto/`（.jpg）| — |
| 交易/VBA 專案 | `RR4/`、`RR5/`、`EMA Bias Model/` | — |
| FinceptTerminal（空巢狀 repo，疑廢棄）| `FinceptTerminal/` | — |
| 舊版留存 | `archive/` | — |

#### SEC-Filing-Fetcher 慣例（2026-08-11 起）

- **Dashboard 只放快照表與圖表物件；任何圖表的來源資料一律寫到 `RawData` 工作表。** 每個
  系列佔相鄰兩欄（第 1 項 A:B、第 2 項 C:D…），第 1 列項目名、第 2 列欄名、第 3 列起資料，
  順序是股價 → EPS → 各指標的年度緊接季度。圖表用 `SeriesCollection.NewSeries` 指向那些
  範圍，**不要**把數字硬寫進 series（那樣資料不存在於任何格子、無法覆核），也不要把資料表
  搬回 Dashboard——那張 1250 列的日股價表曾把趨勢圖擠到幾千像素之下。
- **數值軸一律用 `modTheme.FitValueAxis` 依當次資料算範圍**，不要退回 Excel 自動縮放：
  自動縮放幾乎一律把軸錨在 0，實測 AXTI 那次 47 張圖有 29 張的資料用不到軸高 60%（股東權益
  179M–275M 畫在 0–300M 軸上就是一條平線）。它會在 4/5/6 格裡挑最貼合的取整刻度；雙軸的圖
  （股價 vs EPS）兩軸取相同格數，格線才會重合。全為零的序列（無股利、無長期負債）刻意不套用。
- **`build.ps1` 只注入不編譯**，印出 SUCCESS 不代表 VBA 跑得起來。驗證要用 Excel COM 開檔
  （`$excel.AutomationSecurity = 1`）設 `Input!A1` 觸發 `Worksheet_Change` 實跑一次（約 90 秒），
  再讀格子與 `SeriesCollection.Formula`／軸刻度。`Chart.Export` 在自動化模式下只會寫出 0 位元組
  PNG，別花時間截圖。

#### 估值欄位與台股股利（2026-09-05 起）

Filings / TW_Filings 兩張表的欄位 1–48 之後，接著 **49–59 的估值區塊**（`modValuation.bas`
定義欄位常數與表頭，美股台股共用一組標籤，避免兩邊漂移）：預收款流動/非流動/合計、
盈餘保留率、內生成長率、投入資本、NOPAT、ROIC、WACC、ROIC−WACC 價差、預收款來源。
刻意**接在第 48 欄（Items）之後而不是插進去**——48 這個欄號在 modSEC/modMOPS 兩邊都有
寫死的呼叫點，插入會把它們整排推掉。新欄位一併進了 `modCharts` 的 `metricCols`，所以
會照現行慣例自動寫進 RawData 並套 `FitValueAxis`。

- **口徑**（有多種合理定義，所以寫在 `modValuation.bas` 檔頭）：投入資本＝總資產−流動負債；
  NOPAT＝營業利益×(1−有效稅率)；內生成長率＝ROE(期末權益)×保留率。**季報列會把流量型
  比率年化（×4）**，否則拿單季 ROIC 去比年化 WACC，幾乎每家公司都會看起來在毀滅價值。
- **WACC 是估的，不是抓的**——沒有任何 filing 揭露資金成本。Beta 由月報酬對基準指數回歸，
  Rf／ERP／稅率備援放在 **`Input!B12:B20`**（美股台股各一組＋Beta 回歸月數），刻意放在
  工作表而非寫死成常數，這樣每個 WACC 背後的假設都看得到也改得動。
- **預收款欄位的覆蓋率陷阱**：窄口徑的 `CustomerAdvances*`／`CustomerDeposits*` 幾乎沒人
  用——實測 CY2024Q4 全市場只有約 **43 家**標記，`ContractWithCustomerLiability*` 則有
  **2,033 家**（SEC frames API）；台股 IFRS 更是**完全沒有**「預收貨款」這個資產負債表科目
  （實查 3017 FY2025Q1，只有合約負債、存入保證金、以及**預收股款**——最後這個是增資，
  不是客戶預付，別誤用）。所以是**窄口徑優先、缺了才退合約負債**，且第 59 欄逐列標示
  實際用的是哪一個，兩者語意不同不可混比。
- **台股股利走另一支查詢**（`modTWDividend.bas`，MOPS `ajax_t05st09_2`，POST）。三個會
  回「看起來正常但沒資料」的空殼頁、不會報錯的坑：① `firstin` 必須是字串 **`ture`**
  （MOPS 自己拼錯的 typo，送 `true`/`1` 都不行）② 必須帶 `encodeURIComponent=1`
  ③ 回應是**大寫 `<TR>/<TD>`**、每格補的是實體 `&nbsp;` 而非字元，且「股利年度」與
  「年度／上半年／下半年」**合併在同一格**，欄位索引會整排位移。`TYPEK=all` 一次涵蓋
  上市與上櫃（3017／6488 實測），不需要分市場探測；半年配的公司同一年度要加總。
  抓不到時退 TWSE `TWT49U` 除權息表，但那支沒有股利年度、要靠「除息年 N → 股利年度 N−1」
  推算，所以來源要標註。
- ⚠️ **不要用 Yahoo 的 `events=div` 當台股股利來源**：實測 3017 的 2026 除息事件回
  `17.898518`，官方是 `20.881604`——它會**漏掉資本公積發放的現金**那一段。

> 這裡的驗證數字都是實跑 Excel COM 得到的，不是推論；`build.ps1` 只注入不編譯的老問題
> 依舊——這次就是靠實跑才抓到「`Public Const` 放在程序之間」的編譯錯誤（VBA 要求模組層級
> 宣告必須在所有程序之前），而 build 照樣印 SUCCESS。

#### RR4 投組儀表板慣例（2026-09-12 起，nav bar v1 ＋ 頁面版面 v4.2）

`RR4/*.bas` 是匯出的原始碼真相；活頁簿本體在 `Desktop\Portfolio\Compound RR4 Portfolio 2026 H2.xlsm`
（不在 repo）。改完 `.bas` 要用 COM `CodeModule` 注入回活頁簿才生效，注入前先跑
`python RR4/lint-vba.py RR4/*.bas`（抓「模組層級宣告放在程序之後」這類 build 不會報、
隱藏 Excel 會卡死的編譯錯誤）。

- **ActiveX 按鈕已全部移除，改成打字導覽列（`modNav.bas`）**：每個*報表頁* rows 1–3 是
  bar，在灰色格（B1，**RR4 頁是 C1**）打代碼＋Enter，`ThisWorkbook.Workbook_SheetChange`
  轉給 `RunNavCommand`。頁面碼 P/R/T/H/V/VT/C/CC/RG/CR（**A Analysis 頁已於 v4.6 刪除、D DrawdownChart 與 `DrawDownShadow.bas` 於同日刪除**，
  幣別占比併進 Summary，`RR4_RLPNL` 實現損益折線圖放在甜甜圈下方、資料直接指向 HistoryLog A/D 欄），動作碼 UP/ADD/DEL/V!/C!/RG!/DBG/
  CLEARALL；跳頁不重算，只有 `!` 碼會重算。
  - ⚠️ **代碼全面改名（2026-09-13 深夜，已注入活頁簿並實測 13 個跳頁）——本節其他段落提到的舊碼一律換算**：
    頁面碼 **E** Earnings／**H** HistoryLog／**HC** HoldingsCorr（原 C）／**L** Library（原 TH，分頁名「Thesis Library」與頁標題
    也改成 Library／LIBRARY，`modThesis.THESIS_SHEET`；`EnsureViewSheet` 遇到舊分頁名會自動改名，`MigrateV1ToArchive` 仍認舊名
    `THESIS_SHEET_OLD` 找 v1 表）／**P** RR4／**R** Company research（原 CR）／**RGE**・**RGI**・**RGT** 三個 RRG 頁（原 RG/RI/TG）／
    **RL** Realized（原 R，讓位給 RESEARCH）／**SC** Correlation（原 CC）／**T** Transactions／**V**・**VT**／**VA** Valuation（2026-09-15 新增，動作碼 VA!）。動作碼跟著改
    HC!/L!/RGE!/RGI!/RGT!（其餘 UP/ADD/DEL/V!/E!/IMAP/DBG/CLEARALL 不變）。bar 兩列標籤改 TRANSACTION／VOLITILITY（使用者原拼法）
    ／HOLDCORR／SECTORCORR／RRG ETF／RRG IND／RRG TW／LIBRARY／RESEARCH，**兩列都依代碼字母排序**。舊碼直接廢除、沒有別名
    （打 TH 會回 `UNKNOWN CODE`）。各模組 `NavAdd(ws, "…")` 與 RRG 的 `navCode` 已全數換成新碼。
  - **每個報表頁都留空第 1 列與 A 欄（2026-09-13）**：`NavAdd` 在第一次掛 bar 時一起插入 1 個空白列＋
    1 個空白欄（A 寬 3），bar 因此在**第 2–4 列、B 欄起，指令格 C2**；幾何寫在隱藏名稱 `RR4NAV`（`"top|left"`，
    舊頁面的 `TRUE` ＝ 3 列 0 欄），`NavStrip` 照標記拆，所以舊版面的頁第一次重建會正確過渡。各頁繪製程序
    仍從 A1 畫（strip 之後），**建好後還會讀格子的程式一律加 `NavLeft(ws)` 欄位位移**（公開函式，對應
    列位移的 `NavOffset`）：RRG 三頁的排序／聚焦／雙擊（`RrgDoubleClick` 先把 `Target.Column - lc` 轉成
    表格欄）、`DataCol` 加 `NavLeft`、VT／CC 工作表事件碼的 `Range("B2").Offset(NavOffset, NavLeft)`、
    Thesis 面板的讀取。**RR4（P）頁走自己的路（v4.13，2026-09-13）**：`RR4_TOP` 3→4，bar 在第 2–4 列，
    所有絕對列常數 +1（`RR4_CHART_TOP` 27、WATCHLIST 26–39、持倉表 42/43/44、TickerInsight `TI_HHDR/H1/HLAST/BOTTOM`
    8/9/24/25），位址常數 `T1/T2→T2/T3`、`B4→B5`、`C5→C6`、`E5→E6`、`K4→K5`、`L20→L21`、`X1→X2`；
    `modNav.NavGeom` 對 P 回 `top = RR4_TOP - NAV_ROWS`。**`MigrateRR4TopRow`**（`RebuildPortfolioDashboard` 開頭、
    任何讀取之前）偵測 B1 還是「P」徽章就 `Rows(1).Insert` 一次——整張表連同手打值、圖、名稱、隱藏排序欄一起
    下移，read-before-clear 才對得上格子；實測總值／FX／WATCHLIST 5 筆／8 持倉／panel 代號都保住。
    重開活頁簿後 `ws.Names.Item("RR4NAV")` 可能取不到，改用 `wb.Names` 篩 `'<sheet>'!RR4NAV`。
  - **只剩 Company research（CR）沒有 bar**（`Sanner.bas` 從第 1 列自畫輸入條）。Realized／Transactions／HistoryLog
    三張資料頁 2026-09-13 起都掛了（使用者決定，分三階段完成），各自的幾何函式見下面三條；**任何新程式讀這三頁一律走
    那組函式，不要再寫死 row 2／欄字母**。
  - **HistoryLog（H）頁 2026-09-13 起有 bar**：版面同 Realized（表頭第 5 列 B 欄起，A:M → B:N）。讀寫走
    `Attach.HistHdrRow(ws)`／`HistCol(ws, n)`／`HistLastRow(ws)`；`HistPriceCols`／`HistRetCols` 改成頁面欄號
    （6/8/10/12、7/9/11/13），**`WriteHistoryRowFormulas` 的公式改用 `Cells(r, HistCol(…)).Address` 組**（原本是
    「欄字母＋列號」字串，插欄後會指錯）。已改的地方：`LogHistory`、`RebuildRealizedHistory`、`EnsureHistoryHeaders`
    （順便改 RR4 深橘、每次 UP 重畫 bar）、`BackfillHistory`、`RepairHistoryLog`、`DrawRealizedChart`（`RR4_RLPNL` 現在指
    `HistoryLog!B6:B33 / E6:E33`）、`PrevDayCumPnL`、`ClearAllData`、`RunSystemDebug`。`MigrateHistoryLogNav`
    （`RebuildPortfolioDashboard` 開頭；Backfill／Repair 也會叫）一次性清掉使用者選擇不留的殘留——Q171:Q185 十五條
    `=(O-$O$2)/$O$2` #DIV/0! 公式、R171 一條備註、X1:X2「Avg. of Cost devotes／600000」、H:L 兩條「=0」條件格式——
    再 `NavAdd`、重寫全部列的公式。YTD 基準在 `HistoryRaw` 表（不是舊文件寫的 P1:R6），不受影響。
    **GitHub token 格 Z3 連同 `QueryCoverageReport` 整段（Attach.bas，孤兒功能、沒有任何入口）已刪除**（`d707575`）；
    台股券商報告解析走 `TW_Coverage_Parser.bas`，它有自己的 `Settings!B1` token，不相干。
  - **Transactions（T）頁 2026-09-13 起有 bar**：版面同 Realized（表頭第 5 列 B 欄起，A:N → B:O）。讀寫一律走
    `Attach.TrHdrRow(ws)`／`TrCol(ws, n)`／`TrLastRow(ws)`（n 是頁面欄 A=1…N=14），**不要再寫 `End(xlUp)` on "A"、
    `Range("B2:N…")`、`cells(r, "D")`**——已改的地方：`CalculateRealizedPnL`、`ClearAllData`、`RunSystemDebug`、
    儀表板今日交易清單、`BuildPositions`、`TickerInsight`（`COL_*` 常數改成頁面欄號、用 `TrCol` 轉）、兩個表單。
    **`frmTransaction`／`frmDeleteTransaction` 的程式碼以前不在 repo**，現在存成 `RR4/frmTransaction_Code.txt`／
    `frmDeleteTransaction_Code.txt`（照原樣、含中文字面量，跟 Sheet*_Code.txt 一樣用 CodeModule 注入，不走 VBE 匯入）；
    ADD 寫入列＝`TrLastRow + 1`、欄＝`NavLeft + n`，DEL 清單從 `TrHdrRow + 1` 讀、仍整列刪除。
    `MigrateTransactionsNav`（`RebuildPortfolioDashboard` 開頭、在任何讀取前）做一次性遷移：先關掉舊自動篩選並刪
    `_FilterDatabase`（否則插列會拖著半截篩選範圍），再 `NavAdd`；`DrawTransactionsHeader` 每次 UP 重畫表頭
    （RR4 深橘）並重新套 AutoFilter 到 `B5:O<last>`——注意 `Range.AutoFilter` 是切換式，套之前要先 `AutoFilterMode = False`
    否則會把它關掉。欄寬整欄插入自然保留，A 欄寬 3。實測遷移＋UP 後總值／8 持倉／Realized／HistoryLog 全部不變，
    模擬表單寫入落在第 64 列 B 欄起、整列刪除後復原。
  - **`frmTransaction`（ADD 表單）2026-10-16 重新設計**：14 個欄位從單一直欄改成四組
    （交易基本資訊／金額與費用／分類與策略／風險指標），每組前面一條淺灰底分組標題
    Label（`lblSec1`~`lblSec4`）。**移除了 `txtTarget`（Target Price）欄位**——
    下游 `BuildPositions` 早已不讀 `P_Target` 欄（見「持倉表 UPSIDE / DOWNSIDE」一節），
    這個欄位填了也沒人看；`btnSave_Click` 寫入時**刻意不寫 `tc+11` 這格、留白**，
    後面的 `tc+12`（Strategy）／`tc+13`（Beta）／`tc+14`（Broker）欄位偏移完全不動，
    避免跟 `TrCol` 既有的欄位對照錯位。順手刪掉一個孤兒重疊控制項 `TextBox8`
    （疊在 `txtTax` 同一位置、程式碼從未引用，編輯過程留下的殘骸）。
    新增 **`lblNetPreview`**（金額與費用那組最後一列，淺黃底、粗體、靠右對齊）：
    `AutoCalculateCosts` 算完 Fee/Tax 後順便即時算一次 Buy/Sell 的預估淨額顯示，
    不用等按 Save 才知道金額（Buy 顯示「這筆買進本身」的成交金額+手續費+稅，
    刻意不含 `btnSave_Click` 另外估算的「預估賣出費稅」，避免使用者誤解這筆要付多少）。
    `cmbAction_Change` 擴充成 **Dividend 模式鎖定無關欄位**
    （`txtShares`／`cmbSector`／`cmbStrategy`／`txtBeta`／`btnCalcBeta` 設
    `Enabled=False` 並套淺灰底色，切回 Buy/Sell 還原），避免股利模式誤填。
    **代號後綴補全泛化**：原本只有 Dividend 路徑的 `ResolveDividendTicker` 改名
    `ResolveTickerSuffix`、Buy/Sell 寫入時一起呼叫，打裸數字代號時三種 Action
    現在都會依 Transactions 既有紀錄自動補 `.TW`/`.TWO`。**存檔防呆**：Buy/Sell
    的 Shares／Price 現在要求是 >0 的數字，否則擋下存檔並提示（原本只查
    Ticker/Date，空白或打錯字會被 `val()` 靜默當 0 寫入一筆 0 股的交易）。
    **消除重複算式**：券商折扣率／ETF 判斷／台股美股費率計算原本在
    `AutoCalculateCosts` 與 `btnSave_Click`（Buy 估算的預估賣出費稅）各寫一份、
    容易飄移，抽成表單模組內的 Private 共用函式
    `BrokerFeeRate`／`CalcTwFee`／`CalcTwTax`／`CalcUsFee`，兩處都改呼叫它們，
    數字與規則完全不變、只是不重複寫兩份。
    ⚠️ **版面改動只存在於活頁簿本身**（repo 沒有 `.frm` 版面檔），用 Excel COM
    直接操作 `VBProject.VBComponents("frmTransaction").Designer` 完成（刪除/新增/
    重新定位控制項）；**透過 PowerShell COM 存取動態新增控制項的 `.Font` 子屬性
    會失敗**（`Object reference not set to an instance of an object`，Left/Top/
    Width/Height/Caption/BackColor/BorderStyle 都正常，只有 `Font.Bold`/`Font.Size`
    這類巢狀屬性不行），改用注入一個暫時性 VBA 模組（`Application.Run` 呼叫一個
    在 VBA 內部設定 Font 的 Sub）繞過，設完即刪除該模組。改版面時若 Designer
    控制項被刪除但 CodeModule 還是舊版（仍引用已刪除的控制項名），**`VBA.UserForms.Add`
    會在背景跳出「編譯錯誤：找不到方法或資料成員」的對話框並讓 COM 呼叫卡住**——
    這跟「COM 卡死時通知使用者並停手」那條規則的症狀一致，正確處理是請使用者到
    Excel 手動關掉那個對話框，不要強制結束 Excel；關掉後 COM 立刻恢復正常。
    先改程式碼再改版面、或改完版面立刻注入新程式碼，兩步中間不要留舊程式碼
    引用已刪除控制項的空窗期。驗證用 `Function zzTestLoadTransactionForm` 包
    `On Error GoTo` 呼叫 `VBA.UserForms.Add("frmTransaction")` 再 `Unload`，
    回傳 "OK" 或錯誤訊息字串，比直接用 PowerShell 捕捉 COM 例外更準確。
    **2026-10-16 版面再改：單欄改兩欄、表單縮到 520×440**（使用者回報框架超出視窗、
    同意不照原排列重新設計）。日期/代號、Action/Broker、Shares/Price、Fee/Tax 兩兩並排
    （左欄 Label L12 W84、輸入 L98 W150；右欄 Label L260 W84、輸入 L346 W150），Sector／
    Strategy／NetPreview 文字較長維持全寬（L98 W398）。⚠️ **`VBComponent.Designer` 在新
    PowerShell 行程第一次存取常回 `$null`**（症狀：`$d.Controls($name)` 全部報
    「You cannot call a method on a null-valued expression」），**先呼叫一次
    `$comp.DesignerWindow()`（不用管回傳值）強制把設計工具視窗初始化，之後
    `$comp.Designer` 才會正常回傳**；同一個 PowerShell 行程內只要呼叫過一次就夠，不必
    每個後續呼叫都重複。⚠️ **UserForm 本身的 Width/Height 不是 `Designer.Width/Height`
    （那兩個屬性在 Designer 物件上不存在，設定會丟 PropertyNotFound）**，要用
    `VBComponent.Properties("Width")`／`Properties("Height")` 這個 Extensibility
    Properties 集合讀寫（`$comp.Properties("Width").Value = 520`），這才是 VBE 物件模型
    真正公開 UserForm 尺寸的地方。
    **2026-10-16 中文標籤改標楷體**：`lblSec1~5`／`Label15~19`／`chkMargin`／`cmbSector`
    （Sector 下拉選項含中文）改 `Font.Name = "DFKai-SB"`（系統實際註冊的字型名稱是英文別名
    `DFKai-SB`，不是中文「標楷體」四個字——用
    `(New-Object System.Drawing.Text.InstalledFontCollection).Families` 查過，Windows
    字型清單裡只看得到 `DFKai-SB`）。⚠️ **踩了一個新坑**：用
    `VBA.UserForms.Add("frmTransaction")` 建一個執行期 instance、對它的
    `Controls(name).Font.Name` 賦值，**改的只是那個用完即丟的 instance，完全不會寫回
    Designer**——下一次 `UserForms.Add` 再建新 instance 讀到的還是舊字型（這次第一輪賦值
    「看起來」成功（不報錯）但驗證時讀回「新細明體」，就是因為驗證用的是另一個全新
    instance）。正確做法是直接對 **Designer** 物件賦值：
    `ThisWorkbook.VBProject.VBComponents("frmTransaction").Designer.Controls(name).Font.Name
    = "DFKai-SB"`，這樣改的是設計階段的屬性、會真的存檔、下次開表單就看得到。跟前面
    Width/Height 的坑是同一類教訓：UserForm 的「設計時狀態」只能透過 `.Designer`（或
    `.Properties` 集合）動，執行期 instance 的改動是臨時的。另外**暫時性 VBA 模組的名稱
    不能跟模組裡的 Function/Sub 同名**（`zzFontCheckAll` 模組裡放
    `Function zzFontCheckAll()` 會讓 `Application.Run` 直接報「巨集可能無法使用」，不報
    編譯錯誤、很難一眼看出），模組名跟巨集名要分開取。
  - ⛔ **Transactions 買單按月合併——2026-09-15 加入、2026-09-18 撤除並還原逐筆明細（使用者決定）**。**每筆成交一律獨立
  一列，不要再加回任何形式的合併。** 它曾讓同一檔同月的 Buy 只留一列（股數加總、Price 改加權均價、Date 留該月第一筆），
  一次性回溯 `MergeMonthlyBuys` 直接 `Rows.Delete` 掉 25 列，逐筆進場紀錄因此永久消失，且下游連帶壞掉：DAILY LOG 因
  Date 不再是今天而漏掉當日併入的買單；`Net_Amount` 在跨越「預估賣出費稅」功能上線前後的合併列上混了兩種慣例；3374 那筆
  9/10 賣出被配到加權均價 454.99 而非實際進場的 468.03。`frmTransaction` 的合併呼叫、`Attach` 的 `BuyKeyTicker`／
  `FindMonthlyBuyRow`／`MergeBuyIntoRow`／`MergeMonthlyBuys`、以及為補救 DAILY LOG 加的隱藏欄 15-18 全數刪除（`8cf4ff6`）。
  **還原過程**：`Portfolio\backup-pre-valuation-20260915-1349.xlsm`（合併前 65 列）原序寫回，接上備份之後才有的交易。
  其中**備份時間點之後、合併執行之前**新增的 2 筆買入被合併吸收、在任何地方都沒有獨立紀錄，是從合併列的總額反推重建的——
  3374.TWO 50 股 @438（手續費 2）與 7610.TW 15 股 @1850（手續費 3），兩筆 `Net_Amount` 都吻合到個位數；**日期
  2026/9/15 是推定**（必在 9 月、必在備份 13:49 之後），Transaction_ID 用 `T-20260915-1355xx`。還原後 70 列；Realized
  71,145→70,297，差額 −848 全數是 3374 那筆 9/10 賣出改配到 9/7 @468.03 的原始買入（未實現同步 +848，總損益不變）。
  合併前後的明細都留有 CSV：`Portfolio\transactions-BACKUP-20260915.csv`（65 列原始）、`transactions-CURRENT-merged-*.csv`
  （43 列合併態），外加 `…BEFORE-UNMERGE-*.xlsm` 整本備份。FIFO（`CalculateRealizedPnL`）照工作表列序、不照日期跑：
  **補登過去日期的交易要插在正確的時序位置**，不能直接接在表尾（現有一例：9/14 補登的 9/9 3532 買入排在 9/14 列之後，
  是還原時照原樣保留的）。
  - **成本基礎＝取得成本，不是 `Net_Amount`（2026-09-18，使用者決定）**：三處走 FIFO 的地方
    一律用 **`(股數×價格 + 買入手續費 + 買入稅) ÷ 股數`**——`PortfolioDashboard_v3.BuildPositions`
    （RR4 頁 ENTRY PX／UNRL PNL／%CHG）、`Attach.CalculateRealizedPnL`（Realized 頁）、
    `TickerInsight.BuildFIFOHistory`（代號面板）。**賣出仍除 `Net_Amount`**，那裡它就是實收現金；
    沒有 Price 的手打列退回用 `Net_Amount`，免得整個 lot 成本歸零。
    ⚠️ **不要再拿 `Net_Amount` 當買入成本**：`frmTransaction` 的 `tNetAmount` 把「還沒發生的
    **預估賣出**手續費與證交稅」也加進去（`+ estSellFee + estSellTax`，表單的 MsgBox 自己有寫
    「買入成本已包含預估賣出費稅」），所以均價一律高於成交價——台股證交稅 0.3% 讓 3653 每股
    虛增 18.7 元、7610 虛增 4.4 元，UNRL PNL 同步被低估。另外，`Net_Amount` 的「含預估賣出費稅」
    慣例是後來才加的，較早的列沒有這段加成，所以不同時期的列 `net−gross` 口徑本來就不一致——改用
    取得成本後就不受它影響。實測（當時仍是合併態）3374 455.539→454.991、7610 1952.614→1948.443、
    3653 5875.7→5857.6、8046 1187.727→1184.061，各等於成交均價加上每股買入手續費；權重不受影響。
  - ⚠️ **`BuildPositions` 的 `posKey` 不可剝掉 `.TW/.TWO` 後綴**（2026-09-18 踩過）：看起來只是
    正規化，實際會炸掉整頁——`CalcPositions` 會把這個 key 拆回 ticker 交給 `GetCurrencyType`，
    而它**純靠 `.TW` 後綴**判斷台股／美股，後綴一剝所有台股都變「USD」、市值全部乘上 USD/TWD，
    NET EXPOSURE 與每個 WT% 一起歪掉（8046 實際 72,600 卻顯示權重 24.46%）。跟 TickerInsight v2.4
    是同一個坑。要處理混拼（同一檔有時記 `3374`、有時記 `3374.TWO`）得比照 `ResolveTicker` 保留
    一個帶後綴的 canonical 代號，不能直接用去後綴的當 key。實測目前帳本沒有混拼，不需要處理。
- **Realized（R）頁 2026-09-13 起有 bar**：頁碼 R 進 `NavPageCode`，版面同其他報表頁（第 1 列／A 欄空白、
    bar 第 2–4 列、表頭第 5 列 B 欄起）。所有讀寫一律走 `Attach.RealHdrRow(ws)`／`RealCol(ws, n)`／
    `RealLastRow(ws)`（n 是頁面欄：A=1…J=10、K=11 Caption、L=12 LOAN），**不要再寫 `"A2:J10000"`、
    `Columns("H")`、`cells(r, "I")`**——`CalculateRealizedPnL`、`ClearAllData`、儀表板的實現損益加總、
    `RebuildRealizedHistory`、`RealizedBefore` 都已改。**K 欄 Caption 是手打的、以「代號｜出場日」為鍵重掛**：
    `CalculateRealizedPnL` 清表前 `ReadRealizedCaptions` 讀成字典、重寫每列時依鍵寫回（同一天同一檔多列共用
    同一條——使用者指定），找不到對應交易的 Caption 停在表格下方寫成 `[TICKER yyyy-mm-dd] 文字`（A 欄空，
    `End(xlUp)` 不會把它算成資料），下次 UP 再照前綴讀回。表頭改 RR4 深橘、CAPTION／LOAN DISTRIBUTION 一起畫。
    `MigrateRealizedNav`（`CalculateRealizedPnL` 開頭呼叫，有 bar 就跳過）做一次性遷移：清掉 L168:L467 三百條
    `=IF(G>0,…)` 死公式、M211:M213 三條孤兒備註、`_FilterDatabase` 舊名稱，再 `NavAdd`——整列／整欄插入會把手打格
    連同資料一起位移，這就是為什麼不用搬格子。實測遷移＋UP 後 15 條 Caption 全部回到原交易列、HistoryLog D 欄
    66,612 不變。
  - **Realized 頁 ID 欄（2026-09-26，使用者「ticker 之前加一個 id 標示 123456789…」）**：TICKER 左邊多一欄 **ID**（頁面欄 0，實際 B 欄；公式 `=ROW()-表頭列`，只編號交易列、**DIVIDEND 列不編號**，淡灰字置中、寬 5），純粹是目前表上的序號、重排會變。做法是讓這頁的導覽幾何從 `1|1` 變 **`1|2`（`NavLeft = 2`）**——`modNav.NavWantLeft` 對 `RL` 回 2、`Attach.MigrateRealizedId` 一次性整欄插入 B（格式抄自 TICKER）、把 `RR4NAV` 標記改成 `1|2` 並重畫 bar（bar 現在從 C 起、指令格 **D2**），所以**所有走 `RealCol`／`NavLeft` 的讀寫（Caption、儀表板加總、`RealizedBefore`…）自動跟著右移一欄、沒有逐一改**；`CalculateRealizedPnL` 的表頭陣列多了 "ID"、清除範圍與 `ClearAllData` 改從 `RealCol(ws,0)` 起。頁面欄號因此是 **ID=0、TICKER=1…**（不變，舊文件的 A=1 說法指的是 TICKER）。⚠️ 工作簿是手動計算模式，ID 公式寫完用 `Range.Calculate` 刷新；你手動排序或刪列後要按 F9 才會重編。實測 UP 前後：31 列、PNL(TWD) 合計 82,720.79、Caption 25 條都不變。
  - V/VT/C/CC 各自的繪製程序從第 1 列開始畫，所以進場先 `NavStrip(ws)`、收尾
    （含提早 exit 的路徑）`NavAdd(ws, code)`；隱藏的工作表層級名稱 `RR4NAV` 標記
    「目前有那 3 列」，靠它避免重畫時疊出第二條 bar。VT/CC 的打字輸入格用
    `NavOffset` 定位（B2 → 有 bar 時是 B5）。
  - Strip/Add 前會把所有 shape 設成 `xlMove`：預設 `xlMoveAndSize` 會讓錨在第 1 列的圖
    每次縮一圈（當年 DrawdownChart 就是這樣壞的）。
  - **收尾訊息一律 `NavNotify(msg, isErr)`（只寫 Excel 底部狀態列；v4.4 起 bar 第 1 列
    不再放頁面標題與狀態文字），不再 MsgBox**；只有
    真正的錯誤與 CLEARALL 的 Yes/No 確認保留 MsgBox。
- **RR4 頁版面 v4.2（`PortfolioDashboard_v3.bas` 檔頭有完整表；⚠️ v4.13 起全部列號 +1、`RR4_TOP = 4`，見下方 2026-09-13 條目，本段列號是 v4.12 的）**：`RR4_TOP = 3`（bar）、
  `RR4_LEFT = 1`（A 欄留白）。總值 B4、USD/TWD 輸入 C5、ARRANGE 輸入 E5、設定格 T1/T2
  （`InceptionDate`/`StartingCapital` 兩個名稱由 `PointConfigNames` 重新指向；舊 S1/S2
  會被一次性搬過來）、**圖表帶 rows 26–39**（甜甜圈在 F、實現損益折線在 J:S，上下各留一列空白，v4.7.1；ticker
  panel 因此縮到 row 24）、持倉表 標題/表頭/資料 = **41/42/43** 列（v4.7 前是 27/28/29）、隱藏排序鍵 V 欄。
  Ticker panel（`TickerInsight.bas`）已併進同一張表的 J:S、rows 4–26，輸入格 K4（代號）
  / L20（目標價）、追蹤格 X1——獨立的「Ticker Insight」工作表已不存在。
  **其他模組讀 RR4 頁一律透過 `RR4_*` 常數／`RR4FxRate()`／`RR4PositionCount()`，禁止
  寫死位址**（Attach.bas 舊的 `C22`/`A1`/`B2` 全在搬版後讀錯格）。`ResetSheetStyle`
  會清整張表，所有手打值（FX、ARRANGE 碼、UPSIDE R 欄與 DOWNSIDE S 欄［2026-09-25 取代 SWING RISK／NOTE 手打；依表頭文字定位、以代號為鍵］、panel 的代號/目標價、T1/T2、WATCHLIST）
  要在清除**前**讀出、之後寫回。
- ⚠️ **已知既有 bug（未修）**：ticker panel 的 PRICE TARGET 格（L22）為空時，`RebuildPortfolioDashboard`（UP）會退回去讀 `L21`（舊版「pre-v2.6 一次性過渡」），但 v2.6 之後 L21 是 **LAST PRICE**，於是 UP 會把目標價填成現價、PROJECTED PNL 變 0。2026-09-27 市場儀表板整合的那次 UP 又踩到（L22 被填成 288.70），手動清空 L22 後呼叫 `TickerInsight.RefreshTickerProjection` 還原。修法是移除該 L21 fallback（未獲授權，尚未動）；在那之前，**L22 空白時每次 UP 都要記得清回去**。
- **Ticker panel 的市場判斷以 Transactions 為準（TickerInsight v2.4，2026-09-13）**：`IsTWTicker` 只看代號字串有沒有
  `.TW`，而 FIFO 配對走 `NormalizeTicker`（去後綴），所以在 K5 打裸碼 `3374` 會配到 `3374.TWO` 的交易、卻被當成美股，
  REALIZED PNL／VELOCITY／NET EXPOSURE 全部乘上 USD/TWD（816 → 25,808），RETURN % 與逐筆日期不受影響——看起來像
  「金額膨風、比率正確」就是這個。`RefreshTickerInsight`／`RefreshTickerProjection` 開頭先過 `ResolveTicker`：裸碼取
  Transactions 第一筆配到的原始代號（含 `.TW/.TWO`），完全沒交易的全數字碼預設 `.TW`；K5 與追蹤格 X2 因此會顯示解析後的
  代號。實測 3374／1303／2330.tw／BE／AMAT／8046.TW 六檔與 Realized 表一致（美股差幾十元是當日匯率 vs 今日 live 匯率）。
- **股價一律 Yahoo 優先，台股 OpenAPI 只當備援（2026-09-18 修）**：`TickerInsight.GetStockPriceSafe` 原本把
  `.TW/.TWO` 路由到 `TaiwanPriceFetcher.GetTWStockPrice`（TWSE `STOCK_DAY_ALL`／TPEx
  `tpex_mainboard_daily_close_quotes`），而 `CalcPositions` 一向直接走 `Attach.GetStockPrice`（Yahoo）——
  **同一檔股票因此在兩個頁面報不同價**：2026-09-18 當天 7610.TW 在 ticker panel 顯示 1,770（那是 9/17 收盤），
  RR4 頁顯示 1,945（當日）。那兩支 OpenAPI 要等**當日盤後結算**才發布收盤價，盤中查到的必然是前一交易日。
  現在所有市場都 Yahoo 優先、抓不到才退回 OpenAPI（它本來就是為了補 Yahoo 抓不到的代號而加的）。
  ⚠️ **`TaiwanPriceFetcher` 的 session 快取原本永不過期**：只有 ready 旗標沒有日期，而模組註解要求
  「跨日後呼叫 `ClearPriceCache`」的那個函式**全專案沒有任何呼叫點**——活頁簿只要開著不關，台股報價就
  永遠停在開檔那天的那份行情。已加 `EnsureCacheFresh`（記抓取日期、換日自動失效），兩支 `*Price` 函式
  進場都會呼叫。實測修正後 7610.TW 在 panel 與 RR4 頁同為 1,945.00、NET EXPOSURE 同為 136,150。
- **v4.15（2026-09-13）：RR4 頁 B5 的大字總市值拿掉了**（跟 SUMMARY 的 NET EXPOSURE 重複）。頁面第 1 列（第 5 列）留空、
  列高退回 18，其他列號常數不動；`RR4_TOTAL_CELL` 已刪，要總市值改呼叫 `RR4NetExposure()`（讀 SUMMARY 區
  `RR4_TOP+16 / RR4_LEFT+6`），DBG 的「Total market value」檢查已改走它。
- **v4.16（2026-09-13）：USD/TWD 與 ARRANGE <GO> 改成「標籤在上、輸入格在下」**（橘色粗體標籤在第 5 列 C5／E5，
  `StackedLabel`）。**輸入格位址沒動**（`RR4_FX_CELL` C6、`RR4_ARR_CELL` E6），所以 Attach／SheetRR4 等讀者都不用改；
  原本左側的 B6／D6 標籤拿掉。導覽列指令格與 ticker panel 的 `TICKER <GO>`（J5/K5）仍是橫排，使用者只要這兩格改。
- **v4.17／TickerInsight v2.5（2026-09-14）**：`TICKER <GO>` 也改上下排——標籤 J5、**輸入格 `TI_TICKER_CELL` 改為 J6**
  （原 K5），公司名在 K6；`ClearTickerData` 的清除範圍跟著改，`RebuildPortfolioDashboard` 讀不到 J6 時會退回讀舊的 K5 一次
  （一次性過渡）。**USD/TWD 輸入格 C6 不再塗灰底**（匯率已線上抓取，改黑底白字；離線時仍可手打）。
- **TickerInsight v2.6（2026-09-14）**：面板本體整體下移一列——四個區塊改佔 **rows 8–24**（`TI_BODY = 1` 加在所有
  `RR4_TOP + n` 的本體列上；`TI_HHDR` 9、`TI_H1` 10、`TI_HLAST` 24 不變所以交易紀錄少一列、`TI_BOTTOM` 25 放「+n older」），
  **目標價輸入格 `TI_TARGET_CELL` 改 L22**（原 L21，UP 讀不到 L22 時退回讀 L21 一次）。row 7 留空當標題與本體的間隔，
  `ClearTickerData` 仍從 row 7 清起。
- **USD/TWD 改為線上即時（v4.14，2026-09-13，使用者選「純自動」）**：`UP` 開頭 `FetchLiveFx()` 抓 Yahoo
  chart API `TWD=X` 的 `meta.regularMarketPrice`（＝1 USD 兌多少 TWD），成功就覆蓋 C6（`RR4_FX_CELL`）並在
  儲存格註解標「live from Yahoo TWD=X ＋時間」、狀態列印「USD/TWD 31.63 live」；抓不到才沿用 C6 手打值、再退
  31.6。所以 C6 的手打只在離線時有效，不是鎖定值。HistoryLog 的美股 PnL 因此每天隨匯率微動，屬預期。
- **ARRANGE 碼** UNU/UND PCU/PCD DAU/DAD WTU/WTD DEF：只重排已在表上的列、不重抓價；
  權重橫條（`RR4W_*` shapes）與甜甜圈圖（`RR4_DONUT`）每次 arrange 都重建。DEF 排序曾
  觸發「`Range.Sort` Key1=Key2 → 存檔後永遠打不開」，`ApplyArrange` 已只在鍵不同時才傳 Key2。
  ⚠️ **`keyCol` 一律寫成 `RR4_LEFT + n`，不可寫裸數字**（2026-09-18 修）：四組代碼原本都
  寫成頁面相對偏移（當 `RR4_LEFT` 是 0），比實際欄號少 1，於是每個代碼都照**左邊那一欄**
  排序——UNU 宣稱 UNRL PNL 卻排 % CHG、PCU 宣稱 % CHG 卻排 LAST、DAU 宣稱 DAYS 卻排
  ENTRY DT、WTU 宣稱 WT% 卻排 UNRL PNL。列確實有重排，所以症狀是「排了但不對」而不是
  「沒反應」，很難一眼看出。欄號基準要跟 `WriteOnePositionRow` 與表頭陣列同一套。
- **配色慣例（v4.3–v4.5，2026-09-12）**：RR4 頁與導覽列的強調色是 `RR4_ACCENT`（深橘
  RGB 200,100,0），其他報表頁（Analysis/Vol/Corr）仍是琥珀 255,192,0；輸入格一律 `RR4_INPUT_BG`（RGB 40,40,40）底＋
  `RR4_INPUT_FG` 白字；區塊分隔線一律 `RR4_LINE`（RGB 70,70,70）深灰、從 B 欄起（A 欄是
  寬度 11 的留白）；權重橫條**紅漲綠跌**（台股慣例）、白字；甜甜圈用 `DonutColor` 固定
  12 色調色盤＋「代號 %」標籤放在環**外**（v4.10 起圖型其實是 xlPie＋畫在中央的黑色圓形
  `RR4_DONUT_HOLE` 假裝成洞——真 doughnut 的標籤只能貼在環上，Excel 沒有 outside 位置）；
  導覽列未選取的代碼／標籤調暗、只有目前頁亮起，不用底線。
- **WATCHLIST 新版（2026-09-27，使用者決定）**：RR4 頁 **第 58 列起**（持倉表與兩行 disclaimer 之下）——標題 `RR4_WL_TITLE`＝58、表頭 `RR4_WL_HDR`＝59（TICKER／STRATEGY／ENTRY TGT／LAST，RR4 深橘）、資料 `RR4_WL_FIRST`＝60 起，**tblWatch 全部名稱、不限筆數、不套 STRATEGY 篩選**（`WatchTop(100000)`，順序同 Watch 頁）；表頭下一條 `RR4_LINE` 分隔線、列高 22、代號橘粗體、ENTRY TGT／LAST 靠右兩位小數，LAST 抓不到顯示 `-`。版面**不動欄寬、沒有合併儲存格**：TICKER＝B、STRATEGY＝C（本來就寬 40，容得下 `WAIT BIAS and VOLITILITY`）、ENTRY TGT＝D、LAST＝E。**純顯示、無任何事件**：`SheetRR4_Code.txt` 的 `Worksheet_BeforeDoubleClick` 只剩 TO-DO 完成刪除，`modWatch.WatchGoto` 不再被 RR4 頁呼叫；也沒有到價亮橘、沒有 DIST%。列數是動態的——結尾由 `WatchlistLastRow`（掃 B 欄到空白）決定，`RR4_WL_LAST` 常數已刪；`RefreshLivePricesLite`（15 秒即時價）與 `CollectOpenMarketTWTickers` 也改成從第 60 列往下掃到空白。UP 時 `RefreshWatchlistRow` 仍把現價寫回 tblWatch 的 LAST 快取。**B26:E35 現在是空的、刻意留給之後的市場儀表板**（⚠️ 已過時：同日稍後市場儀表板已上線佔 B26:E40、TO-DO 也搬到 G58，見下方「市場儀表板」與「TO-DO（2026-09-27 起在 G58）」）；舊位置常數保留為 `RR4_WLOLD_TITLE/FIRST/LAST`（26／28／35），只給 `modWatch.SeedFromRR4` 的一次性遷移用。TO-DO（B36:E39）、圖表帶（甜甜圈 F、RLPNL J:S、rows 27–40）、ticker panel、持倉表 R/S 事件都沒動。⚠️ 持倉表加到 11 檔以上時 disclaimer（`lastDataRow+3/+4`）會撞上第 58 列，屆時得挪版面。
  ⚠️ 順帶發現的既有 bug（未改）：`RebuildPortfolioDashboard` 讀 ticker panel 目標價時，L22 為空會退回讀 `L21`（「pre-v2.6 一次性過渡」），但 v2.6 之後 L21 是 **LAST PRICE**，所以目標價為空的 UP 會被填成現價（PROJECTED PNL 變 NT$0）。2026-09-27 那次 UP 踩到，已手動清回空白。
- **WATCHLIST（v4.9.1；⚠️ 已過時：2026-09-27 起 RR4 頁的 WATCHLIST 搬到第 58 列起的純顯示新版，B26:E35 清空留作市場儀表板，見下一條「WATCHLIST 新版」；資料在 tblWatch，見「Watch 頁」；以下是舊 entry-row 時代的描述，列號僅供考古）**：圖表帶左側 B25:E38——標題 25、表頭 26、**row 27 是輸入列**
  （B 代號／C 策略／D 目標價，代號＋目標價都填了就由 `SheetRR4.Worksheet_Change` →
  `WatchlistCommitEntry` 追加到清單、清空輸入列）、**rows 28–38 是已存清單**（11 筆，
  `ReadWatchlist` 清頁前讀出、`DrawWatchlist` 寫回，E 現價 `RefreshWatchlistRow` 用
  `GetStockPrice` 補，現價 ≤ 目標整列亮橘）。**雙擊已存列**（`Worksheet_BeforeDoubleClick`
  → `WatchlistDeleteRow`）刪除並上移補位。`ReadWatchlist` 只認標題前 9 字「WATCHLIST」。
  ARRANGE 不會動到它。⚠️ 上面列號是 v4.12 的；v4.13 起全部 +1，且 **2026-09-21 起清單
  縮成 7 格**——現行：標題 26、表頭 27、輸入列 28、已存清單 **29–35**（`RR4_WL_LAST = 35`），
  第 35 列底下一條 `RR4_LINE` 分隔線；標題列的灰色操作提示字已刪（使用者要求），只剩「WATCHLIST」。
  **2026-09-26：原輸入列（第 28 列）退役後一直空著，使用者要求放內容——現在清單是 rows 28–35（8 格，`RR4_WL_FIRST = 28`，`RR4_WL_ENTRY` 與 `WatchlistPaintEntryRow` 已刪），摘要取 Watch 頁排序的前 8 檔。**
- **市場儀表板（RR4 頁 B26:E40，2026-09-27）**：位置＝RR4 頁 B26 起（原 WATCHLIST 舊位置 B26:E35 ＋ 原 TO-DO B36:E39 讓出來的區塊），與甜甜圈（F）、RLPNL（J:S）同一條圖表帶。常數 `RR4_MK_TITLE/FIRST/LAST`＝26／27／40、`RR4_MK_N`＝7（Private）。**每個指標兩列**（最後一項下面沒有分隔線以外的東西）：上列 B 指標名／C 現值／D 日變動（原單位）／E 日變動 %；下列 B 為 F&G 的 CNN rating 文字（Fear／Extreme Greed…）或油價的 `as of yyyy-mm-dd`、其餘留空，C `1W …`／D `1M …`／E `P<百分位>`。**紅漲綠跌只看方向、不判好壞**（VIX 漲也是紅）。
  - **資料層 `RR4/modMarket.bas`**（純 ASCII、不依賴其他 RR4 模組、不寫任何工作表）：`MarketSnapshot()` 回 `m(1 To 7, 1 To 9)`（last／chgDay／chgDayPct／chg1W／chg1M／pctile／asOf／note／unit），`MarketLabel(i)` 回名稱。**百分比欄位是「百分比數字」（1.23＝1.23%），畫面不再乘 100**。抓不到的指標整列 `Empty`、畫面顯示 `-`；**刻意不做快取**（使用者決定）、每次 UP 抓一次（約 3 秒；整個 UP 實測 40 秒）。畫面層 `PortfolioDashboard_v3.DrawMarket` 用 `Application.Run "modMarket.MarketSnapshot"` 動態呼叫，所以 modMarket 缺席時 v3 仍能編譯、市場區塊只顯示 `-`。
  - **七個指標與口徑**：FEAR & GREED（CNN 0–100；今日＝`fear_and_greed.score`，歷史取 graphdata 依 UTC 日去重）／VIX（Yahoo `^VIX`）／SOX（Yahoo `^SOX` 指數點位）／SOX VOL 20D（SOX 還原收盤**20 日對數報酬樣本標準差（n−1）×√252×100**，整段 2 年歷史逐日算出一條序列）／SOX VOL 20D AVG（該序列**最近 20 日平均**；它自己的滾動 20 日平均序列決定百分位與 1W/1M）／BRENT FUT／WTI FUT（**Yahoo 連續近月期貨 `BZ=F`／`CL=F`，是期貨、不是現貨**；價格＝即時價 `meta.regularMarketPrice`、與最後一根日線同一交易日時把序列最後一點換成它，所以單日變動＝即時價對前一收盤；歷史＝`range=1y&interval=1d` 日收盤）。**百分位＝過去 252 個有效觀察值（含今天；歷史較短就用較少）中 ≤ 現值的比例**，畫面四捨五入成 `P39`。**1W＝往前第 5 個有效點、1M＝往前第 21 個**（有效點會略過 Yahoo null）；**F&G、SOX VOL 20D、SOX VOL 20D AVG 的 1W/1M 是「點差」（畫面 `pt`），VIX、SOX、BRENT FUT、WTI FUT 是 %**；日變動 E 欄對所有指標都是相對 %。**期貨展期（換月）當天價格會跳空（使用者接受、程式不處理）：1W／1M／百分位在展期日附近可能失真。**
  - **來源坑（2026-09-27 實測）**：CNN `production.dataviz.cnn.io` 要**完整瀏覽器 UA ＋ `Referer: https://edition.cnn.com/`**，否則回 418；Yahoo chart 任何 UA 都行，`^` 要編成 `%5E`、`=` 要編成 `%3D`（`BZ%3DF`）；油價下列寫 `as of`＝最後一根 bar 的交易所當地日期，週末／休市時＝上一個交易日。**為什麼油價不用 EIA 現貨（2026-09-27 決定）**：EIA 現貨經 FRED（`fredgraph.csv?id=DCOILBRENTEU／DCOILWTICO`）更新太慢——實測最新只到 2026-09-22、對 09-27 **落後 3 個交易日**（本節原先寫的「落後 1–2 個交易日」低估了），且現貨與期貨有價差（同日 Brent EIA 現貨 114.89 vs `BZ=F` 日線收 104.32），所以這兩列**是期貨、不是現貨**，FRED／EIA 程式碼（curl 樣式 UA、`cosd=`）已移除，且不保留備援：Yahoo 抓不到就整列 `-`。⚠️ **Yahoo `BZ=F` 的日線與盤中序列不一致（2026-09-27 實測）**：2026-09-25 日線收 104.32、但同日盤中最後一小時與 `regularMarketPrice` 是 97.44（Yahoo 自己的 `previousClose` 100.22，日線前一根是 106.60），約差 7%（疑似日線與即時報價用不同合約月份）；`CL=F` 兩者一致（92.41）。因為價格取即時價、前一收盤取日線，Brent 那列的日變動（−9.16／−8.59%）與 1W 會被這個落差污染，數字不可當真——要避開可把 `LoadOil` 的 `FetchYahoo(..., useLive)` 改成 False（純用日線，Brent 會顯示 104.32、−2.13%）。逾時短（連線 5s／接收 10s）、每個請求最多重試一次（網路錯誤／429／5xx），各指標互相隔離。
  - **實機驗證（2026-09-27）**：7 指標全數抓到；F&G 37.0（Fear、P39）、VIX 14.87、SOX 12,668.93、SOX VOL 20D 39.6、AVG 37.2、BRENT FUT 97.44（P76、as of 2026-09-25）、WTI FUT 92.41（P76）；油價改期貨後（同日）以 Python 另抓 Yahoo 自算逐格核對，兩列 last／日變動／日變動%／1W／1M／百分位完全一致（Brent −9.16／−8.59%／1W −6.2%／1M +10.9%、WTI −2.20／−2.33%／1W −7.9%／1M +12.4%，含上述 Brent 落差）；畫面讀回與 `MarketSnapshot` 直接回傳的陣列逐格核對（日變動 %、1W/1M、百分位單位皆對，無 100 倍偏差）。
- **市場儀表板第 8 指標 S5FI（2026-10-04）**：`S5FI >50DMA`＝S&P 500 成分股站上 50 日均線的百分比（0–100），TradingView `INDEX:S5FI`。**單列**（第 34 列），所以四條手打類別列由 34–37 下移到 **35–38**（`RR4_MK_CAT_FIRST` 35、`RR4_MK_LAST` 38、`RR4_MK_N` 8；`ReadMarketNotes` 改成在整個區塊搜標題，舊版面的備註第一次 UP 會自動搬過去）。資料走 **`RR4/tv_fetch.py`**（匿名 TradingView websocket，協定自己實作、只依賴 `pip install websocket-client`；`modMarket.LoadS5fi` 用 `WScript.Shell.Run` 隱藏同步執行，輸出 `%TEMP%\rr4-market\s5fi.txt` 的 `yyyy-mm-dd<TAB>close` 300 根日 K，再走同一個 `FillStats`，所以 1W／1M／百分位也算好了、只是畫面不顯示）。**非官方介面，TradingView 改版就會壞**：失敗時該列整列 `-`、不影響其他指標。公開 scanner REST（`scanner.tradingview.com`）、Yahoo、StockCharts 都查不到這個指標。實測最新值 24.65／+1.79／+7.83%，與 TradingView 圖表完全一致。
  ⚠️ **用 Python 產生 .bas 內容時別直接寫 `"\t…"`／`"\r…"` 跳脫**：這次 `"\rr4-market"` 與 `RR4\tv_fetch.py` 變成 CR 與 TAB，VBA 編譯失敗，隱藏 Excel 卡在看不見的對話框（UP 與 `Application.Run` 都無限等待、不報錯）。注入後先看 `grep -nP '[\x00-\x08\x0b-\x1f]'`，或先 `Application.Run` 一個小函式驗證。另外 `PortfolioDashboard_v3.bas` 本來就含中文，注入腳本要用 **UTF-8** 讀檔（ASCII 會把中文字面量變成 `?`）。備份 `Portfolio\backup-pre-s5fi-20261004.xlsm`。
- **TO-DO（2026-09-27 起在 G58；⚠️ 下面「2026-09-21」那段寫 B36:E39 的位置與列號已過時，只留邏輯描述供參）**：搬到 **RR4 頁 G58 起、與 WATCHLIST 同一條水平帶**——常數 `RR4_TD_TITLE/ENTRY/FIRST/LAST`＝**58／59／60／61**，欄 `RR4_TD_C_TICK`＝7（G 代號）、`RR4_TD_C_TASK`＝8～`RR4_TD_C_TASK2`＝11（**H:K 合併成一格任務**）、`RR4_TD_C_DUE`＝12（L 到期日）、`RR4_TD_C_DTE`＝13（M DTE）。標題 58＝`TO-DO`／`TASK`／`DUE`／`DTE`，輸入列 59，清單 **60–69（2026-09-28 擴成 10 筆，`RR4_TD_LAST = 69`）**。**滿 10 筆再新增＝自動擠掉「既有」清單裡到期日最早的一筆（沒到期日的排最後、最晚被擠；全部沒日期就擠第一筆），新輸入的一定保留**，狀態列會寫 `pushed out: <被擠掉的任務>`（`TodoCommitEntry`）。⚠️ 容量原本寫死在 `ReadTodoAt` 的 `tmp(1 To 8…)`／`n < 8`，只改 `RR4_TD_LAST` 會讓第 9、10 筆在下次 UP 被悄悄丟掉——現在改用 `RR4_TD_LAST - RR4_TD_FIRST + 1`；日後再調上限只需改那一個常數。實測 10 筆全顯示、第 11／12 筆（有日期／無日期）擠掉順序正確、`TodoDeleteRow` 補位正確。**合併儲存格的事件處理**：任務格 H:K 合併，`Worksheet_Change`／`BeforeDoubleClick` 的 `Target` 會是整個 H:K（`CountLarge`＝4），所以兩個事件開頭都是「`CountLarge > 1` 時只放行 `Target.MergeCells`（Change 另要求與輸入列 H:K 相交）」，其餘多格變動直接 Exit Sub；雙擊清單區 G60:M61 仍是完成並刪除（`TodoDeleteRow`）。**`ReadTodo` 先讀 G58，讀不到（標題不是 TO-DO）再退回舊位置 B36:E39 一次**（一次性遷移，2026-09-27 實測 BE〔Book Profit, 2026/9/28〕與 CASH〔ReAllocate, 2026/10/9〕兩筆完整搬入，DTE 依今天重算為 1／12；舊 B36:E39 現在是市場區塊的一部分）。
- **TO-DO（2026-09-21，舊位置 B36:E39 ⚠️已過時）**：WATCHLIST 正下方 B36:E39，常數 `RR4_TD_TITLE/ENTRY/FIRST/LAST`
  ＝36/37/38/39。第 36 列＝標題「TO-DO」＋欄名 TASK／DUE／DTE（**不另佔表頭列**、無灰色提示字）；
  **第 37 列輸入列**（B 代號／C 任務／D 到期日，D 格式 `yyyy/m/d`）；**第 38–39 列已存清單（只 2 筆）**，
  依到期日排序（沒日期排最後），E 欄 **DTE**＝到期日−今天，每次 UP 重算，**只有過期（負數）亮橘**。
  存入時機（`TodoCommitEntry(ws, changedCol)`，由 `SheetRR4.Worksheet_Change` 帶入 `Target.Column`）：
  C 有任務文字且在 **D 按 Enter**（D 打「-」或任何非日期＝無到期日），或在 C 按 Enter 而 D 已是日期；
  只改 B 不存。滿 2 筆時狀態列 `TO-DO full`、輸入列保留。**雙擊已存列＝完成並刪除**
  （`TodoDeleteRow`）。清頁前 `ReadTodo` 讀出（只認標題格＝「TO-DO」）、`DrawTodo` 寫回。
  兩個輸入列（28、37）的灰格之間用黑色 `xlMedium` 右框線隔開（`SeparateInputCells`，使用者要求）。
  事件碼改動在 `RR4/SheetRR4_Code.txt`。
- **持倉表 UPSIDE / DOWNSIDE（2026-09-25，使用者）**：表頭列 43 的 **R＝UPSIDE、S＝DOWNSIDE**（取代原 NOTE，舊備註內容
  使用者決定不備份、直接丟棄）；`P.TARGET`（P）與 `SWING RISK`（Q）**改成公式、不再手打**：
  `P.TARGET = ENTRY PX × (1 + UPSIDE%)`、`SWING RISK = ENTRY PX × (1 − |DOWNSIDE|%)`（都是每股價位，UPSIDE／DOWNSIDE 空白就留空）。
  **Transactions 頁的 P_Target 欄不再被讀取**（`BuildPositions` 已移除；該欄仍在頁面上，只是沒人用）。
  R／S 是手打的**純數字、格式顯示成 `n%`**（打 25＝+25.0%，**不是 0.25**；DOWNSIDE 格式的負數區段不帶自動負號，
  所以打 12 或 −12 都顯示 −12.0%），UPSIDE 紅字、DOWNSIDE 綠字、置中不粗體（SWING RISK 一併取消粗體）。手打值以代號為鍵、UP 前讀出後寫回
  （`ReadHandColumn(ws, "UPSIDE"/"DOWNSIDE")` 依表頭文字定位，`HandNumber` 轉回數字）。⚠️ 打「25%」會被 Excel 當 0.25，畫面顯示 +0.3%，照打 25 即可。
  ⚠️ **使用者這本活頁簿是手動計算模式**（`Application.Calculation = xlCalculationManual`），公式不會自己重算：
  `WritePositionRows` 寫完呼叫 `Range.Calculate`、工作表 `Worksheet_Change`（R／S 欄、持倉列）呼叫 `RecalcTargetRow` 只刷新該列的 P／Q。
  P.TARGET 高亮（LAST > P.TARGET 整列亮橘底）沿用，改讀公式結果。**ARRANGE 新增 UPU/UPD（UPSIDE 低→高／高→低）與 DNU/DND（DOWNSIDE）**，且 **ARRANGE 輸入格 E6 改成下拉清單**
  （項目形如 `WTD  WT hi>lo`，驗證的 Formula1 是逗號串、上限 255 字元；`ApplyArrange` 取第一個字當代碼、並把格子改回只剩代碼；手打代碼仍可、不擋）。
  DOWNSIDE 為了能排序，**手打的正數會被改存成負數**（12→−12，`RecalcTargetRow`／UP 都會做），所以 DNU＝最深下檔在前；空白列一律排最後。
  ⚠️ **DV 清單來源不能是「命名的陣列常數」**（`=ArrangeList` 會丟 1004，整個 UP 中途掛掉、畫面被清空——2026-09-26 踩過，
  當時 R／S 手打值是從 `backup-pre-arrange-*.xlsm` 讀回來的）；用字面逗號串。實測 7610 ENTRY PX 1,904.99、UPSIDE 25／DOWNSIDE 12 →
  P.TARGET 2,381.24、SWING RISK 1,676.39；UP、ARRANGE(WTD) 後公式跟著列走。
- **HistoryLog D 欄（Realized PnL）不是快照，是每次 UP 重算的**（v4.8）：`RebuildRealizedHistory`
  在 `LogHistory` 收尾把每一列 D 改成「Realized 表依出場日累計到該列日期」。v4.7 前是
  append-only 快照，會因匯率（美股 PnL 用當日 C5 換算）與事後補登／改日期的交易（FIFO 整段
  重配）而跟 Realized 表脫節——2026-09-08/09 曾因此差 −2,070／+2,373，折線圖出現假尖峰。
  C 欄（含未實現）仍是快照，無法重述。
- **Tickers Volatility（VT）頁 v3（2026-10-10，取代 v2 的三期表＋12 圖）**：`modvolatility.bas`，仿終端機「return history」畫面。輸入 B2 TICKER／E2 SEGMENT（下拉）／B3 PERIOD／E3 FREQ（D/W/M）；Segment＝IndustryMap 美股 plate（市值加權）或 tblGroups 台股族群（等權重），最多取市值前 60 檔合成指數。右側 SD 區間／PROXY CHECK／UP-DOWN／STRETCH／RETURN BANDS／BIGGEST DAYS，左側分布圖＋逐日圖。**圖表由 `VtFinish` 在 NavAdd 之後建**（sheet code 順序 NavStrip→Update→NavAdd→VtFinish）。⚠️ VBA 變數名 `oR` 與 `Or` 運算子同名（不分大小寫）會語法錯誤並卡死隱藏 Excel——這次踩到。實測 CLF／晶圓代工／Airlines 皆通過，備份 `Portfolio\backup-pre-vt3-20261010.xlsm`。
  - **VT 2026-11-12 更新**：① PERIOD 上限放寬，取樣長度跟著 PERIOD（日線最多 2600 根，原本固定 520）；② 新增連漲／連跌統計與 **STREAK LENGTH 機率表**（rows 44–53、cols 16–22，REACH＝連 n 根的機率、NEXT＝連 n 根後下一根延續的機率，分母 <10 灰字）；實測 QQQ 520 筆與 Python 逐項核對。
  - **獨立版 `Portfolio\Ticker Volatility.xlsm`（2026-11-12，給別人對方自己開檔用）**：原始碼在 repo **`VT/`**（`modVT.bas`、`SheetTickerVolatility_Code.txt`、`build.ps1`）。**`modVT.bas` 是由 `RR4/modvolatility.bas` 機械產生**（去掉 SEGMENT／同業／導覽列／IndustryMap／tblGroups，公司名改抓 Yahoo chart meta），**RR4 的 VT 頁與 `modvolatility.bas` 照舊、兩邊並存**；日後 RR4 版的計算邏輯改了，要以 diff 手動同步 `modVT.bas` 並重建（產生器腳本不在 repo）。配色沿用 RR4（黑底、深橘、Consolas），輸入在頁面頂端 B2 TICKER／B3 PERIOD／E3 FREQ，無 nav bar，英文介面。**建置**：`powershell -STA -File VT\build.ps1 -OutPath <xlsm>`（從空白活頁簿建立、注入模組與工作表事件碼、跑 `InitPage`、清除作者／公司等文件屬性、SaveAs .xlsm；需信任 VBA 專案物件模型）。出貨檔是空白頁，不含個人資料與 OneDrive 路徑（已解壓檢查 core.xml／app.xml／vbaProject.bin）。實測 AAPL／2330（週）／QQQ 520／^GSPC（月）皆出圖，QQQ 日 SD 1.41% 與 Python 一致。
- **Volatility180D（V）頁 v4.12（2026-09-12）**：改成 RR4 配色（橘強調、灰分隔線、8/14 條紋），
  新增 **RISK CONTRIB%**（w_i·cov(r_i,r_p)/var(r_p)，共同視窗算、合計 100%，最大者亮橘）、
  **RISK/WEIGHT**（>1.3 紅、<0.7 綠）、**WEIGHTED AVG STDEV／DIVERSIFICATION RATIO**
  （Σwσ ÷ σ_p）、**1-DAY VAR 95%**（1.645·σ_daily·總市值，TWD）。仍由 `V!` 重算，跳頁不重算。
- **Tickers Volatility（VT）頁 v2（2026-09-12）**：`modvolatility.bas` 整支重寫成純 ASCII、RR4 配色。
  三個回看期（100/200/1000 日）改成**同一張表的三個欄**（A 指標名／B C D 三期），不再是上下三塊。
  砍掉 Skewness／Kurtosis／Max Up・Down Streak（日報酬高階動差換樣本就翻號、連紅連黑不可行動），
  新增 **20D VOL PERCENTILE**（現在的 20 日波動落在「該欄自己那段視窗」的第幾百分位，≥80 亮橘）。
  **12 張圖改由 `DrawVtCharts` 每次重建**——原本是手工圖表指死格子且已經走鐘：200 日的 Max/Min 圖
  指向 `B16:B17`（100 日的數字），三張 Risk 圖用 6 個類別標籤餵 4 個值。圖表命名 `VT_*`、`xlMove`，
  類別軸標籤 `xlTickLabelPositionLow`（MDD 與最差日是負值，預設標籤會壓在零線上跟長條打架）。
  統計表 rows 5–14、分布表 rows 18–39（22 格共用一欄 RANGE）、**註解放 row 58 以後**（在圖表帶下方，
  放在表格正下方會被浮動圖表蓋住）。輸入格仍是 B2（有 bar 時 B5）。順手修：整頁 `Cells.Clear` 取代
  寫死的 `A4:F100 ClearContents`、台股代號 `.TW` 抓不到改試 `.TWO`、建置期間 `EnableEvents=False`。
- **HoldingsCorr（C）頁 v2（2026-09-12）**：RR4 配色、連續紅綠熱圖（`CorrHeatBg/Fg`，0 = 近黑）取代
  7 級色階、對角線畫 —、右側 **AVG CORR** 欄（最低綠＝最分散、最高紅＝最擁擠）、色階列＋
  **PORTFOLIO WEIGHT-AVG PAIRWISE CORR**、**最相關／最不相關 5 對**、底部算法註解。仍由 `HC!` 重算。
  **投組數字是權重加權平均（2026-09-18 改，原本是單純平均）**：`sum(w_i*w_j*corr_ij) /
  sum(w_i*w_j)`，每對算一次，`w_i*w_j` 正是驅動投組變異數的那個乘積。權重取自 RR4 頁
  **WT% 欄並跨 broker 加總**（`RR4WeightMap()`；那頁一列一個 Ticker|Broker，相關矩陣一列
  一個 ticker），所以數字與畫面上的權重同源；RR4 頁還沒建置時退回等權重，結果等同舊的
  單純平均。改的理由：單純平均讓佔 3.19% 的持倉與佔 21.79% 的持倉有同樣話語權，可能顯示
  「well spread」而實際權重壓在少數幾檔相關標的上（實測 12 檔：加權 0.1295 vs 單純 0.1336）。
  **v3（2026-10-04，使用者要求）：同一張 HC 頁左右並排 30D → 90D → 180D 三塊**（共用同一份
  Yahoo 1y 價格、每檔只抓一次；各塊中間一欄寬 3 的黑色間隔），每塊保留 v2 全部內容（矩陣＋AVG CORR、
  權重加權 PAIRWISE CORR、最相關／最不相關各 5 對），SCALE 色階列與註解只放一份。「天數」＝**最近 N 個
  共同交易日**（N+1 個價格點→N 個對數報酬），區塊標題列顯示實際 N 與日期範圍（不足 N 時註明
  `(shortened)`）；**某檔價格點數少於 N+1 就只在該塊顯示 `n/a`**（不拖垮其他塊，`CorrWindowDates`
  只對合格代號取交集）；三塊代號順序一致。程式在 `PortfolioDashboard_v3.bas`：`BuildHoldingsCorrelation`
  → `HoldingsCorrRenderSheet` → `DrawCorrBlock`；`CorrGetCommonDates` 仍保留給投組標準差用（固定 181 點）。
  實測 180D 與改版前逐格一致（SNDK×AMAT 0.68、加權 0.19）。備份 `Portfolio\backup-pre-hc3win-20261004.xlsm`。
  **雙代號查詢（2026-10-04）**：頁面第 3 列標籤 `TICKER A <GO>`／`TICKER B <GO>`、第 4 列輸入格（頁面欄 1、3，
  掛 bar 後實際 B8／D8），結果一行文字在 F8：`AMAT x 2330  30D 0.37 | 90D 0.44 | 180D 0.48  (N=30/90/180)`；
  任意 Yahoo 代號（`GetHistoricalData`，裸台股碼自動試 .TW/.TWO），共同交易日不足的窗口顯示 `n/a`；`HC!` 重建會清掉兩格。
  區塊整體下移（`HDR` 4→7）。事件碼 `RR4/SheetHoldingsCorr_Code.txt` 由 `HcWriteSheetCode` 寫入。
  ⚠️ 用 COM 設儲存格值**沒有觸發** Worksheet_Change（原因未明；直接 `Application.Run "PortfolioDashboard_v3.HcPairChange", ws, Target` 結果正確：AMAT×2330 為 0.37／0.44／0.48）；手動輸入的觸發需使用者實際打字確認。
- **Correlation（CC）頁 v2（2026-09-12）**：`CorelationMatrix.bas` 整支改寫成純 ASCII。ETF 宇宙改抄
  `sector-rotation-system/config.py` 的 `RotationConfig.universe`＋SPY（27 檔），依其
  `TICKER_CATEGORY` 分 SEMI / AI-TECH / INDEX-FACTOR / SECTOR SPDR / COMMODITY / SINGLE INDUSTRY /
  BENCHMARK 分組（`SectorList()`，**config 改了要手動同步**）。RR4 配色、連續熱圖（共用
  `CorrHeatBg/Fg`，已改 Public）、AVG CORR 與 vs SPY 欄、組內平均相關、跨組 top/bottom 6 對、
  算法註解。DAYS 輸入格 B2（有 bar 時 B5）。**不用凍結窗格**、表頭橫排（使用者指定）。**建置期間必須 `EnableEvents=False`**：寫 DAYS 格
  會觸發 `SheetCorrelation` 的 `Worksheet_Change` 重入呼叫自己，內層插了 bar 列、外層照舊座標
  繼續寫，整頁錯位——已修，別拿掉那段。
- **Company research（CR）頁 v4 版面（2026-09-12，接續同日的 v3）**：`Sanner.bas` 全面改 RR4 深橘
  （標題／表頭／代號／群組面板皆 `RR4_ACCENT`，分隔線 `RR4_LINE` 畫在輸入條下、表頭下、最後一筆資料下）。
  **輸入條改成一列橫向**：row 1 標題「COMPANY RESEARCH」＋ C1 掃描脈絡（市場｜群組｜時間），
  **row 2 是 `GROUP` B2／`TICKER` D2／`MKT` F2**（v3 是 A1:B3 三列直排、標籤被切掉）。掃描表
  **表頭 row 4、資料 rows 5–33、SUMMARY row 35**，列高 20，deep-dive 因此由 row 36 下移到
  **row 40**（`CompanyResearchSEC` TITLE_ROW 40 / HDR 41 / FIRST_DATA 42），該段字型由 Calibri
  改 Consolas 與上半段一致。**群組面板每塊由 4 欄縮成 3 欄**（`DB_BLOCK_COLS = 3`）——
  砍掉那欄逗號串起來的 TICKERS 清單（永遠被欄寬截斷，卻佔掉整頁約八成寬度）。面板起始欄一度改到 L，
  隨後定案為 **M**（`DB_FIRST_COL = 13`）、**L 欄留成寬 3 的黑色空白**當掃描表與面板之間的間隔——
  面板緊貼 SECTOR 欄時兩塊會讀成同一張表；`RebuildGroupDb` 的清除／塗黑範圍因此往左多包一欄。
  **面板一律「清得比寫得寬」**：清到固定的 `DB_CLEAR_LAST_COL`（AD）並重設最後一塊之後的欄寬——
  v3 每塊 4 欄、整片到 AA，v4 縮成 3 欄只清到 W，結果 v3 最後一塊（含 TICKERS 欄）留在 X:AA，
  跟新面板並排顯示同一組「TW (cont.)」群組。rows 1–`SCAN_LAST_ROW` 是面板獨佔（deep-dive 從 row 40 起），
  多清幾欄零成本。
  **原本 L 欄的 sparkline 整個拿掉**
  （v3 改版後就沒再畫出來），`ClearSparklines` 保留以清掉舊殘留。兩個搬版陷阱：**row 3 要清掉並重新塗黑**
  （v3 的表格從 row 3 開始，且 `Range.Clear` 會留下「無填滿」＝黑底頁上的白帶），以及 **`DrawCrHeader`
  只在輸入條已是 v4 形態時才保留輸入格內容**（否則會把 v3 留在 D2/F2 的表頭文字「COMPANY」「1Y HIGH%」
  當成使用者輸入保存下來）。雙擊行為不變，仍是資料頁不掛 nav bar。
- **RRG（RG）頁（2026-09-12）**：`RRG.bas`，`sector-rotation-system/rrg_dynamic.py` 的 Excel 版，
  **只有當天快照、沒有時間滑桿**。算法逐條照抄 Python（RS-Ratio = 100·rs/SMA65、RS-Mom = 100·ratio/SMA20、
  兩者再 EWM span 3 `adjust=True`、尾巴取最後 66 列從最新往回每 5 個取 1 → 14 點），實測 26 檔與
  `compute_daily_rrg` 差 <1e-12。宇宙直接共用 `CorelationMatrix.SectorList()`（已改 Public）扣掉 SPY。**2026-09-30 依使用者的 Moomoo `Sectors ETF.csv` 補了 NCLD／LYTE／CCML（三檔 Roundhill 新 ETF，歸 AI/TECH，簡稱 Neocld／Photon／MLCC）；YBTC 依使用者決定不加；XLRE 不在 CSV 但保留。SC 頁共用同一份，下次重建才會多 3 檔。三檔上市不久、歷史不足時 RGE 表上顯示 `NO DATA` 且不畫點，資料夠了自動出現。`sector-rotation-system/config.py`（universe／TICKER_CATEGORY／TICKER_NAMES）已同步改好但那個 repo 未 commit／push。**
  **價格自己抓 Yahoo chart API 的 `adjclose`＋`timestamp` 依日期對齊 SPY**（`FetchAdjSeries`）——CC 頁的
  `FetchPriceArray` 只抓 `close` 且只切前 5000 字元，250 天會截尾，不能拿來算 RRG。版面：A:I 表格
  （TICKER/LABEL/GROUP/RS-RATIO/RS-MOM/QUADRANT/1W dRAT/1W dMOM/PTS）、K 欄起 `RRG_MAIN` 散布圖（一檔一個
  series、軸交叉 100/100、四角象限文字方塊）、Z 欄尾巴日期、AA 欄起每檔兩欄的尾巴資料塊。
  **雙擊 A 欄代號＝加入／移出聚焦組**（`SheetRRG_Code.txt` → `RrgDoubleClick`，可多選）：組內的加粗、表格列橘底，
  只選 1 檔時每個點標日期、2 檔以上只標代號；其他全部變 RGB(64,64,64) 無標籤；全部移出或雙擊頁標題恢復。
  聚焦組記在隱藏名稱 `RRGFOCUS`（逗號分隔），
  `RG!` 重建會清掉。**RRG 工作表由 `BuildRRG` 自建，所以事件碼是 `EnsureSheetCode` 在建表時用
  `VBProject.VBComponents` 自己寫進去的**（需要「信任存取 VBA 專案物件模型」，注入腳本本來就靠它）。
  三個圖表坑：per-point `Format.Fill.Transparency` 會把標記顏色重設成主題色（改用 `Dim2` 往黑混色做漸淡）；
  XY 圖的資料標籤沒有 `ShowXValues`（是 `ShowCategoryName`）；把 `ShowSeriesName/Value/CategoryName`
  全關會直接刪掉標籤、接著 `.Text` 報「參數無效」——要留 `ShowSeriesName=True` 再覆寫 `.Text`。
  仍由 `RG!` 重算（27 次 HTTP 約 12–15 秒），跳頁不重算。
  **同頁下半：美股資金流向 2D（`money_flow_chart.py` / `money_flow_ranking.py`）**——同一次抓取改拿整組
  OHLCV（`FetchOhlcv`，高低收依 `adjclose/close` 縮放＝yfinance `auto_adjust`，量不動），每檔算 20 日價格變動、
  Chaikin Money Flow（20 日）、OBV 20 日變動（以「幾天平均量」表示）與 `classify()` 訊號（CMF 死區 ±0.05、
  OBV 死區 ±0.5 天，兩者相反→方向不明＋儲存格註解 `CMF/OBV disagree`），實測 26 檔與 Python 差 <1e-13、訊號全等。
  表格多了 **K:N（20D PX% / CMF / OBV(d) / SIGNAL）**，所以表變成 A:N、O 是間隔、**圖表改從 P 欄起**；
  `RRG_FLOW` 散布圖緊接 `RRG_MAIN` 下方同寬同高（一檔一個單點 series：▲ OBV 升／◆ OBV 降／● 持平，顏色＝訊號，
  紅 INFLOW／綠 OUTFLOW／琥珀 BEAR DIV／藍 BULL DIV／灰 NEUTRAL；±0.05 死區用兩條 `_dz*` 虛線輔助 series 畫，
  資料放尾巴資料塊下方）。雙擊聚焦兩張圖一起連動；表格下方多一段 MONEY FLOW SIGNALS 成員清單與英文註解。
  **I 欄 TRAIL 是欄狀 sparkline**（13 週 RS-RATIO 逐週變化，紅正綠負），來源是尾巴資料塊右側的 TRAIL 區塊
  （每檔一列 13 格）；`SparklineGroups.Add` 的來源範圍會跟著 nav bar 插列自動位移，但 `Cells.Clear` 不清 sparkline，
  重建前要先 `Cells.SparklineGroups.Clear`。
  **雙擊表頭＝排序**（`RrgSort`，再雙擊同一表頭反向、雙擊頁標題 A 欄回到建置順序並清除聚焦）：表格 A:N、
  TRAIL 資料塊、Y 欄 `seq`（建置順序）三塊用同一組索引一起重排（尾巴資料塊是每檔一組欄，不動）；`RRG_FLOW`
  的 series 指向表格儲存格，排完要**依代號重新綁定** XValues/Values；N 欄的 CMF/OBV 註解要重建；I 欄 sparkline
  不寫值（來源列跟著 TRAIL 資料塊一起換）。目前排序記在隱藏名稱 `RRGSORT`（`col|dir`）。
- **RRG Industry（RI）頁（2026-09-13）**：`RRG.bas` 一般化成 `BuildRRGCore(kind)`，`BuildRRG`＝ETF 版
  （頁 `RRG`、`RG!`）、`BuildRRGIndustry`＝產業版（頁 `RRG Industry`、`RI!`），算法／繪圖／雙擊聚焦／排序
  全部共用，只差宇宙與價格來源。宇宙＝`IndustryMap` 資料頁（`IMAP` 動作碼→`ImportIndustryMap` 讀
  `projects/moomoo-plate-list/moomoo_us_plate_stocks.csv`，145 個 moomoo 美股產業板塊、5,812 檔成分股，
  用 ADODB.Stream 讀 UTF-8、只留 ASCII 欄）。**每個產業＝全部成分股的市值加權合成指數**（使用者指定
  「每一檔成分股都要」，不是前 N 檔）：由日報酬鏈接，`idx[t]=idx[t-1]×(1+Σw·r/Σw)`，只算當天與前一天都有
  資料的股票，所以年中上市的股票從有資料那天起加入；高低價用同一組權重套 `high[t]/close[t-1]−1`；成交量
  改用**金額**（Σclose×volume），CMF／OBV 才不會把不同股票的股數加在一起。A 欄是板塊代碼（BK2072，
  series／聚焦鍵）、B 欄產業名（圖上標籤走 `DisplayName()` 顯示名稱）、C 欄 STOCKS「有資料/總數」
  （**要先設 `@` 文字格式再寫，否則「8/8」會被 Excel 轉成日期**）。一趟 `RI!` 約 5,800 次 Yahoo 請求
  （40–60 分鐘）：`FetchOhlcv` 加了 429／斷線退避重試；每做完一個產業就把合成序列寫進隱藏的 `IndustryPx`
  資料頁（每產業一列：code／asof／ok／fail／npts＋五個各 270 欄的區塊），同一天再跑 `RI!` 直接讀快取，
  `Application.EnableCancelKey = xlErrorHandler` 讓 Esc（錯誤 18）變成「已完成的產業留著、下次續抓」。
  `IMAP` 重匯會清掉快取。圖尺寸依 kind 走 `gChartW/gChartH`（產業版 1000×820，145 個標籤字級 7）。
  測試用 `BuildRRGIndustry 2` 只做前 2 個產業。
- **RRG 三頁的尾巴資料塊位置不再固定在 AA 欄**（2026-09-13）：產業版／台股版的圖比 ETF 版寬（1000／720 vs 560），
  會蓋到 AA 起的 TAIL DATA。`BuildRRGCore` 建表時從 AA 往右找到第一個 `Left` 超過「圖表右緣＋12」的欄當
  SEQ 欄，資料塊＝SEQ＋2，起始欄寫進隱藏工作表名稱 `RRGDATACOL`；`DataCol(ws)`／`DateCol(ws)`／`SeqCol(ws)`
  讀該名稱（沒有就退回 AA），排序、聚焦、dead-zone 輔助 series 都走這三個函式，**不要再用寫死的 27/26/25**。
  實測落點：ETF 頁 AE、台股頁 AH、產業頁 AN。
- **RRG TW Groups（TG）頁（2026-09-13）**：`BuildRRGCore` 的第三種宇宙 `TWG`（`BuildRRGTwGroups`、頁
  `RRG TW Groups`、`TG!`）：拿 `Groups` 頁 `tblGroups` 的 **Market=TW 全部族群**（透過 `Sanner.GetGroupNames`／
  `GetSectorTickers`，跟 Company research 掃描器同一份，實測 50 組 372 檔），每組＝成分股市值加權合成指數對
  `^TWII`（Yahoo 網址要把 `^` 編成 `%5E`）。**tblGroups 沒市值，權重＝發行股數 × Yahoo 最新收盤**：股數由
  `TwSharesMap` 抓兩處——上市 TWSE openapi `t187ap03_L`（每筆最後一欄；**記錄用「`},`＋換行＋`{`」分隔，split
  前要先把換行去掉**，否則整包只切成一筆、全部股票權重 0、STOCKS 命中率剩 1/3）、上櫃 **TPEx 每日收盤行情**
  `www.tpex.org.tw/www/zh-tw/afterTrading/otc?date=yyyy/mm/dd&type=EW&response=json`（第 15 欄發行股數，往前
  找最近有資料的交易日）。⚠️ **TPEx openapi `mopsfin_t187ap03_O` 會隨機截斷**（實測 5 次全部斷在不同位置、
  最多 177/800 筆），不能用。代號可以是純數字或帶 `.TW/.TWO`：後綴依股數表歸屬決定，都查不到就 `.TW` 失敗
  再試 `.TWO`（`YahooSymbol` 對 `.TW/.TWO` 不做 `.`→`-` 轉換）。A 欄＝族群名（series／聚焦鍵，中文可）、
  B 欄前 4 個代號＋「+N」、C 欄 STOCKS。快取共用 `IndustryPx`（以族群名為 key）。一趟 `TG!` 約 2 分鐘。
  **市值門檻（2026-09-22，使用者指定）**：成分股市值（股數×最新收盤，與權重同口徑、整段期間固定判斷一次）
  **< NT$100 億**（常數 `TW_MIN_CAP`）者**不給權重、成交金額也不進 CMF/OBV**；整組都低於門檻的族群**從頁面移除**
  （狀態列列出被移除的族群名）。C 欄 STOCKS 改為「計入/總數」、B 欄改列**計入者依市值排序的前 4 檔**，頁首註明
  「N below NT$100e」。只套用 RGT 頁，RGI 美股產業頁不動。**快取 key 改為「族群名|cap100e」**，改門檻會自動重抓；
  快取列另存排除數（`PX_FIRST+5*PX_MAXN+1`）與 B 欄標籤，全被排除的族群也寫一列 npts=0（`CacheRead` 回 −1）免得每次重抓。
  實測 2026-09-22：50 組全數保留、300 檔計入、72 檔低於門檻、13 檔無資料。
  **族群名只在 TG 頁做顯示層標準化**（`NormalizeGroupName`，VBScript.RegExp；tblGroups 本身不動）：去「NN. 」
  編號、去括號、「中文大類 - 子類」只留子類、去「族群」尾綴、「中文＋英文翻譯」只留中文、「中文＋中文同義詞」
  留前者（實例：`02. 半導體 - IC設計 (IC Design)`→`IC設計`、`被動元件族群`→`被動元件`、`航空 Air transportation`
  →`航空`、`貨櫃航運 集裝箱`→`貨櫃航運`）；撞名自動加「 (2)」。因為 A 欄鍵＝標準化後名稱，快取 key 也跟著變，
  改規則後第一次 `TG!` 會全部重抓。`.bas` 要維持純 ASCII，所以「族群」二字用 `ChrW(&H65CF) & ChrW(&H7FA4)`、
  全形括號用 regex `（`／`）` 表示。**TG 頁只有圖表文字用 `Noto Sans TC`**——兩張圖的標題、
  座標軸刻度與軸標題、資料點標籤（`PageFont(ws)`：只有 `RRG TW Groups` 回 Noto Sans TC）；**表格儲存格與
  四角象限／訊號說明字維持 Consolas**（使用者指定，2026-09-13）。字型名稱用參數一路傳進 `PointLabel`／
  `CornerLabel`／`QuadLabel`——不要從 `Point.Parent.Parent` 反推圖表，型別會不符。⚠️ **`TextRange.Font.Name`
  只管拉丁字，中文字走 `Font.NameFarEast`**：第一版只設 `.Name`，COM 讀回來是 Noto Sans TC、畫面上中文卻還是
  舊字型；資料標籤、圖標題、軸標題三處都要 `.Name` 與 `.NameFarEast` 一起設。
- **RGT 快取盤中失效（2026-09-30）**：`IndustryPx` 快取原本只比對「最後一根 K 棒日期」，盤中建的半根 K 棒會被當天之後的每次 `RGT!` 沿用，圖看起來「怎麼更新都不動」。現在快取列多存建立時間（`PX_FIRST + 5*PX_MAXN + 2`），**只對 TW 族群**：建立時間早於該 as-of 日 14:00 的列一律視為過期重抓（盤中每次 `RGT!` 都會重抓、收盤後第一次重抓一次就定型）；舊列沒有時間戳＝過期。RGI 美股產業頁不動。實跑重建 50 組約 5 分鐘。
- **RGT 快速版指標（2026-09-30，使用者要求更即時）**：**只有 RGT 頁**（`gFast`＝`kind=TWG`）RS-RATIO／RS-MOM 的基準線由 SMA 改成 **EMA**、視窗縮短——`100·rs/EMA(rs,30)`、`100·ratio/EMA(ratio,10)`，之後照舊 EWM span 3，尾巴取樣（13 週、每 5 日）與自動軸不變（`TWG_RS_WINDOW`/`TWG_MOM_WINDOW`，EMA 用 `EwmAdjust`、min_periods＝視窗）。RGE／RGI 仍是 SMA65／SMA20，與 Python `rrg_dynamic.py` 一致；**RGT 刻意與 Python 版不同**（使用者：Excel 版自成一套）。改後點位變動大（例：矽智財 RS-RATIO 71→118），表頭註明 `(EMA base)`。順手修：`BuildRRGCore` 的 `ws.Activate: ActiveWindow.FreezePanes = False` 在視窗不是該頁時會丟 1004（『無法設定 FreezePanes』），讓從 RGT 頁打 `RGT!` 偶爾失敗並留下清空的頁面——已包 `On Error Resume Next`；失敗訊息現在附 `@S<n>` 步驟標記。
- **Thesis Library v2 — 主題筆記工作台（2026-09-13 晚，取代下面的 v1）**：`modThesis.bas` 整支重寫，照使用者給的
  「Earnings Workbench」截圖改版。**資料**在 `ThesisNotes` 頁 `tblNotes`，一列一個主題筆記：TARGET｜TYPE（stock/macro）｜
  CALL DATE｜STATUS｜ROLE｜THEME｜BEHAVIOR｜EVIDENCE。STATUS 八詞下拉：綠 Robust/Solid/Growing、紅 Slowing/Sluggish/
  Challenging/Contraction/Warning（**照截圖綠好紅壞，跟 RR4 其他頁紅漲綠跌相反，是使用者選的**）；ROLE＝MOAT/RISK/CATALYST/空白。
  在資料頁打字就重畫畫面（TYPE 預設 stock、CALL DATE 預設今天），刪筆記＝刪表格列。**畫面** `Thesis Library`（掛 bar）：
  QUERY（代號，逗號多檔）與 KEYWORD（搜 THEME/BEHAVIOR/EVIDENCE，逗號＝OR，**不搜 ROLE**）標籤在上輸入格在下（合併格，
  實際 B7／E7），右邊「N calls drawn . M notes」；總數列（notes . calls . tickers）；先 STOCK 段再 MACRO 段，每個代號
  **平常只畫最新一次 CALL DATE 的筆記；QUERY 有打代號時，該代號的全部筆記依 CALL DATE 新→舊分組畫出**（2026-09-13 晚加），代號粗體＋下方灰色最新日期，較舊的每次法說日期寫在該組第一列。雙擊表頭第一格＝區塊排序（最新法說日↔代號 A–Z，`THSORT`）；
  **雙擊代號＝右側浮出該代號封存的 500 字 thesis**（面板平常隱藏、蓋在 BEHAVIOR/EVIDENCE 上，雙擊頁標題關閉）。每列隱藏欄
  （頁面 AD）存區塊代號給雙擊用。**v1 的 tblThesis 原封不動移到隱藏的 `ThesisArchive`**（第一次 `TH!` 自動把舊 `Thesis Library`
  改名、隱藏、清掉 v1 事件碼），v1 的列排序與「2 秒內雙擊刪除」都不在了。事件碼記錄在 `RR4/SheetThesis_Code.txt`、
  `RR4/SheetThesisNotes_Code.txt`。坑：代號是數字（1303）要先設 `@` 並 `Errors(xlNumberAsText).Ignore`，否則靠右＋綠色三角；
  `Format$(日期)` 寫進格子前也要 `@`，不然 Excel 又轉回日期格式。18 篇 v1 thesis 正逐篇拆成筆記（先做 1303，法說日規則：
  美股 Yahoo earningsCallDate、台股最新季報法定期限、總經用建檔日）。
- **Library 證據六層（2026-09-15）**：`tblNotes` 的 EVIDENCE 一欄拆成六欄 `T0 Q&A | T1 CALL | T1L FILING | T2 RESEARCH |
  T3 MEDIA | D OWN`（表頭 ASCII，畫面上第六欄顯示 Δ OWN），**一筆 note 的證據只放在其中一欄**，其他欄留白——畫面
  `THEME | BEHAVIOR | T0 | T1 | T1L | T2 | T3 | Δ` 橫向並排，空白多寡就是那筆 note 的證據結構。層級＝離原始訊號幾手：
  T0 法說 Q&A 即席回應（含未回答／拒答，留白反推）＞T1 公司正式陳述（法說稿、財測、簡報、新聞稿、8-K）＞T1L 法定申報與
  官方數據（年報／10-Q/K／6-K／月營收／MOPS／官方統計／收盤價，**標示為 Lag information**）＞T2 第三方研究（券商、buy-side、
  BBG 共識、TrendForce、資料站）＞T3 媒體／傳聞；Δ＝自己算的（互證對照表、估值頁、報告 tab 引用、框架主張、推估）。
  括號列多個來源取最強（`（10-Q/法說）`→T1）；層級≠重要性。使用者刻意**不**把這套規則推到 500 字 thesis。
  `EnsureNotesSheet` 遇到 8 欄舊表會原地升級（EVIDENCE 改名 T1L FILING、前後插入其他五欄），內容不搬；一次性回溯是照
  `RR4/evidence-tiers-2026-09-15.md` 的清單（1,721 筆：T0 88／T1 579／T1L 648／T2 178／T3 18／Δ 210，依行尾括號的來源
  字串規則判定）用 COM 搬到對應欄。KEYWORD 搜尋涵蓋六欄；`ReadNotes` 的 `ev` 改成 `ev(i, tier)` 二維陣列。
  ⚠️ **`tblNotes` 後來又多了第 14 欄 SOURCE，細節與 repo/活頁簿同步的故事見下方「Library SOURCE 欄（2026-09-19）」**。
- **Library 工作台三項（2026-09-16，使用者從 UI 角度挑的）**：① **列高固定三行**（`NOTE_ROW_H` 42，超出裁掉、不再 AutoFit——
  AutoFit 幾百列是重畫慢的主因）；**雙擊 note 列任一格＝右側面板顯示該筆全文**（THEME／BEHAVIOR／層級＋證據）＋該代號 archive 的
  「一句話論點」與「決策與下一個驗證點」兩段；雙擊代號仍是整篇 archive、雙擊頁標題關閉。note 的 tblNotes 列號存隱藏欄 `C_ROW`（AE）。
  ② **空白狀態畫索引**：三格都空時不再顯示提示句，改列全部 TARGET（四組 `代號｜筆數｜最新法說`，STOCK 後 MACRO，順序沿用 THSORT），
  最新日期 >60 天灰、>120 天橘（`FRESH_GREY/FRESH_ORANGE`），**雙擊代號＝填進 QUERY 並畫出**。③ **第三個輸入格 FILTER**（F7:G7；
  「N calls drawn」移到 H7）：空白或逗號分隔、**全部 token 取聯集（OR）**，認 STATUS 詞、GREEN/RED、MOAT/RISK/CATALYST、T0/T1/T1L/T2/T3/D、
  `>yyyy-mm-dd`／`<yyyy-mm-dd`／`yyyy-mm` 前綴；對 QUERY/KEYWORD 的結果做 AND 收窄。QUERY 另認 **`@PORT`**（RR4 頁持倉表 B44 起）與
  **`@WATCH`**（WATCHLIST B29:B39），直接讀格子、不依賴 PortfolioDashboard 的私有函式。查無結果時列出前綴相符的代號（Did you mean）。
  ⚠️ 舊版把「N calls drawn」畫在 F7，升級後第一次會被當成 FILTER 讀進來，`DrawThesisView` 對 `* calls drawn *` 字樣一次性忽略。
- **Library 區塊內筆記排序（2026-09-15）**：雙擊表頭 **STATUS** 或 **ROLE** ＝ 每個區塊內的筆記依該欄排序，循環
  正向→反向→取消（表頭加 ▼／▲）。STATUS 正向照下拉清單順序 Robust>Solid>Growing>Slowing>Sluggish>Challenging>
  Contraction>Warning，ROLE 正向 MOAT>RISK>CATALYST；**空白永遠排最後**（反向只翻轉已知值），同值保留資料頁順序。
  排序開啟時**整個區塊一起排、法說日分組取消**（舊法說的筆記混進來、不再標日期），關閉後恢復。狀態存隱藏名稱
  `THNOTESORT`（`status|asc` 等，空字串＝關），跨重畫與 `L!` 保留；區塊（代號）順序仍只由雙擊 TICKER 表頭的 `THSORT` 決定。
- **Thesis Library（TH）頁 v1（2026-09-13，已被 v2 取代，資料在 ThesisArchive）**：`modThesis.bas`，總經＋個股 thesis 資料庫（使用者指定：Excel、同一庫用
  類型標籤、直接在表末打字新增、點列右側面板讀全文、掛導覽列）。`ListObject tblThesis`，一列一篇 13 欄：
  日期／類型(macro|stock)／標的／標題／立場(LONG|SHORT|NEUTRAL|WATCH)／500 字 thesis 六段各一欄／下次驗證日／
  狀態(ACTIVE|CONFIRMED|FALSIFIED|CLOSED)，三個列舉欄有下拉。**A 欄與最上面一列都留白，連導覽列上方也空一列**：`modNav.NavTop`
  對 `TH` 回 1（其他頁 0），bar 佔第 2–4 列、指令格 **C2**，`NavOffset`／`NavStrip`／`NavAdd` 都改用
  `NavBlock = NAV_ROWS + NavTop`；`modNav.NavLeft` 對 `P` 與 `TH` 回 `RR4_LEFT`（bar 從 B 欄起）。頁面本身
  `TH_LEFT = 1`、page row 1 留白、標題 page row 2、表頭 page row 5 → 實際表頭在**第 9 列 B 欄**。⚠️ 改了
  `NavTop` 之後既有的 TH 頁要**刪掉重建**（`NavStrip` 會照新的 block 高度砍掉舊 bar＋一列頁面內容）。面板是文字方塊 `TH_PANEL`（P 欄起、620×760、Noto Sans TC，`Name` 與 `NameFarEast`
  都設），`ShowThesis` 由工作表 **`BeforeDoubleClick`**（`SheetThesis_Code.txt` → `ThesisDoubleClick`，由
  `EnsureThesisSheetCode` 寫入；點選不觸發，雙擊表格列才顯示、並 `Cancel` 掉儲存格編輯）觸發；**2 秒內
  再雙擊同一列＝刪除該篇**（Yes/No 確認後 `ListRows(n).Delete`）——使用者要的是「三下刪除」，但 Excel 沒有
  三擊事件（第 3 下只是單擊），所以用「同列連續兩次雙擊」（`m_lastDblRow`／`m_lastDblAt`＋`Timer`）代替；`Worksheet_Change` 在標的填入時自動補今天日期與 ACTIVE。`TH!` 只重套版面不動資料。
  **排序（2026-09-13）**：**雙擊表頭**依該欄排序、再雙擊同一表頭反向；只有短欄位可排（日期／類型／標的／標題／
  立場／下次驗證日／狀態，六段長文欄雙擊無反應）。第一次一律降冪，但立場與狀態走自訂順序（LONG→WATCH→NEUTRAL→SHORT、
  ACTIVE→CONFIRMED→FALSIFIED→CLOSED 在前）。表頭加 ▼（第一次）／▲（反向）；排序記在隱藏工作表名稱 `THSORT`
  （`col|dir`），`TH!` 與標的欄填入時自動重套。**雙擊頁標題 THESIS LIBRARY＝清除排序並改依日期舊→新**——使用者選擇
  不存輸入順序欄，所以同一天建立的多篇**回不到原本輸入順序**。排序後會清掉「2 秒內雙擊同列＝刪除」的計時，避免列位移後刪錯篇。
  ⚠️ `SortFields.Add ... CustomOrder:=` 傳一般 String 變數會報錯 13（型態不符），字面量或 `CVar(變數)` 才行。中文標籤全部用
  `ChrW` 組（`L("S1")` 等，.bas 維持 ASCII）。**兩個踩過的坑**：① `If r = 0 Or cells(r, 3)…`——VBA `Or` 不短路，
  `cells(0, 3)` 直接炸出執行期對話框、COM 的 `Application.Run` 就卡死；② 建置中途出錯會把 `EnableEvents`
  留在 False，之後所有工作表事件都不動，重試前要先 `Application.EnableEvents = True`、VBE 用
  `CommandBars.FindControl(1, 228).Execute` 離開中斷模式。
- **Earnings（E）頁（2026-09-13）**：`modEarnings.bas`，單一代號的財報頁，取代 Company research 下半部的深挖
  （`CompanyResearchSEC.bas` 瘦身成轉送：CR 頁 D2 打代號或雙擊掃描表代號 → `ShowEarnings(tk, mkt, True)` 跳到 E 頁，
  並清掉 CR 第 40 列以下的舊深挖殘留）。頁面（頁面座標，掛 bar 後 +4 列 +1 欄）：row 1 標題、**row 2 標籤／row 3 輸入格
  上下排**（TICKER <GO> A、MKT C：空白=自動／US／TW；`EarningsChange` 用 `NavOffset/NavLeft` 找格子，實際在 B7／D7）、
  rows 5–7 **EARNINGS DATES**（下次財報日、倒數天數、CONFIRMED／ESTIMATE、上次法說日、最新申報）、row 9 起 **12 季
  QUARTERLY SNAPSHOT**（期末日／申報日／表單列＋與 SEC-Filing-Fetcher `QuarterlySnapshot` 同一套區段與公式，去掉季度永遠
  N/A 的 3Y/5Y CAGR，另補 CR 深挖原有的毛利／毛利率、營益率、淨利、總負債、利息費用與保障倍數、CFO；右側 P/E、P/S
  區間帶），台股再加 24 個月月營收。`E!` 用頁面上的輸入重抓。資料：美股 `modSECData`、台股 `modMOPSData`、股價
  `modPrices`。
  - **下次財報日走 Yahoo `quoteSummary?modules=calendarEvents`，需要 cookie＋crumb**：先 GET `fc.yahoo.com`（關掉
    redirect，從 `Set-Cookie` 取值）→ `/v1/test/getcrumb` → 帶 cookie 與 `crumb=` 查。沒 crumb 直接打會回
    `Invalid Crumb`，v7 quote 也被擋。台股代號用 `.TW`／`.TWO`（跟股價抓取同一個成功的後綴）。抓不到時標
    PROJECTED：美股＝去年同季申報日＋364 天、台股＝下一個法定期限（5/15、8/14、11/14、3/31）。
  - **刻意與 SEC Fetcher 不同的兩處（那邊是 bug）**：① **10-Q 現金流量表科目是年初至今（YTD）**，
    `LookupConceptValue` 取不到 3 個月期間就回 YTD——Fetcher 把 YTD 當單季、Q4＝FY−Q1−Q2−Q3 就變負數（NVDA CFO
    −28,549M）。E 頁自己讀 fact 的 start/end（`UsFact`），期間 >120 天視為 YTD、減掉前一季 YTD；Q4＝FY − Q3 YTD。
    實測 NVDA FY2025Q3／Q4 CFO 17,627M／16,629M 與財報一致。② **股票分割**：分割前申報的 EPS、每股股利、股數是
    舊基準，Yahoo 股價已還原——用 Yahoo chart `events=splits` 依**申報日**早於分割日調整（NVDA 10:1 2024-06-10：
    FY2025Q1 EPS 5.98→0.60、市值不再差 10 倍）。
  - 台股 CFO／CapEx／D&A 只有 Q1 有值（MOPS 年中只標 YTD context，modMOPSData 只抽單季），頁面註記；TW Q4 只有在
    MOPS 沒有單季 Q4 營收時才用 FY−Q1−Q3 反推（2330 實測有單季 Q4，不需要）。TW「Filed」是法定期限不是實際申報日。
  - 事件碼由 `EnsureSheetCode` 寫進工作表模組（紀錄在 `RR4/SheetEarnings_Code.txt`）。⚠️ 踩過的坑：傳 Dictionary
    項目（Variant）給 `ByRef x As Object` 參數是**編譯錯誤「ByRef 引數型態不符」**，lint 抓不到、COM `Run` 會卡在
    VBE 對話框且把 `EnableEvents` 留在 False——物件參數一律 `ByVal`。
  - **曆年 2026 窗口（2026-10-04，使用者「E 要準備進入 2026 的 Q3」）**：表格固定 12 欄、**結尾永遠是「今年的曆年 Q4」**
  （`PadCalendarYear`，`Year(Date)*4+3`，明年自動滾動）。季度依**期末日落在哪個曆年季**歸位（MU 5/28→CY26Q2、約 9/3→CY26Q3），
  新增一列 **Calendar qtr**（`CY26Q2`）。尚未公布的季度補**「pending」佔位欄**：標籤接續下一個 FY 編號（`NextLbl`：FY2026Q3→Q4→FY2027Q1）、
  期末日估算（上一欄＋3 個月並夾進該曆年季，顯示 `~2026-08-28`）、Filed 為 `-`、Form 為 `pending`，數字全 `-`、股價刻意留空；
  最舊的欄位掉出視窗。`m_real` ＝真實欄數（真實欄一律在前），**LAST FILED／`ProjectNext` 一律用 `m_real`，不可用 `m_n`**。
  **下次財報日已過期**（Yahoo 回傳過去日期，例 MU 9/30 顯示 DAYS −1）：該日挪到 LAST CALL、NEXT 改為推估（US＝+91 天、TW＝法定期限），狀態 PROJECTED。
  ⚠️ **新一季的數字要等 10-K／10-Q 進 SEC 才有**（MU 9/30 公布的 FQ4 要等 10-K，通常 10 月下旬）；`LagNote` 只在「最新申報在 submissions
  卻沒有 companyfacts 數字」時於來源註記提示（SEC 落後），**「改讀 10-Q/10-K 全文 XBRL」的備援尚未做**。實測 MU（FY2024Q2…FY2027Q1）、2330（2024Q1…2026Q4）皆通過。
- **LT Debt 科目換名（2026-10-04）**：MU 自 FY2026Q2 起不再申報 `LongTermDebt`，只剩 `LongTermDebtAndCapitalLeaseObligations`
  （含融資租賃，口徑較寬），舊邏輯抓不到 → LT Debt 空 → EV、EV/EBITDA、EV/Sales、ROIC 最新兩季全空。已把它加為第三層 gap-fill
  （`shared-vba/modSECData.bas` 與 `SEC-Filing-Fetcher/modSEC.bas` 兩處，後者另有兩個 `mapLongTermDebt`），RR4 與 SECFilingFetcher 兩本活頁簿都已注入。
  MU 補上後 EV/EBITDA 25.24／28.68、ROIC 16.78%／26.75%（FY2026Q2／Q3）。⚠️ SECFilingFetcher.xlsm **沒有** `modSECData`（它用自己的 `modSEC`），
  所以 `sync-shared-vba.ps1` 對它是新增模組而非同步；舊季口徑不變（前兩個科目優先），但新季債務含融資租賃，可能與短期債務（`DebtCurrent`＝融資租賃流動部分）略有重疊。
- **估值河流圖 `EARN_RIVER`（2026-09-30，使用者「把這四個做成河流圖」）**：頁面最下方（美股在表格＋來源註記下、台股在月營收下），
    P/E、P/S、EV/EBITDA、EV/Sales（**Sales per Share 不畫**——它是元/股不是倍數）。**厚度不是倍數大小**：倍數不能相加，所以每個倍數各自轉成
    「圖上這些季度內 ≤ 當季值的比例」百分位（0–100）再堆疊，厚度＝相對自身歷史的貴賤；基線＝對稱中線（silhouette）。Excel 沒有原生河流圖，
    做法是**堆疊面積圖＋第一條隱形墊底系列** `(Tmax − T)/2`。**任一倍數缺值或 ≤0 的季度整季剔除**（百分位只用留下的季度；標題會註明剔除幾季），
    有效季度 <3 時不畫圖、改寫一行說明。堆疊由下而上 EV/Sales→EV/EBITDA→P/S→P/E，所以由上往下讀＝表格順序。最新一季層內標「名稱 P百分位」，另有圖例。
    數字放表格右側遠端 **BI 欄起**（`RIVER_DATA_COL`＝60，掛導覽列後 +1）：QTR｜BASE｜四層百分位｜四個原始倍數，可逐格核對。
    ⚠️ **圖表要在 `NavAdd` 之後才建**：導覽列插 4 列＋1 欄後，插入前建好的 series 參照**不會**跟著位移（實測 series 仍指向舊格、畫出錯位的圖），
    所以 `DrawMultipleRiver` 只寫資料區並記下幾何（`m_rv*`），`FinishPage` 在 `NavAdd` 之後呼叫 `BuildRiverChart` 用 `NavOffset/NavLeft` 換算實際位置。
    `DrawShell` 開頭會先刪掉舊 `ChartObjects`（`Cells.Clear` 不清浮動圖）。
    ⚠️ **台股會很稀疏**：台股 D&A 只有 Q1 有值→EV/EBITDA 其餘季度是空的→整季剔除後 3017 只剩 3 個 Q1（不連續）；
    美股虧損股（實測 PLUG）可能 0 季。這是「整季剔除」規則的直接後果；若要放寬可改成只剔除缺值的那一層（未做，等使用者決定）。
    實測 META 12 季完整、3017（台股）3 季、PLUG 0 季顯示說明列；已注入活頁簿並存檔（備份 `Portfolio\backup-pre-earnriver-20260930-2355.xlsm`、`…earnriver2-20260930-2358.xlsm`）。
    抓圖：`Chart.Export` 在此活頁簿仍寫出 0 位元組，改用 `ChartArea.Copy()` 後 `powershell -STA` 讀剪貼簿存 PNG（會覆蓋使用者剪貼簿）。
- **Valuation（VA）頁（2026-09-15）**：`modValuationPage.bas` ＋ **`RR4/valuation.py`**——不用技術分析、**不用 WACC**
  的 ROIC 相對估值頁（使用者決定拿掉 WACC，只留 ROIC：絕對門檻美股 10%／台股 8% 固定不調、自身歷史中位、
  tblGroups 族群分位三個相對基準）。**分工：Python 抓資料＋算數、VBA 只畫頁**——VBA 寫 `%TEMP%\rr4-valuation\request.json`
  （ticker／market／group／peers，非 ASCII 用 `\uXXXX` 逃逸），`WScript.Shell.Run` 隱藏視窗同步跑
  `python valuation.py --req … --out result.txt`，再用 ADODB.Stream 讀 UTF-8 的 tab 分隔區塊檔
  （`#META/#SUMMARY/#RELATIVE/#FAIR/#HISTORY/#PEERS/#THESIS/#LOG`，VBA 沒有 JSON 解析器所以刻意不用 JSON）。
  口徑照 `SEC-Filing-Fetcher/modValuation.bas`（IC＝總資產−流動負債、NOPAT＝營業利益×(1−有效稅率)，稅率超出 0–40% 退
  21%／20%），另並列 **ex-cash**（IC 扣現金與短投；低於 IC 的 10% 就標 n/a，否則會出現 487% 這種數字）與 **std**
  （IC 加回短期借款）兩口徑。流量用 **TTM**（同業表與合理價），歷史表同時列「單季 ×4」（Excel 欄位慣例）與滾動 TTM；
  ROIC 再拆 NOPAT 利潤率 × IC 週轉率，再投資率＝(capex−D&A)/NOPAT（不含營運資金）→ 內生成長。
  **同業＝tblGroups 裡含該代號的第一個族群**（TW 先於 US；GROUP 輸入格可覆寫——3017 目前會配到「02. 半導體 - IC設計」，
  那是 tblGroups 的內容不是程式判斷），只抓每家 TTM 一輪；EV＝市值＋有息負債＋租賃負債＋少數股權−現金與短投；
  EBIT 為負或 EV/EBIT ≥ 100 的同業列出但不進倍數帶與回歸。合理價＝族群 EV/EBIT P25/P50/P75 × EBIT TTM − 淨負債 ÷ 股數，
  本股 ROIC 分位 ≥75% 取 P75、<25% 取 P25、其餘 P50，安全邊際 ≥25% 才亮綠；同業回歸斜率為負時溢價欄留空並註記。
  頁尾直接產出 500 字 thesis 第 4–6 段文字。`VA_SCATTER` 散布圖（EV/EBIT vs ROIC，一檔一 series，本股橘、排除者空心、
  絕對門檻虛線）錨在 O 欄。事件碼 `RR4/SheetValuation_Code.txt`。
  - **資料來源與坑**：美股 SEC companyfacts（**UA 沿用 `modHttp.SEC_USER_AGENT` 那組，`www.sec.gov/files/company_tickers.json`
    對其他 UA 回 403**；10-Q 現金流量科目是 YTD，同一 start 日期的連續 end 逐段相減還原單季，Q4＝FY−前三季；股數 dei →
    `CommonStockSharesOutstanding` → 稀釋加權平均三段退階，GOOGL／META 只有後兩者；NVDA 的 capex 標的是
    `PaymentsToAcquireProductiveAssets` 不是 `…PropertyPlantAndEquipment`）。台股 MOPS t164sb01 iXBRL（cp950；TTM＝本年 YTD
    ＋去年全年−去年同期 YTD，季度用 3 個月 context、Q4＝FY−Q3 YTD；股數＝普通股股本÷10）。Yahoo 4xx 不重試（`.TW` 404 就換
    `.TWO`）。回應快取在 `RR4/.valuation-cache/`（MOPS 30 天、SEC 1 天、Yahoo 半天，已進 .gitignore），3017＋14 家同業首跑
    134 秒、快取後 7 秒。
  - 可離開 Excel 單獨測：`python RR4/valuation.py --ticker 3017 --market TW --peers 2421,6230 --out out.txt`。
  - **陸股同業（2026-09-25，使用者：7610 的鎢在台灣沒有直接同業，沿用報告做法用 600549／000657 量級對照）**：
    ① **tblGroups 可有 `Market = CN` 的族群**，代號用 Yahoo 格式（`600549.SS`、`000657.SZ`）；已建好「鎢（陸股參照）」兩檔。
    ② **GROUP 格支援逗號（全形／頓號也收）分隔多個族群，成員合併**（`PeerSpecs`：每個族群取「目標市場＋CN」的成員，其他市場的列不混入）；
    `MKT` 空白時取第一個非 CN 族群的市場。CN 代號**只能當同業、不能當目標**（`ShowValuation` 會擋）。
    ③ `valuation.py` 的請求 `peers` 改成 `"TICKER|MKT"` 字串（`parse_peer`；無後綴＝沿用目標市場，`.SS/.SZ/.SH` 一律 CN），`build()` 依各同業市場選 loader（TW／US／`load_cn`）。
    ④ **`load_cn` 走 Yahoo `fundamentals-timeseries`（要 cookie＋crumb）**：資產負債表取最新一季 `quarterly*`，**流量一律取 `trailing*`（TTM）**——
    實測 `quarterlyOperatingIncome` 等單季流量序列會缺季（例：缺 2025-09-30），四季加不起來，`trailing*` 沒這問題且含折舊攤提；`quarterlyEBIT` 反而完整但口徑是稅前＋利息。
    ⚠️ Yahoo 的 OperatingIncome 對陸企可高於稅前利益（廈門鎢業 TTM 營業利益 83.6 億 vs 稅前 63.7 億），所以 ROIC 只是粗略讀數；金額維持人民幣不換算，只有比率進倍數帶。
    債務用 `CurrentDebtAndCapitalLeaseObligation`／`LongTermDebtAndCapitalLeaseObligation`（已含租賃，`lease_total` 留空避免重複計）。
    ⑤ 頁面：同業表多 `CCY` 欄、CN 列註明「CN reference - rough comparison only」、區塊標題與合理價區塊下各一行提醒；**散布圖 CN 點用琥珀色菱形＋標籤 `(CN)`**。
    CN 同業**照樣進候選倍數帶／回歸／合理價**（使用者決定）——7610 實測：600549 EV/EBIT 11.4x、000657 29.9x、7610 42.0x，只有兩家樣本所以帶很窄，僅供量級參考。
    ⑥ `Sanner.RunGroupKeyword` 遇到 CN 族群會提示不支援、不掃描；RRG TW 頁本來只吃 Market=TW 不受影響；Company research 的 GROUP 下拉會列出 CN 族群。
    ⚠️ 實測時另一個 session 同時在改 `modBias.bas`（對數軸、一字鎖死標記）並注入同一本活頁簿，注入時把 `Attribute VB_Name` 行留在程式碼裡，讓整個專案編譯失敗（`Application.Run` 全部報「巨集可能無法使用」）——
    遇到時用 COM 刪掉該模組第一行的 Attribute 行即可；本次沒有動、也沒有 commit `modBias.bas`。
  - **MKT／GROUP 輸入格下拉（2026-09-25，使用者「我都會忘記有哪些族群」）**：`AddInputDropdowns`（`DrawShell` 內、`NavAdd` 之前）——MKT＝`US,TW`，
    GROUP＝`=GroupList`（`Sanner.RebuildGroupList` 每次重建頁面時先重寫，清單永遠等於 tblGroups 目前的全部族群名、原名原順序、不附成分股數）。
    `AlertStyle = xlValidAlertInformation`＋`ShowError = False`：清單外的手打值不擋。**Company research 的 GROUP 格本來就有同一個下拉**（`DrawCrHeader`），沒動。
    ⚠️ `DrawShell` 的 `ws.cells.Clear` 會把驗證一起清掉，所以下拉要在每次 DrawShell 內重加。實測：GroupList 96 筆、兩格驗證讀回正確。
- **`RR4/Sheet*_Code.txt`、`ThisWorkbook_Code.txt` 是工作表／活頁簿事件碼的唯一紀錄**
  （document module 不會匯出成 `.bas`），要手動貼進 VBE 或用 `CodeModule` 注入；RR4
  工作表的 code name 每本活頁簿不同，用分頁名稱「RR4」找。

- **HARD RULES 區塊（2026-10-05，`DrawRulesBlock`）**：RR4 頁持倉表下方：兩行 disclaimer 在 `lastDataRow+2/+3`（2026-10-05 由 +3/+4 上移一列，`DrawDisclaimer`），`+4` 空列，**單一列** `lastDataRow+5` 放 HARD RULES，`+6` 空列，再來是 WATCHLIST 標題（`RR4_WL_TITLE`＝58）；目前 8 檔＝disclaimer 53/54、空 55、規則 56、空 57。B 欄標題 `HARD RULES`（`RR4_ACCENT`），C 欄一個字串（Consolas 9、不合併、不換行、靠文字溢出），七條規則以 ` | ` 串接（仍是單一列、不換行）：1 單檔上限 ≤20% 權益｜2 主題上限（同供應鏈）≤40%｜5 贏後降級（累計損益創新高後 5 個交易日內新倉位上限減半）｜6 停損冷卻（單筆虧損 >1% 權益後 3 個交易日內不得買回同商品／類別）｜7 延伸限制（買進價高於 EMA13 達 8% 以上不買）｜8 預約單制（平日盤中不下新單，每週六一次寫好預約）｜9 券商限額（單日下單金額上限，向券商申請）。編號沿用使用者習慣（3、4 未列）；**8、9 是行為／券商端規則，沒有任何自動檢查**，只有規則 1 會依 WT% 變紅。2026-10-10 加入 8、9。
  **純靜態文字、無事件、無資料來源**，由 `RebuildPortfolioDashboard` 在 `DrawDisclaimer` 後呼叫重畫（UP 會清整頁，所以不需 read-before-clear）。唯一動態處：持倉表 WT% 最大值 >20% 時，規則 1 那段文字變紅（UP 時判斷，非即時）。規則列若超過 `RR4_WL_TITLE-2`（持倉 ≥10 檔）區塊會**自動略過**並在狀態列提示，不會蓋到 WATCHLIST／TO-DO；屆時得挪版面。中文以 `ChrW` 組字，.bas 維持 ASCII。備份 `Portfolio\backup-pre-rules-20261005-0022.xlsm`。

### COM 卡死時通知使用者並停手（2026-10-06 起，使用者規則）

**適用**：所有對 RR4 活頁簿的 COM 操作（注入 VBA、`Application.Run`、讀寫儲存格、存檔）。

**判定「卡死」**：`Application.Run`／COM 呼叫超過下列門檻仍無回應（隱藏 Excel 多半是停在看不見的
VBE 對話框：編譯錯誤、MsgBox、中斷模式）。

| 動作 | 門檻 |
|---|---|
| 一般（UP、`V!`、`VA!`、`E!`、注入、煙霧測試等） | 120 秒 |
| `RGE!` | 600 秒 |
| `RGT!` | 1000 秒 |
| `RGI!` | 2000 秒 |

**卡死時**：
1. **停手等使用者處理**——不重試、不強制結束 Excel、不再對該活頁簿下任何 COM 指令
   （強殺可能丟掉未存內容，見下方 2026-09-28 事故）。
2. **只在對話中明確通知**（使用者選的管道；不發 PushNotification），訊息包含：
   動作（跑了什麼）＋疑似原因（如疑似 VBE 對話框／編譯錯誤）＋建議處理（如到 Excel 按
   Esc／結束中斷模式、必要時由使用者決定是否重開）。
3. 如實說明活頁簿目前的存檔狀態與已有的備份路徑；沒備份就直接說沒有。

### RR4 頁被 UP 清空、存檔後才發現（2026-09-28 事故紀錄）

擴充 TO-DO 的 session 在活頁簿上跑 `UP`，`RebuildPortfolioDashboard` 先清空整張 RR4 頁、之後在
VBE 編譯／中斷模式卡住，**Excel 卻把清空狀態存了檔**（12:21），連 AutoRecover（`%APPDATA%\Microsoft\Excel\*.xlsb`，
12:22）也是空的，桌面 `Portfolio\` 底下沒有更早的備份。這就是「卡住」的真面目——症狀是 VBE 中斷，
但真正的傷害是頁面被清空。修法：強制結束 Excel → 重開 → 修好程式 → 再跑一次 UP（持倉表由 Transactions 重建，
不受影響）。**UP 是 read-before-clear，所以清空狀態下再跑 UP 只會重建預設、不會更糟。**
遺失的只有手打值：持倉表 **UPSIDE／DOWNSIDE**、TO-DO 清單、**T2／T3（InceptionDate／StartingCapital）**、
ticker panel 的代號／目標價、ARRANGE 碼；WATCHLIST 在 `tblWatch`、Library 在 `tblNotes`，不受影響。
**已救回**：用 `Portfolio\backup-pre-7610-earn-20260927.xlsm`（09-27 00:04）讀出 9 檔 UPSIDE／DOWNSIDE、ticker panel 代號（BE）、
TO-DO（BE Book Profit 9/28；CASH ReAllocate 10/9 是依本檔 09-27 遷移紀錄補的，備份裡沒有）寫回，P.TARGET／SWING RISK 與備份逐檔一致。
T2／T3 兩份都是空的（SUMMARY 的 INCEPTION／STARTING 由程式預設值 2026-08-01／600,000 產生），無需還原。若備份之後你又改過 UPSIDE／DOWNSIDE，需自行更新。
（若日後有更早或更晚的完整版本，可到 OneDrive 版本記錄下載，另存成別的檔案再讀。）

**教訓**：① 對活頁簿跑 `UP` 之前一律先 `SaveCopyAs` 備份（別只在改資料時才備份）；② 用 COM 跑完 UP 要用
`StatusBar` 與持倉列數把關再 `Save()`（見 [[rr4-excel-com-automation-gotchas]]）；③ **COM 對剛啟動的
Excel 第一次 `Workbooks.Open` 常回 `0x800A03EC`（訊息是「無法存取檔案」），實際檔案沒問題**——
關掉重開一個新實例重試 2–3 次即可，不要當成檔案壞掉或被鎖住。

### Library SOURCE 欄（2026-09-19）

**發現經過**：2026-09-19 用 COM 直接對桌面活頁簿的 `ThesisNotes!tblNotes` 加 11 筆新
筆記前，先用 COM 讀了一次表格結構，結果 `ListColumns.Count = 14`——比 repo 當時的
`RR4/modThesis.bas`（`NT_NCOL = 13`，`hdr` 陣列只有 13 個元素）多一欄，第 14 欄叫
**SOURCE**。這代表活頁簿在某次先前的 session 裡被直接改過（手動或其他管道）但沒有
回寫進 `.bas`／commit 進 repo——跟本檔開頭「Deployment topology」那幾條 repo/部署分
歧是同一種病，只是這次分歧在「repo 的 .bas 原始碼」與「活頁簿實際內容」之間，不是
在兩個部署之間。**改 `modThesis.bas`（尤其會動到欄數的地方：`NT_NCOL`、`hdr` 陣列、
`EnsureNotesSheet` 的遷移分支）前，先用 COM 讀一次活頁簿目前的真實 `ListColumns.Count`
與表頭，不要只信 repo 檔頭註解或欄位常數。**

**SOURCE 欄內容慣例**：放這筆筆記的來源引用。翻查既有列，多數是**本機檔案路徑**——
`Desktop\桌面\Bloomberg\*.pdf`（券商報告／新聞 PDF）或 repo 內研究報告路徑（如
`research/8021-analysis-2026q2/8021_FY2026Q2_Analysis.html`）；**沒有本機存檔時**（例如
筆記是從使用者貼上的 Substack／電子報文章整理而來），改填**純文字引用**——刊物名、
日期、標題，例如「Moontalk財經—宏觀&美股投資日誌 2026-08-06〈標題〉(Substack, Paid)」。
不是每筆都一定要有 SOURCE，但既然欄位存在就盡量填，方便日後回溯這筆筆記是從哪裡來的。

**已修復**：2026-09-19 當天把 `modThesis.bas` 補齊到 14 欄同步狀態——加了
`NT_SOURCE`／`NT_NCOL` 改 14、`hdr` 陣列補 `"SOURCE"`、`widths` 陣列補一個寬度、且
`EnsureNotesSheet` 新增一段「13 欄舊表→14 欄（補 SOURCE）」的自動遷移分支，跟既有
「8 欄舊表→13 欄（六層證據）」遷移模式一致（8 欄舊表會直接一次遷到 14 欄）。改完當場
用 COM `VBProject.VBComponents.Remove` + `Add` + `CodeModule.AddFromString` 注入回
桌面活頁簿（**不能用 VBE「Import File」選單**，見 [[vba-bas-ascii-only]]），再呼叫
`Application.Run("modThesis.BuildThesisLibrary")` 當場跑一次做煙霧測試，注入前後都
用 COM 讀 `ListColumns.Count`／`ListRows.Count` 核對過表格結構與 1,928 列資料都沒有
被動到。現在 repo 的 `.bas` 重新是活頁簿實際狀態的真正 source of truth。

**用 COM 直接對 `tblNotes` 加新筆記列的一般性做法（不改 VBA，只加資料時適用）**：
1. 用 `[Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")` 接上
   使用者已開啟的 Excel（活頁簿的 `FullName` 是 OneDrive 網址，不能用
   `Marshal.BindToMoniker` 開本機路徑），從 `.Workbooks` 依名稱找到目標活頁簿。
2. 先 `$wb.SaveCopyAs(<備份路徑>)` 做一次存檔點，再動資料。
3. **用 `ListObject.Resize()` 展開表格**（不要用 `ListRows.Add()`——大表對這張
   1,900+ 列的 `tblNotes` 實測會丟 COM 例外 0x800A03EC，見
   [[rr4-excel-com-automation-gotchas]]）：算出新的最後一列位址，
   `$lo.Resize($newRange)`，新增的列會是空白列。
4. 逐列用 `$lo.ListRows.Item(i).Range.Cells(1, colIdx).Value2 = [string]...` 寫入，
   **全程只寫字串**（含 CALL DATE，交給 Excel 依 `NumberFormat = "yyyy/mm/dd"` 自動轉
   成日期序號）——同一個 PowerShell session 裡先寫 String 再寫 Double／DateTime 型別
   會被 COM adapter 的型別快取搞到拋型別轉換錯誤，全寫字串可以完全避開。
5. 寫完後把最後一列 TARGET 格重新賦值一次（`Value2 = [string]$c.Text`，events 要
   開著），足以觸發 `ThesisNotesChange`（補齊預設值、重繪 Library view），最後
   `$wb.Save()`。
6. **中文內容一律放外部 UTF-8 JSON 檔**，用
   `[IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)` 讀入再 `ConvertFrom-Json`，
   **不要把中文字面量直接寫在 `.ps1` 檔裡**——BOM-less 的 `.ps1` 在 Windows
   PowerShell 5.1 會被當系統 ANSI 碼頁讀，中文字面量會整段亂碼。

### Bias 頁（B / B!，2026-09-23，`RR4/modBias.bas`）

使用者貼了一段自訂的標準化乖離指標公式（N1=20/N2=30/N3=55/N4=200 四條 EMA 乖離，
M=250 滾動歸一化，K=0.8 門檻），要移進 RR4 xlsm 開新分頁。經澄清後的實作範圍
**明顯窄於逐字翻譯原公式**，記錄在這裡避免之後誤以為漏做：

- **只留 2 條線**（N1=20 短 / N4=200 長，捨棄 N2/N3），**沒有二值訊號**——原本的
  UPCNT>=3/DNCNT>=2 四線交叉計數在只剩兩條線後沒有意義，使用者選擇「只用熱力圖顏色
  深淺看強弱」，不是重新發明一套兩線版訊號。
- **範圍是投組持倉＋WATCHLIST（去重），不是全市場掃描**——「查詢所有標的」原本聽起來
  像要掃台上市/上櫃/興櫃/美股全部，但那個量級（數千檔）比照 RRG Industry 頁是
  40-60 分鐘批次，使用者確認排除在外；改成即時查詢（跳進頁面或按 `B!` 才抓，不是常駐
  全市場資料）。
- **熱力圖只到投組規模**（B! 重建）：讀 `RR4` 頁持倉表（`RR4_POS_FIRST` 起、欄
  `RR4_LEFT+1`）與 `WATCHLIST`（`RR4_WL_FIRST..RR4_WL_LAST`），依短線 R1 由強到弱排序，
  顯示 TICKER/MKT/LAST/CHG%/R1/R4，R1、R4 兩欄套用 `PortfolioDashboard_v3.CorrHeatBg/Fg`
  （既有 -1..1 連續熱力色階，呼叫時除以 100 對應 R 的 -100..100 值域）。
- **單檔時序圖完全獨立、走自己的 TICKER 輸入格**（不併入熱力圖，符合使用者原話
  「只看單檔時序圖，不併入熱力圖總覽」）：畫 R1/R4 兩條線＋原公式的完整 5 條參考線
  （TOP 100／UPPER K·100／ZERO／LOWER -K·100／BOTTOM -100），原生 Excel `xlLine` 圖表，
  資料寫進隱藏欄位區塊（`CHART_DATA_COL`）供 `SeriesCollection.NewSeries` 指向。
- **價格來源直接重用既有的 `modvolatility.GetHistoricalData`**（Yahoo chart API，已處理
  裸台股數字碼 .TW/.TWO 回退），不是另寫一支——`RRG.bas` 的 `FetchOhlcv` 是 Private
  且回傳 OHLCV 全部欄位，用不上；`GetHistoricalData` 只要收盤價序列，介面剛好對上。
  抓回來後裁到最新 `NEED_BARS=500`（約 2 年，使用者原話「剛好夠用」）。EMA 用同一值
  當種子遞迴算，NEED_BARS 只比 N4+M_WIN=450 的門檻多一點緩衝，EMA200 在 M=250 視窗
  開始的時候還沒完全收斂——這是使用者已接受的取捨，不是 bug。
- **導覽列代碼 `B`**（分頁名 `Bias`），依 modNav 既有慣例掛 bar（第 1 列/A 欄留白，
  bar 在 2-4 列）；`NavSheetName`／`NavPageCode`／`RunNavCommand`（跳頁 + `B!` 重算）／
  `NavGoto` 未建置提示／`DrawNavRows` 兩顆 pages/acts 陣列都要同步加，缺一個就會出現
  「UNKNOWN CODE」或跳頁後找不到分頁。
- **注入時踩到一個純烏龍**：desktop 上有兩個 EXCEL.EXE 進程同時存在——一個是先前
  session 留下的孤兒（`Visible=False`、0 個活頁簿），另一個才是這次注入用
  `New-Object -ComObject Excel.Application` 開的、真正載入 RR4 活頁簿的實例。
  `[Runtime.InteropServices.Marshal]::GetActiveObject("Excel.Application")`
  在有多個 Excel 進程時**不保證接到哪一個**，那次接到孤兒、對著它跑
  `Application.Run('PortfolioDashboard_v3.RR4PositionCount')` 當然失敗（孤兒是空白
  活頁簿，巨集根本不存在），一度誤判成專案編譯失敗、對照
  [[rr4-excel-com-automation-gotchas]] 的「project-wide compile failure」症狀白緊張
  了一輪。**多實例情境下要接對的那個，繞過 `GetActiveObject` 用 ROT（Running Object
  Table）枚舉找活頁簿顯示名稱**（P/Invoke `IRunningObjectTable.EnumRunning` +
  `GetObject`，用活頁簿檔名字串比對 moniker 的 `GetDisplayName`）——OneDrive 同步的
  檔案在 ROT 裡的 moniker 就是它的 `https://d.docs.live.net/...` 網址，`BindToMoniker`
  對它一樣無效（跟既有 gotcha 一致），但 ROT 枚舉找得到，且能穩定鎖定正確的
  Excel.Application 實例，之後才順利跑通煙霧測試（13/14 檔熱力圖＋單檔 AAPL
  251 點時序圖）並存檔。

**v2（2026-09-24，使用者看過畫面截圖後的 6 項調整）**：
- **HOLDINGS／WATCHLIST 拆成兩張獨立表格**（`GatherPositions`／`GatherWatchlist` 取代
  原本合併去重的 `GatherUniverse`），各自獨立抓取、排序、渲染；同一檔同時在持倉與觀察
  清單都有（實測 AMAT）就兩邊各顯示一次，不特別去重——拆表本身就是使用者要的效果。
  `DrawOneTable` 回傳「下一張表的標題列號」讓第二張表接在第一張下面，中間空一列。
- **長線資料不足時不再整列 n/a，只有 R4 顯示 `-`**（`FetchAndCompute` 把 R1／R4 拆成
  兩個獨立門檻：R1 只要 `N1+M_WIN=270` 根交易日，R4 要 `N4+M_WIN=450`）——SNDK 這類
  近期波動大或資料窗口卡在門檻邊緣的標的，實測 R1 算得出來（20.6）但 R4 算不出來，
  現在整列照常顯示 TICKER/MKT/LAST/CHG%/R1，只有 R4 格顯示灰色 `-`。單檔時序圖同步
  比照：`ComputeOneLine` 換成通用函式（吃 `linePeriod` 參數，R1/R4 各呼叫一次），
  R4 不可用時圖表只畫 R1＋五條參考線，圖標題註明「ONLY - NOT ENOUGH HISTORY」。
- **圖表左界移到 I 欄**（`CHART_COL` 9→8，經過 bar 的 +1 欄位移後落在實際 I 欄），
  兩條主線寬度從 1.75pt 降到 1.25pt（五條參考線维持 0.75pt 不變）。
- **隱藏資料區塊（AE 欄起）補黑底**：原本 `ClearBiasChart` 用 `Range.Clear` 清格，
  會把儲存格格式重設回 Excel 預設（白底），使用者實測看到白色閃一下——改成
  `ClearContents` 保留格式再手動 `Interior.Color = RGB(0,0,0)`，圖表資料區一律黑底。
- **標題移除提示文字、全大寫**：`TICKER <GO> (chart only)` 的括號提示與旁邊那句
  「Any ticker + Enter...」說明整句都刪掉，`DrawOneTable` 的表格標題一律 `UCase()`。

**K 線＋成交量圖（2026-09-24，使用者要求「同區間段 K 線圖」）**：單檔查詢的兩張 R 圖**右側**各並排一組
K 線圖＋量柱圖（`DrawBiasKlines`／`DrawOneKline`／`DrawOneVolume`，圖名 `BIAS_K_R1/V_R1/K_R4/V_R4`）。
R1 SHORT 那組疊 EMA20＋short SELL/BUY 三角，R4 LONG 那組疊 EMA200＋long SELL/BUY 三角（顏色同 R 圖）；
範圍與 R 圖完全同一批 bar。**紅漲綠跌**。資料是另一次 Yahoo 抓取（`FetchBiasOhlcvRaw`，10y，O/H/L 依
adjclose/close 還原、成交量原始值，依日期對齊到 chart bars，缺日退回平 K＋量 0），資料塊放隱藏區（`KB_OFF`=13 起 12 欄；2026-09-25 起整塊在 ZA）。
- **蠟燭是「折線圖群組＋高低連線＋漲跌柱」**（原生股價圖底層就是這個），不是 `xlStockOHLC`：EMA 與訊號三角
  **必須放次座標軸群組**——高低連線會橫跨同群組所有系列、漲跌柱用群組第一與最後一個系列，同群組多塞系列會兩者都毀。
  次座標軸與主軸用同一組固定 min/max/MajorUnit（`NiceStep`），次軸刻度隱藏。影線顏色是單一灰（原生限制，無法依漲跌分色）。
- ⚠️ **`AxisGroup = xlSecondary` 會把系列線色重設成黑**（黑底上看不見），要在換群組**之後**重設 `Format.Line`。
- ⚠️ `TickLabels.NumberFormat` 條件格式**最多兩個條件**（`[>=1e6]…;[>=1e3]…;0` 可以，加第三個 `[>=1e9]` 會 1004 並卡住隱藏實例）。
- ⚠️ 設 `PlotArea.InsideLeft` 再設 `InsideWidth` 會把左緣推走——**先 Width 再 Left**，K 圖與量圖繪圖區才對得齊。
- 類別軸一律 `xlCategoryScale`（依 bar 序、無週末缺口）；K 圖隱藏日期軸標籤，日期只顯示在下方量圖。
- 實測 AAPL／2330（.TW 回退）／NBIS，六張圖皆有輸出，已注入活頁簿並存檔（備份 `backup-pre-kline-*.xlsm`）。
- **2026-09-25 兩項調整（使用者）**：① **K 棒改「紅漲白跌」、黑色 0.75pt 邊框**（漲＝RGB(220,60,60) 實心、跌＝純白實心，
  影線白色（**2026-09-25 稍晚：高低連線粗細 0.75→0.25pt**，兩張 K 線圖；⚠️ 在 96dpi 的匯出圖裡 0.25pt 與 0.75pt 都會被畫成 1 像素、逐像素比對完全相同，只有高 DPI 螢幕才看得出差別——要再細只能調暗影線顏色或改自建誤差線），量柱同紅／白＋黑框；圖表背景維持黑底所以黑框在黑底上幾乎看不見，靠填色區分）。邊框會吃掉細棒，所以漲跌柱
  `GapWidth` 由 60 降到 10。上一段寫的「紅漲綠跌／影線灰色」以本條為準（R 圖、RR4 頁其他地方仍是紅漲綠跌，只有 K 線圖與量圖改白跌）。
  ② **隱藏資料塊整塊搬到實體 ZA 欄起**（`CHART_DATA_COL` 30→676，加上導覽列 +1 欄位移＝第 677 欄 ZA，一路到 ZY 共 25 欄）；
  R 圖、K 線、量圖的資料一起搬。舊位置（實體 AE 起）由 `LEGACY_DATA_COL` 在每次 `ClearBiasChart` 時清空並恢復黑底。
  ZA 是第 677 欄，不是 702（702 是 ZZ）。

- **2026-09-25 K 線圖：對數價格軸＋一字鎖標記（使用者）**：兩張 K 線圖（R1／R4）的價格軸（主軸與隱藏次軸）改 `xlScaleLogarithmic`、底數 10，上下界＝資料 lo/hi 各留 4% 後取 10 的整數次方（`NiceStep`／`MajorUnit` 已刪）；量圖不動。代價：資料只跨不到一個數量級時 K 棒只佔軸的一部分（2330 落在 100–10000 的上段），要更貼合可改底數 2 或不取整。**一字鎖（high=low）的 K 棒零實體零影線、原本完全看不見**，資料塊多第 13 欄 `LOCK`（`KB_LAST` 24→25），次座標軸上一條只有白色短橫線標記（`xlMarkerStyleDash`）的系列，顏色不分漲跌停（使用者指定白線）；圖例最後一項 LOCK 刪掉。注入時 `AddFromString` 前要先剝掉 `.bas` 第一行 `Attribute VB_Name`，否則整個專案編譯失敗、所有 `Application.Run` 報「無法執行巨集」。

- **同日改版（使用者看截圖後）**：對數軸底數 10→**2**，下界＝不高於資料 lo 的「漂亮起始值」（1/1.25/1.5/2/2.5/3/4/5/6/7.5/8×10^k），上界＝起始值×2^k 剛好蓋住資料（實測 AAPL 150–600、2330 800–3200），刻度即 起始值×2^n；不再取 10 的整數次方（K 棒不再被壓扁）。K 線圖的 EMA 線寬 1.25→0.5pt、買賣三角形 7→4（`AddBiasMarkerSeries` 加了 `markerSize` 選填參數，乖離折線圖仍傳預設 7）、一字鎖白線 marker 7→3（約 1 像素）。**後續：marker 再縮到 2（Excel 允許的最小值，`MarkerSize` 下限 2）。** 原生方案（零高度漲柱靠邊框畫線）行不通：邊框被設成黑色所以看不見，而漲跌柱邊框屬整個群組、改成可見色會讓所有 K 棒多一圈邊——使用者不接受改邊框，所以保留 LOCK dash 系列。

- **GROUP <GO>（2026-09-25，使用者「加上觀看群組乖離功能」）**：Bias 頁 TICKER 格右邊多一個 **GROUP <GO>** 輸入格（合併 3 欄、下拉＝`GroupList`，即 tblGroups 全部 96 個族群含 CN；打字可部分比對，唯一符合才採用、多個符合會在狀態列列出候選）。選定後 `RunGroupQuery` 逐檔抓 Yahoo（同 `FetchAndCompute`，每檔約 1–2 秒）、畫成第三張表 **GROUP: 族群名**，接在 WATCHLIST 下方（起始列＝TICKER 欄最後有內容的列＋2，列號與筆數存在工作表層級隱藏名稱 `BIASGRPROW`／`BIASGRPN`），欄位同其他兩表（TICKER/MKT/LAST/CHG%/R1/R4，同一組熱力色階）外加 **NAME**（第 7 欄，寬 22，`Attach.GetCompanyName`；tblGroups 本身沒有公司名欄）。MKT 判斷：`.SS/.SZ`＝CN、`.TW` 或純數字＝TW、其餘 US；R4 資料不足照舊顯示 `-`。預設依 R1 由強到弱；**雙擊 CHG%／R1／R4 表頭＝排序**（同欄再雙擊反向，表頭尾巴 ▼／▲），**雙擊某檔代號＝把它填進 TICKER 並畫 K 線／乖離圖**（`BiasDoubleClick`）。排序是讀回工作表數值、不重抓。`B!` 重建會清掉群組表，但若 GROUP 格還有值會在最後自動重跑一次。Bias 工作表事件碼因此多了 `Worksheet_BeforeDoubleClick`（`EnsureSheetCode` 以字串 `BiasDoubleClick` 判斷是否已是新版，舊版會自動覆寫；紀錄在 `RR4/SheetBias_Code.txt`）。實測：測試設備（3 檔 TW）、鎢（陸股參照，2 檔 CN）正常出表，排序與雙擊代號→K 線圖皆通過。
- **連漲／連跌根數（2026-09-26，使用者要求）**：單檔 K 線圖（`BIAS_K_R1`／`BIAS_K_R4` 兩張）在連續同向的 K 棒上標**累計根數**——連漲畫在該棒**最高價上方**、連跌畫在**最低價下方**，**只標 ≥3 根**（`STREAK_MIN` 固定常數、沒有輸入格；第 1、2 根照算但不標，所以第一個看到的數字是 3）。白色粗體 7pt，做法是兩條只有資料標籤的次座標軸折線（`STREAK UP`／`STREAK DN`，無線無標記，同一組對數軸範圍，圖例項目已刪；隱藏資料塊多 4 欄、`KB_LAST` 25→29，`AddStreakLabels`）。**MODE <GO> 輸入格**（TICKER／GROUP 右邊，實際 G 欄，下拉 `CLOSE,RED`、預設 CLOSE、`B!` 重建會保留）決定「上漲」定義：CLOSE＝收盤>前一日收盤、RED＝收盤>開盤（紅 K）；平盤（相等）**兩個方向都中斷**。改 MODE 只重畫目前單檔圖（`BiasChange` 的 MODE 分支→`RefreshBiasQuery`），不動熱力表／群組表。計數在**完整 OHLC 歷史**上算完再切成圖上那段（`RefreshBiasQuery` 現在整段抓 `FetchBiasOhlc` 再切片），所以圖最左邊那根的連續數是對的。實測 AAPL（CLOSE 最長 7、RED 8，圖上標籤逐點與本地重算 0 差異）、2330（.TW 回退）、MODE 切 RED 後標籤數 70→79、左緣第 0 根 RED 模式顯示連跌 4（只算圖上那段會是 0）。

- **COMPARE <GO>／RANGE <GO>（2026-09-26，使用者「比較個股績效線圖，log2 座標」）**：Bias 頁輸入列多兩格——**COMPARE**（合併 H:N，逗號／全形逗號／空白分隔代號，認 `@PORT`＝RR4 持倉、`@WATCH`＝Watch 名單，上限 `CMP_MAX`=12）與 **RANGE**（下拉 3M/6M/1Y/2Y/3Y/YTD，預設 1Y）。改任一格就 `RunCompare`（`BiasChange` 分派；merged 格 `Target.CountLarge` 是 7，所以事件門檻改 `> CMP_SPAN`）、`B!` 重建時若 COMPARE 有值會一併重畫。**一張大圖多條線**（`BIAS_CMP`，錨在兩組 R／K 線圖正下方、寬同兩組合計 1532、高 520）：還原收盤（adjclose）各自原幣報酬，**起點歸一為 100**，**價格軸 log2**、界限錨在 100（…50/100/200/400…，一格＝翻倍或腰斬）、虛線標 100 基準；**依各檔最終報酬由高到低排序**，圖例寫成「代號 +xx.x%」，配色依輸入順序固定 12 色。日期＝各檔交易日聯集，休市的市場沿用前一收盤；區間內才上市的標的從自己第一根起算 100（起點與其他線不同）；起點錨＝各檔「區間起日當天或之前最後一根」中最晚的那個日期（YTD＝去年最後交易日）。資料塊放隱藏 ZA 側、`CMP_DATA_OFF`=31 欄後（K 線資料塊之後），`ClearCompare` 清 1000 列。價格走 `modvolatility.GetHistoricalData`（10y adjclose、裸台股碼自動試 .TW/.TWO），每檔約 1–2 秒。⚠️ 抓圖驗證：隱藏實例 `Chart.Export` 只寫 0 位元組，改 `xl.Visible=$true` 後 `Chart.ChartArea.Copy()` 再用 `System.Windows.Forms.Clipboard.GetImage()` 存 PNG 就看得到（2026-09-26 實測有效）。實測 12 檔 1Y／5 檔 YTD／@PORT 9 檔皆正確出圖。

### 現金股利收入（2026-09-26，使用者「股利收入無法被計算到」）

之前完全沒有股利的記錄管道，所以任何頁面都算不到。現在的做法（使用者逐題決定）：

- **記錄**：Transactions 頁一列一筆，**Action = `Dividend`**（`frmTransaction` 的 Action 下拉多了 Dividend）。Date＝入帳日、Ticker、
  **`Net_Amount`＝實收現金（該股原幣）**，Shares／Price／手續費／稅全 0，Sector／Strategy／Target／Beta 留空（避免覆蓋持倉的策略與 Beta）。
  表單選 Dividend 時 `Label7` 改成「Dividend cash」，**金額打在 Price 那格**、Shares 不用填、手續費稅自動清 0；只打數字代號（2330）會依
  Transactions 已有的寫法補成 `2330.TW`／`3374.TWO`（`ResolveDividendTicker`），從沒交易過的補 `.TW`。
  ⚠️ **表單存檔路徑我沒辦法在自動化下實測**（`Show` 是強制對話框、`btnSave_Click` 是 Private）——只驗證了編譯與資料列格式；
  第一次用請自己存一筆看看。
- **併入已實現損益（同一個數字）**：`Attach.CalculateRealizedPnL` 在 FIFO 迴圈裡把 Dividend 列另收成陣列（它們不進 FIFO，因為 `Shares > 0` 的門檻與
  `Select Case` 都不會處理它），迴圈後**依日期由舊到新寫在 Realized 表的交易列下面**（同一張連續的表）：TICKER／RET% `-`／PNL＝原幣金額／NET AMT／
  STRATEGY＝`DIVIDEND`（青色）／PNL(TWD)／DATE／BROKER。因為只是 Realized 表的多幾列，所以**所有加總 Realized PNL(TWD) 欄的地方自動含股利**：
  RR4 SUMMARY 已實現／總損益、HistoryLog D 欄（`RebuildRealizedHistory` 依日期累計）、`RealizedBefore`、RLPNL 折線圖、DAILY LOG 的 R.PNL。
  **美股股利依「當前 USD/TWD（RR4 頁 C6）」換算**，與美股交易的已實現損益同一套，所以匯率變動時股利的 TWD 數字也會跟著微動。
  DAILY LOG 的逐筆列表只列 BUY/SELL，**股利不會出現在今日交易清單**（但當天入帳的股利會算進 R.PNL）。
- **代號面板（Ticker panel）**：`TickerDividendNative(ticker)` 掃 Transactions 的 Dividend 列（依 `NormalizeTicker`，不分 broker）。**REALIZED PNL（row 16）＝交易已實現＋股利**
  （與 Realized 頁同口徑）、新增 **DIVIDENDS（row 19，`TI_BODY + 14`）**單獨顯示累計股利（無股利顯示 `—`）、**RETURN % 改成含股利**：
  `((現價−均價)×股數 + 股利) ÷ 成本`。LIFETIME EFF／VELOCITY 仍只算交易，不含股利。
- **配股（股票股利）刻意不處理**（會改股數與成本、牽涉三份 FIFO），只處理現金股利。
- **歷史漏記的股利**：由使用者提供清單（日期／代號／實收），再用 COM 一次寫進 Transactions 表尾——**FIFO 照列序、不照日期**，但股利不進 FIFO，所以位置不影響結果。
  **2026-09-26 已補**（備份 `backup-pre-divimport-20260926.xlsm`）：3017.TW 第 95 列 Net_Amount 19→**177**（使用者確認實收）；新增第 96–99 列美股股利（Action=Dividend、Broker 國泰世華）——AAPL 8/10 US$0.36、AMAT 8/20 US$0.37、MSFT 8/20 US$1.56、GOOGL 9/4 US$1.02，**皆為預扣 30% 後實收（每股股利×除息日持股×0.7 四捨五入到分）**，日期是**除息日**而非入帳日（Yahoo 沒有入帳日，只影響 HistoryLog 累計線歸屬日）。這次補登當下 VBE 在中斷模式、`Application.Run` 不能用，所以 Realized 頁要等下次 `UP` 才會出現 5 列 `DIVIDEND`。
- 實測（2026-09-26，測試列已刪）：加 2330.TW 8,500 與 AMAT 12.34 USD → Realized 表 `DIVIDEND` 兩列、PNL(TWD) 合計 +8,891.87（＝8,500＋12.34×31.756）、
  刪掉後回到原值 82,949.46；代號面板兩檔的 REALIZED／DIVIDENDS／RETURN % 皆正確。`RunSystemDebug` 的「Invalid Action」現在也認 DIVIDEND。
  副作用：測試時 `RefreshTickerInsight` 把面板的 TICKER 格改成了 AMAT。

### Watch 頁（W / W!，2026-09-25，`RR4/modWatch.bas`）

WATCHLIST 從 RR4 頁 7 格小表升級成完整工作表（使用者要求，連結 Library 與 Bias）。**資料在 `WatchData` 頁的 `tblWatch`**
（同 ThesisNotes 模式），**畫面 `Watch` 頁純粹是這張表的 render**，換排序／加名單不重抓，只有 `W!` 才抓價／Library／Bias。
- **欄位**：手打 TICKER｜STRATEGY｜ENTRY TGT｜ADDED（預設今天）；灰色快取欄由程式寫（LAST／NOTES／CALL／STATUS／MOAT／RISK／CAT／R1／R4／SIG／SIGDT）。
  新增：頁面上方 entry row（TICKER + ENTRY TGT 都填就送出，同代號＝更新）或在 WatchData 表下方直接打；刪除＝刪表格列。不限筆數。
  **刪除（2026-09-26，使用者「Watch 現在無法刪除」）**：每個資料列的**空白 A 欄有一個 ×**（`PaintDeleteHandles`，淡灰），**雙擊它 → Yes/No 確認（顯示代號與策略）→ 刪 `tblWatch` 該列 → 只重畫 Watch 頁**（`DeleteWatchRow`，不重抓價格與 Bias，其他名單的快取保留）；不留備份、不能復原（等同手動刪 WatchData 那一列，那個做法仍可用）。RR4 頁的 WATCHLIST 列表要等下一次 UP 才會更新（2026-09-27 起在第 58 列，純顯示，見 RR4 慣例「WATCHLIST 新版」，雙擊不再跳 Watch 頁）。⚠️ `BuildWatchPage` 是在**拆掉導覽列的狀態**（NavLeft＝0）畫列、`NavAdd` 才插入空白 A 欄，所以 × 由 `FinishPage` 在 NavAdd 之後補畫，排序／新增／刪除這些「已有導覽列」的重畫則在 `DrawWatchRows` 結尾補畫。實測：加 ZZTEST → 雙擊 × → 確認 → 表格回到 7 筆、頁面上的 ZZTEST 消失。
- **STRATEGY 篩選（2026-09-26，使用者「W - strategy 要可以篩選相同的策略」）**：**雙擊某列的 STRATEGY 格**＝只留策略**文字包含**該格內容的列（不分大小寫；點 `WAIT BIAS` 會連 `WAIT BIAS and VOLITILITY` 一起留、點後者只留它自己）。**不符合的列不隱藏，留在頁面上但整列變暗**（`DimRow`：黑底＋深灰字，熱力色與到價高亮一併去掉），符合的排前面、暗的排後面，兩組內各自維持目前排序；**× 刪除、TICKER→Library、Bias 格→Bias 對暗列照常可用**。表頭 STRATEGY 後面會加 `[篩選文字]`（橘字），**取消＝雙擊表頭 STRATEGY 或雙擊頁標題**；篩選文字存隱藏名稱 `WATCHFILTER`，**`W!` 會重設它**（`WATCHSORT` 排序不會）。篩選只影響 Watch 頁——`WatchTop`（RR4 摘要）呼叫 `OrderIdx` 不帶 `applyFilter`。實測（ETN／SNPS／CRWD 等 7 檔）：Grid 篩選、表頭取消、`WAIT BIAS` 包含比對、與 TICKER 排序併用、頁標題取消、`W!` 重設都通過。
- **依市場分段（2026-09-28，使用者「用市場別做區分」）**：Watch 頁上下兩段 **US／TW**（US 在上），各自一列標題（市場名＋同列的 LIBRARY／BIAS 群組標籤）＋一列自己的欄位表頭，兩段之間空一列；**某段沒有名單仍畫標題與表頭、表格留空**。市場判斷沿用 `IsTWName`（代號含 `.TW` 或純數字＝TW，其餘 US），沒有新增手打欄位、`tblWatch` 結構不變。**排序與 STRATEGY 篩選是全頁共用狀態**（`WATCHSORT`／`WATCHFILTER` 各只有一個），在任一段的表頭或 STRATEGY 格雙擊，兩段一起變、各段內部各自排；篩選時各段內符合的排前、其餘變暗排後。只改 Watch 頁，RR4 頁第 58 列起的 WATCHLIST 沒動。實作上 `PG_HDR`／`PG_FIRST` 的固定列位假設全拿掉：`DrawWatchRows` 從 `PG_GRP` 列起用 `DrawMarketSection` 逐段畫，**任何讀 Watch 頁列的程式一律用 `RowKind(ws, r, lc)`（回 title／hdr／data／blank）判斷，不要再寫死表頭列或「遇到空白就停」**——段落之間有空白列，`PaintDeleteHandles`、`WatchGoto`、雙擊分派都已改成掃到最後一列並只認 data。`ClearRows` 現在會把清除範圍的列高重設回 16（標題列 20，位置會隨名單數移動）。已注入活頁簿實跑 `W!`（9 檔＝US 8＋TW 1），並用 `WatchPageDoubleClick` 驗證：任一段表頭雙擊排序兩段同步、STRATEGY 篩選兩段同步、雙擊 TW 標題列無動作、頁標題清篩選、再點表頭清排序。備份 `Portfolio\backup-pre-watchmkt-20260928-1352.xlsm`。
- **STREAK 欄（2026-09-26）**：Bias 區塊最右（AGO 之後）多一欄 **STREAK**＝目前連漲(+n，紅)／連跌(−n，綠)根數，**任何長度都顯示**（沒有 ≥3 門檻，那是圖上的規則），無則灰色 `—`；定義跟 Bias 頁 **MODE 格**（`modBias.BiasStreakMode()`，讀不到就 CLOSE）。資料只在 `W!` 時算，跟 R1／R4／SIG 同一次抓取（`BiasSnapshot` 多一個選填 `ByRef streak`；CLOSE 模式直接用手上的收盤價，**RED 模式才多一次 Yahoo OHLC 抓取**），快取在 `tblWatch` 第 16 欄 `STREAK`——**舊的 15 欄表在 `EnsureWatchData` 裡原地補欄**（`ListColumns.Add`，資料不動）。所以**改 MODE 後 Watch 頁的數字要等下一次 `W!` 才會更新**（頁面只是快取的 render）。雙擊 STREAK 格＝跟其他 Bias 格一樣開 Bias 頁畫該檔。實測 7 檔：CLOSE 模式 SNPS +8／CRWD −2、RED 模式 AMAT +6／SNPS −1，切換前後 tblWatch 其他資料不變。
- **Library 欄**：`modThesis.LibrarySummaryMap`（一次掃 tblNotes，以去 .TW/.TWO 的代號為鍵，只算 TYPE=stock）→ 筆記數、最新 CALL DATE
  （>60 天灰、>120 天橘）、該日 STATUS、該日 MOAT/RISK/CATALYST 數。**Bias 欄**：`modBias.BiasSnapshot`（一次 Yahoo 抓取）→ R1／R4 與 Bias 表格同
  （HHV/LLV 線），訊號則是圖上三角形用的 rank+trend 線的最近一次 SELL/BUY（short／long）與日期、距今天數。兩者口徑不同是刻意的，各自對得上要連過去的那一頁。
- **雙擊**：表頭 TICKER／ADDED／DIST% ＝循環排序（升→降→關，`WATCHSORT`）；預設排序＝已到／低於目標價者優先，再依離目標近的排；
  TICKER 格 → Library（`LibraryOpenTicker` 填 QUERY 並重畫）；R1 以後的 Bias 格 → Bias 頁畫該檔（`BiasOpenTicker`）。
- **RR4 頁 WATCHLIST（⚠️ 2026-09-25 的 B26:E35 摘要版已過時；2026-09-27 起改為第 58 列起的全名單純顯示新版，B26:E35 清空，見 RR4 慣例「WATCHLIST 新版」）**：`ReadWatchlist` 呼叫 `WatchEnsure`＋`WatchTop`（同 W 頁排序），`RefreshWatchlistRow` 順手把現價寫回 tblWatch 的 LAST；
  （已過時）舊摘要列的雙擊跳 W 頁行為已於 2026-09-27 移除；原 entry row 留空。`WatchlistCommitEntry`／`WatchlistDeleteRow` 已刪。
  Bias 的 `GatherWatchlist`、Library 的 `@WATCH` 都改讀 `modWatch.WatchTickers()`，**不要再直接讀 RR4 頁的 WATCHLIST 儲存格**。
- **首次遷移**：`WatchEnsure`（在 UP 的 read-before-clear 位置或第一次 `W!`）建表並把 RR4 舊區塊 B29:D35 抄進去（ADDED＝當天）；實測 5 筆全數保留。
- 導覽列代碼 **W**（頁 `Watch`）、動作碼 **W!**，modNav 六處都已登記；分頁名刻意避開 `Sanner.ExportTopToWatchlist` 建的 `Watchlist` 頁。
  事件碼由 `EnsureSheetCode`／`WriteSheetCode` 寫入，紀錄在 `RR4/SheetWatch_Code.txt`、`SheetWatchData_Code.txt`。
- ⚠️ **`IsNumeric(Date)` 是 False**：從 `Range.Value` 讀回的日期欄（ADDED/CALL/SIGDT）用一般 `IsNumeric` 判斷會全被當成空值；`modWatch.NumOr0` 先判 `VarType = vbDate`。
- ⚠️ 用 COM 注入使用者已開的活頁簿時，若使用者目前前景視窗是別的活頁簿（例如「活頁簿1」），`Application.Run` 找不到巨集、看起來像整個專案編譯失敗——先 `$wb.Activate()`。
- 實測（測試複本＋活頁簿）：`W!`、加入 TSLA（entry row）、排序三段循環、雙擊 TICKER→Library、雙擊 R1→Bias、`WatchGoto`、在 WatchData 打小寫 nvda 自動轉大寫並補 ADDED、Library `@WATCH`（8 calls／109 notes）、完整 `UP` 後 RR4 摘要 5 筆正確。

### 融資（Margin Financing）功能（2026-10-16，`frmTransaction` + `Attach.bas` + `PortfolioDashboard_v3.bas`）

10 題澄清後的範圍：**只適用台股（TWD）**；自備款/利率/追繳門檻存成**預設值（自備 60%、
年息 6.45%、追繳維持率 130%），每筆可覆寫**；融資資料存在 Transactions 既有 14 欄之後
新增 5 欄；累積利息顯示在 RR4 頁；維持率顯示在 RR4 持倉表新增欄位；賣出還款金額顯示在
Realized 頁新增欄位。**刻意不動 `TickerInsight.BuildFIFOHistory`（代號面板）**——三份獨立
FIFO walker 裡只改了兩份（見下方）。

- **Transactions 新增 15–19 欄**（`Attach.TR_NCOL` 14→19）：15 IsMargin(`TRUE`/空白)、
  16 MarginSelfPct(0.6=60%)、17 MarginRate(0.0645=6.45%/yr)、
  18 MarginLoanAmt(股數×價格×(1−自備比例))、19 MarginCallRatio(1.3=130%)。只有
  `frmTransaction` 的 Buy+TWD+勾選融資 才寫真實值，其餘留空字串。`DrawTransactionsHeader`
  本來就不寫表頭文字（只上色），5 個新表頭文字是用 COM 手動打進工作表的一次性動作。
- **`frmTransaction` 第 5 組「融資」**（風險指標之後、Save/Close 之前；表單因此從
  520×440 長高到 520×500）：`chkMargin`（CheckBox，只有 Action=Buy 且 Currency=TWD 才
  `Enabled`，離開條件時強制取消勾選並鎖灰）、`txtMarginSelfPct`/`txtMarginRate`/
  `txtMarginCallRatio`（預設 60/6.45/130，勾選融資才解鎖）、`lblMarginLoanPreview`
  （唯讀即時預覽，比照 `lblNetPreview` 風格）。`UpdateMarginAvailability`／
  `UpdateMarginFieldsLock` 兩個新 Private Sub 掛在 `cmbAction_Change`／
  `cmbCurrency_Change`／`chkMargin_Click`。
- **FIFO 引擎擴充**（`Attach.CalculateRealizedPnL` 與 `PortfolioDashboard_v3.BuildPositions`
  兩份各自獨立擴充，不是共用函式——跟既有三份 FIFO walker 各自獨立的架構一致）：lot 的
  Array 字面量從 `(shares, costPerShare)` / `(lotDateSer, shares, cps)` 擴充成帶
  `isMargin, selfPct, rate, principal, callRatio` 的版本。SELL 迴圈依
  `fracSold = remaining / lotSh` 比例把本金/利息歸屬到這次賣出，剩餘 lot 的 `principal`
  乘上 `(1 − fracSold)` 留著給下一次賣出；利息＝`principal × rate × 持有天數 / 365`。
  `BuildPositions` 的 Transactions 讀取範圍從 `TrCol(...,14)` 延伸到 `TrCol(...,19)`。
- **RR4 持倉表 MAINT %（T 欄，`RR4_MAINT_COL=20`，`RR4_NCOL` 19→20）**：T/U 欄原本完全
  沒人用，插在這裡不用搬動 UPSIDE/DOWNSIDE/隱藏排序鍵。`= 該倉位市值 ÷ 還沒還清的融資
  本金 × 100`，沒有開放中的融資 lot 就留空（顯示 `-`）；<130%（`RR4_MARGIN_CALL_RATIO_
  DEFAULT`，純視覺門檻，不嘗試依各筆輸入的追繳維持率加權平均）變紅字。`CalcPositions`
  的 `posData` 因此從 16 欄擴成 17 欄（第 17 欄＝該 position 的剩餘融資本金），新增
  `Optional ByRef totalMarginInterest As Double` 參數（累加全投組未實現融資利息），
  `Optional` 是因為 `UpdatePortfolioVolatility`（`V!`）那個既有呼叫點不需要這個值、
  不用跟著改。
- **RR4 頁「累積融資利息」（row 25＝`RR4_TOP+21`）**：原本是真正的空白列（SUMMARY 最後
  一行在 row24、MARKET 儀表板從 row26 起），`DrawSummary` 多一個
  `Optional ByVal totalMarginInterest As Double` 參數，新增 `Public Function
  RR4MarginInterest()` 存取器（比照 `RR4NetExposure()`）。
- **Realized 頁 MARGIN REPAY（`REAL_MARGIN_COL=13`）**：接在 NOTES(12) 之後，**是算出來
  的、不是手打的**——跟 CAPTION(11) 不同，每次 `CalculateRealizedPnL` 都要清除重寫（NOTES
  本身完全不清，兩者分開清）。`PaintRealizedFrame` 的格線範圍本來就畫到 `cLoan+1`（NOTES
  右邊一欄），新欄位剛好落在這個既有範圍內，**不用改 `PaintRealizedFrame`**。
- ⚠️ **注入 `.bas` 檔前一定要剝掉第一行 `Attribute VB_Name = "..."`**（`vba-bas-ascii-only`
  那條舊 gotcha 這次又踩了一次）：這次用 `CodeModule.DeleteLines`+`AddFromString` 直接讀
  `[IO.File]::ReadAllText` 的原始內容整段塞回去，**忘了先濾掉這一行**，導致整個 VBA
  專案編譯失敗（`Application.Run` 任何巨集都報「巨集可能無法使用」），但本次**沒有卡住
  COM**（這次 `AddFromString` 本身正常返回，只是注入的內容是壞的）——用
  `$excel.Run("RR4PositionCount")` 之類的輕量唯讀巨集先做一次煙囪測試才發現；修法是重讀
  檔案、`-split` 成行陣列後判斷 `$lines[0] -like "Attribute VB_Name*"` 就跳過該行再
  `Join` 回字串重新注入，兩個模組都要分別處理（`frmTransaction_Code.txt` 不受影響，
  它本來就沒有這一行——只有完整匯出的 `.bas` 才有，表單的程式碼副本是手動另存的）。
- ⚠️ **`Workbook.Save()` 第一次回傳後 `.Saved` 仍是 `False`**：這次 `DisplayAlerts=True`
  時 `wb.Save()` 執行完 `.Saved` 卻還是 `False`（懷疑是相容性檢查之類的對話框被無聲擋
  掉，存檔沒有真的完成），**先把 `Application.DisplayAlerts` 設 `False` 再 `Save()`
  一次就正常**（`.Saved` 變 `True`），之後記得把 `DisplayAlerts` 改回 `True`，不要留著
  關閉狀態讓使用者之後的手動存檔也被影響。
- **實測**（COM 直接寫一列模擬 `frmTransaction` 會寫的融資 Buy，而非跑表單本身——表單
  的 UI 邏輯已用 `zzTestLoadTransactionForm` 單獨驗證過能正常載入）：ZZTEST.TW 融資 Buy
  1000 股@100、手續費 100、自備 60%/年利 6.45%/追繳 130%、30 天前成交 → `UP` 後
  NET EXPOS 100,100、MAINT% 250.25%、`RR4MarginInterest()` 212.05（＝40,000×6.45%×30/365，
  與手算一致）；再 Sell 500 股 → Realized 新增一列 MARGIN REPAY 20,106.03
  （＝20,000 本金歸屬＋106.03 利息歸屬，20,000＝40,000 的一半，20,106.03=20000*1.0645^(30/365)
  精確對上公式）、剩餘倉位 500 股 MAINT% 仍是 250.25%（比例不變，符合預期）、
  `RR4MarginInterest()` 降為 106.03（本金減半、利息同步減半）；刪除兩筆測試交易、
  再跑一次 `UP` 後 `RR4MarginInterest()` 歸零、`RR4PositionCount()` 回到 7（真實持倉）、
  ZZTEST.TW 確認不在持倉表——真實資料全程未被動到。備份
  `Portfolio\backup-pre-margin-20261016-1620.xlsm`。

### RR5 Warrant 移除（2026-10-18/19，`Compound RR5 Derivatives.xlsm`）

使用者決定把 RR5（衍生性商品追蹤：Futures／Options／曾有的 Warrant）裡的整個 **Warrant
資產家族**（`Call Warrant`／`Put Warrant`／`Bull Cert`／`Bear Cert` 四個類型全部，不是只拿掉
Call/Put Warrant）徹底移除——程式碼、表單、Dashboard 版面、既有歷史交易資料全部清乾淨。
10 題澄清後確認範圍；過程中發現 **Transactions 表當時 28 列全部是 Warrant 交易**（沒有任何
Futures/Options 資料）且其中 **3 筆是目前持有中的未平倉位**（未實現損益合計約 +5,622），
暫停並向使用者二次確認後，使用者明確回覆「已知情，仍然全部刪除（依照原決定)」，於是連同
這 3 筆未平倉位一起刪除，不做任何遷移或保留。

**刪除範圍**（逐檔）：
- `GreekCalculator.bas`：查證零呼叫點（孤立待用工具，跟 Options 的 Greeks 引擎
  `BS_Gamma`/`BS_Theta`/`BS_Vega` 無關），整檔 `git rm`。
- `RR5_Core.bas`：整支刪除 `Warrant_Delta`／`Debug_WarrantFetch`／`MarkWarrantStatus`／
  `ClearWarrantStatus`／`Setup_WarrantsGreeksColumns`／`Setup_WarrantGearingColumns`／
  `FetchTPExWarrantPrice`／`FetchWarrantName`／`Debug_WarrantName`／`FetchFinMindStockPrice`
  （名字沒有 Warrant 但已確認零呼叫點、因 Warrant 而生的死碼，見
  [[rr5-finmind-warrant-price-infeasible]]）；`RefreshGreeks`／`DailySnapshot`／
  `ExpiryAlert`／`Setup_CompactLayout_Config`／`RebuildPositionsFromTransactions`／
  `RealizeClosedTransactions`／`SortPositionKeys`／`FetchAllPrices`／`Debug_TPExPrices`
  各刪掉 Warrant 相關分支，其餘邏輯不動。**Conv_Ratio／Issuer（Transactions 第 24/25
  欄）刻意保留欄位結構、只是不再寫入**——比照 RR4 `P_Target` 欄的既有先例，物理刪欄會
  牽動多處泛用、連續欄位索引（`txns(r, 6)` 一路到 `(r, 25)`），風險高於效益。
- `RR5_Dashboard.bas`：整支刪除 `ScanScenarioWarrantsSection`；`FixWorksheetFormulas`／
  `Setup_CompactRowFormulas`／`Setup_CompactSubtotals`／`RefreshAnalysis`／
  `WritePositionMetrics` 各刪 Warrant 分支／range term；**Grand Total 從舊 row 41 搬到
  新 row 29**（緊接 Options 小計 row 27 之後）。
- `frmTransaction_Code.txt`（ADD 表單，authoritative）：`cmbType.List` 由 9 項縮成
  `Call, Put, Future, Equity, ETF`（衍生性在前、現股類在後）；刪 `WARRANT_TYPES` 常數、
  `UpdateConvRatioVisual` 函式與其呼叫點；`btnSave_Click` 刪 `isWarrant` 驗證區塊，
  `rowData(24)` 固定寫空字串；`AutoFillEntryGreeks` 的 `bsType` 判斷收斂成只剩
  Call/Put。
- `frmTransaction_Installer.bas`：移除 `lblConvRatio`／`txtConvRatio`／`lblConvRatioHint`
  三個控制項的建置程式碼。
- 工作表（COM 直接操作 `Compound RR5 Derivatives.xlsm`）：**RR5 頁**整段刪除 Warrant 區塊
  （banner/header/data rows 29–40、小計 row 39），Grand Total 公式／SUMMARY 列（B1/L1/N1/
  P1/D2/F2/J2/L2）手動改寫拿掉所有 `*31:*38`/`*39` range term 再刪列（**順序是先修公式再刪
  列**，避免刪列後公式變 `#REF!`）；順手把 row 31 殘留的「FOCUS: TAIFEX TX/MTX/TXO + Taiwan
  Warrants」備註文字改掉。**Transactions 表**整段 28 列 Warrant 歷史（含 3 筆未平倉位）用
  `.EntireRow.Delete()` 刪除（`.ClearContents()` 經測對這張表會丟 `0x800A03EC`，改用
  `.Value2 = ""` 或直接刪列）。**`_Config` 工作表**刪 `WRT_SEC_START`／`WRT_INST_COUNT`
  兩個鍵。
- `frmTransaction`（UserForm 元件）：舊元件整個移除，**改用直接 COM 操作重建**（不是走
  `frmTransaction_Installer.BuildFrmTransaction` 巨集）——因為活頁簿路徑是 OneDrive 雲端
  網址（`https://d.docs.live.net/...`），`Installer` 內部的 `InsertFormCode` 靠
  `Dir(ThisWorkbook.Path & "\...")` 找檔案，對雲端路徑的 `Dir()` 一律失敗。重建後用
  `VBComponent.Export()` 把 `.frm`/`.frx` 重新匯出覆蓋 repo 裡過期的副本（舊檔控制項名還是
  `txtRiskFree`，跟目前authoritative 的 `txtRiskFreeRate` 不一致，且仍是 9 選項含
  Warrant 的舊 `cmbType.List`）。
- 文件：`RR5_UserForm_Guide.md`／`TPEx_OpenAPI.md`／`TWSE_OpenAPI.md` 裡標成「RR5 常用」／
  「RR5 專用速查」且指向權證端點（`tpex_warrant*`／`t187ap37_L`／`t187ap42_L` 等）的段落已
  改為註明「RR5 已移除 Warrant，不再使用」或直接刪掉對應表格列；**TPEx/TWSE API 本身仍有
  這些端點，純粹保留供其他專案參考的表格列沒有動**，只改動宣稱跟 RR5 相關的那幾句。

⚠️ **新踩到的兩個坑（記錄在這裡，之後遇到同類情境可以直接查）**：
1. **對 OneDrive 雲端路徑的活頁簿，新增 UserForm 元件後立刻改名會失敗**
   （`HRESULT 0x800A004B CTL_E_PATHFILEACCESSERROR`）——`VBComponents.Add(3)` 新增的
   UserForm 需要配套的 `.frx` 二進位資源，對雲端路徑第一次嘗試解析/建立會失敗。**修法：
   先 `wb.Save()`（存兩次、中間留一點間隔）再重試改名**，第二次就會成功。
2. **`Range.ClearContents()` 透過 COM 晚期繫結對某些範圍會丟 `HRESULT 0x800A03EC`**，
   即使只是單一儲存格；改用 `.Value2 = ""` 繞過。若要完全清乾淨（`.Value2=""` 會留下
   零長度字串，讓 `End(xlUp)` 仍判定該列有內容），改用 `.EntireRow.Delete()` 整列刪除。

**COM 卡死偵測坑**：注入 `.bas` 檔前忘了剝掉第一行 `Attribute VB_Name = "..."`
（又是同一個老坑，見 [[vba-bas-ascii-only]]）這次**沒有卡住 COM**（`AddFromString` 正常
返回），只是注入內容本身是壞的——整個 VBA 專案編譯失敗，`Application.Run` 任何巨集都報
「巨集可能無法使用」。用一個輕量唯讀巨集（如 `FetchTWSEClose`）先做煙囪測試才發現；修法
是重讀原始檔、`-split` 成行陣列、濾掉 `Attribute VB_Name*` 那一行再重新 `Join`／注入。

**跑帶 `MsgBox` 收尾的巨集時的 COM 處理**：`RebuildPositionsFromTransactions`
收尾一律跳 `MsgBox`（成功或「Transactions sheet has no data.」），直接 `Application.Run`
會卡住等人為點擊。做法：`Run` 放到背景執行、等幾秒後用
`[Microsoft.VisualBasic.Interaction]::AppActivate(...)` 啟用視窗再 `WScript.Shell.SendKeys("{ENTER}")`
送出確認鍵，之後再讀回執行結果。**套用測試資料驗證完後要手動清理殘留**：測試用的
Call Option 測試列（2454 Call 900）跑完 `RebuildPositionsFromTransactions` 後，因為
Sub 在「Transactions 無資料」時提早 `Exit Sub`（不會重新清空／重畫各區塊），所以刪掉
測試列後 RR5 頁上舊的測試倉位列**不會自動消失**，要手動依 `RebuildPositionsFromTransactions`
Step 2 用的同一組 Options 輸入欄（`Array(1,2,3,4,6,7,8,9,10,11,12,13,14,15,19,20,21,22,23,24,28)`，
`ClearContents` rows 19–26）清掉；`DailySnapshot` 也會在測試期間多寫一列今天的
HistoryLog 快照（MV=0 的假資料），一併手動刪除該列才算乾淨復原。

**實測驗證**：① 刪除前先 `SaveCopyAs` 備份
（`Portfolio\backup-pre-rmwarrant-20261018-2311.xlsm`）；② 注入
`RR5_Core`/`RR5_Dashboard`（CombinedPerf 這次整個刪除，見下一節）後用
`RR5_Core.FetchTWSEClose("2330")` 做煙囪測試，回傳 `2420` 確認編譯正常；③ 重建
`frmTransaction` 後用暫時性測試模組載入／卸載表單，確認 `cmbType.List` 恰好是
`Call|Put|Future|Equity|ETF` 五項、無 Warrant/Cert；④ Transactions 表清空後插入一筆合成
Call Option 測試列再跑 `RebuildPositionsFromTransactions`，確認 `Fut=0 Opt=1` 正確寫入
RR5 頁 Options 區塊（row 19：`2454 Call 900`），證明 Warrant 分支刪除沒有破壞 Futures/
Options 既有邏輯；⑤ 清除測試資料並重跑一次，確認 RR5 頁／HistoryLog／Realized／
`_Config` 全部回到空倉位的乾淨狀態；⑥ 全 repo `grep -i "warrant\|權證"`複查，RR5 資料夾
裡剩下的全部是刻意保留的日期化註解或 TPEx/TWSE API 的客觀端點說明，沒有任何活程式碼
引用。

### CombinedPerf / CPLog 移除（2026-10-19）

使用者在 Warrant 移除任務進行到一半時，追加指示「CPLOG and combined Pef 也可以刪除」——
把整個 **CombinedPerf 功能**（合併 RR4+RR5 損益總覽的 `CombinedPerf` 工作表、歷史逐日記錄
的 `CPLog` 工作表、兩者的圖表、以及 `CombinedPerf.bas` 整個模組）全部移除，不保留備份外
的任何副本。10 題（分兩輪各 4+4+2）澄清後確認：① 整個功能全刪（不是只拆工作表、保留
模組）；② CPLog 歷史資料（從 RR4 HistoryLog 匯入的 RL PnL 逐日記錄）直接刪除，不另存
CSV；③ `CombinedPerf.bas` `git rm` 整檔刪除（比照 `GreekCalculator.bas` 的做法）；④ 這次
刪除跟進行中的 Warrant 移除任務合併在同一輪做完再存檔；⑤ `RR5_Core.bas` 裡
`RebuildPositionsFromTransactions` 的「Step 6: Refresh combined RR4+RR5 performance
sheet + CPLog」呼叫點（`Application.Run "CombinedPerf.RefreshCombinedPerf"`）與完工
MsgBox 裡的「CombinedPerf + CPLog row」提示文字一併刪除、後續沒有編號需要重排（Step 6
本來就是最後一步）；⑥ 檢查過 RR4/RR5 其他工作表上沒有任何按鈕/圖形的 `OnAction` 指向
CombinedPerf 巨集，RR4 的 `.bas` 原始碼（source of truth）裡也完全沒有呼叫 RR5
CombinedPerf 的程式碼——跨 repo 沒有要清的東西。

**刪除做法**：COM 直接 `Worksheets.Item("CombinedPerf").Delete()` 與
`Worksheets.Item("CPLog").Delete()`（`DisplayAlerts=False` 跳過確認對話框）；
`VBProject.VBComponents.Remove` 移除 `CombinedPerf` 模組；`RR5_Core.bas` 刪掉 Step 6
整段並重新注入；`git rm RR5/CombinedPerf.bas`（該檔案當時已有 Warrant 移除階段留下的
本地修改，用 `git rm -f` 強制刪除）。刪除順序是**先刪工作表與模組，再重新注入
`RR5_Core.bas`、再存檔**——如果反過來先存檔會讓活頁簿處於「`RR5_Core` 還在呼叫已不存在
模組」的中間態（雖然 `On Error Resume Next` 包著不會真的炸，但狀態不乾淨）。

**實測驗證**：① 刪除前活頁簿已有 Warrant 任務的備份點，沒有另開新備份（使用者同意合併
在同一輪）；② 刪完兩張工作表後跑 `CombinedPerf` 模組移除前最後一次
`Application.Run "CombinedPerf.BuildCombinedPerf"` 已失去意義（模組已被刪），改用
直接檢查工作表清單確認兩頁都不在了；③ 重新注入 `RR5_Core.bas` 後再跑一次
`FetchTWSEClose` 煙囪測試、再跑 `RebuildPositionsFromTransactions`（空 Transactions 表，
走「no data」MsgBox 分支，正常退出不報錯，代表 Step 6 移除沒有破壞 Sub 的其餘流程）；
④ 存檔確認 `.Saved = True`。

⚠️ **注意：本節記錄的「跑 BuildCombinedPerf／RefreshAllCombined 重建版面與數字」等中間
步驟是在使用者追加「CombinedPerf 也可以刪除」指示之前執行的**（當時的計畫還是只做
Warrant 移除、CombinedPerf 只是因為 Warrants 小計被拿掉需要重算版面）——那些版面重建
結果已經被本節的「整個功能刪除」取代，CombinedPerf／CPLog 現在在活頁簿裡完全不存在。

### RR5 導覽列（R5 / T 跳頁 + UP 動作碼，2026-10-20，`RR5/modNav.bas`）

比照 RR4 的 modNav 慣例，給 RR5 加上「輸入代碼＋Enter 跳頁」——範圍只有 **RR5 主頁（代碼
`R5`）與 Transactions（代碼 `T`）**，沿用 RR4 的版面慣例（每頁留空第 1 列／A 欄，bar 佔
2–4 列，指令格 **C2**，RR4_ACCENT／RR4_INPUT_BG／RR4_INPUT_FG／RR4_LINE 同一組 RGB 值
原樣搬過來，改名 `RR5_ACCENT` 等）。動作碼只做了 **`UP`**（呼叫既有的
`RR5_Core.RebuildPositionsFromTransactions`，RR5 這邊沒有像 RR4 那麼多子頁面，不需要
V!/HC!/RG! 那一整組）。

**跟 RR4 最大的不同：RR5 完全沒有 `TrCol()/TrHdrRow()` 那層欄位轉換包裝**，Transactions
與 RR5 主頁的讀寫全部是裸座標（`wsT.Cells(i, 6)`、`wsR.Cells(row, 9)`、`wsR.Range("B1")`…），
插入空白列/欄會讓這些座標全部指錯格。不是重做一次 RR4 當年的遷移（加一層 Col()/HdrRow()
包裝函式），而是**直接在原有座標上加 `modNav.NavOffset(ws)`／`modNav.NavLeft(ws)`**——
`RR5_Core.bas`／`RR5_Dashboard.bas` 兩個檔逐一檢查過全部 `wsR.`／`wsT.` 存取點（分別
99／79 處命中），分三類處理：
① **迴圈變數列（`row`／`i`／`futRow`／`optRow`）本身不用加**——只要迴圈的起點是從
`_Config`（`FUT_SEC_START`／`OPT_SEC_START`）或字面常數（`futRow = 7`、`For i = 19 To 26`、
`sections = Array(Array(7,14,"fut"), Array(19,26,"opt"))` 這類「錨點」）取得時才加一次
`+ NavOffset(wsR)`，迴圈內部沿用該變數的地方完全不用動；
② **欄引數是逐欄寫死的（`Cells(row, 9)` 的 `9`）全部要加 `+ NavLeft(ws)`**——這是真正佔
大宗的部分（兩個檔加起來約 90 處欄位引數），因為 RR5 每個欄位都是獨立字面數字，不像列
還能集中在少數錨點；
③ **絕對位址字串（`Range("B1")`、`Range("D1")`、`row3Lbl`/`row4Lbl` 裡的 "A3"/"C3" 等）
一律補 `.Offset(NavOffset(ws), NavLeft(ws))`**。`txns = wsT.Range("A2:X" & lastRow).Value`
這種「讀整塊到陣列」的呼叫只有**起點**（"A2"）要校正，`txns(r, N)` 這種事後對陣列的索引
**完全不用動**（陣列本身就是從校正過的起點開始、天生 1-based，跟它在工作表上原來第幾欄
無關）。`FixWorksheetFormulas`／`Setup_CompactRowFormulas`／`Setup_CompactSubtotals` 三個
一次性版面初始化 Sub（寫死 formula 文字裡的 `N7:N14` 之類字串）**刻意完全沒動**——它們不
在平常的 UP／DashboardRefresh 呼叫鏈上，而且 Excel 對「已經寫在格子上的公式」insert 列/欄
時會自動校正參照，所以沒有重跑的風險；真正需要小心的是以後**若有人手動重跑這三個 Sub**，
寫出來的 formula 文字仍是舊座標字串，屆時需要另外處理（已知限制，未修）。

**ThisWorkbook 原本完全沒有事件程式碼**（`CountOfLines = 0`，RR5_Core.bas 裡那段
「PASTE THE FOLLOWING INTO ThisWorkbook MODULE」的 Workbook_Open／BeforeClose 建議從未
真的貼進去）——新增的只有一個 `Workbook_SheetChange`，比對 `Target.Address(False, False)`
是否等於 `modNav.NavCmdCell(ws)` 再轉給 `RunNavCommand`，沒有動到既有（其實是不存在的）
任何事件。

**實測**（COM 直接操作已開啟的活頁簿；備份 `Portfolio\backup-pre-rr5nav-20261020.xlsm`）：
① 跳頁兩個方向（RR5→Transactions、Transactions→RR5）打代碼都正確、指令格打完自動清空；
② 插入空白列/欄後，Excel 原生把 `N7:N14`／`Q19:Q26` 等公式參照自動校正成 `O11:O18`／
`R23:R30`（列 +4＝NAV_ROWS 3＋留白列 1、欄 +1），GRAND TOTAL 公式 `=N15+Q27` 也正確變成
`=O19+R31`；③ 寫一筆合成 Call Option 測試交易（2454 Call 900）進 Transactions 後呼叫
`UP`，新倉位精確落在位移後的正確座標（row 23＝19+4）、`PosCount` 公式（位移後在 Q5）讀到
1；④ 刪除測試交易、清空對應欄位、再跑一次 `UP`（Transactions 已空，正確命中「no data」
guard：`lastRow(5) < 2+NavOffset(4)=6`，證明這個邊界判斷的位移算式本身是對的）；⑤ 用
`UP` 動作碼（打在指令格、非直接 Application.Run）驗證完整的 Workbook_SheetChange 分派
路徑；⑥ 全程用 `RR4/lint-vba.py` 檢查過三個檔案都過。真實持倉／交易資料本來就是空的
（Warrant 移除當時已清空，尚未有新交易），全程沒有真實財務資料被動到。
⚠️ **COM 踩到的坑**：`Range.ClearContents()` 晚期繫結再次丟 `0x800A03EC`（同一個舊坑，
見 `rr5-excel-com-automation-gotchas` 類筆記），改用 `.Value2 = ""`；`RebuildPositionsFromTransactions`
收尾的 `MsgBox` 在 `Application.Visible = False` 時 `AppActivate` 找不到視窗（隱藏視窗的
模態對話框不會出現在可 AppActivate 的清單裡），要先把 `Application.Visible` 設回 `True`
才能用 `AppActivate("RR5 Rebuild")`＋`SendKeys` 關閉。

## Future and Option Comparison.xlsm（新活頁簿，2026-10-21 起記錄）

`C:\Users\ryan9\OneDrive\桌面\Portfolio\Future and Option Comparison.xlsm`——融資 vs 期貨
摩擦成本比較工具，不屬於 RR4/RR5 家族，是完全獨立的活頁簿。**VBA 原始碼只存在於活頁簿
本身**，repo 裡沒有對應 `.bas` 檔（跟 RR4/RR5 不同，這本沒有建立同步機制）；要讀/改程式碼
一律用 COM 直接連上已開啟的活頁簿（見下方「COM 連線訣竅」）。

**導覽列**：比照 RR4/RR5 的 `modNav` 慣例（NAV CMD、指令格、第 1 列/A 欄留白），三個頁面
代碼 **M**（融資vs期貨）／**P**（Portfolio彙總）／**F**（期限結構，動作碼 **FC!**＝重新抓取）。

**VBA 模組**：`modHttp`（`HttpPostForm`，WinHttp POST）、`modForwardCurve`（期貨期限結構，見下）、
`modNav`、`modUnify`、`modMargin`（融資頁）。

### 期限結構 Forward Curve 排版錯誤（2026-10-21，兩個獨立 bug 一次修掉）

使用者回報 F 頁期限結構表格文字重疊看不清楚（截圖：每格裡月份/價格/漲跌幅三行字擠在一起）。
依本檔「Mandatory pre-task clarification」規則先問滿 10 題確認活頁簿路徑／原始碼位置／
現況後，用 COM（ROT 枚舉＋**必須 `-STA`**，見下方訣竅）連上已開啟的活頁簿抓出 `modForwardCurve`
原始碼，發現**兩個各自獨立的 bug**，一次修完：

1. **排版重疊（使用者截圖回報的症狀）**：`RefreshOneProduct` 把月份/價格/漲跌幅三行文字塞進
   同一格（`vbLf` 分隔，`WrapText` 已是 `True`），但那幾列停在工作表預設列高（17pt，約只夠 1 行
   10pt 字），3 行文字因此視覺重疊。修法：`RefreshForwardCurve` 寫完資料後對整段資料列呼叫
   `EntireRow.AutoFit`，列高會依實際內容自動變成約 40pt（3 行）或縮回約 14pt（`ERROR/NO DATA`
   這種單行內容），不用猜一個固定值。
2. **即時抓取其實 0/5 成功（排版修好後才發現，F 頁顯示的是 seed data，從沒真正成功抓取過）**：
   `StripTags`（去除 HTML 標籤後清理文字）用 VBA 內建 `Trim()`，**只會去掉純空白字元
   (0x20)，不會去掉 tab/換行**。TAIFEX 回傳的月份欄是 `<td><div align="center">\n\t\t...202610
   </div></td>` 這種巢狀結構，標籤剝掉後殘留的開頭 `\n\t\t\t...` 不會被 `Trim()` 清掉，導致
   `Len(monthTxt) = 6 And IsNumeric(monthTxt)` 這個驗證**對每一列都失敗**，F 頁因此永遠顯示
   `ERROR/NO DATA`（跟 HTTP 抓取、正規表示式本身都無關——兩者單獨測試都正常，只有
   `StripTags` 清理這一步漏了 tab/換行）。修法：改用 `VBScript.RegExp` 的 `^[\s]+|[\s]+$`
   做二次替換，`\s` 涵蓋 tab/CR/LF，徹底清乾淨。
   ⚠️ **這類「同一個正規表示式在 PowerShell 測試正常、在 VBA 裡卻不正常」的情境要小心
   `.Trim()` 語意差異**：PowerShell 裡 `$str.Trim()` 呼叫的是 .NET `String.Trim()`（涵蓋所有
   空白字元），VBA 的 `Trim()` 只處理空格——用 PowerShell 單獨驗證一段邏輯「看起來沒問題」
   不代表搬進 VBA 也一樣，兩者對同一個方法名稱的行為並不等價。

**診斷手法**：用 COM 連上即時 Excel 時，`Debug.Print`／F8 單步這類互動式偵錯對隱藏或
背景視窗不可行，改用**臨時 Public 診斷函式**（`Application.Run` 呼叫、字串組出中間狀態
回傳）定位問題，一路從「HTML 長度/是否含關鍵字」→「regex 抓到幾個 `<tr>`」→「每個通過
門檻的列印出 cells(0)/(1)/(2) 原始內容」逐層縮小範圍，才抓到是 `cells(1)` 帶著殘留空白。
驗證完成後**診斷函式要整個刪除**，不要留在正式模組裡。

⚠️ **踩到的坑：`CodeModule.Find` 的 ByRef 參數用字面值呼叫會靜默失效**——VBA 的
`Find(Target, StartLine, StartColumn, EndLine, EndColumn)` 回傳的是 Boolean（找到與否），
真正的行號是透過 **ByRef** 寫回 `StartLine`/`EndLine` 參數；用 PowerShell 以字面整數呼叫
（`$cm.Find("...", 1, 1, -1, -1)`）時，ByRef 更新沒有变量可承接，拿到的 `$startLine` 其實是
回傳的 Boolean `True`（之後被當整數用，換算成 1）。結果 `DeleteLines($startLine, ...)` 刪掉的
是第 1 行（`Option Explicit`）而不是想刪的診斷函式，而且因為後續又 `AddFromString` 加了
一份同名診斷函式，造成**模組內兩個同名 `Public Function DiagTest`**——VBA 不允許同一模組內
重複宣告，整個專案因此編譯失敗，`Application.Run` 呼叫任何巨集都報「巨集可能無法使用」
（跟既有的「project-wide compile failure」症狀一致）。**修法不是去修 `Find`/`DeleteLines` 的
呼叫方式，而是直接放棄局部刪除**：每次要清掉診斷代碼時，用 `DeleteLines(1, CountOfLines)`
整個模組清空再 `AddFromString` 貼回已知乾淨的版本（本例是 scratchpad 裡維護的
`modForwardCurve.bas` 修正版），比在既有程式碼中間做局部增刪可靠得多。

### COM 連線訣竅（OneDrive 路徑 + 多實例，本活頁簿專用，其餘沿用既有 `rr4-excel-com-automation-gotchas`）

這本活頁簿存在 OneDrive（`FullName` 是 `https://d.docs.live.net/...`），一般 PowerShell
（預設 MTA）用 ROT 枚舉拿到的物件是「空殼」——`.Name` 讀得到，但 `.VBProject`／
`.Worksheets.Count`／`.FullName` 全部回傳 null/0/空字串，連 `.VBProject` 本身都是 `Nothing`。
**改用 `powershell.exe -STA` 開子行程執行同一段 ROT 枚舉程式碼就正常**（`ApartmentState`
印出來確實是 `STA`），`VBComponents.Count`、`CodeModule.Lines()` 全部讀取正常。這是比既有
筆記提到的「`GetActiveObject` 接到孤兒 Excel 進程」更根本的一層問題——即使用 ROT 枚舉抓對
了物件，MTA 執行緒對 Office 物件模型的某些集合屬性讀取依然會失敗，Office 要求呼叫端是 STA。
簡體：**之後任何對這本活頁簿（或其他 OneDrive 路徑活頁簿）的 COM 操作，一律包進
`powershell.exe -STA -NoProfile -File <script>.ps1` 子行程執行，不要直接在預設的互動式
PowerShell session 裡跑。**

### 導覽列改成跟 RR4 一模一樣（2026-10-21，使用者要求）

原本 M/P/F/S 四頁的 nav bar 是「每個按鈕各佔一格＋獨立標籤列」的樣式；改成**完全比照
`RR4/modNav.bas` 的 `DrawNavRows`**：row 2＝徽章（頁面代碼，橘底黑字）＋指令格（C2，不變）、
row 3＝**全部頁面代碼+名稱打包進同一個溢出儲存格**（`WriteCodeLine`，目前頁亮橘粗體、其他頁
調暗 60%）、row 4＝全部動作碼同樣打包（`F! FWDCURVE  IV! SOLVEIV  P! MARGINS  S! RECALC`，
固定青色 RGB(0,200,255)，沒有「目前」概念）。**拿掉原本 D2:G2 的「目前：頁面標題」文字**
（RR4 v4.4 之後也拿掉了，狀態一律只寫 Excel 下方 StatusBar）。`modUnify.DrawNavBar` 整支換掉，
新增 `WriteCodeLine`／`DimColor` 兩個輔助函式（從 `RR4/modNav.bas` 逐字搬過來，只是顏色常數
改呼叫 `cAccent()` 等既有函式而非 RR4 的獨立常數）；`cAccent`／`cBg`／`cInputBg`／`cInputFg`／
`cLine`／`cText` 六個色票函式從 `Private` 改 `Public`，供 `modOptionStrategy` 共用。
新增 `modUnify.RefreshNavBarOnly(ws, pageCode, pageTitle)`／`RefreshNavBarOnActiveSheet(pageCode)`
兩個獨立進入點，只重畫 nav bar（不碰 row 6 以下的內容），四頁都呼叫過一次確認樣式一致。

⚠️ **外部 COM 呼叫 `Application.Run` 時傳 Worksheet 物件當參數會丟 `0x800ADF09`**（VBA 端收到
`ws As Worksheet` 型別卻型別轉換失敗）：`RefreshNavBarOnly(ws, code, title)` 這種簽章從
PowerShell 呼叫一律失敗，改成 `RefreshNavBarOnActiveSheet(code)`（內部用 `ActiveSheet`）、
PowerShell 端先 `ws.Activate()` 再呼叫，只傳字串參數就正常。VBA 呼叫 VBA（如
`modOptionStrategy.BuildSheetLayout` 內部呼叫 `modUnify.RefreshNavBarOnly`）不受影響，
只有外部 COM 自動化呼叫才會踩到。

### 區塊標題改為非實心框線 + 補黑色留白（2026-10-21，使用者看截圖後要求）

使用者回報 S 頁有白色留白區塊、且「腳位表 Legs」「計算結果」「Portfolio Greeks」這類區塊
標題是整塊實心橘底，要求「其他處補黑色，且區塊標題不要整塊橘色，加上框線」，並指定四頁
（M/P/F/S）都要改。

- **區塊標題新樣式**：黑底（`cBg()`）＋橘色粗體文字（`cAccent()`）＋上下各一條橘色
  `xlMedium` 框線，取代原本整列實心橘底＋白字。改動點：`modOptionStrategy.DrawSectionHeader`
  （S 頁「腳位表 Legs」「計算結果」「Portfolio Greeks」三個區塊標題）、`modOptionStrategy.
  BuildSheetLayout` 的腳位表欄位表頭列（視覺上也是整塊橘底，一併改成同款）、`modUnify.
  StyleContent` 的 `isHeaderRow` 分支（M/P/F 三頁所有區塊標題共用這支函式，改一處四頁一起變）。
  四頁的大標題橫幅（如 S 頁 row 6「選擇權組合策略 Option Strategy Builder...」）本來就只是
  橘字黑底、沒有實心填色，不受影響、不用改。
- **補黑色**：`modUnify.DrawNavBar` 的 nav bar 固定把畫黑的範圍撐到至少 26 欄（讓打包的
  code line 溢出有地方可去），但 `StyleContent`／`modOptionStrategy.BuildSheetLayout` 原本
  畫內容區塊時只畫到自己的內容寬度（通常 <26 欄），bar 下方第 12～26 欄因此是沒畫過的白底
  ——這就是截圖裡的白色留白。兩處都改成把畫黑範圍的欄數跟著撐到 `max(自己的內容欄數, 26)`
  （`UnifyOneSheet` 新增 `paintLastCol` 變數、`modOptionStrategy.BuildSheetLayout` 同樣新增）。
  另外 S 頁是全新建立的工作表，從來沒有像 M/P/F 三頁在 `InsertContentGapRow` 那樣把 nav bar
  （結尾 row 4）與內容（起始 row 6）之間的 row 5 空白列填黑——新分頁預設是白底，這也是白色
  留白的一部分，`BuildSheetLayout` 補上跟 M/P/F 同款的 row 5 黑底＋6pt 列高。
- ⚠️ **意外發現並修復的既有問題**：第一次重跑 `modUnify.UnifyAllSheets` 時整個失敗，
  PowerShell 收到泛用的 `0x800ADF09`（跟上一節「外部傳 Worksheet 物件」那條錶面上長得一樣，
  但這次是零參數呼叫，不可能是同一個成因）。寫一個暫時性診斷 Sub 包 `On Error GoTo` 抓
  `Err.Number/Description` 後才找到真正原因：VBA 執行期錯誤 1004「很抱歉，我們找不到
  C:\...\0050_融資vs期貨_摩擦成本比較_backup_pre_unify_20261020-111933.xlsm」——`modUnify.
  StyleContent` 原本靠開啟這份「改版前備份」當唯讀參照，比對每一列的原始底色來判斷是不是
  區塊標題（因為一旦畫黑了就讀不出原本是不是橘色）。這份備份檔案已經從磁碟上消失（不是
  改名或搬移——`Portfolio` 資料夾裡完全沒有任何符合這個檔名或 pattern 的檔案），跟這次的
  樣式改動本身無關、是更早之前就不見的，只是這次重跑 `UnifyAllSheets` 才第一次踩到。
  **修法是整個拿掉對外部備份檔的依賴**：`StyleContent` 改成在畫黑之前，先掃一遍工作表自己
  目前每一列（B 欄）的底色/字色/粗體當「參照」存進陣列，再畫黑、再依陣列判斷每列是不是
  區塊標題——因為 M/P/F 三頁已經跑過至少一次舊版樣式（目前底色正是「橘底＝標題／黑底＝
  一般列」這組標記本身），用工作表自己當下的狀態當參照，跟用外部備份當參照是等效的，而且
  對「從來沒跑過」的全新頁面一樣有效（那時目前底色就是 Excel 原生的舊配色）。判斷規則因此
  多了一條：舊版實心橘底（`RGB(200,100,0)`）＝標題（相容舊的未重畫頁面），**或**黑底＋橘色
  粗體字（這次改完以後每次重畫留下的新標記）＝標題，兩者都覆蓋。`BackupPath()`／
  `FindOpenBackup()` 兩個函式與 `UnifyAllSheets`／`UnifyOneSheet`／`StyleContent` 的 `srcWs`
  參數整個刪除，三個 Sub 的呼叫鏈都簡化成不需要外部活頁簿。
- **實測**（COM 直接操作已開啟的活頁簿；S 頁先 `modOptionStrategy.RebuildLayout`、M/P/F 三頁
  再跑 `modUnify.UnifyAllSheets`，兩次都是獨立呼叫，`UnifyAllSheets` 結尾原本就會 `ThisWorkbook.
  Save`）：四頁所有原本實心橘底的標題列（M 頁 row13/14/41/42、P 頁 row13/14、F 頁 row10/18、
  S 頁 row16/17/34/40）逐一讀回 `Interior.Color=0`（黑）、`Font.Color=25800`（橘）、
  `Font.Bold=True`，且 row 的上下框線 `LineStyle=1`（`xlContinuous`）、`Color=25800`；黑底
  範圍確認延伸到第 20、26 欄（原本的白色留白處）；S 頁 row 5 確認黑底、列高 6.1pt。
  `wbObj.Saved = True`。備份／還原：沒有另開新的 `SaveCopyAs` 備份點（既有「backup_pre_unify」
  一份已確認遺失，這次改動本身是格式調整、不涉及任何手打資料，風險低），若日後需要還原
  樣式調整前的狀態，請自行從 OneDrive 版本記錄找回。

### 選擇權組合策略 Option Strategy Builder（S 頁 / S!＝重算 / IV!＝抓TXO市價反推IV，
2026-10-21，`modOptionStrategy`）

新增第 4 頁「選擇權策略」，long/short call/put 四種單腳組合＋call spread（Bull）/put spread
（Bear）兩種價差，腳位表不限腳數（目前 15 腳，表格式輸入：腳號/方向/類型/行使價/權利金/張數/
IV%/市價），到期損益圖（原生 Excel 折線圖，X 軸以 Spot ±20% 展開 41 點）＋Black-Scholes
Portfolio Greeks（Delta/Gamma/Vega/Theta）。

- **STRATEGY 下拉＝自動補腳位樣板**：C14 選 6 種內建策略之一，`Worksheet_Change` 觸發
  `ApplyStrategyTemplate`，只自動填方向/類型（Call Spread→Long Call 低K腳＋Short Call 高K腳，
  Put Spread→Long Put 高K腳＋Short Put 低K腳），行使價/權利金/張數/IV 永遠留給使用者自己打。
- **IV! 動作**：GET `https://www.taifex.com.tw/cht/3/optDailyMarketReport`（純 GET 就拿到當日
  全部 TXO 選擇權鏈，不需要 POST 參數，跟期貨頁不同），解析出 (到期月份,履約價,買賣權,
  最後成交價,結算價,買價,賣價) 後，依腳位表的 (TAIFEX契約代碼,行使價,類型) 找對應列，
  市價優先序＝結算價→最後成交價→(買價+賣價)/2，再用 Newton-Raphson（50 次疊代，vega 太小時
  退二分搜尋 [0.1%, 500%]）反推 IV 填回腳位表，不需要使用者自己去券商 app 查。
- **Black-Scholes 用 `Application.WorksheetFunction.NormSDist`**（不用自己刻常態分配函式），
  自己實作 `NormPdf`／`BSPrice`／`BSDelta`／`BSGamma`／`BSVegaRaw`／`BSThetaPerYear`。
- 實測：Long Call（Spot 46962／Strike 47000／IV 25.35%／30天／Rate 1.5%／點值50）Net Premium
  67000、Breakeven 48340、MaxProfit 正確標「無限」、Delta/Gamma/Vega/Theta 跟手算完全吻合；
  Call Spread（47000買/48000賣）Net Premium 22000、MaxProfit 28000、MaxLoss -22000、
  Breakeven 47440，跟 bull call spread 公式逐項精確對上。

⚠️ **VBA 的 `IIf()` 不是短路運算子，`Or`/`And` 也不是**——這是這次最花時間的坑，三次讓
Excel 真的跳出「型態不符合」的互動對話框（卡死，見下方「COM 卡死」小節）：

1. `IIf(IsNumeric(cells(8)), CDbl(cells(8)), 0)` 這種寫法，**兩個分支都會先求值**，TAIFEX
   回傳的未成交格子填 `"-"`，`CDbl("-")` 照樣被呼叫、直接丟 Runtime Error 13。測試時用乾淨的
   手造數字完全不會踩到，一換成真實的選擇權鏈（大量 `-` 佔位格）就必定爆炸。
2. `If Not IsNumeric(x) Or CDbl(x) <= 0 Then`——`Or` 一樣不短路，`IsNumeric` 為 False 時
   `CDbl(x)` 還是會跑。
3. **修法**：寫一個 `SafeCDbl(s, defaultVal)` 用真正的 `If/Then` 分支（不是布林運算式、
   不是 IIf），專案裡全部 9 處 `IIf(IsNumeric(...), CDbl(...), ...)` 與 2 處
   `Or CDbl(...)` 都換掉；唯一還留著的 `IIf` 是兩個分支都只讀變數、不含轉換呼叫的安全情境
   （如 `IIf(multRaw > 0, multRaw, 1)`）。
   **這個坑在 RR4 筆記裡其實早就記過一次**（[[vba-variant-empty-string-arithmetic-crash]]：
   「VBA And 不會短路」），但這次換成 IIf 包 CDbl 的變體又中了一次——以後看到
   `IIf(IsNumeric(...), CDbl/CLng/CInt(...), ...)` 這個樣式要直接當作地雷，一律改寫成
   `SafeCDbl`-style 的真分支。

**版面（絕對列號，不用 modNav.NavOffset()/NavLeft() 再疊加——NavOffset()=5／NavLeft()=1
已經直接體現在「內容從第 6 列開始、B 欄是標籤欄」這個事實裡，跟 modUnify.StyleContent 的
FIRST_ROW=6 同一套假設）**：⚠️ 2026-10-21 起已過時，整段 Row 15 起全部 +2，見下一節。
原始版面 Row 8–14 全域輸入（Spot/Rate/到期日/契約代碼/到期天數(公式)/
點值/STRATEGY）、Row 16–32 腳位表（16 標題、17 表頭、18–32 共 15 腳）、Row 34–38 計算結果
（淨權利金/MaxProfit/MaxLoss/Breakeven）、Row 40–44 Greeks、Row 46 起原生圖表錨點，隱藏
圖表來源資料放 T:U 欄（第 20/21 欄）第 6 列起 41 點。

### P 頁「七方案部位配置比較」TMF/QFF/G2F 欄位從未真正建好（2026-10-21，使用者回報「合併儲存格擠壓到其他位置」）

使用者截圖 Portfolio配置彙總（P）頁 section B「七方案部位配置比較」，回報某些欄位的填值
看起來不對；第一次追問以為是 #DIV/0!，使用者更正「不是DIV=0 是合併儲存格擠壓到其他的
位置」。

**根因**：這張表是**手刻的 Excel 公式**，完全不經過任何 VBA（`modMargin.bas` 只負責
`P!`＝抓保證金費率寫回 Section A 的輸入格，不建這張表的版面或公式）。表從原本「現股／
SRF／NYF」3 欄擴充成「現股／SRF／NYF／TMF／QFF／G2F」6 欄時，**後 3 欄（TMF/QFF/G2F）
的公式從來沒有真的補上**——rows 48–60（本金投入～保證金是否足夠）的 E:H 欄被直接合併成
一格，只顯示 NYF（E欄）的值橫跨過去，TMF/QFF/G2F 名下其實空無一物，不是公式算出錯誤
結果，是那三欄**從頭到尾沒有獨立存在過**。

**修法**：先 `SaveCopyAs` 備份（`Portfolio\backup-pre-sectionB-fix-20261021.xlsm`），
`Range.UnMerge` 拆開 E48:H60 這 13 列的合併，F/G/H 欄位套用 E欄既有格式（`Copy`+
`PasteSpecial(xlPasteFormats)`），再依「融資vs期貨摩擦成本」（M頁）與本頁 Section A
既有的對應輸入格，逐列補上 TMF/QFF/G2F 自己的公式：
- row50 契約口數：TMF/QFF/G2F**不像 SRF/NYF 用「本金×槓桿÷契約價值」反推口數**——這三個
  追蹤的標的本來就不是 0050（TMF=大盤、QFF=2330、G2F=富櫃200），P 頁 Section A 本來就有
  獨立的口數輸入格（`$C$33`／`$C$38`／`$C$43`，M 頁巢狀註解原文：「TMF/QFF/G2F追蹤的標的
  都不是0050本身...口數各自獨立輸入」），row50 直接讀這三格，不是公式反推。
- row51 曝險市值 = 口數 × M頁各自的契約價值（TMF `$C$128`／QFF `$C$164`／G2F `$C$100`）。
- row52/53 自有資金投入／維持保證金：TMF／G2F 用「口數 × 每口固定保證金」（P頁 Section A
  的 `$C$30`/`$C$32`/`$C$40`/`$C$42`），QFF 的保證金是**比例制不是固定金額**
  （2330現為級距1，原始13.5%／維持10.35%），改用「曝險市值 × 保證金率」（`$C$35`/`$C$37`）。
- row54/55/60（維持率／保證金使用率／保證金是否足夠）**都定義在「本金投入」之上，而
  TMF/QFF/G2F 沒有「本金投入」這個概念**（口數是獨立輸入，不是從本金槓桿反推）——這三列
  對 TMF/QFF/G2F 一律填 `"-"`，**比照現股（C欄）同樣因為沒有槓桿概念而填 `-` 的既有慣例**，
  不是留白也不是硬套一個沒意義的數字。
- row58 年化摩擦成本率：連去 M 頁各自區塊自己的「年化摩擦成本率」格——TMF `$C$148`、
  QFF `$C$185`、G2F `$C$120`。⚠️ **M 頁 B156 自己的註解文字寫的是「G2F見D80/D81、TMF見
  E100/E101」，這兩個列號是錯的／過期的**（可能是更早版本、後來插入列後忘記同步更新
  註解）——這次是直接讀 M 頁當下的實際列號（用 COM 逐列印出 B欄標籤＋C欄值核對），不是
  照抄那則註解，之後如果 M 頁又插入列，這裡也要跟著重新核對，不能只信那則舊註解。
- row59（若超過總本金）：三欄都是通用的 `IF(剩餘可動用資金<0,"資金不足","OK")`，沒有
  本金投入前提，TMF/QFF/G2F 正常套用。

⚠️ **這次又踩了一次「中文字面量直接寫在 .ps1 裡被系統 ANSI 碼頁讀成亂碼」的老坑**（
`.bas` 那邊的教訓見 [[vba-bas-ascii-only]]，這次是 **`.ps1` 裡的工作表名稱／備份路徑**
中了同一種病）：第一次嘗試時，`"融資vs期貨摩擦成本"`（跨工作表公式用的頁名）與
`SaveCopyAs` 的備份路徑裡的「桌面」兩個字，在 Windows PowerShell 5.1 讀取 BOM-less
`.ps1` 時被當系統 ANSI 碼頁誤解，導致：① 備份路徑整個錯誤、`SaveCopyAs` 對著一個不存在
的路徑執行、靜默「成功」訊息其實是假的（實際沒有備份到任何檔案）；② 6 處跨工作表公式
（row51、row58 的 F/G/H）因為公式字串裡的頁名亂碼而寫入失敗、丟 `0x800A03EC`。修法同樣
是把這些中文字面量**先寫進獨立的 UTF-8 文字檔**（`m_sheet_name.txt`、`backup_path.txt`），
`.ps1` 一律用 `[IO.File]::ReadAllText(path, [Text.Encoding]::UTF8)` 讀進來組字串，重跑
一次後備份與 6 處公式才真正成功。**教訓**：這條坑不是只有 `.bas` 檔會踩，任何要用
PowerShell COM 寫中文（工作表名稱、路徑、公式裡的跨表參照字串）都要比照辦理，純英文/
數字的 `.ps1`（像這次的程式邏輯本身）沒事，壞的永遠是裡面混進去的中文字面量。
- **實測**：TMF 口數1／曝險472000／自有資金35050／維持保證金26900／剩餘可動用414950／
  本金使用率0.0779／年化摩擦成本率0.0483（與 M 頁 C148 逐位元精確相符）；QFF 口數1／
  曝險244400／自有資金32994（=244400×0.135）／維持保證金25295.4（=244400×0.1035）／
  本金使用率0.07332／年化摩擦成本率0.09275（與 M 頁 C185 相符）；G2F 口數1／曝險922450／
  自有資金80000／維持保證金62000／本金使用率0.17778／年化摩擦成本率0.04830（與 M 頁 C120
  相符）。SRF/NYF 既有的 `#DIV/0!`（因為 Section A 的本金投入／自訂槓桿欄位使用者還沒填，
  `D48`/`E48`=0 造成 `D52/D48` 除以零）**刻意沒動**——使用者已明確澄清這次只是合併儲存格
  的問題，不是要修 DIV/0，那是另一個獨立、使用者尚未決定要不要處理的既有狀況。

### S 頁擴充：持股腳位 + TXO 點值快選 + 27 種策略樣板（2026-10-21，使用者貼期權策略總表要求擴充）

使用者貼了一張涵蓋約 25 種期權策略（看漲/看跌/收租/保護對沖/震盪區間/波動率六大類）的
參考圖，要求把這些加進 STRATEGY 下拉；追加指示 TXO=50 的點值也要能快選（⚠️ 2026-11-12：原本誤寫的 TMO＝NT$10 選擇權商品**不存在**，已全部移除；期交所只有 TXO 每點 50，微型台指的 NT$10 是「期貨」TMF）。10 題
澄清後定案：① Covered Call／Protected Put／Collar／Stock Repair 這 4 個需要「持股」的
策略**一起做，新增股票腳位**（不是只做純選擇權部分）；② Calendar Spread／Diagonal
Spread（需要兩個不同到期日）**跳過**，頁面仍是單一全域到期日；③ 下拉維持單一平坦清單、
不分類；④ Ratio Spread／Back Spread／Butterfly 這類非 1:1 張數的策略，樣板一樣**只填
方向/類型，張數留白**，不幫忙猜比例。

- **版面全部 +2 列**：新增 `ROW_STOCK_SHARES`＝15、`ROW_STOCK_COST`＝16（持股股數/成本，
  獨立輸入格，不佔用腳位表的 0–15 腳名額），`ROW_LEG_TITLE` 16→18、`ROW_LEG_HDR` 17→19、
  `ROW_LEG_FIRST` 18→20（`ROW_LEG_LAST`＝34）、`ROW_RESULT_TITLE` 34→36、`ROW_NETPREM`
  35→37…`ROW_GREEK_TITLE` 40→42…`ROW_CHART_ANCHOR` 46→48。股票腳**刻意不塞進腳位表**
  （腳位表只有 Call/Put 類型下拉，股票沒有行使價/IV 這些欄位，混進去語意不通），股數股息
  成本當全域輸入，RecalcStrategy 讀到非空股數+成本就視為「有持股」疊加進損益曲線與 Delta。
- **股票損益公式（使用者決定）**：`股數 × (標的價格 − 成本價)`，**不乘點值 mult**——mult
  是選擇權契約乘數的概念，股票天生乘數＝1；Delta 貢獻同理直接加股數（不乘 mult）。
- **點值 Multiplier 加下拉**：清單 `50`（TXO；工作表 S 頁的下拉目前仍殘留 `50,10`，待從活頁簿移除），跟其他下拉一樣
  `ShowError=False`，可以照打其他數字不受限。
- **STRATEGY 下拉改成 27 筆、不再用字面逗號清單**：Excel Data Validation 的
  `Formula1:="a,b,c"` 字面字串**上限 255 字元**，27 筆中英並列名稱遠遠超過。改成把清單寫進
  隱藏區塊（T100:T126，純選擇一個遠低於內容與圖表的空白列段）、Validation 指向這個
  Range（`=$T$100:$T$126`），不受 255 字元限制。原本 6 個策略名稱順手統一改成「英文
  (中文)」格式（如 `Bull Call Spread (牛市買權價差)`），與新 21 個策略同一套命名慣例。
  新增的 21 個樣板（純選擇權 15 個 + 需持股 4 個，另加 Bull Put Spread／Bear Call Spread
  兩個圖裡原有但先前漏問的常見價差，一併補齊成 27 筆完整清單）：Bear Call Spread、Bull Put
  Spread、Synthetic Long、Risk Reversal、Synthetic Short、Cash Secured Put、Covered
  Call(需持股)、Poor Man's Covered Call、Short Strangle、Protected Put(需持股)、
  Collar(需持股)、Stock Repair(需持股)、Iron Condor、Iron Butterfly、Butterfly、
  Broken Wing Butterfly、Jade Lizard、Straddle、Strangle、Ratio Spread、Back Spread。
  `NeedsStock()` 判斷哪 4 個要提醒使用者填持股欄位，`ApplyStrategyTemplate` 套用完会在
  狀態列附加「⚠ 此策略需搭配持股…」提示。
- **Wheel Strategy 刻意沒加進清單**（使用者決定）：本質是「賣Put→持股→賣Call→循環」的
  多階段流程，不是單一靜態部位，跟本頁「選一個樣板＝填好腳位」的模型不符。

⚠️ **這次新踩的三個坑**（都跟 2026-10-21 稍早才記錄的「IIf/Or/And 不短路」是同一類教訓，
但各自是獨立的新症狀，記錄以免下次又花時間重找）：

1. **27 筆陣列字面量用 `Array(a,b,c,...)` 加 `_` 換行接續會超過 VBA 的 24 行接續上限**，
   `CodeModule.AddFromString` 丟 `HRESULT 0x800A9D00「換行接續符號過多」`（不是語法錯誤，
   是行接續數量上限，lint-vba.py 抓不到）。修法：改成 `Dim a(0 To 26) As String` 逐一
   `a(n) = "..."` 賦值，不用 `_` 接續。
2. **`ReDim arr(1 To 0)` 對 User-Defined Type 陣列會在呼叫 `UBound()` 時丟 Runtime Error 9
   「陣列索引超出範圍」**——這是教科書常見的「宣告空陣列」寫法，對 `Long`/`String` 這類
   原生型別陣列通常沒事，但這次用隔離測試（獨立 throwaway 模組 `zzTempDiag`）實測確認對
   `Private Type LegData` 這種 UDT 陣列會炸，且不是在 `ReDim` 那行炸、是在之後第一次
   `UBound(arr)` 才炸。只有在「允許腳位表完全空白、靠持股撐住部位」這個新路徑開通後才第一次
   被走到（原本腳位表空白一律提早 `Exit Sub`，不會碰到後面所有用到 `UBound(legs)` 的程式碼）。
   修法：`ReadLegs` 改成**永遠回傳滿額 `(1 To LEG_COUNT)` 陣列**、實際筆數改用
   `ByRef legCount As Long` 傳出去，呼叫端全面把 `For L = 1 To UBound(legs)` 改成
   `For L = 1 To nLegs`，徹底不再對可能是空陣列的東西呼叫 `UBound`。
3. **這兩個新 bug 合起來讓 Excel 卡在一個肉眼看不到的執行期錯誤對話框上超過半小時**——
   期間 `Get-Process EXCEL` 的 `Responding` 仍顯示 `True`、`MainWindowTitle` 也只顯示
   正常的活頁簿名稱（不是 VBE 標題），因為對話框是**獨立的頂層視窗**、不反映在主視窗標題
   上，連續多次 `Application.Run` 全部回傳泛用的 `0x800ADF09`，一度誤判成「專案全域編譯
   失敗」而嘗試用 `CommandBars.FindControl(1,228).Execute()` 離開中斷模式（未解決問題，
   因為根本不是中斷模式，是卡在等人為點擊的錯誤對話框）。真正的解法是請使用者看一眼
   Excel 視窗本身（screenshot 截圖直接看到了「執行階段錯誤 '9'」對話框），點「結束(E)」。
   **教訓**：往後遇到「OS 層級 Responding=True 但 COM 呼叫持續失敗」的矛盾狀態，優先懷疑
   有個獨立視窗的錯誤對話框被主視窗蓋住或不在最前景，而不是假設專案編譯壞掉或 Excel 真的
   凍結——必要時直接請使用者看畫面比繼續用 COM 猜测快。
4. **對話框被關掉、錯誤修好、模組重新注入後，分頁畫面一度回到舊版面**（腳位表標題又出現在
   row 16 而非新版的 row 18，股票欄位消失）——成因未完全查明（懷疑是 debug 期間某次
   `Application.Run` 中斷導致 `BuildSheetLayout` 中途被取消執行，或是某個較早的測試腳本
   用了尚未套用最新修正的注入內容），但 `modOptionStrategy.RebuildLayout` 本來就是設計
   成「隨時可重跑，恢復成目前程式碼該有的樣子」的手動修復入口，重跑一次就恢復正常、資料
   沒有損失（腳位表資料本來就是測試用的空值）。**教訓**：改完版面常數後，除了注入模組，
   務必額外明確呼叫一次 `RebuildLayout` 並實際讀回儲存格內容核對（不要只憑模組編譯成功
   或先前某次的驗證結果去推斷目前畫面狀態）。
- **實測**（COM 操作已開啟的活頁簿，備份狀態：沒有另開新的 `SaveCopyAs`，上一節已說明
  "backup_pre_unify" 遺失、風險由使用者知情承擔）：Covered Call（1000 股@95＋空
  1000 口 Call@105 權利金3，mult=1）NetPrem −3000、MaxProfit 13000、MaxLoss −12000、
  Breakeven 92、Delta 1000，逐項手算吻合；純持股（1000 股@95，無任何選擇權腳）MaxProfit
  正確顯示「無限」、MaxLoss −15000、Breakeven 95、Delta 1000；全空（無腳無持股）正確回報
  失敗訊息而不崩潰；透過**真實的下拉儲存格事件路徑**（`Worksheet_Change` 觸發
  `ApplyStrategyTemplate`，不是外部 COM 直接傳中文字串參數——外部 `Application.Run` 傳
  含中文的字串引數在這本活頁簿會丟 `0x800ADF09`，是只在自動化測試時才會踩到的呼叫方式
  問題，不影響正常使用者操作）套用 Iron Condor（4 腳：Put 85/90 ＋ Call 110/115，權利金
  1/2/2/1，mult=50）NetPrem −100（淨收）、MaxProfit 100、MaxLoss −150、Breakeven
  88.00/112.00，與 iron condor 公式逐項精確對上。測試資料與全域輸入最後已清空並存檔。

#### S 頁區塊重疊修正（2026-10-22，使用者截圖回報）

**症狀**：第 15 腳（row 34）變粗體、上下有橘線，持股股數／成本（row 15–16）周圍也有橘色橫線；
圖表蓋在 Greeks 的 Theta 列上。**根因**：上一節把版面整體 +2 列後，`BuildSheetLayout` 開頭只
`ClearContents`，舊標題列（row 16/17/34）的框線、粗體、格式全部殘留到新版面的列上；圖表又只在
第一次建立時依錨點定位，之後版面位移就留在舊位置（row 46）。

**修法**（`modOptionStrategy`，只動 S 頁）：① `BuildSheetLayout` 改成先把 C8:C16（全域輸入＋持股）
與腳位表 B:K 的值存進陣列 → `ClearContents`＋`ClearFormats` → 重畫 → 關閉事件寫回值
（跳過 C12 的天數公式；寫回時必須 `EnableEvents=False`，否則 STRATEGY 格的 Change 會重套樣板蓋掉腳位）。
② `DrawPayoffChart` 每次都把圖表 `Left/Top` 貼回 `ROW_CHART_ANCHOR`（現為 row 48）。
**經驗**：之後只要改動任何 `ROW_*` 常數，重建後都要檢查舊列號的框線與圖表位置；用 COM 改
CodeModule 時行號會因先前的插入而位移，別用寫死行號，改掃描 `Private Sub …` 與鄰近文字定位。

### CFA 持有成本四項（2026-10-28，M 頁 H 區＋F 頁兩個新區塊）

使用者請我對照 CFA L1/L2 衍生性商品課綱找可加的功能，挑了前 4 項實作：① 年化隱含利率
② 含股利的 SRF/NYF 理論價 ③ 融資方案扣股利收入 ④ 轉倉報酬改帶正負號＋三情境。
備份 `Portfolio\backup-pre-cfa14-20261028.xlsm`（改動前）。

- **M 頁 H 區（row 207–237，接在資料來源第 16 點 B205 之後，沒有插入任何列）**：
  C209 Rf（預設 1.7%）、C210–C213 兩組 0050 股利／除息日（**估計值**：2027/01/21 1.0 元、
  2027/07/21 0.6 元，比照 2026 年實際配息，公告後要覆寫）、C214 持有期間內股利、C215 股利收入
  （扣進 C39）、C216–C217 近月合約理論價 F0＝(S0−PV股利)×(1＋Rf)^(C55/365)（C43、C70 改連
  C217，取代「期貨價＝現股價」）、row 221–226 五個商品的 6 期轉倉價差樣本（原本只寫在說明文字裡，
  現在是數字格）＋帶號平均／標準差／舊口徑平均絕對值／樂觀(−1SD)／基準／保守(+1SD)，
  row 231–236 三情境年化成本率。C62/C88/C114/C142/C178 改連 N222:N226（基準＝帶號平均）。
  ⚠️ **G2F 帶號平均是 −18 點，基準情境下轉倉是淨收益，年化成本率變成 −0.99%**；P 頁 H58 跟著變。
- **工作簿名稱**（給 VBA 讀，不要改名）：`CarryRf`、`DivAmt1/2`、`DivEx1/2`、`MarginRate`（→C24）。
  ⚠️ 原本想用 `Div1`，Excel 回 1004「名稱語法不正確」——**`DIV1` 本身就是合法的儲存格位址**
  （DIV 欄），三個字母＋數字的名稱都要避開。
- **F 頁（`modForwardCurve` 整支改寫）**：抓完曲線後 `WriteCarryBlocks` 在 row 27 起寫
  「年化隱含利率」（Yahoo 現貨 0050.TW／^TWII／2330.TW，(F/S)^(365/天數)−1；SRF/NYF 先扣
  期間內股利現值＝隱含融資利率，TMF/QFF 未扣＝r−q；G2F 抓不到現貨退回相對 M+0），row 35 起寫
  SRF/NYF 理論價 vs 市價。到期日＝每月第三個星期三（`ContractExpiry`，未處理假日順延）。
  說明第 5–7 點在 B23:B25。順手修掉 `Format(x, "+0.00")` 遇負數顯示成 `-+0.10%` 的 bug
  （改 `"+0.00;-0.00"`）。
  ⚠️ **`IsNumeric(日期)` 是 False**：讀除息日的 `NameVal` 第一版用 `.Value`，日期格整個被當成空值、
  股利完全沒扣到（202703 隱含利率 4.75%，修正後 7.29%）。讀可能是日期的格子一律用 `.Value2`。
- **B7／B27／B190 持有天數說明**：使用者決定 C26 維持 360 天，只把寫成 90 天的說明改成一致；
  B63/B89/B115/B143/B179/B196 的轉倉說明改寫成帶號口徑。
- **作法**：Excel 關閉狀態下用 `-STA` 隱藏實例開檔（`AutomationSecurity = 1`）、M 頁用一次性
  暫存模組 `zzCarryTmp` 建置後刪除、`modForwardCurve` 以 `DeleteLines(1, 全部)`＋`AddFromString`
  整支替換。2026-10-28 實跑：F 頁 5/5 成功；SRF 202611／202612 隱含融資利率約 4.9%（低於融資
  6.45%），202703 7.29%；融資方案總成本 6,149→2,949（扣股利 3,200）。

### CFA 第 5、6、10、11 項＋現有問題修正（2026-10-28 晚，`modRisk` 新模組、BT!／MT! 動作碼）

備份 `Portfolio\backup-pre-cfa5-11-20261028.xlsm`（改動前）。

- **⑤ 全額擔保比較**：M 頁 H 區 row 239–246（現股全額／融資／SRF／NYF：年化摩擦成本率、佔用資金比例、
  閒置現金收益率＝Rf×(1−佔用比例)、淨成本率）；P 頁 row 61 同概念（`CarryRf` 名稱，假設手上現金＝曝險市值）。
  2026-10-28 實算：現股全額 −1.21%（股利大於費用）、融資 0.69%、SRF 5.65%、NYF 4.30%。
- **⑩ Beta（P 頁 D 區 row 91–108）**：C100／C101 由 **`BT!`**（`modRisk.RefreshBetas`，Yahoo 近一年日報酬
  對 ^TWII 回歸）覆寫，C102 G2F 手動（預設 1）。row 96 大盤等值曝險、C97 合計（期貨 D:H）、C98 帳戶 Beta、
  C104 目標 Beta → C108 需調整 TMF 口數。**C 區壓力測試改吃 Beta**：C63 改成「大盤變動」、
  C72＝C97×C63、C75＝(C66−C68)/C97。實測 0050 β 1.017、2330 β 1.046（241 筆）。
- **⑥ 逐日結算重播（P 頁 E 區 row 110–241）**：**`MT!`**（`modRisk.RunMtmReplay`）讀 C111 起始日、C112 天數
  （≤120），抓 ^TWII 歷史，用 B 表目前部位（row 51）×Beta 逐日算損益；權益低於 C68 即追繳、補到 C67。
  維持保證金固定為目前金額（QFF 實際會隨契約價值變動，已註明簡化）。預設 2024/07/25 起 20 天（8/5 單日 −8.35%）。
- **⑪ 二項式（S 頁 row 74–97）**：寫在 `modOptionStrategy.DrawBinomialBlock`，由 `BuildSheetLayout` 呼叫，
  輸入 C75:C80 會像其他手打值一樣先存後寫回（**S 頁每次重建會清 row 6–130，新東西一定要放進這支程式**）。
  全部是工作表公式；一期（含避險比率 h）＋二期歐式／美式與提前履約旗標。
- **導覽列**：`modNav.RunNavCommand` 加 `BT!`、`MT!`；`modUnify.DrawNavBar` 的 acts 陣列加
  `BT! BETA  MT! MTMREPLAY`，四頁已重畫。`P!` 的 `FindLabelRow` 只掃 row 10–80，新區塊在 87 以後不會撞到。
- **現有問題**：S 頁清空測試殘留輸入；`ReadLegs` 遇到**沒填權利金的腳位**改成略過並提示（權利金 0 要明打 0）；
  `RecalcStrategy` 的損益圖範圍擴大到涵蓋所有行使價與持股成本；全區間損益 ≥0 時最大虧損顯示「無」。
  P C58 現股全額改為**不年化的一次性成本率**（B87 註明年化分攤值）；M B156 列號、B201 TMF 點位（改公式連 C124）、
  P B16／B23／B34／B39／B44／B80／B82／B84／B86 的過時位址與取整說明全部更新。
- ⚠️ **兩個這次踩的坑**：① Python `write_text` 在 Windows 會把已經是 `\r\n` 的換行再轉一次變 `\r\r\n`，
  注入後 VBA 續行符號斷掉、整個專案編譯失敗（`0x800A9C68`）；產生 `.bas` 一律 `write_bytes`，注入後核對
  `CountOfLines` 是否跟原檔相符。② PowerShell 自訂函式**不要取名 `R`**（內建別名 Invoke-History，別名優先於函式）。
  另外寫 `0050` 進儲存格要先設 `NumberFormat = "@"`，否則變成 50。
- ~~已知未修：S 頁損益兩平點是格點線性內插~~ → 2026-10-29 已修，見下一節。

### S 頁損益兩平點與最大損益改為精確解（2026-10-29）

備份 `Portfolio\backup-pre-breakeven-20261029.xlsm`。`modOptionStrategy.RecalcStrategy`：
- **到期損益是分段直線、轉折只在行使價**，所以改成在 0 與每個行使價求值（`PayoffAt`），段內直接解根；
  最高行使價以上用右側斜率（Call 腳 方向×張數×點值＋持股股數）外推，**落在圖表範圍外的損益兩平點也列出**。
  整段損益為 0 時顯示區間「a ~ b（整段損益為 0）」。
- **最大獲利／虧損**同樣用這些點：右側斜率 >0／<0 才顯示「無限」；左側到標的價格 0 為止（舊版把
  左端下降當成無限虧損，例如賣出賣權，現在顯示確切金額）。
- **圖表格點**＝41 個等距點＋每個行使價（`SortUnique` 排序去重），轉折不再被磨平；`DrawPayoffChart` 改吃點數參數。
- 驗證（暫存 VBA 模組實跑後刪除）：Long Put K22000@100 → 21,900；Butterfly 22000/22500×2/23000（淨付 120）
  → 22,120／22,880、最大獲利 19,000；Covered Call 1,000 股@95＋賣 105C@3 → 92、最大虧損 −92,000；
  Short Straddle 22500@200×2 → 22,100／22,900、最大虧損「無限」。測完清空，C13 點值改回使用者原本的 10
  （前一輪測試把它改成 50 沒還原）。
- ⚠️ **PowerShell COM 新坑**：同一個 session 裡**先把 `Range.Value2` 設成 `$null`，之後寫進去的數字也全變成空值、
  不報錯**（轉接層記住了 null 型別；C13 就是這樣被清掉）。在 S 頁這類需要「清空再填值」的測試，改用暫存 VBA
  模組在 Excel 裡做，或清空用 `ClearContents`。

### Yield 頁（Y / Y!，2026-09-30，`RR4/modYield.bas`）

美債殖利率、曲線利差、實質殖利率＋損益兩平通膨、信用利差 OAS、拍賣結果，一頁兩欄（左：殖利率／
利差／實質／曲線比較；右：OAS／拍賣）。導覽列代碼 **Y**（分頁 `Yield`）、動作碼 **Y!**（跳頁不重抓，
`modNav` 六處都已登記）。獨立、不連動 RR4 頁與其他模組；**不畫圖**（使用者決定）；字型 Consolas＋RR4 配色。
- **資料全由 VBA 抓**：FRED `fredgraph.csv`（DGS3MO/2/5/10/30、DFII5/10、BAMLC0A1CAAA/2CAA/3CA/0CM、BAMLH0A0HYM2）＋
  財政部 FiscalData `auctions_query`，3 年，存進隱藏分頁 `YieldData`（日期＋12 條原始序列＋5 欄衍生），頁面只放值
  （活頁簿是手動計算模式）。日期取 10Y 有資料的交易日，其餘序列缺值以前值補齊，所以 FRED 晚一天發布的序列
  變動可能顯示 0。整個 Y! 約 30–60 秒。
- ⚠️ **不要帶瀏覽器 User-Agent 打 FRED**：實測 WinHTTP 帶 Chrome UA 會卡到逾時（19 秒），不設 UA（預設）不到 1 秒就回。
  `HttpGetText` 因此刻意不設 User-Agent。
- ⚠️ **拍賣的再發行天期標籤是「剩餘年限」**（`9-Year 11-Month`、`29-Year 11-Month`、`19-Year 10-Month`），
  必須四捨五入回名義天期（`NormTerm`）才對得到 10Y/20Y/30Y 與 TIPS，否則每月最新一場都會被漏掉、
  「最新」停在上個月（桌面 xlsx 版第一版就是這樣，10 年期停在 8/12）。浮動利率債與 CMB 排除。
- **M7 公司債利差只是代理**：AAA/AA OAS（ICE BofA 指數），免費源沒有個別公司債每日報價。**尾差（tail）沒做**
  （需要 when-issued 殖利率，免費資料沒有），改看「較前次同券 bp」與 BTC 對 3 年平均的差值。
- 同一份資料的桌面版 `treasury-yield-dashboard.xlsx`（`projects/treasury-yield-dashboard/build.py`，Python 版、
  黑底 Calibri、含圖表）與這頁實測數字逐格一致。注入前備份 `Portfolio\backup-pre-yield-20260930.xlsm`。

### Peer Earnings（E2 / E2!，2026-09-26，`RR4/modEarn2.bas`）

Earnings 的**第二層「Industry Read」**：把一次財報 print 打成 7 項分數，再和同一個 SEGMENT
的所有成員排在一起看。**第一層 Earnings（E）頁一個字都沒動**；本頁 LAYER 列的 `1` **雙擊**
＝只切到 E 工作表（`NavGoto("E")`）：**不重算、不帶代號**（E 保留自己原本的代號，E→E2 也不帶），
回來打 `E2`；**E2 完全不呼叫 `modEarnings.*`**。分頁名 `Peer Earnings`，
導覽列代碼 `E2`（標籤 PEER EARN）、動作碼 `E2!`（modNav 六處都登記：NavSheetName、
NavPageCode、RunNavCommand 跳頁＋`E2!`、NavGoto 未建置提示、DrawNavRows 兩行、檔頭註解）。

**資料**：隱藏分頁 `EarnData`（要批次貼上先 Unhide）的 `tblEarn`，**一個代號一個季度一列**：
`TICKER｜REPORTED｜V1..V7｜HEADLINE｜PRINT_n READ_n QUOTE_n SOURCE_n（n=1..7，共 38 欄）`。
歷史永遠不覆寫（換季＝換 REPORTED 日期＝新的一列）。頁面是這張表的 render，頁面上打的字
一律當場寫回表（第一次寫入才建列；REPORTED 空白時用今天）。~~目前刻意是空的~~（已過時，見下方
2026-09-27 條目）——原設計是等使用者週二給 Bloomberg 共識／guidance 資料，程式本身不存任何範例資料。

**2026-09-27：已開始真的填資料**。寫入前用 COM 讀了一次活頁簿現況，發現 `tblEarn` 其實**已有 3 筆**
（GS／AXTI／7610）——不是空的，跟上一段「目前刻意是空的」的敘述已經分歧，推測是後續某次 modEarn2
版面調整（detail row 高度等）的實測資料忘了清（同一種「文件跟活頁簿分家」的病，見「Library SOURCE 欄」
一節）。這 3 筆先原封不動保留、沒有動。接著依「蒐集所有可以填入的公司」盤點結果（見同名 Artifact
清單），把**清單裡 7/7（可直接完整填）的 8 家——AAOI／AMAT／AMZN／BE／GLW／GOOGL／LITE／MATX**
逐一寫入，每家 38 欄全填（V1-V7＋HEADLINE＋7 項各自的 PRINT/READ/QUOTE/SOURCE），QUOTE 一律是從
Bloomberg 券商報告或 `research/` 報告原文逐字擷取（抓不到乾淨引句的寧可留空，不杜撰）；AMAT／GLW
兩家同時引用 Bloomberg＋research 兩個來源湊到 7/7，SOURCE 欄寫明 `combined: ...`。寫入方式沿用
「Library SOURCE 欄」那節的 COM 慣例：`ListObject.Resize()` 展開表格、逐格 `Value2` 寫字串
（含 REPORTED，交給 `NumberFormat="yyyy/mm/dd"` 自動轉日期）。寫完用 COM 把 TICKER 格依序打成
AMAT／GOOGL 觸發真正的 `Earn2DataChange`／`TickerChanged` 事件、`Range.CopyPicture` 截圖核對——
SEGMENT 自動配對（AMAT→Semiconductor Equipment & Materials、GOOGL→Internet Content & Information）、
tile 顏色、PEER MAP 圓環、GOOGL 的 Rev-guide/EPS-guide＝`Not guided`（灰色○、QUOTE 留空不報錯）都正確，
之後把 TICKER 格還原成原本的 GS。

**同日稍後：使用者授權把清單裡「6/7（僅缺 1 項）」與「5/7（僅缺共識，結構性缺口）」兩個分層
全部寫完**（3189／3711／DDOG 三家＋57 家 5/7 分層，共 60 家），採「多個背景代理平行擷取
＋我自己序列化寫入＋每寫完一家就存檔」的做法防止 session 額度中斷時遺失進度（小波次跑，
每波 3-4 個代理各扛 3-4 家）。缺項一律 V 值與該項 4 個細節欄位（PRINT/READ/QUOTE/SOURCE）
一起留白給使用者自己補，不猜測。**寫入前務必先比對 3 家舊列（GS／AXTI／7610）的代號，
避免重複——這次就真的漏掉了**：GS 同時在「5/7 分層」名單裡，寫入時沒排除，造成同代號
同季度（2026-07-14）出現兩列；發現後比對兩列內容，保留舊列（使用者原本填的版本其實比
這次代理查到的更完整——V1/V2 已有 Beat/Beat 與精確共識數字 $16.49B／$14.47，這次代理
反而因為找不到共識而留空），刪除新寫的那列（`ListRows.Delete`，刪除前用 COM 讀兩列全部
38 欄比對確認哪列該留）。AXTI／7610 因為分別屬於「已完成」與「3-4/7，本輪不在範圍」，
沒有重複問題。最終 `tblEarn` 共 **70 列**（3 舊，其中 1 列因重複被刪＋替換＝仍算原 3 家
＋67 新，8 家 7/7＋3 家原 6/7 補完＋56 家 5/7；GS 那列沿用舊資料未變動）。清單裡剩下的
「3-4/7 缺財測」「0-2/7 需重新找素材」兩個分層**刻意還沒寫**，使用者要自己逐一審核再決定，
不要看到這節就順手填滿。

**2026-10-06 補填半導體 15 家**（備份 `Portfolio\backup-pre-e2-semis-20261006.xlsm`，`tblEarn` 109→124 列）：
TSM／AVGO／ADI／ASX／MPWR／NXPI／UMC／CBRS／MCHP／CRDO／ON／GFS／TSEM／MTSI／SITM，各取最近一次已公布季。
TSM、ASX 是以既有 2330、3711 兩列為基礎另開新列（美股 ADR 代號，原列保留）。留白（V 與四欄全空）：
ADI V7、CRDO V6、CBRS V2／V6、MCHP V3、UMC V2、TSEM V6、SITM V6。共識數字多取自二手摘要
（MarketBeat／Zacks 等，非 Bloomberg），SOURCE 欄有標註；需人工覆核的判斷：CBRS V1=Miss（GAAP 營收對共識，口徑未確認）、
ASX V6 由 Neutral 改 Strong（取自 JPM 轉述，非管理層原話）、AVGO V3=Maintained、UMC V1/V3/V7、SITM V7 引句為非逐字摘要。
Bloomberg 資料夾與 research 對這批僅 TSM／ASX 有素材，其餘全由網路蒐集。

**2026-10-06 補 V1／V2（Revenue／EPS 對共識）**（備份 `Portfolio\backup-pre-e2-v1v2-20261006.xlsm`，沒有新增列）：
使用者指定**共識只能出自 moomoo／CNBC／Bloomberg**（bloomberg.com 與桌面 Bloomberg 資料夾；實際值可引用公司 IR／8-K），
門檻**營收 ±1%、EPS ±2% 內為 Inline**；範圍＝每個代號「最新一季」V1 或 V2 空白的列（較舊季度的空列不補），只寫 V1／V2 與
PRINT/READ/QUOTE/SOURCE_1、_2，已有 V 值的不覆寫。寫入 55 格（約 31 家有填）。CNBC／Bloomberg 網頁抓取一律 403，
共識多取自搜尋摘要與 moomoo 文章，所以 **QUOTE 大多空白**。**仍空白（來源限制下查不到共識）**：ALAB／STM／TXN／LRCX／HPE／NET／NBIS V2／
RVMD／NSIT／CLMT／FCEL／ONTO／UMC V2／VRT V2／SKHY V2／FNV V1／MMM V1／SITM 等，以及絕大多數台股（只有 8046 取自 UBS、6239 取自 UBS，
兩者共識是 Visible Alpha／Refinitiv 口徑，非 Bloomberg）。放寬來源（Barchart／MarketBeat／Zacks）可補多數，但需使用者同意。
**需覆核**：DELL V2（共識 $4.92 疑偏低，另一來源 $6.91 則為 Inline）、JNJ V1（+0.998%，貼 1% 門檻）、GEV V2（用 GAAP EPS）、
MRVL（共識只有區間、低信心）、ARM V2（以淨利共識代替每股）、VRT（既有 V1=Miss 與 CNBC 的「營收優於預期」說法衝突）。

**2026-10-09 補填 18 家中小型股**（備份 `Portfolio\backup-pre-e2-26cos-20261009.xlsm`，`tblEarn` 124→142 列）：
ANET／HPQ／LOGI／IONQ／QBTS／RGTI／QUBT／ADIG／CRSR／CRCT／UMAC／SSYS／DDD／VELO／NNDM／CAN／OSS／DPRO，最新已公布季整列填入；
共識只用 moomoo／CNBC／Bloomberg，查不到的項目 V 與四欄留白（V1／V2 因此大多空白），QUOTE 僅逐字英文。
**不寫入（無任何 V 值）**：P（無現行上市公司）、IQMX／PSQL／QMCO（無共識）、BRAI／BGIN（查無已公布季）、XTND（2026/9 才上市）、MKFG（已被 Nano Dimension 收購）。
**需覆核**：RGTI V2（moomoo 舊快照）、IONQ V1（moomoo 共識 $49.74M vs 他處約 $66M）、CRSR Q1 毛利率 32.7 vs 32.75、HPQ V2（含 $0.11 關稅退款，REPORTED 日期有衝突）、
DDD REPORTED 為推定、CAN／OSS／SSYS／DDD／VELO／NNDM／DPRO／ANET／UMAC 的 V5 由半年數字推算。
⚠️ PowerShell 踩坑：`1..7|%{ if(...){$has=$true} }` 的 `$has` 不會傳回外層，導致過濾失效、6 列空殼被寫入（已刪）——判斷旗標一律用 `foreach` 迴圈。

**2026-10-12 補填煉油／油氣 14 家**（備份 `Portfolio\backup-pre-e2-oil-20261012.xlsm`，`tblEarn` 142→156 列，Excel 未開時用 COM 以 `AutomationSecurity=3` 開檔寫入）：
VLO／MPC／PSX／PBF／DINO／DK／CVI／PARR／XOM／CVX／COP／OXY／SLB／HAL，皆 2026 Q2。共識只用 moomoo／CNBC／Bloomberg，
**僅 XOM（V1 Beat／V2 Miss）、CVX（兩項 Beat）取到（CNBC 引 LSEG）**，其餘 V1／V2 留白（其他來源顯示多數為 EPS beat，但依規則未採用）。
V3／V4 除 HAL 留白外皆 `Not guided`（PRINT 欄記載煉油量／產量／資本支出等實際指引）。
**需覆核**：V6 多為判斷值（煉油廠與油氣為價格接受者，DINO／DK／PARR／OXY／XOM／CVX／COP 給 Strong、其餘 Neutral；SLB 留白）；
PBF 調整後 EPS 含約 $250M 保險理賠（二手）；DK adj. EPS 含 $148.6M RVO/SRE 調整；VLO Q3 量與 XOM 資本支出／買回為二手；
HAL V5 Contraction 為自算分部營業利益率；SLB V3 可能有明確 Q3 營收指引未證實。QUOTE 皆取自新聞稿／8-K，未用逐字稿。

**2026-10-12 V1／V2 放寬來源補白＋黃金 9 家**（備份 `Portfolio\backup-pre-e2-bf-gold-20261012.xlsm`，`tblEarn` 156→165 列）：
使用者放寬共識來源為 Zacks／MarketBeat／Barchart／Nasdaq.com／Reuters／AP／Benzinga，**每格 SOURCE 必須寫完整引用（出版者、頁面、URL、日期、各數字來自哪個來源），非 moomoo／CNBC／Bloomberg 一律前綴 `[2nd-hand]`**；有衝突時取多數或最近來源並在 READ 列出差異；**已有 V1／V2 值一律不覆寫**。
範圍＝每個代號最新一季 V1 或 V2 為空的列（64 列），**寫入 65 格**（最新季仍空白的列由 64 降到 33）。
**仍空白**：台股 19 列（3374／6274／6488／3037／2059／2301／1303／2408／2637／3017／3167／3532／2308／6182／6223／6515／8021／4573／4979，台股共識在允許來源上幾乎沒有；
3037／2408／2301 只在 Investing.com／Google Finance 有共識，**未採用，若要用須再放寬來源**）、
3436.T、ADIG、NNDM、CAN、DPRO、FNV V1（只在 Investing.com）、CLMT V2（GAAP／非 GAAP 口徑衝突）、RVMD V1、SKHY V2（ADR 單位不明）、UMAC V1、OSS V2、CVI V2（共識 $0.11–$0.92 方向隨來源翻轉）。
**需覆核**：NBIS V2（共識 −0.67 對 GAAP −0.68 會是 Inline）、SSYS V1（±1% 邊緣）、VELO V2（低信心）、STM／HPE／CRSR／2330 V1 貼近 ±1% 邊界、
HAL V2 Inline（+1.9%）、OXY V1（僅 3 位分析師）、UMC V2（2 位分析師）。多數共識來自搜尋摘要而非頁面原文，QUOTE 大多空白。
**日期疑似有誤（未改）**：DDD 實際 8-K 為 2026-08-03（表中 08-12）、2308 台達電 Q2 為 2026-07-29（表中 08-14）、2408 南亞科疑似申報日；2637 是否為慧洋-KY 待核。
**黃金（只挑美國本土發行人）9 家新增**：NEM／RGLD／HL／CDE／MUX／IDR／CTGO／HYMC／LODE，皆 Q2 2026（RGLD、CTGO 實為曆年財年）。
V3／V4 除 LODE V3 外為 Not guided（產量／AISC／資本支出寫在 PRINT）、V5 為自算調整後 EBITDA／毛利率方向、V6 為金價環境判斷值、V7 Cyclical。
NEM／RGLD／HL／CDE／MUX／IDR 營收皆 Miss。**GORO 未寫入**（與 Goldgroup 合併、無 Q2 2026 公告，只有 Q1 資料）。IAUX／DC／PPTA 依使用者決定拿掉。
**2026-10-13 再放寬 Investing.com（使用者決定，標 `[2nd-hand]`）**（備份 `Portfolio\backup-pre-e2-inv-20261013.xlsm`）：
寫入 35 格，來源是 Investing.com 各代號 `…-earnings` 歷史頁（WebFetch 可直接讀，表格含公布日／期間／EPS 與營收的實際與預測；**頁面不顯示分析師人數**，READ 一律註明）。
台股補上 3374／6274／6488／2059／1303／3017／3532／2308／6182(V2)／6223／6515／8021／3037／2408／2301，另 3436.T、CAN V1、FNV V1、OSS V2、HYMC V1。
**仍空白**：3167／4573／4979（頁面預測欄為「--」）、6182 V1（無營收預測）、ADIG／NNDM／DPRO／RVMD V1／SKHY V2／UMAC V1／CTGO／CLMT V2、**CVI V2 刻意不填**（Investing.com 預測 $0.12 與他源 $0.11–$0.92 衝突）、2637（使用者要求跳過）。
**REPORTED 日期一律未改**：使用者規則是「MOPS 公告日＋一個媒體佐證才更正」，這次只有 Investing.com 單一來源、沒做 MOPS 驗證。Investing.com 顯示的公布日供日後核對：
2408 07-09、3037 07-28、2308 07-29、6274 07-29、3532 08-04、6488 08-04、3374 08-06、2059 08-06、6515 08-06、6223 08-12、3017 08-12、1303 08-11、8021 08-14、6182 08-31、FNV 08-11、CLMT 08-07。
**EPS 口徑**：台股用公告的稅後 EPS；3037 含約 NT$9.2B 業外評價利益、6488 含矽晶圓業外評價利益，兩者的 Beat 主要是業外。邊界值：3037 V1 +1.06%、6274 V1 +2.0%、1303 V1 +1.5%、6488 V1 −0.8%、2308 兩項 Inline。
**2026-10-13 台股 REPORTED 以 MOPS 驗證並更正 12 列**（備份 `Portfolio\backup-pre-e2-mops-20261013.xlsm`；定義＝財報公告日＝MOPS 重大訊息「董事會通過 115 年第 2 季合併財務報告」的發言日期）：
查詢方式是 `POST https://mopsov.twse.com.tw/mops/web/ajax_t05st01`（`co_id`、`year=115`、`month`；上市回應 UTF-8、部分 cp950）——**歷史月份要用 t05st01，`ajax_t05st02` 只查當日、對歷史月份回「月份欄位未輸入」**。
更正（原值→MOPS）：3374 08-14→08-06、6274 06-30→07-29、3037 07-29→07-28、2059 06-30→08-06、1303 08-14→08-11、2408 08-14→08-05、3017 08-14→08-12、3167 08-14→08-11、3532 08-14→08-04、2308 08-14→07-29、6223 08-14→08-12、6515 08-14→08-06。
**已正確、未動**：6488 08-04、2301 07-31、6182 08-14、8021 08-14（標題為「累計財務數據」非明確董事會通過，信心略低）、4573 08-12、4979 08-13。2637 依使用者要求未查。
**Investing.com 公布日不可全信**：2408（07-09，實為月營收／自結）、6182（08-31）、4573（08-13）、4979（08-07，那是董事會日期通知）都與 MOPS 不符。每列有補 V1／V2 的 SOURCE 末尾已附「REPORTED corrected X -> Y per MOPS」。
**寫入時 Excel 必須關閉**：使用者開著活頁簿（且有未存變更）時不要用第二個 COM 實例寫入；請使用者存檔關閉後再寫。
**PowerShell COM 踩坑**：`Range.Value2 = 二維 object[,]` 在這個情境丟「Unable to cast Object[,] to String」，改逐格寫入即可；`Workbook.Close($false)` 會連同未存的 Resize 一起丟棄，分階段 `Save()`。

**2026-10-13 百貨／精品／專賣零售 47 家新增**（備份 `Portfolio\backup-pre-e2-dept-20261013.xlsm`，`tblEarn` 165→212 列）：
候選來自 RR4 `IndustryMap` 板塊（各取市值前 15，已排除 tblEarn 既有）：Department Stores BK2080、Luxury Goods BK2276、Specialty Retail BK2502、Apparel Retail BK2494；
**`tblGroups` 沒有任何台股百貨／零售族群**（使用者選的來源不存在），改用 2903／2912／5903／8454／5904 五檔常見台股通路，REPORTED 為 MOPS 董事會通過公告日（8/12、7/29、8/5、7/31、7/27），**V1／V2 全空**（Investing.com 無預測）、V3／V4 填 Not guided 的依據只是找不到數字展望。
**各公司取自己最新已公布財季**（off-calendar 零售財季）。**未寫入**：SORA（AsiaStrategy，僅 AI 聚合頁、無 6-K）、DDT（資本信託）、PLBL（查無公司）。
**標示**：公司新聞稿／SEC／MOPS 資料標 `[primary: …]`，第三方共識與逐字稿標 `[2nd-hand]`（與「非 moomoo／CNBC／Bloomberg 一律 2nd-hand」字面規則略有出入，使用者未要求改）。
**關稅退款（IEEPA）一次性效應普遍存在**：M／KSS／DDS／SIG／ROST／BBWI／RH／ASO／MOV／LULU／ANF／BOOT／AEO／FIVE 等的 EPS 與毛利率被墊高，V5 多數是子代理扣除退款後自算，非公司公布值。
**留白**：LANV V1／V2、MNSO V1／V2、FIVE V1、GME V2、MUSA V4、BKE V2（共識衝突）、REF V1／V3／V4、台股 5 檔 V1／V2。
**需覆核**：TPR V3／V4（首次 FY27 數字、無前值，Maintained 為判斷）、AEO V4（新區間含 $161M 退款）、BBWI V1（+1.0% 貼邊）、RH V2（扣退款後遠低於報告值）、BURL V1（Investing.com 與 Zacks 方向不同）、CAL V1（−0.996% 判 Inline）、
TSCO V2（−2.4% 貼邊）、CASY V1（+0.97%）、MNSO V3／V4（Lowered 來自破碎逐字稿，低信心）、LUXE V2（低信心、混幣別）、REAL／BRLT／WSM／CTRN 的 V4 以調整後 EBITDA 或營益率當 EPS 指引代理。V6／V7 全為判斷值。

**2026-10-13 公用事業 15 家新增**（備份 `Portfolio\backup-pre-e2-utility-20261013.xlsm`＋`…utility2-…`，`tblEarn` 212→227 列）：
候選來自 IndustryMap 的 Utilities 板塊（Regulated Electric／Gas／Water／Diversified，只取美國本土發行人；排除 NGG、FTS、SBS、NIMC）：
NEE／SO／DUK／AEP／D／ETR／XEL／EXC／ED／PCG／AWK／WTRG／ATO／NI／SRE，皆各自最新已公布季（多為 Q2 2026，ATO 為 FQ3 FY26）。
使用者規則：V7 一律 Defensive、V3 填 Not guided（除非真有營收區間）、V4 依全年 EPS 指引區間變化、V5 用調整後 EBITDA 利潤率（多數公司不報，改自算營業利益＋折舊攤銷÷營收，READ_5 標 computed）、V6 依費率案結果判斷、共識沿用所有允許來源。
**V4 只有 AEP 是 Raised（6.25–6.55，前值 6.15–6.45）**，其餘 Maintained（WTRG 無 2026 EPS 區間填 Not guided）。**V5 留白**：ATO／NI／SRE（發佈稿無營業利益與折舊攤銷）。
**需覆核**：D V5（約 $820M RNG 減損使自算利潤率−22.9pt，營運盈餘其實上升）、SO V4（區間只來自電話會議摘要）、ETR V2（Investing.com 共識 1.13 與 Zacks 0.94 衝突，採後者）、EXC V2（共識 0.43–0.48）、XEL V5（來自核能延壽折舊減少）、
NEE／SO V1（營收共識單一來源）、WTRG V1（Zacks 502 對 Benzinga 541 方向相反）、SRE REPORTED 08-06 來自 Investing.com 未經發佈稿確認、AWK／WTRG／NI 的 Investing.com 頁面 404 故共識為搜尋摘要。V5 全自算、V6 全判斷。
**寫入時 Excel 的處理**：使用者開著活頁簿且 `Saved=True` 時，先確認 `Saved`、`SaveCopyAs` 備份，再用現有實例（`GetActiveObject`）暫時關 `EnableEvents` 寫入並存檔，寫完還原；若 `Saved=False` 就停手。**子代理一次查 5 家若 600 秒無進度會被 watchdog 判失敗**，遇到時縮成「每家 6 次工具呼叫上限、每家寫一次檔」重跑。

**2026-10-14 Steel sector 20 家新增**（備份分 5 波：`backup-pre-e2-steel-20261014.xlsm`／`…-wave2-…`／`…-wave3-…`／`…-wave4-…`／`…-wave5-…`，`tblEarn` 227→247 列）：
使用者從某頁 SEGMENT 清單（steel sector）貼了一份 21 檔候選名單截圖，先用 WebSearch 逐一核對代號真實性（MTUS／LUD／HLP／ZKIN／HUDI／INHD 等非常見代號皆為真實上市公司，無需剔除）；**INHD 經查已於 2024 年底徹底轉型為香港子公司經營的二手消費電子產品（iPhone/iPad）回收貿易業務，不再是冷軋鋼構件/模組化建築公司，且有反向分割、交易暫停、going concern 疑慮等殼股特徵**——不符合「非真實公司/已下市」的既定剔除條件，但使用者決定直接跳過不寫入 tblEarn（非刪除板塊成員，只是這次不建立 tblEarn 列）。
最終寫入 20 家：NUE／STLD／RS／CLF／WS／NWPX／MTUS／FRD／MSB／LUD／ASTL／MT／PKX／TX／GGB／SID／SIM／HLP／ZKIN／HUDI，皆各自最新已公布季（美股 10-Q／外國私人發行人 20-F+6-K 或 40-F+6-K 皆有）。
共識來源放寬到 Zacks/MarketBeat/Barchart/Investing.com/Reuters/AP/Benzinga/Nasdaq.com（標 `[2nd-hand]`），**微型股/家族控盤股（FRD／MSB／LUD／HLP／ZKIN／HUDI／SIM）普遍完全查無分析師覆蓋，V1/V2 及其四欄依規則整列留空**，不拿公司財測或二手「估計」湊數字。
**特殊處理**：WS 經查證即 Worthington Steel（2023 年從原 Worthington Industries 分拆的鋼鐵加工公司，非消費品公司 Worthington Enterprises/WOR），確認代號無誤；MSB（Mesabi Trust）是鐵礦石權利金信託、無傳統營收/EPS概念，V1/V2 改用「權利金收入/每單位淨損」判斷邏輯、V3/V4 的 Not guided 屬信託結構性事實而非判斷；LUD/HLP/ZKIN/HUDI/SIM 皆為外國私人發行人（20-F+6-K，無 10-Q），REPORTED 用申報/公告日而非季末日；ASTL 幣別為 CAD（40-F+6-K 加拿大發行人）、GGB/SID/TX 幣別為 BRL 或美元 ADR 基準，皆在 PRINT 註明幣別。
**需覆核**：WS V1（212% 營收「優於預期」純粹是 Kloeckner 首次並表效果，非真實成長，標記 FLAGGED）、RS V4/V5（LIFO 費用倍增下 Maintained vs Lowered、GAAP vs 非GAAP FIFO margin 方向相反，皆為判斷call）、MT V1（兩個共識來源 $16.88B vs $17.07B 導致 Inline/Miss 兩種可能）、MTUS V2（Zacks/MarketBeat/Barchart 三方共識不一致）、SID V2（Quiverquant 與 Stock Taper 的 EPS 數字互相矛盾 -$0.11 vs -$0.60/-$0.62，建議查 CSN 官方 IR 核對）、GGB V6／ASTL V5（區域/口徑混合訊號下的判斷call）。
寫入過程中活頁簿一度被意外關閉（Excel 進程還在、0 個活頁簿，非當機），已停手並由使用者重新開啟確認後才繼續，沒有遺失任何已存資料。

**2026-10-14/15 Big Pharma 15 家新增**（備份分 4 波：`backup-pre-e2-pharma-20261014.xlsm`／`…-wave2-…`／`…-wave3-…`／`…-wave4b-20261015.xlsm`，`tblEarn` 247→262 列）：
使用者指定「大型處方藥廠 Big Pharma」範圍，批次規模比照半導體/電力同規模；JNJ／LLY／NVO／UNH 是既有列，**不動現有列，只補其他新代號**。
最終寫入 15 家：PFE／MRK／ABBV／BMY（wave1）、AMGN／GILD／AZN／GSK（wave2）、SNY／NVS／TAK／TEVA（wave3）、VTRS／ZTS／BAYRY（wave4），皆各自最新已公布季。
共識來源沿用鋼鐵批次的放寬範圍（Zacks/MarketBeat/Barchart/Investing.com/Reuters/AP/Benzinga/Nasdaq.com，標 `[2nd-hand]`；moomoo/CNBC/Bloomberg 無需標註）；查無共識者 V1/V2 及其四欄依規則整列留空（本批次無此情況，15 家皆查到至少二手共識）。V7 Industry 不預設，依各家 agent 實際發現判斷；V6 Pricing 依實際藥價/學名藥侵蝕情況判斷，不統一簡化。
**特殊處理**：ZTS 經確認不受美國 IRA Medicare 藥價協商影響（動物用藥不在 Medicare 範圍內），V6 判斷改聚焦皮膚科學名藥競爭、Simparica Trio 價格敏感度、Cerenia/Convenia 學名藥侵蝕；BAYRY 為 OTCQX Level I sponsored ADR（非 SEC 申報公司，EDGAR 無現行 10-Q/20-F/6-K），資料全部來自 Bayer 官方德文/EU IFRS 新聞稿與二手彙整，REPORTED 用財報發布日；SNY／NVS／TAK（外國私人發行人，20-F+6-K）與 AZN／GSK（英國發行人）皆在 PRINT 註明幣別與申報慣例。
**需覆核**：AZN V1（Zacks 稱「優於預期」但依嚴格 ±1% 門檻實為 Inline，判斷與媒體敘事不一致）、ABBV V2（EPS 落在 ±2% Inline 邊界內，但多數媒體仍稱「優於預期」）、AMGN V5（GAAP margin 擴張 vs 非GAAP margin 收縮方向相反，判斷取非GAAP）、ZTS V1/V2（Revenue 落在 ±1% 邊界、EPS 落在 ±2% 邊界，與市場敘事「EPS beat/Revenue miss」的框架不同——嚴格數字規則判定皆為 Inline）、VTRS V6（學名藥/原廠藥雙重性質，類似 TEVA 的判斷取 Neutral）、BAYRY V1/V2（唯一共識來源為德文 AI 聚合網站 goldesel.de，未與第二來源交叉驗證，信心度較低）、BAYRY V4（三個二手來源對 EPS guidance 區間數字互相矛盾，但一致認為「維持不變」，Maintained 判斷穩健）、TEVA V6（學名藥侵蝕與原廠藥定價權並存的雙重性質，類似 VTRS）。
寫入過程中活頁簿一度被意外關閉（Excel 進程還在、0 個活頁簿，非當機；之後 Excel 進程整個重啟），已停手並由使用者確認重開後才繼續，沒有遺失任何已存資料。

**七項與下拉詞彙**：1 Revenue／2 EPS＝Beat/Inline/Miss；3 Rev guide／4 EPS guide＝
Raised/Maintained/Lowered/Not guided；5 Margin＝Expansion/Flat/Contraction；6 Pricing＝
Strong/Neutral/Weak；7 Industry＝Cyclical/Secular/Defensive。符號 ▲ 好（Beat/Raised/Expansion/
Strong）、▼ 壞（Miss/Lowered/Contraction/Weak）、• 中性、○ Not guided；**綠好紅壞**（照使用者的
範本截圖，刻意和 RR4 其他頁的紅漲綠跌相反，同 Library STATUS）。格內存的是純文字（`Beat`），
符號是**儲存格數字格式** `"▲ "@` 加上去的，所以複製出去、下拉清單比對都還是原字。

**INDEX / BUCKET 定義集中在 `modEarn2` 檔頭一處**（`VerdictScore`／`BucketOf`＋
`IDX_DIV=7`、`BK_LONG=+0.50`、`BK_MONITOR=+0.15`）：分數＝好 +1、壞 −1、其他（含空白、
Not guided）0，INDEX＝七項總和 ÷ 7；≥+0.50 Long、+0.15..+0.49 Monitor、<+0.15 Avoid。
使用者可能週二給不同公式，只改這一處。⚠️ **與範本截圖對不上**：截圖 JBLU +0.43、DAL +0.29
用 sum/7 重現，但 UAL（圖 +0.33，算得 +0.29）、LUV（圖 0.00，算得 +0.14）、AAL／ALK
（圖 −0.14，算得 0.00）不符，AVG INDEX 圖 +0.13、算得 +0.19。反推：若 **Lowered = −2**，
LUV／AAL／ALK／JBLU／DAL 五檔全部對上，只有 UAL 差 1/21——公式待使用者確認。

**SEGMENT（同業）**：TW 代號＝`tblGroups`（Market=TW）第一個含該代號的族群，顯示名走
`RRG.NormalizeGroupName`（**該函式為此改成 Public**）；US 代號＝`IndustryMap`（IMAP）第一個含
它的 plate。⚠️ moomoo CSV 只有 plate 名稱、沒有上層 sector，所以顯示 `Airlines`，不是範本的
`C. Discretionary - Travel_Airlines`。SEGMENT 格是下拉（清單＝該代號市場的全部族群，寫在
EarnData 的 AP:AQ 欄、名稱 `E2SegList`），手打可部分比對、唯一符合才採用；打新代號時若目前
SEGMENT 已含該代號就保留（覆寫不會被洗掉），否則重新自動挑。成員與 tblEarn 比對時**去掉
`.TW/.TWO`**，但存的是使用者打的形式（大寫）；裸數字（4–6 位、可帶一個字母）視為 TW。
沒資料的成員顯示灰字 `not yet run`，不進地圖與平均；表格依 INDEX 由高到低（同分維持成員順序）。
選定代號在表格／地圖用**它選的那一季**（REPORTED 下拉，2026-09-26 起在 SEGMENT 同一列：標籤在 unit 3、
輸入格在 unit 4，對齊 MARGINS 區塊左緣，SEGMENT 合併格縮成 unit 1–2 並開 ShrinkToFit；名稱
`E2DateList`），其他成員一律用各自最新一季。

**版面（2026-09-26 間距改版）**：程式用**邏輯 unit** 定址——unit 0＝左側標籤欄（代號、區塊標籤，72pt）、
unit 1..7＝**七個項目欄**（100pt）、unit 8/9/10＝INDEX（60）／BUCKET（70）／REPORTED（84）；
`ColOf(u)` 把 unit 對到**實體欄**，在每個項目欄後插一條 **6pt 純黑 spacer 欄**（實體 18 欄：
0 標籤、1/3/5/…/13 項目欄、2/4/…/14 spacer、15–17 三個尾欄），`UnitOfCol` 反查（點到 spacer 欄
＝忽略）。`Cl(頁面列, unit)`／`Rg` 加上 `NavOffset`/`NavLeft`，**跨 unit 的合併（SEGMENT、
PASTE、SCORECARD 標題、detail 文字）自然包含 spacer**。**tile、detail tab、peer 表格 verdict
欄共用同一組七個項目欄＋spacer，垂直對齊**（使用者選「align」）——取捨：範本 tile 週期
226px、表格週期 125px 是不對齊的，這版三者都收斂成 tile＝100pt 一格；左側標籤欄放代號（表格）
／代號標籤（detail）／區塊標籤，INDEX／BUCKET／REPORTED 在七欄之後。標頭摘要區塊改從
unit 3、5、7、9、10 起（MARGINS／GUIDES／BUCKETS／AVG INDEX／REPORTED），公司名在 unit 3。
**間距**：tile 標籤列與 tile 之間多一列 `R_TLGAP`（7.5pt≈10px）、表格標題列與第一列之間多一列
`R_THGAP`（同 7.5pt）；tile／tab／verdict 儲存格彼此之間就是 6pt spacer 欄（保留各自的彩色
左邊條與選定 tile 的外框）；表格每列下緣一條黑色 `xlMedium` 邊框＝約 2px 列縫。頁面列號因此
比舊版多兩列（R_TLGAP=9、R_TILE=10、…、R_TFIRST=27）。tile 已改成**單一儲存格**（不再兩欄
合併），下拉驗證掛在該格。標頭摘要區塊 MARGINS／
GUIDES／BUCKETS／AVG INDEX／REPORTED 只算有資料的成員（BUCKETS 只列非零、順序 long·
monitor·avoid；REPORTED 用 `→`；AVG INDEX 的「數字存成文字」綠三角已用 `Errors.Ignore` 關掉）。**單擊** tile 或
detail 分頁列的 tab（`Worksheet_SelectionChange`）＝切換 detail 項目（隱藏名稱 `E2ITEM`），
Print vs bar／Read／Quote／Source 四格（合併 unit 1..10、自動換行）直接打字、當場寫回該
項目的 PRINT_n/READ_n/QUOTE_n/SOURCE_n。**雙擊**表格裡的代號（`Worksheet_BeforeDoubleClick` → `Earn2DoubleClick`，
`Cancel=True`）＝那檔變成 TICKER（同一個 SEGMENT，只從 tblEarn 重畫）；單擊代號什麼都不做。
LAYER `1` 與同業代號都**只有雙擊**才動作（見下方踩到的坑）。
**PEER MAP** 全部是 `E2_*` 圖形（`xlMove`，由儲存格 `Left/Top` 算位置，每次重畫先全刪）：
軸 −0.50..+0.50（左端＝標籤欄左緣＋62pt、右端＝REPORTED 欄右緣−30pt；超出 ±0.5 夾在端點）、
每檔一個 bucket 色圓點在真實 INDEX 上、上方一個
**7 段環**（每段一個 freeform 多邊形，從 12 點鐘順時針，1 號在正上右側；顏色＝該項好綠壞紅
中性灰）、再上方 ticker 標籤（選定代號＝橘底黑字＋橘色外圈）；INDEX 相近的環用一維叢集
（`SpreadX`，間距 38pt、以叢集真實位置平均為中心）左右錯開，圓點不動。選定列在 A 欄
（導覽列留的空白欄）畫一條橘色標記。**key 小環自成一塊**（`R_MLBL` 列頂端下 32pt 為圓心、直徑
22pt；數字 1–7 放在距圓心 22.5pt＝環外緣外 11.5pt 處，最上面的 7 和 1 距 MLBL 列頂還有約 6pt、
不會蓋到上一列；「key」說明字在最下面的數字下方再留約 7pt），左緣在標籤欄內、不擠到軸的 −0.50。

**驗證**（隱藏複本＋實機）：用截圖的 DAL＋5 檔（JBLU/UAL/LUV/AAL/ALK）＋DAL 上一季、TW（2330
晶圓代工 3 檔、覆寫到 IC設計）實跑：標頭數字（MARGINS 2 up·4 down、GUIDES 1 raised·3 cut、
BUCKETS 3 monitor·3 avoid）、tile 顏色、表格排序與 bucket、環 7 段×6 環、同分環錯開、（間距改版後）label→tile 間距／tile 間 spacer／三塊欄位對齊／2px 列縫／key 環間距用 CopyPicture 逐張看過、
選定列標記、tile 改值→表與摘要更新、點 tile 切項目、detail 寫回 tblEarn、REPORTED 下拉
切季、雙擊同業換代號（單擊無動作）、`E2!` 重建不疊圖形／導覽列、雙擊 LAYER 1 切到 E 頁（E 頁內容雜湊前後相同）再 `E2` 回來、EarnData 手改
→ 頁面重畫且代號自動大寫，都通過；測試列已全部刪除，`tblEarn` 留空。以 `Range.CopyPicture`
（存成 PNG）對照範本截圖看過，版面結構一致。

**踩到的坑**：① 合併儲存格的 `Worksheet_Change` 的 `Target` 是整個合併區
（`CountLarge>1`），要靠 `Target.MergeCells` 判斷是單一輸入格；② 數字格式 `@` 要在寫值
**之前**設（`+0.13`、`07-10` 會被 Excel 轉成數字／日期）；③ 選擇排序法不穩定，同分成員
會亂序——改插入排序；④ 螢幕鎖定時 `CopyFromScreen` 只截到鎖屏，改用 `Range.CopyPicture`
＋STA PowerShell 存剪貼簿圖（會覆蓋使用者剪貼簿）。⚠️ PASTE 輸入格只畫了格子、**尚未接線**
（使用者之後再說怎麼用）。
**⑤ Enter 落到 LAYER 的 `1`（2026-09-26 修）**：在 TICKER 格打完代號按 Enter，游標會掉到下一列的 LAYER `1` 格；
舊版把「點 LAYER 1」寫在 `Worksheet_SelectionChange`，所以每輸入一檔代號都會順手呼叫
`modEarnings.ShowEarnings`、重跑 E 頁（SEC／MOPS 抓取很慢）。現在 LAYER 1 與同業代號都改
`BeforeDoubleClick`，SelectionChange 只處理 tile／tab。`WriteSheetCode` 用標記字串
`Earn2DoubleClick` 判斷事件碼是否為新版，舊版會被 E2! 覆寫。
**⑥ SEGMENT 看起來是空的（GS）**：實查 GS 在 IndustryMap 的 BK2260 `Capital Markets`（活頁簿
5,812 筆已載入），自動挑選、隱藏複本與實機重跑都正確顯示 `Capital Markets`（同業 MS/GS/SCHW/IBKR…）。
使用者截圖的空白是**畫面凍結的假象**——Enter 落到 LAYER 1 觸發 ShowEarnings 時螢幕更新被關著，
畫面停在重畫前的舊狀態；與資料無關，⑤ 修掉後不再發生。DAL→Airlines、2330→晶圓代工也驗過。
代號真的不在任何 plate／群組時：SEGMENT 留空、表格只列它自己，下拉仍可手選。

## Deployment topology (this is the part that bites)

There are **eight separate Railway deployments** sourced from **five separate git repos**, plus
this main repo itself:

| Deployment | Repo | Source path | Live URL |
|---|---|---|---|
| OutsideFramework (portfolio homepage + central auth) | this repo (`origin` = `global-economic-globe.git`) | `app/OutsideFramework/` + root `server.js`/`auth.js`/`analytics.js` → `Dockerfile` → **node** | `ofw.up.railway.app` |
| globe / invest / causal / brownian | **`globe-invest/` — its own repo** (`globe-invest.git`) | `globe-invest/app/{globe,invest,causal,brownian}/index.html` + `globe-invest/server.js` | `globe-invest.up.railway.app` |
| structural-holes | **`structural_holes/` — its own repo** | — | `structural-holes-production.up.railway.app` |
| article-db | **separate repo `article-db-api.git`** (this repo has it as remote `article-db`) | `index.html` at that repo's root — mirrors this repo's `article_db/index.html` | `articlebase.up.railway.app` |
| sector-rotation-system（RRG 2D/3D 板塊輪動、資金流向、季節性、族群輪動、13F 機構持倉，2026-08-30 新增）| **`sector-rotation-system/` — 其自己的 repo**（GitHub `Playboy769/sector-rotation-system`，私有，Railway 綁 GitHub 自動部署）| 全部 `*.py` + `Caddyfile`/`Dockerfile`/`entrypoint.sh` → 容器內 Caddy 供靜態 `output/` 圖表，`scheduler.py` 背景每日 18:00 Asia/Taipei 重繪 | `sector-rotation-system-production.up.railway.app` |
| twchips-report（三大法人籌碼透視，2026-08-30 新增）| **`twchips-report/` — 其自己的 repo**（GitHub `Playboy769/twchips-report`，私有，Railway 綁 GitHub 自動部署）| `app.py`(FastAPI/uvicorn) + `index.html`/`lookup.html` 靜態報告；資料抓取透過第三方套件 `twchips`（pip 依賴 `git+https://github.com/catcat222222/twchips`，**非**本 repo 專案，本機 `twchips/` 只是唯讀參考副本、無獨立部署）| `twchips-report-production.up.railway.app` |
| gaoye-mock-exam (高業模擬測驗＋錯題紀錄) | this repo | `projects/gaoye-mock-exam/` → `index.html`/`server.js`/`store.js`，**用 `railway up` 直接上傳，不綁 GitHub** | `gaoye-mock-exam-production.up.railway.app` |
| macro-tracker（總經黏性追蹤儀表板，2026-08-30 新增）| this repo | `research/macro-tracker-2026/` → `index.html`/`server.js`，**用 `railway up` 直接上傳，不綁 GitHub**；無登入、無資料庫，純唯讀代理政府公開 API（BLS/US Treasury），手動輸入的部分存前端 localStorage | `macro-tracker-production-f296.up.railway.app` |
| cosmetics-codex（日韓化妝品圖鑑，2026-09-03 新增）| this repo | `projects/cosmetics-codex/` → `index.html`/`server.js`/`store.js`＋`data/part*.json` 種子，**用 `railway up` 直接上傳，不綁 GitHub**；無登入（公開瀏覽），SQLite 寫在 volume `cosmetics-codex-volume`（`/data`）| `cosmetics-codex-production.up.railway.app` |
| event-linkbook（事件連結本，2026-12-09 新增）| this repo | `projects/event-linkbook/` → `index.html`/`server.js`/`store.js`/`auth.js`，**用 `railway up` 直接上傳，不綁 GitHub**；**走 ofw 中央登入**（cookie `elb_sid`，本機不需登入），SQLite 寫在 volume `event-linkbook-volume`（`/data`），**刻意不上架 Works** | `event-linkbook-production.up.railway.app` |
| my-slide | **`my-slide/` — its own repo** (Netlify) | — | — |

### gaoye-mock-exam、macro-tracker、cosmetics-codex：用 `railway up` 直接上傳的服務

其他服務（Outside Framework、globe-invest、Article Database、structural-holes）都是
Railway 綁 GitHub repo 自動部署，**這三個不是**——它們沒有綁任何 repo，都在同一個
Railway 專案 `dependable-charm` 底下當獨立 service，要更新一律：

```
railway up --detach --service <service-name>
```

（`--service` 可省略，前提是 CLI 目前已 `railway service <name>` link 到正確的服務；
這個專案底下有多個服務共用同一個 CLI link 狀態，省略前務必先 `railway status` 確認
目前 link 的是哪一個，避免對著別的服務部署。）

⚠️ **2026-08-30 更正**：本節先前寫「建置脈絡就是你執行 `railway up` 的那個資料夾（不是
git root），一定要在子資料夾底下執行」，**這是錯的**——依 `.dockerignore` 與兩份
`Dockerfile` 裡的實際註解、以及 macro-tracker 建立時的實測，真正的機制是：

- **建置脈絡固定是 git root**，`railway up` 一律在 **repo 根目錄**執行（不是子資料夾）。
- 每個服務用 service 變數 `RAILWAY_DOCKERFILE_PATH` 指到自己那份 `Dockerfile`
  （例：`research/macro-tracker-2026/Dockerfile`），Railway 才知道該用哪一份。
- 因為脈絡是 repo 根，根目錄的 `.dockerignore` 對所有服務生效（子資料夾自己的
  `.dockerignore` 不會被讀到）——新增一個這樣的服務時，記得在根 `.dockerignore` 加
  `!<該服務的資料夾路徑>` 例外，否則 `COPY` 會找不到檔案而建置失敗。
  `Dockerfile` 裡的 `COPY` 路徑因此要寫**相對 repo 根**的完整路徑，不能只寫檔名。
- 新增這類服務的完整流程：`railway add --service <name>` 建空服務 → `railway service
  <name>` link 過去 → `railway variables --service <name> --set
  "RAILWAY_DOCKERFILE_PATH=<path>/Dockerfile"` → 根 `.dockerignore` 開例外 →
  在 **repo 根**跑 `railway up --detach --service <name>`。

⚠️ **另外兩個一定會踩到的坑**：

1. **`railway logs --build` 不帶 deployment id 時，顯示的不一定是你剛觸發的那次建置**。
   排查失敗一律先 `railway deployment list` 取 id，再
   `railway logs --build <id>`，否則會對著別次的 log 診斷錯方向。
2. **Windows Git Bash 會把 `/data` 轉成 Windows 路徑**，`railway volume add --mount-path /data`
   會回「Mount path must start with a `/`」。前面加 `MSYS_NO_PATHCONV=1` 才過得去。

資料存在 volume `gaoye-mock-exam-volume`（掛載點 `/data`）的 SQLite `exam.db`，
由 `store.js` 以 `node:sqlite` 寫入，作法與 OutsideFramework 的 `analytics.js` 相同。
**登入預設關閉**（2026-08-21 當天先開後關）：一度改成全站強制走 ofw 中央登入，但
Google 回呼卡在「Invalid or expired login request」，人被鎖在自己的工具外面，當天即改回
不擋。整合本身**沒有刪掉**，只是變成 opt-in —— service 變數 `REQUIRE_LOGIN=1` 就會恢復
閘門（cookie 名 `gme_sid`，閘門與迴圈斷路器照抄 `globe-invest/server.js`，白名單沿用
同一組 `AUTHORIZED_EMAILS`）。要重開之前，得先查出上面那個回呼錯誤的成因。
`/healthz` 刻意留在閘門之前，否則 Railway 健康檢查永遠過不了。

⚠️ 現況是**知道網址就能讀寫紀錄**，且刻意不上架到 OutsideFramework Works（私人工具）。

紀錄的 `email` 欄位保留著：未啟用登入時線上一律記成 `OWNER_EMAIL`（預設 `owner@local`）、
本地記成 `DEV_EMAIL`（預設 `dev@localhost`），所以之後把 `REQUIRE_LOGIN` 打開不必再做
一次 schema 遷移。

作答紀錄**按 email 分帳**，`attempts`／`answers` 兩張表都有 `email` 欄且所有查詢都以它
過濾。`store.js` 的 `open()` 帶一段一次性遷移：偵測到舊表沒有 `email` 欄就 DROP 重建
（`CREATE TABLE IF NOT EXISTS` 不會改動既有表，留著會讓 INSERT 直接失敗）。

`index.html` 由 `高業考古/高業考古題-高頻觀念分析/scripts/s10_practice.py` 產生，
**不要手改**，改模板 `scripts/practice_template.html` 後重跑該腳本。

#### event-linkbook（事件連結本，2026-12-09 新增）

`projects/event-linkbook/`：記錄「現在看到的消息、之後才能驗證」的事件（例：新聞說某公司 Rev MoM 只有 3%，十天後才公布）。九頁：時間軸（甘特，今天線、週/月/季、拖拉改日期、前因後果箭頭）、狀態看板（拖拉換欄）、行事曆、回顧（該回來看＋統計）、論點、市場天氣、台指籌碼、總經日曆、垃圾桶。設計規則：白底、墨黑主色＋朱紅強調色（只用在今天/逾期/不符合）、字體全站 Calibri＋微軟正黑體（2026-12-10 使用者指定，取代原本的襯線標題；頁面大標題 30px 一般字重，CSP 只允許系統字體）、不用卡片/圓角/陰影/膠囊標籤。本地 `event-linkbook` :8201，資料庫導到 `projects/event-linkbook/.localdata/`（已 gitignore）。匯出入走頁面左下 JSON 連結（匯入是整批取代）。

- **登入**：下游服務標準做法（閘門照抄 gaoye，含迴圈斷路器）；正式環境預設強制登入，`REQUIRE_LOGIN=0` 可關。未登入的 `/api/*` 回 401 JSON、不跳轉，避免背景 fetch 跟著 302 進 ofw 的 OAuth 流程。六份 auth 副本（root、globe-invest、gaoye、event-linkbook、兩份 .py）的 `ALLOWED_ORIGINS`/`DEV_ORIGINS` 都已加入本服務。ofw `GATED_ORIGINS` 沒加（那只用於 Works 卡片預簽 token 與 iframe 預覽）。
- ⚠️ **`article_db/auth.py`、`structural_holes/auth.py`、`globe-invest/auth.js` 只改了工作目錄、尚未 commit/推**——那三個 repo 另有無關的未提交改動，等整理後再一起推；目前它們不需要新網址即可運作。
- 2026-12-09 實測：未登入 → ofw → Google → 回到服務，一次成功，寫入／刪除／重載皆 200（gaoye 的「Invalid or expired login request」在這條流程沒有重現，成因仍未查明）。
- 部署：`railway up --detach --service event-linkbook`（repo 根執行），service 變數 `RAILWAY_DOCKERFILE_PATH=projects/event-linkbook/Dockerfile`、`AUTH_SIGNING_SECRET`/`AUTHORIZED_EMAILS` 為跨服務引用；根 `.dockerignore` 已有 `!projects/event-linkbook`。⚠️ **2026-12-23 起整個 repo 上傳（約 400 MB）連兩次逾時失敗**（`Failed to create code snapshot`），改成只打包需要的檔案（已 commit 的版本）再上傳，數秒完成：`git archive HEAD .dockerignore projects/event-linkbook | tar -x -C <空暫存夾>`，進該夾執行 `railway up --detach --project <專案 ID> --environment production --service event-linkbook`。
- **方向欄位（2026-12-13）**：events 多一欄 `direction`，存「利多」「利空」或「利多,利空」（可複選，API 收陣列或逗號字串並正規化），空值＝中性；舊資料庫啟動時自動 `ALTER TABLE` 補欄，既有事件一律中性。時間軸分「▲ 利多／▼ 利空／— 中性」三段（空段不顯示，複選的事件兩段都出現，段內仍可依公司分組）。使用者指定**利多紅、利空綠**（`--up`/`--down`，台股慣例），這是「只用墨黑＋朱紅」設計規則的例外；其他頁（看板、行事曆、回顧）使用者沒選，刻意未加方向。
- **區塊欄位（2026-12-13）**：events 另有 `block`（自由填的區塊名稱，例如「洗拿」＝群友觀點），有值的事件在時間軸**最上面**依名稱各自成段（標頭不加符號，2026-12-24 使用者指定拿掉 ◆），**不再出現在**利多／利空／中性段，段內用 ▲▼ 標方向；空值照舊依方向分段。舊資料庫啟動時自動補欄。
- **批次選取與垃圾桶（2026-12-23）**：時間軸／狀態／行事曆／論點的事件表有「選取」鈕，進入選取模式後點事件＝勾選（Shift 連續選、「全選已結案」），底部批次列可移區塊／改狀態／改方向／移到垃圾桶。只選得到目前畫面上看得到的事件（篩選或收合後看不到的自動取消勾選）；事件元素一律帶 `data-ev`，新增頁面要支援選取就加這個屬性。**刪除事件（含 `DELETE /api/events/:id`）改成軟刪除**（`events.deleted_at`），在垃圾桶頁還原或永久刪除，不會自動清空；`/api/all` 的 `events` 不含垃圾桶，另在 `trash`。批次 API：`POST /api/events/batch` `{ids, action: trash|restore|purge|update, patch}`。匯出 JSON 含垃圾桶與區塊。
- **區塊清單（2026-12-23）**：新表 `blocks`（id／name／position），時間軸工具列「＋ 新增區塊」，空區塊也顯示；標頭可加事件、上移／下移、改名、刪除（事件保留、回到方向段），點標題收合（存 localStorage）。`events.block` 仍存**名稱**，寫入沒見過的名稱會自動建區塊，所以直接打 API 填 `block` 的用法不變。API：`/api/blocks`、`POST /api/blocks/order` `{ids}`。
- **時間軸全稱與時間分類（2026-12-23）**：左欄 400px（手機 170px，JS 的 `LW` 經 `--lw` 傳給 CSS），標題換行顯示全稱、列高隨之變動，所以前因後續箭頭改成排版後量 DOM 位置再畫；標題下只留公司名（2026-12-24 再次指定；說明、天氣、波動度、期間內總經都放滑鼠提示 `evTip`，只有「三星總經」自動事件標題下列自己的數字）。每個區塊／方向段內**固定**分短期（≤30 天）／中期（31–90）／長期（>90），天數＝事件日到公布日的整段長度、**不是距今**；缺日期的歸「日期未填齊」。
- **公司頁已移除（2026-12-23）**：連同「公司」篩選與「依公司分組」一起拿掉；`companies` 資料表、API 與事件的公司欄位都保留。改公司資料（代號／市場／產業／筆記）或刪除公司，在事件編輯抽屜點公司名就地展開（`editCompany`）。沒有公司的事件不顯示「未指定公司」，留空。
- **市場天氣（2026-12-23，由 globe-invest 移入）**：`weather.js` 抓 Yahoo（非官方端點）四項指標（VIX、10年−3個月、HYG/IEF、LQD/IEF），對**每一天**算近 260 個交易日的壓力百分位，存 SQLite `weather` 表（不進匯出 JSON，可重抓；重抓失敗沿用舊值），`GET /api/weather` 最多每小時更新一次。時間軸日期刻度下方四條色帶（標項目名，不標「市場天氣」）、事件滑鼠提示的「事件日X → 公布日Y」（四項百分位平均，純文字）、選單「市場天氣」頁。休市日取前一交易日、未來日期留空；最早可回查 2026-01-07，之後逐日累積。globe-invest 的 `/market-weather` 路由與 OutsideFramework Works 卡片已**註解下架、檔案保留**（`app/MarketWeather/`、`globe-invest/app/market-weather/`）；`/api/market-weather` 沒動。
- **台指籌碼（2026-12-23）**：`chips.js`＋`chips-seed.json`（**2018-06-05 起**的歷史＝FinMind 三大法人資料的最早日；微台 2024-07-29 上市才有；啟動時補進 SQLite `chips` 表，只補不完整的日子）。三大法人 TX 未平倉（增減＝未平倉差，不是交易淨額）、微台／小台多空指標＝−法人淨未平倉÷全市場未平倉、P/C＝TXO 未平倉（**不計當天到期契約**）、隱含波動度＝期交所波動率指數；口徑已逐日核對期交所原始檔（法人 645 筆、P/C 111 天，0 不符）。頁面「台指籌碼」放全部七項；**時間軸只留「隱含波動度」一列**（2026-12-24 使用者指定，接在 VIX 正下方，百分位以近 200 個交易日計；原本的五條色帶與「顯示籌碼」勾選框已移除），事件滑鼠提示是「波動度 47.2% → 39.1%」（原為外資未平倉）。伺服器交易日 15:00 後自動更新。
  - ⚠️ **不要改回直接抓 taifex.com.tw 下載頁**：短時間約 30 次請求就會跳 Cloudflare 機器人驗證（429 `cf-mitigated: challenge`）。改走 **FinMind 公開 API**（免 token 每小時 300 次，超過回 402；選擇權可一次抓整月，全歷史約 100 個請求）。
  - 期交所波動率月檔只留近四個月，更早的用月契約結算價照 VIX 公式估算（`iv_est=1`，畫面標「估」；對 77 個官方值誤差中位數 0.04 個百分點）。2026-11-24 官方檔是 26.18（前後日 55／58，估算 47.48），疑似官方檔異常，照原值保留。
- **總經日曆（2026-12-24）**：`macro.js`＋`macro-seed.json`（2018-06 起）。只收美國、固定 11 份報告（非農、CPI、PPI、PCE、GDP、零售、JOLTS、ADP、ISM 製造／服務、FOMC）；使用者決定**不要預期值、只列數字不標色**。呈現：「總經日曆」頁、時間軸日期下方「總經公布」標記列（「顯示總經」可關）、事件滑鼠提示「期間內 CPI 1/13…」、行事曆灰字。
  - **數值一律是公布當天看到的數字**（FRED 歷史版本，前值取同一天的版本），不是修正後的現值，所以跟 FRED 網頁上的現值會不同。金鑰是 service 變數 `FRED_API_KEY`＝`${{macro-tracker.FRED_API_KEY}}`；錯誤訊息不可帶網址（含金鑰）。日期都是美東公布日，前端換算台灣時間。
  - **自動建事件**：公布前 45 天內在「三星總經」區塊建一件（`AUTO_FROM` 2026-12-24 起；歷史只進日曆頁，否則會多出八百多件）→ 公布後填「實際」並轉待驗證 → 三天後結案。使用者改過狀態就不再動，丟垃圾桶或永久刪除的不重建（`macro.event_id` 仍在）；匯入 JSON 後由 `relink()` 補回。
  - ⚠️ **ISM 只放日期與官網連結，不要加抓取**：其條款禁止重製、封存、做成表格或時間序列，報告頁也會把程式導去登入頁；第三方副本（DBnomics 等）同樣不用。數字由使用者自己填進事件的「實際」。
  - ⚠️ GDP 終值常與修正值相同，此時 FRED 不更新季增年率序列，要用 `GDPC1` 的更新時間判斷是否已公布。2025 年 10 月政府關門沒有 CPI，2026-10 的年增因此是空的，不是漏抓。
  - **每年 12 月要更新日程**：改 `tools/build-macro-seed.js` 的 `NEXT`／`NEXT_FOMC` 後重跑（檔頭有指令與官方來源）。JOLTS、ADP 只先填到 2027-01，其餘等 FRED 公布日曆出現自動補；FRED 改期時事件會跟著移（啟動時種子日程只在前後 14 天沒有同一份報告才補，不會蓋回舊日期）。
- **事件附圖（2026-12-24）**：`images.js`，圖片存 SQLite `event_images`（BLOB），一件最多 6 張、單張 5 MB、總量 300 MB，只收 PNG／JPG／WebP／GIF（核對檔頭，不收 SVG）。只在編輯抽屜「筆記」上方顯示，點圖放大、再點切換原始大小；加圖／移除要按「儲存」才生效。**匯出 JSON 不含圖片**（使用者決定）；資料表刻意不設外鍵，匯入後事件 id 還在就會自動接回，永久刪除事件才會刪圖。API：`POST /api/images` `{event_id, data(base64), caption}`、`GET|PATCH|DELETE /api/images/:id`，清單在 `/api/all` 各事件的 `images`。
- ⚠️ **登入已關閉（2026-12-13，使用者要求，為了讓 Claude 直接用 API 寫入事件）**：service 變數 `REQUIRE_LOGIN=0`，現在知道網址的人都能讀寫。要恢復就刪掉該變數並重新部署。

#### cosmetics-codex（日韓化妝品圖鑑，2026-09-03 新增）

`projects/cosmetics-codex/`：166 筆日韓彩妝／保養／香水／美髮美體的產品資料庫，
卡片牆＋篩選側欄前端＋零 npm 依賴的 Node 後端。公開瀏覽、無登入閘門。
volume `cosmetics-codex-volume` 掛在 `/data`。

**已上架 OutsideFramework Works**（2026-09-03）：`data-cat="knowledge"` 的「知識庫
Knowledge Base」小節，緊接在文章資料庫之後，`data-published="2026-09-03"`。卡片**沒有**
包在 `<!--GATE-->` 裡（站本身公開），但 Knowledge 這顆分類按鈕在 GATE 內——所以
**訪客在 Works 頁選不到 Knowledge 分類，只會在 Timeline 看到它**；要讓訪客也能從 Works
點進去，得把那顆 pill 移出 GATE（文章資料庫目前也是同樣情況，屬既有設計而非疏漏）。

- **寫入 API 預設開放**（知道網址就能改資料）。要擋住陌生人，設 service 變數
  `EDIT_TOKEN=<任意字串>`，之後 POST/PUT/DELETE 都必須帶 `x-edit-token`，前端會自動
  跳出輸入框。沒有走 ofw 中央登入，因此不必動 `auth.js` 那五份副本。
- **`data/part*.json` 是種子，不是資料來源**。`store.js` 只在 products 表為空時匯入，
  之後以 volume 裡的 SQLite 為準，不會覆蓋線上編輯的內容；要強制重匯設 `COSMETICS_RESEED=1`。
  改了種子檔記得線上不會自動跟著變（`tools/apply-images.js` 就是為了同時更新兩邊）。
- **`PUT /api/products/:id` 是整筆覆寫**：`store.upsert` 會把沒帶到的欄位設成 null，
  所以任何部分更新都必須先 GET 再合併再 PUT。
- 本機開發用 `COSMETICS_DATA_DIR` 把資料庫導到專案內的 `.localdata/`（已進 .gitignore），
  否則 `/data` 在 Windows 會解析成 `C:\data`。launch.json 名稱 `cosmetics-codex` :8183。

**圖片走品牌官網外連**，載入失敗時前端自動退回色卡卡片——那是預期行為不是 bug。
`tools/` 下有三支採集工具（`survey-sites.js` 快篩可採性、`harvest-images.js` 採集、
`apply-images.js` 套用）。實測品牌站分三類，只有前兩類抓得到圖：① Shopify 站
（`/products.json`）② 靜態站且 og:image 就是商品圖 ③ og:image 是全站通用圖或商品圖由
JS 載入（CANMAKE、ETUDE、CEZANNE、SHISEIDO…）。第三類唯一的例外是 CANMAKE：它是
WordPress 且 `wp-json` 開放，但**前 13 大品牌網域裡只有它是 WordPress，這招不通用**。
採集器刻意只產出提案不直接寫入，因為品名相似度比對必然誤判（實際踩過：配到男士線、
mini 版、組合包、品牌 banner、上妝後膚色特寫），**套用前一律把圖下載目視確認**。

### article-db is ALSO a two-repo split — same trap as globe-invest
`article_db/index.html` in this repo is the **dev-source copy only**. Railway's
`articlebase.up.railway.app` actually builds from a wholly separate GitHub repo,
`Playboy769/article-db-api.git`, which this repo already has registered as git remote
`article-db` (check with `git remote -v`). That repo has its own independent history — it is
**not** a fork or mirror set up via CI, just two copies kept in sync by hand.

Discovered 2026-07-07: a bugfix was committed and pushed to `origin` (this repo) and looked done,
but `articlebase.up.railway.app` never updated because Railway deploys from `article-db-api`, not
from this repo. Confirmed by diffing `article_db/index.html` against
`git show article-db/main:index.html` — they were byte-identical (mod line endings) except for
the missing fix, meaning the two copies really had been hand-synced up to that point.

**Whenever you edit `article_db/index.html`, `app.py` or `auth.py`: after committing here, run
`scripts/sync-article-db.ps1`** to push the same content to the `article-db` remote's `main`
branch — otherwise the live site silently stays on the old version indefinitely. `auth.py` was
added to the script's scope on 2026-07-30: it had been excluded, which meant syncing `app.py`
alone could ship a call into a function the deployed `auth.py` didn't define and 500 every
request. The script
fetches `article-db`, checks out its `main` into a throwaway worktree, copies the file in, and
lets `git status`/`git diff` inside that worktree (not a hand-extracted blob comparison) decide
whether there's a real change — so line-ending normalization follows the target repo's own git
config instead of getting mangled. It shows a diff and prompts before pushing; pass `-DryRun` to
only preview. It does not touch or push `origin` — commit here as usual first.

**`app/GlobalEco`, `app/InvestFrame`, `app/CausalFrame` are dev-source copies only — the
Dockerfile above does NOT deploy them.** The versions that actually go live are the mirrored
copies inside `globe-invest/app/`. Editing one side and forgetting the other is a real,
already-happened bug: an unrelated "fix sea routes" commit once silently dropped a commodity
and mislabeled another in GlobalEco's oil-price panel, and it went unnoticed for ~2 weeks
because nothing diffed the two repos.

**Whenever you edit GlobalEco / InvestFrame / CausalFrame: run
`scripts/sync-globe-invest.ps1`** to copy the change into `globe-invest/app/`, then commit +
push **both** repos (`origin` here, and `globe-invest`'s own `origin`). Don't rely on memory to
keep them in sync — the script diffs before copying.

### Known divergence — do not blind-sync these
`globe-invest/app/options`, `/warning`, and `/research` also started as copies of root-level
files (`options_guide.html` [now `projects/options_guide.html`], the old warning-radar HTML
[now `projects/market-warning-radar/`], and the MU analysis report [now
`research/mu-analysis-2026q3/`]). As of 2026-07-01, `options` is still identical; `warning`
and `research` have diverged into genuinely different content (different structure/theme, not
just "a few commits behind"). Don't add these to the sync script or overwrite either side until
a human reconciles which version is current.

### Another one: projects/brownian-motion-simulator
`globe-invest/app/brownian/index.html` (added 2026-07-01, deployed as the "Brownian Motion" work
on the OutsideFramework Works page) is a copy of `projects/brownian-motion-simulator/index.html`.
Same rule as above — it's **not** in the sync script. Edit the `projects/` copy for dev/testing,
then manually re-copy to `globe-invest/app/brownian/index.html` if it changes, and commit + push
both repos.

## Directory map

- `app/` — dev-source for the four "outside framework" apps (see table above)
- `globe-invest/`, `my-slide/`, `structural_holes/`, `sector-rotation-system/`, `twchips-report/`,
  `chart-tools/` — **separate git repos**, nested here for convenience. (`chart-tools/` was
  split out of `projects/chart-tools/` on 2026-12-03 with `git subtree split`, history kept;
  remote `Playboy769/chart-tools` (private), local only — no deployment; listed in `.gitignore`.) Never `git add` their contents into
  this repo; they manage their own history.
- `twchips/` — **not this repo's or the user's project**: a read-only local reference clone of
  the third-party library [catcat222222/twchips](https://github.com/catcat222222/twchips) that
  `twchips-report/` depends on via pip (`requirements.txt`: `git+https://github.com/catcat222222/
  twchips`). Kept purely for reading/debugging its source — never `git add` it, and there is no
  Railway deployment tied to this folder (that's `twchips-report/`).
- `article_db/` — tracked in this repo as dev-source, but deployed from the separate
  `article-db-api` repo (remote `article-db`) to `articlebase.up.railway.app` — see deployment
  topology section above, must be pushed to both
- `projects/` — standalone tools/apps not part of the outside-framework family (stock analyzer,
  tech value screener, food calorie lookup, market warning radar, options guide, brownian motion
  simulator — the last one is also deployed via `globe-invest/app/brownian`, see above).
  ⚠️ 這個資料夾底下**有兩個是真的有部署的服務**，不要當成純本機工具：
  `gaoye-mock-exam/` 與 `cosmetics-codex/`，兩者都靠 `railway up` 上傳（見上方拓撲）
- `research/` — one-off analysis writeups (e.g. earnings-call breakdowns), not living apps
- `archive/` — superseded/legacy material kept for reference, not maintained
- `RR4/`, `RR5/`, `EMA Bias Model/` — active personal trading/VBA projects, not part of the web
  app suite. Left at the repo root deliberately — do not reorganize without asking.
- `shared-vba/` — VBA modules shared **verbatim** between the standalone `SEC-Filing-Fetcher`
  workbook and the RR4 workbook's "Company research" integration
  (`modHttp`/`modJsonUtil`/`modPrices` + the headless readers `modSECData`/`modMOPSData`).
  `shared-vba/` is the source of truth; push into both `.xlsm` with
  `scripts/sync-shared-vba.ps1` (programmatic `CodeModule.AddFromString`, **never** the VBE
  "Import File" menu — ANSI mojibake). See `shared-vba/README.md` and the plan/audit under
  `RR4/company-research-*`.
- `scripts/` — maintenance scripts: `sync-globe-invest.ps1` (GlobalEco/InvestFrame/CausalFrame →
  globe-invest/app/), `sync-article-db.ps1` (article_db/index.html → article-db-api remote),
  `sync-shared-vba.ps1` (`shared-vba/*.bas` → SEC-Filing-Fetcher + RR4 workbooks),
  `sync-sankey.ps1` (`chart-tools/sankey-diagram.html` → `globe-invest/app/sankey/`, vendor paths rewritten to CDN)

## Commit hygiene

Keep commits scoped to one concern. Several regressions in this repo's history came from
otherwise-correct commits that also carried an unrelated, unreviewed change (e.g. a routing-fix
commit that happened to rewrite the oil-price panel and dropped a field). If a change touches an
unrelated file, split it into its own commit even when working fast.

## Workflow preference

This repo is iterated on fast and pushed directly to the default branch on both `origin` and
`globe-invest` — note `globe-invest`'s default branch is **`master`**, not `main`
(`structural-holes` and `article-db` both use `main`) —
that's a deliberate choice for solo-project velocity, not an oversight. Don't propose branch
protection or PR gating; instead lean on the sync script above and `globe-invest`'s CI
(`.github/workflows/ci.yml`, runs `node --check` on push) as lightweight safety nets that don't
block pushes.

## Earnings Call 分析框架（常態功能）

**觸發**：使用者說「分析 XX earnings call」（或同義說法）時，依本框架執行。範本源自
`research/jnj-analysis-2026q2/JNJ_FY2026Q2_Analysis/JNJ_FY2026Q2_Analysis.html`（以 JNJ 為準，
AAOI/ATI/AXTI 交叉驗證）。

> **範本評選紀錄（2026-08-12）**：舊範本 MU 經複查發現供應鏈 tab 完全缺失（只有 9 個
> tab，且是框架自己的範本源）。派 10 個子代理對當時已確認 10-tab 完整的候選報告逐篇評分
> （標準：① 10-tab 結構完整度＋6 張必備圖全齊、② 分析深度與雙層互證/留白反推落實程度、
> ③ 視覺與版面規範遵循度，各 1–10 分），JNJ 27/30 奪冠（AAOI、ATI 並列 26/30 次之，
> AXTI 25/30）。評選同時揪出一個系統性問題：10 篇候選裡有 8 篇的區塊 margin-bottom
> 實際只有 10–14px，明顯低於下方視覺鐵則規定的 16–20px——只有 JNJ／ATI 兩篇真正達標，
> 見下方視覺鐵則一節的具體參考值。MU 本身已比照下方「7 家修正至 10-tab」流程補齊供應鏈
> tab，見鏡像對表。

> **框架瘦身（2026-09-30，使用者決定）**：損益表、資產負債表、現金流量、估值觀察四個財報導向
> 量化 tab 整個從框架移除，量化層只剩「業務部門」，全檔由 10 個 tab 縮成 **6 個 tab（質化 5＋
> 量化 1）**。連帶調整：互證對照表改放風險矩陣 tab 收尾、採購承諾改放供應鏈 tab、台股月營收與
> 折線圖改放業務部門 tab、DSO／未開始租賃／客戶預付款／利息保障倍數不再追蹤。**只適用新報告，
> 不回溯既有報告**；範本源 JNJ 與既有報告仍是舊版 10 tab，取範本時忽略其損益表／資產負債表／
> 現金流量／估值觀察四個 tab 即可。

### 輸入與輸出

- **輸入**（放進 `research/<ticker>-analysis-<fyQ>/` 根目錄）：
  `<TICKER> Qn Earnings Call Script.md`（逐字稿）＋ `<TICKER> Qn 10-Q Key Data.md`
  （財報關鍵數據；標準配置）；如有法說會簡報 PDF 一併保存。
- **SEC filings 交叉查詢（製作前必做）**：先自動從 SEC EDGAR 抓該公司的
  Form 4（內部人交易）、10-Q、10-K（外國發行人改抓 20-F），抓不到或非 SEC 申報公司
  才詢問使用者是否能提供。EDGAR 用官方 API
  （`https://data.sec.gov/submissions/CIK##########.json` 與 full-text search），
  查詢時帶 User-Agent。查到的檔案摘要存入同資料夾（如 `<TICKER> 10-K Supply Chain Notes.md`）。
  - Form 4 → 法說會前後的內部人買賣納入**風險矩陣/訊號解讀**（管理層信心交叉訊號）。
  - 10-K/20-F/10-Q → 供「供應鏈」tab 與「業務部門」tab 數字覆核。
  - **若標的為美國公司或 ADR**：額外抓過去 6 期 10-Q（非僅本季）的**分部資訊（segment）附註**，
    拉出各 BU 逐季營收與利潤率趨勢，不要只停留在單季 QoQ／YoY 兩個對比點。
- **台股標的的資料抓取（2026-08-14 起）**：標的為台股上市/上櫃公司時，沒有 SEC filings 可用，
  改走下面兩個來源，**兩個都要用、不是二選一**。這條同時適用完整 6-tab 報告與 Fallback 模式。

  1. **MOPS 公開資訊觀測站（主來源）** — 用 WebFetch 直接讀線上頁面即可，**不需要下載檔案**：
     - **合併財報（附註為主，只取與業務部門、供應鏈直接相關的部分）**：
       `https://mopsov.twse.com.tw/server-java/t164sb01?step=1&CO_ID=<代號>&SYEAR=<西元年>&SSEASON=<1-4>&REPORT_ID=C`
       —— 實測 3017 從 FY2022 到 2026Q2 逐季逐年都抓得到，含部門資訊、承諾及或有事項
       （採購承諾）、關係人交易等附註，業務部門與供應鏈 tab 靠這支。
     - **月營收**：`https://mopsov.twse.com.tw/nas/t21/sii/t21sc03_<民國年>_<月>.html`
       （上櫃改 `/otc/`）。民國年＝西元年−1911。
     - **年報（股東會年報）**：供「主要客戶及供應商」（占進貨/銷貨 10% 以上）、產銷量值、
       生產設備、轉投資 —— 供應鏈 tab 的主力來源。⚠️ 台灣年報慣例把客戶匿名成
       「客戶A/客戶B」，拼不出真名時標註信心度，不要用媒體推測冒充 filing 揭露。
     - **內部人持股轉讓事前申報**：等同美股 Form 4，一樣納入風險矩陣的管理層信心訊號。
  2. **政府資料開放平台 / TWSE Open API（輔助交叉驗證）** — `https://openapi.twse.com.tw/v1/`，
     目前只用 `/opendata/t187ap05_L`（月營收彙總）。用途是**覆核 MOPS 抓到的月營收數字**，
     不是取代它。

  ⚠️ **兩個已實測踩過的坑，抓取時一律照做**：
  - **openapi 的全市場單一 JSON 會被 WebFetch 截斷**：實測 `t187ap05_L` 只讀到公司代號
    2374 就斷了，3017 完全沒出現在回應裡。**用 WebFetch 讀這類全表端點查個股就是不行**，
    個股一律走 MOPS 對應頁面。
    > ⚠️ **2026-09-05 更正**：這是 **WebFetch 的限制，不是端點本身的**。同一天實測
    > `curl -s "https://openapi.twse.com.tw/v1/opendata/t187ap45_L" -o t45.json` 抓下
    > 2.4MB 完整回應、1,226 筆全在，3017 也查得到。所以要用這類全表端點時，
    > **改成 curl 落地成檔再本地解析**（注意 Windows 主控台會用 cp950 解碼，Python 讀檔
    > 要明確指定 `encoding='utf-8'`），不要因為這條就直接放棄 openapi。
  - **MOPS 寬表逐欄擷取會串行**：實測 3017 月營收頁，「當月營收」與「累計」欄正確，但
    「去年同月營收／去年同月增減%」被讀成隔壁列的數字（回報 +5.51%，實際約 +57.4%）。
    **每個單月數字都要用累計欄反算交叉驗證**（本月累計 − 上月累計 ＝ 本月單月），
    對不上就重抓或改用另一個來源，不要直接把擷取結果寫進報告。

- **台股月營收輔助判斷（2026-08-14 起，台股標的必做）**：台股有美股沒有的月頻揭露，
  且公告時間遠早於季報，是「Earnings Cycle 概念框架」裡最接近 Execution 當下的可觀察訊號。
  台股報告一律額外做這一段，放在**業務部門 tab**（與各 BU 逐季趨勢圖並列）：
  - 抓**季報主軸期別往前推 24 個月**的月營收，畫成 `line-chart`（單月營收走左軸、
    YoY% 走右軸），⚑ 解讀註明資料來源為 MOPS 月營收頁哪一年月。
  - **季報結束後、報告產出前已公告的月份要一併納入**，並明確標示「這是季報期間之後的
    最新月份，尚未被任何一期財報涵蓋」—— 這正是超額資訊所在，不要因為它不在財報裡就略過。
  - 至少要回答一個問題：**最新月營收的動能，是支持還是打臉管理層在法說會給的下季展望？**
    這條要收進「風險矩陣」tab 收尾的互證對照表，左欄管理層展望、右欄月營收實績。

- **輸出一份合併的單檔 HTML**（tab 導覽、沿用既有 CSS 元件庫：
  `.tabs`/`sw()`、`.card`、`.stat-box`、`.risk-item`/`.risk-badge`、`.qa-item`/`toggleQA()`、
  `.kpi-row`/`.kpi`、`tr.section-head`、`.bu-card`、`.cf-row`、`.bar-row`）：
  - `<TICKER>_FYxxQn_Analysis/<TICKER>_FYxxQn_Analysis.html` —
    **質化 5 tabs ＋ 量化 1 tab（業務部門）共 6 個 tab，全部放在同一個檔案裡**

> **合併是強制步驟，不是選項。** 質化層與量化層可以分開起草（分開寫比較好控制品質），
> 但**交付前必須合併成上面那一個 `_Analysis.html`**，且合併後**不得留下獨立的
> `_Financials.html`**——研究資料夾與 `globe-invest/app/research/` 兩邊都只能有一個檔案。
> 理由有三：① `globe-invest/app/research/` 十幾篇既有報告全部是單檔多 tab（舊版 10 tabs），兩檔版本會
> 破壞一致性；② OutsideFramework 的 Works 卡片**一張只指向一個 URL**，拆兩檔會有一半內容
> 沒有入口、永遠不會被點到；③ 本框架的核心要求「雙層互證」（見下方分析手法）在讀者需要
> 切換檔案時形同虛設。
>
> **合併作業清單**（漏掉任一項就會壞版面或壞分頁）：
> 1. 把量化層 `<style>` 裡多出來的元件（`.kpi-row`/`.kpi*`、`tr.section-head`、`.bu-*`、
>    `.bar-*`）併進質化層的 `<style>`。
> 2. 業務部門 tab 按鈕接在 `sw('risk',...)` 那顆之後（量化層只有這一個 tab）。
> 3. 業務部門的 `<div id="panel-...">` 貼在 `.footer` 之前，並把原本量化首頁的
>    `class="panel active"` 改回 `class="panel"`（`active` 全檔只能有一個，否則兩個 panel
>    會同時顯示）。
> 4. **class 名稱衝突自檢**：合併後全檔搜尋 `class="... panel"`，確認沒有任何非分頁元素
>    誤用 `panel` 這個 class——曾發生 `.tech-card.panel`（panel-level 封裝卡片）被
>    `.panel{display:none}` 吃掉、並被 `sw()` 當成分頁的狀況，已改名為 `.tech-card.pnl`。
> 5. 更新 `<title>`、`.page-header` 的 h1／p（p 要列出全部 6 個 tab），並**刪除兩檔時代的
>    互相指路文字**（「請見同系列 XXX_Financials」「詳見同系列 Analysis 報告的…」之類）。
> 6. 合併後在本地 launch.json port 逐一點過 6 個 tab，確認每次只有一個 panel 顯示、
>    Sankey 在切到「供應鏈」分頁後有畫出來、console 無錯誤、無橫向溢出。

### 質化層（tabs 1–5）

1. **Q&A 問答分析** — 開頭 3 個 stat-box（分析師提問數／核心問題數／邏輯缺口數）；
   每位分析師一張可折疊卡片：問題核心 → 管理層回應 → ⚑ 邏輯缺口/注意/觀察；
   卡片底部必附溯源框（供覆核）。本 tab 的本質是**話術偵測**，不是複述。
   **溯源框（`.orig-box`）規則（2026-11-26 起改為摘要，取代舊的「逐字貼原文」）**：每一位
   分析師的卡片都必須有，不可只做第一位、後面省略。內容固定三項：自撰的問答摘要（用自己的話
   寫，不沿用原文句子）、來源連結、頁碼或段落索引。**不貼整段逐字稿原文**——報告會部署到網站
   並進 git，整段照貼就是重製他人著作；每個來源最多保留一句 15 個英文詞以內的短引。存進研究
   資料夾的法說會 `.md` 檔同樣只放自撰摘要＋來源索引，下載的原始檔不進 git。既有舊報告不主動
   回溯。
2. **本季特殊交易/事件深度拆解**（可替換槽：JNJ=Firefly Bio 併購整合、PANW=併購整合、
   AMD=認股權證、MU=SCA 長約）—
   四象限彩色卡片（規模/期限/財務承諾/尚待驗證）＋「核心疑問」盡職調查式追問清單收尾；
   有價格區間或利弊時用天花板/地板橫條與雙欄立場對照（對公司 vs 對客戶）。
   **資料中心專案融資條款（2026-08-13 起新增追蹤重點，泛用項目）**：若標的有重大資料
   中心/AI infra 資本支出，本 tab 額外納入融資結構（自有資本／合資 JV／SPV／租賃）、
   承諾金額、擔保條款、資產負債表認列方式（合併／表外）、對應的資本支出與自由現金流
   影響。來源：10-Q/10-K「Debt」或「Variable Interest Entities」或「Commitments」附註，
   輔以法說會逐字稿與簡報提及的合資/融資安排。非資料中心資本支出型公司則寫「無此資料/
   不適用」，不必額外著墨。
3. **技術與產品線（或業務平台）** — BU 營收橫條圖（QoQ%、佔比）＋分類卡片網格
   （技術節點或平台支柱，列時程/認證狀態）＋長期需求場景的因果鏈敘事。
4. **供應鏈** — 從 10-K/20-F/10-Q 提取的**全部**零組件供應鏈關係結構化列出：
   上游供應商（零組件/材料/設備，含集中度與單一來源風險）、下游客戶（含 10% 以上
   集中客戶揭露）、代工/封測外包關係；以上下游關係圖或分層卡片呈現，每項標注出處
   （哪份 filing 哪個 Item）。無 filing 可用時（非 SEC 申報公司、使用者無法提供），
   改用逐字稿＋公開資訊盡量拼出，並明確註記來源限制與信心度較低。
   - **採購承諾（purchase commitments，2026-09-30 起由資產負債表 tab 搬入）**：來源：
     10-Q/10-K「Commitments and Contingencies」附註的 unconditional purchase obligations
     （台股：MOPS 合併財報附註「重大承諾事項」），依到期年度分層記錄（如 <1 年／1–3 年／
     3–5 年／3 年以上）；承諾對象若與本 tab 已揭露的特定供應商重疊，在同一張表內直接加註
     對應關係。缺資料明確寫「無此資料/不適用」，不可略過不提。
   - **關係圖畫法**：上下游關係（含營收流向/股權結構等其他 Sankey 適用的關係）用
     `chart-tools/sankey-diagram.html`（chart-tools 工作台裡的「Sankey 流向圖」）這個工具產生，
     不要每次手刻。流程：① 讀 filing 萃取節點/連結，整理成該工具吃的 JSON
     `{"nodes":[{"id","label","color"}],"links":[{"source","target","value"}]}`（value 用估計
     的相對規模即可，工具會自動依最大值縮放，不需要換算成固定像素）；② 開
     `chart-tools`（launch.json 設定名稱同名，port 8158，`#sankey-diagram`）的 JSON 分頁貼上/套用
     （或「貼上／配色」分頁直接貼三欄「來源｜目標｜數值」表格），
     檢查關係與顏色無誤；③ 在 JSON 分頁按「產生嵌入代碼」，複製產出的唯讀
     `<div>+<script>` 區塊；④ 貼進該公司 `Analysis.html` 的「供應鏈」tab，包在 `.card`
     裡即可 —— 這段嵌入代碼是自包含的，會自動偵測並注入 **D3（`d3@7` ＋
     `d3-sankey@0.12.3`，走 jsdelivr CDN）**，不需要另外修改 `Analysis.html` 的 `<head>`。
     每個節點/連結的數字來源仍要在旁邊文字註記出處（哪份 filing 哪個 Item），圖本身
     不取代那條「每表必註記」規則。
     > ⚠️ **chain-diagram 與 Sankey 兩張圖的節點必須是同一組實體**，不是「兩張都跟供應鏈
     > 有關」就算數——曾發生一篇報告 chain-diagram 畫「上游原料→產品線→下游客戶→終端
     > 應用」四層結構，Sankey 卻只畫「總營收→五大產品類別」的營收占比拆解，兩張圖談的
     > 根本是不同層級的實體，讀者會誤以為是兩套供應鏈。畫之前先確認兩張圖要用同一份
     > 節點清單。若供應鏈裡有法律/訴訟等例外支線（如產品責任訴訟牽動的原料商），可以在
     > chain-diagram 裡用不同顏色或虛線把那條支線從正常供應流視覺區隔開，不必為此拆成
     > 第三張圖。
     > ⚠️ 這個工具早期版本是 GoJS，2026-08 前的說明都寫 GoJS，**已經不對**。目前
     > 只剩兩處殘留：匯入時仍相容 GoJS 慣用的 `key/text/from/to/width` 欄位名，以及
     > 範例資料來源的註解。上面那組 JSON schema 本身沒變，照流程操作不受影響。
     > 另外要留意 Sankey 的 **D3 版**嵌入代碼依賴外部 CDN，離線或 CDN 掛掉時圖會是空白；
     > 下面 chart-tools 那十一種則完全零外部依賴。
     > **2026-12-03 起 Sankey 預設改用 Mermaid（sankey-beta）出圖**（工具列可切回「D3 編輯畫布」），
     > 此時「產生／複製嵌入代碼」產出的是已渲染好的**靜態 SVG（零依賴）**，另有「Mermaid 原始碼＋CDN」
     > 按鈕。側欄多一個 Mermaid 分頁，語法與節點／連結表格雙向同步。⚠️ Mermaid sankey 的 parser
     > **不接受中文節點名**（實測直接報錯），所以中文節點在語法裡以 `N1`、`N2`… 代號表示，對照與顏色記在
     > `%% ct-nodes` 註解，渲染後依節點順序換回原文並上色（Mermaid sankey 本身也沒有逐節點顏色設定）。
     > 編輯器本身 2026-12-03 起用 chart-tools 本地 `vendor/`（d3、d3-sankey、mermaid，離線可用），
     > 但**產出的 D3 嵌入代碼與「Mermaid 原始碼＋CDN」仍走 jsdelivr**（報告端沒有 vendor/）。
5. **風險矩陣**（收尾必備）— 高/中/低色彩徽章＋論證段落；至少一條是**獨創前瞻風險**
   （從分散答覆拼湊出的時間點/條款重疊，非管理層直接承認）；納入 Form 4 內部人
   交易訊號（若有）。
   **本 tab 收尾放「互證對照表」（強制交付物，2026-09-30 起由估值觀察 tab 搬入）**：左欄列
   管理層說法、右欄列可驗證的對應事實（本報告業務部門／供應鏈 tab 的數字，或 10-Q/10-K
   財報科目與附註原文，標明出處）。做法見下方「分析手法要求」的雙層互證。

### 量化層（tab 6，同檔）

量化層只有一個 tab：業務部門（BU 卡片＋逐季營收與利潤率趨勢；**量價拆分**：出貨量 QoQ 與
ASP QoQ 分離；台股再加近 24 個月月營收，見「台股月營收輔助判斷」）。

> **2026-09-30 移除**：損益表、資產負債表、現金流量、估值觀察四個 tab（連同 KPI 四宮格、
> 逐行 QoQ/YoY、GAAP/非GAAP 差異、FCF 橋接、比率表、隱含 P/E、DSO、未開始租賃、客戶預付款、
> 利息保障倍數）不再是框架要求。採購承諾改放供應鏈 tab，資料中心專案融資條款仍在特殊交易/
> 事件 tab（見質化層），互證對照表改放風險矩陣 tab 收尾。

**業務部門 tab 不能只有財務數字**（2026-08-09 起）：每個 BU 卡片除了營收/margin
趨勢，還要詳細解釋該業務**產品本身是什麼、用在哪裡、為何客戶需要它**——例如
「高溫合金鍛件用於噴射引擎熱段，須耐受攝氏 XX 度並維持單晶結構」這種產品層級
的說明，而不是只停留在「BU 名稱＋營收數字」。寫法比照「業務平台與計畫」tab 的
技術卡片深度，但聚焦在財務數字背後對應的具體產品/技術，做詳細拆解與解析
（材料/製程/認證門檻/下游應用場景等），必要時自行繪製示意圖輔助理解（例如
產品在終端系統中的位置、製程流程、材料結構示意），不要求一定要用
chart-tools 的固定圖表類型，手繪 SVG 說明圖在此屬於例外允許。**這條規則要求的深度必須
落在業務部門 tab 本身**，不能寫在「技術與產品線」tab 就當作兩邊都滿足——曾發生報告把
產品層級解說整段放在技術與產品線 tab，業務部門 tab 卻只留財務數字卡片，形式上兩個 tab
都有內容、但業務部門 tab 本身沒有落實這條規則。

**手繪 SVG 示意圖必須自查文字是否重疊**（2026-08-09 起）：chart-tools 產生的圖表
會自動算文字寬度避開碰撞（見 `_shared.js` 的 `textWidth`/`truncateToWidth`），但手繪
SVG 沒有這層保護，元素排太密、標籤字數估太窄都會讓相鄰文字疊在一起變得無法閱讀
——曾發生核燃料棒剖面圖裡兩根相鄰的棒子中心距只有 25px，但各自的標籤有 4-5 個
中文字（換算約 40-50px 寬），兩組標籤因此左右重疊。畫完手繪示意圖後，**目測抓
每一組相鄰文字的中心點距離，換算成中文字數 × 字級大小估寬度**（CJK 字元寬度約
等於字級，例如 5 個中文字在 font-size 10 時約佔 50px），確認相鄰文字之間留有間隔
再定稿；元素排列太密就加大間距或拆成上下兩行標籤，不要硬塞在同一水平線上。

量化層該搭什麼圖，見下方「圖表配置」專節（涵蓋全部 6 個 tab，不只量化層）。

### 圖表配置（6 個 tab 全適用，2026-08-09 起；2026-09-30 由 10 tab 縮減）

**這些圖一律用 `chart-tools/`（獨立 repo，見功能位置對照表第 8 節）的產生器做，不要手刻 SVG 或 CSS 長條。**
（本地 `chart-tools` :8158，入口頁列出全部十一種。手刻是這條偏好長期沒被落實的原因——
製表當下 46 篇報告裡只有 3 篇真的畫了折線圖。）

下表標 **必備** 的 tab **一定要有圖**，收尾清單會檢查；標「視情況」的依內容判斷。
**不要為了湊圖而畫沒有資訊量的圖**——一張只有兩根長條、旁邊文字已經講完的圖，
是在稀釋版面而不是幫助閱讀。

| tab | 畫什麼 | 工具 | 必備？ |
|---|---|---|---|
| 1 Q&A 問答分析 | 分析師提問主題分布（幾位問到同一件事） | `pie-chart` | 視情況 |
| 2 特殊交易/事件 | 合約期限、履約與交付時程 | `gantt-chart` | 視情況 |
| 2 特殊交易/事件 | 交易前後多面向對比（規模/期限/承諾/風險） | `radar-chart` | 視情況 |
| 2 特殊交易/事件 | 對價或財務承諾的金額拆解 | `waterfall-chart` | 視情況 |
| 2 特殊交易/事件 | 資料中心專案融資結構拆解（自有資本/JV/SPV/租賃） | `waterfall-chart` 或 `pie-chart` | 視情況 |
| 3 技術與產品線 | BU 營收橫條（QoQ%、佔比） | `bar-chart`（橫向） | 視情況 |
| 3 技術與產品線 | 技術節點、認證與量產時程 | `gantt-chart` | 視情況 |
| 4 供應鏈 | 上下游**結構**（誰供給誰、分幾層） | `chain-diagram` | **必備** |
| 4 供應鏈 | 上下游**流量**（線寬＝金額/比重） | `chart-tools/sankey-diagram.html` | **必備** |
| 4 供應鏈 | 客戶或供應商集中度 | `pie-chart` 或 `heatmap-chart` | 視情況 |
| 4 供應鏈 | 採購承諾依到期年度的時程 | `gantt-chart` | 視情況 |
| 5 風險矩陣 | 機率 × 衝擊矩陣 | `heatmap-chart` | 視情況 |
| 5 風險矩陣 | 各風險面向的強度輪廓（本季 vs 上季） | `radar-chart` | 視情況 |
| 6 業務部門 | 各 BU 營收／利潤率對比 | `bar-chart` | **必備** |
| 6 業務部門 | 各 BU 逐季營收與利潤率趨勢（金額左軸、比率右軸） | `line-chart` | **必備** |
| 6 業務部門 | 近 24 個月月營收與 YoY%（**台股專用**，金額左軸、YoY% 右軸） | `line-chart` | **台股必備** |
| 6 業務部門 | 量價拆分（出貨量 QoQ vs ASP QoQ） | `bar-chart`（並排） | 視情況 |
| 6 業務部門 | 部門 × 季度利潤率矩陣 | `heatmap-chart` | 視情況 |
| 6 業務部門 | 營收結構逐季轉移（誰在長、誰在縮） | `area-chart` | 視情況 |

**供應鏈 tab 兩張圖都要，分工要清楚**：`chain-diagram` 交代**結構**（有哪幾層、誰供給誰、
單一來源風險落在哪一層），Sankey 交代**流量**（線寬＝金額或比重）。兩張的節點命名要一致，
否則讀者會以為是兩套不同的供應鏈。沒有可量化流量時 Sankey 不要用猜的數字硬畫——
改在 `chain-diagram` 的連結標籤上寫明關係性質，並在圖說註明「無公開流量數據」。

**風險矩陣的畫法**：列＝風險項、欄＝時間窗口或衝擊面向，格值＝強度（如 1–5），
色階選「綠→紅」。這張圖是現行高/中/低 `risk-badge` 卡片的**補充而非取代**——
矩陣負責一眼看出風險集中在哪一格，論證仍然寫在卡片裡。

**回溯範圍**：本節只適用於**新報告**。既有 46 篇不主動回頭補圖，也不因 2026-09-30 的
框架瘦身回頭刪掉舊報告的損益表／資產負債表／現金流量／估值觀察 tab；日後若因其他原因
編輯到某一篇，才順手把那篇的手刻圖換成工具產出。不要為了套用本節而發起大規模改版。

#### 反查：手上有這種資料，該用哪個工具

上表是「哪個 tab 放什麼圖」，這張是反過來查——遇到上表沒列到的資料型態時看這張。

| 要畫什麼 | 用哪個工具 | 典型用途 |
|---|---|---|
| 逐季/逐年趨勢 | `chart-tools/line-chart.html` | 業務部門 tab 的 BU 逐季趨勢、台股月營收；金額走左軸、比率走右軸（右軸系列自動改虛線） |
| 類別比較 | `chart-tools/bar-chart.html` | BU 營收 QoQ、量價拆分、成本結構；並排／堆疊／百分比堆疊 × 直向／橫向 |
| 時程/區間重疊 | `chart-tools/gantt-chart.html` | 產能開出、客戶認證、長約履約期、採購承諾到期、專利到期；單一時間點用「里程碑」畫成菱形 |
| 占比分布 | `chart-tools/pie-chart.html` | 營收結構、成本結構、客戶集中度；中空比例可調 |
| 變動橋接 | `chart-tools/waterfall-chart.html` | 對價或融資金額拆解、毛利率變動拆解 |
| 兩變數定位 | `chart-tools/scatter-chart.html` | 同業兩指標比較；可自動用中位數分四象限，氣泡面積正比於第三變數 |
| 矩陣／密度 | `chart-tools/heatmap-chart.html` | 部門×季度矩陣、風險矩陣、供應商集中度；**可直接從 Excel 複製整塊貼上** |
| 分層關係 | `chart-tools/chain-diagram.html` | 供應鏈上下游、產業鏈情狀、組織架構、因果鏈 |
| 占比隨時間轉移 | `chart-tools/area-chart.html` | 營收結構逐季變化、成本組成；堆疊／百分比堆疊／重疊三種模式 |
| 多維度輪廓比較 | `chart-tools/radar-chart.html` | 同業競爭力多指標對比、風險面向評分；單位不同時切「各維度各自正規化」 |
| 分布與離散度 | `chart-tools/box-plot.html` | 同業毛利率離散度等分布比較；也可只填五數摘要 |

> `.bar-row`／`.bar-fill` 這組手刻橫條在既有報告裡出現過 223 次，是最該改用 `bar-chart.html`
> 的一項；`.kpi-row` 四宮格則維持手刻（那是版面元件不是圖表，沒有做成工具）。

操作流程與 Sankey 一致：左側填資料 → 右側即時預覽 → 下方選輸出分頁 → 複製 → 貼進
`Analysis.html` 對應 tab 的 `.card` 裡。

**三項共通功能（2026-08-09 起；2026-08-12 新增的三個工具一併比照）**：

1. **貼上表格**：不要一格一格重打。直接從 10-Q／Excel 選取整塊複製，貼進工具的「貼上表格」
   欄位再按套用。解析器認得千分位、`%`、貨幣符號，以及 **`(1,234)` 括號負數**——財報的費用
   項用括號表示負數，沒處理的話整份損益表的費用會全部變成正的。`—` 與空白視為缺值。
   十一個工具裡只有 `chain-diagram` 例外（它走 JSON 而非表單）。
2. **跨圖配色一致**：同名系列在所有工具共用同一個顏色（存在 `localStorage`）。一篇報告六張
   圖以上，若不管它，「資料中心」會在每張圖拿到不同顏色。**換一篇報告時先按「清除配色記憶」**，
   否則會沿用上一家公司的對應。
3. **列印與色覺檢查**：每個工具的「配色檢查」面板會即時檢查目前顏色在灰階與三種色覺缺陷
   模擬下是否兩兩可辨，並提供「套用列印安全配色」。**預設調色盤是螢幕用的**，`#dc2626` 與
   `#2563eb` 灰階亮度只差 4，黑白列印會分不出來——報告要印或匯 PDF 時務必套用列印配色。
   列印調色盤前 6 色零問題；需要 7 個以上系列時面板會報警，該做的是拆圖而不是硬塞。

**兩種輸出擇一**：

- **靜態 SVG**：純 SVG，零 script、零外部連線。列印/PDF/離線都正常，預設用這個。
- **互動版**：同一張 SVG ＋ 一小段只做 hover 提示的 vanilla script，一樣零外部依賴。
  想讓讀者滑過去看逐點數值時才用。

兩者都不必改 `Analysis.html` 的 `<head>`，同一篇貼多張也不會互相干擾（每段嵌入代碼
帶自己的隨機 id）。因為圖形是實體 SVG 而不是 JS 當場算出來的，貼在還沒被點開的
`display:none` 分頁裡也不會有畫不出來的問題——這點跟 Sankey 不同，Sankey 是 JS 依
容器寬度重畫，才需要那套 observer/輪詢的保險。

⚠️ 圖本身**不取代**「每表必註記」規則：每張圖旁邊仍要有一條 ⚑ 人工解讀，並註明
數字出處（哪份 filing 哪個 Item）。

#### Mermaid 引擎（2026-12-03 起，預設）

`line`／`bar`／`gantt`／`pie`／`scatter`／`radar`／`chain-diagram` 七個工具左側多了「繪圖引擎」
（Mermaid／原生 SVG）與「Mermaid 語法」框，**預設 Mermaid**，選擇依工具存在 localStorage
（`chart-tools:engine:<kind>`）。`waterfall`／`heatmap`／`area`／`box-plot` Mermaid 沒有對應圖型，維持原生。

- **架構**：`_mermaid.js`（`CTM`：引擎切換、語法框、渲染、兩種輸出、YAML frontmatter）＋
  `mmd/<kind>.js`（各工具的 `toMermaid`／`fromMermaid`／`check`／`warn`；`bar` 與 `line` 共用 `mmd/xy.js`）＋
  `vendor/mermaid.min.js`（**11.17.2 放在 repo 本地**，離線可用；升級時換檔並改 `_mermaid.js` 的 `VERSION`，
  CDN 版嵌入代碼的網址跟著它走）。工具頁本身只動了五處：載入 script、`render()` 結尾 `MM.refresh()`、
  `writeOutput()` 開頭交給 `MM.writeOutput()`、PNG 匯出改用 `MM.exportTarget()`、檔尾 `CTM.attach()`。
- **雙向同步**：改表單重寫語法框；直接改語法框（停 0.45 秒）會解析回填表單。表單有、Mermaid 沒有的欄位
  （單位、圖說、甜甜圈比例、原始座標範圍…）存在 `%% ct-<key>: {json}` 註解裡，Mermaid 會忽略、回填時取回，
  所以來回轉換不掉資料（七個工具實測原樣回填後語法逐字不變）。
- **兩種輸出**：「Mermaid 靜態 SVG」＝已渲染好的 SVG（零 script、零外部連線，跟原生靜態版同一條規則，**報告預設用這個**）；
  「Mermaid 原始碼＋CDN」＝原始碼＋jsdelivr 的 mermaid，開啟時當場渲染（`mermaid.render` 在 body 上量字，
  貼在 `display:none` 分頁裡也畫得出來），之後好改但**離線或 CDN 掛掉會空白**，要列印就用靜態版。
  寬度超過 1,100px 的圖（關係圖常見）兩種輸出都會保底縮放 60%、外層改橫向捲動，不硬縮到字看不見。
- **Mermaid 表達不了時自動改用原生並在引擎區塊說明原因**（偏好保留，設定改回就切回 Mermaid）：
  長條圖**多系列**（xychart 的多組 bar 會疊在同一位置互相遮住，不會並排或堆疊——實測）、折線圖有**右軸系列**
  或**缺值**（無法斷線）、雷達少於 3 個維度。只會打折扣但仍可畫的情況（甜甜圈、參考線兩側比例尺不同、
  各維度正規化換算成 0–100 等）顯示橘色警告，照畫。
- **各圖的轉換重點**：pie 一律由大到小畫，`pieN` 顏色依名次給；gantt 的 `2026-Q3` 寫法換成期間首日、
  原始寫法存在 `%% ct-dates`，逐項顏色靠 `themeCSS` 的 `[id$="-ctN"]`（Mermaid 會把 rect id 寫成
  「svg id-任務 id」）；scatter 換成 quadrantChart，座標以參考線為中點分兩段線性映射到 0–1，象限歸屬跟原生一致但
  軸上沒有刻度；chain-diagram 換成 `flowchart LR`（每層一欄——原生是由上到下，但 subgraph 有連結跨出去時
  Mermaid 會忽略裡面的 `direction`，由上到下排會攤成 2,000px 寬的一長排），分支用 `style`／`linkStyle` 上色，
  虛線分支用 `-.->`，圖例畫成最下面一列方框。
- ⚠️ **關係圖圖例不要用膠囊形 `(["…"])` 節點**：Mermaid 會把它畫成數萬個座標的路徑，單張 SVG 從 40 KB 暴增到 177 KB。
  另外渲染結果的幾何屬性一律把小數收到 2 位（`slim()`），否則座標動輒 13 位小數。

### 分析手法要求

- **雙層互證**：質化 tabs 的每個關鍵敘事判斷，須找到可驗證的對應事實印證——優先用本報告
  「業務部門」tab 的 BU 營收／利潤率／量價與台股月營收、「供應鏈」tab 的採購承諾；本報告沒有
  對應 tab 的財報科目（損益表／資產負債表／現金流量已不再有專屬 tab），直接引用 10-Q/10-K
  科目或附註原文並標明出處。**「風險矩陣」tab 收尾放一張互證對照表，這是強制交付物、不是
  視情況加選**——2026-08-12 評選新範本時發現，10 篇已確認 10-tab 完整的候選報告裡仍有
  2 篇整篇找不到這張表，對照關係雖然散落在各 tab 裡但沒有收攏成表，算沒有落實。左欄列
  管理層說法、右欄列對應的事實驗證。**範本 JNJ 的做法值得學：不是每一列都要驗證成功
  才能上表**——JNJ 把「法說會全程沒提到訴訟」這件事本身也當一列放進表裡，右欄對應
  10-Q 揭露的訴訟費用與準備金，等於把「管理層的沉默」也收進同一張驗證表，而不是只挑
  講出來、驗證得過的敘事上表。**範例**：「供應鏈」tab 揭露的長約供應商 → 同 tab 的採購
  承諾金額應找得到對應分層數字；管理層強調「某產品線需求強勁」→ 業務部門 tab 該 BU 的
  營收 QoQ 與量價拆分應同向；台股管理層下季展望 → 最新月營收動能；資料中心資本支出若對外
  宣稱「輕資產／合資分攤」→ 「特殊交易/事件」tab 揭露的融資結構應為表外或 JV 認列，而非
  全額併表負債。
- **留白反推**：把管理層「沒說的」當訊號（不拆客戶身份 → 反推客戶集中）；能反推的數字要反推。
- **每表必註記**：任何數字表格旁配一條 ⚑ 人工解讀，不讓表格自己說話。
- **Fallback 模式**（無逐字稿，如 SUMCO）：省略 Q&A tab、風險矩陣標題註明資料限制，
  退化為純財報＋財測推導。**台股標的走 Fallback 時，資料來源改用 MOPS ＋ 政府資料開放平台
  （見上方「台股標的的資料抓取」），並一律加做月營收輔助判斷**——少了逐字稿這層，月頻
  營收就是唯一能反推管理層口徑是否兌現的高頻證據，不做等於整份報告只剩落後指標。
- **視情況加選**：EN/繁中雙語切換（PANW/AMD 有）、供給瓶頸嚴重度排序（DELL）、
  CEO 語言風格分析（PANW）。
- 頁尾標註「僅供資訊參考，非投資建議」。

### 視覺鐵則（2026-07-15 起適用所有報告）

**一律純白底＋高對比深色字**：整頁背景與所有卡片/區塊都用純白（`#fff`）底、
深色（`#111`–`#333`）文字。顏色只准用在：徽章（badge）、邊框、左側色條、小面積
強調元素。**禁止在飽和彩色底（橘/綠/紫/藍等）上放深色或低對比文字**——這曾造成
整批報告文字難以閱讀。既有深色主題報告遇到修改時應順手轉為白底。

**區塊之間一律留白，不准零間距貼在一起**（2026-08-09 起）：`.card`／`.tbl-wrap`／
`.note`／`.chart-wrap`／`.bu-grid`／`.tech-grid`／`.quad-grid`／`.pie-row`／
`.stat-row`／`.kpi-row`／`.risk-item` 這類區塊級元件，`margin-bottom` 一律抓
16–20px（`.divider` 前後留白更大，抓 20–22px）；曾發生 `.note` 只寫了
`margin-top`、漏了 `margin-bottom`，導致它與下一個標題／表格零間距貼在一起，
版面看起來很擠。新增元件時比照抓同一個量級的 `margin-bottom`，不要各自隨意
決定間距大小。

> ⚠️ **這條規則長期沒被落實**：2026-08-12 評選新範本時複查了 10 篇已確認 10-tab 完整
> 的候選報告，8 篇的區塊級 `margin-bottom` 實際只有 10–14px（`.divider` 常常只有
> 14px），系統性低於這裡寫的 16–20px／20–22px，只有範本 JNJ 與交叉驗證的 ATI 真正
> 達標。新報告或修改既有報告時，直接抄 JNJ／ATI 兩篇的實際 CSS 數值，不要憑感覺抓。

### 分析完成後強制同步與上架（缺一不可）

每次完成一份 earnings call 分析後，**收尾必做**下面五件事，做完框架本身的內容不算完工：

0. **合併**：確認質化 5 tabs 與量化 1 tab（業務部門）已合併成單一 `<TICKER>_FYxxQn_Analysis.html`
   （依上方「合併作業清單」六項逐項核對），且研究資料夾內**沒有殘留 `_Financials` 資料夾或檔案**。
   合併沒做完就往下走，後面的鏡像與上架都會是錯的。
0.5. **必備圖到齊＋互證對照表到齊**：對照「圖表配置」表逐項確認 4 張必備圖都在——供應鏈
   tab 的 `chain-diagram` 與 Sankey（兩張，**節點命名要一致**）、業務部門的 BU 對比長條圖與
   BU 逐季趨勢折線圖。**台股標的再加第 5 張必備圖：業務部門 tab 的近 24 個月月營收折線圖**
   （見「台股月營收輔助判斷」）。同時確認**每張圖旁都有一條 ⚑
   人工解讀並註明出處**（哪份 filing 哪個 Item），**風險矩陣 tab 收尾有互證對照表**（見
   分析手法要求一節，這是強制交付物），以及**全篇沒有殘留手刻的 `.bar-row`／`.bar-fill`
   或手寫 `<svg>` 圖表**（版面元件如 `.kpi-row`、`.quad-grid` 不在此限，示意圖類例外見
   量化層一節）。缺圖或缺表就回頭補，不要先鏡像上架——線上與本地一旦分歧，後面兩步就白做了。
   同時確認**兩項必備追蹤重點**已列入對應 tab：採購承諾（供應鏈 tab）與資料中心專案融資
   條款（特殊交易/事件 tab，泛用，不適用時寫「無此資料/不適用」），缺資料一律明確寫
   「無此資料/不適用」而非略過不提（此規則只適用新報告，不回溯既有 46 篇）。
1. **鏡像**：把那一份 HTML 複製到 `globe-invest/app/research/`，檔名與資料夾內原檔名一致、直接攤平
   （不建 `<ticker>` 子資料夾），與現有十幾篇報告的擺法一致。這一步就是「Research 報告」鏡像對
   （見上方「鏡像對」表）唯一的同步方式，沒有 sync script。
2. **上架 OutsideFramework Works**：在 `app/OutsideFramework/index.html` 的 Works → Earnings Call
   底下，找到產業/類別最貼近的既有 `<div class="wk-group-title">` 分組（找不到就新建一組），
   仿照鄰近卡片格式新增一張 `.wk-card`，連結指向
   `https://globe-invest.up.railway.app/research/<TICKER>_..._Analysis.html`；同時把該公司的
   下次財報日期加進 `EARN_DATES` 陣列（依日期遞增排序插入正確位置），並在新卡片的 `.wk-info`
   內加對應的 `.wk-next-earn` 行（見該區塊上方的 Maintenance 註解）。
   **改完 `EARN_DATES` 一定要對 `index.html` 內嵌腳本跑 `node --check`**（每個物件之間要有逗號，
   漏一個整頁腳本都不會執行，見檔尾「事故紀錄」2026-10-04）。**新卡片務必帶
   `data-published="YYYY-MM-DD"` 屬性**——Timeline 頁面（`#page-timeline`）沒有獨立資料來源，
   完全是 `buildTimelineRows()` 在讀取 `#page-works` 下所有帶 `data-published` 的 `.wk-card`
   自動產生排序清單，漏了這個屬性等於這篇報告不會出現在 Timeline。上架後應打開 Timeline
   頁面確認新報告有出現在清單最上方，而不是假設它會自動生效。
3. **兩邊都要 commit + push**：本 repo（origin）內，research 原始檔案（含新增的
   `.claude/launch.json` 本地預覽 port，若有）與 OutsideFramework 上架異動依 Commit hygiene
   規則切成獨立 commit；`globe-invest/app/research/` 的鏡像檔案則在 `globe-invest` 自己的 repo
   另開一個 commit。兩個 repo 都要 push——只 commit 不 push、或只做了鏡像沒上架、或上架了但
   忘記 push globe-invest，都算這篇報告還沒真正上線。

## Earnings Cycle 概念框架（白板筆記，2026-08-02）

這是 earnings call 分析背後的思考模型，不是操作步驟——上面「Earnings Call 分析框架」講的是
**怎麼做**一份分析，這裡講的是**為什麼**要那樣做。用途：分析時判斷哪個 tab 該深挖、哪段
管理層發言屬於「舊資訊」該打折扣、哪段才是真正有增量的 guidance。

核心論點：財報公布的數字是落後指標，超額資訊藏在「客戶意圖 → 下單承諾」與「CEO guidance →
下一輪客戶意圖」這兩段還沒被財報證實的區間裡。循環的 7 個步驟：

1. **FQ0 – Customer Intention**：起點是下游客戶產生購買意圖，這是需求鏈最早、最難觀察的一環。
2. **Place Order / Commitment**：意圖轉成正式下單、簽約承諾——這一步開始形成公司的 Backlog。
3. **Execution(s)**：公司交付訂單，才反映成財報上的 Revenue、EPS、Margin、市佔率；這些產出
   本質是過去累積的護城河（MOAT）與在手訂單（Backlog）撐出來的，不是當季新創造的。
4. **Press Release 校正**：headline numbers 公布時其實已經是數月前的舊資訊（訂單早已成立），
   但市場仍會立刻 re-price，造成股價當下的波動——這是市場對舊資訊即時反應的效率缺口。
5. **Earnings Call**：真正有增量資訊的地方是 CEO 對當下總體環境的 guidance/口風，而不是剛
   公布的舊數字。
6. **回到 Customer Intention（FQ1, FQ2, FQ3...）**：CEO 的 guidance 會回過頭去形塑/暗示下一
   季甚至未來好幾季的客戶意圖，形成迴圈。但這一步的性質**本質上是未經驗證的假設**——要等
   下一輪 Execution（步驟 3）真正發生才能證實，這是整個循環裡最大的不確定性缺口。
7. **下棋 / Critical Thinking / Assumptions**：收尾動作——不要被動接收前 6 步的資訊，要像
   下棋一樣主動質疑管理層沒明講的假設、往後推演好幾步，對步驟 6 的猜測做壓力測試（交叉比對
   供應鏈、上下游其他公司的說法），呼應「Earnings Call 分析框架」的**雙層互證**與**留白反推**。

## 500 字 Thesis 自檢清單（常態功能，2026-08-06 起適用）

**觸發**：使用者說「500字thesis」「500字版」（或指名某公司＋這兩個詞的組合，如「精材
500字thesis」）時，依本節執行。**觸發時不用套用本檔「Mandatory pre-task clarification」
的 4 題強制澄清**——這個觸發詞本身已經是明確指令，直接輸出即可，只有在使用者連目標公司
都沒指名時，才需要反問是哪一家。

**模板本體**：`research/_templates/500-word-investment-thesis-checklist-template.md`——
六段架構（一句話論點／商業模式與護城河／為什麼是現在／三個支撐數字／最大風險與證偽訊號／
決策與下一個驗證點），通用範圍（含財務／估值），與「Earnings Call 分析框架」10-tab 完整
報告及「產業轉型節點觀察模板」的不含財務範圍都不同，套用前先讀一次模板檔確認架構未被
之後的修訂調整過。

**素材優先順序**：
1. 先找 `research/<ticker或公司名>-analysis-*/` 底下**已有的完整分析報告或既有 thesis
   檔**（`*_Analysis.html`、`*_Investment_Thesis_*.md` 等），從裡面萃取濃縮成 500 字——
   不重新做研究，只做壓縮。
2. 若該公司完全沒有既有素材，才用 WebSearch／WebFetch 現查公開資訊補，比照本檔「產品線
   與產線產業結構」系列（3374／2059／8046／3711）遇到素材缺口時的做法。

**輸出**：直接在對話框給出 500 字版本，六段依序標註對應第幾點（比照模板檔裡精材 3374
的演練格式），不需要另存新檔、不需要鏡像上架。若字數明顯超支（如超過 550 字），依模板
「填寫規則」自我檢查是哪一段邏輯還沒收斂，而不是逐字砍到剛好 500。

## 事故紀錄

> 之後遇到的線上事故、踩坑依時間倒序累積在這一節；一則一個 `###`，寫症狀、根因、診斷步驟、預防。

### 首頁整段腳本壞掉：`EARN_DATES` 少一個逗號（2026-10-04）

- **症狀**：`ofw.up.railway.app` 首頁輪播只剩空白長方形框、導覽列（Home→Works 等）點不動，
  訪客與已登入都中，桌機重現，**重新整理常常無法恢復**。
- **根因**：`app/OutsideFramework/index.html` 的 `EARN_DATES` 陣列裡，某一行（NVIDIA）結尾少了
  逗號。`index.html` 只有**一個**大型內嵌 `<script>`，語法錯誤會讓整段都不執行：輪播圖是靠腳本把
  `data-src` 填進 `src`（沒執行→空框）、導覽切換函式根本沒定義（→點不動）。
  引入：`3763183`（上架 4573／4979／3711 時插入新日期）；修復：`bac3cf1`。
- **為什麼看起來是隨機的**：不是隨機，壞版本上線後就一直壞。時好時壞是因為部分瀏覽器還拿著
  更早的舊頁面快取（舊版語法正確、可正常運作）。**遇到「有時好有時壞」先查語法錯誤，不要先猜網路或圖片。**
- **診斷步驟**（照這個順序，約 1 分鐘）：
  1. 瀏覽器 Console 看到 `Uncaught SyntaxError: Unexpected token '{'` 就是這類問題。
  2. 抓**線上實際回傳的 HTML**，把內嵌腳本抽出來讓 node 檢查，錯誤會直接指到行號：
     ```
     curl -s https://ofw.up.railway.app/ -o live.html
     node -e "const h=require('fs').readFileSync('live.html','utf8');[...h.matchAll(/<script>([\s\S]*?)<\/script>/g)].forEach((m,i)=>require('fs').writeFileSync('s'+i+'.js',m[1]))"
     node --check s0.js
     ```
  3. 檢查本地原始檔時，要先移除 `<!--AUTH_TOKENS_SCRIPT-->`（伺服器才會替換它），再抽出腳本檢查。
- **預防**：**任何動到 `app/OutsideFramework/index.html` 內嵌 JS 的改動（尤其是 `EARN_DATES`、
  Works 卡片相關陣列）提交前，一律照上面第 2、3 點對本地檔跑一次 `node --check`**，通過再 commit／push。
  `EARN_DATES` 每個物件之間都要有逗號（插入新日期時最容易漏掉相鄰那一行的結尾逗號）。
  repo 目前沒有 CI 做這個檢查，所以只能靠這條人工規則。
- **驗證陷阱**：Claude 內建瀏覽器面板隱藏時 `innerWidth` 為 0，`matchMedia('(max-width:640px)')`
  會判成手機，首頁輪播的 JS 會**直接跳過**（圖片 `src` 不會填、不會複製成兩份），看起來像沒載入，
  其實是正常的手機分支。驗證輪播要先確認視窗寬度，或改用桌機寬度的瀏覽器。
