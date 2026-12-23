# 已下架的工具（2026-12-23）

從線上撤下，程式碼全部保留。`globe-invest/server.js` 的 `RETIRED_PATHS` 讓這些網址回 410。

| 工具 | 原網址 | 檔案位置 |
|---|---|---|
| 隱含波動率曲面 | `/volsurface/`（＋`/api/volsurface`） | `globe-invest/app/volsurface/` |
| 布朗運動模擬器 | `/brownian` | `globe-invest/app/brownian/`、`projects/brownian-motion-simulator/` |
| 話術偵測 | `/earnings-quiz` | `globe-invest/app/earnings-quiz/` |
| 高價股追蹤 | `/high-price`（API 保留，`/warning` 要用） | `globe-invest/app/high-price/` |
| 期權交易策略大全 | `/options-strategies` | `globe-invest/app/options-strategies/`、`projects/options-strategy-guide/` |

## 恢復步驟

1. 從 `globe-invest/server.js` 的 `RETIRED_PATHS` 刪掉該行（波動率曲面有兩行），commit＋push `globe-invest`（`master`）。
2. 原本有卡片的，把下面的 HTML 貼回 `app/OutsideFramework/index.html` 的 Works 區，commit＋push 本 repo。
   高價股追蹤與期權交易策略大全原本就沒有卡片。

## 卡片 HTML

### 隱含波動率曲面

```html
      <!--GATE--><div data-published="2026-08-09" class="wk-card" data-cat="finance" tabindex="0" role="button" aria-label="隱含波動率曲面 — 開新分頁" onclick="openGatedWork('https://globe-invest.up.railway.app/volsurface/', this)">
        <div class="wk-info"><div class="wk-name"><span class="wk-zh">隱含波動率曲面</span><span class="wk-en">Volatility Surface</span></div></div>
      </div><!--/GATE-->
```

### 布朗運動模擬器

```html
      <!--GATE--><div data-published="2026-07-01" class="wk-card" data-cat="finance" tabindex="0" role="button" aria-label="布朗運動模擬器 — 開新分頁" onclick="openGatedWork('brownian', this)">
        <div class="wk-info"><div class="wk-name"><span class="wk-zh">布朗運動模擬器</span><span class="wk-en">Brownian Motion</span></div></div>
      </div><!--/GATE-->
```

### 話術偵測 Earnings Quiz

```html
      <div data-published="2026-08-08" class="wk-card" data-cat="earnings" tabindex="0" role="button" aria-label="話術偵測 Earnings Quiz — 開新分頁" onclick="openGatedWork('https://globe-invest.up.railway.app/earnings-quiz', this)">
        <div class="wk-info"><div class="wk-name">話術偵測 Earnings Quiz</div><div class="wk-type">四選一小遊戲 &middot; 從 439 則法說會 Q&amp;A 判讀出題 &middot; 猜猜真正的邏輯缺口是哪一個</div></div>
      </div>
```
