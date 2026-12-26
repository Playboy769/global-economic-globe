# 雙北開放資料日報

每天從 [政府資料開放平臺](https://data.gov.tw/) 抽五份不同主題的臺北、新北資料，分析後做成一頁網頁日報。首頁是所有日期的索引，可以依主題篩選和搜尋。

打開 `site/index.html` 就能看，不需要開伺服器。

## 每天怎麼跑

| 時間 | 誰 | 做什麼 |
|---|---|---|
| 07:30 | Windows 工作排程 `TaipeiOpenDataDaily` | `run.py prepare`：抽資料、下載、計算、畫圖，先發布自動摘要版 |
| 08:00 | Claude 桌面版排程任務 `taipei-open-data-daily` | 照 `DAILY.md` 讀結果、寫解讀、核對數字、重新發布 |

電腦關機錯過時，兩者都會在之後補跑。Claude 那一步沒跑成，當天仍有自動摘要版。整天沒開機的日子不會有日報，也不會補做。

## 抽資料的規則（`tod/config.py`、`tod/select.py`）

- 十個主題每天抽五個，越久沒出現的主題越容易抽到。
- 來源：臺北市、新北市各約四成，中央機關約兩成；中央資料只留雙北的列。
- 詮釋資料 92 天內更新過，且內容最新一期距今不超過約兩年。
- 用過的資料集要有新版本、而且內容真的不同，才會再抽；同系列 14 天內不重複。
- 太小、讀不出欄位、只能畫一張短圖的資料會跳過，30 天後才再試；只是連不上的，3 天後再試。
- 姓名、電話、負責人、統編等欄位，以及內容看起來像人名的欄位，在存檔前就丟掉。

## 指令

```
python run.py prepare [--date 2026-12-24] [--force]
python run.py brief 2026-12-24
python run.py publish 2026-12-24
python run.py status
```

`--force` 會重抽並刪掉那一天已寫好的解讀。

## 檔案

- `data/days/日期/`：當天的計算結果、解讀和原始表（原始表保留 45 天）
- `data/history.json`：用過和失敗的資料集
- `data/last-run.log`：最近一次執行紀錄
- `site/`：網頁成品

需要 Python 套件：pandas、numpy、scipy、requests、lxml、plotly。圖表程式庫放在本機，離線可看。
