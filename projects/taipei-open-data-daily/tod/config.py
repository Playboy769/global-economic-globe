"""Settings and theme rules. Everything a person may want to tune lives here."""
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / 'data'          # index, history, per-day working files (git-ignored)
SITE = ROOT / 'site'          # generated pages (git-ignored except assets template)
INDEX = DATA / 'index.json.gz'
HISTORY = DATA / 'history.json'

CATALOG_URL = 'https://data.gov.tw/datasets/export/csv'
DATASET_API = 'https://data.gov.tw/api/v2/rest/dataset/{id}'
DATASET_PAGE = 'https://data.gov.tw/dataset/{id}'
USER_AGENT = 'Mozilla/5.0 (compatible; open-data-daily/1.0)'

PICKS = 5                     # datasets per day, each from a different theme
FRESH_DAYS = 92               # catalogue "metadata updated" must be this recent
MAX_AGE_DAYS = 700            # newest period inside the data ended at most this long ago (last year's annual figures pass)
MIN_ROWS = 8                  # rows left after keeping Taipei / New Taipei
MAX_BYTES = 40_000_000        # per file
MAX_FILES = 16                # files joined per dataset (one file per year / month)
RETRY_DAYS, RETRY_DAYS_NETWORK = 30, 3     # days before a rejected / unreachable dataset is tried again
TRIES_PER_THEME = 8           # candidates tested before giving up on a theme

# theme -> (label, words in the title, words elsewhere)
THEMES = {
    'env': ('環境', '空氣 空品 水質 噪音 垃圾 回收 廢棄物 河川 淹水 雨量 水位 水庫 氣象 氣溫 溫室 污染 汙染 環保 樹木 綠地 用水 自來水 降雨 輻射 資源回收 稽查', '環境保護 環境部 氣象署 水利'),
    'traffic': ('交通', '交通 公車 捷運 YouBike 自行車 停車 道路 車輛 機車 汽車 計程車 運量 事故 路段 號誌 鐵路 臺鐵 高鐵 國道 路口 車流 公路 駕照 渡輪 停車場', '交通局 交通部 捷運 停車管理 公路'),
    'housing': ('住宅', '住宅 房屋 不動產 實價 租金 社會住宅 建照 使用執照 都市更新 都更 土地 地價 地政 買賣登記 房價 建築物 公寓大廈 容積 拆除 違建 稅籍', '地政 建築管理 都市發展 都市更新'),
    'prices': ('物價與消費', '物價 價格 農產 蔬菜 水果 批發 漁產 花卉 市場 攤販 消費 食品 餐飲 瓦斯 天然氣 油價 電價 家庭收支 糧價 米價 夜市 商圈 零售 工資 薪資 農業 畜產', '市場處 農糧 漁業 市場 農業'),
    'health': ('醫療健康', '醫療 醫院 診所 疫苗 健康 傳染病 死亡 癌症 長照 長期照顧 藥局 健保 疾病 門診 急診 病床 接種 登革 流感 照護 自殺 心理 護理 孕 篩檢', '衛生局 衛生福利部 疾病管制 健康保險 聯合醫院'),
    'education': ('教育', '學校 學生 教師 國小 國中 高中 大學 幼兒園 教育 圖書館 借閱 補習班 獎學金 畢業 就學 新住民子女 運動 體育 課後 班級', '教育局 教育部 圖書館 體育'),
    'safety': ('治安與消防', '犯罪 竊盜 詐騙 詐欺 毒品 刑案 刑事 火災 消防 救護 警察 酒駕 家暴 家庭暴力 性侵 災害 嫌疑犯 少年 緊急 救災 治安 違規 取締 職業災害 性騷擾', '警察局 消防局 警政署 消防署'),
    'people': ('人口與社福', '人口 戶數 出生 結婚 離婚 遷入 遷出 年齡 原住民 新住民 外籍 老人 身心障礙 低收入 兒童 托育 育兒 津貼 社會福利 勞工 失業 就業 勞動 志工 生育 移工', '戶政 民政局 社會局 勞動局 勞動部 原住民族'),
    'culture': ('文化觀光', '觀光 旅遊 旅館 遊客 民宿 景點 展覽 文化 藝文 古蹟 博物館 美術館 活動 公園 動物園 步道 演出 表演 宗教 寺廟 文創 溫泉 遊憩 纜車', '文化局 觀光 文化部 動物園 美術館'),
    'civic': ('公共設施與市政', '路燈 人孔 下水道 公廁 陳情 1999 公共工程 無線網路 Wi-Fi 用電 發電 太陽能 充電 稅收 稅捐 財政 債務 選舉 投票 志願 申辦 殯葬 設施 監視器 管線 電動車 採購 公司登記 商業登記 歲入', '工務局 財政局 研考 資訊局 殯葬 民政 能源'),
}
# titles that are never worth a chart
SKIP_TITLE = ('預算 決算 問答 公報 新聞 會議紀錄 議事錄 通訊錄 電話 圖資 圖檔 地圖 影像 照片 法規 說明書 名冊 名錄 名單 '
              '清冊 委員 圖層 線圖 索引 代碼 組織 職掌 作業規定 手冊 簡介 平衡表 收支餘絀 現金流量 損益 行事曆 辦公日曆 電子書 '
              '公告事項 目錄 介接 位置圖 測試 坐標 座標 出入口 財產 科目 資金運用 餘絀 會計').split()
OTHER_CITIES = ('臺中 台中 高雄 臺南 台南 桃園 基隆 新竹 苗栗 彰化 南投 雲林 嘉義 屏東 宜蘭 花蓮 臺東 台東 澎湖 金門 連江 馬祖 '
                '前鎮 加工出口').split()
# columns never written to a page or working file
PRIVATE_COLS = r'姓名|負責人|代表人|聯絡人|電話|手機|傳真|身分證|身份證|e-?mail|電子郵件|信箱|統一編號|當事人|車牌|帳號|事業主|雇主|行為人|受處分|受裁罰|違規人|所有權人(?!數)|申請人(?!數|次)|^地政士$|被告|被害人(?!數|次)|嫌疑人(?!數|次)'
SURNAMES = '陳林黃張李王吳劉蔡楊許鄭謝郭洪曾邱廖賴周徐蘇葉莊呂江何蕭羅高潘簡朱鍾彭游詹胡施沈余盧梁趙顏柯翁魏孫戴范方宋鄧杜傅侯曹薛丁卓馬董唐藍石紀姚連馮歐程湯田康姜汪白鄒尤巫涂'

TAIPEI = '中正 大同 中山 松山 大安 萬華 信義 士林 北投 內湖 南港 文山'.split()
NEWTAIPEI = ('板橋 三重 中和 永和 新莊 新店 樹林 鶯歌 三峽 淡水 汐止 瑞芳 土城 蘆洲 五股 泰山 林口 深坑 石碇 坪林 三芝 石門 '
             '八里 平溪 雙溪 貢寮 金山 萬里 烏來').split()
