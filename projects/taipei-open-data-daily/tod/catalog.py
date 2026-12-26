"""Download the data.gov.tw catalogue and keep the datasets this tool can use."""
import csv, datetime as dt, gzip, io, json, re, sys
from . import config as C, files
from .net import get

NUMISH = re.compile(r'數|量|額|率|價|比|值|金|人|件|次|面積|濃度|溫度|總計|合計|平均')
TIMEISH = re.compile(r'年|月|日期|時間|季|期')
GEOISH = re.compile(r'縣市|行政區|地區|區別|鄉鎮|地址|區域|市場|測站|站名|里別|所在地|地點')


def area(org, title, text):
    if '新北' in org: return 'ntpc'
    if re.search(r'[臺台]北市|臺北大眾捷運|臺北自來水|翡翠水庫', org): return 'tpe'
    if re.search(r'縣|[臺台]中市|[臺台]南市|高雄|桃園|基隆|新竹|嘉義', org): return None
    if any(c in title for c in C.OTHER_CITIES): return None
    if re.search(r'[臺台]北|新北|雙北', title): return 'both'
    return 'central' if GEOISH.search(text) else None


def theme(title, org):
    best, score = None, 0
    for k, (_, words, orgs) in C.THEMES.items():
        s = sum(3 for w in words.split() if w in title) + sum(2 for w in orgs.split() if w in org)
        if s > score: best, score = k, s
    return best


def shape(fields):
    return (2 if NUMISH.search(fields) else 0) + (2 if TIMEISH.search(fields) else 0) + (1 if GEOISH.search(fields) else 0)


def family(title):
    """Near-identical series (one dataset per disease, per trade...) share a family."""
    t = re.sub(r'[（(【].*?[）)】]', '', title)
    if re.search(r'依營業項目別|登記資料-', title): return '公司商業登記'
    if '年齡性別統計表' in t: return '疾病年齡性別統計表'
    if '總額指標' in title: return '健保總額指標'
    if '產險市場' in t: return '產險市場'
    return re.sub(r'\d+|年度?|月份?', '', t)[:14]


def outdated(title, year):
    """Titles such as 57年至102年 are closed series."""
    m = re.search(r'(?:至|到|~|～|-)\s*(?:民國)?(\d{2,4})年', title)
    return bool(m) and (int(m[1]) if int(m[1]) > 1911 else int(m[1]) + 1911) < year - 1


def build(today=None, raw=None):
    today = today or dt.date.today()
    raw = raw or get(C.CATALOG_URL, limit=200_000_000, timeout=120).content
    csv.field_size_limit(50_000_000)
    cut, out, seen = str(today - dt.timedelta(days=C.FRESH_DAYS)), [], 0
    for r in csv.DictReader(io.StringIO(raw.decode('utf-8-sig'))):
        seen += 1
        title, org, fields = r['資料集名稱'].strip(), r['提供機關'], r['主要欄位說明']
        if r['詮釋資料更新時間'][:10] < cut or any(w in title for w in C.SKIP_TITLE) or outdated(title, today.year): continue
        fm = {f.strip().upper() for f in r['檔案格式'].split(';')}
        if not fm & {'CSV', 'JSON', 'XML'} or r['計費方式'] not in ('免費', '', 'free'): continue
        a, t, s = area(org, title, fields + title), theme(title, org), shape(fields)
        if not a or not t or s < 3: continue
        out.append(dict(id=r['資料集識別碼'], title=title, org=org, theme=t, area=a, shape=s, family=family(title),
                        freq=r['更新頻率'], updated=r['詮釋資料更新時間'], quality=r['品質檢測'],
                        files=len(r['資料下載網址'].split(';'))))
    if seen < 20000 or not out: raise RuntimeError(f'catalogue looks wrong: {seen} rows, {len(out)} usable')
    C.DATA.mkdir(exist_ok=True)
    tmp = C.INDEX.with_suffix('.tmp')
    files.retry(lambda: tmp.write_bytes(gzip.compress(json.dumps(dict(date=str(today), seen=seen, items=out), ensure_ascii=False).encode())))
    files.retry(lambda: tmp.replace(C.INDEX))
    return out


def load():
    return json.loads(gzip.decompress(C.INDEX.read_bytes()))
