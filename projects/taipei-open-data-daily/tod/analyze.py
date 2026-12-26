"""Understand an unknown table, then compute charts and facts from small declarative specs.

Spec (all keys but type optional):
  type   line | bar | heat | hist | scatter | map
  y      list of metric columns ('筆數' = number of rows)
  by     category column drawn as separate series (line) or rows (heat)
  x      bar only: category column, or '@columns' to compare the metric columns themselves
  where  {column: value or [values]}      period  bar: a period label, default the newest complete one
  agg    sum | mean | median | max        last    line/heat: only the newest N periods
  top    how many categories              title   chart title
  names  {original: shorter label}         unit    unit when the source only states it in words
"""
import datetime as dt, math, re, unicodedata
import numpy as np, pandas as pd
from scipy import stats
from . import config as C, periods as P
from .fetch import Unusable, private, year_in

COUNT = '筆數'
ID = re.compile(r'代碼|編號|序號|項次|代號|^no\.?$|郵遞|區號|經度|緯度|^lat|^lng|^lon|經緯|^_?id$|id$|排序|順位|順序|備註|網址|連結|文號|地號|子號|WGS|TWD|[XY]坐?座?標?$|^seq|唯一值|分機|^[巷弄號樓段鄰]別?$|門牌|案號|證號|樓層別|次別|^屆|^期數|排名|名次|向量角|方位角|SN$|序$', re.I)
CLOCK = re.compile(r'日期|時刻|(?<!平均)時間$')          # never a quantity, but may be the time axis
CODED = re.compile(r'類別$|類型$|型態$|是否|狀態$|去返程|往返|站別$|^行政區|區域別?$|縣市別?$|鄉鎮|^性別$')
ITEM = re.compile(r'(^|監測|統計|檢測|測)項目(中文|名稱)?$|^指標(名稱)?$')
REGION = re.compile(r'區|縣市|里別?$|地點|市場|測站|性別|年齡|轄|鄉鎮|路段|學校|醫院|^檔案$')
WHERE = re.compile(r'縣|地區|地址|區域|行政|市場|測站|地點|轄|所在|區|位置|路')
MEAN = re.compile(r'率|比(?!賽)|%|％|平均|每(?!月|年|日|季)[^,，]{0,6}[人戶坪萬里]|指數|價(?!值|款)|濃度|溫(?!室|泉)|風速|氣壓|[濕溼]度|輻射|噪音|分貝|m/s|℃|μ|mg|密度|中位|幅度|分數|時速|速度|占|水位|公分|[（(]cm|直徑|胸徑|樹高|身高|體重|年齡(?!別)')
TOTAL = re.compile(r'^(總計|合計|總合計|計|小計|總數|總和|全部|全體|全市|全國|總指數.*|不分.*|所有死因|總平均|共計|.+(合計|總計|小計)|(臺北市|新北市)?總計|兩性|男女合計)$')
GENERIC = re.compile(r'^(值|數值|數據|原始值.*|統計值|統計數值.*|value|監測項目數值|資料值|.*原始值|監測值|檢測值)$', re.I)
STOCK = re.compile(r'現有|庫存|剩餘|在院|蓄水|容量|水量')      # levels: never add them up over days
MONEY = re.compile(r'[-_\s（(\[【]*(?:單位[:：]?)?(?:新[臺台]幣)?(百萬元|千元|萬元|億元)[_\s]*(?:[（(]新[臺台]幣[）)])?[）)\]】_\s]*$')
EXCLUSIVE = re.compile(r'稅目|用途|期別|月份|條款|公司|機關|車種')
BLANK = {'', '-', '--', '---', '－', '—', '…', '...', '....', 'na', 'n/a', 'nan', 'null', 'none', 'x', '*', '#', '無', '無資料', '不適用', '未提供'}
COUNTIES = '臺北市 台北市 新北市 桃園 臺中 台中 臺南 台南 高雄 基隆 新竹 苗栗 彰化 南投 雲林 嘉義 屏東 宜蘭 花蓮 臺東 台東 澎湖 金門 連江'.split()
COUNTY = re.compile('^(?:' + '|'.join(COUNTIES) + ')')
LOCAL = re.compile(r'^(?:[臺台]北市|新北市|臺北縣|63000|65000)')
DISTRICT = re.compile('(' + '|'.join(C.TAIPEI + C.NEWTAIPEI) + ')區')
DISTRICT_NAMES = {n + '區' for n in C.TAIPEI + C.NEWTAIPEI}


def clean(s):
    return unicodedata.normalize('NFKC', str(s)).strip()


def number(s):
    s = clean(s).replace(',', '').replace(' ', '')
    if s.lower() in BLANK: return math.nan
    m = re.fullmatch(r'約?([-+]?\d*\.?\d+(?:[eE][-+]?\d+)?)(?:%|元|人|件|戶|次|公里|公尺|公斤|平方公尺|坪|歲|千元|萬元)?', s)
    return float(m[1]) if m else None


def numeric(col):
    """Series of floats, or None when the column is not mostly numbers."""
    u = {v: number(v) for v in col.unique()}
    x = col.map(u)
    real = sum(1 for v in col if clean(v).lower() not in BLANK)
    good = x.map(lambda v: v is not None and not math.isnan(v) if v is not None else False).sum()
    if real == 0 or good < 3 or good / real < .85: return None
    return x.map(lambda v: math.nan if v is None else v).astype(float)


def unit_of(name):
    if q := MONEY.search(name): return q[1]
    m = re.search(r'[\[（(【_]\s*([^\]）)】_]{1,12})\s*[\]）)】_]?$', name)
    u = m[1] if m else ''
    if re.search(r'百分比|%', u) or (not m and re.search(r'率|百分比|%', name)): return '%'
    u = re.sub(r'^([人件戶次所家棟筆輛床班隊])數$', r'\1', u)
    if re.fullmatch(r'NT\$?D?|新[臺台]幣', u): return '元'
    return '' if u == '數' or re.search(r'年|資料|含|註|男|女|計|新臺幣|新台幣|以[上下]|統計|數量', u) else u


def pretty(name):
    """Column name as a reader would write it: no trailing unit, no underscores."""
    s = MONEY.sub('', name) or name
    if s == name and unit_of(name): s = re.sub(r'[\[（(【_]\s*[^\]）)】_]{1,12}\s*[\]）)】_]?$', '', s) or s
    s = re.sub(r'[-_（(]中文[）)]?$', '', s)
    return re.sub(r'[_\s]+', ' ', s).strip(' ：:') or name


def finite(o):
    if isinstance(o, float): return o if math.isfinite(o) else None
    if isinstance(o, dict): return {k: finite(v) for k, v in o.items()}
    return [finite(v) for v in o] if isinstance(o, (list, tuple)) else o


class Table:
    def __init__(self, raw, item, today, notes=()):
        self.item, self.today, self.notes = item, today, list(notes)
        self.period_col = self.gran = None
        self.rolled = False
        self.metrics, self.cats, self.partial = {}, {}, set()
        self._load(raw)

    # ---- understanding ---------------------------------------------------------------
    def _load(self, raw):
        d = raw.copy()
        d = private(d)
        for c in d: d[c] = d[c].map(clean)
        d = d.loc[:, [d[c].map(lambda v: v.lower() not in BLANK).mean() > .15 for c in d]]
        d = d[~d.apply(lambda r: sum(r[c] == c for c in d) >= 2, axis=1)] if len(d) < 5000 else d
        if d.shape[1] == 0: raise Unusable('no usable columns')
        d = self._local(d.reset_index(drop=True))
        if len(d) < 3: raise Unusable('fewer than 3 rows for Taipei / New Taipei')
        for c in d:                                             # year-to-date rows next to ordinary ones
            if c.startswith('_'): continue
            cum = d[c].str.contains('累計') & (d[c].str.len() < 20)
            if not cum.any() or c == '檔案': continue
            if cum.mean() > .4: raise Unusable(f'rows in "{c}" are year-to-date totals')
            self.notes.append(f'「{c}」為累計的 {int(cum.sum()):,} 列未納入，避免重複計算。'); d = d[~cum].reset_index(drop=True)
        self.rows = len(d)
        d = self._items(self._files(self._period(d)))
        for c in list(d):
            if c in ('_p', '_lat', '_lon') or c == self.period_col or c in self._time_cols: continue
            if ID.search(c) or CLOCK.search(c): continue
            if re.search(r'^(年|月|日|民國年|西元年|年度|月份|month|day|year)$', c, re.I) and (self.gran or numeric(d[c]) is not None): continue
            if not isinstance(d[c].iloc[0], str): x = d[c]      # already numeric (pivoted items)
            else: x = numeric(d[c])
            if x is not None and (CODED.search(c) or x.dropna().astype(str).str.match(r'6[35]000').mean() > .8): x = None
            if x is not None:
                v = x.dropna()
                if v.nunique() < 2 and len(v) > 3: continue
                if len(v) > 30 and not self.gran and v.nunique() <= 4 and v.isin([-1, 0, 1, 2, 3]).all(): continue      # a flag
                if len(v) > 5 and v.tolist() == list(range(int(v.iloc[0]), int(v.iloc[0]) + len(v))): continue
                d[c] = x
                self.metrics[c] = dict(unit=self.item_unit.get(c, unit_of(c)), agg='mean' if MEAN.search(c + (self.item['title'] if GENERIC.match(c) else '')) or c in self.item_unit or (self.rolled and STOCK.search(c)) else 'sum')
            elif c != '檔案' or not self.gran:
                f = d[c][d[c].map(lambda v: v.lower() not in BLANK)]
                n = f.nunique()
                if 2 <= n <= 60 and len(f) >= .5 * len(d) and f.str.len().quantile(.9) <= 28 and '<' not in ''.join(f.head(50)):
                    lv = f.value_counts()
                    self.cats[c] = dict(n=n, totals=self._totals(lv), top=lv.index[:12].tolist())
        junk = [c for c in self.metrics if re.match(r'(itemvalue|field|value|col|欄)_?\d+$', c, re.I)]
        if junk and len(junk) >= len(self.metrics) / 2: raise Unusable('column names carry no meaning')
        for c in junk: del self.metrics[c]
        if len(self.metrics) >= 3:
            z = d[list(self.metrics)].fillna(0).abs().sum(axis=1) == 0
            if z.any() and not z.all():
                self.notes.append(f'{int(z.sum())} 列的數值全為 0，視為缺資料並排除。'); d = d[~z]
        self.df = d.reset_index(drop=True)
        self._hidden_totals()
        self.metrics[COUNT] = dict(unit='筆', agg='sum')
        self.df[COUNT] = 1.0
        real = [c for c in self.metrics if c != COUNT]
        self.list_like = not real
        self.nice = {c: ('指數' if '指數' in self.item['title'] else '數值') if GENERIC.match(c) else pretty(c) for c in self.metrics}
        if self.list_like and not (self.cats or (self.gran and self.df['_p'].nunique() > 3)): raise Unusable('nothing to count or measure')
        if len(self.df) < C.MIN_ROWS and len(self.df) * max(1, len(real)) < 24: raise Unusable(f'too small ({len(self.df)} rows)')
        self._fresh()

    @staticmethod
    def _totals(lv):
        """Values that are totals of the others, the most general one first."""
        names = {v: re.sub(r'\s', '', v) for v in lv.index}
        t = [v for v, k in names.items() if TOTAL.match(k)]
        if sum(bool(DISTRICT.fullmatch(k)) or k + '區' in DISTRICT_NAMES for k in names.values()) >= 3: t += [v for v, k in names.items() if re.fullmatch(r'[臺台新]北[市縣]|全區', k)]
        return sorted(t, key=lambda v: (not re.match(r'^(總計|合計|總合計|計|總數|總和|全部|全體|全市|共計)$|[各全總]|[臺台新]北', names[v]), -lv[v]))

    def _hidden_totals(self):
        """A category value that always equals the sum of the others is a total, whatever it is called."""
        ms = [c for c, m in self.metrics.items() if m['agg'] == 'sum'][:6]
        for c, info in self.cats.items():
            if info['totals'] or info['n'] < 3 or not ms: continue
            g = self.df.groupby((['_p'] if self.gran else []) + [c])[ms].sum(min_count=1)
            g = g.unstack(c) if self.gran else g.T
            hit = None
            for v in info['top'] + list(set(self.df[c]) - set(info['top'])):
                try: t = g.xs(v, axis=1, level=1) if self.gran else g[[v]]
                except KeyError: continue
                rest = (g.T.groupby(level=0).sum().T - t) if self.gran else (g.sum(axis=1).to_frame(v) - t)
                a, b = t.to_numpy(float).ravel(), rest.to_numpy(float).ravel()
                ok = np.isfinite(a) & (a > 20)
                if ok.sum() and (np.abs(a[ok] - b[ok]) <= .002 * a[ok]).mean() > .9: hit = v; break
            if hit: info['totals'] = [hit]; self.notes.append(f'「{c}」中的「{hit}」等於其他項目相加，視為總計。')

    def _local(self, d):
        """Keep Taipei / New Taipei rows; derive a district column when only addresses exist."""
        org_local = self.item['area'] in ('tpe', 'ntpc')
        best = None
        for c in list(d):
            s = d[c]; share = s.str.contains(COUNTY).mean(); loc = s.str.contains(LOCAL)
            if share > .5 and loc.any() and (~loc).any() and (best is None or share > best[1]): best = (c, share, loc)
        if best and not org_local:
            n = len(d); d = d[best[2]].reset_index(drop=True)
            self.notes.append(f'全國資料共 {n:,} 列，依「{best[0]}」只取雙北 {len(d):,} 列。')
        elif not org_local and not any(d[c].str.contains(LOCAL).mean() > .9 for c in d):
            hits = [c for c in d if WHERE.search(c) and d[c].str.contains(r'[臺台]北|新北').any()]
            both = self.item['area'] == 'both'
            if not both:
                if not hits: raise Unusable('no column identifies Taipei / New Taipei')
                c = max(hits, key=lambda c: d[c].str.contains(r'[臺台]北|新北').sum())
                n = len(d); d = d[d[c].str.contains(r'[臺台]北|新北')].reset_index(drop=True)
                self.notes.append(f'全國資料共 {n:,} 列，依「{c}」只取雙北 {len(d):,} 列。')
        if not any(d[c].str.fullmatch(r'.{0,3}?' + DISTRICT.pattern.replace('(', '(?:')).mean() > .6 for c in d if not c.startswith('_')) and len(d) >= 20:
            for c in sorted(d, key=lambda c: 0 if re.search('地址|區', c) else 1):
                m = d[c].str.extract(DISTRICT)[0]
                if m.notna().mean() > .7 and m.nunique() >= 3:
                    d['行政區（由地址判讀）'] = (m + '區').fillna(''); break
        lat = next((c for c in d if re.search(r'緯度|^lat|WGS84Y', c, re.I)), None)
        lon = next((c for c in d if re.search(r'經度|^lon|^lng|WGS84X', c, re.I)), None)
        if lat and lon and lat != lon:
            a, o = pd.to_numeric(d[lat], errors='coerce'), pd.to_numeric(d[lon], errors='coerce')
            ok = a.between(24.6, 25.35) & o.between(121.2, 122.1)
            if ok.mean() > .7: d['_lat'], d['_lon'] = a.where(ok), o.where(ok)
        return d

    def _try(self, d, c):
        name = c.lower()
        if ID.search(c) or c.startswith('_') or re.search(r'預定|預計|預估|推估|樹齡|屋齡|年齡|年資|年限|年數|生日|出生|到期|(?<!資料)(?<!統計)截止', c): return None
        bare = ('Y' if re.search(r'年|year|統計期|期別|期間', name) else '') + \
               ('M' if re.search(r'月|期|時間|日期|month|date|年', name) else '') + ('D' if re.search(r'日|期|時|date|time', name) else '')
        u = d[c].unique()
        if len(u) > 200 and sum(P.parse(v, bare) is not None for v in u[:200]) < 150: return None
        m = {v: P.parse(v, bare) for v in u}
        p = d[c].map(m)
        filled = d[c].map(lambda v: v.lower() not in BLANK)
        if filled.sum() == 0 or p.notna().sum() / filled.sum() < .8: return None
        part = {m[v] for v in u if m[v] and P.partial(v)}
        return p, part

    def _period(self, d):
        self._time_cols, found = [], []
        for c in d:
            if c.startswith('_') or d[c].str.len().median() > 24: continue
            r = self._try(d, c)
            if r is None: continue
            p, part = r
            n = p.nunique()
            s = 3 * bool(re.search(r'統計|年月|資料|監測|發生|交易|期別|年度|年$|年份|日期|時間|民國|西元', c)) - 4 * bool(re.search(r'完成|核准|設立|更新|修改|產製|公告|解除', c))
            found.append((s + (n >= 3) * 3, n, c, p, part))
        if not found: return self._wide_years(d)
        found.sort(key=lambda t: (t[0], t[1]), reverse=True)
        _, _, c, p, part = found[0]
        self._time_cols = [f[2] for f in found]
        grans = p.dropna().map(lambda t: t[0])
        if (grans == 'Y').mean() > .9:
            q, k = self._finer(d, c, p.map(lambda a: P.year_of(a) if isinstance(a, tuple) else None))
            if k: p, part, c = q, set(), f'{c}＋{k}'
        g = p.dropna().map(lambda t: t[0])
        cnt = g.value_counts()
        fine = [x for x in 'DWMQHY' if cnt.get(x, 0) >= .4 * len(g)]
        self.gran = fine[0] if fine else cnt.index[0]
        keep = p.map(lambda t: isinstance(t, tuple) and t[0] == self.gran)
        if (~keep).any(): self.notes.append(f'「{c}」混有不同時間單位或空白，只用以{P.NAME[self.gran]}為單位的 {int(keep.sum()):,} 列。')
        d, p = d[keep].copy(), p[keep].map(lambda t: t[1])
        now = P.of_date(self.gran, self.today)
        fut = p > now
        if fut.mean() > .5: self.gran = None; return d
        if fut.any(): self.notes.append(f'{int(fut.sum()):,} 列的時間在未來，已排除。'); d, p = d[~fut], p[~fut]
        d['_p'] = p.astype(int)
        self.period_col, self.partial = c, {k for g2, k in part if g2 == self.gran}
        if self.gran == 'D':
            span = d['_p'].max() - d['_p'].min()
            months = d['_p'].drop_duplicates().map(lambda k: P.of_date('M', dt.date.fromordinal(k)))
            if months.is_unique and len(months) >= 3:             # one snapshot per month at most: nothing to add up
                d['_p'] = d['_p'].map(lambda k: P.of_date('M', dt.date.fromordinal(k))); self.gran = 'M'; to = None
            else: to = 'Y' if span > 3650 else 'M' if span > 120 else None
            if to:
                d['_p'] = d['_p'].map(lambda k: P.of_date(to, dt.date.fromordinal(k))); self.gran = to
                self.notes.append(f'逐日資料彙總成以{P.NAME[to]}為單位。'); self.rolled = True
        return d.reset_index(drop=True)

    def _finer(self, d, c, years):
        """A separate month / quarter / half / week column next to a year."""
        for kind, pat in (('M', r'^(統計)?(月|月份|月別|.*月份|month)$'), ('Q', r'季|區間|期間|期別'), ('H', r'區間|半年|期間|期別'), ('W', r'週別|週次|週')):
            k = next((x for x in d if x != c and re.search(pat, x, re.I) and d[x].nunique() > 1), None)
            if not k: continue
            q = pd.Series([P.combine(int(a), kind, b) if a and a == a else None for a, b in zip(years, d[k])], index=d.index, dtype=object)
            if q.notna().mean() > .6:
                if q.isna().any(): self.notes.append(f'「{k}」不是單一{P.NAME[kind]}的 {int(q.isna().sum())} 列（例如累計或全年）未納入。')
                self._time_cols.append(k); return q, k
        return None, None

    def _files(self, d):
        """Use the year in file names: as the time axis, or to drop superseded yearly files."""
        self.item_unit = {}
        if '檔案' not in d: return d
        y = d['檔案'].map({f: year_in(f) for f in d['檔案'].unique()})
        if not self.gran:
            if (y > 0).mean() < .8 or y.nunique() < 2: return d
            d = d[(y > 0) & (y <= self.today.year)].copy(); y = y[d.index].astype(int)
            q, k = self._finer(d, '檔案', y)
            if not k:                                            # one file per month: 115年8月…
                ym = {f: re.search(r'(\d{2,3})\s*年\s*(\d{1,2})\s*月(?!\s*[至到~～\-－])', f) for f in d['檔案'].unique()}
                q = d['檔案'].map({f: P._mk('M', P.year(m[1]), int(m[2])) if m else None for f, m in ym.items()})
                if q.notna().mean() > .9: k = '月份'
            if k:
                d = d[q.notna()].copy(); q = q[d.index]; self.gran = q.iloc[0][0]; d['_p'] = q.map(lambda t: t[1]).astype(int)
                d = d[d['_p'] <= P.of_date(self.gran, self.today)]
            else: d['_p'] = y; self.gran = 'Y'
            self.period_col = '檔案名稱中的年份' + (f'＋{k}' if k else '')
            return d.reset_index(drop=True)
        best = y.groupby(d['_p']).transform('max')
        if (y < best).any():
            self.notes.append(f'同一期出現在多個年度檔案，只取最新檔案（略過 {int((y < best).sum()):,} 列）。'); d = d[y == best]
        return d.reset_index(drop=True)

    def _items(self, d):
        """Long tables with an item column and a bare value column: one metric per item."""
        v = next((c for c in d if GENERIC.match(c) and numeric(d[c]) is not None), None) if len(d) else None
        k = next((c for c in d if ITEM.search(c) and 2 <= d[c].nunique() <= 40), None)
        if not v or not k: return d
        u = next((c for c in d if '單位' in c and d.groupby(k)[c].nunique().max() == 1), None)
        x = d.assign(_v=numeric(d[v]))
        keep = [c for c in d if c not in (v, k, u) and x.groupby(k)[c].nunique().max() > 1 and not ID.search(c) and '英文' not in c and '單位' not in c]
        keep = [c for c in keep if c != '_p' and d[c].nunique() <= 60] + (['_p'] if '_p' in d else [])
        x['_o'] = 0
        w = x.pivot_table(index=keep or ['_o'], columns=k, values='_v', aggfunc='mean').reset_index()
        w.columns = [str(c) for c in w.columns]
        if u: self.item_unit = {str(a): b for a, b in d.groupby(k)[u].first().items()}
        self.notes.append(f'依「{k}」拆成 {d[k].nunique()} 個指標。')
        return w.drop(columns='_o', errors='ignore')

    def _wide_years(self, d):
        """One column per year -> long form."""
        yr = {}
        for c in d:
            m = re.match(r'^(?:民國)?(\d{2,4})\s*年?度?(?=\D|$)(.*)$', c)
            if m and P.year(m[1]) and numeric(d[c]) is not None and ('年' in c or len(m[1]) == 4): yr[c] = (P.year(m[1]), m[2].strip(' _-（()）') or '數值')
        names = {n for _, n in yr.values()}
        if len({y for y, _ in yr.values()}) < 4 or len(names) > 3: return d
        ids, parts = [c for c in d if c not in yr], []
        for y in sorted({y for y, _ in yr.values()}):
            t = d[ids].copy()
            for c, (yy, n) in yr.items():
                if yy == y: t[n] = d[c]
            t['_p'] = y; parts.append(t)
        self.gran, self.period_col = 'Y', '欄名中的年份'
        out = pd.concat(parts, ignore_index=True).fillna('')
        out = out[out['_p'] <= self.today.year]
        return out.reset_index(drop=True)

    def _fresh(self):
        self.newest = None
        if self.gran:
            k = int(self.df['_p'].max()); self.newest = P.label((self.gran, k)); last = P.end((self.gran, k))
            # a period is unfinished if it ends after today, or (years) after the source was last touched
            seen = min(self.today, dt.date.fromisoformat(self.item['updated'][:10])) if (self.gran in 'YH' or self.rolled) and self.item.get('updated') else self.today
            if self.gran != 'D' and last >= seen: self.partial.add(k)
        else:
            ys = [int(m[1]) + 1911 for v in self.df.get('檔案', pd.Series(dtype=str)).unique() for m in [re.search(r'(?<!\d)(1[0-3]\d)年', v)] if m]
            y = max(ys, default=None)
            if y is None: return
            self.newest = str(y); last = dt.date(y, 12, 31)
        if (self.today - last).days > C.MAX_AGE_DAYS: raise Unusable(f'data ends in {self.newest}')

    # ---- computing -------------------------------------------------------------------
    def label(self, k): return P.label((self.gran, int(k)))

    def _check(self, spec):
        kinds = {'line', 'bar', 'heat', 'hist', 'scatter', 'map'}
        if spec.get('type') not in kinds: raise ValueError(f"type must be one of {sorted(kinds)}")
        y = spec.get('y') or [COUNT]
        y = [y] if isinstance(y, str) else list(y)
        for c in y:
            if c not in self.metrics: raise ValueError(f'unknown metric column: {c}')
        for k in ('by', 'x'):
            c = spec.get(k)
            if c and c != '@columns' and c not in self.cats and not (k == 'x' and c in self.df.columns): raise ValueError(f'unknown category column: {c}')
        for c in spec.get('where') or {}:
            if c not in self.df.columns: raise ValueError(f'unknown column in where: {c}')
        if spec['type'] in ('line', 'heat') and not self.gran: raise ValueError('this table has no time column')
        return y

    def _slice(self, spec, used):
        """Apply filters; keep exactly one level of each unused category that has totals."""
        d, notes = self.df, []
        where = spec.get('where') or {}
        for c, v in where.items():
            v = [str(x) for x in (v if isinstance(v, list) else [v])]
            d = d[d[c].astype(str).isin(v)]
        for c, info in self.cats.items():
            if not info['totals'] or c in where: continue
            is_t = d[c].isin(info['totals'])
            if c in used: d = d[~is_t]
            elif is_t.any(): d = d[d[c] == next(v for v in info['totals'] if (d[c] == v).any())]
        if d.empty: raise ValueError('no rows left after filters')
        return d, notes

    def _agg(self, spec, col):
        a = spec.get('agg') or self.metrics[col]['agg']
        if a not in ('sum', 'mean', 'median', 'max', 'min'): raise ValueError(f'bad agg: {a}')
        return a

    def compute(self, spec):
        y = self._check(spec)
        r = getattr(self, '_' + spec['type'])(spec, y)
        names = self.nice | {str(k): str(v) for k, v in (spec.get('names') or {}).items()}
        for s in r.get('series', []): s['name'] = names.get(s['name'], s['name'])
        for k in ('x', 'names'):
            if spec['type'] in ('bar', 'heat') and k in r: r[k] = [names.get(v, v) for v in r[k]]
        def rename(o):
            if isinstance(o, dict): return {k: names.get(v, v) if k == 'name' else rename(v) for k, v in o.items()}
            return [rename(v) for v in o] if isinstance(o, list) else o
        r['facts'] = rename(r['facts'])
        r.update(type=spec['type'], spec=spec, title=spec.get('title') or r.get('title', ''), unit=spec.get('unit') or r['unit'])
        return finite(r)

    def _over(self, d, used, y, how):
        """Say so when values were pooled across an unused category."""
        o = [c for c, i in self.cats.items() if c not in used and i['n'] < .6 * len(self.df) and d[c].nunique() > 1 and d.groupby([k for k in used if k in d] + (['_p'] if self.gran else []) or (lambda i: 0))[c].nunique().max() > 1] if len(d) < 60000 else []
        if not o or y == [COUNT]: return ''
        return f"跨「{'、'.join(o[:3])}」{'加總' if how == 'sum' else '取簡單平均'}"

    def _line(self, spec, y):
        by, last = spec.get('by'), int(spec.get('last') or 0)
        d, _ = self._slice(spec, [by] if by else [])
        out, trimmed, zero_end, filled = [], False, False, False
        if by:
            c, how = y[0], self._agg(spec, y[0])
            d = d[d[by].astype(str).str.lower().map(lambda v: v not in BLANK)]
            t = d.pivot_table(index='_p', columns=by, values=c, aggfunc=lambda s: getattr(s, how)() if s.notna().any() else np.nan)
            recent = t.iloc[-min(3, len(t)):].mean()
            t = t[recent.sort_values(ascending=False).index[:int(spec.get('top') or 6)]]
            series = [(str(k), t[k]) for k in t]
        else:
            how = self._agg(spec, y[0])
            g = d.groupby('_p')
            series = [(c, g[c].agg(lambda s, a=self._agg(spec, c): getattr(s, a)() if s.notna().any() else np.nan)) for c in y[:8]]
        for name, s in series:
            s = s.dropna().sort_index()
            count = y == [COUNT]
            if count and self.gran != 'D' and len(s):                  # no rows = nothing recorded
                n0 = len(s); s = s.reindex(range(int(s.index[0]), int(d['_p'].max()) + 1), fill_value=0.); filled = filled or len(s) > n0
            nz = np.flatnonzero(s.to_numpy() != 0)
            if len(nz) and nz[0] >= 2 and (how == 'sum' or s.iloc[nz[0]:].min() > .1 * s.iloc[nz[0]:].median()):   # not collected yet
                s = s.iloc[nz[0]:]; trimmed = True
            a = s.to_numpy()
            if not count and len(a) >= 6 and a[-1] == 0 and (a[:-1] > 0).all() and a[:-1].min() > .1 * np.median(a[:-1]): s = s.iloc[:-1]; zero_end = True
            if last: s = s.iloc[-last:]
            if len(s): out.append(dict(name=name, k=[int(k) for k in s.index], x=[self.label(k) for k in s.index], y=[float(v) for v in s]))
        if not out: raise ValueError('no values to draw')
        return dict(series=out, unit=self.metrics[y[0]]['unit'], partial=[self.label(k) for k in self.partial], how='，'.join(t for t in (self._over(d, [by] if by else [], y, how), '開頭數值為 0 的期間視為尚未統計，不畫出' if trimmed else '', '最新一期數值為 0，視為尚未公布，不畫出' if zero_end else '', '來源沒有紀錄的期間以 0 計' if filled else '') if t),
                    title=(f'{self.nice[y[0]]}，依{pretty(by)}' if by else '、'.join(self.nice[c] for c in y[:3]) + ('等' if len(y) > 3 else '')), facts=[self._line_facts(s) for s in out])

    def _line_facts(self, s):
        pts = [(k, v) for k, v in zip(s['k'], s['y']) if k not in self.partial] or list(zip(s['k'], s['y']))
        ks, vs = [p[0] for p in pts], np.array([p[1] for p in pts])
        at = dict(pts)
        f = dict(name=s['name'], n=len(pts), latest=self.label(ks[-1]), value=vs[-1], first=self.label(ks[0]), first_value=vs[0],
                 max=vs.max(), max_at=self.label(ks[int(vs.argmax())]), min=vs.min(), min_at=self.label(ks[int(vs.argmin())]))
        def chg(a, b): return dict(diff=b - a, pct=(b / a - 1) * 100 if a > 0 else None)
        if len(vs) > 1: f['prev'] = dict(at=self.label(ks[-2]), value=vs[-2], **chg(vs[-2], vs[-1])); f['since_first'] = chg(vs[0], vs[-1])
        lag = P.LAG.get(self.gran)
        if lag and lag > 1 and ks[-1] - lag in at: f['yoy'] = dict(at=self.label(ks[-1] - lag), value=at[ks[-1] - lag], **chg(at[ks[-1] - lag], vs[-1]))
        if len(vs) >= 8 and np.ptp(vs) > 0:
            tau, p = stats.kendalltau(ks, vs)
            f['trend'] = dict(tau=float(tau), p=float(p), word='上升' if p < .05 and tau > 0 else '下降' if p < .05 else '無明顯趨勢')
            step = np.diff(vs); base = step[:-1]
            mad = np.median(np.abs(base - np.median(base))) * 1.4826
            if mad > 0:
                z = (step[-1] - np.median(base)) / mad; f['jump_z'] = float(z)
        return f

    def _bar(self, spec, y):
        x, top = spec.get('x'), int(spec.get('top') or 15)
        if not x: raise ValueError("bar needs x: a category column or '@columns'")
        used = [] if x == '@columns' else [x]
        d, _ = self._slice(spec, used)
        when = prev = None
        if self.gran:
            ks = sorted(d['_p'].unique()); full = [k for k in ks if k not in self.partial] or ks
            k = full[-1]
            if spec.get('period') and spec['period'] != 'all':
                k = next((q for q in ks if self.label(q) == str(spec['period'])), None)
                if k is None: raise ValueError(f"period not in data: {spec['period']}")
            if spec.get('period') == 'all': when = f'{self.label(ks[0])} 至 {self.label(ks[-1])}'
            else:
                lag = P.LAG.get(self.gran, 1); pk = k - lag if k - lag in ks else None
                dp = d[d['_p'] == pk] if pk is not None else None
                d, when, prev = d[d['_p'] == k], self.label(k), (self.label(pk), dp) if pk is not None else None
        def tab(q):
            if x == '@columns': return pd.Series({c: getattr(q[c], self._agg(spec, c))() for c in y if q[c].notna().any()}, dtype=float)
            return q[q[x].astype(str).str.lower().map(lambda v: v not in BLANK)].groupby(x)[y[0]].agg(self._agg(spec, y[0])).dropna()
        s = tab(d).sort_values(ascending=False)
        how = self._agg(spec, y[0]); zeros = int((s == 0).sum()) if how == 'sum' else 0
        if zeros: s = s[s != 0]
        if len(s) < 2: raise ValueError('fewer than 2 bars')
        a, tot, n = s.iloc[:top], float(s.sum()), len(s)
        parts = x != '@columns' and how == 'sum' and (y[0] == COUNT or bool(REGION.search(x) or EXCLUSIVE.search(x) or self.cats.get(x, {}).get('totals')))
        f = dict(n=n, top=[dict(name=str(k), value=float(v), share=float(v / tot * 100) if parts and tot > 0 and s.min() >= 0 else None) for k, v in a.iloc[:3].items()],
                 bottom=dict(name=str(s.index[-1]), value=float(s.iloc[-1])), median=float(s.median()), when=when, zeros=zeros)
        if parts and s.min() >= 0: f['total'] = tot; f['top3_share'] = float(s.iloc[:3].sum() / tot * 100) if tot else None
        if prev is not None:
            q = tab(prev[1]).reindex(s.index); ch = ((s / q - 1) * 100).replace([np.inf, -np.inf], np.nan)[q > (q.max() * .02 if q.notna().any() else 0)].dropna()
            if len(ch) > 1: f['movers'] = dict(vs=prev[0], up=dict(name=str(ch.idxmax()), pct=float(ch.max()), a=float(q[ch.idxmax()]), b=float(s[ch.idxmax()])), down=dict(name=str(ch.idxmin()), pct=float(ch.min()), a=float(q[ch.idxmin()]), b=float(s[ch.idxmin()])))
        return dict(x=[str(k) for k in a.index], y=[float(v) for v in a], rest=n - len(a), zeros=zeros, unit=self.metrics[y[0]]['unit'], when=when,
                    how=self._over(d, used, y, how), title=('各項比較' if x == '@columns' else f'{self.nice[y[0]]}，依{pretty(x)}'), facts=f)

    def _heat(self, spec, y):
        by = spec.get('by')
        if not by: raise ValueError('heat needs by')
        r = self._line({**spec, 'type': 'line', 'top': spec.get('top') or 14, 'last': spec.get('last') or 24}, y)
        ks = sorted({k for s in r['series'] for k in s['k']})
        z = [[dict(zip(s['k'], s['y'])).get(k) for k in ks] for s in r['series']]
        return dict(x=[self.label(k) for k in ks], names=[s['name'] for s in r['series']], z=z, unit=r['unit'], how=r['how'], title=r['title'], partial=r['partial'], facts=r['facts'][:6])

    def _hist(self, spec, y):
        d, _ = self._slice(spec, []); v = d[y[0]].dropna()
        if len(v) < 20 or v.nunique() < 5: raise ValueError('too few values for a histogram')
        lo, hi = v.quantile([.005, .995])
        if v.min() >= 0 and hi > 10 * v.quantile(.75) > 0: hi = v.quantile(.9)          # a few giants would leave one bar
        w = v[(v >= lo) & (v <= hi)]
        n, e = np.histogram(w, bins=min(30, max(8, int(math.sqrt(len(w))))))
        q = v.quantile([.25, .5, .75, .95])
        return dict(edges=[float(a) for a in e], n=[int(a) for a in n], unit=self.metrics[y[0]]['unit'], title=f'{self.nice[y[0]]}的分布', how=f'另有 {len(v) - len(w):,} 筆過大或過小，不在圖內' if len(v) - len(w) else '',
                    clipped=int(len(v) - len(w)), facts=dict(n=len(v), mean=float(v.mean()), q1=float(q[.25]), median=float(q[.5]), q3=float(q[.75]), p95=float(q[.95]), max=float(v.max()), min=float(v.min())))

    def _scatter(self, spec, y):
        if len(y) != 2: raise ValueError('scatter needs exactly two metrics')
        d, _ = self._slice(spec, []); t = d[y].dropna()
        if len(t) < 8: raise ValueError('too few points')
        rho, p = stats.spearmanr(t[y[0]], t[y[1]])
        s = t.sample(min(len(t), 1500), random_state=1)
        names = next((c for c, i in self.cats.items() if d[c].nunique() > len(d) * .8), None)
        return dict(a=s[y[0]].tolist(), b=s[y[1]].tolist(), names=d.loc[s.index, names].tolist() if names else [self.label(k) for k in d.loc[s.index, '_p']] if self.gran else None,
                    xy=y, unit='', how='', title=f'{pretty(y[0])} 與 {pretty(y[1])}', facts=dict(n=len(t), rho=float(rho), p=float(p)))

    def _map(self, spec, y):
        if '_lat' not in self.df: raise ValueError('no coordinates')
        d, _ = self._slice(spec, []); d = d.dropna(subset=['_lat', '_lon'])
        if len(d) < 5: raise ValueError('too few points')
        s = d.sample(min(len(d), 4000), random_state=1)
        c = y[0] if y[0] != COUNT else None
        return dict(lat=s['_lat'].tolist(), lon=s['_lon'].tolist(), v=s[c].tolist() if c else None, unit=self.metrics[y[0]]['unit'], how='', title='位置分布' if not c else f'{pretty(c)}的位置分布', facts=dict(n=len(d)))

    # ---- defaults --------------------------------------------------------------------
    def main_metric(self):
        real = [c for c in self.metrics if c != COUNT]
        if not real: return COUNT
        def score(c):
            return (3 * bool(re.search(r'總計|合計|總數|總[人件戶次金]', c)) - 2 * bool(re.search(r'百分比|增減|年增|結構比|累計|備註', c)) + bool(self.metrics[c]['agg'] == 'sum') + self.df[c].notna().mean() - 2 * bool(self.gran and not self.df.loc[self.df['_p'] == self.df['_p'].max(), c].any()))
        return max(real, key=score)

    def siblings(self, m):
        measure = lambda c: (re.findall(r'指數|總價|單價|長度|距離|高度|寬度|深度|里程', c) or [''])[-1]
        i, kind = self.metrics[m], lambda c: (re.findall(r'面積|現值|戶數|人數|人次|件數|金額|筆數|棟數|車次|家數|所數|班數|校數|床數|死亡|容量|重量|數量|稅額', c) or [''])[-1]
        return [c for c, j in self.metrics.items() if c != COUNT and j['agg'] == i['agg'] and j['unit'] == i['unit'] and kind(c) == kind(m) and measure(c) == measure(m)
                and not re.search(r'總計|合計|小計|累計|增減|年增|結構比|總數', c) and self.df[c].notna().any()]

    def auto(self):
        m = self.main_metric(); sib = self.siblings(m); specs = []
        rep = {c: i for c, i in self.cats.items() if (i['n'] < .6 * len(self.df) or (len(self.df) <= 45 and not self.gran)) and not re.search(r'~|～', ''.join(i['top'][:3]))}
        cats = sorted(rep, key=lambda c: (c == '檔案' or bool(re.search(r'^月|月份$|月別$', c)), 0 if re.search(r'行政區|區別|轄區|地區', c) else 1, rep[c]['n'] < 3, abs(rep[c]['n'] - 10)))
        n = self.df['_p'].nunique() if self.gran else 0
        # never add up across a category that may overlap (tests / positives); draw it as lines instead
        split = next((c for c in cats if m != COUNT and not rep[c]['totals'] and (self.metrics[m]['agg'] == 'mean' or not REGION.search(c))), None)
        named_total = bool(re.search(r'總計|合計|總數|總', m)) or m == COUNT or len(sib) < 3
        big = [c for c in self.df[sib].mean().sort_values(ascending=False).index[:5]] if sib else []
        if n >= 3: specs.append(dict(type='line', y=[m], by=split, top=5) if split else dict(type='line', y=[m] if named_total else big))
        if cats: specs.append(dict(type='bar', x=cats[0], y=[m]))
        if len(sib) >= 3 and not split: specs.append(dict(type='bar', x='@columns', y=sib))
        if n >= 4 and cats and rep[cats[0]]['n'] >= 4 and cats[0] != split: specs.append(dict(type='heat', y=[m], by=cats[0]))
        elif n >= 3 and len(sib) >= 3 and named_total and not split: specs.append(dict(type='line', y=big))
        if '_lat' in self.df: specs.append(dict(type='map', y=[COUNT]))
        if m != COUNT and self.metrics[m]['agg'] == 'sum' and n < 3 and len(self.df) >= 40: specs.append(dict(type='hist', y=[m]))
        out = []
        for s in specs:
            try: out.append(self.compute({k: v for k, v in s.items() if v is not None}))
            except ValueError: pass
        if not out: raise Unusable('no chart could be drawn')
        return out[:4]
