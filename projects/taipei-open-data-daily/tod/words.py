"""Plain Chinese sentences from computed facts, and the check that written numbers are real."""
import math, re


SCALE = {'千元': 1e3, '萬元': 1e4, '百萬元': 1e6, '億元': 1e8}


def num(v, unit=''):
    if v is None or (isinstance(v, float) and math.isnan(v)): return '無資料'
    a = abs(v)
    if unit in SCALE: v, a, unit = v * SCALE[unit], a * SCALE[unit], '元'
    if a >= 1e8: s = f'{v / 1e8:,.2f}'.rstrip('0').rstrip('.') + ' 億'
    elif a >= 1e4: s = f'{v / 1e4:,.1f}'.rstrip('0').rstrip('.') + ' 萬'
    elif a >= 1000 or float(v).is_integer(): s = f'{v:,.0f}'
    elif a >= 100: s = f'{v:,.1f}'
    else: s = f'{v:,.2f}'.rstrip('0').rstrip('.')
    return s + ('%' if unit == '%' else unit if unit and s[-1] in '萬億' else f' {unit}' if unit else '')


def move(c, u=''):
    if c['diff'] == 0: return '持平'
    way = '增加' if c['diff'] > 0 else '減少'
    if u == '%': return '持平' if abs(c['diff']) < .005 else f"{way} {abs(c['diff']):.2f} 個百分點"
    if c['pct'] is None: return f"{way} {num(abs(c['diff']), u)}"
    return '持平' if abs(c['pct']) < .05 else f"{'增加' if c['diff'] > 0 else '減少'} {abs(c['pct']):.1f}%"


def sentences(c):
    u, f, out = c.get('unit', ''), c['facts'], []
    if c['type'] == 'line':
        for x in f[:3]:
            t = f"{x['name']}：{x['latest']} 為 {num(x['value'], u)}"
            if 'yoy' in x and (x['yoy']['pct'] is not None or 'prev' not in x or x['yoy']['diff'] == 0): t += f"，比去年同期{move(x['yoy'], u)}"
            elif 'prev' in x: t += f"，比 {x['prev']['at']} {move(x['prev'], u)}"
            if x['n'] >= 5: t += f"；最高是 {x['max_at']} 的 {num(x['max'], u)}，最低是 {x['min_at']} 的 {num(x['min'], u)}"
            out.append(t + '。')
        x = f[0]
        if 'trend' in x and len(f) == 1:
            out.append(f"{x['first']} 至 {x['latest']} 整體{'呈' + x['trend']['word'] + '趨勢' if x['trend']['word'] != '無明顯趨勢' else '沒有明顯的單一方向'}（Kendall 檢定 p {'< 0.001' if x['trend']['p'] < .001 else '= ' + format(x['trend']['p'], '.3f')}）。")
        if len(f) == 1 and abs(x.get('jump_z', 0)) > 4: out.append(f"{x['latest']} 的變動幅度明顯大於過去的正常波動，值得查原因。")
    elif c['type'] == 'bar':
        a = f['top'][0]
        of = '' if c['title'].startswith('各項') else c['title'].split('，依')[0]
        t = f"{(f['when'] + ' ') if f['when'] else ''}{of}最高的是{a['name']}，{num(a['value'], u)}"
        if a.get('share') and f['n'] > 2: t += f"，占全部的 {a['share']:.1f}%"
        out.append(t + f"；最低的是{f['bottom']['name']}，{num(f['bottom']['value'], u)}。")
        if f.get('top3_share') and f['n'] >= 6: out.append(f"前三名合計占 {f['top3_share']:.1f}%。")
        if 'movers' in f and u != '%':
            m = f['movers']
            if m['up']['pct'] > 0: out.append(f"與 {m['vs']} 相比，{m['up']['name']}增加最多（{m['up']['pct']:+.1f}%）" + (f"，{m['down']['name']}減少最多（{m['down']['pct']:+.1f}%）。" if m['down']['pct'] < 0 else '。'))
    elif c['type'] == 'hist':
        out.append(f"共 {f['n']:,} 筆，中位數 {num(f['median'], u)}，一半落在 {num(f['q1'], u)} 到 {num(f['q3'], u)} 之間；最大值 {num(f['max'], u)}。")
    elif c['type'] == 'scatter':
        k = abs(f['rho']); w = '幾乎沒有關係' if k < .2 or f['p'] > .05 else ('弱' if k < .4 else '中等' if k < .7 else '強') + ('正' if f['rho'] > 0 else '負') + '相關'
        out.append(f"{f['n']:,} 個點，兩者{w}（Spearman ρ = {f['rho']:.2f}）。")
    elif c['type'] == 'map': out.append(f"共 {f['n']:,} 個有座標的地點。")
    return out


def auto_notes(charts):
    s = [t for c in charts for t in sentences(c)]
    first = s[0] if s else ''
    return dict(headline=re.split('；|。', first)[0], findings=s[:5], caveat='', auto=True)


# ---- number check -----------------------------------------------------------------------
PCT, PLAIN = {'pct', 'share', 'top3_share'}, {'n', 'zeros', 'rest', 'clipped', 'tau', 'p', 'rho', 'jump_z'}


class Pool:
    """Numbers a reader can find in the charts: `num` in display units, `pct` percentages."""
    def __init__(self, charts=()):
        self.num, self.pct = set(), set()
        for c in charts:
            spec, unit = c.get('spec') or {}, c.get('unit')
            given = set((spec.get('names') or {}).values())            # labels written for the page prove nothing
            self._walk({k: v for k, v in c.items() if k not in ('spec', 'title', 'unit')}, SCALE.get(unit, 1), unit == '%', given)
            self._walk([*(spec.get('names') or {}), spec.get('y'), spec.get('where')], 1, False, ())

    def _walk(self, v, scale, pct, given):
        if isinstance(v, bool) or v is None: return
        if isinstance(v, (int, float)):
            if math.isfinite(v): (self.pct if pct else self.num).add(abs(float(v)) * scale); pct and self.num.add(abs(float(v)))
        elif isinstance(v, str):
            if v in given: return
            for x, p in re.findall(r'(\d[\d,]*\.?\d*)\s*([%％]?)', v): (self.pct if p else self.num).add(abs(float(x.replace(',', ''))))
        elif isinstance(v, dict):
            for k, x in v.items():
                if k == 'k': continue                                   # internal period numbers
                self._walk(x, 1 if k in PCT | PLAIN else scale, k in PCT or (pct and k not in PLAIN), given)
        elif isinstance(v, (list, tuple)): [self._walk(x, scale, pct, given) for x in v]

    def add(self, other): self.num |= other.num; self.pct |= other.pct


def unsupported(text, pool):
    """Numbers in text that match nothing computed, at the precision they were written."""
    bad = []
    for m in re.finditer(r'(\d[\d,]*(?:\.\d+)?)\s*(百萬|萬|億|千)?\s*(%|％|個?百分點|倍|成|年)?', text):
        raw, tail = m[1].replace(',', ''), m[3] or ''
        mul = {'百萬': 1e6, '萬': 1e4, '億': 1e8, '千': 1e3}.get(m[2], 1)
        v = float(raw) * mul; step = 10 ** -(len(raw.split('.')[1]) if '.' in raw else 0) * mul
        near = lambda x, ns: any(abs(x - n) <= step * .51 + 1e-9 for n in ns)
        if tail in ('%', '％') or '百分點' in tail: ok = near(v, pool.pct)
        elif tail == '倍': ok = near(v, {p / 100 for p in pool.pct} | {1 + p / 100 for p in pool.pct})
        elif tail == '成': ok = any(abs(v * 10 - p) <= 5 for p in pool.pct)
        else: ok = (mul == 1 and '.' not in raw and v <= 12) or near(v, pool.num) or (tail == '年' and 30 <= v <= 160 and near(v + 1911, pool.num))      # small counts, months, ranks
        if not ok: bad.append(m[0].strip())
    return bad
