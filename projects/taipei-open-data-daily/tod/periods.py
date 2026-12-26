"""Read Taiwanese date notations (ROC / AD years, halves, quarters, weeks) as sortable periods.

A period is (gran, key): Y year, H half, Q quarter, M month, W week, D day. Keys are integers
that increase by one per step, so gaps and year-on-year lags are plain arithmetic."""
import datetime as dt, re, unicodedata

LAG = {'Y': 1, 'H': 2, 'Q': 4, 'M': 12, 'W': 53}
NAME = {'Y': '年', 'H': '半年', 'Q': '季', 'M': '月', 'W': '週', 'D': '日'}
CN = {'一': 1, '二': 2, '三': 3, '四': 4, '上': 1, '下': 2}


def norm(s):
    return re.sub(r'\s+', '', unicodedata.normalize('NFKC', str(s))).replace('民國', '').replace('西元', '')


def year(n):
    n = int(n)
    if 1900 <= n <= 2100: return n
    return n + 1911 if 30 <= n <= 160 else None


def _mk(g, y, k=1):
    if y is None: return None
    if g == 'Y': return ('Y', y)
    if g == 'H': return ('H', y * 2 + k - 1) if k in (1, 2) else None
    if g == 'Q': return ('Q', y * 4 + k - 1) if 1 <= k <= 4 else None
    if g == 'M': return ('M', y * 12 + k - 1) if 1 <= k <= 12 else None
    if g == 'W': return ('W', y * 53 + k - 1) if 1 <= k <= 53 else None


def day(y, m, d):
    try: return ('D', dt.date(year(y), int(m), int(d)).toordinal())
    except (TypeError, ValueError): return None


def parse(s, bare=''):
    """bare: which unpunctuated digit runs may be dates here ('Y', 'M', 'D' in any mix)."""
    s = norm(s)
    if not s: return None
    m = re.match(r'(\d{2,4})(?:年度?|學年度?)$', s)
    if m: return _mk('Y', year(m[1]))
    m = re.match(r'(\d{2,4})年度?第?([1-4一二三四])季', s) or re.match(r'(\d{2,4})年?[-_/]?[Qq]([1-4])$', s)
    if m: return _mk('Q', year(m[1]), CN.get(m[2]) or int(m[2]))
    m = re.match(r'(\d{2,4})年度?\(?([上下])半年', s)
    if m: return _mk('H', year(m[1]), CN[m[2]])
    if re.match(r'\d{2,4}年度?\d{1,2}月?[-~至～]\d{1,2}月', s): return _mk('Y', year(re.match(r'\d+', s)[0]))
    m = re.match(r'(\d{2,4})[年/.\-](\d{1,2})[月/.\-](\d{1,2})日?(?!\d{2,}$)', s)
    if m: return day(*m.groups())
    m = re.match(r'(\d{2,4})(?:年度?|[/.\-_])(\d{1,2})月?(?:底|份)?$', s)
    if m: return _mk('M', year(m[1]), int(m[2]))
    m = re.match(r'(\d{8})(?:T?\d{4,6}.*)?$', s)
    if m and 'D' in bare: return day(s[:4], s[4:6], s[6:8])
    if s.isdigit():
        n = len(s)
        if n == 7 and 'D' in bare: return day(s[:3], s[3:5], s[5:])
        if n == 6 and 'M' in bare and s[:2] in ('19', '20'): return _mk('M', year(s[:4]), int(s[4:]))
        if n == 5 and 'M' in bare: return _mk('M', year(s[:3]), int(s[3:]))
        if n == 4 and s[:2] in ('19', '20') and 'Y' in bare: return _mk('Y', int(s))
        if n in (2, 3) and 'Y' in bare: return _mk('Y', year(s))
    return None


def partial(s):
    """115年1-11月: a year that only covers some months."""
    return bool(re.match(r'\d{2,4}年度?\d{1,2}月?[-~至～]\d{1,2}月', norm(s)))


def label(p):
    g, k = p
    if g == 'Y': return str(k)
    if g == 'H': return f"{k // 2} {'上' if k % 2 == 0 else '下'}半年"
    if g == 'Q': return f'{k // 4} Q{k % 4 + 1}'
    if g == 'M': return f'{k // 12}-{k % 12 + 1:02d}'
    if g == 'W': return f'{k // 53} W{k % 53 + 1:02d}'
    return dt.date.fromordinal(k).isoformat()


def of_date(g, d):
    return {'Y': d.year, 'H': d.year * 2 + (d.month > 6), 'Q': d.year * 4 + (d.month - 1) // 3,
            'M': d.year * 12 + d.month - 1, 'W': d.year * 53 + d.isocalendar()[1] - 1, 'D': d.toordinal()}[g]


def end(p):
    """Last day of a period."""
    g, k = p
    if g == 'D': return dt.date.fromordinal(k)
    y = year_of(p)
    if g == 'W': return dt.date(y, 1, 1) + dt.timedelta(days=min(364, (k % 53 + 1) * 7))
    m = {'Y': 12, 'H': (k % 2 + 1) * 6, 'Q': (k % 4 + 1) * 3, 'M': k % 12 + 1}[g]
    return dt.date(y + m // 12, m % 12 + 1, 1) - dt.timedelta(days=1)


def year_of(p):
    g, k = p
    return dt.date.fromordinal(k).year if g == 'D' else k // {'Y': 1, 'H': 2, 'Q': 4, 'M': 12, 'W': 53}[g]


def combine(y, kind, v):
    """Year column plus a separate month / quarter / half / week column."""
    v = norm(v)
    if '累計' in v or (kind == 'Q' and '月' in v): return None
    m = re.search(r'\d+', v)
    if kind == 'H':
        c = re.search(r'[上下]', v)
        return _mk('H', y, CN[c[0]]) if c else None
    if kind == 'Q' and not m:
        c = re.search(r'[一二三四]', v)
        return _mk('Q', y, CN[c[0]]) if c else None
    if not m or len(m[0]) > 2 or re.search(r'\d+\D+\d+', v): return None
    return _mk(kind, y, int(m[0]))
