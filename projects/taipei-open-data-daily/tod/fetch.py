"""Turn one data.gov.tw dataset into a table: metadata, download, decode, parse, join."""
import csv, io, json, re
from concurrent.futures import ThreadPoolExecutor
import pandas as pd, requests
from lxml import etree
from . import config as C
from .net import get


class Unusable(Exception):
    """The dataset cannot be analysed; the message says why."""


class Unreachable(Exception):
    """The source did not answer properly; says nothing about the data."""


def temporary(e):
    if isinstance(e, requests.HTTPError): return e.response.status_code in (403, 408, 429) or e.response.status_code >= 500
    return isinstance(e, (requests.RequestException, TimeoutError, Unreachable))


def private(d):
    """Drop columns that identify people, by name or because the values look like personal names."""
    def names(c):
        v = [x for x in d[c].astype(str).str.strip().unique() if x][:400]
        if len(v) < 5: return False
        masked = sum(bool(re.fullmatch(r'[\u4e00-\u9fff]{1,2}[ＯOo○〇◯●*＊ＸXx]{1,2}[\u4e00-\u9fff]?', x)) for x in v)
        plain = sum(bool(re.fullmatch(f'[{C.SURNAMES}][\u4e00-\u9fff]{{2}}', x)) and x[-1] not in '區市里路街縣鄉鎮村國局處所館園站場類業型人月歲部科課隊線橋校院店科學數' for x in v)
        return masked > .3 * len(v) or plain > .5 * len(v)
    drop = {c for c in d if re.search(C.PRIVATE_COLS, c, re.I) or names(c)}
    for p in [c for c in drop if re.search(r'姓名|負責人|代表人', c)]:        # the same person's name repeated in another column
        who = d[p].astype(str).str.strip()
        for c in d:
            if c not in drop and sum(len(w) > 1 and w == str(v).strip() for w, v in zip(who, d[c])) >= 3: drop.add(c)
    return d[[c for c in d if c not in drop]]


def meta(did):
    j = get(C.DATASET_API.format(id=did), timeout=30).json()
    if not j.get('success') or not j.get('result'): raise Unusable('metadata API returned nothing')
    return j['result']


def decode(b):
    if b[:2] in (b'\xff\xfe', b'\xfe\xff'): return b.decode('utf-16', 'replace')
    for enc in ('utf-8-sig', 'cp950', 'big5hkscs', 'gb18030'):
        try: return b.decode(enc)
        except UnicodeDecodeError: pass
    t = b.decode('utf-8', 'replace')
    if t.count('\ufffd') > len(t) * .002: t = b.decode('cp950', 'replace')
    if t.count('\ufffd') > len(t) * .02: raise Unusable('unknown text encoding')
    return t


def _csv(t):
    head = t[:20000]
    sep = max(',\t;|', key=lambda s: head.count(s))
    rows = [r for r in csv.reader(io.StringIO(t), delimiter=sep) if any(c.strip() for c in r)]
    if len(rows) < 2: raise Unusable('no rows')
    widths = pd.Series([len(r) for r in rows[:200]])
    w = int(widths.mode().iloc[-1])
    # the header is the first full-width row; anything above it is a printed title
    h = next(i for i, r in enumerate(rows) if sum(bool(c.strip()) for c in r) >= max(2, w * .6))
    body = [(r + [''] * w)[:w] for r in rows[h + 1:]]
    return pd.DataFrame(body, columns=_names((rows[h] + [''] * w)[:w]), dtype=str)


def _names(cols):
    out, n = [], {}
    for i, c in enumerate(cols):
        c = re.sub(r'\s+', ' ', str(c)).strip().strip('"\ufeff') or f'欄{i + 1}'
        n[c] = n.get(c, 0) + 1
        out.append(c if n[c] == 1 else f'{c} ({n[c]})')
    return out


def _records(j, depth=0):
    """Largest list of dicts anywhere near the top of a JSON document."""
    if isinstance(j, list):
        return j if j and isinstance(j[0], dict) else []
    if isinstance(j, dict) and depth < 5:
        return max((_records(v, depth + 1) for v in j.values()), key=len, default=[])
    return []


def _json(t):
    r = _records(json.loads(t))
    if not r: raise Unusable('JSON holds no table')
    d = pd.json_normalize(r, max_level=1)
    d = d.loc[:, [not d[c].map(lambda v: isinstance(v, (list, dict))).any() for c in d]]
    d.columns = _names(d.columns)
    return d.astype(object).where(d.notna(), '').astype(str)


def _xml(b):
    root = etree.fromstring(b, etree.XMLParser(recover=True, resolve_entities=False, no_network=True, huge_tree=False))
    if root is None: raise Unusable('broken XML')
    best = max(root.iter(), key=lambda e: len(e) if len(e) and len(e[0]) else 0)
    rows = [{etree.QName(c).localname: (c.text or '').strip() for c in e if isinstance(c.tag, str)}
            for e in best if isinstance(e.tag, str)]
    if len(rows) < 2: raise Unusable('XML holds no table')
    d = pd.DataFrame(rows).fillna('')
    d.columns = _names(d.columns)
    return d.astype(str)


def parse(b, fmt):
    s = b[:400].lstrip(b'\xef\xbb\xbf \r\n\t').lower()
    if not s: raise Unusable('empty file')
    if s.startswith((b'<!doctype html', b'<html')): raise Unusable('server returned a web page')
    if s.startswith(b'pk\x03\x04'): raise Unusable('zip file')
    if s[:1] in b'[{': return _json(decode(b))
    if s.startswith(b'<') and fmt != 'CSV': return _xml(b)
    return _csv(decode(b))


def year_in(s):
    """Newest western year mentioned in a file description (ROC or AD), else 0."""
    ys = [int(y) for y in re.findall(r'(?<!\d)(20[0-3]\d)(?!\d)', s)]
    ys += [int(y) + 1911 for y in re.findall(r'(?<!\d)(1[0-3]\d|[5-9]\d)(?=\s*年|\d{2}(?!\d)|Q|學年)', s)]
    return max(ys, default=0)


def table(m):
    """-> (DataFrame of strings, notes). Joins files that share the same columns."""
    dist = [d for d in m.get('distribution') or [] if (d.get('resourceDownloadUrl') or '').lower().startswith('http')]
    by = {}
    for d in dist: by.setdefault((d.get('resourceFormat') or '').upper().strip(), []).append(d)
    fmt = next((f for f in ('CSV', 'JSON', 'XML') if by.get(f)), None)
    if not fmt: raise Unusable('no CSV / JSON / XML file')
    res = sorted(by[fmt], key=lambda d: -year_in(d.get('resourceDescription') or ''))
    notes, total = [], len(res)
    if total > C.MAX_FILES: notes.append(f'此資料集共 {total} 個檔案，只讀取較新的 {C.MAX_FILES} 個。')

    def one(d):
        try:
            t = parse(get(d['resourceDownloadUrl']).content, fmt)
            names = {f['name'].strip(): re.sub(r'\s+', ' ', f.get('description') or '').strip() for f in d.get('resourceField') or [] if f.get('name')}
            # English field names: use the Chinese description when it is short
            ren = {c: names[c] for c in t if re.fullmatch(r'[\x00-\x7f]+', c) and re.search(r'[\u4e00-\u9fff]', names.get(c, '')) and len(names[c]) <= 24}
            if len(set(ren.values())) == len(ren): t = t.rename(columns=ren)
            t.columns = _names(t.columns)
            return d, t, None
        except Exception as e:
            return d, None, (temporary(e), f'{type(e).__name__}: {e}'[:160])

    with ThreadPoolExecutor(4) as ex: got = list(ex.map(one, res[:C.MAX_FILES]))
    ok = [(d, t) for d, t, _ in got if t is not None and len(t)]
    if not ok: raise (Unreachable if any(e and e[0] for _, _, e in got) else Unusable)('; '.join(sorted({e[1] if e else 'no rows' for _, _, e in got}))[:300])
    groups = {}
    for d, t in ok: groups.setdefault(tuple(sorted(t.columns)), []).append((d, t))
    best = max(groups.values(), key=lambda g: (max(year_in(d.get('resourceDescription') or '') for d, _ in g), sum(len(t) for _, t in g)))
    if len(ok) < len(got): notes.append(f'{len(got) - len(ok)} 個檔案無法讀取，已略過。')
    if len(best) < len(ok): notes.append(f'有 {len(ok) - len(best)} 個檔案欄位不同，未併入。')
    parts = []
    for d, t in best:
        t = t[best[0][1].columns].copy()
        if len(best) > 1: t['檔案'] = re.sub(r'\s+', ' ', d.get('resourceDescription') or '').strip()[:60]
        parts.append(t)
    df = pd.concat(parts, ignore_index=True)
    before = len(df)
    df = df.drop_duplicates(subset=[c for c in df if c != '檔案'], ignore_index=True)
    if before - len(df) > 0: notes.append(f'移除 {before - len(df):,} 筆完全重複的列。')
    if any(re.search(r'[?&]limit=\d+', d['resourceDownloadUrl'], re.I) and len(t) in (1000, 2000, 5000, 10000) for d, t in best):
        notes.append('來源 API 有筆數上限，這份只是最近的一部分資料。')
    return df, notes
