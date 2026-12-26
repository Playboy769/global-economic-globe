"""Pick five themes and one dataset each. Random, but repeatable for a given date."""
import datetime as dt, hashlib, json, random
from concurrent.futures import ThreadPoolExecutor
from . import config as C, fetch, files
from .analyze import Table


def load_history():
    return json.loads(C.HISTORY.read_text(encoding='utf-8')) if C.HISTORY.exists() else dict(used={}, failed={})


def save_history(h):
    files.dump(C.HISTORY, h)


def order_themes(day, hist, rng):
    """Longest-unused themes come up more often; ties are random."""
    def idle(k):
        last = max((u['dates'][-1] for u in hist['used'].values() if u.get('theme') == k), default=None)
        return (day - dt.date.fromisoformat(last)).days if last else 30
    return sorted(C.THEMES, key=lambda k: rng.random() ** (1 / max(1, idle(k))), reverse=True)


def candidates(items, theme, day, hist, rng):
    pools = {a: [] for a in ('ntpc', 'tpe', 'other')}
    fams = {items_by['family'] for items_by in hist['used'].values() if (day - dt.date.fromisoformat(items_by['dates'][-1])).days < 14}
    for i in items:
        if i['theme'] != theme or i['family'] in fams: continue
        bad = hist['failed'].get(i['id'])
        if bad and (day - dt.date.fromisoformat(bad['date'])).days < (C.RETRY_DAYS_NETWORK if bad.get('temporary') else C.RETRY_DAYS): continue
        used = hist['used'].get(i['id'])
        if used and used['updated'] >= i['updated']: continue          # only again after an update
        w = i['shape'] * (2 if any(x in i['freq'] for x in ('日', '時', '分', '天', '月', '季')) else 1) * (.3 if used else 1)
        pools[i['area'] if i['area'] in ('ntpc', 'tpe') else 'other'].append((random.Random(f"{day}|{i['id']}").random() ** (1 / w), i))
    for v in pools.values(): v.sort(key=lambda t: -t[0])
    out, seen = [], set()
    share = dict(ntpc=.4, tpe=.4, other=.2)
    while any(pools.values()) and len(out) < C.TRIES_PER_THEME:
        live = [a for a in pools if pools[a]]
        a = rng.choices(live, [share[x] for x in live])[0]
        i = pools[a].pop(0)[1]
        if i['family'] in seen: continue
        seen.add(i['family']); out.append(i)
    return out


def digest(df):
    return hashlib.sha256(df.to_csv(index=False).encode('utf-8', 'replace')).hexdigest()[:16]


def rich(charts):
    """Worth a reader's time: several views, or one long series."""
    n = max((f['n'] for c in charts if c['type'] == 'line' for f in c['facts']), default=0)
    return len(charts) >= 2 or n >= 8


def attempt(item, day, hist):
    m = fetch.meta(item['id'])
    raw, notes = fetch.table(m)
    raw = fetch.private(raw)
    h = digest(raw)
    if (hist['used'].get(item['id']) or {}).get('hash') == h: raise fetch.Unusable('content unchanged since last time')
    t = Table(raw, item, day, notes)
    charts = t.auto()
    if not rich(charts): raise fetch.Unusable('only one short chart')
    return dict(item=item, meta=m, raw=raw, notes=notes, table=t, charts=charts, hash=h)


def pick(items, day, hist, log=print):
    rng = random.Random(f'{day}')
    themes = order_themes(day, hist, rng)
    lists = {k: candidates(items, k, day, hist, rng) for k in themes}

    def one(theme):
        fails = []
        for i in lists[theme]:
            try: return theme, attempt(i, day, hist), fails
            except Exception as e:
                fails.append((i, f'{type(e).__name__}: {e}'[:200], fetch.temporary(e)))
        return theme, None, fails

    got, rest = [], themes
    while len(got) < C.PICKS and rest:
        batch, rest = rest[:C.PICKS - len(got)], rest[C.PICKS - len(got):]
        with ThreadPoolExecutor(len(batch)) as ex:
            for theme, r, fails in ex.map(one, batch):
                for i, why, temp in fails:
                    log(f"  skip {i['id']} {i['title'][:30]}: {why}")
                    hist['failed'][i['id']] = dict(date=str(day), why=why, temporary=temp)
                if r: got.append(r); log(f"  pick [{theme}] {r['item']['id']} {r['item']['title']}")
                else: log(f'  no usable dataset for theme {theme}')
    return got
