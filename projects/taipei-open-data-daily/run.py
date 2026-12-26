"""Taipei / New Taipei open-data daily.

  python run.py prepare [--date D] [--force]   pick, download, analyse, publish an automatic page
  python run.py brief [D]                      print what Claude needs to write the commentary
  python run.py query D ID spec.json           compute one extra chart / table (numbers become citable)
  python run.py publish [D]                    check data/days/D/notes.json and rebuild the pages
Exit codes of prepare: 0 five datasets, 1 nothing usable or offline, 3 fewer than five, 4 another run is busy.
  python run.py status                         what exists, how many datasets are left
"""
import argparse, collections, datetime as dt, json, os, shutil, sys, time, traceback
from pathlib import Path
import pandas as pd
from tod import catalog, config as C, files, net, render, select, words
from tod.analyze import Table

DAYS = C.DATA / 'days'
KEEP_RAW_DAYS = 45


def log(*a):
    line = f"{dt.datetime.now():%H:%M:%S} " + ' '.join(map(str, a))
    print(line, flush=True)
    C.DATA.mkdir(exist_ok=True)
    with open(C.DATA / 'last-run.log', 'a', encoding='utf-8') as f: f.write(line + '\n')


dump = files.dump


def read(path, default=None):
    return json.loads(path.read_text(encoding='utf-8')) if path.exists() else default


def load_table(day, e):
    raw = pd.read_csv(DAYS / day / f"{e['item']['id']}.csv.gz", dtype=str, keep_default_na=False)
    return Table(raw, e['item'], dt.date.fromisoformat(day), e['raw_notes'])


def catalogue(day):
    try: items = catalog.build(day); log(f'catalogue: {len(items):,} usable datasets'); return items
    except Exception as ex:
        if not C.INDEX.exists(): raise
        old = catalog.load(); log(f"catalogue download failed ({ex}); using the copy of {old['date']}"); return old['items']


def online(wait=80):
    """The computer may have just woken up: give the network a moment."""
    end = time.monotonic() + wait
    while True:
        try: net.get('https://data.gov.tw/robots.txt', timeout=15, tries=1); return True
        except Exception as ex:
            if time.monotonic() > end: log(f'data.gov.tw cannot be reached: {ex}'); return False
            time.sleep(8)


def prepare(a):
    day = dt.date.fromisoformat(a.date) if a.date else dt.date.today()
    folder = DAYS / str(day)
    old = read(folder / 'day.json')
    if old and not a.force and not (old.get('network') and not (folder / 'notes.json').exists()):
        if not (C.SITE / 'days' / f'{day}.html').exists(): build(str(day))
        log(f'{day} already prepared'); return 0 if len(old['entries']) == C.PICKS else 3
    files.write(C.DATA / 'last-run.log', '')
    log('prepare', day)
    if not online(): return 1
    hist = select.load_history()
    for i in [i for i, u in hist['used'].items() if str(day) in u['dates']]:
        u = hist['used'][i]; u['dates'].remove(str(day))
        if not u['dates']: del hist['used'][i]
    got = select.pick(catalogue(day), day, hist, log)
    if not got: log('nothing usable today; pages left as they were'); return 1
    if folder.exists(): files.retry(lambda: shutil.rmtree(folder))
    folder.mkdir(parents=True)
    entries = []
    for g in got:
        i, t = g['item'], g['table']
        g['raw'].to_csv(folder / f"{i['id']}.csv.gz", index=False)
        before = hist['used'].get(i['id'])
        entries.append(dict(item=i, desc=(g['meta'].get('description') or '')[:600], licence=g['meta'].get('license'), raw_notes=g['notes'], notes=t.notes,
                            rows=t.rows, newest=t.newest, period=t.period_col, before=before and dict(date=before['dates'][-1], key=before.get('key')), charts=g['charts']))
        f = g['charts'][0]['facts']; f = f[0] if isinstance(f, list) else f
        hist['used'][i['id']] = dict(title=i['title'], theme=i['theme'], family=i['family'], updated=i['updated'], hash=g['hash'], dates=(before['dates'] if before else []) + [str(day)],
                                     key=dict(title=g['charts'][0]['title'], latest=f.get('latest') or f.get('when'), value=f.get('value') or (f.get('top') or [{}])[0].get('value')))
    dump(folder / 'day.json', dict(date=str(day), made=f'{dt.datetime.now():%Y-%m-%d %H:%M}', entries=entries,
                                 network=len(got) < C.PICKS and any(f.get('temporary') and f['date'] == str(day) for f in hist['failed'].values())))
    select.save_history(hist)
    build(str(day)); prune(day)
    log(f'done: {len(entries)} datasets -> {C.SITE / "index.html"}')
    return 0 if len(entries) == C.PICKS else 3


def prune(day):
    """Drop raw tables older than KEEP_RAW_DAYS; computed results and pages stay."""
    for f in DAYS.glob('????-??-??/*.csv.gz'):
        if (day - dt.date.fromisoformat(f.parent.name)).days > KEEP_RAW_DAYS: f.unlink()


def build(day):
    d = read(DAYS / day / 'day.json'); notes = read(DAYS / day / 'published.json', {})
    for e in d['entries']:
        n = notes.get(e['item']['id'])
        e['charts'] = (n or {}).get('_charts') or e['charts']
        e['text'] = n or words.auto_notes(e['charts'])
    d['overview'] = notes.get('overview', '')
    render.day(d)
    render.index([summary(p) for p in sorted(DAYS.glob('????-??-??/day.json'), reverse=True)])


def summary(p):
    d = read(p); notes = read(p.parent / 'published.json', {})
    return dict(date=d['date'], overview=notes.get('overview', ''), items=[dict(theme=e['item']['theme'], title=e['item']['title'], id=e['item']['id'],
                headline=(notes.get(e['item']['id']) or words.auto_notes(e['charts']))['headline']) for e in d['entries']])


def short(c):
    keep = {k: c[k] for k in ('type', 'title', 'unit', 'how', 'when', 'facts', 'partial', 'spec') if c.get(k)}
    if c['type'] == 'bar': keep['values'] = dict(zip(c['x'], c['y']))
    if c['type'] == 'line': keep['last_values'] = {s['name']: dict(zip(s['x'][-6:], s['y'][-6:])) for s in c['series']}
    return keep


def compact(o):
    if isinstance(o, float): return float(f'{o:.6g}')
    if isinstance(o, dict): return {k: compact(v) for k, v in o.items()}
    return [compact(v) for v in o] if isinstance(o, list) else o


def brief(a):
    day = a.date or str(dt.date.today()); d = read(DAYS / day / 'day.json')
    if not d: print(f'{day} is not prepared'); return 1
    for e in d['entries']:
        t = load_table(day, e); i = e['item']
        print(f"\n{'=' * 20} {i['id']} [{C.THEMES[i['theme']][0]}] {i['title']}｜{i['org']}｜{i['freq']}｜資料列 {e['rows']:,}｜最新 {e['newest']}")
        print('說明:', e['desc'][:300]); print('處理:', '；'.join(e['notes']) or '無')
        if e['before']: print('上次:', json.dumps(e['before'], ensure_ascii=False))
        print('時間欄:', e['period'], '｜數值欄:', json.dumps({c: f"{m['agg']} {m['unit']}".strip() for c, m in list(t.metrics.items())[:40]}, ensure_ascii=False))
        print('分類欄:', json.dumps({c: m['top'][:10] + ([f"共 {m['n']} 類"] if m['n'] > 10 else []) for c, m in t.cats.items()}, ensure_ascii=False))
        print('樣本:', t.df.drop(columns=[COL for COL in ('筆數', '_lat', '_lon') if COL in t.df]).tail(3).to_dict('records'))
        for c in e['charts']: print('圖:', json.dumps(compact(short(c)), ensure_ascii=False, default=float))
    print('\nnotes.json ->', DAYS / day / 'notes.json')
    return 0


def query(a):
    d = read(DAYS / a.date / 'day.json'); e = next((e for e in d['entries'] if e['item']['id'] == a.id), None)
    if not e: print('no such dataset that day'); return 1
    try: c = load_table(a.date, e).compute(json.loads(Path(a.spec).read_text(encoding='utf-8')))
    except ValueError as ex: print('ERROR', ex); return 2
    q = DAYS / a.date / 'queries.json'; old = read(q, {}); old.setdefault(a.id, []).append({k: v for k, v in c.items() if k not in ('lat', 'lon', 'a', 'b')}); dump(q, old)
    print(json.dumps(compact({k: v for k, v in c.items() if k not in ('lat', 'lon', 'a', 'b', 'names')} if c['type'] != 'heat' else c), ensure_ascii=False, default=float)); return 0


def publish(a):
    day = a.date or str(dt.date.today()); folder = DAYS / day
    d, extra = read(folder / 'day.json'), read(folder / 'queries.json', {})
    try: notes = read(folder / 'notes.json')
    except ValueError as ex: print(f'NOT PUBLISHED\nnotes.json is not valid JSON: {ex}'); return 2
    if not d or not isinstance(notes, dict): print('missing day.json or notes.json'); return 1
    bad, everything = [], words.Pool()
    for e in d['entries']:
        i = e['item']['id']; n = notes.get(i)
        if not n: bad.append(f'{i}: no entry in notes.json'); continue
        texts = [n.get('headline', ''), n.get('caveat', '') or '', *(n.get('findings') if isinstance(n.get('findings'), list) else [None])] if isinstance(n, dict) else [None]
        if not all(isinstance(s, str) for s in texts) or not isinstance(n.get('charts', []), list): bad.append(f'{i}: headline / caveat must be text, findings a list of texts, charts a list'); continue
        charts = e['charts']; n.pop('_charts', None)
        if n.get('charts'):
            t, charts = load_table(day, e), []
            for k, s in enumerate(n['charts'][:4]):
                try: charts.append(t.compute(s))
                except Exception as ex: bad.append(f'{i} chart {k + 1}: {ex}')
            n['_charts'] = charts
        nums = words.Pool(charts + extra.get(i, []) + e['charts'] + [dict(facts=[e['rows'], e['newest'], e['notes'], e['item']['title'], e['before']])]); everything.add(nums)
        fs = n.get('findings') or []
        if not n.get('headline') or not 2 <= len(fs) <= 6: bad.append(f'{i}: needs a headline and 2-6 findings')
        for s in [n.get('headline', ''), *fs, *(str(c.get('title') or '') for c in n.get('charts') or [] if isinstance(c, dict)), n.get('caveat') or '']:
            for x in words.unsupported(s, nums): bad.append(f'{i}: number "{x}" is not in the computed results: {s[:60]}')
    for x in words.unsupported(str(notes.get('overview') or ''), everything): bad.append(f'overview: number "{x}" is not in the computed results')
    if bad: print('NOT PUBLISHED\n' + '\n'.join(bad)); return 2
    dump(folder / 'published.json', notes)
    build(day); log(f'published {day} with commentary'); return 0


def status(a):
    it, h = catalog.load() if C.INDEX.exists() else None, select.load_history()
    if it: print('catalogue', it['date'], len(it['items']), dict(collections.Counter(i['theme'] for i in it['items'])))
    print('used', len(h['used']), 'failed', len(h['failed']))
    for p in sorted(DAYS.glob('*/day.json'))[-10:]: print(p.parent.name, 'commentary' if (p.parent / 'published.json').exists() else 'automatic', [e['item']['title'][:14] for e in read(p)['entries']])
    return 0


if __name__ == '__main__':
    for s in (sys.stdout, sys.stderr):
        if s: s.reconfigure(encoding='utf-8', errors='replace')
    if sys.stdout is None: sys.stdout = sys.stderr = open(os.devnull, 'w', encoding='utf-8')     # pythonw
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter); sp = p.add_subparsers(dest='cmd', required=True)
    x = sp.add_parser('prepare'); x.add_argument('--date'); x.add_argument('--force', action='store_true')
    for n in ('brief', 'publish'): sp.add_parser(n).add_argument('date', nargs='?')
    x = sp.add_parser('query'); x.add_argument('date'); x.add_argument('id'); x.add_argument('spec')
    sp.add_parser('status')
    a = p.parse_args()
    if getattr(a, 'date', None): a.date = str(dt.date.fromisoformat(a.date))
    try:
        if a.cmd in ('prepare', 'publish', 'query'):
            with files.lock(C.DATA / 'run.lock'): code = globals()[a.cmd](a)
        else: code = globals()[a.cmd](a)
        sys.exit(code)
    except files.Busy: print('another run is still working; try again in a minute'); sys.exit(4)
    except Exception: log(traceback.format_exc()); sys.exit(1)
