"""Build the "what I have made" PDF on the desktop.

Automatic: Works cards (index.html), retired tools (archive/retired-tools.md), git history.
Manual: items.json (one-line descriptions of local tools). New folders under projects/ that
are not in items.json are listed in the PDF so they do not go missing.
Usage: python build.py [--out DIR]
"""
import argparse, collections, datetime, html, json, os, re, shutil, subprocess, sys, tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
NAME = '我做過的東西'
REPOS = ['.', 'globe-invest', 'structural_holes', 'sector-rotation-system', 'twchips-report', 'chart-tools', 'my-slide']
CATS = {'finance': '金融與市場', 'public-data': '公用數據', 'network': '網絡分析', 'causal': '因果邏輯',
        'knowledge': '知識庫與專題', 'tech-notes': '技術筆記'}
NOWIN = getattr(subprocess, 'CREATE_NO_WINDOW', 0)


def git(repo, *a):
    r = subprocess.run(['git', '-C', str(ROOT / repo), '-c', 'core.quotepath=off', *a],
                       capture_output=True, text=True, encoding='utf-8', creationflags=NOWIN)
    return r.stdout.strip() if r.returncode == 0 else ''


def esc(s):
    s = html.unescape(s).replace('\\', '/')
    return re.sub(r'([&%$#_{}])', r'\\\1', s).replace('~', r'\textasciitilde{}').replace('^', r'\textasciicircum{}')


def text(s):
    return re.sub(r'\s+', ' ', re.sub(r'<[^>]+>', ' ', s)).strip()


def cards():
    h = (ROOT / 'app/OutsideFramework/index.html').read_text(encoding='utf-8')
    a = h.index('id="page-works"')
    w = h[a:h.index('id="page-tools"', a)]
    out, group = [], ''
    pat = r'class="wk-group-title"[^>]*>(.*?)</div>|<div data-published="([^"]*)" class="wk-card" data-cat="([\w-]+)"[^>]*>(.*?)(?=<div data-published=|class="wk-group-title"|class="wk-subhead"|\Z)'
    for m in re.finditer(pat, w, re.S):
        if m.group(1) is not None:
            group = text(m.group(1)); continue
        n = re.search(r'class="wk-name">(.*?)</div>', m.group(4), re.S)
        if not n: continue
        zh = re.search(r'wk-zh">(.*?)</span>', n.group(1)); en = re.search(r'wk-en">(.*?)</span>', n.group(1))
        out.append(dict(date=m.group(2), cat=m.group(3), group=group,
                        name=text(zh.group(1)) if zh else text(n.group(1)), en=text(en.group(1)) if en else ''))
    if len(out) != w.count('class="wk-card"'):
        raise SystemExit(f'card parse mismatch: {len(out)} vs {w.count(chr(99)+"lass=" + chr(34) + "wk-card" + chr(34))}')
    return out


def table(rows):
    return '\\begin{items}\n' + '\n'.join(f'{esc(a)} & {esc(b)} & \\muted{{{esc(c)}}} \\\\' for a, b, c in rows) + '\n\\end{items}\n'


def build():
    today = datetime.date.today()
    cs = cards(); reports = [c for c in cs if c['cat'] == 'earnings']; works = [c for c in cs if c['cat'] != 'earnings']
    months, total = collections.Counter(), 0
    for r in REPOS:
        if not (ROOT / r / '.git').exists(): continue
        d = git(r, 'log', '--no-merges', '--format=%ad', '--date=format:%Y-%m').split()
        months.update(d); total += len(d)
    cfg = json.loads((HERE / 'items.json').read_text(encoding='utf-8'))
    n_local = sum(len(g['items']) for g in cfg['groups'])
    t = [(HERE / 'preamble.tex').read_text(encoding='utf-8'), '\\begin{document}\n',
         f'{{\\fontsize{{26}}{{32}}\\selectfont\\key{{{NAME}}}}}\\par\\muted{{更新日期 {today:%Y/%m/%d}}}\\par\\vspace{{14pt}}\n',
         f'\\stat{{{len(works)}}}{{網站上的作品}}\\hfill\\stat{{{len(reports)}}}{{財報分析與相關}}\\hfill'
         f'\\stat{{{n_local}}}{{其他專案}}\\hfill\\stat{{{total:,}}}{{程式提交次數}}\\par\\vspace{{8pt}}\n']
    cut = (today - datetime.timedelta(days=90)).isoformat()
    new = sorted([c for c in cs if c['date'] >= cut], key=lambda c: c['date'], reverse=True)
    t.append('\\section{最近 90 天上架}\n')
    if new:
        t.append(table([(c['name'], CATS.get(c['cat'], '財報分析') + ('' if c['cat'] != 'earnings' else '：' + c['group'].split(' · ')[0].split(' &middot; ')[0]), c['date']) for c in new[:15]]))
        if len(new) > 15: t.append(f'\\muted{{另有 {len(new) - 15} 項，見後面的完整清單。}}\n')
    else: t.append('這段期間沒有新上架的作品。\n')
    t.append('\\section{網站上的作品}\n')
    for k in dict.fromkeys(c['cat'] for c in works):
        t.append(f'\\subsection{{{esc(CATS.get(k, k))}}}\n' + table([(c['name'], c['en'], c['date']) for c in works if c['cat'] == k]))
    t.append('\\section{其他專案}\n')
    for g in cfg['groups']:
        rows = [(i['name'], i['desc'], (git('.', 'log', '-1', '--format=%ad', '--date=short', '--', i['path']) or
                 (git(i['path'], 'log', '-1', '--format=%ad', '--date=short') if (ROOT / i['path'] / '.git').exists() else '')) if i['path'] else '') for i in g['items']]
        t.append(f'\\subsection{{{esc(g["title"])}}}\n' + table(rows))
    t.append('\\muted{右欄是最後一次提交日期；空白表示該專案沒有納入版本紀錄。}\n')
    known = set(cfg['ignore']) | {i['path'] for g in cfg['groups'] for i in g['items']}
    unk = [p.name for p in sorted((ROOT / 'projects').iterdir()) if f'projects/{p.name}' not in known and not p.name.startswith('.')]
    if unk: t.append('\\subsection{新專案（尚未寫說明）}\n' + '、'.join(esc(u) for u in unk) + '\n')
    f = ROOT / 'archive/retired-tools.md'
    ret = re.findall(r'^\| (?!工具|---)([^|]+) \| ([^|]+) \| ([^|]+) \|$', f.read_text(encoding='utf-8'), re.M) if f.exists() else []
    if ret:
        t.append('\\section{已下架、檔案保留}\n' + '、'.join(esc(r[0]) for r in ret) + '\n')
    t.append(f'\\section{{財報分析與相關（{len(reports)}）}}\n\\begin{{multicols}}{{2}}\\raggedright\\small\n')
    by = collections.OrderedDict()
    for c in reports: by.setdefault(c['group'] or '矽晶圓 · Silicon Wafer', []).append(c['name'])
    for g, ns in by.items(): t.append(f'\\key{{{esc(g)}}}\\\\*{esc("、".join(n + (f" ×{k}" if k > 1 else "") for n, k in collections.Counter(ns).items()))}\\par\n')
    t.append('\\end{multicols}\n\\section{每月提交次數}\n\\begin{months}\n' + '\n'.join(f'{m} & {months[m]} \\\\' for m in sorted(months)) + '\n\\end{months}\n\\end{document}\n')
    return ''.join(t)


def main():
    ap = argparse.ArgumentParser(); ap.add_argument('--out', default=str(ROOT.parent)); a = ap.parse_args()
    tex = build(); exe = shutil.which('xelatex') or os.path.expandvars(r'%LOCALAPPDATA%\Programs\MiKTeX\miktex\bin\x64\xelatex.exe')
    with tempfile.TemporaryDirectory() as d:
        (Path(d) / 'main.tex').write_text(tex, encoding='utf-8')
        for _ in range(2):
            r = subprocess.run([exe, '-interaction=nonstopmode', '-halt-on-error', 'main.tex'], cwd=d, capture_output=True, timeout=180, creationflags=NOWIN)
            if r.returncode: raise SystemExit(r.stdout.decode('utf-8', 'replace')[-1500:])
        out = Path(a.out)
        shutil.copyfile(Path(d) / 'main.pdf', out / f'{NAME}.pdf'); (out / f'{NAME}.tex').write_text(tex, encoding='utf-8')
    print('OK', out / f'{NAME}.pdf')


if __name__ == '__main__':
    log = HERE / 'last-run.log'
    try:
        main(); msg = 'OK'
    except BaseException as e:
        msg = f'FAILED {e!r}'; raise
    finally:
        log.write_text(f'{datetime.datetime.now():%Y-%m-%d %H:%M} {msg}\n', encoding='utf-8')
