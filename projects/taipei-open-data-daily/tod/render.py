"""Write the static pages. Dataset text is untrusted: everything is escaped here or set as text in app.js."""
import html, json
from pathlib import Path
import plotly
from . import config as C, files, words

E = html.escape
AREA = dict(tpe='臺北市', ntpc='新北市', both='雙北', central='中央機關，取雙北')
WEEK = '一二三四五六日'


def _page(title, body, depth, data=None):
    up = '../' * depth
    js = '' if data is None else (f'<script type="application/json" id="data">{json.dumps(data, ensure_ascii=False, default=float).replace("<", chr(92) + "u003c")}</script>'
                                  f'<script src="{up}assets/plotly.min.js"></script><script src="{up}assets/app.js"></script>')
    return (f'<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
            f'<title>{E(title)}</title><link rel="stylesheet" href="{up}assets/style.css"></head><body>{body}{js}</body></html>')


def _write(path, text):
    files.write(path, text)


def assets():
    for f in (C.ROOT / 'assets' / 'style.css', C.ROOT / 'assets' / 'app.js', Path(plotly.__file__).parent / 'package_data' / 'plotly.min.js'): files.copy(f, C.SITE / 'assets' / f.name)


def _day_label(s):
    import datetime as dt
    d = dt.date.fromisoformat(s); return f'{d.year} 年 {d.month} 月 {d.day} 日（{WEEK[d.weekday()]}）'


def day(d):
    assets()
    parts, charts = [], []
    toc = ''.join(f'<li><a href="#d{E(e["item"]["id"])}"><span>{E(C.THEMES[e["item"]["theme"]][0])}</span>{E(e["text"]["headline"])}</a></li>' for e in d['entries'])
    for e in d['entries']:
        i, t = e['item'], e['text']
        figs = ''
        for c in e['charts']:
            sub = '，'.join(x for x in (f"單位：{c['unit']}" if c.get('unit') and c['unit'] != '筆' else '', c.get('when') or '', c.get('how') or '', '空心點為尚未結束的期間' if c['type'] == 'line' and set(c.get('partial') or []) & {x for s in c['series'] for x in s['x']} else '', f"另有 {c['rest']} 項未列出" if c.get('rest') else '', f"{c['zeros']} 項為 0，不列出" if c.get('zeros') else '') if x)
            wide = ' wide' if c['type'] in ('line', 'heat') else ''
            figs += (f'<figure class="chart{wide}"><figcaption><h3>{E(c["title"])}</h3><p>{E(sub)}</p></figcaption><div class="plot" data-k="{len(charts)}"></div>'
                     f'<details><summary>看數字</summary><div class="tbl" data-t="{len(charts)}"></div></details></figure>')
            charts.append({k: v for k, v in c.items() if k not in ('spec', 'facts')})
        again = ''
        if e.get('before'):
            k = e['before'].get('key') or {}
            again = f'<p class="again">這份資料在 {E(e["before"]["date"])} 分析過' + (f'，當時「{E(str(k["title"]))}」最新為 {E(str(k["latest"]))}：{E(words.num(k["value"]))}' if k.get('value') is not None and k.get('latest') else '') + '。</p>'
        caveat = f'<p class="caveat"><b>解讀限制</b>{E(t["caveat"])}</p>' if t.get('caveat') else ''
        parts.append(f'''<section id="d{E(i["id"])}"><header><p class="theme">{E(C.THEMES[i["theme"]][0])}<span>{E(AREA[i["area"]])}</span></p>
<h2>{E(t["headline"])}</h2><p class="src"><a href="{C.DATASET_PAGE.format(id=E(i["id"]))}" target="_blank" rel="noopener">{E(i["title"])}</a>，{E(i["org"])}。資料最新到 {E(str(e["newest"] or "來源未標示時間"))}，共 {e["rows"]:,} 列，{E(i["freq"].removesuffix("更新"))}更新。</p></header>
{again}<ul class="findings">{"".join(f"<li>{E(x)}</li>" for x in t["findings"])}</ul>{caveat}
<div class="charts">{figs}</div>{('<details class="how"><summary>資料處理說明</summary><ul>' + "".join(f"<li>{E(n)}</li>" for n in e["notes"]) + "</ul></details>") if e["notes"] else ""}</section>''')
    auto = any(e['text'].get('auto') for e in d['entries'])
    body = f'''<nav class="top"><a href="../index.html">雙北開放資料日報</a></nav><main><header class="mast"><h1>{_day_label(d["date"])}</h1>
{f'<p class="lead">{E(d["overview"])}</p>' if d.get("overview") else ""}<ol class="toc">{toc}</ol></header>{"".join(parts)}
<footer>資料來源：政府資料開放平臺（data.gov.tw），依各資料集授權條款使用。產製時間 {E(d["made"])}。{"目前是程式自動產生的摘要，尚未加上 Claude 的解讀。" if auto else "圖表與數字由程式計算，文字解讀由 Claude 撰寫，文中的阿拉伯數字已和計算結果核對。"}{f" 今天只有 {len(d['entries'])} 份資料合格。" if len(d["entries"]) < C.PICKS else ""}</footer></main>'''
    _write(C.SITE / 'days' / f'{d["date"]}.html', _page(f'{d["date"]} 雙北開放資料日報', body, 1, charts))


def index(days):
    assets()
    rows = ''
    for d in days:
        li = ''.join(f'<li data-theme="{E(i["theme"])}"><a href="days/{d["date"]}.html#d{E(i["id"])}"><span>{E(C.THEMES[i["theme"]][0])}</span><b>{E(i["headline"])}</b><small>{E(i["title"])}</small></a></li>' for i in d['items'])
        rows += f'<article><h2><a href="days/{d["date"]}.html">{_day_label(d["date"])}</a></h2>{f"<p>{E(d['overview'])}</p>" if d["overview"] else ""}<ul>{li}</ul></article>'
    pills = ''.join(f'<option value="{k}">{E(v[0])}</option>' for k, v in C.THEMES.items())
    body = f'''<main class="home"><header class="mast"><h1>雙北開放資料日報</h1><p class="lead">每天從政府資料開放平臺抽五份不同主題的臺北、新北資料，算出重點並畫成圖。</p>
<form id="filter"><label>主題 <select id="ft"><option value="">全部</option>{pills}</select></label><label>搜尋 <input id="fq" type="search" placeholder="例如：房價、停車"></label><output id="fn"></output></form></header>{rows}</main>'''
    _write(C.SITE / 'index.html', _page('雙北開放資料日報', body, 0).replace('</body>', '<script src="assets/app.js"></script></body>'))
