(function () {
  'use strict';
  const INK = '#191919', SOFT = '#666666', GRID = '#e7e7e7';
  const COLORS = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'];
  const BLUES = [[0, '#eaf3fe'], [.15, '#cce3fd'], [.35, '#84b9f3'], [.6, '#338ced'], [.8, '#1b64be'], [1, '#0e3d7e']];
  const FONT = '"Noto Sans TC","Microsoft JhengHei",sans-serif';
  // Plotly reads a little HTML inside text, so names from the data are neutralised
  const safe = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const cut = (s, n) => s.length > n ? s.slice(0, n - 1) + '…' : s;
  const nf = (v, d) => v.toLocaleString('zh-TW', { maximumFractionDigits: d, minimumFractionDigits: 0 });
  const SCALE = { '千元': 1e3, '萬元': 1e4, '百萬元': 1e6, '億元': 1e8 };
  function num(v, unit) {
    if (v === null || v === undefined || Number.isNaN(v)) return '無資料';
    let u = unit || '';
    if (SCALE[u]) { v *= SCALE[u]; u = '元'; }
    const a = Math.abs(v);
    const s = a >= 1e8 ? nf(v / 1e8, 2) + ' 億' : a >= 1e4 ? nf(v / 1e4, 1) + ' 萬' : a >= 1000 || Number.isInteger(v) ? nf(v, 0) : nf(v, a >= 100 ? 1 : 2);
    return s + (u === '%' ? '%' : u && u.length < 9 ? (/[萬億]$/.test(s) ? '' : ' ') + u : '');
  }
  function ticks(lo, hi, n) {
    const raw = (hi - lo) / n || 1, p = Math.pow(10, Math.floor(Math.log10(raw)));
    const step = [1, 2, 2.5, 5, 10].map(k => k * p).find(k => k >= raw), out = [];
    for (let v = Math.ceil(lo / step - 1e-9) * step; v <= hi + step * 1e-6; v += step) out.push(Math.abs(v) < step * 1e-6 ? 0 : v);
    return out;
  }
  function valueAxis(vals, zero, unit) {
    let lo = Math.min(...vals), hi = Math.max(...vals);
    if (zero || (lo >= 0 && lo < hi * .5)) lo = Math.min(0, lo);
    const pad = (hi - lo || Math.abs(hi) || 1) * .07;
    const range = [lo === 0 ? 0 : lo - pad, hi + pad], t = ticks(range[0], range[1], 5);
    return { range, tickvals: t, ticktext: t.map(v => num(v, unit === '%' ? '%' : SCALE[unit] ? unit : '').replace(/ ?元$/, '')) };
  }
  const base = h => ({ height: h, margin: { l: 8, r: 16, t: 10, b: 8 }, paper_bgcolor: '#fff', plot_bgcolor: '#fff', font: { family: FONT, size: 13, color: SOFT },
    hoverlabel: { bgcolor: '#fff', bordercolor: '#8a8a8a', font: { family: FONT, size: 14, color: INK }, align: 'left' }, showlegend: false, dragmode: false,
    xaxis: { automargin: true, fixedrange: true, showgrid: false, zeroline: false, linecolor: GRID }, yaxis: { automargin: true, fixedrange: true, gridcolor: GRID, zeroline: false } });

  const draw = {
    line(c, w) {
      const cats = [...new Map(c.series.flatMap(s => s.k.map((k, i) => [k, s.x[i]]))).entries()].sort((a, b) => a[0] - b[0]).map(e => e[1]);
      const lay = base(c.series.length > 1 ? 380 : 320), part = new Set(c.partial || []), many = c.series.length > 1;
      Object.assign(lay.yaxis, valueAxis(c.series.flatMap(s => s.y), false, c.unit));
      const n = Math.max(2, Math.min(cats.length, Math.floor(w / 95))), step = Math.ceil(cats.length / n);
      lay.xaxis.type = 'category'; lay.xaxis.categoryorder = 'array'; lay.xaxis.categoryarray = cats.map(safe);
      lay.xaxis.tickvals = cats.filter((_, i) => (cats.length - 1 - i) % step === 0); lay.xaxis.range = [-.3, cats.length - .7 + (many ? 0 : cats.length * .02)]; lay.xaxis.tickangle = 0;
      lay.hovermode = 'x unified';
      if (many) { lay.showlegend = true; lay.legend = { orientation: 'h', y: 1.02, yanchor: 'bottom', x: 0, font: { size: 14, color: INK } }; }
      const data = c.series.map((s, i) => ({ type: 'scatter', mode: s.x.length < 26 ? 'lines+markers' : 'lines', name: safe(cut(s.name, 26)), x: s.x.map(safe), y: s.y,
        line: { color: COLORS[i], width: 2, shape: 'linear' }, marker: { size: 8, color: s.x.map(x => part.has(x) ? '#fff' : COLORS[i]), line: { color: s.x.map(x => part.has(x) ? COLORS[i] : '#fff'), width: 2 } },
        customdata: s.y.map(v => num(v, c.unit)), hovertemplate: '%{customdata}' + (many ? '<extra>' + safe(cut(s.name, 26)) + '</extra>' : '<extra></extra>') }));
      if (!many) { const s = c.series[0], j = s.y.length - 1;
        lay.annotations = [{ x: safe(s.x[j]), y: s.y[j], text: num(s.y[j], c.unit), showarrow: false, xanchor: 'right', yanchor: 'bottom', yshift: 9, xshift: 6, font: { size: 14, color: INK }, bgcolor: 'rgba(255,255,255,.85)' }]; }
      return [data, lay];
    },
    bar(c, w) {
      const lay = base(Math.max(150, c.x.length * 31 + 24)), room = w < 460 ? 11 : 18;
      const names = c.x.map((s, i) => cut(s, room)), hi = Math.max(0, ...c.y), lo = Math.min(0, ...c.y);
      lay.xaxis = { ...lay.xaxis, visible: false, range: [lo * 1.25, hi * 1.28 || 1] };
      lay.yaxis = { ...lay.yaxis, tickvals: c.x.map((_, i) => i), ticktext: names.map(safe), range: [c.x.length - .5, -.5], showgrid: false, tickfont: { size: 14, color: INK }, ticklen: 6, tickcolor: '#fff' };
      return [[{ type: 'bar', orientation: 'h', y: c.x.map((_, i) => i), x: c.y, width: .66, marker: { color: COLORS[0], cornerradius: 3 }, text: c.y.map(v => num(v, c.unit)), textposition: 'outside', cliponaxis: false,
        textfont: { color: INK, size: 13 }, customdata: c.x.map((s, i) => [safe(s), num(c.y[i], c.unit)]), hovertemplate: '%{customdata[0]}<br>%{customdata[1]}<extra></extra>' }], lay];
    },
    heat(c, w) {
      const lay = base(c.names.length * 27 + 60), n = Math.max(2, Math.floor((w - 130) / 85)), step = Math.ceil(c.x.length / n);
      lay.xaxis.type = 'category'; lay.xaxis.tickvals = c.x.filter((_, i) => (c.x.length - 1 - i) % step === 0); lay.xaxis.tickangle = 0;
      lay.yaxis = { ...lay.yaxis, type: 'category', autorange: 'reversed', showgrid: false, tickfont: { size: 14, color: INK } };
      return [[{ type: 'heatmap', x: c.x.map(safe), y: c.names.map(s => safe(cut(s, 14))), z: c.z, colorscale: BLUES, xgap: 2, ygap: 2, text: c.z.map(r => r.map(v => num(v, c.unit))), hoverongaps: false,
        hovertemplate: '%{y}，%{x}<br>%{text}<extra></extra>', colorbar: { thickness: 10, outlinewidth: 0, len: 1, tickfont: { size: 12 }, nticks: 4 } }], lay];
    },
    hist(c) {
      const lay = base(300), mid = c.n.map((_, i) => (c.edges[i] + c.edges[i + 1]) / 2), t = ticks(c.edges[0], c.edges[c.edges.length - 1], 5);
      lay.xaxis.tickvals = t; lay.xaxis.ticktext = t.map(v => num(v)); lay.xaxis.title = { text: c.unit ? safe(c.unit) : '', font: { size: 13 } };
      Object.assign(lay.yaxis, valueAxis(c.n, true)); lay.yaxis.title = { text: '筆數', font: { size: 13 } }; lay.bargap = .06;
      return [[{ type: 'bar', x: mid, y: c.n, marker: { color: COLORS[0] }, customdata: c.n.map((_, i) => num(c.edges[i]) + ' 到 ' + num(c.edges[i + 1])), hovertemplate: '%{customdata}<br>%{y:,} 筆<extra></extra>' }], lay];
    },
    scatter(c) {
      const lay = base(400), name = i => c.names ? safe(c.names[i]) + '<br>' : '';
      Object.assign(lay.xaxis, valueAxis(c.a, false)); Object.assign(lay.yaxis, valueAxis(c.b, false));
      lay.xaxis.title = { text: safe(cut(c.xy[0], 34)) }; lay.yaxis.title = { text: safe(cut(c.xy[1], 28)) };
      return [[{ type: 'scattergl', mode: 'markers', x: c.a, y: c.b, marker: { size: 8, color: COLORS[0], opacity: .6, line: { width: 1, color: '#fff' } }, text: c.a.map((_, i) => name(i) + num(c.a[i]) + '，' + num(c.b[i])), hovertemplate: '%{text}<extra></extra>' }], lay];
    },
    map(c, w) {
      const lay = base(Math.min(520, Math.max(320, w))), v = c.v && c.v.some(x => x !== null);
      lay.xaxis = { ...lay.xaxis, title: { text: '東經' }, nticks: 5, ticksuffix: '°', showgrid: true, gridcolor: GRID }; lay.yaxis = { ...lay.yaxis, title: { text: '北緯' }, nticks: 5, ticksuffix: '°', scaleanchor: 'x', scaleratio: 1.105 };
      return [[{ type: 'scattergl', mode: 'markers', x: c.lon, y: c.lat, marker: { size: c.lon.length > 1500 ? 4 : 7, opacity: .6, color: v ? c.v : COLORS[0], ...(v ? { colorscale: BLUES, showscale: true, colorbar: { thickness: 10, outlinewidth: 0 } } : {}) },
        text: v ? c.v.map(x => num(x, c.unit)) : undefined, hovertemplate: (v ? '%{text}<br>' : '') + '%{y:.4f}, %{x:.4f}<extra></extra>' }], lay];
    }
  };
  const rows = {
    line(c) { const m = new Map(); c.series.forEach((s, j) => s.k.forEach((k, i) => { if (!m.has(k)) m.set(k, [s.x[i]]); m.get(k)[j + 1] = s.y[i]; }));
      return [['期間', ...c.series.map(s => s.name)], [...m.entries()].sort((a, b) => b[0] - a[0]).map(e => Array.from({ length: c.series.length + 1 }, (_, i) => e[1][i]))]; },
    bar: c => [['項目', c.title], c.x.map((x, i) => [x, c.y[i]])],
    heat: c => [['期間', ...c.names], c.x.map((x, i) => [x, ...c.z.map(r => r[i])]).reverse()],
    hist: c => [['區間', '筆數'], c.n.map((n, i) => [num(c.edges[i]) + ' 到 ' + num(c.edges[i + 1]), n])],
    scatter: c => [['名稱', ...c.xy], c.a.slice(0, 300).map((a, i) => [c.names ? c.names[i] : i + 1, a, c.b[i]])],
    map: c => [['北緯', '東經'], c.lat.slice(0, 300).map((a, i) => [a, c.lon[i]])]
  };
  function table(c, box) {
    const [head, body] = rows[c.type](c), t = document.createElement('table'), add = (row, tag, into) => { const tr = document.createElement('tr');
      row.forEach(v => { const e = document.createElement(tag); e.textContent = typeof v === 'number' ? v.toLocaleString('zh-TW', { maximumFractionDigits: 4 }) : v ?? ''; tr.append(e); }); into.append(tr); };
    add(head, 'th', t.createTHead()); const b = t.createTBody(); body.forEach(r => add(r, 'td', b)); box.append(t);
  }
  const src = document.getElementById('data');
  if (src) {
    const all = JSON.parse(src.textContent), plots = [...document.querySelectorAll('.plot')], width = new WeakMap();
    const paint = el => { const c = all[+el.dataset.k], w = el.clientWidth; if (!w || width.get(el) === w) return; width.set(el, w);
      try { const [d, l] = draw[c.type](c, w); Plotly.react(el, d, l, { displayModeBar: false, responsive: false }); } catch (e) { el.textContent = '這張圖無法顯示，請看下方數字。'; console.error(e); } };
    const seen = new IntersectionObserver(es => es.forEach(e => { if (e.isIntersecting) paint(e.target); }), { rootMargin: '600px' });
    plots.forEach(el => { el.style.minHeight = '150px'; seen.observe(el); });
    let timer; addEventListener('resize', () => { clearTimeout(timer); timer = setTimeout(() => plots.filter(e => width.has(e)).forEach(paint), 150); });
    addEventListener('beforeprint', () => plots.forEach(paint));
    document.querySelectorAll('.tbl').forEach(b => b.parentElement.addEventListener('toggle', () => { if (!b.firstChild) table(all[+b.dataset.t], b); }));
  }
  const ft = document.getElementById('ft'), fq = document.getElementById('fq');
  if (ft) {
    const run = () => { const q = fq.value.trim().toLowerCase(); let n = 0;
      document.querySelectorAll('.home article').forEach(a => { let any = 0; a.querySelectorAll('li').forEach(l => { const ok = (!ft.value || l.dataset.theme === ft.value) && (!q || l.textContent.toLowerCase().includes(q)); l.hidden = !ok; any += ok; }); a.hidden = !any; n += any; });
      document.getElementById('fn').textContent = ft.value || q ? n ? '找到 ' + n + ' 份' : '沒有符合的資料' : ''; };
    ft.addEventListener('change', run); fq.addEventListener('input', run); document.getElementById('filter').addEventListener('submit', e => e.preventDefault());
  }
})();
