'use strict';
// 市場天氣：四項總體壓力指標的每日值與「近一年壓力百分位」。算法照搬 globe-invest/server.js 的
// Market Weather（2026-12-23 移入），差別只在這裡對「每一天」都算一次，才能回查事件當天的天氣。
// 資料源是 Yahoo 未公開的 chart 端點：可能隨時改格式或擋機房 IP，所以結果存進 SQLite，
// 抓不到時沿用上次的；單一指標失敗不影響其他三項。

const SERIES = [
  { id: 'VIX', name: 'VIX', label: '波動率指數 VIX', symbols: ['^VIX'], combine: a => a, invert: false,
    desc: '選擇權隱含波動率。數值越高，市場預期未來波動越劇烈。' },
  { id: 'T10Y3M', name: '10年−3個月利差', label: '10年−3個月公債利差', symbols: ['^TNX', '^IRX'], combine: (a, b) => a - b, invert: true,
    desc: '10 年期減 3 個月期美國公債殖利率。越低壓力越高，轉負為倒掛。' },
  { id: 'HY_PROXY', name: 'HYG/IEF', label: '高收益債風險胃納（HYG/IEF 比值）', symbols: ['HYG', 'IEF'], combine: (a, b) => a / b, invert: true,
    desc: '高收益債 ETF 相對公債 ETF 的價格比值，間接代表信用風險胃納，不是官方利差。越低壓力越高。' },
  { id: 'IG_PROXY', name: 'LQD/IEF', label: '投資級債風險胃納（LQD/IEF 比值）', symbols: ['LQD', 'IEF'], combine: (a, b) => a / b, invert: true,
    desc: '投資級公司債 ETF 相對公債 ETF 的價格比值，間接指標，不是官方利差。越低壓力越高。' },
];
const WINDOW = 260;              // 近一年的交易日數
const TTL = 60 * 60 * 1000;      // 最多每小時抓一次
const RETRY = 5 * 60 * 1000;     // 失敗後至少隔 5 分鐘再試

async function closes(symbol) {
  const url = 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(symbol) + '?interval=1d&range=2y&includePrePost=false';
  const r = await fetch(url, { headers: { 'User-Agent': 'Mozilla/5.0' }, signal: AbortSignal.timeout(10000) });
  if (!r.ok) throw new Error(symbol + ' HTTP ' + r.status);
  const res = ((await r.json()).chart || {}).result;
  if (!res || !res[0]) throw new Error(symbol + ' 沒有資料');
  const ts = res[0].timestamp || [], cl = (res[0].indicators.quote[0] || {}).close || [];
  const out = new Map();
  ts.forEach((t, i) => { if (cl[i] != null) out.set(new Date(t * 1000).toISOString().slice(0, 10), cl[i]); });
  if (out.size < 2) throw new Error(symbol + ' 資料不足');
  return out;
}

// [{date, value, pct}]；pct＝當日往前 260 個交易日內 ≤ 當日值的比例，invert 的反過來，數字越大壓力越高
function withPercentile(points, invert) {
  return points.map((p, i) => {
    if (i + 1 < WINDOW) return { ...p, pct: null };
    let n = 0;
    for (let k = i - WINDOW + 1; k <= i; k++) if (points[k].value <= p.value) n++;
    const pct = Math.round(n / WINDOW * 100);
    return { ...p, pct: invert ? 100 - pct : pct };
  });
}

function create(getDb) {
  let ready = false, inflight = null, lastTry = 0, lastErrors = [];
  function db() {
    const d = getDb();
    if (!ready) { d.exec('CREATE TABLE IF NOT EXISTS weather (date TEXT NOT NULL, id TEXT NOT NULL, value REAL NOT NULL, pct INTEGER, updated_at TEXT NOT NULL, PRIMARY KEY (date, id))'); ready = true; }
    return d;
  }
  async function refresh() {
    lastTry = Date.now();
    const cache = new Map();
    const get = s => { if (!cache.has(s)) cache.set(s, closes(s)); return cache.get(s); };
    const res = await Promise.allSettled(SERIES.map(async s => {
      const [a, b] = await Promise.all(s.symbols.map(get));
      const pts = [];
      for (const [date, v] of a) { if (b && !b.has(date)) continue; pts.push({ date, value: s.combine(v, b && b.get(date)) }); }
      pts.sort((x, y) => x.date < y.date ? -1 : 1);
      return withPercentile(pts, s.invert);
    }));
    lastErrors = [];
    const d = db(), t = new Date().toISOString();
    // 視窗不滿一年的舊日期算不出 pct，不可蓋掉以前算好的
    const st = d.prepare('INSERT INTO weather (date, id, value, pct, updated_at) VALUES (?, ?, ?, ?, ?) ON CONFLICT(date, id) DO UPDATE SET value = excluded.value, pct = COALESCE(excluded.pct, weather.pct), updated_at = excluded.updated_at');
    d.exec('BEGIN');
    try {
      res.forEach((r, i) => {
        if (r.status === 'rejected') { lastErrors.push(SERIES[i].name); console.warn('[weather]', SERIES[i].id, r.reason.message); return; }
        for (const p of r.value) st.run(p.date, SERIES[i].id, p.value, p.pct, t);
      });
      d.exec('COMMIT');
    } catch (e) { d.exec('ROLLBACK'); throw e; }
  }
  async function get() {
    const last = db().prepare('SELECT MIN(m) AS m FROM (SELECT MAX(updated_at) AS m FROM weather GROUP BY id)').get().m;
    const missing = db().prepare('SELECT COUNT(DISTINCT id) AS n FROM weather').get().n < SERIES.length;
    if ((missing || Date.now() - Date.parse(last) > TTL) && Date.now() - lastTry > RETRY || inflight) {
      inflight = inflight || refresh().catch(e => console.error('[weather]', e.message)).finally(() => { inflight = null; });
      await inflight;
    }
    const rows = db().prepare('SELECT date, id, value, pct, updated_at FROM weather ORDER BY date').all();
    const series = SERIES.map(s => ({ id: s.id, name: s.name, label: s.label, desc: s.desc, points: [], updated_at: null }));
    const by = Object.fromEntries(series.map(s => [s.id, s]));
    for (const r of rows) { const s = by[r.id]; if (!s) continue; s.points.push([r.date, +r.value.toFixed(4), r.pct]); if (!s.updated_at || r.updated_at > s.updated_at) s.updated_at = r.updated_at; }
    return { series, failed: lastErrors };
  }
  return { get };
}

module.exports = { create, SERIES, withPercentile };
