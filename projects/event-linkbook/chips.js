'use strict';
// 台指籌碼：三大法人台指期未平倉、微台／小台多空指標、P/C Ratio、隱含波動度。
//   增減口數＝未平倉淨額 − 前一交易日（不是當日交易淨額）
//   微台／小台多空指標＝ −（三大法人未平倉淨額）÷ 全市場未平倉（一般時段、各到期月份含週契約、排除價差單）
//   P/C Ratio＝賣權未平倉 ÷ 買權未平倉（TXO 全部契約）
//   隱含波動度＝期交所臺指選擇權波動率指數；官方檔只留近四個月，沒有官方值時用月契約結算價照 VIX 公式估算（iv_est=1）
// 資料走 FinMind 公開 API（內容即期交所盤後資料）。期交所網站的下載頁對程式會跳機器人驗證，不要改回去直接抓；
// 只有波動率月檔仍向期交所要，一次更新最多一個請求，拿不到就用估算值。
// 每列欄位：[日期, 外資, 投信, 自營商, 微台%, 小台%, PC%, 波動率, 是否估算]
const fs = require('fs');
const path = require('path');
const COLS = ['foreign_oi', 'trust_oi', 'dealer_oi', 'tmf', 'mtx', 'pcr', 'iv'];

const iso = d => d.toISOString().slice(0, 10);
const addDays = (s, n) => iso(new Date(Date.parse(s) + n * 864e5));
const r2 = v => Math.round(v * 100) / 100;

async function finmind(dataset, data_id, start_date, end_date) {
  const r = await fetch('https://api.finmindtrade.com/api/v4/data?' + new URLSearchParams({ dataset, data_id, start_date, end_date }), { signal: AbortSignal.timeout(60000) });
  if (!r.ok) throw new Error(dataset + ' ' + data_id + ' HTTP ' + r.status);
  const j = await r.json();
  if (!Array.isArray(j.data)) throw new Error(dataset + ' 格式不符');
  return j.data;
}
async function institutions(id, a, b) { // { 日期: { f 外資, t 投信, d 自營商 } }
  const out = {};
  for (const x of await finmind('TaiwanFuturesInstitutionalInvestors', id, a, b)) {
    const n = x.institutional_investors;
    (out[x.date] = out[x.date] || {})[n.startsWith('外資') ? 'f' : n === '投信' ? 't' : 'd'] = x.long_open_interest_balance_volume - x.short_open_interest_balance_volume;
  }
  return out;
}
async function openInterest(id, a, b) { // { oi: { 日期: 口數 }, last: { 契約月份: 最後出現日 } }
  const oi = {}, last = {};
  for (const x of await finmind('TaiwanFuturesDaily', id, a, b)) {
    if (x.trading_session !== 'position' || x.contract_date.includes('/')) continue;
    oi[x.date] = (oi[x.date] || 0) + x.open_interest;
    if (!(last[x.contract_date] > x.date)) last[x.contract_date] = x.date;
  }
  return { oi, last };
}

// ── 波動率估算：近月＋次月內插到 30 天。2026-09～12 對 77 個官方值驗證，誤差中位數 0.04 個百分點 ──
// 依契約代碼推到期日：202612＝第三個星期三，202612W4＝第 4 個星期三，202612F4＝第 4 個星期五（連假順延不在此處理）
function nominalExpiry(code) {
  const m = /^(\d{4})(\d\d)(?:([WF])(\d))?$/.exec(code); if (!m) return null;
  const first = new Date(Date.UTC(+m[1], +m[2] - 1, 1)).getUTCDay();
  return m[1] + '-' + m[2] + '-' + String(1 + ((m[3] === 'F' ? 5 : 3) - first + 7) % 7 + 7 * ((m[4] || 3) - 1)).padStart(2, '0');
}
function variance(strikes, T) {
  const K = [...strikes.keys()].sort((a, b) => a - b);
  let best = null;
  for (const k of K) {
    const { c, p } = strikes.get(k); if (!(c > 0) || !(p > 0)) continue;
    const gap = Math.abs(c - p); if (!best || gap < best.gap) best = { gap, F: k + c - p };
  }
  if (!best) return null;
  const F = best.F, K0 = K.filter(k => k <= F).pop(); if (K0 == null) return null;
  const pts = [];
  const walk = (ks, side) => { let dead = 0; for (const k of ks) { const v = strikes.get(k)[side]; if (!(v > 0.1)) { if (++dead >= 2) break; continue; } dead = 0; pts.push([k, v]); } };
  walk(K.filter(k => k < K0).reverse(), 'p'); walk(K.filter(k => k > K0), 'c');
  const z = strikes.get(K0); if (z.c > 0 && z.p > 0) pts.push([K0, (z.c + z.p) / 2]);
  pts.sort((a, b) => a[0] - b[0]); if (pts.length < 5) return null;
  let s = 0;
  pts.forEach(([k, v], i) => { const dk = i === 0 ? pts[1][0] - k : i === pts.length - 1 ? k - pts[i - 1][0] : (pts[i + 1][0] - pts[i - 1][0]) / 2; s += dk / k / k * v; });
  return 2 / T * s - (F / K0 - 1) ** 2 / T;
}
// expiry：契約月份 → 實際到期日（遇連假會順延，由期貨行情最後出現日得知）；沒有就用第三個星期三
async function options(from, to, expiry = {}) { // { 日期: { pcr, iv } }
  const days = new Map(), out = {};
  for (const x of await finmind('TaiwanOptionDaily', 'TXO', from, to)) {
    if (x.trading_session !== 'position') continue;
    if (!days.has(x.date)) days.set(x.date, []);
    days.get(x.date).push(x);
  }
  for (const [date, list] of days) out[date] = optionDay(date, list, expiry);
  return out;
}
function optionDay(date, list, expiry) {
  let put = 0, call = 0; const M = new Map();
  for (const x of list) {
    // 官方 P/C 不計當天到期（已結算）的契約；遇連假順延時，名目到期日已過而仍在表上的就是當天到期
    if (!(nominalExpiry(x.contract_date) <= date)) if (x.call_put === 'put') put += x.open_interest; else call += x.open_interest;
    if (!/^\d{6}$/.test(x.contract_date)) continue;
    if (!M.has(x.contract_date)) M.set(x.contract_date, new Map());
    const s = M.get(x.contract_date); if (!s.has(x.strike_price)) s.set(x.strike_price, {});
    s.get(x.strike_price)[x.call_put === 'put' ? 'p' : 'c'] = x.settlement_price;
  }
  const [a, b] = [...M].map(([ym, s]) => ({ s, n: (Date.parse(expiry[ym] || nominalExpiry(ym)) - Date.parse(date)) / 864e5 })).filter(e => e.n >= 1).sort((x, y) => x.n - y.n);
  let iv = null;
  if (a && b) {
    const va = variance(a.s, a.n / 365), vb = variance(b.s, b.n / 365), x = va && vb ? (a.n * va * (b.n - 30) + b.n * vb * (30 - a.n)) / (b.n - a.n) / 30 : 0;
    if (x > 0) iv = r2(Math.sqrt(x) * 100);
  }
  return { pcr: put > 0 && call > 0 ? r2(put / call * 100) : null, iv };
}

function parseVolatility(text) {
  const out = {};
  for (const l of text.split(/\r?\n/)) { const p = l.trim().split(/\s+/); if (/^\d{8}$/.test(p[0]) && Number(p[2]) > 0) out[p[0].replace(/(\d{4})(\d\d)(\d\d)/, '$1-$2-$3')] = Number(p[2]); }
  return out;
}
async function volatility(ym) { // 官方月檔；太舊的月份會被轉址，視為沒有
  const r = await fetch('https://www.taifex.com.tw/file/taifex/Dailydownload/vix/log2data/' + ym + 'new.txt', { redirect: 'manual', signal: AbortSignal.timeout(20000) });
  if (r.status !== 200) throw new Error('波動率檔 HTTP ' + r.status);
  return parseVolatility(new TextDecoder('big5').decode(await r.arrayBuffer()));
}

// 法人與期貨未平倉（P/C 與波動率留空，另外逐日補）
async function futures(a, b) {
  const [tx, mx, tm, mo, to] = await Promise.all([institutions('TX', a, b), institutions('MTX', a, b), institutions('TMF', a, b), openInterest('MTX', a, b), openInterest('TMF', a, b)]);
  const full = o => o && o.f != null && o.t != null && o.d != null;
  const retail = (i, oi) => full(i) && oi > 0 ? r2(-(i.f + i.t + i.d) / oi * 100) : null;
  const expiry = {}; for (const [m, d] of Object.entries(mo.last)) if (d < addDays(b, -5)) expiry[m] = d;
  const rows = Object.keys(tx).filter(d => full(tx[d])).sort().map(d => [d, tx[d].f, tx[d].t, tx[d].d, retail(tm[d], to.oi[d]), retail(mx[d], mo.oi[d]), null, null, 0]);
  return { rows, expiry };
}

function create(getDb) {
  let ready = false, busy = false, lastTry = 0;
  function db() {
    const d = getDb();
    if (!ready) {
      d.exec('CREATE TABLE IF NOT EXISTS chips (date TEXT PRIMARY KEY, foreign_oi INTEGER, trust_oi INTEGER, dealer_oi INTEGER, tmf REAL, mtx REAL, pcr REAL, iv REAL, iv_est INTEGER NOT NULL DEFAULT 0, updated_at TEXT NOT NULL)');
      ready = true;
      const have = new Set(d.prepare('SELECT date FROM chips WHERE ' + COLS.map(c => c + ' IS NOT NULL').join(' AND ')).all().map(r => r.date));
      const seed = JSON.parse(fs.readFileSync(path.join(__dirname, 'chips-seed.json'), 'utf8')).filter(r => !have.has(r[0]));
      if (seed.length) save(d, seed);
    }
    return d;
  }
  // 抓不到的欄位（null）不蓋掉已存的值
  function save(d, rows) {
    const keepIv = 'excluded.iv IS NULL OR (excluded.iv_est = 1 AND chips.iv IS NOT NULL AND chips.iv_est = 0)'; // 估算值不蓋官方值
    const st = d.prepare('INSERT INTO chips (date, ' + COLS.join(', ') + ', iv_est, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?) ON CONFLICT(date) DO UPDATE SET '
      + COLS.filter(c => c !== 'iv').map(c => c + ' = COALESCE(excluded.' + c + ', chips.' + c + ')').join(', ')
      + ', iv = CASE WHEN ' + keepIv + ' THEN chips.iv ELSE excluded.iv END, iv_est = CASE WHEN ' + keepIv + ' THEN chips.iv_est ELSE excluded.iv_est END, updated_at = excluded.updated_at');
    const t = new Date().toISOString();
    d.exec('BEGIN');
    try { for (const r of rows) st.run(...r, t); d.exec('COMMIT'); } catch (e) { d.exec('ROLLBACK'); throw e; }
  }
  // 台灣時間下午三點後才有當日資料；回傳「現在應該要有的最新一天」（週末往前推，國定假日不判斷）
  function target() {
    const tw = new Date(Date.now() + 8 * 3600e3);
    let day = iso(tw);
    if (tw.getUTCHours() < 15) day = addDays(day, -1);
    while ([0, 6].includes(new Date(day).getUTCDay())) day = addDays(day, -1);
    return { day, hot: day === iso(tw) && tw.getUTCHours() < 21 };
  }
  async function tick() {
    const { day, hot } = target();
    const done = db().prepare('SELECT MAX(date) AS d FROM chips WHERE ' + COLS.map(c => c + ' IS NOT NULL').join(' AND ')).get().d || addDays(day, -30);
    // 公布時段每 20 分鐘試一次；其餘時間（假日、補漏）每 3 小時一次就好
    if (busy || done >= day || Date.now() - lastTry < (hot ? 19 * 60e3 : 3 * 3600e3)) return;
    busy = true; lastTry = Date.now();
    try {
      const from = addDays(done, -7); // 往回多抓一週，順便接收更正、把估算換成官方值
      const { rows, expiry } = await futures(from, day);
      const have = new Set(db().prepare('SELECT date FROM chips WHERE pcr IS NOT NULL AND iv IS NOT NULL').all().map(r => r.date));
      for (const r of rows) if (!have.has(r[0])) { const o = (await options(r[0], r[0], expiry))[r[0]] || {}; r[6] = o.pcr ?? null; r[7] = o.iv ?? null; r[8] = o.iv == null ? 0 : 1; }
      try { const v = await volatility(day.slice(0, 7).replace('-', '')); for (const r of rows) if (v[r[0]]) { r[7] = v[r[0]]; r[8] = 0; } } catch (e) { console.warn('[chips]', e.message); }
      if (rows.length) save(db(), rows);
      console.log('[chips] ' + rows.length + ' 天，最新 ' + (rows.length ? rows.at(-1)[0] : '—'));
    } catch (e) { console.error('[chips]', e.message); }
    finally { busy = false; }
  }
  function start() { db(); tick(); setInterval(tick, 10 * 60e3).unref(); }
  function get() {
    const rows = db().prepare('SELECT date, ' + COLS.join(', ') + ', iv_est, updated_at FROM chips ORDER BY date').all();
    return { rows: rows.map(r => [r.date, ...COLS.map(c => r[c]), r.iv_est]), updated_at: rows.length ? rows.reduce((a, r) => r.updated_at > a ? r.updated_at : a, '') : null };
  }
  return { start, get, tick };
}

module.exports = { create, futures, options, volatility, parseVolatility };
