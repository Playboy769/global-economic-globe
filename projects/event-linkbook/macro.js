'use strict';
// 總經日曆（美國三星數據，固定清單）：公布日期、公布當下的數值與前值，並自動建成「三星總經」區塊裡的事件。
//   數值：FRED 的歷史版本（vintage）還原「公布那天看到的數字」，前值是同一天的版本（含當天修正），不是事後修正值。
//   日期：FRED 公布日曆；未來一年先用 macro-seed.json 裡的官方日程（OMB、ISM、Fed），FRED 有新日期時以 FRED 為準。
//   ISM 只放公布日期與官網連結：其條款禁止重製、封存或做成時間序列，不要自動抓數字（也不要改用第三方的副本）；使用者自己填在事件的「實際」。
//   FOMC 讀 Fed 行事曆＋FRED 目標利率區間（隔天才有）。
// 需要環境變數 FRED_API_KEY（Railway 上引用 macro-tracker 的）；沒有時只用種子資料、不更新。
// 日期一律是美東公布日，台灣時間由前端換算顯示。
const fs = require('fs');
const path = require('path');

const pct = (id, name, f) => ({ id, name, f, u: '%', dp: 1 });
const RELS = [
  { id: 'jobs', name: '非農就業', rid: 50, lag: 1, time: '08:30', ind: [
    { id: 'PAYEMS', name: '非農就業人數', f: 'diff', u: ' 萬人', dp: 1, k: 0.1, clip: true }, pct('UNRATE', '失業率', 'level'), pct('CES0500000003', '平均時薪月增', 'mom')] },
  { id: 'cpi', name: 'CPI', rid: 10, lag: 1, time: '08:30', ind: [
    pct('CPIAUCNS', 'CPI 年增', 'yoy'), pct('CPILFENS', '核心 CPI 年增', 'yoy'), pct('CPIAUCSL', 'CPI 月增', 'mom'), pct('CPILFESL', '核心 CPI 月增', 'mom')] },
  { id: 'ppi', name: 'PPI', rid: 46, lag: 1, time: '08:30', ind: [pct('PPIFID', 'PPI 年增', 'yoy'), pct('PPIFIS', 'PPI 月增', 'mom')] },
  { id: 'pce', name: 'PCE 物價', rid: 54, lag: 1, time: '08:30', ind: [
    pct('PCEPILFE', '核心 PCE 年增', 'yoy'), pct('PCEPI', 'PCE 年增', 'yoy'), pct('PCEPILFE', '核心 PCE 月增', 'mom')] },
  { id: 'gdp', name: 'GDP', rid: 53, q: true, time: '08:30', ind: [{ ...pct('A191RL1Q225SBEA', 'GDP 季增年率', 'level'), clip: true }] },
  { id: 'retail', name: '零售銷售', rid: 9, lag: 1, time: '08:30', ind: [{ ...pct('RSAFS', '零售銷售月增', 'mom'), clip: true }, pct('RSFSXMV', '不含汽車月增', 'mom')] },
  { id: 'jolts', name: 'JOLTS 職缺', rid: 192, lag: 2, time: '10:00', ind: [{ id: 'JTSJOL', name: 'JOLTS 職缺', f: 'level', u: ' 萬', dp: 1, k: 0.1 }] },
  { id: 'adp', name: 'ADP 就業', rid: 194, lag: 1, time: '08:15', ind: [{ id: 'ADPMNUSNERSA', name: 'ADP 就業人數', f: 'diff', u: ' 萬人', dp: 1, k: 0.0001, clip: true }] },
  { id: 'ismm', name: 'ISM 製造業 PMI', lag: 1, time: '10:00', manual: true, ind: [] },
  { id: 'isms', name: 'ISM 服務業 PMI', lag: 1, time: '10:00', manual: true, ind: [] },
  { id: 'fomc', name: 'FOMC 利率決議', time: '14:00', ind: [{ id: 'DFEDTARU', name: '聯邦基金利率上緣', f: 'level', u: '%', dp: 2 }] },
];
const REL = Object.fromEntries(RELS.map(r => [r.id, r]));
const BLOCK = '三星總經';
const AUTO_FROM = '2026-12-24'; // 啟用日；之前的公布只進日曆頁，不建事件
const AHEAD = 45;               // 提前幾天建成事件（全年一次建會把時間軸拉到一年長）
const CLOSE_AFTER = 3;          // 公布幾天後自動結案

const iso = d => d.toISOString().slice(0, 10);
const addDays = (s, n) => iso(new Date(Date.parse(s) + n * 864e5));
const addMonths = (ym, n) => { const [y, m] = ym.split('-').map(Number); return iso(new Date(Date.UTC(y, m - 1 + n, 1))).slice(0, 7); };
const etNow = () => new Intl.DateTimeFormat('sv', { timeZone: 'America/New_York', dateStyle: 'short', timeStyle: 'short' }).format(new Date()); // 'YYYY-MM-DD HH:MM'
const round = (v, dp) => { const r = Number(v.toFixed(dp)); return r === 0 ? 0 : r; };

async function fred(p, params) {
  const r = await fetch('https://api.stlouisfed.org/fred/' + p + '?' + new URLSearchParams({ ...params, api_key: process.env.FRED_API_KEY, file_type: 'json' }), { signal: AbortSignal.timeout(60000) });
  if (!r.ok) throw new Error('FRED ' + p + ' ' + (params.series_id || params.release_id) + ' HTTP ' + r.status); // 不可把網址印出來（含金鑰）
  return r.json();
}
async function releaseDates(rid, from) {
  const j = await fred('release/dates', { release_id: rid, include_release_dates_with_no_data: 'true', realtime_start: from, realtime_end: '9999-12-31', sort_order: 'asc', limit: 1000 });
  return [...new Set(j.release_dates.map(x => x.date))];
}
async function vintages(id, from) { // 每列：觀察月份、當時的值、有效期間
  const j = await fred('series/observations', { series_id: id, observation_start: addMonths(from.slice(0, 7), -16) + '-01', realtime_start: from, realtime_end: '9999-12-31', output_type: 1, limit: 100000 });
  return j.observations.filter(o => o.value !== '.').map(o => ({ d: o.date.slice(0, 7), v: Number(o.value), a: o.realtime_start, b: o.realtime_end }));
}
const asOf = (rows, day) => { const m = new Map(); for (const o of rows) if (o.a <= day && day <= o.b) m.set(o.d, o.v); return m; };
function calc(ind, m, ym) {
  const back = n => m.get(addMonths(ym, -n)), v = m.get(ym);
  if (v == null) return null;
  const p = ind.f === 'level' ? 0 : back(ind.f === 'yoy' ? 12 : 1);
  if (p == null) return null;
  const x = ind.f === 'level' ? v : ind.f === 'diff' ? v - p : (v / p - 1) * 100;
  return round(x * (ind.k || 1), ind.dp);
}
// 某份報告在各公布日的數值：[{ date, period, vals: [[實際, 前值], …] }]
async function released(rel, dates, from) {
  const data = new Map();
  for (const id of new Set(rel.ind.map(i => i.id))) data.set(id, await vintages(id, from));
  const out = []; let last = '';
  for (const date of dates) {
    const main = asOf(data.get(rel.ind[0].id), date), period = [...main.keys()].sort().pop();
    if (!period || (!rel.q && period <= last)) continue;
    last = period;
    // GDP 同一季公布三次：第二、三次的前值是同一季上一次的數字
    const before = rel.q ? asOf(data.get(rel.ind[0].id), addDays(date, -1)) : null;
    out.push({ date, period, vals: rel.ind.map(i => {
      const m = asOf(data.get(i.id), date);
      const prev = before && before.get(period) != null ? calc(i, before, period) : calc(i, m, addMonths(period, rel.q ? -3 : -1));
      return [calc(i, m, period), prev];
    }) });
  }
  return out;
}
async function fundsRate(from) { // { 日期: 目標區間上緣 }
  const j = await fred('series/observations', { series_id: 'DFEDTARU', observation_start: from, limit: 100000 });
  return Object.fromEntries(j.observations.filter(o => o.value !== '.').map(o => [o.date, Number(o.value)]));
}

function periodOf(rel, date) {
  if (rel.id === 'fomc') return '';
  const ym = date.slice(0, 7);
  if (!rel.q) return addMonths(ym, -rel.lag);
  const m = Number(ym.slice(5)), back = (m - 1) % 3 + 3; // 1–3 月公布的是去年第四季
  return addMonths(ym, -back);
}
function title(rel, period, date) {
  if (rel.id === 'fomc') return 'FOMC 利率決議';
  if (rel.q) return '美國 Q' + ((Number(period.slice(5)) - 1) / 3 + 1) + ' GDP ' + (['初值', '修正值', '終值'][(Number(date.slice(5, 7)) - 1) % 3]);
  return '美國 ' + Number(period.slice(5)) + ' 月 ' + rel.name;
}
const link = rel => rel.rid ? 'https://fred.stlouisfed.org/release?rid=' + rel.rid : rel.manual ? 'https://www.ismworld.org/supply-management-news-and-reports/reports/ism-pmi-reports/' : 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm';
const fmt = (i, v) => v == null ? '—' : v.toFixed(i.dp) + i.u;

function create(store) {
  let ready = false, busy = false, lastSchedule = 0, lastTry = 0;
  function db() {
    const d = store.open();
    if (ready) return d;
    d.exec('CREATE TABLE IF NOT EXISTS macro (rel TEXT NOT NULL, date TEXT NOT NULL, period TEXT NOT NULL, vals TEXT, event_id TEXT, ev_status TEXT, updated_at TEXT NOT NULL, PRIMARY KEY (rel, date))');
    ready = true;
    const st = d.prepare('INSERT INTO macro (rel, date, period, vals, updated_at) VALUES (?, ?, ?, ?, ?) ON CONFLICT(rel, date) DO UPDATE SET vals = COALESCE(macro.vals, excluded.vals)');
    const has = d.prepare('SELECT 1 FROM macro LIMIT 1').get(), today = etNow().slice(0, 10), t = new Date().toISOString();
    d.exec('BEGIN');
    // 歷史照補；未來日程只在前後 14 天沒有同一份報告時才補（資料庫裡的可能已被 FRED 改期）
    const near = d.prepare('SELECT 1 FROM macro WHERE rel = ? AND date BETWEEN ? AND ?');
    for (const [rel, date, vals] of JSON.parse(fs.readFileSync(path.join(__dirname, 'macro-seed.json'), 'utf8'))) if (!has || (vals ? date < today : date >= today && !near.get(rel, addDays(date, -14), addDays(date, 14)))) st.run(rel, date, periodOf2(rel, date, vals), vals ? JSON.stringify(vals.v) : null, t);
    d.exec('COMMIT');
    return d;
  }
  const periodOf2 = (rel, date, vals) => vals && vals.p != null ? vals.p : periodOf(REL[rel], date);
  const put = (rel, date, period, vals) => db().prepare('INSERT INTO macro (rel, date, period, vals, updated_at) VALUES (?, ?, ?, ?, ?) ON CONFLICT(rel, date) DO UPDATE SET period = excluded.period, vals = COALESCE(excluded.vals, macro.vals), updated_at = excluded.updated_at')
    .run(rel, date, period, vals ? JSON.stringify(vals) : null, new Date().toISOString());

  // 用 FRED 的未來日期校正：改期時把已建的事件一起移過去
  async function schedule() {
    const today = etNow().slice(0, 10), d = db();
    for (const rel of RELS.filter(r => r.rid)) {
      const dates = (await releaseDates(rel.rid, today)).filter(x => x >= today); if (!dates.length) continue;
      const mine = d.prepare('SELECT * FROM macro WHERE rel = ? AND vals IS NULL AND ((date >= ? AND date <= ?) OR (date >= ? AND date <= ?))').all(rel.id, today, dates.at(-1), addDays(today, -30), addDays(today, -2)); // 後半：過了兩天仍沒公布＝延後
      const fresh = dates.filter(x => !d.prepare('SELECT 1 FROM macro WHERE rel = ? AND date = ?').get(rel.id, x));
      for (const row of mine.filter(r => !dates.includes(r.date))) {
        const to = fresh.find(x => Math.abs(Date.parse(x) - Date.parse(row.date)) <= 25 * 864e5);
        if (!to) continue; // FRED 沒列出替代日期時保留原日程
        fresh.splice(fresh.indexOf(to), 1);
        d.prepare('UPDATE macro SET date = ?, updated_at = ? WHERE rel = ? AND date = ?').run(to, new Date().toISOString(), rel.id, row.date);
        if (row.event_id) d.prepare('UPDATE events SET event_date = ?, release_date = ?, updated_at = ? WHERE id = ? AND release_date = ?').run(to, to, new Date().toISOString(), row.event_id, row.date);
        console.log('[macro] ' + rel.name + ' 改期 ' + row.date + ' → ' + to);
      }
      for (const x of fresh) put(rel.id, x, periodOf(rel, x), null);
    }
  }
  const due = () => { const now = etNow(), from = addDays(now.slice(0, 10), -45); return db().prepare('SELECT * FROM macro WHERE vals IS NULL AND date >= ?').all(from).filter(r => !REL[r.rel].manual && r.date + ' ' + REL[r.rel].time < now); };
  async function values() {
    for (const row of due()) {
      const rel = REL[row.rel];
      try {
        let vals = null, period = row.period;
        if (rel.id === 'fomc') {
          const m = await fundsRate(addDays(row.date, -7)), v = m[addDays(row.date, 1)]; if (v != null) vals = [[v, m[row.date] ?? null]];
        } else {
          const r = (await released(rel, [row.date], addDays(row.date, -3)))[0];
          // 期別要是這次該公布的那一期，避免 FRED 還沒更新時把上一期當成新數字
          // GDP 修正值可能跟上一次一樣（這時 FRED 不更新季增年率序列），改看同一份報告的實質 GDP 金額更新了沒
          const fresh = r && r.period >= period && (!rel.q || (await fred('series', { series_id: 'GDPC1' })).seriess[0].last_updated.slice(0, 10) >= row.date);
          // 同一份報告的幾個序列會差幾分鐘更新；當天要全部到齊才寫入，隔天起缺的就留空
          if (fresh && (r.vals.every(v => v[0] != null) || etNow().slice(0, 10) > row.date)) { vals = r.vals; period = r.period; }
        }
        if (vals && vals.some(v => v[0] != null)) { put(rel.id, row.date, period, vals); console.log('[macro] ' + title(rel, period, row.date) + ' ' + fmt(rel.ind[0], vals[0][0])); }
      } catch (e) { console.warn('[macro]', e.message); }
    }
  }
  const actualText = (rel, vals) => rel.ind.map((i, k) => i.name + ' ' + fmt(i, vals[k][0]) + '（前值 ' + fmt(i, vals[k][1]) + '）').join('；');
  // 事件：公布前「等待資料」→ 有數字後填入實際值並轉「待驗證」→ 三天後自動結案。
  // 使用者自己改過狀態就不再動；丟垃圾桶或永久刪除的不會重建（event_id 仍留著）。
  function events() {
    const d = db(), today = etNow().slice(0, 10), t = () => new Date().toISOString();
    for (const row of d.prepare('SELECT * FROM macro WHERE event_id IS NULL AND date >= ? AND date <= ? ORDER BY date').all(AUTO_FROM > today ? AUTO_FROM : today, addDays(today, AHEAD))) {
      const rel = REL[row.rel];
      const { id } = store.createEvent({ title: title(rel, row.period, row.date), type: '總經數據', status: '等待資料', importance: '高', event_date: row.date, release_date: row.date, block: BLOCK,
        source_url: link(rel) });
      d.prepare('UPDATE macro SET event_id = ?, ev_status = ? WHERE rel = ? AND date = ?').run(id, '等待資料', row.rel, row.date);
    }
    for (const row of d.prepare('SELECT * FROM macro WHERE event_id IS NOT NULL AND ev_status IS NOT ?').all('已結案')) {
      const manual = REL[row.rel].manual, old = row.date <= addDays(today, -CLOSE_AFTER);
      if (!row.vals && !(manual && old)) continue; // ISM 沒有自動數字：公布三天後直接結案
      const e = d.prepare('SELECT * FROM events WHERE id = ? AND deleted_at IS NULL').get(row.event_id); if (!e) continue;
      if (row.vals && !e.actual) d.prepare('UPDATE events SET actual = ?, updated_at = ? WHERE id = ?').run(actualText(REL[row.rel], JSON.parse(row.vals)), t(), e.id);
      if (e.status !== row.ev_status) continue;
      const to = old ? '已結案' : '待驗證';
      if (to === e.status) continue;
      d.prepare('UPDATE events SET status = ?, updated_at = ? WHERE id = ?').run(to, t(), e.id);
      d.prepare('UPDATE macro SET ev_status = ? WHERE rel = ? AND date = ?').run(to, row.rel, row.date);
    }
  }
  function relink() { db().exec('UPDATE macro SET event_id = NULL, ev_status = NULL WHERE event_id NOT IN (SELECT id FROM events)'); events(); }
  async function tick() {
    if (busy) return; busy = true;
    try {
      if (process.env.FRED_API_KEY) {
        if (Date.now() - lastSchedule > 12 * 3600e3) { lastSchedule = Date.now(); await schedule(); }
        // 公布當天每 10 分鐘看一次，之後每 3 小時補一次
        const L = due(), hot = L.some(r => r.date === etNow().slice(0, 10));
        if (L.length && Date.now() - lastTry > (hot ? 9 * 60e3 : 3 * 3600e3)) { lastTry = Date.now(); await values(); }
      }
      events();
    } catch (e) { console.error('[macro]', e.message); }
    finally { busy = false; }
  }
  function start() { db(); if (!process.env.FRED_API_KEY) console.warn('[macro] 沒有 FRED_API_KEY，只用種子資料'); tick(); setInterval(tick, 10 * 60e3).unref(); }
  function get() {
    return { rels: RELS.map(r => ({ id: r.id, name: r.name, time: r.time, manual: !!r.manual, url: link(r), ind: r.ind.map(i => ({ name: i.name, u: i.u, dp: i.dp, f: i.f, clip: !!i.clip })) })),
      rows: db().prepare('SELECT * FROM macro ORDER BY date, rel').all().map(r => ({ rel: r.rel, date: r.date, title: title(REL[r.rel], r.period, r.date), vals: r.vals ? JSON.parse(r.vals) : null, event_id: r.event_id })) };
  }
  return { start, get, tick, events, relink, values, schedule };
}
module.exports = { create, RELS, REL, releaseDates, released, fundsRate, periodOf, addMonths, addDays };
