'use strict';
// 產生 macro-seed.json（總經日曆的歷史與未來一年日程）。金鑰從 Railway 注入，不會顯示：
//   railway run --service macro-tracker node projects/event-linkbook/tools/build-macro-seed.js
// 每年底要更新的是下面的 NEXT（官方日程），來源：
//   OMB「Schedule of Release Dates for Principal Federal Economic Indicators」、ISM 官網 Report Release Date Calendar（只取日期，數值依其條款不收）、Fed FOMC calendar
const fs = require('fs');
const path = require('path');
const { RELS, releaseDates, released, fundsRate, addDays } = require('../macro');
const FROM = '2018-06-01';
const Y = 2027;
const NEXT = { // 每月公布日
  jobs: [8, 5, 5, 2, 7, 4, 2, 6, 3, 8, 5, 3], cpi: [13, 11, 10, 13, 12, 10, 14, 11, 14, 14, 10, 10], ppi: [14, 12, 12, 14, 13, 11, 15, 10, 10, 15, 12, 15],
  pce: [28, 25, 31, 29, 27, 25, 29, 25, 30, 28, 24, 22], gdp: [28, 25, 31, 29, 27, 25, 29, 25, 30, 28, 24, 22], retail: [15, 17, 16, 16, 14, 16, 16, 16, 16, 15, 16, 15],
  ismm: [5, 1, 1, 1, 3, 1, 1, 2, 1, 1, 1, 1], isms: [7, 3, 3, 5, 5, 3, 6, 4, 3, 5, 3, 3],
  jolts: [5], adp: [6], // 其餘月份官方尚未公布，等 FRED 日曆出現再自動補
};
const NEXT_FOMC = ['2027-01-27', '2027-03-17', '2027-04-28', '2027-06-09', '2027-07-28', '2027-09-15', '2027-10-27', '2027-11-17'];
const FOMC = ['2018-06-13', '2018-08-01', '2018-09-26', '2018-11-08', '2018-12-19', '2019-01-30', '2019-03-20', '2019-05-01', '2019-06-19', '2019-07-31', '2019-09-18', '2019-10-30', '2019-12-11',
  '2020-01-29', '2020-03-03', '2020-03-15', '2020-04-29', '2020-06-10', '2020-07-29', '2020-09-16', '2020-11-05', '2020-12-16']; // 2021 起由 Fed 行事曆頁解析；2020-03-03、03-15 是臨時會議
const text = async u => { const r = await fetch(u, { signal: AbortSignal.timeout(30000) }); if (!r.ok) throw new Error(u + ' HTTP ' + r.status); return r.text(); };
const plain = h => h.replace(/<script[\s\S]*?<\/script>|<style[\s\S]*?<\/style>/g, '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ');

async function fomcDates() {
  const t = plain(await text('https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm')), out = [...FOMC];
  const M = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  for (let y = 2021; y < Y; y++) {
    const i = t.indexOf(y + ' FOMC Meetings'); let j = t.length;
    for (const m of t.matchAll(/(\d{4}) FOMC Meetings/g)) if (m.index > i && m.index < j) j = m.index;
    for (const m of t.slice(i, j).matchAll(/(?:([A-Z][a-z]+)|([A-Z][a-z]{2})\/([A-Z][a-z]{2})) (\d+)-(\d+)\*? (?=Statement|\(cancelled\)|\*|[A-Z])/g)) {
      const name = m[3] || m[1], k = M.findIndex(x => x.startsWith(name)); if (k < 0 || Number(m[5]) > 31) continue;
      out.push(y + '-' + String(k + 1).padStart(2, '0') + '-' + m[5].padStart(2, '0'));
    }
  }
  return [...new Set(out)].sort();
}
(async () => {
  const today = new Date().toISOString().slice(0, 10), rows = [];
  for (const rel of RELS.filter(r => r.rid)) {
    const dates = (await releaseDates(rel.rid, FROM)).filter(d => d <= today);
    const L = (await released(rel, dates, FROM)).filter(x => x.vals.some(v => v[0] != null));
    for (const x of L) rows.push([rel.id, x.date, { p: x.period, v: x.vals }]);
    console.log(rel.name, L.length, L[0] && L[0].date, JSON.stringify(L.at(-1)));
  }
  const f = await fundsRate('2018-05-25');
  for (const d of await fomcDates()) if (d <= today) rows.push(['fomc', d, { p: '', v: [[f[addDays(d, 1)] ?? null, f[d] ?? null]] }]);
  for (const [id, days] of Object.entries(NEXT)) days.forEach((d, i) => rows.push([id, Y + '-' + String(i + 1).padStart(2, '0') + '-' + String(d).padStart(2, '0'), null]));
  for (const d of NEXT_FOMC) rows.push(['fomc', d, null]);
  rows.sort((a, b) => a[1] < b[1] ? -1 : a[1] > b[1] ? 1 : a[0] < b[0] ? -1 : 1);
  fs.writeFileSync(path.join(__dirname, '..', 'macro-seed.json'), '[\n' + rows.map(r => JSON.stringify(r)).join(',\n') + '\n]\n');
  console.log('共 ' + rows.length + ' 筆');
})().catch(e => { console.error(e.message); process.exit(1); });
