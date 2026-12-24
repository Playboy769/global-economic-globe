'use strict';
// 產生 chips-seed.json（籌碼歷史回補）。用法：
//   node tools/build-chips-seed.js 2018-06-05 2026-12-23 [放期交所波動率月檔 v202612.txt… 的資料夾]
// 選擇權一個月一個請求（FinMind 免費額度每小時 300 次）；分段存檔，中斷後重跑會接著補。
const fs = require('fs');
const path = require('path');
const { futures, options, parseVolatility } = require('../chips');
const OUT = path.join(__dirname, '..', 'chips-seed.json');
const write = rows => fs.writeFileSync(OUT, '[\n' + rows.map(r => JSON.stringify(r)).join(',\n') + '\n]\n');
(async () => {
  const [from, to, dir] = process.argv.slice(2);
  const { rows, expiry } = await futures(from, to);
  const old = new Map(fs.existsSync(OUT) ? JSON.parse(fs.readFileSync(OUT, 'utf8')).map(r => [r[0], r]) : []);
  for (const r of rows) { const o = old.get(r[0]); if (o) { r[6] = o[6]; r[7] = o[7]; r[8] = o[8]; } }
  // 每個月只抓缺值的那段日期
  const months = Map.groupBy(rows.filter(r => r[6] == null || r[7] == null), r => r[0].slice(0, 7)), todo = [...months.values()];
  await Promise.all([0, 1].map(async () => { for (let L; (L = todo.shift());) {
    const o = await options(L[0][0], L.at(-1)[0], expiry);
    for (const r of L) { const x = o[r[0]]; if (!x) continue; r[6] ??= x.pcr; if (r[7] == null && x.iv != null) { r[7] = x.iv; r[8] = 1; } }
    if (todo.length % 10 === 0) console.log('剩 ' + todo.length + ' 個月');
  } })).finally(() => write(rows));
  if (dir) for (const f of fs.readdirSync(dir)) if (/^v\d{6}\.txt$/.test(f)) { const v = parseVolatility(new TextDecoder('big5').decode(fs.readFileSync(path.join(dir, f)))); for (const r of rows) if (v[r[0]]) { r[7] = v[r[0]]; r[8] = 0; } }
  write(rows);
  console.log(rows.length + ' 天，缺值 ' + rows.filter(r => r.includes(null)).length + '，波動率估算 ' + rows.filter(r => r[8]).length);
})().catch(e => { console.error(e.message); process.exit(1); });
