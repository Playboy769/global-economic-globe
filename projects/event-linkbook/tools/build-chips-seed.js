'use strict';
// 產生 chips-seed.json（籌碼歷史回補）。用法：
//   node tools/build-chips-seed.js 2026-02-02 2026-12-23 [放期交所波動率月檔 v202612.txt… 的資料夾]
// 選擇權逐日各一個請求（FinMind 免費額度每小時 300 次）；分段存檔，中斷後重跑會接著補。
const fs = require('fs');
const path = require('path');
const { futures, optionDay, parseVolatility } = require('../chips');
const OUT = path.join(__dirname, '..', 'chips-seed.json');
const write = rows => fs.writeFileSync(OUT, '[\n' + rows.map(r => JSON.stringify(r)).join(',\n') + '\n]\n');
(async () => {
  const [from, to, dir] = process.argv.slice(2);
  const { rows, expiry } = await futures(from, to);
  const old = new Map(fs.existsSync(OUT) ? JSON.parse(fs.readFileSync(OUT, 'utf8')).map(r => [r[0], r]) : []);
  for (const r of rows) { const o = old.get(r[0]); if (o) { r[6] = o[6]; r[7] = o[7]; r[8] = o[8]; } }
  const todo = rows.filter(r => r[6] == null); let n = 0;
  await Promise.all([0, 1, 2].map(async () => { for (let r; (r = todo.shift());) { const o = await optionDay(r[0], expiry); r[6] = o.pcr; r[7] = o.iv; r[8] = o.iv == null ? 0 : 1; if (++n % 20 === 0) { write(rows); console.log(n, r[0]); } } })).finally(() => write(rows));
  if (dir) for (const f of fs.readdirSync(dir)) if (/^v\d{6}\.txt$/.test(f)) { const v = parseVolatility(new TextDecoder('big5').decode(fs.readFileSync(path.join(dir, f)))); for (const r of rows) if (v[r[0]]) { r[7] = v[r[0]]; r[8] = 0; } }
  write(rows);
  console.log(rows.length + ' 天，缺值 ' + rows.filter(r => r.includes(null)).length + '，波動率估算 ' + rows.filter(r => r[8]).length);
})().catch(e => { console.error(e.message); process.exit(1); });
